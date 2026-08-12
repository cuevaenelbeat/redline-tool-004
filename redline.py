"""
Core logic for the Copy Redline Tool.

Extracts text from a URL or a .docx, diffs two sets of paragraphs
(paragraph-level alignment, then word-level diff within matched pairs),
and writes the result to a new .docx with the changes marked:
  - yellow highlight = new / changed text
  - red strikethrough = text being removed
"""

import difflib
import re

import requests
import trafilatura
from bs4 import BeautifulSoup
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.shared import RGBColor
from docx.enum.text import WD_COLOR_INDEX

DEL_COLOR = RGBColor(0xC0, 0x00, 0x00)
ARROW_COLOR = RGBColor(0x88, 0x88, 0x88)
USER_AGENT = (
    "Mozilla/5.0 (compatible; CopyRedlineTool/1.0; "
    "+https://github.com/) Chrome/124.0 Safari/537.36"
)
INLINE_TAGS = {
    "a", "b", "i", "em", "strong", "span", "br", "sup", "sub",
    "small", "mark", "abbr", "code", "u", "s", "strike", "wbr",
}


# --------------------------------------------------------------------------
# Extraction
# --------------------------------------------------------------------------

def _extract_all_text_blocks(html: str) -> list[str]:
    """
    Tag-agnostic text extraction: walk the DOM, and whenever an element's
    children are all inline-level (or it has none), treat that element as
    a leaf text block.

    This deliberately makes no judgment about which tags carry "real"
    content -- unlike an article-extraction heuristic (which decides what
    looks like boilerplate vs. the main story), it won't drop short,
    isolated snippets such as stat callouts or card captions just because
    they don't read like flowing prose. The tradeoff is more noise (nav
    links, footer text) in the output, which the diffing step handles
    fine -- unmatched noise just becomes a harmless "removed" entry,
    whereas silently dropping real content has no such safety net.
    """
    soup = BeautifulSoup(html, "html.parser")
    for tag in soup(["script", "style", "noscript", "svg", "template", "head", "nav"]):
        tag.decompose()

    blocks = []

    def walk(el):
        child_tags = [c for c in el.children if getattr(c, "name", None)]
        has_block_child = any(c.name not in INLINE_TAGS for c in child_tags)
        if has_block_child:
            for c in child_tags:
                walk(c)
        else:
            text = el.get_text(" ", strip=True)
            if text and len(text) > 1:
                blocks.append(text)

    walk(soup.body or soup)
    return blocks


def fetch_url_text(url: str) -> list[str]:
    """Fetch a URL and return its title, meta description, and page content
    as a list of blocks. Title/description come from trafilatura's metadata
    parser. Body content comes from a tag-agnostic structural walk rather
    than trafilatura's article-content extraction -- the latter is built to
    isolate "the article" and can drop short, isolated UI text (stat
    callouts, card captions) that doesn't read like body prose, which is
    exactly the kind of content a marketing page's hero section is made of."""
    resp = requests.get(url, headers={"User-Agent": USER_AGENT}, timeout=25)
    resp.raise_for_status()

    blocks = []
    meta = trafilatura.extract_metadata(resp.text, default_url=url)
    if meta:
        if meta.title:
            blocks.append(meta.title.strip())
        if meta.description:
            blocks.append(meta.description.strip())

    blocks.extend(_extract_all_text_blocks(resp.text))

    if not blocks:
        raise ValueError(
            "Couldn't find readable content on that page. "
            "It may require JavaScript to render, or block automated requests."
        )
    return blocks


def _iter_block_items(doc: Document):
    """Yield paragraphs and tables in document order (python-docx recipe)."""
    body = doc.element.body
    for child in body.iterchildren():
        if child.tag.endswith("}p"):
            yield Paragraph(child, doc)
        elif child.tag.endswith("}tbl"):
            yield Table(child, doc)


def _extract_docx(path: str) -> tuple[list[str], dict[str, str]]:
    """
    Walk the docx once, returning (blocks, roles). Roles are inferred from
    the document's own formatting, not anything specific to one document's
    content:
      - Word heading styles (Heading 1/2/3) -> real headings in the output
      - column 0 of any table with 2+ columns -> a bold field label
      - the LAST column of a table with 3+ columns -> the actual value;
        any columns in between are authoring notes/instructions (e.g.
        "< 60 characters", "[title] | Databricks Title Case") and are
        dropped entirely -- not just left unlabeled -- since they aren't
        page copy and would otherwise sit in the block list competing for
        matches against real content.
    A 2-column table has no middle column to drop: col[0]=label,
    col[1]=value, the simpler common case.
    """
    doc = Document(path)
    blocks = []
    roles = {}

    def add(text, role=None):
        text = text.strip()
        if not text:
            return
        blocks.append(text)
        if role:
            roles.setdefault(text, role)

    for block in _iter_block_items(doc):
        if isinstance(block, Paragraph):
            text = block.text.strip()
            if not text:
                continue
            style = (block.style.name or "").lower()
            if style.startswith("heading 1") or style == "title":
                add(text, "heading1")
            elif style.startswith("heading 2"):
                add(text, "heading2")
            elif style.startswith("heading"):
                add(text, "heading3")
            else:
                add(text)
        else:  # Table
            for row in block.rows:
                cells = row.cells
                if len(cells) >= 2:
                    for p in cells[0].paragraphs:
                        add(p.text, "label")
                    for p in cells[-1].paragraphs:
                        add(p.text)
                    # any middle columns are authoring notes -- dropped
                elif len(cells) == 1:
                    for p in cells[0].paragraphs:
                        add(p.text)
    return blocks, roles


def extract_docx_text(path: str) -> list[str]:
    """Return every paragraph and table-cell text in a .docx, in reading
    order (see _extract_docx for the column-role convention)."""
    return _extract_docx(path)[0]


def extract_docx_structure(path: str) -> dict[str, str]:
    """Return the structural-role map for a .docx (see _extract_docx)."""
    return _extract_docx(path)[1]


def trim_before_marker(blocks: list[str], marker: str) -> list[str]:
    """Drop every block before the first one containing `marker`
    (case-insensitive substring match). If the marker is blank or never
    found, returns blocks unchanged -- so an unmatched marker fails safe
    rather than silently discarding the whole document."""
    marker = (marker or "").strip().lower()
    if not marker:
        return blocks
    for i, b in enumerate(blocks):
        if marker in b.lower():
            return blocks[i:]
    return blocks


# --------------------------------------------------------------------------
# Diffing
# --------------------------------------------------------------------------

def _split_words(text: str) -> list[str]:
    """Split into word/whitespace tokens so we can rejoin without losing spacing."""
    return re.findall(r"\S+|\s+", text)


def _similar_enough(a: str, b: str, threshold: float = 0.3) -> bool:
    return difflib.SequenceMatcher(None, a, b, autojunk=False).ratio() > threshold


def _normalize_token(t: str) -> str:
    t = t.replace("\u2019", "'").replace("\u2018", "'")
    t = t.replace("\u201c", '"').replace("\u201d", '"')
    return t.replace("\u2013", "-").replace("\u2014", "-")


def word_diff(old_text: str, new_text: str) -> list[tuple[str, str]]:
    """Word-level diff. Returns a list of (tag, text), tag in equal/delete/insert."""
    old_tokens = _split_words(old_text)
    new_tokens = _split_words(new_text)
    old_norm = [_normalize_token(t) for t in old_tokens]
    new_norm = [_normalize_token(t) for t in new_tokens]
    sm = difflib.SequenceMatcher(None, old_norm, new_norm, autojunk=False)
    ops = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            ops.append(("equal", "".join(old_tokens[i1:i2])))
        elif tag == "delete":
            ops.append(("delete", "".join(old_tokens[i1:i2])))
        elif tag == "insert":
            ops.append(("insert", "".join(new_tokens[j1:j2])))
        elif tag == "replace":
            ops.append(("delete", "".join(old_tokens[i1:i2])))
            ops.append(("insert", "".join(new_tokens[j1:j2])))
    return ops


def _normalize(text: str) -> str:
    """Normalize typographic differences for comparison only (display keeps originals)."""
    text = text.replace("\u2019", "'").replace("\u2018", "'")
    text = text.replace("\u201c", '"').replace("\u201d", '"')
    text = text.replace("\u2013", "-").replace("\u2014", "-")
    return re.sub(r"\s+", " ", text).strip()


def paragraph_diff(old_blocks: list[str], new_blocks: list[str]):
    """
    Paragraph-level alignment. Returns a list of tuples:
      ('equal', text, None)
      ('delete', text, None)          -- only in old
      ('insert', None, text)          -- only in new
      ('replace', old_text, new_text) -- modified paragraph

    Two-pass approach:
      1. Exact-match anchoring (via SequenceMatcher.get_matching_blocks) --
         cheap and handles long runs of identical/unchanged content well.
      2. A GLOBAL similarity search across everything left over, not
         restricted to any single span. Restricting the fuzzy search to
         top-level "replace" spans (the previous approach) silently misses
         real matches whenever old_blocks and new_blocks are very different
         lengths/orders -- e.g. a handful of blocks from a live page vs.
         hundreds from an internal copy deck -- because the opcode
         partitioning can split a field from its true counterpart into
         different spans before the fuzzy search ever runs on them.

    Alignment is decided on normalized text (so quote-style/whitespace
    differences between a web fetch and a Word doc don't register as false
    changes), but the original text is what's returned and displayed.
    """
    old_norm = [_normalize(b) for b in old_blocks]
    new_norm = [_normalize(b) for b in new_blocks]

    sm = difflib.SequenceMatcher(None, old_norm, new_norm, autojunk=False)
    exact_pairs = {}  # new_idx -> old_idx
    matched_old, matched_new = set(), set()
    for match in sm.get_matching_blocks():
        for k in range(match.size):
            oi, ni = match.a + k, match.b + k
            exact_pairs[ni] = oi
            matched_old.add(oi)
            matched_new.add(ni)

    remaining_old = [oi for oi in range(len(old_blocks)) if oi not in matched_old]
    remaining_new = [ni for ni in range(len(new_blocks)) if ni not in matched_new]

    # Score every remaining pair, then claim matches in descending score
    # order -- NOT in sequence order. Claiming in sequence order lets a
    # mediocre early match steal a block from a much stronger match that
    # happens to sit later (e.g. two unrelated fields that both happen to
    # mention "Joby Aviation" and "telemetry" score some nonzero
    # similarity; sequence order could lock in the weak one before the
    # true, near-perfect match is ever considered).
    candidates = []
    for oi in remaining_old:
        for ni in remaining_new:
            score = difflib.SequenceMatcher(None, old_norm[oi], new_norm[ni], autojunk=False).ratio()
            if score > 0.5:
                candidates.append((score, oi, ni))
    candidates.sort(key=lambda c: c[0], reverse=True)

    fuzzy_pairs = {}  # new_idx -> old_idx
    used_old_fuzzy, used_new_fuzzy = set(), set()
    for score, oi, ni in candidates:
        if oi in used_old_fuzzy or ni in used_new_fuzzy:
            continue
        fuzzy_pairs[ni] = oi
        used_old_fuzzy.add(oi)
        used_new_fuzzy.add(ni)

    out = []
    for ni, new_text in enumerate(new_blocks):
        if ni in exact_pairs:
            out.append(("equal", old_blocks[exact_pairs[ni]], None))
        elif ni in fuzzy_pairs:
            out.append(("replace", old_blocks[fuzzy_pairs[ni]], new_text))
        else:
            out.append(("insert", None, new_text))

    all_matched_old = matched_old | used_old_fuzzy
    for oi, old_text in enumerate(old_blocks):
        if oi not in all_matched_old:
            out.append(("delete", old_text, None))

    return out


# --------------------------------------------------------------------------
# Document generation
# --------------------------------------------------------------------------

def _add_word_diff_paragraph(doc: Document, ops: list[tuple[str, str]]):
    p = doc.add_paragraph()
    prev_tag = None
    for tag, text in ops:
        if not text:
            continue
        if prev_tag == "delete" and tag == "insert":
            run = p.add_run(" \u2192 ")
            run.font.color.rgb = ARROW_COLOR
        run = p.add_run(text)
        if tag == "delete":
            run.font.strike = True
            run.font.color.rgb = DEL_COLOR
        elif tag == "insert":
            run.font.highlight_color = WD_COLOR_INDEX.YELLOW
        prev_tag = tag
    return p


def build_redline(
    old_blocks: list[str],
    new_blocks: list[str],
    output_path: str,
    source_label: str,
    target_label: str,
    new_roles: dict[str, str] | None = None,
):
    """Build the redlined .docx. Returns (changed_count, total_count)."""
    new_roles = new_roles or {}
    STRUCTURAL = {"heading1", "heading2", "heading3", "label"}

    doc = Document()
    doc.add_heading("Copy Redline", level=0)

    meta = doc.add_paragraph()
    meta.add_run(f"Comparing {target_label} against {source_label}").italic = True

    legend = doc.add_paragraph()
    legend.add_run("Legend:  ").bold = True
    r1 = legend.add_run(" new / changed copy ")
    r1.font.highlight_color = WD_COLOR_INDEX.YELLOW
    legend.add_run("   ")
    r2 = legend.add_run(" removed copy ")
    r2.font.strike = True
    r2.font.color.rgb = DEL_COLOR

    blocks = paragraph_diff(old_blocks, new_blocks)

    def role_of(tag, old_p, new_p):
        text = new_p if new_p is not None else old_p
        return new_roles.get(text, "content")

    changed = [
        b for b in blocks
        if b[0] != "equal" and role_of(*b) not in STRUCTURAL
    ]

    summary = doc.add_paragraph()
    summary.add_run(
        f"{len(changed)} of {len([b for b in blocks if role_of(*b) not in STRUCTURAL])} paragraphs differ."
    ).italic = True
    doc.add_paragraph()

    HEADING_LEVELS = {"heading1": 1, "heading2": 2, "heading3": 3}

    for tag, old_p, new_p in blocks:
        role = role_of(tag, old_p, new_p)
        text = new_p if new_p is not None else old_p

        if role in HEADING_LEVELS:
            doc.add_heading(text, level=HEADING_LEVELS[role])
            continue

        if tag == "equal":
            p = doc.add_paragraph(old_p)
            if role == "label":
                for run in p.runs:
                    run.bold = True
        elif tag == "delete":
            p = doc.add_paragraph()
            r = p.add_run(old_p)
            r.font.strike = True
            r.font.color.rgb = DEL_COLOR
        elif tag == "insert":
            p = doc.add_paragraph()
            r = p.add_run(new_p)
            if role == "label":
                r.bold = True  # structural label, not a copy change -- no highlight
            else:
                r.font.highlight_color = WD_COLOR_INDEX.YELLOW
        elif tag == "replace":
            if _similar_enough(old_p, new_p):
                ops = word_diff(old_p, new_p)
                _add_word_diff_paragraph(doc, ops)
            else:
                p1 = doc.add_paragraph()
                r1_ = p1.add_run(old_p)
                r1_.font.strike = True
                r1_.font.color.rgb = DEL_COLOR
                p2 = doc.add_paragraph()
                r2_ = p2.add_run(new_p)
                r2_.font.highlight_color = WD_COLOR_INDEX.YELLOW

    doc.save(output_path)
    return len(changed), len([b for b in blocks if role_of(*b) not in STRUCTURAL])
