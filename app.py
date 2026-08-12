"""
Copy Redline Tool
Compares a new draft (.docx) against either a live URL or another .docx,
and generates a new .docx with the differences highlighted.
"""

import tempfile
import os

import streamlit as st

from redline import fetch_url_text, extract_docx_text, extract_docx_structure, trim_before_marker, build_redline

st.set_page_config(page_title="Copy Redline Tool", page_icon="\U0001F4DD")
st.title("\U0001F4DD Copy Redline Tool")
st.write(
    "Upload your new draft, compare it against a live page or another .docx, "
    "and download a redlined .docx — new/changed copy highlighted in yellow, "
    "removed copy struck through in red."
)

mode = st.radio(
    "Compare the new draft against:",
    ["A live URL", "Another .docx"],
    horizontal=True,
)

new_file = st.file_uploader("New / revised copy (.docx)", type=["docx"])

skip_marker = st.text_input(
    "Skip everything before this heading/text (optional)",
    placeholder='e.g. "Web page meta content"',
    help="If your document has an authoring-only preamble (asset links, "
    "internal notes) before the real page content starts, enter a "
    "heading or phrase from where the real content begins. Everything "
    "before the first match is left out of the comparison.",
)

url = ""
old_file = None

if mode == "A live URL":
    url = st.text_input("Live page URL", placeholder="https://example.com/page")
else:
    old_file = st.file_uploader("Original copy to compare against (.docx)", type=["docx"], key="old")

go = st.button("Generate redline", type="primary")

if go:
    if not new_file:
        st.error("Upload the new/revised .docx first.")
    elif mode == "A live URL" and not url.strip():
        st.error("Enter a URL to compare against.")
    elif mode == "Another .docx" and not old_file:
        st.error("Upload the original .docx to compare against.")
    else:
        try:
            with st.spinner("Reading the new draft..."):
                with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp:
                    tmp.write(new_file.getvalue())
                    new_path = tmp.name
                new_blocks = extract_docx_text(new_path)
                new_roles = extract_docx_structure(new_path)
                if skip_marker.strip():
                    trimmed = trim_before_marker(new_blocks, skip_marker)
                    if len(trimmed) == len(new_blocks):
                        st.warning(
                            f'"{skip_marker}" wasn\'t found in the document — '
                            "comparing the whole thing instead."
                        )
                    new_blocks = trimmed

            if mode == "A live URL":
                with st.spinner(f"Fetching {url} ..."):
                    old_blocks = fetch_url_text(url.strip())
                source_label = url.strip()
            else:
                with st.spinner("Reading the original draft..."):
                    with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp:
                        tmp.write(old_file.getvalue())
                        old_path = tmp.name
                    old_blocks = extract_docx_text(old_path)
                source_label = old_file.name

            with st.spinner("Comparing and building the redline..."):
                out_path = os.path.join(tempfile.gettempdir(), "redline_output.docx")
                changed, total = build_redline(
                    old_blocks, new_blocks, out_path, source_label, new_file.name, new_roles=new_roles
                )

            st.success(f"Done — {changed} of {total} paragraphs differ.")
            with open(out_path, "rb") as f:
                st.download_button(
                    "Download redlined .docx",
                    f,
                    file_name=f"redline-{new_file.name}",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )

            with st.expander("Notes on this comparison"):
                st.write(
                    "- This is a mechanical text diff: it flags every textual "
                    "difference, but doesn't know which ones are typos versus "
                    "intentional edits.\n"
                    "- If your .docx has fields with no equivalent on the live "
                    "page (production notes, checkboxes, links), they'll show "
                    "up as 'new' — that's expected, not a bug.\n"
                    "- URL mode works best on pages that don't need JavaScript "
                    "to render their text."
                )
        except Exception as e:
            st.error(f"Something went wrong: {e}")
