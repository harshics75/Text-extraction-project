import streamlit as st
import json
from pathlib import Path
from typing import List, Dict, Any
from docx import Document

# ---------- HELPER ----------
def sanitize_text(s: str) -> str:
    """Basic cleanup of extracted text."""
    if not s:
        return ""
    s = s.replace("\r", "\n")
    # collapse multiple newlines
    while "\n\n\n" in s:
        s = s.replace("\n\n\n", "\n\n")
    return s.strip()


# ---------- MAIN FUNCTION ----------
def parse_docx(path: str) -> List[Dict[str, Any]]:
    """
    Extracts paragraphs and tables from a DOCX file and returns them
    as structured text blocks.
    """
    doc = Document(path)
    filename = Path(path).name
    blocks = []

    # Extract Paragraphs
    for i, p in enumerate(doc.paragraphs):
        text = sanitize_text(p.text)
        if text:
            blocks.append({
                "type": "paragraph",
                "text": text,
                "metadata": {"source": filename, "idx": f"para_{i+1}"}
            })

    # Extract Tables
    for t_idx, table in enumerate(doc.tables):
        rows = []
        for r in table.rows:
            cells = [sanitize_text(c.text) for c in r.cells]
            rows.append("\t".join(cells))
        table_text = "\n".join(rows)

        blocks.append({
            "type": "table",
            "text": f"Table {t_idx + 1}:\n{table_text}",
            "metadata": {"source": filename, "idx": f"table_{t_idx + 1}"}
        })

    return blocks


# ---------- STREAMLIT APP ----------
def main():
    st.set_page_config(page_title="DOCX Parser", page_icon="📄", layout="wide")

    st.title("📄 DOCX Parser App")
    st.write("Upload one or more `.docx` files to extract **paragraphs and tables** into structured text blocks.")

    uploaded_files = st.file_uploader(
        "Choose one or more DOCX files",
        type=["docx"],
        accept_multiple_files=True
    )

    if uploaded_files:
        all_results = []

        for uploaded_file in uploaded_files:
            # Save temporarily
            temp_path = Path(uploaded_file.name)
            with open(temp_path, "wb") as f:
                f.write(uploaded_file.getbuffer())

            st.subheader(f"📘 {uploaded_file.name}")
            with st.spinner("Extracting content..."):
                blocks = parse_docx(temp_path)
                all_results.extend(blocks)

            # Show parsed results
            for block in blocks:
                if block["type"] == "paragraph":
                    st.markdown(f"📝 **Paragraph:** {block['text']}")
                elif block["type"] == "table":
                    st.markdown(f"📊 **Table:**\n```\n{block['text']}\n```")

        # Combine all results and show JSON output
        st.divider()
        st.subheader("📦 Combined JSON Output")
        st.json(all_results)

        # Download button for JSON export
        json_str = json.dumps(all_results, indent=2, ensure_ascii=False)
        st.download_button(
            label="💾 Download JSON",
            data=json_str.encode("utf-8"),
            file_name="parsed_docx_output.json",
            mime="application/json"
        )


if __name__ == "__main__":
    main()

