"""
word_to_markdown.py
--------------------
Converts all Word documents (.docx) found in the `templates/` folder
into Markdown (.md) files saved to the `output/` folder.

Usage:
    python3 word_to_markdown.py                  # convert all .docx files
    python3 word_to_markdown.py my_file.docx     # convert a specific file
"""

import sys
import os
import re
from pathlib import Path

# ── Try importing python-docx (rich conversion) ──────────────────────────────
try:
    from docx import Document
    from docx.oxml.ns import qn
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

# ── Directory setup ───────────────────────────────────────────────────────────
BASE_DIR      = Path(__file__).parent
TEMPLATES_DIR = BASE_DIR / "templates"
OUTPUT_DIR    = BASE_DIR / "output"

OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
TEMPLATES_DIR.mkdir(parents=True, exist_ok=True)

# ── Helpers ───────────────────────────────────────────────────────────────────

def _is_bold(run) -> bool:
    """Return True if the run is bold."""
    return bool(run.bold)


def _is_italic(run) -> bool:
    """Return True if the run is italic."""
    return bool(run.italic)


def _runs_to_md(paragraph) -> str:
    """Convert the inline runs of a paragraph to Markdown-formatted text."""
    parts = []
    for run in paragraph.runs:
        text = run.text
        if not text:
            continue
        if _is_bold(run) and _is_italic(run):
            text = f"***{text}***"
        elif _is_bold(run):
            text = f"**{text}**"
        elif _is_italic(run):
            text = f"*{text}*"
        if run.underline:
            text = f"<u>{text}</u>"
        parts.append(text)
    return "".join(parts)


def _get_list_info(paragraph):
    """
    Returns (is_list, level, is_ordered).
    Inspects the XML for numbering properties.
    """
    pPr = paragraph._p.find(qn("w:pPr")) if DOCX_AVAILABLE else None
    if pPr is None:
        return False, 0, False
    numPr = pPr.find(qn("w:numPr"))
    if numPr is None:
        return False, 0, False
    ilvl_el = numPr.find(qn("w:ilvl"))
    level = int(ilvl_el.get(qn("w:val"), 0)) if ilvl_el is not None else 0

    # Detect ordered vs unordered from the style name
    style_name = paragraph.style.name.lower() if paragraph.style else ""
    is_ordered = "list number" in style_name or "numbered" in style_name
    return True, level, is_ordered


def _heading_level(paragraph) -> int:
    """Return heading level (1-6) or 0 if not a heading."""
    style = paragraph.style.name if paragraph.style else ""
    match = re.match(r"Heading (\d)", style, re.IGNORECASE)
    if match:
        return int(match.group(1))
    return 0


def paragraph_to_md(paragraph, ordered_counters: dict) -> str:
    """Convert a single paragraph to a Markdown string."""
    text = _runs_to_md(paragraph)
    style = paragraph.style.name if paragraph.style else ""

    # Headings
    level = _heading_level(paragraph)
    if level:
        return f"{'#' * level} {text}\n"

    # Lists
    is_list, indent, is_ordered = _get_list_info(paragraph)
    if is_list:
        prefix = "  " * indent
        if is_ordered:
            ordered_counters[indent] = ordered_counters.get(indent, 0) + 1
            # Reset deeper levels
            for k in list(ordered_counters.keys()):
                if k > indent:
                    del ordered_counters[k]
            bullet = f"{ordered_counters[indent]}."
        else:
            bullet = "-"
        return f"{prefix}{bullet} {text}\n"

    # Code block (style name contains "code")
    if "code" in style.lower():
        return f"```\n{text}\n```\n"

    # Horizontal rule
    if style.lower() in ("horizontal line", "hr"):
        return "---\n"

    # Normal paragraph
    if text.strip():
        return f"{text}\n\n"
    return "\n"


def extract_tables(doc) -> dict:
    """
    Build a map of table element → markdown string so we can
    insert tables in document order.
    """
    table_map = {}
    for table in doc.tables:
        rows = []
        for i, row in enumerate(table.rows):
            cells = [cell.text.replace("\n", " ").strip() for cell in row.cells]
            rows.append("| " + " | ".join(cells) + " |")
            if i == 0:
                # Header separator
                rows.append("| " + " | ".join(["---"] * len(cells)) + " |")
        table_map[table._tbl] = "\n".join(rows) + "\n\n"
    return table_map


def docx_to_markdown(docx_path: Path) -> str:
    """
    Convert a .docx file to a Markdown string using python-docx.
    Handles: headings, bold/italic/underline, ordered & unordered lists,
    tables, code blocks, and images (noted as placeholders).
    """
    doc = Document(str(docx_path))
    table_map = extract_tables(doc)
    visited_tables = set()

    md_lines = []
    ordered_counters: dict = {}

    # Iterate over block-level elements in document order
    body = doc.element.body
    for child in body:
        tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag

        if tag == "p":
            # Find matching paragraph object
            para = next((p for p in doc.paragraphs if p._p is child), None)
            if para is None:
                continue
            md_lines.append(paragraph_to_md(para, ordered_counters))

        elif tag == "tbl":
            if child not in visited_tables:
                visited_tables.add(child)
                md_lines.append(table_map.get(child, ""))

    return "".join(md_lines)


def convert_file(docx_path: Path) -> Path:
    """Convert a single .docx to .md and return the output path."""
    if not docx_path.exists():
        raise FileNotFoundError(f"File not found: {docx_path}")
    if docx_path.suffix.lower() != ".docx":
        raise ValueError(f"Expected a .docx file, got: {docx_path.suffix}")

    print(f"  📄 Converting: {docx_path.name} …", end=" ", flush=True)

    if not DOCX_AVAILABLE:
        raise ImportError(
            "python-docx is not installed. Run: pip3 install python-docx"
        )

    markdown_text = docx_to_markdown(docx_path)

    out_path = OUTPUT_DIR / (docx_path.stem + ".md")
    out_path.write_text(markdown_text, encoding="utf-8")
    print(f"✅  →  {out_path.relative_to(BASE_DIR)}")
    return out_path


def convert_all() -> list:
    """Convert every .docx file in the templates folder."""
    docx_files = sorted(TEMPLATES_DIR.glob("*.docx"))
    if not docx_files:
        print(f"⚠️  No .docx files found in '{TEMPLATES_DIR}'.")
        print("   Add Word documents to the templates/ folder and re-run.")
        return []

    print(f"\n🔍 Found {len(docx_files)} file(s) in '{TEMPLATES_DIR}/':\n")
    results = []
    for path in docx_files:
        try:
            out = convert_file(path)
            results.append(out)
        except Exception as exc:
            print(f"  ❌ Failed to convert {path.name}: {exc}")
    return results


# ── Entry point ───────────────────────────────────────────────────────────────

if __name__ == "__main__":
    print("=" * 55)
    print("  Word → Markdown Converter")
    print("=" * 55)

    if len(sys.argv) > 1:
        # Convert a specific file given as argument
        target = Path(sys.argv[1])
        if not target.is_absolute():
            # Look in templates/ if not an absolute path
            target = TEMPLATES_DIR / target
        try:
            convert_file(target)
        except Exception as e:
            print(f"\n❌ Error: {e}")
            sys.exit(1)
    else:
        # Convert all files in templates/
        results = convert_all()
        if results:
            print(f"\n✨ Done! {len(results)} file(s) saved to '{OUTPUT_DIR}/'.\n")
