"""
create_sample_docx.py
----------------------
Creates a sample Word document in templates/ so you can immediately
test the word_to_markdown.py converter.
"""

from pathlib import Path
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

TEMPLATES_DIR = Path(__file__).parent / "templates"
TEMPLATES_DIR.mkdir(exist_ok=True)

doc = Document()

# ── Title ─────────────────────────────────────────────────────────────────────
doc.add_heading("Project Documentation Template", level=1)

# ── Intro paragraph ───────────────────────────────────────────────────────────
intro = doc.add_paragraph()
intro.add_run("This document was generated automatically. It demonstrates ")
intro.add_run("bold text").bold = True
intro.add_run(", ")
run_italic = intro.add_run("italic text")
run_italic.italic = True
intro.add_run(", and ")
run_both = intro.add_run("bold + italic")
run_both.bold = True
run_both.italic = True
intro.add_run(" formatting.")

# ── Section 1 ─────────────────────────────────────────────────────────────────
doc.add_heading("1. Overview", level=2)
doc.add_paragraph(
    "This section provides a high-level overview of the project goals, "
    "scope, and key deliverables."
)

# ── Section 2 ─────────────────────────────────────────────────────────────────
doc.add_heading("2. Requirements", level=2)
doc.add_heading("2.1 Functional Requirements", level=3)

for item in [
    "The system shall accept .docx files as input.",
    "The system shall produce valid Markdown (.md) output.",
    "Headings, lists, tables, and inline formatting must be preserved.",
]:
    doc.add_paragraph(item, style="List Bullet")

doc.add_heading("2.2 Non-Functional Requirements", level=3)
for i, item in enumerate([
    "Processing time under 2 seconds per file.",
    "Output files must be UTF-8 encoded.",
    "The tool must run on Python 3.8+.",
], start=1):
    doc.add_paragraph(item, style="List Number")

# ── Section 3 ─────────────────────────────────────────────────────────────────
doc.add_heading("3. Architecture", level=2)
doc.add_paragraph(
    "The converter is split into three stages:"
)

for stage in ["Parsing — read the .docx binary", "Transformation — map Word styles to MD", "Serialisation — write the .md file"]:
    doc.add_paragraph(stage, style="List Bullet")

# ── Table ─────────────────────────────────────────────────────────────────────
doc.add_heading("4. Supported Formatting", level=2)
table = doc.add_table(rows=1, cols=3)
table.style = "Light List Accent 1"
hdr = table.rows[0].cells
hdr[0].text = "Feature"
hdr[1].text = "Word Style"
hdr[2].text = "Markdown Output"

rows_data = [
    ("Heading 1",      "Heading 1",       "# Title"),
    ("Heading 2",      "Heading 2",       "## Section"),
    ("Bold",           "Character: Bold", "**bold**"),
    ("Italic",         "Character: Italic", "*italic*"),
    ("Bullet list",    "List Bullet",     "- item"),
    ("Ordered list",   "List Number",     "1. item"),
    ("Table",          "Table Grid",      "| col |"),
]
for feature, word_style, md_output in rows_data:
    row = table.add_row().cells
    row[0].text = feature
    row[1].text = word_style
    row[2].text = md_output

# ── Code-style paragraph ──────────────────────────────────────────────────────
doc.add_heading("5. Usage Example", level=2)
doc.add_paragraph("Run the converter with:")
code_para = doc.add_paragraph("python3 word_to_markdown.py", style="Normal")
code_para.runs[0].font.name = "Courier New"
code_para.runs[0].font.size = Pt(11)

# ── Closing ───────────────────────────────────────────────────────────────────
doc.add_heading("6. Conclusion", level=2)
doc.add_paragraph(
    "The Word-to-Markdown converter simplifies documentation workflows "
    "by enabling authors to write in Microsoft Word and publish in "
    "Markdown-based systems such as GitHub, MkDocs, or Notion."
)

# ── Save ─────────────────────────────────────────────────────────────────────
out = TEMPLATES_DIR / "sample_document.docx"
doc.save(str(out))
print(f"✅ Sample document created: {out}")
