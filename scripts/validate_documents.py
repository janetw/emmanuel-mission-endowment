from pathlib import Path
import json
import sys

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "vendor" / "python"))
from docx import Document
from pypdf import PdfReader

base = ROOT / "Mission_Endowment_Interactive_Dashboard_Plan"
word = Document(base.with_suffix(".docx"))
word_text = "\n".join(paragraph.text for paragraph in word.paragraphs)
word_text += "\n" + "\n".join(cell.text for table in word.tables for row in table.rows for cell in row.cells)
pdf = PdfReader(base.with_suffix(".pdf"))
pdf_pages = [page.extract_text() for page in pdf.pages]
pdf_text = " ".join("\n".join(pdf_pages).split())
required = [
    "$509,826.55",
    "$509,034.55",
    "$792",
    "Ninety-one",
    "Fifty",
    "41 remain Unassigned",
    "Twelve records",
    "2005/2007",
    "10. Deferred decisions and uncertainty",
    "A public shareable URL cannot be known before"
]
assert all(item in word_text for item in required)
assert all(item in pdf_text for item in required)
assert len(pdf.pages) == 5
assert all(len(text.strip()) > 500 for text in pdf_pages)
assert len(word.tables) == 6
assert len(word.paragraphs) > 50
result = {
    "word": {"status": "passed", "bytes": base.with_suffix(".docx").stat().st_size, "paragraphs": len(word.paragraphs), "tables": len(word.tables)},
    "pdf": {"status": "passed", "bytes": base.with_suffix(".pdf").stat().st_size, "pages": len(pdf.pages), "charactersPerPage": [len(text) for text in pdf_pages]},
    "contentChecks": len(required),
    "visualInspection": "Not performed: the available file viewer does not provide image or PDF input."
}
(ROOT / "validation" / "documents.json").write_text(json.dumps(result, indent=2), encoding="utf-8")
print(json.dumps(result, indent=2))
