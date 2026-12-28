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
    "$508,446",
    "341 itemized disbursements",
    "All 341 records",
    "No regions were inferred and none remain Unassigned",
    "One record has no coordinate pair",
    "2005/2007",
    "10. Deferred decisions and uncertainty",
    "11. GitHub access: add, revoke, and current status",
    "the local GitHub CLI OAuth token was revoked",
    "gh auth login --hostname github.com --git-protocol https --web",
    "Settings → Applications → Authorized OAuth Apps → GitHub CLI → Revoke",
    "12. Legal and compliance considerations for an informational nonprofit website",
    "General U.S. planning information, not legal advice",
    "WCAG 2.1 or 2.2 AA",
    "OpenStreetMap tiles and links to a Google Form",
    "state charitable-registration and disclosure requirements",
    "Form 990",
    "Practical baseline for the current informational site"
]
assert all(item in word_text for item in required)
assert all(item in pdf_text for item in required)
assert len(pdf.pages) >= 5
assert all(len(text.strip()) > 500 for text in pdf_pages)
assert len(word.tables) == 9
assert len(word.paragraphs) > 50

handoff = {}
handoff_requirements = {
    "Mission_Endowment_Restart_Guide.docx": ["1. Project links and current state", "4. Next steps: link from the main church website", "https://janetw.github.io/emmanuel-mission-endowment/", "5. Useful local commands", "7. GitHub access workflow", "8. Issues awaiting resolution", "10. Document map", "341 itemized disbursements, 2005–2026, totaling $508,446", "ME Distributions Graphs 2005 - 2026_KD.xlsx", "There was no unpublished local work"],
    "Mission_Endowment_Data_Review_Log.docx": ["2.1. Annual-summary reconciliation", "ME Distributions Graphs 2005 - 2026_KD.xlsx", "143 Local, 89 Regional, and 109 National/International", "Appendix A. Records still Unassigned", "Appendix B. Inferred regions requiring review", "Appendix C. Records without coordinates", "341 / $508,446", "No records remain Unassigned", "One itemized row has no coordinate pair"],
    "Mission_Endowment_Collaborator_Feedback_Log.docx": ["2. Suggested review sequence", "3. Discussion prompts", "4. Feedback register", "5. Design decisions"]
}
for filename, phrases in handoff_requirements.items():
    path = ROOT / filename
    document = Document(path)
    text = "\n".join(item.text for item in document.paragraphs)
    text += "\n" + "\n".join(cell.text for table in document.tables for row in table.rows for cell in row.cells)
    assert all(phrase in text for phrase in phrases)
    handoff[filename] = {"status": "passed", "bytes": path.stat().st_size, "paragraphs": len(document.paragraphs), "tables": len(document.tables)}

data_document = Document(ROOT / "Mission_Endowment_Data_Review_Log.docx")
assert len(data_document.tables[4].rows) == 1
assert len(data_document.tables[5].rows) == 1
assert len(data_document.tables[6].rows) == 2
feedback_document = Document(ROOT / "Mission_Endowment_Collaborator_Feedback_Log.docx")
assert len(feedback_document.tables[2].rows) == 13

result = {
    "word": {"status": "passed", "bytes": base.with_suffix(".docx").stat().st_size, "paragraphs": len(word.paragraphs), "tables": len(word.tables)},
    "pdf": {"status": "passed", "bytes": base.with_suffix(".pdf").stat().st_size, "pages": len(pdf.pages), "charactersPerPage": [len(text) for text in pdf_pages]},
    "handoffDocuments": handoff,
    "contentChecks": len(required),
    "visualInspection": "Not performed: the available file viewer does not provide image or PDF input."
}
(ROOT / "validation" / "documents.json").write_text(json.dumps(result, indent=2), encoding="utf-8")
print(json.dumps(result, indent=2))
