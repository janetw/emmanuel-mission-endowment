from pathlib import Path
import json

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
DATA = json.loads((ROOT / "data" / "disbursements.json").read_text(encoding="utf-8"))
DATE = "December 27, 2026"
GREEN = "173B3A"
TEAL = "28746D"
MUTED = "596A65"
GOLD = "C78F42"


def shade(cell, fill):
    properties = cell._tc.get_or_add_tcPr()
    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), fill)
    properties.append(shading)


def page_number(paragraph):
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")
    paragraph._p.append(field)


def new_document(title, subtitle):
    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(.7)
    section.bottom_margin = Inches(.65)
    section.left_margin = Inches(.72)
    section.right_margin = Inches(.72)
    normal = document.styles["Normal"]
    normal.font.name = "Aptos"
    normal.font.size = Pt(10)
    normal.font.color.rgb = RGBColor.from_string("394C48")
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.1
    for name, size, color in [("Title", 30, GREEN), ("Heading 1", 17, GREEN), ("Heading 2", 12, TEAL), ("Heading 3", 10, GREEN)]:
        style = document.styles[name]
        style.font.name = "Georgia" if name != "Heading 3" else "Aptos"
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor.from_string(color)
        style.font.bold = name != "Title"
        style.paragraph_format.keep_with_next = True
        style.paragraph_format.space_before = Pt(12 if name == "Heading 1" else 8)
        style.paragraph_format.space_after = Pt(5)
    header = section.header.paragraphs[0]
    header.text = "EMMANUEL LUTHERAN CHURCH  /  MISSION ENDOWMENT"
    header.runs[0].font.name = "Aptos"
    header.runs[0].font.size = Pt(7)
    header.runs[0].font.bold = True
    header.runs[0].font.color.rgb = RGBColor.from_string(TEAL)
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.add_run(f"{title}  •  {DATE}  •  ")
    page_number(footer)
    for run in footer.runs:
        run.font.size = Pt(7)
        run.font.color.rgb = RGBColor.from_string("71807B")
    eyebrow = document.add_paragraph("PROJECT HANDOFF  /  DECEMBER 2026")
    eyebrow.runs[0].font.size = Pt(8)
    eyebrow.runs[0].font.bold = True
    eyebrow.runs[0].font.color.rgb = RGBColor.from_string(TEAL)
    document.add_paragraph(title, style="Title")
    paragraph = document.add_paragraph(subtitle)
    paragraph.runs[0].font.size = Pt(13)
    paragraph.runs[0].font.color.rgb = RGBColor.from_string(MUTED)
    document.core_properties.title = title
    document.core_properties.subject = subtitle
    document.core_properties.author = "Emmanuel Lutheran Church"
    return document


def heading(document, text, level=1):
    return document.add_heading(text, level=level)


def paragraph(document, text, bold_label=None):
    item = document.add_paragraph()
    if bold_label:
        run = item.add_run(bold_label)
        run.bold = True
        run.font.color.rgb = RGBColor.from_string(GREEN)
    item.add_run(text)
    return item


def bullets(document, items, level=0):
    for text in items:
        item = document.add_paragraph(style="List Bullet" if level == 0 else "List Bullet 2")
        item.add_run(text)
        item.paragraph_format.space_after = Pt(3)


def numbered(document, items):
    for text in items:
        item = document.add_paragraph(style="List Number")
        item.add_run(text)
        item.paragraph_format.space_after = Pt(4)


def callout(document, text):
    table = document.add_table(rows=1, cols=1)
    cell = table.cell(0, 0)
    shade(cell, "E5EFEB")
    item = cell.paragraphs[0]
    run = item.add_run(text)
    run.bold = True
    run.font.color.rgb = RGBColor.from_string(GREEN)
    document.add_paragraph().paragraph_format.space_after = Pt(0)


def code(document, lines):
    table = document.add_table(rows=1, cols=1)
    cell = table.cell(0, 0)
    shade(cell, "F2F1EB")
    item = cell.paragraphs[0]
    for index, line in enumerate(lines):
        run = item.add_run(line + ("\n" if index < len(lines) - 1 else ""))
        run.font.name = "Menlo"
        run.font.size = Pt(8)
        run.font.color.rgb = RGBColor.from_string(GREEN)
    document.add_paragraph().paragraph_format.space_after = Pt(0)


def table(document, headers, rows, widths=None, font_size=8.5):
    result = document.add_table(rows=1, cols=len(headers))
    result.style = "Table Grid"
    result.alignment = WD_TABLE_ALIGNMENT.CENTER
    for index, text in enumerate(headers):
        cell = result.rows[0].cells[index]
        shade(cell, GREEN)
        run = cell.paragraphs[0].add_run(str(text))
        run.bold = True
        run.font.size = Pt(font_size)
        run.font.color.rgb = RGBColor(255, 255, 255)
    for row_index, row in enumerate(rows):
        cells = result.add_row().cells
        for index, value in enumerate(row):
            cells[index].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
            if row_index % 2 == 0:
                shade(cells[index], "F2F1EB")
            run = cells[index].paragraphs[0].add_run(str(value))
            run.font.size = Pt(font_size)
    if widths:
        for row in result.rows:
            for index, width in enumerate(widths):
                row.cells[index].width = Inches(width)
    document.add_paragraph().paragraph_format.space_after = Pt(0)
    return result


def save(document, filename):
    document.save(ROOT / filename)
    print(f"Created {filename}")


def build_restart_guide():
    document = new_document("Mission Endowment Restart Guide", "A concise outline for resuming the interactive dashboard project")
    callout(document, "Start here: the public dashboard and project documents are live and synchronized with GitHub. No GitHub reauthorization is needed to read, share, or edit locally.")
    heading(document, "1. Project links and current state")
    table(document, ["Item", "Current state"], [
        ["Public dashboard", "https://janetw.github.io/emmanuel-mission-endowment/"],
        ["Public repository", "https://github.com/janetw/emmanuel-mission-endowment"],
        ["Latest published commit", "Run git log -1 --oneline. Local main and origin/main were synchronized during this handoff update."],
        ["Hosting", "GitHub Pages, main branch, repository root"],
        ["Local project folder", str(ROOT)],
        ["GitHub access", "Reauthorize only for remote changes, then revoke local access after the final push. The OAuth application may remain listed until manually revoked."],
        ["Source workbook", "ME Distributions Graphs 2005 - 2026_KD.xlsx; the original and previous workbooks remain preserved"],
        ["Data coverage", "341 itemized disbursements, 2005–2026, totaling $508,446"]
    ])
    heading(document, "2. Unpublished local work")
    paragraph(document, "There was no unpublished local work when this handoff refresh began. Always run git status before editing or closing a work session; do not assume the working tree is clean.")
    paragraph(document, "The dashboard, updated source workbook, planning document, restart guide, data review log, collaborator feedback log, and their generator scripts are tracked in the public repository.")
    heading(document, "3. Fastest way to resume")
    numbered(document, [
        "Open the project folder in your terminal and editor.",
        "Run git status and compare local work with the published repository.",
        "Open index.html in a browser for a local dashboard preview.",
        "Review the public dashboard and collect collaborator feedback in the feedback log.",
        "Review Mission_Endowment_Data_Review_Log.docx before altering source data or classifications.",
        "Resolve or explicitly defer data questions; record each decision rather than making silent corrections.",
        "Rebuild and validate after changes.",
        "Commit and push only when ready. Reauthorize GitHub for that deployment work, then revoke access again."
    ])
    heading(document, "4. Next steps: link from the main church website")
    numbered(document, [
        "Complete collaborator review and confirm that the public disbursement data is approved for publication.",
        "Open the live dashboard and verify the Read More panel, filters, map, CSV download, nomination link, and mobile layout.",
        "In Squarespace, open Pages → Service to Neighbor → Edit and edit the first Mission Endowment text block.",
        "Select HERE in ‘View past Emmanuel Mission Endowment disbursements HERE.’ Replace the existing /s/Mission-Endowment-Disbursements-through-2023.pdf link with https://janetw.github.io/emmanuel-mission-endowment/.",
        "Enable Open in new tab and save the page. Leave the nomination link and existing PDF file unchanged; no dashboard embedding is required.",
        "Verify the published page while logged out or in a private browser window. Confirm that HERE opens the dashboard rather than the 2023 PDF, and test desktop, mobile, and keyboard navigation."
    ])
    callout(document, "Separate content decision: the main-site paragraph says first disbursement in 2007, through 2025, more than $460,000, and more than 80 organizations. The dashboard contains 2005–2026 records totaling $508,446 across 97 organizations, while its new history identifies the first distribution in 2005. Reconcile the dates and wording before changing the main paragraph; the link replacement can proceed independently.")
    heading(document, "5. Useful local commands")
    paragraph(document, "Open the project folder:")
    code(document, [f'cd "{ROOT}"', "git status", "open index.html"])
    paragraph(document, "Regenerate dashboard data without changing the workbook:")
    code(document, ["python3 scripts/build_data.py"])
    paragraph(document, "Regenerate the plan and handoff documents:")
    code(document, ["python3 scripts/create_documents.py", "python3 scripts/create_handoff_documents.py"])
    paragraph(document, "Run the current document checks:")
    code(document, ["PYTHONPATH=vendor/python python3 scripts/validate_documents.py"])
    paragraph(document, "Run the current Chromium interaction and accessibility checks in this prepared local folder:")
    code(document, ["PYTHONPATH=vendor/python PLAYWRIGHT_BROWSERS_PATH=vendor/browsers python3 scripts/test_dashboard.py"])
    heading(document, "6. Fresh setup on another computer")
    paragraph(document, "The large local test browser and Python packages are intentionally excluded from Git. After cloning elsewhere, install dependencies and the test browser if needed:")
    code(document, ["python3 -m pip install -r requirements.txt", "python3 -m playwright install chromium"])
    paragraph(document, "The locally prepared folder also contains vendor/python and vendor/browsers. Those directories are machine-local and should not be committed.")
    heading(document, "7. GitHub access workflow")
    bullets(document, [
        "Viewing, sharing, and local editing require no GitHub credentials.",
        "To add access: gh auth login --hostname github.com --git-protocol https --web",
        "Use only the official GitHub device-authorization page and review the requested permissions before approving.",
        "Use access only for this project. The default repo scope is not technically restricted to this repository.",
        "To revoke locally: gh auth logout --hostname github.com --user YOUR-USERNAME",
        "To remove the OAuth application authorization: GitHub → Settings → Applications → Authorized OAuth Apps → GitHub CLI → Revoke.",
        "Full revocation can affect other GitHub CLI sessions on the same account. Verify status with gh auth status."
    ])
    heading(document, "8. Issues awaiting resolution")
    table(document, ["Issue", "Current treatment", "Next decision"], [
        ["Annual-summary difference", "Resolved: itemized and annual totals both equal $508,446 and match in every year.", "Retain reconciliation checks for future workbook updates."],
        ["First-disbursement narrative", "2005/2007 discrepancy disclosed.", "Church confirms the public wording."],
        ["Summary heading", "Resolved: the updated heading says 2005–2026, matching the records.", "No further action unless coverage changes."],
        ["Regions", "Resolved: all 341 records have source classifications; none require inference or remain Unassigned.", "Review classifications in future workbook updates."],
        ["Organization names", "97 distinct trimmed names; whitespace normalized; uncertain aliases not merged.", "Approve or reject alias merges and establish a canonical list."],
        ["Coordinates", "One record is unmapped; supplied coordinates remain unverified.", "Verify locations and supply corrections where appropriate."],
        ["2026 completeness", "All supplied 2026 records included.", "Confirm whether the year is final."],
        ["Collaborator review", "Feedback document prepared.", "Collect, prioritize, and record design decisions."],
        ["Squarespace integration", "Link replacement planned: the standalone dashboard will replace the existing 2023 PDF link; no embedding is required.", "Complete collaborator review, confirm public wording, and publish the Squarespace link after preflight checks."]
    ])
    heading(document, "9. Validation status and remaining checks")
    bullets(document, [
        "Passed: workbook reconciliation, 341-record rendering, filters, linked charts, organization histories, pagination, CSV export, map fallback, desktop/mobile layout, and JavaScript error checks.",
        "Passed: automated desktop and mobile WCAG scans with zero reported violations in the tested Chromium states.",
        "Passed: PDF/Word plan content and structural checks. Automated checks do not constitute human visual inspection.",
        "Still recommended: manual screen-reader testing, Safari and Firefox testing, and human visual review of dashboard and documents.",
        "Before high-traffic production use: review OpenStreetMap tile-service suitability and confirm public-data approval."
    ])
    heading(document, "10. Document map")
    table(document, ["Document or file", "Use"], [
        ["Mission_Endowment_Interactive_Dashboard_Plan.docx", "Full project plan, visualization rationale, implementation, and GitHub access lifecycle."],
        ["Mission_Endowment_Restart_Guide.docx", "Current state and fastest restart path."],
        ["Mission_Endowment_Data_Review_Log.docx", "Issue ownership, decisions, and affected source records."],
        ["Mission_Endowment_Collaborator_Feedback_Log.docx", "Structured design-review feedback and decisions."],
        ["scripts/build_data.py", "Repeatable workbook import and data assertions."],
        ["scripts/test_dashboard.py", "Browser interaction, export, responsive, fallback, and automated accessibility checks."],
        ["validation/", "Local test results and screenshots; excluded from Git."]
    ])
    save(document, "Mission_Endowment_Restart_Guide.docx")


def issue(document, number, title, facts, current, decision, owner="Unassigned", status="Open"):
    heading(document, f"{number}. {title}", 2)
    paragraph(document, facts, "Facts: ")
    paragraph(document, current, "Current dashboard treatment: ")
    paragraph(document, decision, "Decision or action needed: ")
    paragraph(document, f"{owner}; {status}.", "Owner / status: ")


def build_data_review_log():
    document = new_document("Mission Endowment Data Review Log", "Confirmed findings, uncertain items, decisions, and affected workbook records")
    callout(document, "The project owner supplied an updated workbook. The dashboard was rebuilt from that file without silently altering source values. Record future decisions below before changing the workbook, import rules, or dashboard methodology.")
    heading(document, "1. Review controls")
    table(document, ["Field", "Project value"], [
        ["Review date", DATE],
        ["Source workbook", DATA["metadata"]["source"]],
        ["Authoritative dashboard source", "Summary tab itemized rows"],
        ["Itemized records / total", "341 / $508,446"],
        ["Annual-summary total", "$508,446"],
        ["Organization-name handling", "Whitespace normalization only; no uncertain aliases merged"],
        ["Coordinate handling", "Used as supplied; not independently verified"],
        ["Data owner", "Unassigned — church review required"]
    ])
    heading(document, "2. Issues and decisions")
    issue(document, "2.1", "Annual-summary reconciliation", "The updated workbook contains 341 itemized records totaling $508,446. Itemized and annual totals match in every year.", "All headline and filtered totals use itemized rows, and the methodology documents the exact reconciliation.", "Retain the import assertions and repeat reconciliation after every workbook update.", "Updated source workbook", "Resolved")
    table(document, ["Year", "Itemized", "Annual summary", "Difference", "Decision / date"], [["2005–2026", "$508,446.00", "$508,446.00", "$0.00", f"Resolved {DATE}"]])
    issue(document, "2.2", "First-disbursement narrative", "The church website says the first disbursement was in 2007. The workbook contains distributions beginning in 2005.", "The methodology section flags the conflict; coverage is shown as 2005–2026.", "Confirm the historical account and update the website or source interpretation.")
    issue(document, "2.3", "Summary-tab heading", "The updated Summary cell A1 says “Mission Endowment fund dispersal - 2005 through 2026,” matching the itemized records.", "Dashboard coverage is derived from record years and agrees with the heading.", "No further action unless the coverage period changes.", "Updated source workbook", "Resolved")
    issue(document, "2.4", "Regional classifications", "All 341 records have Local, Regional, or National/International classifications in the KD workbook. Eight source classifications changed: rows 83–85 from Local to National/International and rows 174, 175, 177, 268, and 290 from Regional to Local. Region totals are now 143 Local, 89 Regional, and 109 National/International. No records require inference or remain Unassigned.", "Source classifications are displayed directly; the dashboard retains inference logic for possible future missing values.", "Review classifications after future workbook updates. Appendices A and B are intentionally empty for this release.", "KD source workbook", "Resolved")
    issue(document, "2.5", "Organization names and aliases", "There are 97 distinct normalized organization names in itemized rows and 96 entries in the Orgs reference tab. The Orgs tab contains whitespace inconsistencies and selection guidance.", "The dashboard reports distinct trimmed names and does not merge uncertain aliases.", "Establish a reviewed canonical organization list. Explicitly approve or reject each proposed merge; do not infer identity from similar spelling alone.")
    issue(document, "2.6", "Missing and unverified coordinates", "One itemized row has no coordinate pair. All other coordinates are used as supplied and have not been independently verified.", "The unmapped row is counted and disclosed; the map is labeled recipient location, not service reach.", "Verify recorded locations and decide whether to supply the missing coordinates. See Appendix C.")
    issue(document, "2.7", "Completeness of 2026 and future updates", "The supplied workbook includes 2026 records. Whether that year is final has not been confirmed.", "All supplied records through 2026 are included.", "Confirm finality, identify the data owner, and define the annual update/review process.")
    heading(document, "3. Decision register")
    decisions = [
        ["D-01", "Use ME Distributions Graphs 2005 - 2026_updated.xlsx as the dashboard source.", "Project owner supplied file", DATE, "Commit ba3aeda; workbook reconciliation and browser tests passed."],
        ["D-02", "Use ME Distributions Graphs 2005 - 2026_KD.xlsx as the dashboard source and apply its eight revised regional classifications.", "Project owner supplied KD workbook", DATE, "Workbook reconciliation, document checks, and browser tests passed."],
        ["D-03", "Display source G classifications as N — National/International while retaining the original source codes for traceability.", "Project owner", DATE, "Regenerated data, document checks, and browser tests passed."]
    ]
    decisions.extend([[f"D-{index:02d}", "", "", "", ""] for index in range(4, 9)])
    table(document, ["Decision ID", "Decision", "Approved by", "Date", "Implementation / verification"], decisions, font_size=8)
    document.add_page_break()
    heading(document, "Appendix A. Records still Unassigned")
    paragraph(document, "No records remain Unassigned in the updated workbook. Future records without an unambiguous classification will appear here.")
    unassigned = [record for record in DATA["disbursements"] if record["area"] == "U"]
    table(document, ["Source row", "Year", "Organization", "Amount", "Review decision"], [[record["sourceRow"], record["year"], record["organization"], f'${record["amount"]:,.2f}', ""] for record in unassigned], font_size=7.5)
    document.add_page_break()
    heading(document, "Appendix B. Inferred regions requiring review")
    paragraph(document, "No regions were inferred for the updated workbook. Future deterministic inferences will appear here for human review.")
    inferred = [record for record in DATA["disbursements"] if record["areaInferred"]]
    table(document, ["Source row", "Year", "Organization", "Inferred", "Confirmed?"], [[record["sourceRow"], record["year"], record["organization"], DATA["metadata"]["areaDefinitions"][record["area"]], ""] for record in inferred], font_size=7.5)
    document.add_page_break()
    heading(document, "Appendix C. Records without coordinates")
    unmapped = [record for record in DATA["disbursements"] if record["latitude"] is None]
    table(document, ["Source row", "Year", "Organization", "Recorded place", "Coordinate decision"], [[record["sourceRow"], record["year"], record["organization"], ", ".join(filter(None, [record["city"], record["state"], record["country"]])) or "Not recorded", ""] for record in unmapped], font_size=7.5)
    save(document, "Mission_Endowment_Data_Review_Log.docx")


def build_feedback_log():
    document = new_document("Mission Endowment Collaborator Feedback Log", "A structured outline for design review, decisions, and follow-up")
    callout(document, "Review link: https://janetw.github.io/emmanuel-mission-endowment/ — no GitHub account is required to view the public dashboard.")
    heading(document, "1. Review details")
    table(document, ["Field", "Entry"], [
        ["Review period", ""],
        ["Collaborator(s)", ""],
        ["Review facilitator", ""],
        ["Dashboard version / date", ""],
        ["Primary review goal", "Confirm that the dashboard communicates the Mission Endowment story clearly and supports exploration without overwhelming visitors."]
    ])
    heading(document, "2. Suggested review sequence")
    numbered(document, [
        "Read the introduction and headline metrics. Is the program’s purpose clear?",
        "Filter by year, region, country, and search. Are the controls understandable?",
        "Compare annual and cumulative views and switch between dollars and disbursement counts.",
        "Explore the map and its table alternative. Is the recipient-location limitation clear?",
        "Open organization histories and inspect individual disbursements.",
        "Download a filtered CSV and verify that it matches the selected view.",
        "Review on a phone as well as a desktop computer.",
        "Read About this data and identify any wording that needs church review."
    ])
    heading(document, "3. Discussion prompts")
    bullets(document, [
        "Story: Does the page emphasize the most meaningful aspects of the ministry?",
        "Clarity: Are the Local, Regional, and National/International classifications understandable? Is the recipient-location explanation clear?",
        "Visualizations: Are annual, cumulative, regional, organization, and map views useful without duplication?",
        "Terminology: Should “disbursements,” “distributions,” “recipient locations,” or other labels change?",
        "Detail: Is any essential information missing or any view unnecessary?",
        "Accessibility: Are text, controls, tables, contrast, and mobile behavior comfortable to use?",
        "Trust: Are data notes and uncertainties visible and appropriately worded?",
        "Future use: Should this remain a standalone preview or be integrated into the church website?"
    ])
    heading(document, "4. Feedback register")
    paragraph(document, "Use one row per observation. Keep preferences separate from confirmed data corrections; record data issues in the Data Review Log.")
    table(document, ["ID", "Date / reviewer", "Page area", "Observation or request", "Priority", "Decision / owner", "Status"], [[f"F-{index:02d}", "", "", "", "", "", "New"] for index in range(1, 13)], font_size=7.2)
    heading(document, "5. Design decisions")
    table(document, ["Decision", "Approved by", "Date", "Implementation / verification"], [["", "", "", ""] for _ in range(6)], font_size=8)
    heading(document, "6. Parking lot")
    paragraph(document, "Record valuable ideas that should not block the current review:")
    bullets(document, ["", "", "", ""])
    heading(document, "7. Next review")
    table(document, ["Next action", "Owner", "Due date", "Completion"], [["", "", "", ""] for _ in range(4)], font_size=8)
    save(document, "Mission_Endowment_Collaborator_Feedback_Log.docx")


if __name__ == "__main__":
    build_restart_guide()
    build_data_review_log()
    build_feedback_log()
