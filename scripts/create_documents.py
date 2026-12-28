from pathlib import Path
from html import escape
import sys

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "vendor" / "python"))

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import BaseDocTemplate, Frame, ListFlowable, ListItem, PageTemplate, Paragraph, Spacer, Table, TableStyle
BASENAME = "Mission_Endowment_Interactive_Dashboard_Plan"
TITLE = "Mission Endowment\nInteractive Dashboard"
SUBTITLE = "Project plan, visualization strategy, and data notes"
DATE = "December 2026"

sections = [
    ("1. Project purpose and confirmed scope", [
        ("paragraph", "Create a polished, standalone, responsive website for exploring Emmanuel Lutheran Church Mission Endowment disbursements. The first release is a shareable design preview for collaborators. It does not modify or embed into the existing Squarespace website."),
        ("bullets", [
            "Use the itemized spreadsheet records as the basis for every dashboard calculation.",
            "Preserve the source workbook unchanged and provide a repeatable Excel-to-web data workflow.",
            "Infer a missing Local, Regional, or Global classification only when all classified records for the same trimmed organization name agree; visibly flag inferred values.",
            "Retain ambiguous or unsupported regional classifications as Unassigned.",
            "Normalize whitespace only. Do not merge uncertain organization aliases.",
            "Support desktop and mobile use, keyboard navigation, accessible tables, and filtered CSV export."
        ])
    ]),
    ("2. Program context and audience", [
        ("paragraph", "Emmanuel’s website states that the Mission Endowment was established in 2003 and distributes 5% of the endowment annually to local, regional, and national/international charities nominated by members. The dashboard translates that outward-looking ministry into an explorable record of giving."),
        ("paragraph", "The primary audiences are church members, Mission Endowment leaders, prospective nominators, and design collaborators. The experience should begin with a clear impact story and then allow detailed inspection of organizations, years, places, and individual disbursements.")
    ]),
    ("3. Data review and confirmed findings", [
        ("table", ["Workbook tab", "Review findings"], [
            ["Summary", "342 itemized disbursements covering 2005–2026 and totaling $509,826.55. The tab heading says “2006 through 2026,” although its records include 2005."],
            ["Orgs", "87 organization-name entries. Includes whitespace inconsistencies, possible aliases, and selection guidance such as “please select Global Refuge.” This is a reference list, not an authoritative list of all itemized organizations."],
            ["Fund Bal and Distributions", "Balances for 2004–2026 and annual distributions for 2005–2026 totaling $509,034.55."]
        ]),
        ("bullets", [
            "The itemized total exceeds the annual-summary total by $792: $339 in 2025 and $453 in 2026. The cause is uncertain; no adjustment has been made.",
            "Ninety-one itemized rows originally lacked a region. Fifty received unambiguous inferred classifications; 41 remain Unassigned.",
            "Twelve records have no coordinate pair and cannot be mapped.",
            "The spreadsheet contains records beginning in 2005, while the church website says the first disbursement was in 2007. This narrative discrepancy remains unresolved.",
            "Coordinates and organization aliases have not been independently verified."
        ]),
        ("callout", "Publication rule: headline and filtered totals are calculated from the itemized rows. The annual summary remains available for reconciliation but does not drive the dashboard.")
    ]),
    ("4. Experience and visual design", [
        ("paragraph", "The page uses a warm, church-compatible visual system: deep green, teal, muted gold, cream, and white; serif display typography with readable sans-serif controls; restrained motion; responsive cards; and clear focus states."),
        ("bullets", [
            "A program introduction and prominent itemized total establish context.",
            "Headline metrics show selected dollars, distinct trimmed organization names, disbursements, and represented countries.",
            "Linked filters cover year range, region, country, and free-text search.",
            "A global Dollars/Disbursements toggle changes the measurement used by comparisons.",
            "Active-filter summaries, reset controls, empty states, and descriptive notes keep the exploration understandable.",
            "Detailed tables provide nonvisual counterparts to the charts and map."
        ])
    ]),
    ("5. Visualization and interaction plan", [
        ("table", ["View", "Design and purpose"], [
            ["Annual distributions", "Vertical bars, stacked by Local, Regional, Global, and Unassigned. Selecting a bar focuses the dashboard on that year."],
            ["Cumulative view", "Optional cumulative line within the selected years and filters; communicates long-term growth without autoplay."],
            ["Dollars or counts", "Toggle between dollars and number of disbursements for annual, regional, organization, and map comparisons."],
            ["Regional comparison", "Horizontal bars with values and percentages. Selecting a region isolates it throughout the dashboard."],
            ["Top organizations", "Top 10 horizontal bars for straightforward comparison; organization names open detailed histories."],
            ["Recipient-location map", "Proportional circles aggregate records at identical coordinates. Popups provide organization, place, count, and dollars. A table offers a non-map alternative."],
            ["Organization table", "Searchable through global filters and sortable by name, years, count, or total. Expandable organization histories show individual records."],
            ["Individual records", "Sortable, paginated rows with year, organization, purpose, location, region, inference flag, and amount."],
            ["Filtered export", "Download the current selection as CSV, including inference and source-row fields."]
        ]),
        ("paragraph", "Coordinated filtering connects the year chart, region controls, organization views, map, detailed records, metrics, and CSV export. The dashboard reports the number and value of unmapped records in the current selection.")
    ]),
    ("6. Visualizations intentionally avoided", [
        ("bullets", [
            "Choropleth map: only a small number of countries are represented, and recipient addresses could misleadingly shade entire countries.",
            "Pie charts: bar comparisons are easier to read, especially with small values and an Unassigned category.",
            "Treemap: numerous small organizations would be difficult to compare and label.",
            "3D effects and autoplay animation: these add visual complexity without improving understanding.",
            "Fund-balance chart in the initial release: the requested focus is disbursements, and mixing balances with distributions could confuse the story."
        ])
    ]),
    ("7. Data preparation and transparency", [
        ("bullets", [
            "The import script reads all itemized rows and the annual summary, normalizes whitespace, performs conservative region inference, and generates JSON plus a browser-loadable JavaScript data file.",
            "Validation checks record count, positive amounts, organization presence, coordinate pairs and ranges, workbook total reconciliation, and the known $792 annual-summary difference.",
            "A Methodology section documents coverage, calculation precedence, name handling, inference, missing coordinates, and the 2005/2007 narrative discrepancy.",
            "The map labels points as recipient locations—not necessarily the places where services were delivered.",
            "No missing coordinates or uncertain organization aliases are silently repaired."
        ])
    ]),
    ("8. Implementation architecture", [
        ("paragraph", "The dashboard is a static application with no database or application server. It uses semantic HTML, responsive CSS, vanilla JavaScript, generated local data, and locally hosted Leaflet assets. OpenStreetMap tiles require an internet connection and include attribution; a location table remains available if the map cannot load."),
        ("table", ["File", "Purpose"], [
            ["index.html", "Semantic dashboard structure and content."],
            ["styles.css", "Responsive visual design and accessibility states."],
            ["app.js", "Filtering, charts, tables, map, organization details, and CSV export."],
            ["scripts/build_data.py", "Repeatable workbook import and validation."],
            ["data/disbursements.json", "Portable structured data."],
            ["data/disbursements.js", "Browser data that also works when opening the page locally."],
            ["vendor/", "Locally hosted Leaflet JavaScript and CSS."]
        ])
    ]),
    ("9. Verification and release checklist", [
        ("bullets", [
            "Reconcile the imported 342 records and $509,826.55 total with the workbook.",
            "Verify yearly totals, organization aggregation, all filters, region inference, map grouping, pagination, dialogs, and CSV export.",
            "Test mobile layouts, keyboard operation, readable contrast, accessible names, and no-data states.",
            "Check JavaScript and Python syntax, document rendering, local file availability, and map-failure fallback.",
            "Re-run validation after substantive changes and publish through the confirmed GitHub Pages workflow."
        ])
    ]),
    ("10. Deferred decisions and uncertainty", [
        ("table", ["Item", "Required decision or follow-up"], [
            ["First-disbursement narrative", "Church review is needed to reconcile the website’s 2007 statement with spreadsheet records beginning in 2005."],
            ["Annual-summary difference", "Church review is needed to explain the $339 difference in 2025 and $453 difference in 2026."],
            ["Organization aliases", "Only merge name variants after review; no uncertain aliases are combined in this release."],
            ["Unassigned regions", "Review the remaining 41 records before assigning classifications."],
            ["Coordinates", "Verify recorded locations before adding or correcting coordinates."],
            ["Preview hosting", "Resolved: the public preview is hosted with GitHub Pages at https://janetw.github.io/emmanuel-mission-endowment/ from the main branch of janetw/emmanuel-mission-endowment."],
            ["Squarespace integration", "Deferred. Any later embedding or integration will be handled separately with the website developer."]
        ])
    ]),
    ("11. GitHub access: add, revoke, and current status", [
        ("callout", "Current status — December 26, 2026: the local GitHub CLI OAuth token was revoked and the CLI was logged out after deployment. No active local CLI credential is intentionally retained for this project. The GitHub CLI OAuth application may still appear in GitHub’s Authorized OAuth Apps list until its authorization is manually revoked. The public dashboard remains available regardless of authorization status."),
        ("paragraph", "Recommendation while work continues: leave access revoked between work sessions. Viewing the public dashboard, sharing it with collaborators, and editing local project files require no GitHub authorization. Reauthorize only when remote repository or Pages changes are needed, use access solely for this project, and revoke it again when that deployment work is complete."),
        ("table", ["Task", "Procedure"], [
            ["Add access", "With GitHub CLI installed, run: gh auth login --hostname github.com --git-protocol https --web. Copy the one-time code, open the official https://github.com/login/device page, verify the requested permissions, and authorize. Do not proceed if the URL or permissions are unexpected."],
            ["Revoke the local token", "Run: gh auth logout --hostname github.com --user YOUR-USERNAME. Replace YOUR-USERNAME with the GitHub account name. Confirm the CLI reports that the token was revoked and the account logged out."],
            ["Remove the OAuth authorization", "In GitHub, open Settings → Applications → Authorized OAuth Apps → GitHub CLI → Revoke. This can sign out other GitHub CLI sessions using the same account; use the local logout alone if those sessions must remain active."],
            ["Verify status", "Run gh auth status to check for an active local login. In GitHub, review Settings → Applications → Authorized OAuth Apps. Viewing https://janetw.github.io/emmanuel-mission-endowment/ does not indicate whether authorization remains active."]
        ]),
        ("bullets", [
            "GitHub CLI’s default OAuth login requested gist, read:org, and repo scopes. The repo scope is broad and is not technically limited to this repository.",
            "Project-only use was an operational restriction on actions, not a restriction encoded in the OAuth token.",
            "For future deployments requiring technically repository-limited access, consider a fine-grained personal access token restricted to janetw/emmanuel-mission-endowment with only the permissions required for that task.",
            "Never commit tokens, credential files, or local GitHub CLI configuration. The project’s .gitignore excludes the local tools directory and authentication log."
        ])
    ]),
    ("12. Legal and compliance considerations for an informational nonprofit website", [
        ("paragraph", "General U.S. planning information, not legal advice: applicable federal, state, and international requirements depend on the organization, its activities, and its visitors. A small nonprofit’s purely informational website generally has no special nonprofit-specific design code, but the following areas require review."),
        ("bullets", [
            "Accessibility: ADA obligations may apply, particularly when a website connects to services open to the public. Use WCAG 2.1 or 2.2 AA as the practical design target. Department of Justice guidance: https://www.ada.gov/resources/web-guidance/.",
            "Privacy: a static site without analytics, cookies, accounts, or forms has relatively little privacy exposure, but hosting providers and external services may still receive IP addresses. This dashboard loads OpenStreetMap tiles and links to a Google Form for nominations. Provide a brief privacy and external-services notice identifying those third parties and explaining what occurs when a visitor uses them.",
            "Donations: adding a Donate button or otherwise soliciting contributions can trigger state charitable-registration and disclosure requirements. Review the rules in each applicable state before enabling solicitations.",
            "Financial disclosures: organizations required to file Form 990 generally must make it available for public inspection, but this does not usually require website publication. Churches often have different filing rules. IRS guidance: https://www.irs.gov/charities-non-profits/public-disclosure-and-availability-of-exempt-organization-returns-and-applications-public-disclosure-overview.",
            "Content rights and accuracy: use properly licensed photographs, fonts, maps, and logos; provide required attribution, including OpenStreetMap attribution; and keep organizational and financial statements accurate.",
            "Future data collection: collecting names, email addresses, nominations, donations, or information from children introduces additional privacy, security, consent, and records-handling obligations. Review those requirements before enabling the feature."
        ]),
        ("callout", "Practical baseline for the current informational site: maintain accessibility, accurate content, appropriate attribution, and a short privacy and external-services notice. Obtain jurisdiction-specific legal review before adding donations or substantial personal-data collection.")
    ])
]


def add_cell_shading(cell, fill):
    properties = cell._tc.get_or_add_tcPr()
    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), fill)
    properties.append(shading)


def configure_word(document):
    section = document.sections[0]
    section.top_margin = Inches(.7)
    section.bottom_margin = Inches(.65)
    section.left_margin = Inches(.75)
    section.right_margin = Inches(.75)
    normal = document.styles["Normal"]
    normal.font.name = "Aptos"
    normal.font.size = Pt(10)
    normal.font.color.rgb = RGBColor(57, 76, 72)
    normal.paragraph_format.space_after = Pt(7)
    normal.paragraph_format.line_spacing = 1.12
    for name, size, color in [("Title", 34, "173B3A"), ("Heading 1", 18, "173B3A"), ("Heading 2", 12, "28746D")]:
        style = document.styles[name]
        style.font.name = "Georgia"
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor.from_string(color)
        style.font.bold = name != "Title"
    document.styles["Heading 1"].paragraph_format.space_before = Pt(15)
    document.styles["Heading 1"].paragraph_format.space_after = Pt(7)
    document.styles["Heading 1"].paragraph_format.keep_with_next = True
    header = section.header.paragraphs[0]
    header.text = "EMMANUEL LUTHERAN CHURCH  /  MISSION ENDOWMENT"
    header.style = document.styles["Caption"]
    header.runs[0].font.color.rgb = RGBColor.from_string("28746D")
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.add_run("Interactive Dashboard Project Plan  •  December 2026  •  ")
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")
    footer._p.append(field)
    for run in footer.runs:
        run.font.size = Pt(8)
        run.font.color.rgb = RGBColor.from_string("71807B")


def build_word():
    document = Document()
    configure_word(document)
    eyebrow = document.add_paragraph("PROJECT BRIEF  /  DECEMBER 2026")
    eyebrow.runs[0].font.bold = True
    eyebrow.runs[0].font.size = Pt(9)
    eyebrow.runs[0].font.color.rgb = RGBColor.from_string("28746D")
    title = document.add_paragraph(style="Title")
    title.add_run("Mission Endowment\n")
    run = title.add_run("Interactive Dashboard")
    run.font.color.rgb = RGBColor.from_string("28746D")
    subtitle = document.add_paragraph(SUBTITLE)
    subtitle.runs[0].font.size = Pt(15)
    subtitle.runs[0].font.color.rgb = RGBColor.from_string("64736F")
    summary = document.add_table(rows=1, cols=3)
    summary.alignment = WD_TABLE_ALIGNMENT.CENTER
    for cell, value, label in zip(summary.rows[0].cells, ["$509,826.55", "342", "2005–2026"], ["ITEMIZED TOTAL", "DISBURSEMENTS", "COVERAGE"]):
        add_cell_shading(cell, "173B3A")
        paragraph = cell.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        value_run = paragraph.add_run(value + "\n")
        value_run.font.name = "Georgia"
        value_run.font.size = Pt(18)
        value_run.font.color.rgb = RGBColor(255, 255, 255)
        label_run = paragraph.add_run(label)
        label_run.font.size = Pt(7)
        label_run.font.color.rgb = RGBColor.from_string("E9C68E")
    document.add_paragraph("Prepared as a collaborator preview brief. Confirmed facts are separated from unresolved data questions and deferred decisions.")
    for heading, blocks in sections:
        document.add_heading(heading, level=1)
        for block in blocks:
            kind = block[0]
            if kind == "paragraph":
                document.add_paragraph(block[1])
            elif kind == "bullets":
                for item in block[1]:
                    paragraph = document.add_paragraph(style="List Bullet")
                    paragraph.add_run(item)
                    paragraph.paragraph_format.space_after = Pt(4)
            elif kind == "callout":
                table = document.add_table(rows=1, cols=1)
                cell = table.cell(0, 0)
                add_cell_shading(cell, "E5EFEB")
                paragraph = cell.paragraphs[0]
                run = paragraph.add_run(block[1])
                run.font.bold = True
                run.font.color.rgb = RGBColor.from_string("173B3A")
            elif kind == "table":
                headers, rows = block[1], block[2]
                table = document.add_table(rows=1, cols=len(headers))
                table.style = "Table Grid"
                table.alignment = WD_TABLE_ALIGNMENT.CENTER
                for index, header in enumerate(headers):
                    cell = table.rows[0].cells[index]
                    add_cell_shading(cell, "173B3A")
                    run = cell.paragraphs[0].add_run(header)
                    run.font.bold = True
                    run.font.color.rgb = RGBColor(255, 255, 255)
                    run.font.size = Pt(9)
                for row_index, row in enumerate(rows):
                    cells = table.add_row().cells
                    for index, value in enumerate(row):
                        if row_index % 2 == 0:
                            add_cell_shading(cells[index], "F2F1EB")
                        cells[index].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
                        run = cells[index].paragraphs[0].add_run(value)
                        run.font.size = Pt(8.5)
                document.add_paragraph().paragraph_format.space_after = Pt(0)
    document.save(ROOT / f"{BASENAME}.docx")


def build_pdf():
    output = ROOT / f"{BASENAME}.pdf"
    document = BaseDocTemplate(str(output), pagesize=letter, rightMargin=.65 * inch, leftMargin=.65 * inch, topMargin=.7 * inch, bottomMargin=.65 * inch, title="Mission Endowment Interactive Dashboard Project Plan", author="Emmanuel Lutheran Church")
    frame = Frame(document.leftMargin, document.bottomMargin, document.width, document.height, id="body")

    def decorate(canvas, doc):
        canvas.saveState()
        canvas.setFillColor(colors.HexColor("#28746d"))
        canvas.setFont("Helvetica-Bold", 7)
        canvas.drawString(doc.leftMargin, letter[1] - 30, "EMMANUEL LUTHERAN CHURCH  /  MISSION ENDOWMENT")
        canvas.setFillColor(colors.HexColor("#71807b"))
        canvas.setFont("Helvetica", 7)
        canvas.drawCentredString(letter[0] / 2, 25, f"Interactive Dashboard Project Plan  •  December 2026  •  {doc.page}")
        canvas.restoreState()

    document.addPageTemplates([PageTemplate(id="main", frames=frame, onPage=decorate)])
    styles = getSampleStyleSheet()
    body = ParagraphStyle("Body", parent=styles["BodyText"], fontName="Helvetica", fontSize=9.2, leading=13, textColor=colors.HexColor("#394c48"), spaceAfter=7)
    eyebrow = ParagraphStyle("Eyebrow", parent=body, fontName="Helvetica-Bold", fontSize=7.5, textColor=colors.HexColor("#28746d"), spaceAfter=22)
    title = ParagraphStyle("Title", parent=styles["Title"], fontName="Times-Roman", fontSize=34, leading=36, textColor=colors.HexColor("#173b3a"), alignment=0, spaceAfter=14)
    subtitle = ParagraphStyle("Subtitle", parent=body, fontSize=14, leading=18, textColor=colors.HexColor("#64736f"), spaceAfter=25)
    heading = ParagraphStyle("Heading", parent=styles["Heading2"], fontName="Times-Bold", fontSize=16, leading=20, textColor=colors.HexColor("#173b3a"), spaceBefore=15, spaceAfter=8, keepWithNext=True)
    small = ParagraphStyle("Small", parent=body, fontSize=7.8, leading=10.5, spaceAfter=0)
    header = ParagraphStyle("Header", parent=small, fontName="Helvetica-Bold", textColor=colors.white)
    callout = ParagraphStyle("Callout", parent=body, fontName="Helvetica-Bold", textColor=colors.HexColor("#173b3a"), spaceAfter=0)
    story = [
        Paragraph("PROJECT BRIEF  /  DECEMBER 2026", eyebrow),
        Paragraph("Mission Endowment<br/><font color='#28746d'>Interactive Dashboard</font>", title),
        Paragraph(SUBTITLE, subtitle)
    ]
    metric_data = []
    for value, label in [("$509,826.55", "ITEMIZED TOTAL"), ("342", "DISBURSEMENTS"), ("2005–2026", "COVERAGE")]:
        metric_data.append(Paragraph(f"<para alignment='center'><font name='Times-Roman' size='18' color='white'>{value}</font><br/><font name='Helvetica-Bold' size='6.5' color='#e9c68e'>{label}</font></para>", body))
    metrics = Table([metric_data], colWidths=[document.width / 3] * 3)
    metrics.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#173b3a")), ("TOPPADDING", (0, 0), (-1, -1), 14), ("BOTTOMPADDING", (0, 0), (-1, -1), 14), ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]))
    story.extend([metrics, Spacer(1, 16), Paragraph("Prepared as a collaborator preview brief. Confirmed facts are separated from unresolved data questions and deferred decisions.", body)])
    for section_heading, blocks in sections:
        story.append(Paragraph(escape(section_heading), heading))
        for block in blocks:
            kind = block[0]
            if kind == "paragraph":
                story.append(Paragraph(escape(block[1]), body))
            elif kind == "bullets":
                items = [ListItem(Paragraph(escape(item), body), leftIndent=12) for item in block[1]]
                story.append(ListFlowable(items, bulletType="bullet", start="circle", bulletFontName="Helvetica", bulletFontSize=6, bulletColor=colors.HexColor("#c78f42"), leftIndent=15, spaceAfter=5))
            elif kind == "callout":
                table = Table([[Paragraph(escape(block[1]), callout)]], colWidths=[document.width])
                table.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#e5efeb")), ("BOX", (0, 0), (-1, -1), .5, colors.HexColor("#c7d8d2")), ("LEFTPADDING", (0, 0), (-1, -1), 12), ("RIGHTPADDING", (0, 0), (-1, -1), 12), ("TOPPADDING", (0, 0), (-1, -1), 10), ("BOTTOMPADDING", (0, 0), (-1, -1), 10)]))
                story.append(table)
            elif kind == "table":
                headers, rows = block[1], block[2]
                data = [[Paragraph(escape(item), header) for item in headers]]
                data.extend([[Paragraph(escape(item), small) for item in row] for row in rows])
                table = Table(data, colWidths=[document.width * .25, document.width * .75], repeatRows=1, hAlign="LEFT")
                commands = [("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#173b3a")), ("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 8), ("RIGHTPADDING", (0, 0), (-1, -1), 8), ("TOPPADDING", (0, 0), (-1, -1), 7), ("BOTTOMPADDING", (0, 0), (-1, -1), 7), ("LINEBELOW", (0, 1), (-1, -1), .35, colors.HexColor("#dfe2dc"))]
                for index in range(1, len(data)):
                    if index % 2 == 1:
                        commands.append(("BACKGROUND", (0, index), (-1, index), colors.HexColor("#f2f1eb")))
                table.setStyle(TableStyle(commands))
                story.extend([table, Spacer(1, 5)])
    document.build(story)


if __name__ == "__main__":
    build_word()
    build_pdf()
    print(f"Created {BASENAME}.docx and {BASENAME}.pdf")
