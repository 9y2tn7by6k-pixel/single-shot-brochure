"""Creates brochure_data.xlsx (the input control sheet) with sample rows.

Run once to (re)create a blank-ish starter workbook:
    python _engine/make_template.py            # writes brochure_data.xlsx (refuses to overwrite)
    python _engine/make_template.py --force    # overwrite

The column definitions here are the single source of truth for what build.py reads.
"""
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "brochure_data.xlsx"

INK = "1E2A33"
ACCENT = "C8662B"
PAPER = "F4F1EA"
HEAD_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
HEAD_FILL = PatternFill("solid", fgColor=INK)
KEY_FILL = PatternFill("solid", fgColor="E7E2D6")
SAMPLE_FILL = PatternFill("solid", fgColor="FFF4D6")
THIN = Side(style="thin", color="CFC8B8")
BORDER = Border(bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")

LISTS = {
    "YesNo": ["Yes", "No"],
    "ClientType": ["Federal", "State", "Local", "Tribal", "Private"],
    "Sector": ["Buildings", "Roads & Bridges", "Sitework", "Water & Sewer", "Renovation", "Other"],
    "Role": ["Prime / General Contractor", "Subcontractor", "Self-Perform", "Joint Venture", "Key Personnel (prior firm)"],
    "Delivery": ["Design-Bid-Build", "Design-Build", "CM/GC", "IDIQ / Task Order", "Job Order Contract", "Negotiated", "Other"],
    "Status": ["Active", "Pending", "Pursuing", "Not started", "N/A"],
    "Icon": ["building", "road", "excavator", "water", "hardhat", "clipboard", "hammer", "bridge", "leaf", "shield", "star", "map"],
    "HeadingFont": ["Anton", "Archivo Black", "Montserrat"],
    "HighlightType": ["Stat", "Differentiator"],
    "CredType": ["Registration", "Certification", "Bonding & Insurance", "NAICS"],
    "BodyFont": ["Inter", "DM Sans", "Source Sans 3"],
}

# ---------------------------------------------------------------------------
# Sheet definitions: (sheet name, kind, columns, rows)
# kind "kv" = Field | Value | Notes (one setting per row)
# kind "table" = header row + one record per row
# Column spec: (header, width, list-name-or-None, help text)
# ---------------------------------------------------------------------------

PROFILE = [
    ("— BRAND & DISPLAY —", "", ""),
    ("Draft Mode", "Yes", "Yes = 'DRAFT – SAMPLE CONTENT' banner on PDF and website. Set to No when content is real."),
    ("Brand Name", "Single Shot Construction", "Name as shown on cover / header."),
    ("Wordmark Line 1", "SINGLE SHOT", "Text logo, used until photos/logo.png (or .svg) exists."),
    ("Wordmark Line 2", "CONSTRUCTION", ""),
    ("Color – Dark", "#1E2A33", "Main dark color. Hex code."),
    ("Color – Accent", "#C8662B", "Highlight color (rules, numbers, buttons)."),
    ("Color – Secondary", "#4F6B5A", "Second color (tags)."),
    ("Color – Paper", "#F4F1EA", "Light background color."),
    ("Heading Font", "Anton", "Anton | Archivo Black | Montserrat"),
    ("Body Font", "Inter", "Inter | DM Sans | Source Sans 3"),
    ("Edition Date", "December 2026", "Shown on the PDF cover."),
    ("Website URL", "", "e.g. https://singleshotconstruction.com – printed on PDFs."),
    ("Show Map on Website", "Yes", "Map of projects that have latitude/longitude."),
    ("— COMPANY —", "", ""),
    ("Legal Name", "Single Shot Construction [confirm legal entity name, e.g. LLC]", "Must match SAM.gov exactly."),
    ("Tagline", "Built right the first time.", "[SAMPLE – replace]"),
    ("Headline", "Public works and commercial construction across Montana", "Big headline on page 2 / website."),
    ("Overview", "Single Shot Construction is a Native American majority-owned Montana construction company serving federal, state, local and tribal owners as well as private clients. We build and renovate buildings, roads, sitework, and water and sewer infrastructure – self-performing core work or managing qualified subcontractors as general contractor. [SAMPLE – edit]", "2–4 sentences."),
    ("Mission", "Deliver public infrastructure that communities can count on – on schedule, on budget, and done right the first time. [SAMPLE]", "Optional."),
    ("Service Area", "Montana statewide, including tribal lands", ""),
    ("Year Founded", "", ""),
    ("— CONTACT —", "", ""),
    ("Street Address", "", ""),
    ("City / State / ZIP", "Whitefish, MT", ""),
    ("Main Phone", "(406) 000-0000", ""),
    ("Main Email", "info@example.com", "Also where the website 'Email us' button goes."),
    ("Primary Contact Name", "[Name]", "Shown on cover, capability statement and back page."),
    ("Primary Contact Title", "[Title]", ""),
    ("Primary Contact Phone", "(406) 000-0000", ""),
    ("Primary Contact Email", "name@example.com", ""),
]

HIGHLIGHT_COLS = [
    ("Type", 14, "HighlightType", "Stat = big number band. Differentiator = 'Why us' point."),
    ("Title", 34, None, "Stat: the number (25+). Differentiator: short heading."),
    ("Text", 70, None, "Stat: label. Differentiator: 1–2 sentences."),
    ("Show", 8, "YesNo", ""),
    ("Sort", 7, None, "Order within its type."),
]
HIGHLIGHTS = [
    ["Stat", "00+", "Years combined leadership experience [SAMPLE]", "Yes", 1],
    ["Stat", "4", "Core public-works sectors", "Yes", 2],
    ["Stat", "100%", "Montana-based crews [SAMPLE]", "Yes", 3],
    ["Stat", "$0M", "Single-project bonding [SAMPLE]", "Yes", 4],
    ["Differentiator", "Native American majority-owned", "Eligible partner for Buy Indian Act and tribal-preference procurements as certifications are completed. [SAMPLE – confirm]", "Yes", 1],
    ["Differentiator", "Self-perform or GC", "We self-perform core scopes and manage qualified subcontractors, so owners get one accountable team. [SAMPLE]", "Yes", 2],
    ["Differentiator", "Local to Northwest Montana", "Crews and leadership live where we build – faster mobilization and real accountability. [SAMPLE]", "Yes", 3],
    ["Differentiator", "Engineering discipline", "Leadership background in chemical engineering and high-tech manufacturing brings process control, QA and data-driven scheduling to every job. [SAMPLE – edit]", "Yes", 4],
]

SERVICES_COLS = [
    ("Service", 32, None, "Name of the service / competency."),
    ("Description", 70, None, "1–2 sentences."),
    ("Icon", 12, "Icon", "Pick from list."),
    ("Delivery", 18, None, "e.g. Self-perform / GC-managed."),
    ("Show", 8, "YesNo", ""),
    ("Sort", 7, None, ""),
]
SERVICES = [
    ["Buildings", "New construction, additions and renovations of civic, institutional and commercial buildings.", "building", "GC / Self-perform", "Yes", 1],
    ["Roads & Bridges", "Roadway reconstruction, paving, grading, drainage and minor structures.", "road", "GC-managed", "Yes", 2],
    ["Sitework & Earthwork", "Excavation, grading, utilities, erosion control and site improvements.", "excavator", "Self-perform", "Yes", 3],
    ["Water & Sewer", "Water mains, sewer lines, lift stations and related structures.", "water", "GC / Self-perform", "Yes", 4],
    ["Construction Management", "Scheduling, cost control, QA/QC and owner reporting on public projects.", "clipboard", "", "Yes", 5],
    ["Safety & Compliance", "Written safety program, Davis-Bacon certified payroll, and TERO coordination.", "shield", "", "Yes", 6],
]

CREDENTIALS_COLS = [
    ("Type", 14, "CredType", "Registration / Certification / Bonding & Insurance / NAICS"),
    ("Item", 34, None, "Name, or the 6-digit code for NAICS."),
    ("Value", 44, None, "What prints. For NAICS: the code title."),
    ("Status", 13, "Status", "Only Active (or blank) rows print."),
    ("Show", 8, "YesNo", ""),
    ("Primary NAICS", 10, "YesNo", "NAICS rows only: mark one."),
    ("Notes", 46, None, "Internal only – never printed (but visible if the repository is public)."),
]
CREDENTIALS = [
    ["Registration", "UEI (SAM.gov)", "", "Not started", "Yes", "", "Unique Entity ID from SAM.gov."],
    ["Registration", "CAGE Code", "", "Not started", "Yes", "", "Issued with SAM.gov registration."],
    ["Registration", "Montana Contractor Registration #", "", "Not started", "Yes", "", "MT Dept. of Labor & Industry."],
    ["Certification", "Business Size", "Small Business", "Active", "Yes", "", "Confirm against SBA size standard for primary NAICS."],
    ["Certification", "Ownership", "Native American majority-owned", "Active", "Yes", "", "Confirm wording."],
    ["Certification", "SBA 8(a)", "Certified", "Pursuing", "No", "", "Prints only when Status = Active."],
    ["Certification", "Indian Small Business Economic Enterprise (ISBEE)", "Certified", "Pursuing", "No", "", "Buy Indian Act (BIA/IHS)."],
    ["Certification", "DBE – Montana DOT", "Certified", "Not started", "No", "", ""],
    ["Bonding & Insurance", "Bonding Capacity – Single Project", "", "Not started", "Yes", "", "From surety letter."],
    ["Bonding & Insurance", "Bonding Capacity – Aggregate", "", "Not started", "Yes", "", ""],
    ["Bonding & Insurance", "EMR", "", "Not started", "No", "", "Show once favorable."],
    ["NAICS", "236220", "Commercial and Institutional Building Construction", "Active", "Yes", "Yes", "Confirm codes against your SAM.gov registration."],
    ["NAICS", "237310", "Highway, Street, and Bridge Construction", "Active", "Yes", "No", ""],
    ["NAICS", "237110", "Water and Sewer Line and Related Structures Construction", "Active", "Yes", "No", ""],
    ["NAICS", "238910", "Site Preparation Contractors", "Active", "Yes", "No", ""],
]

PROJECT_COLS = [
    ("ID", 8, None, "Unique short ID, e.g. P001. Photos are matched by this ID (P001-hero.jpg, P001-1.jpg, P001-before.jpg)."),
    ("Show", 8, "YesNo", "Publish this project?"),
    ("Featured", 10, "YesNo", "Full page in the PDF + large card on the website."),
    ("Sort", 7, None, "Order (1 = first)."),
    ("Project Name", 38, None, ""),
    ("Client / Owner", 30, None, ""),
    ("Client Type", 12, "ClientType", ""),
    ("Sector", 16, "Sector", ""),
    ("Role", 24, "Role", "Use 'Key Personnel (prior firm)' for projects your principals led at another company."),
    ("Performed By", 30, None, "For prior-firm work, e.g. 'J. Smith as PM at ABC Builders'."),
    ("City", 16, None, ""),
    ("State", 7, None, ""),
    ("Latitude", 11, None, "For the website map (right-click a spot in Google Maps to copy)."),
    ("Longitude", 11, None, ""),
    ("Year Completed", 10, None, "Or 'In progress'."),
    ("Contract Value", 14, None, "Dollars, e.g. 1250000. Blank = hidden."),
    ("Size / Quantity", 22, None, "e.g. 12,000 sq ft or 2.4 miles."),
    ("Delivery Method", 18, "Delivery", ""),
    ("Summary", 60, None, "1–2 sentences."),
    ("Scope", 60, None, "Bullets: one per line (Alt+Enter) or separated by ';'."),
    ("Highlights", 60, None, "Results. One per line or ';'."),
    ("Reference Name", 20, None, "PDF only, and only when Show Reference = Yes."),
    ("Reference Title / Org", 26, None, ""),
    ("Reference Phone / Email", 26, None, ""),
    ("Show Reference", 10, "YesNo", ""),
    ("Tags", 18, None, "Optional comma list used by Editions, e.g. gov, water."),
]
PROJECTS = [
    ["P001", "Yes", "Yes", 1, "SAMPLE – Municipal Water Main Replacement", "City of Example (sample)", "Local", "Water & Sewer", "Prime / General Contractor", "Single Shot Construction", "Kalispell", "MT", 48.1958, -114.3129, "2026", 1850000, "6,200 LF of 8\"–12\" main", "Design-Bid-Build",
     "Replaced aging cast-iron water main and services through a residential neighborhood while keeping customers in service. [SAMPLE DATA]",
     "Open-cut installation of ductile iron main;Temporary bypass water service;Service reconnections and curb stops;Full-depth pavement restoration",
     "Completed 3 weeks ahead of schedule [sample];Zero lost-time incidents [sample]",
     "[Name]", "Public Works Director", "(406) 000-0000", "No", "gov, water"],
    ["P002", "Yes", "Yes", 2, "SAMPLE – Community Center Renovation", "Example Tribal Housing Authority (sample)", "Tribal", "Buildings", "Prime / General Contractor", "Single Shot Construction", "Browning", "MT", 48.5569, -113.0134, "2026", 940000, "8,400 sq ft", "Negotiated",
     "Interior and envelope renovation of an occupied community building, phased to keep programs running. [SAMPLE DATA]",
     "Roof replacement and insulation upgrade;ADA restroom and entry upgrades;New HVAC and LED lighting;Phased work around occupied areas",
     "TERO hiring goals met [sample];Delivered within budget [sample]",
     "[Name]", "Executive Director", "(406) 000-0000", "No", "gov, tribal"],
    ["P003", "Yes", "Yes", 3, "SAMPLE – County Road Reconstruction", "Example County (sample)", "Local", "Roads & Bridges", "Key Personnel (prior firm)", "[Principal] as Project Manager at [Prior Firm]", "Columbia Falls", "MT", 48.3725, -114.1814, "2024", 3200000, "2.4 miles", "Design-Bid-Build",
     "Full-depth reconstruction of a rural collector road including drainage and culvert replacement. Performed by key personnel at a prior firm. [SAMPLE DATA]",
     "Reclamation and base stabilization;Culvert replacement;Asphalt paving and striping;Traffic control",
     "Opened to traffic before winter shutdown [sample]",
     "", "", "", "No", "gov, roads"],
    ["P004", "Yes", "No", 4, "SAMPLE – Fire Station Site Improvements", "Example Rural Fire District (sample)", "Local", "Sitework", "Self-Perform", "Single Shot Construction", "Whitefish", "MT", 48.4111, -114.3376, "In progress", 410000, "1.8 acres", "Design-Bid-Build",
     "Grading, drainage and paving for a new apparatus bay and parking. [SAMPLE DATA]",
     "Earthwork and grading;Storm drainage;Concrete aprons", "",
     "", "", "", "No", "gov, sitework"],
    ["P005", "Yes", "No", 5, "SAMPLE – Retail Tenant Improvement", "Private owner (sample)", "Private", "Renovation", "Prime / General Contractor", "Single Shot Construction", "Polson", "MT", 47.6932, -114.1631, "2026", 260000, "3,000 sq ft", "Negotiated",
     "Interior build-out for a downtown retail tenant. [SAMPLE DATA]",
     "Framing and drywall;Finishes;Storefront", "",
     "", "", "", "No", "commercial"],
]

TEAM_COLS = [
    ("Show", 8, "YesNo", ""),
    ("Sort", 7, None, ""),
    ("Name", 24, None, "Headshot is matched by name: 'Jane Doe' → photos/jane-doe.jpg"),
    ("Title", 28, None, ""),
    ("Years Experience", 10, None, ""),
    ("Bio", 70, None, "2–4 sentences."),
    ("Credentials", 40, None, "e.g. PE; OSHA 30 – separated by ';'."),
    ("Email", 26, None, "Leave blank to keep off the website."),
]
TEAM = [
    ["Yes", 1, "[Owner Name]", "Owner & President", "", "[SAMPLE] Majority owner leading company strategy, client relationships and public-sector pursuits.", "", ""],
    ["Yes", 2, "[Your Name]", "Chief Operating Officer", "12", "[SAMPLE] Chemical engineer with 12 years in semiconductor manufacturing in technical and senior leadership roles, now applying process control, QA and customer-facing program management to construction delivery.", "B.S. Chemical Engineering", ""],
    ["Yes", 3, "[Name]", "Superintendent", "", "[SAMPLE] Field leadership for sitework and utilities crews.", "OSHA 30", ""],
]

EDITION_COLS = [
    ("Key", 22, None, "Short code; becomes the PDF file name."),
    ("Build", 8, "YesNo", "Generate this PDF?"),
    ("Title", 34, None, "Shown on the cover."),
    ("Subtitle", 40, None, ""),
    ("Sections", 70, None, "Comma list, in order: cover, intro, capability, services, featured, projectlist, team, back, capstatement"),
    ("Project Tags", 18, None, "Only projects with one of these tags. Blank = all."),
    ("Max Featured", 10, None, "Max full-page project features."),
    ("Show on Website", 10, "YesNo", "Offer as a download on the website."),
    ("Download Label", 30, None, "Button text."),
]
EDITIONS = [
    ["portfolio", "Yes", "Capabilities & Project Portfolio", "Public works and commercial construction", "cover, intro, capability, services, featured, projectlist, team, back", "", 6, "Yes", "Full portfolio (PDF)"],
    ["capability-statement", "Yes", "Capability Statement", "", "capstatement", "", 3, "Yes", "Capability statement (1 page)"],
]

INSTRUCTIONS = [
    ("HOW THIS WORKBOOK WORKS", ""),
    ("1", "Every tab feeds the brochure PDFs and the website. Edit, save, close Excel, then publish (upload this file on GitHub, or ask Claude to publish)."),
    ("2", "Do not rename tabs or the header row (row 1). Add/remove data rows freely."),
    ("3", "Show = Yes/No controls whether a row is published. Sort controls order (1 first)."),
    ("4", "PHOTOS – no file names to type. Drop files in the /photos folder named like this:"),
    ("", "   cover.jpg  → cover + website banner          logo.png / logo.svg  → logo (logo-white.png for dark backgrounds)"),
    ("", "   P001-hero.jpg  → main photo for project P001     P001-1.jpg, P001-2.jpg …  → extra photos"),
    ("", "   P001-before.jpg + P001-after.jpg  → before/after slider          jane-doe.jpg  → headshot for team member 'Jane Doe'"),
    ("", "   JPG, PNG, HEIC (iPhone) or WEBP. Full-page photos ≥ 2000 px wide. Resizing is automatic."),
    ("5", "Line breaks inside a cell: Control+Option+Return (Mac). For bullet lists use one line per bullet or ';'."),
    ("6", "Draft Mode (Profile tab) stamps 'DRAFT – SAMPLE CONTENT' everywhere. Turn it off only when all [SAMPLE] text is replaced."),
    ("7", "Credentials print only when Show = Yes AND Status is Active or blank – list certifications you are pursuing without claiming them."),
    ("8", "Reference contacts (Projects tab) print only in the PDF and only when Show Reference = Yes. Never on the website."),
    ("9", "Every publish saves a dated copy of this workbook and the PDFs in /archive."),
    ("10", "The repository is public: anyone can download this workbook, including Notes. Keep confidential information out."),
    ("", ""),
    ("YELLOW CELLS", "Sample/placeholder content. Replace, or set Show = No."),
]


def style_header(ws, cols):
    for i, (name, width, _lst, help_text) in enumerate(cols, start=1):
        c = ws.cell(row=1, column=i, value=name)
        c.font = HEAD_FONT
        c.fill = HEAD_FILL
        c.alignment = Alignment(vertical="center", wrap_text=True)
        if help_text:
            c.comment = Comment(help_text, "Template")
        ws.column_dimensions[c.column_letter].width = width
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "A2"


def add_validation(ws, col_idx, list_name, nrows=300):
    from openpyxl.utils import get_column_letter
    n = len(LISTS[list_name])
    dv = DataValidation(type="list", formula1=f"=Lists!${chr(64 + list(LISTS).index(list_name) + 1)}$2:${chr(64 + list(LISTS).index(list_name) + 1)}${n + 1}", allow_blank=True)
    ws.add_data_validation(dv)
    L = get_column_letter(col_idx)
    dv.add(f"{L}2:{L}{nrows}")


def table_sheet(wb, title, cols, rows, sample_test=None):
    ws = wb.create_sheet(title)
    style_header(ws, cols)
    for r, row in enumerate(rows, start=2):
        is_sample = any(isinstance(v, str) and ("SAMPLE" in v or "sample" in v or v.startswith("[")) for v in row)
        for c, v in enumerate(row, start=1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.alignment = WRAP
            cell.border = BORDER
            if is_sample:
                cell.fill = SAMPLE_FILL
    for i, (_n, _w, lst, _h) in enumerate(cols, start=1):
        if lst:
            add_validation(ws, i, lst)
    return ws


def kv_sheet(wb, title, rows, validations=None):
    ws = wb.create_sheet(title)
    cols = [("Field", 32, None, "Do not change this column."), ("Value", 70, None, "Edit this column."), ("Notes", 60, None, "Help / internal notes.")]
    style_header(ws, cols)
    for r, (k, v, note) in enumerate(rows, start=2):
        a = ws.cell(row=r, column=1, value=k)
        if k.startswith("—"):
            for c in (1, 2, 3):
                ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor=ACCENT)
            a.font = Font(bold=True, color="FFFFFF")
            continue
        a.fill = KEY_FILL
        a.font = Font(bold=True)
        b = ws.cell(row=r, column=2, value=v)
        b.alignment = WRAP
        n = ws.cell(row=r, column=3, value=note)
        n.alignment = WRAP
        n.font = Font(italic=True, color="6B6B6B")
        if isinstance(v, str) and ("SAMPLE" in v or "[" in v or "example.com" in v or "000-0000" in v):
            b.fill = SAMPLE_FILL
    if validations:
        for field, lst in validations.items():
            for r, (k, _v, _n) in enumerate(rows, start=2):
                if k == field:
                    dv = DataValidation(type="list", formula1='"' + ",".join(LISTS[lst]) + '"', allow_blank=True)
                    ws.add_data_validation(dv)
                    dv.add(f"B{r}")
    return ws


def main():
    if OUT.exists() and "--force" not in sys.argv:
        sys.exit(f"{OUT} exists. Use --force to overwrite.")
    wb = Workbook()
    ws = wb.active
    ws.title = "Instructions"
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 120
    for r, (a, b) in enumerate(INSTRUCTIONS, start=1):
        ca = ws.cell(row=r, column=1, value=a)
        cb = ws.cell(row=r, column=2, value=b)
        cb.alignment = WRAP
        if r == 1 or a == "YELLOW ROWS":
            ca.font = Font(bold=True, size=12, color=ACCENT)
        if a == "YELLOW ROWS":
            cb.fill = SAMPLE_FILL

    kv_sheet(wb, "Profile", PROFILE, {"Draft Mode": "YesNo", "Show Map on Website": "YesNo", "Heading Font": "HeadingFont", "Body Font": "BodyFont"})
    table_sheet(wb, "Highlights", HIGHLIGHT_COLS, HIGHLIGHTS)
    table_sheet(wb, "Services", SERVICES_COLS, SERVICES)
    table_sheet(wb, "Credentials", CREDENTIALS_COLS, CREDENTIALS)
    table_sheet(wb, "Projects", PROJECT_COLS, PROJECTS)
    table_sheet(wb, "Team", TEAM_COLS, TEAM)
    table_sheet(wb, "Editions", EDITION_COLS, EDITIONS)

    lists = wb.create_sheet("Lists")
    for c, (name, vals) in enumerate(LISTS.items(), start=1):
        lists.cell(row=1, column=c, value=name).font = Font(bold=True)
        for r, v in enumerate(vals, start=2):
            lists.cell(row=r, column=c, value=v)
    lists.sheet_state = "hidden"

    for s in wb.worksheets:
        s.sheet_properties.tabColor = ACCENT if s.title in ("Profile", "Projects") else INK

    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT)
    print("Wrote", OUT)


if __name__ == "__main__":
    main()
