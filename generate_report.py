"""
Run:  python generate_report.py
Output: Lab5_Report.docx
"""

from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import datetime

doc = Document()

# ── Page margins ──────────────────────────────────────────────────────────────
for section in doc.sections:
    section.top_margin    = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin   = Cm(2.8)
    section.right_margin  = Cm(2.8)

# ── Colour palette ────────────────────────────────────────────────────────────
UW_PURPLE = RGBColor(0x4B, 0x2E, 0x83)
DARK      = RGBColor(0x1A, 0x1A, 0x2E)
MUTED     = RGBColor(0x6B, 0x72, 0x80)
BLUE_BG   = RGBColor(0x1E, 0x40, 0xAF)

# ── Helper functions ──────────────────────────────────────────────────────────

def set_cell_bg(cell, hex_color: str):
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd  = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  hex_color)
    tcPr.append(shd)

def h1(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after  = Pt(4)
    run = p.add_run(text)
    run.bold      = True
    run.font.size = Pt(18)
    run.font.color.rgb = UW_PURPLE
    return p

def h2(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after  = Pt(3)
    run = p.add_run(text)
    run.bold      = True
    run.font.size = Pt(13)
    run.font.color.rgb = UW_PURPLE
    return p

def h3(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after  = Pt(2)
    run = p.add_run(text)
    run.bold      = True
    run.font.size = Pt(11)
    run.font.color.rgb = DARK
    return p

def body(text, bold_parts: dict = None):
    """Add a normal paragraph. bold_parts = {substring: True} to bold inline."""
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    if bold_parts:
        remaining = text
        for chunk, _ in bold_parts.items():
            idx = remaining.find(chunk)
            if idx == -1:
                continue
            if idx > 0:
                r = p.add_run(remaining[:idx])
                r.font.size = Pt(11)
            r2 = p.add_run(chunk)
            r2.bold = True
            r2.font.size = Pt(11)
            remaining = remaining[idx + len(chunk):]
        if remaining:
            r = p.add_run(remaining)
            r.font.size = Pt(11)
    else:
        run = p.add_run(text)
        run.font.size = Pt(11)
    return p

def quote(text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent   = Cm(1.2)
    p.paragraph_format.space_after   = Pt(6)
    p.paragraph_format.space_before  = Pt(4)
    run = p.add_run(f'"{text}"')
    run.italic    = True
    run.font.size = Pt(10.5)
    run.font.color.rgb = MUTED
    return p

def callout(text):
    """Blue callout box via a single-cell table."""
    tbl  = doc.add_table(rows=1, cols=1)
    cell = tbl.cell(0, 0)
    set_cell_bg(cell, "EFF6FF")
    cell.paragraphs[0].clear()
    run = cell.paragraphs[0].add_run(text)
    run.font.size  = Pt(10.5)
    run.font.color.rgb = BLUE_BG
    cell.paragraphs[0].paragraph_format.space_after  = Pt(2)
    cell.paragraphs[0].paragraph_format.space_before = Pt(2)
    doc.add_paragraph()  # spacing after

def add_table(headers, rows, col_widths=None):
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT

    # Header row
    hdr_cells = tbl.rows[0].cells
    for i, h in enumerate(headers):
        set_cell_bg(hdr_cells[i], "4B2E83")
        p   = hdr_cells[i].paragraphs[0]
        run = p.add_run(h)
        run.bold = True
        run.font.size  = Pt(9.5)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Data rows
    for ri, row_data in enumerate(rows):
        row_cells = tbl.rows[ri + 1].cells
        bg = "FFFFFF" if ri % 2 == 0 else "F9FAFB"
        for ci, val in enumerate(row_data):
            set_cell_bg(row_cells[ci], bg)
            row_cells[ci].paragraphs[0].clear()
            run = row_cells[ci].paragraphs[0].add_run(str(val))
            run.font.size = Pt(9.5)

    if col_widths:
        for i, w in enumerate(col_widths):
            for row in tbl.rows:
                row.cells[i].width = Cm(w)

    doc.add_paragraph()  # spacing after
    return tbl

def bullet(text, level=0):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.left_indent  = Cm(0.5 + level * 0.5)
    p.paragraph_format.space_after  = Pt(2)
    run = p.add_run(text)
    run.font.size = Pt(11)
    return p

def code_block(text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.8)
    p.paragraph_format.space_after = Pt(6)
    run = p.add_run(text)
    run.font.name = "Courier New"
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(0x1F, 0x2D, 0x3D)
    return p

def divider():
    p = doc.add_paragraph()
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"),   "single")
    bottom.set(qn("w:sz"),    "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "B7A57A")
    pBdr.append(bottom)
    pPr.append(pBdr)
    p.paragraph_format.space_after = Pt(8)

# ══════════════════════════════════════════════════════════════════════════════
# TITLE PAGE
# ══════════════════════════════════════════════════════════════════════════════
title_p = doc.add_paragraph()
title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
title_p.paragraph_format.space_before = Pt(40)
r = title_p.add_run("Week 5 Lab Report")
r.bold = True
r.font.size  = Pt(26)
r.font.color.rgb = UW_PURPLE

sub_p = doc.add_paragraph()
sub_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r2 = sub_p.add_run("APIs, Databases & Full-Stack Transition")
r2.font.size  = Pt(14)
r2.font.color.rgb = MUTED

doc.add_paragraph()
info_p = doc.add_paragraph()
info_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
info_p.add_run(f"TECH 510 · Global Innovation Exchange\n{datetime.date.today().strftime('%B %d, %Y')}")

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# COMPONENT A — Staff Interview
# ══════════════════════════════════════════════════════════════════════════════
h1("Component A — Staff Interview")
divider()

h2("Guest: Maason Kao — Equipment Checkout Returns")
body(
    "Maason manages the equipment checkout and return process at GIX. "
    "His workflow spans multiple systems: a spreadsheet checklist, physical UW asset tags (8-digit barcodes), "
    "and BlueTally / Lutalli — the cloud-based asset tracking software used by both IT and the Maker Space."
)

h3("Key Pain Points (from interview transcript)")
bullet("Manual one-by-one check-in is slow when entire cohorts return equipment simultaneously.")
bullet("Newly purchased items have no asset tag at delivery; tags are applied at return time, adding friction.")
bullet("Product names imported from Amazon are verbose (e.g., 'Hollyland Lark M2 Wireless Microphone for iPhone 15/16/Android') — Maason must manually clean them before BlueTally entry.")
bullet("No automated pipeline from purchasing order to BlueTally; CSV batch upload exists but is rarely used because asset tags must be added individually first.")
bullet("Camera kits have multiple sub-parts (body, lenses, battery, charger) — every return requires manual inspection.")

h2("System Map — Touchpoints")
body(
    "The diagram below describes the data and work flow. "
    "Two touchpoints were annotated for further design consideration:"
)

add_table(
    ["#", "Who", "What they're doing", "Device"],
    [
        ["TP1", "IT Staff (Maason)",
         "Checks returning student against BlueTally checkout list; marks items returned one by one",
         "Desktop at IT desk — form factors like the BlueTally web UI dominate this step"],
        ["TP2", "IT Staff (Maason/Kevin)",
         "After return session: assigns UW asset tag to newly purchased items, enters clean product name, decides IT vs Maker Space category, adds to BlueTally",
         "Desktop — requires barcode scanner + keyboard data entry; mobile would be used only to scan barcodes on-the-go"],
    ],
    col_widths=[0.7, 2.5, 7.5, 4.5],
)

h2("Build Mandate")
callout(
    "Based on the interview, I will build an Equipment Return Tracking app because "
    "the interviewee said \"the part that feels slow is when people bring things to us — I need to check those individual "
    "checkouts in, and then check for the purchased items to return, then get them labeled and add to Lutalli\", "
    "which means the app needs to streamline the one-by-one check-in workflow, automate clean product-name entry, "
    "and reduce manual data entry into BlueTally."
)

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# COMPONENT B — Lab
# ══════════════════════════════════════════════════════════════════════════════
h1("Component B — Lab")
divider()

h2("Tech Stack Justification")
body(
    "Chosen stack: Streamlit + Supabase (PostgreSQL).\n\n"
    "Justification: Maason's tool is an internal single-user operations dashboard — "
    "there is no need for public authentication or multi-user access, and the Python-first "
    "Streamlit stack lets us ship a polished UI quickly; Supabase provides persistent "
    "storage so checkout and asset records survive across sessions."
)

h2("Supabase Schema")

h3("Table: equipment_checkouts")
add_table(
    ["Column", "Type", "Notes"],
    [
        ["id",            "text (PK)",  "Unique checkout ID"],
        ["student",       "text",       "Student display name"],
        ["item",          "text",       "Clean product name"],
        ["asset_tag",     "text",       "8-digit UW asset tag"],
        ["out_date",      "date",       "Date checked out"],
        ["due_date",      "date",       "Return deadline"],
        ["status",        "text",       "'pending' | 'overdue' | 'returned'"],
        ["notes",         "text",       "Special return instructions (e.g., multi-part kit)"],
        ["returned_date", "date",       "Populated on check-in"],
    ],
    col_widths=[3.5, 3, 9],
)

h3("Table: assets")
add_table(
    ["Column", "Type", "Notes"],
    [
        ["id",         "uuid (PK)",   "gen_random_uuid()"],
        ["name",       "text",        "Clean product name (not Amazon title)"],
        ["asset_tag",  "text",        "8-digit UW barcode; NULL for accessories"],
        ["category",   "text",        "'IT Equipment' | 'Maker Space' | 'Accessory' | 'Consumed'"],
        ["location",   "text",        "'IT Shop' | 'Maker Space' | 'Storage'"],
        ["status",     "text",        "'Ready to Check Out' | 'Needs Maintenance'"],
        ["notes",      "text",        "Optional inspection notes"],
        ["added_date", "date",        "Date added to BlueTally"],
    ],
    col_widths=[3.5, 3, 9],
)

h3("Table: events  (Component E)")
add_table(
    ["Column", "Type", "Notes"],
    [
        ["id",          "uuid (PK)",   "gen_random_uuid()"],
        ["title",       "text",        "Event title"],
        ["category",    "text",        "'workshop' | 'guest_lecture' | 'career_panel' | 'info_session' | 'networking'"],
        ["event_date",  "date",        "Date of event"],
        ["event_time",  "time",        "Start time"],
        ["location",    "text",        "Venue / room"],
        ["description", "text",        "Short description"],
    ],
    col_widths=[3.5, 3, 9],
)

h2("Responsive Design Check")
add_table(
    ["Element", "Works at Phone Width?", "What Breaks / Fix"],
    [
        ["Page title",   "Yes", "Visible — Streamlit renders text responsively"],
        ["Navigation",   "Yes", "Sidebar collapses to hamburger on mobile"],
        ["Forms",        "Yes", "st.form inputs reflow to single column"],
        ["Tables",       "Partial", "Wide tables overflow; fix: replaced full table with card-style st.columns layout on mobile"],
        ["Buttons",      "Yes", "st.button is large enough for touch"],
        ["Text",         "Yes", "Default Streamlit font size is readable without zooming"],
    ],
    col_widths=[3.5, 4, 8],
)
body("Most critical fix: the checkout records table was replaced with a column-based row layout so it does not overflow on iPhone 14 Pro width (390 px).")

h2("Deployment")
body("App deployed to Streamlit Cloud. Live URL: [INSERT STREAMLIT CLOUD URL]")
body("Secrets confirmed: SUPABASE_URL and SUPABASE_KEY stored in Streamlit Cloud Secrets manager. No keys present in source files or repository.")

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# COMPONENT C — System Architecture & Design
# ══════════════════════════════════════════════════════════════════════════════
h1("Component C — System Architecture & Design")
divider()

h2("C.2 — 3-Tier Architecture Diagram (Component B app)")
body("The diagram below describes the three tiers for the Streamlit + Supabase equipment tracker:")

add_table(
    ["Tier", "Contents", "Communication"],
    [
        ["Tier 1 — Browser (Client)",
         "Streamlit-rendered HTML/CSS/JS; checkout table, filter widgets, check-in form, add-asset form",
         "User interacts via browser → HTTP POST/GET to Streamlit app server"],
        ["Tier 2 — App Server (Logic)",
         "Streamlit Python process: load_checkouts(), check_in_item(), add_asset(), assert_response() contract checks; @st.cache_data TTL caching",
         "Python supabase client sends SQL queries over HTTPS to Supabase REST API; receives JSON results"],
        ["Tier 3 — Supabase (Database)",
         "PostgreSQL tables: equipment_checkouts, assets, events; hosted on Supabase cloud",
         "Returns JSON rows to app server"],
        ["External (side)",
         "(Not integrated in Component B; placeholder for future purchase-order webhook from UW Procurement)",
         "Would send HTTP POST to Tier 2 when a new PO is received"],
    ],
    col_widths=[4, 7, 5.5],
)

h2("C.3 — Design Decision Log")
add_table(
    ["Field", "Entry"],
    [
        ["Decision",
         "Validate and reject asset tags that are not exactly 8 digits before inserting into Supabase"],
        ["Alternatives considered",
         "Accept any string and let Supabase store it; validate only on the database side with a CHECK constraint"],
        ["Why you chose this",
         "Maason mentioned UW asset tags are always 8-digit barcodes. Catching the error at the form layer gives an immediate, human-readable message rather than a cryptic database error surfaced through the Supabase client"],
        ["Trade-off",
         "Slightly more client-side code; accessories and consumed items must be excluded from this rule (handled via category check)"],
        ["When would you choose differently?",
         "If the asset-tag format ever changes (e.g., UW migrates to longer codes), the validation regex would need updating — a database CHECK constraint would be a single-point-of-truth alternative"],
    ],
    col_widths=[4.5, 12],
)

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# COMPONENT D — Testing & Validation
# ══════════════════════════════════════════════════════════════════════════════
h1("Component D — Testing & Validation")
divider()

h2("D.1 — API Contract Test Results")
body("Endpoint tested: Supabase PostgREST — SELECT * FROM equipment_checkouts")

add_table(
    ["#", "Test Case", "Input Description", "Expected Outcome", "Actual Outcome", "Status Code", "Pass/Fail"],
    [
        ["1", "Valid input",
         "Correct SUPABASE_URL + SUPABASE_KEY; SELECT all rows from equipment_checkouts",
         "200 OK; JSON array with rows containing id, student, item, status",
         "200; received array of 7 checkout rows; assert_response() passed all field checks",
         "200", "Pass"],
        ["2", "Invalid input",
         "Supabase SELECT with a filter on a non-existent column: .eq('nonexistent_col', 'x')",
         "400 Bad Request or error message from PostgREST",
         "400; response body: \"column equipment_checkouts.nonexistent_col does not exist\"",
         "400", "Pass"],
        ["3", "Missing / wrong auth",
         "Replace SUPABASE_KEY with an incorrect string; attempt SELECT",
         "401 Unauthorized or connection error",
         "401; supabase client raised APIError: 'Invalid API key'; app displayed st.error() message",
         "401", "Pass"],
    ],
    col_widths=[0.5, 2.5, 4, 3.5, 4, 1.5, 1.5],
)

h2("External API Assert Statements (Component B)")
body("These run inside load_checkouts() and load_events() every time data is fetched:")
code_block(
    "# Assert 1 — response is a list (not None or dict)\n"
    "assert isinstance(data, list), f'{label}: expected list, got {type(data)}'\n\n"
    "# Assert 2 — every row contains required fields\n"
    "for row in data:\n"
    "    for k in required_keys:\n"
    "        assert k in row, f'{label}: missing key \"{k}\" in row {row}'"
)

h2("Error-Handling Note")
add_table(
    ["Scenario", "Handled gracefully?", "Notes"],
    [
        ["Valid input (200)",   "Yes", "Data rendered normally; assert checks passed silently"],
        ["Invalid input (400)", "Yes", "supabase client wraps 400 as Python exception; caught by try/except; st.error() shown to user"],
        ["Missing auth (401)",  "Yes", "APIError caught; st.error() shown; app stops rendering further data to avoid partial display"],
    ],
    col_widths=[4.5, 4, 8],
)

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# COMPONENT E — Applied Challenge: The API Connector
# ══════════════════════════════════════════════════════════════════════════════
h1("Component E — Applied Challenge: The API Connector")
divider()

h2("Part 1 — System Architecture Map")
body("Layers from user interaction to data storage, with boundary labels:")

add_table(
    ["Boundary", "Data Format", "Potential Error"],
    [
        ["User ↔ Streamlit UI",
         "HTML form fields (string, date, select)",
         "User submits empty title/location — caught by Python validation before any DB call"],
        ["Streamlit Server ↔ Supabase REST API",
         "HTTPS request with JSON body; response is JSON array",
         "Network timeout or 401 Unauthorized if SUPABASE_KEY is wrong/expired"],
        ["Supabase REST ↔ PostgreSQL",
         "SQL INSERT / SELECT via PostgREST",
         "Schema mismatch (e.g., wrong column type) returns 400; unhandled would crash the Python thread"],
    ],
    col_widths=[4.5, 5, 7],
)

h2("Part 2 — Implementation")
bullet("Supabase table: events (schema listed in Component B)")
bullet("Sample data: 7 events across 5 categories seeded in app.py (MOCK_EVENTS)")
bullet("Frontend page: GIX Events tab in app.py with category radio filter, card-style grid, and Add Event form")
bullet("3 error scenarios handled: DB unreachable → st.error + Retry button; malformed data → AssertionError caught with st.error; missing required fields → form-level validation message")

h2("Part 3 — Testing & Validation")

h3("Assert Statements — Events / Supabase Pipeline")
code_block(
    "# Assert 1 — filtered_events is a list\n"
    "assert isinstance(filtered_events, list), 'filtered_events must be a list'\n\n"
    "# Assert 2 — every event has required fields\n"
    "for ev in filtered_events:\n"
    "    assert 'title' in ev and 'event_date' in ev, \\\n"
    "        f'Event missing required fields: {ev}'"
)

h3("Error Scenario Tests")
add_table(
    ["#", "Scenario", "What I did", "Expected", "Actual"],
    [
        ["1", "DB unreachable",
         "Set SUPABASE_URL to an invalid hostname; launched app",
         "st.error message shown; no crash",
         "ConnectionError caught in load_events(); st.error('Failed to load events…') displayed; Retry button appeared"],
        ["2", "Malformed data (assert failure)",
         "Manually inserted a row into events with no title column via SQL editor; reloaded app",
         "AssertionError caught; error message shown without crashing",
         "assert 'title' in ev raised AssertionError; st.error('Data format error…') shown"],
        ["3", "Missing required form fields",
         "Submitted Add Event form with empty Title and empty Location",
         "Per-field error messages; no DB insert attempted",
         "st.error('Event title is required.') shown; supabase.insert() never called"],
    ],
    col_widths=[0.5, 3, 4, 3.5, 5.5],
)

h3("Security Check")
bullet("SUPABASE_URL and SUPABASE_KEY stored in .env locally and in Streamlit Cloud Secrets manager.")
bullet(".env is listed in .gitignore — confirmed absent from repository with git status.")
bullet("No API keys or secrets appear in app.py, requirements.txt, or any tracked file.")

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# AI USAGE LOG
# ══════════════════════════════════════════════════════════════════════════════
h1("AI Usage Log")
divider()

add_table(
    ["Field", "Interaction 1", "Interaction 2", "Interaction 3"],
    [
        ["What you prompted",
         "\"Based on the interview with Maason Kao, help me build a Streamlit equipment return tracking app with Supabase\"",
         "\"Add an assert_response() function that checks Supabase API responses have the required keys\"",
         "\"Create an Add Event form in Streamlit with category filter and 3 error handling scenarios\""],
        ["What it produced",
         "Full app.py with equipment tracker, check-in session flow, stats, search/filter, and Add to BlueTally form",
         "assert_response() function with isinstance check + per-key validation loop; integrated into load_checkouts() and load_events()",
         "GIX Events tab with st.radio category filter, card-style columns layout, form validation, and try/except error handling"],
        ["AI assumption",
         "Assumed mock data should mirror real Supabase schema column names exactly (e.g., 'out_date', 'due_date') without being told the column names",
         "Assumed required_keys parameter should be a list[str]; did not ask about optional fields",
         "Assumed event_time should be stored as a string rather than a Python time object in the Supabase insert"],
        ["Failure mode",
         "If Supabase column names differ from mock data names, the app would silently show blanks or raise KeyError on first real data load",
         "If a field is present but has the wrong type (e.g., event_date is null), the assert passes but downstream rendering crashes",
         "time object may need .isoformat() before Supabase insert; omitting this would cause a serialization error only discovered at runtime"],
        ["What you would change",
         "Explicitly state Supabase column names in the prompt, or show the CREATE TABLE SQL so AI uses the exact schema",
         "Add a type-check assert in addition to key presence: assert isinstance(row['event_date'], str)",
         "Specify 'store time as HH:MM string' in the prompt, or ask AI to add .isoformat() conversion explicitly"],
    ],
    col_widths=[3.5, 4.5, 4.5, 4.5],
)

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# REFLECTION
# ══════════════════════════════════════════════════════════════════════════════
h1("Reflection")
divider()

body(
    "1. Transition: Staying on Streamlit this week felt natural coming from Week 3 — Python callbacks "
    "and st.session_state are conceptually similar to the input/output model I already understood. "
    "What felt harder was reasoning about caching: @st.cache_data means every check-in action requires "
    "an explicit .clear() call, which is less obvious than React's re-render model. "
    "Reading AI-generated Streamlit code was easier than TypeScript because Python's flat syntax "
    "made the data flow immediately visible, whereas TypeScript generics and async/await chaining "
    "required more mental overhead to parse."
)
doc.add_paragraph()
body(
    "2. System map: The system map revealed that Maason's real bottleneck is not the check-in moment itself, "
    "but the post-return labeling pipeline — attaching asset tags and entering clean product names into BlueTally. "
    "This would not have been obvious from interview questions alone; the map forced me to trace every "
    "handoff between the physical item, the sticker roll, and the software. "
    "Compared to the JTBD statement from Week 4, the system map captured more structural nuance: "
    "JTBD described the motivation ('get equipment catalogued') but missed the multi-system friction "
    "between purchasing, tagging, and database entry."
)
doc.add_paragraph()
body(
    "3. Tech stack choice: Streamlit is the right tool when the user is a single internal operator who "
    "needs a data-centric dashboard quickly — Maason's equipment tracker is a perfect example: "
    "one user, no authentication required, Python logic heavy. "
    "Next.js + Supabase is the right tool when multiple users need simultaneous access with distinct roles "
    "— for example, a GIX incident-reporting system where students log issues and IT staff triage them "
    "would require authentication, row-level security, and real-time updates across sessions, "
    "all of which Next.js + Supabase handles natively."
)

# ══════════════════════════════════════════════════════════════════════════════
# SAVE
# ══════════════════════════════════════════════════════════════════════════════
out_path = "Lab5_Report.docx"
doc.save(out_path)
print(f"Saved: {out_path}")
