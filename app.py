import os
import streamlit as st
from datetime import date, timedelta
from supabase import create_client, Client

# ── Page config (must be first st call) ──────────────────────────────────────
st.set_page_config(
    page_title="GIX Equipment Hub",
    page_icon="📦",
    layout="wide",
)

# ── Supabase client ───────────────────────────────────────────────────────────
# Secrets live in .env / Streamlit Cloud secrets — never hardcoded here
SUPABASE_URL = os.getenv("SUPABASE_URL", "")
SUPABASE_KEY = os.getenv("SUPABASE_KEY", "")

@st.cache_resource
def get_supabase() -> Client:
    if not SUPABASE_URL or not SUPABASE_KEY:
        raise ValueError("SUPABASE_URL and SUPABASE_KEY must be set in .env")
    return create_client(SUPABASE_URL, SUPABASE_KEY)

# ── Assertion helper (Component D) ───────────────────────────────────────────
def assert_response(data, required_keys: list[str], label: str):
    """Contract test: verify API response shape before use."""
    assert isinstance(data, list), f"{label}: expected list, got {type(data)}"
    for row in data:
        for k in required_keys:
            assert k in row, f"{label}: missing key '{k}' in row {row}"

# ── Data helpers ──────────────────────────────────────────────────────────────
TODAY = date.today()

@st.cache_data(ttl=30)
def load_checkouts():
    try:
        supabase = get_supabase()
        resp = supabase.table("equipment_checkouts").select("*").order("due_date").execute()
        data = resp.data
        assert_response(data, ["id", "student", "item", "asset_tag", "status"], "equipment_checkouts")
        return data, None
    except Exception as e:
        return None, str(e)

@st.cache_data(ttl=30)
def load_events():
    try:
        supabase = get_supabase()
        resp = supabase.table("events").select("*").order("event_date").execute()
        data = resp.data
        assert_response(data, ["id", "title", "category", "event_date"], "events")
        return data, None
    except Exception as e:
        return None, str(e)

def check_in_item(item_id: str):
    try:
        supabase = get_supabase()
        supabase.table("equipment_checkouts").update(
            {"status": "returned", "returned_date": TODAY.isoformat()}
        ).eq("id", item_id).execute()
        load_checkouts.clear()
        return True, None
    except Exception as e:
        return False, str(e)

def add_asset(name: str, asset_tag: str, category: str, location: str, status: str, notes: str):
    try:
        supabase = get_supabase()
        supabase.table("assets").insert({
            "name": name,
            "asset_tag": asset_tag or None,
            "category": category,
            "location": location,
            "status": status,
            "notes": notes,
            "added_date": TODAY.isoformat(),
        }).execute()
        return True, None
    except Exception as e:
        return False, str(e)

def add_event(title, category, event_date, event_time, location, description):
    try:
        supabase = get_supabase()
        supabase.table("events").insert({
            "title": title,
            "category": category,
            "event_date": event_date.isoformat(),
            "event_time": str(event_time),
            "location": location,
            "description": description,
        }).execute()
        load_events.clear()
        return True, None
    except Exception as e:
        return False, str(e)

# ── Mock data (used when Supabase is not configured) ─────────────────────────
MOCK_CHECKOUTS = [
    {"id": "co1", "student": "Alex Chen",   "item": "Sony A7III Camera Kit",          "asset_tag": "10234567", "out_date": str(TODAY - timedelta(7)), "due_date": str(TODAY),               "status": "pending",  "notes": "Verify lenses + battery on return"},
    {"id": "co2", "student": "Alex Chen",   "item": "Rode VideoMic Pro",               "asset_tag": "10234568", "out_date": str(TODAY - timedelta(7)), "due_date": str(TODAY),               "status": "pending",  "notes": ""},
    {"id": "co3", "student": "Jordan Park", "item": "Dell XPS 15 Laptop",              "asset_tag": "10198342", "out_date": str(TODAY - timedelta(1)), "due_date": str(TODAY + timedelta(2)),"status": "pending",  "notes": ""},
    {"id": "co4", "student": "Mia Torres",  "item": "Hollyland Lark M2 Wireless Mic",  "asset_tag": "10312009", "out_date": str(TODAY - timedelta(9)), "due_date": str(TODAY - timedelta(2)),"status": "overdue",  "notes": ""},
    {"id": "co5", "student": "Sam Lee",     "item": "Oculus Quest 2 VR Headset",       "asset_tag": "10287654", "out_date": str(TODAY - timedelta(8)), "due_date": str(TODAY - timedelta(1)),"status": "overdue",  "notes": "Includes controllers + cable"},
    {"id": "co6", "student": "Chris Wang",  "item": 'MacBook Pro 16"',                 "asset_tag": "10145678", "out_date": str(TODAY - timedelta(5)), "due_date": str(TODAY),               "status": "returned", "notes": ""},
    {"id": "co7", "student": "Priya Nair",  "item": "Arduino Mega Starter Kit",        "asset_tag": "10399001", "out_date": str(TODAY - timedelta(3)), "due_date": str(TODAY + timedelta(4)),"status": "pending",  "notes": ""},
]
MOCK_EVENTS = [
    {"id":"ev1","title":"Intro to Supabase & Next.js",          "category":"workshop",      "event_date":"2026-05-10","event_time":"14:00","location":"GIX Room 301",   "description":"Hands-on lab building a full-stack app with Supabase and Next.js."},
    {"id":"ev2","title":"Tech for Social Good — Speaker Series","category":"guest_lecture", "event_date":"2026-05-12","event_time":"16:30","location":"GIX Atrium",      "description":"Microsoft industry leader shares insights on technology with social impact."},
    {"id":"ev3","title":"Amazon & Microsoft Career Panel",       "category":"career_panel",  "event_date":"2026-05-15","event_time":"17:00","location":"GIX Auditorium", "description":"Recruiting managers answer questions about internship and full-time roles."},
    {"id":"ev4","title":"Global Innovation Challenge Info",      "category":"info_session",  "event_date":"2026-05-08","event_time":"12:00","location":"GIX Room 202",   "description":"Learn about GIC prize pool, team formation, and how to apply."},
    {"id":"ev5","title":"End-of-Quarter Networking Social",      "category":"networking",    "event_date":"2026-05-20","event_time":"18:00","location":"GIX Rooftop",    "description":"Connect with classmates, faculty, and alumni. All GIX students welcome."},
    {"id":"ev6","title":"Rapid Prototyping with Arduino",        "category":"workshop",      "event_date":"2026-05-17","event_time":"10:00","location":"Maker Space",    "description":"Learn Arduino basics with provided components. Great for all skill levels."},
    {"id":"ev7","title":"UX Research Methods Deep Dive",         "category":"guest_lecture", "event_date":"2026-05-22","event_time":"15:00","location":"GIX Room 301",   "description":"Google UX researcher walks through usability testing and synthesis methods."},
]

USE_MOCK = not (SUPABASE_URL and SUPABASE_KEY)

# ── Styling ───────────────────────────────────────────────────────────────────
st.markdown("""
<style>
    .stApp { background: #f5f6fa; }
    div[data-testid="stMetricValue"] { font-size: 2rem; }
    .badge {
        display: inline-block; padding: 2px 10px; border-radius: 20px;
        font-size: .75rem; font-weight: 600;
    }
    .badge-pending  { background:#fef3c7; color:#d97706; }
    .badge-returned { background:#d1fae5; color:#065f46; }
    .badge-overdue  { background:#fee2e2; color:#991b1b; }
    .build-mandate {
        background:#eff6ff; border:1px solid #bfdbfe; border-radius:10px;
        padding:1rem 1.25rem; font-size:.9rem; color:#1e40af; margin-bottom:1rem;
    }
</style>
""", unsafe_allow_html=True)

# ── Sidebar navigation ────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## 📦 GIX Equipment Hub")
    st.caption("IT Operations — Maason Kao")
    st.divider()
    page = st.radio(
        "Navigate",
        ["Equipment Returns", "GIX Events"],
        label_visibility="collapsed",
    )
    if USE_MOCK:
        st.warning("⚠️ Demo mode — set SUPABASE_URL and SUPABASE_KEY in `.env` to connect a real database.", icon="🔌")

# ══════════════════════════════════════════════════════════════════════════════
# PAGE 1: Equipment Returns  (Component B)
# ══════════════════════════════════════════════════════════════════════════════
if page == "Equipment Returns":

    st.markdown("""
    <div class="build-mandate">
    <strong>Build Mandate (Component A):</strong> Based on the interview with Maason Kao, I will build an
    <strong>Equipment Return Tracking app</strong> because the interviewee said
    <em>"the part that feels slow is when people bring things to us — I need to check those individual checkouts in,
    and then check for the purchased items to return, then get them labeled and add to Lutalli"</em>,
    which means the app needs to <strong>streamline the one-by-one check-in workflow and automate BlueTally entry</strong>.
    </div>
    """, unsafe_allow_html=True)

    # ── Load data ─────────────────────────────────────────────────────────────
    if USE_MOCK:
        checkouts = MOCK_CHECKOUTS
        db_error = None
    else:
        checkouts, db_error = load_checkouts()

    if db_error:
        st.error(f"⚠️ Could not load checkout data: {db_error}")
        st.stop()

    # ── Stats ─────────────────────────────────────────────────────────────────
    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Total Checkouts", len(checkouts))
    col2.metric("Pending", sum(1 for r in checkouts if r["status"] == "pending"))
    col3.metric("Overdue",  sum(1 for r in checkouts if r["status"] == "overdue"),
                delta_color="inverse", delta=f"-{sum(1 for r in checkouts if r['status']=='overdue')}" if any(r['status']=='overdue' for r in checkouts) else None)
    col4.metric("Returned Today", sum(1 for r in checkouts if r["status"] == "returned"))

    st.divider()

    # ── Filters ───────────────────────────────────────────────────────────────
    col_search, col_filter = st.columns([3, 1])
    search = col_search.text_input("🔍 Search by student or item", placeholder="e.g. Alex, camera…")
    status_filter = col_filter.selectbox("Status", ["All", "Pending", "Overdue", "Returned"])

    filtered = [
        r for r in checkouts
        if (not search or search.lower() in r["student"].lower() or search.lower() in r["item"].lower())
        and (status_filter == "All" or r["status"] == status_filter.lower())
    ]

    # ── Checkout table ────────────────────────────────────────────────────────
    st.subheader("Checkout Records")
    if not filtered:
        st.info("No items match the current filter.")
    else:
        for r in filtered:
            cols = st.columns([2.5, 3, 1.5, 1.5, 1.5, 1])
            cols[0].write(f"**{r['student']}**")
            cols[1].write(r["item"] + (f" ⚠️" if r.get("notes") else ""))
            cols[2].code(r["asset_tag"] or "—")
            cols[3].write(r.get("due_date", "—"))

            if r["status"] == "overdue":
                cols[4].markdown('<span class="badge badge-overdue">🔴 Overdue</span>', unsafe_allow_html=True)
            elif r["status"] == "returned":
                cols[4].markdown('<span class="badge badge-returned">✓ Returned</span>', unsafe_allow_html=True)
            else:
                cols[4].markdown('<span class="badge badge-pending">⏳ Pending</span>', unsafe_allow_html=True)

            if r["status"] != "returned":
                if cols[5].button("Check In", key=f"ci_{r['id']}"):
                    if USE_MOCK:
                        r["status"] = "returned"
                        st.success(f"✓ {r['item']} checked in!")
                        st.rerun()
                    else:
                        ok, err = check_in_item(r["id"])
                        if ok:
                            st.success(f"✓ {r['item']} checked in!")
                            st.rerun()
                        else:
                            st.error(f"Check-in failed: {err}")

    st.divider()

    # ── Add to BlueTally ──────────────────────────────────────────────────────
    with st.expander("➕ Add Returned Purchase to BlueTally", expanded=False):
        st.caption("For newly purchased items that need an asset tag and Lutalli entry")
        with st.form("add_asset_form", clear_on_submit=True):
            name = st.text_input("Clean Product Name", placeholder="e.g., Hollyland Lark M2 Wireless Microphone (not Amazon title)")
            col_tag, col_cat = st.columns(2)
            tag  = col_tag.text_input("Asset Tag (8-digit UW)", max_chars=8, placeholder="12345678")
            cat  = col_cat.selectbox("Category", ["IT Equipment", "Maker Space", "Accessory (no tag)", "Consumed / Discard"])
            col_loc, col_st = st.columns(2)
            loc    = col_loc.selectbox("Location", ["IT Shop", "Maker Space", "Storage"])
            status = col_st.selectbox("Status", ["Ready to Check Out", "Needs Maintenance"])
            notes  = st.text_area("Notes (optional)", placeholder="e.g., Multi-part kit — verify all components on return")
            submitted = st.form_submit_button("Add to BlueTally", type="primary")

            if submitted:
                # Input validation (Component D test case 2: invalid input)
                if not name.strip():
                    st.error("Product name is required.")
                elif cat not in ["Accessory (no tag)", "Consumed / Discard"] and not (tag.isdigit() and len(tag) == 8):
                    st.error("Asset tag must be exactly 8 digits for non-accessories.")
                else:
                    if USE_MOCK:
                        st.success(f"✓ '{name}' added to BlueTally! (demo mode — not persisted)")
                    else:
                        ok, err = add_asset(name, tag, cat, loc, status, notes)
                        if ok:
                            st.success(f"✓ '{name}' added to BlueTally!")
                        else:
                            st.error(f"Insert failed: {err}")

# ══════════════════════════════════════════════════════════════════════════════
# PAGE 2: GIX Events  (Component E)
# ══════════════════════════════════════════════════════════════════════════════
else:
    st.title("📅 GIX Events")

    # ── Load data ─────────────────────────────────────────────────────────────
    if USE_MOCK:
        events = MOCK_EVENTS
        ev_error = None
    else:
        events, ev_error = load_events()

    # Error scenario 1: DB unreachable
    if ev_error:
        st.error(f"⚠️ Failed to load events from database: {ev_error}")
        if st.button("↺ Retry"):
            load_events.clear()
            st.rerun()
        st.stop()

    # ── Category filter ───────────────────────────────────────────────────────
    CATEGORIES = {
        "All":           "all",
        "🔧 Workshop":   "workshop",
        "🎤 Guest Lecture": "guest_lecture",
        "💼 Career Panel":  "career_panel",
        "ℹ️ Info Session":  "info_session",
        "🤝 Networking":    "networking",
    }
    selected_label = st.radio("Filter by category", list(CATEGORIES.keys()), horizontal=True)
    selected_cat   = CATEGORIES[selected_label]

    filtered_events = events if selected_cat == "all" else [e for e in events if e["category"] == selected_cat]

    if not filtered_events:
        st.info("No events in this category.")
    else:
        # Assert: pipeline check (Component E assert 1)
        assert isinstance(filtered_events, list), "filtered_events must be a list"
        # Assert: required fields present (Component E assert 2)
        for ev in filtered_events:
            assert "title" in ev and "event_date" in ev, f"Event missing required fields: {ev}"

        cols = st.columns(2)
        for i, ev in enumerate(sorted(filtered_events, key=lambda x: x["event_date"])):
            cat_emoji = {
                "workshop": "🔧", "guest_lecture": "🎤",
                "career_panel": "💼", "info_session": "ℹ️", "networking": "🤝"
            }.get(ev["category"], "📌")

            with cols[i % 2]:
                with st.container(border=True):
                    st.markdown(f"**{ev['title']}**")
                    st.caption(
                        f"{cat_emoji} {ev['category'].replace('_',' ').title()}"
                        f" &nbsp;|&nbsp; 📅 {ev['event_date']} {ev.get('event_time','')}"
                        f" &nbsp;|&nbsp; 📍 {ev.get('location','')}"
                    )
                    st.write(ev.get("description", ""))

    st.divider()

    # ── Add Event ─────────────────────────────────────────────────────────────
    with st.expander("➕ Add New Event", expanded=False):
        with st.form("add_event_form", clear_on_submit=True):
            title = st.text_input("Event Title *", placeholder="e.g., AI in Healthcare Workshop")
            col_cat, col_date = st.columns(2)
            ev_cat  = col_cat.selectbox("Category", ["workshop","guest_lecture","career_panel","info_session","networking"])
            ev_date = col_date.date_input("Date *", value=TODAY + timedelta(7))
            col_time, col_loc = st.columns(2)
            ev_time = col_time.time_input("Time")
            ev_loc  = col_loc.text_input("Location *", placeholder="e.g., GIX Atrium")
            ev_desc = st.text_area("Description")
            ev_submitted = st.form_submit_button("Save Event", type="primary")

            if ev_submitted:
                # Error scenario 3: missing required fields
                if not title.strip():
                    st.error("Event title is required.")
                elif not ev_loc.strip():
                    st.error("Location is required.")
                else:
                    if USE_MOCK:
                        st.success(f"✓ Event '{title}' saved! (demo mode — not persisted)")
                    else:
                        ok, err = add_event(title, ev_cat, ev_date, ev_time, ev_loc, ev_desc)
                        if ok:
                            st.success(f"✓ Event '{title}' added!")
                            st.rerun()
                        else:
                            # Error scenario 2: DB insert failure
                            st.error(f"Failed to save event: {err}")
