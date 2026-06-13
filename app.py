"""
Weekly Amazon PPC Update Generator
Stonecutter — internal tool
"""

import os
import sys
import json
import streamlit as st
from datetime import date
from io import BytesIO

sys.path.insert(0, os.path.dirname(__file__))
from generate_narrative import generate_narrative
from generate_pptx import create_pptx
from db_queries import get_connection, get_accounts, load_ppc_data

# ---------------------------------------------------------------------------
# Tests log helpers
# ---------------------------------------------------------------------------
TESTS_LOG_PATH = os.path.join(os.path.dirname(__file__), "tests_log.json")

def _load_tests_log() -> dict:
    try:
        with open(TESTS_LOG_PATH, "r") as f:
            return json.load(f)
    except Exception:
        return {}

def _save_tests_log(log: dict):
    with open(TESTS_LOG_PATH, "w") as f:
        json.dump(log, f, indent=2)

# ---------------------------------------------------------------------------
# Page config
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="PPC Update Generator",
    page_icon="📊",
    layout="wide",
)

st.title("Weekly Amazon PPC Update Generator")
st.caption("Stonecutter — select a client, load from DB, then review and generate.")
st.divider()

# ---------------------------------------------------------------------------
# Session state init
# ---------------------------------------------------------------------------
_ss_defaults = {
    "n_products": 3,
    "n_tests": 2,
    "n_upcoming": 3,
    "narrative": None,
    "pptx_bytes": None,
    "db_load_error": None,
    "db_loaded": False,
}
for k, v in _ss_defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v

# ---------------------------------------------------------------------------
# Sidebar — config
# ---------------------------------------------------------------------------
with st.sidebar:
    st.header("Configuration")

    # API key
    env_key = os.environ.get("ANTHROPIC_API_KEY", "")
    if env_key:
        api_key = env_key
        st.success("Anthropic key loaded from environment.")
    else:
        api_key = st.text_input(
            "Anthropic API Key",
            type="password",
            help="Set ANTHROPIC_API_KEY env var to avoid entering this each session.",
        )

    st.divider()

    # ── Database ────────────────────────────────────────────────────────────
    st.header("Database")

    env_conn = os.environ.get("STONECUTTER_DB_CONN", "")
    if env_conn:
        db_conn_str = env_conn
        st.success("DB connection loaded from environment.")
    else:
        db_conn_str = st.text_input(
            "Connection String",
            type="password",
            help=(
                "pyodbc format, e.g.:\n"
                "Driver={ODBC Driver 17 for SQL Server};"
                "Server=myserver;Database=mydb;Trusted_Connection=yes;"
            ),
            key="db_conn_input",
        )

    # Client selector — populated from DB
    accounts = []
    if db_conn_str:
        try:
            _conn = get_connection(db_conn_str)
            accounts = get_accounts(_conn)
            _conn.close()
        except Exception as e:
            st.error(f"DB error: {e}")

    account_options = {a["name"]: a for a in accounts}
    selected_name = st.selectbox(
        "Client",
        options=list(account_options.keys()),
        index=0 if account_options else None,
    )
    selected_account = account_options.get(selected_name, {})
    selected_client_name  = selected_account.get("client_name", "")
    selected_country_code = selected_account.get("country_code", "US")

    st.divider()
    st.header("Report Period")

    report_date    = st.date_input("Report Date", value=date.today())
    current_period = st.text_input("Current Period", placeholder="e.g. April")
    prior_period   = st.text_input("Prior Period", placeholder="e.g. March")

    st.divider()

    # ── Manage Tests ────────────────────────────────────────────────────────
    st.header("Manage Tests")
    if selected_name:
        tests_log = _load_tests_log()
        account_tests = tests_log.get(selected_name, [])

        # Display existing active tests with a "Mark complete" button each
        active_tests = [t for t in account_tests if not t.get("completed")]
        if active_tests:
            st.caption(f"{len(active_tests)} active test(s) for {selected_name}")
            for idx, t in enumerate(account_tests):
                if t.get("completed"):
                    continue
                col_a, col_b = st.columns([4, 1])
                col_a.markdown(f"**{t['test']}**  \n*Started {t.get('started', '?')}*")
                if col_b.button("✓ Done", key=f"complete_test_{idx}"):
                    account_tests[idx]["completed"] = True
                    tests_log[selected_name] = account_tests
                    _save_tests_log(tests_log)
                    st.rerun()
        else:
            st.caption("No active tests.")

        # Add new test
        with st.expander("+ Add new test"):
            new_test_name = st.text_input("Test description", key="new_test_input")
            new_test_date = st.date_input("Started", value=date.today(), key="new_test_date")
            if st.button("Add Test", key="add_test_btn"):
                if new_test_name.strip():
                    account_tests.append({
                        "test": new_test_name.strip(),
                        "started": new_test_date.strftime("%Y-%m-%d"),
                        "completed": False,
                    })
                    tests_log[selected_name] = account_tests
                    _save_tests_log(tests_log)
                    st.rerun()
    else:
        st.caption("Select a client to manage tests.")

    st.divider()

    # ── Load from DB button ─────────────────────────────────────────────────
    def _load_from_db():
        if not db_conn_str:
            st.session_state["db_load_error"] = "No connection string configured."
            return
        if not selected_client_name:
            st.session_state["db_load_error"] = "No client selected."
            return
        try:
            conn = get_connection(db_conn_str)
            data = load_ppc_data(conn, selected_client_name, selected_country_code, report_date)
            conn.close()

            # ── Sales ──────────────────────────────────────────────────────
            s = data["sales"]
            st.session_state["sales_mtd"]      = int(s["mtd"])
            st.session_state["sales_vs_prior"]  = float(s["vs_prior_pct"])
            st.session_state["sales_pacing"]    = int(s["pacing"])

            # ── TACoS / Spend ──────────────────────────────────────────────
            t = data["tacos"]
            st.session_state["tacos_mtd"]          = float(t["mtd_pct"])
            st.session_state["tacos_prior"]         = float(t["prior_pct"])
            st.session_state["tacos_target"]        = float(t["target_max_pct"])
            st.session_state["daily_spend"]         = int(t["daily_spend"])
            st.session_state["prior_daily_spend"]   = int(t["prior_daily_spend"])
            st.session_state["spend_pacing"]        = int(t["spend_pacing"])
            st.session_state["prior_month_spend"]   = int(t["prior_month_spend"])
            st.session_state["spend_mm_change"]     = float(t["spend_mm_change_pct"])

            # ── ROAS ───────────────────────────────────────────────────────
            r = data["roas"]
            st.session_state["roas_mtd"]           = float(r["mtd"])
            st.session_state["roas_prior"]          = float(r["prior"])
            st.session_state["roas_floor"]          = float(r["floor_target"])
            st.session_state["branded_roas"]        = float(r["branded_mtd"])
            st.session_state["branded_roas_prior"]  = float(r["branded_prior"])
            st.session_state["branded_pct"]         = float(r["branded_pct_of_spend"])
            st.session_state["branded_spend_amt"]   = int(r["branded_spend"])

            # ── Products ───────────────────────────────────────────────────
            products = data["products"]
            st.session_state["n_products"] = max(len(products), 1)
            for i, prod in enumerate(products):
                st.session_state[f"p_name_{i}"]    = prod["name"]
                st.session_state[f"p_roas_{i}"]    = prod["roas_mtd"]
                st.session_state[f"p_mm_{i}"]      = prod["mm_change"]
                st.session_state[f"p_drivers_{i}"] = prod["drivers"]

            # ── Tests (from tests_log.json) ────────────────────────────────
            tests_log = _load_tests_log()
            active_tests = [
                t for t in tests_log.get(selected_name, [])
                if not t.get("completed")
            ]
            if active_tests:
                st.session_state["n_tests"] = len(active_tests)
                for i, t in enumerate(active_tests):
                    st.session_state[f"t_name_{i}"]    = t["test"]
                    st.session_state[f"t_status_{i}"]  = "Active"
                    st.session_state[f"t_metrics_{i}"] = ""
                    st.session_state[f"t_notes_{i}"]   = ""

            st.session_state["db_load_error"] = None
            st.session_state["db_loaded"]      = True

        except Exception as e:
            st.session_state["db_load_error"] = str(e)
            st.session_state["db_loaded"]      = False

    st.button(
        "🔄 Load from Database",
        on_click=_load_from_db,
        use_container_width=True,
        type="primary",
        disabled=not (db_conn_str and selected_client_name),
    )

    if st.session_state.get("db_loaded"):
        st.success(f"Loaded: {selected_name}")
    if st.session_state.get("db_load_error"):
        st.error(st.session_state["db_load_error"])

# ---------------------------------------------------------------------------
# DB load status banner
# ---------------------------------------------------------------------------
if st.session_state.get("db_loaded"):
    st.info(
        f"Data loaded from database for **{selected_name}** "
        f"(period through {report_date.strftime('%b %d')}). "
        "Review the numbers below — add context notes and tests before generating.",
        icon="✅",
    )

# ---------------------------------------------------------------------------
# Section 1 — Sales Performance
# ---------------------------------------------------------------------------
st.subheader("Sales Performance")
c1, c2, c3 = st.columns(3)
with c1:
    sales_mtd = st.number_input(
        "MTD Gross Sales ($)", min_value=0, step=1000, format="%d", key="sales_mtd"
    )
with c2:
    sales_vs_prior = st.number_input(
        "vs Prior Month (%)", step=0.1, format="%.1f", key="sales_vs_prior",
        help="Positive = up, negative = down"
    )
with c3:
    sales_pacing = st.number_input(
        "Revenue Pacing to End ($)", min_value=0, step=1000, format="%d", key="sales_pacing"
    )

sales_notes = st.text_area(
    "Sales context (optional)",
    placeholder="e.g. M1 Kit inventory returned to FBA mid-month; comping against strong early-month days.",
    height=68, key="sales_notes",
)

st.divider()

# ---------------------------------------------------------------------------
# Section 2 — TACoS & Spend
# ---------------------------------------------------------------------------
st.subheader("TACoS & Spend")

c1, c2, c3 = st.columns(3)
with c1:
    tacos_mtd = st.number_input(
        "MTD TACoS (%)", min_value=0.0, step=0.1, format="%.1f", key="tacos_mtd"
    )
with c2:
    tacos_prior = st.number_input(
        "Prior Month TACoS (%)", min_value=0.0, step=0.1, format="%.1f", key="tacos_prior"
    )
with c3:
    tacos_target = st.number_input(
        "TACoS Target / Max (%)", min_value=0.0, step=0.1, format="%.1f",
        key="tacos_target",
    )

c1, c2, c3 = st.columns(3)
with c1:
    daily_spend = st.number_input(
        "Daily Spend Avg ($)", min_value=0, step=100, format="%d", key="daily_spend"
    )
with c2:
    prior_daily_spend = st.number_input(
        "Prior Month Daily Spend Avg ($)", min_value=0, step=100, format="%d",
        key="prior_daily_spend"
    )
with c3:
    spend_pacing = st.number_input(
        "Monthly Spend Pacing ($)", min_value=0, step=1000, format="%d", key="spend_pacing"
    )

c1, c2 = st.columns(2)
with c1:
    prior_month_spend = st.number_input(
        "Prior Month Total Spend ($)", min_value=0, step=1000, format="%d",
        key="prior_month_spend"
    )
with c2:
    spend_mm_change = st.number_input(
        "Spend M/M Change (%)", step=0.1, format="%.1f", key="spend_mm_change"
    )

tacos_notes = st.text_area(
    "TACoS / spend context (optional)",
    placeholder="e.g. Pushing harder on ToS is inflating CPCs; inventory issues limiting scalable SKUs.",
    height=68, key="tacos_notes",
)

st.divider()

# ---------------------------------------------------------------------------
# Section 3 — ROAS
# ---------------------------------------------------------------------------
st.subheader("ROAS")

c1, c2, c3 = st.columns(3)
with c1:
    roas_mtd = st.number_input(
        "Overall ROAS MTD", min_value=0.0, step=0.01, format="%.2f", key="roas_mtd"
    )
with c2:
    roas_prior = st.number_input(
        "Prior Month ROAS", min_value=0.0, step=0.01, format="%.2f", key="roas_prior"
    )
with c3:
    roas_floor = st.number_input(
        "ROAS Floor Target", min_value=0.0, step=0.01, format="%.2f", key="roas_floor",
    )

c1, c2, c3, c4 = st.columns(4)
with c1:
    branded_roas = st.number_input(
        "Branded ROAS MTD", min_value=0.0, step=0.01, format="%.2f", key="branded_roas"
    )
with c2:
    branded_roas_prior = st.number_input(
        "Prior Month Branded ROAS", min_value=0.0, step=0.01, format="%.2f",
        key="branded_roas_prior"
    )
with c3:
    branded_pct = st.number_input(
        "Branded % of Total Spend", min_value=0.0, step=0.1, format="%.1f", key="branded_pct"
    )
with c4:
    branded_spend_amt = st.number_input(
        "Branded Spend MTD ($)", min_value=0, step=100, format="%d", key="branded_spend_amt"
    )

roas_notes = st.text_area(
    "ROAS context (optional)",
    placeholder="e.g. ROAS dip driven by CPC inflation on ToS, not CVR decline.",
    height=68, key="roas_notes",
)

st.divider()

# ---------------------------------------------------------------------------
# Section 4 — Product Performance (dynamic rows)
# ---------------------------------------------------------------------------
st.subheader("Product Performance")
st.caption("Populated from DB. Edit names, add context in the drivers column, or add rows.")

col_labels = st.columns([2.2, 1.1, 1.1, 3.5])
col_labels[0].markdown("**Product**")
col_labels[1].markdown("**ROAS MTD**")
col_labels[2].markdown("**M/M Change**")
col_labels[3].markdown("**Key Drivers / Notes**")

for i in range(st.session_state.n_products):
    c1, c2, c3, c4 = st.columns([2.2, 1.1, 1.1, 3.5])
    c1.text_input("", placeholder="e.g. Multi Tablets",   key=f"p_name_{i}",    label_visibility="collapsed")
    c2.text_input("", placeholder="1.54",                 key=f"p_roas_{i}",    label_visibility="collapsed")
    c3.text_input("", placeholder="-12%",                 key=f"p_mm_{i}",      label_visibility="collapsed")
    c4.text_input("", placeholder="CPC up 10%, CVR flat", key=f"p_drivers_{i}", label_visibility="collapsed")

if st.button("+ Add Product Row"):
    st.session_state.n_products += 1
    st.rerun()

st.divider()

# ---------------------------------------------------------------------------
# Section 5 — Active Tests (dynamic rows, always manual)
# ---------------------------------------------------------------------------
st.subheader("Active Tests")
st.caption("Leave Name blank to skip a row.")

col_labels = st.columns([2, 1, 2.5, 3])
col_labels[0].markdown("**Test Name**")
col_labels[1].markdown("**Status**")
col_labels[2].markdown("**Key Metrics**")
col_labels[3].markdown("**Notes / Analysis**")

STATUS_OPTIONS = ["Active", "Paused", "Completed"]

for i in range(st.session_state.n_tests):
    c1, c2, c3, c4 = st.columns([2, 1, 2.5, 3])
    c1.text_input("", placeholder="e.g. Branded SBV Test",              key=f"t_name_{i}",    label_visibility="collapsed")
    c2.selectbox("", STATUS_OPTIONS,                                     key=f"t_status_{i}",  label_visibility="collapsed")
    c3.text_input("", placeholder="250 purchases, 71% NTB, 1.71 ROAS",  key=f"t_metrics_{i}", label_visibility="collapsed")
    c4.text_input("", placeholder="Still seeing strong NTB — recommend continuing", key=f"t_notes_{i}", label_visibility="collapsed")

if st.button("+ Add Test Row"):
    st.session_state.n_tests += 1
    st.rerun()

st.divider()

# ---------------------------------------------------------------------------
# Section 6 — Upcoming / Planning (dynamic, always manual)
# ---------------------------------------------------------------------------
st.subheader("Upcoming / Planning")
st.caption("One item per row. Leave blank to skip.")

for i in range(st.session_state.n_upcoming):
    st.text_input(
        f"Item {i + 1}", placeholder="e.g. Launch DSP retargeting for Multi products",
        key=f"u_item_{i}", label_visibility="collapsed",
    )

if st.button("+ Add Upcoming Item"):
    st.session_state.n_upcoming += 1
    st.rerun()

st.divider()

# ---------------------------------------------------------------------------
# Generate
# ---------------------------------------------------------------------------
if st.button("Generate Update", type="primary", use_container_width=True):

    errors = []
    if not api_key:
        errors.append("Anthropic API key is required.")
    if not st.session_state.get("sales_mtd"):
        errors.append("Sales data is missing — load from DB or enter manually.")
    if not current_period:
        errors.append("Current Period is required (sidebar).")

    if errors:
        for e in errors:
            st.error(e)
    else:
        # Collect products
        products = []
        for i in range(st.session_state.n_products):
            name = st.session_state.get(f"p_name_{i}", "").strip()
            if name:
                products.append({
                    "name":      name,
                    "roas_mtd":  st.session_state.get(f"p_roas_{i}", ""),
                    "mm_change": st.session_state.get(f"p_mm_{i}", ""),
                    "drivers":   st.session_state.get(f"p_drivers_{i}", ""),
                })

        # Collect tests
        tests = []
        for i in range(st.session_state.n_tests):
            name = st.session_state.get(f"t_name_{i}", "").strip()
            if name:
                tests.append({
                    "name":    name,
                    "status":  st.session_state.get(f"t_status_{i}", "Active"),
                    "metrics": st.session_state.get(f"t_metrics_{i}", ""),
                    "notes":   st.session_state.get(f"t_notes_{i}", ""),
                })

        upcoming = [
            st.session_state.get(f"u_item_{i}", "").strip()
            for i in range(st.session_state.n_upcoming)
            if st.session_state.get(f"u_item_{i}", "").strip()
        ]

        data = {
            "client_name":    selected_name or "Client",
            "report_date":    report_date.strftime("%B %d, %Y"),
            "current_period": current_period,
            "prior_period":   prior_period,
            "sales": {
                "mtd":          st.session_state.sales_mtd,
                "vs_prior_pct": st.session_state.sales_vs_prior,
                "pacing":       st.session_state.sales_pacing,
                "notes":        st.session_state.sales_notes,
            },
            "tacos": {
                "mtd_pct":             st.session_state.tacos_mtd,
                "prior_pct":           st.session_state.tacos_prior,
                "target_max_pct":      st.session_state.tacos_target,
                "daily_spend":         st.session_state.daily_spend,
                "prior_daily_spend":   st.session_state.prior_daily_spend,
                "spend_pacing":        st.session_state.spend_pacing,
                "prior_month_spend":   st.session_state.prior_month_spend,
                "spend_mm_change_pct": st.session_state.spend_mm_change,
                "notes":               st.session_state.tacos_notes,
            },
            "roas": {
                "mtd":                  st.session_state.roas_mtd,
                "prior":                st.session_state.roas_prior,
                "floor_target":         st.session_state.roas_floor,
                "branded_mtd":          st.session_state.branded_roas,
                "branded_prior":        st.session_state.branded_roas_prior,
                "branded_pct_of_spend": st.session_state.branded_pct,
                "branded_spend":        st.session_state.branded_spend_amt,
                "notes":                st.session_state.roas_notes,
            },
            "products": products,
            "tests":    tests,
            "upcoming": upcoming,
        }

        with st.spinner("Generating narrative with Claude..."):
            narrative = generate_narrative(data, api_key)
            st.session_state.narrative = narrative

        with st.spinner("Building PowerPoint deck..."):
            pptx_bytes = create_pptx(data, narrative)
            st.session_state.pptx_bytes = pptx_bytes

        st.success("Done!")

# ---------------------------------------------------------------------------
# Output
# ---------------------------------------------------------------------------
if st.session_state.narrative:
    st.divider()
    st.subheader("Written Update")
    st.text_area(
        "Copy into Google Doc or paste into email:",
        value=st.session_state.narrative,
        height=480,
        key="narrative_display",
    )

    fname_base = f"{(selected_name or 'client').replace(' ', '_')}_{current_period or 'update'}_PPC_Update"

    c1, c2 = st.columns(2)
    with c1:
        st.download_button(
            "⬇ Download Written Update (.txt)",
            data=st.session_state.narrative.encode("utf-8"),
            file_name=f"{fname_base}.txt",
            mime="text/plain",
            use_container_width=True,
        )
    with c2:
        if st.session_state.pptx_bytes:
            st.download_button(
                "⬇ Download PowerPoint (.pptx)",
                data=st.session_state.pptx_bytes,
                file_name=f"{fname_base}.pptx",
                mime=(
                    "application/vnd.openxmlformats-officedocument"
                    ".presentationml.presentation"
                ),
                use_container_width=True,
            )
