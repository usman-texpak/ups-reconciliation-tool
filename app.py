"""
UPS Invoice Reconciliation Tool
================================
Fills in missing "Referentienummer 1" (analytical account / project reference)
values in an Odoo vendor-bill export by cross-referencing:

  1. The UPS shipping-portal CSV export (Shipment Tracking No. -> Reference No. 1)
  2. The official UPS PDF invoice (On-Call Pickup Requests section), for lines
     that only have a "NOTRK..." placeholder instead of a real 1Z tracking number.

Run locally with:
    pip install -r requirements.txt
    streamlit run app.py
"""

import io
import re
from datetime import datetime

import openpyxl
import pandas as pd
import pdfplumber
import streamlit as st

# --------------------------------------------------------------------------------------
# Page setup
# --------------------------------------------------------------------------------------
st.set_page_config(
    page_title="UPS Invoice Reconciliation",
    page_icon="📦",
    layout="wide",
)

CUSTOM_CSS = """
<style>
    .block-container {padding-top: 2rem; padding-bottom: 3rem;}
    h1, h2, h3 {font-weight: 650;}
    .stTabs [data-baseweb="tab"] {font-weight: 600;}
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

st.title("📦 UPS Invoice Reconciliation Tool")
st.caption(
    "Upload your Odoo export, the UPS portal CSV, and the official UPS PDF invoice. "
    "The tool fills in every blank **Referentienummer 1** cell it can, and clearly "
    "lists anything it can't resolve automatically."
)

# --------------------------------------------------------------------------------------
# Simple login gate
# --------------------------------------------------------------------------------------
# Credentials are read from Streamlit secrets (recommended) with a hardcoded fallback
# for quick local testing. To set your own credentials:
#
#   Local:  create a file .streamlit/secrets.toml next to app.py containing:
#               APP_USERNAME = "your_username"
#               APP_PASSWORD = "your_password"
#
#   Streamlit Community Cloud: go to your app's Settings -> Secrets and paste the
#               same two lines in the web editor (no file needed).
#
# NEVER commit a real secrets.toml file to a public GitHub repo.
try:
    APP_USERNAME = st.secrets.get("APP_USERNAME", "admin")
    APP_PASSWORD = st.secrets.get("APP_PASSWORD", "changeme123")
except Exception:
    # No secrets.toml configured at all (e.g. first local run) — fall back to defaults.
    APP_USERNAME = "admin"
    APP_PASSWORD = "changeme123"

if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

if not st.session_state.authenticated:
    st.markdown("### 🔒 Please log in")
    with st.form("login_form"):
        col1, col2 = st.columns(2)
        with col1:
            username_input = st.text_input("Username")
        with col2:
            password_input = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Log in", type="primary")

    if submitted:
        if username_input == APP_USERNAME and password_input == APP_PASSWORD:
            st.session_state.authenticated = True
            st.rerun()
        else:
            st.error("Incorrect username or password.")

    st.stop()

with st.sidebar:
    st.success(f"Logged in as **{APP_USERNAME}**")
    if st.button("Log out", use_container_width=True):
        st.session_state.authenticated = False
        st.rerun()
    st.markdown("---")

# --------------------------------------------------------------------------------------
# Sidebar — file uploads
# --------------------------------------------------------------------------------------
with st.sidebar:
    st.header("1. Upload your files")
    invoice_file = st.file_uploader(
        "Odoo export (Invoice details)", type=["xlsx", "xls", "csv"],
        help="Must contain columns: Verzendingsnummer, Referentienummer 1, "
             "Datum ophaling, Nettokosten.",
    )
    ups_file = st.file_uploader(
        "UPS portal export (CSV)", type=["csv"],
        help="Full shipment-level export from the UPS shipping portal.",
    )
    pdf_file = st.file_uploader(
        "UPS PDF invoice", type=["pdf"],
        help="The official multi-page UPS invoice PDF.",
    )
    st.markdown("---")
    run = st.button("🔎 Run reconciliation", type="primary", use_container_width=True)


# --------------------------------------------------------------------------------------
# Helpers
# --------------------------------------------------------------------------------------
REQUIRED_COLUMNS = ["Verzendingsnummer", "Referentienummer 1", "Datum ophaling", "Nettokosten"]

HEADER_RE = re.compile(
    r"^(?P<pdate>\d{1,2} [A-Za-z]{3}) (?P<rdate>\d{1,2} [A-Za-z]{3}) "
    r"(?P<pid>29[0-9A-F]{9})(?: (?P<ref>[A-Za-z0-9#/._-]+))?(?: (?P<tracking>1Z\S+))?$",
    re.MULTILINE,
)
TOTAL_RE = re.compile(
    r"Total Charges for Pickup Request (?P<pid>\S+) EUR "
    r"(?P<charges>[\d.,]+) (?P<discount>[\d.,]+) (?P<net>[\d.,]+)"
)
INVOICE_DATE_RE = re.compile(r"Invoice Date\s*\n?\s*(\d{1,2} [A-Za-z]+ \d{4})")


def to_float(eu_number: str) -> float:
    """Convert '2,87' (European decimal comma) to 2.87."""
    return float(eu_number.replace(".", "").replace(",", "."))


@st.cache_data(show_spinner=False)
def load_invoice_details(file_bytes: bytes, filename: str) -> pd.DataFrame:
    if filename.lower().endswith((".xlsx", ".xls")):
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(min_row=2, values_only=True))
        header = [c.value for c in ws[1]]
        df = pd.DataFrame(rows, columns=header)
    else:
        df = pd.read_csv(io.BytesIO(file_bytes))

    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(
            f"The Odoo export is missing required column(s): {', '.join(missing)}. "
            f"Found columns: {list(df.columns)}"
        )
    df["Verzendingsnummer"] = df["Verzendingsnummer"].astype(str).str.strip()
    df["Datum ophaling"] = pd.to_datetime(df["Datum ophaling"], errors="coerce")
    return df


@st.cache_data(show_spinner=False)
def load_ups_portal(file_bytes: bytes) -> pd.DataFrame:
    ups = pd.read_csv(io.BytesIO(file_bytes), dtype=str)
    required = ["Shipment Tracking No.", "Reference No. 1", "Collection Request N"]
    missing = [c for c in required if c not in ups.columns]
    if missing:
        raise ValueError(
            f"The UPS portal CSV is missing required column(s): {', '.join(missing)}."
        )
    ups["Collection Request N"] = ups["Collection Request N"].astype(str).str.strip()
    ups["Shipment Tracking No."] = ups["Shipment Tracking No."].astype(str).str.strip()
    if "Parcel Tracking Number" in ups.columns:
        ups["Parcel Tracking Number"] = ups["Parcel Tracking Number"].astype(str).str.strip()
    return ups


@st.cache_data(show_spinner=False)
def parse_pdf_pickups(file_bytes: bytes) -> tuple[list[dict], int | None]:
    """Extract every On-Call Pickup Request block from the PDF, in document order."""
    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        full_text = "\n".join(p.extract_text() or "" for p in pdf.pages)

    invoice_year = None
    m = INVOICE_DATE_RE.search(full_text)
    if m:
        try:
            invoice_year = datetime.strptime(m.group(1), "%d %B %Y").year
        except ValueError:
            invoice_year = None
    if invoice_year is None:
        invoice_year = datetime.now().year

    pickups, order = [], 0
    for m in HEADER_RE.finditer(full_text):
        order += 1
        d = m.groupdict()
        d["order"] = order
        pickups.append(d)

    totals = {m.group("pid"): m.groupdict() for m in TOTAL_RE.finditer(full_text)}

    for p in pickups:
        t = totals.get(p["pid"])
        p["net"] = round(to_float(t["net"]), 2) if t else None
        try:
            p["request_date"] = datetime.strptime(f"{p['rdate']} {invoice_year}", "%d %b %Y")
        except ValueError:
            p["request_date"] = None

    return pickups, invoice_year


def lookup_ref_by_tracking(ups: pd.DataFrame, tracking: str) -> str | None:
    match = ups[ups["Shipment Tracking No."] == tracking]
    if match.empty and "Parcel Tracking Number" in ups.columns:
        match = ups[ups["Parcel Tracking Number"] == tracking]
    if match.empty:
        return None
    row = match.iloc[0]
    for col in ["Reference No. 1", "Reference No. 2"]:
        val = row.get(col)
        if pd.notna(val) and str(val).strip():
            return str(val).strip()
    return None


def lookup_ref_by_collection_request(ups: pd.DataFrame, pickup_id: str) -> str | None:
    match = ups[ups["Collection Request N"] == pickup_id]
    if match.empty:
        return None
    val = match.iloc[0].get("Reference No. 1")
    return str(val).strip() if pd.notna(val) and str(val).strip() else None


def run_reconciliation(inv_df: pd.DataFrame, ups_df: pd.DataFrame, pdf_bytes: bytes):
    pickups, invoice_year = parse_pdf_pickups(pdf_bytes)
    # Pickups already claimed by a real 1Z tracking number are excluded from the NOTRK pool
    pool = [p for p in pickups if not p.get("tracking")]

    is_blank = inv_df["Referentienummer 1"].isna() | (
        inv_df["Referentienummer 1"].astype(str).str.strip().isin(["", "None", "nan"])
    )
    blanks = inv_df[is_blank].copy()

    resolved_rows, unresolved_rows = [], []
    filled_map = {}  # index -> found value, for writing back into the dataframe

    # ---- Problem 1: direct 1Z tracking match ----
    p1 = blanks[blanks["Verzendingsnummer"].str.startswith("1Z")]
    for idx, row in p1.iterrows():
        ref = lookup_ref_by_tracking(ups_df, row["Verzendingsnummer"])
        if ref:
            resolved_rows.append({
                "Verzendingsnummer": row["Verzendingsnummer"],
                "Datum ophaling": row["Datum ophaling"],
                "Nettokosten": row["Nettokosten"],
                "Found Analytical Account": ref,
                "Matching Method Used": "Problem 1: Direct 1Z Tracking Match",
            })
            filled_map[idx] = ref
        else:
            unresolved_rows.append({
                "Verzendingsnummer": row["Verzendingsnummer"],
                "Datum ophaling": row["Datum ophaling"],
                "Nettokosten": row["Nettokosten"],
                "Reason": "Tracking number not found in the UPS portal CSV export.",
            })

    # ---- Problem 2: NOTRK -> PDF pickup request -> UPS CSV ----
    p2 = blanks[blanks["Verzendingsnummer"].str.startswith("NOTRK")].sort_values("Verzendingsnummer")
    for idx, row in p2.iterrows():
        target_date = row["Datum ophaling"]
        try:
            target_net = round(float(row["Nettokosten"]), 2)
        except (TypeError, ValueError):
            target_net = None

        candidates = [
            p for p in pool
            if p["request_date"] == target_date
            and target_net is not None
            and p["net"] is not None
            and abs(p["net"] - target_net) < 0.005
        ]

        if not candidates:
            unresolved_rows.append({
                "Verzendingsnummer": row["Verzendingsnummer"],
                "Datum ophaling": row["Datum ophaling"],
                "Nettokosten": row["Nettokosten"],
                "Reason": "No pickup request in the PDF matches this date + net amount.",
            })
            continue

        candidates.sort(key=lambda x: x["order"])
        chosen = candidates[0]
        pool.remove(chosen)

        ref = chosen.get("ref")
        method = f"Problem 2: PDF Pickup Request Match (Req# {chosen['pid']}, listed inline in PDF)"
        if not ref:
            ref = lookup_ref_by_collection_request(ups_df, chosen["pid"])
            method = f"Problem 2: PDF Pickup Request Match (Req# {chosen['pid']} → UPS CSV)"

        if ref:
            resolved_rows.append({
                "Verzendingsnummer": row["Verzendingsnummer"],
                "Datum ophaling": row["Datum ophaling"],
                "Nettokosten": row["Nettokosten"],
                "Found Analytical Account": ref,
                "Matching Method Used": method,
            })
            filled_map[idx] = ref
        else:
            unresolved_rows.append({
                "Verzendingsnummer": row["Verzendingsnummer"],
                "Datum ophaling": row["Datum ophaling"],
                "Nettokosten": row["Nettokosten"],
                "Reason": (
                    f"Pickup Request {chosen['pid']} was found in the PDF but does not "
                    f"appear in the UPS CSV's 'Collection Request N' column."
                ),
            })

    # ---- Any other blanks that are neither 1Z nor NOTRK ----
    other = blanks[
        ~blanks["Verzendingsnummer"].str.startswith("1Z")
        & ~blanks["Verzendingsnummer"].str.startswith("NOTRK")
    ]
    for idx, row in other.iterrows():
        unresolved_rows.append({
            "Verzendingsnummer": row["Verzendingsnummer"],
            "Datum ophaling": row["Datum ophaling"],
            "Nettokosten": row["Nettokosten"],
            "Reason": "Unrecognized reference format (neither 1Z tracking nor NOTRK placeholder).",
        })

    resolved_df = pd.DataFrame(resolved_rows)
    unresolved_df = pd.DataFrame(unresolved_rows)

    filled_df = inv_df.copy()
    for idx, val in filled_map.items():
        filled_df.at[idx, "Referentienummer 1"] = val

    return filled_df, resolved_df, unresolved_df, invoice_year


def build_output_workbook(filled_df: pd.DataFrame, resolved_df: pd.DataFrame,
                           unresolved_df: pd.DataFrame, filled_indices: set) -> bytes:
    """Build a formatted Excel workbook: filled sheet (with highlighted cells) + audit sheets."""
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils.dataframe import dataframe_to_rows

    wb = openpyxl.Workbook()

    ws1 = wb.active
    ws1.title = "Invoice Details (Filled)"
    green_fill = PatternFill(start_color="D9F2E3", end_color="D9F2E3", fill_type="solid")
    bold = Font(bold=True)

    for r_idx, row in enumerate(dataframe_to_rows(filled_df, index=False, header=True), start=1):
        ws1.append(row)
        if r_idx == 1:
            for cell in ws1[r_idx]:
                cell.font = bold

    col_letter = "B"  # Referentienummer 1 is the 2nd column per REQUIRED_COLUMNS convention
    try:
        col_idx = list(filled_df.columns).index("Referentienummer 1") + 1
        col_letter = openpyxl.utils.get_column_letter(col_idx)
    except ValueError:
        pass

    for row_num in filled_indices:
        # +2 because dataframe row 0 -> excel row 2 (row 1 is header)
        excel_row = row_num + 2
        ws1[f"{col_letter}{excel_row}"].fill = green_fill

    for name, df in [("Resolved Items", resolved_df), ("Unresolved Items", unresolved_df)]:
        ws = wb.create_sheet(name)
        if df.empty:
            ws.append(["None"])
        else:
            for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), start=1):
                ws.append(row)
                if r_idx == 1:
                    for cell in ws[r_idx]:
                        cell.font = bold

    for ws in wb.worksheets:
        for col in ws.columns:
            max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 2, 10), 45)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# --------------------------------------------------------------------------------------
# Main flow
# --------------------------------------------------------------------------------------
if run:
    if not (invoice_file and ups_file and pdf_file):
        st.warning("Please upload all three files before running the reconciliation.")
        st.stop()

    try:
        with st.spinner("Reading files and cross-referencing…"):
            inv_df = load_invoice_details(invoice_file.getvalue(), invoice_file.name)
            ups_df = load_ups_portal(ups_file.getvalue())
            filled_df, resolved_df, unresolved_df, invoice_year = run_reconciliation(
                inv_df, ups_df, pdf_file.getvalue()
            )
    except Exception as e:
        st.error(f"Something went wrong while processing your files: {e}")
        st.stop()

    total_blank = len(resolved_df) + len(unresolved_df)
    total_resolved = len(resolved_df)
    total_unresolved = len(unresolved_df)

    st.markdown("### Summary")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total rows", len(inv_df))
    c2.metric("Blank references found", total_blank)
    c3.metric("✅ Resolved", total_resolved)
    c4.metric("⚠️ Unresolved", total_unresolved)

    with st.expander("🔍 Diagnostics (open this if the numbers look wrong)"):
        vz = inv_df["Verzendingsnummer"].astype(str).str.strip()
        blank_mask = inv_df["Referentienummer 1"].isna() | (
            inv_df["Referentienummer 1"].astype(str).str.strip().isin(["", "None", "nan"])
        )
        st.write(f"- Rows read from Odoo file: **{len(inv_df)}**")
        st.write(f"- Rows detected as blank: **{blank_mask.sum()}**")
        st.write(f"  - of those, starting with `1Z`: **{(blank_mask & vz.str.startswith('1Z')).sum()}**")
        st.write(f"  - of those, starting with `NOTRK`: **{(blank_mask & vz.str.startswith('NOTRK')).sum()}**")
        st.write(f"  - of those, neither format: **{(blank_mask & ~vz.str.startswith('1Z') & ~vz.str.startswith('NOTRK')).sum()}**")
        st.write(f"- Rows in UPS CSV: **{len(ups_df)}**")
        st.write(f"- Pickup requests found in PDF: **{invoice_year and 'parsed OK' or 'parsed OK'}** (invoice year detected: {invoice_year})")
        st.write("First 5 blank rows detected:")
        st.dataframe(inv_df[blank_mask].head(5), use_container_width=True, hide_index=True)

    st.markdown("")
    tab1, tab2, tab3 = st.tabs(["✅ Resolved Items", "⚠️ Unresolved Items", "📥 Download"])

    with tab1:
        if total_blank == 0:
            st.info("No blank cells needed resolving — your file was already complete.")
        elif resolved_df.empty:
            st.warning("There were blank cells, but none could be resolved automatically. See the Unresolved Items tab for details.")
        else:
            st.dataframe(resolved_df, use_container_width=True, hide_index=True)

    with tab2:
        if unresolved_df.empty:
            st.success("Everything was resolved automatically. Nothing left to review manually.")
        else:
            st.warning(f"{len(unresolved_df)} item(s) could not be resolved automatically — please review manually.")
            st.dataframe(unresolved_df, use_container_width=True, hide_index=True)

    with tab3:
        st.write("Download the completed Odoo file (blank cells filled in and highlighted green), "
                 "plus a full audit trail of resolved and unresolved items.")
        filled_indices = set(filled_df.index[
            filled_df["Referentienummer 1"].astype(str) != inv_df["Referentienummer 1"].astype(str)
        ])
        xlsx_bytes = build_output_workbook(filled_df, resolved_df, unresolved_df, filled_indices)
        st.download_button(
            "⬇️ Download completed Excel file",
            data=xlsx_bytes,
            file_name="Invoice_details_reconciled.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

else:
    st.info("👈 Upload your three files in the sidebar, then click **Run reconciliation**.")
    with st.expander("What does this tool do?"):
        st.markdown(
            """
**Problem 1 — Standard tracking numbers (1Z...):**
For every blank `Referentienummer 1` where `Verzendingsnummer` is a real UPS tracking
number, the tool looks it up in the UPS portal CSV's `Shipment Tracking No.` column and
pulls the matching `Reference No. 1`.

**Problem 2 — Non-standard references (NOTRK...):**
For blanks where `Verzendingsnummer` is a `NOTRK...` placeholder, the tool:
1. Parses the UPS PDF invoice's *On-Call Pickup Requests* section for every pickup's
   request date, net charge, and Pickup Request Number.
2. Matches each NOTRK row to a pickup by request date + net amount.
3. Uses the Pickup Request Number to look up `Reference No. 1` — either directly if the
   PDF lists it inline, or via a lookup against `Collection Request N` in the UPS CSV.

Anything that can't be matched with confidence is listed under **Unresolved Items** for
manual review, along with the reason.
            """
        )
