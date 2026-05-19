import streamlit as st
import pandas as pd
import gspread
from google.oauth2.service_account import Credentials
import json

st.set_page_config(page_title="GSTR-2B Pivot Tool",
                   page_icon="📊", layout="centered")

st.title("📊 GSTR-2B Pivot Generator")
st.markdown(
    "Upload your GSTR-2B Excel file and export a vendor-wise pivot directly to Google Sheets.")

st.divider()

# ── Section 1: File Upload ──────────────────────────────────────────────────
st.subheader("1️⃣  Upload GSTR-2B Excel File")
uploaded_file = st.file_uploader("Select your .xlsx file", type=["xlsx"])

# ── Section 2: Sheet Selection ─────────────────────────────────────────────
st.subheader("2️⃣  Identify the Sheet")
sheet_keyword = st.text_input(
    "Keyword to find the sheet (case-insensitive)",
    placeholder="e.g.  B2B",
    help="The app will pick the first sheet whose name contains this keyword."
)

# ── Section 3: Google Sheets Config ───────────────────────────────────────
st.subheader("3️⃣  Google Sheets Configuration")

col1, col2 = st.columns(2)
with col1:
    sheet_url = st.text_input(
        "Google Sheet URL or Spreadsheet ID",
        placeholder="https://docs.google.com/spreadsheets/d/..."
    )
with col2:
    tab_name = st.text_input(
        "New tab name",
        placeholder="e.g.  June 26"
    )

# Service account JSON loaded from project structure
SERVICE_ACCOUNT_PATH = "credentials.json"

st.divider()

# ── Button 1: Generate Pivot ───────────────────────────────────────────────
if st.button("🔍  Generate Pivot Preview", use_container_width=True, type="primary"):

    missing = []
    if not uploaded_file:
        missing.append("XLSX file")
    if not sheet_keyword.strip():
        missing.append("Sheet keyword")
    if missing:
        st.error(f"Please provide: {', '.join(missing)}")
        st.stop()

    # Find the sheet
    with st.spinner("Reading Excel file…"):
        try:
            xl = pd.ExcelFile(uploaded_file)
        except Exception as e:
            st.error(f"Could not open Excel file: {e}")
            st.stop()

        matched = [s for s in xl.sheet_names if sheet_keyword.strip().lower()
                   in s.lower()]
        if not matched:
            st.error(
                f"No sheet found containing **'{sheet_keyword}'**.\n\n"
                f"Available sheets: `{', '.join(xl.sheet_names)}`"
            )
            st.stop()

        target_sheet = matched[0]

    # Parse data
    with st.spinner("Parsing data…"):
        df_raw = pd.read_excel(
            uploaded_file, sheet_name=target_sheet, header=5)

        # Fixed column positions (merged cells make name detection unreliable)
        # Col A(0)=GSTIN | Col B(1)=Vendor | Col F(5)=Invoice Value | Col I(8)=Taxable Value
        df = df_raw.iloc[:, [0, 1, 5, 8]].copy()
        df.columns = ["GSTIN of Supplier", "Vendor Name",
                      "Invoice Value (₹)", "Taxable Value (₹)"]

        df = df[df["GSTIN of Supplier"].notna() & (
            df["GSTIN of Supplier"].astype(str).str.strip() != "")]
        df["Invoice Value (₹)"] = pd.to_numeric(
            df["Invoice Value (₹)"], errors="coerce").fillna(0)
        df["Taxable Value (₹)"] = pd.to_numeric(
            df["Taxable Value (₹)"], errors="coerce").fillna(0)

    # Build pivot
    pivot = (
        df.groupby(["GSTIN of Supplier", "Vendor Name"], as_index=False)
        .agg({"Invoice Value (₹)": "sum", "Taxable Value (₹)": "sum"})
        .sort_values("Vendor Name")
        .reset_index(drop=True)
    )
    total_row = pd.DataFrame([{
        "GSTIN of Supplier": "GRAND TOTAL",
        "Vendor Name":       "",
        "Invoice Value (₹)": pivot["Invoice Value (₹)"].sum(),
        "Taxable Value (₹)": pivot["Taxable Value (₹)"].sum(),
    }])
    pivot_with_total = pd.concat([pivot, total_row], ignore_index=True)

    # Save to session state
    st.session_state["pivot"] = pivot
    st.session_state["pivot_with_total"] = pivot_with_total
    st.session_state["sheet_name"] = target_sheet

# ── Show Preview (persists across reruns) ─────────────────────────────────
if "pivot_with_total" in st.session_state:
    st.success(f"✅  Sheet found: **{st.session_state['sheet_name']}**")
    st.subheader("📋 Pivot Preview")
    st.dataframe(st.session_state["pivot_with_total"],
                 use_container_width=True)
    st.caption(f"{len(st.session_state['pivot'])} vendors found.")

    st.divider()

    # ── Button 2: Push to Google Sheets ───────────────────────────────────
    if st.button("🚀  Push to Google Sheets", use_container_width=True, type="primary"):

        missing = []
        if not sheet_url.strip():
            missing.append("Google Sheet URL / ID")
        if not tab_name.strip():
            missing.append("Tab name")
        if missing:
            st.error(f"Please provide: {', '.join(missing)}")
            st.stop()

        pivot_with_total = st.session_state["pivot_with_total"]

        with st.spinner("Connecting to Google Sheets…"):
            try:
                with open(SERVICE_ACCOUNT_PATH, "r") as f:
                    sa_info = json.load(f)
                scopes = [
                    "https://spreadsheets.google.com/feeds",
                    "https://www.googleapis.com/auth/drive",
                ]
                creds = Credentials.from_service_account_info(
                    sa_info, scopes=scopes)
                gc = gspread.authorize(creds)
            except Exception as e:
                st.error(f"Google authentication failed: {e}")
                st.stop()

            raw_id = sheet_url.strip()
            spreadsheet_id = raw_id.split(
                "spreadsheets/d/")[1].split("/")[0] if "spreadsheets/d/" in raw_id else raw_id

            try:
                spreadsheet = gc.open_by_key(spreadsheet_id)
            except Exception as e:
                st.error(
                    f"Could not open the spreadsheet: {e}\n\nMake sure the service account email has **Editor** access to the sheet.")
                st.stop()

            # Auto-increment tab name if already exists
            existing_tabs = [ws.title for ws in spreadsheet.worksheets()]
            final_tab_name = tab_name.strip()
            counter = 1
            while final_tab_name in existing_tabs:
                final_tab_name = f"{tab_name.strip()}({counter})"
                counter += 1

            try:
                worksheet = spreadsheet.add_worksheet(
                    title=final_tab_name,
                    rows=str(len(pivot_with_total) + 5),
                    cols="10"
                )

                headers = pivot_with_total.columns.tolist()
                formatted_rows = []
                for row in pivot_with_total.values.tolist():
                    formatted_rows.append([
                        row[0],
                        row[1],
                        round(float(row[2]), 2) if isinstance(
                            row[2], (int, float)) else row[2],
                        round(float(row[3]), 2) if isinstance(
                            row[3], (int, float)) else row[3],
                    ])

                worksheet.update("A1", [headers] + formatted_rows)

                header_fmt = {"textFormat": {"bold": True}, "backgroundColor": {
                    "red": 0.28, "green": 0.57, "blue": 0.82}}
                total_fmt = {"textFormat": {"bold": True}, "backgroundColor": {
                    "red": 0.9,  "green": 0.9,  "blue": 0.9}}
                worksheet.format("A1:D1", header_fmt)
                worksheet.format(
                    f"A{len(pivot_with_total) + 1}:D{len(pivot_with_total) + 1}", total_fmt)

            except Exception as e:
                st.error(f"Failed to write to Google Sheets: {e}")
                st.stop()

        st.success(f"✅  Data exported to tab: **{final_tab_name}**")
        st.markdown(
            f"[🔗 Open Google Sheet](https://docs.google.com/spreadsheets/d/{spreadsheet_id})")
