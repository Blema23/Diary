import streamlit as st
import pandas as pd
import openpyxl
from datetime import date

EXCEL_FILE = "MEPA_Standardized_Register_Template.xlsx"

st.set_page_config(page_title="MEPA Register Intake", layout="centered")
st.title("MEPA Environmental & Social Assessment Register")
st.caption("Quick Intake Form — syncs directly with MEPA_Standardized_Register_Template.xlsx")


# ---------- Helper Functions ----------
@st.cache_data(ttl=10)
def load_lists_and_directories():
    lists_df = pd.read_excel(EXCEL_FILE, sheet_name="Lists")
    dir_df = pd.read_excel(EXCEL_FILE, sheet_name="Directories", skiprows=1)

    doc_types = lists_df["Document_Type"].dropna().tolist()
    sectors = lists_df["Sector"].dropna().tolist()
    districts = lists_df["District"].dropna().tolist()
    officers = lists_df["Officer"].dropna().tolist()
    statuses = lists_df["Review_Status"].dropna().tolist()

    # Proponent lookup (Cols A:D -> Name, Address, Email, Phone)
    prop_lookup = {}
    for _, row in dir_df.iloc[:, 0:4].dropna(subset=[dir_df.columns[0]]).iterrows():
        name = str(row.iloc[0]).strip()
        prop_lookup[name] = {
            "email": "" if pd.isna(row.iloc[2]) else str(row.iloc[2]).strip(),
            "phone": "" if pd.isna(row.iloc[3]) else str(row.iloc[3]).strip(),
        }

    # Consultant lookup (Cols F:I -> Name, Address, Email, Phone)
    cons_lookup = {}
    for _, row in dir_df.iloc[:, 5:9].dropna(subset=[dir_df.columns[5]]).iterrows():
        name = str(row.iloc[0]).strip()
        cons_lookup[name] = {
            "email": "" if pd.isna(row.iloc[2]) else str(row.iloc[2]).strip(),
            "phone": "" if pd.isna(row.iloc[3]) else str(row.iloc[3]).strip(),
        }

    return doc_types, sectors, districts, officers, statuses, prop_lookup, cons_lookup


def append_to_register(record: dict):
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb["Register"]

    # Find first empty row in Column B (Project Name) starting at row 6
    target_row = 6
    while ws.cell(row=target_row, column=2).value not in (None, ""):
        target_row += 1

    ws.cell(row=target_row, column=2, value=record["project_name"])
    ws.cell(row=target_row, column=3, value=record["doc_type"])
    ws.cell(row=target_row, column=4, value=record["proponent_name"])
    ws.cell(row=target_row, column=7, value=record["consultant_name"])
    ws.cell(row=target_row, column=10, value=record["sector"])
    ws.cell(row=target_row, column=11, value=record["district"])
    ws.cell(row=target_row, column=12, value=record["extra_districts"])
    ws.cell(row=target_row, column=13, value=record["date_received"])
    ws.cell(row=target_row, column=14, value=record["officer"])
    ws.cell(row=target_row, column=17, value=record["status"])
    ws.cell(row=target_row, column=21, value=record["remarks"])

    wb.save(EXCEL_FILE)
    return target_row


# ---------- Load Data ----------
doc_types, sectors, districts, officers, statuses, prop_lookup, cons_lookup = load_lists_and_directories()

tab_intake, tab_view = st.tabs(["New Submission (Stage 1)", "Recent Entries"])

# ---------- TAB 1: INTAKE FORM ----------
with tab_intake:
    st.subheader("Project & Proponent Details")

    # Proponent selector outside st.form so contact info updates immediately on selection
    prop_options = ["-- Select Existing --", "-- Add New Proponent --"] + sorted(prop_lookup.keys())
    selected_prop = st.selectbox("Proponent Name *", prop_options)

    if selected_prop == "-- Add New Proponent --":
        proponent_name = st.text_input("Enter New Proponent Name *")
        st.caption("Contact details can be added later to the Directories tab.")
    elif selected_prop != "-- Select Existing --":
        proponent_name = selected_prop
        info = prop_lookup[selected_prop]
        st.info(f"Auto-filled Email: **{info['email'] or 'Not on file'}** | Phone: **{info['phone'] or 'Not on file'}**")
    else:
        proponent_name = ""

    # Consultant selector (optional)
    cons_options = ["-- None / Not Applicable --", "-- Add New Consultant --"] + sorted(cons_lookup.keys())
    selected_cons = st.selectbox("Consultant Name (Optional)", cons_options)

    if selected_cons == "-- Add New Consultant --":
        consultant_name = st.text_input("Enter New Consultant Name")
    elif selected_cons != "-- None / Not Applicable --":
        consultant_name = selected_cons
        c_info = cons_lookup[selected_cons]
        st.info(f"Auto-filled Email: **{c_info['email'] or 'Not on file'}** | Phone: **{c_info['phone'] or 'Not on file'}**")
    else:
        consultant_name = ""

    with st.form("intake_form", clear_on_submit=True):
        project_name = st.text_input("Project Name *", placeholder="e.g., ESIA for solar plant in Salima")

        col1, col2 = st.columns(2)
        with col1:
            doc_type = st.selectbox("Document Type *", doc_types)
            sector = st.selectbox("Sector *", sectors)
            date_received = st.date_input("Date Received *", value=date.today())
        with col2:
            district = st.selectbox("Primary District *", districts)
            officer = st.selectbox("Responsible Officer *", officers)
            status = st.selectbox("Initial Status", statuses, index=0)

        extra_districts = st.text_input("Extra Districts / Coverage Note (Optional)", placeholder="e.g., Dedza & Ntcheu")
        remarks = st.text_area("Remarks / Notes (Optional)", height=70)

        submitted = st.form_submit_button("Save Submission", type="primary", use_container_width=True)

        if submitted:
            if not project_name.strip() or not proponent_name.strip():
                st.error("Please fill in both **Project Name** and **Proponent Name** before saving.")
            else:
                row_num = append_to_register({
                    "project_name": project_name.strip(),
                    "doc_type": doc_type,
                    "proponent_name": proponent_name.strip(),
                    "consultant_name": consultant_name.strip(),
                    "sector": sector,
                    "district": district,
                    "extra_districts": extra_districts.strip(),
                    "date_received": date_received.strftime("%Y-%m-%d"),
                    "officer": officer,
                    "status": status,
                    "remarks": remarks.strip(),
                })
                st.cache_data.clear()
                st.success(f"Saved successfully to row {row_num} in the Register!")

# ---------- TAB 2: VIEW RECENT ENTRIES ----------
with tab_view:
    reg_df = pd.read_excel(EXCEL_FILE, sheet_name="Register", skiprows=4)
    reg_df = reg_df[reg_df["Project Name *"].notna()].copy()

    filter_officer = st.multiselect("Filter by Officer", officers)
    if filter_officer:
        reg_df = reg_df[reg_df["Responsible Officer *"].isin(filter_officer)]

    cols_to_show = [
        "No.", "Project Name *", "Document Type *", "Proponent Name *",
        "Sector *", "Primary District *", "Date Received *", "Responsible Officer *", "Review Status *"
    ]
    st.dataframe(reg_df[cols_to_show], use_container_width=True, hide_index=True)