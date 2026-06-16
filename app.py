import streamlit as st
import pandas as pd
from io import BytesIO

# =========================================
# PAGE CONFIG
# =========================================

st.set_page_config(
    page_title="Excel Maker",
    page_icon="📘",
    layout="wide"
)

# =========================================
# CUSTOM CSS
# =========================================

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Poppins:wght@300;400;500;600;700&display=swap');

html, body, [class*="css"] {
    font-family: 'Poppins', sans-serif;
}

.stApp {
    background: linear-gradient(to bottom right, #F3FAFF, #FFFFFF);
}

/* Sidebar */
section[data-testid="stSidebar"] {
    background: linear-gradient(to bottom, #7FD3FF, #BFEAFF);
}

section[data-testid="stSidebar"] * {
    color: #0F4C81 !important;
}

/* Title */
.main-title {
    font-size: 42px;
    font-weight: 700;
    color: #0B5FA5;
    margin-bottom: 6px;
    letter-spacing: -0.5px;
}

.sub-text {
    font-size: 16px;
    color: #5B7A99;
    margin-bottom: 18px;
}

/* Remove any blank/white block space */
[data-testid="stVerticalBlockBorderWrapper"] {
    background: transparent !important;
    border: none !important;
    box-shadow: none !important;
    padding: 0 !important;
    margin: 0 !important;
}

/* Form area */
[data-testid="stForm"] {
    background: rgba(255, 255, 255, 0.92);
    padding: 28px;
    border-radius: 22px;
    box-shadow: 0 10px 30px rgba(15, 76, 129, 0.08);
    border: 1px solid rgba(127, 211, 255, 0.35);
    margin-bottom: 20px;
}

/* Inputs */
.stTextInput input,
.stNumberInput input {
    border-radius: 12px !important;
    border: 1px solid #CDEBFA !important;
    padding: 10px 12px !important;
    background-color: #FFFFFF !important;
}

label {
    font-weight: 500 !important;
    color: #0F4C81 !important;
}

/* Buttons */
.stButton > button {
    background: linear-gradient(to right, #7FD3FF, #0B5FA5);
    color: white;
    border: none;
    border-radius: 12px;
    height: 48px;
    font-size: 16px;
    font-weight: 600;
    width: 100%;
    transition: 0.25s ease-in-out;
}

.stButton > button:hover {
    transform: translateY(-1px);
    box-shadow: 0 8px 18px rgba(11, 95, 165, 0.18);
}

.stDownloadButton > button {
    background: linear-gradient(to right, #7FD3FF, #0B5FA5);
    color: white;
    border: none;
    border-radius: 12px;
    height: 48px;
    font-size: 16px;
    font-weight: 600;
    width: 100%;
}

/* DataFrame */
[data-testid="stDataFrame"] {
    border-radius: 16px;
    overflow: hidden;
    border: 1px solid #D7EEF9;
}

/* Alerts */
.stAlert {
    border-radius: 12px;
}

.hr-line {
    border: none;
    height: 1px;
    background: linear-gradient(to right, rgba(127, 211, 255, 0), rgba(127, 211, 255, 0.9), rgba(127, 211, 255, 0));
    margin: 12px 0 22px 0;
}
</style>
""", unsafe_allow_html=True)

# =========================================
# SIDEBAR
# =========================================

with st.sidebar:
    st.markdown("## 📘 Excel Maker")
    st.markdown("A simple tool to build and download employee Excel files.")
    st.markdown("---")
    st.caption("Clean. Fast. Professional.")

# =========================================
# TITLE SECTION
# =========================================

st.markdown("""
<div class="main-title">📘 Excel Maker</div>
<div class="sub-text">Generate employee payment sheets in a professional Excel format.</div>
""", unsafe_allow_html=True)

st.markdown('<div class="hr-line"></div>', unsafe_allow_html=True)

# =========================================
# SESSION STATE
# =========================================

if "records" not in st.session_state:
    st.session_state.records = []

# =========================================
# FORM
# =========================================

with st.form("employee_form"):

    col1, col2 = st.columns(2)

    with col1:
        emp_code = st.text_input("Emp Code")
        emp_name = st.text_input("Emp Name")
        soundbox_recovery = st.number_input(
            "Soundbox recovery to be removed",
            min_value=0.0,
            format="%.2f"
        )

    with col2:
        revised_payment = st.number_input(
            "Revised Payment",
            min_value=0.0,
            format="%.2f"
        )

        previous_fnf = st.number_input(
            "Previous FNF Processed",
            min_value=0.0,
            format="%.2f"
        )

        total_payable = st.number_input(
            "Total Payable Amount",
            min_value=0.0,
            format="%.2f"
        )

    submitted = st.form_submit_button("➕ Add Employee Record")

# =========================================
# SAVE RECORD
# =========================================

if submitted:
    if not emp_code or not emp_name:
        st.error("Please enter both Emp Code and Emp Name.")
    else:
        record = {
            "Emp Code": emp_code,
            "Emp Name": emp_name,
            "Soundbox recovery to be removed": soundbox_recovery,
            "Revised Payment": revised_payment,
            "Previous FNF Processed": previous_fnf,
            "Total Payable Amount": total_payable
        }
        st.session_state.records.append(record)
        st.success(f"Record added successfully for {emp_name}")

# =========================================
# DISPLAY RECORDS + DOWNLOAD
# =========================================

if st.session_state.records:
    st.markdown("### Current Employee Records")
    df = pd.DataFrame(st.session_state.records)
    st.dataframe(df, use_container_width=True, height=360)

    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Employee Data")
    output.seek(0)

    st.markdown("<br>", unsafe_allow_html=True)

    st.download_button(
        label="⬇ Download Excel File",
        data=output,
        file_name="employee_records.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )