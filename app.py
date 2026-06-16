import re
import zipfile
from io import BytesIO

import pandas as pd
import streamlit as st

# =========================================================
# PAGE CONFIG
# =========================================================

st.set_page_config(
    page_title="Excel Maker",
    page_icon="📘",
    layout="wide"
)

# =========================================================
# CUSTOM UI
# =========================================================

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

/* Main Title */

.main-title {
    font-size: 42px;
    font-weight: 700;
    color: #0B5FA5;
    margin-bottom: 6px;
}

.sub-text {
    font-size: 16px;
    color: #5B7A99;
    margin-bottom: 16px;
}

/* Upload Card */

.upload-card {
    background: rgba(255, 255, 255, 0.95);
    padding: 28px;
    border-radius: 22px;
    box-shadow: 0px 10px 30px rgba(15, 76, 129, 0.08);
    border: 1px solid rgba(127, 211, 255, 0.35);
    max-width: 780px;
    margin: auto;
    margin-bottom: 24px;
}

/* Buttons */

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

/* Dataframe */

[data-testid="stDataFrame"] {
    border-radius: 16px;
    overflow: hidden;
    border: 1px solid #D7EEF9;
}

/* Divider */

.hr-line {
    border: none;
    height: 1px;
    background: linear-gradient(
        to right,
        rgba(127,211,255,0),
        rgba(127,211,255,0.9),
        rgba(127,211,255,0)
    );
    margin: 14px 0 24px 0;
}

/* Small Text */

.center-note {
    text-align: center;
    color: #5B7A99;
    font-size: 14px;
    margin-top: 10px;
}

</style>
""", unsafe_allow_html=True)

# =========================================================
# SIDEBAR
# =========================================================

with st.sidebar:

    st.markdown("## 📘 Excel Maker")

    st.markdown("""
    Employee-wise Excel splitter
    """)

    st.markdown("---")

    st.caption("Upload your master Excel file")

# =========================================================
# HEADER
# =========================================================

st.markdown("""
<div class="main-title">
📘 Excel Maker
</div>

<div class="sub-text">
Extract employee records and generate separate Excel files for each employee.
</div>
""", unsafe_allow_html=True)

st.markdown('<div class="hr-line"></div>', unsafe_allow_html=True)

# =========================================================
# TARGET COLUMNS
# =========================================================

TARGET_COLUMNS = [
    "Emp Code",
    "Emp Name",
    "OLD F&F",
    "Revised net_Salary",
    "Net Payable",
    "Remarks"
]

# =========================================================
# HELPER FUNCTIONS
# =========================================================

def normalize(value):

    if value is None:
        return ""

    if isinstance(value, float) and pd.isna(value):
        return ""

    text = str(value).replace("\n", " ").strip()

    if text.lower() in ["nan", "none"]:
        return ""

    return re.sub(r"\s+", " ", text)


def find_header_row(df):

    for idx in range(len(df)):

        row = [normalize(x).lower() for x in df.iloc[idx].tolist()]

        if (
            "emp code" in row and
            "emp name" in row
        ):
            return idx

    return None


def clean_dataframe(df):

    header_row = find_header_row(df)

    if header_row is None:
        return None

    # Set header
    df.columns = df.iloc[header_row]

    # Remove rows above header
    df = df[(header_row + 1):]

    # Reset index
    df = df.reset_index(drop=True)

    cleaned_columns = {}

    for col in df.columns:

        col_text = normalize(col).lower()

        if "emp code" in col_text:
            cleaned_columns[col] = "Emp Code"

        elif "emp name" in col_text:
            cleaned_columns[col] = "Emp Name"

        elif "old f&f" in col_text or "old fnf" in col_text:
            cleaned_columns[col] = "OLD F&F"

        elif "revised net_salary" in col_text:
            cleaned_columns[col] = "Revised net_Salary"

        elif "net payable" in col_text:
            cleaned_columns[col] = "Net Payable"

        elif "remarks" in col_text:
            cleaned_columns[col] = "Remarks"

    # Rename columns
    df = df.rename(columns=cleaned_columns)

    # Keep required columns
    available_columns = [
        col for col in TARGET_COLUMNS
        if col in df.columns
    ]

    df = df[available_columns]

    # Remove empty rows
    df = df.dropna(
        subset=["Emp Code", "Emp Name"],
        how="any"
    )

    # Reset index
    df = df.reset_index(drop=True)

    return df


def load_excel(uploaded_file):

    extension = uploaded_file.name.lower().split(".")[-1]

    engine = "pyxlsb" if extension == "xlsb" else "openpyxl"

    return pd.read_excel(
        uploaded_file,
        sheet_name=None,
        header=None,
        engine=engine
    )

# =========================================================
# UPLOAD SECTION
# =========================================================

st.markdown("""
<div class="upload-card">

<h4 style="margin-top:0; color:#0B5FA5;">
Upload Excel File
</h4>

<p style="color:#5B7A99;">
Supported formats: .xlsx, .xlsm, .xlsb
</p>

</div>
""", unsafe_allow_html=True)

uploaded_file = st.file_uploader(
    "Choose Excel File",
    type=["xlsx", "xlsm", "xlsb"],
    label_visibility="collapsed"
)

st.markdown("""
<div class="center-note">
The uploaded workbook will be split into employee-wise Excel files.
</div>
""", unsafe_allow_html=True)

# =========================================================
# PROCESS FILE
# =========================================================

if uploaded_file is not None:

    try:

        sheets = load_excel(uploaded_file)

    except Exception as e:

        st.error(f"Error reading file: {e}")

        st.stop()

    final_dataframes = []

    with st.spinner("Extracting employee records..."):

        for sheet_name, df in sheets.items():

            cleaned_df = clean_dataframe(df)

            if cleaned_df is not None:
                final_dataframes.append(cleaned_df)

    if not final_dataframes:

        st.warning("No matching employee data found.")

        st.stop()

    # Combine all sheets
    result_df = pd.concat(
        final_dataframes,
        ignore_index=True
    )

    # Remove duplicates
    result_df = result_df.drop_duplicates()

    # Reset index
    result_df = result_df.reset_index(drop=True)

    st.success(
        f"Successfully extracted {len(result_df)} employee records."
    )

    # =====================================================
    # PREVIEW TABLE
    # =====================================================

    st.markdown("### Preview")

    st.dataframe(
        result_df,
        use_container_width=True,
        height=420
    )

    # =====================================================
    # CREATE ZIP FILE
    # =====================================================

    zip_buffer = BytesIO()

    with zipfile.ZipFile(
        zip_buffer,
        "w",
        zipfile.ZIP_DEFLATED
    ) as zip_file:

        for _, row in result_df.iterrows():

            emp_code = normalize(row["Emp Code"])

            # Create dataframe for individual employee
            employee_df = pd.DataFrame([{
                "Emp Code": row.get("Emp Code", ""),
                "Emp Name": row.get("Emp Name", ""),
                "OLD F&F": row.get("OLD F&F", ""),
                "Revised net_Salary": row.get("Revised net_Salary", ""),
                "Net Payable": row.get("Net Payable", ""),
                "Remarks": row.get("Remarks", "")
            }])

            # Create excel in memory
            excel_buffer = BytesIO()

            with pd.ExcelWriter(
                excel_buffer,
                engine="openpyxl"
            ) as writer:

                employee_df.to_excel(
                    writer,
                    index=False,
                    sheet_name="Employee Data"
                )

            excel_buffer.seek(0)

            # Add directly to zip
            zip_file.writestr(
                f"{emp_code}.xlsx",
                excel_buffer.getvalue()
            )

    zip_buffer.seek(0)

    # =====================================================
    # DOWNLOAD ZIP
    # =====================================================

    st.download_button(
        label="⬇ Download Employee ZIP File",
        data=zip_buffer,
        file_name="employee_wise_excel_files.zip",
        mime="application/zip"
    )