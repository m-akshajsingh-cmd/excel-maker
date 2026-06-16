import re
import zipfile
from io import BytesIO

import pandas as pd
import streamlit as st

# =========================================================
# PAGE CONFIG
# =========================================================

st.set_page_config(
    page_title="Excel Maker / Cropper",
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

/* Title */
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

/* Inputs */
.stFileUploader {
    border-radius: 12px !important;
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
    st.markdown("Clean extraction for finance-style Excel sheets.")
    st.markdown("---")
    st.caption("Upload your file in the main area.")

# =========================================================
# HEADER
# =========================================================

st.markdown("""
<div class="main-title">
📘 Excel Maker
</div>

<div class="sub-text">
Generate clean employee-wise Excel files from structured or styled finance sheets.
</div>
""", unsafe_allow_html=True)

st.markdown('<div class="hr-line"></div>', unsafe_allow_html=True)

# =========================================================
# HELPERS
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


def is_blank_row(row):

    return all(normalize(cell) == "" for cell in row)


def is_number_like(value):

    text = normalize(value).replace(",", "")

    if not text:
        return False

    if text.startswith("(") and text.endswith(")"):
        text = "-" + text[1:-1]

    try:
        float(text)
        return True

    except:
        return False


def to_number_or_text(value):

    text = normalize(value).replace(",", "")

    if not text:
        return ""

    if text.startswith("(") and text.endswith(")"):
        text = "-" + text[1:-1]

    try:
        number = float(text)

        if number.is_integer():
            return int(number)

        return number

    except:
        return normalize(value)


def detect_header_positions(row):

    positions = {}

    for idx, cell in enumerate(row):

        text = normalize(cell).lower()

        if not text:
            continue

        if "emp code" in text:
            positions["Emp Code"] = idx

        elif "emp name" in text:
            positions["Emp Name"] = idx

        elif "revised payment" in text:
            positions["Revised Payment"] = idx

        elif "previous fnf" in text:
            positions["Previous FNF Processed"] = idx

        elif "total payable" in text:
            positions["Total Payable Amount"] = idx

        elif any(keyword in text for keyword in [
            "soundbox",
            "recovery",
            "simcard",
            "attendance",
            "lopr"
        ]):
            positions["Soundbox recovery to be removed"] = idx

    essential_columns = [
        "Emp Code",
        "Emp Name",
        "Revised Payment",
        "Previous FNF Processed",
        "Total Payable Amount"
    ]

    found = sum(col in positions for col in essential_columns)

    if found >= 4:
        return positions

    return None


def build_record(row, positions, sheet_name):

    try:

        emp_code = normalize(row[positions["Emp Code"]])
        emp_name = normalize(row[positions["Emp Name"]])

        if not emp_code or not emp_name:
            return None

        return {
            "Emp Code": emp_code,
            "Emp Name": emp_name,
            "Soundbox recovery to be removed":
                to_number_or_text(
                    row[positions["Soundbox recovery to be removed"]]
                ) if "Soundbox recovery to be removed" in positions else "",

            "Revised Payment":
                to_number_or_text(
                    row[positions["Revised Payment"]]
                ) if "Revised Payment" in positions else "",

            "Previous FNF Processed":
                to_number_or_text(
                    row[positions["Previous FNF Processed"]]
                ) if "Previous FNF Processed" in positions else "",

            "Total Payable Amount":
                to_number_or_text(
                    row[positions["Total Payable Amount"]]
                ) if "Total Payable Amount" in positions else "",

            "Source Sheet": sheet_name
        }

    except:
        return None


def extract_sheet(df, sheet_name):

    rows = df.fillna("").values.tolist()

    records = []

    i = 0

    while i < len(rows):

        row = rows[i]

        positions = detect_header_positions(row)

        if positions:

            j = i + 1

            while j < len(rows):

                next_row = rows[j]

                if is_blank_row(next_row):
                    break

                if detect_header_positions(next_row):
                    break

                record = build_record(next_row, positions, sheet_name)

                if record:
                    records.append(record)

                j += 1

            i = j

        else:
            i += 1

    return records


def fallback_extract(df, sheet_name):

    rows = df.fillna("").values.tolist()

    records = []

    for row in rows:

        if len(row) < 6:
            continue

        cleaned = [normalize(x) for x in row]

        row_text = " | ".join(cleaned).lower()

        if any(keyword in row_text for keyword in [
            "emp code",
            "emp name",
            "revised payment",
            "previous fnf",
            "total payable"
        ]):
            continue

        emp_code = cleaned[0]
        emp_name = cleaned[1]

        if not emp_code or not emp_name:
            continue

        numeric_count = sum(
            is_number_like(x)
            for x in row[2:6]
        )

        if numeric_count < 2:
            continue

        records.append({
            "Emp Code": emp_code,
            "Emp Name": emp_name,
            "Soundbox recovery to be removed":
                to_number_or_text(row[2]),

            "Revised Payment":
                to_number_or_text(row[3]),

            "Previous FNF Processed":
                to_number_or_text(row[4]),

            "Total Payable Amount":
                to_number_or_text(row[5]),

            "Source Sheet": sheet_name
        })

    return records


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
The uploaded workbook will be scanned and converted into employee-wise Excel files.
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

    all_records = []

    with st.spinner("Extracting employee records..."):

        for sheet_name, df in sheets.items():

            extracted = extract_sheet(df, sheet_name)

            if not extracted:
                extracted = fallback_extract(df, sheet_name)

            all_records.extend(extracted)

    if not all_records:
        st.warning("No employee records found.")
        st.stop()

    result_df = pd.DataFrame(all_records)

    result_df = result_df.drop_duplicates().reset_index(drop=True)

    st.success(
        f"Successfully extracted {len(result_df)} employee records."
    )

    st.markdown("### Preview")

    st.dataframe(
        result_df,
        use_container_width=True,
        height=400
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

            emp_code = str(row["Emp Code"]).strip()

            employee_df = pd.DataFrame([{
                "Emp Code": row["Emp Code"],
                "Emp Name": row["Emp Name"],
                "Soundbox recovery to be removed":
                    row["Soundbox recovery to be removed"],
                "Revised Payment":
                    row["Revised Payment"],
                "Previous FNF Processed":
                    row["Previous FNF Processed"],
                "Total Payable Amount":
                    row["Total Payable Amount"]
            }])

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
        file_name="employee_excel_files.zip",
        mime="application/zip"
    )