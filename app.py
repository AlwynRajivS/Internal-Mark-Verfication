import streamlit as st
import pandas as pd
import io

st.set_page_config(page_title="Internal Marks Verification", layout="wide")

st.title("📘 Internal Marks Verification System")
st.write("Upload Master (Dean Office) Excel and Rovan Excel to compare internal marks.")

# -----------------------------------------------------
# TEMPLATE GENERATION
# -----------------------------------------------------
def get_master_template():
    df = pd.DataFrame({
        "RegNo": ["2123001", "2123002"],
        "MA3351": [18, 15],
        "PH3251": [20, 18],
        "CS3391": [19, 20],
    })
    return df

def get_rovan_template():
    df = pd.DataFrame({
        "RegNo": ["2123001", "2123002"],
        "CS3391": [18, 20],
        "MA3351": [18, 15],
        "PH3251": [20, 18],
    })
    return df

# Convert to excel binary
def excel_download(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Sheet1")
    return output.getvalue()

# -----------------------------------------------------
# UPLOAD + TEMPLATE SECTION
# -----------------------------------------------------

colA, colB = st.columns(2)

with colA:
    st.markdown("### 📥 Upload Master File (Dean Office)")
    master_file = st.file_uploader("Choose Master Excel", type=["xlsx"], key="master")

    st.markdown("##### 📄 Download Master Template")
    st.download_button(
        label="⬇️ Download Master Template",
        data=excel_download(get_master_template()),
        file_name="Master_Template.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

with colB:
    st.markdown("### 📥 Upload Rovan File")
    rovan_file = st.file_uploader("Choose Rovan Excel", type=["xlsx"], key="rovan")

    st.markdown("##### 📄 Download Rovan Template")
    st.download_button(
        label="⬇️ Download Rovan Template",
        data=excel_download(get_rovan_template()),
        file_name="Rovan_Template.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

# -----------------------------------------------------
# PROCESSING
# -----------------------------------------------------
if master_file and rovan_file:
    master_df = pd.read_excel(master_file)
    rovan_df = pd.read_excel(rovan_file)

    st.subheader("📄 Uploaded Data Preview")
    t1, t2 = st.columns(2)
    t1.write("### Master File (Dean Office)")
    t1.dataframe(master_df)
    t2.write("### Rovan File")
    t2.dataframe(rovan_df)

    master_df = master_df.rename(columns={master_df.columns[0]: "RegNo"})
    rovan_df = rovan_df.rename(columns={rovan_df.columns[0]: "RegNo"})

    master_df["RegNo"] = master_df["RegNo"].astype(str).str.strip()
    rovan_df["RegNo"] = rovan_df["RegNo"].astype(str).str.strip()

    # Merge datasets
    merged = pd.merge(master_df, rovan_df, on="RegNo", how="outer", suffixes=("_Master", "_Rovan"))

    master_courses = [c for c in master_df.columns if c != "RegNo"]
    rovan_courses = [c for c in rovan_df.columns if c != "RegNo"]

    missing_in_rovan = list(set(master_courses) - set(rovan_courses))
    missing_in_master = list(set(rovan_courses) - set(master_courses))

    st.subheader("📌 Missing Course Codes")
    col1, col2 = st.columns(2)
    col1.write("#### Present in Master but Missing in Rovan")
    col1.write(missing_in_rovan)

    col2.write("#### Present in Rovan but Missing in Master")
    col2.write(missing_in_master)

    mismatches = []

    for course in master_courses:
        if course in rovan_courses:
            master_col = course + "_Master"
            rovan_col = course + "_Rovan"

            for i, row in merged.iterrows():
                m = row[master_col]
                r = row[rovan_col]

                if pd.isna(m) and pd.isna(r):
                    continue
                if pd.isna(m) and not pd.isna(r):
                    mismatches.append([row["RegNo"], course, m, r, "Missing in Master"])
                elif not pd.isna(m) and pd.isna(r):
                    mismatches.append([row["RegNo"], course, m, r, "Missing in Rovan"])
                elif m != r:
                    mismatches.append([row["RegNo"], course, m, r, "Mismatch"])

    mismatches_df = pd.DataFrame(mismatches, 
                                 columns=["RegNo", "Course", "Master Mark", "Rovan Mark", "Status"])

    st.subheader("❗ Mismatch / Missing Report")
    st.dataframe(mismatches_df)

    csv = mismatches_df.to_csv(index=False).encode('utf-8')
    st.download_button(
        label="📥 Download Mismatch Report (CSV)",
        data=csv,
        file_name="Mismatch_Report.csv",
        mime="text/csv",
    )

    st.success("Comparison Completed Successfully!")

