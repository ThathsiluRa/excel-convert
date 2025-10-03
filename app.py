import streamlit as st
import pandas as pd
import zipfile
import io
import os

def split_excel_by_employee(df, key_col):
    files = {}
    for key, group in df.groupby(key_col):
        output = io.BytesIO()
        group.to_excel(output, index=False)
        files[f"{key}.xlsx"] = output.getvalue()
    return files

st.title("Attendance Excel Splitter")
st.write("Upload your attendance Excel file. The app will split it by EmployeeID or Name and let you download a zip of the results.")

uploaded_file = st.file_uploader("Choose an Excel file", type=["xlsx"])

if uploaded_file:
    df = pd.read_excel(uploaded_file)
    st.write("Preview of uploaded file:")
    st.dataframe(df.head())
    
    key_col = st.selectbox("Select column to split by", [col for col in df.columns if df[col].nunique() < len(df)])
    
    if st.button("Split and Download Zip"):
        files = split_excel_by_employee(df, key_col)
        zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_buffer, "w") as zipf:
            for filename, data in files.items():
                zipf.writestr(filename, data)
        zip_buffer.seek(0)
        st.download_button(
            label="Download ZIP",
            data=zip_buffer,
            file_name="split_attendance.zip",
            mime="application/zip"
        )
