import streamlit as st
from advanced import merge_clean
st.set_page_config(page_title="Excel Automation",layout="wide")
st.title("Excel Automation Dashboard")
st.caption("Combine first worksheets with matching headers. Values only; formatting and formulas are not retained.")
files=st.file_uploader("Upload XLSX workbooks",type=["xlsx"],accept_multiple_files=True)
if files:
    try:
        result,kept,removed=merge_clean([f.getvalue() for f in files])
        a,b=st.columns(2)
        a.metric("Unique rows",kept)
        b.metric("Removed rows",removed)
        st.download_button("Download cleaned workbook",result,"combined.xlsx","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    except Exception as e: st.error(str(e))
