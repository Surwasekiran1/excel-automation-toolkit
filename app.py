from io import BytesIO

import streamlit as st
from openpyxl import Workbook

from advanced import merge_clean

st.set_page_config(page_title="Excel Automation Dashboard", page_icon="📊", layout="wide")

# Custom HTML is static; file names, metrics and errors use native widgets.
st.markdown(
    """
    <style>
    .excel-hero {
        background: linear-gradient(120deg, #101b2d 15%, #14342e 100%);
        color: #f8fafc; border-radius: 1.4rem;
        border: 1px solid #244c42; padding: clamp(1.5rem, 4vw, 3.2rem);
        margin-bottom: .75rem; position: relative; isolation: isolate; overflow: hidden;
    }
    .excel-hero::after {
        content: ""; position: absolute; inset: 0 0 0 50%; z-index: -1;
        background: repeating-linear-gradient(0deg, transparent 0 30px, #86efac1f 31px 32px),
                    repeating-linear-gradient(90deg, transparent 0 46px, #86efac1f 47px 48px);
        mask-image: linear-gradient(90deg, transparent, #000);
    }
    .excel-eyebrow {
        color: #bbf7d0; letter-spacing: .14em; font-size: .78rem;
        font-weight: 700; text-transform: uppercase;
    }
    .excel-hero h1 {
        color: #f8fafc; letter-spacing: -.045em; font-size: clamp(2rem, 5vw, 3.8rem);
        line-height: 1.08; margin: .45rem 0 .8rem; padding: 0;
    }
    .excel-hero p { color: #e0ebe7; max-width: 52ch; font-size: 1.05rem; margin: 0; }
    </style>
    <section class="excel-hero" aria-labelledby="excel-title">
      <div class="excel-eyebrow">Automation lab / Excel toolkit</div>
      <h1 id="excel-title">Workbook Merge Studio</h1>
      <p>Turn matching spreadsheets into one cleaned workbook. Review the row
      counts before you export.</p>
    </section>
    """,
    unsafe_allow_html=True,
)

def sample_workbook(rows):
    book = Workbook()
    sheet = book.active
    sheet.append(["Project", "Hours"])
    for row in rows:
        sheet.append(row)
    with BytesIO() as buffer:
        book.save(buffer)
        return buffer.getvalue()

XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
upload_column, guide_column = st.columns([3, 2], gap="large")
with upload_column:
    with st.container(border=True):
        st.subheader("01 / Add workbooks")
        st.caption("Use .xlsx files with the same header row in each active worksheet.")
        files = st.file_uploader(
            "Upload XLSX workbooks",
            type=["xlsx"],
            accept_multiple_files=True,
            help="Only the active sheet in each workbook is imported.",
        )
        if files:
            st.caption(f"{len(files):,} {'workbook' if len(files) == 1 else 'workbooks'} selected.")
with guide_column:
    with st.container(border=True):
        st.subheader("How it cleans")
        st.markdown(
            "1. Reads the active worksheet in each file.\n"
            "2. Trims text and removes duplicate or empty rows.\n"
            "3. Exports values to a new **Combined** worksheet."
        )
        st.caption("Cell formatting and formulas are not copied. Use non-confidential files in the public demo.")
        use_sample = st.checkbox(
            "Try a sample without uploading",
            help="Two synthetic workbooks with one shared row.",
            disabled=bool(files),
        )

st.subheader("02 / Review and export")
inputs = [item.getvalue() for item in files]
if files:
    st.caption("Source: your uploaded workbooks.")
elif use_sample:
    inputs = [
        sample_workbook([("Atlas", 4), ("Birch", 2)]),
        sample_workbook([("Birch", 2), ("Cedar", 5)]),
    ]
    st.caption("Source: built-in sample workbooks (fictional data).")

if not inputs:
    st.info("Add workbooks or try the sample to see the merge results here.")
else:
    try:
        result, kept, removed = merge_clean(inputs)
    except ValueError as error:
        if str(error) == "Headers must match":
            st.error("The header rows do not match. Use the same column names in the same order across workbooks.")
        else:
            st.error("One of the workbooks could not be read. Check that each file opens in Excel, then try again.")
    except Exception:
        st.error("One of the workbooks could not be read. Check that each file opens in Excel, then try again.")
    else:
        with st.container(border=True):
            a, b, c = st.columns(3)
            a.metric("Workbooks read", len(inputs))
            b.metric("Unique rows", kept)
            c.metric("Removed rows", removed, help="Includes duplicate and empty rows.")
            if kept:
                st.success("Your combined workbook is ready to download.")
            else:
                st.warning("No data rows remain. You can still download the workbook to inspect the result.")
            st.download_button("Download cleaned workbook", result, "combined.xlsx", XLSX, type="primary")
