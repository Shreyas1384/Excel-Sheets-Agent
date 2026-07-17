from __future__ import annotations

from io import BytesIO

import streamlit as st

from excel_agent import (
    available_common_columns,
    combine_tables,
    list_sheet_names,
    load_tables,
    to_excel_bytes,
)


st.set_page_config(page_title="Excel Sheets Agent", page_icon=":bar_chart:", layout="wide")

st.title("Excel Sheets Agent")

uploaded_files = st.file_uploader(
    "Upload Excel, CSV, or TSV files",
    type=["xlsx", "xls", "xlsm", "csv", "tsv"],
    accept_multiple_files=True,
)

left, right = st.columns([1, 1])

with left:
    sheet_mode = st.radio(
        "Sheets to include",
        options=["all", "first", "selected"],
        format_func=lambda value: {
            "all": "All sheets",
            "first": "First sheet only",
            "selected": "Specific sheet name",
        }[value],
        horizontal=True,
    )
with right:
    selected_sheet = None
    if sheet_mode == "selected":
        discovered_sheets: set[str] = set()
        for uploaded_file in uploaded_files or []:
            try:
                discovered_sheets.update(list_sheet_names(uploaded_file.name, uploaded_file))
            except ValueError:
                pass
        selected_sheet = st.selectbox("Sheet name", sorted(discovered_sheets)) if discovered_sheets else None

options_left, options_mid, options_right = st.columns(3)

with options_left:
    combine_mode = st.selectbox(
        "Combine mode",
        options=["stack", "merge"],
        format_func=lambda value: {
            "stack": "Stack rows",
            "merge": "Merge by key column",
        }[value],
    )

with options_mid:
    column_mode = st.selectbox(
        "Columns",
        options=["all", "common"],
        format_func=lambda value: {
            "all": "Keep all columns",
            "common": "Keep only shared columns",
        }[value],
        disabled=combine_mode == "merge",
    )

with options_right:
    add_source_columns = st.checkbox("Add source file and sheet", value=True)

if uploaded_files:
    file_payloads = [(uploaded_file.name, BytesIO(uploaded_file.getvalue())) for uploaded_file in uploaded_files]

    try:
        tables = load_tables(file_payloads, sheet_mode=sheet_mode, selected_sheet=selected_sheet)
    except Exception as error:
        st.error(str(error))
        st.stop()

    if not tables:
        st.warning("No matching sheets were found.")
        st.stop()

    st.subheader("Loaded sheets")
    sheet_summary = [
        {
            "File": table.filename,
            "Sheet": table.sheet_name,
            "Rows": len(table.data),
            "Columns": len(table.data.columns),
        }
        for table in tables
    ]
    st.dataframe(sheet_summary, use_container_width=True, hide_index=True)

    join_key = None
    if combine_mode == "merge":
        common_columns = available_common_columns(tables)
        if not common_columns:
            st.error("The loaded sheets do not have a shared column to merge on.")
            st.stop()
        join_key = st.selectbox("Key column", common_columns)

    try:
        combined = combine_tables(
            tables,
            combine_mode=combine_mode,
            column_mode=column_mode,
            add_source_columns=add_source_columns,
            join_key=join_key,
        )
    except Exception as error:
        st.error(str(error))
        st.stop()

    metric_left, metric_mid, metric_right = st.columns(3)
    metric_left.metric("Combined rows", f"{len(combined):,}")
    metric_mid.metric("Combined columns", f"{len(combined.columns):,}")
    metric_right.metric("Sheets used", f"{len(tables):,}")

    st.subheader("Preview")
    st.dataframe(combined.head(500), use_container_width=True, hide_index=True)

    excel_bytes = to_excel_bytes(combined)
    csv_bytes = combined.to_csv(index=False).encode("utf-8")

    download_left, download_right = st.columns([1, 1])
    with download_left:
        st.download_button(
            "Download Excel",
            data=excel_bytes,
            file_name="combined_sheets.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with download_right:
        st.download_button(
            "Download CSV",
            data=csv_bytes,
            file_name="combined_sheets.csv",
            mime="text/csv",
            use_container_width=True,
        )
else:
    st.info("Upload two or more files to combine them into one sheet.")
