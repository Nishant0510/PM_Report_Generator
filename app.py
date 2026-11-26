from pathlib import Path

import streamlit as st

from generator import FIELDS, OPTIONAL_FIELDS, OPTIONS, batch, filename, generate


st.set_page_config(page_title="PM Registration Generator", layout="wide")
st.title("Preventative Maintenance Review")
st.caption("Local document generator | Original Word layout | One file per device")
st.warning(
    "Use only for devices covered by the fixed maintenance instructions and frequencies. "
    "Generated documents require review and approval in EDMS."
)

keep_highlight = st.checkbox("Retain original yellow highlighting")
single_tab, bulk_tab = st.tabs(["Single device", "Bulk Excel"])

with single_tab:
    st.subheader("Device and document information")
    st.info(
        "Reference Service Manual Details: and Activity Performed: are editable inputs, "
        "but the current Word template has no matching labeled fields, so they are not "
        "inserted into generated documents yet."
    )
    values = {}
    columns = st.columns(2)
    for index, (field, default) in enumerate(FIELDS.items()):
        help_text = "Optional service detail" if field in OPTIONAL_FIELDS else None
        values[field] = columns[index % 2].text_input(field, default, help=help_text)

    with st.expander("Optional checkout results — leave blank for registration"):
        st.caption(
            "Selected results are underlined; no result is preselected. "
            "Enter only verified service results."
        )
        for field, choices in OPTIONS.items():
            values[field] = st.selectbox(field.replace("_", " ").title(), [""] + choices)

    if st.button("Generate Word document", type="primary"):
        try:
            st.session_state["single"] = (filename(values), generate(values, keep_highlight))
        except Exception as error:
            st.error(str(error))

    if "single" in st.session_state:
        name, document = st.session_state["single"]
        st.download_button(
            "Download generated DOCX",
            document,
            name,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )

with bulk_tab:
    st.subheader("Generate multiple documents")
    st.write(
        "Download the Excel template, add one device per row, and keep the column names "
        "unchanged. Enter identifiers and versions as text in Excel to preserve leading zeros. "
        "Reference Service Manual Details: and Activity Performed: are accepted in the workbook "
        "but are not written to this template because it has no matching fields."
    )
    template_path = Path(__file__).resolve().parent / "devices_template.xlsx"
    st.download_button(
        "Download sample Excel",
        template_path.read_bytes(),
        "devices_template.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    uploaded = st.file_uploader("Upload completed Excel workbook", type=["xlsx"])

    if uploaded and st.button("Generate ZIP", type="primary"):
        try:
            archive, count = batch(uploaded.getvalue(), keep_highlight)
            st.session_state["bulk"] = archive
            st.success(f"Generated {count} documents")
        except Exception as error:
            st.error(str(error))
            st.session_state.pop("bulk", None)

    if "bulk" in st.session_state:
        st.download_button(
            "Download generated documents",
            st.session_state["bulk"],
            "PM_documents.zip",
            "application/zip",
        )
