from base64 import b64encode
from pathlib import Path

import streamlit as st

from generator import FIELDS, OPTIONAL_FIELDS, REQUIRED_FIELDS, batch, filename, generate


APP_DIR = Path(__file__).resolve().parent
APP_TITLE = "Preventive Maintenance Report Generator Tool"
LOGO_PATH = APP_DIR / "assets" / "philips_logo.jpg"

st.set_page_config(page_title=APP_TITLE, layout="wide")

logo_data = b64encode(LOGO_PATH.read_bytes()).decode("ascii") if LOGO_PATH.exists() else ""
logo_markup = (
    f'<div class="pm-hero-logo"><img src="data:image/jpeg;base64,{logo_data}" alt="Philips logo"></div>'
    if logo_data else '<div class="pm-hero-logo pm-logo-fallback">PHILIPS</div>'
)

st.markdown(
    """
    <style>
    :root {
        --philips-blue: #0755c9;
        --deep-blue: #123b72;
        --ink: #1c2d43;
        --muted: #61748b;
        --line: #dce6f1;
        --surface: #ffffff;
        --canvas: #f4f7fb;
    }
    [data-testid="stAppViewContainer"] { background: var(--canvas); }
    [data-testid="stAppViewContainer"] .main .block-container {
        max-width: 1180px;
        padding-top: 1.7rem;
        padding-bottom: 3rem;
    }
    header[data-testid="stHeader"] { background: transparent; }
    .pm-hero {
        display: grid;
        grid-template-columns: 142px 1fr;
        align-items: center;
        gap: 1.6rem;
        padding: 1.35rem 1.6rem;
        margin-bottom: 1.1rem;
        background: linear-gradient(115deg, #ffffff 0%, #f5f9ff 100%);
        border: 1px solid var(--line);
        border-left: 6px solid var(--philips-blue);
        border-radius: 20px;
        box-shadow: 0 8px 24px rgba(20, 57, 100, 0.06);
    }
    .pm-hero-logo {
        width: 132px;
        height: 122px;
        display: flex;
        align-items: center;
        justify-content: center;
        background: #fff;
        border: 1px solid #e7edf5;
        border-radius: 15px;
        overflow: hidden;
    }
    .pm-hero-logo img { width: 132px; height: auto; display: block; }
    .pm-logo-fallback { color: var(--philips-blue); font-weight: 800; letter-spacing: .08em; }
    .pm-kicker {
        margin-bottom: .35rem;
        color: var(--philips-blue);
        font-size: .76rem;
        font-weight: 750;
        letter-spacing: .11em;
        text-transform: uppercase;
    }
    .pm-hero h1 {
        margin: 0;
        color: var(--deep-blue);
        font-size: clamp(1.75rem, 3vw, 2.45rem);
        font-weight: 750;
        line-height: 1.12;
        letter-spacing: -.025em;
    }
    .pm-hero p {
        margin: .55rem 0 0 0;
        color: var(--muted);
        font-size: 1rem;
    }
    .pm-feature-grid {
        display: grid;
        grid-template-columns: repeat(3, minmax(0, 1fr));
        gap: .8rem;
        margin: 0 0 1.4rem 0;
    }
    .pm-feature {
        min-height: 82px;
        padding: .85rem 1rem;
        background: var(--surface);
        border: 1px solid var(--line);
        border-radius: 14px;
    }
    .pm-feature strong {
        display: block;
        margin-bottom: .2rem;
        color: var(--deep-blue);
        font-size: .93rem;
    }
    .pm-feature span { color: var(--muted); font-size: .84rem; }
    .pm-guide-step {
        min-height: 112px;
        padding: 1rem 1.1rem;
        background: #fff;
        border: 1px solid var(--line);
        border-top: 3px solid var(--philips-blue);
        border-radius: 14px;
    }
    .pm-guide-step strong { display: block; margin-bottom: .35rem; color: var(--deep-blue); }
    .pm-guide-step span { color: var(--muted); font-size: .9rem; }
    [data-testid="stTabs"] [data-baseweb="tab-list"] {
        gap: .35rem;
        border-bottom: 1px solid var(--line);
    }
    [data-testid="stTabs"] button[data-baseweb="tab"] {
        height: 3.15rem;
        padding: 0 1.15rem;
        color: var(--muted);
        font-weight: 650;
    }
    [data-testid="stTabs"] button[data-baseweb="tab"][aria-selected="true"] {
        color: var(--philips-blue);
        border-bottom-color: var(--philips-blue);
    }
    [data-testid="stTextInput"] input {
        min-height: 2.8rem;
        border-color: #d4dfec;
        border-radius: 10px;
        background: #fff;
    }
    [data-testid="stTextInput"] label p,
    [data-testid="stFileUploader"] label p {
        color: var(--ink);
        font-weight: 600;
    }
    div.stButton > button[kind="primary"], div.stDownloadButton > button {
        min-height: 2.75rem;
        padding: .45rem 1.1rem;
        border: 1px solid var(--philips-blue);
        border-radius: 10px;
        background: var(--philips-blue);
        color: #fff;
        font-weight: 650;
        transition: background .15s ease, box-shadow .15s ease, transform .15s ease;
    }
    div.stButton > button[kind="primary"]:hover,
    div.stDownloadButton > button:hover {
        background: #0646a8;
        border-color: #0646a8;
        box-shadow: 0 5px 14px rgba(7, 85, 201, .18);
        transform: translateY(-1px);
    }
    [data-testid="stFileUploaderDropzone"] {
        border: 1px dashed #a8bdd7;
        border-radius: 13px;
        background: #fbfdff;
    }
    [data-testid="stAlert"] { border-radius: 12px; }
    @media (max-width: 700px) {
        .pm-hero { grid-template-columns: 1fr; gap: .8rem; padding: 1rem; }
        .pm-hero-logo { width: 105px; height: 98px; }
        .pm-hero-logo img { width: 105px; }
        .pm-feature-grid { grid-template-columns: 1fr; }
    }
    </style>
    """,
    unsafe_allow_html=True,
)
st.markdown(
    f"""
    <section class="pm-hero">
        {logo_markup}
        <div>
            <div class="pm-kicker">Philips service documentation</div>
            <h1>Preventive Maintenance<br>Report Generator Tool</h1>
            <p>Create a report for one device or generate reports for multiple devices from Excel.</p>
        </div>
    </section>
    <div class="pm-feature-grid">
        <div class="pm-feature"><strong>Single device</strong><span>Enter service details and download one Word report.</span></div>
        <div class="pm-feature"><strong>Bulk generation</strong><span>Use one Excel row per device to create a batch.</span></div>
        <div class="pm-feature"><strong>Clear instructions</strong><span>Open How to use for steps, required fields, and review tips.</span></div>
    </div>
    """,
    unsafe_allow_html=True,
)
st.info(
    "Use this tool only for devices covered by its fixed maintenance instructions and frequencies. "
    "Review generated reports before EDMS submission."
)

single_tab, bulk_tab, guide_tab = st.tabs(["Single device", "Bulk Excel", "How to use"])

with single_tab:
    st.subheader("Create a report for one device")
    st.caption("Enter the record, device, and service information below.")
    st.info(
        "Reference Service Manual Details: and Activity Performed: are added to their "
        "matching fields in Annexure A when provided."
    )
    values = {}
    columns = st.columns(2)
    for index, (field, default) in enumerate(FIELDS.items()):
        help_text = "Optional service detail" if field in OPTIONAL_FIELDS else None
        if field == "Attachment Remark:":
            help_text = "Enter the attachment name only. Annexure E adds Refer Attachment and the quotation marks."
        values[field] = columns[index % 2].text_input(field, default, help=help_text)

    if st.button("Generate Word document", type="primary"):
        try:
            st.session_state["single"] = (filename(values), generate(values))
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
    st.subheader("Create reports for multiple devices")
    st.write(
        "Download the Excel template, add one device per row, and keep the column names "
        "unchanged. Enter identifiers and versions as text in Excel to preserve leading zeros. "
        "Reference Service Manual Details: and Activity Performed: populate their matching "
        "fields in Annexure A when provided."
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
            archive, count = batch(uploaded.getvalue())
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

with guide_tab:
    st.subheader("How this tool works")
    st.markdown(
        """
        <div class="pm-feature-grid">
            <div class="pm-guide-step"><strong>1. Enter device details</strong><span>Use the single-device form or add one device per row in the Excel workbook.</span></div>
            <div class="pm-guide-step"><strong>2. Generate reports</strong><span>The tool fills mapped fields in the fixed Word template and prepares a DOCX or ZIP.</span></div>
            <div class="pm-guide-step"><strong>3. Review and download</strong><span>Check the generated values and report before using it in EDMS.</span></div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    single_steps, bulk_steps = st.columns(2)
    with single_steps:
        st.markdown("### Generate one report")
        st.markdown(
            """
            1. Open **Single device**.
            2. Verify every prefilled value and replace it with the device's current record.
            3. Complete all required fields. Add service details where available.
            4. Select **Generate Word document**, then download the DOCX.
            5. Review the report in Word before EDMS submission.
            """
        )
    with bulk_steps:
        st.markdown("### Generate reports in bulk")
        st.markdown(
            """
            1. Open **Bulk Excel** and download the sample workbook.
            2. Keep the column names unchanged and enter one device per row.
            3. Replace or remove any example rows you do not intend to process.
            4. Enter identifiers as text when leading zeros matter.
            5. Upload the workbook, select **Generate ZIP**, and download the archive.
            """
        )

    st.divider()
    st.subheader("Required and optional fields")
    required_col, optional_col = st.columns(2)
    with required_col:
        st.markdown("#### Required for each device")
        st.markdown("\n".join(f"- `{field}`" for field in FIELDS if field in REQUIRED_FIELDS))
        st.caption("Form/Template Version must contain numeric digits only.")
    with optional_col:
        st.markdown("#### Optional service details")
        st.markdown("\n".join(f"- `{field}`" for field in FIELDS if field in OPTIONAL_FIELDS))

    st.divider()
    st.subheader("What appears in the report")
    st.markdown(
        """
        - **Date of Service** is copied to the service-date fields. Leave it blank only when no service date should appear.
        - **Reference Service Manual Details** and **Activity Performed** populate their matching Annexure A fields when provided.
        - The two **Component Replaced** part numbers appear in both Component Replacement History and Installed components in Annexure C, in the same order. Removed components keep their template values.
        - Both **Remark** cells in Component Replacement History always show **N/A**.
        - **Attachment Remark** takes the attachment name only. Annexure E shows **Remark:** Refer Attachment “your attachment name”. A blank name leaves empty quotation marks.
        - Customer information is prefilled by the Word template; confirm it is correct for the report.
        - Checkout PASS/YES results are not collected by this tool; those checklist choices stay unmarked for review.
        """
    )

    st.markdown("### Output file names")
    st.code(
        "ER<Record ID>_V<Record Version>_<Asset number>_PM Report_<Device Model>.docx\n"
        "Example: ER2258332_V00_SRC-PN-D0022_PM Report_Trilogy EV300.docx",
        language=None,
    )
    st.caption("The bulk ZIP contains one Word report for each populated Excel row. Duplicate output names stop the batch so records are not overwritten.")

    st.divider()
    st.subheader("Scope and final review")
    st.info(
        "This template contains fixed maintenance information for the Philips Trilogy EV300. "
        "Review device details, service entries, dates, and checklist content in Word. "
        "The tool creates reports; it does not submit or approve them in EDMS."
    )

    st.subheader("If generation stops")
    issue_col, duplicate_col = st.columns(2)
    with issue_col:
        st.markdown(
            """
            - **Missing required fields:** complete every required value for each device row.
            - **Bulk header error:** download a fresh workbook and keep every column name exactly as provided.
            - **No records found:** add at least one populated device row; fully blank rows are ignored.
            """
        )
    with duplicate_col:
        st.markdown(
            """
            - **Leading zeros disappear:** enter IDs and versions as text in Excel.
            - **Duplicate output name:** make the Record ID, Record Version, Asset number, or Device Model distinct.
            - **Date missing from report:** enter Date of Service; it supplies all service-date entries.
            """
        )
