import streamlit as st
import datetime
import calendar
from pathlib import Path
from kpi_engine import run_pipeline

# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------
APP_DIR = Path(__file__).parent
TEMPLATE_PPTX = APP_DIR / "template.pptx"   # bundled template — not uploaded by the user
LOGO_PATH = APP_DIR / "assets" / "logo.png"
SHEET_NAME = "KPI Template"
SHEET_NAME_ANALYSIS = "KPI Analysis"
SHEET_NAME_REVENUE_DEPT = "Revenue by Department"
SHEET_NAME_CONVERSION = "Conversion OP-Diagnostics"

HOSPITALS = ["Family Care Hospital", "Salamat Hospital", "Al-Khafji Hospital"]

st.set_page_config(
    page_title="Balsam KPI Powerpoint Generator",
    page_icon=str(LOGO_PATH) if LOGO_PATH.exists() else "📊",
    layout="centered",
)

# ---------------------------------------------------------------------------
# Minimal brand styling — gold accent pulled from the Balsam logo
# ---------------------------------------------------------------------------
st.markdown(
    """
<style>
        .stButton > button {
            background-color: #C9A227;
            color: #111111;
            font-weight: 600;
            border: none;
            border-radius: 6px;
            padding: 0.6rem 1.4rem;
        }
        .stButton > button:hover {
            background-color: #B08F20;
            color: #111111;
        }
        .stDownloadButton > button {
            background-color: #C9A227;
            color: #111111;
            font-weight: 600;
            border: none;
            border-radius: 6px;
            padding: 0.6rem 1.4rem;
        }
        .stDownloadButton > button:hover {
            background-color: #B08F20;
            color: #111111;
        }
        section[data-testid="stFileUploaderDropzone"] {
            border-radius: 8px;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------------------
# Header
# ---------------------------------------------------------------------------
col_logo, col_title = st.columns([1, 4])
with col_logo:
    if LOGO_PATH.exists():
        st.image(str(LOGO_PATH))
with col_title:
    st.markdown("### Executive KPI Powerpoint Generator")
    st.caption("Upload the KPI Excel File, pick the reporting period and hospital, and download the updated Powerpoint.")

st.divider()

# ---------------------------------------------------------------------------
# Inputs
# ---------------------------------------------------------------------------
if not TEMPLATE_PPTX.exists():
    st.error(
        f"Template not found at `{TEMPLATE_PPTX.name}`. Place your PowerPoint template "
        f"in this app's folder as `template.pptx` before running."
    )

excel_file = st.file_uploader("KPI Excel file", type=["xlsx"])

st.markdown("#### Reporting Period")
col1, col2 = st.columns(2)
with col1:
    from_date = st.date_input("From date", value=datetime.date.today().replace(day=1))
with col2:
    default_to = from_date.replace(
        day=calendar.monthrange(from_date.year, from_date.month)[1]
    )
    to_date = st.date_input("To date", value=default_to)

# Derive the 3 comparison periods from the selected range
current_month, current_year = from_date.month, from_date.year
if current_month == 1:
    prev_month, prev_year = 12, current_year - 1
else:
    prev_month, prev_year = current_month - 1, current_year
last_year_month, last_year_year = current_month, current_year - 1

if from_date.month != to_date.month or from_date.year != to_date.year:
    st.warning(
        "From and To dates fall in different months — the report will use the "
        f"**From** date's month ({calendar.month_name[current_month]} {current_year}) as the reporting period."
    )

st.caption(
    f"Reporting period: **{calendar.month_name[current_month]} {current_year}**  ·  "
    f"Previous month (QoQ): **{calendar.month_name[prev_month]} {prev_year}**  ·  "
    f"Same month last year (YoY): **{calendar.month_name[last_year_month]} {last_year_year}**"
)

hospital_name = st.selectbox("Hospital", HOSPITALS)

run_clicked = st.button("Generate PowerPoint", type="primary", disabled=not TEMPLATE_PPTX.exists())

# ---------------------------------------------------------------------------
# Run
# ---------------------------------------------------------------------------
if run_clicked:
    if excel_file is None:
        st.warning("Upload the KPI Excel file first.")
    else:
        with st.spinner("Reading Excel and updating the presentation…"):
            try:
                output_bytes, log_text = run_pipeline(
                    excel_bytes=excel_file.read(),
                    template_pptx_path=str(TEMPLATE_PPTX),
                    hospital_name=hospital_name,
                    report_date=from_date,
                    sheet_name=SHEET_NAME,
                    sheet_name_analysis=SHEET_NAME_ANALYSIS,
                    sheet_name_revenue_dept=SHEET_NAME_REVENUE_DEPT,
                    sheet_name_conversion=SHEET_NAME_CONVERSION,
                )
            except Exception as e:
                st.error(f"Something went wrong: {e}")
                st.stop()

        st.success(f"PowerPoint ready for {hospital_name} — {calendar.month_name[current_month]} {current_year}.")

        file_name = f"{hospital_name.replace(' ', '_')}_KPI_PowerPoint_{current_year}{current_month:02d}.pptx"
        st.download_button(
            label="Download PowerPoint",
            data=output_bytes,
            file_name=file_name,
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        )

        with st.expander("Run log (for troubleshooting)"):
            st.code(log_text, language="text")