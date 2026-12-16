"""HR app: pick a letter type, upload a sheet, get personalized appraisal letters.

Run from this folder with: streamlit run app.py
"""
import io
import sys
import zipfile
from pathlib import Path

import streamlit as st

sys.path.insert(0, str(Path(__file__).parent / "scripts"))
from csv_io import missing_columns, read_employee_file  # noqa: E402
from generate_letters import generate_run  # noqa: E402
from validate import load_field_mapping, validate_rows  # noqa: E402


def zip_folder(folder: Path) -> bytes:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as z:
        for path in sorted(folder.iterdir()):
            z.write(path, path.name)
    return buffer.getvalue()


st.set_page_config(page_title="Appraisal Letters")
st.title("Appraisal Letters")

mapping = load_field_mapping()
templates = mapping["templates"]
run_cfg = mapping["run_level_config"]

template_key = st.radio(
    "1. Letter type",
    list(templates),
    format_func=lambda key: templates[key]["label"],
    help="Every employee in the upload gets this letter type.",
)
has_salary = templates[template_key].get("has_salary", True)
if not has_salary:
    st.info(
        "This letter needs only Emp_Code, Name, Letter_on_Date, Effective_From_Date and Designation. "
        "Put the NEW role in Designation."
    )
if templates[template_key]["has_bonus"]:
    st.warning(
        "Bonus letters are made with [ENTER AMOUNT] where the bonus goes. After generating, open each letter "
        "in Word and type the bonus amount over every marker. Everything else comes from the sheet; don't edit it."
    )

col_location, col_year = st.columns(2)
location = col_location.text_input("Location", run_cfg["location"]["default"]).strip()
financial_year = run_cfg["financial_year"]["default"]
if has_salary:
    financial_year = col_year.text_input("Financial year", financial_year).strip()

upload = st.file_uploader("2. Employee sheet (CSV or Excel)", type=["csv", "xlsx"])
if upload is None:
    st.stop()

try:
    rows, columns, sheet = read_employee_file(upload.getvalue(), upload.name)
except ValueError as e:
    st.error(str(e))
    st.stop()

if sheet:
    st.caption(f"Read the first sheet of the workbook: {sheet}")

missing = missing_columns(columns, has_salary)
if missing:
    st.error("This file is missing required columns: " + ", ".join(missing))
    st.stop()
if not rows:
    st.error("This file has column headings but no employee rows.")
    st.stop()

valid, rejected = validate_rows(rows, mapping, has_salary)
warned = [r for r in valid if r.warnings]

st.subheader("3. Check before generating")
col_valid, col_warned, col_rejected = st.columns(3)
col_valid.metric("Ready", len(valid))
col_warned.metric("Ready, with a warning", len(warned))
col_rejected.metric("Rejected, no letter", len(rejected))

if rejected:
    st.error("These employees won't get a letter until the sheet is fixed.")
    st.dataframe(
        [{"Emp Code": r.emp_code, "Name": r.name, "Reason": r.reason} for r in rejected],
        hide_index=True,
    )
if warned:
    st.warning("These letters will use the sheet's figure. Please check them.")
    st.dataframe(
        [{"Emp Code": r.emp_code, "Name": r.name, "Warning": "; ".join(r.warnings)} for r in warned],
        hide_index=True,
    )

# Any change to the inputs makes an earlier result stale.
fingerprint = (template_key, upload.file_id, location, financial_year)
if st.session_state.get("fingerprint") != fingerprint:
    st.session_state.pop("result", None)
    st.session_state["fingerprint"] = fingerprint

if st.button(
    f"Generate {len(valid)} letter(s)",
    type="primary",
    disabled=not valid or not location or not financial_year or "result" in st.session_state,
):
    run_dir, generated, final_rejected = generate_run(
        valid, rejected, template_key, location, financial_year, mapping
    )
    st.session_state["result"] = {
        "dir": run_dir,
        "generated": generated,
        "failed": final_rejected[len(rejected):],
        "zip": zip_folder(run_dir),
    }
    st.rerun()

result = st.session_state.get("result")
if result:
    st.success(f"{len(result['generated'])} letter(s) saved in this folder:")
    st.code(str(result["dir"]), language=None)
    for failed in result["failed"]:
        st.error(f"{failed.emp_code} ({failed.name}) could not be generated: {failed.reason}")
    st.download_button(
        "Download all as ZIP",
        result["zip"],
        file_name=f"{result['dir'].name}.zip",
        mime="application/zip",
    )
    st.dataframe([{"Letter": name} for name in result["generated"]], hide_index=True)
    st.caption("The folder also contains validation_report.csv.")
