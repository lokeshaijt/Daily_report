"""Streamlit app: upload the day's files and download the DAILY REPORT workbook."""
import datetime
import os
import sys
import tempfile
import traceback

import streamlit as st

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))   # make the bundled package importable on Streamlit Cloud
from mjr_daily_report.generator import generate  # noqa: E402

st.set_page_config(page_title="Daily Report Generator", page_icon="📊", layout="centered")
st.title("📊 Daily Report Generator")
st.caption("MDK CBE – DAILY REPORT, WMS VS M4, BRAND CLOSE -NOT DONE, TBGS_CFC_CTN, TBGS-LOOSE")

report_date = st.date_input("Report date (default: yesterday)", value=datetime.date.today() - datetime.timedelta(days=1),
                            format="DD-MM-YYYY")

st.subheader("1. Template")
template = st.file_uploader("Previous DAILY_REPORT .xlsx (formats, CONTRACT MASTER and CONTINENT MASTER are taken from it)",
                            type=["xlsx"], key="template")

st.subheader("2. Daily files")
plan = st.file_uploader("Week-wise Planning report", type=["xlsx"], key="plan")
floor = st.file_uploader("Floor Stock Report", type=["xlsx"], key="floor")
ret = st.file_uploader("Combine CBE Material to return from Floor Report", type=["xlsx"], key="ret")

st.subheader("3. WMS VS M4")
mode = st.radio("Source", ["Raw files (M4 Stock Report Summary + WMS Stock Report + Dispatch)", "Manual WMS_VS_M4_NEW file"])
m4 = wms_stock = dispatch = wms_manual = None
if mode.startswith("Raw"):
    m4 = st.file_uploader("M4 Stock Report Summary", type=["xlsx"], key="m4")
    wms_stock = st.file_uploader("WMS Stock Report", type=["xlsx"], key="wms")
    dispatch = st.file_uploader("Warehouse Dispatch Based on Date Report (optional)", type=["xlsx"], key="dispatch")
else:
    wms_manual = st.file_uploader("WMS_VS_M4_NEW .xlsx", type=["xlsx"], key="wms_manual")

st.subheader("4. Masters")
bom = st.file_uploader("BOM Routing Grid", type=["xlsx"], key="bom")
with st.expander("Optional updates"):
    continent = st.file_uploader("Continent list to add/update (ITEM NAME, CONTINANT) – .xlsx / .csv / .tsv",
                                 type=["xlsx", "csv", "tsv", "txt"], key="continent")
    contractor = st.file_uploader("MC Contractor master (MACHINE LINE, PACKER)", type=["xlsx"], key="contractor")


def save(upload, folder):
    if upload is None:
        return None
    path = os.path.join(folder, upload.name)
    with open(path, "wb") as f:
        f.write(upload.getbuffer())
    return path


required = {"Template": template, "Planning report": plan, "Floor Stock": floor, "Material to return": ret, "BOM": bom}
if mode.startswith("Raw"):
    required.update({"M4 Stock Report Summary": m4, "WMS Stock Report": wms_stock})
else:
    required["WMS_VS_M4_NEW"] = wms_manual
missing = [k for k, v in required.items() if v is None]

if st.button("Generate report", type="primary", disabled=bool(missing)):
    with st.spinner("Generating…"):
        with tempfile.TemporaryDirectory() as tmp:
            try:
                out = os.path.join(tmp, f"DAILY_REPORT_{report_date:%d-%m-%Y}.xlsx")
                summary = generate(
                    template=save(template, tmp), out=out,
                    report_date=datetime.datetime.combine(report_date, datetime.time()),
                    bom=save(bom, tmp), plan=save(plan, tmp), ret=save(ret, tmp), floor=save(floor, tmp),
                    continent_file=save(continent, tmp), wms_manual=save(wms_manual, tmp),
                    m4=save(m4, tmp), wms_stock=save(wms_stock, tmp), dispatch=save(dispatch, tmp),
                    contractor_file=save(contractor, tmp))
                with open(out, "rb") as f:
                    data = f.read()
            except Exception as e:  # show the reason instead of a blank page
                st.error(f"Could not generate the report: {e}")
                st.code(traceback.format_exc())
                st.stop()
    st.success("Report ready")
    st.download_button("⬇️ Download " + os.path.basename(out), data, file_name=os.path.basename(out),
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    with st.expander("Summary / items to check", expanded=True):
        for sheet, info in summary.items():
            st.markdown(f"**{sheet}**")
            st.json(info, expanded=False)
elif missing:
    st.info("Upload: " + ", ".join(missing))
