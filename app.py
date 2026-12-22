"""Streamlit app: upload the day's files and download the DAILY REPORT workbook."""
import datetime
import os
import sys
import tempfile
import traceback

import streamlit as st

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))   # make the bundled package importable on Streamlit Cloud
from mjr_daily_report.generator import generate  # noqa: E402
from mjr_daily_report.validate import check  # noqa: E402

st.set_page_config(page_title="Daily Report Generator", page_icon="📊", layout="centered")
st.title("📊 Daily Report Generator")
st.caption("MDK CBE – DAILY REPORT, WMS VS M4, BRAND CLOSE -NOT DONE, TBGS_CFC_CTN, TBGS-LOOSE")

report_date = st.date_input("Report date (default: yesterday)", value=datetime.date.today() - datetime.timedelta(days=1),
                            format="DD-MM-YYYY")

st.subheader("1. Template")
st.caption("The report layout, CONTRACT MASTER and CONTINENT MASTER are built in. Upload a previous DAILY_REPORT only if you want to carry over master changes made in it.")
template = st.file_uploader("Previous DAILY_REPORT .xlsx (optional)", type=["xlsx"], key="template")

st.subheader("2. Daily files")
plan = st.file_uploader("Week-wise Planning report (today)", type=["xlsx"], key="plan")
plan_monday = st.file_uploader("Week-wise Planning report of Monday of the same week (optional) – fills MONDAY WEEK PLAN; EXCESS / SHORT are against it",
                               type=["xlsx"], key="plan_monday")
production = st.file_uploader("Production Register for the week (optional) – PDN ACHIEVED = Production Qty of work center CFC FORMING; "
                              "one row per item (machine lines listed together)", type=["xlsx"], key="production")
order_status = st.file_uploader("MONDAY (or first) Order Status Report of the report week (optional, used all week) – PENDING PRODUCTION = Pending Prod per Prod Name, sheet 'Order Status-By shipment Date'",
                                type=["xlsx"], key="order_status")
floor = st.file_uploader("Floor Stock Report", type=["xlsx"], key="floor")
ret = st.file_uploader("Combine CBE Material to return from Floor Report", type=["xlsx"], key="ret")

st.subheader("3. WMS VS M4")
mode = st.radio("Source", ["Raw files (M4 stock + WMS Stock Report + Dispatch)", "Manual WMS_VS_M4_NEW file"])
m4 = wms_stock = dispatch = wms_manual = transfer = None
if mode.startswith("Raw"):
    m4 = st.file_uploader("M4 stock: Stock Report Summary or lot-wise Stock Report", type=["xlsx"], key="m4")
    wms_stock = st.file_uploader("WMS Stock Report (WMS export: item_code, bin_no, total_cfc, pallet_no…)", type=["xlsx"], key="wms")
    dispatch = st.file_uploader("Warehouse Dispatch Based on Date Report (optional)", type=["xlsx"], key="dispatch")
    transfer = st.file_uploader("M4 Transaction Report – WMS TRANSFER from the day after the report date to today (optional; its qty is taken off M4 FG stock)",
                                type=["xlsx"], key="transfer")
else:
    wms_manual = st.file_uploader("WMS_VS_M4_NEW .xlsx", type=["xlsx"], key="wms_manual")

st.subheader("4. Masters")
bom = st.file_uploader("BOM Routing Grid", type=["xlsx"], key="bom")
exploded = st.file_uploader("Exploded BOM (optional) – raw materials used by week-plan items are left out of BRAND CLOSE -NOT DONE",
                            type=["xlsx"], key="exploded")
with st.expander("Optional updates"):
    continent = st.file_uploader("Continent list to add/update (ITEM NAME, CONTINANT) – .xlsx / .csv / .tsv",
                                 type=["xlsx", "csv", "tsv", "txt"], key="continent")
    contractor = st.file_uploader("MC Contractor master (MACHINE LINE, PACKER)", type=["xlsx"], key="contractor")


def save(upload, folder):
    if upload is None:
        return None
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, os.path.basename(upload.name))
    with open(path, "wb") as f:
        f.write(upload.getbuffer())
    return path


required = {"Planning report": plan, "Floor Stock": floor, "Material to return": ret, "BOM": bom}
if mode.startswith("Raw"):
    required.update({"M4 Stock Report Summary": m4, "WMS Stock Report": wms_stock})
else:
    required["WMS_VS_M4_NEW"] = wms_manual
missing = [k for k, v in required.items() if v is None]

if st.button("Generate report", type="primary", disabled=bool(missing)):
    with st.spinner("Generating…"):
        with tempfile.TemporaryDirectory() as tmp:
            paths = {k: save(v, os.path.join(tmp, k)) for k, v in {
                'template': template, 'plan': plan, 'plan_monday': plan_monday, 'production': production, 'order_status': order_status, 'exploded': exploded, 'floor': floor, 'ret': ret, 'bom': bom,
                'm4_summary': m4, 'wms_stock': wms_stock, 'dispatch': dispatch, 'transfer': transfer, 'wms_manual': wms_manual,
                'continent': continent, 'contractor': contractor}.items()}
            # every upload must be the export its box asks for
            problems = []
            for key, upload in (('template', template), ('plan', plan), ('plan_monday', plan_monday), ('production', production), ('order_status', order_status), ('floor', floor), ('ret', ret), ('bom', bom),
                                ('m4_summary', m4), ('wms_stock', wms_stock), ('dispatch', dispatch), ('transfer', transfer), ('wms_manual', wms_manual)):
                if paths[key]:
                    msg = check('plan' if key == 'plan_monday' else key, paths[key])
                    if msg: problems.append(f"**{upload.name}** {msg}")
            if problems:
                st.error("Please check the uploads:\n\n" + "\n\n".join("- " + p for p in problems))
                st.stop()
            try:
                out = os.path.join(tmp, f"DAILY_REPORT_{report_date:%d-%m-%Y}.xlsx")
                summary = generate(
                    template=paths['template'], out=out,
                    report_date=datetime.datetime.combine(report_date, datetime.time()),
                    bom=paths['bom'], plan=paths['plan'], ret=paths['ret'], floor=paths['floor'],
                    continent_file=paths['continent'], wms_manual=paths['wms_manual'],
                    m4=paths['m4_summary'], wms_stock=paths['wms_stock'], dispatch=paths['dispatch'],
                    contractor_file=paths['contractor'], plan_prev=paths['plan_monday'], exploded_bom=paths['exploded'], transfer=paths['transfer'], production=paths['production'], order_status=paths['order_status'])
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
