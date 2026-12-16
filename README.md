# Daily Report Generator (MDK CBE)

Streamlit app that builds the **DAILY REPORT** Excel workbook from the day's exports.
Data files are uploaded in the app — none are stored in this repository.

## Sheets produced

| Sheet | Built from |
|---|---|
| DAILY REPORT | Week-wise Planning report (plan vs actual, UOM from BOM, contractor; opens filtered to EXCESS > 0) |
| WMS VS M4 (+ hidden WMS VS M4 RAW) | M4 Stock Report Summary + WMS Stock Report + Warehouse Dispatch report, or a manual WMS_VS_M4_NEW file |
| BRAND CLOSE -NOT DONE | Combine CBE Material to return from Floor report (item category, sorted by category) |
| TBGS_CFC_CTN | Floor Stock report (TBGS_CFC / TBGS_CTN / PKT_CTN) + BOM cartons + continent master |
| TBGS-LOOSE | Floor Stock report |

Rules (report date = yesterday, WMS stock till yesterday + today's dispatches, etc.) are documented in the code (`mjr_daily_report/generator.py`).

## Using the app

1. **Template** – not needed: the layout and the hidden `CONTRACT MASTER` and `CONTINENT MASTER` sheets come from
   `mjr_daily_report/template/DAILY_REPORT_template.xlsx` (formats + masters, no stock data).
   Optionally upload a previous DAILY_REPORT to carry over master changes made in it.
2. Upload the daily files and the BOM Routing Grid.
3. Optional: upload a continent list (ITEM NAME, CONTINANT) to add/update continents, or a new
   MC Contractor master (MACHINE LINE, PACKER).
4. Click **Generate report** and download the workbook. Formulas are recalculated by Excel when the file is opened.

## Run locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

Command line:

```bash
python -m mjr_daily_report.generator [template=prev.xlsx] out=new.xlsx date=26-11-2026 bom=bom.xlsx plan=plan.xlsx [plan_monday=Monday_planning.xlsx] [exploded=Exploded_bom.xlsx] [transfer=Transaction_Report.xlsx] [production=Production_Register.xlsx] [orderstatus=OrderStatusRep.xlsx (Monday of the report week)] \
  ret=material_return.xlsx floor=floor_stock.xlsx m4=stock_summary.xlsx wmsstock=wms_stock.xlsx dispatch=dispatch.xlsx
```

## Deploy on Streamlit Community Cloud

New app → this repository → branch `main` → main file `app.py`.
