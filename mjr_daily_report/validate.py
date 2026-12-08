"""Recognise which export an uploaded workbook is, so a file put in the wrong upload box gets a clear message."""
import openpyxl

LABELS = {
    'template': 'previous DAILY REPORT (template)',
    'plan': 'Week-wise Planning report',
    'floor': 'Floor Stock report',
    'ret': 'Material to return from Floor report',
    'm4_summary': 'M4 Stock Report Summary',
    'wms_stock': 'WMS Stock Report',
    'dispatch': 'Warehouse Dispatch Based on Date report',
    'wms_manual': 'manual WMS_VS_M4_NEW file',
    'bom': 'BOM Routing Grid',
    'm4_lot': 'M4 lot-wise Stock Report',
    'transfer': 'M4 Transaction Report (WMS TRANSFER)',
    'production': 'M4 Production Register',
    'order_status': 'Order Status Report',
}


def _first_rows(ws, n=12):
    out = []
    for r in ws.iter_rows(max_row=n, values_only=True):
        out.append({str(v).strip().lower() for v in r if v not in (None, '')})
    return out


def identify(path):
    """-> one of LABELS keys, or None if not recognised."""
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
    except Exception:
        return None
    try:
        names = set(wb.sheetnames)
        if {'DAILY REPORT', 'TBGS_CFC_CTN'} <= names: return 'template'
        if 'Report For plan' in names: return 'plan'
        if any(n.strip().lower() == 'order status-by shipment date' for n in names): return 'order_status'
        if {'TBGS_CFC', 'TBGS_CTN', 'TBGS-LOOSE'} <= names and 'DAILY REPORT' not in names: return 'floor'
        if {'WMS VS M4', 'M4 DATA'} <= names or {'WMS VS M4', 'WMS DATA'} <= names: return 'wms_manual'
        if {'PM', 'BLEND'} <= names: return 'ret'
        rows = _first_rows(wb.worksheets[0])
        flat = set().union(*rows) if rows else set()
        if {'bom hdr item name', 'item_name'} <= flat: return 'bom'
        if {'work center', 'production qty', 'item name'} <= flat: return 'production'
        if {'transaction type', 'item id', 'qty'} <= flat: return 'transfer'
        if {'warehouse_name', 'itemid'} <= flat: return 'm4_summary'
        if {'lot_code', 'item id', 'warehouse_name'} <= flat: return 'm4_lot'
        if rows and {'pallet_no', 'dispatch_date'} <= rows[0]: return 'dispatch'
        if rows and {'item_code', 'total_cfc'} <= rows[0]: return 'wms_stock'
        return None
    finally:
        wb.close()


def check(expected, path):
    """-> None if the file matches the upload box, else a message for the user."""
    got = identify(path)
    if got == expected or (expected == 'm4_summary' and got == 'm4_lot'):   # lot-wise M4 stock works too
        return None
    if got is None:
        return f"doesn't look like a {LABELS[expected]} (headers/sheets not recognised)."
    return f"looks like a {LABELS[got]}, not a {LABELS[expected]}."
