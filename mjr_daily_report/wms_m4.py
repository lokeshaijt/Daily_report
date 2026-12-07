"""Readers for the M4 Stock Report Summary and the WMS Stock Report (used for the WMS VS M4 sheet)."""
import openpyxl, datetime, collections

# Stock Report Summary has no item type per row; packing-material items that sit in the FG
# warehouse are recognised by the first word of their name (PRODUCT items never start with these).
PM_WORDS = {'ENV', 'CFC', 'CTN', 'TAG', 'TRAY', 'POUCH', 'LAMINATED', 'LABEL', 'STICKER', 'LINER', 'SLEEVE',
            'LEAFLET', 'INNER', 'POLY', 'BOPP', 'FILTER', 'DIVIDER', 'BLEND', 'BOX', 'SHRINK', 'TEAR', 'GUM'}
EXCLUDED = []
# WMS item codes booked under the wrong item -> (M4 item id, name)
WMS_ITEM_MAP = {603: (19190, 'INDUS 12/100 DC ENV TBGS(BLEND 786)')}


def map_wms_item(iid, name):
    return WMS_ITEM_MAP.get(int(iid), (int(iid), name))
# FG / PZ warehouses of both locations (MDK CBE and MDK CBE 2), as in the manual M4 lot data
FG_WH = ('WH-FG-MDKCBE', 'WH-FG-MDKCBE2')
PZ_WH = ('WH-PZ1-MDKCBE', 'WH-PZ1-MDKCBE2')
PZ_UOMS = {'CFC', 'BAG'}   # finished-goods units only (PZ also holds PM / loose stock)

def read_m4(path):
    ws = openpyxl.load_workbook(path, read_only=True).worksheets[0]
    fg, pz, names = collections.Counter(), collections.Counter(), {}
    hdr = None; wh = None; lot = False
    for r in ws.iter_rows(values_only=True):
        if hdr is None:
            if r and 'Warehouse_Name' in r and ('ItemId' in r or 'Item Id' in r):
                hdr = {k: i for i, k in enumerate(r) if k}
                lot = 'Lot_Code' in hdr          # lot-wise M4 Stock Report instead of the Stock Report Summary
                if lot: hdr.update({'ItemId': hdr['Item Id'], 'Qty Total': hdr['Qty']})
            continue
        if lot and r[hdr['Item_Type_Name']] != 'PRODUCT': continue
        if r[hdr['Warehouse_Name']]: wh = str(r[hdr['Warehouse_Name']]).strip()
        iid = r[hdr['ItemId']]
        if not isinstance(iid, (int, float)): continue
        q = r[hdr['Qty Total']] or 0
        nm = str(r[hdr['Item_Name']]).strip()
        if wh in FG_WH + PZ_WH and nm.split()[0].upper() in PM_WORDS:
            if wh in FG_WH: EXCLUDED.append((int(iid), nm, q))
            continue
        names.setdefault(int(iid), nm)
        uom = str(r[hdr['UOM_Name']]).strip().upper()
        if wh in FG_WH: fg[int(iid)] += q
        elif wh in PZ_WH and uom in PZ_UOMS: pz[int(iid)] += q
    return fg, pz, names

SKIPPED_RECEIPTS = []

def read_wms(path, max_date=None):
    # max_date: pallets received after this date (i.e. on the generation day) are not counted
    ws = openpyxl.load_workbook(path, read_only=True).worksheets[0]
    tot, names = collections.Counter(), {}
    rows = ws.iter_rows(values_only=True); h = {k: i for i, k in enumerate(next(rows)) if k}
    for r in rows:
        iid = r[h['item_code']]
        if not isinstance(iid, (int, float)): continue
        rd = r[h['receiving_date']] if 'receiving_date' in h else None
        if max_date is not None and isinstance(rd, datetime.datetime) and rd.date() > max_date.date():
            SKIPPED_RECEIPTS.append((int(iid), str(r[h['item_name']]).strip(), r[h['total_cfc']] or 0, rd)); continue
        iid, nm = map_wms_item(iid, str(r[h['item_name']]).strip())
        tot[iid] += r[h['total_cfc']] or 0
        names.setdefault(iid, nm)
    return tot, names


def read_transfer(path, report_date=None):
    """M4 Transaction Report -> {item id: WMS TRANSFER qty into the FG warehouse} (subtracted from M4 FG stock).
    report_date: the transfers must be from the days after the report date (e.g. 06-12 to 07-12 for a Saturday 05-12
    report generated on Monday); a report for another period is refused."""
    ws = openpyxl.load_workbook(path, read_only=True).worksheets[0]
    hdr = None; out = collections.Counter(); period = {}
    for r in ws.iter_rows(values_only=True):
        if hdr is None:
            if r and r[0] in ('From Date:', 'To Date:'): period[r[0]] = str(r[1]).strip()
            if r and 'Transaction Type' in r and 'Item Id' in r and 'Qty' in r: hdr = {k: i for i, k in enumerate(r) if k}
            continue
        if not r or not isinstance(r[hdr['Item Id']], (int, float)): continue
        if str(r[hdr['Transaction Type']] or '').strip().upper() != 'WMS TRANSFER': continue
        if 'To Warehouse' in hdr and str(r[hdr['To Warehouse']] or '').strip() not in FG_WH: continue
        out[int(r[hdr['Item Id']])] += r[hdr['Qty']] or 0
    if hdr is None:
        raise ValueError('Transaction Report: header row with Transaction Type / Item Id / Qty not found')
    if report_date is not None and period:
        try:
            fd, td = (datetime.datetime.strptime(period[k], '%d-%m-%Y').date() for k in ('From Date:', 'To Date:'))
        except (KeyError, ValueError):
            fd = td = None
        rd = report_date.date() if isinstance(report_date, datetime.datetime) else report_date
        if fd and (fd <= rd or td < fd):
            nxt = (rd + datetime.timedelta(days=1)).strftime('%d-%m-%Y')
            raise ValueError(f"Transaction Report is for {period['From Date:']} to {period['To Date:']}; for the {rd:%d-%m-%Y} report "
                             f"it must start after the report date (From {nxt} to today). Export it again.")
    return out


def reset():
    """clear per-run notes (module-level lists are reused across Streamlit runs)."""
    EXCLUDED.clear(); SKIPPED_RECEIPTS.clear()
