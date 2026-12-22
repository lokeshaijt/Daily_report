"""Generate the full DAILY REPORT workbook from the day's input files.
Layout, CONTRACT MASTER and CONTINENT MASTER come from the bundled template/DAILY_REPORT_template.xlsx,
or from a previous DAILY_REPORT when one is given."""
import openpyxl, copy, sys, re, collections, datetime
from openpyxl.styles import PatternFill, Font, Border, Side, Alignment
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.worksheet.filters import SortState, SortCondition
from mjr_daily_report.formula_utils import shift_formula
from mjr_daily_report.sheet_utils import remove_groupings
from mjr_daily_report import wms_m4 as W
import os
DEFAULT_TEMPLATE = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'template', 'DAILY_REPORT_template.xlsx')

thin = Side(style='thin'); ALL = Border(left=thin, right=thin, top=thin, bottom=thin)
ORANGE = PatternFill('solid', fgColor='FFC000'); NAVY = '1F3864'

def clear_below(ws, first, ncol):
    for m in [m for m in ws.merged_cells.ranges if m.max_row >= first]: ws.unmerge_cells(str(m))
    for r in range(first, ws.max_row + 1):
        ws.row_dimensions[r].height = None; ws.row_dimensions[r].hidden = False
        for c in range(1, ncol + 1):
            cell = ws.cell(r, c); cell.value = None; cell.style = 'Normal'; cell.comment = None

# ---------------- BOM ----------------
def load_bom(path):
    bw = openpyxl.load_workbook(path, read_only=True)['Default']
    grp, fg2ctn, ctn2fg, qty = {}, collections.defaultdict(lambda: collections.defaultdict(set)), collections.defaultdict(set), collections.defaultdict(dict)
    for r in bw.iter_rows(min_row=7, values_only=True):
        if not r[3]: continue
        fg = r[3].strip()
        if r[6]: grp.setdefault(fg, r[6])
        if r[20] == 'PRODUCT' and r[24] == 'CTN' and r[25] == 'N':
            c = r[18].strip(); fg2ctn[fg][r[11]].add(c)
            if r[11] == 'Y': ctn2fg[c].add(fg); qty[fg][c] = r[23]
    return grp, fg2ctn, ctn2fg, qty

def num(v):
    # planning export sometimes stores numbers as text ('0')
    if isinstance(v, (int, float)): return v
    try: return float(str(v).replace(',', '').strip()) if v not in (None, '') else 0
    except ValueError: return 0

# ---------------- DAILY REPORT ----------------
def read_plan(plan_path):
    """'Report For plan' -> (week no, {(machine line, item): [booked week plan, produced]})."""
    pw = openpyxl.load_workbook(plan_path, data_only=True)['Report For plan']
    week = re.search(r'WEEK-(\d+)', str(pw['D1'].value)).group(1)
    cur, out = None, collections.OrderedDict()
    for r in pw.iter_rows(min_row=3, values_only=True):
        if r[0]: cur = r[0]
        if r[1] is None: continue
        k = (str(r[1]).strip(), str(cur).strip())
        v = out.setdefault(k, [0, 0]); v[0] += num(r[4]); v[1] += num(r[8])
    return week, out


def _add_monday_column(ws):
    """old layout ITEM..CONTRACTOR | TOTAL WEEK PLAN | PDN | EXCESS | SHORT | REMARK  ->
       insert MONDAY WEEK PLAN at E (TOTAL WEEK PLAN becomes TODAY WEEK PLAN)."""
    if str(ws.cell(7, 5).value or '').strip().upper().startswith('MONDAY'):
        return
    from openpyxl.utils import get_column_letter as L
    merges = [m for m in ws.merged_cells.ranges if m.max_row <= 7]
    for m in merges: ws.unmerge_cells(str(m))
    for r in range(1, 9):
        for c in range(10, 4, -1):                       # move E..I one column right
            src, dst = ws.cell(r, c - 1), ws.cell(r, c)
            dst.value = src.value; dst._style = copy.copy(src._style)
        ws.cell(r, 5).value = None
    widths = {c: ws.column_dimensions[L(c)].width for c in range(5, 10)}
    for c in range(5, 10): ws.column_dimensions[L(c + 1)].width = widths[c]
    ws.column_dimensions['E'].width = widths[5]
    for m in merges:
        ws.merge_cells(start_row=m.min_row, start_column=m.min_col, end_row=m.max_row,
                       end_column=m.max_col + 1 if m.max_col >= 5 else m.max_col)
    ws.cell(7, 5).value = 'MONDAY WEEK PLAN'; ws.cell(7, 6).value = 'TODAY WEEK PLAN'


def read_production(path, work_center='CFC FORMING'):
    """M4 Production Register -> ({item name: Production Qty} for the work center, (from date, to date), process dates)."""
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0]
    hdr = None; out = collections.Counter(); period = {}; dates = set()
    want = ' '.join(work_center.replace('-', ' ').upper().split())
    for r in ws.iter_rows(values_only=True):
        if hdr is None:
            if r and r[0] in ('From Date:', 'To Date:'): period[r[0]] = str(r[1]).strip()
            if r and 'Work Center' in r and 'Production Qty' in r and 'Item Name' in r: hdr = {k: i for i, k in enumerate(r) if k}
            continue
        if not r or not r[hdr['Item Name']]: continue
        if ' '.join(str(r[hdr['Work Center']] or '').replace('-', ' ').upper().split()) != want: continue
        out[_norm(r[hdr['Item Name']])] += num(r[hdr['Production Qty']])
        d = r[hdr['Process_Date']] if 'Process_Date' in hdr else None
        if isinstance(d, datetime.datetime): dates.add(d.date())
    if hdr is None: raise ValueError('Production Register: header row with Work Center / Item Name / Production Qty not found')
    return out, (period.get('From Date:'), period.get('To Date:')), dates


def _remove_monday_column(ws):
    """template has MONDAY WEEK PLAN at E but no Monday plan given -> drop it (TODAY WEEK PLAN moves to E)."""
    if not str(ws.cell(7, 5).value or '').strip().upper().startswith('MONDAY'):
        return
    from openpyxl.utils import get_column_letter as L
    merges = [m for m in ws.merged_cells.ranges if m.max_row <= 7]
    for m in merges: ws.unmerge_cells(str(m))
    for r in range(1, 9):
        for c in range(5, 10):                           # move F..J one column left
            src, dst = ws.cell(r, c + 1), ws.cell(r, c)
            dst.value = src.value; dst._style = copy.copy(src._style)
        ws.cell(r, 10).value = None
    for c in range(5, 10): ws.column_dimensions[L(c)].width = ws.column_dimensions[L(c + 1)].width
    for m in merges:
        if m.min_col == 5 and m.max_col == 5: continue
        ws.merge_cells(start_row=m.min_row, start_column=m.min_col if m.min_col <= 5 else m.min_col - 1,
                       end_row=m.max_row, end_column=m.max_col - 1 if m.max_col >= 5 else m.max_col)


def read_order_status(path):
    """Order Status Report, sheet 'Order Status-By shipment Date' -> ({item name: Pending Prod summed over its orders}, report date text)."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    sh = next((w for w in wb.worksheets if w.title.strip().lower() == 'order status-by shipment date'), None)
    if sh is None: raise ValueError("Order Status Report: sheet 'Order Status-By shipment Date' not found")
    hdr = None; out = collections.Counter(); title = None
    for r in sh.iter_rows(values_only=True):
        if hdr is None:
            for v in r or ():
                if isinstance(v, str) and 'order status' in v.lower() and not title: title = v.strip()
            if r and 'Prod Name' in r and 'Pending Prod' in r: hdr = {k: i for i, k in enumerate(r) if k}
            continue
        name = r[hdr['Prod Name']] if r and len(r) > hdr['Prod Name'] else None
        if not name or not str(name).strip(): continue
        out[_norm(name)] += num(r[hdr['Pending Prod']])
    wb.close()
    if hdr is None: raise ValueError('Order Status Report: header row with Prod Name / Pending Prod not found')
    m = re.search(r'(\d{2}-\d{2}-\d{4})', title or '')
    return out, (m.group(1) if m else None)


def _insert_pending_header(ws, col):
    """put PENDING PRODUCTION in header row 7 at col (REMARK moves one column right) and widen the title merges."""
    from openpyxl.utils import get_column_letter as L
    merges = [m for m in ws.merged_cells.ranges if m.max_row <= 7]
    for m in merges: ws.unmerge_cells(str(m))
    rem = ws.cell(7, col)
    ws.cell(7, col + 1).value = rem.value; ws.cell(7, col + 1)._style = copy.copy(rem._style)
    ws.column_dimensions[L(col + 1)].width = ws.column_dimensions[L(col)].width
    ws.cell(7, col).value = 'PENDING PRODUCTION'; ws.cell(7, col)._style = copy.copy(ws.cell(7, col - 1)._style)
    ws.column_dimensions[L(col)].width = max(ws.column_dimensions[L(col - 1)].width or 12, 14)
    for m in merges:
        ws.merge_cells(start_row=m.min_row, start_column=m.min_col, end_row=m.max_row,
                       end_column=m.max_col + 1 if m.max_col >= col - 1 else m.max_col)


def daily_report(wb, plan_path, grp, report_date, plan_prev=None, production=None, order_status=None):
    """plan_prev: Monday's (start of week) planning report -> MONDAY WEEK PLAN column; EXCESS/SHORT are against it."""
    ws = wb['DAILY REPORT']
    week, cur = read_plan(plan_path)
    monday = bool(plan_prev)                           # MONDAY WEEK PLAN column only when Monday's plan is given
    prev = {}
    if plan_prev:
        pweek, prev = read_plan(plan_prev)
        if pweek != week:
            raise ValueError(f'Monday planning report is for WEEK-{pweek} but today\'s planning report is WEEK-{week}. '
                             f'Upload the planning report of the Monday of WEEK-{week}.')
    if monday: _add_monday_column(ws)
    else: _remove_monday_column(ws)
    prod_info = None
    if production:
        # PDN from the Production Register (CFC FORMING); the register has no machine line, so one row per item:
        # plans of all its machine lines added up, the lines listed together
        pq, period, pdates = read_production(production)
        items = collections.OrderedDict()
        for src, idx in ((cur, 0), (prev, 1)):
            for (line, item), v in src.items():
                it = items.setdefault(_norm(item), {'name': item, 'lines': [], 'p': 0, 'mp': 0})
                if v[0] and line not in it['lines']: it['lines'].append(line)
                it['p' if idx == 0 else 'mp'] += v[0]
        names = {}
        for r in openpyxl.load_workbook(production, read_only=True, data_only=True).worksheets[0].iter_rows(values_only=True):
            if r and len(r) > 7 and r[7]: names.setdefault(_norm(r[7]), str(r[7]).strip())
        for k in pq:
            if k not in items: items[k] = {'name': names.get(k, k), 'lines': [], 'p': 0, 'mp': 0}
        rows = []
        for k, it in items.items():
            a = pq.get(k, 0); mp = it['mp'] if plan_prev else it['p']
            if it['p'] or mp or a:
                rows.append((it['name'], ', '.join(sorted(it['lines'])), it['p'], a, mp))
        prod_info = {'production register period': period, 'production dates': sorted(str(d) for d in pdates),
                     'CFC FORMING qty': round(sum(pq.values())), 'produced items not in plan': sorted(it['name'] for k, it in items.items() if not it['p'] and not it['mp'] and pq.get(k))}
    else:
        keys = [k for k, v in cur.items() if v[0] or v[1]] + [k for k, v in prev.items() if v[0] and k not in cur]
        rows = []
        for k in keys:
            p, a = cur.get(k, [0, 0]); mp = prev.get(k, [0, 0])[0] if plan_prev else p
            rows.append((k[1], k[0], p, a, mp))
    # items with no planning qty (today's plan, or Monday's when given) are left out
    dropped = sorted({r[0] for r in rows if not (r[2] or (plan_prev and r[4]))})
    rows = [r for r in rows if r[2] or (plan_prev and r[4])]
    rows.sort(key=lambda x: (x[1] or '~', x[0]))
    cmaster = {str(r[0]).strip(): r[1] for r in wb['CONTRACT MASTER'].iter_rows(min_row=2, values_only=True) if r[0]}
    # ---- layout (user's format from 12/2026): title rows 1-4, header row 5, data from row 6
    # columns: ITEM | UOM | MACHINE LINE | CONTRACTOR | [PENDING PRODUCTION] | [MONDAY WEEK PLAN] | TODAY WEEK PLAN |
    #          PDN ACHIEVED | EXCESS | SHORT | REMARK
    from openpyxl.utils import get_column_letter as L
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    pend = None
    if order_status: pend, os_date = read_order_status(order_status)
    heads = ['ITEM NAME', 'UOM', 'MACHINE LINE', 'CONTRACTOR', 'PENDING PRODUCTION'] + \
            (['MONDAY WEEK PLAN'] if monday else []) + ['TODAY WEEK PLAN', 'PDN ACHIEVED', 'EXCESS', 'SHORT', 'REMARK']
    ncol = len(heads); col = {h: i + 1 for i, h in enumerate(heads)}
    PLAN = L(col['MONDAY WEEK PLAN' if monday else 'TODAY WEEK PLAN']); PDN = L(col['PDN ACHIEVED'])
    exc_col = col['EXCESS']
    cf = [rule for rng in ws.conditional_formatting for rule in rng.rules]
    for m in list(ws.merged_cells.ranges): ws.unmerge_cells(str(m))
    clear_below(ws, 1, 16)
    ws.freeze_panes = None
    navy, orange, blue, light = '1F3864', 'C55A11', '2F5597', 'D9E1F2'
    thin = Side(style='thin'); box = Border(left=thin, right=thin, top=thin, bottom=thin)
    def band(r, text, fill, size, h):
        ws.merge_cells(start_row=r, start_column=1, end_row=r + (1 if r == 1 else 0), end_column=ncol)
        c = ws.cell(r, 1, text); c.font = Font(name='Calibri', size=size, bold=True, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor=fill); c.alignment = Alignment(horizontal='center', vertical='center')
        if h: ws.row_dimensions[r].height = h
    band(1, 'Madhu Jayanti Intl. Pvt. Ltd.', navy, 18, None)
    band(3, f'DAILY REPORT - Week {week} - {report_date:%d/%m/%Y}(SHIFT A&B)', orange, 14, 18)
    band(4, 'PLAN VS ACTUAL (EXCESS OR SHORT PRODUCTION)', blue, 12, 15.6)
    for c in range(2, ncol + 1):
        for r in (1, 2, 3, 4): ws.cell(r, c).fill = PatternFill('solid', fgColor={1: navy, 2: navy, 3: orange, 4: blue}[r])
    ws.cell(2, 1).fill = PatternFill('solid', fgColor=navy)
    ws.row_dimensions[5].height = 30
    for h, c in col.items():
        x = ws.cell(5, c, h); x.font = Font(name='Calibri', size=11, bold=True, color=navy)
        x.fill = PatternFill('solid', fgColor=light); x.border = box
        x.alignment = Alignment(horizontal='left', vertical='bottom', wrap_text=True)
    widths = {'ITEM NAME': 71, 'UOM': 15.7, 'MACHINE LINE': 23.1, 'CONTRACTOR': 16.4, 'PENDING PRODUCTION': 16.4,
              'MONDAY WEEK PLAN': 14.6, 'TODAY WEEK PLAN': 14.6, 'PDN ACHIEVED': 16.9, 'EXCESS': 13.3, 'SHORT': 9.9, 'REMARK': 45.3}
    for c in range(1, 17): ws.column_dimensions[L(c)].hidden = False
    for h, c in col.items(): ws.column_dimensions[L(c)].width = widths[h]
    for c in range(ncol + 1, 17): ws.column_dimensions[L(c)].width = 9
    NUM = '_ * #,##0_ ;_ * \\-#,##0_ ;_ * "-"??_ ;_ @_ '
    BOLD = {'ITEM NAME', 'UOM', 'MACHINE LINE', 'TODAY WEEK PLAN', 'PDN ACHIEVED'}
    LABEL = {'TBGS-CFC': 'CFC', 'TBGS-CTN': 'CTN', 'TBGS-LOOSE': 'TBGS-LOOSE'}
    F0 = 6
    for i, (item, line, p, a, mp) in enumerate(rows):
        n = F0 + i; g = grp.get(item)
        contr = f'=IFERROR(VLOOKUP(C{n},\'CONTRACT MASTER\'!A:B,2,0),"")'
        if ', ' in (line or ''):                       # several machine lines in one row: list their contractors
            contr = ', '.join(dict.fromkeys(str(cmaster[l]) for l in line.split(', ') if cmaster.get(l))) or None
        v = {'ITEM NAME': item, 'UOM': LABEL.get(g, g), 'MACHINE LINE': line, 'CONTRACTOR': contr,
             'PENDING PRODUCTION': pend.get(_norm(item), 0) if pend is not None else None, 'MONDAY WEEK PLAN': mp,
             'TODAY WEEK PLAN': p, 'PDN ACHIEVED': a,
             'EXCESS': f'=IF({PLAN}{n}<{PDN}{n},{PDN}{n}-{PLAN}{n},0)', 'SHORT': f'=IF({PLAN}{n}<{PDN}{n},0,{PLAN}{n}-{PDN}{n})', 'REMARK': None}
        for h, c in col.items():
            x = ws.cell(n, c, v[h]); x.border = box
            x.font = Font(name='Calibri', size=11, bold=h in BOLD)
            if c > 4 and h != 'REMARK': x.number_format = NUM
    last = F0 - 1 + len(rows)
    ws.auto_filter.ref = f'A5:{L(ncol)}{last}'; ws.auto_filter.filterColumn = []; ws.auto_filter.sortState = None
    # open the report filtered to items with EXCESS production only
    from openpyxl.worksheet.filters import FilterColumn, CustomFilters, CustomFilter
    ws.auto_filter.filterColumn.append(FilterColumn(colId=exc_col - 1, customFilters=CustomFilters(customFilter=[CustomFilter(operator='greaterThan', val='0')])))
    excess_rows = 0
    for i, (item, line, p, a, mp) in enumerate(rows):
        hide = not (a > mp); ws.row_dimensions[F0 + i].hidden = hide; excess_rows += (not hide)
    ws.conditional_formatting = ConditionalFormattingList()
    for rule in cf: ws.conditional_formatting.add(f'{L(exc_col + 1)}{F0}:{L(exc_col + 1)}{last}', rule)
    ws.freeze_panes = f'A{F0}'
    ws.print_area = f'A1:{L(ncol)}{last}'               # nothing below the plan vs actual table
    missing = sorted({l for _, line, *_ in rows for l in (line or '').split(', ') if l and l not in cmaster})
    info = {'week': week, 'plan rows': len(rows), 'excess rows shown': excess_rows, 'no contractor': missing,
            'no UOM': [it for it, *_ in rows if it not in grp]}
    info['_items'] = [r[0] for r in rows]
    if prod_info: info.update(prod_info)
    info['left out (no planning qty)'] = dropped
    if pend is not None:
        info['order status date'] = os_date
        # rule (12/2026): PENDING PRODUCTION is frozen at the Monday Order Status Report of the report week
        wk_mon = report_date - datetime.timedelta(days=report_date.weekday())
        # (if there is no Monday report, the first one of the week is used, e.g. 22-12-2026 for week 52)
        try: od = datetime.datetime.strptime(os_date or '', '%d-%m-%Y').date()
        except ValueError: od = None
        wm = wk_mon.date() if isinstance(wk_mon, datetime.datetime) else wk_mon
        if od is None or not (wm <= od <= wm + datetime.timedelta(days=6)):
            info['WARNING order status'] = f'not from the report week ({wm:%d-%m-%Y} ..) - upload the Monday (or first) Order Status Report of that week'
        elif od != wm:
            info['order status note'] = f'not Monday - first Order Status Report of the week ({os_date}) used'
        info['PENDING PRODUCTION total'] = round(sum(pend.get(_norm(r[0]), 0) for r in rows))
        info['items not in Order Status (pending 0)'] = len([r for r in rows if _norm(r[0]) not in pend])
    if plan_prev:
        info['items only in Monday plan'] = sum(1 for r in rows if r[4] and not r[2]) if production else sum(1 for k in keys if k not in cur)
    return info

# ---------------- WMS VS M4 + RAW ----------------
def read_dispatch(path):
    ws = openpyxl.load_workbook(path, read_only=True).worksheets[0]
    rows = ws.iter_rows(values_only=True); h = {k: i for i, k in enumerate(next(rows)) if k}
    tot, names, pallets = collections.Counter(), {}, set()
    for r in rows:
        iid = r[h['item_code']]
        if not isinstance(iid, (int, float)): continue
        iid, nm = W.map_wms_item(iid, str(r[h['item_name']]).strip())
        tot[iid] += num(r[h['CFC']]); names.setdefault(iid, nm); pallets.add(r[h['pallet_no']])
    return tot, names, pallets

def wms_vs_m4(wb, manual_path, report_date, m4=None, wmsstock=None, dispatch=None, transfer=None):
    raw = []; info = {}
    if manual_path:
        src = openpyxl.load_workbook(manual_path, data_only=True)['WMS VS M4']
        for r in src.iter_rows(min_row=3, values_only=True):
            if r[0] is None: continue
            c, d, f = (r[2] or 0), (r[3] or 0), (r[5] or 0)
            raw.append([r[0], r[1], c, d, c - d, f])
    else:
        fg, pz, n1 = W.read_m4(m4); wms, n2 = W.read_wms(wmsstock, max_date=report_date)
        if transfer:                                   # WMS TRANSFER (PZ -> FG) of the generation day comes off M4 FG stock
            tq = W.read_transfer(transfer, report_date)
            for i, q in tq.items(): fg[i] -= q
            info['WMS TRANSFER subtracted from M4 (CFC)'] = sum(tq.values()); info['WMS TRANSFER items'] = len(tq)
        skipped = collections.Counter(); [skipped.update({x[1]: x[2]}) for x in W.SKIPPED_RECEIPTS]
        info['WMS receipts after report date excluded (CFC)'] = sum(skipped.values()); info['excluded by item'] = dict(skipped)
        dsp, n3, dpal = read_dispatch(dispatch) if dispatch else (collections.Counter(), {}, set())
        stockpal = {r[4] for r in openpyxl.load_workbook(wmsstock, read_only=True).worksheets[0].iter_rows(min_row=2, values_only=True)}
        info['dispatch CFC added'] = sum(dsp.values()); info['dispatch pallets already in stock'] = len(dpal & stockpal)
        info['PM excluded from FG'] = list(W.EXCLUDED)
        for i in sorted(set(fg) | set(wms) | set(pz) | set(dsp)):
            c, d, f = fg.get(i, 0), wms.get(i, 0) + dsp.get(i, 0), pz.get(i, 0)
            raw.append([i, n1.get(i) or n2.get(i) or n3.get(i), c, d, c - d, f])
    ws = wb['WMS VS M4']
    if 'WMS VS M4 RAW' in wb.sheetnames: del wb['WMS VS M4 RAW']
    tmpl = [copy.copy(ws.cell(3, c)._style) for c in range(1, 10)]; h3 = ws.row_dimensions[3].height
    cf = [(str(r.sqref), rule) for r in ws.conditional_formatting for rule in r.rules]
    ws.delete_rows(3, ws.max_row)
    rs = wb.copy_worksheet(ws); rs.title = 'WMS VS M4 RAW'
    def fill(sh, rows):
        for k, r in enumerate(rows, 3):
            vals = [r[0], r[1], r[2], r[3], f'=C{k}-D{k}', r[5], f'=IF((E{k}+F{k})<0,(E{k}+F{k}),0)', None, None]
            for c, v in enumerate(vals, 1):
                cell = sh.cell(k, c, v); cell._style = copy.copy(tmpl[c - 1])
            sh.row_dimensions[k].height = h3
        last = 2 + len(rows)
        sh.auto_filter.ref = f'A2:I{last}'; sh.auto_filter.filterColumn = []
        sh.conditional_formatting = ConditionalFormattingList()
        for sq, rule in cf:
            col, start = sq[0], sq.split(':')[0][1:]
            sh.conditional_formatting.add(f'{col}{start}:{col}{last}', rule)
        for col in 'CDE': sh[f'{col}1'] = f'=SUBTOTAL(9,{col}3:{col}{last})'
        sh['A1'] = report_date; sh['A1'].number_format = 'dd-mm-yyyy'
    shown = sorted([r for r in raw if r[4] != 0], key=lambda r: r[4])
    fill(ws, shown); fill(rs, raw); rs.sheet_state = 'hidden'
    # filter WMS VS M4 on pdn entry qty (col G) < 0; rows outside the filter are hidden
    from openpyxl.worksheet.filters import FilterColumn, CustomFilters, CustomFilter
    ws.auto_filter.filterColumn.append(FilterColumn(colId=6, customFilters=CustomFilters(customFilter=[CustomFilter(operator='lessThan', val='0')])))
    for k, r in enumerate(shown, 3):
        if r[4] + r[5] >= 0: ws.row_dimensions[k].hidden = True
    info['pdn entry qty < 0 (visible)'] = sum(r[4] + r[5] < 0 for r in shown)
    wb.move_sheet(rs, offset=wb.sheetnames.index('WMS VS M4') - wb.sheetnames.index('WMS VS M4 RAW') + 1)
    return {**info, 'raw items': len(raw), 'shown': len(shown), 'M4<WMS': sum(r[4] < 0 for r in shown), 'M4>WMS': sum(r[4] > 0 for r in shown)}

# ---------------- BRAND CLOSE -NOT DONE ----------------
def _norm(x):
    return ' '.join(str(x).replace('\xa0', ' ').split()).upper()


def load_exploded(path):
    """Exploded BOM workbook -> {FG name: {component names}} (sheet 'Exploded BOM' + 'Blend Name')."""
    wb = openpyxl.load_workbook(path, read_only=True)
    comp = collections.defaultdict(set)
    for sheet, first in (('Exploded BOM', 3), ('Blend Name', 2)):
        if sheet not in wb.sheetnames: continue
        for r in wb[sheet].iter_rows(min_row=first, values_only=True):
            if len(r) > 3 and r[1] and r[3] and _norm(r[1]) not in ('FG NAME',):
                comp[_norm(r[1])].add(_norm(r[3]))
    if not comp: raise ValueError('Exploded BOM: no FG Name / Item Name rows found')
    for fg, parts in EXTRA_EXPLODED.items():          # FGs missing from the Exploded BOM export, given by the user
        comp[_norm(fg)] |= {_norm(p) for p in parts}
    return comp


# BOM lines for FGs not yet in the Exploded BOM export (from the user, 12-2026); merged into the uploaded file
EXTRA_EXPLODED = {
    'BLUE DIAMOND 12/100 DC ENV TBGS WITH SHOPPING BAG': [
        'CTN BLUE DIAMOND 100 DC ENV TBGS', 'CFC BLUE DIAMOND 12/100 DC ENV TBGS', 'BOPP GUM TAPE 2 INCH - 650 MTS',
        'SHOPPING BAG BLUE DIAMOND'],
    'GV HIBISCUS 24/25 DC ENV TBGS': [
        'CFC GV HIBISCUS 24/25 DC ENV TBGS', 'CTN GV HIBISCUS 25 DC ENV TBGS', 'ENV GV HIBISCUS DC ENV TBGS',
        'BLEND HIBISCUS BLACK TEA TB', 'BOPP GUM TAPE 2 INCH - 650 MTS', 'BOPP FILM 190 MM',
        'STRETCH CLING FILM 20 INCH (500 MM)', 'FILTER PAPER 94 MM', 'THREAD FOR TEABAG', 'ALUMINIUM WIRE'],
    'INDUS COCKTAIL 24/25 DC ENV TBGS': [
        'CFC INDUS COCKTAIL 24/25 DC ENV TBGS', 'CTN INDUS COCKTAIL 25 DC ENV TBGS', 'ENV INDUS COCKTAIL DC TBGS',
        'BLEND BLACK TEA COCKTAIL TBC', 'BOPP GUM TAPE 2 INCH - 650 MTS', 'BOPP FILM 190 MM',
        'STRETCH CLING FILM 20 INCH (500 MM)', 'FILTER PAPER 94 MM', 'THREAD FOR TEABAG', 'ALUMINIUM WIRE'],
}


def materials_used(comp, fgs):
    """all components (exploding sub-assemblies) used by the given FG names."""
    out, todo = set(), [_norm(f) for f in fgs]
    while todo:
        for c in comp.get(todo.pop(), ()):
            if c not in out: out.add(c); todo.append(c)
    return out


def brand_close(wb, ret_path, used=None):
    """used: names of raw materials used by week-plan FGs (from the Exploded BOM) -> left out of the sheet."""
    ws = wb['BRAND CLOSE -NOT DONE']
    if not ret_path:                                   # Material to return file not given: empty sheet with a note
        clear_below(ws, 3, 9); ws.auto_filter.ref = 'A2:H3'
        ws.cell(3, 4, 'Material to return from Floor Report not uploaded - sheet not updated').font = Font(bold=True, color='C00000')
        return {'PM+blend rows': 0, 'note': 'no Material to return file'}
    s = openpyxl.load_workbook(ret_path, data_only=True)
    # columns: A item id, B item type, C item category, D item name, E UOM, F ageing, G stock qty, H remarks
    rows, removed = [], []
    for name in ('PM', 'BLEND'):
        for r in s[name].iter_rows(min_row=2, max_col=7, values_only=True):
            if not (r[0] or r[1]): continue
            iid, typ, nm, uom, age, qty = r[1:7]
            cat = str(nm).split()[0].upper() if typ == 'PM-SPECIFIC' and nm else typ
            if used is not None and _norm(nm) in used:
                removed.append(nm); continue
            rows.append([iid, typ, cat, nm, uom, age, qty, None])
    # category order: CFC, CTN, ENV, TAG, other PM-SPECIFIC words, PM-GENERIC, PROMO, BLENDB, BLENDS, others
    spec = sorted({r[2] for r in rows if r[1] == 'PM-SPECIFIC'} - {'CFC', 'CTN', 'ENV', 'TAG'})
    order = ['CFC', 'CTN', 'ENV', 'TAG'] + spec + ['PM-GENERIC', 'PROMO', 'BLENDB', 'BLENDS']
    order += sorted({r[2] for r in rows} - set(order), key=str)
    rows.sort(key=lambda r: (order.index(r[2]), -(r[5] or 0), str(r[3])))
    style = [copy.copy(ws.cell(3, c)._style) for c in range(1, 9)]; h = ws.row_dimensions[3].height
    clear_below(ws, 3, 9)
    for i, r in enumerate(rows, 3):
        for c, v in enumerate(r, 1):
            cell = ws.cell(i, c, v); cell._style = copy.copy(style[c - 1])
        ws.row_dimensions[i].height = h
    last = 2 + len(rows)
    ws.auto_filter.ref = f'A2:H{last}'; ws.auto_filter.filterColumn = []
    ws.auto_filter.sortState = SortState(ref=f'A3:H{last}', sortCondition=[SortCondition(ref=f'C3:C{last}', descending=False)])
    cats = list(dict.fromkeys(r[2] for r in rows))
    # (item category total table removed at user's request)
    info = {'PM+blend rows': len(rows), 'categories': cats}
    if used is not None: info['removed (used by week-plan FGs)'] = removed
    return info

# ---------------- TBGS_CFC_CTN ----------------
def cfc_ctn(wb, floor_path, bom, cmaster):
    grp, fg2ctn, ctn2fg, qty = bom
    fs = openpyxl.load_workbook(floor_path, data_only=True)
    cfc = [list(r[1:13]) for r in fs['TBGS_CFC'].iter_rows(min_row=2, max_col=13, values_only=True) if r[1]]
    ctn = {}
    for s in ('TBGS_CTN', 'PKT_CTN'):
        if s not in fs.sheetnames: continue           # PKT_CTN is sometimes left out of the floor report
        for r in fs[s].iter_rows(min_row=2, max_col=8, values_only=True):
            if r[1]: ctn[str(r[1]).strip()] = r
    def ctns_for(fg):
        d = fg2ctn.get(fg, {}); names = d.get('Y') or (set().union(*d.values()) if d else set())
        return sorted(n for n in names if n in ctn)
    hits = [ctns_for(str(r[0]).strip()) for r in cfc]
    parent = list(range(len(cfc)))
    def find(i):
        while parent[i] != i: parent[i] = parent[parent[i]]; i = parent[i]
        return i
    first = {}
    for i, hs in enumerate(hits):
        for h in hs:
            if h in first: parent[find(i)] = find(first[h])
            else: first[h] = i
    comp = collections.defaultdict(list)
    for i in range(len(cfc)): comp[find(i)].append(i)
    blocks = [{'rows': [cfc[i] for i in idx], 'ctns': sorted({h for i in idx for h in hits[i]}), 'cfc': True} for idx in comp.values()]
    extra = [n for n in ctn if n not in first]
    cand = {n: sorted(f for f in ctn2fg.get(n, []) if f != 'FG TEA SAMPLES') for n in extra}
    single = {cand[n][0] for n in extra if len(cand[n]) == 1}
    eg = collections.OrderedDict()
    for n in extra:
        c = cand[n]
        if len(c) > 1 and len(set(c) & single) == 1: c = sorted(set(c) & single)
        eg.setdefault(tuple(c) if c else (n,), []).append(n)
    for fgs, cs in eg.items():
        blocks.append({'rows': [[f] + [None] * 11 for f in fgs], 'ctns': cs, 'cfc': False})
    # continent: user-supplied master first, then the floor report's own value
    unknown = []; dropped = []
    for b in blocks:
        for r in b['rows']:
            key = ' '.join(str(r[0]).split()).upper()
            if key in cmaster: r[1] = cmaster[key]
            elif not r[1]: unknown.append(r[0])
        # carton-only groups: keep only FGs that have orders (are in the continent master)
        if not b['cfc']:
            keep = [r for r in b['rows'] if ' '.join(str(r[0]).split()).upper() in cmaster]
            if keep:
                dropped.extend(r[0] for r in b['rows'] if r not in keep); b['rows'] = keep
        b['rows'].sort(key=lambda r: (r[1] or '~', str(r[0]).strip()))
        b['cont'] = next((r[1] for r in b['rows'] if r[1]), None)
    blocks.sort(key=lambda b: (b['cont'] or '~', str(b['rows'][0][0]).strip()))
    ws = wb['TBGS_CFC_CTN']
    # layout: A item, B continent, C stock CFC, D cases/pallet, E =C-D, F,G,H hidden, I days since production,
    #         J CTN name (one row per carton in the FG's BOM), K stock qty CTN, L days stock available (CTN)
    tr = next((r for r in range(3, ws.max_row + 1) if isinstance(ws.cell(r, 5).value, str) and ws.cell(r, 11).value is not None), 3)
    style = [copy.copy(ws.cell(tr, c)._style) for c in range(1, 13)]
    clear_below(ws, 3, 14)
    ACC0 = '_ * #,##0_ ;_ * \\-#,##0_ ;_ * "-"??_ ;_ @_ '
    def bom_ctns(fg):
        d = fg2ctn.get(str(fg).strip(), {}); names = d.get('Y') or (set().union(*d.values()) if d else set())
        return sorted(names)
    n = 3; multi = []
    for b in blocks:
        bstart = n; ctn_rows = []
        for r in b['rows']:
            cl = bom_ctns(r[0])
            if not cl: cl = [None]
            if len(cl) > 1: multi.append((r[0], len(cl)))
            fstart = n
            vals = list(r[:2]) + list(r[5:12])                       # A..I
            vals = [round(v) if isinstance(v, float) else v for v in vals]
            vals[4] = f'=(C{n}-D{n})' if (b['cfc'] and r[6] is not None) else None
            for k, c in enumerate(cl):
                for col in range(1, 13):
                    cell = ws.cell(n, col); cell._style = copy.copy(style[col - 1])
                if k == 0:
                    for col, v in enumerate(vals, 1): ws.cell(n, col).value = v
                ws.cell(n, 10).value = c
                ws.cell(n, 10).alignment = copy.copy(ws.cell(n, 1).alignment)
                if c in ctn:
                    ws.cell(n, 11).value = round(ctn[c][3]); ws.cell(n, 12).value = ctn[c][7]
                ws.cell(n, 11).number_format = ACC0
                ctn_rows.append((n, c)); n += 1
            if n - 1 > fstart:                                        # merge FG cells across its carton rows
                for col in range(1, 10):
                    ws.merge_cells(start_row=fstart, start_column=col, end_row=n - 1, end_column=col)
                    ws.cell(fstart, col).alignment = Alignment(horizontal=ws.cell(fstart, col).alignment.horizontal, vertical='center', wrap_text=col == 1)
        # a carton shared by consecutive FG rows: show it once (merge name, stock, days)
        i = 0
        while i < len(ctn_rows):
            j = i
            while j + 1 < len(ctn_rows) and ctn_rows[j + 1][1] == ctn_rows[i][1] and ctn_rows[i][1] is not None: j += 1
            if j > i:
                r1, r2 = ctn_rows[i][0], ctn_rows[j][0]
                for col in (10, 11, 12):
                    for rr in range(r1 + 1, r2 + 1): ws.cell(rr, col).value = None
                    ws.merge_cells(start_row=r1, start_column=col, end_row=r2, end_column=col)
                    ws.cell(r1, col).alignment = Alignment(horizontal=ws.cell(r1, col).alignment.horizontal, vertical='center')
            i = j + 1
    last = n - 1
    ws.auto_filter.ref = f'A2:L{last}'; ws.auto_filter.filterColumn = []; ws.auto_filter.sortState = None
    unknown = [u for u in unknown if u not in dropped]
    return {'dropped (no orders)': dropped, 'no continent': unknown, 'rows': last - 2, 'CFC items': len(cfc), 'with CTN stock': sum(1 for h in hits if h), 'CTN-only rows': sum(len(b['rows']) for b in blocks if not b['cfc']), 'FGs with >1 CTN': multi}

# ---------------- TBGS-LOOSE ----------------
def loose(wb, floor_path):
    ws = wb['TBGS-LOOSE ']; src = openpyxl.load_workbook(floor_path)['TBGS-LOOSE']
    from openpyxl.cell.cell import MergedCell
    n = 0
    for row in src.iter_rows(min_row=1, max_row=src.max_row, min_col=2, max_col=src.max_column):
        for c in row:
            t = ws.cell(c.row, c.column - 1)
            if isinstance(t, MergedCell): continue
            v = c.value
            if isinstance(v, str) and v.startswith('='): v = shift_formula(v)
            if t.value != v: t.value = v; n += 1
    # column widths / row heights as in the user's corrected DAILY_REPORT_07-12-2026_1 (E stays hidden)
    LOOSE_WIDTHS = {'A': 15.44, 'B': 55.22, 'C': 5.33, 'D': 11.55, 'E': 15, 'F': 10.55, 'G': 10.11, 'H': 11.55, 'I': 7.66,
                    'J': 9.55, 'K': 9.22, 'L': 8.0, 'M': 8.44, 'N': 7.89, 'O': 10.22, 'P': 10.33, 'Q': 14.22, 'R': 8.89}
    for col, w in LOOSE_WIDTHS.items(): ws.column_dimensions[col].width = w
    ws.column_dimensions['E'].hidden = True
    ws.row_dimensions[1].height = None
    ws.row_dimensions[2].height = 45.6
    last = max([r for r in range(3, ws.max_row + 1) if ws.cell(r, 2).value] or [2])
    for r in range(3, last + 1):
        c = ws.cell(r, 2)
        c.alignment = Alignment(horizontal=c.alignment.horizontal, vertical='center', wrap_text=True)
        ws.row_dimensions[r].height = 15
    return {'cells updated': n}


# ---------------- CONTINENT MASTER (hidden sheet inside the report) ----------------
def ckey(name): return ' '.join(str(name).replace('\xa0', ' ').split()).upper()

def read_continent_file(path):
    """ITEM NAME -> CONTINENT from an uploaded .xlsx (first two columns) or tab/comma separated text file."""
    out = {}
    if str(path).lower().endswith(('.xlsx', '.xlsm')):
        ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
        rows = ws.iter_rows(values_only=True)
    else:
        rows = (re.split(r'\t|,', line.rstrip('\n'), maxsplit=1) for line in open(path, encoding='utf-8-sig'))
    for r in rows:
        if not r or len(r) < 2 or not r[0] or not r[1]: continue
        if str(r[0]).strip().upper() == 'ITEM NAME': continue
        out[str(r[0]).strip()] = str(r[1]).strip()
    return out

def continent_master(wb, extra=None):
    """read the hidden CONTINENT MASTER sheet, merge `extra` (dict) into it, write it back, return lookup dict."""
    names = {}
    if 'CONTINENT MASTER' in wb.sheetnames:
        for r in wb['CONTINENT MASTER'].iter_rows(min_row=2, values_only=True):
            if r and r[0] and r[1]: names[ckey(r[0])] = (str(r[0]).strip(), str(r[1]).strip())
        del wb['CONTINENT MASTER']
    for k, v in (extra or {}).items(): names[ckey(k)] = (k, v)
    ws = wb.create_sheet('CONTINENT MASTER'); ws.sheet_state = 'hidden'
    ws.append(['ITEM NAME', 'CONTINANT'])
    for k in sorted(names, key=lambda k: (names[k][1], k)): ws.append(list(names[k]))
    ws.column_dimensions['A'].width = 70; ws.column_dimensions['B'].width = 16
    return {k: v[1] for k, v in names.items()}

def update_contract_master(wb, mc_path):
    """rebuild the hidden CONTRACT MASTER sheet (MACHINE LINE -> PACKER) from an MC Contractor master file."""
    ws = openpyxl.load_workbook(mc_path, data_only=True).worksheets[0]
    cm = {}
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r and r[0] and str(r[0]).strip() not in cm: cm[str(r[0]).strip()] = r[1]
    # the planning report uses short names for two FFS lines
    for a, src in {'FFS POUCH': 'Pearl Pack-FFS POUCH', 'FFS POUCH - 13G- 40G': 'Shubam-FFS POUCH - 13G- 40G'}.items():
        if src in cm: cm.setdefault(a, cm[src])
    cs = wb['CONTRACT MASTER']
    cs.delete_rows(2, cs.max_row)
    for i, (k, v) in enumerate(cm.items(), 2): cs.cell(i, 1, k); cs.cell(i, 2, v)
    return len(cm)

def generate(template, out, report_date, bom, plan, ret, floor, continent_file=None,
             wms_manual=None, m4=None, wms_stock=None, dispatch=None, contractor_file=None, plan_prev=None, exploded_bom=None, transfer=None, production=None, order_status=None):
    """Build the daily report workbook. Either `wms_manual` (WMS_VS_M4_NEW file) or `m4` + `wms_stock` (+ `dispatch`) is required.
    Returns a dict with a short summary per sheet."""
    if not wms_manual and not (m4 and wms_stock):
        raise ValueError('Give either the manual WMS VS M4 file, or the M4 Stock Report Summary + WMS Stock Report.')
    W.reset()
    wb = openpyxl.load_workbook(template or DEFAULT_TEMPLATE)
    b = load_bom(bom)
    summary = {}
    if contractor_file: summary['CONTRACT MASTER'] = {'machine lines': update_contract_master(wb, contractor_file)}
    summary['DAILY REPORT'] = daily_report(wb, plan, b[0], report_date, plan_prev, production, order_status)
    summary['WMS VS M4'] = wms_vs_m4(wb, wms_manual, report_date, m4, wms_stock, dispatch, transfer)
    plan_items = summary['DAILY REPORT'].pop('_items')
    used = None
    if exploded_bom:
        comp = load_exploded(exploded_bom)
        used = materials_used(comp, plan_items)
        summary['DAILY REPORT']['week-plan FGs not in Exploded BOM'] = sorted({i for i in plan_items if _norm(i) not in comp})
    summary['BRAND CLOSE -NOT DONE'] = brand_close(wb, ret, used)
    cm = continent_master(wb, read_continent_file(continent_file) if continent_file else None)
    summary['TBGS_CFC_CTN'] = cfc_ctn(wb, floor, b, cm)
    summary['TBGS_CFC_CTN']['continent master items'] = len(cm)
    summary['TBGS-LOOSE'] = loose(wb, floor)
    remove_groupings(wb)
    wb['TBGS_CFC_CTN'].column_dimensions['J'].outline_level = 1      # CTN Name column stays grouped
    wb['TBGS_CFC_CTN'].sheet_format.outlineLevelCol = 1
    wb.calculation.fullCalcOnLoad = True                              # Excel recalculates all formulas on open
    wb.active = 0
    wb.save(out)
    return summary


if __name__ == '__main__':
    # CLI: python -m mjr_daily_report.generator [template=previous report] out=.. date=dd-mm-yyyy bom=.. plan=.. ret=.. floor=.. [continent=<xlsx/tsv>]
    #      (wms=<manual WMS_VS_M4_NEW>) or (m4=.. wmsstock=.. [dispatch=..])
    a = dict(arg.split('=', 1) for arg in sys.argv[1:])
    res = generate(a.get('template'), a['out'], datetime.datetime.strptime(a['date'], '%d-%m-%Y'), a['bom'], a['plan'],
                   a.get('ret'), a['floor'], a.get('continent'),
                   a.get('wms'), a.get('m4'), a.get('wmsstock'), a.get('dispatch'), a.get('contractor'), a.get('plan_monday'), a.get('exploded'), a.get('transfer'), a.get('production'), a.get('orderstatus'))
    for k, v in res.items(): print(k, v)
