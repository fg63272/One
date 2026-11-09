"""Build NCDOT_Budget_STIP_Analysis.xlsx from parsed OSBM BD307 JSON + NCDOT STIP workbook."""
import json, sys, re, collections
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.chart import BarChart, Reference
from openpyxl.worksheet.table import Table, TableStyleInfo

SP = sys.argv[1]  # scratchpad
OUT = sys.argv[2]
F = 'Arial'
HDR = Font(name=F, bold=True, color='FFFFFF'); HFILL = PatternFill('solid', fgColor='1F4E78')
TITLE = Font(name=F, bold=True, size=14); BOLD = Font(name=F, bold=True); BASE = Font(name=F)
BLUE = Font(name=F, color='0000FF'); GREEN = Font(name=F, color='008000'); NOTE = Font(name=F, italic=True, color='595959', size=9)
TOTFILL = PatternFill('solid', fgColor='DDEBF7')
USD = '$#,##0;($#,##0);"-"'; PCT = '0.0%;(0.0%);"-"'; POS = '#,##0.0;(#,##0.0);"-"'
thin = Side(style='thin', color='BFBFBF')

def hdr(ws, row, cols, widths=None):
    for j, h in enumerate(cols, 1):
        c = ws.cell(row=row, column=j, value=h); c.font = HDR; c.fill = HFILL
        c.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
    ws.row_dimensions[row].height = 45
    if widths:
        for j, w in enumerate(widths, 1): ws.column_dimensions[L(j)].width = w

def load(name): return json.load(open(f'{SP}/{name}.json'))
Y2324, Y2425, Y2526, Y2627 = load('dot_2324'), load('dot_2425'), load('dot_2526'), load('dot')
# (label, dataset, column index)
YEARS = [('FY2023-24 Certified', Y2324, 0), ('FY2024-25 Certified (Revised)', Y2425, 2),
         ('FY2025-26 Certified', Y2526, 0), ('FY2026-27 Certified (Original)', Y2627, 0),
         ('FY2026-27 Mid-Biennium Change', Y2627, 1), ('FY2026-27 Certified (Revised)', Y2627, 2)]
AGENCY_NAMES = {}
for _, d, _ in YEARS:
    for c in d['covers']: AGENCY_NAMES.setdefault(c['code'], c.get('name', c['code']))

wb = openpyxl.Workbook()

# ---------------- README ----------------
ws = wb.active; ws.title = 'README'
ws['A1'] = 'NCDOT Budget & STIP Analysis Workbook'; ws['A1'].font = TITLE
readme = [
    ('Built', 'November 2026 from official public files (downloaded 2026-11-09).'),
    ('', ''),
    ('PART 1 - OPERATING BUDGET (State certified budget, OSBM Form BD307)', None),
    ('FY2026-27 Revised', 'OSBM Certified Budget - Revised (BD307), Transportation, approved Aug 19, 2026 (adjusted by SL 2025-89 ... SL 2026-61). https://www.osbm.nc.gov/budget/certified-budget  (file: /dot-bd307-2026-27/download)'),
    ('FY2025-26 & FY2026-27 Original', 'OSBM Certified Budget 2025-27 Biennium, Transportation, approved Nov 6, 2025 (SL 2025-26, -89, -91, -92, -93, -97). OSBM Prior Certified Budgets Archive (/media/4656/download).'),
    ('FY2024-25 Revised', 'OSBM Certified Budget - Revised (BD307) FY2024-25, Transportation. OSBM archive (/transportation-bd307-2025/download).'),
    ('FY2023-24', 'OSBM Certified Budget 2023-25 Biennium, Transportation (SL 2023-134, SL 2023-14). OSBM archive (/media/3724/download). Published only at summarized-account level, so FY2023-24 appears in Budget_Summary and Fund_Summary but not in Account_Detail.'),
    ('Validation', 'Every parsed year was checked against the totals on each budget code\'s cover page: fund-level, account-level and detail-by-fund sums match the official TOTAL REQUIREMENTS and LESS ESTIMATED RECEIPTS to the dollar for all budget codes and years.'),
    ('Requirements', 'Planned spending (uses). Receipts = non-appropriated revenue (federal funds, fees, transfers). Net appropriation / change in fund balance = Requirements - Receipts.'),
    ('Highway Trust Fund', 'Budget code 84290 holds requirements only; its revenue is not shown as receipts in the certified budget, so its "net" equals its requirements.'),
    ('Note on 64209', 'Budget code 64209 (DMV County Property Tax Collection, ~$1.05B pass-through) appears only in the FY2023-25 certified budget.'),
    ('', ''),
    ('PART 2 - CAPITAL PROGRAM (2026-2035 STIP)', None),
    ('Source', 'NCDOT 2026-2035 STIP Excel workbook, "As amended by the Board of Transportation and approved by FHWA (October 2026)". https://connect.ncdot.gov/projects/planning/Pages/State-Transportation-Improvement-Program.aspx'),
    ('STIP_Funding', 'One row per project x fund source x activity, with programmed amounts by state fiscal year (FY2026-FY2035, plus "After 2035"). Project header rows with no fund source (they carry only previously-authorized totals) are excluded.'),
    ('Total Funded column', 'NCDOT\'s "Total Funded" may include funds authorized before FY2026; analysis totals in this workbook use the FY columns only.'),
    ('Funding status', '"Not Funded" = STI category funded field reads "Not Funded" (project is listed but unfunded). Summaries split funded vs not funded.'),
    ('MPO/RPO totals', 'Projects in more than one MPO/RPO are counted in full for each organization in the "incl. shared" column, so those columns do not add to the statewide total. "Sole" counts only projects listed under that organization alone.'),
    ('MPO/RPO field fix', 'NCDOT\'s MPOs/RPOs field is cut off at 255 characters on a few multi-region statewide projects (HO-0005, HO-0009, M-0563D), leaving fragments such as "Lan" or "Roc". Those fragments were removed; the full list of organizations on those projects is therefore incomplete.'),
    ('MPO/RPO names', 'STIP uses current names: Triangle West TPO (formerly Durham-Chapel Hill-Carrboro MPO), Winston-Salem Area TPO, Charlotte Regional TPO, Central Pines RPO (formerly Triangle Area RPO), Sandhills MPO (new).'),
    ('', ''),
    ('SHEETS', None),
    ('Budget_Summary', 'Totals by budget code and year, with year-over-year change (formulas on Fund_Summary).'),
    ('Fund_Summary', 'Every budget fund (purpose) by year - requirements and receipts.'),
    ('Account_Detail', 'Every account line within every fund (FY2024-25 to FY2026-27), with object category. Use for pivots.'),
    ('Category_Summary', 'Requirements by object category (Personal Services, Purchased Services, Aid, Reserves...) for the Highway Fund, Highway Trust Fund and all of DOT (formulas on Account_Detail).'),
    ('Positions', 'Authorized positions (FTE) by fund, FY2025-26 vs FY2026-27 revised.'),
    ('STIP_Summary', 'STIP programmed dollars by fiscal year x mode, funding program, division and fund type (formulas on STIP_Funding).'),
    ('STIP_by_MPO_RPO', 'STIP 10-year programmed dollars by MPO/RPO (formulas on STIP_Funding).'),
    ('STIP_Funding / STIP_Fund_Sources', 'Source data.'),
    ('', ''),
    ('FORMAT KEY', None),
    ('Blue text', 'Values taken directly from source documents.'),
    ('Black text', 'Formulas.'),
]
r = 3
for k, v in readme:
    ws.cell(row=r, column=1, value=k).font = BOLD if v is None or k else BASE
    if v is None: ws.cell(row=r, column=1).font = Font(name=F, bold=True, size=11, color='1F4E78')
    if v: ws.cell(row=r, column=2, value=v).font = BASE; ws.cell(row=r, column=2).alignment = Alignment(wrap_text=True, vertical='top')
    ws.cell(row=r, column=1).alignment = Alignment(vertical='top', wrap_text=True)
    r += 1
ws.column_dimensions['A'].width = 34; ws.column_dimensions['B'].width = 120

# ---------------- Fund_Summary ----------------
fs = wb.create_sheet('Fund_Summary')
keys = collections.OrderedDict()
for yi, (lab, d, ci) in enumerate(YEARS):
    for p in d['purpose']:
        k = (p['agency'], p['section'], p['fund'])
        keys.setdefault(k, {'title': p['fund_title'], 'vals': {}})
        keys[k]['vals'][yi] = keys[k]['vals'].get(yi, 0) + p['vals'][ci]
        keys[k]['title'] = p['fund_title']
ordered = sorted(keys.items(), key=lambda kv: (kv[0][0], 0 if kv[0][1] == 'REQUIREMENTS' else 1, kv[0][2]))
cols = ['Budget Code', 'Budget Code Name', 'Section', 'Fund', 'Fund Title'] + [y[0] for y in YEARS] + ['Change FY25-26 to FY26-27 Rev', '% Change']
hdr(fs, 1, cols, [10, 34, 14, 9, 48] + [17] * len(YEARS) + [17, 10])
for i, (k, v) in enumerate(ordered, 2):
    ag, sec, fund = k
    for j, x in enumerate([ag, AGENCY_NAMES.get(ag, ag), sec.title(), fund, v['title']], 1): fs.cell(row=i, column=j, value=x).font = BASE
    for yi in range(len(YEARS)):
        c = fs.cell(row=i, column=6 + yi, value=v['vals'].get(yi, 0)); c.font = BLUE; c.number_format = USD
    c1, c2 = L(6 + 2), L(6 + 5)  # FY25-26, FY26-27 revised
    fs.cell(row=i, column=12, value=f'={c2}{i}-{c1}{i}').number_format = USD
    fs.cell(row=i, column=13, value=f'=IF({c1}{i}=0,0,{L(12)}{i}/{c1}{i})').number_format = PCT
    fs.cell(row=i, column=12).font = BASE; fs.cell(row=i, column=13).font = BASE
FS_N = len(ordered) + 1
fs.freeze_panes = 'F2'; fs.auto_filter.ref = f'A1:{L(len(cols))}{FS_N}'

# ---------------- Budget_Summary ----------------
bs = wb.create_sheet('Budget_Summary', 1)
bs['A1'] = 'NCDOT Certified Budget by Budget Code (all funds)'; bs['A1'].font = TITLE
bs['A2'] = 'Formulas sum Fund_Summary. Requirements = planned spending; Receipts = non-appropriated revenue; Net = Requirements - Receipts.'; bs['A2'].font = NOTE
agencies = sorted(AGENCY_NAMES)
row = 4
blocks = {}
for sec_label, sec in (('REQUIREMENTS (spending)', 'Requirements'), ('RECEIPTS (non-appropriated revenue)', 'Receipts'), ('NET (Requirements - Receipts)', None)):
    bs.cell(row=row, column=1, value=sec_label).font = Font(name=F, bold=True, size=12, color='1F4E78'); row += 1
    hdr(bs, row, ['Budget Code', 'Name'] + [y[0] for y in YEARS] + ['Change FY25-26 to FY26-27 Rev', '% Change'])
    row += 1; start = row
    for ag in agencies:
        bs.cell(row=row, column=1, value=ag).font = BASE; bs.cell(row=row, column=2, value=AGENCY_NAMES[ag]).font = BASE
        for yi in range(len(YEARS)):
            col = L(6 + yi)
            if sec:
                f = f"=SUMIFS(Fund_Summary!${col}$2:${col}${FS_N},Fund_Summary!$A$2:$A${FS_N},$A{row},Fund_Summary!$C$2:$C${FS_N},\"{sec}\")"
            else:
                rq, rc = blocks['Requirements'], blocks['Receipts']
                f = f'={L(3 + yi)}{rq + (row - start)}-{L(3 + yi)}{rc + (row - start)}'
            c = bs.cell(row=row, column=3 + yi, value=f); c.number_format = USD; c.font = BASE
        bs.cell(row=row, column=9, value=f'=H{row}-E{row}').number_format = USD
        bs.cell(row=row, column=10, value=f'=IF(E{row}=0,0,I{row}/E{row})').number_format = PCT
        row += 1
    blocks[sec or 'Net'] = start
    bs.cell(row=row, column=2, value='TOTAL - ALL DOT BUDGET CODES').font = BOLD
    for j in range(3, 10):
        c = bs.cell(row=row, column=j, value=f'=SUM({L(j)}{start}:{L(j)}{row - 1})'); c.number_format = USD; c.font = BOLD; c.fill = TOTFILL
    bs.cell(row=row, column=10, value=f'=IF(E{row}=0,0,I{row}/E{row})').number_format = PCT
    bs.cell(row=row, column=10).font = BOLD; bs.cell(row=row, column=10).fill = TOTFILL; bs.cell(row=row, column=2).fill = TOTFILL; bs.cell(row=row, column=1).fill = TOTFILL
    blocks[(sec or 'Net') + '_tot'] = row
    row += 2
# check row against cover totals (FY26-27 revised)
cov = {c['code']: c for c in Y2627['covers']}
bs.cell(row=row, column=1, value='Check: FY2026-27 revised Requirements total per OSBM cover pages').font = NOTE
tot_cover = sum(c.get('TOTAL REQUIREMENTS', [0])[0] for c in Y2627['covers'])
c = bs.cell(row=row, column=8, value=tot_cover); c.font = BLUE; c.number_format = USD
bs.cell(row=row, column=9, value=f'=IF(ABS(H{blocks["Requirements_tot"]}-H{row})<1,"OK - matches","CHECK")').font = BOLD
bs.column_dimensions['A'].width = 12; bs.column_dimensions['B'].width = 44
for j in range(3, 10): bs.column_dimensions[L(j)].width = 18
bs.column_dimensions['J'].width = 10
bs.freeze_panes = 'C4'
# chart: FY26-27 revised requirements by budget code
ch = BarChart(); ch.type = 'bar'; ch.style = 10; ch.title = 'FY2026-27 Revised Requirements by Budget Code'
rq = blocks['Requirements']
ch.add_data(Reference(bs, min_col=8, min_row=rq, max_row=rq + len(agencies) - 1), titles_from_data=False)
ch.set_categories(Reference(bs, min_col=2, min_row=rq, max_row=rq + len(agencies) - 1))
ch.legend = None; ch.height = 9; ch.width = 22; ch.y_axis.numFmt = '$#,##0,,"M"'; ch.y_axis.title = '$ (millions)'
bs.add_chart(ch, f'L4')

# ---------------- Account_Detail ----------------
ad = wb.create_sheet('Account_Detail')
DY = [(1, Y2425, 2), (2, Y2526, 0), (3, Y2627, 0), (4, Y2627, 1), (5, Y2627, 2)]  # indexes into YEARS
dkeys = collections.OrderedDict()
for yi, d, ci in DY:
    for r_ in d['detail']:
        k = (r_['agency'], r_['fund'], r_['section'], r_['account'], r_['fund_source'])
        e = dkeys.setdefault(k, {'vals': {}})
        e.update(fund_title=r_['fund_title'], account_title=r_['account_title'], category=(r_['category'] or '').replace(',', ''))
        e['vals'][yi] = e['vals'].get(yi, 0) + r_['vals'][ci]
dord = sorted(dkeys.items(), key=lambda kv: (kv[0][0], kv[0][1], 0 if kv[0][2] == 'REQUIREMENTS' else 1, kv[0][3], kv[0][4]))
dcols = ['Budget Code', 'Budget Code Name', 'Fund', 'Fund Title', 'Section', 'Object Category', 'Account', 'Account Title', 'Fund Source'] + [YEARS[i][0] for i, _, _ in DY] + ['Change FY25-26 to FY26-27 Rev']
hdr(ad, 1, dcols, [10, 30, 9, 40, 13, 30, 11, 34, 9] + [16] * 5 + [16])
for i, (k, v) in enumerate(dord, 2):
    ag, fund, sec, acct, src = k
    for j, x in enumerate([ag, AGENCY_NAMES.get(ag, ag), fund, v['fund_title'], sec.title(), v['category'], acct, v['account_title'], src], 1):
        ad.cell(row=i, column=j, value=x).font = BASE
    for n, (yi, _, _) in enumerate(DY):
        c = ad.cell(row=i, column=10 + n, value=v['vals'].get(yi, 0)); c.font = BLUE; c.number_format = USD
    c = ad.cell(row=i, column=15, value=f'=N{i}-K{i}'); c.number_format = USD; c.font = BASE
AD_N = len(dord) + 1
ad.freeze_panes = 'J2'; ad.auto_filter.ref = f'A1:O{AD_N}'

# ---------------- Category_Summary ----------------
cs = wb.create_sheet('Category_Summary', 2)
cs['A1'] = 'Requirements by Object Category'; cs['A1'].font = TITLE
cs['A2'] = 'Formulas sum Account_Detail (Section = Requirements). FY2023-24 not available at this level.'; cs['A2'].font = NOTE
cats = sorted({v['category'] for k, v in dkeys.items() if k[2] == 'REQUIREMENTS'})
row = 4
for label, ag in (('Highway Fund (84210)', '84210'), ('Highway Trust Fund (84290)', '84290'), ('All DOT budget codes', None)):
    cs.cell(row=row, column=1, value=label).font = Font(name=F, bold=True, size=12, color='1F4E78'); row += 1
    hdr(cs, row, ['Object Category'] + [YEARS[i][0] for i, _, _ in DY] + ['Change FY25-26 to FY26-27 Rev', 'Share of FY26-27 Rev']); row += 1
    st = row
    for cat in cats:
        cs.cell(row=row, column=1, value=cat).font = BASE
        for n in range(5):
            col = L(10 + n)
            crit = f',Account_Detail!$A$2:$A${AD_N},"{ag}"' if ag else ''
            f = f'=SUMIFS(Account_Detail!${col}$2:${col}${AD_N},Account_Detail!$F$2:$F${AD_N},$A{row},Account_Detail!$E$2:$E${AD_N},"Requirements"{crit})'
            c = cs.cell(row=row, column=2 + n, value=f); c.number_format = USD; c.font = BASE
        cs.cell(row=row, column=7, value=f'=F{row}-C{row}').number_format = USD
        row += 1
    tot = row
    cs.cell(row=row, column=1, value='TOTAL').font = BOLD
    for j in range(2, 8):
        c = cs.cell(row=row, column=j, value=f'=SUM({L(j)}{st}:{L(j)}{row - 1})'); c.number_format = USD; c.font = BOLD; c.fill = TOTFILL
    cs.cell(row=row, column=1).fill = TOTFILL
    for rr in range(st, row + 1):
        c = cs.cell(row=rr, column=8, value=f'=IF($F${tot}=0,0,F{rr}/$F${tot})'); c.number_format = PCT
    if ag == '84210': hf_rng = (st, row - 1)
    row += 2
cs.column_dimensions['A'].width = 36
for j in range(2, 9): cs.column_dimensions[L(j)].width = 18
ch = BarChart(); ch.type = 'bar'; ch.style = 10; ch.title = 'Highway Fund FY2026-27 Revised Requirements by Category'
ch.add_data(Reference(cs, min_col=6, min_row=hf_rng[0], max_row=hf_rng[1]), titles_from_data=False)
ch.set_categories(Reference(cs, min_col=1, min_row=hf_rng[0], max_row=hf_rng[1]))
ch.legend = None; ch.height = 9; ch.width = 20; ch.y_axis.numFmt = '$#,##0,,"M"'
cs.add_chart(ch, 'J4')

# ---------------- Positions ----------------
ps = wb.create_sheet('Positions')
pk = collections.OrderedDict()
for yi, d, ci in ((0, Y2526, 0), (1, Y2627, 2)):
    for p in d['positions']:
        if p['page'] != 'Detail by Fund': continue
        k = (p['agency'], p['fund'])
        e = pk.setdefault(k, {'title': p['fund_title'], 'v': {}}); e['v'][yi] = e['v'].get(yi, 0) + p['vals'][ci]
pcols = ['Budget Code', 'Budget Code Name', 'Fund', 'Fund Title', 'FY2025-26 Positions', 'FY2026-27 Revised Positions', 'Change']
hdr(ps, 1, pcols, [10, 34, 9, 50, 14, 14, 12])
for i, (k, v) in enumerate(sorted(pk.items()), 2):
    for j, x in enumerate([k[0], AGENCY_NAMES.get(k[0]), k[1], v['title']], 1): ps.cell(row=i, column=j, value=x).font = BASE
    for n in range(2):
        c = ps.cell(row=i, column=5 + n, value=v['v'].get(n, 0)); c.font = BLUE; c.number_format = POS
    c = ps.cell(row=i, column=7, value=f'=F{i}-E{i}'); c.number_format = POS
PN = len(pk) + 1
ps.cell(row=PN + 1, column=4, value='TOTAL POSITIONS').font = BOLD
for j in (5, 6, 7):
    c = ps.cell(row=PN + 1, column=j, value=f'=SUM({L(j)}2:{L(j)}{PN})'); c.font = BOLD; c.number_format = POS; c.fill = TOTFILL
ps.freeze_panes = 'E2'; ps.auto_filter.ref = f'A1:G{PN}'

# ---------------- STIP ----------------
swb = openpyxl.load_workbook(f'{SP}/dl/stip_current.xlsx', read_only=True)
sws = swb['2026-2035 STIP Funding Details']
H = list(next(sws.iter_rows(min_row=3, max_row=3, values_only=True)))
ix = {h: i for i, h in enumerate(H)}
fsrc = [r for r in swb['Fund Sources'].iter_rows(min_row=2, values_only=True) if r[0]]
ftype = {str(r[0]).strip(): r[1] for r in fsrc}
YRS = ['FY %d' % y for y in range(2026, 2036)] + ['After 2035']
num = lambda v: v if isinstance(v, (int, float)) else 0
srows = [list(r) for r in sws.iter_rows(min_row=4, values_only=True) if r[ix['ProjectID']] and r[ix['FUND_SOURCE']]]
for r_ in srows:
    for k in ('Mode', 'FundingProgram', 'Activity', 'Category Funded'):
        if not str(r_[ix[k]] or '').strip(): r_[ix[k]] = '(not specified)'
# MPO/RPO field is cut off at 255 characters in NCDOT's file on a few statewide projects; drop the truncated fragment
_all = collections.Counter(o for o, _p in {(o.strip(), r_[ix['ProjectID']]) for r_ in srows for o in str(r_[ix['MPOsRPOs']] or '').split(',') if o.strip()})
_known = {o for o, n in _all.items() if n >= 2}  # names on 2+ distinct projects
TRUNC = []
for r_ in srows:
    parts = [o.strip() for o in str(r_[ix['MPOsRPOs']] or '').split(',') if o.strip()]
    keep = [o for o in parts if o in _known]
    if len(keep) != len(parts): TRUNC.append(r_[ix['ProjectID']])
    r_[ix['MPOsRPOs']] = ', '.join(keep)
print('truncated MPO lists fixed on', sorted(set(TRUNC)), 'dropped', sorted(set(_all) - _known))

src_ws = wb.create_sheet('STIP_Fund_Sources')
hdr(src_ws, 1, ['Fund Source', 'Fund Type', 'Description', 'Subject to STI'], [14, 12, 70, 12])
for i, r_ in enumerate(fsrc, 2):
    for j in range(4): src_ws.cell(row=i, column=j + 1, value=r_[j]).font = BLUE if j < 2 else BASE
FSN = len(fsrc) + 1

st = wb.create_sheet('STIP_Funding')
scols = ['Project ID', 'Mode', 'Funding Program', 'Route', 'Location', 'Description of Work', 'Counties', 'Divisions', 'Division Group', 'MPOs/RPOs',
         'STI Category Funded', 'Funded?', 'Fund Source', 'Fund Type', 'Activity', 'Total Funded (NCDOT, may incl. prior)'] + [y.replace('FY ', 'FY') for y in YRS] + ['10-Yr Total FY2026-35', 'MPO key']
hdr(st, 1, scols, [11, 12, 26, 22, 30, 30, 16, 9, 11, 30, 18, 9, 10, 10, 14, 15] + [13] * 11 + [15, 8])
unmatched = collections.Counter()
for i, r_ in enumerate(srows, 2):
    div = str(r_[ix['Divisions']] or '').strip()
    divg = 'Statewide' if div == '99' else ('Multi-division' if ',' in div else (f'Division {int(div)}' if div.isdigit() else div))
    cat = r_[ix['Category Funded']] or ''
    vals = [r_[ix['ProjectID']], r_[ix['Mode']], (r_[ix['FundingProgram']] or '').replace('(Other Selection Process', '(Other Selection Process)').replace('))', ')'),
            r_[ix['Route']], r_[ix['LocationDescription']], r_[ix['DescriptionOfWork']], r_[ix['Counties']], div, divg, r_[ix['MPOsRPOs']], cat,
            'No' if cat == 'Not Funded' else 'Yes', str(r_[ix['FUND_SOURCE']]).strip()]
    for j, x in enumerate(vals, 1): st.cell(row=i, column=j, value=x).font = BASE
    if vals[-1] not in ftype: unmatched[vals[-1]] += 1
    st.cell(row=i, column=14, value=f'=IFERROR(INDEX(STIP_Fund_Sources!$B$2:$B${FSN},MATCH(M{i},STIP_Fund_Sources!$A$2:$A${FSN},0)),"Unlisted")').font = BASE
    st.cell(row=i, column=15, value=r_[ix['Activity']]).font = BASE
    c = st.cell(row=i, column=16, value=num(r_[ix['Total Funded']])); c.font = BLUE; c.number_format = USD
    for n, y in enumerate(YRS):
        v = r_[ix[y]]; c = st.cell(row=i, column=17 + n, value=num(v) if v not in ('', None) else None); c.font = BLUE; c.number_format = USD
    c = st.cell(row=i, column=28, value=f'=SUM(Q{i}:Z{i})'); c.number_format = USD; c.font = BASE
    st.cell(row=i, column=29, value=f'=", "&J{i}&","').font = BASE
SN = len(srows) + 1
st.freeze_panes = 'B2'; st.auto_filter.ref = f'A1:AC{SN}'
print('STIP rows', len(srows), 'fund sources not in list:', unmatched.most_common(10))

# STIP_Summary
ss = wb.create_sheet('STIP_Summary', 5)
ss['A1'] = '2026-2035 STIP - Programmed Dollars (amended Oct 2026)'; ss['A1'].font = TITLE
ss['A2'] = 'Formulas sum STIP_Funding fiscal-year columns. Funded projects only unless noted. State fiscal years (FY2026 = Jul 2025-Jun 2026).'; ss['A2'].font = NOTE
ycols = [L(17 + n) for n in range(11)]
def rng(col): return f'STIP_Funding!${col}$2:${col}${SN}'
row = 4
def block(title, field_col, items, funded_only=True):
    global row
    ss.cell(row=row, column=1, value=title).font = Font(name=F, bold=True, size=12, color='1F4E78'); row += 1
    hdr(ss, row, [title.split(' by ')[-1]] + [y.replace('FY ', 'FY') for y in YRS] + ['10-Yr Total FY2026-35', 'Share of 10-Yr']); row += 1
    s0 = row
    for it in items:
        ss.cell(row=row, column=1, value=it).font = BASE
        for n, col in enumerate(ycols):
            crit = f',{rng("L")},"Yes"' if funded_only else ''
            c = ss.cell(row=row, column=2 + n, value=f'=SUMIFS({rng(col)},{rng(field_col)},$A{row}{crit})'); c.number_format = USD; c.font = BASE
        ss.cell(row=row, column=13, value=f'=SUM(B{row}:K{row})').number_format = USD
        row += 1
    tr = row
    ss.cell(row=row, column=1, value='TOTAL').font = BOLD
    for j in range(2, 14):
        c = ss.cell(row=row, column=j, value=f'=SUM({L(j)}{s0}:{L(j)}{row - 1})'); c.number_format = USD; c.font = BOLD; c.fill = TOTFILL
    ss.cell(row=row, column=1).fill = TOTFILL
    for rr in range(s0, row + 1): ss.cell(row=rr, column=14, value=f'=IF($M${tr}=0,0,M{rr}/$M${tr})').number_format = PCT
    row += 2
    return s0, tr
cnt = lambda k: sorted({str(r_[ix[k]] or '') for r_ in srows} - {''})
fs0, ftr = block('Funded vs Not Funded by Funded?', 'L', ['Yes', 'No'], funded_only=False)
m0, mtr = block('Funded projects by Mode', 'B', cnt('Mode'))
divs = sorted({('Statewide' if str(r_[ix['Divisions']]).strip() == '99' else ('Multi-division' if ',' in str(r_[ix['Divisions']]) else f'Division {int(r_[ix["Divisions"]])}')) for r_ in srows if str(r_[ix['Divisions']] or '').strip()}, key=lambda s: (len(s.split()) != 2 or not s.split()[-1].isdigit(), int(s.split()[-1]) if s.split()[-1].isdigit() else 0, s))
block('Funded projects by Division Group', 'I', divs)
block('Funded projects by STI Category Funded', 'K', [c for c in cnt('Category Funded') if c != 'Not Funded'])
progs = sorted({(r_[ix['FundingProgram']] or '').replace('(Other Selection Process', '(Other Selection Process)').replace('))', ')') for r_ in srows} - {''})
block('Funded projects by Funding Program', 'C', progs)
block('Funded projects by Activity', 'O', cnt('Activity'))
block('Funded projects by Fund Type', 'N', sorted(set(ftype.values()) | ({'Unlisted'} if unmatched else set())))
ss.column_dimensions['A'].width = 44
for j in range(2, 15): ss.column_dimensions[L(j)].width = 15
ss.freeze_panes = 'B4'
ch = BarChart(); ch.type = 'col'; ch.grouping = 'stacked'; ch.overlap = 100; ch.style = 10
ch.title = 'Funded STIP Dollars by Fiscal Year and Mode'
ch.add_data(Reference(ss, min_col=1, max_col=11, min_row=m0, max_row=mtr - 1), from_rows=True, titles_from_data=True)
ch.set_categories(Reference(ss, min_col=2, max_col=11, min_row=m0 - 1))
ch.y_axis.numFmt = '$#,##0,,,"B"'; ch.height = 10; ch.width = 24
ss.add_chart(ch, 'P4')

# STIP_by_MPO_RPO
mp = wb.create_sheet('STIP_by_MPO_RPO', 6)
mp['A1'] = 'STIP 10-Year Programmed Dollars (FY2026-35) by MPO/RPO'; mp['A1'].font = TITLE
mp['A2'] = 'Funded projects only. "Incl. shared" counts multi-MPO/RPO projects in full for every organization listed, so that column double-counts across organizations and does not sum to the statewide total.'; mp['A2'].font = NOTE
orgs = sorted({o.strip() for r_ in srows for o in str(r_[ix['MPOsRPOs']] or '').split(',') if o.strip()})
hdr(mp, 4, ['MPO / RPO', 'Type', '10-Yr $ - Sole-listed projects', '10-Yr $ - Incl. shared projects', 'Shared-project $', 'Not-funded $ incl. shared (FY2026-35 + After 2035)'], [52, 10, 22, 22, 20, 26])
for i, o in enumerate(orgs, 5):
    mp.cell(row=i, column=1, value=o).font = BASE
    t = 'MPO' if re.search(r'MPO|TPO|Transportation Planning Organization|Study', o) else ('RPO' if 'RPO' in o else 'Other')
    mp.cell(row=i, column=2, value=t).font = BASE
    k = f'"*, "&$A{i}&",*"'
    mp.cell(row=i, column=3, value=f'=SUMIFS({rng("AB")},{rng("J")},$A{i},{rng("L")},"Yes")').number_format = USD
    mp.cell(row=i, column=4, value=f'=SUMIFS({rng("AB")},{rng("AC")},{k},{rng("L")},"Yes")').number_format = USD
    mp.cell(row=i, column=5, value=f'=D{i}-C{i}').number_format = USD
    mp.cell(row=i, column=6, value=f'=SUMIFS({rng("AB")},{rng("AC")},{k},{rng("L")},"No")+SUMIFS({rng("AA")},{rng("AC")},{k},{rng("L")},"No")').number_format = USD
MN = 4 + len(orgs)
mp.freeze_panes = 'B5'; mp.auto_filter.ref = f'A4:F{MN}'

for w in wb.worksheets:
    w.sheet_view.zoomScale = 90
wb.save(OUT)
print('saved', OUT, 'orgs', len(orgs))
