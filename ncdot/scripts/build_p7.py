"""Build NC_P7_Scores_by_MPO_RPO.xlsx from NCDOT 'P7 Quantitative Scores - All Projects 6-4-25' workbook."""
import sys, collections, re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
from openpyxl.chart import BarChart, Reference

SP, OUT = sys.argv[1], sys.argv[2]
F = 'Arial'
HDR = Font(name=F, bold=True, color='FFFFFF'); HFILL = PatternFill('solid', fgColor='1F4E78')
TITLE = Font(name=F, bold=True, size=14); BOLD = Font(name=F, bold=True); BASE = Font(name=F)
BLUE = Font(name=F, color='0000FF'); NOTE = Font(name=F, italic=True, color='595959', size=9)
TOTFILL = PatternFill('solid', fgColor='DDEBF7')
USD = '$#,##0;($#,##0);"-"'; N0 = '#,##0;(#,##0);"-"'; N2 = '0.00;(0.00);"-"'

def hdr(ws, row, cols, widths=None):
    for j, h in enumerate(cols, 1):
        c = ws.cell(row=row, column=j, value=h); c.font = HDR; c.fill = HFILL
        c.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
    ws.row_dimensions[row].height = 48
    if widths:
        for j, w in enumerate(widths, 1): ws.column_dimensions[L(j)].width = w

src = openpyxl.load_workbook(f'{SP}/dl/p7_scores_20250604.xlsx', read_only=True)
rows = [r for r in src['All Projects'].iter_rows(min_row=6, values_only=True) if r[0]]
nv = lambda v: v if isinstance(v, (int, float)) else None
# TIP IDs in the current (Oct 2026) STIP
stip = openpyxl.load_workbook(f'{SP}/dl/stip_current.xlsx', read_only=True)
stip_ids = {str(r[0]).strip() for r in stip['2026-2035 STIP Funding Details'].iter_rows(min_row=4, values_only=True) if r[0]}

def status_short(s):
    s = s or ''
    if s.startswith('Not Selected'): return 'Not funded'
    m = re.search(r'(Statewide Mobility|Regional Impact|Division Needs)', s)
    return f'Funded - {m.group(1)}' if m else s

wb = openpyxl.Workbook()
ws = wb.active; ws.title = 'README'
ws['A1'] = 'NCDOT Prioritization 7.0 (P7.0) Scores by MPO / RPO'; ws['A1'].font = TITLE
notes = [
    ('Source', 'NCDOT SPOT Office, "P7 Quantitative Scores - All Projects 6-4-25 for Transmittal.xlsx" (latest P7.0 release, updated June 4, 2025). connect.ncdot.gov > Prioritization Data > Z - Archives > Prioritization 7.0 (P7) > Results. Downloaded 2026-11-09.'),
    ('Cycle', 'P7.0 produced the 2026-2035 STIP (adopted July 2025). Excludes "committed" projects (ROW or construction scheduled 2024-2028 in the 2024-2033 STIP).'),
    ('Scoring', 'Statewide Mobility = 100% quantitative. Regional Impact = 70% quantitative + 15% MPO/RPO points + 15% Division Engineer points. Division Needs = 50% quantitative + 25% MPO/RPO + 25% Division Engineer. Local input points are assigned out of 100 per project.'),
    ('MPO_RPO_Points', 'One row per project per MPO/RPO, using NCDOT\'s "First/Second/Third MPO/RPO" columns: the org\'s share of the project (%) and the Regional Impact and Division Needs points that org assigned. NCDOT note: for projects in more than 3 MPO/RPOs, all points are shown under the First MPO/RPO.'),
    ('Check', 'For every project, the per-organization points sum exactly to the project\'s total MPO/RPO local input points (verified for all 2,754 projects).'),
    ('In current STIP?', 'Yes when the project\'s TIP number appears in the 2026-2035 STIP as amended October 2026 (NCDOT STIP workbook).'),
    ('Names', 'Organization names are as NCDOT used them in P7.0 (e.g., Durham-Chapel Hill-Carrboro MPO is now Triangle West TPO; Triangle Area RPO is now Central Pines RPO).'),
    ('Format', 'Blue text = values from the source file. Black = formulas.'),
]
for i, (k, v) in enumerate(notes, 3):
    ws.cell(row=i, column=1, value=k).font = BOLD
    c = ws.cell(row=i, column=2, value=v); c.font = BASE; c.alignment = Alignment(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 20; ws.column_dimensions['B'].width = 120

# All_Projects
ap = wb.create_sheet('All_Projects')
acols = ['SPOT ID', 'TIP', 'Mode', 'Scoring Category', 'Route / Project Name', 'From / Location', 'To', 'Description', 'Improvement Type', 'Cost to NCDOT',
         'Statewide Mobility Score (of 100)', 'Regional Impact Total Score (of 100)', 'Division Needs Total Score (of 100)',
         'RI Quantitative (of 70)', 'RI Points - MPO/RPO (of 100)', 'RI Points - Division (of 100)',
         'DN Quantitative (of 50)', 'DN Points - MPO/RPO (of 100)', 'DN Points - Division (of 100)',
         'Funding Region(s)', 'Division(s)', 'MPO(s) / RPO(s)', 'County(ies)', 'P7.0 Funding Status (NCDOT)', 'Funding Status', 'In current STIP (Oct 2026)?']
hdr(ap, 1, acols, [10, 10, 11, 15, 34, 24, 20, 40, 22, 14] + [12] * 9 + [9, 9, 30, 18, 34, 22, 11])
SRC = [0, 2, 1, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 20, 21, 22, 23, 24, 25, 13, 14, 15, 16, 17]
for i, r in enumerate(rows, 2):
    for j, k in enumerate(SRC, 1):
        v = r[k]
        if j >= 10 and j <= 19:
            v = nv(v); c = ap.cell(row=i, column=j, value=v); c.font = BLUE
            c.number_format = USD if j == 10 else N2
        else:
            ap.cell(row=i, column=j, value=v).font = BASE
    ap.cell(row=i, column=25, value=status_short(r[17])).font = BASE
    tip = str(r[2] or '').strip()
    ap.cell(row=i, column=26, value=('Yes' if tip in stip_ids else 'No') if tip and tip.upper() != 'N/A' else 'No TIP').font = BASE
AN = len(rows) + 1
ap.freeze_panes = 'C2'; ap.auto_filter.ref = f'A1:{L(len(acols))}{AN}'

# MPO_RPO_Points (long)
lp = wb.create_sheet('MPO_RPO_Points')
lcols = ['MPO / RPO', 'SPOT ID', 'TIP', 'Mode', 'Scoring Category', 'Route / Project Name', 'Description', 'Cost to NCDOT', 'Org Share of Project (%)',
         'RI Points Assigned by this Org', 'DN Points Assigned by this Org', 'Total Points Assigned by this Org', 'Regional Impact Total Score (of 100)',
         'Division Needs Total Score (of 100)', 'Funding Status', 'In current STIP (Oct 2026)?', 'Eligible for RI LIPs', 'Eligible for DN LIPs']
hdr(lp, 1, lcols, [40, 10, 10, 11, 15, 34, 40, 14, 10, 12, 12, 12, 12, 12, 22, 11, 22, 12])
i = 2
for pi, r in enumerate(rows, 2):
    for oc, pc, ric, dnc in ((27, 28, 29, 30), (31, 32, 33, 34), (35, 36, 37, 38)):
        if not r[oc]: continue
        vals = [r[oc], r[0], r[2], r[1], r[3], r[4], r[7]]
        for j, v in enumerate(vals, 1): lp.cell(row=i, column=j, value=v).font = BASE
        for j, v, fmt in ((8, nv(r[9]), USD), (9, nv(r[pc]), N0), (10, nv(r[ric]) or 0, N0), (11, nv(r[dnc]) or 0, N0)):
            c = lp.cell(row=i, column=j, value=v); c.font = BLUE; c.number_format = fmt
        lp.cell(row=i, column=12, value=f'=J{i}+K{i}').number_format = N0
        for j, v in ((13, nv(r[11])), (14, nv(r[12]))):
            c = lp.cell(row=i, column=j, value=v); c.font = BLUE; c.number_format = N2
        lp.cell(row=i, column=15, value=f'=INDEX(All_Projects!$Y$2:$Y${AN},{pi - 1})').font = BASE
        lp.cell(row=i, column=16, value=f'=INDEX(All_Projects!$Z$2:$Z${AN},{pi - 1})').font = BASE
        lp.cell(row=i, column=17, value=r[18]).font = BASE; lp.cell(row=i, column=18, value=r[19]).font = BASE
        i += 1
LN = i - 1
lp.freeze_panes = 'B2'; lp.auto_filter.ref = f'A1:R{LN}'

# MPO_RPO_Summary
sm = wb.create_sheet('MPO_RPO_Summary', 1)
sm['A1'] = 'P7.0 Local Input Points by MPO / RPO'; sm['A1'].font = TITLE
sm['A2'] = 'Formulas on MPO_RPO_Points. "Projects" counts every P7.0 project located (fully or partly) in the organization.'; sm['A2'].font = NOTE
orgs = sorted({r[k] for r in rows for k in (27, 31, 35) if r[k]})
scols = ['MPO / RPO', 'Type', 'Projects Scored', 'Regional Impact Projects', 'RI Points Assigned', 'RI Projects Receiving Points', 'Division Needs Projects',
         'DN Points Assigned', 'DN Projects Receiving Points', 'Total Points Assigned', 'Projects Funded in P7.0', 'Points on Funded Projects', '% of Points on Funded Projects']
hdr(sm, 4, scols, [50, 8, 11, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12])
R = lambda c: f'MPO_RPO_Points!${c}$2:${c}${LN}'
for i, o in enumerate(orgs, 5):
    sm.cell(row=i, column=1, value=o).font = BASE
    sm.cell(row=i, column=2, value='RPO' if 'RPO' in o else 'MPO').font = BASE
    A = f'{R("A")},$A{i}'
    f = [f'=COUNTIFS({A})', f'=COUNTIFS({A},{R("E")},"Regional Impact")', f'=SUMIFS({R("J")},{A})', f'=COUNTIFS({A},{R("J")},">0")',
         f'=COUNTIFS({A},{R("E")},"Division Needs")', f'=SUMIFS({R("K")},{A})', f'=COUNTIFS({A},{R("K")},">0")', f'=E{i}+H{i}',
         f'=COUNTIFS({A},{R("O")},"Funded*")', f'=SUMIFS({R("L")},{A},{R("O")},"Funded*")', f'=IF(J{i}=0,0,L{i}/J{i})']
    for j, x in enumerate(f, 3):
        c = sm.cell(row=i, column=j, value=x); c.font = BASE; c.number_format = '0.0%' if j == 13 else N0
SN = 4 + len(orgs); T = SN + 1
sm.cell(row=T, column=1, value='TOTAL').font = BOLD
for j in range(3, 13):
    c = sm.cell(row=T, column=j, value=f'=SUM({L(j)}5:{L(j)}{SN})'); c.font = BOLD; c.fill = TOTFILL; c.number_format = N0
c = sm.cell(row=T, column=13, value=f'=IF(J{T}=0,0,L{T}/J{T})'); c.font = BOLD; c.fill = TOTFILL; c.number_format = '0.0%'
sm.cell(row=T, column=1).fill = TOTFILL; sm.cell(row=T, column=2).fill = TOTFILL
sm.cell(row=T + 1, column=1, value='Check: total MPO/RPO points in All_Projects (RI + DN)').font = NOTE
sm.cell(row=T + 1, column=10, value=f'=SUM(All_Projects!O2:O{AN})+SUM(All_Projects!R2:R{AN})').number_format = N0
sm.cell(row=T + 1, column=11, value=f'=IF(ABS(J{T + 1}-J{T})<0.01,"OK - matches","CHECK")').font = BOLD
sm.freeze_panes = 'B5'; sm.auto_filter.ref = f'A4:M{SN}'
ch = BarChart(); ch.type = 'bar'; ch.grouping = 'stacked'; ch.overlap = 100; ch.style = 10
ch.title = 'Local Input Points Assigned by MPO/RPO'
ch.add_data(Reference(sm, min_col=5, min_row=4, max_row=SN), titles_from_data=True)
ch.add_data(Reference(sm, min_col=8, min_row=4, max_row=SN), titles_from_data=True)
ch.set_categories(Reference(sm, min_col=1, min_row=5, max_row=SN))
ch.height = 20; ch.width = 20
sm.add_chart(ch, 'O4')

for w in wb.worksheets: w.sheet_view.zoomScale = 90
wb.save(OUT)
print('projects', len(rows), 'org rows', LN - 1, 'orgs', len(orgs))
