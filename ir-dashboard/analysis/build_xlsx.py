import pandas as pd, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule, CellIsRule, FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import LineChart, BarChart, ScatterChart, Reference, Series
from openpyxl.chart.trendline import Trendline
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.marker import Marker
from openpyxl.comments import Comment

DATA, OUT = sys.argv[1], sys.argv[2]
ret = pd.read_csv(f'{DATA}/retention.csv'); gr = pd.read_csv(f'{DATA}/graduation.csv')
inst = pd.read_csv(f'{DATA}/institutions.csv')
names = dict(zip(inst.short, inst.INSTNM)); car = dict(zip(inst.short, inst.carnegie))
S = sorted(names)

F = 'Arial'
def font(**k): return Font(name=F, **{'size':10, **k})
HDR = PatternFill('solid', fgColor='1F4A3A'); TILE = PatternFill('solid', fgColor='E3EBE1')
INPUT = PatternFill('solid', fgColor='FFFF00'); BAND = PatternFill('solid', fgColor='F2F5F1')
thin = Side(style='thin', color='B9CBB9'); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
PCT = '0%'; PCT1 = '0.0%'; INT = '#,##0'; PTS = '0" pts";-0" pts";0" pts"'

def header(ws, row, cols, start=1, height=30):
    for j, c in enumerate(cols):
        cell = ws.cell(row=row, column=start+j, value=c)
        cell.font = font(bold=True, color='FFFFFF'); cell.fill = HDR; cell.alignment = CENTER; cell.border = BOX
    ws.row_dimensions[row].height = height
def title(ws, text, sub=None):
    ws['A1'] = text; ws['A1'].font = font(size=16, bold=True, color='1F4A3A')
    if sub: ws['A2'] = sub; ws['A2'].font = font(italic=True, color='435549')
def widths(ws, w):
    for col, v in w.items(): ws.column_dimensions[col].width = v
def fix_chart(ch):
    ch.roundedCorners = False
    if getattr(ch,'dataLabels',None) is not None:
        dl=ch.dataLabels; dl.showVal=True; dl.showSerName=False; dl.showCatName=False; dl.showLegendKey=False; dl.showPercent=False
    for sr in ch.series:
        try: sr.smooth = False
        except Exception: pass
    if ch.legend is not None: ch.legend.overlay = False
    try:
        ch.x_axis.delete = False; ch.y_axis.delete = False
    except Exception: pass
    if ch.title is not None:
        try: ch.title.overlay = False
        except Exception: pass

wb = Workbook()
# ---------------- Data_Retention
dr = wb.active; dr.title = 'Data_Retention'
title(dr, 'Source data: first-year retention and entering class (IPEDS Fall Enrollment Part D)',
      'One row per university per report year. Blue = values from IPEDS; black = formulas. Rates are full-time first-year retention.')
cols = ['University','Carnegie','Report year','Entering fall (cohort)','Adjusted cohort (students)','Retained next fall',
        'Published retention rate','Recalculated rate (retained ÷ cohort)','Difference (pts)','QA flag','First-time class entering in report-year fall','Student-to-faculty ratio']
header(dr, 4, cols, height=45)
r = 5
for _, x in ret.sort_values(['short','year']).iterrows():
    vals = [x.short, x.carnegie, int(x.year), f'=C{r}-1', int(x.RRFTCTA), int(x.RET_NMF), x.RET_PCF/100,
            f'=IFERROR(F{r}/E{r},"")', f'=IFERROR(ABS(H{r}-G{r})*100,"")', f'=IF(I{r}<=1,"PASS","CHECK")', int(x.GRCOHRT), int(x.STUFACR)]
    for j, v in enumerate(vals, 1):
        c = dr.cell(row=r, column=j, value=v); c.font = font(color='0000FF' if j in (1,2,3,5,6,7,11,12) else '000000'); c.border = BOX
    dr[f'E{r}'].number_format = INT; dr[f'F{r}'].number_format = INT; dr[f'G{r}'].number_format = PCT; dr[f'H{r}'].number_format = PCT1
    dr[f'I{r}'].number_format = '0.0'; dr[f'K{r}'].number_format = INT
    r += 1
DR_LAST = r-1
widths(dr, {'A':18,'B':12,'C':10,'D':12,'E':13,'F':13,'G':13,'H':15,'I':11,'J':9,'K':18,'L':12})
dr.freeze_panes = 'B5'
dr.conditional_formatting.add(f'J5:J{DR_LAST}', CellIsRule(operator='equal', formula=['"PASS"'], fill=PatternFill('solid', fgColor='D7F0DD'), font=Font(name=F, color='1E7A3C', bold=True)))
dr.conditional_formatting.add(f'J5:J{DR_LAST}', CellIsRule(operator='equal', formula=['"CHECK"'], fill=PatternFill('solid', fgColor='FBE0D3'), font=Font(name=F, color='B3400C', bold=True)))
dr.auto_filter.ref = f'A4:L{DR_LAST}'

# ---------------- Data_Graduation
dg = wb.create_sheet('Data_Graduation')
title(dg, 'Source data: bachelor\'s graduation rates (IPEDS derived Graduation Rates, DRVGR)',
      'One row per university per report year. Cohort = first-time, full-time bachelor\'s-seeking students. Entering fall = report year − 6.')
cols = ['University','Carnegie','Report year','Entering fall (cohort)','Graduated within 4 yrs','Within 5 yrs','Within 6 yrs',
        'Pell recipients (6 yr)','Sub. Loan, no Pell (6 yr)','Neither Pell nor Sub. Loan (6 yr)','Year-five gain (pts)','Pell gap (pts)']
header(dg, 4, cols, height=45)
r = 5
for _, x in gr.sort_values(['short','year']).iterrows():
    vals = [x.short, x.carnegie, int(x.year), f'=C{r}-6', x.GBA4RTT/100, x.GBA5RTT/100, x.GBA6RTT/100,
            x.PGBA6RT/100, x.SSBA6RT/100, x.NRBA6RT/100, f'=(F{r}-E{r})*100', f'=(J{r}-H{r})*100']
    for j, v in enumerate(vals, 1):
        c = dg.cell(row=r, column=j, value=v); c.font = font(color='0000FF' if j in (1,2,3,5,6,7,8,9,10) else '000000'); c.border = BOX
        if 5 <= j <= 10: c.number_format = PCT
        if j in (11,12): c.number_format = '0'
    r += 1
DG_LAST = r-1
widths(dg, {'A':18,'B':12,'C':10,'D':12,'E':13,'F':11,'G':11,'H':13,'I':13,'J':15,'K':12,'L':11})
dg.freeze_panes = 'B5'; dg.auto_filter.ref = f'A4:L{DG_LAST}'

R_ = lambda col: f"Data_Retention!${col}$5:${col}${DR_LAST}"
G_ = lambda col: f"Data_Graduation!${col}$5:${col}${DG_LAST}"

# ---------------- Benchmark
bm = wb.create_sheet('Benchmark')
title(bm, 'Peer benchmark: Ohio public universities (latest IPEDS release)',
      'Retention = Fall 2023 cohort · Entering class = Fall 2018 vs Fall 2024 · Graduation = Fall 2018 cohort · All values are formulas on the Data sheets.')
cols = ['University','Carnegie','Retention (F23 cohort)','Rank','Entering class F18','Entering class F24','Class growth','Rank',
        '4-yr grad','5-yr grad','6-yr grad','Rank 4-yr','Rank 6-yr','Rank shift (4→6 yr)','Year-five gain (pts)',
        'Pell (6 yr)','Neither (6 yr)','Pell gap (pts)','Rank (smallest gap = 1)','Retention, F18 cohort','Expected 6-yr (model)','Actual − expected (pts)']
header(bm, 4, cols, height=48)
FIRST, LAST = 5, 5+len(S)-1
for i, s in enumerate(S):
    r = FIRST+i; A = f'$A{r}'
    f = {
     'A': s, 'B': car[s],
     'C': f'=SUMIFS({R_("G")},{R_("A")},{A},{R_("D")},2023)',
     'D': f'=RANK(C{r},$C${FIRST}:$C${LAST},0)',
     'E': f'=SUMIFS({R_("K")},{R_("A")},{A},{R_("C")},2018)',
     'F': f'=SUMIFS({R_("K")},{R_("A")},{A},{R_("C")},2024)',
     'G': f'=F{r}/E{r}-1', 'H': f'=RANK(G{r},$G${FIRST}:$G${LAST},0)',
     'I': f'=SUMIFS({G_("E")},{G_("A")},{A},{G_("D")},2018)',
     'J': f'=SUMIFS({G_("F")},{G_("A")},{A},{G_("D")},2018)',
     'K': f'=SUMIFS({G_("G")},{G_("A")},{A},{G_("D")},2018)',
     'L': f'=RANK(I{r},$I${FIRST}:$I${LAST},0)', 'M': f'=RANK(K{r},$K${FIRST}:$K${LAST},0)',
     'N': f'=L{r}-M{r}', 'O': f'=(J{r}-I{r})*100',
     'P': f'=SUMIFS({G_("H")},{G_("A")},{A},{G_("D")},2018)',
     'Q': f'=SUMIFS({G_("J")},{G_("A")},{A},{G_("D")},2018)',
     'R': f'=(Q{r}-P{r})*100', 'S': f'=RANK(R{r},$R${FIRST}:$R${LAST},1)',
     'T': f'=SUMIFS({R_("G")},{R_("A")},{A},{R_("D")},2018)',
     'U': f'=$C${LAST+9}+$C${LAST+8}*T{r}', 'V': f'=(K{r}-U{r})*100',
    }
    for col, v in f.items():
        c = bm[f'{col}{r}']; c.value = v; c.border = BOX
        c.font = font(color='0000FF' if col in 'AB' else '000000')
        if col in 'CGIJKPQTU': c.number_format = PCT
        if col in 'EF': c.number_format = INT
        if col == 'G': c.number_format = '+0%;-0%;0%'
        if col in 'NOR': c.number_format = '+0;-0;0' if col=='N' else '0'
        if col == 'V': c.number_format = '+0.0;-0.0;0.0'
        if i % 2: c.fill = BAND
s1 = LAST+2
bm[f'A{s1}'] = 'Ohio public universities (13)'; bm[f'A{s1}'].font = font(bold=True)
bm[f'C{s1}'] = f'=SUMIFS({R_("F")},{R_("D")},2023)/SUMIFS({R_("E")},{R_("D")},2023)'; bm[f'C{s1}'].number_format = PCT1
bm[f'C{s1}'].comment = Comment('Cohort-weighted: total retained ÷ total cohort, not an average of rates.', 'Analyst')
bm[f'E{s1}'] = f'=SUM(E{FIRST}:E{LAST})'; bm[f'F{s1}'] = f'=SUM(F{FIRST}:F{LAST})'; bm[f'G{s1}'] = f'=F{s1}/E{s1}-1'
for c in ('E','F'): bm[f'{c}{s1}'].number_format = INT
bm[f'G{s1}'].number_format = '+0.0%;-0.0%;0.0%'
for c in 'IJKPQ': bm[f'{c}{s1}'] = f'=AVERAGE({c}{FIRST}:{c}{LAST})'; bm[f'{c}{s1}'].number_format = PCT
bm[f'B{s1}'] = 'Weighted / average'; bm[f'B{s1}'].font = font(italic=True, color='435549')
for c in 'ACEFGIJKPQ': bm[f'{c}{s1}'].font = font(bold=True)
# regression block
rb = LAST+5
bm[f'A{rb}'] = 'Model: six-year graduation vs. first-year retention (same Fall 2018 students)'; bm[f'A{rb}'].font = font(bold=True, size=11, color='1F4A3A')
stats = [('Correlation (r)', f'=CORREL(T{FIRST}:T{LAST},K{FIRST}:K{LAST})', '0.000'),
         ('R²', f'=RSQ(K{FIRST}:K{LAST},T{FIRST}:T{LAST})', '0.000'),
         ('Slope (grad pts per 1 pt retention)', f'=SLOPE(K{FIRST}:K{LAST},T{FIRST}:T{LAST})', '0.00'),
         ('Intercept', f'=INTERCEPT(K{FIRST}:K{LAST},T{FIRST}:T{LAST})', '0.000'),
         ('Universities (n)', f'=COUNT(K{FIRST}:K{LAST})', '0')]
for k, (lab, fm, nf) in enumerate(stats):
    rr = rb+1+k; bm[f'A{rr}'] = lab; bm[f'A{rr}'].font = font()
    bm[f'C{rr}'] = fm; bm[f'C{rr}'].number_format = nf; bm[f'C{rr}'].font = font(bold=True); bm[f'C{rr}'].border = BOX
assert rb+3 == LAST+8 and rb+4 == LAST+9
bm[f'A{rb+7}'] = ('Note: institution-level (ecological) relationship across 13 universities; descriptive, not causal, and not a student-level '
                  'prediction. "Actual − expected" shows which universities graduate more or fewer students than their retention predicts.')
bm[f'A{rb+7}'].font = font(italic=True, color='435549'); bm.merge_cells(f'A{rb+7}:V{rb+8}'); bm[f'A{rb+7}'].alignment = Alignment(wrap_text=True, vertical='top')
widths(bm, {'A':17,'B':11,'C':12,'D':7,'E':11,'F':11,'G':10,'H':7,'I':9,'J':9,'K':9,'L':8,'M':8,'N':10,'O':11,'P':9,'Q':10,'R':9,'S':11,'T':12,'U':12,'V':12})
bm.freeze_panes = 'B5'
rng = lambda c: f'{c}{FIRST}:{c}{LAST}'
bm.conditional_formatting.add(rng('C'), ColorScaleRule(start_type='min', start_color='E2ECF8', end_type='max', end_color='1F5FB4'))
bm.conditional_formatting.add(rng('K'), ColorScaleRule(start_type='min', start_color='E2ECF8', end_type='max', end_color='1F5FB4'))
for cc_ in ('C','K'): bm.conditional_formatting.add(rng(cc_), CellIsRule(operator='greaterThanOrEqual', formula=['0.8'], font=Font(name=F, color='FFFFFF', bold=True)))
bm.conditional_formatting.add(rng('G'), DataBarRule(start_type='min', end_type='max', color='4D9BFF'))
bm.conditional_formatting.add(rng('O'), DataBarRule(start_type='num', start_value=0, end_type='max', color='5EA2EA'))
bm.conditional_formatting.add(rng('R'), ColorScaleRule(start_type='min', start_color='D7F0DD', mid_type='percentile', mid_value=50, mid_color='FFFFFF', end_type='max', end_color='FBD3BF'))
bm.conditional_formatting.add(rng('N'), CellIsRule(operator='greaterThan', formula=['1'], font=Font(name=F, color='1F5FB4', bold=True)))
bm.conditional_formatting.add(rng('N'), CellIsRule(operator='lessThan', formula=['-1'], font=Font(name=F, color='B3400C', bold=True)))
bm.conditional_formatting.add(rng('V'), CellIsRule(operator='greaterThan', formula=['2'], fill=PatternFill('solid', fgColor='D7F0DD')))
bm.conditional_formatting.add(rng('V'), CellIsRule(operator='lessThan', formula=['-2'], fill=PatternFill('solid', fgColor='FBE0D3')))
# charts on Benchmark
sc = ScatterChart(); sc.title = 'Retention vs. six-year graduation (Fall 2018 cohort)'; sc.style = 13
sc.x_axis.title = 'First-year retention'; sc.y_axis.title = 'Six-year graduation'
sc.x_axis.number_format = '0%'; sc.y_axis.number_format = '0%'; sc.x_axis.scaling.min = 0.4; sc.x_axis.scaling.max = 1.0; sc.y_axis.scaling.min = 0.2; sc.y_axis.scaling.max = 0.95
ser = Series(Reference(bm, min_col=11, min_row=FIRST, max_row=LAST), Reference(bm, min_col=20, min_row=FIRST, max_row=LAST), title='Ohio public universities')
ser.marker = Marker(symbol='circle', size=8); ser.marker.graphicalProperties.solidFill = '257DE0'; ser.marker.graphicalProperties.line.solidFill = 'FFFFFF'
ser.graphicalProperties.line.noFill = True
ser.trendline = Trendline(trendlineType='linear', dispRSqr=True, dispEq=True)
sc.series.append(ser); sc.legend = None; sc.width = 18; sc.height = 10; fix_chart(sc)
bm.add_chart(sc, f'A{rb+10}')
gb = BarChart(); gb.type = 'bar'; gb.title = 'Entering class growth, Fall 2018 → Fall 2024'; gb.style = 10
gb.add_data(Reference(bm, min_col=7, min_row=4, max_row=LAST), titles_from_data=True); gb.set_categories(Reference(bm, min_col=1, min_row=FIRST, max_row=LAST))
gb.y_axis.number_format = '0%'; gb.legend = None; gb.width = 16; gb.height = 10
gb.series[0].graphicalProperties.solidFill = '4D9BFF'; gb.series[0].invertIfNegative = False
gb.dataLabels = DataLabelList(); gb.dataLabels.showVal = True; gb.x_axis.tickLblPos = 'low'; fix_chart(gb)
bm.add_chart(gb, f'K{rb+10}')

# ---------------- Retention_Trend (heatmap)
rt = wb.create_sheet('Retention_Trend')
title(rt, 'First-year retention by entering cohort (heatmap)', 'Each cell = SUMIFS on Data_Retention. Ohio row is cohort-weighted (total retained ÷ total cohort).')
yrs = list(range(2017, 2024))
header(rt, 4, ['University'] + [f'Fall {y}' for y in yrs] + ['Change F17→F23 (pts)'])
for j, y in enumerate(yrs): rt.cell(row=3, column=2+j, value=y).font = font(color='FFFFFF', size=8)
for i, s in enumerate(S):
    r = 5+i; rt[f'A{r}'] = s; rt[f'A{r}'].font = font(color='0000FF'); rt[f'A{r}'].border = BOX
    for j, y in enumerate(yrs):
        col = chr(66+j); c = rt[f'{col}{r}']
        c.value = f'=SUMIFS({R_("G")},{R_("A")},$A{r},{R_("D")},{col}$3)'; c.number_format = PCT; c.border = BOX; c.alignment = CENTER; c.font = font()
    lastcol = chr(66+len(yrs)-1); rt[f'{chr(66+len(yrs))}{r}'] = f'=({lastcol}{r}-B{r})*100'
    rt[f'{chr(66+len(yrs))}{r}'].number_format = '+0;-0;0'; rt[f'{chr(66+len(yrs))}{r}'].border = BOX; rt[f'{chr(66+len(yrs))}{r}'].alignment = CENTER
RT_LAST = 5+len(S)-1; ohio = RT_LAST+1
rt[f'A{ohio}'] = 'Ohio (weighted)'; rt[f'A{ohio}'].font = font(bold=True)
for j, y in enumerate(yrs):
    col = chr(66+j)
    rt[f'{col}{ohio}'] = f'=SUMIFS({R_("F")},{R_("D")},{col}$3)/SUMIFS({R_("E")},{R_("D")},{col}$3)'
    rt[f'{col}{ohio}'].number_format = PCT1; rt[f'{col}{ohio}'].font = font(bold=True); rt[f'{col}{ohio}'].alignment = CENTER; rt[f'{col}{ohio}'].border = BOX
rt[f'{chr(66+len(yrs))}{ohio}'] = f'=({chr(66+len(yrs)-1)}{ohio}-B{ohio})*100'; rt[f'{chr(66+len(yrs))}{ohio}'].number_format = '+0.0;-0.0;0.0'
rt.conditional_formatting.add(f'B5:{chr(66+len(yrs)-1)}{RT_LAST}', ColorScaleRule(start_type='num', start_value=0.4, start_color='EEF4FC', mid_type='num', mid_value=0.75, mid_color='6EA6E8', end_type='num', end_value=0.95, end_color='0F3A75'))
rt.conditional_formatting.add(f'B5:{chr(66+len(yrs)-1)}{RT_LAST}', CellIsRule(operator='greaterThanOrEqual', formula=['0.84'], font=Font(name=F, color='FFFFFF', bold=True)))
chg = f'{chr(66+len(yrs))}5:{chr(66+len(yrs))}{RT_LAST}'
rt.conditional_formatting.add(chg, CellIsRule(operator='greaterThan', formula=['0'], font=Font(name=F, color='1F5FB4', bold=True)))
rt.conditional_formatting.add(chg, CellIsRule(operator='lessThan', formula=['0'], font=Font(name=F, color='B3400C', bold=True)))
widths(rt, {'A':18, **{chr(66+j):10 for j in range(len(yrs))}, chr(66+len(yrs)):13})

# ---------------- Completion_Timing
ct = wb.create_sheet('Completion_Timing')
title(ct, 'When students finish: bachelor\'s completion timing (Fall 2018 cohort)', 'Sorted by six-year rate. Stacked shares sum to 100% of the entering cohort.')
header(ct, 4, ['University','Within 4 years','Added in year 5','Added in year 6','No degree within 6 years','Check (= 100%)'])
order = sorted(S, key=lambda s: -float(gr[(gr.short==s)&(gr.year==2024)].GBA6RTT.iloc[0]))
for i, s in enumerate(order):
    r = 5+i; ct[f'A{r}'] = s; ct[f'A{r}'].font = font(color='0000FF')
    base = lambda col: f'SUMIFS({G_(col)},{G_("A")},$A{r},{G_("D")},2018)'
    ct[f'B{r}'] = f'={base("E")}'; ct[f'C{r}'] = f'={base("F")}-{base("E")}'; ct[f'D{r}'] = f'={base("G")}-{base("F")}'
    ct[f'E{r}'] = f'=1-{base("G")}'; ct[f'F{r}'] = f'=SUM(B{r}:E{r})'
    for col in 'BCDEF': ct[f'{col}{r}'].number_format = PCT; ct[f'{col}{r}'].border = BOX; ct[f'{col}{r}'].alignment = CENTER
CT_LAST = 5+len(order)-1
widths(ct, {'A':18,'B':13,'C':13,'D':13,'E':16,'F':12})
stk = BarChart(); stk.type = 'bar'; stk.grouping = 'percentStacked'; stk.overlap = 100; stk.title = 'Completion timing by university (Fall 2018 cohort)'
stk.add_data(Reference(ct, min_col=2, max_col=5, min_row=4, max_row=CT_LAST), titles_from_data=True)
stk.set_categories(Reference(ct, min_col=1, min_row=5, max_row=CT_LAST))
for ser, col in zip(stk.series, ['A9D0FF','5EA2EA','1F5FB4','D9D9D9']): ser.graphicalProperties.solidFill = col; ser.graphicalProperties.line.solidFill = 'FFFFFF'
stk.gapWidth = 40; stk.y_axis.number_format = '0%'; stk.x_axis.scaling.orientation = 'maxMin'; stk.width = 20; stk.height = 11; stk.legend.position = 'b'; fix_chart(stk)
ct.add_chart(stk, 'H4')

# ---------------- What_If
wi = wb.create_sheet('What_If')
title(wi, 'What-if simulator: impact of higher first-year retention', 'Yellow cells are inputs. Uses the Benchmark regression slope. Illustrative, institution-level estimate.')
rows = [('Select university', 'Cincinnati', None, True),
        ('Retention improvement (percentage points)', 2, '0.0', True),
        ('Current retention (Fall 2018 cohort)', f"=INDEX(Benchmark!$T${FIRST}:$T${LAST},MATCH(C5,Benchmark!$A${FIRST}:$A${LAST},0))", PCT, False),
        ('Current six-year graduation (Fall 2018 cohort)', f"=INDEX(Benchmark!$K${FIRST}:$K${LAST},MATCH(C5,Benchmark!$A${FIRST}:$A${LAST},0))", PCT, False),
        ('Model slope (grad pts per 1 pt retention)', f"=Benchmark!$C${LAST+8}", '0.00', False),
        ('Projected six-year graduation', '=MIN(1,C8+C9*C6/100)', PCT1, False),
        ('Entering class (Fall 2024)', f"=INDEX(Benchmark!$F${FIRST}:$F${LAST},MATCH(C5,Benchmark!$A${FIRST}:$A${LAST},0))", INT, False),
        ('Additional graduates per entering class', '=ROUND(C11*(C10-C8),0)', INT, False),
        ('Additional graduates over 4 entering classes', '=C12*4', INT, False)]
for k, (lab, v, nf, inp) in enumerate(rows):
    r = 5+k; wi[f'A{r}'] = lab; wi[f'A{r}'].font = font(bold=not inp)
    c = wi[f'C{r}']; c.value = v; c.border = BOX; c.font = font(color='0000FF' if inp else '000000', bold=True)
    if inp: c.fill = INPUT
    if nf: c.number_format = nf
wi['E12'] = '=C5&": raising retention by "&TEXT(C6,"0.0")&" pts is associated with about "&TEXT(C12,"#,##0")&" more graduates per entering class."'
wi['E12'].font = font(italic=True, color='1F4A3A', bold=True)
wi['A15'] = 'How to use: pick a university in C5 and type a retention change in C6. Projected values update automatically.'
wi['A16'] = 'Caveat: the slope comes from a 13-university, institution-level comparison; it describes association, not a guaranteed effect.'
for a in ('A15','A16'): wi[a].font = font(italic=True, color='435549')
widths(wi, {'A':46,'B':2,'C':16,'D':2,'E':70})
dv1 = DataValidation(type='list', formula1=f'=Benchmark!$A${FIRST}:$A${LAST}', allow_blank=False); wi.add_data_validation(dv1); dv1.add('C5')
dv2 = DataValidation(type='decimal', operator='between', formula1='0', formula2='10'); wi.add_data_validation(dv2); dv2.add('C6')

# ---------------- QA_Checks
qa = wb.create_sheet('QA_Checks')
title(qa, 'Data quality checks', 'Run before any number reaches leadership. Every check is a live formula on the Data sheets.')
header(qa, 4, ['Check','Result','Expected','Status'])
checks = [
 ('Retention rows (13 universities × 7 years)', f'=COUNTA({R_("A")})', 91),
 ('Graduation rows (13 universities × 4 years)', f'=COUNTA({G_("A")})', 52),
 ('Missing published retention rates', f'=COUNTBLANK({R_("G")})', 0),
 ('Missing six-year graduation rates', f'=COUNTBLANK({G_("G")})', 0),
 ('Retention rates failing recalculation (> 1 pt)', f'=COUNTIF({R_("J")},"CHECK")', 0),
 ('Rates outside 0–100%', f'=COUNTIF({R_("G")},">1")+COUNTIF({R_("G")},"<0")+COUNTIF({G_("G")},">1")+COUNTIF({G_("G")},"<0")', 0),
 ('Graduation timing out of order (4 > 5 or 5 > 6 yr)', f'=SUMPRODUCT(--({G_("E")}>{G_("F")}))+SUMPRODUCT(--({G_("F")}>{G_("G")}))', 0),
 ('Duplicate university-year keys (retention)', f'=SUMPRODUCT(--(COUNTIFS({R_("A")},{R_("A")},{R_("C")},{R_("C")})>1))', 0),
 ('Completion-timing shares that do not sum to 100%', f'=SUMPRODUCT(--(ABS(Completion_Timing!F5:F{CT_LAST}-1)>0.0001))', 0),
]
for k, (lab, fm, exp) in enumerate(checks):
    r = 5+k; qa[f'A{r}'] = lab; qa[f'B{r}'] = fm; qa[f'C{r}'] = exp; qa[f'D{r}'] = f'=IF(B{r}=C{r},"PASS","FAIL")'
    for col in 'ABCD': qa[f'{col}{r}'].border = BOX; qa[f'{col}{r}'].font = font()
    qa[f'B{r}'].alignment = CENTER; qa[f'C{r}'].alignment = CENTER; qa[f'D{r}'].alignment = CENTER
QA_LAST = 5+len(checks)-1
qa[f'A{QA_LAST+2}'] = 'Overall'; qa[f'A{QA_LAST+2}'].font = font(bold=True)
qa[f'D{QA_LAST+2}'] = f'=IF(COUNTIF(D5:D{QA_LAST},"PASS")={len(checks)},"ALL PASS","REVIEW")'; qa[f'D{QA_LAST+2}'].font = font(bold=True); qa[f'D{QA_LAST+2}'].alignment = CENTER
qa.conditional_formatting.add(f'D5:D{QA_LAST+2}', FormulaRule(formula=['ISNUMBER(SEARCH("PASS",D5))'], fill=PatternFill('solid', fgColor='D7F0DD'), font=Font(name=F, color='1E7A3C', bold=True)))
qa.conditional_formatting.add(f'D5:D{QA_LAST+2}', FormulaRule(formula=['OR(D5="FAIL",D5="REVIEW")'], fill=PatternFill('solid', fgColor='FBE0D3'), font=Font(name=F, color='B3400C', bold=True)))
qa[f'A{QA_LAST+4}'] = "Cross-check with UC's published figures (UC Completion Plan 2024): six-year rates 73.0%, 72.1%, 71.5% for Fall 2015–2017 cohorts vs. IPEDS 72%, 72%, 71%; differences reflect IPEDS rounding and cohort definitions."
qa[f'A{QA_LAST+4}'].font = font(italic=True, color='435549')
widths(qa, {'A':52,'B':12,'C':11,'D':12})

# ---------------- Dashboard (first sheet)
db = wb.create_sheet('Dashboard', 0)
db.sheet_view.showGridLines = False
db['B1'] = 'Student Success Benchmarking: Ohio Public Universities'; db['B1'].font = font(size=18, bold=True, color='1F4A3A')
db['B2'] = 'Interactive Excel dashboard · IPEDS (NCES) · Choose a university in the yellow cell; every tile, chart and sentence updates.'; db['B2'].font = font(italic=True, color='435549')
db['B4'] = 'University:'; db['B4'].font = font(bold=True, size=11)
db['C4'] = 'Cincinnati'; db['C4'].fill = INPUT; db['C4'].font = font(bold=True, size=12, color='0000FF'); db['C4'].border = BOX
dv = DataValidation(type='list', formula1=f'=Benchmark!$A${FIRST}:$A${LAST}', allow_blank=False); db.add_data_validation(dv); dv.add('C4')
db['E4'] = f'=INDEX(Data_Retention!$A$5:$A${DR_LAST},1)&""'; db['E4'] = '=C4&" · "&INDEX(Benchmark!$B$5:$B$17,MATCH(C4,Benchmark!$A$5:$A$17,0))&" university"'
db['E4'].font = font(italic=True, color='435549')
M = lambda col: f'INDEX(Benchmark!${col}${FIRST}:${col}${LAST},MATCH($C$4,Benchmark!$A${FIRST}:$A${LAST},0))'
tiles = [('B','First-year retention (F23)', f'={M("C")}', PCT, f'="Rank #"&{M("D")}&" of 13"'),
         ('E','Six-year graduation (F18)', f'={M("K")}', PCT, f'="Rank #"&{M("M")}&" of 13"'),
         ('H','Entering class growth F18→F24', f'={M("G")}', '+0%;-0%;0%', f'="Rank #"&{M("H")}&" of 13"'),
         ('K','Year-five graduation gain', f'={M("O")}', '+0" pts"', f'="4-yr rank #"&{M("L")}&" → 6-yr #"&{M("M")}'),
         ('N','Pell completion gap', f'={M("R")}', '0" pts"', f'="Rank #"&{M("S")}&" (smallest = 1)"')]
for col, lab, val, nf, sub in tiles:
    c2 = chr(ord(col)+1)
    for rr in (6,7,8):
        db.merge_cells(f'{col}{rr}:{c2}{rr}')
        for cc in (col, c2): db[f'{cc}{rr}'].fill = TILE
    db[f'{col}6'] = lab; db[f'{col}6'].font = font(size=9, color='435549'); db[f'{col}6'].alignment = CENTER
    db[f'{col}7'] = val; db[f'{col}7'].number_format = nf; db[f'{col}7'].font = font(size=20, bold=True, color='1F4A3A'); db[f'{col}7'].alignment = CENTER
    db[f'{col}8'] = sub; db[f'{col}8'].font = font(size=9, bold=True, color='1F5FB4'); db[f'{col}8'].alignment = CENTER
db.row_dimensions[7].height = 32
db['B10'] = ('="So what: "&$C$4&" retained "&TEXT('+M("C")+',"0%")&" of its Fall 2023 first-year students (rank #"&'+M("D")+'&") and graduated "&TEXT('+M("K")+',"0%")&" of its Fall 2018 cohort within six years, "&TEXT(ABS('+M("V")+'),"0.0")&" pts "&IF('+M("V")+'>=0,"above","below")&" what its retention predicts."')
db['B10'].font = font(bold=True, color='1F4A3A', size=11); db.merge_cells('B10:O10'); db['B10'].alignment = Alignment(wrap_text=True, vertical='center'); db.row_dimensions[10].height = 34
# chart data block (columns R:U)
db['X4'] = 'Chart data (formulas)'; db['X4'].font = font(bold=True, color='435549')
header(db, 5, ['Entering fall','Selected','Ohio (weighted)'], start=24)
for j, y in enumerate(yrs):
    r = 6+j; col = chr(66+j)
    db[f'X{r}'] = f'Fall {y}'
    db[f'Y{r}'] = f'=INDEX(Retention_Trend!{col}$5:{col}${RT_LAST},MATCH($C$4,Retention_Trend!$A$5:$A${RT_LAST},0))'
    db[f'Z{r}'] = f'=Retention_Trend!{col}${ohio}'
    for cc in 'YZ': db[f'{cc}{r}'].number_format = PCT1
TL = 6+len(yrs)-1
header(db, TL+2, ['Completion','Selected','Ohio average'], start=24)
for k, (lab, col) in enumerate([('Within 4 yrs','I'),('Within 5 yrs','J'),('Within 6 yrs','K'),('Pell (6 yr)','P'),('Neither (6 yr)','Q')]):
    r = TL+3+k; db[f'X{r}'] = lab; db[f'Y{r}'] = f'={M(col)}'; db[f'Z{r}'] = f'=Benchmark!{col}{s1}'
    for cc in 'YZ': db[f'{cc}{r}'].number_format = PCT
CL = TL+3+4
widths(db, {'A':2,'B':14,'C':16,'D':2,'E':14,'F':12,'G':2,'H':14,'I':12,'J':2,'K':14,'L':12,'M':2,'N':14,'O':12,'X':14,'Y':11,'Z':14})
lc = LineChart(); lc.title = 'First-year retention: selected vs. Ohio (weighted)'; lc.y_axis.number_format = '0%'
lc.add_data(Reference(db, min_col=25, max_col=26, min_row=5, max_row=TL), titles_from_data=True); lc.set_categories(Reference(db, min_col=24, min_row=6, max_row=TL))
lc.series[0].graphicalProperties.line.solidFill = '257DE0'; lc.series[0].graphicalProperties.line.width = 32000; lc.series[0].marker = Marker('circle', size=7)
lc.series[1].graphicalProperties.line.solidFill = '1F2E27'; lc.series[1].graphicalProperties.line.dashStyle = 'dash'
lc.y_axis.scaling.min = 0.4; lc.y_axis.scaling.max = 1.0; lc.width = 17; lc.height = 9; lc.legend.position = 'b'; fix_chart(lc)
db.add_chart(lc, 'B12')
bc = BarChart(); bc.type = 'col'; bc.title = 'Graduation within 4 / 5 / 6 years: selected vs. Ohio average'
bc.add_data(Reference(db, min_col=25, max_col=26, min_row=TL+2, max_row=TL+5), titles_from_data=True); bc.set_categories(Reference(db, min_col=24, min_row=TL+3, max_row=TL+5))
bc.series[0].graphicalProperties.solidFill = '257DE0'; bc.series[1].graphicalProperties.solidFill = 'B9BFC9'
bc.y_axis.number_format = '0%'; bc.y_axis.scaling.min = 0; bc.y_axis.scaling.max = 1; bc.dataLabels = DataLabelList(); bc.dataLabels.showVal = True
bc.width = 15; bc.height = 9; bc.legend.position = 'b'; fix_chart(bc)
db.add_chart(bc, 'J12')
pc = BarChart(); pc.type = 'col'; pc.title = 'Six-year graduation: Pell vs. neither Pell nor Sub. Loan'
pc.add_data(Reference(db, min_col=25, max_col=26, min_row=TL+2, max_row=TL+2), titles_from_data=True)
pc = BarChart(); pc.type = 'col'; pc.title = 'Six-year graduation: Pell vs. neither Pell nor Sub. Loan'
pc.add_data(Reference(db, min_col=25, max_col=26, min_row=TL+6, max_row=TL+7), titles_from_data=False)
pc.series[0].tx = None
from openpyxl.chart.series import SeriesLabel
pc.series[0].tx = SeriesLabel(v='Selected'); pc.series[1].tx = SeriesLabel(v='Ohio average')
pc.set_categories(Reference(db, min_col=24, min_row=TL+6, max_row=TL+7))
pc.series[0].graphicalProperties.solidFill = '257DE0'; pc.series[1].graphicalProperties.solidFill = 'B9BFC9'
pc.y_axis.number_format = '0%'; pc.y_axis.scaling.min = 0; pc.y_axis.scaling.max = 1; pc.dataLabels = DataLabelList(); pc.dataLabels.showVal = True
pc.width = 15; pc.height = 9; pc.legend.position = 'b'; fix_chart(pc)
db.add_chart(pc, 'J31')
sc2 = ScatterChart(); sc2.title = 'Expected vs. actual six-year graduation (all 13)'; sc2.x_axis.title = 'Expected from retention'; sc2.y_axis.title = 'Actual'
s2 = Series(Reference(bm, min_col=11, min_row=FIRST, max_row=LAST), Reference(bm, min_col=21, min_row=FIRST, max_row=LAST), title='Universities')
s2.marker = Marker('circle', size=8); s2.marker.graphicalProperties.solidFill = '2DB88A'; s2.marker.graphicalProperties.line.solidFill = 'FFFFFF'; s2.graphicalProperties.line.noFill = True
sc2.series.append(s2); sc2.x_axis.number_format = '0%'; sc2.y_axis.number_format = '0%'
for ax in (sc2.x_axis, sc2.y_axis): ax.scaling.min = 0.2; ax.scaling.max = 0.95
sc2.legend = None; sc2.width = 17; sc2.height = 9; fix_chart(sc2)
db.add_chart(sc2, 'B31')

# ---------------- Findings
fd = wb.create_sheet('Findings', 1)
fd.sheet_view.showGridLines = False
title(fd, 'Key findings and recommendations for leadership', 'Numbers are linked to the Benchmark sheet, so they update with the data.')
B = lambda col, s='Cincinnati': f'INDEX(Benchmark!${col}${FIRST}:${col}${LAST},MATCH("{s}",Benchmark!$A${FIRST}:$A${LAST},0))'
lines = [
 ('FINDING 1 · Retention is the strongest early signal', f'="Across the 13 universities, first-year retention of the Fall 2018 cohort explains "&TEXT(Benchmark!C{LAST+7},"0%")&" of the variation in its six-year graduation (r = "&TEXT(Benchmark!C{LAST+6},"0.00")&"). Each extra point of retention lines up with about "&TEXT(Benchmark!C{LAST+8},"0.0")&" points of graduation."'),
 ('FINDING 2 · UC grew fastest while holding retention', f'="UC\'s entering class grew "&TEXT({B("G")},"0%")&" (Fall 2018 to Fall 2024), rank #"&{B("H")}&" in Ohio, versus "&TEXT(Benchmark!G{s1},"+0.0%")&" for all 13 combined. Retention held at "&TEXT({B("C")},"0%")&" (rank #"&{B("D")}&")."'),
 ('FINDING 3 · The four-year rate understates UC', f'="UC graduates "&TEXT({B("I")},"0%")&" in four years (rank #"&{B("L")}&") but "&TEXT({B("J")},"0%")&" in five and "&TEXT({B("K")},"0%")&" in six (rank #"&{B("M")}&"). Its year-five gain of "&TEXT({B("O")},"0")&" pts is the largest in Ohio, consistent with five-year co-op programs."'),
 ('FINDING 4 · Completion gaps are narrowing at UC', f'="Pell recipients at UC graduate at "&TEXT({B("P")},"0%")&" vs. "&TEXT({B("Q")},"0%")&" for students with neither Pell nor a Subsidized Loan, a "&TEXT({B("R")},"0")&"-pt gap (rank #"&{B("S")}&" smallest). Across Ohio, gaps range from "&TEXT(MIN(Benchmark!R{FIRST}:R{LAST}),"0")&" to "&TEXT(MAX(Benchmark!R{FIRST}:R{LAST}),"0")&" pts."'),
 ('FINDING 5 · Most non-completers are lost after year one', "=SUBSTITUTE(Insights!A20,\"Insight: \",\"\")"),
 ('FINDING 6 · Enrollment is consolidating', "=SUBSTITUTE(Insights!A56,\"Insight: \",\"\")"),
 ('FINDING 7 · Growth has not cost much retention', "=SUBSTITUTE(Insights!A78,\"Insight: \",\"\")"),
 ('RECOMMENDATION 1', '="Use first-year retention as the early-warning metric, with term-by-term persistence reports by college and student group."'),
 ('RECOMMENDATION 2', '="Grow advising and first-year support capacity with the entering class; track second-year persistence for the Fall 2022–2024 cohorts."'),
 ('RECOMMENDATION 3', '="Report five- and six-year graduation rates alongside the four-year rate in benchmarks and board materials."'),
 ('RECOMMENDATION 4', '="Use student-level data to understand completion gaps by student group, and learn from peers with the smallest gaps (Miami, Ohio State)."'),
 ('WHAT-IF', f'=What_If!E12'),
]
r = 4
for lab, fm in lines:
    fd[f'A{r}'] = lab; fd[f'A{r}'].font = font(bold=True, color='1F4A3A', size=11)
    fd[f'A{r+1}'] = fm; fd[f'A{r+1}'].font = font(size=10); fd[f'A{r+1}'].alignment = Alignment(wrap_text=True, vertical='top')
    fd.merge_cells(f'A{r+1}:L{r+1}'); fd.row_dimensions[r+1].height = 42
    r += 3
widths(fd, {c: 12 for c in 'ABCDEFGHIJKL'})


# ---------------- Insights (critical thinking)
it = wb.create_sheet('Insights', 2)
it.sheet_view.showGridLines = False
title(it, 'Deeper insights: beyond the headline rates', 'Four analyses that test the headline findings. All values are formulas linked to Benchmark and the Data sheets.')
rd = {s: float(ret[(ret.short==s)&(ret.year==2019)].RET_PCF.iloc[0]) for s in S}
g6 = {s: float(gr[(gr.short==s)&(gr.year==2024)].GBA6RTT.iloc[0]) for s in S}
BM = lambda col, a: f'INDEX(Benchmark!${col}${FIRST}:${col}${LAST},MATCH({a},Benchmark!$A${FIRST}:$A${LAST},0))'
# A. Leakage
it['A4'] = 'A. Where students are lost: before or after year one? (Fall 2018 cohort)'; it['A4'].font = font(bold=True, size=12, color='1F4A3A')
header(it, 5, ['University','Graduated within 6 yrs','Returned for year 2, no degree in 6 yrs','Left after year 1','Share of non-completers lost AFTER year 1'])
lorder = sorted(S, key=lambda s: -(rd[s]-g6[s]))
for i, u in enumerate(lorder):
    r = 6+i; it[f'A{r}'] = u; it[f'A{r}'].font = font(color='0000FF')
    it[f'B{r}'] = f'={BM("K", f"$A{r}")}'; it[f'C{r}'] = f'={BM("T", f"$A{r}")}-B{r}'; it[f'D{r}'] = f'=1-{BM("T", f"$A{r}")}'
    it[f'E{r}'] = f'=IFERROR(C{r}/(C{r}+D{r}),"")'
    for col in 'BCDE': it[f'{col}{r}'].number_format = PCT; it[f'{col}{r}'].border = BOX; it[f'{col}{r}'].alignment = CENTER
LA = 6+len(lorder)-1
it.conditional_formatting.add(f'C6:C{LA}', DataBarRule(start_type='num', start_value=0, end_type='max', color='F4A261'))
it.conditional_formatting.add(f'E6:E{LA}', ColorScaleRule(start_type='min', start_color='FFFFFF', end_type='max', end_color='F4A261'))
ch = BarChart(); ch.type = 'bar'; ch.grouping = 'percentStacked'; ch.overlap = 100; ch.title = 'Outcome of every entering student (Fall 2018 cohort)'
ch.add_data(Reference(it, min_col=2, max_col=4, min_row=5, max_row=LA), titles_from_data=True); ch.set_categories(Reference(it, min_col=1, min_row=6, max_row=LA))
for ser, col in zip(ch.series, ['1F5FB4','F4A261','B3400C']): ser.graphicalProperties.solidFill = col; ser.graphicalProperties.line.solidFill = 'FFFFFF'
ch.gapWidth = 40; ch.y_axis.number_format = '0%'; ch.x_axis.scaling.orientation = 'maxMin'; ch.width = 19; ch.height = 10; ch.legend.position = 'b'; fix_chart(ch)
it.add_chart(ch, 'G4')
it[f'A{LA+2}'] = f'="Insight: At Cincinnati, "&TEXT({BM("T",chr(34)+"Cincinnati"+chr(34))}-{BM("K",chr(34)+"Cincinnati"+chr(34))},"0%")&" of students returned for year two but did not finish within six years, versus "&TEXT(1-{BM("T",chr(34)+"Cincinnati"+chr(34))},"0%")&" who left after year one. More than half of non-completers are lost AFTER year one, so first-year retention alone is not enough: second- and third-year persistence also need monitoring."'
it[f'A{LA+2}'].font = font(bold=True, color='1F4A3A'); it.merge_cells(f'A{LA+2}:E{LA+4}'); it[f'A{LA+2}'].alignment = Alignment(wrap_text=True, vertical='top')
# B. Over/under performers
b0 = LA+7
it[f'A{b0}'] = 'B. Who graduates more (or fewer) students than their retention predicts?'; it[f'A{b0}'].font = font(bold=True, size=12, color='1F4A3A')
header(it, b0+1, ['University','Actual − expected (pts)','Above expected','Below expected'])
vres = {s: g6[s] - (100*float(0)) for s in S}
import numpy as np
x = np.array([rd[s] for s in S]); y = np.array([g6[s] for s in S]); sl, ic = np.polyfit(x, y, 1)
rorder = sorted(S, key=lambda s: -(g6[s] - (sl*rd[s]+ic)))
for i, u in enumerate(rorder):
    r = b0+2+i; it[f'A{r}'] = u; it[f'A{r}'].font = font(color='0000FF')
    it[f'B{r}'] = f'={BM("V", f"$A{r}")}'; it[f'C{r}'] = f'=MAX(0,B{r})'; it[f'D{r}'] = f'=MIN(0,B{r})'
    for col in 'BCD': it[f'{col}{r}'].number_format = '+0.0;-0.0;0.0'; it[f'{col}{r}'].border = BOX; it[f'{col}{r}'].alignment = CENTER
LB = b0+2+len(rorder)-1
rc = BarChart(); rc.type = 'bar'; rc.grouping = 'clustered'; rc.overlap = 100; rc.title = 'Six-year graduation vs. what retention predicts (pts)'
rc.add_data(Reference(it, min_col=3, max_col=4, min_row=b0+1, max_row=LB), titles_from_data=True); rc.set_categories(Reference(it, min_col=1, min_row=b0+2, max_row=LB))
rc.series[0].graphicalProperties.solidFill = '1F5FB4'; rc.series[1].graphicalProperties.solidFill = 'E8590C'
rc.gapWidth = 40; rc.x_axis.scaling.orientation = 'maxMin'; rc.x_axis.tickLblPos = 'low'; rc.y_axis.number_format = '+0;-0;0'; rc.width = 19; rc.height = 10; rc.legend.position = 'b'; fix_chart(rc)
it.add_chart(rc, f'G{b0}')
it[f'A{LB+2}'] = ('Insight: Ohio State, Miami and Central State graduate more students than their retention predicts; Shawnee State, Cleveland State and '
                  'Youngstown State graduate fewer, which points to losses in later years. Cincinnati performs close to expectation. '
                  'These are the peers to study for upper-year persistence practices.')
it[f'A{LB+2}'].font = font(bold=True, color='1F4A3A'); it.merge_cells(f'A{LB+2}:E{LB+4}'); it[f'A{LB+2}'].alignment = Alignment(wrap_text=True, vertical='top')
# C. Concentration
c0 = LB+7
it[f'A{c0}'] = "C. Concentration: Ohio State and UC's share of all new students at Ohio's public universities"; it[f'A{c0}'].font = font(bold=True, size=12, color='1F4A3A')
header(it, c0+1, ['Fall','Ohio State','Cincinnati','Other 11 universities','Ohio State + UC'])
for i, y in enumerate(range(2018, 2025)):
    r = c0+2+i; it[f'A{r}'] = y; it[f'A{r}'].font = font(color='0000FF')
    tot = f'SUMIFS({R_("K")},{R_("C")},$A{r})'
    it[f'B{r}'] = f'=SUMIFS({R_("K")},{R_("A")},"Ohio State",{R_("C")},$A{r})/{tot}'
    it[f'C{r}'] = f'=SUMIFS({R_("K")},{R_("A")},"Cincinnati",{R_("C")},$A{r})/{tot}'
    it[f'D{r}'] = f'=1-B{r}-C{r}'; it[f'E{r}'] = f'=B{r}+C{r}'
    for col in 'BCDE': it[f'{col}{r}'].number_format = PCT1; it[f'{col}{r}'].border = BOX; it[f'{col}{r}'].alignment = CENTER
LC = c0+2+6
cc = BarChart(); cc.type = 'col'; cc.grouping = 'percentStacked'; cc.overlap = 100; cc.title = "Share of Ohio's new first-time students, Fall 2018–2024"
cc.add_data(Reference(it, min_col=2, max_col=4, min_row=c0+1, max_row=LC), titles_from_data=True); cc.set_categories(Reference(it, min_col=1, min_row=c0+2, max_row=LC))
for ser, col in zip(cc.series, ['BB0000','1F5FB4','C9D1C6']): ser.graphicalProperties.solidFill = col; ser.graphicalProperties.line.solidFill = 'FFFFFF'
cc.gapWidth = 40; cc.y_axis.number_format = '0%'; cc.width = 19; cc.height = 10; cc.legend.position = 'b'; fix_chart(cc)
it.add_chart(cc, f'G{c0}')
it[f'A{LC+2}'] = f'="Insight: Ohio State and UC enrolled "&TEXT(E{c0+2},"0.0%")&" of new students in Fall 2018 and "&TEXT(E{LC},"0.0%")&" in Fall 2024. UC alone rose from "&TEXT(C{c0+2},"0.0%")&" to "&TEXT(C{LC},"0.0%")&". Enrollment is consolidating at the two largest research universities while most regional publics shrink."'
it[f'A{LC+2}'].font = font(bold=True, color='1F4A3A'); it.merge_cells(f'A{LC+2}:E{LC+4}'); it[f'A{LC+2}'].alignment = Alignment(wrap_text=True, vertical='top')
# D. Growth vs retention
d0 = LC+7
it[f'A{d0}'] = 'D. Did fast growth cost retention?'; it[f'A{d0}'].font = font(bold=True, size=12, color='1F4A3A')
header(it, d0+1, ['University','Class growth F18→F24','Retention change F17→F23 (pts)'])
for i, u in enumerate(S):
    r = d0+2+i; it[f'A{r}'] = u; it[f'A{r}'].font = font(color='0000FF')
    it[f'B{r}'] = f'={BM("G", f"$A{r}")}'; it[f'C{r}'] = f'=INDEX(Retention_Trend!$I$5:$I${RT_LAST},MATCH($A{r},Retention_Trend!$A$5:$A${RT_LAST},0))'
    it[f'B{r}'].number_format = '+0%;-0%;0%'; it[f'C{r}'].number_format = '+0;-0;0'
    for col in 'BC': it[f'{col}{r}'].border = BOX; it[f'{col}{r}'].alignment = CENTER
LD = d0+2+len(S)-1
it[f'A{LD+1}'] = 'Correlation'; it[f'A{LD+1}'].font = font(bold=True); it[f'B{LD+1}'] = f'=CORREL(B{d0+2}:B{LD},C{d0+2}:C{LD})'; it[f'B{LD+1}'].number_format = '0.00'
gs = ScatterChart(); gs.title = 'Class growth vs. retention change'; gs.x_axis.title = 'Entering class growth, F18→F24'; gs.y_axis.title = 'Retention change (pts)'
sg = Series(Reference(it, min_col=3, min_row=d0+2, max_row=LD), Reference(it, min_col=2, min_row=d0+2, max_row=LD), title='Universities')
sg.marker = Marker('circle', size=8); sg.marker.graphicalProperties.solidFill = '2DB88A'; sg.marker.graphicalProperties.line.solidFill = 'FFFFFF'; sg.graphicalProperties.line.noFill = True
gs.series.append(sg); gs.x_axis.number_format = '0%'; gs.legend = None; gs.width = 19; gs.height = 10; fix_chart(gs)
it.add_chart(gs, f'G{d0}')
it[f'A{LD+3}'] = f'="Insight: Growth and retention change are only weakly related (r = "&TEXT(B{LD+1},"0.00")&"). UC (+23% class) and Ohio State (+20%) each slipped just 1 pt in retention, while shrinking universities did not gain much retention. Growth has not come at a large retention cost, but capacity must keep pace."'
it[f'A{LD+3}'].font = font(bold=True, color='1F4A3A'); it.merge_cells(f'A{LD+3}:E{LD+5}'); it[f'A{LD+3}'].alignment = Alignment(wrap_text=True, vertical='top')
widths(it, {'A':20,'B':16,'C':20,'D':16,'E':22})
# ---------------- Read_Me
rm = wb.create_sheet('Read_Me', 2)
rm.sheet_view.showGridLines = False
title(rm, 'About this workbook', 'Ibrahima Aaquil, M.S. · M.S. in Engineering, Data Analytics · medina19aaquil@gmail.com')
guide = [('Dashboard','Interactive view: pick a university in the yellow cell; tiles, charts and the summary sentence update.'),
         ('Findings','Findings and recommendations with numbers linked live to the Benchmark sheet.'),
         ('Benchmark','Peer table with SUMIFS lookups, ranks, rank shift, Pell gaps, and a regression model (SLOPE, INTERCEPT, CORREL, RSQ) giving expected vs. actual graduation.'),
         ('Insights','Critical-thinking analyses: where students are lost (before vs. after year one), over/under-performers vs. the model, enrollment concentration, and growth vs. retention.'),
         ('Retention_Trend','Heatmap of retention by entering cohort, with cohort-weighted Ohio rate.'),
         ('Completion_Timing','100% stacked view of when students finish: 4 years, year 5, year 6, or not within 6 years.'),
         ('What_If','Simulator: projected graduation and additional graduates from a retention improvement.'),
         ('QA_Checks','Nine automated data-quality checks (completeness, ranges, recalculation, duplicates, ordering).'),
         ('Data_Retention / Data_Graduation','Source data from IPEDS (blue) with formula columns (black): recalculated rates, QA flags, gains and gaps.'),
         ('Sources','IPEDS Complete Data Files (NCES): HD2023, EF2018D–EF2024D, DRVGR2021–DRVGR2024. Revised (_rv) files used where available. 13 Ohio public main-campus universities with first-time undergraduates (NEOMED excluded as graduate-only).'),
         ('Color conventions','Blue text = source values; black = formulas; yellow fill = inputs you can change.'),
         ('Companion web dashboard','https://aaquil10.github.io/portfolio/ir-dashboard/')]
header(rm, 4, ['Sheet','What it contains'])
for k, (a, b) in enumerate(guide):
    rr = 5+k; rm[f'A{rr}'] = a; rm[f'A{rr}'].font = font(bold=True); rm[f'A{rr}'].alignment = Alignment(vertical='top'); rm[f'B{rr}'] = b; rm[f'B{rr}'].alignment = Alignment(wrap_text=True, vertical='top')
    rm.row_dimensions[rr].height = 30
rm.column_dimensions['A'].width = 30; rm.column_dimensions['B'].width = 110
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None and c.font.name != F: c.font = font()
for ws in wb.worksheets:
    ws.page_setup.orientation = 'landscape'; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.print_options.horizontalCentered = True
order = ['Read_Me','Dashboard','Findings','Insights','Benchmark','Retention_Trend','Completion_Timing','What_If','QA_Checks','Data_Retention','Data_Graduation']
wb._sheets = [wb[n] for n in order]
wb.active = 1
for ws in wb.worksheets: ws.sheet_view.tabSelected = (ws.title == 'Dashboard')
wb.save(OUT); print('saved', OUT)
