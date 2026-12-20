"""Build units/asw-01-par-par-leveraged/asw_par_par_lev.xlsx (all formulas visible).

Sheets: 说明 | 1 ASW三种算法 (S&B Table 5.5/5.6) | 2 G1两条腿复现 | 3 风险报告对照 |
        4 教科书ASW对比 | 5 杠杆2.5x
Discount factors in sheet 2 are transcribed from the G1 screenshot (5 dp).
"""
import pathlib as _p
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L

OUT = str(_p.Path(__file__).resolve().parents[1] / 'units/asw-01-par-par-leveraged/asw_par_par_lev.xlsx')
wb = Workbook()
F = 'Arial'
BLUE = Font(name=F, color='0000FF'); BLACK = Font(name=F); GREEN = Font(name=F, color='008000')
BOLD = Font(name=F, bold=True); TITLE = Font(name=F, bold=True, size=14, color='1F4E78')
NOTE = Font(name=F, italic=True, color='595959'); LINK = Font(name=F, color='0563C1', underline='single')
HDR = Font(name=F, bold=True, color='FFFFFF'); HFILL = PatternFill('solid', fgColor='1F4E78')
YEL = PatternFill('solid', fgColor='FFFF00'); OKF = PatternFill('solid', fgColor='E2EFDA'); KEYF = PatternFill('solid', fgColor='DDEBF7')
WRAP = Alignment(wrap_text=True, vertical='top'); CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
thin = Side(style='thin', color='BFBFBF'); BOX = Border(top=thin, bottom=thin, left=thin, right=thin)
PCT = '0.0000%'; PCT2 = '0.00%'; DFM = '0.00000'; GBP = '#,##0;(#,##0);-'; NUM = '#,##0.0000'; BPF = '0.00" bp"'; DT = 'dd/mm/yyyy'

TOC = []
def ws_new(sname, title, concept, widths, freeze=None):
    ws = wb.create_sheet(sname); TOC.append((sname, title))
    ws['A1'] = title; ws['A1'].font = TITLE
    c = ws['A2']; c.value = concept; c.font = NOTE; c.alignment = WRAP
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max(8, len(widths)))
    ws.row_dimensions[2].height = 75
    for i, w in enumerate(widths, 1): ws.column_dimensions[L(i)].width = w
    b = ws.cell(1, 8, '← 返回说明'); b.hyperlink = "#'说明'!A1"; b.font = LINK
    if freeze: ws.freeze_panes = freeze
    ws.sheet_view.showGridLines = False
    return ws

def hdr(ws, row, labels, col=1, height=34):
    for j, t in enumerate(labels):
        c = ws.cell(row, col + j, t); c.font = HDR; c.fill = HFILL; c.alignment = CENTER; c.border = BOX
    ws.row_dimensions[row].height = height

def inp(ws, ref, v, fmt=None):
    c = ws[ref]; c.value = v; c.font = BLUE; c.fill = YEL; c.border = BOX
    if fmt: c.number_format = fmt
    return c

def f(ws, ref, v, fmt=None, font=BLACK, fill=None):
    c = ws[ref]; c.value = v; c.font = font; c.border = BOX
    if fmt: c.number_format = fmt
    if fill: c.fill = fill
    return c

def lab(ws, ref, t, font=BOLD):
    c = ws[ref]; c.value = t; c.font = font; c.alignment = Alignment(vertical='top', wrap_text=False)
    return c

def note(ws, ref, t, merge_to=None, h=None):
    c = ws[ref]; c.value = t; c.font = NOTE; c.alignment = WRAP
    if isinstance(t, str) and t.startswith('='): c.data_type = 's'
    if merge_to: ws.merge_cells(f'{ref}:{merge_to}')
    if h: ws.row_dimensions[c.row].height = h

def check(ws, ref, formula):
    return f(ws, ref, formula, font=GREEN, fill=OKF)

intro = wb.active; intro.title = '说明'

# =====================================================================
# 1  ASW three methods on the S&B example
# =====================================================================
ws = ws_new('1 ASW三种算法', '1. 资产互换（ASW）的三种报价：yield/yield、par/par、market value',
    '复现 Schofield & Bowler 5.3.8（pp. 167–170）表 5.5 和 5.6：10 年期 5% 国债，国债曲线平 3%，互换曲线平 3.5%（书里是 LIBOR，今天对应 SONIA/SOFR）。'
    '核心公式：投资者按 100 买入债券并支付债券票息、收 浮动 + s。公平条件 100 = 脏价 + 互换 PV，推出 s = (B_swap − P) / A_float。'
    'B_swap = 用互换曲线贴现债券自己的现金流；A_float = 浮动腿年金 Σ α_i·D_i。s > 0 说明债券相对互换便宜。',
    [8, 12, 12, 13, 12, 12, 13, 13, 13, 4, 30, 14], freeze='A12')
lab(ws, 'A4', '输入'); 
for r, (t, v, fm) in enumerate([('国债曲线（平，年复利）', 0.03, PCT), ('互换曲线（平，年复利）', 0.035, PCT), ('债券票息', 0.05, PCT), ('面值', 100, NUM)], start=5):
    lab(ws, f'A{r}', t, BLACK); inp(ws, f'D{r}', v, fm)
hdr(ws, 11, ['年', '国债 DF', '债券现金流', 'PV（国债曲线）', '互换 DF', '固定腿（付票息）', '固定腿 PV', '浮动腿 PV（不含利差）=D(t−1)−D(t)', '年金 α·D'])
for i in range(1, 11):
    r = 11 + i
    f(ws, f'A{r}', i)
    f(ws, f'B{r}', f'=(1+$D$5)^-A{r}', DFM)
    f(ws, f'C{r}', f'=$D$8*$D$7+IF(A{r}=10,$D$8,0)', NUM)
    f(ws, f'D{r}', f'=C{r}*B{r}', NUM)
    f(ws, f'E{r}', f'=(1+$D$6)^-A{r}', DFM)
    f(ws, f'F{r}', f'=-$D$8*$D$7', NUM)
    f(ws, f'G{r}', f'=F{r}*E{r}', NUM)
    f(ws, f'H{r}', f'=$D$8*({"1" if i == 1 else f"E{r-1}"}-E{r})', NUM)
    f(ws, f'I{r}', f'=1*E{r}', DFM)
r = 22
lab(ws, f'A{r}', '合计'); f(ws, f'D{r}', '=SUM(D12:D21)', NUM, BOLD, KEYF); f(ws, f'G{r}', '=SUM(G12:G21)', NUM); f(ws, f'H{r}', '=SUM(H12:H21)', NUM); f(ws, f'I{r}', '=SUM(I12:I21)', DFM)
lab(ws, 'K12', '结果'); 
rows = [
 ('脏价 P（国债曲线）', '=D22', NUM),
 ('B_swap：债券现金流用互换曲线贴现', '=SUMPRODUCT(C12:C21,E12:E21)', NUM),
 ('浮动腿年金 A_float', '=I22', DFM),
 ('① Par/par ASW = (B_swap − P)/(100·A)', '=(L14-L13)/(D8*L15)', PCT),
 ('   书上 −0.5514%，核对', '=IF(ABS(L16+0.005514)<0.0000005,"✓","✗")', None),
 ('② Market value ASW = (B_swap − P)/(P·A)', '=(L14-L13)/(L13*L15)', PCT),
 ('   书上 −0.4710%，核对', '=IF(ABS(L18+0.00471)<0.0000005,"✓","✗")', None),
 ('   Gale (2006)：MV = PP × 100/P', '=L16*D8/L13', PCT),
 ('③ Yield/yield（I-spread）= 债券收益率 − 互换率', '=D5-D6', PCT),
 ('整体核对：P + 互换PV = 100（par/par）', '=L13+(G22+H22+L16*D8*L15)', NUM),
]
for k, (t, v, fm) in enumerate(rows):
    rr = 13 + k
    lab(ws, f'K{rr}', t, BLACK)
    c = f(ws, f'L{rr}', v, fm, font=GREEN if '核对' in t else BLACK, fill=OKF if '核对' in t else (KEYF if t.startswith(('①', '②', '③')) else None))
ws.column_dimensions['K'].width = 44
note(ws, 'A25', '读法：投资者按 100 买入一只值 117.06 的债，等于白送了 17.06；这 17.06 要通过每年少收 55.14bp 的浮动利率还回去。'
     '所以溢价债的 par/par 利差比 market value 更负（17.06 摊在 100 上 vs 摊在 117.06 上）。折价债（比如 UKT 4¼ 49，脏价约 90）正好相反：'
     '投资者多付了约 9.5，dealer 欠投资者这笔钱，通过更高的 s 每年还；这就是 par/par 对折价债会产生“投资者对 dealer 的对手方敞口”的原因。', 'L25', 70)

# =====================================================================
# 2  G1 legs reproduction
# =====================================================================
dfA = [0.97805,0.95487,0.93225,0.91056,0.89005,0.86990,0.85071,0.83184,0.81353,0.79552,0.77771,0.76029,0.74296,0.72594,0.70891,0.69219,0.67581,0.65934,0.64312,0.62728,0.61156,0.59616,0.58122,0.56657,0.55194,0.53761,0.52366,0.51006,0.49689,0.48399,0.47144,0.45915,0.44724,0.43558,0.42423,0.41316,0.40245,0.39196,0.38179,0.37184,0.36257,0.35347,0.34461,0.33596,0.32758,0.31937]
datesA = [date(y, m, 7) for y in range(2027, 2050) for m in (6, 12)]
datesB = [date(2026,12,7),date(2027,12,7),date(2028,12,7),date(2029,12,7),date(2030,12,9),date(2031,12,8),date(2032,12,7),date(2033,12,7),date(2034,12,7),date(2035,12,7),date(2036,12,8),date(2037,12,7),date(2038,12,7),date(2039,12,7),date(2040,12,7),date(2041,12,9),date(2042,12,8),date(2043,12,7),date(2044,12,7),date(2045,12,7),date(2046,12,7),date(2047,12,9),date(2048,12,7),date(2049,12,7)]
dfB = [0.99967,0.95487,0.91056,0.86990,0.83184,0.79542,0.76029,0.72594,0.69219,0.65936,0.62720,0.59616,0.56657,0.53761,0.51006,0.48385,0.45908,0.43558,0.41316,0.39196,0.37184,0.35338,0.33596,0.31937]

ws = ws_new('2 G1两条腿复现', '2. 复现 G1 模型：Par-Par-ASW-Lev2.5X-GBP-UKT 4¼ 07/12/49',
    '黄色蓝字 = 从截图抄下来的输入（DF 截图只显示 5 位小数，所以 PV 和截图差几十到一百多英镑）。其余全是公式。'
    '从数据反推的约定：估值日 2026-12-04；t = 天数/365；零息利率年复利 z = DF^(−1/t) − 1；1bp 平移 = 每个零息利率 +1bp 后重算 DF（截图里的“Funding spread 0.01%”）。'
    'A 腿 = 债券现金流（半年 4.25%，最后还本 1000 万）；B 腿 = 年付 0.496%、ACT/365F（365 天 49,600，366 天 49,736，367 天 49,872，364 天 49,464），最后还本 1000 万，第一期从 2025-12-07 起息。',
    [12, 13, 9, 9, 13, 9, 13, 9, 9, 13, 3, 12, 13, 9, 9, 13, 9, 13, 9, 9, 13], freeze='A13')
lab(ws, 'A4', '输入')
lab(ws, 'A5', '估值日', BLACK); inp(ws, 'C5', date(2026, 12, 4), DT)
lab(ws, 'A6', '名义本金', BLACK); inp(ws, 'C6', 10_000_000, GBP)
lab(ws, 'A7', '债券票息（半年付）', BLACK); inp(ws, 'C7', 0.0425, PCT)
lab(ws, 'A8', 'B 腿固定利率（年付 ACT/365F）', BLACK); inp(ws, 'C8', 0.00496, PCT)
lab(ws, 'A9', '平移（bp）', BLACK); inp(ws, 'C9', 1, '0.00')
lab(ws, 'A10', 'B 腿起息日', BLACK); inp(ws, 'C10', date(2025, 12, 7), DT)
hdrs = ['支付日', '现金流', 't（年）', 'DF（截图）', 'PV', '零息 z', '平移后 DF', '平移后 PV']
lab(ws, 'A11', 'A 腿：Pay-Sell（债券现金流）'); lab(ws, 'L11', 'B 腿：Receive-Buy（0.496% 年付 + 还本）')
hdr(ws, 12, hdrs[:2] + ['应计天数'] + hdrs[2:], 1)
hdr(ws, 12, hdrs[:2] + ['应计天数'] + hdrs[2:], 12)
# A leg: coupon rows + principal row
rA0 = 13
for i, (d, df) in enumerate(zip(datesA, dfA)):
    r = rA0 + i
    inp(ws, f'A{r}', d, DT); ws[f'A{r}'].fill = PatternFill(None)
    f(ws, f'B{r}', '=$C$6*$C$7/2', GBP)
    f(ws, f'C{r}', '=A{0}-{1}'.format(r, '$C$10' if i == 0 else f'A{r-1}') if False else '', None)
    ws[f'C{r}'].value = None
    f(ws, f'D{r}', f'=(A{r}-$C$5)/365', '0.0000')
    inp(ws, f'E{r}', df, DFM)
    f(ws, f'F{r}', f'=B{r}*E{r}', GBP)
    f(ws, f'G{r}', f'=E{r}^(-1/D{r})-1', PCT2)
    f(ws, f'H{r}', f'=(1+G{r}+$C$9/10000)^-D{r}', DFM)
    f(ws, f'I{r}', f'=B{r}*H{r}', GBP)
rP = rA0 + len(datesA)
f(ws, f'A{rP}', f'=A{rP-1}', DT); f(ws, f'B{rP}', '=$C$6', GBP); f(ws, f'D{rP}', f'=D{rP-1}', '0.0000')
f(ws, f'E{rP}', f'=E{rP-1}', DFM); f(ws, f'F{rP}', f'=B{rP}*E{rP}', GBP); f(ws, f'G{rP}', f'=G{rP-1}', PCT2)
f(ws, f'H{rP}', f'=H{rP-1}', DFM); f(ws, f'I{rP}', f'=B{rP}*H{rP}', GBP)
note(ws, f'J{rP}', '← 还本')
aEnd = rP
# B leg (cols L..T)
for i, (d, df) in enumerate(zip(datesB, dfB)):
    r = rA0 + i
    inp(ws, f'L{r}', d, DT); ws[f'L{r}'].fill = PatternFill(None)
    f(ws, f'N{r}', '=L{0}-{1}'.format(r, '$C$10' if i == 0 else f'L{r-1}'), '0')
    f(ws, f'M{r}', f'=$C$6*$C$8*N{r}/365', GBP)
    f(ws, f'O{r}', f'=(L{r}-$C$5)/365', '0.0000')
    inp(ws, f'P{r}', df, DFM)
    f(ws, f'Q{r}', f'=M{r}*P{r}', GBP)
    f(ws, f'R{r}', f'=P{r}^(-1/O{r})-1', PCT2)
    f(ws, f'S{r}', f'=(1+R{r}+$C$9/10000)^-O{r}', DFM)
    f(ws, f'T{r}', f'=M{r}*S{r}', GBP)
rBP = rA0 + len(datesB)
f(ws, f'L{rBP}', f'=L{rBP-1}', DT); f(ws, f'M{rBP}', '=$C$6', GBP); f(ws, f'O{rBP}', f'=O{rBP-1}', '0.0000')
f(ws, f'P{rBP}', f'=P{rBP-1}', DFM); f(ws, f'Q{rBP}', f'=M{rBP}*P{rBP}', GBP); f(ws, f'R{rBP}', f'=R{rBP-1}', PCT2)
f(ws, f'S{rBP}', f'=S{rBP-1}', DFM); f(ws, f'T{rBP}', f'=M{rBP}*S{rBP}', GBP)
bEnd = rBP
# summary block on the right top
lab(ws, 'E4', '汇总（对照截图顶部的 Total 框）')
summ = [
 ('A 腿 PV（截图 9,046,499）', f'=SUM(F{rA0}:F{aEnd})', GBP),
 ('B 腿 PV（截图 3,918,429）', f'=SUM(Q{rA0}:Q{bEnd})', GBP),
 ('比值 A/B（截图 Total 2.3087056）', '=F5/F6', '0.0000000'),
 ('A 腿 1bp：PV − 平移后 PV（截图 12,353）', f'=F5-SUM(I{rA0}:I{aEnd})', GBP),
 ('B 腿 1bp（截图 7,624）', f'=F6-SUM(T{rA0}:T{bEnd})', GBP),
 ('组合 funding delta = A − B（风险报告 4,733）', '=F8-F9', GBP),
]
for k, (t, v, fm) in enumerate(summ):
    lab(ws, f'G{4+k+1}', t, BLACK); f(ws, f'F{4+k+1}', v, fm, fill=KEYF)
ws.column_dimensions['G'].width = 13
check(ws, 'Q5', '=IF(AND(ABS(F5-9046499)<150,ABS(F6-3918429)<150,ABS(F7-2.3087056)<0.0001,ABS(F10-4733)<30),"✓ 与截图/报告一致","✗")')
ws.merge_cells('Q5:T5')
note(ws, 'Q6', 'A 腿 4.25% 每期 212,500 = 1000万 × 4.25% × 0.5。B 腿的 0.496% 不随曲线变：IsFixed = TRUE，所以它是一条固定腿，不是 SONIA 浮动腿（真浮动腿的 ImpliedAmount 会是各期远期 SONIA，约 4–5%）。', 'T9', 15)

# =====================================================================
# 3  Risk report
# =====================================================================
ws = ws_new('3 风险报告对照', '3. 风险报告：ASW 组合 vs 债券单独持有',
    '两种 DV01：SONIA DV01 = 把 SONIA 互换曲线上每个报价（12 个月复利 OIS 的 par rate）+1bp 重建曲线再估值（市场标准，IRS-03 讲过的 par bump）；'
    'Funding Delta = 把贴现曲线（funding 曲线）+1bp，就是第 2 页的零息平移。符号：正数 = 利率下降赚钱（多头久期）。',
    [34, 18, 18, 16, 50, 3, 3, 14])
hdr(ws, 4, ['指标', 'Par-Par-ASW-Lev2.5X', 'UKT 4¼ 49 单独', '组合 / 债券', '读法'])
items = [
 ('SONIA DV01（报告）', 4792, 12589, '组合还剩债券 38% 的利率风险，不是利率中性。'),
 ('GBP Funding Delta（报告）', 4733, 12366, '= 第 2 页 A 腿 − B 腿 的 1bp 平移结果。'),
]
for k, (t, a, b, txt) in enumerate(items):
    r = 5 + k
    lab(ws, f'A{r}', t, BLACK); inp(ws, f'B{r}', a, GBP); inp(ws, f'C{r}', b, GBP)
    f(ws, f'D{r}', f'=B{r}/C{r}', '0.0%'); note(ws, f'E{r}', txt)
r = 8
lab(ws, 'A8', '用第 2 页复现'); 
rows = [
 ('A 腿（债券现金流）1bp', "='2 G1两条腿复现'!F8", '和债券 Funding Delta 12,366 差 13：截图 DF 只有 5 位小数，另有结算/应计细节。'),
 ('B 腿 1bp', "='2 G1两条腿复现'!F9", 'B 腿 = 一只 0.496% 年付、到期还 1000 万的“低息债”，久期很长。'),
 ('A − B（组合）', "='2 G1两条腿复现'!F10", '与报告 4,733 一致 → 系统里这个组合 = 多 A 腿、空 B 腿。'),
 ('SONIA DV01 / Funding Delta（债券）', '=C5/C6', 'par bump 比 zero bump 大约 1.8%：曲线向上倾斜时，所有 par rate +1bp 会让长端零息利率上移超过 1bp。'),
 ('SONIA DV01 / Funding Delta（组合）', '=B5/B6', '同一现象，组合约 1.2%。'),
]
for k, (t, v, txt) in enumerate(rows):
    rr = 9 + k
    lab(ws, f'A{rr}', t, BLACK); f(ws, f'B{rr}', v, GBP if k < 3 else '0.000'); note(ws, f'E{rr}', txt)
    ws.row_dimensions[rr].height = 30
note(ws, 'A15', '其他行（ESTR、SOFR、Euribor、RPI、XCCY）都是 0：这是纯 GBP 名义利率产品，没有外汇、通胀或其他货币曲线风险。SOFR DV01 显示的“£0.00”只是格式不同，也是 0。', 'E15', 30)
note(ws, 'A17', '关键结论：教科书的 par/par ASW（第 4 页）把债券固定现金流换成 SONIA 浮动，组合 SONIA DV01 接近 0，只剩 ASW 利差风险。'
     '这个杠杆结构的互换是：付债券全部现金流、收固定 0.496% + 本金（B 腿是解出来的融资腿，见第 6 页），所以互换本身有 4,733/bp。'
     '投资者 = 债券 + 互换，合计约 12,366 − 4,733 = 7,633/bp ≈ B 腿的久期：手里剩下的是一只 0.496%、2049 年到期的合成低息债。', 'E17', 75)

# =====================================================================
# 4  Textbook par/par ASW on the same bond and curve
# =====================================================================
ws = ws_new('4 教科书ASW对比', '4. 同一只债、同一条曲线：教科书 par/par ASW 应该长什么样',
    '单曲线假设：浮动腿（SONIA 复利）加到期本金的现值 = 名义 × D(当前期起点)。当前期 2025-12-07 起息、2026-12-07 付息，已经几乎全部定盘，'
    '所以浮动腿 + 本金 ≈ 名义 × (1 + 已定盘利率) × D(2026-12-07)，对曲线几乎不敏感（只有 3 天）。投资者组合 = 多债券 + 互换（付债券票息和本金，收 SONIA + s 和本金）。',
    [46, 18, 18, 50, 3, 3, 3, 14])
G = "'2 G1两条腿复现'!"
lab(ws, 'A4', '输入')
lab(ws, 'A5', '当前期已定盘 SONIA 复利（假设）', BLACK); inp(ws, 'B5', 0.04, PCT)
lab(ws, 'A6', '市场脏价（假设，请换成真实价格）', BLACK); inp(ws, 'B6', 88.5, NUM)
note(ws, 'D6', 'G1 曲线给出的模型价是 90.47；如果市场价也是 90.47，par/par 利差 = 0。')
hdr(ws, 8, ['项目', '值', '', '说明'])
rows = [
 ('模型脏价 B_swap（每 100）', f'={G}F5/{G}C6*100', NUM, '债券现金流用 G1 曲线贴现'),
 ('浮动腿年金 A_float（年付 ACT/365F，用 B 腿日期）', f'=SUMPRODUCT({G}N13:N36,{G}P13:P36)/365', NUM, '= Σ α_i·D_i'),
 ('Par/par ASW = (B_swap − P)/(100·A)', '=(B9-B6)/(100*B10)', PCT, '正数 = 债券比 SONIA 便宜'),
 ('Market value ASW = (B_swap − P)/(P·A)', '=(B9-B6)/(B6*B10)', PCT, 'Gale：= par/par × 100/P'),
 ('', None, None, ''),
 ('债券 1bp（funding delta，第 2 页）', f'={G}F8', GBP, ''),
 ('互换固定腿 1bp（付债券现金流，正好抵消）', f'=-{G}F8', GBP, '固定腿 = 债券现金流，所以完全对冲'),
 ('浮动腿 + 本金 1bp（只剩 3 天）', f'={G}C6*(1+B5)*({G}P13-(1+{G}R13+{G}C9/10000)^-{G}O13)', GBP, ''),
 ('教科书 par/par 组合 1bp', '=B14+B15+B16', GBP, '≈ 0：只剩利差风险'),
 ('G1 组合 1bp（第 2 页）', f'={G}F10', GBP, '4,733：多出来的就是 B 腿是固定腿造成的'),
 ('利差 DV01：s 变 1bp 组合价值变化', f'={G}C6*B10/10000', GBP, '= N × A_float × 1bp，这是教科书 ASW 真正的风险'),
]
for k, (t, v, fm, txt) in enumerate(rows):
    rr = 9 + k
    lab(ws, f'A{rr}', t, BLACK)
    if v is not None: f(ws, f'B{rr}', v, fm, fill=KEYF if 'ASW =' in t or '组合 1bp' in t else None)
    note(ws, f'D{rr}', txt)

# =====================================================================
# 5  Leverage
# =====================================================================
ws = ws_new('5 杠杆2.5x', '5. 对照：SONIA + f 融资式杠杆',
    '常见做法：投资者只出 E = N/L 的资金，dealer 以 SONIA + 融资利差 f 借出其余 N − E（或用回购）。投资者在 N 上拿到 SONIA + s，'
    '在 N − E 上付 SONIA + f。股本收益 = SONIA + L·s − (L−1)·f。利差每动 1bp，股本按 L 倍放大；加上 par/par 的初始“价差”，'
    '杠杆产品通常有 MTM 触发线（股本亏到某个比例要补保证金或强平）。',
    [40, 16, 16, 16, 16, 16, 3, 14])
lab(ws, 'A4', '输入')
for r, (t, v, fm) in enumerate([('名义 N（英镑）', 10_000_000, GBP), ('杠杆 L', 2.5, '0.0"x"'), ('ASW 利差 s（默认取第 4 页）', "='4 教科书ASW对比'!B11", PCT), ('融资利差 f（SONIA + f）', 0.003, PCT), ('SONIA（假设）', 0.04, PCT), ('浮动腿年金 A_float', "='4 教科书ASW对比'!B10", NUM)], start=5):
    lab(ws, f'A{r}', t, BLACK)
    (f(ws, f'B{r}', v, fm) if isinstance(v, str) and v.startswith('=') else inp(ws, f'B{r}', v, fm))
hdr(ws, 12, ['项目', '值', '', '', '', ''])
rows = [
 ('股本 E = N / L', '=B5/B6', GBP),
 ('融资 N − E', '=B5-B13', GBP),
 ('年收入：N × (SONIA + s)', '=B5*(B9+B7)', GBP),
 ('年成本：(N − E) × (SONIA + f)', '=B14*(B9+B8)', GBP),
 ('股本年收益率', '=(B15-B16)/B13', PCT2),
 ('公式核对：SONIA + L·s − (L−1)·f', '=B9+B6*B7-(B6-1)*B8', PCT2),
 ('利差 DV01（英镑/bp）= N × A × 1bp', '=B5*B10/10000', GBP),
 ('利差 DV01 占股本', '=B19/B13', '0.000%'),
 ('利差扩大多少 bp 亏掉 20% 股本', '=0.2*B13/B19', '0.0'),
]
for k, (t, v, fm) in enumerate(rows):
    rr = 13 + k
    lab(ws, f'A{rr}', t, BLACK); f(ws, f'B{rr}', v, fm, fill=KEYF if k in (4, 6) else None)
check(ws, 'C18', '=IF(ABS(B17-B18)<1E-12,"✓","✗")')
lab(ws, 'A24', '敏感度：不同杠杆下的股本超额收益（L·s − (L−1)·f）')
hdr(ws, 25, ['杠杆 L', '1.0x', '2.0x', '2.5x', '3.0x', '4.0x'])
Ls = [1, 2, 2.5, 3, 4]
for j, Lv in enumerate(Ls):
    ws.cell(26, 2 + j, Lv).number_format = '0.0"x"'
lab(ws, 'A26', 'L', BLACK)
for k, sv in enumerate([0.0, 0.0025, 0.005, 0.0075, 0.01]):
    rr = 27 + k
    inp(ws, f'A{rr}', sv, PCT2)
    for j in range(5):
        col = L(2 + j)
        f(ws, f'{col}{rr}', f'={col}$26*$A{rr}-({col}$26-1)*$B$8', '0.00%')
note(ws, 'A33', 'A 列 = ASW 利差 s。s 低于 f 时加杠杆反而亏（例如 s = 0、f = 30bp、2.5x：−45bp）。这也说明：杠杆 ASW 买的是“利差 > 融资成本”，以及利差不扩大。', 'F33', 45)
note(ws, 'A35', '风险清单：① 利差风险（L 倍）；② 融资利差 f 重定价 / 展期风险；③ 对手方：dealer 借钱给你，你的股本是它的保护垫，所以有 MTM 触发和追保；'
     '④ par/par 对折价债：初始约 9.5 英镑/100 是 dealer 欠投资者的，存在对 dealer 的敞口；⑤ 你的 G1 结构用固定腿融资（第 6 页），所以还保留合成低息债的利率久期。', 'F35', 75)


# =====================================================================
# 6  The user's leverage solve (pricing table)
# =====================================================================
ROWS6 = [
 ('GB00B1VWPJ53','UKT 4½ 12/07/42',89.49,8948700,9226281,date(2025,12,7),date(2042,12,7),0.43492,11712,3857061,-0.00420),
 ('GB00BPJJKP77','UKT 4¾ 10/22/43',91.92,9192100,9522337,date(2026,4,22),date(2043,10,22),0.41412,11195,4007077,-0.00120),
 ('GB00B84Z9V04','UKT 3¼ 01/22/44',75.88,7587500,7878113,date(2026,1,22),date(2044,1,22),0.40831,12044,3325613,-0.00629),
 ('GB00BN65R313','UKT 3½ 01/22/45',77.78,7777800,8083967,date(2026,1,22),date(2045,1,22),0.38599,12431,3417287,-0.00356),
 ('GB00BNNGP775','UKT 0⅞ 01/31/46',45.21,4521100,4729365,date(2026,1,31),date(2046,1,31),0.36444,12779,2016705,-0.01274),
 ('GB00B128DP45','UKT 4¼ 12/07/46',84.05,8405100,8733562,date(2025,12,7),date(2046,12,7),0.34749,13226,3690502,0.00163),
 ('GB00BDCHBW80','UKT 1½ 07/22/47',50.54,5054300,5302063,date(2026,1,22),date(2047,7,22),0.33600,12805,2269483,-0.00852),
 ('GB00BFWFPP71','UKT 1¾ 01/22/49',51.91,5191400,5446909,date(2026,1,22),date(2049,1,22),0.30972,13777,2332069,-0.00555),
 ('GB00B39R3707','UKT 4¼ 12/07/49',82.65,8264700,8616248,date(2025,12,7),date(2049,12,7),0.29544,14163,3657428,0.00496),
]
ws = ws_new('6 杠杆解算', '6. 你的模型：给定杠杆 L 和市价，解出 B 腿固定利率（0.496% 就是这样来的）',
    '规则（9 只金边债逐行验证）：① 投资者按市价 MV 买债；② 同时做互换：付出债券全部现金流（A 腿，用 SONIA + 36bp 融资曲线估值），收固定利率 F + 到期本金（B 腿）；'
    '③ 互换对投资者的价值 = B − A = −(1 − 1/L)·MV，即 dealer 开始时付给投资者 60% 的市价；④ 投资者净出资 = MV/L（Upfront Premium）。'
    '所以 B 腿价值 = A 腿模型价值 − (1 − 1/L)·MV，F = (B/N − DF_T) / 年金。F 可以为负：低票息、低价格的债，60% 融资额超过它能撑的固定腿。',
    [16, 17, 9, 12, 12, 7, 12, 12, 12, 9, 10, 8, 12, 10, 4, 12, 10, 8], freeze='C6')
lab(ws, 'A4', '杠杆 L'); inp(ws, 'C4', 2.5, '0.00"x"'); lab(ws, 'D4', '名义 N', BLACK); inp(ws, 'E4', 10_000_000, GBP)
hdr(ws, 5, ['ISIN', '债券', '脏价', '市价 MV（截图）', 'A 腿模型值（SONIA+36bp）', 'L', '目标互换值 (1−1/L)·MV', 'Upfront = MV/L', 'B 腿值 = A − 目标', 'DF_T', '年金 = PV01/(N·1bp)', 'F 解出', 'B 腿值（截图）', 'F（截图）', '', '核对', '便宜度 A − MV', ''])
for i, rw in enumerate(ROWS6):
    r = 6 + i
    isin, nm, px, mv, pay, st, mat, dft, pv01, recS, fS = rw
    f(ws, f'A{r}', isin); f(ws, f'B{r}', nm)
    inp(ws, f'C{r}', px, '0.00'); inp(ws, f'D{r}', mv, GBP); inp(ws, f'E{r}', pay, GBP)
    f(ws, f'F{r}', '=$C$4', '0.0')
    f(ws, f'G{r}', f'=(1-1/F{r})*D{r}', GBP, fill=KEYF)
    f(ws, f'H{r}', f'=D{r}/F{r}', GBP, fill=KEYF)
    f(ws, f'I{r}', f'=E{r}-G{r}', GBP)
    inp(ws, f'J{r}', dft, DFM); inp(ws, f'K{r}', pv01, GBP)
    ws[f'K{r}'].value = pv01
    f(ws, f'L{r}', f'=(I{r}/$E$4-J{r})/(K{r}/($E$4*0.0001))', '0.000%', fill=KEYF)
    inp(ws, f'M{r}', recS, GBP); inp(ws, f'N{r}', fS, '0.000%')
    check(ws, f'P{r}', f'=IF(AND(ABS(I{r}-M{r})<2,ABS(L{r}-N{r})<0.00001),"✓","✗")')
    f(ws, f'Q{r}', f'=E{r}-D{r}', GBP)
note(ws, 'A16', '年金这里用 PV01 反推：PV01 = N × 年金 × 1bp。L 改成 1：目标互换值 = 0，B 腿 = A 腿，投资者全额出资；L 越大，B 腿越小，F 越低。改 C4 看 L 列变化（A 腿模型值是截图输入，不随 L 变）。', 'Q16', 30)

# --- UKT 49 deep dive
lab(ws, 'A18', 'UKT 4¼ 49 拆解（第 9 行）')
G2 = "'2 G1两条腿复现'!"
rows = [
 ('投资者付：买债 MV', '=-D14', GBP, ''),
 ('投资者收：互换开始时 dealer 付 (1−1/L)·MV', '=G14', GBP, '互换对投资者是负值，所以 dealer 先付这笔钱'),
 ('投资者净出资（股本）', '=B19+B20', GBP, '= Upfront Premium −3,305,880'),
 ('之后：债券现金流 进 → 出（付给 dealer）', 0, GBP, '完全抵消，债券本身只当“抵押品”'),
 ('之后：每年收 F × N，2049 年收 N', '=N14*E4', GBP, '投资者手里剩下的 = 一只 0.496%、2049 年到期的“合成低息债”'),
 ('合成债的价格（每 100）', '=-B21/E4*100', NUM, '33.06 买一只 0.496% 23 年期债'),
 ('Day-one 模型收益 = A 腿模型值 − MV', '=Q14', GBP, '= B 腿模型值 − 股本：债券比融资曲线便宜的部分全部归投资者'),
 ('  折合 bp（÷ 债券 funding delta）', f'=B25/{G2}F8', '0.0" bp"', '约 28bp：债券 z-spread 比 SONIA + 36bp 还高约 28bp'),
 ('', None, None, ''),
 ('利率风险：债券单独（报告 Funding Delta）', "='3 风险报告对照'!C6", GBP, ''),
 ('利率风险：互换（报告，A 腿 − B 腿）', "='3 风险报告对照'!B6", GBP, ''),
 ('投资者合计 = 债券 − 互换', '=B28-B29', GBP, '≈ B 腿 1bp（第 2 页 7,625）：只剩合成低息债的久期'),
 ('每百万股本的利率 DV01：杠杆包', '=B30/(-B21/1000000)', GBP, ''),
 ('每百万本金的利率 DV01：直接买债', '=B28/(D14/1000000)', GBP, ''),
 ('利率杠杆（倍）', '=B31/B32', '0.00"x"', '利率风险只放大约 1.5 倍'),
 ('利差杠杆（倍）= MV / 股本', '=D14/-B21', '0.00"x"', '债券相对融资曲线的利差（以及信用）风险 100% 留给投资者，股本只有 40%：正好 L 倍'),
]
for k, (t, v, fm, txt) in enumerate(rows):
    rr = 19 + k
    lab(ws, f'A{rr}', t, BLACK)
    if v is not None: f(ws, f'B{rr}', v, fm, fill=KEYF if k in (2, 6, 12, 13) else None)
    note(ws, f'D{rr}', txt)
check(ws, 'C21', '=IF(ABS(B21+H14)<1,"✓","✗")')
check(ws, 'C30', f'=IF(ABS(B30-{G2}F9)<30,"✓ ≈ B 腿","✗")')
note(ws, 'A35', '和第 2 页的交叉核对：把 G1 曲线的零息利率整体 +36bp（年复利），A 腿 = 8,616,310（截图 8,616,248），PV01 = 14,163（截图 14,163）。'
     'B 腿差约 3,000：截图 DF_T 0.29544，平移后 0.29519。结论：表里的 “Funding X 0.36%” 就是在 G1 曲线上加 36bp 的融资利差。'
     '注意：第 3 页报告里互换列和债券列都显示正数，我按“互换付出债券现金流，所以和债券方向相反”来相加，请确认你们系统的符号约定。', 'Q35', 60)

# =====================================================================
# intro sheet
# =====================================================================
ws = intro
ws.sheet_view.showGridLines = False
ws.column_dimensions['A'].width = 4; ws.column_dimensions['B'].width = 30; ws.column_dimensions['C'].width = 100
ws['B1'] = 'ASW-01：Par/Par 2.5 倍杠杆资产互换（UKT 4¼ 07/12/49）'; ws['B1'].font = TITLE
ws['B2'] = '黄色蓝字 = 输入；黑字 = 公式；绿色 = 自动核对；浅蓝 = 关键结果。参考：Schofield & Bowler 5.3.8（pp. 167–170）；Tuckman & Serrat 第 13 章（互换）。'; ws['B2'].font = NOTE
for k, (s, t) in enumerate(TOC):
    c = ws.cell(4 + k, 2, s); c.hyperlink = f"#'{s}'!A1"; c.font = LINK
    ws.cell(4 + k, 3, t).font = BLACK
r0 = 4 + len(TOC) + 1
ws.cell(r0, 2, '要点').font = BOLD
pts = [
 '1. ASW = 买债券 + 付固定（债券票息）的互换，把固定债变成“SONIA + 利差 s”的合成浮息债。s 衡量债券相对互换便宜/贵。',
 '2. Par/par：按 100 买入，不管市场价；价差 100 − 脏价 由互换补偿，摊进 s。Market value：按脏价买，利差 ≈ par/par × 100/脏价。',
 '3. G1 截图的 A 腿就是 UKT 4¼ 49 的现金流（每半年 212,500，2049 年还 1000 万），按 G1 曲线值 904.6 万（每 100 约 90.47）。',
 '4. B 腿是 0.496% 年付 ACT/365F 固定腿 + 到期还 1000 万，值 391.8 万。顶部“Total 2.3087”= A 腿 PV ÷ B 腿 PV（G1 基础曲线，不含 36bp）。',
 '5. 右边“Funding spread 0.01%”= 零息曲线整体 +1bp：A 腿变 12,353，B 腿变 7,624，组合 4,729，与风险报告 Funding Delta 4,733 吻合。',
 '6. 0.496% 是解出来的（第 6 页）：互换对投资者的价值 = −(1 − 1/L)·市价，投资者净出资 = 市价/L = 330.6 万。9 只金边债逐行验证通过。',
 '7. 投资者 = 债券 + 互换：债券现金流一进一出抵消，剩下“33.06 买一只 0.496% 2049 年债”。利差/信用风险放大 2.5 倍，利率风险约 1.5 倍（7,633 vs 12,366/bp，按股本算）。',
 '8. 第 4、5 页是对照：教科书 par/par ASW 利率 DV01 ≈ 0；另一种常见杠杆方式是 SONIA + f 融资，股本收益 = SONIA + L·s − (L−1)·f。',
]
for k, t in enumerate(pts):
    c = ws.cell(r0 + 1 + k, 2, t); c.font = BLACK; c.alignment = WRAP
    ws.merge_cells(start_row=r0 + 1 + k, start_column=2, end_row=r0 + 1 + k, end_column=3)
    ws.row_dimensions[r0 + 1 + k].height = 32

_p.Path(OUT).parent.mkdir(parents=True, exist_ok=True)
wb.save(OUT)
print('saved', OUT)
