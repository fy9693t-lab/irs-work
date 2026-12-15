from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.chart import LineChart, BarChart, Reference, Series

import pathlib as _p; OUT = str(_p.Path(__file__).resolve().parents[1] / 'units/irs-01-types/irs_types.xlsx')
wb = Workbook()
F = 'Arial'
BLUE = Font(name=F, color='0000FF'); BLACK = Font(name=F); GREEN = Font(name=F, color='008000')
BOLD = Font(name=F, bold=True); TITLE = Font(name=F, bold=True, size=14, color='1F4E78')
NOTE = Font(name=F, italic=True, color='595959'); STEP = Font(name=F, color='7F7F7F', size=9)
LINK = Font(name=F, color='0563C1', underline='single')
HDR = Font(name=F, bold=True, color='FFFFFF'); HFILL = PatternFill('solid', fgColor='1F4E78')
YEL = PatternFill('solid', fgColor='FFFF00'); OKF = PatternFill('solid', fgColor='E2EFDA'); KEYF = PatternFill('solid', fgColor='DDEBF7')
SECF = PatternFill('solid', fgColor='F2F2F2')
WRAP = Alignment(wrap_text=True, vertical='top'); CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
thin = Side(style='thin', color='BFBFBF'); BOX = Border(top=thin, bottom=thin, left=thin, right=thin)
PCT = '0.0000%'; PCT2 = '0.00%'; DFM = '0.000000'; USD = '#,##0;(#,##0);-'; BP = '0.00" bp"'; SCI = '0.0E+00'

CURVE = "'曲线'"
def name(n, ref): wb.defined_names[n] = DefinedName(n, attr_text=ref)

TOC = []
def ws_new(sname, title, concept, widths, freeze=None):
    ws = wb.create_sheet(sname); TOC.append((sname, title))
    ws['A1'] = title; ws['A1'].font = TITLE
    c = ws['A2']; c.value = '概念：' + concept; c.font = NOTE; c.alignment = WRAP
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max(6, len(widths)))
    ws.row_dimensions[2].height = 58
    for i, w in enumerate(widths, 1): ws.column_dimensions[L(i)].width = w
    back = ws.cell(1, len(widths) + 1 if len(widths) < 12 else 12, '← 返回目录')
    back.hyperlink = "#'说明'!A1"; back.font = LINK
    if freeze: ws.freeze_panes = freeze
    ws.sheet_view.showGridLines = False
    return ws

def hdr(ws, row, labels, col=1, height=32):
    for j, t in enumerate(labels):
        c = ws.cell(row, col + j, t); c.font = HDR; c.fill = HFILL; c.alignment = CENTER; c.border = BOX
    ws.row_dimensions[row].height = height

def steprow(ws, row, texts, col=1):
    for j, t in enumerate(texts):
        c = ws.cell(row, col + j, t); c.font = STEP; c.alignment = CENTER
        if isinstance(t, str) and t.startswith('='): c.data_type = 's'

def inp(ws, ref, v, fmt=None, note=None):
    c = ws[ref]; c.value = v; c.font = BLUE; c.fill = YEL; c.border = BOX
    if fmt: c.number_format = fmt
    if note: c.comment = Comment(note, 'course')
    return c

def f(ws, ref, formula, fmt=None, font=BLACK, fill=None, box=True):
    c = ws[ref]; c.value = formula; c.font = font
    if fmt: c.number_format = fmt
    if fill: c.fill = fill
    if box: c.border = BOX
    return c

def lab(ws, ref, text, font=BLACK): ws[ref] = text; ws[ref].font = font
def formula_text(ws, ref, text):
    ws[ref] = text; ws[ref].font = STEP
    if isinstance(text, str) and text.startswith('='): ws[ref].data_type = 's'

def section(ws, row, text, ncol=8):
    for j in range(1, ncol + 1): ws.cell(row, j).fill = SECF
    c = ws.cell(row, 1, text); c.font = BOLD

def note(ws, ref, text, height=None, span=None):
    ws[ref] = text; ws[ref].font = NOTE; ws[ref].alignment = WRAP
    if span:
        c = ws[ref]; ws.merge_cells(start_row=c.row, start_column=c.column, end_row=c.row + span - 1, end_column=c.column)
    elif height: ws.row_dimensions[ws[ref].row].height = height

def tidy_chart(ch):
    ch.roundedCorners = False
    if ch.legend is not None: ch.legend.overlay = False; ch.legend.position = 'b'
    if ch.title is not None: ch.title.overlay = False
    for ax in (ch.x_axis, ch.y_axis):
        ax.delete = False
        if ax.title is not None: ax.title.overlay = False

# ======================= 说明 =======================
home = wb.active; home.title = '说明'
home.sheet_view.showGridLines = False
home.column_dimensions['A'].width = 20; home.column_dimensions['B'].width = 100
home['A1'] = 'IRS-01：利率互换的类型（Excel 版）'; home['A1'].font = TITLE
info = [
 ('怎么用', '每张表一个主题：第 2 行是概念，下面是逐步计算，右侧灰色小字写出每一步的公式。点任意黑色格子都能看到 Excel 公式。'),
 ('颜色', '蓝字黄底 = 输入（可改）｜黑字 = 公式｜绿字 = 引用“曲线”表｜浅蓝底 = 关键结果｜浅绿底 = 核对（应为 0 或“通过”）'),
 ('命名区域', '公式里用了名字，读起来像文字：YEAR（年）、ALPHA（计息期 α）、DF（贴现因子）、ZERO（零息利率）、FWD（1 年远期）、SHIFT（整体平移 bp）。例如 =INDEX(DF,5) 就是“第 5 年的贴现因子”。在“公式 → 名称管理器”里可以看到。'),
 ('总开关', '“曲线”表 C4 的整体平移（bp）会让所有工作表一起变，用来做情景分析。改回 0，“核对”表恢复全部通过。'),
 ('约定', '年付、α = 1（可在“曲线”表改）、单曲线（同一条曲线投射和贴现，即 SOFR OIS）。名义本金单位：美元。'),
 ('教材', '主教材 Tuckman & Serrat 第 4 版：第 2 章（p. 65）用互换利率建曲线；第 12 章（p. 289）SOFR 与 OIS；第 13 章（p. 319）利率互换；第 16 章（p. 433）期权。辅助参考 S&B（Schofield & Bowler，页码已核对）。'),
 ('配套', '数字和 irs_types.ipynb 完全一致，“核对”表逐项比对 Python 结果。'),
]
for i, (a, b) in enumerate(info, 3):
    home.cell(i, 1, a).font = BOLD; c = home.cell(i, 2, b); c.font = BLACK; c.alignment = WRAP; home.row_dimensions[i].height = 34
home['A11'] = '输入示例'; home['A11'].font = BOLD
inp(home, 'B11', 0.039, PCT2); home['C11'] = '← 输入格的样子（此格仅示例，不参与计算）'; home['C11'].font = NOTE
home['A13'] = '目录（点击跳转）'; home['A13'].font = BOLD

# ======================= 曲线 =======================
ws = ws_new('曲线', '1. 曲线：从平价利率 bootstrap 出贴现因子',
 'D(t) = 今天为 t 年后的 1 元付的价格。市场报的是平价互换利率 R(t)，要逐年反推：D(t) = [1 − R(t)·Σ_{i<t} α_i·D_i] ÷ [1 + R(t)·α_t]。每一行只用上面已经算好的 D，所以叫“自举”。（Tuckman 第 2 章 p. 65；S&B 公式 A1, p. 61）',
 [7, 13, 13, 7, 13, 13, 13, 13, 13, 13, 13, 13], freeze='B7')
lab(ws, 'A4', '整体平移（bp）', BOLD); inp(ws, 'C4', 0, '0.0" bp"', '情景开关：所有平价利率同时加减这么多 bp。改回 0 才能让“核对”表全部通过。')
lab(ws, 'D4', '← 情景开关：所有工作表都会跟着变', NOTE)
name('SHIFT', f"{CURVE}!$C$4")
hdr(ws, 5, ['年 t', '市场平价利率', '使用的 R(t)', 'α', '① Σ前期 α·D', '② R × ①', '③ 分子 1 − ②', '④ 分母 1 + R·α', 'D(t) = ③ ÷ ④', '零息利率 z(t)', '1 年远期 F(t)', '复核：重算 R − R'])
steprow(ws, 6, ['', '输入', '= 市场 + 平移', '输入', 'SUMPRODUCT', '', '', '', '核心结果', 'D^(−1/t) − 1', 'D(t−1)/D(t) − 1', '应为 0'])
par = [0.0390, 0.0370, 0.0360, 0.0358, 0.0360, 0.0365, 0.0370, 0.0375, 0.0380, 0.0385]
for k in range(10):
    r = 7 + k
    f(ws, f'A{r}', k + 1, '0')
    inp(ws, f'B{r}', par[k], PCT2, 'SOFR 平价互换利率（示意值，可替换为当日市场报价）' if k == 0 else None)
    f(ws, f'C{r}', f'=B{r}+SHIFT/10000', PCT)
    inp(ws, f'D{r}', 1, '0.00')
    f(ws, f'E{r}', '=0' if k == 0 else f'=SUMPRODUCT($D$7:D{r-1},$I$7:I{r-1})', DFM)
    f(ws, f'F{r}', f'=C{r}*E{r}', DFM)
    f(ws, f'G{r}', f'=1-F{r}', DFM)
    f(ws, f'H{r}', f'=1+C{r}*D{r}', DFM)
    f(ws, f'I{r}', f'=G{r}/H{r}', DFM, fill=KEYF)
    f(ws, f'J{r}', f'=I{r}^(-1/A{r})-1', PCT)
    f(ws, f'K{r}', f'=(1/I{r}-1)/D{r}' if k == 0 else f'=(I{r-1}/I{r}-1)/D{r}', PCT)
    f(ws, f'L{r}', f'=(1-I{r})/SUMPRODUCT($D$7:D{r},$I$7:I{r})-C{r}', SCI, fill=OKF)
name('YEAR', f"{CURVE}!$A$7:$A$16"); name('ALPHA', f"{CURVE}!$D$7:$D$16"); name('DF', f"{CURVE}!$I$7:$I$16")
name('ZERO', f"{CURVE}!$J$7:$J$16"); name('FWD', f"{CURVE}!$K$7:$K$16"); name('PAR', f"{CURVE}!$C$7:$C$16")
note(ws, 'A18', '怎么读：看第 2 年这一行。① 是第 1 年的 α·D；② 乘上第 2 年的 R；③ 用 1 减掉；④ 是 1 + R·α；D(2) = ③ ÷ ④。为什么这样算？一个 2 年平价互换的固定端 = R·(α₁D₁ + α₂D₂)，浮动端 = 1 − D₂，两者相等，解出 D₂ 就是这个式子。', 44)
ws.merge_cells('A18:L18')
note(ws, 'A19', '远期 F 列：第 1 年 3.90% 远高于第 2–3 年（约 3.49%、3.39%），说明市场在定价降息。👉 实验：把 C4 改成 +50，或把 B 列全部改成 4%（平曲线下平价、零息、远期三者相等）。', 30)
ws.merge_cells('A19:L19')
ch = LineChart(); ch.title = '平价、零息、远期曲线'; ch.y_axis.title = '利率'; ch.x_axis.title = '年'
ch.height = 8; ch.width = 18; ch.y_axis.number_format = '0.0%'
for col, t in ((3, '平价 R'), (10, '零息 z'), (11, '1 年远期 F')):
    sr = Series(Reference(ws, min_col=col, min_row=7, max_row=16), title=t); sr.smooth = False; ch.series.append(sr)
ch.set_categories(Reference(ws, min_col=1, min_row=7, max_row=16))
tidy_chart(ch); ws.add_chart(ch, 'B21')

# ======================= Vanilla =======================
ws = ws_new('Vanilla', '2. Vanilla IRS：两条腿分别算，再相减',
 '收固定的互换 = 买固定利率债 + 卖浮动利率债。价值 = 固定端现值 − 浮动端现值。固定端 = N·K·Σα·D；浮动端 = N·Σα·F·D。单曲线下浮动端恰好 = N·(1 − D(n))，因为浮动债每期都回到面值。平价利率 K* 让价值为 0。（Tuckman 第 13 章 p. 319；S&B pp. 43–46）',
 [8, 9, 7, 14, 11, 14, 14, 14, 14, 20, 3, 12, 14], freeze='A10')
section(ws, 3, '输入', 10)
lab(ws, 'A4', '名义本金 N'); inp(ws, 'D4', 1e8, USD)
lab(ws, 'A5', '固定利率 K（你收）'); inp(ws, 'D5', 0.04, PCT2)
lab(ws, 'A6', '期限 n（年，1–10）'); inp(ws, 'D6', 5, '0')
lab(ws, 'A7', '曲线平移（bp，算 DV01）'); inp(ws, 'D7', 1, '0.0', '对零息利率（连续复利）整体平移：D_new = D × EXP(−bp/10000 × t)')
hdr(ws, 8, ['年', '在期内', 'α', 'D(t)', 'F(t)', '固定端现金流', '浮动端现金流', '固定端现值', '浮动端现值', '证明：N·[D(t−1)−D(t)]'])
steprow(ws, 9, ['', '1=是', 'ALPHA', 'DF', 'FWD', 'N·K·α', 'N·F·α', '现金流 × D', '现金流 × D', '应等于浮动端现值'])
for k in range(10):
    r = 10 + k
    f(ws, f'A{r}', k + 1, '0')
    f(ws, f'B{r}', f'=IF(A{r}<=$D$6,1,0)', '0')
    f(ws, f'C{r}', f'=INDEX(ALPHA,A{r})', '0.00', GREEN)
    f(ws, f'D{r}', f'=INDEX(DF,A{r})', DFM, GREEN)
    f(ws, f'E{r}', f'=INDEX(FWD,A{r})', PCT, GREEN)
    f(ws, f'F{r}', f'=B{r}*$D$4*$D$5*C{r}', USD)
    f(ws, f'G{r}', f'=B{r}*$D$4*E{r}*C{r}', USD)
    f(ws, f'H{r}', f'=F{r}*D{r}', USD)
    f(ws, f'I{r}', f'=G{r}*D{r}', USD)
    f(ws, f'J{r}', f'=B{r}*$D$4*({1 if k == 0 else f"D{r-1}"}-D{r})', USD)
lab(ws, 'A20', '合计', BOLD)
for col in 'HIJ': f(ws, f'{col}20', f'=SUM({col}10:{col}19)', USD, BOLD)
section(ws, 22, '结果', 10)
rows = [
 ('固定端现值', '=H20', USD, '= Σ 固定端现值'),
 ('浮动端现值', '=I20', USD, '= Σ 浮动端现值'),
 ('互换价值（收固定）', '=E23-E24', USD, '= 固定 − 浮动'),
 ('年金 A = Σ α·D', '=SUMPRODUCT(B10:B19,C10:C19,D10:D19)', DFM, '每 1 名义本金、每 1 单位利率的固定端价值'),
 ('平价利率 K*', '=E24/($D$4*E26)', PCT, '= 浮动端现值 ÷ (N·A)'),
 ('核对：浮动端 − N·(1 − D(n))', '=E24-$D$4*(1-INDEX(DF,$D$6))', SCI, '应为 0：浮动端 = 1 − D(n) 的证明'),
 ('PV01 = N·A·1bp', '=$D$4*E26*0.0001', USD, '固定利率改 1bp 的价值'),
]
for i, (a, fx, fm, txt) in enumerate(rows):
    r = 23 + i; lab(ws, f'A{r}', a); f(ws, f'E{r}', fx, fm, fill=OKF if '核对' in a else (KEYF if a.startswith(('互换', '平价', 'PV01')) else None)); formula_text(ws, f'F{r}', txt)
section(ws, 31, 'DV01：整条曲线上移后重新估值', 10)
hdr(ws, 32, ['年', '在期内', 'α', '平移后 D', '平移后 F', '净现金流', '净额现值'])
steprow(ws, 33, ['', '', '', 'D·EXP(−bp·t)', 'D(t−1)/D(t) − 1', 'N·(K − F)·α', '× 平移后 D'])
for k in range(10):
    r = 34 + k
    f(ws, f'A{r}', k + 1, '0'); f(ws, f'B{r}', f'=B{10+k}', '0'); f(ws, f'C{r}', f'=C{10+k}', '0.00')
    f(ws, f'D{r}', f'=D{10+k}*EXP(-$D$7/10000*A{r})', DFM)
    f(ws, f'E{r}', f'=(1/D{r}-1)/C{r}' if k == 0 else f'=(D{r-1}/D{r}-1)/C{r}', PCT)
    f(ws, f'F{r}', f'=B{r}*$D$4*($D$5-E{r})*C{r}', USD)
    f(ws, f'G{r}', f'=F{r}*D{r}', USD)
lab(ws, 'A45', '平移后价值'); f(ws, 'E45', '=SUM(G34:G43)', USD)
lab(ws, 'A46', 'DV01 = 平移后 − 原价值', BOLD); f(ws, 'E46', '=E45-E25', USD, fill=KEYF); formula_text(ws, 'F46', '收固定 → 利率升就亏，所以为负')
# sensitivity
hdr(ws, 3, ['固定利率 K', '互换价值'], col=12)
steprow(ws, 4, ['输入', '= (K − K*)·N·A'], col=12)
for i in range(7):
    r = 5 + i
    inp(ws, f'L{r}', 0.03 + 0.0025 * i, PCT2)
    f(ws, f'M{r}', f'=(L{r}-$E$27)*$D$4*$E$26', USD)
note(ws, 'L13', '敏感性：价值对 K 是一条直线，斜率就是 N·A（即 PV01 × 10000）。K = K* 时价值为 0。')
ws.merge_cells('L13:M18')
note(ws, 'A48', '要点：① J 列合计等于 I 列合计，就证明了“浮动端 = N·(1 − D(n))”：逐项相加时 D(t−1) − D(t) 一路相消。② 收 4% 而平价只有 3.60%，所以价值为正。③ PV01 只看固定端；DV01 是整条曲线移动的真实风险，两者接近但不相等，因为平移的是零息利率，而且这笔互换不在平价。', 58)
ws.merge_cells('A48:J48')

# ======================= OIS =======================
ws = ws_new('OIS', '3. OIS：浮动端 = 每日隔夜利率复利',
 'USD 标准互换就是 SOFR OIS。浮动利率 = [Π(1 + r_d·n_d/360) − 1] ÷ τ，期末才知道（in arrears）。只要每日利率和曲线一致，复利结果就等于该期远期，所以第 2 表的定价对 OIS 成立。（Tuckman 第 12 章 p. 289；S&B pp. 14–15, 47–48）',
 [40, 14, 3, 50])
section(ws, 4, 'A. 和曲线一致的每日利率', 4)
items = [('天数', 360, '0', True, ''), ('期间 τ（年）', 1, '0.00', True, '')]
lab(ws, 'A5', '天数'); inp(ws, 'B5', 360, '0')
lab(ws, 'A6', '期间 τ（年）'); inp(ws, 'B6', 1, '0.00')
lab(ws, 'A7', '第 1 年 D'); f(ws, 'B7', '=INDEX(DF,1)', DFM, GREEN); formula_text(ws, 'D7', '来自“曲线”')
lab(ws, 'A8', '每日利率 r'); f(ws, 'B8', '=360*((1/B7)^(1/B5)-1)', PCT); formula_text(ws, 'D8', '= 360·[(1/D)^(1/天数) − 1]，使 (1 + r/360)^天数 = 1/D')
lab(ws, 'A9', '复利增长 Π(1 + r/360)'); f(ws, 'B9', '=(1+B8/360)^B5', DFM); formula_text(ws, 'D9', '每天都乘一次 (1 + r/360)')
lab(ws, 'A10', '期间利率'); f(ws, 'B10', '=(B9-1)/B6', PCT, fill=KEYF); formula_text(ws, 'D10', '= (增长 − 1) ÷ τ')
lab(ws, 'A11', '第 1 年远期（曲线）'); f(ws, 'B11', '=INDEX(FWD,1)', PCT, GREEN)
lab(ws, 'A12', '核对：差'); f(ws, 'B12', '=B10-B11', SCI, fill=OKF)
section(ws, 14, 'B. 年中降息实验', 4)
lab(ws, 'A15', '前段天数'); inp(ws, 'B15', 180, '0')
lab(ws, 'A16', '前段利率'); inp(ws, 'B16', 0.042, PCT2)
lab(ws, 'A17', '后段天数'); inp(ws, 'B17', 180, '0')
lab(ws, 'A18', '后段利率'); inp(ws, 'B18', 0.037, PCT2)
lab(ws, 'A19', '复利结果'); f(ws, 'B19', '=((1+B16/360)^B15*(1+B18/360)^B17-1)/((B15+B17)/360)', PCT, fill=KEYF); formula_text(ws, 'D19', '两段分别复利再相乘')
lab(ws, 'A20', '简单平均'); f(ws, 'B20', '=(B15*B16+B17*B18)/(B15+B17)', PCT)
lab(ws, 'A21', '复利 − 简单平均（bp）'); f(ws, 'B21', '=(B19-B20)*10000', BP)
lab(ws, 'A22', '对照：不降息，全期按简单平均利率每日复利'); f(ws, 'B22', '=((1+B20/360)^(B15+B17)-1)/((B15+B17)/360)', PCT); formula_text(ws, 'D22', '只剩“每日复利”这一个因素')
lab(ws, 'A23', '其中：每日复利效应（bp）'); f(ws, 'B23', '=(B22-B20)*10000', BP); formula_text(ws, 'D23', '利息生息：即使利率不变也存在，约 r²/2 × 天数/360')
lab(ws, 'A24', '其中：降息路径效应（bp）'); f(ws, 'B24', '=(B19-B22)*10000', BP); formula_text(ws, 'D24', '降息先后带来的差别，几乎为 0（≤0.001bp）')
note(ws, 'D15', '👉 改降息时点（前段天数）或幅度。复利结果比简单平均高约 7–9bp，几乎全部来自“每日复利”（利息也在生息），即使全年不降息也一样；降息本身只改变简单平均（第 20 行），对“复利 − 简单平均”的影响可以忽略（第 23–24 行拆分）。', span=4)

# ======================= 远期 =======================
ws = ws_new('远期', '4. 远期起息互换：交易“未来的利率”',
 's 年后起息、e 年到期的平价利率 K(s,e) = [D(s) − D(e)] ÷ Σ_{i=s+1..e} α·D(i)。宏观上：1y1y ≈ 明年的政策利率预期；5y5y ≈ 长期中性利率 + 期限溢价。（Tuckman 第 2、13 章；S&B pp. 45–46）',
 [10, 9, 9, 12, 12, 13, 14, 3, 50], freeze='A6')
hdr(ws, 4, ['名称', '起点 s', '终点 e', 'D(s)', 'D(e)', '远期年金', '远期平价利率'])
steprow(ws, 5, ['', '输入', '输入', 's=0 时为 1', 'INDEX(DF,e)', 'Σ α·D（s<t≤e）', '(D(s) − D(e)) ÷ 年金'])
pairs = [('0y1y', 0, 1), ('1y1y', 1, 2), ('2y3y', 2, 5), ('3y2y', 3, 5), ('5y5y', 5, 10), ('自选', 2, 10)]
for k, (nm, s, e) in enumerate(pairs):
    r = 6 + k
    f(ws, f'A{r}', nm)
    inp(ws, f'B{r}', s, '0'); inp(ws, f'C{r}', e, '0')
    f(ws, f'D{r}', f'=IF(B{r}=0,1,INDEX(DF,B{r}))', DFM)
    f(ws, f'E{r}', f'=INDEX(DF,C{r})', DFM)
    f(ws, f'F{r}', f'=SUMPRODUCT((YEAR>B{r})*(YEAR<=C{r}),ALPHA,DF)', DFM)
    f(ws, f'G{r}', f'=(D{r}-E{r})/F{r}', PCT, fill=KEYF)
note(ws, 'I6', '1y 是 3.90%，1y1y 只有约 3.49%：市场定价了约 40bp 降息。如果你认为不会降息，就付 1y1y。', span=3)
note(ws, 'I9', '👉 “自选”行可以算任意远期，例如 2y8y。', span=3)

# ======================= 零息 =======================
ws = ws_new('零息', '5. 零息互换：固定端只在期末付一次',
 '期末固定端付 N·[(1+K)^T − 1]，浮动端复利到期末一次付 N·[1/D(T) − 1]。两者相等 ⇒ (1+K)^T·D(T) = 1，所以 K 就是 T 年零息利率。通胀互换的标准形式就是零息。',
 [34, 16, 3, 50])
lab(ws, 'A4', '期限 T（年）'); inp(ws, 'B4', 5, '0')
lab(ws, 'A5', '名义本金 N'); inp(ws, 'B5', 1e8, USD)
lab(ws, 'A6', 'D(T)'); f(ws, 'B6', '=INDEX(DF,B4)', DFM, GREEN)
lab(ws, 'A7', '浮动端到期支付 N·(1/D − 1)'); f(ws, 'B7', '=B5*(1/B6-1)', USD)
lab(ws, 'A8', '零息互换利率 K'); f(ws, 'B8', '=B6^(-1/B4)-1', PCT, fill=KEYF); formula_text(ws, 'D8', '= D^(−1/T) − 1')
lab(ws, 'A9', '固定端到期支付 N·[(1+K)^T − 1]'); f(ws, 'B9', '=B5*((1+B8)^B4-1)', USD, fill=KEYF)
lab(ws, 'A10', '核对：两端之差'); f(ws, 'B10', '=B9-B7', SCI, fill=OKF)
lab(ws, 'A11', '对比：T 年平价利率'); f(ws, 'B11', '=INDEX(PAR,B4)', PCT, GREEN)
note(ws, 'D4', '所有现金流积压到期末，期间没有净额结算，所以对手方信用风险比 vanilla 更集中。', span=3)
lab(ws, 'A12', '平均计息期 α（1..T）'); f(ws, 'B12', '=SUMPRODUCT((YEAR<=B4)*ALPHA)/B4', '0.0000'); formula_text(ws, 'D12', '360 天基准时 = 1；365 天时 ≈ 1.0139')
lab(ws, 'A13', '同口径平价 = 平价 × α'); f(ws, 'B13', '=B11*B12', PCT); formula_text(ws, 'D13', '把“每 360 天”的利率换成“每实际年”，才能和 K 比')
lab(ws, 'A14', '零息 K − 同口径平价（bp）'); f(ws, 'B14', '=(B8-B13)*10000', BP, fill=KEYF); formula_text(ws, 'D14', '> 0：零息曲线在 T 之前向上；< 0：向下')
note(ws, 'D11', '先统一口径再比较：K 按“实际年、年复利”报，平价按“计息天数/360”报，α ≠ 1 时要先把平价乘 α（第 13 行）。同口径下，平价利率 ≈ 1 到 T 各期零息利率的加权平均：前面的零息比 z(T) 低（曲线向上）时零息 K 高于平价；前面的零息比 z(T) 高（曲线向下或前端倒挂）时零息 K 低于平价。', span=3)

# ======================= 摊还 =======================
ws = ws_new('摊还', '6. 摊还 / roller-coaster 互换：名义本金会变',
 '平价利率是各期远期的加权平均，权重 w = N·α·D：K* = Σ N·α·F·D ÷ Σ N·α·D。哪几年权重大，就决定了利率高低。',
 [7, 15, 15, 11, 11, 15, 15, 11, 11, 3, 46], freeze='A6')
hdr(ws, 4, ['年', '名义本金（摊还）', 'Bullet 名义本金', 'F(t)', 'D(t)', '权重 w = N·α·D', 'w × F', '权重占比', 'Bullet 占比'])
steprow(ws, 5, ['', '输入', '输入', 'FWD', 'DF', '', '', 'w ÷ Σw', ''])
am = [100e6, 80e6, 60e6, 40e6, 20e6]
for k in range(5):
    r = 6 + k
    f(ws, f'A{r}', k + 1, '0')
    inp(ws, f'B{r}', am[k], USD); inp(ws, f'C{r}', 100e6, USD)
    f(ws, f'D{r}', f'=INDEX(FWD,A{r})', PCT, GREEN)
    f(ws, f'E{r}', f'=INDEX(DF,A{r})', DFM, GREEN)
    f(ws, f'F{r}', f'=B{r}*INDEX(ALPHA,A{r})*E{r}', USD)
    f(ws, f'G{r}', f'=F{r}*D{r}', USD)
    f(ws, f'H{r}', f'=F{r}/SUM($F$6:$F$10)', '0.0%')
    f(ws, f'I{r}', f'=C{r}*INDEX(ALPHA,A{r})*E{r}/SUMPRODUCT($C$6:$C$10,{CURVE}!$D$7:$D$11,$E$6:$E$10)', '0.0%')
lab(ws, 'A11', '合计', BOLD); f(ws, 'F11', '=SUM(F6:F10)', USD, BOLD); f(ws, 'G11', '=SUM(G6:G10)', USD, BOLD)
section(ws, 13, '结果', 9)
lab(ws, 'A14', '摊还平价利率'); f(ws, 'D14', '=G11/F11', PCT, fill=KEYF); formula_text(ws, 'E14', '= Σ(w·F) ÷ Σw')
lab(ws, 'A15', 'Bullet 平价利率'); f(ws, 'D15', f'=SUMPRODUCT(C6:C10,{CURVE}!D7:D11,D6:D10,E6:E10)/SUMPRODUCT(C6:C10,{CURVE}!D7:D11,E6:E10)', PCT, fill=KEYF)
lab(ws, 'A16', '摊还 PV01'); f(ws, 'D16', '=F11*0.0001', USD)
lab(ws, 'A17', 'Bullet PV01'); f(ws, 'D17', f'=SUMPRODUCT(C6:C10,{CURVE}!D7:D11,E6:E10)*0.0001', USD)
lab(ws, 'A18', '练习检查：roller-coaster'); f(ws, 'D18', '=IF(AND(B6=50000000,B7=100000000,B8=100000000,B9=50000000,B10=25000000),IF(ABS(D14-0.0354487)<0.000001,"✅ 正确：3.5449%","数字不对，检查曲线是否被改动"),"把 B 列改成 50/100/100/50/25 百万试试")', None)
note(ws, 'K6', '摊还把权重集中在前几年（H 列），而第 1 年远期最高（3.90%），所以摊还利率高于 bullet。', span=3)
note(ws, 'K9', '👉 练习：把 B 列改成 50、100、100、50、25（百万），D18 会告诉你对不对。', span=3)
bc = BarChart(); bc.type = 'col'; bc.title = '每年权重占比：摊还 vs bullet'; bc.height = 7; bc.width = 16
bc.series.append(Series(Reference(ws, min_col=8, min_row=6, max_row=10), title='摊还'))
bc.series.append(Series(Reference(ws, min_col=9, min_row=6, max_row=10), title='Bullet'))
bc.set_categories(Reference(ws, min_col=1, min_row=6, max_row=10)); bc.y_axis.number_format = '0%'
tidy_chart(bc); ws.add_chart(bc, 'A20')

# ======================= Basis =======================
ws = ws_new('Basis', '7. Basis swap：两端都是浮动',
 '两条投射曲线 A、B，同一条曲线贴现。价差 s = Σ(F_B − F_A)·α·D ÷ Σα·D。例如 SOFR vs Fed Funds、SOFR vs Term SOFR。（Tuckman 第 12 章；S&B p. 191 的 3s6s 基差）',
 [7, 12, 12, 12, 12, 16, 3, 50], freeze='A8')
lab(ws, 'A4', '曲线 B 比 A 多（bp/年，连续复利）'); inp(ws, 'F4', 10, '0.0')
hdr(ws, 6, ['年', 'D（A，也用于贴现）', 'F_A', 'D_B', 'F_B', '(F_B − F_A)·α·D'])
steprow(ws, 7, ['', 'DF', 'FWD', 'D·EXP(−bp·t)', 'D_B(t−1)/D_B(t) − 1', ''])
for k in range(5):
    r = 8 + k
    f(ws, f'A{r}', k + 1, '0')
    f(ws, f'B{r}', f'=INDEX(DF,A{r})', DFM, GREEN)
    f(ws, f'C{r}', f'=INDEX(FWD,A{r})', PCT, GREEN)
    f(ws, f'D{r}', f'=B{r}*EXP(-$F$4/10000*A{r})', DFM)
    f(ws, f'E{r}', f'=(1/D{r}-1)/INDEX(ALPHA,A{r})' if k == 0 else f'=(D{r-1}/D{r}-1)/INDEX(ALPHA,A{r})', PCT)
    f(ws, f'F{r}', f'=(E{r}-C{r})*INDEX(ALPHA,A{r})*B{r}', '0.000000')
lab(ws, 'A14', '基差价差 s', BOLD); f(ws, 'F14', f'=SUM(F8:F12)/SUMPRODUCT({CURVE}!D7:D11,B8:B12)*10000', BP, fill=KEYF)
note(ws, 'H8', '结果约 10.37bp，不是正好 10bp：连续复利的 10bp 换成年付利率差 ≈ (e^0.001 − 1)·(1+F) ≈ 10.4bp。说“bp”之前先说清复利方式。', span=5)

# ======================= ASW =======================
ws = ws_new('ASW', '8. Asset swap：把债券变成浮动利率',
 '按面值 100 买债，同时付债券票息、收 SOFR + s。价值为零 ⇒ s = (P_swap − P_mkt) ÷ A，P_swap = c·A + D(n) 是用互换曲线算的债券价格。便宜的债 s > 0，贵的债（如国债）s < 0。（S&B pp. 13–14, 162–169）',
 [38, 14, 3, 50])
lab(ws, 'A4', '票息 c'); inp(ws, 'B4', 0.045, PCT2)
lab(ws, 'A5', '期限 n'); inp(ws, 'B5', 5, '0')
lab(ws, 'A6', '相对 P_swap 的价差（点，正 = 更贵）'); inp(ws, 'B6', 1, '0.00')
lab(ws, 'A8', '年金 A'); f(ws, 'B8', '=SUMPRODUCT((YEAR<=B5)*ALPHA,DF)', DFM); formula_text(ws, 'D8', 'Σ α·D（t ≤ n）')
lab(ws, 'A9', 'D(n)'); f(ws, 'B9', '=INDEX(DF,B5)', DFM, GREEN)
lab(ws, 'A10', 'P_swap（每 100 面值）'); f(ws, 'B10', '=(B4*B8+B9)*100', '0.000'); formula_text(ws, 'D10', '= (c·A + D(n)) × 100')
lab(ws, 'A11', '市价 P_mkt（每 100）'); f(ws, 'B11', '=B10+B6', '0.000')
lab(ws, 'A12', 'ASW 利差 s', BOLD); f(ws, 'B12', '=(B10-B11)/100/B8*10000', BP, fill=KEYF); formula_text(ws, 'D12', '= (P_swap − P_mkt) ÷ A，换成 bp')
note(ws, 'D4', '👉 把 B6 改成 −1（便宜 1 点），利差变为约 +22bp；改成 0，利差为 0。', span=2)
note(ws, 'D14', '用语陷阱：S&B p. 168 的国债例子里 ASW = −55.14bp，书里说债券更贵时利差“变宽”，意思是变得更负。', span=2)

# ======================= 通胀 =======================
ws = ws_new('通胀', '9. 零息通胀互换：复核 S&B p. 264 原例',
 '期末固定端付 N·[(1+BE)^T − 1]，通胀端付 N·[I(T)/I(0) − 1]。BE 就是市场的 breakeven 通胀。（Tuckman 第 4 版未单列通胀章节；S&B 第 8 章 pp. 264–265）',
 [36, 16, 3, 55])
vals = [('名义本金 N（EUR）', 50e6, USD), ('Breakeven 固定利率', 0.0221, PCT2), ('期限 T', 2, '0'), ('基期指数 I(0)', 114.842, '0.000'), ('到期指数 I(T)', 121.0, '0.000')]
for k, (a, v, fm) in enumerate(vals):
    lab(ws, f'A{4+k}', a); inp(ws, f'B{4+k}', v, fm, '来源：Schofield & Bowler, p. 264 例题' if k == 0 else None)
lab(ws, 'A10', '固定端支付'); f(ws, 'B10', '=B4*((1+B5)^B6-1)', USD, fill=KEYF); formula_text(ws, 'D10', '= N·[(1+BE)^T − 1]　书：2,234,420')
lab(ws, 'A11', '通胀端支付'); f(ws, 'B11', '=B4*(B8/B7-1)', USD, fill=KEYF); formula_text(ws, 'D11', '= N·[I(T)/I(0) − 1]　书：2,681,075')
lab(ws, 'A12', '净额（付给通胀接收方）'); f(ws, 'B12', '=B11-B10', USD, fill=KEYF); formula_text(ws, 'D12', '书：446,655（个位差异是四舍五入）')
lab(ws, 'A14', '实际通胀：复利年化'); f(ws, 'B14', '=(B8/B7)^(1/B6)-1', PCT)
lab(ws, 'A15', '实际通胀：单利平均'); f(ws, 'B15', '=(B8/B7-1)/B6', PCT)
note(ws, 'D14', '⚠️ 书上写“平均每年 2.68%”，那是单利平均（B15）。和 breakeven 2.21% 对比应该用复利（B14 = 2.65%）。', span=2)

# ======================= 可取消 =======================
ws = ws_new('可取消', '10. 可取消互换 = 互换 + swaption',
 '“付固定 5 年，第 2 年有权取消” = 付固定 5 年互换 + 买一份 2y3y receiver swaption。用 Bachelier（正态）模型：Receiver = A_fwd·[(K − F)·Φ(−d) + σ√T·φ(d)]，d = (F − K) ÷ σ√T。（Tuckman 第 16 章 p. 433）',
 [40, 16, 3, 55])
lab(ws, 'A4', '取消时点（年）'); inp(ws, 'B4', 2, '0')
lab(ws, 'A5', '互换期限（年）'); inp(ws, 'B5', 5, '0')
lab(ws, 'A6', '正态 vol σ（每年）'); inp(ws, 'B6', 0.01, PCT2, '示意值：100bp/年 的正态波动率')
steps = [
 ('远期年金 A_fwd', '=SUMPRODUCT((YEAR>B4)*(YEAR<=B5)*ALPHA,DF)', DFM, 'Σ α·D（取消时点 < t ≤ 期限）'),
 ('远期互换利率 F', '=(INDEX(DF,B4)-INDEX(DF,B5))/B8', PCT, '= (D(s) − D(e)) ÷ A_fwd'),
 ('行权价 K（= 5y 平价利率）', '=(1-INDEX(DF,B5))/SUMPRODUCT((YEAR<=B5)*ALPHA,DF)', PCT, '= (1 − D(n)) ÷ A'),
 ('σ√T', '=B6*SQRT(B4)', PCT, ''),
 ('d = (F − K) ÷ σ√T', '=(B9-B10)/B11', '0.0000', ''),
 ('Φ(−d)', '=NORMSDIST(-B12)', '0.0000', '标准正态分布函数'),
 ('φ(d)', '=EXP(-(B12^2)/2)/SQRT(2*PI())', '0.0000', '标准正态密度。注意必须写 -(d^2)，见下方陷阱'),
 ('Receiver swaption 价值', '=B8*((B10-B9)*B13+B11*B14)*10000', BP, '每 1 名义本金，以 bp 计'),
 ('5y 年金', '=SUMPRODUCT((YEAR<=B5)*ALPHA,DF)', DFM, ''),
 ('摊成每年多付', '=B15/B16', BP, '= 期权价值 ÷ 5y 年金'),
 ('可取消互换固定利率 ≈', '=B10+B17/10000', PCT, '= K + 每年多付'),
]
for i, (a, fx, fm, t) in enumerate(steps):
    r = 8 + i; lab(ws, f'A{r}', a); f(ws, f'B{r}', fx, fm, fill=KEYF if a.startswith(('Receiver', '摊成', '可取消')) else None); formula_text(ws, f'D{r}', t)
note(ws, 'D4', '👉 把 σ 改成 0.5% 或 1.5%，看取消权利的成本怎么变。', span=2)
note(ws, 'A20', 'Excel 陷阱：写成 EXP(-d^2/2) 时，Excel 先算负号再平方，结果变成 EXP(+d²/2)。做这张表时踩到了，是“核对”表抓出来的。另外，加价差后行权价也会变，严格来说要迭代求解，这里只看量级。', 45)
ws.merge_cells('A20:D20')

# ======================= 核对 =======================
ws = ws_new('核对', '11. 核对：Excel 公式 vs Python',
 'C 列是 Python（lib/ficc/swaps.py）在默认输入下算出的值，是硬编码的参照。D 列 = Excel − Python。改了任何输入（包括“曲线”表的整体平移）后显示“不同”是正常的；改回默认就会恢复。',
 [34, 18, 18, 12, 10], freeze='A6')
lab(ws, 'A4', '总结果', BOLD)
hdr(ws, 5, ['项目', 'Excel', 'Python', '差', '通过?'])
PY = {}; import pathlib; _pv = pathlib.Path(__file__).with_name('irs01_pyvals.py'); PY['__file__'] = str(_pv); exec(open(_pv).read(), PY)
checks = [
 ('D(5)', '=INDEX(DF,5)', PY['D5'], DFM), ('5y 零息利率', '=INDEX(ZERO,5)', PY['z5'], PCT),
 ('5y 平价利率', '=Vanilla!E27', PY['par5'], PCT), ('互换价值（收 4%）', '=Vanilla!E25', PY['pv'], USD),
 ('PV01', '=Vanilla!E29', PY['pv01'], USD), ('DV01（+1bp）', '=Vanilla!E46', PY['dv01'], USD),
 ('OIS 复利 = 远期', '=OIS!B10', PY['f1'], PCT), ('OIS 降息实验', '=OIS!B19', PY['ois_cut'], PCT),
 ('1y1y', '=远期!G7', PY['f11'], PCT), ('2y3y', '=远期!G8', PY['f23'], PCT), ('5y5y', '=远期!G10', PY['f55'], PCT),
 ('5y 零息互换利率', '=零息!B8', PY['zc5'], PCT), ('零息到期支付', '=零息!B9', PY['zcpay'], USD),
 ('摊还平价利率', '=摊还!D14', PY['amort'], PCT), ('摊还 PV01', '=摊还!D16', PY['amort_pv01'], USD),
 ('基差价差 bp', '=Basis!F14', PY['basis'], '0.0000'), ('ASW 利差 bp（贵 1 点）', '=ASW!B12', PY['asw'], '0.0000'),
 ('通胀净额', '=通胀!B12', PY['infl_net'], USD), ('通胀复利年化', '=通胀!B14', PY['infl_pa'], PCT),
 ('Swaption bp', '=可取消!B15', PY['swpn'], '0.0000'), ('可取消利率', '=可取消!B18', PY['cancel'], PCT),
]
for k, (nm, fx, pv, fm) in enumerate(checks):
    r = 6 + k
    f(ws, f'A{r}', nm)
    f(ws, f'B{r}', fx, fm, GREEN)
    c = ws.cell(r, 3, pv); c.font = BLUE; c.number_format = fm; c.border = BOX
    f(ws, f'D{r}', f'=B{r}-C{r}', SCI)
    f(ws, f'E{r}', f'=IF(ABS(D{r})<=1E-6*MAX(1,ABS(C{r})),"通过","不同")', None, fill=OKF)
last = 5 + len(checks)
f(ws, 'B4', f'=IF(COUNTIF(E6:E{last},"通过")={len(checks)},"✅ 全部通过（{len(checks)} 项）","有 "&({len(checks)}-COUNTIF(E6:E{last},"通过"))&" 项不同")', None, BOLD, OKF)

# TOC on 说明
for i, (sn, t) in enumerate(TOC):
    c = home.cell(14 + i, 2, t); c.hyperlink = f"#'{sn}'!A1"; c.font = LINK
    home.cell(14 + i, 1, sn).font = BLACK
home.cell(15 + len(TOC), 1, '核对状态').font = BOLD
f(home, f'B{15+len(TOC)}', "='核对'!B4", None, GREEN, OKF)

for s in wb.worksheets:
    for row in s.iter_rows():
        for c in row:
            if c.font and c.font.name != F:
                c.font = Font(name=F, bold=c.font.bold, italic=c.font.italic, color=c.font.color, size=c.font.size, underline=c.font.underline)
    s.page_setup.orientation = 'landscape'; s.page_setup.fitToWidth = 1; s.sheet_properties.pageSetUpPr.fitToPage = True; s.page_setup.fitToHeight = 0
wb.save(OUT); print('saved', len(wb.sheetnames), 'sheets')
