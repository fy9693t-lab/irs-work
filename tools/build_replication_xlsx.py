"""Build units/irs-02-replication/replication.xlsx: replication pricing, step by step."""
import pathlib
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule

ROOT = pathlib.Path(__file__).resolve().parents[1]
OUT = ROOT / 'units/irs-02-replication/replication.xlsx'
wb = Workbook()
F = 'Arial'
BLUE = Font(name=F, color='0000FF'); BLACK = Font(name=F); GREEN = Font(name=F, color='008000')
BOLD = Font(name=F, bold=True); TITLE = Font(name=F, bold=True, size=14, color='1F4E78')
NOTE = Font(name=F, italic=True, color='595959'); STEP = Font(name=F, color='7F7F7F', size=9)
LINK = Font(name=F, color='0563C1', underline='single'); RED = Font(name=F, bold=True, color='C00000')
HDR = Font(name=F, bold=True, color='FFFFFF'); HFILL = PatternFill('solid', fgColor='1F4E78')
YEL = PatternFill('solid', fgColor='FFFF00'); OKF = PatternFill('solid', fgColor='E2EFDA'); KEYF = PatternFill('solid', fgColor='DDEBF7')
SECF = PatternFill('solid', fgColor='F2F2F2'); TGT = PatternFill('solid', fgColor='FFF2CC'); PORT = PatternFill('solid', fgColor='E4DFEC')
WRAP = Alignment(wrap_text=True, vertical='top'); CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
thin = Side(style='thin', color='BFBFBF'); BOX = Border(top=thin, bottom=thin, left=thin, right=thin)
PCT = '0.0000%'; PCT2 = '0.00%'; DFM = '0.000000'; NUM = '#,##0.0000;(#,##0.0000);-'; USD = '#,##0;(#,##0);-'
C0 = "'1 积木'"

def name(n, ref): wb.defined_names[n] = DefinedName(n, attr_text=ref)
TOC = []
def ws_new(sname, title, concept, widths, height=70):
    ws = wb.create_sheet(sname); TOC.append((sname, title))
    ws['A1'] = title; ws['A1'].font = TITLE
    c = ws['A2']; c.value = concept; c.font = NOTE; c.alignment = WRAP
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max(8, len(widths)))
    ws.row_dimensions[2].height = height
    for i, w in enumerate(widths, 1): ws.column_dimensions[L(i)].width = w
    b = ws.cell(1, max(8, len(widths)), '← 返回目录'); b.hyperlink = "#'0 原理'!A1"; b.font = LINK
    ws.sheet_view.showGridLines = False
    return ws
def hdr(ws, row, labels, col=1, fill=HFILL):
    for j, t in enumerate(labels):
        c = ws.cell(row, col + j, t); c.font = HDR; c.fill = fill; c.alignment = CENTER; c.border = BOX
    ws.row_dimensions[row].height = 32
def inp(ws, ref, v, fmt=None, note=None):
    c = ws[ref]; c.value = v; c.font = BLUE; c.fill = YEL; c.border = BOX
    if fmt: c.number_format = fmt
    if note: c.comment = Comment(note, 'course')
def f(ws, ref, formula, fmt=None, font=BLACK, fill=None):
    c = ws[ref]; c.value = formula; c.font = font; c.border = BOX
    if fmt: c.number_format = fmt
    if fill: c.fill = fill
def lab(ws, ref, text, font=BLACK):
    ws[ref] = text; ws[ref].font = font
    if isinstance(text, str) and text.startswith('='): ws[ref].data_type = 's'
def txt(ws, ref, text, font=STEP):
    ws[ref] = text; ws[ref].font = font
    if isinstance(text, str) and text.startswith('='): ws[ref].data_type = 's'
def section(ws, row, text, ncol=8):
    for j in range(1, ncol + 1): ws.cell(row, j).fill = SECF
    ws.cell(row, 1, text).font = BOLD
def note(ws, ref, text, span_rows=1, span_cols=1):
    ws[ref] = text; ws[ref].font = NOTE; ws[ref].alignment = WRAP
    c = ws[ref]
    if span_rows > 1 or span_cols > 1:
        ws.merge_cells(start_row=c.row, start_column=c.column, end_row=c.row + span_rows - 1, end_column=c.column + span_cols - 1)
def tick(ws, ref, cond_ok):
    f(ws, ref, f'=IF({cond_ok},"✓ 相同","✗ 不同")', None, BOLD, OKF)

# ============ 0 原理 ============
home = wb.active; home.title = '0 原理'; home.sheet_view.showGridLines = False
home.column_dimensions['A'].width = 6; home.column_dimensions['B'].width = 30; home.column_dimensions['C'].width = 90
home['A1'] = '复制定价（Replication）：所有固收产品定价的共同方法'; home['A1'].font = TITLE
home['B3'] = '核心原理（一价定律）'; home['B3'].font = BOLD
home['C3'] = '如果两样东西在将来的每一个时点、每一种情景下付的钱都完全一样，那么它们今天的价格必须一样。否则就可以“买便宜的、卖贵的”，将来现金流互相抵消，今天白赚一笔：这叫套利。'
home['C3'].alignment = WRAP; home.row_dimensions[3].height = 48
home['B5'] = '五步复制法（每个产品都按这个走）'; home['B5'].font = BOLD
steps = [
 ('① 写出目标现金流', '要定价的产品在每个时点付多少？用表格列出来。如果金额取决于将来的利率或汇率，就列出多种情景。'),
 ('② 找积木', '找今天就能买卖、价格已知的工具：零息债（价格 = D）、即期汇率、存款等。'),
 ('③ 搭组合', '用积木搭一个组合，让它在每个时点、每种情景下的现金流都和目标完全相同。表里用“✓ 相同”逐格核对。'),
 ('④ 价格 = 组合成本', '组合今天的成本，就是目标产品今天的价格。不需要预测利率。'),
 ('⑤ 套利检查', '如果市场报价 ≠ 组合成本，就买便宜的、卖贵的，锁定无风险利润。正因为有人会这样做，价格才会被拉回组合成本。'),
]
for i, (a, b) in enumerate(steps):
    r = 6 + i
    home.cell(r, 2, a).font = BOLD; c = home.cell(r, 3, b); c.font = BLACK; c.alignment = WRAP; home.row_dimensions[r].height = 34
home['B12'] = '颜色'; home['B12'].font = BOLD
home['C12'] = '蓝字黄底 = 输入（可改）｜浅黄底 = 目标现金流｜浅紫底 = 复制组合的现金流｜浅绿底 = 核对（✓ 相同）｜浅蓝底 = 关键结果'
home['B14'] = '目录（点击跳转）'; home['B14'].font = BOLD
home['B13'] = '教材'; home['B13'].font = BOLD
home['C13'] = 'Tuckman & Serrat 第 4 版第 1 章（p. 49）Prices, Discount Factors, and Arbitrage；第 2 章（p. 65）；第 13 章（p. 319）。辅助参考 S&B 2.5（pp. 43–48）；Neftci 第 2 章 套利定理。'
home['C13'].alignment = WRAP; home.row_dimensions[13].height = 30

# ============ 1 积木 ============
ws = ws_new('1 积木', '1. 积木：零息债',
 '最基本的积木是零息债：今天付 D(t)，t 年后拿回 1 元。市场报的是平价互换利率，用 bootstrap 换成 D（推导见 derivation-bootstrap.md）。以后所有表都只用这里的 D 来定价。改黄色格子，后面所有表都会跟着变。',
 [8, 14, 14, 18, 16, 4, 60], 52)
hdr(ws, 4, ['年 t', '平价利率 R(t)', '贴现因子 D(t)', '零息债价格（面值 100）', '1 年远期 F(t)'])
par = [0.0390, 0.0370, 0.0360, 0.0358, 0.0360]
for k in range(5):
    r = 5 + k
    f(ws, f'A{r}', k + 1, '0')
    inp(ws, f'B{r}', par[k], PCT2)
    f(ws, f'C{r}', '=1/(1+B5)' if k == 0 else f'=(1-B{r}*SUM($C$5:C{r-1}))/(1+B{r})', DFM, fill=KEYF)
    f(ws, f'D{r}', f'=100*C{r}', NUM)
    f(ws, f'E{r}', '=1/C5-1' if k == 0 else f'=C{r-1}/C{r}-1', PCT)
name('DF', f"{C0}!$C$5:$C$9"); name('FWD', f"{C0}!$E$5:$E$9")
note(ws, 'G5', '例：第 2 年零息债今天卖 92.998，两年后付 100。它是一个“确定的 100 元”，没有任何不确定性。', 3)
note(ws, 'G8', '远期 F 列在第 2 张表里推导，这里先给出。', 2)

# ============ 2 远期 ============
ws = ws_new('2 远期', '2. 远期利率：用两条路线复制“两年后的 100 元”',
 '目标：两年后拿到 100 元。路线 A：直接买 2 年零息债。路线 B：先买 1 年零息债，到第 1 年末再按今天约定的利率 F 投资一年。两条路线终点相同，成本必须相同，由此确定唯一不套利的 F。把 B5 改成别的利率，看套利怎么赚钱。',
 [34, 16, 16, 16, 4, 56], 58)
lab(ws, 'A4', '名义金额 N'); inp(ws, 'B4', 100, NUM)
lab(ws, 'A5', '有人报给你的远期利率（可改）'); inp(ws, 'B5', 0.04, PCT2, '试试 4%、3%、或者等于 C13 的公平远期')
section(ws, 7, '① 目标现金流 & ③ 两条路线', 6)
hdr(ws, 8, ['', '今天（t=0）', '第 1 年末', '第 2 年末'])
lab(ws, 'A9', '目标：两年后拿到 N'); f(ws, 'D9', '=B4', NUM, fill=TGT)
lab(ws, 'A10', '路线 A：买 2 年零息债')
f(ws, 'B10', '=-B4*INDEX(DF,2)', NUM, fill=PORT); f(ws, 'D10', '=B4', NUM, fill=PORT)
lab(ws, 'A11', '路线 B：买 X 张 1 年零息债，再按 F 投资')
f(ws, 'B11', '=-B14*INDEX(DF,1)', NUM, fill=PORT); f(ws, 'C11', '=B14-B14', NUM, fill=PORT); f(ws, 'D11', '=B14*(1+B5)', NUM, fill=PORT)
txt(ws, 'E11', '第 1 年末：收 X、投出 X，净 0')
section(ws, 13, '② 关键量', 6)
lab(ws, 'A14', 'X = 第 1 年末需要准备的钱 = N/(1+F)'); f(ws, 'B14', '=B4/(1+B5)', NUM)
lab(ws, 'A15', '路线 A 成本'); f(ws, 'B15', '=-B10', NUM)
lab(ws, 'A16', '路线 B 成本 = X × D(1)'); f(ws, 'B16', '=-B11', NUM)
lab(ws, 'A17', '公平远期 F = D(1)/D(2) − 1', BOLD); f(ws, 'B17', '=INDEX(DF,1)/INDEX(DF,2)-1', PCT, fill=KEYF)
section(ws, 19, '⑤ 套利检查', 6)
lab(ws, 'A20', '哪条路线便宜？'); f(ws, 'B20', '=IF(ABS(B15-B16)<0.0000001,"一样贵：没有套利",IF(B16<B15,"B 便宜：买 B、卖 A","A 便宜：买 A、卖 B"))')
lab(ws, 'A21', '今天无风险利润（每 N）', BOLD); f(ws, 'B21', '=ABS(B15-B16)', NUM, fill=KEYF)
hdr(ws, 23, ['套利组合', '今天', '第 1 年末', '第 2 年末'])
lab(ws, 'A24', '买便宜路线')
f(ws, 'B24', '=IF(B16<B15,B11,B10)', NUM); f(ws, 'C24', '=IF(B16<B15,C11,0)', NUM); f(ws, 'D24', '=IF(B16<B15,D11,D10)', NUM)
lab(ws, 'A25', '卖贵路线（反向）')
f(ws, 'B25', '=IF(B16<B15,-B10,-B11)', NUM); f(ws, 'C25', '=IF(B16<B15,0,-C11)', NUM); f(ws, 'D25', '=IF(B16<B15,-D10,-D11)', NUM)
lab(ws, 'A26', '合计', BOLD)
for col in 'BCD': f(ws, f'{col}26', f'={col}24+{col}25', NUM, BOLD, OKF)
note(ws, 'F9', '路线 B 第 2 年末拿到 X×(1+F)。X 是按“正好拿回 N”算的，所以两条路线终点都是 N（D10 = D11）。', 3)
note(ws, 'F24', '合计行：今天为正（赚钱），将来全是 0（没有风险）。这就是套利。只有 F = 公平远期时利润才为 0。', 3)
note(ws, 'F14', '结论：F 不是猜出来的，而是由 D(1) 和 D(2) 唯一确定的。', 2)

# ============ 3 一期浮动 ============
ws = ws_new('3 一期浮动', '3. 复制一期浮动利息：不管利率是多少，组合都付出同样的钱',
 '目标：第 i 年末收到 N × r，r 是第 i−1 年末才定下来的 1 年期利率，今天不知道。组合：今天买一张第 i−1 年末付 N 的零息债、卖一张第 i 年末付 N 的零息债。第 i−1 年末收到 N，按当时的利率 r 存一年；第 i 年末取回 N(1+r)，还掉 N，剩 N×r。下表用 9 种利率情景逐一核对。',
 [30, 14, 14, 14, 14, 14, 12, 12, 50], 70)
lab(ws, 'A4', '名义本金 N'); inp(ws, 'B4', 100, NUM)
lab(ws, 'A5', '第几期 i（2–5）'); inp(ws, 'B5', 2, '0')
section(ws, 7, '② 积木 & ④ 组合今天的成本', 9)
lab(ws, 'A8', '买：第 i−1 年末付 N 的零息债'); f(ws, 'C8', '=-B4*INDEX(DF,B5-1)', NUM, fill=PORT); txt(ws, 'D8', '花 N × D(i−1)')
lab(ws, 'A9', '卖：第 i 年末付 N 的零息债'); f(ws, 'C9', '=B4*INDEX(DF,B5)', NUM, fill=PORT); txt(ws, 'D9', '收 N × D(i)')
lab(ws, 'A10', '组合今天净成本', BOLD); f(ws, 'C10', '=-(C8+C9)', NUM, fill=KEYF); txt(ws, 'D10', '= N × [D(i−1) − D(i)]  ← 这就是浮动利息的价格')
section(ws, 12, '① 目标 vs ③ 组合：9 种利率情景', 9)
hdr(ws, 13, ['情景：第 i−1 年末的利率 r', '第 i−1 年末：零息债到期收', '第 i−1 年末：存出', '第 i 年末：存款取回', '第 i 年末：还卖出的零息债', '组合净得', '目标 N×r', '', ''])
hdr(ws, 13, ['核对'], col=8)
rates = [0.0, 0.01, 0.02, 0.03, 0.035, 0.04, 0.05, 0.06, 0.08]
for k, rr in enumerate(rates):
    r = 14 + k
    inp(ws, f'A{r}', rr, PCT2)
    f(ws, f'B{r}', '=$B$4', NUM, fill=PORT); f(ws, f'C{r}', '=-$B$4', NUM, fill=PORT)
    f(ws, f'D{r}', f'=$B$4*(1+A{r})', NUM, fill=PORT); f(ws, f'E{r}', '=-$B$4', NUM, fill=PORT)
    f(ws, f'F{r}', f'=B{r}+C{r}+D{r}+E{r}', NUM, fill=PORT)
    f(ws, f'G{r}', f'=$B$4*A{r}', NUM, fill=TGT)
    tick(ws, f'H{r}', f'ABS(F{r}-G{r})<0.0000001')
section(ws, 24, '意义：价格 = 组合成本，而且正好等于“用远期利率算的现值”', 9)
lab(ws, 'A25', '组合成本 ÷ [N × D(i)]'); f(ws, 'C25', '=C10/(B4*INDEX(DF,B5))', PCT, fill=KEYF); txt(ws, 'D25', '这个“隐含利率”就是第 i 期的远期 F')
lab(ws, 'A26', '第 i 期远期 F（积木表）'); f(ws, 'C26', '=INDEX(FWD,B5)', PCT, GREEN)
lab(ws, 'A27', '核对'); tick(ws, 'C27', 'ABS(C25-C26)<0.0000001')
note(ws, 'I14', '看 F 列和 G 列：不管 r 是 0% 还是 8%，组合净得都和目标一样。所以两者今天必须同价（一价定律）。组合成本可以直接算出（C10），所以浮动利息就有了价格，完全不需要猜 r。', 5)
note(ws, 'I20', '👉 把 A 列改成任何利率，或把 B5 改成别的期数，✓ 仍然成立。', 2)
note(ws, 'I25', '第 25–27 行说明：“假设未来利率 = 远期利率，再贴现”和复制得到的价格完全一样。远期不是预测，而是复制成本。', 3)

# ============ 4 浮动端 ============
ws = ws_new('4 浮动端', '4. 复制整条浮动端（5 年）：一张 FRN 减一张零息债',
 '把第 3 表的复制逐期叠加：第 1 期组合 = 买 D(0)=1、卖 D(1)；第 2 期 = 买 D(1)、卖 D(2)；……中间的买卖互相抵消，最后只剩“今天投入 1（存款滚动）、卖一张第 5 年零息债”。所以浮动端价格 = N × (1 − D(5))。下面用 3 条不同的利率路径核对。第 1 期利率今天已知（= 积木表的 1 年利率）。',
 [30, 13, 13, 13, 13, 13, 4, 50], 70)
lab(ws, 'A4', '名义本金 N'); inp(ws, 'B4', 100, NUM)
section(ws, 6, '② & ④ 组合成本：逐期复制成本相加', 8)
hdr(ws, 7, ['', '第 1 期', '第 2 期', '第 3 期', '第 4 期', '第 5 期'])
lab(ws, 'A8', 'N × [D(i−1) − D(i)]')
for i in range(1, 6):
    col = L(1 + i)
    f(ws, f'{col}8', f'=$B$4*(1-INDEX(DF,1))' if i == 1 else f'=$B$4*(INDEX(DF,{i-1})-INDEX(DF,{i}))', NUM, fill=PORT)
lab(ws, 'A9', '合计（逐期相加）', BOLD); f(ws, 'B9', '=SUM(B8:F8)', NUM, fill=KEYF)
lab(ws, 'A10', 'N × (1 − D(5))', BOLD); f(ws, 'B10', '=B4*(1-INDEX(DF,5))', NUM, fill=KEYF)
lab(ws, 'A11', '核对：相消后相等'); tick(ws, 'B11', 'ABS(B9-B10)<0.0000001')
section(ws, 13, '① 目标 vs ③ 组合：三条利率路径（第 2–5 期利率可改）', 8)
paths = [('路径 1：利率下行', [0.030, 0.025, 0.025, 0.030]), ('路径 2：利率上行', [0.045, 0.055, 0.060, 0.060]), ('路径 3：震荡', [0.020, 0.060, 0.010, 0.050])]
row = 14
for pname, rs in paths:
    hdr(ws, row, [pname, '第 1 年末', '第 2 年末', '第 3 年末', '第 4 年末', '第 5 年末'])
    lab(ws, f'A{row+1}', '当期利率 r（期初定）')
    f(ws, f'B{row+1}', f"=1/INDEX(DF,1)-1", PCT, GREEN)
    for j, rv in enumerate(rs): inp(ws, f'{L(3+j)}{row+1}', rv, PCT2)
    lab(ws, f'A{row+2}', '目标：浮动利息 N×r')
    for j in range(5):
        col = L(2 + j); f(ws, f'{col}{row+2}', f'=$B$4*{col}{row+1}', NUM, fill=TGT)
    lab(ws, f'A{row+3}', '组合：存款滚动付出的利息')
    for j in range(5):
        col = L(2 + j); f(ws, f'{col}{row+3}', f'=$B$4*(1+{col}{row+1})-$B$4', NUM, fill=PORT)
    lab(ws, f'A{row+4}', '核对')
    for j in range(5):
        col = L(2 + j); tick(ws, f'{col}{row+4}', f'ABS({col}{row+2}-{col}{row+3})<0.0000001')
    row += 6
note(ws, 'H14', '组合的具体做法：今天存入 N 元（花 N）、卖一张第 5 年付 N 的零息债（收 N×D(5)），净花 N×(1−D(5))。每年末把利息取出来付给对方，本金 N 继续按新利率存；第 5 年末取回本金 N，正好还掉卖出的零息债。', 6)
note(ws, 'H21', '三条路径利息完全不同，但组合每年都正好付出当年的浮动利息（全部 ✓）。所以浮动端价格 = N × (1 − D(5))，跟路径无关。', 4)
note(ws, 'H26', '这也就是“浮动利率债（FRN）永远值面值”：存款滚动 + 期末还本 = FRN，今天值 N。', 3)

# ============ 5 互换 ============
ws = ws_new('5 互换', '5. 复制利率互换：固定端 = 一串零息债，浮动端 = 第 4 表',
 '收固定、付浮动的互换 = 收一串固定现金流（用零息债复制，成本 N×K×D(i)）− 付浮动（用第 4 表复制，成本 N×(1−D(5))）。价值 = 两个复制成本之差。平价利率 K* 让价值为 0。如果交易商报的固定利率 ≠ K*，就有套利。',
 [44, 14, 14, 14, 14, 14, 4, 50], 58)
lab(ws, 'A4', '名义本金 N'); inp(ws, 'B4', 100000000, USD)
lab(ws, 'A5', '固定利率 K（你收）'); inp(ws, 'B5', 0.04, PCT2)
section(ws, 7, '① 目标现金流（以路径 1 为例；浮动部分随路径变）& ③ 复制', 8)
hdr(ws, 8, ['', '第 1 年末', '第 2 年末', '第 3 年末', '第 4 年末', '第 5 年末'])
lab(ws, 'A9', '收固定 N×K')
lab(ws, 'A10', '复制固定：零息债成本 N×K×D')
lab(ws, 'A11', '付浮动 −N×r（路径 1）')
for j in range(5):
    col = L(2 + j)
    f(ws, f'{col}9', '=$B$4*$B$5', USD, fill=TGT)
    f(ws, f'{col}10', f'=$B$4*$B$5*INDEX(DF,{j+1})', USD, fill=PORT)
    f(ws, f'{col}11', f"=-$B$4*'4 浮动端'!{col}15", USD, fill=TGT)
section(ws, 13, '④ 价值 = 复制成本之差', 8)
lab(ws, 'A14', '固定端复制成本 = N×K×ΣD'); f(ws, 'B14', '=SUM(B10:F10)', USD)
lab(ws, 'A15', '浮动端复制成本 = N×(1−D(5))'); f(ws, 'B15', '=B4*(1-INDEX(DF,5))', USD)
lab(ws, 'A16', '互换价值（收固定）', BOLD); f(ws, 'B16', '=B14-B15', USD, fill=KEYF)
lab(ws, 'A17', '年金 A = ΣD'); f(ws, 'B17', '=SUM(DF)', DFM)
lab(ws, 'A18', '平价利率 K* = (1−D(5))/A', BOLD); f(ws, 'B18', '=(1-INDEX(DF,5))/B17', PCT, fill=KEYF)
lab(ws, 'A19', '核对：价值 = N×(K−K*)×A'); tick(ws, 'B19', 'ABS(B16-B4*(B5-B18)*B17)<0.01')
section(ws, 21, '⑤ 套利：交易商报价 ≠ K* 时', 8)
lab(ws, 'A22', '交易商愿意付给你的固定利率'); inp(ws, 'B22', 0.037, PCT2, '交易商报 3.70% 收浮动付固定；平价只有 3.60%')
lab(ws, 'A23', '和交易商做：收报价固定、付浮动（价值）'); f(ws, 'B23', '=B4*B22*B17-B4*(1-INDEX(DF,5))', USD)
lab(ws, 'A24', '对冲：用积木按 K* 付固定、收浮动（成本 0）'); f(ws, 'B24', '=-B4*B18*B17+B4*(1-INDEX(DF,5))', USD)
lab(ws, 'A25', '今天锁定的利润', BOLD); f(ws, 'B25', '=B23+B24', USD, fill=KEYF)
lab(ws, 'A26', '= N × (报价 − K*) × A'); f(ws, 'B26', '=B4*(B22-B18)*B17', USD)
lab(ws, 'A27', '每年末净现金流 = N × (报价 − K*)（浮动互相抵消）'); f(ws, 'B27', '=B4*(B22-B18)', USD)
note(ws, 'H9', '第 10 行：每一笔固定现金流都是确定的，就是一张零息债，成本 = 金额 × D。第 11 行的浮动现金流随路径变，但第 4 表已经证明：不管什么路径，它都能用“存款滚动 − 零息债”复制，成本 N×(1−D(5))。', 6)
note(ws, 'H22', '实际中交易商报价会贴着 K*，因为偏离多少，就会有人按第 23–25 行把差价套走。', 3)

# ============ 6 FX 远期 ============
ws = ws_new('6 FX远期', '6. 同一套方法用在别的产品：FX 远期（抛补利率平价）',
 '目标：1 年后用 F 美元买 1 欧元。复制：今天借入美元，按即期汇率换成欧元，把欧元存一年，到期正好有 1 欧元；同时要还美元借款。成本相等 ⇒ F = S × D_EUR / D_USD。这说明五步复制法不只用于利率：任何产品都先写现金流，再用积木复制。',
 [42, 14, 14, 14, 14, 4, 52], 58)
lab(ws, 'A4', '即期汇率 S（USD / 1 EUR）'); inp(ws, 'B4', 1.08, '0.0000')
lab(ws, 'A5', '期限（年）'); inp(ws, 'B5', 1, '0')
lab(ws, 'A6', 'USD 贴现因子 D_USD'); f(ws, 'B6', '=INDEX(DF,B5)', DFM, GREEN)
lab(ws, 'A7', 'EUR 贴现因子 D_EUR'); inp(ws, 'B7', 0.975, DFM, '示意值：约 2.56% 的 EUR 利率')
lab(ws, 'A8', '有人报的远期汇率（可改）'); inp(ws, 'B8', 1.10, '0.0000')
section(ws, 10, '① 目标 & ③ 复制（单位：1 欧元）', 6)
hdr(ws, 11, ['', '今天 USD', '今天 EUR', '到期 USD', '到期 EUR'])
hdr(ws, 11, ['到期 EUR'], col=5)
lab(ws, 'A12', '目标：到期付 F 美元、收 1 欧元')
f(ws, 'D12', '=-B18', '0.0000', fill=TGT); f(ws, 'E12', '1', '0.0000', fill=TGT)
ws['E12'] = 1
lab(ws, 'A13', '买 EUR 零息债（到期 1 EUR）'); f(ws, 'C13', '=-B7', '0.0000', fill=PORT); f(ws, 'E13', '1', '0.0000', fill=PORT); ws['E13'] = 1
lab(ws, 'A14', '即期把 USD 换成 EUR'); f(ws, 'B14', '=-B7*B4', '0.0000', fill=PORT); f(ws, 'C14', '=B7', '0.0000', fill=PORT)
lab(ws, 'A15', '借 USD（卖 USD 零息债），到期还'); f(ws, 'B15', '=B7*B4', '0.0000', fill=PORT); f(ws, 'D15', '=-B7*B4/B6', '0.0000', fill=PORT)
lab(ws, 'A16', '组合合计', BOLD)
for col in 'BCDE': f(ws, f'{col}16', f'=SUM({col}13:{col}15)', '0.0000', BOLD, PORT)
section(ws, 17, '④ 价格 & ⑤ 套利', 6)
lab(ws, 'A18', '公平远期 F = S × D_EUR / D_USD', BOLD); f(ws, 'B18', '=B4*B7/B6', '0.0000', fill=KEYF)
lab(ws, 'A19', '核对：组合今天净成本为 0、到期现金流 = 目标'); tick(ws, 'B19', 'AND(ABS(B16)<0.0000001,ABS(C16)<0.0000001,ABS(D16-D12)<0.0000001,ABS(E16-E12)<0.0000001)')
lab(ws, 'A20', '报价 − 公平值（每 1 EUR 的 USD）'); f(ws, 'B20', '=B8-B18', '0.0000')
lab(ws, 'A21', '套利做法'); f(ws, 'B21', '=IF(ABS(B20)<0.000001,"没有套利",IF(B20>0,"报价太高：卖远期（到期卖 EUR 收报价），同时做上面的复制组合","报价太低：买远期，同时做复制组合的反向"))')
lab(ws, 'A22', '到期无风险利润（每 1 EUR）', BOLD); f(ws, 'B22', '=ABS(B20)', '0.0000', fill=KEYF)
note(ws, 'G12', '组合今天：花 D_EUR 欧元买零息债，这些欧元来自用美元换汇，美元来自借款，所以今天净现金流为 0。到期：收 1 欧元，还美元借款 S×D_EUR/D_USD，正好就是“付 F 美元、收 1 欧元”。', 6)
note(ws, 'G19', '对照前面几张表：结构完全一样。写现金流 → 找积木 → 搭组合 → 价格 = 成本 → 套利检查。以后学期货、FRA、CDS、期权，都是这五步。', 4)

# ============ 7 模板 ============
ws = ws_new('7 模板', '7. 空白模板：以后遇到新产品，照这五步填',
 '复制下面的格子给新产品用。先在“目标”行写出每个时点的现金流；再在“积木”行列出能用的工具；调整积木的数量，直到“核对”行全部 ✓；最后“价格 = 组合今天的成本”。',
 [30, 14, 14, 14, 14, 14, 4, 46], 48)
section(ws, 4, '产品名称：', 8); inp(ws, 'B4', '（填写）')
hdr(ws, 6, ['', '今天', '时点 1', '时点 2', '时点 3', '时点 4'])
lab(ws, 'A7', '① 目标现金流', BOLD)
for j in range(5): inp(ws, f'{L(2+j)}7', None, NUM)
lab(ws, 'A8', '② 积木 1：'); lab(ws, 'A9', '② 积木 2：'); lab(ws, 'A10', '② 积木 3：')
for rr in (8, 9, 10):
    for j in range(5): inp(ws, f'{L(2+j)}{rr}', None, NUM)
lab(ws, 'A11', '③ 组合合计', BOLD)
for j in range(5):
    col = L(2 + j); f(ws, f'{col}11', f'=SUM({col}8:{col}10)', NUM, BOLD, PORT)
lab(ws, 'A12', '核对：时点现金流相同？')
for j in range(1, 5):
    col = L(2 + j); f(ws, f'{col}12', f'=IF(AND({col}7="",{col}11=0),"",IF(ABS({col}11-N({col}7))<0.0000001,"✓ 相同","✗ 不同"))', None, BOLD, OKF)
lab(ws, 'A13', '④ 价格 = 组合今天的成本', BOLD); f(ws, 'B13', '=-B11', NUM, fill=KEYF)
lab(ws, 'A14', '⑤ 市场报价'); inp(ws, 'B14', None, NUM)
lab(ws, 'A15', '⑤ 报价 − 价格（≠ 0 就有套利）'); f(ws, 'B15', '=IF(B14="","",B14-B13)', NUM)
note(ws, 'H7', '提示：积木的“今天”格填负数（买入花钱）或正数（卖出收钱）。如果目标的现金流依赖将来的变量，就复制这张表做多个情景，确认每个情景都 ✓。', 6)

# ============ 核对 ============
ws = ws_new('核对', '核对：Excel vs Python（默认输入下）', 'C 列是 Python 计算的参照值。改了输入后显示“不同”是正常的。', [34, 18, 18, 12, 10], 30)
import math
D = []; s = 0.0
for R in par:
    d = (1 - R * s) / (1 + R); D.append(d); s += d
A = sum(D); Kst = (1 - D[4]) / A
checks = [
 ('D(2)', "=INDEX(DF,2)", D[1], DFM), ('公平远期 F(2)', "='2 远期'!B17", D[0] / D[1] - 1, PCT),
 ('套利利润（F=4%）', "='2 远期'!B21", abs(100 * D[1] - 100 / 1.04 * D[0]), NUM),
 ('第 2 期浮动利息价格（N=100）', "='3 一期浮动'!C10", 100 * (D[0] - D[1]), NUM),
 ('浮动端价格（N=100）', "='4 浮动端'!B10", 100 * (1 - D[4]), NUM),
 ('互换价值（1 亿，收 4%）', "='5 互换'!B16", 1e8 * (0.04 - Kst) * A, USD),
 ('平价利率 K*', "='5 互换'!B18", Kst, PCT),
 ('互换套利利润（报 3.70%）', "='5 互换'!B25", 1e8 * (0.037 - Kst) * A, USD),
 ('FX 公平远期', "='6 FX远期'!B18", 1.08 * 0.975 / D[0], '0.0000'),
]
hdr(ws, 4, ['项目', 'Excel', 'Python', '差', '通过?'])
for k, (nm, fx, pv, fm) in enumerate(checks):
    r = 5 + k
    lab(ws, f'A{r}', nm); f(ws, f'B{r}', fx, fm, GREEN)
    c = ws.cell(r, 3, pv); c.font = BLUE; c.number_format = fm; c.border = BOX
    f(ws, f'D{r}', f'=B{r}-C{r}', '0.0E+00')
    f(ws, f'E{r}', f'=IF(ABS(D{r})<=1E-6*MAX(1,ABS(C{r})),"通过","不同")', None, fill=OKF)
last = 4 + len(checks)
lab(ws, 'A3', '总结果', BOLD)
f(ws, 'B3', f'=IF(COUNTIF(E5:E{last},"通过")={len(checks)},"✅ 全部通过（{len(checks)} 项）","有不同")', None, BOLD, OKF)

for i, (sn, t) in enumerate(TOC):
    c = home.cell(15 + i, 3, t); c.hyperlink = f"#'{sn}'!A1"; c.font = LINK
    home.cell(15 + i, 2, sn).font = BLACK
home.cell(16 + len(TOC), 2, '核对状态').font = BOLD
f(home, f'C{16+len(TOC)}', "='核对'!B3", None, GREEN, OKF)

# global tick colouring
for s in wb.worksheets:
    s.conditional_formatting.add('A1:Z60', FormulaRule(formula=['ISNUMBER(SEARCH("✗",A1))'], fill=PatternFill('solid', fgColor='FFC7CE')))
    s.page_setup.orientation = 'landscape'; s.sheet_properties.pageSetUpPr.fitToPage = True; s.page_setup.fitToWidth = 1; s.page_setup.fitToHeight = 0
OUT.parent.mkdir(parents=True, exist_ok=True)
wb.save(OUT); print('saved', OUT)
