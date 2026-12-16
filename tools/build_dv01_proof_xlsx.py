"""Build units/irs-03-risk/dv01_proof.xlsx: the DV01 proof as visible Excel steps + graded exercises."""
import pathlib
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule

ROOT = pathlib.Path(__file__).resolve().parents[1]
OUT = ROOT / 'units/irs-03-risk/dv01_proof.xlsx'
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
PCT = '0.0000%'; PCT2 = '0.00%'; DFM = '0.000000'; USD = '#,##0;(#,##0);-'; BPF = '0.0000" bp"'; SCI = '0.0E+00'; F6 = '0.000000'
C1 = "'1 曲线'"; C2 = "'2 引理1'"; C3 = "'3 引理2'"; C4 = "'4 DV01拆分'"; C5 = "'5 零息vs远期'"; C6 = "'6 平价vs远期'"

def name(n, ref): wb.defined_names[n] = DefinedName(n, attr_text=ref)
TOC = []
def ws_new(sname, title, concept, widths, height=62):
    ws = wb.create_sheet(sname); TOC.append((sname, title))
    ws['A1'] = title; ws['A1'].font = TITLE
    c = ws['A2']; c.value = concept; c.font = NOTE; c.alignment = WRAP
    last = min(14, max(9, len(widths)))
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last)
    ws.row_dimensions[2].height = height
    for i, w in enumerate(widths, 1): ws.column_dimensions[L(i)].width = w
    b = ws.cell(1, last, '← 返回说明'); b.hyperlink = "#'说明'!A1"; b.font = LINK
    ws.sheet_view.showGridLines = False
    return ws
def hdr(ws, row, labels, col=1):
    for j, t in enumerate(labels):
        c = ws.cell(row, col + j, t); c.font = HDR; c.fill = HFILL; c.alignment = CENTER; c.border = BOX
    ws.row_dimensions[row].height = 34
def steprow(ws, row, texts, col=1):
    for j, t in enumerate(texts):
        c = ws.cell(row, col + j, t); c.font = STEP; c.alignment = CENTER; c.data_type = 's'
    ws.row_dimensions[row].height = 26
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
def section(ws, row, text, ncol=10):
    for j in range(1, ncol + 1): ws.cell(row, j).fill = SECF
    ws.cell(row, 1, text).font = BOLD
def note(ws, ref, text, rows=1, cols=1):
    ws[ref] = text; ws[ref].font = NOTE; ws[ref].alignment = WRAP
    c = ws[ref]
    if rows > 1 or cols > 1:
        ws.merge_cells(start_row=c.row, start_column=c.column, end_row=c.row + rows - 1, end_column=c.column + cols - 1)
def tick(ws, ref, cond):
    f(ws, ref, f'=IF({cond},"✓","✗")', None, BOLD, OKF)

PAR = [0.039, 0.037, 0.036, 0.0358, 0.036, 0.0365, 0.037, 0.0375, 0.038, 0.0385]
R1, R10 = 8, 17   # data rows for years 1..10 on every per-year sheet

# ======================= 说明 =======================
home = wb.active; home.title = '说明'; home.sheet_view.showGridLines = False
home.column_dimensions['A'].width = 18; home.column_dimensions['B'].width = 100
home['A1'] = 'DV01 证明配套表：每一步都用公式算出来'; home['A1'].font = TITLE
rows = [
 ('用途', '配合 dv01-proof-detailed.md（网页版“DV01 证明详解”）。网页上的每个式子，这里都有一列公式把它算出来，并用 ✓ 核对。最后一张“练习”表有 14 道题，填数字自动批改。'),
 ('交易', '10 年（可改 n ≤ 10）、收固定 K = 4%、名义本金 1 亿、冲击 b = 10bp。曲线和你练习版的 1–10 年完全相同（3.90, 3.70, 3.60, 3.58, 3.60, 3.65, 3.70, 3.75, 3.80, 3.85%）。'),
 ('建议顺序', '1 曲线 → 2 引理1 → 3 引理2 → 4 DV01拆分 → 5 零息vs远期 → 6 平价vs远期 → 7 练习。每张表第 2 行是这一步要证明什么。'),
 ('实验', '改“1 曲线”的黄色格子：① 平价全部改成 4%（平坦）：第 6 张表里“权重变化部分”变成 0，平价和远期 DV01 相等。② 改成 5.0%, 4.9%, … 4.1%（倒挂）：远期 DV01 超过平价。③ 把 b 改成 1：所有差别按比例缩小。'),
 ('颜色', '蓝字黄底 = 输入；黑字 = 公式；绿字 = 引用别的表；浅蓝底 = 关键结果；浅绿底 ✓ = 核对通过（✗ 变红）。'),
 ('练习版', 'dv01_proof_practice.xlsx：同样的表，公式格变成橙色空格，自己写，写对变绿。'),
]
for i, (a, b) in enumerate(rows):
    r = 3 + i; home.cell(r, 1, a).font = BOLD; c = home.cell(r, 2, b); c.font = BLACK; c.alignment = WRAP; home.row_dimensions[r].height = 36
home['A10'] = '目录'; home['A10'].font = BOLD

# ======================= 1 曲线 =======================
ws = ws_new('1 曲线', '1. 曲线与三种冲击：同一条曲线，三种“+b”',
 '目标：算出 4 组贴现因子。基准 D 由平价利率 bootstrap；平价冲击 = 平价 +b 再 bootstrap；零息冲击 = D × e^(−b·t)；远期冲击 = 每个 1 年远期 +b，再用 D(t) = D(t−1) ÷ (1 + F + b) 一路往下算。',
 [7, 13, 13, 13, 13, 13, 13, 13, 13, 4, 48])
lab(ws, 'A4', '冲击 b（bp）'); inp(ws, 'C4', 10, '0.0'); lab(ws, 'D4', '= 小数'); f(ws, 'E4', '=C4/10000', '0.0000')
lab(ws, 'F4', '名义本金 N'); inp(ws, 'G4', 100000000, USD)
lab(ws, 'A5', '固定利率 K'); inp(ws, 'C5', 0.04, PCT2)
lab(ws, 'F5', '期限 n（≤10）'); inp(ws, 'G5', 10, '0')
name('b', f"{C1}!$E$4"); name('NN', f"{C1}!$G$4"); name('KK', f"{C1}!$C$5"); name('n', f"{C1}!$G$5")
hdr(ws, 6, ['年 t', '平价 R', 'D 基准', 'F 基准', 'R + b', 'D 平价冲击', 'D 零息冲击', 'F + b', 'D 远期冲击'])
steprow(ws, 7, ['', '输入', 'bootstrap', 'D(t−1)/D(t)−1', '', 'bootstrap(R+b)', 'D·EXP(−b·t)', '', 'D′(t−1)/(1+F+b)'])
for k in range(10):
    r = R1 + k
    f(ws, f'A{r}', k + 1, '0'); inp(ws, f'B{r}', PAR[k], PCT2)
    f(ws, f'C{r}', f'=1/(1+B{r})' if k == 0 else f'=(1-B{r}*SUM(C${R1}:C{r-1}))/(1+B{r})', DFM, fill=KEYF)
    f(ws, f'D{r}', f'=1/C{r}-1' if k == 0 else f'=C{r-1}/C{r}-1', PCT)
    f(ws, f'E{r}', f'=B{r}+b', PCT)
    f(ws, f'F{r}', f'=1/(1+E{r})' if k == 0 else f'=(1-E{r}*SUM(F${R1}:F{r-1}))/(1+E{r})', DFM)
    f(ws, f'G{r}', f'=C{r}*EXP(-b*A{r})', DFM)
    f(ws, f'H{r}', f'=D{r}+b', PCT)
    f(ws, f'I{r}', f'=1/(1+H{r})' if k == 0 else f'=I{r-1}/(1+H{r})', DFM)
for nm, col in (('YEAR', 'A'), ('PAR', 'B'), ('DB', 'C'), ('FB', 'D'), ('DP', 'F'), ('DZ', 'G'), ('DFW', 'I')):
    name(nm, f"{C1}!${col}${R1}:${col}${R10}")
note(ws, 'K8', '第 1 年：三种冲击里，平价和远期得到同一个 D（1 年平价利率就是第 1 年远期），零息略小（连续复利 e^(−b) 比 1/(1+F+b)×(1+F) 小）。', 4)
note(ws, 'K13', '👉 平价全部改成 4%：D 平价冲击 和 D 远期冲击 两列会完全相同。', 3)

# ======================= 2 引理1 =======================
ws = ws_new('2 引理1', '2. 引理 1：平价利率 = 远期的加权平均',
 '要证明：① D(t−1) − D(t) = F(t) × D(t)（每一小段 = 那一年远期利息的现值）；② 加起来 1 − D(n) = Σ F·D；③ 除以年金：R = Σ w·F，权重 w = D/A，权重和 = 1。',
 [7, 12, 12, 12, 14, 14, 8, 9, 12, 13, 4, 44])
hdr(ws, 6, ['年 t', 'D(t−1)', 'D(t)', 'F(t)', 'D(t−1) − D(t)', 'F(t) × D(t)', '①核对', '期内?', '权重 w', 'w × F'])
steprow(ws, 7, ['', 't=1 时为 1', 'DB', 'FB', '', '', '两列相等', 't ≤ n', '期内 D ÷ A', ''])
for k in range(10):
    r = R1 + k
    f(ws, f'A{r}', k + 1, '0')
    f(ws, f'B{r}', '=1' if k == 0 else f'=C{r-1}', DFM)
    f(ws, f'C{r}', f'=INDEX(DB,A{r})', DFM, GREEN)
    f(ws, f'D{r}', f'=INDEX(FB,A{r})', PCT, GREEN)
    f(ws, f'E{r}', f'=B{r}-C{r}', DFM)
    f(ws, f'F{r}', f'=D{r}*C{r}', DFM)
    tick(ws, f'G{r}', f'ABS(E{r}-F{r})<1E-12')
    f(ws, f'H{r}', f'=IF(A{r}<=n,1,0)', '0')
    f(ws, f'I{r}', f'=H{r}*C{r}/$C$22', '0.0000')
    f(ws, f'J{r}', f'=I{r}*D{r}', PCT)
section(ws, 19, '② 和 ③：加起来', 10)
lab(ws, 'A20', '1 − D(n)'); f(ws, 'C20', '=1-INDEX(DB,n)', DFM)
lab(ws, 'A21', 'Σ F·D（期内）'); f(ws, 'C21', f'=SUMPRODUCT(H{R1}:H{R10},F{R1}:F{R10})', DFM); tick(ws, 'D21', 'ABS(C20-C21)<1E-12'); lab(ws, 'E21', '② 两者相等')
lab(ws, 'A22', '年金 A = Σ D（期内）'); f(ws, 'C22', f'=SUMPRODUCT(H{R1}:H{R10},C{R1}:C{R10})', DFM, fill=KEYF)
lab(ws, 'A23', '权重之和 Σ w'); f(ws, 'C23', f'=SUM(I{R1}:I{R10})', '0.000000'); tick(ws, 'D23', 'ABS(C23-1)<1E-12')
lab(ws, 'A24', 'Σ w·F'); f(ws, 'C24', f'=SUM(J{R1}:J{R10})', PCT, fill=KEYF)
lab(ws, 'A25', '(1 − D(n)) ÷ A'); f(ws, 'C25', '=C20/C22', PCT)
lab(ws, 'A26', 'n 年平价报价'); f(ws, 'C26', '=INDEX(PAR,n)', PCT, GREEN); tick(ws, 'D26', 'AND(ABS(C24-C25)<1E-12,ABS(C24-C26)<1E-12)'); lab(ws, 'E26', '③ 三者相等')
name('A0', f"{C2}!$C$22"); name('R0', f"{C2}!$C$24")
note(ws, 'L8', '看 I 列：权重随年份递减（越早的年份 D 越大）。第 6 张表会用到这个形状。', 3)
note(ws, 'L12', '为什么 E = F：远期定义 1 + F(t) = D(t−1)/D(t)，所以 D(t−1) = D(t)(1 + F(t))，减去 D(t) 就剩 D(t)·F(t)。', 4)

# ======================= 3 引理2 =======================
ws = ws_new('3 引理2', '3. 引理 2：V = N × (K − R) × A，对任何曲线都成立',
 '要证明：把复制估值 V = N[K·A − (1 − D(n))] 里的 1 − D(n) 换成 R·A（平价定义），得到 V = N(K − R)A。推导没用到曲线形状，所以 4 条曲线（基准和三种冲击后）都成立：E 列和 F 列每行都相等。',
 [16, 13, 13, 13, 15, 15, 10, 4, 46])
hdr(ws, 6, ['曲线', '年金 A', 'D(n)', 'R = (1−D(n))/A', 'V = N[K·A − (1−D(n))]', 'V = N(K−R)A', '核对'])
CUR = [('基准', 'DB'), ('平价冲击', 'DP'), ('零息冲击', 'DZ'), ('远期冲击', 'DFW')]
for i, (nm, rng) in enumerate(CUR):
    r = 7 + i
    lab(ws, f'A{r}', nm, BOLD)
    f(ws, f'B{r}', f'=SUMPRODUCT((YEAR<=n)*{rng})', DFM)
    f(ws, f'C{r}', f'=INDEX({rng},n)', DFM)
    f(ws, f'D{r}', f'=(1-C{r})/B{r}', PCT, fill=KEYF)
    f(ws, f'E{r}', f'=NN*(KK*B{r}-(1-C{r}))', USD)
    f(ws, f'F{r}', f'=NN*(KK-D{r})*B{r}', USD, fill=KEYF)
    tick(ws, f'G{r}', f'ABS(E{r}-F{r})<0.001')
note(ws, 'I7', '含义：收 K 的互换 = 收平价 R 的互换（价值 0）+ 每年多收 (K − R) 的年金。基准时 K − R = 0.15%，年金 8.221419，价值 = 1 亿 × 0.15% × 8.221419 = 1,233,213。', 5)

# ======================= 4 DV01拆分 =======================
ws = ws_new('4 DV01拆分', '4. DV01 = −N·ΔR·A′ + N(K − R)(A′ − A)',
 '要证明：用引理 2 写出冲击前后价值相减，ΔR = R′ − R，展开合并得到两项。第一项 = 收平价互换在冲击后的价值；第二项 = 多收 (K − R) 那串年金的贬值。表里直接算 DV01 和两项之和，必须相等。',
 [16, 13, 13, 14, 14, 14, 14, 10, 4, 44])
hdr(ws, 6, ['冲击', 'ΔR（bp）', 'A′', '第一项 −N·ΔR·A′', '第二项 N(K−R)(A′−A)', '两项之和', 'DV01 = V′ − V', '核对'])
for i, (nm, _) in enumerate(CUR[1:]):
    r = 7 + i; src = 8 + i
    lab(ws, f'A{r}', nm, BOLD)
    f(ws, f'B{r}', f"=({C3}!D{src}-{C3}!$D$7)*10000", BPF, GREEN, KEYF)
    f(ws, f'C{r}', f"={C3}!B{src}", DFM, GREEN)
    f(ws, f'D{r}', f'=-NN*B{r}/10000*C{r}', USD)
    f(ws, f'E{r}', f"=NN*(KK-{C3}!$D$7)*(C{r}-{C3}!$B$7)", USD)
    f(ws, f'F{r}', f'=D{r}+E{r}', USD, BOLD)
    f(ws, f'G{r}', f"={C3}!F{src}-{C3}!$F$7", USD, BOLD, KEYF)
    tick(ws, f'H{r}', f'ABS(F{r}-G{r})<0.01')
section(ws, 11, '用对冲理解第一项（平价冲击）', 10)
lab(ws, 'A12', '原来收的平价 R'); f(ws, 'D12', f"={C3}!D7", PCT, GREEN)
lab(ws, 'A13', '冲击后市场平价 R′'); f(ws, 'D13', f"={C3}!D8", PCT, GREEN)
lab(ws, 'A14', '再做一笔：付 R′、收浮动（价值 0）'); lab(ws, 'D14', '浮动两边抵消', STEP)
lab(ws, 'A15', '每年净固定现金流 N × (R − R′)'); f(ws, 'D15', '=NN*(D12-D13)', USD)
lab(ws, 'A16', '用冲击后年金 A′ 折现'); f(ws, 'D16', '=D15*C7', USD, BOLD, KEYF)
lab(ws, 'A17', '等于第一项？'); tick(ws, 'D17', 'ABS(D16-D7)<0.01')
section(ws, 19, '换算成每 1bp，和 PV01 比', 10)
lab(ws, 'A20', 'PV01 = N × A × 1bp'); f(ws, 'D20', f"=NN*{C3}!B7/10000", USD, fill=KEYF)
for i, (nm, _) in enumerate(CUR[1:]):
    r = 21 + i
    lab(ws, f'A{r}', f'{nm}：每 bp DV01 ÷ PV01'); f(ws, f'D{r}', f'=-G{7+i}/(b*10000)/$D$20', '0.0000')
note(ws, 'J7', '看 E 列：第二项三者只差两百多；看 B 列：ΔR 差得多（零息 > 10bp > 远期）。所以大小顺序由 ΔR 决定。平价冲击的 ΔR 必然 = b（10 个报价都 +b，n 年那个也 +b）。', 6)

# ======================= 5 零息vs远期 =======================
ws = ws_new('5 零息vs远期', '5. 零息冲击 > 远期冲击：每一年的因子都更小',
 '要证明：远期因子 (1+F)/(1+F+b) = 1/(1+x)，x = b/(1+F) < b；因为 1+x < e^x，所以 1/(1+x) > e^(−x) > e^(−b)。每个因子都大于零息因子 e^(−b)，连乘也更大，所以远期冲击后每个 D 都更大、零息冲击后每个 D 都更小。V 随每个 D 递增，所以零息冲击的价值下降更多。',
 [7, 12, 12, 13, 12, 12, 12, 8, 13, 13, 13, 13, 8, 4, 40], 76)
hdr(ws, 6, ['年 t', 'F(t)', 'x = b/(1+F)', '远期因子 (1+F)/(1+F+b)', '1/(1+x)', 'e^(−x)', 'e^(−b)', '因子 > e^(−b)?', '连乘 g（远期）', '连乘 e^(−bt)（零息）', 'D 远期冲击 = D·g', 'D 零息冲击', 'D 远期 > D 零息?'])
steprow(ws, 7, ['', 'FB', '', '', '应等于 D 列', '', '', '', '前 t 个因子相乘', '', '应等于第 1 表 I 列', '第 1 表 G 列', ''])
for k in range(10):
    r = R1 + k
    f(ws, f'A{r}', k + 1, '0')
    f(ws, f'B{r}', f'=INDEX(FB,A{r})', PCT, GREEN)
    f(ws, f'C{r}', f'=b/(1+B{r})', F6)
    f(ws, f'D{r}', f'=(1+B{r})/(1+B{r}+b)', F6)
    f(ws, f'E{r}', f'=1/(1+C{r})', F6)
    f(ws, f'F{r}', f'=EXP(-C{r})', F6)
    f(ws, f'G{r}', '=EXP(-b)', F6)
    tick(ws, f'H{r}', f'AND(D{r}>G{r},ABS(D{r}-E{r})<1E-12,E{r}>F{r},F{r}>G{r})')
    f(ws, f'I{r}', f'=D{r}' if k == 0 else f'=I{r-1}*D{r}', F6)
    f(ws, f'J{r}', f'=EXP(-b*A{r})', F6)
    f(ws, f'K{r}', f'=INDEX(DB,A{r})*I{r}', DFM)
    f(ws, f'L{r}', f'=INDEX(DZ,A{r})', DFM, GREEN)
    tick(ws, f'M{r}', f'AND(K{r}>L{r},ABS(K{r}-INDEX(DFW,A{r}))<1E-12)')
section(ws, 19, '从“每个 D 更小”到“价值更低”', 13)
lab(ws, 'A20', 'V 远期冲击'); f(ws, 'D20', f"={C3}!F10", USD, GREEN)
lab(ws, 'A21', 'V 零息冲击'); f(ws, 'D21', f"={C3}!F9", USD, GREEN)
lab(ws, 'A22', '零息价值更低?'); tick(ws, 'D22', 'D21<D20')
lab(ws, 'A23', '|DV01 零息| − |DV01 远期|'); f(ws, 'D23', f"=ABS({C4}!G8)-ABS({C4}!G9)", USD, BOLD, KEYF)
note(ws, 'O8', 'H 列一次检查 4 个不等式：远期因子 = 1/(1+x)，1/(1+x) > e^(−x)，e^(−x) > e^(−b)，所以远期因子 > e^(−b)。全是 ✓ 就证明了每一年都成立。', 5)
note(ws, 'O14', '两个来源：① x = b/(1+F) 比 b 小（年复利 10bp ≈ 连续复利 9.6bp）；② 离散的 1/(1+x) 比连续的 e^(−x) 大。', 4)

# ======================= 6 平价vs远期 =======================
ws = ws_new('6 平价vs远期', '6. 平价 vs 远期：ΔR 远期 = b + 权重变化部分',
 '要证明：远期冲击后 R′ = Σ w′(F + b) = b + Σ w′F，所以 ΔR = b + [Σ w′F − Σ wF]。新权重 w′ ∝ w × g，g 逐年递减，所以权重往前移。远期向上 → 方括号 < 0 → ΔR < b → 平价 DV01 更大；平坦 → 0；倒挂 → > 0。',
 [7, 12, 11, 12, 12, 12, 12, 12, 4, 44], 70)
hdr(ws, 6, ['年 t', 'F(t)', '期内?', '旧权重 w', 'g（第 5 表）', 'w × g', '新权重 w′', 'w′ 直接算'])
steprow(ws, 7, ['', 'FB', '', '第 2 表 I 列', '', '', 'w·g ÷ Σ(w·g)', 'D 远期 ÷ A′'])
for k in range(10):
    r = R1 + k
    f(ws, f'A{r}', k + 1, '0')
    f(ws, f'B{r}', f'=INDEX(FB,A{r})', PCT, GREEN)
    f(ws, f'C{r}', f'=IF(A{r}<=n,1,0)', '0')
    f(ws, f'D{r}', f"={C2}!I{r}", '0.0000', GREEN)
    f(ws, f'E{r}', f"={C5}!I{r}", F6, GREEN)
    f(ws, f'F{r}', f'=D{r}*E{r}', '0.000000')
    f(ws, f'G{r}', f'=F{r}/SUM($F${R1}:$F${R10})', '0.0000', fill=KEYF)
    f(ws, f'H{r}', f"=C{r}*INDEX(DFW,A{r})/{C3}!$B$10", '0.0000')
section(ws, 19, '加权平均远期：旧权重 vs 新权重', 10)
lab(ws, 'A20', 'Σ w·F（旧权重）= R'); f(ws, 'D20', f'=SUMPRODUCT(D{R1}:D{R10},B{R1}:B{R10})', PCT)
lab(ws, 'A21', 'Σ w′·F（新权重，旧远期）'); f(ws, 'D21', f'=SUMPRODUCT(G{R1}:G{R10},B{R1}:B{R10})', PCT)
lab(ws, 'A22', '权重变化部分（bp）'); f(ws, 'D22', '=(D21-D20)*10000', BPF, BOLD, KEYF)
lab(ws, 'A23', 'ΔR 远期 = b + 权重变化部分'); f(ws, 'D23', '=b*10000+D22', BPF, BOLD)
lab(ws, 'A24', '第 4 表算出的 ΔR 远期'); f(ws, 'D24', f"={C4}!B9", BPF, GREEN); tick(ws, 'E24', 'ABS(D23-D24)<1E-8')
lab(ws, 'A25', '新权重两种算法一致?'); tick(ws, 'D25', f'SUMPRODUCT(ABS(G{R1}:G{R10}-H{R1}:H{R10}))<1E-10')
lab(ws, 'A26', '结论'); f(ws, 'D26', '=IF(D22<-0.000001,"远期整体向上：ΔR远期 < b，|平价DV01| > |远期DV01|",IF(D22>0.000001,"远期整体向下：ΔR远期 > b，|远期DV01| > |平价DV01|","远期平坦：两者相等"))')
section(ws, 28, '两期小例子（改 F₁、F₂ 试试）', 10)
lab(ws, 'A29', 'F₁'); inp(ws, 'B29', 0.03, PCT2); lab(ws, 'C29', 'F₂'); inp(ws, 'D29', 0.05, PCT2)
hdr(ws, 30, ['', 'D₁', 'D₂', 'A', 'w₁', 'w₂', '平均远期'])
lab(ws, 'A31', '冲击前'); f(ws, 'B31', '=1/(1+B29)', DFM); f(ws, 'C31', '=B31/(1+D29)', DFM); f(ws, 'D31', '=B31+C31', DFM)
f(ws, 'E31', '=B31/D31', '0.00000'); f(ws, 'F31', '=C31/D31', '0.00000'); f(ws, 'G31', '=E31*B29+F31*D29', '0.00000%')
lab(ws, 'A32', '冲击后（新权重）'); f(ws, 'B32', '=1/(1+B29+b)', DFM); f(ws, 'C32', '=B32/(1+D29+b)', DFM); f(ws, 'D32', '=B32+C32', DFM)
f(ws, 'E32', '=B32/D32', '0.00000'); f(ws, 'F32', '=C32/D32', '0.00000'); f(ws, 'G32', '=E32*B29+F32*D29', '0.00000%')
lab(ws, 'A33', '新权重 × 新远期 = R′'); f(ws, 'G33', '=E32*(B29+b)+F32*(D29+b)', '0.00000%')
lab(ws, 'A34', '权重变化部分（bp）'); f(ws, 'G34', '=(G32-G31)*10000', BPF, BOLD, KEYF)
lab(ws, 'A35', 'ΔR（bp）'); f(ws, 'G35', '=(G33-G31)*10000', BPF, BOLD, KEYF)
note(ws, 'J8', '看 D 列和 G 列：前几年 G > D，后几年 G < D，权重往前移。E 列 g 逐年递减（每多一年多乘一个 < 1 的因子），就是原因。', 5)
note(ws, 'J29', '👉 F₁ = 3%、F₂ = 5%：权重变化 −0.048bp，ΔR = 9.952bp。改成 F₁ = 5%、F₂ = 3%：+0.049bp。改成相等：0。', 4)

# ======================= 7 练习 =======================
ws = ws_new('7 练习', '7. 练习：在黄色格子填数字，自动批改',
 '先自己用计算器或在空白格子写公式算，再填进 C 列（百分数填小数，例如 3.85% 填 0.0385；bp 题直接填 bp 数）。D 列显示 ✓/✗。答案在隐藏的 F 列，基于当前输入实时计算；改了曲线，答案也会跟着变。',
 [6, 70, 16, 8, 4, 16, 50])
hdr(ws, 4, ['#', '题目', '你的答案', '批改'])
Q = [
 ('第 4 年：D(3) − D(4) = ?（6 位小数）', f"={C2}!E11", DFM),
 ('第 4 年：F(4) × D(4) = ?（应和上一题相同）', f"={C2}!F11", DFM),
 ('n = 10：权重 w(1) = D(1) ÷ A = ?', f"={C2}!I8", '0.0000'),
 ('Σ w·F = ?（小数）', f"={C2}!C24", PCT),
 ('用引理 2：V = N(K − R)A = ?', f"={C3}!F7", USD),
 ('平价冲击后，10 年平价 R′ = ?（小数）', f"={C3}!D8", PCT),
 ('零息冲击的 ΔR = ?（bp）', f"={C4}!B8", BPF),
 ('零息冲击 DV01 的第一项 −N·ΔR·A′ = ?', f"={C4}!D8", USD),
 ('零息冲击 DV01 的第二项 N(K−R)(A′−A) = ?', f"={C4}!E8", USD),
 ('第 1 年：x = b/(1+F₁) = ?（6 位小数）', f"={C5}!C8", F6),
 ('第 1 年：远期因子 − e^(−b) = ?（科学计数也可）', f"={C5}!D8-{C5}!G8", SCI),
 ('远期冲击：权重变化部分 = ?（bp，负数）', f"={C6}!D22", BPF),
 ('两期例子，F₁ = 3%、F₂ = 5%：冲击后的 w₁′ = ?', f"={C6}!E32", '0.00000'),
 ('如果 K 改成平价 R（3.85%），平价冲击 DV01 的第二项 = ?', '=0', USD),
]
for i, (q, ans, fmt) in enumerate(Q):
    r = 5 + i
    ws.cell(r, 1, i + 1).font = BLACK
    c = ws.cell(r, 2, q); c.font = BLACK; c.alignment = WRAP
    inp(ws, f'C{r}', None, fmt)
    f(ws, f'F{r}', ans, fmt, GREEN)
    f(ws, f'D{r}', f'=IF(C{r}="","",IF(ABS(C{r}-F{r})<=MAX(1E-6,ABS(F{r})*0.0005),"✓","✗"))', None, BOLD, OKF)
    ws.row_dimensions[r].height = 22
last = 4 + len(Q)
lab(ws, f'B{last+2}', '得分', BOLD); f(ws, f'C{last+2}', f'=COUNTIF(D5:D{last},"✓")&" / {len(Q)}"', None, BOLD, KEYF)
ws.column_dimensions['F'].hidden = True
section(ws, last + 4, '思考题（写在本子上，参考答案在 G 列，先别看）', 7)
TQ = [
 ('A. 为什么 DV01 的大小顺序只看 ΔR，而几乎不看 A′？', 'A′ 是 10 个 D 的和，三种冲击下只差 0.02%；ΔR 差 3.9%。第二项又只有约 −6,200。乘积由 ΔR 主导。'),
 ('B. 平价冲击的 ΔR 为什么一定正好等于 b？', '平价冲击把每个平价报价都 +b，n 年报价也 +b；bootstrap 保证新曲线上 n 年平价互换的平价就是这个新报价。'),
 ('C. “零息 > 远期”的证明用到了哪两个不等式？', '1 + x < e^x（所以 1/(1+x) > e^(−x)），以及 x = b/(1+F) < b（所以 e^(−x) > e^(−b)）。需要 F > 0。'),
 ('D. 把曲线改成平坦 4%，第 6 表的权重变化部分是多少？为什么？', '0。所有远期相等，权重怎么移平均都不变；平价冲击和远期冲击得到同一条曲线。'),
 ('E. 改成倒挂（5.0%, 4.9%, …, 4.1%），谁的 DV01 更大？', '远期 > 平价：远期向下，权重前移到远期较高的年份，平均上升，ΔR 远期 > b。零息仍最大。'),
 ('F. 交易台报 DV01 为什么用平价冲击？', '对冲工具就是平价互换；平价冲击下 k 年平价互换只在 k 年桶有风险，对冲比例直接相除。'),
]
for i, (q, a) in enumerate(TQ):
    r = last + 5 + i
    c = ws.cell(r, 2, q); c.font = BLACK; c.alignment = WRAP
    c = ws.cell(r, 7, a); c.font = Font(name=F, color='FFFFFF'); c.alignment = WRAP
    ws.row_dimensions[r].height = 34
ws.cell(last + 4, 7, '参考答案（选中格子或改字体颜色可见）').font = STEP
ws.conditional_formatting.add(f'D5:D{last}', FormulaRule(formula=['D5="✗"'], fill=PatternFill('solid', fgColor='FFC7CE')))

for s in wb.worksheets:
    if s.title in ('说明', '7 练习'): continue
    s.conditional_formatting.add('A6:O40', FormulaRule(formula=['A6="✗"'], fill=PatternFill('solid', fgColor='FFC7CE')))
for i, (sn, t) in enumerate(TOC):
    home.cell(11 + i, 1, sn).font = BLACK
    c = home.cell(11 + i, 2, t); c.hyperlink = f"#'{sn}'!A1"; c.font = LINK
for s in wb.worksheets:
    s.page_setup.orientation = 'landscape'; s.sheet_properties.pageSetUpPr.fitToPage = True; s.page_setup.fitToWidth = 1; s.page_setup.fitToHeight = 0
wb.save(OUT); print('saved', OUT)
