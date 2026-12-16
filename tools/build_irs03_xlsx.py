"""Build units/irs-03-risk/swap_risk.xlsx: PV01, DV01 (3 bump types), bucket risk, hedging."""
import pathlib, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import ColorScaleRule

ROOT = pathlib.Path(__file__).resolve().parents[1]
OUT = ROOT / 'units/irs-03-risk/swap_risk.xlsx'
sys.path.insert(0, str(ROOT / 'lib'))
from ficc.risk import bootstrap, Swap, dv01, bucket_risk, zero_bucket_risk, par_swap_hedge, portfolio_value, bump_par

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
PCT = '0.0000%'; PCT2 = '0.00%'; DFM = '0.000000'; USD = '#,##0;(#,##0);-'; SCI = '0.0E+00'
CUR = "'曲线'"; GRID = "'网格'"

def name(n, ref): wb.defined_names[n] = DefinedName(n, attr_text=ref)
TOC = []
def ws_new(sname, title, concept, widths, height=58, freeze=None):
    ws = wb.create_sheet(sname); TOC.append((sname, title))
    ws['A1'] = title; ws['A1'].font = TITLE
    c = ws['A2']; c.value = '概念：' + concept; c.font = NOTE; c.alignment = WRAP
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=min(14, max(8, len(widths))))
    ws.row_dimensions[2].height = height
    for i, w in enumerate(widths, 1): ws.column_dimensions[L(i)].width = w
    b = ws.cell(1, min(14, max(8, len(widths))), '← 返回目录'); b.hyperlink = "#'说明'!A1"; b.font = LINK
    ws.sheet_view.showGridLines = False
    if freeze: ws.freeze_panes = freeze
    return ws
def hdr(ws, row, labels, col=1):
    for j, t in enumerate(labels):
        c = ws.cell(row, col + j, t); c.font = HDR; c.fill = HFILL; c.alignment = CENTER; c.border = BOX
    ws.row_dimensions[row].height = 32
def steprow(ws, row, texts, col=1):
    for j, t in enumerate(texts):
        c = ws.cell(row, col + j, t); c.font = STEP; c.alignment = CENTER
        if isinstance(t, str) and t.startswith('='): c.data_type = 's'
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
def txt(ws, ref, text):
    ws[ref] = text; ws[ref].font = STEP; ws[ref].data_type = 's'
def section(ws, row, text, ncol=8):
    for j in range(1, ncol + 1): ws.cell(row, j).fill = SECF
    ws.cell(row, 1, text).font = BOLD
def note(ws, ref, text, rows=1, cols=1):
    ws[ref] = text; ws[ref].font = NOTE; ws[ref].alignment = WRAP
    c = ws[ref]
    if rows > 1 or cols > 1:
        ws.merge_cells(start_row=c.row, start_column=c.column, end_row=c.row + rows - 1, end_column=c.column + cols - 1)
def heat(ws, rng):
    ws.conditional_formatting.add(rng, ColorScaleRule(start_type='min', start_color='F8696B', mid_type='num', mid_value=0, mid_color='FFFFFF', end_type='max', end_color='63BE7B'))

def val_formula(side, N, K, s, e, col, r1, r10):
    """Excel value of a swap using the D column col (rows r1..r10 of the grid)."""
    rng = f"{GRID}!{col}${r1}:{col}${r10}"
    return (f"={side}*{N}*({K}*SUMPRODUCT((YEAR>{s})*(YEAR<={e}),{rng})"
            f"-(IF({s}=0,1,INDEX({rng},{s}))-INDEX({rng},{e})))")

PAR = [0.039, 0.037, 0.036, 0.0358, 0.036, 0.0365, 0.037, 0.0375, 0.038, 0.0385]
NY = 10
SC = [L(2 + j) for j in range(12)]          # grid scenario columns B..M: base, bucket1..10, all
SCN = ['基准'] + [f'{k}y 桶 +1bp' for k in range(1, 11)] + ['全部 +1bp']

# ======================= 说明 =======================
home = wb.active; home.title = '说明'; home.sheet_view.showGridLines = False
home.column_dimensions['A'].width = 16; home.column_dimensions['B'].width = 100
home['A1'] = 'IRS-03：互换风险（PV01、DV01、分桶风险、对冲）'; home['A1'].font = TITLE
rows = [
 ('目标', '宏观 PM 每天看的风险报告：这个组合利率整体上升 1bp 赚亏多少？风险落在曲线哪一段？用哪些互换、多少名义本金能对冲掉？'),
 ('教材', 'Tuckman & Serrat 第 4 版：第 4 章 DV01（p. 103）、第 5 章 key-rate 与分桶风险（p. 135）、第 13 章互换（p. 319）。辅助：S&B 3.5 互换风险（pp. 73–78）。'),
 ('前置：复制', '所有估值都来自 IRS-02 的复制结论：收固定互换价值 = N × [K × Σ D(i) − (D(s) − D(e))]。风险就是“曲线动 1bp，这个式子变多少”。没看过可以先看 units/irs-02-replication/replication.xlsx 的第 3–5 张表。'),
 ('符号约定', '风险 = V(曲线 +1bp) − V(基准)。收固定在利率上升时亏钱，所以风险为负；付固定为正。PV01 按习惯报正数。'),
 ('三种“1bp”', '① 平价利率 +1bp 再重新 bootstrap（市场标准，对冲工具就是这些报价）；② 零息利率（连续复利）+1bp；③ 1 年远期 +1bp。三种算出来的 DV01 不同。'),
 ('颜色', '蓝字黄底 = 输入（可改）；黑字 = 公式；绿字 = 引用别的表；浅蓝底 = 关键结果；红绿色阶 = 风险热力图（红亏、绿赚）。'),
 ('Python', 'lib/ficc/risk.py 有同样的函数（bootstrap、Swap、dv01、bucket_risk、par_swap_hedge），“核对”表的参照值就是它算的。'),
]
for i, (a, b) in enumerate(rows):
    r = 3 + i
    home.cell(r, 1, a).font = BOLD; c = home.cell(r, 2, b); c.font = BLACK; c.alignment = WRAP
    home.row_dimensions[r].height = 34
home['A11'] = '目录'; home['A11'].font = BOLD

# ======================= 曲线 =======================
ws = ws_new('曲线', '1. 曲线：平价利率 → 贴现因子（和 IRS-01 相同）',
 '10 个平价利率是市场报价，也是对冲工具。bootstrap：D(t) = [1 − R(t) × Σ_{i<t} D(i)] ÷ [1 + R(t)]（每年付息，α = 1）。B3 是冲击大小，默认 1bp。',
 [8, 14, 14, 14, 14, 4, 60])
lab(ws, 'A3', '冲击（bp）'); inp(ws, 'B3', 1, '0.0', '所有表的 “+1bp” 都用这个数。改成 10 可以看非线性（凸性）。')
name('BUMP', f"{CUR}!$B$3")
hdr(ws, 5, ['年 t', '平价利率 R', '贴现因子 D', '零息利率 z', '1 年远期 F'])
for k in range(NY):
    r = 6 + k
    f(ws, f'A{r}', k + 1, '0')
    inp(ws, f'B{r}', PAR[k], PCT2)
    f(ws, f'C{r}', '=1/(1+B6)' if k == 0 else f'=(1-B{r}*SUM($C$6:C{r-1}))/(1+B{r})', DFM, fill=KEYF)
    f(ws, f'D{r}', f'=C{r}^(-1/A{r})-1', PCT)
    f(ws, f'E{r}', '=1/C6-1' if k == 0 else f'=C{r-1}/C{r}-1', PCT)
name('YEAR', f"{CUR}!$A$6:$A$15"); name('PAR', f"{CUR}!$B$6:$B$15"); name('DF', f"{CUR}!$C$6:$C$15"); name('FWD', f"{CUR}!$E$6:$E$15")
note(ws, 'G6', '这是 IRS-01 的同一条曲线：前端倒挂（市场定价降息），5 年以后向上。', 3)

# ======================= 网格 =======================
ws = ws_new('网格', '2. 情景网格：12 条曲线（基准、每个期限单独 +1bp、全部 +1bp）',
 '分桶风险的做法：一次只动一个平价利率，其他不动，重新 bootstrap，再给交易重新估值。这张表把 12 种情景的曲线都算好：上半部分是“平价利率冲击”的 D（市场标准），下半部分是“零息利率冲击”的 D（对照用）。后面所有表都从这里取 D。',
 [8] + [12] * 12 + [4, 44], 58, freeze='B6')
lab(ws, 'A4', '桶编号'); 
for j, col in enumerate(SC):
    ws[f'{col}4'] = 0 if j == 0 else (99 if j == 11 else j); ws[f'{col}4'].font = STEP; ws[f'{col}4'].alignment = CENTER
txt(ws, 'O4', '0 = 不动；1–10 = 只动这一年；99 = 全部动')
section(ws, 5, 'A. 冲击后的平价利率', 13)
hdr(ws, 6, ['年'] + SCN)
for k in range(NY):
    r = 7 + k; f(ws, f'A{r}', f'={CUR}!A{6+k}', '0', GREEN)
    for col in SC:
        f(ws, f'{col}{r}', f'=INDEX(PAR,$A{r})+IF(OR({col}$4=99,{col}$4=$A{r}),BUMP/10000,0)', PCT)
section(ws, 18, 'B. 平价冲击后重新 bootstrap 的 D（市场标准）', 13)
hdr(ws, 19, ['年'] + SCN)
PD1, PD10 = 20, 29
for k in range(NY):
    r = PD1 + k; f(ws, f'A{r}', f'=A{7+k}', '0')
    for col in SC:
        f(ws, f'{col}{r}', f'=1/(1+{col}7)' if k == 0 else f'=(1-{col}{7+k}*SUM({col}${PD1}:{col}{r-1}))/(1+{col}{7+k})', DFM,
          fill=KEYF if col == 'B' else None)
section(ws, 31, 'C. 零息利率（连续复利）冲击后的 D：D × EXP(−bp × t)，不重新 bootstrap', 13)
hdr(ws, 32, ['年'] + SCN)
ZD1, ZD10 = 33, 42
for k in range(NY):
    r = ZD1 + k; f(ws, f'A{r}', f'=A{7+k}', '0')
    for col in SC:
        f(ws, f'{col}{r}', f'=INDEX(DF,$A{r})*IF(OR({col}$4=99,{col}$4=$A{r}),EXP(-BUMP/10000*$A{r}),1)', DFM)
note(ws, 'O7', '读法：C 列（1y 桶）只有第 1 行的平价利率多了 1bp；它的 D 从第 1 年起全部变化，因为后面的 bootstrap 都用到 D(1)。但对“到期 ≥ 2 年的平价互换”来说，这些变化正好互相抵消，这就是为什么平价互换只有自己那个桶有风险（见“对冲”表）。', 10)
note(ws, 'O33', '零息冲击只改那一年的 D，其他年完全不动。简单，但它不对应任何一个能交易的报价。', 4)

# ======================= PV01与DV01 =======================
ws = ws_new('PV01与DV01', '3. PV01 与平行 DV01：同一笔互换，四个数字',
 'PV01 = 固定利率 K 变 1bp，价值变多少 = N × A × 1bp（A = Σ D，年金）。DV01 = 整条曲线变 1bp，价值变多少。DV01 取决于“怎么动曲线”：平价冲击、零息冲击、远期冲击各不相同。对平价互换，平价冲击的 DV01 ≈ −PV01；偏离平价越多，差别越大。',
 [12, 14, 14, 14, 14, 14, 14, 4, 50], 58)
lab(ws, 'A4', '名义本金 N'); inp(ws, 'B4', 100000000, USD)
lab(ws, 'A5', '固定利率 K'); inp(ws, 'B5', 0.04, PCT2)
lab(ws, 'A6', '期限 n（1–10）'); inp(ws, 'B6', 5, '0')
lab(ws, 'A7', '方向（1 收固定，−1 付固定）'); inp(ws, 'B7', 1, '0')
ws.column_dimensions['A'].width = 26
section(ws, 9, 'A. 四条曲线的 D', 9)
hdr(ws, 10, ['年', '在期内?', 'D 基准', 'D 平价冲击', 'D 零息冲击', '远期 F 基准', 'D 远期冲击'])
steprow(ws, 11, ['', '1=是', 'DF', '网格 M 列', '网格零息 M 列', 'FWD', '前一个 D ÷ (1+F+bp)'])
for k in range(NY):
    r = 12 + k
    f(ws, f'A{r}', k + 1, '0')
    f(ws, f'B{r}', f'=IF(A{r}<=$B$6,1,0)', '0')
    f(ws, f'C{r}', f'=INDEX(DF,A{r})', DFM, GREEN)
    f(ws, f'D{r}', f'={GRID}!M{PD1+k}', DFM, GREEN)
    f(ws, f'E{r}', f'={GRID}!M{ZD1+k}', DFM, GREEN)
    f(ws, f'F{r}', f'=INDEX(FWD,A{r})', PCT, GREEN)
    f(ws, f'G{r}', f'=1/(1+F{r}+BUMP/10000)' if k == 0 else f'=G{r-1}/(1+F{r}+BUMP/10000)', DFM)
section(ws, 23, 'B. 估值与风险', 9)
hdr(ws, 24, ['', '', '基准', '平价冲击', '零息冲击', '', '远期冲击'])
lab(ws, 'A25', '年金 A = Σ D（期内）')
lab(ws, 'A26', 'D(n)')
lab(ws, 'A27', '价值 = 方向 × N × [K·A − (1 − D(n))]')
lab(ws, 'A28', 'DV01 = 冲击后价值 − 基准价值', BOLD)
for col in 'CDEG':
    f(ws, f'{col}25', f'=SUMPRODUCT($B$12:$B$21,{col}12:{col}21)', DFM)
    f(ws, f'{col}26', f'=INDEX({col}12:{col}21,$B$6)', DFM)
    f(ws, f'{col}27', f'=$B$7*$B$4*($B$5*{col}25-(1-{col}26))', USD)
    if col != 'C': f(ws, f'{col}28', f'={col}27-$C$27', USD, BOLD, KEYF)
lab(ws, 'A30', 'PV01 = N × A × 1bp（正数）', BOLD); f(ws, 'C30', '=B4*C25*BUMP/10000', USD, BOLD, KEYF)
lab(ws, 'A31', '平价利率 K* = (1 − D(n)) ÷ A'); f(ws, 'C31', '=(1-C26)/C25', PCT)
lab(ws, 'A32', '平价冲击 DV01 ÷ PV01'); f(ws, 'C32', '=-D28/C30', '0.0000')
section(ws, 34, 'C. 为什么平价冲击 DV01 ≠ −PV01：拆成两项', 9)
lab(ws, 'A35', '① −N × A′ × 1bp（冲击后年金算的 PV01）'); f(ws, 'C35', '=-$B$7*B4*D25*BUMP/10000', USD)
lab(ws, 'A36', '② N × (K − K*) × (A′ − A)（偏离平价部分）'); f(ws, 'C36', '=$B$7*B4*(B5-C31)*(D25-C25)', USD)
lab(ws, 'A37', '① + ②'); f(ws, 'C37', '=C35+C36', USD, BOLD)
lab(ws, 'A38', '核对：等于平价冲击 DV01'); f(ws, 'C38', '=C37-D28', SCI, fill=OKF)
note(ws, 'I12', '远期冲击：每一个 1 年远期都 +1bp，然后用 D(t) = D(t−1) ÷ (1 + F(t)) 一路重建。零息冲击：D × EXP(−bp × t)。平价冲击：取“网格”表 M 列（10 个平价利率都 +1bp 后重新 bootstrap）。', 6)
note(ws, 'I25', '三个 DV01 都在 −45,000 到 −47,000 之间但不相等：平价冲击 ≈ 远期冲击（都约 −45,500），零息连续复利冲击更大（约 −47,200），因为连续复利 1bp 对长端 D 的影响更大。报风险时一定要说清楚用的是哪一种。', 6)
note(ws, 'I35', '推导（收固定）：V = N[K·A − (1 − D(n))]，平价时 1 − D(n) = K*·A。冲击后 K*′ = K* + 1bp，所以 V′ − V = N[(K − K*)(A′ − A) − 1bp × A′]。第 ① 项是“平价互换”的 DV01，第 ② 项来自偏离平价：收 4% 而平价只有 3.6%，利率上升时 A 变小，多收的那部分票息也贬值。K = K* 时第 ② 项为 0。', 8)

# ======================= 单笔分桶 =======================
ws = ws_new('单笔分桶', '4. 单笔互换的分桶风险：风险落在哪个期限？',
 '平行 DV01 只告诉你“整体”。分桶风险（par-point / key-rate 风险）把 DV01 拆到每个期限：一次只把一个平价利率 +1bp，重新估值。10 个桶相加 ≈ 平行 DV01（只差二阶项）。改输入试试：5y 平价互换只有 5y 桶；远期起息 2y3y 在 2y 和 5y 两个桶，方向相反。',
 [20] + [12] * 12 + [4, 44], 58)
lab(ws, 'A4', '名义本金 N'); inp(ws, 'B4', 100000000, USD)
lab(ws, 'A5', '固定利率 K'); inp(ws, 'B5', 0.04, PCT2)
lab(ws, 'A6', '起点 s（0 = 即期）'); inp(ws, 'B6', 0, '0')
lab(ws, 'A7', '终点 e（≤ 10）'); inp(ws, 'B7', 5, '0')
lab(ws, 'A8', '方向（1 收 / −1 付）'); inp(ws, 'B8', 1, '0')
lab(ws, 'D4', '这笔交易的平价利率'); f(ws, 'F4', f"=(IF(B6=0,1,INDEX(DF,B6))-INDEX(DF,B7))/SUMPRODUCT((YEAR>B6)*(YEAR<=B7),DF)", PCT, fill=KEYF)
txt(ws, 'G4', '把这个数填进 B5，就是平价互换')
section(ws, 10, 'A. 平价冲击（市场标准）', 13)
hdr(ws, 11, ['情景'] + SCN)
lab(ws, 'A12', '价值')
for col in SC: f(ws, f'{col}12', val_formula('$B$8', '$B$4', '$B$5', '$B$6', '$B$7', col, PD1, PD10)[0:], USD)
lab(ws, 'A13', '风险 = 情景 − 基准', BOLD)
for col in SC[1:]: f(ws, f'{col}13', f'={col}12-$B$12', USD, BOLD)
heat(ws, 'C13:L13')
lab(ws, 'A14', '10 个桶合计'); f(ws, 'B14', '=SUM(C13:L13)', USD, BOLD, KEYF)
lab(ws, 'A15', '平行 DV01（全部 +1bp）'); f(ws, 'B15', '=M13', USD, BOLD, KEYF)
lab(ws, 'A16', '差（二阶项）'); f(ws, 'B16', '=B14-B15', USD)
section(ws, 18, 'B. 零息冲击（对照）', 13)
hdr(ws, 19, ['情景'] + SCN)
lab(ws, 'A20', '价值')
for col in SC: f(ws, f'{col}20', val_formula('$B$8', '$B$4', '$B$5', '$B$6', '$B$7', col, ZD1, ZD10), USD)
lab(ws, 'A21', '风险 = 情景 − 基准', BOLD)
for col in SC[1:]: f(ws, f'{col}21', f'={col}20-$B$20', USD, BOLD)
heat(ws, 'C21:L21')
lab(ws, 'A22', '10 个桶合计'); f(ws, 'B22', '=SUM(C21:L21)', USD, BOLD, KEYF)
note(ws, 'O11', '默认是 5y、收 4%（IRS-01 的 Vanilla）。平价冲击下风险几乎全在 5y 桶（−45,158），1–4y 只有几十到一百多：那是“偏离平价”带来的。把 B5 改成 F4 的平价利率，1–4y 桶会变成 0。', 7)
note(ws, 'O19', '零息冲击下同一笔交易的风险摊到 1–5 年每一年（固定端每年的票息都对零息利率敏感）。两种都对，但只有平价冲击的桶能用“对应期限的平价互换”一一对冲，所以交易台用平价桶。', 6)
note(ws, 'A24', '👉 实验：① s = 2、e = 5、K = 3.55%：2y 桶为正、5y 桶为负，远期起息互换 = 收 5y + 付 2y。② s = 0、e = 10、方向 −1：付固定 10y，风险在 10y 桶为正。③ 把“曲线”B3 改成 10bp：合计和平行的差变大，这就是凸性。', 3, 13)

# ======================= 组合 =======================
ws = ws_new('组合', '5. 组合的分桶风险：总 DV01 很小，不代表没有风险',
 '风险报告的核心：逐笔算分桶风险，再按桶相加。下面 4 笔交易的平行 DV01 合计只有约 +8,000，但 2y、5y、10y 三个桶分别有 +5.7 万、−9.0 万、+4.1 万：这是一个“收 5y、付两翼”的蝶式（butterfly）头寸，赌的是曲线形状，而不是利率水平。',
 [22, 14, 12, 12, 12, 12, 12, 13, 12, 12, 12, 12, 12, 44], 58)
hdr(ws, 4, ['交易', '名义本金 N', '固定 K', '起点 s', '终点 e', '方向', '当前平价', '基准价值'])
TR = [('A 收 5y 平价', 1e8, None, 0, 5, 1), ('B 付 2y 3.50%', 2e8, 0.035, 0, 2, -1),
      ('C 收 2y3y 3.55%', 1e8, 0.0355, 2, 5, 1), ('D 付 10y 4.00%', 5e7, 0.04, 0, 10, -1)]
for i, (nm, N, K, s, e, sd) in enumerate(TR):
    r = 5 + i
    inp(ws, f'A{r}', nm); inp(ws, f'B{r}', N, USD)
    if K is None:
        f(ws, f'C{r}', '=INDEX(PAR,5)', PCT2, GREEN)
    else:
        inp(ws, f'C{r}', K, PCT2)
    inp(ws, f'D{r}', s, '0'); inp(ws, f'E{r}', e, '0'); inp(ws, f'F{r}', sd, '0')
    f(ws, f'G{r}', f'=(IF(D{r}=0,1,INDEX(DF,D{r}))-INDEX(DF,E{r}))/SUMPRODUCT((YEAR>D{r})*(YEAR<=E{r}),DF)', PCT)
    f(ws, f'H{r}', val_formula(f'$F{r}', f'$B{r}', f'$C{r}', f'$D{r}', f'$E{r}', 'B', PD1, PD10), USD)
lab(ws, 'A9', '合计', BOLD); f(ws, 'H9', '=SUM(H5:H8)', USD, BOLD)
section(ws, 11, 'A. 各情景下的价值（平价冲击）', 14)
hdr(ws, 12, ['交易'] + SCN, col=1)
for i in range(4):
    r = 13 + i; src = 5 + i
    f(ws, f'A{r}', f'=A{src}', None)
    for col in SC:
        f(ws, f'{col}{r}', val_formula(f'$F{src}', f'$B{src}', f'$C{src}', f'$D{src}', f'$E{src}', col, PD1, PD10), USD)
section(ws, 18, 'B. 分桶风险（每笔 = 情景价值 − 基准价值）', 14)
hdr(ws, 19, ['交易'] + [f'{k}y' for k in range(1, 11)] + ['桶合计', '平行 DV01'])
for i in range(4):
    r = 20 + i; vr = 13 + i
    f(ws, f'A{r}', f'=A{5+i}')
    for k in range(1, 11):
        col = L(1 + k); f(ws, f'{col}{r}', f'={SC[k]}{vr}-$B{vr}', USD)
    f(ws, f'L{r}', f'=SUM(B{r}:K{r})', USD, BOLD)
    f(ws, f'M{r}', f'=M{vr}-B{vr}', USD, BOLD)
lab(ws, 'A24', '组合合计', BOLD)
for k in range(1, 13):
    col = L(1 + k); f(ws, f'{col}24', f'=SUM({col}20:{col}23)', USD, BOLD, KEYF)
heat(ws, 'B20:K24')
ch = BarChart(); ch.type = 'col'; ch.title = '组合分桶风险（每 bp）'; ch.y_axis.title = '风险'; ch.x_axis.title = '期限桶'
ch.add_data(Reference(ws, min_col=2, max_col=11, min_row=24), from_rows=True, titles_from_data=False)
ch.set_categories(Reference(ws, min_col=2, max_col=11, min_row=19)); ch.legend = None
ch.roundedCorners = False; ch.x_axis.delete = False; ch.y_axis.delete = False
ch.title.overlay = False; ch.x_axis.title.overlay = False; ch.y_axis.title.overlay = False
ch.height = 7.5; ch.width = 18
ws.add_chart(ch, 'B27')
note(ws, 'N27', '读图：2y 正（付 2y 太多：利率上升赚钱），5y 负（收 5y：利率上升亏钱），10y 正（付 10y）。如果 2y 和 10y 上升、5y 不动（曲线“两翼上翘”），组合赚钱；只看平行 DV01 +8,000 根本看不出来。C 笔远期起息互换自己就同时在 2y（+1.9 万）和 5y（−4.5 万）。', 10)

# ======================= 对冲 =======================
ws = ws_new('对冲', '6. 用平价互换对冲分桶风险',
 '关键性质：k 年平价互换在平价冲击下，风险只在 k 年桶（其他桶正好为 0，见 A 部分的对角矩阵）。所以对冲每个桶只要一笔对应期限的平价互换：对冲名义本金 = −桶风险 ÷ 每 1 亿平价互换的桶风险 × 1 亿。B 部分全部对冲；C 部分只用 5y 对冲总 DV01，剩下的就是曲线风险；D 部分只用 2y/5y/10y 三笔。',
 [34] + [13] * 10 + [12, 4, 44], 58)
lab(ws, 'A4', '对冲工具'); ws['B4'] = '收固定平价互换，名义本金 1 亿'; ws['B4'].font = STEP
section(ws, 5, 'A. 每 1 亿收固定平价互换的分桶风险（行 = 工具，列 = 桶）', 12)
hdr(ws, 6, ['工具'] + [f'{k}y 桶' for k in range(1, 11)])
for k in range(1, 11):
    r = 6 + k
    lab(ws, f'A{r}', f'{k}y 平价互换')
    for j in range(1, 11):
        col = L(1 + j); sc = SC[j]
        vb = val_formula(1, 100000000, f'INDEX(PAR,{k})', 0, k, 'B', PD1, PD10)[1:]
        vj = val_formula(1, 100000000, f'INDEX(PAR,{k})', 0, k, sc, PD1, PD10)[1:]
        f(ws, f'{col}{r}', f'=({vj})-({vb})', USD)
heat(ws, 'B7:K16')
section(ws, 18, 'B. 全部对冲：每个桶用对应期限的平价互换', 12)
hdr(ws, 19, ['', ] + [f'{k}y' for k in range(1, 11)] + ['合计'])
lab(ws, 'A20', '组合桶风险'); lab(ws, 'A21', '对冲名义本金（收固定，负 = 付）'); lab(ws, 'A22', '对冲后剩余风险')
for k in range(1, 11):
    col = L(1 + k); diag = f'{col}{6+k}'
    f(ws, f'{col}20', f"='组合'!{col}24", USD, GREEN)
    f(ws, f'{col}21', f'=-{col}20/{diag}*100000000', USD, BOLD, KEYF)
    terms = '+'.join(f'${L(1+kk)}$21/100000000*{col}{6+kk}' for kk in range(1, 11))
    f(ws, f'{col}22', f'={col}20+{terms}', USD, fill=OKF)
f(ws, 'L20', '=SUM(B20:K20)', USD, BOLD); f(ws, 'L22', '=SUM(B22:K22)', USD, BOLD, OKF)
section(ws, 24, 'C. 只用一笔 5y 互换对冲“总 DV01”：剩下的就是曲线风险', 12)
hdr(ws, 25, ['', ] + [f'{k}y' for k in range(1, 11)] + ['合计'])
lab(ws, 'A26', '5y 平价互换平行 DV01（每 1 亿）'); f(ws, 'B26', '=SUM(B11:K11)', USD)
lab(ws, 'A27', '5y 对冲名义本金'); f(ws, 'B27', "=-'组合'!L24/B26*100000000", USD, BOLD, KEYF)
lab(ws, 'A28', '对冲后剩余风险')
for k in range(1, 11):
    col = L(1 + k); f(ws, f'{col}28', f'={col}20+$B$27/100000000*{col}11', USD)
f(ws, 'L28', '=SUM(B28:K28)', USD, BOLD, OKF)
heat(ws, 'B28:K28')
section(ws, 30, 'D. 只用 2y、5y、10y 三笔（实务常用的“基准期限”）', 12)
hdr(ws, 31, ['', ] + [f'{k}y' for k in range(1, 11)] + ['合计'])
lab(ws, 'A32', '对冲名义本金')
for k in (2, 5, 10):
    col = L(1 + k); f(ws, f'{col}32', f'={col}21', USD, BOLD, KEYF)
lab(ws, 'A33', '对冲后剩余风险')
for k in range(1, 11):
    col = L(1 + k)
    f(ws, f'{col}33', f'={col}20+SUMPRODUCT(($A$7:$A$16="2y 平价互换")*$C$32/100000000+($A$7:$A$16="5y 平价互换")*$F$32/100000000+($A$7:$A$16="10y 平价互换")*$K$32/100000000,{col}$7:{col}$16)', USD)
f(ws, 'L33', '=SUM(B33:K33)', USD, BOLD, OKF)
heat(ws, 'B33:K33')
note(ws, 'N7', 'A 部分是对角矩阵：k 年平价互换只对 k 年平价利率敏感。原因：它的价值 = N × [R(k) × A − (1 − D(k))]，而 bootstrap 保证“用 R(k) 做平价互换价值为 0”对任何前面的 D 都成立，所以动 1..k−1 年的报价不影响它；k 年以后的报价它根本用不到。', 8)
note(ws, 'N20', 'B：对冲后每个桶都是 0。名义本金：2y 收约 3.0 亿、5y 付约 2.0 亿、10y 收约 5,000 万，其他期限只有几十万（偏离平价的小风险）。', 4)
note(ws, 'N26', 'C：总 DV01 归零（合计 ≈ 0），但 2y +5.7 万、5y 约 −9.8 万、10y +4.1 万还在。宏观上这叫“DV01 中性的蝶式”：利率整体平移不赚不亏，曲线形状变了才有盈亏。下一单元（曲线 / 蝶式交易）就从这里开始。', 6)
note(ws, 'N33', 'D：只用 3 个期限，剩余只有 1y、3y、4y、6–9y 的几十元，几乎完全对冲。', 3)

# ======================= 核对 =======================
D0 = bootstrap(PAR)
s5 = Swap(1e8, 0.04, 0, 5, 1)
port = [Swap(1e8, PAR[4], 0, 5, 1), Swap(2e8, 0.035, 0, 2, -1), Swap(1e8, 0.0355, 2, 5, 1), Swap(5e7, 0.04, 0, 10, -1)]
br = bucket_risk(port, PAR); hedge = par_swap_hedge(br, PAR)
b5 = bucket_risk([s5], PAR); z5 = zero_bucket_risk([s5], PAR)
checks = [
 ('D(10)', '=INDEX(DF,10)', D0[9], DFM),
 ('5y 4% 价值', "='PV01与DV01'!C27", s5.value(D0), USD),
 ('PV01', "='PV01与DV01'!C30", s5.pv01(D0), USD),
 ('DV01 平价冲击', "='PV01与DV01'!D28", dv01([s5], PAR, 'par'), USD),
 ('DV01 零息冲击', "='PV01与DV01'!E28", dv01([s5], PAR, 'zero'), USD),
 ('DV01 远期冲击', "='PV01与DV01'!G28", dv01([s5], PAR, 'fwd'), USD),
 ('5y 4% 的 5y 桶（平价）', "='单笔分桶'!G13", b5[4], USD),
 ('5y 4% 的 1y 桶（零息）', "='单笔分桶'!C21", z5[0], USD),
 ('组合 2y 桶', "='组合'!C24", br[1], USD),
 ('组合 5y 桶', "='组合'!F24", br[4], USD),
 ('组合 10y 桶', "='组合'!K24", br[9], USD),
 ('组合桶合计', "='组合'!L24", sum(br), USD),
 ('对冲：2y 名义本金', "='对冲'!C21", hedge[1] * 1, USD),
 ('对冲：5y 名义本金', "='对冲'!F21", hedge[4], USD),
 ('对冲：10y 名义本金', "='对冲'!K21", hedge[9], USD),
]
ws = ws_new('核对', '核对：Excel vs Python（lib/ficc/risk.py，默认输入）', 'C 列是 Python 参照值。改了输入后显示“不同”是正常的。', [30, 18, 18, 12, 10], 30)
hdr(ws, 4, ['项目', 'Excel', 'Python', '差', '通过?'])
for k, (nm, fx, pv, fm) in enumerate(checks):
    r = 5 + k
    lab(ws, f'A{r}', nm); f(ws, f'B{r}', fx, fm, GREEN)
    c = ws.cell(r, 3, pv); c.font = BLUE; c.number_format = fm; c.border = BOX
    f(ws, f'D{r}', f'=B{r}-C{r}', SCI)
    f(ws, f'E{r}', f'=IF(ABS(D{r})<=1E-6*MAX(1,ABS(C{r})),"通过","不同")', None, fill=OKF)
last = 4 + len(checks)
lab(ws, 'A3', '总结果', BOLD)
f(ws, 'B3', f'=IF(COUNTIF(E5:E{last},"通过")={len(checks)},"✅ 全部通过（{len(checks)} 项）","有不同")', None, BOLD, OKF)

for i, (sn, t) in enumerate(TOC):
    home.cell(12 + i, 1, sn).font = BLACK
    c = home.cell(12 + i, 2, t); c.hyperlink = f"#'{sn}'!A1"; c.font = LINK
r = 13 + len(TOC); home.cell(r, 1, '核对状态').font = BOLD
f(home, f'B{r}', "='核对'!B3", None, GREEN, OKF)
for s in wb.worksheets:
    s.page_setup.orientation = 'landscape'; s.sheet_properties.pageSetUpPr.fitToPage = True
    s.page_setup.fitToWidth = 1; s.page_setup.fitToHeight = 0
OUT.parent.mkdir(parents=True, exist_ok=True)
wb.save(OUT); print('saved', OUT)
