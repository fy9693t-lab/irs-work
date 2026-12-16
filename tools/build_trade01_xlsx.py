"""Build units/trade-01-receive-before-cuts/trade01_receive_2y.xlsx

Trade case 1: July 2024, the Fed is at 5.25-5.50% and you expect cuts.
Receive 2y SOFR swap, sized by DV01, marked daily on real (FRED) Treasury data
plus an assumed swap spread. Idea -> pricing -> sizing -> carry/roll -> daily P&L -> review.
"""
import csv, datetime as dt, pathlib
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import LineChart, Reference

ROOT = pathlib.Path(__file__).resolve().parents[1]
DATA = ROOT / 'data/fred_ust_sofr_2024H2.csv'
OUT = ROOT / 'units/trade-01-receive-before-cuts/trade01_receive_2y.xlsx'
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
PCT = '0.000%'; PCT2 = '0.00%'; USD = '#,##0;(#,##0);-'; BP = '0.0" bp";-0.0" bp";0" bp"'; DATE = 'yyyy-mm-dd'
F4 = '0.0000'; F6 = '0.000000'; YRS = '0.000" 年"'
S1, S2, S3, S4, S5 = "'1 市场数据'", "'2 交易想法'", "'3 定价与仓位'", "'4 逐日盯市'", "'5 复盘'"

def name(n, ref): wb.defined_names[n] = DefinedName(n, attr_text=ref)
TOC = []
def ws_new(sname, title, concept, widths, height=58, last=12):
    ws = wb.create_sheet(sname); TOC.append((sname, title))
    ws['A1'] = title; ws['A1'].font = TITLE
    c = ws['A2']; c.value = concept; c.font = NOTE; c.alignment = WRAP
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last)
    ws.row_dimensions[2].height = height
    for i, w in enumerate(widths, 1): ws.column_dimensions[L(i)].width = w
    b = ws.cell(1, last, '← 返回说明'); b.hyperlink = "#'说明'!A1"; b.font = LINK
    ws.sheet_view.showGridLines = False
    return ws
def hdr(ws, row, labels, col=1, h=34):
    for j, t in enumerate(labels):
        c = ws.cell(row, col + j, t); c.font = HDR; c.fill = HFILL; c.alignment = CENTER; c.border = BOX
    ws.row_dimensions[row].height = h
def inp(ws, ref, v, fmt=None, note=None):
    c = ws[ref]; c.value = v; c.font = BLUE; c.fill = YEL; c.border = BOX
    if fmt: c.number_format = fmt
    if note: c.comment = Comment(note, 'course')
def f(ws, ref, formula, fmt=None, font=BLACK, fill=None):
    c = ws[ref]; c.value = formula; c.font = font; c.border = BOX
    if fmt: c.number_format = fmt
    if fill: c.fill = fill
def lab(ws, ref, text, font=BLACK):
    ws[ref] = text; ws[ref].font = font; ws[ref].alignment = Alignment(vertical='center', wrap_text=True)
    if isinstance(text, str) and text.startswith('='): ws[ref].data_type = 's'
def section(ws, row, text, ncol=8):
    for j in range(1, ncol + 1): ws.cell(row, j).fill = SECF
    ws.cell(row, 1, text).font = BOLD
def note(ws, ref, text, rows=1, cols=1):
    ws[ref] = text; ws[ref].font = NOTE; ws[ref].alignment = WRAP
    c = ws[ref]
    if rows > 1 or cols > 1:
        ws.merge_cells(start_row=c.row, start_column=c.column, end_row=c.row + rows - 1, end_column=c.column + cols - 1)
def row3(ws, r, label, formula, fmt, explain, font=BLACK, fill=None):
    """label in A, value in B, explanation in C (merged C:H)."""
    lab(ws, f'A{r}', label); f(ws, f'B{r}', formula, fmt, font, fill)
    note(ws, f'C{r}', explain, 1, 6); ws.row_dimensions[r].height = 30

# ======================= data =======================
rows = list(csv.DictReader(open(DATA)))
NR = len(rows); R0 = 9; RN = R0 + NR - 1

# ======================= 说明 =======================
home = wb.active; home.title = '说明'; home.sheet_view.showGridLines = False
home.column_dimensions['A'].width = 16; home.column_dimensions['B'].width = 110
home['A1'] = '交易案例 1：2024 年 7 月，降息前收 2 年固定'; home['A1'].font = TITLE
info = [
 ('情景', '2024-07-02。联储目标利率 5.25–5.50%，SOFR 5.35%，已经一年没动。通胀在回落，你判断 9 月开始降息，而且降得比市场定价的多。你是宏观 PM，要用 SOFR 互换表达这个观点。'),
 ('交易', '收 2 年 SOFR 互换的固定端（收固定、付浮动），仓位按 DV01 = 5 万美元/bp 来定。然后用真实行情逐日盯市到 2024 年底。'),
 ('流程', '交易台的标准流程，一张表一步：1 市场数据 → 2 交易想法（市场定价了什么？你和市场差多少？）→ 3 定价与仓位（名义本金多少？carry、roll 是正是负？止损在哪？）→ 4 逐日盯市（每天赚亏多少，从哪来）→ 5 复盘 → 6 练习。'),
 ('用到的工具', '引理 1：R = (1 − Dn)/A，第 2 张表用它把你的利率路径变成“你心中的 2 年互换利率”。引理 2：V = N(K − R)A，第 4 张表每天就用它盯市。PV01 = N·A·1bp，第 3 张表用它定仓位。这些就是 IRS-03 推过的公式，这里是它们在交易台上的用法。'),
 ('数据', '美债收益率（DGS1、DGS2、DGS10 等）、SOFR、联储目标上限（DFEDTARU）：美联储 FRED 数据库，2024-06-03 至 2024-12-31，原始文件 data/fred_ust_sofr_2024H2.csv。'),
 ('假设（重要）', '真实 SOFR 互换利率需要终端数据，这里用“美债收益率 + 互换利差”构造，利差是“1 市场数据”第 6 行的黄色输入（2y −20bp 等，接近 2024 年水平）。有 Bloomberg 的话把 USOSFR1、USOSFR2 等真实数据贴进 J–O 列即可，其余全部自动更新。其他简化：每年付息一次；剩余期限的平价利率在 1y 与 2y 之间线性插值；年金用平坦曲线公式 A = (1 − (1+R)^−T)/R；carry 按每日 SOFR × 天数/360 单利累计。'),
 ('可以试', '① “2 交易想法”B4 把交易日改成 2024-08-28（行情已经走了一大半再进场），看复盘。② 改你的利率路径，看“边际”和决策怎么变。③ “3 定价与仓位”改回撤止盈的 bp，看能不能锁住更多利润。④ 把 2y 利差改成 −30bp，看结论是否稳健。'),
 ('颜色', '蓝字黄底 = 输入；黑字 = 公式；绿字 = 引用别的表；浅蓝底 = 关键结果；✓ = 核对通过。'),
 ('练习版', 'trade01_receive_2y_practice.xlsx：公式格变成橙色空格，自己写，写对变绿。'),
]
for i, (a, b) in enumerate(info):
    r = 3 + i; home.cell(r, 1, a).font = BOLD; c = home.cell(r, 2, b); c.font = BLACK; c.alignment = WRAP
    home.row_dimensions[r].height = 48 if len(b) > 110 else 32
home['A14'] = '目录'; home['A14'].font = BOLD

# ======================= 1 市场数据 =======================
ws = ws_new('1 市场数据', '1. 市场数据：真实美债收益率 + 假设的互换利差 = 互换曲线',
 'A–I 列是 FRED 原始数据（百分比已换成小数）。J–O 列是构造的 SOFR 互换利率 = 同期限美债 + 第 6 行利差。2024 年 SOFR 互换利率低于同期限美债（互换利差为负），期限越长越负。你如果有真实互换数据，直接覆盖 J–O 列。',
 [12, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9], last=15)
lab(ws, 'A4', '互换利差假设（bp，互换 − 美债）', BOLD); ws.merge_cells('A4:H4')
lab(ws, 'I6', '利差 bp →', BOLD)
SPR = [-10, -20, -25, -30, -35, -40]
for j, s in enumerate(SPR):
    inp(ws, f'{L(10 + j)}6', s, '0', '假设值。2024 年 SOFR 互换利差大致：1y −10、2y −20、5y −30、10y −40bp 左右。')
hdr(ws, 8, ['日期', '联储上限', 'SOFR', 'UST 1y', 'UST 2y', 'UST 3y', 'UST 5y', 'UST 7y', 'UST 10y',
            '互换 1y', '互换 2y', '互换 3y', '互换 5y', '互换 7y', '互换 10y'])
for i, d in enumerate(rows):
    r = R0 + i
    c = ws.cell(r, 1, dt.datetime.strptime(d['observation_date'], '%Y-%m-%d')); c.number_format = DATE; c.font = BLACK
    for j, k in enumerate(['DFEDTARU', 'SOFR', 'DGS1', 'DGS2', 'DGS3', 'DGS5', 'DGS7', 'DGS10']):
        c = ws.cell(r, 2 + j, round(float(d[k]) / 100, 6)); c.number_format = PCT2; c.font = BLACK
    for j in range(6):
        c = ws.cell(r, 10 + j, f'={L(4 + j)}{r}+{L(10 + j)}$6/10000'); c.number_format = PCT2; c.font = BLACK
ws.freeze_panes = 'B9'
M = S1
name('DATES', f"{M}!$A${R0}:$A${RN}"); name('FEDU', f"{M}!$B${R0}:$B${RN}"); name('SOFRR', f"{M}!$C${R0}:$C${RN}")
name('SW1', f"{M}!$J${R0}:$J${RN}"); name('SW2', f"{M}!$K${R0}:$K${RN}"); name('SW10', f"{M}!$O${R0}:$O${RN}")

# ======================= 2 交易想法 =======================
ws = ws_new('2 交易想法', '2. 交易想法：市场定价了多少降息？你和市场差多少？',
 '第一步不是“我觉得会降息”，而是“市场已经定价了多少降息”。只有你的路径和市场定价不同，才有交易。做法：① 用 1y、2y 互换利率 bootstrap 出 D1、D2，算出 1y1y 远期 = 市场认为第二年的平均利率；② 把你预期的 SOFR 路径变成“你心中的 2 年互换利率”（引理 1）；③ 两者之差 = 你的边际。',
 [34, 14, 14, 14, 14, 14, 14, 14])
lab(ws, 'A4', '交易日', BOLD); inp(ws, 'B4', dt.datetime(2024, 7, 2), DATE, '必须是数据里有的交易日。试试 2024-08-28。')
f(ws, 'C4', '=IF(ISNUMBER(MATCH(TD,DATES,0)),"✓ 有数据","✗ 不是交易日")', None, BOLD, OKF)
row3(ws, 5, '交易日在数据中的行号', '=MATCH(TD,DATES,0)', '0', '后面所有 INDEX 都用这个行号取当天的数据。')
name('TD', f"{S2}!$B$4"); name('TDIDX', f"{S2}!$B$5")
section(ws, 7, '① 今天的市场')
row3(ws, 8, '联储目标上限', '=INDEX(FEDU,TDIDX)', PCT2, '政策利率区间的上限。', GREEN)
row3(ws, 9, 'SOFR（隔夜）', '=INDEX(SOFRR,TDIDX)', PCT2, '你收固定、付的就是这个浮动利率。比上限低约 15bp。', GREEN)
row3(ws, 10, '1y 互换利率 R1', '=INDEX(SW1,TDIDX)', PCT, '市场认为未来 1 年 SOFR 的平均水平。', GREEN)
row3(ws, 11, '2y 互换利率 R2', '=INDEX(SW2,TDIDX)', PCT, '你要收的固定利率 K。', GREEN)
row3(ws, 12, '10y 互换利率', '=INDEX(SW10,TDIDX)', PCT, '定仓位时做对比用。', GREEN)
section(ws, 14, '② 市场定价了什么（bootstrap 两步）')
row3(ws, 15, 'D1 = 1/(1+R1)', '=1/(1+B10)', F6, '1 年后收 1 元，今天值多少。')
row3(ws, 16, 'D2 = (1 − R2·D1)/(1+R2)', '=(1-B11*B15)/(1+B11)', F6, 'bootstrap：2 年平价互换价值为 0。')
row3(ws, 17, '1y1y 远期 = D1/D2 − 1', '=B15/B16-1', PCT, '市场认为第 2 年 SOFR 的平均水平。')
row3(ws, 18, '第 1 年平均 vs 今天 SOFR', '=(B10-B9)*10000', BP, '负数 = 市场定价第 1 年平均比现在低这么多（≈ 已定价的降息）。', BLACK, KEYF)
row3(ws, 19, '第 2 年平均 vs 今天 SOFR', '=(B17-B9)*10000', BP, '市场定价到第 2 年总共降多少。', BLACK, KEYF)
section(ws, 21, '③ 你的观点：未来 8 个季度 SOFR 平均水平（黄色可改）')
hdr(ws, 22, ['季度', '你预期的 SOFR', '相对今天 bp'], 1, 22)
VIEW = [('2024 Q3', 0.0530), ('2024 Q4', 0.0490), ('2025 Q1', 0.0455), ('2025 Q2', 0.0430),
        ('2025 Q3', 0.0405), ('2025 Q4', 0.0385), ('2026 Q1', 0.0365), ('2026 Q2', 0.0360)]
for i, (q, v) in enumerate(VIEW):
    r = 23 + i; lab(ws, f'A{r}', q)
    inp(ws, f'B{r}', v, PCT2, '默认：9 月起降息，2024 年共 75bp，之后每季度 25bp，到 3.5% 附近停。')
    f(ws, f'C{r}', f'=(B{r}-$B$9)*10000', BP)
row3(ws, 32, '你的第 1 年平均 Y1', '=AVERAGE(B23:B26)', PCT, '前 4 个季度简单平均（忽略季度内复利，误差很小）。')
row3(ws, 33, '你的第 2 年平均 Y2', '=AVERAGE(B27:B30)', PCT, '后 4 个季度。和市场的 1y1y 比。')
row3(ws, 34, "你的 D1' = 1/(1+Y1)", '=1/(1+B32)', F6, '用你的利率贴现。')
row3(ws, 35, "你的 D2' = D1'/(1+Y2)", '=B34/(1+B33)', F6, '第 2 年再用 Y2 贴现一年。')
row3(ws, 36, "你心中的 2y 互换 R2' = (1−D2')/(D1'+D2')", '=(1-B35)/(B34+B35)', PCT, '引理 1：平价利率 = (1 − Dn)/A。这就是“如果你的路径成真，2 年互换应该是多少”。', BLACK, KEYF)
row3(ws, 37, "边际 = R2 − R2'", '=(B11-B36)*10000', BP, '正数：市场利率高于你的公允值，收固定有利可图。', BLACK, KEYF)
lab(ws, 'A38', '最小边际门槛'); inp(ws, 'B38', 10, '0" bp"', '边际太小不值得承担风险。'); ws['B38'].border = BOX
row3(ws, 39, '决策', '=IF(B37>=B38,"收 2y 固定",IF(B37<=-B38,"付 2y 固定","不做"))', None, '收固定 = 赌利率比市场定价降得更多。', BOLD, KEYF)
section(ws, 41, '④ 市场 vs 你')
hdr(ws, 42, ['', '市场', '你', '差 bp'], 1, 22)
for r, l, a, b in [(43, '第 1 年平均', '=B10', '=B32'), (44, '第 2 年平均', '=B17', '=B33'), (45, '2 年互换', '=B11', '=B36')]:
    lab(ws, f'A{r}', l); f(ws, f'B{r}', a, PCT); f(ws, f'C{r}', b, PCT); f(ws, f'D{r}', f'=(B{r}-C{r})*10000', BP)
note(ws, 'A47', '读法：市场和你在第 1 年的差别不大，差别主要在第 2 年（1y1y）。也就是说，你的观点其实是“降息会持续更久、降得更深”，而不只是“9 月会降”。这一点决定了后面用 2y 而不是 1y 来表达。', 2, 8)

# ======================= 3 定价与仓位 =======================
ws = ws_new('3 定价与仓位', '3. 定价与仓位：做多少？拿着要花多少钱？错了在哪认输？',
 '交易台不说“做 1 亿名义本金”，而说“做 5 万美元/bp”。名义本金 = 目标 DV01 ÷ 每单位名义本金的 DV01。然后算持有成本：carry（每天收固定、付 SOFR 的差）和 roll-down（期限变短后在同一条曲线上的价值变化）。倒挂曲线上收固定，这两项通常都是负的：你在为观点付钱。',
 [34, 16, 14, 14, 14, 14, 14, 14])
row3(ws, 4, '收的固定利率 K', f"={S2}!B11", PCT, '交易日的 2y 互换利率（平价成交，起始价值为 0）。', GREEN)
lab(ws, 'A5', '目标 DV01（美元/bp）'); inp(ws, 'B5', 50000, USD, '风险预算。宏观基金常见的单笔规模之一。')
name('KK', f"{S3}!$B$4"); name('DVT', f"{S3}!$B$5")
section(ws, 7, '① 定仓位')
row3(ws, 8, 'D1', f"={S2}!B15", F6, '', GREEN)
row3(ws, 9, 'D2', f"={S2}!B16", F6, '', GREEN)
row3(ws, 10, '年金 A = D1 + D2', '=B8+B9', F6, '每年 1 元、付 2 年的现值。')
row3(ws, 11, '每 100 万名义本金的 DV01', '=1000000*B10*0.0001', USD, 'PV01 = N·A·1bp。平价互换的 DV01 和 PV01 几乎相等（IRS-03 第 4 张表：比值约 1.00）。')
row3(ws, 12, '所需名义本金（精确）', '=DVT/(B10*0.0001)', USD, '目标 DV01 ÷ 每 1 美元名义本金的 DV01。')
row3(ws, 13, '名义本金 N（取整到百万）', '=ROUND(B12/1000000,0)*1000000', USD, '实际下单的名义本金。', BLACK, KEYF)
row3(ws, 14, '实际 DV01', '=B13*B10*0.0001', USD, '每 bp 赚亏多少。收固定：利率下降 1bp 赚这么多。', BLACK, KEYF)
name('NN', f"{S3}!$B$13"); name('DV0', f"{S3}!$B$14")
section(ws, 16, '② 对比：同样 5 万/bp，用 10 年互换要多少名义本金？')
row3(ws, 17, '10y 互换利率', f"={S2}!B12", PCT, '', GREEN)
row3(ws, 18, '10y 年金（平坦曲线近似）', '=(1-(1+B17)^-10)/B17', F4, 'A = (1 − (1+R)^−10)/R。')
row3(ws, 19, '10y 所需名义本金', '=DVT/(B18*0.0001)', USD, '大约是 2y 的 1/4。DV01 一样，但赌的是 10 年利率，不是降息路径。')
row3(ws, 20, '2y 名义本金 ÷ 10y 名义本金', '=B13/B19', '0.00"x"', '')
section(ws, 22, '③ 持有成本：carry 和 roll-down')
row3(ws, 23, '今天的 SOFR', f"={S2}!B9", PCT2, '', GREEN)
row3(ws, 24, 'carry（bp/年）= K − SOFR', '=(KK-B23)*10000', BP, '收 K、付 SOFR。倒挂曲线上 K < SOFR，所以是负的。', BLACK, KEYF)
row3(ws, 25, '每日 carry（美元）', '=NN*(KK-B23)/360', USD, 'N × (K − SOFR) × 1/360。')
row3(ws, 26, '3 个月 carry（91 天）', '=B25*91', USD, '假设 SOFR 不变。')
row3(ws, 27, '1y 互换利率 R1', f"={S2}!B10", PCT, '', GREEN)
row3(ws, 28, '3 个月后剩 1.75 年，同一曲线上的利率', '=B27+(KK-B27)*0.75', PCT, '在 1y 与 2y 之间线性插值：R1 + (R2 − R1) × 0.75。')
row3(ws, 29, '3 个月 roll-down（美元）', '=NN*(KK-B28)*(1-(1+B28)^-1.75)/B28', USD, '引理 2：V = N(K − R)A，R 换成 1.75 年利率，A 用 1.75 年年金。倒挂曲线：短端利率更高，收固定往下滚是亏的。', BLACK, KEYF)
row3(ws, 30, '3 个月 carry + roll', '=B26+B29', USD, '什么都不发生，3 个月后你亏这么多。', BLACK, KEYF)
row3(ws, 31, '盈亏平衡：3 个月内 2y 需要下降', '=-B30/DV0', BP, '利率至少要往你的方向走这么多 bp，才能把持有成本赚回来。', BLACK, KEYF)
section(ws, 33, '④ 风控规则（黄色可改）')
lab(ws, 'A34', '止损：亏损达到多少 bp × DV01'); inp(ws, 'B34', 25, '0" bp"', '利率反向走 25bp 就认错。')
row3(ws, 35, '止损金额', '=-B34*DV0', USD, '')
lab(ws, 'A36', '回撤止盈：从最高盈利回吐多少 bp'); inp(ws, 'B36', 30, '0" bp"', '赚钱后，如果从峰值回吐超过 30bp × DV01 就平仓。')
name('STOPBP', f"{S3}!$B$34"); name('GIVEBP', f"{S3}!$B$36")
section(ws, 38, '⑤ 情景：3 个月后 2y 利率变动 X bp，总盈亏大约多少')
hdr(ws, 39, ['2y 变动（bp）', '行情盈亏', 'carry + roll', '合计'], 1, 22)
for i, mv in enumerate([-100, -50, -25, 0, 25, 50]):
    r = 40 + i
    inp(ws, f'A{r}', mv, '0')
    f(ws, f'B{r}', f'=-A{r}*DV0', USD); f(ws, f'C{r}', '=$B$30', USD); f(ws, f'D{r}', f'=B{r}+C{r}', USD, BLACK, KEYF)
note(ws, 'A47', '行情盈亏用 DV01 × 变动近似（忽略凸性）。可以看到：利率不动，你稳定地亏 carry + roll；利率下降超过盈亏平衡点才开始赚。', 2, 8)

# ======================= 4 逐日盯市 =======================
ws = ws_new('4 逐日盯市', '4. 逐日盯市：每天赚亏多少，从哪来',
 '每一行是一个交易日。V = N(K − R_T)·A_T（引理 2），R_T 是剩余期限 T 的平价利率。总盈亏 = 盯市价值 + 累计 carry。归因：roll = “期限变短、曲线不变”带来的变化；行情 = “期限不变、曲线变了”带来的变化；两者加起来正好等于当天盯市价值的变化（S 列 ✓ 核对）。',
 [11, 7, 8, 8, 8, 8, 8, 12, 10, 8, 10, 11, 12, 9, 8, 10, 11, 11, 11, 6, 12, 11, 9, 7, 7], last=14)
hdr(ws, 6, ['日期', '已过天数', '剩余期限 T', '互换 1y', '互换 2y', 'R_T 插值', '年金 A_T', '盯市 V', 'DV01', 'SOFR',
            '当日 carry', '累计 carry', '总盈亏', '2y 相对 K (bp)', '昨日曲线 R_T', '当日 roll', '当日行情', '累计 roll',
            '累计行情', '核对', '峰值盈亏', '回撤 (bp)', '止盈触发', '止损触发'], h=44)
steps = ['', '=A−TD', '2 − B/365', 'INDEX', 'INDEX', 'D+(E−D)(C−1)', '(1−(1+F)^−C)/F', 'N(K−F)G', 'N·G·1bp', 'INDEX',
         'N(K−J昨)·Δ天/360', 'L昨+K', 'H+L', '(E−K)×1e4', 'D昨+(E昨−D昨)(C−1)', 'V(T今,曲线昨)−H昨', 'H−H昨−P', 'R昨+P',
         'S昨+Q', 'R+S+L=M', 'MAX(U昨,M)', '(U−M)/I', '回撤≥门槛', '亏≥止损']
for j, t in enumerate(steps):
    c = ws.cell(5, 1 + j, t); c.font = STEP; c.alignment = CENTER; c.data_type = 's'
ws.row_dimensions[5].height = 30
D0 = 7; DN = D0 + NR - 1
for k in range(NR):
    r = D0 + k; p = r - 1
    blank = f'$A{r}=""'
    def g(col, expr, fmt, font=BLACK, fill=None):
        f(ws, f'{col}{r}', f'=IF({blank},"",{expr})', fmt, font, fill)
    f(ws, f'A{r}', f'=IF(TDIDX+{k}>ROWS(DATES),"",INDEX(DATES,TDIDX+{k}))', DATE)
    g('B', f'A{r}-TD', '0'); g('C', f'2-B{r}/365', '0.000')
    g('D', f'INDEX(SW1,TDIDX+{k})', PCT, GREEN); g('E', f'INDEX(SW2,TDIDX+{k})', PCT, GREEN)
    g('F', f'D{r}+(E{r}-D{r})*(C{r}-1)', PCT); g('G', f'(1-(1+F{r})^(-C{r}))/F{r}', F4)
    g('H', f'NN*(KK-F{r})*G{r}', USD); g('I', f'NN*G{r}*0.0001', USD); g('J', f'INDEX(SOFRR,TDIDX+{k})', PCT2, GREEN)
    if k == 0:
        g('K', '0', USD); g('L', f'K{r}', USD)
        g('O', f'F{r}', PCT); g('P', '0', USD); g('Q', '0', USD); g('R', f'P{r}', USD); g('S', f'Q{r}', USD)
        g('U', f'MAX(0,M{r})', USD); g('W', '0', '0'); g('X', '0', '0')
    else:
        g('K', f'NN*(KK-J{p})*(B{r}-B{p})/360', USD); g('L', f'L{p}+K{r}', USD)
        g('O', f'D{p}+(E{p}-D{p})*(C{r}-1)', PCT)
        g('P', f'NN*(KK-O{r})*(1-(1+O{r})^(-C{r}))/O{r}-H{p}', USD); g('Q', f'H{r}-H{p}-P{r}', USD)
        g('R', f'R{p}+P{r}', USD); g('S', f'S{p}+Q{r}', USD)
        g('U', f'MAX(U{p},M{r})', USD)
        g('W', f'IF(OR(W{p}=1,AND(U{r}>0,V{r}>=GIVEBP)),1,0)', '0')
        g('X', f'IF(OR(X{p}=1,M{r}<=-STOPBP*DV0),1,0)', '0')
    g('M', f'H{r}+L{r}', USD, BOLD, KEYF); g('N', f'(E{r}-KK)*10000', '0.0')
    g('T', f'IF(ABS(R{r}+S{r}+L{r}-M{r})<1,"✓","✗")', None, BOLD)
    g('V', f'IF(I{r}=0,0,(U{r}-M{r})/I{r})', '0.0')
ws.freeze_panes = 'B7'
ws.conditional_formatting.add(f'W{D0}:X{DN}', FormulaRule(formula=[f'W{D0}=1'], fill=PatternFill('solid', fgColor='FFC7CE')))
ws.conditional_formatting.add(f'T{D0}:T{DN}', FormulaRule(formula=[f'T{D0}="✗"'], fill=PatternFill('solid', fgColor='FFC7CE')))
G4 = S4
def col4(c): return f"{G4}!${c}${D0}:${c}${DN}"

# ======================= 5 复盘 =======================
ws = ws_new('5 复盘', '5. 复盘：方向对了，钱赚到了多少？',
 '联储在 9、11、12 月一共降了 100bp，比你预期的 75bp 还多。但 2y 互换利率在 9 月见底后大幅反弹：市场在 9 月已经把降息定价得太满，后来经济数据强、大选后通胀担忧又回来。复盘要回答：钱是从哪来的（行情、roll、carry）、峰值赚了多少、回吐了多少、规则能不能锁住。',
 [36, 16, 16, 14, 14, 14, 14, 14])
row3(ws, 4, '最后一个数据行（序号）', f'=COUNT({col4("A")})', '0', '')
row3(ws, 5, '交易日', '=TD', DATE, '', GREEN)
row3(ws, 6, '结束日', f'=INDEX({col4("A")},B4)', DATE, '')
section(ws, 8, '① 世界发生了什么')
row3(ws, 9, '联储上限：交易日 → 结束日', f"=(INDEX(FEDU,TDIDX+B4-1)-{S2}!B8)*10000", BP, '实际降息幅度（负数）。')
row3(ws, 10, '2y 互换：结束日相对 K', f'=INDEX({col4("N")},B4)', BP, '利率降了多少。远小于联储降息幅度：市场早就提前定价了。')
row3(ws, 11, '2y 互换最低点相对 K', f'=MIN({col4("N")})', BP, '')
row3(ws, 12, '最低点日期', f'=INDEX({col4("A")},MATCH(B11,{col4("N")},0))', DATE, '')
section(ws, 14, '② 赚了多少，从哪来')
row3(ws, 15, '最终总盈亏', f'=INDEX({col4("M")},B4)', USD, '', BOLD, KEYF)
row3(ws, 16, '  其中：行情', f'=INDEX({col4("S")},B4)', USD, '曲线移动带来的。')
row3(ws, 17, '  其中：roll-down', f'=INDEX({col4("R")},B4)', USD, '期限变短带来的。')
row3(ws, 18, '  其中：carry', f'=INDEX({col4("L")},B4)', USD, '收 K 付 SOFR 的现金流。降息后 SOFR 下降，carry 由负转正。')
row3(ws, 19, '三项之和 = 最终总盈亏', '=IF(ABS(B16+B17+B18-B15)<1,"✓","✗")', None, '', BOLD, OKF)
row3(ws, 20, '期间最大盈利', f'=MAX({col4("M")})', USD, '', BOLD, KEYF)
row3(ws, 21, '最大盈利日期', f'=INDEX({col4("A")},MATCH(B20,{col4("M")},0))', DATE, '')
row3(ws, 22, '期间最大亏损', f'=MIN({col4("M")})', USD, '')
row3(ws, 23, '从峰值回吐的比例', '=IF(B20>0,1-B15/B20,0)', '0.0%', '方向对了，但大部分利润又还回去了。')
section(ws, 25, '③ 如果按规则操作')
row3(ws, 26, '回撤止盈：退出日', f'=IFERROR(INDEX({col4("A")},MATCH(1,{col4("W")},0)),"未触发")', DATE, '第一次从峰值回吐超过门槛（3 表 B36）的那天平仓。')
row3(ws, 27, '回撤止盈：退出时总盈亏', f'=IFERROR(INDEX({col4("M")},MATCH(1,{col4("W")},0)),B15)', USD, '', BOLD, KEYF)
row3(ws, 28, '比持有到底多赚', '=B27-B15', USD, '')
row3(ws, 29, '止损：触发日', f'=IFERROR(INDEX({col4("A")},MATCH(1,{col4("X")},0)),"未触发")', DATE, '')
section(ws, 31, '④ 教训（结合上面的数字读）')
LESSONS = [
 '1. 对的不是“会不会降息”，而是“比市场定价的多还是少”。交易日市场只定价了第 1 年约 40bp 的降息；你赌的是更多更久，这部分对了，所以赚钱。',
 '2. 持有成本是真实的：倒挂曲线上收固定，carry 和 roll 都是负的。如果降息晚来几个月，光成本就会吃掉不少利润（3 表的盈亏平衡）。',
 '3. 利率在降息“兑现”时见底，而不是之后：9 月 50bp 降息前后 2y 已经跌到最低。“买预期、卖事实”。',
 '4. 没有退出规则，峰值利润大部分会回吐。事先写好的回撤止盈，比事后判断更可靠。',
 '5. DV01 是贯穿始终的语言：定仓位、止损、情景分析、回撤，都以“多少 bp × DV01”来表达。',
]
for i, t in enumerate(LESSONS):
    note(ws, f'A{32 + i}', t, 1, 8); ws.row_dimensions[32 + i].height = 30
ch = LineChart(); ch.title = 'Cumulative P&L (USD)'; ch.height = 9; ch.width = 22
ch.y_axis.title = 'USD'; ch.x_axis.number_format = 'mm-dd'; ch.roundedCorners = False
DEF_N = NR - 20   # rows for the default trade date (2024-07-02 is the 21st data row)
for c in ['M', 'S', 'R', 'L']:
    ch.add_data(Reference(wb[ '4 逐日盯市'], min_col=ord(c) - 64, min_row=6, max_row=6 + DEF_N), titles_from_data=True)
ch.set_categories(Reference(wb['4 逐日盯市'], min_col=1, min_row=7, max_row=6 + DEF_N))
ch.x_axis.delete = False; ch.y_axis.delete = False; ch.legend.position = 'b'; ch.legend.overlay = False; ch.title.overlay = False
ws.add_chart(ch, 'J4')
ch2 = LineChart(); ch2.title = '2y swap rate vs SOFR'; ch2.height = 8; ch2.width = 22; ch2.roundedCorners = False
for c in ['E', 'J']:
    ch2.add_data(Reference(wb['4 逐日盯市'], min_col=ord(c) - 64, min_row=6, max_row=6 + DEF_N), titles_from_data=True)
ch2.set_categories(Reference(wb['4 逐日盯市'], min_col=1, min_row=7, max_row=6 + DEF_N))
ch2.y_axis.number_format = '0.0%'; ch2.x_axis.number_format = 'mm-dd'
ch2.x_axis.delete = False; ch2.y_axis.delete = False; ch2.legend.position = 'b'; ch2.legend.overlay = False; ch2.title.overlay = False
ws.add_chart(ch2, 'J24')

# ======================= 6 练习 =======================
ws = ws_new('6 练习', '6. 练习：填数字，自动批改',
 '在黄色 C 列填答案（用计算器或在空白处自己写公式，不要直接引用答案格）。D 列自动判断 ✓/✗（误差 0.05% 以内）。答案基于默认输入：交易日 2024-07-02、默认观点和利差。',
 [6, 70, 16, 6, 4, 16, 60], last=7)
hdr(ws, 4, ['#', '题目', '你的答案', '判定'], 1, 22)
Q = [
 ('交易日的 2y 互换利率 K（填小数，如 0.0454）', '=KK', PCT),
 ('市场隐含的 1y1y 远期利率', f"={S2}!B17", PCT),
 ('按你的观点，2y 互换的公允利率 R2\'', f"={S2}!B36", PCT),
 ('边际 R2 − R2\'（bp）', f"={S2}!B37", '0.00'),
 ('每 100 万名义本金的 DV01（美元）', f"={S3}!B11", '#,##0.00'),
 ('DV01 = 5 万/bp 需要的名义本金（取整到百万）', '=NN', USD),
 ('每日 carry（美元，负数表示亏）', f"={S3}!B25", '#,##0.00'),
 ('3 个月 roll-down（美元）', f"={S3}!B29", '#,##0'),
 ('3 个月盈亏平衡需要 2y 下降多少 bp', f"={S3}!B31", '0.00'),
 ('同样 DV01，用 10y 互换需要多少名义本金', f"={S3}!B19", '#,##0'),
 ('2024-09-18（降息 50bp 当天）的总盈亏', f'=INDEX({col4("M")},MATCH(DATE(2024,9,18),{col4("A")},0))', '#,##0'),
 ('期间最大总盈亏', f"={S5}!B20", '#,##0'),
 ('年底（最后一天）的总盈亏', f"={S5}!B15", '#,##0'),
 ('到年底的累计 carry', f"={S5}!B18", '#,##0'),
 ('按 30bp 回撤止盈，退出时的总盈亏', f"={S5}!B27", '#,##0'),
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
ws.conditional_formatting.add(f'D5:D{last}', FormulaRule(formula=['D5="✗"'], fill=PatternFill('solid', fgColor='FFC7CE')))
section(ws, last + 4, '思考题（先自己想，参考答案在 G 列白字，选中可见）', 7)
TQ = [
 ('A. 为什么用 2y 而不是 1y 互换表达观点？', '2 表④：你和市场在第 1 年差别小，在第 2 年（1y1y）差别大。1y 互换只覆盖第 1 年，抓不到你的主要边际。'),
 ('B. 为什么交易一开始 carry 是负的？什么时候转正？', '收 K ≈ 4.5%，付 SOFR 5.35%，K < SOFR。降息把 SOFR 降到 K 以下后（12 月后 SOFR 4.3–4.5%）才转正。'),
 ('C. 联储降了 100bp，比你预期的还多，为什么年底的盈利远低于峰值？', '交易赚的是“实际 vs 定价”的差。9 月市场已定价非常深的降息周期（2y 跌到约 3.4%），之后数据强、通胀担忧回来，市场把远端降息拿掉，2y 反弹 70bp 以上。'),
 ('D. 把交易日改成 2024-08-28 再看复盘：边际、carry、结果有什么不同？', '那时 2y 已跌到 3.63%（比 7 月低约 90bp），市场定价的降息已经比你的路径还多：边际约 −65bp，决策变成“付固定”。硬要收固定，carry 更负（约 −170bp/年），10 月就触发止损，年底亏约 280 万。同一个观点，入场价格不同，结论相反。'),
 ('E. 如果想避开第 1 年的负 carry，有什么替代结构？', '收 1y1y 远期起息互换：第 1 年不交换现金流，没有负 carry，直接表达“第 2 年利率更低”。代价是 roll-down 的形态不同，流动性略差。下一案例会做。'),
 ('F. 2y 互换的分桶风险主要在哪个桶？若同时持有 10y 收固定仓位，组合风险报告会怎样？', '平价冲击下几乎全在 2y 桶。加 10y 后多一个 10y 桶，总 DV01 变大，但对曲线形状（2s10s）有敞口：这就是后面曲线交易的出发点。'),
]
for i, (q, a) in enumerate(TQ):
    r = last + 5 + i
    c = ws.cell(r, 2, q); c.font = BLACK; c.alignment = WRAP
    c = ws.cell(r, 7, a); c.font = Font(name=F, color='FFFFFF'); c.alignment = WRAP
    ws.row_dimensions[r].height = 46
ws.cell(last + 4, 7, '参考答案').font = STEP

for i, (sn, t) in enumerate(TOC):
    home.cell(15 + i, 1, sn).font = BLACK
    c = home.cell(15 + i, 2, t); c.hyperlink = f"#'{sn}'!A1"; c.font = LINK
for s in wb.worksheets:
    s.page_setup.orientation = 'landscape'; s.sheet_properties.pageSetUpPr.fitToPage = True; s.page_setup.fitToWidth = 1; s.page_setup.fitToHeight = 0
wb.save(OUT); print('saved', OUT)
