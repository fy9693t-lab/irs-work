"""Build the blank practice workbook from the full answer-key workbook.

Formula cells become empty orange cells. Each one gets conditional formatting
(green = matches the answer, red = filled but wrong), and the '对照' sheet lists
every blank with your value, the answer and a ✓/✗. The first row of each
repeated table is kept as a worked example.
"""
import pathlib
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.comments import Comment

ROOT = pathlib.Path(__file__).resolve().parents[1]
SRC = ROOT / 'units/irs-01-types/irs_types.xlsx'
OUT = ROOT / 'units/irs-01-types/irs_types_practice.xlsx'

wb = load_workbook(SRC)
vals = load_workbook(SRC, data_only=True)
F = 'Arial'
TODO = PatternFill('solid', fgColor='FCE4D6')
EX = PatternFill('solid', fgColor='EDEDED')
OK = PatternFill('solid', fgColor='C6EFCE'); BAD = PatternFill('solid', fgColor='FFC7CE')
HDR = Font(name=F, bold=True, color='FFFFFF'); HFILL = PatternFill('solid', fgColor='1F4E78')

# first data row of each repeated table = worked example (kept as formula)
EXAMPLE_ROWS = {'曲线': [7], 'Vanilla': [10, 34], '摊还': [6], 'Basis': [8], '远期': [6]}
SKIP_SHEETS = {'说明', '核对'}

blanks = []
for ws in wb.worksheets:
    if ws.title in SKIP_SHEETS:
        continue
    vws = vals[ws.title]
    for row in ws.iter_rows():
        for c in row:
            if not (isinstance(c.value, str) and c.value.startswith('=') and c.data_type == 'f'):
                continue
            v = vws[c.coordinate].value
            col = c.font.color.rgb if (c.font and c.font.color is not None) else None
            if col and str(col).upper().endswith('008000'):
                continue          # green = lookups from the curve sheet, given to you
            if ws.title == 'Vanilla' and c.column_letter in 'BC' and (10 <= c.row <= 19 or 34 <= c.row <= 43):
                continue          # in-period flag and copies: given
            if not isinstance(v, (int, float)):
                continue          # keep text graders such as the roller-coaster check
            if c.row in EXAMPLE_ROWS.get(ws.title, []):
                c.fill = EX
                c.comment = Comment('示例：这一行保留了公式，照着它写下面几行。', 'course')
                continue
            blanks.append((ws.title, c.coordinate, v, c.number_format))
            c.value = None
            c.fill = TODO
            tol = f'1E-6*MAX(1,ABS({v!r}))'
            ws.conditional_formatting.add(c.coordinate, FormulaRule(
                formula=[f'AND(ISNUMBER({c.coordinate}),ABS({c.coordinate}-({v!r}))<={tol})'], fill=OK, stopIfTrue=True))
            ws.conditional_formatting.add(c.coordinate, FormulaRule(
                formula=[f'AND({c.coordinate}<>"",NOT(AND(ISNUMBER({c.coordinate}),ABS({c.coordinate}-({v!r}))<={tol})))'], fill=BAD))

# input-independent self-checks: these stay correct even if you change inputs (years, alpha, N, K)
v = wb['Vanilla']
SELF = [
    ('G23', '=IF(E23="","",IF(ABS(E23-H20)<0.01,"✓ 自检","✗ 应等于 H 列（固定端现值）合计，不是现金流合计"))'),
    ('G24', '=IF(E24="","",IF(ABS(E24-I20)<0.01,"✓ 自检","✗ 应等于 I 列（浮动端现值）合计，不是现金流合计"))'),
    ('G25', '=IF(E25="","",IF(ABS(E25-(E23-E24))<0.01,"✓ 自检","✗ 应为 固定端现值 − 浮动端现值"))'),
    ('G27', '=IF(E27="","",IF(ABS(E27*$D$4*E26-E24)<0.01,"✓ 自检","✗ K*·N·A 应等于浮动端现值"))'),
    ('G28', '=IF(E28="","",IF(ABS(E28)<0.01,"✓ 自检","✗ 应为 0：检查上面浮动端现值是否用了现值列"))'),
]
v['G22'] = '自检（改了输入也有效）'; v['G22'].font = Font(name=F, bold=True, color='C00000')
for ref, fx in SELF:
    v[ref] = fx; v[ref].font = Font(name=F, bold=True, color='C00000')

# replace the Python cross-check sheet with a compare sheet
del wb['核对']
cmp = wb.create_sheet('对照')
cmp.sheet_view.showGridLines = False
cmp['A1'] = '对照：你的答案 vs 正确答案'; cmp['A1'].font = Font(name=F, bold=True, size=14, color='1F4E78')
cmp['A2'] = ('每个橙色格子都在这里列出。你写了公式后，C 列显示你的结果，E 列显示 ✓ 或 ✗。'
             '正确答案基于默认输入，改了黄色输入格后答案会对不上，这是正常的。')
cmp['A2'].font = Font(name=F, italic=True, color='595959'); cmp['A2'].alignment = Alignment(wrap_text=True)
cmp.merge_cells('A2:F2'); cmp.row_dimensions[2].height = 36
for col, w in zip('ABCDEF', [12, 10, 18, 18, 8, 50]):
    cmp.column_dimensions[col].width = w
first = 6
last = first + len(blanks) - 1
cmp['A4'] = '进度'; cmp['A4'].font = Font(name=F, bold=True)
cmp['C4'] = f'=COUNTIF(E{first}:E{last},"✓")&" / {len(blanks)} 正确，"&COUNTIF(E{first}:E{last},"✗")&" 个需要再看"'
cmp['C4'].font = Font(name=F, bold=True)
for j, t in enumerate(['工作表', '格子', '你的结果', '正确答案', '状态', '提示：去那张表看第 2 行的概念和灰色公式说明'], 1):
    c = cmp.cell(5, j, t); c.font = HDR; c.fill = HFILL
for i, (sh, ref, v, fmt) in enumerate(blanks):
    r = first + i
    cmp.cell(r, 1, sh).font = Font(name=F)
    link = cmp.cell(r, 2, ref); link.hyperlink = f"#'{sh}'!{ref}"; link.font = Font(name=F, color='0563C1', underline='single')
    y = cmp.cell(r, 3, f"=IF('{sh}'!{ref}=\"\",\"\",'{sh}'!{ref})"); y.number_format = fmt; y.font = Font(name=F)
    a = cmp.cell(r, 4, v); a.number_format = fmt; a.font = Font(name=F, color='808080')
    cmp.cell(r, 5, f'=IF(C{r}="","",IF(ABS(C{r}-D{r})<=1E-6*MAX(1,ABS(D{r})),"✓","✗"))').font = Font(name=F, bold=True)
cmp.freeze_panes = 'A6'
cmp.column_dimensions['D'].hidden = True   # answers hidden: unhide column D to peek

# front page
home = wb['说明']
home['A1'] = 'IRS-01：利率互换的类型（练习版：自己写公式）'
for row in home.iter_rows():
    for c in row:
        if isinstance(c.value, str) and '核对' in c.value and c.data_type == 'f':
            c.value = f"='对照'!C4"
        elif c.hyperlink and "'核对'" in (c.hyperlink.location or c.hyperlink.target or ''):
            c.value = '11. 对照：你的答案 vs 正确答案'; c.hyperlink = "#'对照'!A1"
home.insert_rows(3, 3)
home['A3'] = '练习版怎么用'; home['A3'].font = Font(name=F, bold=True, color='C00000')
home['B3'] = ('橙色格子 = 你来写公式；灰色格子 = 示例（每张表第一行保留了公式，照着写）。写对变绿，写错变红。'
              '“对照”表汇总进度；隐藏的 D 列是答案，想偷看就取消隐藏。完整答案版是 irs_types.xlsx。')
home['B3'].font = Font(name=F); home['B3'].alignment = Alignment(wrap_text=True); home.row_dimensions[3].height = 48
home['A4'] = '建议顺序'; home['A4'].font = Font(name=F, bold=True)
home['B4'] = '先写“曲线”表（其他表都依赖它的 DF 和 FWD），再按目录顺序往下。卡住时看 derivation-bootstrap.md 和第 2 行的概念。'
home['B4'].font = Font(name=F); home['B4'].alignment = Alignment(wrap_text=True); home.row_dimensions[4].height = 32

wb.save(OUT)
print(f'saved {OUT.name}: {len(blanks)} blanks')
