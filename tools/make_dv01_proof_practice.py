"""Blank self-grading practice workbook for the DV01 proof workbook, built from the answer key.

Orange = write the formula; grey = worked example kept as a formula; green = given lookup.
Large mechanical grids are mostly given: in '网格' only the 2y-bucket column (D) is blank,
in '对冲' part A (the 10x10 matrix) is given except the 5y row.
"""
import pathlib
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.comments import Comment

ROOT = pathlib.Path(__file__).resolve().parents[1]
SRC = ROOT / 'units/irs-03-risk/dv01_proof.xlsx'
OUT = ROOT / 'units/irs-03-risk/dv01_proof_practice.xlsx'
wb = load_workbook(SRC); vals = load_workbook(SRC, data_only=True)
F = 'Arial'
TODO = PatternFill('solid', fgColor='FCE4D6'); EX = PatternFill('solid', fgColor='EDEDED')
OK = PatternFill('solid', fgColor='C6EFCE'); BAD = PatternFill('solid', fgColor='FFC7CE')
HDR = Font(name=F, bold=True, color='FFFFFF'); HFILL = PatternFill('solid', fgColor='1F4E78')

def role(sheet, c):
    """'blank', 'example' or 'given'."""
    r = c.row
    if (sheet, c.coordinate) == ('2 引理1', 'C22') or (sheet == '3 引理2' and c.column_letter == 'B'):
        return 'given'      # annuities given, so the example rows can divide by them
    if sheet in ('1 曲线', '2 引理1', '5 零息vs远期', '6 平价vs远期'):
        if r == 8: return 'example'
        if sheet == '6 平价vs远期' and r >= 29: return 'blank' if r != 31 else 'example'
        return 'blank'
    if sheet in ('3 引理2', '4 DV01拆分'):
        return 'example' if r == 7 else 'blank'
    return 'blank'

blanks = []
for ws in wb.worksheets:
    if ws.title in ('说明', '7 练习'): continue
    vws = vals[ws.title]
    for row in ws.iter_rows():
        for c in row:
            if not (isinstance(c.value, str) and c.value.startswith('=') and c.data_type == 'f'): continue
            v = vws[c.coordinate].value
            col = c.font.color.rgb if (c.font and c.font.color is not None) else None
            if col and str(col).upper().endswith('008000'): continue
            if not isinstance(v, (int, float)): continue
            rl = role(ws.title, c)
            if rl == 'given': continue
            if rl == 'example':
                c.fill = EX; c.comment = Comment('示例：保留了公式，照着它写其他格子。', 'course'); continue
            blanks.append((ws.title, c.coordinate, v, c.number_format))
            c.value = None; c.fill = TODO
            tol = f'1E-6*MAX(1,ABS({v!r}))'
            ws.conditional_formatting.add(c.coordinate, FormulaRule(
                formula=[f'AND(ISNUMBER({c.coordinate}),ABS({c.coordinate}-({v!r}))<={tol})'], fill=OK, stopIfTrue=True))
            ws.conditional_formatting.add(c.coordinate, FormulaRule(
                formula=[f'AND({c.coordinate}<>"",NOT(AND(ISNUMBER({c.coordinate}),ABS({c.coordinate}-({v!r}))<={tol})))'], fill=BAD))

cmp = wb.create_sheet('对照'); cmp.sheet_view.showGridLines = False
cmp['A1'] = '对照：你的答案 vs 正确答案'; cmp['A1'].font = Font(name=F, bold=True, size=14, color='1F4E78')
cmp['A2'] = '每个橙色格子都列在这里：C 列是你的结果，E 列 ✓/✗。答案基于默认输入；隐藏的 D 列是答案。'
cmp['A2'].font = Font(name=F, italic=True, color='595959'); cmp.merge_cells('A2:F2')
for col, w in zip('ABCDEF', [14, 10, 18, 18, 8, 40]): cmp.column_dimensions[col].width = w
first = 6; last = first + len(blanks) - 1
cmp['A4'] = '进度'; cmp['A4'].font = Font(name=F, bold=True)
cmp['C4'] = f'=COUNTIF(E{first}:E{last},"✓")&" / {len(blanks)} 正确，"&COUNTIF(E{first}:E{last},"✗")&" 个需要再看"'
for j, t in enumerate(['工作表', '格子', '你的结果', '正确答案', '状态'], 1):
    c = cmp.cell(5, j, t); c.font = HDR; c.fill = HFILL
for i, (sh, ref, v, fmt) in enumerate(blanks):
    r = first + i
    cmp.cell(r, 1, sh).font = Font(name=F)
    lk = cmp.cell(r, 2, ref); lk.hyperlink = f"#'{sh}'!{ref}"; lk.font = Font(name=F, color='0563C1', underline='single')
    y = cmp.cell(r, 3, f"=IF('{sh}'!{ref}=\"\",\"\",'{sh}'!{ref})"); y.number_format = fmt
    a = cmp.cell(r, 4, v); a.number_format = fmt
    cmp.cell(r, 5, f'=IF(C{r}="","",IF(ABS(C{r}-D{r})<=1E-6*MAX(1,ABS(D{r})),"✓","✗"))').font = Font(name=F, bold=True)
cmp.freeze_panes = 'A6'; cmp.column_dimensions['D'].hidden = True

home = wb['说明']
home['A1'] = 'DV01 证明配套表（练习版：自己写公式）'
home.insert_rows(3, 1)
home['A3'] = '练习版怎么用'; home['A3'].font = Font(name=F, bold=True, color='C00000')
home['B3'] = ('橙色 = 你写公式；灰色 = 示例（每张表第一行保留了公式）；写对变绿、写错变红。“对照”表汇总进度。'
              '“7 练习”的题目照常可做。答案版是 dv01_proof.xlsx。')
home['B3'].alignment = Alignment(wrap_text=True); home.row_dimensions[3].height = 40
wb.save(OUT); print(f'saved {OUT.name}: {len(blanks)} blanks')
