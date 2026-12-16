"""Build units/irs-03-risk/swap_risk.ipynb (concept + code)."""
import pathlib, nbformat as nbf
ROOT = pathlib.Path(__file__).resolve().parents[1]
nb = nbf.v4.new_notebook(); C = []
md = lambda s: C.append(nbf.v4.new_markdown_cell(s)); code = lambda s: C.append(nbf.v4.new_code_cell(s))
md("""# IRS-03 互换风险：PV01、DV01、分桶风险、对冲
主教材 Tuckman 第 4 版第 4、5、13 章；辅助 S&B 3.5。配套 Excel：`swap_risk.xlsx`。
每一节：**概念 → 代码 → 👉 你来改**。函数都在 `lib/ficc/risk.py`，可以在 VS Code 里打开改。""")
code("""import sys, pathlib
sys.path.insert(0, str(pathlib.Path.cwd().parents[1] / 'lib'))
from ficc.risk import bootstrap, Swap, dv01, bucket_risk, zero_bucket_risk, par_swap_hedge, portfolio_value, bump_par
PAR = [0.039, 0.037, 0.036, 0.0358, 0.036, 0.0365, 0.037, 0.0375, 0.038, 0.0385]
D = bootstrap(PAR)
fmt = lambda xs: [f'{x:,.0f}' for x in xs]
print([round(d, 6) for d in D])""")
md("""## 0. 复制公式就是估值函数
收固定 s→e：V = N × [K × Σ D(s+1..e) − (D(s) − D(e))]。`Swap.value(D)` 就是这一行。风险 = 换一条 D 再算一次，相减。""")
code("""s5 = Swap(1e8, 0.04, 0, 5)          # IRS-01 的 Vanilla：5y 收 4%
print('价值', f'{s5.value(D):,.0f}', ' 平价', f'{s5.par(D):.4%}', ' 年金', round(s5.annuity(D), 6))""")
md("""## 1. PV01 = N × A × 1bp（曲线不动，只动 K）""")
code("""print('PV01', f'{s5.pv01(D):,.0f}')
print('直接验证：K+1bp 的价值变化', f'{Swap(1e8, 0.0401, 0, 5).value(D) - s5.value(D):,.0f}')""")
md("""## 2. 三种平行 DV01
平价冲击（市场标准）、远期冲击、零息连续复利冲击。""")
code("""for m in ('par', 'fwd', 'zero'):
    print(m.ljust(5), f'{dv01([s5], PAR, m):,.0f}')""")
md("""### 拆解：DV01_par = −N·A′·1bp + N·(K − K*)·(A′ − A)""")
code("""Dn = bump_par(PAR); A, An, Kst = s5.annuity(D), s5.annuity(Dn), s5.par(D)
t1, t2 = -1e8 * An * 1e-4, 1e8 * (0.04 - Kst) * (An - A)
print(f'① {t1:,.0f}  ② {t2:,.0f}  合计 {t1 + t2:,.0f}  直接算 {dv01([s5], PAR):,.0f}')""")
md("""👉 **练习 1**：把 K 改成 `s5.par(D)`（平价）和 3.20%，看 ② 怎么变。为什么平价时 ② = 0？""")
code("""K_try = 0.032   # 👉 改这里
s = Swap(1e8, K_try, 0, 5)
print(f'DV01_par {dv01([s], PAR):,.0f}   PV01 {s.pv01(D):,.0f}')""")
md("""## 3. 分桶风险：一次只动一个平价利率""")
code("""print('5y 收 4%   平价桶', fmt(bucket_risk([s5], PAR)))
print('5y 收 4%   零息桶', fmt(zero_bucket_risk([s5], PAR)))
sp = Swap(1e8, PAR[4], 0, 5)
print('5y 平价互换 平价桶', fmt(bucket_risk([sp], PAR)))""")
md("""要点：平价互换只有自己的桶；非平价在更短的桶有小风险；零息桶会摊到每一年。

👉 **练习 2**：远期起息互换。改 s、e、K，看风险在哪两个桶、符号是什么。""")
code("""fs = Swap(1e8, 0.0355, 2, 5)   # 👉 收 2y3y 3.55%：改成 Swap(1e8, 0.04, 5, 10) 试 5y5y
print('平价', f'{fs.par(D):.4%}', ' 桶', fmt(bucket_risk([fs], PAR)))""")
md("""## 4. 组合：总 DV01 小，但曲线风险大""")
code("""port = [Swap(1e8, PAR[4], 0, 5, +1, 'A 收 5y 平价'), Swap(2e8, 0.035, 0, 2, -1, 'B 付 2y 3.50%'),
        Swap(1e8, 0.0355, 2, 5, +1, 'C 收 2y3y 3.55%'), Swap(5e7, 0.04, 0, 10, -1, 'D 付 10y 4.00%')]
for t in port:
    print(t.name.ljust(14), fmt(bucket_risk([t], PAR)))
br = bucket_risk(port, PAR)
print('合计'.ljust(14), fmt(br), ' 平行', f'{dv01(port, PAR):,.0f}')""")
code("""import matplotlib.pyplot as plt
plt.bar([f'{k}y' for k in range(1, 11)], br); plt.axhline(0, color='k', lw=.5)
plt.title('Portfolio bucket risk (per bp)'); plt.show()""")
md("""### 情景 P&L ≈ Σ 桶风险 × 变动（bp）
👉 **练习 3**：改 `shock`（每个期限的 bp 变动），比较线性估算和精确重估。""")
code("""shock = [0, -10, 0, 0, 0, 0, 0, 0, 0, 10]   # 👉 陡峭化：2y −10bp，10y +10bp
lin = sum(b * s for b, s in zip(br, shock))
P2 = [r + s * 1e-4 for r, s in zip(PAR, shock)]
exact = portfolio_value(port, bootstrap(P2)) - portfolio_value(port, D)
print(f'线性 {lin:,.0f}   精确 {exact:,.0f}')""")
md("""## 5. 对冲
平价互换的分桶矩阵是对角的，所以每个桶除以一个数就行。`par_swap_hedge` 解完整方程组，结果一样。""")
code("""h = par_swap_hedge(br, PAR)
print('对冲名义本金（收固定为正）', fmt(h))
hedged = port + [Swap(n, PAR[k], 0, k + 1) for k, n in enumerate(h)]
print('对冲后分桶', fmt(bucket_risk(hedged, PAR)))""")
code("""# 只用 5y 对冲总 DV01：剩下的就是曲线风险
per1e8 = sum(bucket_risk([Swap(1e8, PAR[4], 0, 5)], PAR))
n5 = -sum(br) / per1e8 * 1e8
rest = bucket_risk(port + [Swap(n5, PAR[4], 0, 5)], PAR)
print(f'5y 名义本金 {n5:,.0f}'); print('剩余', fmt(rest), ' 合计', f'{sum(rest):,.0f}')""")
md("""👉 **练习 4**：DV01 中性的 2s10s 陡峭化。10y 付 1 亿，2y 收多少？然后用 `shock` 检验平移和陡峭化的 P&L。""")
code("""r2 = bucket_risk([Swap(1e8, PAR[1], 0, 2)], PAR)[1]; r10 = bucket_risk([Swap(1e8, PAR[9], 0, 10)], PAR)[9]
n2 = r10 / r2 * 1e8
trade = [Swap(n2, PAR[1], 0, 2, +1), Swap(1e8, PAR[9], 0, 10, -1)]
for name, sh in [('平移 +10', [10] * 10), ('陡峭化', [0, -10] + [0] * 7 + [10])]:
    P2 = [r + s * 1e-4 for r, s in zip(PAR, sh)]
    print(name, f'{portfolio_value(trade, bootstrap(P2)):,.0f}', f'(2y 名义本金 {n2:,.0f})')""")
md("""## 6. 凸性
👉 **练习 5**：改 `bp`，看 上 + 下 的和怎么随 bp² 增长。""")
code("""for bp in (1, 10, 50, 100):
    up = s5.value(bump_par(PAR, bp)) - s5.value(D); dn = s5.value(bump_par(PAR, -bp)) - s5.value(D)
    print(f'{bp:>4}bp  上 {up:>12,.0f}  下 {dn:>12,.0f}  和 {up + dn:>10,.0f}')""")
md("""## 小结
1. PV01 不动曲线；DV01 动曲线，而且要写明怎么动。
2. 分桶 = 一次动一个报价；平价互换只在自己的桶。
3. 总 DV01 会把相反方向的风险抵消，先看分桶。
4. 对冲 = 每个桶除以对应平价互换的桶风险。
5. 下一单元：互换利差，然后是 DV01 中性的曲线 / 蝶式交易。""")
nb['cells'] = C
nb.metadata['kernelspec'] = {'name': 'python3', 'display_name': 'Python 3', 'language': 'python'}
out = ROOT / 'units/irs-03-risk/swap_risk.ipynb'; nbf.write(nb, out); print('saved', out)
