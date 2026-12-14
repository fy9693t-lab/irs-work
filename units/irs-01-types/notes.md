# 单元 IRS-01：利率互换（IRS）的类型 · 速查表

> **主线在 `irs_types.ipynb`**：每个概念都配从零实现的代码、验证和练习。这份文件只是速查表，学完后用来复习。
> **主教材：Tuckman & Serrat 第 4 版**：第 13 章 Interest Rate Swaps（p. 319 起）、第 12 章 Short-Term Rates and Their Derivatives（p. 289 起，SOFR 与 OIS）、第 2 章 Swap, Spot, and Forward Rates（p. 65 起，用互换利率建曲线，也就是本单元的 bootstrap）。
> 辅助参考：S&B（页码已和 PDF 核对）、Neftci。
> 注意：上传的 Tuckman 文件只有目录和前言，后面是无关内容。目前只核对了章节和起始页，公式还不能和原书逐条核对。

**参考阅读（可选）
1. S&B 1.5 “Derivative Fundamentals” 中的 IRS、asset swap、OIS 部分（pp. 13–15）
2. S&B 2.5 “The Spot–Swap Relationship”（pp. 43–48），这是本单元定价的核心
3. S&B 附录 2.2 “OIS Discounting”（pp. 59–62），重点是公式 (A1)
4. 选读：S&B 6.6 CMS（pp. 217–219），6.7 Range accruals（p. 220 起），8 章通胀互换（pp. 264–265）

---

## 0. 先校准一个时代差异（重要）

S&B 出版于 2011 年，书中的 IRS 浮动端是 **LIBOR**，用 OIS 做贴现（pp. 47–48）。2023 年 6 月以后 USD LIBOR 已停止，现在：

- **USD 标准 IRS 就是 SOFR OIS**：浮动端是每日 SOFR 复利（compounded in arrears），固定端和浮动端都是年付、Act/360，T+2 起息，付款延迟 2 天。
- 书里 “LIBOR 投射 + OIS 贴现” 的**双曲线**框架仍然重要：EUR 的 EURIBOR swap、各种 basis swap、cross-currency 都还在用。
- 所以：**读书学结构和定价逻辑，市场惯例以今天的 SOFR 为准。**

---

## 1. 定价的统一框架（所有类型都从这里出发）

S&B p. 43：一个收固定、付浮动的互换 = **买入固定利率债 + 发行浮动利率债（FRN）**，本金互相抵消。所以：

$$V_{\text{fixed}} = K \sum_i \alpha_i D_i \qquad V_{\text{float}} = \sum_i \alpha_i F_i D_i$$

- $D_i$：贴现因子；$\alpha_i$：计息期长度；$F_i$：远期利率；$K$：固定利率
- **年金（annuity）** $A = \sum \alpha_i D_i$，**PV01** = $A \times 1\text{bp} \times N$
- 单曲线（同一条曲线投射和贴现）、即期起息时，浮动端 = $1 - D_n$，所以 **平价互换利率** $K^* = \dfrac{1-D_n}{A}$
- 由平价利率反推贴现因子（完整推导见 [derivation-bootstrap.md](derivation-bootstrap.md)；S&B 公式 A1，p. 61）：$D_t = \dfrac{1 - R_t\sum_{i<t}\alpha_i D_i}{1+R_t\alpha_t}$

**记住一句话：每一种“新”互换，都是改了三样东西中的一样或几样：① 名义本金路径 ② 两条腿各自的指数 ③ 付款时间/起息时间。** 下面按这个思路分类。

---

## 2. 类型总表

| 类型 | 改了什么 | 谁在用 / 表达什么观点 | 定价要点 | S&B |
|---|---|---|---|---|
| **Vanilla 固定/浮动 IRS** | 基准 | 对冲发债、资产负债管理；收固定 = 做多久期 | $K^* = (1-D_n)/A$ | pp. 13, 43–46 |
| **OIS（隔夜指数互换）** | 浮动端 = 隔夜利率复利 | 表达央行政策路径观点；1 年以内到期一次付 | 同上，曲线即 OIS 曲线 | pp. 14–15, 47–48, 59–62 |
| **Forward-starting（远期起息）** | 起息时间 | 表达远期利率观点，例如 “2y3y” | $K = (D_s - D_e)/A_{s,e}$ | pp. 45–46 |
| **IMM / MAC 互换** | 日期标准化 | 和期货日期对齐，便于对冲和轧差 | 同 vanilla | pp. 34–35（IMM 日期） |
| **Zero-coupon swap** | 固定端只在到期付一次 | 对冲零息负债；通胀互换的标准形式 | $(1+K)^T D_T = 1$ | p. 165 起（零息曲线） |
| **Amortizing / Accreting / Roller-coaster** | 名义本金路径 | 对冲分期还款贷款、项目融资 | 加权年金：$K^* = \sum N_i\alpha_iF_iD_i / \sum N_i\alpha_iD_i$ | 书中未展开，本讲义补充 |
| **Basis swap（浮动/浮动）** | 两端都浮动 | 3s6s、SOFR vs Fed Funds、SOFR vs Term SOFR，交易“基差” | 价差 $s$ 使两端 PV 相等 | p. 191 |
| **Asset swap** | 和债券打包 | 把固定利率债变成浮动；衡量债券相对价值 | 资产互换利差使组合价值为零 | pp. 13–14, 162–169 |
| **CMS（常数期限互换）** | 指数 = 某期限的互换利率 | CMS receiver = 做陡；保险公司做 ALM | 需要**凸性调整**（convexity adjustment） | pp. 217–219 |
| **通胀互换（ZC / YoY）** | 指数 = 物价指数 | 对通胀 breakeven 表达观点 | ZC：$N[(1+BE)^T-1]$ vs $N[I_T/I_0-1]$ | pp. 264–265 |
| **Callable / Cancellable / Range accrual** | 加入期权 | 结构化产品；降低融资成本 | 互换 + swaption 拆解 | p. 220 起 |
| **Cross-currency swap** | 两种货币，期末换本金 | 外币融资对冲；交易 XCCY basis | 两条贴现曲线 + FX | p. 14（提及） |

---

## 3. 逐类详解

### 3.1 Vanilla IRS 和 OIS
- **方向用语**：payer（付固定）= 空久期，利率上升赚钱；receiver（收固定）= 多久期。
- S&B p. 14 的 OIS 例子：银行吸收固定利率存款，再做一笔“收固定、付隔夜”的 OIS，结果等于以隔夜利率融资。这就是**用互换改变利率风险的性质**，而不改变资金本身。
- 宏观 PM 视角：**短期 OIS 曲线 = 市场对央行路径的定价**。如果你认为美联储降息会比市场定价的多，就收 1y SOFR OIS 或收 1y1y。

### 3.2 Forward-starting swap
- S&B pp. 45–46 用表 2.7/2.8 演示了 “1 年后起息的 4 年期互换”。
- 公式：$K_{s,e} = \dfrac{D_s - D_e}{\sum_{i=s+1}^{e}\alpha_i D_i}$。
- 为什么重要：PM 很少交易“现在”的利率，而是交易**远期**，比如 5y5y 被视作长期中性利率和期限溢价的指标。

### 3.3 Zero-coupon swap
- 固定端到期一次付 $N[(1+K)^T - 1]$；浮动端复利到期一次付。
- $K$ 就是 $T$ 年的**零息利率**（年复利）。
- 对手方信用风险更集中在到期日（所有现金流积压到最后）。

### 3.4 Amortizing / Accreting
- 名义本金按计划递减（amortizing）、递增（accreting）或先增后减（roller-coaster）。
- 平价利率是各期远期的**加权平均，权重是 $N_i\alpha_iD_i$**。所以如果曲线前端高（倒挂），摊还互换的平价利率会**高于**同期限 bullet 互换，因为权重偏向前几年。习题 4 会算到这一点。

### 3.5 Basis swap
- 两端都是浮动：例如付 3M、收 6M，其中一端加价差（S&B p. 191，3s6s 基差交易）。
- 今天 USD 常见：SOFR vs Fed Funds、SOFR vs Term SOFR；跨币种有 XCCY basis（EUR/USD、USD/JPY）。
- 价差 = 两条投射曲线之间远期差异的年金加权平均。

### 3.6 Asset swap
- 投资者以**面值**买入债券（不论市价），同时付出债券票息、收 LIBOR/SOFR + 利差（S&B Fig. 1.3, p. 14）。
- S&B p. 168 例子：溢价国债（市价 117.06）资产互换后的利差是 **−55.14bp**，是负的，因为政府信用比银行好。
- 利差“变宽”在这里指**更负**，代表债券相对互换变贵。这个用语很容易搞反。

### 3.7 CMS
- 一端每期重置为某固定期限的互换利率（如 10 年 CMS），另一端是短期浮动 + 价差（S&B p. 217）。
- **CMS receiver = 做陡观点**，CMS payer = 做平观点。
- 定价难点：CMS 利率的期望值 ≠ 远期互换利率，需要**凸性调整**（S&B p. 218：互换期权的支付是凹的，CMS 支付是线性的）。调整为正，且随波动率和期限增大。本单元只要求理解方向，P4 期权部分会真正计算。

### 3.8 通胀互换
- **ZC 通胀互换**（S&B p. 264）：到期时固定端付 $N[(1+BE)^T - 1]$，通胀端付 $N[I_T/I_0 - 1]$。BE 就是市场的 breakeven 通胀。
- **YoY**（S&B p. 265）：每年交换一次当年通胀率，有复利效应，所以不是“纯”的 breakeven 度量。
- ⚠️ **书中一处需要注意**：p. 264 例子说通胀“平均每年 2.68%”。按复利算应为 $(121/114.842)^{1/2}-1 = $ **2.65%**；2.68% 是单利平均（5.36% ÷ 2）。现金流数字（2,681,075 / 2,234,420 / 净额 446,655）都是对的，我们的测试已经逐一核对过。

### 3.9 Callable / Cancellable / Range accrual
- **可取消互换 = 普通互换 + 一份方向相反的 swaption**。例如“付固定、有权在第 2 年取消”= 付固定互换 + 一份 receiver swaption（让你在第 2 年可以把它对冲掉）。
- **Range accrual**（S&B p. 220）：只有指数落在区间内的天数才计息，系数 $n/N$。本质是一串数字期权（digital options）。

### 3.10 Cross-currency swap
- 两种货币的两条腿，**期初和期末都交换本金**，所以有 FX 风险。
- XCCY basis 反映美元融资溢价，是危机时期的重要宏观信号（2008、2020 年 3 月都大幅走负）。

---

## 4. 宏观 PM 的一页总结

| 你的观点 | 首选工具 |
|---|---|
| 央行降息比定价多 | 收短期 SOFR OIS / 收 1y1y |
| 长期期限溢价上升 | 付 5y5y 或付 10y、30y |
| 曲线变陡 | 收 2y 付 10y（DV01 中性），或 CMS receiver |
| 通胀高于市场定价 | 收 ZC 通胀互换（收通胀、付 breakeven） |
| 美元融资紧张 | 交易 XCCY basis |
| 某国债相对互换便宜 | 资产互换 / 交易 swap spread |

---

## 5. 自检清单（做完习题再回来打勾）
- [ ] 不看笔记写出平价互换利率公式，并解释为什么浮动端 = $1 - D_n$
- [ ] 能用公式 (A1) 手算 3 年的 bootstrap
- [ ] 能说出 PV01（年金 × 1bp）和 DV01（曲线平移 1bp 的价值变化）的区别
- [ ] 能解释为什么摊还互换在倒挂曲线下利率更高
- [ ] 能把可取消互换拆成互换 + swaption
- [ ] 能指出 S&B 通胀例子里 2.68% 的问题
