# Rates syllabus

Each project lists what to read **before** the problem set. Schofield & Bowler (S&B), Neftci and Global Macro Trading (GMT) sections are taken from the PDFs in the project folder. Tuckman & Serrat (T&S, 3rd ed.) is cited by chapter topic, because it isn't uploaded: match it to the table of contents in your copy.

Page numbers for S&B are the book's printed pages (the PDF page is 12 to 15 higher, depending on the chapter). They were checked against the uploaded PDF.

**Accuracy notes on the books**
- S&B was published in 2011, so its swap examples use LIBOR and EUR/Bund contracts. USD swaps now reference SOFR, so S&B's explanation of swap spreads through bank credit risk (p. 118) is mostly historical. We'll build the SOFR version in P3 and compare.
- S&B treats "normalised" vol as yield × lognormal vol (p. 197). That's an approximation. The exact normal model is Bachelier, which T&S covers and which we use in P4.
- S&B lists three ways to find the CTD (p. 100): lowest converted forward price (the most common), highest implied repo versus actual repo, and lowest net basis.
- Tuckman & Serrat isn't uploaded yet, so its references can't be checked. Upload it and I'll add page numbers and check its formulas too.

Depth markers: **core** means you must be able to derive it without notes; **working** means you can use it and explain it; **context** means read for intuition.

---

## P0: Diagnostic (week 1)
Take `exams/00-diagnostic.md` closed-book, 90 minutes. The result decides where P1 starts and which "core" items get extra problems.

---

## P1: US Treasury curve analyzer (about 4 weeks)

**Question it answers:** given today's Treasury prices, what is the curve, how much risk does each bond carry, and which bonds look rich or cheap?

| Topic | Depth | Reading |
|---|---|---|
| Prices, discount factors, law of one price, replication | core | T&S: prices, discount factors and arbitrage |
| Spot, forward and par rates; bootstrapping | core | T&S: spot, forward and par rates; S&B 2.3 to 2.4 (pp. 24–42) |
| Yield to maturity, returns, carry and roll-down | core | T&S: returns, spreads and yields; S&B 1.2 (ch. 1), 5.2 (pp. 150–161) |
| Day counts, clean vs dirty price, accrued interest | core | S&B 1.2 (ch. 1) |
| DV01, modified/Macaulay duration, convexity | core | T&S: DV01, duration and convexity; S&B 3.3 (pp. 64–72) |
| Key-rate DV01s, bucketed risk | working | T&S: key-rate and multi-factor risk |
| Curve fitting (Nelson-Siegel, splines), rich/cheap vs a fitted curve | working | S&B 5.1 to 5.3 (pp. 149–169; PCA on pp. 156–158) |
| Arbitrage theorem (why discount factors exist) | context | Neftci ch. 2 |

**Build**
- `ficc.bonds`: cash flows, price from yield, yield from price, accrued interest, DV01, convexity
- `ficc.curve`: bootstrap from par yields, Nelson-Siegel fit
- Notebook: pull Treasury yields (FRED / US Treasury par yield curve), fit the curve, plot spot/forward/par, rank bonds by residual vs fit

**Exam:** P1 exam (pricing, risk, bootstrapping, "why is this bond cheap?").

---

## P2: Futures and repo basis monitor (about 3 weeks)

**Question it answers:** what does it cost to hold a bond, and is the futures contract cheap or rich vs the deliverable bonds?

| Topic | Depth | Reading |
|---|---|---|
| Repo mechanics, GC vs specials, haircuts | core | T&S: repo; S&B 1.3 (ch. 1) |
| Forward bond prices, carry, roll-down | core | S&B 2.4 (pp. 40–42), 4.1 (pp. 98–116) |
| Bond futures: conversion factors, CTD, delivery options | core | T&S: note and bond futures; S&B 4.1 (CTD methods pp. 100–103) |
| Gross basis, net basis, implied repo rate | core | T&S: note and bond futures; S&B 4.1 (worked example pp. 103–110) |
| Short-end trading (bills, SOFR futures, FRAs) | working | S&B 6.2 (pp. 186–191); T&S: short-term rates and derivatives |
| Fed policy and the front end | context | GMT ch. 11 |

**Build**
- `ficc.repo`, `ficc.futures`: forward price, carry, conversion factor, CTD selection, implied repo, net basis
- Notebook: basis monitor for a Treasury contract with a deliverable basket

**Exam:** P2 exam.

---

## P3: Swaps and relative value (about 5 weeks)

**Question it answers:** how do you price a swap, and how do you build curve, fly and spread trades that isolate one view?

| Topic | Depth | Reading |
|---|---|---|
| Swap mechanics, par swap rate from discount factors | core | T&S: swaps; S&B 1.5 (ch. 1), 2.5 to 2.6 (pp. 43–48; OIS discounting appendix pp. 59–62) |
| SOFR curve construction (futures + swaps) | working | T&S: swaps, short-term rates |
| Swap risk: DV01, PV01, bucketed risk | core | S&B 3.5 (pp. 73–78) |
| Swap spreads and asset swaps | core | S&B 4.2 swap spreads (pp. 117–122), 5.3 to 5.5 (pp. 162–179) |
| Curve slope and curvature trades, DV01 weighting | core | S&B 6.1, 6.3 (pp. 192–201), 6.4 (pp. 202–213) |
| PCA of curve moves, regression hedges | working | T&S: regression and PCA hedging |
| Spot/forward/swap relative value triangle | working | S&B 2.2 (p. 23), 4.2 to 4.3 (pp. 117–122) |
| Backtests and analogs | working | GMT ch. 3 |

**Build**
- `ficc.swaps`: multi-curve swap pricer, par rate, PV01
- `ficc.rv`: DV01-neutral and PCA-weighted curve/fly construction, P&L attribution
- Notebook: PCA on the Treasury/SOFR curve; backtest a 2s10s steepener and a 2s5s10s fly

**Exam:** P3 exam.

---

## P4: Rate options and a trade pitch (about 4 weeks)

**Question it answers:** how are rate options priced and quoted, and how do you turn a macro view into a sized, risk-managed trade?

| Topic | Depth | Reading |
|---|---|---|
| Caps, floors, swaptions; payoff and parity | core | S&B 1.5 (ch. 1), 2.7 (pp. 49–63); T&S: fixed income options |
| Black and Bachelier (normal) models, normal vol in bp | core | T&S: fixed income options; S&B 4.4 (pp. 123–148), swaption quoting p. 197 |
| Greeks for rate options, vega and gamma trading | working | S&B 3.6 (pp. 79–97), 4.4, 6.5 (pp. 214–216) |
| Brownian motion, Itô's lemma, risk-neutral pricing | working | Neftci ch. 8, 10, 12, 14 to 15 |
| Term structure models (Vasicek, HJM) | context | Neftci ch. 18 to 20; T&S: short-rate models |
| Position sizing, risk/reward, VaR, stress tests | core | GMT ch. 2 |
| Fixed income in macro, central banks, data | working | GMT ch. 9, 11, 12 |

**Build**
- `ficc.options`: Black and Bachelier pricers, implied vol, Greeks
- Notebook: swaption vol cube basics; option-expressed version of a P3 trade
- **Deliverable:** a one-page trade pitch (thesis, instrument choice, entry, sizing, stop, scenarios, risks)

**Exam:** rates capstone exam, covering all of P1 to P4.
