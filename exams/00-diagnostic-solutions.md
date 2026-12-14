# Diagnostic exam: solutions

Accuracy check: every numeric answer was recomputed in Python, and the definitions were checked against Schofield & Bowler and Neftci (page references below).

Don't read this until you have finished the exam.

## A. Pricing and yields
**A1.** P = 5/1.04 + 5/1.04² + 105/1.04³ = **102.775**. It is at a premium because the coupon (5%) is above the yield (4%), so the bond pays more than the market requires and its price rises above par.

**A2.**
(a) d(1) = 1/1.04 = **0.961538**. d(2) = (1 − 0.045·d(1)) / 1.045 = **0.915532**. d(3) = (1 − 0.048·(d(1)+d(2))) / 1.048 = **0.868226**.
(b) z(2) = d(2)^(−1/2) − 1 = **4.511%**.
(c) 1y1y = d(1)/d(2) − 1 = **5.025%**.
(d) The 2y spot rate is roughly the average of the 1y rate (4.00%) and the 1y1y forward. If the curve slopes up, the forward has to sit above the spot so that the average reaches 4.51%.

**A3.** You pay the full (dirty) price, 99.50 + 1.20 = **100.70**. Clean prices are quoted because the dirty price jumps at every coupon date, while the clean price moves only with yields, so clean prices are comparable over time.

## B. Risk
**B1.** Macaulay = **2.861 years**; modified = 2.861/1.04 = **2.751**; DV01 = 2.751 × 102.775 / 10,000 = **0.02828** per 100.

**B2.** (a) −2.751 × 0.005 × 102.775 = **−1.414**. (b) −1.414 + ½ × 10.41 × 0.005² × 102.775 = **−1.4005**. The exact change is −1.4006, so (b) is almost exact. With positive convexity the price falls less than duration predicts when yields rise and rises more when they fall, so a long position gains from volatility either way.

**B3.** Face of B = 10mm × 0.085 / 0.045 = **$18.89mm** sold. Remaining risks: curve risk (A and B sit at different maturities, so a non-parallel move hurts), spread/basis risk (for example, one bond goes special in repo or the issues trade apart), and convexity mismatch for large moves.

## C. Repo, carry, futures
**C1.**
(a) Cash borrowed = 10mm × 1.007 = 10.07mm. Repo interest = 10.07mm × 5.25% × 30/360 = **$44,056**.
(b) Coupon accrual = 10mm × 6% × 30/360 = **$50,000**.
(c) Carry = 50,000 − 44,056 = **+$5,944**, which is positive.
(d) **Below.** With positive carry, the forward price must be below spot so that holding the bond and buying it forward cost the same. Forward full = 100.70 × (1 + 5.25% × 30/360) = 101.1406. Minus accrued at the forward date (1.20 + 0.50 = 1.70) gives a forward clean of **99.44**.

**C2.**
(a) Gross basis = 102.25 − 118.50 × 0.86 = **0.34** = **10.9/32nds**.
(b) Net basis = gross basis minus carry to delivery, which is the value of the delivery options plus any mispricing. Implied repo = the financing rate earned by buying the bond, selling the futures and delivering it; the CTD has the highest implied repo.
(c) S&B (p. 100) gives three equivalent methods: the **lowest converted forward price** (forward price ÷ conversion factor, the most common), the **highest implied repo** relative to its actual repo rate, and the **lowest net basis**. They almost always agree. S&B defines net basis = gross basis + repo cost − coupon income (p. 104). With yields well above the 6% notional coupon, this tends to be the high-duration bonds; below 6%, the low-duration ones.

**C3.** A special is a bond whose repo rate is well below general collateral because many people want to borrow it (for example, a new on-the-run issue). Holders can lend it out and borrow cash cheaply, which is extra value, so the bond trades at a higher price (lower yield) than a fitted curve implies.

## D. Swaps and relative value
**D1.** Par swap rate = (1 − d(3)) / (d(1)+d(2)+d(3)) = **4.80%**. It equals the par bond yield because a par swap is economically a par fixed-rate bond against a floating-rate note worth par, priced off the same discount factors. In practice they differ because Treasuries and SOFR swaps discount on different curves, and that gap is the swap spread.

**D2.** Receiving fixed is like being long a fixed-rate bond: you **lose** when rates rise. You are **long duration**.

**D3.** Swap spread = swap rate − Treasury yield of the same maturity. (S&B ch. 4.2, p. 118, explains spreads mainly through bank credit risk. That was right in the LIBOR era, but SOFR swaps carry almost no bank credit risk, so today's drivers are mostly the ones below.) A negative 30y spread comes from: balance sheet costs for dealers holding Treasuries (SLR and leverage rules make it expensive to own bonds versus swaps); heavy Treasury supply; strong demand to receive fixed in long swaps from pensions and insurers hedging liabilities; and the fact that swaps need little cash funding while bonds must be financed.

**D4.**
(a) 2y notional = 50mm × 0.087 / 0.019 = **$228.9mm**. A steepener means **buy the 2y and sell the 10y**.
(b) A **bull steepener**: front-end yields fall faster than long yields, for example when the Fed starts cutting into a slowdown. A bear steepener (long end sells off on supply or term premium) also helps; a bear flattener (Fed hikes) hurts.

**D5.** PC1 is **level** (all yields move together), about 80–90% of variance. PC2 is **slope** (front and back move in opposite directions), about 5–15%. PC3 is **curvature** (the belly moves against the wings), about 1–5%.

## E. Options and math
**E1.** Daily move ≈ 100/√252 ≈ **6.3bp**. ATM premium ≈ 100 × 1 / 2.5066 ≈ **39.9bp** of the annuity. For example, multiply by the forward-starting annuity (PV01) to get a dollar price.

**E2.** Normal vol is used when rates are low or negative (lognormal breaks down near zero), and because rate changes in bp are roughly independent of the rate level. Since 2008 it has been the standard way to quote USD and EUR swaptions. Note: S&B (p. 197) describes "normalised" vol as yield × lognormal vol. That's a quick approximation. Bachelier is the exact normal model.

**E3.** d(ln S) = (μ − ½σ²) dt + σ dW. (Neftci ch. 10, Itô's lemma.) The extra term comes from the second-order term in Itô's lemma: (dW)² = dt, so the curvature of ln adds −½σ² dt. Volatility drags down the growth rate of the log.

**E4.** Risk-neutral pricing values a payoff as its expected value discounted at the risk-free rate, under adjusted probabilities that make all traded asset prices martingales once discounted. It works because a derivative can be replicated with traded assets, so its price is set by no-arbitrage, not by anyone's risk preferences (Neftci ch. 2, 14 to 15).

## F. Macro
**F1.** 2y yields rise the most, because they track expected Fed policy. 10y yields usually rise less, or can even fall if the hike is seen as cutting future inflation and growth. So the 2s10s curve **bear flattens**.

**F2.** Any three: inflation uncertainty; supply (deficits, issuance, QT); uncertainty about growth and policy; hedging demand from pensions and insurers; the correlation between bonds and stocks (whether bonds are a good hedge); foreign demand.

## G. Code
```python
from scipy.optimize import brentq

def price(coupon, ytm, years, freq=1):
    n = int(round(years * freq))
    c, y = 100 * coupon / freq, ytm / freq
    return sum(c / (1 + y) ** k for k in range(1, n + 1)) + 100 / (1 + y) ** n

def ytm(px, coupon, years, freq=1):
    return brentq(lambda y: price(coupon, y, years, freq) - px, -0.99, 1.0)

assert abs(price(0.05, 0.04, 3) - 102.7751) < 1e-4
assert abs(ytm(102.7751, 0.05, 3) - 0.04) < 1e-6
```
