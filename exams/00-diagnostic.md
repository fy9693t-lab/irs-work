# Diagnostic exam: rates

**Rules:** closed book, calculator allowed, 90 minutes. Show your working. Write "don't know" rather than guess, because the goal is to find gaps, not to score well. Don't open `00-diagnostic-solutions.md` until you're done.

Conventions unless stated otherwise: annual compounding, face value 100, bp = 0.01%.

---

## A. Pricing and yields (20 min)

**A1.** Price a 3-year, 5% annual coupon bond at a yield of 4%. Is it at a premium or a discount, and why?

**A2.** Par yields are: 1y 4.00%, 2y 4.50%, 3y 4.80% (annual coupons).
(a) Bootstrap the discount factors d(1), d(2), d(3).
(b) Find the 2-year spot rate.
(c) Find the 1-year rate, 1 year forward (1y1y).
(d) Explain in one sentence why the 1y1y forward is above the 2y spot rate.

**A3.** A bond trades at a clean price of 99.50 with accrued interest of 1.20. What do you actually pay? Why do markets quote clean prices?

## B. Risk (20 min)

**B1.** For the bond in A1, calculate Macaulay duration, modified duration and DV01 (per 100 face).

**B2.** The bond's convexity is about 10.4. Estimate the price change for a +50bp yield move (a) using duration only and (b) using duration and convexity. Which estimate is closer to the true change, and why does convexity always help a long bond position?

**B3.** You are long $10mm face of bond A (DV01 = 0.085 per 100). You hedge with bond B (DV01 = 0.045 per 100). What face amount of B do you sell? Name two risks that remain after this hedge.

## C. Repo, carry and futures (20 min)

**C1.** You buy $10mm face of a 6% annual-coupon bond at clean 99.50 (accrued 1.20) and finance it in repo at 5.25% for 30 days (act/360 for repo; assume coupon accrues 30/360).
(a) How much repo interest do you pay?
(b) How much coupon do you earn over the 30 days?
(c) What is your carry? Is it positive or negative?
(d) Is the 30-day forward clean price above or below 99.50? Explain without calculating, then calculate it.

**C2.** A deliverable bond has a clean price of 102-08 (102.25), a conversion factor of 0.8600, and the futures price is 118-16 (118.50).
(a) Calculate the gross basis in price terms and in 32nds.
(b) Define net basis and implied repo rate in one sentence each.
(c) How is the cheapest-to-deliver bond chosen?

**C3.** What is a repo "special", and why does it make a bond look rich on a fitted curve?

## D. Swaps and relative value (15 min)

**D1.** Using the discount factors from A2, compute the 3-year par swap rate (annual fixed leg). Why does it equal the 3-year par bond yield here?

**D2.** You **receive fixed** on a $100mm 5-year swap. Do you gain or lose if rates rise? Are you long or short duration?

**D3.** Define the swap spread. The 30-year US swap spread has been negative for years. Give two reasons.

**D4.** You put on a DV01-neutral 2s10s **steepener** with $50mm of 10-year notes (DV01 0.087 per 100). The 2-year DV01 is 0.019 per 100.
(a) What notional of 2-year notes, and which side of each leg?
(b) Which macro scenario helps this trade most: a bull steepener or a bear flattener? Give a real-world trigger.

**D5.** What do the first three principal components of yield curve moves usually look like, and roughly how much variance does each explain?

## E. Options and math (15 min)

**E1.** A 1-year option on a swap rate has a normal (Bachelier) vol of 100bp per year. Roughly what is the typical one-day move in bp? What is the ATM payer swaption premium in bp of the annuity? (Hint: ATM normal premium ≈ σ√T / √(2π).)

**E2.** When do traders prefer quoting normal vol over Black (lognormal) vol for rates?

**E3.** If S follows dS = μS dt + σS dW, use Itô's lemma to find d(ln S). Why does a −½σ² term appear?

**E4.** In one or two sentences: what does "pricing under the risk-neutral measure" mean, and why can we use it even though investors aren't risk-neutral?

## F. Macro judgment (short answers)

**F1.** The Fed hikes 25bp when the market priced zero. What usually happens to 2-year yields, 10-year yields and the 2s10s curve? Why?

**F2.** Name three things that drive term premium in long-dated yields.

## G. Code (do this one at a keyboard after the timed part)

**G1.** Write a Python function `price(coupon, ytm, years, freq=1)` that returns the price per 100 face, and check it against A1. Then write `ytm(price, coupon, years, freq=1)` using a root finder.

---

### Self-rating
For each section, rate yourself: 1 (lost), 2 (shaky), 3 (solid), 4 (could teach it). Send me your answers and ratings, and I'll mark them and set your starting point in P1.
