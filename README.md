# FICC PM Curriculum

A project-based route to a deep, working understanding of FICC markets, aimed at the job of a **global macro portfolio manager**. Rates come first, then credit, FX and commodities.

The rule throughout: **understand the math on paper before you code it, then build the tool and use it on real data.**

## How each project works

| Phase | What you do | Where it lives |
|---|---|---|
| 1. Read | Assigned chapters (see the syllabus) | `syllabus/` |
| 2. Notes | Write your own concept notes in your own words | `projects/<p>/notes.md` |
| 3. Problems | Pen-and-paper problem set; check against the solutions only after you try | `projects/<p>/problems.md`, `solutions.md` |
| 4. Build | Python notebook + reusable code in the `ficc` library | `projects/<p>/*.ipynb`, `lib/ficc/` |
| 5. Exam | Timed exam at the end of each project, marked with feedback | `exams/` |

Budget: about 3 to 4 hours a week. Check-in every Wednesday (`check-ins/`).

## Roadmap

**Phase 1: Rates**
- P1 US Treasury curve analyzer: pricing, yields, DV01, convexity, bootstrapping, curve fitting, rich/cheap
- P2 Futures and repo basis monitor: repo, carry and roll, CTD, implied repo, net basis
- P3 Swaps and relative value: SOFR curve, swap spreads, asset swaps, DV01-neutral curves and flies, PCA, backtest
- P4 Rate options and a trade pitch: Black and Bachelier, swaption vol, a one-page macro trade pitch

**Later phases:** credit, inflation, FX, commodities, and a macro framework (central banks, data, sizing and risk).

## References
- Tuckman & Serrat, *Fixed Income Securities* (3rd ed.), the core text for rates
- Schofield & Bowler, *Trading the Fixed Income, Inflation and Credit Markets: A Relative Value Guide*
- Neftci, *An Introduction to the Mathematics of Financial Derivatives* (3rd ed.)
- Gliner, *Global Macro Trading: Profiting in a New World Economy*

## Units done so far
| Unit | Topic | Files |
|---|---|---|
| IRS-01 | Types of interest rate swaps (vanilla/OIS, forward-start, zero-coupon, amortizing, basis, asset swap, CMS, inflation, cancellable, XCCY) | `units/irs-01-types/` notes, problems, solutions, notebook |

## Run it
```
pip install -r requirements.txt
python -m pytest tests          # accuracy checks, including the S&B worked examples
jupyter lab units/irs-01-types/irs_types.ipynb
```

## Layout
```
syllabus/     reading map per project
exams/        diagnostic + end-of-project exams (solutions in separate files)
projects/     one folder per project: notes, problems, solutions, notebooks
units/        focused topic units (e.g. IRS-01), each with notes, problems, solutions, notebook
tests/        tests that check the library against hand calculations and book examples
lib/ficc/     the small pricing library you build up across projects
check-ins/    Wednesday progress logs
```
