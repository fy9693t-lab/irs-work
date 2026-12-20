# FICC PM Curriculum

A project-based route to a deep, working understanding of FICC markets, aimed at the job of a **global macro portfolio manager**. Rates come first, then credit, FX and commodities.

The rule throughout: **every concept is taught together with code.** Each idea is explained briefly, implemented from scratch in a notebook, verified with `assert`s, then practised in a self-checking exercise. Books are references and accuracy checks, not the main path.

## How each project works

| Phase | What you do | Where it lives |
|---|---|---|
| 1. Learn by code | Interactive notebook: concept → from-scratch code → `assert` → exercise | `units/<u>/*.ipynb` |
| 2. Experiment | Change the inputs at the top (marked 👉) or use the 🧪 cell, re-run, explain what moved | same notebook |
| 3. Problems | Problem set, including a macro PM trade design question | `units/<u>/problems.md`, `solutions.md` |
| 4. Library | Reusable code that grows unit by unit, with tests | `lib/ficc/`, `tests/` |
| 5. Review | Cheat sheet + book references, exam at the end of each project | `units/<u>/notes.md`, `exams/` |

Budget: about 3 to 4 hours a week. Check-in every Wednesday (`check-ins/`).

## Roadmap

**Phase 1: Rates**
- P1 US Treasury curve analyzer: pricing, yields, DV01, convexity, bootstrapping, curve fitting, rich/cheap
- P2 Futures and repo basis monitor: repo, carry and roll, CTD, implied repo, net basis
- P3 Swaps and relative value: SOFR curve, swap spreads, asset swaps, DV01-neutral curves and flies, PCA, backtest
- P4 Rate options and a trade pitch: Black and Bachelier, swaption vol, a one-page macro trade pitch

**Later phases:** credit, inflation, FX, commodities, and a macro framework (central banks, data, sizing and risk).

## References
- **Tuckman & Serrat, *Fixed Income Securities* (4th ed., 2022): the primary text.** Definitions and conventions follow it.
Supporting references:
- Schofield & Bowler, *Trading the Fixed Income, Inflation and Credit Markets: A Relative Value Guide*
- Neftci, *An Introduction to the Mathematics of Financial Derivatives* (3rd ed.)
- Gliner, *Global Macro Trading: Profiting in a New World Economy*

## Units done so far
| Unit | Topic | Files |
|---|---|---|
| IRS-01 | Types of interest rate swaps (vanilla/OIS, forward-start, zero-coupon, amortizing, basis, asset swap, CMS, inflation, cancellable, XCCY) | `units/irs-01-types/` Excel workbook (every formula visible) + **blank practice workbook** (`irs_types_practice.xlsx`, self-grading), notebook, bootstrap derivation + fill-in version, notes, problems, solutions |
| ASW-01 | Par/par 2.5x leveraged asset swap on UKT 4¼ 2049: ASW methods (S&B 5.3.8), G1 model legs and risk report reproduced, leverage maths | `units/asw-01-par-par-leveraged/` Excel workbook (`asw_par_par_lev.xlsx`) |

## Run it (VS Code)
Open the folder in VS Code with the Python and Jupyter extensions, then:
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


## Units

| Unit | 内容 | 文件 |
|---|---|---|
| irs-01-types | 互换类型与定价 | notes, problems, xlsx, practice, notebook, review |
| irs-02-replication | 复制定价（五步法） | replication.xlsx |
| irs-03-risk | PV01、DV01、分桶风险、对冲 | notes, problems, solutions, swap_risk.xlsx, practice, notebook |
