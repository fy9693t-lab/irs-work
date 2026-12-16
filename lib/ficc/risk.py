"""Swap risk for teaching: PV01, parallel DV01 under three bump definitions,
bucketed (par-point / key-rate) risk and par-swap hedges.

Sign convention: risk = V(curve + 1bp) - V(base). A receive-fixed swap has
negative risk (it loses when rates rise). PV01 is quoted as a positive number.

Single-curve, annual-pay, alpha = 1, integer-year dates (same as irs-01).
References: Tuckman & Serrat 4th ed. ch. 4 (p. 103) DV01, ch. 5 (p. 135)
key-rate and partial '01s; S&B 3.5 (pp. 73-78) swap risk.
"""
from __future__ import annotations
import math
from dataclasses import dataclass
from typing import Callable, Sequence

BP = 1e-4


def bootstrap(par: Sequence[float]) -> list[float]:
    """D_t = (1 - R_t * sum_{i<t} D_i) / (1 + R_t), annual, alpha = 1."""
    D: list[float] = []
    for R in par:
        D.append((1 - R * sum(D)) / (1 + R))
    return D


@dataclass
class Swap:
    """Fixed/float swap from year `start` to year `end` (integers, start may be 0).
    side = +1 receive fixed, -1 pay fixed."""
    notional: float
    fixed: float
    start: int
    end: int
    side: int = +1
    name: str = ""

    def value(self, D: Sequence[float]) -> float:
        Ds = 1.0 if self.start == 0 else D[self.start - 1]
        De = D[self.end - 1]
        ann = sum(D[self.start:self.end])            # D_{s+1} .. D_e
        return self.side * self.notional * (self.fixed * ann - (Ds - De))

    def annuity(self, D: Sequence[float]) -> float:
        return sum(D[self.start:self.end])

    def par(self, D: Sequence[float]) -> float:
        Ds = 1.0 if self.start == 0 else D[self.start - 1]
        return (Ds - D[self.end - 1]) / self.annuity(D)

    def pv01(self, D: Sequence[float]) -> float:
        return self.notional * self.annuity(D) * BP


def portfolio_value(trades: Sequence[Swap], D: Sequence[float]) -> float:
    return sum(t.value(D) for t in trades)


# ---- three ways to move the curve by 1bp ---------------------------------
def bump_par(par: Sequence[float], bp: float = 1.0, bucket: int | None = None) -> list[float]:
    """Shift par rates (all, or one bucket 1..n) and re-bootstrap. Market standard."""
    p = [r + (bp * BP if bucket is None or i + 1 == bucket else 0.0) for i, r in enumerate(par)]
    return bootstrap(p)


def bump_zero_cont(D: Sequence[float], bp: float = 1.0, bucket: int | None = None) -> list[float]:
    """Shift continuously compounded zero rates: D_t * exp(-bp*t). (irs-01 Vanilla DV01.)"""
    return [d * math.exp(-bp * BP * (i + 1)) if bucket is None or i + 1 == bucket else d
            for i, d in enumerate(D)]


def bump_fwd(D: Sequence[float], bp: float = 1.0, bucket: int | None = None) -> list[float]:
    """Shift 1y simple forwards F_i (D_{i-1}/D_i = 1 + F_i) and rebuild D."""
    out, prev = [], 1.0
    for i, d in enumerate(D):
        F = (1.0 if i == 0 else D[i - 1]) / d - 1
        if bucket is None or i + 1 == bucket:
            F += bp * BP
        prev = prev / (1 + F)
        out.append(prev)
    return out


def dv01(trades: Sequence[Swap], par: Sequence[float], method: str = "par") -> float:
    D = bootstrap(par)
    base = portfolio_value(trades, D)
    Dn = {"par": lambda: bump_par(par), "zero": lambda: bump_zero_cont(D),
          "fwd": lambda: bump_fwd(D)}[method]()
    return portfolio_value(trades, Dn) - base


def bucket_risk(trades: Sequence[Swap], par: Sequence[float]) -> list[float]:
    """Par-point bucket risk: bump each par rate by 1bp alone, re-bootstrap, revalue."""
    D = bootstrap(par)
    base = portfolio_value(trades, D)
    return [portfolio_value(trades, bump_par(par, bucket=k)) - base for k in range(1, len(par) + 1)]


def zero_bucket_risk(trades: Sequence[Swap], par: Sequence[float]) -> list[float]:
    D = bootstrap(par)
    base = portfolio_value(trades, D)
    return [portfolio_value(trades, bump_zero_cont(D, bucket=k)) - base for k in range(1, len(par) + 1)]


def par_swap_hedge(risk: Sequence[float], par: Sequence[float]) -> list[float]:
    """Receive-fixed notionals of par swaps (1y..ny) that flatten par-bucket risk.
    A par swap of tenor k has (almost) all its par-point risk in bucket k, so the
    hedge is (almost) diagonal; we solve the full triangular system exactly."""
    n = len(par)
    D = bootstrap(par)
    # risk per 1 unit notional of receive-fixed par swap k, in bucket j
    M = [[0.0] * n for _ in range(n)]
    for k in range(1, n + 1):
        s = Swap(1.0, par[k - 1], 0, k, +1)
        base = s.value(D)
        for j in range(1, n + 1):
            M[j - 1][k - 1] = s.value(bump_par(par, bucket=j)) - base
    # solve M h = -risk (Gaussian elimination, small n)
    A = [row[:] + [-r] for row, r in zip(M, risk)]
    for c in range(n):
        p = max(range(c, n), key=lambda r: abs(A[r][c]))
        A[c], A[p] = A[p], A[c]
        for r in range(n):
            if r != c and A[r][c] != 0:
                f = A[r][c] / A[c][c]
                A[r] = [a - f * b for a, b in zip(A[r], A[c])]
    return [A[i][n] / A[i][i] for i in range(n)]
