"""Interest rate swap pricing for teaching.

Conventions (kept simple on purpose, stated so you can change them):
- Times are in years; accrual factor alpha = t_i - t_{i-1} unless given.
- A Curve stores discount factors at pillar times and interpolates log-linearly
  (piecewise-constant forward rates), the usual simple choice.
- Single-curve (OIS/SOFR) pricing by default: the same curve projects and discounts.
  Pass a separate `proj` curve for basis swaps / tenor curves (multi-curve).

References: Schofield & Bowler (S&B) 2.5 (pp. 43-48) swap = pair of bonds;
App. 2.2 (pp. 59-62) OIS discounting and the bootstrap formula (A1).
"""
from __future__ import annotations
import math
from dataclasses import dataclass
from typing import Sequence


@dataclass
class Curve:
    times: list[float]   # pillar times, increasing, > 0
    dfs: list[float]     # discount factors at those times

    def df(self, t: float) -> float:
        if t <= 0:
            return 1.0
        ts, ds = [0.0] + self.times, [1.0] + self.dfs
        if t >= ts[-1]:  # flat forward extrapolation
            f = -math.log(ds[-1] / ds[-2]) / (ts[-1] - ts[-2])
            return ds[-1] * math.exp(-f * (t - ts[-1]))
        for i in range(1, len(ts)):
            if t <= ts[i]:
                w = (t - ts[i - 1]) / (ts[i] - ts[i - 1])
                return math.exp((1 - w) * math.log(ds[i - 1]) + w * math.log(ds[i]))
        raise ValueError(t)

    def zero(self, t: float) -> float:
        """Annually compounded zero rate."""
        return self.df(t) ** (-1 / t) - 1

    def fwd(self, t0: float, t1: float) -> float:
        """Simple forward rate for [t0, t1] (money-market style)."""
        return (self.df(t0) / self.df(t1) - 1) / (t1 - t0)


def bootstrap_par(par_rates: Sequence[float], tenors: Sequence[int]) -> Curve:
    """Bootstrap annual-pay par swap rates (tenors 1,2,3,... consecutive years).

    S&B eq. (A1), p. 61:  DF_t = (1 - R_t * sum_{i<t} alpha_i DF_i) / (1 + R_t * alpha_t)
    """
    assert list(tenors) == list(range(1, len(tenors) + 1)), "use consecutive annual tenors"
    dfs: list[float] = []
    for R in par_rates:
        dfs.append((1 - R * sum(dfs)) / (1 + R))
    return Curve([float(t) for t in tenors], dfs)


def schedule(start: float, end: float, freq: int = 1) -> list[float]:
    n = round((end - start) * freq)
    return [start + k / freq for k in range(n + 1)]


def annuity(disc: Curve, dates: Sequence[float], notionals: Sequence[float] | None = None) -> float:
    """sum alpha_i * N_i * DF(t_i). With N=1 this is the PV01 per unit rate (x 1e-4 for 1bp)."""
    N = notionals or [1.0] * (len(dates) - 1)
    return sum(N[i - 1] * (dates[i] - dates[i - 1]) * disc.df(dates[i]) for i in range(1, len(dates)))


def float_leg_pv(disc: Curve, dates, notionals=None, proj: Curve | None = None, spread: float = 0.0) -> float:
    proj = proj or disc
    N = notionals or [1.0] * (len(dates) - 1)
    pv = 0.0
    for i in range(1, len(dates)):
        a = dates[i] - dates[i - 1]
        pv += N[i - 1] * a * (proj.fwd(dates[i - 1], dates[i]) + spread) * disc.df(dates[i])
    return pv


def swap_pv(disc: Curve, start: float, end: float, fixed: float, notional: float = 1.0,
            receive_fixed: bool = True, freq: int = 1, notionals=None, proj: Curve | None = None,
            spread: float = 0.0) -> float:
    """PV of a fixed/float swap. `notionals` per period gives amortizing/accreting swaps."""
    d = schedule(start, end, freq)
    N = notionals or [notional] * (len(d) - 1)
    fix = fixed * annuity(disc, d, N)
    flt = float_leg_pv(disc, d, N, proj, spread)
    return (fix - flt) if receive_fixed else (flt - fix)


def par_rate(disc: Curve, start: float, end: float, freq: int = 1, notionals=None,
             proj: Curve | None = None) -> float:
    """Fixed rate making PV = 0. Single-curve, spot-start: (1 - DF_n)/annuity."""
    d = schedule(start, end, freq)
    return float_leg_pv(disc, d, notionals, proj) / annuity(disc, d, notionals)


def pv01(disc: Curve, start: float, end: float, notional: float = 1.0, freq: int = 1, notionals=None) -> float:
    """Value of 1bp on the fixed leg (positive number)."""
    d = schedule(start, end, freq)
    N = notionals or [notional] * (len(d) - 1)
    return annuity(disc, d, N) * 1e-4


def zero_coupon_swap_rate(disc: Curve, T: float, compounding: str = "annual") -> float:
    """Fixed rate K on a zero-coupon swap paying N*((1+K)^T - 1) once at T
    against compounded floating paid at T, worth N*(1/DF_T - 1) at T."""
    growth = 1 / disc.df(T)
    if compounding == "annual":
        return growth ** (1 / T) - 1
    if compounding == "simple":
        return (growth - 1) / T
    raise ValueError(compounding)


def basis_spread(disc: Curve, proj_pay: Curve, proj_rec: Curve, start: float, end: float, freq: int = 1) -> float:
    """Spread s added to the *pay* leg index so that float(rec) = float(pay) + s (PV = 0)."""
    d = schedule(start, end, freq)
    return (float_leg_pv(disc, d, proj=proj_rec) - float_leg_pv(disc, d, proj=proj_pay)) / annuity(disc, d)


def zc_inflation_swap_payoff(notional: float, breakeven: float, years: float, I_base: float, I_end: float) -> dict:
    """S&B p. 264: fixed leg N*((1+BE)^T - 1), inflation leg N*(I_end/I_base - 1)."""
    fixed = notional * ((1 + breakeven) ** years - 1)
    infl = notional * (I_end / I_base - 1)
    return {"fixed_leg": fixed, "inflation_leg": infl, "net_to_inflation_receiver": infl - fixed,
            "realized_inflation_pa": (I_end / I_base) ** (1 / years) - 1}
