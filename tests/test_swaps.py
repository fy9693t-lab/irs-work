import sys, pathlib, math
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1] / "lib"))
from ficc.swaps import *

C = bootstrap_par([0.04, 0.045, 0.048], [1, 2, 3])

def test_bootstrap_matches_diagnostic():
    assert abs(C.dfs[0] - 0.961538) < 1e-6
    assert abs(C.dfs[1] - 0.915532) < 1e-6
    assert abs(C.dfs[2] - 0.868226) < 1e-6

def test_par_rate_reprices_inputs():
    for T, R in [(1, 0.04), (2, 0.045), (3, 0.048)]:
        assert abs(par_rate(C, 0, T) - R) < 1e-12
        assert abs(swap_pv(C, 0, T, R)) < 1e-12

def test_receiver_loses_when_rates_rise():
    up = Curve(C.times, [d * math.exp(-0.0001 * t) for d, t in zip(C.dfs, C.times)])
    assert swap_pv(up, 0, 3, 0.048, 1e8) < 0

def test_forward_start_par_rate():
    # 1y into 2y: (DF1 - DF3) / (DF2 + DF3)
    exp = (C.df(1) - C.df(3)) / (C.df(2) + C.df(3))
    assert abs(par_rate(C, 1, 3) - exp) < 1e-12

def test_zero_coupon_swap():
    K = zero_coupon_swap_rate(C, 3)
    assert abs((1 + K) ** 3 * C.df(3) - 1) < 1e-12

def test_basis_spread_zero_on_same_curve():
    assert abs(basis_spread(C, C, C, 0, 3)) < 1e-12

def test_sb_zc_inflation_example():
    # S&B p.264: EUR 50m, fixed 2.21%, index 114.842 -> 121.000
    r = zc_inflation_swap_payoff(50e6, 0.0221, 2, 114.842, 121.0)
    assert abs(r["inflation_leg"] - 2_681_075) < 1
    assert abs(r["fixed_leg"] - 2_234_420) < 1
    assert abs(r["net_to_inflation_receiver"] - 446_655) < 1
    # S&B says inflation "averaged 2.68% p.a."; compounded it is 2.65% (2.68% is the simple average)
    assert abs(r["realized_inflation_pa"] - 0.02646) < 1e-4
