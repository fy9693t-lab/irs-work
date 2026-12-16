import math, sys, pathlib
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1] / 'lib'))
from ficc.risk import bootstrap, Swap, dv01, bucket_risk, zero_bucket_risk, par_swap_hedge, portfolio_value, bump_par

PAR = [0.039, 0.037, 0.036, 0.0358, 0.036, 0.0365, 0.037, 0.0375, 0.038, 0.0385]
D = bootstrap(PAR)


def test_par_swaps_price_to_zero():
    for k in range(1, 11):
        assert abs(Swap(1e8, PAR[k - 1], 0, k).value(D)) < 1e-6


def test_irs01_vanilla_numbers():
    s = Swap(1e8, 0.04, 0, 5)
    assert abs(s.value(D) - 1_799_565.47) < 0.01
    assert abs(s.pv01(D) - 44_989.14) < 0.01
    assert abs(dv01([s], PAR, 'zero') - (-47_165.27)) < 0.01   # irs-01 Vanilla E46


def test_dv01_decomposition():
    s = Swap(1e8, 0.04, 0, 5); Kst = s.par(D)
    Dn = bump_par(PAR); A, An = s.annuity(D), s.annuity(Dn)
    rhs = -1e8 * An * 1e-4 + 1e8 * (0.04 - Kst) * (An - A)
    assert abs(dv01([s], PAR, 'par') - rhs) < 1e-6


def test_par_swap_risk_only_in_own_bucket():
    for k in range(1, 11):
        r = bucket_risk([Swap(1e8, PAR[k - 1], 0, k)], PAR)
        assert all(abs(x) < 1e-6 for j, x in enumerate(r) if j != k - 1)
        assert r[k - 1] < 0


def test_forward_start_is_long_minus_short():
    fs = bucket_risk([Swap(1e8, 0.0355, 2, 5)], PAR)
    assert fs[1] > 0 and fs[4] < 0


def test_buckets_sum_close_to_parallel():
    port = [Swap(1e8, PAR[4], 0, 5), Swap(2e8, 0.035, 0, 2, -1), Swap(1e8, 0.0355, 2, 5), Swap(5e7, 0.04, 0, 10, -1)]
    assert abs(sum(bucket_risk(port, PAR)) - dv01(port, PAR)) < 10


def test_hedge_flattens_all_buckets():
    port = [Swap(1e8, PAR[4], 0, 5), Swap(2e8, 0.035, 0, 2, -1), Swap(1e8, 0.0355, 2, 5), Swap(5e7, 0.04, 0, 10, -1)]
    h = par_swap_hedge(bucket_risk(port, PAR), PAR)
    hedged = port + [Swap(n, PAR[k], 0, k + 1) for k, n in enumerate(h)]
    assert all(abs(x) < 1e-3 for x in bucket_risk(hedged, PAR))
