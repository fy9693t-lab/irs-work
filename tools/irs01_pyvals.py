import sys, math
import pathlib; sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1] / 'lib'))
from ficc.swaps import *
from math import erf, sqrt, exp, pi
par=[0.0390,0.0370,0.0360,0.0358,0.0360,0.0365,0.0370,0.0375,0.0380,0.0385]
C=bootstrap_par(par,list(range(1,11)))
D5=C.df(5); z5=C.zero(5); par5=par_rate(C,0,5); pv=swap_pv(C,0,5,0.04,1e8); pv01=pv01(C,0,5,1e8)
up=Curve(C.times,[d*math.exp(-0.0001*t) for d,t in zip(C.dfs,C.times)]); dv01=swap_pv(up,0,5,0.04,1e8)-pv
f1=C.fwd(0,1); ois_cut=((1+0.042/360)**180*(1+0.037/360)**180-1)/1.0
f11=par_rate(C,1,2); f23=par_rate(C,2,5); f55=par_rate(C,5,10)
zc5=zero_coupon_swap_rate(C,5); zcpay=1e8*((1+zc5)**5-1)
amort=par_rate(C,0,5,notionals=[100e6,80e6,60e6,40e6,20e6]); amort_pv01=pv01_=None
from ficc.swaps import pv01 as _p
amort_pv01=_p(C,0,5,notionals=[100e6,80e6,60e6,40e6,20e6])
B=Curve(C.times,[d*math.exp(-0.0010*t) for d,t in zip(C.dfs,C.times)]); basis=basis_spread(C,C,B,0,5)*1e4
A=sum(C.dfs[:5]); ps=0.045*A+C.dfs[4]; asw=(ps-(ps+0.01))/A*1e4
r=zc_inflation_swap_payoff(50e6,0.0221,2,114.842,121.0); infl_net=r['net_to_inflation_receiver']; infl_pa=r['realized_inflation_pa']
F=par_rate(C,2,5); Af=sum(C.dfs[2:5]); K=par5; s=0.01*sqrt(2); d=(F-K)/s
Phi=lambda x:0.5*(1+erf(x/sqrt(2))); phi=lambda x:exp(-x*x/2)/sqrt(2*pi)
swpn=Af*((K-F)*Phi(-d)+s*phi(d))*1e4; cancel=K+swpn/1e4/A
