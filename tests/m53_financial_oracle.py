# SPDX-License-Identifier: MIT
"""Independent Decimal finance oracle; exact binary64 inputs, 90-digit math.
The admitted profiles are tested mathematically, not as live Excel captures."""
import json, math, random, subprocess
from decimal import Decimal, localcontext
from pathlib import Path
from tempfile import TemporaryDirectory
rng=random.Random(5302)
D=Decimal.from_float
def annuity(r,n,t):
    return (Decimal(n) if not r else ((1+r)**n-1)/r)*(1+r*t)
def pv_factor(r,n,t):
    return annuity(r,n,t)/(1+r)**n
def root(fn,lo,hi):
    lo,hi=Decimal(lo),Decimal(hi)
    a,b=fn(lo),fn(hi)
    assert a*b<0,(a,b)
    for _ in range(290):
        m=(lo+hi)/2
        c=fn(m)
        if not c:return m
        if (c>0)==(a>0):lo,a=m,c
        else:hi,b=m,c
    return (lo+hi)/2
with localcontext() as ctx:
    ctx.prec=90
    loans=[]
    for i in range(96):
        r=rng.choice([0.,1e-16,-1e-14,1e-9,-.02,.003,.08,.5]) if i<48 else rng.uniform(-.025,.2)
        n=rng.randrange(2,85);typ=rng.randrange(2)
        pv=rng.uniform(100,1000000);fv=-pv*rng.uniform(0,.2);pm=rng.uniform(-20000,-10)
        R,P,F,M=D(r),D(pv),D(fv),D(pm)
        growth=(1+R)**n
        af=annuity(R,n,typ)
        pay=-(P*growth+F)/af
        loans.append(dict(rate=r,n=n,type=typ,pv=pv,fv=fv,pmt=pm,payment=float(pay),
                          present=float(-(F+M*af)/growth),future=float(-(P*growth+M*af))))
    roots=[]
    for i in range(64):
        r=rng.choice([-.95,-.6,-.01,1e-10,.001,.1,1.5,100.])
        n=rng.randrange(2,12);R=D(r)
        times=[0.]+sorted(rng.uniform(.1,3.) for _ in range(n))
        flows=[0.]+[rng.uniform(1,1000) for _ in range(n)]
        flows[0]=float(-sum(D(v)/(1+R)**D(t) for t,v in zip(times[1:],flows[1:])))
        def f(rate):
            return sum(D(v)/(1+rate)**D(t) for t,v in zip(times,flows))
        expected=root(f,'-0.9999','1000')
        roots.append(dict(flows=flows,times=times,guess=rng.choice([-.98,0.,.1,10000.]),expected=float(expected)))
    annuities=[]
    for i in range(48):
        r=rng.choice([-.6,-.07,1e-10,.005,.1,1.5])
        n=rng.randrange(2,20);typ=rng.randrange(2)
        pv=rng.uniform(100,100000);fv=-pv*rng.uniform(.01,.1)
        R,P,F=D(r),D(pv),D(fv)
        pmt=float(-(P+F/(1+R)**n)/pv_factor(R,n,typ))
        def f(rate):
            return P+D(pmt)*pv_factor(rate,n,typ)+F/(1+rate)**n
        expected=root(f,'-0.9999','100')
        annuities.append(dict(n=n,type=typ,pv=pv,fv=fv,pmt=pmt,guess=rng.choice([-.95,.1,10000.]),expected=float(expected)))
    with TemporaryDirectory() as tmp:
        path=Path(tmp)/'oracle.json'
        path.write_text(json.dumps(dict(loans=loans,roots=roots,annuities=annuities)),encoding='utf-8')
        subprocess.run(['node','--import','tsx','tests/m53-financial-oracle.mjs',str(path)],check=True)
print(f'PASS independent Decimal oracle: {len(loans)} annuity cases, {len(roots)} cash-flow roots, {len(annuities)} RATE roots')

