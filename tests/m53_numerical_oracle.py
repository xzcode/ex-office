# SPDX-License-Identifier: MIT
"""Independent binary64 arithmetic oracle. Fraction uses exact input bits.
Not a claim of Excel's platform-specific floating-point behavior."""
import json, math, random, subprocess
from fractions import Fraction
from pathlib import Path
from tempfile import TemporaryDirectory

rng=random.Random(53)
def encode(v):
    try:
        v=float(v)
    except OverflowError:
        return '-Infinity' if v<0 else 'Infinity'
    if math.isinf(v):
        return '-Infinity' if v<0 else 'Infinity'
    return v

cases=[]
for _ in range(250):
    values=[]
    for _ in range(rng.randrange(1,50)):
        exponent=rng.randint(-1074,1023)
        x=math.ldexp(rng.uniform(-1.0,1.0),exponent)
        values.append(x)
        if rng.random()<.18:
            values.append(-x)
    rng.shuffle(values)
    s=sum((Fraction.from_float(x) for x in values),Fraction(0))
    cases.append({'values':values,'sum':encode(s),'mean':encode(s/len(values))})

pairs=[]
for _ in range(100):
    # Use exact representable inputs at a large common offset, plus
    # independently chosen residual noise and mixed-sign scale profiles.
    count=rng.randrange(3,50)
    ex=rng.randint(-200,200)
    ey=rng.randint(-200,200)
    base_x=math.ldexp(rng.uniform(.5,1),ex+32)
    base_y=math.ldexp(rng.uniform(-1,-.5),ey+32)
    x=[base_x+math.ldexp(rng.randrange(-1000,1001),ex) for _ in range(count)]
    y=[base_y+math.ldexp(rng.randrange(-1000,1001),ey) for _ in range(count)]
    a=list(map(Fraction.from_float,x));b=list(map(Fraction.from_float,y))
    mx=sum(a)/count;my=sum(b)/count
    xx=sum((v-mx)**2 for v in a);yy=sum((v-my)**2 for v in b)
    xy=sum((u-mx)*(v-my) for u,v in zip(a,b))
    if xx==0 or yy==0:continue
    pairs.append({'x':x,'y':y,'variance':encode(xx/(count-1)),'covariance':encode(xy/(count-1)),
                  'slope':encode(xy/xx),'correlation':math.copysign(math.sqrt(float(xy*xy/(xx*yy))),float(xy))})
with TemporaryDirectory() as temp:
    path=Path(temp)/'oracle.json'
    path.write_text(json.dumps({'sumCases':cases,'pairs':pairs}),encoding='utf-8')
    subprocess.run(['node','--import','tsx','tests/m53-numerical-oracle.mjs',str(path)],check=True)
print(f'PASS independent Fraction oracle: {len(cases)} exact sum/mean cases and {len(pairs)} large-offset paired samples')

