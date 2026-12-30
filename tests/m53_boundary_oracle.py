# SPDX-License-Identifier: MIT
"""Independent stdlib oracle for the admitted shortest-decimal and text profile.
No Excel or external numerical package is used."""
import json, math, random, re, subprocess
from datetime import datetime, timedelta, date
from decimal import Decimal, localcontext, ROUND_HALF_UP, ROUND_UP, ROUND_DOWN
from pathlib import Path
from tempfile import TemporaryDirectory
rng=random.Random(5304)
def encode(d):
    value=float(d)
    return ('-Infinity' if value<0 else 'Infinity') if math.isinf(value) else value
rounds=[]
conversions=[]
with localcontext() as ctx:
    ctx.prec=850
    for i in range(200):
        # Shortest decimal spellings of binary64 inputs, spanning ordinary
        # rounding, cancellation, tiny subnormals and very large integers.
        value=math.ldexp(rng.uniform(-1,1),rng.randint(-1070,1023))
        digits=rng.randint(-340,340) if i%3 else rng.randint(-6,12)
        source=repr(value)
        expected=[encode(Decimal(source).quantize(Decimal(1).scaleb(-digits),rounding=mode)) for mode in (ROUND_HALF_UP,ROUND_UP,ROUND_DOWN)]
        rounds.append(dict(value=value,digits=digits,expected=expected))
    for i in range(160):
        source=f'{rng.choice(["","-","+"])}{rng.randrange(10**11)}.{rng.randrange(10**10):010d}e{rng.randint(-350,500)}'
        shift=-2*rng.randrange(0,251)
        conversions.append(dict(text=source,shift=shift,expected=encode(Decimal(source).scaleb(shift))))
dates=[]
months='Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split()
for i in range(120):
    system=rng.choice(['1900','1904'])
    origin=date(1899,12,31) if system=='1900' else date(1904,1,1)
    first=date(1900 if system=='1900' else 1904,1,1)
    day=first+timedelta(days=rng.randrange((date(9999,12,31)-first).days+1))
    h,m,s=rng.randrange(24),rng.randrange(60),rng.randrange(60)
    serial=(day-origin).days+int(system=='1900' and day>=date(1900,3,1))
    text=(f'{day.year:04d}-{day.month:02d}-{day.day:02d}T{h:02d}:{m:02d}:{s:02d}' if i%2 else
          f'{day.day}-{months[day.month-1]}-{day.year:04d} {h%12 or 12}:{m:02d}:{s:02d} {"AM" if h<12 else "PM"}')
    dates.append(dict(text=text,system=system,day=serial,clock=(h*3600+m*60+s)/86400))
searches=[]
def pattern_regex(pattern,insensitive,wildcards):
    out=[];i=0
    while i<len(pattern):
        c=pattern[i]
        if wildcards and c=='~' and i+1<len(pattern) and pattern[i+1] in '*?~':
            i+=1;c=pattern[i];out.append(re.escape(c.upper() if insensitive else c))
        elif wildcards and c=='*':out.append('.*')
        elif wildcards and c=='?':out.append('.')
        else:out.append(re.escape(c.upper() if insensitive else c))
        i+=1
    return re.compile(''.join(out),re.S)
for i in range(300):
    source=''.join(rng.choices('aAbBZ*?~😀\n',k=rng.randrange(1,35)))
    pattern=''.join(rng.choices('abBZ*?~😀',k=rng.randrange(0,12)))
    start=rng.randrange(len(source));insensitive=i%3!=0;wildcards=i%2==0
    target=source.upper() if insensitive else source
    re_pattern=pattern_regex(pattern,insensitive,wildcards)
    expected=next((j for j in range(start,len(source)+1) if re_pattern.match(target[j:])), -1)
    searches.append(dict(source=source,pattern=pattern,start=start,insensitive=insensitive,wildcards=wildcards,expected=expected))
with TemporaryDirectory() as tmp:
    path=Path(tmp)/'boundary.json'
    path.write_text(json.dumps(dict(rounds=rounds,conversions=conversions,dates=dates,searches=searches),ensure_ascii=False),encoding='utf-8')
    subprocess.run(['node','--import','tsx','tests/m53-boundary-oracle.mjs',str(path)],check=True)
print(f'PASS independent Decimal/datetime/regex oracle: {len(rounds)} rounding, {len(conversions)} conversion, {len(dates)} dates, {len(searches)} searches')
