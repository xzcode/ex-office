// SPDX-License-Identifier: MIT
/** Decimal operations over binary64's shortest round-trip decimal spelling.
 * Never multiply by a power of ten just to round; never add 0.5 to an
 * already integral binary64 value. No claim of Excel's 15-digit policy. */
type RoundMode='nearest'|'up'|'down';
export function roundDecimal(value:number,digits:number,mode:RoundMode='nearest'):number{
 if(!Number.isFinite(value)||!Number.isFinite(digits))return NaN;
 if(value===0)return 0;
 const precision=Math.trunc(digits);
 const [mantissa,exponent='0']=String(Math.abs(value)).split('e');
 const [integer,fraction='']=mantissa!.split('.');
 const coefficient=(integer!+fraction).replace(/^0+/,'');
 const scale=Number(exponent)-fraction.length,drop=-precision-scale;
 if(drop<=0)return value;
 // At most seventeen significant decimal digits, regardless of the
 // requested places. Do not construct a giant power of ten.
 const kept=Math.max(0,coefficient.length-drop),discarded=coefficient.slice(kept);
 let q=BigInt(coefficient.slice(0,kept)||'0');
 const increment=mode==='up'?/[1-9]/.test(discarded):mode==='nearest'&&drop<=coefficient.length&&discarded[0]!>='5';
 if(increment)q++;
 return q===0n?0:Number((value<0?'-':'')+q+'e'+String(-precision));
}
/** Apply a decimal shift to a validated canonical number before converting
 * to binary64. Exponent clamping is far outside the maximum cell text
 * length, so even an enormous exponent cannot induce unbounded work. */
export function decimalTextNumber(text:string,shift=0):number{
 const m=/^([+-]?(?:\d+(?:\.\d*)?|\.\d+))(?:[eE]([+-]?\d+))?$/.exec(text);
 if(!m)return NaN;
 const exponent=Number(m[2]??0);
 return Number(m[1]+'e'+String(Math.max(-1000000,Math.min(1000000,exponent))+shift));
}
