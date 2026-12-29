// SPDX-License-Identifier: MIT
/** Explicit Japanese width mapping; never normalize unrelated characters
 * (ligatures, circled digits, accented letters, etc.) using blanket NFKC. */
const halfToFull=new Map<string,string>(),fullToHalf=new Map<string,string>();
for(let c=0xFF61;c<=0xFF9F;c++){
 const half=String.fromCharCode(c),full=half.normalize('NFKC');halfToFull.set(half,full);
 if(full.length===1&&full!=='\u3099'&&full!=='\u309A')fullToHalf.set(full,half);
}
fullToHalf.set('\u3099','ﾞ');fullToHalf.set('\u309A','ﾟ');
for(const [half,full]of halfToFull){
 if(!/^[\u30A1-\u30FA]$/.test(full))continue;
 for(const mark of ['ﾞ','ﾟ']){
  const combined=(full+halfToFull.get(mark)!).normalize('NFC');
  if(combined.length===1&&combined!==full)fullToHalf.set(combined,half+mark);
 }
}
export function convertWidth(text:string,wide:boolean,tick:()=>void):string{
 let result='';
 for(let i=0;i<text.length;i++){
  tick();const c=text[i]!,n=c.charCodeAt(0);
  if(wide){
   if(n>=33&&n<=126){result+=String.fromCharCode(n+0xFEE0);continue;}
   if(c===' '){result+='\u3000';continue;}
   const full=halfToFull.get(c);
   if(full){
    const next=text[i+1],mark=next==='ﾞ'||next==='ﾟ'?halfToFull.get(next):undefined;
    if(mark){const combined=(full+mark).normalize('NFC');if(combined.length===1){result+=combined;i++;continue;}}
    result+=full==='\u3099'?'\u309B':full==='\u309A'?'\u309C':full;
   }else result+=c;
  }else{
   if(n>=0xFF01&&n<=0xFF5E)result+=String.fromCharCode(n-0xFEE0);
   else if(n===0x3000)result+=' ';
   else result+=fullToHalf.get(c)??(c==='\u309B'?'ﾞ':c==='\u309C'?'ﾟ':c);
  }
 }
 return result;
}
const digits=['ศูนย์','หนึ่ง','สอง','สาม','สี่','ห้า','หก','เจ็ด','แปด','เก้า'];
const positions=['','สิบ','ร้อย','พัน','หมื่น','แสน'];
function thaiInteger(n:number,preceding=false):string{
 if(n>=1_000_000){
  const high=Math.floor(n/1_000_000),low=n%1_000_000;
  return thaiInteger(high,preceding)+'ล้าน'+(low?thaiInteger(low,true):'');
 }
 const s=String(n);let result='';
 for(let i=0;i<s.length;i++){
  const d=Number(s[i]),p=s.length-i-1;if(!d)continue;
  if(p===1&&d===1)result+='สิบ';
  else if(p===1&&d===2)result+='ยี่สิบ';
  else if(p===0&&d===1&&(i>0||preceding))result+='เอ็ด';
  else result+=digits[d]!+positions[p]!;
 }
 return result||digits[0]!;
}
/** Decimal amount rounded to satang, not binary floating multiplication. */
export function bahtText(value:number):string|undefined{
 if(!Number.isFinite(value)||Math.abs(value)>=1e12)return undefined;
 const abs=Math.abs(value);
 const [mantissa,exponent='0']=String(abs).split('e');
 const shifted=Number(mantissa+'e'+(Number(exponent)+2));
 const cents=Math.round(shifted);
 if(!Number.isSafeInteger(cents))return undefined;
 const baht=Math.floor(cents/100),satang=cents%100;
 return (value<0&&cents?'ลบ':'')+
  (baht||!satang?thaiInteger(baht)+'บาท':'')+
  (satang?thaiInteger(satang)+'สตางค์':'ถ้วน');
}
