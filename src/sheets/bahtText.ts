// Thai baht and satang spellout. Work on groups of six decimal digits;
// repeated ล้าน markers are used for larger amounts, not Western thousands.
const digits=['ศูนย์','หนึ่ง','สอง','สาม','สี่','ห้า','หก','เจ็ด','แปด','เก้า'];
const places=['','สิบ','ร้อย','พัน','หมื่น','แสน'];
function group(n:number,preceding:boolean):string {
  const values=String(n).split('').map(Number);let text='';
  for(let i=0;i<values.length;i++){
    const d=values[i],p=values.length-1-i;if(!d)continue;
    if(p===0&&d===1&&(preceding||i>0))text+='เอ็ด';
    else if(p===1&&d===1)text+='สิบ';
    else if(p===1&&d===2)text+='ยี่สิบ';
    else text+=digits[d]+places[p];
  }
  return text;
}
function spell(n:number):string {
  if(n<1000000)return group(n,false);
  const quotient=Math.floor(n/1000000),remainder=n%1000000;
  return spell(quotient)+'ล้าน'+(remainder?group(remainder,true):'');
}
export function bahtText(rounded:number):string|undefined {
  // Avoid inventing digits beyond safe integer/cents precision.
  if(!Number.isFinite(rounded)||Math.abs(rounded)>Number.MAX_SAFE_INTEGER/100)return;
  const [whole,cents]=Math.abs(rounded).toFixed(2).split('.').map(Number);
  const prefix=rounded<0?'ลบ':'';
  return prefix+(whole?spell(whole)+'บาท':cents?'':'ศูนย์บาท')+(cents?spell(cents)+'สตางค์':'ถ้วน');
}
