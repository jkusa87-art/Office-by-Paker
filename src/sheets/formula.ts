// Silnik formuł: tokenizer -> parser -> ewaluator. Przechowujemy formuły w angielskich nazwach
// (jak w XLSX/ODS); polskie nazwy funkcji są tłumaczone przy wpisywaniu.
import { resolveStruct } from './tables';
import { Workbook, type Cell, colIndex, colName, getCell, calendarInput } from './model';
import { formatValue } from './format';
import { fitRegression } from './regression';
import { bessel } from './bessel';
import { convertUnit, euroRate } from './unitConvert';
import { bahtText } from './bahtText';
import { fmtSections } from './formatTokens';

export class Err { constructor(public code: string) {} toString() { return this.code; } }
export type Val = number | string | boolean | null | Err;
const errorNames:Readonly<Record<string,string>>={
  '#NULL!':'#ZERO!', '#DIV/0!':'#DZIEL/0!', '#VALUE!':'#ARG!', '#REF!':'#ADR!',
  '#NAME?':'#NAZWA?', '#NUM!':'#LICZBA!', '#N/A':'#N/D!', '#SPILL!':'#ROZLANIE!', '#CALC!':'#CALC!'
};
export function internalErrorCode(code:string):string|undefined {
  const upper=code.trim().toUpperCase();
  return errorNames[upper]??(Object.values(errorNames).includes(upper)?upper:undefined);
}
export function externalErrorCode(code:string):string {
  const standard=Object.keys(errorNames).find(k=>errorNames[k]===code);
  return standard??(code==='#WARTOŚĆ!'||code==='#BŁĄD!'?'#VALUE!':code);
}

// These built-ins do not accept silently ignored extra arguments or
// missing required arguments. Leave optional arguments of other functions
// (including ROUND compatibility) to their own implementations.
const exactArity: Readonly<Record<string, number>> = {
  IFERROR:2, IFNA:2, NOT:1, FACT:1,
  ISNUMBER:1, ISTEXT:1, ISNONTEXT:1, ISERROR:1, ISERR:1, ISNA:1, ISLOGICAL:1, ISEVEN:1, ISODD:1,
  PI:0, TODAY:0, NOW:0, RAND:0, TRUE:0, FALSE:0, NA:0, RANDBETWEEN:2,
  ABS:1, INT:1, SQRT:1, QUOTIENT:2, MOD:2,
  YEAR:1, MONTH:1, DAY:1, HOUR:1, MINUTE:1, SECOND:1, EDATE:2, EOMONTH:2,
  EXP:1, LN:1, LOG10:1, SIN:1, COS:1, TAN:1, ASIN:1, ACOS:1, ATAN:1, ATAN2:2,
  DEGREES:1, RADIANS:1, SINH:1, COSH:1, TANH:1, ASINH:1, ACOSH:1, ATANH:1,
  COT:1, SEC:1, CSC:1, ACOT:1, SQRTPI:1, EVEN:1, ODD:1,
};

// Correct binary noise at the scale of the value, without adding a fixed
// epsilon that can swallow small nonzero amounts or cross a half boundary.
export function roundDecimal(x: number, digits: number, mode: string): number | Err {
  if (!x) return 0;
  const places = Math.trunc(digits);
  const [mantissa, exponent] = Math.abs(x).toExponential().split('e');
  const power = Number(exponent) + places;
  if (power >= 16) return x;
  const shifted = Number(mantissa + 'e' + power);
  const scaled = power >= 14 || Number.isInteger(shifted) ? shifted : Number(shifted.toPrecision(15));
  const integer = mode === 'ROUNDUP' ? Math.ceil(scaled) || 1
    : mode === 'ROUND' ? Math.round(scaled) : Math.floor(scaled);
  if (!integer) return 0;
  const result = Math.sign(x) * Number(integer + 'e' + (-places));
  return Number.isFinite(result) ? result : new Err('#LICZBA!');
}

// Bounded regularized gamma evaluation: series for the lower tail,
// modified Lentz continued fraction for the upper tail. Never return an
// unconverged approximation. The shape cap is a deliberate resource limit.
function distributionLogGamma(a:number):number {
  const p=[676.5203681218851,-1259.1392167224028,771.3234287776531,
    -176.6150291621406,12.507343278686905,-0.13857109526572012,
    9.984369578019572e-6,1.5056327351493116e-7];
  if(a<0.5)return distributionLogGamma(a+1)-Math.log(a);
  if(a===1||a===2)return 0;
  const z=a-1,t=z+7.5;
  let sum=0.99999999999980993;
  for(let i=0;i<p.length;i++)sum+=p[i]/(z+i+1);
  return 0.5*Math.log(2*Math.PI)+(z+0.5)*Math.log(t)-t+Math.log(sum);
}
function gammaShapeOK(a:number):boolean {return a>=1e-8&&a<=100000;}
function gammaProbability(a:number,x:number,upper:boolean):number|Err {
  if(!gammaShapeOK(a)||x<0||Number.isNaN(x))return new Err('#LICZBA!');
  if(x===0)return upper?1:0;
  if(x===Infinity)return upper?0:1;
  if(a===1)return upper?Math.exp(-x):-Math.expm1(-x);
  const clamp=(v:number)=>Math.min(1,Math.max(0,v));
  if(x<a+1){
    let term=1,sum=1;
    for(let i=1;i<=10000;i++){
      term*=x/(a+i);sum+=term;
      if(term<=sum*2e-15){
        const logP=a*Math.log(x)-x-distributionLogGamma(a+1)+Math.log(sum);
        return clamp(upper?-Math.expm1(Math.min(0,logP)):Math.exp(logP));
      }
    }
  }else{
    const tiny=1e-300,guard=(v:number)=>Math.abs(v)<tiny?(v<0?-tiny:tiny):v;
    let b=x+1-a,c=1/tiny,d=1/guard(b),fraction=d;
    for(let i=1;i<=10000;i++){
      const an=-i*(i-a);b+=2;
      d=1/guard(an*d+b);c=guard(b+an/c);
      const delta=d*c;fraction*=delta;
      if(Math.abs(delta-1)<=2e-15&&fraction>0){
        const logQ=a*Math.log(x)-x-distributionLogGamma(a)+Math.log(fraction);
        return clamp(upper?Math.exp(logQ):-Math.expm1(Math.min(0,logQ)));
      }
    }
  }
  return new Err('#N/D!');
}
function scaledGammaProbability(a:number,x:number,scale:number,upper:boolean):number|Err {
  const ratio=x/scale;
  if(x>0&&ratio<1e-300){
    // x/scale can underflow even though the lower gamma tail is representable
    // for shapes below one. In this range the remaining series terms are negligible.
    const logP=Math.min(0,a*(Math.log(x)-Math.log(scale))-distributionLogGamma(a+1));
    return upper?-Math.expm1(logP):Math.exp(logP);
  }
  return gammaProbability(a,ratio,upper);
}
function gammaDensity(a:number,x:number,scale:number):number|Err {
  if(!gammaShapeOK(a)||x<0||scale<=0)return new Err('#LICZBA!');
  if(x===0)return a===1?finiteResult(1/scale):a>1?0:new Err('#LICZBA!');
  const logRatio=Math.log(x)-Math.log(scale), ratio=x/scale;
  if(ratio===Infinity)return 0;
  return finiteResult(Math.exp((a-1)*logRatio-ratio-distributionLogGamma(a)-Math.log(scale)));
}
function gammaQuantile(a:number,p:number,rightTail=false,scale=1):number|Err {
  if(!gammaShapeOK(a)||p<0||p>1||(rightTail?p===0:p===1)||scale<=0)return new Err('#LICZBA!');
  if(rightTail?p===1:p===0)return 0;
  if(a===1)return finiteResult((rightTail?-Math.log(p):-Math.log1p(-p))*scale);
  // Keep the smaller probability directly, especially in the right tail.
  const upper=rightTail?p<=0.5:p>0.5,target=rightTail?(upper?p:1-p):(upper?1-p:p);
  let hi=Math.max(1,a);
  for(let i=0;i<64;i++){
    const v=gammaProbability(a,hi,upper);if(isErr(v))return v;
    if(upper?v<=target:v>=target)break;
    hi*=2;if(i===63)return new Err('#N/D!');
  }
  // Solve the unit-scale quantile in log coordinates, with a lower
  // bracket large enough to include subnormal unit-scale values whose
  // scaled result is representable. In the tiny-x range the leading
  // series term gives the log probability without materializing x.
  const logScale=Math.log(scale),logTarget=Math.log(target);
  let loLog=Math.min(Math.log(Number.MIN_VALUE),Math.log(Number.MIN_VALUE)-logScale),hiLog=Math.log(hi);
  const evaluate=(logX:number):number|Err=>{
    if(logX < -690){
      const logP=Math.min(0,a*logX-distributionLogGamma(a+1));
      return upper?Math.log(-Math.expm1(logP)):logP;
    }
    const v=gammaProbability(a,Math.exp(logX),upper);
    return isErr(v)?v:Math.log(v);
  };
  const min=evaluate(loLog);if(isErr(min))return min;
  if(upper?min<logTarget:min>logTarget)return new Err('#LICZBA!');
  for(let i=0;i<100;i++){
    const m=(loLog+hiLog)/2,v=evaluate(m);
    if(isErr(v))return v;
    if(Math.abs(v-logTarget)<=1e-9){
      const x=Math.exp(m);
      return finiteResult(x>=2**-1022?x*scale:Math.exp(m+logScale));
    }
    if(upper?v>logTarget:v<logTarget)loLog=m;else hiLog=m;
  }
  return new Err('#N/D!');
}

// Regularized beta tails in log coordinates. Direct evaluation of the
// smaller tail avoids subtracting a probability indistinguishable from one.
function softplus(z:number):number {return Math.max(0,z)+Math.log1p(Math.exp(-Math.abs(z)));}
function betaLog(a:number,b:number):number {return distributionLogGamma(a)+distributionLogGamma(b)-distributionLogGamma(a+b);}
function betaProbability(a:number,b:number,lx:number,ly:number,upper=false):number|Err {
  if(!gammaShapeOK(a)||!gammaShapeOK(b)||Number.isNaN(lx)||Number.isNaN(ly)||lx>0||ly>0)return new Err('#LICZBA!');
  if(lx===-Infinity)return upper?1:0;
  if(ly===-Infinity)return upper?0:1;
  const swap=lx>=Math.log((a+1)/(a+b+2));
  if(swap){[a,b]=[b,a];[lx,ly]=[ly,lx];}
  const x=Math.exp(lx),qab=a+b,qap=a+1,qam=a-1;
  const tiny=1e-300,guard=(v:number)=>Math.abs(v)<tiny?(v<0?-tiny:tiny):v;
  let c=1,d=1/guard(1-qab*x/qap),fraction=d;
  for(let m=1;m<=10000;m++){
    const m2=2*m;
    let aa=m*(b-m)*x/((qam+m2)*(a+m2));
    d=1/guard(1+aa*d);c=guard(1+aa/c);fraction*=d*c;
    aa=-(a+m)*(qab+m)*x/((a+m2)*(qap+m2));
    d=1/guard(1+aa*d);c=guard(1+aa/c);
    const delta=d*c;fraction*=delta;
    if(Math.abs(delta-1)<=2e-15&&fraction>0&&Number.isFinite(fraction)){
      const logP=Math.min(0,a*lx+b*ly-betaLog(a,b)+Math.log(fraction)-Math.log(a));
      return upper!==swap?-Math.expm1(logP):Math.exp(logP);
    }
  }
  return new Err('#N/D!');
}
function betaQuantile(a:number,b:number,p:number):number|Err {
  if(!gammaShapeOK(a)||!gammaShapeOK(b)||p<=0||p>1)return new Err('#LICZBA!');
  if(p===1)return Infinity;
  const upper=p>0.5,target=upper?1-p:p;
  let lo=-1500,hi=1500;
  for(let i=0;i<100;i++){
    const z=(lo+hi)/2,v=betaProbability(a,b,-softplus(-z),-softplus(z),upper);
    if(isErr(v))return v;
    if(Math.abs(v-target)<=target*1e-9)return z;
    if(upper?v>target:v<target)lo=z;else hi=z;
  }
  return new Err('#N/D!');
}

// Sample statistics on a shared scale; avoids overflow in squared deviations.
function scaledSample(values:number[],scale:number,origin=0):{mean:number;variance:number}{
  let mean=0,m2=0,n=0;
  // Work relative to the first value where possible, to retain small differences.
  const first=values[0];
  for(const raw of values){
    const diff=raw-first, v=Number.isFinite(diff)?diff/scale:raw/scale-first/scale;
    const d=v-mean;mean+=d/++n;m2+=d*(v-mean);
  }
  const offset=first-origin;
  return {mean:mean+(Number.isFinite(offset)?offset/scale:first/scale-origin/scale),variance:Math.max(0,m2/(n-1))};
}
function sampleScale(values:number[]):number {
  return values.reduce((m,v)=>Math.max(m,Math.abs(v)),0)||1;
}

// Lower normal tail for nonnegative z. A central series avoids cancellation
// near zero; the continued fraction evaluates the small tail directly.
function normalTail(z:number):number {
  if(z===Infinity)return 0;
  if(z<1){
    let term=z,sum=z;
    for(let k=3;k<101;k+=2){
      term*=z*z/k;
      const next=sum+term;
      if(next===sum)break;
      sum=next;
    }
    return 0.5-Math.exp(-z*z/2)*sum/Math.sqrt(2*Math.PI);
  }
  let fraction=0;
  for(let k=256;k>=1;k--)fraction=k/(z+fraction);
  return Math.exp(-z*z/2-Math.log(2*Math.PI)/2-Math.log(z+fraction));
}
// Odd error function; avoid cancellation for small x and preserve the
// complementary tail for large positive x.
function erfValue(x:number):number {
  if(Math.abs(x)<0.5){
    let term=x,sum=x;
    for(let k=1;k<80;k++){
      term*=-x*x/k;
      const next=sum+term/(2*k+1);
      if(next===sum)break;
      sum=next;
    }
    return 2*sum/Math.sqrt(Math.PI);
  }
  return Math.sign(x)*(1-2*normalTail(Math.abs(x)*Math.SQRT2));
}
function erfcValue(x:number):number {
  const tail=2*normalTail(Math.abs(x)*Math.SQRT2);
  return x<0?2-tail:tail;
}
function normalQuantile(p:number):number {
  if(p===0.5)return 0;
  const target=p<0.5?p:1-p;
  let lo=0,hi=40;
  for(let i=0;i<80;i++){
    const mid=(lo+hi)/2;
    if(normalTail(mid)>target)lo=mid;else hi=mid;
  }
  return (p<0.5?-1:1)*(lo+hi)/2;
}

export class Lambda { constructor(public params: string[], public body: Node) {} }
// An omitted LAMBDA parameter is distinct from a genuinely empty cell.
const omittedParameter=new Err('#ARG!');
export const isErr = (v: unknown): v is Err => v instanceof Err;
const finiteResult = (v: number): number | Err => Number.isFinite(v) ? v : new Err('#LICZBA!');
function stableSum(xs:number[],divisor=1):number {
  const compensated=(scale:number)=>{
    let sum=0,adjust=0;
    for(const v of xs){
      const x=v/scale,next=sum+x;
      if(!Number.isFinite(next))return NaN;
      adjust+=Math.abs(sum)>=Math.abs(x)?(sum-next)+x:(x-next)+sum;
      sum=next;
    }
    return (sum+adjust)/divisor;
  };
  const direct=compensated(1);
  if(Number.isFinite(direct))return direct;
  // A normalizing scale can erase the entire remaining result after large
  // opposite-signed terms cancel. Use exact binary64 units on overflow only.
  if(Number.isSafeInteger(divisor)&&divisor>0&&xs.every(Number.isFinite)){
    const view=new DataView(new ArrayBuffer(8));let total=0n;
    for(const x of xs)total+=binary64Integer(x,view);
    if(!total)return 0;
    const negative=total<0,absolute=negative?-total:total,d=BigInt(divisor);
    const length=(absolute/d).toString(2).length,shift=Math.max(0,length-53);
    const unit=d<<BigInt(shift),rem=absolute%unit;
    let leading=absolute/unit;
    if(rem*2n>unit||(rem*2n===unit&&(leading&1n)!==0n))leading++;
    const value=Number(leading)*2**(shift-1074);
    return negative?-value:value;
  }
  const scale=xs.reduce((m,v)=>Math.max(m,Math.abs(v)),0);
  return scale?compensated(scale)*scale:0;
}
function scaledRatio(factor:number,numerator:number,denominator:number):number {
  if(!factor||!numerator)return 0;
  const abs=Math.abs(factor);
  const power=(v:number)=>Math.min(1023,Math.floor(Math.log2(v)));
  const f=power(abs),n=power(numerator),d=power(denominator);
  let e=f+n-d,m=(abs/2**f)*(numerator/2**n)/(denominator/2**d);
  while(m>=2){m/=2;e++;}
  while(m<1){m*=2;e--;}
  return Math.sign(factor)*(e< -1022?m*2**(e+1074)*Number.MIN_VALUE:m*2**e);
}
function stableProduct(values:number[],divisors:number[]=[]):number {
  let mantissa=1,exponent=0,sign=1;
  for(const v of values){
    if(!v)return 0;
    if(v<0)sign=-sign;
    const abs=Math.abs(v),power=Math.min(1023,Math.floor(Math.log2(abs)));
    mantissa*=abs/2**power;exponent+=power;
    if(mantissa>=2){mantissa/=2;exponent++;}
    // log2 can round up immediately below a power of two.
    if(mantissa<1){mantissa*=2;exponent--;}
  }
  for(const v of divisors){
    if(v===0)return NaN;
    if(v<0)sign=-sign;
    const abs=Math.abs(v),power=Math.min(1023,Math.floor(Math.log2(abs)));
    mantissa/=abs/2**power;exponent-=power;
    if(mantissa<1){mantissa*=2;exponent--;}
    if(mantissa>=2){mantissa/=2;exponent++;}
  }
  const absolute=exponent< -1022?mantissa*2**(exponent+1074)*Number.MIN_VALUE:mantissa*2**exponent;
  return sign*absolute;
}
// Exact integer representation in units of 2^-1074, for exceptional products.
function binary64Integer(n:number,view:DataView):bigint {
  view.setFloat64(0,n);
  const bits=view.getBigUint64(0),exp=Number((bits>>52n)&2047n),fraction=bits&((1n<<52n)-1n);
  const absolute=exp===0?fraction:((1n<<52n)|fraction)<<BigInt(exp-1);
  return bits>>63n?-absolute:absolute;
}
function roundProductInteger(total:bigint):number {
  if(!total)return 0;
  const negative=total<0,absolute=negative?-total:total;
  const length=absolute.toString(2).length;
  // Products are in units of 2^-2148. Round to the binary64
  // significand, retaining the subnormal grid and ties-to-even.
  const shift=Math.max(1074,length-53),unit=1n<<BigInt(shift);
  let leading=absolute>>BigInt(shift);const remainder=absolute%unit,half=unit>>1n;
  if(remainder>half||(remainder===half&&(leading&1n)!==0n))leading++;
  const result=Number(leading)*2**(shift-2148);
  return negative?-result:result;
}
// Paired sums of squares must not discard a representable result when an
// individual square overflows/underflows. Use exact units only on exception.
function pairedSquareSum(xs:number[],ys:number[],name:string):number {
  const terms:number[]=[];let exceptional=false;
  for(let i=0;i<xs.length;i++){
    const x=xs[i],y=ys[i];
    const zero=name==='SUMXMY2'?y===x:name==='SUMX2MY2'?Math.abs(y)===Math.abs(x):!y&&!x;
    const t=zero?0:name==='SUMXMY2'?(y-x)**2:name==='SUMX2MY2'?(y-x)*(y+x):y*y+x*x;
    if(!Number.isFinite(t)||(!zero&&Math.abs(t)<2**-1022))exceptional=true;
    terms.push(t);
  }
  if(!exceptional)return stableSum(terms);
  const view=new DataView(new ArrayBuffer(8));
  let total=0n;
  for(let i=0;i<xs.length;i++){
    const x=binary64Integer(xs[i],view),y=binary64Integer(ys[i],view);
    total+=name==='SUMXMY2'?(y-x)*(y-x):name==='SUMX2MY2'?(y-x)*(y+x):y*y+x*x;
  }
  return roundProductInteger(total);
}
// Regular coupon schedule anchored to maturity. Compute the month offset
// directly, so February cannot permanently change a later 29th/30th/31st.
interface CouponPeriod {
  previous:number; next:number; count:number; frequency:number;
  elapsed:number; length:number; remaining:number;
}
function couponPeriod(settlement:number,maturity:number,frequency:number,basis:number):CouponPeriod|Err {
  frequency=Math.trunc(frequency);basis=Math.trunc(basis);
  if(![1,2,4].includes(frequency)||basis<0||basis>4||settlement>=maturity)return new Err('#LICZBA!');
  const date=(serial:number)=>new Date((serial-25569)*86400000);
  const a=date(settlement),m=date(maturity),step=12/frequency;
  const month=m.getUTCFullYear()*12+m.getUTCMonth(),day=m.getUTCDate();
  const lastDay=(y:number,mon:number)=>new Date(Date.UTC(y,mon+1,0)).getUTCDate();
  const eom=day===lastDay(m.getUTCFullYear(),m.getUTCMonth());
  const at=(back:number)=>{
    const target=month-back*step,y=Math.floor(target/12),mon=target-y*12;
    const days=lastDay(y,mon),d=eom?days:Math.min(day,days);
    return Math.round(Date.UTC(y,mon,d)/86400000+25569);
  };
  let count=Math.floor((month-(a.getUTCFullYear()*12+a.getUTCMonth()))/step);
  if(at(count)>settlement)count++;
  // Dates exactly on a coupon belong to the following period.
  const previous=Math.max(0,at(count)),next=at(count-1);
  if(count<1||previous>settlement||next<=settlement)return new Err('#LICZBA!');
  const days=(start:number,end:number)=>{
    if(basis!==0&&basis!==4)return end-start;
    const p=date(start),q=date(end),py=p.getUTCFullYear(),pm=p.getUTCMonth(),qy=q.getUTCFullYear(),qm=q.getUTCMonth();
    const px=p.getUTCDate(),qx=q.getUTCDate();
    // The coupon US convention treats month-end February like day 30.
    // The European convention adjusts day 31, but not February's last day.
    const d1=basis===0&&pm===1&&px===lastDay(py,pm)?30:Math.min(px,30);
    const d2=basis===0&&qm===1&&qx===lastDay(qy,qm)?30:Math.min(qx,30);
    return (qy-py)*360+(qm-pm)*30+d2-d1;
  };
  const elapsed=days(previous,settlement);
  const length=basis===1?next-previous:(basis===3?365:360)/frequency;
  // Published COUPDAYSNC uses the forward calendar span on actual bases.
  // PRICE/DURATION use the declared period length less accrued days instead.
  const remaining=basis===0?days(previous,next)-elapsed:days(settlement,next);
  return {previous,next,count,frequency,elapsed,length,remaining};
}
// Sum accrued fractions of quasi-coupons anchored to a known interest date.
function quasiCouponUnits(start:number,end:number,anchor:number,frequency:number,basis:number):number|Err {
  if(start>end||![1,2,4].includes(frequency)||basis<0||basis>4)return new Err('#LICZBA!');
  if(start===end)return 0;
  const date=(v:number)=>new Date((v-25569)*86400000);
  const root=date(anchor),first=date(start),step=12/frequency;
  const rootMonth=root.getUTCFullYear()*12+root.getUTCMonth(),day=root.getUTCDate();
  const lastDay=(y:number,m:number)=>new Date(Date.UTC(y,m+1,0)).getUTCDate();
  const eom=day===lastDay(root.getUTCFullYear(),root.getUTCMonth());
  const at=(k:number)=>{
    const target=rootMonth+k*step,y=Math.floor(target/12),m=target-y*12,days=lastDay(y,m);
    return Math.round(Date.UTC(y,m,eom?days:Math.min(day,days))/86400000+25569);
  };
  const measure=(a:number,b:number)=>{
    if(basis!==0&&basis!==4)return b-a;
    const p=date(a),q=date(b),py=p.getUTCFullYear(),pm=p.getUTCMonth(),qy=q.getUTCFullYear(),qm=q.getUTCMonth();
    const d=(v:Date,y:number,m:number)=>basis===0&&m===1&&v.getUTCDate()===lastDay(y,m)?30:Math.min(v.getUTCDate(),30);
    return (qy-py)*360+(qm-pm)*30+d(q,qy,qm)-d(p,py,pm);
  };
  let k=Math.floor((first.getUTCFullYear()*12+first.getUTCMonth()-rootMonth)/step);
  if(at(k)>start)k--;
  const fractions:number[]=[];
  for(let i=0;i<40000;i++,k++){
    const lo=at(k),hi=at(k+1);
    if(hi<=lo||lo>start&&i===0)return new Err('#LICZBA!');
    const portionStart=Math.max(lo,start),portionEnd=Math.min(hi,end);
    const length=basis===1?hi-lo:(basis===3?365:360)/frequency;
    if(portionEnd>portionStart)fractions.push(measure(portionStart,portionEnd)/length);
    if(hi>=end)return finiteResult(stableSum(fractions));
  }
  return new Err('#LICZBA!');
}
// Discounted geometric coupon stream in log coordinates, preserving tiny
// yields and preventing long-dated bonds from overflowing during YIELD.
function couponLogSum(x:number,count:number):number {
  if(x===0)return Math.log(count);
  const t=-Math.abs(x);
  return Math.log(-Math.expm1(t*count))-Math.log(-Math.expm1(t))+(x<0?-x*(count-1):0);
}
function logAdd(a:number,b:number):number {
  const high=Math.max(a,b);
  return high===-Infinity?high:high+Math.log1p(Math.exp(Math.min(a,b)-high));
}
function bondDirtyLog(period:CouponPeriod,coupon:number,redemption:number,logDiscount:number):number {
  const offset=(period.length-period.elapsed)/period.length;
  const principal=Math.log(redemption)-(offset+period.count-1)*logDiscount;
  return coupon===0?principal:logAdd(principal,Math.log(coupon)-offset*logDiscount+couponLogSum(logDiscount,period.count));
}
function bondPrice(period:CouponPeriod,coupon:number,redemption:number,yieldRate:number):number|Err {
  const offset=(period.length-period.elapsed)/period.length,interest=coupon*period.elapsed/period.length;
  if(period.count===1){
    const denominator=1+yieldRate/period.frequency*offset;
    return denominator>0?finiteResult(redemption/denominator+coupon/denominator-interest):new Err('#LICZBA!');
  }
  if(yieldRate===0)return finiteResult(stableSum([redemption,coupon*(period.count-period.elapsed/period.length)]));
  const logDiscount=Math.log1p(yieldRate/period.frequency);
  return finiteResult(Math.exp(bondDirtyLog(period,coupon,redemption,logDiscount))-interest);
}
function bondYield(period:CouponPeriod,coupon:number,redemption:number,price:number):number|Err {
  const offset=(period.length-period.elapsed)/period.length,interest=coupon*period.elapsed/period.length;
  const target=price+interest;
  if(!Number.isFinite(target)||target<=0)return new Err('#LICZBA!');
  if(period.count===1){
    if(offset===0)return new Err('#DZIEL/0!');
    return finiteResult((redemption/target+coupon/target-1)/offset*period.frequency);
  }
  const logTarget=Math.log(target);
  const fn=(x:number)=>bondDirtyLog(period,coupon,redemption,x)-logTarget;
  const center=fn(0);
  if(Math.abs(center)<=1e-14)return 0;
  // Locate the root on either side of zero. The variable is log(1+y/f),
  // so even a negative yield never crosses the discount base's singularity.
  let lo=0,hi=0;
  if(center>0){
    for(let i=0;i<32;i++){
      hi=Math.min(709,0.01*2**i);
      if(fn(hi)<=0)break;
      if(hi===709)return new Err('#LICZBA!');
    }
    if(fn(hi)>0)return new Err('#LICZBA!');
  }else{
    for(let i=0;i<32;i++){
      lo=Math.max(-36, -0.01*2**i);
      if(fn(lo)>=0)break;
      if(lo===-36)return new Err('#LICZBA!');
    }
    if(fn(lo)<0)return new Err('#LICZBA!');
  }
  for(let i=0;i<100;i++){
    const mid=lo+(hi-lo)/2,residual=fn(mid);
    if(Math.abs(residual)<=1e-12)return finiteResult(Math.expm1(mid)*period.frequency);
    if(mid===lo||mid===hi)break;
    if(residual>0)lo=mid;else hi=mid;
  }
  return new Err('#LICZBA!');
}
function bondDuration(period:CouponPeriod,coupon:number,yieldRate:number):number|Err {
  const offset=(period.length-period.elapsed)/period.length,last=offset+period.count-1;
  if(!coupon)return last/period.frequency;
  const logDiscount=Math.log1p(yieldRate/period.frequency),logCoupon=Math.log(coupon);
  // Center the discounted weights to avoid underflow when one cash stream
  // is negligible compared with the other; use at most one pass over coupons.
  const principalLog=Math.log(100)-last*logDiscount;
  const peak=Math.max(logCoupon-offset*logDiscount,principalLog);
  let weight=Math.exp(principalLog-peak),weighted=last*weight;
  for(let i=0;i<period.count;i++){
    const time=offset+i,w=Math.exp(logCoupon-time*logDiscount-peak);
    weight+=w;weighted+=time*w;
  }
  return finiteResult(weighted/weight/period.frequency);
}
// Apply percentage scaling to the decimal exponent before converting to
// double. Otherwise a finite result may overflow/underflow in an intermediate
// conversion (e.g. 1e310% or 1e308 followed by many percent marks).
function decimalPercent(text:string, percents:number):number {
  if(!percents)return Number(text);
  const [mantissa,exponent='0']=text.split(/[eE]/);
  const power=Number(exponent)-2*percents;
  return Number.isFinite(power)&&Math.abs(power)<1e21?Number(mantissa+'e'+power):Number(text);
}

type ComplexValue={re:number;im:number;suffix:'i'|'j'};
function parseComplex(v:Val):ComplexValue|Err {
  if(isErr(v))return v;
  if(v===null)return {re:0,im:0,suffix:'i'};
  if(typeof v==='number')return Number.isFinite(v)?{re:v,im:0,suffix:'i'}:new Err('#LICZBA!');
  if(typeof v!=='string')return new Err('#ARG!');
  const t=v.trim();
  if(!t||t.length>1024)return new Err('#LICZBA!');
  const decimal='(?:\\d+(?:\\.\\d*)?|\\.\\d+)(?:[eE][+-]?\\d+)?';
  const real=new RegExp('^[+-]?'+decimal+'$');
  const checked=(re:number,im:number,suffix:'i'|'j'):ComplexValue|Err=>
    Number.isFinite(re)&&Number.isFinite(im)?{re:re||0,im:im||0,suffix}:new Err('#LICZBA!');
  if(real.test(t))return checked(Number(t),0,'i');
  const suffix=t.endsWith('j')?'j':t.endsWith('i')?'i':null;
  if(!suffix)return new Err(/[IJ]$/.test(t)?'#ARG!':'#LICZBA!');
  const body=t.slice(0,-1);
  const both=new RegExp('^([+-]?'+decimal+')([+-])('+decimal+')?$').exec(body);
  if(both)return checked(Number(both[1]),(both[2]==='-'?-1:1)*Number(both[3]??1),suffix);
  const imag=new RegExp('^([+-]?)('+decimal+')?$').exec(body);
  if(imag)return checked(0,(imag[1]==='-'?-1:1)*Number(imag[2]??1),suffix);
  return new Err('#LICZBA!');
}
function complexText(re:number,im:number,suffix:'i'|'j'):string|Err {
  if(!Number.isFinite(re)||!Number.isFinite(im))return new Err('#LICZBA!');
  if(!im)return String(re||0);
  return (re?String(re):'')+(im<0?'-':re?'+':'')+(Math.abs(im)===1?'':String(Math.abs(im)))+suffix;
}

const PL: Record<string, string> = {
  'SUMY.CZĘŚCIOWE':'SUBTOTAL', 'AGREGUJ':'AGGREGATE',
  'WYSZUKAJ':'LOOKUP', 'PROCENT':'PERCENTOF', 'KOMÓRKA':'CELL', 'BAT.TEKST':'BAHTTEXT',
  'REGLINP':'LINEST', 'REGEXPP':'LOGEST', 'REGLINW':'TREND', 'REGEXPW':'GROWTH', 'WZROST':'GROWTH',
  'BESSEL.J':'BESSELJ', 'BESSEL.I':'BESSELI', 'BESSEL.K':'BESSELK', 'BESSEL.Y':'BESSELY', 'KONWERTUJ':'CONVERT', '_XLL.EUROCONVERT':'EUROCONVERT',
  'ROZKŁAD.LIN.GAMMA':'GAMMALN',
  'DATA.WARTOŚĆ':'DATEVALUE', 'CZAS.WARTOŚĆ':'TIMEVALUE',
  'KWOTA': 'DOLLAR', 'ADRES': 'ADDRESS', 'ADR.POŚR': 'INDIRECT', 'PRZESUNIĘCIE': 'OFFSET', 'RZYMSKIE': 'ROMAN', 'ARABSKIE': 'ARABIC', 'ZAOKR.DO.TEKSTU': 'FIXED',
  'ROZKŁ.LOG':'LOGNORM.DIST', 'ROZKŁAD.LOG':'LOGNORMDIST', 'UFNOŚĆ.NORM':'CONFIDENCE.NORM', 'UFNOŚĆ.T':'CONFIDENCE.T', 'UFNOŚĆ':'CONFIDENCE',
  'WYBIERZ.KOLUMNY': 'CHOOSECOLS', 'WYBIERZ.WIERSZE': 'CHOOSEROWS', 'X.DOPASUJ': 'XMATCH', 'WARTOŚĆ.NA.TEKST': 'VALUETOTEXT', 'TEKST.PRZED': 'TEXTBEFORE', 'TEKST.PO': 'TEXTAFTER', 'PODZIEL.TEKST': 'TEXTSPLIT', 'SORTUJ.WEDŁUG': 'SORTBY',
  'TYP': 'TYPE', 'NR.BŁĘDU': 'ERROR.TYPE', 'KOMBINACJE': 'COMBIN', 'SILNIA.DWUKR': 'FACTDOUBLE',
  'SUMA': 'SUM', 'ŚREDNIA': 'AVERAGE', 'ILE.LICZB': 'COUNT', 'ILE.NIEPUSTYCH': 'COUNTA', 'JEŻELI': 'IF',
  'JEŻELI.BŁĄD': 'IFERROR', 'ZAOKR': 'ROUND', 'PIERWIASTEK': 'SQRT', 'DŁ': 'LEN', 'LITERY.WIELKIE': 'UPPER',
  'LITERY.MAŁE': 'LOWER', 'DZIŚ': 'TODAY', 'TERAZ': 'NOW', 'LUB': 'OR', 'ORAZ': 'AND', 'NIE': 'NOT',
  'SUMA.JEŻELI': 'SUMIF', 'ILE.JEŻELI': 'COUNTIF', 'ZŁĄCZ.TEKSTY': 'CONCATENATE', 'MEDIANA': 'MEDIAN', 'FILTRUJ': 'FILTER', 'SORTUJ': 'SORT', 'UNIKATOWE': 'UNIQUE', 'SEKWENCJA': 'SEQUENCE',
  'WYSZUKAJ.PIONOWO': 'VLOOKUP', 'LEWY': 'LEFT', 'PRAWY': 'RIGHT', 'FRAGMENT.TEKSTU': 'MID',
  'TRANSPONUJ': 'TRANSPOSE', 'DNI.ROBOCZE': 'NETWORKDAYS', 'DZIEŃ.ROBOCZY': 'WORKDAY',
  'ŚREDNIA.GEOMETRYCZNA': 'GEOMEAN', 'ŚREDNIA.HARMONICZNA': 'HARMEAN',
  'OCZYŚĆ': 'CLEAN', 'ILORAZ': 'QUOTIENT', 'USUŃ.ZBĘDNE.ODSTĘPY': 'TRIM', 'MOD': 'MOD', 'ZAOKR.W.GÓRĘ': 'ROUNDUP', 'ZAOKR.W.DÓŁ': 'ROUNDDOWN',
  'SUMA.ILOCZYNÓW': 'SUMPRODUCT', 'SUMA.WARUNKÓW': 'SUMIFS', 'ILE.WARUNKÓW': 'COUNTIFS', 'ŚREDNIA.WARUNKÓW': 'AVERAGEIFS', 'ŚREDNIA.JEŻELI': 'AVERAGEIF',
  'WYSZUKAJ.POZIOMO': 'HLOOKUP', 'INDEKS': 'INDEX', 'PODAJ.POZYCJĘ': 'MATCH', 'WYBIERZ': 'CHOOSE', 'WARUNKI': 'IFS', 'PRZEŁĄCZ': 'SWITCH', 'JEŻELI.ND': 'IFNA',
  'TEKST': 'TEXT', 'WARTOŚĆ': 'VALUE', 'ZNAJDŹ': 'FIND', 'SZUKAJ.TEKSTU': 'SEARCH', 'PODSTAW': 'SUBSTITUTE', 'ZASTĄP': 'REPLACE', 'POWT': 'REPT',
  'Z.WIELKIEJ.LITERY': 'PROPER', 'PORÓWNAJ': 'EXACT', 'POŁĄCZ.TEKSTY': 'TEXTJOIN', 'ZNAK': 'CHAR', 'KOD': 'CODE', 'ZŁĄCZ.TEKST': 'CONCAT',
  'CZY.LICZBA': 'ISNUMBER', 'CZY.TEKST': 'ISTEXT', 'CZY.PUSTA': 'ISBLANK', 'FORMUŁA.TEKST': 'FORMULATEXT', 'HIPERŁĄCZE': 'HYPERLINK', 'CZĘSTOŚĆ': 'FREQUENCY', 'CZY.BŁĄD': 'ISERROR', 'CZY.BRAK': 'ISNA', 'CZY.LOGICZNA': 'ISLOGICAL', 'CZY.PARZYSTE': 'ISEVEN', 'CZY.NIEPARZYSTE': 'ISODD',
  'NAJWIĘKSZY': 'LARGE', 'NAJMNIEJSZY': 'SMALL', 'POZYCJA': 'RANK', 'ODCH.STANDARD': 'STDEV', 'ODCH.STANDARDOWE': 'STDEV', 'WARIANCJA': 'VAR', 'ILOCZYN': 'PRODUCT', 'SUMA.KWADRATÓW': 'SUMSQ',
  'WYST.NAJCZĘŚCIEJ': 'MODE', 'PERCENTYL': 'PERCENTILE', 'KWARTYL': 'QUARTILE', 'WSP.KORELACJI': 'CORREL', 'NACHYLENIE': 'SLOPE', 'ODCIĘTA': 'INTERCEPT',
  'LOS': 'RAND', 'LOS.ZAKR': 'RANDBETWEEN', 'DATA': 'DATE', 'ROK': 'YEAR', 'MIESIĄC': 'MONTH', 'DZIEŃ': 'DAY', 'DZIEŃ.TYG': 'WEEKDAY', 'NR.SER.DATY': 'EDATE', 'EOMONTH': 'EOMONTH', 'DNI': 'DAYS',
  'DATA.RÓŻNICA': 'DATEDIF', 'GODZINA': 'HOUR', 'MINUTA': 'MINUTE', 'SEKUNDA': 'SECOND', 'CZAS': 'TIME', 'WIERSZ': 'ROW', 'NR.KOLUMNY': 'COLUMN', 'ILE.WIERSZY': 'ROWS', 'ILE.KOLUMN': 'COLUMNS',
  'ZNAK.LICZBY': 'SIGN', 'LICZBA.CAŁK': 'TRUNC', 'SILNIA': 'FACT', 'NWD': 'GCD', 'NWW': 'LCM', 'ZAOKR.DO.WIELOKR': 'MROUND', 'PARZYSTE': 'EVEN', 'NIEPARZYSTE': 'ODD', 'STOPNIE': 'DEGREES', 'RADIANY': 'RADIANS',
  'ARCSIN': 'ASIN', 'ARCCOS': 'ACOS', 'ARCTG': 'ATAN', 'TG': 'TAN', 'PRAWDA': 'TRUE', 'FAŁSZ': 'FALSE', 'XLOOKUP': 'XLOOKUP', 'WYSZUKAJ.X': 'XLOOKUP', 'MAKS.WARUNKÓW': 'MAXIFS', 'MIN.WARUNKÓW': 'MINIFS',
  'MIN': 'MIN', 'MAX': 'MAX', 'ZAOKR.W.GÓRĘ.DO.WIELOKR': 'CEILING', 'ZAOKR.W.DÓŁ.DO.WIELOKR': 'FLOOR', 'STDEV.S': 'STDEV', 'STDEV.P': 'STDEVP', 'VAR.S': 'VAR', 'VAR.P': 'VARP',
  'RANK.EQ': 'RANK', 'MODE.SNGL': 'MODE', 'PERCENTILE.INC': 'PERCENTILE', 'QUARTILE.INC': 'QUARTILE', 'COVARIANCE.P': 'COVAR', 'FORECAST.LINEAR': 'FORECAST',
  'STOPA.DYSK': 'DISC', 'CENA.DYSK': 'PRICEDISC', 'RENT.DYSK': 'YIELDDISC', 'RENT.WYKUP':'YIELDMAT', 'AMORT.LIN':'AMORLINC',
  'WYPŁ.DNI.OD.POCZ':'COUPDAYBS', 'WYPŁ.DNI':'COUPDAYS', 'WYPŁ.DNI.NAST':'COUPDAYSNC',
  'WYPŁ.DATA.NAST':'COUPNCD', 'WYPŁ.DATA.POPRZ':'COUPPCD', 'WYPŁ.LICZBA':'COUPNUM',
  'CENA':'PRICE', 'RENTOWNOŚĆ':'YIELD', 'ROCZ.PRZYCH':'DURATION', 'ROCZ.PRZYCH.M':'MDURATION',
  'DURATION_ADD':'DURATION',
  'CAŁKOWITA': 'INT', 'POTĘGA': 'POWER', 'ILE.PUSTYCH': 'COUNTBLANK', 'ZMIENNA': 'LET', 'MAPUJ': 'MAP', 'REDUKUJ': 'REDUCE', 'SKANUJ': 'SCAN', 'PRZEZWIERSZ': 'BYROW', 'PRZEZKOL': 'BYCOL', 'TWÓRZTABLICĘ': 'MAKEARRAY',
};

// ---------------- tokenizer ----------------
type Tok = { t: 'struct' | 'badref' | 'error' | 'num' | 'str' | 'ref' | 'id' | 'op' | 'sep' | 'lp' | 'rp' | 'lb' | 'rb'; v: string };
// Odwołanie strukturalne do tabeli: Tab1[Razem], Tab1[[#This Row],[Ile]], [@Ile]. Obliczenia zamieniają je wcześniej na adresy.
const GROUP = String.raw`\[(?:'.|[^\[\]']|\[(?:'.|[^\[\]'])*\])*\]`;
const STRUCT = String.raw`(?:[\p{L}_\\][\p{L}\p{N}_.\\]*${GROUP}|(?!\[[^\[\]]*\][^,;()+*/&=<>]*!)${GROUP})`;
const STRUCT_AT = new RegExp('^' + STRUCT, 'u');
function tokenize(src: string): Tok[] {
  const out: Tok[] = [];
  let i = 0;
  while (i < src.length) {
    const ch = src[i];
    if (/\s/.test(ch)) { i++; continue; }
    if (ch === '"') {
      let j = i + 1, s = '';
      while (j < src.length) {
        if (src[j] === '"') { if (src[j + 1] === '"') { s += '"'; j += 2; continue; } break; }
        s += src[j++];
      }
      if (j >= src.length) throw new Err('#BŁĄD!');
      out.push({ t: 'str', v: s }); i = j + 1; continue;
    }
    const rest = src.slice(i);
    const bad = /^#(?:REF|ADR)!/i.exec(rest);
    if (bad) { out.push({t:'badref',v:'#REF!'}); i += bad[0].length; continue; }
    const error=/^#(?:NULL!|ZERO!|DIV\/0!|DZIEL\/0!|VALUE!|ARG!|WARTOŚĆ!|NAME\?|NAZWA\?|NUM!|LICZBA!|N\/D!|N\/A|SPILL!|ROZLANIE!|CALC!)/iu.exec(rest);
    if(error){out.push({t:'error',v:error[0].toUpperCase()});i+=error[0].length;continue;}
    let m = /^(\d+([.]\d*)?|[.]\d+)([eE][+-]?\d+)?/.exec(rest);
    if (m) { out.push({ t: 'num', v: m[0] }); i += m[0].length; continue; }
    m = STRUCT_AT.exec(rest);
    if (m) { out.push({ t: 'struct', v: m[0] }); i += m[0].length; continue; }
    // referencja (opcjonalnie z arkuszem) lub zakres
    m = /^((?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?\$?[A-Za-z]{1,3}\$?\d+(:\$?[A-Za-z]{1,3}\$?\d+)?(?![\p{L}\p{N}_.(])/u.exec(rest);
    if (m) { out.push({ t: 'ref', v: m[0] }); i += m[0].length; continue; }
    m = /^[\p{L}_][\p{L}\p{N}_.]*/u.exec(rest);
    if (m) { out.push({ t: 'id', v: m[0] }); i += m[0].length; continue; }
    m = /^(<>|<=|>=|[-+*/^&=<>%])/.exec(rest);
    if (m) { out.push({ t: 'op', v: m[0] }); i += m[0].length; continue; }
    if (ch === '(') { out.push({ t: 'lp', v: ch }); i++; continue; }
    if (ch === ')') { out.push({ t: 'rp', v: ch }); i++; continue; }
    if (ch === '{') { out.push({t:'lb',v:ch}); i++; continue; }
    if (ch === '}') { out.push({t:'rb',v:ch}); i++; continue; }
    if (ch === ',' || ch === ';') { out.push({ t: 'sep', v: ch }); i++; continue; }
    throw new Err('#NAZWA?');
  }
  return out;
}

// ---------------- parser ----------------
export type Node =
  | { t: 'badref' } | { t: 'omitted' } | { t:'error'; code:string }
  | {t:'array';rows:Val[][]}
  | { t: 'num'; v: number } | { t: 'str'; v: string } | { t: 'bool'; v: boolean }
  | { t: 'ref'; sheet?: string; r: number; c: number }
  | { t: 'range'; sheet?: string; r1: number; c1: number; r2: number; c2: number }
  | { t: 'bin'; op: string; a: Node; b: Node } | { t: 'un'; op: string; a: Node }
  | { t: 'pct'; a: Node } | { t: 'fn'; name: string; args: Node[] } | { t: 'name'; name: string };


export function sheetPrefix(name?:string):string {
  if (!name) return '';
  return /^[\p{L}_][\p{L}\p{N}_]*$/u.test(name) ? name+'!' : "'"+name.replace(/'/g,"''")+"'!";
}

export function invalidateSheet(src:string, name:string):string {
  return mapRefs(src,(sheet,_c,_r,_c2,_r2,raw)=>
    sheet?.toLowerCase()===name.toLowerCase() ? '#REF!' : raw);
}

export function renameReferences(src:string, oldName:string, newName:string):string {
  return src.replace(/"(?:[^"]|"")*"|('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!/gu,
    (match, token:string|undefined, offset:number)=>{
      if (!token || (offset && /[\p{L}\p{N}_.\]]/u.test(src[offset-1]))) return match;
      const name=token.replace(/^'|'$/g,'').replace(/''/g,"'");
      return name.toLowerCase()===oldName.toLowerCase() ? sheetPrefix(newName) : match;
    });
}

function parseRef(v: string): Node {
  let sheet: string | undefined;
  const bang = v.lastIndexOf('!');
  if (bang >= 0) { sheet = v.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'"); v = v.slice(bang + 1); }
  const one = (s: string) => { const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(s)!; return { c: colIndex(m[1]), r: parseInt(m[2], 10) - 1 }; };
  const valid = ({r,c}: {r:number;c:number}) => Number.isInteger(r) && r >= 0 && r < 1048576 && Number.isInteger(c) && c >= 0 && c < 16384;
  if (v.includes(':')) {
    const [a, b] = v.split(':').map(one);
    if (!valid(a) || !valid(b)) return { t: 'badref' };
    return { t: 'range', sheet, r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c) };
  }
  const a = one(v);
  return valid(a) ? { t: 'ref', sheet, r: a.r, c: a.c } : { t: 'badref' };
}

export function parseFormula(src: string): Node {
  const toks = tokenize(src);
  let p = 0;
  const lambdaNames=new Set<string>();
  const peek = () => toks[p];
  const next = () => toks[p++];
  const prec: Record<string, number> = { '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5 };
  function primary(): Node {
    const tk = next();
    if (!tk) throw new Err('#BŁĄD!');
    switch (tk.t) {
      case 'num': return { t: 'num', v: parseFloat(tk.v) };
      case 'str': return { t: 'str', v: tk.v };
      case 'badref': return {t:'badref'};
      case 'struct': throw new Err('#NAZWA?');
      case 'error':return {t:'error',code:errorNames[tk.v]??(tk.v==='#WARTOŚĆ!'?'#ARG!':tk.v)};
      case 'lb': {
        const rows:Val[][]=[[]];let count=0,width=0;
        for(;;){
          let value=next(),sign=1;
          if(value?.t==='op'&&['+','-'].includes(value.v)){
            sign=value.v==='-'?-1:1;value=next();
            if(value?.t!=='num')throw new Err('#BŁĄD!');
          }
          if(!value)throw new Err('#BŁĄD!');
          let atom:Val;
          if(value.t==='num')atom=finiteResult(sign*Number(value.v));
          else if(value.t==='str')atom=value.v;
          else if(value.t==='badref')atom=new Err('#ADR!');
          else if(value.t==='error')atom=new Err(errorNames[value.v]??(value.v==='#WARTOŚĆ!'?'#ARG!':value.v));
          else if(value.t==='id'&&/^(?:TRUE|FALSE|PRAWDA|FAŁSZ)$/iu.test(value.v))atom=/^(?:TRUE|PRAWDA)$/iu.test(value.v);
          else throw new Err('#BŁĄD!');
          const row=rows[rows.length-1];
          row.push(atom);
          if(++count>2097152||row.length>16384||rows.length>1048576)throw new Err('#LICZBA!');
          const end=next();
          if(end?.t==='sep'&&end.v===',')continue;
          if(end?.t!=='rb'&&(end?.t!=='sep'||end.v!==';'))throw new Err('#BŁĄD!');
          if(!width)width=row.length;
          if(row.length!==width)throw new Err('#BŁĄD!');
          if(end.t==='rb')break;
          rows.push([]);
        }
        return {t:'array',rows};
      }
      case 'ref': return parseRef(tk.v);
      case 'lp': { const e = expr(1); if (next()?.t !== 'rp') throw new Err('#BŁĄD!'); return e; }
      case 'id': {
        const up = tk.v.toUpperCase();
        if (peek()?.t === 'lp') {
          next();
          const args: Node[] = [];
          // AREAS supports a parenthesized union as its single argument.
          if ((PL[up]??up)==='AREAS' && peek()?.t==='lp') {
            next(); const refs:Node[]=[expr(1)];
            while(peek()?.t==='sep'){next();refs.push(expr(1));}
            if(next()?.t!=='rp'||next()?.t!=='rp')throw new Err('#BŁĄD!');
            args.push({t:'fn',name:'@AREAS_UNION',args:refs});
          }
          else if (peek()?.t === 'rp') next();
          else {
            for (;;) {
              // Functions with supported optional arguments may use explicit empty slots.
              const omitAt:Record<string,number>={IF:1,IFERROR:1,TAKE:1,DROP:1,EXPAND:1,TOCOL:1,TOROW:1,XMATCH:2,XLOOKUP:0,INDEX:1,OFFSET:3,TEXTBEFORE:0,TEXTAFTER:0,TEXTJOIN:0,COMPLEX:0,SUBSTITUTE:3,TEXTSPLIT:1,SORTBY:2,WEEKDAY:1,SEQUENCE:0,RANDARRAY:0,TREND:1,GROWTH:1,LINEST:1,LOGEST:1,EUROCONVERT:3,DCOUNT:1,DCOUNTA:1,SORT:1,FILTER:2,WRAPROWS:2,WRAPCOLS:2,WORKDAY:2,NETWORKDAYS:2,'WORKDAY.INTL':2,'NETWORKDAYS.INTL':2,COUPDAYBS:3,COUPDAYS:3,COUPDAYSNC:3,COUPNCD:3,COUPPCD:3,COUPNUM:3,PRICE:6,YIELD:6,DURATION:5,MDURATION:5,PRICEMAT:5,YIELDMAT:5,AMORLINC:6,DOLLAR:1,PMT:3,PV:3,FV:3,ATAN2:0,LOG:0,TRIMMEAN:0,RANK:0,'RANK.AVG':0,NUMBERVALUE:1,ADDRESS:2,PERCENTRANK:2,'PERCENTRANK.INC':2,'PERCENTRANK.EXC':2,FIXED:1,UNIQUE:1,DISC:4,INTRATE:4,RECEIVED:4,PRICEDISC:4,YIELDDISC:4,ACCRINTM:3,ACCRINT:4,ODDLPRICE:7,ODDLYIELD:7,VDB:5,DB:4,RATE:3};
              const firstOptional=omitAt[PL[up]??up];
              if ((lambdaNames.has(up.toLowerCase())||(firstOptional!==undefined && args.length>=firstOptional)) && (peek()?.t==='sep'||peek()?.t==='rp')) args.push({t:'omitted'});
              else args.push(expr(1));
              // Recognize a LET-bound LAMBDA before parsing later arguments.
              if((PL[up]??up)==='LET'&&args.length%2===0){
                const binding=args[args.length-2],value=args[args.length-1];
                if(binding.t==='name'&&value.t==='fn'&&value.name==='LAMBDA')lambdaNames.add(binding.name.toLowerCase());
              }
              const n = next();
              if (n?.t === 'rp') break;
              if (n?.t !== 'sep') throw new Err('#BŁĄD!');
            }
          }
          let fnNode: Node = { t: 'fn', name: PL[up] ?? up, args };
          while (peek()?.t === 'lp') { // wywołanie wyniku: LAMBDA(x,x+1)(5)
            next(); const a2: Node[] = [];
            if (peek()?.t === 'rp') next();
            else for (;;) { a2.push(peek()?.t==='sep'||peek()?.t==='rp'?{t:'omitted'}:expr(1)); const n2 = next(); if (n2?.t === 'rp') break; if (n2?.t !== 'sep') throw new Err('#BŁĄD!'); }
            fnNode = { t: 'fn', name: '@CALL', args: [fnNode, ...a2] };
          }
          return fnNode;
        }
        if (up === 'TRUE' || up === 'PRAWDA') return { t: 'bool', v: true };
        if (up === 'FALSE' || up === 'FAŁSZ') return { t: 'bool', v: false };
        return { t: 'name', name: tk.v };
      }
      case 'op':
        if (tk.v === '-' || tk.v === '+') { const a = unaryOperand(); return tk.v === '-' ? { t: 'un', op: '-', a } : a; }
        throw new Err('#BŁĄD!');
      default: throw new Err('#BŁĄD!');
    }
  }
  function unaryOperand(): Node { return postfix(primary()); }
  function postfix(n: Node): Node {
    while (peek()?.t === 'op' && peek().v === '%') { next(); n = { t: 'pct', a: n }; }
    return n;
  }
  function expr(minPrec: number): Node {
    let left = postfix(primary());
    for (;;) {
      const tk = peek();
      if (!tk || tk.t !== 'op' || tk.v === '%') break;
      const pr = prec[tk.v];
      if (pr === undefined || pr < minPrec) break;
      next();
      const right = expr(pr + 1);
      left = { t: 'bin', op: tk.v, a: left, b: right };
    }
    return left;
  }
  const ast = expr(1);
  if (p < toks.length) throw new Err('#BŁĄD!');
  return ast;
}

// ---------------- ewaluator ----------------
export const ARRAY_FN = /^\s*(?:\{|(?:IF|IFERROR|IFNA|JEŻELI|JEŻELI\.BŁĄD|JEŻELI\.ND|XLOOKUP|WYSZUKAJ\.X|FILTER|SORT|UNIQUE|SEQUENCE|RANDARRAY|TREND|GROWTH|LINEST|LOGEST|REGLINP|REGEXPP|REGLINW|REGEXPW|WZROST|FILTRUJ|SORTUJ|UNIKATOWE|SEKWENCJA|LET|REDUCE|MAP|SCAN|BYROW|BYCOL|MAKEARRAY|TRANSPOSE|TRANSPONUJ|CHOOSE|WYBIERZ|CHOOSECOLS|CHOOSEROWS|HSTACK|VSTACK|TAKE|DROP|EXPAND|WRAPROWS|WRAPCOLS|TOCOL|TOROW|MUNIT|MMULT|MINVERSE|INDEX|INDEKS|INDIRECT|ADR\.POŚR|OFFSET|PRZESUNIĘCIE|FREQUENCY|MODE\.MULT|CZĘSTOŚĆ|TEXTSPLIT|SORTBY|PODZIEL\.TEKST|SORTUJ\.WEDŁUG|WYBIERZ\.KOLUMNY|WYBIERZ\.WIERSZE)\s*\()/i;

interface RangeDep { r1: number; r2: number; c1: number; c2: number }
interface OwnDeps { points: string[]; buckets: string[] }
/** Funkcje, których wynik nie wynika wprost z odwołań zapisanych w formule. */
const LOOSE_FN = new Set(['INDIRECT', 'OFFSET', 'RAND', 'RANDBETWEEN', 'RANDARRAY', 'NOW', 'TODAY', 'CELL', 'INFO', 'FORMULATEXT', 'ISFORMULA', 'SHEET', 'SHEETS', 'SUBTOTAL', 'AGGREGATE', 'LET', 'LAMBDA']);
export class Evaluator {
  private memo = new Map<string, Val>();
  private origin?: {r:number;c:number};
  private stack = new Set<string>();
  private asts = new Map<string, Node | Err>();
  private spills = new Map<number, Map<string, Val>>();
  private building = new Set<number>();
  private arrayAnchors = new Map<number, Map<string, {blocked:boolean; dims:[number,number] | null; first?:Val}>>();
  private spillFallback = new Map<number, Map<string, Val>>();
  private spillTrace = new Map<number, {
    anchor:string;
    provisional:Map<string,Map<string,Val>>;
    dependencies:Map<string,Set<string>>;
  }>();
  private nameAsts = new Map<string, Node>();
  private activeNames = new Set<string>();
  private scope: Map<string, Val | Val[][]>[] = [];
  private directRandomArrays=new Map<string,Val[][]>();
  constructor(private wb: Workbook) {}

  // ---------- przeliczanie po zmianie jednej komórki
  private graph?: { points: Map<string, Set<string>>; ranges: Map<string, Map<string, RangeDep[]>>; own: Map<string, OwnDeps>; loose: Set<string>; arrays: Set<string> };
  private treeOf(si: number, r: number, c: number, f: string): Node | Err {
    const text = f.includes('[') ? resolveStruct(f, this.wb, si, r, c) : f;
    let ast = this.asts.get(text);
    if (!ast) { try { ast = parseFormula(text); } catch (e) { ast = e instanceof Err ? e : new Err('#BŁĄD!'); } this.asts.set(text, ast); }
    return ast;
  }
  private link(si: number, k: string, f: string) {
    const g = this.graph!, id = `${si}:${k}`, [r, c] = k.split(',').map(Number);
    if (ARRAY_FN.test(f)) g.arrays.add(id);
    // Odwołania do tabel i nazw oraz funkcje o zmiennym źródle liczymy za każdym razem.
    let loose = f.includes('[');
    const points: string[] = [], buckets: string[] = [];
    const walk = (n: Node) => {
      if (n.t === 'ref') { const s = this.sheetIdx(n.sheet, si); if (s >= 0) points.push(`${s}:${n.r},${n.c}`); }
      else if (n.t === 'range') {
        const s = this.sheetIdx(n.sheet, si); if (s < 0) return;
        const d: RangeDep = { r1: n.r1, r2: n.r2, c1: n.c1, c2: n.c2 };
        // Koszyki po 16 kolumn; bardzo szerokie zakresy trafiają do wspólnego.
        const wide = n.c2 - n.c1 > 256;
        for (let b = wide ? -1 : n.c1 >> 4; b <= (wide ? -1 : n.c2 >> 4); b++) {
          const key = `${s}:${b}`; buckets.push(key);
          let m = g.ranges.get(key); if (!m) g.ranges.set(key, m = new Map());
          const l = m.get(id); if (l) l.push(d); else m.set(id, [d]);
        }
      } else if (n.t === 'name') loose = true;
      else if (n.t === 'bin') { walk(n.a); walk(n.b); }
      else if (n.t === 'un' || n.t === 'pct') walk(n.a);
      else if (n.t === 'fn') { if (LOOSE_FN.has(n.name)) loose = true; n.args.forEach(walk); }
    };
    const ast = this.treeOf(si, r, c, f);
    if (!isErr(ast)) walk(ast);
    for (const p of points) { let l = g.points.get(p); if (!l) g.points.set(p, l = new Set()); l.add(id); }
    if (loose) g.loose.add(id);
    g.own.set(id, { points, buckets });
  }
  private unlink(id: string) {
    const g = this.graph!, own = g.own.get(id); g.arrays.delete(id); if (!own) return;
    for (const p of own.points) g.points.get(p)?.delete(id);
    for (const b of own.buckets) g.ranges.get(b)?.delete(id);
    g.loose.delete(id); g.own.delete(id);
  }
  /** Komórka k już się zmieniła: zapomnij tylko wyniki, które od niej zależą. False = trzeba policzyć wszystko od nowa. */
  touch(si: number, k: string, before: Cell | undefined): boolean {
    const id = `${si}:${k}`, after = this.wb.sheets[si].cells[k];
    if (!this.graph) {
      this.graph = { points: new Map(), ranges: new Map(), own: new Map(), loose: new Set(), arrays: new Set() };
      this.wb.sheets.forEach((sh, s) => { for (const [kk, cell] of Object.entries(sh.cells)) if (cell.f !== undefined) this.link(s, kk, cell.f); });
    } else if (before?.f !== after?.f) {
      this.unlink(id);
      if (after?.f !== undefined) this.link(si, k, after.f);
    }
    const g = this.graph;
    // Prawdziwe wyniki rozlane na sąsiednie komórki liczymy od nowa w całości.
    for (const m of this.spills.values()) if (m.size) return false;
    for (const m of this.arrayAnchors.values()) for (const a of m.values()) if (a.blocked) return false;
    const seen = new Set<string>([id, ...g.loose]), queue = [...seen];
    let work = 0;
    for (let i = 0; i < queue.length; i++) {
      const cur = queue[i]; this.memo.delete(cur);
      const at = cur.indexOf(':'), comma = cur.indexOf(',', at), s = cur.slice(0, at), r = Number(cur.slice(at + 1, comma)), c = Number(cur.slice(comma + 1));
      const add = (x: string) => { if (!seen.has(x)) { seen.add(x); queue.push(x); } };
      g.points.get(cur)?.forEach(add);
      for (const b of [c >> 4, -1]) for (const [owner, list] of g.ranges.get(`${s}:${b}`) ?? []) {
        if (++work > 2000000) return false;
        if (!seen.has(owner) && list.some((d) => r >= d.r1 && r <= d.r2 && c >= d.c1 && c <= d.c2)) add(owner);
      }
    }
    const refresh = queue.filter((x) => g.arrays.has(x) || x === id).map((x) => { const at = x.indexOf(':'); return { s: Number(x.slice(0, at)), k: x.slice(at + 1) }; });
    for (const x of refresh) this.arrayAnchors.get(x.s)?.delete(x.k);
    // JEŻELI, INDEKS itp. zwykle dają jedną wartość; gdy zaczynają zwracać tablicę, potrzebne jest rozlanie.
    for (const x of refresh) {
      const f = this.wb.sheets[x.s].cells[x.k]?.f; if (f === undefined || !ARRAY_FN.test(f)) continue;
      const [r, c] = x.k.split(',').map(Number), ast = this.treeOf(x.s, r, c, f); if (isErr(ast)) continue;
      try { const out = this.atOrigin(r, c, () => this.ev(ast, x.s)); if (Array.isArray(out) && (out.length > 1 || (out[0]?.length ?? 0) > 1)) return false; } catch { /* błąd pokaże komórka */ }
    }
    return true;
  }

  /** Wyniki tablicowe rozlewane atomowo; ponawiamy tylko odczyty zależne od
   * dzieci, których wynik nie był jeszcze dostępny w bieżącym przebiegu. */
  spillOf(si: number): Map<string, Val> {
    const existing = this.spills.get(si);
    if (existing) return existing;
    const sh = this.wb.sheets[si];
    const keys = Object.keys(sh.cells).filter(k=>ARRAY_FN.test(sh.cells[k]?.f ?? ''));
    keys.sort((a,b)=>{const [ar,ac]=a.split(',').map(Number),[br,bc]=b.split(',').map(Number);return ar-br||ac-bc;});
    const same=(a:Val,b:Val)=>a===b||(isErr(a)&&isErr(b)&&a.code===b.code);
    let m = new Map<string,Val>();
    let prior = new Map<string,Val>();
    this.building.add(si);
    try {
      // A forward dependency may require another pass. Most sheets need just
      // one; bound the work and report an error rather than keep stale numbers.
      const limit=Math.min(keys.length+1,16);
      for(let pass=0;pass<limit;pass++){
        m=new Map();this.spills.set(si,m);
        const anchors=new Map<string,{blocked:boolean;dims:[number,number]|null;first?:Val}>();
        this.arrayAnchors.set(si,anchors);
        this.spillFallback.set(si,prior);
        const trace={anchor:'',provisional:new Map<string,Map<string,Val>>(),dependencies:new Map<string,Set<string>>()};
        this.spillTrace.set(si,trace);
        const owners=new Map<string,string>();
        for(const k of keys){
          trace.anchor=k;
          trace.provisional.set(k,new Map());
          trace.dependencies.set(k,new Set());
          const cell=sh.cells[k],[r0,c0]=k.split(',').map(Number);
          try{
            const directRandom=/^\s*RANDARRAY\s*\(/i.test(cell.f!);
            const ast=parseFormula(resolveStruct(cell.f!,this.wb,si,r0,c0));
            // The same volatile direct anchor may be revisited while a forward
            // spill dependency settles. Preserve its draw within this evaluation.
            const direct=directRandom&&ast.t==='fn'&&ast.name==='RANDARRAY'&&ast.args.every(a=>a.t==='num'||a.t==='bool'||a.t==='omitted'||(a.t==='un'&&a.a.t==='num'));
            const randomKey=si+':'+k;
            const cached=direct?this.directRandomArrays.get(randomKey):undefined;
            const out=cached??this.atOrigin(r0,c0,()=>this.ev(ast,si));
            if(direct&&Array.isArray(out)&&!cached)this.directRandomArrays.set(randomKey,out);
            if(!Array.isArray(out)||!out.length||!out[0]?.length)continue;
            const h=out.length,w=out[0].length;
            if(h===1&&w===1){anchors.set(k,{blocked:false,dims:null,first:out[0][0]});continue;}
            const r2=r0+h-1,c2=c0+w-1;
            let blocked=r0<0||c0<0||r2>=1048576||c2>=16384||
              sh.merges.some(x=>x.r1<=r2&&x.r2>=r0&&x.c1<=c2&&x.c2>=c0);
            for(let i=0;!blocked&&i<h;i++)for(let j=0;j<w;j++){
              if(!i&&!j)continue;
              const dest=`${r0+i},${c0+j}`,other=sh.cells[dest];
              if(m.has(dest)||other?.v!==undefined||other?.f!==undefined){blocked=true;break;}
            }
            if(blocked){anchors.set(k,{blocked:true,dims:null});continue;}
            anchors.set(k,{blocked:false,dims:[h,w],first:out[0][0]});
            out.forEach((row,i)=>row.forEach((v,j)=>{if(i||j){const dest=`${r0+i},${c0+j}`;m.set(dest,v);owners.set(dest,k);}}));
          }catch{ /* scalar evaluation reports the formula error */ }
        }
        trace.anchor='';
        const unstable=new Set<string>();
        for(const [anchor,reads] of trace.provisional){
          for(const [coord,value] of reads){
            if(!same(value,m.get(coord)??null)){unstable.add(anchor);break;}
          }
        }
        if(!unstable.size)break;
        if(pass+1===limit){
          // Do not export inconsistent caches after exhausting the bound.
          // Preserve unrelated arrays; propagate the failure through actual
          // references to affected anchors and their spill children.
          let changed=true;
          while(changed){
            changed=false;
            for(const [anchor,deps] of trace.dependencies){
              if(unstable.has(anchor))continue;
              for(const coord of deps){
                if(unstable.has(owners.get(coord)??coord)){unstable.add(anchor);changed=true;break;}
              }
            }
          }
          for(const [coord,owner] of owners)if(unstable.has(owner))m.delete(coord);
          for(const anchor of unstable)anchors.set(anchor,{blocked:false,dims:null,first:new Err('#BŁĄD!')});
          break;
        }
        prior=m;
      }
    } finally {
      this.spillTrace.delete(si);
      this.spillFallback.delete(si);
      this.building.delete(si);
    }
    return m;
  }

  private atOrigin<T>(r:number,c:number,fn:()=>T):T {
    const saved=this.origin;
    this.origin={r,c};
    try{return fn();}finally{this.origin=saved;}
  }

  private sheetIdx(name: string | undefined, cur: number): number {
    if (!name) return cur;
    const i = this.wb.sheets.findIndex((s) => s.name.toLowerCase() === name.toLowerCase());
    return i;
  }

  value(si: number, r: number, c: number): Val {
    const k = `${si}:${r},${c}`;
    if (this.memo.has(k)) return this.memo.get(k)!;
    const cell = getCell(this.wb.sheets[si], r, c);
    const coord=`${r},${c}`,trace=this.spillTrace.get(si);
    const deps=trace?.dependencies.get(trace.anchor);
    if(cell?.f!==undefined&&ARRAY_FN.test(cell.f)){
      deps?.add(coord);
      if(!this.building.has(si))this.spillOf(si);
      const result=this.arrayAnchors.get(si)?.get(coord);
      if(result?.blocked)return new Err('#ROZLANIE!');
      if(result?.first!==undefined){
        const first=result.first;
        if((first as unknown) instanceof Lambda)return new Err('#ARG!');
        if(isErr(first)&&first.code==='#NAZWA?'&&cell.v!==undefined)return cell.v;
        return typeof first==='number'?finiteResult(first):first;
      }
    }
    let v: Val;
    if (!cell || (cell.f === undefined && cell.v === undefined)) {
      const current=this.spillOf(si);
      const present=current.has(coord);
      v=present?current.get(coord)!:(this.spillFallback.get(si)?.get(coord)??null);
      deps?.add(coord);
      if(!present){
        const reads=trace?.provisional.get(trace.anchor);
        if(reads&&!reads.has(coord))reads.set(coord,v);
      }
    }
    else if (cell.f !== undefined) {
      if (this.stack.has(k)) return new Err('#CYKL!');
      this.stack.add(k);
      const savedScope = this.scope; this.scope = [];
      try {
        const text = cell.f.includes('[') ? resolveStruct(cell.f, this.wb, si, r, c) : cell.f;
        let ast = this.asts.get(text);
        if (!ast) { try { ast = parseFormula(text); } catch (e) { ast = e instanceof Err ? e : new Err('#BŁĄD!'); } this.asts.set(text, ast); }
        v = isErr(ast) ? ast : this.scalar(this.atOrigin(r,c,()=>this.ev(ast as Node,si)));
        if ((v as unknown) instanceof Lambda) v = new Err('#ARG!');
      } catch (e) { v = e instanceof Err ? e : new Err('#BŁĄD!'); }
      this.scope = savedScope;
      // nieobsługiwana funkcja z pliku: pokaż wartość zapisaną w pliku (cache)
      if (isErr(v) && v.code === '#NAZWA?' && cell.v !== undefined) v = cell.v;
      // Wzór wskazujący pustą komórkę pokazuje 0; wewnątrz innych wzorów pustka pozostaje pustką.
      if (v === null) v = 0;
      this.stack.delete(k);
    } else v = cell.error&&typeof cell.v==='string'?new Err(internalErrorCode(cell.v)??'#ARG!'):cell.v??null;
    if (typeof v === 'number') v = finiteResult(v);
    // Values evaluated while a spill map is incomplete are provisional.
    if(!this.building.size)this.memo.set(k, v);
    return v;
  }

  /** Wynik formuły spoza komórki (reguły formatowania, źródła list) liczonej tak, jakby stała w komórce r,c. */
  evaluate(src: string, si: number, r: number, c: number): Val | Val[][] {
    const saved = this.scope; this.scope = [];
    try {
      const text = resolveStruct(src.replace(/^=/, ''), this.wb, si, r, c);
      let ast = this.asts.get(text);
      if (!ast) { try { ast = parseFormula(text); } catch (e) { ast = e instanceof Err ? e : new Err('#BŁĄD!'); } this.asts.set(text, ast); }
      return isErr(ast) ? ast : this.atOrigin(r, c, () => this.ev(ast as Node, si));
    } catch (e) { return e instanceof Err ? e : new Err('#BŁĄD!'); } finally { this.scope = saved; }
  }

  /** Rozmiar [wiersze, kolumny] wyniku tablicowego formuły w komórce (lub null). */
  arrayDims(si: number, r: number, c: number): [number, number] | null {
    this.spillOf(si);
    return this.arrayAnchors.get(si)?.get(`${r},${c}`)?.dims ?? null;
  }

  private lookup(k: string): Val | Val[][] | undefined {
    for (let i = this.scope.length - 1; i >= 0; i--) { const v = this.scope[i].get(k); if (v !== undefined) return v; }
    return undefined;
  }
  private invoke(lam: Lambda, vals: (Val | Val[][])[], si: number): Val | Val[][] {
    if (vals.length !== lam.params.length) return new Err('#ARG!');
    if (this.scope.length > 200) return new Err('#CYKL!');
    const frame = new Map<string, Val | Val[][]>();
    lam.params.forEach((p, i) => frame.set(p, vals[i]));
    this.scope.push(frame);
    try { return this.ev(lam.body, si); } finally { this.scope.pop(); }
  }

  private invokeCall(lam:Lambda,args:Node[],si:number):Val|Val[][] {
    const values=args.map(a=>a.t==='omitted'?omittedParameter:this.ev(a,si));
    if(!values.length&&lam.params.length===1)values.push(omittedParameter);
    return this.invoke(lam,values,si);
  }

  private scalar(v: Val | Val[][]): Val {
    if (Array.isArray(v)) return v[0]?.[0] ?? null;
    return v;
  }

  private ev(n: Node, si: number): Val | Val[][] {
    switch (n.t) {
      case 'badref': return new Err('#ADR!');
      case 'error':return new Err(n.code);
      case 'array': return n.rows.map(row=>row.slice());
      case 'omitted': return null;
      case 'num': return finiteResult(n.v);
      case 'str': case 'bool': return n.v;
      case 'val' as never: return (n as unknown as { v: Val }).v;
      case 'name': {
        for (let i = this.scope.length - 1; i >= 0; i--) { const sv = this.scope[i].get(n.name.toLowerCase()); if (sv !== undefined) return sv; }
        const d = this.wb.names?.find((x) => x.name.toLowerCase() === n.name.toLowerCase());
        if (!d) return new Err('#NAZWA?');
        let nd = this.nameAsts.get(d.ref);
        if (!nd) { try { nd = parseFormula(d.ref); } catch { nd = new Err('#ADR!') as unknown as Node; } this.nameAsts.set(d.ref, nd); }
        if (nd instanceof Err) return nd;
        const key = si + ':' + d.name.toLowerCase();
        if (this.activeNames.has(key) || this.activeNames.size >= 256) return new Err('#CYKL!');
        this.activeNames.add(key);
        try { return this.ev(nd, si); }
        finally { this.activeNames.delete(key); }
      }
      case 'ref': {
        const s = this.sheetIdx(n.sheet, si);
        if (s < 0) return new Err('#ADR!');
        return this.value(s, n.r, n.c);
      }
      case 'range': {
        const s = this.sheetIdx(n.sheet, si);
        if (s < 0) return new Err('#ADR!');
        const size = (n.r2 - n.r1 + 1) * (n.c2 - n.c1 + 1);
        if (!Number.isSafeInteger(size) || size > 2097152 || ![n.r1,n.r2,n.c1,n.c2].every(Number.isSafeInteger)) return new Err('#ADR!');
        const rows: Val[][] = [];
        for (let r = n.r1; r <= n.r2; r++) {
          const row: Val[] = [];
          for (let c = n.c1; c <= n.c2; c++) row.push(this.value(s, r, c));
          rows.push(row);
        }
        return rows;
      }
      case 'un': case 'pct': {
        const one = (v: Val): Val => { const a = this.num(v); return isErr(a) ? a : n.t === 'un' ? -a : a / 100; };
        const raw = this.ev(n.a, si);
        // Np. --(A1:A6="x") w SUMA.ILOCZYNÓW: działanie na każdym elemencie.
        return Array.isArray(raw) && (raw.length > 1 || (raw[0]?.length ?? 0) > 1) ? raw.map((row) => row.map(one)) : one(this.scalar(raw));
      }
      case 'bin': {
        const ra = this.ev(n.a, si), rb = this.ev(n.b, si);
        if ((Array.isArray(ra) && (ra.length > 1 || ra[0].length > 1)) || (Array.isArray(rb) && (rb.length > 1 || rb[0].length > 1))) {
          const A = Array.isArray(ra) ? ra : [[ra]], B = Array.isArray(rb) ? rb : [[rb]];
          const R = Math.max(A.length, B.length), C = Math.max(A[0].length, B[0].length);
          if (R * C > 2097152) return new Err('#LICZBA!');
          const at = (M: Val[][], i: number, j: number) => M[M.length === 1 ? 0 : i]?.[M[0].length === 1 ? 0 : j] ?? null;
          return Array.from({ length: R }, (_, i) => Array.from({ length: C }, (_, j) => this.scalar(this.ev({ t: 'bin', op: n.op, a: { t: 'val', v: at(A, i, j) }, b: { t: 'val', v: at(B, i, j) } } as unknown as Node, si))));
        }
        const a = this.scalar(ra), b = this.scalar(rb);
        if (isErr(a)) return a;
        if (isErr(b)) return b;
        if (n.op === '&') {
          const left=this.str(a),right=this.str(b);
          return left.length+right.length>32767?new Err('#ARG!'):left+right;
        }
        if (['=', '<>', '<', '>', '<=', '>='].includes(n.op)) return compare(a, b, n.op);
        const x = this.num(a), y = this.num(b);
        if (isErr(x)) return x;
        if (isErr(y)) return y;
        switch (n.op) {
          case '+': return finiteResult(x + y);
          case '-': return finiteResult(x - y);
          case '*': return finiteResult(x * y);
          case '/': return y === 0 ? new Err('#DZIEL/0!') : finiteResult(x / y);
          case '^': { const r = Math.pow(x, y); return Number.isFinite(r) ? r : new Err('#LICZBA!'); }
        }
        return new Err('#BŁĄD!');
      }
      case 'fn': {
        const result = this.call(n.name, n.args, si);
        return typeof result === 'number' ? finiteResult(result) : result;
      }
    }
  }

  num(v: Val | Val[][]): number | Err {
    const s = this.scalar(v);
    if (isErr(s)) return s;
    if (s === null) return 0;
    if (typeof s === 'number') return finiteResult(s);
    if (typeof s === 'boolean') return s ? 1 : 0;
    // Pusty tekst to nie liczba (jak w Excelu); „5%” to 0,05.
    const text = String(s).trim().replace(',', '.'), pct = text.endsWith('%');
    const n = text === '' ? NaN : pct ? decimalPercent(text.slice(0, -1).trim(), 1) : Number(text);
    return Number.isNaN(n) ? new Err('#ARG!') : finiteResult(n);
  }
  str(v: Val): string {
    if (v === null) return '';
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    return String(v);
  }
  private flat(args: Node[], si: number, onlyNumbers: boolean): (number | Err)[] {
    const out: (number | Err)[] = [];
    for (const a of args) {
      const resolved=this.referenceNode(a,si);
      if(isErr(resolved)){out.push(resolved);continue;}
      const ref=resolved.t==='ref'||resolved.t==='range';
      // Resolve dynamic reference arguments only once, including volatile address expressions.
      const v = this.ev(ref?resolved:a, si);
      if (Array.isArray(v)) {
        for (const row of v) for (const x of row) {
          if (isErr(x)) out.push(x);
          else if (typeof x === 'number') out.push(x);
          else if (!onlyNumbers && typeof x === 'boolean') out.push(x ? 1 : 0);
        }
      } else if (isErr(v)) out.push(v);
      else if (ref) {
        // A single-cell reference has the same aggregation semantics as a
        // one-cell range, including numeric-looking text and logical cells.
        if(typeof v==='number')out.push(v);
        else if(!onlyNumbers&&typeof v==='boolean')out.push(v?1:0);
      } else if (v !== null && v !== '') { const n = this.num(v); if (!isErr(n) || !onlyNumbers) out.push(n); }
    }
    return out;
  }
  /** Resolve workbook names that denote real rectangular references. LET
   * variables and computed names must retain their normal evaluation semantics. */
  private conditionalRef(node:Node):Node {
    const seen=new Set<string>();
    while(node.t==='name'){
      const key=node.name.toLowerCase();
      if(this.lookup(key)!==undefined)return node;
      const def=this.wb.names?.find(x=>x.name.toLowerCase()===key);
      if(!def||seen.has(key)||seen.size>=256)return node;
      seen.add(key);
      try{node=parseFormula(def.ref);}catch{return node;}
    }
    return node;
  }
  /** Resolve reference-producing functions without reading the referenced cell.
   * Keep the same internal-only, bounded address rules as normal evaluation. */
  private referenceNode(node:Node,si:number,depth=0):Node|Err {
    if(depth>=64)return new Err('#CYKL!');
    const a=this.conditionalRef(node);
    return a.t==='fn'&&(a.name==='INDIRECT'||a.name==='OFFSET')
      ?this.dynamicReference(a.name,a.args,si,depth):a;
  }
  private metadataRef(node:Node,si:number):Node {
    const a=this.referenceNode(node,si);
    return isErr(a)?{t:'badref'}:a;
  }
  private dynamicReference(name:string,args:Node[],si:number,depth:number):Node|Err {
    const arg=(i:number)=>this.scalar(this.ev(args[i],si));
    const n=(i:number,d=0)=>args[i]?this.num(this.ev(args[i],si)):d;
    if(name==='INDIRECT'){
        if(args.length<1||args.length>2)return new Err('#ARG!');
        const value=arg(0),mode=args[1]?arg(1):true;
        if(isErr(value))return value;if(isErr(mode))return mode;
        if(typeof value!=='string'||value.length>8192)return new Err('#ADR!');
        const refText=value.trim();
        // Internal A1 references and defined range names only; never resolve external workbooks.
        let ref:Node;
        if(this.truthy(mode)){
          try{ref=this.conditionalRef(parseFormula(refText));}catch{return new Err('#ADR!');}
        }else{
          // R1C1 absolute and relative addresses; relative axes are measured from the formula cell.
          const prefix=/^(?:('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?/u.exec(refText)!;
          const sheet=prefix[1]?.replace(/^'|'$/g,'').replace(/''/g,"'");
          const fields=refText.slice(prefix[0].length).split(':');
          if(fields.length>2||!this.origin)return new Err('#ADR!');
          const point=(part:string)=>{
            const m=/^R(\[[-+]?\d+\]|\d+)?C(\[[-+]?\d+\]|\d+)?$/i.exec(part);
            if(!m)return null;
            const axis=(v:string|undefined,base:number)=>!v?base:v[0]==='['?base+Number(v.slice(1,-1)):Number(v)-1;
            const r=axis(m[1],this.origin!.r),c=axis(m[2],this.origin!.c);
            return Number.isSafeInteger(r)&&Number.isSafeInteger(c)&&r>=0&&r<1048576&&c>=0&&c<16384?{r,c}:null;
          };
          const a=point(fields[0]),b=fields.length===2?point(fields[1]):a;
          if(!a||!b)return new Err('#ADR!');
          ref=fields.length===1?{t:'ref',sheet,r:a.r,c:a.c}:{t:'range',sheet,r1:Math.min(a.r,b.r),c1:Math.min(a.c,b.c),r2:Math.max(a.r,b.r),c2:Math.max(a.c,b.c)};
        }
        if((ref.t!=='ref'&&ref.t!=='range')||ref.sheet?.includes('[')||ref.sheet?.includes(']'))return new Err('#ADR!');
        return ref;
      }
    {
        if(args.length<3||args.length>5)return new Err('#ARG!');
        const a=this.referenceNode(args[0],si,depth+1);
        if(isErr(a))return a;
        if(a.t!=='ref'&&a.t!=='range')return new Err('#ADR!');
        const dr=n(1),dc=n(2);
        if(isErr(dr))return dr;if(isErr(dc))return dc;
        const r1=(a.t==='ref'?a.r:a.r1)+Math.trunc(dr),c1=(a.t==='ref'?a.c:a.c1)+Math.trunc(dc);
        const defaultH=a.t==='ref'?1:a.r2-a.r1+1,defaultW=a.t==='ref'?1:a.c2-a.c1+1;
        const height=args[3]?.t==='omitted'?defaultH:n(3,defaultH),width=args[4]?.t==='omitted'?defaultW:n(4,defaultW);
        if(isErr(height))return height;if(isErr(width))return width;
        const h=Math.trunc(height),w=Math.trunc(width),r2=r1+h-1,c2=c1+w-1;
        if(![r1,c1,r2,c2,h,w].every(Number.isSafeInteger)||h<1||w<1||r1<0||c1<0||r2>=1048576||c2>=16384||h*w>2097152)return new Err('#ADR!');
        return h===1&&w===1?{t:'ref',sheet:a.sheet,r:r1,c:c1}:{t:'range',sheet:a.sheet,r1,c1,r2,c2};
      }
  }
  private invalidConditionalRef(node:Node,si:number):boolean {
    const a=this.conditionalRef(node);
    return a.t==='badref'||((a.t==='ref'||a.t==='range')&&
      (this.sheetIdx(a.sheet,si)<0||(a.t==='range'&&(a.r2-a.r1+1)*(a.c2-a.c1+1)>2097152)));
  }
  private logicalArguments(args:Node[],si:number):boolean[]|Err {
    const result:boolean[]=[];
    for(const a of args){
      const resolved=this.referenceNode(a,si);
      if(isErr(resolved))return resolved;
      const ref=resolved.t==='ref'||resolved.t==='range';
      const value=this.ev(ref?resolved:a,si);
      const values=Array.isArray(value)?value.flat():[value];
      for(const v of values){
        if(isErr(v))return v;
        if(v===null||v===''||((ref||Array.isArray(value))&&typeof v==='string'))continue;
        const b=this.condition(v);if(isErr(b))return b;
        result.push(b);
      }
    }
    return result.length?result:new Err('#ARG!');
  }
  private aggregateValues(nodes:Node[],si:number,opts:{refsOnly:boolean;filtered:boolean;hidden:boolean;errors:boolean;nested:boolean;aggregate:boolean}):Val[]|Err {
    const values:Val[]=[];
    let visited=0;
    const add=(v:Val)=>{if(!opts.errors||!isErr(v))values.push(v);};
    for(const node of nodes){
      const ref=this.referenceNode(node,si);if(isErr(ref))return ref;
      if(ref.t==='badref')return new Err('#ADR!');
      if(ref.t!=='ref'&&ref.t!=='range'){
        if(opts.refsOnly||node.t==='omitted')return new Err('#ARG!');
        const v=this.ev(node,si),raw=Array.isArray(v)?v.flat():[v];
        visited+=raw.length;if(visited>2097152)return new Err('#LICZBA!');
        for(const x of raw)add(x);
        continue;
      }
      const index=this.sheetIdx(ref.sheet,si);if(index<0)return new Err('#ADR!');
      const sh=this.wb.sheets[index];
      const r1=ref.t==='ref'?ref.r:ref.r1,r2=ref.t==='ref'?ref.r:ref.r2,c1=ref.t==='ref'?ref.c:ref.c1,c2=ref.t==='ref'?ref.c:ref.c2;
      visited+=(r2-r1+1)*(c2-c1+1);if(visited>2097152)return new Err('#LICZBA!');
      for(let r=r1;r<=r2;r++){
        if((opts.filtered&&sh.filterHidden?.[r]===true)||(opts.hidden&&(sh.hidden?.[r]===true||sh.filterHidden?.[r]===true)))continue;
        for(let c=c1;c<=c2;c++){
          const cell=getCell(sh,r,c);
          if(opts.nested&&cell?.f&&this.nestedAggregate(cell.f,opts.aggregate))continue;
          add(this.value(index,r,c));
        }
      }
    }
    return values;
  }
  private nestedAggregate(source:string,aggregate:boolean):boolean {
    if(!/\b(?:SUBTOTAL|AGGREGATE|AGREGUJ)\s*\(|SUMY\.CZĘŚCIOWE\s*\(/i.test(source))return false;
    let ast=this.asts.get(source);
    if(!ast){try{ast=parseFormula(source);}catch{return false;}this.asts.set(source,ast);}
    if(isErr(ast))return false;
    const pending:Node[]=[ast];
    while(pending.length){
      const n=pending.pop()!;
      if(n.t==='fn'){
        if(n.name==='SUBTOTAL'||(aggregate&&n.name==='AGGREGATE'))return true;
        for(const a of n.args)pending.push(a);
      }else if(n.t==='bin')pending.push(n.a,n.b);
      else if(n.t==='un'||n.t==='pct')pending.push(n.a);
    }
    return false;
  }
  private cells(a: Node, si: number): Val[] {
    const v = this.ev(a, si);
    return Array.isArray(v) ? v.flat() : [v];
  }

  private joinText(nodes: Node[], si: number, separator = '', skip = false): Val {
    let output = '', first = true;
    for (const node of nodes) for (const value of this.cells(node, si)) {
      if (isErr(value)) return value;
      if (skip && (value === null || value === '')) continue;
      const text = this.str(value);
      if (output.length + text.length + (first ? 0 : separator.length) > 32767) return new Err('#ARG!');
      output += (first ? '' : separator) + text;
      first = false;
    }
    return output;
  }
  private call(name: string, args: Node[], si: number): Val | Val[][] {
    const nums = () => this.flat(args, si, true);
    const firstErr = (xs: (number | Err)[]) => xs.find(isErr) as Err | undefined;
    const arg = (i: number): Val => this.scalar(this.ev(args[i], si));
    const n = (i: number, d = 0): number | Err => (args[i] ? this.num(this.ev(args[i], si)) : d);
    if (this.scope.length) {
      const lam = this.lookup(name.toLowerCase());
      if (lam instanceof Lambda) return this.invokeCall(lam,args,si);
    }
    if (Object.prototype.hasOwnProperty.call(exactArity,name) && args.length!==exactArity[name]) return new Err('#ARG!');
    if(/^(?:EXP|LN|LOG10|SIN|COS|TAN|ASIN|ACOS|ATAN|ATAN2|DEGREES|RADIANS|SINH|COSH|TANH|ASINH|ACOSH|ATANH|COT|SEC|CSC|ACOT|SQRTPI|EVEN|ODD)$/.test(name)&&args.some(a=>a.t==='omitted'))return new Err('#ARG!');
    if (name==='IF' && (args.length<2 || args.length>3)) return new Err('#ARG!');
    if (name==='WEEKDAY' && (args.length<1 || args.length>2)) return new Err('#ARG!');
    // Broadcast singleton dimensions, retaining #N/D! at uncovered positions.
    const matrix = (v: Val|Val[][]):Val[][] => Array.isArray(v)?v:[[v]];
    const at = (m:Val[][],r:number,c:number):Val => {
      const row=m[m.length===1?0:r], col=m[0]?.length===1?0:c;
      return row && col<row.length ? row[col] : new Err('#N/D!');
    };
    const broadcast = (ms:Val[][][],fn:(r:number,c:number)=>Val):Val|Val[][] => {
      const height=Math.max(...ms.map(m=>m.length)),width=Math.max(...ms.map(m=>m[0]?.length??0));
      if(!height||!width)return new Err('#ARG!');
      if(height>1048576||width>16384||height*width>2097152)return new Err('#LICZBA!');
      return Array.from({length:height},(_,r)=>Array.from({length:width},(_,c)=>fn(r,c)));
    };
    switch (name) {
      case 'SUBTOTAL': case 'AGGREGATE': {
        const aggregate=name==='AGGREGATE',first=aggregate?2:1;
        if(args.length<=first||args.length>255+first||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const op=n(0);if(isErr(op))return op;
        const code=!aggregate&&op>=101?op-100:op;
        const table=['','AVERAGE','COUNT','COUNTA','MAX','MIN','PRODUCT','STDEV','STDEVP','SUM','VAR','VARP','MEDIAN','MODE','LARGE','SMALL','PERCENTILE','QUARTILE','PERCENTILE.EXC','QUARTILE.EXC'];
        if(!Number.isInteger(op)||code<1||code>(aggregate?19:11)||(!aggregate&&op>11&&op<101))return new Err('#ARG!');
        const option=aggregate?n(1):0;if(isErr(option))return option;
        if(!Number.isInteger(option)||option<0||option>7)return new Err('#ARG!');
        const arrayForm=aggregate&&code>=14;
        if(arrayForm&&args.length!==4)return new Err('#ARG!');
        const values=this.aggregateValues(arrayForm?[args[2]]:args.slice(first),si,{
          refsOnly:!aggregate,filtered:true,hidden:aggregate?[1,3,5,7].includes(option):op>=101,
          errors:aggregate&&[2,3,6,7].includes(option),nested:!aggregate||option<4,aggregate
        });
        if(isErr(values))return values;
        // A referenced empty numeric set has zero product in spreadsheets.
        if(code===6&&!values.some(v=>typeof v==='number'||isErr(v)))return 0;
        const inputs:Node[]=[{t:'array',rows:[values]}];
        if(arrayForm)inputs.push(args[3]);
        return this.call(table[code],inputs,si);
      }
      case 'ISOMITTED': {
        if(args.length!==1||args[0].t!=='name')return new Err('#ARG!');
        const value=this.lookup(args[0].name.toLowerCase());
        return value!==undefined?value===omittedParameter:new Err('#ARG!');
      }
      case 'LAMBDA': {
        if (!args.length || args.length>254 || args[args.length-1].t==='omitted') return new Err('#ARG!');
        const ps: string[] = [];
        for (const a of args.slice(0, -1)) {
          if (a.t !== 'name') return new Err('#ARG!');
          const param = a.name.toLowerCase();
          if (ps.includes(param)) return new Err('#ARG!');
          ps.push(param);
        }
        return new Lambda(ps, args[args.length - 1]) as unknown as Val;
      }
      case '@CALL': {
        const lam = this.ev(args[0], si);
        if (isErr(lam)) return lam;
        if (!(lam instanceof Lambda)) return new Err('#NAZWA?');
        return this.invokeCall(lam,args.slice(1),si);
      }
      case 'MAP': case 'SCAN': case 'BYROW': case 'BYCOL': case 'REDUCE': case 'MAKEARRAY': {
        const lam = this.ev(args[args.length - 1], si);
        if (isErr(lam)) return lam;
        if (!(lam instanceof Lambda)) return new Err('#ARG!');
        if ((name === 'BYROW' || name === 'BYCOL') && (args.length !== 2 || lam.params.length !== 1)) return new Err('#ARG!');
        const M = (a: Node): Val[][] => { const v = this.ev(a, si); return Array.isArray(v) ? v : [[v]]; };
        let nested=false;
        const sc = (v: Val | Val[][]): Val => {
          if(Array.isArray(v)&&(v.length!==1||v[0]?.length!==1)){nested=true;return new Err('#CALC!');}
          return this.scalar(v);
        };
        const finish=(out:Val[][]):Val|Val[][]=>nested?new Err('#CALC!'):out;
        if (name === 'MAP') {
          const arrs = args.slice(0, -1).map(M);
          if (!arrs.length || lam.params.length!==arrs.length) return new Err('#ARG!');
          const rows=arrs[0].length,cols=arrs[0][0]?.length??0;
          // Until unequal-array padding is supported, report mismatches rather
          // than drop excess rows/columns or turn missing arguments into zero.
          if(!rows||!cols||arrs.some(m=>m.length!==rows||m.some(row=>row.length!==cols)))return new Err('#ARG!');
          return finish(arrs[0].map((row, i) => row.map((_, j) => sc(this.invoke(lam, arrs.map((m) => m[i][j]), si)))));
        }
        if (name === 'BYROW') return finish(M(args[0]).map((row) => [sc(this.invoke(lam, [[row]], si))]));
        if (name === 'BYCOL') { const m = M(args[0]); return finish([m[0].map((_, j) => sc(this.invoke(lam, [m.map((r) => [r[j]])], si)))]); }
        if (name === 'MAKEARRAY') {
          if (args.length !== 3 || lam.params.length !== 2) return new Err('#ARG!');
          const R = this.num(this.ev(args[0], si)), C = this.num(this.ev(args[1], si));
          if (isErr(R)) return R;
          if (isErr(C)) return C;
          if (!Number.isInteger(R) || !Number.isInteger(C) || R < 1 || C < 1 || R * C > 100000) return new Err('#ARG!');
          return finish(Array.from({ length: R }, (_, i) => Array.from({ length: C }, (_, j) => sc(this.invoke(lam, [i + 1, j + 1], si)))));
        }
        // REDUCE / SCAN: (początek; tablica; funkcja)
        if (args.length !== 3||lam.params.length!==2) return new Err('#ARG!');
        const initial=this.ev(args[0],si),m=M(args[1]);
        if (name === 'REDUCE') {
          let acc=initial;
          for(const row of m)for(const v of row){
            acc=this.invoke(lam,[acc,v],si);
            if(isErr(acc))return acc;
            if(Array.isArray(acc)&&(acc.length*(acc[0]?.length??0)>2097152||acc.length>1048576||(acc[0]?.length??0)>16384))return new Err('#LICZBA!');
          }
          return acc;
        }
        let acc=sc(initial);
        return finish(m.map((row) => row.map((v) => (acc = sc(this.invoke(lam, [acc, v], si))))));
      }
      case 'LET': {
        if (args.length < 3 || args.length % 2 === 0) return new Err('#ARG!');
        const frame = new Map<string, Val | Val[][]>();
        this.scope.push(frame);
        try {
          for (let i = 0; i + 1 < args.length; i += 2) {
            const nm = args[i];
            if (nm.t !== 'name') return new Err('#ARG!');
            frame.set(nm.name.toLowerCase(), this.ev(args[i + 1], si));
          }
          return this.ev(args[args.length - 1], si);
        } finally { this.scope.pop(); }
      }
      case 'SUM': { const x = nums(); return firstErr(x) ?? stableSum(x as number[]); }
      case 'PERCENTOF': {
        if(args.length!==2||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const subset=this.call('SUM',[args[0]],si),all=this.call('SUM',[args[1]],si);
        if(isErr(subset))return subset;if(isErr(all))return all;
        if(typeof subset!=='number'||typeof all!=='number')return new Err('#ARG!');
        if(!Number.isFinite(subset)||!Number.isFinite(all))return new Err('#LICZBA!');
        return all===0?new Err('#DZIEL/0!'):finiteResult(subset/all);
      }
      case 'AVERAGE': {
        const x = nums(), error=firstErr(x); if(error)return error;
        if(!x.length)return new Err('#DZIEL/0!');
        return stableSum(x as number[],x.length);
      }
      case 'MIN': { const x = nums(); return firstErr(x) ?? (x.length ? (x as number[]).reduce((a,b) => Math.min(a,b)) : 0); }
      case 'MAX': { const x = nums(); return firstErr(x) ?? (x.length ? (x as number[]).reduce((a,b) => Math.max(a,b)) : 0); }
      case 'MEDIAN': {
        const x = nums(); const e = firstErr(x); if (e) return e;
        if (!x.length) return new Err('#LICZBA!');
        const s = [...(x as number[])].sort((a, b) => a - b), m = s.length >> 1;
        return s.length % 2 ? s[m] : Number.isFinite(s[m-1]+s[m]) ? (s[m-1]+s[m])/2 : s[m-1]/2+s[m]/2;
      }
      case 'COUNT': {
        let count = 0;
        for (const a of args) {
          const resolved=this.referenceNode(a,si);
          if(isErr(resolved))continue;
          const ref=resolved.t==='ref'||resolved.t==='range';
          const value = this.ev(ref?resolved:a, si);
          if (Array.isArray(value)) {
            for (const row of value) for (const v of row) if (typeof v === 'number') count++;
          } else if (typeof value === 'number') count++;
          else if (!ref && a.t !== 'name' && value !== null && value !== '' && !isErr(value) && !isErr(this.num(value))) count++;
        }
        return count;
      }
      case 'COUNTA': { let k = 0; for (const a of args) for (const v of this.cells(a, si)) if (v !== null) k++; return k; }
      case 'COUNTBLANK': {
        if(args.length!==1||args[0].t==='omitted')return new Err('#ARG!');
        const a=this.referenceNode(args[0],si);
        if(isErr(a))return a;
        if(a.t==='badref'||this.invalidConditionalRef(a,si))return new Err('#ADR!');
        const reference=a.t==='ref'||a.t==='range';
        const raw=this.ev(reference?a:args[0],si);
        if(!reference&&!Array.isArray(raw))return isErr(raw)?raw:new Err('#ARG!');
        const values=Array.isArray(raw)?raw.flat():[raw];
        return values.reduce<number>((count,v)=>count+(v===null||v===''?1:0),0);
      }
      case 'CHOOSE': {
        if(args.length<2||args.length>255||args[0].t==='omitted')return new Err('#ARG!');
        const raw=this.ev(args[0],si);
        const chooseIndex=(v:Val):number|Err=>{
          const k=this.num(v);if(isErr(k))return k;
          const index=Math.trunc(k);
          return index>=1&&index<args.length?index:new Err('#ARG!');
        };
        // Scalar indices keep the unselected branches lazy, including range results.
        if(!Array.isArray(raw)){
          const index=chooseIndex(raw);
          return isErr(index)?index:this.ev(args[index],si);
        }
        // Array indices select independently at each coordinate. Evaluate all
        // candidates once, broadcasting singleton axes as in array IF.
        const choices=args.slice(1).map(a=>matrix(this.ev(a,si)));
        return broadcast([raw,...choices],(r,c)=>{
          const index=chooseIndex(at(raw,r,c));
          return isErr(index)?index:at(choices[index-1],r,c);
        });
      }
      case 'IF': {
        const raw=this.ev(args[0],si);
        if(!Array.isArray(raw)){
          if(isErr(raw))return raw;
          const b=this.condition(raw);if(isErr(b))return b;
          const pick=b?args[1]:args[2];
          return pick?this.ev(pick,si):b;
        }
        // Only evaluate branches actually selected somewhere, including scalar conditions.
        let yes=false,no=false;
        const tests=raw.map(row=>row.map(v=>this.condition(v)));
        for(const row of tests)for(const v of row)if(!isErr(v)){
          if(v)yes=true;else no=true;
        }
        const t=matrix(yes?this.ev(args[1],si):true);
        const f=matrix(no&&args[2]?this.ev(args[2],si):false);
        return broadcast([tests,t,f],(r,c)=>{
          const v=at(tests,r,c);return isErr(v)?v:at(v?t:f,r,c);
        });
      }
      case 'IFERROR': case 'IFNA': {
        const value=this.ev(args[0],si);
        const matches=(v:Val)=>isErr(v)&&(name==='IFERROR'||v.code==='#N/D!');
        if(!Array.isArray(value))return matches(value)?this.ev(args[1],si):value;
        if(!value.some(row=>row.some(matches)))return value;
        const fallback=matrix(this.ev(args[1],si));
        return broadcast([value,fallback],(r,c)=>{
          const v=at(value,r,c);return matches(v)?at(fallback,r,c):v;
        });
      }
      case 'AND': case 'OR': {
        const bs=this.logicalArguments(args,si);
        return isErr(bs)?bs:name==='AND'?bs.every(Boolean):bs.some(Boolean);
      }
      case 'NOT': { if(args.length!==1||args[0].t==='omitted')return new Err('#ARG!'); const v = this.condition(arg(0)); return isErr(v) ? v : !v; }
      case 'ROUND': case 'ROUNDUP': case 'ROUNDDOWN': {
        // Keep Calc-compatible omitted precision, but never silently ignore extras.
        if(!args.length||args.length>2||args[0].t==='omitted')return new Err('#ARG!');
        const x = n(0), d = n(1, 0);
        if (isErr(x)) return x; if (isErr(d)) return d;
        return roundDecimal(x, d, name);
      }
      case 'ABS': { if (args.length !== 1) return new Err('#ARG!'); const x = n(0); return isErr(x) ? x : Math.abs(x); }
      case 'INT': { if (args.length !== 1) return new Err('#ARG!'); const x = n(0); return isErr(x) ? x : Math.floor(x); }
      case 'SQRT': { if (args.length !== 1) return new Err('#ARG!'); const x = n(0); return isErr(x) ? x : x < 0 ? new Err('#LICZBA!') : Math.sqrt(x); }
      case 'POWER': { if (args.length !== 2) return new Err('#ARG!'); const x = n(0), y = n(1); return isErr(x) ? x : isErr(y) ? y : finiteResult(Math.pow(x, y)); }
      case 'QUOTIENT': {
        const x = n(0), y = n(1);
        if (isErr(x)) return x;
        if (isErr(y)) return y;
        return y === 0 ? new Err('#DZIEL/0!') : finiteResult(Math.trunc(x / y) || 0);
      }
      case 'MOD': {
        const x = n(0), y = n(1);
        if (isErr(x)) return x;
        if (isErr(y)) return y;
        if (y === 0) return new Err('#DZIEL/0!');
        // IEEE remainder avoids overflowing the intermediate quotient or product.
        const rem = x % y;
        return finiteResult(rem === 0 ? 0 : (rem < 0) !== (y < 0) ? rem + y : rem);
      }
      case 'PI': return args.length ? new Err('#ARG!') : Math.PI;
      case 'TODAY': { if(args.length)return new Err('#ARG!'); const d = new Date(); return Math.floor((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) / 86400000) + 25569); }
      case 'NOW': {
        if(args.length)return new Err('#ARG!');
        const now=new Date();
        // Spreadsheet serials store local wall-clock dates, not UTC instants.
        return (now.getTime()-now.getTimezoneOffset()*60000)/86400000+25569;
      }
      case 'LEN': case 'UPPER': case 'LOWER': case 'TRIM':
      case 'LEFT': case 'RIGHT': case 'MID': {
        const allowed = name==='MID' ? [3] : name==='LEFT'||name==='RIGHT' ? [1,2] : [1];
        if (!allowed.includes(args.length)) return new Err('#ARG!');
        const value = arg(0);
        if (isErr(value)) return value;
        const text = this.str(value);
        if (name === 'LEN') return Array.from(text).length;
        if (name === 'UPPER') return text.toUpperCase();
        if (name === 'LOWER') return text.toLowerCase();
        if (name === 'TRIM') return text.replace(/ +/g, ' ').replace(/^ | $/g, '');
        const start = name === 'MID' ? n(1) : 1, count = n(name === 'MID' ? 2 : 1, 1);
        if (isErr(start)) return start;
        if (isErr(count)) return count;
        if (start < 1 || count < 0) return new Err('#ARG!');
        // Modern spreadsheets count Unicode scalar values rather than
        // UTF-16 surrogate halves; combining/variation signs stay distinct.
        const chars=Array.from(text),size=Math.trunc(count);
        if (name === 'RIGHT') return size ? chars.slice(-size).join('') : '';
        const offset = Math.trunc(start) - 1;
        return chars.slice(offset, offset + size).join('');
      }
      case 'CONCAT': case 'CONCATENATE': return this.joinText(args, si);
      case 'SUMIF': case 'COUNTIF': case 'AVERAGEIF': {
        if (args.length<2||args.length>(name==='COUNTIF'?2:3))return new Err('#ARG!');
        const a=this.referenceNode(args[0],si),b=args[2]?this.referenceNode(args[2],si):undefined;
        if(isErr(a))return a;if(isErr(b))return b;
        if(this.invalidConditionalRef(a,si)||(b&&this.invalidConditionalRef(b,si)))return new Err('#ADR!');
        const rng = this.cells(a.t==='ref'||a.t==='range'?a:args[0], si);
        const condition = arg(1);
        if (isErr(condition)) return condition;
        const test = criterion(condition);
        let sumRng = rng;
        if (name !== 'COUNTIF' && b) {
          if ((a.t === 'ref' || a.t === 'range') && (b.t === 'ref' || b.t === 'range')) {
            const rows = a.t === 'range' ? a.r2-a.r1+1 : 1, cols = a.t === 'range' ? a.c2-a.c1+1 : 1;
            const r1 = b.t === 'range' ? b.r1 : b.r, c1 = b.t === 'range' ? b.c1 : b.c;
            const r2 = r1+rows-1, c2 = c1+cols-1;
            if (r2 >= 1048576 || c2 >= 16384 || this.sheetIdx(a.sheet,si)<0 || this.sheetIdx(b.sheet,si)<0) return new Err('#ADR!');
            sumRng = this.cells({t:'range',sheet:b.sheet,r1,c1,r2,c2},si);
          } else sumRng = this.cells(b,si);
        }
        let k = 0;const matched:number[]=[];
        for (let i = 0; i < rng.length; i++) {
          if (!test(rng[i])) continue;
          if (name === 'COUNTIF') { k++; continue; }
          const x = sumRng[i];
          if (isErr(x)) return x;
          if (typeof x === 'number') { matched.push(x); k++; }
        }
        return name==='COUNTIF'?k:name==='SUMIF'?finiteResult(stableSum(matched)):
          k?finiteResult(stableSum(matched,k)):new Err('#DZIEL/0!');
      }
      case 'LOOKUP': {
        if(args.length<2||args.length>3||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const wanted=arg(0),table=this.ev(args[1],si);
        if(isErr(wanted))return wanted;if(isErr(table))return table;
        const grid=Array.isArray(table)?table:[[table]];
        if(!grid.length||!grid[0]?.length)return new Err('#N/D!');
        let keys:Val[],results:Val[];
        if(args.length===3){
          const raw=this.ev(args[2],si);if(isErr(raw))return raw;
          const values=Array.isArray(raw)?raw:[[raw]];
          if((grid.length>1&&grid[0].length>1)||(values.length>1&&values[0].length>1))return new Err('#N/D!');
          keys=grid.flat();results=values.flat();
          if(keys.length!==results.length)return new Err('#N/D!');
        }else if(grid[0].length>grid.length){keys=grid[0];results=grid[grid.length-1];}
        else {keys=grid.map(row=>row[0]);results=grid.map(row=>row[row.length-1]);}
        let best=-1;
        for(let i=0;i<keys.length;i++){
          const v=keys[i];
          if(v===null||isErr(v)||typeof v!==typeof wanted)continue;
          if(compare(v,wanted,'<=')&&(best<0||compare(v,keys[best],'>=')))best=i;
        }
        return best<0?new Err('#N/D!'):results[best];
      }
      case 'VLOOKUP': case 'HLOOKUP': {
        if (args.length < 3 || args.length > 4) return new Err('#ARG!');
        const key = arg(0), table = this.ev(args[1], si), index = n(2), approximate = args[3] ? arg(3) : true;
        if (isErr(key)) return key;
        if (isErr(table)) return table;
        if (isErr(index)) return index;
        if (isErr(approximate)) return approximate;
        if (index < 1) return new Err('#ARG!');
        const grid = Array.isArray(table) ? table : [[table]];
        const vertical = name === 'VLOOKUP', offset = Math.trunc(index) - 1;
        if (offset >= (vertical ? grid[0]?.length ?? 0 : grid.length)) return new Err('#ADR!');
        const keys = vertical ? grid.map(row => row[0]) : grid[0] ?? [];
        const exact = !this.truthy(approximate);
        const matches = sameKey(key, true);
        let at = -1;
        for (const [i,v] of keys.entries()) {
          if (isErr(v)) continue;
          if (exact) { if (matches(v)) { at = i; break; } }
          else if (typeof v === typeof key && compare(v,key,'<=')) at = i;
        }
        if (at < 0) return new Err('#N/D!');
        return vertical ? grid[at][offset] : grid[offset][at];
      }
      default: return this.call2(name, args, si);
    }
  }

  private call2(name: string, args: Node[], si: number): Val | Val[][] {
    const rng = (i: number): Val[][] => { const v = this.ev(args[i], si); return Array.isArray(v) ? v : [[v]]; };
    const flatNums = (i: number): number[] => rng(i).flat().filter((x): x is number => typeof x === 'number');
    const arg = (i: number): Val => this.scalar(this.ev(args[i], si));
    const n = (i: number, d = 0): number | Err => (args[i] ? this.num(this.ev(args[i], si)) : d);
    const bad = (...xs: (number | Err)[]) => xs.find(isErr) as Err | undefined;
    const NUM = (v: number) => (Number.isFinite(v) ? v : new Err('#LICZBA!'));
    const transpose = (matrix: Val[][]): Val[][] => (matrix[0] ?? []).map((_, j) => matrix.map(row => row[j]));
    // A calendar argument may be a serial or an explicitly formatted ISO/PL date.
    const calendarDay = (v:Val):number|Err => {
      if(isErr(v))return v;
      if(typeof v==='string'){
        const parsed=calendarInput(v.trim());
        if(typeof parsed?.v!=='number'||!parsed.s?.fmt?.startsWith('dd.mm.yyyy'))return new Err('#ARG!');
        v=parsed.v;
      }
      return typeof v!=='number'?new Err('#ARG!'):v>=0&&v<2958466?Math.floor(v):new Err('#LICZBA!');
    };
    const serialDate = (s: number) => new Date(Math.round((s - 25569) * 86400000));
    const toSerial = (y: number, m: number, d: number) => Math.round(Date.UTC(y, m - 1, d) / 86400000 + 25569);
    const matchAll = (start: number, target?: Val[][]): number[] | Err => {
      if (args.length < start + 2 || (args.length - start) % 2) return new Err('#ARG!');
      const ranges: Val[][] = [], tests: ((v: Val) => boolean)[] = [];
      for (let i = start; i < args.length; i += 2) {
        if(this.invalidConditionalRef(args[i],si))return new Err('#ADR!');
        const range = rng(i), condition = arg(i + 1);
        if (isErr(condition)) return condition;
        target ??= range;
        if (range.length !== target.length || range[0]?.length !== target[0]?.length) return new Err('#ARG!');
        ranges.push(range.flat());
        tests.push(criterion(condition));
      }
      const ok: number[] = [];
      for (let i = 0; i < ranges[0].length; i++) if (ranges.every((r,k) => tests[k](r[i]))) ok.push(i);
      return ok;
    };
    const isNa = (v: Val) => isErr(v) && v.code === '#N/D!';
    const sorted = (i: number): number[] | Err => { const values = rng(i).flat(); const error = values.find(isErr); return error ?? values.filter((v): v is number => typeof v === 'number').sort((a,b) => a-b); };
    const percentile = (xs: number[], p: number) => { if (!xs.length || p < 0 || p > 1) return new Err('#LICZBA!'); const k = (xs.length - 1) * p, f = Math.floor(k), c = Math.ceil(k); if (f === c) return xs[f]; const t = k - f, a = xs[f], b = xs[c]; return a < 0 && b > 0 ? a * (1 - t) + b * t : a + (b - a) * t; };
    const mean = (x: number[]) => x.reduce((a, b) => a + b, 0) / x.length;
    switch (name) {
      // ---- matematyczne
      case 'EXP': { const x = n(0); return isErr(x) ? x : NUM(Math.exp(x)); }
      case 'LN': { const x = n(0); return isErr(x) ? x : x <= 0 ? new Err('#LICZBA!') : Math.log(x); }
      case 'LOG': { if(args.length<1||args.length>2||args[0].t==='omitted')return new Err('#ARG!'); const x = n(0), b = args[1]?.t==='omitted'?10:n(1, 10); return bad(x, b) ?? ((x as number) <= 0 || (b as number) <= 0 || b === 1 ? new Err('#LICZBA!') : Math.log(x as number) / Math.log(b as number)); }
      case 'LOG10': { const x = n(0); return isErr(x) ? x : x <= 0 ? new Err('#LICZBA!') : Math.log10(x); }
      case 'SINH': case 'COSH': case 'TANH': case 'ASINH': case 'ACOSH': case 'ATANH': case 'COT': case 'SEC': case 'CSC': case 'ACOT': case 'SQRTPI': {
        const x = n(0); if (isErr(x)) return x;
        if ((name === 'COT' || name === 'CSC') && !x) return new Err('#DZIEL/0!');
        const fn: Record<string, (v: number) => number> = {
          SINH: Math.sinh, COSH: Math.cosh, TANH: Math.tanh,
          ASINH: Math.asinh, ACOSH: Math.acosh, ATANH: Math.atanh,
          COT: v => 1 / Math.tan(v), SEC: v => 1 / Math.cos(v), CSC: v => 1 / Math.sin(v),
          ACOT: v => Math.atan2(1, v), SQRTPI: v => Math.sqrt(v) * Math.sqrt(Math.PI)
        };
        return NUM(fn[name](x));
      }
      case 'BITAND': case 'BITOR': case 'BITXOR': case 'BITLSHIFT': case 'BITRSHIFT': {
        if (args.length !== 2) return new Err('#ARG!');
        const a = n(0), b = n(1);
        if (isErr(a)) return a;
        if (isErr(b)) return b;
        const max = 2 ** 48 - 1;
        if (!Number.isInteger(a) || a < 0 || a > max || !Number.isInteger(b)) return new Err('#LICZBA!');
        const lhs = BigInt(a);
        if (name === 'BITLSHIFT' || name === 'BITRSHIFT') {
          if (Math.abs(b) > 53) return new Err('#LICZBA!');
          const shift = BigInt(name === 'BITLSHIFT' ? b : -b);
          const result = shift >= 0n ? lhs << shift : lhs >> -shift;
          return result > BigInt(max) ? new Err('#LICZBA!') : Number(result);
        }
        if (b < 0 || b > max) return new Err('#LICZBA!');
        const rhs = BigInt(b);
        return Number(name === 'BITAND' ? lhs & rhs : name === 'BITOR' ? lhs | rhs : lhs ^ rhs);
      }
      case 'ACOTH': case 'COTH': case 'CSCH': case 'SECH': {
        if (args.length !== 1) return new Err('#ARG!');
        const x = n(0); if (isErr(x)) return x;
        if (name === 'ACOTH') return Math.abs(x) <= 1 ? new Err('#LICZBA!') : NUM(Math.atanh(1/x));
        const a = Math.abs(x);
        if (a >= 2**27) return new Err('#LICZBA!');
        if (name === 'COTH' || name === 'CSCH') {
          if (x === 0) return new Err('#DZIEL/0!');
          if (name === 'COTH') return NUM(1/Math.tanh(x));
          // expm1 avoids cancellation near zero; negative exponent avoids overflow.
          return NUM(Math.sign(x)*2*Math.exp(-a)/(-Math.expm1(-2*a)));
        }
        const t = Math.exp(-a);
        return NUM(2*t/(1+t*t));
      }
      case 'DELTA': case 'GESTEP': {
        if(args.length<1||args.length>2||args[0].t==='omitted')return new Err('#ARG!');
        const x = n(0), y = n(1);
        if (isErr(x)) return x;
        if (isErr(y)) return y;
        return Number(name === 'DELTA' ? x === y : x >= y);
      }
      case 'EFFECT': case 'NOMINAL': {
        if(args.length!==2||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const rate = n(0), periods = n(1);
        if (isErr(rate)) return rate;
        if (isErr(periods)) return periods;
        const k = Math.trunc(periods);
        if (rate <= 0 || k < 1) return new Err('#LICZBA!');
        return NUM(name === 'EFFECT' ? Math.expm1(k * Math.log1p(rate / k)) : k * Math.expm1(Math.log1p(rate) / k));
      }
      case 'VDB': {
        if(args.length<5||args.length>7||args.slice(0,5).some(a=>a.t==='omitted'))return new Err('#ARG!');
        const cost=n(0),salvage=n(1),life=n(2),start=n(3),end=n(4),factor=args[5]?.t==='omitted'?2:n(5,2);
        const noSwitch=args[6]&&args[6].t!=='omitted'?arg(6):false;
        if(isErr(cost))return cost;if(isErr(salvage))return salvage;if(isErr(life))return life;
        if(isErr(start))return start;if(isErr(end))return end;if(isErr(factor))return factor;if(isErr(noSwitch))return noSwitch;
        if(cost<0||salvage<0||life<=0||start<0||end<start||end>life||factor<=0)return new Err('#LICZBA!');
        if(cost<=salvage||end===start)return 0;
        if(Math.ceil(end)>100000)return new Err('#LICZBA!'); // bound period-by-period work
        const rate=Math.min(1,factor/life),terms:number[]=[];
        let balance=cost,switched=false;
        for(let period=0;period<end&&balance>salvage;period++){
          const available=balance-salvage,span=Math.min(1,life-period);
          const declining=Math.min(available,balance*rate*span);
          const straight=available*(span/(life-period));
          if(!this.truthy(noSwitch)&&straight>declining)switched=true;
          const amount=Math.min(available,switched?straight:declining);
          const overlap=Math.max(0,Math.min(end,period+span)-Math.max(start,period));
          if(overlap)terms.push(amount*(overlap/span));
          balance=Math.max(salvage,balance-amount);
        }
        return NUM(stableSum(terms));
      }
      case 'DB': {
        if(args.length<4||args.length>5||args.slice(0,4).some(a=>a.t==='omitted'))return new Err('#ARG!');
        const cost=n(0), residual=n(1), life=n(2), period=n(3),
          month=args[4]?.t==='omitted'?12:n(4,12);
        if(isErr(cost))return cost;if(isErr(residual))return residual;
        if(isErr(life))return life;if(isErr(period))return period;if(isErr(month))return month;
        if(cost<0||residual<0||residual>cost||!Number.isSafeInteger(life)||life<1||
           !Number.isSafeInteger(period)||period<1||!Number.isInteger(month)||month<1||month>12||
           period>life+(month<12?1:0))return new Err('#LICZBA!');
        if(cost===0)return 0;
        // Fixed declining balance: the rate is rounded to three decimal places.
        // The geometric balance avoids iterating through potentially huge periods.
        const rate=Math.round((1-(residual/cost)**(1/life))*1000)/1000;
        const first=cost*rate*(month/12);
        if(period===1)return NUM(first);
        const opening=(cost-first)*(1-rate)**(period-2);
        return NUM(opening*rate*(period>life?(12-month)/12:1));
      }
      case 'GAMMALN': case 'GAMMALN.PRECISE': case 'GAMMA': {
        if(args.length!==1||args[0].t==='omitted')return new Err('#ARG!');
        const x=n(0);if(isErr(x))return x;
        if(x<=0&&(name!=='GAMMA'||Number.isInteger(x)))return new Err('#LICZBA!');
        // Shared Lanczos log approximation; recurrence near zero.
        const p=[676.5203681218851,-1259.1392167224028,771.3234287776531,
          -176.6150291621406,12.507343278686905,-0.13857109526572012,
          9.984369578019572e-6,1.5056327351493116e-7];
        const logGamma=(v:number)=>{
          if(v===1||v===2)return 0;
          const z=(v<0.5?v+1:v)-1;
          let a=0.99999999999980993;
          for(let i=0;i<p.length;i++)a+=p[i]/(z+i+1);
          const t=z+7.5;
          return 0.5*Math.log(2*Math.PI)+(z+0.5)*Math.log(t)-t+Math.log(a)-(v<0.5?Math.log(v):0);
        };
        if(name!=='GAMMA')return NUM(logGamma(x));
        if(x>0)return NUM(Math.exp(logGamma(x)));
        // Reflection with a reduced argument: avoid evaluating sin(pi*x)
        // at a large, nearly integral negative argument.
        const whole=Math.trunc(x),sine=(whole%2===0?1:-1)*Math.sin(Math.PI*(x-whole));
        return NUM(Math.sign(sine)*Math.exp(Math.log(Math.PI)-Math.log(Math.abs(sine))-logGamma(1-x)));
      }
      case 'SLN': case 'SYD': {
        if(args.length!==(name==='SLN'?3:4)||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const cost = n(0), residual = n(1), life = n(2);
        if (isErr(cost)) return cost;
        if (isErr(residual)) return residual;
        if (isErr(life)) return life;
        if (name === 'SLN') return life === 0 ? new Err('#DZIEL/0!') : NUM((cost - residual) / life);
        const period = n(3);
        if (isErr(period)) return period;
        if (period <= 0 || period > life) return new Err('#LICZBA!');
        return NUM((cost - residual) * 2 * (life - period + 1) / (life * (life + 1)));
      }
      case 'ISERR': { if(args.length!==1||args[0].t==='omitted')return new Err('#ARG!'); const v = arg(0); return isErr(v) && !isNa(v); }
      case 'ISNONTEXT': return args.length!==1||args[0].t==='omitted'?new Err('#ARG!'):typeof arg(0) !== 'string';
      case 'SIN': case 'COS': case 'TAN': case 'ASIN': case 'ACOS': case 'ATAN': case 'DEGREES': case 'RADIANS': {
        const x = n(0); if (isErr(x)) return x;
        const f: Record<string, (v: number) => number> = { SIN: Math.sin, COS: Math.cos, TAN: Math.tan, ASIN: Math.asin, ACOS: Math.acos, ATAN: Math.atan, DEGREES: (v) => v * (180 / Math.PI), RADIANS: (v) => v * (Math.PI / 180) };
        return NUM(f[name](x));
      }
      case 'ATAN2': { if(args.length!==2||args.some(a=>a.t==='omitted'))return new Err('#ARG!'); const x = n(0), y = n(1); if (isErr(x)) return x; if (isErr(y)) return y; return x === 0 && y === 0 ? new Err('#DZIEL/0!') : Math.atan2(y, x); }
      case 'SIGN': { if (args.length !== 1) return new Err('#ARG!'); const x = n(0); return isErr(x) ? x : Math.sign(x); }
      case 'TRUNC': { if(args.length<1||args.length>2||args[0].t==='omitted')return new Err('#ARG!'); const x = n(0), d = args[1]?.t==='omitted'?0:n(1, 0); if (bad(x, d)) return bad(x, d)!; return roundDecimal(x as number, d as number, name); }
      case 'CEILING.MATH': case 'FLOOR.MATH': case 'CEILING.PRECISE': case 'ISO.CEILING': case 'FLOOR.PRECISE': {
        const mathVariant = name.endsWith('.MATH');
        if (args.length < 1 || args.length > (mathVariant ? 3 : 2)) return new Err('#ARG!');
        const x = n(0), significance = n(1,1), mode = n(2,0);
        if (isErr(x)) return x;
        if (isErr(significance)) return significance;
        if (isErr(mode)) return mode;
        const step = Math.abs(significance);
        if (!x || !step) return 0;
        const up = (!name.startsWith('FLOOR')) !== (mathVariant && x < 0 && mode !== 0);
        const ratio = x / step;
        // A step too small to represent at this magnitude cannot change x.
        if (!Number.isFinite(ratio) || Math.abs(ratio) >= 2**53) return x;
        if (ratio === 0) return up ? (x > 0 ? step : 0) : (x < 0 ? -step : 0);
        // Correct a near-integer binary division without swallowing tiny nonzero ratios.
        const nearest = Math.round(ratio);
        const q = nearest !== 0 && Math.abs(ratio-nearest) <= Math.min(0.125,2*Number.EPSILON*Math.abs(ratio)) ? nearest : ratio;
        const result = (up ? Math.ceil(q) : Math.floor(q))*step;
        return NUM(result || 0);
      }
      case 'MROUND': {
        if(args.length!==2)return new Err('#ARG!');
        const x=n(0),multiple=n(1);
        if(isErr(x))return x;
        if(isErr(multiple))return multiple;
        if(!x||!multiple)return 0;
        if(Math.sign(x)!==Math.sign(multiple))return new Err('#LICZBA!');
        const quotient=x/multiple;
        // A multiple below representable spacing cannot change the value.
        if(!Number.isFinite(quotient))return x;
        return NUM(Math.round(quotient)*multiple);
      }
      case 'CEILING': case 'FLOOR': {
        if (args.length < 1 || args.length > 2) return new Err('#ARG!');
        const x = n(0), sg = n(1, 1);
        if (isErr(x)) return x;
        if (isErr(sg)) return sg;
        if (x === 0 || sg === 0) return 0;
        if (x > 0 && sg < 0) return new Err('#LICZBA!');
        const q = x / sg, up = name === 'CEILING';
        // Never erase a small but nonzero ratio with a fixed epsilon.
        if (!Number.isFinite(q) || Math.abs(q) >= 2**53) return x;
        if (q === 0) {
          const positive = Math.sign(x) === Math.sign(sg);
          return up ? (positive ? sg : 0) : (positive ? 0 : -sg);
        }
        const nearest = Math.round(q);
        const ratio = nearest !== 0 && Math.abs(q-nearest) <= Math.min(0.125,2*Number.EPSILON*Math.abs(q)) ? nearest : q;
        return NUM((up ? Math.ceil(ratio) : Math.floor(ratio))*sg || 0);
      }
      case 'EVEN': case 'ODD': { const x = n(0); if (isErr(x)) return x; const a = Math.ceil(Math.abs(x)); const r = name === 'EVEN' ? (a % 2 ? a + 1 : a) : (a % 2 ? a : a + 1); return Math.sign(x) * r || (name === 'EVEN' ? 0 : 1); }
      case 'FACT': {
        const x = n(0); if (isErr(x)) return x;
        const whole = Math.trunc(x);
        if (x < 0 || whole > 170) return new Err('#LICZBA!');
        let r = 1;
        for (let i = 2; i <= whole; i++) r *= i;
        return r;
      }
      case 'PERMUT': case 'PERMUTATIONA': {
        if (args.length !== 2) return new Err('#ARG!');
        const a = n(0), b = n(1);
        if (isErr(a)) return a;
        if (isErr(b)) return b;
        const total = Math.trunc(a), chosen = Math.trunc(b);
        if (a < 0 || b < 0 || !Number.isSafeInteger(total) || !Number.isSafeInteger(chosen)) return new Err('#LICZBA!');
        if (name === 'PERMUTATIONA') {
          if (total === 0 && chosen > 0) return new Err('#LICZBA!');
          return NUM(total ** chosen);
        }
        if (total <= 0 || chosen > total) return new Err('#LICZBA!');
        let result = 1;
        for (let i=0;i<chosen;i++) {
          result *= total-i;
          if (!Number.isFinite(result)) return new Err('#LICZBA!');
        }
        return result;
      }
      case 'MULTINOMIAL': {
        if (!args.length) return new Err('#ARG!');
        const values: (number|Err)[] = [];
        for (const a of args) {
          const v=this.ev(a,si);
          if(Array.isArray(v)){
            for(const cell of v.flat())if(typeof cell==='number'||isErr(cell))values.push(cell);
          }else values.push(this.num(v));
        }
        const error = values.find(isErr); if (error) return error;
        if (!values.length) return new Err('#ARG!');
        let sum = 0, result = 1;
        for (const raw of values as number[]) {
          const value = Math.trunc(raw);
          if (raw < 0 || !Number.isSafeInteger(value) || !Number.isSafeInteger(sum+value)) return new Err('#LICZBA!');
          const k=Math.min(sum,value), total=sum+value;
          for(let i=1;i<=k;i++){
            result *= (total-k+i)/i;
            if(!Number.isFinite(result))return new Err('#LICZBA!');
          }
          sum=total;
        }
        return Math.round(result);
      }
      case 'COMBINA': {
        if (args.length !== 2) return new Err('#ARG!');
        const a = n(0), b = n(1);
        if (isErr(a)) return a;
        if (isErr(b)) return b;
        const total = Math.trunc(a), chosen = Math.trunc(b);
        if (a < 0 || b < 0 || !Number.isSafeInteger(total) || !Number.isSafeInteger(chosen) || chosen > total) return new Err('#LICZBA!');
        if (!chosen) return 1;
        const top = total + chosen - 1;
        if (!Number.isSafeInteger(top)) return new Err('#LICZBA!');
        const k = Math.min(chosen,total-1);
        let result=1;
        for (let i=1;i<=k;i++) {
          result *= (top-k+i)/i;
          if (!Number.isFinite(result)) return new Err('#LICZBA!');
        }
        return Math.round(result);
      }
      case 'COMBIN': {
        if (args.length !== 2) return new Err('#ARG!');
        const a = n(0), b = n(1);
        if (isErr(a)) return a;
        if (isErr(b)) return b;
        const total = Math.trunc(a), chosen = Math.trunc(b);
        if (a < 0 || b < 0 || !Number.isSafeInteger(total) || !Number.isSafeInteger(chosen) || chosen > total) return new Err('#LICZBA!');
        const k = Math.min(chosen,total-chosen);
        let result = 1;
        for (let i=1;i<=k;i++) {
          result *= (total-k+i)/i;
          if (!Number.isFinite(result)) return new Err('#LICZBA!');
        }
        return Math.round(result);
      }
      case 'FACTDOUBLE': {
        if (args.length !== 1) return new Err('#ARG!');
        const x = n(0);
        if (isErr(x)) return x;
        if (x < 0 || x > 400) return new Err('#LICZBA!');
        let result = 1;
        for (let i=Math.trunc(x);i>1;i-=2) {
          result *= i;
          if (!Number.isFinite(result)) return new Err('#LICZBA!');
        }
        return result;
      }
      case 'GCD': case 'LCM': {
        if(!args.length||args.length>255)return new Err('#ARG!');
        const xs:number[]=[];
        for(const a of args){
          const ref=this.referenceNode(a,si);if(isErr(ref))return ref;
          const reference=ref.t==='ref'||ref.t==='range';
          const raw=this.ev(reference?ref:a,si);
          const values=Array.isArray(raw)?raw.flat():[raw];
          for(const value of values){
            if(isErr(value))return value;
            if((reference||Array.isArray(raw))&&typeof value!=='number')continue;
            const numeric=this.num(value);if(isErr(numeric))return numeric;
            if(numeric<0||numeric>=2**53)return new Err('#LICZBA!');
            xs.push(Math.trunc(numeric));
          }
        }
        if(!xs.length)return new Err('#LICZBA!');
        const g = (a: number, b: number): number => (b ? g(b, a % b) : a);
        if(name==='GCD')return xs.reduce(g);
        if(xs.includes(0))return 0;
        let result=1;
        for(const v of xs){result=(result/g(result,v))*v;if(!Number.isSafeInteger(result))return new Err('#LICZBA!');}
        return result;
      }
      case 'PRODUCT': {
        const values=this.flat(args,si,true),error=values.find(isErr);if(error)return error;
        return values.length ? NUM(stableProduct(values as number[])) : 0;
      }
      case 'GEOMEAN': case 'HARMEAN': case 'AVEDEV': {
        const raw = this.flat(args, si, true);
        const error = raw.find(isErr); if (error) return error;
        const values = raw as number[];
        if (!values.length) return new Err('#DZIEL/0!');
        if (name === 'AVEDEV') {
          // Translate before averaging to retain differences that are
          // smaller than one unit in the last place of the mean.
          const differences=values.map(v=>v-values[0]);
          const usable=differences.every(Number.isFinite)?differences:values;
          const scale=usable.reduce((m,v)=>Math.max(m,Math.abs(v)),0);
          if(!scale)return 0;
          const normalized=usable.map(v=>v/scale),center=stableSum(normalized,normalized.length);
          return NUM(stableSum(normalized.map(v=>Math.abs(v-center)),normalized.length)*scale);
        }
        if (values.some(v => v <= 0)) return new Err('#LICZBA!');
        if(name==='GEOMEAN')return NUM(Math.exp(mean(values.map(Math.log))));
        // The harmonic mean is bounded by the smallest and largest
        // input. Scaling reciprocals by the minimum avoids overflow
        // (e.g. reciprocal of a positive subnormal).
        const min=values.reduce((m,v)=>Math.min(m,v),Infinity);
        const max=values.reduce((m,v)=>Math.max(m,v),0);
        const normalized=stableSum(values.map(v=>min/v));
        return NUM(Math.min(max,Math.max(min,min*(values.length/normalized))));
      }
      case 'SUMSQ': {
        const raw=this.flat(args,si,true),error=raw.find(isErr);if(error)return error;
        const values=raw as number[];
        const squares=values.map(v=>v*v);
        if(!squares.some((v,i)=>values[i]!==0&&v<2**-1022))return NUM(stableSum(squares));
        // Normalize before squaring: individual subnormal squares may
        // round to zero even when their sum is representable.
        const scale=values.reduce((m,v)=>Math.max(m,Math.abs(v)),0);
        const normalized=stableSum(values.map(v=>(v/scale)**2));
        return NUM((normalized*scale)*scale);
      }
      case 'SERIESSUM': {
        if (args.length !== 4) return new Err('#ARG!');
        const x = arg(0), initial = arg(1), step = arg(2);
        if (isErr(x)) return x;
        if (isErr(initial)) return initial;
        if (isErr(step)) return step;
        if (typeof x !== 'number' || typeof initial !== 'number' || typeof step !== 'number') return new Err('#ARG!');
        const coefficients = rng(3).flat();
        const error = coefficients.find(isErr); if (error) return error;
        if (!coefficients.length || coefficients.some(c => typeof c !== 'number')) return new Err('#ARG!');
        const terms:number[]=[];
        for (let i=0;i<coefficients.length;i++) {
          const coefficient=coefficients[i] as number;
          const exponent=initial+i*step;
          if(!Number.isFinite(exponent)||(x<0&&!Number.isInteger(exponent))||(!x&&exponent<0))return new Err('#LICZBA!');
          if(!coefficient){terms.push(0);continue;}
          const power=Math.pow(x,exponent);
          let term=coefficient*power;
          // Recover a representable product even when the power alone did
          // not fit into binary64 (including subnormal rounding).
          if(x!==0&&(!Number.isFinite(power)||Math.abs(power)<2**-1022)){
            const sign=Math.sign(coefficient)*(x<0&&Math.abs(exponent%2)===1?-1:1);
            term=sign*Math.exp(Math.log(Math.abs(coefficient))+exponent*Math.log(Math.abs(x)));
          }
          if (!Number.isFinite(term)) return new Err('#LICZBA!');
          terms.push(term);
        }
        return NUM(stableSum(terms));
      }
      case 'SUMPRODUCT': {
        if(args.length<1||args.length>255||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const grids = args.map((_, i) => rng(i));
        if (!grids.length || grids.some(g => g.length !== grids[0].length || g[0]?.length !== grids[0][0]?.length)) return new Err('#ARG!');
        const arrs = grids.map(g => g.flat()); const len = arrs[0].length;
        const products:number[]=[];let exceptional=false;
        const exactEligible=arrs.length===2&&len<=200000;
        for(let i=0;i<len;i++){
          const factors:number[]=[];
          for(const a of arrs){const v=a[i];if(isErr(v))return v;factors.push(typeof v==='number'?v:0);}
          const product=stableProduct(factors);
          if(!Number.isFinite(product)&&!exactEligible)return new Err('#LICZBA!');
          if(!Number.isFinite(product)||(factors.every(v=>v!==0)&&Math.abs(product)<2**-1022))exceptional=true;
          products.push(product);
        }
        if(exceptional&&exactEligible){
          const view=new DataView(new ArrayBuffer(8));let total=0n;
          for(let i=0;i<len;i++){
            const x=arrs[0][i],y=arrs[1][i];
            if(typeof x==='number'&&typeof y==='number')total+=binary64Integer(x,view)*binary64Integer(y,view);
          }
          return NUM(roundProductInteger(total));
        }
        return NUM(stableSum(products));
      }
      case 'RANDARRAY': {
        if(args.length>5)return new Err('#ARG!');
        const optional=(i:number,d:number)=>args[i]?.t==='omitted'?d:n(i,d);
        const rows=optional(0,1),cols=optional(1,1),min=optional(2,0),max=optional(3,1),whole=optional(4,0);
        if(isErr(rows))return rows;if(isErr(cols))return cols;if(isErr(min))return min;if(isErr(max))return max;if(isErr(whole))return whole;
        if(!Number.isInteger(rows)||!Number.isInteger(cols)||rows<1||cols<1||rows>1048576||cols>16384||rows*cols>100000||min>max)return new Err('#LICZBA!');
        const lo=Math.ceil(min),hi=Math.floor(max);
        if(whole&&(!Number.isSafeInteger(lo)||!Number.isSafeInteger(hi)||lo>hi||!Number.isSafeInteger(hi-lo+1)))return new Err('#LICZBA!');
        return Array.from({length:rows},()=>Array.from({length:cols},()=>{
          const t=Math.random();
          if(whole)return lo+Math.floor(t*(hi-lo+1));
          const span=max-min;
          return Number.isFinite(span)?min+t*span:min*(1-t)+max*t;
        }));
      }
      case 'RAND': return args.length ? new Err('#ARG!') : Math.random();
      case 'RANDBETWEEN': { if(args.length!==2||args.some(a=>a.t==='omitted'))return new Err('#ARG!'); const a = n(0), b = n(1); if (isErr(a)) return a; if (isErr(b)) return b; const lo = Math.ceil(a), hi = Math.floor(b); if (!Number.isSafeInteger(lo) || !Number.isSafeInteger(hi) || lo > hi || !Number.isSafeInteger(hi - lo + 1)) return new Err('#LICZBA!'); return lo + Math.floor(Math.random() * (hi - lo + 1)); }
      // ---- statystyka
      case 'FREQUENCY': {
        if(args.length!==2)return new Err('#ARG!');
        const data=this.cells(args[0],si), rawBins=this.cells(args[1],si);
        const error=[data.find(isErr),rawBins.find(isErr)].find(isErr);if(error)return error;
        const bins=rawBins.filter((v):v is number=>typeof v==='number');
        if(bins.length>=1048576)return new Err('#LICZBA!');
        const sorted=bins.map((value,index)=>({value,index})).sort((a,b)=>a.value-b.value||a.index-b.index);
        const counts=Array(bins.length+1).fill(0) as number[];
        for(const v of data){
          if(typeof v!=='number')continue;
          let lo=0,hi=sorted.length;
          while(lo<hi){const mid=(lo+hi)>>>1;if(sorted[mid].value<v)lo=mid+1;else hi=mid;}
          counts[lo===sorted.length?bins.length:sorted[lo].index]++;
        }
        return counts.map(v=>[v]);
      }
      case 'LARGE': case 'SMALL': { if(args.length!==2||args.some(a=>a.t==='omitted'))return new Err('#ARG!'); const rank = n(1); if (isErr(rank)) return rank; const x = sorted(0); if (isErr(x)) return x; const k = Math.trunc(rank); if (k < 1 || k > x.length) return new Err('#LICZBA!'); return name === 'LARGE' ? x[x.length - k] : x[k - 1]; }
      case 'RANK.AVG': case 'RANK': {
        if(args.length<2||args.length>3||args[0].t==='omitted'||args[1].t==='omitted')return new Err('#ARG!');
        const v=n(0);if(isErr(v))return v;
        const x=sorted(1);if(isErr(x))return x;
        const order=args[2]?.t==='omitted'?0:n(2,0);if(isErr(order))return order;
        const ties=x.filter(y=>y===v).length;if(!ties)return new Err('#N/D!');
        const ahead=x.filter(y=>order!==0?y<v:y>v).length;
        return ahead+(name==='RANK.AVG'?(ties+1)/2:1);
      }
      case 'STDEV': case 'STDEVP': case 'VAR': case 'VARP': {
        const x = this.flat(args, si, true); const error = x.find(isErr); if (error) return error; const xs = x as number[];
        const pop = name.endsWith('P'); if (xs.length < (pop ? 1 : 2)) return new Err('#DZIEL/0!');
        // Center before scaling to retain close differences between large
        // values; normalize first only when subtraction itself overflows.
        const first=xs[0];
        let scale=0,overflow=false;
        for(const v of xs){const d=v-first;if(!Number.isFinite(d)){overflow=true;break;}scale=Math.max(scale,Math.abs(d));}
        if(overflow)scale=xs.reduce((m,v)=>Math.max(m,Math.abs(v)),0);
        if(!scale)return 0;
        const delta=(v:number)=>overflow?v/scale-first/scale:(v-first)/scale;
        const m=xs.reduce((sum,v)=>sum+delta(v),0)/xs.length;
        const variance=xs.reduce((sum,v)=>sum+(delta(v)-m)**2,0)/(xs.length-(pop?0:1));
        const deviation=scale*Math.sqrt(variance);
        return NUM(name.startsWith('STDEV')?deviation:deviation*deviation);
      }
      case 'MODE': {
        if(!args.length||args.length>255)return new Err('#ARG!');
        const values:number[]=[];
        for(const node of args){
          const ref=this.conditionalRef(node),value=this.ev(node,si);
          if(isErr(value))return value;
          if(Array.isArray(value)||ref.t==='ref'||ref.t==='range'){
            for(const v of Array.isArray(value)?value.flat():[value]){
              if(isErr(v))return v;
              if(typeof v==='number')values.push(v);
            }
          }else if(value!==null&&value!==''){
            const number=this.num(value);if(isErr(number))return number;values.push(number);
          }
        }
        const counts=new Map<number,number>();
        for(const v of values)counts.set(v,(counts.get(v)??0)+1);
        let best:number|null=null,bc=1;
        for(const [v,k] of counts)if(k>bc){best=v;bc=k;}
        return best??new Err('#N/D!');
      }
      case 'MODE.MULT': {
        if(!args.length||args.length>254)return new Err('#ARG!');
        const counts=new Map<number,number>();let max=1;
        const add=(v:number)=>{const count=(counts.get(v)??0)+1;counts.set(v,count);max=Math.max(max,count);};
        for(const node of args){
          const ref=this.conditionalRef(node),value=this.ev(node,si);
          if(isErr(value))return value;
          if(Array.isArray(value)||ref.t==='ref'||ref.t==='range'){
            const values=Array.isArray(value)?value.flat():[value];
            for(const v of values){if(isErr(v))return v;if(typeof v==='number')add(v);}
          }else if(value!==null&&value!==''){
            const number=this.num(value);if(isErr(number))return number;add(number);
          }
        }
        if(max===1)return new Err('#N/D!');
        const modes=[...counts].filter(([,count])=>count===max).map(([v])=>[v]);
        return modes.length>1048576?new Err('#LICZBA!'):modes;
      }
      case 'PERCENTRANK': case 'PERCENTRANK.INC': case 'PERCENTRANK.EXC': {
        if(args.length<2||args.length>3)return new Err('#ARG!');
        const value=n(1),digits=args[2]?.t==='omitted'?3:n(2,3);
        if(isErr(value))return value;if(isErr(digits))return digits;
        const precision=Math.trunc(digits),xs=sorted(0);
        if(isErr(xs))return xs;
        if(!xs.length||precision<1)return new Err('#LICZBA!');
        if(value<xs[0]||value>xs[xs.length-1])return new Err('#N/D!');
        const exclusive=name==='PERCENTRANK.EXC';
        // Locate the first equal or greater element. For an in-between value
        // interpolate between the neighboring numeric observations.
        let lo=0,hi=xs.length;
        while(lo<hi){const mid=(lo+hi)>>>1;if(xs[mid]<value)lo=mid+1;else hi=mid;}
        let index=lo;
        if(xs[lo]!==value){
          const left=xs[lo-1],right=xs[lo];
          const span=right-left;
          const fraction=Number.isFinite(span)?(value-left)/span:
            (value/2-left/2)/(right/2-left/2);
          index=lo-1+fraction;
        }
        const rank=exclusive?(index+1)/(xs.length+1):xs.length===1?0:index/(xs.length-1);
        // Excel truncates, rather than rounds, the displayed significance.
        if(precision>=16)return NUM(rank);
        const scale=10**precision;
        return NUM(Math.floor(rank*scale)/scale);
      }
      case 'PERCENTILE.EXC': case 'QUARTILE.EXC': {
        if(args.length!==2)return new Err('#ARG!');
        const raw=n(1);if(isErr(raw))return raw;
        const p=name==='QUARTILE.EXC'?Math.trunc(raw)/4:raw;
        const x=sorted(0);if(isErr(x))return x;
        if(!x.length||p<=0||p>=1)return new Err('#LICZBA!');
        const rank=(x.length+1)*p;
        if(rank<1||rank>x.length)return new Err('#LICZBA!');
        const index=rank-1,lo=Math.floor(index),hi=Math.ceil(index);
        if(lo===hi)return x[lo];
        const fraction=index-lo;
        return NUM(x[lo]*(1-fraction)+x[hi]*fraction);
      }
      case 'PERCENTILE': { if(args.length!==2)return new Err('#ARG!'); const p = n(1); if (isErr(p)) return p; const x = sorted(0); return isErr(x) ? x : percentile(x, p); }
      case 'QUARTILE': { if(args.length!==2)return new Err('#ARG!'); const q = n(1); if (isErr(q)) return q; const x = sorted(0); return isErr(x) ? x : q < 0 || q > 4 ? new Err('#LICZBA!') : percentile(x, Math.floor(q) / 4); }
      case 'DEVSQ': case 'SKEW': case 'KURT': case 'TRIMMEAN': {
        if(name==='TRIMMEAN'&&(args.length!==2||args.some(a=>a.t==='omitted')))return new Err('#ARG!');
        const raw = this.flat(name === 'TRIMMEAN' ? args.slice(0,1) : args,si,true);
        const err = raw.find(isErr); if (err) return err;
        const values = raw as number[], count = values.length;
        if (!count) return new Err('#DZIEL/0!');
        if (name === 'TRIMMEAN') {
          const fraction = n(1); if (isErr(fraction)) return fraction;
          if (fraction < 0 || fraction >= 1) return new Err('#LICZBA!');
          const trim = Math.floor(count*fraction/2);
          const middle=values.sort((a,b)=>a-b).slice(trim,count-trim);
          return NUM(stableSum(middle,middle.length));
        }
        // Center before scaling where subtraction is representable, retaining
        // close differences at large offsets. If a subtraction overflows,
        // scale the original values first. Dimensionless moments must not
        // depend on the physical magnitudes of otherwise identical data.
        const first=values[0],diffs=values.map(v=>v-first);
        const overflow=diffs.some(v=>!Number.isFinite(v));
        const chosen=overflow?values:diffs;
        const scale=chosen.reduce((m,v)=>Math.max(m,Math.abs(v)),0);
        if(!scale)return name==='DEVSQ'?0:new Err('#DZIEL/0!');
        const normalized=chosen.map(v=>v/scale);
        const avg=stableSum(normalized,count),centered=normalized.map(v=>v-avg);
        const ss=stableSum(centered.map(v=>v*v));
        if(name==='DEVSQ')return NUM(stableProduct([ss,scale,scale]));
        if(!ss||count<(name==='SKEW'?3:4))return new Err('#DZIEL/0!');
        const sd=Math.sqrt(ss/(count-1));
        const moment=stableSum(centered.map(v=>(v/sd)**(name==='SKEW'?3:4)));
        if(name==='SKEW')return NUM(count*moment/((count-1)*(count-2)));
        return NUM((count*(count+1)*moment/(count-1)-3*(count-1)**2)/((count-2)*(count-3)));
      }
      case 'STANDARDIZE': {
        if(args.length!==3||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const value=n(0), average=n(1), sd=n(2);
        if (isErr(value)) return value;
        if (isErr(average)) return average;
        if (isErr(sd)) return sd;
        if(sd<=0)return new Err('#LICZBA!');
        const difference=value-average;
        // An opposite-sign subtraction may overflow even though its quotient
        // is finite. For close same-sign inputs, subtract first for precision.
        return NUM(Number.isFinite(difference)?difference/sd:value/sd-average/sd);
      }
      case 'ERF': case 'ERF.PRECISE': {
        if(args.length<1||args.length>(name==='ERF'?2:1))return new Err('#ARG!');
        const a=n(0);if(isErr(a))return a;
        if(args.length===1)return erfValue(a);
        const b=n(1);if(isErr(b))return b;
        // For same-sign tails use the complementary function to avoid
        // subtracting two rounded values close to one.
        if(a>=0.5&&b>=0.5)return erfcValue(a)-erfcValue(b);
        if(a<=-0.5&&b<=-0.5)return erfcValue(-b)-erfcValue(-a);
        return erfValue(b)-erfValue(a);
      }
      case 'ERFC': case 'ERFC.PRECISE': {
        if(args.length!==1)return new Err('#ARG!');
        const a=n(0);return isErr(a)?a:erfcValue(a);
      }
      // A-aggregates include logical values and text held in cells; empty
      // cells do not contribute. Direct text arguments must be numeric.
      case 'AVERAGEA': case 'MINA': case 'MAXA':
      case 'STDEVA': case 'STDEVPA': case 'VARA': case 'VARPA': {
        if(!args.length||args.length>255)return new Err('#ARG!');
        const values:number[]=[];
        for(const node of args){
          const value=this.ev(node,si), ref=this.conditionalRef(node);
          const referenced=Array.isArray(value)||ref.t==='ref'||ref.t==='range';
          for(const v of (Array.isArray(value)?value.flat():[value])){
            if(isErr(v))return v;
            if(v===null)continue;
            if(typeof v==='number'){values.push(v);continue;}
            if(typeof v==='boolean'){values.push(v?1:0);continue;}
            if(typeof v!=='string')return new Err('#ARG!');
            if(referenced){values.push(0);continue;}
            if(!/^[+-]?(?:\d+(?:[.,]\d*)?|[.,]\d+)(?:[eE][+-]?\d+)?$/.test(v.trim())&&v!=='')return new Err('#ARG!');
            const number=this.num(v);if(isErr(number))return number;values.push(number);
          }
        }
        if(name==='MINA'||name==='MAXA')return values.length?values.reduce((a,b)=>name==='MINA'?Math.min(a,b):Math.max(a,b)):0;
        const sample=name==='VARA'||name==='STDEVA';
        if(values.length<(sample?2:1))return new Err('#DZIEL/0!');
        if(name==='AVERAGEA')return NUM(stableSum(values,values.length));
        const first=values[0],diffs=values.map(v=>v-first);
        const chosen=diffs.some(v=>!Number.isFinite(v))?values:diffs;
        const scale=chosen.reduce((m,v)=>Math.max(m,Math.abs(v)),0);
        if(!scale)return 0;
        const scaled=chosen.map(v=>v/scale),avg=stableSum(scaled,scaled.length);
        const variance=stableSum(scaled.map(v=>(v-avg)**2),values.length-(sample?1:0));
        return NUM(name.startsWith('STDEV')?Math.sqrt(variance)*scale:stableProduct([variance,scale,scale]));
      }
      case 'SKEW.P': {
        if(!args.length||args.length>254)return new Err('#ARG!');
        const values:number[]=[];
        for(const node of args){
          const value=this.ev(node,si);
          const ref=this.conditionalRef(node);
          if(Array.isArray(value)||ref.t==='ref'||ref.t==='range'){
            for(const v of (Array.isArray(value)?value.flat():[value])){
              if(isErr(v))return v;
              if(typeof v==='number')values.push(v);
            }
          }else if(value!==null&&value!==''){
            const v=this.num(value);if(isErr(v))return v;values.push(v);
          }
        }
        if(values.length<3)return new Err('#DZIEL/0!');
        const first=values[0],diffs=values.map(v=>v-first);
        const chosen=diffs.some(v=>!Number.isFinite(v))?values:diffs;
        const scale=chosen.reduce((m,v)=>Math.max(m,Math.abs(v)),0);
        if(!scale)return new Err('#DZIEL/0!');
        const scaled=chosen.map(v=>v/scale),avg=stableSum(scaled,scaled.length);
        const centered=scaled.map(v=>v-avg),variance=stableSum(centered.map(v=>v*v),centered.length);
        if(!variance)return new Err('#DZIEL/0!');
        const sd=Math.sqrt(variance);
        return NUM(stableSum(centered.map(v=>(v/sd)**3),centered.length));
      }
      case 'Z.TEST': case 'ZTEST': {
        if(args.length<2||args.length>3)return new Err('#ARG!');
        const raw=this.cells(args[0],si),error=raw.find(isErr);if(error)return error;
        const values=raw.filter((v):v is number=>typeof v==='number');
        if(!values.length)return new Err('#N/D!');
        const target=n(1);if(isErr(target))return target;
        const sigma=args[2]?n(2):null;
        if(isErr(sigma))return sigma;
        if(sigma!==null&&sigma<0)return new Err('#LICZBA!');
        if(sigma===0||(sigma===null&&values.length<2))return new Err('#DZIEL/0!');
        // Preserve the spread of close observations before scaling. Work
        // relative to the first value, not to the hypothesized mean (which
        // may be far away and erase the small variations).
        const origin=values[0],diffs=values.map(v=>v-origin);
        const overflow=diffs.some(v=>!Number.isFinite(v)),delta=origin-target;
        // A constant sample with a known subnormal sigma must not be
        // normalized against an arbitrary unit scale.
        const magnitude=(overflow?values:diffs).reduce((m,v)=>Math.max(m,Math.abs(v)),0);
        const scale=magnitude||Math.max(Number.isFinite(delta)?Math.abs(delta):Math.max(Math.abs(origin),Math.abs(target)),sigma??0)||1;
        const shifted=overflow?values.map(v=>v/scale-origin/scale):diffs.map(v=>v/scale);
        const avg=stableSum(shifted,values.length);
        const centerScale=Math.max(scale,Number.isFinite(delta)?Math.abs(delta):Math.max(Math.abs(origin),Math.abs(target)));
        const center=stableSum([
          Number.isFinite(delta)?delta/centerScale:origin/centerScale-target/centerScale,
          avg*(scale/centerScale)
        ]);
        let z:number;
        if(sigma===null){
          const sd=Math.sqrt(stableSum(shifted.map(v=>(v-avg)**2),values.length-1));
          if(!sd)return new Err('#DZIEL/0!');
          const factor=(center*Math.sqrt(values.length))/sd;
          z=Number.isFinite(factor)?scaledRatio(factor,centerScale,scale):factor;
        }else z=scaledRatio(center*Math.sqrt(values.length),centerScale,sigma);
        const tail=normalTail(Math.abs(z));
        return NUM(z<0?1-tail:tail);
      }
      case 'BINOM.DIST': case 'BINOMDIST': {
        if(args.length!==4||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const sx=n(0),trials=n(1),p=n(2),cumulative=arg(3);
        if(isErr(sx))return sx;if(isErr(trials))return trials;if(isErr(p))return p;if(isErr(cumulative))return cumulative;
        if(typeof cumulative!=='boolean'&&typeof cumulative!=='number'&&
           !(typeof cumulative==='string'&&/^(true|false|prawda|fałsz)$/i.test(cumulative)))return new Err('#ARG!');
        const k=Math.trunc(sx),N=Math.trunc(trials),cdf=this.truthy(cumulative);
        if(k<0||N<0||k>N||p<0||p>1||N>100000)return new Err('#LICZBA!');
        if(p===0)return cdf||k===0?1:0;
        if(p===1)return k===N?1:0;
        if(cdf&&k===N)return 1;
        // Log-domain recurrence keeps a nonzero central mass even when P(0) underflows.
        let logTerm=N*Math.log1p(-p),max=logTerm,scaled=1;
        const odds=Math.log(p)-Math.log1p(-p);
        for(let i=1;i<=k;i++){
          logTerm+=Math.log(N-i+1)-Math.log(i)+odds;
          if(cdf){if(logTerm>max){scaled=scaled*Math.exp(max-logTerm)+1;max=logTerm;}else scaled+=Math.exp(logTerm-max);}
        }
        return Math.min(1,Math.exp(cdf?max+Math.log(scaled):logTerm));
      }
      case 'POISSON.DIST': case 'POISSON': {
        if(args.length!==3||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const sx=n(0),lambda=n(1),cumulative=arg(2);
        if(isErr(sx))return sx;if(isErr(lambda))return lambda;if(isErr(cumulative))return cumulative;
        if(typeof cumulative!=='boolean'&&typeof cumulative!=='number'&&
           !(typeof cumulative==='string'&&/^(true|false|prawda|fałsz)$/i.test(cumulative)))return new Err('#ARG!');
        const k=Math.trunc(sx),cdf=this.truthy(cumulative);
        if(k<0||lambda<0||k>100000)return new Err('#LICZBA!');
        if(lambda===0)return cdf||k===0?1:0;
        let logTerm=-lambda,max=logTerm,scaled=1;
        const logLambda=Math.log(lambda);
        for(let i=1;i<=k;i++){
          logTerm+=logLambda-Math.log(i);
          if(cdf){if(logTerm>max){scaled=scaled*Math.exp(max-logTerm)+1;max=logTerm;}else scaled+=Math.exp(logTerm-max);}
        }
        return Math.min(1,Math.exp(cdf?max+Math.log(scaled):logTerm));
      }
      case 'BINOM.DIST.RANGE': {
        if(args.length<3||args.length>4||args.slice(0,3).some(a=>a.t==='omitted'))return new Err('#ARG!');
        const trials=n(0),p=n(1),low=n(2);
        if(isErr(trials))return trials;if(isErr(p))return p;if(isErr(low))return low;
        const high=args[3]&&args[3].t!=='omitted'?n(3):low;
        if(isErr(high))return high;
        const N=Math.trunc(trials),a=Math.trunc(low),b=Math.trunc(high);
        if(N<0||N>100000||p<0||p>1||a<0||b<a||b>N)return new Err('#LICZBA!');
        if(p===0)return a===0?1:0;
        if(p===1)return b===N?1:0;
        if(a===0&&b===N)return 1;
        // Sum the requested interval directly, avoiding cancellation when
        // both cumulative probabilities are close to one.
        let term=N*Math.log1p(-p),max=-Infinity,scaled=0;
        const odds=Math.log(p)-Math.log1p(-p);
        for(let i=0;i<=b;i++){
          if(i>=a){if(term>max){scaled=scaled*Math.exp(max-term)+1;max=term;}else scaled+=Math.exp(term-max);}
          if(i<b)term+=Math.log(N-i)-Math.log(i+1)+odds;
        }
        return Math.min(1,Math.exp(max+Math.log(scaled)));
      }
      case 'PROB': {
        if(args.length<2||args.length>4||args.slice(0,2).some(a=>a.t==='omitted'))return new Err('#ARG!');
        const values=rng(0).flat(),probabilities=rng(1).flat();
        if(values.length!==probabilities.length)return new Err('#N/D!');
        const error=values.find(isErr)??probabilities.find(isErr);if(error)return error;
        if(!values.length||values.some(v=>typeof v!=='number')||probabilities.some(v=>typeof v!=='number'))return new Err('#ARG!');
        const p=probabilities as number[],xs=values as number[];
        if(p.some(v=>v<=0||v>1))return new Err('#LICZBA!');
        // Compensated sum for long probability lists.
        const sum=(items:number[])=>{let total=0,c=0;for(const value of items){const y=value-c,t=total+y;c=(t-total)-y;total=t;}return total;};
        if(Math.abs(sum(p)-1)>1e-12)return new Err('#LICZBA!');
        if(!args[2]||args[2].t==='omitted')return args[3]&&args[3].t!=='omitted'?new Err('#ARG!'):1;
        const lo=n(2);if(isErr(lo))return lo;
        const hi=args[3]&&args[3].t!=='omitted'?n(3):lo;if(isErr(hi))return hi;
        return sum(p.filter((_,i)=>xs[i]>=lo&&xs[i]<=hi));
      }
      case 'BINOM.INV': case 'CRITBINOM': {
        if(args.length!==3||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const trials=n(0),p=n(1),alpha=n(2);
        if(isErr(trials))return trials;if(isErr(p))return p;if(isErr(alpha))return alpha;
        const N=Math.trunc(trials);
        if(N<0||N>100000||p<=0||p>=1||alpha<=0||alpha>=1)return new Err('#LICZBA!');
        if(!N)return 0;
        let term=N*Math.log1p(-p),max=term,scaled=1;
        const odds=Math.log(p)-Math.log1p(-p),target=Math.log(alpha);
        // Accumulate in log space so tiny lower tails remain comparable.
        for(let i=0;i<N;i++){
          const cdf=max+Math.log(scaled);
          if(cdf>=target||Math.abs(cdf-target)<=8*Number.EPSILON*Math.max(1,Math.abs(cdf),Math.abs(target)))return i;
          term+=Math.log(N-i)-Math.log(i+1)+odds;
          if(term>max){scaled=scaled*Math.exp(max-term)+1;max=term;}else scaled+=Math.exp(term-max);
        }
        return N;
      }
      case 'HYPGEOM.DIST': case 'HYPGEOMDIST': {
        const legacy=name==='HYPGEOMDIST';
        if(args.length!==(legacy?4:5)||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const sx=n(0),draws=n(1),successes=n(2),population=n(3),cumulative=legacy?false:arg(4);
        if(isErr(sx))return sx;if(isErr(draws))return draws;if(isErr(successes))return successes;if(isErr(population))return population;if(isErr(cumulative))return cumulative;
        if(typeof cumulative!=='boolean'&&typeof cumulative!=='number'&&
           !(typeof cumulative==='string'&&/^(true|false|prawda|fałsz)$/i.test(cumulative)))return new Err('#ARG!');
        const k=Math.trunc(sx),d=Math.trunc(draws),s=Math.trunc(successes),N=Math.trunc(population);
        const lo=Math.max(0,d+s-N),hi=Math.min(d,s),cdf=this.truthy(cumulative);
        if(N<1||N>100000||d<=0||s<=0||d>N||s>N||k<lo||k>hi)return new Err('#LICZBA!');
        if(cdf&&k===hi)return 1;
        const logChoose=(a:number,b:number)=>{
          let result=0;b=Math.min(b,a-b);
          for(let i=1;i<=b;i++)result+=Math.log(a-b+i)-Math.log(i);
          return result;
        };
        let term=logChoose(s,lo)+logChoose(N-s,d-lo)-logChoose(N,d),max=term,scaled=1;
        for(let i=lo;i<k;i++){
          term+=Math.log(s-i)+Math.log(d-i)-Math.log(i+1)-Math.log(N-s-d+i+1);
          if(cdf){if(term>max){scaled=scaled*Math.exp(max-term)+1;max=term;}else scaled+=Math.exp(term-max);}
        }
        return Math.min(1,Math.exp(cdf?max+Math.log(scaled):term));
      }
      case 'NEGBINOM.DIST': case 'NEGBINOMDIST': {
        const legacy=name==='NEGBINOMDIST';
        if(args.length!==(legacy?3:4)||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const failures=n(0),successes=n(1),p=n(2),cumulative=legacy?false:arg(3);
        if(isErr(failures))return failures;if(isErr(successes))return successes;if(isErr(p))return p;if(isErr(cumulative))return cumulative;
        if(typeof cumulative!=='boolean'&&typeof cumulative!=='number'&&
           !(typeof cumulative==='string'&&/^(true|false|prawda|fałsz)$/i.test(cumulative)))return new Err('#ARG!');
        const k=Math.trunc(failures),r=Math.trunc(successes),cdf=this.truthy(cumulative);
        if(k<0||k>100000||r<1||r>100000||p<0||p>1)return new Err('#LICZBA!');
        if(p===0)return 0;
        if(p===1)return cdf||k===0?1:0;
        let term=r*Math.log(p),max=term,scaled=1;
        for(let i=1;i<=k;i++){
          term+=Math.log(r+i-1)-Math.log(i)+Math.log1p(-p);
          if(cdf){if(term>max){scaled=scaled*Math.exp(max-term)+1;max=term;}else scaled+=Math.exp(term-max);}
        }
        return Math.min(1,Math.exp(cdf?max+Math.log(scaled):term));
      }
      case 'GAMMA.DIST': case 'GAMMADIST':
      case 'CHISQ.DIST': case 'CHISQ.DIST.RT': case 'CHIDIST': {
        const gamma=name==='GAMMA.DIST'||name==='GAMMADIST';
        const upper=name==='CHISQ.DIST.RT'||name==='CHIDIST';
        if(args.length!==(gamma?4:upper?2:3)||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const x=n(0),parameter=n(1),scale=gamma?n(2):2;
        if(isErr(x))return x;if(isErr(parameter))return parameter;if(isErr(scale))return scale;
        const a=gamma?parameter:Math.trunc(parameter)/2;
        if(x<0||!gammaShapeOK(a)||scale<=0||(!gamma&&a<0.5))return new Err('#LICZBA!');
        if(upper)return scaledGammaProbability(a,x,scale,true);
        const cumulative=arg(gamma?3:2);if(isErr(cumulative))return cumulative;
        if(typeof cumulative!=='boolean'&&typeof cumulative!=='number'&&
           !(typeof cumulative==='string'&&/^(true|false|prawda|fałsz)$/i.test(cumulative)))return new Err('#ARG!');
        if(!this.truthy(cumulative))return gammaDensity(a,x,scale);
        return scaledGammaProbability(a,x,scale,false);
      }
      case 'CHISQ.TEST': case 'CHITEST': {
        if(args.length!==2||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const actual=rng(0),expected=rng(1),rows=actual.length,cols=actual[0]?.length??0;
        if(!rows||!cols||rows*cols<2||expected.length!==rows||
           actual.some((row,i)=>row.length!==cols||expected[i]?.length!==cols))return new Err('#N/D!');
        const df=rows===1?cols-1:cols===1?rows-1:(rows-1)*(cols-1);
        if(!gammaShapeOK(df/2))return new Err('#LICZBA!');
        let statistic=0;
        for(let i=0;i<rows;i++)for(let j=0;j<cols;j++){
          const a=actual[i][j],e=expected[i][j];
          if(isErr(a))return a;if(isErr(e))return e;
          if(typeof a!=='number'||typeof e!=='number')return new Err('#ARG!');
          if(e===0)return new Err('#DZIEL/0!');
          if(a<0||e<0)return new Err('#LICZBA!');
          const z=(a-e)/Math.sqrt(e);
          statistic+=z*z;
        }
        // The right tail at a positive overflowing statistic is zero
        // at binary64 resolution. The observations were already validated.
        if(Number.isNaN(statistic))return new Err('#LICZBA!');
        return gammaProbability(df/2,statistic/2,true);
      }
      case 'CHISQ.INV': case 'CHISQ.INV.RT': case 'CHIINV': {
        if(args.length!==2||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const p=n(0),df=n(1);
        if(isErr(p))return p;if(isErr(df))return df;
        if(df<1)return new Err('#LICZBA!');
        return gammaQuantile(Math.trunc(df)/2,p,name!=='CHISQ.INV',2);
      }
      case 'GAMMA.INV': case 'GAMMAINV': {
        if(args.length!==3||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const p=n(0),a=n(1),b=n(2);
        if(isErr(p))return p;if(isErr(a))return a;if(isErr(b))return b;
        if(b<=0)return new Err('#LICZBA!');
        return gammaQuantile(a,p,false,b);
      }
      case 'BETA.DIST': case 'BETADIST': case 'BETA.INV': case 'BETAINV': {
        const inverse=name==='BETA.INV'||name==='BETAINV',legacy=name==='BETADIST';
        const required=inverse||legacy?3:4;
        if(args.length<required||args.length>required+2||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const x=n(0),a=n(1),b=n(2),L=args[required]?n(required):0,U=args[required+1]?n(required+1):1;
        if(isErr(x))return x;if(isErr(a))return a;if(isErr(b))return b;if(isErr(L))return L;if(isErr(U))return U;
        const width=U-L;
        if(!gammaShapeOK(a)||!gammaShapeOK(b)||L>=U)return new Err('#LICZBA!');
        const logDifference=(high:number,low:number)=>{
          const delta=high-low;
          return Number.isFinite(delta)?Math.log(delta):Math.log(high/2-low/2)+Math.LN2;
        };
        const logWidth=logDifference(U,L);
        if(inverse){
          const z=betaQuantile(a,b,x);if(isErr(z))return z;
          if(z===Infinity)return U;
          const logQ=-softplus(-z),logTail=-softplus(z),q=Math.exp(logQ),tail=Math.exp(logTail);
          // A finite pair of bounds need not have a representable width.
          if(!Number.isFinite(width))return finiteResult(L*tail+U*q);
          // Multiplying a tiny unit quantile by a large output interval can
          // yield a normal result even when the unit quantile underflows.
          const fraction=z<0?q:tail;
          const offset=fraction>=2**-1022?width*fraction:Math.exp(logWidth+(z<0?logQ:logTail));
          return finiteResult(z<0?L+offset:U-offset);
        }
        if(x<L||x>U)return new Err('#LICZBA!');
        const cumulative=legacy?true:arg(3);if(isErr(cumulative))return cumulative;
        if(typeof cumulative!=='boolean'&&typeof cumulative!=='number'&&
           !(typeof cumulative==='string'&&/^(true|false|prawda|fałsz)$/i.test(cumulative)))return new Err('#ARG!');
        const lx=logDifference(x,L)-logWidth,ly=logDifference(U,x)-logWidth;
        if(this.truthy(cumulative))return betaProbability(a,b,Math.min(0,lx),Math.min(0,ly));
        const boundaryDensity=(shape:number)=>Number.isFinite(width)?shape/width:Math.exp(Math.log(shape)-logWidth);
        if(x===L)return a<1?new Err('#LICZBA!'):a===1?finiteResult(boundaryDensity(b)):0;
        if(x===U)return b<1?new Err('#LICZBA!'):b===1?finiteResult(boundaryDensity(a)):0;
        return NUM(Math.exp((a-1)*lx+(b-1)*ly-betaLog(a,b)-logWidth));
      }
      case 'T.DIST': case 'T.DIST.RT': case 'T.DIST.2T': case 'TDIST': {
        const legacy=name==='TDIST',central=name==='T.DIST';
        if(args.length!==(legacy||central?3:2)||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const x=n(0),df=n(1);if(isErr(x))return x;if(isErr(df))return df;
        const d=Math.trunc(df);if(d<1||d>200000)return new Err('#LICZBA!');
        let tails=name==='T.DIST.2T'?2:1;
        if(legacy){const t=n(2);if(isErr(t))return t;tails=Math.trunc(t);if(tails!==1&&tails!==2)return new Err('#LICZBA!');}
        if((legacy||tails===2)&&x<0)return new Err('#LICZBA!');
        const odds=Math.log(d)-2*Math.log(Math.abs(x)),lx=-softplus(-odds),ly=-softplus(odds);
        if(central){
          const c=arg(2);if(isErr(c))return c;
          if(typeof c!=='boolean'&&typeof c!=='number'&&!(typeof c==='string'&&/^(true|false|prawda|fałsz)$/i.test(c)))return new Err('#ARG!');
          if(!this.truthy(c))return NUM(Math.exp(distributionLogGamma((d+1)/2)-distributionLogGamma(d/2)-0.5*(Math.log(d)+Math.log(Math.PI))+(d+1)/2*lx));
        }
        const tail=betaProbability(d/2,0.5,lx,ly);if(isErr(tail))return tail;
        if(central)return x<0?tail/2:1-tail/2;
        if(tails===2)return tail;
        return x<0?1-tail/2:tail/2;
      }
      case 'T.INV': case 'T.INV.2T': case 'TINV': {
        if(args.length!==2||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const p=n(0),df=n(1);if(isErr(p))return p;if(isErr(df))return df;
        const d=Math.trunc(df),two=name!=='T.INV';
        if(d<1||d>200000||p<=0||p>1||(!two&&p===1))return new Err('#LICZBA!');
        if((two&&p===1)||(!two&&p===0.5))return 0;
        // I_{d/(d+t²)}(d/2,1/2) is the two-sided probability.
        const tail=two?p:2*Math.min(p,1-p);
        const z=betaQuantile(d/2,0.5,tail);if(isErr(z))return z;
        const t=Math.exp((Math.log(d)-z)/2);
        if(t===0)return new Err('#LICZBA!');
        return NUM(!two&&p<0.5?-t:t);
      }
      case 'F.INV': case 'F.INV.RT': case 'FINV': {
        if(args.length!==3||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const p=n(0),df1=n(1),df2=n(2);
        if(isErr(p))return p;if(isErr(df1))return df1;if(isErr(df2))return df2;
        const a=Math.trunc(df1)/2,b=Math.trunc(df2)/2,right=name!=='F.INV';
        if(a<0.5||b<0.5||!gammaShapeOK(a)||!gammaShapeOK(b)||p<0||p>1||
          (right?p===0:p===1))return new Err('#LICZBA!');
        if(right?p===1:p===0)return 0;
        // Invert the complementary beta variable directly for tiny right tails.
        const z=right?betaQuantile(b,a,p):betaQuantile(a,b,p);
        if(isErr(z))return z;
        const value=Math.exp(Math.log(b)-Math.log(a)+(right?-z:z));
        return value===0?new Err('#LICZBA!'):NUM(value);
      }
      case 'F.DIST': case 'F.DIST.RT': case 'FDIST': {
        const upper=name!=='F.DIST';
        if(args.length!==(upper?3:4)||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const x=n(0),df1=n(1),df2=n(2);
        if(isErr(x))return x;if(isErr(df1))return df1;if(isErr(df2))return df2;
        const a=Math.trunc(df1)/2,b=Math.trunc(df2)/2;
        if(x<0||a<0.5||b<0.5||!gammaShapeOK(a)||!gammaShapeOK(b))return new Err('#LICZBA!');
        const odds=Math.log(a)+Math.log(x)-Math.log(b),lx=-softplus(-odds),ly=-softplus(odds);
        if(upper)return betaProbability(a,b,lx,ly,true);
        const c=arg(3);if(isErr(c))return c;
        if(typeof c!=='boolean'&&typeof c!=='number'&&!(typeof c==='string'&&/^(true|false|prawda|fałsz)$/i.test(c)))return new Err('#ARG!');
        if(this.truthy(c))return betaProbability(a,b,lx,ly);
        if(x===0)return a<1?new Err('#LICZBA!'):a===1?1:0;
        return NUM(Math.exp(a*lx+b*ly-betaLog(a,b)-Math.log(x)));
      }
      case 'F.TEST': case 'FTEST': case 'T.TEST': case 'TTEST': {
        const isF=name==='F.TEST'||name==='FTEST';
        if(args.length!==(isF?2:4)||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const rawA=rng(0).flat(),rawB=rng(1).flat(),error=rawA.find(isErr)??rawB.find(isErr);
        if(error)return error;
        let tails=2,type=2;
        if(!isF){
          const t=n(2),k=n(3);if(isErr(t))return t;if(isErr(k))return k;
          tails=Math.trunc(t);type=Math.trunc(k);
          if(![1,2].includes(tails)||![1,2,3].includes(type))return new Err('#LICZBA!');
        }
        let A=rawA.filter((v):v is number=>typeof v==='number'),
            B=rawB.filter((v):v is number=>typeof v==='number');
        if(!isF&&type===1){
          // Do not shift pairings by independently filtering missing observations.
          if(rawA.length!==rawB.length)return new Err('#N/D!');
          A=[];B=[];
          for(let i=0;i<rawA.length;i++){
            const a=rawA[i],b=rawB[i];
            if(typeof a==='number'&&typeof b==='number'){A.push(a);B.push(b);}
            else if(typeof a==='number'||typeof b==='number')return new Err('#N/D!');
          }
        }
        const na=A.length,nb=B.length;
        if(na<2||nb<2)return new Err('#DZIEL/0!');
        const sa=sampleScale(A),sb=sampleScale(B);
        if(isF){
          const va=scaledSample(A,sa).variance,vb=scaledSample(B,sb).variance;
          if(!va||!vb)return new Err('#DZIEL/0!');
          const a=(na-1)/2,b=(nb-1)/2;
          const z=Math.log(a)-Math.log(b)+Math.log(va)-Math.log(vb)+2*(Math.log(sa)-Math.log(sb));
          const lx=-softplus(-z),ly=-softplus(z);
          const left=betaProbability(a,b,lx,ly),right=betaProbability(a,b,lx,ly,true);
          if(isErr(left))return left;if(isErr(right))return right;
          return Math.min(1,2*Math.min(left,right));
        }
        let df:number,stat:number;
        const scale=Math.max(sa,sb);
        if(type===1){
          const rawDifferences=A.map((a,i)=>a-B[i]);
          // A large common observation must not underflow other, much
          // smaller paired differences. Normalize the original inputs only
          // when a subtraction really overflows.
          const differences=rawDifferences.some(v=>!Number.isFinite(v))?
            A.map((a,i)=>Number.isFinite(rawDifferences[i])?rawDifferences[i]/scale:a/scale-B[i]/scale):
            rawDifferences;
          const ds=sampleScale(differences),s=scaledSample(differences,ds);
          if(!s.variance)return new Err('#DZIEL/0!');
          df=na-1;stat=Math.abs(s.mean)/Math.sqrt(s.variance/na);
        }else{
          // A shared origin keeps the difference of the means significant
          // even when a large translation would round both means.
          const origin=A[0],offsets=[...A,...B].map(v=>v-origin);
          const centeredScale=offsets.some(v=>!Number.isFinite(v))?scale:sampleScale(offsets);
          const a=scaledSample(A,centeredScale,origin),b=scaledSample(B,centeredScale,origin);
          const va=a.variance/na,vb=b.variance/nb;
          let se:number;
          if(type===2){
            df=na+nb-2;
            se=Math.sqrt(((na-1)*a.variance+(nb-1)*b.variance)/df*(1/na+1/nb));
          }else{
            const m=Math.max(va,vb);
            if(!m)return new Err('#DZIEL/0!');
            const u=va/m,v=vb/m;
            df=(u+v)**2/(u*u/(na-1)+v*v/(nb-1));
            se=Math.sqrt(va+vb);
          }
          if(!se)return new Err('#DZIEL/0!');
          stat=Math.abs(a.mean-b.mean)/se;
        }
        if(!Number.isFinite(df)||!gammaShapeOK(df/2))return new Err('#LICZBA!');
        const z=Math.log(df)-2*Math.log(stat);
        const p=betaProbability(df/2,0.5,-softplus(-z),-softplus(z));
        return isErr(p)?p:p*tails/2;
      }
      case 'EXPON.DIST': case 'EXPONDIST': {
        if (args.length !== 3) return new Err('#ARG!');
        const x = n(0), rate = n(1), cumulative = arg(2);
        if (isErr(x)) return x;
        if (isErr(rate)) return rate;
        if (isErr(cumulative)) return cumulative;
        if (x < 0 || rate <= 0) return new Err('#LICZBA!');
        if(this.truthy(cumulative))return -Math.expm1(-rate*x)||0;
        const decay=Math.exp(-rate*x);
        // Multiply in log space only for the exceptional case where the
        // decay underflowed before multiplying by a possibly large rate.
        return decay>=2**-1022?rate*decay:NUM(Math.exp(Math.log(rate)-rate*x));
      }
      case 'NORM.DIST': case 'NORMDIST': case 'NORM.S.DIST': case 'NORMSDIST': {
        const standard=name==='NORM.S.DIST'||name==='NORMSDIST';
        const legacyStandard=name==='NORMSDIST';
        if(args.length!==(legacyStandard?1:standard?2:4))return new Err('#ARG!');
        const value=n(0),mean=standard?0:n(1),sd=standard?1:n(2);
        if(isErr(value))return value;
        if(isErr(mean))return mean;
        if(isErr(sd))return sd;
        if(sd<=0)return new Err('#LICZBA!');
        const cumulative=legacyStandard?true:arg(standard?1:3);
        if(isErr(cumulative))return cumulative;
        if(typeof cumulative!=='boolean'&&typeof cumulative!=='number'&&
           !(typeof cumulative==='string'&&/^(true|false|prawda|fałsz)$/i.test(cumulative)))return new Err('#ARG!');
        const diff=value-mean;
        const z=Number.isFinite(diff)?diff/sd:value/sd-mean/sd;
        if(this.truthy(cumulative)){
          const tail=normalTail(Math.abs(z));
          return NUM(z<0?tail:1-tail);
        }
        return NUM(Math.exp(-z*z/2-Math.log(2*Math.PI)/2-Math.log(sd)));
      }
      case 'NORM.INV': case 'NORMINV': case 'NORM.S.INV': case 'NORMSINV': {
        const standard=name==='NORM.S.INV'||name==='NORMSINV';
        if(args.length!==(standard?1:3))return new Err('#ARG!');
        const p=n(0),mean=standard?0:n(1),sd=standard?1:n(2);
        if(isErr(p))return p;
        if(isErr(mean))return mean;
        if(isErr(sd))return sd;
        if(p<=0||p>=1||sd<=0)return new Err('#LICZBA!');
        const quantile=normalQuantile(p), product=sd*quantile;
        if(Number.isFinite(product))return NUM(mean+product);
        // The product can exceed binary64 even when its sum with mean fits.
        const scale=Math.max(Math.abs(mean),sd);
        return NUM((mean/scale+(sd/scale)*quantile)*scale);
      }
      case 'LOGNORM.DIST': case 'LOGNORMDIST': {
        const legacy=name==='LOGNORMDIST';
        if(args.length!==(legacy?3:4))return new Err('#ARG!');
        const x=n(0),mean=n(1),sd=n(2);
        if(isErr(x))return x;
        if(isErr(mean))return mean;
        if(isErr(sd))return sd;
        if(x<=0||sd<=0)return new Err('#LICZBA!');
        const cumulative=legacy?true:arg(3);
        if(isErr(cumulative))return cumulative;
        if(typeof cumulative!=='boolean'&&typeof cumulative!=='number'&&
           !(typeof cumulative==='string'&&/^(true|false|prawda|fałsz)$/i.test(cumulative)))return new Err('#ARG!');
        const lx=Math.log(x), z=(lx-mean)/sd;
        if(this.truthy(cumulative)){
          const tail=normalTail(Math.abs(z));
          return NUM(z<0?tail:1-tail);
        }
        return NUM(Math.exp(-z*z/2-Math.log(2*Math.PI)/2-Math.log(sd)-lx));
      }
      case 'LOGNORM.INV': case 'LOGINV': {
        if(args.length!==3)return new Err('#ARG!');
        const p=n(0),mean=n(1),sd=n(2);
        if(isErr(p))return p;
        if(isErr(mean))return mean;
        if(isErr(sd))return sd;
        if(p<=0||p>=1||sd<=0)return new Err('#LICZBA!');
        return NUM(Math.exp(mean+sd*normalQuantile(p)));
      }
      case 'WEIBULL.DIST': case 'WEIBULL': {
        if(args.length!==4)return new Err('#ARG!');
        const x=n(0),a=n(1),b=n(2);
        if(isErr(x))return x;
        if(isErr(a))return a;
        if(isErr(b))return b;
        if(x<0||a<=0||b<=0)return new Err('#LICZBA!');
        const cumulative=arg(3);
        if(isErr(cumulative))return cumulative;
        if(typeof cumulative!=='boolean'&&typeof cumulative!=='number'&&
           !(typeof cumulative==='string'&&/^(true|false|prawda|fałsz)$/i.test(cumulative)))return new Err('#ARG!');
        if(x===0)return this.truthy(cumulative)?0:a===1?NUM(1/b):a>1?0:new Err('#LICZBA!');
        const relative=(x-b)/b;
        const ratio=Math.abs(relative)<0.5?Math.log1p(relative):Math.log(x)-Math.log(b), power=Math.exp(a*ratio);
        if(this.truthy(cumulative))return -Math.expm1(-power)||0;
        if(power===Infinity)return 0;
        return NUM(Math.exp(Math.log(a)-Math.log(b)+(a-1)*ratio-power));
      }
      case 'CONFIDENCE.T': {
        if(args.length!==3||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const alpha=n(0),sd=n(1),size=n(2);
        if(isErr(alpha))return alpha;if(isErr(sd))return sd;if(isErr(size))return size;
        const count=Math.trunc(size),df=count-1;
        if(alpha<=0||alpha>=1||sd<=0||count<1||df>200000)return new Err('#LICZBA!');
        if(count===1)return new Err('#DZIEL/0!');
        const z=betaQuantile(df/2,0.5,alpha);if(isErr(z))return z;
        return NUM(Math.exp(Math.log(sd)-0.5*Math.log(count)+0.5*(Math.log(df)-z)));
      }
      case 'CONFIDENCE.NORM': case 'CONFIDENCE': {
        if(args.length!==3)return new Err('#ARG!');
        const alpha=n(0),sd=n(1),size=n(2);
        if(isErr(alpha))return alpha;
        if(isErr(sd))return sd;
        if(isErr(size))return size;
        if(alpha<=0||alpha>=1||sd<=0||size<1||alpha/2===0)return new Err('#LICZBA!');
        return NUM(scaledRatio(-normalQuantile(alpha/2),sd,Math.sqrt(Math.trunc(size))));
      }
      case 'BAHTTEXT': {
        if(args.length!==1)return new Err('#ARG!');
        const amount=n(0);if(isErr(amount))return amount;
        const rounded=roundDecimal(amount,2,'ROUND');if(isErr(rounded))return rounded;
        return bahtText(rounded)??new Err('#LICZBA!');
      }
      case 'BESSELJ': case 'BESSELI': case 'BESSELK': case 'BESSELY': {
        if(args.length!==2||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const x=n(0),order=n(1);if(isErr(x))return x;if(isErr(order))return order;
        return NUM(bessel(name,x,order));
      }
      case 'CONVERT': {
        if(args.length!==3||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const value=n(0),from=arg(1),to=arg(2);
        if(isErr(value))return value;if(isErr(from))return from;if(isErr(to))return to;
        if(typeof from!=='string'||typeof to!=='string')return new Err('#ARG!');
        const converted=convertUnit(value,from,to);
        return converted===undefined?new Err('#N/D!'):NUM(converted);
      }
      case 'EUROCONVERT': {
        if(args.length<3||args.length>5||args.slice(0,3).some(a=>a.t==='omitted'))return new Err('#ARG!');
        const value=n(0),from=arg(1),to=arg(2);
        if(isErr(value))return value;if(isErr(from))return from;if(isErr(to))return to;
        if(typeof from!=='string'||typeof to!=='string')return new Err('#ARG!');
        const a=euroRate(from),b=euroRate(to);if(!a||!b)return new Err('#ARG!');
        const full=args[3]&&args[3].t!=='omitted'?arg(3):false;
        if(isErr(full))return full;
        if(typeof full==='string'&&!/^(true|false|prawda|fałsz)$/i.test(full))return new Err('#ARG!');
        const precision=args[4]&&args[4].t!=='omitted'?n(4):undefined;
        if(isErr(precision))return precision;
        if(precision!==undefined&&(!Number.isInteger(precision)||precision<3))return new Err('#ARG!');
        if(from.toUpperCase()===to.toUpperCase())return value;
        let euros=value/a[0];
        if(a[0]!==1&&precision!==undefined&&precision<=15)euros=Number(euros.toPrecision(precision));
        const converted=precision===undefined?value*(b[0]/a[0]):euros*b[0];
        return Number.isFinite(converted)?this.truthy(full)?converted:roundDecimal(converted,b[1],'ROUND'):new Err('#LICZBA!');
      }
      case 'FISHER': case 'FISHERINV': case 'PHI': case 'GAUSS': {
        if(args.length!==1||args[0].t==='omitted')return new Err('#ARG!');
        const x=n(0); if (isErr(x)) return x;
        if (name==='FISHER') return NUM(Math.atanh(x));
        if (name==='FISHERINV') return Math.tanh(x);
        const density = Math.exp(-x*x/2)/Math.sqrt(2*Math.PI);
        if (name==='PHI') return density;
        if (Math.abs(x)>9) return Math.sign(x)/2;
        let term=x, sum=x;
        for (let k=3;k<501;k+=2) {
          term *= x*x/k;
          if (sum+term===sum) break;
          sum += term;
        }
        return sum*density;
      }
      case 'LINEST': case 'LOGEST': case 'TREND': case 'GROWTH': {
        if(args.length<1||args.length>4||args[0].t==='omitted')return new Err('#ARG!');
        const estimates=name==='LINEST'||name==='LOGEST', exponential=name==='LOGEST'||name==='GROWTH';
        const yGrid=rng(0),ys=yGrid.flat(),known=args[1]&&args[1].t!=='omitted'?rng(1):yGrid.map((row,r)=>row.map((_,c)=>r*row.length+c+1));
        const xs=known.flat();
        if(!xs.length||!ys.length)return new Err('#N/D!');
        if(yGrid.length>1&&yGrid[0].length>1)return new Err('#ARG!');
        const single=xs.length===ys.length&&(known.length===1||known[0].length===1);
        // Keep the established single-predictor TREND/GROWTH behavior.
        const newX=!estimates&&args[2]&&args[2].t!=='omitted'?rng(2):known;
        if(estimates||!single){
          const error=xs.find(isErr)??ys.find(isErr);if(error)return error;
          if(xs.some(x=>typeof x!=='number')||ys.some(y=>typeof y!=='number'))return new Err('#ARG!');
          if(exponential&&(ys as number[]).some(y=>y<=0))return new Err('#LICZBA!');
          const vertical=yGrid.length>1||yGrid[0].length===1;
          const rows=single?xs.map(x=>[x]):vertical?known:transpose(known);
          if(rows.length!==ys.length||!rows[0]?.length)return new Err('#N/D!');
          const intArg=estimates?2:3;
          const intercept=args[intArg]&&args[intArg].t!=='omitted'?arg(intArg):true;if(isErr(intercept))return intercept;
          const fitIntercept=this.truthy(intercept),yy=exponential?(ys as number[]).map(Math.log):ys as number[];
          const fit=fitRegression(rows as number[][],yy,fitIntercept);
          if(!fit)return new Err('#LICZBA!');
          const result=(v:number)=>NUM(exponential?Math.exp(v):v);
          if(estimates){
            const coefficients=[...fit.coefficients].reverse().map(result);
            const first=[...coefficients,result(fit.intercept)];
            const extra=args[3]&&args[3].t!=='omitted'?arg(3):false;if(isErr(extra))return extra;
            if(!this.truthy(extra))return [first];
            const stat=(v:number)=>Number.isNaN(v)?new Err('#DZIEL/0!'):NUM(v);
            const pad=(a:Val,b:Val):Val[]=>[a,b,...Array.from({length:coefficients.length-1},()=>new Err('#N/D!'))];
            return [first,[...fit.standardErrors].reverse().map(stat).concat([fitIntercept?stat(fit.interceptError):new Err('#N/D!')]),
              pad(stat(fit.r2),stat(fit.standardError)),pad(stat(fit.f),fit.df),pad(stat(fit.ssreg),stat(fit.ssres))];
          }
          const predict=(row:Val[]):Val=>{
            const err=row.find(isErr);if(err)return err;
            if(row.length!==rows[0].length||row.some(v=>typeof v!=='number'))return new Err('#ARG!');
            return result(fit.predict(row as number[]));
          };
          const newRows=vertical?newX:transpose(newX);
          if(newRows.some(row=>row.length!==rows[0].length))return new Err('#N/D!');
          const predictions=newRows.map(row=>[predict(row)]);
          return vertical?predictions:transpose(predictions);
        }
        const err=xs.find(isErr)??ys.find(isErr);if(err)return err;
        if(xs.some(x=>typeof x!=='number')||ys.some(y=>typeof y!=='number'))return new Err('#ARG!');
        const growth=name==='GROWTH',xx=xs as number[],rawY=ys as number[];
        if(growth&&rawY.some(y=>y<=0))return new Err('#LICZBA!');
        const yy=growth?rawY.map(Math.log):rawY;
        const intercept=args[3]&&args[3].t!=='omitted'?arg(3):true;if(isErr(intercept))return intercept;
        const fitIntercept=this.truthy(intercept),sx=xx.reduce((m,v)=>Math.max(m,Math.abs(v)),0),
          sy=yy.reduce((m,v)=>Math.max(m,Math.abs(v)),0)||1;
        if(!sx)return new Err('#DZIEL/0!');
        const nx=xx.map(x=>x/sx),ny=yy.map(y=>y/sy);
        const mx=fitIntercept?stableSum(nx,nx.length):0,my=fitIntercept?stableSum(ny,ny.length):0;
        const sxx=stableSum(nx.map(x=>(x-mx)**2)),sxy=stableSum(nx.map((x,i)=>(x-mx)*(ny[i]-my)));
        if(!sxx)return new Err('#DZIEL/0!');
        const slope=sxy/sxx;
        return newX.map(row=>row.map(v=>{
          if(isErr(v))return v;if(typeof v!=='number')return new Err('#ARG!');
          const prediction=(my+slope*(v/sx-mx))*sy;
          return NUM(growth?Math.exp(prediction):prediction);
        }));
      }
      case 'CORREL': case 'PEARSON': case 'SLOPE': case 'INTERCEPT': case 'RSQ':
      case 'COVAR': case 'COVARIANCE.S': case 'STEYX': case 'FORECAST': case 'SUMX2MY2': case 'SUMX2PY2': case 'SUMXMY2': {
        const offset = name === 'FORECAST' ? 1 : 0;
        if (args.length !== offset+2) return new Err('#ARG!');
        const a = rng(offset).flat(), b = rng(offset+1).flat();
        if (a.length !== b.length) return new Err('#N/D!');
        const error = a.find(isErr) ?? b.find(isErr); if (error) return error;
        const xs:number[] = [], ys:number[] = [];
        for (let i=0;i<a.length;i++) {
          const x=b[i],y=a[i];
          if (typeof x==='number' && typeof y==='number') {xs.push(x); ys.push(y);}
        }
        if (name.startsWith('SUMX')) return NUM(pairedSquareSum(xs,ys,name));
        if (!xs.length) return new Err('#DZIEL/0!');
        if(name==='CORREL'||name==='PEARSON'||name==='RSQ'){
          // Center each axis before scaling to retain close distinctions at
          // large magnitudes; scale first only when subtraction overflows.
          const normalize=(values:number[])=>{
            const first=values[0],diffs=values.map(v=>v-first);
            const overflow=diffs.some(v=>!Number.isFinite(v));
            const chosen=overflow?values:diffs;
            const scale=chosen.reduce((m,v)=>Math.max(m,Math.abs(v)),0);
            if(!scale)return;
            const deltas=overflow?values.map(v=>v/scale-first/scale):diffs.map(v=>v/scale);
            const avg=stableSum(deltas,deltas.length);
            return deltas.map(v=>v-avg);
          };
          const x=normalize(xs),y=normalize(ys);
          if(!x||!y)return new Err('#DZIEL/0!');
          const xx=stableSum(x.map(v=>v*v)),yy=stableSum(y.map(v=>v*v));
          if(!xx||!yy)return new Err('#DZIEL/0!');
          const xy=stableSum(x.map((v,i)=>v*y[i]));
          const r=Math.max(-1,Math.min(1,xy/Math.sqrt(xx)/Math.sqrt(yy)));
          return NUM(name==='RSQ'?r*r:r);
        }
        // Fit on independently centered and scaled axes. Avoid squaring
        // raw values (overflow/underflow) and preserve small differences at
        // large offsets by subtracting the first observation before scaling.
        const axis=(values:number[])=>{
          const origin=values[0],diffs=values.map(v=>v-origin),overflow=diffs.some(v=>!Number.isFinite(v));
          const size=(overflow?values:diffs).reduce((m,v)=>Math.max(m,Math.abs(v)),0);
          const scale=size||Math.abs(origin)||1;
          const relative=(v:number)=>{const d=v-origin;return Number.isFinite(d)?d/scale:v/scale-origin/scale;};
          const deltas=values.map(relative),center=stableSum(deltas,deltas.length);
          return {origin,scale,center,relative,centered:deltas.map(v=>v-center)};
        };
        const x=axis(xs),y=axis(ys);
        if(name==='COVAR'||name==='COVARIANCE.S'){
          const divisor=xs.length-(name==='COVARIANCE.S'?1:0);
          if(divisor<1)return new Err('#DZIEL/0!');
          const covariance=stableSum(x.centered.map((v,i)=>v*y.centered[i]),divisor);
          return NUM(stableProduct([covariance,x.scale,y.scale]));
        }
        const xx=stableSum(x.centered.map(v=>v*v));if(!xx)return new Err('#DZIEL/0!');
        const slope=stableSum(x.centered.map((v,i)=>v*y.centered[i]))/xx;
        if(name==='STEYX'){
          if(xs.length<3)return new Err('#DZIEL/0!');
          const squared=y.centered.map((v,i)=>(v-slope*x.centered[i])**2);
          return NUM(Math.sqrt(stableSum(squared,squared.length-2))*y.scale);
        }
        if(name==='SLOPE'){
          if(!slope)return 0;
          const ratio=y.scale/x.scale;
          return NUM(Number.isFinite(ratio)&&ratio!==0?slope*ratio:(slope*y.scale)/x.scale);
        }
        if(name==='FORECAST'||name==='INTERCEPT'){
          const input=name==='FORECAST'?n(0):0;if(isErr(input))return input;
          if(!slope)return NUM(stableSum(ys,ys.length));
          // Add the scaled y-origin after fitting to avoid overflowing the
          // raw difference between opposite-sign observations.
          const predicted=stableSum([y.origin/y.scale,y.center,slope*(x.relative(input)-x.center)]);
          return NUM(predicted*y.scale);
        }
        return new Err('#NAZWA?');
      }
      case 'DSUM': case 'DAVERAGE': case 'DCOUNT': case 'DCOUNTA':
      case 'DGET': case 'DMIN': case 'DMAX': case 'DPRODUCT':
      case 'DVAR': case 'DVARP': case 'DSTDEV': case 'DSTDEVP': {
        if(args.length!==3||args[0].t==='omitted'||args[2].t==='omitted')return new Err('#ARG!');
        const database=rng(0),criteria=rng(2),field=arg(1);
        if(isErr(field))return field;
        if(!database[0]?.length||!criteria[0]?.length||criteria.length<2)return new Err('#ARG!');
        const header=database[0],headerError=header.find(isErr)??criteria[0].find(isErr);if(headerError)return headerError;
        const findCol=(v:Val)=>typeof v==='string'?header.findIndex(h=>typeof h==='string'&&h.toLowerCase()===v.toLowerCase()):-1;
        const omitted=args[1].t==='omitted';
        const countKind=name==='DCOUNT'||name==='DCOUNTA';
        const col=omitted&&countKind?-1:typeof field==='number'&&Number.isInteger(field)?field-1:findCol(field);
        if(col<0&&!(omitted&&countKind)||col>=header.length)return new Err('#ARG!');
        if((database.length-1)*(criteria.length-1)*criteria[0].length>2097152)return new Err('#LICZBA!');
        const cols=criteria[0].map(findCol),rules:{col:number;test:(v:Val)=>boolean}[][]=[];
        for(const row of criteria.slice(1)){
          const tests:{col:number;test:(v:Val)=>boolean}[]=[];
          for(let i=0;i<row.length;i++){
            const v=row[i];if(isErr(v))return v;if(v===null||v==='')continue;
            if(cols[i]<0)return new Err('#ARG!'); // formula criteria require a separate evaluator
            const c=typeof v==='string'&&!/^[<>=]|[*?~]/.test(v)?v+'*':v;
            tests.push({col:cols[i],test:criterion(c)});
          }
          rules.push(tests);
        }
        const records=database.slice(1).filter(row=>rules.some(tests=>tests.every(({col,test})=>test(row[col]))));
        if(omitted)return records.length;
        const values=records.map(row=>row[col]);
        if(name==='DGET')return values.length===1?values[0]??0:new Err(values.length?'#LICZBA!':'#ARG!');
        if(name==='DCOUNTA')return values.filter(v=>v!==null).length;
        if(name==='DCOUNT')return values.filter(v=>typeof v==='number').length;
        const error=values.find(isErr);if(error)return error;
        const numbers=values.filter((v):v is number=>typeof v==='number');
        if(name==='DSUM')return stableSum(numbers);
        if(name==='DAVERAGE')return numbers.length?stableSum(numbers,numbers.length):new Err('#DZIEL/0!');
        if(name==='DMIN'||name==='DMAX')return numbers.length?numbers.reduce((a,b)=>name==='DMIN'?Math.min(a,b):Math.max(a,b)):0;
        if(name==='DPRODUCT')return numbers.length?NUM(stableProduct(numbers)):0;
        const population=name==='DVARP'||name==='DSTDEVP',divisor=numbers.length-(population?0:1);
        if(divisor<1)return new Err('#DZIEL/0!');
        const differences=numbers.map(v=>v-numbers[0]);
        const usable=differences.every(Number.isFinite)?differences:numbers;
        const scale=usable.reduce((m,v)=>Math.max(m,Math.abs(v)),0);
        if(!scale)return 0;
        const normalized=usable.map(v=>v/scale),mean=stableSum(normalized,normalized.length);
        const variance=stableSum(normalized.map(v=>(v-mean)**2),divisor);
        return NUM(name.startsWith('DSTDEV')?Math.sqrt(variance)*scale:stableProduct([variance,scale,scale]));
      }
      case 'COUNTIFS': { const ok = matchAll(0); return isErr(ok) ? ok : ok.length; }
      case 'SUMIFS': case 'AVERAGEIFS': case 'MAXIFS': case 'MINIFS': {
        if(!args[0])return new Err('#ARG!');
        if(this.invalidConditionalRef(args[0],si))return new Err('#ADR!');
        const target = rng(0), ok = matchAll(1, target);
        if (isErr(ok)) return ok;
        const sum = target.flat(), matches = ok.map(i => sum[i]);
        const error = matches.find(isErr);
        if (error) return error;
        const xs = matches.filter((v): v is number => typeof v === 'number');
        if (name === 'SUMIFS') return NUM(stableSum(xs));
        if (name === 'AVERAGEIFS') return xs.length ? NUM(stableSum(xs,xs.length)) : new Err('#DZIEL/0!');
        return xs.length ? (name === 'MAXIFS' ? xs.reduce((a,b) => Math.max(a,b)) : xs.reduce((a,b) => Math.min(a,b))) : 0;
      }
      // ---- logika i informacja
      case 'IFS': { if (args.length < 2 || args.length % 2 !== 0 || args.length > 254) return new Err('#ARG!'); for (let i = 0; i + 1 < args.length; i += 2) { const c = this.condition(arg(i)); if (isErr(c)) return c; if (c) return arg(i + 1); } return new Err('#N/D!'); }
      case 'SWITCH': {
        if (args.length < 3 || args.length > 254) return new Err('#ARG!');
        const v = arg(0); if (isErr(v)) return v;
        let i = 1;
        for (; i + 1 < args.length; i += 2) {
          const candidate = arg(i);
          if (isErr(candidate)) return candidate;
          if (compare(v, candidate, '=')) return arg(i + 1);
        }
        return i < args.length ? arg(i) : new Err('#N/D!');
      }
      case 'XOR': { const bs=this.logicalArguments(args,si);return isErr(bs)?bs:bs.filter(Boolean).length%2===1; }
      case 'TRUE': return args.length ? new Err('#ARG!') : true;
      case 'FALSE': return args.length ? new Err('#ARG!') : false;
      case 'NA': return new Err(args.length ? '#ARG!' : '#N/D!');
      case 'N': {
        if(args.length!==1)return new Err('#ARG!');
        const value=arg(0);
        return isErr(value)||typeof value==='number'?value:typeof value==='boolean'?Number(value):0;
      }
      case 'T': {
        if(args.length!==1)return new Err('#ARG!');
        const value=arg(0);
        return isErr(value)||typeof value==='string'?value:'';
      }
      case 'ISNUMBER': return args.length!==1||args[0].t==='omitted'?new Err('#ARG!'):typeof arg(0) === 'number';
      case 'ISTEXT': return args.length!==1||args[0].t==='omitted'?new Err('#ARG!'):typeof arg(0) === 'string';
      case 'ISBLANK': {
        if (args.length !== 1) return new Err('#ARG!');
        const a = this.metadataRef(args[0],si);
        if (a.t === 'ref') { const index = this.sheetIdx(a.sheet,si); if (index < 0) return false; const cell = getCell(this.wb.sheets[index],a.r,a.c); if (cell?.f !== undefined || cell?.v !== undefined) return false; if (this.spillOf(index).has(`${a.r},${a.c}`)) return false; }
        return arg(0) === null;
      }
      case 'CELL': {
        // Unlike a desktop active-cell global, an explicit reference is
        // deterministic in saved workbooks and during recalculation.
        if(args.length!==2)return new Err('#ARG!');
        const info=arg(0);if(isErr(info))return info;if(typeof info!=='string')return new Err('#ARG!');
        const a=this.metadataRef(args[1],si);
        if(a.t!=='ref'&&a.t!=='range')return new Err('#ADR!');
        const index=this.sheetIdx(a.sheet,si);if(index<0)return new Err('#ADR!');
        const r=a.t==='ref'?a.r:a.r1,c=a.t==='ref'?a.c:a.c1;
        const sh=this.wb.sheets[index],cell=getCell(sh,r,c);
        const kind=info.toLowerCase(),fmt=cell?.s?.fmt??'';
        if(kind==='row'||kind==='wiersz')return r+1;
        if(kind==='col'||kind==='kolumna')return c+1;
        if(kind==='address'||kind==='adres')return (index===si?'':sheetPrefix(sh.name))+'$'+colName(c)+'$'+(r+1);
        if(kind==='contents'||kind==='zawartość')return this.value(index,r,c)??0;
        if(kind==='type'||kind==='typ')return cell?.f!==undefined||cell?.error?'v':typeof cell?.v==='string'?'l':
          cell?.v!==undefined||this.spillOf(index).has(r+','+c)?'v':'b';
        if(kind==='color'||kind==='kolor')return /\[(?:black|blue|cyan|green|magenta|red|white|yellow|color\s*\d+)\]/i.test(fmtSections(fmt)[1]??'')?1:0;
        if(kind==='parentheses')return /\([^)]*[0#?][^)]*\)/.test(fmt)?1:0;
        if(kind==='protect')return 1;
        if(kind==='prefix'){
          if(typeof cell?.v!=='string'||cell.f!==undefined)return '';
          return cell.s?.align==='right'?'"':cell.s?.align==='center'?'^':"'";
        }
        // File paths, active cell, font-relative widths and complete Excel
        // format-code metadata are not represented by the workbook model.
        return new Err('#ARG!');
      }
      case 'HYPERLINK': {
        if (args.length < 1 || args.length > 2) return new Err('#ARG!');
        return this.scalar(this.ev(args[args.length - 1], si));
      }
      case 'LINKTARGET__': return args.length ? this.scalar(this.ev(args[0], si)) : new Err('#ARG!'); // adres dla edytora, nie dla użytkownika
      case 'FORMULATEXT': {
        if(args.length!==1)return new Err('#ARG!');
        const a=this.metadataRef(args[0],si);
        if(a.t!=='ref'&&a.t!=='range')return new Err('#N/D!');
        const index=this.sheetIdx(a.sheet,si);
        if(index<0)return new Err('#N/D!');
        const formula=getCell(this.wb.sheets[index],a.t==='ref'?a.r:a.r1,a.t==='ref'?a.c:a.c1)?.f;
        return formula===undefined||formula.length>8192?new Err('#N/D!'):'='+formula;
      }
      case 'ISREF': {
        if (args.length !== 1) return new Err('#ARG!');
        const a = this.metadataRef(args[0],si);
        return (a.t === 'ref' || a.t === 'range') && this.sheetIdx(a.sheet,si) >= 0;
      }
      case 'ISFORMULA': {
        if (args.length !== 1) return new Err('#ARG!');
        const a = this.metadataRef(args[0],si);
        if (a.t === 'badref') return new Err('#ADR!');
        if (a.t !== 'ref' && a.t !== 'range') return new Err('#ARG!');
        const index = this.sheetIdx(a.sheet,si);
        if (index < 0) return new Err('#ADR!');
        return getCell(this.wb.sheets[index],a.t === 'ref' ? a.r : a.r1,a.t === 'ref' ? a.c : a.c1)?.f !== undefined;
      }
      case 'TYPE': {
        if (args.length !== 1) return new Err('#ARG!');
        const value = this.ev(args[0], si);
        if (Array.isArray(value)) return 64;
        if (isErr(value) || (value as unknown) instanceof Lambda) return 16;
        return typeof value === 'string' ? 2 : typeof value === 'boolean' ? 4 : 1;
      }
      case 'ERROR.TYPE': {
        if (args.length !== 1) return new Err('#ARG!');
        const value = arg(0);
        if (!isErr(value)) return new Err('#N/D!');
        switch (value.code) {
          case '#ZERO!': return 1;
          case '#DZIEL/0!': return 2;
          case '#ARG!': case '#WARTOŚĆ!': return 3;
          case '#ADR!': case '#REF!': return 4;
          case '#NAZWA?': return 5;
          case '#LICZBA!': return 6;
          case '#N/D!': return 7;
          case '#ROZLANIE!': return 9;
          case '#CALC!': return 14;
          default: return new Err('#N/D!');
        }
      }
      case 'N': case 'T': {
        if (args.length !== 1) return new Err('#ARG!');
        const v = arg(0);
        if (isErr(v)) return v;
        if (name === 'T') return typeof v === 'string' ? v : '';
        return typeof v === 'number' ? v : typeof v === 'boolean' ? Number(v) : 0;
      }
      case 'ISERROR': return args.length!==1||args[0].t==='omitted'?new Err('#ARG!'):isErr(arg(0));
      case 'ISNA': return args.length!==1||args[0].t==='omitted'?new Err('#ARG!'):isNa(arg(0));
      case 'ISLOGICAL': return args.length!==1||args[0].t==='omitted'?new Err('#ARG!'):typeof arg(0) === 'boolean';
      case 'ISEVEN': case 'ISODD': { const x = n(0); return isErr(x) ? x : (Math.floor(Math.abs(x)) % 2 === 0) === (name === 'ISEVEN'); }
      // ---- tekst
      case 'FIND': case 'SEARCH': {
        if (args.length < 2 || args.length > 3) return new Err('#ARG!');
        const needle = arg(0), value = arg(1), from = n(2, 1);
        if (isErr(needle)) return needle;
        if (isErr(value)) return value;
        if (isErr(from)) return from;
        const f = this.str(needle),t=this.str(value),chars=Array.from(t),start=Math.trunc(from)-1;
        if(start<0||start>chars.length)return new Err('#ARG!');
        // Both internal search paths return UTF-16 offsets; convert the
        // requested position and final answer to Unicode character indices.
        const offset=chars.slice(0,start).join('').length;
        const index=name==='FIND'?t.indexOf(f,offset):searchWildcard(f,t,offset);
        if(isErr(index))return index;
        return index<0?new Err('#ARG!'):Array.from(t.slice(0,index)).length+1;
      }
      case 'SUBSTITUTE': case 'REPLACE': {
        if (args.length < (name === 'REPLACE' ? 4 : 3) || args.length > 4) return new Err('#ARG!');
        const value = arg(0);
        if (isErr(value)) return value;
        const text = this.str(value);
        if (name === 'REPLACE') {
          const start = n(1), count = n(2), replacement = arg(3);
          if (isErr(start)) return start;
          if (isErr(count)) return count;
          if (isErr(replacement)) return replacement;
          if (start < 1 || count < 0) return new Err('#ARG!');
          const offset=Math.trunc(start)-1,chars=Array.from(text);
          const prefix=chars.slice(0,offset).join(''),suffix=chars.slice(offset+Math.trunc(count)).join(''),inserted=this.str(replacement);
          if (prefix.length + suffix.length + inserted.length > 32767) return new Err('#ARG!');
          return prefix + inserted + suffix;
        }
        const occurrenceSpecified=!!args[3]&&args[3].t!=='omitted';
        const source = arg(1), replacement = arg(2), which = occurrenceSpecified?n(3,1):1;
        if (isErr(source)) return source;
        if (isErr(replacement)) return replacement;
        if (isErr(which)) return which;
        if (which < 1) return new Err('#ARG!');
        const a = this.str(source), b = this.str(replacement);
        if (!a) return text;
        let offset = 0, output = '', occurrence = 0;
        for (;;) {
          const index = text.indexOf(a, offset);
          if (index < 0) break;
          const replace = !occurrenceSpecified || ++occurrence === Math.trunc(which);
          output += text.slice(offset,index) + (replace ? b : a);
          if (output.length > 32767) return new Err('#ARG!');
          offset = index + a.length;
          if (replace && occurrenceSpecified) break;
        }
        return output.length + text.length - offset > 32767 ? new Err('#ARG!') : output + text.slice(offset);
      }
      case 'CLEAN': {
        if(args.length!==1)return new Err('#ARG!');
        const value = arg(0);
        return isErr(value) ? value : this.str(value).replace(/[\x00-\x1f]/g, '');
      }
      case 'REPT': {
        if(args.length!==2)return new Err('#ARG!');
        const k = n(1), value = arg(0);
        if (isErr(k)) return k;
        if (isErr(value)) return value;
        const text = this.str(value);
        if (k < 0 || !Number.isFinite(k) || text.length * Math.trunc(k) > 32767) return new Err('#ARG!');
        return text ? text.repeat(Math.trunc(k)) : '';
      }
      case 'PROPER': case 'EXACT': {
        if (args.length !== (name==='EXACT'?2:1)) return new Err('#ARG!');
        const value = arg(0);
        if (isErr(value)) return value;
        if (name === 'PROPER') return this.str(value).toLowerCase().replace(/(^|[^\p{L}\p{M}])(\p{L})/gu, (_, a, b) => a + b.toUpperCase());
        const other = arg(1);
        return isErr(other) ? other : this.str(value) === this.str(other);
      }
      case 'TEXTJOIN': {
        if (args.length < 3 || args.length > 254 || args.slice(0,3).some(a=>a.t==='omitted')) return new Err('#ARG!');
        const separator = arg(0), skip = arg(1);
        if (isErr(separator)) return separator;
        if (isErr(skip)) return skip;
        return this.joinText(args.slice(2),si,this.str(separator),this.truthy(skip));
      }
      case 'COMPLEX': {
        if(args.length<2||args.length>3||args.slice(0,2).some(a=>a.t==='omitted'))return new Err('#ARG!');
        const re=n(0),im=n(1);if(isErr(re))return re;if(isErr(im))return im;
        const suffix=args[2]?arg(2):'i';
        if(isErr(suffix))return suffix;
        if(suffix!=='i'&&suffix!=='j')return new Err('#ARG!');
        return complexText(re,im,suffix);
      }
      case 'IMREAL': case 'IMAGINARY': case 'IMABS': case 'IMARGUMENT': case 'IMCONJUGATE': {
        if(args.length!==1)return new Err('#ARG!');
        const z=parseComplex(arg(0));if(isErr(z))return z;
        if(name==='IMREAL')return z.re;
        if(name==='IMAGINARY')return z.im;
        if(name==='IMABS')return NUM(Math.hypot(z.re,z.im));
        if(name==='IMARGUMENT')return !z.re&&!z.im?new Err('#DZIEL/0!'):Math.atan2(z.im,z.re);
        return complexText(z.re,-z.im,z.suffix);
      }
      case 'IMSUM': case 'IMPRODUCT': case 'IMSUB': case 'IMDIV': {
        const variadic=name==='IMSUM'||name==='IMPRODUCT';
        if(variadic?(args.length<1||args.length>255):args.length!==2)return new Err('#ARG!');
        let suffix:'i'|'j'|undefined;
        const realTerms:number[]=[],imaginaryTerms:number[]=[];
        let re=name==='IMPRODUCT'?1:0, im=0, first=true;
        for(let i=0;i<args.length;i++) for(const raw of variadic?this.cells(args[i],si):[arg(i)]){
          const z=parseComplex(raw);if(isErr(z))return z;
          if(typeof raw==='string'&&/[ij]$/.test(raw.trim())){
            if(suffix&&suffix!==z.suffix)return new Err('#ARG!');
            suffix=z.suffix;
          }
          if(name==='IMSUM'){realTerms.push(z.re);imaginaryTerms.push(z.im);}
          else if(name==='IMPRODUCT'){const r=re*z.re-im*z.im;im=re*z.im+im*z.re;re=r;}
          else if(first){re=z.re;im=z.im;}
          else if(name==='IMSUB'){re-=z.re;im-=z.im;}
          else {
            const scale=Math.max(Math.abs(z.re),Math.abs(z.im));
            if(!scale)return new Err('#LICZBA!');
            const a=z.re/scale,b=z.im/scale,d=a*a+b*b,x=re/scale,y=im/scale;
            const real=(x*a+y*b)/d,imag=(y*a-x*b)/d;
            if(Number.isFinite(real)&&Number.isFinite(imag)){re=real;im=imag;}
            else {
              // Normalize both operands so neither intermediate numerator
              // nor the magnitude ratio can overflow before division.
              const top=Math.max(Math.abs(re),Math.abs(im));
              if(!top){re=0;im=0;}
              else {
                const u=re/top,v=im/top;
                re=scaledRatio((u*a+v*b)/d,top,scale);
                im=scaledRatio((v*a-u*b)/d,top,scale);
              }
            }
          }
          first=false;
          if(!Number.isFinite(re)||!Number.isFinite(im))return new Err('#LICZBA!');
        }
        if(name==='IMSUM')return complexText(stableSum(realTerms),stableSum(imaginaryTerms),suffix??'i');
        return complexText(re,im,suffix??'i');
      }
      case 'IMLN': case 'IMLOG10': case 'IMLOG2': case 'IMEXP': {
        if(args.length!==1)return new Err('#ARG!');
        const z=parseComplex(arg(0));if(isErr(z))return z;
        if(name==='IMEXP'){
          const m=Math.exp(z.re);
          const component=(v:number)=>!v?0:Number.isFinite(m)&&m>=2**-1022?m*v:Math.sign(v)*Math.exp(z.re+Math.log(Math.abs(v)));
          return complexText(component(Math.cos(z.im)),component(Math.sin(z.im)),z.suffix);
        }
        const m=Math.max(Math.abs(z.re),Math.abs(z.im));
        if(!m)return new Err('#LICZBA!');
        const divisor=name==='IMLOG10'?Math.LN10:name==='IMLOG2'?Math.LN2:1;
        return complexText((Math.log(m)+Math.log(Math.hypot(z.re/m,z.im/m)))/divisor,Math.atan2(z.im,z.re)/divisor,z.suffix);
      }
      case 'IMSQRT': case 'IMPOWER': case 'IMSIN': case 'IMCOS': case 'IMSINH': case 'IMCOSH': case 'IMTAN': {
        if(args.length!==(name==='IMPOWER'?2:1))return new Err('#ARG!');
        const z=parseComplex(arg(0));if(isErr(z))return z;
        const {re:a,im:b,suffix}=z;
        if(name==='IMSQRT'){
          if(!b)return a<0?complexText(0,Math.sqrt(-a),suffix):complexText(Math.sqrt(a),0,suffix);
          const m=Math.max(Math.abs(a),Math.abs(b)), h=Math.hypot(a/m,b/m);
          const t=Math.sqrt(m)*Math.sqrt((h+Math.abs(a)/m)/2);
          return a>=0?complexText(t,b/(2*t),suffix):complexText(Math.abs(b)/(2*t),Math.sign(b)*t,suffix);
        }
        if(name==='IMPOWER'){
          const p=n(1);if(isErr(p))return p;
          if(!a&&!b)return p>0?'0':new Err('#LICZBA!');
          if(p===0)return '1';if(p===1)return complexText(a,b,suffix);
          if(!b&&a>0)return complexText(Math.pow(a,p),0,suffix);
          const m=Math.max(Math.abs(a),Math.abs(b));
          const logRadius=p*(Math.log(m)+Math.log(Math.hypot(a/m,b/m))),angle=p*Math.atan2(b,a);
          const radius=Math.exp(logRadius);
          const component=(v:number)=>!v?0:Number.isFinite(radius)&&radius>=2**-1022?
            radius*v:Math.sign(v)*Math.exp(logRadius+Math.log(Math.abs(v)));
          if(!Number.isFinite(angle))return new Err('#LICZBA!');
          return complexText(component(Math.cos(angle)),component(Math.sin(angle)),suffix);
        }
        const hyperbolicProduct=(factor:number,x:number,sinh:boolean)=>{
          if(!factor)return 0;
          const h=sinh?Math.sinh(x):Math.cosh(x);
          if(Number.isFinite(h))return factor*h;
          // In the overflow region exp(-2*|x|) is negligible, so each
          // component can be evaluated before their common magnitude.
          return Math.sign(factor)*(sinh?Math.sign(x):1)*Math.exp(Math.abs(x)-Math.LN2+Math.log(Math.abs(factor)));
        };
        if(name==='IMSIN')return complexText(hyperbolicProduct(Math.sin(a),b,false),hyperbolicProduct(Math.cos(a),b,true),suffix);
        if(name==='IMCOS')return complexText(hyperbolicProduct(Math.cos(a),b,false),hyperbolicProduct(-Math.sin(a),b,true),suffix);
        if(name==='IMSINH')return complexText(hyperbolicProduct(Math.cos(b),a,true),hyperbolicProduct(Math.sin(b),a,false),suffix);
        if(name==='IMCOSH')return complexText(hyperbolicProduct(Math.cos(b),a,false),hyperbolicProduct(Math.sin(b),a,true),suffix);
        if(!b)return complexText(Math.tan(a),0,suffix);
        // Divide numerator and denominator by exp(2|b|) to avoid cosh overflow.
        const t=Math.exp(-2*Math.abs(b)),delta=-Math.expm1(-2*Math.abs(b)),cos=Math.cos(a),sin=Math.sin(a);
        // Rewrite the denominator as nonnegative squares. The direct
        // 1+t²+2t*cos(2a) loses all significant digits near tangent poles.
        const den=delta*delta+4*t*cos*cos;
        if(!den)return new Err('#LICZBA!');
        return complexText(4*t*sin*cos/den,Math.sign(b)*(-Math.expm1(-4*Math.abs(b)))/den,suffix);
      }
      case 'IMCOT': case 'IMSEC': case 'IMCSC': case 'IMSECH': case 'IMCSCH': {
        if(args.length!==1)return new Err('#ARG!');
        const z=parseComplex(arg(0));if(isErr(z))return z;
        const {re:a,im:b,suffix}=z;
        if(name==='IMCOT'){
          if(!b){const t=Math.tan(a);return t?complexText(1/t,0,suffix):new Err('#LICZBA!');}
          const t=Math.exp(-2*Math.abs(b)),s=-Math.expm1(-2*Math.abs(b));
          const den=s*s+4*t*Math.sin(a)**2;
          if(!den)return new Err('#LICZBA!');
          return complexText(2*t*Math.sin(2*a)/den,-Math.sign(b)*(-Math.expm1(-4*Math.abs(b)))/den,suffix);
        }
        const hyp=name==='IMSECH'||name==='IMCSCH',sine=name==='IMCSC'||name==='IMCSCH';
        const x=hyp?b:a,y=hyp?a:b,t=Math.exp(-Math.abs(y));
        const sum=1+t*t,diff=-Math.sign(y)*Math.expm1(-2*Math.abs(y));
        const re=sine?(hyp?Math.cos(x)*diff:Math.sin(x)*sum):Math.cos(x)*sum;
        const im=sine?(hyp?Math.sin(x)*sum:Math.cos(x)*diff):(hyp?1:-1)*Math.sin(x)*diff;
        const m=Math.max(Math.abs(re),Math.abs(im));
        if(!m)return new Err('#LICZBA!');
        const r=re/m,i=im/m,den=r*r+i*i;
        // The inverse of the common scale may overflow while both
        // individual components remain finite. Divide only after their
        // component factors and use a single rounded exp for 2*t.
        const numerator=t>=2**-1022?2*t:Math.exp(Math.LN2-Math.abs(y));
        return complexText(scaledRatio(r/den,numerator,m),scaledRatio(-i/den,numerator,m),suffix);
      }
      case 'DEC2BIN': case 'DEC2OCT': case 'DEC2HEX': {
        if(args.length<1||args.length>2)return new Err('#ARG!');
        const raw=n(0);if(isErr(raw))return raw;
        const radix=name==='DEC2BIN'?2:name==='DEC2OCT'?8:16;
        const modulus=radix**10, limit=modulus/2;
        if(raw < -limit || raw >= limit)return new Err('#LICZBA!');
        const value=Math.trunc(raw);
        const places=args[1]?n(1):undefined;
        if(isErr(places))return places;
        const width=places===undefined?undefined:Math.trunc(places);
        if(width!==undefined&&(width<1||width>10))return new Err('#LICZBA!');
        if(value<0)return (modulus+value).toString(radix).toUpperCase().padStart(10,'0');
        const text=value.toString(radix).toUpperCase();
        if(width!==undefined&&width<text.length)return new Err('#LICZBA!');
        return text.padStart(width??text.length,'0');
      }
      case 'BIN2DEC': case 'OCT2DEC': case 'HEX2DEC': {
        if(args.length!==1)return new Err('#ARG!');
        const value=arg(0);if(isErr(value))return value;
        const radix=name==='BIN2DEC'?2:name==='OCT2DEC'?8:16;
        const text=this.str(value);
        const pattern=radix===2?/^[01]{1,10}$/:radix===8?/^[0-7]{1,10}$/:/^[0-9a-f]{1,10}$/i;
        if(!pattern.test(text))return new Err('#LICZBA!');
        const unsigned=parseInt(text,radix), modulus=radix**10;
        return text.length===10&&unsigned>=modulus/2?unsigned-modulus:unsigned;
      }
      case 'BIN2HEX': case 'BIN2OCT': case 'HEX2BIN': case 'HEX2OCT': case 'OCT2BIN': case 'OCT2HEX': {
        if(args.length<1||args.length>2)return new Err('#ARG!');
        const raw=arg(0);if(isErr(raw))return raw;
        const radix=(s:string)=>s==='BIN'?2:s==='OCT'?8:16;
        const from=radix(name.slice(0,3)), to=radix(name.slice(4));
        const text=this.str(raw);
        const pattern=from===2?/^[01]{1,10}$/:from===8?/^[0-7]{1,10}$/:/^[0-9a-f]{1,10}$/i;
        if(!pattern.test(text))return new Err('#LICZBA!');
        const unsigned=parseInt(text,from), sourceModulus=from**10;
        const value=text.length===10&&unsigned>=sourceModulus/2?unsigned-sourceModulus:unsigned;
        const modulus=to**10, limit=modulus/2;
        if(value < -limit || value >= limit)return new Err('#LICZBA!');
        // A negative input is represented at full target width, irrespective of places.
        if(value<0)return (modulus+value).toString(to).toUpperCase().padStart(10,'0');
        const result=value.toString(to).toUpperCase();
        if(!args[1])return result;
        const places=n(1);if(isErr(places))return places;
        const width=Math.trunc(places);
        if(width<result.length||width>10)return new Err('#LICZBA!');
        return result.padStart(width,'0');
      }
      case 'ADDRESS': {
        if(args.length<2||args.length>5)return new Err('#ARG!');
        const row=n(0),col=n(1),kind=args[2]?.t==='omitted'?1:n(2,1),a1=args[3]&&args[3].t!=='omitted'?arg(3):true, sheet=args[4]&&args[4].t!=='omitted'?arg(4):'';
        if(isErr(row))return row;if(isErr(col))return col;if(isErr(kind))return kind;
        if(isErr(a1))return a1;if(isErr(sheet))return sheet;
        const r=Math.trunc(row),c=Math.trunc(col),k=Math.trunc(kind);
        if(k<1||k>4)return new Err('#ARG!');
        const absR=k===1||k===2,absC=k===1||k===3;
        const normal=this.truthy(a1);
        if(r<(normal||absR?1:0)||r>1048576||c<(normal||absC?1:0)||c>16384)return new Err('#ARG!');
        const address=normal?(absC?'$':'')+colName(c-1)+(absR?'$':'')+r:
          'R'+(absR?r:'['+r+']')+'C'+(absC?c:'['+c+']');
        return sheetPrefix(this.str(sheet))+address;
      }
      case 'ROMAN': {
        if(args.length<1||args.length>2)return new Err('#ARG!');
        const value=n(0),style=args[1]?arg(1):0;
        if(isErr(value))return value;if(isErr(style))return style;
        const form=typeof style==='boolean'?(style?0:4):this.num(style);
        if(isErr(form))return form;
        let remaining=Math.trunc(value);
        if(value<0||value>3999||!Number.isInteger(form)||form<0||form>4)return new Err('#ARG!');
        const symbols=['I','V','X','L','C','D','M'], values=[1,5,10,50,100,500,1000];
        const tokens:{v:number;s:string}[]=[];
        for(let j=0;j<values.length;j++){
          tokens.push({v:values[j],s:symbols[j]});
          const low=j-(j%2?1:2);
          for(let i=low;i>=Math.max(0,low-form);i--)
            tokens.push({v:values[j]-values[i],s:symbols[i]+symbols[j]});
        }
        tokens.sort((a,b)=>b.v-a.v);
        let out='';
        for(const token of tokens)while(remaining>=token.v){out+=token.s;remaining-=token.v;}
        return out;
      }
      case 'ARABIC': {
        if(args.length!==1)return new Err('#ARG!');
        const input=arg(0);if(isErr(input))return input;
        if(typeof input!=='string'&&input!==null)return new Err('#ARG!');
        const raw=this.str(input);
        if(raw.length>255)return new Err('#ARG!');
        const trimmed=raw.trim().toUpperCase();
        if(!trimmed)return 0;
        if(!/^-?[IVXLCDM]+$/.test(trimmed))return new Err('#ARG!');
        const negative=trimmed.startsWith('-'),s=negative?trimmed.slice(1):trimmed;
        const values:Record<string,number>={I:1,V:5,X:10,L:50,C:100,D:500,M:1000};
        let total=0;
        for(let i=0;i<s.length;i++)total+=values[s[i]]<(values[s[i+1]]??0)?-values[s[i]]:values[s[i]];
        return negative?-total:total;
      }
      case 'DOLLAR': {
        if(args.length<1||args.length>2)return new Err('#ARG!');
        const value=n(0),places=args[1]&&args[1].t!=='omitted'?n(1):2;
        if(isErr(value))return value;if(isErr(places))return places;
        const dec=Math.trunc(places);if(dec>100)return new Err('#ARG!');
        const rounded=roundDecimal(value,dec,'ROUND');if(isErr(rounded))return rounded;
        const precision=Math.max(0,dec);
        // Currency follows the editor's Polish decimal/grouping convention.
        return new Intl.NumberFormat('en-US',{minimumFractionDigits:precision,maximumFractionDigits:precision})
          .format(rounded).replace(/,/g,'\u00a0').replace('.',',')+'\u00a0zł';
      }
      case 'ENCODEURL': {
        if(args.length!==1)return new Err('#ARG!');
        const value=arg(0);if(isErr(value))return value;
        try{
          const source=this.str(value);if(source.length>32767)return new Err('#ARG!');
          const encoded=encodeURIComponent(source).replace(/[!'()*]/g,ch=>'%'+ch.charCodeAt(0).toString(16).toUpperCase());
          return encoded.length>32767?new Err('#ARG!'):encoded;
        }catch{return new Err('#ARG!');}
      }
      case 'FIXED': {
        if(args.length<1||args.length>3)return new Err('#ARG!');
        const value=n(0),places=args[1]?.t==='omitted'?2:n(1,2),noGroup=args[2]&&args[2].t!=='omitted'?arg(2):false;
        if(isErr(value))return value;if(isErr(places))return places;if(isErr(noGroup))return noGroup;
        const dec=Math.trunc(places);
        if(dec>100)return new Err('#ARG!');
        const rounded=roundDecimal(value,dec,'ROUND');
        if(isErr(rounded))return rounded;
        const precision=Math.max(0,dec);
        // Keep the editor's Polish decimal/grouping convention, including
        // four-digit values, without relying on locale minimum grouping digits.
        return new Intl.NumberFormat('en-US',{useGrouping:!this.truthy(noGroup),
          minimumFractionDigits:precision,maximumFractionDigits:precision}).format(rounded)
          .replace(/,/g,'\u00a0').replace('.',',');
      }
      case 'BASE': case 'DECIMAL': {
        if(args.length<2||args.length>(name==='BASE'?3:2))return new Err('#ARG!');
        const r = n(1); if (isErr(r)) return r;
        const radix = Math.trunc(r);
        if (radix < 2 || radix > 36) return new Err('#LICZBA!');
        if (name === 'DECIMAL') {
          const value = arg(0); if (isErr(value)) return value;
          const digits = this.str(value).trim();
          if (!digits || digits.length > 255 || !/^[a-z0-9]+$/i.test(digits)) return new Err('#LICZBA!');
          // Round only once on conversion to double, not at every digit.
          let result=0n;const base=BigInt(radix);
          for(const c of digits){
            const digit=parseInt(c,36);
            if(digit>=radix)return new Err('#LICZBA!');
            result=result*base+BigInt(digit);
          }
          return NUM(Number(result));
        }
        const value = n(0), width = n(2,0);
        if (isErr(value)) return value;
        if (isErr(width)) return width;
        if (value < 0 || value > Number.MAX_SAFE_INTEGER || width < 0 || width > 255) return new Err('#LICZBA!');
        return Math.trunc(value).toString(radix).toUpperCase().padStart(Math.trunc(width),'0');
      }
      case 'UNICODE': case 'UNICHAR': {
        if (args.length!==1) return new Err('#ARG!');
        if (name === 'UNICODE') {
          const text = arg(0); if (isErr(text)) return text;
          const source=this.str(text);
          // UTF-16 accepts lone surrogate code units in JS strings, but they
          // are not Unicode scalar values and cannot be exported faithfully.
          for(const char of source)if(char.length===1&&/[\uD800-\uDFFF]/.test(char))return new Err('#ARG!');
          return source.codePointAt(0) ?? new Err('#ARG!');
        }
        const code = n(0); if (isErr(code)) return code;
        const k = Math.trunc(code);
        return k < 1 || k > 0x10ffff || (k >= 0xd800 && k <= 0xdfff) ? new Err('#ARG!') : String.fromCodePoint(k);
      }
      case 'CHAR': {
        if (args.length!==1) return new Err('#ARG!');
        const value = n(0); if (isErr(value)) return value;
        const k = Math.trunc(value);
        return !Number.isFinite(k) || k < 1 || k > 255 ? new Err('#ARG!') : String.fromCodePoint(k);
      }
      case 'CODE': { if(args.length!==1)return new Err('#ARG!'); const v = arg(0); return isErr(v) ? v : this.str(v).codePointAt(0) ?? new Err('#ARG!'); }
      case 'NUMBERVALUE': {
        if(args.length<1||args.length>3)return new Err('#ARG!');
        const value=arg(0);if(isErr(value))return value;
        // Some locales (including pl-PL) deliberately suppress grouping for
        // four-digit values. Sample a larger number to detect their separator.
        const locale=new Intl.NumberFormat().formatToParts(1234567.5);
        const defaultDecimal=locale.find(p=>p.type==='decimal')?.value??'.';
        const defaultGroup=locale.find(p=>p.type==='group')?.value??(defaultDecimal===','?'.':',');
        const sep=(i:number,d:string):string|Err=>{
          if(!args[i]||args[i].t==='omitted')return d;
          const v=arg(i);if(isErr(v))return v;
          return Array.from(this.str(v))[0]??new Err('#ARG!');
        };
        const decimal=sep(1,defaultDecimal),group=sep(2,defaultGroup);
        if(isErr(decimal))return decimal;if(isErr(group))return group;
        if(decimal===group||/[\d+%\-]/.test(decimal)||/[\d+%\-]/.test(group))return new Err('#ARG!');
        let raw=this.str(value).replace(/\s/g,'');
        if(!raw)return 0;
        let percents=0;while(raw.endsWith('%')){percents++;raw=raw.slice(0,-1);}
        const parts=raw.split(decimal);
        if(parts.length>2||(parts.length===2&&parts[1].includes(group)))return new Err('#ARG!');
        const left=parts[0].split(group).join('');
        const numeric=left+(parts.length===2?'.'+parts[1]:'');
        if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(numeric))return new Err('#ARG!');
        return finiteResult(decimalPercent(numeric,percents));
      }
      case 'VALUE': {
        if (args.length !== 1) return new Err('#ARG!');
        const v = arg(0) ?? 0; if (isErr(v) || typeof v === 'number') return v;
        if(typeof v==='string'){
          const parsed=calendarInput(v.trim());
          if(typeof parsed?.v==='number')return NUM(parsed.v);
          // A short 12-hour clock such as "3 PM" is also an explicit time.
          if(/^\d{1,2}\s*(?:AM|PM)$/i.test(v.trim()))return this.call2('TIMEVALUE',args,si) as Val;
        }
        const raw = this.str(v).replace(/\s/g, '').replace(',', '.');
        const percent = raw.endsWith('%'), numeric = percent ? raw.slice(0,-1) : raw;
        if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(numeric)) return new Err('#ARG!');
        return finiteResult(decimalPercent(numeric,percent?1:0));
      }
      case 'ASC': case 'JIS': case 'DBCS': {
        if(args.length!==1)return new Err('#ARG!');
        const value=arg(0);if(isErr(value))return value;
        const source=this.str(value);
        if(source.length>32767)return new Err('#ARG!');
        let result:string;
        if(name==='ASC'){
          // Reverse the targeted Unicode width mappings only. Normalizing
          // the entire string would also change unrelated ligatures/units.
          const narrow=new Map<string,string>();
          for(let c=0xff61;c<=0xff9f;c++){
            const half=String.fromCharCode(c);
            narrow.set(half.normalize('NFKC'),half);
          }
          for(let c=0xff66;c<=0xff9d;c++)for(const mark of ['\uff9e','\uff9f']){
            const half=String.fromCharCode(c)+mark,wide=half.normalize('NFKC');
            if([...wide].length===1)narrow.set(wide,half);
          }
          result=Array.from(source,ch=>{
            const c=ch.codePointAt(0)!;
            return c===0x3000?' ':c>=0xff01&&c<=0xff5e?String.fromCharCode(c-0xfee0):narrow.get(ch)??ch;
          }).join('');
        }else{
          // Japanese/Calc width conversion, leaving other scripts untouched.
          result=source.replace(/[\x20-\x7e]|[\uff61-\uff9f]+/g,part=>{
            const c=part.charCodeAt(0);
            if(c===0x20)return '\u3000';
            if(c>=0x21&&c<=0x7e)return String.fromCharCode(c+0xfee0);
            return part.normalize('NFKC');
          });
        }
        return result.length>32767?new Err('#ARG!'):result;
      }
      case 'ARRAYTOTEXT': {
        if(args.length<1||args.length>2)return new Err('#ARG!');
        const mode=n(1,0);if(isErr(mode))return mode;
        if(mode!==0&&mode!==1)return new Err('#ARG!');
        const raw=this.ev(args[0],si),matrix=Array.isArray(raw)?raw:[[raw]];
        if(!matrix.length||!matrix[0]?.length||matrix.some(row=>row.length!==matrix[0].length))return new Err('#ARG!');
        let out=mode===1?'{':'';
        for(let i=0;i<matrix.length;i++)for(let j=0;j<matrix[i].length;j++){
          const v=matrix[i][j];
          const item=isErr(v)?(mode===1?externalErrorCode(v.code):v.code):
            mode===1?(v===null?'""':typeof v==='string'?'"'+v.replace(/"/g,'""')+'"':this.str(v)):formatValue(v);
          const separator=i||j?mode===0?', ':j?',':';':'';
          if(out.length+separator.length+item.length+(mode===1?1:0)>32767)return new Err('#ARG!');
          out+=separator+item;
        }
        return mode===1?out+'}':out;
      }
      case 'VALUETOTEXT': {
        if(args.length<1||args.length>2)return new Err('#ARG!');
        const mode=n(1,0);if(isErr(mode))return mode;
        if(mode!==0&&mode!==1)return new Err('#ARG!');
        const value=arg(0);
        const result=mode===0?formatValue(value):typeof value==='string'?'"'+value.replace(/"/g,'""')+'"':this.str(value);
        return result.length>32767?new Err('#ARG!'):result;
      }
      case 'TEXTBEFORE': case 'TEXTAFTER': {
        if(args.length<2||args.length>6||args.slice(0,2).some(a=>a.t==='omitted'))return new Err('#ARG!');
        const value=arg(0),delimiter=arg(1);
        if(isErr(value))return value;if(isErr(delimiter))return delimiter;
        const optional=(i:number,d:number)=>args[i]?.t==='omitted'?d:n(i,d);
        const count=optional(2,1),mode=optional(3,0),end=optional(4,0);
        if(isErr(count))return count;if(isErr(mode))return mode;if(isErr(end))return end;
        const instance=Math.trunc(count),text=this.str(value),delim=this.str(delimiter);
        if(!instance||![0,1].includes(mode)||![0,1].includes(end))return new Err('#ARG!');
        if(!text)return '';
        if(!delim)return name==='TEXTBEFORE'?(instance>0?'':text):(instance>0?text:'');
        if(Math.abs(instance)>text.length)return new Err('#ARG!');
        if(text.length>32767||delim.length>32767)return new Err('#ARG!');
        const escaped=delim.replace(/[.*+?^$\{\}()|[\]\\]/g,'\\$&');
        // A lookahead enumerates overlapping candidates without losing original Unicode offsets.
        const positions=Array.from(text.matchAll(new RegExp('(?=('+escaped+'))',mode?'giu':'gu')),
          m=>({at:m.index!,len:m[1].length}));
        let remaining=Math.abs(instance),cursor=instance>0?0:text.length;
        const ordered=instance>0?positions:positions.reverse();
        for(const hit of ordered){
          if(instance>0?hit.at<cursor:hit.at+hit.len>cursor)continue;
          if(--remaining===0)return name==='TEXTBEFORE'?text.slice(0,hit.at):text.slice(hit.at+hit.len);
          cursor=instance>0?hit.at+hit.len:hit.at;
        }
        if(end&&remaining===1)return name==='TEXTBEFORE'?(instance>0?text:''):(instance>0?'':text);
        return args[5]&&args[5].t!=='omitted'?arg(5):new Err('#N/D!');
      }
      case 'TEXTSPLIT': {
        if(args.length<2||args.length>6)return new Err('#ARG!');
        const value=arg(0);if(isErr(value))return value;
        const delimit=(i:number):string[]|Err|undefined=>{
          if(!args[i]||args[i].t==='omitted')return undefined;
          const v=this.ev(args[i],si);if(isErr(v))return v;
          const values=Array.isArray(v)?v.flat():[v],parts:string[]=[];
          let length=0;
          for(const value of values){
            if(isErr(value))return value;
            const part=this.str(value);
            if(!part)continue;
            length+=part.length;
            if(length>32767||parts.length>=1024)return new Err('#ARG!');
            parts.push(part);
          }
          return parts.length?[...new Set(parts)]:undefined;
        };
        const col=delimit(1),row=delimit(2);
        if(isErr(col))return col;if(isErr(row))return row;
        if(!col&&!row)return new Err('#ARG!');
        const ignore=args[3]&&args[3].t!=='omitted'?arg(3):false;
        const mode=args[4]?.t==='omitted'?0:n(4,0);
        if(isErr(ignore))return ignore;if(isErr(mode))return mode;
        if(mode!==0&&mode!==1)return new Err('#ARG!');
        const skip=this.truthy(ignore),text=this.str(value);
        if(text.length>32767)return new Err('#ARG!');
        const delimitPattern=(sep:string[]|undefined)=>sep?new RegExp(sep.map(part=>part.replace(/[.*+?^$\{\}()|[\]\\]/g,'\\$&')).join('|'),mode?'giu':'gu'):undefined;
        const rowPattern=delimitPattern(row),colPattern=delimitPattern(col);
        const split=(v:string,sep:RegExp|undefined)=>sep?v.split(sep):[v];
        const rows=split(text,rowPattern).filter(v=>!skip||v!=='').map(v=>split(v,colPattern).filter(c=>!skip||c!=='')).filter(v=>v.length);
        const width=rows.reduce((m,r)=>Math.max(m,r.length),0);
        if(!width||!rows.length)return new Err('#N/D!');
        if(width>16384||rows.length>1048576||width*rows.length>2097152)return new Err('#LICZBA!');
        const pad=args[5]&&args[5].t!=='omitted'?arg(5):new Err('#N/D!');
        return rows.map(r=>Array.from({length:width},(_,i)=>i<r.length?r[i]:pad));
      }
      case 'TEXT': { if(args.length!==2||args.some(a=>a.t==='omitted'))return new Err('#ARG!'); const v = arg(0); if (isErr(v)) return v; const fmt = arg(1); return isErr(fmt) ? fmt : formatValue(v, polishFormat(this.str(fmt))); }
      // ---- wyszukiwanie
      case 'INDIRECT': case 'OFFSET': {
        const a=this.dynamicReference(name,args,si,0);
        return isErr(a)?a:this.ev(a,si);
      }
      case 'INDEX': {
        if(args.length<2 || args.length>3)return new Err('#ARG!');
        const raw=this.ev(args[0],si);
        if(isErr(raw))return raw;
        const t=Array.isArray(raw)?raw:[[raw]];
        const rows=t.length,cols=t[0]?.length??0;
        let r=n(1,0),c=n(2,0);
        if(isErr(r))return r;if(isErr(c))return c;
        // A single row can be indexed with just its column number.
        if(args.length===2 && rows===1 && cols>1){c=r;r=1;}
        if(!rows||!cols||r<0||c<0||!Number.isInteger(r)||!Number.isInteger(c)||r>rows||c>cols)return new Err('#ADR!');
        // Zero returns a complete row or column (both zero: entire array).
        if(!r||!c){
          const selected=r?[t[r-1]]:t;
          const part=selected.map(row=>c?[row[c-1]]:row);
          return part.length===1&&part[0].length===1?part[0][0]:part.map(row=>row.map(v=>v??0));
        }
        return t[r-1][c-1];
      }
      case 'XMATCH': {
        if(args.length<2||args.length>4)return new Err('#ARG!');
        const key=arg(0),mode=args[2]?.t==='omitted'?0:n(2,0),search=args[3]?.t==='omitted'?1:n(3,1);
        if(isErr(key))return key;if(isErr(mode))return mode;if(isErr(search))return search;
        if(![0,-1,1,2].includes(mode)||![1,-1,2,-2].includes(search))return new Err('#ARG!');
        if(this.invalidConditionalRef(args[1],si))return new Err('#ADR!');
        const grid=rng(1);
        if(grid.length>1&&(grid[0]?.length??0)>1)return new Err('#N/D!');
        const values=grid.flat();
        const matches=sameKey(key,mode===2);
        // Binary wildcard matching is not ordered: use a bounded linear scan.
        // For binary modes validate ordering rather than return a wrong position.
        if(Math.abs(search)===2&&mode!==2){
          const index=binaryLookupIndex(values,key,mode,search);
          return isErr(index)?index:index<0?new Err('#N/D!'):index+1;
        }
        let best=-1;
        for(let j=0;j<values.length;j++){
          const i=search<0?values.length-1-j:j,v=values[i];
          if(isErr(v))return v;
          if(matches(v))return i+1;
          if(Math.abs(mode)!==1||typeof v!==typeof key)continue;
          if(compare(v,key,mode<0?'<':'>')&&(best<0||compare(v,values[best],mode<0?'>':'<')))best=i;
        }
        return best<0?new Err('#N/D!'):best+1;
      }
      case 'MATCH': {
        if (args.length < 2 || args.length > 3) return new Err('#ARG!'); const key = arg(0); if (isErr(key)) return key; const grid = rng(1); const type = args[2] ? n(2) : 1; if (isErr(type)) return type;
        if (![0,1,-1].includes(type)) return new Err('#ARG!');
        if (grid.length > 1 && (grid[0]?.length ?? 0) > 1) return new Err('#N/D!');
        const t = grid.flat();
        if (type === 0) { const matches = exactLookup(key); const i = t.findIndex(matches); return i < 0 ? new Err('#N/D!') : i + 1; }
        let at = -1; for (let i = 0; i < t.length; i++) { const v = t[i]; if (typeof v !== typeof key) continue; if (compare(v,key,type > 0 ? '<=' : '>=')) at = i; else if (type > 0) break; }
        return at < 0 ? new Err('#N/D!') : at + 1;
      }
      case 'SEQUENCE': {
        if (!args.length || args.length>4 || args.every(a=>a.t==='omitted')) return new Err('#ARG!');
        const optional=(i:number)=>args[i]?.t==='omitted'?1:n(i,1);
        const R=optional(0), C=optional(1), st=optional(2), sp=optional(3); const e = bad(R, C, st, sp); if (e) return e;
        if (typeof R !== 'number' || typeof C !== 'number' || typeof st !== 'number' || typeof sp !== 'number') return new Err('#WARTOŚĆ!');
        if (R < 1 || C < 1) return new Err('#WARTOŚĆ!');
        const rows = Math.trunc(R), cols = Math.trunc(C);
        if (!Number.isSafeInteger(rows) || !Number.isSafeInteger(cols) ||
          rows > 1048576 || cols > 16384 || rows * cols > 2097152) return new Err('#LICZBA!');
        return Array.from({ length: rows }, (_, i) => Array.from({ length: cols }, (_, j) => finiteResult(st + (i * cols + j) * sp)));
      }
      case 'MDETERM': case 'MINVERSE': {
        if(args.length!==1)return new Err('#ARG!');
        const raw=rng(0),size=raw.length;
        if(!size||raw.some(row=>row.length!==size))return new Err('#ARG!');
        // Partial-pivot elimination is cubic. Bound work before allocation.
        if(size>200)return new Err('#LICZBA!');
        for(const row of raw)for(const v of row){
          if(isErr(v))return v;
          if(typeof v!=='number'||!Number.isFinite(v))return new Err('#ARG!');
        }
        const inverse=name==='MINVERSE',width=inverse?size*2:size;
        const eliminate=(normalized:boolean):number|number[][]|Err|undefined=>{
          const determinantFactors:number[]=[];
          let lost=false;
          const a=(raw as number[][]).map((row,r)=>{
            if(inverse)return [...row,...Array.from({length:size},(_,c)=>Number(r===c))];
            if(!normalized)return [...row];
            // Powers of two scale exactly except at the subnormal boundary.
            const max=row.reduce((m,v)=>Math.max(m,Math.abs(v)),0);
            const scale=max?2**Math.min(1023,Math.floor(Math.log2(max))):1;
            determinantFactors.push(scale);
            return row.map(v=>{const x=v/scale;if(x*scale!==v)lost=true;return x;});
          });
          if(lost)return undefined; // Never silently erase small coefficients.
          for(let i=0;i<size;i++){
            let pivot=i;
            for(let r=i+1;r<size;r++)if(Math.abs(a[r][i])>Math.abs(a[pivot][i]))pivot=r;
            if(a[pivot][i]===0)return inverse?new Err('#LICZBA!'):0;
            if(pivot!==i){[a[i],a[pivot]]=[a[pivot],a[i]];if(!inverse)determinantFactors.push(-1);}
            const d=a[i][i];
            if(!inverse)determinantFactors.push(d);
            else for(let c=0;c<width;c++){a[i][c]/=d;if(!Number.isFinite(a[i][c]))return new Err('#LICZBA!');}
            for(let r=inverse?0:i+1;r<size;r++){
              if(r===i)continue;
              const factor=inverse?a[r][i]:a[r][i]/d;
              if(factor===0)continue;
              for(let c=inverse?0:i+1;c<width;c++){
                a[r][c]-=factor*a[i][c];
                if(!Number.isFinite(a[r][c]))return inverse?new Err('#LICZBA!'):undefined;
              }
              a[r][i]=0;
            }
          }
          return inverse?a.map(row=>row.slice(size)):NUM(stableProduct(determinantFactors));
        };
        const result=eliminate(false)??eliminate(true);
        return result??new Err('#LICZBA!');
      }
      case 'MUNIT': {
        if(args.length!==1)return new Err('#ARG!');
        const dim=n(0);if(isErr(dim))return dim;
        const size=Math.trunc(dim);
        if(size<1)return new Err('#ARG!');
        if(!Number.isSafeInteger(size)||size*size>2097152)return new Err('#LICZBA!');
        return Array.from({length:size},(_,r)=>Array.from({length:size},(_,c)=>Number(r===c)));
      }
      case 'MMULT': {
        if(args.length!==2)return new Err('#ARG!');
        const a=rng(0),b=rng(1);
        const h=a.length,k=a[0]?.length??0,w=b[0]?.length??0;
        if(!h||!k||!w||k!==b.length||a.some(row=>row.length!==k)||b.some(row=>row.length!==w))return new Err('#ARG!');
        if(h*w>2097152||h*k*w>10000000)return new Err('#LICZBA!');
        for(const matrix of [a,b])for(const row of matrix)for(const v of row){
          if(isErr(v))return v;
          if(typeof v!=='number'||!Number.isFinite(v))return new Err('#ARG!');
        }
        const aa=a as number[][],bb=b as number[][];
        let exactWork=0;
        return Array.from({length:h},(_,r)=>Array.from({length:w},(_,c)=>{
          const terms:number[]=[];let exceptional=false;
          for(let i=0;i<k;i++){
            const x=aa[r][i],y=bb[i][c],term=x*y;
            if(!Number.isFinite(term)||(x!==0&&y!==0&&Math.abs(term)<2**-1022))exceptional=true;
            terms.push(term);
          }
          if(!exceptional)return NUM(stableSum(terms));
          // Bound BigInt work across the array independently of the usual
          // 10-million-product limit.
          exactWork+=k;if(exactWork>200000)return new Err('#LICZBA!');
          const view=new DataView(new ArrayBuffer(8));let total=0n;
          for(let i=0;i<k;i++)total+=binary64Integer(aa[r][i],view)*binary64Integer(bb[i][c],view);
          return NUM(roundProductInteger(total));
        }));
      }
      case 'TRANSPOSE': return args.length===1 && args[0].t!=='omitted' ? transpose(rng(0)) : new Err('#ARG!');
      case 'TOCOL': case 'TOROW': {
        if(args.length<1||args.length>3)return new Err('#ARG!');
        const raw=this.ev(args[0],si),matrix=Array.isArray(raw)?raw:[[raw]];
        if(!matrix.length||!matrix[0]?.length)return new Err('#ARG!');
        const optional=(i:number)=>args[i]&&args[i].t!=='omitted'?this.num(this.ev(args[i],si)):0;
        const ignore=optional(1),scan=optional(2);
        if(isErr(ignore))return ignore;if(isErr(scan))return scan;
        if(![0,1,2,3].includes(ignore))return new Err('#ARG!');
        const flat:Val[]=[];
        const h=matrix.length,w=matrix[0].length,limit=name==='TOCOL'?1048576:16384;
        for(let i=0;i<h*w;i++){
          const r=scan?i%h:Math.floor(i/w),c=scan?Math.floor(i/h):i%w;
          const v=matrix[r][c];
          if((ignore&1)&&v===null||(ignore&2)&&isErr(v))continue;
          if(flat.length>=limit)return new Err('#LICZBA!');
          flat.push(v??0);
        }
        if(!flat.length)return new Err('#ARG!');
        return name==='TOCOL'?flat.map(v=>[v]):[flat];
      }
      case 'WRAPROWS': case 'WRAPCOLS': {
        if(args.length<2||args.length>3)return new Err('#ARG!');
        const raw=this.ev(args[0],si);
        if(isErr(raw))return raw;
        const source=Array.isArray(raw)?raw:[[raw]];
        if(!source.length||!source[0]?.length||(source.length>1&&source[0].length>1))return new Err('#ARG!');
        const count=this.num(this.ev(args[1],si));if(isErr(count))return count;
        const vector=source.flat(),k=Math.min(Math.trunc(count),vector.length);
        if(k<1)return new Err('#LICZBA!');
        const byRows=name==='WRAPROWS', groups=Math.ceil(vector.length/k);
        const height=byRows?groups:k,width=byRows?k:groups;
        if(height>1048576||width>16384||height*width>2097152)return new Err('#LICZBA!');
        const pad=args[2]&&args[2].t!=='omitted'?this.scalar(this.ev(args[2],si)):new Err('#N/D!');
        return Array.from({length:height},(_,r)=>Array.from({length:width},(_,c)=>{
          const index=byRows?r*k+c:c*k+r;
          return index<vector.length?vector[index]:pad;
        }));
      }
      case 'EXPAND': {
        if(args.length<2||args.length>4)return new Err('#ARG!');
        const raw=this.ev(args[0],si);
        if(isErr(raw))return raw;
        const source=Array.isArray(raw)?raw:[[raw]];
        if(!source.length||!source[0]?.length)return new Err('#ARG!');
        const size=(n:Node|undefined,original:number):number|Err=>{
          if(!n||n.t==='omitted')return original;
          const raw=this.scalar(this.ev(n,si));if(raw===null||raw==='')return original;
          const v=this.num(raw);if(isErr(v))return v;
          const k=Math.trunc(v);return k<original?new Err('#ARG!'):k;
        };
        const height=size(args[1],source.length),width=size(args[2],source[0].length);
        if(isErr(height))return height;if(isErr(width))return width;
        if(height>1048576||width>16384||height*width>2097152)return new Err('#LICZBA!');
        const pad=args[3]&&args[3].t!=='omitted'?this.scalar(this.ev(args[3],si)):new Err('#N/D!');
        return Array.from({length:height},(_,r)=>Array.from({length:width},(_,c)=>
          r<source.length&&c<source[0].length?source[r][c]:pad));
      }
      case 'TAKE': case 'DROP': {
        if(args.length<2||args.length>3)return new Err('#ARG!');
        const raw=this.ev(args[0],si);
        if(isErr(raw))return raw;
        const source=Array.isArray(raw)?raw:[[raw]];
        if(!source.length||!source[0]?.length)return new Err('#ARG!');
        const slice=(size:number,axis:Node|undefined):[number,number]|Err=>{
          if(!axis||axis.t==='omitted')return [0,size];
          const n=this.num(this.ev(axis,si));if(isErr(n))return n;
          const k=Math.trunc(n);
          if(!k)return new Err('#ARG!'); // empty array is not representable in this evaluator
          const amount=Math.min(Math.abs(k),size);
          if(name==='TAKE')return k>0?[0,amount]:[size-amount,size];
          return k>0?[amount,size]:[0,size-amount];
        };
        if(args.slice(1).every(a=>a.t==='omitted'))return new Err('#ARG!');
        const rows=slice(source.length,args[1]),cols=slice(source[0].length,args[2]);
        if(isErr(rows))return rows;if(isErr(cols))return cols;
        if(rows[0]===rows[1]||cols[0]===cols[1])return new Err('#ARG!');
        return source.slice(...rows).map(row=>row.slice(...cols));
      }
      case 'CHOOSECOLS': case 'CHOOSEROWS': {
        if(args.length<2)return new Err('#ARG!');
        const raw=this.ev(args[0],si);
        if(isErr(raw))return raw;
        const source=Array.isArray(raw)?raw:[[raw]];
        if(!source.length||!source[0]?.length)return new Err('#ARG!');
        const rows=name==='CHOOSEROWS',limit=rows?source.length:source[0].length;
        const picks:number[]=[];
        for(const a of args.slice(1))for(const v of this.cells(a,si)){
          const n=this.num(v);
          if(isErr(n))return n;
          const i=Math.trunc(n);
          if(!i||Math.abs(i)>limit)return new Err('#ARG!');
          picks.push(i<0?limit+i:i-1);
          const height=rows?picks.length:source.length,width=rows?source[0].length:picks.length;
          if(height>1048576||width>16384||height*width>2097152)return new Err('#LICZBA!');
        }
        if(!picks.length)return new Err('#ARG!');
        return rows?picks.map(i=>source[i].slice()):source.map(row=>picks.map(i=>row[i]));
      }
      case 'HSTACK': case 'VSTACK': {
        if(!args.length)return new Err('#ARG!');
        const horizontal=name==='HSTACK';
        const inputs:Val[][][]=[];
        let height=0,width=0;
        for(const a of args){
          const value=this.ev(a,si),matrix=Array.isArray(value)?value:[[value]];
          if(!matrix.length||!matrix[0]?.length)return new Err('#ARG!');
          const h=matrix.length,w=matrix[0].length;
          height=horizontal?Math.max(height,h):height+h;
          width=horizontal?width+w:Math.max(width,w);
          if(height>1048576||width>16384||height*width>2097152)return new Err('#LICZBA!');
          inputs.push(matrix);
        }
        const pad=()=>new Err('#N/D!');
        if(horizontal)return Array.from({length:height},(_,i)=>
          inputs.flatMap(m=>i<m.length?m[i]:Array.from({length:m[0].length},pad)));
        return inputs.flatMap(m=>m.map(row=>[...row,...Array.from({length:width-row.length},pad)]));
      }
      case 'UNIQUE': {
        if (!args.length || args.length>3 || args[0].t==='omitted') return new Err('#ARG!');
        const horizontal = n(1), single = n(2);
        if (isErr(horizontal)) return horizontal;
        if (isErr(single)) return single;
        const rows = horizontal ? transpose(rng(0)) : rng(0);
        const distinct = new Map<string,{row:Val[];count:number}>();
        for (const row of rows) {
          // Excel UNIQUE compares text without case; preserve the first spelling
          // and keep number, logical, text and error values distinct.
          const key = JSON.stringify(row.map(v=>typeof v==='string'?v.toLowerCase():v));
          const found = distinct.get(key);
          if (found) found.count++;
          else distinct.set(key,{row,count:1});
        }
        const out = Array.from(distinct.values()).filter(v => !single || v.count === 1).map(v => v.row);
        if (!out.length) return new Err('#N/D!');
        return horizontal ? transpose(out) : out;
      }
      case 'FILTER': {
        if (args.length < 2 || args.length > 3) return new Err('#ARG!');
        const a = rng(0), inc = rng(1);
        const byRow = inc.length === a.length && inc[0]?.length === 1;
        if (!byRow && !(inc.length === 1 && inc[0]?.length === a[0]?.length)) return new Err('#ARG!');
        const error = inc.flat().find(isErr); if (error) return error;
        // Reject non-coercible text rather than treating every nonempty string as true.
        const flags:boolean[]=[];
        for(const v of inc.flat()){
          if(v===null || v===''){flags.push(false);continue;}
          if(typeof v==='boolean'){flags.push(v);continue;}
          if(typeof v==='string' && /^(true|false)$/i.test(v.trim())){flags.push(/^true$/i.test(v.trim()));continue;}
          if(typeof v==='string' && !/^[+-]?(?:\d+(?:[.,]\d*)?|[.,]\d+)(?:e[+-]?\d+)?$/i.test(v.trim()))return new Err('#ARG!');
          const number=this.num(v);if(isErr(number))return number;flags.push(number!==0);
        }
        let out: Val[][];
        if (byRow) { out = a.filter((_, i) => flags[i]); }
        else { const cols = flags.map((include, j) => include ? j : -1).filter(j => j >= 0); out = a.map(row => cols.map(j => row[j])); }
        if (!out.length || !out[0].length) return args[2] && args[2].t!=='omitted' ? this.scalar(this.ev(args[2], si)) : new Err('#N/D!');
        return out;
      }
      case 'SORTBY': {
        if(args.length<2)return new Err('#ARG!');
        if(this.invalidConditionalRef(args[0],si))return new Err('#ADR!');
        const data=rng(0),height=data.length,width=data[0]?.length??0;
        if(!height||!width||height*width>2097152)return new Err('#ARG!');
        if(height===1&&width===1){const err=data[0][0];if(isErr(err))return err;}
        const keys:{values:Val[];order:number}[]=[];
        let horizontal:boolean|undefined;
        for(let i=1;i<args.length;i+=2){
          if(args[i].t==='omitted')return new Err('#ARG!');
          if(this.invalidConditionalRef(args[i],si))return new Err('#ADR!');
          const grid=rng(i),cols=grid[0]?.length??0;
          const vertical=grid.length===height&&cols===1;
          const horiz=grid.length===1&&cols===width;
          if(!vertical&&!horiz)return new Err('#ARG!');
          const axis=horizontal??(!vertical&&horiz);
          if(axis?!horiz:!vertical)return new Err('#ARG!');
          horizontal=axis;
          const values=grid.flat(),err=values.find(isErr);if(err)return err;
          const order=args[i+1]?.t==='omitted'?1:n(i+1,1);
          if(isErr(order))return order;if(order!==1&&order!==-1)return new Err('#ARG!');
          keys.push({values,order});
        }
        const indices=Array.from({length:horizontal?width:height},(_,i)=>i);
        if(indices.length*keys.length>2097152)return new Err('#LICZBA!');
        const cmp=(a:Val,b:Val)=>{
          if(a===null||b===null)return a===b?0:a===null?1:-1;
          return compare(a,b,'=')?0:compare(a,b,'<')?-1:1;
        };
        indices.sort((a,b)=>{
          for(const k of keys){
            const x=k.values[a],y=k.values[b];
            // Blank cells remain at the end in both directions, as in SORT.
            if(x===null||y===null){if(x!==y)return x===null?1:-1;continue;}
            const c=cmp(x,y);if(c)return c*k.order;
          }
          return a-b;
        });
        return horizontal?data.map(row=>indices.map(i=>row[i])):indices.map(i=>data[i]);
      }
      case 'SORT': {
        if (!args.length || args.length>4 || args[0].t==='omitted') return new Err('#ARG!');
        const index = args[1]?.t==='omitted'?1:n(1,1), order = args[2]?.t==='omitted'?1:n(2,1), horizontal = n(3);
        if (isErr(index)) return index;
        if (isErr(order)) return order;
        if (isErr(horizontal)) return horizontal;
        const a = horizontal ? transpose(rng(0)) : rng(0);
        const col = index - 1, desc = order === -1;
        if (!Number.isInteger(col) || col < 0 || col >= (a[0]?.length ?? 0) || Math.abs(order) !== 1) return new Err('#ARG!');
        const rank=(v:Val)=>v===null?4:isErr(v)?3:typeof v==='number'?0:typeof v==='string'?1:2;
        const cmp = (x:Val,y:Val)=>{
          // Blank cells remain at the end in either order; typed numbers must
          // not become lexicographic text during a mixed-type comparison.
          if(x===null||y===null)return x===y?0:x===null?1:-1;
          const a=rank(x),b=rank(y);
          const order = a!==b?a-b:typeof x==='number'&&typeof y==='number'?(x<y?-1:x>y?1:0):
            String(x).localeCompare(String(y),'pl',{sensitivity:'accent'});
          return desc?-order:order;
        };
        const result = [...a].sort((r1, r2) => cmp(r1[col], r2[col]));
        return horizontal ? transpose(result) : result;
      }
      case 'XLOOKUP': {
        if (args.length < 3 || args.length > 6 || args.slice(0,3).some(a=>a.t==='omitted')) return new Err('#ARG!');
        const key = arg(0), mode = args[4]?.t === 'omitted' ? 0 : n(4), search = args[5]?.t === 'omitted' ? 1 : n(5, 1);
        if (isErr(key)) return key;
        if (isErr(mode)) return mode;
        if (isErr(search)) return search;
        if (![0, -1, 1, 2].includes(mode) || ![1, -1, 2, -2].includes(search)) return new Err('#ARG!');
        const range = rng(1), ret = rng(2), horizontal = range.length === 1;
        if (!horizontal && range[0]?.length !== 1) return new Err('#ARG!');
        const look = range.flat();
        if (look.length !== (horizontal ? ret[0]?.length : ret.length)) return new Err('#ARG!');
        const exact = sameKey(key, mode === 2);
        let best = -1;
        if(Math.abs(search)===2&&mode!==2){
          const index=binaryLookupIndex(look,key,mode,search);
          if(isErr(index))return index;
          best=index;
        } else {
          for (let j = 0; j < look.length; j++) {
            const i = search < 0 ? look.length - 1 - j : j;
            const v = look[i];
            if (isErr(v)) return v;
            if (exact(v)) { best = i; break; }
            if (Math.abs(mode) !== 1 || typeof v !== typeof key) continue;
            if (compare(v, key, mode < 0 ? '<' : '>') &&
                (best < 0 || compare(v, look[best], mode < 0 ? '>' : '<'))) best = i;
          }
        }
        if (best < 0) return args[3] && args[3].t !== 'omitted' ? arg(3) : new Err('#N/D!');
        const result = horizontal ? ret.map(row => [row[best] ?? 0]) : [ret[best].map(v => v ?? 0)];
        return result.length === 1 && result[0].length === 1 ? (horizontal ? ret[0][best] : ret[best][0]) : result;
      }
      case 'ROW': case 'COLUMN': {
        if(!args.length)return this.origin ? (name==='ROW'?this.origin.r:this.origin.c)+1 : new Err('#ARG!');
        if (args.length !== 1) return new Err('#ARG!');
        const a = this.metadataRef(args[0],si);
        if (a.t === 'badref') return new Err('#ADR!');
        if (a.t !== 'ref' && a.t !== 'range') return new Err('#ARG!');
        if (this.sheetIdx(a.sheet, si) < 0) return new Err('#ADR!');
        // Scalar evaluation returns the first row/column of a reference.
        return name === 'ROW' ? (a.t === 'ref' ? a.r : a.r1) + 1 : (a.t === 'ref' ? a.c : a.c1) + 1;
      }
      case 'AREAS': {
        if(args.length!==1)return new Err('#ARG!');
        const a=args[0], parts=a.t==='fn'&&a.name==='@AREAS_UNION'?a.args:[a];
        if(!parts.length)return new Err('#ARG!');
        let count=0;
        for(const part of parts){
          const ref=this.referenceNode(part,si);
          if(isErr(ref))return ref;
          if(ref.t!=='ref'&&ref.t!=='range')return new Err('#ADR!');
          if(this.sheetIdx(ref.sheet,si)<0)return new Err('#ADR!');
          count++;
        }
        return count;
      }
      case 'SHEET': case 'SHEETS': {
        if(args.length>1)return new Err('#ARG!');
        if(!args.length)return name==='SHEET'?si+1:this.wb.sheets.length;
        const a=this.metadataRef(args[0],si);
        if(a.t==='badref')return new Err('#ADR!');
        if(a.t==='ref'||a.t==='range'){
          const i=this.sheetIdx(a.sheet,si);
          return i<0?new Err('#ADR!'):name==='SHEET'?i+1:1;
        }
        if(name==='SHEETS')return new Err('#ADR!');
        const v=arg(0);
        if(isErr(v))return v;
        if(typeof v!=='string'||!v)return new Err('#N/D!');
        const i=this.sheetIdx(v,si);
        return i<0?new Err('#N/D!'):i+1;
      }
      case 'ROWS': case 'COLUMNS': {
        if (args.length !== 1) return new Err('#ARG!');
        // Dimensions depend on the reference, not on the values inside its cells.
        const a = this.metadataRef(args[0],si);
        if (a.t === 'badref') return new Err('#ADR!');
        if (a.t === 'ref' || a.t === 'range') {
          if (this.sheetIdx(a.sheet,si)<0) return new Err('#ADR!');
          if (a.t === 'ref') return 1;
          return name === 'ROWS' ? a.r2-a.r1+1 : a.c2-a.c1+1;
        }
        const v = this.ev(args[0],si);
        if (isErr(v)) return v;
        if (!Array.isArray(v)) return 1;
        return name === 'ROWS' ? v.length : v[0]?.length ?? 0;
      }
      // ---- daty
      case 'WORKDAY.INTL': case 'NETWORKDAYS.INTL': {
        if(args.length<2||args.length>4)return new Err('#ARG!');
        const av=calendarDay(arg(0)),bv=name==='NETWORKDAYS.INTL'?calendarDay(arg(1)):n(1);
        if(isErr(av))return av;if(isErr(bv))return bv;
        const a=av,b=Math.trunc(bv),max=2958465;
        if(a<0||a>max||(name==='NETWORKDAYS.INTL'&&(b<0||b>max)))return new Err('#LICZBA!');
        const weekend=args[2]&&args[2].t!=='omitted'?arg(2):1;if(isErr(weekend))return weekend;
        let mask:string;
        if(typeof weekend==='string'){
          if(!/^[01]{7}$/.test(weekend))return new Err('#ARG!');
          mask=weekend;
        }else if(typeof weekend==='number'&&Number.isInteger(weekend)){
          const starts:Record<number,number>={1:5,2:6,3:0,4:1,5:2,6:3,7:4,11:6,12:0,13:1,14:2,15:3,16:4,17:5};
          const start=starts[weekend];if(start===undefined)return new Err('#LICZBA!');
          mask=Array.from({length:7},(_,i)=>i===start||(weekend<8&&i===(start+1)%7)?'1':'0').join('');
        }else return new Err('#ARG!');
        const perWeek=mask.split('0').length-1;
        const work=(day:number)=>mask[((day+5)%7+7)%7]==='0';
        const holidays=new Set<number>();
        if(args[3])for(const v of this.cells(args[3],si)){
          if(isErr(v))return v;
          if(v===null||v==='')continue;
          const d=calendarDay(v);if(isErr(d))return d;
          if(work(d))holidays.add(d);
        }
        const count=(lo:number,hi:number)=>{
          if(hi<lo)return 0;
          const weeks=Math.floor((hi-lo+1)/7);
          let total=weeks*perWeek;
          for(let d=lo+weeks*7;d<=hi;d++)if(work(d))total++;
          for(const d of holidays)if(d>=lo&&d<=hi)total--;
          return total;
        };
        if(name==='NETWORKDAYS.INTL')return a<=b?count(a,b):-count(b,a)||0;
        if(!perWeek)return new Err('#ARG!');
        if(!b)return a;
        const dir=Math.sign(b),need=Math.abs(b),limit=dir>0?max-a:a;
        const reached=(distance:number)=>dir>0?count(a+1,a+distance):count(a-distance,a-1);
        if(need>reached(limit))return new Err('#LICZBA!');
        let lo=1,hi=limit;
        while(lo<hi){const mid=Math.floor((lo+hi)/2);if(reached(mid)>=need)hi=mid;else lo=mid+1;}
        return a+dir*lo;
      }
      case 'YEARFRAC': {
        if(args.length<2||args.length>3)return new Err('#ARG!');
        const a=n(0),b=n(1),basis=n(2,0);
        if(isErr(a))return a;if(isErr(b))return b;if(isErr(basis))return basis;
        const lo=Math.trunc(Math.min(a,b)),hi=Math.trunc(Math.max(a,b)),mode=Math.trunc(basis);
        if(lo<0||hi>=2958466||mode<0||mode>4)return new Err('#LICZBA!');
        if(lo===hi)return 0;
        if(mode===2||mode===3)return (hi-lo)/(mode===2?360:365);
        const first=serialDate(lo),last=serialDate(hi);
        const y1=first.getUTCFullYear(),y2=last.getUTCFullYear(),m1=first.getUTCMonth(),m2=last.getUTCMonth();
        if(mode===0||mode===4){
          let d1=first.getUTCDate(),d2=last.getUTCDate();
          // 30/360 US: adjust the start day and the end if the start is 30.
          if(mode===0){
            if(m1===1&&d1===new Date(Date.UTC(y1,2,0)).getUTCDate())d1=30;
            d1=Math.min(d1,30);if(d1===30)d2=Math.min(d2,30);
          }else{d1=Math.min(d1,30);d2=Math.min(d2,30);}
          return ((y2-y1)*360+(m2-m1)*30+d2-d1)/360;
        }
        // Actual/actual: a short interval uses the applicable leap day;
        // for longer intervals use the average length of the touched years.
        const jan=(y:number)=>Date.UTC(y,0,1)/86400000;
        const leap=(y:number)=>jan(y+1)-jan(y)===366;
        const short=y1===y2||(y2===y1+1&&(m2<m1||(m2===m1&&last.getUTCDate()<=first.getUTCDate())));
        if(short){
          const containsLeap=(y:number)=>leap(y)&&lo<=Date.UTC(y,1,29)/86400000+25569&&hi>=Date.UTC(y,1,29)/86400000+25569;
          return (hi-lo)/(y1===y2?(leap(y1)?366:365):(containsLeap(y1)||containsLeap(y2)?366:365));
        }
        return (hi-lo)/((jan(y2+1)-jan(y1))/(y2-y1+1));
      }
      case 'DAYS360': {
        if(args.length<2||args.length>3)return new Err('#ARG!');
        const a=n(0),b=n(1),method=args[2]?arg(2):false;
        if(isErr(a))return a;if(isErr(b))return b;if(isErr(method))return method;
        if(a<0||b<0||a>=2958466||b>=2958466)return new Err('#LICZBA!');
        const d1=serialDate(Math.floor(a)),d2=serialDate(Math.floor(b));
        const last=(d:Date)=>d.getUTCDate()===new Date(Date.UTC(d.getUTCFullYear(),d.getUTCMonth()+1,0)).getUTCDate();
        let x=d1.getUTCDate(),y=d2.getUTCDate(),months=(d2.getUTCFullYear()-d1.getUTCFullYear())*12+d2.getUTCMonth()-d1.getUTCMonth();
        if(this.truthy(method)){x=Math.min(x,30);y=Math.min(y,30);}
        else {if(last(d1))x=30;if(last(d2)){if(x<30){months++;y=1;}else y=30;}}
        return 30*months+y-x;
      }
      case 'WORKDAY': case 'NETWORKDAYS': {
        if(args.length<2||args.length>3)return new Err('#ARG!');
        // Standard workdays are the Monday–Friday variant of the same
        // bounded calendar engine; share holiday and range validation.
        return this.call(name+'.INTL',[args[0],args[1],{t:'num',v:1},...args.slice(2)],si);
      }
      case 'WEEKNUM': {
        if(args.length<1||args.length>2)return new Err('#ARG!');
        const value=n(0),mode=n(1,1);
        if(isErr(value))return value;if(isErr(mode))return mode;
        if(value<1||value>=2958466)return new Err('#LICZBA!');
        const d=serialDate(Math.floor(value));
        if(!Number.isFinite(d.getTime()))return new Err('#LICZBA!');
        if(mode===21){
          d.setUTCDate(d.getUTCDate()+4-(d.getUTCDay()||7));
          return NUM(Math.floor((d.getTime()-Date.UTC(d.getUTCFullYear(),0,1))/604800000)+1);
        }
        const start=mode===1?0:mode===2?1:Number.isInteger(mode)&&mode>=11&&mode<=17?(mode-10)%7:-1;
        if(start<0)return new Err('#LICZBA!');
        const jan=new Date(Date.UTC(d.getUTCFullYear(),0,1));
        const offset=(jan.getUTCDay()-start+7)%7;
        return Math.floor(((d.getTime()-jan.getTime())/86400000+offset)/7)+1;
      }
      case 'ISOWEEKNUM': {
        if(args.length!==1)return new Err('#ARG!');
        const value = n(0); if (isErr(value)) return value;
        if(value<1||value>=2958466)return new Err('#LICZBA!');
        const d = serialDate(Math.floor(value));
        d.setUTCDate(d.getUTCDate() + 4 - (d.getUTCDay() || 7));
        return NUM(Math.floor((d.getTime() - Date.UTC(d.getUTCFullYear(),0,1))/604800000)+1);
      }
      case 'DATEVALUE': {
        if(args.length!==1)return new Err('#ARG!');
        const raw=arg(0);if(isErr(raw))return raw;
        if(typeof raw!=='string')return new Err('#ARG!');
        const parsed=calendarInput(raw.trim());
        // Share the explicit ISO and Polish date parser with cell input.
        // Do not guess ambiguous locale-specific month/day ordering.
        if(typeof parsed?.v!=='number'||!parsed.s?.fmt?.startsWith('dd.mm.yyyy'))return new Err('#ARG!');
        return Math.floor(parsed.v);
      }
      case 'TIMEVALUE': {
        if(args.length!==1)return new Err('#ARG!');
        const raw=arg(0);if(isErr(raw))return raw;
        if(typeof raw!=='string')return new Err('#ARG!');
        let value=raw.trim();
        const meridian=/^(\d{1,2})(:\d{2}(?::\d{2}(?:[.,]\d{1,3})?)?)?\s*(AM|PM)$/i.exec(value);
        if(meridian){
          const h=Number(meridian[1]);
          if(h<1||h>12)return new Err('#ARG!');
          value=String(h%12+(meridian[3].toUpperCase()==='PM'?12:0))+(meridian[2]??':00');
        }
        const parsed=calendarInput(value),fmt=parsed?.s?.fmt??'';
        if(typeof parsed?.v!=='number'||!/(?:^| )h{1,2}:mm/.test(fmt)||fmt.includes('[hh]'))return new Err('#ARG!');
        const v=parsed.v;
        return Math.round((v-Math.floor(v))*86400000)/86400000;
      }
      case 'DATE': {
        if (args.length !== 3) return new Err('#ARG!');
        const y = n(0), m = n(1), d = n(2); if (bad(y,m,d)) return bad(y,m,d)!;
        const year = Math.trunc(y as number);
        if (year < 0 || year >= 10000) return new Err('#LICZBA!');
        const serial = toSerial(year < 1900 ? year + 1900 : year, Math.trunc(m as number), Math.trunc(d as number));
        // Month/day normalization may move even a valid year argument outside the supported calendar.
        return serial < 0 || serial >= 2958466 ? new Err('#LICZBA!') : NUM(serial);
      }
      case 'YEAR': case 'MONTH': case 'DAY': {
        if(args.length!==1||args[0].t==='omitted')return new Err('#ARG!');
        const x = n(0); if (isErr(x)) return x;
        if(x<0||x>=2958466)return new Err('#LICZBA!');
        const d = serialDate(Math.floor(x));
        return name === 'YEAR' ? d.getUTCFullYear() : name === 'MONTH' ? d.getUTCMonth() + 1 : d.getUTCDate();
      }
      case 'WEEKDAY': {
        if(args.length<1||args.length>2||args[0].t==='omitted')return new Err('#ARG!');
        const x = n(0), t = args[1]?.t==='omitted'?1:n(1, 1);
        if(isErr(x))return x;if(isErr(t))return t;
        if(x<0||x>=2958466)return new Err('#LICZBA!');
        const wd = serialDate(Math.floor(x)).getUTCDay(); if (t === 3) return (wd + 6) % 7;
        if (t === 1) return wd + 1;
        if (t === 2) return (wd + 6) % 7 + 1;
        if (typeof t === 'number' && Number.isInteger(t) && t >= 11 && t <= 17) return (wd + 17 - t) % 7 + 1;
        return new Err('#LICZBA!'); }
      case 'EDATE': case 'EOMONTH': {
        if(args.length!==2||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const x = n(0), k = n(1); if (isErr(x)) return x;if(isErr(k))return k;
        if(x<0||x>=2958466)return new Err('#LICZBA!');
        const d = serialDate(Math.floor(x));
        const base = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + Math.trunc(k), 1));
        const last = new Date(Date.UTC(base.getUTCFullYear(), base.getUTCMonth() + 1, 0)).getUTCDate();
        const result=toSerial(base.getUTCFullYear(),base.getUTCMonth()+1,name==='EOMONTH'?last:Math.min(d.getUTCDate(),last));
        return Number.isFinite(result)&&result>=0&&result<2958466?result:new Err('#LICZBA!');
      }
      case 'DAYS': {
        if(args.length!==2||args.some(a=>a.t==='omitted'))return new Err('#ARG!');
        const date=(v:Val):number|Err=>{
          if(isErr(v))return v;
          if(typeof v==='string'){
            const parsed=calendarInput(v.trim());
            if(typeof parsed?.v!=='number'||!parsed.s?.fmt?.startsWith('dd.mm.yyyy'))return new Err('#ARG!');
            v=Math.floor(parsed.v);
          }
          if(typeof v!=='number')return new Err('#ARG!');
          return v>=0&&v<2958466?v:new Err('#LICZBA!');
        };
        const a=date(arg(0)),b=date(arg(1));
        return isErr(a)?a:isErr(b)?b:a-b;
      }
      case 'DATEDIF': {
        if(args.length!==3)return new Err('#ARG!');
        const a=calendarDay(arg(0)),b=calendarDay(arg(1));
        if(isErr(a))return a;if(isErr(b))return b;
        const unit=arg(2);if(isErr(unit))return unit;
        if(a>b)return new Err('#LICZBA!');
        const u=this.str(unit).toUpperCase(),d1=serialDate(a),d2=serialDate(b);
        let months=(d2.getUTCFullYear()-d1.getUTCFullYear())*12+d2.getUTCMonth()-d1.getUTCMonth();
        if(d2.getUTCDate()<d1.getUTCDate())months--;
        if(u==='YM')return months%12;
        if(u==='YD'||u==='MD'){
          // Count residual days from the last anniversary. Clamp a leap-day
          // or month-end anniversary when the target month lacks that day.
          const anniversary=(year:number,month:number)=>{
            const last=new Date(Date.UTC(year,month+1,0)).getUTCDate();
            return toSerial(year,month+1,Math.min(last,d1.getUTCDate()));
          };
          if(u==='MD'){
            const month=d1.getUTCMonth()+months;
            return b-anniversary(d1.getUTCFullYear(),month);
          }
          let year=d2.getUTCFullYear();
          if(anniversary(year,d1.getUTCMonth())>b)year--;
          return b-anniversary(year,d1.getUTCMonth());
        }
        if(u==='D')return b-a;if(u==='M')return months;if(u==='Y')return Math.floor(months/12);
        return new Err('#LICZBA!');
      }
      case 'HOUR': case 'MINUTE': case 'SECOND': {
        if(args.length!==1||args[0].t==='omitted')return new Err('#ARG!');
        const x = n(0); if (isErr(x)) return x;
        // The editor and TIMEVALUE preserve milliseconds. Recover that
        // precision before rounding to the nearest whole second: IEEE day
        // fractions can otherwise put an exact .500 just below the tie.
        // Wrap the rounded result at midnight, preserving the existing contract.
        const t=Math.round(Math.round((x-Math.floor(x))*86400000)/1000)%86400;
        return name==='HOUR'?Math.floor(t/3600):name==='MINUTE'?Math.floor(t/60)%60:t%60;
      }
      case 'TIME': {
        if (args.length !== 3) return new Err('#ARG!');
        const h = n(0), m = n(1), s = n(2); if (bad(h,m,s)) return bad(h,m,s)!;
        const parts = [h,m,s].map(v=>Math.trunc(v as number));
        const total = parts[0]*3600 + parts[1]*60 + parts[2];
        if (parts.some(v=>Math.abs(v)>32767) || total < 0) return new Err('#LICZBA!');
        return (total % 86400) / 86400;
      }
      // ---- finanse
      case 'IRR': case 'XIRR': {
        const irregular=name==='XIRR',minimum=irregular?2:1;
        if(args.length<minimum||args.length>minimum+1)return new Err('#ARG!');
        const raw=this.cells(args[0],si),error=raw.find(isErr);if(error)return error;
        const guess=args[minimum]?n(minimum):0.1;if(isErr(guess))return guess;
        if(!Number.isFinite(guess)||guess<=-1)return new Err('#LICZBA!');
        let cash:number[],times:number[];
        if(irregular){
          const dates=this.cells(args[1],si),err=dates.find(isErr);if(err)return err;
          if(raw.length!==dates.length||!raw.length)return new Err('#LICZBA!');
          if(raw.some(v=>typeof v!=='number'||!Number.isFinite(v))||
             dates.some(v=>typeof v!=='number'||!Number.isFinite(v)||v<0||v>=2958466))return new Err('#ARG!');
          cash=raw as number[];
          const start=Math.trunc(dates[0] as number);
          times=(dates as number[]).map(d=>(Math.trunc(d)-start)/365);
          if(times.some(t=>t<0))return new Err('#LICZBA!');
        }else{
          cash=raw.filter((v):v is number=>typeof v==='number');
          times=cash.map((_,i)=>i);
        }
        // Bound repeated work, and refuse a rate that has no positive/negative
        // cash flows or no elapsed period. Work in log(1+rate) to stay above -1.
        if(cash.length>100000||cash.some(v=>!Number.isFinite(v))||
           !cash.some(v=>v>0)||!cash.some(v=>v<0))return new Err('#LICZBA!');
        const terms=cash.flatMap((v,i)=>v===0?[]:[{sign:Math.sign(v),log:Math.log(Math.abs(v)),t:times[i]}]);
        const t0=terms[0].t;if(terms.every(v=>v.t===t0))return new Err('#LICZBA!');
        const evaluate=(x:number)=>{
          let peak=-Infinity;
          for(const term of terms)peak=Math.max(peak,term.log-term.t*x);
          let value=0,derivative=0,total=0;
          for(const term of terms){
            const w=Math.exp(term.log-term.t*x-peak);
            value+=term.sign*w;derivative-=term.t*term.sign*w;total+=w;
          }
          return {value,derivative,total};
        };
        const converged=(e:ReturnType<typeof evaluate>)=>Math.abs(e.value)<=1e-12*e.total;
        const lo=-36,hi=700,initial=Math.max(lo,Math.min(hi,Math.log1p(guess)));
        let x=initial;
        for(let i=0;i<50;i++){
          const e=evaluate(x);
          if(converged(e))return NUM(Math.expm1(x));
          if(!e.derivative)break;
          const step=e.value/e.derivative;
          const next=x-Math.max(-2,Math.min(2,step));
          if(!Number.isFinite(next)||next<lo||next>hi||next===x)break;
          x=next;
        }
        // If Newton does not converge, bracket the nearest detected sign
        // change around the supplied guess. Never return an unchecked estimate.
        const center=evaluate(initial).value;
        let left=initial,right=initial,fl=center,fr=center;
        for(let i=0;i<30;i++){
          const distance=0.125*2**i;
          const a=Math.max(lo,initial-distance),b=Math.min(hi,initial+distance);
          const fa=evaluate(a).value,fb=evaluate(b).value;
          let l=left,r=right,found=false;
          if(fa===0||Math.sign(fa)!==Math.sign(fl)){l=a;r=left;found=true;}
          else if(fb===0||Math.sign(fb)!==Math.sign(fr)){l=right;r=b;found=true;}
          if(found){
            let sign=Math.sign(evaluate(l).value);
            for(let j=0;j<90;j++){
              const mid=(l+r)/2,e=evaluate(mid);
              if(converged(e))return NUM(Math.expm1(mid));
              if(mid===l||mid===r)break;
              if(Math.sign(e.value)===sign)l=mid;else r=mid;
            }
            break;
          }
          left=a;right=b;fl=fa;fr=fb;
          if(a===lo&&b===hi)break;
        }
        return new Err('#LICZBA!');
      }
      case 'XNPV': {
        if(args.length!==3)return new Err('#ARG!');
        const rate=arg(0),values=this.cells(args[1],si),dates=this.cells(args[2],si);
        if(isErr(rate))return rate;
        const error=values.find(isErr)??dates.find(isErr);if(error)return error;
        if(typeof rate!=='number'||!Number.isFinite(rate))return new Err('#ARG!');
        if(values.length!==dates.length||!values.length)return new Err('#LICZBA!');
        if(values.some(v=>typeof v!=='number'||!Number.isFinite(v))||
           dates.some(v=>typeof v!=='number'||!Number.isFinite(v)||v<0||v>=2958466))return new Err('#ARG!');
        const cash=values as number[],days=(dates as number[]).map(Math.trunc);
        if(rate<=-1||!cash.some(v=>v>0)||!cash.some(v=>v<0)||days.some(d=>d<days[0]))return new Err('#LICZBA!');
        const log=Math.log1p(rate);
        const terms:number[]=[];
        for(let i=0;i<cash.length;i++){
          const value=cash[i];if(!value)continue;
          const discount=-log*((days[i]-days[0])/365);
          if(Math.abs(discount)<=0.5){terms.push(value,value*Math.expm1(discount));continue;}
          const factor=Math.exp(discount),direct=value*factor;
          const term=factor>=2**-1022&&Number.isFinite(direct)&&direct!==0?direct:
            Math.sign(value)*Math.exp(Math.log(Math.abs(value))+discount);
          if(!Number.isFinite(term))return new Err('#LICZBA!');
          terms.push(term);
        }
        return NUM(stableSum(terms));
      }
      case 'COUPDAYBS': case 'COUPDAYS': case 'COUPDAYSNC':
      case 'COUPNCD': case 'COUPPCD': case 'COUPNUM': {
        if(args.length<3||args.length>4||args.slice(0,3).some(a=>a.t==='omitted'))return new Err('#ARG!');
        const start=calendarDay(arg(0)),end=calendarDay(arg(1)),frequency=n(2);
        const basis=args[3]?.t==='omitted'?0:n(3,0);
        if(isErr(start))return start;if(isErr(end))return end;
        if(isErr(frequency))return frequency;if(isErr(basis))return basis;
        const period=couponPeriod(start,end,frequency,basis);
        if(isErr(period))return period;
        switch(name){
          case 'COUPDAYBS':return period.elapsed;
          case 'COUPDAYS':return period.length;
          case 'COUPDAYSNC':return period.remaining;
          case 'COUPNCD':return period.next;
          case 'COUPPCD':return period.previous;
          default:return period.count;
        }
      }
      case 'PRICE': case 'YIELD': case 'DURATION': case 'MDURATION': {
        const duration=name==='DURATION'||name==='MDURATION',required=duration?5:6;
        if(args.length<required||args.length>required+1||args.slice(0,required).some(a=>a.t==='omitted'))return new Err('#ARG!');
        const start=calendarDay(arg(0)),end=calendarDay(arg(1)),rate=n(2),amount=n(3),
          redemption=duration?100:n(4),frequency=n(required-1),basis=args[required]?.t==='omitted'?0:n(required,0);
        if(isErr(start))return start;if(isErr(end))return end;
        if(isErr(rate))return rate;if(isErr(amount))return amount;if(isErr(redemption))return redemption;
        if(isErr(frequency))return frequency;if(isErr(basis))return basis;
        if(rate<0||redemption<=0||(name==='YIELD'?amount<=0:amount<0))return new Err('#LICZBA!');
        const period=couponPeriod(start,end,frequency,basis);
        if(isErr(period))return period;
        const coupon=rate*(100/period.frequency);
        if(!Number.isFinite(coupon))return new Err('#LICZBA!');
        if(name==='PRICE')return bondPrice(period,coupon,redemption,amount);
        if(name==='YIELD')return bondYield(period,coupon,redemption,amount);
        const d=bondDuration(period,coupon,amount);
        if(isErr(d))return d;
        return name==='MDURATION'?NUM(d/(1+amount/period.frequency)):d;
      }
      case 'ACCRINT': {
        if(args.length<6||args.length>8||args.slice(0,4).some(a=>a.t==='omitted')||args[5].t==='omitted')return new Err('#ARG!');
        const issue=calendarDay(arg(0)),first=calendarDay(arg(1)),settlement=calendarDay(arg(2));
        const rate=n(3),par=args[4].t==='omitted'?1000:n(4),f=n(5),b=args[6]?.t==='omitted'?0:n(6,0);
        const method=args[7]&&args[7].t!=='omitted'?arg(7):true;
        if(isErr(issue))return issue;if(isErr(first))return first;if(isErr(settlement))return settlement;
        if(isErr(rate))return rate;if(isErr(par))return par;if(isErr(f))return f;if(isErr(b))return b;if(isErr(method))return method;
        const frequency=Math.trunc(f),basis=Math.trunc(b);
        if(issue>=settlement||issue>=first||rate<=0||par<=0)return new Err('#LICZBA!');
        const start=!this.truthy(method)&&settlement>first?first:issue;
        const units=quasiCouponUnits(start,settlement,first,frequency,basis);
        return isErr(units)?units:NUM(stableProduct([par,rate,units/frequency]));
      }
      case 'ODDLPRICE': case 'ODDLYIELD': {
        if(args.length<7||args.length>8||args.slice(0,7).some(a=>a.t==='omitted'))return new Err('#ARG!');
        const settlement=calendarDay(arg(0)),maturity=calendarDay(arg(1)),last=calendarDay(arg(2));
        const rate=n(3),amount=n(4),redemption=n(5),f=n(6),b=args[7]?.t==='omitted'?0:n(7,0);
        if(isErr(settlement))return settlement;if(isErr(maturity))return maturity;if(isErr(last))return last;
        if(isErr(rate))return rate;if(isErr(amount))return amount;if(isErr(redemption))return redemption;
        if(isErr(f))return f;if(isErr(b))return b;
        const frequency=Math.trunc(f),basis=Math.trunc(b);
        if(last>=settlement||settlement>=maturity||rate<0||redemption<=0||
           (name==='ODDLPRICE'?amount<0:amount<=0))return new Err('#LICZBA!');
        const elapsed=quasiCouponUnits(last,settlement,last,frequency,basis);
        const remaining=quasiCouponUnits(settlement,maturity,last,frequency,basis);
        const total=quasiCouponUnits(last,maturity,last,frequency,basis);
        if(isErr(elapsed))return elapsed;if(isErr(remaining))return remaining;if(isErr(total))return total;
        if(remaining<=0)return new Err('#LICZBA!');
        const coupon=rate*(100/frequency),accrued=coupon*elapsed,payment=redemption+coupon*total;
        if(!Number.isFinite(payment)||!Number.isFinite(accrued))return new Err('#LICZBA!');
        if(name==='ODDLPRICE')return NUM(payment/(1+amount/frequency*remaining)-accrued);
        return NUM((payment/(amount+accrued)-1)*frequency/remaining);
      }
      case 'DISC': case 'INTRATE': case 'RECEIVED': case 'PRICEDISC': case 'YIELDDISC': case 'ACCRINTM': {
        const accrued=name==='ACCRINTM';
        if(args.length<(accrued?3:4)||args.length>5||args.slice(0,accrued?3:4).some(a=>a.t==='omitted'))
          return new Err('#ARG!');
        const start=calendarDay(arg(0)),end=calendarDay(arg(1));
        const first=n(2),second=accrued&&(!args[3]||args[3].t==='omitted')?1000:n(3);
        const basis=args[4]?.t==='omitted'?0:n(4,0);
        if(isErr(start))return start;if(isErr(end))return end;
        if(isErr(first))return first;if(isErr(second))return second;if(isErr(basis))return basis;
        const mode=Math.trunc(basis);
        if(start>=end||first<=0||second<=0||mode<0||mode>4)return new Err('#LICZBA!');
        // Use the existing calendar day-count engine, including both 30/360
        // conventions and leap-year/actual-day counting, with evaluated dates.
        const fraction=this.call2('YEARFRAC',[{t:'num',v:start},{t:'num',v:end},{t:'num',v:mode}],si);
        if(typeof fraction!=='number')return isErr(fraction)?fraction:new Err('#ARG!');
        if(name==='ACCRINTM')return NUM(stableProduct([first,second,fraction]));
        if(name==='PRICEDISC')return NUM(second*(1-first*fraction));
        if(name==='RECEIVED'){
          const remainder=1-second*fraction;
          return remainder<=0?new Err('#LICZBA!'):NUM(first/remainder);
        }
        if(fraction<=0)return new Err('#DZIEL/0!');
        const change=second-first;
        return NUM((change/(name==='DISC'?second:first))/fraction);
      }
      // P14-017/018: T-bill price and yield use actual days / 360 and a
      // maximum term of one calendar year, not a hard-coded 365-day year.
      case 'TBILLPRICE': case 'TBILLYIELD': case 'TBILLEQ': {
        if(args.length!==3)return new Err('#ARG!');
        const start=calendarDay(arg(0)),end=calendarDay(arg(1)),amount=n(2);
        if(isErr(start))return start;if(isErr(end))return end;if(isErr(amount))return amount;
        if(start>end||amount<=0||(start===end&&name==='TBILLYIELD'))return new Err('#LICZBA!');
        const d=serialDate(start),year=d.getUTCFullYear()+1,month=d.getUTCMonth();
        const anniversary=toSerial(year,month+1,Math.min(d.getUTCDate(),new Date(Date.UTC(year,month+1,0)).getUTCDate()));
        if(end>anniversary)return new Err('#LICZBA!');
        const days=end-start;
        if(name==='TBILLPRICE')return NUM(100*(1-amount*days/360));
        if(name==='TBILLEQ'){
          const denominator=360-amount*days;
          return denominator>0?NUM(365*amount/denominator):new Err('#LICZBA!');
        }
        return NUM(((100-amount)/amount)/(days/360));
      }
      case 'PRICEMAT': case 'YIELDMAT': {
        if(args.length<5||args.length>6||args.slice(0,5).some(a=>a.t==='omitted'))return new Err('#ARG!');
        const settlement=calendarDay(arg(0)),maturity=calendarDay(arg(1)),issue=calendarDay(arg(2));
        const rate=n(3),amount=n(4),basis=args[5]?.t==='omitted'?0:n(5,0);
        if(isErr(settlement))return settlement;if(isErr(maturity))return maturity;if(isErr(issue))return issue;
        if(isErr(rate))return rate;if(isErr(amount))return amount;if(isErr(basis))return basis;
        const mode=Math.trunc(basis);
        if(issue>settlement||settlement>=maturity||rate<0||mode<0||mode>4||
          (name==='PRICEMAT'?amount<0:amount<=0))return new Err('#LICZBA!');
        const year=serialDate(settlement).getUTCFullYear();
        const B=mode===1?(Date.UTC(year+1,0,1)-Date.UTC(year,0,1))/86400000:mode===3?365:360;
        const fraction=(a:number,b:number):number|Err=>{
          if(mode!==0&&mode!==4)return (b-a)/B;
          const v=this.call2('YEARFRAC',[{t:'num',v:a},{t:'num',v:b},{t:'num',v:mode}],si);
          return typeof v==='number'||isErr(v)?v:new Err('#ARG!');
        };
        const total=fraction(issue,maturity),elapsed=fraction(issue,settlement),remaining=fraction(settlement,maturity);
        if(isErr(total))return total;if(isErr(elapsed))return elapsed;if(isErr(remaining))return remaining;
        const payment=100+100*rate*total,accrued=100*rate*elapsed;
        if(!Number.isFinite(payment)||!Number.isFinite(accrued)||remaining<=0)return new Err('#LICZBA!');
        if(name==='PRICEMAT')return NUM(payment/(1+amount*remaining)-accrued);
        return NUM((payment/(amount+accrued)-1)/remaining);
      }
      case 'AMORLINC': {
        if(args.length<6||args.length>7||args.slice(0,6).some(a=>a.t==='omitted'))return new Err('#ARG!');
        const cost=n(0),start=calendarDay(arg(1)),end=calendarDay(arg(2)),salvage=n(3),period=n(4),rate=n(5),basis=args[6]?.t==='omitted'?0:n(6,0);
        if(isErr(cost))return cost;if(isErr(start))return start;if(isErr(end))return end;if(isErr(salvage))return salvage;
        if(isErr(period))return period;if(isErr(rate))return rate;if(isErr(basis))return basis;
        const mode=Math.trunc(basis),p=Math.trunc(period);
        if(cost<0||salvage<0||salvage>cost||start>end||period<0||rate<0||![0,1,3,4].includes(mode))return new Err('#LICZBA!');
        const fraction=this.call2('YEARFRAC',[{t:'num',v:start},{t:'num',v:end},{t:'num',v:mode}],si);
        if(typeof fraction!=='number')return isErr(fraction)?fraction:new Err('#ARG!');
        const annual=cost*rate,limit=cost-salvage;
        if(!Number.isFinite(annual))return new Err('#LICZBA!');
        const first=Math.min(limit,annual*fraction);
        return p===0?NUM(first):NUM(Math.max(0,Math.min(annual,limit-first-(p-1)*annual)));
      }
      case 'DOLLARDE': case 'DOLLARFR': {
        if(args.length!==2)return new Err('#ARG!');
        const amount=n(0),fraction=n(1);
        if(isErr(amount))return amount;
        if(isErr(fraction))return fraction;
        if(fraction<0)return new Err('#LICZBA!');
        const denom=Math.trunc(fraction);
        if(!denom)return new Err('#DZIEL/0!');
        if(!Number.isSafeInteger(denom))return new Err('#LICZBA!');
        const whole=Math.trunc(amount),part=amount-whole;
        const scale=10**Math.ceil(Math.log10(denom));
        return NUM(whole+part*(name==='DOLLARDE'?scale/denom:denom/scale));
      }
      case 'FVSCHEDULE': {
        if (args.length!==2) return new Err('#ARG!');
        const principal=n(0); if (isErr(principal)) return principal;
        const factors=[principal];
        for (const rate of this.cells(args[1],si)) {
          if (isErr(rate)) return rate;
          if (rate===null) continue;
          if (typeof rate!=='number') return new Err('#ARG!');
          factors.push(1+rate);
        }
        return NUM(stableProduct(factors));
      }
      case 'MIRR': {
        if (args.length!==3) return new Err('#ARG!');
        const finance=n(1), reinvest=n(2);
        if (isErr(finance)) return finance;
        if (isErr(reinvest)) return reinvest;
        const values=this.cells(args[0],si);
        const err=values.find(isErr); if (err) return err;
        if(finance<=-1||reinvest<=-1)return new Err('#LICZBA!');
        const cash=values.filter((v):v is number=>typeof v==='number'),periods=cash.length;
        if(periods<2)return new Err('#DZIEL/0!');
        const financeLog=Math.log1p(finance),reinvestLog=Math.log1p(reinvest);
        let costs=-Infinity,proceeds=-Infinity;
        for(let i=0;i<periods;i++){
          const v=cash[i];
          if(v<0)costs=logAdd(costs,Math.log(-v)-i*financeLog);
          else if(v>0)proceeds=logAdd(proceeds,Math.log(v)+(periods-1-i)*reinvestLog);
        }
        if(costs===-Infinity||proceeds===-Infinity)return new Err('#DZIEL/0!');
        return NUM(Math.expm1((proceeds-costs)/(periods-1)));
      }
      case 'RRI': case 'PDURATION': case 'ISPMT': case 'DDB': case 'NPER':
      case 'IPMT': case 'PPMT': case 'CUMIPMT': case 'CUMPRINC': {
        const cumulative = name==='CUMIPMT' || name==='CUMPRINC';
        const minArgs = cumulative ? 6 : ['NPER','RRI','PDURATION'].includes(name) ? 3 : 4;
        const maxArgs = ['NPER','DDB'].includes(name) ? 5 : ['IPMT','PPMT'].includes(name) ? 6 : minArgs;
        if (args.length<minArgs || args.length>maxArgs) return new Err('#ARG!');
        const v:number[]=[];
        for (let i=0;i<6;i++) {
          const value=n(i,name==='DDB' && i===4 ? 2 : 0);
          if (isErr(value)) return value;
          v.push(value);
        }
        const [a,b,c,d,e,f]=v;
        const invalid = new Err('#LICZBA!');
        if(name==='RRI'){
          if(a<=0||b===0)return invalid;
          if(c===0)return -1;
          if(Math.sign(b)!==Math.sign(c))return invalid;
          const present=Math.abs(b),future=Math.abs(c),change=(future-present)/present;
          // Use log1p for nearby positive amounts and log difference for
          // extreme ratios. Neither the quotient nor 1+rate needs to exist
          // as an intermediate double.
          const logRatio=change> -0.5&&change<0.5?Math.log1p(change):
            Math.log(future)-Math.log(present);
          return NUM(Math.expm1(logRatio/a));
        }
        if (name==='PDURATION') {
          if(a<=0||b<=0||c<=0)return invalid;
          const change=(c-b)/b;
          const logRatio=change> -0.5&&change<0.5?Math.log1p(change):Math.log(c)-Math.log(b);
          return NUM(logRatio/Math.log1p(a));
        }
        if(name==='ISPMT'){
          if(c===0)return new Err('#DZIEL/0!');
          const difference=c-b;
          // Keep the remaining periods in the numerator rather than
          // rounding b/c near one or overflowing the interest product.
          return NUM(Number.isFinite(difference)?stableProduct([-d,a,difference],[c]):
            stableProduct([-d,a,c/2-b/2,2],[c]));
        }
        if (name==='DDB') {
          if (a<0 || b<0 || c<=0 || d<1 || d>c || e<=0) return invalid;
          const rate=Math.min(1,e/c);
          if(!a)return 0;
          const logDecay=d===1?0:rate===1?-Infinity:rate<2**-1022?
            -scaledRatio(e,d-1,c):(d-1)*Math.log1p(-rate);
          const decay=Math.exp(logDecay);
          const opening=decay>=2**-1022?a*decay:Math.exp(Math.log(a)+logDecay);
          const depreciation=rate<2**-1022?scaledRatio(opening,e,c):opening*rate;
          return NUM(Math.max(0,Math.min(depreciation,opening-b)));
        }
        if (name==='NPER') {
          if (a<=-1) return invalid;
          const scale=Math.max(Math.abs(b),Math.abs(c),Math.abs(d))||1;
          const payment=b/scale,present=c/scale,future=d/scale;
          if(a===0)return b===0?new Err('#DZIEL/0!'):NUM(-(present+future)/payment);
          // Divide both endpoints by rate for large positive rates to avoid
          // overflowing their products. Near zero, obtain the relative change
          // analytically rather than subtracting two rounded endpoints.
          const large=a>1,rate=large?1:a;
          const dueFactor=large?(1/a+(e?1:0)):(1+(e?a:0));
          const common=payment*dueFactor;
          const denominator=stableSum([common,rate*present]);
          const numerator=stableSum([common,-rate*future]);
          if(!denominator||!numerator||Math.sign(denominator)!==Math.sign(numerator))return invalid;
          const delta=(-rate*(present+future))/denominator;
          const logRatio=delta> -0.5&&delta<0.5?Math.log1p(delta):Math.log(Math.abs(numerator))-Math.log(Math.abs(denominator));
          return NUM(logRatio/Math.log1p(a));
        }
        const rate=a, periods=cumulative ? b : c, principal=cumulative ? c : d;
        const first=cumulative ? Math.trunc(d) : b, last=cumulative ? Math.trunc(e) : b;
        const future=cumulative ? 0 : e;
        if (periods<=0 || first<1 || last>periods || last<first || rate<=-1) return invalid;
        if (cumulative && (rate<=0 || principal<=0 || (f!==0 && f!==1))) return invalid;
        const due=f!==0, factor=due ? 1+rate : 1;
        const growth=(k:number)=>Math.expm1(k*Math.log1p(rate));
        const payment=rate===0 ? -(principal+future)/periods :
          -rate*(principal*(1+growth(periods))+future)/(factor*growth(periods));
        const interest=(period:number) => {
          if (rate===0 || (due && period===1)) return 0;
          const g=growth(period-1);
          return -(principal*rate*(1+g)+payment*factor*g)/factor;
        };
        if (!cumulative) return NUM(name==='IPMT' ? interest(first) : payment-interest(first));
        // Principal installments after the initial payment form a geometric series.
        const start = due && first===1 ? 2 : first;
        const paid = (start>first ? payment : 0) +
          (start>last ? 0 : (payment-interest(start))*growth(last-start+1)/rate);
        return NUM(name==='CUMPRINC' ? paid : payment*(last-first+1)-paid);
      }
      case 'RATE': {
        if(args.length<3||args.length>6)return new Err('#ARG!');
        const values=[n(0),n(1),n(2),n(3),n(4),args[5]?.t==='omitted'?0.1:n(5,0.1)];
        const error=values.find(isErr);if(error)return error;
        const [periods,payment,present,future,type,guess]=values as number[];
        if(periods<=0||periods>1e8||(type!==0&&type!==1)||guess<=-1)return new Err('#LICZBA!');
        const scale=Math.max(Math.abs(payment),Math.abs(present),Math.abs(future));
        if(!scale)return new Err('#LICZBA!');
        const p=payment/scale,v=present/scale,f=future/scale;
        if(![p,v,f].some(x=>x<0)||![p,v,f].some(x=>x>0))return new Err('#LICZBA!');
        if(periods===1&&((type===1&&v+p===0&&f===0)||(type===0&&v===0&&p+f===0)))return new Err('#LICZBA!');
        // Work in log(1+rate) and scale by the larger discount factor.
        // This keeps long annuities finite on either side of zero.
        const evaluate=(x:number)=>{
          const z=periods*x;
          // Combine payments occurring at an endpoint before discounting.
          // Otherwise exact endpoint cancellation can look like a root at infinity.
          const span=(periods-1)*x;
          const ann=x===0?periods-1:x>0?
            -Math.expm1(-span)/Math.expm1(x):
            Math.expm1(span)/Math.expm1(x)*Math.exp(x);
          const a=(v+(type===1?p:0))*(x>0?1:Math.exp(z));
          const b=p*ann,c=(f+(type===0?p:0))*(x>0?Math.exp(-z):1);
          const total=Math.abs(a)+Math.abs(b)+Math.abs(c);
          return total>0?(a+b+c)/total:NaN;
        };
        const lo=-36,hi=700,initial=Math.max(lo,Math.min(hi,Math.log1p(guess)));
        const ok=(y:number)=>Number.isFinite(y)&&Math.abs(y)<=1e-12;
        let x=initial;
        for(let i=0;i<40;i++){
          const y=evaluate(x);if(ok(y))return NUM(Math.expm1(x));
          const l=Math.max(lo,x-1e-5),h=Math.min(hi,x+1e-5);
          const d=(evaluate(h)-evaluate(l))/(h-l);
          if(!Number.isFinite(d)||!d)break;
          const next=Math.max(lo,Math.min(hi,x-Math.max(-2,Math.min(2,y/d))));
          if(next===x)break;x=next;
        }
        // Search around the initial guess, then bisect a finite sign change.
        const points=new Set<number>([lo,hi,0,initial]);
        for(let k=0;k<=60;k++){const d=0.00001*1.35**k;
          points.add(Math.max(lo,initial-d));points.add(Math.min(hi,initial+d));}
        const ordered=[...points].sort((a,b)=>a-b);
        const candidates:{l:number;h:number;yl:number;distance:number}[]=[];
        for(let i=0;i<ordered.length;i++){
          const a=ordered[i],ya=evaluate(a);if(ok(ya))candidates.push({l:a,h:a,yl:ya,distance:Math.abs(a-initial)});
          if(i===0)continue;
          const b=ordered[i-1],yb=evaluate(b);
          if(Number.isFinite(ya)&&Number.isFinite(yb)&&Math.sign(ya)!==Math.sign(yb))
            candidates.push({l:b,h:a,yl:yb,distance:Math.abs((a+b)/2-initial)});
        }
        candidates.sort((a,b)=>a.distance-b.distance);
        for(const candidate of candidates){
          let {l,h,yl}=candidate;
          if(l===h)return NUM(Math.expm1(l));
          for(let i=0;i<100;i++){
            const mid=l+(h-l)/2,y=evaluate(mid);
            if(ok(y))return NUM(Math.expm1(mid));
            if(!Number.isFinite(y)||mid===l||mid===h)break;
            if(Math.sign(y)===Math.sign(yl)){l=mid;yl=y;}else h=mid;
          }
        }
        return new Err('#LICZBA!');
      }
      case 'PMT': case 'FV': case 'PV': {
        if(args.length<3||args.length>5)return new Err('#ARG!');
        const r=n(0),np=n(1),a=n(2),b=n(3,0),ty=n(4,0);
        if(isErr(r))return r;if(isErr(np))return np;if(isErr(a))return a;if(isErr(b))return b;if(isErr(ty))return ty;
        const R=r,N=np,A=a,B=b,T=ty;
        if(R===0){
          if(name==='PMT')return N===0?new Err('#DZIEL/0!'):NUM(-stableSum([A,B],N));
          const payment=A*N;
          // If the product alone overflows, halve both terms before adding
          // the opposite-signed amount, then restore the common scale.
          const total=Number.isFinite(payment)?stableSum([B,payment]):(B/2+A*(N/2))*2;
          return NUM(-total);
        }
        // For large positive growth, use discounted terms instead of dividing
        // Infinity by Infinity. Preserve the small-rate expm1 calculation.
        const log=R>-1?N*Math.log1p(R):NaN;
        if(log>0&&name!=='FV'){
          const discount=Math.exp(-log),ann=(1+R*T)*(-Math.expm1(-log)/R);
          if(name==='PMT')return ann===0?new Err('#DZIEL/0!'):NUM(-(A+B*discount)/ann);
          return NUM(-(B*discount+A*ann));
        }
        const growth=R>-1?Math.expm1(log):Math.pow(1+R,N)-1;
        const f=R>-1?Math.exp(log):Math.pow(1+R,N);
        const ann=(1+R*T)*(growth/R);
        if(name==='PMT')return ann===0?new Err('#DZIEL/0!'):NUM(-(B+A*f)/ann);
        if(name==='FV')return NUM(-(B*f+A*ann));
        return f===0?new Err('#DZIEL/0!'):NUM(-(B+A*ann)/f);
      }
      case 'NPV': {
        if(args.length < 2 || args.length > 255) return new Err('#ARG!');
        const r = n(0); if (isErr(r)) return r;
        if(r === -1) return new Err('#DZIEL/0!');
        const values=this.flat(args.slice(1),si,true);
        const error=values.find(isErr);if(error)return error;
        const vs=values as number[];
        // Evaluate discount powers in logarithmic coordinates. log1p keeps
        // rates below the spacing around 1, and negative discount bases
        // retain their alternating sign. Near zero, retain the undiscounted
        // term and its small adjustment separately to preserve cancellation.
        const negative=r< -1,logBase=negative?Math.log1p(-r-2):Math.log1p(r);
        const terms:number[]=[];
        for(let i=0;i<vs.length;i++){
          const v=vs[i],period=i+1;if(!v)continue;
          const signed=negative&&period%2?-v:v,discount=-period*logBase;
          if(Math.abs(discount)<=0.5){terms.push(signed,signed*Math.expm1(discount));continue;}
          const factor=Math.exp(discount),direct=signed*factor;
          // A subnormal factor may have already lost most significant bits
          // although the discounted amount itself is normal.
          if(factor>=2**-1022&&Number.isFinite(direct)&&direct!==0){terms.push(direct);continue;}
          const restored=Math.sign(signed)*Math.exp(Math.log(Math.abs(signed))+discount);
          if(!Number.isFinite(restored))return new Err('#LICZBA!');
          terms.push(restored);
        }
        return NUM(stableSum(terms));
      }
      default: return new Err('#NAZWA?');
    }
  }

  /** Warunek funkcji logicznej: tekst inny niż PRAWDA/FAŁSZ i liczba to błąd, jak w Excelu. */
  private condition(v: Val): boolean|Err {
    if (isErr(v)) return v;
    if (typeof v === 'string' && !/^(true|prawda|false|fałsz)$/i.test(v) && (v.trim() === '' || Number.isNaN(Number(v)))) return new Err('#ARG!');
    return this.truthy(v);
  }
  truthy(v: Val): boolean {
    if (typeof v === 'string') return /^(true|prawda)$/i.test(v) || (v !== '' && !/^(false|fałsz)$/i.test(v) && Number(v) !== 0 && !Number.isNaN(Number(v)));
    return !!v;
  }
}

const polish = new Intl.Collator('pl', { sensitivity: 'accent' });
function compare(a: Val, b: Val, op: string): boolean {
  // Pusta komórka przyjmuje typ drugiej strony (0, "" albo FAŁSZ); pusty tekst to nadal tekst i nie równa się zeru.
  const blank = (v: Val, other: Val): Val => v !== null ? v : typeof other === 'number' ? 0 : typeof other === 'boolean' ? false : '';
  let x: unknown = blank(a, b), y: unknown = blank(b, a);
  if (typeof x === 'string' && typeof y === 'string') {
    x = x.toLowerCase(); y = y.toLowerCase();
    // „ą” stoi przed „b”: litery spoza podstawowego alfabetu układamy słownikowo.
    if (x !== y && /[^\x00-\x7f]/.test((x as string) + y)) { const n = polish.compare(x as string, y as string); if (n) { x = n; y = 0; } }
  } else if (typeof x !== typeof y) { // liczby < tekst < logiczne
    const rank = (v: unknown) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
    x = rank(x); y = rank(y);
  }
  else if (typeof x === 'number' && x !== y && Math.abs(x - (y as number)) < Math.abs(x) * 1e-15) y = x; // 0,1+0,2 = 0,3 (15 cyfr, jak w Excelu)
  return ordered(x as number, y as number, op);
}
function ordered(x: number, y: number, op: string): boolean {
  switch (op) {
    case '=': return x === y; case '<>': return x !== y;
    case '<': return x < y; case '>': return x > y; case '<=': return x <= y; default: return x >= y;
  }
}

// Both XMATCH and XLOOKUP must validate the declared binary ordering.
// Return -1 for a genuine missing key; an invalid order is a separate error.
function binaryLookupIndex(values:Val[],key:Val,mode:number,search:number):number|Err {
  const error=values.find(isErr);if(error)return error;
  const order=(a:Val,b:Val)=>compare(a,b,'=')?0:compare(a,b,'<')?-1:1;
  const direction=Math.sign(search);
  for(let i=1;i<values.length;i++)if(order(values[i-1],values[i])*direction>0)return new Err('#N/D!');
  let lo=0,hi=values.length;
  while(lo<hi){const mid=lo+Math.floor((hi-lo)/2);if(order(values[mid],key)*direction<0)lo=mid+1;else hi=mid;}
  if(lo<values.length&&order(values[lo],key)===0)return lo;
  if(mode===0)return -1;
  const index=mode===direction?lo:lo-1;
  return index>=0&&index<values.length&&typeof values[index]===typeof key?index:-1;
}

// Tokenize escaped wildcards separately; avoid an exponentially backtracking regex.
function wildcardTokens(key: string) {
  const source = Array.from(key.toLowerCase());
  const pattern: { kind: 'literal' | 'star' | 'any'; value?: string }[] = [];
  for (let i=0; i<source.length; i++) {
    const ch = source[i];
    if (ch === '~' && ['~','*','?'].includes(source[i+1])) {
      pattern.push({kind:'literal',value:source[++i]});
    } else if (ch === '*') {
      if (pattern.at(-1)?.kind !== 'star') pattern.push({kind:'star'});
    } else if (ch === '?') pattern.push({kind:'any'});
    else pattern.push({kind:'literal',value:ch});
  }
  return pattern;
}

// SEARCH matches a wildcard pattern at any position, including literal escaped
// wildcards. The suffix DP uses bounded work and two rows, not a backtracking regex.
function searchWildcard(key:string,text:string,start:number):number|Err {
  if (!/[*?]|~~/.test(key)) {
    // A lowercased character can expand (e.g. İ becomes i + combining dot).
    // Map the folded match to its original UTF-16 position, like FIND and the
    // wildcard path. The caller converts it to a Unicode character position.
    const source=text.slice(start);
    let pos=source.toLowerCase().indexOf(key.toLowerCase());
    if(pos<0)return -1;
    let offset=start;
    for(const ch of source){
      const size=ch.toLowerCase().length;
      if(pos<size)return offset;
      pos-=size;
      offset+=ch.length;
    }
    return offset;
  }
  const pattern=wildcardTokens(key);
  const chars=Array.from(text.slice(start).toLowerCase());
  if ((chars.length+1)*pattern.length>16_000_000) return new Err('#ARG!');
  let next=new Uint8Array(chars.length+1).fill(1);
  let row=new Uint8Array(chars.length+1);
  for(let i=pattern.length-1;i>=0;i--){
    const t=pattern[i];
    row[chars.length]=t.kind==='star'?next[chars.length]:0;
    for(let j=chars.length-1;j>=0;j--){
      row[j]=t.kind==='star'?(next[j]||row[j+1]):
        (t.kind==='any'||t.value===chars[j])?next[j+1]:0;
    }
    [row,next]=[next,row];
  }
  const pos=next.indexOf(1);
  if(pos<0)return -1;
  // Convert the case-folded position back to an offset in the original string.
  let offset=start,folded=0;
  for(const ch of text.slice(start)){
    const size=Array.from(ch.toLowerCase()).length;
    if(pos<folded+size)break;
    folded+=size;
    offset+=ch.length;
  }
  return offset;
}

/** Dokładna zgodność szukanej wartości: pusta komórka nie jest zerem ani pustym tekstem, a pusty klucz to 0. */
function sameKey(key: Val, wildcards: boolean): (v: Val) => boolean {
  const want = key === null ? 0 : key;
  if (wildcards && typeof want === 'string' && /[*?]|~~/.test(want)) return exactLookup(want);
  return (v) => v !== null && !isErr(v) && typeof v === typeof want && compare(v, want, '=');
}
// Exact lookup text is not a SUMIF criterion: comparison prefixes are literal.
function exactLookup(key: Val): (v: Val) => boolean {
  if (typeof key !== 'string') return sameKey(key, false);
  const pattern=wildcardTokens(key);
  return v => {
    if (typeof v !== 'string') return false;
    const chars=Array.from(v.toLowerCase());
    let i=0,j=0,star=-1,retry=0;
    while (i<chars.length) {
      const t=pattern[j];
      if (t?.kind==='any' || (t?.kind==='literal' && t.value===chars[i])) {i++;j++;}
      else if (t?.kind==='star') {star=j++;retry=i;}
      else if (star>=0) {j=star+1;i=++retry;}
      else return false;
    }
    while (pattern[j]?.kind==='star') j++;
    return j===pattern.length;
  };
}

/** Wzorzec funkcji TEKST zapisany po polsku: „rrrr-mm-dd”, „gg:mm”, „# ##0,00”. Zapis angielski zostaje bez zmian. */
export function polishFormat(code: string): string {
  const parts = code.split(/("[^"]*"|\\.|\[[^\]]*\])/), bare = parts.filter((_, i) => i % 2 === 0).join('\u0001');
  const years = /r{2,4}/i.test(bare) && !/y/i.test(bare), hours = /g{1,2}(?=:)/i.test(bare) && !/h/i.test(bare);
  // Przecinek dziesiętny poznajemy po jednym lub dwóch zerach za nim albo po spacji między tysiącami; „0,000” i „#,##0” to zapis angielski.
  const number = !/[0#?]\.[0#?]/.test(bare) && (/[#0][ \u00a0][#0]{3}/.test(bare) || /[#0],0{1,2}(?![0#])/.test(bare));
  return parts.map((p, i) => {
    if (i % 2) return p;
    if (/^standardowe$/i.test(p.trim())) return 'General';
    if (years) p = p.replace(/r{2,4}/gi, (m) => 'y'.repeat(m.length === 3 ? 4 : m.length));
    if (hours) p = p.replace(/g{1,2}(?=:)/gi, (m) => 'h'.repeat(m.length));
    return number ? p.replace(/([#0?]),(?=[#0?])/g, '$1.').replace(/([#0])[ \u00a0](?=[#0]{3})/g, '$1,') : p;
  }).join('');
}
/** Liczba zapisana w warunku tekstem: 10, 0,5, 50% albo data. */
function criterionNumber(t: string): number | undefined {
  const text = t.trim(); if (!text) return undefined;
  if (/^[+-]?(?:\d+(?:[.,]\d*)?|[.,]\d+)(?:[eE][+-]?\d+)?%?$/.test(text)) {
    const pct = text.endsWith('%'), raw = (pct ? text.slice(0, -1) : text).replace(',', '.');
    return pct ? decimalPercent(raw, 1) : Number(raw);
  }
  if (!/^(?:\d{4}-\d{2}-\d{2}|\d{1,2}[./]\d{1,2}[./]\d{4})/.test(text)) return undefined;
  const date = calendarInput(text)?.v;
  return typeof date === 'number' ? date : undefined;
}
/** Warunek SUMA.JEŻELI i podobnych: liczby porównujemy z liczbami, teksty z tekstami, a puste komórki pasują tylko do "=", "" i "<>x". */
function criterion(c: Val): (v: Val) => boolean {
  if (isErr(c)) return (v) => isErr(v) && v.code === c.code;
  let op = '', rhs: Val = c === null ? 0 : c;
  if (typeof rhs === 'string') {
    const m = /^(<>|<=|>=|=|<|>)([\s\S]*)$/.exec(rhs);
    if (m) { op = m[1]; rhs = m[2]; }
    if (rhs === '') return op === '' ? (v) => v === null || v === '' : op === '=' ? (v) => v === null : op === '<>' ? (v) => v !== null : () => false;
  }
  const text = typeof rhs === 'string' ? rhs : '', bool = typeof rhs === 'boolean' ? rhs : /^(?:true|prawda)$/i.test(text) ? true : /^(?:false|fałsz)$/i.test(text) ? false : undefined;
  const num = typeof rhs === 'number' ? rhs : bool === undefined ? criterionNumber(text) : undefined;
  if (op === '' || op === '=' || op === '<>') {
    const pattern = num === undefined && bool === undefined ? exactLookup(text) : undefined;
    const same = (v: Val): boolean => v === null || isErr(v) ? false
      : num !== undefined ? (typeof v === 'number' ? compare(v, num, '=') : typeof v === 'string' && criterionNumber(v) === num)
      : bool !== undefined ? v === bool || (typeof v === 'string' && v.toLowerCase() === text.toLowerCase() && text !== '') : pattern!(v);
    return op === '<>' ? (v) => !same(v) : same;
  }
  if (num !== undefined) return (v) => typeof v === 'number' && compare(v, num, op);
  if (bool !== undefined) return (v) => typeof v === 'boolean' && compare(v, bool, op);
  return (v) => typeof v === 'string' && compare(v, text, op);
}

// ---------------- narzędzia: przepisywanie referencji ----------------
/** Zamienia referencje w formule funkcją f(sheet, r, c) -> tekst; reszta formuły bez zmian. */
export function mapRefs(src: string, f: (sheet: string | undefined, c1: string, r1: string, c2: string | undefined, r2: string | undefined, raw: string) => string): string {
  if (src.includes('[')) {
    // Nazwy kolumn w odwołaniach do tabel (np. Tab1[Q1]) nie są adresami komórek.
    let out = '', at = 0;
    const cut = new RegExp('"(?:[^"]|"")*"|\'(?:[^\']|\'\')*\'!|' + STRUCT, 'gu');
    for (const m of src.matchAll(cut)) {
      if (m[0][0] === '"' || m[0].endsWith('!')) continue;
      out += mapRefs(src.slice(at, m.index), f) + m[0]; at = m.index + m[0].length;
    }
    if (at) return out + (at < src.length ? mapRefs(src.slice(at), f) : '');
  }
  const re = /("([^"]|"")*")|((?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?(?![\p{L}\p{N}_.(])/gu;
  return src.replace(re, (m, str, _a, sheetPart, d1, c1, d2, r1, d3, c2, d4, r2, offset) => {
    if (str || (offset && /[\p{L}\p{N}_.\]]/u.test(src[offset-1]))) return m;
    const sheet = sheetPart ? sheetPart.slice(0, -1).replace(/^'|'$/g, '').replace(/''/g, "'") : undefined;
    return f(sheet, d1 + c1.toUpperCase(), d2 + r1, c2 ? d3 + c2.toUpperCase() : undefined, c2 ? d4 + r2 : undefined, m);
  });
}

/** Przesuwa referencje względne (jak przy kopiowaniu komórki o dr, dc). */
export function shiftFormula(src: string, dr: number, dc: number): string {
  const sh = (c: string, r: string): string => {
    const ac = c.startsWith('$'), ar = r.startsWith('$');
    const ci = colIndex(c.replace('$', '')) + (ac ? 0 : dc);
    const ri = parseInt(r.replace('$', ''), 10) + (ar ? 0 : dr);
    if (ci < 0 || ci >= 16384 || ri < 1 || ri > 1048576) return '#REF!';
    return `${ac ? '$' : ''}${colName(ci)}${ar ? '$' : ''}${ri}`;
  };
  return mapRefs(src, (sheet, c1, r1, c2, r2) => {
    const pre = sheetPrefix(sheet);
    const a=sh(c1,r1), b=c2 ? sh(c2,r2!) : '';
    return a==='#REF!' || b==='#REF!' ? '#REF!' : pre+a+(b?':'+b:'');
  });
}

/** Poprawia referencje po wstawieniu (delta>0) lub usunięciu (delta<0) wierszy/kolumn w arkuszu targetSheet. */
export function adjustFormula(src: string, curSheet: string, targetSheet: string, axis: 'row' | 'col', index: number, delta: number): string {
  const part = (s: string) => { const m = /^(\$?)([A-Za-z]+|\d+)$/.exec(s)!; return { abs: m[1], v: m[2] }; };
  const adj = (i: number, isEnd: boolean, single: boolean): number | null => {
    if (delta > 0) return i >= index ? i + delta : i;
    const n = -delta;
    if (i < index) return i;
    if (i >= index + n) return i - n;
    return single ? null : isEnd ? index - 1 : index;
  };
  return mapRefs(src, (sheet, c1, r1, c2, r2) => {
    if ((sheet ?? curSheet).toLowerCase() !== targetSheet.toLowerCase()) {
      const pre = sheetPrefix(sheet);
      return pre + c1 + r1 + (c2 ? ':' + c2 + r2 : '');
    }
    const one = (c: string, r: string, isEnd: boolean, single: boolean): string | null => {
      const cc = part(c), rr = part(r);
      let ci = colIndex(cc.v), ri = parseInt(rr.v, 10) - 1;
      const na = axis === 'col' ? adj(ci, isEnd, single) : adj(ri, isEnd, single);
      if (na === null || na < 0 || na >= (axis==='col'?16384:1048576)) return null;
      if (axis === 'col') ci = na; else ri = na;
      return `${cc.abs}${colName(ci)}${rr.abs}${ri + 1}`;
    };
    const pre = sheetPrefix(sheet);
    if (!c2) { const a = one(c1, r1, false, true); return a ? pre + a : '#REF!'; }
    const value = (c:string,r:string) => axis==='col' ? colIndex(part(c).v) : Number(part(r).v)-1;
    const start=value(c1,r1), end=value(c2,r2!);
    if (delta<0 && Math.min(start,end)>=index && Math.max(start,end)<index-delta) return '#REF!';
    const a = one(c1,r1,start>end,false), b = one(c2,r2!,start<=end,false);
    if (!a || !b) return '#REF!';
    return pre + a + ':' + b;
  });
}

/** Formuła wpisana przez użytkownika -> postać zapisywana w plikach (angielskie nazwy, przecinki). */
export function normalizeFormula(src: string): string {
  let arrayDepth=0;
  return src.split(/("(?:[^"]|"")*"|'(?:[^']|'')*')/).map((part, i) => {
    if (i % 2) return part;
    return part
      .replace(/[{};]/g,ch=>{if(ch==='{')arrayDepth++;else if(ch==='}')arrayDepth=Math.max(0,arrayDepth-1);return ch===';'&&!arrayDepth?',':ch;})
      .replace(/#(?:ZERO!|DZIEL\/0!|ARG!|WARTOŚĆ!|ADR!|NAZWA\?|LICZBA!|N\/D!|ROZLANIE!)/giu,m=>externalErrorCode(m.toUpperCase()))
      .replace(/[\p{L}_][\p{L}\p{N}_.]*(?=\()/gu, (id) => PL[id.toUpperCase()] ?? id.toUpperCase())
      .replace(/[\p{L}_][\p{L}\p{N}_.]*/gu, (word, at: number, input: string) => {
        if (!/^(?:PRAWDA|FAŁSZ)$/iu.test(word) || /^\s*!/.test(input.slice(at+word.length))) return word;
        return word.toUpperCase() === 'PRAWDA' ? 'TRUE' : 'FALSE';
      });
  }).join('');
}

/** Dla Excela: LET/LAMBDA -> _xlfn.* i parametry z prefiksem _xlpm. */
const XL_FN = /^(RRI|PDURATION|PHI|GAUSS|XLOOKUP|LET|LAMBDA|MAP|REDUCE|SCAN|BYROW|BYCOL|MAKEARRAY|ISOMITTED|AGGREGATE)$/i;
export function xlLet(f: string): string {
  if (!/\b(RRI|PDURATION|PHI|GAUSS|XLOOKUP|LET|LAMBDA|MAP|REDUCE|SCAN|BYROW|BYCOL|MAKEARRAY|ISOMITTED|AGGREGATE)\s*\(/i.test(f)) return f;
  let toks: Tok[];
  try { toks = tokenize(f); } catch { return f; }
  const names = new Set<string>();
  const stack: { kind: 'let' | 'lambda' | 'other'; arg: number }[] = [];
  let arrayDepth=0;
  toks.forEach((t, i) => {
    if(t.t==='lb'){arrayDepth++;return;}
    if(t.t==='rb'){arrayDepth--;return;}
    if(arrayDepth)return;
    if (t.t === 'lp') { const p = toks[i - 1]; stack.push({ kind: p?.t === 'id' && /^LET$/i.test(p.v) ? 'let' : p?.t === 'id' && /^LAMBDA$/i.test(p.v) ? 'lambda' : 'other', arg: 0 }); }
    else if (t.t === 'rp') stack.pop();
    else if (t.t === 'sep' && stack.length) stack[stack.length - 1].arg++;
    else if (t.t === 'id' && stack.length) {
      const top = stack[stack.length - 1]; const prev = toks[i - 1], next = toks[i + 1];
      const whole = (prev?.t === 'lp' || prev?.t === 'sep') && (next?.t === 'sep' || next?.t === 'rp');
      if (top.kind === 'let' && top.arg % 2 === 0 && next?.t === 'sep') names.add(t.v.toLowerCase());
      else if (top.kind === 'lambda' && whole && next?.t === 'sep') names.add(t.v.toLowerCase());
    }
  });
  arrayDepth=0;
  return toks.map((t, i) => {
    if (t.t === 'str') return '"' + t.v.replace(/"/g, '""') + '"';
    if(t.t==='lb'){arrayDepth++;return t.v;}
    if(t.t==='rb'){arrayDepth--;return t.v;}
    if (t.t === 'sep') return arrayDepth?t.v:',';
    if(arrayDepth)return t.v;
    if (t.t === 'id') {
      if (toks[i + 1]?.t === 'lp') return XL_FN.test(t.v) ? '_xlfn.' + t.v.toUpperCase() : names.has(t.v.toLowerCase()) ? '_xlpm.' + t.v : t.v;
      if (names.has(t.v.toLowerCase())) return '_xlpm.' + t.v;
    }
    return t.v;
  }).join('');
}
