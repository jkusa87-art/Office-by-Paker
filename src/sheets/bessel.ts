// Integer-order Bessel functions. Use power series where cancellation is
// controlled, periodic quadrature for oscillatory J, and exponentially
// scaled integral quadrature for K and Y. Deliberately bounded arguments;
// never return an unbounded iteration or a nonfinite intermediate result.
type Kind='BESSELJ'|'BESSELI'|'BESSELK'|'BESSELY';

// Positive half of the 16-point Gauss-Legendre quadrature rule on [-1,1].
const nodes=[0.09501250983763744,0.2816035507792589,0.4580167776572274,0.6178762444026438,
  0.755404408355003,0.8656312023878318,0.9445750230732326,0.9894009349916499];
const weights=[0.1894506104550685,0.1826034150449236,0.1691565193950025,0.1495959888165767,
  0.1246289712555339,0.0951585116824928,0.06225352393864789,0.02715245941175409];
function integrate(fn:(t:number)=>number,a:number,b:number,pieces:number):number{
  const w=(b-a)/pieces;let sum=0,correction=0;
  for(let j=0;j<pieces;j++){
    const mid=a+(j+0.5)*w;let part=0;
    for(let i=0;i<8;i++){
      const step=w*nodes[i]/2;
      part+=weights[i]*(fn(mid-step)+fn(mid+step));
    }
    const y=part*w/2-correction,t=sum+y;correction=(t-sum)-y;sum=t;
  }
  return sum;
}
function series(x:number,n:number,modified:boolean):number {
  const logHalf=Math.log(x)-Math.LN2;
  let initial=n*logHalf;
  for(let k=2;k<=n;k++)initial-=Math.log(k);
  if(!modified){
    let term=1,sum=1,correction=0;
    for(let k=1;k<=10000;k++){
      term*=-x*x/(4*k*(n+k));
      const y=term-correction,t=sum+y;correction=(t-sum)-y;sum=t;
      if(Math.abs(term)<=Math.abs(sum)*2e-16||term===0)
        return Math.sign(sum)*Math.exp(initial+Math.log(Math.abs(sum)));
    }
    return NaN;
  }
  // Sum positive terms in log space, so tiny leading terms can grow and a
  // representable result cannot overflow just due to a scaled intermediate.
  let term=initial,logSum=initial;
  for(let k=1;k<=10000;k++){
    const ratio=2*logHalf-Math.log(k)-Math.log(n+k);
    term+=ratio;
    const top=Math.max(term,logSum);
    logSum=top+Math.log1p(Math.exp(Math.min(term,logSum)-top));
    if(ratio<0&&term-logSum< -38)return Math.exp(logSum);
  }
  return NaN;
}
function xHyperbolic(x:number,t:number,cosh:boolean):number {
  if(t<20)return x*(cosh?Math.cosh(t):Math.sinh(t));
  return Math.exp(Math.log(x)+t-Math.LN2)*(1+(cosh?1:-1)*Math.exp(-2*t));
}
// Scale the exponential integral at its peak to avoid overflow in exp(n*t),
// and subdivide enough to resolve the narrowest peak.
function hyperbolicIntegral(x:number,n:number,forK:boolean):number {
  const ratio=n/x;
  let peak=forK?Math.asinh(ratio):ratio>1?Math.acosh(ratio):0;
  if(!Number.isFinite(peak))peak=Math.log(n)-Math.log(x)+Math.LN2;
  const exponent=(t:number)=>n*t-xHyperbolic(x,t,forK);
  const top=exponent(peak);
  if(!Number.isFinite(top))return NaN;
  if(top>750)return Infinity;
  let end=Math.max(1,peak+1);
  while(end<760&&exponent(end)>top-45)end+=1;
  if(end>=760)return NaN;
  // Tighten the right endpoint after bracketing the decay; Y has a very
  // narrow boundary layer at t=0 when x greatly exceeds the order.
  let lo=peak,hi=end;
  for(let k=0;k<48;k++){
    const mid=(lo+hi)/2;
    if(exponent(mid)>top-45)lo=mid;else hi=mid;
  }
  end=hi;
  let start=0;
  // Discard only exponentially negligible tails. For odd Y the bracket
  // is 1-exp(-2*n*t), and K has a 1/2 factor from cosh.
  if(peak>1){
    start=peak-1;
    while(start>0&&exponent(start)>top-45)start-=1;
    start=Math.max(0,start);
  }
  const fn=(t:number)=>Math.exp(exponent(t)-top)*
    (forK?(1+Math.exp(-2*n*t))/2:n%2?-Math.expm1(-2*n*t):1+Math.exp(-2*n*t));
  const pieces=Math.ceil((end-start)*Math.max(4,Math.sqrt(Math.max(x,n))/2));
  if(pieces>100000)return NaN;
  // The parity-dependent second exponential can occupy a narrower interval
  // near zero even when the first exponential is broad (e.g. x=n).
  const boundary=45/(x+n);
  const scaled=start===0&&boundary<end
    ? integrate(fn,0,boundary,Math.max(8,Math.ceil(pieces*boundary/end)))+
      integrate(fn,boundary,end,pieces)
    : integrate(fn,start,end,pieces);
  return Math.exp(top+Math.log(scaled));
}
export function bessel(kind:Kind,x:number,order:number):number {
  if(!Number.isFinite(x)||!Number.isFinite(order)||order<0||order>=2001||Math.abs(x)>10000)return NaN;
  const n=Math.trunc(order), sign=x<0&&n%2?-1:1, abs=Math.abs(x);
  if(kind==='BESSELJ'||kind==='BESSELI'){
    if(x===0)return n===0?1:0;
    if(kind==='BESSELI')return sign*series(abs,n,true);
    // Keep alternating sums well-conditioned. In the high-order region
    // use downward Miller recurrence to avoid quadrature cancellation.
    if(abs<=10||abs*abs<4*(n+1))return sign*series(abs,n,false);
    if(n>abs+10){
      // Start well into the decaying region and normalize by
      // J_0(x)+2*sum(J_2k(x))=1.
      const limit=Math.ceil(n+Math.max(50,10*Math.sqrt(n)));
      let next=0,current=1,even=0,result=0;
      for(let k=limit;k>=1;k--){
        if(k===n)result=current;
        if(k%2===0)even+=2*current;
        let previous=2*k/abs*current-next;
        next=current;current=previous;
        if(Math.abs(current)>1e100){next*=1e-100;current*=1e-100;even*=1e-100;result*=1e-100;}
      }
      return sign*result/(current+even);
    }
    const oscillatory=integrate(t=>Math.cos(n*t-abs*Math.sin(t)),0,Math.PI,
      Math.ceil((n+abs)/3)+1)/Math.PI;
    return sign*oscillatory;
  }
  if(x<=0)return NaN;
  const tail=hyperbolicIntegral(x,n,kind==='BESSELK');
  if(kind==='BESSELK')return tail;
  const oscillatory=integrate(t=>Math.sin(x*Math.sin(t)-n*t),0,Math.PI,
    Math.ceil((n+x)/3)+1);
  return (oscillatory-tail)/Math.PI;
}
