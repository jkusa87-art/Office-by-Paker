// Least-squares regression using scaled, reorthogonalized QR of centered
// predictor columns, rather than forming X'X (which squares its condition).
// Inputs are rectangular observations by predictors. A dependent column can
// be dropped, with coefficient and standard error zero, as in LINEST.
function sum(values:number[]):number {
  let total=0, correction=0;
  for(const value of values){
    const y=value-correction, t=total+y;
    correction=(t-total)-y;total=t;
  }
  return total;
}
function dot(a:number[],b:number[]):number {
  let total=0,correction=0;
  for(let i=0;i<a.length;i++){
    const y=a[i]*b[i]-correction,t=total+y;
    correction=(t-total)-y;total=t;
  }
  return total;
}
function dimensions(values:number[],intercept:boolean){
  // Subtract the first value before scaling where representable. This keeps
  // nearby large inputs distinct instead of losing bits in division.
  let origin=intercept?values[0]:0;
  let diffs=values.map(x=>x-origin);
  if(diffs.some(x=>!Number.isFinite(x))){origin=0;diffs=values.slice();}
  const scale=diffs.reduce((m,x)=>Math.max(m,Math.abs(x)),0)||1;
  const normalized=diffs.map(x=>x/scale);
  const mean=intercept?sum(normalized.map(x=>x/values.length)):0;
  return {origin,scale,mean,values:normalized.map(x=>x-mean)};
}
export type RegressionFit={
  coefficients:number[]; intercept:number;
  standardErrors:number[]; interceptError:number;
  r2:number; standardError:number; f:number; df:number;
  ssreg:number; ssres:number;
  predict:(row:number[])=>number;
};
export function fitRegression(x:number[][],y:number[],intercept:boolean):RegressionFit|undefined {
  const count=y.length,p=x[0]?.length??0;
  // Bound memory and work, including repeated QR orthogonalization. The
  // formula evaluator already imposes its own limit on materialized ranges.
  if(!count||!p||p>64||x.length!==count||count*p*p>16_000_000||
     x.some(row=>row.length!==p||row.some(v=>!Number.isFinite(v)))||
     y.some(v=>!Number.isFinite(v)))return;
  const xAxes=Array.from({length:p},(_,j)=>dimensions(x.map(row=>row[j]),intercept));
  const yAxis=dimensions(y,intercept), centered=yAxis.values;
  const q:number[][]=[],r:number[][]=[],active:number[]=[];
  for(let j=0;j<p;j++){
    const source=xAxes[j].values, v=source.slice(), projection=q.map(()=>0);
    const originalNorm=Math.sqrt(dot(v,v));
    if(!originalNorm)continue;
    for(let pass=0;pass<2;pass++){
      for(let k=0;k<q.length;k++){
        const a=dot(q[k],v);projection[k]+=a;
        for(let i=0;i<count;i++)v[i]-=a*q[k][i];
      }
    }
    const norm=Math.sqrt(dot(v,v));
    if(norm<=Math.max(count,p)*Number.EPSILON*originalNorm*8)continue;
    // Without an intercept at most count columns can be independent.
    // With centering there is one fewer independent dimension.
    if(q.length>=count-(intercept?1:0))continue;
    for(let k=0;k<q.length;k++)r[k].push(projection[k]);
    r.push([...q.map(()=>0),norm]);
    q.push(v.map(v=>v/norm));active.push(j);
  }
  const rank=q.length,df=count-rank-(intercept?1:0);
  const qty=q.map(qk=>dot(qk,centered));
  const solve=(rhs:number[]):number[]=>{
    const solution=rhs.slice();
    for(let j=rank-1;j>=0;j--){
      for(let k=j+1;k<rank;k++)solution[j]-=r[j][k]*solution[k];
      solution[j]/=r[j][j];
    }
    return solution;
  };
  const b=solve(qty), beta=Array(p).fill(0) as number[];
  active.forEach((j,k)=>beta[j]=b[k]);
  const normalizedPredict=(row:number[])=>sum([
    yAxis.mean,
    ...row.map((v,j)=>{
      if(!beta[j])return 0;
      const axis=xAxes[j],diff=v-axis.origin;
      return beta[j]*((Number.isFinite(diff)?diff/axis.scale:v/axis.scale-axis.origin/axis.scale)-axis.mean);
    })
  ]);
  const predict=(row:number[])=>yAxis.origin+normalizedPredict(row)*yAxis.scale;
  const coefficients=xAxes.map((a,j)=>beta[j]?beta[j]*yAxis.scale/a.scale:0);
  const offset=intercept?predict(Array(p).fill(0)):0;
  const residual=centered.map((v,i)=>v-sum(active.map(j=>beta[j]*xAxes[j].values[i])));
  const sse=dot(residual,residual);
  const sst=dot(centered,centered), ssr=Math.max(0,sst-sse);
  const exact=sse<=sst*Number.EPSILON**2*Math.max(count,p)*64;
  const rss=exact?0:sse;
  const mse=df>0?rss/df:NaN;
  const standardErrors=Array(p).fill(0) as number[];
  let interceptVariance=1/count;
  if(df>0){
    // Each column of R inverse contributes to the coefficient variances.
    // For the offset, transform the original (rather than centered) means.
    const normalizedMeans=active.map(j=>xAxes[j].origin/xAxes[j].scale+xAxes[j].mean);
    const variances=Array(rank).fill(0) as number[];
    for(let k=0;k<rank;k++){
      const rhs=Array(rank).fill(0);rhs[k]=1;
      const inverseColumn=solve(rhs);
      inverseColumn.forEach((v,j)=>variances[j]+=v*v);
      if(intercept)interceptVariance+=dot(normalizedMeans,inverseColumn)**2;
    }
    active.forEach((j,k)=>standardErrors[j]=Math.sqrt(mse*variances[k])*yAxis.scale/xAxes[j].scale);
  }else active.forEach(j=>standardErrors[j]=NaN);
  return {
    coefficients, intercept:offset,standardErrors,
    interceptError:intercept?Math.sqrt(mse*interceptVariance)*yAxis.scale:NaN,
    r2:sst?Math.min(1,ssr/sst):1,standardError:Math.sqrt(mse)*yAxis.scale,
    f:rank&&rss>0&&df>0?(ssr/rank)/mse:NaN,df,
    ssreg:(Math.sqrt(exact?sst:ssr)*yAxis.scale)**2,
    ssres:(Math.sqrt(rss)*yAxis.scale)**2,predict
  };
}
