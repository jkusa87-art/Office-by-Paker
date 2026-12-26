import {it,expect,vi} from 'vitest';
import {newWorkbook} from '../src/sheets/model';
import {replaceValidation,validationAt,scaleColor,sparkSvg,type Validation} from '../src/sheets/rules';
import {mountSheets} from '../src/sheets/sheetapp';

it('047 replaces or removes only the selected part of a validation range',()=>{
  const sh=newWorkbook().sheets[0];
  const old:Validation={r1:0,c1:0,r2:4,c2:4,kind:'whole',min:0,max:10};
  const target={r1:1,c1:1,r2:3,c2:3};
  sh.dv=replaceValidation([old],target,{...target,kind:'list',items:['Yes']});
  expect(sh.dv).toHaveLength(5);
  for(let r=0;r<5;r++)for(let c=0;c<5;c++){
    const inside=r>=1&&r<=3&&c>=1&&c<=3;
    expect(validationAt(sh,r,c)?.kind).toBe(inside?'list':'whole');
  }
  sh.dv=replaceValidation(sh.dv,target);
  expect(validationAt(sh,2,2)).toBeUndefined();
  expect(validationAt(sh,4,4)?.max).toBe(10);
});
it('048 invalid validation dialog inputs cannot delete or replace the existing rule',async()=>{
  const root=document.body.appendChild(document.createElement('main')),key='obp.sheets.draft.v1';
  const wb=newWorkbook();wb.sheets[0].dv=[{r1:0,c1:0,r2:0,c2:0,kind:'whole',min:0,max:10}];
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  localStorage.setItem(key,JSON.stringify({wb}));
  try{
    await mountSheets(root,null);
    root.querySelector<HTMLButtonElement>('#dvbtn')!.click();
    const form=root.querySelector<HTMLFormElement>('.modal')!;
    const submit=()=>form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
    root.querySelector<HTMLInputElement>('#dv-min')!.value='bad';submit();
    expect(root.contains(form)).toBe(true);
    root.querySelector<HTMLInputElement>('#dv-min')!.value='20';submit();
    expect(root.contains(form)).toBe(true);
    root.querySelector<HTMLSelectElement>('#dv-kind')!.value='list';
    root.querySelector<HTMLInputElement>('#dv-items')!.value='';submit();
    expect(root.contains(form)).toBe(true);
    window.dispatchEvent(new Event('pagehide'));
    expect(JSON.parse(localStorage.getItem(key)!).wb.sheets[0].dv).toEqual(wb.sheets[0].dv);
  }finally{window.dispatchEvent(new Event('paker:leave'));root.remove();localStorage.removeItem(key);vi.unstubAllGlobals();}
});
it('049 sparklines draw extreme finite data and ignore non-finite values',()=>{
  for(const kind of ['line','column'] as const){
    const svg=sparkSvg([-1e308,0,1e308,NaN,Infinity],kind,'#000000');
    expect(svg).not.toMatch(/NaN|Infinity/);
    expect(svg).toContain(kind==='line'?'<polyline':'<rect');
  }
  expect(sparkSvg([NaN,Infinity], 'line','#000000')).toBe('');
});
it('050 color scales interpolate across opposing extreme finite values',()=>{
  const colors=['#000000','#ffffff'];
  expect(scaleColor(colors,-1e308,-1e308,1e308)).toBe('#000000');
  expect(scaleColor(colors,0,-1e308,1e308)).toBe('#808080');
  expect(scaleColor(colors,1e308,-1e308,1e308)).toBe('#ffffff');
});
