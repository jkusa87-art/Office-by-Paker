import {afterEach,expect,it,vi} from 'vitest';
import {newWorkbook,type Sheet} from '../src/sheets/model';
import {planSingleCellWrite} from '../src/sheets/fill';
import {mountSheets} from '../src/sheets/sheetapp';
import * as panel from '../src/ai/panel';

const draft='obp.sheets.draft.v1';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem(draft);vi.restoreAllMocks();vi.unstubAllGlobals();});
async function mount(initial:Partial<Sheet>){
 const wb=newWorkbook();Object.assign(wb.sheets[0],initial);
 localStorage.setItem(draft,JSON.stringify({wb}));
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const root=document.body.appendChild(document.createElement('main'));
 const mock=vi.spyOn(panel,'mountAiPanel').mockReturnValue({toggle(){}});
 await mountSheets(root,null);
 const read=():Sheet=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(draft)!).wb.sheets[0];};
 const key=(key:string,ctrlKey=false)=>root.querySelector('#gridwrap')!.dispatchEvent(new KeyboardEvent('keydown',{key,ctrlKey,bubbles:true,cancelable:true}));
 return {root,read,key,mock};
}
it('P01-032: manual edits validate calculated formulas, allow merged anchors and reject covered cells',async()=>{
 const initial={cells:{'0,0':{v:2,note:'keep'}},dv:[{r1:0,c1:0,r2:0,c2:0,kind:'whole' as const,min:1,max:10}]};
 const {root,read,key}=await mount(initial);
 const fx=root.querySelector<HTMLInputElement>('#fx')!;
 const edit=(value:string)=>{fx.focus();fx.value=value;fx.dispatchEvent(new Event('input'));fx.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true,cancelable:true}));};
 edit('=20');expect(read().cells['0,0']).toEqual({v:2,note:'keep'});
 edit('=2+3');expect(read().cells['0,0']).toMatchObject({f:'2+3',note:'keep'});
 key('z',true);expect(read().cells['0,0']).toEqual({v:2,note:'keep'});
 const wb=newWorkbook();wb.sheets[0].merges=[{r1:1,c1:0,r2:1,c2:1}];
 expect(planSingleCellWrite(wb,0,1,0,{v:'anchor'}).ok).toBe(true);
 expect(planSingleCellWrite(wb,0,1,1,{v:'covered'}).ok).toBe(false);
 wb.sheets[0].cells['3,0']={f:'SEQUENCE(2,2)'};
 expect(planSingleCellWrite(wb,0,3,1,{v:3}).ok).toBe(false);
 expect(planSingleCellWrite(wb,0,3,0,{v:3}).ok).toBe(true);
});
it('P01-033: rejected voice input does not overwrite or advance past the validated cell',async()=>{
 const words=['wpisz dosłownie niedozwolone','7','stop'];
 vi.stubGlobal('SpeechRecognition',class{
  onresult!:(event:unknown)=>void;onend!:()=>void;
  start(){queueMicrotask(()=>{this.onresult({results:[[{transcript:words.shift()??'stop'}]]});this.onend();});}
  abort(){this.onend();}
 });
 const {root,read}=await mount({dv:[{r1:0,c1:0,r2:0,c2:0,kind:'whole',min:1,max:10}],cells:{'0,0':{v:2,note:'keep'}}});
 root.querySelector<HTMLButtonElement>('#voice')!.click();
 await vi.waitFor(()=>expect(words).toHaveLength(0));
 expect(read().cells['0,0']).toMatchObject({v:7,note:'keep'});
 expect(read().cells['1,0']).toBeUndefined();
});
it('P01-034: AI formula insertion checks cell validation before modifying user data',async()=>{
 const {read,mock,key}=await mount({cells:{'0,0':{v:2,s:{b:true},note:'keep'}},dv:[{r1:0,c1:0,r2:0,c2:0,kind:'whole',min:1,max:10}]});
 const action=mock.mock.calls[0][1].actions.find(a=>a.label.includes('Wstaw formułę'))!;
 action.run('=100');expect(read().cells['0,0']).toEqual({v:2,s:{b:true},note:'keep'});
 action.run('=2+3');expect(read().cells['0,0']).toMatchObject({f:'2+3',s:{b:true},note:'keep'});
 key('z',true);expect(read().cells['0,0']).toEqual({v:2,s:{b:true},note:'keep'});
});
