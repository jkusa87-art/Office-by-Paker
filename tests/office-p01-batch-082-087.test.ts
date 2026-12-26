import {afterEach,expect,it,vi} from 'vitest';
import {columns,rows} from '../src/sheets/axisGeometry';
import {newSheet} from '../src/sheets/model';
import {imageSize,tableWidths,tasksFromHtml} from '../src/io/util';
import {printTable} from '../src/sheets/printTable';
import {paintSlide,parasToHtml} from '../src/slides/slideapp';
import {newDeck} from '../src/slides/model';
import {mountSheets} from '../src/sheets/sheetapp';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
it('082 invalid axis dimensions and indices cannot corrupt drawing anchors',()=>{
 const sh=newSheet('Data');sh.colW={0:NaN,1:-5,2:Infinity,300:120};sh.hiddenCols={3:true};
 const ax=columns(sh);
 expect(ax.offset(4)).toBe(288);
 expect(ax.offset(301)).toBe(300*96+24);
 expect(ax.locate(288)).toEqual({index:4,delta:0});
 expect(ax.locate(NaN)).toEqual({index:0,delta:0});
 expect(rows(sh).offset(1.7)).toBe(24);
});
it('083 imported task markers split across formatted runs are removed exactly once',()=>{
 const div=document.createElement('div');
 div.innerHTML=tasksFromHtml('<p><b>☑</b><span> </span><em>Task</em></p><p>☐ Next</p>');
 const items=div.querySelectorAll('li');
 expect(items).toHaveLength(2);expect(items[0].textContent).toBe('Task');
 expect(items[0].querySelector('em')?.textContent).toBe('Task');
 expect(items[0].getAttribute('data-checked')).toBe('true');
});
it('084 table geometry stays finite or rejects oversized spans before allocating',()=>{
 const cells=[{type:'tableCell',attrs:{colspan:2,colwidth:[1e308,1e308]}}];
 expect(tableWidths(cells,400)).toEqual([200,200]);
 expect(tableWidths([{type:'tableCell',attrs:{colspan:-1,colwidth:[Infinity]}}],400)).toEqual([400]);
 expect(()=>tableWidths([{type:'tableCell',attrs:{colspan:1000000}}],400)).toThrow(/kolumn/);
});
it('085 JPEG dimension parser skips fill bytes and standalone markers safely',()=>{
 const b=Uint8Array.from([255,216,255,255,1,255,192,0,11,8,0,20,0,30,1,1,17,0,255,217]);
 expect(imageSize(b)).toEqual({w:30,h:20});
 expect(imageSize(b.slice(0,13))).toBeNull();
 const zero=b.slice();zero[12]=0;zero[13]=0;
 expect(imageSize(zero)).toBeNull();
});
it('086 malformed spreadsheet dimensions cannot generate invalid print geometry',()=>{
 const sh=newSheet('Bad');sh.cells={'0,0':{v:1},'1,1':{v:2}};
 sh.colW={0:NaN,1:-1};sh.rowH={0:Infinity,1:0};
 const html=printTable(sh,(r,c)=>sh.cells[r+','+c]?.v??null);
 expect(html).not.toMatch(/NaN|Infinity|width:-|height:-/);
 expect(html).toContain('width:192px');expect(html).toContain('height:24px');
});
it('087 document-provided styles remain attribute text in spreadsheet and slide rendering',async()=>{
 const malicious='red" data-injected="yes';
 const div=document.createElement('div');
 div.innerHTML=parasToHtml([{runs:[{t:'Text',color:malicious}]}]);
 expect(div.querySelector('[data-injected]')).toBeNull();
 const deck=newDeck();deck.slides[0].els=[{id:'one',type:'triangle',x:0,y:0,w:40,h:30,fill:malicious}];
 paintSlide(div,deck,deck.slides[0]);expect(div.querySelector('[data-injected]')).toBeNull();
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const sh=newSheet('Bad');sh.cells['0,0']={v:'Text',s:{font:'A" data-injected="yes'}};
 localStorage.setItem('obp.sheets.draft.v1',JSON.stringify({wb:{sheets:[sh]}}));
 const main=document.body.appendChild(document.createElement('main'));await mountSheets(main,null);
 expect(main.querySelector('[data-injected]')).toBeNull();
 expect(main.querySelector('td[data-r="0"][data-c="0"]')?.textContent).toBe('Text');
});
