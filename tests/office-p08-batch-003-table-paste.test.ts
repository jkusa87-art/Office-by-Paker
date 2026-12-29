import {afterEach,it,expect,vi} from 'vitest';
import {makeTable} from '../src/slides/model';
import {tableDom} from '../src/slides/slideapp';
afterEach(()=>{document.getSelection()?.removeAllRanges();document.body.replaceChildren();});
function setup(){
  const el=makeTable(2,2);el.cells=[['ABCD','other'],['third','fourth']];
  const table=document.body.appendChild(tableDom(el,true));
  const cells=table.querySelectorAll<HTMLTableCellElement>('td');
  const select=(a:Node,ao:number,b:Node,bo:number)=>{
    const range=document.createRange();range.setStart(a,ao);range.setEnd(b,bo);
    const selection=document.getSelection()!;selection.removeAllRanges();selection.addRange(range);
  };
  const paste=(td:HTMLTableCellElement,plain:string,html:string)=>{
    const e=new Event('paste',{bubbles:true,cancelable:true});
    Object.defineProperty(e,'clipboardData',{value:{getData:(type:string)=>type==='text/plain'?plain:html}});
    td.dispatchEvent(e);return e;
  };
  return {table,cells,select,paste};
}
it('pastes only text into the selected cell and signals the live draft',()=>{
  const {table,cells,select,paste}=setup();const input=vi.fn();table.addEventListener('input',input);
  select(cells[0].firstChild!,1,cells[0].firstChild!,3);
  const event=paste(cells[0],'X\r\nY','<table><tr><td>unsafe</td></tr></table>');
  expect(event.defaultPrevented).toBe(true);
  expect(cells[0].textContent).toBe('AX\nYD');expect(cells[0].childElementCount).toBe(0);
  expect(cells[1].textContent).toBe('other');expect(table.querySelectorAll('tr')).toHaveLength(2);
  expect(input).toHaveBeenCalledOnce();
});
it('does not replace a selection spanning two table cells or use HTML-only data',()=>{
  const {cells,select,paste}=setup();
  select(cells[0].firstChild!,1,cells[1].firstChild!,2);
  expect(paste(cells[0],'bad','').defaultPrevented).toBe(true);
  expect(cells[0].textContent).toBe('ABCD');expect(cells[1].textContent).toBe('other');
  select(cells[0].firstChild!,1,cells[0].firstChild!,3);
  expect(paste(cells[0],'','<img src="x">').defaultPrevented).toBe(true);
  expect(cells[0].textContent).toBe('ABCD');expect(cells[0].childElementCount).toBe(0);
});
it('uses native plain-text insertion when supported to keep native undo',()=>{
  const {cells,select,paste}=setup();
  select(cells[0].firstChild!,1,cells[0].firstChild!,3);
  const old=Object.getOwnPropertyDescriptor(document,'execCommand');
  const native=vi.fn(()=>true);
  Object.defineProperty(document,'execCommand',{value:native,configurable:true});
  try {
    expect(paste(cells[0],'literal','<b>rich</b>').defaultPrevented).toBe(true);
    expect(native).toHaveBeenCalledWith('insertText',false,'literal');
    expect(cells[0].textContent).toBe('ABCD');
  } finally {if(old)Object.defineProperty(document,'execCommand',old);else Reflect.deleteProperty(document,'execCommand');}
});
