import {afterEach,it,expect,vi} from 'vitest';
import {makeTable} from '../src/slides/model';
import {tableDom} from '../src/slides/slideapp';
afterEach(()=>{document.getSelection()?.removeAllRanges();document.body.replaceChildren();vi.restoreAllMocks();});
it('P08-006 drops plain text at the target caret without inserting rich markup or changing another cell',()=>{
 const el=makeTable(2,2);el.cells=[['AB','other'],['third','fourth']];
 const table=document.body.appendChild(tableDom(el,true)),cells=table.querySelectorAll('td');
 const range=document.createRange();range.setStart(cells[0].firstChild!,1);range.collapse(true);
 const old=Object.getOwnPropertyDescriptor(document,'caretRangeFromPoint');
 Object.defineProperty(document,'caretRangeFromPoint',{configurable:true,value:()=>range});
 const event=(text:string)=>{const e=new Event('drop',{bubbles:true,cancelable:true});Object.defineProperty(e,'dataTransfer',{value:{getData:(type:string)=>type==='text/plain'?text:'<img src="x">'}});cells[0].dispatchEvent(e);return e;};
 try{
  expect(event('').defaultPrevented).toBe(true);expect(cells[0].textContent).toBe('AB');
  expect(event('X').defaultPrevented).toBe(true);expect(cells[0].textContent).toBe('AXB');
  expect(cells[0].childElementCount).toBe(0);expect(cells[1].textContent).toBe('other');
 }finally{if(old)Object.defineProperty(document,'caretRangeFromPoint',old);else Reflect.deleteProperty(document,'caretRangeFromPoint');}
});
