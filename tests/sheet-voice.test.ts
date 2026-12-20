import {expect, it, vi} from 'vitest';
import {mountSheets} from '../src/sheets/sheetapp';

async function dictate(words:string[]) {
  const root = document.body.appendChild(document.createElement('main'));
  localStorage.clear();
  vi.stubGlobal('matchMedia', () => ({matches:false,addEventListener(){},removeEventListener(){}}));
  vi.stubGlobal('SpeechRecognition', class {
    onresult!: (event:unknown)=>void;
    onend!: ()=>void;
    start() { queueMicrotask(() => {
      this.onresult({results:[[{transcript:words.shift() ?? 'stop'}]]}); this.onend();
    }); }
    abort(){this.onend();}
  });
  try {
    await mountSheets(root,null);
    words.push('stop');
    root.querySelector<HTMLButtonElement>('#voice')!.click();
    await vi.waitFor(() => expect(words.length).toBe(0));
    window.dispatchEvent(new Event('pagehide'));
    return JSON.parse(localStorage.getItem('obp.sheets.draft.v1')!).wb.sheets[0];
  } finally {
    window.dispatchEvent(new Event('paker:leave'));
    root.remove(); vi.unstubAllGlobals();
  }
}
it('spoken rows and literal values preserve zeros and formula text',async()=>{
  const s = await dictate(['idź do komórki B trzy','wpisz dosłownie 0012','wpisz dosłownie =2+2','początek arkusza','Start','koniec danych','w prawo','Wynik']);
  expect(s.cells['2,1'].v).toBe('0012');
  expect(s.cells['3,1'].v).toBe('=2+2');
  expect(s.cells['0,0'].v).toBe('Start');
  expect(s.cells['3,2'].v).toBe('Wynik');
});
it('rejects invalid addresses and dangerous ranges without moving',async()=>{
  const s = await dictate(['idź do B2','idź do A0','zaznacz A1 do ZZ999999','zaznacz A1 do C100000','Test']);
  expect(s.cells['1,1'].v).toBe('Test');
});
it('keeps content and never merges on unmerge',async()=>{
  const s = await dictate(['idź do B1','Dane','zaznacz A1 do B1','scal','zaznacz A2 do B2','rozdziel komórki','zaznacz A trzy do B trzy','scal','scal']);
  expect(s.cells['0,1'].v).toBe('Dane');
  expect(s.merges).toEqual([{r1:2,c1:0,r2:2,c2:1}]);
});
it('freezes headings and hides ranges',async()=>{
  const s = await dictate(['zamroź pierwszy wiersz','zamroź','zaznacz B2 do C3','ukryj kolumny','ukryj wiersze']);
  expect(s.freeze).toEqual({rows:1,cols:0});
  expect(s.hiddenCols).toEqual({1:true,2:true});
  expect(s.hidden).toEqual({1:true,2:true});
});
it('restores visibility and freezes only the first column',async()=>{
  const s = await dictate(['idź do B2','ukryj kolumny','ukryj wiersze','pokaż wszystkie wiersze','pokaż wszystkie kolumny','zamroź pierwszą kolumnę']);
  expect(s.freeze).toEqual({rows:0,cols:1});
  expect(s.hiddenCols).toBeUndefined();
  expect(s.hidden).toBeUndefined();
});
