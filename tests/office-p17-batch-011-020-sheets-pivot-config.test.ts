import {it,expect} from 'vitest';
import {mountPivotConfigurator,writePivotTable} from '../src/sheets/pivotConfig';
import {buildPivotTable,pivotCategoryKey} from '../src/sheets/pivot';
import {newWorkbook,newSheet} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';

it('P17-011–020 field configuration UI supports selection, order, measures, typed filtering and safe source labels',()=>{
  const data:unknown[][]=[['<img src=x onerror=alert(1)>','Category','Price'],
    ['A',1,10],['A','1',20],['B',1,30]];
  const host=document.body.appendChild(document.createElement('div'));
  try{
    const ui=mountPivotConfigurator(host,data);
    const click=(label:string)=>host.querySelector<HTMLButtonElement>('button[aria-label="'+label+'"]')!.click();
    expect(host.querySelector('img')).toBeNull();
    click('Dodaj pole Wiersze');
    const rows=host.querySelectorAll<HTMLSelectElement>('select[aria-label="Pole Wiersze"]');
    rows[1].value='1';
    const dimension=rows[1].closest('.pivot-dimension')!;
    dimension.querySelector<HTMLButtonElement>('button[aria-label="Przesuń pole Wiersze wyżej"]')!.click();
    expect(ui.getSpec().rows.map(r=>r.field)).toEqual([1,0]);
    const measure=host.querySelector<HTMLSelectElement>('select[aria-label="Pole wartości"]')!;
    measure.value='2';
    click('Dodaj wartość');
    const funcs=host.querySelectorAll<HTMLSelectElement>('select[aria-label="Funkcja agregacji"]');
    funcs[1].value='avg';
    const displays=host.querySelectorAll<HTMLSelectElement>('select[aria-label="Sposób prezentacji wartości"]');
    displays[1].value='grandPercent';
    click('Dodaj filtr');
    const filter=host.querySelector<HTMLSelectElement>('select[aria-label="Pole filtru"]')!;
    filter.value='1';filter.dispatchEvent(new Event('change'));
    const values=host.querySelector<HTMLSelectElement>('select[aria-label="Uwzględnione wartości filtru"]')!;
    for(const option of Array.from(values.options))option.selected=option.value===pivotCategoryKey(1);
    const spec=ui.getSpec();
    expect(spec.filters).toEqual([{field:1,include:[pivotCategoryKey(1)]}]);
    expect(spec.measures.map(m=>[m.field,m.fn,m.display])).toEqual([[2,'sum','value'],[2,'avg','grandPercent']]);
    expect(buildPivotTable(data,spec).includedRows).toBe(2);
    expect(host.querySelectorAll('button[type="submit"]')).toHaveLength(0);
  }finally{host.remove();}
});
it('P17 expanded pivot value table keeps numbers, hierarchical headings and percentage formats through XLSX/ODS export',async()=>{
  const source=[['Region','City','Period','Value'],['A','X','M1',2],['A','Y','M1',3],['B','Z','M2',5]];
  const table=buildPivotTable(source,{
    rows:[{field:0,subtotal:true},{field:1}],columns:[{field:2}],
    measures:[{field:3,fn:'sum'},{field:3,fn:'sum',display:'grandPercent'}]
  });
  const wb=newWorkbook(),sh=newSheet('Przestawna');wb.sheets=[sh];writePivotTable(sh,table);
  for(const copy of [await importXlsx(await exportXlsx(wb)),await importOds(await exportOds(wb))]){
    const ev=new Evaluator(copy);
    for(let r=0;r<table.matrix.length;r++)for(let c=0;c<table.matrix[r].length;c++){
      const expected=table.matrix[r][c];if(expected===null)continue;
      expect(ev.value(0,r,c)).toBe(expected);
      if(r>=table.headerRows&&table.percentageColumns[c]&&typeof expected==='number')
        expect(copy.sheets[0].cells[r+','+c].s?.fmt).toContain('%');
    }
  }
});
