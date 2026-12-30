import {it,expect,afterEach} from 'vitest';
import {measureBlocks,paginate,type PageBlock} from '../src/writer/pagination';

afterEach(()=>document.body.replaceChildren());
function geometry(el:Element,top:number,bottom:number){
 Object.defineProperty(el,'getBoundingClientRect',{value:()=>({top,bottom,width:100,height:bottom-top,left:0,right:100,x:0,y:top,toJSON:()=>({})})});
}
function block(html:string,top:number,bottom:number):PageBlock {
 const sheet=document.body.appendChild(document.createElement('div'));
 sheet.style.paddingTop='0';Object.defineProperty(sheet,'offsetWidth',{value:100});geometry(sheet,0,100);
 const doc=sheet.appendChild(document.createElement('div'));doc.innerHTML=html;geometry(doc.firstElementChild!,top,bottom);
 return measureBlocks(doc,sheet)[0];
}
it('P18-002 honors native table keep-with-next in visual pagination when a wrapped table and its following text fit together',()=>{
 const b=block('<div class="tableWrapper"><table data-table-keep-next="1"><tbody><tr><td>A</td></tr></tbody></table></div>',70,90);
 expect(b.keepNext).toBe(true);expect(b.keepLines).toBe(false);
 const following={top:90,bottom:110};
 expect(paginate([{...b,starts:()=>[70]},following],100).gaps[0]).toEqual({index:0,size:30});
 expect(paginate([{...b,keepNext:false,starts:()=>[70]},following],100).gaps[0]?.index).toBe(1);
});
it('P18-003 keeps a native do-not-split table together in visual page layout independently of keep-next',()=>{
 const b=block('<div class="tableWrapper"><table data-table-keep-together="1"><tbody><tr><td>A</td></tr><tr><td>B</td></tr></tbody></table></div>',65,130);
 expect(b.keepLines).toBe(true);expect(b.keepNext).toBe(false);
 const rows={...b,starts:()=>[65,90,115]};
 expect(paginate([rows],100).gaps[0]).toEqual({index:0,size:35});
 expect(paginate([{...rows,keepLines:false}],100).gaps).toHaveLength(0);
});
it('P18-004 respects the explicit disabled widow/orphan setting when preview splitting short or long paragraphs',()=>{
 const b=block('<p data-widow-control="0">Text</p>',90,120);
 expect(b.widowControl).toBe(false);
 const lines={...b,starts:()=>[90,100,110]};
 expect(paginate([lines],100).gaps).toHaveLength(0);
 expect(paginate([{...lines,widowControl:true}],100).gaps[0].size).toBe(10);
 const long={top:30,bottom:110,starts:()=>[30,50,70,90]};
 expect(paginate([{...long,widowControl:false}],100).cuts).toEqual([90]);
 expect(paginate([long],100).cuts).toEqual([70]);
});
it('P18-005 accounts for every physical page across large vertical spaces and manual breaks, retaining safety limits',()=>{
 expect(paginate([{top:5,bottom:10},{top:350,bottom:360}],100).cuts).toEqual([100,200,300]);
 expect(paginate([{top:5,bottom:10},{top:350,bottom:350,manual:true}],100)).toEqual({cuts:[100,200,300,400],gaps:[{index:1,size:50}]});
 expect(paginate([{top:1e10,bottom:1e10+1}],100)).toEqual({cuts:[],gaps:[]});
 expect(paginate([{top:0,bottom:100}],100)).toEqual({cuts:[],gaps:[]});
});
