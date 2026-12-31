import {it,expect} from 'vitest';
import {blankSlide,newDeck,type El} from '../src/slides/model';
import {findSlideMatches,replaceSlideMatches} from '../src/slides/search';
it('P19-048 rejects replacement offsets inside surrogate pairs atomically',()=>{
 const d=newDeck();
 const el:El={id:'unicode',type:'text',x:10,y:15,w:160,h:70,paras:[{runs:[{t:'A😀B',b:true}]}]};
 d.slides=[{...blankSlide(),notes:'A😀B',els:[el]}];
 const rich=findSlideMatches(d,'😀','text').hits[0],note=findSlideMatches(d,'😀','notes').hits[0];
 expect(rich.length).toBe(2);expect(note.length).toBe(2);
 const before=JSON.stringify(d);
 expect(replaceSlideMatches(d,[rich,{...note,length:1}],'x')).toBeNull();
 expect(JSON.stringify(d)).toBe(before);
 expect(replaceSlideMatches(d,[{...rich,offset:rich.offset+1,length:1}],'x')).toBeNull();
 expect(JSON.stringify(d)).toBe(before);
 expect(replaceSlideMatches(d,[rich,note],'x')).toBe(2);
 expect(el.paras![0].runs.map(r=>r.t).join('')).toBe('AxB');
 expect(d.slides[0].notes).toBe('AxB');
});
