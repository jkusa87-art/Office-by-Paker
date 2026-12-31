import {it,expect} from 'vitest';
import {blankSlide,newDeck,type El} from '../src/slides/model';
import {findSlideMatches,replaceSlideMatches} from '../src/slides/search';
it('P19-080 rejects aliased scalar label hits before an atomic replacement',()=>{
 const d=newDeck();
 const el:El={id:'label',type:'text',x:10,y:15,w:160,h:70,name:'Plan Plan',paras:[{runs:[{t:'text'}]}]};
 d.slides=[{...blankSlide(),els:[el]}];
 const hits=findSlideMatches(d,'Plan','metadata').hits;
 expect(hits).toHaveLength(2);
 const before=JSON.stringify(d);
 expect(replaceSlideMatches(d,[hits[0],{...hits[1],fieldIndex:1}],'X',true)).toBeNull();
 expect(JSON.stringify(d)).toBe(before);
 expect(replaceSlideMatches(d,hits,'X',true)).toBe(2);
 expect(el.name).toBe('X X');
});
