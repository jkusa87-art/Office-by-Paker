import {it,expect} from 'vitest';
import {boundedReplace,makeRegex,FindReplacementLimitError} from '../src/findbar';
it('P08-008 rejects amplified replacements before allocating excess output, preserves capture/context and literal dollar semantics',()=>{
 const options={matchCase:true,whole:false,regex:true};
 expect(()=>boundedReplace('a'.repeat(1000),makeRegex('a',options)!,'$'+String.fromCharCode(96),true,2000)).toThrow(FindReplacementLimitError);
 const source='xabz',pattern='(?<first>a)(b)',replacement='$2-$<first>-$&-$$-$01-$10-$'+String.fromCharCode(96)+"-$'";
 expect(boundedReplace(source,makeRegex(pattern,options)!,replacement,true,1000)).toBe(source.replace(new RegExp(pattern,'gu'),replacement));
 expect(boundedReplace('a',/a/g,'$&',false,100)).toBe('$&');
 expect(boundedReplace('😀',/(?:)/gu,'-',true,100)).toBe('-😀-');
});
