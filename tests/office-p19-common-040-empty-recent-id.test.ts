// @vitest-environment jsdom
import {it,expect,vi,afterEach} from 'vitest';
import {removeRecent} from '../src/recent';
afterEach(()=>vi.unstubAllGlobals());
it('P19-040 an empty or whitespace-only cache ID never clears unrelated recent files',async()=>{
 const open=vi.fn(()=>{throw Error('must not open database')});
 vi.stubGlobal('indexedDB',{open});
 expect(await removeRecent('')).toBe(false);
 expect(await removeRecent('   ')).toBe(false);
 expect(open).not.toHaveBeenCalled();
});
