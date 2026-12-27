import { describe, it, expect } from 'vitest';
import { readCfb, Unsupported } from '../src/io/crypto';

const SS = 512, END = 0xfffffffe, FREE = 0xffffffff;
// Minimal CFB v3: FAT, directory, mini FAT, root mini stream. No external files.
function fixture() {
  const b = new Uint8Array(5 * SS), d = new DataView(b.buffer);
  b.set([0xd0,0xcf,0x11,0xe0,0xa1,0xb1,0x1a,0xe1]);
  d.setUint16(24, 0x3e, true); d.setUint16(26, 3, true); d.setUint16(28, 0xfffe, true);
  d.setUint16(30, 9, true); d.setUint16(32, 6, true);
  for (const [o,v] of [[44,1],[48,1],[56,4096],[60,2],[64,1],[68,END],[72,0]]) d.setUint32(o,v,true);
  for (let i=0;i<109;i++) d.setUint32(76+4*i,i===0?0:FREE,true);
  for (let i=0;i<128;i++) d.setUint32(SS+4*i,FREE,true);
  for (const [i,v] of [[0,0xfffffffd],[1,END],[2,END],[3,END]]) d.setUint32(SS+4*i,v,true);
  function entry(o:number,name:string,type:number,start:number,size:number) {
    for(let i=0;i<name.length;i++) d.setUint16(o+2*i,name.charCodeAt(i),true);
    d.setUint16(o+64,2*(name.length+1),true); b[o+66]=type;
    d.setUint32(o+116,start,true); d.setUint32(o+120,size,true);
  }
  entry(2*SS,'Root Entry',5,3,64);
  entry(2*SS+128,'Demo',2,0,5);
  for(let i=0;i<128;i++) d.setUint32(3*SS+4*i,FREE,true);
  d.setUint32(3*SS,END,true); b.set([1,2,3,4,5],4*SS);
  return {b,d};
}
describe('Office P02 — CFB import safety', () => {
  it('keeps a valid mini stream and supports a view with nonzero byteOffset', () => {
    const {b}=fixture(); const padded=new Uint8Array(b.length+7); padded.set(b,7);
    expect([...readCfb(padded.subarray(7)).get('Demo')!]).toEqual([1,2,3,4,5]);
  });
  it('P02-080 rejects malformed sector geometry and truncated headers', () => {
    expect(()=>readCfb(new Uint8Array(8))).toThrow(Unsupported);
    const {b,d}=fixture(); d.setUint16(30,31,true);
    expect(()=>readCfb(b)).toThrow(Unsupported);
    const clean=fixture().b;
    expect(()=>readCfb(clean.subarray(0,clean.length-1))).toThrow(Unsupported);
  });
  it('P02-081 rejects inconsistent or duplicate allocation sectors', () => {
    const {b,d}=fixture(); d.setUint32(44,2,true); d.setUint32(80,0,true);
    expect(()=>readCfb(b)).toThrow(/FAT/);
    const x=fixture(); x.d.setUint32(72,0xffffffff,true);
    expect(()=>readCfb(x.b)).toThrow(Unsupported);
  });
  it('P02-082 rejects cyclic, out-of-bounds and reserved sector chains', () => {
    for (const next of [1,100,FREE,0]) {
      const {b,d}=fixture(); d.setUint32(SS+4,next,true);
      expect(()=>readCfb(b)).toThrow(/łańcuch/);
    }
    const x=fixture(); x.d.setUint32(3*SS,0,true);
    expect(()=>readCfb(x.b)).toThrow(/łańcuch/);
  });
  it('P02-083 refuses invalid directory entries instead of reading adjacent data', () => {
    const {b,d}=fixture(); d.setUint16(2*SS+128+64,66,true);
    expect(()=>readCfb(b)).toThrow(/nazwa/);
    const x=fixture(); x.b[2*SS+66]=2;
    expect(()=>readCfb(x.b)).toThrow(/katalogu/);
  });
  it('P02-084 refuses truncated streams instead of returning partial or zero-padded data', () => {
    const {b,d}=fixture(); d.setUint32(2*SS+128+120,65,true);
    expect(()=>readCfb(b)).toThrow(/ministrumień/);
    const x=fixture(); x.d.setUint32(2*SS+120,513,true);
    expect(()=>readCfb(x.b)).toThrow(/niepełny strumień/);
  });
  it('P02-085 rejects cross-linked streams instead of repeatedly allocating the same sectors', () => {
    const {b,d}=fixture();
    const first=2*SS+128, second=first+128;
    b.set(b.slice(first,first+128),second);
    d.setUint16(second,'X'.charCodeAt(0),true);
    expect(()=>readCfb(b)).toThrow(/łańcuch/);
    const x=fixture(); x.d.setUint32(60,1,true);
    expect(()=>readCfb(x.b)).toThrow(/łańcuch/);
  });
});
