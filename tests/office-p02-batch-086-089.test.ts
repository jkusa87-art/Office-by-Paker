import { describe,it,expect } from 'vitest';
import { agileHash,agileSpin,agileCipher,encryptedPackageSize,Unsupported } from '../src/io/crypto';

describe('Office P02 — Agile header validation',()=>{
  it('P02-086 supports standard dashed SHA names without accepting prototype names',()=>{
    for (const [a,b,size] of [['SHA1','SHA-1',20],['SHA256','SHA-256',32],['SHA384','SHA-384',48],['SHA512','SHA-512',64]] as const) {
      expect(agileHash(a)).toEqual({name:b,size});
      expect(agileHash(b)).toEqual({name:b,size});
    }
    for (const value of ['constructor','__proto__','SHA3','']) expect(()=>agileHash(value)).toThrow(Unsupported);
  });
  it('P02-087 rejects invalid password hash iteration counts before deriving a key',()=>{
    expect(agileSpin('0')).toBe(0);
    expect(agileSpin('100000')).toBe(100000);
    expect(agileSpin('10000000')).toBe(10000000);
    for(const value of ['','-1','1.5','Infinity','10000001','1e9','0x10','9007199254740993'])
      expect(()=>agileSpin(value)).toThrow(/spinCount/);
  });
  it('P02-088 rejects wrong encrypted package lengths and incomplete padding',()=>{
    const bytes=new Uint8Array(8+32), d=new DataView(bytes.buffer);
    d.setBigUint64(0,17n,true);
    expect(encryptedPackageSize(bytes)).toBe(17);
    for(const n of [0n,16n,33n,2n**60n]) {
      d.setBigUint64(0,n,true);
      expect(()=>encryptedPackageSize(bytes)).toThrow(Unsupported);
    }
    d.setBigUint64(0,17n,true);
    expect(()=>encryptedPackageSize(bytes.subarray(0,39))).toThrow(Unsupported);
    expect(()=>encryptedPackageSize(bytes.subarray(0,7))).toThrow(Unsupported);
  });
  it('P02-089 validates both cipher metadata sets before password or data decryption',()=>{
    const good:Record<string,string>={hashAlgorithm:'SHA-256',keyBits:'256',blockSize:'16',saltSize:'16',hashSize:'32',
      cipherAlgorithm:'AES',cipherChaining:'ChainingModeCBC',saltValue:'AAAAAAAAAAAAAAAAAAAAAA=='};
    const parse=(over:Record<string,string>)=>agileCipher(n=>({...good,...over})[n]??'');
    expect(parse({}).bits).toBe(256);
    expect(parse({keyBits:'128'}).bits).toBe(128);
    const invalid: Record<string,string>[] = [{cipherChaining:'ChainingModeCFB'},{cipherAlgorithm:'RC2'},{blockSize:'8'},{keyBits:'512'},
      {hashSize:'1'},{saltSize:'17'},{saltSize:'0'}];
    for(const bad of invalid) expect(()=>parse(bad)).toThrow(Unsupported);
  });
});
