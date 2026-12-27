import { describe,it,expect,vi } from 'vitest';
import { createCipheriv,createHash,createHmac,webcrypto } from 'node:crypto';
import { readAgileHeader,readPasswordCiphertexts,decryptOoxml,Unsupported,WrongPassword } from '../src/io/crypto';

const E='http://schemas.microsoft.com/office/2006/encryption';
const P='http://schemas.microsoft.com/office/2006/keyEncryptor/password';
const C='http://schemas.microsoft.com/office/2006/keyEncryptor/certificate';
const header=(key:string,integrity='')=>`<e:encryption xmlns:e="${E}" xmlns:p="${P}" xmlns:c="${C}">
<e:keyData/>${integrity}<e:keyEncryptors><e:keyEncryptor uri="${C}"><c:encryptedKey/></e:keyEncryptor>${key}</e:keyEncryptors></e:encryption>`;
const pass=(attrs='')=>`<e:keyEncryptor uri="${P}"><p:encryptedKey ${attrs}/></e:keyEncryptor>`;
const hash=(...parts:Uint8Array[])=>createHash('sha256').update(Buffer.concat(parts)).digest();
const hex=(s:string)=>Buffer.from(s,'hex');
function encrypt(key:Buffer,iv:Buffer,bytes:Buffer) {
  const c=createCipheriv('aes-256-cbc',key,iv); c.setAutoPadding(false);
  const pad=Buffer.alloc(Math.ceil(bytes.length/16)*16); bytes.copy(pad);
  return Buffer.concat([c.update(pad),c.final()]);
}
const b64=(b:Buffer)=>b.toString('base64');
const le=(v:number)=>{const b=Buffer.alloc(4);b.writeUInt32LE(v);return b;};

// Independent, deterministic CFB container writer for two small streams.
// Fixtures are generated with Node crypto, production reads them using WebCrypto.
function cfb(info:Buffer,pkg:Buffer) {
  const SS=512,MS=64,END=0xfffffffe,FREE=0xffffffff;
  const ns=[info,pkg].map(x=>Math.ceil(x.length/MS)), starts=[0,ns[0]];
  const total=ns[0]+ns[1], rootSize=total*MS, rootCount=Math.ceil(rootSize/SS);
  if(total>128)throw new Error('test fixture too large');
  const b=Buffer.alloc((4+rootCount)*SS);
  b.set(hex('d0cf11e0a1b11ae1'));
  for(const [o,v] of [[24,0x3e],[26,3],[28,0xfffe],[30,9],[32,6]])b.writeUInt16LE(v,o);
  for(const [o,v] of [[44,1],[48,1],[56,4096],[60,2],[64,1],[68,END],[72,0]])b.writeUInt32LE(v,o);
  for(let i=0;i<109;i++)b.writeUInt32LE(i===0?0:FREE,76+i*4);
  for(let i=0;i<128;i++){b.writeUInt32LE(FREE,SS+i*4);b.writeUInt32LE(FREE,3*SS+i*4)}
  for(const [i,v] of [[0,0xfffffffd],[1,END],[2,END]])b.writeUInt32LE(v,SS+i*4);
  for(let i=0;i<rootCount;i++)b.writeUInt32LE(i===rootCount-1?END:4+i,SS+(3+i)*4);
  function entry(o:number,name:string,type:number,start:number,size:number){
    Buffer.from(name+'\0','utf16le').copy(b,o);b.writeUInt16LE(2*(name.length+1),o+64);b[o+66]=type;
    b.writeUInt32LE(start,o+116);b.writeUInt32LE(size,o+120);
  }
  entry(2*SS,'Root Entry',5,3,rootSize);
  for(const [i,name] of ['EncryptionInfo','EncryptedPackage'].entries()){
    const data=[info,pkg][i],start=starts[i];
    entry(2*SS+(i+1)*128,name,2,start,data.length);
    for(let k=0;k<ns[i];k++)b.writeUInt32LE(k===ns[i]-1?END:start+k+1,3*SS+(start+k)*4);
    data.copy(b,4*SS+start*MS);
  }
  return new Uint8Array(b);
}
function encryptedFixture(macLength:number,corrupt=false){
  const password='fixture',salt=Buffer.alloc(16,0x11),ds=Buffer.alloc(16,0x22),secret=Buffer.alloc(32,0x33);
  const verifier=Buffer.alloc(16,0x44),spin=3;
  let h=hash(salt,Buffer.from(password,'utf16le'));
  for(let i=0;i<spin;i++)h=hash(le(i),h);
  const key=(block:string)=>hash(h,hex(block));
  // Valid empty ZIP end-of-central-directory record (22 bytes).
  const plain=Buffer.alloc(22);plain.writeUInt32LE(0x06054b50,0);
  const length=Buffer.alloc(8);length.writeBigUInt64LE(BigInt(plain.length));
  const pkg=Buffer.concat([length,encrypt(secret,hash(ds,le(0)).subarray(0,16),plain)]);
  const mk=Buffer.alloc(macLength,0x55),mac=createHmac('sha256',mk).update(pkg).digest();
  const dataIV=(x:string)=>hash(ds,hex(x)).subarray(0,16);
  const params='hashAlgorithm="SHA-256" keyBits="256" blockSize="16" saltSize="16" hashSize="32" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC"';
  const xml=`<e:encryption xmlns:e="${E}" xmlns:p="${P}"><e:keyData ${params} saltValue="${b64(ds)}"/>
<e:dataIntegrity encryptedHmacKey="${b64(encrypt(secret,dataIV('5fb2ad010cb9e1f6'),mk))}" encryptedHmacValue="${b64(encrypt(secret,dataIV('a0677f02b22c8433'),mac))}"/>
<e:keyEncryptors><e:keyEncryptor uri="${P}"><p:encryptedKey ${params} saltValue="${b64(salt)}" spinCount="${spin}"
encryptedVerifierHashInput="${b64(encrypt(key('fea7d2763b4b9e79'),salt,verifier))}"
encryptedVerifierHashValue="${b64(encrypt(key('d7aa0f6d3061344e'),salt,hash(verifier)))}"
encryptedKeyValue="${b64(encrypt(key('146e0be7abacd0d6'),salt,secret))}"/></e:keyEncryptor></e:keyEncryptors></e:encryption>`;
  if(corrupt)pkg[8]^=1;
  return {data:cfb(Buffer.concat([hex('0400040040000000'),Buffer.from(xml)]),pkg),plain,password};
}
describe('Office P02 — Agile XML, verifier and integrity',()=>{
  it('P02-090 selects the password key by namespace, even with a preceding certificate',()=>{
    const result=readAgileHeader(header(pass('spinCount="7"')));
    expect(result.kd.namespaceURI).toBe(E);
    expect(result.ke.namespaceURI).toBe(P);
    expect(result.ke.getAttribute('spinCount')).toBe('7');
    expect(()=>readAgileHeader(header(pass()+pass()))).toThrow(Unsupported);
    expect(()=>readAgileHeader(header('<e:keyEncryptor uri="'+P+'"><c:encryptedKey/></e:keyEncryptor>'))).toThrow(Unsupported);
    expect(()=>readAgileHeader('<bad>')).toThrow(Unsupported);
  });
  it('P02-091 rejects invalid ciphertext field lengths before key derivation',()=>{
    const a=Buffer.alloc(16).toString('base64'),b=Buffer.alloc(32).toString('base64');
    const parse=(x:string)=>readPasswordCiphertexts(readAgileHeader(header(pass(x))).ke,16,32,256);
    expect(parse(`encryptedVerifierHashInput="${a}" encryptedVerifierHashValue="${b}" encryptedKeyValue="${b}"`).key.length).toBe(32);
    expect(()=>parse(`encryptedVerifierHashInput="${b}" encryptedVerifierHashValue="${b}" encryptedKeyValue="${b}"`)).toThrow(Unsupported);
    expect(()=>parse(`encryptedVerifierHashInput="${a}" encryptedVerifierHashValue="!!!!" encryptedKeyValue="${b}"`)).toThrow(Unsupported);
    expect(()=>parse(`encryptedVerifierHashInput="${a}" encryptedVerifierHashValue="${b}" encryptedKeyValue="${a}"`)).toThrow(Unsupported);
  });
  it('P02-092 verifies data integrity and rejects tampering before returning plaintext',async()=>{
    vi.stubGlobal('crypto',webcrypto);
    try {
      for(const size of [16,32]){
        const f=encryptedFixture(size);
        expect([...await decryptOoxml(f.data,f.password)]).toEqual([...f.plain]);
        await expect(decryptOoxml(f.data,'wrong')).rejects.toBeInstanceOf(WrongPassword);
        const bad=encryptedFixture(size,true);
        await expect(decryptOoxml(bad.data,bad.password)).rejects.toThrow(/integralności/);
      }
    }finally{vi.unstubAllGlobals()}
  });
});
