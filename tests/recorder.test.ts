import {afterEach, expect, test, vi} from 'vitest'
import {listen, stopListening} from '../src/speech'
import * as ai from '../src/ai/core'

afterEach(() => {
  stopListening()
  vi.useRealTimers()
  vi.restoreAllMocks()
  vi.unstubAllGlobals()
})

async function record(mode: string, elapsed: number) {
  vi.useFakeTimers()
  vi.stubGlobal('paker', {})
  const release = vi.fn()
  vi.stubGlobal('navigator', {mediaDevices:{getUserMedia:async()=>({getTracks:()=>[{stop:release}]})}})
  vi.stubGlobal('AudioContext', class {
    resume(){ return mode === 'blocked' ? Promise.reject(Error('blocked')) : Promise.resolve() }
    createAnalyser() {
      if (mode === 'disconnect') return {getFloatTimeDomainData:()=>{throw Error('lost')}}
      if (mode === 'legacy') return {getByteTimeDomainData:(b:Uint8Array)=>b.fill(170)}
      return {getFloatTimeDomainData:(b:Float32Array)=>b.fill(mode === 'silent' ? 0 : .25)}
    }
    createMediaStreamSource(){return {connect(){}}}
    close(){}
  })
  vi.stubGlobal('MediaRecorder', class {
    onerror?: () => void
    onstop?: () => void
    ondataavailable?: (e:{data:Blob}) => void
    state='recording'
    start() {
      if (mode === 'error') setTimeout(()=>this.onerror?.(),100)
      if (mode === 'early') setTimeout(()=>this.stop(),150)
    }
    stop() {
      this.state='inactive'
      if (mode === 'missing' || mode === 'cancel') return
      if (mode !== 'empty') this.ondataavailable?.({data:new Blob(['sample'])})
      this.onstop?.()
    }
  })
  vi.spyOn(ai,'loadAiSettings').mockReturnValue({consent:true,key:'test',provider:'openai',baseUrl:'https://example.invalid'} as any)
  const send = vi.fn().mockResolvedValue({ok:true,json:async()=>({text:'tekst'})})
  vi.stubGlobal('fetch',send)
  let result='pending'
  void listen().then(t=>{result=t},e=>{result=e.message})
  await vi.advanceTimersByTimeAsync(elapsed)
  if (mode === 'cancel') { stopListening(); await vi.advanceTimersByTimeAsync(1) }
  return {result,release,send}
}

test('recorder error releases microphone without waiting for silence', async()=>{
  const {result,release}=await record('error',200)
  expect(release).toHaveBeenCalledOnce()
  expect(result).toMatch(/nagrywania/)
})
test('unexpected stop processes recorded speech immediately', async()=>{
  expect((await record('early',200)).result).toBe('tekst')
})
test('missing stop event cannot hold microphone indefinitely', async()=>{
  const {result,release}=await record('missing',36000)
  expect(release).toHaveBeenCalledOnce()
  expect(result).toMatch(/zakończyć/)
})
test('cancel releases the track even with a broken stop event', async()=>{
  expect((await record('cancel',100)).release).toHaveBeenCalledOnce()
})
test('byte-only analyser can detect speech', async()=>{
  expect((await record('legacy',31000)).result).toBe('tekst')
})
test('empty capture never reaches a transcription provider', async()=>{
  const {result,send}=await record('empty',31000)
  expect(send).not.toHaveBeenCalled()
  expect(result).toMatch(/puste/)
})
test('silence returns no text', async()=>{
  expect((await record('silent',10000)).result).toBe('')
})

test.each(['blocked','disconnect'])('releases audio after %s', async mode => {
  const {result,release} = await record(mode,200)
  expect(result).toMatch(/mikrofon/)
  expect(release).toHaveBeenCalledOnce()
})
