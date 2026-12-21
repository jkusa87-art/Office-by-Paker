import {test, expect, vi, afterEach} from 'vitest'
import {parseCsv,exportCsv,importCsv} from '../src/sheets/csv'
import {listen,stopListening,speak,stopSpeaking} from '../src/speech'
import * as ai from '../src/ai/core'
for(const [sep,label] of [[';','Poznań, Gdańsk, Kraków'],[';', 'A\tB'],[',','A;B']]){
 test('CSV '+JSON.stringify([sep,label]),()=>{
 const sh=importCsv('"'+label+'"\tKoszt\nTest\tPLN','A',true)
 const csv=exportCsv({sheets:[sh]} as any,0,sep)
 expect(parseCsv(csv)).toEqual([[label,'Koszt'],['Test','PLN']])
 })
}
test('cancel after upload',async()=>{
 vi.useFakeTimers()
 vi.stubGlobal('paker',{})
 vi.stubGlobal('navigator',{mediaDevices:{getUserMedia:async()=>({getTracks:()=>[]})}})
 vi.stubGlobal('AudioContext',class{createAnalyser(){return {getFloatTimeDomainData:(b:any)=>b.fill(0.25)}} createMediaStreamSource(){return {connect(){}}} close(){}})
 vi.stubGlobal('MediaRecorder',class { onstop!: () => void; start() {} ondataavailable!: (e:{data:Blob}) => void; stop() { this.ondataavailable({data:new Blob(["voice"])}); this.onstop() } })
 vi.spyOn(ai,'loadAiSettings').mockReturnValue({consent:true,key:'test',provider:'openai',baseUrl:'https://example.invalid'} as any)
 let done:any
 vi.stubGlobal('fetch',vi.fn(()=>new Promise(r=>done=r)))
 const result=listen()
 await vi.advanceTimersByTimeAsync(31000)
 expect(fetch).toHaveBeenCalledOnce()
 const signal = vi.mocked(fetch).mock.calls[0][1]?.signal
 stopListening()
 expect(signal?.aborted).toBe(true)
 done({ok:true,json:async()=>({text:'stary wynik'})})
 expect(await result).toBe('')
})

afterEach(() => {
  stopListening()
  vi.useRealTimers()
  vi.restoreAllMocks()
  vi.unstubAllGlobals()
})

test('cancel native input even when abort does not fire end', async () => {
  vi.stubGlobal('SpeechRecognition', class { start() {} abort() {} })
  const pending = listen()
  stopListening()
  expect(await pending).toBe('')
})

test('ignore late permission rejection after cancellation', async () => {
  vi.stubGlobal('paker', {})
  vi.stubGlobal('MediaRecorder', class {})
  vi.stubGlobal('navigator', { mediaDevices: { getUserMedia: async () => { throw Error('denied') } } })
  const pending = listen()
  stopListening()
  expect(await pending).toBe('')
})


function synthesis() {
  vi.useFakeTimers()
  const engine = { cancel: vi.fn(), speak: vi.fn(), getVoices: () => [{lang:'pl-PL'}, {lang:'en-US'}, {lang:'en_GB'}] }
  vi.stubGlobal('speechSynthesis', engine)
  vi.stubGlobal('SpeechSynthesisUtterance', class {})
  return engine
}

test('speech chooses requested locale', async () => {
  const engine = synthesis()
  const pending = speak('Hello', 'en-GB')
  const utterance = engine.speak.mock.calls[0][0]
  expect(utterance.voice.lang).toBe('en_GB')
  utterance.onend()
  await pending
})

test('stop resolves a silent synthesizer immediately', async () => {
  synthesis()
  const pending = speak('Pytanie')
  stopSpeaking()
  await pending
  expect(vi.getTimerCount()).toBe(0)
})

test('timeout stops playback before recording starts', async () => {
  const engine = synthesis()
  const pending = speak('Pytanie')
  engine.cancel.mockClear()
  await vi.advanceTimersByTimeAsync(2500)
  await pending
  expect(engine.cancel).toHaveBeenCalledOnce()
})

test('unavailable synthesis does not interrupt wizard', async () => {
  synthesis().speak.mockImplementation(() => { throw Error('unavailable') })
  await expect(speak('Pytanie')).resolves.toBeUndefined()
  expect(vi.getTimerCount()).toBe(0)
})
test('native error without end releases the wizard', async () => {
  vi.stubGlobal('SpeechRecognition', class {
    onerror!: (e: object) => void
    start() { this.onerror({error:'not-allowed'}) }
    abort() {}
  })
  await expect(Promise.race([listen(),new Promise(r=>setTimeout(r,20))])).rejects.toThrow('mikrofon')
})

test('cancel while permission prompt is still open', async () => {
  vi.stubGlobal('paker', {})
  vi.stubGlobal('MediaRecorder', class {})
  vi.stubGlobal('navigator', { mediaDevices: { getUserMedia: () => new Promise(()=>{}) } })
  const pending = listen()
  stopListening()
  expect(await Promise.race([pending,new Promise(r=>setTimeout(()=>r('waiting'),20))])).toBe('')
})

async function capture(provider: string) {
  vi.useFakeTimers()
  vi.stubGlobal('paker',{})
  vi.stubGlobal('navigator',{mediaDevices:{getUserMedia:async()=>({getTracks:()=>[]})}})
  const close = vi.fn()
  vi.stubGlobal('AudioContext',class {
    createAnalyser(){return {getFloatTimeDomainData:(b:Float32Array)=>b.fill(0.25)}}
    createMediaStreamSource(){return {connect(){}}}
    close = close
    decodeAudioData(){throw Error('decode')}
  })
  vi.stubGlobal('MediaRecorder',class {
    mimeType='audio/mp4;codecs=mp4a.40.2'
    onstop!: () => void
    start() {}
    ondataavailable!: (e:{data:Blob}) => void; stop() { this.ondataavailable({data:new Blob(["voice"])}); this.onstop() }
  })
  vi.spyOn(ai,'loadAiSettings').mockReturnValue({consent:true,key:'test',provider,baseUrl:'https://example.invalid'} as any)
  const send = vi.fn().mockResolvedValue({ok:true,json:async()=>({text:'tekst'})})
  vi.stubGlobal('fetch',send)
  const pending = listen().catch(()=> 'failed')
  await vi.advanceTimersByTimeAsync(31000)
  return {pending,send,close}
}

test('Safari mp4 recording uses a matching file extension', async () => {
  const {pending,send} = await capture('openai')
  expect(await pending).toBe('tekst')
  expect(send.mock.calls[0][1].body.get('file').name).toBe('mowa.mp4')
})

test('cancel during Gemini encoding prevents a later upload', async () => {
  let finish!: () => void
  vi.stubGlobal('FileReader',class {
    result='data:audio/mp4;base64,AAAA'
    onload!: () => void
    readAsDataURL(){finish=()=>this.onload()}
  })
  const {pending,send} = await capture('gemini')
  stopListening()
  finish()
  expect(await pending).toBe('')
  expect(send).not.toHaveBeenCalled()
})

test('failed local decoding closes both audio contexts', async () => {
  const {pending,close} = await capture('local')
  expect(await pending).toBe('failed')
  expect(close).toHaveBeenCalledTimes(2)
})

test('failed Gemini encoding falls back instead of leaving the wizard waiting', async () => {
  vi.stubGlobal('FileReader',class {
    onerror?: () => void
    readAsDataURL(){this.onerror?.()}
  })
  const {pending,send,close} = await capture('gemini')
  expect(await Promise.race([pending,Promise.resolve('waiting')])).toBe('failed')
  expect(send).not.toHaveBeenCalled()
  expect(close).toHaveBeenCalledTimes(2)
})

test('cancel after native network error does not reopen the microphone', async () => {
  const request = vi.fn()
  vi.stubGlobal('navigator',{mediaDevices:{getUserMedia:request}})
  vi.stubGlobal('MediaRecorder',class {})
  vi.stubGlobal('SpeechRecognition', class {
    onerror!: (e: object) => void
    onend!: () => void
    start() { this.onerror({error:'network'}); this.onend() }
    abort() {}
  })
  const pending = listen()
  stopListening()
  expect(await pending).toBe('')
  expect(request).not.toHaveBeenCalled()
})
