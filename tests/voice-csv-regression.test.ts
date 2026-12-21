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
 vi.stubGlobal('MediaRecorder',class { onstop!: () => void; start() {} stop() { this.onstop() } })
 vi.spyOn(ai,'loadAiSettings').mockReturnValue({consent:true,key:'test',provider:'openai',baseUrl:'https://example.invalid'} as any)
 let done:any
 vi.stubGlobal('fetch',vi.fn(()=>new Promise(r=>done=r)))
 const result=listen()
 await vi.advanceTimersByTimeAsync(31000)
 expect(fetch).toHaveBeenCalledOnce()
 stopListening()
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
