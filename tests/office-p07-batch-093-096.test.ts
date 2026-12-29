import {it,expect,vi} from 'vitest';
import {identifierWarning,spokenField} from '../src/writer/formfields';
import {openSlideWizard} from '../src/slides/wizard';
it('P07-093: PESEL warning validates checksum and encoded calendar date, including combined field',()=>{
 // Published checksum example from gov.pl; invalid variants are not real IDs.
 expect(identifierWarning('PESEL','02070803628')).toBe('');
 expect(identifierWarning('PESEL','02070803629')).toContain('kontrolną');
 expect(identifierWarning('PESEL','00000000000')).toContain('datę');
 expect(identifierWarning('NIP lub PESEL','02070803629')).toContain('kontrolną');
 const dictated=spokenField('PESEL','PESEL dwa razy zero 123456789');
 expect(dictated).toBe('00123456789');
 expect(identifierWarning('PESEL',dictated)).not.toBe('');
 expect(spokenField('PESEL','numer PESEL 123')).toBe('numer PESEL 123');
 expect(spokenField('PESEL','trzy razy zero 123')).toBe('trzy razy zero 123');
});
it('P07-094: NIP warning detects invalid check digit and accepts formatted checksum-valid input',()=>{
 expect(identifierWarning('NIP','123-456-78-02')).toBe('');
 expect(identifierWarning('NIP','123-456-78-03')).toContain('kontrolną');
 expect(identifierWarning('NIP lub PESEL','1234567803')).toContain('kontrolną');
 expect(identifierWarning('NIP','0000000000')).toContain('kontrolną');
 const dictated=spokenField('NIP lub PESEL','numer NIP: 001-234-56-78');
 expect(dictated).toBe('0012345678');
 expect(identifierWarning('NIP lub PESEL',dictated)).toContain('kontrolną');
 expect(spokenField('NIP','PESEL 00123456789')).toBe('PESEL 00123456789');
 expect(spokenField('NIP','123-45')).toBe('123-45');
});
it('P07-095: Polish NRB/IBAN warning checks modulo 97 without converting whole account to a number',()=>{
 // Example published by the bank; a changed digit must fail.
 expect(identifierWarning('numer rachunku','PL67 1600 0003 0002 0001 1111 1001')).toBe('');
 expect(identifierWarning('numer konta','67 1600 0003 0002 0001 1111 1002')).toContain('kontrolną');
 expect(identifierWarning('numer konta','DE1234')).toBe('');
 const dictated=spokenField('numer konta','pe el dwa razy zero 1111 2222 3333 4444 5555 6666');
 expect(dictated).toBe('PL00111122223333444455556666');
 expect(identifierWarning('numer konta',dictated)).toContain('kontrolną');
 expect(spokenField('numer konta','PL 123')).toBe('PL 123');
});
it('P07-096: presentation wizard starts with keyboard focus and Escape cancels and restores focus',()=>{
 const root=document.createElement('div'),trigger=document.createElement('button'),apply=vi.fn();
 root.appendChild(trigger);document.body.appendChild(root);trigger.focus();
 try{
  openSlideWizard(root,[],apply);
  const input=root.querySelector<HTMLInputElement>('#p-topic')!;
  expect(document.activeElement).toBe(input);
  expect(root.querySelector('[role=dialog]')?.getAttribute('aria-modal')).toBe('true');
  input.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));
  expect(root.querySelector('.modal-bg')).toBeNull();
  expect(document.activeElement).toBe(trigger);expect(apply).not.toHaveBeenCalled();
 }finally{root.remove();}
});
