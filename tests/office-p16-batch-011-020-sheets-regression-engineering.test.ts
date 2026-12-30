import { expect, it } from 'vitest';
import { Evaluator, normalizeFormula } from '../src/sheets/formula';
import { newWorkbook, setCell } from '../src/sheets/model';

const matrix=(f:string,h=1,w=1)=>{
  const wb=newWorkbook();setCell(wb.sheets[0],0,5,{f});
  const ev=new Evaluator(wb);
  return Array.from({length:h},(_,r)=>Array.from({length:w},(_,c)=>ev.value(0,r,c+5)));
};
const calc=(f:string)=>matrix(f)[0][0];
const close=(actual:unknown,expected:number,relative=1e-10)=>{
  expect(typeof actual).toBe('number');
  expect(Math.abs((actual as number)-expected)<=Math.max(Math.abs(expected)*relative,1e-300)).toBe(true);
};
const predictorRows='{1,2;3,1;2,4;4,2;5,4}';
const predictorCols='{1,3,2,4,5;2,1,4,2,4}';
it('P16-011 LINEST spills reverse-order multiple regression coefficients and five-row diagnostics',()=>{
  const results=matrix('LINEST({5;12;8;15;12},'+predictorRows+',TRUE,TRUE)',5,3);
  const reference=[
    [-1.088235294117647,2.317647058823529,6.276470588235294],
    [0.8156132131683557,0.6920707606280321,2.763472816388903],
    [0.8521722414455979,2.1268590484008825],
    [5.764629388816644,2],
    [52.15294117647059,9.047058823529413]
  ];
  reference.forEach((row,r)=>row.forEach((v,c)=>close(results[r][c],v)));
  expect(String(results[2][2])).toBe('#N/D!');
  expect(String(results[3][2])).toBe('#N/D!');
  const defaultX=matrix('REGLINP({3;5;7},,TRUE)',1,2)[0];
  close(defaultX[0],2);close(defaultX[1],1);
  const noIntercept=matrix('LINEST({2;4;6},{1;2;3},FALSE,TRUE)',5,2);
  close(noIntercept[0][0],2);expect(noIntercept[0][1]).toBe(0);
  expect(String(noIntercept[1][1])).toBe('#N/D!');
  const collinear=matrix('LINEST({2;4;6;8},{1,2;2,4;3,6;4,8},FALSE)',1,3)[0];
  expect(collinear[0]).toBe(0);close(collinear[1],2);
  expect(String(calc('LINEST({1;2;3},{1;2})'))).toBe('#N/D!');
});
it('P16-012 LOGEST fits exponential coefficients and respects the no-intercept option',()=>{
  const row=matrix('REGEXPP({1.5,12,0.75,12,6},'+predictorCols+')',1,3)[0];
  close(row[0],0.5);close(row[1],2);close(row[2],3);
  const fixed=matrix('LOGEST({2;4;8},{1;2;3},FALSE)',1,2)[0];
  close(fixed[0],2);expect(fixed[1]).toBe(1);
  expect(String(calc('LOGEST({1;0;2})'))).toBe('#LICZBA!');
});
it('P16-013 TREND predicts multiple explanatory variables with correct orientation',()=>{
  const rows=matrix('TREND({6;14;5;15;14},'+predictorRows+',{6,2;7,5})',2,1);
  close(rows[0][0],21);close(rows[1][0],18);
  const columns=matrix('REGLINW({6,14,5,15,14},'+predictorCols+',{6,7;2,5})',1,2)[0];
  close(columns[0],21);close(columns[1],18);
  expect(String(calc('TREND({6;14;5;15;14},'+predictorRows+',{1,2,3})'))).toBe('#N/D!');
  const ordinary=matrix('TREND({5;7;9},{1;2;3},{4,5})',1,2)[0];
  close(ordinary[0],11);close(ordinary[1],13);
});
it('P16-014 GROWTH predicts multivariate exponential fits while preserving formula errors',()=>{
  const rows=matrix('GROWTH({1.5;12;0.75;12;6},'+predictorRows+',{6,2;7,5})',2,1);
  close(rows[0][0],48);close(rows[1][0],12);
  const cols=matrix('REGEXPW({1.5,12,0.75,12,6},'+predictorCols+',{6,7;2,5})',1,2)[0];
  close(cols[0],48);close(cols[1],12);
  expect(String(calc('GROWTH({1;-2;3},{1,1;2,2;3,5},{1,2})'))).toBe('#LICZBA!');
  expect(String(calc('GROWTH({2;4;8},{1;2;3},{#N/A})'))).toBe('#N/D!');
});
it('P16-015 BESSELJ handles integer order, argument signs and high-order oscillation',()=>{
  close(calc('BESSEL.J(1.9,2.8)'),0.32992572769238715);
  close(calc('BESSELJ(-3,1)'),-0.33905895852593626);
  close(calc('BESSELJ(70,100)'),6.198245214164037e-10,1e-8);
  close(calc('BESSELJ(1000,1000)'),0.044730672947964054,1e-8);
  expect(calc('BESSELJ(0,0)')).toBe(1);expect(calc('BESSELJ(0,5)')).toBe(0);
  expect(String(calc('BESSELJ(1,-0.1)'))).toBe('#LICZBA!');
  expect(String(calc('BESSELJ(10001,0)'))).toBe('#LICZBA!');
});
it('P16-016 BESSELI uses a scaled positive series without intermediate overflow',()=>{
  close(calc('BESSEL.I(1.5,1)'),0.9816664285779078);
  close(calc('BESSELI(100,10)'),6.498975524720151e41);
  close(calc('BESSELI(700,500)'),2.953325585869591e227);
  close(calc('BESSELI(-0.1,3)'),-2.0846357422327158e-5);
  expect(String(calc('BESSELI(10000,0)'))).toBe('#LICZBA!');
  expect(String(calc('BESSELI(1,2,3)'))).toBe('#ARG!');
});
it('P16-017 BESSELK computes scaled positive-domain integrals over wide magnitudes',()=>{
  close(calc('BESSEL.K(1.5,1)'),0.2773878004568438);
  close(calc('BESSELK(1e-300,0)'),690.8914594138721);
  close(calc('BESSELK(10,100)'),4.5966740842695555e85);
  close(calc('BESSELK(500,1)'),3.996311938546004e-219);
  expect(String(calc('BESSELK(0,0)'))).toBe('#LICZBA!');
  expect(String(calc('BESSELK(1e-300,100)'))).toBe('#LICZBA!');
});
it('P16-018 BESSELY handles endpoint layers and invalid domains',()=>{
  close(calc('BESSEL.Y(2.5,1)'),0.1459181379667858);
  close(calc('BESSELY(10000,0)'),0.003647805558986606,1e-8);
  close(calc('BESSELY(2000,2000)'),-0.061492694696871186,1e-8);
  close(calc('BESSELY(0.1,20)'),-4.0607084201263715e42);
  expect(String(calc('BESSELY(-1,1)'))).toBe('#LICZBA!');
  expect(String(calc('BESSELY("nie",2)'))).toBe('#ARG!');
});
it('P16-019 CONVERT uses compatible dimensions, SI/binary prefixes and affine temperature units',()=>{
  close(calc('KONWERTUJ(1,"lbm","kg")'),0.45359237);
  expect(calc('CONVERT(32,"F","C")')).toBe(0);
  close(calc('CONVERT(273150,"mK","F")'),32);
  close(calc('CONVERT(1,"km^2","m2")'),1e6);
  close(calc('CONVERT(1,"cm3","ml")'),1);
  close(calc('CONVERT(1,"Mibyte","bit")'),8388608);
  close(calc('CONVERT(1,"kbyte","byte")'),1000);
  close(calc('CONVERT(1,"atm","kPa")'),101.325);
  close(calc('CONVERT(1,"uk_gal","l")'),4.54609);
  expect(String(calc('CONVERT(2,"ft","sec")'))).toBe('#N/D!');
  expect(String(calc('CONVERT(1,"KiW","W")'))).toBe('#N/D!');
  expect(String(calc('CONVERT(1,"KM","m")'))).toBe('#N/D!');
});
it('P16-020 EUROCONVERT applies irrevocable legacy rates and explicit triangulation rounding',()=>{
  close(calc('EUROCONVERT(1.2,"DEM","EUR")'),0.61);
  close(calc('EUROCONVERT(1,"FRF","EUR",TRUE,3)'),0.152);
  close(calc('EUROCONVERT(1,"FRF","DEM",TRUE,3)'),0.29728616);
  close(calc('EUROCONVERT(1,"FRF","EUR",,3)'),0.15);
  expect(calc('EUROCONVERT(1.2345,"ITL","ITL")')).toBe(1.2345);
  expect(calc('EUROCONVERT(1,"EUR","PTE")')).toBe(200);
  expect(String(calc('EUROCONVERT(1,"PLN","EUR")'))).toBe('#ARG!');
  expect(String(calc('EUROCONVERT(1,"DEM","EUR",FALSE,2)'))).toBe('#ARG!');
  expect(normalizeFormula('=KONWERTUJ(1;"km";"m")')).toBe('=CONVERT(1,"km","m")');
});
