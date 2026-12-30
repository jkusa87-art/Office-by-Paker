// Canonical spreadsheet unit symbols. Each group uses a common base unit;
// prefixes are recognized only for units that permit them. Temperature
// offsets are represented separately so affine units cannot be multiplied.
type Unit={group:string;factor:number;prefix?:number;offset?:number};
const units=new Map<string,Unit>();
function unit(group:string,names:string,factor:number,prefix?:number,offset?:number){
  for(const name of names.split(' '))units.set(name,{group,factor,prefix,offset});
}
const g= (names:string,f:number,p?:number)=>unit('mass',names,f,p);
g('g',1,1);g('sg',14593.90293720636);g('lbm',453.59237);g('u',1.6605390666e-24,1);
g('ozm',28.349523125);g('grain',0.06479891);g('cwt shweight',45359.237);
g('uk_cwt lcwt hweight',50802.34544);g('stone',6350.29318);g('ton',907184.74);g('uk_ton LTON brton',1016046.9088);
const distances:[string,number,number?][]=[
  ['m',1,1],['mi',1609.344],['Nmi',1852],['in',0.0254],['ft',0.3048],['yd',0.9144],
  ['ang',1e-10,1],['ell',1.143],['ly',9460730472580800],['parsec pc',3.0856775814913673e16,1],
  ['Picapt Pica',0.0254/72],['pica',0.0254/6],['survey_mi',5280*1200/3937]
];
for(const [symbols,factor,prefix] of distances){
  unit('length',symbols,factor,prefix);
  if(['m','mi','Nmi','in','ft','yd','ang','ly','Picapt Pica'].includes(symbols)){
    for(const symbol of symbols.split(' ')){
      unit('area',symbol+'2 '+symbol+'^2',factor**2,prefix?2:undefined);
      unit('volume',symbol+'3 '+symbol+'^3',factor**3,prefix?3:undefined);
    }
  }
}
unit('time','yr',31557600);unit('time','day d',86400);unit('time','hr',3600);
unit('time','mn min',60);unit('time','sec s',1,1);
unit('pressure','Pa p',1,1);unit('pressure','atm at',101325,1);
unit('pressure','mmHg',133.322387415,1);unit('pressure','Torr',101325/760);unit('pressure','psi',6894.757293168361);
unit('force','N',1,1);unit('force','dyn dy',1e-5,1);unit('force','lbf',4.4482216152605);
unit('energy','J',1,1);unit('energy','e',1e-7,1);unit('energy','c',4.184,1);
unit('energy','cal',4.1868,1);unit('energy','eV ev',1.602176634e-19,1);
unit('energy','HPh hh',745.6998715822702*3600);unit('energy','Wh wh',3600,1);
unit('energy','flb',1.3558179483314004);unit('energy','BTU btu',1055.05585262);
unit('power','HP h',745.6998715822702);unit('power','PS',735.49875);unit('power','W w',1,1);
unit('magnet','T',1,1);unit('magnet','ga',1e-4,1);
unit('temperature','C cel',1,undefined,0);
unit('temperature','F fah',5/9,undefined,32);
unit('temperature','K kel',1,1,273.15);unit('temperature','Rank',5/9,undefined,491.67);
unit('temperature','Reau',1.25,undefined,0);
const gallon=0.003785411784;
unit('volume','tsp',gallon/768);unit('volume','tspm',5e-6);
unit('volume','tbs',gallon/256);unit('volume','oz',gallon/128);unit('volume','cup',gallon/16);
unit('volume','pt us_pt',gallon/8);unit('volume','uk_pt',0.00454609/8);
unit('volume','qt',gallon/4);unit('volume','uk_qt',0.00454609/4);
unit('volume','gal',gallon);unit('volume','uk_gal',0.00454609);
unit('volume','l L lt',0.001,1);unit('volume','barrel',42*gallon);
unit('volume','bushel',2150.42*0.0254**3);unit('volume','GRT regton',100*0.3048**3);
unit('volume','MTON',40*0.3048**3);
unit('area','uk_acre',4046.8564224);unit('area','us_acre',43560*(1200/3937)**2);
unit('area','ar',100,1);unit('area','ha',10000);unit('area','Morgen',2500);
unit('information','bit',1,1);unit('information','byte',8,1);
unit('speed','admkn',1853.184/3600);unit('speed','kn',1852/3600);
unit('speed','m/h m/hr',1/3600,1);unit('speed','m/s m/sec',1,1);unit('speed','mph',1609.344/3600);
const prefixes:[string,number][]=[
  ['da',1],['Y',24],['Z',21],['E',18],['P',15],['T',12],['G',9],['M',6],['k',3],
  ['h',2],['e',1],['d',-1],['c',-2],['m',-3],['u',-6],['n',-9],['p',-12],
  ['f',-15],['a',-18],['z',-21],['y',-24]
];
const binaryPrefixes:[string,number][]=[
  ['Yi',80],['Zi',70],['Ei',60],['Pi',50],['Ti',40],['Gi',30],['Mi',20],['ki',10]
];
function parse(name:string):Unit|undefined {
  const direct=units.get(name);if(direct)return direct;
  for(const [prefix,power]of binaryPrefixes){
    if(name.startsWith(prefix)){
      const base=units.get(name.slice(prefix.length));
      if(base?.group==='information')return {...base,factor:base.factor*2**power};
    }
  }
  for(const [prefix,power]of prefixes){
    if(!name.startsWith(prefix))continue;
    const base=units.get(name.slice(prefix.length));
    if(base?.prefix){
      const multiplier=10**(power*base.prefix);
      return {...base,factor:base.factor*multiplier,offset:base.offset===undefined?undefined:base.offset/multiplier};
    }
  }
}
export function convertUnit(value:number,from:string,to:string):number|undefined {
  const a=parse(from),b=parse(to);
  if(!a||!b||a.group!==b.group)return;
  if(from===to||a.factor===b.factor&&a.offset===b.offset)return value;
  if(a.group==='temperature'){
    // Use the difference first, avoiding cancellation when converting
    // between affine temperatures or overflow for huge finite inputs.
    return (value-(a.offset??0))*(a.factor/b.factor)+(b.offset??0);
  }
  const ratio=a.factor/b.factor;
  const direct=value*ratio;
  if(Number.isFinite(direct)&&direct!==0||value===0)return direct;
  // Factors span several dozen magnitudes; fallback division order when a
  // direct intermediate overflows or underflows.
  return Math.exp(Math.log(Math.abs(value))+Math.log(a.factor)-Math.log(b.factor))*Math.sign(value);
}

// Irrevocable legacy rates for the codes supported by the historical
// EUROCONVERT function, expressed as national currency units per euro.
const rates=new Map<string,[number,number]>([
  ['EUR',[1,2]],['BEF',[40.3399,0]],['LUF',[40.3399,0]],
  ['DEM',[1.95583,2]],['ESP',[166.386,0]],['FRF',[6.55957,2]],
  ['IEP',[0.787564,2]],['ITL',[1936.27,0]],['NLG',[2.20371,2]],
  ['ATS',[13.7603,2]],['PTE',[200.482,0]],['FIM',[5.94573,2]],
  ['GRD',[340.75,0]],['SIT',[239.64,2]]
]);
export function euroRate(code:string):[number,number]|undefined {
  return rates.get(code.toUpperCase());
}
