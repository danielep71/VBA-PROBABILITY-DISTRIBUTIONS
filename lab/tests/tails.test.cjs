'use strict';
const engine=require('../engine.js'),lab=require('../tails.js');
// Independent mpmath 1.3.0 at 90 decimal digits; log of direct positive integrals,
// beta/gamma tails, or exact closed forms (2026-12-09; binary64 input values).
const cases=[
  [
    "normal-standard",
    [],
    40,
    "upper",
    -804.6084420137538
  ],
  [
    "normal-standard",
    [],
    -100,
    "lower",
    -5005.524208694205
  ],
  [
    "normal",
    [
      100,
      15
    ],
    700,
    "upper",
    -804.6084420137538
  ],
  [
    "lognormal",
    [
      0,
      0.5
    ],
    10000000000,
    "upper",
    -1065.1287963223679
  ],
  [
    "exponential",
    [
      2
    ],
    500,
    "upper",
    -1000
  ],
  [
    "weibull",
    [
      2,
      1
    ],
    40,
    "upper",
    -1600
  ],
  [
    "geometric",
    [
      0.5
    ],
    2000,
    "upper",
    -1386.9875083004506
  ],
  [
    "uniform",
    [
      0,
      1
    ],
    0.999999999999,
    "upper",
    -27.63104323789336
  ],
  [
    "discrete-uniform",
    [
      -3,
      5
    ],
    4,
    "upper",
    -2.1972245773362196
  ],
  [
    "gamma",
    [
      3,
      2
    ],
    2000,
    "upper",
    -986.875636623927
  ],
  [
    "chi-square",
    [
      6
    ],
    2000,
    "upper",
    -986.875636623927
  ],
  [
    "gamma",
    [
      100,
      1
    ],
    0.001,
    "lower",
    -1054.515893552739
  ],
  [
    "beta",
    [
      100,
      2
    ],
    0.001,
    "lower",
    -686.1613979708542
  ],
  [
    "beta",
    [
      2,
      100
    ],
    0.999999,
    "upper",
    -1376.9359362668101
  ],
  [
    "student-t",
    [
      200
    ],
    100000,
    "upper",
    -1776.3227055406114
  ],
  [
    "f",
    [
      5,
      200
    ],
    1000000,
    "upper",
    -1006.0254711420545
  ],
  [
    "binomial",
    [
      2000,
      0.5
    ],
    1999,
    "upper",
    -1386.2943611198907
  ],
  [
    "poisson",
    [
      10
    ],
    500,
    "upper",
    -1473.9318123891906
  ],
  [
    "negative-binomial",
    [
      3,
      0.5
    ],
    2000,
    "upper",
    -1373.8616475460053
  ],
  [
    "hypergeometric",
    [
      1000,
      1000,
      2000
    ],
    999,
    "upper",
    -1382.2679935374802
  ]
];
function runTailTests(engine,lab,cases){
  let count=0,maxLogError=0;
  const assert=(ok,label)=>{if(!ok)throw Error(label);count++;};
  const rejects=(fn,label)=>{let ok=false;try{fn();}catch(e){if(e instanceof RangeError)ok=true;else throw e;}assert(ok,label);};
  for(const [id,a,x,side,expected] of cases){
    const r=lab.analyze(id,a,x,side),err=Math.abs(r.log-expected);
    assert(Number.isFinite(r.log)&&err<2e-8,id+" log reference "+r.log+" != "+expected);maxLogError=Math.max(maxLogError,err);
    if(expected< -746)assert(r.status==="underflow"&&r.direct===0&&r.naive===0,id+" underflow");
  }
  for(const d of engine.definitions){
    const v=lab.preset(d.id),a=v.params;
    const rows=lab.scan(d.id,a,"upper",v.start,v.end,v.count,v.spacing);
    assert(rows.length>=2&&rows.length<=81,d.id+" count");
    assert(rows[0].x===v.start&&rows.at(-1).x===v.end,d.id+" endpoints");
    assert(rows.every((r,i)=>i===0||r.x>rows[i-1].x),d.id+" ordered");
    assert(rows.every(r=>r.direct>=0&&r.direct<=1&&r.naive>=0&&r.naive<=1),d.id+" direct values");
    assert(rows.every(r=>r.log===null||r.log<=0),d.id+" log values");
    assert(rows.every((r,i)=>i===0||r.log===null||rows[i-1].log===null||r.log<=rows[i-1].log+1e-8),d.id+" upper monotonicity");
    assert(rows.every(r=>r.status!=="unexpected-zero"&&r.status!=="log-unavailable"),d.id+" unexpected log status");
    const lower=lab.scan(d.id,a,"lower",v.start,v.end,13,v.spacing);
    assert(lower.every((r,i)=>i===0||r.log===null||lower[i-1].log===null||r.log>=lower[i-1].log-1e-8),d.id+" lower monotonicity");
    const inv=lab.inverse(d.id,a,-3);
    assert(inv.direct!==null&&inv.naive!==null,d.id+" ordinary inverse");
    assert(Math.abs(inv.q-.001)<1e-18,d.id+" q");
    const deep=lab.inverse(d.id,a,-400);
    assert(deep.q===0&&deep.p===1&&deep.direct===null&&deep.naive===null,d.id+" unrepresentable probability");
  }
  assert(lab.analyze("normal-standard",[],9).status==="cancellation","Normal cancellation");
  assert(lab.analyze("normal-standard",[],38).status==="subnormal","Normal subnormal");
  assert(lab.analyze("normal-standard",[],40).status==="underflow","Normal underflow");
  assert(lab.analyze("uniform",[0,1],1).status==="exact-zero","support upper");
  assert(lab.analyze("binomial",[5,.5],-1,"lower").status==="exact-zero","support lower");
  assert(lab.analyze("normal-standard",[],8).relative>0.01,"visible precision loss");
  const tiny=lab.analyze("exponential",[.001],Number.MIN_VALUE,"lower");
  assert(tiny.status==="underflow"&&Number.isFinite(tiny.log),"underflowed hazard still has log");
  const sub=lab.analyze("exponential",[0.9],Number.MIN_VALUE,"lower");
  assert(sub.status==="subnormal","subnormal hazard classification");
  assert(Math.abs(sub.log-(Math.log(0.9)+Math.log(Number.MIN_VALUE)))<2e-12,"subnormal log hazard retains unrounded prefactor");
  assert(lab.inverse("geometric",[0.001],-1000).notes.some(n=>n.includes("preview evaluation limit")),"out-of-range attained threshold disclosed");
  for(const exponent of [-20,-300,-400,-1000]){
    const r=lab.inverse("normal-standard",[],exponent);
    assert(r.logQuantile>0&&Math.abs(r.logAttained.log10-exponent)<1e-9,"log inverse "+exponent);
    assert(r.naive===null,"rounded complement "+exponent);
  }
  const e=lab.inverse("exponential",[2],-1000);
  assert(Math.abs(e.logQuantile-500*Math.LN10)<1e-10,"exponential log inverse");
  const g=lab.inverse("geometric",[.5],-1000);
  assert(g.logQuantile>=0&&g.logAttained.log10<=-1000&&g.logAttained.log10> -1000+Math.log10(.5)-1e-10,"geometric log inverse bracket");
  assert(lab.inverse("gamma",[3,2],-400).logQuantile===null,"unsupported extended inverse");
  rejects(()=>lab.scan("normal-standard",[],"upper",1,0),"reversed bounds");
  rejects(()=>lab.scan("poisson",[10],"upper",.1,10),"fractional count");
  rejects(()=>lab.scan("normal-standard",[],"upper",0,10,20,"log"),"log zero");
  rejects(()=>lab.scan("normal-standard",[],"upper",0,10,82),"scan budget");
  rejects(()=>lab.inverse("normal-standard",[],-1001),"inverse bound");
  rejects(()=>lab.analyze("normal-standard",[],0,"invalid"),"invalid side");
  return {count,maxLogError};
}
const result=runTailTests(engine,lab,cases);
console.log('PASS: '+result.count+' extreme-tail checks; max absolute natural-log reference error '+result.maxLogError);
