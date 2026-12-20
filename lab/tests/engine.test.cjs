'use strict';
const engine = require('../engine.js');
function runTests(engine){
  let count=0;
  const equal=(actual,expected,name)=>{if(!Object.is(actual,expected)&&actual!==expected)throw Error(name+": "+actual+" != "+expected);count++;};
  const close=(actual,expected,tol,name)=>{if(!Number.isFinite(actual)||Math.abs(actual-expected)>tol*Math.abs(expected))throw Error(name+": "+actual+" != "+expected);count++;};
  const fail=(f,name)=>{let rejected=false;try{f();}catch(e){if(e instanceof RangeError)rejected=true;else throw e;}if(!rejected)throw Error(name+" accepted invalid input");count++;};
  const {evaluate:E,quantile:Q,formula:F,plotDomain:D}=engine;
  equal(E("normal-standard",[],0).cdf,0.5,"normal centre");
  close(E("normal-standard",[],1).cdf,0.8413447460685429,2e-14,"normal CDF z=1");
  for(const [z,s] of [[1,0.15865525393145707],[8,6.220960574271784e-16],[15,3.670966199312751e-51],[37,5.725571222524577e-300]]){
    close(E("normal-standard",[],z).survival,s,2e-12,"normal upper tail "+z);
    close(E("normal-standard",[],-z).cdf,s,2e-12,"normal lower tail "+z);
    close(Q("normal-standard",[],s,true),z,2e-13,"normal inverse tail "+z);
  }
  close(Q("normal-standard",[],0.95),1.6448536269514722,2e-13,"normal quantile");
  close(E("normal",[100,15],115).cdf,0.8413447460685429,2e-14,"normal location/scale");
  equal(E("lognormal",[0,0.5],1).cdf,0.5,"lognormal median");
  equal(E("lognormal",[0,1],0).cdf,0,"lognormal support");
  close(E("exponential",[2],3).survival,Math.exp(-6),1e-14,"exponential");
  close(E("weibull",[2,3],6).survival,Math.exp(-4),1e-14,"weibull");
  equal(E("weibull",[0.5,1],0).density,Infinity,"weibull singularity");
  equal(E("uniform",[2,6],3).cdf,0.25,"uniform");
  close(E("geometric",[0.2],4).survival,0.32768,1e-14,"geometric");
  close(E("geometric",[0.2],4).density,0.08192,1e-14,"geometric PMF");
  equal(E("discrete-uniform",[-3,5],2).cdf,6/9,"discrete uniform CDF");
  equal(E("discrete-uniform",[5,5],5).density,1,"degenerate discrete uniform");
  equal(Q("discrete-uniform",[-3,5],0.5),1,"discrete median");
  equal(Q("discrete-uniform",[5,5],0.999),5,"singleton inverse");
  equal(F("geometric",[0.2],4,0.95).density,"=K_STATS_Geometric_PMF(4,0.2)","API mapping");
  equal(F("geometric",[0.2],4,0.05,true).quantile,null,"unavailable API mapping");
  equal(F("normal-standard",[],1,1e-20,true).quantile,"=K_STATS_NormalStandard_InverseSurvival(1e-20)","direct inverse mapping");
  for(const d of engine.definitions){
    const a=d.params.map(p=>p.initial);
    const [lo,hi]=D(d.id,a);if(!Number.isFinite(lo)||!Number.isFinite(hi)||!(hi>lo))throw Error("plot domain "+d.id);count++;
    for(const p of [0.001,0.1,0.5,0.9,0.999]){
      const x=Q(d.id,a,p),v=E(d.id,a,x);
      close(v.cdf+v.survival,1,2e-14,"complement "+d.id);
      if(d.kind==="continuous")close(v.cdf,p,5e-11,"inverse "+d.id);
      else {if(!(v.cdf>=p-1e-14&&E(d.id,a,x-1).cdf<p+1e-14))throw Error("discrete inverse bracket "+d.id);count++;}
      const y=Q(d.id,a,p,true),w=E(d.id,a,y);
      if(d.kind==="continuous")close(w.survival,p,5e-11,"inverse tail "+d.id);
      else {if(!(w.survival<=p+1e-14&&E(d.id,a,y-1).survival>p-1e-14))throw Error("discrete tail bracket "+d.id);count++;}
    }
  }
  fail(()=>E("normal",[0,0],1),"zero standard deviation");
  fail(()=>E("uniform",[1,1],1),"zero width");
  fail(()=>E("geometric",[0.2],0.1),"fractional threshold");
  fail(()=>Q("normal-standard",[],0),"zero probability");
  fail(()=>Q("normal-standard",[],1),"unit probability");
  fail(()=>E("normal-standard",[],NaN),"NaN");
  return count;
}
console.log('PASS: '+runTests(engine)+' assertions');
