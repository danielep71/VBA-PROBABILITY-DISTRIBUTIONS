'use strict';
const engine=require('../engine.js'),lab=require('../parameters.js');
function runParameterTests(e,lab){
  let count=0;
  const assert=(ok,label)=>{if(!ok)throw Error(label);count++;};
  const close=(a,b,tol,label)=>assert(Number.isFinite(a)&&Math.abs(a-b)<=tol*Math.max(Math.abs(b),1e-300),label+" "+a+" != "+b);
  const rejects=(fn,label)=>{let ok=false;try{fn();}catch(e){if(e instanceof RangeError)ok=true;else throw e;}assert(ok,label);};
  assert(lab.selectable.length===16,"16 parameterized distributions");
  rejects(()=>lab.preset("normal-standard"),"fixed Standard Normal");
  for(const d of lab.selectable){
    const v=lab.preset(d.id);
    assert(v.scenarios.length===3&&v.scenarios.every(a=>a.length===d.params.length),"preset shape "+d.id);
    assert(v.scenarios[0].filter((x,i)=>x!==v.scenarios[1][i]).length===1&&v.scenarios[0].filter((x,i)=>x!==v.scenarios[2][i]).length===1,"one-factor preset "+d.id);
    for(const upper of [false,true]){
      const p=upper?0.01:v.p,rows=lab.compare(d.id,v.scenarios,v.x,p,upper);
      assert(rows.length===3&&rows[0].deltaSurvival===0&&rows[0].deltaQuantile===0,"baseline deltas "+d.id);
      for(let i=0;i<3;i++){
        const a=v.scenarios[i],r=rows[i],expected=e.evaluate(d.id,a,v.x);
        assert(r.density===expected.density&&r.cdf===expected.cdf&&r.survival===expected.survival,"threshold values "+d.id);
        assert(r.quantile===e.quantile(d.id,a,p,upper),"quantile "+d.id);
        assert(Math.abs(r.cdf+r.survival-1)<=1e-10,"complement "+d.id);
        assert(r.deltaSurvival===r.survival-rows[0].survival,"survival delta "+d.id);
      }
    }
    for(const operation of ["density","cdf","survival"]){
      const q=lab.profile(d.id,v.scenarios,v.x,operation);
      assert(q.lo<q.hi&&q.pointCount>1&&q.pointCount<=600,"common grid limits "+d.id);
      assert(q.series.length===3&&q.series.every(s=>s.points.length===q.pointCount),"series dimensions "+d.id);
      assert(q.series.every(s=>s.points.every((p,i)=>p.x===q.series[0].points[i].x)),"shared abscissae "+d.id);
      assert(q.series.every(s=>s.points.every(p=>Number.isFinite(p.x)&&!Number.isNaN(p.y)&&p.y>=0)),"valid points "+d.id);
      assert(!q.discrete||q.series.every(s=>s.points.every(p=>Number.isInteger(p.x))),"integer plot support "+d.id);
      const ix=Math.floor(q.pointCount/2);
      assert(q.series.every((s,i)=>s.points[ix].y===e.evaluate(d.id,v.scenarios[i],s.points[ix].x)[operation]),"point fidelity "+d.id);
    }
    const i=v.scenarios[0].findIndex((a,i)=>a!==v.scenarios[2][i]);
    const lo=Math.min(...v.scenarios.map(a=>a[i])),hi=Math.max(...v.scenarios.map(a=>a[i]));
    const sweep=lab.sweep(d.id,v.scenarios[0],i,lo,hi,v.x,v.p);
    assert(sweep.length>=2&&sweep.length<=11&&sweep.every(r=>!r.error),"sweep "+d.id);
    assert(sweep[0].value===lo&&sweep.at(-1).value===hi,"sweep endpoints "+d.id);
    assert(sweep.every(r=>r.params.every((x,j)=>j===i?x===r.value:x===v.scenarios[0][j])),"one-factor isolation "+d.id);
  }
  const n=lab.compare("normal",[[0,1],[0,2],[1,1]],2,.99);
  close(n[0].survival,0.02275013194817921,2e-13,"normal baseline tail");
  close(n[1].survival,0.15865525393145707,2e-13,"normal volatility effect");
  close(n[1].quantile,4.652695748081681,2e-13,"normal quantile volatility effect");
  close(n[2].deltaQuantile,1,2e-13,"normal location shift");
  close(n[1].survivalMultiple,0.15865525393145707/0.02275013194817921,2e-13,"tail multiple");
  const ex=lab.compare("exponential",[[1],[2],[4]],3,.05,true);
  close(ex[1].survival,Math.exp(-6),2e-14,"exponential alternative");
  close(ex[2].quantile,-Math.log(.05)/4,2e-14,"exponential ISF");
  const u=lab.compare("uniform",[[0,1],[0,2],[0,3]],4,.95);
  assert(u.every(r=>r.survivalMultiple===null),"undefined zero-tail ratio");
  const b=lab.compare("beta",[[100,.25],[2,5],[2,2]],.9,1e-12,true);
  assert(!b[0].quantileResolved&&b[0].deltaQuantile===null&&b[1].deltaQuantile===null,"unresolved baseline suppresses deltas");
  const g=lab.profile("normal",[[0,.01],[0,100],[500,1]],0,"density");
  assert(g.series[0].points.some(p=>Math.abs(p.x)<0.001&&p.y>39),"narrow scenario retained");
  const m=lab.profile("normal",[[0,1],[0,2],[0,3]],5,"cdf",[-2,2]);
  assert(m.lo===-2&&m.hi===2&&!m.thresholdVisible,"manual range and threshold visibility");
  const k=lab.profile("discrete-uniform",[[0,1000],[0,2000],[0,3000]],1,"density");
  assert(k.sampled&&k.pointCount<600&&k.series[0].points.every(p=>Number.isInteger(p.x)),"sparse discrete plotting");
  const s=lab.sweep("discrete-uniform",[0,3],1,2,4,1,.95);
  assert(s.length===3&&s.every((r,i)=>r.value===i+2),"deduplicated integer sweep");
  const invalid=lab.sweep("uniform",[0,1],0,-1,2,.5,.95);
  assert(invalid.some(r=>r.error)&&invalid.some(r=>!r.error),"relational constraint errors in sweep");
  rejects(()=>lab.compare("normal",[[0,1],[0,0],[0,2]],1,.95),"invalid scenario rejected");
  rejects(()=>lab.compare("normal",[[0,1]],1,.95),"wrong scenario count");
  rejects(()=>lab.compare("normal",[[0,1],[0,1],[0,1]],1,1),"invalid probability");
  rejects(()=>lab.profile("normal",[[0,1],[0,1],[0,1]],1,"foo"),"invalid operation");
  rejects(()=>lab.profile("normal",[[0,1],[0,1],[0,1]],1,"cdf",[2,1]),"inverted plot range");
  rejects(()=>lab.profile("poisson",[[1],[2],[3]],1,"cdf",[0.1,10]),"fractional discrete plot range");
  rejects(()=>lab.sweep("normal",[0,1],2,0,1,0,.95),"unknown sweep parameter");
  rejects(()=>lab.sweep("normal",[0,1],1,0,1,0,.95),"invalid sweep bound");
  const mut=lab.preset("normal");mut.scenarios[0][0]=42;assert(lab.preset("normal").scenarios[0][0]===0,"preset defensive copy");
  return count;
}
console.log('PASS: '+runParameterTests(engine,lab)+' parameter-effect checks');
