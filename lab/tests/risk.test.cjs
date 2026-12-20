'use strict';
const engine=require('../engine.js'),discrete=require('../discrete.js'),lab=require('../risk.js');
function runRiskTests(engine,discrete,lab){
  "use strict";
  let count=0;const assert=(ok,label)=>{if(!ok)throw Error(label);count++;};
  const close=(a,b,tol,label)=>assert(Number.isFinite(a)&&Math.abs(a-b)<=tol*Math.max(Math.abs(b),1e-12),label+" "+a+" != "+b);
  const rejects=(fn,label)=>{let ok=false;try{fn();}catch(e){if(e instanceof RangeError)ok=true;else throw e;}assert(ok,label);};
  assert(lab.presets.length===4,"four risk cases");
  for(const s of lab.presets){const p=lab.preset(s.id);assert(p.params.length>=4&&p.note.length>0,"preset "+s.id);}
  // Independently calculated using local SciPy 1.17.0, stats.norm/t isf and pdf.
  const m=lab.market(0,100000,.99,5);
  close(m.normal.var,232634.78740408408,2e-12,"Normal VaR 99%");
  close(m.normal.es,266521.4220345808,2e-12,"Normal ES 99%");
  close(m.student.var,260646.35693842795,5e-11,"variance-matched Student t VaR");
  close(m.student.es,344883.67600480194,5e-11,"variance-matched Student t ES");
  for(const nu of [2.1,3,5,10,30,100])for(const p of [.9,.95,.99,.9999]){
    const r=lab.market(-100,1000,p,nu);
    assert(r.normal.es>=r.normal.var&&r.student.es>=r.student.var,"ES >= VaR "+nu+" "+p);
    close(r.student.scale*Math.sqrt(nu/(nu-2)),1000,1e-14,"variance match");
    close(engine.evaluate("student-t",[nu],r.t).survival,1-p,2e-9,"t quantile attainment");
    close(engine.evaluate("normal-standard",[],r.z).survival,1-p,2e-9,"normal quantile attainment");
    const shifted=lab.market(0,2000,p,nu);
    close(shifted.student.es,2*(r.student.es+100),1e-12,"location-scale equivariance");
  }
  const c=lab.credit(100,.02,100000,.45,.99);
  assert(c.k===6,"default count quantile");close(c.mean,90000,1e-14,"credit expected loss");
  close(c.stdDev,63000,1e-14,"credit loss std");close(c.var,270000,1e-14,"credit VaR");
  assert(c.es>c.var&&c.es<c.n*c.lossPerDefault,"credit ES bounds");
  for(const [n,pd] of [[1,.01],[1,.5],[5,.5],[100,.02],[2000,.001],[2000,.999]])for(const p of [.9,.99,.9999]){
    const r=lab.credit(n,pd,1000,.4,p);
    close(r.mean,n*pd*400,1e-13,"credit mean");
    assert(r.es+1e-8>=r.var&&r.var<=n*400&&r.es<=n*400+1e-8,"credit risk bounds");
    assert(r.atomFraction===null||r.atomFraction>=0&&r.atomFraction<=1,"atom fraction");
    close(r.supportProb,1,2e-10,"mass sum");
    const tail=r.rows.filter(x=>x.k>r.k).reduce((s,x)=>s+x.pmf,0);
    close(tail,r.computedTailMass,1e-11,"direct above mass");
    const weighted=r.rows.filter(x=>x.k>r.k).reduce((s,x)=>s+x.k*x.pmf,0);
    close(r.es,400*(weighted+r.k*((1-p)-tail))/(1-p),2e-8,"atom adjusted ES");
  }
  const bern=lab.credit(1,.01,1000,1,.95);
  assert(bern.k===0&&bern.var===0,"Bernoulli quantile zero");close(bern.es,200,2e-13,"Bernoulli ES includes atom");
  const zero=lab.credit(100,.02,1000,0,.99);assert(zero.mean===0&&zero.var===0&&zero.es===0&&zero.stdDev===0,"zero LGD degenerate loss");
  const o=lab.operational(2,2,25000,.995);
  close(o.mean,100000,1e-14,"compound mean");close(o.stdDev,25000*Math.sqrt(12),1e-14,"compound std");close(o.pZero,Math.exp(-2),1e-14,"compound zero atom");
  // Local SciPy 1.17.0: 79 Poisson-weighted Gamma terms, scipy.optimize.brentq.
  assert(o.var<=408347.03388877056+1e-6&&o.varHi>=408347.03388877056-1e-6,"reference VaR within truncation bounds");
  assert(o.es<=463785.4986371032+1e-6&&o.esHi>=463785.4986371032-1e-6,"reference ES within truncation bounds");
  for(const lambda of [.1,1,2,8])for(const a of [.25,1,2])for(const p of [.9,.99,.9999]){
    const r=lab.operational(lambda,a,100,p);
    assert(r.var>=0&&r.varHi>=r.var&&r.es>=r.var-1e-8&&r.esHi>=r.es,"compound bounds");
    assert(r.omitted<=(1-p)*1e-10&&r.omittedMean<=(1-p)*Math.max(1,r.mean)*1e-9,"truncation budget");
    assert(r.rows.length===61&&r.rows.every((x,i)=>i===0||x.survival<=r.rows[i-1].survival+1e-14),"compound survival monotone");
    close(r.mean,lambda*a*100,1e-14,"compound mean identity");
    close(r.stdDev,100*Math.sqrt(lambda*a*(a+1)),1e-14,"compound variance identity");
    assert(r.esBound<=Math.max(1,r.mean)*1.1e-9,"compound ES bound");
    if(Math.exp(-lambda)>=p){assert(r.var===0,"atom at zero VaR");close(r.es,r.mean/(1-p),2e-8,"atom ES identity");}
  }
  const scaled=lab.operational(2,2,100,.995),scaled2=lab.operational(2,2,200,.995);
  close(scaled2.var,2*scaled.var,1e-13,"compound VaR scale");close(scaled2.es,2*scaled.es,1e-13,"compound ES scale");
  const mr=lab.model(0,100000,5,.99);
  assert(mr.rows.length===7&&mr.rows.every((r,i)=>!i||r.p>mr.rows[i-1].p),"model risk grid");
  assert(mr.rows.at(-1).deltaEs>0&&mr.deltaEs>0,"heavy tail ES scenario");
  close(mr.deltaEs,mr.student.es-mr.normal.es,1e-14,"model risk delta");
  const custom=lab.model(0,100000,5,.987);assert(custom.rows.some(r=>r.p===.987)&&custom.rows.length===8,"custom confidence included");
  rejects(()=>lab.market(0,0,.99,5),"invalid volatility");rejects(()=>lab.market(0,1,.99,2),"undefined variance");
  rejects(()=>lab.credit(100,.02,1000,1.1,.99),"invalid LGD");rejects(()=>lab.credit(100.5,.02,1000,.4,.99),"noninteger obligors");
  rejects(()=>lab.operational(9,2,100,.99),"frequency cap");rejects(()=>lab.operational(2,2,100,1),"invalid confidence");
  rejects(()=>lab.preset("unknown"),"unknown application");
  return count;
}
console.log('PASS: '+runRiskTests(engine,discrete,lab)+' financial risk checks');
