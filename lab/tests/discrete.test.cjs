'use strict';
const engine=require('../engine.js'),lab=require('../discrete.js');
function runDiscreteTests(engine,lab){
  "use strict";
  let count=0,maxLogDifference=0;
  const assert=(ok,label)=>{if(!ok)throw Error(label);count++;};
  const close=(a,b,tol,label)=>assert(Number.isFinite(a)&&Math.abs(a-b)<=tol*Math.max(Math.abs(b),1e-300),label+" "+a+" != "+b);
  const rejects=(fn,label)=>{let ok=false;try{fn();}catch(e){if(e instanceof RangeError)ok=true;else throw e;}assert(ok,label);};
  assert(lab.families.length===6,"six discrete families");
  for(const d of lab.families){
    const v=lab.preset(d.id),a=v.params,s=lab.support(d.id,a),m=lab.moments(d.id,a);
    assert(Number.isFinite(m.mean)&&m.variance>=0&&m.stdDev===Math.sqrt(m.variance),"moments "+d.id);
    for(const x of [Math.floor(v.x),Math.floor(v.x)+.25,Math.floor(v.x)-.25,s[0]-1,s[0]]){
      const e=lab.events(d.id,a,x),r=e.rows.map(r=>r.value);
      assert(r.length===5&&r.every(z=>z>=0&&z<=1),"events "+d.id);
      close(r[1]+r[3],1,2e-13,"le and gt "+d.id);
      close(r[2]+r[4],1,2e-13,"lt and ge "+d.id);
      assert(Math.abs((r[1]-r[2])-r[0])<2e-12,"jump mass "+d.id);
      if(!Number.isInteger(x))assert(r[0]===0&&e.logMass===-Infinity&&!e.rows[0].formula,"noninteger exact mass "+d.id);
      if(r[0]>1e-290){const delta=Math.abs(e.logMass-Math.log(r[0]));maxLogDifference=Math.max(maxLogDifference,delta);assert(delta<2e-10,"independent log mass "+d.id);}
    }
    for(const upper of [false,true])for(const p of [.001,.05,.5,.95,.999]){
      const q=lab.quantile(d.id,a,p,upper);
      assert(Number.isInteger(q.k)&&q.state!=="Unresolved numerical bracket","inverse bracket "+d.id);
      assert(q.k===engine.quantile(d.id,a,p,upper),"inverse reuse "+d.id);
      assert(upper?q.formula===null:q.formula.startsWith("=K_STATS_"+d.api+"_InverseCumulative("),"inverse mapping "+d.id);
      const chart=lab.profile(d.id,a,v.x,q);
      assert(chart.rows.length<=121&&chart.rows.length>=1&&chart.quantileVisible,"automatic plot "+d.id);
      assert(chart.rows.every((r,i)=>i===0||r.k===chart.rows[i-1].k+1),"consecutive support "+d.id);
      assert(chart.rows.every(r=>r.pmf>=0&&Math.abs(r.cdf+r.survival-1)<2e-13),"plot values "+d.id);
    }
    const interval=lab.interval(d.id,a,...v.interval);
    const brute=Array.from({length:interval.count},(_,i)=>engine.evaluate(d.id,a,interval.first+i).density).reduce((x,y)=>x+y,0);
    close(interval.value,brute,2e-11,"interval direct "+d.id);
    assert(Math.abs(interval.cdfDifference-interval.value)<2e-11&&Math.abs(interval.survivalDifference-interval.value)<2e-11,"interval identities "+d.id);
    const f=lab.formulas(d.id,a,v.p);assert(Object.values(f).every(s=>s.startsWith("=K_STATS_"+d.api+"_")),"moment formula mapping "+d.id);
  }
  // Independent closed-form and exact finite combinatorial fixtures.
  const b=lab.events("binomial",[4,.5],2);
  close(b.rows[0].value,6/16,2e-14,"fair binomial mass");
  close(b.rows[1].value,11/16,2e-14,"fair binomial cdf");
  close(b.rows[2].value,5/16,2e-14,"fair binomial strict lower");
  close(b.rows[3].value,5/16,2e-14,"fair binomial strict upper");
  close(b.rows[4].value,11/16,2e-14,"fair binomial inclusive upper");
  const jump=lab.quantile("binomial",[4,.5],.6875);
  assert(jump.k===2&&jump.state==="At or near a probability jump","exact CDF jump");
  const fraction=lab.events("binomial",[4,.5],2.5);
  assert(fraction.rows[0].value===0&&fraction.rows[1].value===fraction.rows[2].value&&fraction.rows[3].value===fraction.rows[4].value,"fractional threshold convention");
  const neg=lab.events("discrete-uniform",[-3,5],-1.5);
  close(neg.rows[1].value,2/9,1e-14,"negative floor");
  assert(neg.floor===-2&&neg.previous===-2,"negative ceil/floor");
  const h=lab.events("hypergeometric",[2,2,4],1);
  close(h.rows[0].value,4/6,1e-13,"hypergeometric exact combinatorics");
  close(lab.logMass("hypergeometric",[2,2,4],1),Math.log(4/6),1e-13,"hypergeometric direct log");
  const g=lab.events("geometric",[.2],4);
  close(g.rows[0].value,.2*.8**4,1e-14,"geometric failures");
  close(lab.logMass("negative-binomial",[3,.4],5),Math.log(21*.4**3*.6**5),1e-14,"negative binomial combinatorial log");
  close(lab.logMass("poisson",[2],3),Math.log(8/6)-2,1e-14,"Poisson small factorial");
  const pm=lab.moments("binomial",[100,.02]);close(pm.mean,2,1e-14,"expected default count");close(pm.variance,1.96,1e-14,"independent default variance");
  const hm=lab.moments("hypergeometric",[10,20,100]);close(hm.mean,2,1e-14,"hypergeometric mean");close(hm.variance,16/11,1e-14,"finite population variance");
  const degenerate=lab.moments("hypergeometric",[1,1,1]);assert(degenerate.mean===1&&degenerate.variance===0,"singleton population");
  assert(lab.profile("discrete-uniform",[5,5],5,lab.quantile("discrete-uniform",[5,5],.95)).rows.length===1,"singleton plot");
  const rare=lab.interval("geometric",[.5],100,105);
  close(rare.value,.5**100-.5**106,1e-13,"rare interval direct sum");
  assert(rare.cdfDifference===0&&rare.survivalDifference>0,"rare interval CDF cancellation retained");
  const under=lab.interval("geometric",[.5],2000,2002);
  assert(under.value===0&&Number.isFinite(under.log)&&under.log< -746,"underflowed interval retains log");
  close(lab.logMass("binomial",[2000,.5],2000),-2000*Math.LN2,2e-15,"extreme binomial log");
  assert(lab.events("geometric",[.5],2000).massState==="Underflow or numerical zero","positive mass underflow distinction");
  const large=lab.logMass("poisson",[1000],1000000);
  assert(Number.isFinite(large)&&large< -1e6,"large Poisson log factorial");
  assert(lab.interval("binomial",[4,.5],.1,.9).count===0,"empty integer interval");
  assert(lab.interval("binomial",[4,.5],-100,100).count===5,"clip interval to support");
  close(lab.interval("binomial",[4,.5],-100,100).value,1,1e-14,"full support sum");
  assert(lab.events("binomial",[4,.5],-1).rows[1].formula===null,"no out-of-support VBA formula");
  assert(lab.profile("poisson",[10],4,lab.quantile("poisson",[10],.95),"manual",[0,0]).rows.length===1,"one-point manual chart");
  rejects(()=>lab.interval("poisson",[1],0,2001),"interval budget");
  rejects(()=>lab.interval("binomial",[4,.5],2,1),"reversed interval");
  rejects(()=>lab.events("binomial",[4,.5],Infinity),"finite threshold");
  rejects(()=>lab.events("normal",[0,1],1),"non-discrete family");
  rejects(()=>lab.logMass("poisson",[1],.5),"fractional log PMF");
  rejects(()=>lab.quantile("binomial",[4,.5],1),"inverse endpoint");
  rejects(()=>lab.profile("poisson",[10],4,lab.quantile("poisson",[10],.95),"manual",[0,121]),"plot budget");
  rejects(()=>lab.profile("poisson",[10],4,lab.quantile("poisson",[10],.95),"manual",[0,.5]),"integer plot bounds");
  rejects(()=>lab.moments("hypergeometric",[12,3,10]),"relational parameter bounds");
  const v=lab.preset("binomial");v.params[0]=1;assert(lab.preset("binomial").params[0]===100,"defensive preset");
  return {count,maxLogDifference};
}
const r=runDiscreteTests(engine,lab);
console.log('PASS: '+r.count+' discrete checks; max absolute log-PMF difference '+r.maxLogDifference);
