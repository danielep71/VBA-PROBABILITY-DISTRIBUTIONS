'use strict';
const engine=require('../engine.js');
function runEdges(engine){
  const cases=[
    ["student-t",[0.5],1e20],["student-t",[200],-10],["chi-square",[0.5],1e-40],["chi-square",[200],200],["f",[0.5,200],1e-30],["f",[200,0.5],1e30],
    ["gamma",[0.25,1000],1e-40],["gamma",[100,0.01],1],["beta",[0.25,100],1e-40],["beta",[100,0.25],1-1e-12],
    ["binomial",[2000,0.001],5],["binomial",[2000,0.999],1995],["poisson",[1000],1000],["poisson",[0.001],2],
    ["negative-binomial",[200,0.001],200000],["negative-binomial",[1,0.999],0],
    ["hypergeometric",[1000,0,2000],0],["hypergeometric",[2000,1000,2000],1000],["hypergeometric",[1000,1000,2000],500]
  ];
  let count=0,rounded=0,maxResidual=0;
  const assert=(test,label)=>{if(!test)throw Error(label);count++;};
  const E=engine.evaluate,Q=engine.quantile;
  for(const [id,a,x] of cases){
    const v=E(id,a,x);
    assert(Number.isFinite(v.cdf)&&Number.isFinite(v.survival)&&Math.abs(v.cdf+v.survival-1)<=1e-10&&v.density>=0&&!Number.isNaN(v.density),"valid evaluation "+id);
    for(const p of [1e-12,0.5,1-1e-12])for(const upper of [false,true]){
      const q=Q(id,a,p,upper);
      if(!Number.isFinite(q))throw Error("Nonfinite edge quantile "+id);
      const small=p<=0.5?p:1-p,right=upper?p<=0.5:p>=0.5;
      const at=E(id,a,q),target=right?at.survival:at.cdf;
      if(engine.definitions.find(d=>d.id===id).kind==="continuous"){
        const err=Math.abs(target-small)/small;
        if(id==="beta"&&a[0]===100&&a[1]===0.25&&right&&small<1e-11){
          assert(q===1&&target===0,"expected Beta support rounding");rounded++;
        }else{
          assert(err<=1e-6,"continuous inverse residual "+id+" "+JSON.stringify({a,p,upper,q,target,err}));maxResidual=Math.max(maxResidual,err);
        }
      }else{
        const before=E(id,a,q-1),prev=right?before.survival:before.cdf,tol=1e-9;
        assert(right?target<=small*(1+tol)&&prev>=small*(1-tol):target>=small*(1-tol)&&prev<=small*(1+tol),"discrete inverse bracket "+id+" "+JSON.stringify({a,p,upper,q,target,prev,small}));
      }
    }
  }
  for(const [id,a,p,q] of [["binomial",[1,.5],.5,0],["binomial",[2,.5],.25,0],["binomial",[51,.5],.5,25],["binomial",[1999,.5],.5,999],["hypergeometric",[1,1,2],.5,0]]){
    assert(Q(id,a,p)===q,"exact lower inverse jump "+id+" "+a);
    assert(Q(id,a,1-p,true)===q,"exact upper inverse jump "+id+" "+a);
  }
  for(const [id,a,p] of [["beta",[2,3],1e-13],["gamma",[1,1],1-1e-13]]){
    let rejected=false;try{Q(id,a,p);}catch(e){if(e instanceof RangeError)rejected=true;else throw e;}
    assert(rejected,"preview probability bound "+id);
  }
  let rejected=false;try{E("hypergeometric",[101,20,100],4);}catch(e){if(e instanceof RangeError)rejected=true;else throw e;}
  assert(rejected,"invalid hypergeometric relation");
  return {count,rounded,maxResidual};
}
const result=runEdges(engine);
console.log('PASS: '+result.count+' boundary checks (including '+result.rounded+' expected rounded Beta thresholds); max resolved inverse relative residual '+result.maxResidual);
