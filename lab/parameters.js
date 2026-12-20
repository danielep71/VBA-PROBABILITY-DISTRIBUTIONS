/* Probability Lab scenario comparison and one-factor sweeps — MPL-2.0. */
function buildParameterEffects(engine) {
  "use strict";
  // A finite scenario comparison, not a derivative or a VBA execution.
  const PRESETS={
    normal:{label:"Volatility",scenarios:[[0,0.5],[0,1],[0,2]],x:2,p:0.99},
    lognormal:{label:"Log-volatility",scenarios:[[0,0.25],[0,0.5],[0,1]],x:2,p:0.99},
    exponential:{label:"Event rate",scenarios:[[0.5],[1],[2]],x:2,p:0.95},
    weibull:{label:"Shape / hazard",scenarios:[[0.5,1],[1,1],[2,1]],x:2,p:0.95},
    uniform:{label:"Upper support",scenarios:[[0,1],[0,2],[0,4]],x:0.75,p:0.95},
    "student-t":{label:"Degrees of freedom",scenarios:[[30],[7],[3]],x:3,p:0.99},
    "chi-square":{label:"Degrees of freedom",scenarios:[[2],[6],[12]],x:12,p:0.95},
    f:{label:"Denominator degrees of freedom",scenarios:[[5,30],[5,10],[5,4]],x:2.5,p:0.95},
    gamma:{label:"Shape",scenarios:[[1,2],[3,2],[6,2]],x:7,p:0.95},
    beta:{label:"Second shape",scenarios:[[2,2],[2,5],[2,10]],x:0.3,p:0.95},
    geometric:{label:"Success probability",scenarios:[[0.1],[0.2],[0.4]],x:4,p:0.95},
    "discrete-uniform":{label:"Upper support",scenarios:[[-3,3],[-3,5],[-3,9]],x:2,p:0.95},
    binomial:{label:"Success / default probability",scenarios:[[100,0.01],[100,0.03],[100,0.08]],x:5,p:0.99},
    poisson:{label:"Mean event count",scenarios:[[4],[8.5],[16]],x:12,p:0.95},
    "negative-binomial":{label:"Success probability",scenarios:[[3,0.2],[3,0.4],[3,0.7]],x:5,p:0.95},
    hypergeometric:{label:"Population successes",scenarios:[[10,10,100],[10,20,100],[10,40,100]],x:4,p:0.95}
  };
  const names=["A · Baseline","B · Alternative","C · Alternative"];
  const selectable=engine.definitions.filter(d=>d.params.length>0);
  function definition(id){
    const d=selectable.find(d=>d.id===id);
    if(!d)throw new RangeError("Choose a distribution with adjustable parameters");
    return d;
  }
  function preset(id){
    definition(id);
    const v=PRESETS[id];
    if(!v)throw new Error("Missing scenario preset");
    return {label:v.label,scenarios:v.scenarios.map(a=>[...a]),x:v.x,p:v.p,upper:false};
  }
  function resultAt(id,a,x,p,upper){
    const d=engine.validate(id,a,x,p);
    const value=engine.evaluate(id,a,x),quantile=engine.quantile(id,a,p,upper);
    const notes=[];
    if(value.cdf===1&&value.survival>0)notes.push("CDF rounded to one");
    if(value.survival===1&&value.cdf>0)notes.push("Survival rounded to one");
    if(value.survival===0||value.cdf===0)notes.push("Zero: support boundary or underflow");
    if(value.density===Infinity)notes.push("Infinite boundary density");
    let quantileResolved=Number.isFinite(quantile), attained=null, target=null;
    if(quantileResolved){
      const small=p<=0.5?p:1-p,right=upper?p<=0.5:p>=0.5;
      const at=engine.evaluate(id,a,quantile);
      attained=right?at.survival:at.cdf;target=small;
      if(d.kind==="discrete"){
        const before=engine.evaluate(id,a,quantile-1),previous=right?before.survival:before.cdf;
        const tolerance=1e-9*small;
        if(right?attained>small+tolerance||previous<small-tolerance:attained<small-tolerance||previous>small+tolerance){
          quantileResolved=false;notes.push("Discrete quantile bracket unresolved");
        }else if(Math.min(Math.abs(attained-small),Math.abs(previous-small))<=1e-11*small){
          notes.push("Near discrete probability jump; verify adjacent thresholds");
        }
      }else if(Math.abs(attained-small)>1e-6*small){
        quantileResolved=false;notes.push("Quantile rounded or unresolved at browser precision");
      }
    }else notes.push("Quantile outside representable range");
    return {...value,quantile,quantileResolved,attained,target,notes};
  }
  function compare(id,scenarios,x,p,upper=false){
    definition(id);
    if(!Array.isArray(scenarios)||scenarios.length!==3)throw new RangeError("Exactly three scenarios are required");
    // All scenario inputs must be valid; do not silently reuse stale results.
    for(let i=0;i<3;i++){
      try{engine.validate(id,scenarios[i],x,p);}
      catch(e){throw new RangeError(names[i]+": "+e.message);}
    }
    const rows=scenarios.map((a,i)=>{
      try{return {name:names[i],params:[...a],...resultAt(id,a,x,p,upper)};}
      catch(e){throw new Error(names[i]+": "+e.message);}
    });
    const base=rows[0];
    return rows.map(r=>{
      const ratio=base.survival>0&&r.survival>0?r.survival/base.survival:null;
      const delta=r.quantile-base.quantile;
      return {...r,deltaSurvival:r.survival-base.survival,survivalMultiple:Number.isFinite(ratio)?ratio:null,
        deltaQuantile:r.quantileResolved&&base.quantileResolved&&Number.isFinite(delta)?delta:null};
    });
  }
  function range(id,scenarios,manual=null){
    const d=definition(id);
    const domains=scenarios.map(a=>engine.plotDomain(id,a));
    let lo=Math.min(...domains.map(r=>r[0])),hi=Math.max(...domains.map(r=>r[1]));
    if(manual!==null){
      if(!Array.isArray(manual)||manual.length!==2)throw new RangeError("Specify a minimum and maximum");
      [lo,hi]=manual;
      if(!Number.isFinite(lo)||!Number.isFinite(hi)||!(hi>lo)||Math.max(Math.abs(lo),Math.abs(hi))>(d.kind==="discrete"?1e7:1e100))throw new RangeError("Plot bounds must be finite, ordered, and within the preview range");
      if(d.kind==="discrete"&&(!Number.isSafeInteger(lo)||!Number.isSafeInteger(hi)))throw new RangeError("Discrete plot bounds must be integers");
    }
    if(!Number.isFinite(lo)||!Number.isFinite(hi)||!(hi>lo)||!Number.isFinite(hi-lo))throw new RangeError("No representable shared plot window");
    return {lo,hi,domains};
  }
  function profile(id,scenarios,x,operation,manual=null){
    const d=definition(id);
    if(!["density","cdf","survival"].includes(operation))throw new RangeError("Unknown chart operation");
    if(!Array.isArray(scenarios)||scenarios.length!==3)throw new RangeError("Exactly three scenarios are required");
    scenarios.forEach(a=>engine.validate(id,a,x));
    const {lo,hi,domains}=range(id,scenarios,manual);
    const discrete=d.kind==="discrete",points=new Set([lo,hi]);
    function addGrid(a,b,n){
      if(b<a)return;
      for(let i=0;i<=n;i++){
        const raw=i===0?a:i===n?b:a+(b-a)*i/n;
        const v=discrete?Math.round(raw):raw;
        if(v>=lo&&v<=hi)points.add(v);
      }
    }
    let sampled=false;
    if(discrete){
      if(hi-lo<=240){for(let k=lo;k<=hi;k++)points.add(k);}
      else{sampled=true;addGrid(lo,hi,240);for(const [a,b] of domains)addGrid(Math.max(a,lo),Math.min(b,hi),80);}
    }else{
      addGrid(lo,hi,240);
      // Include each local central window so narrow curves do not disappear
      // when the common x-axis spans very different location/scale parameters.
      for(const [a,b] of domains)addGrid(Math.max(a,lo),Math.min(b,hi),100);
      if(id==="uniform"&&operation==="density"){
        // Add representable neighbours of support edges where possible; the
        // density has jumps, not a smooth transition across the support.
        for(const [a,b] of scenarios)for(const edge of [a,b]){
          const eps=Math.max(Math.abs(edge)*Number.EPSILON,Number.MIN_VALUE);
          for(const k of [edge-eps,edge,edge+eps])if(k>=lo&&k<=hi)points.add(k);
        }
      }
    }
    if(x>=lo&&x<=hi)points.add(x);
    const xs=[...points].sort((a,b)=>a-b);
    // Evaluate a whole series at a time; the hypergeometric engine caches
    // the most recently used parameter set.
    const series=scenarios.map((a,i)=>({name:names[i],points:xs.map(t=>({x:t,y:engine.evaluate(id,a,t)[operation]}))}));
    return {lo,hi,discrete,sampled,series,pointCount:xs.length,thresholdVisible:x>=lo&&x<=hi};
  }
  function sweep(id,baseline,index,start,end,x,p,upper=false){
    const d=definition(id);
    engine.validate(id,baseline,x,p);
    if(!Number.isInteger(index)||index<0||index>=d.params.length)throw new RangeError("Choose a parameter to vary");
    const param=d.params[index];
    if(!Number.isFinite(start)||!Number.isFinite(end)||start>end||start<param.min||end>param.max||(param.integer&&(!Number.isSafeInteger(start)||!Number.isSafeInteger(end))))throw new RangeError("Sweep bounds must be ordered and within the selected parameter's preview range");
    const vals=new Set();
    for(let i=0;i<=10;i++){let v=i===0?start:i===10?end:start+(end-start)*i/10;if(param.integer)v=Math.round(v);vals.add(v);}
    return [...vals].map(value=>{
      const a=[...baseline];a[index]=value;
      try{return {value,params:a,...resultAt(id,a,x,p,upper),error:null};}
      catch(e){return {value,params:a,error:e.message};}
    });
  }
  return {selectable,preset,compare,profile,sweep};
}
const ProbabilityLabParameters=buildParameterEffects(typeof module !== 'undefined' && module.exports ? require('./engine.js') : ProbabilityLabEngine);
if (typeof module !== 'undefined' && module.exports) module.exports=ProbabilityLabParameters;
