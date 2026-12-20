/* Probability Lab discrete probability, jump and interval experiments — MPL-2.0. */
function buildDiscreteLab(engine) {
  "use strict";
  const families=engine.definitions.filter(d=>d.kind==="discrete");
  const MAX_THRESHOLD=1e6,MAX_INTERVAL=2001,MAX_PLOT=121;
  const presets={
    binomial:{params:[100,.02],x:5,interval:[2,6],p:.99,note:"Illustrative independent defaults: 100 obligors, common PD 2%. No dependence or recovery modelling."},
    poisson:{params:[8.5],x:12,interval:[8,14],p:.95,note:"Event counts at a constant expected rate."},
    geometric:{params:[.2],x:4,interval:[2,7],p:.95,note:"Failures before the first success, starting at zero."},
    "negative-binomial":{params:[3,.4],x:5,interval:[2,8],p:.95,note:"Failures before the third success; not total trials."},
    hypergeometric:{params:[10,20,100],x:4,interval:[2,5],p:.95,note:"Sampling without replacement; finite-population correction."},
    "discrete-uniform":{params:[-3,5],x:2.5,interval:[-1,3],p:.95,note:"Uniform integer outcomes, including negative values."}
  };
  function definition(id){const d=families.find(d=>d.id===id);if(!d)throw new RangeError("Choose a discrete distribution");return d;}
  function support(id,a){
    definition(id);engine.validate(id,a);
    switch(id){
      case "binomial":return [0,a[0]];
      case "hypergeometric":return [Math.max(0,a[0]+a[1]-a[2]),Math.min(a[0],a[1])];
      case "discrete-uniform":return [a[0],a[1]];
      default:return [0,Infinity];
    }
  }
  function preset(id){definition(id);const v=presets[id];return {...v,params:[...v.params],interval:[...v.interval],upper:false};}
  function threshold(x){if(!Number.isFinite(x)||Math.abs(x)>MAX_THRESHOLD)throw new RangeError("Threshold must be finite and within ±1e6");}
  function moments(id,a){
    support(id,a);
    let mean,variance;
    switch(id){
      case "binomial":mean=a[0]*a[1];variance=mean*(1-a[1]);break;
      case "poisson":mean=variance=a[0];break;
      case "geometric":mean=(1-a[0])/a[0];variance=mean/a[0];break;
      case "negative-binomial":mean=a[0]*(1-a[1])/a[1];variance=mean/a[1];break;
      case "hypergeometric":{const [n,K,N]=a,p=K/N;mean=n*p;variance=N===1?0:n*p*(1-p)*(N-n)/(N-1);break;}
      case "discrete-uniform":{const [l,h]=a,n=h-l+1;mean=(l+h)/2;variance=(n*n-1)/12;break;}
    }
    return {mean,variance,stdDev:Math.sqrt(variance)};
  }
  // Direct logarithmic mass, independently of rounded engine PMF.
  // Bounded combinatorial products, and log-factorial/Stirling for Poisson.
  const lf=[0];
  for(let n=1;n<=2000;n++)lf[n]=lf[n-1]+Math.log(n);
  function logFactorial(k){
    if(k<=2000)return lf[k];
    const inv=1/k;
    return (k+.5)*Math.log(k)-k+.5*Math.log(2*Math.PI)+inv/12-inv**3/360+inv**5/1260;
  }
  function logChoose(n,k){
    if(k<0||k>n)return -Infinity;
    k=Math.min(k,n-k);
    let sum=0;
    for(let j=1;j<=k;j++)sum+=Math.log1p((n-k)/j);
    return sum;
  }
  function logMass(id,a,k){
    const [lo,hi]=support(id,a);
    if(!Number.isSafeInteger(k)||Math.abs(k)>MAX_THRESHOLD)throw new RangeError("Log mass requires an integer in ±1e6");
    if(k<lo||k>hi)return -Infinity;
    let v;
    switch(id){
      case "binomial":v=logChoose(a[0],k)+k*Math.log(a[1])+(a[0]-k)*Math.log1p(-a[1]);break;
      case "poisson":v=k*Math.log(a[0])-a[0]-logFactorial(k);break;
      case "geometric":v=Math.log(a[0])+k*Math.log1p(-a[0]);break;
      case "negative-binomial":v=logChoose(k+a[0]-1,a[0]-1)+a[0]*Math.log(a[1])+k*Math.log1p(-a[1]);break;
      case "hypergeometric":v=logChoose(a[1],k)+logChoose(a[2]-a[1],a[0]-k)-logChoose(a[2],a[0]);break;
      case "discrete-uniform":v=-Math.log(a[1]-a[0]+1);break;
    }
    return Math.min(0,v);
  }
  const exact=(value,reason)=>({value,formula:null,reason});
  function vba(id,a,operation,args){
    const d=definition(id);
    return "=K_STATS_"+d.api+"_"+operation+"("+[...args,...a].join(",")+")";
  }
  function tailAt(id,a,k,upper){
    const [lo,hi]=support(id,a);
    if(k<lo)return exact(upper?1:0,"Exact lower support extension");
    if(k>=hi)return exact(upper?0:1,"Exact upper support extension");
    const v=engine.evaluate(id,a,k);
    return {value:upper?v.survival:v.cdf,formula:vba(id,a,upper?"Survival":"Cumulative",[k]),reason:"Evaluated at integer "+k};
  }
  function events(id,a,x){
    const [lo,hi]=support(id,a);threshold(x);
    const floor=Math.floor(x),previous=Math.ceil(x)-1;
    const integer=Number.isInteger(x),inSupport=integer&&x>=lo&&x<=hi;
    const mass=inSupport?{value:engine.evaluate(id,a,x).density,formula:vba(id,a,"PMF",[x]),reason:"Integer mass"}:exact(0,integer?"Outside support":"Non-integer threshold has zero mass");
    const log=inSupport?logMass(id,a,x):-Infinity;
    return {x,floor,previous,integer,rows:[
      {label:"P(X = x)",...mass},
      {label:"P(X ≤ x)",...tailAt(id,a,floor,false)},
      {label:"P(X < x)",...tailAt(id,a,previous,false)},
      {label:"P(X > x)",...tailAt(id,a,floor,true)},
      {label:"P(X ≥ x)",...tailAt(id,a,previous,true)}
    ],logMass:log,logFormula:inSupport?vba(id,a,"LogPMF",[x]):null,
      massState:!inSupport?"Exact zero":mass.value===0?"Underflow or numerical zero":mass.value<2**-1022?"Subnormal mass":"Positive mass"};
  }
  function quantile(id,a,p,upper=false){
    const d=definition(id);engine.validate(id,a,undefined,p);
    if(typeof upper!=="boolean")throw new RangeError("Invalid tail convention");
    const k=engine.quantile(id,a,p,upper);
    if(!Number.isSafeInteger(k)||Math.abs(k)>MAX_THRESHOLD)throw new RangeError("Quantile exceeds the lab's integer preview window");
    const prev=engine.evaluate(id,a,k-1),at=engine.evaluate(id,a,k);
    // Compare using the smaller tail to avoid rounding a target or probability near one.
    const right=upper?p<=.5:p>=.5,small=p<=.5?p:1-p;
    const before=right?prev.survival:prev.cdf,after=right?at.survival:at.cdf;
    const tolerance=1e-11*small;
    const crosses=right?before>small&&after<=small:before<small&&after>=small;
    const close=Math.min(Math.abs(before-small),Math.abs(after-small))<=tolerance;
    const approximate=right?before>=small-tolerance&&after<=small+tolerance:before<=small+tolerance&&after>=small-tolerance;
    const state=!approximate?"Unresolved numerical bracket":close?"At or near a probability jump":crosses?"Verified browser bracket":"Unresolved numerical bracket";
    return {k,p,upper,prev,at,before,after,small,right,state,crosses,
      formula:upper?null:vba(id,a,"InverseCumulative",[p]),
      note:upper?"Direct inverse-survival worksheet API is not mapped for these discrete families. Browser upper-tail inversion avoids forming 1−q.":"The inverse is the smallest integer satisfying the CDF condition. Check adjacent probabilities near a jump."};
  }
  function interval(id,a,lower,upper){
    const [lo,hi]=support(id,a);threshold(lower);threshold(upper);
    if(lower>upper)throw new RangeError("Interval lower bound must not exceed upper bound");
    const first=Math.max(lo,Math.ceil(lower)),last=Math.min(hi,Math.floor(upper));
    if(last<first)return {first,last,count:0,value:0,log:-Infinity,cdfDifference:0,survivalDifference:0,status:"Empty integer interval; exact zero"};
    const count=last-first+1;
    if(count>MAX_INTERVAL)throw new RangeError("Direct interval sum is limited to 2001 support integers");
    let log=-Infinity;
    for(let k=first;k<=last;k++){
      const m=logMass(id,a,k);
      if(log===-Infinity)log=m;
      else if(m!==-Infinity)log=Math.max(log,m)+Math.log1p(Math.exp(-Math.abs(log-m)));
    }
    if(log>1e-9)throw Error("Interval mass exceeds one beyond numerical tolerance");
    log=Math.min(0,log);
    const value=Math.exp(log);
    const cdfDifference=tailAt(id,a,last,false).value-tailAt(id,a,first-1,false).value;
    const survivalDifference=tailAt(id,a,first-1,true).value-tailAt(id,a,last,true).value;
    return {first,last,count,value,log,cdfDifference,survivalDifference,
      status:value===0?"Positive mathematical interval; binary64 underflow":value<2**-1022?"Subnormal interval mass":"Direct log-sum-exp of individual masses"};
  }
  function profile(id,a,x,q,mode="auto",manual=null){
    const [lo,hi]=support(id,a);threshold(x);
    if(!q||!Number.isSafeInteger(q.k)||Math.abs(q.k)>MAX_THRESHOLD)throw new RangeError("Invalid quantile threshold");
    let start,end;
    if(mode==="manual"){
      if(!Array.isArray(manual)||manual.length!==2)throw new RangeError("Specify integer plot bounds");
      [start,end]=manual;threshold(start);threshold(end);
      if(!Number.isSafeInteger(start)||!Number.isSafeInteger(end)||start>end||end-start+1>MAX_PLOT)throw new RangeError("Plot requires 1–121 consecutive integer counts");
    }else if(mode==="auto"){
      // For small supports display every integer; otherwise a local window
      // centered on the quantile, extended left to the support if possible.
      if(Number.isFinite(hi)&&hi-lo+1<=MAX_PLOT){start=lo;end=hi;}
      else {start=Math.max(lo,q.k-60);end=Math.min(hi,MAX_THRESHOLD,start+MAX_PLOT-1);start=Math.max(lo,end-MAX_PLOT+1);}
    }else throw new RangeError("Unknown plotting window");
    const rows=[];
    for(let k=start;k<=end;k++){const v=engine.evaluate(id,a,k);rows.push({k,pmf:v.density,cdf:v.cdf,survival:v.survival,logMass:logMass(id,a,k)});}
    return {start,end,rows,quantileVisible:q.k>=start&&q.k<=end,thresholdVisible:x>=start-.5&&x<=end+.5};
  }
  function formulas(id,a,p){return {mean:vba(id,a,"Mean",[]),variance:vba(id,a,"Variance",[]),stdDev:vba(id,a,"StdDev",[]),inverse:vba(id,a,"InverseCumulative",[p])};}
  return {families,support,preset,moments,logMass,events,quantile,interval,profile,formulas};
}
const ProbabilityLabDiscrete=buildDiscreteLab(typeof module !== 'undefined' && module.exports ? require('./engine.js') : ProbabilityLabEngine);
if (typeof module !== 'undefined' && module.exports) module.exports=ProbabilityLabDiscrete;
