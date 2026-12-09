/* Probability Lab exploratory browser engine — MPL-2.0. Not VBA certification. */
function buildEngine() {
  "use strict";
  const advanced=typeof module !== "undefined" && module.exports ? require("./advanced.js") : ProbabilityLabAdvanced;
  const SQRT2PI=Math.sqrt(2*Math.PI), LOG_SQRT_PI=0.5*Math.log(Math.PI);
  const clamp=p=>Math.max(0,Math.min(1,p));
  // Q(z) for z>=0: incomplete-gamma series or continued fraction.
  // Compute the upper tail itself, not 1-CDF; log prefactor protects deep tails.
  function normalTail(z) {
    if(z===0)return 0.5;
    if(z>=40)return 0;
    const u=z*z/2;
    if(u===0)return 0.5;
    const logPref=0.5*Math.log(u)-u-LOG_SQRT_PI;
    if(u<1.5) {
      let sum=2,term=2;
      for(let i=1;i<=200;i++){
        term*=u/(0.5+i);sum+=term;
        if(Math.abs(term)<=2e-16*Math.abs(sum))return clamp(0.5*(1-Math.exp(logPref)*sum));
      }
    } else {
      const tiny=1e-300;
      let b=u+0.5,c=1/tiny,d=1/b,h=d;
      for(let i=1;i<=300;i++){
        const an=-i*(i-0.5);b+=2;
        d=an*d+b;if(Math.abs(d)<tiny)d=tiny;
        c=b+an/c;if(Math.abs(c)<tiny)c=tiny;
        d=1/d;const delta=d*c;h*=delta;
        if(Math.abs(delta-1)<2e-15)return clamp(Math.exp(logPref+Math.log(h)-Math.LN2));
      }
    }
    throw new Error("Normal tail iteration did not converge");
  }
  function normal(z) {
    const t=normalTail(Math.abs(z));
    return {density:Math.exp(-z*z/2)/SQRT2PI,cdf:z<0?t:1-t,survival:z<0?1-t:t};
  }
  function normalInverseTail(q) {
    if(q>0.5)return -normalInverseTail(1-q);
    if(q===0.5)return 0;
    let lo=0,hi=40;
    for(let i=0;i<120;i++){
      const m=lo+(hi-lo)/2;
      if(m===lo||m===hi)break;
      if(normalTail(m)>q)lo=m;else hi=m;
    }
    return lo+(hi-lo)/2;
  }
  const param=(label,initial,min,max,step=0.1,integer=false)=>({label,initial,min,max,step,integer});
  const sd=param("Standard deviation",1,0.01,1000,0.1);
  const mean=param("Mean",0,-10000,10000,0.1);
  const positive=param("Rate λ",1,0.001,1000,0.1);
  const bound=(label,initial,integer=false)=>param(label,initial,-10000,10000,integer?1:0.1,integer);
  const baseDefinitions=[
    {id:"normal-standard",api:"NormalStandard",name:"Standard Normal",kind:"continuous",params:[],x:1,support:"All real numbers",note:"Standardised shocks and z-scores.",directInverse:true},
    {id:"normal",api:"Normal",name:"Normal",kind:"continuous",params:[mean,sd],x:1,support:"All real numbers",note:"Location and scale; symmetric distribution.",directInverse:true},
    {id:"lognormal",api:"Lognormal",name:"Lognormal",kind:"continuous",params:[param("Log mean μ",0,-10,10),param("Log standard deviation σ",0.5,0.05,5)],x:1,support:"x > 0",note:"Positive prices and multiplicative changes. Parameters refer to log X.",directInverse:true},
    {id:"exponential",api:"Exponential",name:"Exponential",kind:"continuous",params:[positive],x:1,support:"x ≥ 0",note:"Waiting time with constant hazard; λ is a rate."},
    {id:"weibull",api:"Weibull",name:"Weibull",kind:"continuous",params:[param("Shape k",1.5,0.1,10),param("Scale λ",1,0.01,1000)],x:1,support:"x ≥ 0",note:"Flexible hazard; shape below one gives an infinite density at zero."},
    {id:"uniform",api:"Uniform",name:"Uniform",kind:"continuous",params:[bound("Lower bound a",0),bound("Upper bound b",1)],x:0.5,support:"a ≤ x ≤ b",note:"Constant density on a finite interval; endpoint density is a display convention."},
    {id:"geometric",api:"Geometric",name:"Geometric",kind:"discrete",params:[param("Success probability p",0.2,0.001,0.999,0.01)],x:4,support:"k = 0, 1, 2, …",note:"Number of failures before the first success. Integer threshold in this lab."},
    {id:"discrete-uniform",api:"DiscreteUniform",name:"Discrete Uniform",kind:"discrete",params:[bound("Lower integer a",-3,true),bound("Upper integer b",5,true)],x:2,support:"Integer k in [a, b]",note:"Equiprobable integer outcomes; CDF includes the threshold."}
  ];
  const definitions=[...baseDefinitions,...advanced.definitions].sort((a,b)=>Number(a.kind==="discrete")-Number(b.kind==="discrete"));
  const byId=id=>{const d=definitions.find(d=>d.id===id);if(!d)throw new RangeError("Unknown distribution");return d;};
  function validate(id,params,x,p) {
    const d=byId(id);
    if(!Array.isArray(params)||params.length!==d.params.length)throw new RangeError("Invalid parameter count");
    d.params.forEach((v,i)=>{const a=params[i];if(!Number.isFinite(a)||a<v.min||a>v.max||(v.integer&&!Number.isInteger(a)))throw new RangeError(v.label+" must be "+(v.integer?"an integer ":"")+"between "+v.min+" and "+v.max);});
    if(id==="uniform"&&!(params[1]>params[0]))throw new RangeError("Upper bound must exceed lower bound");
    if(id==="discrete-uniform"&&params[1]<params[0])throw new RangeError("Upper bound must be at least lower bound");
    if(x!==undefined&&(!Number.isFinite(x)||(d.kind==="discrete"&&!Number.isSafeInteger(x))))throw new RangeError("Threshold must be "+(d.kind==="discrete"?"a safe integer":"finite"));
    if(p!==undefined&&(!Number.isFinite(p)||p<1e-300||p>=1))throw new RangeError("Probability must be at least 1e-300 and strictly below 1");
    if(advanced.byId(id))advanced.validate(id,params,x,p);
    return d;
  }
  function evaluate(id,a,x) {
    validate(id,a,x);
    if(advanced.byId(id))return advanced.evaluate(id,a,x);
    const zero={density:0,cdf:0,survival:1},one={density:0,cdf:1,survival:0};
    switch(id){
      case "normal-standard":return normal(x);
      case "normal":{const n=normal((x-a[0])/a[1]);return {...n,density:n.density/a[1]};}
      case "lognormal":{if(x<=0)return zero;const z=(Math.log(x)-a[0])/a[1],n=normal(z);return {...n,density:Math.exp(-z*z/2-Math.log(SQRT2PI)-Math.log(a[1])-Math.log(x))};}
      case "exponential":{if(x<0)return zero;const h=a[0]*x;return {density:a[0]*Math.exp(-h),cdf:-Math.expm1(-h),survival:Math.exp(-h)};}
      case "weibull":{if(x<0)return zero;const [k,s]=a;if(x===0)return {...zero,density:k<1?Infinity:k===1?1/s:0};const logRatio=Math.log(x)-Math.log(s),h=Math.exp(k*logRatio);return {density:h===Infinity?0:Math.exp(Math.log(k)-Math.log(s)+(k-1)*logRatio-h),cdf:-Math.expm1(-h),survival:Math.exp(-h)};}
      case "uniform":{const [l,h]=a;if(x<l)return zero;if(x>h)return one;return {density:1/(h-l),cdf:clamp((x-l)/(h-l)),survival:clamp((h-x)/(h-l))};}
      case "geometric":{if(x<0)return zero;const l=Math.log1p(-a[0]);return {density:a[0]*Math.exp(x*l),cdf:-Math.expm1((x+1)*l),survival:Math.exp((x+1)*l)};}
      case "discrete-uniform":{const [l,h]=a,n=h-l+1;if(x<l)return zero;if(x>h)return one;return {density:1/n,cdf:(x-l+1)/n,survival:(h-x)/n};}
      default:throw new Error("Unsupported distribution");
    }
  }
  function quantile(id,a,p,upper=false) {
    const d=validate(id,a,undefined,p);
    if(advanced.byId(id))return advanced.quantile(id,a,p,upper);
    // Keep small p or q intact; complement only when it is safe to do so.
    const small=upper?(p<=0.5?p:1-p):(p<=0.5?p:1-p);
    const right=upper?p<=0.5:p>=0.5;
    if(d.kind==="discrete"){
      let lo=id==="geometric"?-1:a[0]-1;
      let hi=id==="geometric"?Math.ceil(Math.log(1e-300)/Math.log1p(-a[0])):a[1];
      while(hi-lo>1){
        const mid=Math.floor(lo+(hi-lo)/2),v=evaluate(id,a,mid);
        const reached=right?v.survival<=small:v.cdf>=small;
        if(reached)hi=mid;else lo=mid;
      }
      return hi;
    }
    const logS=upper?Math.log(p):Math.log1p(-p);
    const z=()=>right?normalInverseTail(small):-normalInverseTail(small);
    switch(id){
      case "normal-standard":return z();
      case "normal":return a[0]+a[1]*z();
      case "lognormal":return Math.exp(a[0]+a[1]*z());
      case "exponential":return -logS/a[0];
      case "weibull":return a[1]*Math.pow(-logS,1/a[0]);
      case "uniform":return right?a[1]-(a[1]-a[0])*small:a[0]+(a[1]-a[0])*small;
      default:throw new Error("Unsupported inverse");
    }
  }
  function plotDomain(id,a) {
    const d=validate(id,a);
    let lo=quantile(id,a,0.001),hi=quantile(id,a,0.001,true);
    if(["lognormal","exponential","weibull","geometric","chi-square","gamma","f"].includes(id))lo=0;
    if(id==="uniform"||id==="discrete-uniform"){lo=a[0];hi=a[1];}
    if(id==="beta"){lo=0;hi=1;}
    if(d.kind==="discrete"){lo=Math.floor(lo);hi=Math.ceil(hi);}
    if(!(hi>lo)){lo-=1;hi+=1;}
    return [lo,hi];
  }
  function formula(id,a,x,p,upper=false){
    const d=validate(id,a,x,p);
    const f=(operation,args)=>"=K_STATS_"+d.api+"_"+operation+"("+args.join(",")+")";
    return {density:f(d.kind==="discrete"?"PMF":"Density",[x,...a]),cdf:f("Cumulative",[x,...a]),survival:f("Survival",[x,...a]),quantile:upper&&!d.directInverse?null:f(upper?"InverseSurvival":"InverseCumulative",[p,...a])};
  }
  function probabilityRange(id){byId(id);return advanced.byId(id)?[1e-12,1-1e-12]:[1e-300,1-Number.EPSILON/2];}
  return {definitions,validate,evaluate,quantile,plotDomain,formula,probabilityRange};
}
const ProbabilityLabEngine = buildEngine();
if (typeof module !== 'undefined' && module.exports) module.exports = ProbabilityLabEngine;
