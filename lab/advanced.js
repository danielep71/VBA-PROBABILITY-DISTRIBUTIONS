/* Probability Lab advanced browser distributions — MPL-2.0. */
function buildAdvanced() {
  "use strict";
  // Independent, deliberately bounded browser kernels; no VBA or SciPy runtime.
  const EPS=8*Number.EPSILON,TINY=1e-300,LOG2PI=Math.log(2*Math.PI);
  const clamp=x=>Math.max(0,Math.min(1,x));
  const ZERO={density:0,cdf:0,survival:1}, ONE={density:0,cdf:1,survival:0};
  const coefficients=[0.99999999999980993,676.5203681218851,-1259.1392167224028,771.32342877765313,-176.61502916214059,12.507343278686905,-0.13857109526572012,9.9843695780195716e-6,1.5056327351493116e-7];
  function lanczos(z){
    let s=coefficients[0];
    for(let i=1;i<coefficients.length;i++)s+=coefficients[i]/(z+i-1);
    return s;
  }
  function logGamma(z){
    if(z<0.5)return Math.log(Math.PI)-Math.log(Math.sin(Math.PI*z))-logGamma(1-z);
    const t=z+6.5;
    return 0.5*LOG2PI+(z-0.5)*Math.log(t)-t+Math.log(lanczos(z));
  }
  // Evaluate the Gamma ratio before subtracting logs, reducing cancellation
  // when one Beta shape (e.g. a discrete count) is much larger than the other.
  function logBeta(a,b){
    if(a>b)[a,b]=[b,a];
    if(b<0.5)return logGamma(a)+logGamma(b)-logGamma(a+b);
    const t=b+6.5;
    const ratio=a*Math.log(t)+(a+b-0.5)*Math.log1p(a/t)-a+Math.log(lanczos(a+b)/lanczos(b));
    return logGamma(a)-ratio;
  }
  function logChoose(n,k){
    if(k<0||k>n)return -Infinity;
    if(k===0||k===n)return 0;
    return -Math.log(n+1)-logBeta(k+1,n-k+1);
  }
  const lower=p=>({cdf:clamp(p),survival:clamp(1-p)});
  const upper=q=>({cdf:clamp(1-q),survival:clamp(q)});
  function protect(x){return Math.abs(x)<TINY?(x<0?-TINY:TINY):x;}
  // Regularized incomplete gamma P(a,x), Q(a,x).
  function gammaPair(a,x,logX=Math.log(x)){
    if(x===Infinity)return upper(0);
    if(logX===-Infinity)return lower(0);
    const pref=a*logX-x-logGamma(a);
    if(x<a+1){
      let term=1/a,sum=term;
      for(let i=1;i<=20000;i++){
        term*=x/(a+i);sum+=term;
        if(Math.abs(term)<=EPS*Math.abs(sum))return lower(Math.exp(pref+Math.log(sum)));
      }
    }else{
      let b=x+1-a,c=1/TINY,d=1/protect(b),h=d;
      for(let i=1;i<=20000;i++){
        const an=-i*(i-a);b+=2;
        d=1/protect(an*d+b);c=protect(b+an/c);
        const delta=d*c;h*=delta;
        if(Math.abs(delta-1)<=EPS&&h>0)return upper(Math.exp(pref+Math.log(h)));
      }
    }
    throw Error("Incomplete gamma did not converge");
  }
  function betaFraction(a,b,x){
    let c=1,d=1/protect(1-(a+b)*x/(a+1)),h=d;
    for(let m=1;m<=20000;m++){
      const m2=2*m;
      let aa=m*(b-m)*x/((a+m2-1)*(a+m2));
      d=1/protect(1+aa*d);c=protect(1+aa/c);h*=d*c;
      aa=-(a+m)*(a+b+m)*x/((a+m2)*(a+m2+1));
      d=1/protect(1+aa*d);c=protect(1+aa/c);
      const delta=d*c;h*=delta;
      if(Math.abs(delta-1)<=EPS&&h>0)return h;
    }
    throw Error("Incomplete beta did not converge");
  }
  // Supply x and its complement separately when they arise from a ratio.
  function betaPair(a,b,x,y=1-x,logX,logY){
    const lx=logX===undefined?(x<0.5?Math.log(x):Math.log1p(-y)):logX;
    const ly=logY===undefined?(y<0.5?Math.log(y):Math.log1p(-x)):logY;
    if(lx===-Infinity)return lower(0);
    if(ly===-Infinity)return upper(0);
    const pref=a*lx+b*ly-logBeta(a,b);
    if(x<(a+1)/(a+b+2)){
      return lower(Math.exp(pref+Math.log(betaFraction(a,b,x))-Math.log(a)));
    }
    return upper(Math.exp(pref+Math.log(betaFraction(b,a,y))-Math.log(b)));
  }
  const param=(label,initial,min,max,integer=false)=>({label,initial,min,max,step:integer?1:0.1,integer});
  const shape=(label,initial)=>param(label,initial,0.25,100);
  const df=(label,initial)=>param(label,initial,0.5,200);
  const prob=param("Success probability p",0.35,0.001,0.999);
  const definitions=[
    {id:"student-t",api:"StudentT",name:"Student t",kind:"continuous",params:[df("Degrees of freedom ν",7)],x:2.5,support:"All real numbers",note:"Symmetric heavy-tailed distribution; degrees of freedom may be fractional."},
    {id:"chi-square",api:"ChiSquare",name:"Chi-square",kind:"continuous",params:[df("Degrees of freedom ν",6)],x:12,support:"x ≥ 0",note:"Sum of squared standard Normal variables for integer degrees of freedom."},
    {id:"f",api:"F",name:"F",kind:"continuous",params:[df("Numerator degrees of freedom",5),df("Denominator degrees of freedom",10)],x:2.5,support:"x ≥ 0",note:"Ratio of independent scaled chi-square variables."},
    {id:"gamma",api:"Gamma",name:"Gamma",kind:"continuous",params:[shape("Shape α",3),param("Scale θ",2,0.01,1000)],x:7,support:"x ≥ 0",note:"Positive severity and waiting times; second parameter is scale, not rate."},
    {id:"beta",api:"Beta",name:"Beta",kind:"continuous",params:[shape("Shape α",2),shape("Shape β",5)],x:0.3,support:"0 ≤ x ≤ 1",note:"Bounded probabilities and proportions; density can diverge at the endpoints."},
    {id:"binomial",api:"Binomial",name:"Binomial",kind:"discrete",params:[param("Number of trials n",20,1,2000,true),prob],x:7,support:"Integer k in [0, n]",note:"Success counts in independent trials with constant success probability."},
    {id:"poisson",api:"Poisson",name:"Poisson",kind:"discrete",params:[param("Mean λ",8.5,0.001,1000)],x:12,support:"k = 0, 1, 2, …",note:"Event counts at a constant expected rate."},
    {id:"negative-binomial",api:"NegativeBinomial",name:"Negative Binomial",kind:"discrete",params:[param("Required successes r",3,1,200,true),param("Success probability p",0.4,0.001,0.999)],x:5,support:"k = 0, 1, 2, …",note:"Failures before the r-th success, not the total number of trials."},
    {id:"hypergeometric",api:"Hypergeometric",name:"Hypergeometric",kind:"discrete",params:[param("Sample size n",10,1,2000,true),param("Population successes K",20,0,2000,true),param("Population size N",100,1,2000,true)],x:4,support:"max(0,n+K−N) ≤ k ≤ min(n,K)",note:"Successes in a sample drawn without replacement; sample size and population successes cannot exceed population size."}
  ];
  const byId=id=>definitions.find(d=>d.id===id);
  function validate(id,a,x,p){
    if(id==="hypergeometric"&&(a[0]>a[2]||a[1]>a[2]))throw new RangeError("Sample size and population successes must not exceed population size");
    if(p!==undefined&&(p<1e-12||p>1-1e-12))throw new RangeError("This distribution's preview inverse range is 1e-12 to 1 − 1e-12");
    if(x!==undefined&&byId(id).kind==="continuous"&&Math.abs(x)>1e100)throw new RangeError("This preview supports finite thresholds with magnitude at most 1e100");
  }
  function gammaDensity(x,a,scale){
    if(x<0)return ZERO;
    if(x===0)return {...ZERO,density:a<1?Infinity:a===1?1/scale:0};
    const logU=Math.log(x)-Math.log(scale),u=x/scale;
    return {density:Math.exp((a-1)*logU-u-logGamma(a)-Math.log(scale)),...gammaPair(a,u,logU)};
  }
  function logAdd(a,b){
    if(a===-Infinity)return b;
    if(b===-Infinity)return a;
    return Math.max(a,b)+Math.log1p(Math.exp(-Math.abs(a-b)));
  }
  let hyperCache=null;
  function hypergeometric(a,k){
    const [n,K,N]=a,lo=Math.max(0,n+K-N),hi=Math.min(n,K);
    if(k<lo)return ZERO;
    if(k>hi)return ONE;
    if(lo===hi)return {density:1,cdf:1,survival:0};
    const key=a.join(",");
    if(!hyperCache||hyperCache.key!==key){
      const logs=[],prefix=[],suffix=[];
      let sum=-Infinity;
      for(let j=lo;j<=hi;j++){
        const v=logChoose(K,j)+logChoose(N-K,n-j);
        logs.push(v);sum=logAdd(sum,v);prefix.push(sum);
      }
      let s=-Infinity;
      for(let j=logs.length-1;j>=0;j--){s=logAdd(s,logs[j]);suffix[j]=s;}
      hyperCache={key,logs,prefix,suffix,total:sum};
    }
    const {logs,prefix,suffix,total}=hyperCache,i=k-lo;
    return {density:Math.exp(logs[i]-total),cdf:k===hi?1:clamp(Math.exp(prefix[i]-total)),survival:k===hi?0:clamp(Math.exp(suffix[i+1]-total))};
  }
  function evaluate(id,a,x){
    switch(id){
      case "student-t":{
        const nu=a[0],logR=2*Math.log(Math.abs(x))-Math.log(nu),r=Math.exp(logR);
        const logDen=logR>0?logR+Math.log1p(Math.exp(-logR)):Math.log1p(r);
        const b=betaPair(nu/2,0.5,Math.exp(-logDen),Math.exp(logR-logDen),-logDen,logR-logDen);
        const q=0.5*b.cdf;
        const density=Math.exp(-0.5*Math.log(nu)-logBeta(nu/2,0.5)-(nu+1)/2*logDen);
        return {density,...(x<0?lower(q):upper(q))};
      }
      case "chi-square":return gammaDensity(x,a[0]/2,2);
      case "gamma":return gammaDensity(x,a[0],a[1]);
      case "f":{
        if(x<0)return ZERO;
        const [d1,d2]=a,alpha=d1/2,beta=d2/2;
        if(x===0)return {...ZERO,density:alpha<1?Infinity:alpha===1?d1/d2*beta:0};
        const lr=Math.log(x)+Math.log(d1/d2),r=Math.exp(lr),ld=lr>0?lr+Math.log1p(Math.exp(-lr)):Math.log1p(r);
        const lx=lr-ld,ly=-ld;
        return {density:Math.exp(alpha*lr-Math.log(x)-logBeta(alpha,beta)-(alpha+beta)*ld),...betaPair(alpha,beta,Math.exp(lx),Math.exp(ly),lx,ly)};
      }
      case "beta":{
        const [alpha,beta]=a;
        if(x<0)return ZERO;if(x>1)return ONE;
        if(x===0)return {...ZERO,density:alpha<1?Infinity:alpha===1?beta:0};
        if(x===1)return {...ONE,density:beta<1?Infinity:beta===1?alpha:0};
        return {density:Math.exp((alpha-1)*Math.log(x)+(beta-1)*Math.log1p(-x)-logBeta(alpha,beta)),...betaPair(alpha,beta,x)};
      }
      case "binomial":{
        const [n,p]=a;
        if(x<0)return ZERO;if(x>n)return ONE;
        // Bernoulli and small fair-binomial cases admit exact or direct
        // arithmetic; this also resolves common exact quantile-jump ties.
        if(n===1)return x===0?{density:1-p,cdf:1-p,survival:p}:{density:p,cdf:1,survival:0};
        if(p===0.5&&n<=52){
          const choose=(N,k)=>{
            k=Math.min(k,N-k);
            let c=1n;
            for(let j=1;j<=k;j++)c=c*BigInt(N-j+1)/BigInt(j);
            return Number(c);
          };
          const denominator=2**n,density=choose(n,x)/denominator;
          let l=0,r=0;
          for(let j=0;j<=x;j++)l+=choose(n,j);
          for(let j=x+1;j<=n;j++)r+=choose(n,j);
          return {density,cdf:l/denominator,survival:r/denominator};
        }
        const density=Math.exp(logChoose(n,x)+x*Math.log(p)+(n-x)*Math.log1p(-p));
        if(p===0.5&&n%2===1&&x===(n-1)/2)return {density,cdf:0.5,survival:0.5};
        if(x===0){const logMass=n*Math.log1p(-p);return {density:Math.exp(logMass),cdf:Math.exp(logMass),survival:-Math.expm1(logMass)};}
        if(x===n-1)return {density,cdf:-Math.expm1(n*Math.log(p)),survival:Math.exp(n*Math.log(p))};
        return {density,...(x===n?upper(0):betaPair(n-x,x+1,1-p,p))};
      }
      case "poisson":{
        const lambda=a[0];if(x<0)return ZERO;if(x>1e7)return ONE;
        const g=gammaPair(x+1,lambda);
        return {density:Math.exp(x*Math.log(lambda)-lambda-logGamma(x+1)),cdf:g.survival,survival:g.cdf};
      }
      case "negative-binomial":{
        const [r,p]=a;if(x<0)return ZERO;if(x>1e7)return ONE;
        return {density:Math.exp(logChoose(x+r-1,r-1)+r*Math.log(p)+x*Math.log1p(-p)),...betaPair(r,x+1,p,1-p)};
      }
      case "hypergeometric":return hypergeometric(a,x);
      default:throw RangeError("Unknown advanced distribution");
    }
  }
  // Log-domain bracket for positive quantiles; do not form 1 − a tiny tail.
  function positiveInverse(reached,unit=false){
    let hi=1;
    while(!reached(hi)){
      if(unit||hi>=1e100)throw Error("Quantile could not be bracketed in preview range");
      hi=Math.min(hi*2,1e100);
    }
    let loLog=Math.log(Number.MIN_VALUE),hiLog=Math.log(hi);
    if(reached(Number.MIN_VALUE))return Number.MIN_VALUE;
    for(let i=0;i<140;i++){
      const mid=loLog+(hiLog-loLog)/2;
      if(mid===loLog||mid===hiLog)break;
      if(reached(Math.exp(mid)))hiLog=mid;else loLog=mid;
    }
    return Math.exp(hiLog);
  }
  function quantile(id,a,p,isUpper){
    const small=p<=0.5?p:1-p,right=isUpper?p<=0.5:p>=0.5;
    const d=byId(id);
    const reached=x=>{const v=evaluate(id,a,x);return right?v.survival<=small:v.cdf>=small;};
    if(d.kind==="discrete"){
      let lo=-1,hi=1;
      if(id==="binomial")hi=a[0];
      else if(id==="hypergeometric"){lo=Math.max(0,a[0]+a[1]-a[2])-1;hi=Math.min(a[0],a[1]);}
      else{
        while(!reached(hi)){
          if(hi>=1e7)throw Error("Discrete quantile exceeds preview range");
          hi=Math.min(2*hi+1,1e7);
        }
      }
      while(hi-lo>1){const mid=Math.floor(lo+(hi-lo)/2);if(reached(mid))hi=mid;else lo=mid;}
      return hi;
    }
    if(id==="student-t"){
      if(small===0.5)return 0;
      const z=positiveInverse(x=>evaluate(id,a,x).survival<=small);
      return right?z:-z;
    }
    if(id==="beta"){
      const [alpha,beta]=right?[a[1],a[0]]:a;
      const x=positiveInverse(t=>betaPair(alpha,beta,t).cdf>=small,true);
      return right?1-x:x;
    }
    return positiveInverse(reached);
  }

  // Log-domain observation path for Extreme Tails Lab. Existing evaluate()
  // and quantile() return values and contracts are unchanged.
  function logComplement(l){
    if(l===-Infinity)return 0;
    if(l>=0)return -Infinity;
    return l<-Math.LN2?Math.log1p(-Math.exp(l)):Math.log(-Math.expm1(l));
  }
  function logLower(l){l=Math.min(0,l);return [l,logComplement(l)];}
  function logUpper(l){l=Math.min(0,l);return [logComplement(l),l];}
  function gammaLogPair(a,x,logX=Math.log(x)){
    if(x===Infinity)return [0,-Infinity];
    if(logX===-Infinity)return [-Infinity,0];
    const pref=a*logX-x-logGamma(a);
    if(x<a+1){
      let term=1/a,sum=term;
      for(let i=1;i<=20000;i++){
        term*=x/(a+i);sum+=term;
        if(Math.abs(term)<=EPS*Math.abs(sum))return logLower(pref+Math.log(sum));
      }
    }else{
      let b=x+1-a,c=1/TINY,d=1/protect(b),h=d;
      for(let i=1;i<=20000;i++){
        const an=-i*(i-a);b+=2;
        d=1/protect(an*d+b);c=protect(b+an/c);
        const delta=d*c;h*=delta;
        if(Math.abs(delta-1)<=EPS&&h>0)return logUpper(pref+Math.log(h));
      }
    }
    throw Error("Log incomplete gamma did not converge");
  }
  function betaLogPair(a,b,x,y=1-x,logX,logY){
    const lx=logX===undefined?(x<0.5?Math.log(x):Math.log1p(-y)):logX;
    const ly=logY===undefined?(y<0.5?Math.log(y):Math.log1p(-x)):logY;
    if(lx===-Infinity)return [-Infinity,0];
    if(ly===-Infinity)return [0,-Infinity];
    const pref=a*lx+b*ly-logBeta(a,b);
    return x<(a+1)/(a+b+2)?logLower(pref+Math.log(betaFraction(a,b,x))-Math.log(a)):
      logUpper(pref+Math.log(betaFraction(b,a,y))-Math.log(b));
  }
  function logTails(id,a,x){
    const zero=[-Infinity,0],one=[0,-Infinity];
    switch(id){
      case "student-t":{
        if(x===0)return [-Math.LN2,-Math.LN2];
        const lr=2*Math.log(Math.abs(x))-Math.log(a[0]);
        const ld=lr>0?lr+Math.log1p(Math.exp(-lr)):Math.log1p(Math.exp(lr));
        const l=betaLogPair(a[0]/2,0.5,Math.exp(-ld),Math.exp(lr-ld),-ld,lr-ld)[0]-Math.LN2;
        return x<0?logLower(l):logUpper(l);
      }
      case "chi-square":case "gamma":{
        if(x<=0)return zero;
        const shape=id==="gamma"?a[0]:a[0]/2,scale=id==="gamma"?a[1]:2;
        return gammaLogPair(shape,x/scale,Math.log(x)-Math.log(scale));
      }
      case "f":{
        if(x<=0)return zero;
        const lr=Math.log(x)+Math.log(a[0]/a[1]);
        const ld=lr>0?lr+Math.log1p(Math.exp(-lr)):Math.log1p(Math.exp(lr));
        return betaLogPair(a[0]/2,a[1]/2,Math.exp(lr-ld),Math.exp(-ld),lr-ld,-ld);
      }
      case "beta":return x<=0?zero:x>=1?one:betaLogPair(a[0],a[1],x);
      case "binomial":{
        const [n,p]=a;
        if(x<0)return zero;if(x>=n)return one;
        if(x===0)return logLower(n*Math.log1p(-p));
        if(x===n-1)return logUpper(n*Math.log(p));
        return betaLogPair(n-x,x+1,1-p,p,Math.log1p(-p),Math.log(p));
      }
      case "poisson":{
        if(x<0)return zero;
        const g=gammaLogPair(x+1,a[0]);return [g[1],g[0]];
      }
      case "negative-binomial":{
        if(x<0)return zero;
        return betaLogPair(a[0],x+1,a[1],1-a[1],Math.log(a[1]),Math.log1p(-a[1]));
      }
      case "hypergeometric":{
        const [n,K,N]=a,lo=Math.max(0,n+K-N),hi=Math.min(n,K);
        if(x<lo)return zero;if(x>=hi)return one;
        hypergeometric(a,x);
        const {prefix,suffix,total}=hyperCache,i=x-lo;
        const l=prefix[i]-total,s=suffix[i+1]-total;
        return l<s?logLower(l):logUpper(s);
      }
      default:throw RangeError("Unknown advanced log-tail distribution");
    }
  }
  return {definitions,byId,validate,evaluate,quantile,gammaLogPair,logTails};
}
const ProbabilityLabAdvanced = buildAdvanced();
if (typeof module !== 'undefined' && module.exports) module.exports = ProbabilityLabAdvanced;
