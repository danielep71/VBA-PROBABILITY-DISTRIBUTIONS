/* Probability Lab financial risk illustrations — MPL-2.0. */
function buildRiskLab(engine,discrete){
  "use strict";
  const PRESETS={
    market:{label:"Market risk",params:[0,100000,.99,5],note:"Normal loss and variance-matched Student t loss; identical location and volatility."},
    credit:{label:"Credit risk",params:[100,.02,100000,.45,.99],note:"Homogeneous independent obligors with fixed EAD and LGD."},
    operational:{label:"Operational risk",params:[2,2,25000,.995],note:"Poisson event frequency; independent Gamma severities (shape, scale)."},
    model:{label:"Model risk",params:[0,100000,5,.99],note:"Normal vs variance-matched Student t at multiple confidence levels."}
  };
  const presets=Object.keys(PRESETS).map(id=>({id,label:PRESETS[id].label}));
  function preset(id){if(!Object.hasOwn(PRESETS,id))throw RangeError("Unknown risk case");return {...PRESETS[id],params:[...PRESETS[id].params]};}
  function check(v,lo,hi,label,integer=false){if(!Number.isFinite(v)||v<lo||v>hi||(integer&&!Number.isSafeInteger(v)))throw RangeError(label+" must be "+(integer?"an integer ":"")+"in ["+lo+", "+hi+"]");return v;}
  const confidence=p=>check(p,.9,.9999,"Confidence");
  function market(mu,sigma,p,nu){
    check(mu,-1e9,1e9,"Mean loss");check(sigma,1,1e9,"Loss standard deviation");confidence(p);check(nu,2.1,100,"Student t degrees of freedom");
    const q=1-p,z=engine.quantile("normal-standard",[],q,true),t=engine.quantile("student-t",[nu],q,true),scale=sigma*Math.sqrt((nu-2)/nu);
    const phi=engine.evaluate("normal-standard",[],z).density,ft=engine.evaluate("student-t",[nu],t).density;
    const normal={var:mu+sigma*z,es:mu+sigma*phi/q,mean:mu,stdDev:sigma};
    const student={var:mu+scale*t,es:mu+scale*(nu+t*t)/(nu-1)*ft/q,mean:mu,stdDev:sigma,scale};
    return {p,q,mu,sigma,nu,z,t,normal,student};
  }
  function credit(n,pd,ead,lgd,p){
    check(n,1,2000,"Number of obligors",true);check(pd,.001,.999,"PD");check(ead,1,1e9,"EAD per obligor");check(lgd,0,1,"LGD");confidence(p);
    const a=[n,pd],q=1-p,k=engine.quantile("binomial",a,q,true),at=engine.evaluate("binomial",a,k),before=engine.evaluate("binomial",a,k-1);
    // ES = VaR + E[(L−VaR)+]/q: include only the required part of the atom.
    let stop=0,probAbove=0,comp=0;
    const rows=[];
    for(let j=0;j<=n;j++){
      const pmf=Math.exp(discrete.logMass("binomial",a,j));
      if(j>k){probAbove+=pmf;const term=(j-k)*pmf-comp,temp=stop+term;comp=(temp-stop)-term;stop=temp;}
      rows.push({k:j,pmf});
    }
    const lossPerDefault=ead*lgd,mean=n*pd*lossPerDefault,stdDev=Math.sqrt(n*pd*(1-pd))*lossPerDefault;
    const varLoss=k*lossPerDefault,esLoss=lossPerDefault*(k+stop/q),supportProb=rows.reduce((s,r)=>s+r.pmf,0);
    if(Math.abs(supportProb-1)>2e-10)throw Error("Binomial mass normalization failed");
    const atomFraction=at.density>0?Math.max(0,Math.min(1,(q-at.survival)/at.density)):null;
    if(!(before.survival>=q*(1-1e-10)&&at.survival<=q*(1+1e-10)))throw Error("Discrete quantile bracket unresolved");
    return {n,pd,ead,lgd,p,q,k,lossPerDefault,mean,stdDev,var:varLoss,es:esLoss,unexpectedLoss:varLoss-mean,probAbove:at.survival,
      probAt:at.density,probBefore:before.cdf,probAtOrBelow:at.cdf,atomFraction,computedTailMass:probAbove,supportProb,rows};
  }
  // Truncated Poisson-Gamma mixture. Bounds describe truncation in exact
  // arithmetic, not rounding, special-function error or model uncertainty.
  function operational(lambda,a,theta,p){
    check(lambda,.1,8,"Poisson frequency");check(a,.25,2,"Gamma severity shape");check(theta,1,1e8,"Gamma severity scale");confidence(p);
    const q=1-p,mean=lambda*a*theta,stdDev=theta*Math.sqrt(lambda*a*(a+1));
    let nMax=1,omitted=1,omittedMean=mean;
    const maxN=Math.floor(100/a)-1;
    for(;nMax<=maxN;nMax++){
      omitted=engine.evaluate("poisson",[lambda],nMax).survival;
      omittedMean=mean*engine.evaluate("poisson",[lambda],nMax-1).survival;
      if(omitted<=q*1e-10&&omittedMean<=q*Math.max(1,mean)*1e-9)break;
    }
    if(nMax>maxN)throw RangeError("Frequency/severity combination exceeds the preview mixture budget");
    const weights=[Math.exp(-lambda)];
    for(let n=1;n<=nMax;n++)weights.push(weights[n-1]*lambda/n);
    function survivalUnits(x){
      if(x<0)return 1;
      let s=0;for(let n=1;n<=nMax;n++)s+=weights[n]*engine.evaluate("gamma",[n*a,1],x).survival;return s;
    }
    function root(target){
      if(target>=survivalUnits(0))return 0;
      let lo=0,hi=Math.max(1,lambda*a+10*Math.sqrt(lambda*a*(a+1)));
      for(let i=0;i<60&&survivalUnits(hi)>target;i++)hi*=2;
      if(survivalUnits(hi)>target)throw Error("Unable to bracket compound-loss quantile");
      for(let i=0;i<90;i++){const m=lo+(hi-lo)/2;if(m===lo||m===hi)break;if(survivalUnits(m)>target)lo=m;else hi=m;}
      return hi;
    }
    const vLo=root(q),vHi=root(q-omitted);
    function stopLossUnits(v){
      let sum=0;
      for(let n=1;n<=nMax;n++){
        const shape=n*a,s=engine.evaluate("gamma",[shape,1],v).survival,t=engine.evaluate("gamma",[shape+1,1],v).survival,term=shape*t-v*s;
        if(term< -1e-11*Math.max(1,shape*t))throw Error("Negative stop-loss term");
        sum+=weights[n]*Math.max(0,term);
      }
      return sum;
    }
    // Moving omitted mass to zero gives the lower stop-loss objective.
    // The true objective at vLo is at most that value plus omittedMean/q.
    const esLo=theta*(vLo+stopLossUnits(vLo)/q),esHi=esLo+omittedMean/q,varLo=vLo*theta,varHi=vHi*theta;
    if(!Number.isFinite(esHi)||varHi<varLo||esHi<esLo)throw Error("Invalid mixture bounds");
    const rows=[],upper=Math.max(1,vHi*1.25,lambda*a+5*Math.sqrt(lambda*a*(a+1)));
    for(let i=0;i<=60;i++){const x=i*upper/60,s=survivalUnits(x);rows.push({x:x*theta,cdf:Math.max(0,1-s-omitted),survival:s});}
    return {lambda,a,theta,p,q,mean,stdDev,pZero:weights[0],nMax,omitted,omittedMean,var:varLo,varHi,es:esLo,esHi,varBound:varHi-varLo,esBound:esHi-esLo,rows};
  }
  function model(mu,sigma,nu,p){
    const base=market(mu,sigma,p,nu);
    const levels=[.9,.95,.975,.99,.995,.999,.9999,p].sort((a,b)=>a-b).filter((a,i,r)=>i===0||a!==r[i-1]);
    const rows=levels.map(level=>{const r=market(mu,sigma,level,nu);return {p:level,normalVar:r.normal.var,studentVar:r.student.var,normalEs:r.normal.es,studentEs:r.student.es,
      deltaVar:r.student.var-r.normal.var,deltaEs:r.student.es-r.normal.es,esMultiple:r.normal.es-mu>0?(r.student.es-mu)/(r.normal.es-mu):null};});
    return {...base,rows,deltaVar:base.student.var-base.normal.var,deltaEs:base.student.es-base.normal.es};
  }
  return {presets,preset,market,credit,operational,model};
}
const ProbabilityLabRisk=buildRiskLab(typeof module !== 'undefined' && module.exports ? require('./engine.js') : ProbabilityLabEngine, typeof module !== 'undefined' && module.exports ? require('./discrete.js') : ProbabilityLabDiscrete);
if (typeof module !== 'undefined' && module.exports) module.exports=ProbabilityLabRisk;
