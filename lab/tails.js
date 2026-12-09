/* Probability Lab Extreme Tails — MPL-2.0. */
function buildTailLab(engine,advanced){
  "use strict";
  const LN10=Math.LN10, LN2=Math.LN2, LOG_MIN_NORMAL=-1022*LN2;
  const LOG_HALF_MIN=Math.log(Number.MIN_VALUE)-LN2;
  const LOG_MAX_X=1e100;
  const zero=[-Infinity,0],one=[0,-Infinity];
  function logComplement(l){
    if(l===-Infinity)return 0;
    if(l>=0)return -Infinity;
    return l<-LN2?Math.log1p(-Math.exp(l)):Math.log(-Math.expm1(l));
  }
  const lower=l=>[l,logComplement(l)],upper=l=>[logComplement(l),l];
  function normalLogs(z){
    if(!Number.isFinite(z))throw new RangeError("Standardized threshold exceeds finite browser range");
    const u=z*z/2;
    let q;
    if(u<1.5)q=Math.log(engine.evaluate("normal-standard",[],Math.abs(z)).survival);
    else q=advanced.gammaLogPair(0.5,u,Math.log(u))[1]-LN2;
    return z<0?lower(q):upper(q);
  }
  function hazardLogs(logH){
    const h=Math.exp(logH);
    // Preserve the unrounded log hazard even when h is subnormal.
    // For h < 1e-8, (1-exp(-h))/h = 1-h/2+h²/6+O(h³).
    if(h<1e-8)return [logH+Math.log1p(-h/2+h*h/6),-h];
    if(!Number.isFinite(h))return [0,null];
    return upper(-h);
  }
  function logPair(id,a,x){
    const d=engine.validate(id,a,x);
    if(Math.abs(x)>(d.kind==="discrete"?1e6:LOG_MAX_X))throw new RangeError("Extreme Tails threshold limit: |x| ≤ 1e100 continuous; |k| ≤ 1e6 discrete");
    switch(id){
      case "normal-standard":return normalLogs(x);
      case "normal":return normalLogs((x-a[0])/a[1]);
      case "lognormal":return x<=0?zero:normalLogs((Math.log(x)-a[0])/a[1]);
      case "exponential":return x<=0?zero:hazardLogs(Math.log(a[0])+Math.log(x));
      case "weibull":return x<=0?zero:hazardLogs(a[0]*(Math.log(x)-Math.log(a[1])));
      case "geometric":return x<0?zero:upper((x+1)*Math.log1p(-a[0]));
      case "uniform":{
        const [l,h]=a;if(x<=l)return zero;if(x>=h)return one;
        const lf=Math.log(x-l)-Math.log(h-l),ls=Math.log(h-x)-Math.log(h-l);
        return lf<ls?lower(lf):upper(ls);
      }
      case "discrete-uniform":{
        const [l,h]=a;if(x<l)return zero;if(x>=h)return one;
        const lf=Math.log(x-l+1)-Math.log(h-l+1),ls=Math.log(h-x)-Math.log(h-l+1);
        return lf<ls?lower(lf):upper(ls);
      }
      default:return advanced.logTails(id,a,x);
    }
  }
  // Support tests are mathematical, independent of rounded engine outputs.
  function exactZero(id,a,x,side){
    const upper=side==="upper";
    switch(id){
      case "normal-standard":case "normal":case "student-t":return false;
      case "lognormal":case "exponential":case "weibull":case "gamma":case "chi-square":case "f":return !upper&&x<=0;
      case "beta":return upper?x>=1:x<=0;
      case "uniform":return upper?x>=a[1]:x<=a[0];
      case "discrete-uniform":return upper?x>=a[1]:x<a[0];
      case "binomial":return upper?x>=a[0]:x<0;
      case "hypergeometric":return upper?x>=Math.min(a[0],a[1]):x<Math.max(0,a[0]+a[1]-a[2]);
      default:return !upper&&x<0;
    }
  }
  function analyze(id,a,x,side="upper"){
    if(side!=="upper"&&side!=="lower")throw new RangeError("Choose upper or lower tail");
    const pair=logPair(id,a,x);
    const v=engine.evaluate(id,a,x),direct=side==="upper"?v.survival:v.cdf;
    const naive=side==="upper"?1-v.cdf:1-v.survival;
    const zero=exactZero(id,a,x,side);
    const l=zero?-Infinity:pair[side==="upper"?1:0];
    const log=Number.isFinite(l)||zero?l:null;
    const relative=direct>0?Math.abs(naive-direct)/direct:null;
    const logDirect=direct>0?Math.log(direct):null;
    const logDelta=logDirect!==null&&Number.isFinite(log)?Math.abs(logDirect-log):null;
    let status;
    if(zero)status="exact-zero";
    else if(log===null)status="log-unavailable";
    else if(direct===0)status=log<LOG_HALF_MIN?"underflow":"unexpected-zero";
    else if(log<LOG_MIN_NORMAL)status="subnormal";
    else if(naive===0)status="cancellation";
    else if(relative!==null&&relative>1e-6)status="precision-loss";
    else status="resolved";
    return {x,direct,naive,log,log10:log===null?null:log/LN10,relative:Number.isFinite(relative)?relative:null,logDelta,status};
  }
  function scan(id,a,side,start,end,count=41,spacing="linear"){
    const d=engine.validate(id,a);
    if(!Number.isFinite(start)||!Number.isFinite(end)||!(end>start))throw new RangeError("Threshold bounds must be finite and increasing");
    if(!Number.isInteger(count)||count<2||count>81)throw new RangeError("Use 2 to 81 scan points");
    if(spacing!=="linear"&&spacing!=="log")throw new RangeError("Unknown threshold spacing");
    if(spacing==="log"&&!(start>0))throw new RangeError("Logarithmic threshold spacing requires positive bounds");
    if(d.kind==="discrete"&&(!Number.isInteger(start)||!Number.isInteger(end)))throw new RangeError("Discrete threshold bounds must be integers");
    const xs=new Set();
    for(let i=0;i<count;i++){
      const raw=i===0?start:i===count-1?end:spacing==="log"?Math.exp(Math.log(start)+(Math.log(end)-Math.log(start))*i/(count-1)):start+(end-start)*i/(count-1);
      xs.add(d.kind==="discrete"?Math.round(raw):raw);
    }
    return [...xs].map(x=>analyze(id,a,x,side));
  }
  const presets={
    "normal-standard":[[],0,45,"linear"],normal:[[0,1],0,45,"linear"],lognormal:[[0,.5],1,1e10,"log"],
    exponential:[[2],0,500,"linear"],weibull:[[2,1],0,40,"linear"],uniform:[[0,1],0,1,"linear"],
    "student-t":[[200],1,1e5,"log"],"chi-square":[[6],0,2000,"linear"],f:[[5,200],1,1e6,"log"],
    gamma:[[3,2],0,2000,"linear"],beta:[[2,100],0,1,"linear"],binomial:[[2000,.5],1000,2000,"linear"],
    poisson:[[10],10,500,"linear"],geometric:[[.5],0,2000,"linear"],"negative-binomial":[[3,.5],0,2000,"linear"],
    hypergeometric:[[1000,1000,2000],500,1000,"linear"],"discrete-uniform":[[-3,5],-4,5,"linear"]
  };
  function preset(id){
    if(!Object.prototype.hasOwnProperty.call(presets,id))throw new RangeError("Unknown distribution");
    const [a,start,end,spacing]=presets[id];
    return {params:[...a],start,end,spacing,side:"upper",count:41};
  }
  function logNormalInverse(logQ){
    let lo=0,hi=100;
    for(let i=0;i<120;i++){const m=lo+(hi-lo)/2;if(m===lo||m===hi)break;if(normalLogs(m)[1]>logQ)lo=m;else hi=m;}
    return lo+(hi-lo)/2;
  }
  const logInverseFamilies=new Set(["normal-standard","normal","lognormal","exponential","weibull","geometric"]);
  function inverse(id,a,exponent){
    const d=engine.validate(id,a);
    if(!Number.isFinite(exponent)||exponent< -1000||exponent> -1)throw new RangeError("Use log10(q) between −1000 and −1");
    const logQ=exponent*LN10,q=10**exponent,p=1-q;
    const [min,max]=engine.probabilityRange(id);
    let direct=null,naive=null,logQuantile=null;
    const notes=[];
    if(q>=min&&q<=max){
      try{direct=engine.quantile(id,a,q,true);}
      catch(e){notes.push("Direct probability inverse unavailable: "+e.message);}
    }else notes.push("Direct probability inverse outside current engine range");
    if(p===1)notes.push("1 − q rounded to one; lower-tail inverse unavailable");
    else if(p>=min&&p<=max){
      try{naive=engine.quantile(id,a,p,false);}
      catch(e){notes.push("Complement inverse unavailable: "+e.message);}
    }else notes.push("Complement outside current inverse range");
    if(q===0)notes.push("q rounded to zero in binary64");
    if(logInverseFamilies.has(id)){
      switch(id){
        case "normal-standard":logQuantile=logNormalInverse(logQ);break;
        case "normal":logQuantile=a[0]+a[1]*logNormalInverse(logQ);break;
        case "lognormal":logQuantile=Math.exp(a[0]+a[1]*logNormalInverse(logQ));break;
        case "exponential":logQuantile=-logQ/a[0];break;
        case "weibull":logQuantile=a[1]*Math.pow(-logQ,1/a[0]);break;
        case "geometric":{
          const lp=Math.log1p(-a[0]);
          let k=Math.max(0,Math.ceil(logQ/lp)-1);
          // Binary64 comparisons at exact jumps can be delicate.
          while((k+1)*lp>logQ)k++;
          while(k>0&&k*lp<=logQ)k--;
          logQuantile=k;break;
        }
      }
    }else notes.push("Extended log-input inverse not implemented for this family");
    function attainment(x){
      if(!Number.isFinite(x))return null;
      try{
        const l=logPair(id,a,x)[1];
        if(!Number.isFinite(l))return null;
        return {log10:l/LN10,logError:Math.abs(l-logQ),discrete:d.kind==="discrete"};
      }catch{return null;}
    }
    const directAttained=attainment(direct),naiveAttained=attainment(naive),logAttained=attainment(logQuantile);
    for(const [name,value,observed] of [["Direct",direct,directAttained],["Complement",naive,naiveAttained],["Extended log-input",logQuantile,logAttained]]){
      if(value!==null&&!Number.isFinite(value))notes.push(name+" threshold is not representable");
      else if(Number.isFinite(value)&&observed===null)notes.push(name+" attained log tail unavailable (support boundary or preview evaluation limit)");
    }
    return {exponent,q,p,direct:Number.isFinite(direct)?direct:null,naive:Number.isFinite(naive)?naive:null,
      logQuantile:Number.isFinite(logQuantile)?logQuantile:null,directAttained,
      naiveAttained,logAttained,notes,discrete:d.kind==="discrete",
      directVba:d.directInverse===true};
  }
  return {analyze,scan,preset,inverse,logPair};
}
const ProbabilityLabTails=buildTailLab(typeof module !== 'undefined' && module.exports ? require('./engine.js') : ProbabilityLabEngine, typeof module !== 'undefined' && module.exports ? require('./advanced.js') : ProbabilityLabAdvanced);
if (typeof module !== 'undefined' && module.exports) module.exports=ProbabilityLabTails;
