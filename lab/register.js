/* Probability Lab local-only run register — MPL-2.0. */
function buildRegister(models,revisionData){
  "use strict";
  const {engine,parameters,tails,discrete,risk,diagnostics,comparison,validation}=models;
  const modules=[
    ["explorer","Distribution Explorer"],["parameters","Parameter Effects"],["tail-scan","Extreme Tails · scan"],
    ["tail-inverse","Extreme Tails · inverse"],["discrete","Discrete Distributions"],["risk","Financial Risk"],
    ["diagnostics","Diagnostic playground"],["comparison","Excel / VBA / Python case"],["validation","Validation contract"]
  ].map(([id,label])=>({id,label}));
  const MAX_RUNS=100,MAX_BYTES=1048576,FORMAT="probability-lab-runs/v1",STORAGE_KEY="probability-lab.run-register.v1";
  const revision=Object.values(revisionData.blobs).join(".");
  const fail=msg=>{throw new RangeError(msg);};
  const object=x=>x!==null&&typeof x==="object"&&!Array.isArray(x)&&Object.getPrototypeOf(x)===Object.prototype;
  const keys=(o,list)=>{if(!object(o)||Object.keys(o).length!==list.length||!list.every(k=>Object.hasOwn(o,k)))fail("Unexpected or missing fields");};
  const finite=x=>{if(typeof x!=="number"||!Number.isFinite(x))fail("Expected a finite number");return Object.is(x,-0)?0:x;};
  const bool=x=>{if(typeof x!=="boolean")fail("Expected a Boolean");return x;};
  const choice=(v,options)=>{if(!options.includes(v))fail("Unknown choice");return v;};
  const nums=(a,n)=>{if(!Array.isArray(a)||a.length!==n)fail("Unexpected argument count");return a.map(finite);};
  const optionalRange=x=>x===null?null:nums(x,2);
  const family=(id)=>{const d=engine.definitions.find(d=>d.id===id);if(!d)fail("Unknown distribution");return d;};
  const operation=v=>choice(v,["density","cdf","survival"]);
  const diagnosticToken=/^(?:[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?|NAN|PINF|NINF|TEXT|EMPTY)$/i;
  function cleanDiagnostic(input){
    if(typeof input!=="string"||input.length>256)fail("Use only numeric literals or documented probe tokens in saved diagnostics");
    const a=input.split(";").map(t=>t.trim()||"EMPTY");
    if(a.length>4||!a.every(t=>diagnosticToken.test(t)))fail("Free text is not retained. Use TEXT or EMPTY probe tokens instead.");
    return a.join(";");
  }
  function inputs(module,x){
    choice(module,modules.map(m=>m.id));
    if(module==="explorer"){
      keys(x,["family","params","x","p","upper","operation","log"]);
      const d=family(x.family);return {family:d.id,params:nums(x.params,d.params.length),x:finite(x.x),p:finite(x.p),upper:bool(x.upper),operation:operation(x.operation),log:bool(x.log)};
    }
    if(module==="parameters"){
      keys(x,["family","scenarios","x","p","upper","operation","log","window","sweepIndex","sweepRange","sweepMeasure"]);
      const d=family(x.family);if(!d.params.length||!Array.isArray(x.scenarios)||x.scenarios.length!==3)fail("Expected three parameter scenarios");
      if(!Number.isInteger(x.sweepIndex)||x.sweepIndex<0||x.sweepIndex>=d.params.length)fail("Invalid sweep parameter");
      return {family:d.id,scenarios:x.scenarios.map(a=>nums(a,d.params.length)),x:finite(x.x),p:finite(x.p),upper:bool(x.upper),operation:operation(x.operation),log:bool(x.log),window:optionalRange(x.window),sweepIndex:x.sweepIndex,sweepRange:nums(x.sweepRange,2),sweepMeasure:choice(x.sweepMeasure,["cdf","survival","quantile"])};
    }
    if(module==="tail-scan"){
      keys(x,["family","params","side","start","end","count","spacing"]);
      const d=family(x.family);
      return {family:d.id,params:nums(x.params,d.params.length),side:choice(x.side,["lower","upper"]),start:finite(x.start),end:finite(x.end),count:finite(x.count),spacing:choice(x.spacing,["linear","log"])};
    }
    if(module==="tail-inverse"){
      keys(x,["family","params","exponent"]);const d=family(x.family);
      return {family:d.id,params:nums(x.params,d.params.length),exponent:finite(x.exponent)};
    }
    if(module==="discrete"){
      keys(x,["family","params","x","p","upper","interval","window"]);const d=family(x.family);if(d.kind!=="discrete")fail("Expected a discrete family");
      return {family:d.id,params:nums(x.params,d.params.length),x:finite(x.x),p:finite(x.p),upper:bool(x.upper),interval:nums(x.interval,2),window:optionalRange(x.window)};
    }
    if(module==="risk"){
      keys(x,["application","params"]);const app=choice(x.application,["market","credit","operational","model"]),p=nums(x.params,app==="credit"?5:4);
      const indices={market:[2],credit:[1,3,4],operational:[3],model:[3]}[app];
      for(const i of indices)if(Number(p[i].toPrecision(12))!==p[i])fail("Risk percentage inputs must use the Lab's 12-significant-digit convention");
      return {application:app,params:p};
    }
    if(module==="diagnostics"){
      keys(x,["name","arguments"]);return {name:choice(x.name,diagnostics.replayable),arguments:cleanDiagnostic(x.arguments)};
    }
    if(module==="comparison"){
      keys(x,["caseId","tolerance"]);if(typeof x.caseId!=="string"||!/^(?:map-(?:ex|pr|ed)\d{3}|historical-\d{3})$/.test(x.caseId))fail("Invalid evidence case ID");
      return {caseId:x.caseId,tolerance:choice(x.tolerance,[1e-6,1e-9,1e-12,1e-15])};
    }
    keys(x,["contractId"]);if(typeof x.contractId!=="string"||x.contractId.length>160||!/^[A-Za-z0-9_.-]+$/.test(x.contractId))fail("Invalid contract ID");
    return {contractId:x.contractId};
  }
  const names={
    explorer:["density","cdf","survival","quantile","target","attained","previous"],
    parameters:[...["A","B","C"].flatMap(s=>["density","cdf","survival","quantile","deltaSurvival","deltaQuantile"].map(n=>s+"."+n)),"sweep.count","sweep.valid","sweep.first","sweep.last","plot.start","plot.end","plot.points"],
    "tail-scan":["count","cancellation","precision-loss","subnormal","underflow","exact-zero","unexpected-zero","log-unavailable","first.x","first.direct","first.naive","first.log10","last.x","last.direct","last.naive","last.log10"],
    "tail-inverse":["q","complement","direct","naive","extended","direct.log10","naive.log10","extended.log10"],
    discrete:["mean","variance","stdDev","mass","cdf","strictLower","survival","inclusiveUpper","logMass","quantile","target","before","attained","interval.direct","interval.log","interval.cdf","interval.survival","plot.start","plot.end","plot.points"],
    risk:["mean","stdDev","normal.VaR","normal.ES","student.VaR","student.ES","VaR","ES","countQuantile","VaR.minusEL","atomFraction","VaR.upper","ES.upper","omittedProbability","omittedMean","frequencyTerms","delta.VaR","delta.ES","confidenceLevels"],
    diagnostics:["value","log","complement","relative","target","before","attained"],
    comparison:["reference","excel","vba","browser","excel.relative","vba.relative","browser.relative"],
    validation:["guarantee","target","main.worst","holdout.worst","main.guaranteeRatio","main.targetRatio","holdout.guaranteeRatio","holdout.targetRatio"]
  };
  const outcomes=["computed","partial","finite","invalid-input","nonfinite-input","input-underflow","validation-rejected","unmapped","nonfinite-result","preview-limit","exact-log-zero","unresolved-inverse","probability-jump","singular-density","exact-zero","underflow","subnormal","zero-unclassified","log-unavailable","cancellation","precision-loss","unexpected-zero","calculation-failed","recorded-evidence","target-missed","PASS","FAIL","PENDING","KNOWN LIMITATION","CHARACTERIZATION ONLY"];
  const scalar=v=>v===undefined||v===null||Number.isNaN(v)?null:v===Infinity?"+Infinity":v===-Infinity?"-Infinity":finite(v);
  function output(module,metrics,status="computed"){
    const values=Object.fromEntries(names[module].map(k=>[k,scalar(metrics[k])]));
    return {status:choice(status,outcomes),metrics:values};
  }
  function run(module,raw){
    const x=inputs(module,raw),a=x.params,id=x.family;
    let o={},status="computed";
    if(module==="explorer"){
      const v=engine.evaluate(id,a,x.x),k=engine.quantile(id,a,x.p,x.upper);
      o={...v,quantile:k,target:Math.min(x.p,1-x.p)};
      try{
        const right=x.upper?x.p<=.5:x.p>=.5,at=engine.evaluate(id,a,k);o.attained=right?at.survival:at.cdf;
        if(family(id).kind==="discrete"){
          const prev=engine.evaluate(id,a,k-1);o.previous=right?prev.survival:prev.cdf;
          const tolerance=1e-11*o.target;
          if(right?o.attained>o.target+tolerance||o.previous<o.target-tolerance:o.attained<o.target-tolerance||o.previous>o.target+tolerance)status="unresolved-inverse";
          else if(Math.min(Math.abs(o.attained-o.target),Math.abs(o.previous-o.target))<=tolerance)status="probability-jump";
        }else if(Math.abs(o.attained-o.target)>1e-6*o.target)status="unresolved-inverse";
      }catch{status="partial";}
    }else if(module==="parameters"){
      const rows=parameters.compare(id,x.scenarios,x.x,x.p,x.upper),profile=parameters.profile(id,x.scenarios,x.x,x.operation,x.window);
      const sweep=parameters.sweep(id,x.scenarios[0],x.sweepIndex,...x.sweepRange,x.x,x.p,x.upper),valid=sweep.filter(r=>!r.error);
      rows.forEach((r,i)=>{for(const k of ["density","cdf","survival","quantile","deltaSurvival","deltaQuantile"])o[["A","B","C"][i]+"."+k]=k==="quantile"&&!r.quantileResolved?null:r[k];});
      const v=r=>x.sweepMeasure==="quantile"&&!r.quantileResolved?null:r[x.sweepMeasure];
      Object.assign(o,{"sweep.count":sweep.length,"sweep.valid":valid.length,"sweep.first":valid.length?v(valid[0]):null,"sweep.last":valid.length?v(valid.at(-1)):null,"plot.start":profile.lo,"plot.end":profile.hi,"plot.points":profile.pointCount});
      if(valid.length!==sweep.length||rows.some(r=>!r.quantileResolved))status="partial";
    }else if(module==="tail-scan"){
      const rows=tails.scan(id,a,x.side,x.start,x.end,x.count,x.spacing);o.count=rows.length;
      for(const s of ["cancellation","precision-loss","subnormal","underflow","exact-zero","unexpected-zero","log-unavailable"])o[s]=rows.filter(r=>r.status===s).length;
      for(const [label,r] of [["first",rows[0]],["last",rows.at(-1)]])for(const k of ["x","direct","naive","log10"])o[label+"."+k]=r[k];
    }else if(module==="tail-inverse"){
      const r=tails.inverse(id,a,x.exponent);o={q:r.q,complement:r.p,direct:r.direct,naive:r.naive,extended:r.logQuantile,"direct.log10":r.directAttained?.log10,"naive.log10":r.naiveAttained?.log10,"extended.log10":r.logAttained?.log10};
      if(r.direct===null||r.naive===null||r.logQuantile===null)status="partial";
    }else if(module==="discrete"){
      const m=discrete.moments(id,a),e=discrete.events(id,a,x.x),q=discrete.quantile(id,a,x.p,x.upper),i=discrete.interval(id,a,...x.interval),p=discrete.profile(id,a,x.x,q,x.window===null?"auto":"manual",x.window);
      o={...m,mass:e.rows[0].value,cdf:e.rows[1].value,strictLower:e.rows[2].value,survival:e.rows[3].value,inclusiveUpper:e.rows[4].value,logMass:e.logMass,quantile:q.k,target:q.small,before:q.before,attained:q.after,"interval.direct":i.value,"interval.log":i.log,"interval.cdf":i.cdfDifference,"interval.survival":i.survivalDifference,"plot.start":p.start,"plot.end":p.end,"plot.points":p.rows.length};
      if(q.state==="Unresolved numerical bracket")status="unresolved-inverse";else if(q.state==="At or near a probability jump")status="probability-jump";
    }else if(module==="risk"){
      const r=risk[x.application](...a);
      o={mean:r.mean??r.mu,stdDev:r.stdDev??r.sigma,"normal.VaR":r.normal?.var,"normal.ES":r.normal?.es,"student.VaR":r.student?.var,"student.ES":r.student?.es,VaR:r.var,ES:r.es,countQuantile:r.k,"VaR.minusEL":r.unexpectedLoss,atomFraction:r.atomFraction,"VaR.upper":r.varHi,"ES.upper":r.esHi,omittedProbability:r.omitted,omittedMean:r.omittedMean,frequencyTerms:r.nMax,"delta.VaR":r.deltaVar,"delta.ES":r.deltaEs,confidenceLevels:x.application==="model"?r.rows.length:null};
    }else if(module==="diagnostics"){
      const r=diagnostics.evaluate(x.name,x.arguments);status=r.status;o={...r,value:r.display==="∞"?Infinity:r.display==="−∞"?-Infinity:r.value};
    }else if(module==="comparison"){
      const r=comparison.rows.find(r=>r.id===x.caseId);if(!r)fail("Evidence case not present in this version");
      status="recorded-evidence";o={reference:Number(r.reference),excel:r.excelResult.value,vba:r.vbaResult.value,browser:r.browserResult.value,"excel.relative":r.excelResult.relative,"vba.relative":r.vbaResult.relative,"browser.relative":r.browserResult.relative};
    }else{
      const r=validation.filter({query:x.contractId}).find(r=>r.id===x.contractId);if(!r)fail("Contract not present in this version");
      const n=v=>v===undefined||v===null||v===""||!Number.isFinite(Number(v))?null:Number(v),z=validation.ratios(r);
      status=r.main.targetMissed?"target-missed":r.main.verdict;
      o={guarantee:n(r.guarantee),target:n(r.target),"main.worst":n(r.main.worst),"holdout.worst":n(r.holdout?.worst),"main.guaranteeRatio":z.mainGuarantee.value,"main.targetRatio":z.mainTarget.value,"holdout.guaranteeRatio":z.holdoutGuarantee.value,"holdout.targetRatio":z.holdoutTarget.value};
    }
    return {inputs:x,output:output(module,o,status)};
  }
  function cleanOutput(module,o){
    keys(o,["status","metrics"]);keys(o.metrics,names[module]);
    const values={};
    for(const k of names[module]){
      const v=o.metrics[k];values[k]=v===null||v==="+Infinity"||v==="-Infinity"?v:finite(v);
    }
    return {status:choice(o.status,outcomes),metrics:values};
  }
  function record(raw){
    keys(raw,["id","createdAt","module","revision","origin","inputs","output"]);
    if(typeof raw.id!=="string"||!/^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/.test(raw.id))fail("Invalid run ID");
    if(typeof raw.createdAt!=="string"||!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z$/.test(raw.createdAt)||!Number.isFinite(Date.parse(raw.createdAt))||new Date(raw.createdAt).toISOString()!==raw.createdAt)fail("Invalid UTC timestamp");
    if(typeof raw.revision!=="string"||raw.revision.length>1000||!/^[a-f0-9]{40}(?:\.[a-f0-9]{40}){1,22}$/.test(raw.revision))fail("Invalid source revision");
    const module=choice(raw.module,modules.map(m=>m.id));
    return {id:raw.id,createdAt:raw.createdAt,module,revision:raw.revision,origin:choice(raw.origin,["local","imported"]),inputs:inputs(module,raw.inputs),output:cleanOutput(module,raw.output)};
  }
  function create(module,raw,id,createdAt){const r=run(module,raw);return record({id,createdAt,module,revision,origin:"local",...r});}
  function encode(runs){
    if(!Array.isArray(runs)||runs.length>MAX_RUNS)fail("Register is limited to 100 runs");
    const valid=runs.map(record);if(new Set(valid.map(r=>r.id)).size!==valid.length)fail("Duplicate run ID");
    const text=JSON.stringify({format:FORMAT,runs:valid},null,2);
    // ASCII-only schema/values; length equals UTF-8 bytes.
    if(text.length>MAX_BYTES)fail("Register exceeds the 1 MiB export budget");return text;
  }
  function decode(text,imported=false){
    if(typeof text!=="string"||text.length>MAX_BYTES)fail("JSON exceeds the 1 MiB budget");
    let payload;try{payload=JSON.parse(text);}catch{fail("Invalid JSON");}
    keys(payload,["format","runs"]);if(payload.format!==FORMAT||!Array.isArray(payload.runs)||payload.runs.length>MAX_RUNS)fail("Unsupported format or run count");
    const r=payload.runs.map(record);
    if(new Set(r.map(x=>x.id)).size!==r.length)fail("Duplicate run ID");
    const out=imported?r.map(x=>({...x,origin:"imported"})):r;encode(out);return out;
  }
  function merge(existing,incoming){
    const out=[...existing],byId=new Map(existing.map(r=>[r.id,r]));
    let added=0,skipped=0;
    for(const r of incoming){
      const old=byId.get(r.id);
      if(old){if(JSON.stringify({...old,origin:"imported"})!==JSON.stringify({...r,origin:"imported"}))fail("Conflicting duplicate run ID");skipped++;continue;}
      out.push(r);byId.set(r.id,r);added++;
    }
    encode(out);return {runs:out,added,skipped};
  }
  function compare(a,b){
    if(a.module!==b.module)fail("Select two runs of the same experiment type");
    const rows=names[a.module].map(key=>{
      const from=a.output.metrics[key],to=b.output.metrics[key],delta=typeof from==="number"&&typeof to==="number"?to-from:null;
      return {key,from,to,delta:Number.isFinite(delta)?delta:null,equal:Object.is(from,to)};
    });
    return {sameInputs:JSON.stringify(a.inputs)===JSON.stringify(b.inputs),sameRevision:a.revision===b.revision,sameStatus:a.output.status===b.output.status,rows};
  }
  function replay(raw){
    const a=record(raw),r=run(a.module,a.inputs),b={...a,revision,output:r.output};
    const diff=compare(a,b);return {...diff,output:r.output,exact:diff.sameStatus&&diff.rows.every(r=>r.equal)};
  }
  return {modules,revision,MAX_RUNS,MAX_BYTES,FORMAT,STORAGE_KEY,inputs,run,record,create,encode,decode,merge,compare,replay};
}
const ProbabilityLabRegister=buildRegister(typeof module !== 'undefined' && module.exports ? {engine:require('./engine.js'),parameters:require('./parameters.js'),tails:require('./tails.js'),discrete:require('./discrete.js'),risk:require('./risk.js'),diagnostics:require('./diagnostics.js'),comparison:require('./comparison.js'),validation:require('./validation.js')} : {engine:ProbabilityLabEngine,parameters:ProbabilityLabParameters,tails:ProbabilityLabTails,discrete:ProbabilityLabDiscrete,risk:ProbabilityLabRisk,diagnostics:ProbabilityLabDiagnostics,comparison:ProbabilityLabComparison,validation:ProbabilityLabValidation},typeof module !== 'undefined' && module.exports ? require('./register-revision.js') : ProbabilityLabRegisterRevision);
if (typeof module !== 'undefined' && module.exports) module.exports=ProbabilityLabRegister;
