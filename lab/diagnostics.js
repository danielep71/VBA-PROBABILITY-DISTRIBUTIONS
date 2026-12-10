/* Probability Lab error and diagnostic experiments — MPL-2.0. */
function buildDiagnostics(engine,discrete,tails,snapshot){
  "use strict";
  const numeric=/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/;
  const byApi=new Map(engine.definitions.map(d=>[d.api,d]));
  const operations={Density:"density",PMF:"density",Cumulative:"cdf",Survival:"survival",InverseCumulative:"quantile",InverseSurvival:"isf",LogPMF:"logpmf",Mean:"mean",Variance:"variance",StdDev:"stdDev"};
  function mapping(name){
    if(!snapshot.names.includes(name))return null;
    const m=/^K_STATS_([A-Za-z]+)_([A-Za-z]+)$/.exec(name);
    if(!m)return null;
    const d=byApi.get(m[1]),op=operations[m[2]];
    if(!d||!op)return null;
    if(["mean","variance","stdDev","logpmf"].includes(op)&&d.kind!=="discrete")return null;
    if(op==="isf"&&!d.directInverse)return null;
    return {d,op,scalar:!["mean","variance","stdDev"].includes(op)};
  }
  function observation(raw){
    if(/^[0-9A-F]{16}$/.test(raw)){
      const buffer=new ArrayBuffer(8),view=new DataView(buffer);
      view.setBigUint64(0,BigInt("0x"+raw),false);
      const value=view.getFloat64(0,false);
      return {kind:Number.isFinite(value)?"number":"nonfinite",value:Number.isFinite(value)?value:null,label:Number.isFinite(value)?"Recorded numeric return":"Recorded nonfinite return",raw};
    }
    if(raw==="#NUM!"||raw==="#VALUE!")return {kind:raw,value:null,label:"Recorded worksheet error",raw};
    if(/^TYPE\d+$/.test(raw))return {kind:"type",value:null,label:"Recorded VBA return type (not a scalar value)",raw};
    if(/^RAISED\d+$/.test(raw))return {kind:"raised",value:null,label:"Recorded raised VBA error",raw};
    return {kind:"unavailable",value:null,label:"No recognized observation",raw};
  }
  const rows=snapshot.rows.map(([id,n,kind,argument,args,raw])=>({id,name:snapshot.names[n],kind,argument,args,raw,outcome:observation(raw).kind}));
  const counts=rows.reduce((acc,r)=>{acc[r.outcome]=(acc[r.outcome]||0)+1;return acc;},{});
  const valid=new Map(rows.filter(r=>r.kind==="valid").map(r=>[r.name,r.args]));
  const replayable=snapshot.names.filter(n=>mapping(n));
  const result=(status,message,value=null,extra={})=>({status,message,value,...extra});
  function parseArgs(input,expected){
    if(typeof input!=="string"||input.length>2048)return result("invalid-input","Use a semicolon-separated argument list of at most 2,048 characters");
    const args=input.split(";").map(t=>t.trim());
    if(args.length!==expected)return result("invalid-input","Expected "+expected+" arguments; received "+args.length);
    const values=[];
    for(let i=0;i<args.length;i++){
      const token=args[i],upper=token.toUpperCase(),label="Argument "+(i+1);
      if(!token||upper==="EMPTY")return result("invalid-input",label+": empty input is rejected by this browser playground; the recorded Excel survey may coerce an empty cell to zero.");
      if(["NAN","PINF","NINF","INFINITY","+INFINITY","-INFINITY","INF","+INF","-INF"].includes(upper))return result("nonfinite-input",label+": nonfinite input rejected; the tokens denote a VBA-only numerical probe, not ordinary worksheet literals.");
      if(!numeric.test(token))return result("invalid-input",label+": not a numeric literal. Browser does not evaluate formulas or coerce text.");
      const value=Number(token);
      if(!Number.isFinite(value))return result("nonfinite-input",label+": decimal literal exceeds binary64 range.");
      if(value===0&&/[1-9]/.test(token.split(/[eE]/)[0]))return result("input-underflow",label+": nonzero decimal literal rounds to zero before calculation.");
      values.push(value);
    }
    return {status:"parsed",values};
  }
  function evaluate(name,input){
    const map=mapping(name);
    if(!map)return result("unmapped","No equivalent browser operation mapped for this public VBA function. The recorded survey remains available.");
    const {d,op,scalar}=map;
    const parsed=parseArgs(input,d.params.length+(scalar?1:0));
    if(parsed.status!=="parsed")return parsed;
    const x=scalar?parsed.values[0]:undefined,a=scalar?parsed.values.slice(1):parsed.values;
    try{
      engine.validate(d.id,a,["quantile","isf"].includes(op)?undefined:x,["quantile","isf"].includes(op)?x:undefined);
    }catch(error){return result("validation-rejected","Browser validation: "+error.message+". The preview domain may be narrower than VBA's.");}
    try{
      if(["mean","variance","stdDev"].includes(op)){
        const value=discrete.moments(d.id,a)[op];
        return Number.isFinite(value)?result("finite","Browser closed-form moment.",value):result("nonfinite-result","Moment is not finite in binary64.");
      }
      if(op==="logpmf"){
        if(Math.abs(x)>1e6)return result("preview-limit","Direct browser log-PMF is limited to integer thresholds within ±1e6.");
        const l=discrete.logMass(d.id,a,x);
        return l===-Infinity?result("exact-log-zero","Mathematical log of an exact zero mass is −∞; a worksheet may return an error instead.",null,{display:"−∞"}):result("finite","Direct logarithmic mass; no logarithm of an underflowed PMF.",l);
      }
      if(op==="quantile"||op==="isf"){
        const upper=op==="isf",q=engine.quantile(d.id,a,x,upper);
        if(!Number.isFinite(q))return result("nonfinite-result","Inverse threshold is not representable.");
        if(d.kind==="discrete"){
          if(Math.abs(q)>1e6)return result("preview-limit","Inverse produced a threshold outside the diagnostic bracket window (±1e6).",q);
          const bracket=discrete.quantile(d.id,a,x,upper);
          return result(bracket.state==="Unresolved numerical bracket"?"unresolved-inverse":bracket.state==="At or near a probability jump"?"probability-jump":"finite",bracket.state+". Inspect adjacent probabilities; the quantile need not achieve the target exactly.",q,{target:bracket.small,attained:bracket.after,before:bracket.before});
        }
        let v;
        try{v=engine.evaluate(d.id,a,q);}catch(error){return result("unresolved-inverse","Inverse threshold exists but attained tail is outside preview evaluation: "+error.message,q);}
        const right=upper?x<=.5:x>=.5,small=x<=.5?x:1-x,attained=right?v.survival:v.cdf;
        return result(Math.abs(attained-small)>1e-6*small?"unresolved-inverse":"finite","Smaller-tail round-trip comparison; this is not an independent accuracy certificate.",q,{target:small,attained});
      }
      const v=engine.evaluate(d.id,a,x),value=v[op];
      if(op==="density"){
        if(value===Infinity)return result("singular-density","Mathematical boundary density may be infinite; no finite worksheet value is implied.",null,{display:"∞"});
        if(!Number.isFinite(value))return result("nonfinite-result","Browser density or mass is not finite.");
        if(d.kind==="discrete"&&Math.abs(x)<=1e6){
          const l=discrete.logMass(d.id,a,x);
          if(l===-Infinity)return result("exact-zero","Count lies outside mathematical support.",0,{log:l});
          if(value===0)return result("underflow","Positive log mass but rounded PMF is zero; inspect direct log-PMF.",0,{log:l});
          if(value<2**-1022)return result("subnormal","Positive subnormal probability mass.",value,{log:l});
        }
        if(value===0)return result("zero-unclassified","Zero may be a support or boundary value or numerical underflow; no independent classification is asserted.",0);
        return result(value<2**-1022?"subnormal":"finite","Browser density or mass; no VBA result inferred.",value);
      }
      // Preserve direct numerical value even if the separate log route is unavailable.
      if(!Number.isFinite(value))return result("nonfinite-result","Browser probability is not finite.");
      try{
        const t=tails.analyze(d.id,a,x,op==="survival"?"upper":"lower");
        const descriptions={"exact-zero":"Exact mathematical support zero","underflow":"Positive mathematical tail underflowed to zero","subnormal":"Subnormal binary64 tail","cancellation":"Complement subtraction loses the tail","precision-loss":"Complement subtraction loses precision","resolved":"Direct probability resolved in browser","unexpected-zero":"Direct zero inconsistent with the log path","log-unavailable":"Independent log value unavailable"};
        return result(t.status==="resolved"?"finite":t.status,descriptions[t.status]+". Diagnostic compares browser paths, not a certified reference.",value,{log:t.log,complement:t.naive,relative:t.relative});
      }catch(error){return result(value===0?"zero-unclassified":"log-unavailable","Direct browser result; log diagnostic unavailable: "+error.message,value);}
    }catch(error){return result(error instanceof RangeError?"preview-limit":"calculation-failed","Browser calculation stopped: "+error.message);}
  }
  function filter({name="all",kind="all",outcome="all",query=""}={}){
    const q=String(query).trim().toLowerCase();
    return rows.filter(r=>(name==="all"||name===r.name)&&(kind==="all"||kind===r.kind)&&(outcome==="all"||outcome===r.outcome)&&(!q||[r.id,r.name,r.argument,r.args,r.raw].some(s=>s.toLowerCase().includes(q))));
  }
  function baseline(name){return valid.get(name)||null;}
  const examples=[
    {label:"Cancellation: Normal survival at z=9",name:"K_STATS_NormalStandard_Survival",input:"9"},
    {label:"Underflow: Normal survival at z=40",name:"K_STATS_NormalStandard_Survival",input:"40"},
    {label:"Invalid standard deviation",name:"K_STATS_Normal_Cumulative",input:"1;0;0"},
    {label:"Empty input is not a browser number",name:"K_STATS_NormalStandard_Cumulative",input:"EMPTY"},
    {label:"Fractional count in the strict browser engine",name:"K_STATS_Binomial_Cumulative",input:"2.5;10;0.3"},
    {label:"Log mass after underflow",name:"K_STATS_Binomial_LogPMF",input:"2000;2000;0.5"},
    {label:"Beta inverse rounds to boundary",name:"K_STATS_Beta_InverseCumulative",input:"0.999999999999;100;0.25"},
    {label:"Discrete quantile near a jump",name:"K_STATS_Binomial_InverseCumulative",input:"0.5;1;0.5"}
  ];
  return {rows,counts,replayable,mapping,observation,evaluate,filter,baseline,examples};
}
const ProbabilityLabDiagnostics=buildDiagnostics(typeof module !== 'undefined' && module.exports ? require('./engine.js') : ProbabilityLabEngine,typeof module !== 'undefined' && module.exports ? require('./discrete.js') : ProbabilityLabDiscrete,typeof module !== 'undefined' && module.exports ? require('./tails.js') : ProbabilityLabTails,typeof module !== 'undefined' && module.exports ? require('./diagnostics-data.js') : ProbabilityLabDiagnosticData);
if (typeof module !== 'undefined' && module.exports) module.exports=ProbabilityLabDiagnostics;
