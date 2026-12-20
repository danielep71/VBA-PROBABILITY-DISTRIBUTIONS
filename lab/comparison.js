/* Probability Lab source-bound evidence comparison — MPL-2.0. */
function buildEvidenceComparison(engine,snapshot){
  "use strict";
  const decimalPattern=/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/;
  // Exact base-10 arithmetic on stored decimal references and binary64 values.
  // This avoids falsely reporting zero error when both values round to the same Double.
  function normalize(c,e){
    if(c===0n)return {c:0n,e:0};
    while(c%10n===0n){c/=10n;e++;}
    return {c,e};
  }
  function decimal(s){
    if(typeof s!=="string"||!decimalPattern.test(s))throw new RangeError("Invalid decimal");
    const [significand,power="0"]=s.toLowerCase().split("e");
    const sign=significand.startsWith("-")?-1n:1n,parts=significand.replace(/^[+-]/,"").split(".");
    const e=Number(power)-(parts[1]?.length||0);
    if(!Number.isSafeInteger(e)||Math.abs(e)>5000)throw new RangeError("Decimal exponent outside evidence range");
    return normalize(sign*BigInt(parts.join("")),e);
  }
  function add(a,b){
    const e=Math.min(a.e,b.e);
    return normalize(a.c*10n**BigInt(a.e-e)+b.c*10n**BigInt(b.e-e),e);
  }
  function subtract(a,b){return add(a,{c:-b.c,e:b.e});}
  const abs=a=>({c:a.c<0n?-a.c:a.c,e:a.e});
  const asNumber=a=>Number(a.c.toString()+"e"+a.e);
  function fromBits(hex){
    if(!/^[a-fA-F0-9]{16}$/.test(hex))throw new RangeError("Invalid binary64 observation");
    const bits=BigInt("0x"+hex),sign=bits>>63n?-1n:1n,exponent=Number((bits>>52n)&2047n),fraction=bits&((1n<<52n)-1n);
    if(exponent===2047)throw new RangeError("Nonfinite observation");
    const mantissa=sign*(fraction+(exponent?1n<<52n:0n)),e=exponent?exponent-1023-52:-1074;
    return e>=0?normalize(mantissa<<BigInt(e),0):normalize(mantissa*5n**BigInt(-e),e);
  }
  function doubleBits(v){
    if(!Number.isFinite(v))throw new RangeError("Nonfinite browser output");
    const buffer=new ArrayBuffer(8),view=new DataView(buffer);
    view.setFloat64(0,v,false);
    return view.getBigUint64(0,false).toString(16).padStart(16,"0");
  }
  function ratio(a,b){
    if(b.c===0n)return null;if(a.c===0n)return 0;
    const x=abs(a).c.toString(),y=abs(b).c.toString();
    const nx=Number(x.slice(0,16))/10**(Math.min(16,x.length)-1);
    const ny=Number(y.slice(0,16))/10**(Math.min(16,y.length)-1);
    const n=(nx/ny)*10**(x.length-y.length+a.e-b.e);
    return Number.isFinite(n)?n:null;
  }
  function error(value,reference){
    if(value===null)return {absolute:null,relative:null};
    const ref=decimal(reference),difference=abs(subtract(fromBits(doubleBits(value)),ref));
    const a=asNumber(difference),r=ratio(difference,ref);
    return {absolute:Number.isFinite(a)?a:null,relative:r};
  }
  function observation(raw,source){
    if(raw==="NONE")return {status:"not included",value:null};
    if(raw==="ERROR")return {status:"recorded error",value:null};
    if(raw==="")return {status:"not recorded",value:null};
    try{
      const value=source==="map"?asNumber(fromBits(raw)):asNumber(raw.split(";").map(decimal).reduce(add,{c:0n,e:0}));
      return Number.isFinite(value)?{status:"recorded",value}:{status:"unavailable",value:null};
    }catch{return {status:"unavailable",value:null};}
  }
  const operations={Density:"density",PMF:"density",Cumulative:"cdf",Survival:"survival",InverseCumulative:"quantile",InverseSurvival:"isf",LogPMF:"logpmf"};
  const familyByApi=new Map(engine.definitions.map(d=>[d.api,d]));
  const FAMILY_RE=/K_STATS_([A-Za-z]+)_/;
  function identify(row){const m=row.vba.match(FAMILY_RE);return m?familyByApi.get(m[1])||null:null;}
  function parse(row){
    const m=/^K_STATS_([A-Za-z]+)_([A-Za-z]+)\(([^()]*)\)$/.exec(row.vba);
    if(!m)return null;
    const d=familyByApi.get(m[1]),operation=operations[m[2]];
    if(!d||!operation)return null;
    const args=m[3].split(",").map(x=>x.trim());
    if(args.length!==d.params.length+1)return null;
    const numbers=args.map(x=>decimalPattern.test(x)?Number(x):x==="1-0.05"?1-.05:NaN);
    if(numbers.some(x=>!Number.isFinite(x)))return null;
    return {id:d.id,kind:d.kind,operation,x:numbers[0],params:numbers.slice(1)};
  }
  function pythonCall(parsed){
    if(!parsed)return null;
    const {id,kind,operation,x,params:a}=parsed;
    const method={density:kind==="discrete"?"pmf":"pdf",cdf:"cdf",survival:"sf",quantile:"ppf",isf:"isf",logpmf:"logpmf"}[operation];
    const n=x=>String(x);
    let family,params=[],arg=n(x),suffix="";
    switch(id){
      case "normal-standard":family="norm";break;
      case "normal":family="norm";params=["loc="+n(a[0]),"scale="+n(a[1])];break;
      case "lognormal":family="lognorm";params=[n(a[1]),"scale=np.exp("+n(a[0])+")"];break;
      case "student-t":family="t";params=[n(a[0])];break;
      case "chi-square":family="chi2";params=[n(a[0])];break;
      case "f":family="f";params=a.map(n);break;
      case "gamma":family="gamma";params=[n(a[0]),"scale="+n(a[1])];break;
      case "beta":family="beta";params=a.map(n);break;
      case "exponential":family="expon";params=["scale=1/"+n(a[0])];break;
      case "weibull":family="weibull_min";params=[n(a[0]),"scale="+n(a[1])];break;
      case "uniform":family="uniform";params=["loc="+n(a[0]),"scale=("+n(a[1])+" - ("+n(a[0])+"))"];break;
      case "binomial":family="binom";params=a.map(n);break;
      case "poisson":family="poisson";params=a.map(n);break;
      case "geometric":family="geom";params=a.map(n);if(["quantile","isf"].includes(operation))suffix=" - 1";else arg="("+arg+" + 1)";break;
      case "negative-binomial":family="nbinom";params=a.map(n);break;
      case "hypergeometric":family="hypergeom";params=[n(a[2]),n(a[1]),n(a[0])];break;
      case "discrete-uniform":family="randint";params=[n(a[0]),"("+n(a[1])+" + 1)"];break;
      default:return null;
    }
    return "stats."+family+"."+method+"("+[arg,...params].join(", ")+")"+suffix;
  }
  function browser(row,parsed){
    if(row.kind==="edge")return {status:"deliberate error probe; not replayed",value:null};
    if(!parsed||parsed.operation==="logpmf")return {status:"expression not mapped in browser",value:null};
    const {id,params,x,operation}=parsed;
    try{
      const value=operation==="quantile"||operation==="isf"?engine.quantile(id,params,x,operation==="isf"):engine.evaluate(id,params,x)[operation];
      return Number.isFinite(value)?{status:"live browser",value}:{status:"nonfinite browser result",value:null};
    }catch(e){return {status:"outside browser preview: "+e.message,value:null};}
  }
  function decorate(row){
    const parsed=parse(row),d=identify(row);
    const excel=observation(row.observedExcel,row.source),vba=observation(row.observedVba,row.source),live=browser(row,parsed);
    return {...row,family:d?d.id:"other",familyLabel:d?d.name:"Other expression",operation:parsed?parsed.operation:"expression",python:pythonCall(parsed),
      excelResult:{...excel,...error(excel.value,row.reference)},vbaResult:{...vba,...error(vba.value,row.reference)},browserResult:{...live,...error(live.value,row.reference)}};
  }
  const rows=snapshot.rows.map(decorate);
  function discrepancy(row,tolerance=1e-12){
    if(!Number.isFinite(tolerance)||tolerance<=0)throw new RangeError("Invalid comparison threshold");
    return [row.excelResult,row.vbaResult,row.browserResult].some(x=>x.value!==null&&(x.relative!==null?x.relative>tolerance:x.absolute!==null&&decimal(row.reference).c===0n&&x.absolute>tolerance));
  }
  function filter(options={}){
    const {source="all",family="all",kind="all",query="",mode="all",tolerance=1e-12}=options;
    const q=query.trim().toLowerCase();
    return rows.filter(r=>(source==="all"||r.source===source)&&(family==="all"||r.family===family)&&(kind==="all"||r.kind===kind)&&
      (!q||[r.id,r.label,r.excel,r.vba,r.familyLabel,r.note].some(x=>x.toLowerCase().includes(q)))&&
      (mode==="all"||mode==="difference"&&discrepancy(r,tolerance)||mode==="unavailable"&&[r.excelResult,r.vbaResult,r.browserResult].some(x=>x.value===null)));
  }
  return {rows,filter,discrepancy,observation,error,parse,pythonCall};
}
const ProbabilityLabComparison=buildEvidenceComparison(typeof module !== 'undefined' && module.exports ? require('./engine.js') : ProbabilityLabEngine, typeof module !== 'undefined' && module.exports ? require('./comparison-data.js') : ProbabilityLabComparisonData);
if (typeof module !== 'undefined' && module.exports) module.exports=ProbabilityLabComparison;
