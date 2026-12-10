'use strict';
const reg=require('../register.js');
const models={engine:require('../engine.js'),parameters:require('../parameters.js'),discrete:require('../discrete.js'),risk:require('../risk.js'),validation:require('../validation.js')};
function runRegisterTests(reg,models){
  "use strict";
  let count=0;const assert=(ok,label)=>{if(!ok)throw Error(label);count++;};
  const rejects=(fn,label)=>{let rejected=false;try{fn();}catch(e){if(e instanceof RangeError)rejected=true;else throw e;}assert(rejected,label);};
  const when="2026-12-10T12:00:00.000Z",uuid=i=>"12345678-1234-4234-8234-"+String(i).padStart(12,"0");
  const create=(m,x,i)=>reg.create(m,x,uuid(i),when);
  const preset=models.parameters.preset("normal"),d=models.discrete.preset("binomial");
  const cases=[
    ["explorer",{family:"normal-standard",params:[],x:9,p:.99,upper:false,operation:"survival",log:true}],
    ["parameters",{family:"normal",scenarios:preset.scenarios,x:preset.x,p:preset.p,upper:false,operation:"density",log:false,window:null,sweepIndex:1,sweepRange:[.5,2],sweepMeasure:"survival"}],
    ["tail-scan",{family:"normal-standard",params:[],side:"upper",start:0,end:45,count:41,spacing:"linear"}],
    ["tail-inverse",{family:"normal-standard",params:[],exponent:-400}],
    ["discrete",{family:"binomial",params:d.params,x:d.x,p:d.p,upper:false,interval:d.interval,window:null}],
    ["risk",{application:"credit",params:[100,.02,100000,.45,.99]}],
    ["diagnostics",{name:"K_STATS_NormalStandard_Survival",arguments:"40"}],
    ["comparison",{caseId:"map-ex002",tolerance:1e-12}],
    ["validation",{contractId:models.validation.filter({})[0].id}]
  ];
  assert(reg.modules.length===9,"nine experiment types");
  assert(reg.revision.split(".").length===13&&reg.revision.split(".").every(x=>/^[a-f0-9]{40}$/.test(x)),"replay source identities");
  const runs=cases.map(([m,x],i)=>create(m,x,i+1));
  for(const a of runs){
    assert(a.origin==="local"&&a.revision===reg.revision,"local provenance "+a.module);
    assert(reg.replay(a).exact&&reg.replay(a).sameRevision,"same-version replay "+a.module);
    assert(JSON.stringify(reg.record(a))===JSON.stringify(a),"canonical record "+a.module);
    assert(Object.values(a.output.metrics).every(v=>v===null||typeof v==="number"&&Number.isFinite(v)||v==="+Infinity"||v==="-Infinity"),"finite or explicit sentinel "+a.module);
  }
  assert(runs[0].output.metrics.survival>0&&runs[0].output.metrics.cdf===1,"direct tail retained");
  assert(runs[2].output.metrics.underflow>0,"scan underflow");
  assert(runs[3].output.metrics.q===0&&runs[3].output.metrics.extended>0,"extended inverse");
  assert(runs[4].output.metrics.quantile===6,"count quantile");
  assert(runs[5].output.metrics.VaR===270000&&runs[5].output.metrics.ES>270000,"credit summary");
  assert(runs[6].output.status==="underflow"&&runs[6].output.metrics.value===0,"diagnostic retained");
  assert(runs[7].output.metrics.excel===0&&runs[7].output.metrics.vba>0,"recorded evidence distinction");
  for(const app of ["market","credit","operational","model"]){
    const a=create("risk",{application:app,params:models.risk.preset(app).params},20);
    assert(reg.replay(a).exact,"risk replay "+app);
  }
  for(const d of models.engine.definitions){
    const a=create("explorer",{family:d.id,params:d.params.map(p=>p.initial),x:d.x,p:.95,upper:false,operation:"cdf",log:false},21);
    assert(reg.replay(a).exact,"explorer all families "+d.id);
  }
  for(const d of models.discrete.families){
    const p=models.discrete.preset(d.id);
    const a=create("discrete",{family:d.id,params:p.params,x:p.x,p:p.p,upper:false,interval:p.interval,window:null},22);
    assert(reg.replay(a).exact,"discrete all families "+d.id);
  }
  const exact=create("diagnostics",{name:"K_STATS_Binomial_LogPMF",arguments:"11;10;0.3"},23);
  assert(exact.output.metrics.value==="-Infinity"&&reg.replay(exact).exact,"explicit log zero round trip");
  const invalid=create("diagnostics",{name:"K_STATS_NormalStandard_Cumulative",arguments:"TEXT"},24);
  assert(invalid.output.status==="invalid-input"&&reg.replay(invalid).exact,"intentional invalid probe retained");
  rejects(()=>create("diagnostics",{name:"K_STATS_NormalStandard_Cumulative",arguments:"confidential data"},25),"arbitrary text rejected");
  const encoded=reg.encode(runs);
  assert(JSON.stringify(reg.decode(encoded))===JSON.stringify(runs),"lossless export and local reload");
  const imported=reg.decode(encoded,true);
  assert(imported.every(r=>r.origin==="imported")&&imported.every(r=>reg.replay(r).exact),"import claims marked untrusted");
  const m=reg.merge(runs,imported);assert(m.added===0&&m.skipped===runs.length&&m.runs.length===runs.length,"identical duplicate import");
  const changed=JSON.parse(encoded);changed.runs[0].output.metrics.survival=0;
  const forged=reg.decode(JSON.stringify(changed),true)[0];assert(!reg.replay(forged).exact,"tampered claim exposed by replay");
  rejects(()=>reg.merge(runs,[forged]),"conflicting duplicate rejected");
  const old=reg.record({...runs[0],revision:"a".repeat(40)+"."+"b".repeat(40)});
  assert(reg.replay(old).exact&&!reg.replay(old).sameRevision,"different revision disclosed even if results match");
  const b=create("explorer",{...cases[0][1],x:8},26),diff=reg.compare(runs[0],b);
  assert(!diff.sameInputs&&diff.sameRevision&&diff.rows.some(r=>!r.equal),"compare separate inputs");
  rejects(()=>reg.compare(runs[0],runs[1]),"cross-module comparison rejected");
  assert(reg.merge(runs,[{...b,origin:"imported"}]).added===1,"unique import");
  for(const text of ["{","null","[]",'{"format":"wrong","runs":[]}'," ".repeat(reg.MAX_BYTES+1)])rejects(()=>reg.decode(text,true),"malformed import");
  const invalidRecords=[
    {...runs[0],id:"<script>"},
    {...runs[0],createdAt:"2026-02-31T12:00:00.000Z"},
    {...runs[0],revision:"not-a-sha"},
    {...runs[0],origin:"trusted"},
    {...runs[0],module:"__proto__"},
    {...runs[0],extra:"unexpected"},
    {...runs[0],inputs:{...runs[0].inputs,family:"unknown"}},
    {...runs[0],inputs:{...runs[0].inputs,x:"9"}},
    {...runs[0],inputs:{...runs[0].inputs,params:[1]}},
    {...runs[0],output:{...runs[0].output,status:"<img>"}},
    {...runs[0],output:{...runs[0].output,metrics:{...runs[0].output.metrics,survival:"arbitrary"}}}
  ];
  for(const a of invalidRecords)rejects(()=>reg.decode(JSON.stringify({format:reg.FORMAT,runs:[a]}),true),"strict record schema");
  rejects(()=>reg.decode('{"format":"probability-lab-runs/v1","runs":[],"__proto__":{"bad":1}}',true),"prototype property rejected");
  rejects(()=>reg.encode([runs[0],runs[0]]),"duplicate ID in register");
  rejects(()=>reg.encode(Array.from({length:101},(_,i)=>({...runs[0],id:uuid(100+i)}))),"bounded register");
  const full=Array.from({length:100},(_,i)=>({...runs[0],id:uuid(100+i)}));
  assert(reg.decode(reg.encode(full)).length===100,"100-run boundary");
  rejects(()=>reg.merge(full,[b]),"atomic capacity rejection");
  rejects(()=>create("explorer",{...cases[0][1],p:1},27),"invalid calculation not saved");
  rejects(()=>create("tail-scan",{...cases[2][1],count:1000},28),"bounded scan calculation");
  rejects(()=>create("comparison",{caseId:"map-ex999",tolerance:1e-12},29),"unavailable source case");
  return count;
}
console.log('PASS: '+runRegisterTests(reg,models)+' run-register checks');
