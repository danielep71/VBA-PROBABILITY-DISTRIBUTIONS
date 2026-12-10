'use strict';
// MPL-2.0. Deterministic public-safe projection of existing assurance evidence.
const paths=[
  "benchmark/excel_regression_record.json",
  "benchmark/observation_manifest.json",
  "benchmark/holdout/holdout_manifest.json",
  "benchmark/accuracy_summary.md",
  "benchmark/holdout/holdout_summary.md",
  "benchmark/accuracy_contracts.csv",
  "benchmark/accuracy_guarantees.csv",
  "benchmark/numerical_limitations.csv",
  "benchmark/release_readiness.json",
  "docs/PUBLIC_API.txt",
  "VERSION"
];
function buildValidationSnapshot(inputs,sourceBlobs){
  "use strict";
  const P={record:"benchmark/excel_regression_record.json",mainManifest:"benchmark/observation_manifest.json",holdManifest:"benchmark/holdout/holdout_manifest.json",mainSummary:"benchmark/accuracy_summary.md",holdSummary:"benchmark/holdout/holdout_summary.md",contracts:"benchmark/accuracy_contracts.csv",guarantees:"benchmark/accuracy_guarantees.csv",limitations:"benchmark/numerical_limitations.csv",readiness:"benchmark/release_readiness.json",api:"docs/PUBLIC_API.txt",version:"VERSION"};
  const need=(condition,message)=>{if(!condition)throw Error(message);};
  const get=path=>{need(typeof inputs[path]==="string"&&inputs[path].length>0,"Missing input "+path);return inputs[path].replace(/\r\n/g,"\n");};
  const json=path=>JSON.parse(get(path));
  function csv(path){
    const text=get(path);let row=[],cell="",quoted=false,closed=false,rows=[];
    for(let i=0;i<text.length;i++){
      const c=text[i];
      if(quoted){if(c==='"'&&text[i+1]==='"'){cell+='"';i++;}else if(c==='"'){quoted=false;closed=true;}else cell+=c;continue;}
      if(c==='"'&&!cell&&!closed){quoted=true;continue;}
      if(c===","||c==="\n"){row.push(cell);cell="";closed=false;if(c==="\n"){rows.push(row);row=[];}continue;}
      need(!closed,"Unexpected character after quoted CSV field in "+path);cell+=c;
    }
    need(!quoted,"Unclosed CSV field in "+path);
    if(row.length||cell)rows.push([...row,cell]);
    const header=rows.shift();
    need(header?.length&&new Set(header).size===header.length,"Malformed CSV header "+path);
    return rows.filter(r=>r.some(Boolean)).map(r=>{need(r.length===header.length,"CSV width mismatch "+path);return Object.fromEntries(header.map((h,i)=>[h,r[i]]));});
  }
  function table(text,header,width){
    const lines=text.split("\n"),where=lines.reduce((a,l,i)=>l===header?[...a,i]:a,[]);
    need(where.length===1,"Missing or duplicate generated table: "+header);
    const rows=[];
    for(let i=where[0]+2;i<lines.length&&lines[i].startsWith("|");i++){
      const cells=lines[i].slice(1,-1).split("|").map(x=>x.trim());
      need(cells.length===width,"Unexpected table width: "+cells[0]);rows.push(cells);
    }
    need(rows.length>0,"Empty generated table");return rows;
  }
  const mainText=get(P.mainSummary),holdText=get(P.holdSummary),rec=json(P.record),mm=json(P.mainManifest),hm=json(P.holdManifest),ready=json(P.readiness);
  const registry=csv(P.contracts),tiers=csv(P.guarantees),limits=csv(P.limitations);
  function keyed(rows,key){
    const map=new Map();for(const r of rows){need(r[key]&&!map.has(r[key]),"Missing/duplicate "+key+": "+r[key]);map.set(r[key],r);}return map;
  }
  const contracts=keyed(registry,"contract_id"),guarantees=keyed(tiers,"contract_id");
  need(contracts.size===guarantees.size&&registry.every(r=>guarantees.has(r.contract_id)),"Guarantee inventory differs from registry");
  const validNumber=s=>s!==""&&Number.isFinite(Number(s))&&Number(s)>=0;
  const equivalent=(a,b)=>a===""||b===""?a===b:validNumber(a)&&validNumber(b)&&Number(a)===Number(b);
  const mainRows=table(mainText,"| Contract | Measure | Metric | Guarantee | Measured target | Worst error | Points | Verdict |",8);
  const holdRows=table(holdText,"| Contract | Metric | Guarantee | Measured target | Holdout worst | Points | Margin | Target | Provenance | Verdict |",10);
  const states=["CHARACTERIZATION ONLY","KNOWN LIMITATION","PENDING","FAIL","PASS"];
  const main=new Map(),holdout=new Map();
  function thresholdCheck(id,guarantee,target,metric){
    const r=contracts.get(id),t=guarantees.get(id);
    need(r&&t,"Unregistered contract "+id);
    need(r.metric===metric&&equivalent(guarantee,t.guarantee)&&equivalent(target,t.measured_target)&&equivalent(target,r.threshold),"Threshold or metric mismatch "+id);
    return r;
  }
  for(const [id,measure,metric,g,t,worst,points,rawVerdict] of mainRows){
    const r=thresholdCheck(id,g,t,metric),verdict=states.find(s=>rawVerdict.includes(s));
    need(!main.has(id)&&verdict&&r.measure===measure,"Invalid main row "+id);
    need(["active","characterization_only"].includes(r.status),"Unknown registry status "+id);
    need((r.status==="characterization_only")===(verdict==="CHARACTERIZATION ONLY"),"Registry/summary status mismatch "+id);
    main.set(id,{verdict,targetMissed:rawVerdict.includes("target missed"),worst,points,rawVerdict});
  }
  need(main.size===contracts.size&&registry.every(r=>main.has(r.contract_id)),"Main summary does not cover registry");
  for(const [id,metric,g,t,worst,points,margin,target,provenance,verdict] of holdRows){
    thresholdCheck(id,g,t,metric);
    need(!holdout.has(id)&&["PASS","FAIL","INCOMPLETE","NO OBS"].includes(verdict),"Invalid holdout row "+id);
    holdout.set(id,{verdict,worst,points,margin,target,provenance});
  }
  const rows=[...contracts.values()].map(r=>{
    const t=guarantees.get(r.contract_id);
    return {id:r.contract_id,family:r.function.split("_")[0],function:r.function,regime:r.regime,measure:r.measure,metric:r.metric,status:r.status,guarantee:t.guarantee,target:t.measured_target,basis:t.basis,domain:r.domain,provenance:r.provenance,evidence:r.evidence,notes:r.notes,main:main.get(r.contract_id),holdout:holdout.get(r.contract_id)||null};
  }).sort((a,b)=>a.id<b.id?-1:a.id>b.id?1:0);
  function tally(rows,field,states){
    return Object.fromEntries(states.map(s=>[s,rows.filter(r=>r[field]?.verdict===s).length]));
  }
  const mainTally=tally(rows,"main",states),holdTally=tally(rows,"holdout",["PASS","FAIL","INCOMPLETE","NO OBS"]);
  const missed=rows.filter(r=>r.main.targetMissed);
  need(missed.every(r=>r.main.verdict==="PASS"),"Target miss must be a passing guarantee");
  const mt=mainText.match(/^> \*\*Measured target\*\* — (\d+) passing contract\(s\) exceed their measured target \(reported, not gating\)\.$/m);
  need(mt&&Number(mt[1])===missed.length,"Main measured-target tally differs");
  const vt=mainText.match(/^> \*\*Verdict tally\*\* — FAIL: (\d+), KNOWN LIMITATION: (\d+), CHARACTERIZATION ONLY: (\d+), PENDING: (\d+)\.$/m);
  need(vt&&["FAIL","KNOWN LIMITATION","CHARACTERIZATION ONLY","PENDING"].every((s,i)=>mainTally[s]===Number(vt[i+1])),"Main verdict tally differs");
  const ht=holdText.match(/^> (\d+) pass, (\d+) fail(?:, (\d+) incomplete)? across (\d+) contract\(s\) present in the holdout\..*?(\d+) contract\(s\) exceed their measured target/m);
  const holdMisses=holdRows.filter(r=>r[7]==="missed").length;
  need(ht&&holdTally.PASS===Number(ht[1])&&holdTally.FAIL===Number(ht[2])&&holdTally.INCOMPLETE===Number(ht[3]||0)&&holdRows.length===Number(ht[4])&&holdMisses===Number(ht[5]),"Holdout verdict or target tally differs");
  function field(re,name){const m=mainText.match(re);need(m,"Missing coverage field "+name);return Number(m[1].replaceAll(",",""));}
  const coverage={mode:mainText.match(/^- mode: `([^`]+)`$/m)?.[1],total:field(/^- total grid rows: ([0-9,]+)$/m,"total"),main:field(/^- main-grid rows: ([0-9,]+)$/m,"main"),claimed:field(/^- claimed main-grid rows: ([0-9,]+)$/m,"claimed"),exempt:field(/^- explicitly exempt main-grid rows: ([0-9,]+)$/m,"exempt"),missing:field(/^- missing main-grid dispositions: ([0-9,]+)$/m,"missing")};
  need(["strict","transition"].includes(coverage.mode)&&coverage.claimed+coverage.exempt+coverage.missing===coverage.main&&coverage.main<=coverage.total,"Invalid coverage tally");
  function checks(text){
    return table(text,"| Check | Evaluated | Violations | Notes |",4).map(([name,n,v,note])=>{
      need(/^\d+$/.test(n)&&/^\d+$/.test(v)&&Number(v)<=Number(n),"Invalid always-gating check "+name);
      return {name,evaluated:Number(n),violations:Number(v),note};
    });
  }
  const mainChecks=checks(mainText),holdChecks=checks(holdText);
  const gMain="benchmark/probability_accuracy_grid.csv",gHold="benchmark/holdout/holdout_grid.csv";
  const sha=x=>typeof x==="string"&&/^sha256:[a-f0-9]{64}$/.test(x);
  function manifest(m,grid){
    need(/^[a-f0-9]{7,40}$/.test(m.commit_sha)&&!Number.isNaN(Date.parse(m.generated_utc))&&sha(m.observation_grid_sha256)&&sha(m.contract_registry_sha256)&&m.source_binding&&Object.values(m.source_binding).every(sha),"Malformed manifest "+grid);
    const e=rec.grids[grid];
    need(e&&typeof e.exported==="boolean","Missing retained grid record "+grid);
    const certified=e.exported&&e.sha256===m.observation_grid_sha256;
    return {commit:m.commit_sha,exportedAt:m.generated_utc,gridSha256:m.observation_grid_sha256,registrySha256:m.contract_registry_sha256,sourceCount:Object.keys(m.source_binding).length,environment:{version:m.environment.excel_version,build:m.environment.excel_build,bitness:m.environment.office_bitness},retainedExport:certified?"certified":e.exported?"digest differs":"not exported",recordedRows:e.exported?e.row_count:null,recordedExportAt:e.exported?e.exported_utc:null};
  }
  const mainManifest=manifest(mm,gMain),holdManifest=manifest(hm,gHold);
  need(mm.contract_registry_sha256===hm.contract_registry_sha256,"Registry binding differs");
  need(mainText.includes("- source commit: `"+mm.commit_sha+"`"),"Summary and manifest commit differ");
  need(Number.isSafeInteger(hm.observation_row_count)&&hm.observation_row_count>0,"Invalid holdout count");
  need(!rec.grids[gMain].exported||mainManifest.retainedExport!=="certified"||mainManifest.recordedRows===coverage.total,"Main grid row count differs");
  need(!rec.grids[gHold].exported||holdManifest.retainedExport!=="certified"||holdManifest.recordedRows===hm.observation_row_count,"Holdout row count differs");
  const h=rec.harness,workflow=rec.runner.workflow,env=rec.environment;
  need(/^[a-f0-9]{40}$/.test(rec.candidate_sha)&&!Number.isNaN(Date.parse(rec.finished_at))&&Number.isSafeInteger(workflow.run_id)&&Number.isSafeInteger(h.assertions)&&Number.isSafeInteger(h.passed)&&Number.isSafeInteger(h.failed)&&h.passed+h.failed===h.assertions,"Malformed retained Excel record");
  const stages=Object.entries(rec.stages).map(([name,v])=>({name,status:v.status}));
  need(stages.length>0&&stages.every(s=>["PASS","FAIL","NOT_RUN"].includes(s.status)),"Invalid regression stages");
  const apiNames=get(P.api).split("\n").filter(l=>l.trim()&&!l.startsWith("#")).map(l=>l.split("\t")[2]);
  need(apiNames.every(n=>/^K_STATS_[A-Za-z0-9_]+$/.test(n||""))&&new Set(apiNames).size===apiNames.length,"Invalid API inventory");
  const version=get(P.version).trim();
  need(/^\d+\.\d+\.\d+$/.test(version)&&/^v\d+\.\d+\.\d+$/.test(ready.release)&&typeof ready.certified==="boolean","Invalid release record");
  const blockers=ready.blockers.map(b=>({issue:b.issue,class:b.class,gate:b.gate,status:b.status,summary:b.summary}));
  need(new Set(blockers.map(b=>b.issue)).size===blockers.length&&blockers.every(b=>["open","resolved"].includes(b.status)),"Malformed blocker register");
  need(limits.every(l=>l.limitation_id&&l.status)&&new Set(limits.map(l=>l.limitation_id)).size===limits.length,"Malformed limitations");
  const blobs=Object.fromEntries(Object.values(P).map(path=>{need(/^[a-f0-9]{40}$/.test(sourceBlobs[path]||""),"Missing Git blob identity "+path);return [path,sourceBlobs[path]];}));
  // This is the generated README evidence-state block, not editorial prose.
  // The required Accuracy Gate independently checks these states against
  // render_readme_assurance.build_model(), including carried-code identity.
  const stateText=get("README.md"),startMarker="<!-- BEGIN generated: evidence state via benchmark/render_readme_assurance.py. Do not hand-edit. -->",endMarker="<!-- END generated: evidence state -->";
  need(stateText.split(startMarker).length===2&&stateText.split(endMarker).length===2,"Missing or duplicate generated evidence state");
  const block=stateText.split(startMarker)[1].split(endMarker)[0];
  function bindingState(label,exactPhrase){
    const lines=block.split("\n").filter(l=>l.startsWith("- **"+label+"**"));
    need(lines.length===1,"Missing binding state: "+label);
    const line=lines[0];
    if(line.includes("**STALE**"))return "stale";
    if(line.includes("**Carried"))return "carried";
    need(line.includes(exactPhrase),"Unrecognized binding state: "+label);
    return "exact";
  }
  const binding={regression:bindingState("Excel regression","Regression sources are unchanged since that run."),main:bindingState("Main-grid observations","rows bound to the current source"),holdout:bindingState("Independent holdout","observations bound to the current source")};
  return {schema:1,sourceBlobs:blobs,binding,api:{functions:apiNames.length,surfaces:new Set(apiNames.map(n=>n.split("_")[2])).size},release:{version,recordedRelease:ready.release,certified:ready.certified,reviewed:ready.reviewed,trackerIssue:ready.tracker_issue,blockers},regression:{candidate:rec.candidate_sha,execution:rec.execution,startedAt:rec.started_at,finishedAt:rec.finished_at,runId:workflow.run_id,attempt:workflow.run_attempt,environment:{version:env.excel_version,build:env.excel_build,bitness:env.office_bitness},assertions:h.assertions,passed:h.passed,failed:h.failed,stages,sourceCount:rec.sources.length,logSha256:rec.log.sha256},main:{manifest:mainManifest,coverage,verdicts:mainTally,targetMissed:missed.length,checks:mainChecks},holdout:{manifest:holdManifest,observations:hm.observation_row_count,contracts:holdRows.length,verdicts:holdTally,targetMissed:holdMisses,checks:holdChecks},contracts:rows,limitations:limits.map(l=>({id:l.limitation_id,functions:l.affected_functions,domain:l.domain,cause:l.cause,effect:l.observed_effect,evidence:l.evidence,status:l.status,notes:l.notes}))};
}
function render(snapshot){
  return "/* Generated from committed VBA evidence. Do not edit; see validation-build.cjs. MPL-2.0. */\nconst ProbabilityLabValidationData = "+JSON.stringify(snapshot,null,2)+";\nif (typeof module !== 'undefined' && module.exports) module.exports=ProbabilityLabValidationData;\n";
}
function main(mode){
  const fs=require('node:fs'),path=require('node:path'),crypto=require('node:crypto'),root=path.resolve(__dirname,'..');
  if(mode!=='--check'&&mode!=='--write')throw Error('Use --check or --write');
  const inputs={},blobs={};
  for(const p of paths){
    const raw=fs.readFileSync(path.join(root,p)),normalized=Buffer.from(raw.toString('utf8').replace(/\r\n/g,'\n'));
    inputs[p]=normalized.toString('utf8');
    // These committed textual inputs use canonical LF Git bytes.
    blobs[p]=crypto.createHash('sha1').update('blob '+normalized.length+'\0').update(normalized).digest('hex');
  }
  inputs["README.md"]=fs.readFileSync(path.join(root,"README.md"),"utf8");
  const snapshot=buildValidationSnapshot(inputs,blobs),target=path.join(__dirname,'validation-data.js'),output=render(snapshot);
  if(mode==='--write')fs.writeFileSync(target,output);
  else if(fs.readFileSync(target,'utf8')!==output)throw Error('Validation snapshot is stale; review source evidence and run --write');
  console.log('PASS: '+snapshot.contracts.length+' retained contract rows, '+snapshot.holdout.contracts+' holdout contracts');
}
if(require.main===module)main(process.argv[2]);
module.exports={paths,buildValidationSnapshot,render};
