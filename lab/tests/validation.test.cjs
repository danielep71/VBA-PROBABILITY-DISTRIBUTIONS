'use strict';
const lab=require('../validation.js'),data=require('../validation-data.js');
function runValidationTests(lab,data){
  let count=0;const assert=(ok,label)=>{if(!ok)throw Error(label);count++;};
  assert(data.schema===1&&Object.keys(data.sourceBlobs).length===11,"schema and source inventory");
  assert(data.api.functions===112&&data.api.surfaces===17,"public inventory");
  assert(data.contracts.length===180&&new Set(data.contracts.map(r=>r.id)).size===180,"registry");
  assert(data.regression.assertions===3023&&data.regression.passed===3023&&data.regression.failed===0,"retained regression");
  assert(data.regression.candidate==="2ca1c0a28812e1dd9525f1f72faded9c3084cafb"&&data.regression.runId===44886036625,"candidate and run");
  assert(data.regression.finishedAt.startsWith("2026-11-21")&&data.regression.environment.build==="20715","original date/build");
  assert(data.binding.regression==="exact"&&data.binding.main==="exact"&&data.binding.holdout==="exact","exact bindings");
  assert(data.main.coverage.total===2215&&data.main.coverage.claimed===1859&&data.main.coverage.exempt===0&&data.main.coverage.missing===0,"coverage");
  assert(data.main.verdicts.PASS===179&&data.main.verdicts["CHARACTERIZATION ONLY"]===1&&data.main.targetMissed===2,"main verdicts");
  assert(data.holdout.observations===659&&data.holdout.contracts===84&&data.holdout.verdicts.PASS===84&&data.holdout.targetMissed===0,"holdout");
  assert(data.main.manifest.sourceCount===51&&data.holdout.manifest.sourceCount===7,"manifest sources");
  assert(data.main.manifest.retainedExport==="certified"&&data.holdout.manifest.retainedExport==="certified","retained grid certification");
  assert(data.limitations.length===11,"limitations preserved");
  const s=lab.summary();
  assert(s.allPass&&s.releaseCertified&&s.releaseMatchesVersion&&!s.stale&&!s.carried&&s.open===0&&s.gates===0,"derived summary");
  assert(s.active===179&&s.registry===180&&s.holdoutContracts===84,"derived counts");
  assert(lab.filter({state:"target-missed"}).length===2,"target filter");
  assert(lab.filter({state:"FAIL"}).length===0,"failure filter");
  assert(lab.filter({state:"not-pass"}).length===1,"characterization distinct");
  assert(lab.filter({evidence:"holdout"}).length===84&&lab.filter({evidence:"main-only"}).length===96,"coverage filter");
  assert(lab.filter({query:"definitely absent"}).length===0,"empty query");
  assert(lab.filter({family:"Beta",state:"target-missed"}).length===2,"combined filters");
  for(const row of data.contracts){
    assert(row.domain.length>0&&row.provenance.length>0,"domain "+row.id);
    assert(row.main.verdict&&row.main.points!==undefined,"main retained "+row.id);
    assert(row.holdout===null||typeof row.holdout.worst==="string","holdout retained "+row.id);
    const x=lab.ratios(row);
    for(const r of Object.values(x))assert(r.value===null||Number.isFinite(r.value)&&r.value>=0,"descriptive ratio "+row.id);
  }
  const misses=lab.filter({state:"target-missed"});
  assert(misses.every(r=>r.main.verdict==="PASS"&&lab.ratios(r).mainGuarantee.value<1&&lab.ratios(r).mainTarget.value>1),"missed target is not failed guarantee");
  const zero=data.contracts.find(r=>r.guarantee==="0"&&Number(r.main.worst)===0);
  assert(zero&&lab.ratios(zero).mainGuarantee.state==="exact-zero","zero threshold");
  const characterization=lab.filter({state:"CHARACTERIZATION ONLY"})[0];
  assert(lab.ratios(characterization).mainGuarantee.state==="unavailable","no invented characterization threshold");
  const family=lab.familySummary();
  assert(family.reduce((a,r)=>a+r.contracts,0)===180&&family.reduce((a,r)=>a+r.pass,0)===179&&family.reduce((a,r)=>a+r.holdout,0)===84,"family aggregation");
  assert(!JSON.stringify(data).includes("DESKTOP-UV7P4JQ")&&!Object.hasOwn(data.regression,"runner"),"machine identity omitted");
  return count;
}
console.log('PASS: '+runValidationTests(lab,data)+' validation-dashboard checks');
