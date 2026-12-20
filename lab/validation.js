/* Probability Lab validation dashboard view model — MPL-2.0. */
function buildValidationLab(data){
  "use strict";
  const families=[...new Set(data.contracts.map(r=>r.family))].sort();
  const sum=(obj)=>Object.values(obj).reduce((a,b)=>a+b,0);
  const targetMiss=r=>r.main.targetMissed||r.holdout?.target==="missed";
  function filter({family="all",metric="all",state="all",query="",evidence="all"}={}){
    const q=String(query).toLowerCase().trim();
    return data.contracts.filter(r=>(family==="all"||r.family===family)&&(metric==="all"||r.metric===metric)&&
      (state==="all"||state==="target-missed"&&targetMiss(r)||state==="not-pass"&&r.main.verdict!=="PASS"||state===r.main.verdict)&&
      (evidence==="all"||evidence==="holdout"&&r.holdout!==null||evidence==="main-only"&&r.holdout===null)&&
      (!q||[r.id,r.function,r.domain,r.regime,r.notes].some(v=>v.toLowerCase().includes(q))));
  }
  function metrics(rows){
    return {contracts:rows.length,pass:rows.filter(r=>r.main.verdict==="PASS").length,
      active:rows.filter(r=>r.status==="active").length,missed:rows.filter(r=>targetMiss(r)).length,
      holdout:rows.filter(r=>r.holdout!==null).length,holdoutPass:rows.filter(r=>r.holdout?.verdict==="PASS").length};
  }
  const parse=v=>v!==""&&v!==null&&Number.isFinite(Number(v))&&Number(v)>=0?Number(v):null;
  // Worst errors in the Markdown summaries are rounded for display. Ratios
  // are descriptive, never used to re-score official verdicts.
  function ratio(worst,threshold){
    const w=parse(worst),t=parse(threshold);
    if(w===null||t===null)return {value:null,state:"unavailable"};
    if(t===0)return {value:null,state:w===0?"exact-zero":"zero-threshold"};
    return {value:w/t,state:"descriptive"};
  }
  function ratios(row){
    return {mainGuarantee:ratio(row.main.worst,row.guarantee),mainTarget:ratio(row.main.worst,row.target),
      holdoutGuarantee:row.holdout?ratio(row.holdout.worst,row.guarantee):{value:null,state:"not-covered"},
      holdoutTarget:row.holdout?ratio(row.holdout.worst,row.target):{value:null,state:"not-covered"}};
  }
  function summary(){
    const m=data.main,h=data.holdout,e=data.regression,rel=data.release;
    const stale=Object.values(data.binding).includes("stale"),carried=Object.values(data.binding).includes("carried");
    const open=rel.blockers.filter(b=>b.status==="open");
    const gates=m.checks.concat(h.checks).reduce((s,c)=>s+c.violations,0);
    const active=data.contracts.filter(r=>r.status==="active").length;
    const allPass=!stale&&e.failed===0&&e.passed===e.assertions&&e.stages.every(s=>s.status==="PASS")&&
      m.verdicts.PASS===active&&m.verdicts.FAIL===0&&m.verdicts.PENDING===0&&m.verdicts["KNOWN LIMITATION"]===0&&
      h.verdicts.PASS===h.contracts&&m.coverage.missing===0&&gates===0&&
      m.manifest.retainedExport==="certified"&&h.manifest.retainedExport==="certified"&&open.length===0;
    return {active,registry:sum(m.verdicts),holdoutContracts:sum(h.verdicts),stale,carried,gates,open:open.length,
      allPass,releaseCertified:rel.certified,releaseMatchesVersion:rel.recordedRelease==="v"+rel.version};
  }
  function familySummary(){
    return families.map(f=>({family:f,...metrics(filter({family:f}))}));
  }
  return {families,filter,metrics,ratios,summary,familySummary};
}
const ProbabilityLabValidation=buildValidationLab(typeof module !== 'undefined' && module.exports ? require('./validation-data.js') : ProbabilityLabValidationData);
if (typeof module !== 'undefined' && module.exports) module.exports=ProbabilityLabValidation;
