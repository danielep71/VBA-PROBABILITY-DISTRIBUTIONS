/* Probability Lab source-bound validation dashboard interface — MPL-2.0. */
function startValidationLab(){
  "use strict";
  const lab=ProbabilityLabValidation,data=ProbabilityLabValidationData,$=id=>document.getElementById(id);
  const repo="https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS";
  const el=(tag,text,cls)=>{const n=document.createElement(tag);if(text!==undefined)n.textContent=text;if(cls)n.className=cls;return n;};
  const fmt=v=>typeof v==="number"?v.toLocaleString("en-US"):v===null||v===""||v===undefined?"—":String(v);
  const binding=s=>s==="exact"?"Exact source binding":s==="carried"?"Carried evidence · code identity verified by repository gate":"Stale evidence";
  const summary=lab.summary();
  const link=(text,url)=>{const a=el("a",text);a.href=url;return a;};
  function row(parent,values){
    const tr=el("tr");
    values.forEach((v,i)=>{const cell=el(i===0?"th":"td");if(i===0)cell.scope="row";if(typeof v==="object"&&v!==null)cell.append(v);else cell.textContent=fmt(v);tr.append(cell);});
    parent.append(tr);return tr;
  }
  function option(select,value,label){const n=el("option",label);n.value=value;select.append(n);}
  const PAGE=25;
  let filtered=[],page=0,selected=null;
  function staticPanels(){
    const e=data.regression,m=data.main,h=data.holdout,r=data.release,c=m.coverage;
    $("vd-status").textContent=summary.stale?"STALE EVIDENCE — not current":summary.allPass?(summary.carried?"Recorded checks pass · carried evidence":"Recorded checks pass · exact source binding"):"Recorded evidence has unresolved checks";
    $("vd-status").className=summary.allPass?"status vd-good":"status vd-alert";
    $("vd-release").textContent=r.recordedRelease+(r.certified?" · certified in retained readiness record":" · not certified in retained readiness record");
    $("vd-version").textContent="Repository VERSION: "+r.version+" · readiness reviewed "+r.reviewed+(summary.releaseMatchesVersion?"":" · version differs from readiness record");
    $("vd-excel").textContent=fmt(e.passed)+" / "+fmt(e.assertions);
    $("vd-contracts").textContent=fmt(m.verdicts.PASS)+" / "+fmt(summary.active);
    $("vd-holdout").textContent=fmt(h.verdicts.PASS)+" / "+fmt(h.contracts);
    $("vd-targets").textContent=fmt(m.targetMissed);
    $("vd-candidate").textContent=e.candidate;
    $("vd-run").href=repo+"/actions/runs/"+e.runId;$("vd-run").textContent="Excel run "+e.runId+" · attempt "+e.attempt;
    $("vd-candidate-link").href=repo+"/commit/"+e.candidate;
    const runRows=$("vd-regression-rows");
    row(runRows,["Execution finished (UTC)",e.finishedAt]);row(runRows,["Excel environment","Excel "+e.environment.version+" · build "+e.environment.build+" · "+e.environment.bitness]);
    row(runRows,["Execution",e.execution]);row(runRows,["Regression source binding",binding(data.binding.regression)]);row(runRows,["Bound source files",e.sourceCount]);
    row(runRows,["Failed assertions",e.failed]);for(const s of e.stages)row(runRows,[s.name,s.status]);
    const grids=$("vd-grid-rows");
    for(const [name,x,b] of [["Main grid",m.manifest,data.binding.main],["Independent holdout",h.manifest,data.binding.holdout]]){
      row(grids,[name,x.commit,x.exportedAt,x.recordedRows,x.sourceCount,binding(b),x.retainedExport]);
    }
    const coverage=$("vd-coverage-rows");
    for(const [name,v] of [["Mode",c.mode],["Total grid observations",c.total],["Main-grid rows",c.main],["Claimed",c.claimed],["Explicitly exempt",c.exempt],["Missing disposition",c.missing],["Holdout observations",h.observations],["Registry rows",summary.registry],["Characterization only",m.verdicts["CHARACTERIZATION ONLY"]]])row(coverage,[name,v]);
    const checks=$("vd-check-rows");
    for(const [name,list] of [["Main grid",m.checks],["Holdout",h.checks]])for(const check of list)row(checks,[name,check.name,check.evaluated,check.violations,check.note||"—"]);
    const missRows=$("vd-target-rows");
    for(const x of lab.filter({state:"target-missed"})){
      const button=el("button",x.id,"cmp-case-button");button.type="button";button.addEventListener("click",()=>jumpToContract(x.id));
      row(missRows,[button,x.guarantee,x.target,x.main.worst,x.main.verdict,x.holdout?.target||"Not covered"]);
    }
    $("vd-target-note").textContent=m.targetMissed+" main-grid passing contract(s) miss the measured target; "+h.targetMissed+" holdout contract(s) miss it. Measured-target misses are reported, not gating.";
    const group=$("vd-family-rows");for(const f of lab.familySummary())row(group,[f.family,f.contracts,f.pass,f.missed,f.holdout,f.holdoutPass]);
    $("vd-limit-count").textContent=data.limitations.length+" registered numerical limitations. A characterized boundary is not a failed contract.";
    const limitRows=$("vd-limit-rows");for(const l of data.limitations)row(limitRows,[l.id,l.status,l.functions,l.domain,l.effect,l.evidence,l.notes]);
    const blockers=$("vd-blocker-rows");for(const b of r.blockers)row(blockers,[link("#"+b.issue,repo+"/issues/"+b.issue),b.class,b.status,b.summary]);
    $("vd-blocker-note").textContent=summary.open+" open blocker(s) in the retained readiness record, reviewed "+r.reviewed+".";
    const sourceRows=$("vd-source-rows");for(const [path,sha] of Object.entries(data.sourceBlobs))row(sourceRows,[link(path,repo+"/blob/"+sha+"/"+path),sha]);
    // Git blob identities are not commit SHAs. Link to the public file at main,
    // with the exact blob identity separately displayed for audit.
    for(const tr of sourceRows.children){
      const a=tr.children[0].children[0];a.href=repo+"/blob/main/"+a.textContent;
    }
  }
  function ratioText(r){return r.state==="exact-zero"?"Exact-zero threshold":r.state==="zero-threshold"?"Positive error vs zero threshold":r.value===null?"—":r.value.toPrecision(4)+"×";}
  function renderRatio(row){
    const ratios=lab.ratios(row),chart=$("vd-ratio-chart");chart.replaceChildren();
    const ns="http://www.w3.org/2000/svg";
    function svg(tag,attrs,text){const n=document.createElementNS(ns,tag);for(const [k,v] of Object.entries(attrs))n.setAttribute(k,String(v));if(text!==undefined)n.textContent=text;chart.appendChild(n);return n;}
    svg("title",{id:"vd-ratio-title"},"Descriptive worst error divided by threshold");
    svg("desc",{id:"vd-ratio-desc"},"Four rows compare worst displayed error with the guarantee and measured target in main and holdout. One means the threshold; official verdicts are not recalculated.");
    const entries=[["Main / guarantee",ratios.mainGuarantee],["Main / target",ratios.mainTarget],["Holdout / guarantee",ratios.holdoutGuarantee],["Holdout / target",ratios.holdoutTarget]];
    const values=entries.map(x=>x[1].value).filter(v=>v!==null&&v>0&&Number.isFinite(v));
    if(!values.length){$("vd-ratio-note").textContent="No positive finite ratio to plot. The detailed table retains exact-zero and unavailable thresholds.";return;}
    const logs=values.map(Math.log10),lo=Math.floor(Math.min(-1,...logs)),hi=Math.ceil(Math.max(1,...logs));
    const left=165,right=718,top=18,bottom=202,X=x=>left+(x-lo)/(hi-lo)*(right-left);
    for(let i=0;i<=4;i++){const value=lo+(hi-lo)*i/4,pos=X(value);svg("line",{x1:pos,x2:pos,y1:top,y2:bottom,class:"chart-grid"});svg("text",{x:pos,y:220,"text-anchor":"middle",class:"chart-text"},value.toPrecision(3));}
    svg("line",{x1:X(0),x2:X(0),y1:top,y2:bottom,stroke:"#52647c","stroke-dasharray":"5 5","stroke-width":1.5});
    entries.forEach(([label,r],i)=>{const y=39+i*46;svg("text",{x:left-9,y:y+4,"text-anchor":"end",class:"chart-text"},label);
      if(r.value!==null&&r.value>0&&Number.isFinite(r.value)){const x=X(Math.log10(r.value));svg("line",{x1:left,x2:x,y1:y,y2:y,stroke:i%2?"#93691b":"#00338d","stroke-width":4});svg("circle",{cx:x,cy:y,r:4.5,fill:i%2?"#93691b":"#00338d"});}
      else svg("text",{x:left+5,y:y+4,class:"chart-text"},r.value===0?"zero error":r.state==="exact-zero"?"exact zero / zero":"not plotted");
    });
    svg("text",{x:(left+right)/2,y:244,"text-anchor":"middle",class:"chart-text"},"log10(worst displayed error / threshold)");
    $("vd-ratio-note").textContent="Dashed line at 0 means ratio 1. Navy: guarantee; gold: measured target. Ratios use rounded summary values and do not replace the official Decimal verdict.";
  }
  function inspect(id){
    const r=filtered.find(x=>x.id===id);
    if(!r){$("vd-detail").hidden=true;$("vd-empty").hidden=false;return;}
    selected=id;$("vd-detail").hidden=false;$("vd-empty").hidden=true;
    $("vd-case").textContent=r.id;$("vd-domain").textContent=r.domain;
    $("vd-meta").textContent=r.measure+" · "+r.metric+" · "+r.status+" · "+r.provenance+" · "+r.evidence;
    $("vd-basis").textContent=r.basis;
    $("vd-notes").textContent=r.notes||"No additional registry notes.";
    const ratios=lab.ratios(r),body=$("vd-detail-rows");body.replaceChildren();
    row(body,["Guarantee",r.guarantee,r.guarantee]);
    row(body,["Measured target",r.target,r.target]);
    row(body,["Worst displayed error",r.main.worst,r.holdout?.worst||"Not covered"]);
    row(body,["Points",r.main.points,r.holdout?.points||"Not covered"]);
    row(body,["Official verdict",r.main.rawVerdict,r.holdout?.verdict||"Not covered"]);
    row(body,["Measured-target status",r.main.targetMissed?"missed":r.main.verdict==="PASS"?"met / not missed":"not scored as passing",r.holdout?.target||"Not covered"]);
    row(body,["Worst / guarantee",ratioText(ratios.mainGuarantee),ratioText(ratios.holdoutGuarantee)]);
    row(body,["Worst / target",ratioText(ratios.mainTarget),ratioText(ratios.holdoutTarget)]);
    $("vd-holdout-provenance").textContent=r.holdout?"Independent holdout: "+r.holdout.provenance+"; recorded margin "+r.holdout.margin+".":"This contract is not present in the independent holdout summary. This is not a holdout failure.";
    renderRatio(r);
    for(const tr of $("vd-rows").children)tr.setAttribute("data-selected",tr.getAttribute("data-case")===id?"true":"false");
  }
  function renderPage(){
    const pages=Math.max(1,Math.ceil(filtered.length/PAGE));page=Math.max(0,Math.min(page,pages-1));
    const start=page*PAGE,visible=filtered.slice(start,start+PAGE),body=$("vd-rows");body.replaceChildren();
    $("vd-prev").disabled=page===0;$("vd-next").disabled=page+1>=pages;
    $("vd-page").textContent=filtered.length?(start+1)+"–"+(start+visible.length)+" of "+filtered.length+" · page "+(page+1)+"/"+pages:"0 contracts";
    if(!visible.length){selected=null;inspect(null);return;}
    for(const r of visible){
      const button=el("button",r.id,"cmp-case-button");button.type="button";button.addEventListener("click",()=>inspect(r.id));
      const tr=row(body,[button,r.metric,r.guarantee,r.target,r.main.worst,r.main.rawVerdict,r.holdout?.verdict||"Not covered"]);tr.setAttribute("data-case",r.id);
    }
    inspect(visible.some(r=>r.id===selected)?selected:visible[0].id);
  }
  function filter(){
    filtered=lab.filter({family:$("vd-family").value,metric:$("vd-metric").value,state:$("vd-filter-state").value,evidence:$("vd-evidence").value,query:$("vd-query").value});
    page=0;const m=lab.metrics(filtered);
    $("vd-filter-status").textContent=m.contracts+" contracts · "+m.pass+" main PASS · "+m.missed+" target miss(es) · "+m.holdout+" holdout coverage";
    renderPage();
  }
  function reset(){
    for(const id of ["vd-family","vd-metric","vd-filter-state","vd-evidence"])$(id).value="all";
    $("vd-query").value="";selected=null;filter();
  }
  function jumpToContract(id){
    reset();const index=filtered.findIndex(x=>x.id===id);if(index<0)return;
    page=Math.floor(index/PAGE);selected=id;renderPage();
    $("vd-case").focus();
  }
  for(const name of lab.families)option($("vd-family"),name,name);
  for(const metric of [...new Set(data.contracts.map(r=>r.metric))].sort())option($("vd-metric"),metric,metric);
  for(const id of ["vd-family","vd-metric","vd-filter-state","vd-evidence"])$(id).addEventListener("change",filter);
  $("vd-query").addEventListener("input",filter);$("vd-reset").addEventListener("click",reset);
  $("vd-prev").addEventListener("click",()=>{page--;renderPage();});$("vd-next").addEventListener("click",()=>{page++;renderPage();});
  staticPanels();reset();$("validation-dashboard").hidden=false;
}
startValidationLab();
