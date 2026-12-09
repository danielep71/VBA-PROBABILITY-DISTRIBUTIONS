/* Probability Lab comparison interface — MPL-2.0. */
function startEvidenceComparison(){
  "use strict";
  const lab=ProbabilityLabComparison,snapshot=ProbabilityLabComparisonData,$=id=>document.getElementById(id);
  const number=v=>v===null||!Number.isFinite(v)?"—":v===0?"0":v.toPrecision(17);
  const metric=v=>v===null||!Number.isFinite(v)?"—":v===0?"0":v.toExponential(6);
  const el=(tag,text,cls)=>{const n=document.createElement(tag);if(text!==undefined)n.textContent=text;if(cls)n.className=cls;return n;};
  const sourceName=id=>snapshot.sources.find(s=>s.id===id).title;
  let filtered=[],selected="map-ex002";
  function option(select,value,label){
    const n=el("option",label);n.value=value;select.append(n);
  }
  function cells(parent,values){
    const tr=el("tr");
    values.forEach((value,i)=>{
      const td=el(i===0?"th":"td");
      if(i===0)td.scope="row";
      if(typeof value==="string")td.textContent=value;else td.append(value);
      tr.append(td);
    });
    parent.append(tr);return tr;
  }
  function statusText(result,tolerance,reference){
    if(result.value===null)return result.status;
    if(result.relative===null){
      if(Number(reference)===0&&result.absolute!==null)return result.absolute>tolerance?"Above absolute threshold":"Within absolute threshold";
      return "Relative difference unavailable";
    }
    return result.relative>tolerance?"Above comparison threshold":"Within comparison threshold";
  }
  function sourceCards(){
    const parent=$("cmp-sources");parent.replaceChildren();
    for(const s of snapshot.sources){
      const article=el("article",undefined,"panel cmp-source");
      const title=el("h3",s.title),count=snapshot.rows.filter(r=>r.source===s.id).length;
      article.append(title,el("p",count+" retained cases · "+s.environment,"help"),el("p",s.reference,"help"),el("p",s.evidence,"help"),el("p",s.method,"help"));
      const link=el("a","Pinned source CSV");link.href="https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/blob/"+s.sourceCommit+"/"+s.path;
      const evidence=el("a","Evidence record");evidence.href=s.evidenceUrl;
      const links=el("p",undefined,"cmp-links");links.append(link,evidence);article.append(links);
      article.append(el("p","Source blob: "+s.blobSha,"help cmp-hash"));
      parent.append(article);
    }
  }
  function renderChart(row,tolerance){
    const chart=$("cmp-chart"),ns="http://www.w3.org/2000/svg";
    function svg(tag,attrs,text){
      const n=document.createElementNS(ns,tag);for(const [k,v] of Object.entries(attrs))n.setAttribute(k,String(v));if(text!==undefined)n.textContent=text;chart.appendChild(n);return n;
    }
    chart.replaceChildren();svg("title",{id:"cmp-chart-title"},"Absolute relative difference from retained reference");svg("desc",{id:"cmp-chart-desc"},"Logarithmic comparison of the nonzero relative differences. Zero and unavailable results are reported in the detail table.");
    const entries=[["Excel",row.excelResult,"#93691b"],["VBA",row.vbaResult,"#00338d"],["Browser",row.browserResult,"#08786f"]];
    const data=entries.filter(([,r])=>Number.isFinite(r.relative)&&r.relative>0);
    if(!data.length){$("cmp-chart-note").textContent="No positive finite relative differences to plot. Consult the detail table.";return;}
    const vals=data.map(([,r])=>Math.log10(r.relative)),target=Math.log10(tolerance);
    let lo=Math.floor(Math.min(target,...vals)),hi=Math.ceil(Math.max(0,target,...vals));
    if(hi<=lo)hi=lo+1;
    const left=104,right=726,top=18,bottom=162,X=x=>left+(x-lo)/(hi-lo)*(right-left);
    for(let i=0;i<=4;i++){
      const v=lo+(hi-lo)*i/4,pos=X(v);
      svg("line",{x1:pos,y1:top,x2:pos,y2:bottom,class:"chart-grid"});
      svg("text",{x:pos,y:185,"text-anchor":"middle",class:"chart-text"},Number(v.toPrecision(3)).toString());
    }
    const tx=X(target);svg("line",{x1:tx,y1:top,x2:tx,y2:bottom,stroke:"#52647c","stroke-dasharray":"5 5","stroke-width":1.5});
    entries.forEach(([label,r,color],i)=>{
      const y=43+i*45;svg("text",{x:left-9,y:y+4,"text-anchor":"end",class:"chart-text"},label);
      if(Number.isFinite(r.relative)&&r.relative>0){
        const end=X(Math.log10(r.relative));svg("line",{x1:left,y1:y,x2:end,y2:y,stroke:color,"stroke-width":5});svg("circle",{cx:end,cy:y,r:5,fill:color});
      }else svg("text",{x:left+6,y:y+4,class:"chart-text"},r.relative===0?"zero difference":"not available");
    });
    svg("text",{x:(left+right)/2,y:211,"text-anchor":"middle",class:"chart-text"},"log10(relative difference)");
    $("cmp-chart-note").textContent="Dashed line: selected comparison threshold. Positive relative differences only; bars originate at the displayed logarithmic minimum, not zero. No certification verdict.";
  }
  function clearDetail(){
    $("cmp-detail").hidden=true;$("cmp-empty").hidden=false;
    $("cmp-detail-results").replaceChildren();$("cmp-chart").replaceChildren();
  }
  function detail(){
    const row=filtered.find(r=>r.id===selected),tolerance=Number($("cmp-tolerance").value);
    if(!row){clearDetail();return;}
    $("cmp-detail").hidden=false;$("cmp-empty").hidden=true;
    const source=snapshot.sources.find(s=>s.id===row.source);
    $("cmp-case-title").textContent=row.id+" · "+row.familyLabel+" · "+row.kind;
    $("cmp-case-label").textContent=row.label===row.id.slice(4)?source.title:row.label+" · "+source.title;
    $("cmp-excel-formula").textContent=row.excel==="-"?"No native formula included in this study":"="+row.excel;
    $("cmp-vba-formula").textContent="="+row.vba;
    $("cmp-python-formula").textContent=row.python?"from scipy import stats\nimport numpy as np\n"+row.python:"No single-call SciPy mapping provided for this expression.";
    $("cmp-reference").textContent=row.reference;
    $("cmp-detail-results").replaceChildren();
    for(const [name,r] of [["Excel · recorded",row.excelResult],["VBA · recorded",row.vbaResult],["Browser · live",row.browserResult]]){
      cells($("cmp-detail-results"),[name,number(r.value),metric(r.absolute),metric(r.relative),r.status,statusText(r,tolerance,row.reference)]);
    }
    $("cmp-raw-excel").textContent=row.observedExcel||"(not recorded)";
    $("cmp-raw-vba").textContent=row.observedVba||"(not recorded)";
    $("cmp-case-source").textContent=source.evidence+" · "+source.environment+". "+source.method;
    $("cmp-case-note").textContent=row.note||"Recorded inputs and formula conventions are retained. The Python reference is the mathematical value used by the source study.";
    const a=$("cmp-case-link");a.href="https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/blob/"+source.sourceCommit+"/"+source.path;
    renderChart(row,tolerance);
  }
  function pick(id){
    if(!filtered.some(r=>r.id===id))return;
    selected=id;$("cmp-case").value=id;
    for(const tr of $("cmp-rows").children)tr.setAttribute("data-selected",tr.getAttribute("data-case")===id?"true":"false");
    detail();
  }
  function render(){
    const tolerance=Number($("cmp-tolerance").value);
    filtered=lab.filter({source:$("cmp-source").value,family:$("cmp-family").value,kind:$("cmp-kind").value,mode:$("cmp-mode").value,tolerance,query:$("cmp-query").value});
    const cases=$("cmp-case"),body=$("cmp-rows");cases.replaceChildren();body.replaceChildren();
    $("cmp-count").textContent=String(filtered.length);$("cmp-discrepancies").textContent=String(filtered.filter(r=>lab.discrepancy(r,tolerance)).length);
    $("cmp-replayed").textContent=String(filtered.filter(r=>r.browserResult.value!==null).length);
    $("cmp-status").textContent=filtered.length+" / "+lab.rows.length+" retained cases · threshold "+tolerance.toExponential()+"; descriptive only.";
    if(!filtered.length){cases.disabled=true;clearDetail();return;}
    cases.disabled=false;
    for(const r of filtered){
      option(cases,r.id,r.id+" · "+r.familyLabel+" · "+r.operation);
      const button=el("button",r.id,"cmp-case-button");button.type="button";button.addEventListener("click",()=>pick(r.id));
      const state=lab.discrepancy(r,tolerance)?"Difference observed":([r.excelResult,r.vbaResult,r.browserResult].some(x=>x.value===null)?"Missing route":"Within threshold");
      const tr=cells(body,[button,r.familyLabel,r.kind,r.reference,metric(r.excelResult.relative),metric(r.vbaResult.relative),metric(r.browserResult.relative),state]);
      tr.setAttribute("data-case",r.id);
    }
    pick(filtered.some(r=>r.id===selected)?selected:filtered[0].id);
  }
  function reset(){
    for(const id of ["cmp-source","cmp-family","cmp-kind","cmp-mode"])$(id).value="all";
    $("cmp-query").value="";$("cmp-tolerance").value="1e-12";selected="map-ex002";render();
  }
  const family=$("cmp-family");
  const families=new Map(lab.rows.map(r=>[r.family,r.familyLabel]));
  for(const [id,label] of [...families].sort((a,b)=>a[1].localeCompare(b[1])))option(family,id,label);
  sourceCards();
  for(const id of ["cmp-source","cmp-family","cmp-kind","cmp-mode","cmp-tolerance"])$(id).addEventListener("change",render);
  $("cmp-query").addEventListener("input",render);$("cmp-case").addEventListener("change",()=>pick($("cmp-case").value));
  $("cmp-reset").addEventListener("click",reset);
  reset();$("comparison").hidden=false;
}
startEvidenceComparison();
