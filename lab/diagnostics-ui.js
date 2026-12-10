/* Probability Lab error survey and diagnostic playground interface — MPL-2.0. */
function startDiagnosticsLab(){
  "use strict";
  const lab=ProbabilityLabDiagnostics,data=ProbabilityLabDiagnosticData,$=id=>document.getElementById(id);
  const el=(tag,text,cls)=>{const n=document.createElement(tag);if(text!==undefined)n.textContent=text;if(cls)n.className=cls;return n;};
  const fmt=v=>v===-Infinity?"−∞":v===Infinity?"∞":v===null||v===undefined||!Number.isFinite(v)?"—":Object.is(v,-0)?"−0":v===0?"0":v.toPrecision(17);
  const PAGE=50;
  let filtered=[],page=0,selected=null;
  function option(select,value,label){const n=el("option",label);n.value=value;select.append(n);}
  function row(parent,values){const tr=el("tr");values.forEach((v,i)=>{const td=el(i===0?"th":"td");if(i===0)td.scope="row";if(typeof v==="string")td.textContent=v;else td.append(v);tr.append(td);});parent.append(tr);return tr;}
  function resultRows(parent,r){
    parent.replaceChildren();
    row(parent,["Browser classification",r.status]);
    row(parent,["Browser value",r.display||fmt(r.value)]);
    if(Object.hasOwn(r,"log"))row(parent,["Direct natural log",fmt(r.log)]);
    if(Object.hasOwn(r,"complement"))row(parent,["Complement subtraction",fmt(r.complement)]);
    if(Object.hasOwn(r,"relative"))row(parent,["Relative difference vs direct",fmt(r.relative)]);
    if(Object.hasOwn(r,"target"))row(parent,["Smaller-tail target",fmt(r.target)]);
    if(Object.hasOwn(r,"before"))row(parent,["Adjacent tail before quantile",fmt(r.before)]);
    if(Object.hasOwn(r,"attained"))row(parent,["Attained smaller tail",fmt(r.attained)]);
  }
  function clearPlay(){
    $("dg-play-rows").replaceChildren();$("dg-play-status").textContent="Inputs changed · run diagnostic";$("dg-play-message").textContent="No current browser result.";
  }
  function play(){
    const r=lab.evaluate($("dg-play-function").value,$("dg-play-input").value);
    resultRows($("dg-play-rows"),r);
    $("dg-play-status").textContent="Diagnostic complete · "+r.status;
    $("dg-play-message").textContent=r.message;
  }
  function useExample(i){
    const e=lab.examples[i];if(!e)return;
    $("dg-play-example").value=String(i);$("dg-play-function").value=e.name;$("dg-play-input").value=e.input;play();
  }
  function loadBaseline(){
    $("dg-play-example").value="custom";
    $("dg-play-input").value=lab.baseline($("dg-play-function").value)||"";play();
  }
  function clearDetail(){
    $("dg-detail").hidden=true;$("dg-empty").hidden=false;
    $("dg-recorded-rows").replaceChildren();$("dg-replay-rows").replaceChildren();$("dg-replay-message").textContent="";
  }
  function inspect(id){
    const r=filtered.find(x=>x.id===id);if(!r){clearDetail();return;}
    selected=id;$("dg-empty").hidden=true;$("dg-detail").hidden=false;
    $("dg-case-title").textContent=r.id+" · "+r.kind;
    $("dg-case-function").textContent=r.name;
    $("dg-case-input").textContent=r.args;
    const obs=lab.observation(r.raw);
    $("dg-recorded-rows").replaceChildren();
    row($("dg-recorded-rows"),["Input class",r.kind]);
    row($("dg-recorded-rows"),["Changed argument",r.argument||"(valid baseline)"]);
    row($("dg-recorded-rows"),["Returned observation",obs.kind==="number"?fmt(obs.value):obs.raw]);
    row($("dg-recorded-rows"),["Raw observation",obs.raw]);
    row($("dg-recorded-rows"),["Record type",obs.label]);
    const replay=lab.evaluate(r.name,r.args);
    resultRows($("dg-replay-rows"),replay);
    $("dg-replay-message").textContent=replay.message;
    $("dg-load-case").disabled=!lab.mapping(r.name);
    for(const tr of $("dg-rows").children)tr.setAttribute("data-selected",tr.getAttribute("data-case")===id?"true":"false");
  }
  function renderPage(){
    const pages=Math.max(1,Math.ceil(filtered.length/PAGE));
    page=Math.max(0,Math.min(page,pages-1));
    const start=page*PAGE,visible=filtered.slice(start,start+PAGE),body=$("dg-rows");
    body.replaceChildren();
    $("dg-prev").disabled=page===0;$("dg-next").disabled=page+1>=pages;
    $("dg-page").textContent=filtered.length?(start+1)+"–"+(start+visible.length)+" of "+filtered.length+" · page "+(page+1)+"/"+pages:"0 cases";
    if(!visible.length){selected=null;clearDetail();return;}
    for(const r of visible){
      const button=el("button",r.id,"cmp-case-button");button.type="button";button.addEventListener("click",()=>inspect(r.id));
      const obs=lab.observation(r.raw),tr=row(body,[button,r.name.replace(/^K_STATS_/,""),r.kind,r.argument||"—",r.args,obs.kind==="number"?fmt(obs.value):r.raw,lab.mapping(r.name)?"Mapped":"Not mapped"]);
      tr.setAttribute("data-case",r.id);
    }
    inspect(visible.some(r=>r.id===selected)?selected:visible[0].id);
  }
  function filter(){
    filtered=lab.filter({name:$("dg-function").value,kind:$("dg-class").value,outcome:$("dg-outcome").value,query:$("dg-query").value});
    page=0;$("dg-filter-status").textContent=filtered.length+" / "+lab.rows.length+" retained observations";
    renderPage();
  }
  function reset(){
    for(const id of ["dg-function","dg-class","dg-outcome"])$(id).value="all";
    $("dg-query").value="";selected=null;filter();
  }
  for(const name of data.names)option($("dg-function"),name,name.replace(/^K_STATS_/,""));
  for(const name of lab.replayable)option($("dg-play-function"),name,name.replace(/^K_STATS_/,""));
  for(const kind of data.classes)option($("dg-class"),kind,kind);
  for(const [key,label] of [["number","Numeric return"],["#NUM!","#NUM!"],["#VALUE!","#VALUE!"],["type","Recorded return type"],["raised","Raised VBA error"]])option($("dg-outcome"),key,label);
  lab.examples.forEach((e,i)=>option($("dg-play-example"),String(i),e.label));
  $("dg-source-link").href="https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/blob/"+data.provenance.sourceCommit+"/"+data.provenance.path;
  $("dg-source").textContent=data.provenance.evidence+" · "+data.provenance.environment+". "+data.provenance.limits;
  $("dg-source-hash").textContent="Pinned source blob: "+data.provenance.blobSha;
  $("dg-count").textContent=String(lab.rows.length);$("dg-api-count").textContent=String(data.names.length);
  $("dg-num-count").textContent=String(lab.counts["#NUM!"]);$("dg-value-count").textContent=String(lab.counts["#VALUE!"]);
  $("dg-other-count").textContent="Numeric returns: "+lab.counts.number+" · recorded non-scalar/type returns: "+lab.counts.type+" · raised VBA errors: "+lab.counts.raised+". These counts are historical observations, not failed tests.";
  $("dg-play-example").addEventListener("change",()=>{const v=$("dg-play-example").value;if(v!=="custom")useExample(Number(v));else clearPlay();});
  $("dg-play-function").addEventListener("change",loadBaseline);
  $("dg-play-input").addEventListener("input",()=>{$("dg-play-example").value="custom";clearPlay();});
  $("dg-play-run").addEventListener("click",play);$("dg-play-reset").addEventListener("click",()=>useExample(0));
  for(const id of ["dg-function","dg-class","dg-outcome"])$(id).addEventListener("change",filter);
  $("dg-query").addEventListener("input",filter);
  $("dg-filter-reset").addEventListener("click",reset);
  $("dg-prev").addEventListener("click",()=>{page--;renderPage();});
  $("dg-next").addEventListener("click",()=>{page++;renderPage();});
  $("dg-load-case").addEventListener("click",()=>{
    const r=filtered.find(x=>x.id===selected);if(!r||!lab.mapping(r.name))return;
    $("dg-play-example").value="custom";$("dg-play-function").value=r.name;$("dg-play-input").value=r.args;play();
    $("dg-play-input").focus();
  });
  useExample(0);reset();$("diagnostics").hidden=false;
}
startDiagnosticsLab();
