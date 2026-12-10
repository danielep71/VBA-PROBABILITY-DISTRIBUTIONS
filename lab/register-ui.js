/* Probability Lab local run register interface — MPL-2.0. */
function startRunRegister(){
  "use strict";
  const lab=ProbabilityLabRegister,engine=ProbabilityLabEngine,$=id=>document.getElementById(id);
  const el=(tag,text,cls)=>{const n=document.createElement(tag);if(text!==undefined)n.textContent=text;if(cls)n.className=cls;return n;};
  const fmt=v=>v===null?"—":v==="+Infinity"?"∞":v==="-Infinity"?"−∞":typeof v==="number"?v===0?"0":v.toPrecision(17):String(v);
  const labels=Object.fromEntries(lab.modules.map(m=>[m.id,m.label]));
  const anchors={explorer:"explorer",parameters:"parameter-effects","tail-scan":"extreme-tails","tail-inverse":"extreme-tails",discrete:"discrete",risk:"financial-risk",diagnostics:"diagnostics",comparison:"comparison",validation:"validation-dashboard"};
  const percentIndices={market:[2],credit:[1,3,4],operational:[3],model:[3]};
  let runs=[],selected=null,compareId=null,storage=null,expectedRaw=null,storageProblem="";
  function status(message,error=false){$("rr-status").textContent=message;$("rr-status").className=error?"status error":"status";}
  function storageStatus(){
    $("rr-storage").textContent=storage?"Stored in this browser origin (localStorage). No server sync.": "Session-only memory. "+(storageProblem||"Persistent browser storage unavailable.")+" Export JSON before closing.";
  }
  function loadStorage(){
    try{
      storage=window.localStorage;expectedRaw=storage.getItem(lab.STORAGE_KEY);
      runs=expectedRaw===null?[]:lab.decode(expectedRaw);
    }catch(error){storage=null;runs=[];storageProblem="Existing storage could not be read or validated; it was not overwritten.";}
    storageStatus();
  }
  function persist(next){
    const text=lab.encode(next);
    if(storage){
      try{
        if(storage.getItem(lab.STORAGE_KEY)!==expectedRaw)throw new Error("Local history changed in another tab. Reload before editing.");
        storage.setItem(lab.STORAGE_KEY,text);expectedRaw=text;
      }catch(error){
        storage=null;storageProblem="Persistent write was not completed; any existing stored history was left intact. "+error.message;
      }
    }
    runs=next;storageStatus();
  }
  function option(select,value,label){const n=el("option",label);n.value=value;select.append(n);}
  function row(parent,values){
    const tr=el("tr");
    values.forEach((v,i)=>{const td=el(i===0?"th":"td");if(i===0)td.scope="row";if(typeof v==="object"&&v!==null)td.append(v);else td.textContent=String(v);tr.append(td);});parent.append(tr);return tr;
  }
  function number(id){
    const raw=$(id).value.trim();
    if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(raw)||!Number.isFinite(Number(raw)))throw RangeError("Invalid numeric field "+id);
    const v=Number(raw);if(v===0&&/[1-9]/.test(raw.split(/[eE]/)[0]))throw RangeError("Numeric field "+id+" underflowed before calculation");
    return v;
  }
  const value=id=>$(id).value;
  const checked=id=>$(id).checked;
  const family=id=>{const d=engine.definitions.find(d=>d.id===value(id));if(!d)throw RangeError("Select a distribution");return d;};
  const args=(d,prefix)=>d.params.map((_,i)=>number(prefix+i));
  const range=(mode,min,max)=>value(mode)==="manual"?[number(min),number(max)]:null;
  function capture(module){
    if(module==="explorer"){const d=family("distribution");return {family:d.id,params:args(d,"param-"),x:number("threshold"),p:number("probability"),upper:value("inverse-mode")==="upper",operation:value("plot-operation"),log:checked("log-scale")};}
    if(module==="parameters"){const d=family("pe-distribution");return {family:d.id,scenarios:[0,1,2].map(i=>args(d,"pe-param-"+i+"-")),x:number("pe-threshold"),p:number("pe-probability"),upper:value("pe-inverse-mode")==="upper",operation:value("pe-operation"),log:checked("pe-log-scale"),window:range("pe-range-mode","pe-range-min","pe-range-max"),sweepIndex:number("pe-sweep-parameter"),sweepRange:[number("pe-sweep-min"),number("pe-sweep-max")],sweepMeasure:value("pe-sweep-measure")};}
    if(module==="tail-scan"||module==="tail-inverse"){const d=family("et-distribution"),params=args(d,"et-param-");return module==="tail-scan"?{family:d.id,params,side:value("et-side"),start:number("et-min"),end:number("et-max"),count:number("et-count"),spacing:value("et-spacing")}:{family:d.id,params,exponent:number("et-exponent")};}
    if(module==="discrete"){const d=family("dd-distribution");return {family:d.id,params:args(d,"dd-param-"),x:number("dd-threshold"),p:number("dd-probability"),upper:value("dd-mode")==="upper",interval:[number("dd-interval-min"),number("dd-interval-max")],window:range("dd-window","dd-window-min","dd-window-max")};}
    if(module==="risk"){const application=value("fr-application"),indices=percentIndices[application];if(!indices)throw RangeError("Select a risk application");return {application,params:Array.from({length:application==="credit"?5:4},(_,i)=>{const v=number("fr-param-"+i);return indices.includes(i)?Number((v/100).toPrecision(12)):v;})};}
    if(module==="diagnostics")return {name:value("dg-play-function"),arguments:value("dg-play-input")};
    if(module==="comparison"){if($("cmp-detail").hidden)throw RangeError("Select an available evidence case");return {caseId:value("cmp-case"),tolerance:number("cmp-tolerance")};}
    if(module==="validation"){if($("vd-detail").hidden)throw RangeError("Select an available validation contract");return {contractId:$("vd-case").textContent};}
    throw RangeError("Unknown experiment");
  }
  function restore(r){
    const x=r.inputs,m=r.module;
    const set=(id,v)=>{$(id).value=String(v);};
    const change=(id,v)=>{set(id,v);$(id).dispatchEvent(new Event("change",{bubbles:true}));};
    const input=(id,v)=>{set(id,v);$(id).dispatchEvent(new Event("input",{bubbles:true}));};
    const setArgs=(prefix,values)=>values.forEach((v,i)=>set(prefix+i,v));
    const setWindow=(prefix,mode,window)=>{change(mode,window===null?"auto":"manual");if(window){set(prefix+"min",window[0]);set(prefix+"max",window[1]);}};
    if(m==="explorer"){
      change("distribution",x.family);setArgs("param-",x.params);set("threshold",x.x);set("probability",x.p);set("inverse-mode",x.upper?"upper":"lower");set("plot-operation",x.operation);$("log-scale").checked=x.log;change("inverse-mode",x.upper?"upper":"lower");
    }else if(m==="parameters"){
      change("pe-distribution",x.family);x.scenarios.forEach((a,i)=>setArgs("pe-param-"+i+"-",a));set("pe-threshold",x.x);set("pe-probability",x.p);set("pe-inverse-mode",x.upper?"upper":"lower");set("pe-operation",x.operation);$("pe-log-scale").checked=x.log;setWindow("pe-range-","pe-range-mode",x.window);change("pe-sweep-parameter",x.sweepIndex);set("pe-sweep-min",x.sweepRange[0]);set("pe-sweep-max",x.sweepRange[1]);set("pe-sweep-measure",x.sweepMeasure);$("pe-run").click();
    }else if(m==="tail-scan"||m==="tail-inverse"){
      change("et-distribution",x.family);setArgs("et-param-",x.params);
      if(m==="tail-scan"){set("et-side",x.side);set("et-min",x.start);set("et-max",x.end);set("et-count",x.count);set("et-spacing",x.spacing);$("et-run").click();}
      else{set("et-exponent",x.exponent);$("et-inverse-run").click();}
      // The other experiment's displayed result is stale after shared inputs
      // change; invalidate it through its normal input-change handler.
      if(m==="tail-scan")$("et-exponent").dispatchEvent(new Event("input",{bubbles:true}));
      else $("et-min").dispatchEvent(new Event("input",{bubbles:true}));
    }else if(m==="discrete"){
      change("dd-distribution",x.family);setArgs("dd-param-",x.params);set("dd-threshold",x.x);set("dd-probability",x.p);set("dd-mode",x.upper?"upper":"lower");set("dd-interval-min",x.interval[0]);set("dd-interval-max",x.interval[1]);setWindow("dd-window-","dd-window",x.window);$("dd-run").click();
    }else if(m==="risk"){
      change("fr-application",x.application);x.params.forEach((v,i)=>set("fr-param-"+i,percentIndices[x.application].includes(i)?Number((v*100).toPrecision(12)):v));$("fr-run").click();
    }else if(m==="diagnostics"){
      change("dg-play-function",x.name);input("dg-play-input",x.arguments);$("dg-play-run").click();
    }else if(m==="comparison"){
      $("cmp-reset").click();change("cmp-tolerance",x.tolerance);change("cmp-case",x.caseId);
    }else{
      $("vd-reset").click();input("vd-query",x.contractId);
      const tr=Array.from($("vd-rows").children).find(r=>r.getAttribute("data-case")===x.contractId);
      if(tr)tr.children[0].children[0].click();
      if($("vd-case").textContent!==x.contractId)throw RangeError("Selected contract cannot be restored in this interface");
    }
    window.location.hash=anchors[m];
  }
  const current=()=>runs.find(r=>r.id===selected)||null;
  function title(r){return labels[r.module]+" · "+(r.inputs.family||r.inputs.application||r.inputs.name||r.inputs.caseId||r.inputs.contractId)+" · "+r.createdAt.slice(0,19).replace("T"," ")+" UTC";}
  function clearReplay(){
    $("rr-replay-rows").replaceChildren();$("rr-replay-note").textContent="Choose Replay to calculate again with the current browser engine.";
  }
  function compareDetail(){
    const a=current(),b=runs.find(r=>r.id===compareId);
    $("rr-compare-rows").replaceChildren();
    if(!a||!b){$("rr-compare-note").textContent="Select another saved run of the same experiment type.";return;}
    const d=lab.compare(a,b);
    $("rr-compare-note").textContent="B minus A · inputs "+(d.sameInputs?"identical":"different")+" · source identities "+(d.sameRevision?"identical":"different")+" · classifications "+(d.sameStatus?"identical":"different")+". Stored values only; not a new calculation or certification.";
    for(const x of d.rows)row($("rr-compare-rows"),[x.key,fmt(x.from),fmt(x.to),fmt(x.delta),x.equal?"Same":"Different"]);
  }
  function inspect(){
    const a=current();$("rr-detail").hidden=!a;$("rr-empty").hidden=!!a;
    $("rr-replay").disabled=!a;$("rr-restore").disabled=!a;$("rr-delete").disabled=!a;
    clearReplay();$("rr-compare-select").replaceChildren();option($("rr-compare-select"),"","Select another run");
    if(!a){$("rr-detail-rows").replaceChildren();$("rr-compare-rows").replaceChildren();$("rr-inputs").textContent="";return;}
    $("rr-title").textContent=title(a);
    $("rr-provenance").textContent=(a.origin==="imported"?"Imported · untrusted stored claims":"Saved locally")+" · "+(a.revision===lab.revision?"Source identities match this Lab":"Different source identities from this Lab")+" · classification: "+a.output.status;
    $("rr-inputs").textContent=JSON.stringify(a.inputs,null,2);$("rr-revision").textContent=a.revision;
    $("rr-module-link").href="#"+anchors[a.module];$("rr-detail-rows").replaceChildren();
    for(const [k,v] of Object.entries(a.output.metrics))row($("rr-detail-rows"),[k,fmt(v)]);
    const candidates=runs.filter(r=>r.module===a.module&&r.id!==a.id);
    for(const b of candidates)option($("rr-compare-select"),b.id,title(b));
    if(!candidates.some(r=>r.id===compareId))compareId=null;
    $("rr-compare-select").value=compareId||"";compareDetail();
  }
  function render(){
    const filter=value("rr-filter"),visible=runs.filter(r=>filter==="all"||r.module===filter).sort((a,b)=>b.createdAt.localeCompare(a.createdAt)||a.id.localeCompare(b.id));
    const body=$("rr-rows");body.replaceChildren();
    $("rr-count").textContent=runs.length+" / "+lab.MAX_RUNS+" runs";
    $("rr-inventory-note").textContent=visible.length+" shown · "+runs.filter(r=>r.origin==="imported").length+" imported in total";
    $("rr-export").disabled=!runs.length;$("rr-clear").disabled=!runs.length&&storage!==null&&expectedRaw===null;
    if(!visible.some(r=>r.id===selected))selected=visible[0]?.id||null;
    for(const a of visible){
      const button=el("button",a.createdAt.slice(0,19).replace("T"," ")+" UTC","cmp-case-button");button.type="button";button.addEventListener("click",()=>{selected=a.id;compareId=null;render();});
      const tr=row(body,[button,labels[a.module],a.inputs.family||a.inputs.application||a.inputs.name||a.inputs.caseId||a.inputs.contractId,a.output.status,a.origin,a.revision===lab.revision?"Current identities":"Different identities"]);tr.setAttribute("data-selected",a.id===selected?"true":"false");
    }
    inspect();
  }
  function makeId(){
    if(typeof window.crypto?.randomUUID==="function")return window.crypto.randomUUID();
    // secure random bytes are also available on local HTTP origins in modern browsers.
    const a=new Uint8Array(16);window.crypto.getRandomValues(a);a[6]=(a[6]&15)|64;a[8]=(a[8]&63)|128;
    const h=Array.from(a,x=>x.toString(16).padStart(2,"0")).join("");return h.slice(0,8)+"-"+h.slice(8,12)+"-"+h.slice(12,16)+"-"+h.slice(16,20)+"-"+h.slice(20);
  }
  function save(){
    try{
      if(runs.length>=lab.MAX_RUNS)throw RangeError("Register full. Export and delete a run before saving another.");
      const module=value("rr-source"),r=lab.create(module,capture(module),makeId(),new Date().toISOString());
      persist([...runs,r]);selected=r.id;compareId=null;$("rr-filter").value="all";render();
      status("Run calculated and saved "+(storage?"in this browser.":"in session memory; export to retain it."));
    }catch(error){status("Run not saved: "+error.message,true);}
  }
  function replay(){
    const a=current();if(!a)return;
    $("rr-replay-rows").replaceChildren();
    try{
      const d=lab.replay(a);
      $("rr-replay-note").textContent=(d.exact?"All recorded summary values and classification reproduced exactly.":"One or more summary values or classification differ.")+" Source identities "+(d.sameRevision?"match":"differ")+". "+(a.origin==="imported"?"Imported claims are untrusted; replay only compares with the current Lab. ":"")+"This is not VBA certification.";
      for(const x of d.rows)row($("rr-replay-rows"),[x.key,fmt(x.from),fmt(x.to),fmt(x.delta),x.equal?"Same":"Different"]);
      status("Replay complete · "+d.output.status);
    }catch(error){$("rr-replay-note").textContent="Replay unavailable in this version: "+error.message;status("Replay did not complete",true);}
  }
  function exportFile(){
    try{
      const text=lab.encode(runs),url=URL.createObjectURL(new Blob([text],{type:"application/json"})),a=el("a");
      a.href=url;a.download="probability-lab-runs.json";document.body.appendChild(a);a.click();a.remove();
      window.setTimeout(()=>URL.revokeObjectURL(url),1000);status("JSON export requested. The file remains on your device.");
    }catch(error){status("Export failed: "+error.message,true);}
  }
  async function importFile(){
    const control=$("rr-import"),file=control.files?.[0];if(!file)return;
    control.disabled=true;
    try{
      if(file.size>lab.MAX_BYTES)throw RangeError("File exceeds the 1 MiB import limit");
      const incoming=lab.decode(await file.text(),true),result=lab.merge(runs,incoming);
      if(result.added)persist(result.runs);
      $("rr-filter").value="all";render();status("Import validated: "+result.added+" added, "+result.skipped+" identical duplicate(s) skipped. Imported results are untrusted.");
    }catch(error){status("Import rejected; no records changed: "+error.message,true);}
    finally{control.value="";control.disabled=false;}
  }
  for(const m of lab.modules){option($("rr-source"),m.id,m.label);option($("rr-filter"),m.id,m.label);}
  $("rr-source").value="explorer";$("rr-filter").value="all";
  $("rr-save").addEventListener("click",save);$("rr-filter").addEventListener("change",()=>{selected=null;compareId=null;render();});
  $("rr-compare-select").addEventListener("change",()=>{compareId=value("rr-compare-select")||null;compareDetail();});
  $("rr-replay").addEventListener("click",replay);
  $("rr-restore").addEventListener("click",()=>{const a=current();if(!a)return;try{lab.replay(a);restore(a);status("Inputs restored using the current Lab.");}catch(error){status("Restore failed: "+error.message,true);}});
  $("rr-delete").addEventListener("click",()=>{const a=current();if(!a)return;if(!window.confirm("Delete the selected run from this register?"))return;try{persist(runs.filter(r=>r.id!==a.id));selected=null;render();status("Selected run removed from this register.");}catch(e){status(e.message,true);}});
  $("rr-clear").addEventListener("click",()=>{if(!window.confirm("Clear all Probability Lab run history on this browser origin, including any previously unreadable register?"))return;try{const local=window.localStorage;local.removeItem(lab.STORAGE_KEY);storage=local;expectedRaw=null;storageProblem="";}catch{storage=null;storageProblem="Persistent storage could not be cleared; only the in-memory register was cleared.";}runs=[];selected=null;compareId=null;storageStatus();render();status(storage?"Local register cleared.":"Session register cleared; persistent storage could not be cleared.",!storage);});
  $("rr-export").addEventListener("click",exportFile);$("rr-import").addEventListener("change",importFile);
  loadStorage();render();$("run-register").hidden=false;
}
startRunRegister();
