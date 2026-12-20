/* Probability Lab Extreme Tails interface — MPL-2.0. */
function startExtremeTails(){
  "use strict";
  const lab=ProbabilityLabTails,engine=ProbabilityLabEngine,$=id=>document.getElementById(id);
  const names={"exact-zero":"Exact support zero","underflow":"Underflow","subnormal":"Subnormal","cancellation":"Cancellation","precision-loss":"Precision loss","resolved":"Resolved","unexpected-zero":"Unexpected direct zero","log-unavailable":"Log value unavailable"};
  const ns="http://www.w3.org/2000/svg";
  let current=engine.definitions[0],fields=[];
  const fmt=(v,n=8)=>v===-Infinity?"−∞":v===Infinity?"∞":v===null||!Number.isFinite(v)?"—":v===0?"0":Math.abs(v)<1e-4||Math.abs(v)>=1e7?v.toExponential(n-1):Number(v.toPrecision(n)).toString();
  function el(tag,text,cls){const node=document.createElement(tag);if(text!==undefined)node.textContent=text;if(cls)node.className=cls;return node;}
  function svg(parent,tag,attributes,text){const node=document.createElementNS(ns,tag);for(const [k,v] of Object.entries(attributes))node.setAttribute(k,String(v));if(text!==undefined)node.textContent=text;parent.appendChild(node);return node;}
  function cellRow(parent,values,state){
    const tr=el("tr");if(state)tr.setAttribute("data-tail-state",state);
    values.forEach((v,i)=>{const cell=el(i===0?"th":"td",String(v));if(i===0)cell.scope="row";tr.append(cell);});parent.append(tr);
  }
  function status(id,message,error=false){$(id).className=error?"status error":"status";$(id).textContent=message;}
  function read(input,label){
    input.removeAttribute("aria-invalid");const raw=input.value.trim();
    if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(raw)||!Number.isFinite(Number(raw))){input.setAttribute("aria-invalid","true");throw RangeError(label+" must be a finite number");}
    return Number(raw);
  }
  const parameters=()=>fields.map((input,i)=>read(input,current.params[i].label));
  function clearChart(message){
    const chart=$("et-chart");chart.replaceChildren();svg(chart,"title",{id:"et-chart-title"},"Extreme tail probability profile");svg(chart,"desc",{id:"et-chart-desc"},message);
  }
  function clearScan(message){
    $("et-rows").replaceChildren();$("et-summary").textContent=message;$("et-chart-note").textContent=message;
    for(const id of ["et-cancellation","et-underflow","et-subnormal"])$(id).textContent="—";
    clearChart(message);
  }
  function clearInverse(message){
    $("et-inverse-rows").replaceChildren();$("et-inverse-note").textContent=message;
    for(const id of ["et-q","et-complement"])$(id).textContent="—";
  }
  function scanDirty(){clearScan("Inputs changed. Run scan to recalculate.");status("et-status","Inputs changed · run scan");}
  function inverseDirty(){clearInverse("Inputs changed. Run inverse experiment to recalculate.");status("et-inverse-status","Inputs changed · run inverse experiment");}
  function sharedDirty(){scanDirty();inverseDirty();}
  function populate(){
    current=engine.definitions.find(d=>d.id===$("et-distribution").value);if(!current)return;
    const preset=lab.preset(current.id);
    $("et-parameters").replaceChildren();fields=current.params.map((p,i)=>{
      const wrapper=el("div"),label=el("label",p.label),input=el("input");
      input.id="et-param-"+i;label.htmlFor=input.id;input.type="number";input.value=String(preset.params[i]);input.min=String(p.min);input.max=String(p.max);input.step=p.integer?"1":"any";input.addEventListener("input",sharedDirty);wrapper.append(label,input);$("et-parameters").append(wrapper);return input;
    });
    $("et-support").textContent=current.support;
    $("et-side").value=preset.side;$("et-min").value=String(preset.start);$("et-max").value=String(preset.end);
    $("et-min").step=$("et-max").step=current.kind==="discrete"?"1":"any";
    $("et-spacing").value=preset.spacing;$("et-count").value=String(preset.count);
    $("et-exponent").value="-20";runScan();runInverse();
  }
  function plot(rows,side,spacing){
    const chart=$("et-chart"),title=current.name+" · "+(side==="upper"?"P(X > x)":"P(X ≤ x)");
    clearChart("The vertical axis is log10 probability. Solid navy: direct log-tail path; gold circles: log10 of rounded direct probability; green crosses: log10 of probability from subtraction. Missing or zero values are not plotted.");
    $("et-chart-heading").textContent=title;
    const transform=x=>spacing==="log"?Math.log10(x):x;
    const all=rows.flatMap(r=>[r.log10,r.direct>0?Math.log10(r.direct):null,r.naive>0?Math.log10(r.naive):null]).filter(Number.isFinite);
    if(!all.length){$("et-chart-note").textContent="All selected probabilities are zero or unavailable; a logarithmic plot is undefined.";return;}
    let xlo=transform(rows[0].x),xhi=transform(rows.at(-1).x);
    if(!(xhi>xlo)){xlo-=.5;xhi+=.5;}
    let ylo=Math.min(...all),yhi=Math.max(0,...all);if(!(yhi>ylo)){ylo=-1;yhi=0;}
    const l=95,r=736,t=18,b=284,w=r-l,h=b-t,X=x=>l+(transform(x)-xlo)/(xhi-xlo)*w,Y=y=>b-(y-ylo)/(yhi-ylo)*h;
    for(let i=0;i<=4;i++){
      const y=ylo+(yhi-ylo)*i/4,pos=Y(y);svg(chart,"line",{x1:l,y1:pos,x2:r,y2:pos,class:"chart-grid"});svg(chart,"text",{x:l-9,y:pos+4,"text-anchor":"end",class:"chart-text"},fmt(y,4));
      const xx=xlo+(xhi-xlo)*i/4,xp=l+(xx-xlo)/(xhi-xlo)*w;svg(chart,"line",{x1:xp,y1:t,x2:xp,y2:b,class:"chart-grid"});svg(chart,"text",{x:xp,y:b+21,"text-anchor":"middle",class:"chart-text"},fmt(spacing==="log"?10**xx:xx,4));
    }
    svg(chart,"line",{x1:l,y1:t,x2:l,y2:b,class:"chart-axis"});svg(chart,"line",{x1:l,y1:b,x2:r,y2:b,class:"chart-axis"});
    svg(chart,"text",{x:(l+r)/2,y:324,"text-anchor":"middle",class:"chart-text"},(current.kind==="discrete"?"Count k":"Threshold x")+(spacing==="log"?" · log-spaced":""));
    let path="",prev=false;
    for(const row of rows){
      if(!Number.isFinite(row.log10)){prev=false;continue;}
      const x=X(row.x),y=Y(row.log10);
      if(current.kind==="discrete")svg(chart,"circle",{cx:x,cy:y,r:2.4,fill:"#00338d"});
      else path+=(prev?"L":"M")+x+","+y;
      prev=true;
    }
    if(path)svg(chart,"path",{d:path,fill:"none",stroke:"#00338d","stroke-width":2.5,"stroke-linejoin":"round"});
    for(const row of rows){
      const x=X(row.x);
      if(row.direct>0)svg(chart,"circle",{cx:x,cy:Y(Math.log10(row.direct)),r:3,fill:"none",stroke:"#93691b","stroke-width":1.5});
      if(row.naive>0){const y=Y(Math.log10(row.naive));svg(chart,"path",{d:"M"+(x-3)+","+(y-3)+"L"+(x+3)+","+(y+3)+"M"+(x-3)+","+(y+3)+"L"+(x+3)+","+(y-3),fill:"none",stroke:"#08786f","stroke-width":1.5});}
    }
    for(const [limit,label] of [[-1022*Math.LOG10E*Math.LN2,"Minimum normal"],[Math.log10(Number.MIN_VALUE),"Minimum positive"]]){
      if(limit>ylo&&limit<yhi){const y=Y(limit);svg(chart,"line",{x1:l,y1:y,x2:r,y2:y,stroke:"#52647c","stroke-width":1,"stroke-dasharray":"5 5"});svg(chart,"text",{x:r-5,y:y-4,"text-anchor":"end",class:"chart-text"},label);}
    }
    $("et-chart-note").textContent=rows.length+" evaluated thresholds. Y-axis: log10(probability), not probability. Zero and unavailable values are omitted; exact support zeros are distinct from numerical underflow.";
  }
  function runScan(){
    clearScan("Calculating.");
    try{
      const a=parameters(),side=$("et-side").value,start=read($("et-min"),"Minimum threshold"),end=read($("et-max"),"Maximum threshold"),count=read($("et-count"),"Scan count"),spacing=$("et-spacing").value;
      const rows=lab.scan(current.id,a,side,start,end,count,spacing);
      const total=state=>rows.filter(r=>r.status===state).length;
      $("et-cancellation").textContent=String(total("cancellation")+total("precision-loss"));
      $("et-underflow").textContent=String(total("underflow"));$("et-subnormal").textContent=String(total("subnormal"));
      $("et-summary").textContent="Exact support zeros: "+total("exact-zero")+" · unexpected zeros: "+total("unexpected-zero")+" · unavailable log values: "+total("log-unavailable")+".";
      rows.forEach(r=>cellRow($("et-rows"),[fmt(r.x),fmt(r.direct),fmt(r.naive),fmt(r.log10),fmt(r.relative),fmt(r.logDelta),names[r.status]],r.status));
      plot(rows,side,spacing);status("et-status","Scan complete · "+rows.length+" distinct thresholds");
    }catch(error){clearScan("No results: "+error.message);status("et-status",error.message,true);}
  }
  function runInverse(){
    clearInverse("Calculating.");
    try{
      const a=parameters(),exponent=read($("et-exponent"),"log10(q)"),r=lab.inverse(current.id,a,exponent);
      $("et-q").textContent=fmt(r.q)+(r.q===0?" (rounded)":"");$("et-complement").textContent=fmt(r.p,17)+(r.p===1?" (rounded)":"");
      const values=[["Direct q → browser inverse",r.direct,r.directAttained],["1 − q → lower-tail inverse",r.naive,r.naiveAttained],["log10(q) → extended inverse",r.logQuantile,r.logAttained]];
      for(const [label,x,attained] of values)cellRow($("et-inverse-rows"),[label,fmt(x,12),attained?fmt(attained.log10,12):"—",attained&&!r.discrete?fmt(attained.logError):"—"]);
      $("et-inverse-note").textContent="Target log10(q): "+fmt(exponent)+". "+(r.directVba?"A direct inverse-survival VBA API exists for this family. ":"No direct inverse-survival VBA API is mapped for this family. ")+(r.discrete?"For discrete thresholds the attained tail need not equal q; the target defines a jump, not an equality. ":"The last column is absolute error in natural-log probability, not error in x. ")+(r.notes.join(". ")||"All selected browser routes available")+".";
      status("et-inverse-status","Inverse experiment complete");
    }catch(error){clearInverse("No results: "+error.message);status("et-inverse-status",error.message,true);}
  }
  for(const kind of ["continuous","discrete"]){
    const group=el("optgroup");group.label=kind==="continuous"?"Continuous":"Discrete";
    for(const d of engine.definitions.filter(d=>d.kind===kind)){const option=el("option",d.name);option.value=d.id;group.append(option);}
    $("et-distribution").append(group);
  }
  $("et-distribution").addEventListener("change",populate);$("et-reset").addEventListener("click",populate);
  for(const id of ["et-min","et-max","et-count"])$(id).addEventListener("input",scanDirty);
  for(const id of ["et-side","et-spacing"])$(id).addEventListener("change",scanDirty);
  $("et-exponent").addEventListener("input",inverseDirty);$("et-run").addEventListener("click",runScan);$("et-inverse-run").addEventListener("click",runInverse);
  $("et-distribution").value="normal-standard";populate();$("extreme-tails").hidden=false;
}
startExtremeTails();
