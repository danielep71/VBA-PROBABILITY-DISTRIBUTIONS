/* Probability Lab Parameter Effects interface — MPL-2.0. */
function startParameterLab(){
  "use strict";
  const lab=ProbabilityLabParameters,engine=ProbabilityLabEngine,$=id=>document.getElementById(id);
  const names=["A · Baseline","B · Alternative","C · Alternative"],colors=["#00338d","#93691b","#08786f"],dashes=["","8 4","2 4"];
  const ns="http://www.w3.org/2000/svg";
  let current=lab.selectable.find(d=>d.id==="normal"),fields=[];
  const fmt=(v,d=7)=>v===Infinity?"∞":v===null||!Number.isFinite(v)?"—":v===0?"0":Math.abs(v)<1e-4||Math.abs(v)>=1e7?v.toExponential(d-1):Number(v.toPrecision(d)).toString();
  function el(tag,text,cls){const n=document.createElement(tag);if(text!==undefined)n.textContent=text;if(cls)n.className=cls;return n;}
  function svg(parent,tag,attrs,text){const n=document.createElementNS(ns,tag);for(const [k,v] of Object.entries(attrs))n.setAttribute(k,String(v));if(text!==undefined)n.textContent=text;parent.appendChild(n);return n;}
  function resetChart(chart,title,description){chart.replaceChildren();svg(chart,"title",{id:chart.id+"-title"},title);svg(chart,"desc",{id:chart.id+"-desc"},description);}
  function read(input,label){
    input.removeAttribute("aria-invalid");const raw=input.value.trim();
    if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(raw)||!Number.isFinite(Number(raw))){input.setAttribute("aria-invalid","true");throw RangeError(label+" must be a finite number");}
    return Number(raw);
  }
  function status(message,error=false){$("pe-status").className=error?"status error":"status";$("pe-status").textContent=message;}
  function clear(message){
    $("pe-results").replaceChildren();$("pe-sweep-results").replaceChildren();$("pe-legend").replaceChildren();
    resetChart($("pe-chart"),"Scenario comparison",message);
    resetChart($("pe-sweep-chart"),"Parameter sweep",message);
    $("pe-chart-note").textContent=message;$("pe-sweep-note").textContent=message;
  }
  function dirty(){clear("Inputs changed. Run comparison to recalculate.");status("Inputs changed · run comparison");}
  function cells(parent,values){
    const row=el("tr");values.forEach((v,i)=>{const c=el(i===0?"th":"td",String(v));if(i===0)c.scope="row";row.append(c);});parent.append(row);
  }
  function sweepBounds(){
    const i=Number($("pe-sweep-parameter").value),p=current.params[i];
    const a=fields.map(row=>Number(row[i].value)).filter(Number.isFinite);
    let lo=a.length?Math.min(...a):p.initial,hi=a.length?Math.max(...a):p.initial;
    if(lo===hi){const step=p.integer?1:Math.max(Math.abs(lo)*.25,.1);lo=Math.max(p.min,lo-step);hi=Math.min(p.max,hi+step);}
    if(p.integer){lo=Math.ceil(lo);hi=Math.floor(hi);}
    $("pe-sweep-min").value=String(lo);$("pe-sweep-max").value=String(hi);
    for(const id of ["pe-sweep-min","pe-sweep-max"]){const f=$(id);f.min=String(p.min);f.max=String(p.max);f.step=p.integer?"1":"any";}
    $("pe-sweep-help").textContent="Preview range: "+p.min+" to "+p.max+(p.integer?" · integers only":"")+"; other parameters held at scenario A.";
  }
  function populate(){
    current=lab.selectable.find(d=>d.id===$("pe-distribution").value);if(!current)return;
    const preset=lab.preset(current.id);
    $("pe-preset-note").textContent="Preset: "+preset.label+". The initial scenarios vary one parameter; all parameters are editable.";
    $("pe-scenarios").replaceChildren();fields=[];
    for(let i=0;i<3;i++){
      const box=el("fieldset",undefined,"pe-scenario"),legend=el("legend",names[i]);box.setAttribute("data-scenario",String(i));box.append(legend);
      const inputs=current.params.map((p,j)=>{
        const wrapper=el("div",undefined,"pe-field"),l=el("label",p.label),input=el("input");
        input.id="pe-param-"+i+"-"+j;l.htmlFor=input.id;input.type="number";input.value=String(preset.scenarios[i][j]);input.min=String(p.min);input.max=String(p.max);input.step=p.integer?"1":"any";
        input.addEventListener("input",dirty);wrapper.append(l,input);box.append(wrapper);return input;
      });fields.push(inputs);$("pe-scenarios").append(box);
    }
    $("pe-threshold").value=String(preset.x);$("pe-threshold").step=current.kind==="discrete"?"1":"any";
    $("pe-probability").value=String(preset.p);$("pe-inverse-mode").value="lower";$("pe-operation").value="density";$("pe-log-scale").checked=false;
    $("pe-range-mode").value="auto";$("pe-range-fields").hidden=true;$("pe-range-min").value="";$("pe-range-max").value="";
    const range=engine.probabilityRange(current.id);
    $("pe-probability-help").textContent="Inverse preview range: "+fmt(range[0])+" ≤ probability "+(range[0]===1e-300?"< 1":"≤ 1 − 1e-12")+".";
    $("pe-sweep-parameter").replaceChildren();
    current.params.forEach((p,i)=>{const option=el("option",p.label);option.value=String(i);$("pe-sweep-parameter").append(option);});
    $("pe-sweep-parameter").value=String(preset.scenarios[0].findIndex((a,i)=>a!==preset.scenarios[2][i]));
    $("pe-sweep-measure").value="survival";sweepBounds();run();
  }
  function axes(chart,xlo,xhi,ylo,yhi,xLabel,log){
    const l=95,r=736,t=18,b=284,w=r-l,h=b-t,X=x=>l+(x-xlo)/(xhi-xlo)*w,Y=y=>b-(y-ylo)/(yhi-ylo)*h;
    for(let i=0;i<=4;i++){
      const yy=ylo+(yhi-ylo)*i/4,pos=Y(yy);svg(chart,"line",{x1:l,y1:pos,x2:r,y2:pos,class:"chart-grid"});svg(chart,"text",{x:l-9,y:pos+4,"text-anchor":"end",class:"chart-text"},log?"10^"+fmt(yy,4):fmt(yy,5));
      const xx=xlo+(xhi-xlo)*i/4,xp=X(xx);svg(chart,"line",{x1:xp,y1:t,x2:xp,y2:b,class:"chart-grid"});svg(chart,"text",{x:xp,y:b+21,"text-anchor":"middle",class:"chart-text"},fmt(xx,5));
    }
    svg(chart,"line",{x1:l,y1:t,x2:l,y2:b,class:"chart-axis"});svg(chart,"line",{x1:l,y1:b,x2:r,y2:b,class:"chart-axis"});svg(chart,"text",{x:(l+r)/2,y:324,"text-anchor":"middle",class:"chart-text"},xLabel);
    return {X,Y,t,b};
  }
  function point(chart,x,y,i,color){
    if(i===1)svg(chart,"rect",{x:x-2.7,y:y-2.7,width:5.4,height:5.4,fill:color});
    else if(i===2)svg(chart,"path",{d:"M"+x+","+(y-3.5)+"L"+(x+3.5)+","+(y+3)+"L"+(x-3.5)+","+(y+3)+"Z",fill:color});
    else svg(chart,"circle",{cx:x,cy:y,r:2.7,fill:color});
  }
  function drawComparison(profile,threshold,operation,log){
    const chart=$("pe-chart"),label=operation==="density"?(profile.discrete?"Probability mass":"Probability density"):operation==="cdf"?"Cumulative probability":"Survival probability";
    resetChart(chart,current.name+" · "+label,"Three scenarios share x and y scales. A is baseline. "+(log?"Logarithmic vertical axis. ":"")+"Numerical results are in the comparison table.");
    $("pe-chart-heading").textContent=current.name+" · "+label;
    const transform=y=>Number.isFinite(y)&&(!log||y>0)?(log?Math.log10(y):y):null;
    const ys=profile.series.flatMap(s=>s.points.map(p=>transform(p.y))).filter(y=>y!==null&&Number.isFinite(y));
    if(!ys.length){$("pe-chart-note").textContent="No finite values in this plot window for the selected axis.";return;}
    let ylo=log?Math.floor(Math.min(...ys)):0,yhi=log?Math.ceil(Math.max(...ys)):operation==="density"?Math.max(...ys)*1.06:1;
    if(!Number.isFinite(yhi))yhi=Math.max(...ys);
    if(!(yhi>ylo)){if(log)ylo=yhi-1;else yhi=1;}
    const xlo=profile.discrete?profile.lo-.5:profile.lo,xhi=profile.discrete?profile.hi+.5:profile.hi;
    const {X,Y,t,b}=axes(chart,xlo,xhi,ylo,yhi,profile.discrete?"Integer threshold k":"Threshold x",log);
    const pointsOnly=profile.discrete&&(operation==="density"||profile.sampled);
    profile.series.forEach((s,i)=>{
      let path="",prev=false;
      for(const p of s.points){
        const y=transform(p.y);if(y===null){prev=false;continue;}
        const xx=X(p.x),yy=Y(y);
        if(pointsOnly)point(chart,xx,yy,i,colors[i]);
        else if(!prev)path+="M"+xx+","+yy;
        else if(profile.discrete)path+="H"+xx+"V"+yy;
        else path+="L"+xx+","+yy;
        prev=true;
      }
      if(path)svg(chart,"path",{d:path,fill:"none",stroke:colors[i],"stroke-width":2.4,"stroke-dasharray":dashes[i],"stroke-linejoin":"round"});
      const item=el("span",undefined,"pe-key");item.setAttribute("data-scenario",String(i));item.append(el("span",["●","■","▲"][i],"pe-symbol"),el("span",names[i]));$("pe-legend").append(item);
    });
    if(profile.thresholdVisible)svg(chart,"line",{x1:X(threshold),x2:X(threshold),y1:t,y2:b,stroke:"#52647c","stroke-width":1.5,"stroke-dasharray":"5 5"});
    $("pe-chart-note").textContent=profile.pointCount+" shared sampled abscissae. "+(profile.sampled?"Large integer support is sampled; no interpolation between sparse points. ":"")+(profile.thresholdVisible?"Grey marker: selected threshold. ":"Threshold outside displayed window. ")+(log?"Zeros and infinite densities are omitted from logarithmic axes.":"Infinite endpoint densities are omitted.");
  }
  function drawSweep(rows,measure,parameter){
    const chart=$("pe-sweep-chart"),label=measure==="quantile"?"Quantile":measure==="survival"?"Survival probability":"Cumulative probability";
    resetChart(chart,parameter+" · "+label,"One-factor sensitivity; other parameters held fixed at baseline A. Missing or unresolved values are not plotted.");
    const values=rows.map(r=>({x:r.value,y:r.error||(measure==="quantile"&&!r.quantileResolved)?null:r[measure]}));
    const valid=values.filter(p=>p.y!==null&&Number.isFinite(p.y));
    if(!valid.length){$("pe-sweep-note").textContent="No resolved points for this measure.";return;}
    let lo=rows[0].value,hi=rows.at(-1).value;if(!(hi>lo)){const gap=Math.max(.5,Math.abs(lo)*.01);lo-=gap;hi+=gap;}
    let ylo=measure==="quantile"?Math.min(...valid.map(p=>p.y)):0,yhi=measure==="quantile"?Math.max(...valid.map(p=>p.y)):1;
    if(!(yhi>ylo)){const gap=Math.max(.5,Math.abs(ylo)*.01);ylo-=gap;yhi+=gap;}
    const {X,Y}=axes(chart,lo,hi,ylo,yhi,parameter,false);
    // Markers only: no assumption of interpolation between evaluated values,
    // especially for integer parameters and discrete quantiles.
    for(const p of valid)svg(chart,"circle",{cx:X(p.x),cy:Y(p.y),r:4.2,fill:"#00338d"});
    $("pe-sweep-note").textContent=valid.length+" / "+rows.length+" resolved points plotted. Markers are finite evaluations, not a derivative or interpolated curve.";
  }
  function run(){
    clear("Calculating comparison.");
    try{
      const scenarios=fields.map((row,i)=>row.map((f,j)=>read(f,names[i]+" "+current.params[j].label)));
      const x=read($("pe-threshold"),"Threshold"),p=read($("pe-probability"),"Probability"),upper=$("pe-inverse-mode").value==="upper";
      const operation=$("pe-operation").value,manual=$("pe-range-mode").value==="manual"?[read($("pe-range-min"),"Plot minimum"),read($("pe-range-max"),"Plot maximum")]:null;
      const rows=lab.compare(current.id,scenarios,x,p,upper);
      const profile=lab.profile(current.id,scenarios,x,operation,manual);
      $("pe-results-caption").textContent="At x = "+fmt(x)+" · "+(upper?"upper-tail q = ":"lower-tail p = ")+fmt(p)+". Differences relative to scenario A.";
      rows.forEach(r=>cells($("pe-results"),[r.name,r.params.map(v=>fmt(v)).join(" / "),fmt(r.density),fmt(r.cdf),fmt(r.survival),fmt(r.quantile),fmt(r.deltaSurvival),fmt(r.survivalMultiple),fmt(r.deltaQuantile),r.notes.join("; ")||"—"]));
      drawComparison(profile,x,operation,$("pe-log-scale").checked);
      // A sweep error does not invalidate the valid scenario comparison.
      try{
        const i=Number($("pe-sweep-parameter").value),lo=read($("pe-sweep-min"),"Sweep minimum"),hi=read($("pe-sweep-max"),"Sweep maximum");
        const sweep=lab.sweep(current.id,scenarios[0],i,lo,hi,x,p,upper);
        sweep.forEach(r=>cells($("pe-sweep-results"),[fmt(r.value),fmt(r.cdf),fmt(r.survival),fmt(r.quantile),r.error||r.notes.join("; ")||"—"]));
        drawSweep(sweep,$("pe-sweep-measure").value,current.params[i].label);
        status("Comparison complete · "+sweep.filter(r=>!r.error).length+" / "+sweep.length+" sweep inputs valid");
      }catch(e){$("pe-sweep-note").textContent="Sweep unavailable: "+e.message;status("Comparison complete; sweep requires correction.");}
    }catch(e){clear("No results: "+e.message);status(e.message,true);}
  }
  for(const kind of ["continuous","discrete"]){
    const group=el("optgroup");group.label=kind==="continuous"?"Continuous":"Discrete";
    lab.selectable.filter(d=>d.kind===kind).forEach(d=>{const option=el("option",d.name);option.value=d.id;group.append(option);});$("pe-distribution").append(group);
  }
  $("pe-distribution").addEventListener("change",populate);$("pe-reset").addEventListener("click",populate);$("pe-run").addEventListener("click",run);
  $("pe-sweep-parameter").addEventListener("change",()=>{sweepBounds();dirty();});
  $("pe-range-mode").addEventListener("change",()=>{$("pe-range-fields").hidden=$("pe-range-mode").value!=="manual";dirty();});
  for(const id of ["pe-threshold","pe-probability","pe-range-min","pe-range-max","pe-sweep-min","pe-sweep-max"])$(id).addEventListener("input",dirty);
  for(const id of ["pe-inverse-mode","pe-operation","pe-log-scale","pe-sweep-measure"])$(id).addEventListener("change",dirty);
  $("pe-distribution").value="normal";populate();$("parameter-effects").hidden=false;
}
startParameterLab();
