/* Probability Lab discrete experiments interface — MPL-2.0. */
function startDiscreteLab(){
  "use strict";
  const lab=ProbabilityLabDiscrete,engine=ProbabilityLabEngine,$=id=>document.getElementById(id);
  const ns="http://www.w3.org/2000/svg";
  let current=lab.families.find(d=>d.id==="binomial"),fields=[];
  const fmt=(v,n=8)=>v===Infinity?"∞":v===-Infinity?"−∞":v===null||!Number.isFinite(v)?"—":v===0?"0":Math.abs(v)<1e-4||Math.abs(v)>=1e7?v.toExponential(n-1):Number(v.toPrecision(n)).toString();
  function el(tag,text,cls){const node=document.createElement(tag);if(text!==undefined)node.textContent=text;if(cls)node.className=cls;return node;}
  function svg(parent,tag,attrs,text){const n=document.createElementNS(ns,tag);for(const [k,v] of Object.entries(attrs))n.setAttribute(k,String(v));if(text!==undefined)n.textContent=text;parent.appendChild(n);return n;}
  function row(parent,values){const tr=el("tr");values.forEach((v,i)=>{const cell=el(i===0?"th":"td",String(v));if(i===0)cell.scope="row";tr.append(cell);});parent.append(tr);}
  function chartReset(chart,title,description){
    chart.replaceChildren();svg(chart,"title",{id:chart.id+"-title"},title);svg(chart,"desc",{id:chart.id+"-desc"},description);
  }
  function status(message,error=false){$("dd-status").className=error?"status error":"status";$("dd-status").textContent=message;}
  function clear(message){
    for(const id of ["dd-event-rows","dd-jump-rows","dd-moment-rows","dd-interval-rows"])$(id).replaceChildren();
    for(const id of ["dd-mean","dd-variance","dd-quantile","dd-logmass"])$(id).textContent="—";
    chartReset($("dd-pmf-chart"),"Discrete probability mass",message);
    chartReset($("dd-tail-chart"),"Discrete cumulative probability",message);
    for(const id of ["dd-event-note","dd-jump-note","dd-plot-note","dd-interval-note"])$(id).textContent=message;
  }
  function dirty(){clear("Inputs changed. Run experiment to recalculate.");status("Inputs changed · run experiment");}
  function read(input,label){
    input.removeAttribute("aria-invalid");const raw=input.value.trim();
    if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(raw)||!Number.isFinite(Number(raw))){input.setAttribute("aria-invalid","true");throw RangeError(label+" must be a finite number");}
    return Number(raw);
  }
  function populate(){
    current=lab.families.find(d=>d.id===$("dd-distribution").value);if(!current)return;
    const preset=lab.preset(current.id);
    $("dd-parameters").replaceChildren();fields=current.params.map((p,i)=>{
      const wrapper=el("div"),label=el("label",p.label),input=el("input");
      input.id="dd-param-"+i;label.htmlFor=input.id;input.type="number";input.value=String(preset.params[i]);input.min=String(p.min);input.max=String(p.max);input.step=p.integer?"1":"any";input.addEventListener("input",dirty);wrapper.append(label,input);$("dd-parameters").append(wrapper);return input;
    });
    $("dd-preset").textContent=preset.note;$("dd-support").textContent=current.support;
    $("dd-threshold").value=String(preset.x);$("dd-probability").value=String(preset.p);$("dd-mode").value="lower";
    $("dd-interval-min").value=String(preset.interval[0]);$("dd-interval-max").value=String(preset.interval[1]);
    $("dd-window").value="auto";$("dd-window-fields").hidden=true;$("dd-window-min").value="";$("dd-window-max").value="";
    const range=engine.probabilityRange(current.id);
    $("dd-probability-help").textContent="Preview inverse range: "+fmt(range[0])+" ≤ probability "+(range[0]===1e-300?"< 1.":"≤ 1 − 1e-12.");
    run();
  }
  function axes(chart,start,end,yMax,label){
    const l=76,r=732,t=20,b=247,w=r-l,h=b-t,lo=start-.5,hi=end+.5;
    const X=x=>l+(x-lo)/(hi-lo)*w,Y=y=>b-y/yMax*h;
    for(let i=0;i<=4;i++){
      const y=yMax*i/4,pos=Y(y);svg(chart,"line",{x1:l,y1:pos,x2:r,y2:pos,class:"chart-grid"});svg(chart,"text",{x:l-9,y:pos+4,"text-anchor":"end",class:"chart-text"},fmt(y,4));
    }
    const ticks=new Set();for(let i=0;i<=4;i++)ticks.add(Math.round(start+(end-start)*i/4));
    for(const k of ticks){const x=X(k);svg(chart,"line",{x1:x,y1:t,x2:x,y2:b,class:"chart-grid"});svg(chart,"text",{x,y:b+21,"text-anchor":"middle",class:"chart-text"},fmt(k,6));}
    svg(chart,"line",{x1:l,y1:t,x2:l,y2:b,class:"chart-axis"});svg(chart,"line",{x1:l,y1:b,x2:r,y2:b,class:"chart-axis"});svg(chart,"text",{x:(l+r)/2,y:286,"text-anchor":"middle",class:"chart-text"},label);
    return {X,Y,t,b,l,r};
  }
  function markers(chart,frame,profile,x,q){
    const {X,t,b}=frame;
    if(profile.thresholdVisible)svg(chart,"line",{x1:X(x),x2:X(x),y1:t,y2:b,stroke:"#93691b","stroke-width":1.8,"stroke-dasharray":"3 4"});
    if(profile.quantileVisible)svg(chart,"line",{x1:X(q.k),x2:X(q.k),y1:t,y2:b,stroke:"#08786f","stroke-width":2,"stroke-dasharray":"8 4"});
  }
  function plot(profile,x,q,a){
    const pmf=$("dd-pmf-chart"),tail=$("dd-tail-chart"),measure=q.upper?"survival":"cdf",probLabel=q.upper?"S(k) = P(X > k)":"F(k) = P(X ≤ k)";
    chartReset(pmf,current.name+" · integer probability mass","One stem per consecutive integer. The dotted gold line is the selected event threshold; the dashed green line is the quantile.");
    chartReset(tail,current.name+" · "+probLabel,"Right-continuous step function. The horizontal dashed line is the target probability. The detail table reports adjacent values and the smaller-tail bracket.");
    const max=Math.max(...profile.rows.map(r=>r.pmf)),ymax=max>0?Math.min(1,max*1.08):1;
    const frame=axes(pmf,profile.start,profile.end,ymax,"Integer count k");
    for(const p of profile.rows){
      const xx=frame.X(p.k),yy=frame.Y(p.pmf);
      svg(pmf,"line",{x1:xx,x2:xx,y1:frame.b,y2:yy,stroke:"#00338d","stroke-width":1.7});
      svg(pmf,"circle",{cx:xx,cy:yy,r:profile.rows.length>75?1.8:3,fill:"#00338d"});
    }
    markers(pmf,frame,profile,x,q);
    const f=axes(tail,profile.start,profile.end,1,"Integer count k");
    const previous=engine.evaluate(current.id,a,profile.start-1)[measure];
    let path="M"+f.X(profile.start-.5)+","+f.Y(previous);
    for(const r of profile.rows){const xx=f.X(r.k),yy=f.Y(r[measure]);path+="H"+xx+"V"+yy;}
    path+="H"+f.X(profile.end+.5);
    svg(tail,"path",{d:path,fill:"none",stroke:"#00338d","stroke-width":2.5,"stroke-linejoin":"round"});
    svg(tail,"line",{x1:f.l,x2:f.r,y1:f.Y(q.p),y2:f.Y(q.p),stroke:"#52647c","stroke-width":1.5,"stroke-dasharray":"5 5"});
    if(profile.quantileVisible){
      svg(tail,"circle",{cx:f.X(q.k),cy:f.Y(q.at[measure]),r:4.5,fill:"#08786f",stroke:"white","stroke-width":1});
    }
    markers(tail,f,profile,x,q);
    $("dd-plot-note").textContent=profile.rows.length+" consecutive integer counts ("+profile.start+" to "+profile.end+"). "+(profile.thresholdVisible?"Gold dotted: event threshold. ":"Event threshold outside the plot. ")+(profile.quantileVisible?"Green dashed: quantile. ":"Quantile outside the plot. ")+"Horizontal grey: requested probability. Finite display window, not the whole support. Tiny probability differences can be indistinguishable on a linear axis; inspect the bracket table.";
  }
  function run(){
    clear("Calculating.");
    try{
      const a=fields.map((f,i)=>read(f,current.params[i].label));
      const x=read($("dd-threshold"),"Event threshold"),p=read($("dd-probability"),"Probability"),upper=$("dd-mode").value==="upper";
      const m=lab.moments(current.id,a),e=lab.events(current.id,a,x),q=lab.quantile(current.id,a,p,upper);
      const mode=$("dd-window").value,manual=mode==="manual"?[read($("dd-window-min"),"Plot minimum"),read($("dd-window-max"),"Plot maximum")]:null;
      const profile=lab.profile(current.id,a,x,q,mode,manual),f=lab.formulas(current.id,a,p);
      const [supportLo,supportHi]=lab.support(current.id,a);$("dd-support").textContent="Integer k: "+fmt(supportLo)+" to "+fmt(supportHi);
      $("dd-mean").textContent=fmt(m.mean);$("dd-variance").textContent=fmt(m.variance);$("dd-quantile").textContent=fmt(q.k);
      $("dd-logmass").textContent=fmt(e.logMass,12);
      for(const r of e.rows)row($("dd-event-rows"),[r.label,fmt(r.value,12),r.reason,r.formula||"—"]);
      row($("dd-event-rows"),["ln P(X = x)",fmt(e.logMass,12),e.massState,e.logFormula||"—"]);
      $("dd-event-note").textContent="floor(x) = "+e.floor+"; ceil(x) − 1 = "+e.previous+". "+(e.integer?"For integer x, strict and inclusive events differ by its probability mass.":"At a non-integer x the point mass is zero; strict and inclusive events coincide.")+" Exact support extensions are mathematical values, not executions of out-of-domain VBA calls.";
      for(const [name,value,formula] of [["Mean",m.mean,f.mean],["Variance",m.variance,f.variance],["Standard deviation",m.stdDev,f.stdDev]])row($("dd-moment-rows"),[name,fmt(value,12),formula]);
      for(const [name,values] of [["k − 1",q.prev],["k",q.at]])row($("dd-jump-rows"),[name,name==="k"?fmt(q.k):fmt(q.k-1),fmt(values.cdf,17),fmt(values.survival,17),fmt(q.right?values.survival:values.cdf,17)]);
      $("dd-jump-note").textContent=q.state+". Target: "+(upper?"S(k) ≤ q":"F(k) ≥ p")+" at the smallest integer. Smaller-tail check: "+(q.right?"S(k−1) > "+fmt(q.small,17)+" ≥ S(k)":"F(k−1) < "+fmt(q.small,17)+" ≤ F(k)")+". "+q.note+(q.formula?" Worksheet example: "+q.formula:"");
      plot(profile,x,q,a);
      try{
        const low=read($("dd-interval-min"),"Interval minimum"),high=read($("dd-interval-max"),"Interval maximum"),i=lab.interval(current.id,a,low,high);
        for(const [name,value] of [["Direct mass sum (log-sum-exp)",i.value],["CDF difference F(b) − F(a−1)",i.cdfDifference],["Survival difference S(a−1) − S(b)",i.survivalDifference],["Natural log of direct mass",i.log]])row($("dd-interval-rows"),[name,fmt(value,12)]);
        $("dd-interval-note").textContent=(i.count?"Clipped integer interval ["+i.first+", "+i.last+"]; "+i.count+" terms. ":"No support integers in the interval. ")+i.status+". Differences use the same clipped endpoints. Subtraction may lose a tiny interval probability.";
        status("Experiment complete · "+profile.rows.length+" plotted counts");
      }catch(error){$("dd-interval-note").textContent="Interval unavailable: "+error.message;status("Events and quantile complete; interval requires correction.");}
    }catch(error){clear("No results: "+error.message);status(error.message,true);}
  }
  for(const d of lab.families){const opt=el("option",d.name);opt.value=d.id;$("dd-distribution").append(opt);}
  $("dd-distribution").addEventListener("change",populate);$("dd-reset").addEventListener("click",populate);$("dd-run").addEventListener("click",run);
  for(const id of ["dd-threshold","dd-probability","dd-interval-min","dd-interval-max","dd-window-min","dd-window-max"])$(id).addEventListener("input",dirty);
  $("dd-mode").addEventListener("change",dirty);
  $("dd-window").addEventListener("change",()=>{$("dd-window-fields").hidden=$("dd-window").value!=="manual";dirty();});
  $("dd-distribution").value="binomial";populate();$("discrete").hidden=false;
}
startDiscreteLab();
