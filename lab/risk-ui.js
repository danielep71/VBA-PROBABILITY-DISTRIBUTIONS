/* Probability Lab financial risk application interface — MPL-2.0. */
function startRiskLab(){
  "use strict";
  const lab=ProbabilityLabRisk,$=id=>document.getElementById(id);
  const ns="http://www.w3.org/2000/svg";
  const config={
    market:[["Mean loss", -1e9,1e9,1],["Loss standard deviation",1,1e9,1],["Confidence (%)",90,99.99,.01],["Student t degrees of freedom",2.1,100,.1]],
    credit:[["Number of obligors",1,2000,1],["PD (%)",.1,99.9,.1],["EAD per obligor",1,1e9,1],["LGD (%)",0,100,.1],["Confidence (%)",90,99.99,.01]],
    operational:[["Poisson frequency λ",.1,8,.1],["Gamma severity shape",.25,2,.05],["Gamma severity scale",1,1e8,1],["Confidence (%)",90,99.99,.01]],
    model:[["Mean loss",-1e9,1e9,1],["Loss standard deviation",1,1e9,1],["Student t degrees of freedom",2.1,100,.1],["Confidence (%)",90,99.99,.01]]
  };
  const percentageIndices={market:[2],credit:[1,3,4],operational:[3],model:[3]};
  let current="market",fields=[];
  const fmt=(v,n=8)=>v===null||!Number.isFinite(v)?"—":v===0?"0":Math.abs(v)<1e-4||Math.abs(v)>=1e11?v.toExponential(n-1):Number(v.toPrecision(n)).toLocaleString("en-US",{maximumFractionDigits:12});
  const money=v=>v===null||!Number.isFinite(v)?"—":v.toLocaleString("en-US",{maximumFractionDigits:2});
  const percent=v=>fmt(v*100,8)+"%";
  const el=(tag,text,cls)=>{const node=document.createElement(tag);if(text!==undefined)node.textContent=text;if(cls)node.className=cls;return node;};
  function svg(parent,tag,attrs,text){
    const node=document.createElementNS(ns,tag);for(const [k,v] of Object.entries(attrs))node.setAttribute(k,String(v));if(text!==undefined)node.textContent=text;parent.appendChild(node);return node;
  }
  function chartReset(title,desc){
    const chart=$("fr-chart");chart.replaceChildren();svg(chart,"title",{id:"fr-chart-title"},title);svg(chart,"desc",{id:"fr-chart-desc"},desc);return chart;
  }
  function status(message,error=false){$("fr-status").className=error?"status error":"status";$("fr-status").textContent=message;}
  function clear(message){
    $("fr-rows").replaceChildren();$("fr-head").replaceChildren();
    for(let i=0;i<4;i++){ $("fr-label-"+i).textContent="Result";$("fr-value-"+i).textContent="—";}
    $("fr-diagnostics").textContent=message;$("fr-formulas").textContent="—";$("fr-chart-note").textContent=message;
    chartReset("Financial risk chart",message);
  }
  function dirty(){clear("Inputs changed. Run the application to recalculate.");status("Inputs changed · run application");}
  function read(input,label){
    input.removeAttribute("aria-invalid");const raw=input.value.trim();
    if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(raw)||!Number.isFinite(Number(raw))){input.setAttribute("aria-invalid","true");throw RangeError(label+" must be a finite number");}
    return Number(raw);
  }
  function populate(){
    current=$("fr-application").value;const p=lab.preset(current);
    $("fr-preset").textContent=p.note;$("fr-parameters").replaceChildren();fields=config[current].map(([label,min,max,step],i)=>{
      const wrapper=el("div"),l=el("label",label),input=el("input");
      input.id="fr-param-"+i;l.htmlFor=input.id;input.type="number";input.value=String(percentageIndices[current].includes(i)?Number((p.params[i]*100).toPrecision(12)):p.params[i]);input.min=String(min);input.max=String(max);input.step=String(step);input.addEventListener("input",dirty);
      wrapper.append(l,input);$("fr-parameters").append(wrapper);return input;
    });run();
  }
  function metrics(items){items.forEach(([label,value],i)=>{$("fr-label-"+i).textContent=label;$("fr-value-"+i).textContent=value;});}
  function table(head,rows){
    const h=el("tr");head.forEach(v=>{const cell=el("th",v);cell.scope="col";h.append(cell);});$("fr-head").append(h);
    rows.forEach(values=>{const tr=el("tr");values.forEach((v,i)=>{const cell=el(i===0?"th":"td",String(v));if(i===0)cell.scope="row";tr.append(cell);});$("fr-rows").append(tr);});
  }
  function axes(chart,x0,x1,y0,y1,xLabel,yFormat=fmt,xFormat=fmt){
    const l=95,r=732,t=22,b=250,w=r-l,h=b-t;
    const X=x=>l+(x-x0)/(x1-x0)*w,Y=y=>b-(y-y0)/(y1-y0)*h;
    for(let i=0;i<=4;i++){
      const y=y0+(y1-y0)*i/4,pos=Y(y);svg(chart,"line",{x1:l,y1:pos,x2:r,y2:pos,class:"chart-grid"});svg(chart,"text",{x:l-9,y:pos+4,"text-anchor":"end",class:"chart-text"},yFormat(y,4));
      const x=x0+(x1-x0)*i/4,xp=X(x);svg(chart,"line",{x1:xp,y1:t,x2:xp,y2:b,class:"chart-grid"});svg(chart,"text",{x:xp,y:b+21,"text-anchor":"middle",class:"chart-text"},xFormat(x,5));
    }
    svg(chart,"line",{x1:l,y1:t,x2:l,y2:b,class:"chart-axis"});svg(chart,"line",{x1:l,y1:b,x2:r,y2:b,class:"chart-axis"});svg(chart,"text",{x:(l+r)/2,y:294,"text-anchor":"middle",class:"chart-text"},xLabel);
    return {X,Y,t,b,l,r};
  }
  function riskBars(r){
    const chart=chartReset("Normal versus Student t loss metrics","Four bars compare value at risk and expected shortfall for equal-variance models.");
    const entries=[["Normal VaR",r.normal.var,"#00338d"],["Student t VaR",r.student.var,"#93691b"],["Normal ES",r.normal.es,"#00338d"],["Student t ES",r.student.es,"#93691b"]];
    let lo=Math.min(0,...entries.map(x=>x[1])),hi=Math.max(0,...entries.map(x=>x[1]));if(!(hi>lo)){hi=1;}
    const X=x=>190+(x-lo)/(hi-lo)*520,zero=X(0);
    for(let i=0;i<=4;i++){const value=lo+(hi-lo)*i/4,pos=X(value);svg(chart,"line",{x1:pos,y1:15,x2:pos,y2:245,class:"chart-grid"});svg(chart,"text",{x:pos,y:268,"text-anchor":"middle",class:"chart-text"},fmt(value,4));}
    svg(chart,"line",{x1:zero,x2:zero,y1:15,y2:245,class:"chart-axis"});
    entries.forEach(([name,v,color],i)=>{const y=30+i*55;svg(chart,"text",{x:180,y:y+15,"text-anchor":"end",class:"chart-text"},name);svg(chart,"rect",{x:Math.min(X(v),zero),y,width:Math.abs(X(v)-zero),height:22,rx:2,fill:color});});
    svg(chart,"text",{x:450,y:294,"text-anchor":"middle",class:"chart-text"},"Loss in monetary units");
    $("fr-chart-note").textContent="Same expected loss and standard deviation. Student t scale is adjusted to match variance. Losses may be negative; the zero line remains explicit.";
  }
  function creditChart(r){
    const chart=chartReset("Default-count probability masses","Consecutive count masses near the selected quantile; dashed marker is the default-count VaR.");
    let start=Math.max(0,r.k-60),end=Math.min(r.n,start+120);start=Math.max(0,end-120);
    const rows=r.rows.slice(start,end+1),ymax=Math.max(...rows.map(x=>x.pmf))*1.07||1;
    const a=axes(chart,start-.5,end+.5,ymax>0?0:0,ymax,"Number of defaults",fmt,x=>fmt(Math.round(x),5));
    for(const row of rows){const x=a.X(row.k),y=a.Y(row.pmf);svg(chart,"line",{x1:x,x2:x,y1:a.b,y2:y,stroke:row.k>r.k?"#93691b":"#00338d","stroke-width":1.8});svg(chart,"circle",{cx:x,cy:y,r:rows.length>70?2:3,fill:row.k>r.k?"#93691b":"#00338d"});}
    svg(chart,"line",{x1:a.X(r.k),x2:a.X(r.k),y1:a.t,y2:a.b,stroke:"#08786f","stroke-dasharray":"6 4","stroke-width":1.8});
    $("fr-chart-note").textContent="Count window "+start+" to "+end+" (full support 0 to "+r.n+"). Gold: counts strictly above count VaR; dashed green: count VaR. With zero LGD, monetary loss is degenerate even though the count remains random.";
  }
  function operationalChart(r){
    const chart=chartReset("Compound loss survival function","Truncated Poisson-Gamma survival curve and target tail probability. Omitted frequency weight is reported separately.");
    const hi=r.rows.at(-1).x,a=axes(chart,0,hi,0,1,"Aggregate loss in monetary units");
    let path="";
    r.rows.forEach((row,i)=>{path+=(i?"L":"M")+a.X(row.x)+","+a.Y(row.survival);});svg(chart,"path",{d:path,fill:"none",stroke:"#00338d","stroke-width":2.5,"stroke-linejoin":"round"});
    svg(chart,"line",{x1:a.l,x2:a.r,y1:a.Y(r.q),y2:a.Y(r.q),stroke:"#52647c","stroke-dasharray":"5 5"});
    svg(chart,"line",{x1:a.X(r.var),x2:a.X(r.var),y1:a.t,y2:a.b,stroke:"#08786f","stroke-dasharray":"6 4","stroke-width":1.8});
    $("fr-chart-note").textContent="Strict survival at x ≥ 0 excludes the zero-loss atom. The truncated survival lies below the full survival by at most the omitted frequency probability in exact arithmetic. The plotted quantile uses the truncated mixture.";
  }
  function modelChart(r){
    const chart=chartReset("Model risk across confidence levels","Normal and variance-matched Student t expected shortfall and value at risk versus negative log10 of exceedance probability.");
    const rows=r.rows.map(x=>({...x,x:-Math.log10(1-x.p)})),lo=rows[0].x,hi=rows.at(-1).x;
    const ys=rows.flatMap(x=>[x.normalVar,x.studentVar,x.normalEs,x.studentEs]);let ymin=Math.min(...ys,0),ymax=Math.max(...ys,0);if(!(ymax>ymin))ymax=ymin+1;
    const a=axes(chart,lo,hi,ymin,ymax,"−log10(1 − confidence)",fmt);
    for(const [key,color,dash] of [["normalVar","#00338d","6 4"],["studentVar","#93691b","6 4"],["normalEs","#00338d",""],["studentEs","#93691b",""]]){
      let path="";rows.forEach((row,i)=>{path+=(i?"L":"M")+a.X(row.x)+","+a.Y(row[key]);});svg(chart,"path",{d:path,fill:"none",stroke:color,"stroke-width":2.2,"stroke-dasharray":dash});
    }
    $("fr-chart-note").textContent="Navy: Normal; gold: Student t. Solid: ES; dashed: VaR. Equal mean/variance; changing distribution shape can increase or decrease VaR depending on confidence.";
  }
  function run(){
    clear("Calculating.");
    try{
      const args=fields.map((f,i)=>{const v=read(f,config[current][i][0]);return percentageIndices[current].includes(i)?Number((v/100).toPrecision(12)):v;});
      const r=lab[current](...args);
      $("fr-result-heading").textContent=lab.preset(current).label+" · "+percent(r.p)+" confidence";
      if(current==="market"){
        metrics([["Normal VaR",money(r.normal.var)],["Normal ES",money(r.normal.es)],["Student t VaR",money(r.student.var)],["Student t ES",money(r.student.es)]]);
        table(["Model","Expected loss","Loss std. deviation","VaR","Expected Shortfall"],[["Normal",money(r.mu),money(r.sigma),money(r.normal.var),money(r.normal.es)],["Student t",money(r.mu),money(r.sigma),money(r.student.var),money(r.student.es)]]);
        riskBars(r);
        $("fr-diagnostics").textContent="Student t location "+money(r.mu)+"; scale "+money(r.student.scale)+"; degrees of freedom "+fmt(r.nu)+". Same loss variance in both models. Upper-tail probability "+fmt(r.q)+". No time aggregation or empirical calibration.";
        $("fr-formulas").textContent="Normal: VaR = μ + σ z; ES = μ + σ φ(z)/(1−p).\nStudent t: s = σ sqrt((ν−2)/ν); VaR = μ + s t; ES = μ + s (ν+t²)/(ν−1) fν(t)/(1−p).\nUnderlying worksheet examples: =K_STATS_NormalStandard_InverseSurvival("+r.q+"); =K_STATS_StudentT_InverseCumulative("+r.p+","+r.nu+").";
      }else if(current==="credit"){
        metrics([["Expected loss",money(r.mean)],["VaR",money(r.var)],["Expected Shortfall",money(r.es)],["VaR − expected loss",money(r.unexpectedLoss)]]);
        table(["Quantity","Value"],[["Default count quantile",fmt(r.k)],["Loss per default",money(r.lossPerDefault)],["Loss standard deviation",money(r.stdDev)],["P(N < k)",fmt(r.probBefore,12)],["P(N ≤ k)",fmt(r.probAtOrBelow,12)],["P(N > k)",fmt(r.probAbove,12)],["P(N = k)",fmt(r.probAt,12)],["Fraction of count-quantile atom in worst tail",r.atomFraction===null?"—":percent(r.atomFraction)]]);
        creditChart(r);
        $("fr-diagnostics").textContent="Homogeneous independent defaults; constant EAD/LGD; no default correlation, migration, stochastic recoveries or discounting. "+(r.lgd===0?"All monetary losses are zero; reported atom fraction pertains to the count distribution. ":"")+"Mass normalization: "+fmt(r.supportProb,16)+".";
        $("fr-formulas").textContent="N ~ Binomial(n, PD), L = N × EAD × LGD.\nEL = n × PD × EAD × LGD; VaR = k × EAD × LGD.\nES = VaR + E[(L−VaR)+]/(1−p), with only the required part of the quantile atom.\nWorksheet example: =K_STATS_Binomial_InverseCumulative("+r.p+","+r.n+","+r.pd+").";
      }else if(current==="operational"){
        metrics([["Expected loss",money(r.mean)],["Loss standard deviation",money(r.stdDev)],["VaR (truncated)",money(r.var)],["ES (truncated)",money(r.es)]]);
        table(["Quantity","Value"],[["Probability of no losses",percent(r.pZero)],["Maximum frequency term",fmt(r.nMax)],["Omitted probability P(N > nMax)",fmt(r.omitted,10)],["Omitted expected loss",fmt(r.omittedMean,10)],["VaR truncation interval",money(r.var)+" to "+money(r.varHi)],["ES truncation interval",money(r.es)+" to "+money(r.esHi)],["VaR truncation width",fmt(r.varBound,10)],["ES truncation width",fmt(r.esBound,10)]]);
        operationalChart(r);
        $("fr-diagnostics").textContent="Bounds are analytical truncation bounds in exact arithmetic, evaluated numerically; they do not bound binary64 error, kernel error, calibration or model uncertainty. Frequency/severity independent, severities iid Gamma; no event dependence, thresholds, insurance or scenario overlays.";
        $("fr-formulas").textContent="N ~ Poisson(λ), Xi ~ Gamma(α, θ), L = Σ Xi.\nEL = λ α θ; Var(L) = λ α(α+1) θ².\nS_L(x) = Σ P(N=n) S_Gamma(x; nα, θ), n ≥ 1 for x ≥ 0.\nES = v + E[(L−v)+]/(1−p). Omitted first moment: EL × P(N > nMax−1).\nUnderlying kernels: K_STATS_Poisson_PMF and K_STATS_Gamma_Survival (scale convention).";
      }else{
        metrics([["Normal ES",money(r.normal.es)],["Student t ES",money(r.student.es)],["Student t − Normal VaR",money(r.deltaVar)],["Student t − Normal ES",money(r.deltaEs)]]);
        table(["Confidence","Normal VaR","Student t VaR","Normal ES","Student t ES","Δ VaR","Δ ES"],r.rows.map(x=>[percent(x.p),money(x.normalVar),money(x.studentVar),money(x.normalEs),money(x.studentEs),money(x.deltaVar),money(x.deltaEs)]));
        modelChart(r);
        $("fr-diagnostics").textContent="Distribution-shape sensitivity, not a calibrated model-risk capital charge. Mean and variance fixed; no estimation uncertainty, stress calibration or backtesting. Student t degrees of freedom "+fmt(r.nu)+".";
        $("fr-formulas").textContent="Repeat the same location/scale matched Normal and Student t VaR/ES calculation at fixed confidence levels and the selected level.\nΔ VaR = VaR_t − VaR_Normal; Δ ES = ES_t − ES_Normal.\nA positive or negative difference is not a model validation verdict.";
      }
      status("Application complete · exploratory browser results");
    }catch(error){clear("No results: "+error.message);status(error.message,true);}
  }
  for(const s of lab.presets){const opt=el("option",s.label);opt.value=s.id;$("fr-application").append(opt);}
  $("fr-application").addEventListener("change",populate);$("fr-reset").addEventListener("click",populate);$("fr-run").addEventListener("click",run);
  $("fr-application").value="market";populate();$("financial-risk").hidden=false;
}
startRiskLab();
