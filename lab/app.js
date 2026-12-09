/* Probability Lab UI — MPL-2.0. */
function startLab(){
  "use strict";
  const engine=ProbabilityLabEngine, $=id=>document.getElementById(id);
  const elements=["density","cdf","survival","quantile"];
  const status=$("input-status"), plot=$("plot");
  const ns="http://www.w3.org/2000/svg";
  let current=engine.definitions[0], fields=[];
  const fmt=(v,digits=7)=>{
    if(v===Infinity)return "∞";
    if(!Number.isFinite(v))return "Unavailable";
    if(v===0)return "0";
    if(Math.abs(v)<1e-4||Math.abs(v)>=1e7)return v.toExponential(digits-1);
    return Number(v.toPrecision(digits)).toString();
  };
  function add(tag,attrs={},text){
    const node=document.createElementNS(ns,tag);
    for(const [k,v] of Object.entries(attrs))node.setAttribute(k,String(v));
    if(text!==undefined)node.textContent=text;
    plot.appendChild(node);
    return node;
  }
  function clearPlot(description){
    plot.replaceChildren();
    add("title",{id:"plot-title"},"Distribution plot");
    add("desc",{id:"plot-desc"},description);
  }
  function readNumber(input,label){
    const raw=input.value.trim();
    if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(raw)||!Number.isFinite(Number(raw))){
      input.setAttribute("aria-invalid","true");
      throw new RangeError(label+" must be a finite number");
    }
    return Number(raw);
  }
  function populate(){
    current=engine.definitions.find(d=>d.id===$("distribution").value);
    $("description").textContent=current.note;
    $("support").textContent=current.support;
    const [minP,maxP]=engine.probabilityRange(current.id);
    $("probability-help").textContent=minP===1e-300?"1e-300 ≤ probability < 1. Endpoints are not accepted.":"Preview inverse range: 1e-12 ≤ probability ≤ 1 − 1e-12. Threshold magnitude for continuous families: at most 1e100.";

    $("parameters").replaceChildren();
    fields=current.params.map((p,i)=>{
      const label=document.createElement("label"), input=document.createElement("input"), help=document.createElement("p");
      input.id="param-"+i;label.htmlFor=input.id;label.textContent=p.label;
      input.type="number";input.value=String(p.initial);input.min=String(p.min);input.max=String(p.max);input.step=p.integer?"1":"any";
      help.id=input.id+"-help";help.className="help";help.textContent="Preview range: "+p.min+" to "+p.max;
      input.setAttribute("aria-describedby",help.id);
      input.addEventListener("input",render);
      $("parameters").append(label,input,help);return input;
    });
    $("threshold").value=String(current.x);$("threshold").step=current.kind==="discrete"?"1":"any";
    $("inverse-mode").value="lower";$("probability").value="0.95";
    $("plot-operation").value="density";$("log-scale").checked=false;
    render();
  }
  function draw(a,threshold,operation,logarithmic){
    const [lo,hi]=engine.plotDomain(current.id,a), discrete=current.kind==="discrete";
    const count=discrete?hi-lo+1:201;
    const sampled=discrete&&count>181;
    const xs=discrete?Array.from({length:Math.min(count,181)},(_,i)=>sampled?Math.round(lo+(hi-lo)*i/180):lo+i):Array.from({length:201},(_,i)=>lo+(hi-lo)*i/200);
    const points=xs.map(x=>({x,y:engine.evaluate(current.id,a,x)[operation]}));
    const transform=y=>Number.isFinite(y)&&(!logarithmic||y>0)?(logarithmic?Math.log10(y):y):null;
    const ys=points.map(p=>transform(p.y)).filter(y=>y!==null&&Number.isFinite(y));
    clearPlot(current.name+" "+operation+" over the displayed central range. "+(logarithmic?"Logarithmic vertical axis. ":"")+"The vertical marker indicates the selected threshold when visible.");
    const label=operation==="density"?(discrete?"Probability mass":"Probability density"):operation==="cdf"?"Cumulative probability":"Survival probability";
    $("chart-title").textContent=current.name+" · "+label;
    if(!ys.length){$("plot-note").textContent="No finite values are available in this plotting window for the selected axis.";return;}
    let yLo=logarithmic?Math.floor(Math.min(...ys)):0;
    let yHi=logarithmic?Math.ceil(Math.max(...ys)):operation==="density"?Math.max(...ys)*1.12:1;
    if(!Number.isFinite(yHi)||!(yHi>yLo)){yHi=logarithmic?yLo+1:Math.max(...ys);if(!(yHi>yLo))yHi=1;}
    const xMin=discrete?lo-0.5:lo,xMax=discrete?hi+0.5:hi;
    const left=87,right=735,top=18,bottom=286,w=right-left,h=bottom-top;
    const X=x=>left+(x-xMin)/(xMax-xMin)*w;
    const Y=y=>bottom-(y-yLo)/(yHi-yLo)*h;
    for(let i=0;i<=4;i++){
      const y=yLo+(yHi-yLo)*i/4,pos=Y(y);
      add("line",{x1:left,y1:pos,x2:right,y2:pos,class:"chart-grid"});
      add("text",{x:left-9,y:pos+4,"text-anchor":"end",class:"chart-text"},logarithmic?"10^"+fmt(y,4):fmt(y,4));
    }
    for(let i=0;i<=4;i++){
      const x=xMin+(xMax-xMin)*i/4,pos=X(x);
      add("line",{x1:pos,y1:top,x2:pos,y2:bottom,class:"chart-grid"});
      add("text",{x:pos,y:bottom+21,"text-anchor":"middle",class:"chart-text"},fmt(x,5));
    }
    add("line",{x1:left,y1:bottom,x2:right,y2:bottom,class:"chart-axis"});
    add("line",{x1:left,y1:top,x2:left,y2:bottom,class:"chart-axis"});
    add("text",{x:(left+right)/2,y:324,"text-anchor":"middle",class:"chart-text"},discrete?"Integer threshold k":"Threshold x");
    if(discrete&&operation==="density"&&!logarithmic&&!sampled&&count<=100){
      const bw=Math.min(22,w/(count+1)*0.72);
      for(const p of points){const y=transform(p.y);if(y!==null)add("rect",{x:X(p.x)-bw/2,y:Y(y),width:bw,height:Math.max(0,bottom-Y(y)),rx:1,class:"chart-bar"});}
    } else if(discrete&&(sampled||operation==="density")){
      for(const p of points){const y=transform(p.y);if(y!==null)add("circle",{cx:X(p.x),cy:Y(y),r:2.4,class:"chart-dot"});}
    } else {
      let path="",prev=null;
      for(const p of points){
        const y=transform(p.y);
        if(y===null){prev=null;continue;}
        const xx=X(p.x),yy=Y(y);
        if(prev===null)path+="M"+xx+","+yy;
        else if(discrete)path+="H"+xx+"V"+yy;
        else path+="L"+xx+","+yy;
        prev={x:xx,y:yy};
      }
      if(path)add("path",{d:path,class:"chart-line"});
    }
    const visible=threshold>=xMin&&threshold<=xMax;
    if(visible){
      const marker=X(threshold);
      add("line",{x1:marker,y1:top,x2:marker,y2:bottom,class:"chart-marker"});
      const y=transform(engine.evaluate(current.id,a,threshold)[operation]);
      if(y!==null&&y>=yLo&&y<=yHi)add("circle",{cx:marker,cy:Y(y),r:4.5,class:"chart-marker-dot"});
    }
    const notes=[discrete?(sampled?"Sampled integer support points; not every outcome is shown.":"Integer support; CDF and survival use right-continuous steps."):"Finite plotting window; tails extend beyond the chart for unbounded support."];
    if(!visible)notes.push("Selected threshold is outside the visible window.");
    else notes.push("Gold marker: selected threshold.");
    if(logarithmic)notes.push("Zero and non-finite values are omitted from the log axis.");
    else if(points.some(p=>!Number.isFinite(p.y)))notes.push("Infinite endpoint densities are omitted.");
    $("plot-note").textContent=notes.join(" ");
  }
  function render(){
    for(const input of [...fields,$("threshold"),$("probability")])input.removeAttribute("aria-invalid");
    $("copy-status").textContent="";
    try {
      const a=fields.map((f,i)=>{
        const p=current.params[i],value=readNumber(f,p.label);
        if(value<p.min||value>p.max||(p.integer&&!Number.isInteger(value)))f.setAttribute("aria-invalid","true");
        return value;
      });
      const threshold=readNumber($("threshold"),"Threshold"),p=readNumber($("probability"),"Probability");
      if(current.kind==="discrete"&&!Number.isSafeInteger(threshold))$("threshold").setAttribute("aria-invalid","true");
      const [minP,maxP]=engine.probabilityRange(current.id);
      if(p<minP||p>maxP)$("probability").setAttribute("aria-invalid","true");
      engine.validate(current.id,a,threshold,p);
      const upper=$("inverse-mode").value==="upper", value=engine.evaluate(current.id,a,threshold);
      const q=engine.quantile(current.id,a,p,upper);
      const discrete=current.kind==="discrete";
      $("density-title").textContent=discrete?"Mass · P(X = k)":"Density · f(x)";
      $("density-caption").textContent=discrete?"Probability at k":"Height, not probability";
      $("quantile-title").textContent=upper?"Inverse survival":"Quantile · F⁻¹(p)";
      $("quantile-caption").textContent=discrete?(upper?"Smallest k with S(k) ≤ q":"Smallest k with F(k) ≥ p"):(upper?"Upper-tail threshold":"Lower-tail threshold");
      $("density").textContent=fmt(value.density);$("cdf").textContent=fmt(value.cdf);$("survival").textContent=fmt(value.survival);$("quantile").textContent=fmt(q);
      const formulas=engine.formula(current.id,a,threshold,p,upper);
      $("formulas").textContent=[formulas.density,formulas.cdf,formulas.survival,formulas.quantile||"Direct inverse-survival VBA API not available for this distribution."].join("\n");
      $("copy").disabled=false;
      draw(a,threshold,$("plot-operation").value,$("log-scale").checked);
      status.className="status";
      const flags=[];
      if(value.cdf===1&&value.survival>0)flags.push("CDF rounded to one; use direct survival.");
      if(value.survival===1&&value.cdf>0)flags.push("Survival rounded to one; use direct CDF.");
      if(value.density===Infinity)flags.push("Density has an infinite boundary value.");
      if(value.cdf===0||value.survival===0)flags.push("A zero may represent an exact support boundary or numerical underflow.");
      if(!Number.isFinite(q))flags.push("Quantile exceeds the representable browser range.");
      else {
        const attained=engine.evaluate(current.id,a,q),small=p<=0.5?p:1-p,right=upper?p<=0.5:p>=0.5;
        const actual=right?attained.survival:attained.cdf;
        if(discrete){
          const previous=engine.evaluate(current.id,a,q-1),before=right?previous.survival:previous.cdf;
          if(Math.min(Math.abs(actual-small),Math.abs(before-small))<=1e-11*small)flags.push("Target is at or numerically close to a discrete probability jump; verify the adjacent thresholds against a reference.");
        }else if(Math.abs(actual-small)>1e-6*small)flags.push("Quantile is rounded or unresolved at browser precision. Achieved "+(right?"upper":"lower")+" tail: "+fmt(actual)+", target: "+fmt(small)+".");
      }
      status.textContent=flags.length?flags.join(" "):"Valid inputs · independent browser result";
    }catch(error){
      elements.forEach(id=>$(id).textContent="—");$("formulas").textContent="Enter valid inputs to generate worksheet calls.";
      $("copy").disabled=true;
      status.className="status error";status.textContent=error instanceof RangeError?error.message:"Calculation failed: "+error.message;
      clearPlot("No plot: check the inputs.");$("plot-note").textContent="No plot until the inputs are valid.";
    }
  }
  for(const kind of ["continuous","discrete"]){
    const group=document.createElement("optgroup");group.label=kind==="continuous"?"Continuous":"Discrete";
    for(const d of engine.definitions.filter(d=>d.kind===kind)){
      const opt=document.createElement("option");opt.value=d.id;opt.textContent=d.name;group.append(opt);
    }
    $("distribution").append(group);
  }
  $("distribution").addEventListener("change",populate);
  $("reset").addEventListener("click",populate);
  for(const id of ["threshold","probability"])$(id).addEventListener("input",render);
  for(const id of ["inverse-mode","plot-operation","log-scale"])$(id).addEventListener("change",render);
  $("copy").addEventListener("click",async()=>{
    const source=$("formulas").textContent.split("\n").filter(line=>line.startsWith("=")).join("\n");
    if(!source)return;
    try{await navigator.clipboard.writeText(source);$("copy-status").textContent="Worksheet calls copied.";}
    catch{const selection=window.getSelection(),range=document.createRange();range.selectNodeContents($("formulas"));selection.removeAllRanges();selection.addRange(range);$("copy-status").textContent="Clipboard unavailable. Text selected for manual copying.";}
  });
  const body=$("tail-rows");body.replaceChildren();
  for(const z of [1,3,5,7,8,9,10,15,20,30,37]){
    const v=engine.evaluate("normal-standard",[],z),naive=1-v.cdf;
    const row=document.createElement("tr"),th=document.createElement("th");th.scope="row";th.textContent=String(z);row.append(th);
    for(const val of [fmt(v.survival),fmt(naive),fmt(Math.abs(naive-v.survival)/v.survival)]){
      const cell=document.createElement("td");cell.textContent=val;row.append(cell);
    }
    body.append(row);
  }
  $("distribution").value=engine.definitions[0].id;
  populate();$("explorer").hidden=false;
}
startLab();
