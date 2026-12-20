/* Probability Lab — Probabilities & Quantiles presets (#556) — MPL-2.0.
   Loads worked examples into the Distribution Explorer. No calculations here. */
(function(){
  "use strict";
  const $=id=>document.getElementById(id);
  function load(preset){
    const [id,x,mode,p]=preset.split("|"),select=$("distribution");
    if(![...select.options].some(o=>o.value===id)){$("prob-status").textContent="Example unavailable: "+id+".";return;}
    select.value=id;select.dispatchEvent(new Event("change"));
    $("threshold").value=x;$("inverse-mode").value=mode;$("probability").value=p;
    $("inverse-mode").dispatchEvent(new Event("change"));$("probability").dispatchEvent(new Event("input"));
    $("prob-status").textContent="Loaded into the Distribution Explorer.";
    $("explorer").scrollIntoView();$("distribution").focus({preventScroll:true});
  }
  for(const b of document.querySelectorAll("#probabilities [data-preset]"))b.addEventListener("click",()=>load(b.dataset.preset));
})();
