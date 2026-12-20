'use strict';
const engine=require('../engine.js'),lab=require('../comparison.js'),snapshot=require('../comparison-data.js');
function runComparisonTests(engine,lab,snapshot){
  "use strict";
  let count=0;
  const assert=(ok,label)=>{if(!ok)throw Error(label);count++;};
  const close=(a,b,tol,label)=>assert(Number.isFinite(a)&&Math.abs(a-b)<=tol*Math.max(Math.abs(b),1e-300),label+" "+a+" != "+b);
  assert(snapshot.schema===1&&snapshot.sources.length===2,"snapshot schema");
  assert(lab.rows.length===91,"91 cases");
  assert(lab.filter({source:"map"}).length===62,"function map case count");
  assert(lab.filter({source:"historical"}).length===29,"historical case count");
  assert(lab.filter({kind:"example"}).length===52,"example count");
  assert(lab.filter({kind:"probe"}).length===8,"probe count");
  assert(lab.filter({kind:"edge"}).length===2,"edge count");
  const byId=id=>lab.rows.find(r=>r.id===id);
  for(const row of lab.rows){
    assert(row.family!=="other","family mapping "+row.id);
    assert(typeof row.reference==="string"&&Number.isFinite(Number(row.reference)),"reference value "+row.id);
    const parsed=lab.parse(row);
    for(const result of [row.excelResult,row.vbaResult,row.browserResult]){
      assert(result.value===null?result.absolute===null&&result.relative===null:Number.isFinite(result.value)&&Number.isFinite(result.absolute)&&result.absolute>=0,"result and error consistency "+row.id);
    }
    if(row.browserResult.value!==null){
      assert(parsed!==null,"explicit browser mapping "+row.id);
      const expected=parsed.operation==="quantile"||parsed.operation==="isf"?engine.quantile(parsed.id,parsed.params,parsed.x,parsed.operation==="isf"):engine.evaluate(parsed.id,parsed.params,parsed.x)[parsed.operation];
      assert(row.browserResult.value===expected,"browser replay "+row.id);
    }
  }
  assert(lab.rows.filter(r=>r.excelResult.value!==null).length===87,"recorded Excel count");
  assert(lab.rows.filter(r=>r.vbaResult.value!==null).length===89,"recorded VBA count");
  assert(lab.rows.filter(r=>r.browserResult.value!==null).length===73,"browser replay count");
  assert(lab.rows.filter(r=>r.python!==null).length===81,"optional Python snippet count");
  const lost=byId("map-ex002");
  assert(lost.excelResult.value===0&&lost.excelResult.relative===1,"preserved native tail loss");
  close(lost.vbaResult.value,1.1285884059538408e-19,1e-16,"exact decoded VBA");
  close(lost.vbaResult.relative,1.1962304189277518e-16,1e-14,"relative error versus unrounded reference");
  assert(lost.python==="stats.norm.sf(9)","direct Python survival mapping");
  const df=byId("map-pr000");
  assert(df.excelResult.relative>9e-4&&df.vbaResult.relative<1e-12&&df.note.includes("parameterizations"),"fractional df disclosed");
  assert(df.python==="stats.t.cdf(1.5, 10.6)","Python retains fractional df");
  const edge=byId("map-ed000");
  assert(edge.vbaResult.status==="recorded error"&&edge.vbaResult.value===null&&edge.browserResult.value===null,"edge error not invented");
  const countProbe=byId("map-pr005");
  assert(countProbe.browserResult.value===null&&countProbe.browserResult.status.includes("safe integer"),"fractional discrete threshold not silently coerced");
  const old=byId("historical-008");
  assert(old.vbaResult.relative>1e-10&&old.excelResult.relative<1e-12&&old.note.includes("predates")&&old.browserResult.value===null,"historical weakness retained");
  const missing=byId("historical-003");
  assert(missing.excelResult.status==="not included"&&missing.excelResult.value===null,"missing listed counterpart");
  assert(missing.python==="stats.norm.isf(1e-15)","direct inverse Python mapping");
  assert(byId("map-ex050").python==="stats.hypergeom.cdf(2, 40, 8, 10)","hypergeometric parameter order");
  assert(byId("map-ex029").python==="stats.gamma.cdf(3, 2, scale=1.5)","Gamma scale");
  assert(byId("map-ex037").python==="stats.expon.cdf(2, scale=1/0.7)","Exponential rate");
  assert(byId("map-ex010").python==="stats.lognorm.cdf(2, 0.8, scale=np.exp(0.5))","lognormal parameterization");
  assert(byId("map-ex023").python==="stats.chi2.ppf(0.95, 4)","recorded complement expression");
  assert(byId("map-ex036").browserResult.value===null,"unmapped compound expression explicit");
  assert(lab.error(0,"0").absolute===0&&lab.error(0,"0").relative===null,"zero reference");
  assert(lab.error(1,"0").absolute===1&&lab.error(1,"0").relative===null,"absolute error on zero reference");
  close(lab.error(0.1,"0.1").absolute,5.551115123125783e-18,1e-14,"unrounded reference error");
  assert(lab.observation("3FF0000000000000","map").value===1,"decode hex double");
  assert(lab.observation("BFF0000000000000","map").value===-1,"decode negative double");
  assert(lab.observation("0000000000000001","map").value===Number.MIN_VALUE,"decode subnormal");
  assert(lab.observation("7FF0000000000000","map").value===null,"reject infinity observation");
  assert(lab.observation("ERROR","map").status==="recorded error","error token");
  assert(lab.observation("1.00000000000000E+00;2.22044604925031E-16","historical").value===1+Number.EPSILON,"decimal split reconstruction");
  assert(lab.filter({family:"normal-standard",query:"NORM.S.DIST(9"}).some(r=>r.id===lost.id),"case-insensitive formula search");
  assert(lab.filter({mode:"difference",tolerance:1e-12}).length===16,"difference filter");
  assert(lab.filter({mode:"unavailable"}).length===21,"unavailable filter");
  assert(lab.filter({source:"map",kind:"edge",mode:"unavailable"}).length===2,"composed filters");
  assert(lab.filter({query:"definitely absent"}).length===0,"empty search");
  return count;
}
console.log('PASS: '+runComparisonTests(engine,lab,snapshot)+' evidence comparison checks');
