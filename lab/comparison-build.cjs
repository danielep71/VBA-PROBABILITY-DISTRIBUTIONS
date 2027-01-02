'use strict';
// MPL-2.0. Offline generation and freshness check from source-bound evidence.
function buildComparisonSnapshot(mapText,historicalText){
  "use strict";
  const sources=[
    {id:"map",title:"Excel function map · xfm_examples",path:"benchmark/excel_function_map/excel_function_map_grid.csv",
      sourceCommit:"8f7b0fb88bf8cd462e1eae0fa4e06061734411b2",blobSha:"85347217eadfd471ffce633c3192d85e5a735103",
      evidence:"PR #632; recorded Excel run 53156768991 of 2027-01-01 on fe15acf, the re-export after #629. The study itself is PR #416.",
      environment:"Excel 16.0 build 20729, 64-bit",reference:"Python/mpmath, 60-digit arithmetic; retained reference strings to 25 digits",
      method:"Raw IEEE-754 binary64 hexadecimal observations. Retained measurements, not a new Excel run.",
      evidenceUrl:"https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/pull/632"},
    {id:"historical",title:"Historical Excel comparison",path:"benchmark/excel_comparison/excel_comparison_grid.csv",
      sourceCommit:"c1a1046957ea83e754d4605a6a740311b142cf19",blobSha:"29b2424d25411cd1702b94ea0c7254fa14fa6826",
      evidence:"Committed historical observations; 2026-09-30 audit and 2026-11-05 reference amendment. Snapshot commit is not the measured VBA revision.",
      environment:"Exact run and Excel build not established by this study's README",
      reference:"Python, 50-digit references; retained reference strings as committed",
      method:"Stored decimal high/low pair reconstructed by exact decimal addition followed by binary64 rounding, as in the study analyzer. Some rows predate later VBA improvements.",
      evidenceUrl:"https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/blob/c1a1046957ea83e754d4605a6a740311b142cf19/benchmark/excel_comparison/README.md"}
  ];
  const split=(text,delimiter,header)=>{
    const rows=text.replace(/\r\n/g,"\n").trimEnd().split("\n").map(line=>line.split(delimiter));
    if(rows.shift().join(delimiter)!==header.join(delimiter))throw Error("Evidence schema changed");
    if(rows.some(r=>r.length!==header.length))throw Error("Evidence row width changed");
    return rows;
  };
  const decimal=/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/;
  function validateValue(s,mode){
    if(["NONE","ERROR",""].includes(s))return;
    if(mode==="map"? !/^[0-9A-Fa-f]{16}$/.test(s):!(s.split(";").length<=2&&s.split(";").every(x=>decimal.test(x))))throw Error("Unexpected observation: "+s);
  }
  const map=split(mapText,",",["point_id","kind","excel_formula","kstats_call","reference","observed_excel","observed_kstats"])
    .map(([id,kind,excel,vba,reference,observedExcel,observedVba])=>{
      if(!/^(ex|pr|ed)\d{3}$/.test(id)||!["example","probe","edge"].includes(kind)||!decimal.test(reference))throw Error("Invalid function-map row");
      validateValue(observedExcel,"map");validateValue(observedVba,"map");
      return {id:"map-"+id,source:"map",kind,label:id,excel:excel.replaceAll(";",","),vba:vba.replaceAll(";",","),reference,observedExcel,observedVba,note:kind==="probe"?"Fractional argument probe: Excel and VBA can evaluate different parameterizations.":kind==="edge"?"Replacement expression is deliberately tested beyond its valid domain. The mathematical reference is not an expected error code.":""};
    });
  const historical=split(historicalText,"|",["label","excel_formula","kstats_call","reference","observed_excel","observed_kstats","why"])
    .map(([label,excel,vba,reference,observedExcel,observedVba,note],i)=>{
      if(!label||!decimal.test(reference))throw Error("Invalid historical row");
      validateValue(observedExcel,"historical");validateValue(observedVba,"historical");
      // Preserve source text without repeating old unsupported accuracy claims as fact.
      return {id:"historical-"+String(i).padStart(3,"0"),source:"historical",kind:"historical",label,excel,vba,reference,observedExcel,observedVba,
        note:label==="t survival, large df"?"Historical observation predates the later large-df route (#34); do not infer current VBA accuracy.":label==="binomial log-pmf"?"No direct native log-mass formula was included in this study.": "Retained historical observation; see the pinned source row for the study's original commentary."};
    });
  const rows=[...map,...historical];
  if(map.length!==62||historical.length!==29||new Set(rows.map(r=>r.id)).size!==rows.length)throw Error("Evidence case inventory changed; review and update source provenance");
  return {schema:1,sources,rows};
}
function render(snapshot){
  return "/* Generated from committed evidence grids. Do not edit; see comparison-build.cjs. MPL-2.0. */\nconst ProbabilityLabComparisonData = "+JSON.stringify(snapshot,null,2)+";\nif (typeof module !== 'undefined' && module.exports) module.exports=ProbabilityLabComparisonData;\n";
}
function main(mode){
  const fs=require('node:fs'),path=require('node:path'),crypto=require('node:crypto'),root=path.resolve(__dirname,'..');
  if(mode!=='--check'&&mode!=='--write')throw Error('Use --check or --write');
  const files=['benchmark/excel_function_map/excel_function_map_grid.csv','benchmark/excel_comparison/excel_comparison_grid.csv'];
  const raw=files.map(p=>fs.readFileSync(path.join(root,p)));
  const texts=raw.map(b=>b.toString('utf8'));
  const snapshot=buildComparisonSnapshot(...texts);
  for(let i=0;i<raw.length;i++){
    const hash=crypto.createHash('sha1').update('blob '+raw[i].length+'\0').update(raw[i]).digest('hex');
    if(hash!==snapshot.sources[i].blobSha)throw Error('Source evidence changed: '+files[i]+'. Review and repin evidence provenance before regeneration.');
  }
  const target=path.join(__dirname,'comparison-data.js'),output=render(snapshot);
  if(mode==='--write')fs.writeFileSync(target,output);
  else if(fs.readFileSync(target,'utf8')!==output)throw Error('Comparison snapshot is stale; run --write after provenance review');
  console.log('PASS: '+snapshot.rows.length+' source-bound comparison cases');
}
if(require.main===module)main(process.argv[2]);
module.exports={buildComparisonSnapshot,render};
