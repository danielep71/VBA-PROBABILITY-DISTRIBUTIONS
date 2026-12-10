'use strict';
// MPL-2.0. Offline retained error-survey snapshot generation.
function buildDiagnosticSnapshot(csv,apiText){
  "use strict";
  const provenance={
    sourceCommit:"6e9eb65872127305f37d3089c2b9a94bf31fc9c5",
    path:"benchmark/error_behavior/error_behavior_grid.csv",
    blobSha:"f2cb3ba8eb464beee14bfd5b91be935ff9686ad4",
    apiPath:"docs/PUBLIC_API.txt",
    apiBlobSha:"9982e0bb84bc6671f5a82ade7d43805aadf89354",
    runId:"43967812085",
    measuredCandidate:"7601df2",
    evidenceCommit:"2afb67f",
    evidence:"PR #417, merged 2026-11-16; corrected survey run 43967812085 (candidate 7601df2, evidence 2afb67f).",
    environment:"Excel 16.0 build 20710, 64-bit",
    limits:"Retained returned values only; not Status text. One argument changed at a time; each class uses a representative input. Not a new Excel run or current-source certification."
  };
  const names=apiText.split(/\r?\n/).map(x=>x.split("\t")).filter(x=>x.length===4&&/^K_STATS_[A-Za-z0-9_]+$/.test(x[2])).map(x=>x[2]).sort();
  if(names.length!==112||new Set(names).size!==names.length)throw Error("Public API inventory changed; review survey provenance");
  const index=new Map(names.map((n,i)=>[n,i]));
  const lines=csv.replace(/\r\n/g,"\n").trimEnd().split("\n");
  if(lines.shift()!=="point_id,function,class,argument,arguments,observed")throw Error("Survey schema changed");
  const classes=["valid","nan","pinf","ninf","negative","zero","huge","text","empty","below","above","one"];
  const rows=lines.map((line,i)=>{
    const fields=line.split(",");
    if(fields.length!==6)throw Error("Unexpected survey row width");
    const [id,name,kind,arg,args,observed]=fields;
    if(id!=="e"+String(i).padStart(4,"0")||!index.has(name)||!classes.includes(kind)||!args||!/^(?:[0-9A-F]{16}|#NUM!|#VALUE!|TYPE\d+|RAISED\d+)$/.test(observed))throw Error("Invalid survey row "+id);
    return [id,index.get(name),kind,arg,args,observed];
  });
  if(rows.length!==2431||new Set(rows.map(r=>r[1])).size!==names.length)throw Error("Survey coverage changed; review provenance");
  return {schema:1,provenance,names,classes,rows};
}
function render(snapshot){
  return "/* Generated error survey snapshot. Do not edit; see diagnostics-build.cjs. MPL-2.0. */\nconst ProbabilityLabDiagnosticData = "+JSON.stringify({...snapshot,rows:undefined}).replace(/}$/,',"rows":[')+snapshot.rows.map(row=>JSON.stringify(row)).join(",\n")+"]};\nif (typeof module !== 'undefined' && module.exports) module.exports=ProbabilityLabDiagnosticData;\n";
}
function main(mode){
  const fs=require('node:fs'),path=require('node:path'),crypto=require('node:crypto'),root=path.resolve(__dirname,'..');
  if(mode!=='--check'&&mode!=='--write')throw Error('Use --check or --write');
  const files=['benchmark/error_behavior/error_behavior_grid.csv','docs/PUBLIC_API.txt'];
  const raw=files.map(p=>fs.readFileSync(path.join(root,p)));
  const snapshot=buildDiagnosticSnapshot(...raw.map(b=>b.toString('utf8')));
  for(let i=0;i<raw.length;i++){
    const hash=crypto.createHash('sha1').update('blob '+raw[i].length+'\0').update(raw[i]).digest('hex');
    if(hash!==[snapshot.provenance.blobSha,snapshot.provenance.apiBlobSha][i])throw Error('Source changed: '+files[i]+'. Review and repin evidence provenance before regeneration.');
  }
  const target=path.join(__dirname,'diagnostics-data.js'),output=render(snapshot);
  if(mode==='--write')fs.writeFileSync(target,output);
  else if(fs.readFileSync(target,'utf8')!==output)throw Error('Diagnostic snapshot is stale; run --write after provenance review');
  console.log('PASS: '+snapshot.rows.length+' retained error-survey cases');
}
if(require.main===module)main(process.argv[2]);
module.exports={buildDiagnosticSnapshot,render};
