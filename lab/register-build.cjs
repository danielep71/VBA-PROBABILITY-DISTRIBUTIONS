'use strict';
// MPL-2.0. Replay identity uses canonical LF Git blob bytes, not a run date.
const paths=[
  "advanced.js",
  "engine.js",
  "parameters.js",
  "tails.js",
  "discrete.js",
  "risk.js",
  "comparison-data.js",
  "comparison.js",
  "diagnostics-data.js",
  "diagnostics.js",
  "validation-data.js",
  "validation.js",
  "register.js"
];
const fs=require('node:fs'),path=require('node:path'),crypto=require('node:crypto');
function render(blobs){return "/* Generated replay source identities; see register-build.cjs. MPL-2.0. */\nconst ProbabilityLabRegisterRevision = "+JSON.stringify({schema:1,blobs},null,2)+";\nif (typeof module !== 'undefined' && module.exports) module.exports=ProbabilityLabRegisterRevision;\n";}
function main(mode){
  if(mode!=='--check'&&mode!=='--write')throw Error('Use --check or --write');
  const blobs=Object.fromEntries(paths.map(p=>{const b=Buffer.from(fs.readFileSync(path.join(__dirname,p),'utf8').replace(/\r\n/g,'\n'));return [p,crypto.createHash('sha1').update('blob '+b.length+'\0').update(b).digest('hex')];}));
  const output=render(blobs),target=path.join(__dirname,'register-revision.js');
  if(mode==='--write')fs.writeFileSync(target,output);
  else if(fs.readFileSync(target,'utf8')!==output)throw Error('Replay revision is stale; run --write after reviewing calculation changes');
  console.log('PASS: '+paths.length+' replay source identities');
}
if(require.main===module)main(process.argv[2]);
module.exports={paths,render};
