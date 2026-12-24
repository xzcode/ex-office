import { buildBranding } from './build-branding.mjs';
import { auditDependencies } from './dependency-inventory.mjs';
import { preparePdfWorker } from '../packages/pdf/prepare-worker.mjs';
import { build } from 'esbuild';
import { mkdir, copyFile, writeFile, readFile, cp } from 'node:fs/promises';
import { resolve } from 'node:path';
await mkdir('dist/desktop',{recursive:true});await mkdir('dist/ui',{recursive:true});
// Compact shipped code without renaming symbols (native diagnostics and
// class/function identity stay readable). Source maps and legal notices
// remain available to the build; packaging already excludes only maps.
const common={bundle:true,sourcemap:'external',legalComments:'external',logLevel:'warning',minifyWhitespace:true,minifySyntax:true,minifyIdentifiers:false};
// PDF.js is imported dynamically by PdfReader. Keep one local ESM engine
// shared by the editor and isolated print renderer, not two embedded copies.
// The literal external path is build-owned and explicitly allowlisted.
const pdfEngine={name:'local-pdf-engine',setup(build){
 build.onResolve({filter:/^pdfjs-dist$/},args=>{
  if(args.kind!=='dynamic-import')throw new Error('PDF engine must be loaded on demand');
  return {path:'./pdf-engine.js',external:true};
 });
}};
const results=await Promise.all([
  build({...common,entryPoints:['node_modules/pdfjs-dist/build/pdf.mjs'],outfile:'dist/ui/pdf-engine.js',platform:'browser',format:'esm',target:'chrome156',metafile:true}),
  build({...common,entryPoints:['apps/desktop/src/main.ts'],outfile:'dist/desktop/main.cjs',platform:'node',format:'cjs',target:'node24',external:['electron'],metafile:true}),
  build({...common,entryPoints:['apps/desktop/src/preload.ts'],outfile:'dist/desktop/preload.cjs',platform:'node',format:'cjs',target:'node24',external:['electron'],metafile:true}),
  build({...common,entryPoints:['apps/desktop/src/docx-verifier-preload.ts'],outfile:'dist/desktop/docx-verifier-preload.cjs',platform:'node',format:'cjs',target:'node24',external:['electron'],metafile:true}),
  build({...common,entryPoints:['apps/desktop/src/pdf-printer-preload.ts'],outfile:'dist/desktop/pdf-printer-preload.cjs',platform:'node',format:'cjs',target:'node24',external:['electron'],metafile:true}),
  build({...common,entryPoints:['packages/ui/src/pdf-print.ts'],outfile:'dist/ui/pdf-print.js',platform:'browser',format:'esm',target:'chrome156',metafile:true,plugins:[pdfEngine]}),
  build({...common,entryPoints:['packages/ui/src/verify-docx.ts'],outfile:'dist/ui/verify-docx.js',platform:'browser',format:'esm',target:'chrome156',metafile:true}),
  build({...common,entryPoints:['packages/ui/src/renderer.ts'],outfile:'dist/ui/renderer.js',platform:'browser',format:'esm',target:'chrome156',metafile:true,plugins:[pdfEngine]}),
  build({...common,entryPoints:['packages/ui/src/sheets-recalc-worker.ts'],outfile:'dist/ui/sheets-recalc-worker.js',platform:'browser',format:'esm',target:'chrome156',metafile:true}),
  build({...common,entryPoints:['packages/ui/src/sheets-formula-preview-worker.ts'],outfile:'dist/ui/sheets-formula-preview-worker.js',platform:'browser',format:'esm',target:'chrome156',metafile:true}),
  build({...common,entryPoints:['packages/ui/src/sheets-formula-audit-worker.ts'],outfile:'dist/ui/sheets-formula-audit-worker.js',platform:'browser',format:'esm',target:'chrome156',metafile:true}),
  build({...common,entryPoints:['packages/ui/src/format-worker.ts'],outfile:'dist/ui/format-worker.js',platform:'browser',format:'esm',target:'chrome156',metafile:true})
]);
// Prove the renderer and printer no longer embed the PDF.js distribution.
for(const name of ['dist/ui/renderer.js','dist/ui/pdf-print.js']){
 const output=results.flatMap(r=>Object.entries(r.metafile.outputs)).find(([path])=>resolve(path)===resolve(name))?.[1];
 if(!output||Object.keys(output.inputs).some(path=>path.replaceAll('\\','/').includes('node_modules/pdfjs-dist/'))||!output.imports.some(i=>i.kind==='dynamic-import'&&i.path==='./pdf-engine.js'&&i.external))throw new Error('Expected deferred local PDF module: '+name);
}
await buildBranding();
for(const brand of ['office-ex','doc-ex','xls-ex','ppt-ex'])await copyFile('dist/desktop/branding/'+brand+'-128.png','dist/ui/'+brand+'.png');
await copyFile('packages/ui/index.html','dist/ui/index.html');await copyFile('packages/ui/verify-docx.html','dist/ui/verify-docx.html');await writeFile('dist/ui/styles.css',(await Promise.all(['packages/ui/styles.css','packages/ui/formula-assistance.css','packages/ui/slides-workspace.css','packages/ui/src/pdf-workspace.css'].map(path=>readFile(path,'utf8')))).join('\n'));
for(const name of ['pdf-print.html','pdf-print.css','fonts.css'])await copyFile('packages/ui/'+name,'dist/ui/'+name);
await writeFile('dist/ui/pdf.worker.mjs',preparePdfWorker(await readFile('node_modules/pdfjs-dist/build/pdf.worker.mjs','utf8')));
for(const name of ['cmaps','standard_fonts','iccs'])await cp('node_modules/pdfjs-dist/'+name,'dist/ui/pdf-assets/'+name,{recursive:true});
await cp('assets/fonts','dist/ui/fonts',{recursive:true});
await writeFile('dist/build-meta.json',JSON.stringify({version:JSON.parse(await readFile('package.json','utf8')).version,outputs:results.map(x=>x.metafile)},null,2)+'\n');
await auditDependencies({stageDir:'dist/licenses'});
console.log(`Built EX Office desktop + sandboxed renderer/worker in ${resolve('dist')}`);
