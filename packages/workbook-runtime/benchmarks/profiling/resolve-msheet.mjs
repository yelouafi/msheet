import fs from 'node:fs';
import path from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {registerHooks,stripTypeScriptTypes} from 'node:module';
import {instrumentCalculationSource,instrumentReadIndexSource} from './instrument-calculation.mjs';
import {instrumentOwnershipSource} from './instrument-ownership.mjs';
const root=process.env.MSHEET_SOURCE_ROOT;
if(!root) throw Error('Set MSHEET_SOURCE_ROOT to the checkout being profiled.');
registerHooks({resolve(specifier,context,nextResolve){
 let stem;
 if(specifier.startsWith('msheet-source:'))stem=root+'/'+specifier.slice('msheet-source:'.length);
 else if(specifier.startsWith('@msheet/')){const [,pkg,...rest]=specifier.split('/');stem=root+'/packages/'+pkg+'/src/'+(rest.length?rest.join('/'):'index');}
 else if(specifier.startsWith('.')&&context.parentURL?.startsWith('file:'))stem=path.resolve(path.dirname(fileURLToPath(context.parentURL)),specifier);
 if(stem){for(const file of [stem,stem+'.ts',stem+'.tsx',stem+'/index.ts',stem.replace(/\.js$/,'.ts')])if(fs.existsSync(file)&&fs.statSync(file).isFile())return nextResolve(pathToFileURL(file).href,context);}
 return nextResolve(specifier,context);
},load(url,context,nextLoad){
 if(url.startsWith(pathToFileURL(root+'/').href)&&url.endsWith('.ts')){
  let input=fs.readFileSync(fileURLToPath(url),'utf8');
  if(url.endsWith('/workbook-runtime/src/features/calculation.ts')&&process.env.PROBE_INSTRUMENT==='1')input=instrumentCalculationSource(input);
  if(url.endsWith('/workbook-runtime/src/internal/read-index.ts')&&process.env.PROBE_INSTRUMENT==='1')input=instrumentReadIndexSource(input);
  if(url.endsWith('/core/src/owned-data.ts') && process.env.PROBE_OWNERSHIP==='1') {
   input=instrumentOwnershipSource(input, process.env.PROBE_REGISTRY === 'partitioned', process.env.PROBE_DEBUG_REGISTRATIONS, process.env.PROBE_OWNERSHIP_CALLERS === '1');
  }
  let source=stripTypeScriptTypes(input,{mode:'transform'});
  const imports=/\bimport\s*\{([^}]+)\}\s*from\s*(['"])([^'"]+)\2\s*;?/g;
  const body=source.replace(imports,'');
  source=source.replace(imports,(all,names,quote,spec)=>{
   const retained=names.split(',').map(s=>s.trim()).filter(Boolean).filter(s=>{
    const local=s.split(/\s+as\s+/).at(-1).trim();
    return new RegExp('\\b'+local+'\\b').test(body);
   });
   return retained.length?'import {'+retained.join(',')+'} from '+quote+spec+quote+';':'';
  });
  return {source,format:'module',shortCircuit:true};
 }
 return nextLoad(url,context);
}});
