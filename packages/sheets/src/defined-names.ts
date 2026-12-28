// SPDX-License-Identifier: MIT
import {assert} from '@office-ex/contracts';
import {patchCommand,validateSheetDefinedNames,type SheetDefinedName,type DeepReadonly,type DocumentSnapshot,type DocumentCommand,type PatchOperation} from '@office-ex/core';
import {parseFormula,serializeFormula,walkFormula,formulaIsSupported,formulaLocalName,isSupportedFunction,canonicalFunctionName,type FormulaNode} from './formula.js';

export type DefinedName=DeepReadonly<SheetDefinedName>;
export interface DefinedNameBook {readonly definedNames?:readonly DefinedName[];readonly sheets:readonly {readonly id:string;readonly name:string;readonly tables?:readonly {readonly name?:string;readonly range?:unknown}[];readonly cells?:Readonly<Record<string,{readonly value:{readonly kind:string;readonly source?:string}}>>}[]}
export function definedNameKey(d:Pick<DefinedName,'name'|'sheetId'>):string{return (d.sheetId??'')+'\0'+d.name.toUpperCase();}
export function resolveDefinedName(book:DefinedNameBook,name:string,sheetId?:string):DefinedName|undefined{
 const upper=name.toUpperCase(),defs=book.definedNames??[];
 return (sheetId===undefined?undefined:defs.find(d=>d.sheetId===sheetId&&d.name.toUpperCase()===upper))??defs.find(d=>d.sheetId===undefined&&d.name.toUpperCase()===upper);
}
export function visibleDefinedNames(book:DefinedNameBook,sheetId?:string):ReadonlySet<string>{
 return new Set((book.definedNames??[]).filter(d=>d.sheetId===undefined||d.sheetId===sheetId).map(d=>d.name.toUpperCase()));
}
/** This profile admits deterministic absolute references only; relative defined
 * names need the Excel evaluation anchor, which is not yet represented. */
export function validateDefinedNameProfile(book:DefinedNameBook):void{
 validateSheetDefinedNames(book.definedNames,new Set(book.sheets.map(s=>s.id)));
 if(!book.definedNames?.length)return;
 const sheets=new Set(book.sheets.map(s=>s.name.toUpperCase())),tables=new Set(book.sheets.flatMap(s=>s.tables?.flatMap(t=>t.name?[t.name.toUpperCase()]:[])??[]));
 for(const d of book.definedNames){
  assert(!tables.has(d.name.toUpperCase()),'unsupported','Defined name conflicts with table');
  const ast=parseFormula(d.source);
  // Catalog expansion must not invalidate existing non-callable named
  // values. Bare identifiers retain their scope; calls select the builtin.
  // Admit only proven value-producing expression forms, not arbitrary
  // expressions that may return a LAMBDA or call a scoped definition.
  if(isSupportedFunction(d.name)){
   const valueOnlyCalls=new Set(['SUM','AVERAGE','MIN','MAX','COUNT','COUNTA','PRODUCT','SUBTOTAL','AGGREGATE','MEDIAN','STDEV','STDEVP','VAR','VARP']);
   const valueOnly=['number','string','boolean','error','reference','range','unary','binary','array'].includes(ast.kind)||
    ast.kind==='call'&&valueOnlyCalls.has(canonicalFunctionName(ast.name));
   assert(valueOnly&&!['LET','LAMBDA'].includes(d.name.toUpperCase()),'unsupported','Ambiguous defined name conflicts with a builtin function');
  }
  assert(formulaIsSupported(ast,visibleDefinedNames(book,d.sheetId)),'unsupported','Unsupported defined name formula');
  walkFormula(ast,n=>{
   if(n.kind==='reference')assert(n.sheet!==undefined&&sheets.has(n.sheet.toUpperCase())&&n.rowAbsolute&&n.columnAbsolute,'unsupported','Defined names require sheet-qualified absolute cell references');
   if(n.kind==='range')assert([n.start,n.end].every(r=>r.sheet!==undefined&&sheets.has(r.sheet.toUpperCase())&&(n.axis==='columns'||r.rowAbsolute)&&(n.axis==='rows'||r.columnAbsolute)),'unsupported','Defined names require sheet-qualified absolute ranges');
  });
 }
}
/** Rewrite only free identifier references. LET bindings are sequential;
 * LAMBDA parameters and native explicit built-ins are never renamed. */
function mapFree(ast:FormulaNode,fn:(name:string,bound:ReadonlySet<string>)=>string,bound:ReadonlySet<string>=new Set()):FormulaNode{
 const map=(n:FormulaNode)=>mapFree(n,fn,bound);
 switch(ast.kind){
 case 'name':return bound.has(formulaLocalName(ast.name))?ast:{...ast,name:fn(ast.name,bound)};
 case 'binary':return {...ast,left:map(ast.left),right:map(ast.right)};
 case 'unary':return {...ast,operand:map(ast.operand)};
 case 'invoke':return {...ast,callee:map(ast.callee),args:ast.args.map(map)};
 case 'array':return {...ast,rows:ast.rows.map(r=>r.map(map))};
 case 'call':{
  const name=canonicalFunctionName(ast.name),local=!ast.explicitBuiltin&&bound.has(formulaLocalName(ast.name));
  if(!local&&name==='LET'&&ast.args.length>=3&&ast.args.length%2===1){
   const inner=new Set(bound),args:FormulaNode[]=[];
   for(let i=0;i<ast.args.length-1;i+=2){const declaration=ast.args[i]!;args.push(declaration,mapFree(ast.args[i+1]!,fn,inner));if(declaration.kind==='name')inner.add(formulaLocalName(declaration.name));}
   args.push(mapFree(ast.args.at(-1)!,fn,inner));return {...ast,args};
  }
  if(!local&&name==='LAMBDA'&&ast.args.length){
   const inner=new Set(bound);for(const p of ast.args.slice(0,-1))if(p.kind==='name')inner.add(formulaLocalName(p.name));
   return {...ast,args:[...ast.args.slice(0,-1),mapFree(ast.args.at(-1)!,fn,inner)]};
  }
  return {...ast,name:local||ast.explicitBuiltin||isSupportedFunction(ast.name)?ast.name:fn(ast.name,bound),args:ast.args.map(map)};
 }
 default:return ast;
 }
}
/** Collect identifiers not declared by a lexical LET/LAMBDA scope. */
export function freeFormulaNames(ast:FormulaNode):ReadonlySet<string>{
 const names=new Set<string>();mapFree(ast,name=>{names.add(name.toUpperCase());return name;});return names;
}
export function assertNameScopePreserved(book:DefinedNameBook,ast:FormulaNode,from:string,to:string):void{
 if(from===to)return;
 for(const name of freeFormulaNames(ast)){
  const a=resolveDefinedName(book,name,from),b=resolveDefinedName(book,name,to);
  assert(a&&b&&definedNameKey(a)===definedNameKey(b),'unsupported','Cross-sheet copy would change a defined-name scope');
 }
}
function workbook(s:DocumentSnapshot){assert(s.document.kind==='sheets','invalid','Expected workbook');return s.document;}
export function changeDefinedName(snapshot:DocumentSnapshot,previous:Pick<DefinedName,'name'|'sheetId'>|undefined,replacement:SheetDefinedName|undefined):DocumentCommand{
 const book=workbook(snapshot),defs=(book.definedNames??[]).map(d=>({...d})),oldKey=previous?definedNameKey(previous):undefined;
 const index=oldKey===undefined?-1:defs.findIndex(d=>definedNameKey(d)===oldKey);
 if(replacement&&definedNameKey(replacement)!==oldKey)assert(!isSupportedFunction(replacement.name),'unsupported','New defined name conflicts with a builtin function');
 assert(!previous||index>=0,'conflict','Defined name changed');
 assert(previous||replacement,'invalid','Missing name change');
 if(replacement){if(index>=0)defs[index]=replacement;else defs.push(replacement);}else defs.splice(index,1);
 const nextBook={...book,definedNames:defs};
 // Scope edits that would retarget references are deliberately guarded. A rename
 // of a used name must resolve to the same replacement in every caller.
 const newKey=replacement?definedNameKey(replacement):undefined;
 const rewrites:PatchOperation[]=[];
 function rewrite(source:string,sheetId?:string):string{
  const before=parseFormula(source);
  assert(formulaIsSupported(before,visibleDefinedNames(book,sheetId)),'unsupported','Unknown formula prevents safe name edit');
  let changed=false;
  const after=mapFree(before,(name,bound)=>{
   const resolved=resolveDefinedName(book,name,sheetId);
   if(!oldKey||!resolved||definedNameKey(resolved)!==oldKey){
    // Adding or changing a local name may not silently capture an existing
    // reference to a different definition.
    const next=resolveDefinedName(nextBook,name,sheetId);
    assert(!resolved||next&&definedNameKey(next)===definedNameKey(resolved),'unsupported','Name change would shadow an existing reference');
    return name;
   }
   if(oldKey===newKey)return name;
   assert(replacement&&previous?.sheetId===replacement.sheetId,'unsupported','Name is in use');
   assert(!bound.has(replacement.name.toUpperCase()),'unsupported','Name rename would capture a lexical variable');
   const next=resolveDefinedName(nextBook,replacement.name,sheetId);
   assert(next&&definedNameKey(next)===newKey,'unsupported','Name rename would change reference scope');
   changed=true;return replacement.name;
  });
  return changed?serializeFormula(after):source;
 }
 // Source/comment-only edits do not touch callers. Identity changes and adds
 // scan the immutable model once, then commit all edits as one undo step.
 if(oldKey!==newKey){
  for(let i=0;i<defs.length;i++){
   const d=defs[i]!;
   // A newly authored replacement formula is interpreted against the new
   // name set; all other definitions must retain their previous bindings.
   if(replacement&&i===(index>=0?index:defs.length-1))continue;
   defs[i]={...d,source:rewrite(d.source,d.sheetId)};
  }
  for(const [i,s]of book.sheets.entries())if(s.dataValidations?.length){
   const rules=s.dataValidations.map(d=>({...d,formula1:rewrite(d.formula1,s.id),...(d.formula2?{formula2:rewrite(d.formula2,s.id)}:{})}));
   if(JSON.stringify(rules)!==JSON.stringify(s.dataValidations))rewrites.push({op:'set',path:['sheets',i,'dataValidations'],value:rules});
  }
  for(const [i,s]of book.sheets.entries())if(s.conditionalRules?.some(r=>r.type==='expression')){
   const rules=s.conditionalRules.map(r=>r.type==='expression'?{...r,formula:rewrite(r.formula,s.id)}:r);
   if(JSON.stringify(rules)!==JSON.stringify(s.conditionalRules))rewrites.push({op:'set',path:['sheets',i,'conditionalRules'],value:rules});
  }
  for(const [i,s] of book.sheets.entries())for(const [key,c] of Object.entries(s.cells))if(c.value.kind==='formula'){
   const source=rewrite(c.value.source,s.id);
   if(source!==c.value.source)rewrites.push({op:'set',path:['sheets',i,'cells',key,'value'],value:{kind:'formula',source}});
  }
 }
 validateDefinedNameProfile(nextBook);
 return patchCommand(snapshot,'SHT-02',[...rewrites,defs.length?{op:'set',path:['definedNames'],value:defs}:{op:'delete',path:['definedNames']}]);
}
export function definedNameUsage(book:DefinedNameBook,target:Pick<DefinedName,'name'|'sheetId'>):{cells:number;definitions:number}{
 const key=definedNameKey(target);let cells=0,definitions=0;
 const uses=(source:string,sheetId?:string)=>{let found=false;try{mapFree(parseFormula(source),name=>{const d=resolveDefinedName(book,name,sheetId);if(d&&definedNameKey(d)===key)found=true;return name;});}catch{/* Unsupported formulas are guarded on identity edits. */}return found;};
 for(const s of book.sheets)for(const c of Object.values(s.cells??{}))if(c.value.kind==='formula'&&c.value.source&&uses(c.value.source,s.id))cells++;
 for(const d of book.definedNames??[])if(definedNameKey(d)!==key&&uses(d.source,d.sheetId))definitions++;
 return {cells,definitions};
}
