// SPDX-License-Identifier: MIT
/** Source-span editing for the function-arguments dialog. No calculation or mutation. */
import {FORMULA_ALIASES,canonicalFunctionName,isFormulaLocalName,formulaSeparators,parseFormula,type ParseFormulaOptions} from './formula.js';
import {formulaFunctionInfo,type FormulaFunctionInfo} from './function-catalog.js';
import {getFormulaAssistance} from './formula-assistance.js';
export type FunctionArgumentInputOptions=Pick<ParseFormulaOptions,'mode'|'locale'>;
export type FunctionArgumentKind='value'|'number'|'number-range'|'text'|'logical'|'range-array'|'criterion'|'date'|'name'|'expression';
export interface FunctionArgumentField {readonly name:string;readonly required:boolean;readonly kind:FunctionArgumentKind;readonly defaultValue?:string;}
export interface FormulaFunctionCall {
 readonly source:string;readonly name:string;readonly canonicalName:string;
 readonly start:number;readonly end:number;readonly open:number;readonly close?:number;
 readonly arguments:readonly {readonly source:string;readonly start:number;readonly end:number}[];
 readonly argumentIndex:number;
}
export interface FunctionArgumentSchema {
 readonly name:string;readonly fixed:readonly string[];
 readonly repeat?:{readonly names:readonly string[];readonly minimumGroups:number};
 readonly tail?:string;readonly maximum:number;readonly requireAny?:boolean;
}
export interface FunctionArgumentDraft {
 readonly call:FormulaFunctionCall;readonly values:readonly string[];readonly supplied:readonly boolean[];
}
export interface FunctionArgumentIssue {readonly kind:'required'|'syntax'|'arity'|'any-required'|'name';readonly index?:number;}
export interface FunctionArgumentBuild {
 readonly source:string;readonly functionSource:string;readonly arguments:readonly string[];
 readonly issues:readonly FunctionArgumentIssue[];
}
const separator=(options:FunctionArgumentInputOptions)=>options.mode==='regional'?formulaSeparators(options.locale??'en-US').argument:',';
const aliases=(options:FunctionArgumentInputOptions)=>options.mode==='regional'?FORMULA_ALIASES[(options.locale??'en-US').split('-')[0]!]??{}:{};
const inputName=(name:string,options:FunctionArgumentInputOptions)=>Object.entries(aliases(options)).find(([,id])=>id===name)?.[0]??name;
interface ScanFrame {kind:'call'|'group'|'array';name?:string;start:number;open:number;argumentStart:number;arguments:{source:string;start:number;end:number}[];}
/** Locate the innermost call under a caret/selection without requiring a finished formula. */
export function locateFormulaFunctionCall(source:string,start:number,end=start,options:FunctionArgumentInputOptions={}):FormulaFunctionCall|undefined{
 if(!source.startsWith('=')||source.length>8192||!Number.isInteger(start)||!Number.isInteger(end)||start<0||end<start||end>source.length)return;
 const stack:ScanFrame[]=[],calls:FormulaFunctionCall[]=[],argumentSeparator=separator(options);
 let word:{text:string;start:number;end:number}|undefined;
 const finish=(frame:ScanFrame,close?:number)=>{
  if(frame.kind!=='call'||!frame.name)return;
  const last=close??source.length;
  if(last>frame.argumentStart||frame.arguments.length)frame.arguments.push({source:source.slice(frame.argumentStart,last),start:frame.argumentStart,end:last});
  const argumentIndex=Math.max(0,frame.arguments.findIndex(arg=>arg.start<=start&&start<=arg.end));
  calls.push({source,name:frame.name,canonicalName:canonicalFunctionName(aliases(options)[frame.name.toUpperCase()]??frame.name),start:frame.start,end:close===undefined?source.length:close+1,open:frame.open,...close===undefined?{}:{close},arguments:frame.arguments,argumentIndex});
 };
 for(let at=1;at<source.length;){const c=source[at]!;
  if(/\s/u.test(c)){at++;continue;}
  if(c==='"'||c==="'"){const quote=c;at++;while(at<source.length){if(source[at++]===quote){if(source[at]===quote){at++;continue;}break;}}word=undefined;continue;}
  if(/[\p{L}_\\]/u.test(c)){const from=at++;while(at<source.length&&/[\p{L}\p{N}_.$\\]/u.test(source[at]!))at++;word={text:source.slice(from,at),start:from,end:at};continue;}
  if(c==='('){const name=word&&/^\s*$/.test(source.slice(word.end,at))?word:undefined;stack.push({kind:name?'call':'group',name:name?.text,start:name?.start??at,open:at,argumentStart:at+1,arguments:[]});}
  else if(c==='{')stack.push({kind:'array',start:at,open:at,argumentStart:at+1,arguments:[]});
  else if(c===')'){const frame=stack.at(-1);if(frame&&frame.kind!=='array'){stack.pop();finish(frame,at);}}
  else if(c==='}'){if(stack.at(-1)?.kind==='array')stack.pop();}
  else if(c===argumentSeparator){const frame=stack.at(-1);if(frame?.kind==='call'){frame.arguments.push({source:source.slice(frame.argumentStart,at),start:frame.argumentStart,end:at});frame.argumentStart=at+1;}}
  word=undefined;at++;
 }
 for(const frame of stack)finish(frame);
 const selected=start!==end;
 const candidates=calls.filter(call=>formulaFunctionInfo(call.canonicalName)&&(selected?call.start>=Math.max(1,start)&&call.end<=end||call.start<=start&&end<=call.end:call.start<=start&&start<=call.end));
 // A whole selected formula chooses the outer call; a caret chooses its inner call.
 candidates.sort((a,b)=>selected?((a.start>=start&&a.end<=end?0:1)-(b.start>=start&&b.end<=end?0:1))||(b.end-b.start)-(a.end-a.start):(a.end-a.start)-(b.end-b.start));
 if(candidates[0])return candidates[0];
 // Clicking fx after a completed root call puts the caret after its closing ')'.
 if(start===source.length)return calls.filter(call=>call.end===source.length&&formulaFunctionInfo(call.canonicalName)).sort((a,b)=>a.start-b.start)[0];
 return;
}
function schemaFromInfo(info:FormulaFunctionInfo):FunctionArgumentSchema{
 const name=info.name;
 if(name==='LET')return{name,fixed:[],repeat:{names:['name#','name_value#'],minimumGroups:1},tail:'calculation',maximum:253};
 if(name==='LAMBDA')return{name,fixed:[],repeat:{names:['[parameter#]'],minimumGroups:0},tail:'calculation',maximum:254};
 if(name==='SWITCH')return{name,fixed:['expression'],repeat:{names:['value#','result#'],minimumGroups:1},tail:'[default]',maximum:255};
 if(name==='TEXTJOIN')return{name,fixed:['delimiter','ignore_empty'],repeat:{names:['text#'],minimumGroups:1},maximum:255};
 if(name==='GETPIVOTDATA')return{name,fixed:['data_field','pivot_table'],repeat:{names:['field#','item#'],minimumGroups:0},maximum:254};
 if(name==='NPV')return{name,fixed:['rate'],repeat:{names:['value#'],minimumGroups:1},maximum:255};
 if(name==='MAP')return{name,fixed:[],repeat:{names:['array#'],minimumGroups:1},tail:'lambda',maximum:255};
 if(name==='CHOOSECOLS'||name==='CHOOSEROWS')return{name,fixed:['array'],repeat:{names:[name==='CHOOSECOLS'?'col_num#':'row_num#'],minimumGroups:1},maximum:255};
 if(name==='SORTBY')return{name,fixed:['array'],repeat:{names:['by_array#','[sort_order#]'],minimumGroups:1},maximum:255};
 if(name==='SEQUENCE')return{name,fixed:['[rows]','[columns]','[start]','[step]'],maximum:4,requireAny:true};
 if(name==='IFS')return{name,fixed:[],repeat:{names:['logical_test#','value_if_true#'],minimumGroups:1},maximum:254};
 if(name==='COUNTIFS')return{name,fixed:[],repeat:{names:['criteria_range#','criteria#'],minimumGroups:1},maximum:254};
 if(['SUMIFS','AVERAGEIFS','MINIFS','MAXIFS'].includes(name))return{name,fixed:[info.parameters[0]!],repeat:{names:['criteria_range#','criteria#'],minimumGroups:1},maximum:255};
 const ellipsis=info.parameters.indexOf('…');
 if(ellipsis!==-1){
  if(name==='CHOOSE')return{name,fixed:['index_num'],repeat:{names:['value#'],minimumGroups:1},maximum:255};
  const base=info.parameters[0]!.replace(/[\[\]]/g,'').replace(/\d+$/,'');
  return{name,fixed:[],repeat:{names:[base+'#'],minimumGroups:1},maximum:255};
 }
 return{name,fixed:info.parameters,maximum:info.parameters.length};
}
export function functionArgumentSchema(name:string):FunctionArgumentSchema|undefined{const info=formulaFunctionInfo(name);return info?schemaFromInfo(info):undefined;}
const optional=(name:string)=>name.startsWith('[');
const clean=(name:string)=>name.replace(/[\[\]]/g,'');
const defaultArguments:Readonly<Record<string,Readonly<Record<string,string>>>>={
 ACCRINT:{par:'1000',basis:'0',calc_method:'TRUE'},AMORLINC:{basis:'0'},AMORDEGRC:{basis:'0'},ODDFPRICE:{basis:'0'},ODDFYIELD:{basis:'0'},ODDLPRICE:{basis:'0'},ODDLYIELD:{basis:'0'},VDB:{factor:'2',no_switch:'FALSE'},ACCRINTM:{par:'1000',basis:'0'},COUPDAYBS:{basis:'0'},COUPDAYS:{basis:'0'},COUPDAYSNC:{basis:'0'},COUPNCD:{basis:'0'},COUPPCD:{basis:'0'},COUPNUM:{basis:'0'},PRICE:{basis:'0'},YIELD:{basis:'0'},DURATION:{basis:'0'},MDURATION:{basis:'0'},PRICEMAT:{basis:'0'},YIELDMAT:{basis:'0'},
 INDIRECT:{a1:'TRUE'}, ADDRESS:{abs_num:'1',a1:'TRUE'},FIXED:{decimals:'2',no_commas:'FALSE'},'TEXTBEFORE':{instance_num:'1',match_mode:'0',match_end:'0'},'TEXTAFTER':{instance_num:'1',match_mode:'0',match_end:'0'},YEARFRAC:{basis:'0'},ROMAN:{form:'0'},COMPLEX:{suffix:'"i"'},
 RATE:{fv:'0',type:'0',guess:'0.1'},DB:{month:'12'},DDB:{factor:'2'},XIRR:{guess:'0.1'},TEXTJOIN:{},'WORKDAY.INTL':{weekend:'1'},'NETWORKDAYS.INTL':{weekend:'1'},
 PMT:{fv:'0',type:'0'},PV:{fv:'0',type:'0'},FV:{pv:'0',type:'0'},NPER:{fv:'0',type:'0'},IPMT:{fv:'0',type:'0'},PPMT:{fv:'0',type:'0'},IRR:{guess:'0.1'},LOG:{base:'10'},WEEKNUM:{return_type:'1'},RANK:{order:'0'},'RANK.EQ':{order:'0'},'RANK.AVG':{order:'0'},
 TOCOL:{ignore:'0',scan_by_column:'FALSE'},TOROW:{ignore:'0',scan_by_column:'FALSE'},
 RANDARRAY:{rows:'1',columns:'1',min:'0',max:'1',whole_number:'FALSE'},SEQUENCE:{rows:'1',columns:'1',start:'1',step:'1'},SORT:{sort_index:'1',sort_order:'1',by_col:'FALSE'},UNIQUE:{by_col:'FALSE',exactly_once:'FALSE'},
 XLOOKUP:{match_mode:'0',search_mode:'1'},XMATCH:{match_mode:'0',search_mode:'1'},MATCH:{match_type:'1'},
 VLOOKUP:{range_lookup:'TRUE'},HLOOKUP:{range_lookup:'TRUE'},TRUNC:{num_digits:'0'},LEFT:{num_chars:'1'},RIGHT:{num_chars:'1'},FIND:{start_num:'1'},SEARCH:{start_num:'1'},WEEKDAY:{return_type:'1'}
};
function argumentKind(functionName:string,name:string):FunctionArgumentKind{
 if(['settlement','maturity','issue','first_interest','first_coupon','last_interest','date_purchased','first_period'].includes(name))return'date';
 if(['probability','alpha','beta','deg_freedom','deg_freedom1','deg_freedom2','tails','standard_dev','size','investment','redemption','discount','pr','basis','coupon','frequency','yld','par','start_period','end_period','factor'].includes(name))return'number';
 if(['BETADIST','BETAINV','BETA.DIST','BETA.INV'].includes(functionName)&&['x','A','B'].includes(name))return'number';

 if(functionName==='LET'&&/^name\d+$/.test(name)||functionName==='LAMBDA'&&/^parameter\d+$/.test(name))return'name';
 if(name==='calculation'||name==='lambda')return'expression';
 if(['lookup_vector','result_vector','col_delimiter','row_delimiter','pivot_table'].includes(name)||/^ref\d+$/.test(name))return'range-array';
 if(['function_num','options','decimals','num_bytes'].includes(name))return'number';
 if(['vector','values','ref','holidays','known_y','known_x','database','criteria','dates','schedule','reference','coefficients','array_x','array_y'].includes(name))return'range-array';
 if(['rate','nper','pmt','pv','fv','per','cost','salvage','life','type','guess','places','order','quart','shift_amount','base','x_num','y_num','numerator','denominator','nominal_rate','effect_rate','npery','number_chosen'].includes(name))return'number';
 if(['scan_by_column','ignore_empty','cumulative','method','a1','no_commas','no_switch','whole_number','calc_method'].includes(name))return'logical';
 if(name==='ignore'||name==='wrap_count'||/^(?:col|row)_num\d+$/.test(name))return'number';
 if(/(?:^|_)array\d*$/.test(name)||/range\d*$/.test(name)||name==='include')return'range-array';
 if(/^criteria\d*$/.test(name))return'criterion';
 if(name==='serial_number'||name==='start_date'||name==='end_date')return'date';
 if(/^logical|^value_if_true/.test(name)&&!name.startsWith('value_')||['range_lookup','by_col','exactly_once'].includes(name))return'logical';
 if(/^number\d+$/.test(name))return'number-range';
 if(['delimiter','format_text','from_unit','to_unit','suffix','sheet_text','date_text','time_text','unit','decimal_separator','group_separator','inumber','inumber1','inumber2'].includes(name)||/text\d*$/.test(name)||['old_text','new_text','find_text','within_text'].includes(name))return'text';
 if(['number','num_digits','divisor','power','num_chars','start_num','instance_num','number_times','index_num','row_num','column_num','col_index_num','row_index_num','k','match_type','match_mode','search_mode','year','month','day','hour','minute','second','return_type','months','rows','columns','cols','height','width','bottom','top','start','step','sort_index','sort_order'].includes(name)||/^sort_order\d+$/.test(name))return'number';
 return'value';
}
export function initialFunctionArgumentCount(name:string,existingCount=0):number{
 const schema=functionArgumentSchema(name);if(!schema)return 0;
 if(!schema.repeat)return Math.max(schema.fixed.length,existingCount);
 const tail=schema.tail?1:0,size=schema.repeat.names.length,prefix=schema.fixed.length;
 const remaining=Math.max(0,existingCount-prefix-(schema.tail&&!optional(schema.tail)?1:0));
 const groups=Math.max(schema.repeat.minimumGroups,schema.tail&&optional(schema.tail)?Math.floor(remaining/size):Math.ceil(remaining/size));
 return prefix+groups*size+tail;
}
export function functionArgumentFields(name:string,count:number):readonly FunctionArgumentField[]{
 const schema=functionArgumentSchema(name);if(!schema||!Number.isInteger(count)||count<0||count>256)return[];
 const result:FunctionArgumentField[]=[];
 for(let i=0;i<count;i++){
  let label=schema.fixed[i],required=label!==undefined&&!optional(label);
  if(label===undefined&&schema.tail&&i===count-1){label=schema.tail;required=!optional(label);}
  if(label===undefined&&schema.repeat){const offset=i-schema.fixed.length,group=Math.floor(offset/schema.repeat.names.length),template=schema.repeat.names[offset%schema.repeat.names.length]!;label=template.replaceAll('#',String(group+1));required=group<schema.repeat.minimumGroups&&!optional(template);}
  label??='argument'+(i+1);
  const cleaned=clean(label),defaultValue=defaultArguments[schema.name]?.[cleaned]??(schema.name==='SORTBY'&&/^sort_order\d+$/.test(cleaned)?'1':undefined);
  result.push({name:cleaned,required,kind:argumentKind(schema.name,cleaned),...defaultValue===undefined?{}:{defaultValue}});
 }
 return result;
}
/** Create a local draft; opening or cancelling it cannot edit a workbook. */
export function createFunctionArgumentDraft(source:string,start:number,end=start,name?:string,options:FunctionArgumentInputOptions={}):FunctionArgumentDraft|undefined{
 if(source.length>8192||!Number.isInteger(start)||!Number.isInteger(end)||end<start)return;
 let call=name?undefined:locateFormulaFunctionCall(source,start,end,options);
 if(!call){
  if(!name)return;
  const info=formulaFunctionInfo(name);if(!info)return;
  if(!source.startsWith('=')){source='=';start=end=1;}
  start=Math.max(1,Math.min(source.length,start));end=Math.max(start,Math.min(source.length,end));
  const completion=start===end?getFormulaAssistance(source,start,options).completion:undefined;
  if(completion){start=completion.start;end=completion.end;}
  const nameText=inputName(info.name,options),tail=source.slice(end),space=tail.match(/^\s*/)?.[0].length??0;
  if(completion&&tail[space]==='('){
   const next=source.slice(0,start)+nameText+tail;
   call=locateFormulaFunctionCall(next,start+nameText.length+space+1,undefined,options);
  }else{
   const text=nameText+'()',next=source.slice(0,start)+text+tail;
   call={source:next,name:nameText,canonicalName:info.name,start,end:start+text.length,open:start+nameText.length,close:start+text.length-1,arguments:[],argumentIndex:0};
  }
  if(!call)return;
 }
 const count=initialFunctionArgumentCount(call.canonicalName,call.arguments.length),values=Array.from({length:count},(_,i)=>call!.arguments[i]?.source.trim()??''),supplied=Array.from({length:count},(_,i)=>i<call!.arguments.length);
 return{call,values,supplied};
}
export function changeFunctionArgumentCount(draft:FunctionArgumentDraft,add:boolean):FunctionArgumentDraft{
 const schema=functionArgumentSchema(draft.call.canonicalName);if(!schema?.repeat)return draft;
 const step=schema.repeat.names.length,tail=schema.tail?1:0,minimum=schema.fixed.length+schema.repeat.minimumGroups*step+tail;
 if(add&&draft.values.length+step>schema.maximum||!add&&draft.values.length-step<minimum)return draft;
 const values=[...draft.values],supplied=[...draft.supplied],at=values.length-tail;
 if(add){values.splice(at,0,...Array<string>(step).fill(''));supplied.splice(at,0,...Array<boolean>(step).fill(false));}
 else{values.splice(at-step,step);supplied.splice(at-step,step);}
 return{...draft,values,supplied};
}
export function buildFunctionArguments(draft:FunctionArgumentDraft,options:FunctionArgumentInputOptions={}):FunctionArgumentBuild{
 const schema=functionArgumentSchema(draft.call.canonicalName),values=draft.values.map(v=>v.trim()),issues:FunctionArgumentIssue[]=[];
 if(!schema)return{source:draft.call.source,functionSource:'',arguments:values,issues:[{kind:'syntax'}]};
 const fields=functionArgumentFields(schema.name,values.length),present=(i:number)=>!!values[i]||!!draft.supplied[i];
 for(const [i,value] of values.entries()){
  if(fields[i]?.required&&!present(i))issues.push({kind:'required',index:i});
  if(!value)continue;
  if(fields[i]?.kind==='name'){if(!isFormulaLocalName(value,schema.name==='LAMBDA'))issues.push({kind:'name',index:i});continue;}
  try{parseFormula('='+value,options);}catch{issues.push({kind:'syntax',index:i});}
 }
 if(values.length>schema.maximum)issues.push({kind:'arity'});
 if((schema.name==='TAKE'||schema.name==='DROP')&&!values[1]&&!values[2])issues.push({kind:'any-required'});
 if(schema.requireAny&&!values.some((v,i)=>v!==''&&present(i)))issues.push({kind:'any-required'});
 let included:number[]=[];
 if(schema.repeat){
  included=Array.from({length:schema.fixed.length},(_,i)=>i);
  const size=schema.repeat.names.length,tail=schema.tail?1:0,stop=values.length-tail;
  for(let offset=schema.fixed.length,group=0;offset<stop;offset+=size,group++){
   const active=Array.from({length:Math.min(size,stop-offset)},(_,i)=>offset+i).some(present);
   if(group>=schema.repeat.minimumGroups&&!active)continue;
   for(let i=0;i<size&&offset+i<stop;i++){
    const index=offset+i;
    if(active&&!optional(schema.repeat.names[i]!)&&!present(index)&&!issues.some(x=>x.kind==='required'&&x.index===index))issues.push({kind:'required',index});
    included.push(index);
   }
  }
  if(schema.tail)included.push(values.length-1);
 }else included=values.map((_,i)=>i);
 while(included.length&&!present(included.at(-1)!))included.pop();
 const args=included.map(i=>values[i]!),functionSource='='+draft.call.name+'('+args.join(separator(options))+')',source=draft.call.source.slice(0,draft.call.start)+functionSource.slice(1)+draft.call.source.slice(draft.call.end);
 if(source.length>8192)issues.push({kind:'syntax'});
 else try{parseFormula(source,options);}catch{if(!issues.length)issues.push({kind:'syntax'});}
 return{source,functionSource,arguments:values,issues};
}
