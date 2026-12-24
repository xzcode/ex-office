// SPDX-License-Identifier: MIT
/** Closed DrawingML chart graph: plain one-cell anchors, local column
 * references, clustered column/standard line/pie, stock axes and legend.
 * Reject unsupported chart markup, external dependencies, cached/opaque
 * values or custom appearance instead of losing it during an edit. */
import {OfficeError} from '@office-ex/contracts';
import type {DeepReadonly,SheetChart,SheetChartAxis,SheetChartKind,SheetChartSeries,SheetRange} from '@office-ex/core';
import {columnName,parseFormula} from '@office-ex/sheets';
import type {Element} from '@xmldom/xmldom';
import {parseXml,childElements} from './xml.js';
import type {OpcPackage} from './opc.js';
import type {ContainerOptions} from './limits.js';
const X='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',A='http://schemas.openxmlformats.org/drawingml/2006/main',C='http://schemas.openxmlformats.org/drawingml/2006/chart',R='http://schemas.openxmlformats.org/officeDocument/2006/relationships',PKG='http://schemas.openxmlformats.org/package/2006/relationships',XMLNS='http://www.w3.org/2000/xmlns/';
const DRAWING='application/vnd.openxmlformats-officedocument.drawing+xml',CHART='application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
const enc=new TextEncoder();
const xml=(s:string)=>enc.encode('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+s);
function need(v:unknown,m:string):asserts v{if(!v)throw new OfficeError('unsupported','XLSX chart: '+m);}
function get(e:Element,k:string){return e.hasAttribute(k)?e.getAttribute(k)??undefined:undefined;}
function attrs(e:Element,keys:readonly string[]=[]){for(let i=0;i<e.attributes.length;i++){const a=e.attributes.item(i)!;if(a.namespaceURI===XMLNS)continue;need(keys.includes(a.namespaceURI===R?'r:'+a.localName:a.namespaceURI?'?'+a.name:a.name),'Unknown chart attribute '+a.name);}}
function kids(e:Element,ns:string,names:readonly string[]):Element[]{for(let n=e.firstChild;n;n=n.nextSibling)need(n.nodeType===1||n.nodeType===3&&!(n.nodeValue??'').trim(),'Unexpected chart text');const c=childElements(e);need(c.every(x=>x.namespaceURI===ns&&names.includes(x.localName??'')),'Unsupported chart element in '+e.localName);return c;}
function one(c:Element[],n:string,required=true){const a=c.filter(x=>x.localName===n);need(a.length<2&&(!required||a.length===1),'Unexpected '+n+' cardinality');return a[0];}
function leaf(e:Element,keys:readonly string[]=[]){attrs(e,keys);for(let n=e.firstChild;n;n=n.nextSibling)need(n.nodeType===3||n.nodeType===4,'Unexpected nested chart content');return e.textContent??'';}
function empty(e:Element,keys:readonly string[]=[]){need(leaf(e,keys)==='','Unexpected chart text');}
function number(v:string|undefined,min=0,max=2147483647){need(v!==undefined&&/^\d+$/.test(v),'Invalid chart integer');const n=Number(v);need(Number.isSafeInteger(n)&&n>=min&&n<=max,'Chart integer outside budget');return n;}
function val(e:Element,value:string){empty(e,['val']);need(get(e,'val')===value,'Unsupported '+e.localName);}
function root(bytes:Uint8Array,ns:string,name:string,options:ContainerOptions){const e=parseXml(bytes,options).documentElement;need(e?.namespaceURI===ns&&e.localName===name,'Unexpected chart root');attrs(e);return e;}
function ref(e:Element,sheet:string,category=false,single=false):SheetRange{
 attrs(e);const wrapper=kids(e,C,category?['numRef','strRef']:single?['strRef']:['numRef']);
 need(wrapper.length===1,'Missing chart reference');attrs(wrapper[0]!);const f=one(kids(wrapper[0]!,C,['f']),'f')!;
 const ast=parseFormula('='+leaf(f));
 need(ast.kind==='reference'||ast.kind==='range'&&!ast.axis,'Chart requires explicit cell range');
 const a=ast.kind==='reference'?ast:ast.start,b=ast.kind==='reference'?ast:ast.end;
 need(a.sheet?.toLowerCase()===sheet.toLowerCase()&&(!b.sheet||b.sheet.toLowerCase()===sheet.toLowerCase())&&a.column===b.column&&b.row>=a.row&&b.row-a.row<10000&&(!single||a.row===b.row),'Chart source must be a local column');
 return {row:a.row,column:a.column,rowCount:b.row-a.row+1,columnCount:1};
}
function defaultLine(e:Element){attrs(e);const line=one(kids(e,A,['ln']),'ln')!;attrs(line);val(one(kids(line,A,['prstDash']),'prstDash')!,'solid');}
function floatVal(e:Element):number{
 empty(e,['val']);const v=get(e,'val');need(v!==undefined&&/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/.test(v)&&Number.isFinite(Number(v)),'Invalid chart numeric axis value');return Number(v);
}
function readTitle(e:Element):string{
 attrs(e);const c=kids(e,C,['tx','layout','overlay']),tx=one(c,'tx')!;attrs(tx);
 const layout=one(c,'layout',false);if(layout)empty(layout);const overlay=one(c,'overlay',false);if(overlay)val(overlay,'0');
 const rich=one(kids(tx,C,['rich']),'rich')!;attrs(rich);
 const body=kids(rich,A,['bodyPr','lstStyle','p']);empty(one(body,'bodyPr')!);const list=one(body,'lstStyle',false);if(list)empty(list);
 const paragraph=one(body,'p')!;attrs(paragraph);
 const runs=kids(paragraph,A,['pPr','r','endParaRPr']),pPr=one(runs,'pPr',false);if(pPr){attrs(pPr);const def=one(kids(pPr,A,['defRPr']),'defRPr',false);if(def)empty(def);}
 const end=one(runs,'endParaRPr',false);if(end)empty(end);
 const r=one(runs,'r')!;attrs(r);const rc=kids(r,A,['rPr','t']),rp=one(rc,'rPr',false);if(rp)empty(rp);
 const value=leaf(one(rc,'t')!);need(value.length>0&&value.length<=255&&!/[\x00-\x1f\ufffe\uffff]/.test(value),'Unsupported chart title');return value;
}
function readColor(e:Element,line:boolean):string|undefined{
 attrs(e);const nodes=kids(e,A,['solidFill','ln']);const ln=one(nodes,'ln',false),fill=one(nodes,'solidFill',false);
 const color=(el:Element)=>{attrs(el);const c=one(kids(el,A,['srgbClr']),'srgbClr')!;empty(c,['val']);const v=get(c,'val');need(v&&/^[0-9A-Fa-f]{6}$/.test(v),'Unsupported chart color');return v.toUpperCase();};
 if(line){
  need(!fill&&ln,'Unsupported line shape style');attrs(ln);const c=kids(ln,A,['solidFill','prstDash']),dash=one(c,'prstDash',false);if(dash)val(dash,'solid');
  const f=one(c,'solidFill',false);return f?color(f):undefined;
 }
 // Existing independent column and pie fixtures use the default line.
 if(ln){attrs(ln);val(one(kids(ln,A,['prstDash']),'prstDash')!,'solid');}
 return fill?color(fill):undefined;
}
function dataLabelFlag(e:Element):boolean{
 attrs(e);const c=kids(e,C,['showLegendKey','showVal','showCatName','showSerName','showPercent','showBubbleSize']);
 for(const child of c){empty(child,['val']);need(get(child,'val')===(child.localName==='showVal'?'1':'0'),'Unsupported data label options');}
 need(!!one(c,'showVal',false),'Missing show-value label');return true;
}
function readAxis(e:Element,type:'catAx'|'valAx',id:string,cross:string,position:string,secondary=false):SheetChartAxis|undefined{
 attrs(e);const c=kids(e,C,['axId','scaling','delete','axPos','majorGridlines','title','majorTickMark','minorTickMark','tickLblPos','crossAx','crosses','crossBetween','lblOffset','majorUnit','numFmt']);
 val(one(c,'axId')!,id);val(one(c,'crossAx')!,cross);
 const scale=one(c,'scaling')!;attrs(scale);const sc=kids(scale,C,['orientation','max','min']);val(one(sc,'orientation')!,'minMax');
 const pos=one(c,'axPos')!;empty(pos,['val']);need(get(pos,'val')===position||!secondary&&get(pos,'val')==='l'&&position==='b','Unsupported axis position');
 const deleted=one(c,'delete',false);if(deleted)val(deleted,'0');
 for(const k of ['majorTickMark','minorTickMark']){const x=one(c,k,false);if(x)val(x,'none');}
 const tick=one(c,'tickLblPos',false);if(tick)val(tick,'nextTo');
 const grid=one(c,'majorGridlines',false);if(grid){need(type==='valAx','Category gridline profile');empty(grid);}
 const label=one(c,'lblOffset',false);if(label){need(type==='catAx','Value label offset');val(label,'100');}
 const crosses=one(c,'crosses',false);if(crosses)val(crosses,secondary?'max':'autoZero');
 const between=one(c,'crossBetween',false);if(between){need(type==='valAx','Category crossBetween');val(between,'between');}
 const fmt=one(c,'numFmt',false);if(fmt){empty(fmt,['formatCode','sourceLinked']);need(get(fmt,'formatCode')==='General'&&['1','true'].includes(get(fmt,'sourceLinked')??''),'Custom axis number format');}
 const title=one(c,'title',false),min=one(sc,'min',false),max=one(sc,'max',false),unit=one(c,'majorUnit',false);
 need(type==='valAx'||!min&&!max&&!unit,'Category numeric bounds');
 const out:SheetChartAxis={...title?{title:readTitle(title)}:{},...min?{minimum:floatVal(min)}:{},...max?{maximum:floatVal(max)}:{},...unit?{majorUnit:floatVal(unit)}:{}};
 return Object.keys(out).length?out:undefined;
}
function readChart(bytes:Uint8Array,sheet:string,options:ContainerOptions):Omit<SheetChart,'anchor'>{
 const top=root(bytes,C,'chartSpace',options),chart=one(kids(top,C,['chart']),'chart')!;attrs(chart);
 const ch=kids(chart,C,['title','autoTitleDeleted','plotArea','legend','plotVisOnly','dispBlanksAs']);
 const title=one(ch,'title',false),autoTitle=one(ch,'autoTitleDeleted',false);if(autoTitle)val(autoTitle,title?'0':'1');
 const legend=one(ch,'legend',false);let legendMode:SheetChart['legend']=legend?undefined:'none';
 if(legend){attrs(legend);const nodes=kids(legend,C,['legendPos','layout','overlay']),pos=one(nodes,'legendPos')!;empty(pos,['val']);const mode=get(pos,'val');need(mode&&['r','l','t','b'].includes(mode),'Unsupported chart legend placement');legendMode=({l:'left',t:'top',b:'bottom'} as const)[mode as 'l'|'t'|'b'];const layout=one(nodes,'layout',false);if(layout)empty(layout);const overlay=one(nodes,'overlay',false);if(overlay)val(overlay,'0');}
 const visible=one(ch,'plotVisOnly',false);if(visible)val(visible,'1');
 const blank=one(ch,'dispBlanksAs',false);if(blank)val(blank,'gap');
 const plot=one(ch,'plotArea')!;attrs(plot);const p=kids(plot,C,['layout','barChart','lineChart','pieChart','areaChart','doughnutChart','scatterChart','catAx','valAx']);const layout=one(p,'layout',false);if(layout)empty(layout);
 const types=p.filter(e=>['barChart','lineChart','pieChart','areaChart','doughnutChart','scatterChart'].includes(e.localName??''));need(types.length===1||types.length===2&&types[0]!.localName==='barChart'&&types[1]!.localName==='lineChart','Unsupported mixed chart types');
 let categories:SheetRange|undefined,kind:SheetChartKind='column',holeSize:number|undefined,comboColumnCount:number|undefined,dataLabels:boolean|undefined;
 let primaryIds:string[]=[],secondaryId:string|undefined;
 const series:SheetChartSeries[]=[];
 for(const [group,t]of types.entries()){
  attrs(t);const type=t.localName!,isBar=type==='barChart',scatter=type==='scatterChart',circular=type==='pieChart'||type==='doughnutChart';
  const nodes=kids(t,C,isBar?['barDir','grouping','varyColors','ser','dLbls','gapWidth','axId']:type==='lineChart'||type==='areaChart'?['grouping','varyColors','ser','dLbls','axId','marker','smooth']:scatter?['scatterStyle','varyColors','ser','dLbls','axId']:['varyColors','ser','dLbls','firstSliceAng','holeSize']);
  const read=(k:string,v:string)=>{const el=one(nodes,k,false);if(el)val(el,v);};
  let groupKind:SheetChartKind;
  if(isBar){const direction=one(nodes,'barDir')!;empty(direction,['val']);need(['col','bar'].includes(get(direction,'val')??''),'Unsupported bar direction');groupKind=get(direction,'val')==='bar'?'bar':'column';val(one(nodes,'grouping')!,'clustered');read('gapWidth','150');read('varyColors','0');}
  else if(type==='lineChart'||type==='areaChart'){groupKind=type==='lineChart'?'line':'area';val(one(nodes,'grouping')!,'standard');read('varyColors','0');read('marker','0');read('smooth','0');}
  else if(scatter){groupKind='scatter';val(one(nodes,'scatterStyle')!,'marker');read('varyColors','0');}
  else{groupKind=type==='pieChart'?'pie':'doughnut';read('varyColors','1');read('firstSliceAng','0');if(type==='doughnutChart'){const h=one(nodes,'holeSize',false);if(h){empty(h,['val']);const n=number(get(h,'val'),10,90);if(n!==50)holeSize=n;}}else need(!one(nodes,'holeSize',false),'Pie hole size');}
  if(group===0)kind=groupKind;else{need(kind==='column'&&groupKind==='line','Only column/line combinations represented');kind='combo';comboColumnCount=series.length;}
  const flags=one(nodes,'dLbls',false),show=flags?dataLabelFlag(flags):false;if(group===0)dataLabels=show;else need(show===dataLabels,'Per-group labels outside profile');
  const axes=nodes.filter(e=>e.localName==='axId');if(circular)need(!axes.length&&types.length===1,'Circular chart axes');else{
   need(axes.length===2,'Missing chart axes');const ids=axes.map(a=>{empty(a,['val']);const id=get(a,'val')!;number(id,1);return id;});need(ids[0]!==ids[1],'Duplicate chart axis');
   if(group===0)primaryIds=ids;else{need(ids[0]===primaryIds[0],'Independent secondary category axes outside profile');if(ids[1]!==primaryIds[1])secondaryId=ids[1];}
  }
  const ss=nodes.filter(e=>e.localName==='ser');need(ss.length>0&&ss.length<=(circular?1:16),'Chart series budget');
  for(const s of ss){
   attrs(s);const c=kids(s,C,['idx','order','tx','spPr','marker','cat','val','xVal','yVal','smooth']);const i=series.length;
   val(one(c,'idx')!,String(i));val(one(c,'order')!,String(i));
   const sp=one(c,'spPr',false),color=sp?readColor(sp,groupKind==='line'||scatter):undefined;need(!circular||!color,'Circular per-series color outside profile');
   const marker=one(c,'marker',false);if(marker){need(groupKind==='line'||scatter,'Unsupported marker');attrs(marker);const m=kids(marker,C,['symbol','size','spPr']);val(one(m,'symbol')!,scatter?'circle':'none');const size=one(m,'size',false);if(size)val(size,'5');const mp=one(m,'spPr',false);if(mp){const mc=readColor(mp,false);need(!mc||mc===color,'Independent marker color outside profile');}}
   const smooth=one(c,'smooth',false);if(smooth)val(smooth,'0');
   need(!one(c,scatter?'cat':'xVal',false)&&!one(c,scatter?'val':'yVal',false),'Unexpected chart data reference');
   const cat=ref(one(c,scatter?'xVal':'cat')!,sheet,!scatter),values=ref(one(c,scatter?'yVal':'val')!,sheet);
   if(categories)need(JSON.stringify(cat)===JSON.stringify(categories),'Different chart category ranges');else categories=cat;
   need(cat.rowCount===values.rowCount,'Chart range length mismatch');const tx=one(c,'tx',false),label=tx?ref(tx,sheet,false,true):undefined;
   series.push({values,...label?{label:{row:label.row,column:label.column}}:{},...color?{color}:{}});
  }
 }
 need(series.length<=16,'Chart series budget');const allAxes=p.filter(e=>e.localName==='catAx'||e.localName==='valAx');
 let xAxis:SheetChartAxis|undefined,yAxis:SheetChartAxis|undefined,secondaryAxis:SheetChartAxis|undefined;
 if(kind==='pie'||kind==='doughnut')need(!allAxes.length,'Circular axes');else{
  need(allAxes.length===(secondaryId?3:2),'Unexpected chart axis count');
  const find=(id:string,type:'catAx'|'valAx')=>{const matches=allAxes.filter(a=>a.localName===type&&get(one(kids(a,C,['axId','scaling','delete','axPos','majorGridlines','title','majorTickMark','minorTickMark','tickLblPos','crossAx','crosses','crossBetween','lblOffset','majorUnit','numFmt']),'axId')!,'val')===id);need(matches.length===1,'Missing/duplicate axis');return matches[0]!;};
  const xType=kind==='scatter'?'valAx':'catAx',x=primaryIds[0]!,y=primaryIds[1]!;
  xAxis=readAxis(find(x,xType),xType,x,y,kind==='bar'?'l':'b');yAxis=readAxis(find(y,'valAx'),'valAx',y,x,kind==='bar'?'b':'l');
  if(secondaryId)secondaryAxis=readAxis(find(secondaryId,'valAx'),'valAx',secondaryId,x,'r',true)??{};
 }
 return {kind,categories:categories!,series,...title?{title:readTitle(title)}:{},...legendMode?{legend:legendMode}:{},...dataLabels?{dataLabels:true}:{},...xAxis?{xAxis}:{},...yAxis?{yAxis}:{},...secondaryAxis?{secondaryAxis}:{},...comboColumnCount!==undefined?{comboColumnCount}:{},...holeSize!==undefined?{holeSize}:{}};
}
export function chartRelationFile(path:string){const i=path.lastIndexOf('/');return path.slice(0,i+1)+'_rels/'+path.slice(i+1)+'.rels';}
export interface SheetChartGraph {charts:SheetChart[];parts:string[];typedParts:string[]}
export function readChartGraph(opc:OpcPackage,worksheet:string,drawing:Element,sheet:string,options:ContainerOptions,expected:Set<string>):SheetChartGraph{
 empty(drawing,['r:id']);const refs=opc.relationships.get(worksheet)??[];
 need(refs.length===1&&refs[0]!.id===drawing.getAttributeNS(R,'id')&&refs[0]!.type===R+'/drawing'&&refs[0]!.mode==='Internal'&&refs[0]!.targetPart&&!refs[0]!.fragment,'Unexpected worksheet drawing relationship');
 const path=refs[0]!.targetPart!,relFile=chartRelationFile(worksheet),drawingRel=chartRelationFile(path);
 const parts=[relFile,path,drawingRel],typedParts=[path];
 const claim=(p:string,type?:string)=>{need(!expected.has(p)&&opc.parts.has(p)&&(!type||opc.contentTypes.get(p)===type),'Missing or aliased chart part');expected.add(p);};
 claim(relFile);claim(path,DRAWING);claim(drawingRel);
 const top=root(opc.parts.get(path)!,X,'wsDr',options),anchors=kids(top,X,['oneCellAnchor']),rels=opc.relationships.get(path)??[];
 need(anchors.length>0&&anchors.length<=32&&anchors.length===rels.length,'Chart drawing count');const seen=new Set<string>();
 const charts=anchors.map(a=>{
  attrs(a);const c=kids(a,X,['from','ext','graphicFrame','clientData']),from=one(c,'from')!,ext=one(c,'ext')!,frame=one(c,'graphicFrame')!;
  attrs(from);const f=kids(from,X,['col','colOff','row','rowOff']),anchor={row:number(leaf(one(f,'row')!),0,1048575)+1,column:number(leaf(one(f,'col')!),0,16383)+1,offsetX:number(leaf(one(f,'colOff')!),0,10000000),offsetY:number(leaf(one(f,'rowOff')!),0,10000000),width:number(get(ext,'cx'),1,50000000),height:number(get(ext,'cy'),1,50000000)};
  empty(ext,['cx','cy']);empty(one(c,'clientData')!);attrs(frame);
  const fc=childElements(frame);need(fc.length===3&&fc[0]!.namespaceURI===X&&fc[0]!.localName==='nvGraphicFramePr'&&fc[1]!.namespaceURI===X&&fc[1]!.localName==='xfrm'&&fc[2]!.namespaceURI===A&&fc[2]!.localName==='graphic','Unsupported chart frame');attrs(fc[0]!);const nv=kids(fc[0]!,X,['cNvPr','cNvGraphicFramePr']);const identity=one(nv,'cNvPr')!;empty(identity,['id','name']);number(get(identity,'id'),1);empty(one(nv,'cNvGraphicFramePr')!);empty(fc[1]!);
  attrs(fc[2]!);const graphic=one(kids(fc[2]!,A,['graphicData']),'graphicData')!;attrs(graphic,['uri']);need(get(graphic,'uri')===C,'Non-chart drawing');
  const chart=one(kids(graphic,C,['chart']),'chart')!;empty(chart,['r:id']);const id=chart.getAttributeNS(R,'id'),rel=rels.find(r=>r.id===id);
  need(id&&!seen.has(id)&&rel?.type===R+'/chart'&&rel.mode==='Internal'&&rel.targetPart&&!rel.fragment,'Unexpected chart relationship');seen.add(id);
  const chartPath=rel.targetPart!;claim(chartPath,CHART);need(!(opc.relationships.get(chartPath)??[]).length,'Chart external dependency');parts.push(chartPath);typedParts.push(chartPath);
  return {...readChart(opc.parts.get(chartPath)!,sheet,options),anchor};
 });
 return {charts,parts,typedParts};
}
function esc(s:string){return s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&apos;');}
function formula(sheet:string,r:DeepReadonly<SheetRange>){const a='$'+columnName(r.column)+'$'+r.row,b='$'+columnName(r.column)+'$'+(r.row+r.rowCount-1);return esc("'"+sheet.replaceAll("'","''")+"'!"+a+(a===b?'':':'+b));}
function titleXml(title:string){
 return '<title><tx><rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr/></a:pPr><a:r><a:t>'+esc(title)+'</a:t></a:r></a:p></rich></tx><layout/><overlay val="0"/></title>';
}
function chartXml(c:DeepReadonly<SheetChart>,sheet:string){
 const circular=c.kind==='pie'||c.kind==='doughnut';
 const labels=c.dataLabels?'<dLbls><showLegendKey val="0"/><showVal val="1"/><showCatName val="0"/><showSerName val="0"/><showPercent val="0"/><showBubbleSize val="0"/></dLbls>':'';
 const group=(kind:Exclude<SheetChartKind,'combo'>,series:readonly DeepReadonly<SheetChartSeries>[],start:number,yId:number)=>{
  const isBar=kind==='column'||kind==='bar',scatter=kind==='scatter',circle=kind==='pie'||kind==='doughnut';
  const tag=isBar?'barChart':kind+'Chart',style=isBar?'<barDir val="'+(kind==='bar'?'bar':'col')+'"/><grouping val="clustered"/>':scatter?'<scatterStyle val="marker"/>':circle?'<varyColors val="1"/>':'<grouping val="standard"/>';
  const fill=(color:string)=>'<a:solidFill><a:srgbClr val="'+color+'"/></a:solidFill>';
  const rows=series.map((s,j)=>{
   const i=start+j,line=kind==='line'||scatter;
   const color=s.color?'<spPr>'+(line?'<a:ln>'+fill(s.color)+'</a:ln>':fill(s.color))+'</spPr>':'';
   const marker=scatter?'<marker><symbol val="circle"/><size val="5"/>'+(s.color?'<spPr>'+fill(s.color)+'</spPr>':'')+'</marker>':'';
   const category=scatter?'<xVal><numRef><f>'+formula(sheet,c.categories)+'</f></numRef></xVal>':'<cat><strRef><f>'+formula(sheet,c.categories)+'</f></strRef></cat>';
   const values=scatter?'<yVal><numRef><f>'+formula(sheet,s.values)+'</f></numRef></yVal>':'<val><numRef><f>'+formula(sheet,s.values)+'</f></numRef></val>';
   return '<ser><idx val="'+i+'"/><order val="'+i+'"/>'+(s.label?'<tx><strRef><f>'+formula(sheet,{...s.label,rowCount:1,columnCount:1})+'</f></strRef></tx>':'')+color+marker+category+values+'</ser>';
  }).join('');
  const tail=isBar?'<gapWidth val="150"/>':circle?'<firstSliceAng val="0"/>'+(kind==='doughnut'?'<holeSize val="'+(c.holeSize??50)+'"/>':''):'';
  return '<'+tag+'>'+style+rows+labels+tail+(circle?'':'<axId val="10"/><axId val="'+yId+'"/>')+'</'+tag+'>';
 };
 const axis=(type:string,id:number,cross:number,pos:string,settings:DeepReadonly<SheetChartAxis>|undefined,grid=false,secondary=false)=>{
  const scale='<scaling><orientation val="minMax"/>'+(settings?.maximum!==undefined?'<max val="'+settings.maximum+'"/>':'')+(settings?.minimum!==undefined?'<min val="'+settings.minimum+'"/>':'')+'</scaling>';
  return '<'+type+'><axId val="'+id+'"/>'+scale+'<axPos val="'+pos+'"/>'+(grid?'<majorGridlines/>':'')+(settings?.title?titleXml(settings.title):'')+'<majorTickMark val="none"/><minorTickMark val="none"/><crossAx val="'+cross+'"/><crosses val="'+(secondary?'max':'autoZero')+'"/>'+(type==='catAx'?'<lblOffset val="100"/>':'')+(settings?.majorUnit!==undefined?'<majorUnit val="'+settings.majorUnit+'"/>':'')+'</'+type+'>';
 };
 const chartGroups=c.kind==='combo'?group('column',c.series.slice(0,c.comboColumnCount!),0,100)+group('line',c.series.slice(c.comboColumnCount!),c.comboColumnCount!,c.secondaryAxis?200:100):group(c.kind,c.series,0,100);
 const axes=circular?'':axis(c.kind==='scatter'?'valAx':'catAx',10,100,c.kind==='bar'?'l':'b',c.xAxis)+axis('valAx',100,10,c.kind==='bar'?'b':'l',c.yAxis,true)+(c.secondaryAxis?axis('valAx',200,10,'r',c.secondaryAxis,false,true):'');
 const legend=c.legend==='none'?'':'<legend><legendPos val="'+(c.legend==='left'?'l':c.legend==='top'?'t':c.legend==='bottom'?'b':'r')+'"/></legend>';
 return xml('<chartSpace xmlns="'+C+'" xmlns:a="'+A+'"><chart>'+(c.title?titleXml(c.title):'')+'<plotArea>'+chartGroups+axes+'</plotArea>'+legend+'<plotVisOnly val="1"/><dispBlanksAs val="gap"/></chart></chartSpace>');
}
export function createChartGraph(worksheet:string,sheet:string,charts:readonly DeepReadonly<SheetChart>[],parts:Map<string,Uint8Array>,allocate:(prefix:string)=>string):{drawing:string;types:{path:string;type:string}[]}{
 if(!charts.length)return {drawing:'',types:[]};
 const path=allocate('xl/drawings/oex-drawing-'),types=[{path,type:DRAWING}],rels:string[]=[];
 const nodes=charts.map((c,i)=>{
  const chartPath=allocate('xl/charts/oex-chart-');types.push({path:chartPath,type:CHART});parts.set(chartPath,chartXml(c,sheet));
  const id='rId'+(i+1);rels.push('<Relationship Id="'+id+'" Type="'+R+'/chart" Target="/'+chartPath+'"/>');
  const a=c.anchor;return '<oneCellAnchor><from><col>'+(a.column-1)+'</col><colOff>'+a.offsetX+'</colOff><row>'+(a.row-1)+'</row><rowOff>'+a.offsetY+'</rowOff></from><ext cx="'+a.width+'" cy="'+a.height+'"/><graphicFrame><nvGraphicFramePr><cNvPr id="'+(i+1)+'" name="Chart '+(i+1)+'"/><cNvGraphicFramePr/></nvGraphicFramePr><xfrm/><a:graphic><a:graphicData uri="'+C+'"><c:chart r:id="'+id+'"/></a:graphicData></a:graphic></graphicFrame><clientData/></oneCellAnchor>';
 });
 parts.set(path,xml('<wsDr xmlns="'+X+'" xmlns:a="'+A+'" xmlns:c="'+C+'" xmlns:r="'+R+'">'+nodes.join('')+'</wsDr>'));
 parts.set(chartRelationFile(path),xml('<Relationships xmlns="'+PKG+'">'+rels.join('')+'</Relationships>'));
 parts.set(chartRelationFile(worksheet),xml('<Relationships xmlns="'+PKG+'"><Relationship Id="rIdOexDrawing" Type="'+R+'/drawing" Target="/'+path+'"/></Relationships>'));
 return {drawing:'<drawing xmlns:r="'+R+'" r:id="rIdOexDrawing"/>',types};
}
