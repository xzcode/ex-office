import type {DeepReadonly} from './session.js';
import { validateImageResource } from './images.js';
import { OfficeError, assert, assertCellAddress, assertId, assertUnicode, isRecord, type DocumentKind } from '@office-ex/contracts';

export type Color = { kind: 'rgba'; red: number; green: number; blue: number; alpha: number } | { kind: 'theme'; name: string; tint?: number; tintSpace?: 'linear' };
/** Presentation-only paragraph formatting. Values retain DrawingML units. */
export type SlideBullet = {kind:'none'} | ({kind:'char';character:string}|{kind:'number';scheme:'arabicPeriod'|'arabicParenR'|'arabicParenBoth'|'arabicPlain';startAt?:number}) & {font?:string;color?:Color;sizePercent?:number;sizeEmu?:number};
export interface SlideParagraphFormat {level?:number;marginLeft?:number;marginRight?:number;firstLineIndent?:number;beforePercent?:number;afterPercent?:number;bullet?:SlideBullet}
/** Writer paragraph bottom rule. Null explicitly suppresses an inherited rule. */
export interface WriterParagraphRule {color:Color;width:number;space:number}
/** Bounded WordprocessingML numbering. References are native positive numIds;
 * zero explicitly cancels inherited numbering. Definitions are immutable per id. */
export interface WriterListReference {numId:number;level:number}
export interface WriterListLevel {format:'decimal'|'bullet';start:number;pattern:string;indent:number;hanging:number;alignment:'start'|'center'|'end';neverRestart?:boolean;symbolBullet?:boolean;markerColor?:Color;markerFontSize?:number;nativeImplicitGeometry?:true}
export interface WriterNumbering {nextId:number;lists:Record<string,{levels:WriterListLevel[]}>}
export const WRITER_HIGHLIGHTS={none:null,black:'#000000',blue:'#0000ff',cyan:'#00ffff',green:'#00ff00',magenta:'#ff00ff',red:'#ff0000',yellow:'#ffff00',white:'#ffffff',darkBlue:'#000080',darkCyan:'#008080',darkGreen:'#008000',darkMagenta:'#800080',darkRed:'#800000',darkYellow:'#808000',darkGray:'#808080',lightGray:'#c0c0c0'} as const;
export type WriterHighlight=keyof typeof WRITER_HIGHLIGHTS;
export interface TextStyle {
  fontFamily?: string; fontAscii?:string; fontHighAnsi?:string; fontEastAsia?:string; fontComplex?:string; fontSize?: number; complexFontSize?:number; bold?: boolean; italic?: boolean; underline?: boolean;
  color?: Color; language?:string; eastAsiaLanguage?:string; bidiLanguage?:string; runDirection?:'ltr'|'rtl'; paragraphDirection?:'ltr'|'rtl'; alignment?: 'start' | 'center' | 'end' | 'justify';
  slideParagraph?:SlideParagraphFormat;
  characterSpacing?:number; kerningThreshold?:number;
  /** Writer direct run decoration; null explicitly denotes no shading. */
  writerStrike?:boolean; writerShading?:Color|null; writerHighlight?:WriterHighlight; writerVerticalAlign?:'baseline'|'superscript'|'subscript'; writerUnderlineStyle?:'double'|'dotted'|'dash'|'wave';
  rightIndent?:number; firstLineIndent?:number; contextualSpacing?:boolean;
  paragraphBottomBorder?:WriterParagraphRule|null;
  writerList?:WriterListReference;
  indent?: number; spaceBefore?: number; spaceAfter?: number; lineHeight?: number; lineMultiple?:number; minLineHeight?:number; keepNext?:boolean; keepLines?:boolean; pageBreakBefore?:boolean; outlineLevel?:number; widowControl?:boolean;
}
export interface NamedStyle { id: string; name: string; basedOn?: string; kind?: 'paragraph' | 'character'; toggles?: readonly ('bold' | 'italic')[]; properties: TextStyle; /** Verified, bounded EX custom style, not arbitrary imported style metadata. */ writerCustom?:true }
/** Native authoring is a bounded subset; do not reinterpret direct bold/italic
 * as Word named-style toggles or rewrite unsupported source definitions. */
export const WRITER_AUTHORED_CHAR_KEYS=['fontFamily','fontAscii','fontHighAnsi','fontEastAsia','fontComplex','fontSize','complexFontSize','underline','color','language','eastAsiaLanguage','bidiLanguage','characterSpacing','kerningThreshold'] as const;
export const WRITER_AUTHORED_PARA_KEYS=['alignment','indent','rightIndent','firstLineIndent','spaceBefore','spaceAfter','lineHeight','lineMultiple','minLineHeight','keepNext','keepLines','widowControl','contextualSpacing','outlineLevel','paragraphDirection'] as const;
export function validateWriterAuthoredStyle(style:DeepReadonly<NamedStyle>):void{
  assertPlainData(style);assert(/^OexStyle-[A-Za-z0-9-]{1,96}$/.test(style.id),'invalid','Invalid custom Writer style identity');
  assert(typeof style.name==='string'&&style.name.trim()===style.name&&style.name.length>0&&style.name.length<=128&&!/[\x00-\x1f\x7f]/.test(style.name),'invalid','Invalid custom Writer style name');
  assert(style.kind==='paragraph'||style.kind==='character','invalid','Invalid custom Writer style kind');
  assert(style.basedOn===undefined,'unsupported','Custom style authoring does not change inheritance');
  validateTextStyle(style.properties);
  const keys:readonly string[]=style.kind==='paragraph'?[...WRITER_AUTHORED_CHAR_KEYS,...WRITER_AUTHORED_PARA_KEYS]:WRITER_AUTHORED_CHAR_KEYS;
  assert(Object.keys(style.properties).every(k=>keys.includes(k)),'unsupported','Custom style property outside the native authoring profile');
  if(style.toggles!==undefined)assert(Array.isArray(style.toggles)&&style.toggles.length>0&&style.toggles.length<=2&&new Set(style.toggles).size===style.toggles.length&&style.toggles.every(k=>k==='bold'||k==='italic'),'invalid','Invalid custom style toggles');
  const p=style.properties;
  for(const k of ['fontSize','complexFontSize','kerningThreshold'] as const)if(p[k]!==undefined)assert(p[k]!%6350===0,'invalid','Custom style font values require half-point precision');
  for(const k of ['indent','rightIndent','firstLineIndent','spaceBefore','spaceAfter','lineHeight','minLineHeight','characterSpacing'] as const)if(p[k]!==undefined)assert(p[k]!%635===0&&Math.abs(p[k]!)<=31680*635&&(k!=='lineHeight'&&k!=='minLineHeight'||p[k]!>0),'invalid','Custom style metric outside whole-twip profile');
  if(p.color!==undefined)assert(p.color.kind==='rgba'&&p.color.alpha===255,'unsupported','Custom styles require opaque RGB');
}
export interface ResourceRef { id: string; sha256: string; mimeType: string; byteLength: number; dataBase64?:string; pixelWidth?:number; pixelHeight?:number }
export interface DocumentBase {
  schemaVersion: 1; documentId: string; title: string;
  resources: Record<string, ResourceRef>; styles: Record<string, NamedStyle>; defaultTextStyle: TextStyle;
}
export interface TextRun { id: string; type: 'text'; text: string; styleId?: string; style?: TextStyle }
/** A bounded body-paragraph floating picture, positioned relative to the
 * text column (x) and anchor paragraph (y), with text on the opposite side. */
export interface WriterPictureFloat {side:'left'|'right';x:number;y:number;gap:number}
export type Inline = TextRun | { id: string; type: 'tab' | 'line-break' } | { id: string; type: 'image'; resourceId: string; width: number; height: number; drawingName?:string; pictureName?:string; nativePictureAspectLock?:true; writerFloat?:WriterPictureFloat; /** Source-owned DOCX embedded workbook, rendered as its passive raster preview. */ nativeEmbeddedWorkbookId?:string };
/** Source-owned, zero-width Word bookmark marker at a paragraph edge. */
export type WriterBookmarkMarker = {edge:"start"|"end";kind:"start";id:number;name:string}|{edge:"start"|"end";kind:"end";id:number};
export interface Paragraph { id: string; type: 'paragraph'; styleId?: string; /** Dangling DOCX paragraph style reference, not an invented named style. */ nativeMissingStyleId?:string; nativeBookmarks?:readonly WriterBookmarkMarker[]; style?: TextStyle; runs: Inline[] }
/** Merged cells occupy a rectangular grid; only the top-left anchor owns
 * content. Covered slots reference that anchor and never hold hidden blocks. */
export interface TableCell { id: string; blocks: WriterBlock[]; merge?: {rows:number;columns:number}; coveredBy?:string }
export interface Table { id: string; type: 'table'; nativeTable?: {styleId?:'TableNormal'|'TableGrid'; autoWidth?:true; autoLayout?:true; directPadding?:true; directBorder?:true; look?:number; producerFixed?:true; indent?:number; preferredWidths?:number[]; cellMargins?:true; implicitBorderSize?:true}; columnWidths: number[]; rows: { id: string; cells: TableCell[] }[]; cellPadding?: {top:number;right:number;bottom:number;left:number}; border?: {width:number;color:Color} }
export type WriterBlock = Paragraph | Table | { id: string; type: 'page-break' };
/** A bounded single-paragraph running story. PAGE is a typed field, never
 * source markup or a script. Text before/after it is plain Unicode. */
export type WriterStoryKind='header'|'footer';
export type WriterStoryVariant='default'|'first'|'even';
export type WriterStoryRefKey='header'|'footer'|'firstHeader'|'firstFooter'|'evenHeader'|'evenFooter';
export type WriterStoryRefs=Partial<Record<WriterStoryRefKey,string>>;
export const WRITER_STORY_KEYS=['header','footer','firstHeader','firstFooter','evenHeader','evenFooter'] as const;
export function writerStoryKey(kind:WriterStoryKind,variant:WriterStoryVariant='default'):WriterStoryRefKey{
  return variant==='default'?kind:variant==='first'?(kind==='header'?'firstHeader':'firstFooter'):(kind==='header'?'evenHeader':'evenFooter');
}
export function writerStoryKind(key:WriterStoryRefKey):WriterStoryKind{return key.toLowerCase().endsWith('header')?'header':'footer';}
export interface WriterStoryParagraph {text:string;pageNumber?:true;after?:string;styleId?:'Header'|'Footer';alignment?:'start'|'center'|'end';runStyle?:TextStyle}
export interface WriterPageStory extends WriterStoryParagraph {kind:WriterStoryKind;additionalParagraphs?:WriterStoryParagraph[]}
/** Preview geometry for source sections without a pgMar element; not a Word fidelity guarantee. */
export const WRITER_IMPLICIT_MARGIN=1440*635;
export interface WriterSection { id: string; nativeImplicitMargins?:true; storyRefs?:WriterStoryRefs; differentFirstPage?:true; pageNumberStart?:number; pageExtras?: {headerDistance?:number;footerDistance?:number;columnSpace?:number;docGridLinePitch?:number}; page: { width: number; height: number; margins: { top: number; right: number; bottom: number; left: number } }; blocks: WriterBlock[] }
export interface WriterDocument extends DocumentBase { kind: 'writer'; sections: WriterSection[]; defaultParagraphStyleId?:string; numbering?:WriterNumbering; pageStories?:Record<string,WriterPageStory>; differentEvenOddPages?:true }
/** Ordered anchors. Only top-level body paragraphs are admitted. */
export function writerEmbeddedWorkbookAnchors(doc:DeepReadonly<WriterDocument>){
  function scan(blocks:DeepReadonly<WriterBlock[]>):{paragraphId:string;id:string;workbookId:string;resourceId:string;width:number;height:number}[]{
    return blocks.flatMap(p=>p.type==='paragraph'?p.runs.flatMap(r=>r.type==='image'&&r.nativeEmbeddedWorkbookId?[{paragraphId:p.id,id:r.id,workbookId:r.nativeEmbeddedWorkbookId,resourceId:r.resourceId,width:r.width,height:r.height}]:[]):p.type==='table'?p.rows.flatMap(row=>row.cells.flatMap(cell=>scan(cell.blocks))):[]);
  }
  return doc.sections.flatMap(s=>scan(s.blocks));
}
export function writerBookmarkAnchors(doc:DeepReadonly<WriterDocument>){
  return doc.sections.flatMap(s=>s.blocks.flatMap(p=>p.type==='paragraph'?(p.nativeBookmarks??[]).map(marker=>({paragraphId:p.id,marker})):[]));
}

export interface SheetPhoneticRun { readonly start:number;readonly end:number;readonly text:string }
/** Source pronunciation annotations, not inferred readings or formula caches. Offsets index the base UTF-16 text. */
export interface SheetPhonetics {
  readonly runs:readonly SheetPhoneticRun[];
  readonly font:SheetRichFont & {fontFamily:string;fontSize:number};
  readonly type?:'halfwidthKatakana'|'fullwidthKatakana'|'Hiragana'|'noConversion';
  readonly alignment?:'noControl'|'left'|'center'|'distributed';
}
export type CellValue = { kind: 'blank' } | { kind: 'string'; value: string;phonetic?:SheetPhonetics } | { kind: 'number'; value: number } | { kind: 'boolean'; value: boolean } | { kind: 'error'; value: '#NULL!' | '#DIV/0!' | '#VALUE!' | '#REF!' | '#NAME?' | '#NUM!' | '#N/A' | '#SPILL!' | '#CALC!' } | { kind: 'formula'; source: string };
export type CellBorderSide='left'|'right'|'top'|'bottom';
export type CellBorderLine='hair'|'thin'|'medium'|'thick'|'dotted'|'dashed'|'mediumDashed'|'double'|'dashDot'|'mediumDashDot'|'dashDotDot'|'mediumDashDotDot'|'slantDashDot';
export interface CellBorderEdge {line:CellBorderLine;color:Color}
/** Native diagonal cell border. The two directions share a DrawingML-independent XLSX line and color. */
export interface CellDiagonalBorder extends CellBorderEdge {up?:true;down?:true}
export interface CellStyle extends TextStyle { fill?: Color; border?: {color:Color;width:number}; borderEdges?:Partial<Record<CellBorderSide,CellBorderEdge>>; diagonalBorder?:CellDiagonalBorder; verticalAlignment?: 'top'|'center'|'bottom'; wrapText?: boolean }
export interface SheetView { rightToLeft?:boolean; frozenRows?:number; frozenColumns?:number; showGridLines?:boolean }
export type SheetRichFont=Pick<TextStyle,'fontFamily'|'fontSize'|'bold'|'italic'|'underline'|'color'>;
export interface SheetRichRun {text:string;style?:SheetRichFont}
export interface SheetNamedStyle {name:string;style?:CellStyle;numberFormat?:string}
/** Cell values stay scalar for calculation; rich runs describe presentation.
 * Named style association is independent of materialized effective cell style. */
export interface CellProtection {locked?:false;hidden?:true}
export interface Cell { protection?:CellProtection; value: CellValue; styleId?: string; numberFormat?: string; style?: CellStyle; richText?:readonly SheetRichRun[];namedStyle?:string }
export interface SheetRange {row:number;column:number;rowCount:number;columnCount:number}
export type SheetFilterOperator='equal'|'contains'|'greater'|'less'|'blank'|'notBlank';
export interface SheetFilterCriterion {column:number;operator:SheetFilterOperator;value:string}
export interface SheetAutoFilter {range:SheetRange;criteria:SheetFilterCriterion[];tableId?:number}
export interface SheetTable {id:number;name:string;range:SheetRange;columns:{id:number;name:string}[];filterEnabled:boolean;style?:{name:string;firstColumn:boolean;lastColumn:boolean;rowStripes:boolean;columnStripes:boolean}}
export type ConditionalOperator='equal'|'notEqual'|'lessThan'|'lessThanOrEqual'|'greaterThan'|'greaterThanOrEqual'|'between'|'notBetween';
export interface ConditionalCellStyle {fill?:Color;color?:Color;bold?:boolean;italic?:boolean;underline?:boolean}
export interface ConditionalThreshold {type:'min'|'max'|'num'|'percent'|'percentile';value?:number;inclusive?:boolean}
export type ConditionalIconSet='3Arrows'|'3ArrowsGray'|'3TrafficLights1'|'3TrafficLights2'|'3Flags'|'3Signs'|'3Symbols'|'3Symbols2'|'4Arrows'|'4ArrowsGray'|'4Rating'|'4TrafficLights'|'5Arrows'|'5ArrowsGray'|'5Rating'|'5Quarters';
interface ConditionalRuleBase {ranges:SheetRange[];priority:number;stopIfTrue?:boolean}
export interface NumericConditionalRule extends ConditionalRuleBase {type?:'cellIs';operator:ConditionalOperator;values:number[];style:ConditionalCellStyle}
export type SheetConditionalRule=NumericConditionalRule|ConditionalRuleBase&(
 |{type:'expression';formula:string;style:ConditionalCellStyle}
 |{type:'duplicateValues'|'uniqueValues';style:ConditionalCellStyle}
 |{type:'top10';rank:number;bottom:boolean;percent:boolean;style:ConditionalCellStyle}
 |{type:'colorScale';thresholds:ConditionalThreshold[];colors:Color[]}
 |{type:'dataBar';thresholds:ConditionalThreshold[];color:Color;minLength:number;maxLength:number;showValue:boolean}
 |{type:'iconSet';thresholds:ConditionalThreshold[];iconSet:ConditionalIconSet;reverse:boolean;showValue:boolean}
);
export type ConditionalRuleInput=SheetConditionalRule extends infer R?R extends SheetConditionalRule?Omit<R,'priority'>:never:never;
export const CONDITIONAL_ICON_SETS:readonly ConditionalIconSet[]=['3Arrows','3ArrowsGray','3TrafficLights1','3TrafficLights2','3Flags','3Signs','3Symbols','3Symbols2','4Arrows','4ArrowsGray','4Rating','4TrafficLights','5Arrows','5ArrowsGray','5Rating','5Quarters'];
export type SheetValidationType='whole'|'decimal'|'list'|'date'|'time'|'textLength'|'custom';
/** Canonical formula sources are stored with the leading equals sign. */
export interface SheetValidationRule {
 ranges:SheetRange[];type:SheetValidationType;operator?:ConditionalOperator;
 formula1:string;formula2?:string;allowBlank:boolean;showDropdown:boolean;
 showInputMessage:boolean;showErrorMessage:boolean;errorStyle:'stop'|'warning'|'information';
 promptTitle?:string;prompt?:string;errorTitle?:string;error?:string;
}

export type SheetChartKind='column'|'line'|'pie'|'bar'|'area'|'doughnut'|'scatter'|'combo';
export interface SheetChartAxis {title?:string;minimum?:number;maximum?:number;majorUnit?:number}
export interface SheetChartSeries {label?:{row:number;column:number};values:SheetRange;color?:string}
export interface SheetChart {
 kind:SheetChartKind;anchor:{row:number;column:number;offsetX:number;offsetY:number;width:number;height:number};
 categories:SheetRange;series:SheetChartSeries[];
 title?:string;legend?:'left'|'top'|'bottom'|'none';dataLabels?:true;
 xAxis?:SheetChartAxis;yAxis?:SheetChartAxis;secondaryAxis?:SheetChartAxis;
 comboColumnCount?:number;holeSize?:number;
}
export type SheetChartOptions=Pick<SheetChart,'title'|'legend'|'dataLabels'|'xAxis'|'yAxis'|'secondaryAxis'|'comboColumnCount'|'holeSize'>;

export type PivotAggregate='sum'|'count'|'average'|'min'|'max';
export type PivotScalar=Extract<CellValue,{kind:'blank'|'string'|'number'|'boolean'}>;
/** One local rectangular source, one row field, optional column and report
 * filter, one value field. Output owns a rectangular set of scalar cells. */
export interface SheetPivot {
 name:string;sourceSheetId:string;source:SheetRange;
 rowField:number;columnField?:number;valueField:number;aggregate:PivotAggregate;
 filterField?:number;filterValue?:PivotScalar;
 caption:string;totalCaption:string;allCaption:string;blankCaption:string;
 output:SheetRange;
}
export interface SheetEditRange {name:string;range:SheetRange}
export interface SheetProtection {passwordHash?:string;editableRanges?:SheetEditRange[];objectsUnprotected?:true;scenariosUnprotected?:true}
export interface WorkbookProtection {passwordHash?:string}
export interface SheetPrintSettings {
 paper?:'a4'|'a3'|'letter'|'legal';orientation?:'portrait'|'landscape';
 margins?:{left:number;right:number;top:number;bottom:number;header:number;footer:number};
 area?:SheetRange;repeatRows?:{first:number;last:number};repeatColumns?:{first:number;last:number};
 scale?:number;fit?:{width:number;height:number};
 rowBreaks?:number[];columnBreaks?:number[];
 gridLines?:true;headings?:true;horizontalCentered?:true;verticalCentered?:true;
 order?:'overThenDown';header?:string;footer?:string;
}
export interface Sheet {
 print?:SheetPrintSettings;
  protection?:SheetProtection;
  id: string; name: string; cells: Record<string, Cell>;
  rows: Record<string, { height?: number; hidden?: boolean }>;
  columns: Record<string, { width?: number; hidden?: boolean }>;
  merges: { row: number; column: number; rowCount: number; columnCount: number }[];
  view?: SheetView;
  defaultGeometry?:{rowHeight:number;columnWidth?:number};
  conditionalRules?:SheetConditionalRule[];
  dataValidations?:SheetValidationRule[];
  pivot?:SheetPivot;
  charts?:SheetChart[];
  autoFilter?:SheetAutoFilter;
  tables?:SheetTable[];
}
export interface SheetDefinedName {name:string;source:string;sheetId?:string;comment?:string}
export interface SheetsDocument extends DocumentBase { kind: 'sheets'; dateSystem: '1900' | '1904'; sheets: Sheet[]; namedCellStyles?:SheetNamedStyle[]; definedNames?:SheetDefinedName[]; protection?:WorkbookProtection }

export interface Geometry { x: number; y: number; width: number; height: number; rotation: number }
export type SlidePreset = 'rect'|'ellipse'|'line'|'roundRect'|'triangle'|'diamond'|'parallelogram';
export type SlideDash = 'solid'|'dash'|'dot'|'dashDot'|'lgDash'|'lgDashDot'|'lgDashDotDot'|'sysDash'|'sysDot'|'sysDashDot'|'sysDashDotDot';
export interface SlideArrow {type:'triangle'|'arrow';width?:'sm'|'med'|'lg';length?:'sm'|'med'|'lg'}
export interface SlideStroke {color:Color;width:number;dash?:SlideDash;head?:SlideArrow;tail?:SlideArrow}
export interface SlideCrop {left:number;top:number;right:number;bottom:number}
export interface SlideChildSpace {x:number;y:number;width:number;height:number}
/** DrawingML rectangle connection-site order: top, left, bottom, right. */
export interface SlideConnection {shapeId:string;site:0|1|2|3}
export interface SlideConnections {start:SlideConnection;end:SlideConnection}
interface ShapeBase { id: string; name?:string; geometry: Geometry; fill?: Color; stroke?: SlideStroke; flipH?:boolean; flipV?:boolean; hidden?:true }
export interface SlideTextFrame { autofit?:{mode:'none'}|{mode:'shape'}|{mode:'normal';fontScale:number;lineReduction:number}; wrap?: boolean; verticalAlignment?: 'top'|'center'|'bottom'; margins?: {top:number;right:number;bottom:number;left:number}; direction?: 'ltr'|'rtl'|'auto' }
export interface SlideThemeFontDetails { eastAsia?:string; complex?:string; scripts?:Record<string,string> }
export interface SlideTheme { name:string; colors:Record<string,Extract<Color,{kind:'rgba'}>>; majorFont?:string; minorFont?:string; majorFontDetails?:SlideThemeFontDetails; minorFontDetails?:SlideThemeFontDetails }
export const DEFAULT_SLIDE_TABLE_STYLE='{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}';
/** Coordinates in a native table are zero-based grid positions. */
export interface SlideTableRange {row:number;column:number;rowCount:number;columnCount:number}
export type SlideTableBorder=Pick<SlideStroke,'color'|'width'|'dash'>;
export type SlideTableFont=Pick<TextStyle,'fontFamily'|'fontSize'|'bold'|'italic'|'underline'|'color'>;
export interface SlideTableRichRun {text:string;style:SlideTableFont}
export interface SlideTableRichParagraph {runs:readonly SlideTableRichRun[];alignment?:'start'|'center'|'end';endStyle?:SlideTableFont}
export interface SlideTableCellFormat {
 fill?:Color|null;
 borders?:Partial<Record<'left'|'right'|'top'|'bottom',SlideTableBorder|null>>;
 textStyle?:SlideTableFont;
 /** Effective direct run styles and paragraph-end formatting when a cell is nonuniform. */
 richText?:readonly SlideTableRichParagraph[];
 alignment?:'start'|'center'|'end';
 verticalAlignment?:'top'|'center'|'bottom';
 margins?:{top:number;right:number;bottom:number;left:number};
}
export interface SlideTableData {columnWidths:number[];rowHeights:number[];cells:string[][];styleId:typeof DEFAULT_SLIDE_TABLE_STYLE;firstRow?:boolean;bandRow?:boolean;merges?:SlideTableRange[];formats?:Record<string,SlideTableCellFormat>}
export function slideTableCoverage(table:DeepReadonly<SlideTableData>):Map<string,DeepReadonly<SlideTableRange>>{
 const covered=new Map<string,DeepReadonly<SlideTableRange>>();
 for(const m of table.merges??[])for(let r=m.row;r<m.row+m.rowCount;r++)for(let c=m.column;c<m.column+m.columnCount;c++)covered.set(r+':'+c,m);
 return covered;
}
/** OfficeArt and DrawingML object names are independent from stable model IDs. */
export function validateSlideObjectName(value:unknown):asserts value is string{
 assert(typeof value==='string'&&value.length<=1024&&value.trim().length>0,'invalid','Invalid slide object name');
 assertUnicode(value);assert(!/[\x00-\x1f\x7f\ufffe\uffff]/.test(value),'invalid','Invalid object name characters');
}
export type Shape = (ShapeBase & {type:'table';table:SlideTableData}) | (ShapeBase & { type: 'text'; runs: TextRun[]; textStyle?: TextStyle; textFrame?: SlideTextFrame }) | (ShapeBase & { type: SlidePreset; connector?:true; connections?:SlideConnections }) | (ShapeBase & { type: 'image'; resourceId: string; crop?:SlideCrop }) | (ShapeBase & {type:'group';childSpace:SlideChildSpace;children:Shape[]});
/** Native transitional PresentationML subset. The setting describes
 * entrance into this slide. No external sound, timing graphs or scripts. */
export type SlideTransition={kind:'fade';speed:'slow'|'med'|'fast'}|{kind:'wipe';speed:'slow'|'med'|'fast';direction:'l'|'r'|'u'|'d'};
export interface Slide { id: string; background: Color; shapes: Shape[];transition?:SlideTransition;hidden?:true }
export function validateSlideTransition(value:unknown):asserts value is SlideTransition{
 const t=object(value,['kind','speed','direction']);
 assert(['fade','wipe'].includes(String(t.kind))&&['slow','med','fast'].includes(String(t.speed)),'invalid','Unsupported slide transition');
 assert(t.kind==='wipe'?['l','r','u','d'].includes(String(t.direction)):t.direction===undefined,'invalid','Invalid transition direction');
}
export interface SlidesDocument extends DocumentBase { kind: 'slides'; size: { width: number; height: number }; slides: Slide[]; theme?: SlideTheme }
export type OfficeDocument = WriterDocument | SheetsDocument | SlidesDocument;
export type Document = OfficeDocument;

/** Reject executable/prototyped data, cycles, excessive depth, and dangerous object keys. */
export function assertPlainData(value: unknown, maxNodes = 1_000_000, maxDepth = 128): void {
  const ancestors = new Set<object>();
  let nodes = 0;
  let textUnits = 0;
  const visit = (item: unknown, depth: number): void => {
    assert(++nodes <= maxNodes && depth <= maxDepth, 'limit', 'Model resource budget exceeded');
    if (item === null || typeof item === 'boolean') return;
    if (typeof item === 'number') { assert(Number.isFinite(item), 'invalid', 'Non-finite model number'); return; }
    if (typeof item === 'string') {
      textUnits += item.length;
      assert(textUnits <= 64 * 1024 * 1024, 'limit', 'Model text budget exceeded');
      assertUnicode(item); return;
    }
    assert(Array.isArray(item) || isRecord(item), 'invalid', 'Model must contain only plain serializable data');
    assert(!ancestors.has(item), 'invalid', 'Cyclic model');
    ancestors.add(item);
    if (Array.isArray(item)) {
      assert(item.length <= maxNodes, 'limit', 'Model array budget exceeded');
      assert(Object.keys(item).length === item.length && Object.getOwnPropertyNames(item).length === item.length + 1 && Object.getOwnPropertySymbols(item).length === 0, 'invalid', 'Sparse or decorated model array');
      for (let i = 0; i < item.length; i++) {
        const descriptor = Object.getOwnPropertyDescriptor(item, String(i));
        assert(descriptor && 'value' in descriptor, 'invalid', 'Model accessors are forbidden');
        visit(descriptor.value, depth + 1);
      }
    } else {
      assert(Object.getOwnPropertySymbols(item).length === 0, 'invalid', 'Model symbols are forbidden');
      for (const name of Object.getOwnPropertyNames(item)) {
        assert(!['__proto__', 'constructor', 'prototype'].includes(name), 'unsafe', 'Unsafe model key');
        const descriptor = Object.getOwnPropertyDescriptor(item, name);
        assert(descriptor && 'value' in descriptor && descriptor.enumerable, 'invalid', 'Model accessors and hidden properties are forbidden');
        visit(descriptor.value, depth + 1);
      }
    }
    ancestors.delete(item);
  };
  visit(value, 0);
}

function object(value: unknown, fields: readonly string[]): Record<string, unknown> {
  assert(isRecord(value), 'invalid', 'Expected model object');
  assert(Object.keys(value).every((key) => fields.includes(key)), 'invalid', 'Unknown model field');
  return value;
}
function list(value: unknown, min = 0): unknown[] { assert(Array.isArray(value) && value.length >= min, 'invalid', 'Invalid model list'); return value; }
function text(value: unknown, max = 1_000_000, empty = true): asserts value is string {
  assert(typeof value === 'string' && value.length <= max && (empty || value.length > 0), 'invalid', 'Invalid model text');
}
/** Structural validation only. Formula semantics are checked in the Sheets engine. */
export function validateSheetDefinedNames(value:unknown,sheetIds:ReadonlySet<string>):void{
 if(value===undefined)return;
 const defs=list(value);assert(defs.length<=256,'limit','Defined name budget exceeded');
 const seen=new Set<string>();
 for(const raw of defs){
  const d=object(raw,['name','source','sheetId','comment']);
  text(d.name,255,false);text(d.source,8192,false);
  assert(/^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.test(d.name)&&!/^_xl/i.test(d.name)&&!(/^(?:TRUE|FALSE|R|C|R\d*C\d*)$/i.test(d.name)),'invalid','Invalid defined name');
  const cell=/^([A-Z]{1,3})([1-9]\d*)$/i.exec(d.name);
  if(cell){let col=0;for(const ch of cell[1]!.toUpperCase())col=col*26+ch.charCodeAt(0)-64;assert(col>16384||Number(cell[2])>1048576,'invalid','Defined name conflicts with cell address');}
  assert(d.source.startsWith('=')&&d.source.length>1,'invalid','Defined name requires formula');
  if(d.sheetId!==undefined)assert(typeof d.sheetId==='string'&&sheetIds.has(d.sheetId),'invalid','Unknown defined name scope');
  if(d.comment!==undefined){text(d.comment,255);assert(!/[\x00-\x08\x0b\x0c\x0e-\x1f]/.test(d.comment),'invalid','Invalid name comment');}
  const key=(d.sheetId??'')+'\0'+d.name.toUpperCase();
  assert(!seen.has(key),'invalid','Duplicate defined name in scope');seen.add(key);
 }
}
function integer(value: unknown, min = -Number.MAX_SAFE_INTEGER, max = Number.MAX_SAFE_INTEGER): asserts value is number {
  assert(typeof value === 'number' && Number.isSafeInteger(value) && value >= min && value <= max, 'invalid', 'Invalid integer model value');
}
function bool(value: unknown): void { assert(typeof value === 'boolean', 'invalid', 'Invalid boolean model value'); }
export function validateSheetConditionalRules(value:unknown):void{
 if(value===undefined)return;
 const rules=list(value,1);assert(rules.length<=256,'limit','Conditional rule budget exceeded');
 let previous=0,totalFormulaCells=0;
 const color=(c:unknown)=>{validateColor(c);assert(c.kind==='rgba'&&c.alpha===255,'unsupported','Conditional colors require opaque RGB');};
 const validateStyle=(raw:unknown)=>{
  const style=object(raw,['fill','color','bold','italic','underline']);assert(Object.keys(style).length>0,'invalid','Empty conditional style');
  for(const k of ['fill','color'])if(style[k]!==undefined)color(style[k]);
  for(const k of ['bold','italic','underline'])if(style[k]!==undefined)bool(style[k]);
 };
 for(const raw of rules){
  const d=object(raw,['ranges','priority','type','operator','values','style','stopIfTrue','formula','rank','bottom','percent','thresholds','colors','color','minLength','maxLength','showValue','iconSet','reverse']);
  integer(d.priority,1,2147483647);assert(d.priority>previous,'invalid','Duplicate or unordered conditional priority');previous=d.priority;
  const ranges=list(d.ranges,1);assert(ranges.length<=128,'limit','Conditional range budget exceeded');
  let area=0;
  for(const item of ranges){const r=object(item,['row','column','rowCount','columnCount']);integer(r.row,1);integer(r.column,1);integer(r.rowCount,1);integer(r.columnCount,1);assertCellAddress(r.row+r.rowCount-1,r.column+r.columnCount-1);area+=r.rowCount*r.columnCount;}
  if(d.stopIfTrue!==undefined)bool(d.stopIfTrue);
  const type=d.type??'cellIs',common=['ranges','priority','type','stopIfTrue'];
  const fields=(...extra:string[])=>assert(Object.keys(d).every(k=>common.includes(k)||extra.includes(k)),'invalid','Unexpected conditional rule field');
  if(type==='cellIs'){
   fields('operator','values','style');assert(['equal','notEqual','lessThan','lessThanOrEqual','greaterThan','greaterThanOrEqual','between','notBetween'].includes(String(d.operator)),'invalid','Invalid conditional operator');
   const vals=list(d.values);assert(vals.length===(d.operator==='between'||d.operator==='notBetween'?2:1)&&vals.every(v=>typeof v==='number'&&Number.isFinite(v)),'invalid','Invalid numeric conditional operands');validateStyle(d.style);
  }else if(type==='expression'){
   fields('formula','style');text(d.formula,8192,false);assert(d.formula.startsWith('=')&&d.formula.length>1,'invalid','Invalid conditional formula');
   totalFormulaCells+=area;assert(totalFormulaCells<=4096,'limit','Conditional formula target budget exceeded');validateStyle(d.style);
  }else if(type==='duplicateValues'||type==='uniqueValues'){fields('style');validateStyle(d.style);}
  else if(type==='top10'){
   fields('rank','bottom','percent','style');bool(d.bottom);bool(d.percent);integer(d.rank,1,d.percent?100:1000);validateStyle(d.style);
  }else{
   assert(type==='colorScale'||type==='dataBar'||type==='iconSet','unsupported','Unsupported conditional rule');
   assert(!d.stopIfTrue,'unsupported','Visual conditional rule cannot stop lower rules');
   const thresholds=list(d.thresholds,1);
   if(type==='colorScale'){fields('thresholds','colors');assert(thresholds.length===2||thresholds.length===3,'unsupported','Color scale requires two or three stops');const colors=list(d.colors);assert(colors.length===thresholds.length,'invalid','Color stop count mismatch');colors.forEach(color);}
   if(type==='dataBar'){fields('thresholds','color','minLength','maxLength','showValue');assert(thresholds.length===2,'invalid','Data bar threshold count');color(d.color);integer(d.minLength,0,100);integer(d.maxLength,0,100);assert(d.minLength<=d.maxLength,'invalid','Data bar length order');bool(d.showValue);}
   if(type==='iconSet'){fields('thresholds','iconSet','reverse','showValue');assert(CONDITIONAL_ICON_SETS.includes(d.iconSet as ConditionalIconSet)&&thresholds.length===Number(String(d.iconSet)[0]),'unsupported','Icon set threshold count');bool(d.reverse);bool(d.showValue);}
   for(const [i,raw]of thresholds.entries()){
    const t=object(raw,['type','value','inclusive']);assert(['min','max','num','percent','percentile'].includes(String(t.type)),'unsupported','Unsupported conditional threshold');
    if(t.type==='min'||t.type==='max'){assert(t.value===undefined,'invalid','Unexpected extrema operand');assert(t.type==='min'?i===0:i===thresholds.length-1,'unsupported','Extrema threshold position');}
    else assert(typeof t.value==='number'&&Number.isFinite(t.value)&&(!['percent','percentile'].includes(String(t.type))||t.value>=0&&t.value<=100),'invalid','Invalid conditional threshold value');
    if(t.inclusive!==undefined){assert(type==='iconSet','invalid','Only icons support strict thresholds');bool(t.inclusive);}
   }
  }
 }
}
export function validateSheetValidationRules(value:unknown):void{
 if(value===undefined)return;
 const rules=list(value,1);assert(rules.length<=256,'limit','Data validation rule budget exceeded');
 const regions:SheetRange[]=[];
 for(const raw of rules){
  const d=object(raw,['ranges','type','operator','formula1','formula2','allowBlank','showDropdown','showInputMessage','showErrorMessage','errorStyle','promptTitle','prompt','errorTitle','error']);
  assert(['whole','decimal','list','date','time','textLength','custom'].includes(String(d.type)),'invalid','Unknown validation type');
  const comparison=d.type!=='list'&&d.type!=='custom';
  const two=d.operator==='between'||d.operator==='notBetween';
  assert(comparison?['equal','notEqual','lessThan','lessThanOrEqual','greaterThan','greaterThanOrEqual','between','notBetween'].includes(String(d.operator)):d.operator===undefined,'invalid','Invalid validation operator');
  text(d.formula1,8192,false);assert(d.formula1.startsWith('=')&&d.formula1.length>1,'invalid','Missing validation formula');
  if(two){text(d.formula2,8192,false);assert(d.formula2.startsWith('=')&&d.formula2.length>1,'invalid','Missing upper validation formula');}
  else assert(d.formula2===undefined,'invalid','Unexpected second validation formula');
  for(const k of ['allowBlank','showDropdown','showInputMessage','showErrorMessage'])bool(d[k]);
  assert(d.type==='list'||!d.showDropdown,'invalid','Dropdown requires list validation');
  assert(['stop','warning','information'].includes(String(d.errorStyle)),'invalid','Invalid validation error style');
  for(const [key,max]of [['promptTitle',32],['errorTitle',32],['prompt',255],['error',255]] as const)if(d[key]!==undefined){text(d[key],max);assert(!/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/.test(d[key] as string),'invalid','Invalid validation message');}
  const ranges=list(d.ranges,1);assert(ranges.length<=128&&regions.length+ranges.length<=1024,'limit','Validation range budget exceeded');
  for(const item of ranges){
   const r=object(item,['row','column','rowCount','columnCount']);integer(r.row,1);integer(r.column,1);integer(r.rowCount,1);integer(r.columnCount,1);assertCellAddress(r.row+r.rowCount-1,r.column+r.columnCount-1);
   const range=r as unknown as SheetRange;
   assert(!regions.some(p=>p.row<range.row+range.rowCount&&range.row<p.row+p.rowCount&&p.column<range.column+range.columnCount&&range.column<p.column+p.columnCount),'unsupported','Overlapping validation ranges outside profile');
   regions.push(range);
  }
 }
}
function optionalId(value: unknown, known: Record<string, unknown>): void { if (value !== undefined) { assertId(value); assert(Object.hasOwn(known, value), 'invalid', 'Missing model reference'); } }

export function validateColor(value: unknown): asserts value is Color {
  const item = object(value, ['kind', 'red', 'green', 'blue', 'alpha', 'name', 'tint', 'tintSpace']);
  if (item.kind === 'rgba') {
    assert(!('name' in item) && !('tint' in item) && !('tintSpace' in item), 'invalid', 'Unexpected RGBA fields');
    for (const key of ['red', 'green', 'blue', 'alpha']) integer(item[key], 0, 255);
  } else {
    assert(item.kind === 'theme' && !['red', 'green', 'blue', 'alpha'].some((key) => key in item), 'invalid', 'Invalid theme color');
    text(item.name, 128, false);
    if (item.tint !== undefined) assert(typeof item.tint === 'number' && Number.isFinite(item.tint) && item.tint >= -1 && item.tint <= 1, 'invalid', 'Invalid color tint');
    if(item.tintSpace!==undefined)assert(item.tintSpace==='linear'&&item.tint!==undefined,'invalid','Invalid tint color space');
  }
}

export function isDocumentLanguageTag(value:unknown):value is string{
  if(typeof value!=='string'||!value.length||value.length>128)return false;
  try{return Intl.getCanonicalLocales(value).length===1;}catch{return false;}
}
export function validateSlideParagraph(value:unknown):asserts value is SlideParagraphFormat{
  const format=object(value,['level','marginLeft','marginRight','firstLineIndent','beforePercent','afterPercent','bullet']);
  if(format.level!==undefined)integer(format.level,0,8);
  for(const key of ['marginLeft','marginRight'])if(format[key]!==undefined)integer(format[key],0,51206400);
  if(format.firstLineIndent!==undefined)integer(format.firstLineIndent,-51206400,51206400);
  for(const key of ['beforePercent','afterPercent'])if(format[key]!==undefined)integer(format[key],0,1000000);
  if(format.bullet!==undefined){
    const bullet=object(format.bullet,['kind','character','scheme','startAt','font','color','sizePercent','sizeEmu']);
    assert(['none','char','number'].includes(String(bullet.kind)),'invalid','Invalid slide bullet');
    if(bullet.kind==='none'){assert(Object.keys(bullet).length===1,'invalid','Unexpected disabled bullet format');return;}
    if(bullet.kind==='char'){assert(typeof bullet.character==='string'&&Array.from(bullet.character).length===1&&!/[\u0000-\u0020\u007f]/u.test(bullet.character),'invalid','Invalid bullet character');assert(bullet.scheme===undefined&&bullet.startAt===undefined,'invalid','Unexpected bullet numbering');}
    else{assert(bullet.character===undefined&&['arabicPeriod','arabicParenR','arabicParenBoth','arabicPlain'].includes(String(bullet.scheme)),'invalid','Invalid slide numbering scheme');if(bullet.startAt!==undefined)integer(bullet.startAt,1,32767);}
    if(bullet.font!==undefined)validateTextStyle({fontFamily:bullet.font});
    if(bullet.color!==undefined)validateColor(bullet.color);
    if(bullet.sizePercent!==undefined)integer(bullet.sizePercent,25000,400000);
    if(bullet.sizeEmu!==undefined)integer(bullet.sizeEmu,12700,5080000);
    assert(!(bullet.sizePercent!==undefined&&bullet.sizeEmu!==undefined),'invalid','Conflicting bullet sizes');
  }
}
export function validateTextStyle(value: unknown): asserts value is TextStyle {
  const style = object(value, ['fontFamily','fontAscii','fontHighAnsi','fontEastAsia','fontComplex','fontSize','complexFontSize','bold','italic','underline','color','alignment','indent','spaceBefore','spaceAfter','lineHeight','lineMultiple','minLineHeight','keepNext','keepLines','pageBreakBefore','outlineLevel','widowControl','language','eastAsiaLanguage','bidiLanguage','runDirection','paragraphDirection','slideParagraph','characterSpacing','kerningThreshold','rightIndent','firstLineIndent','contextualSpacing','paragraphBottomBorder','writerList','writerStrike','writerShading','writerHighlight','writerVerticalAlign','writerUnderlineStyle']);
  for(const key of ['fontFamily','fontAscii','fontHighAnsi','fontEastAsia','fontComplex'])if(style[key]!==undefined){text(style[key],512,false);assert(!/[\x00-\x1f\x7f]/.test(style[key] as string),'invalid','Invalid font family');}
  if (style.fontSize !== undefined) integer(style.fontSize, 1, 12_700 * 1638);
  if(style.complexFontSize!==undefined)integer(style.complexFontSize,1,12_700*1638);
  if(style.lineMultiple!==undefined)integer(style.lineMultiple,1,31680);
  if(style.minLineHeight!==undefined)integer(style.minLineHeight,0);
  assert(['lineHeight','lineMultiple','minLineHeight'].filter(k=>style[k]!==undefined).length<=1,'invalid','Conflicting line spacing modes');
  if(style.outlineLevel!==undefined)integer(style.outlineLevel,0,9);
  for(const key of ['keepNext','keepLines','pageBreakBefore','widowControl'])if(style[key]!==undefined)bool(style[key]);
  for (const key of ['bold', 'italic', 'underline']) if (style[key] !== undefined) bool(style[key]);
  if (style.color !== undefined) validateColor(style.color);
  if(style.writerStrike!==undefined)bool(style.writerStrike);
  if(style.writerUnderlineStyle!==undefined)assert(style.underline===true&&['double','dotted','dash','wave'].includes(String(style.writerUnderlineStyle)),'invalid','Invalid extended Writer underline');
  if(style.writerVerticalAlign!==undefined)assert(['baseline','superscript','subscript'].includes(String(style.writerVerticalAlign)),'invalid','Invalid Writer vertical alignment');
  if(style.writerHighlight!==undefined)assert(typeof style.writerHighlight==='string'&&Object.hasOwn(WRITER_HIGHLIGHTS,style.writerHighlight),'invalid','Invalid Word highlight color');
  if(style.writerShading!==undefined&&style.writerShading!==null){validateColor(style.writerShading);assert(style.writerShading.kind==='rgba'&&style.writerShading.alpha===255,'unsupported','Writer run shading requires opaque RGB');}
  for(const key of ['language','eastAsiaLanguage','bidiLanguage'])if(style[key]!==undefined)assert(isDocumentLanguageTag(style[key]),'invalid','Invalid document language tag');
  for(const key of ['runDirection','paragraphDirection'])if(style[key]!==undefined)assert(style[key]==='ltr'||style[key]==='rtl','invalid','Invalid document direction');
  if (style.alignment !== undefined) assert(['start', 'center', 'end', 'justify'].includes(String(style.alignment)), 'invalid', 'Invalid text alignment');
  if (style.indent !== undefined) integer(style.indent);
  if(style.characterSpacing!==undefined)integer(style.characterSpacing,-31680*635,31680*635);
  if(style.kerningThreshold!==undefined)integer(style.kerningThreshold,0,3276*6350);
  if(style.rightIndent!==undefined)integer(style.rightIndent,0,31680*635);
  if(style.firstLineIndent!==undefined)integer(style.firstLineIndent,-31680*635,31680*635);
  if(style.contextualSpacing!==undefined)bool(style.contextualSpacing);
  if(style.writerList!==undefined){const ref=object(style.writerList,['numId','level']);integer(ref.numId,0,1000000000);integer(ref.level,0,8);assert(ref.numId!==0||ref.level===0,'invalid','Disabled numbering must use level zero');}
  if(style.paragraphBottomBorder!==undefined&&style.paragraphBottomBorder!==null){
    const border=object(style.paragraphBottomBorder,['color','width','space']);validateColor(border.color);integer(border.width,2*1587,96*1588);integer(border.space,0,31*12700);
  }
  if(style.slideParagraph!==undefined){validateSlideParagraph(style.slideParagraph);const p=style.slideParagraph as SlideParagraphFormat;assert(!(p.beforePercent!==undefined&&style.spaceBefore!==undefined)&&!(p.afterPercent!==undefined&&style.spaceAfter!==undefined),'invalid','Conflicting paragraph spacing');}
  for (const key of ['spaceBefore', 'spaceAfter', 'lineHeight']) if (style[key] !== undefined) integer(style[key], 0);
}

/** Positive crop fractions of the original source image, in 1/1000 %. */
export function validateSlideCrop(value:unknown):asserts value is SlideCrop{
  const crop=object(value,['left','top','right','bottom']);
  for(const k of ['left','top','right','bottom'])integer(crop[k],0,99999);
  assert(Number(crop.left)+Number(crop.right)<100000&&Number(crop.top)+Number(crop.bottom)<100000,'invalid','Image crop removes the entire image');
}
function writerRunDecoration(style:unknown,allowed:boolean):void{
  const s=style as TextStyle|undefined;
  assert(allowed||s?.writerStrike===undefined&&s?.writerShading===undefined&&s?.writerHighlight===undefined&&s?.writerVerticalAlign===undefined&&s?.writerUnderlineStyle===undefined,'unsupported','Writer run decorations are direct Writer text properties only');
}
export function validateGeometry(value: unknown): asserts value is Geometry {
  const geometry = object(value, ['x', 'y', 'width', 'height', 'rotation']);
  integer(geometry.x); integer(geometry.y); integer(geometry.width, 0); integer(geometry.height, 0); integer(geometry.rotation);
  assert(Number.isSafeInteger(geometry.x + geometry.width) && Number.isSafeInteger(geometry.y + geometry.height), 'invalid', 'Geometry sum exceeds safe precision');
}

/** Shared validation for native table grid transactions and import. */
export function validateSlideTableData(value:unknown,geometry?:Geometry|DeepReadonly<Geometry>):asserts value is SlideTableData{
 const table=object(value,['columnWidths','rowHeights','cells','styleId','firstRow','bandRow','merges','formats']);
 assert(table.styleId===DEFAULT_SLIDE_TABLE_STYLE,'unsupported','Unknown slide table style');
 const cols=list(table.columnWidths,1),rows=list(table.rowHeights,1),cells=list(table.cells,1);
 assert(cols.length<=64&&rows.length<=200&&rows.length*cols.length<=2000&&cells.length===rows.length,'limit','Slide table budget');
 for(const v of [...cols,...rows])integer(v,1,2147483647);
 const width=cols.reduce<number>((n,v)=>n+Number(v),0),height=rows.reduce<number>((n,v)=>n+Number(v),0);
 assert(width<=2147483647&&height<=2147483647,'limit','Slide table extent budget');
 if(geometry)assert(width===geometry.width&&height===geometry.height,'invalid','Slide table geometry mismatch');
 for(const raw of cells){const row=list(raw);assert(row.length===cols.length,'invalid','Nonrectangular slide table');for(const v of row){text(v,4096);assertUnicode(v);assert(!/[\x00-\x09\x0b-\x1f\x7f]/.test(String(v)),'invalid','Unsupported slide table control character');}}
 for(const key of ['firstRow','bandRow'])if(table[key]!==undefined)bool(table[key]);
 const covered=new Set<string>(),hidden=new Set<string>();
 if(table.merges!==undefined){
  const merges=list(table.merges,1);assert(merges.length<=1000,'limit','Slide table merge budget');
  for(const raw of merges){
   const m=object(raw,['row','column','rowCount','columnCount']);integer(m.row,0,rows.length-1);integer(m.column,0,cols.length-1);integer(m.rowCount,1,rows.length-m.row);integer(m.columnCount,1,cols.length-m.column);
   assert(m.rowCount*m.columnCount>1,'invalid','Trivial slide table merge');
   for(let r:number=m.row;r<m.row+m.rowCount;r++)for(let c:number=m.column;c<m.column+m.columnCount;c++){
    const key=r+':'+c;assert(!covered.has(key),'invalid','Overlapping slide table merges');covered.add(key);
    if(r!==m.row||c!==m.column){assert((cells[r] as string[])[c]==='','invalid','Covered slide table cell contains text');hidden.add(key);}
   }
  }
 }
 if(table.formats!==undefined){
  assert(isRecord(table.formats)&&Object.keys(table.formats).length>0&&Object.keys(table.formats).length<=2000,'invalid','Invalid slide table format map');
  for(const [key,raw]of Object.entries(table.formats)){
   const m=/^(0|[1-9]\d*):(0|[1-9]\d*)$/.exec(key);
   assert(m&&Number(m[1])<rows.length&&Number(m[2])<cols.length&&!hidden.has(key),'invalid','Invalid or covered table format coordinate');
   const f=object(raw,['fill','borders','textStyle','richText','alignment','verticalAlignment','margins']);assert(Object.keys(f).length>0,'invalid','Empty cell format');
   if(f.fill!==undefined&&f.fill!==null)validateColor(f.fill);
   const checkFont=(raw:unknown,empty=false)=>{const font=object(raw,['fontFamily','fontSize','bold','italic','underline','color']);assert(empty||Object.keys(font).length>0,'invalid','Empty cell font');validateTextStyle(font);if(font.fontSize!==undefined)assert(Number(font.fontSize)%127===0&&Number(font.fontSize)>=12700&&Number(font.fontSize)<=400000*127,'invalid','Invalid DrawingML cell font size');};
   if(f.textStyle!==undefined)checkFont(f.textStyle);
   if(f.richText!==undefined){
    assert(f.textStyle===undefined&&f.alignment===undefined,'invalid','Conflicting uniform and rich table cell formatting');
    const ps=list(f.richText,1);assert(ps.length<=4097,'limit','Rich cell paragraph budget');let count=0;
    const combined=ps.map(raw=>{const p=object(raw,['runs','alignment','endStyle']);if(p.alignment!==undefined)assert(['start','center','end'].includes(String(p.alignment)),'invalid','Invalid rich cell paragraph alignment');if(p.endStyle!==undefined)checkFont(p.endStyle,true);
     const rs=list(p.runs);assert(rs.length<=256&&(count+=rs.length)<=512,'limit','Rich table cell run budget');return rs.map(raw=>{const r=object(raw,['text','style']);text(r.text,4096);assertUnicode(r.text);assert(!/[\x00-\x1f\x7f]/.test(r.text),'invalid','Unsupported rich table run control character');checkFont(r.style,true);return r.text;}).join('');}).join('\n');
    assert(combined===(cells[Number(m[1])] as string[])[Number(m[2])],'invalid','Rich table runs do not match cell text');
   }
   if(f.alignment!==undefined)assert(['start','center','end'].includes(String(f.alignment)),'invalid','Invalid cell alignment');
   if(f.verticalAlignment!==undefined)assert(['top','center','bottom'].includes(String(f.verticalAlignment)),'invalid','Invalid cell vertical alignment');
   if(f.margins!==undefined){const margins=object(f.margins,['top','right','bottom','left']);for(const k of ['top','right','bottom','left'])integer(margins[k],0,51206400);}
   if(f.borders!==undefined){const borders=object(f.borders,['left','right','top','bottom']);assert(Object.keys(borders).length>0,'invalid','Empty cell border map');for(const raw of Object.values(borders))if(raw!==null){
    const b=object(raw,['color','width','dash']);validateColor(b.color);integer(b.width,1,12700*100);
    if(b.dash!==undefined)assert(['solid','dash','dot','dashDot','lgDash','lgDashDot','lgDashDotDot','sysDash','sysDot','sysDashDot','sysDashDotDot'].includes(String(b.dash)),'invalid','Invalid cell border dash');
   }}
  }
 }
}

/** All model boundaries use this validator, including recovery and import adapters. */
export function validateDocument(value: unknown): OfficeDocument {
  assertPlainData(value);
  assert(isRecord(value), 'invalid', 'Expected document');
  if (value.schemaVersion !== 1) throw new OfficeError('unsupported', 'Unsupported document schema version');
  const fields = ['schemaVersion', 'documentId', 'title', 'resources', 'styles', 'defaultTextStyle', 'kind'];
  const model = object(value, [...fields, ...(value.kind === 'writer' ? ['sections','defaultParagraphStyleId','numbering','pageStories','differentEvenOddPages'] : value.kind === 'sheets' ? ['dateSystem', 'sheets','namedCellStyles','definedNames','protection'] : value.kind === 'slides' ? ['size', 'slides', 'theme'] : [])]);
  assertId(model.documentId); text(model.title, 1024, false);
  const ids = new Set<string>();
  const id = (candidate: unknown): void => { assertId(candidate); assert(!ids.has(candidate), 'invalid', 'Duplicate stable node identifier'); ids.add(candidate); };
  assert(isRecord(model.resources), 'invalid', 'Invalid resources');
  let resourceBytes = 0, packagedImageBytes=0;
  for (const [key, item] of Object.entries(model.resources)) {
    assertId(key);
    const resource = object(item, ['id', 'sha256', 'mimeType', 'byteLength', 'dataBase64', 'pixelWidth', 'pixelHeight']);
    assert(resource.id === key, 'invalid', 'Resource identifier mismatch');
    assert(typeof resource.sha256 === 'string' && /^[a-f0-9]{64}$/.test(resource.sha256), 'invalid', 'Invalid resource digest');
    text(resource.mimeType, 255, false);
    assert(/^[a-z0-9!#$&^_.+-]+\/[a-z0-9!#$&^_.+-]+$/i.test(resource.mimeType), 'invalid', 'Invalid resource media type');
    integer(resource.byteLength, 0, 128 * 1024 * 1024);
    if(resource.dataBase64!==undefined||resource.pixelWidth!==undefined||resource.pixelHeight!==undefined){
      validateImageResource(resource);packagedImageBytes+=resource.byteLength;
      assert(packagedImageBytes<=16*1024*1024,'limit','Packaged image budget exceeded');
    }
    resourceBytes += resource.byteLength;
    assert(resourceBytes <= 128 * 1024 * 1024, 'limit', 'Document resource budget exceeded');
  }
  assert(isRecord(model.styles), 'invalid', 'Invalid styles');
  const styles = model.styles;
  for (const [key, item] of Object.entries(styles)) {
    assertId(key);
    const style = object(item, ['id', 'name', 'basedOn', 'kind', 'toggles', 'properties','writerCustom']);
    assert(style.id === key, 'invalid', 'Style identifier mismatch'); text(style.name, 512, false);
    optionalId(style.basedOn, styles); validateTextStyle(style.properties);writerRunDecoration(style.properties,false);
    if(style.kind!==undefined)assert(style.kind==='paragraph'||style.kind==='character','invalid','Invalid named style kind');
    if(style.writerCustom!==undefined){assert(model.kind==='writer'&&style.writerCustom===true,'invalid','Custom style marker is Writer-only');validateWriterAuthoredStyle(style as unknown as NamedStyle);}
    if(style.toggles!==undefined){assert(Array.isArray(style.toggles)&&style.toggles.length<=2&&new Set(style.toggles).size===style.toggles.length&&style.toggles.every(k=>(k==='bold'||k==='italic')&&!Object.hasOwn(style.properties as object,k)),'invalid','Invalid named style toggle');}
    if(style.kind!==undefined&&style.basedOn!==undefined){const parent=styles[String(style.basedOn)];assert(isRecord(parent)&&parent.kind===style.kind,'invalid','Named style inheritance crosses style kinds');}
    const path = new Set<string>([key]);
    let parent = style.basedOn;
    while (parent !== undefined) {
      assertId(parent); assert(!path.has(parent), 'invalid', 'Style inheritance cycle'); path.add(parent);
      assert(path.size <= 128, 'limit', 'Style inheritance depth exceeded');
      const ancestor = styles[parent]; assert(isRecord(ancestor), 'invalid', 'Missing parent style'); parent = ancestor.basedOn;
    }
  }
  validateTextStyle(model.defaultTextStyle);writerRunDecoration(model.defaultTextStyle,false);
  const numbering=model.kind==='writer'&&model.numbering!==undefined?object(model.numbering,['nextId','lists']):undefined;
  if(numbering){
    integer(numbering.nextId,1,1000000001);assert(isRecord(numbering.lists),'invalid','Invalid numbering definitions');const entries=Object.entries(numbering.lists);assert(entries.length<=2048,'limit','Numbering definition budget exceeded');
    for(const [key,item] of entries){
      assert(/^[1-9]\d*$/.test(key)&&Number(key)<Number(numbering.nextId),'invalid','Invalid numbering identity');
      const def=object(item,['levels']),levels=list(def.levels,1);assert(levels.length<=9,'invalid','Numbering level budget exceeded');
      for(const [i,candidate]of levels.entries()){
        const level=object(candidate,['format','start','pattern','indent','hanging','alignment','neverRestart','symbolBullet','markerColor','markerFontSize','nativeImplicitGeometry']);
        assert(level.format==='decimal'||level.format==='bullet','unsupported','Unsupported list format');integer(level.start,1,32767);text(level.pattern,64,false);
        const pattern=String(level.pattern);
        assert(!/[\x00-\x1f\x7f]/.test(pattern),'invalid','List pattern controls');
        if(level.format==='bullet')assert(Array.from(pattern).length===1&&!/[\s%]/u.test(pattern),'invalid','Invalid list bullet');
        else assert(/^(?:[^%]|%[1-9])+$/.test(pattern)&&pattern.includes('%'+(i+1))&&[...pattern.matchAll(/%([1-9])/g)].every(m=>Number(m[1])<=i+1),'invalid','Invalid decimal list pattern');
        if(level.format==='decimal')assert([...pattern.matchAll(/%([1-9])/g)].every(m=>(levels[Number(m[1])-1] as WriterListLevel).format==='decimal'),'unsupported','Mixed composite numbering unsupported');
        integer(level.indent,635,31680*635);integer(level.hanging,635,Number(level.indent));assert(['start','center','end'].includes(String(level.alignment)),'invalid','Invalid list alignment');
        if(level.neverRestart!==undefined)bool(level.neverRestart);
        if(level.symbolBullet!==undefined)assert(level.format==='bullet'&&pattern==='•'&&level.symbolBullet===true,'invalid','Invalid Symbol bullet fallback');
        if(level.markerColor!==undefined){validateColor(level.markerColor);assert(level.markerColor.kind==='rgba'&&level.markerColor.alpha===255,'unsupported','List marker color requires opaque RGB');}
        if(level.nativeImplicitGeometry!==undefined)assert(level.nativeImplicitGeometry===true&&level.indent===360*635&&level.hanging===180*635,'invalid','Invalid implicit numbering geometry');
        if(level.markerFontSize!==undefined){integer(level.markerFontSize,6350,3276*6350);assert(Number(level.markerFontSize)%6350===0,'invalid','List marker size must use half points');}
      }
    }
  }
  function listReference(style:unknown,allowed:boolean):void{
    const ref=(style as TextStyle|undefined)?.writerList;if(!ref)return;
    assert(allowed,'invalid','Writer numbering is paragraph-only');
    if(ref.numId){const def=(numbering?.lists as WriterNumbering['lists']|undefined)?.[String(ref.numId)];assert(def&&def.levels[ref.level],'unsupported','Missing or unsupported numbering definition');}
  }
  listReference(model.defaultTextStyle,model.kind==='writer');
  for(const item of Object.values(styles)){const style=item as NamedStyle;listReference(style.properties,model.kind==='writer'&&style.kind==='paragraph');}
  const resources = model.resources;
  const embeddedWorkbooks=new Set<string>();
  const run = (candidate: unknown, textOnly = false): void => {
    const inline = object(candidate, ['id', 'type', 'text', 'styleId', 'style', 'resourceId', 'width', 'height', 'drawingName', 'pictureName','nativeEmbeddedWorkbookId','nativePictureAspectLock','writerFloat']); id(inline.id);
    if (inline.type === 'text') {
      assert(!['resourceId', 'width', 'height', 'drawingName', 'pictureName','nativeEmbeddedWorkbookId','nativePictureAspectLock','writerFloat'].some((key) => key in inline), 'invalid', 'Unexpected text run fields');
      text(inline.text); optionalId(inline.styleId, styles); if(inline.styleId!==undefined){const ref=styles[String(inline.styleId)];assert(isRecord(ref)&&(ref.kind===undefined||ref.kind==='character'),'invalid','Text run requires a character style');} if (inline.style !== undefined){validateTextStyle(inline.style);writerRunDecoration(inline.style,model.kind==='writer');listReference(inline.style,false);}
    } else if (inline.type === 'image' && !textOnly) {
      assert(!['text', 'style', 'styleId'].some((key) => key in inline), 'invalid', 'Unexpected image fields');
      assert(inline.resourceId !== undefined, 'invalid', 'Missing image resource'); optionalId(inline.resourceId, resources);
      integer(inline.width, 1); integer(inline.height, 1);if(inline.nativeEmbeddedWorkbookId!==undefined){const id=inline.nativeEmbeddedWorkbookId;assert(model.kind==='writer'&&typeof id==='string'&&/^[A-Za-z0-9_][A-Za-z0-9_.:-]{0,127}$/.test(id)&&!['__proto__','constructor','prototype'].includes(id)&&!embeddedWorkbooks.has(id)&&embeddedWorkbooks.size<32&&inline.drawingName===undefined&&inline.pictureName===undefined,'invalid','Invalid or duplicate source embedded workbook');embeddedWorkbooks.add(id);}if(inline.drawingName!==undefined)text(inline.drawingName,512);if(inline.pictureName!==undefined)text(inline.pictureName,512);if(inline.nativePictureAspectLock!==undefined)assert(inline.nativePictureAspectLock===true&&!inline.nativeEmbeddedWorkbookId,'invalid','Invalid picture aspect lock');
      if(inline.writerFloat!==undefined){
        assert(model.kind==='writer'&&!inline.nativeEmbeddedWorkbookId,'unsupported','Floating placement requires an ordinary Writer picture');
        const f=object(inline.writerFloat,['side','x','y','gap']);assert(f.side==='left'||f.side==='right','invalid','Invalid picture wrap side');integer(f.x,0,100000000);integer(f.y,0,100000000);integer(f.gap,0,12700*72);
      }
    } else {
      assert(!textOnly && (inline.type === 'tab' || inline.type === 'line-break') && Object.keys(inline).length === 2, 'invalid', 'Unsupported inline model');
    }
  };
  const bookmarkIds=new Set<number>(),bookmarkNames=new Set<string>(),openBookmarks=new Set<number>();let bookmarkCount=0;
  const block = (candidate: unknown, depth = 0): void => {
    assert(depth <= 64, 'limit', 'Table nesting budget exceeded');
    const value = object(candidate, ['id', 'type', 'styleId', 'style', 'runs', 'columnWidths', 'rows', 'cellPadding', 'border', 'nativeTable','nativeMissingStyleId','nativeBookmarks']); id(value.id);
    if (value.type === 'paragraph') {
      assert(!['rows','columnWidths','cellPadding','border','nativeTable'].some(k=>k in value), 'invalid', 'Unexpected paragraph fields');
      if(value.nativeMissingStyleId!==undefined){const missing=value.nativeMissingStyleId;assert(typeof missing==='string'&&/^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$/.test(missing)&&!['__proto__','constructor','prototype'].includes(missing)&&!Object.hasOwn(styles,missing)&&value.styleId===undefined,'invalid','Invalid unresolved native paragraph style');}
      if(value.nativeBookmarks!==undefined){
        assert(depth===0,'unsupported','Bookmarks in table cells require a later adapter');
        let tail=false;for(const raw of list(value.nativeBookmarks,1)){
          assert(++bookmarkCount<=4096,'limit','Bookmark marker budget exceeded');
          const m=object(raw,['edge','kind','id','name']);integer(m.id,0,2147483647);const key=Number(m.id);
          assert(m.edge==='start'||m.edge==='end','invalid','Invalid bookmark edge');assert(!tail||m.edge==='end','invalid','Bookmark edges out of order');tail ||= m.edge==='end';
          if(m.kind==='start'){
            assert(typeof m.name==='string'&&/^[\p{L}_][\p{L}\p{N}_]{0,39}$/u.test(m.name),'unsupported','Unsupported bookmark name');
            const name=m.name.toLowerCase();assert(!bookmarkIds.has(key)&&!bookmarkNames.has(name),'invalid','Duplicate bookmark identity');bookmarkIds.add(key);bookmarkNames.add(name);openBookmarks.add(key);
          }else{assert(m.kind==='end'&&m.name===undefined&&openBookmarks.delete(key),'invalid','Unmatched bookmark end');}
        }
      }
      optionalId(value.styleId, styles); if(value.styleId!==undefined){const ref=styles[String(value.styleId)];assert(isRecord(ref)&&(ref.kind===undefined||ref.kind==='paragraph'),'invalid','Paragraph requires a paragraph style');} if (value.style !== undefined){validateTextStyle(value.style);writerRunDecoration(value.style,false);listReference(value.style,true);}
      const runs=list(value.runs);runs.forEach((item) => run(item));
      const floating=runs.filter(item=>(item as Inline).type==='image'&&(item as Extract<Inline,{type:'image'}>).writerFloat!==undefined);
      if(floating.length)assert(depth===0&&floating.length===1&&floating[0]===runs[0]&&!value.nativeBookmarks&&!value.nativeMissingStyleId,'unsupported','Floating picture must be the first run of an ordinary body paragraph');
    } else if (value.type === 'table') {
      assert(!['runs', 'style', 'styleId','nativeMissingStyleId','nativeBookmarks'].some((key) => key in value), 'invalid', 'Unexpected table fields');
      if(value.nativeTable!==undefined){const n=object(value.nativeTable,['styleId','autoWidth','autoLayout','directPadding','directBorder','look','producerFixed','indent','preferredWidths','cellMargins','implicitBorderSize']);assert(Object.keys(n).length>0,'invalid','Empty native table metadata');if(n.styleId!==undefined)assert(n.styleId==='TableNormal'||n.styleId==='TableGrid','invalid','Unsupported native table style');for(const key of ['autoWidth','autoLayout','directPadding','directBorder','producerFixed','cellMargins','implicitBorderSize'])if(n[key]!==undefined)assert(n[key]===true,'invalid','Invalid native table flag');if(n.look!==undefined){integer(n.look,0,0x7e0);assert((Number(n.look)&~0x7e0)===0,'invalid','Invalid table look mask');}}
      const widths = list(value.columnWidths, 1); widths.forEach((width) => integer(width, 1));
      if(value.nativeTable!==undefined){
        const n=value.nativeTable as NonNullable<Table['nativeTable']>;
        if(n.indent!==undefined){integer(n.indent,635,31680*635);assert(n.indent%635===0,'invalid','Native table indent requires whole twips');}
        if(n.preferredWidths!==undefined){const hints=list(n.preferredWidths,1);assert(hints.length===widths.length&&hints.some((w,i)=>w!==widths[i]),'invalid','Invalid native preferred width vector');for(const w of hints){integer(w,635,31680*635);assert(Number(w)%635===0,'invalid','Native preferred width requires whole twips');}}
        if(n.cellMargins)assert(value.cellPadding!==undefined&&!n.directPadding,'invalid','Conflicting native table margin profiles');
        if(n.producerFixed)assert(n.autoWidth===true&&!n.autoLayout&&!n.styleId&&!n.look&&n.cellMargins,'invalid','Invalid direct fixed producer table profile');
        if(n.implicitBorderSize)assert((value.border as Table['border'])?.width===6350,'invalid','Implicit border size requires half-point preview');
      }
      assert(widths.length<=64&&widths.reduce<number>((sum,w)=>sum+Number(w),0)<=Number.MAX_SAFE_INTEGER,'limit','Table width budget exceeded');
      if(value.cellPadding!==undefined){const pad=object(value.cellPadding,['top','right','bottom','left']);for(const key of ['top','right','bottom','left'])integer(pad[key],0,12_700*144);}
      if(value.border!==undefined){const border=object(value.border,['width','color']);integer(border.width,1,12_700*12);validateColor(border.color);}
      const rows=list(value.rows,1);assert(rows.length<=500&&rows.length*widths.length<=10000,'limit','Table cell budget exceeded');
      const coverage:(string|undefined)[][]=rows.map(()=>Array<string|undefined>(widths.length).fill(undefined));
      rows.forEach((candidate,ri) => {
        const row = object(candidate, ['id', 'cells']); id(row.id);
        const cells = list(row.cells); assert(cells.length === widths.length, 'invalid', 'Non-rectangular table');
        cells.forEach((candidate,ci) => {
          const cell = object(candidate, ['id', 'blocks','merge','coveredBy']); id(cell.id);
          const expected=coverage[ri]![ci];
          if(expected!==undefined){
            assert(cell.coveredBy===expected&&cell.merge===undefined&&list(cell.blocks).length===0,'invalid','Invalid or content-bearing covered table slot');
            return;
          }
          assert(cell.coveredBy===undefined,'invalid','Dangling covered table slot');
          if(cell.merge!==undefined){
            assert(!(value.nativeTable as Table['nativeTable'])?.preferredWidths,'unsupported','Preferred-width table requires explicit geometry normalization before merging');
            const m=object(cell.merge,['rows','columns']);integer(m.rows,1,rows.length-ri);integer(m.columns,1,widths.length-ci);
            const h=Number(m.rows),w=Number(m.columns);assert(h*w>1,'invalid','Empty table merge');
            for(let r=ri;r<ri+h;r++)for(let c=ci;c<ci+w;c++){
              if(r===ri&&c===ci)continue;
              assert(coverage[r]![c]===undefined,'invalid','Overlapping table merges');coverage[r]![c]=String(cell.id);
            }
          }
          list(cell.blocks,1).forEach(item=>block(item,depth+1));
        });
      });
    } else assert(value.type === 'page-break' && Object.keys(value).length === 2, 'invalid', 'Invalid writer block');
  };
  if (model.kind === 'writer') {
    optionalId(model.defaultParagraphStyleId,styles);
    if(model.defaultParagraphStyleId!==undefined){const ref=styles[String(model.defaultParagraphStyleId)];assert(isRecord(ref)&&ref.kind==='paragraph','invalid','Default paragraph style must be a paragraph style');}
    if(model.differentEvenOddPages!==undefined)assert(model.differentEvenOddPages===true,'invalid','Invalid even/odd story option');
    const stories=model.pageStories;
    if(stories!==undefined){
      assert(isRecord(stories)&&Object.keys(stories).length>0&&Object.keys(stories).length<=256,'limit','Running story budget exceeded');
      for(const [key,item]of Object.entries(stories)){
        assertId(key);assert(/^[A-Za-z_][A-Za-z0-9_.-]{0,127}$/.test(key)&&!['__proto__','constructor','prototype'].includes(key),'invalid','Invalid story relationship identity');
        const story=object(item,['kind','text','pageNumber','after','styleId','alignment','runStyle','additionalParagraphs']);
        assert(story.kind==='header'||story.kind==='footer','invalid','Invalid running story kind');
        const {kind,additionalParagraphs,...first}=story;
        const paragraphs=additionalParagraphs===undefined?[first]:[first,...list(additionalParagraphs,1)];
        assert(paragraphs.length<=16,'limit','Running story paragraph budget exceeded');
        for(const raw of paragraphs){
        const s=object(raw,['text','pageNumber','after','styleId','alignment','runStyle']);
        text(s.text,4096);assert(!/[\x00-\x1f\x7f]/.test(String(s.text)),'invalid','Running story must be single-line text');
        if(s.pageNumber!==undefined)assert(s.pageNumber===true,'invalid','Invalid page field');
        if(s.after!==undefined){assert(s.pageNumber===true,'invalid','Text after missing PAGE field');text(s.after,4096,false);assert(!/[\x00-\x1f\x7f]/.test(String(s.after)),'invalid','Running story must be single-line text');}
        if(s.styleId!==undefined)assert(s.styleId===(kind==='header'?'Header':'Footer'),'invalid','Unexpected running story style');
        if(s.alignment!==undefined)assert(['start','center','end'].includes(String(s.alignment)),'invalid','Invalid story alignment');
        if(s.runStyle!==undefined){validateTextStyle(s.runStyle);assert(Object.keys(s.runStyle as object).every(k=>['fontFamily','fontAscii','fontHighAnsi','fontEastAsia','fontComplex','fontSize','complexFontSize','bold','italic','underline','color','language','eastAsiaLanguage','bidiLanguage','runDirection','characterSpacing','kerningThreshold','writerStrike','writerShading','writerHighlight','writerVerticalAlign','writerUnderlineStyle'].includes(k)),'unsupported','Unsupported running story run format');}
        }
      }
    }
    const sections=list(model.sections,1);assert(sections.length<=128,'limit','Writer section budget exceeded');sections.forEach((candidate) => {
      const section = object(candidate, ['id', 'page', 'blocks', 'pageExtras','storyRefs','pageNumberStart','differentFirstPage','nativeImplicitMargins']); id(section.id);
      if(section.differentFirstPage!==undefined)assert(section.differentFirstPage===true,'invalid','Invalid first-page story option');
      if(section.pageNumberStart!==undefined)integer(section.pageNumberStart,1,32767);
      if(section.storyRefs!==undefined){
        const refs=object(section.storyRefs,WRITER_STORY_KEYS);assert(Object.keys(refs).length>0,'invalid','Empty running story references');
        for(const slot of WRITER_STORY_KEYS)if(refs[slot]!==undefined){const key=refs[slot];assertId(key);assert(isRecord(stories)&&Object.hasOwn(stories,key)&&(stories[key] as WriterPageStory).kind===writerStoryKind(slot),'invalid','Missing or mismatched running story reference');}
      }
      if(section.pageExtras!==undefined){const extra=object(section.pageExtras,['headerDistance','footerDistance','columnSpace','docGridLinePitch']);for(const n of Object.values(extra))integer(n,0,31680*635);}
      const page = object(section.page, ['width', 'height', 'margins']); integer(page.width, 1); integer(page.height, 1);
      const margins = object(page.margins, ['top', 'right', 'bottom', 'left']);
      integer(margins.top, 0); integer(margins.right, 0); integer(margins.bottom, 0); integer(margins.left, 0);
      assert(margins.left + margins.right < page.width && margins.top + margins.bottom < page.height, 'invalid', 'Margins leave no content area');
      if(section.nativeImplicitMargins!==undefined)assert(section.nativeImplicitMargins===true&&Object.values(margins).every(n=>n===WRITER_IMPLICIT_MARGIN)&&(!stories||Object.values(stories).every(raw=>{const story=raw as WriterPageStory;return [story,...story.additionalParagraphs??[]].every(p=>!p.text&&!p.pageNumber&&!p.after);}))&&!(section.pageExtras as WriterSection['pageExtras'])?.headerDistance&&!(section.pageExtras as WriterSection['pageExtras'])?.footerDistance,'invalid','Implicit page margins require default preview geometry and only blank running stories');
      const blocks=list(section.blocks, 1);blocks.forEach((candidate) => block(candidate));
      const usableWidth=page.width-margins.left-margins.right,usableHeight=page.height-margins.top-margins.bottom;
      for(const candidate of blocks){
        const p=candidate as WriterBlock;if(p.type!=='paragraph')continue;
        const image=p.runs[0];if(image?.type!=='image'||!image.writerFloat)continue;
        const f=image.writerFloat,format={...(model.defaultTextStyle as TextStyle)},chain:TextStyle[]=[];
        let styleId=p.styleId??model.defaultParagraphStyleId;
        while(typeof styleId==='string'){const named=styles[styleId] as NamedStyle;chain.unshift(named.properties);styleId=named.basedOn;}
        for(const named of chain)Object.assign(format,named);
        Object.assign(format,p.style??{});
        assert(!format.indent&&!format.rightIndent&&!format.firstLineIndent&&!format.writerList?.numId&&format.paragraphDirection!=='rtl','unsupported','Floating picture requires an unindented non-list LTR paragraph');
        assert(f.x+image.width<=usableWidth&&f.y+image.height<=usableHeight-24*12700&&(f.side==='left'?usableWidth-f.x-image.width-f.gap:f.x-f.gap)>=24*12700,'invalid','Floating picture leaves insufficient page or text space');
      }
    });
    assert(openBookmarks.size===0,'invalid','Unmatched bookmark start');
  } else if (model.kind === 'sheets') {
    assert(model.dateSystem === '1900' || model.dateSystem === '1904', 'invalid', 'Invalid workbook date system');
    const checkHash=(v:unknown)=>{if(v!==undefined)assert(typeof v==='string'&&/^[0-9A-F]{4}$/.test(v),'invalid','Invalid legacy protection verifier');};
    if(model.protection!==undefined){const p=object(model.protection,['passwordHash']);checkHash(p.passwordHash);}

    const named=new Set<string>(),namedLower=new Set<string>(['normal']);
    if(model.namedCellStyles!==undefined){
      const definitions=list(model.namedCellStyles,1);assert(definitions.length<=128,'limit','Named cell style budget');
      for(const raw of definitions){
        const style=object(raw,['name','style','numberFormat']);text(style.name,255,false);
        assert(!/[\x00-\x1f\x7f]/.test(style.name)&&!namedLower.has(style.name.toLowerCase()),'invalid','Invalid or duplicate named cell style');
        named.add(style.name);namedLower.add(style.name.toLowerCase());
        validateCell({value:{kind:'blank'},...(style.style!==undefined?{style:style.style}:{}),...(style.numberFormat!==undefined?{numberFormat:style.numberFormat}:{})});
      }
    }
    let richRuns=0,phoneticRuns=0;
    const names = new Set<string>(),tableNames=new Set<string>(),tableIds=new Set<number>();
    validateSheetDefinedNames(model.definedNames,new Set(list(model.sheets,1).flatMap(x=>isRecord(x)&&typeof x.id==='string'?[x.id]:[])));
    list(model.sheets, 1).forEach((candidate) => {
      const sheet = object(candidate, ['id', 'name', 'cells', 'rows', 'columns', 'merges', 'view','defaultGeometry','conditionalRules','dataValidations','charts','autoFilter','tables','pivot','protection','print']); id(sheet.id); text(sheet.name, 31, false);
      if(sheet.view!==undefined){const view=object(sheet.view,['rightToLeft','frozenRows','frozenColumns','showGridLines']);for(const field of ['rightToLeft','showGridLines'])if(view[field]!==undefined)bool(view[field]);if(view.frozenRows!==undefined)integer(view.frozenRows,0,1048575);if(view.frozenColumns!==undefined)integer(view.frozenColumns,0,16383);}
      if(sheet.print!==undefined){
        const p=object(sheet.print,['paper','orientation','margins','area','repeatRows','repeatColumns','scale','fit','rowBreaks','columnBreaks','gridLines','headings','horizontalCentered','verticalCentered','order','header','footer']);
        assert(Object.keys(p).length>0,'invalid','Empty print settings');
        if(p.paper!==undefined)assert(['a4','a3','letter','legal'].includes(String(p.paper)),'invalid','Invalid print paper');
        if(p.orientation!==undefined)assert(['portrait','landscape'].includes(String(p.orientation)),'invalid','Invalid print orientation');
        if(p.margins!==undefined){const m=object(p.margins,['left','right','top','bottom','header','footer']);for(const k of ['left','right','top','bottom','header','footer'])integer(m[k],0,914400*100);}
        if(p.area!==undefined){const r=object(p.area,['row','column','rowCount','columnCount']);integer(r.row,1);integer(r.column,1);integer(r.rowCount,1);integer(r.columnCount,1);assertCellAddress(r.row+r.rowCount-1,r.column+r.columnCount-1);}
        for(const [key,max] of [['repeatRows',1048576],['repeatColumns',16384]] as const)if(p[key]!==undefined){const t=object(p[key],['first','last']);integer(t.first,1,max);integer(t.last,t.first,max);}
        if(p.scale!==undefined)integer(p.scale,10,400);
        if(p.fit!==undefined){const f=object(p.fit,['width','height']);integer(f.width,0,100);integer(f.height,0,100);assert((f.width||f.height)&&p.scale===undefined&&!p.rowBreaks&&!p.columnBreaks,'invalid','Fit mode cannot combine with manual breaks or scale');}
        for(const [key,max]of [['rowBreaks',1048576],['columnBreaks',16384]] as const)if(p[key]!==undefined){const b=list(p[key],1);assert(b.length<=128,'limit','Print break budget');let previous=1;for(const v of b){integer(v,previous+1,max);previous=v;}}
        for(const k of ['gridLines','headings','horizontalCentered','verticalCentered'])if(p[k]!==undefined)assert(p[k]===true,'invalid','Invalid print flag');
        if(p.order!==undefined)assert(p.order==='overThenDown','invalid','Invalid print order');
        for(const k of ['header','footer'])if(p[k]!==undefined){text(p[k],255,false);assert(!/[\x00-\x1f\ufffe\uffff]/.test(p[k] as string)&&! /&(?:[^PNAF]|$)/.test((p[k] as string).replace(/&&/g,'')),'invalid','Unsupported header/footer field');}
      }
      if(sheet.defaultGeometry!==undefined){const g=object(sheet.defaultGeometry,['rowHeight','columnWidth']);integer(g.rowHeight,1,409*12700);if(g.columnWidth!==undefined)integer(g.columnWidth,1,255*9525*7);}
      assert(!/[\[\]:*?/\\\x00-\x1f]/.test(sheet.name) && !sheet.name.startsWith("'") && !sheet.name.endsWith("'"), 'invalid', 'Invalid sheet name');
      const name = sheet.name.toLowerCase(); assert(!names.has(name), 'invalid', 'Duplicate sheet name'); names.add(name);
      if(sheet.protection!==undefined){
        const p=object(sheet.protection,['passwordHash','editableRanges','objectsUnprotected','scenariosUnprotected']);checkHash(p.passwordHash);
        for(const key of ['objectsUnprotected','scenariosUnprotected'])if(p[key]!==undefined)assert(p[key]===true,'invalid','Invalid protection flag');
        if(p.editableRanges!==undefined){
          const ranges=list(p.editableRanges,1);assert(ranges.length<=128,'limit','Protected edit range budget');const keys=new Set<string>();
          for(const raw of ranges){const e=object(raw,['name','range']);text(e.name,255,false);assert(!/[\x00-\x1f\ufffe\uffff]/.test(e.name)&&!keys.has(e.name.toUpperCase()),'invalid','Invalid or duplicate edit range name');keys.add(e.name.toUpperCase());
            const r=object(e.range,['row','column','rowCount','columnCount']);integer(r.row,1);integer(r.column,1);integer(r.rowCount,1);integer(r.columnCount,1);assertCellAddress(r.row+r.rowCount-1,r.column+r.columnCount-1);}
        }
      }

      assert(isRecord(sheet.cells), 'invalid', 'Invalid sparse cell map');
      for (const [key, item] of Object.entries(sheet.cells)) {
        const match = /^([1-9]\d*):([1-9]\d*)$/.exec(key); assert(match, 'invalid', 'Invalid cell key'); assertCellAddress(Number(match[1]), Number(match[2]));
        validateCell(item, styles);
        if(item.namedStyle!==undefined)assert(named.has(item.namedStyle),'invalid','Unknown named cell style association');
        richRuns+=item.richText?.length??0;assert(richRuns<=200000,'limit','Workbook rich run budget exceeded');
        if(item.value.kind==='string'){phoneticRuns+=item.value.phonetic?.runs.length??0;assert(phoneticRuns<=200000,'limit','Workbook phonetic run budget exceeded');}
      }
      for (const [key, max, size] of [['rows', 1_048_576, 'height'], ['columns', 16_384, 'width']] as const) {
        const dimensions = sheet[key]; assert(isRecord(dimensions), 'invalid', 'Invalid sheet dimensions');
        for (const [address, candidate] of Object.entries(dimensions)) {
          assert(/^[1-9]\d*$/.test(address), 'invalid', 'Invalid dimension address'); integer(Number(address), 1, max);
          const dimension = object(candidate, [size, 'hidden']);
          if (dimension[size] !== undefined) integer(dimension[size], 1);
          if (dimension.hidden !== undefined) bool(dimension.hidden);
        }
      }
      if(sheet.charts!==undefined){
        const charts=list(sheet.charts,1);assert(charts.length<=32,'limit','Chart count budget');
        function chartRange(raw:unknown):SheetRange{
          const r=object(raw,['row','column','rowCount','columnCount']);integer(r.row,1);integer(r.column,1);integer(r.rowCount,1,10000);integer(r.columnCount,1,1);assertCellAddress(r.row+r.rowCount-1,r.column);return r as unknown as SheetRange;
        }
        for(const raw of charts){
          const c=object(raw,['kind','anchor','categories','series','title','legend','dataLabels','xAxis','yAxis','secondaryAxis','comboColumnCount','holeSize']);assert(['column','line','pie','bar','area','doughnut','scatter','combo'].includes(String(c.kind)),'invalid','Unsupported chart type');
          const a=object(c.anchor,['row','column','offsetX','offsetY','width','height']);integer(a.row,1,1048576);integer(a.column,1,16384);integer(a.offsetX,0,10000000);integer(a.offsetY,0,10000000);integer(a.width,1,50000000);integer(a.height,1,50000000);
          const circular=c.kind==='pie'||c.kind==='doughnut',categories=chartRange(c.categories),series=list(c.series,1);assert(series.length<=(circular?1:16),'limit','Chart series budget');
          const title=(value:unknown)=>{text(value,255,false);assert(!/[\x00-\x1f\ufffe\uffff]/.test(value as string),'invalid','Invalid chart title');};
          if(c.title!==undefined)title(c.title);
          if(c.legend!==undefined)assert(['left','top','bottom','none'].includes(String(c.legend)),'invalid','Invalid legend placement');
          if(c.dataLabels!==undefined)assert(c.dataLabels===true,'invalid','Invalid data label flag');
          const axis=(raw:unknown,numeric:boolean,emptyAllowed=false)=>{
            const d=object(raw,['title','minimum','maximum','majorUnit']);
            assert(emptyAllowed||Object.keys(d).length>0,'invalid','Empty chart axis');
            if(d.title!==undefined)title(d.title);
            for(const k of ['minimum','maximum','majorUnit'])if(d[k]!==undefined)assert(numeric&&typeof d[k]==='number'&&Number.isFinite(d[k])&&(k!=='majorUnit'||d[k]>0),'invalid','Invalid numeric axis setting');
            if(typeof d.minimum==='number'&&typeof d.maximum==='number')assert(d.minimum<d.maximum,'invalid','Chart axis limits must be increasing');
          };
          assert(!circular||c.xAxis===undefined&&c.yAxis===undefined&&c.secondaryAxis===undefined,'invalid','Circular charts do not use axes');
          if(c.xAxis!==undefined)axis(c.xAxis,c.kind==='scatter');
          if(c.yAxis!==undefined)axis(c.yAxis,true);
          if(c.secondaryAxis!==undefined){assert(c.kind==='combo','invalid','Secondary axis requires combo chart');axis(c.secondaryAxis,true,true);}
          if(c.kind==='combo'){integer(c.comboColumnCount,1,series.length-1);}else assert(c.comboColumnCount===undefined,'invalid','Unexpected combo series split');
          if(c.holeSize!==undefined){assert(c.kind==='doughnut','invalid','Hole size requires doughnut');integer(c.holeSize,10,90);}
          for(const raw of series){const s=object(raw,['label','values','color']),values=chartRange(s.values);assert(values.rowCount===categories.rowCount,'invalid','Chart range length mismatch');if(s.label!==undefined){const l=object(s.label,['row','column']);integer(l.row,1,1048576);integer(l.column,1,16384);}if(s.color!==undefined)assert(!circular&&typeof s.color==='string'&&/^[0-9A-F]{6}$/.test(s.color),'invalid','Invalid chart series color');}
        }
      }
      validateSheetValidationRules(sheet.dataValidations);
      validateSheetConditionalRules(sheet.conditionalRules);
      const merges = list(sheet.merges);
      assert(merges.length <= 10_000, 'limit', 'Merge budget exceeded');
      // Sweep by row; active ranges need comparison only while their rows overlap.
      const validated = merges.map((candidate) => {
        const merge = object(candidate, ['row', 'column', 'rowCount', 'columnCount']);
        integer(merge.row, 1); integer(merge.column, 1); integer(merge.rowCount, 1); integer(merge.columnCount, 1);
        assertCellAddress(merge.row, merge.column); assertCellAddress(merge.row + merge.rowCount - 1, merge.column + merge.columnCount - 1);
        return merge as unknown as Sheet['merges'][number];
      }).sort((a, b) => a.row - b.row);
      let active: Sheet['merges'] = [];
      for (const merge of validated) {
        active = active.filter((previous) => previous.row + previous.rowCount > merge.row);
        assert(!active.some((previous) => previous.column < merge.column + merge.columnCount && merge.column < previous.column + previous.columnCount), 'invalid', 'Overlapping merged ranges');
        active.push(merge);
      }
      const dataRange=(raw:unknown):SheetRange=>{
        const r=object(raw,['row','column','rowCount','columnCount']);integer(r.row,1);integer(r.column,1);integer(r.rowCount,2);integer(r.columnCount,1);
        assertCellAddress(r.row+r.rowCount-1,r.column+r.columnCount-1);
        assert(r.rowCount*r.columnCount<=100000,'limit','Native data range exceeds operation budget');
        return r as unknown as SheetRange;
      };
      const intersects=(a:SheetRange,b:SheetRange)=>a.row<b.row+b.rowCount&&b.row<a.row+a.rowCount&&a.column<b.column+b.columnCount&&b.column<a.column+a.columnCount;
      const tables:SheetTable[]=[],dataCells=sheet.cells as Sheet['cells'];
      if(sheet.tables!==undefined){
        const rawTables=list(sheet.tables,1);assert(rawTables.length<=32&&!sheet.charts,'unsupported','Table and drawing coexistence is outside the native table profile');
        for(const raw of rawTables){
          const t=object(raw,['id','name','range','columns','filterEnabled','style']);integer(t.id,1,2147483647);text(t.name,255,false);
          assert(/^[A-Za-z_][A-Za-z0-9_.]*$/.test(t.name)&&!(/^[A-Za-z]{1,3}[1-9][0-9]*$|^R[1-9][0-9]*C[1-9][0-9]*$|^[RC]$/i.test(t.name)),'invalid','Invalid table name');
          assert(!tableIds.has(t.id)&&!tableNames.has(t.name.toLowerCase()),'invalid','Duplicate workbook table identity');tableIds.add(t.id);tableNames.add(t.name.toLowerCase());
          const r=dataRange(t.range);assert(!tables.some(x=>intersects(x.range,r))&&!validated.some(x=>intersects(x,r)),'unsupported','Table overlaps another table or merged cells');
          const cs=list(t.columns,1),ids=new Set<number>(),headers=new Set<string>();assert(cs.length===r.columnCount,'invalid','Table column count mismatch');
          cs.forEach((raw,i)=>{const c=object(raw,['id','name']);integer(c.id,1,2147483647);text(c.name,255,false);assert(!ids.has(c.id)&&!headers.has(c.name.toLowerCase())&&!/[\r\n\t]/.test(c.name),'invalid','Duplicate or invalid table header');ids.add(c.id);headers.add(c.name.toLowerCase());
            const value=dataCells[r.row+':'+(r.column+i)]?.value;assert(value?.kind==='string'&&value.value===c.name,'invalid','Table header cell and column name differ');
          });
          bool(t.filterEnabled);
          if(t.style!==undefined){const style=object(t.style,['name','firstColumn','lastColumn','rowStripes','columnStripes']);text(style.name,64,false);assert(/^(?:TableStyleLight(?:[1-9]|1[0-9]|2[01])|TableStyleMedium(?:[1-9]|1[0-9]|2[0-8])|TableStyleDark(?:[1-9]|1[01]))$/.test(style.name),'unsupported','Unsupported table style');for(const k of ['firstColumn','lastColumn','rowStripes','columnStripes'])bool(style[k]);}
          tables.push(t as unknown as SheetTable);
        }
      }
      if(sheet.autoFilter!==undefined){
        const f=object(sheet.autoFilter,['range','criteria','tableId']),r=dataRange(f.range),criteria=list(f.criteria),columns=new Set<number>();
        assert(criteria.length<=8,'limit','Filter criterion budget exceeded');
        if(f.tableId!==undefined){assert(criteria.length>0,'invalid','Empty table filter must be represented by table metadata');integer(f.tableId,1,2147483647);const table=tables.find(t=>t.id===f.tableId);assert(table?.filterEnabled&&Object.keys(r).every(k=>r[k as keyof SheetRange]===table.range[k as keyof SheetRange]),'invalid','Invalid table filter association');}
        else assert(!tables.some(t=>intersects(t.range,r)),'unsupported','Worksheet filter overlaps an Excel table');
        assert(!validated.some(m=>m.row<r.row+r.rowCount&&m.row+m.rowCount>r.row+1),'unsupported','Native filter overlaps merged rows');
        assert(!Object.entries(sheet.rows as Sheet['rows']).some(([row,d])=>d.hidden&&Number(row)>r.row&&Number(row)<r.row+r.rowCount),'unsupported','Native filter and manual hidden rows overlap');

        for(const raw of criteria){
          const c=object(raw,['column','operator','value']);integer(c.column,r.column,r.column+r.columnCount-1);assert(!columns.has(c.column),'invalid','Duplicate native filter column');columns.add(c.column);
          assert(['equal','contains','greater','less','blank','notBlank'].includes(String(c.operator)),'unsupported','Unknown native filter criterion');text(c.value,32767);
          if(c.operator==='greater'||c.operator==='less')assert(/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(c.value.trim())&&Number.isFinite(Number(c.value)),'invalid','Invalid numeric filter criterion');
          if(c.operator==='blank'||c.operator==='notBlank')assert(c.value==='','invalid','Unexpected blank-filter operand');
          if(c.operator==='equal'||c.operator==='contains')assert(c.value.length>0,'invalid','Use a blank filter for empty criteria');

          for(let row=r.row+1;row<r.row+r.rowCount;row++){
            const cell=dataCells[row+':'+c.column];
            assert(cell?.value.kind!=='formula','unsupported','Native filter formula keys require calculated-value support');
            if(c.operator==='greater'||c.operator==='less')assert(!cell||cell.value.kind==='blank'||cell.value.kind==='number','unsupported','Native numeric filter requires a numeric data column');
            if(c.operator==='contains')assert(!cell||cell.value.kind==='blank'||cell.value.kind==='string','unsupported','Native text filter requires a text data column');

          }
        }
      }
    });
    const pivotNames=new Set<string>();let pivotCount=0;
    const allSheets=model.sheets as Sheet[];
    const intersects=(a:SheetRange,b:SheetRange)=>a.row<b.row+b.rowCount&&b.row<a.row+a.rowCount&&a.column<b.column+b.columnCount&&b.column<a.column+a.columnCount;
    const pivotRange=(raw:unknown,source:boolean):SheetRange=>{
      const r=object(raw,['row','column','rowCount','columnCount']);integer(r.row,1);integer(r.column,1);integer(r.rowCount,source?2:2,source?10001:4096);integer(r.columnCount,2,source?32:256);
      assertCellAddress(r.row+r.rowCount-1,r.column+r.columnCount-1);assert(r.rowCount*r.columnCount<=(source?100000:4096),'limit','Pivot range budget exceeded');return r as unknown as SheetRange;
    };
    for(const sh of allSheets)if(sh.pivot!==undefined){
      const d=object(sh.pivot,['name','sourceSheetId','source','rowField','columnField','valueField','aggregate','filterField','filterValue','caption','totalCaption','allCaption','blankCaption','output']);
      text(d.name,255,false);assert(/^[A-Za-z_][A-Za-z0-9_.]*$/.test(d.name)&&!pivotNames.has(d.name.toUpperCase()),'invalid','Invalid or duplicate pivot name');pivotNames.add(d.name.toUpperCase());assert(++pivotCount<=8,'limit','Pivot count budget exceeded');
      const src=allSheets.find(s=>s.id===d.sourceSheetId);assert(src,'invalid','Unknown pivot source worksheet');
      const source=pivotRange(d.source,true),out=pivotRange(d.output,false);
      assert(src.id!==sh.id||!intersects(source,out),'invalid','Pivot output overlaps source');
      assert(!src.pivot||!intersects(src.pivot.output,source),'unsupported','Pivot source cannot include another pivot output');
      assert(!src.merges.some(m=>intersects(m,source))&&!sh.merges.some(m=>intersects(m,out)),'unsupported','Pivot overlaps merged cells');
      assert(!sh.charts&&!sh.tables&&!sh.autoFilter,'unsupported','Pivot destination cannot contain charts, tables or filters in this profile');
      assert(!(sh.dataValidations??[]).some(rule=>rule.ranges.some(r=>intersects(r,out))),'unsupported','Pivot overlaps validation rules');
      const fields=[d.rowField,d.valueField,...(d.columnField!==undefined?[d.columnField]:[]),...(d.filterField!==undefined?[d.filterField]:[])];
      fields.forEach(f=>integer(f,0,source.columnCount-1));assert(new Set(fields).size===fields.length,'invalid','Pivot fields must be distinct');
      assert(['sum','count','average','min','max'].includes(String(d.aggregate)),'invalid','Unknown pivot aggregate');
      for(const key of ['caption','totalCaption','allCaption','blankCaption']){text(d[key],255,false);assert(!/[\x00-\x1f\ufffe\uffff]/.test(d[key] as string),'invalid','Invalid pivot caption');}
      if(d.filterValue!==undefined){assert(d.filterField!==undefined,'invalid','Filter value without filter field');const v=object(d.filterValue,['kind','value']);assert(['blank','number','string','boolean'].includes(String(v.kind)),'invalid','Invalid pivot filter value');validateCell({value:d.filterValue},styles);}
    }
  } else if (model.kind === 'slides') {
    const size = object(model.size, ['width', 'height']); integer(size.width, 1); integer(size.height, 1);
    if (model.theme !== undefined) {
      const theme = object(model.theme, ['name','colors','majorFont','minorFont','majorFontDetails','minorFontDetails']); text(theme.name,256,false);
      assert(isRecord(theme.colors) && Object.keys(theme.colors).length<=64,'invalid','Invalid slide theme colors');
      for(const [name,color] of Object.entries(theme.colors)){assert(/^[A-Za-z0-9_-]{1,128}$/.test(name),'invalid','Invalid theme color name');validateColor(color);assert(color.kind==='rgba','invalid','Theme colors cannot reference a theme');}
      for(const key of ['majorFont','minorFont'])if(theme[key]!==undefined)validateTextStyle({fontFamily:theme[key]});
      for(const key of ['majorFontDetails','minorFontDetails'])if(theme[key]!==undefined){const details=object(theme[key],['eastAsia','complex','scripts']);for(const name of ['eastAsia','complex'])if(details[name]!==undefined)validateTextStyle({fontFamily:details[name]});if(details.scripts!==undefined){assert(isRecord(details.scripts)&&Object.keys(details.scripts).length<=128,'invalid','Invalid slide script font map');for(const [script,font]of Object.entries(details.scripts)){assert(/^[A-Z][a-z]{3}$/.test(script),'invalid','Invalid theme font script');validateTextStyle({fontFamily:font});}}}
    }
    let shapeCount=0;
    list(model.slides).forEach((candidate) => {
      const slide = object(candidate, ['id', 'background', 'shapes','transition','hidden']); id(slide.id); validateColor(slide.background);if(slide.transition!==undefined)validateSlideTransition(slide.transition);if(slide.hidden!==undefined)assert(slide.hidden===true,'invalid','Invalid hidden slide flag');
      const validateShape=(candidate:unknown,depth:number):void=>{
        const shape = object(candidate, ['id', 'type', 'geometry', 'fill', 'stroke', 'runs', 'resourceId', 'textStyle', 'textFrame','flipH','flipV','connector','connections','crop','childSpace','children','table','hidden','name']); id(shape.id); validateGeometry(shape.geometry);if(shape.name!==undefined)validateSlideObjectName(shape.name);if(shape.hidden!==undefined)assert(shape.hidden===true,'invalid','Invalid object visibility flag');
        assert(++shapeCount<=100000&&depth<=16,'limit','Presentation shape tree budget exceeded');
        if(shape.flipH!==undefined)bool(shape.flipH);if(shape.flipV!==undefined)bool(shape.flipV);
        if(shape.connector!==undefined)assert(shape.type==='line'&&shape.connector===true,'invalid','Invalid connector shape');
        if(shape.connections!==undefined){
          assert(depth===0&&shape.type==='line'&&shape.connector===true,'unsupported','Bound connectors must be top-level straight connectors');
          const refs=object(shape.connections,['start','end']),start=object(refs.start,['shapeId','site']),end=object(refs.end,['shapeId','site']);
          for(const ref of [start,end]){assertId(ref.shapeId);integer(ref.site,0,3);}
          assert(start.shapeId!==end.shapeId&&start.shapeId!==shape.id&&end.shapeId!==shape.id,'invalid','Invalid connector endpoints');
        }
        if(shape.type!=='group')assert(!('childSpace' in shape)&&!('children' in shape),'invalid','Unexpected group fields');
        if(shape.type!=='image')assert(!('crop' in shape),'invalid','Unexpected image crop');
        if(shape.type!=='table')assert(!('table' in shape),'invalid','Unexpected slide table data');
        if(shape.type==='text')assert(!shape.flipH&&!shape.flipV,'unsupported','Flipped text is outside presentation profile');
        if (shape.fill !== undefined) validateColor(shape.fill);
        if (shape.stroke !== undefined) {
          const stroke=object(shape.stroke,['color','width','dash','head','tail']);validateColor(stroke.color);integer(stroke.width,0,12700*1000);
          if(stroke.dash!==undefined)assert(['solid','dash','dot','dashDot','lgDash','lgDashDot','lgDashDotDot','sysDash','sysDot','sysDashDot','sysDashDotDot'].includes(String(stroke.dash)),'invalid','Invalid presentation dash');
          for(const end of ['head','tail'])if(stroke[end]!==undefined){const arrow=object(stroke[end],['type','width','length']);assert(shape.type==='line'&&['triangle','arrow'].includes(String(arrow.type)),'invalid','Unsupported arrow shape');for(const key of ['width','length'])if(arrow[key]!==undefined)assert(['sm','med','lg'].includes(String(arrow[key])),'invalid','Invalid arrow size');}
        }
        if(shape.type==='table'){
          assert(depth===0&&!shape.flipH&&!shape.flipV&&!('fill'in shape)&&!('stroke'in shape)&&!('runs'in shape)&&!('resourceId'in shape)&&!('textStyle'in shape)&&!('textFrame'in shape),'unsupported','Only top-level unrotated tables with native cell paint are supported');
          const g=shape.geometry as Geometry;assert(g.rotation===0,'unsupported','Table rotation outside profile');
          validateSlideTableData(shape.table,g);
        }
        else if (shape.type === 'text') {
          assert(!('resourceId' in shape), 'invalid', 'Unexpected text shape fields'); list(shape.runs).forEach((item) => run(item, true));
          if(shape.textStyle!==undefined){validateTextStyle(shape.textStyle);writerRunDecoration(shape.textStyle,false);}
          if(shape.textFrame!==undefined){
            const frame=object(shape.textFrame,['wrap','verticalAlignment','margins','direction','autofit']);
            if(frame.autofit!==undefined){const fit=object(frame.autofit,['mode','fontScale','lineReduction']);if(fit.mode==='none'||fit.mode==='shape')assert(Object.keys(fit).length===1,'invalid','Unexpected text fit values');else{assert(fit.mode==='normal','invalid','Unsupported text fit mode');integer(fit.fontScale,1000,100000);integer(fit.lineReduction,0,99000);}}
            if((frame.autofit as {mode?:string}|undefined)?.mode==='shape'){
              const geometry=shape.geometry as Geometry;
              assert(depth===0&&geometry.rotation===0&&(!frame.verticalAlignment||frame.verticalAlignment==='top'),'unsupported','Shape-growing textbox must be top-level, unrotated and top-anchored');
            }
            if(frame.wrap!==undefined)bool(frame.wrap);
            if(frame.verticalAlignment!==undefined)assert(['top','center','bottom'].includes(String(frame.verticalAlignment)),'invalid','Invalid text frame alignment');
            if(frame.direction!==undefined)assert(['ltr','rtl','auto'].includes(String(frame.direction)),'invalid','Invalid text frame direction');
            if(frame.margins!==undefined){const margins=object(frame.margins,['top','right','bottom','left']);for(const key of ['top','right','bottom','left'])integer(margins[key],0);}
          }
        }
        else if (shape.type === 'image') { assert(!('textStyle' in shape)&&!('textFrame' in shape)&&!('runs' in shape) && shape.resourceId !== undefined, 'invalid', 'Invalid image shape'); optionalId(shape.resourceId, resources);if(shape.crop!==undefined)validateSlideCrop(shape.crop); }
        else if(shape.type==='group'){
          assert(!('textStyle' in shape)&&!('textFrame' in shape)&&!('runs' in shape)&&!('resourceId' in shape)&&!('fill' in shape)&&!('stroke' in shape),'invalid','Invalid group fields');
          const space=object(shape.childSpace,['x','y','width','height']);integer(space.x,-2147483648,2147483647);integer(space.y,-2147483648,2147483647);integer(space.width,1,2147483647);integer(space.height,1,2147483647);
          const geometry=shape.geometry as Geometry;assert(geometry.width>0&&geometry.height>0&&geometry.width/Number(space.width)<=1000&&geometry.height/Number(space.height)<=1000&&geometry.width/Number(space.width)>=.001&&geometry.height/Number(space.height)>=.001,'invalid','Group scale outside profile');
          const children=list(shape.children);assert(children.length>0&&children.length<=10000,'limit','Invalid group child count');children.forEach(child=>validateShape(child,depth+1));
        }
        else assert(['rect','ellipse','line','roundRect','triangle','diamond','parallelogram'].includes(String(shape.type)) && !('textStyle' in shape)&&!('textFrame' in shape)&& !('runs' in shape) && !('resourceId' in shape), 'invalid', 'Invalid shape type');
      };
      list(slide.shapes).forEach(candidate=>validateShape(candidate,0));
      const siblings=new Map((slide.shapes as Shape[]).map(shape=>[shape.id,shape]));
      for(const shape of slide.shapes as Shape[])if(shape.type==='line'&&shape.connections){
        for(const ref of [shape.connections.start,shape.connections.end]){const target=siblings.get(ref.shapeId);assert(target&&(target.type==='rect'||target.type==='text')&&target.geometry.width>0&&target.geometry.height>0,'unsupported','Connector endpoint requires a top-level rectangle or textbox');}
      }
    });
  } else throw new OfficeError('invalid', 'Invalid document kind');
  return value as unknown as OfficeDocument;
}

export function validateCell(value: unknown, styles: Record<string, unknown> = {}): asserts value is Cell {
  const cell = object(value, ['value', 'styleId', 'numberFormat', 'style','richText','namedStyle','protection']); optionalId(cell.styleId, styles);
  if(cell.protection!==undefined){const p=object(cell.protection,['locked','hidden']);assert(Object.keys(p).length>0&&(p.locked===undefined||p.locked===false)&&(p.hidden===undefined||p.hidden===true),'invalid','Invalid cell protection');}
  if(cell.style!==undefined){assert(isRecord(cell.style),'invalid','Invalid cell style');const {fill,border,borderEdges,diagonalBorder,verticalAlignment,wrapText,...font}=cell.style;validateTextStyle(font);writerRunDecoration(font,false);if(fill!==undefined)validateColor(fill);if(border!==undefined){const edge=object(border,['color','width']);validateColor(edge.color);integer(edge.width,1,12700*12);}if(borderEdges!==undefined){
      assert(border===undefined,'invalid','Conflicting uniform and per-edge cell borders');
      const edges=object(borderEdges,['left','right','top','bottom']);assert(Object.keys(edges).length>0,'invalid','Empty cell edge set');
      for(const item of Object.values(edges)){const edge=object(item,['line','color']);assert(['hair','thin','medium','thick','dotted','dashed','mediumDashed','double','dashDot','mediumDashDot','dashDotDot','mediumDashDotDot','slantDashDot'].includes(String(edge.line)),'invalid','Unsupported cell border line');validateColor(edge.color);}
    }if(diagonalBorder!==undefined){const edge=object(diagonalBorder,['line','color','up','down']);assert(['hair','thin','medium','thick','dotted','dashed','mediumDashed','double','dashDot','mediumDashDot','dashDotDot','mediumDashDotDot','slantDashDot'].includes(String(edge.line)),'invalid','Unsupported diagonal border line');validateColor(edge.color);assert((edge.up===true||edge.down===true)&&(edge.up===undefined||edge.up===true)&&(edge.down===undefined||edge.down===true),'invalid','Invalid diagonal border direction');}if(verticalAlignment!==undefined)assert(['top','center','bottom'].includes(String(verticalAlignment)),'invalid','Invalid vertical cell alignment');if(wrapText!==undefined)bool(wrapText);}
  if(cell.namedStyle!==undefined)text(cell.namedStyle,255,false);
  if(cell.richText!==undefined){
    const scalar=cell.value as CellValue;assert(scalar?.kind==='string','invalid','Rich runs require string cell value');
    const runs=list(cell.richText,1);assert(runs.length<=256,'limit','Rich cell run budget exceeded');
    let combined='';
    for(const raw of runs){const run=object(raw,['text','style']);text(run.text,32767,false);combined+=run.text;
      assert(combined.length<=32767,'limit','Rich cell text budget exceeded');
      if(run.style!==undefined){const font=object(run.style,['fontFamily','fontSize','bold','italic','underline','color']);validateTextStyle(font);if(font.color!==undefined)assert((font.color as Color).kind==='rgba'&&(font.color as Extract<Color,{kind:'rgba'}>).alpha===255,'unsupported','Rich font requires opaque RGB');}
    }
    assert(combined===scalar.value,'invalid','Rich runs do not match scalar cell text');
  }
  if (cell.numberFormat !== undefined) text(cell.numberFormat, 1024);
  const item = object(cell.value, ['kind', 'value', 'source','phonetic']);
  assert(item.kind==='string'||item.phonetic===undefined,'invalid','Phonetic annotations require string source content');
  if (item.kind === 'blank') assert(Object.keys(item).length === 1, 'invalid', 'Blank cell has a payload');
  else if (item.kind === 'formula') {
    assert(!('value' in item), 'invalid', 'Formula cache is not source content'); text(item.source, 8192, false); assert(item.source.startsWith('=') && item.source.length > 1, 'invalid', 'Invalid formula source');
  } else {
    assert(!('source' in item), 'invalid', 'Unexpected cell source');
    if (item.kind === 'string') {
      text(item.value,32767);
      if(item.phonetic!==undefined){
        const p=object(item.phonetic,['runs','font','type','alignment']),base=item.value as string;
        assertUnicode(base);
        const font=object(p.font,['fontFamily','fontSize','bold','italic','underline','color']);validateTextStyle(font);
        assert(typeof font.fontFamily==='string'&&typeof font.fontSize==='number','invalid','Phonetic font requires family and size');
        if(font.color!==undefined)assert((font.color as Color).kind==='rgba'&&(font.color as Extract<Color,{kind:'rgba'}>).alpha===255,'unsupported','Phonetic font requires opaque RGB');
        assert(p.type===undefined||['halfwidthKatakana','fullwidthKatakana','Hiragana','noConversion'].includes(String(p.type)),'invalid','Invalid phonetic character type');
        assert(p.alignment===undefined||['noControl','left','center','distributed'].includes(String(p.alignment)),'invalid','Invalid phonetic alignment');
        const runs=list(p.runs,1);assert(runs.length<=256,'limit','Phonetic run budget exceeded');
        const boundary=(n:number)=>n===0||n===base.length||!(base.charCodeAt(n)>=0xdc00&&base.charCodeAt(n)<=0xdfff);
        let end=0,chars=0;
        for(const raw of runs){
          const run=object(raw,['start','end','text']);integer(run.start,end,base.length-1);integer(run.end,Number(run.start)+1,base.length);
          assert(boundary(Number(run.start))&&boundary(Number(run.end)),'invalid','Phonetic run splits a Unicode surrogate pair');
          text(run.text,32767,false);assertUnicode(run.text);end=Number(run.end);chars+=(run.text as string).length;
          assert(chars<=32767,'limit','Phonetic reading budget exceeded');
        }
      }
    }
    else if (item.kind === 'number') assert(typeof item.value === 'number' && Number.isFinite(item.value), 'invalid', 'Invalid numeric cell');
    else if (item.kind === 'boolean') bool(item.value);
    else assert(item.kind === 'error' && ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!', '#CALC!'].includes(String(item.value)), 'invalid', 'Invalid cell value');
  }
}

/** New models are format independent. Format adapters own source/provenance metadata. */
export function createDocument(kind: 'writer', documentId: string, title?: string): WriterDocument;
export function createDocument(kind: 'sheets', documentId: string, title?: string): SheetsDocument;
export function createDocument(kind: 'slides', documentId: string, title?: string): SlidesDocument;
export function createDocument(kind: DocumentKind, documentId: string, title?: string): OfficeDocument;
export function createDocument(kind: DocumentKind, documentId: string, title = 'Untitled'): OfficeDocument {
  assert(kind === 'writer' || kind === 'sheets' || kind === 'slides', 'invalid', 'Invalid document kind');
  const base: DocumentBase = { schemaVersion: 1, documentId, title, resources: {}, styles: {}, defaultTextStyle: { fontFamily: 'sans-serif', fontSize: 152_400 } };
  const document: OfficeDocument = kind === 'writer'
    ? { ...base, kind, sections: [{ id: 'section-1', page: { width: 7_560_000, height: 10_692_000, margins: { top: 914_400, right: 914_400, bottom: 914_400, left: 914_400 } }, blocks: [{ id: 'paragraph-1', type: 'paragraph', runs: [{ id: 'run-1', type: 'text', text: '' }] }] }] }
    : kind === 'sheets' ? { ...base, kind, dateSystem: '1900', sheets: [{ id: 'sheet-1', name: 'Sheet1', cells: {}, rows: {}, columns: {}, merges: [] }] }
      : { ...base, kind, size: { width: 12_192_000, height: 6_858_000 }, slides: [{ id: 'slide-1', background: { kind: 'rgba', red: 255, green: 255, blue: 255, alpha: 255 }, shapes: [] }] };
  return validateDocument(document);
}

export function cloneData<T>(value: T): T {
  if (Array.isArray(value)) return value.map(cloneData) as T;
  if (isRecord(value)) return Object.fromEntries(Object.entries(value).map(([key, item]) => [key, cloneData(item)])) as T;
  return value;
}
export function freezeData<T>(value: T): T {
  if (value !== null && typeof value === 'object' && !Object.isFrozen(value)) {
    for (const item of Object.values(value)) freezeData(item);
    Object.freeze(value);
  }
  return value;
}

export interface SchemaMigration { from: number; to: number; migrate: (copy: unknown) => unknown }
/** Migration only receives a detached copy; failure never mutates the original snapshot. */
export function migrateDocument(value: unknown, migrations: readonly SchemaMigration[] = []): OfficeDocument {
  assertPlainData(value); assert(isRecord(value), 'invalid', 'Expected document'); integer(value.schemaVersion, 0);
  assert(value.schemaVersion <= 1, 'unsupported', 'Newer document schema cannot be opened');
  let copy: unknown = cloneData(value);
  const visited = new Set<number>();
  while (isRecord(copy) && copy.schemaVersion !== 1) {
    const version = copy.schemaVersion; integer(version, 0); assert(!visited.has(version), 'invalid', 'Migration cycle'); visited.add(version);
    const candidates = migrations.filter((item) => item.from === version && item.to > version && item.to <= 1);
    assert(candidates.length === 1, 'unsupported', 'No unambiguous schema migration');
    const migration = candidates[0]!;
    copy = migration.migrate(copy); assertPlainData(copy);
    assert(isRecord(copy) && copy.schemaVersion === migration.to, 'invalid', 'Migration returned wrong schema version');
  }
  return validateDocument(copy);
}
