import { message as translate, resolveLocale, type MessageKey } from '@office-ex/i18n';
import { app, BrowserWindow, Menu, dialog, ipcMain, protocol, session, nativeTheme, nativeImage, shell } from 'electron';
import type { IpcMainInvokeEvent, MenuItemConstructorOptions } from 'electron';
import { readFile, lstat, mkdir } from 'node:fs/promises';
import { mkdirSync } from 'node:fs';
import { spawn } from 'node:child_process';
import { applicationIdentity, applicationProfile, applicationAcceptsPath, nativeEditorExecutable, commandLineNewDocument } from './application-identity.js';
import { withProfileWriteLock } from './profile-write-lock.js';
import { randomUUID, createHash } from 'node:crypto';
import { resolve, join, basename, extname, isAbsolute } from 'node:path';
import { asFailure, OfficeError, OFFICE_PRODUCT_NAME, OFFICE_EDITOR_BRANDS, officeEditorName, officeEditorKind, type DocumentKind, type Result } from '@office-ex/contracts';
import type { TabState, MenuAction, OpenFileResult, WindowInitial, NewDocumentRequest } from '@office-ex/ui';
import { FileAuthority, MAX_FILE_BYTES } from './file-service.js';
import {LocalFeedAuthority} from './local-feed-authority.js';
import { TRUSTED_APP_ORIGIN, isLocalAppUrl, assertTrustedSender, assertIpcArity, ipcId as id, parseDroppedPath, parseTabStates, parseDraftSave, parseDocxSave, parseCompatibilitySave, parsePreservedCopy, parseRelease, parseSettingsPatch, parseRecoveryId, parseCheckpoint, parsePrintRequest, commandLineFiles, editorLaunchRequest, DOCUMENT_EXTENSIONS, isDocumentPath, parseNewWindow, parseWebLink } from './ipc-policy.js';
import { RecoveryStore } from './recovery.js';
import { SettingsStore } from './settings.js';
import { createDocxVerifier, type DocxVerifier } from './docx-verifier.js';
import { createPdfPrinter, type PdfPrinter } from './pdf-printer.js';
import { loadLocalResources, findLocalResource } from './local-resources.js';

const ORIGIN = TRUSTED_APP_ORIGIN;
const CSP = "default-src 'none'; script-src 'self'; style-src 'self'; img-src 'self' data:; font-src 'self' blob:; worker-src 'self'; connect-src 'self'; object-src 'none'; base-uri 'none'; frame-src 'none'; form-action 'none'; frame-ancestors 'none'";
protocol.registerSchemesAsPrivileged([{ scheme:'office-ex', privileges:{ standard:true, secure:true, supportFetchAPI:true, corsEnabled:true } }]);
app.enableSandbox();
for (const flag of ['disable-background-networking','disable-component-update','disable-domain-reliability','no-pings']) app.commandLine.appendSwitch(flag);
app.commandLine.appendSwitch('disable-features','MediaRouter,OptimizationHints,AutofillServerCommunication,InterestFeedContentSuggestions');
// Preserve the pre-rename storage directory explicitly, without exposing the
// old name as the process's initial display identity.
const legacyProfile=join(app.getPath('appData'),'Office EX');
const identity=applicationIdentity(process.execPath,process.argv,Boolean(process.defaultApp));
const applicationKind=identity.kind;
const profileRoot=process.env.OFFICE_EX_PROFILE_DIR&&isAbsolute(process.env.OFFICE_EX_PROFILE_DIR)?process.env.OFFICE_EX_PROFILE_DIR:legacyProfile;
const profile=applicationProfile(profileRoot,applicationKind);
mkdirSync(profile,{recursive:true,mode:0o700});
app.setName(identity.name);
app.setPath('userData',profile);
app.setPath('sessionData',profile);
if(process.platform==='win32')app.setAppUserModelId(identity.appId);
if(process.platform==='linux'){app.setDesktopName(identity.desktopName);app.commandLine.appendSwitch('class',identity.name);}
const ownsProfile = app.requestSingleInstanceLock();
if(!ownsProfile)app.quit();
interface AppWindow {
 window:BrowserWindow;role:'home'|'document';tabs:Map<string,TabState>;ids:Set<string>;
 allowClose:boolean;closeRequested:boolean;ready:boolean;initial?:WindowInitial;editorKind?:DocumentKind;
}
const windows=new Map<number,AppWindow>();
let homeWindow:AppWindow|undefined,homeOpening:Promise<AppWindow>|undefined;
let quitRequested=false,drainingFiles=false;
let makeWindow:((role:AppWindow['role'])=>AppWindow)|undefined;
let applyWindowBrand:(ctx:AppWindow)=>void=()=>{};
function context(owner:BrowserWindow):AppWindow{
 const ctx=windows.get(owner.id);if(!ctx||ctx.window!==owner||owner.isDestroyed())throw new OfficeError('cancelled','The document window was closed');return ctx;
}
function ownsDocument(owner:BrowserWindow,id:string):boolean{
 const ctx=windows.get(owner.id);return !!ctx&&!owner.isDestroyed()&&ctx.tabs.has(id);
}
function focusWindow(owner:BrowserWindow):void{if(owner.isDestroyed())return;if(owner.isMinimized())owner.restore();owner.show();owner.focus();}
async function loadWindow(ctx:AppWindow):Promise<void>{
 try{await ctx.window.loadURL(ORIGIN+'/index.html');}
 catch(error){if(!ctx.window.isDestroyed())ctx.window.destroy();throw error;}
}
async function ensureHome(focus=true):Promise<AppWindow>{
 if(homeWindow&&!homeWindow.window.isDestroyed()){if(focus)focusWindow(homeWindow.window);return homeWindow;}
 if(!makeWindow)throw new OfficeError('conflict','Window service is not ready');
 if(!homeOpening){
  const ctx=makeWindow('home');homeWindow=ctx;
  homeOpening=loadWindow(ctx).then(()=>ctx).finally(()=>{homeOpening=undefined;});
 }
 const ctx=await homeOpening;if(focus)focusWindow(ctx.window);return ctx;
}
/** Suite is a launcher in the default packaged separate-window mode. A
 * deliberate tabbed workflow and standalone suite-only installation remain
 * supported. The subprocess is a fixed local native application, never a shell. */
async function launchNativeEditor(kind:DocumentKind,args:string[]):Promise<boolean>{
 if(applicationKind||!app.isPackaged||!settings||settings.value().openInTabs)return false;
 const executable=nativeEditorExecutable(process.execPath,kind,process.platform);
 try{const info=await lstat(executable);if(!info.isFile()||info.isSymbolicLink())return false;}
 catch(error){if((error as NodeJS.ErrnoException).code==='ENOENT')return false;throw error;}
 await new Promise<void>((ok,bad)=>{
  const inherited=process.platform==='linux'&&app.commandLine.hasSwitch('headless')&&app.commandLine.getSwitchValue('ozone-platform')==='headless'?['--headless','--ozone-platform=headless']:[];
  const child=spawn(executable,[...inherited,...args],{detached:true,stdio:'ignore',shell:false});
  child.once('error',bad);child.once('spawn',()=>{child.unref();ok();});
 });
 return true;
}
async function createDocumentWindow(initial:WindowInitial):Promise<void>{
 if(!makeWindow||quitRequested)throw new OfficeError('cancelled','Document windows are unavailable');
 if(applicationKind&&initial.kind==='new'&&initial.request.kind!==applicationKind)throw new OfficeError('unsupported','Document kind does not belong to this editor');
 if(initial.kind==='new'&&await launchNativeEditor(initial.request.kind,['--ex-new-format='+initial.request.format]))return;
 if([...windows.values()].reduce((n,w)=>n+Math.max(w.ids.size,w.role==='document'?1:0),0)>=32)throw new OfficeError('limit','Too many document sessions');
 const ctx=makeWindow('document');ctx.initial=initial;await loadWindow(ctx);
}
function continueQuit():void{
 if(!quitRequested)return;
 const next=[...windows.values()].find(c=>c.role==='document')??windows.values().next().value;
 if(!next){app.quit();return;}
 if(!next.closeRequested&&!next.allowClose){next.closeRequested=true;if(next.ready)next.window.webContents.send('office:action','close-window');}
}
let openingFiles:Promise<void>=Promise.resolve();
let queuedOpens=0;
let settings:SettingsStore;
let recovery:RecoveryStore;
let backups:RecoveryStore;
let verifyDocx:DocxVerifier;
let printPdf:PdfPrinter;
const authority = new FileAuthority(work=>withProfileWriteLock(profileRoot,work));
const rtdFeeds=new LocalFeedAuthority();
const originals = new Map<string,Uint8Array>();
// Imported PPTX/XLSX IDs derive from original positions; DOCX numbering
// and media/style definitions also need an immutable import baseline across
// edits, saves and undo. Disk identity remains the current authorized bytes.
const nativeImportBaselines = new Map<string,Uint8Array>();
const pendingFiles:string[] = [];
type EditorLaunch={request:NewDocumentRequest}|{path:string};
const pendingEditorLaunches:EditorLaunch[]=[];
let drainingEditorLaunches=false;

const runningSaves = new Set<string>();
const MAX_ORIGINAL_CACHE_BYTES = 256 * 1024 * 1024;
const cacheReservations=new Map<string,number>();
function reserveCache(key:string,growth:number):void{
  const cached=[...new Set([...originals.values(),...nativeImportBaselines.values()])].reduce((sum,bytes)=>sum+bytes.byteLength,0);
  const reserved=[...cacheReservations.entries()].reduce((sum,[id,size])=>sum+(id===key?0:size),0);
  if(cached+reserved+growth>MAX_ORIGINAL_CACHE_BYTES)throw new OfficeError('limit','Open file cache exceeds the 256 MiB budget');
  cacheReservations.set(key,growth);
}
const byteHash = (value:Uint8Array):string => createHash('sha256').update(value).digest('hex');
const localOrigin = isLocalAppUrl;
const extensions=[...DOCUMENT_EXTENSIONS];
function pruneOriginals():void{for(const token of originals.keys())if(!authority.hasToken(token))originals.delete(token);}
function trusted(event:IpcMainInvokeEvent):BrowserWindow {
  const owner=BrowserWindow.fromWebContents(event.sender),ctx=owner?windows.get(owner.id):undefined,frame=event.senderFrame;
  assertTrustedSender({windowAlive:Boolean(ctx&&!ctx.window.isDestroyed()),expectedWebContents:Boolean(ctx&&event.sender===ctx.window.webContents),mainFrame:Boolean(frame&&frame===event.sender.mainFrame),frameOrigin:frame?.origin});
  return ctx!.window;
}
function handle<T>(channel:string,run:(event:IpcMainInvokeEvent,...args:unknown[])=>Promise<T>):void {
  ipcMain.handle(channel,async(event,...args):Promise<Result<T>> => {
    try { trusted(event); assertIpcArity(channel,args); return {ok:true,value:await run(event,...args)}; }
    catch(error) { return {ok:false,error:asFailure(error)}; }
  });
}
async function openSelected(path:string,requester?:BrowserWindow):Promise<OpenFileResult|null>{
 if(requester)context(requester);if(quitRequested)throw new OfficeError('cancelled','App is closing');
 if(!applicationAcceptsPath(path,applicationKind))throw new OfficeError('unsupported','Open this format in its corresponding editor');
 if(queuedOpens>=32)throw new OfficeError('limit','Too many pending file opens');
 queuedOpens++;
 const operation=openingFiles.then(async()=>{
  if(requester)context(requester);
  const duplicate=await authority.findOpenSource(path);
  if(duplicate){
   const ctx=windows.get(duplicate.windowId);
   if(!ctx||ctx.window.isDestroyed())throw new OfficeError('conflict','Original document window is closing');
   focusWindow(ctx.window);
   const file:OpenFileResult={token:duplicate.token,documentId:duplicate.documentId,name:basename(duplicate.path),bytes:new Uint8Array(),duplicate:true};
   if(ctx.window===requester&&ctx.role==='home'&&ctx.tabs.has(duplicate.documentId))return file;
   if(ctx.role==='home'&&ctx.tabs.has(duplicate.documentId))ctx.window.webContents.send('office:file',file);
   return null;
  }
  if(requester)context(requester);
  const nativeKind=officeEditorKind(path);
  if(nativeKind&&!applicationKind&&app.isPackaged&&!settings.value().openInTabs){
   const stat=await lstat(path);
   if(!stat.isFile()||stat.isSymbolicLink())throw new OfficeError('unsafe','Only regular files can be opened');
   if(stat.size>MAX_FILE_BYTES)throw new OfficeError('limit','File exceeds the 100 MiB budget');
   if(await launchNativeEditor(nativeKind,[path]))return null;
  }
  const separate=!requester||!settings.value().openInTabs||context(requester).role==='document';
  if(!separate&&requester)return openSelectedNow(path,requester);
  if(!makeWindow)throw new OfficeError('conflict','Window service is unavailable');
  const ctx=makeWindow('document');
  try{
   const file=await openSelectedNow(path,ctx.window);ctx.initial={kind:'file',file};
   await loadWindow(ctx);return null;
  }catch(error){if(!ctx.window.isDestroyed())ctx.window.destroy();throw error;}
 });
 openingFiles=operation.then(()=>undefined,()=>undefined);
 try{return await operation;}finally{queuedOpens--;}
}
async function openSelectedNow(path:string,owner:BrowserWindow):Promise<OpenFileResult>{
 const ctx=context(owner);
 if([...windows.values()].reduce((n,w)=>n+w.ids.size,0)>=32)throw new OfficeError('limit','Too many documents');
 const reservation='open:'+randomUUID();
 try{
  const stat=await lstat(path);
  if(!stat.isFile()||stat.isSymbolicLink())throw new OfficeError('unsafe','Only regular files can be opened');
  if(!Number.isSafeInteger(stat.size)||stat.size>MAX_FILE_BYTES)throw new OfficeError('limit','File exceeds the 100 MiB budget');
  reserveCache(reservation,stat.size);
  const result=await authority.authorizeOpen(path,owner.id,randomUUID());
  if(!windows.has(owner.id)||owner.isDestroyed()){
   if(!result.duplicate)authority.revokeDocument(owner.id,result.documentId);
   throw new OfficeError('cancelled','The file window was closed');
  }
  if(result.duplicate&&authority.get(result.token,owner.id,result.documentId).identity?.sha256!==result.identity.sha256)throw new OfficeError('conflict','The already-open file changed outside EX Office');
  if(!result.duplicate){
   try{reserveCache(reservation,result.bytes.byteLength);}catch(error){authority.revokeDocument(owner.id,result.documentId);throw error;}
   ctx.ids.add(result.documentId);
   const retained=result.bytes.slice();originals.set(result.token,retained);
   if(['.pptx','.xlsx','.docx'].includes(extname(result.name).toLowerCase()))nativeImportBaselines.set(result.documentId,retained);
  }
  try{await settings.addRecent(authority.get(result.token,owner.id,result.documentId).path,result.name);}catch{/* local metadata is best effort */}
  return {token:result.token,documentId:result.documentId,name:result.name,bytes:result.bytes,duplicate:result.duplicate};
 }finally{cacheReservations.delete(reservation);}
}
function enqueueFile(path:string):void{
 const value=parseDroppedPath(path);if(!isDocumentPath(value))throw new OfficeError('unsupported','Unsupported system document extension');
 if(pendingFiles.length+pendingEditorLaunches.length>=32)throw new OfficeError('limit','Too many pending file opens');
 if(applicationKind){pendingEditorLaunches.push({path:value});void drainEditorLaunches();}else{pendingFiles.push(value);void drainPendingFiles();}
}
/** Native launchers may start an editor without the suite home.
 * All file opens still use main-owned authorization and duplicate detection. */
function enqueueCommandLine(argv:readonly string[],defaultApp:boolean,cwd:string):boolean{
 const files=commandLineFiles(argv,defaultApp,cwd);
 if(!applicationKind){for(const path of files)enqueueFile(path);return false;}
 const requested=commandLineNewDocument(argv,defaultApp,applicationKind);
 // No file or explicit new-document argument on a re-launch focuses
 // the already running editor.
 if(!files.length&&!requested&&(windows.size||pendingEditorLaunches.length)){
  const existing=[...windows.values()].find(ctx=>!ctx.window.isDestroyed());
  if(existing)focusWindow(existing.window);
  return true;
 }
 const requests:EditorLaunch[]=files.length?files.map(path=>({path})):[{request:requested??editorLaunchRequest(applicationKind)}];
 if(pendingFiles.length+pendingEditorLaunches.length+requests.length>32)throw new OfficeError('limit','Too many pending editor launches');
 pendingEditorLaunches.push(...requests);void drainEditorLaunches();return true;
}
async function drainEditorLaunches():Promise<void>{
 if(drainingEditorLaunches||!makeWindow||quitRequested)return;
 drainingEditorLaunches=true;
 try{
  while(pendingEditorLaunches.length&&!quitRequested){
   const request=pendingEditorLaunches.shift()!;
   try{
    if('path' in request)await openSelected(request.path);
    else await createDocumentWindow({kind:'new',request:request.request});
   }catch{dialog.showErrorBox(identity.name,t('openFailed'));}
  }
 }finally{drainingEditorLaunches=false;}
}
async function drainPendingFiles():Promise<void>{
 if(drainingFiles||!homeWindow?.ready||homeWindow.window.isDestroyed()||quitRequested)return;
 drainingFiles=true;
 try{
  while(pendingFiles.length&&homeWindow?.ready&&!homeWindow.window.isDestroyed()&&!quitRequested){
   const owner=homeWindow.window,path=pendingFiles.shift()!;
   try{const file=await openSelected(path,owner);if(file&&!owner.isDestroyed())owner.webContents.send('office:file',file);}
   catch{if(!owner.isDestroyed())dialog.showErrorBox(identity.name,t('openFailed'));}
  }
 }finally{drainingFiles=false;}
}
function send(action:MenuAction):void{
 const focused=BrowserWindow.getFocusedWindow(),ctx=focused?windows.get(focused.id):undefined,target=ctx??homeWindow??[...windows.values()].at(-1);
 if(target&&!target.window.isDestroyed())target.window.webContents.send('office:action',action);
}
const systemLanguages=():string[]=>app.isReady()?app.getPreferredSystemLanguages().slice(0,32):['en-US'];
const t=(key:MessageKey):string=>translate(resolveLocale(settings?.value().language??'system',systemLanguages()),key);
function installMenu():void {
  const menu:MenuItemConstructorOptions[] = [];
  if (process.platform === 'darwin') menu.push({role:'appMenu',label:identity.name});
  menu.push({label:t('menuFile'),submenu:[
    {label:t('homeNew'),accelerator:'CmdOrCtrl+N',click:()=>{
      const focused=BrowserWindow.getFocusedWindow(),ctx=focused?windows.get(focused.id):undefined;
      const kind=applicationKind??(ctx?.role==='document'?[...ctx.tabs.values()][0]?.editorKind:undefined);
      if(kind)void createDocumentWindow({kind:'new',request:editorLaunchRequest(kind)}).catch(()=>dialog.showErrorBox(identity.name,t('windowFailed')));
      else void createDocumentWindow({kind:'new',request:editorLaunchRequest('writer')}).catch(()=>dialog.showErrorBox(identity.name,t('windowFailed')));
    }},
    ...(!applicationKind||applicationKind==='writer'?[{label:t('menuNewWriter'),click:()=>send('new-writer')}]:[]),
    ...(!applicationKind||applicationKind==='sheets'?[{label:t('menuNewSheets'),click:()=>send('new-sheets')}]:[]),
    ...(!applicationKind||applicationKind==='slides'?[{label:t('menuNewSlides'),click:()=>send('new-slides')}]:[]),
    {type:'separator'},
    {label:t('menuOpen'),accelerator:'CmdOrCtrl+O',click:()=>send('open')},
    {label:t('save'),accelerator:'CmdOrCtrl+S',click:()=>send('save')},
    {label:t('menuSaveAs'),accelerator:'CmdOrCtrl+Shift+S',click:()=>send('save-as')},
    {label:t('pdfExport'),click:()=>send('export-pdf')},
    {label:t('pdfPrint'),accelerator:'CmdOrCtrl+P',click:()=>send('print')},
    {label:t('menuCloseTab'),accelerator:'CmdOrCtrl+W',click:()=>send('close-tab')},
    {type:'separator'},{label:t('settings'),accelerator:'CmdOrCtrl+,',click:()=>send('settings')},
  ]});
  menu.push({label:t('menuEdit'),submenu:[
    {label:t('undo'),accelerator:'CmdOrCtrl+Z',click:()=>send('undo')},
    {label:t('redo'),accelerator:process.platform==='darwin'?'Cmd+Shift+Z':'Ctrl+Y',click:()=>send('redo')},
    {type:'separator'},{role:'cut',label:t('menuCut')},{role:'copy',label:t('menuCopy')},{role:'paste',label:t('menuPaste')},{role:'selectAll',label:t('menuSelectAll')}
  ]});
  menu.push({label:t('menuView'),submenu:[{role:'togglefullscreen',label:t('menuFullscreen')},{role:'resetZoom',label:t('menuResetZoom')},{role:'zoomIn',label:t('menuZoomIn')},{role:'zoomOut',label:t('menuZoomOut')}]});
  Menu.setApplicationMenu(Menu.buildFromTemplate(menu));
}
/** Shared atomic commit path. DOCX output is created by a host-owned sandbox,
 * not trusted from the ordinary renderer. The existing OEX flow is unchanged.
 */
async function saveEditable(format:'oex'|'docx'|'doc'|'xlsx'|'xls'|'pptx'|'ppt',candidate:unknown,owner:BrowserWindow,compatibility=false){
  const request=format!=='oex'?parseDocxSave(candidate):parseDraftSave(candidate);
  const tab=context(owner).tabs.get(request.documentId);
  if(!tab)throw new OfficeError('invalid','Unknown document session');
  if(request.recoveryCopy&&(compatibility||!['docx','xlsx','pptx'].includes(format)||!request.sourceToken||!request.saveAs))throw new OfficeError('unsafe','Editable copy requires a new native modern-format target');
  if(runningSaves.has(request.documentId))throw new OfficeError('conflict','Save is already running');
  if(format!=='oex'&&request.revision>tab.revision)throw new OfficeError('conflict','DOCX snapshot is newer than the registered session');
  runningSaves.add(request.documentId);
  let createdTarget:string|undefined,committed=false;
  const reservation='save:'+request.documentId;
  const assertOwner=()=>{if(!ownsDocument(owner,request.documentId))throw new OfficeError('cancelled','The document window was closed');};
  try{
    assertOwner();
    let token=request.sourceToken;
    const grant=token?authority.get(token,owner.id,request.documentId):undefined;
    if(grant&&extname(grant.path).toLowerCase()!=='.'+format)throw new OfficeError('unsafe','Save format must match the source capability');
    let output=request.bytes;
    if(format!=='oex'){
      // Omitting an existing file capability cannot turn an imported file into
      // an unrestricted new-document save. The original is obtained only here.
      if(!token){
        for(const cachedToken of originals.keys()){
          let existing=false;
          try{authority.get(cachedToken,owner.id,request.documentId);existing=true;}catch{/* different document */}
          if(existing)throw new OfficeError('unsafe','Existing DOCX session requires its source capability');
        }
      }
      const original=token?originals.get(token):undefined;
      if(token&&(!original||!grant?.identity||byteHash(original)!==grant.identity.sha256))throw new OfficeError('conflict','DOCX source snapshot is unavailable or inconsistent');
      const sourceIdentity=format==='pptx'||format==='xlsx'||format==='docx';
      const semanticSource=request.recoveryCopy?undefined:sourceIdentity?nativeImportBaselines.get(request.documentId):original;
      if(sourceIdentity&&semanticSource&&!original)throw new OfficeError('unsafe','Imported Office document requires its current source capability');
      if(compatibility&&(!token||!semanticSource))throw new OfficeError('unsafe','Compatibility editing requires an authorized native source');
      output=await verifyDocx({format,compatibility,documentId:request.documentId,bytes:request.bytes,...(semanticSource?{sourceBytes:semanticSource}: {})});
      assertOwner();
    }
    if(!token||request.saveAs){
      const name=request.title.replace(/[<>:"/\\|?*\x00-\x1f]/g,'_').slice(0,160)||'Untitled';
      const baseName=name.toLowerCase().endsWith('.'+format)?name.slice(0,-format.length-1):name;
      const chosen=await dialog.showSaveDialog(owner,{defaultPath:baseName+'.'+format,filters:[{name:format==='docx'?t('docxDocument'):format==='doc'?t('docDocument'):format==='xlsx'?t('xlsxDocument'):format==='xls'?t('xlsDocument'):format==='pptx'?t('pptxDocument'):format==='ppt'?t('pptDocument'):t('draftLabel'),extensions:[format]}],properties:['showOverwriteConfirmation','createDirectory']});
      assertOwner();
      if(chosen.canceled||!chosen.filePath)return null;
      if(extname(chosen.filePath).toLowerCase()!=='.'+format)throw new OfficeError('invalid','Save destination must retain the selected file format');
      let exists=false;
      try{await lstat(chosen.filePath);exists=true;}catch(error){if((error as NodeJS.ErrnoException).code!=='ENOENT')throw error;}
      if(exists){
        const confirm=await dialog.showMessageBox(owner,{type:'warning',buttons:[t('cancel'),t('replace')],defaultId:0,cancelId:0,message:t('replaceTarget'),detail:basename(chosen.filePath)});
        assertOwner();if(confirm.response!==1)return null;
      }
      token=await authority.authorizeTarget(chosen.filePath,owner.id,request.documentId,exists,request.sourceToken);
      createdTarget=token;
    }
    assertOwner();
    const expected=byteHash(output),previous=originals.get(request.sourceToken??token),retainedByTemplate=previous&&[...nativeImportBaselines.values()].includes(previous),previousBytes=previous&&!retainedByTemplate?previous.byteLength:0;
    reserveCache(reservation,Math.max(0,output.byteLength-previousBytes));
    const result=await authority.commit(token,owner.id,request.documentId,output,{
      backup:async(previous,identity)=>{await backups.put(request.documentId,'backup:'+identity.sha256,request.revision,previous);},
      validate:async reread=>{
        // Verify exact bytes generated/reopened by the semantic worker before
        // the file service's final identity check and same-directory replace.
        if(byteHash(reread)!==expected)throw new OfficeError('invalid','Save verification failed');
      }
    });
    committed=true;if(authority.hasToken(token)){const retained=output.slice();originals.set(token,retained);if(request.recoveryCopy)nativeImportBaselines.set(request.documentId,retained);}
    if(request.sourceToken&&request.sourceToken!==token){authority.revokeToken(request.sourceToken,owner.id,request.documentId);originals.delete(request.sourceToken);}
    cacheReservations.delete(reservation);
    const warnings:string[]=[];
    try{await recovery.clearSaved(request.documentId,request.revision);}catch{warnings.push('recovery-cleanup-failed');}
    try{await settings.addRecent(authority.get(token,owner.id,request.documentId).path,result.name);}catch{warnings.push('recent-update-failed');}
    return {token,name:result.name,durability:result.durability,warnings};
  }finally{
    cacheReservations.delete(reservation);
    if(createdTarget&&!committed){try{authority.revokeToken(createdTarget,owner.id,request.documentId);}catch{/* already revoked */}}
    runningSaves.delete(request.documentId);
  }
}

async function exportPdf(candidate:unknown,owner:BrowserWindow){
  const request=parseDocxSave(candidate),tab=context(owner).tabs.get(request.documentId);
  if(!tab||request.revision>tab.revision)throw new OfficeError('conflict','PDF snapshot is not registered');
  if(runningSaves.has(request.documentId))throw new OfficeError('conflict','A document output task is already running');
  if(request.sourceToken)authority.get(request.sourceToken,owner.id,request.documentId);
  runningSaves.add(request.documentId);let target:string|undefined;
  const assertOwner=()=>{if(!ownsDocument(owner,request.documentId))throw new OfficeError('cancelled','Document window was closed');};
  try{
    const output=await printPdf({kind:'document',bytes:request.bytes,documentId:request.documentId,revision:request.revision,contentId:request.contentId},'export',owner);
    assertOwner();
    const name=request.title.replace(/[<>:"/\\|?*\x00-\x1f]/g,'_').replace(/\.(?:oex|docx?|xlsx?|pptx?)$/i,'').slice(0,160)||'Untitled';
    const chosen=await dialog.showSaveDialog(owner,{defaultPath:name+'.pdf',filters:[{name:t('pdfDocument'),extensions:['pdf']}],properties:['showOverwriteConfirmation','createDirectory']});
    assertOwner();if(chosen.canceled||!chosen.filePath)return null;
    if(extname(chosen.filePath).toLowerCase()!=='.pdf')throw new OfficeError('invalid','PDF destination must use the PDF extension');
    let exists=false;try{await lstat(chosen.filePath);exists=true;}catch(error){if((error as NodeJS.ErrnoException).code!=='ENOENT')throw error;}
    if(exists){const confirm=await dialog.showMessageBox(owner,{type:'warning',buttons:[t('cancel'),t('replace')],defaultId:0,cancelId:0,message:t('replaceTarget'),detail:basename(chosen.filePath)});assertOwner();if(confirm.response!==1)return null;}
    target=await authority.authorizeTarget(chosen.filePath,owner.id,request.documentId,exists,request.sourceToken);
    const bytes=output.bytes!,expected=byteHash(bytes);
    const result=await authority.commit(target,owner.id,request.documentId,bytes,{backup:async(previous,identity)=>{await backups.put(request.documentId,'backup:'+identity.sha256,request.revision,previous);},validate:async reread=>{if(byteHash(reread)!==expected)throw new OfficeError('invalid','PDF output verification failed');}});
    return {name:result.name,durability:result.durability,pages:output.pages,warnings:output.warnings};
  }finally{
    if(target){try{authority.revokeToken(target,owner.id,request.documentId);}catch{/* closed session */}}
    runningSaves.delete(request.documentId);
  }
}
async function printDocument(candidate:unknown,owner:BrowserWindow){
  const request=parsePrintRequest(candidate),tab=context(owner).tabs.get(request.documentId);
  if(!tab||request.revision>tab.revision)throw new OfficeError('conflict','Print snapshot is not registered');
  if(runningSaves.has(request.documentId))throw new OfficeError('conflict','A document output task is already running');
  if(request.sourceToken)authority.get(request.sourceToken,owner.id,request.documentId);
  runningSaves.add(request.documentId);
  try{
    let bytes:Uint8Array;
    if(request.kind==='pdf'){
      const original=originals.get(request.sourceToken),grant=authority.get(request.sourceToken,owner.id,request.documentId);
      if(!original||!grant.identity||byteHash(original)!==grant.identity.sha256)throw new OfficeError('conflict','Original PDF snapshot is unavailable');
      bytes=original;
    }else bytes=request.bytes;
    const result=await printPdf({kind:request.kind,bytes,documentId:request.documentId,revision:request.revision,...(request.kind==='document'?{contentId:request.contentId}:{})},'print',owner);
    return {pages:result.pages,warnings:result.warnings};
  }finally{runningSaves.delete(request.documentId);}
}

function installIpc():void {
  handle('office:export-pdf',async(event,candidate)=>exportPdf(candidate,trusted(event)));
  handle('office:print',async(event,candidate)=>printDocument(candidate,trusted(event)));
  handle('office:initialize',async(event)=>{
    const ctx=context(trusted(event)),initial=ctx.initial;ctx.initial=undefined;
    return {settings:settings.publicValue(),recovery:await recovery.list(),platform:process.platform,systemLocales:systemLanguages(),appVersion:app.getVersion(),windowRole:ctx.role,...(applicationKind?{applicationKind}:{}),...(initial?{initial}:{})};
  });
  handle('office:ready',async(event)=>{
    const ctx=context(trusted(event));ctx.ready=true;
    if(ctx.closeRequested)ctx.window.webContents.send('office:action','close-window');
    else if(ctx.role==='home')setTimeout(()=>{void drainPendingFiles();},0);
  });
  handle('office:new-window',async(_event,candidate)=>createDocumentWindow({kind:'new',request:parseNewWindow(candidate)}));
  handle('office:restore-window',async(_event,candidate)=>{const result=await recovery.load(parseRecoveryId(candidate));await createDocumentWindow({kind:'recovery',bytes:result.bytes});});
  handle('office:show-home',async()=>{await ensureHome();});
  const linkDialogs=new Set<number>();
  handle('office:open-web-link',async(event,candidate)=>{
    const owner=trusted(event),url=parseWebLink(candidate);
    if(linkDialogs.has(owner.id))throw new OfficeError('conflict','A hyperlink confirmation is already open');
    linkDialogs.add(owner.id);
    try{
      const answer=await dialog.showMessageBox(owner,{type:'question',buttons:[t('cancel'),t('sheetOpenLink')],defaultId:0,cancelId:0,message:t('sheetExternalLinkConfirm'),detail:url,noLink:true});
      if(answer.response!==1)return;
      if(trusted(event)!==owner||owner.isDestroyed())return;
      await shell.openExternal(url);
    }finally{linkDialogs.delete(owner.id);}
  });
  const rtdDialogs=new Set<number>();
  const rtdDocument=(event:IpcMainInvokeEvent,candidate:unknown)=>{id(candidate);const owner=trusted(event),ctx=context(owner);if(ctx.tabs.get(candidate)?.editorKind!=='sheets')throw new OfficeError('unsafe','RTD requires an owned spreadsheet document');return {owner,documentId:candidate};};
  handle('office:rtd-connect',async(event,candidate)=>{
    const {owner,documentId}=rtdDocument(event,candidate);
    if(rtdDialogs.has(owner.id))throw new OfficeError('conflict','A file selector is already open');
    rtdDialogs.add(owner.id);
    try{
      const choice=await dialog.showOpenDialog(owner,{properties:['openFile'],filters:[{name:'JSON',extensions:['json']}]});
      if(choice.canceled||!choice.filePaths[0])return null;
      rtdDocument(event,candidate);
      const result=await rtdFeeds.connect(owner.id,documentId,choice.filePaths[0]);
      if(!ownsDocument(owner,documentId)){rtdFeeds.release(owner.id,documentId);throw new OfficeError('cancelled','RTD document closed');}
      return result;
    }finally{rtdDialogs.delete(owner.id);}
  });
  handle('office:rtd-read',async(event,candidate)=>{const {owner,documentId}=rtdDocument(event,candidate);return rtdFeeds.read(owner.id,documentId);});
  handle('office:rtd-disconnect',async(event,candidate)=>{const {owner,documentId}=rtdDocument(event,candidate);rtdFeeds.release(owner.id,documentId);});
  handle('office:open',async(event)=>{
    const owner=trusted(event),result=await dialog.showOpenDialog(owner,{properties:['openFile'],filters:[{name:t('officeFiles'),extensions:applicationKind?extensions.filter(ext=>applicationAcceptsPath('file.'+ext,applicationKind)):extensions},{name:t('allFiles'),extensions:['*']}]});
    return result.canceled||!result.filePaths[0]?null:openSelected(result.filePaths[0],owner);
  });
  handle('office:recent',async(event,candidate)=>{id(candidate);return openSelected(settings.resolveRecent(candidate),trusted(event));});
  handle('office:drop',async(event,candidate)=>openSelected(parseDroppedPath(candidate),trusted(event)));
  handle('office:tabs',async(event,candidate)=>{
    const ctx=context(trusted(event)),next=parseTabStates(candidate);
    const count=[...windows.values()].filter(w=>w!==ctx).reduce((n,w)=>n+w.ids.size,0)+Math.max(ctx.ids.size,next.length);
    if(count>32)throw new OfficeError('limit','Too many document sessions');
    if(ctx.role==='document'&&next.length>1)throw new OfficeError('limit','Independent document window permits one document');
    if(applicationKind&&next.some(tab=>tab.editorKind&&tab.editorKind!==applicationKind))throw new OfficeError('unsupported','Document kind does not belong to this editor');
    // No renderer may claim another window's existing or pending IDs,
    // and dropping a registered document requires the release handshake.
    for(const tab of next)if([...windows.values()].some(other=>other!==ctx&&other.ids.has(tab.id)))throw new OfficeError('unsafe','Document belongs to another window');
    if([...ctx.tabs.keys()].some(id=>!next.some(t=>t.id===id)))throw new OfficeError('conflict','Release document before removing session');
    if(ctx.role==='document'&&ctx.ids.size&&next.some(t=>!ctx.ids.has(t.id)))throw new OfficeError('unsafe','Independent window document identity changed');
    ctx.tabs.clear();for(const tab of next){ctx.tabs.set(tab.id,tab);ctx.ids.add(tab.id);}
    if(ctx.role==='document'&&next[0]){
     const kind=next[0].editorKind??officeEditorKind(next[0].title);
     ctx.window.setTitle(next[0].title+' — '+officeEditorName(kind));
     ctx.editorKind=kind;applyWindowBrand(ctx);
     if(process.platform==='win32'&&app.isPackaged)ctx.window.setAppDetails({
      appId:identity.appId,appIconPath:join(__dirname,'branding',identity.brand+'.ico'),appIconIndex:0,relaunchDisplayName:identity.name,
      relaunchCommand:'"'+process.execPath+'"'
     });
    }
  });
  handle('office:save-draft',async(event,candidate)=>saveEditable('oex',candidate,trusted(event)));
  handle('office:save-docx',async(event,candidate)=>saveEditable('docx',candidate,trusted(event)));
  handle('office:save-doc',async(event,candidate)=>saveEditable('doc',candidate,trusted(event)));
  handle('office:save-xlsx',async(event,candidate)=>saveEditable('xlsx',candidate,trusted(event)));
  handle('office:save-xls',async(event,candidate)=>saveEditable('xls',candidate,trusted(event)));
  handle('office:save-pptx',async(event,candidate)=>saveEditable('pptx',candidate,trusted(event)));
  handle('office:save-ppt',async(event,candidate)=>saveEditable('ppt',candidate,trusted(event)));
  handle('office:save-compatible',async(event,candidate)=>{const {format,request}=parseCompatibilitySave(candidate);return saveEditable(format,request,trusted(event),true);});
  handle('office:save-copy',async(event,candidate)=>{
    const owner=trusted(event),tabs=context(owner).tabs,request=parsePreservedCopy(candidate);
    if(!tabs.has(request.documentId))throw new OfficeError('unsafe','Unknown document session');
    if(runningSaves.has(request.documentId))throw new OfficeError('conflict','Save is already running');
    runningSaves.add(request.documentId);
    let target:string|undefined;
    try{
    const grant=authority.get(request.sourceToken,owner.id,request.documentId);
    const bytes=originals.get(request.sourceToken);
    if(!bytes)throw new OfficeError('invalid','Original bytes are unavailable');
    const suffix=extname(grant.path),extension=suffix.slice(1);
    const chosen=await dialog.showSaveDialog(owner,{defaultPath:`${basename(grant.path,suffix)}-copy${suffix}`,filters:[{name:extension?t('originalFormat'):t('allFiles'),extensions:[extension||'*']}],properties:['showOverwriteConfirmation','createDirectory']});
    if(chosen.canceled||!chosen.filePath)return null;
    if(extname(chosen.filePath).toLowerCase()!==extname(grant.path).toLowerCase())throw new OfficeError('invalid','A preserved copy must retain its source extension');
    let exists=false;try{await lstat(chosen.filePath);exists=true;}catch(error){if((error as NodeJS.ErrnoException).code!=='ENOENT')throw error;}
    if(exists){const confirmation=await dialog.showMessageBox(owner,{type:'warning',buttons:[t('cancel'),t('replace')],defaultId:0,cancelId:0,message:t('replaceTarget'),detail:basename(chosen.filePath)});if(confirmation.response!==1)return null;}
    target=await authority.authorizeTarget(chosen.filePath,owner.id,request.documentId,exists,request.sourceToken);
    const expected=byteHash(bytes);
    const result=await authority.commit(target,owner.id,request.documentId,bytes,{backup:async(previous,identity)=>{await backups.put(request.documentId as string,`backup:${identity.sha256}`,0,previous);},validate:async reread=>{if(byteHash(reread)!==expected)throw new OfficeError('invalid','Preserved copy verification failed');}});
    return {name:result.name,durability:result.durability,warnings:[] as string[]};
    }finally{if(target){try{authority.revokeToken(target,owner.id,request.documentId);}catch{/* already revoked on close */}}runningSaves.delete(request.documentId);}
  });
  handle('office:confirm-close',async(event,candidate)=>{
    id(candidate);const owner=trusted(event),ctx=context(owner),tab=ctx.tabs.get(candidate);
    if(!ctx.ids.has(candidate))throw new OfficeError('unsafe','Unknown document session');
    if(runningSaves.has(candidate))return 'cancel' as const;
    if(!tab||!tab.dirty)return 'close' as const;
    const choice=await dialog.showMessageBox(owner,{type:'question',buttons:[t('save'),t('discardChanges'),t('cancel')],defaultId:0,cancelId:2,message:t('saveBeforeClose'),detail:tab.title});
    return (['save','discard','cancel'] as const)[choice.response]??'cancel';
  });
  handle('office:release',async(event,candidate,discard)=>{
    const owner=trusted(event),ctx=context(owner),release=parseRelease(candidate,discard),doc=release.documentId;
    if(!ctx.ids.has(doc))throw new OfficeError('unsafe','Unknown document session');
    if(runningSaves.has(doc))throw new OfficeError('conflict','Save is running');
    if(release.discard)await recovery.clearSaved(doc,Number.MAX_SAFE_INTEGER);
    rtdFeeds.release(owner.id,doc);authority.revokeDocument(owner.id,doc);ctx.tabs.delete(doc);ctx.ids.delete(doc);nativeImportBaselines.delete(doc);pruneOriginals();
  });
  handle('office:finish-close',async(event)=>{
    const ctx=context(trusted(event));if(ctx.ids.size||ctx.tabs.size)throw new OfficeError('conflict','Document sessions remain open');
    ctx.allowClose=true;ctx.window.close();
  });
  handle('office:cancel-window-close',async(event)=>{context(trusted(event)).closeRequested=false;quitRequested=false;});
  handle('office:settings',async(event,candidate)=>{
    const owner=trusted(event),patch=parseSettingsPatch(candidate);await settings.update(patch);nativeTheme.themeSource=settings.value().theme;installMenu();
    const value=settings.publicValue();for(const ctx of windows.values())if(ctx.window!==owner&&ctx.ready&&!ctx.window.isDestroyed())ctx.window.webContents.send('office:settings-changed',value);
    return value;
  });
  handle('office:recover',async(_event,candidate)=>{return recovery.load(parseRecoveryId(candidate));});
  handle('office:discard-recovery',async(_event,candidate)=>{await recovery.discard(parseRecoveryId(candidate));});
  handle('office:checkpoint',async(event,candidate)=>{
    const r=parseCheckpoint(candidate);
    if(!ownsDocument(trusted(event),r.documentId))throw new OfficeError('invalid','Unknown checkpoint session');
    await recovery.put(r.documentId,r.contentId,r.revision,r.bytes);
  });
}
app.on('open-file',(event,path)=>{
 event.preventDefault();
 try{enqueueFile(path);if(!applicationKind&&!homeWindow&&makeWindow)void ensureHome(false).catch(()=>dialog.showErrorBox(identity.name,t('windowFailed')));}
 catch{dialog.showErrorBox(identity.name,t('openFailed'));}
});
app.on('second-instance',(_event,argv,cwd)=>{
 try{if(enqueueCommandLine(argv,Boolean(process.defaultApp),cwd))return;}
 catch{dialog.showErrorBox(identity.name,t('openFailed'));return;}
 if(!applicationKind&&!homeWindow&&makeWindow)void ensureHome(false).catch(()=>dialog.showErrorBox(identity.name,t('windowFailed')));
 else if(!pendingFiles.length&&homeWindow)focusWindow(homeWindow.window);
});
app.on('before-quit',event=>{if(windows.size){event.preventDefault();quitRequested=true;continueQuit();}});
app.on('window-all-closed',()=>{if(process.platform!=='darwin'||quitRequested){quitRequested=false;app.quit();}});
if(ownsProfile)app.whenReady().then(async()=>{
  await mkdir(app.getPath('userData'),{recursive:true,mode:0o700});
  const standaloneLaunch=enqueueCommandLine(process.argv,Boolean(process.defaultApp),process.cwd());
  settings=new SettingsStore(app.getPath('userData'));await settings.load();
  recovery=new RecoveryStore(join(app.getPath('userData'),'recovery'));
  backups=new RecoveryStore(join(app.getPath('userData'),'backups'));
  await recovery.cleanupStaging();await backups.cleanupStaging();
  nativeTheme.themeSource=settings.value().theme;
  const bundle=resolve(__dirname,'../ui');
  const resources=await loadLocalResources(bundle,['index.html','renderer.js','format-worker.js','sheets-recalc-worker.js','sheets-formula-preview-worker.js','sheets-formula-audit-worker.js','styles.css','pdf-engine.js','pdf.worker.mjs','fonts.css','office-ex.png','doc-ex.png','xls-ex.png','ppt-ex.png']);
  protocol.handle('office-ex',request=>{
    const url=new URL(request.url);const resource=resources.get(url.pathname==='/'?'/index.html':url.pathname);
    if(!localOrigin(url)||!resource||request.method!=='GET'||url.search||url.hash)return new Response('',{status:404});
    return new Response(resource.data.slice().buffer,{headers:{'Content-Type':resource.type,'Content-Security-Policy':CSP,'X-Content-Type-Options':'nosniff','Cross-Origin-Resource-Policy':'same-origin'}});
  });
  session.defaultSession.setPermissionRequestHandler((_wc,_permission,callback)=>callback(false));
  session.defaultSession.setPermissionCheckHandler(()=>false);
  session.defaultSession.webRequest.onBeforeRequest((details,callback)=>{
    callback({cancel:!findLocalResource(resources,details.url)});
  });
  verifyDocx=await createDocxVerifier(bundle,join(__dirname,'docx-verifier-preload.cjs'));
  printPdf=await createPdfPrinter(bundle,join(__dirname,'pdf-printer-preload.cjs'));
  const appIconPath=join(__dirname,'branding',identity.brand+'-512.png'),appIcon=nativeImage.createFromPath(appIconPath);
  if(appIcon.isEmpty())throw new OfficeError('invalid','Missing packaged EX Office icon');
  const componentIcons={writer:nativeImage.createFromPath(join(__dirname,'branding',OFFICE_EDITOR_BRANDS.writer+'-512.png')),sheets:nativeImage.createFromPath(join(__dirname,'branding',OFFICE_EDITOR_BRANDS.sheets+'-512.png')),slides:nativeImage.createFromPath(join(__dirname,'branding',OFFICE_EDITOR_BRANDS.slides+'-512.png'))};
  if(Object.values(componentIcons).some(icon=>icon.isEmpty()))throw new OfficeError('invalid','Missing packaged EX Office component icon');
  applyWindowBrand=ctx=>{
   if(ctx.window.isDestroyed())return;
   // Dock and taskbar represent the actual application, never its focused document.
   if(process.platform!=='darwin')ctx.window.setIcon(appIcon);
  };
  // Packaged macOS apps must use their native bundle icon, not a runtime UI PNG.
  if(process.platform==='darwin'&&!app.isPackaged)app.dock?.setIcon(appIcon);
  app.setAboutPanelOptions({applicationName:identity.name,applicationVersion:app.getVersion(),version:app.getVersion(),copyright:'EX Office contributors · MIT',iconPath:appIconPath});
  installIpc();installMenu();
  makeWindow=(role:AppWindow['role']):AppWindow=>{
    if(windows.size>=33||quitRequested)throw new OfficeError('limit','Too many application windows or app is closing');
    const window=new BrowserWindow({width:1280,height:840,minWidth:880,minHeight:600,show:false,title:identity.name,icon:appIcon,backgroundColor:'#f7f8fa',...(process.platform==='darwin'?{titleBarStyle:'hidden' as const,trafficLightPosition:{x:14,y:18}}:{}),webPreferences:{preload:join(__dirname,'preload.cjs'),sandbox:true,contextIsolation:true,nodeIntegration:false,nodeIntegrationInWorker:false,nodeIntegrationInSubFrames:false,webSecurity:true,webviewTag:false,spellcheck:false,devTools:!app.isPackaged}});
    const ctx:AppWindow={window,role,tabs:new Map(),ids:new Set(),allowClose:false,closeRequested:false,ready:false};
    windows.set(window.id,ctx);
    window.on('focus',()=>applyWindowBrand(ctx));
    window.webContents.setWindowOpenHandler(()=>({action:'deny'}));
    window.webContents.on('will-navigate',event=>event.preventDefault());
    window.webContents.on('will-attach-webview',event=>event.preventDefault());
    window.on('close',event=>{
      if(!ctx.allowClose){event.preventDefault();if(!ctx.closeRequested){ctx.closeRequested=true;if(ctx.ready)window.webContents.send('office:action','close-window');}}
    });
    const currentId=window.id;
    window.on('closed',()=>{
      rtdFeeds.releaseWindow(currentId);authority.revokeWindow(currentId);for(const id of ctx.ids)nativeImportBaselines.delete(id);
      ctx.ids.clear();ctx.tabs.clear();ctx.initial=undefined;windows.delete(currentId);pruneOriginals();
      if(homeWindow===ctx)homeWindow=undefined;
      if(quitRequested)setTimeout(continueQuit,0);
    });
    window.once('ready-to-show',()=>{if(!window.isDestroyed())window.show();});
    return ctx;
  };
  if(!applicationKind&&(!standaloneLaunch||pendingFiles.length))await ensureHome(false);
  await drainEditorLaunches();
  app.on('activate',()=>{if(!quitRequested){const editor=[...windows.values()].find(w=>w.role==='document'&&!w.window.isDestroyed());if(editor&&!homeWindow)focusWindow(editor.window);else if(applicationKind&&!homeWindow)void createDocumentWindow({kind:'new',request:editorLaunchRequest(applicationKind)});else void ensureHome();}});
}).catch(error=>{console.error(error instanceof OfficeError?error.code:'startup-failed');app.exit(1);});
