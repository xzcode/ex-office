import {verifySheetsScrollHeaders} from './sheets-scroll-check.mjs';
// SPDX-License-Identifier: MIT
/** Install and remove our own trusted native installer on a disposable CI host.
 * Linux DEB is a system install: never run this on an ordinary workstation. */
import assert from 'node:assert/strict';
import {execFileSync,spawnSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {createReadStream} from 'node:fs';
import {lstat,mkdir,mkdtemp,readFile,readlink,realpath,rm,stat,writeFile} from 'node:fs/promises';
import {basename,dirname,join,resolve} from 'node:path';
import {tmpdir} from 'node:os';
import {_electron as electron} from 'playwright-core';
import {fileTypes,desktopEntry,mimePackage,progId,documentBrand,windowsDocumentExecutable,windowsCapabilities,applicationName,registeredApplicationName} from './file-associations.mjs';
import {editorLaunchers,editorExecutable,linuxEditorEntry,linuxEditorFile} from './editor-launchers.mjs';
import {verifyNativeMainProcess} from './native-process-evidence.mjs';
import {verifyEditorBranding} from './editor-branding-check.mjs';

assert.equal(process.env.GITHUB_ACTIONS,'true','Installer smoke is restricted to disposable Actions runners');
assert.equal(process.env.OFFICE_EX_INSTALL_TEST,'1','Explicit installer-test opt-in is required');
const manifestPath=resolve(process.argv[2]??'');
assert(process.argv[2]?.endsWith('.manifest.json'),'Pass the generated manifest');
const manifest=JSON.parse(await readFile(manifestPath,'utf8')),prefix=manifestPath.slice(0,-'.manifest.json'.length);
assert(manifest.schema===1&&manifest.channel==='development-preview'&&!manifest.formalRelease&&manifest.sourceClean&&manifest.sourceRevision===process.env.GITHUB_SHA,'Expected a clean source-correlated development preview');
assert(manifest.platform===process.platform&&manifest.arch===process.arch,'Installer platform mismatch');
assert(/^EX-Office-\d+\.\d+\.\d+-dev\.\d+-[a-z0-9]+-[a-z0-9]+$/.test(basename(prefix)),'Unexpected installer name');
const platform=process.platform,installer=prefix+(platform==='linux'?'.deb':platform==='darwin'?'.dmg':'-setup.exe');
const hash=async path=>{const h=createHash('sha256');for await(const b of createReadStream(path))h.update(b);return h.digest('hex');};
const sums=await readFile(prefix+'.SHA256SUMS','utf8'),sha=await hash(installer),manifestSha=await hash(manifestPath);
assert(sums.split(/\r?\n/).includes(sha+'  '+basename(installer))&&sums.split(/\r?\n/).includes(manifestSha+'  '+basename(manifestPath)),'Installer or manifest checksum mismatch');
const work=await mkdtemp(join(tmpdir(),'office-ex-installer-ci-')),profile=join(work,'profile'),mount=join(work,'mounted');
const checks=[],report={scope:'Disposable CI native installer installation, manifest verification, actual launch and removal; not publisher trust or reference Office acceptance.',sourceRevision:manifest.sourceRevision,platform,arch:process.arch,version:manifest.version,installer:basename(installer),sha256:sha,checks,startedAt:new Date().toISOString()};
const run=(program,args,options={})=>execFileSync(program,args,{stdio:'inherit',timeout:180000,...options});
const exists=async path=>{try{await lstat(path);return true;}catch(error){if(error.code==='ENOENT')return false;throw error;}};
let app,installed,attempted=false,mounted=false;
const editorApps=new Map();
const installRoot=()=>platform==='darwin'?dirname(installed):installed;
const editorPath=editor=>join(installRoot(),...editorExecutable(editor,platform).split('/'));
const regQuery=(key,name)=>{const result=spawnSync('reg.exe',['query','HKCU\\'+key,...(name===undefined?['/ve']:['/v',name])],{encoding:'utf8',windowsHide:true});return result.status===0?result.stdout.trim():null;};
const winDefaultSnapshot=()=>JSON.parse(execFileSync('pwsh',['-NoProfile','-NonInteractive','-Command',[
 '$ErrorActionPreference="Stop";',
 'function Read-RegValue($Path,$Name) { $k=Get-Item -LiteralPath $Path -ErrorAction SilentlyContinue; if ($null -eq $k) { return $null }; return $k.GetValue($Name,$null,[Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames) };',
 '$types=$env:OEX_TEST_FILE_TYPES | ConvertFrom-Json;',
 '$result=@(foreach ($ext in $types) { $class="Registry::HKEY_CURRENT_USER\\Software\\Classes\\."+$ext; $choice="Registry::HKEY_CURRENT_USER\\Software\\Microsoft\\Windows\\CurrentVersion\\Explorer\\FileExts\\."+$ext+"\\UserChoice"; [ordered]@{ext=$ext;default=(Read-RegValue $class "");choice=(Read-RegValue $choice "ProgId");hash=(Read-RegValue $choice "Hash")} });',
 'ConvertTo-Json -InputObject $result -Compress -Depth 4'
].join(' ')],{encoding:'utf8',env:{...process.env,OEX_TEST_FILE_TYPES:JSON.stringify(fileTypes.map(f=>f.extension))}}));
const priorDefaults=platform==='win32'?winDefaultSnapshot():undefined;
async function verifyAssociations(){
 if(platform==='linux'){
  assert.equal(await readFile('/usr/share/applications/office-ex-preview.desktop','utf8'),desktopEntry());
  assert.equal(await readFile('/usr/share/mime/packages/office-ex-preview.xml','utf8'),mimePackage());
  for(const editor of editorLaunchers)assert.equal(await readFile('/usr/share/applications/'+linuxEditorFile(editor),'utf8'),linuxEditorEntry(editor));
 }else if(platform==='darwin'){
  const plist=JSON.parse(execFileSync('/usr/bin/plutil',['-convert','json','-o','-',join(installed,'Contents','Info.plist')],{encoding:'utf8'}));
  assert.equal(plist.CFBundleDocumentTypes.length,fileTypes.length);
  for(const f of fileTypes){
   const type=plist.CFBundleDocumentTypes.find(v=>v.LSItemContentTypes.includes(f.uti));
   assert(type&&type.CFBundleTypeRole===f.role&&type.CFBundleTypeExtensions.includes(f.extension)&&type.LSHandlerRank===(f.extension==='oex'?'Owner':'Alternate')&&type.CFBundleTypeIconFile===documentBrand(f.extension)+'.icns',f.extension);
  }
  assert(plist.UTExportedTypeDeclarations.some(v=>v.UTTypeIdentifier==='com.officex.preview.draft'));
  for(const editor of editorLaunchers){
   const bundle=join(dirname(installed),editor.name+'.app');
   const info=JSON.parse(execFileSync('/usr/bin/plutil',['-convert','json','-o','-',join(bundle,'Contents','Info.plist')],{encoding:'utf8'}));
   assert.equal(info.CFBundleIdentifier,editor.appId);assert.equal(info.CFBundleExecutable,editor.name);assert.equal(info.CFBundleName,editor.name);assert.equal(info.CFBundleDisplayName,editor.name);assert.equal(info.CFBundleIconFile,editor.brandKey+'.icns');
   assert.notEqual(info.LSUIElement,true);assert.deepEqual(info.CFBundleDocumentTypes.flatMap(t=>t.CFBundleTypeExtensions),editor.extensions);
   run('codesign',['--verify','--deep','--strict',bundle]);
  }
 }else{
  const exe=join(installed,'EX Office.exe');
  assert.ok(regQuery('Software\\RegisteredApplications',registeredApplicationName)?.includes(windowsCapabilities));
  for(const f of fileTypes){
   assert.ok(regQuery('Software\\Classes\\.'+f.extension+'\\OpenWithProgids',progId(f.extension)),f.extension);
   assert.ok(regQuery(windowsCapabilities+'\\FileAssociations','.'+f.extension)?.includes(progId(f.extension)),f.extension);
   assert.ok(regQuery('Software\\Classes\\'+progId(f.extension)+'\\shell\\open\\command')?.includes('"'+join(installed,windowsDocumentExecutable(f.extension))+'" "%1"'),f.extension);
   const icon=regQuery('Software\\Classes\\'+progId(f.extension)+'\\DefaultIcon');
   assert(icon?.includes(documentBrand(f.extension)==='office-ex'?'EX Office.exe,0':documentBrand(f.extension)+'.ico,0'),f.extension+' icon');
  }
  for(const editor of editorLaunchers){
   const key='Software\\Classes\\Applications\\'+editorExecutable(editor,'win32');
   assert.ok(regQuery(key,'FriendlyAppName')?.endsWith(editor.name),editor.name+' FriendlyAppName');
   assert.ok(regQuery(key+'\\shell\\open\\command')?.includes('"'+editorPath(editor)+'" "%1"'));
   for(const ext of editor.extensions)assert.notEqual(regQuery(key+'\\SupportedTypes','.'+ext),null);
  }
  assert.deepEqual(winDefaultSnapshot(),priorDefaults,'Installer changed user default associations');
  const shortcuts=JSON.parse(execFileSync('pwsh',['-NoProfile','-NonInteractive','-Command',
   '$ErrorActionPreference="Stop"; $ws=New-Object -ComObject WScript.Shell; $root=[Environment]::GetFolderPath("Programs"); $names=$env:OEX_EDITOR_NAMES | ConvertFrom-Json; $result=@(foreach($name in $names){$s=$ws.CreateShortcut((Join-Path $root ($name+".lnk"))); [ordered]@{name=$name;target=$s.TargetPath;arguments=$s.Arguments;icon=$s.IconLocation}}); ConvertTo-Json -InputObject $result -Compress'
  ],{encoding:'utf8',env:{...process.env,OEX_EDITOR_NAMES:JSON.stringify(editorLaunchers.map(e=>e.name))}}));
  // The shell expands 8.3 path aliases. Compare real file identity rather
  // than text spelling, while still requiring the exact installed target.
  const sameFile=async(a,b)=>{const [x,y]=await Promise.all([realpath(a),realpath(b)]);if(x.toLowerCase()===y.toLowerCase())return true;const [sa,sb]=await Promise.all([stat(a,{bigint:true}),stat(b,{bigint:true})]);return sa.ino!==0n&&sa.ino===sb.ino&&sa.dev===sb.dev;};
  for(const editor of editorLaunchers){
   const shortcut=shortcuts.find(s=>s.name===editor.name);assert(shortcut&&await sameFile(shortcut.target,editorPath(editor)),editor.name+' shortcut target');
   assert.equal(shortcut.arguments,'');
   const icon=shortcut.icon.replace(/,0$/,'').replace(/^"|"$/g,'');
   assert(await sameFile(icon,join(installed,'resources','app','dist','desktop','branding',editor.brandKey+'.ico')),editor.name+' shortcut icon');
  }
 }
 record('Native installer advertises all eight supported document types without forcing a default application');
}
const record=name=>{checks.push(name);console.log('PASS '+name);};
async function verifyFiles(root){
 for(const entry of manifest.files){
  assert(typeof entry.path==='string'&&!entry.path.includes('\\')&&entry.path.split('/').every(p=>p&&p!=='.'&&p!=='..'),'Invalid manifest path');
  const path=join(root,...entry.path.split('/')),info=await lstat(path);
  if(entry.symlink!==undefined){assert(info.isSymbolicLink());assert.equal(await readlink(path),entry.symlink);}
  else {assert(info.isFile());assert.equal(info.size,entry.bytes,entry.path);assert.equal(await hash(path),entry.sha256,entry.path);}
 }
}
async function uninstall(){
 if(!attempted)return;
 if(platform==='linux'){
  run('sudo',['dpkg','--purge','office-ex-preview']);for(const editor of editorLaunchers)assert(!await exists('/usr/share/applications/'+linuxEditorFile(editor)));assert(!await exists(installed),'DEB installation directory remains');assert(!await exists('/usr/share/applications/office-ex-preview.desktop')&&!await exists('/usr/share/mime/packages/office-ex-preview.xml'),'Association registration remains');
 }else if(platform==='win32'){
  const executable=join(installed,'unins000.exe');assert(await exists(executable),'Missing installed uninstaller');
  run(executable,['/VERYSILENT','/SUPPRESSMSGBOXES','/NORESTART']);
  const until=Date.now()+20000;while(await exists(installed)&&Date.now()<until)await new Promise(r=>setTimeout(r,200));
  assert(!await exists(installed),'Windows installation directory remains');
  for(const f of fileTypes){assert.equal(regQuery('Software\\Classes\\.'+f.extension+'\\OpenWithProgids',progId(f.extension)),null);assert.equal(regQuery('Software\\Classes\\'+progId(f.extension)+'\\shell\\open\\command'),null);}
  assert.equal(regQuery('Software\\RegisteredApplications',registeredApplicationName),null);assert.deepEqual(winDefaultSnapshot(),priorDefaults);
  const programs=execFileSync('pwsh',['-NoProfile','-Command','[Environment]::GetFolderPath("Programs")'],{encoding:'utf8'}).trim();
  for(const editor of editorLaunchers)assert(!await exists(join(programs,editor.name+'.lnk')));
 }else{
  await rm(installed,{recursive:true,force:true,maxRetries:8,retryDelay:200});for(const editor of editorLaunchers)await rm(join(dirname(installed),editor.name+'.app'),{recursive:true,force:true});assert(!await exists(installed));
 }
 attempted=false;record('Native uninstall / removal completes');
}
try{
 if(platform==='linux'){
  installed='/opt/office-ex-preview';
  assert(!await exists(installed),'Refusing to replace an existing installation');
  const existing=spawnSync('dpkg-query',['-W','-f=${db:Status-Status}','office-ex-preview'],{encoding:'utf8'});
  assert(existing.status!==0||existing.stdout.trim()!=='installed','Existing DEB installation');
  assert.equal(execFileSync('dpkg-deb',['-f',installer,'Package'],{encoding:'utf8'}).trim(),'office-ex-preview');
  attempted=true;run('sudo',['dpkg','-i',installer]);
  const helper=await lstat(join(installed,'chrome-sandbox'));assert.equal(helper.uid,0);assert.equal(helper.mode&0o7777,0o4755);
 }else if(platform==='win32'){
  installed=join(work,'Office EX Preview');
  assert(!await exists(installed));attempted=true;
  run(installer,['/VERYSILENT','/SUPPRESSMSGBOXES','/NORESTART','/SP-','/CURRENTUSER','/DIR='+installed]);
 }else{
  await mkdir(mount);run('hdiutil',['attach','-readonly','-nobrowse','-mountpoint',mount,installer]);mounted=true;
  installed=join(work,'Applications','EX Office.app');await mkdir(dirname(installed),{recursive:true});
  attempted=true;run('ditto',[join(mount,'EX Office.app'),installed]);run('codesign',['--verify','--deep','--strict',installed]);
  for(const editor of editorLaunchers){
   const path=join(dirname(installed),editor.name+'.app');run('ditto',[join(mount,editor.name+'.app'),path]);run('codesign',['--verify','--deep','--strict',path]);
   assert.equal(await hash(join(path,'Contents','Resources',editor.brandKey+'.icns')),await hash(join(installed,'Contents','Resources',editor.brandKey+'.icns')));
  }
  run('hdiutil',['detach',mount]);mounted=false;
 }
 record('Native installer creates a fresh installation');
 assert.deepEqual(manifest.fileAssociations,fileTypes.map(f=>f.extension));await verifyAssociations();
 await verifyFiles(installRoot());record('Installed application files match the source-correlated content manifest');
 if(platform==='linux'){
  const desktop=await readFile('/usr/share/applications/office-ex-preview.desktop','utf8');assert.match(desktop,/^Icon=office-ex-preview$/m);
  for(const size of [16,24,32,48,64,128,256,512]){
   const icon='/usr/share/icons/hicolor/'+size+'x'+size+'/apps/office-ex-preview.png';
   assert.equal(await hash(icon),await hash(join(installed,'resources','app','dist','desktop','branding','office-ex-'+size+'.png')));
   for(const editor of editorLaunchers)assert.equal(await hash('/usr/share/icons/hicolor/'+size+'x'+size+'/apps/'+editor.slug+'-preview.png'),await hash(join(installed,'resources','app','dist','desktop','branding',editor.brandKey+'-'+size+'.png')));
  }
 }else if(platform==='darwin'){
  const plist=execFileSync('/usr/libexec/PlistBuddy',['-c','Print :CFBundleIconFile',join(installed,'Contents','Info.plist')],{encoding:'utf8'}).trim();assert.equal(plist,'office-ex.icns');
  assert.equal(await hash(join(installed,'Contents','Resources','office-ex.icns')),await hash(join(installed,'Contents','Resources','app','dist','desktop','branding','office-ex.icns')));
 }

 await mkdir(profile);const env={...process.env,OFFICE_EX_PROFILE_DIR:profile};delete env.ELECTRON_RUN_AS_NODE;
 const start=performance.now();
 app=await electron.launch({executablePath:join(installRoot(),...manifest.executable.split('/')),chromiumSandbox:true,env,timeout:30000});
 const page=await app.firstWindow();await page.waitForSelector('body[data-ready=true]',{timeout:30000});
 report.startupMs=performance.now()-start;
 const runtime=await app.evaluate(({app,BrowserWindow})=>{const prefs=BrowserWindow.getAllWindows()[0].webContents.getLastWebPreferences();return {packaged:app.isPackaged,version:app.getVersion(),sandbox:prefs.sandbox,contextIsolation:prefs.contextIsolation,nodeIntegration:prefs.nodeIntegration,webSecurity:prefs.webSecurity,noSandbox:app.commandLine.hasSwitch('no-sandbox')||app.commandLine.hasSwitch('disable-setuid-sandbox')};});
 assert.deepEqual(runtime,{packaged:true,version:manifest.version,sandbox:true,contextIsolation:true,nodeIntegration:false,webSecurity:true,noSandbox:false});report.runtime=runtime;
 await page.locator('#settings').click();await page.locator('#language').selectOption('en-US');await page.locator('#settings-dialog button[value=close]').click();
 await page.waitForFunction(()=>{const icon=document.querySelector('.brand-icon');return icon?.complete&&icon.naturalWidth===128;});assert.equal(await page.locator('#product-version').textContent(),manifest.version);record('Installed product identity and icon assets verified');
 // Keep all three editors and the suite alive concurrently. Native
 // executable names, profiles and PIDs are independently checked.
 const suite=await app.evaluate(({app})=>({pid:process.pid,execPath:process.execPath,name:app.getName(),path:app.getPath('userData'),session:app.getPath('sessionData')}));
 assert.equal(suite.name,'EX Office');assert.equal(suite.path,profile);assert.equal(suite.session,suite.path);
 const suiteProcess=await verifyNativeMainProcess(suite,app.process().pid,join(installRoot(),...manifest.executable.split('/')));
 const pids=new Set([suite.pid]),profiles=new Set([suite.path]);
 const nativeProcesses=[{name:suite.name,profile:'suite',...suiteProcess}];
 for(const editor of editorLaunchers){
  const editorApp=await electron.launch({executablePath:editorPath(editor),chromiumSandbox:true,env,timeout:30000});
  editorApps.set(editor.kind,editorApp);
  const child=await editorApp.firstWindow();await child.waitForSelector('body[data-ready=true]');
  await child.waitForFunction(kind=>document.documentElement.dataset.editorIdentity===kind,editor.kind);
  assert.equal(await child.locator('html').getAttribute('data-window-role'),'document');
  assert.ok((await child.title()).endsWith(' — '+editor.name));
  await child.waitForFunction(brand=>{const img=document.querySelector('#home .brand-icon');return img?.complete&&img.naturalWidth===128&&img.getAttribute('src')==='./'+brand+'.png';},editor.brandKey);
  const native=await editorApp.evaluate(({app,BrowserWindow})=>{const p=BrowserWindow.getAllWindows()[0].webContents.getLastWebPreferences();return {pid:process.pid,execPath:process.execPath,name:app.getName(),path:app.getPath('userData'),session:app.getPath('sessionData'),sandbox:p.sandbox,contextIsolation:p.contextIsolation,nodeIntegration:p.nodeIntegration,webSecurity:p.webSecurity};});
  await verifyEditorBranding(child,editor,manifest.version);
  assert.equal(native.name,editor.name);assert.equal(native.path,join(profile,'editors',editor.kind));assert.equal(native.path,native.session);
  const nativeProcess=await verifyNativeMainProcess(native,editorApp.process().pid,editorPath(editor));
  assert(!pids.has(native.pid)&&!profiles.has(native.path),'Editors must not share main processes or profiles');pids.add(native.pid);profiles.add(native.path);
  nativeProcesses.push({name:native.name,profile:editor.kind,...nativeProcess});
  assert(native.sandbox&&native.contextIsolation&&!native.nodeIntegration&&native.webSecurity);
 }
 assert.equal(pids.size,4);assert.equal(profiles.size,4);
 // Re-read all four sessions simultaneously before continuing, not merely four
 // distinct PIDs obtained at different times.
 const livePids=await Promise.all([app,...editorApps.values()].map(instance=>instance.evaluate(()=>process.pid)));
 assert.deepEqual(livePids,nativeProcesses.map(p=>p.pid));
 report.nativeProcesses=nativeProcesses;console.log('Verified main processes '+JSON.stringify(nativeProcesses));
 record('Suite and all three installed editors run concurrently as independent native processes and profiles');
 record('Standalone editor titlebar and About branding match native product identities');
 const sheets=editorApps.get('sheets'),sheetEditor=editorLaunchers.find(e=>e.kind==='sheets');
 const created=sheets.waitForEvent('window',{timeout:30000});await page.locator('#new-xlsx').click();const document=await created;
 await document.waitForSelector('#sheets-scroll [role=gridcell]');assert.equal(await document.locator('html').getAttribute('data-window-role'),'document');assert.equal(await page.locator('.tab').count(),0);
 record('Installed executable launches with sandbox and opens an editable native worksheet');
 record('Suite default native launch opens the separate editor process');
 await verifySheetsScrollHeaders(document);record('Independent Sheets headers stay fixed before and after scroll repaint');
 const fixture=join(work,'Native association test.xlsx');
 await document.locator('#sheets-formula').fill('42');await document.locator('#sheets-formula').press('Enter');
 await sheets.evaluate(({dialog},path)=>{dialog.showSaveDialog=async()=>({canceled:false,filePath:path});dialog.showMessageBox=async()=>({response:1,checkboxChecked:false});},fixture);
 await document.locator('#save').click();await document.waitForFunction(name=>document.title.startsWith(name),basename(fixture));
 const closed=document.waitForEvent('close',{timeout:30000});await document.locator('.tab-close').click();await closed;
 const opening=sheets.waitForEvent('window',{timeout:30000});
 // Invoke the actual registered independent Sheets handler. Never force
 // the OS default. A secondary process must exit after forwarding to Sheets.
 if(platform==='linux')run('gio',['launch','/usr/share/applications/'+linuxEditorFile(sheetEditor),fixture],{env,timeout:30000});
 else run(editorPath(sheetEditor),[fixture],{env,timeout:30000});
 const reopened=await opening;await reopened.waitForSelector('#sheets-scroll [role=gridcell]');await reopened.waitForFunction(()=>document.querySelector('[data-address=A1]')?.textContent==='42');
 assert.equal(await reopened.locator('html').getAttribute('data-window-role'),'document');assert.equal(await page.locator('.tab').count(),0);
 record('Installed handler accepts a real filename with spaces into a separate window and reopens the saved value');
 const windowCount=sheets.windows().length;
 if(platform==='linux')run('gio',['launch','/usr/share/applications/'+linuxEditorFile(sheetEditor),fixture],{env,timeout:30000});
 else run(editorPath(sheetEditor),[fixture],{env,timeout:30000});
 await new Promise(r=>setTimeout(r,500));assert.equal(sheets.windows().length,windowCount);
 const writer=editorApps.get('writer');await writer.evaluate(({dialog})=>{dialog.showMessageBox=async()=>({response:1,checkboxChecked:false});});await writer.close();editorApps.delete('writer');
 const survivors=await Promise.all([app,sheets,editorApps.get('slides')].map(instance=>instance.evaluate(({app})=>({name:app.getName(),pid:process.pid}))));
 assert.deepEqual(survivors,nativeProcesses.filter(p=>p.name!=='EX DOC').map(({name,pid})=>({name,pid})));
 record('Second launch reuses only its own editor; closing Writer leaves Sheets, Slides and suite running');
 for(const [kind,child] of editorApps){await child.evaluate(({dialog})=>{dialog.showMessageBox=async()=>({response:1,checkboxChecked:false});});await child.close();editorApps.delete(kind);}
 await app.evaluate(({dialog})=>{dialog.showMessageBox=async()=>({response:1,checkboxChecked:false});});
 let timer;try{await Promise.race([app.close(),new Promise((_,reject)=>{timer=setTimeout(()=>reject(Error('Installed application Quit timed out')),20000);})]);}finally{clearTimeout(timer);}app=undefined;record('Installed application exits normally');
 await uninstall();report.completedAt=new Date().toISOString();
}catch(error){
 report.failure=String(error);for(const child of editorApps.values())await child.evaluate(({app})=>app.exit(1)).catch(()=>{});if(app){const child=app.process();const exited=new Promise(resolve=>child.once('exit',resolve));await app.evaluate(({app})=>app.exit(1)).catch(()=>{});if(child.exitCode===null)await Promise.race([exited,new Promise(resolve=>setTimeout(resolve,3000))]);}
 // Remove only the installation created by this disposable CI test.
 if(attempted)try{await uninstall();}catch(cleanup){report.cleanupFailure=String(cleanup);}
 throw error;
}finally{
 if(mounted)try{run('hdiutil',['detach',mount]);}catch(error){report.cleanupFailure=String(error);}
 await writeFile(prefix+'.installation.json',JSON.stringify(report,null,2)+'\n');
 await rm(work,{recursive:true,force:true,maxRetries:8,retryDelay:200});
}
console.log(JSON.stringify(report,null,2));
