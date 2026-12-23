// SPDX-License-Identifier: MIT
/** Shared installer declarations. Register an available handler; never
 * assign the user's default application or modify Windows UserChoice. */
import {readFileSync} from 'node:fs';
export const fileTypes=Object.freeze(JSON.parse(readFileSync(new URL('../apps/desktop/file-types.json',import.meta.url),'utf8')).map(Object.freeze));
export const applicationName='EX Office Preview';
// The old RegisteredApplications value is a stable association identity.
export const registeredApplicationName='Office EX Preview';
export const windowsCapabilities='Software\\OfficeEXPreview\\Capabilities';
const q=s=>'"'+s.replaceAll('"','""')+'"';
export const progId=extension=>'OfficeEXPreview.'+extension;
export const windowsDocumentExecutable=extension=>['doc','docx'].includes(extension)?'EX DOC.exe':['xls','xlsx'].includes(extension)?'EX XLS.exe':['ppt','pptx'].includes(extension)?'EX PPT.exe':'EX Office.exe';
export const documentBrand=extension=>['doc','docx'].includes(extension)?'doc-ex':['xls','xlsx'].includes(extension)?'xls-ex':['ppt','pptx'].includes(extension)?'ppt-ex':'office-ex';
export const desktopEntry=()=>['[Desktop Entry]','Type=Application','Name='+applicationName,'Exec=office-ex-preview %F','Terminal=false','Icon=office-ex-preview','StartupWMClass=EX Office','Categories=Office;','MimeType='+fileTypes.map(f=>f.mime).join(';')+';',''].join('\n');
export const mimePackage=()=> '<?xml version="1.0" encoding="UTF-8"?>\n<mime-info xmlns="http://www.freedesktop.org/standards/shared-mime-info"><mime-type type="application/x-office-ex"><comment>EX Office draft</comment><glob pattern="*.oex"/></mime-type></mime-info>\n';
export function windowsRegistry(){
 const lines=['[Registry]'];
 const add=(key,name,value,flags)=>lines.push('Root: HKA; Subkey: '+q(key)+'; ValueType: string; ValueName: '+q(name)+'; ValueData: '+q(value)+'; Flags: '+flags);
 const classes='Software\\Classes\\',exe='Applications\\EX Office.exe',owned='uninsdeletevalue uninsdeletekeyifempty';
 add('Software\\RegisteredApplications',registeredApplicationName,windowsCapabilities,'uninsdeletevalue');
 add(windowsCapabilities,'ApplicationName',applicationName,owned);
 add(windowsCapabilities,'ApplicationDescription','Offline office documents and PDF viewer',owned);
 add(windowsCapabilities,'ApplicationIcon','{app}\\EX Office.exe,0',owned);
 add(classes+exe,'FriendlyAppName',applicationName,owned);
 add(classes+exe+'\\shell\\open\\command','','"{app}\\EX Office.exe" "%1"',owned);
 for(const f of fileTypes){
  const ext='.'+f.extension,prog=progId(f.extension);
  add(classes+prog,'',f.name,owned);
  add(classes+prog+'\\DefaultIcon','',documentBrand(f.extension)==='office-ex'?'{app}\\EX Office.exe,0':'{app}\\resources\\app\\dist\\desktop\\branding\\'+documentBrand(f.extension)+'.ico,0',owned);
  add(classes+prog+'\\shell\\open\\command','','"{app}\\'+windowsDocumentExecutable(f.extension)+'" "%1"',owned);
  add(classes+ext+'\\OpenWithProgids',prog,'','uninsdeletevalue uninsdeletekeyifempty');
  add(classes+exe+'\\SupportedTypes',ext,'',owned);
  const handler=windowsDocumentExecutable(f.extension);
  if(handler!=='EX Office.exe'){
   const native=classes+'Applications\\'+handler;
   add(native+'\\SupportedTypes',ext,'',owned);
  }
  add(windowsCapabilities+'\\FileAssociations',ext,prog,owned);
 }
 // Each executable is a separate Open With application, not an Electron
 // executable with the suite's friendly name.
 for(const [name,brand] of [['EX DOC','doc-ex'],['EX XLS','xls-ex'],['EX PPT','ppt-ex']]){
  const native=classes+'Applications\\'+name+'.exe';
  add(native,'FriendlyAppName',name,owned);
  add(native+'\\DefaultIcon','','{app}\\resources\\app\\dist\\desktop\\branding\\'+brand+'.ico,0',owned);
  add(native+'\\shell\\open\\command','','"{app}\\'+name+'.exe" "%1"',owned);
 }
 // Inno's private root keys may be removed as a whole; never delete an
 // extension's shared association key. Uninstall cleanup is scoped.
 lines.push('Root: HKA; Subkey: "Software\\OfficeEXPreview"; Flags: uninsdeletekeyifempty');
 return lines.join('\r\n')+'\r\n';
}
const escape=s=>s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
const str=s=>'<string>'+escape(s)+'</string>',kv=(key,v)=>'<key>'+key+'</key>'+v,arr=a=>'<array>'+a.join('')+'</array>',dict=a=>'<dict>'+a.join('')+'</dict>';
export function macDocumentDeclarations(extensions=fileTypes.map(f=>f.extension)){
 const types=fileTypes.filter(f=>extensions.includes(f.extension)).map(f=>dict([kv('CFBundleTypeName',str(f.name)),kv('CFBundleTypeRole',str(f.role)),kv('LSHandlerRank',str(f.extension==='oex'?'Owner':'Alternate')),kv('LSItemContentTypes',arr([str(f.uti)])),kv('CFBundleTypeExtensions',arr([str(f.extension)])),kv('CFBundleTypeIconFile',str(documentBrand(f.extension)+'.icns'))]));
 const own=fileTypes.find(f=>f.extension==='oex');
 return {CFBundleDocumentTypes:arr(types),UTExportedTypeDeclarations:arr([dict([kv('UTTypeIdentifier',str(own.uti)),kv('UTTypeDescription',str(own.name)),kv('UTTypeConformsTo',arr([str('public.data'),str('public.content')])),kv('UTTypeTagSpecification',dict([kv('public.filename-extension',arr([str(own.extension)])),kv('public.mime-type',str(own.mime))]))])])};
}
export const plistDocument=value=>'<?xml version="1.0" encoding="UTF-8"?>\n<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">\n<plist version="1.0">'+value+'</plist>\n';
