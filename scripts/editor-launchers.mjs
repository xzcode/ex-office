// SPDX-License-Identifier: MIT
/** Three thin launch targets, one installed runtime and existing profile.
 * Brand keys identify the exact approved EX Brand V2.4 export files. */
import {fileTypes,plistDocument} from './file-associations.mjs';
export const editorLaunchers=Object.freeze([
 {kind:'writer',name:'EX Writer',slug:'ex-writer',appId:'com.officex.preview.writer',format:'docx',extensions:['doc','docx'],brandKey:'word-ex'},
 {kind:'sheets',name:'EX Sheets',slug:'ex-sheets',appId:'com.officex.preview.sheets',format:'xlsx',extensions:['xls','xlsx'],brandKey:'excel-ex'},
 {kind:'slides',name:'EX Slides',slug:'ex-slides',appId:'com.officex.preview.slides',format:'pptx',extensions:['ppt','pptx'],brandKey:'powerpoint-ex'}
].map(x=>Object.freeze({...x,extensions:Object.freeze(x.extensions)})));
export const editorArgument=editor=>'--ex-editor='+editor.kind;
export const linuxEditorEntry=editor=>['[Desktop Entry]','Type=Application','Name='+editor.name,'Exec=office-ex-preview '+editorArgument(editor)+' %F','Terminal=false','Icon='+editor.slug+'-preview','StartupWMClass=EX Office','Categories=Office;','MimeType='+fileTypes.filter(f=>editor.extensions.includes(f.extension)).map(f=>f.mime).join(';')+';',''].join('\n');
export const linuxEditorFile=editor=>editor.slug+'-preview.desktop';
export const windowsEditorShortcuts=()=>editorLaunchers.map(e=>'Name: "{autoprograms}\\'+e.name+'"; Filename: "{app}\\Office EX.exe"; Parameters: "'+editorArgument(e)+'"; AppUserModelID: "'+e.appId+'"; IconFilename: "{app}\\resources\\app\\dist\\desktop\\branding\\'+e.brandKey+'.ico"').join('\r\n')+'\r\n';
const str=value=>'<string>'+value+'</string>',kv=(k,v)=>'<key>'+k+'</key>'+v;
export const macEditorPlist=(editor,version)=>plistDocument('<dict>'+[
 kv('CFBundleIdentifier',str(editor.appId)),kv('CFBundleName',str(editor.name)),kv('CFBundleDisplayName',str(editor.name)),
 kv('CFBundleExecutable',str('editor-launcher')),kv('CFBundlePackageType',str('APPL')),kv('CFBundleIconFile',str(editor.brandKey+'.icns')),
 kv('CFBundleShortVersionString',str(version.split('-')[0])),kv('CFBundleVersion',str(version.split('-')[0])),
 kv('EXEditorKind',str(editor.kind)),kv('LSUIElement','<true/>'),kv('NSHighResolutionCapable','<true/>')
].join('')+'</dict>');
