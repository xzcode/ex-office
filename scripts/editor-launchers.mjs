// SPDX-License-Identifier: MIT
/** Independent native executables and bundle identities; shared build source.
 * Brand keys identify the exact approved EX Brand V2.4 export files. */
import {fileTypes} from './file-associations.mjs';
export const editorLaunchers=Object.freeze([
 {kind:'writer',name:'EX Writer',slug:'ex-writer',appId:'com.officex.preview.writer',format:'docx',extensions:['doc','docx'],brandKey:'word-ex'},
 {kind:'sheets',name:'EX Sheets',slug:'ex-sheets',appId:'com.officex.preview.sheets',format:'xlsx',extensions:['xls','xlsx'],brandKey:'excel-ex'},
 {kind:'slides',name:'EX Slides',slug:'ex-slides',appId:'com.officex.preview.slides',format:'pptx',extensions:['ppt','pptx'],brandKey:'powerpoint-ex'}
].map(x=>Object.freeze({...x,extensions:Object.freeze(x.extensions)})));
export const editorArgument=editor=>'--ex-editor='+editor.kind;
export const editorExecutable=(editor,platform)=>platform==='darwin'?editor.name+'.app/Contents/MacOS/'+editor.name:platform==='win32'?editor.name+'.exe':editor.slug;
export const linuxEditorEntry=editor=>['[Desktop Entry]','Type=Application','Name='+editor.name,'Exec='+editor.slug+'-preview %F','Terminal=false','Icon='+editor.slug+'-preview','StartupWMClass='+editor.name,'Categories=Office;','MimeType='+fileTypes.filter(f=>editor.extensions.includes(f.extension)).map(f=>f.mime).join(';')+';',''].join('\n');
export const linuxEditorFile=editor=>editor.slug+'-preview.desktop';
export const windowsEditorShortcuts=()=>editorLaunchers.map(e=>'Name: "{autoprograms}\\'+e.name+'"; Filename: "{app}\\'+editorExecutable(e,'win32')+'"; AppUserModelID: "'+e.appId+'"; IconFilename: "{app}\\resources\\app\\dist\\desktop\\branding\\'+e.brandKey+'.ico"').join('\r\n')+'\r\n';
export const macEditorProperties=editor=>({
 CFBundleExecutable:editor.name,CFBundleName:editor.name,CFBundleDisplayName:editor.name,
 CFBundleIdentifier:editor.appId,CFBundleIconFile:editor.brandKey+'.icns'
});
