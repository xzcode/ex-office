// SPDX-License-Identifier: MIT
// The executable determines a packaged application's identity. Development
// selectors are supported for running the same source without packaging.
import { basename, dirname, join } from 'node:path';
import { OFFICE_EDITOR_APP_IDS, OFFICE_EDITOR_BRANDS, officeEditorName, officeEditorKind, type DocumentKind } from '@office-ex/contracts';
import { commandLineEditor, parseNewWindow } from './ipc-policy.js';

export function nativeEditorIdentity(executable:string):DocumentKind|undefined {
 const name=basename(executable).toLowerCase().replace(/\.exe$/,'');
 return name==='ex writer'||name==='ex-writer'?'writer':name==='ex sheets'||name==='ex-sheets'?'sheets':name==='ex slides'||name==='ex-slides'?'slides':undefined;
}
export function applicationIdentity(executable:string,argv:readonly string[],defaultApp:boolean){
 const kind=nativeEditorIdentity(executable)??(defaultApp?commandLineEditor(argv,true):undefined);
 const name=officeEditorName(kind);
 return {kind,name,appId:kind?OFFICE_EDITOR_APP_IDS[kind]:'com.officex.preview',
  brand:kind?OFFICE_EDITOR_BRANDS[kind]:'office-ex',
  desktopName:kind?name.toLowerCase().replace(' ','-')+'-preview.desktop':'office-ex-preview.desktop'};
}
export function nativeEditorExecutable(executable:string,kind:DocumentKind,platform:NodeJS.Platform):string {
 const name=officeEditorName(kind),dir=dirname(executable);
 return platform==='darwin'?join(dir,'..','..','..',name+'.app','Contents','MacOS',name):
  join(dir,platform==='win32'?name+'.exe':name.toLowerCase().replace(' ','-'));
}
export function commandLineNewDocument(argv:readonly string[],defaultApp:boolean,kind:DocumentKind){
 const flags=argv.slice(defaultApp?2:1).filter(x=>x==='--ex-new-format'||x.startsWith('--ex-new-format='));
 if(!flags.length)return undefined;
 if(flags.length!==1||!flags[0]!.startsWith('--ex-new-format='))throw new Error('Invalid native new-document request');
 return parseNewWindow({kind,format:flags[0]!.slice('--ex-new-format='.length)});
}
export function applicationProfile(root:string,kind?:DocumentKind):string {
 return kind?join(root,'editors',kind):root;
}
export function applicationAcceptsPath(path:string,kind?:DocumentKind):boolean {
 return !kind||officeEditorKind(path)===kind||/\.oex$/i.test(path);
}
