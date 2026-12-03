// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {editorLaunchers,editorArgument,editorExecutable,linuxEditorEntry,linuxEditorFile,windowsEditorShortcuts,macEditorProperties} from '../scripts/editor-launchers.mjs';
import {fileTypes,macDocumentDeclarations} from '../scripts/file-associations.mjs';
test('Platform launcher declarations target independent executables, advertise only their formats and retain suite association identity',()=>{
 assert.deepEqual(editorLaunchers.map(e=>e.name),['EX Writer','EX Sheets','EX Slides']);
 assert.equal(new Set(editorLaunchers.map(e=>e.appId)).size,3);
 assert.deepEqual(editorLaunchers.map(e=>e.brandKey),['word-ex','excel-ex','powerpoint-ex']);
 assert.deepEqual(editorLaunchers.flatMap(e=>e.extensions),['doc','docx','xls','xlsx','ppt','pptx']);
 for(const e of editorLaunchers){
  const desktop=linuxEditorEntry(e);assert.ok(desktop.includes('Icon='+e.slug+'-preview'));assert.ok(desktop.includes('Exec='+e.slug+'-preview %F')&&desktop.includes('StartupWMClass='+e.name));
  assert.equal(desktop.split('\n').find(l=>l.startsWith('MimeType=')).slice(9),fileTypes.filter(f=>e.extensions.includes(f.extension)).map(f=>f.mime).join(';')+';');
  assert.equal(linuxEditorFile(e),e.slug+'-preview.desktop');
  const props=macEditorProperties(e);assert.equal(props.CFBundleIdentifier,e.appId);assert.equal(props.CFBundleExecutable,e.name);
  assert.equal(props.CFBundleIconFile,e.brandKey+'.icns');
  const types=macDocumentDeclarations(e.extensions).CFBundleDocumentTypes;
  for(const f of fileTypes)assert.equal(types.includes('<string>'+f.uti+'</string>'),e.extensions.includes(f.extension));
  assert.ok(windowsEditorShortcuts().includes(editorExecutable(e,'win32')+'"; AppUserModelID: "'+e.appId+'"'));assert.equal(editorExecutable(e,'darwin'),e.name+'.app/Contents/MacOS/'+e.name);
  assert.ok(windowsEditorShortcuts().includes(e.brandKey+'.ico"'));
 }
 assert.equal(windowsEditorShortcuts().trim().split('\r\n').length,3);
 assert.doesNotMatch(windowsEditorShortcuts(),/UserChoice|DefaultDirName/);
});
