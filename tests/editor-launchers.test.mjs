// SPDX-License-Identifier: MIT
import test from 'node:test';
import assert from 'node:assert/strict';
import {editorLaunchers,editorArgument,linuxEditorEntry,linuxEditorFile,windowsEditorShortcuts,macEditorPlist} from '../scripts/editor-launchers.mjs';
import {fileTypes} from '../scripts/file-associations.mjs';
test('Platform launcher declarations target one runtime, advertise only their formats and retain suite association identity',()=>{
 assert.deepEqual(editorLaunchers.map(e=>e.name),['EX Writer','EX Sheets','EX Slides']);
 assert.equal(new Set(editorLaunchers.map(e=>e.appId)).size,3);
 assert.deepEqual(editorLaunchers.map(e=>e.brandKey),['word-ex','excel-ex','powerpoint-ex']);
 assert.deepEqual(editorLaunchers.flatMap(e=>e.extensions),['doc','docx','xls','xlsx','ppt','pptx']);
 for(const e of editorLaunchers){
  const desktop=linuxEditorEntry(e);assert.ok(desktop.includes('Icon='+e.slug+'-preview'));assert.ok(desktop.includes('Exec=office-ex-preview '+editorArgument(e)+' %F'));
  assert.equal(desktop.split('\n').find(l=>l.startsWith('MimeType=')).slice(9),fileTypes.filter(f=>e.extensions.includes(f.extension)).map(f=>f.mime).join(';')+';');
  assert.equal(linuxEditorFile(e),e.slug+'-preview.desktop');
  const plist=macEditorPlist(e,'0.1.0-dev.6');assert.ok(plist.includes('<string>'+e.appId+'</string>')&&plist.includes('<key>EXEditorKind</key><string>'+e.kind+'</string>'));
  assert.ok(plist.includes('<key>CFBundleIconFile</key><string>'+e.brandKey+'.icns</string>'));
  assert.ok(!plist.includes('CFBundleDocumentTypes'),'Suite owns file routing');
  assert.ok(windowsEditorShortcuts().includes('Parameters: "'+editorArgument(e)+'"; AppUserModelID: "'+e.appId+'"'));
  assert.ok(windowsEditorShortcuts().includes(e.brandKey+'.ico"'));
 }
 assert.equal(windowsEditorShortcuts().trim().split('\r\n').length,3);
 assert.doesNotMatch(windowsEditorShortcuts(),/UserChoice|DefaultDirName/);
});
