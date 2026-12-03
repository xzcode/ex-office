// SPDX-License-Identifier: MIT
/** Verify the real main process, not Playwright's Windows cmd.exe wrapper. */
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {realpath} from 'node:fs/promises';
import {basename} from 'node:path';
export function assertProcessRelationship(platform,pid,launcherPid,rows=[]){
 assert(Number.isSafeInteger(pid)&&pid>0&&Number.isSafeInteger(launcherPid)&&launcherPid>0,'Invalid process identity');
 if(platform!=='win32'){assert.equal(pid,launcherPid,'Main process must match the direct launcher');return;}
 const main=rows.find(row=>row.ProcessId===pid);
 assert(main&&typeof main.ExecutablePath==='string'&&main.ExecutablePath.length,'Missing live Windows main process');
 if(pid!==launcherPid){
  const launcher=rows.find(row=>row.ProcessId===launcherPid);
  assert(launcher&&typeof launcher.Name==='string'&&launcher.Name.toLowerCase()==='cmd.exe','Expected the live Playwright cmd.exe wrapper');
  assert.equal(main.ParentProcessId,launcherPid,'Windows main process does not belong to its launcher');
 }
 return main;
}
async function verifyPath(actual,expected,platform){
 const [a,b]=await Promise.all([realpath(actual),realpath(expected)]);
 assert.equal(platform==='win32'?a.toLowerCase():a,platform==='win32'?b.toLowerCase():b,'Main process executable must be the exact native application path');
}
function queryWindows(pid,launcherPid){
 const output=execFileSync('pwsh',['-NoProfile','-NonInteractive','-Command',
  '$ErrorActionPreference="Stop"; $ids=@([int]$env:OEX_MAIN_PID,[int]$env:OEX_LAUNCHER_PID) | Select-Object -Unique; $rows=@(foreach($id in $ids){ Get-CimInstance Win32_Process -Filter ("ProcessId="+$id) | Select-Object ProcessId,ParentProcessId,Name,ExecutablePath }); ConvertTo-Json -InputObject $rows -Compress'
 ],{encoding:'utf8',env:{...process.env,OEX_MAIN_PID:String(pid),OEX_LAUNCHER_PID:String(launcherPid)},timeout:20000,windowsHide:true});
 return JSON.parse(output);
}
export async function verifyNativeMainProcess(native,launcherPid,expected){
 const platform=process.platform,pid=native.pid;
 assert(Number.isSafeInteger(pid)&&pid>0&&Number.isSafeInteger(launcherPid)&&launcherPid>0,'Invalid main or launcher PID');
 process.kill(pid,0); // fail if the observed application is no longer alive
 assert(typeof native.execPath==='string'&&native.execPath.length,'Missing main executable');
 await verifyPath(native.execPath,expected,platform);
 const rows=platform==='win32'?queryWindows(pid,launcherPid):[];
 const main=assertProcessRelationship(platform,pid,launcherPid,rows);
 if(main)await verifyPath(main.ExecutablePath,expected,platform);
 return {pid,launcherPid,executable:basename(expected)};
}
