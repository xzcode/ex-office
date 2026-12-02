// SPDX-License-Identifier: MIT
// Offline, byte-pinned EX Brand packaging inputs.
import {mkdir,readFile,writeFile} from 'node:fs/promises'
import {createHash} from 'node:crypto'
import {pathToFileURL} from 'node:url'
import {resolve,join} from 'node:path'
const sources = {
  "office-ex.svg": {
    "name": "office-ex.svg",
    "sha256": "d191a179e235116d04bef2d32abc8fbba38e6b60bb8976aad8d6d4500428fdb7"
  },
  "office-ex-16.png": {
    "name": "16.png",
    "sha256": "4ddd446fd2311a7263f10a2cc9602c32503e4683f951ac5c9ca0145ddca0db62"
  },
  "office-ex-24.png": {
    "name": "24.png",
    "sha256": "78a6f52ea6e4eb27125bf6e0d80e6739956fb40a35d528b85ae827581e023609"
  },
  "office-ex-32.png": {
    "name": "32.png",
    "sha256": "fd4f986519f3b8a2af19471932d95faf21001a2ee0b1b66b1b9a173f651fdaae"
  },
  "office-ex-48.png": {
    "name": "48.png",
    "sha256": "99e7d2e17218b0be01c8944b09067387b9d96c9cd30a48c2ed1dfe21141a2ce1"
  },
  "office-ex-64.png": {
    "name": "64.png",
    "sha256": "ee4215591d52dfc7354714c80b371cbd7f01012c7fd755ff93ab6bbc616e6721"
  },
  "office-ex-128.png": {
    "name": "128.png",
    "sha256": "6ab23c01f414cb6304ac1d62dfedc63c5ccaad359b4e88a11d1961fd00417cba"
  },
  "office-ex-256.png": {
    "name": "256.png",
    "sha256": "b3e697fc09951c1aff4c89b8b044a27f5a175543cf579a75fa4f6deb5cef161b"
  },
  "office-ex-512.png": {
    "name": "512.png",
    "sha256": "1834270286d9e552a2354346105df596fda1fd1846f3e47fe35fd872e56a2d15"
  },
  "office-ex-1024.png": {
    "name": "1024.png",
    "sha256": "172f1a6b647caf6897f910b4eae37ceb40e9dc0e0cd9ffb7437fd27f28f05241"
  },
  "office-ex.ico": {
    "name": "icon.ico",
    "sha256": "fceac210401bf213bc52e6d7c7f2e322c8f6bd309584809efae42d69895ba849"
  },
  "office-ex.icns": {
    "name": "icon.icns",
    "sha256": "3870b3cdea257adc387fb322e5ee7c3a021c7a142845d70816000dec61040ee9"
  }
}
export async function buildBranding(target='dist/desktop/branding'){
 await mkdir(target,{recursive:true})
 const files=[]
 for(const [name,{name:source,sha256}] of Object.entries(sources)){
  const data=await readFile('assets/ex-brand/exports/'+source)
  if(createHash('sha256').update(data).digest('hex')!==sha256)throw Error('EX_BRAND_ICON_MISMATCH: '+source)
  await writeFile(join(target,name),data);files.push({name,bytes:data.length,sha256})
 }
 const report={schema:1,mark:'EX Office — EX Brand V1.0',sizes:[16,24,32,48,64,128,256,512,1024],files}
 await writeFile(join(target,'manifest.json'),JSON.stringify(report,null,2)+'\n');return report
}
if(import.meta.url===pathToFileURL(resolve(process.argv[1]??'')).href){const r=await buildBranding(process.argv[2]);console.log('Built '+r.files.length+' verified branding assets')}
