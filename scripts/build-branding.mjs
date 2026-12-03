// SPDX-License-Identifier: MIT
// Offline, byte-pinned EX Brand packaging inputs.
import {mkdir,readFile,writeFile} from 'node:fs/promises'
import {createHash} from 'node:crypto'
import {pathToFileURL} from 'node:url'
import {resolve,join} from 'node:path'
const sources = {
  "office-ex.svg": {
    "name": "office-ex.svg",
    "sha256": "c43a601e90e5153bd19fafa6639fe602bd654b19c8d6b7fb12c950c4beeb72b0"
  },
  "office-ex-16.png": {
    "name": "16.png",
    "sha256": "e65eaf2ed7bcf49a59ca9b644e91ec3199a0349ae758f32a2006cc46c9305d5f"
  },
  "office-ex-24.png": {
    "name": "24.png",
    "sha256": "39f0d7f02ac8672ce3cb766cd507334bd7e8f008d3feea54a104a0fe9f113cb4"
  },
  "office-ex-32.png": {
    "name": "32.png",
    "sha256": "445b7c85ec4526ae3d0dd7396e9437242d13a2f75784e57aa99765656f4c60ea"
  },
  "office-ex-48.png": {
    "name": "48.png",
    "sha256": "b99c624dac0d285f79e2d61acb2778b5c3b4b4020d46c6146c0edb254daa0b61"
  },
  "office-ex-64.png": {
    "name": "64.png",
    "sha256": "b70109b4ba9ae79974b1cb36785b7dab1e948311a0a5a3352156c6485e11c687"
  },
  "office-ex-128.png": {
    "name": "128.png",
    "sha256": "6ca514a5b6c0875f8302f509f0ef7f47186e8859af60cbaea78c17634d2819c0"
  },
  "office-ex-256.png": {
    "name": "256.png",
    "sha256": "7300d92a1128a5c90322d16d86cf4d2e716afe7408094f362ddc8f205bfdb854"
  },
  "office-ex-512.png": {
    "name": "512.png",
    "sha256": "67cc7eac7ff5af27ff04334c91420bbbf42ab114664b714d071d478a89b7741d"
  },
  "office-ex-1024.png": {
    "name": "1024.png",
    "sha256": "8d4d955f685452dfd84e8dc2fbdacb879b032e08ca21feacc5e366de0ef04b52"
  },
  "office-ex.ico": {
    "name": "icon.ico",
    "sha256": "607f73c4ff12ef57543a9a72b783b0cb80e1378b27f703e7f6d4d38c3532c8a8"
  },
  "office-ex.icns": {
    "name": "icon.icns",
    "sha256": "5897ec88c5afc07eb2528fdbf17c0666fb64d8984c28857fec80d6856af876e3"
  },
  "word-ex.svg": {
    "name": "word-ex/word-ex.svg",
    "sha256": "678ef9cb879eed27043e3f1eb82adc7e180e8b0e69c3957aeeea40711bfadab7"
  },
  "word-ex-16.png": {
    "name": "word-ex/16.png",
    "sha256": "f0199649d90344bb714b887ae160edfdc557208986523127c5c24f1be3474299"
  },
  "word-ex-24.png": {
    "name": "word-ex/24.png",
    "sha256": "9e06b8592156eb59f04640d1c4e67757b3dd1096e9673b18a3c808f3d3248275"
  },
  "word-ex-32.png": {
    "name": "word-ex/32.png",
    "sha256": "527c0e541f8a5c44207060cbd430f00f84b8d2cf0aec13457b5876f4933a5ae2"
  },
  "word-ex-48.png": {
    "name": "word-ex/48.png",
    "sha256": "e780eca5630569602f9b48129b361a5a8a02a73cd6b71a4b2ba2eea561db22b4"
  },
  "word-ex-64.png": {
    "name": "word-ex/64.png",
    "sha256": "cfc70664ca7016b14ffd6705bddb5093a8da378a5e97e6b355a376ae84ba92fb"
  },
  "word-ex-128.png": {
    "name": "word-ex/128.png",
    "sha256": "866e65cf4afac8d84fce32cac9c56138c38e9050052579013c00647d1ab3a5a9"
  },
  "word-ex-256.png": {
    "name": "word-ex/256.png",
    "sha256": "3e7d4234f0ac5db795cb244954377ff14d3b87a805924d1f292f0f35e80d24c2"
  },
  "word-ex-512.png": {
    "name": "word-ex/512.png",
    "sha256": "e57460e1ab76a7c27fe001e55bf5bbd6fac5e9de15f969e61ac97380b84334e5"
  },
  "word-ex-1024.png": {
    "name": "word-ex/1024.png",
    "sha256": "f580dc301955b84e0d8b32ad0bbed828ee1a1d16b245ad8fc37717a14f3c36ea"
  },
  "word-ex.ico": {
    "name": "word-ex/icon.ico",
    "sha256": "59f5e84d543012438a76512f90bdeda253ad6357c4e0f2a339c6b482d279089d"
  },
  "word-ex.icns": {
    "name": "word-ex/icon.icns",
    "sha256": "dfd0ed6bf170a0c9d24c4d25a91a8d5cfd8c99d2f9ebcc7ca73e221f9c33834e"
  },
  "excel-ex.svg": {
    "name": "excel-ex/excel-ex.svg",
    "sha256": "95e4fe460094a79b32e0753d2ead5382cd98851861c5532addccf0c964e14e44"
  },
  "excel-ex-16.png": {
    "name": "excel-ex/16.png",
    "sha256": "6d319009a92d806e51c8d73a0c03ce35e98fc94c0e75e9e478da70694aa6c956"
  },
  "excel-ex-24.png": {
    "name": "excel-ex/24.png",
    "sha256": "651fc4e73dbefed8085551b72f3252ead4f3d3fe41423b8976ada4cd590144e2"
  },
  "excel-ex-32.png": {
    "name": "excel-ex/32.png",
    "sha256": "8e848981b8505e93dcf25ca60d19b82816832fa9f5dd3e0e66f0f24c7c4fccc7"
  },
  "excel-ex-48.png": {
    "name": "excel-ex/48.png",
    "sha256": "ed259abb85c975ce1aef8887d2a14b53eaa10c5153ac7ae1e5473872692878c3"
  },
  "excel-ex-64.png": {
    "name": "excel-ex/64.png",
    "sha256": "8a6be387a4502f14c6731f952b45affc3028adbdfeec21f0aedfe471aaab9e7f"
  },
  "excel-ex-128.png": {
    "name": "excel-ex/128.png",
    "sha256": "9ced99b0854fc77fdfa45f8086ea152225b3509c320d3a8a6bbc405d495166d4"
  },
  "excel-ex-256.png": {
    "name": "excel-ex/256.png",
    "sha256": "e938025d8c567c269a4da6ba986afc485e77369efca9ac10151c29824a582ab5"
  },
  "excel-ex-512.png": {
    "name": "excel-ex/512.png",
    "sha256": "242cae854003db7b2b040b19fcea7546a9813544e6633942e704af06cd5b111f"
  },
  "excel-ex-1024.png": {
    "name": "excel-ex/1024.png",
    "sha256": "70e0ea3db45af2f5508a32ddafc4a3bd152b930cf422763dc7d6a3b2c7c0e457"
  },
  "excel-ex.ico": {
    "name": "excel-ex/icon.ico",
    "sha256": "48c001c4085e6e922c259479d65bbccf248e4a9245bc5c6a45d1975e4323c0d7"
  },
  "excel-ex.icns": {
    "name": "excel-ex/icon.icns",
    "sha256": "11fb4130ba9dd132a29572609ada10d0487534b6984d22638b06f9d4d98b670b"
  },
  "powerpoint-ex.svg": {
    "name": "powerpoint-ex/powerpoint-ex.svg",
    "sha256": "251bb2ac0282ec1ed8e1cefdc886d6c1fbb645c70d14dc17518570c4fde22765"
  },
  "powerpoint-ex-16.png": {
    "name": "powerpoint-ex/16.png",
    "sha256": "ffea6a4f259b7bb6dcd3ae0df13cd65faf89cd3611f11934bf714ff7580e61dd"
  },
  "powerpoint-ex-24.png": {
    "name": "powerpoint-ex/24.png",
    "sha256": "1f6a8c0378956dcbf0d257068cc23f0deab682f21ccc09b718a5db375deac500"
  },
  "powerpoint-ex-32.png": {
    "name": "powerpoint-ex/32.png",
    "sha256": "feebb5805c634783c677d9b77e733fe24870787e6ab76e0912222043c18df11e"
  },
  "powerpoint-ex-48.png": {
    "name": "powerpoint-ex/48.png",
    "sha256": "2b60ef0894acafa74ffed16d894da64f98262de71733b1c9b2351c18ba554782"
  },
  "powerpoint-ex-64.png": {
    "name": "powerpoint-ex/64.png",
    "sha256": "bfc43d9c54046f71ad79c5435decd69f46e62b5d68a07c5170082ac4ceb75df5"
  },
  "powerpoint-ex-128.png": {
    "name": "powerpoint-ex/128.png",
    "sha256": "ab71791c4b01885850996061f50335a7d256e2e6321375e41cb6b232c59a0127"
  },
  "powerpoint-ex-256.png": {
    "name": "powerpoint-ex/256.png",
    "sha256": "10d80a4769b29afa89ee473bcffbbc507ae52f58e314325c138df180d21fbc90"
  },
  "powerpoint-ex-512.png": {
    "name": "powerpoint-ex/512.png",
    "sha256": "6dee7751d45741d8c4ef50b1cd71a9b39a800b26fa1c86e26ae4f105dff02d28"
  },
  "powerpoint-ex-1024.png": {
    "name": "powerpoint-ex/1024.png",
    "sha256": "641e219897a604de1c9730b19aef3abf283dfc739fb38f13ea2fd52bc09ffd59"
  },
  "powerpoint-ex.ico": {
    "name": "powerpoint-ex/icon.ico",
    "sha256": "ef77321f00ddb93e13bdd4698c14bd3ab8d2384742c4450b33f9d2e4dc346a59"
  },
  "powerpoint-ex.icns": {
    "name": "powerpoint-ex/icon.icns",
    "sha256": "3165cef78b5c2ead4140ed7e7a6f2cd5bcf831b2658de4656705436440703b96"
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
 const report={schema:1,mark:'EX Office — EX Brand V2.4 (Word, Excel, PowerPoint)',sizes:[16,24,32,48,64,128,256,512,1024],files}
 await writeFile(join(target,'manifest.json'),JSON.stringify(report,null,2)+'\n');return report
}
if(import.meta.url===pathToFileURL(resolve(process.argv[1]??'')).href){const r=await buildBranding(process.argv[2]);console.log('Built '+r.files.length+' verified branding assets')}
