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
  "doc-ex.svg": {
    "name": "doc-ex/doc-ex.svg",
    "sha256": "7b0516adc8ee5d44777a7ecb07cd682a5f8fc441796e13ec13d91ae8cff302bd"
  },
  "doc-ex-16.png": {
    "name": "doc-ex/16.png",
    "sha256": "57098d053c437f9c2b196c0accb23c087151b2583b551030a830b3f7aa406e74"
  },
  "doc-ex-24.png": {
    "name": "doc-ex/24.png",
    "sha256": "1137b2a8945fc3e687c1ca8356ca3ba207c71d46694889d5a6c6e301edd3d7df"
  },
  "doc-ex-32.png": {
    "name": "doc-ex/32.png",
    "sha256": "95a1087bc2bf3d5c6ba69a63032d4ba1bf5b2d108d2f48cb0f706a027597c2d1"
  },
  "doc-ex-48.png": {
    "name": "doc-ex/48.png",
    "sha256": "bbb22df397a08ac9f29526f52a02826aa2a7f79e6bc4e2622d1156d317b56e71"
  },
  "doc-ex-64.png": {
    "name": "doc-ex/64.png",
    "sha256": "fb33e8a13006089698718d6aa9f77c84e1b5b6e87a952729461945334d4fad76"
  },
  "doc-ex-128.png": {
    "name": "doc-ex/128.png",
    "sha256": "5d7f1444f54d8fcd761d66113d280bf28cb0376373fdaf01e4cd3acac34ab1f8"
  },
  "doc-ex-256.png": {
    "name": "doc-ex/256.png",
    "sha256": "1967b72a60ba950d2169ab8f13980b7039bb51605a362f707b30c3215c1d3c34"
  },
  "doc-ex-512.png": {
    "name": "doc-ex/512.png",
    "sha256": "5f49b8d69f6343dd5ccfc9bb6ec903dbb2d6e1a11a835b2d2213f38640d732b5"
  },
  "doc-ex-1024.png": {
    "name": "doc-ex/1024.png",
    "sha256": "b517f318b60405e776443b54e282f4eb045c619c1b3b3317b6fdf2d6ba499411"
  },
  "doc-ex.ico": {
    "name": "doc-ex/icon.ico",
    "sha256": "6030349ddbb797e3521ae4fffced2bda905a09fb73425cc2db36fe1c2dcd7e73"
  },
  "doc-ex.icns": {
    "name": "doc-ex/icon.icns",
    "sha256": "b967b0a9f11fc9211b2bbfd317a19fbfb74885a7efbfa99603508459a10b6e59"
  },
  "xls-ex.svg": {
    "name": "xls-ex/xls-ex.svg",
    "sha256": "05a5f418a4fcf72869c44dcffa5444d90f1d0c836285f450a5ad1f269176b42e"
  },
  "xls-ex-16.png": {
    "name": "xls-ex/16.png",
    "sha256": "bd9af2a3979491bba8e6ac2a8b8bb729be2ab8c0261c36cc034e4f7bcc4de97a"
  },
  "xls-ex-24.png": {
    "name": "xls-ex/24.png",
    "sha256": "b405a76c6ec7f605dbbcb8f08d3a4d49979bea58c2097e91c60a80b6847f11c5"
  },
  "xls-ex-32.png": {
    "name": "xls-ex/32.png",
    "sha256": "5f0d0f1f0b6fcc08156262767848cc1eaa3a7b37790847b748f7b875abc84bbe"
  },
  "xls-ex-48.png": {
    "name": "xls-ex/48.png",
    "sha256": "bf5bab92ab190290feedee91a3e0dbbfd11016eaaf0caa30fc10cb968f2dc870"
  },
  "xls-ex-64.png": {
    "name": "xls-ex/64.png",
    "sha256": "cbfdd97968827d883742d08f698c46b47f341e218ecdee726ff3cb936c0e8d17"
  },
  "xls-ex-128.png": {
    "name": "xls-ex/128.png",
    "sha256": "56ac68c1a34f5580ade13b1512633aff8121740342406060121ad95707654703"
  },
  "xls-ex-256.png": {
    "name": "xls-ex/256.png",
    "sha256": "8a9cda08b69a0f2552d4bb40b6ac7787c7e0b68967dbe042a6d668d82c28bdd8"
  },
  "xls-ex-512.png": {
    "name": "xls-ex/512.png",
    "sha256": "3279b51cef247cb6c34f550db9f9cb743c8465bec9fbfa2ff4fc41c65cbdc1d6"
  },
  "xls-ex-1024.png": {
    "name": "xls-ex/1024.png",
    "sha256": "1c3f80a7867f6e85a397868d8d9a6c1ab26d5b053f2245b1ed432350c2851223"
  },
  "xls-ex.ico": {
    "name": "xls-ex/icon.ico",
    "sha256": "f268bf334b82b784b0a1f95899edaa2eb4a5c3a96dbd6764ae8a9c5fe0b03af5"
  },
  "xls-ex.icns": {
    "name": "xls-ex/icon.icns",
    "sha256": "8c996cfb964c79cf4ce0af83d8ee68a55fa9ad2c1a8e5540d977e77c3b224fbd"
  },
  "ppt-ex.svg": {
    "name": "ppt-ex/ppt-ex.svg",
    "sha256": "43bab47653f16e3043415c814429d9bdebd7962ee631fceb05298b6357e2886b"
  },
  "ppt-ex-16.png": {
    "name": "ppt-ex/16.png",
    "sha256": "d286f61bda450bb51212dd15e81f0e4510548ad68d657421592c4de6242200fc"
  },
  "ppt-ex-24.png": {
    "name": "ppt-ex/24.png",
    "sha256": "f62c5cfce04963018034149fab532dad5415722be0d58e37d76fb8d7a17122b2"
  },
  "ppt-ex-32.png": {
    "name": "ppt-ex/32.png",
    "sha256": "5f082a02815582b45284ced86d2ebba591e693c989ad38606bc07455bda00ef4"
  },
  "ppt-ex-48.png": {
    "name": "ppt-ex/48.png",
    "sha256": "bff4695fd068d020114f58b0f10c9a96c9ca0730c10277ca16ceadb7ab43f240"
  },
  "ppt-ex-64.png": {
    "name": "ppt-ex/64.png",
    "sha256": "a299a9a95166f34cc8a1ff609a9b95e3d283424de1645131fe4163ce18d96e1c"
  },
  "ppt-ex-128.png": {
    "name": "ppt-ex/128.png",
    "sha256": "9ba099d8790d214cdefb0c0bf23c848814efadc276637084936f329a56e8a3dd"
  },
  "ppt-ex-256.png": {
    "name": "ppt-ex/256.png",
    "sha256": "e1f51ee32f6843882356f04d7a5e85c78e1ecffb3fac2811fc3db555d77a2674"
  },
  "ppt-ex-512.png": {
    "name": "ppt-ex/512.png",
    "sha256": "a1aa7b9900e0db8de8a362c4c74f9a9e5f11a36e99c6cb1af9d18148616d7e38"
  },
  "ppt-ex-1024.png": {
    "name": "ppt-ex/1024.png",
    "sha256": "ee06b4d8e31f707cd41e62004ecec89e622246364c6dae6ef259b158b1c7ab96"
  },
  "ppt-ex.ico": {
    "name": "ppt-ex/icon.ico",
    "sha256": "90fd37282ce2275dc0fb58a14646f95639943070ffbdee64dbaf25de79b4b41b"
  },
  "ppt-ex.icns": {
    "name": "ppt-ex/icon.icns",
    "sha256": "d6fd33ae5f7137fc1b454bd0dacd3c1a9d35742cd9e5f0557ada2258cb3bf219"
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
 const report={schema:1,mark:'EX Office — EX Brand V2.5 (DOC, XLS, PPT)',sizes:[16,24,32,48,64,128,256,512,1024],files}
 await writeFile(join(target,'manifest.json'),JSON.stringify(report,null,2)+'\n');return report
}
if(import.meta.url===pathToFileURL(resolve(process.argv[1]??'')).href){const r=await buildBranding(process.argv[2]);console.log('Built '+r.files.length+' verified branding assets')}
