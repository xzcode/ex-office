// SPDX-License-Identifier: MIT
/** Bounded, pure HTTP(S) URL profile; never interprets a file or shell path.
 * The desktop boundary independently canonicalizes with the native URL parser
 * before showing the destination and opening the system browser. */
export function safeExternalUrl(value:unknown):string|undefined{
 if(typeof value!=='string'||!value||value.length>2048||/[^\x21-\x7e]|\\/.test(value))return;
 const m=/^(https?):\/\/([a-z0-9](?:[a-z0-9.-]*[a-z0-9])?)(?::([0-9]{1,5}))?([/?#][^]*)?$/i.exec(value);
 if(!m)return;
 const scheme=m[1]!.toLowerCase(),host=m[2]!.toLowerCase(),port=m[3]===undefined?undefined:Number(m[3]),suffix=m[4]??'';
 if(host.length>253||host.split('.').some(label=>!label||label.length>63||label.startsWith('-')||label.endsWith('-'))||port!==undefined&&(port<1||port>65535))return;
 if(/[^A-Za-z0-9\-._~!$&'()*+,;=:@/%?#]/.test(suffix)||/%(?![0-9a-f]{2})/i.test(suffix))return;
 const portText=port===undefined||scheme==='https'&&port===443||scheme==='http'&&port===80?'':':'+port;
 return scheme+'://'+host+portText+(suffix.startsWith('/')?suffix:'/'+suffix);
}
