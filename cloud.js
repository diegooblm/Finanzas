/* Saldo: client-side OneDrive sync. All uploaded financial content is an AES-GCM vault.
   Microsoft authorization-code + PKCE, restricted app-folder scope, no client secret.
   Append-only content-addressed snapshots: concurrent writes become visible branches. */
'use strict';
const Cloud=(()=>{
const AUTH='https://login.microsoftonline.com/consumers/oauth2/v2.0/',GRAPH='https://graph.microsoft.com/v1.0/',SCOPE='https://graph.microsoft.com/Files.ReadWrite.AppFolder offline_access',PKCE='saldo-onedrive-pkce-v1',AUTH_CTX='SALDO-ONEDRIVE-AUTH-v1',MAX=85*1024*1024;
let meta={clientId:'',enabled:false,baseHead:null,baselineRevision:null,rootId:null,lastSync:null,remoteExists:false},tokens=null,tokenClient='',busy=false,applying=false,timer=null,poller=null,pendingNode=null,remoteHeads=[],remoteNodes=[],conflictReason='',notice='No conectado',phase='off',generation=0,tokenTask=null,initialized=false,rootCache=null;
const hEsc=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const uuid=s=>/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(s||'');const hex=b=>Array.from(b,v=>v.toString(16).padStart(2,'0')).join('');const u64=b=>b64(b).replace(/\+/g,'-').replace(/\//g,'_').replace(/=+$/g,'');const hash=async s=>hex(new Uint8Array(await crypto.subtle.digest('SHA-256',encoder.encode(s))));const redirectUri=()=>new URL('./',location.href).href;
function recordGet(n){return new Promise((resolve,reject)=>{let r=db.transaction('vault').objectStore('vault').get(n);r.onsuccess=()=>resolve(r.result||null);r.onerror=()=>reject(r.error)})}
function recordSet(n,v){return new Promise((resolve,reject)=>{let t=db.transaction('vault','readwrite');if(v===null)t.objectStore('vault').delete(n);else t.objectStore('vault').put(v,n);t.oncomplete=resolve;t.onerror=()=>reject(t.error);t.onabort=()=>reject(t.error||Error('No se pudo guardar la configuración de sincronización.'))})}
async function saveMeta(patch={}){meta={...meta,...patch};await recordSet('cloud-meta',meta)}
function statusCloud(p,s){phase=p;notice=s;refreshUI()}
function refreshUI(){const banner=$('cloud-banner'),label=$('cloud-banner-label'),action=$('cloud-banner-action');if(banner){banner.hidden=!meta.enabled&&!tokens&&!pendingNode;banner.className='cloud-banner '+(phase==='conflict'||phase==='error'?'cloud-warn':'');if(label)label.textContent='OneDrive · '+notice;if(action){action.textContent=phase==='conflict'?'Revisar':phase==='auth'?'Conectar':'Sincronizar';action.disabled=busy||!data}}const s=$('cloud-state');if(s){s.textContent=notice;s.dataset.phase=phase};const last=$('cloud-last-sync');if(last)last.textContent=meta.lastSync?fmtTime(meta.lastSync):'Nunca';const b=$('cloud-sync-now');if(b)b.disabled=busy||!meta.enabled||!tokens;if($('cloud-conflicts')&&!busy)renderConflicts();const l=$('cloud-lock-status');if(l)l.textContent=notice}
function fmtTime(t){if(!t)return '—';const d=new Date(t);return Number.isFinite(d.getTime())?d.toLocaleString('es-ES'):'—'}
async function storeTokens(){if(!data||!key||!tokens)return;let iv=crypto.getRandomValues(new Uint8Array(12)),cipher=await crypto.subtle.encrypt({name:'AES-GCM',iv,additionalData:encoder.encode(AUTH_CTX+'|'+tokenClient)},key,encoder.encode(JSON.stringify(tokens)));await recordSet('cloud-auth',{clientId:tokenClient,iv:b64(iv),ciphertext:b64(new Uint8Array(cipher))})}
async function loadTokens(){if(!key||!meta.enabled||!meta.clientId)return;try{let e=await recordGet('cloud-auth');if(!e||e.clientId!==meta.clientId)return;let raw=await crypto.subtle.decrypt({name:'AES-GCM',iv:unb64(e.iv),additionalData:encoder.encode(AUTH_CTX+'|'+e.clientId)},key,unb64(e.ciphertext));let v=JSON.parse(decoder.decode(raw));if(typeof v.access==='string'&&Number.isFinite(v.expires)){tokens=v;tokenClient=e.clientId}}catch{tokens=null;tokenClient=''}}
function forgetTokens(){tokens=null;tokenClient='';tokenTask=null;rootCache=null}
function stopTimers(){clearTimeout(timer);clearInterval(poller);timer=null;poller=null}
async function tokenRequest(params,client){let r=await fetch(AUTH+'token',{method:'POST',headers:{'Content-Type':'application/x-www-form-urlencoded'},body:new URLSearchParams(params),credentials:'omit',cache:'no-store',redirect:'error'});let j;try{j=await r.json()}catch{throw Error('Microsoft no devolvió una autorización válida.')}if(!r.ok||!j.access_token){const e=Error(j.error==='invalid_grant'?'La autorización ha caducado. Vuelve a conectar OneDrive.':'No se pudo autorizar OneDrive. Revisa el registro SPA y sus permisos.');e.auth=true;throw e}if(j.scope&&!String(j.scope).toLowerCase().includes('files.readwrite.appfolder')){const e=Error('No se ha concedido el permiso de carpeta de aplicación.');e.auth=true;throw e}return {access:j.access_token,refresh:j.refresh_token||'',expires:Date.now()+Number(j.expires_in||3600)*1000}}
async function access(force=false){if(!tokens||!tokenClient){let e=Error('Conecta OneDrive para sincronizar.');e.auth=true;throw e}if(!force&&tokens.expires>Date.now()+60000)return tokens.access;if(tokenTask)return tokenTask;if(!tokens.refresh){let e=Error('Vuelve a conectar OneDrive.');e.auth=true;throw e}let old=tokens,client=tokenClient,gen=generation;tokenTask=(async()=>{let t=await tokenRequest({client_id:client,grant_type:'refresh_token',refresh_token:old.refresh,scope:SCOPE},client);if(gen!==generation)throw Error('Sesión cerrada.');tokens={...t,refresh:t.refresh||old.refresh};await storeTokens();return tokens.access})();try{return await tokenTask}finally{tokenTask=null}}
async function graph(path,opts={},retry=true){let u=new URL(path,GRAPH);if(u.origin!=='https://graph.microsoft.com'||!u.pathname.startsWith('/v1.0/'))throw Error('Ruta de Microsoft Graph no válida.');let tok=await access();let response=await fetch(u,{...opts,headers:{...(opts.headers||{}),Authorization:'Bearer '+tok},credentials:'omit',cache:'no-store',redirect:'error'});if(response.status===401&&retry){await access(true);return graph(path,opts,false)}if(response.status===401){let e=Error('La sesión de Microsoft ha caducado.');e.auth=true;throw e}if(!response.ok){let err=Error(response.status===403?'Microsoft no permite el acceso a la carpeta de Saldo. Comprueba Files.ReadWrite.AppFolder.':response.status===429?'OneDrive limita temporalmente las peticiones. Se volverá a intentar.':`OneDrive respondió con error ${response.status}.`);err.http=response.status;throw err}return response}
async function rootId(){if(rootCache)return rootCache;let j=await (await graph('me/drive/special/approot?$select=id,parentReference')).json();if(typeof j.id!=='string')throw Error('OneDrive no ha devuelto la carpeta de aplicación.');rootCache={folder:j.id,drive:j.parentReference?.driveId||'',identity:(j.parentReference?.driveId||'')+'|'+j.id};return rootCache}
const nodePattern=/^saldo2-([0-9a-f]{24})((?:~[0-9a-f]{24}){0,7})\.saldo$/;function parseNode(n){let m=String(n.name||'').match(nodePattern);return m&&n.file?{id:m[1],parents:m[2].split('~').filter(Boolean),item:n.id,name:n.name,date:n.lastModifiedDateTime||'',size:n.size}:null}
const stamp=t=>{let n=Date.parse(t);return Number.isFinite(n)?n:0};
const compareNewest=(a,b)=>stamp(b.editedDate||b.date)-stamp(a.editedDate||a.date)||a.id.localeCompare(b.id);
function getHeads(nodes){let seen=new Set(),ids=new Set();for(let n of nodes){if(ids.has(n.id))throw Error('Identificadores duplicados en OneDrive; sync detenida.');ids.add(n.id);for(let p of n.parents)seen.add(p)}return nodes.filter(n=>!seen.has(n.id)).sort(compareNewest)}
async function listNodes(){let root=await rootId(),path=`me/drive/items/${encodeURIComponent(root.folder)}/children?$select=id,name,file,size,lastModifiedDateTime&$top=200`,nodes=[],pages=0;while(path){if(++pages>100)throw Error('La carpeta tiene demasiadas versiones.');let j=await (await graph(path)).json();for(let f of j.value||[]){let n=parseNode(f);if(n)nodes.push(n)}path=j['@odata.nextLink']||null}return {root,nodes,heads:getHeads(nodes)}}
// Consumer OneDrive storage endpoints documented by Microsoft Learn:
// https://learn.microsoft.com/sharepoint/required-urls-and-ports
// Keep the signed URL from the authenticated Graph response, HTTPS only;
// credentials, nonstandard ports, unrelated domains and generic Azure hosting remain forbidden.
const DOWNLOAD_DOMAINS=['1drv.com','onedrive.com','live.com','sharepoint.com','sharepoint-df.com','svc.ms','microsoftusercontent.com','microsoft.com','onenote.com','livefilestore.com','storage.msn.com','docs.live.net','api.live.net','apis.live.net','skyapi.live.net','snapi.live.net'];
function allowedDownload(u){const h=u.hostname.toLowerCase();return u.protocol==='https:'&&!u.username&&!u.password&&(!u.port||u.port==='443')&&(h==='my.microsoftpersonalcontent.com'||DOWNLOAD_DOMAINS.some(x=>h===x||h.endsWith('.'+x)))}
function blockedDownload(u){const host=u.hostname||'sin dominio',reason=u.protocol!=='https:'?'protocolo no HTTPS':u.username||u.password?'credenciales en la dirección':u.port&&u.port!=='443'?'puerto no permitido':'dominio no incluido en la lista segura';let e=downloadProblem('OneDrive devolvió una dirección de descarga no autorizada. Dominio: '+host.slice(0,200)+' ('+reason+'). No se han modificado los datos. Puedes usar el archivo cifrado desde OneDrive.');e.untrustedUrl=true;return e}
function stableParents(parents){let arr=[...new Set(parents)].sort();if(arr.length>7||!arr.every(x=>/^[0-9a-f]{24}$/.test(x)))throw Error('Conflicto demasiado complejo. Exporta una copia cifrada antes de continuar.');return arr}
async function makeNode(vault,parents){if(!validEnvelope(vault))throw Error('Bóveda no válida.');parents=stableParents(parents);let body={format:'saldo-cloud-v2',parents,vault},fingerprint=(await hash(JSON.stringify(body))).slice(0,24),name='saldo2-'+fingerprint+parents.map(x=>'~'+x).join('')+'.saldo';return {id:fingerprint,parents,name,body}}
async function verifyNode(rec,body){if(!body||body.format!=='saldo-cloud-v2'||!validEnvelope(body.vault)||!Array.isArray(body.parents))throw Error('Versión de OneDrive no válida.');let n=await makeNode(body.vault,body.parents);if(n.id!==rec.id||n.name!==rec.name)throw Error('La versión de OneDrive no coincide con su identificador.');return body.vault}
// Graph sometimes omits the download annotation if the projection is used
// (notably for personal drives). Ask for the full driveItem first, then use
// the documented select syntax and a folder-relative lookup. Never put tokens
// in a URL or follow /content with an Authorization header across origins.
function downloadProblem(message){let e=Error(message);e.downloadProblem=true;return e}
function downloadAddress(item){
 if(!item||typeof item!=='object')return null;
 let rejected=null;
 for(const value of [item['@microsoft.graph.downloadUrl'],item['@content.downloadUrl']]){
  if(typeof value!=='string'||!value.trim())continue;
  let url;try{url=new URL(value)}catch{continue}
  if(!allowedDownload(url)){rejected=blockedDownload(url);continue}
  return url;
 }
 if(rejected)throw rejected;
 return null;
}
async function resolveDownload(n,request=graph,getRoot=rootId){
 if(!n||typeof n.item!=='string'||!n.item)throw Error('La versión no tiene un identificador de archivo válido.');
 let blocked=null;
 const take=j=>{try{return downloadAddress(j)}catch(e){if(!e.untrustedUrl)throw e;blocked=e;return null}};
 const item='me/drive/items/'+encodeURIComponent(n.item),paths=[item,item+'?select=id,@microsoft.graph.downloadUrl',item+'?$select=id,@microsoft.graph.downloadUrl'];
 for(const path of paths){
  let j;try{j=await (await request(path)).json()}catch(e){if(e.auth)throw e;if(![400,403,404,405,501].includes(e.http))throw e;continue}
  const url=take(j);if(url)return url;
 }
 // Resolve by the scoped app folder and exact filename, not by a share link.
 const root=await getRoot(),relative='me/drive/items/'+encodeURIComponent(root.folder)+':/'+encodeURIComponent(n.name);
 for(const path of [...(root.drive?['drives/'+encodeURIComponent(root.drive)+'/items/'+encodeURIComponent(n.item)+'?select=id,@microsoft.graph.downloadUrl']:[]),relative,relative+'?select=id,@microsoft.graph.downloadUrl','me/drive/special/approot:/'+encodeURIComponent(n.name)]){
  let j;try{j=await (await request(path)).json()}catch(e){if(e.auth)throw e;if(![400,403,404,405,501].includes(e.http))throw e;continue}
  const url=take(j);if(url)return url;
 }
 // The full children collection can supply annotations omitted by item GET.
 let path='me/drive/items/'+encodeURIComponent(root.folder)+'/children?$top=200',pages=0;
 while(path&&++pages<=100){
  let j;try{j=await (await request(path)).json()}catch(e){if(e.auth)throw e;if(![400,403,404,405,501].includes(e.http))throw e;break}
  const same=(j.value||[]).find(x=>x.id===n.item&&x.name===n.name);
  const url=take(same);if(url)return url;
  path=j['@odata.nextLink']||null;
 }
 if(blocked)throw blocked;
 throw downloadProblem('Microsoft no ha devuelto la dirección de descarga de esta versión. Los datos no se han modificado. Puedes descargar el archivo .saldo desde la carpeta Aplicaciones/Saldo de OneDrive y elegir «Usar archivo de OneDrive» en la revisión.');
}
function xhrDownload(url){
 return new Promise((resolve,reject)=>{
  const x=new XMLHttpRequest();x.open('GET',url.href,true);x.withCredentials=false;x.timeout=25000;
  x.onprogress=e=>{if(e.loaded>MAX){x.abort();reject(Error('Versión demasiado grande.'))}};
  x.onload=()=>resolve({ok:x.status>=200&&x.status<300,status:x.status,url:x.responseURL,raw:x.responseText});
  x.onerror=x.ontimeout=x.onabort=()=>reject(downloadProblem('No se pudo leer el archivo de OneDrive en este navegador.'));
  x.send();
 });
}
async function downloadNode(n){
 if(n.size>MAX)throw Error('La versión de OneDrive es demasiado grande.');
 // The short-lived URL comes from Graph only. Do not send the access token to storage.
 let lastError;
 for(let attempt=0;attempt<2;attempt++){
  const url=await resolveDownload(n);let result;
  try{
   if(attempt===1&&typeof XMLHttpRequest!=='undefined')result=await xhrDownload(url);
   else {
    const controller=new AbortController(),timeout=setTimeout(()=>controller.abort(),25000);
    try{
     const r=await fetch(url,{credentials:'omit',referrerPolicy:'no-referrer',signal:controller.signal});
     if(Number(r.headers.get('content-length'))>MAX)throw Error('Versión demasiado grande.');
     result={ok:r.ok,status:r.status,url:r.url,raw:r.ok?await r.text():''};
    }finally{clearTimeout(timeout)}
   }
  }catch(e){lastError=e;continue}
  if(result.url&&!allowedDownload(new URL(result.url)))throw blockedDownload(new URL(result.url));
  if(!result.ok){lastError=Error('HTTP '+result.status);continue}
  if(result.raw.length>MAX)throw Error('Versión demasiado grande.');
  let body;try{body=JSON.parse(result.raw)}catch{throw downloadProblem('OneDrive no devolvió un archivo cifrado válido. No se han modificado los datos.')}
  return verifyNode(n,body);
 }
 throw downloadProblem('No se pudo descargar automáticamente la versión cifrada de OneDrive. '+(lastError&&/^HTTP \d+$/.test(lastError.message)?lastError.message+'. ':'')+'Reintenta la conexión. Los datos no se han modificado.');
}
async function sendSnapshot(vault,parents,root,known){let n=await makeNode(vault,parents),body=JSON.stringify(n.body);if(body.length>MAX)throw Error('Bóveda demasiado grande para sincronizar.');if(!known.some(x=>x.id===n.id)){await graph(`me/drive/items/${encodeURIComponent(root.folder)}:/${encodeURIComponent(n.name)}:/content`,{method:'PUT',headers:{'Content-Type':'application/octet-stream'},body})}return n.id}
async function login(client){if(!uuid(client)){toast('Introduce el Id. de aplicación (cliente) de Microsoft Entra.');return}if(!isSecureContext){toast('Se requiere HTTPS.');return}try{if(data){await saveQueue;if(saveError)throw Error('Guarda una copia antes de conectar OneDrive.')}let redirect=redirectUri(),verifier=u64(crypto.getRandomValues(new Uint8Array(48))),state=u64(crypto.getRandomValues(new Uint8Array(32))),challenge=u64(new Uint8Array(await crypto.subtle.digest('SHA-256',encoder.encode(verifier))));sessionStorage.setItem(PKCE,JSON.stringify({client,redirect,verifier,state,created:Date.now()}));let u=new URL(AUTH+'authorize');u.search=new URLSearchParams({client_id:client,response_type:'code',redirect_uri:redirect,response_mode:'query',scope:SCOPE,state,code_challenge:challenge,code_challenge_method:'S256',prompt:'select_account'}).toString();location.assign(u.href)}catch(e){toast(e.message)}}
async function handleRedirect(){let u=new URL(location.href);if(!u.searchParams.has('code')&&!u.searchParams.has('error'))return false;let p;try{p=JSON.parse(sessionStorage.getItem(PKCE)||'null')}catch{}sessionStorage.removeItem(PKCE);let code=u.searchParams.get('code'),state=u.searchParams.get('state'),err=u.searchParams.get('error');for(let k of ['code','state','session_state','error','error_description','error_uri'])u.searchParams.delete(k);history.replaceState(null,'',u.pathname+u.search+u.hash);if(!p||p.state!==state||Date.now()-p.created>15*60000||!uuid(p.client)||p.redirect!==redirectUri()){statusCloud('error','Respuesta de autorización no válida. Inicia la conexión de nuevo.');return true}if(err||!code){statusCloud('auth','Conexión cancelada o no autorizada.');return true}try{statusCloud('syncing','Conectando…');tokens=await tokenRequest({client_id:p.client,grant_type:'authorization_code',code,redirect_uri:p.redirect,code_verifier:p.verifier,scope:SCOPE},p.client);tokenClient=p.client;let view=await listNodes();if(meta.rootId&&view.root.identity!==meta.rootId){forgetTokens();statusCloud('error','Esta cuenta de Microsoft no coincide con la conectada. Desconecta antes de cambiar de cuenta.');return true}await saveMeta({enabled:true,clientId:p.client,rootId:view.root.identity,remoteExists:view.heads.length>0||meta.remoteExists});remoteNodes=view.nodes;remoteHeads=view.heads;if(!envelope&&view.heads.length){await openLatestLocked(view)}else if(!envelope&&meta.remoteExists){renderLockedVersions([],'No se encuentran las revisiones anteriores de OneDrive. Reconecta antes de crear datos nuevos.')}else {if(!envelope)setLockMode(true);statusCloud('ready',envelope?'Conectado. Desbloquea tu bóveda.':'Conectado. Crea tu bóveda para comenzar.')}return true}catch(e){statusCloud(e.auth?'auth':'error',e.message);if(!envelope&&meta.remoteExists)renderLockedVersions([],e.message);return true}}
async function prepareRemote(n,body=null){let v=body?await verifyNode(n,body):await downloadNode(n);pendingNode=n;initialRestore=v;setLockMode();$('lock-title').textContent='Abrir bóveda de OneDrive';$('lock-desc').textContent='Usa la misma contraseña que elegiste en tu otro dispositivo.';statusCloud('ready','Última versión de OneDrive lista. Desbloquéala para continuar.');if($('cloud-lock-versions'))$('cloud-lock-versions').replaceChildren()}
async function identifyRemoteFile(file,heads){
 if(!file||file.size>MAX)throw Error('Selecciona un archivo cifrado válido.');
 let body;try{body=JSON.parse(await file.text())}catch{throw Error('El archivo no contiene una versión cifrada de Saldo.')}
 if(body?.format!=='saldo-cloud-v2')throw Error('Selecciona el archivo original guardado en la carpeta de OneDrive, no otra copia.');
 const candidate=await makeNode(body.vault,body.parents),n=heads.find(x=>x.id===candidate.id&&x.name===candidate.name);
 if(!n)throw Error('El archivo no coincide con la última versión de OneDrive. Reintenta la descarga o comprueba el nombre indicado.');
 await verifyNode(n,body);return {n,body};
}
async function openLatestLocked(view){
 remoteNodes=view.nodes;remoteHeads=view.heads;
 if(!view.heads.length){renderLockedVersions([],'No se encuentra una versión de OneDrive.');return}
 statusCloud('syncing','Buscando tu última versión…');
 try{await prepareRemote(view.heads[0])}catch(e){statusCloud('error',e.message);renderLockedVersions(view.heads,e.message)}
}
function fileHelp(n,id){
 return n?`<details class="cloud-fallback"><summary>Si la descarga automática no funciona</summary><p class="muted small">Desde OneDrive, guarda el archivo indicado en Archivos (En mi iPhone o Descargas). Puedes seleccionar archivos de cualquier extensión; Saldo comprueba que sea la revisión cifrada correcta. Si iOS lo sigue mostrando en gris, renombra únicamente la copia descargada a .json (no el original de OneDrive).</p><details class="cloud-file-details"><summary>Nombre del archivo más reciente</summary><small>${hEsc(n.name)}</small></details><input type="file" id="${id}-file"><button type="button" class="outline wide" id="${id}-use" disabled>Abrir archivo cifrado</button></details>`:'';
}
function renderLockedVersions(heads,reason=notice){
 let c=$('cloud-lock-versions');if(!c)return;
 if(!envelope){$('lock-form').hidden=true;$('create-local').hidden=true;$('cloud-lock-connect').hidden=true;$('lock-title').textContent='Recupera tus datos';$('lock-desc').textContent='Saldo utilizará la versión más reciente de OneDrive. No hace falta elegir un dispositivo.'}
 let latest=heads[0];
 c.innerHTML=`<p class="muted small" role="status">${hEsc(reason)}</p>${latest?`<p class="small">Última versión · ${hEsc(fmtTime(latest.date))}</p>`:''}<button type="button" class="primary wide" id="cloud-lock-retry">${tokens?'Reintentar descarga':'Conectar con Microsoft'}</button>${fileHelp(latest,'cloud-lock-manual')}`;
 $('cloud-lock-retry').onclick=async()=>{if(!tokens){connectDialog();return}const b=$('cloud-lock-retry');b.disabled=true;try{await openLatestLocked(await listNodes())}catch(e){statusCloud('error',e.message);renderLockedVersions(heads,e.message)}finally{b.disabled=false}};
 if(latest){const picker=$('cloud-lock-manual-file'),use=$('cloud-lock-manual-use');picker.onchange=()=>use.disabled=!picker.files.length;
 use.onclick=async()=>{try{let view=await listNodes();const {n,body}=await identifyRemoteFile(picker.files[0],view.heads.slice(0,1));await prepareRemote(n,body)}catch(e){statusCloud('error',e.message);renderLockedVersions(remoteHeads,e.message)}}}
}
async function init(){if(initialized)return;initialized=true;let old=await recordGet('cloud-meta');if(old)meta={...meta,...old,remoteExists:!!(old.remoteExists||old.baseHead)};if($('cloud-lock-connect'))$('cloud-lock-connect').onclick=()=>connectDialog();if($('cloud-banner-action'))$('cloud-banner-action').onclick=()=>{if(!data)return;if(phase==='conflict'||phase==='auth'||phase==='error'){settingsTab='cloud';pageTo('settings')}else syncNow(true)};let callback;const isCallback=new URL(location.href).searchParams.has('code')||new URL(location.href).searchParams.has('error');if(isCallback)$('unlock-btn').disabled=true;document.addEventListener('visibilitychange',()=>{if(!document.hidden&&data&&Date.now()-lastActivity<600000)syncNow(false)});window.addEventListener('online',()=>{if(data)syncNow(false)});try{callback=await handleRedirect()}finally{if(isCallback)$('unlock-btn').disabled=false}if(callback&&meta.remoteExists&&!envelope&&!initialRestore&&!remoteHeads.length)renderLockedVersions([],notice);if(!callback&&meta.enabled){if(!envelope&&meta.remoteExists){statusCloud('auth','Conecta OneDrive para recuperar tus datos.');renderLockedVersions([],notice)}else statusCloud('ready','Desbloquea para sincronizar.')}refreshUI()}
function connectDialog(){const note='Introduce el Id. de aplicación de tu registro Microsoft Entra. La contraseña de Microsoft solo se introduce en la página oficial de Microsoft.';let client=meta.clientId||tokenClient||'';modal('Conectar OneDrive',`<p class="note">${note}</p><form id="cloud-connect-form"><label>Id. de aplicación (cliente)</label><input id="cloud-client-id" required value="${hEsc(client)}" placeholder="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx" autocomplete="off" spellcheck="false"><label>URI de redirección SPA (copia exacta)</label><input value="${hEsc(redirectUri())}" readonly><p class="muted small" style="margin-top:12px">Consulta la guía de instalación incluida. No necesitas proporcionar una contraseña de Microsoft ni un secreto de cliente a Saldo.</p><div class="button-row"><button type="button" class="outline" id="cloud-connect-cancel">Cancelar</button><button type="submit" class="primary">Continuar con Microsoft</button></div></form>`);$('cloud-connect-cancel').onclick=closeModal;$('cloud-connect-form').onsubmit=e=>{e.preventDefault();login($('cloud-client-id').value.trim())}}
async function onUnlock(){stopTimers();generation++;if(pendingNode){await saveMeta({baseHead:pendingNode.id,baselineRevision:revision,remoteExists:true,lastSync:new Date().toISOString()});pendingNode=null}if(tokens&&tokenClient===meta.clientId){try{await storeTokens()}catch{statusCloud('error','No se pudo guardar la autorización cifrada; habrá que conectar de nuevo.')}}else await loadTokens();if(meta.enabled){if(tokens){statusCloud('ready','Listo para sincronizar');syncNow(false);poller=setInterval(()=>{if(data&&!document.hidden)syncNow(false)},45000)}else statusCloud('auth','Requiere conexión con Microsoft')}refreshUI()}
function onLock(){generation++;stopTimers();forgetTokens();remoteHeads=[];remoteNodes=[];conflictReason='';statusCloud(meta.enabled?'ready':'off',meta.enabled?'Desbloquea para sincronizar.':'No conectado')}
function onSaved(){if(!meta.enabled)return;if(phase==='conflict'){refreshUI();return}if(!tokens){statusCloud('auth','Cambios locales · conecta OneDrive');return}statusCloud('pending','Cambios locales pendientes');clearTimeout(timer);timer=setTimeout(()=>syncNow(false),2500)}
// Prefer actual saved edit time when the remote vault can be decrypted with
// this device's key; otherwise use OneDrive's time. Ties prefer remote.
function reaches(nodes,head,base){let map=new Map(nodes.map(n=>[n.id,n])),seen=new Set(),queue=[head];while(queue.length){let x=queue.pop();if(x===base)return true;if(seen.has(x))continue;seen.add(x);queue.push(...(map.get(x)?.parents||[]))}return false}
function decide({heads,base,dirty,hasRemoteNodes,nodes=[],localUpdated,pristine=false}){
 if(!heads.length)return base||hasRemoteNodes?'conflict':'push';
 const latest=heads[0],h=latest.id;
 if(base&&(!nodes.some(n=>n.id===base)||!heads.some(n=>reaches(nodes,n.id,base))))return 'conflict';
 if(heads.length===1&&h===base)return dirty?'push':'same';
 if(!dirty||pristine)return 'pull';
 // If the server's only head is the local base the previous branch handles it.
 // An unsynced local save competes with the latest upload, rather than silently
 // taking priority just because the device was opened last.
 return stamp(localUpdated)>stamp(latest.editedDate||latest.date)?'push':'pull';
}
async function decryptExisting(v){if(v.salt!==b64(salt))throw Error('La bóveda de OneDrive utiliza otra clave. Ábrela mediante una copia cifrada y su contraseña.');let bytes;try{bytes=await crypto.subtle.decrypt({name:'AES-GCM',iv:unb64(v.iv),additionalData:encoder.encode(ctx+'|'+v.revision)},key,unb64(v.ciphertext))}catch{throw Error('No se puede descifrar esta versión con la bóveda actual.')}let d=JSON.parse(decoder.decode(bytes));if(!d||d.schema!==1||!['accounts','categories','rules','transactions','budgets','valuations'].every(n=>Array.isArray(d[n])))throw Error('Bóveda de OneDrive no compatible.');return d}
async function adopt(v,base,expected,opened=null){if(!data||pending||revision!==expected||saveError||$('modal').open)throw Error('Hay cambios o un formulario abierto. Termina de editar antes de sincronizar.');applying=true;$('app').inert=true;try{let d=opened?opened.d:await decryptExisting(v),k=opened?opened.k:key,st=opened?opened.s:salt,e=await seal(d,k,st,expected+1);if(!data||revision!==expected||pending)throw Error('Se realizaron cambios mientras se descargaba la copia.');await putVault(e,expected);data=d;key=k;salt=st;revision=e.revision;envelope=e;saveError=false;if(opened)await storeTokens();await saveMeta({baseHead:base,baselineRevision:revision,lastSync:new Date().toISOString()});status('Guardado local cifrado');render()}finally{$('app').inert=false;applying=false}}
function setConflict(view,reason){remoteNodes=view.nodes;remoteHeads=view.heads;conflictReason=reason;statusCloud('conflict',reason);if(page==='settings'&&settingsTab==='cloud')renderConflicts()}
function unchanged(gen,expected){
 if(!data||generation!==gen||pending||revision!==expected||saveError||$('modal').open)throw Error('Hay cambios locales nuevos o un formulario abierto. Se reintentará al terminar.');
}
async function joinHeads(v,parents,view){
 // Each file can reference at most 7 parents. Intermediate joins are encrypted
 // snapshots too, so no branch has to be removed or overwritten.
 let ids=[...new Set(parents)].sort(),known=[...view.nodes];
 while(ids.length>7){let group=ids.splice(0,7),id=await sendSnapshot(v,group,view.root,known);known.push({id});ids.push(id);ids.sort()}
 return sendSnapshot(v,ids,view.root,known);
}
function pristineVault(d,rev,base){
 if(base||rev!==1||!d)return false;
 const simplify=x=>JSON.stringify({...x,updated:'',rules:x.rules.map(({id,...r})=>r)});
 return simplify(d)===simplify(initial());
}
async function rankRemote(view,gen,expected,suppliedBody=null){
 // When data competes with another version, compare the authenticated
 // last-save timestamps inside the encrypted state if our key opens it.
 // A different salt is a separate vault: its upload date is the safe fallback.
 const cache=new Map();
 for(let n of view.heads){
  let v=suppliedBody&&n===view.heads[0]?await verifyNode(n,suppliedBody):await downloadNode(n);
  unchanged(gen,expected);cache.set(n.id,v);
  if(v.salt===b64(salt)){let d=await decryptExisting(v);if(stamp(d.updated))n.editedDate=d.updated}
 }
 view.heads.sort(compareNewest);return cache;
}
async function syncNow(manual=false,suppliedBody=null){
 if(!data||!meta.enabled||busy||!tokens||applying||(!manual&&phase==='conflict'))return;
 if(!navigator.onLine){statusCloud('pending','Sin conexión · cambios locales protegidos');return}
 if($('modal').open){if(manual)toast('Cierra primero el formulario abierto.');return}
 busy=true;let gen=generation,retry=false;statusCloud('syncing','Sincronizando…');
 try{
  await saveQueue;if(!data||generation!==gen||saveError)return;
  let expected=revision,local=envelope,localUpdated=data.updated,view=await listNodes();
  unchanged(gen,expected);remoteNodes=view.nodes;remoteHeads=view.heads;
  if(meta.rootId&&view.root.identity!==meta.rootId){setConflict(view,'La carpeta de OneDrive ha cambiado; no se ha enviado nada. Reconecta con la cuenta correcta.');return}
  if(!meta.rootId)await saveMeta({rootId:view.root.identity});
  let dirty=meta.baselineRevision!==expected,pristine=pristineVault(data,expected,meta.baseHead),cache=new Map();
  // Avoid downloading merely to check a clean matching head. In an actual
  // race, inspect the encrypted last-edit date rather than letting an old
  // offline save become newer simply because it was uploaded later.
  let competing=view.heads.length>1||(dirty&&!pristine&&view.heads.length===1&&view.heads[0].id!==meta.baseHead);
  let prelim=decide({heads:view.heads,base:meta.baseHead,dirty,hasRemoteNodes:view.nodes.length>0,nodes:view.nodes,localUpdated,pristine});
  if(competing&&prelim!=='conflict'&&!suppliedBody){cache=await rankRemote(view,gen,expected)}
  const what=decide({heads:view.heads,base:meta.baseHead,dirty,hasRemoteNodes:view.nodes.length>0,nodes:view.nodes,localUpdated,pristine});
  if(what==='conflict'||(!view.heads.length&&meta.remoteExists)){setConflict(view,'Faltan revisiones que ya estaban sincronizadas. No se han sustituido tus datos. Revisa la carpeta de OneDrive.');return}
  if(what==='same'){await saveMeta({lastSync:new Date().toISOString(),remoteExists:true});statusCloud('ok','Sincronizado');return}
  let winner=view.heads[0],head,parents=view.heads.map(n=>n.id),opened=null;
  if(what==='push'){
   unchanged(gen,expected);
   head=await joinHeads(local,parents,view);
   if(!data||generation!==gen)return;
   await saveMeta({baseHead:head,baselineRevision:expected,lastSync:new Date().toISOString(),remoteExists:true});
  }else{
   // No manual decision: the latest active revision wins. Verify it and
   // decrypt it before preserving or replacing anything on this device.
   let v=cache.get(winner.id)||(suppliedBody?await verifyNode(winner,suppliedBody):await downloadNode(winner));
   unchanged(gen,expected);
   if(v.salt!==b64(salt))opened=await requestVaultPassword(v);else await decryptExisting(v);
   unchanged(gen,expected);
   // If a real local version loses, save it as an immutable sibling first.
   // A never-edited newly created vault is not a competing financial version.
   if(dirty&&!pristine){let preserved=await sendSnapshot(local,meta.baseHead?[meta.baseHead]:[],view.root,view.nodes);parents=[...new Set([...parents,preserved])]}
   unchanged(gen,expected);
   head=parents.length===1?winner.id:await joinHeads(v,parents,view);
   unchanged(gen,expected);
   await adopt(v,head,expected,opened);
   await saveMeta({remoteExists:true});
  }
  if(!data||generation!==gen)return;
  let check=await listNodes();remoteNodes=check.nodes;remoteHeads=check.heads;
  // Another device may have edited while we were publishing. Resolve on the
  // next pass; do not make the user choose a branch.
  retry=check.heads.length!==1||check.heads[0].id!==head||revision!==meta.baselineRevision;
  statusCloud(retry?'pending':'ok',retry?'Comprobando nuevos cambios…':what==='pull'?'Actualizado desde OneDrive':'Sincronizado');
  if(manual&&!retry)toast('Datos sincronizados.');
 }catch(e){
  if(!data||generation!==gen)return;
  if(e.downloadProblem||e.passwordCancelled)setConflict({nodes:remoteNodes,heads:remoteHeads},e.message);
  else statusCloud(e.auth?'auth':'error',e.message);
  if(manual)toast(e.message);
 }finally{
  busy=false;refreshUI();
  if(retry&&data&&generation===gen){clearTimeout(timer);timer=setTimeout(()=>syncNow(false),2500)}
 }
}
function settingsHtml(){let since=meta.lastSync?fmtTime(meta.lastSync):'Nunca';return `<div class="grid grid-2"><div class="card"><div class="section-title"><h2>OneDrive personal</h2><span class="pill" id="cloud-state">${hEsc(notice)}</span></div><p class="muted small">Saldo v1.5.0 · Solo la carpeta privada de esta aplicación. Las versiones financieras se cifran antes de enviarlas. Microsoft no recibe la contraseña de la bóveda.</p><div class="account-row"><div><strong>Última sincronización</strong><small id="cloud-last-sync">${hEsc(since)}</small></div></div><label>Id. de aplicación (cliente)</label><input id="cloud-settings-client" value="${hEsc(meta.clientId)}" placeholder="Id. del registro Microsoft Entra" autocomplete="off" spellcheck="false"><label>URI de redirección SPA</label><input readonly value="${hEsc(redirectUri())}"><div class="button-row"><button class="outline" id="cloud-sync-now" ${!meta.enabled||!tokens?'disabled':''}>Sincronizar</button><button class="primary" id="cloud-connect">${meta.enabled?'Reconectar':'Conectar con Microsoft'}</button></div>${meta.enabled?'<button class="text-btn" id="cloud-disconnect">Desconectar de este dispositivo</button>':''}</div><div class="card"><h2>Sincronización automática</h2><p class="muted small" style="margin-top:10px">Saldo comprueba OneDrive al abrir la app y después de guardar. La última versión gana automáticamente, venga del ordenador o del móvil. Si hubo cambios simultáneos, guarda también las revisiones anteriores; no fusiona movimientos.</p><p class="note" style="margin-top:14px">La autorización de una aplicación web de Microsoft caduca; puede ser necesario volver a iniciar sesión periódicamente. Si no hay Internet, los datos siguen guardándose localmente.</p><div class="account-row"><strong>Almacenamiento</strong><span class="pill">Versiones cifradas</span></div><p class="muted small">No se borran las versiones anteriores automáticamente. Mantén también una copia de seguridad cifrada independiente.</p></div></div><div id="cloud-conflicts" class="stack"></div>`}
function bindSettings(){$('cloud-connect').onclick=()=>{let c=$('cloud-settings-client').value.trim();if(uuid(c))login(c);else connectDialog()};$('cloud-sync-now').onclick=()=>syncNow(true);if($('cloud-disconnect'))$('cloud-disconnect').onclick=disconnect;renderConflicts();refreshUI()}
async function disconnect(){if(!confirm('¿Desconectar OneDrive en este dispositivo? No se borrarán las versiones de OneDrive ni tus datos locales. Puedes revocar el permiso también desde tu cuenta Microsoft.'))return;generation++;stopTimers();forgetTokens();pendingNode=null;await recordSet('cloud-auth',null);await saveMeta({enabled:false,rootId:null,baseHead:null,baselineRevision:null,lastSync:null,remoteExists:false});remoteNodes=[];remoteHeads=[];conflictReason='';statusCloud('off','No conectado');render()}
function renderConflicts(){
 const c=$('cloud-conflicts');if(!c)return;
 if(phase!=='conflict'){c.innerHTML='';return}
 const latest=remoteHeads[0];
 c.innerHTML=`<div class="card conflict-card"><h2>Sincronización pendiente</h2><p class="danger-note">${hEsc(conflictReason||notice)}</p><p class="muted small">No se han perdido tus datos locales. Saldo intenta utilizar automáticamente la versión más reciente.</p>${latest?`<p class="small">Última versión en OneDrive · ${hEsc(fmtTime(latest.date))}</p>`:''}<div class="button-row"><button class="primary" id="cloud-retry">Reintentar</button><button class="outline" id="cloud-backup-local">Guardar copia local</button></div>${fileHelp(latest,'cloud-manual')}</div>`;
 $('cloud-retry').onclick=()=>syncNow(true);$('cloud-backup-local').onclick=()=>backup().catch(e=>toast(e.message));
 if(latest){const picker=$('cloud-manual-file'),use=$('cloud-manual-use');picker.onchange=()=>use.disabled=!picker.files.length;
 use.onclick=async()=>{try{const {body}=await identifyRemoteFile(picker.files[0],remoteHeads.slice(0,1));await syncNow(true,body)}catch(e){toast(e.message)}}}
}
function requestVaultPassword(v){return new Promise((resolve,reject)=>{let settled=false;modal('Desbloquear la versión más reciente',`<p class="note">La última versión usa otra clave. Introduce la contraseña que elegiste para la bóveda de Saldo del otro dispositivo. No es la contraseña de Microsoft.</p><form id="other-vault-form"><label>Contraseña de la bóveda</label><input id="other-vault-pass" type="password" autocomplete="current-password" minlength="12" required><p class="muted small" id="other-vault-error" role="status"></p><div class="button-row"><button class="outline" type="button" id="other-vault-cancel">Cancelar</button><button class="primary" type="submit">Desbloquear versión</button></div></form>`);let dialog=$('modal'),onClose=()=>{if(!settled){settled=true;let e=Error('Se necesita la contraseña de la versión más reciente para continuar.');e.passwordCancelled=true;reject(e)}};dialog.addEventListener('close',onClose,{once:true});$('other-vault-cancel').onclick=closeModal;$('other-vault-form').onsubmit=async e=>{e.preventDefault();let f=$('other-vault-pass'),b=e.target.querySelector('button[type=submit]');b.disabled=true;try{let opened=await openEnvelope(v,f.value);f.value='';settled=true;dialog.removeEventListener('close',onClose);closeModal();resolve(opened)}catch(err){$('other-vault-error').textContent=err.message;b.disabled=false}}})}

function cancelRemote(){pendingNode=null}function unwrap(v){if(v?.format==='saldo-cloud-v2'&&validEnvelope(v.vault))return v.vault;return v}
return {init,onUnlock,onLock,onSaved,connectDialog,settingsHtml,bindSettings,syncNow,isApplying:()=>applying,decide,compareNewest,pristineVault,makeNode,parseNode,getHeads,verifyNode,allowedDownload,downloadAddress,resolveDownload,identifyRemoteFile,cancelRemote,unwrap,reaches};})();
