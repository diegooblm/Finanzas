/* Local parsers for explicitly permitted notification templates. No HTML execution. */
'use strict';
const MailParse=(()=>{
 const clean=s=>String(s??'').replace(/[\u00a0\u202f]/g,' ').replace(/\r/g,'').trim();
 const norm=s=>clean(s).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/\s+/g,' ');
 const cents=s=>{let v=Formats.number(clean(s),'es');return v!==null&&Number.isSafeInteger(Math.round(v*100))?Math.round(v*100):null};
 const euro='([+-]?(?:\\d{1,3}(?:\\.\\d{3})+|\\d+)[,.]\\d{2})\\s*(?:EUR|€)';
 function validDate(y,m,d){const t=`${y}-${String(m).padStart(2,'0')}-${String(d).padStart(2,'0')}`;return Formats.isoDate(t)===t?t:''}
 function madridDate(s){let d=new Date(s);if(!Number.isFinite(d.getTime()))return '';let p=new Intl.DateTimeFormat('en-CA',{timeZone:'Europe/Madrid',year:'numeric',month:'2-digit',day:'2-digit'}).formatToParts(d);return ['year','month','day'].map(k=>p.find(x=>x.type===k).value).join('-')}
 function trDate(s){let t=clean(s),m=t.match(/^(\d{1,2})\s+([A-Za-z]{3,9})\s+(\d{4})(?:\s+(?:at\s+)?(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\s*(AM|PM))?)?$/i);if(m){let mn=['jan','feb','mar','apr','may','jun','jul','aug','sep','oct','nov','dec'].indexOf(m[2].slice(0,3).toLowerCase())+1;let date=validDate(m[3],mn,m[1]);if(!date||!m[4]||+m[4]>23||+m[5]>59||+(m[6]||0)>59)return null;let h=+m[4];if(m[7]){if(h<1||h>12)return null;h=h%12+(m[7].toUpperCase()==='PM'?12:0)}return {date,time:`${String(h).padStart(2,'0')}:${m[5]}:${m[6]||'00'}`}}m=t.match(/^(\d{1,2})[/.](\d{1,2})[/.](\d{4})[ ,]+(\d{1,2}):(\d{2})(?::(\d{2}))?$/);if(m&&+m[4]<24&&+m[5]<60&&+(m[6]||0)<60){let date=validDate(m[3],m[2],m[1]);if(date)return {date,time:`${String(m[4]).padStart(2,'0')}:${m[5]}:${m[6]||'00'}`}}return null}
 // Two independent random numbers from native Shortcuts; accept locale grouping.
 function walletId(s){let m=clean(s).match(/^([\d.,\s]+)-([\d.,\s]+)$/);if(!m)return '';let a=m[1].replace(/\D/g,''),b=m[2].replace(/\D/g,'');return /^[1-9]\d{8}$/.test(a)&&/^[1-9]\d{8}$/.test(b)?a+'-'+b:''}
 function trRows(text){let rows=[],annotations=[],invalid=0,seen=new Map();
  for(let line of clean(text).split('\n')){
   if(!line.trim())continue;let p=line.split('|').map(clean);
   if(p[0]==='SALDO-INFO'){
    let wid=walletId(p[1]);if(!wid||p.length!==4||p[2].length>80||p[3].length>4000){invalid++;continue}
    let note;try{note=clean(decodeURIComponent(p[3])).replace(/[\r\n\t]+/g,' ').slice(0,200)}catch{invalid++;continue}
    let category=p[2];if(['automatica','automatico','-',''].includes(norm(category)))category='';if(note==='-')note='';
    if(category||note)annotations.push({walletId:wid,category,note,sourceKey:'tr-info|'+wid+'|'+JSON.stringify([category,note])});
    continue
   }
   if((p.length!==5&&p.length!==6)||norm(p[4])!=='trade republic'){if(line.includes('|'))invalid++;continue}
   let [merchant,name,raw,when]=p,d=trDate(when),a=/^(?:[+-]?\d+(?:[.,]\d{2})|[+-]?\d{1,3}(?:\.\d{3})+,\d{2})\s*(?:EUR|€)$/i.test(raw)?cents(raw):null;
   if(!d||!a||!merchant||merchant.length>300){invalid++;continue}
   let wid=p.length===6?walletId(p[5]):'';
   // If the optional ID was formatted unexpectedly, retain the payment in legacy format.
   if(p.length===6&&!wid)invalid++;
   let concept=norm(merchant)===norm(name)||!name?merchant:merchant+' · '+name,signature=[d.date,d.time,norm(merchant),norm(name),a].join('|'),occ=wid?0:(seen.get(signature)||0)+1;if(!wid)seen.set(signature,occ);
   rows.push({bank:'Trade Republic',date:d.date,time:d.time,amount:-a,concept:concept.slice(0,500),kind:a>0?'card':'uncertain',sourceKey:wid?'tr2|'+wid:'tr|'+signature+'|'+occ,sourceDate:when,walletId:wid,walletMerchant:merchant.slice(0,300)});
  }return {rows,annotations,invalid}
 }
 function bankRows(m,text){const sender=norm(m.from?.emailAddress?.address),subject=norm(m.subject).replace(/^(?:fw|fwd|rv|re):\s*/,'').trim(),body=clean(text).replace(/\s+/g,' '),date=madridDate(m.receivedDateTime),stamp=m.receivedDateTime||'',sourceKey='msg|'+(m.internetMessageId||m.id||'');if(!date||sourceKey==='msg|')return null;
 if(sender==='bankinter_responde@bankinter.com'&&subject==='aviso sobre cuenta'){
  let r=body.match(new RegExp('se ha (?:producido|efectuado|realizado) (?:un |una )?(ingreso|abono|pago|cargo|gasto)\\s+(?:por|de)\\s+'+euro,'i'));
  if(!r)return {unknown:true,bank:'Bankinter'};let a=cents(r[2]),b=body.match(new RegExp('saldo final resultante\\s+(?:de\\s+)?'+euro,'i')),tail=body.match(/CTA\.CORR\.\s*[^\s]*?(\d{4})(?=\s)/i);if(!a||a<0)return {unknown:true,bank:'Bankinter'};let incoming=/ingreso|abono/i.test(r[1]);return {bank:'Bankinter',date,amount:incoming?a:-a,concept:incoming?'Ingreso · aviso Bankinter':'Pago · aviso Bankinter',kind:incoming?'income':'expense',reportedBalance:b?cents(b[1]):null,tail:tail?.[1]||'',sourceKey,stamp};
 }
 if(sender==='santanderinforma@comunicaciones.bancosantander.es'){
  if(subject.startsWith('¡ey! echale un ojo a tu saldo')){let b=body.match(new RegExp('tienes disponible\\s+'+euro,'i')),tail=body.match(/cuenta terminada en\s*\*{0,6}(\d{4})/i);return b?{bank:'Santander',date,kind:'balance',reportedBalance:cents(b[1]),tail:tail?.[1]||'',sourceKey,stamp}:{unknown:true,bank:'Santander'}}
  if(subject.startsWith('¡transferencia realizada!')){let r=body.match(new RegExp('tu transferencia de\\s+'+euro+'\\s+desde la cuenta acabada en\\s*\\*{0,6}(\\d{4})\\s+se ha enviado correctamente','i'));let a=r?cents(r[1]):null;return a>0?{bank:'Santander',date,amount:-a,concept:'Transferencia enviada · aviso Santander',kind:'transfer',tail:r[2],sourceKey,stamp}:{unknown:true,bank:'Santander'}}
  return {unknown:true,bank:'Santander'};
 }
 return null;
 }
 function nearby(a,b,days=3){return Math.abs(Date.parse(a+'T12:00:00Z')-Date.parse(b+'T12:00:00Z'))<=days*86400000}
 function similar(a,b){let x=norm(a),y=norm(b);return x.length>=3&&y.length>=3&&(x===y||x.includes(y)||y.includes(x))}
 return {trRows,bankRows,madridDate,nearby,similar,norm};
})();
