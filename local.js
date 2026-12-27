'use strict'
/* Version installée : le stock est gardé sur ce téléphone (IndexedDB), avec la même interface que la version Claude. */
{
const base=new Promise((ok,no)=>{const r=indexedDB.open('rayon-conserves',1);r.onupgradeneeded=()=>r.result.createObjectStore('docs');r.onsuccess=()=>ok(r.result);r.onerror=()=>no(r.error)})
const tx=(mode,fn)=>base.then(b=>new Promise((ok,no)=>{const t=b.transaction('docs',mode),r=fn(t.objectStore('docs'));t.oncomplete=()=>ok(r?.result);t.onabort=t.onerror=()=>no({code:t.error?.name==='QuotaExceededError'?'quota_exceeded':'unavailable',message:String(t.error)})}))
const subs=new Set(),meta={fromCache:false,hasPendingWrites:false},canal=new BroadcastChannel('rayon-conserves')
const fire=()=>subs.forEach(f=>f())
canal.onmessage=fire
const changed=()=>{fire();canal.postMessage(1);window.drive?.change()}
const merge=(a,b)=>{const o={...a};for(const k in b)o[k]=b[k]&&typeof b[k]==='object'&&!Array.isArray(b[k])?merge(o[k]||{},b[k]):b[k];return o}
const snap=(path,v)=>({id:path.split('/').pop(),exists:v!==undefined,data:()=>v,metadata:meta})
const listen=(read,next,error)=>{const f=()=>read().then(next,e=>error?.(e));subs.add(f);f();return()=>subs.delete(f)}
const doc=path=>{const get=async()=>snap(path,await tx('readonly',s=>s.get(path)));return {get,
 set:async v=>{await tx('readwrite',s=>s.put(v,path));changed()},
 update:async v=>{let miss=false;await tx('readwrite',s=>{const r=s.get(path);r.onsuccess=()=>{if(r.result===undefined)miss=true;else s.put(merge(r.result,v),path)};return r});if(miss)throw {code:'invalid_argument'};changed()},
 delete:async()=>{await tx('readwrite',s=>s.delete(path));changed()},
 onSnapshot:(n,e)=>listen(get,n,e)}}
const collection=c=>{let by,down,max=1/0;const range=IDBKeyRange.bound(c+'/',c+'/\uffff')
 const read=async()=>{const b=await base,t=b.transaction('docs').objectStore('docs'),p=r=>new Promise((ok,no)=>{r.onsuccess=()=>ok(r.result);r.onerror=()=>no(r.error)});const [k,v]=await Promise.all([p(t.getAllKeys(range)),p(t.getAll(range))])
  let d=k.map((x,i)=>snap(x,v[i]));if(by)d.sort((a,b)=>(a.data()[by]<b.data()[by]?-1:1)*(down?-1:1));d=d.slice(0,max);return {docs:d,size:d.length,empty:!d.length,metadata:meta}}
 const q={orderBy:(f,o)=>{by=f;down=o==='desc';return q},limit:n=>{max=n;return q},get:read,onSnapshot:(n,e)=>listen(read,n,e)};return q}
const downloads={save:async({filename,data})=>{const a=document.createElement('a');a.href=URL.createObjectURL(data instanceof Blob?data:new Blob([data]));a.download=filename;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),6e4);return {status:'saved'}}}
/* Photo réduite et gardée dans la fiche, pour rester visible hors ligne. */
const reduire=async blob=>{const im=await createImageBitmap(blob),k=Math.min(1,320/Math.max(im.width,im.height)),c=document.createElement('canvas');c.width=Math.max(1,Math.round(im.width*k));c.height=Math.max(1,Math.round(im.height*k))
 const g=c.getContext('2d');g.fillStyle='#fff';g.fillRect(0,0,c.width,c.height);g.drawImage(im,0,0,c.width,c.height);im.close();return c.toDataURL('image/jpeg',.82)}
/* Vrai fichier .xlsx (archive zip sans compression) : Google Sheets sur Android lit mal les accents d'un fichier CSV. */
window.classeur=(nom,lignes,largeurs)=>{const enc=new TextEncoder(),x=v=>String(v).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g,'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;')
 const X='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n',S='http://schemas.openxmlformats.org/',O=S+'officeDocument/2006/relationships',M=S+'spreadsheetml/2006/main',T='application/vnd.openxmlformats-officedocument.spreadsheetml.'
 const cell=(v,c,r)=>{const a=String.fromCharCode(65+c)+(r+1),s=r?'':' s="1"';return v===''||v==null?'':typeof v==='number'?`<c r="${a}"${s}><v>${v}</v></c>`:`<c r="${a}"${s} t="inlineStr"><is><t xml:space="preserve">${x(v)}</t></is></c>`}
 const F={'[Content_Types].xml':`<Types xmlns="${S}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${T}sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${T}worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${T}styles+xml"/></Types>`,
 '_rels/.rels':`<Relationships xmlns="${S}package/2006/relationships"><Relationship Id="rId1" Type="${O}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
 'xl/workbook.xml':`<workbook xmlns="${M}" xmlns:r="${O}"><sheets><sheet name="${x(nom)}" sheetId="1" r:id="rId1"/></sheets></workbook>`,
 'xl/_rels/workbook.xml.rels':`<Relationships xmlns="${S}package/2006/relationships"><Relationship Id="rId1" Type="${O}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${O}/styles" Target="styles.xml"/></Relationships>`,
 'xl/styles.xml':`<styleSheet xmlns="${M}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFB3261B"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf xfId="0"/><xf xfId="0" fontId="1" fillId="2" applyFont="1" applyFill="1"/></cellXfs></styleSheet>`,
 'xl/worksheets/sheet1.xml':`<worksheet xmlns="${M}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${largeurs.map((l,i)=>`<col min="${i+1}" max="${i+1}" width="${l}" customWidth="1"/>`).join('')}</cols><sheetData>${lignes.map((l,r)=>`<row r="${r+1}">${l.map((v,c)=>cell(v,c,r)).join('')}</row>`).join('')}</sheetData></worksheet>`}
 const crc=d=>{let c=-1;for(const b of d){c^=b;for(let k=8;k--;)c=c>>>1^(c&1?0xedb88320:0)}return ~c>>>0}
 const bloc=(n,f)=>{const v=new DataView(new ArrayBuffer(n));f(v);return new Uint8Array(v.buffer)},corps=[],index=[];let pos=0,ti=0
 for(const [k,t] of Object.entries(F)){const n=enc.encode(k),d=enc.encode(X+t),c=crc(d),tete=(v,o)=>{v.setUint16(o,20,true);v.setUint16(o+2,0x800,true);v.setUint16(o+8,33,true);v.setUint32(o+10,c,true);v.setUint32(o+14,d.length,true);v.setUint32(o+18,d.length,true);v.setUint16(o+22,n.length,true)}
  corps.push(bloc(30,v=>{v.setUint32(0,0x04034b50,true);tete(v,4)}),n,d);index.push(bloc(46,v=>{v.setUint32(0,0x02014b50,true);v.setUint16(4,20,true);tete(v,6);v.setUint32(42,pos,true)}),n);pos+=30+n.length+d.length;ti+=46+n.length}
 const nb=Object.keys(F).length;return new Blob([...corps,...index,bloc(22,v=>{v.setUint32(0,0x06054b50,true);v.setUint16(8,nb,true);v.setUint16(10,nb,true);v.setUint32(12,ti,true);v.setUint32(16,pos,true)})],{type:T+'sheet'})}
const assets={upload:async b=>({id:await reduire(b)}),delete:async()=>{}}
/* Reconnaissance directe : nom chez Open Food Facts, photo chez E.Leclerc, sinon celle d’Open Food Facts. Seul le code-barres est envoyé. */
const OFF='https://world.openfoodfacts.org/api/v2/product/',CHAMPS='code,product_name_fr,product_name,brands,quantity,image_front_url,image_front_small_url'
const appel=(u,ms,headers)=>fetch(u,{signal:AbortSignal.timeout(ms),credentials:'omit',cache:'no-store',redirect:'error',referrerPolicy:'no-referrer',headers})
const image=async(u,ms)=>{const r=await appel(u,ms),b=r.ok?await r.blob():null;if(!b?.type.startsWith('image/')||b.type.includes('svg'))throw 0;(await createImageBitmap(b)).close();return b}
const fiche=async c=>{const r=await appel(OFF+c+'.json?fields='+CHAMPS,8000,{'X-User-Agent':'RayonConserves/1.0'});if(r.status===404)return null;if(!r.ok)throw 0;const d=await r.json();return d.status===1&&d.product?.code===c?d.product:null}
const leclerc=(c,n)=>'https://fgellaobb.filerobot.com/'+c+'?fit=fit&fmt=pjpeg&hei='+n+'&op_sharpen=1&qlt=85&resmode=bilin&trim=0.5&wid='+n
/* Photo en grand, demandée seulement quand on l’ouvre : mêmes sources, dans le même ordre. */
window.grande=c=>image(leclerc(c,900),15000).catch(async()=>{const u=(await fiche(c))?.image_front_url;if(!/^https:\/\/images\.openfoodfacts\.org\/images\/products\//.test(u))throw 0;return image(u.replace(/\.400\.jpg$/,'.full.jpg'),15000).catch(()=>image(u,15000))})
window.chercheur=async c=>{if(!navigator.onLine)throw {code:'hors_ligne'}
 const [f,l]=await Promise.allSettled([fiche(c),image(leclerc(c,450),5000)])
 const p=f.value,t=(v,n)=>typeof v==='string'?v.replace(/\s+/g,' ').trim().slice(0,n):'';let blob=l.value||null,de=blob?'photo E.Leclerc':''
 if(!blob&&p){const u=p.image_front_url||p.image_front_small_url;if(/^https:\/\/images\.openfoodfacts\.org\/images\/products\//.test(u))blob=await image(u,8000).catch(()=>null);if(blob)de='photo Open Food Facts (CC BY-SA)'}
 if(f.status==='rejected'&&!blob)throw {code:'reponse'}
 if(!p&&!blob)return null
 const s=[p?'fiche Open Food Facts':'',de].filter(Boolean).join(', ')
 return {nom:t(p?.product_name_fr,120)||t(p?.product_name,120),marque:t(p?.brands,300).split(',')[0].slice(0,60),format:t(p?.quantity,40),blob,source:'Source : '+s}}
window.claude={use:async n=>n==='db'?(await base,{doc,collection}):n==='downloads'?downloads:n==='assets'?assets:null}
/* Sauvegarde complète : indispensable, car le stock n'existe que sur ce téléphone. */
window.sauvegarde={
 lire:async()=>{const b=await base,t=b.transaction('docs').objectStore('docs'),p=r=>new Promise((ok,no)=>{r.onsuccess=()=>ok(r.result);r.onerror=()=>no(r.error)});const [k,v]=await Promise.all([p(t.getAllKeys()),p(t.getAll())]);return {format:'rayon-conserves-1',date:new Date().toISOString(),docs:Object.fromEntries(k.map((x,i)=>[x,v[i]]))}},
 remettre:async j=>{const e=Object.entries(j?.docs||{});if(j?.format!=='rayon-conserves-1'||!e.every(([k,v])=>/^(produits\/\d{4,18}|mouvements\/\d{4}-\d\d-\d\d|reglages\/mail)$/.test(k)&&v&&typeof v==='object'&&(!k.startsWith('produits/')||v.code===k.slice(9)&&typeof v.nom==='string'&&Number.isInteger(v.qte)&&v.qte>=0)))throw Error('format');await tx('readwrite',s=>{s.clear();for(const [k,v] of e)s.put(v,k)});changed();return e.filter(([k])=>k.startsWith('produits/')).length}}
/* Google Sheet : après chaque changement, tout le stock (sans les photos) est envoyé au script de la personne.
   L’adresse et la clé viennent du lien « Relier un téléphone » et restent sur ce téléphone, jamais dans le code du site. */
{
const lis=k=>{try{return JSON.parse(localStorage.getItem('drive.'+k))}catch{return null}},ecris=(k,v)=>v==null?localStorage.removeItem('drive.'+k):localStorage.setItem('drive.'+k,JSON.stringify(v))
const bonne=l=>/^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(l?.url)&&/^[a-f0-9]{64}$/.test(l?.cle)
let timer,occupe=false,force=false,etat={},essai=0;const vus=new Set()
const dire=x=>{etat=x;vus.forEach(f=>f(x))}
const appel=async x=>{const l=lis('lien'),r=await fetch(l.url,{method:'POST',credentials:'omit',referrerPolicy:'no-referrer',signal:AbortSignal.timeout(45000),body:JSON.stringify({...x,cle:l.cle})}),j=await r.json();if(!j.ok)throw j;return j}
const paquet=async()=>{const s=await window.sauvegarde.lire(),min=Date.now()-31*864e5,o={};for(const [k,v] of Object.entries(s.docs)){if(k.startsWith('mouvements/')&&new Date(k.slice(11))<min)continue;const {photo,...x}=v;o[k]=x}return o}
async function envoyer(){clearTimeout(timer);if(!lis('lien')||occupe)return;if(lis('attente')==null)return dire({t:'ok',date:lis('date')})
 if(!navigator.onLine)return dire({t:'attente'})
 occupe=true;dire({t:'envoi'});const n=lis('attente')
 try{const r=await appel({action:'ecrire',appareil:lis('appareil'),force,docs:await paquet()});force=false;essai=0;ecris('date',r.date);ecris('nouveaux',r.nouveaux||null);if(lis('attente')===n)ecris('attente',null);dire({t:'ok',date:r.date})}
 catch(e){if(['autre','cle'].includes(e?.erreur))dire({t:e.erreur,produits:e.produits,date:e.date});else{dire({t:'attente',souci:navigator.onLine});timer=setTimeout(envoyer,Math.min(600000,15000*2**essai++))}}
 occupe=false;if(etat.t==='ok'&&lis('attente')!=null)timer=setTimeout(envoyer,500)}
window.drive={
 change(){if(!lis('lien'))return;ecris('attente',Date.now()+Math.random());if(['autre','cle'].includes(etat.t)&&!force)return;if(!occupe)dire({t:'attente'});clearTimeout(timer);timer=setTimeout(envoyer,1500)},
 suivre(f){vus.add(f);f(etat)},relie:()=>!!lis('lien'),envoyer(){ecris('attente',lis('attente')??Date.now());return envoyer()},
 mail:x=>appel({action:'mail',...x}),
 /* Produits préparés dans l’onglet « À importer » du tableau. */
 nouveaux:()=>lis('lien')&&lis('nouveaux')||0,importer:async()=>(await appel({action:'importer'})).produits,importe:()=>ecris('nouveaux',null),
 /* Lien reçu dans l’adresse : rendu à la page, qui demande confirmation. */
 recu(){const m=location.hash.match(/^#drive=([\w-]+)$/);if(!m)return null;history.replaceState(null,'',location.pathname);try{const l=JSON.parse(atob(m[1].replaceAll('-','+').replaceAll('_','/')));return bonne(l)?l:null}catch{return null}},
 relier(l){if(!bonne(l))return;ecris('lien',{url:l.url,cle:l.cle});if(!lis('appareil'))ecris('appareil',crypto.randomUUID());ecris('attente',Date.now());etat={};return envoyer()},
 couper(){clearTimeout(timer);for(const k of ['lien','attente','date','nouveaux'])ecris(k,null);dire({})},
 remplacer(){force=true;ecris('attente',Date.now());return envoyer()},
 async reprendre(){const r=await appel({action:'lire'});if(!r.sauvegarde)throw 0;const ici=(await window.sauvegarde.lire()).docs,d=r.sauvegarde.docs;for(const k in d)if(ici[k]?.photo)d[k].photo=ici[k].photo;force=true;return window.sauvegarde.remettre(r.sauvegarde)}}
addEventListener('online',envoyer);addEventListener('load',()=>{/* Nouvelles colonnes du tableau : un envoi complet, une seule fois. */if(lis('lien')&&lis('colonnes')!==3){ecris('colonnes',3);ecris('attente',lis('attente')??Date.now())}envoyer()});document.addEventListener('visibilitychange',()=>{if(!document.hidden)envoyer()})
}
navigator.storage?.persist?.()
if('serviceWorker'in navigator){navigator.serviceWorker.register('sw.js')
 /* Nouvelle version prête : on recharge, sauf au milieu d'une saisie. */
 let avant=!!navigator.serviceWorker.controller;navigator.serviceWorker.addEventListener('controllerchange',()=>{if(avant&&!document.querySelector('dialog[open]')&&!document.activeElement?.matches('input,textarea,select'))location.reload();avant=true})}
}
