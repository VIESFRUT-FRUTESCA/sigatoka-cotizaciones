'use strict';
/* Viesfrut · Sigatoka Cotizaciones (repo propio VIESFRUT-FRUTESCA/sigatoka-cotizaciones)
   Recomendación del ingeniero (foto, PDF o Excel) → precios de proveedores y comparativo → la gerencia aprueba el
   proveedor de cada producto → cotización por hacienda y compras → botón «Llenar Excel»: escribe el ciclo en el
   PLAN SIGATOKA (todas las pestañas) y agrega la hoja COT. CICLO en Cotizaciones a Proveedores, en Dropbox.
   Usuarios, contraseñas y conexión a Dropbox: los mismos de Evaluación de labores y Despachos.
   Datos: carpeta de la app en Dropbox /sigatoka/ (config.json y ciclos/<año>-<ciclo>.json). */

const $=s=>document.querySelector(s);
const esc=v=>String(v==null?'':v).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const xesc=v=>String(v==null?'':v).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const uid=()=>Date.now().toString(36)+Math.random().toString(36).slice(2,8);
const pad=n=>String(n).padStart(2,'0');
const dstr=d=>d.getFullYear()+'-'+pad(d.getMonth()+1)+'-'+pad(d.getDate());
const today=()=>dstr(new Date());
const isoWeek=s=>{if(!s)return '';const[y,m,d]=s.split('-').map(Number);const t=new Date(Date.UTC(y,m-1,d));const dn=t.getUTCDay()||7;t.setUTCDate(t.getUTCDate()+4-dn);const y0=new Date(Date.UTC(t.getUTCFullYear(),0,1));return Math.ceil(((t-y0)/864e5+1)/7)};
const MES3=['ene','feb','mar','abr','may','jun','jul','ago','sep','oct','nov','dic'];
const fdl=s=>{const p=String(s||'').split('-');return p.length<3?(s||''):`${+p[2]} ${MES3[p[1]-1]} ${p[0]}`};
const fdt=t=>{if(!t)return '';const d=new Date(t);return `${d.getDate()} ${MES3[d.getMonth()]} ${pad(d.getHours())}:${pad(d.getMinutes())}`};
const num=v=>{if(typeof v==='number')return isFinite(v)?v:0;let s=String(v??'').trim();if(!s)return 0;const c=s.lastIndexOf(','),d=s.lastIndexOf('.');if(c>-1&&d>-1)s=c>d?s.replace(/\./g,'').replace(',','.'):s.replace(/,/g,'');else if(c>-1)s=s.replace(',','.');const n=parseFloat(s.replace(/[^\d.\-]/g,''));return isFinite(n)?n:0};
const f2=n=>(+n||0).toLocaleString('es-EC',{minimumFractionDigits:2,maximumFractionDigits:2});
const f1=n=>(+n||0).toLocaleString('es-EC',{maximumFractionDigits:2});
const usd=n=>'$'+f2(n);
const usd0=n=>'$'+(+n||0).toLocaleString('es-EC',{maximumFractionDigits:0});
const norm=s=>String(s||'').toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/[^A-Z0-9]/g,'');
const hex=b=>[...new Uint8Array(b)].map(x=>x.toString(16).padStart(2,'0')).join('');
const sha=async s=>hex(await crypto.subtle.digest('SHA-256',new TextEncoder().encode(s)));
const b64d=s=>Uint8Array.from(atob(s),c=>c.charCodeAt(0));
const b64u=b=>btoa(String.fromCharCode(...new Uint8Array(b))).replace(/\+/g,'-').replace(/\//g,'_').replace(/=+$/,'');
const hdrJson=o=>JSON.stringify(o).replace(/[\u007f-\uffff]/g,c=>'\\u'+c.charCodeAt(0).toString(16).padStart(4,'0'));
const toast=(m,bad)=>{const t=$('#toast');t.textContent=m;t.classList.toggle('bad',!!bad);t.classList.add('on');clearTimeout(t._h);t._h=setTimeout(()=>t.classList.remove('on'),bad?6000:3200)};
const loadJs=src=>new Promise((res,rej)=>{if(document.querySelector(`script[src="${src}"]`))return res();const s=document.createElement('script');s.src=src;s.onload=res;s.onerror=()=>rej(new Error('Sin internet para cargar '+src.split('/').pop()));document.head.appendChild(s)});
const LIB={xlsx:'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js',pdf:'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.min.js',pdfw:'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js',ocr:'https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.min.js',zip:'https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js'};

/* ================= base del equipo ================= */
const mkDB=(name,ver,up)=>{let p;const open=()=>p||(p=new Promise((res,rej)=>{const r=indexedDB.open(name,ver);r.onupgradeneeded=e=>up(r.result,e.oldVersion);r.onsuccess=()=>res(r.result);r.onerror=()=>rej(r.error)}));
 const tx=async(st,mode,fn)=>{const d=await open();return new Promise((res,rej)=>{const t=d.transaction(st,mode);const s=t.objectStore(st);let out;Promise.resolve(fn(s)).then(v=>out=v);t.oncomplete=()=>res(out);t.onerror=()=>rej(t.error)})};
 const req=r=>new Promise((res,rej)=>{r.onsuccess=()=>res(r.result);r.onerror=()=>rej(r.error)});
 return{get:(st,k)=>tx(st,'readonly',s=>req(s.get(k))),put:(st,v,k)=>tx(st,'readwrite',s=>{k===undefined?s.put(v):s.put(v,k)}),del:(st,k)=>tx(st,'readwrite',s=>{s.delete(k)}),all:st=>tx(st,'readonly',s=>req(s.getAll()))}};
const DB=mkDB('sigatoka-ciclos',1,d=>{d.createObjectStore('kv');d.createObjectStore('ciclos',{keyPath:'id'})});
const EVDB=mkDB('evaluaciones-campo',1,d=>{d.createObjectStore('kv');d.createObjectStore('evals',{keyPath:'id'});const f=d.createObjectStore('fotos',{keyPath:'id'});f.createIndex('ev','ev')});

/* ================= valores de partida ================= */
const ESTADOS={borrador:'Borrador',por_aprobar:'Por aprobar',devuelto:'Devuelto',aprobado:'Aprobado',excel:'En el plan',fumigado:'Fumigado'};
const PASOS=['Recomendación','Precios','Aprobación','Cotización','Plan','Fumigado'];
const pasoDe=c=>!c?0:c.estado==='fumigado'?6:c.estado==='excel'?5:c.estado==='aprobado'?4:c.estado==='por_aprobar'?2:(c.productos||[]).some(p=>p.cat!=='aceite'&&Object.values((c.precios||{})[p.id]||{}).some(v=>v))?2:(c.productos||[]).length?1:0;
const CATS={fungicida:'Fungicida',nematicida:'Nematicida',bioestimulante:'Bioestimulante',micro:'Microelemento',foliar:'Foliar',aceite:'Aceite agrícola',emulsificante:'Emulsificante'};
const FUNG='/PRODUCCION E INVENTARIO/INVENTARIO/FUNGICIDAS';
const SCFG0={
 proveedores:['ICAPAR','FERTISA','AGRIPAC','ECUAQUIMICA','DELMONT','FERPAC'],
 operacion:{avion:11.30,dron:17.00,aceite:8.80},
 planPath:FUNG+'/PLAN SIGATOKA VIESFRUT_2027 real_VA_28ciclos_v4.xlsx',
 cotPath:FUNG+'/Cotizaciones a Proveedores 2026.xlsx',
 respaldos:FUNG+'/ciclos-app/respaldos',
 haciendas:[
  {n:'PAULITA',emp:'VIESFRUT',avion:'PAULITA',dron:''},
  {n:'PREVISORA 1-2',emp:'VIESFRUT',avion:'PREVI 1&2_avion',dron:'PREVI 1&2_drone'},
  {n:'FRUTA DE PAN',emp:'VIESFRUT',avion:'F. DE PAN_avion',dron:'F. DE PAN_drone'},
  {n:'M. AUXILIADORA',emp:'VIESFRUT',avion:'MA. AUXI',dron:''},
  {n:'PORVENIR',emp:'VIESFRUT',avion:'PORVENIR',dron:''},
  {n:'PREVISORA 3',emp:'VIESFRUT',avion:'PREVISORA3',dron:''},
  {n:'SAN JUAN 3',emp:'VIESFRUT',avion:'SAN JUAN_avion (3)',dron:'SAN JUAN_drone (3)'},
  {n:'SAN JUAN 2',emp:'FRUTESCA',avion:'SAN JUAN_avion (2)',dron:''}],
 productos:{
  CORBEL:{ing:'FENPROPIMORPH',cat:'fungicida',plan:'Corbel',sgtk:true,u:'LTS'},
  EMTHANE:{ing:'MANCOZEB',cat:'fungicida',plan:'Emthane',sgtk:true,u:'LTS'},
  CARRIER:{ing:'',cat:'emulsificante',plan:'Carrier',sgtk:true,u:'LTS'},
  ACEITE:{ing:'',cat:'aceite',plan:'Banole',sgtk:true,u:'GLS'},
  BASFOLIARKELP:{ing:'EXTRACTO DE ALGA ECKLONIA',cat:'bioestimulante',plan:'Basfoliar Kelp',sgtk:false,u:'LTS'}},
 permisos:{},plan:null,u:0};
let cfg={users:[],fincas:{},dbx:null};
let scfg=JSON.parse(JSON.stringify(SCFG0));
let ciclos={};let curId=null,me=null;let busy='';
const saveCfg=()=>DB.put('kv',cfg,'cfg');
const saveScfg=()=>DB.put('kv',scfg,'scfg');
const cur=()=>ciclos[curId]||null;
const cid=c=>c.anio+'-'+pad(c.ciclo);
const ordC=(a,b)=>(b.anio*100+(+b.ciclo))-(a.anio*100+(+a.ciclo));

/* ================= usuarios y permisos ================= */
const PERMS=[['admin','Superusuario: todo, incluidos Ajustes y usuarios'],['compras','Compras: recomendación, precios y llenar Excel'],['aprobar','Gerencia: aprobar proveedores'],['ver','Solo consultar']];
/* secciones que se le pueden dar o quitar a cada usuario (si no se eligen, ve las de su rol) */
const SECS=[['inicio','Inicio'],['recomendacion','Recomendación'],['precios','Precios'],['aprobar','Aprobación'],['cotizacion','Cotización'],['plan','Plan'],['dashboard','Dashboard']];
const findUser=u=>cfg.users.find(x=>String(x.usuario).trim().toLowerCase()===String(u).trim().toLowerCase());
const permOf=u=>(u&&scfg.permisos&&scfg.permisos[u.id])||{};
const tienePerm=u=>!!u&&u.act!==false&&(u.super||PERMS.some(([k])=>permOf(u)[k]));
const esSuper=u=>!!u&&(u.super||!!permOf(u).admin);
const can=p=>!!me&&me.act!==false&&(esSuper(me)||(p!=='super'&&!!permOf(me)[p]));
const secOk=k=>{if(!me)return false;if(esSuper(me)||k==='ajustes')return true;const s=permOf(me).sec;return !Array.isArray(s)||s.includes(k)};
async function hashPass(pass,salt){const k=await crypto.subtle.importKey('raw',new TextEncoder().encode(pass),'PBKDF2',false,['deriveBits']);const bits=await crypto.subtle.deriveBits({name:'PBKDF2',hash:'SHA-256',salt:new TextEncoder().encode(salt),iterations:120000},k,256);return hex(bits)}
async function checkLocal(usuario,pw){const u=findUser(usuario);if(!u||u.act===false||!u.hash)return null;return (await hashPass(pw,u.salt))===u.hash?u:null}

/* ================= Dropbox: carpeta de la app (mismo llavero de Evaluación de labores) ================= */
const DBX_KEY='op9snb8kuor4s1r';
const ACCESO_URL='https://dl.dropboxusercontent.com/scl/fi/o2w937xq6zx76gipewzw4/acceso.json?rlkey=157iu0j0hyduslgujyjq8deiw&dl=1';
const DBX={tok:null,exp:0,busy:false,err:''};
const dbxOn=()=>!!(cfg.dbx&&cfg.dbx.refresh);
async function tokFor(st,key,refresh){if(st.tok&&Date.now()<st.exp)return st.tok;
 const r=await fetch('https://api.dropboxapi.com/oauth2/token',{method:'POST',body:new URLSearchParams({grant_type:'refresh_token',refresh_token:refresh,client_id:key})});const j=await r.json().catch(()=>({}));
 if(!j.access_token){const e=new Error(j.error==='invalid_grant'?'El permiso de Dropbox fue retirado: un superusuario debe volver a conectarlo':'Sin acceso a Dropbox');e.auth=true;throw e}
 st.tok=j.access_token;st.exp=Date.now()+((j.expires_in||14400)-60)*1000;return st.tok}
const dbxTok=()=>tokFor(DBX,(cfg.dbx&&cfg.dbx.key)||DBX_KEY,cfg.dbx.refresh);
async function dbxFetch(url,opt,st=DBX,tokFn=dbxTok,extra){const r=await fetch(url,{method:'POST',body:opt.body,headers:Object.assign({Authorization:'Bearer '+await tokFn()},extra||{},opt.headers)});if(r.status===401)st.tok=null;if(!r.ok){const t=await r.text();const e=new Error(t);e.status=r.status;throw e}return r}
const dbxRpc=(ep,body)=>dbxFetch('https://api.dropboxapi.com/2/'+ep,{headers:{'Content-Type':'application/json'},body:JSON.stringify(body)}).then(r=>r.json());
const dbxUp=(path,data)=>dbxFetch('https://content.dropboxapi.com/2/files/upload',{headers:{'Content-Type':'application/octet-stream','Dropbox-API-Arg':hdrJson({path,mode:'overwrite',mute:true})},body:data}).then(r=>r.json());
const dbxDown=path=>dbxFetch('https://content.dropboxapi.com/2/files/download',{headers:{'Dropbox-API-Arg':hdrJson({path})}});
const jsonBlob=o=>new Blob([JSON.stringify(o)],{type:'application/json'});

async function bootEval(){return false;try{const c=await EVDB.get('kv','cfg');if(!c)return false;let ch=false;
 if(c.users&&c.users.length&&!cfg.users.length){cfg.users=c.users;cfg.fincas=c.fincas||{};ch=true}
 if(c.dbx&&c.dbx.refresh&&!dbxOn()){cfg.dbx={key:c.dbx.key,refresh:c.dbx.refresh};ch=true}
 if(ch)await saveCfg();return ch}catch(e){return false}}
async function cloudJoin(usuario,pw){let d;try{const r=await fetch(ACCESO_URL+'&t='+Date.now(),{cache:'no-store'});if(!r.ok)throw 0;d=await r.json()}catch(x){return 'net'}
 const id=await sha('evl-usuario:'+String(usuario).trim().toLowerCase());const en=(d.c||[]).find(x=>x.id===id);if(!en)return 'none';
 let cr;try{const k=await crypto.subtle.importKey('raw',new TextEncoder().encode(pw),'PBKDF2',false,['deriveKey']);const key=await crypto.subtle.deriveKey({name:'PBKDF2',hash:'SHA-256',salt:new TextEncoder().encode(en.salt),iterations:310000},k,{name:'AES-GCM',length:256},false,['decrypt']);
  cr=JSON.parse(new TextDecoder().decode(await crypto.subtle.decrypt({name:'AES-GCM',iv:b64d(en.iv)},key,b64d(en.ct))))}catch(e){return 'bad'}
 cfg.dbx={key:cr.key,refresh:cr.refresh};await saveCfg();try{await pullCfg()}catch(e){return 'net'}return 'ok'}
async function pullCfg(){const Pth='/config/configuracion.json';const meta=await dbxRpc('files/get_metadata',{path:Pth});if(meta.rev===cfg.cfgRev)return false;
 const r=await (await dbxDown(Pth)).json();if(r.users)cfg.users=r.users;if(r.fincas)cfg.fincas=r.fincas;cfg.cfgRev=meta.rev;await saveCfg();
 if(me){const u=cfg.users.find(x=>x.id===me.id);if(!u||u.act===false){logout();return true}me=u;applyMe()}return true}

/* ajustes compartidos /sigatoka/config.json */
const SPATH='/sigatoka/config.json';
async function syncScfg(){let meta=null;try{meta=await dbxRpc('files/get_metadata',{path:SPATH})}catch(e){if(e.status!==409)throw e}
 if(scfg.dirty){const o=Object.assign({},scfg);delete o.dirty;delete o.rev;const r=await dbxUp(SPATH,jsonBlob(o));scfg.rev=r.rev;delete scfg.dirty;await saveScfg();return}
 if(meta&&meta.rev!==scfg.rev){const r=await (await dbxDown(SPATH)).json();scfg=Object.assign(JSON.parse(JSON.stringify(SCFG0)),r,{rev:meta.rev});await saveScfg()}}
const touchScfg=()=>{scfg.u=Date.now();scfg.dirty=1;saveScfg();syncSoon(300)};

/* ciclos /sigatoka/ciclos/<id>.json: gana la versión más nueva */
async function saveC(c){c.u=Date.now();c.sync=0;ciclos[c.id]=c;await DB.put('ciclos',c);syncSoon(900);try{(window.__bc=window.__bc||new BroadcastChannel('sigatoka')).postMessage(c.id)}catch(e){}}
async function pullCiclos(){let res;try{res=await dbxRpc('files/list_folder',{path:'/sigatoka/ciclos'})}catch(e){if(e.status===409)return;throw e}
 let ents=res.entries;while(res.has_more){res=await dbxRpc('files/list_folder/continue',{cursor:res.cursor});ents=ents.concat(res.entries)}
 let ch=false;for(const en of ents){if(en['.tag']!=='file'||!/\.json$/.test(en.name))continue;const id=en.name.replace(/\.json$/,'');const l=ciclos[id];
  if(l&&l.rev===en.rev)continue;const r=await (await dbxDown(en.path_lower)).json();
  if(l&&l.sync===0&&(l.u||0)>(r.u||0))continue;r.rev=en.rev;r.sync=1;r.id=id;ciclos[id]=r;await DB.put('ciclos',r);ch=true}
 for(const id of Object.keys(ciclos)){const l=ciclos[id];if(l.sync===1&&!ents.some(e=>e.name===id+'.json')){delete ciclos[id];await DB.del('ciclos',id);ch=true}}
 return ch}
async function pushCiclos(){for(const c of Object.values(ciclos).filter(x=>x.sync===0)){const o=Object.assign({},c);delete o.sync;delete o.rev;
 if(c.borrado){try{await dbxRpc('files/delete_v2',{path:'/sigatoka/ciclos/'+c.id+'.json'})}catch(e){if(e.status!==409)throw e}delete ciclos[c.id];await DB.del('ciclos',c.id);continue}
 const r=await dbxUp('/sigatoka/ciclos/'+c.id+'.json',jsonBlob(o));c.rev=r.rev;c.sync=1;await DB.put('ciclos',c)}}
let syncT=null;const syncSoon=ms=>{clearTimeout(syncT);syncT=setTimeout(()=>syncNow(false),ms==null?2000:ms)};
async function syncNow(manual){if(!dbxOn()||DBX.busy||!navigator.onLine){netUI();return}DBX.busy=true;netUI('Sincronizando…');let ch=false;
 const pend0=Object.values(ciclos).some(c=>c.sync===0);
 try{await pullCfg().catch(()=>{});await syncScfg();await pushCiclos();ch=await pullCiclos();DBX.err='';DBX.last=Date.now();if(manual)toast('Datos al día');if(ch||pend0||!publicarDash.hecho)publicarDash()}
 catch(e){DBX.err=e.message||'error';if(manual)toast('No se pudo sincronizar: '+String(DBX.err).slice(0,120),true)}
 finally{DBX.busy=false;netUI();if(me&&can('compras')&&!DBX.err)for(const x of Object.values(ciclos))if(x.estado==='aprobado'&&!x.excel&&!autoPlan[x.id]){autoPlan[x.id]=1;planInterno(x)}if(me&&(ch||manual)){if(!curId||!ciclos[curId])pickDefault();render()}}}
/* reporte público del dashboard (para el portal, sin usuario): se vuelve a publicar cuando cambian los datos.
   Lo arma el mismo dashboard en un marco oculto y sube solo el resumen que se ve en pantalla. */
let pubDashT=null;function publicarDash(){clearTimeout(pubDashT);pubDashT=setTimeout(()=>{publicarDash.hecho=1;if(document.getElementById('pubDash'))return;
 const f=document.createElement('iframe');f.id='pubDash';f.src='dashboard/?publicar=1';f.style.cssText='position:fixed;width:1px;height:1px;left:-9999px;top:0;border:0;visibility:hidden';f.setAttribute('aria-hidden','true');
 const fin=()=>{window.removeEventListener('message',ok);f.remove()};const ok=e=>{if(e.origin===location.origin&&e.data&&e.data.sgtPublicado)fin()};window.addEventListener('message',ok);setTimeout(fin,90000);document.body.appendChild(f)},8000)}
function netUI(msg){const pend=Object.values(ciclos).filter(c=>c.sync===0).length;
 const t=msg||(!navigator.onLine?'Sin internet'+(pend?` · ${pend} por subir`:''):!dbxOn()?'Sin conectar':DBX.err?'Error de conexión':pend?`${pend} cambio(s) por subir`:'En línea · al día');
 const st=!navigator.onLine||DBX.err?'off':pend||msg?'wait':'on';
 for(const id of ['netTxt','netTxt2']){const e=$('#'+id);if(e)e.textContent=t}for(const id of ['netDot','netDot2']){const e=$('#'+id);if(e)e.dataset.s=st}}

/* ================= Dropbox completo (solo para los Excel de FUNGICIDAS) =================
   La carpeta de la app no llega a FUNGICIDAS: se usa una segunda app de Dropbox con acceso completo, que un
   superusuario conecta una vez en Ajustes. La conexión queda en /sigatoka/config.json para todos los usuarios. */
const PLAN_KEY='vhgv6sp3wf49lky';
const PLAN={tok:null,exp:0};
const planOn=()=>true;
const PLAN_INT='/sigatoka/plan/PLAN SIGATOKA.xlsx';
const planTok=()=>tokFor(PLAN,scfg.plan.key||PLAN_KEY,scfg.plan.refresh);
const planHdr=()=>scfg.plan&&scfg.plan.root?{'Dropbox-API-Path-Root':hdrJson({'.tag':'root',root:scfg.plan.root})}:{};
const planRpc=(ep,body)=>dbxRpc(ep,body);
async function planDown(path){const r=await dbxDown(path);const meta=JSON.parse(r.headers.get('Dropbox-API-Result')||'{}');return{buf:await r.arrayBuffer(),rev:meta.rev}}
const planUp=(path,data,rev)=>dbxFetch('https://content.dropboxapi.com/2/files/upload',{headers:{'Content-Type':'application/octet-stream','Dropbox-API-Arg':hdrJson({path,mode:rev?{'.tag':'update',update:rev}:'overwrite',mute:true})},body:data}).then(r=>r.json());
const REDIR=()=>location.origin+location.pathname.replace(/index\.html$/,'');
async function planConnect(){const key=(($('#aPlanKey')||{}).value||'').trim()||PLAN_KEY;if(!key)return toast('Escriba la clave (App key) de la app de Dropbox con acceso completo',true);
 const v=b64u(crypto.getRandomValues(new Uint8Array(32)));const ch=b64u(await crypto.subtle.digest('SHA-256',new TextEncoder().encode(v)));sessionStorage.setItem('pkce',JSON.stringify({v,key}));
 location.href=`https://www.dropbox.com/oauth2/authorize?client_id=${encodeURIComponent(key)}&response_type=code&code_challenge=${ch}&code_challenge_method=S256&token_access_type=offline&state=plan&redirect_uri=${encodeURIComponent(REDIR())}`}
async function planCallback(){const q=new URLSearchParams(location.search);if(q.get('state')!=='plan'||!q.get('code'))return;history.replaceState(null,'',REDIR()+'#ajustes');
 const s=JSON.parse(sessionStorage.getItem('pkce')||'{}');if(!s.v)return toast('La conexión venció: vuelva a intentarlo',true);
 try{const r=await fetch('https://api.dropboxapi.com/oauth2/token',{method:'POST',body:new URLSearchParams({code:q.get('code'),grant_type:'authorization_code',code_verifier:s.v,client_id:s.key,redirect_uri:REDIR()})});const j=await r.json();if(!j.refresh_token)throw new Error(j.error_description||'sin permiso');
  scfg.plan={key:s.key,refresh:j.refresh_token,desde:new Date().toISOString(),por:me?me.nombre:''};PLAN.tok=j.access_token;PLAN.exp=Date.now()+((j.expires_in||14400)-60)*1000;
  try{const a=await planRpc('users/get_current_account',null);scfg.plan.root=a.root_info&&a.root_info.root_namespace_id;scfg.plan.cuenta=a.email}catch(e){}
  touchScfg();toast('Dropbox de los Excel conectado')}catch(e){toast('No se pudo conectar: '+e.message,true)}}

/* ================= cálculos ================= */
const hacDef=n=>scfg.haciendas.find(h=>norm(h.n)===norm(n))||matchHac(n);
function matchHac(n){const k=norm(n);if(!k)return null;
 const rules=[['AUXIL','M. AUXILIADORA'],['PAULITA','PAULITA'],['PAN','FRUTA DE PAN'],['PORVENIR','PORVENIR'],['PREVISORA3','PREVISORA 3'],['PREVISORA12','PREVISORA 1-2'],['PREVISORA1','PREVISORA 1-2'],['PREVI12','PREVISORA 1-2'],['SANJUAN3','SAN JUAN 3'],['SANJUAN2','SAN JUAN 2'],['FRUTESCA','SAN JUAN 2']];
 for(const[a,b]of rules)if(k.includes(a))return scfg.haciendas.find(h=>h.n===b)||null;return scfg.haciendas.find(h=>k.includes(norm(h.n)))||null}
function prodDef(nombre,ing){const k=norm(nombre);if(scfg.productos[k])return scfg.productos[k];
 if(ing){const hit=Object.entries(scfg.productos).find(([,p])=>p.ing&&norm(p.ing)===norm(ing));if(hit&&!nombre)return Object.assign({nombre:hit[0]},hit[1])}
 const cat=clasificar(nombre,ing),u=cat==='aceite'?'GLS':'LTS',sg=true;
 const pl=String(nombre||'').toLowerCase().replace(/\b\w/g,c=>c.toUpperCase());return{ing:ing||'',cat,plan:pl,sgtk:sg,u}}
/* tipo de producto por nombre comercial e ingrediente activo: primero lo aprendido en Ajustes, si no por palabras clave */
function clasificar(nombre,ing){const n=norm(nombre),i=norm(ing),t=n+' '+i;
 const kn=scfg.productos[n];if(kn&&kn.cat)return kn.cat;
 if(/ACEITE|BANOLE|SPRAYTEX|PARAFIN|MINERALOIL|^OIL|OIL$/.test(t))return 'aceite';
 if(/CARRIER|COSMO|EMULS|ADHER|SURFAC|SILWET|INEX|PENETR|DISPERS|HUMECT|COADYUV/.test(t))return 'emulsificante';
 if(/NEMA|OXAMYL|OXAMILO|VYDATE|FENAMIPHOS|FENAMIFOS|NEMACUR|TERBUFOS|COUNTER|ETHOPROP|ETOPROF|MOCAP|CADUSAFOS|RUGBY|FLUENSULFON|NIMITZ|FLUAZAINDOLIZ|SALIBRO|CARBOFURAN|FURADAN|PAECILOMYCES|PURPUREOCILLIUM|VERANGO|VELUM/.test(t))return 'nematicida';
 if(/CONAZOL|STROBIN|MORPH|MORF|MANCOZEB|MANCOCEB|CHLOROTHALONIL|CLOROTALONIL|CLOROTHALONIL|PYRIMETHANIL|PIRIMETANIL|FENPROPIDIN|FENPICOXAMID|DIETHOFENCARB|SPIROXAMIN|ESPIROXAMIN|BOSCALID|FLUXAPYROXAD|ISOPYRAZAM|BIXAFEN|FLUOPYRAM|CARBENDAZIM|THIABENDAZOL|TIABENDAZOL|BENOMIL|BENOMYL|METIRAM|PROPINEB|CYPRODINIL|IMAZALIL|AZUFRE|SULFUR|SULPHUR|FUNGIC|TRIDEMORPH|MANZIN|DACONIL|BRAVO|SIGATOK|AMISTAR|SILVACUR|TILT|BUMPER|SICO\b|IMPULSE|OPUS|CUMORA|CALIXIN|VOLLEY|BANKIT|SIGANEX|FLINT|ORIUS|FOLICUR|SYSTHANE|DITHANE|MANZATE|SPORTAK|ELATUS|RADIANT|TIMOREX/.test(t))return 'fungicida';
 if(/KELP|ALGA|BIOEST|EQUILIB|AMINO|HUMIC|HUMIN|FULV|EXTRACTO|GOBERNADORA|CYTOKIN|CITOQUIN|CITOCIN|AUXIN|GIBERE|GLICINA|PHYLGREEN|PRONTIUS|TRICHODERMA|BACILLUS|SUBTILIS/.test(t))return 'bioestimulante';
 if(/ZINC|^ZN|ZN$|BORO|BORAMIN|CALCIO|^CA$|MAGNESIO|MANGANES|COBRE|HIERRO|MOLIBD|SILIC|MINORS|MICRO|QUELAT|TRAZEX|TRADECORP|TRAC$|ZINTRAC|BORTRAC|MANTRAC/.test(t))return 'micro';
 if(/FOLIAR|POTASIO|NITROG|FOSFOR|NPK|CYTO|CROPPLUS|FERTI|NUTRI/.test(t))return 'foliar';
 return i?'fungicida':'foliar'}
/* qué productos lleva cada finca: p.no guarda «HACIENDA|avion» o «HACIENDA|dron» donde ese producto no va */
const aplica=(p,h,m)=>!!p[m]&&!(p.no||[]).includes(h.nombre+'|'+m);
function calc(c){const P=c.productos||[],H=c.haciendas||[];
 const q=(h,p,m)=>!aplica(p,h,m)?0:m==='avion'?num(h.hasAvion)*num(p.dosis):num(h.hasDron)*num(p.dosis);
 const tot={};for(const p of P){const t={avion:0,dron:0,emp:{}};for(const h of H){const a=q(h,p,'avion'),d=q(h,p,'dron');t.avion+=a;t.dron+=d;const e=(hacDef(h.nombre)||{}).emp||'VIESFRUT';t.emp[e]=(t.emp[e]||0)+a+d}t.all=t.avion+t.dron;tot[p.id]=t}
 const has={tot:0,av:0,dr:0};for(const h of H){has.tot+=num(h.hasTotal);has.av+=num(h.hasAvion);has.dr+=num(h.hasDron)}
 const price=(pid,pv)=>num(((c.precios||{})[pid]||{})[pv]);
 const winP=pid=>{const w=(c.ganador||{})[pid];return w?price(pid,w):0};
 const op=c.operacion||scfg.operacion;
 const porHac=H.map(h=>{let sg=0,fo=0;for(const p of P){const v=(q(h,p,'avion')+q(h,p,'dron'))*winP(p.id);sg+=v}
  const opv=num(h.hasAvion)*num(op.avion)+num(h.hasDron)*num(op.dron);sg+=opv;return{h,sg,fo,opv,tot:sg+fo,ha:num(h.hasTotal)?sg/num(h.hasTotal):0}});
 const provTot={};for(const pv of c.proveedores||[]){let t=0,n=0;for(const p of P){const pr=price(p.id,pv);if(pr){t+=pr*tot[p.id].all;n++}}provTot[pv]={t,n}}
 const sum=k=>porHac.reduce((a,x)=>a+x[k],0);
 return{q,tot,has,price,winP,op,porHac,provTot,sg:sum('sg'),fo:sum('fo'),total:sum('tot'),haSg:has.tot?sum('sg')/has.tot:0}}

/* condiciones de cada proveedor: días de crédito, descuento y beneficio. La recomendación compara el costo real:
   precio con descuento, traído a hoy con el costo del dinero (% mensual de Ajustes) por los días de crédito. */
const condOf=(c,pv)=>({plazo:num(((scfg.provCond||{})[pv]||{}).plazo),desc:0,ben:String((((c||{}).cond||{})[pv]||{}).ben||'')});
const tasa=()=>scfg.tasa==null?1.5:num(scfg.tasa);
function costoReal(c,pid,pv,pr){const d=condOf(c,pv);return pr*(1-num(d.desc)/100)/(1+tasa()/100*num(d.plazo)/30)}
function recomendar(c){const k=calc(c);const out={};
 for(const p of c.productos||[]){const qty=k.tot[p.id].all;const ops=(c.proveedores||[]).map(pv=>{const pr=k.price(p.id,pv);return pr?{pv,pr,ef:costoReal(c,p.id,pv,pr),d:condOf(c,pv)}:null}).filter(Boolean);
  if(!ops.length)continue;ops.sort((a,b)=>a.ef-b.ef||num(b.d.plazo)-num(a.d.plazo)||(b.d.ben?1:0)-(a.d.ben?1:0));const b=ops[0];
  const tie=ops.filter(o=>Math.abs(o.ef-b.ef)/b.ef<.003);const w=tie.sort((x,y)=>num(y.d.plazo)-num(x.d.plazo)||(y.d.ben?1:0)-(x.d.ben?1:0))[0];
  const minPr=Math.min(...ops.map(o=>o.pr));const m=[];
  if(ops.length===1)m.push('Única oferta');
  else if(w!==b&&w.pr!==minPr)m.push(`Casi el mismo costo real que ${b.pv} (${usd(w.ef)} contra ${usd(b.ef)}), pero con más días de crédito`);
  else if(w.pr===minPr&&ops.filter(o=>o.pr===minPr).length===1)m.push('Precio más bajo');
  else if(w.pr===minPr)m.push('Mismo precio que otro proveedor'+(num(w.d.plazo)?', con más días de crédito':''));
  else m.push(`Cuesta ${usd(w.pr-minPr)} más por ${p.u==='GLS'?'galón':'unidad'}, pero ${num(w.d.desc)?w.d.desc+'% de descuento':''}${num(w.d.desc)&&num(w.d.plazo)?' y ':''}${num(w.d.plazo)?w.d.plazo+' días de crédito':''} lo dejan más barato en costo real`);
  if(num(w.d.plazo)&&!/crédito/.test(m[0]))m.push(`${w.d.plazo} días de crédito`);
  if(num(w.d.desc)&&!/descuento/.test(m[0]))m.push(`${w.d.desc}% de descuento`);
  if(w.d.ben)m.push(w.d.ben);
  const peor=Math.max(...ops.map(o=>o.ef));out[p.id]={pv:w.pv,motivo:m.join(' · '),ahorro:(peor-w.ef)*qty}}
 return out}

/* ================= ciclos ================= */
function blankCiclo(anio,ciclo){const last=Object.values(ciclos).filter(c=>!c.borrado).sort(ordC)[0];
 const y=anio||(last?last.anio:new Date().getFullYear()),n=ciclo||(last?(last.ciclo>=31?1:last.ciclo+1):1);const yy=!anio&&last&&last.ciclo>=31?y+1:y;
 return{id:yy+'-'+pad(n),anio:yy,ciclo:n,fecha:today(),estado:'borrador',haciendas:scfg.haciendas.map(h=>({id:uid(),nombre:h.n,ciclo:'',hasTotal:num(h.ha),hasDron:num(h.dr),hasAvion:Math.max(0,+(num(h.ha)-num(h.dr)).toFixed(2)),fecha:'',frec:''})),
  productos:[],proveedores:scfg.proveedores.slice(0,3),precios:{},ganador:{},sugerido:{},operacion:Object.assign({},scfg.operacion),saldos:{},presentacion:{},historial:[],creado:Date.now(),creadoPor:me&&me.nombre}}
const log=(c,t)=>(c.historial=c.historial||[]).push({t:Date.now(),u:me?me.nombre:'',txt:t});
let editId=null;
const editable=c=>!!c&&can('compras')&&(['borrador','devuelto','por_aprobar'].includes(c.estado)||editId===c.id);
/* el aceite agrícola no se cotiza: lo pone A/A al valor del ciclo (arriba en Precios, por defecto el de Ajustes) */
const AA='A/A';
const esAceite=p=>p&&p.cat==='aceite';
const precioAceite=c=>{const o=c.operacion||{};return num(o.aceite!=null?o.aceite:(scfg.operacion.aceite!=null?scfg.operacion.aceite:8.8))};
function fijarAceite(c){if(!c||!editable(c))return false;let ch=false;c.operacion=c.operacion||Object.assign({},scfg.operacion);if(c.operacion.aceite==null||num(c.operacion.aceite)===8.2){c.operacion.aceite=c.operacion.aceite==null?precioAceite(c):8.8;ch=true}
 const pa=precioAceite(c);for(const p of c.productos||[]){if(!esAceite(p))continue;const g=(c.ganador=c.ganador||{})[p.id];if(g&&g!==AA&&editId===c.id)continue;
  const pr=(c.precios=c.precios||{})[p.id]=c.precios[p.id]||{};if(pr[AA]!==pa){pr[AA]=pa;ch=true}if(g!==AA){c.ganador[p.id]=AA;ch=true}}return ch}
function pickDefault(){const L=Object.values(ciclos).filter(c=>!c.borrado).sort(ordC);const p=can('aprobar')&&!can('compras')&&L.find(c=>c.estado==='por_aprobar');curId=(p||L[0]||{}).id||null}
async function cambiarId(c,anio,ciclo){const nid=anio+'-'+pad(ciclo);if(nid===c.id)return true;if(ciclos[nid]&&!ciclos[nid].borrado){toast('El ciclo '+ciclo+' de '+anio+' ya existe',true);return false}
 const old=c.id;if(ciclos[old]&&ciclos[old].rev){await saveC(Object.assign({},ciclos[old],{borrado:true}))}else{delete ciclos[old];await DB.del('ciclos',old)}
 c.anio=anio;c.ciclo=ciclo;c.id=nid;delete c.rev;await saveC(c);curId=nid;return true}

/* ================= interfaz ================= */
const ICO={
 inicio:'<path d="M3 11l9-7 9 7v9a1 1 0 0 1-1 1h-5v-6H9v6H4a1 1 0 0 1-1-1z"/>',
 recomendacion:'<path d="M6 2h9l5 5v14a1 1 0 0 1-1 1H6a1 1 0 0 1-1-1V3a1 1 0 0 1 1-1zm8 1.5V8h4.5M8 12h8M8 16h8M8 8h4"/>',
 precios:'<path d="M3 3v18h18M7 15l4-4 3 3 6-7"/>',
 aprobar:'<path d="M12 2l8 4v6c0 5-3.5 8.5-8 10-4.5-1.5-8-5-8-10V6zm-3.5 10l2.5 2.5L16 9"/>',
 cotizacion:'<path d="M4 4h16v16H4zM4 9h16M4 14h16M9 9v11M15 9v11"/>',
 plan:'<path d="M4 3h11l5 5v13H4zM8 13l2.5 3L16 10"/>',
 ajustes:'<path d="M12 15.5a3.5 3.5 0 1 0 0-7 3.5 3.5 0 0 0 0 7zm8.6-3.5l1.9-1.5-2-3.4-2.3.8a7 7 0 0 0-1.7-1L16 4.5h-4l-.5 2.4a7 7 0 0 0-1.7 1l-2.3-.8-2 3.4 1.9 1.5a7 7 0 0 0 0 2l-1.9 1.5 2 3.4 2.3-.8c.5.4 1.1.7 1.7 1l.5 2.4h4l.5-2.4c.6-.3 1.2-.6 1.7-1l2.3.8 2-3.4-1.9-1.5a7 7 0 0 0 0-2z"/>'};
const VIEWS=[['inicio','Inicio','ver*'],['recomendacion','Recomendación','ver*'],['precios','Precios','ver*'],['aprobar','Aprobación','ver*'],['cotizacion','Cotización','ver*'],['plan','Plan','ver*'],['ajustes','Ajustes','super']];
const soloGer=()=>!!me&&!esSuper(me)&&can('aprobar')&&!can('compras')&&!Array.isArray(permOf(me).sec);
const GERV=['inicio','aprobar','cotizacion'];
const canV=(p,k)=>(p==='super'?can('super'):tienePerm(me))&&(!k||!soloGer()||GERV.includes(k))&&(!k||secOk(k));
const svg=k=>`<svg viewBox="0 0 24 24" aria-hidden="true">${ICO[k]}</svg>`;
let view='inicio';
function navUI(){const pend=Object.values(ciclos).filter(c=>!c.borrado&&c.estado==='por_aprobar').length;
 const b=k=>k==='aprobar'&&pend?`<i class="badge">${pend}</i>`:'';
 $('#nav').innerHTML=VIEWS.filter(v=>canV(v[2],v[0])).map(([k,t])=>`<a href="#${k}" class="${view===k?'act':''}">${svg(k)}<span>${t}</span>${b(k)}</a>`).join('');
 $('#tabbar').style.gridTemplateColumns=soloGer()?'repeat(3,1fr)':'';$('#tabbar').innerHTML=VIEWS.filter(v=>v[0]!=='ajustes'&&v[0]!=='plan'&&canV(v[2],v[0])).map(([k,t])=>`<a href="#${k}" class="${view===k?'act':''}">${svg(k)}<span>${t==='Recomendación'?'Receta':t}</span>${b(k)}</a>`).join('');
 document.querySelectorAll('#mMenu [data-p]').forEach(a=>a.classList.toggle('hide',!can(a.dataset.p)));
 document.querySelectorAll('a[href="dashboard/"]').forEach(a=>a.classList.toggle('hide',!secOk('dashboard')));
 document.querySelectorAll('#mMenu a[href="#plan"]').forEach(a=>a.classList.toggle('hide',!secOk('plan')));
 document.title=(pend?`(${pend}) `:'')+'Viesfrut · Sigatoka Cotizaciones'}

function selector(){const L=Object.values(ciclos).filter(c=>!c.borrado);const c=cur();
 const years=[...new Set(L.map(x=>x.anio).concat(c?[c.anio]:[]))].sort((a,b)=>b-a);const y=c?c.anio:years[0];
 const cs=L.filter(x=>x.anio===y).sort(ordC);
 return `<div class="picker glass"><label><span>Año</span><select id="selAnio">${years.map(a=>`<option ${a===y?'selected':''}>${a}</option>`).join('')||'<option>—</option>'}</select></label>
 <label class="grow"><span>Ciclo</span><select id="selCiclo">${cs.map(x=>`<option value="${esc(x.id)}" ${x.id===curId?'selected':''}>Ciclo ${x.ciclo} · ${esc(ESTADOS[x.estado])}${x.fecha?' · '+fdl(x.fecha):''}</option>`).join('')||'<option value="">Sin ciclos</option>'}</select></label>
 ${can('compras')&&c&&!['borrador','devuelto','por_aprobar'].includes(c.estado)?`<button class="btn ghost ico ${editId===c.id?'on':''}" id="bEditar" type="button" title="${editId===c.id?'Terminar de editar':'Editar este ciclo'}" aria-label="Editar este ciclo">${editId===c.id?'✓':'✏️'}</button>`:''}${can('compras')&&c?'<button class="btn ghost bad ico" id="bBorrar" type="button" title="Eliminar este ciclo" aria-label="Eliminar este ciclo">🗑</button>':''}${can('compras')?'<button class="btn pri" id="bNuevo" type="button">+ Nuevo ciclo</button>':''}</div>`}

function steps(c){const p=pasoDe(c);return `<ol class="steps">${PASOS.map((t,i)=>`<li class="${i<p?'ok':i===p?'now':''}"><i>${i<p?'✓':i+1}</i><span>${t}</span></li>`).join('')}</ol>`}
function headC(c){return `<div class="chead"><div><h1>Ciclo ${esc(c.ciclo)} <small>· ${esc(c.anio)}</small></h1><p class="sub">${c.fecha?'Aplicación desde '+fdl(c.fecha)+' · semana '+isoWeek(c.fecha):''}</p></div><span class="chip ${esc(c.estado)}">${esc(ESTADOS[c.estado])}</span></div>
 ${c.estado==='devuelto'&&c.notaGerencia?`<div class="msg bad"><b>Devuelto por gerencia:</b> ${esc(c.notaGerencia)}</div>`:''}${steps(c)}`}

function render(){if(!me)return;{const c0=cur();if(c0&&fijarAceite(c0))saveC(c0)}view=(location.hash||(soloGer()?'#aprobar':'#inicio')).slice(1);if(!VIEWS.some(v=>v[0]===view&&canV(v[2],v[0])))view=soloGer()?'aprobar':'inicio';navUI();
 const c=cur();let h=busy?`<div class="busy glass"><span class="spin"></span>${esc(busy)}</div>`:'';
 if(view==='ajustes')h+=vAjustes();
 else{h+=selector();if(view==='inicio')h+=vInicio(c);else if(!c)h+=vVacio();else h+=headC(c)+({recomendacion:vRec,precios:vPrecios,aprobar:vAprobar,cotizacion:vCot,plan:vPlan}[view])(c)}
 const m=$('#main');const y=scrollY;m.innerHTML=h;scrollTo(0,y);labels();tilt()}
function labels(){document.querySelectorAll('table.stack').forEach(t=>{const hs=[...t.querySelectorAll('thead th')].map(th=>th.textContent.trim());t.querySelectorAll('tbody tr').forEach(tr=>[...tr.children].forEach((td,i)=>{if(hs[i])td.dataset.l=hs[i]}))})}
function tilt(){if(matchMedia('(hover:none),(prefers-reduced-motion:reduce)').matches)return;document.querySelectorAll('.kpi').forEach(el=>{el.onmousemove=e=>{const r=el.getBoundingClientRect();const x=(e.clientX-r.left)/r.width-.5,y=(e.clientY-r.top)/r.height-.5;el.style.transform=`perspective(700px) rotateY(${x*10}deg) rotateX(${-y*10}deg) translateZ(6px)`};el.onmouseleave=()=>{el.style.transform=''}})}

/* ================= escena: avioneta fumigando la bananera ================= */
function escena(cls=''){let id='e'+Math.random().toString(36).slice(2,7);
 const mata=(x,y,k,d)=>`<g transform="translate(${x} ${y}) scale(${k})"><use href="#${id}m" class="mata" style="animation-delay:${d}s"/></g>`;
 const filas=[[132,.32,9],[168,.5,7],[214,.8,5]];let plantas='';
 filas.forEach(([y,k,n],f)=>{const t=(y-120)/130;const x0=150-110*t,x1=330+110*t;for(let i=0;i<n;i++){const x=x0+(x1-x0)*(i+.5)/n+(f%2?12*k:0);plantas+=mata(x.toFixed(1),y,k,(-i*.7-f).toFixed(1))}});
 let grid='';for(const y of[128,140,156,178,208,248]){const t=(y-120)/130;grid+=`<line x1="${150-110*t}" y1="${y}" x2="${330+110*t}" y2="${y}"/>`}
 for(let i=0;i<=8;i++){const xb=40+400*i/8,xt=150+180*i/8;grid+=`<line x1="${xt}" y1="120" x2="${xb}" y2="250"/>`}
 let gotas='';for(let i=0;i<14;i++)gotas+=`<circle class="gota" cx="${-34+i*5}" cy="${26+(i%3)*2}" r="${1.4+(i%3)*.5}" style="animation-delay:${(-i*.13).toFixed(2)}s"/>`;
 return `<div class="scene ${cls}" aria-hidden="true"><svg viewBox="0 0 480 260" xmlns="http://www.w3.org/2000/svg"><defs>
 <linearGradient id="${id}h" x1="0" y1="1" x2="1" y2="0"><stop offset="0" stop-color="#b8f34a"/><stop offset="1" stop-color="#2ee6ff"/></linearGradient>
 <linearGradient id="${id}s" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#2ee6ff" stop-opacity="0"/><stop offset="1" stop-color="#2ee6ff" stop-opacity=".28"/></linearGradient>
 <linearGradient id="${id}f" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#e9f6ff"/><stop offset="1" stop-color="#7fa6d8"/></linearGradient>
 <linearGradient id="${id}n" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#9ef1ff" stop-opacity=".55"/><stop offset="1" stop-color="#9ef1ff" stop-opacity="0"/></linearGradient>
 <filter id="${id}g" x="-50%" y="-50%" width="200%" height="200%"><feGaussianBlur stdDeviation="2.2" result="b"/><feMerge><feMergeNode in="b"/><feMergeNode in="SourceGraphic"/></feMerge></filter>
 <g id="${id}m"><path d="M-3 0 L-4 -60 Q0 -64 4 -60 L3 0Z" fill="#6fae3a"/>
  <g fill="url(#${id}h)" fill-opacity=".55" stroke="url(#${id}h)" stroke-width="1.6"><path d="M0 -58 C22 -84 58 -82 74 -62 C52 -68 26 -66 0 -58Z"/><path d="M0 -58 C-22 -84 -58 -82 -74 -62 C-52 -68 -26 -66 0 -58Z"/>
  <path d="M0 -60 C8 -98 34 -116 50 -110 C32 -102 14 -86 0 -60Z"/><path d="M0 -60 C-8 -98 -34 -116 -50 -110 C-32 -102 -14 -86 0 -60Z"/><path d="M0 -60 C-6 -92 2 -118 8 -124 C8 -100 6 -82 0 -60Z"/></g>
  <g fill="#c6f432"><circle cx="6" cy="-44" r="3.4"/><circle cx="9" cy="-38" r="3.2"/><circle cx="5" cy="-33" r="3"/></g></g></defs>
 <polygon points="40,250 440,250 330,120 150,120" fill="url(#${id}s)"/><g class="grid" stroke="#2ee6ff" stroke-opacity=".28" stroke-width=".8">${grid}</g>
 <g class="plantas">${plantas}</g>
 <g class="avion"><ellipse class="sombra" cx="0" cy="168" rx="46" ry="6" fill="#000" fill-opacity=".45"/>
  <path class="niebla" d="M-30 22 L32 22 L6 118 L-120 118Z" fill="url(#${id}n)"/><g class="spray" fill="#9ef1ff">${gotas}</g>
  <g class="bob" filter="url(#${id}g)">
   <path d="M-52 2 L-70 -22 L-60 -22 L-40 -4Z" fill="url(#${id}h)"/>
   <path d="M-62 2 L-40 2 L-44 8 L-64 6Z" fill="#7fa6d8"/>
   <path d="M-58 -2 C-30 -8 10 -12 34 -8 C44 -6 50 -2 50 4 C50 10 42 13 30 13 L-30 10 C-46 9 -56 6 -58 -2Z" fill="url(#${id}f)" stroke="#2ee6ff" stroke-width="1.2"/>
   <path d="M2 -9 C8 -22 26 -22 32 -9Z" fill="#2ee6ff" fill-opacity=".75" stroke="#9ef1ff" stroke-width="1"/>
   <path d="M-26 6 L40 5 L44 9 L-24 12Z" fill="url(#${id}h)"/>
   <rect x="-30" y="18" width="62" height="2.4" rx="1.2" fill="#9ef1ff"/><path d="M-6 12 L-6 18 M14 12 L14 18" stroke="#9ef1ff" stroke-width="1.6"/>
   <path d="M12 13 L8 24 M30 12 L32 24" stroke="#9ef1ff" stroke-width="1.6"/><circle cx="8" cy="25" r="2.6" fill="#1b2a44" stroke="#9ef1ff"/><circle cx="32" cy="25" r="2.6" fill="#1b2a44" stroke="#9ef1ff"/>
   <ellipse class="helice" cx="53" cy="2" rx="2.4" ry="17" fill="#b8f34a" fill-opacity=".55"/><circle cx="51" cy="2" r="3" fill="#b8f34a"/>
   <circle class="luz" cx="-66" cy="-21" r="2" fill="#ff5d73"/></g></g></svg></div>`}
function vVacio(){return can('compras')?`<section class="hero glass">${escena()}<div><h1>Empiece un ciclo</h1><p class="sub">Suba la recomendación del ingeniero: foto, PDF o Excel.</p>${dropZone()}</div></section>`:'<div class="msg">Todavía no hay ciclos.</div>'}
const dropZone=()=>`<div class="drop" id="drop" role="button" tabindex="0"><b>Subir recomendación</b><span>PDF, Excel o foto · toque o arrastre aquí</span></div><div class="row"><button class="btn ghost" id="bCam" type="button">📷 Tomar foto</button><button class="btn ghost" id="bBlanco" type="button">Llenar a mano</button></div>`;

function vInicio(c){const L=Object.values(ciclos).filter(x=>!x.borrado).sort(ordC);
 if(!c)return vVacio();const k=calc(c);const hist=L.filter(x=>x.anio===c.anio).reverse();const hk=hist.map(x=>({x,k:calc(x)}));const mx=Math.max(1,...hk.map(o=>o.k.haSg));
 const sig=c.estado==='por_aprobar'?(can('aprobar')?['Revisar y aprobar proveedores','aprobar']:['Esperando a gerencia','aprobar']):c.estado==='aprobado'?['Llenar los Excel del plan','plan']:c.estado==='excel'?['Marcar lo fumigado','plan']:c.estado==='fumigado'?['Ver cotización','cotizacion']:(c.productos||[]).length?['Cargar precios de proveedores','precios']:['Subir la recomendación','recomendacion'];
 return headC(c)+`<div class="kpis">
  <div class="kpi"><small>Costo del ciclo</small><b>${k.total?usd0(k.total):'—'}</b><em>${k.fo?'incluye '+usd0(k.fo)+' en foliares':'con operación aérea'}</em></div>
  <div class="kpi acc"><small>Costo Sigatoka / ha</small><b>${k.haSg?usd(k.haSg):'—'}</b><em>todos los productos y el vuelo</em></div>
  <div class="kpi"><small>Hectáreas</small><b>${f1(k.has.tot)}</b><em>${f1(k.has.av)} avión · ${f1(k.has.dr)} dron</em></div>
  <div class="kpi"><small>Productos</small><b>${(c.productos||[]).length}</b><em>${(c.proveedores||[]).length} proveedores cotizados</em></div></div>
 <a class="next glass" href="#${sig[1]}"><span>Siguiente paso</span><b>${sig[0]}</b><i>→</i></a>
 <section class="card glass"><h2>Costo Sigatoka por hectárea · ${esc(c.anio)}</h2>${hk.some(o=>o.k.haSg)?`<div class="bars">${hk.map(o=>`<a href="#inicio" data-abrir="${esc(o.x.id)}" class="bar ${o.x.id===curId?'on':''}"><i style="height:${Math.max(4,o.k.haSg/mx*100)}%"><em>${o.k.haSg?'$'+f1(o.k.haSg):''}</em></i><span>${o.x.ciclo}</span></a>`).join('')}</div>`:'<p class="sub">Aparece cuando haya ciclos aprobados.</p>'}</section>
 <section class="card glass"><h2>Ciclos del ${esc(c.anio)}</h2><div class="clist">${L.filter(x=>x.anio===c.anio).map(x=>{const kx=calc(x);return `<button type="button" class="citem ${x.id===curId?'on':''}" data-abrir="${esc(x.id)}"><b>Ciclo ${x.ciclo}</b><span>${fdl(x.fecha)}</span><span class="chip ${esc(x.estado)}">${esc(ESTADOS[x.estado])}</span><span class="r">${kx.total?usd0(kx.total):''}</span></button>`}).join('')}</div></section>`}

function vRec(c){const k=calc(c);const ed=editable(c);const dis=ed?'':'disabled';const P=c.productos||[];
 let h=ed?`<section class="card glass">${dropZone()}</section>`:'';
 h+=`<section class="card glass"><div class="row wrap"><label class="sm">Ciclo<input id="cCiclo" type="number" inputmode="numeric" value="${esc(c.ciclo)}" ${dis}></label><label class="sm">Año<input id="cAnio" type="number" inputmode="numeric" value="${esc(c.anio)}" ${dis}></label><label>Fecha<input id="cFecha" type="date" value="${esc(c.fecha)}" ${dis}></label></div></section>
 <section class="card glass"><h2>Productos y dosis por hectárea</h2><div class="scroll"><table class="tbl"><thead><tr><th class="l">Nombre comercial</th><th class="l">Ingrediente activo</th><th>Dosis/ha</th><th>Unidad</th><th>Avión</th><th>Dron</th><th class="l">Tipo</th><th class="l">Nombre en el plan</th><th></th></tr></thead><tbody>
 ${P.map(p=>`<tr data-p="${esc(p.id)}"><td class="l"><input class="t" data-f="nombre" value="${esc(p.nombre)}" ${dis}></td><td class="l"><input class="t" data-f="ing" value="${esc(p.ing)}" ${dis}></td><td><input data-f="dosis" inputmode="decimal" value="${esc(p.dosis)}" ${dis}></td>
  <td><select data-f="u" ${dis}>${['LTS','GLS','KG','CC'].map(u=>`<option ${p.u===u?'selected':''}>${u}</option>`).join('')}</select></td>
  <td><input type="checkbox" data-f="avion" ${p.avion?'checked':''} ${dis}></td><td><input type="checkbox" data-f="dron" ${p.dron?'checked':''} ${dis}></td>
  <td class="l"><select data-f="cat" ${dis}>${Object.entries(CATS).map(([a,b])=>`<option value="${a}" ${p.cat===a?'selected':''}>${b}</option>`).join('')}</select></td>
  <td class="l"><input class="t" data-f="plan" value="${esc(p.plan)}" ${dis}></td><td>${ed?`<button class="x" data-delp="${esc(p.id)}" type="button" aria-label="Quitar">×</button>`:''}</td></tr>`).join('')}</tbody></table></div>
 ${ed?'<button class="btn ghost sm" id="bAddP" type="button">+ Producto</button>':''}</section>
 <section class="card glass"><h2>Haciendas</h2><div class="scroll"><table class="tbl"><thead><tr><th class="l">Hacienda</th><th>Ciclo</th><th>Has total</th><th>Has dron</th><th>Has avión</th><th class="l">Fecha</th><th>Sem.</th><th>Frec.</th><th></th></tr></thead><tbody>
 ${(c.haciendas||[]).map(x=>`<tr data-h="${esc(x.id)}"><td class="l"><input class="t" data-f="nombre" value="${esc(x.nombre)}" ${dis}>${hacDef(x.nombre)?'':'<small class="bad">No está en Ajustes</small>'}</td><td><input data-f="ciclo" inputmode="numeric" value="${esc(x.ciclo)}" placeholder="${esc(c.ciclo)}" ${dis}></td>
  <td><input data-f="hasTotal" inputmode="decimal" value="${esc(x.hasTotal)}" ${dis}></td><td><input data-f="hasDron" inputmode="decimal" value="${esc(x.hasDron)}" ${dis}></td><td><input data-f="hasAvion" inputmode="decimal" value="${esc(x.hasAvion)}" ${dis}></td>
  <td class="l"><input type="date" data-f="fecha" value="${esc(x.fecha)}" ${dis}></td><td>${esc(isoWeek(x.fecha))}</td><td><input data-f="frec" inputmode="numeric" value="${esc(x.frec)}" ${dis}></td><td>${ed?`<button class="x" data-delh="${esc(x.id)}" type="button" aria-label="Quitar">×</button>`:''}</td></tr>`).join('')}
 <tr class="tot"><td class="l">TOTAL</td><td></td><td>${f1(k.has.tot)}</td><td>${f1(k.has.dr)}</td><td>${f1(k.has.av)}</td><td colspan="4"></td></tr></tbody></table></div>
 ${ed?'<button class="btn ghost sm" id="bAddH" type="button">+ Hacienda</button>':''}</section>
 ${vPorFinca(c,ed)}
 ${P.length?vCant(c,k)+vSaldos(c,k):''}
 <div class="row end">${P.length?'<button class="btn ghost" id="bCorreo" type="button">✉ Mensaje para proveedores</button>':''}${ed&&P.length?'<a class="btn pri" href="#precios">Siguiente: precios →</a>':''}</div>`;
 return h}
/* matriz finca × producto: quite el visto donde ese producto no se aplica en esa finca */
function vPorFinca(c,ed){const P=(c.productos||[]).filter(p=>p.avion||p.dron);const H=(c.haciendas||[]).filter(h=>num(h.hasAvion)||num(h.hasDron));if(!P.length||!H.length)return '';
 const dis=ed?'':'disabled';const dif=P.some(p=>(p.no||[]).length);const va=(p,h)=>num(h.hasAvion)?aplica(p,h,'avion'):aplica(p,h,'dron');
 return `<section class="card glass"><h2>Productos por finca</h2><p class="sub">Cada finca lleva lo mismo en avión y en dron. Quite el visto donde un producto no va${dif?' (en este ciclo hay fincas con productos distintos)':''}. Las cantidades, el plan y el pedido salen de aquí.</p><div class="scroll"><table class="tbl pfin"><thead><tr><th class="l">Hacienda</th><th>Avión</th><th>Dron</th>${P.map(p=>`<th>${esc(p.nombre||'—')}<small>${esc(CATS[p.cat]||'')}</small></th>`).join('')}</tr></thead><tbody>
 ${H.map(h=>`<tr><td class="l"><b>${esc(h.nombre)}</b></td><td>${num(h.hasAvion)?f2(num(h.hasAvion)):''}</td><td>${num(h.hasDron)?f2(num(h.hasDron)):''}</td>${P.map(p=>`<td><input type="checkbox" data-ap="${esc(p.id)}|${esc(h.nombre)}" ${va(p,h)?'checked':''} ${dis}></td>`).join('')}</tr>`).join('')}</tbody></table></div></section>`}
/* mensaje para pedir proformas: cantidades totales del ciclo (sin el aceite, que lo pone la A/A) */
const EMPS=()=>[...new Set(scfg.haciendas.map(x=>x.emp||'VIESFRUT'))];
const saldoDe=(c,pid,e)=>num(((c.saldos||{})[pid]||{})[e]);
const sugerido=(c,k,p,e)=>Math.max(0,Math.ceil((k.tot[p.id].emp[e]||0)-saldoDe(c,p.id,e)-1e-6));
const pedidoManual=(c,pid,e)=>{const v=((c.pedir||{})[pid]||{})[e];return v===undefined||v===null||v===''?null:num(v)};
const aPedir=(c,k,p,e)=>{const m=pedidoManual(c,p.id,e);return m===null?sugerido(c,k,p,e):Math.max(0,m)};
const f0n=n=>(+n||0).toLocaleString('es-EC',{maximumFractionDigits:2});
function vSaldos(c,k){const P=(c.productos||[]).filter(p=>!esAceite(p));const ed=can('compras');
 const rows=P.flatMap(p=>EMPS().map(e=>{const nec=k.tot[p.id].emp[e]||0;if(!nec)return '';const sal=saldoDe(c,p.id,e);
  return `<tr><td class="l"><b>${esc(p.nombre)}</b></td><td class="l">${esc(e)}</td><td>${f2(nec)} ${esc(p.u)}</td><td><input data-saldo="${esc(p.id)}|${esc(e)}" inputmode="decimal" value="${sal||''}" placeholder="0" ${ed?'':'disabled'}></td><td><input data-pedir="${esc(p.id)}|${esc(e)}" inputmode="decimal" value="${pedidoManual(c,p.id,e)===null?'':pedidoManual(c,p.id,e)}" placeholder="${sugerido(c,k,p,e)}" style="font-weight:700" title="Cantidad sugerida: necesidad menos saldo, redondeada. Escriba otra si quiere dejar stock." ${ed?'':'disabled'}> ${esc(p.u)}${pedidoManual(c,p.id,e)!==null?`<div class="sub">sugerido ${f0n(sugerido(c,k,p,e))}</div>`:''}</td></tr>`})).join('');
 return `<section class="card glass"><h2>Saldos en bodega y cantidades a pedir</h2><p class="sub">Ponga lo que hay en bodega de cada empresa: «A pedir» sale redondeado a entero; si quiere dejar stock, escriba otra cantidad (borre la casilla para volver a la sugerida). El aceite no va, lo pone la A/A.</p><div class="scroll"><table class="tbl num stack tSaldos"><thead><tr><th class="l">Producto</th><th class="l">Empresa</th><th>Necesidad</th><th>Saldo en bodega</th><th>A pedir</th></tr></thead><tbody>${rows}</tbody></table></div></section>`}
/* mensaje para pedir proformas por razón social (Viesfrut: todas menos San Juan 2; Frutesca: San Juan 2), descontando los saldos de bodega */
/* Mensaje de proforma: uno por proveedor (la línea [PROVEEDOR] se cambia por el nombre de cada uno al enviar). */
function textoCorreo(c){const k=calc(c);const P=(c.productos||[]).filter(p=>!esAceite(p));const NL=String.fromCharCode(10);
 const bloques=EMPS().map(e=>{const L=P.filter(p=>aPedir(c,k,p,e)>0);if(!L.length)return '';
  return `FACTURAR A ${e} :`+NL+L.map((p,i)=>`${i+1}. ${String(p.nombre).toUpperCase()}${p.ing?' ('+String(p.ing).toUpperCase()+')':''}: ${f0n(aPedir(c,k,p,e))} ${p.u||''}`.trim()).join(NL)}).filter(Boolean);
 return `Estimados señores:
[PROVEEDOR]
Reciban un cordial saludo. Por medio del presente les solicitamos su proforma de los siguientes productos de control de Sigatoka. Favor cotizar por separado para cada razón social, con las siguientes cantidades:

${bloques.length?bloques.join(NL+NL):'(no hay nada que pedir: los saldos en bodega cubren todo)'}

Por favor indicar precio unitario, adjuntar ficha técnica, beneficios que nos pueden dar, disponibilidad y fecha de entrega de ser el caso de solicitar el producto.

Quedamos atentos a su respuesta.

Saludos cordiales,
${(me&&me.nombre)||''}`}
const mailDe=pv=>String(((scfg.provCond||{})[pv]||{}).email||'').split(',').map(x=>x.trim()).filter(x=>/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x));
async function abrirCorreo(c){const t=textoCorreo(c);const asunto=`Solicitud de proforma · Ciclo ${c.ciclo} Sigatoka`;
 const PV=scfg.proveedores.filter(pv=>mailDe(pv).length);const sin=scfg.proveedores.filter(pv=>!mailDe(pv).length);
 const pr=ask(`<h3>Mensaje para proveedores</h3><p class="sub">Revíselo; puede corregir el texto aquí. <b>[PROVEEDOR]</b> se cambia por el nombre de cada proveedor: a cada uno le llega <b>su propio correo</b>.</p><label>Asunto<input id="tAsunto" value="${esc(asunto)}"></label><textarea id="tCorreo" rows="14" style="width:100%;font:inherit">${esc(t)}</textarea>
  ${PV.length?`<p class="sub">Marque a quién pedir la proforma${mailsCc([]).length?` (con copia a ${esc(mailsCc([]).join(', '))})`:''}:</p><div class="fumlist">${PV.map(pv=>`<label class="fum"><input type="checkbox" data-mpv="${esc(pv)}"> <span><b>${esc(pv)}</b> <small>${esc(mailDe(pv).join(', '))}</small></span><small class="mEst" data-mest="${esc(pv)}"></small></label>`).join('')}</div>
  ${selModoMail('mModo')}<div class="row wrap"><button class="btn pri" id="bMailHot" type="button">✉ Abrir correo</button></div><p class="sub" id="mPaso"></p>`:''}
  ${sin.length?`<p class="sub">${PV.length?'Sin correo':'Ningún proveedor tiene correo todavía'}: ${esc(sin.join(', '))}. Póngalo en Ajustes › Proveedores.</p>`:''}`,'Copiar mensaje','ghost');
 const hechos=new Set();
 const pend=()=>[...document.querySelectorAll('[data-mpv]')].filter(x=>x.checked).map(x=>x.dataset.mpv).filter(pv=>!hechos.has(pv));
 const paso=()=>{const p=pend(),n=[...document.querySelectorAll('[data-mpv]')].filter(x=>x.checked).length;const el=$('#mPaso');if(!el)return;
  el.innerHTML=!n?'':p.length?(hechos.size?`Enviados ${hechos.size} de ${n}. Presione otra vez para abrir el correo de <b>${esc(p[0])}</b>.`:`Se abrirá un correo para cada uno (${n}). Primero: <b>${esc(p[0])}</b>.`):`<b>✓ Listo:</b> se abrió el correo de los ${n} proveedores.`;
  const lbl=p.length&&hechos.size?`✉ Siguiente: ${p[0]} (${hechos.size+1} de ${n})`:p.length>1?`✉ Abrir correo de ${p[0]} (1 de ${n})`:'✉ Abrir correo';const h=$('#bMailHot');if(h)h.textContent=lbl};
 document.querySelectorAll('[data-mpv]').forEach(x=>x.addEventListener('change',paso));
 const enviar=async modo=>{const p=pend();if(!p.length){if(hechos.size)return toast('Ya se abrieron todos los correos');return toast('Marque al menos un proveedor',true)}
  const pv=p[0];const v=(($('#tCorreo')||{}).value||t).replace(/\[PROVEEDOR\]/g,pv);const asu=($('#tAsunto')||{}).value||asunto;const to=mailDe(pv);
  if(!abrirMail(modo,to,mailsCc(to),asu,v))return;
  hechos.add(pv);const e=document.querySelector(`[data-mest="${CSS.escape(pv)}"]`);if(e)e.textContent='✓ correo abierto';
  c.pedido=c.pedido||new Date().toISOString().slice(0,16);log(c,'Pedido de proforma a '+pv);await saveC(c);paso();
  if(!pend().length){toast(`Listo: ${hechos.size} correo(s), uno por proveedor. Revise cada uno y presione Enviar.`)}};
 const h=$('#bMailHot');if(h)h.onclick=e=>{e.stopPropagation();enviar(($('#mModo')||{}).value||modoMail())};
 const ok=await pr;
 if(!ok)return;const v=($('#tCorreo')||{}).value||t;try{await navigator.clipboard.writeText(v);toast('Mensaje copiado: péguelo en el correo')}catch(e){toast('No se pudo copiar: seleccione el texto y cópielo',true)}}
/* ---- correo a gerencia y contralor al enviar a aprobar ---- */
/* Envío de correos: se abre el correo que ya tiene sesión en ESTE equipo, así sale desde la cuenta de quien lo usa
   (no se guardan contraseñas de correo). Cada equipo recuerda su forma de envío. */
const MODOS_MAIL=[['o365','Outlook de la empresa (Microsoft 365)'],['hot','Hotmail / Outlook.com'],['app','App de correo del equipo']];
const modoMail=()=>localStorage.getItem('sgt_mail_modo')||'o365';
const selModoMail=id=>`<label>Enviar desde<select id="${id}">${MODOS_MAIL.map(([k,t])=>`<option value="${k}" ${modoMail()===k?'selected':''}>${t}</option>`).join('')}</select></label>`;
function abrirMail(modo,to,cc,asu,body){const q=k=>encodeURIComponent(k);localStorage.setItem('sgt_mail_modo',modo);
 if(modo==='app'){const u=`mailto:${to.map(q).join(',')}?${cc.length?'cc='+q(cc.join(','))+'&':''}subject=${q(asu)}${body?'&body='+q(body):''}`;location.href=u;return true}
 const base=modo==='hot'?'https://outlook.live.com/mail/0/deeplink/compose':'https://outlook.office.com/mail/deeplink/compose';
 const w=window.open(`${base}?to=${q(to.join(';'))}${cc.length?'&cc='+q(cc.join(';')):''}&subject=${q(asu)}${body?'&body='+q(body):''}`,'_blank');
 if(!w){toast('El navegador bloqueó la ventana: permita ventanas emergentes para este sitio y vuelva a presionar',true);return false}return true}
const esMovil=()=>/Android|iPhone|iPad|iPod/i.test(navigator.userAgent)||(navigator.platform==='MacIntel'&&navigator.maxTouchPoints>1);
/* borrador de correo (.eml) con formato: Outlook / Correo de Windows lo abren como correo nuevo listo para enviar */
function borradorEml(to,cc,asu,html,nombre){const b64=t=>{const u=new TextEncoder().encode(t);let x='';for(let i=0;i<u.length;i+=0x8000)x+=String.fromCharCode(...u.subarray(i,i+0x8000));return btoa(x)};
 const cuerpo=b64(`<!DOCTYPE html><html><head><meta charset="utf-8"></head><body>${html}</body></html>`).replace(/.{1,76}/g,m=>m+'\r\n');
 const eml=[`To: ${to.join(', ')}`,cc.length?`Cc: ${cc.join(', ')}`:'',`Subject: =?UTF-8?B?${b64(asu)}?=`,'X-Unsent: 1','MIME-Version: 1.0','Content-Type: text/html; charset=UTF-8','Content-Transfer-Encoding: base64','',cuerpo].filter((l,i)=>l!==''||i>6).join('\r\n');
 const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([eml],{type:'message/rfc822'}));a.download=(nombre||'correo')+'.eml';document.body.appendChild(a);a.click();setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},4000)}
const listaMails=v=>String(v||'').split(/[,;\s]+/).map(x=>x.trim().toLowerCase()).filter(x=>/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x));
const mailsGer=()=>listaMails(scfg.mailGer);
/* en copia (CC) de los correos a proveedores y a gerencia; se guarda en la configuración (Dropbox), no en el código */
const mailsCc=to=>listaMails(scfg.mailCc).filter(x=>!(to||[]).map(y=>y.toLowerCase()).includes(x));
/* ---- datos del correo a gerencia (como el informe que se hacía a mano) ---- */
const uPor=u=>/^L/i.test(u||'')?'litro':/^K/i.test(u||'')?'kg':/^G/i.test(u||'')?'galón':'unidad';
function datosGer(c){const k=calc(c);const R=recomendar(c);const P=(c.productos||[]).filter(p=>!esAceite(p));const PV=(c.proveedores||[]).filter(pv=>P.some(p=>k.price(p.id,pv)));
 const fs=(c.haciendas||[]).map(h=>h.fecha).filter(Boolean).sort();
 const prods=P.map(p=>{const q=k.tot[p.id].all;const ops=PV.map(pv=>({pv,pr:k.price(p.id,pv),d:condOf(c,pv)})).filter(o=>o.pr);const min=ops.length?Math.min(...ops.map(o=>o.pr)):0;
  const rec=(c.sugerido||{})[p.id]||(R[p.id]||{}).pv||'';return{p,q,ops,min,rec,motivo:(R[p.id]||{}).motivo||''}});
 let totRec=0;for(const x of prods){const o=x.ops.find(o=>o.pv===x.rec);if(o)totRec+=o.pr*x.q}
 const opv=k.has.av*num(k.op.avion)+k.has.dr*num(k.op.dron);return{k,PV,prods,fs,totRec,opv}}
function textoGerencia(c,obs,link){const{k,prods,fs,totRec,opv}=datosGer(c);const NL=String.fromCharCode(10);
 return `Estimados,

Por medio del presente, adjunto el cuadro comparativo de precios correspondiente a la recomendación para el Ciclo ${c.ciclo} de Fumigación${fs[0]?`, con aplicación desde el ${fdl(fs[0])} (semana ${isoWeek(fs[0])})`:''}, para ${f0n(k.has.tot)} ha (avión ${f0n(k.has.av)} ha · dron ${f0n(k.has.dr)} ha).

A continuación, detallo los precios cotizados por cada proveedor:

${prods.map((x,i)=>`${i+1}. ${x.p.nombre}${x.p.ing?' ('+x.p.ing+')':''} · ${f0n(x.q)} ${x.p.u||''}`+NL+(x.ops.length?x.ops.map(o=>`   • ${o.pv}: ${usd(o.pr)} por ${uPor(x.p.u)}${num(o.d.plazo)?', '+o.d.plazo+' días de crédito':''}${o.d.ben?', '+o.d.ben:''}${o.pv===x.rec?'  ← RECOMENDADO':''}`).join(NL):'   • (sin cotizaciones)')+(x.rec&&x.motivo?NL+`   Motivo: ${x.motivo}`:'')).join(NL+NL)}

Resumen con lo recomendado: productos ${usd(totRec)} + servicio de fumigación ${usd(opv)} = ${usd(totRec+opv)}${k.has.tot?' ('+usd((totRec+opv)/k.has.tot)+' por hectárea)':''}.
${obs?NL+obs+NL:''}
Para revisar el comparativo y elegir los proveedores, ingrese a este enlace (no pide usuario ni contraseña):
${link}

Quedo atento a sus comentarios y, sobre todo, a su confirmación respecto al proveedor con el que se autoriza realizar la compra, para proceder con la gestión correspondiente.`}
function htmlGerencia(c,obs,link){let{k,PV,prods,fs,totRec,opv}=datosGer(c);const e=esc;
 /* cuadro como el de la hoja de cálculo: dosificación, un bloque por proveedor, variación, total y costo por hectárea */
 const F='font-family:Calibri,Arial,sans-serif;font-size:12px;';const bd='border:1px solid #8c8c8c;';
 const COLS=['#1f4e79','#c55a11','#7030a0','#375623','#806000','#2f5597'],COLSc=['#ddebf7','#fce4d6','#ead1f5','#e2efda','#fff2cc','#dae3f3'];
 const verde='#375623',verdeC='#e2efda';
 const cel=(v,st)=>`<td style="${F}${bd}padding:3px 8px;${st||''}">${v}</td>`;const der='text-align:right;';
 const ha=k.has.tot||0;const fechaTx=fs[0]?fs[0].split('-').reverse().join('/'):'';
 /* columnas: proveedores que compiten (cotizan algo que otro también cotiza). Lo que solo cotiza un proveedor de fuera va aparte, con su precio en todas las columnas */
 const PVc0=PV.filter(pv=>prods.some(x=>x.ops.length>=2&&x.ops.some(o=>o.pv===pv)));const PVt=PV;PV=PVc0.length>=2?PVc0:PV;
 const N=PV.length;const dosU=x=>/^L/i.test(x.p.u||'')?'L/ha':/^K/i.test(x.p.u||'')?'kg/ha':/^G/i.test(x.p.u||'')?'gl/ha':'/ha';
 const aparte=x=>x.ops.length&&!x.ops.some(o=>PV.includes(o.pv));const principal=prods.filter(x=>!aparte(x)),coad=prods.filter(aparte);
 const precioEn=(x,pv)=>{const o=x.ops.find(o=>o.pv===pv);if(o)return o.pr;if(aparte(x)){const r0=x.ops.find(o=>o.pv===x.rec)||x.ops.slice().sort((a,b)=>a.pr-b.pr)[0];return r0.pr}return null};
 const provAp=x=>{const r0=x.ops.find(o=>o.pv===x.rec)||x.ops.slice().sort((a,b)=>a.pr-b.pr)[0];return r0?r0.pv:''};
 const totPv={};PV.forEach(pv=>totPv[pv]=0);let totQ=0;prods.forEach(x=>{totQ+=x.q;PV.forEach(pv=>{const v=precioEn(x,pv);if(v!=null)totPv[pv]+=v*x.q})});
 const A=PV[0],B=PV[1];const varLbl=N===2?`Diferencia USD<br>(${e(B)} - ${e(A)})`:'Diferencia USD<br>(más caro - más barato)';
 const vari=(vals)=>{const v=vals.filter(x=>x!=null);if(v.length<2)return{d:null,pc:null};let d,base;if(N===2){if(vals[0]==null||vals[1]==null)return{d:null,pc:null};d=vals[1]-vals[0];base=vals[0]}else{d=Math.max(...v)-Math.min(...v);base=Math.min(...v)}return{d,pc:base?d/base:null}};
 const mon=v=>v==null?'':(v<0?'('+usd(-v)+')':usd(v));const pcT=v=>v==null?'':(v<0?'('+(Math.abs(v)*100).toFixed(1).replace('.',',')+'%)':(v*100).toFixed(1).replace('.',',')+'%');
 const fila=x=>{const pr=PV.map(pv=>precioEn(x,pv));const tt=pr.map(v=>v==null?null:v*x.q);const va=vari(tt);
  return `<tr>${cel(e(String(x.p.nombre).toUpperCase())+(aparte(x)?' ('+e(provAp(x))+')':''))}${cel(f2(num(x.p.dosis)),der)}${cel(f2(x.q),der)}${PV.map((pv,i)=>{const rec=pv===x.rec&&!aparte(x);return cel(pr[i]==null?'—':e(usd(pr[i]))+(rec?' ✓':''),der+(rec?'font-weight:700;':''))+cel(tt[i]==null?'—':e(usd(tt[i])),der+(rec?'font-weight:700;':''))}).join('')}${cel(e(mon(va.d)),der)}${cel(e(pcT(va.pc)),der)}</tr>`};
 const totV=vari(PV.map(pv=>totPv[pv]||null));const haV=vari(PV.map(pv=>ha&&totPv[pv]?totPv[pv]/ha:null));
 const tabla=`<table style="border-collapse:collapse;margin-bottom:10px">
 <tr>${cel('<b>Hectáreas fumigadas</b>')}${cel('<b>'+e(f2(ha))+'</b>',der+'background:#ffff99;color:#1f3864')}</tr>
 <tr>${cel('<b>Ciclo N.</b>')}${cel('<b>'+e(c.ciclo)+'</b>',der+'background:#ffff99;color:#1f3864')}</tr>
 <tr>${cel('<b>Fecha</b>')}${cel('<b>'+e(fechaTx)+'</b>',der+'background:#ffff99;color:#1f3864')}</tr></table>
 <p style="font-family:Calibri,Arial,sans-serif;font-size:15px;font-weight:700;color:${verde};margin:6px 0 2px">1. COMPARATIVO POR PROVEEDOR</p>
 <table style="border-collapse:collapse">
 <tr><th colspan="3" style="${F}${bd}background:${verde};color:#fff;padding:4px">DOSIFICACIÓN</th>${PV.map((pv,i)=>`<th colspan="2" style="${F}${bd}background:${COLS[i%COLS.length]};color:#fff;padding:4px">${e(pv)}${num(condOf(c,pv).plazo)?' · '+condOf(c,pv).plazo+' días':''}</th>`).join('')}<th colspan="2" style="${F}${bd}background:${verde};color:#fff;padding:4px">VARIACIÓN</th></tr>
 <tr><th style="${F}${bd}background:${verde};color:#fff;padding:4px 8px">Producto</th><th style="${F}${bd}background:${verde};color:#fff;padding:4px 8px">Dosis (${e(principal[0]?dosU(principal[0]):'L/ha')})</th><th style="${F}${bd}background:${verde};color:#fff;padding:4px 8px">Cantidad total</th>${PV.map((pv,i)=>`<th style="${F}${bd}background:${COLS[i%COLS.length]};color:#fff;padding:4px 8px">Precio unit.</th><th style="${F}${bd}background:${COLS[i%COLS.length]};color:#fff;padding:4px 8px">Total USD</th>`).join('')}<th style="${F}${bd}background:${verde};color:#fff;padding:4px 8px">${varLbl}</th><th style="${F}${bd}background:${verde};color:#fff;padding:4px 8px">Diferencia %</th></tr>
 ${principal.map(fila).join('')}
 ${coad.length?`<tr><td colspan="${5+N*2}" style="${F}padding:3px">&nbsp;</td></tr>`+coad.map(fila).join(''):''}
 <tr style="background:${verdeC}">${cel('<b>TOTAL CICLO</b>','color:'+verde)}${cel('')}${cel('<b>'+e(f2(totQ))+'</b>',der)}${PV.map(pv=>cel('')+cel('<b>'+e(usd(totPv[pv]))+'</b>',der)).join('')}${cel('<b>'+e(mon(totV.d))+'</b>',der)}${cel('<b>'+e(pcT(totV.pc))+'</b>',der)}</tr>
 <tr style="background:${verdeC}">${cel('<b>COSTO POR HECTÁREA</b>','color:'+verde)}${cel('')}${cel('')}${PV.map(pv=>cel('')+cel('<b>'+e(ha?usd(totPv[pv]/ha):'—')+'</b>',der)).join('')}${cel('<b>'+e(mon(haV.d))+'</b>',der)}${cel('<b>'+e(pcT(haV.pc))+'</b>',der)}</tr>
 </table>
 <p style="font-family:Calibri,Arial,sans-serif;font-size:11px;color:#555">✓ = proveedor recomendado para ese producto. Totales solo con productos de la cotización (sin servicio de fumigación ni aceite). Con lo recomendado: productos ${e(usd(totRec))} + servicio ${e(usd(opv))} = <b>${e(usd(totRec+opv))}</b>${ha?' ('+e(usd((totRec+opv)/ha))+' por ha)':''}.</p>`;
 const p=t=>`<p style="font-family:Calibri,Arial,sans-serif;font-size:14px">${t}</p>`;
 return `<div>${p('Estimados,')}${p(`Por medio del presente, adjunto el cuadro comparativo de precios correspondiente a la recomendación para el <b>Ciclo ${e(c.ciclo)} de Fumigación</b>${fs[0]?`, con aplicación desde el ${e(fdl(fs[0]))} (semana ${isoWeek(fs[0])})`:''}, para ${e(f0n(k.has.tot))} ha.`)}${tabla}
 ${p('A continuación, detallo los precios cotizados por cada proveedor:')}
 ${prods.map((x,i)=>`<p style="font-family:Calibri,Arial,sans-serif;font-size:14px;margin:10px 0 4px"><b>${i+1}. ${e(x.p.nombre)}${x.p.ing?' ('+e(x.p.ing)+')':''}</b> · ${e(f0n(x.q))} ${e(x.p.u||'')}</p><ul style="font-family:Calibri,Arial,sans-serif;font-size:14px;margin:0">${x.ops.length?x.ops.map(o=>`<li><b>${e(o.pv)}:</b> ${e(usd(o.pr))} por ${uPor(x.p.u)}${num(o.d.plazo)?', '+o.d.plazo+' días de crédito':''}${o.d.ben?', '+e(o.d.ben):''}${o.pv===x.rec?' <b style="color:#1e7b34">← recomendado</b>':''}.</li>`).join(''):'<li>Sin cotizaciones.</li>'}</ul>${x.rec&&x.motivo?`<p style="font-family:Calibri,Arial,sans-serif;font-size:13px;color:#555;margin:2px 0 0 22px">Motivo: ${e(x.motivo)}</p>`:''}`).join('')}
 ${obs?p(e(obs).replace(/\n/g,'<br>')):''}
 ${p(`Para revisar el comparativo y elegir los proveedores, ingrese aquí (no pide usuario ni contraseña): <a href="${e(link)}">Aprobar ciclo ${e(c.ciclo)}</a>`)}
 ${p('Quedo atento a sus comentarios y, sobre todo, a su confirmación respecto al proveedor con el que se autoriza realizar la compra, para proceder con la gestión correspondiente.')}</div>`}

/* ---- enlace de gerencia sin contraseña («pase»): llave aleatoria que va solo en el enlace (después del #, no llega a ningún servidor).
   En el llavero queda cifrado con esa llave; vence en 15 días y se puede anular en Ajustes. Entra como el usuario de gerencia elegido. */
const PASE_DIAS=15;const b64url=u8=>b64e(u8).replace(/\+/g,'-').replace(/\//g,'_').replace(/=+$/,'');const b64ud=s=>b64d(String(s).replace(/-/g,'+').replace(/_/g,'/')+'==='.slice((String(s).length+3)%4));
const gerUser=()=>{const L=cfg.users.filter(u=>u.act!==false&&permOf(u).aprobar&&!esSuper(u));return cfg.users.find(u=>u.id===scfg.gerUser&&u.act!==false)||L[0]||null};
async function crearPase(c){const u=gerUser();if(!u)throw new Error('Elija en Ajustes el usuario de gerencia que aprueba con el enlace');if(!dbxOn()||!navigator.onLine)throw new Error('Se necesita internet');
 const sec=crypto.getRandomValues(new Uint8Array(32));const iv=crypto.getRandomValues(new Uint8Array(12));const id='pase:'+hex(crypto.getRandomValues(new Uint8Array(12)));const exp=Date.now()+PASE_DIAS*864e5;
 const key=await crypto.subtle.importKey('raw',sec,'AES-GCM',false,['encrypt']);
 const ct=new Uint8Array(await crypto.subtle.encrypt({name:'AES-GCM',iv},key,new TextEncoder().encode(JSON.stringify({key:(cfg.dbx&&cfg.dbx.key)||DBX_KEY,refresh:cfg.dbx.refresh,uid:u.id,exp,ciclo:c.id}))));
 const A='/acceso/acceso.json';let doc={v:1,c:[]};try{doc=await (await dbxDown(A)).json()}catch(e){if(e.status!==409)throw e}
 doc.c=(doc.c||[]).filter(x=>!(x.pase&&x.exp<Date.now())).concat([{id,pase:true,uid:u.id,exp,ciclo:c.id,iv:b64e(iv),ct:b64e(ct)}]);await dbxUp(A,jsonBlob(doc));
 return{link:REDIR()+'#aprobar&pase='+id.slice(5)+'.'+b64url(sec),u,exp}}
async function anularPases(){const A='/acceso/acceso.json';const doc=await (await dbxDown(A)).json();const n=(doc.c||[]).filter(x=>x.pase).length;doc.c=(doc.c||[]).filter(x=>!x.pase);await dbxUp(A,jsonBlob(doc));return n}
let entrandoPase=false;
async function entrarConPase(){entrandoPase=true;const m=String(location.hash).match(/pase=([0-9a-f]+)\.([A-Za-z0-9_-]+)/);if(!m)return false;
 history.replaceState(null,'',location.pathname+location.search+'#aprobar');
 try{const r=await fetch(ACCESO_URL+'&t='+Date.now(),{cache:'no-store'});const d=await r.json();const en=(d.c||[]).find(x=>x.id==='pase:'+m[1]);
  if(!en)throw new Error('Este enlace ya no es válido (fue anulado). Pida uno nuevo.');
  const key=await crypto.subtle.importKey('raw',b64ud(m[2]),'AES-GCM',false,['decrypt']);let cr;try{cr=JSON.parse(new TextDecoder().decode(await crypto.subtle.decrypt({name:'AES-GCM',iv:b64d(en.iv)},key,b64d(en.ct))))}catch(e){throw new Error('El enlace está incompleto: ábralo tal como llegó en el correo.')}
  if(Date.now()>cr.exp)throw new Error('Este enlace venció. Pida uno nuevo a compras.');
  cfg.dbx={key:cr.key,refresh:cr.refresh};await saveCfg();await pullCfg();try{await syncScfg()}catch(e){}
  const u=cfg.users.find(x=>x.id===cr.uid&&x.act!==false);if(!u||!tienePerm(u))throw new Error('El usuario de gerencia de este enlace ya no tiene acceso.');
  localStorage.setItem('sgt_pase_exp',String(cr.exp));if(cr.ciclo)curId=cr.ciclo;enter(u);location.hash='aprobar';syncSoon(100);return true}
 catch(e){showLogin();$('#lErr').textContent=e.message;return 'err'}}

async function correoGerencia(c){const to=mailsGer();const cc=mailsCc(to);const asunto=`Comparativo de precios · Ciclo ${c.ciclo} de Fumigación · aprobación`;const gu=gerUser();
 const pr=ask(`<h3>Avisar a gerencia por correo</h3><p class="sub">Para: <b>${esc(to.join(', ')||'(sin correos: póngalos en Ajustes)')}</b>${cc.length?' · Copia: <b>'+esc(cc.join(', '))+'</b>':''}.</p>
  ${gu?`<p class="sub">El enlace entra directo a Aprobación como <b>${esc(gu.nombre)}</b>, sin usuario ni contraseña, y vence en ${PASE_DIAS} días. <span id="gPase">Preparando el enlace…</span></p>`:`<div class="msg bad">Todavía no hay un usuario de Gerencia para el enlace sin contraseña: por ahora el enlace pedirá usuario y contraseña. Créelo en Ajustes › Usuarios (permiso «Gerencia») y elíjalo en Ajustes › Correo de gerencia.</div>`}
  <label>Asunto<input id="gAsunto" value="${esc(asunto)}"></label>
  <label>Observaciones (opcional: muestras, compromisos, acuerdos con el Ing., etc.)<textarea id="gObs" rows="4" style="width:100%;font:inherit" placeholder="Ej.: Icapar está dispuesto a realizar la toma de muestras de raíces antes de la fumigación y repetir el muestreo después de 45 días."></textarea></label>
  <details><summary>Ver cómo queda el correo</summary><div id="gPrev" style="background:#fff;color:#111;padding:10px;border-radius:8px;overflow:auto;max-height:50vh"></div></details>
  ${selModoMail('gModo')}
  <p class="sub"><b>App de correo (computadora):</b> se descarga el correo completo, con el cuadro y las negritas; al abrirlo queda listo en Outlook para Enviar. <b>Outlook web, Hotmail o celular:</b> se abre el correo ya dirigido y el contenido queda copiado: haga clic en el cuerpo y pegue (Ctrl+V).</p>
  <div class="row wrap"><button class="btn pri" id="bGerHot" type="button">✉ Abrir correo</button></div>`,'Cerrar','ghost');
 let link=linkGer(),listo=!gu;
 if(gu)crearPase(c).then(p=>{link=p.link;listo=true;prev();const e=$('#gPase');if(e)e.textContent='✓ Enlace listo.';log(c,'Enlace sin contraseña para '+p.u.nombre+' (vence '+fdl(new Date(p.exp).toISOString().slice(0,10))+')')}).catch(e=>{listo=true;const x=$('#gPase');if(x)x.textContent='No se pudo crear el enlace sin contraseña ('+e.message+'): se enviará el enlace normal.'});
 /* la vista previa lleva el enlace real (se abre en otra pestaña para probarlo) */
 const prev=()=>{const g=$('#gPrev');if(!g)return;g.innerHTML=htmlGerencia(c,$('#gObs').value.trim(),link);g.querySelectorAll('a').forEach(a=>{a.target='_blank';a.rel='noopener'})};prev();$('#gObs').oninput=prev;
 $('#bGerHot').onclick=e=>{e.stopPropagation();if(!to.length)return toast('Ponga los correos de gerencia en Ajustes',true);if(!listo)return toast('Preparando el enlace… presione otra vez en un segundo');
  const obs=$('#gObs').value.trim(),asu=$('#gAsunto').value,html=htmlGerencia(c,obs,link),txt=textoGerencia(c,obs,link);
  let cp;try{cp=navigator.clipboard.write([new ClipboardItem({'text/html':new Blob([html],{type:'text/html'}),'text/plain':new Blob([txt],{type:'text/plain'})})])}catch(x){cp=Promise.reject(x)}
  const modo=$('#gModo').value;
  if(modo==='app'&&!esMovil()){borradorEml(to,cc,asu,html,`Aprobacion ciclo ${c.ciclo} Sigatoka`);localStorage.setItem('sgt_mail_modo','app');cp.catch(()=>{});toast('Se descargó el correo listo (con el cuadro): ábralo y se abre en su app de correo para presionar Enviar',false);log(c,'Correo de aprobación a '+to.join(', '));saveC(c);return}
  /* web y celular: se abre el correo vacío y se pega el cuadro con formato */
  if(!abrirMail(modo,to,cc,asu,''))return;
  cp.then(()=>toast('Correo copiado con el cuadro: en el correo nuevo haga clic en el cuerpo, pegue (Ctrl+V o mantener presionado › Pegar) y Enviar'))
   .catch(()=>navigator.clipboard.writeText(txt).then(()=>toast('Texto copiado: péguelo en el correo con Ctrl+V')).catch(()=>toast('No se pudo copiar: use «Ver cómo queda el correo», seleccione y copie',true)));
  log(c,'Correo de aprobación a '+to.join(', '));saveC(c)};
 await pr}
function vCant(c,k){const P=c.productos,av=P.filter(p=>p.avion),dr=P.filter(p=>p.dron);
 return `<section class="card glass"><h2>Cantidades por hacienda</h2><div class="scroll"><table class="tbl num"><thead><tr><th class="l" rowspan="2">Hacienda</th>${av.length?`<th class="av" colspan="${av.length}">Aplicación con avión</th>`:''}${dr.length?`<th class="dr" colspan="${dr.length}">Aplicación con dron</th>`:''}</tr>
 <tr>${av.map(p=>`<th class="av"><small>${esc(p.ing)}</small>${esc(p.nombre)}<small>${esc(p.u)} · ${f2(num(p.dosis))}</small></th>`).join('')}${dr.map(p=>`<th class="dr"><small>${esc(p.ing)}</small>${esc(p.nombre)}<small>${esc(p.u)} · ${f2(num(p.dosis))}</small></th>`).join('')}</tr></thead><tbody>
 ${c.haciendas.map(h=>`<tr><td class="l">${esc(h.nombre)}</td>${av.map(p=>`<td class="av">${k.q(h,p,'avion')?f2(k.q(h,p,'avion')):''}</td>`).join('')}${dr.map(p=>`<td class="dr">${k.q(h,p,'dron')?f2(k.q(h,p,'dron')):''}</td>`).join('')}</tr>`).join('')}
 <tr class="tot"><td class="l">TOTAL</td>${av.map(p=>`<td>${f2(k.tot[p.id].avion)}</td>`).join('')}${dr.map(p=>`<td>${f2(k.tot[p.id].dron)}</td>`).join('')}</tr></tbody></table></div></section>`}

function vPrecios(c){const k=calc(c);const ed=editable(c);const dis=ed?'':'disabled';const PV=c.proveedores||[];
 if(!(c.productos||[]).length)return '<div class="msg">Primero cargue la recomendación.</div>';
 const low=pid=>{const v=PV.map(p=>k.price(pid,p)).filter(x=>x>0);return v.length>1?Math.min(...v):0};
 return `<section class="card glass"><div class="row wrap"><label class="sm">Vuelo avión $/ha<input id="opA" inputmode="decimal" value="${esc(c.operacion.avion)}" ${dis}></label><label class="sm">Vuelo dron $/ha<input id="opD" inputmode="decimal" value="${esc(c.operacion.dron)}" ${dis}></label><label class="sm">Aceite A/A $/GL<input id="opAc" inputmode="decimal" value="${esc(precioAceite(c))}" ${dis}></label></div></section>
 <section class="card glass"><div class="row between wrap"><h2>Comparativo por proveedor</h2>${ed?`<div class="row wrap"><button class="btn ghost sm" id="bCorreo" type="button">✉ Mensaje para proveedores</button><button class="btn ghost sm" id="bBuzon" type="button">📥 Buscar proformas en el correo</button><button class="btn pri sm" id="bProf" type="button">📄 Leer proforma</button><button class="btn ghost sm" id="bProfFoto" type="button">📷 Tomar foto</button></div>`:''}</div><p class="sub">Suba la proforma en Excel, PDF o imagen, o tómele una foto: la app reconoce el proveedor y pone los precios.</p><div class="scroll"><table class="tbl num"><thead><tr><th class="l" rowspan="2">Producto</th><th rowspan="2">Dosis</th><th rowspan="2">Cantidad</th>
 ${PV.map((p,i)=>`<th colspan="2" class="pvh"><input class="t pv" list="dlProv" data-pv="${i}" value="${esc(p)}" ${dis}>${(d=>`<span class="cond"><label class="ben">Beneficio<input class="t" data-cond="${esc(p)}|ben" value="${esc(d.ben)}" placeholder="entrega, bonificación…" ${dis}></label><small class="cd">${num(d.plazo)?d.plazo+' días de crédito':'Contado'}</small></span>`)(condOf(c,p))}${ed?`<span class="row"><button class="btn xs ghost" data-leer="${i}" type="button">Leer proforma</button><button class="x" data-delpv="${i}" type="button" aria-label="Quitar proveedor">×</button></span>`:''}</th>`).join('')}<th rowspan="2">Diferencia</th></tr>
 <tr>${PV.map(()=>'<th>Precio</th><th>Total</th>').join('')}</tr></thead><tbody>
 ${c.productos.map(p=>{const lo=low(p.id);const vals=PV.map(pv=>k.price(p.id,pv)).filter(x=>x>0);const dif=vals.length>1?(Math.max(...vals)-Math.min(...vals))*k.tot[p.id].all:0;
  if(esAceite(p))return '';
  return `<tr><td class="l"><b>${esc(p.nombre)}</b><small>${esc(p.ing)}</small></td><td>${f2(num(p.dosis))}</td><td>${f2(k.tot[p.id].all)}</td>${PV.map(pv=>{const pr=k.price(p.id,pv);const s=(c.sugerido||{})[p.id]===pv;return `<td class="pr ${s?'sel':''} ${pr&&pr===lo?'low':''}" data-sug="${esc(p.id)}|${esc(pv)}"><input data-precio="${esc(p.id)}|${esc(pv)}" inputmode="decimal" value="${pr||''}" placeholder="$" ${dis}></td><td class="${pr&&pr===lo?'low':''}">${pr?usd(pr*k.tot[p.id].all):''}</td>`}).join('')}<td>${dif?usd(dif):''}</td></tr>`}).join('')}
 <tr class="tot"><td class="l">TOTAL CICLO</td><td></td><td></td>${PV.map(pv=>`<td></td><td>${usd(k.provTot[pv].t)}</td>`).join('')}<td></td></tr>
 <tr class="tot"><td class="l">COSTO POR HECTÁREA</td><td></td><td></td>${PV.map(pv=>`<td></td><td>${usd(k.has.tot?k.provTot[pv].t/k.has.tot:0)}</td>`).join('')}<td></td></tr></tbody></table></div>
 <datalist id="dlProv">${scfg.proveedores.map(p=>`<option value="${esc(p)}">`).join('')}</datalist>
 <p class="sub">Toque un precio para marcarlo como sugerido. En verde, el más barato. La gerencia elige el definitivo.</p>
 ${ed?`<div class="row wrap"><button class="btn ghost sm" id="bAddPv" type="button">+ Proveedor</button><button class="btn ghost sm" id="bSugBarato" type="button">Sugerir el más barato</button></div>`:''}</section>
 <div class="row end">${c.estado==='por_aprobar'?`<span class="chip por_aprobar">Esperando a gerencia</span><a class="btn ghost" target="_blank" rel="noopener" href="${waLink(c)}">Avisar a gerencia por WhatsApp</a>`:''}${ed?`<button class="btn pri" id="bEnviarAprob" type="button">${c.estado==='por_aprobar'?'Volver a enviar a gerencia':'Enviar a gerencia para aprobar →'}</button>`:''}</div>`}
const linkGer=()=>REDIR()+'#aprobar';
const waLink=c=>'https://wa.me/?text='+encodeURIComponent(`Ciclo ${c.ciclo} de Sigatoka listo para aprobar. Entre aquí y elija los proveedores: ${linkGer()}`);

function vAprobar(c){const k=calc(c);const PV=c.proveedores||[];const puede=(can('aprobar')&&['por_aprobar','devuelto','borrador'].includes(c.estado))||(editId===c.id&&(can('aprobar')||can('compras')));
 const pend=Object.values(ciclos).filter(x=>!x.borrado&&x.estado==='por_aprobar'&&x.id!==c.id);
 let h=pend.length?`<div class="msg">También por aprobar: ${pend.map(x=>`<button class="btn xs ghost" data-abrir="${esc(x.id)}" type="button">Ciclo ${x.ciclo} · ${x.anio}</button>`).join(' ')}</div>`:'';
 if(!can('aprobar'))h+='<div class="msg">Aquí la gerencia elige y aprueba el proveedor de cada producto.</div>';
 if(!(c.productos||[]).length)return h+'<div class="msg">El ciclo no tiene productos todavía.</div>';
 const g=c.ganador||{};const ok=c.productos.every(p=>g[p.id]);let tot=0;for(const p of c.productos)tot+=k.winP(p.id)*k.tot[p.id].all;
 const R=recomendar(c);const rl=c.productos.filter(p=>R[p.id]);const igual=rl.every(p=>g[p.id]===R[p.id].pv);const ah=rl.reduce((a,p)=>a+R[p.id].ahorro,0);
 if(rl.length)h+=`<section class="card glass reco"><div class="rh"><span class="spark">★</span><div><h2>Recomendación de compra</h2><p class="sub">Compara precio y días de crédito de cada proveedor (costo del dinero ${f1(tasa())}% mensual).${ah>1?` Frente a la opción más cara se ahorran <b>${usd0(ah)}</b>.`:''}</p></div></div>
  <ul class="rlist">${rl.map(p=>`<li><b>${esc(p.nombre)}</b><span class="pvb">${esc(R[p.id].pv)}</span><em>${esc(R[p.id].motivo)}</em></li>`).join('')}</ul>
  ${puede?`<div class="row end"><button class="btn ${igual?'ghost':'ok'}" id="bAplicarReco" type="button" ${igual?'disabled':''}>${igual?'✓ Elección igual a la recomendación':'Elegir lo recomendado'}</button></div>`:''}</section>`;
 h+=`<div class="pgrid">${c.productos.map(p=>{const vals=PV.map(pv=>k.price(p.id,pv)).filter(x=>x>0);const lo=vals.length?Math.min(...vals):0;
  if(esAceite(p)&&g[p.id]===AA)return `<section class="pcard glass"><header><b>${esc(p.nombre)}</b><small>Aceite agrícola</small><span>${f2(k.tot[p.id].all)} ${esc(p.u)}</span></header><div class="opts"><div class="opt sel"><b>${AA}</b><span>${usd(k.winP(p.id))} c/u</span><em>${usd(k.winP(p.id)*k.tot[p.id].all)}</em><small class="cd">No se cotiza: se compra con el servicio de fumigación</small></div></div></section>`;
  return `<section class="pcard glass"><header><b>${esc(p.nombre)}</b><small>${esc(p.ing)}</small><span>${f2(k.tot[p.id].all)} ${esc(p.u)}</span></header><div class="opts">
  ${PV.map(pv=>{const pr=k.price(p.id,pv);if(!pr)return '';const s=g[p.id]===pv;return `<button type="button" class="opt ${s?'sel':''}" data-gan="${esc(p.id)}|${esc(pv)}" ${puede?'':'disabled'}><b>${esc(pv)}</b><span>${usd(pr)} c/u</span><em>${usd(pr*k.tot[p.id].all)}</em>${(d=>[num(d.plazo)?d.plazo+' días crédito':'Contado',num(d.desc)?d.desc+'% desc.':'',d.ben].filter(Boolean).map(x=>`<small class="cd">${esc(x)}</small>`).join(''))(condOf(c,pv))}<span class="tags">${R[p.id]&&R[p.id].pv===pv?'<i class="tag r">★ Recomendado</i>':''}${pr===lo&&vals.length>1?'<i class="tag">Más barato</i>':''}${(c.sugerido||{})[p.id]===pv?'<i class="tag s">Sugerido</i>':''}</span></button>`}).join('')||'<span class="sub">Sin precios</span>'}</div></section>`}).join('')}</div>
 <div class="kpis"><div class="kpi"><small>Productos con lo elegido</small><b>${usd0(tot)}</b></div><div class="kpi acc"><small>Costo Sigatoka / ha</small><b>${usd(k.haSg)}</b></div><div class="kpi"><small>Costo del ciclo</small><b>${usd0(k.total)}</b></div></div>`;
 if(c.aprobadoPor)h+=`<p class="sub">Aprobó ${esc(c.aprobadoPor)} · ${fdt(c.aprobadoEn)}</p>`;
 if(puede)h+=`<div class="row end sticky"><button class="btn ghost bad" id="bDevolver" type="button">Devolver con nota</button><button class="btn ok big" id="bAprobar" type="button" ${ok?'':'disabled'}>✓ Aprobar proveedores</button></div>${ok?'':'<p class="sub r">Elija un proveedor en cada producto.</p>'}`;
 if(['aprobado','excel','fumigado'].includes(c.estado)&&(can('aprobar')||can('compras')))h+=`<div class="row end"><button class="btn ghost" id="bReabrir" type="button">Reabrir para cambiar</button></div>`;
 return h}

function vCot(c){const k=calc(c);const P=c.productos||[];const g=c.ganador||{};
 if(!P.length)return '<div class="msg">Sin productos.</div>';
 if(!P.every(p=>g[p.id]))return '<div class="msg">La cotización se llena sola cuando la gerencia aprueba un proveedor para cada producto.</div>';
 const av=P.filter(p=>p.avion).sort((a,b)=>esAceite(a)-esAceite(b)),dr=P.filter(p=>p.dron).sort((a,b)=>esAceite(a)-esAceite(b));const hd=c.haciendas;const sumCol=(p,m)=>hd.reduce((a,h)=>a+k.q(h,p,m),0);
 const col=(p,m)=>`<th class="${m==='avion'?'av':'dr'}"><small>${esc(p.ing)}</small>${esc(p.nombre)}<small>${esAceite(p)?'Con el servicio de fumigación':esc(g[p.id])} · ${usd(k.winP(p.id))}</small><small>${esc(p.u)} ${f2(num(p.dosis))}</small></th>`;
 let h=`<div class="kpis"><div class="kpi"><small>Costo total del ciclo</small><b>${usd0(k.total)}</b></div><div class="kpi acc"><small>Costo Sigatoka / ha</small><b>${usd(k.haSg)}</b></div><div class="kpi"><small>Hectáreas</small><b>${f1(k.has.tot)}</b><em>${f1(k.has.av)} avión · ${f1(k.has.dr)} dron</em></div></div>
 <section class="card glass"><h2>VIESFRUT S.A. · FRUTESCA — Sigatoka ciclo ${esc(c.ciclo)} · ${esc(c.anio)}</h2><div class="scroll"><table class="tbl num"><thead><tr><th class="l" rowspan="2">Hacienda</th><th rowspan="2">Área</th><th rowspan="2">Dron</th><th rowspan="2">Avión</th>${av.length?`<th class="av" colspan="${av.length+1}">Aplicación con avión</th>`:''}${dr.length?`<th class="dr" colspan="${dr.length+1}">Aplicación con dron</th>`:''}<th rowspan="2">Costo Sigatoka</th><th rowspan="2">$/ha</th><th rowspan="2">Foliares</th><th rowspan="2">Costo total</th></tr>
 <tr>${av.map(p=>col(p,'avion')).join('')}${av.length?`<th class="av">Vuelo<small>${usd(c.operacion.avion)}/ha</small></th>`:''}${dr.map(p=>col(p,'dron')).join('')}${dr.length?`<th class="dr">Vuelo<small>${usd(c.operacion.dron)}/ha</small></th>`:''}</tr></thead><tbody>
 ${k.porHac.map(({h:x,sg,fo,tot,ha})=>`<tr><td class="l">${esc(x.nombre)}</td><td>${f2(num(x.hasTotal))}</td><td>${num(x.hasDron)?f2(num(x.hasDron)):''}</td><td>${f2(num(x.hasAvion))}</td>
  ${av.map(p=>`<td class="av">${k.q(x,p,'avion')?f2(k.q(x,p,'avion')):''}</td>`).join('')}${av.length?`<td class="av">${num(x.hasAvion)?f2(num(x.hasAvion)):''}</td>`:''}
  ${dr.map(p=>`<td class="dr">${k.q(x,p,'dron')?f2(k.q(x,p,'dron')):''}</td>`).join('')}${dr.length?`<td class="dr">${num(x.hasDron)?f2(num(x.hasDron)):''}</td>`:''}
  <td>${usd(sg)}</td><td><b>${usd(ha)}</b></td><td>${fo?usd(fo):''}</td><td>${usd(tot)}</td></tr>`).join('')}
 <tr class="tot"><td class="l">TOTAL</td><td>${f2(k.has.tot)}</td><td>${f2(k.has.dr)}</td><td>${f2(k.has.av)}</td>${av.map(p=>`<td>${f2(sumCol(p,'avion'))}</td>`).join('')}${av.length?`<td>${f2(k.has.av)}</td>`:''}${dr.map(p=>`<td>${f2(sumCol(p,'dron'))}</td>`).join('')}${dr.length?`<td>${f2(k.has.dr)}</td>`:''}<td>${usd(k.sg)}</td><td><b>${usd(k.haSg)}</b></td><td>${usd(k.fo)}</td><td>${usd(k.total)}</td></tr>
 <tr class="tot usd"><td class="l">USD</td><td></td><td></td><td></td>${av.map(p=>`<td>${usd(sumCol(p,'avion')*k.winP(p.id))}</td>`).join('')}${av.length?`<td>${usd(k.has.av*num(c.operacion.avion))}</td>`:''}${dr.map(p=>`<td>${usd(sumCol(p,'dron')*k.winP(p.id))}</td>`).join('')}${dr.length?`<td>${usd(k.has.dr*num(c.operacion.dron))}</td>`:''}<td colspan="4"></td></tr>
 </tbody></table></div></section>`;
 const emps=[...new Set(scfg.haciendas.map(x=>x.emp))];const ed=can('compras');
 h+=`<section class="card glass"><h2>Compras por empresa</h2><div class="scroll"><table class="tbl num stack"><thead><tr><th class="l">Producto</th><th class="l">Empresa</th><th class="l">Proveedor</th><th>Necesidad</th><th>Saldo en BC</th><th>Presentación</th><th>A comprar</th><th>Valor</th></tr></thead><tbody>
 ${P.filter(p=>!esAceite(p)).flatMap(p=>emps.map(e=>{const nec=k.tot[p.id].emp[e]||0;if(!nec)return '';const sal=num(((c.saldos||{})[p.id]||{})[e]);const pres=num((c.presentacion||{})[p.id])||1;const cmp=Math.max(0,Math.ceil(aPedir(c,k,p,e)/pres-1e-9)*pres);
  return `<tr><td class="l"><b>${esc(p.nombre)}</b></td><td class="l">${esc(e)}</td><td class="l">${esc(g[p.id])}</td><td>${f2(nec)} ${esc(p.u)}</td><td><input data-saldo="${esc(p.id)}|${esc(e)}" inputmode="decimal" value="${sal||''}" ${ed?'':'disabled'}></td><td><input data-pres="${esc(p.id)}" inputmode="decimal" value="${num((c.presentacion||{})[p.id])||''}" placeholder="1" ${ed?'':'disabled'}></td><td><b>${f2(cmp)}</b></td><td>${usd(cmp*k.winP(p.id))}</td></tr>`})).join('')}</tbody></table></div></section>
 <div class="row end"><button class="btn ghost" id="bXlsx" type="button">Descargar cotización (Excel)</button>${c.estado==='aprobado'&&can('compras')?'<a class="btn pri" href="#plan">Llenar Excel →</a>':''}</div>`;
 return h}

function filasPlan(c){const out=[],warn=[];
 for(const h of c.haciendas||[]){const d=hacDef(h.nombre);if(!d){if(num(h.hasTotal))warn.push(`${h.nombre}: no está en Ajustes`);continue}
  for(const m of['avion','dron']){const area=num(m==='avion'?h.hasAvion:h.hasDron);if(!area)continue;const hoja=d[m];if(!hoja){warn.push(`${h.nombre}: ${area} ha en ${m} pero no hay pestaña de ${m} en Ajustes`);continue}
   out.push({hoja,hacienda:d.n,modo:m==='avion'?'Avión':'Drone',area,fecha:(c.fechas||{})[hoja]||h.fecha||c.fecha,ciclo:num(c.ciclo),productos:c.productos.filter(p=>aplica(p,h,m)&&num(p.dosis)).map(p=>({pid:p.id,cat:p.cat,nombre:p.plan||p.nombre,dosis:num(p.dosis)}))})}}
 /* mismo orden de fincas que la hoja «semana» del PLAN SIGATOKA */
 const ORD=(typeof SECTORES!=='undefined'?SECTORES.map(x=>x[1]):[]);const ix=h=>{const i=ORD.indexOf(h);return i<0?99:i};out.sort((a,b)=>ix(a.hoja)-ix(b.hoja));
 return{out,warn}}
function vPlan(c){const{out,warn}=filasPlan(c);const ok=['aprobado','excel','fumigado'].includes(c.estado);const ex=c.excel;const fu=c.fumigado||{};const puedeF=['excel','fumigado'].includes(c.estado)&&can('compras');
 let h=`<section class="card glass excel">${escena('sm')}<div><h2>Plan Sigatoka interno</h2>

 ${!planOn()?`<div class="msg bad">Falta conectar el Dropbox de los Excel (Ajustes, superusuario).</div>`:''}
 <div class="row wrap"><button class="btn ghost big" id="bBajarPlan" type="button">⬇ Descargar plan Sigatoka</button>${ok&&can('compras')?`<button class="btn pri big" id="bLlenar" type="button">⚡ ${ex?'Volver a llenar en el plan':'Llenar en el plan'}</button>`:''}${puedeF?`<button class="btn ok big" id="bFumigo" type="button">✓ Ya se fumigó / cambiar</button>`:''}${secOk('dashboard')?'<a class="btn ghost big" href="dashboard/">📊 Ver dashboard</a>':''}${!ok?'<span class="chip">Se habilita cuando la gerencia aprueba</span>':''}</div></div></section>`;
 if(ex){const er=[];for(const l of ex.lineas||[]){if(/^— /.test(l))break;if(/^ERROR|^AVISO/.test(l))er.push(l)}if(er.length)h+=`<div class="msg bad">${er.map(esc).join('<br>')}<br><small>Detalle completo en Ajustes › Registro de cambios.</small></div>`}
 if(warn.length)h+=`<div class="msg bad">${warn.map(esc).join('<br>')}</div>`;
 h+=`<section class="card glass"><h2>Lo que se escribe en el plan</h2><div class="scroll"><table class="tbl stack"><thead><tr><th class="l">Pestaña</th><th class="l">Tipo</th><th>Ciclo</th><th class="l">Fecha</th><th>Sem.</th><th>Área</th><th class="l">Productos (dosis/ha)</th><th class="l">En el plan</th></tr></thead><tbody>
 ${out.map(r=>`<tr><td class="l"><b>${esc(r.hoja)}</b></td><td class="l">${esc(r.modo)}</td><td>${esc(r.ciclo)}</td><td class="l">${ok&&can('compras')?`<input type="date" class="pfecha" data-pfecha="${esc(r.hoja)}" value="${esc((fu[r.hoja]||{}).fecha||r.fecha)}">`:esc(fdl((fu[r.hoja]||{}).fecha||r.fecha))}</td><td>${esc(isoWeek((fu[r.hoja]||{}).fecha||r.fecha))}</td><td>${f2(r.area)}</td><td class="l wrap">${r.productos.map(p=>esc(p.nombre)+' '+f2(p.dosis)).join(' · ')}</td><td class="l">${fu[r.hoja]?`<span class="est hecho">✓ Fumigado ${esc(fdl(fu[r.hoja].fecha))}</span>`:ex&&ex.ok?'<span class="est prog">Programado</span>':'<span class="est rojo">Estimado</span>'}</td></tr>`).join('')}</tbody></table></div></section>`;

 return h}

function vAjustes(){const usAll=cfg.users.filter(u=>u.act!==false).sort((a,b)=>String(a.nombre).localeCompare(b.nombre,'es'));const us=usAll.filter(tienePerm);const otros=usAll.filter(u=>!tienePerm(u));
 return `<div class="chead"><div><h1>Ajustes</h1><p class="sub">Solo superusuarios.</p></div></div>
 <section class="card glass"><h2>Enlace para la gerencia</h2><p class="sub">Con el permiso «Gerencia» (y sin «Compras») solo ve Aprobación, Cotización e Inicio.</p>
  <div class="row wrap"><input readonly value="${esc(linkGer())}" class="grow" onclick="this.select()"><button class="btn ghost" id="bCopiaLink" type="button">Copiar</button><a class="btn pri" target="_blank" rel="noopener" href="https://wa.me/?text=${encodeURIComponent('Entre aquí para aprobar los proveedores de Sigatoka: '+linkGer())}">Enviar por WhatsApp</a></div></section>
 <section class="card glass"><div class="row between"><h2>Usuarios y permisos</h2><button class="btn pri sm" id="bNuevoUsr" type="button">+ Nuevo usuario</button></div><p class="sub">Usuarios que pueden entrar a Sigatoka Cotizaciones.</p><div class="scroll"><table class="tbl stack"><thead><tr><th class="l">Usuario</th>${PERMS.map(p=>`<th>${esc(p[1].split(':')[0])}</th>`).join('')}<th class="l">Secciones</th><th></th></tr></thead><tbody>
 ${us.map(u=>`<tr><td class="l"><b>${esc(u.nombre)}</b> <small>${esc(u.usuario)}${u.super?' · superusuario':''}</small></td>${PERMS.map(([k])=>`<td><input type="checkbox" data-perm="${esc(u.id)}|${k}" ${u.super||permOf(u)[k]?'checked':''} ${u.super?'disabled':''}></td>`).join('')}<td class="l">${esSuper(u)?'<small>Todas</small>':`<button class="btn xs ghost" data-secu="${esc(u.id)}" type="button">${Array.isArray(permOf(u).sec)?esc(permOf(u).sec.length+' de '+SECS.length):'Según su rol'} ✎</button>`}</td><td><span class="row"><button class="btn xs ghost" data-pwu="${esc(u.id)}" type="button">Contraseña</button>${!u.super&&u.id!==me.id?`<button class="btn xs ghost bad" data-quitu="${esc(u.id)}" type="button">Quitar</button>`:''}</span></td></tr>`).join('')}</tbody></table></div>
 ${otros.length?`<div class="row wrap"><select id="aOtroUsr"><option value="">+ Dar acceso a un usuario que ya existe…</option>${otros.map(u=>`<option value="${esc(u.id)}">${esc(u.nombre)} (${esc(u.usuario)})</option>`).join('')}</select></div>`:''}</section>
 <section class="card glass"><h2>Dropbox de los Excel</h2>${planOn()?`<p>Conectado${scfg.plan.cuenta?' a <b>'+esc(scfg.plan.cuenta)+'</b>':''} · ${esc(fdl((scfg.plan.desde||'').slice(0,10)))} ${scfg.plan.por?'· por '+esc(scfg.plan.por):''}</p>`:'<p class="sub">Sin conectar.</p>'}
  <div class="row wrap"><label class="grow">App key (Dropbox, acceso completo)<input id="aPlanKey" value="${esc((scfg.plan&&scfg.plan.key)||PLAN_KEY)}" autocapitalize="none"></label><button class="btn pri" id="bPlanCon" type="button">${planOn()?'Reconectar':'Conectar'}</button></div>
  <label>Archivo PLAN SIGATOKA<input id="aPlan" value="${esc(scfg.planPath)}"></label><label>Archivo de cotizaciones<input id="aCot" value="${esc(scfg.cotPath)}"></label><label>Carpeta de respaldos<input id="aResp" value="${esc(scfg.respaldos)}"></label></section>
 <section class="card glass"><h2>Correo de gerencia</h2><p class="sub">Al «Enviar a gerencia para aprobar» se prepara un correo a estas direcciones con las propuestas, lo recomendado y el enlace para aprobar.</p><label>Correos de gerencia para aprobar (Para)<input id="aMailGer" type="email" multiple autocapitalize="none" value="${esc(mailsGer().join(', '))}"></label>
  <label>En copia (CC) en cotizaciones a proveedores y en aprobación<input id="aMailCc" type="email" multiple autocapitalize="none" value="${esc(listaMails(scfg.mailCc).join(', '))}"></label>
  <div class="row wrap" style="align-items:flex-end"><label class="grow">Usuario con el que entra el enlace sin contraseña (solo Aprobación)<select id="aGerUser">${cfg.users.filter(u=>u.act!==false&&permOf(u).aprobar&&!esSuper(u)).map(u=>`<option value="${esc(u.id)}" ${gerUser()&&gerUser().id===u.id?'selected':''}>${esc(u.nombre)} (${esc(u.usuario)})</option>`).join('')||'<option value="">Cree un usuario con permiso Gerencia</option>'}</select></label><button class="btn ghost bad" id="bAnularPases" type="button">Anular enlaces enviados</button></div><p class="sub">Cada enlace vence a los ${PASE_DIAS} días. Si un correo se reenvió por error, anule los enlaces: dejan de funcionar en equipos nuevos.</p></section>
 <section class="card glass"><h2>Proveedores, plazo y correo</h2><p class="sub">El plazo queda guardado y se usa en todas las cotizaciones. El correo se usa en «Mensaje para proveedores» (puede poner varios separados por coma).</p><div class="scroll"><table class="tbl"><thead><tr><th class="l">Proveedor</th><th>Días de crédito</th><th class="l">Correo</th><th></th></tr></thead><tbody>
  ${scfg.proveedores.map((pv,i)=>`<tr><td class="l"><input class="t" data-aprov="${i}" value="${esc(pv)}"></td><td><input data-aplazo="${esc(pv)}" inputmode="numeric" value="${num(((scfg.provCond||{})[pv]||{}).plazo)||''}" placeholder="contado"></td><td class="l"><input class="t" type="email" multiple data-amail="${esc(pv)}" value="${esc(((scfg.provCond||{})[pv]||{}).email||'')}" placeholder="ventas@proveedor.com" autocapitalize="none"></td><td><button class="x" data-adelprov="${i}" type="button" aria-label="Quitar proveedor">×</button></td></tr>`).join('')}</tbody></table></div>
  <div class="row"><button class="btn ghost sm" id="bAddProvA" type="button">+ Proveedor</button></div></section>
 <section class="card glass"><h2>Valores por defecto de cada ciclo</h2>
  <div class="row wrap"><label class="sm">Vuelo avión $/ha<input id="aOpA" inputmode="decimal" value="${esc(scfg.operacion.avion)}"></label><label class="sm">Vuelo dron $/ha<input id="aOpD" inputmode="decimal" value="${esc(scfg.operacion.dron)}"></label><label class="sm">Aceite A/A $/GL<input id="aOpAc" inputmode="decimal" value="${esc(scfg.operacion.aceite!=null?scfg.operacion.aceite:8.8)}"></label><label class="sm">Costo del dinero % mensual<input id="aTasa" inputmode="decimal" value="${esc(tasa())}"></label></div></section>
 <section class="card glass"><h2>Haciendas y pestañas del plan</h2><div class="scroll"><table class="tbl"><thead><tr><th class="l">Hacienda</th><th class="l">Empresa</th><th class="l">Pestaña avión</th><th class="l">Pestaña dron</th><th>Has total</th><th>Has dron</th><th>Has avión</th><th></th></tr></thead><tbody>
 ${scfg.haciendas.map((h,i)=>`<tr data-ch="${i}"><td class="l"><input class="t" data-f="n" value="${esc(h.n)}"></td><td class="l"><input class="t" data-f="emp" value="${esc(h.emp)}"></td><td class="l"><input class="t" data-f="avion" value="${esc(h.avion)}"></td><td class="l"><input class="t" data-f="dron" value="${esc(h.dron)}"></td><td><input data-f="ha" inputmode="decimal" value="${esc(h.ha??'')}" style="width:70px"></td><td><input data-f="dr" inputmode="decimal" value="${esc(h.dr??'')}" style="width:60px"></td><td>${num(h.ha)?f2(num(h.ha)-num(h.dr)):''}</td><td><button class="x" data-delch="${i}" type="button" aria-label="Quitar">×</button></td></tr>`).join('')}</tbody></table></div>
 <button class="btn ghost sm" id="bAddCH" type="button">+ Hacienda</button></section>
 <section class="card glass"><h2>Productos conocidos</h2><p class="sub">Se aprenden al guardar cada ciclo.</p><div class="scroll"><table class="tbl stack"><thead><tr><th class="l">Producto</th><th class="l">Ingrediente activo</th><th class="l">Tipo</th><th class="l">En el plan</th><th></th></tr></thead><tbody>
 ${Object.entries(scfg.productos).sort().map(([k,p])=>`<tr><td class="l"><b>${esc(k)}</b></td><td class="l">${esc(p.ing)}</td><td class="l">${esc(CATS[p.cat]||p.cat)}</td><td class="l">${esc(p.plan)}</td><td><button class="x" data-delprod="${esc(k)}" type="button" aria-label="Olvidar">×</button></td></tr>`).join('')}</tbody></table></div></section>
 ${vRegistro()}`}
/* ===== registro de cambios: el historial de todos los ciclos, por día y por usuario ===== */
let regC='',regU='',regD=14;
function vRegistro(){const ev=[];for(const c of Object.values(ciclos)){if(!c||c.borrado)continue;for(const x of c.historial||[])ev.push({t:+x.t||0,u:x.u||'',txt:x.txt||'',c})}
 ev.sort((a,b)=>b.t-a.t);const usuarios=[...new Set(ev.map(e=>e.u).filter(Boolean))].sort();const cics=[...new Set(ev.map(e=>e.c.id))].sort().reverse();
 const desde=regD?Date.now()-regD*864e5:0;const fl=ev.filter(e=>(!regC||e.c.id===regC)&&(!regU||e.u===regU)&&e.t>=desde);
 const dia=t=>{const d=new Date(t);const x=d.toLocaleDateString('es-EC',{weekday:'long',day:'numeric',month:'long',year:'numeric'});return x.charAt(0).toUpperCase()+x.slice(1)};const hora=t=>new Date(t).toLocaleTimeString('es-EC',{hour:'2-digit',minute:'2-digit'});
 const grupos=[];for(const e of fl){const k=new Date(e.t).toDateString();let g=grupos[grupos.length-1];if(!g||g.k!==k)grupos.push(g={k,t:e.t,items:[]});g.items.push(e)}
 const cSel=regC&&ciclos[regC];const det=cSel&&cSel.excel&&(cSel.excel.lineas||[]).length;
 return `<section class="card glass"><h2>Registro de cambios</h2><p class="sub">Todo lo que se ha hecho en los ciclos (aprobaciones, plan, fumigado, fechas cambiadas…), por día, con la persona que lo hizo.</p>
 <div class="row wrap"><label class="sm">Ciclo<select id="regC"><option value="">Todos</option>${cics.map(id=>`<option value="${esc(id)}" ${id===regC?'selected':''}>Ciclo ${esc(ciclos[id].ciclo)} · ${esc(ciclos[id].anio)}</option>`).join('')}</select></label>
 <label class="sm">Usuario<select id="regU"><option value="">Todos</option>${usuarios.map(u=>`<option ${u===regU?'selected':''}>${esc(u)}</option>`).join('')}</select></label>
 <label class="sm">Período<select id="regD">${[[7,'Últimos 7 días'],[14,'Últimos 14 días'],[30,'Último mes'],[90,'Últimos 3 meses'],[0,'Todo']].map(([v,t])=>`<option value="${v}" ${+v===+regD?'selected':''}>${t}</option>`).join('')}</select></label></div>
 ${grupos.length?grupos.map(g=>`<h3 class="regDia">${esc(dia(g.t))} <small>${g.items.length} cambio(s)</small></h3><div class="scroll"><table class="tbl regT"><thead><tr><th>Hora</th><th class="l">Usuario</th><th>Ciclo</th><th class="l">Cambio</th></tr></thead><tbody>${g.items.map(e=>`<tr><td>${esc(hora(e.t))}</td><td class="l"><b>${esc(e.u||'Sistema')}</b></td><td>${esc(e.c.ciclo)}</td><td class="l wrap">${esc(e.txt)}</td></tr>`).join('')}</tbody></table></div>`).join(''):'<p class="sub">No hay cambios con esos filtros.</p>'}
 ${det?`<details class="regDet"><summary>Detalle técnico del plan interno · ciclo ${esc(cSel.ciclo)} (filas escritas, precios, colores)</summary><ul class="log">${cSel.excel.lineas.map(l=>`<li class="${/^ERROR|^AVISO/.test(l)?'bad':''}">${esc(l)}</li>`).join('')}</ul></details>`:regC?'':'<p class="sub">Elija un ciclo para ver también el detalle técnico de lo escrito en el plan interno.</p>'}</section>`}

function learn(c){let ch=false;for(const p of c.productos||[]){const k=norm(p.nombre);if(!k)continue;const n={ing:p.ing||'',cat:p.cat,plan:p.plan,sgtk:true,u:p.u};if(JSON.stringify(scfg.productos[k])!==JSON.stringify(n)){scfg.productos[k]=n;ch=true}}
 for(const pv of c.proveedores||[])if(pv&&!/^PROVEEDOR \d/.test(pv)&&!scfg.proveedores.some(x=>norm(x)===norm(pv))){scfg.proveedores.push(pv);ch=true}
 if(ch&&can('compras'))touchScfg()}

/* ================= lectura de la recomendación (sin servicios externos de IA) =================
   PDF con texto: se arma la tabla con las posiciones del texto. Excel: se lee la tabla tal cual.
   Foto o PDF escaneado: reconocimiento de texto (Tesseract) y se buscan las filas de cada hacienda. */
/* una o varias tablas (p. ej. un esquema por grupo de fincas): cada tabla empieza en una fila con HACIENDAS.
   Lo que una tabla no trae, esas fincas no lo llevan. */
function parseGrid(G0){const G=G0.map(r=>(r||[]).map(x=>typeof x==='string'?x.replace(/\s*\n\s*/g,' '):x));const N=norm;
 const esHdr=r=>(G0[r]||[]).some(x=>String(x??'').split('\n').some(l=>/^HACIENDAS?$/.test(N(l))));
 const hrs=[];for(let r=0;r<G.length;r++)if(esHdr(r))hrs.push(r);if(!hrs.length)return null;
 const B=hrs.map((hr,k)=>bloqueGrid(G0,G,hr,k?hrs[k-1]+1:0,k+1<hrs.length?hrs[k+1]:G.length));
 const hs=[];for(const b of B)for(const h of b.hs)if(!hs.some(x=>N(x.nombre)===N(h.nombre)))hs.push(h);
 const P=[];B.forEach((b,bi)=>b.prods.forEach((p,pi)=>{if(!N(p.nombre))p.nombre='PRODUCTO '+(bi+1)+'.'+(pi+1)+' (revisar)'}));for(const b of B)for(const p of b.prods){const k=N(p.nombre)||N(p.ing);const m=p.dron?'dron':'avion';let o=P.find(x=>x.k===k);
  if(!o){o={k,nombre:p.nombre,ing:p.ing,u:p.u,dosis:p.dosis,avion:false,dron:false,no:[],en:{avion:new Set(),dron:new Set()}};P.push(o)}
  o[m]=true;if(!o.ing&&p.ing)o.ing=p.ing;(p.no||[]).forEach(x=>o.no.push(x));b.hs.forEach(h=>o.en[m].add(h.nombre))}
 for(const o of P)for(const m of['avion','dron'])if(o[m])for(const h of hs){const area=m==='avion'?h.hasAvion:h.hasDron;if(area>0&&!o.en[m].has(h.nombre))o.no.push(h.nombre+'|'+m)}
 /* cada finca lleva en el dron lo mismo que en el avión: se decide por el avión (o por el dron si la finca solo tiene dron) */
 const hayDron=hs.some(h=>h.hasDron>0);
 for(const o of P){const no=new Set(o.no);const nuevo=[];for(const h of hs){const va=h.hasAvion>0?(o.avion&&!no.has(h.nombre+'|avion')):(o.dron&&!no.has(h.nombre+'|dron'));if(!va)nuevo.push(h.nombre+'|avion',h.nombre+'|dron')}
  o.avion=o.avion||o.dron;o.dron=hayDron&&(o.avion||o.dron);o.no=nuevo}
 /* un producto que no va en ninguna finca es un error de lectura: se quita */
 for(let j=P.length-1;j>=0;j--){const o=P[j];if(hs.length&&hs.every(h=>o.no.includes(h.nombre+'|avion')))P.splice(j,1)}
 const cnt={};hs.forEach(h=>{if(h.ciclo)cnt[h.ciclo]=(cnt[h.ciclo]||0)+1});
 return{ciclo:+Object.keys(cnt).sort((a,b)=>cnt[b]-cnt[a])[0]||0,haciendas:hs,productos:P.map(o=>{const x={nombre:o.nombre,ing:o.ing,u:o.u,dosis:o.dosis,avion:o.avion,dron:o.dron};const no=[...new Set(o.no)];if(no.length)x.no=no;return x})}}
function bloqueGrid(G0,G,hr,r0,rEnd){const N=norm;
 const titulo=l=>/ESQUEMA|RECOMENDACION|CUADRO|CONSOLIDADO|APLICACION/.test(N(l))||String(l).trim().length>28;
 const hl=i=>String((G0[hr]||[])[i]??'').split('\n').filter(l=>!titulo(l)).join(' ');
 const H=(G[hr]||[]).map((_,i)=>N(hl(i)));const ci=re=>H.findIndex(x=>re.test(x));
 const cH=ci(/^HACIENDAS?$|HACIENDAS?$/),cC=ci(/^CICLO$/),cT=ci(/^HASTOTAL$|^TOTALHAS$|^AREA$/),cD=ci(/^HASDRON$|DRON/),cA=ci(/^HASAVION$|AVION/),cF=ci(/^FECHA/),cQ=ci(/^FREC/);
 let startP=Math.max(cQ,cF,cA,cD,cT,cC,cH)+1;
 const esNum=t=>/^\(?\d+(?:[.,]\d+)?\)?$/.test(String(t).trim());const esU=n=>/^(LTS?|LITROS?|GLS?|GALONES?|KG|CC|L)$/.test(n);
 const UD=/^(LTS?|LITROS?|GLS?|GALONES?|KG|CC)\s*\(?\s*(\d+(?:[.,]\d+)?)\s*\)?$/i;
 /* foto con encabezados mal leídos: los productos empiezan en la primera columna con una dosis en la fila de HACIENDAS */
 {const iD=(G[hr]||[]).findIndex((x,i)=>i>cH&&esNum(x)&&num(String(x).replace(/[()]/g,''))<50&&i>Math.max(cC,cT,cD,cA,cQ,cH));const iF=(G[hr]||[]).findIndex((x,i)=>i>cH&&/^\d/.test(String(x).trim()));if(iD>0&&(startP<=cH+1||iD<startP))startP=iD;else if(startP<=cH+1&&iF>0)startP=iF}
 /* la fila de unidades y dosis puede estar debajo de HACIENDAS (filas sin nombre de finca antes de los datos) */
 const esNom=t=>/[A-ZÁÉÍÓÚÑ]{3}/i.test(String(t||''));
 let hb=hr;for(let r=hr+1;r<rEnd;r++){const row=G[r]||[];if(esNom(row[cH]))break;if(row.some(x=>String(x??'').trim()))hb=r}
 let drCol=Infinity;for(let r=Math.max(r0,hr-6);r<=hb;r++)(G0[r]||[]).forEach((x,i)=>{if(i>=startP&&String(x??'').split('\n').some(l=>/DRON|DRONE/.test(N(l)))&&i<drCol)drCol=i});
 const ingRe=/CONAZOL|STROBIN|MORPH|MANCOZEB|THALONIL|TALONIL|PYRIMETHANIL|FENPROPIDIN|FENPICOXAMID|AZUFRE|SULFUR|EXTRACTO|AMINO|OXAMYL|ABAMECTIN/;
 const kn=x=>!!scfg.productos[N(x)];
 const W=Math.max(...G.slice(hr,hb+1).map(r=>(r||[]).length));const prods=[];for(let i=startP;i<W;i++){
  /* de la fila de HACIENDAS hacia arriba: la unidad (LTS, KG), la dosis (el primer número, también «LTS (1,5)») y luego el nombre */
  let d=0,u='';const L=[];
  for(let r=hb;r>=Math.max(r0,hr-6);r--){if(r<hr&&(G[r]||[]).some(x=>/ESQUEMA|RECOMENDACION|CONSOLIDADO/.test(N(x))))break;const ls=String((G0[r]||[])[i]??'').split('\n').map(x=>x.trim()).filter(Boolean).reverse();let fin=false;
   for(const t of ls){const n=N(t);if(n==='Y')continue;const ud=t.match(UD);if(ud){u=u||N(ud[1]);if(!d)d=num(ud[2]);continue}const pd=t.match(/\(\s*(\d+(?:[.,]\d+)?)\s*\)/);if(pd&&t.length<14){const uu=N(t).match(/LTS?|KG|GLS?|CC/);if(uu)u=u||uu[0];else if(/TS|LT/.test(N(t)))u=u||'LTS';if(!d)d=num(pd[1]);continue}
    if(esU(n)){u=u||n;continue}if(esNum(t)){const v=num(t.replace(/[()]/g,''));if(!d&&v>0&&v<50)d=v;continue}
    if(/APLICACION|RECOMENDACION|VIESFRUT|FRUTESCA|ESQUEMA/.test(n)){fin=true;break}if(/^HACIENDAS?$/.test(n))continue;if(d||r<hb)L.unshift(t.toUpperCase())}if(fin)break}
  if(!d&&!u)continue;
  let nombre='',ing='';
  /* el nombre es lo de más abajo: se prueba juntando renglones (CYTO / MAGNES / IO → CYTO MAGNESIO) */
  for(let a=0;a<L.length&&!nombre;a++){const t=L.slice(a).join(' ');if(kn(t)){nombre=nombreDe(N(t));ing=L.slice(0,a).join(' ')}}
  if(!nombre){if(L.length<=1)nombre=L[0]||'';
   else if(ingRe.test(N(L[0]))){ing=L[0];nombre=L.slice(1).join(' ')}
   else if(ingRe.test(N(L[L.length-1]))){ing=L[L.length-1];nombre=L.slice(0,-1).join(' ')}
   else{nombre=L[L.length-1];ing=L.slice(0,-1).join(' ')}}
  const kp=scfg.productos[N(nombre)];if(kp)ing=kp.ing||'';
  u=/^G/.test(u)?'GLS':u==='KG'?'KG':u==='CC'?'CC':'LTS';
  prods.push({i,nombre,ing,u,dosis:d,L})}
 /* el grupo del dron empieza donde se repite un producto (o donde dice DRON) */
 const vistos=new Set();for(const x of prods){const k=N(x.nombre);if(!kn(x.nombre))continue;if(vistos.has(k)){drCol=Math.min(drCol,x.i);break}vistos.add(k)}
 const filas=[];for(let r=hb+1;r<rEnd;r++){const row=G[r]||[];const nm=String(row[cH]||'').trim();if(!nm)continue;if(/^(SUB)?TOTAL|^RESUMEN|^\d+ESQUEMA/.test(N(nm)))break;if(!esNom(nm))continue;filas.push(row)}
 const hs=[];for(const row of filas){const nm=String(row[cH]||'').trim();
  let fecha=cF>=0?toISO(row[cF]):'',hd=cD>=0?num(row[cD]):0,ht=cT>=0?num(row[cT]):0,ha=cA>=0&&String(row[cA]).trim()!==''?num(row[cA]):Math.max(0,ht-hd),ci=cC>=0?num(row[cC]):0,fq=cQ>=0?num(row[cQ]):0;
  if(!ht||!ci||Math.abs(ht-hd-ha)>0.05){/* en orden: ciclo, has total, has dron, has avión, fecha, frecuencia */
   const txt=row.slice(cH+1,startP).join(' ');const dm=txt.match(/(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})/);if(dm&&!fecha)fecha=toISO(dm[0]);
   const nums=(dm?txt.slice(0,dm.index)+' '+txt.slice(dm.index+dm[0].length):txt).match(/\d+(?:[.,]\d+)?/g)||[];const a=nums.map(num);
   if(a.length>=4){ci=a[0];ht=a[1];hd=a[2];ha=a[3];fq=a[4]||fq}else if(a.length===3){ci=a[0];ht=a[1];ha=a[2];hd=Math.max(0,ht-ha)}}
  if(ht&&ha&&Math.abs(ht-hd-ha)>0.05)hd=+(ht-ha).toFixed(2);if(!ht)ht=hd+ha;
  /* áreas predeterminadas de Ajustes: siempre en una foto, y si lo leído no cuadra */
  const dh=matchHac(nm);if(dh&&num(dh.ha)&&(parseGrid.foto||!ht||Math.abs(ht-hd-ha)>0.05)){ht=num(dh.ha);hd=num(dh.dr);ha=+(ht-hd).toFixed(2)}
  hs.push({nombre:nm,ciclo:ci||'',hasTotal:ht,hasDron:hd,hasAvion:ha,fecha,frec:fq||''})}
 /* avión y dron llevan los mismos productos: si la tabla tiene dron y un número par de productos, la mitad derecha es el dron */
 {const tieneDron=hs.some(h=>h.hasDron>0);if(tieneDron&&prods.length>=2&&prods.length%2===0){const mid=prods[prods.length/2].i;
  /* comprobación: a la derecha solo hay cantidades en fincas con dron */
  const soloDron=filas.every((row,j)=>hs[j].hasDron>0||prods.filter(x=>x.i>=mid).every(x=>!num(row[x.i])));if(soloDron)drCol=mid}}
 prods.forEach(x=>x.dron=x.i>=drCol);
 filas.forEach((row,j)=>{const h=hs[j];if(!prods.some(x=>num(row[x.i])))return;for(const x of prods){const area=x.dron?h.hasDron:h.hasAvion;if(area>0&&!num(row[x.i]))(x.no=x.no||[]).push(h.nombre+'|'+(x.dron?'dron':'avion'))}});
 /* dosis confirmada con las cantidades (cantidad ÷ hectáreas) */
 for(const x of prods){const rs=[];filas.forEach((row,j)=>{const h=hs[j];const area=x.dron?h.hasDron:h.hasAvion;const q=num(row[x.i]);if(area>0&&q>0)rs.push(q/area)});
  const m=median(rs);if(m>0&&(!x.dosis||Math.abs(m-x.dosis)/m>0.15))x.dosis=+m.toFixed(3)}
 for(let j=prods.length-1;j>=0;j--)if(!prods[j].dosis)prods.splice(j,1);
 /* nombre mal leído (foto): el producto conocido más parecido, probando los renglones del encabezado juntos y por separado */
 const KS=Object.keys(scfg.productos);
 const basura=t=>{const n=N(t);return !n||n.length<3||['APLICACION','AVION','DRON','CHLOROTHALONIL','EXTRACTOALGAS','SILICIO','CALCIO','BIOEST','POTASIO','MAGNESIO','ZINC','BORO'].some(k=>lev(n,k)/Math.max(n.length,k.length)<0.3)};
 const cerca=x=>{if(kn(x.nombre))return x.nombre;const C=new Set([x.nombre]);const L=(x.L||[]).join(' ').split(/[\s/]+/).filter(Boolean);for(let a=0;a<L.length;a++)for(let b=a+1;b<=Math.min(L.length,a+3);b++)C.add(L.slice(a,b).join(''));
  let best=null,bd=1;for(const t of C){const n=N(t);if(n.length<3)continue;for(const k of KS){const d=lev(n,k)/Math.max(k.length,n.length);if(d<bd){bd=d;best=k}}}return best&&bd<=0.34?nombreDe(best):basura(x.nombre)?'':x.nombre};
 prods.forEach(x=>{x.nombre=cerca(x);const kp=scfg.productos[N(x.nombre)];if(kp&&!x.ing)x.ing=kp.ing||''});
 /* columnas sin nombre: los productos que nombra el título del esquema (p. ej. «DACAPO + CROP PLUS + LÍNEA CYTO») y que no salieron en otra columna */
 {const tt=N(G.slice(r0,hr).map(r=>(r||[]).join(' ')).join(' '));const usados=new Set(prods.map(x=>N(x.nombre)).filter(k=>scfg.productos[k]));
  const todos=KS.filter(k=>k.length>=4&&tt.includes(k)).sort((a,b)=>tt.indexOf(a)-tt.indexOf(b)).filter((k,i,A)=>!A.some(o=>o!==k&&o.includes(k)&&tt.indexOf(o)<=tt.indexOf(k)));
  for(const half of[prods.filter(x=>!x.dron),prods.filter(x=>x.dron)]){
   /* el título nombra todos los productos de la tabla, en orden */
   if(todos.length===half.length&&half.every((x,j)=>!kn(x.nombre)||N(x.nombre)===todos[j])){half.forEach((x,j)=>{if(!kn(x.nombre))x.nombre=nombreDe(todos[j])});continue}
   const libres=todos.filter(k=>!half.some(x=>N(x.nombre)===k));const vac=half.filter(x=>!N(x.nombre)),sin=half.filter(x=>!kn(x.nombre));
   if(vac.length&&vac.length===libres.length)vac.forEach((x,j)=>{x.nombre=nombreDe(libres[j])});else if(sin.length&&sin.length===libres.length)sin.forEach((x,j)=>{x.nombre=nombreDe(libres[j])})}}
 /* el grupo del dron suele repetir los productos del avión en el mismo orden */
 {const av=prods.filter(x=>!x.dron),dr=prods.filter(x=>x.dron);if(av.length===dr.length)dr.forEach((x,j)=>{const y=av[j];
  if(!kn(x.nombre)&&kn(y.nombre)){x.nombre=y.nombre;x.ing=x.ing||y.ing}else if(kn(x.nombre)&&!kn(y.nombre)){y.nombre=x.nombre;y.ing=y.ing||x.ing}
  else if(kn(x.nombre)&&kn(y.nombre)&&N(x.nombre)!==N(y.nombre)){const a=N(x.nombre),b=N(y.nombre);if(a.startsWith(b))y.nombre=x.nombre;else if(b.startsWith(a))x.nombre=y.nombre}
  if(N(x.nombre)===N(y.nombre)&&x.u!==y.u&&scfg.productos[N(x.nombre)])x.u=y.u=scfg.productos[N(x.nombre)].u||x.u})}
 return{hs,prods}}
function toISO(v){if(v==null||v==='')return '';if(typeof v==='number'&&v>20000){const d=new Date(Math.round((v-25569)*864e5));return d.getUTCFullYear()+'-'+pad(d.getUTCMonth()+1)+'-'+pad(d.getUTCDate())}
 const s=String(v).trim();let m=s.match(/(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})/);if(m){let y=+m[3];if(y<100)y+=2000;return y+'-'+pad(+m[2])+'-'+pad(+m[1])}m=s.match(/(\d{4})-(\d{2})-(\d{2})/);return m?m[0]:''}
async function gridXlsx(file){await loadJs(LIB.xlsx);const wb=XLSX.read(await file.arrayBuffer(),{cellDates:false});const dos=dosHojas(wb);if(dos)return dos;for(const n of wb.SheetNames){const G=XLSX.utils.sheet_to_json(wb.Sheets[n],{header:1,raw:true,defval:''});const r=parseGrid(G);if(r&&r.haciendas.length)return r}return null}
/* Excel con una hoja «Productos» (nombre, ingrediente, dosis, unidad, avión, dron, tipo) y otra «Haciendas» */
function dosHojas(wb){const hp=wb.SheetNames.find(n=>/PRODUCT/.test(norm(n))),hh=wb.SheetNames.find(n=>/HACIENDA|FINCA/.test(norm(n)));if(!hp||!hh)return null;
 const T=n=>XLSX.utils.sheet_to_json(wb.Sheets[n],{header:1,raw:true,defval:''});const tp=T(hp),th=T(hh);const ix=(row,re)=>row.map(x=>norm(x)).findIndex(x=>re.test(x));
 const si=v=>/^(SI|S|X|1|TRUE|VERDADERO)$/.test(norm(v));const P0=tp[0]||[],H0=th[0]||[];
 const cN=ix(P0,/NOMBRE|PRODUCTO/),cI=ix(P0,/INGRED/),cDs=ix(P0,/DOSIS/),cU=ix(P0,/UNIDAD/),cAv=ix(P0,/AVION/),cDr=ix(P0,/DRON/),cTi=ix(P0,/TIPO/);
 const tipo=v=>{const n=norm(v);return /NEMA/.test(n)?'nematicida':/FUNG/.test(n)?'fungicida':/BIOEST/.test(n)?'bioestimulante':/MICRO/.test(n)?'micro':/ACEITE|OIL/.test(n)?'aceite':/EMULS|COADY|ADHER/.test(n)?'emulsificante':/FOLIAR|NUTRI/.test(n)?'foliar':''};
 const P=tp.slice(1).filter(r=>String(r[cN]||'').trim()).map(r=>({nombre:String(r[cN]).trim().toUpperCase(),ing:cI>=0?String(r[cI]||'').trim().toUpperCase():'',dosis:num(r[cDs]),u:cU>=0?String(r[cU]||'LTS').toUpperCase():'LTS',avion:cAv<0||si(r[cAv]),dron:cDr>=0&&si(r[cDr]),cat:cTi>=0?tipo(r[cTi]):''}));
 const hN=ix(H0,/HACIENDA|FINCA/),hC=ix(H0,/CICLO/),hT=ix(H0,/TOTAL/),hD=ix(H0,/DRON/),hA=ix(H0,/AVION/),hF=ix(H0,/FECHA/),hQ=ix(H0,/FREC/);
 const hs=th.slice(1).filter(r=>String(r[hN]||'').trim()&&!/^TOTAL/.test(norm(r[hN]))).map(r=>{const d=num(r[hD]),a=num(r[hA]);return{nombre:String(r[hN]).trim(),ciclo:num(r[hC])||'',hasDron:d,hasAvion:a,hasTotal:num(r[hT])||d+a,fecha:toISO(r[hF]),frec:num(r[hQ])||''}});
 /* columnas extra en Haciendas con el nombre de un producto: vacío o NO = ese producto no va en esa finca */
 H0.forEach((t,ci)=>{const pr=P.find(x=>norm(x.nombre)===norm(t));if(!pr)return;th.slice(1).forEach(r=>{const nm=String(r[hN]||'').trim();if(!nm||/^TOTAL/.test(norm(nm)))return;const v=r[ci];if(v===''||/^(NO|N|0)$/.test(norm(v))){for(const m of['avion','dron'])(pr.no=pr.no||[]).push(nm+'|'+m)}})});
 const cnt={};hs.forEach(h=>{if(h.ciclo)cnt[h.ciclo]=(cnt[h.ciclo]||0)+1});return{ciclo:+Object.keys(cnt).sort((a,b)=>cnt[b]-cnt[a])[0]||0,haciendas:hs,productos:P}}
async function pdfDoc(file){await loadJs(LIB.pdf);pdfjsLib.GlobalWorkerOptions.workerSrc=LIB.pdfw;return pdfjsLib.getDocument({data:await file.arrayBuffer()}).promise}
/* arma filas y columnas con la posición del texto (sirve para el PDF y para la foto) */
function gridItems(it,tolY,gapX){if(it.length<20)return null;
 /* un solo texto con varias celdas («LTS (1,5) LTS (0,7) …» o «129,0 60,2 …»): se parte en pedazos según su posición */
 it=it.flatMap(i=>{const re=/(?:LTS?|KG|GLS?|CC)\s*\(\s*\d+(?:[.,]\d+)?\s*\)|\(?\d+(?:[.,]\d+)?\)?/gi;const m=[...String(i.s).matchAll(re)];
  if(m.length<2||m.map(x=>x[0]).join('').replace(/\s/g,'').length<String(i.s).replace(/\s/g,'').length*0.9)return[i];const L=String(i.s).length||1;
  return m.map(x=>({s:x[0].trim(),x:i.x+i.w*x.index/L,y:i.y,w:i.w*x[0].length/L,h:i.h}))});
 /* filas: los textos a menos de 1,25 renglones se juntan (una celda con dos o tres renglones queda en una sola fila) */
 const lh=median(it.map(i=>i.h||0))||tolY*2;const salto=lh*1.25;
 it.sort((a,b)=>b.y-a.y||a.x-b.x);const rows=[];let cur=null,ly=null;for(const i of it){if(!cur||ly-i.y>salto){cur={y:i.y,it:[]};rows.push(cur)}cur.it.push(i);ly=i.y}
 rows.forEach(r=>{const L=[];for(const i of r.it){const l=L.find(l=>Math.abs(l.y-i.y)<tolY);if(l)l.it.push(i);else L.push({y:i.y,it:[i]})}
  const out=[];L.sort((a,b)=>b.y-a.y).forEach((l,li)=>{l.it.sort((a,b)=>a.x-b.x);const m=[];for(const i of l.it){const z=m[m.length-1];if(z&&i.x-(z.x+z.w)<gapX&&(!/\d|\)$/.test(i.s)||(/[A-Z]{3}/i.test(z.s)&&!/\d/.test(z.s)&&/^\d(-\d)?$/.test(i.s)))&&!/\d|\)$/.test(z.s)&&!/^(LTS?|GLS?|KG)\b/i.test(i.s)&&!/^(LTS?|GLS?|KG)\b/i.test(z.s)){z.s+=' '+i.s;z.w=i.x+i.w-z.x}else m.push(Object.assign({},i,{li}))}out.push(...m)});
  r.it=out;r.y=Math.max(...out.map(i=>i.y))});
 const esH=r=>r.it.some(i=>/^HACIENDAS?$/.test(norm(i.s)));const hrs=rows.map((r,k)=>esH(r)?k:-1).filter(k=>k>=0);if(!hrs.length)return null;
 const fin=t=>/^(SUB)?TOTAL|^RESUMEN/.test(norm(t));
 const G=[];let desde=0;
 hrs.forEach((hr,k)=>{const hasta=k+1<hrs.length?hrs[k+1]:rows.length;let fd=hasta;for(let r=hr+1;r<hasta;r++){const f=rows[r].it.slice().sort((a,b)=>a.x-b.x)[0];if(f&&fin(f.s)){fd=r+1;break}}
  /* columnas de esta tabla: tramos que ocupan los datos (y la fila de HACIENDAS para las de la izquierda) */
  const sp=[];for(let r=hr+1;r<fd;r++){const f=rows[r].it.slice().sort((a,b)=>a.x-b.x)[0];if(f&&fin(f.s))continue;for(const i of rows[r].it)sp.push([i.x,i.x+i.w])}
  sp.sort((a,b)=>a[0]-b[0]);const cs=[];for(const s of sp){const c=cs[cs.length-1];if(c&&s[0]<=c[1]-Math.min(lh*0.3,(c[1]-c[0])*0.2))c[1]=Math.max(c[1],s[1]);else cs.push(s.slice())}
  const cols=cs.map(c=>(c[0]+c[1])/2);
  const fila=r=>{const row=Array(cols.length).fill('');const lis=Array(cols.length).fill(-1);for(const i of r.it){const cx=i.x+i.w/2;let b=cs.findIndex(c=>cx>=c[0]&&cx<=c[1]);if(b<0){let bd=1e9;cols.forEach((x,q)=>{const d=Math.abs(x-cx);if(d<bd){bd=d;b=q}})}row[b]=row[b]?row[b]+(lis[b]===i.li?' ':'\n')+i.s:i.s;lis[b]=i.li}return row};
  for(let r=desde;r<fd;r++)G.push(fila(rows[r]));desde=fd});
 return parseGrid(G)}
async function gridPdf(pdf){const pg=await pdf.getPage(1);const tc=await pg.getTextContent();
 const it=tc.items.filter(i=>i.str&&i.str.trim()).map(i=>({s:i.str.trim(),x:i.transform[4],y:i.transform[5],w:i.width,h:Math.abs(i.transform[3])||i.height||0}));
 const lh=median(it.map(i=>i.h))||8;return gridItems(it,lh*0.4,lh*0.12)}
function lev(a,b){const m=a.length,n=b.length;if(!m)return n;if(!n)return m;let v=Array.from({length:n+1},(_,j)=>j);for(let i=1;i<=m;i++){let pr=v[0];v[0]=i;for(let j=1;j<=n;j++){const t=v[j];v[j]=Math.min(v[j]+1,v[j-1]+1,pr+(a[i-1]===b[j-1]?0:1));pr=t}}return v[n]}
/* nombre legible de un producto del catálogo (CROPPLUS → CROP PLUS si se vio así antes) */
const nombreDe=k=>{const p=scfg.productos[k]||{};return p.nombre||String(p.plan||k).toUpperCase()};
const median=a=>{const b=a.filter(x=>x>0).sort((x,y)=>x-y);return b.length?b[b.length>>1]:0};
/* foto o PDF escaneado: blanco y negro (el texto oscuro; los fondos de colores se van) y se borran las rayas de la tabla */
function limpiarTabla(src){const s=Math.min(3,Math.max(1,3000/src.width));const cv=document.createElement('canvas');cv.width=Math.round(src.width*s);cv.height=Math.round(src.height*s);const x=cv.getContext('2d');x.imageSmoothingQuality='high';x.drawImage(src,0,0,cv.width,cv.height);
 const W=cv.width,H=cv.height,im=x.getImageData(0,0,W,H),d=im.data,ink=new Uint8Array(W*H),er=new Uint8Array(W*H);
 /* texto oscuro sobre fondo claro o de color; y texto blanco sobre fondo oscuro (encabezados azules) */
 const lum=new Float32Array(W*H);for(let i=0,p=0;p<W*H;p++,i+=4)lum[p]=0.3*d[i]+0.59*d[i+1]+0.11*d[i+2];
 const S=new Float64Array((W+1)*(H+1));for(let y=0;y<H;y++){let row=0;for(let xx=0;xx<W;xx++){row+=lum[y*W+xx];S[(y+1)*(W+1)+xx+1]=S[y*(W+1)+xx+1]+row}}
 const R=Math.max(16,Math.round(W/60));
 for(let y=0,p=0;y<H;y++)for(let xx=0;xx<W;xx++,p++){const x0=Math.max(0,xx-R),x1=Math.min(W,xx+R+1),y0=Math.max(0,y-R),y1=Math.min(H,y+R+1);
  const m=(S[y1*(W+1)+x1]-S[y0*(W+1)+x1]-S[y1*(W+1)+x0]+S[y0*(W+1)+x0])/((x1-x0)*(y1-y0));const i=p*4;
  ink[p]=m<145?(lum[p]>Math.max(m+45,150)?1:0):(Math.max(d[i],d[i+1],d[i+2])<120||lum[p]<m-70?1:0)}
 const lim=Math.round(Math.min(W,H)*0.06);
 for(let y=0;y<H;y++){let run=0;for(let xx=0;xx<=W;xx++){if(xx<W&&ink[y*W+xx])run++;else{if(run>=lim)for(let k=xx-run;k<xx;k++)er[y*W+k]=1;run=0}}}
 for(let xx=0;xx<W;xx++){let run=0;for(let y=0;y<=H;y++){if(y<H&&ink[y*W+xx])run++;else{if(run>=lim)for(let k=y-run;k<y;k++)er[k*W+xx]=1;run=0}}}
 for(let p=0,i=0;p<W*H;p++,i+=4){const v=ink[p]&&!er[p]?0:255;d[i]=d[i+1]=d[i+2]=v;d[i+3]=255}x.putImageData(im,0,0);return cv}
async function imgDe(file,tabla){const fin=cv=>tabla?limpiarTabla(cv):cv;if(file.type==='application/pdf'||/\.pdf$/i.test(file.name)){const pdf=await pdfDoc(file);const pg=await pdf.getPage(1);const vp=pg.getViewport({scale:3});const cv=document.createElement('canvas');cv.width=vp.width;cv.height=vp.height;await pg.render({canvasContext:cv.getContext('2d'),viewport:vp}).promise;return fin(cv)}
 const bmp=await createImageBitmap(file);if(tabla)return limpiarTabla(bmp);const s=Math.min(3,Math.max(1,2600/bmp.width));const cv=document.createElement('canvas');cv.width=bmp.width*s;cv.height=bmp.height*s;const x=cv.getContext('2d');x.filter='grayscale(1) contrast(1.4)';x.drawImage(bmp,0,0,cv.width,cv.height);return cv}
async function leerFoto(cv,onP,psm){await loadJs(LIB.ocr);const w=await Tesseract.createWorker('spa',1,{logger:m=>{if(m.status==='recognizing text'&&onP)onP(m.progress)}});await w.setParameters({tessedit_pageseg_mode:psm||'6',preserve_interword_spaces:'1'});
 const{data}=await w.recognize(cv,{},{text:true,blocks:true});await w.terminate();
 let words=data.words;if(!words||!words.length){words=[];for(const b of data.blocks||[])for(const p of b.paragraphs||[])for(const l of p.lines||[])for(const x of l.words||[])words.push(x)}
 leerFoto.words=(words||[]).filter(x=>x.text&&x.text.trim()&&(x.confidence==null||x.confidence>20)).map(x=>({s:x.text.replace(/[|\[\]{}—_]/g,'').trim(),x:x.bbox.x0,y:-x.bbox.y0,w:x.bbox.x1-x.bbox.x0,h:x.bbox.y1-x.bbox.y0})).filter(x=>x.s&&/[A-Za-z0-9]/.test(x.s));
 return data.text||''}
function parseOcr(text){const lines=text.split(/\n+/).map(l=>l.trim()).filter(Boolean);const hs=[];let doses=[],names=[];
 const known=Object.keys(scfg.productos);
 for(const l of lines){const n=norm(l);
  if(/HACIENDA/.test(n)&&/FREC|FECHA/.test(n)){const after=l.split(/FREC\w*/i).pop();doses=(after.match(/\d+[.,]?\d*/g)||[]).map(num).filter(x=>x>0&&x<20);continue}
  const found=known.filter(k=>n.includes(k));if(found.length>=2&&!hacDef(l)){names=[];for(const t of l.toUpperCase().split(/[^A-Z0-9ÁÉÍÓÚÑ]+/)){const kk=norm(t);if(known.includes(kk))names.push(kk)}continue}
  const d=hacDef(l);const dm=l.match(/(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})/);
  if(d&&dm&&!/TOTAL/.test(n)){const pre=l.slice(0,dm.index).replace(/^[^\d]*?(\d)/,(m,a)=>m);const nums=(l.slice(0,dm.index).match(/\d+(?:[.,]\d+)?/g)||[]).map(num);
   const post=(l.slice(dm.index+dm[0].length).match(/\d+(?:[.,]\d+)?/g)||[]).map(num);const nn=d.n.match(/\d+/);let a=nums;if(nn&&a[0]===+nn[0])a=a.slice(1);
   const[ciclo,tot,dr,av]=a.length>=4?a:[a[0],a[1],0,a[1]];hs.push({nombre:d.n,ciclo:ciclo||'',hasTotal:tot||0,hasDron:dr||0,hasAvion:av||Math.max(0,(tot||0)-(dr||0)),fecha:toISO(dm[0]),frec:post[0]||''})}}
 const P=[];names.forEach((k,i)=>{const dz=doses[i]||0;const o=P.find(x=>norm(x.nombre)===k);const pd=scfg.productos[k]||{};if(o){o.dron=true}else P.push({nombre:k==='BASFOLIARKELP'?'BASFOLIAR KELP':k,ing:pd.ing||'',u:pd.u||'LTS',dosis:dz,avion:true,dron:false})});
 const cnt={};hs.forEach(h=>{if(h.ciclo)cnt[h.ciclo]=(cnt[h.ciclo]||0)+1});return{ciclo:+Object.keys(cnt).sort((a,b)=>cnt[b]-cnt[a])[0]||0,haciendas:hs,productos:P}}
async function leerRecomendacion(file){busy='Leyendo la recomendación…';render();let r=null,how='';
 try{if(/\.(xlsx|xls|csv)$/i.test(file.name)){r=await gridXlsx(file);how='Excel'}
  else if(file.type==='application/pdf'||/\.pdf$/i.test(file.name)){const pdf=await pdfDoc(file);r=await gridPdf(pdf);how='PDF'}
  if(!r||!r.haciendas.length){busy='Reconociendo el texto de la imagen… (unos segundos)';render();const cv=await imgDe(file,true);const t=await leerFoto(cv,p=>{busy=`Reconociendo el texto de la imagen… ${Math.round(p*100)}%`;const b=document.querySelector('.busy');if(b)b.lastChild.textContent=busy},'11');const W=leerFoto.words||[];const hh=median(W.map(x=>x.h))||20;parseGrid.foto=true;let g=null;try{g=gridItems(W,hh*0.6,hh*0.9)}finally{parseGrid.foto=false}const o=parseOcr(t);r=g&&g.haciendas.length&&g.productos.length>=(o.productos||[]).length?g:o;if(r)r.foto=true;how='foto'}
  busy='';if(!r||!r.haciendas.length){render();return toast('No se reconoció la tabla. Revise la foto o llene a mano.',true)}
  await aplicarLectura(r);toast(`Leído desde ${how}: ${r.haciendas.length} haciendas, ${r.productos.length} productos. Revise los números.`)}
 catch(e){busy='';render();toast('No se pudo leer: '+e.message,true)}}
async function aplicarLectura(r){let c=cur();if(!c||!editable(c))c=blankCiclo();
 /* las áreas de cada finca son las predeterminadas de Ajustes; si la recomendación trae otras (PDF o Excel) se usan esas */
 const cambios=[];
 const H=r.haciendas.map(x=>{const d=matchHac(x.nombre);let t=num(x.hasTotal),dr=num(x.hasDron),av=num(x.hasAvion)||Math.max(0,t-dr);
  if(d&&num(d.ha)){const ok=t>0&&Math.abs(t-dr-av)<0.05;if(r.foto||!ok){t=num(d.ha);dr=num(d.dr);av=+(t-dr).toFixed(2)}else if(Math.abs(t-num(d.ha))>0.05||Math.abs(dr-num(d.dr))>0.05)cambios.push(d.n)}
  return{id:uid(),nombre:d?d.n:String(x.nombre).toUpperCase(),ciclo:x.ciclo||'',hasTotal:t,hasDron:dr,hasAvion:av,fecha:x.fecha||'',frec:x.frec||''}});
 if(cambios.length)setTimeout(()=>toast('Áreas distintas a las predeterminadas en: '+cambios.join(', ')+'. Revise o cámbielas en Ajustes.'),1500);
 for(const h of scfg.haciendas)if(!H.some(x=>x.nombre===h.n))H.push({id:uid(),nombre:h.n,ciclo:'',hasTotal:0,hasDron:0,hasAvion:0,fecha:'',frec:''});
 const P=r.productos.length?r.productos.map(x=>{let nm=String(x.nombre||'').toUpperCase().trim();const d=prodDef(nm,x.ing);if(!nm&&d.nombre)nm=d.nombre;const ing=String(x.ing||d.ing||'').toUpperCase();
  const no=[...new Set((x.no||[]).map(k=>{const[hn,m]=k.split('|');const hd=matchHac(hn);return (hd?hd.n:String(hn).toUpperCase())+'|'+m}))];
  const o={id:uid(),nombre:nm,ing,u:x.u||d.u||'LTS',dosis:num(x.dosis),avion:x.avion!==false,dron:!!x.dron,cat:x.cat||d.cat,plan:d.plan,sgtk:d.sgtk};if(x.cat)o.catMan=true;if(no.length)o.no=no;return o}):c.productos;
 const fs=H.map(h=>h.fecha).filter(Boolean).sort();const fecha=fs[0]||c.fecha;const anio=fs[0]?+fs[0].slice(0,4):c.anio;const ciclo=r.ciclo||c.ciclo;
 if(ciclos[c.id]===c){Object.assign(c,{haciendas:H,productos:P,fecha});if((anio!==c.anio||ciclo!==c.ciclo)&&!(await cambiarId(c,anio,ciclo)))return}
 else{const id=anio+'-'+pad(ciclo);const ex=ciclos[id];
  if(ex&&!ex.borrado){if(!editable(ex))return toast(`El ciclo ${ciclo} de ${anio} ya está aprobado: reábralo para cambiarlo.`,true);c=ex}
  else Object.assign(c,{anio,ciclo,id});Object.assign(c,{haciendas:H,productos:P,fecha});delete c.borrado}
 log(c,'Recomendación cargada');learn(c);await saveC(c);curId=c.id;location.hash='recomendacion';render()}

/* ---- leer proforma: Excel, PDF, imagen o foto. Reconoce el proveedor y el precio unitario de cada producto ---- */
async function textoDe(file){let text='';
 if(/\.txt$/i.test(file.name))return await file.text();
 if(/\.(xlsx|xls|csv)$/i.test(file.name)){await loadJs(LIB.xlsx);const wb=XLSX.read(await file.arrayBuffer());return wb.SheetNames.map(n=>XLSX.utils.sheet_to_csv(wb.Sheets[n],{FS:' '})).join('\n')}
 if(file.type==='application/pdf'||/\.pdf$/i.test(file.name)){const pdf=await pdfDoc(file);for(let n=1;n<=Math.min(pdf.numPages,3);n++){const pg=await pdf.getPage(n);const tc=await pg.getTextContent();text+=tc.items.map(x=>x.str+(x.hasEOL?'\n':' ')).join('')+'\n'}}
 if(text.replace(/\s/g,'').length<40)text=await leerFoto(await imgDe(file));return text}
const toN=x=>/^\d{1,3}(,\d{3})+(\.\d+)?$/.test(x)?+x.replace(/,/g,''):/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(x)?+x.replace(/\./g,'').replace(',','.'):+x.replace(',','.');
const numsDe=l=>(l.match(/\d[\d.,]*\d|\d/g)||[]).map(toN).filter(v=>v>0&&v<1e6);
function precioUnit(nums,qty){const okP=v=>v>=.3&&v<5000;
 for(let i=0;i<nums.length;i++)for(let j=i+1;j<nums.length;j++){const t=nums[i]*nums[j];if(!(t>0))continue;if(!nums.some((b,k)=>k>j&&Math.abs(b-t)/t<.012))continue;
  const near=v=>qty&&Math.abs(v-qty)/qty<.3;let u=near(nums[i])?nums[j]:near(nums[j])?nums[i]:nums[j];if(okP(u))return u}
 const ok=nums.filter(okP);const dec=ok.filter(v=>v%1);return dec.length?dec[dec.length-1]:ok.length?ok[ok.length-1]:0}
function provDe(text,c){const T=norm(text);const cand=[...new Set([...(c.proveedores||[]),...scfg.proveedores])];let best=null,bi=1e9;
 for(const pv of cand){for(const k of [norm(pv),norm(pv).slice(0,6)]){if(k.length<4)continue;const i=T.indexOf(k);if(i>=0&&i<bi){bi=i;best=pv}}}return best}
/* proformas que el ayudante de la computadora bajó del correo a /sigatoka/proformas */
async function buscarBuzon(c){busy='Buscando proformas del correo…';render();let ix=[];
 try{ix=await (await dbxDown('/sigatoka/proformas/indice.json')).json()}catch(e){busy='';render();return toast(e.status===409?'Todavía no llegan proformas del correo (el ayudante de la computadora las baja cada 15 minutos).':'No se pudo revisar: '+e.message,true)}
 busy='';render();const desde=c.pedido||(c.fecha?new Date(new Date(c.fecha)-21*864e5).toISOString().slice(0,10):'');const ya=c.profLeidas||[];
 const L=ix.filter(x=>x.fecha>=desde).reverse();if(!L.length)return toast('No hay proformas nuevas en el correo desde el pedido.',true);
 if(!(await ask(`<h3>Proformas del correo</h3><p class="sub">Marque las que quiere leer. Las ya leídas están desmarcadas.</p><div class="fumlist">${L.map((x,j)=>`<label class="fum"><input type="checkbox" data-bz="${j}" ${ya.includes(x.path)?'':'checked'}> <b>${esc(x.prov||x.de)}</b> · ${esc(x.nombre)} <small>${esc(x.fecha.replace('T',' '))} · ${esc(x.asunto)}</small></label>`).join('')}</div>`,'Leer')))return;
 const sel=[...document.querySelectorAll('[data-bz]')].filter(x=>x.checked).map(x=>L[+x.dataset.bz]);
 for(const x of sel){try{busy='Bajando '+x.nombre+'…';render();const b=await (await dbxDown(x.path)).blob();busy='';
   await leerProforma(new File([b],x.nombre,{type:b.type}),-1,x.prov||'');const cc=cur();cc.profLeidas=[...new Set([...(cc.profLeidas||[]),x.path])];await saveC(cc)}
  catch(e){busy='';render();toast('No se pudo leer '+x.nombre+': '+e.message,true)}}}
async function leerProforma(file,i,pvHint){const c=cur();if(!c)return;busy='Leyendo la proforma…';render();
 try{const text=await textoDe(file);let pv=i>=0?c.proveedores[i]:(pvHint||provDe(text,c));busy='';render();
  if(!pv){const op=[...new Set([...(c.proveedores||[]),...scfg.proveedores])];
   if(!(await ask(`<h3>¿De qué proveedor es la proforma?</h3><p class="sub">No se encontró el nombre en el documento.</p><label>Proveedor<input id="pfPv" list="pfL" autocapitalize="characters"><datalist id="pfL">${op.map(x=>`<option value="${esc(x)}">`).join('')}</datalist></label>`,'Continuar')))return;
   pv=(($('#pfPv')||{}).value||'').trim().toUpperCase();if(!pv)return}
  if(!c.proveedores.includes(pv)){const libre=c.proveedores.findIndex(x=>!c.productos.some(p=>num((c.precios[p.id]||{})[x])));if(libre>=0)renameProv(c,libre,pv);else c.proveedores.push(pv)}
  const lines=text.split(/\n/).map(x=>x.trim()).filter(Boolean);const L=lines.map(norm);let n=0;const leidos=[];
  for(const p of c.productos){if(esAceite(p))continue;const w=String(p.nombre||'').split(/\s+/).map(norm).filter(x=>x.length>=4);
   const keys=[norm(p.nombre),w[0],norm(p.plan)].filter(x=>x&&x.length>=4);let li=L.findIndex(x=>keys.some(k=>x.includes(k)));
   if(li<0&&norm(p.ing).length>5)li=L.findIndex(x=>x.includes(norm(p.ing)));if(li<0)continue;
   let nums=numsDe(lines[li]);if(nums.filter(v=>v>=.3).length<2){const k=lines.slice(li+1,li+5).findIndex(x=>/PRECIO|\$|P\.?\s?UNIT/i.test(x));if(k>=0)nums=nums.concat(numsDe(lines[li+1+k]));else if(lines[li+1])nums=nums.concat(numsDe(lines[li+1]))}
   const pr=precioUnit(nums,calc(c).tot[p.id].all);if(pr){(c.precios[p.id]=c.precios[p.id]||{})[pv]=+pr.toFixed(4);n++;leidos.push(`${p.nombre}: ${usd(pr)}`)}}
  log(c,`Proforma de ${pv} leída (${n} precio${n===1?'':'s'})`);await saveC(c);render();
  if(n)await ask(`<h3>Proforma de ${esc(pv)}</h3><p>${leidos.map(esc).join('<br>')}</p><p class="sub">Revise los precios en la tabla: se pueden corregir a mano.</p>`,'Listo');
  else toast(`No se encontraron los productos en la proforma de ${pv}. Escriba los precios.`,true)}
 catch(e){busy='';render();toast('No se pudo leer: '+e.message,true)}}
function renameProv(c,i,nv){const old=c.proveedores[i];if(!nv||nv===old)return;c.proveedores[i]=nv;for(const pid in c.precios||{}){const o=c.precios[pid];if(old in o){o[nv]=o[old];delete o[old]}}for(const m of['ganador','sugerido'])for(const pid in c[m]||{})if(c[m][pid]===old)c[m][pid]=nv}

/* ================= llenar los Excel en Dropbox =================
   Se modifica el archivo por dentro (solo las celdas del ciclo); formatos, fórmulas, tablas dinámicas y
   segmentadores quedan intactos. Excel recalcula todo al abrirlo. Se sube solo si nadie cambió el archivo mientras tanto. */
const colN=s=>{let n=0;for(const ch of s)n=n*26+ch.charCodeAt(0)-64;return n};
const colL=n=>{let s='';while(n>0){const m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=(n-m-1)/26}return s};
const SERIAL=iso=>{const[y,m,d]=iso.split('-').map(Number);return Math.round((Date.UTC(y,m-1,d)-Date.UTC(1899,11,30))/864e5)};
const SLOTS={fungicida:[8,10],nematicida:[23,25,27,29,31],bioestimulante:[12],micro:[14,16],aceite:[18],emulsificante:[20],foliar:[23,25,27,29,31]};
async function abrirXlsx(path){await loadJs(LIB.zip);const{buf,rev}=await planDown(path);const zip=await JSZip.loadAsync(buf);
 const wb=await zip.file('xl/workbook.xml').async('string');const rels=await zip.file('xl/_rels/workbook.xml.rels').async('string');
 const rmap={};rels.replace(/<Relationship\b[^>]*>/g,t=>{const id=(t.match(/Id="([^"]+)"/)||[])[1],tg=(t.match(/Target="([^"]+)"/)||[])[1];if(id)rmap[id]=tg;return t});
 const sheets=[];wb.replace(/<sheet\b[^>]*\/>/g,t=>{const name=(t.match(/name="([^"]*)"/)||[])[1].replace(/&amp;/g,'&').replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&quot;/g,'"').replace(/&apos;/g,"'");const rid=(t.match(/r:id="([^"]+)"/)||[])[1];const sid=+(t.match(/sheetId="(\d+)"/)||[])[1];let tg=rmap[rid]||'';tg=tg.startsWith('/')?tg.slice(1):'xl/'+tg;sheets.push({name,file:tg,sid,rid});return t});
 return{zip,rev,wb,rels,sheets}}
function quitarCalcChain(X){if(!X.zip.file('xl/calcChain.xml'))return;X.zip.remove('xl/calcChain.xml');X.sinChain=1;X.rels=X.rels.replace(/<Relationship\b[^>]*calcChain[^>]*\/>/g,'');}
async function cerrarXlsx(X,path){guardarS(X);X.wb=/<calcPr\b/.test(X.wb)?X.wb.replace(/<calcPr\b([^>]*?)(\/?)>/,(m,a,s)=>`<calcPr${a.replace(/\sfullCalcOnLoad="[^"]*"/,'')} fullCalcOnLoad="1"${s}>`):X.wb.replace('</workbook>','<calcPr fullCalcOnLoad="1"/></workbook>');
 X.zip.file('xl/workbook.xml',X.wb,{createFolders:false});X.zip.file('xl/_rels/workbook.xml.rels',X.rels,{createFolders:false});
 let ct=await X.zip.file('[Content_Types].xml').async('string');if(X.sinChain)ct=ct.replace(/<Override\b[^>]*calcChain[^>]*\/>/g,'');(X.newParts||[]).forEach(p=>{if(!ct.includes(`PartName="/${p}"`))ct=ct.replace('</Types>',()=>`<Override PartName="/${p}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`)});X.zip.file('[Content_Types].xml',ct,{createFolders:false});
 const out=await X.zip.generateAsync({type:'uint8array',compression:'DEFLATE',compressionOptions:{level:6}});return planUp(path,out,X.rev)}
/* ---- color de la fila: «prog» (color de programado, theme 4 como ya usa el plan) o «hecho» (negro) ---- */
async function getS(X){if(X.S)return X.S;const st=await X.zip.file('xl/styles.xml').async('string');
 const fm=st.match(/<fonts\b[^>]*>([\s\S]*?)<\/fonts>/),xm=st.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/);
 X.S={st,fonts:fm[1].match(/<font\b[^>]*\/>|<font\b[^>]*>[\s\S]*?<\/font>/g)||[],xfs:xm[1].match(/<xf\b[^>]*\/>|<xf\b[^>]*>[\s\S]*?<\/xf>/g)||[],cache:{},changed:false};return X.S}
function convS(S,s,modo){const k=s+modo;if(k in S.cache)return S.cache[k];const xf=S.xfs[s];if(!xf)return s;const fid=+((xf.match(/fontId="(\d+)"/)||[])[1]||0);
 let f=S.fonts[fid]||'<font/>';if(/^<font\b[^>]*\/>$/.test(f))f=f.replace(/\/>$/,'></font>');f=f.replace(/<color\b[^>]*\/>/g,'');
 if(modo==='prog')f=/<sz\b[^>]*\/>/.test(f)?f.replace(/(<sz\b[^>]*\/>)/,'$1<color theme="4"/>'):f.replace(/^(<font\b[^>]*>)/,'$1<color theme="4"/>');
 let fi=S.fonts.indexOf(f);if(fi<0){S.fonts.push(f);fi=S.fonts.length-1;S.changed=true}
 if(fi===fid)return S.cache[k]=s;
 let nx=xf.replace(/fontId="\d+"/,`fontId="${fi}"`);if(!/applyFont=/.test(nx))nx=nx.replace(/^<xf\b/,'<xf applyFont="1"');
 let xi=S.xfs.indexOf(nx);if(xi<0){S.xfs.push(nx);xi=S.xfs.length-1;S.changed=true}return S.cache[k]=xi}
const pintar=(rx,modo,S)=>rx.replace(/^(<row\b[^>]*?\ss=")(\d+)(")/,(m,a,v,b)=>a+convS(S,+v,modo)+b).replace(/(<c\b[^>]*?\ss=")(\d+)(")/g,(m,a,v,b)=>a+convS(S,+v,modo)+b);
function guardarS(X){const S=X.S;if(!S||!S.changed)return;let st=S.st;
 st=st.replace(/<fonts\b([^>]*)>[\s\S]*?<\/fonts>/,(m,a)=>`<fonts${a.replace(/\scount="\d+"/,'')} count="${S.fonts.length}">${S.fonts.join('')}</fonts>`);
 st=st.replace(/<cellXfs\b([^>]*)>[\s\S]*?<\/cellXfs>/,(m,a)=>`<cellXfs${a.replace(/\scount="\d+"/,'')} count="${S.xfs.length}">${S.xfs.join('')}</cellXfs>`);
 X.zip.file('xl/styles.xml',st,{createFolders:false})}
/* ---- tabla de precios del PLAN (PRECIOS DE MATERIALES = 2026, PRECIOS MATERIALES <año>): el dashboard
   (Power Query CONSOLIDADO) cruza cada pestaña por PRODUCTO + semana ISO + año con estas tablas. Aquí se escribe
   el precio elegido en la semana de la aplicación y se usa el nombre exacto de la tabla en las pestañas. ---- */
const xunesc=t=>t.replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&quot;/g,'"').replace(/&apos;/g,"'").replace(/&amp;/g,'&');
async function getSST(X){if(X.SST)return X.SST;const f=X.zip.file('xl/sharedStrings.xml');const t=f?await f.async('string'):'';
 X.SST=(t.match(/<si>[\s\S]*?<\/si>/g)||[]).map(x=>xunesc(x.replace(/<rPh\b[\s\S]*?<\/rPh>/g,'').replace(/<[^>]+>/g,'')));return X.SST}
const cTxt=(x,SST)=>{if(/\bt="s"/.test(x)){const v=cVal(x);return v==null?'':SST[+v]||''}if(/\bt="inlineStr"/.test(x))return xunesc(((x.match(/<t\b[^>]*>([\s\S]*?)<\/t>/)||[])[1])||'');return cVal(x)||''};
const TIPO1={fungicida:'Control SGTK',nematicida:'Control Plagas',bioestimulante:'Bioestimulante',micro:'Microelementos',foliar:'Microelementos',aceite:'Oil',emulsificante:'Coadyuvante',servicio:'SERVICIO DE FUMIGACIÓN'};
const TIPO2={fungicida:'Fungicida',nematicida:'Nematicida',bioestimulante:'Biostim',micro:'Microelement',foliar:'Microelement',aceite:'Aceite Agrícola',emulsificante:'Emulsificante',servicio:'Servicio'};
const shiftF=(f,dr,dc)=>f.replace(/(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(])/g,(m,a,col,b,row)=>(a?a+col:colL(colN(col)+dc))+(b?b+row:(+row+dr)));
function expandShared(xml,si){const re=new RegExp(`<f\\b[^>]*\\bt="shared"[^>]*\\bref="[^"]*"[^>]*\\bsi="${si}"[^>]*>([^<]*)<\\/f>|<f\\b[^>]*\\bsi="${si}"[^>]*\\bt="shared"[^>]*\\bref="[^"]*"[^>]*>([^<]*)<\\/f>`);
 let mref=null,mtxt='';xml.replace(/<c\b[^>]*?\br="([A-Z]+)(\d+)"[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g,(m,cl,rw)=>{if(!mref&&!/\/>$/.test(m)){const k=m.match(re);if(k){mref={c:colN(cl),r:+rw};mtxt=k[1]||k[2]||''}}return m});
 if(!mref)return xml;
 return xml.replace(/<c\b[^>]*?\br="([A-Z]+)(\d+)"[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g,(m,cl,rw)=>{if(/\/>$/.test(m))return m;const f=m.match(/<f\b([^>]*)(?:\/>|>([^<]*)<\/f>)/);if(!f||!/t="shared"/.test(f[1])||(f[1].match(/\bsi="(\d+)"/)||[])[1]!==String(si))return m;
  return m.replace(f[0],`<f>${shiftF(mtxt,+rw-mref.r,colN(cl)-mref.c)}</f>`)})}
async function tablaPrecios(X,anio){X.TP=X.TP||{};if(X.TP[anio])return X.TP[anio];const SST=await getSST(X);
 const sh=X.sheets.find(x=>x.name===(+anio===2026?'PRECIOS DE MATERIALES':'PRECIOS MATERIALES '+anio))||X.sheets.find(x=>/^PRECIOS/i.test(x.name)&&x.name.includes(String(anio)));if(!sh)return X.TP[anio]=null;
 const xml=await X.zip.file(sh.file).async('string');const rows=hojaRows(xml);const r1=rows.get(1);const wk={};if(r1)for(const z of celdas(r1.x)){const t=String(cTxt(z.x,SST)).trim();if(/^\d{1,2}$/.test(t)&&+t>=1&&+t<=53&&!wk[+t])wk[+t]=z.col}
 const map={};let last=1;for(const[r,R]of rows){last=Math.max(last,r);if(r<2)continue;const a=celdas(R.x).find(z=>z.col===1);const n=a?String(cTxt(a.x,SST)):'';if(n.trim()&&!map[norm(n)])map[norm(n)]={r,name:n}}
 let tfile=null;const rp=sh.file.replace(/worksheets\/([^/]+)$/,'worksheets/_rels/$1.rels');const rf=X.zip.file(rp);if(rf){const rx=await rf.async('string');const t=(rx.match(/Target="([^"]*tables\/[^"]+)"/)||[])[1];if(t)tfile=t.startsWith('/')?t.slice(1):'xl/'+t.replace(/^\.\.\//,'')}
 return X.TP[anio]={sh,xml,wk,map,last,tfile,base:+anio!==2026&&wk[1]===6?5:0,nuevos:0,cambios:0}}
function tpCelda(T,r,col,val){let rows=hojaRows(T.xml);let R=rows.get(r);if(!R)return 'sin fila '+r;
 const z=celdas(R.x).find(q=>q.col===col);const f=z&&cF(z.x);if(f&&/t="shared"/.test(f.attr)&&/ref="/.test(f.attr)){const si=(f.attr.match(/si="(\d+)"/)||[])[1];T.xml=expandShared(T.xml,si);rows=hojaRows(T.xml);R=rows.get(r)}
 const o=setCelda(R.x.replace(/\sspans="[^"]*"/,''),r,col,val);if(o.err)return o.err;T.xml=T.xml.slice(0,R.s)+o.x+T.xml.slice(R.e);T.cambios++;return ''}
function tpNuevo(T,nombre,cat,precio){const r=T.last+1;T.last=r;const cells=[[1,nombre],[2,TIPO1[cat]||''],[3,TIPO2[cat]||''],[4,cat==='aceite'?'GL':cat==='servicio'?'HA':'LT']];if(T.base)cells.push([T.base,precio]);
 const cx=cells.map(([col,v])=>typeof v==='number'?`<c r="${colL(col)}${r}"><v>${v}</v></c>`:`<c r="${colL(col)}${r}" t="inlineStr"><is><t xml:space="preserve">${xesc(v)}</t></is></c>`).join('');
 T.xml=T.xml.replace(/<\/sheetData>/,()=>`<row r="${r}">${cx}</row></sheetData>`).replace(/<sheetData\/>/,()=>`<sheetData><row r="${r}">${cx}</row></sheetData>`);
 T.xml=T.xml.replace(/<dimension ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/,(m,a,b,c2,d)=>`<dimension ref="${a}${b}:${c2}${Math.max(+d,r)}"`);T.map[norm(nombre)]={r,name:nombre};T.nuevos++;return r}
async function cerrarTablas(X){for(const T of Object.values(X.TP||{})){if(!T||(!T.cambios&&!T.nuevos))continue;X.zip.file(T.sh.file,T.xml,{createFolders:false});
 if(T.nuevos&&T.tfile&&X.zip.file(T.tfile)){let t=await X.zip.file(T.tfile).async('string');t=t.replace(/(<table\b[^>]*\bref="[A-Z]+\d+:[A-Z]+)(\d+)"/,(m,a,b)=>a+Math.max(+b,T.last)+'"').replace(/(<autoFilter\b[^>]*\bref="[A-Z]+\d+:[A-Z]+)(\d+)"/,(m,a,b)=>a+Math.max(+b,T.last)+'"');X.zip.file(T.tfile,t,{createFolders:false})}}}
/* nombres exactos de la tabla para las pestañas + precio de la semana de cada aplicación */
async function preciosPlan(X,c,filas,lineas){const k=calc(c);const hechos={};const nuevos=[];let n=0;
 for(const f of filas){const anio=+String(f.fecha).slice(0,4),w=+isoWeek(f.fecha);const T=await tablaPrecios(X,anio);
  if(!T){if(!hechos['x'+anio]){hechos['x'+anio]=1;lineas.push(`AVISO precios: no hay hoja de precios para ${anio}`)}continue}
  const col=T.wk[w];if(!col){lineas.push(`AVISO precios: la hoja ${T.sh.name} no tiene la semana ${w}`);continue}
  const items=f.productos.map(p=>{const pp=(c.productos||[]).find(x=>x.id===p.pid)||{};return{p,cat:p.cat,nombre:p.nombre,precio:esAceite(pp)?(k.winP(p.pid)||precioAceite(c)):k.winP(p.pid)}});
  items.push({cat:'servicio',nombre:f.modo,precio:num((c.operacion||{})[f.modo==='Avión'?'avion':'dron'])});
  for(const it of items){let e=T.map[norm(it.nombre)];
   if(!e){if(!it.precio)continue;const nm=it.cat==='servicio'?it.nombre:String(it.nombre).toLowerCase().replace(/(^|\s)\S/g,x=>x.toUpperCase());if(T.map[norm(nm)])e=T.map[norm(nm)];else{tpNuevo(T,nm,it.cat,it.precio);e=T.map[norm(nm)];nuevos.push(nm+' ('+anio+')')}}
   if(it.p)it.p.nombre=e.name;
   const key=anio+'|'+w+'|'+e.r;if(hechos[key]||!it.precio)continue;hechos[key]=1;const err=tpCelda(T,e.r,col,+(+it.precio).toFixed(4));if(err)lineas.push(`AVISO precios ${e.name}: ${err}`);else n++}}
 if(n)lineas.push(`Precios: ${n} precio(s) escritos en la semana de aplicación (${[...new Set(filas.map(f=>T0(f)))].join(', ')})`+(nuevos.length?` · productos nuevos en la tabla: ${[...new Set(nuevos)].join(', ')}`:''));
 return n}
const T0=f=>`sem ${isoWeek(f.fecha)}-${String(f.fecha).slice(0,4)}`;
/* ---- una hoja: filas y celdas ---- */
function hojaRows(xml){const rows=new Map();const re=/<row\b[^>]*\br="(\d+)"[^>]*?(?:\/>|>[\s\S]*?<\/row>)/g;let m;while((m=re.exec(xml)))rows.set(+m[1],{s:m.index,e:m.index+m[0].length,x:m[0]});return rows}
function celdas(rowXml){const out=[];const re=/<c\b[^>]*?\br="([A-Z]+)\d+"[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g;let m;while((m=re.exec(rowXml)))out.push({col:colN(m[1]),x:m[0],i:m.index});return out}
const cVal=x=>{const v=(x.match(/<v>([^<]*)<\/v>/)||[])[1];return v==null?null:v};
const cF=x=>{const m=x.match(/<f\b([^>]*)(?:\/>|>([^<]*)<\/f>)/);return m?{attr:m[1]||'',txt:m[2]||''}:null};
function setCelda(rowXml,r,col,val){const cs=celdas(rowXml);const ref=colL(col)+r;const c=cs.find(z=>z.col===col);
 let attrs=c?(c.x.match(/^<c\b([^>]*?)\/?>/)||[])[1].replace(/\s(t|cm|vm)="[^"]*"/g,''):` r="${ref}"`;
 if(c){const f=cF(c.x);if(f&&/t="shared"/.test(f.attr)&&/ref="/.test(f.attr))return{x:rowXml,err:`${ref} es fórmula compartida`}}
 const nx=val==null||val===''?`<c${attrs}/>`:typeof val==='number'?`<c${attrs}><v>${val}</v></c>`:`<c${attrs} t="inlineStr"><is><t xml:space="preserve">${xesc(val)}</t></is></c>`;
 if(c)return{x:rowXml.slice(0,c.i)+nx+rowXml.slice(c.i+c.x.length)};
 if(val==null||val==='')return{x:rowXml};
 const after=cs.find(z=>z.col>col);if(after)return{x:rowXml.slice(0,after.i)+nx+rowXml.slice(after.i)};
 if(/\/>$/.test(rowXml)&&!/<\/row>$/.test(rowXml))return{x:rowXml.replace(/\/>$/,()=>'>'+nx+'</row>')};return{x:rowXml.replace(/<\/row>$/,()=>nx+'</row>')}}
function escribirFila(xml,f,lineas,S,opt){opt=opt||{};const modo=opt.modo||'prog';const rows=hojaRows(xml);const cell=(r,col)=>{const R=rows.get(r);if(!R)return null;return celdas(R.x).find(z=>z.col===col)||null};
 const shared={};xml.replace(/<f\b([^>]*)>([^<]+)<\/f>/g,(m,a,t)=>{const si=(a.match(/si="(\d+)"/)||[])[1];if(si!=null&&/t="shared"/.test(a))shared[si]=t;return m});
 const ftxt=x=>{const f=cF(x);if(!f)return null;if(f.txt)return f.txt;const si=(f.attr.match(/si="(\d+)"/)||[])[1];return si!=null&&shared[si]!=null?'~'+shared[si]:''};
 const memo={};const fVal=r=>{if(r in memo)return memo[r];memo[r]=null;const c=cell(r,6);if(!c)return null;const t=ftxt(c.x);
  if(t!=null&&/^~?\+?F\d+\+G\d+$/.test(t.replace(/\$/g,''))){const p=fVal(r-1),g=num(cVal((cell(r,7)||{}).x||'')||0);memo[r]=p==null?null:p+g}else{const v=cVal(c.x);memo[r]=v==null?null:+v}return memo[r]};
 const target=SERIAL(f.fecha);let best=0,bd=1e9;for(const[r,R]of rows){if(r<5)continue;const e=celdas(R.x).find(z=>z.col===5);if(!e)continue;const ev=cVal(e.x);if(ev==null||/t="s"|t="inlineStr"|t="str"/.test(e.x)||+ev!==+f.ciclo)continue;const fv=fVal(r);if(fv==null)continue;const d=Math.abs(fv-target);if(d<bd){bd=d;best=r}}
 if(!best)throw new Error(`no hay fila del ciclo ${f.ciclo}`);if(bd>60)throw new Error(`la fila del ciclo ${f.ciclo} más cercana está a ${Math.round(bd)} días de ${fdl(f.fecha)}; no se tocó`);
 const R=rows.get(best);let rx=R.x.replace(/\sspans="[^"]*"/,'');const avisos=[];const put=(col,v)=>{const o=setCelda(rx,best,col,v);if(o.err)avisos.push(o.err);else rx=o.x};
 const fc=cell(best,6);const ft=fc&&ftxt(fc.x);let txt;
 if(ft!=null&&/^~?\+?F\d+\+G\d+$/.test(String(ft).replace(/\$/g,''))){const p=fVal(best-1);if(p==null)throw new Error('no se pudo calcular la fecha anterior');const dias=target-p;put(7,dias);txt=`${dias} días de ciclo`}else{put(6,target);txt='fecha escrita'}
 if(opt.soloColor){if(S)rx=pintar(rx,modo,S);lineas.push(`${f.hoja} · fila ${best} · ciclo ${f.ciclo} · ${modo==='hecho'?'fumigado el':'programado para el'} ${fdl(f.fecha)} (sem ${isoWeek(f.fecha)}, ${txt}) · fila en ${modo==='hecho'?'negro':'azul'}`);avisos.forEach(a=>lineas.push(`AVISO ${f.hoja}: ${a}`));return xml.slice(0,R.s)+rx+xml.slice(R.e)}
 const dc=cell(best,4);const dv=dc&&cVal(dc.x);if(!(dc&&cF(dc.x)&&+dv===+f.area))put(4,+f.area);
 for(let col=8;col<=21;col++)put(col,null);for(let col=23;col<=32;col++)put(col,null);
 const usado={};const puestos=[];for(const p of f.productos){const col=[...(SLOTS[p.cat]||[]),...SLOTS.foliar].find(x=>!usado[x]);if(!col){avisos.push('sin columna libre para '+p.nombre);continue}usado[col]=1;put(col,p.nombre);put(col+1,p.dosis);puestos.push(p.nombre+' '+f1(p.dosis))}
 if(S)rx=pintar(rx,modo,S);
 lineas.push(`${f.hoja} · fila ${best} · ciclo ${f.ciclo} · ${fdl(f.fecha)} (sem ${isoWeek(f.fecha)}, ${txt}) · ${f1(f.area)} ha · ${puestos.join(', ')}`);avisos.forEach(a=>lineas.push(`AVISO ${f.hoja}: ${a}`));
 return xml.slice(0,R.s)+rx+xml.slice(R.e)}
async function llenarPlan(c,lineas){const{out,warn}=filasPlan(c);warn.forEach(w=>lineas.push('AVISO '+w));const path=PLAN_INT;
 for(let intento=0;intento<2;intento++){const X=await abrirXlsx(path);const S=await getS(X);const L=[];let n=0;const fu=c.fumigado||{};
  const filas=out.map(f=>Object.assign({},f,{productos:f.productos.map(p=>Object.assign({},p))},fu[f.hoja]?{fecha:fu[f.hoja].fecha}:{}));
  try{await preciosPlan(X,c,filas,L)}catch(e){L.push('AVISO precios: '+e.message)}
  for(const f of filas){const sh=X.sheets.find(s=>s.name===f.hoja);if(!sh){L.push(`ERROR ${f.hoja}: no existe la pestaña`);continue}
   try{const xml=await X.zip.file(sh.file).async('string');X.zip.file(sh.file,escribirFila(xml,f,L,S,{modo:fu[f.hoja]?'hecho':'prog'}),{createFolders:false});n++}catch(e){L.push(`ERROR ${f.hoja}: ${e.message}`)}}
  if(!n){lineas.push(...L);return 0}await cerrarTablas(X);quitarCalcChain(X);
  try{await cerrarXlsx(X,path);lineas.push(...L);return n}catch(e){if(e.status===409&&intento===0)continue;throw e}}}
async function respaldar(path){const ts=new Date().toISOString().replace(/[-:]/g,'').slice(0,15);const nm=path.split('/').pop().replace(/\.xlsx$/i,'');
 try{await planRpc('files/copy_v2',{from_path:path,to_path:`${scfg.respaldos}/${nm} ${ts}.xlsx`,autorename:true})}catch(e){throw new Error('No se pudo guardar el respaldo: '+String(e.message).slice(0,120))}}
/* hoja COT. CICLO (n) en Cotizaciones a Proveedores */
function filasCot(c){const k=calc(c);const P=c.productos,g=c.ganador;const av=P.filter(p=>p.avion),dr=P.filter(p=>p.dron);const R=[];
 R.push([{v:`VIESFRUT S.A - FRUTESCA SIGATOKA CICLO ${c.ciclo} - ${c.anio}`,s:'t'}]);R.push([{v:'Generado por Ciclos Sigatoka · '+fdt(Date.now())+(c.aprobadoPor?' · aprobó '+c.aprobadoPor:''),s:'n'}]);R.push([]);
 R.push([{v:'',s:'h'},{v:'',s:'h'},{v:'',s:'h'},{v:'',s:'h'},...av.map((p,i)=>({v:i?'':'APLICACIÓN CON AVIÓN',s:'h'})),{v:'',s:'h'},...dr.map((p,i)=>({v:i?'':'APLICACIÓN CON DRON',s:'h'})),...(dr.length?[{v:'',s:'h'}]:[]),{v:'',s:'h'},{v:'',s:'h'},{v:'',s:'h'},{v:'',s:'h'}]);
 const hdr=p=>({v:`${p.ing?p.ing+' · ':''}${p.nombre}`,s:'h'});
 R.push(['HACIENDA','ÁREA','DRON','AVIÓN',...av.map(hdr),'OPERACIÓN AVIÓN',...dr.map(hdr),...(dr.length?['OPERACIÓN DRON']:[]),'COSTO SIGATOKA','SIGATOKA $/HA','FOLIARES','COSTO TOTAL'].map(v=>typeof v==='string'?{v,s:'h'}:v));
 R.push([{v:'Proveedor',s:'b'},'','','',...av.map(p=>g[p.id]),'',...dr.map(p=>g[p.id]),...(dr.length?['']:[])]);
 R.push([{v:'Precio',s:'b'},'','','',...av.map(p=>({v:k.winP(p.id),s:'m'})),{v:num(c.operacion.avion),s:'m'},...dr.map(p=>({v:k.winP(p.id),s:'m'})),...(dr.length?[{v:num(c.operacion.dron),s:'m'}]:[])]);
 R.push([{v:'Dosis',s:'b'},'','','',...av.map(p=>({v:num(p.dosis),s:'d'})),'',...dr.map(p=>({v:num(p.dosis),s:'d'})),...(dr.length?['']:[])]);
 for(const{h,sg,fo,tot,ha}of k.porHac)R.push([h.nombre,{v:num(h.hasTotal),s:'d'},{v:num(h.hasDron),s:'d'},{v:num(h.hasAvion),s:'d'},...av.map(p=>({v:+k.q(h,p,'avion').toFixed(2),s:'d'})),{v:num(h.hasAvion),s:'d'},...dr.map(p=>({v:+k.q(h,p,'dron').toFixed(2),s:'d'})),...(dr.length?[{v:num(h.hasDron),s:'d'}]:[]),{v:+sg.toFixed(2),s:'m'},{v:+ha.toFixed(2),s:'m'},{v:+fo.toFixed(2),s:'m'},{v:+tot.toFixed(2),s:'m'}]);
 const sc=(p,m)=>c.haciendas.reduce((a,h)=>a+k.q(h,p,m),0);
 R.push([{v:'TOTAL',s:'tb'},{v:k.has.tot,s:'td'},{v:k.has.dr,s:'td'},{v:k.has.av,s:'td'},...av.map(p=>({v:+sc(p,'avion').toFixed(2),s:'td'})),{v:k.has.av,s:'td'},...dr.map(p=>({v:+sc(p,'dron').toFixed(2),s:'td'})),...(dr.length?[{v:k.has.dr,s:'td'}]:[]),{v:+k.sg.toFixed(2),s:'tm'},{v:+k.haSg.toFixed(2),s:'tm'},{v:+k.fo.toFixed(2),s:'tm'},{v:+k.total.toFixed(2),s:'tm'}]);
 R.push([{v:'USD',s:'tb'},{v:'',s:'tb'},{v:'',s:'tb'},{v:'',s:'tb'},...av.map(p=>({v:+(sc(p,'avion')*k.winP(p.id)).toFixed(2),s:'tm'})),{v:+(k.has.av*num(c.operacion.avion)).toFixed(2),s:'tm'},...dr.map(p=>({v:+(sc(p,'dron')*k.winP(p.id)).toFixed(2),s:'tm'})),...(dr.length?[{v:+(k.has.dr*num(c.operacion.dron)).toFixed(2),s:'tm'}]:[])]);
 R.push([]);R.push([{v:'COMPARATIVO POR PROVEEDOR',s:'t'}]);
 R.push(['PRODUCTO','INGREDIENTE ACTIVO','DOSIS (L/HA)','CANTIDAD TOTAL',...c.proveedores.flatMap(p=>[p+' PRECIO',p+' TOTAL']),'GANADOR'].map(v=>({v,s:'h'})));
 for(const p of P)R.push([p.nombre,p.ing||'',{v:num(p.dosis),s:'d'},{v:+k.tot[p.id].all.toFixed(2),s:'d'},...c.proveedores.flatMap(pv=>{const pr=k.price(p.id,pv);return[{v:pr||'',s:'m'},{v:pr?+(pr*k.tot[p.id].all).toFixed(2):'',s:'m'}]}),{v:g[p.id]||'',s:'b'}]);
 R.push([{v:'TOTAL CICLO',s:'tb'},{v:'',s:'tb'},{v:'',s:'tb'},{v:'',s:'tb'},...c.proveedores.flatMap(pv=>[{v:'',s:'tb'},{v:+k.provTot[pv].t.toFixed(2),s:'tm'}]),{v:'',s:'tb'}]);
 R.push([]);R.push([{v:'COMPRAS POR EMPRESA',s:'t'}]);R.push(['PRODUCTO','EMPRESA','PROVEEDOR','NECESIDAD','SALDO EN BC','A COMPRAR','VALOR USD'].map(v=>({v,s:'h'})));
 const emps=[...new Set(scfg.haciendas.map(x=>x.emp))];for(const p of P)for(const e of emps){const nec=k.tot[p.id].emp[e]||0;if(!nec)continue;const sal=num(((c.saldos||{})[p.id]||{})[e]);const pres=num((c.presentacion||{})[p.id])||1;const cmp=Math.max(0,Math.ceil(aPedir(c,k,p,e)/pres-1e-9)*pres);R.push([p.nombre,e,g[p.id],{v:+nec.toFixed(2),s:'d'},{v:sal,s:'d'},{v:cmp,s:'d'},{v:+(cmp*k.winP(p.id)).toFixed(2),s:'m'}])}
 return R}
function estilos(st){// agrega 7 estilos al libro y devuelve sus índices
 const cnt=(tag,x)=>+(x.match(new RegExp(`<${tag}\\b[^>]*count="(\\d+)"`))||[])[1]||0;
 const add=(tag,item)=>{const n=cnt(tag,st);st=st.replace(new RegExp(`<${tag}\\b([^>]*)count="\\d+"([^>]*)>`),`<${tag}$1count="${n+item.length}"$2>`).replace(`</${tag}>`,()=>item.join('')+`</${tag}>`);return n};
 if(!/<numFmts\b/.test(st))st=st.replace(/<fonts\b/,'<numFmts count="0"></numFmts><fonts');
 const nf=Math.max(163,...[...st.matchAll(/numFmtId="(\d+)"/g)].map(m=>+m[1]))+1;add('numFmts',[`<numFmt numFmtId="${nf}" formatCode="&quot;$&quot;#,##0.00"/>`]);
 const f0=add('fonts',['<font><b/><sz val="14"/><color rgb="FF0B3D91"/><name val="Calibri"/><family val="2"/></font>','<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>','<font><b/><sz val="10"/><name val="Calibri"/><family val="2"/></font>','<font><i/><sz val="9"/><color rgb="FF666666"/><name val="Calibri"/><family val="2"/></font>']);
 const fi=add('fills',['<fill><patternFill patternType="solid"><fgColor rgb="FF1240E0"/><bgColor indexed="64"/></patternFill></fill>','<fill><patternFill patternType="solid"><fgColor rgb="FFE8EEFF"/><bgColor indexed="64"/></patternFill></fill>']);
 const bo=add('borders',['<border><left style="thin"><color rgb="FFC9D3EE"/></left><right style="thin"><color rgb="FFC9D3EE"/></right><top style="thin"><color rgb="FFC9D3EE"/></top><bottom style="thin"><color rgb="FFC9D3EE"/></bottom><diagonal/></border>']);
 const xf=(f,fill,b,fmt,al)=>`<xf numFmtId="${fmt}" fontId="${f}" fillId="${fill}" borderId="${b}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"${al?' applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>':'/>'}`;
 const x0=add('cellXfs',[xf(f0,0,0,0),xf(f0+1,fi,bo,0,1),xf(f0+2,0,bo,0),xf(0,0,bo,4),xf(0,0,bo,nf),xf(f0+2,fi+1,bo,0),xf(f0+2,fi+1,bo,4),xf(f0+2,fi+1,bo,nf),xf(f0+3,0,0,0),xf(0,0,bo,0)]);
 return{st,S:{t:x0,h:x0+1,b:x0+2,d:x0+3,m:x0+4,tb:x0+5,td:x0+6,tm:x0+7,n:x0+8,x:x0+9}}}
function hojaXml(R,S){const ncol=Math.max(...R.map(r=>r.length));const cols=`<cols><col min="1" max="1" width="20" customWidth="1"/><col min="2" max="${Math.max(2,ncol)}" width="14" customWidth="1"/></cols>`;
 const rows=R.map((r,i)=>`<row r="${i+1}"${i===4?' ht="45" customHeight="1"':''}>${r.map((c,j)=>{const o=c&&typeof c==='object'?c:{v:c,s:'x'};const ref=colL(j+1)+(i+1);const s=S[o.s]!=null?` s="${S[o.s]}"`:'';
  if(o.v===''||o.v==null)return `<c r="${ref}"${s}/>`;return typeof o.v==='number'?`<c r="${ref}"${s}><v>${o.v}</v></c>`:`<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${xesc(o.v)}</t></is></c>`}).join('')}</row>`).join('');
 return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetViews><sheetView workbookViewId="0" showGridLines="0"><pane ySplit="5" topLeftCell="A6" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>${cols}<sheetData>${rows}</sheetData><pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup orientation="landscape" fitToHeight="0"/></worksheet>`}
async function llenarCot(c,lineas){const path=scfg.cotPath;
 for(let intento=0;intento<2;intento++){const X=await abrirXlsx(path);let st=await X.zip.file('xl/styles.xml').async('string');const E=estilos(st);X.zip.file('xl/styles.xml',E.st,{createFolders:false});
  const xml=hojaXml(filasCot(c),E.S);const base=`COT. CICLO (${c.ciclo})`;let name=base,sh=X.sheets.find(s=>s.name===name);
  const nuestra=async s=>/Generado por Ciclos Sigatoka/.test(await X.zip.file(s.file).async('string'));
  if(sh&&!(await nuestra(sh))){name=`${base} app`;sh=X.sheets.find(s=>s.name===name);if(sh&&!(await nuestra(sh))){name=`${base} app ${c.anio}`;sh=X.sheets.find(s=>s.name===name)}}
  if(sh){X.zip.file(sh.file,xml,{createFolders:false})}else{let k=1;while(X.zip.file(`xl/worksheets/sheet${k}.xml`))k++;const file=`xl/worksheets/sheet${k}.xml`;X.zip.file(file,xml,{createFolders:false});X.newParts=[file];
   let r=1;while(new RegExp(`Id="rId${r}"`).test(X.rels))r++;X.rels=X.rels.replace('</Relationships>',()=>`<Relationship Id="rId${r}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${k}.xml"/></Relationships>`);
   const sid=Math.max(...X.sheets.map(s=>s.sid))+1;X.wb=X.wb.replace('</sheets>',()=>`<sheet name="${xesc(name)}" sheetId="${sid}" r:id="rId${r}"/></sheets>`)}
  try{await respaldar(path);await cerrarXlsx(X,path);lineas.push(`Cotizaciones a Proveedores: hoja «${name}» ${sh?'actualizada':'agregada'}`);return}catch(e){if(e.status===409&&intento===0)continue;throw e}}}
let intQ=Promise.resolve();const autoPlan={};
/* Llena el plan interno con el ciclo (fila en azul = programado). Se llama sola al aprobar. */
function planInterno(c,manual){const p=intQ.then(async()=>{const lineas=[];let n=0;netUI('Llenando el plan interno…');
 try{n=await llenarPlan(c,lineas)}catch(e){lineas.push('ERROR plan interno: '+(e.status===409?'el plan cambió mientras se llenaba; intente otra vez':String(e.message).slice(0,200)))}
 const ok=n>0&&!lineas.some(l=>/^ERROR/.test(l));c.excel={t:Date.now(),por:me?me.nombre:'',ok,lineas};if(ok&&c.estado==='aprobado')c.estado='excel';
 log(c,ok?'Plan interno lleno (programado, azul)':'Plan interno con errores');await saveC(c);syncSoon(200);netUI();render();
 const nf=Object.keys(c.fumigado||{}).length;if(manual||!ok)toast(ok?`Verificado: ${n} fila(s) del ciclo ${c.ciclo} en el plan, semana ${isoWeek(c.fecha)}, en azul${nf?` (${nf} fumigada(s) en negro)`:''}. Mismo archivo, sin copias.`:'Hubo problemas al llenar el plan interno: revise el detalle.',!ok)});intQ=p.catch(()=>{});return p}
async function bajarPlan(){toast('Descargando el plan…');try{const r=await dbxDown(PLAN_INT);const b=await r.blob();const a=document.createElement('a');a.href=URL.createObjectURL(b);
 a.download='PLAN SIGATOKA VIESFRUT '+new Date().toISOString().slice(0,10)+'.xlsx';document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),60000)}
 catch(e){toast('No se pudo descargar: '+String(e.message).slice(0,120),true)}}
async function llenarExcel(){const c=cur();if(!c||!planOn())return;if(!(await ask(`<h3>Llenar Excel · ciclo ${esc(c.ciclo)}</h3><p>Se escribirá el ciclo en todas las pestañas del <b>PLAN SIGATOKA</b> y la hoja <b>COT. CICLO (${esc(c.ciclo)})</b> en <b>Cotizaciones a Proveedores</b>. Antes se guarda un respaldo de cada archivo.</p><p class="sub">Si alguien tiene el Excel abierto, que lo cierre sin guardar cambios en esas filas.</p>`,'⚡ Llenar ahora')))return;
 const lineas=[];let ok=true;busy='Llenando el PLAN SIGATOKA…';render();
 try{const n=await llenarPlan(c,lineas);if(!n)ok=false}catch(e){ok=false;lineas.push('ERROR plan: '+(e.status===409?'el archivo cambió mientras se llenaba; intente otra vez':String(e.message).slice(0,200)))}
 busy='Agregando la hoja de cotización…';render();
 try{await llenarCot(c,lineas)}catch(e){ok=false;lineas.push('ERROR cotizaciones: '+String(e.message).slice(0,200))}
 busy='';c.excel={t:Date.now(),por:me.nombre,ok,lineas};if(ok&&!lineas.some(l=>/^ERROR/.test(l)))c.estado='excel';log(c,ok?'Excel lleno':'Llenado de Excel con errores');await saveC(c);syncSoon(200);render();
 toast(ok?'¡Listo! Los Excel quedaron llenos en Dropbox.':'Hubo problemas: revise el detalle.',!ok)}

/* ================= usuarios =================
   Se guardan en la configuración compartida (/config/configuracion.json) y en el llavero cifrado (/acceso/acceso.json),
   igual que en Evaluación de labores, para que entren con usuario y contraseña desde cualquier equipo. */
const b64e=u8=>{let x='';u8.forEach(b=>x+=String.fromCharCode(b));return btoa(x)};
async function sealFor(usuario,pass){const salt=hex(crypto.getRandomValues(new Uint8Array(16)));const iv=crypto.getRandomValues(new Uint8Array(12));
 const k=await crypto.subtle.importKey('raw',new TextEncoder().encode(pass),'PBKDF2',false,['deriveKey']);const key=await crypto.subtle.deriveKey({name:'PBKDF2',hash:'SHA-256',salt:new TextEncoder().encode(salt),iterations:310000},k,{name:'AES-GCM',length:256},false,['encrypt']);
 const ct=new Uint8Array(await crypto.subtle.encrypt({name:'AES-GCM',iv},key,new TextEncoder().encode(JSON.stringify({key:(cfg.dbx&&cfg.dbx.key)||DBX_KEY,refresh:cfg.dbx.refresh}))));
 return{id:await sha('evl-usuario:'+String(usuario).trim().toLowerCase()),salt,iv:b64e(iv),ct:b64e(ct)}}
async function subirUsuario(u,pw,oldUsr){const P='/config/configuracion.json';
 for(let i=0;i<3;i++){const r=await dbxDown(P);const rev=JSON.parse(r.headers.get('Dropbox-API-Result')||'{}').rev;const d=await r.json();
  const otro=(d.users||[]).find(x=>x.id!==u.id&&String(x.usuario).trim().toLowerCase()===String(u.usuario).trim().toLowerCase());if(otro)throw new Error('Ese usuario ya existe');
  const prev=(d.users||[]).find(x=>x.id===u.id);const nu=Object.assign({},prev||{},u);d.users=(d.users||[]).filter(x=>x.id!==u.id).concat([nu]);if(d.quitadas)d.quitadas=d.quitadas.filter(x=>x!==u.id);
  try{const up=await dbxFetch('https://content.dropboxapi.com/2/files/upload',{headers:{'Content-Type':'application/octet-stream','Dropbox-API-Arg':hdrJson({path:P,mode:{'.tag':'update',update:rev},mute:true})},body:jsonBlob(d)}).then(x=>x.json());
   cfg.users=d.users;cfg.cfgRev=up.rev;await saveCfg();break}catch(e){if(e.status!==409||i===2)throw e}}
 const A='/acceso/acceso.json';let doc={v:1,c:[]};try{doc=await (await dbxDown(A)).json()}catch(e){if(e.status!==409)throw e}
 const en=await sealFor(u.usuario,pw);const quitar=[en.id];if(oldUsr&&oldUsr.toLowerCase()!==u.usuario.toLowerCase())quitar.push(await sha('evl-usuario:'+oldUsr.trim().toLowerCase()));
 doc.c=(doc.c||[]).filter(x=>!quitar.includes(x.id)).concat([en]);await dbxUp(A,jsonBlob(doc))}
async function formUsuario(u){const nuevo=!u;const pm=u?permOf(u):{aprobar:true};
 const html=`<h3>${nuevo?'Nuevo usuario':'Cambiar contraseña · '+esc(u.nombre)}</h3>${nuevo?`<label>Nombre completo<input id="uNom" autocomplete="off"></label><label>Usuario para entrar<input id="uUsr" autocapitalize="none" autocomplete="off"></label>`:''}
  <label>Contraseña (mínimo 6)<input id="uPw" type="password" autocomplete="new-password"></label><label>Repita la contraseña<input id="uPw2" type="password" autocomplete="new-password"></label>
  ${nuevo?`<p class="sub"><b>Permisos</b> en Sigatoka Cotizaciones (Superusuario = todo, como usted)</p><div class="row wrap">${PERMS.map(([k,t])=>`<label class="chk" title="${esc(t)}"><input type="checkbox" data-np="${k}" ${pm[k]?'checked':''}> ${esc(t.split(':')[0])}</label>`).join('')}</div>
  <p class="sub"><b>Secciones que puede ver</b> (déjelas todas marcadas para que vea lo de su rol)</p><div class="row wrap">${SECS.map(([k,t])=>`<label class="chk"><input type="checkbox" data-ns="${k}" checked> ${esc(t)}</label>`).join('')}</div>`:''}`;
 if(!(await ask(html,nuevo?'Crear usuario':'Guardar contraseña')))return;
 const pw=$('#uPw').value,pw2=$('#uPw2').value;const nombre=nuevo?$('#uNom').value.trim():u.nombre,usuario=nuevo?$('#uUsr').value.trim():u.usuario;
 const perms=nuevo?Object.fromEntries([...document.querySelectorAll('[data-np]')].map(x=>[x.dataset.np,x.checked])):null;
 if(nuevo){const ns=[...document.querySelectorAll('[data-ns]')].filter(x=>x.checked).map(x=>x.dataset.ns);if(!ns.length)return toast('Marque al menos una sección',true);if(ns.length<SECS.length)perms.sec=ns}
 if(nuevo&&!PERMS.some(([k])=>perms[k]))return toast('Marque al menos un permiso',true);
 if(nuevo&&(!nombre||!usuario))return toast('Escriba nombre y usuario',true);if(pw.length<6)return toast('La contraseña debe tener al menos 6 caracteres',true);if(pw!==pw2)return toast('Las contraseñas no coinciden',true);
 if(nuevo&&findUser(usuario))return toast('Ese usuario ya existe: use «Contraseña» en su fila',true);if(!dbxOn()||!navigator.onLine)return toast('Se necesita internet para crear usuarios',true);
 busy=nuevo?'Creando usuario…':'Guardando contraseña…';render();
 try{const salt=hex(crypto.getRandomValues(new Uint8Array(16)));const base=nuevo?{id:uid(),nombre,usuario,super:false,perms:{},fincas:[],labs:[],act:true}:{id:u.id,usuario:u.usuario};
  await subirUsuario(Object.assign(base,{salt,hash:await hashPass(pw,salt)}),pw);
  if(nuevo){scfg.permisos=scfg.permisos||{};scfg.permisos[base.id]=perms;touchScfg()}
  if(me&&u&&u.id===me.id)me=cfg.users.find(x=>x.id===me.id)||me;
  busy='';render();toast(nuevo?`Usuario ${usuario} creado. Ya puede entrar desde cualquier equipo.`:'Contraseña cambiada')}
 catch(e){busy='';render();toast('No se pudo guardar: '+String(e.message).slice(0,140),true)}}

async function formSecciones(id){const u=cfg.users.find(x=>x.id===id);if(!u)return;const pm=permOf(u);const s=Array.isArray(pm.sec)?pm.sec:SECS.map(x=>x[0]);
 const html=`<h3>Secciones · ${esc(u.nombre)}</h3><p class="sub">Marque lo que esta persona puede ver. Lo que puede <b>hacer</b> en cada sección lo dan sus permisos (Compras, Gerencia, Solo consultar).</p><div class="row wrap">${SECS.map(([k,t])=>`<label class="chk"><input type="checkbox" data-ss="${k}" ${s.includes(k)?'checked':''}> ${esc(t)}</label>`).join('')}</div>`;
 if(!(await ask(html,'Guardar')))return;const ns=[...document.querySelectorAll('[data-ss]')].filter(x=>x.checked).map(x=>x.dataset.ss);if(!ns.length)return toast('Marque al menos una sección',true);
 scfg.permisos=scfg.permisos||{};const o=scfg.permisos[id]=Object.assign({},scfg.permisos[id]);if(ns.length===SECS.length)delete o.sec;else o.sec=ns;touchScfg();render();toast('Secciones guardadas para '+u.nombre)}

/* ================= ya se fumigó: fila en negro con la fecha real ================= */
async function marcarPlan(c,sel,lineas){const{out}=filasPlan(c);const path=PLAN_INT;
 for(let intento=0;intento<2;intento++){const X=await abrirXlsx(path);const S=await getS(X);const L=[];let n=0;
  try{await preciosPlan(X,c,sel.filter(s=>(s.modo||'hecho')==='hecho').map(s=>{const b=out.find(o=>o.hoja===s.hoja);return b&&Object.assign({},b,{fecha:s.fecha,productos:b.productos.map(p=>Object.assign({},p))})}).filter(Boolean),L)}catch(e){L.push('AVISO precios: '+e.message)}
  for(const s of sel){const base=out.find(o=>o.hoja===s.hoja);if(!base)continue;const f=Object.assign({},base,{fecha:s.fecha});const sh=X.sheets.find(x=>x.name===f.hoja);if(!sh){L.push(`ERROR ${f.hoja}: no existe la pestaña`);continue}
   try{const xml=await X.zip.file(sh.file).async('string');X.zip.file(sh.file,escribirFila(xml,f,L,S,{modo:s.modo||'hecho',soloColor:true}),{createFolders:false});n++;s.ok=true}catch(e){L.push(`ERROR ${f.hoja}: ${e.message}`)}}
  if(!n){lineas.push(...L);return 0}await cerrarTablas(X);quitarCalcChain(X);
  try{await cerrarXlsx(X,path);lineas.push(...L);return n}catch(e){if(e.status===409&&intento===0){sel.forEach(s=>delete s.ok);continue}throw e}}}
async function yaFumigo(){const c=cur();if(!c||!planOn())return;const{out}=filasPlan(c);const fu=c.fumigado||{};const nada=!Object.keys(fu).length;
 const html=`<h3>Fumigación · ciclo ${esc(c.ciclo)}</h3><p class="sub">Para cada hacienda elija si <b>ya se fumigó</b> (fila en negro) o sigue <b>programada</b> (fila en azul), y corrija la fecha si cambia. Solo se tocan las filas que cambie.</p>
 <div class="fumlist">${out.map((r,i)=>{const hecho=!!fu[r.hoja];return `<label class="fum"><select data-fe="${i}"><option value="hecho" ${hecho?'selected':''}>✓ Fumigado</option><option value="prog" ${hecho?'':'selected'}>Programado</option></select><span><b>${esc(r.hoja)}</b><small>${esc(r.modo)} · ${f1(r.area)} ha${fu[r.hoja]?' · fumigado el '+esc(fdl(fu[r.hoja].fecha)):' · programado'}</small></span><input type="date" data-fd="${i}" value="${esc((fu[r.hoja]||{}).fecha||r.fecha)}"></label>`}).join('')}</div>`;
 if(!(await ask(html,'Guardar','ok')))return;
 const sel=out.map((r,i)=>{const modo=(document.querySelector(`[data-fe="${i}"]`)||{}).value||'prog',fecha=(document.querySelector(`[data-fd="${i}"]`)||{}).value||r.fecha;const antes=fu[r.hoja];
  const cambia=modo==='hecho'?(!antes||antes.fecha!==fecha):(!!antes||fecha!==r.fecha);return cambia?{hoja:r.hoja,hacienda:r.hacienda,fecha,modo}:null}).filter(Boolean);
 if(!sel.length)return toast('No hubo cambios');
 const lineas=[];busy='Actualizando el plan Sigatoka…';render();let n=0;
 try{n=await marcarPlan(c,sel,lineas)}catch(e){lineas.push('ERROR plan: '+(e.status===409?'el archivo cambió mientras se marcaba; intente otra vez':String(e.message).slice(0,200)))}
 busy='';c.fumigado=c.fumigado||{};
 for(const x of sel){if(!x.ok)continue;if(x.modo==='hecho')c.fumigado[x.hoja]={fecha:x.fecha,t:Date.now(),por:me.nombre};else{delete c.fumigado[x.hoja];if(x.fecha)(c.fechas=c.fechas||{})[x.hoja]=x.fecha}}
 const todas=out.every(r=>c.fumigado[r.hoja]);if(todas)c.estado='fumigado';else if(c.estado==='fumigado')c.estado='excel';
 c.excel=Object.assign({},c.excel,{lineas:lineas.concat(['— '+fdt(Date.now())+' · fumigación actualizada por '+me.nombre]).concat((c.excel&&c.excel.lineas)||[]).slice(0,60)});
 const ok=sel.filter(x=>x.ok);log(c,ok.length?ok.map(x=>(x.modo==='hecho'?'Fumigado: ':'Programado: ')+x.hoja+' '+fdl(x.fecha)).join(', '):'Fumigación sin cambios');await saveC(c);syncSoon(200);render();
 const err=lineas.some(l=>/^ERROR/.test(l));toast(err?'Hubo problemas: revise el detalle.':todas?'¡Listo! Ciclo fumigado completo: filas en negro.':`Listo: ${n} fila(s) actualizadas en el plan.`,err)}

/* ================= exportar cotización ================= */
async function bajarXlsx(c){await loadJs(LIB.xlsx);const R=filasCot(c).map(r=>r.map(x=>x&&typeof x==='object'?x.v:x));const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(R),`COT. CICLO (${c.ciclo})`);XLSX.writeFile(wb,`COT CICLO ${c.ciclo} ${c.anio}.xlsx`)}

/* ================= diálogos ================= */
function ask(html,okTxt='Aceptar',okCls='pri'){return new Promise(r=>{$('#dlgB').innerHTML=html;$('#dlgSi').textContent=okTxt;$('#dlgSi').className='btn '+okCls;const d=$('#dlg');d.showModal();const done=v=>{d.close();$('#dlgSi').onclick=$('#dlgNo').onclick=null;r(v)};$('#dlgSi').onclick=()=>done(true);$('#dlgNo').onclick=()=>done(false)})}

/* ================= eventos ================= */
document.addEventListener('click',async e=>{const t=e.target.closest('button,td.pr,.drop,a[data-abrir],#mMe');if(!t)return;const c=cur();
 if(t.id==='mMe'){e.stopPropagation();$('#mMenu').classList.toggle('hide');return}
 if(t.id==='drop'){$('#fRec').click();return}
 if(t.id==='bCam'){$('#fRecCam').click();return}
 if(t.dataset.abrir){e.preventDefault();curId=t.dataset.abrir;render();return}
 if(t.id==='bNuevo'){const n=blankCiclo();if(ciclos[n.id]&&!ciclos[n.id].borrado){curId=n.id}else{ciclos[n.id]=n;curId=n.id;await saveC(n)}location.hash='recomendacion';render();return}
 if(t.id==='bBlanco'){if(!c||!editable(c)){const n=blankCiclo();await saveC(n);curId=n.id}location.hash='recomendacion';render();return}
 if(t.id==='bAddP'){c.productos.push({id:uid(),nombre:'',ing:'',u:'LTS',dosis:0,avion:true,dron:false,cat:'fungicida',plan:'',sgtk:true});await saveC(c);render();return}
 if(t.dataset.delp){c.productos=c.productos.filter(p=>p.id!==t.dataset.delp);await saveC(c);render();return}
 if(t.id==='bAddH'){c.haciendas.push({id:uid(),nombre:'',ciclo:'',hasTotal:0,hasDron:0,hasAvion:0,fecha:c.fecha,frec:''});await saveC(c);render();return}
 if(t.dataset.delh){c.haciendas=c.haciendas.filter(h=>h.id!==t.dataset.delh);await saveC(c);render();return}
 if(t.id==='bAddProvA'){if(!(await ask('<h3>Nuevo proveedor</h3><label>Nombre<input id="nPv" autocapitalize="characters"></label>','Agregar')))return;const nv=(($('#nPv')||{}).value||'').trim().toUpperCase();if(nv&&!scfg.proveedores.includes(nv)){scfg.proveedores.push(nv);touchScfg();render()}return}
 if(t.dataset.adelprov!==undefined){const i=+t.dataset.adelprov;if(!(await ask(`<p>¿Quitar a <b>${esc(scfg.proveedores[i])}</b> de la lista?</p>`,'Quitar','bad')))return;scfg.proveedores.splice(i,1);touchScfg();render();return}
 if(t.dataset.quitu){const u=cfg.users.find(x=>x.id===t.dataset.quitu);if(!u)return;if(!(await ask(`<h3>Quitar a ${esc(u.nombre)}</h3><p>Ya no podrá entrar a Sigatoka Cotizaciones. Su historial en los ciclos se conserva y se le puede volver a dar acceso.</p>`,'Quitar','bad')))return;
  scfg.permisos=scfg.permisos||{};scfg.permisos[u.id]={};touchScfg();toast(u.nombre+' ya no tiene acceso');render();return}
 if(t.id==='bEditar'){if(editId===c.id){editId=null;toast('Edición terminada');render();return}
  if(!(await ask(`<h3>Editar ciclo ${esc(c.ciclo)} · ${esc(c.anio)}</h3><p>Podrá cambiar haciendas, productos, dosis, precios y proveedores sin perder la aprobación. Los Excel ya llenados no cambian hasta que presione «Volver a llenar Excel».</p>`,'✏️ Editar')))return;
  editId=c.id;log(c,'Edición abierta');await saveC(c);toast('Modo edición: cuando termine toque ✓');render();return}
 if(t.id==='bBorrar'){if(!(await ask(`<h3>Eliminar ciclo ${esc(c.ciclo)} · ${esc(c.anio)}</h3><p>Se borra con todos sus precios para todos los usuarios. Los Excel ya llenados no se tocan.</p>`,'Eliminar','bad')))return;c.borrado=true;await saveC(c);pickDefault();render();return}
 if(t.id==='bAddPv'){c.proveedores.push('PROVEEDOR '+(c.proveedores.length+1));await saveC(c);render();return}
 if(t.dataset.delpv){const i=+t.dataset.delpv,pv=c.proveedores[i];if(!(await ask(`<p>¿Quitar a <b>${esc(pv)}</b> y sus precios de este ciclo?</p>`,'Quitar','bad')))return;c.proveedores.splice(i,1);for(const pid in c.precios)delete c.precios[pid][pv];await saveC(c);render();return}
 if(t.id==='bBuzon'){await buscarBuzon(c);return}
 if(t.id==='bCorreo'){await abrirCorreo(c);return}
 if(t.id==='bProf'||t.id==='bProfFoto'){const f=$(t.id==='bProf'?'#fProv':'#fProvCam');f.dataset.i='-1';f.value='';f.click();return}
 if(t.dataset.leer){const f=$('#fProv');f.dataset.i=t.dataset.leer;f.value='';f.click();return}
 if(t.matches('td.pr')&&editable(c)&&e.target.tagName!=='INPUT'){const[pid,pv]=t.dataset.sug.split('|');c.sugerido=c.sugerido||{};if(c.sugerido[pid]===pv)delete c.sugerido[pid];else c.sugerido[pid]=pv;await saveC(c);render();return}
 if(t.id==='bSugBarato'){const k=calc(c);c.sugerido={};for(const p of c.productos){let b=null;for(const pv of c.proveedores){const v=k.price(p.id,pv);if(v&&(b===null||v<k.price(p.id,b)))b=pv}if(b)c.sugerido[p.id]=b}await saveC(c);render();return}
 if(t.id==='bEnviarAprob'){const sinP=c.productos.filter(p=>!esAceite(p)&&!c.proveedores.some(pv=>num((c.precios[p.id]||{})[pv])));if(sinP.length&&!(await ask(`<p>Sin precios: <b>${esc(sinP.map(p=>p.nombre).join(', '))}</b>. ¿Enviar igual?</p>`,'Enviar')))return;
  c.estado='por_aprobar';c.ganador=Object.assign({},c.ganador||{},c.sugerido||{});c.notaGerencia='';log(c,'Enviado a gerencia');learn(c);await saveC(c);syncSoon(100);toast('Enviado. La gerencia lo ve en «Aprobación».');await correoGerencia(c);location.hash='aprobar';return}
 if(t.id==='bAplicarReco'){const R=recomendar(c);c.ganador=c.ganador||{};for(const pid in R)c.ganador[pid]=R[pid].pv;await saveC(c);render();toast('Elegido lo recomendado. Revise y apruebe.');return}
 if(t.id==='bNuevoUsr'){formUsuario();return}
 if(t.dataset&&t.dataset.secu){formSecciones(t.dataset.secu);return}
 if(t.id==='bAnularPases'){if(!(await ask('<p>¿Anular todos los enlaces sin contraseña enviados a gerencia? Dejarán de funcionar en equipos nuevos.</p>','Anular','bad')))return;try{const n=await anularPases();toast(n?`${n} enlace(s) anulados`:'No había enlaces activos')}catch(e){toast('No se pudo: '+e.message,true)}return}
 if(t.dataset.pwu){formUsuario(cfg.users.find(u=>u.id===t.dataset.pwu));return}
 if(t.id==='bCopiaLink'){try{await navigator.clipboard.writeText(linkGer());toast('Enlace copiado')}catch(e){toast(linkGer())}return}
 if(t.dataset.gan){const[pid,pv]=t.dataset.gan.split('|');c.ganador=c.ganador||{};c.ganador[pid]=pv;await saveC(c);render();return}
 if(t.id==='bAprobar'){const k=calc(c);if(!(await ask(`<h3>Aprobar ciclo ${esc(c.ciclo)}</h3><p>${c.productos.map(p=>`${esc(p.nombre)}: <b>${esc(c.ganador[p.id])}</b>`).join('<br>')}</p><p>Costo del ciclo <b>${usd(k.total)}</b> · Sigatoka <b>${usd(k.haSg)}/ha</b></p>`,'✓ Aprobar','ok')))return;
  c.estado='aprobado';c.aprobadoPor=me.nombre;c.aprobadoEn=Date.now();log(c,'Aprobado');await saveC(c);syncSoon(100);planInterno(c);toast('Aprobado. La cotización quedó llena.');location.hash='cotizacion';return}
 if(t.id==='bDevolver'){if(!(await ask('<h3>Devolver a compras</h3><textarea id="tNota" rows="3" placeholder="Qué hay que revisar"></textarea>','Devolver','bad')))return;c.notaGerencia=($('#tNota')||{}).value||'';c.estado='devuelto';log(c,'Devuelto: '+c.notaGerencia);await saveC(c);syncSoon(100);render();return}
 if(t.id==='bReabrir'){if(!(await ask('<p>¿Reabrir? Vuelve a «Por aprobar». Si ya se llenó el Excel, al llenarlo otra vez se sobrescriben esas filas.</p>','Reabrir')))return;c.estado='por_aprobar';c.aprobadoPor=null;c.aprobadoEn=null;log(c,'Reabierto');await saveC(c);render();return}
 if(t.id==='bLlenar'){planInterno(c,true);return}
 if(t.id==='bBajarPlan'){abrirDescarga();return}
 if(t.id==='bFumigo'){yaFumigo();return}
 if(t.id==='bXlsx'){cotizacionXlsx(c).catch(x=>toast(x.message,true));return}
 if(t.id==='bPlanCon'){planConnect();return}
 if(t.id==='bAddCH'){scfg.haciendas.push({n:'',emp:'VIESFRUT',avion:'',dron:''});touchScfg();render();return}
 if(t.dataset.delch){scfg.haciendas.splice(+t.dataset.delch,1);touchScfg();render();return}
 if(t.dataset.delprod){delete scfg.productos[t.dataset.delprod];touchScfg();render();return}
});
document.addEventListener('keydown',e=>{if(e.key==='Enter'&&e.target.id==='drop')$('#fRec').click()});
document.addEventListener('click',e=>{if(!e.target.closest('#mMenu,#mMe'))$('#mMenu').classList.add('hide')});
document.addEventListener('change',async e=>{const t=e.target;const c=cur();const val=t.type==='checkbox'?t.checked:t.value;
 if(t.id==='selAnio'){const L=Object.values(ciclos).filter(x=>!x.borrado&&x.anio===+val).sort(ordC);curId=L[0]?L[0].id:null;render();return}
 if(t.id==='selCiclo'){curId=val||null;render();return}
 if((t.id==='fRec'||t.id==='fRecCam')&&t.files[0]){leerRecomendacion(t.files[0]);t.value='';return}
 if((t.id==='fProv'||t.id==='fProvCam')&&t.files[0]){leerProforma(t.files[0],t.dataset.i==null?-1:+t.dataset.i);t.value='';return}
 if(t.dataset.perm){const[uidv,k]=t.dataset.perm.split('|');scfg.permisos=scfg.permisos||{};(scfg.permisos[uidv]=scfg.permisos[uidv]||{})[k]=t.checked;touchScfg();return}
 if(t.id==='aProv'){scfg.proveedores=val.split(/[,\n]/).map(s=>s.trim().toUpperCase()).filter(Boolean);touchScfg();return}
 if(t.id==='aOtroUsr'&&val){scfg.permisos=scfg.permisos||{};scfg.permisos[val]={ver:true};touchScfg();toast('Acceso dado: marque sus permisos');render();return}
 if(t.id==='aTasa'){scfg.tasa=num(val);touchScfg();return}
 if(t.id==='aOpA'||t.id==='aOpD'||t.id==='aOpAc'){scfg.operacion[t.id==='aOpA'?'avion':t.id==='aOpD'?'dron':'aceite']=num(val);touchScfg();return}
 if(t.dataset.amail!==undefined){const pv=t.dataset.amail;scfg.provCond=scfg.provCond||{};scfg.provCond[pv]=Object.assign({},scfg.provCond[pv],{email:String(val).replace(/[;\s]+/g,',').replace(/,+/g,',').replace(/^,|,$/g,'').toLowerCase()});touchScfg();return}
 if(t.dataset.aplazo!==undefined){const pv=t.dataset.aplazo;scfg.provCond=scfg.provCond||{};scfg.provCond[pv]=Object.assign({},scfg.provCond[pv],{plazo:num(val)});touchScfg();return}
 if(t.dataset.aprov!==undefined){const i=+t.dataset.aprov,old=scfg.proveedores[i],nv=String(val).trim().toUpperCase();if(!nv||nv===old){render();return}scfg.proveedores[i]=nv;scfg.provCond=scfg.provCond||{};if(scfg.provCond[old]){scfg.provCond[nv]=scfg.provCond[old];delete scfg.provCond[old]}touchScfg();render();return}
 if(t.id==='regC'||t.id==='regU'||t.id==='regD'){if(t.id==='regC')regC=val;else if(t.id==='regU')regU=val;else regD=+val;render();return}
 if(t.id==='aGerUser'){scfg.gerUser=val;touchScfg();return}
 if(t.id==='aMailCc'){scfg.mailCc=listaMails(val).join(', ');touchScfg();render();return}
 if(t.id==='aMailGer'){scfg.mailGer=String(val).replace(/[;\s]+/g,',').replace(/,+/g,', ').replace(/^, |, $/g,'').toLowerCase();touchScfg();render();return}
 if(t.id==='aPlan'||t.id==='aCot'||t.id==='aResp'){scfg[{aPlan:'planPath',aCot:'cotPath',aResp:'respaldos'}[t.id]]=val.trim();touchScfg();return}
 if(t.closest('tr[data-ch]')){const f=t.dataset.f;scfg.haciendas[+t.closest('tr').dataset.ch][f]=f==='n'?val.toUpperCase().trim():(f==='ha'||f==='dr')?num(val):val.trim();touchScfg();if(f==='ha'||f==='dr')render();return}
 if(!c)return;
 if(t.dataset.pfecha!==undefined){const hoja=t.dataset.pfecha;if(!/^\d{4}-\d{2}-\d{2}$/.test(val)){render();return}
  const{out}=filasPlan(c);const r0=out.find(o=>o.hoja===hoja);if(!r0){render();return}c.fumigado=c.fumigado||{};const fu=c.fumigado[hoja];
  if(fu)fu.fecha=val;else(c.fechas=c.fechas||{})[hoja]=val;
  const lineas=[];if(c.excel&&planOn()){try{await marcarPlan(c,[{hoja,hacienda:r0.hacienda,fecha:val,modo:fu?'hecho':'prog'}],lineas)}catch(e){lineas.push('ERROR plan: '+String(e.message).slice(0,200))}
   c.excel=Object.assign({},c.excel,{lineas:lineas.concat((c.excel.lineas)||[]).slice(0,60)})}
  log(c,'Fecha cambiada: '+hoja+' '+fdl(val));await saveC(c);syncSoon(200);render();
  const err=lineas.some(l=>/^ERROR/.test(l));toast(err?'Fecha guardada, pero hubo problemas en el plan: revise el detalle.':'Fecha actualizada: '+hoja+' '+fdl(val)+' (semana '+isoWeek(val)+')',err);return}
 if(t.dataset.ap!==undefined){const[pid,hn]=t.dataset.ap.split('|');const p=c.productos.find(x=>x.id===pid);if(!p)return;const ks=[hn+'|avion',hn+'|dron'];p.no=(p.no||[]).filter(x=>!ks.includes(x));if(!t.checked)p.no.push(...ks);if(!p.no.length)delete p.no;
  log(c,`${p.nombre} ${t.checked?'se aplica':'no se aplica'} en ${hn} (avión y dron)`);await saveC(c);render();return}
 if(t.closest('tr[data-p]')){const p=c.productos.find(x=>x.id===t.closest('tr').dataset.p);const f=t.dataset.f;p[f]=f==='dosis'?num(val):val;if(f==='cat')p.catMan=true;
  if(f==='nombre'){p.nombre=String(val).toUpperCase().trim();const d=scfg.productos[norm(val)];if(d)Object.assign(p,{ing:p.ing||d.ing,cat:d.cat,plan:d.plan,sgtk:d.sgtk,u:d.u});else{const nd=prodDef(p.nombre,p.ing);if(!p.plan)p.plan=nd.plan;if(!p.catMan){p.cat=nd.cat;if(nd.cat==='aceite')p.u='GLS'}}if(p.nombre)toast(`${p.nombre}: ${CATS[p.cat]||p.cat}${d?'':' (detectado)'} · si no es así, cambie el tipo`)}
  if(f==='ing'){p.ing=String(val).toUpperCase().trim();if(!p.nombre){const d=prodDef('',p.ing);if(d.nombre){p.nombre=d.nombre;Object.assign(p,{cat:d.cat,plan:d.plan,sgtk:d.sgtk,u:d.u})}}if(!p.catMan&&!scfg.productos[norm(p.nombre)]){p.cat=clasificar(p.nombre,p.ing);toast(`${p.nombre||'Producto'}: ${CATS[p.cat]} (detectado por el ingrediente)`)}}
  await saveC(c);render();return}
 if(t.closest('tr[data-h]')){const h=c.haciendas.find(x=>x.id===t.closest('tr').dataset.h);const f=t.dataset.f;
  if(f==='nombre'){const d=matchHac(val);h.nombre=d?d.n:String(val).toUpperCase()}else if(f==='fecha')h.fecha=val;else{h[f]=num(val);if(f==='hasTotal'||f==='hasDron')h.hasAvion=Math.max(0,+(num(h.hasTotal)-num(h.hasDron)).toFixed(2))}
  await saveC(c);render();return}
 if(t.id==='cCiclo'||t.id==='cAnio'){const a=t.id==='cAnio'?num(val):c.anio,n=t.id==='cCiclo'?num(val):c.ciclo;if(!a||!n){render();return}if(!(await cambiarId(c,a,n)))render();else render();return}
 if(t.id==='cFecha'){c.fecha=val;for(const h of c.haciendas)if(!h.fecha)h.fecha=val;await saveC(c);render();return}
 if(t.id==='opA'||t.id==='opD'||t.id==='opAc'){c.operacion[t.id==='opA'?'avion':t.id==='opD'?'dron':'aceite']=num(val);fijarAceite(c);await saveC(c);render();return}
 if(t.dataset.cond){const[pv,f]=t.dataset.cond.split('|');c.cond=c.cond||{};const o=c.cond[pv]=Object.assign({},c.cond[pv]);if(f!=='ben')return;o.ben=String(val).trim();await saveC(c);render();return}
 if(t.dataset.precio){const[pid,pv]=t.dataset.precio.split('|');(c.precios[pid]=c.precios[pid]||{})[pv]=num(val);await saveC(c);render();return}
 if(t.dataset.pv!==undefined){renameProv(c,+t.dataset.pv,String(val).toUpperCase().trim());await saveC(c);render();return}
 if(t.dataset.pedir){const[pid,emp]=t.dataset.pedir.split('|');c.pedir=c.pedir||{};const o=(c.pedir[pid]=c.pedir[pid]||{});if(String(val).trim()==='')delete o[emp];else o[emp]=num(val);await saveC(c);render();return}
 if(t.dataset.saldo){const[pid,emp]=t.dataset.saldo.split('|');c.saldos=c.saldos||{};(c.saldos[pid]=c.saldos[pid]||{})[emp]=num(val);await saveC(c);render();return}
 if(t.dataset.pres){c.presentacion=c.presentacion||{};c.presentacion[t.dataset.pres]=num(val);await saveC(c);render();return}
});
document.addEventListener('dragover',e=>{const d=e.target.closest&&e.target.closest('.drop');if(d){e.preventDefault();d.classList.add('on')}});
document.addEventListener('dragleave',e=>{const d=e.target.closest&&e.target.closest('.drop');if(d)d.classList.remove('on')});
document.addEventListener('drop',e=>{const d=e.target.closest&&e.target.closest('.drop');if(d){e.preventDefault();d.classList.remove('on');const f=e.dataTransfer.files[0];if(f)leerRecomendacion(f)}});

/* ================= sesión ================= */
function showLogin(){document.body.classList.add('out');$('#lErr').textContent='';$('#lPass').value='';$('#lUser').value=localStorage.getItem('evl_lastUser')||'';setTimeout(()=>($('#lUser').value?$('#lPass'):$('#lUser')).focus(),60)}
$('#loginForm').onsubmit=async e=>{e.preventDefault();const err=m=>{$('#lErr').textContent=m};const usuario=$('#lUser').value.trim(),pw=$('#lPass').value;
 if(!crypto.subtle)return err('Abra la app desde su dirección https.');$('#lBtn').disabled=true;$('#lBtn').textContent='Entrando…';
 try{let u=await checkLocal(usuario,pw);
  if(!u||!dbxOn()){if(await bootEval())u=await checkLocal(usuario,pw)}
  if(navigator.onLine&&(!u||!dbxOn())){$('#lBtn').textContent='Conectando con la nube…';
   if(!dbxOn()){const j=await cloudJoin(usuario,pw);if(j!=='ok'&&!u)return err(j==='net'?'No se pudo llegar a la nube. Revise el internet.':j==='bad'?'Usuario o contraseña incorrectos':'Usuario no registrado: pida a un superusuario que lo cree en Ajustes.')}
   else{try{await pullCfg()}catch(x){}}u=await checkLocal(usuario,pw)}
  if(!u)return err(navigator.onLine||cfg.users.length?'Usuario o contraseña incorrectos':'Sin internet: la primera vez necesita señal.');
  if(!tienePerm(u)&&navigator.onLine&&dbxOn()){try{await syncScfg()}catch(x){}}
  if(!tienePerm(u))return err('Su usuario no tiene permiso para Sigatoka Cotizaciones. Pida a un superusuario que lo active en Ajustes.');
  enter(u)}finally{$('#lBtn').disabled=false;$('#lBtn').textContent='Entrar'}};
function enter(u){if(!/pase=/.test(location.hash)&&!entrandoPase)localStorage.removeItem('sgt_pase_exp');me=u;localStorage.setItem('sgt_sess',u.id);localStorage.setItem('evl_lastUser',u.usuario);document.body.classList.remove('out');applyMe();if(!curId)pickDefault();render();syncSoon(600)}
function applyMe(){const ini=String(me.nombre||me.usuario||'?').split(/\s+/).filter(Boolean).slice(0,2).map(w=>w[0]).join('').toUpperCase();
 const rol=esSuper(me)?'Superusuario':can('aprobar')&&can('compras')?'Compras y gerencia':can('aprobar')?'Gerencia':can('compras')?'Compras':'Consulta';
 $('#meName').textContent=$('#mName').textContent=me.nombre;$('#meRole').textContent=$('#mRole').textContent=rol;$('#ava').textContent=$('#ava2').textContent=ini}
function logout(){$('#mMenu').classList.add('hide');me=null;localStorage.removeItem('sgt_sess');localStorage.removeItem('sgt_pase_exp');showLogin()}
$('#bLogout').onclick=logout;$('#bLogout2').onclick=logout;
const doSync=async()=>{$('#mMenu').classList.add('hide');cfg.cfgRev=null;if(!scfg.dirty)scfg.rev=null;await syncNow(true);try{const r=await navigator.serviceWorker?.getRegistration();if(r)await r.update()}catch(e){}};
$('#bSync').onclick=doSync;$('#bSync2').onclick=doSync;

/* instalar */
let instEv=null;const standalone=()=>matchMedia('(display-mode: standalone)').matches||navigator.standalone===true;
const instUI=()=>document.querySelectorAll('.bInstall').forEach(b=>b.classList.toggle('hide',standalone()));
addEventListener('beforeinstallprompt',e=>{e.preventDefault();instEv=e;instUI()});
document.addEventListener('click',async e=>{if(!e.target.closest('.bInstall'))return;e.preventDefault();if(instEv){instEv.prompt();instEv=null;return}$('#instdlg').showModal()});
$('#instClose').onclick=()=>$('#instdlg').close();

addEventListener('hashchange',render);
addEventListener('online',()=>syncSoon(500));addEventListener('offline',()=>netUI());
document.addEventListener('visibilitychange',()=>{if(document.visibilityState==='visible'&&me)syncSoon(400)});
setInterval(()=>{if(me&&!DBX.busy)syncNow(false)},45000);

{const e=$('#lScene');if(e)e.outerHTML=escena()}
(async()=>{const c=await DB.get('kv','cfg');if(c)cfg=Object.assign(cfg,c);const s=await DB.get('kv','scfg');if(s)scfg=Object.assign(JSON.parse(JSON.stringify(SCFG0)),s);
 for(const x of await DB.all('ciclos'))ciclos[x.id]=x;
 if(!cfg.users.length||!dbxOn())await bootEval();instUI();netUI();
 if(/pase=/.test(location.hash)){const pz=await entrarConPase();if(pz){instUI();if('serviceWorker' in navigator)navigator.serviceWorker.register('sw.js').catch(()=>{});return}}
 const pexp=+localStorage.getItem('sgt_pase_exp')||0;if(pexp&&Date.now()>pexp){localStorage.removeItem('sgt_pase_exp');localStorage.removeItem('sgt_sess')}
 const sid=localStorage.getItem('sgt_sess');const u=sid&&cfg.users.find(x=>x.id===sid&&x.act!==false);
 if(u&&tienePerm(u)){me=u;document.body.classList.remove('out');applyMe();pickDefault();render();syncSoon(800);await planCallback()}else showLogin();
 if('serviceWorker' in navigator){const had=!!navigator.serviceWorker.controller;navigator.serviceWorker.register('sw.js').catch(()=>{});navigator.serviceWorker.addEventListener('controllerchange',()=>{if(had)location.reload()})}
 if(navigator.storage&&navigator.storage.persist)navigator.storage.persist().catch(()=>{})})();
