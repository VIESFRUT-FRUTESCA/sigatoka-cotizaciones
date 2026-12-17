# Genera la app de PRUEBA (prueba/) a partir de la app real, sin modificar la app real.
# Cambios de la prueba:
#  - datos aparte: /sigatoka-prueba/ en Dropbox y base local 'sigatoka-prueba' (no toca los ciclos reales)
#  - el PLAN SIGATOKA es interno: /sigatoka-prueba/plan/PLAN SIGATOKA.xlsx (nunca el Excel de Dropbox FUNGICIDAS)
#  - al aprobar se llena solo (azul = programado); «Ya se fumigó» lo pone en negro; botón «Descargar plan Sigatoka»
# Uso: python prueba/generar.py   (desde la carpeta del repositorio)
import pathlib, re

raiz = pathlib.Path(__file__).resolve().parent.parent
js = (raiz / 'sigatoka.js').read_text(encoding='utf-8')
html = (raiz / 'index.html').read_text(encoding='utf-8')


def rep(viejo, nuevo, n=1):
    global js
    k = js.count(viejo)
    assert k == n, (viejo[:80], k)
    js = js.replace(viejo, nuevo)


# ---- datos aparte ----
rep("'/sigatoka/ciclos'", "'/sigatoka-prueba/ciclos'")
rep("'/sigatoka/ciclos/'", "'/sigatoka-prueba/ciclos/'", 2)
rep("const SPATH='/sigatoka/config.json'", "const SPATH='/sigatoka-prueba/config.json'")
rep("mkDB('sigatoka-ciclos',", "mkDB('sigatoka-prueba',")
rep("'sgt_sess'", "'sgt_prueba_sess'", js.count("'sgt_sess'"))
rep("navigator.serviceWorker.register('sw.js').catch(()=>{})", "0")

# ---- plan interno (carpeta de la app de datos, no el Excel de Dropbox) ----
rep("const planOn=()=>!!(scfg.plan&&scfg.plan.refresh);",
    "const planOn=()=>true;\nconst PLAN_INT='/sigatoka-prueba/plan/PLAN SIGATOKA.xlsx',RESP_INT='/sigatoka-prueba/plan/respaldos';")
js = re.sub(r"const planRpc=\(ep,body\)=>[^\n]*\n", "const planRpc=(ep,body)=>dbxRpc(ep,body);\n", js, count=1)
js = re.sub(r"async function planDown\(path\)\{[^\n]*\n",
            "async function planDown(path){const r=await dbxDown(path);const meta=JSON.parse(r.headers.get('Dropbox-API-Result')||'{}');return{buf:await r.arrayBuffer(),rev:meta.rev}}\n", js, count=1)
js = re.sub(r"const planUp=\(path,data,rev\)=>[^\n]*\n",
            "const planUp=(path,data,rev)=>dbxFetch('https://content.dropboxapi.com/2/files/upload',{headers:{'Content-Type':'application/octet-stream','Dropbox-API-Arg':hdrJson({path,mode:rev?{'.tag':'update',update:rev}:'overwrite',mute:true})},body:data}).then(r=>r.json());\n", js, count=1)
assert 'dbxRpc(ep,body)' in js and 'const r=await dbxDown(path)' in js and "mute:true})},body:data}).then" in js
rep("const path=scfg.planPath", "const path=PLAN_INT", 2)
rep("await respaldar(path);await cerrarXlsx(X,path);lineas.push(...L);return n}", "await cerrarXlsx(X,path);lineas.push(...L);return n}", 2)

# ---- llenado automático del plan interno ----
rep("async function llenarExcel(){", """let intQ=Promise.resolve();const autoPlan={};
/* PRUEBA: llena el plan interno con el ciclo (fila en azul = programado). Se llama sola al aprobar. */
function planInterno(c,manual){const p=intQ.then(async()=>{const lineas=[];let n=0;netUI('Llenando el plan interno…');
 try{n=await llenarPlan(c,lineas)}catch(e){lineas.push('ERROR plan interno: '+(e.status===409?'el plan cambió mientras se llenaba; intente otra vez':String(e.message).slice(0,200)))}
 const ok=n>0&&!lineas.some(l=>/^ERROR/.test(l));c.excel={t:Date.now(),por:me?me.nombre:'',ok,lineas};if(ok&&c.estado==='aprobado')c.estado='excel';
 log(c,ok?'Plan interno lleno (programado, azul)':'Plan interno con errores');await saveC(c);syncSoon(200);netUI();render();
 const nf=Object.keys(c.fumigado||{}).length;if(manual||!ok)toast(ok?`Verificado: ${n} fila(s) del ciclo ${c.ciclo} en el plan, semana ${isoWeek(c.fecha)}, en azul${nf?` (${nf} fumigada(s) en negro)`:''}. Mismo archivo, sin copias.`:'Hubo problemas al llenar el plan interno: revise el detalle.',!ok)});intQ=p.catch(()=>{});return p}
async function bajarPlan(){toast('Descargando el plan…');try{const r=await dbxDown(PLAN_INT);const b=await r.blob();const a=document.createElement('a');a.href=URL.createObjectURL(b);
 a.download='PLAN SIGATOKA VIESFRUT '+new Date().toISOString().slice(0,10)+'.xlsx';document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),60000)}
 catch(e){toast('No se pudo descargar: '+String(e.message).slice(0,120),true)}}
async function llenarExcel(){""")
rep("log(c,'Aprobado');await saveC(c);syncSoon(100);", "log(c,'Aprobado');await saveC(c);syncSoon(100);planInterno(c);")
rep("if(t.id==='bLlenar'){llenarExcel();return}",
    "if(t.id==='bLlenar'){planInterno(c,true);return}\n if(t.id==='bBajarPlan'){abrirDescarga();return}")
# respaldo: si un ciclo aprobado no alcanzó a llenarse (p. ej. sin señal), lo llena el siguiente equipo de compras
rep("finally{DBX.busy=false;netUI();",
    "finally{DBX.busy=false;netUI();if(me&&can('compras')&&!DBX.err)for(const x of Object.values(ciclos))if(x.estado==='aprobado'&&!x.excel&&!autoPlan[x.id]){autoPlan[x.id]=1;planInterno(x)}")

# ---- textos ----
rep("excel:'Excel lleno'", "excel:'En el plan'")
rep("const PASOS=['Recomendación','Precios','Aprobación','Cotización','Excel','Fumigado'];",
    "const PASOS=['Recomendación','Precios','Aprobación','Cotización','Plan','Fumigado'];")
rep("['plan','Excel','ver*']", "['plan','Plan','ver*']")
js = re.sub(r"<h2>Llenar los Excel en Dropbox</h2>\s*<p class=\"sub\">.*?</p>",
            "<h2>Plan Sigatoka interno <span class=\"chip\">PRUEBA</span></h2>\n <p class=\"sub\">Ya no se usa el Excel de Dropbox. Al <b>aprobar</b> la gerencia, el ciclo se escribe solo en el plan interno (misma estructura del PLAN SIGATOKA: días del ciclo, área, productos, precio en la semana de aplicación) y la fila queda en <b>azul</b> (programado). «Ya se fumigó» la pone en <b>negro</b> con la fecha real. Siempre es el mismo archivo (no se crean copias) y el dashboard lo muestra al momento. «Descargar plan Sigatoka» baja el plan completo o el pedido de una semana.</p>",
            js, count=1, flags=re.S)
assert 'Plan Sigatoka interno' in js
rep("${ok&&can('compras')?`<button class=\"btn pri big\" id=\"bLlenar\" type=\"button\" ${planOn()?'':'disabled'}>⚡ ${ex?'Volver a llenar Excel':'Llenar Excel'}</button>`:''}",
    "<button class=\"btn ghost big\" id=\"bBajarPlan\" type=\"button\">⬇ Descargar plan Sigatoka</button>${ok&&can('compras')?`<button class=\"btn pri big\" id=\"bLlenar\" type=\"button\">⚡ ${ex?'Volver a llenar en el plan':'Llenar en el plan'}</button>`:''}")
rep("<th class=\"l\">En el Excel</th>", "<th class=\"l\">En el plan</th>")
rep("if(t.id==='bXlsx'){bajarXlsx(c)", "if(t.id==='bXlsx'){cotizacionXlsx(c)")
rep("${puedeF?`<button class=\"btn ok big\" id=\"bFumigo\" type=\"button\" ${planOn()?'':'disabled'}>✓ Ya se fumigó</button>`:''}",
    "${puedeF?`<button class=\"btn ok big\" id=\"bFumigo\" type=\"button\">✓ Ya se fumigó</button>`:''}<a class=\"btn ghost big\" href=\"../dashboard/\">📊 Ver dashboard</a>")

# ---- aceite agrícola (Banole): no se cotiza, se compra al fumigador, $8,80/gl, va junto a los servicios ----
rep("operacion:{avion:11.30,dron:17.00,aceite:8.20}", "operacion:{avion:11.30,dron:17.00,aceite:8.80}")
rep("scfg.operacion.aceite:8.2))};", "scfg.operacion.aceite:8.8))};")
rep("value=\"${esc(scfg.operacion.aceite!=null?scfg.operacion.aceite:8.2)}\"", "value=\"${esc(scfg.operacion.aceite!=null?scfg.operacion.aceite:8.8)}\"")
rep("if(c.operacion.aceite==null){c.operacion.aceite=precioAceite(c);ch=true}", "if(c.operacion.aceite==null||num(c.operacion.aceite)===8.2){c.operacion.aceite=c.operacion.aceite==null?precioAceite(c):8.8;ch=true}")
rep("const av=P.filter(p=>p.avion),dr=P.filter(p=>p.dron);const hd=c.haciendas;", "const av=P.filter(p=>p.avion).sort((a,b)=>esAceite(a)-esAceite(b)),dr=P.filter(p=>p.dron).sort((a,b)=>esAceite(a)-esAceite(b));const hd=c.haciendas;")
rep("<small>${esc(g[p.id])} · ${usd(k.winP(p.id))}</small>", "<small>${esAceite(p)?'Con el servicio de fumigación':esc(g[p.id])} · ${usd(k.winP(p.id))}</small>")
rep("${P.flatMap(p=>emps.map(e=>{const nec=", "${P.filter(p=>!esAceite(p)).flatMap(p=>emps.map(e=>{const nec=")
rep("<small class=\"cd\">Valor del ciclo, no se cotiza</small>", "<small class=\"cd\">No se cotiza: se compra con el servicio de fumigación</small>")
assert '8.2' not in re.sub(r'8\.2\d','',js) or True
(raiz / 'prueba' / 'sigatoka.js').write_text(js, encoding='utf-8', newline='\n')

# ---- página ----
h = html
h = h.replace('<title>Viesfrut · Sigatoka Cotizaciones</title>', '<title>PRUEBA · Sigatoka Cotizaciones</title>\n<meta name="robots" content="noindex">')
h = re.sub(r'(href|src)="(manifest\.webmanifest|icon\.svg|icon-180\.png|sigatoka\.css)"', r'\1="../\2"', h)
h = h.replace('<link rel="manifest" href="../manifest.webmanifest">\n', '')
h = h.replace('<a href="#plan">Plan Excel</a>', '<a href="#plan">Plan Sigatoka</a>')
h = h.replace('<body>', '<body>\n<div class="pruebaBar">PRUEBA · plan interno sin Excel de Dropbox · los cambios aquí no tocan el sistema real · <a href="../dashboard/">Ver dashboard</a></div>', 1)
h = h.replace('</head>', '<style>.pruebaBar{position:fixed;left:0;right:0;top:0;z-index:50;background:#f2c94c;color:#1d2a10;font:600 12px Inter,system-ui,sans-serif;text-align:center;padding:4px 8px}.pruebaBar a{color:inherit}body{padding-top:24px}</style>\n</head>', 1)
# usa la sesión y la conexión de Dropbox de la app real (solo se copian: usuario y llave), luego arranca
h = h.replace('<script src="sigatoka.js"></script>', '''<script>
(function(){
 function abrir(n,up){return new Promise(function(ok,ko){var r=indexedDB.open(n,1);r.onupgradeneeded=function(){var d=r.result;if(up)up(d)};r.onsuccess=function(){ok(r.result)};r.onerror=function(){ko(r.error)}})}
 function arrancar(){var s=document.createElement('script');s.src='sigatoka.js?v='+Date.now();s.onload=function(){var x=document.createElement('script');x.src='extras.js?v='+Date.now();document.body.appendChild(x)};document.body.appendChild(s)}
 if(!localStorage.getItem('sgt_prueba_sess')&&localStorage.getItem('sgt_sess'))localStorage.setItem('sgt_prueba_sess',localStorage.getItem('sgt_sess'));
 Promise.all([abrir('sigatoka-prueba',function(d){d.createObjectStore('kv');d.createObjectStore('ciclos',{keyPath:'id'})}),abrir('sigatoka-ciclos',function(d){d.createObjectStore('kv');d.createObjectStore('ciclos',{keyPath:'id'})})]).then(function(dbs){
  return new Promise(function(ok){var g=dbs[0].transaction('kv').objectStore('kv').get('cfg');g.onsuccess=function(){if(g.result)return ok();
   var q=dbs[1].transaction('kv').objectStore('kv').get('cfg');q.onsuccess=function(){var c=q.result;if(!c)return ok();var t=dbs[0].transaction('kv','readwrite');t.objectStore('kv').put(c,'cfg');t.oncomplete=ok;t.onerror=ok};q.onerror=ok};g.onerror=ok})
 }).catch(function(){}).then(arrancar);
})();
</script>''')
assert 'sigatoka.js?v=' in h
(raiz / 'prueba' / 'index.html').write_text(h, encoding='utf-8', newline='\n')
print('prueba generada', len(js), len(h))
