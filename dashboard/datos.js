/* El mismo dashboard del Programa de Sigatoka, pero con los datos del sistema Sigatoka Cotizaciones
 * (ciclos guardados en Dropbox por la app) en lugar del Excel PLAN SIGATOKA.
 * No escribe nada: ni en el Excel, ni en el dashboard original, ni en los ciclos.
 * Usa los datos del sistema (/sigatoka): los ciclos que ya estaban en el PLAN SIGATOKA salen tal cual
 * (/sigatoka/plan/dashboard-base.json, mismos registros que mostraba el dashboard); los ciclos nuevos salen del sistema. */
(function () {
  'use strict';
  var DBX_KEY = 'op9snb8kuor4s1r';
  // Nombre de cada hacienda como aparece en el dashboard actual
  var HAC = { 'PORVENIR': 'EL PORVENIR', 'M. AUXILIADORA': 'MA AUXILIADORA' };
  // en el plan anterior «SAN JUAN» era San Juan 3: se muestra con su nombre
  var HAC_BASE = { 'SAN JUAN': 'SAN JUAN 3' };
  var TIPO = { fungicida: 'Control SGTK', nematicida: 'Control Plagas', bioestimulante: 'Bioestimulante', micro: 'Microelementos', foliar: 'Microelementos', aceite: 'Oil', emulsificante: 'Coadyuvante' };
  // Ciclos que pueden tener «Real»: dentro de ellos solo cuenta lo que ya se fumigó (fila en negro); lo programado (azul) todavía no
  var REAL = { excel: 1, fumigado: 1 };

  var num = function (v) { v = parseFloat(String(v == null ? '' : v).replace(',', '.')); return isFinite(v) ? v : 0; };
  function isoWeek(s) {
    var p = String(s).split('-').map(Number), t = new Date(Date.UTC(p[0], p[1] - 1, p[2])), dn = t.getUTCDay() || 7;
    t.setUTCDate(t.getUTCDate() + 4 - dn); var y0 = new Date(Date.UTC(t.getUTCFullYear(), 0, 1));
    return Math.ceil(((t - y0) / 864e5 + 1) / 7);
  }

  /* ---------- lectura: sesión de la app Sigatoka Cotizaciones en este equipo ---------- */
  var DBN = 'sigatoka-ciclos';
  function idb() {
    return new Promise(function (res, rej) {
      var r = indexedDB.open(DBN, 1);
      r.onupgradeneeded = function () { var d = r.result; d.createObjectStore('kv'); d.createObjectStore('ciclos', { keyPath: 'id' }); };
      r.onsuccess = function () { res(r.result); }; r.onerror = function () { rej(r.error); };
    });
  }
  function idbGet(store, key) {
    return idb().then(function (d) { return new Promise(function (res, rej) {
      var q = key === undefined ? d.transaction(store).objectStore(store).getAll() : d.transaction(store).objectStore(store).get(key);
      q.onsuccess = function () { res(q.result); }; q.onerror = function () { rej(q.error); };
    }); });
  }
  var TOK = { t: null, exp: 0 };
  function token(cfg) {
    if (TOK.t && Date.now() < TOK.exp) return Promise.resolve(TOK.t);
    return fetch('https://api.dropboxapi.com/oauth2/token', { method: 'POST', body: new URLSearchParams({ grant_type: 'refresh_token', refresh_token: cfg.dbx.refresh, client_id: cfg.dbx.key || DBX_KEY }) })
      .then(function (r) { return r.json(); }).then(function (j) {
        if (!j.access_token) throw new Error('Sin acceso a Dropbox. Abra la app Sigatoka Cotizaciones e inicie sesión.');
        TOK.t = j.access_token; TOK.exp = Date.now() + ((j.expires_in || 14400) - 60) * 1000; return TOK.t;
      });
  }
  function rpc(cfg, ep, body) {
    return token(cfg).then(function (t) {
      return fetch('https://api.dropboxapi.com/2/' + ep, { method: 'POST', headers: { Authorization: 'Bearer ' + t, 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
    }).then(function (r) { if (!r.ok) return r.text().then(function (x) { var e = new Error(x); e.status = r.status; throw e; }); return r.json(); });
  }
  function bajar(cfg, path) {
    return token(cfg).then(function (t) {
      return fetch('https://content.dropboxapi.com/2/files/download', { method: 'POST', headers: { Authorization: 'Bearer ' + t, 'Dropbox-API-Arg': JSON.stringify({ path: path }).replace(/[\u007f-￿]/g, function (c) { return '\\u' + ('000' + c.charCodeAt(0).toString(16)).slice(-4); }) } });
    }).then(function (r) { if (!r.ok) { var e = new Error('No se pudo bajar ' + path); e.status = r.status; throw e; } return r.json(); });
  }
  function listar(cfg) {
    return rpc(cfg, 'files/list_folder', { path: '/sigatoka/ciclos' }).then(function seguir(res, acc) {
      acc = (acc || []).concat(res.entries);
      return res.has_more ? rpc(cfg, 'files/list_folder/continue', { cursor: res.cursor }).then(function (r) { return seguir(r, acc); }) : acc;
    }).then(function (es) { return es.filter(function (e) { return e['.tag'] === 'file' && /\.json$/.test(e.name); }); });
  }

  var CACHE = { revs: {}, ciclos: {}, ppto: null, scfg: null };

  /* ---------- modo público (sin usuario): lee el resumen que publican los usuarios del sistema ----------
     Se publica solo lo que muestra el dashboard (serie, hacienda, ciclo, semana, tipo, producto, hectáreas, USD):
     nada de contraseñas, llaves, correos, proveedores ni precios por proveedor. */
  var PUB_PATH = '/sigatoka/publico/dashboard.json';
  var PUB_URL = window.__SGT_PUB_URL || 'publico.json';
  var Q = location.search;
  var PUBLICAR = /[?&]publicar\b/.test(Q);
  var modoPub = null;
  function esPublico() {
    if (modoPub !== null) return Promise.resolve(modoPub);
    if (/[?&](publico|ver)\b/.test(Q)) { modoPub = true; return Promise.resolve(true); }
    return idbGet('kv', 'cfg').then(function (cfg) {
      if (cfg && cfg.dbx && cfg.dbx.refresh) return false;
      return idbGet('ciclos').then(function (l) { return !(l && l.length); });
    }).catch(function () { return true; }).then(function (v) { modoPub = v; return v; });
  }
  function leerPublico() {
    if (!PUB_URL) return Promise.reject(new Error('El reporte público todavía no está disponible.'));
    return fetch(PUB_URL + (PUB_URL.indexOf('?') < 0 ? '?' : '&') + 't=' + Date.now(), { cache: 'no-store' })
      .then(function (r) { if (!r.ok) throw new Error('No se pudo cargar el reporte.'); return r.json(); });
  }
  var pubT = null;
  function publicar(d) {
    clearTimeout(pubT);
    pubT = setTimeout(function () {
      idbGet('kv', 'cfg').then(function (cfg) {
        if (!cfg || !cfg.dbx || !cfg.dbx.refresh) return;
        var limpio = { series: d.series, rows: d.rows, stamp: d.stamp, at: d.at, publicado: new Date().toISOString() };
        var firma = d.stamp + '|' + d.rows.length;
        if (localStorage.getItem('sgt_pub_firma') === firma) { if (PUBLICAR) avisarPadre(); return; }
        return token(cfg).then(function (t) {
          return fetch('https://content.dropboxapi.com/2/files/upload', { method: 'POST', headers: { Authorization: 'Bearer ' + t, 'Content-Type': 'application/octet-stream', 'Dropbox-API-Arg': JSON.stringify({ path: PUB_PATH, mode: 'overwrite', mute: true }) }, body: JSON.stringify(limpio) });
        }).then(function (r) { if (r.ok) localStorage.setItem('sgt_pub_firma', firma); avisarPadre(); });
      }).catch(function (e) { console.warn('publicar', e); avisarPadre(); });
    }, PUBLICAR ? 0 : 3000);
  }
  function avisarPadre() { try { if (PUBLICAR && parent !== window) parent.postMessage({ sgtPublicado: 1 }, location.origin); } catch (e) {} }
  function modoPublicoUI() {
    if (document.getElementById('pubCss')) return;
    var st = document.createElement('style'); st.id = 'pubCss';
    st.textContent = '#btnApp,#bBajarPlan,#bVolverApp,#pruebaAviso{display:none!important}';
    document.head.appendChild(st);
  }

  function cargarSistema() {
    return idbGet('kv', 'cfg').then(function (cfg) {
      if (cfg && cfg.dbx) return cfg;
      return null;
    }).then(function (cfg) {
      if (!cfg || !cfg.dbx || !cfg.dbx.refresh) {
        // sin sesión: usa la copia guardada por la app en este equipo
        return idbGet('ciclos').then(function (l) {
          if (!l || !l.length) throw new Error('Abra primero la app Sigatoka Cotizaciones en este equipo e inicie sesión.');
          l.forEach(function (c) { CACHE.ciclos[c.id] = c; }); return idbGet('kv', 'scfg').then(function (s) { CACHE.scfg = s; });
        });
      }
      return listar(cfg).then(function (es) {
        var pend = es.filter(function (e) { return CACHE.revs[e.name] !== e.rev; });
        var vivos = {}; es.forEach(function (e) { vivos[e.name.replace(/\.json$/, '')] = 1; });
        Object.keys(CACHE.ciclos).forEach(function (id) { if (!vivos[id]) delete CACHE.ciclos[id]; });
        var i = 0;
        function trabajador() {
          if (i >= pend.length) return Promise.resolve();
          var e = pend[i++];
          return bajar(cfg, e.path_lower).then(function (c) { c.id = e.name.replace(/\.json$/, ''); CACHE.ciclos[c.id] = c; CACHE.revs[e.name] = e.rev; }).then(trabajador);
        }
        var extra = [];
        if (!CACHE.ppto) extra.push(bajar(cfg, '/sigatoka/plan/dashboard-base.json').then(function (p) { CACHE.ppto = p; }).catch(function () { CACHE.ppto = { series: [], rows: [] }; }));
        if (!CACHE.scfg) extra.push(bajar(cfg, '/sigatoka/config.json').then(function (s) { CACHE.scfg = s; }).catch(function () {}));
        return Promise.all([trabajador(), trabajador(), trabajador(), trabajador(), trabajador(), trabajador()].concat(extra)).then(locales);
      });
    });
  }

  /* lo que la app guardó en este equipo y aún no llega a Dropbox (p. ej. «Ya se fumigó» recién marcado) se ve al instante */
  function locales() {
    return idbGet('ciclos').then(function (l) {
      (l || []).forEach(function (c) { var o = CACHE.ciclos[c.id]; if (!c.borrado && (!o || (+c.u || 0) > (+o.u || 0))) CACHE.ciclos[c.id] = c; });
    }).catch(function () {});
  }
  try { new BroadcastChannel('sigatoka').onmessage = function () { var b = document.getElementById('btnR'); if (b) b.click(); }; } catch (e) {}

  /* ---------- mismas filas que arma Apps Script desde el Excel ----------
     [serie, hacienda, ciclo, semana, tipo, producto, servicio(1/0), hectáreas, USD] */
  function construir() {
    var series = ((CACHE.ppto && CACHE.ppto.series) || []).slice();
    var rows = [];
    var idx = function (n) { var k = series.indexOf(n); if (k < 0) { series.push(n); k = series.length - 1; } return k; };
    var pp = (CACHE.ppto && CACHE.ppto.rows) || [];
    var cub = (CACHE.ppto && CACHE.ppto.cubiertos) || {};
    var origS = (CACHE.ppto && CACHE.ppto.series) || [];
    /* Ciclos que vienen del plan anterior (dashboard-base): por cada finca se comparan las hectáreas que el plan tenía
       como Real (filas de servicio) con lo que el sistema dice fumigado. Lo que el plan no tenía se completa desde el sistema
       (FALTA); si en el sistema una parte volvió a «programado» o su fecha no llega, esa finca no cuenta como real (NOREAL). */
    var hoyD = new Date(Date.now() - new Date().getTimezoneOffset() * 6e4).toISOString().slice(0, 10);
    var defs0 = (CACHE.scfg && CACHE.scfg.haciendas) || [];
    var baseHa = {}; // 'Real 2026|29|FINCA' -> [ha de cada servicio]
    pp.forEach(function (r) { if (!/^Real /.test(origS[r[0]]) || !r[6]) return; var k = origS[r[0]] + '|' + r[2] + '|' + (HAC_BASE[r[1]] || r[1]); (baseHa[k] = baseHa[k] || []).push(num(r[7])); });
    var NOREAL = {}, FALTA = {}, cerca = function (a, b) { return Math.abs(a - b) < 0.01; };
    Object.keys(CACHE.ciclos).forEach(function (id) {
      var c = CACHE.ciclos[id]; if (!c || c.borrado) return; var fu = c.fumigado || {};
      if ((cub[String(c.anio)] || []).indexOf(+c.ciclo) < 0) return;
      (c.haciendas || []).forEach(function (h) {
        var d = defs0.filter(function (x) { return x.n === h.nombre; })[0]; if (!d) return;
        var k = 'Real ' + c.anio + '|' + c.ciclo + '|' + (HAC[h.nombre] || h.nombre), bh = (baseHa[k] || []).slice();
        var modos = [['avion', num(h.hasAvion)], ['dron', num(h.hasDron)]].filter(function (m) { return m[1] > 0 && d[m[0]]; });
        var listo = function (m) { var x = fu[d[m[0]]]; return !!x && (x.fecha || h.fecha) <= hoyD; };
        if (modos.some(function (m) { return !listo(m); })) { NOREAL[k] = 1; }
        if (!bh.length) { modos.forEach(function (m) { if (listo(m)) FALTA[k + '|' + m[0]] = 1; }); return; }
        var falta = modos.reduce(function (a, m) { return a + m[1]; }, 0) - bh.reduce(function (a, x) { return a + x; }, 0);
        if (falta < 0.01) return;
        modos.forEach(function (m) { var i = bh.findIndex(function (x) { return cerca(x, m[1]); }); if (i >= 0) { bh.splice(i, 1); return; } if (m[1] <= falta + 0.01 && listo(m)) FALTA[k + '|' + m[0]] = 1; });
      });
    });
    pp.forEach(function (r) {
      var x = r.slice(); x[1] = HAC_BASE[x[1]] || x[1];
      if (NOREAL[origS[r[0]] + '|' + r[2] + '|' + x[1]]) return; x[0] = idx(origS[r[0]]); rows.push(x);
    });
    // precio real que tenía el plan para ese producto en ese ciclo (para ciclos importados sin precio)
    var nrm = function (x) { return String(x || '').toLowerCase().normalize('NFD').replace(/[^a-z0-9 ]/g, ' ').trim(); };
    function precioBase(serie, ciclo, nom, dosis) {
      var w = nrm(nom).split(' ')[0], u = 0, q = 0; if (!w || !dosis) return 0;
      pp.forEach(function (r) { if (origS[r[0]] !== serie || r[2] !== String(ciclo) || r[6] || nrm(r[5]).indexOf(w) !== 0) return; u += num(r[8]); q += num(r[7]) * dosis; });
      return q ? u / q : 0;
    }
    var sinPrecio = [];
    Object.keys(CACHE.ciclos).sort().forEach(function (id) {
      var c = CACHE.ciclos[id]; if (!c || c.borrado || !REAL[c.estado]) return;
      var cubierto = (cub[String(c.anio)] || []).indexOf(+c.ciclo) >= 0; // ciclo que ya venía del plan: se usa tal cual, y lo que falte sale del sistema
      var s = idx('Real ' + c.anio), op = c.operacion || (CACHE.scfg && CACHE.scfg.operacion) || {};
      var fu = c.fumigado || {}, defs = (CACHE.scfg && CACHE.scfg.haciendas) || [];
      (c.haciendas || []).forEach(function (h) {
        var d = defs.filter(function (x) { return x.n === h.nombre; })[0] || {}, hn = HAC[h.nombre] || h.nombre;
        [['avion', num(h.hasAvion)], ['dron', num(h.hasDron)]].forEach(function (m) {
          var modo = m[0], has = m[1]; if (has <= 0) return;
          if (cubierto && (NOREAL['Real ' + c.anio + '|' + c.ciclo + '|' + hn] || !FALTA['Real ' + c.anio + '|' + c.ciclo + '|' + hn + '|' + modo])) return; // ya viene del plan (o aún no es real)
          var hecho = d[modo] ? fu[d[modo]] : (c.estado === 'fumigado' ? { fecha: h.fecha } : null); if (!hecho) return; // todavía en azul: no es real
          var fh = hecho.fecha || h.fecha, hoy = new Date(Date.now() - new Date().getTimezoneOffset() * 6e4).toISOString().slice(0, 10);
          if (fh > hoy) return; // marcado, pero su fecha aún no llega: será real ese día
          var sem = isoWeek(fh);
          rows.push([s, hn, String(c.ciclo), sem, 'SERVICIO DE FUMIGACIÓN', modo === 'avion' ? 'Avión' : 'Drone', 1, has, +(has * num(op[modo])).toFixed(2)]);
          (c.productos || []).forEach(function (p) {
            if (!p[modo] || (p.no || []).indexOf(h.nombre + '|' + modo) >= 0) return;
            var pv = (c.ganador || {})[p.id], pr = num(((c.precios || {})[p.id] || {})[pv]) || precioBase('Real ' + c.anio, c.ciclo, p.plan || p.nombre, num(p.dosis));
            if (!pr && sinPrecio.indexOf(c.ciclo + ' ' + p.nombre) < 0) sinPrecio.push(c.ciclo + ' ' + p.nombre);
            var nom = String(p.plan || p.nombre), partes = nom.split(/\s*[·\/]\s*/);
            if (partes.length === 2) nom = modo === 'avion' ? partes[0] : partes[1];
            rows.push([s, hn, String(c.ciclo), sem, TIPO[p.cat] || 'Control SGTK', nom, 0, has, +(has * num(p.dosis) * pr).toFixed(2)]);
          });
        });
      });
    });
    window.__sinPrecio = sinPrecio;
    var firma = Object.keys(CACHE.ciclos).sort().map(function (k) { return k + ':' + (CACHE.ciclos[k].u || ''); }).join('|') + '#' + Object.keys(CACHE.revs).sort().map(function (k) { return CACHE.revs[k]; }).join('|');
    return { series: series, rows: rows, stamp: firma || String(rows.length), at: new Date().toISOString() };
  }

  /* ---------- funciones que el dashboard pide a Apps Script ---------- */
  var ULT = null;
  var LAYOUT = {"columnas_ocultas":[],"calculadas":[],"pestanas_ocultas":[],"metricas_dinamicas":["usd","ciclos"],"filtros_extra":["producto"],"filtros_ocultos":[]};
  var VISTAS0 = window.__SGT_VISTAS0 = [{"agrupar_por":"hacienda","series":["Real 2026","PPTO 2027"],"tipo":"barras","titulo":"Costo de Bioestimulante por Hacienda (Real 2026 vs PPTO 2027)","metrica":"usd","filtros":{"tipo":"Bioestimulante"},"id":"1796957470427"}];
  function vistas() { try { var v = JSON.parse(localStorage.getItem('sgt_dash_vistas') || 'null'); return v || VISTAS0; } catch (e) { return VISTAS0; } }
  var FN = {
    getData: function () {
      return esPublico().then(function (pub) {
        if (pub) { modoPublicoUI(); return leerPublico().then(function (d) { ULT = d; return JSON.stringify(d); }); }
        return cargarSistema().then(function () { ULT = construir(); aviso(); publicar(ULT); return JSON.stringify(ULT); });
      });
    },
    getStamp: function () {
      return esPublico().then(function (pub) {
        if (pub) return leerPublico().then(function (d) { return d.stamp; });
        return cargarSistema().then(function () { return construir().stamp; });
      });
    },
    actualizarDesdeDropbox: function () { return Promise.resolve(true); },
    // vistas y diseño guardados del dashboard original: solo se leen
    // diseño y vistas guardadas: propios de este dashboard (ya no dependen del dashboard anterior)
    getLayout: function () { return Promise.resolve(LAYOUT); },
    getVistas: function () { return Promise.resolve(vistas()); },
    borrarVista: function (id) { var v = vistas().filter(function (x) { return String(x.id) !== String(id); }); localStorage.setItem('sgt_dash_vistas', JSON.stringify(v)); return Promise.resolve(v); },
    // asistente propio: entiende la pregunta y responde con los datos del sistema (gratis, sin enviar datos a terceros)
    askAI: function (q, hist) { return (ULT ? Promise.resolve() : FN.getData()).then(function () { return window.asistenteSGT(q, ULT, hist); }); },
    getInstaller: function () { return Promise.reject(new Error('No disponible.')); }
  };
  function runner(ok, fail) {
    return new Proxy({}, { get: function (_, k) {
      if (k === 'withSuccessHandler') return function (f) { return runner(f, fail); };
      if (k === 'withFailureHandler') return function (f) { return runner(ok, f); };
      if (k === 'withUserObject') return function () { return runner(ok, fail); };
      return function () {
        var a = Array.prototype.slice.call(arguments), f = FN[k];
        var p = f ? f.apply(null, a) : Promise.reject(new Error('Función no disponible: ' + k));
        p.then(function (r) { if (ok) ok(r); }).catch(function (e) { if (fail) fail(e); else console.error(k, e); });
      };
    } });
  }
  window.google = { script: { run: runner(null, null), host: { close: function () {}, setHeight: function () {}, setWidth: function () {} } } };

  window.__CFG = null;
  function bajarPlan(btn) {
    var t0 = btn.textContent; btn.disabled = true; btn.textContent = 'Descargando…';
    idbGet('kv', 'cfg').then(function (cfg) {
      if (cfg && cfg.dbx) return cfg; return null;
    }).then(function (cfg) {
      if (!cfg || !cfg.dbx) throw new Error('Abra primero la app Sigatoka en este equipo.');
      return token(cfg).then(function (t) {
        return fetch('https://content.dropboxapi.com/2/files/download', { method: 'POST', headers: { Authorization: 'Bearer ' + t, 'Dropbox-API-Arg': JSON.stringify({ path: '/sigatoka/plan/PLAN SIGATOKA.xlsx' }) } });
      });
    }).then(function (r) { if (!r.ok) throw new Error('No se pudo bajar el plan'); return r.blob(); })
      .then(function (b) { var a = document.createElement('a'); a.href = URL.createObjectURL(b); a.download = 'PLAN SIGATOKA VIESFRUT ' + new Date().toISOString().slice(0, 10) + '.xlsx'; document.body.appendChild(a); a.click(); a.remove(); })
      .catch(function (e) { alert(e.message); })
      .then(function () { btn.disabled = false; btn.textContent = t0; });
  }
  function botonPlan() {
    if (document.getElementById('bBajarPlan')) return;
    var ref = [].slice.call(document.querySelectorAll('button')).filter(function (b) { return /Descargar aplicaci/.test(b.textContent); })[0];
    if (!ref) return;
    var b = document.createElement('button'); b.id = 'bBajarPlan'; b.type = 'button'; b.className = ref.className; b.textContent = '⬇ Descargar plan Sigatoka';
    b.style.cssText = ref.getAttribute('style') || ''; b.style.marginLeft = '10px';
    b.onclick = function () { bajarPlan(b); }; ref.after(b);
    var v = document.createElement('a'); v.id = 'bVolverApp'; v.href = '../#plan'; v.className = ref.className; v.textContent = '← Regresar a la aplicación';
    v.style.cssText = (ref.getAttribute('style') || '') + ';margin-left:10px;text-decoration:none;display:inline-flex;align-items:center'; b.after(v);
  }
  function aviso() {
    botonPlan();
    var b = document.getElementById('pruebaAviso');
    if (!b) { b = document.createElement('div'); b.id = 'pruebaAviso'; document.body.appendChild(b); }
    var n = (window.__sinPrecio || []).length;
    b.style.display = n ? '' : 'none';
    b.innerHTML = n ? '<span title="' + window.__sinPrecio.join(', ').replace(/"/g, '') + '">' + n + ' producto(s) sin precio en el sistema</span>' : '';
  }
})();
