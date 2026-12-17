/* PRUEBA: el mismo dashboard del Programa de Sigatoka, pero con los datos del sistema Sigatoka Cotizaciones
 * (ciclos guardados en Dropbox por la app) en lugar del Excel PLAN SIGATOKA.
 * No escribe nada: ni en el Excel, ni en el dashboard original, ni en los ciclos.
 * Usa los datos de la PRUEBA (/sigatoka-prueba): los ciclos que ya estaban en el PLAN SIGATOKA salen tal cual
 * (/sigatoka-prueba/plan/dashboard-base.json, mismos registros que mostraba el dashboard); los ciclos nuevos salen del sistema. */
(function () {
  'use strict';
  var GAS = 'https://script.google.com/macros/s/AKfycbwCSa-vVzAMNuz663T_N7N73PUQdQeyaPgheiiDUUDCxT3WEuRkwoLT8rwfeAuaZf-m/exec';
  var DBX_KEY = 'op9snb8kuor4s1r';
  // Nombre de cada hacienda como aparece en el dashboard actual
  var HAC = { 'PORVENIR': 'EL PORVENIR', 'M. AUXILIADORA': 'MA AUXILIADORA', 'SAN JUAN 3': 'SAN JUAN' };
  var TIPO = { fungicida: 'Control SGTK', bioestimulante: 'Bioestimulante', micro: 'Microelementos', foliar: 'Microelementos', aceite: 'Oil', emulsificante: 'Coadyuvante' };
  // Ciclos que pueden tener «Real»: dentro de ellos solo cuenta lo que ya se fumigó (fila en negro); lo programado (azul) todavía no
  var REAL = { excel: 1, fumigado: 1 };

  var num = function (v) { v = parseFloat(String(v == null ? '' : v).replace(',', '.')); return isFinite(v) ? v : 0; };
  function isoWeek(s) {
    var p = String(s).split('-').map(Number), t = new Date(Date.UTC(p[0], p[1] - 1, p[2])), dn = t.getUTCDay() || 7;
    t.setUTCDate(t.getUTCDate() + 4 - dn); var y0 = new Date(Date.UTC(t.getUTCFullYear(), 0, 1));
    return Math.ceil(((t - y0) / 864e5 + 1) / 7);
  }

  /* ---------- lectura: sesión de la app Sigatoka Cotizaciones en este equipo ---------- */
  var DBN = 'sigatoka-prueba';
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
    return rpc(cfg, 'files/list_folder', { path: '/sigatoka-prueba/ciclos' }).then(function seguir(res, acc) {
      acc = (acc || []).concat(res.entries);
      return res.has_more ? rpc(cfg, 'files/list_folder/continue', { cursor: res.cursor }).then(function (r) { return seguir(r, acc); }) : acc;
    }).then(function (es) { return es.filter(function (e) { return e['.tag'] === 'file' && /\.json$/.test(e.name); }); });
  }

  var CACHE = { revs: {}, ciclos: {}, ppto: null, scfg: null };
  function cargarSistema() {
    return idbGet('kv', 'cfg').then(function (cfg) {
      if (cfg && cfg.dbx) return cfg;
      DBN = 'sigatoka-ciclos'; return idbGet('kv', 'cfg').then(function (c2) { DBN = 'sigatoka-prueba'; return c2; });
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
        if (!CACHE.ppto) extra.push(bajar(cfg, '/sigatoka-prueba/plan/dashboard-base.json').then(function (p) { CACHE.ppto = p; }).catch(function () { CACHE.ppto = { series: [], rows: [] }; }));
        if (!CACHE.scfg) extra.push(bajar(cfg, '/sigatoka-prueba/config.json').then(function (s) { CACHE.scfg = s; }).catch(function () {}));
        return Promise.all([trabajador(), trabajador(), trabajador(), trabajador(), trabajador(), trabajador()].concat(extra));
      });
    });
  }

  /* ---------- mismas filas que arma Apps Script desde el Excel ----------
     [serie, hacienda, ciclo, semana, tipo, producto, servicio(1/0), hectáreas, USD] */
  function construir() {
    var series = ((CACHE.ppto && CACHE.ppto.series) || []).slice();
    var rows = [];
    var idx = function (n) { var k = series.indexOf(n); if (k < 0) { series.push(n); k = series.length - 1; } return k; };
    var pp = (CACHE.ppto && CACHE.ppto.rows) || [];
    var cub = (CACHE.ppto && CACHE.ppto.cubiertos) || {};
    var origS = (CACHE.ppto && CACHE.ppto.series) || [];
    pp.forEach(function (r) { var x = r.slice(); x[0] = idx(origS[r[0]]); rows.push(x); });
    var sinPrecio = [];
    Object.keys(CACHE.ciclos).sort().forEach(function (id) {
      var c = CACHE.ciclos[id]; if (!c || c.borrado || !REAL[c.estado]) return;
      if ((cub[String(c.anio)] || []).indexOf(+c.ciclo) >= 0) return; // ya está en el plan, tal cual
      var s = idx('Real ' + c.anio), op = c.operacion || (CACHE.scfg && CACHE.scfg.operacion) || {};
      var fu = c.fumigado || {}, defs = (CACHE.scfg && CACHE.scfg.haciendas) || [];
      (c.haciendas || []).forEach(function (h) {
        var d = defs.filter(function (x) { return x.n === h.nombre; })[0] || {}, hn = HAC[h.nombre] || h.nombre;
        [['avion', num(h.hasAvion)], ['dron', num(h.hasDron)]].forEach(function (m) {
          var modo = m[0], has = m[1]; if (has <= 0) return;
          var hecho = d[modo] ? fu[d[modo]] : (c.estado === 'fumigado' ? { fecha: h.fecha } : null); if (!hecho) return; // todavía en azul: no es real
          var fh = hecho.fecha || h.fecha, hoy = new Date(Date.now() - new Date().getTimezoneOffset() * 6e4).toISOString().slice(0, 10);
          if (fh > hoy) return; // marcado, pero su fecha aún no llega: será real ese día
          var sem = isoWeek(fh);
          rows.push([s, hn, String(c.ciclo), sem, 'SERVICIO DE FUMIGACIÓN', modo === 'avion' ? 'Avión' : 'Drone', 1, has, +(has * num(op[modo])).toFixed(2)]);
          (c.productos || []).forEach(function (p) {
            if (!p[modo]) return;
            var pv = (c.ganador || {})[p.id], pr = num(((c.precios || {})[p.id] || {})[pv]);
            if (!pr && sinPrecio.indexOf(c.ciclo + ' ' + p.nombre) < 0) sinPrecio.push(c.ciclo + ' ' + p.nombre);
            var nom = String(p.plan || p.nombre), partes = nom.split(/\s*[·\/]\s*/);
            if (partes.length === 2) nom = modo === 'avion' ? partes[0] : partes[1];
            rows.push([s, hn, String(c.ciclo), sem, TIPO[p.cat] || 'Control SGTK', nom, 0, has, +(has * num(p.dosis) * pr).toFixed(2)]);
          });
        });
      });
    });
    window.__sinPrecio = sinPrecio;
    var firma = Object.keys(CACHE.revs).sort().map(function (k) { return CACHE.revs[k]; }).join('|');
    return { series: series, rows: rows, stamp: firma || String(rows.length), at: new Date().toISOString() };
  }

  /* ---------- funciones que el dashboard pide a Apps Script ---------- */
  function gas(fn, args) {
    return fetch(GAS, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ fn: fn, args: args || [] }) })
      .then(function (r) { return r.json(); }).then(function (j) { if (j.error) throw new Error(j.error); return j.result; });
  }
  var ULT = null;
  var FN = {
    getData: function () { return cargarSistema().then(function () { ULT = construir(); aviso(); return JSON.stringify(ULT); }); },
    getStamp: function () { return cargarSistema().then(function () { return construir().stamp; }); },
    actualizarDesdeDropbox: function () { return Promise.resolve(true); },
    // vistas y diseño guardados del dashboard original: solo se leen
    getLayout: function () { return gas('getLayout'); },
    getVistas: function () { return gas('getVistas'); },
    borrarVista: function () { return Promise.reject(new Error('En la prueba no se borran vistas del dashboard original.')); },
    askAI: function () { return Promise.reject(new Error('La IA no está conectada en esta prueba: sigue usando el dashboard original para preguntarle.')); },
    getInstaller: function () { return Promise.reject(new Error('No disponible en la prueba.')); }
  };
  function runner(ok, fail) {
    return new Proxy({}, { get: function (_, k) {
      if (k === 'withSuccessHandler') return function (f) { return runner(f, fail); };
      if (k === 'withFailureHandler') return function (f) { return runner(ok, f); };
      if (k === 'withUserObject') return function () { return runner(ok, fail); };
      return function () {
        var a = Array.prototype.slice.call(arguments), f = FN[k];
        var p = f ? f.apply(null, a) : Promise.reject(new Error('Función no disponible en la prueba: ' + k));
        p.then(function (r) { if (ok) ok(r); }).catch(function (e) { if (fail) fail(e); else console.error(k, e); });
      };
    } });
  }
  window.google = { script: { run: runner(null, null), host: { close: function () {}, setHeight: function () {}, setWidth: function () {} } } };

  window.__CFG = null;
  function bajarPlan(btn) {
    var t0 = btn.textContent; btn.disabled = true; btn.textContent = 'Descargando…';
    idbGet('kv', 'cfg').then(function (cfg) {
      if (cfg && cfg.dbx) return cfg; DBN = 'sigatoka-ciclos'; return idbGet('kv', 'cfg').then(function (c2) { DBN = 'sigatoka-prueba'; return c2; });
    }).then(function (cfg) {
      if (!cfg || !cfg.dbx) throw new Error('Abra primero la app Sigatoka en este equipo.');
      return token(cfg).then(function (t) {
        return fetch('https://content.dropboxapi.com/2/files/download', { method: 'POST', headers: { Authorization: 'Bearer ' + t, 'Dropbox-API-Arg': JSON.stringify({ path: '/sigatoka-prueba/plan/PLAN SIGATOKA.xlsx' }) } });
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
    var v = document.createElement('a'); v.id = 'bVolverApp'; v.href = '../prueba/#plan'; v.className = ref.className; v.textContent = '← Regresar a la aplicación';
    v.style.cssText = (ref.getAttribute('style') || '') + ';margin-left:10px;text-decoration:none;display:inline-flex;align-items:center'; b.after(v);
  }
  function aviso() {
    botonPlan();
    var b = document.getElementById('pruebaAviso');
    if (!b) { b = document.createElement('div'); b.id = 'pruebaAviso'; document.body.appendChild(b); }
    var n = (window.__sinPrecio || []).length;
    b.innerHTML = '<b>PRUEBA</b> · plan interno del sistema (sin Excel de Dropbox)' + (n ? ' · <span title="' + window.__sinPrecio.join(', ').replace(/"/g, '') + '">' + n + ' producto(s) sin precio</span>' : '');
  }
})();
