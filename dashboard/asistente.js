/* Asistente del Programa de Sigatoka: entiende preguntas en español y responde con los datos del sistema.
   Funciona dentro del navegador, gratis, sin internet extra ni claves: no envía los datos a ningún servicio.
   Devuelve lo mismo que devolvía la IA anterior: { answer, vistas:[gráficos] } (y vistasTodas si se guarda una vista). */
(function () {
  'use strict';
  var nz = function (s) { return String(s == null ? '' : s).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim(); };
  var usd = function (n) { return '$' + Number(n || 0).toLocaleString('es-EC', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); };
  var ha = function (n) { return Number(n || 0).toLocaleString('es-EC', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + ' ha'; };
  var pct = function (a, b) { return b ? ((a - b) / Math.abs(b) * 100).toFixed(1).replace('.', ',') + '%' : '—'; };
  var ALIAS = { 'porvenir': 'EL PORVENIR', 'el porvenir': 'EL PORVENIR', 'auxiliadora': 'MA AUXILIADORA', 'maria auxiliadora': 'MA AUXILIADORA', 'ma auxiliadora': 'MA AUXILIADORA',
    'previsora 3': 'PREVISORA 3', 'previsora3': 'PREVISORA 3', 'previsora 1': 'PREVISORA 1-2', 'previsora 1-2': 'PREVISORA 1-2', 'previsora 12': 'PREVISORA 1-2', 'previsora 1 y 2': 'PREVISORA 1-2', 'previ': 'PREVISORA 1-2',
    'san juan 2': 'SAN JUAN 2', 'san juan dos': 'SAN JUAN 2', 'frutesca': 'SAN JUAN 2', 'san juan 3': 'SAN JUAN 3', 'san juan tres': 'SAN JUAN 3', 'fruta de pan': 'FRUTA DE PAN', 'f de pan': 'FRUTA DE PAN', 'paulita': 'PAULITA' };
  var NOMBRE = { hacienda: 'hacienda', ciclo: 'ciclo', semana: 'semana', tipo: 'tipo de material', producto: 'producto' };
  var IDX = { hacienda: 1, ciclo: 2, semana: 3, tipo: 4, producto: 5 };

  function entender(q, D, prev) {
    var t = ' ' + nz(q).replace(/[¿?¡!.,;:]/g, ' ') + ' ';
    var P = { series: [], filtros: {}, metrica: 'usd', agrupar: null, orden: null, top: null, guardar: /\b(agrega|agregame|guarda|guardame|crea|creame|anade|pon|ponme)\b/.test(t) && /\b(vista|grafico|tabla|pestana)\b/.test(t), tipoGraf: /\blinea|lineas|tendencia|evolucion\b/.test(t) ? 'lineas' : /\btabla\b/.test(t) ? 'tabla' : 'barras' };
    // series
    var anios = (t.match(/\b20\d\d\b/g) || []);
    var hayPpto = /\b(ppto|presupuest\w*|planificad\w*|plan)\b/.test(t), hayReal = /\b(real|reales|ejecutad\w*|gastad\w*|fumigad\w*|aplicad\w*)\b/.test(t);
    D.series.forEach(function (s) {
      var sn = nz(s), y = (sn.match(/20\d\d/) || [])[0], esP = /ppto/.test(sn);
      var tipoOk = (hayPpto && esP) || (hayReal && !esP) || (!hayPpto && !hayReal);
      var anioOk = anios.length ? anios.indexOf(y) >= 0 : true;
      // «ppto 2027 vs real 2026»: empareja cada palabra con su año si van juntos
            if (tipoOk && anioOk && !(anios.length > 1 && hayPpto && hayReal)) P.series.push(s);
    });
    // pares explícitos «real 2026», «ppto 2027» mandan
    var pares = [], re = /(ppto|presupuesto|real)\s+(?:de\s+|del\s+)?(20\d\d)/g, mm;
    while ((mm = re.exec(t))) { var want = (mm[1] === 'real' ? 'real ' : 'ppto ') + mm[2]; D.series.forEach(function (s) { if (nz(s) === want && pares.indexOf(s) < 0) pares.push(s); }); }
    if (pares.length) P.series = pares;
    P.series = P.series.filter(function (s, i, a) { return a.indexOf(s) === i; });
    // sin datos en esa serie (p. ej. Real 2027 aún vacío): fuera
    P.series = P.series.filter(function (s) { var k = D.series.indexOf(s); return D.rows.some(function (r) { return r[0] === k && (+r[8] || +r[7]); }); }).concat(P.series.length ? [] : []);
    // el Real va primero: los rankings se ordenan por lo real
    P.series.sort(function (a, b) { return (/ppto/i.test(a) ? 1 : 0) - (/ppto/i.test(b) ? 1 : 0) || a.localeCompare(b); });
    if (!P.series.length) P.series = prev && prev.series && prev.series.length ? prev.series : D.series.filter(function (s) { return D.rows.some(function (r) { return D.series[r[0]] === s; }); });
    // si no dijo año ni tipo, se queda con el año actual (Real y PPTO)
    if (!anios.length && !hayPpto && !hayReal && !(prev && prev.series)) { var y0 = String(new Date().getFullYear()); var del = P.series.filter(function (s) { return s.indexOf(y0) >= 0; }); if (del.length) P.series = del; }
    // métrica
    if (/(por|x|cada)\s+(hectarea|ha)\b|usd\s*\/\s*ha|costo por ha|por hectarea/.test(t)) P.metrica = 'usd_ha';
    else if (/\b(hectareas|ha|area|superficie)\b/.test(t) && !/\b(usd|dolares|costo|gasto|valor|plata|dinero)\b/.test(t)) P.metrica = 'ha';
    // agrupación
    var g = t.match(/\bpor\s+(hacienda|haciendas|finca|fincas|ciclo|ciclos|semana|semanas|producto|productos|tipo|tipos|material|materiales|categoria|categorias)\b/);
    if (g) P.agrupar = /hacienda|finca/.test(g[1]) ? 'hacienda' : /ciclo/.test(g[1]) ? 'ciclo' : /semana/.test(g[1]) ? 'semana' : /producto/.test(g[1]) ? 'producto' : 'tipo';
    // filtros: hacienda
    var hacs = []; D.rows.forEach(function (r) { if (hacs.indexOf(r[1]) < 0) hacs.push(r[1]); });
    var hk = Object.keys(ALIAS).sort(function (a, b) { return b.length - a.length; });
    for (var i = 0; i < hk.length; i++) if (t.indexOf(' ' + hk[i] + ' ') >= 0 && hacs.indexOf(ALIAS[hk[i]]) >= 0) { P.filtros.hacienda = ALIAS[hk[i]]; break; }
    if (!P.filtros.hacienda) hacs.forEach(function (h) { if (t.indexOf(' ' + nz(h) + ' ') >= 0) P.filtros.hacienda = h; });
    if (P.filtros.hacienda === 'SAN JUAN 2' && / san juan 3 /.test(t)) P.filtros.hacienda = 'SAN JUAN 3';
    // ciclo y semana
    var c = t.match(/\bciclo\s+(\d{1,2})\b/); if (c && P.agrupar !== 'ciclo') P.filtros.ciclo = String(+c[1]);
    var s = t.match(/\bsemana\s+(\d{1,2})\b/); if (s && P.agrupar !== 'semana') P.filtros.semana = String(+s[1]);
    // tipo de material y producto
    var tipos = [], prods = []; D.rows.forEach(function (r) { if (r[4] && tipos.indexOf(r[4]) < 0) tipos.push(r[4]); if (r[5] && prods.indexOf(r[5]) < 0) prods.push(r[5]); });
    tipos.forEach(function (x) { var k = nz(x).replace(/s$/, ''); if (k.length > 3 && t.indexOf(k) >= 0 && P.agrupar !== 'tipo') P.filtros.tipo = x; });
    var SIN = [[/\bfungicida\w*|\bsigatoka\b|\bsgtk\b/, /sgtk|fungic/i], [/\baceite\w*|\boil\b|\bbanole\b/, /oil|aceite/i], [/\bplaga\w*|\binsecticida\w*/, /plaga/i], [/\bmicro\w*/, /micro/i], [/\bcoadyuvante\w*/, /coadyu/i], [/\bbioestimulante\w*/, /bioest/i]];
    SIN.forEach(function (p) { if (!P.filtros.tipo && p[0].test(t)) tipos.forEach(function (x) { if (p[1].test(x)) P.filtros.tipo = x; }); });
    if (/\b(servicio|vuelo|aplicacion aerea|avion|dron|drone)\b/.test(t) && !P.filtros.tipo) tipos.forEach(function (x) { if (/servic|vuelo|operac/i.test(x)) P.filtros.tipo = x; });
    prods.sort(function (a, b) { return String(b).length - String(a).length; }).some(function (x) { var k = nz(x).split(/[ (]/)[0]; if (k.length >= 4 && new RegExp('\\b' + k.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\b').test(t) && P.agrupar !== 'producto') { P.filtros.producto = x; return true; } });
    // superlativos
    if (/\b(mas car[oa]s?|mayor(es)?|mas alt[oa]s?|pesa mas|mas gast\w*|top|principal(es)?|mas import\w*|mas cost\w*)\b/.test(t)) P.orden = 'desc';
    if (/\b(mas barat[oa]s?|menor(es)?|mas baj[oa]s?|menos)\b/.test(t)) P.orden = 'asc';
    var n = t.match(/\b(?:los|las|top|primer[oa]s)\s+(\d{1,2})\b|\b(\d{1,2})\s+(?:primer\w*|mayor\w*|principal\w*|mas)\b/); if (n && +(n[1] || n[2]) < 60) P.top = +(n[1] || n[2]);
    if (P.orden && !P.agrupar) {
      P.agrupar = /\bciclos?\b/.test(t) ? 'ciclo' : /\bsemanas?\b/.test(t) ? 'semana' : /\b(productos?|fungicida\w*|insumos?|bioestimulante\w*|aceites?|coadyuvante\w*|foliar\w*)\b/.test(t) ? 'producto' : /\b(tipo|material|categoria)\b/.test(t) ? 'tipo' : 'hacienda';
      if (P.agrupar === 'ciclo') delete P.filtros.ciclo; if (P.agrupar === 'semana') delete P.filtros.semana;
    }
    P.comparar = /\b(compar\w*|vs|versus|contra|frente a|diferencia)\b/.test(t) || P.series.length === 2;
    P.ayuda = /\b(ayuda|que puedes|que sabes|como te uso|ejemplos?)\b/.test(t);
    P.saludo = /^\s*(hola|buen[oa]s?( dias| tardes| noches)?|gracias|ok|listo)\s*$/.test(t);
    return P;
  }

  function sumar(D, P) {
    var sel = P.series.map(function (s) { return D.series.indexOf(s); }).filter(function (i) { return i >= 0; });
    var gi = P.agrupar ? IDX[P.agrupar] : -1, m = {}, ha = {};
    var pasa = function (r, all) { return Object.keys(P.filtros).every(function (k) { var a = nz(r[IDX[k]]), q = nz(P.filtros[k]); if (!all && (k === 'tipo' || k === 'producto')) return true; return (k === 'ciclo' || k === 'semana') ? a === q : a.indexOf(q) >= 0; }); };
    D.rows.forEach(function (r) {
      if (sel.indexOf(r[0]) < 0) return; if (P.agrupar === 'producto' && r[6] && !P.filtros.tipo) return; var k = gi < 0 ? 'Total' : String(r[gi]); if (P.agrupar === 'semana' && !(+k > 0)) return;
      if (pasa(r, true)) { m[k] = m[k] || {}; m[k][r[0]] = (m[k][r[0]] || 0) + (+r[8] || 0); }
      if (r[6] && pasa(r, false)) { ha[k] = ha[k] || {}; ha[k][r[0]] = (ha[k][r[0]] || 0) + (+r[7] || 0); }
    });
    var val = function (k, i) { var u = (m[k] || {})[i] || 0, h = (ha[k] || {})[i] || 0; return P.metrica === 'ha' ? h : P.metrica === 'usd_ha' ? (h ? u / h : 0) : u; };
    var cats = Object.keys(P.metrica === 'ha' ? ha : m);
    return { sel: sel, cats: cats, val: val };
  }

  function responder(q, D, hist) {
    var prev = (hist || []).length ? window.__sgtUltP : null;
    var P = entender(q, D, prev); window.__sgtUltP = P;
    if (P.saludo) return { answer: '¡Con gusto! Pregúnteme por costos, hectáreas, ciclos, haciendas o productos. Por ejemplo: **¿Cuál es el ciclo más caro de 2026?**' };
    if (P.ayuda) return { answer: 'Puedo responder con los datos del sistema, al instante y sin costo:\n- **Totales:** «¿Cuánto se gastó en Real 2026?», «hectáreas fumigadas en el ciclo 29»\n- **Por grupos:** «costo por hacienda del ciclo 29», «Real 2026 por producto», «por semana»\n- **Rankings:** «¿qué producto pesa más en 2027?», «los 5 ciclos más caros»\n- **Comparaciones:** «compara Real 2026 vs PPTO 2027 en El Porvenir»\n- **Costo por hectárea:** «USD por hectárea por hacienda en 2026»\n- **Vistas:** agregue «guárdame un gráfico…» y queda en «Mis vistas».' };
    var R = sumar(D, P), fmt = P.metrica === 'ha' ? ha : usd;
    if (!R.cats.length) return { answer: 'No encontré datos con eso' + descr(P) + '. Pruebe con otro ciclo, hacienda o año, o escriba **ayuda** para ver ejemplos.' };
    var tot = R.sel.map(function (i) { var s = 0; R.cats.forEach(function (k) { s += R.val(k, i); }); return s; });
    if (P.metrica === 'usd_ha') { var Ru = sumar(D, Object.assign({}, P, { metrica: 'usd', agrupar: null })), Rh = sumar(D, Object.assign({}, P, { metrica: 'ha', agrupar: null })); tot = R.sel.map(function (i) { var h = Rh.val('Total', i); return h ? Ru.val('Total', i) / h : 0; }); }
    var nomS = R.sel.map(function (i) { return D.series[i]; });
    var L = [];
    var titulo = (P.metrica === 'ha' ? 'Hectáreas' : P.metrica === 'usd_ha' ? 'USD por hectárea' : 'Costo USD') + (P.agrupar ? ' por ' + NOMBRE[P.agrupar] : '') + descr(P);
    // total(es)
    L.push('**' + titulo + '**');
    R.sel.forEach(function (i, j) { L.push('- **' + D.series[i] + ':** ' + fmt(tot[j])); });
    if (R.sel.length === 2 && P.comparar) { var d = tot[0] - tot[1]; L.push('Diferencia ' + nomS[0] + ' − ' + nomS[1] + ': **' + (d < 0 ? '−' : '') + fmt(Math.abs(d)) + '** (' + pct(tot[0], tot[1]) + ').'); }
    if (P.agrupar) {
      var base = R.sel[0], ord = R.cats.slice();
      if (P.orden || ['hacienda', 'producto', 'tipo'].indexOf(P.agrupar) >= 0) ord.sort(function (a, b) { return (P.orden === 'asc' ? 1 : -1) * (R.val(a, base) - R.val(b, base)); });
      else ord.sort(function (a, b) { return (+a - +b) || a.localeCompare(b); });
      ord = ord.filter(function (k) { return R.sel.some(function (i) { return R.val(k, i); }); });
      var lim = P.top || (P.orden ? 5 : 15), et = function (k) { return P.agrupar === 'ciclo' ? 'Ciclo ' + k : P.agrupar === 'semana' ? 'Semana ' + k : k; };
      var art = P.agrupar === 'hacienda' || P.agrupar === 'semana' ? 'La ' : 'El ', alto = P.agrupar === 'hacienda' || P.agrupar === 'semana' ? 'más alta' : 'más alto', bajo = alto.replace('alt', 'baj');
      if (P.orden && ord.length) L.splice(1, 0, (P.orden === 'desc' ? art + NOMBRE[P.agrupar] + ' ' + alto + ' es **' : art + NOMBRE[P.agrupar] + ' ' + bajo + ' es **') + et(ord[0]) + '** con ' + fmt(R.val(ord[0], base)) + ' (' + D.series[base] + ').');
      L.push('');
      ord.slice(0, lim).forEach(function (k, n) {
        var p = R.sel.map(function (i) { return fmt(R.val(k, i)); });
        var part = P.metrica !== 'usd_ha' && tot[0] ? ' · ' + (R.val(k, base) / tot[0] * 100).toFixed(1).replace('.', ',') + '%' : '';
        L.push((n + 1) + '. **' + et(k) + ':** ' + (R.sel.length > 1 ? R.sel.map(function (i, j) { return D.series[i] + ' ' + p[j]; }).join(' | ') : p[0] + part));
      });
      if (ord.length > lim) L.push('… y ' + (ord.length - lim) + ' más (están en el gráfico).');
    }
    var vista = { titulo: titulo, agrupar_por: P.agrupar || 'hacienda', series: nomS, tipo: P.agrupar === 'semana' || P.agrupar === 'ciclo' ? (P.tipoGraf === 'barras' ? 'barras' : P.tipoGraf) : P.tipoGraf, metrica: P.metrica, filtros: P.filtros, usar_filtros: false };
    var out = { answer: L.join('\n'), vistas: [vista] };
    if (P.guardar) {
      var v = []; try { v = JSON.parse(localStorage.getItem('sgt_dash_vistas') || 'null') || window.__SGT_VISTAS0 || []; } catch (e) {}
      vista.id = 'v' + Date.now(); v.push(vista); localStorage.setItem('sgt_dash_vistas', JSON.stringify(v)); out.vistasTodas = v;
      out.answer += '\n\nListo: lo guardé en **Mis vistas**.';
    }
    return out;
  }
  function descr(P) {
    var f = P.filtros, x = [];
    if (f.hacienda) x.push(f.hacienda); if (f.ciclo) x.push('ciclo ' + f.ciclo); if (f.semana) x.push('semana ' + f.semana); if (f.tipo) x.push(f.tipo); if (f.producto) x.push(f.producto);
    return x.length ? ' · ' + x.join(' · ') : '';
  }
  window.asistenteSGT = function (q, D, hist) { try { return responder(q, D, hist); } catch (e) { return { answer: 'No pude entender bien la pregunta (' + e.message + '). Escriba **ayuda** para ver ejemplos.' }; } };
})();
