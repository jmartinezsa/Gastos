/* Gastos Jesús – app para iPhone. Lee el Excel de OneDrive y deja apuntes/cambios en Gastos/App para la macro. */
const CONFIG = {
  clientId: '88d0d2c3-f07c-44a5-976d-3c75d05e15ad',   // el mismo de la app de Simona
  carpeta: 'Personal/Gastos',                             // dentro de Documentos de OneDrive
  prefijoLibro: 'Control de Gastos',
  scopes: ['Files.ReadWrite', 'User.Read'],
};
const INICIO_CONTROL = '2027-01-01';
const DEMO = new URLSearchParams(location.search).has('demo');
const ID_OK = () => /^[0-9a-f-]{36}$/i.test(CONFIG.clientId);
const $ = (s, el = document) => el.querySelector(s);
const $$ = (s, el = document) => [...el.querySelectorAll(s)];
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const hoy = () => new Date().toISOString().slice(0, 10);
const fmt = (n, cur) => (n == null || isNaN(n) ? '–' : n.toLocaleString('es-ES', { minimumFractionDigits: 2, maximumFractionDigits: 2 })) + (cur ? ' ' + ({ EUR: '€', USD: '$', RON: 'lei' }[cur] || cur) : '');
const nuevoId = () => new Date().toISOString().replace(/[-:TZ.]/g, '').slice(0, 14) + '-' + Math.random().toString(36).slice(2, 7);
const sinAcentos = (s) => s.normalize('NFD').replace(/[\u0300-\u036f]/g, '');
function store(k, v) { try { if (v === undefined) return JSON.parse(localStorage.getItem(k) || 'null'); localStorage.setItem(k, JSON.stringify(v)); } catch (e) { return null; } }

/* ------------------------------------------------------------------ estado */
try { const g = JSON.parse(localStorage.getItem('clientId') || 'null'); if (g) CONFIG.clientId = g; } catch (e) {}
const S = {
  modelo: store('modelo'),          // datos leídos del Excel
  apuntes: store('apuntes') || [],  // pendientes de pasar al Excel (también subidos a OneDrive)
  cambios: store('cambios') || [],
  cola: store('cola') || [],        // ficheros por subir/borrar si no había conexión
  moneda: store('moneda') || 'EUR',
  vista: 'inicio',
  seleccion: new Set(),
};
const guardarLocal = () => { store('apuntes', S.apuntes); store('cambios', S.cambios); store('cola', S.cola); };

/* ------------------------------------------------------------------ OneDrive (Microsoft Graph) */
let msal = null, cuentaMS = null;
async function iniciarMSAL() {
  if (DEMO || !ID_OK()) return;
  if (!window.msal) { aviso('No se pudo cargar el inicio de sesión de Microsoft. ¿Hay conexión?'); return; }
  msal = new window.msal.PublicClientApplication({
    auth: { clientId: CONFIG.clientId, authority: 'https://login.microsoftonline.com/consumers', redirectUri: location.origin + location.pathname },
    cache: { cacheLocation: 'localStorage' },
  });
  await msal.initialize();
  const r = await msal.handleRedirectPromise().catch((e) => { aviso('Error al iniciar sesión: ' + e.message); return null; });
  if (r && r.account) msal.setActiveAccount(r.account);
  cuentaMS = msal.getActiveAccount() || msal.getAllAccounts()[0] || null;
  if (cuentaMS) msal.setActiveAccount(cuentaMS);
}
async function token() {
  if (!cuentaMS) { await msal.loginRedirect({ scopes: CONFIG.scopes }); throw new Error('Redirigiendo a Microsoft'); }
  try { return (await msal.acquireTokenSilent({ scopes: CONFIG.scopes, account: cuentaMS })).accessToken; }
  catch (e) { await msal.acquireTokenRedirect({ scopes: CONFIG.scopes, account: cuentaMS }); throw e; }
}
const rutaGraph = (rel) => '/me/drive/special/documents:/' + encodeURI(CONFIG.carpeta + (rel ? '/' + rel : '')) + ':';
async function graph(path, opts = {}) {
  const t = await token();
  const r = await fetch('https://graph.microsoft.com/v1.0' + path, { ...opts, headers: { Authorization: 'Bearer ' + t, ...(opts.headers || {}) } });
  if (!r.ok && r.status !== 404 && r.status !== 409) throw new Error('OneDrive ' + r.status + ': ' + (await r.text()).slice(0, 200));
  return r;
}
async function listar(rel) {
  const r = await graph(rutaGraph(rel) + '/children?$top=999');
  if (r.status === 404) return [];
  return (await r.json()).value || [];
}
async function asegurarCarpetas() {
  if (store('carpetasOK')) return;
  for (const [padre, nombre] of [['', 'App'], ['App', 'apuntes'], ['App', 'cambios'], ['App', 'importados']]) {
    await graph(rutaGraph(padre) + '/children', { method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ name: nombre, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }) });
  }
  store('carpetasOK', true);
}
async function subirJSON(rel, obj) {
  await asegurarCarpetas();
  await graph(rutaGraph(rel) + '/content', { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(obj, null, 1) });
}
async function borrarFichero(rel) { await graph(rutaGraph(rel), { method: 'DELETE' }); }

async function procesarCola() {
  if (DEMO || !S.cola.length || !navigator.onLine) return;
  const resto = [];
  for (const op of S.cola) {
    try { op.borrar ? await borrarFichero(op.rel) : await subirJSON(op.rel, op.obj); }
    catch (e) { resto.push(op); }
  }
  S.cola = resto; guardarLocal();
}
function encolar(op) { S.cola = S.cola.filter((o) => o.rel !== op.rel); S.cola.push(op); guardarLocal(); procesarCola().then(pintar); }

/* ------------------------------------------------------------------ leer el Excel */
async function descargarLibro() {
  if (DEMO) return (await fetch('demo.xlsx')).arrayBuffer();
  const items = await listar('');
  const f = items.filter((i) => i.file && i.name.startsWith(CONFIG.prefijoLibro) && /\.xls[xm]$/i.test(i.name))
    .sort((a, b) => b.lastModifiedDateTime.localeCompare(a.lastModifiedDateTime))[0];
  if (!f) throw new Error('No encuentro el Excel en Documentos/' + CONFIG.carpeta);
  const r = await fetch(f['@microsoft.graph.downloadUrl']);
  S.libroNombre = f.name; S.libroFecha = f.lastModifiedDateTime;
  return r.arrayBuffer();
}
async function pendientesOneDrive() {
  // lo que sigue en Gastos/App sin importar = pendiente (también lo apuntado desde otro dispositivo)
  if (DEMO) return;
  const ids = new Set();
  for (const [carpeta, lista] of [['App/apuntes', 'apuntes'], ['App/cambios', 'cambios']]) {
    const items = await listar(carpeta);
    const remotos = [];
    for (const it of items.filter((i) => i.name.endsWith('.json'))) {
      const id = it.name.replace(/\.json$/, ''); ids.add(id);
      const local = S[lista].find((a) => a.id === id);
      if (local) { remotos.push(local); continue; }
      try { remotos.push(await (await fetch(it['@microsoft.graph.downloadUrl'])).json()); } catch (e) { /* ignora */ }
    }
    // conserva los locales aún no subidos (están en la cola)
    const enCola = new Set(S.cola.filter((o) => !o.borrar).map((o) => o.obj.id));
    S[lista] = [...remotos, ...S[lista].filter((a) => enCola.has(a.id) && !ids.has(a.id))];
  }
  guardarLocal();
}
async function recargar(silencioso) {
  try {
    if (!silencioso) aviso('Leyendo el Excel de OneDrive…');
    await procesarCola();
    const buf = await descargarLibro();
    const hojas = await XLSXLite.read(buf, ['Cuentas', 'Categorias', 'Subcategorias', 'Movimientos', 'TiposCambio', 'Resumen']);
    S.modelo = construirModelo(hojas);
    S.modelo.leido = new Date().toISOString(); S.modelo.libro = S.libroNombre || 'demo'; S.modelo.libroFecha = S.libroFecha || '';
    store('modelo', S.modelo);
    await pendientesOneDrive();
    if (!silencioso) aviso('Excel actualizado ✓');
  } catch (e) { if (!/Redirigiendo/.test(e.message)) aviso(e.message); }
  pintar();
}
function construirModelo(h) {
  const iso = XLSXLite.serialToISO, num = (x) => (typeof x === 'number' ? x : 0);
  const cuentas = (h.Cuentas || []).slice(1).filter((r) => r && r[0]).map((r) => ({
    id: r[0], entidad: r[1] || '', nombre: r[2] || '', moneda: r[3] || 'EUR', tipo: r[4] || '', saldoIni: num(r[5]),
    baja: iso(r[7]), activa: r[8] !== false, saldo: num(r[10]), nmov: num(r[12]) }));
  const cats = (h.Categorias || []).slice(1).filter((r) => r && r[0]).map((r) => ({
    cod: r[0], tipo: r[1] || 'Gasto', nombre: r[2] || '', baja: iso(r[4]), activa: r[5] !== false, nmov: num(r[9]) }));
  const subs = (h.Subcategorias || []).slice(1).filter((r) => r && r[0]).map((r) => ({
    cod: r[0], cat: r[1], nombre: r[2] || '', baja: iso(r[4]), tipo: r[7] || '', activa: r[9] !== false, nmov: num(r[11]) }));
  const movs = [];
  (h.Movimientos || []).forEach((r, i) => {
    if (!r || i === 0 || r[0] == null || !r[1]) return;
    movs.push({ fila: i + 1, fecha: iso(r[0]), cuenta: r[1], importe: num(r[2]), desc: r[4] || '', origen: r[5] || '', notas: r[8] || '',
      moneda: r[9] || '', tipo: r[10] || '', sub: r[11] || '', cat: r[12] || '', EUR: num(r[16]), RON: num(r[17]), USD: num(r[18]) });
  });
  const tc = (h.TiposCambio || []).slice(1).filter((r) => r && typeof r[0] === 'number' && r[1]).map((r) => ({ mes: iso(r[0]).slice(0, 7), RON: r[1], USD: r[2] }));
  const rs = h.Resumen || [];
  const valor = {}; rs.slice(7, 40).forEach((r) => { if (r && r[0] && typeof r[5] === 'number') valor[r[0]] = { v: r[5], fecha: iso(r[7]) }; });
  const hoyTC = { USD: num(rs[3]?.[4]) || tc.at(-1)?.USD || 1.07, RON: num(rs[4]?.[4]) || tc.at(-1)?.RON || 5.35, fecha: iso(rs[2]?.[4]) };
  for (const c of cuentas) if (valor[c.id] && Math.abs(valor[c.id].v - c.saldo) > 0.005) { c.valor = valor[c.id].v; c.fechaValor = valor[c.id].fecha; }
  return { cuentas, cats, subs, movs, tc, hoyTC };
}

/* ------------------------------------------------------------------ modelo + pendientes (vista combinada) */
function vista() {
  const m = S.modelo || { cuentas: [], cats: [], subs: [], movs: [], tc: [], hoyTC: { USD: 1.07, RON: 5.35 } };
  const cats = m.cats.map((c) => ({ ...c })), subs = m.subs.map((s) => ({ ...s }));
  const reclas = {};
  const borrados = new Set(), quitados = new Set(), editados = {};
  for (const c of S.cambios) {
    if (c.accion === 'cat_nueva') cats.push({ cod: c.cod, tipo: c.tipo, nombre: c.nombre, activa: true, nmov: 0, pendiente: true });
    if (c.accion === 'sub_nueva') subs.push({ cod: c.cod, cat: c.cat, nombre: c.nombre, tipo: (cats.find((x) => x.cod === c.cat) || {}).tipo, activa: true, nmov: 0, pendiente: true });
    if (c.accion === 'renombrar_cat') { const x = cats.find((k) => k.cod === c.cod); if (x) x.nombre = c.nombre; }
    if (c.accion === 'renombrar_sub') { const x = subs.find((k) => k.cod === c.cod); if (x) x.nombre = c.nombre; }
    if (c.accion === 'baja_cat') { const x = cats.find((k) => k.cod === c.cod); if (x) { x.baja = c.fecha; x.activa = c.fecha > hoy(); } }
    if (c.accion === 'baja_sub') { const x = subs.find((k) => k.cod === c.cod); if (x) { x.baja = c.fecha; x.activa = c.fecha > hoy(); } }
    if (c.accion === 'eliminar_cat' || c.accion === 'eliminar_sub') borrados.add(c.cod);
    if (c.accion === 'reclasificar') for (const it of c.movs) reclas[it.fila] = c.sub;
    if (c.accion === 'eliminar_mov') for (const it of c.movs) quitados.add(it.fila);
    if (c.accion === 'editar_mov') editados[c.fila] = c.nuevo;
  }
  const catsV = cats.filter((c) => !borrados.has(c.cod)), subsV = subs.filter((s) => !borrados.has(s.cod) && !borrados.has(s.cat));
  for (const s of subsV) { const c = catsV.find((k) => k.cod === s.cat); if (c && !s.tipo) s.tipo = c.tipo; if (c && !c.activa) s.activa = false; }
  const subPorCod = Object.fromEntries(subsV.map((s) => [s.cod, s]));
  const tipoSub = (cod) => subPorCod[cod]?.tipo || '';
  const tasa = (cur, mes) => { if (cur === 'EUR') return 1; const t = m.tc.filter((x) => x.mes <= mes).at(-1) || m.tc[0] || { RON: m.hoyTC.RON, USD: m.hoyTC.USD }; return t[cur] || 1; };
  // El control empieza el 1/1/2027: lo de 2026 se queda en el Excel solo como referencia (no se ve ni cuenta aquí).
  const movs = m.movs.filter((x) => x.fecha >= INICIO_CONTROL && !quitados.has(x.fila)).map((x) => {
    const e = editados[x.fila];
    const sub = (e && e.sub) || reclas[x.fila] || x.sub;
    const y = { ...x, sub, cat: subPorCod[sub]?.cat || x.cat, tipo: sub !== x.sub ? tipoSub(sub) : x.tipo, reclasificado: !!reclas[x.fila], corregido: !!e };
    if (e) {
      Object.assign(y, { fecha: e.fecha, cuenta: e.cuenta, importe: e.importe, desc: e.desc, notas: e.nota });
      if (e.importe !== x.importe && x.importe) { const f = e.importe / x.importe; y.EUR = x.EUR * f; y.RON = x.RON * f; y.USD = x.USD * f; }
    }
    return y;
  });
  const monedaDe = (id) => (m.cuentas.find((c) => c.id === id) || {}).moneda || 'EUR';
  const conv = (imp, cur, fecha) => { const mes = fecha.slice(0, 7), e = imp / tasa(cur, mes); return { EUR: e, RON: e * tasa('RON', mes), USD: e * tasa('USD', mes) }; };
  for (const a of S.apuntes) {
    const filas = a.tipo === 'traspaso'
      ? [{ cuenta: a.cuenta, importe: -Math.abs(a.importe) }, { cuenta: a.destino, importe: Math.abs(a.importe_destino ?? a.importe) }]
      : [{ cuenta: a.cuenta, importe: a.importe }];
    for (const f of filas) {
      const cur = monedaDe(f.cuenta);
      movs.push({ fila: null, idApunte: a.id, fecha: a.fecha, cuenta: f.cuenta, importe: f.importe, desc: a.desc || '', notas: a.nota || '', moneda: cur,
        tipo: tipoSub(a.sub), sub: a.sub, cat: subPorCod[a.sub]?.cat || a.sub.slice(0, 3), pendiente: true, ...conv(f.importe, cur, a.fecha) });
    }
  }
  movs.sort((a, b) => (a.fecha < b.fecha ? 1 : a.fecha > b.fecha ? -1 : (b.fila || 1e9) - (a.fila || 1e9)));
  const saldos = m.cuentas.map((c) => ({ ...c, saldoExcel: c.saldo, saldo: c.saldo + S.apuntes.reduce((t, a) => t
    + (a.tipo === 'traspaso' ? (a.cuenta === c.id ? -Math.abs(a.importe) : 0) + (a.destino === c.id ? Math.abs(a.importe_destino ?? a.importe) : 0)
      : (a.cuenta === c.id ? a.importe : 0)), 0) }));
  return { cats: catsV, subs: subsV, subPorCod, movs, cuentas: saldos, hoyTC: m.hoyTC, tasa };
}
const nombreSub = (V, cod) => { const s = V.subPorCod[cod]; if (!s) return cod || 'Sin categoría'; const c = V.cats.find((k) => k.cod === s.cat); return (c ? c.nombre + ' › ' : '') + s.nombre; };
const nombreCat = (V, cod) => (V.cats.find((k) => k.cod === cod) || {}).nombre || cod;

/* ------------------------------------------------------------------ UI genérica */
function aviso(t) { const el = $('#aviso'); el.textContent = t; el.classList.add('ver'); clearTimeout(aviso.t); aviso.t = setTimeout(() => el.classList.remove('ver'), 3200); }
function hoja(html, alCerrar) {
  const fondo = document.createElement('div'); fondo.className = 'fondo';
  fondo.innerHTML = `<div class="hoja"><div class="asa"></div>${html}</div>`;
  document.body.appendChild(fondo);
  const cerrar = () => { fondo.remove(); alCerrar && alCerrar(); };
  fondo.addEventListener('click', (e) => { if (e.target === fondo) cerrar(); });
  $$('[data-cerrar]', fondo).forEach((b) => b.addEventListener('click', cerrar));
  return { el: fondo, cerrar };
}
function ir(v) { S.vista = v; S.seleccion.clear(); window.scrollTo(0, 0); pintar(); }

/* ------------------------------------------------------------------ vistas */
function pintar() {
  const V = vista();
  $$('nav button').forEach((b) => b.classList.toggle('on', b.dataset.v === S.vista));
  const pend = S.apuntes.length + S.cambios.length;
  $('#estado').innerHTML = (S.modelo ? `Excel leído ${new Date(S.modelo.leido).toLocaleString('es-ES', { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' })}` : 'Sin datos del Excel')
    + (pend ? ` · <b>${pend} pendiente${pend > 1 ? 's' : ''} de pasar al Excel</b>` : '') + (S.cola.length ? ` · ${S.cola.length} sin subir` : '');
  const v = { inicio: vInicio, apuntar: vApuntar, movs: vMovs, cats: vCats, cuentas: vCuentas, ajustes: vAjustes }[S.vista] || vInicio;
  document.body.classList.toggle('en-juego', S.vista === 'juego');
  if (S.vista === 'juego') { pintaJuego(); return; }
  $('#main').innerHTML = ''; v(V, $('#main'));
}

function totalesMes(V, mes) {
  let ing = 0, gas = 0; const porCat = {};
  for (const x of V.movs) {
    if (x.fecha.slice(0, 7) !== mes) continue;
    const val = x[S.moneda];
    if (x.tipo === 'Ingreso') ing += val;
    if (x.tipo === 'Gasto') { gas -= val; porCat[x.cat] = (porCat[x.cat] || 0) - val; }
  }
  return { ing, gas, porCat };
}

function vInicio(V, el) {
  const mes = S.mesInicio || (V.movs.some((x) => x.fecha.startsWith(hoy().slice(0, 7))) ? hoy().slice(0, 7) : (V.movs[0]?.fecha || hoy()).slice(0, 7));
  const { ing, gas, porCat } = totalesMes(V, mes);
  const filas = Object.entries(porCat).sort((a, b) => b[1] - a[1]);
  const max = Math.max(1, ...filas.map((f) => f[1]));
  let nombreMes = new Date(mes + '-15').toLocaleDateString('es-ES', { month: 'long', year: 'numeric' }); nombreMes = nombreMes[0].toUpperCase() + nombreMes.slice(1);
  el.innerHTML = `
  <button class="j-entrada" id="bJuego"><span class="j-mini">Ñ</span>Palabra del día${juegoHechoHoy() ? ' <small>· hecha ✓</small>' : ''}</button>
  <section class="tarjeta">
    <div class="fila-tit"><button class="mini" id="mPrev">‹</button><h3>${nombreMes}</h3><button class="mini" id="mNext">›</button>
      <select id="mon" class="corto">${['EUR', 'RON', 'USD'].map((c) => `<option ${c === S.moneda ? 'selected' : ''}>${c}</option>`).join('')}</select></div>
    <div class="kpis"><div><span>Ingresos</span><b class="verde">${fmt(ing, S.moneda)}</b></div>
      <div><span>Gastos</span><b class="rojo">${fmt(gas, S.moneda)}</b></div>
      <div><span>Ahorro</span><b>${fmt(ing - gas, S.moneda)}</b></div></div>
    <div class="barras">${filas.map(([c, v]) => `<button class="barra" data-cat="${esc(c)}"><span>${esc(nombreCat(V, c))}</span><i style="width:${(v / max) * 100}%"></i><b>${fmt(v)}</b></button>`).join('') || '<p class="gris">Sin gastos este mes.</p>'}</div>
  </section>
  <div class="botones3"><button class="grande rojo-bg" data-t="gasto">− Gasto</button><button class="grande verde-bg" data-t="ingreso">+ Ingreso</button><button class="grande azul-bg" data-t="traspaso">⇄ Traspaso</button></div>`;
  $('#mon', el).onchange = (e) => { S.moneda = e.target.value; store('moneda', S.moneda); pintar(); };
  const mover = (k) => { const d = new Date(mes + '-15'); d.setMonth(d.getMonth() + k); S.mesInicio = d.toISOString().slice(0, 7); pintar(); };
  $('#bJuego', el).onclick = () => ir('juego');
  $('#mPrev', el).onclick = () => mover(-1); $('#mNext', el).onclick = () => mover(1);
  $$('.barra', el).forEach((b) => b.onclick = () => detalleCategoria(b.dataset.cat, mes));
  $$('[data-t]', el).forEach((b) => b.onclick = () => { S.tipoApunte = b.dataset.t; S.editando = null; ir('apuntar'); });
}

function opcionesCuentas(V, sel) {
  const g = {};
  for (const c of V.cuentas.filter((c) => c.activa || c.id === sel)) (g[c.entidad] = g[c.entidad] || []).push(c);
  return Object.entries(g).map(([e, cs]) => `<optgroup label="${esc(e)}">${cs.map((c) => `<option value="${esc(c.id)}" ${c.id === sel ? 'selected' : ''}>${esc(c.entidad)} · ${esc(c.nombre)} (${c.moneda})</option>`).join('')}</optgroup>`).join('');
}
function catsDeTipo(V, tipo) {
  const ok = tipo === 'ingreso' ? ['Ingreso'] : tipo === 'traspaso' ? ['Transferencia'] : ['Gasto', 'Reembolsable'];
  return V.cats.filter((c) => c.activa && ok.includes(c.tipo) && subsDeCat(V, c.cod, tipo).length);
}
function subsDeCat(V, cat, tipo) {
  return V.subs.filter((s) => s.cat === cat && s.activa && (tipo === 'ingreso' ? ['Ingreso', 'Reembolsable'].includes(s.tipo) : tipo === 'traspaso' ? s.tipo === 'Transferencia' : ['Gasto', 'Reembolsable'].includes(s.tipo)));
}

function vApuntar(V, el) {
  const ed = S.editando ? S.apuntes.find((a) => a.id === S.editando) : null;
  const tipo = ed ? ed.tipo : (S.tipoApunte || 'gasto');
  const ult = store('ultimo') || {};
  const cuenta = ed?.cuenta || ult['cuenta_' + tipo] || (V.cuentas.find((c) => c.activa) || {}).id;
  let sub = ed?.sub || ult['sub_' + tipo] || '';
  if (!V.subPorCod[sub]) sub = '';
  let cat = sub ? V.subPorCod[sub].cat : (catsDeTipo(V, tipo)[0] || {}).cod;
  el.innerHTML = `
  <div class="seg">${['gasto', 'ingreso', 'traspaso'].map((t) => `<button data-tt="${t}" class="${t === tipo ? 'on' : ''}">${{ gasto: 'Gasto', ingreso: 'Ingreso', traspaso: 'Traspaso' }[t]}</button>`).join('')}</div>
  <form id="f" class="form">
    <label>Fecha<input type="date" name="fecha" value="${ed?.fecha || hoy()}" required></label>
    <label>${tipo === 'traspaso' ? 'Sale de' : 'Cuenta'}<select name="cuenta">${opcionesCuentas(V, cuenta)}</select></label>
    <label>Importe <span class="gris" id="curA"></span><input name="importe" inputmode="decimal" placeholder="0,00" value="${ed ? Math.abs(ed.importe).toString().replace('.', ',') : ''}" required autocomplete="off"></label>
    ${tipo === 'traspaso' ? `
      <label>Entra en<select name="destino">${opcionesCuentas(V, ed?.destino || ult.destino)}</select></label>
      <label id="lblDest">Importe que entra <span class="gris" id="curB"></span><input name="importe_destino" inputmode="decimal" placeholder="igual que el que sale" value="${ed?.importe_destino != null ? String(ed.importe_destino).replace('.', ',') : ''}"></label>` : ''}
    <label>Categoría<select name="cat">${catsDeTipo(V, tipo).map((c) => `<option value="${c.cod}" ${c.cod === cat ? 'selected' : ''}>${esc(c.nombre)}</option>`).join('')}</select></label>
    <label>Subcategoría<select name="sub"></select></label>
    <label>Descripción<input name="desc" value="${esc(ed?.desc || '')}" placeholder="${tipo === 'gasto' ? 'Kaufland, comida…' : ''}"></label>
    <label>Nota<input name="nota" value="${esc(ed?.nota || '')}"></label>
    <button class="grande ${tipo === 'gasto' ? 'rojo-bg' : tipo === 'ingreso' ? 'verde-bg' : 'azul-bg'}" type="submit">${ed ? 'Guardar cambios' : 'Guardar'}</button>
    ${ed ? '<button type="button" class="grande borde" id="borrar">Borrar este apunte</button>' : ''}
  </form>`;
  const f = $('#f', el);
  const pintarSubs = () => {
    const ss = subsDeCat(V, f.cat.value, tipo);
    f.sub.innerHTML = ss.map((s) => `<option value="${s.cod}" ${s.cod === sub ? 'selected' : ''}>${esc(s.nombre)}</option>`).join('');
  };
  const monedas = () => {
    const ca = V.cuentas.find((c) => c.id === f.cuenta.value); $('#curA', el).textContent = ca ? '(' + ca.moneda + ')' : '';
    if (f.destino) {
      const cb = V.cuentas.find((c) => c.id === f.destino.value); $('#curB', el).textContent = cb ? '(' + cb.moneda + ')' : '';
      const distinta = ca && cb && ca.moneda !== cb.moneda;
      $('#lblDest', el).style.display = distinta ? '' : 'none';
      if (f.importe_destino) f.importe_destino.placeholder = cb ? 'importe en ' + cb.moneda : '';
      if (!ed && distinta && f.sub.value === 'MOV01' && [...f.sub.options].some((o) => o.value === 'MOV02')) f.sub.value = 'MOV02';
    }
  };
  pintarSubs(); monedas();
  f.cat.onchange = () => { sub = ''; pintarSubs(); };
  f.cuenta.onchange = monedas; if (f.destino) f.destino.onchange = monedas;
  $$('[data-tt]', el).forEach((b) => b.onclick = () => { if (ed) return; S.tipoApunte = b.dataset.tt; pintar(); });
  if (ed) $('#borrar', el).onclick = () => { if (confirm('¿Borrar este apunte?')) { borrarApunte(ed.id); ir('movs'); } };
  f.onsubmit = (e) => {
    e.preventDefault();
    const n = (s) => parseFloat(String(s).replace(/\./g, '').replace(',', '.'));
    const imp = n(f.importe.value);
    if (!(imp > 0)) return aviso('Pon un importe mayor que 0');
    if (!f.sub.value) return aviso('Elige una subcategoría');
    const a = { id: ed?.id || nuevoId(), creado: ed?.creado || new Date().toISOString(), tipo, fecha: f.fecha.value, cuenta: f.cuenta.value,
      importe: tipo === 'gasto' ? -imp : imp, sub: f.sub.value, desc: f.desc.value.trim(), nota: f.nota.value.trim() };
    if (tipo === 'traspaso') {
      if (f.destino.value === f.cuenta.value) return aviso('Origen y destino son la misma cuenta');
      a.destino = f.destino.value;
      const ca = V.cuentas.find((c) => c.id === a.cuenta), cb = V.cuentas.find((c) => c.id === a.destino);
      a.importe_destino = ca.moneda === cb.moneda ? imp : n(f.importe_destino.value);
      if (!(a.importe_destino > 0)) return aviso('Pon el importe que entra en ' + cb.moneda);
    }
    S.apuntes = S.apuntes.filter((x) => x.id !== a.id).concat(a);
    ult['cuenta_' + tipo] = a.cuenta; ult['sub_' + tipo] = a.sub; if (a.destino) ult.destino = a.destino; store('ultimo', ult);
    guardarLocal();
    if (!DEMO) encolar({ rel: 'App/apuntes/' + a.id + '.json', obj: a });
    aviso(ed ? 'Apunte modificado ✓' : 'Apuntado ✓ ' + fmt(imp, V.cuentas.find((c) => c.id === a.cuenta)?.moneda));
    S.editando = null;
    if (ed) ir('movs'); else { f.importe.value = ''; f.desc.value = ''; f.nota.value = ''; f.importe.focus(); }
  };
}
function borrarApunte(id) {
  S.apuntes = S.apuntes.filter((a) => a.id !== id); guardarLocal();
  if (!DEMO) encolar({ rel: 'App/apuntes/' + id + '.json', borrar: true });
}
function guardarCambio(c) {
  c.id = c.id || nuevoId(); c.creado = new Date().toISOString();
  S.cambios.push(c); guardarLocal();
  if (!DEMO) encolar({ rel: 'App/cambios/' + c.id + '.json', obj: c });
}

function filaMov(V, x, sel) {
  const cur = x.moneda;
  return `<div class="mov ${x.pendiente || x.corregido ? 'pend' : ''} ${sel ? 'sel' : ''}" data-k="${x.fila || 'a' + x.idApunte}">
    <div class="m1"><span>${esc(x.desc || nombreSub(V, x.sub))}</span><b class="${x.importe < 0 ? 'rojo' : 'verde'}">${fmt(x.importe, cur)}</b></div>
    <div class="m2"><span>${x.fecha.split('-').reverse().join('/')} · ${esc(x.cuenta)}</span><span>${esc(nombreSub(V, x.sub))}${x.pendiente ? ' · pendiente' : ''}${x.reclasificado ? ' · reclasificado' : ''}${x.corregido ? ' · corregido' : ''}</span></div></div>`;
}
function vMovs(V, el) {
  const F = S.filtro || (S.filtro = { texto: '', mes: '', cuenta: '', cat: '' });
  if (F.mes && F.mes.length === 7) { F.anio = F.mes.slice(0, 4); F.m = F.mes.slice(5, 7); F.mes = ''; }   // filtros antiguos
  const años = [...new Set(V.movs.map((x) => x.fecha.slice(0, 4)).concat([hoy().slice(0, 4)]))].sort().reverse();
  const MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
  let lista = V.movs.filter((x) => (!F.anio || x.fecha.startsWith(F.anio)) && (!F.m || x.fecha.slice(5, 7) === F.m) && (!F.cuenta || x.cuenta === F.cuenta) && (!F.cat || x.cat === F.cat)
    && (!F.texto || sinAcentos((x.desc + ' ' + x.notas + ' ' + nombreSub(V, x.sub)).toLowerCase()).includes(sinAcentos(F.texto.toLowerCase()))));
  const todos = lista, total = lista.length; lista = lista.slice(0, 300);
  const sel = S.seleccion;
  el.innerHTML = `
  <div class="filtros"><input id="ft" type="search" placeholder="Buscar…" value="${esc(F.texto)}">
    <select id="fa"><option value="">Todos los años</option>${años.map((y) => `<option ${y === F.anio ? 'selected' : ''}>${y}</option>`).join('')}</select>
    <select id="fm"><option value="">Todos los meses</option>${MESES.map((n, i) => { const v = String(i + 1).padStart(2, '0'); return `<option value="${v}" ${v === F.m ? 'selected' : ''}>${n}</option>`; }).join('')}</select>
    <select id="fc"><option value="">Todas las cuentas</option>${V.cuentas.map((c) => `<option value="${esc(c.id)}" ${c.id === F.cuenta ? 'selected' : ''}>${esc(c.id)}</option>`).join('')}</select>
    <select id="fk"><option value="">Todas las categorías</option>${V.cats.map((c) => `<option value="${c.cod}" ${c.cod === F.cat ? 'selected' : ''}>${esc(c.nombre)}</option>`).join('')}</select></div>
  <div class="barra-sel"><span>${total} movimientos${total > 300 ? ' (se ven 300)' : ''}${sumas(V, todos)}</span>
    <button class="mini" id="modoSel">${S.modoSel ? 'Cancelar' : 'Seleccionar'}</button>
    ${S.modoSel ? `<button class="mini azul-bg" id="reclas" ${sel.size ? '' : 'disabled'}>Cambiar categoría (${sel.size})</button>` : ''}</div>
  <div id="lista">${lista.map((x) => filaMov(V, x, sel.has(String(x.fila || 'a' + x.idApunte)))).join('') || '<p class="gris">Nada que mostrar.</p>'}</div>`;
  const upd = () => { F.texto = $('#ft', el).value; F.anio = $('#fa', el).value; F.m = $('#fm', el).value; F.cuenta = $('#fc', el).value; F.cat = $('#fk', el).value; pintar(); };
  $('#ft', el).onchange = upd; $('#fa', el).onchange = upd; $('#fm', el).onchange = upd; $('#fc', el).onchange = upd; $('#fk', el).onchange = upd;
  $('#modoSel', el).onclick = () => { S.modoSel = !S.modoSel; sel.clear(); pintar(); };
  if ($('#reclas', el)) $('#reclas', el).onclick = () => elegirSub(V, (cod) => reclasificar(V, [...sel], cod), 'Nueva categoría para ' + sel.size + ' movimientos');
  $$('.mov', el).forEach((d) => d.onclick = () => {
    const k = d.dataset.k;
    if (S.modoSel) { sel.has(k) ? sel.delete(k) : sel.add(k); d.classList.toggle('sel'); $('#reclas', el).disabled = !sel.size; $('#reclas', el).textContent = `Cambiar categoría (${sel.size})`; return; }
    const x = V.movs.find((m) => String(m.fila || 'a' + m.idApunte) === k);
    fichaMov(V, x);
  });
}
function fichaMov(V, x) {
  const h = hoja(`<h3>${esc(x.desc || 'Movimiento')}</h3>
    <dl><dt>Fecha</dt><dd>${x.fecha.split('-').reverse().join('/')}</dd><dt>Cuenta</dt><dd>${esc(x.cuenta)}</dd>
    <dt>Importe</dt><dd>${fmt(x.importe, x.moneda)} · ${fmt(x.EUR, 'EUR')}</dd><dt>Categoría</dt><dd>${esc(nombreSub(V, x.sub))}</dd>
    ${x.notas ? `<dt>Notas</dt><dd>${esc(x.notas)}</dd>` : ''}<dt>Estado</dt><dd>${x.pendiente ? 'Pendiente de pasar al Excel' : 'En el Excel (fila ' + x.fila + ')'}</dd></dl>
    ${x.pendiente ? '<button class="grande azul-bg" id="ed">Modificar</button><button class="grande rojo-bg" id="del">Eliminar</button>'
      : '<button class="grande azul-bg" id="cor">Corregir</button><button class="grande borde" id="rc">Cambiar solo la categoría</button><button class="grande rojo-bg" id="del">Eliminar</button>'}
    <button class="grande borde" data-cerrar>Cerrar</button>`);
  if (x.pendiente) {
    $('#ed', h.el).onclick = () => { h.cerrar(); S.editando = x.idApunte; ir('apuntar'); };
    $('#del', h.el).onclick = () => { if (confirm('¿Eliminar este apunte' + (x.importe_destino != null || V.movs.filter((m) => m.idApunte === x.idApunte).length > 1 ? ' (las dos partes del traspaso)' : '') + '?')) { h.cerrar(); borrarApunte(x.idApunte); aviso('Eliminado ✓'); pintar(); } };
    return;
  }
  $('#rc', h.el).onclick = () => { h.cerrar(); elegirSub(V, (cod) => reclasificar(V, [String(x.fila)], cod)); };
  $('#cor', h.el).onclick = () => { h.cerrar(); corregirMov(V, x); };
  $('#del', h.el).onclick = () => {
    const otra = otraParte(V, x);
    if (!confirm('¿Eliminar este movimiento del Excel?\n' + x.fecha.split('-').reverse().join('/') + ' · ' + x.cuenta + ' · ' + fmt(x.importe, x.moneda))) return;
    const lista = [x];
    if (otra && confirm('Es un traspaso. ¿Elimino también la otra parte?\n' + otra.cuenta + ' · ' + fmt(otra.importe, otra.moneda))) lista.push(otra);
    h.cerrar();
    guardarCambio({ accion: 'eliminar_mov', movs: lista.map((m) => ({ fila: m.fila, fecha: m.fecha, cuenta: m.cuenta, importe: m.importe, desc: m.desc })) });
    aviso(lista.length > 1 ? 'Eliminados ✓ (se quitan del Excel al importar)' : 'Eliminado ✓ (se quita del Excel al importar)'); pintar();
  };
}
// la otra parte de un traspaso: fila vecina, misma fecha, tipo Transferencia, signo contrario
function otraParte(V, x) {
  if (x.tipo !== 'Transferencia' || !x.fila) return null;
  return V.movs.find((m) => (m.fila === x.fila + 1 || m.fila === x.fila - 1) && m.tipo === 'Transferencia' && m.fecha === x.fecha
    && Math.sign(m.importe) === -Math.sign(x.importe) && m.cuenta !== x.cuenta) || null;
}
function sumas(V, lista) {
  let ing = 0, gas = 0;
  for (const x of lista) { if (x.tipo === 'Ingreso') ing += x[S.moneda] || 0; if (x.tipo === 'Gasto') gas -= x[S.moneda] || 0; }
  return lista.length ? ` · ingresos ${fmt(ing, S.moneda)} · gastos ${fmt(gas, S.moneda)}` : '';
}
function corregirMov(V, x) {
  const orig = V.movs.find((m) => m.fila === x.fila) || x;
  let sub = x.sub;
  const h = hoja(`<h3>Corregir movimiento</h3><form id="fc" class="form">
    <label>Fecha<input type="date" name="fecha" value="${x.fecha}" required></label>
    <label>Cuenta<select name="cuenta">${opcionesCuentas(V, x.cuenta)}</select></label>
    <label>Importe <span class="gris">(en negativo si sale de la cuenta)</span><input name="importe" inputmode="decimal" value="${String(x.importe).replace('.', ',')}" required autocomplete="off"></label>
    <label>Categoría<button type="button" class="ancho borde" id="bsub">${esc(nombreSub(V, sub))}</button></label>
    <label>Descripción<input name="desc" value="${esc(x.desc || '')}"></label>
    <label>Nota<input name="nota" value="${esc(x.notas || '')}"></label>
    <button class="grande azul-bg" type="submit">Guardar corrección</button><button type="button" class="grande borde" data-cerrar>Cancelar</button></form>`);
  const f = $('#fc', h.el);
  $('#bsub', h.el).onclick = () => elegirSub(V, (cod) => { sub = cod; $('#bsub', h.el).textContent = nombreSub(V, cod); }, 'Categoría');
  f.onsubmit = (e) => {
    e.preventDefault();
    const imp = parseFloat(String(f.importe.value).replace(/\s/g, '').replace(/\.(?=\d{3}(\D|$))/g, '').replace(',', '.'));
    if (isNaN(imp) || imp === 0) return aviso('Pon un importe distinto de 0');
    const base = S.modelo.movs.find((m) => m.fila === x.fila) || orig;
    const previa = S.cambios.find((c) => c.accion === 'editar_mov' && c.fila === x.fila);   // una sola corrección por fila (mismo fichero)
    S.cambios = S.cambios.filter((c) => c !== previa);
    guardarCambio({ id: previa?.id, accion: 'editar_mov', fila: x.fila, fecha: base.fecha, cuenta: base.cuenta, importe: base.importe, desc: base.desc,
      nuevo: { fecha: f.fecha.value, cuenta: f.cuenta.value, importe: imp, sub, desc: f.desc.value.trim(), nota: f.nota.value.trim() } });
    h.cerrar(); aviso('Corregido ✓ (se pasa al Excel al importar)'); pintar();
  };
}
function elegirSub(V, alElegir, titulo) {
  const grupos = V.cats.filter((c) => c.activa).map((c) => `<optgroup label="${esc(c.nombre)}">${V.subs.filter((s) => s.cat === c.cod && s.activa).map((s) => `<option value="${s.cod}">${esc(s.nombre)}</option>`).join('')}</optgroup>`).join('');
  const h = hoja(`<h3>${esc(titulo || 'Nueva categoría')}</h3><select id="ns" class="ancho">${grupos}</select>
    <button class="grande azul-bg" id="ok">Aplicar</button><button class="grande borde" data-cerrar>Cancelar</button>`);
  $('#ok', h.el).onclick = () => { const v = $('#ns', h.el).value; h.cerrar(); alElegir(v); };
}
function reclasificar(V, claves, cod) {
  const filas = [];
  for (const k of claves) {
    if (k.startsWith('a')) { const a = S.apuntes.find((x) => x.id === k.slice(1)); if (a) { a.sub = cod; guardarLocal(); if (!DEMO) encolar({ rel: 'App/apuntes/' + a.id + '.json', obj: a }); } continue; }
    const x = V.movs.find((m) => String(m.fila) === k); if (!x) continue;
    filas.push({ fila: x.fila, fecha: x.fecha, cuenta: x.cuenta, importe: x.importe, desc: x.desc });
  }
  if (filas.length) guardarCambio({ accion: 'reclasificar', sub: cod, movs: filas });
  S.modoSel = false; S.seleccion.clear();
  aviso(`${claves.length} movimiento${claves.length > 1 ? 's' : ''} → ${nombreSub(V, cod)}`); pintar();
}

function detalleCategoria(cat, mes) {
  const V = vista();
  const año = (mes || hoy()).slice(0, 4);
  const per = mes || año;
  const xs = V.movs.filter((x) => x.cat === cat && x.fecha.startsWith(per));
  const tot = xs.reduce((t, x) => t + x[S.moneda], 0);
  const porCuenta = {}, porSub = {};
  for (const x of xs) { porCuenta[x.cuenta] = (porCuenta[x.cuenta] || 0) + x[S.moneda]; porSub[x.sub] = (porSub[x.sub] || 0) + x[S.moneda]; }
  const h = hoja(`<h3>${esc(nombreCat(V, cat))} · ${per}</h3>
    <div class="kpis"><div><span>Total (${xs.length} mov.)</span><b>${fmt(tot, S.moneda)}</b></div></div>
    <h4>Por subcategoría</h4>${Object.entries(porSub).sort((a, b) => a[1] - b[1]).map(([s, v]) => `<div class="linea"><span>${esc((V.subPorCod[s] || {}).nombre || s)}</span><b>${fmt(v)}</b></div>`).join('')}
    <h4>Por cuenta</h4>${Object.entries(porCuenta).sort((a, b) => a[1] - b[1]).map(([c, v]) => `<div class="linea"><span>${esc(c)}</span><b>${fmt(v)}</b></div>`).join('')}
    <h4>Movimientos</h4>${xs.slice(0, 200).map((x) => filaMov(V, x)).join('')}
    <div class="botones2"><button class="grande borde" id="año">Ver todo ${año}</button><button class="grande borde" data-cerrar>Cerrar</button></div>`);
  $('#año', h.el).onclick = () => { h.cerrar(); detalleCategoria(cat, null); };
}

function vCats(V, el) {
  const usosPend = (cod) => S.apuntes.some((a) => a.sub === cod || a.sub.startsWith(cod)) || S.cambios.some((c) => c.accion === 'reclasificar' && c.sub.startsWith(cod));
  const año = hoy().slice(0, 4);
  const totalAño = (pred) => V.movs.filter((x) => x.fecha.startsWith(año) && pred(x)).reduce((t, x) => t + x[S.moneda], 0);
  el.innerHTML = `<div class="barra-sel"><span>Toca una categoría para ver su detalle</span><button class="mini azul-bg" id="nc">+ Categoría</button></div>
  ${V.cats.map((c) => `<section class="cat ${c.activa ? '' : 'inactiva'}">
     <div class="cat-h" data-cat="${c.cod}"><b>${esc(c.nombre)}</b><span class="gris">${c.tipo}${c.activa ? '' : ' · de baja'}${c.pendiente ? ' · nueva' : ''}</span><b>${fmt(totalAño((x) => x.cat === c.cod), S.moneda)}</b></div>
     ${V.subs.filter((s) => s.cat === c.cod).map((s) => `<div class="sub ${s.activa ? '' : 'inactiva'}" data-sub="${s.cod}"><span>${esc(s.nombre)}${s.activa ? '' : ' (baja)'}</span><span class="gris">${s.nmov} mov.</span></div>`).join('')}
     <div class="sub mas" data-nsub="${c.cod}">+ Subcategoría</div><div class="sub mas" data-acat="${c.cod}">⋯ Opciones de ${esc(c.nombre)}</div></section>`).join('')}`;
  $('#nc', el).onclick = () => {
    const h = hoja(`<h3>Nueva categoría</h3><input id="n" class="ancho" placeholder="Nombre">
      <select id="t" class="ancho"><option>Gasto</option><option>Ingreso</option><option>Reembolsable</option></select>
      <input id="s1" class="ancho" placeholder="Primera subcategoría"><button class="grande azul-bg" id="ok">Crear</button><button class="grande borde" data-cerrar>Cancelar</button>`);
    $('#ok', h.el).onclick = () => {
      const n = $('#n', h.el).value.trim(), s1 = $('#s1', h.el).value.trim(); if (!n || !s1) return aviso('Pon nombre y una subcategoría');
      let base = sinAcentos(n).toUpperCase().replace(/[^A-Z]/g, '').slice(0, 3).padEnd(3, 'X'), cod = base, i = 1;
      while (V.cats.some((c) => c.cod === cod)) cod = base.slice(0, 2) + (i++);
      guardarCambio({ accion: 'cat_nueva', cod, tipo: $('#t', h.el).value, nombre: n });
      guardarCambio({ accion: 'sub_nueva', cod: cod + '01', cat: cod, nombre: s1 });
      h.cerrar(); aviso('Categoría creada ✓'); pintar();
    };
  };
  $$('[data-nsub]', el).forEach((d) => d.onclick = () => {
    const cat = d.dataset.nsub;
    const h = hoja(`<h3>Nueva subcategoría en ${esc(nombreCat(V, cat))}</h3><input id="n" class="ancho" placeholder="Nombre"><button class="grande azul-bg" id="ok">Crear</button><button class="grande borde" data-cerrar>Cancelar</button>`);
    $('#ok', h.el).onclick = () => {
      const n = $('#n', h.el).value.trim(); if (!n) return;
      const nums = V.subs.filter((s) => s.cat === cat).map((s) => parseInt(s.cod.slice(cat.length)) || 0);
      const cod = cat + String(Math.max(0, ...nums) + 1).padStart(2, '0');
      guardarCambio({ accion: 'sub_nueva', cod, cat, nombre: n }); h.cerrar(); aviso('Subcategoría creada ✓'); pintar();
    };
  });
  const opciones = (esCat, cod) => {
    const x = esCat ? V.cats.find((c) => c.cod === cod) : V.subs.find((s) => s.cod === cod);
    const nmov = esCat ? V.movs.filter((m) => m.cat === cod).length : V.movs.filter((m) => m.sub === cod).length;
    const borrable = nmov === 0 && !usosPend(cod);
    const h = hoja(`<h3>${esc(x.nombre)}</h3><p class="gris">${nmov} movimientos</p>
      <label>Renombrar<input id="rn" class="ancho" value="${esc(x.nombre)}"></label><button class="grande azul-bg" id="okrn">Guardar nombre</button>
      <label>Dar de baja desde<input id="fb" type="date" class="ancho" value="${hoy()}"></label><button class="grande borde" id="okb">Dar de baja (se conserva el histórico)</button>
      ${borrable ? '<button class="grande rojo-bg" id="del">Eliminar del todo</button>' : `<p class="gris">No se puede eliminar: tiene ${nmov} movimientos. Dale de baja o reclasifícalos antes.</p>`}
      ${!esCat ? '<button class="grande borde" id="ver">Ver sus movimientos</button>' : ''}<button class="grande borde" data-cerrar>Cerrar</button>`);
    const p = esCat ? '_cat' : '_sub';
    $('#okrn', h.el).onclick = () => { const n = $('#rn', h.el).value.trim(); if (n && n !== x.nombre) guardarCambio({ accion: 'renombrar' + p, cod, nombre: n }); h.cerrar(); pintar(); };
    $('#okb', h.el).onclick = () => { guardarCambio({ accion: 'baja' + p, cod, fecha: $('#fb', h.el).value }); h.cerrar(); aviso('Dada de baja ✓'); pintar(); };
    if (borrable) $('#del', h.el).onclick = () => { if (confirm('¿Eliminar ' + x.nombre + ' del todo?')) { guardarCambio({ accion: 'eliminar' + p, cod }); h.cerrar(); aviso('Eliminada ✓'); pintar(); } };
    if (!esCat) $('#ver', h.el).onclick = () => { h.cerrar(); S.filtro = { texto: x.nombre, mes: '', cuenta: '', cat: x.cat }; ir('movs'); };
  };
  $$('[data-acat]', el).forEach((d) => d.onclick = () => opciones(true, d.dataset.acat));
  $$('[data-sub]', el).forEach((d) => d.onclick = () => opciones(false, d.dataset.sub));
  $$('[data-cat]', el).forEach((d) => d.onclick = () => detalleCategoria(d.dataset.cat, null));
}

function vCuentas(V, el) {
  const t = V.hoyTC, rate = (c) => (c === 'EUR' ? 1 : t[c] || 1);
  const aMon = (v, c) => (v / rate(c)) * rate(S.moneda);
  const visibles = V.cuentas.filter((c) => c.activa || Math.abs(c.saldo) > 0.005);
  const porMon = {}; let global = 0;
  const val = (c) => (c.valor != null ? c.valor + (c.saldo - c.saldoExcel) : c.saldo);
  for (const c of visibles) { porMon[c.moneda] = (porMon[c.moneda] || 0) + val(c); global += aMon(val(c), c.moneda); }
  const ents = {}; for (const c of visibles) (ents[c.entidad] = ents[c.entidad] || []).push(c);
  el.innerHTML = `<section class="tarjeta"><div class="fila-tit"><h3>Total global</h3>
      <select id="mon" class="corto">${['EUR', 'RON', 'USD'].map((c) => `<option ${c === S.moneda ? 'selected' : ''}>${c}</option>`).join('')}</select></div>
    <div class="kpis"><div><span>Cambio ${t.fecha ? t.fecha.split('-').reverse().join('/') : ''}: 1 € = ${t.USD} $ = ${t.RON} lei</span><b>${fmt(global, S.moneda)}</b></div></div>
    ${Object.entries(porMon).map(([m, v]) => `<div class="linea"><span>Total en ${m}</span><b>${fmt(v, m)}</b></div>`).join('')}
    <p class="gris">Inversiones a su última valoración (en gris, lo aportado). Incluye lo apuntado y aún no pasado al Excel.</p></section>
  ${Object.entries(ents).map(([e, cs]) => `<section class="tarjeta"><h3>${esc(e)}</h3>${cs.map((c) => `<div class="linea" data-c="${esc(c.id)}"><span>${esc(c.nombre)}${c.valor != null ? `<br><small class="gris">aportado ${fmt(c.saldo, c.moneda)}${c.fechaValor ? ' · valor a ' + c.fechaValor.split('-').reverse().join('/') : ''}</small>` : ''}</span><b class="${val(c) < 0 ? 'rojo' : ''}">${fmt(val(c), c.moneda)}</b></div>`).join('')}</section>`).join('')}`;
  $('#mon', el).onchange = (e) => { S.moneda = e.target.value; store('moneda', S.moneda); pintar(); };
  $$('[data-c]', el).forEach((d) => d.onclick = () => { S.filtro = { texto: '', mes: '', cuenta: d.dataset.c, cat: '' }; ir('movs'); });
}

function vAjustes(V, el) {
  const pedirId = !DEMO && !ID_OK();
  el.innerHTML = (pedirId ? `<section class="tarjeta"><h3>Primera vez: conectar con Microsoft</h3>
    <p class="gris">Pega el «Id. de aplicación (cliente)» del registro de Azure (el mismo de la app de Simona).</p>
    <input id="cid" placeholder="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx" autocomplete="off"><button class="grande azul-bg" id="gcid">Guardar y conectar</button></section>` : '')
  + `<section class="tarjeta"><h3>Cuenta Microsoft</h3><p>${DEMO ? 'Modo demostración (datos de prueba)' : cuentaMS ? esc(cuentaMS.username) : 'Sin iniciar sesión'}</p>
    ${DEMO || pedirId ? '' : cuentaMS ? '<button class="grande borde" id="out">Cerrar sesión</button>' : '<button class="grande azul-bg" id="in">Iniciar sesión</button>'}</section>
  <section class="tarjeta"><h3>Excel</h3><p class="gris">OneDrive › Documentos › ${esc(CONFIG.carpeta)}${S.modelo ? '<br>' + esc(S.modelo.libro) + ' · ' + S.modelo.movs.length + ' movimientos' : ''}</p>
    <button class="grande azul-bg" id="rec">Volver a leer el Excel</button></section>
  <section class="tarjeta"><h3>Pendientes</h3><p>${S.apuntes.length} apuntes y ${S.cambios.length} cambios esperan a la macro «ImportarApp» del Excel.</p>
    ${S.cola.length ? `<p class="rojo">${S.cola.length} sin subir a OneDrive (sin conexión). Se subirán solos.</p><button class="grande borde" id="sub">Reintentar ahora</button>` : ''}</section>`;
  $('#rec', el).onclick = () => recargar();
  if (pedirId) $('#gcid', el).onclick = () => { const v = $('#cid', el).value.trim(); if (!/^[0-9a-f-]{36}$/i.test(v)) return aviso('Ese Id. no tiene el formato correcto'); store('clientId', v); location.reload(); };
  if ($('#in', el)) $('#in', el).onclick = () => token().catch(() => {});
  if ($('#out', el)) $('#out', el).onclick = () => msal.logoutRedirect({ account: cuentaMS });
  if ($('#sub', el)) $('#sub', el).onclick = () => procesarCola().then(pintar);
}

/* ------------------------------------------------------------------ arranque */
window.addEventListener('online', () => procesarCola().then(pintar));
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible' && S.modelo && Date.now() - new Date(S.modelo.leido) > 600000) recargar(true); });
(async () => {
  $$('nav button').forEach((b) => b.onclick = () => { if (b.dataset.v === 'apuntar') { S.editando = null; S.tipoApunte = 'gasto'; } ir(b.dataset.v); });
  $('#ajustes').onclick = () => ir('ajustes');
  pintar();
  if ('serviceWorker' in navigator && !DEMO) navigator.serviceWorker.register('sw.js').catch(() => {});
  await iniciarMSAL();
  if (DEMO || cuentaMS) recargar(!!S.modelo); else { S.vista = 'ajustes'; pintar(); }
})();
