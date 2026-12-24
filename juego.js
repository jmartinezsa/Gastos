"use strict";
// Juego «Palabra del día»: adivinar una palabra de 5 letras en 6 intentos (como el de la app de Simona).
// Verde: letra en su sitio · Naranja: está, pero en otro sitio · Negro: no está.
// Funciona sin internet (las palabras están en palabras.js). Primero sale la palabra del día;
// al acabar, «Otra palabra» da una nueva al azar. Solo guarda «juego» en el iPhone; no toca el Excel.

const JUEGO_INICIO = new Date(2026, 11, 14);   // día 0 de la lista de palabras del día
const JUEGO_ALFABETO = "abcdefghijklmnñopqrstuvwxyz";
const JUEGO_TECLADO = ["qwertyuiop", "asdfghjklñ", "<zxcvbnm>"];

let juego = (() => { try { return JSON.parse(localStorage.getItem("juego") || "null") || {}; } catch (e) { return {}; } })();
let juegoFila = "", juegoMovida = false, juegoSet = null;

const isoLocal = (d) => d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0");
const juegoHoy = () => isoLocal(new Date());
const juegoAyer = () => { const d = new Date(); d.setDate(d.getDate() - 1); return isoLocal(d); };
function juegoGuarda() { try { localStorage.setItem("juego", JSON.stringify(juego)); } catch (e) {} }

// Quita tildes (menos la ñ).
function juegoNormal(s) {
  return String(s || "").toLowerCase().normalize("NFC").replace(/ñ/g, "\u0000").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/\u0000/g, "ñ");
}
function juegoValidas() {
  if (!juegoSet) {
    const v = window.PALABRAS.es.v; juegoSet = new Set();
    for (let i = 0; i < v.length; i += 5) juegoSet.add(v.slice(i, i + 5));
  }
  return juegoSet;
}
function juegoDiaN(d) { return Math.round((new Date(d.getFullYear(), d.getMonth(), d.getDate()) - JUEGO_INICIO) / 86400000); }
function juegoPalabraDia() {
  const d = window.PALABRAS.es.d, n = d.length / 5, i = ((juegoDiaN(new Date()) % n) + n) % n;
  return d.slice(i * 5, i * 5 + 5);
}
function juegoEstado() {
  const e = juego = Object.assign({ dia: "", pal: "", filas: [], fin: false, gano: false, racha: 0, ultima: "", mejor: 0, jugadas: 0, ganadas: 0 }, juego);
  if (e.dia !== juegoHoy() || !e.pal) { e.dia = juegoHoy(); e.pal = juegoPalabraDia(); e.filas = []; e.fin = false; e.gano = false; }
  if (e.ultima !== juegoHoy() && e.ultima !== juegoAyer()) e.racha = 0;   // se rompió la racha
  return e;
}
function juegoHechoHoy() { return juego.ultima === juegoHoy(); }
function juegoOtra() {
  const e = juegoEstado(), d = window.PALABRAS.es.d, n = d.length / 5;
  let p = e.pal;
  while (p === e.pal) { const i = Math.floor(Math.random() * n); p = d.slice(i * 5, i * 5 + 5); }
  e.pal = p; e.filas = []; e.fin = false; e.gano = false; juegoFila = "";
  juegoGuarda(); pintaJuego(); window.scrollTo(0, 0);
}

// Colores de un intento: v = verde, n = naranja, g = negro.
function juegoColores(intento, sol) {
  const r = Array(5).fill("g"), resto = {};
  for (let i = 0; i < 5; i++) { if (intento[i] === sol[i]) r[i] = "v"; else resto[sol[i]] = (resto[sol[i]] || 0) + 1; }
  for (let i = 0; i < 5; i++) if (r[i] !== "v" && resto[intento[i]]) { r[i] = "n"; resto[intento[i]]--; }
  return r;
}
function juegoTecla(k) {
  const e = juegoEstado();
  if (e.fin) return;
  if (k === "<") { juegoFila = juegoFila.slice(0, -1); pintaJuego(); return; }
  if (k === ">") { juegoEnvia(e); return; }
  if (juegoFila.length < 5 && JUEGO_ALFABETO.includes(k)) { juegoFila += k; pintaJuego(); }
}
function juegoEnvia(e) {
  if (juegoFila.length < 5) { aviso("Faltan letras"); juegoMovida = true; pintaJuego(); return; }
  if (!juegoValidas().has(juegoFila)) { aviso("Esa palabra no está en la lista"); juegoMovida = true; pintaJuego(); return; }
  const sol = juegoNormal(e.pal), intento = juegoFila;
  e.filas.push(intento); juegoFila = "";
  if (intento === sol) {
    e.fin = true; e.gano = true; e.jugadas++; e.ganadas++;
    if (e.ultima !== juegoHoy()) e.racha = e.ultima === juegoAyer() ? e.racha + 1 : 1;
    e.ultima = juegoHoy(); e.mejor = Math.max(e.mejor, e.racha);
  } else if (e.filas.length >= 6) { e.fin = true; e.gano = false; e.jugadas++; }
  juegoGuarda(); pintaJuego();
}

function pintaJuego() {
  const v = $("#main");
  const e = juegoEstado(), sol = e.pal, solN = juegoNormal(sol);
  const teclas = {}, orden = { g: 1, n: 2, v: 3 };
  let rej = "";
  for (let f = 0; f < 6; f++) {
    const pal = f < e.filas.length ? e.filas[f] : (f === e.filas.length && !e.fin ? juegoFila : "");
    const col = f < e.filas.length ? juegoColores(pal, solN) : null;
    if (col) for (let i = 0; i < 5; i++) if (!teclas[pal[i]] || orden[col[i]] > orden[teclas[pal[i]]]) teclas[pal[i]] = col[i];
    const actual = f === e.filas.length && !e.fin;
    rej += '<div class="j-fila' + (actual && juegoMovida ? " j-mueve" : "") + '">';
    for (let i = 0; i < 5; i++) {
      const c = pal[i] || "";
      rej += '<div class="j-casa' + (col ? " j-" + col[i] : c ? " j-llena" : "") + '">' + esc(c.toUpperCase()) + "</div>";
    }
    rej += "</div>";
  }
  juegoMovida = false;
  let tec = '<div class="j-teclado">';
  for (const fila of JUEGO_TECLADO) {
    tec += '<div class="j-tfila">';
    for (const k of fila) {
      const txt = k === "<" ? "⌫" : k === ">" ? "ENVIAR" : k.toUpperCase();
      tec += '<button class="j-tecla' + (k === "<" || k === ">" ? " j-ancha" : "") + (teclas[k] ? " j-" + teclas[k] : "") + '" data-k="' + esc(k) + '">' + esc(txt) + "</button>";
    }
    tec += "</div>";
  }
  tec += "</div>";
  const intento = Math.min(e.filas.length + (e.fin ? 0 : 1), 6);
  let fin = "";
  if (e.fin) {
    fin = '<section class="j-fin"><div class="j-res">' + (e.gano ? "¡Muy bien! Acertada en " + e.filas.length + "/6" : "La palabra era") + "</div>" +
      '<div class="j-sol">' + esc(sol.toUpperCase()) + "</div>" +
      '<a class="j-dic" href="https://dle.rae.es/' + encodeURIComponent(sol) + '" target="_blank" rel="noopener">Ver el significado en la RAE ↗</a>' +
      '<div class="j-stats"><div><b>' + e.jugadas + "</b>jugadas</div><div><b>" + (e.jugadas ? Math.round(100 * e.ganadas / e.jugadas) : 0) + " %</b>acertadas</div>" +
      "<div><b>" + e.racha + "</b>racha</div><div><b>" + e.mejor + "</b>mejor racha</div></div>" +
      '<button class="j-otra" id="jOtra">Otra palabra</button></section>';
  }
  v.innerHTML = '<div class="j-cab"><button class="j-volver" id="jVolver">‹ Inicio</button><b class="j-tit">Palabra del día</b><span></span></div>' +
    '<div class="j-info"><span>🔥 Racha: ' + e.racha + "</span><span>Intento " + intento + "/6</span></div>" +
    '<div class="j-rejilla">' + rej + "</div>" +
    (!e.filas.length && !e.fin ? '<div class="j-ayuda">Adivina la palabra de 5 letras en 6 intentos. <b class="j-tv">Verde</b>: la letra está en su sitio. <b class="j-tn">Naranja</b>: está, pero en otro sitio. <b class="j-tg">Negro</b>: no está.</div>' : "") +
    fin + (e.fin ? "" : tec);
  $("#jVolver").onclick = () => ir("inicio");
  v.querySelectorAll("[data-k]").forEach((b) => (b.onclick = () => juegoTecla(b.dataset.k)));
  const bo = $("#jOtra"); if (bo) bo.onclick = juegoOtra;
}

// Teclado del ordenador (por si se abre en el navegador).
document.addEventListener("keydown", (ev) => {
  if (S.vista !== "juego" || ev.ctrlKey || ev.metaKey || ev.altKey) return;
  if (ev.key === "Enter") { ev.preventDefault(); juegoTecla(">"); }
  else if (ev.key === "Backspace") { ev.preventDefault(); juegoTecla("<"); }
  else if (ev.key && ev.key.length === 1) juegoTecla(juegoNormal(ev.key));
});
