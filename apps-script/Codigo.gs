/**
 * Viaje del cliente · backend en Google Sheets
 * Pega este código en Extensiones > Apps Script de una hoja de cálculo nueva.
 * 1) Cambia la clave de abajo.  2) Ejecuta configurar() una vez.  3) Implementa como aplicación web
 *    (Ejecutar como: tú · Quién tiene acceso: Cualquier usuario).
 */

// Clave para entrar como facilitador (en la página: agrega #facilitar al final del enlace).
const CLAVE_FACILITADOR = 'cambia-esta-clave';

const HOJAS = {
  estado:        { nombre: 'Estado',        columnas: ['clave', 'valor_json'] },
  participantes: { nombre: 'Participantes', columnas: ['id', 'nombre', 'area', 'orden'] },
  pasos:         { nombre: 'Pasos',         columnas: ['id', 'autor', 'titulo', 'x', 'y', 'ts'] },
  hilos:         { nombre: 'Hilos',         columnas: ['id', 'desde', 'hasta', 'autor', 'ts'] },
  notas:         { nombre: 'Notas',         columnas: ['id', 'autor', 'paso', 'tipo', 'texto', 'ts'] },
  emociones:     { nombre: 'Emociones',     columnas: ['clave', 'autor', 'paso', 'valor'] },
  votos:         { nombre: 'Votos',         columnas: ['clave', 'autor', 'tipo', 'target', 'grupo'] },
  ideas:         { nombre: 'Ideas',         columnas: ['id', 'autor', 'foco', 'texto', 'ts'] }
};
const CACHE_KEY = 'viaje-snap';
const FASES = ['bienvenida', 'crear', 'ordenar', 'curva', 'votacion', 'ideas', 'eleccion', 'compromisos', 'cierre'];
const MINUTOS = { bienvenida: 5, crear: 10, ordenar: 10, curva: 5, votacion: 6, ideas: 10, eleccion: 4, compromisos: 6, cierre: 4 };
const TABLERO = { ancho: 2400, alto: 1800 };   // tamaño del tablero de corcho
const MAX_PASOS = 40, MAX_PASOS_POR_PERSONA = 8, MAX_HILOS = 80;
const AREAS = ['comercial', 'servicio', 'academico', 'otra'];
const TIPOS = ['hace', 'dolor', 'magia'];
const MAX_PERSONAS = 10;
const VOTOS_DOLOR = 3;
const MAX_FOCOS = 3;

/* ---------- instalación ---------- */
function configurar() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(HOJAS).forEach(function (k) {
    const h = HOJAS[k];
    let sh = ss.getSheetByName(h.nombre);
    if (!sh) sh = ss.insertSheet(h.nombre);
    sh.getRange(1, 1, 1, h.columnas.length).setValues([h.columnas]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  invalidar();
}

/* ---------- web app ---------- */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.accion === 'verificar') return json({ ok: p.clave === CLAVE_FACILITADOR });
  return json({ ok: true, datos: vista(leerTodo(), p.id), ahora: Date.now() });
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, error: 'mensaje inválido' }); }
  const admin = ['fase', 'timer', 'revelar', 'quitar', 'reiniciar'];
  const esAdmin = b.clave === CLAVE_FACILITADOR;
  if (admin.indexOf(b.accion) >= 0 && !esAdmin) return json({ ok: false, error: 'clave' });
  if (!idValido(b.id) && admin.indexOf(b.accion) < 0) return json({ ok: false, error: 'identificador inválido' });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return json({ ok: false, error: 'la hoja está ocupada, intenta de nuevo' });
  try {
    const est = leerEstado();
    const yo = b.id ? buscarFila('participantes', b.id) : null;
    const necesitaAsiento = ['paso', 'hilo', 'nota', 'emocion', 'votar', 'idea', 'pregunta', 'compromiso'];
    if (necesitaAsiento.indexOf(b.accion) >= 0 && !yo) return json({ ok: false, error: 'Súbete al mapa primero.' });
    const enFase = function (lista) { return lista.indexOf(est.fase) >= 0; };

    switch (b.accion) {
      case 'unirse': {
        const nombre = texto(b.nombre, 30);
        if (!nombre) return json({ ok: false, error: 'falta el nombre' });
        const area = AREAS.indexOf(b.area) >= 0 ? b.area : 'otra';
        if (!yo && filas('participantes').length >= MAX_PERSONAS) return json({ ok: false, error: 'El mapa ya tiene ' + MAX_PERSONAS + ' personas.' });
        guardarFila('participantes', b.id, [b.id, nombre, area, yo ? yo.valores[3] : Date.now()]);
        break;
      }
      case 'paso': {
        if (!enFase(['crear', 'ordenar'])) return json({ ok: false, error: 'Las tarjetas de pasos se crean y se mueven antes de la curva.' });
        if (b.op === 'add') {
          const titulo = texto(b.titulo, 50);
          if (!titulo) return json({ ok: false, error: 'Ponle nombre al paso.' });
          const todos = filas('pasos');
          if (todos.length >= MAX_PASOS) return json({ ok: false, error: 'El tablero ya está lleno.' });
          if (todos.filter(function (f) { return String(f[1]) === b.id; }).length >= MAX_PASOS_POR_PERSONA) return json({ ok: false, error: 'Llegaste al máximo de ' + MAX_PASOS_POR_PERSONA + ' tarjetas por persona.' });
          hoja('pasos').appendRow([nuevoId(), b.id, titulo, coord(b.x, TABLERO.ancho - 280), coord(b.y, TABLERO.alto - 120), Date.now()]);
          break;
        }
        const p = buscarFila('pasos', b.pid);
        if (!p) break;
        if (b.op === 'mover') {
          guardarFila('pasos', b.pid, [p.valores[0], p.valores[1], p.valores[2], coord(b.x, TABLERO.ancho - 280), coord(b.y, TABLERO.alto - 120), p.valores[5]]);
        } else if (b.op === 'titulo') {
          if (!esAdmin && String(p.valores[1]) !== b.id) return json({ ok: false, error: 'Solo quien creó la tarjeta cambia su nombre.' });
          const titulo = texto(b.titulo, 50);
          if (!titulo) return json({ ok: false, error: 'Ponle nombre al paso.' });
          guardarFila('pasos', b.pid, [p.valores[0], p.valores[1], titulo, p.valores[3], p.valores[4], p.valores[5]]);
        } else if (b.op === 'del') {
          if (!esAdmin && String(p.valores[1]) !== b.id) return json({ ok: false, error: 'Solo puedes borrar las tarjetas que creaste.' });
          const notasIds = filas('notas').filter(function (f) { return String(f[2]) === b.pid; }).map(function (f) { return String(f[0]); });
          borrarFila('pasos', b.pid);
          borrarDonde('notas', function (f) { return String(f[2]) === b.pid; });
          borrarDonde('hilos', function (f) { return String(f[1]) === b.pid || String(f[2]) === b.pid; });
          borrarDonde('emociones', function (f) { return String(f[2]) === b.pid; });
          borrarDonde('votos', function (f) { return String(f[2]) === 'n' && notasIds.indexOf(String(f[3])) >= 0; });
        } else return json({ ok: false, error: 'operación inválida' });
        break;
      }
      case 'hilo': {
        if (!enFase(['crear', 'ordenar'])) return json({ ok: false, error: 'Los hilos se conectan antes de la curva.' });
        if (b.op === 'del') { borrarFila('hilos', b.hid); break; }
        const desde = String(b.desde), hasta = String(b.hasta);
        if (desde === hasta) return json({ ok: false, error: 'Un paso no se conecta consigo mismo.' });
        if (!buscarFila('pasos', desde) || !buscarFila('pasos', hasta)) return json({ ok: false, error: 'tarjeta no encontrada' });
        const hs = filas('hilos');
        if (hs.length >= MAX_HILOS) return json({ ok: false, error: 'Ya hay demasiados hilos.' });
        if (hs.some(function (f) { return (String(f[1]) === desde && String(f[2]) === hasta) || (String(f[1]) === hasta && String(f[2]) === desde); })) return json({ ok: false, error: 'Esas tarjetas ya están unidas.' });
        hoja('hilos').appendRow([nuevoId(), desde, hasta, b.id, Date.now()]);
        break;
      }
      case 'nota': {
        if (b.op === 'del') {
          const n = buscarFila('notas', b.nid);
          if (!n) break;
          if (!esAdmin && String(n.valores[1]) !== b.id) return json({ ok: false, error: 'Solo puedes borrar tus notas.' });
          if (!enFase(['crear', 'ordenar', 'curva', 'votacion'])) return json({ ok: false, error: 'Ya no se pueden borrar notas del mapa.' });
          borrarFila('notas', b.nid);
          borrarDonde('votos', function (f) { return String(f[3]) === b.nid && String(f[2]) === 'n'; });
          break;
        }
        if (!enFase(['crear', 'ordenar'])) return json({ ok: false, error: 'Las notas se escriben mientras se arma el mapa.' });
        if (!buscarFila('pasos', b.paso)) return json({ ok: false, error: 'Esa tarjeta ya no existe.' });
        if (TIPOS.indexOf(b.tipo) < 0) return json({ ok: false, error: 'tipo inválido' });
        const t = texto(b.texto, 140);
        if (!t) return json({ ok: false, error: 'Escribe la nota.' });
        const todas = filas('notas');
        if (todas.length >= 300) return json({ ok: false, error: 'El mapa está lleno.' });
        if (todas.filter(function (f) { return String(f[1]) === b.id; }).length >= 40) return json({ ok: false, error: 'Llegaste al máximo de notas.' });
        hoja('notas').appendRow([nuevoId(), b.id, String(b.paso), b.tipo, t, Date.now()]);
        break;
      }
      case 'emocion': {
        if (!enFase(['curva'])) return json({ ok: false, error: 'La curva se califica en su paso.' });
        const v = Math.round(Number(b.valor));
        if (!buscarFila('pasos', b.paso) || !(v >= 1 && v <= 5)) return json({ ok: false, error: 'valor inválido' });
        guardarFila('emociones', b.id + '|' + b.paso, [b.id + '|' + b.paso, b.id, String(b.paso), v]);
        break;
      }
      case 'votar': {
        if (b.tipo === 'n') {
          if (!enFase(['votacion'])) return json({ ok: false, error: 'Los votos se dan en el paso de votación.' });
          const nota = buscarFila('notas', b.target);
          if (!nota || String(nota.valores[3]) !== 'dolor') return json({ ok: false, error: 'Solo se votan puntos de dolor.' });
          const clave = b.id + '|n|' + b.target;
          if (buscarFila('votos', clave)) { borrarFila('votos', clave); break; }
          const mios = filas('votos').filter(function (f) { return String(f[1]) === b.id && String(f[2]) === 'n'; }).length;
          if (mios >= VOTOS_DOLOR) return json({ ok: false, error: 'Ya usaste tus ' + VOTOS_DOLOR + ' votos. Quita uno para cambiar.' });
          guardarFila('votos', clave, [clave, b.id, 'n', b.target, '']);
        } else if (b.tipo === 'i') {
          if (!enFase(['eleccion'])) return json({ ok: false, error: 'Las ideas se eligen en su paso.' });
          const idea = buscarFila('ideas', b.target);
          if (!idea) return json({ ok: false, error: 'idea no encontrada' });
          const foco = String(idea.valores[2]);
          const clave = b.id + '|i|' + foco;
          const previo = buscarFila('votos', clave);
          if (previo && String(previo.valores[3]) === b.target) { borrarFila('votos', clave); break; }
          guardarFila('votos', clave, [clave, b.id, 'i', b.target, foco]);
        } else return json({ ok: false, error: 'tipo de voto inválido' });
        break;
      }
      case 'idea': {
        if (!enFase(['ideas'])) return json({ ok: false, error: 'Las ideas se escriben en su paso.' });
        if (b.op === 'del') {
          const i = buscarFila('ideas', b.iid);
          if (!i) break;
          if (String(i.valores[1]) !== b.id) return json({ ok: false, error: 'Solo puedes borrar tus ideas.' });
          borrarFila('ideas', b.iid);
          break;
        }
        if (est.focos.every(function (f) { return f.nota !== b.foco; })) return json({ ok: false, error: 'foco inválido' });
        const t = texto(b.texto, 160);
        if (!t) return json({ ok: false, error: 'Escribe la idea.' });
        const todas = filas('ideas');
        if (todas.length >= 120) return json({ ok: false, error: 'Ya hay demasiadas ideas.' });
        if (todas.filter(function (f) { return String(f[1]) === b.id && String(f[2]) === b.foco; }).length >= 6) return json({ ok: false, error: 'Máximo 6 ideas por persona en cada reto.' });
        hoja('ideas').appendRow([nuevoId(), b.id, b.foco, t, Date.now()]);
        break;
      }
      case 'pregunta': {
        if (!enFase(['ideas', 'eleccion'])) return json({ ok: false, error: 'La pregunta se edita en el paso de ideas.' });
        est.focos.forEach(function (f) { if (f.nota === b.foco) f.q = texto(b.texto, 140); });
        guardarEstado(est);
        break;
      }
      case 'compromiso': {
        if (!enFase(['compromisos', 'cierre'])) return json({ ok: false, error: 'Los compromisos se anotan en su paso.' });
        if (est.focos.every(function (f) { return f.nota !== b.foco; })) return json({ ok: false, error: 'foco inválido' });
        const c = est.compromisos[b.foco] || { lider: '', paso: '', fecha: '' };
        if (b.campo === 'lider') c.lider = texto(b.valor, 40);
        else if (b.campo === 'paso') c.paso = texto(b.valor, 160);
        else if (b.campo === 'fecha') c.fecha = /^\d{4}-\d{2}-\d{2}$/.test(String(b.valor)) ? String(b.valor) : '';
        else return json({ ok: false, error: 'campo inválido' });
        est.compromisos[b.foco] = c;
        guardarEstado(est);
        break;
      }
      case 'fase': {
        if (FASES.indexOf(b.fase) < 0) return json({ ok: false, error: 'fase inválida' });
        const raw = leerTodo();
        if (b.fase === 'ideas' && !est.focos.length) est.focos = calcularFocos(raw);
        if (b.fase === 'compromisos') calcularGanadoras(est, raw, true);
        if (b.fase === 'cierre') calcularGanadoras(est, raw, false);
        est.fase = b.fase;
        est.timerFin = Date.now() + MINUTOS[b.fase] * 60000;
        guardarEstado(est);
        break;
      }
      case 'timer': {
        const m = Math.max(-5, Math.min(10, Math.round(Number(b.minutos))));
        const base = est.timerFin && est.timerFin > Date.now() ? est.timerFin : Date.now();
        est.timerFin = base + m * 60000;
        guardarEstado(est);
        break;
      }
      case 'revelar': {
        est.revelar = !!b.valor;
        guardarEstado(est);
        break;
      }
      case 'quitar': {
        borrarFila('participantes', b.quitarId);
        break;
      }
      case 'reiniciar': {
        ['pasos', 'hilos', 'notas', 'emociones', 'votos', 'ideas'].forEach(vaciarHoja);
        if (b.todo) vaciarHoja('participantes');
        guardarEstado(estadoBase());
        break;
      }
      default:
        return json({ ok: false, error: 'acción desconocida' });
    }
    invalidar();
  } finally {
    lock.releaseLock();
  }
  return json({ ok: true, datos: vista(leerTodo(), b.id), ahora: Date.now() });
}

/* ---------- reglas de los pasos ---------- */
function conteoVotos(raw, tipo) {
  const c = {};
  raw.votos.forEach(function (v) { if (v[1] === tipo) c[v[2]] = (c[v[2]] || 0) + 1; });
  return c;
}
// Los puntos de dolor más votados (o, si hay pocos votos, los más antiguos) se vuelven los retos del equipo.
function calcularFocos(raw) {
  const votos = conteoVotos(raw, 'n');
  const dolores = raw.notas.filter(function (n) { return n[3] === 'dolor'; })
    .sort(function (a, c) { return (votos[c[0]] || 0) - (votos[a[0]] || 0) || a[5] - c[5]; });
  return dolores.slice(0, MAX_FOCOS).map(function (n) { return { nota: n[0], q: '', g: null }; });
}
// Para cada reto, la idea con más votos (a igual número, la más antigua).
function calcularGanadoras(est, raw, forzar) {
  const votos = conteoVotos(raw, 'i');
  est.focos.forEach(function (f) {
    if (f.g && !forzar) return;
    const ideas = raw.ideas.filter(function (i) { return i[2] === f.nota; })
      .sort(function (a, c) { return (votos[c[0]] || 0) - (votos[a[0]] || 0) || a[4] - c[4]; });
    f.g = ideas.length ? { id: ideas[0][0], texto: ideas[0][3], votos: votos[ideas[0][0]] || 0 } : null;
  });
}

/* ---------- estado ---------- */
function estadoBase() {
  return { fase: 'bienvenida', timerFin: null, revelar: false, focos: [], compromisos: {} };
}
function leerEstado() {
  const f = buscarFila('estado', 'estado');
  const e = f ? parse(f.valores[1], null) : null;
  const base = estadoBase();
  if (!e || typeof e !== 'object') return base;
  Object.keys(base).forEach(function (k) { if (e[k] === undefined) e[k] = base[k]; });
  if (FASES.indexOf(e.fase) < 0) e.fase = 'bienvenida';
  delete e.etapas;
  return e;
}
function guardarEstado(e) { guardarFila('estado', 'estado', ['estado', JSON.stringify(e)]); }

/* ---------- lectura ---------- */
function leerTodo() {
  const cache = CacheService.getScriptCache();
  const c = cache.get(CACHE_KEY);
  if (c) return JSON.parse(c);
  const raw = {
    estado: leerEstado(),
    participantes: {},
    pasos: filas('pasos').map(function (r) { return [String(r[0]), String(r[1]), String(r[2]), Number(r[3]) || 0, Number(r[4]) || 0, Number(r[5])]; }),
    hilos: filas('hilos').map(function (r) { return [String(r[0]), String(r[1]), String(r[2]), String(r[3])]; }),
    notas: filas('notas').map(function (r) { return [String(r[0]), String(r[1]), String(r[2]), String(r[3]), String(r[4]), Number(r[5])]; }),
    emociones: filas('emociones').map(function (r) { return [String(r[1]), String(r[2]), Number(r[3])]; }), // autor, paso, valor
    votos: filas('votos').map(function (r) { return [String(r[1]), String(r[2]), String(r[3]), String(r[4])]; }), // autor, tipo, target, grupo
    ideas: filas('ideas').map(function (r) { return [String(r[0]), String(r[1]), String(r[2]), String(r[3]), Number(r[4])]; })
  };
  filas('participantes').forEach(function (r) {
    raw.participantes[r[0]] = { nombre: String(r[1]), area: String(r[2]), orden: Number(r[3]) || 0 };
  });
  try { cache.put(CACHE_KEY, JSON.stringify(raw), 2); } catch (err) { /* demasiado grande para la caché */ }
  return raw;
}

// Lo que ve cada persona: los votos y las calificaciones no revelan quién las dio.
function vista(raw, yo) {
  const e = raw.estado;
  const sumas = {}, cuenta = {}, mias = {}, autores = {};
  raw.emociones.forEach(function (m) {
    sumas[m[1]] = (sumas[m[1]] || 0) + m[2];
    cuenta[m[1]] = (cuenta[m[1]] || 0) + 1;
    autores[m[0]] = true;
    if (m[0] === yo) mias[m[1]] = m[2];
  });
  const medias = {};
  Object.keys(cuenta).forEach(function (k) { medias[k] = Math.round(10 * sumas[k] / cuenta[k]) / 10; });
  const votosN = {}, votosI = {}, miosN = [], miosI = {};
  raw.votos.forEach(function (v) {
    // v = [autor, tipo, target, grupo]
    if (v[1] === 'n') { votosN[v[2]] = (votosN[v[2]] || 0) + 1; if (v[0] === yo) miosN.push(v[2]); }
    else if (v[1] === 'i') { votosI[v[2]] = (votosI[v[2]] || 0) + 1; if (v[0] === yo) miosI[v[3]] = v[2]; }
  });
  return {
    estado: e,
    participantes: raw.participantes,
    pasos: raw.pasos,
    hilos: raw.hilos,
    notas: raw.notas,
    ideas: raw.ideas,
    emociones: { medias: e.revelar ? medias : null, respondieron: Object.keys(autores).length, mias: mias },
    votos: { n: votosN, i: votosI, misN: miosN, misI: miosI }
  };
}

/* ---------- utilidades de hoja ---------- */
function hoja(k) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJAS[k].nombre);
  if (!sh) throw new Error('Falta la pestaña ' + HOJAS[k].nombre + '. Ejecuta configurar().');
  return sh;
}
function filas(k) {
  const sh = hoja(k);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, HOJAS[k].columnas.length).getValues()
    .filter(function (r) { return r[0] !== '' && r[0] !== null; });
}
function buscarFila(k, id) {
  const sh = hoja(k);
  const n = sh.getLastRow() - 1;
  if (n < 1) return null;
  const vals = sh.getRange(2, 1, n, HOJAS[k].columnas.length).getValues();
  for (let i = 0; i < vals.length; i++) if (String(vals[i][0]) === String(id)) return { fila: i + 2, valores: vals[i] };
  return null;
}
function guardarFila(k, id, valores) {
  const sh = hoja(k);
  const f = buscarFila(k, id);
  if (f) sh.getRange(f.fila, 1, 1, valores.length).setValues([valores]);
  else sh.appendRow(valores);
}
function borrarFila(k, id) {
  const f = buscarFila(k, id);
  if (f) hoja(k).deleteRow(f.fila);
}
function borrarDonde(k, pred) {
  const sh = hoja(k);
  const n = sh.getLastRow() - 1;
  if (n < 1) return;
  const vals = sh.getRange(2, 1, n, HOJAS[k].columnas.length).getValues();
  for (let i = vals.length - 1; i >= 0; i--) if (pred(vals[i])) sh.deleteRow(i + 2);
}
function vaciarHoja(k) {
  const sh = hoja(k);
  const n = sh.getLastRow() - 1;
  if (n > 0) sh.getRange(2, 1, n, HOJAS[k].columnas.length).clearContent();
}
function invalidar() { CacheService.getScriptCache().remove(CACHE_KEY); }

// Coordenada del tablero: entero dentro de [0, max].
function coord(v, max) { v = Math.round(Number(v)); return isFinite(v) ? Math.max(0, Math.min(max, v)) : 0; }
function nuevoId() { return Date.now().toString(36) + Math.floor(Math.random() * 46656).toString(36); }
function idValido(id) { return typeof id === 'string' && /^[a-zA-Z0-9_-]{6,64}$/.test(id); }
// Evita que un texto que empiece por = + - @ se interprete como fórmula.
function texto(s, max) {
  let t = typeof s === 'string' ? s.trim().slice(0, max) : '';
  if (/^[=+\-@]/.test(t)) t = "'" + t;
  return t;
}
function parse(s, def) { try { return JSON.parse(s); } catch (e) { return def; } }
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
