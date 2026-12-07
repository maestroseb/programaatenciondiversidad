// Panel lateral: lee la pantalla de Séneca, la compara con los datos copiados en la app
// y rellena los campos de lo que falta. Nunca pulsa Aplicar ni Aceptar.

const $ = (id) => document.getElementById(id);
let datos = null; // formato 'pae-seneca' copiado desde la app
let lectura = null; // { tabId, frameId, info }
let ultimaFirma = '';
let ocupado = false;
let ambitoElegido = '';
let objetivoElegido = '';

const MAX_TEXTO = 1000;

// ─── Utilidades ───
const norm = (s) => String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '')
  .replace(/\s+/g, ' ').replace(/[\s.;:,]+$/, '').trim();
const sinNumero = (s) => String(s || '').replace(/^\s*\d+\s*\.\s*/, '').trim();

function el(tag, cls, texto) {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  if (texto != null) e.textContent = texto;
  return e;
}

// Igualdad tolerando textos recortados por Séneca con «...»
function iguales(app, sen) {
  const a = norm(app);
  const b = norm(sen);
  if (a === b) return true;
  const corte = String(sen).trim().match(/^(.*?)(\.\.\.|…)$/);
  return !!corte && norm(corte[1]).length >= 20 && a.startsWith(norm(corte[1]));
}

function comparar(app, seneca) {
  const enSeneca = (t) => seneca.some((s) => iguales(t, s));
  const enApp = (s) => app.some((t) => iguales(t, s));
  return {
    items: app.map((t) => ({ texto: t, estado: enSeneca(t) ? 'ok' : 'falta' }))
      .concat(seneca.filter((s) => !enApp(s)).map((s) => ({ texto: s, estado: 'sobra' }))),
    faltan: app.filter((t) => !enSeneca(t)),
    sobran: seneca.filter((s) => !enApp(s)),
  };
}

const ETIQUETA = { ok: '✓ Igual', falta: '+ Falta en Séneca', sobra: '− Sobra en Séneca' };

function lista(diff) {
  const ul = el('ul');
  if (!diff.items.length) ul.append(el('li', '', '(vacío)'));
  diff.items.forEach((it) => {
    const li = el('li', it.estado);
    li.append(el('span', 'etq', ETIQUETA[it.estado]), document.createTextNode(it.texto));
    if (it.estado === 'falta' && it.texto.length > MAX_TEXTO) li.append(el('div', 'nota', `⚠ ${it.texto.length} caracteres: Séneca admite ${MAX_TEXTO}.`));
    ul.append(li);
  });
  return ul;
}

function notaSobran(diff, que) {
  return diff.sobran.length
    ? el('p', 'nota', `Si sobra ${que}, bórralo tú en Séneca: pulsa sobre él → Borrar. Si solo ha cambiado el texto, usa Detalle para editarlo.`)
    : null;
}

let ultimoEstado = null;
function estado(msg, error) {
  ultimoEstado = { msg, error };
  let e = $('estado');
  if (!e) { e = el('div'); e.id = 'estado'; $('pantalla').append(e); }
  e.textContent = msg;
  e.style.color = error ? 'var(--sobra)' : 'var(--ok)';
}

// ─── Datos de la app ───
function cargarDatos(texto) {
  let d;
  const t = String(texto || '');
  const ini = t.indexOf('{');
  const fin = t.lastIndexOf('}'); // tolera ```json … ``` y texto alrededor (lo que copia la IA)
  try { d = JSON.parse(t.slice(ini, fin + 1)); } catch { return 'Lo pegado no es un programa: copia el bloque de la app («Copiar para Séneca») o de la IA.'; }
  if (!d || d.formato !== 'pae-seneca' || !Array.isArray(d.ambitos)) return 'Lo pegado no es un programa: copia el bloque de la app («Copiar para Séneca») o de la IA.';
  datos = d; // sustituye por completo los datos anteriores
  chrome.storage.local.set({ datos: d });
  ambitoElegido = '';
  objetivoElegido = '';
  ultimoEstado = null;
  pintarResumen();
  ultimaFirma = '';
  leer();
  return null;
}

function pintarResumen() {
  const r = $('resumenDatos');
  $('limpiarDatos').hidden = !datos;
  if (!datos) {
    r.className = 'muted';
    r.textContent = 'Sin datos. En la app, abre la ficha y pulsa «Copiar para Séneca».';
    return;
  }
  const nObj = datos.ambitos.reduce((n, a) => n + a.objetivos.length, 0);
  r.className = '';
  const conEval = ['1T', '2T', '3T'].filter((t) => datos.ambitos.some((a) => a.objetivos.some((o) => (o.valoracion && o.valoracion[t]) || (o.evaluacion || []).some((e) => e[t]))));
  r.textContent = `${datos.alumno || 'Alumno/a'}${datos.curso ? ' · ' + datos.curso : ''} — ${datos.ambitos.length} ámbitos, ${nObj} objetivos`
    + (conEval.length ? ` · evaluación ${conEval.join(', ')}` : '') + (datos.soloEvaluacion ? ' (solo evaluación)' : '');
}

$('pegar').addEventListener('click', async () => {
  try {
    avisoPegado(cargarDatos(await navigator.clipboard.readText()));
  } catch {
    $('manual').value = '';
    $('manual').hidden = false;
    $('manual').focus();
  }
});

// Si lo pegado no vale, se avisa sin perder de vista los datos que siguen cargados
function avisoPegado(err) {
  pintarResumen();
  if (!err) return;
  const r = $('resumenDatos');
  r.className = 'muted';
  r.textContent = '⚠ ' + err + (datos ? ' Se mantienen los datos anteriores: ' + r.textContent : '');
}
$('limpiarDatos').addEventListener('click', () => {
  datos = null;
  chrome.storage.local.remove('datos');
  ambitoElegido = '';
  objetivoElegido = '';
  ultimoEstado = null;
  pintarResumen();
  ultimaFirma = '';
  leer();
});
$('verPegado').addEventListener('click', () => { $('manual').value = ''; $('manual').hidden = !$('manual').hidden; $('manual').focus(); });
function cargarManual(texto) {
  const err = cargarDatos(texto);
  avisoPegado(err);
  if (!err) { $('manual').value = ''; $('manual').hidden = true; }
}
// Al pegar en el cuadro, lo pegado sustituye todo su contenido y se carga al momento
$('manual').addEventListener('paste', (e) => {
  const texto = e.clipboardData && e.clipboardData.getData('text');
  if (!texto) return;
  e.preventDefault();
  $('manual').value = texto;
  cargarManual(texto);
});
$('manual').addEventListener('change', () => cargarManual($('manual').value));

// ─── Lectura de Séneca (se ejecuta dentro de cada marco; autocontenida) ───
function leerPantalla() {
  // Un marco oculto (Séneca puede dejar la pantalla anterior cargada debajo) no cuenta
  if (!window.innerWidth || !window.innerHeight) return null;
  const g = (k) => document.getElementById(k) || document.querySelector(`[name="${k}"]`);
  const filas = (tabla) => {
    const out = [];
    document.querySelectorAll(`td[onclick*="showOpciones('${tabla}'"]`).forEach((td) => {
      const m = td.getAttribute('onclick').match(/'\s*,\s*(\d+)\s*,\s*(\d+)/);
      if (!m || m[2] !== '1') return;
      const conTitulo = td.querySelector('[title]'); // Séneca recorta con «...» y deja el texto completo en title
      out.push(((conTitulo && conTitulo.getAttribute('title')) || td.innerText).replace(/\s+/g, ' ').trim());
    });
    return out;
  };
  // Evaluación: detalle de una valoración (Editar o + nuevo). Cada objetivo es un desplegable C_VALOBJ_k
  // dentro de la sección de su área; sus indicadores van en la tabla TD_ELEMENTOS_k con nombres que se
  // repiten en cada tabla (D_ELECUROBJ_n, T_OBSERVAC_n, C_VALORACION_n), así que se buscan dentro de ella.
  if (g('C_TIPOVAL') && g('F_VALORACION')) {
    const limpio = (s) => String(s || '').replace(/\s+/g, ' ').trim();
    const objetivos = [...document.querySelectorAll('select[name^="C_VALOBJ_"]')].map((s) => {
      const k = s.name.slice('C_VALOBJ_'.length);
      const fila = s.closest('.fila-SNC, .row');
      const span = fila && fila.querySelector('span.texto-SNC');
      const seccion = s.closest('.contenedor-SNC');
      const h6 = seccion && seccion.querySelector(':scope > h6');
      const area = h6 ? limpio([...h6.childNodes].filter((n) => n.nodeType === 3).map((n) => n.textContent).join(' ')) : '';
      const tabla = document.getElementById('_DHTML_TABLA_DINAMICA_TD_ELEMENTOS_' + k);
      const indicadores = tabla ? [...tabla.querySelectorAll('tr')].map((tr) => {
        const d = tr.querySelector('textarea[name^="D_ELECUROBJ_"]');
        const o = tr.querySelector('textarea[name^="T_OBSERVAC_"]');
        const v = tr.querySelector('select[name^="C_VALORACION_"]');
        if (!d || !v) return null;
        return { n: v.name.slice('C_VALORACION_'.length), texto: limpio(d.value || d.textContent), observaciones: o ? o.value : '', valor: v.value };
      }).filter(Boolean) : [];
      return { k, area, objetivo: limpio(span ? span.textContent : ''), valor: s.value, indicadores };
    });
    const tipo = g('C_TIPOVAL');
    return { pantalla: 'valoracion', tipo: tipo.value, tipoBloqueado: !!tipo.disabled, fecha: g('F_VALORACION').value, objetivos };
  }
  // Evaluación: lista de valoraciones (Fecha · Tipo · Estado), con botón + nuevo
  const titulos = [...document.querySelectorAll('h1')].map((h) => h.textContent);
  const hayNuevo = [...document.querySelectorAll('a[href]')].some((x) => x.getAttribute('href').includes('cuerpo.nuevo()'));
  if (hayNuevo && titulos.some((t) => /VALORACI[OÓ]N CONTINUA\s*\/\s*FINAL/i.test(t) && !/DETALLE/i.test(t))) {
    const vistas = new Set();
    const filas = [];
    document.querySelectorAll('td[onclick*="showOpciones("]').forEach((td) => {
      const m = td.getAttribute('onclick').match(/showOpciones\((\d+)\)/);
      const tr = td.closest('tr');
      if (!m || !tr || vistas.has(m[1])) return;
      vistas.add(m[1]);
      const celdas = [...tr.querySelectorAll('td')].map((c) => c.innerText.replace(/\s+/g, ' ').trim());
      filas.push({ fila: m[1], fecha: celdas[0] || '', tipo: celdas[1] || '', estado: celdas[2] || '' });
    });
    return { pantalla: 'valoraciones', filas };
  }
  if (g('N_OBJ') && g('D_TITULO')) {
    return {
      pantalla: 'area',
      titulo: g('D_TITULO').value,
      organizacion: g('D_ORGANIZACION') ? g('D_ORGANIZACION').value : '',
      recursos: g('D_RECURSOS') ? g('D_RECURSOS').value : '',
      objetivos: filas('TABLA_OBJETIVOS'),
      texto: document.body.innerText.slice(0, 4000),
    };
  }
  if (g('X_OBJPROESP') && g('N_IND')) {
    const s = g('X_OBJPROESP');
    const o = s.options[s.selectedIndex];
    return {
      pantalla: 'mapa',
      objetivo: o && o.value !== '-1' ? (o.title || o.text).trim() : '',
      objetivoValor: o ? o.value : '',
      opcionesObjetivo: [...s.options].filter((x) => x.value !== '-1').map((x) => ({ valor: x.value, texto: (x.title || x.text).trim() })),
      indicadores: filas('TABLA_INDICADORES'),
      contenidos: filas('TABLA_CONTENIDOS'),
      actividades: filas('TABLA_ACTIVIDADES'),
      competencias: filas('TABLA_COMPETENCIAS'),
      compDisponibles: g('X_COMBAS') ? [...g('X_COMBAS').options].map((x) => x.text.trim()).filter(Boolean) : [],
    };
  }
  const apartados = [...document.querySelectorAll('td[onclick*="showOpciones("]')]
    .map((td) => ({ texto: td.innerText.replace(/\s+/g, ' ').trim(), m: td.getAttribute('onclick').match(/showOpciones\((\d+)\)/) }))
    .filter((x) => x.m && /^Propuesta de .reas/i.test(x.texto));
  if (apartados.length) {
    return {
      pantalla: 'apartados',
      areas: apartados.map((x) => ({ fila: x.m[1], area: ((x.texto.match(/\(([^()]*)\)\s*$/) || [])[1] || '').trim() })),
    };
  }
  if (g('cAreasDisp') && g('cAreasAsig')) {
    return {
      pantalla: 'datos',
      asignadas: [...g('cAreasAsig').options].map((x) => x.text.trim()),
      disponibles: [...g('cAreasDisp').options].map((x) => x.text.trim()),
    };
  }
  // Pantalla de Detalle de un elemento (objetivo, indicador…): un cuadro de texto D_* y botón Aceptar
  const texto = [...document.querySelectorAll('textarea[name^="D_"]')].find((x) => x.offsetWidth || x.getClientRects().length);
  const aceptar = [...document.querySelectorAll('a[href]')].some((x) => x.getAttribute('href').includes('cuerpo.aceptar()'));
  if (texto && aceptar) return { pantalla: 'detalle', campo: texto.name, valor: texto.value };
  return null;
}

// ─── Escritura en Séneca (se ejecuta en el marco detectado; autocontenida) ───
async function accionEnPagina(op) {
  const g = (k) => document.getElementById(k) || document.querySelector(`[name="${k}"]`);
  // offsetParent es null en menús con position: fixed, así que se mira el tamaño y el estilo
  const visible = (x) => !!(x.offsetWidth || x.offsetHeight || x.getClientRects().length) && getComputedStyle(x).visibility !== 'hidden';
  const espera = (ms) => new Promise((r) => setTimeout(r, ms));
  const fijar = (e, v) => {
    e.value = v;
    e.dispatchEvent(new Event('input', { bubbles: true }));
    e.dispatchEvent(new Event('change', { bubbles: true }));
  };
  const resaltar = (e) => {
    if (!e) return;
    e.scrollIntoView({ block: 'center', behavior: 'smooth' });
    e.style.outline = '4px solid #f0b35a';
    e.style.outlineOffset = '2px';
    setTimeout(() => { e.style.outline = ''; }, 10000);
  };
  const pestanna = async (txt) => {
    if (!txt) return;
    const a = [...document.querySelectorAll('a.nav-link')].find((x) => x.textContent.trim() === txt);
    if (a && !a.classList.contains('active')) { a.click(); await espera(300); }
  };

  if (op.tipo === 'lista') {
    await pestanna(op.pestanna);
    const num = g(op.num);
    if (!num) return { error: 'No encuentro el campo ' + op.num };
    fijar(num, String(op.textos.length));
    const btn = document.querySelector(`button[onclick*="'${op.td}'"]`);
    if (!btn) return { error: 'No encuentro el botón Mostrar' };
    btn.click();
    let cuadros = [];
    for (let i = 0; i < 50; i++) {
      cuadros = [...document.querySelectorAll('#_DHTML_TABLA_DINAMICA_' + op.td + ' textarea')];
      if (cuadros.length >= op.textos.length) break;
      await espera(100);
    }
    if (cuadros.length < op.textos.length) return { error: 'No han aparecido los cuadros de texto al pulsar Mostrar' };
    op.textos.forEach((t, i) => fijar(cuadros[i], t));
    if (op.pulsar) { await espera(200); g(op.aplicar).click(); } else resaltar(g(op.aplicar));
    return { ok: true };
  }
  if (op.tipo === 'competencia') {
    await pestanna(op.pestanna);
    const s = g('X_COMBAS');
    const o = s && [...s.options].find((x) => x.text.trim() === op.texto);
    if (!o) return { error: 'Esa competencia no está en la lista de Séneca' };
    fijar(s, o.value);
    if (op.pulsar) { await espera(200); g('BOTON_APLICAR_COM').click(); } else resaltar(g('BOTON_APLICAR_COM'));
    return { ok: true };
  }
  if (op.tipo === 'menu') {
    // Pulsa una fila (abre el menú emergente de Séneca) y luego la opción indicada
    const td = document.querySelector(`td[onclick*="${op.fila}"]`);
    if (!td) return { error: 'No encuentro la fila en la tabla' };
    // Si quedó abierto un menú de antes, se cierra: un clic en la fila lo cerraría en vez de abrirlo
    const cerrar = [...document.querySelectorAll('.firstContextmenuItem')].find((x) => visible(x));
    if (cerrar) { cerrar.click(); await espera(300); }
    td.click();
    for (let i = 0; i < 30; i++) {
      await espera(100);
      const item = [...document.querySelectorAll('[id^="menuItemmenuContainer"]')].find((x) => visible(x) && x.textContent.replace(/\s+/g, ' ').includes(op.opcion));
      if (item) { item.click(); return { ok: true }; }
    }
    return { error: 'No aparece la opción «' + op.opcion + '» en el menú' };
  }
  if (op.tipo === 'menuFila') {
    // Como 'menu', pero localizando la fila de una tabla por su texto
    const n = (s) => String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').replace(/[\s.;:,]+$/, '').trim();
    await pestanna(op.pestanna);
    const td = [...document.querySelectorAll(`td[onclick*="showOpciones('${op.tabla}'"]`)].find((x) => {
      const m = x.getAttribute('onclick').match(/'\s*,\s*(\d+)\s*,\s*(\d+)/);
      const t = x.querySelector('[title]');
      return m && m[2] === '1' && n((t && t.getAttribute('title')) || x.innerText) === n(op.texto);
    });
    if (!td) return { error: 'No encuentro «' + op.texto.slice(0, 40) + '» en la tabla' };
    td.click();
    for (let i = 0; i < 30; i++) {
      await espera(100);
      const item = [...document.querySelectorAll('[id^="menuItemmenuContainer"]')].find((x) => visible(x) && x.textContent.replace(/\s+/g, ' ').includes(op.opcion));
      if (item) { item.click(); return { ok: true }; }
    }
    return { error: 'No aparece la opción «' + op.opcion + '» en el menú' };
  }
  if (op.tipo === 'editarDetalle') {
    const t = [...document.querySelectorAll('textarea[name^="D_"]')].find((x) => visible(x));
    if (!t) return { error: 'No encuentro el cuadro de texto del Detalle' };
    fijar(t, op.valor);
    await espera(200);
    if (typeof window.aceptar === 'function') { setTimeout(() => window.aceptar(), 0); return { ok: true }; }
    const a = [...document.querySelectorAll('a[href]')].find((x) => x.getAttribute('href').includes('cuerpo.aceptar()'));
    if (!a) return { error: 'No encuentro el botón Aceptar del Detalle' };
    a.click();
    return { ok: true };
  }
  if (op.tipo === 'boton') {
    // Botones de la barra de Séneca: aceptar() / volver()
    const a = [...document.querySelectorAll('a[href]')].find((x) => x.getAttribute('href').includes('cuerpo.' + op.funcion + '()'));
    if (typeof window[op.funcion] === 'function') { setTimeout(() => window[op.funcion](), 0); return { ok: true }; }
    if (!a) return { error: 'No encuentro el botón ' + op.funcion };
    a.click();
    return { ok: true };
  }
  if (op.tipo === 'borrarFila') {
    // Fila de una tabla de Séneca → menú → Borrar, aceptando la confirmación
    const n = (s) => String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').replace(/[\s.;:,]+$/, '').trim();
    await pestanna(op.pestanna);
    const td = [...document.querySelectorAll(`td[onclick*="showOpciones('${op.tabla}'"]`)].find((x) => {
      const m = x.getAttribute('onclick').match(/'\s*,\s*(\d+)\s*,\s*(\d+)/);
      const t = x.querySelector('[title]');
      return m && m[2] === '1' && n((t && t.getAttribute('title')) || x.innerText) === n(op.texto);
    });
    if (!td) return { error: 'No encuentro «' + op.texto.slice(0, 40) + '» para borrarlo' };
    const conf = window.confirm;
    const alerta = window.alert;
    window.confirm = () => true;
    window.alert = () => {};
    setTimeout(() => { window.confirm = conf; window.alert = alerta; }, 4000);
    td.click();
    let item = null;
    for (let i = 0; i < 30 && !item; i++) {
      await espera(100);
      item = [...document.querySelectorAll('[id^="menuItemmenuContainer"]')].find((x) => visible(x) && /Borrar/.test(x.textContent));
    }
    if (!item) return { error: 'No aparece «Borrar» en el menú' };
    item.click();
    // Si Séneca usa una ventana propia de confirmación, pulsa su botón de aceptar
    for (let i = 0; i < 15; i++) {
      await espera(100);
      const b = [...document.querySelectorAll('button, input[type=button], a')].find((x) => visible(x) && /^(aceptar|si|sí|confirmar|borrar)$/i.test((x.textContent || x.value || '').trim()) && x.closest('.modal, [role=dialog], .ui-dialog, .bootbox, .swal2-container'));
      if (b) { b.click(); break; }
    }
    return { ok: true };
  }
  if (op.tipo === 'valoracion') {
    // Cabecera (solo en una valoración nueva): tipo y fecha
    if (op.cabecera) {
      const t = g('C_TIPOVAL');
      if (op.cabecera.tipo && !t.disabled && t.value !== op.cabecera.tipo) fijar(t, op.cabecera.tipo);
      const f = g('F_VALORACION');
      if (op.cabecera.fecha && !f.disabled && f.value !== op.cabecera.fecha) fijar(f, op.cabecera.fecha);
      if (op.cabecera.tipo && t.value !== op.cabecera.tipo) return { error: 'No se ha podido elegir el tipo de valoración' };
    }
    let primero = null;
    const marca = (e) => { e.style.background = '#fff4d6'; primero = primero || e; };
    for (const [k, v] of Object.entries(op.objetivos || {})) {
      const s = g('C_VALOBJ_' + k);
      if (!s) return { error: 'No encuentro la valoración del objetivo ' + k };
      fijar(s, v);
      if (s.value !== v) return { error: 'Séneca no admite «' + v + '» en el objetivo ' + k };
      marca(s);
    }
    for (const x of op.indicadores || []) {
      // Los nombres se repiten en cada tabla: se busca dentro de la del objetivo
      const tabla = document.getElementById('_DHTML_TABLA_DINAMICA_TD_ELEMENTOS_' + x.k);
      const s = tabla && tabla.querySelector(`select[name="C_VALORACION_${x.n}"]`);
      const o = tabla && tabla.querySelector(`textarea[name="T_OBSERVAC_${x.n}"]`);
      if (!s) return { error: 'No encuentro el indicador ' + x.n + ' del objetivo ' + x.k };
      if (x.valor) {
        fijar(s, x.valor);
        if (s.value !== x.valor) return { error: 'Séneca no admite «' + x.valor + '» en el indicador ' + x.n + ' del objetivo ' + x.k };
        marca(s);
      }
      if (x.observaciones != null && o) { fijar(o, x.observaciones); marca(o); }
    }
    if (primero && !op.pulsar) resaltar(primero);
    return { ok: true };
  }
  if (op.tipo === 'objetivo') {
    const s = g('X_OBJPROESP');
    if (!s) return { error: 'No encuentro el selector de objetivo' };
    fijar(s, op.valor);
    return { ok: true };
  }
  if (op.tipo === 'campos') {
    let primero = null;
    for (const [id, v] of Object.entries(op.valores)) {
      const e = g(id);
      if (!e) continue;
      fijar(e, v);
      e.style.background = '#fff4d6';
      primero = primero || e;
    }
    resaltar(primero);
    return primero ? { ok: true } : { error: 'No encuentro los campos' };
  }
  if (op.tipo === 'areas') {
    const d = g('cAreasDisp');
    let n = 0;
    [...d.options].forEach((o) => { o.selected = op.textos.includes(o.text.trim()); if (o.selected) n++; });
    if (!n) return { error: 'Esas áreas no están en la lista de disponibles' };
    g('rightcAreas').click();
    return { ok: true };
  }
  return { error: 'Acción desconocida' };
}

async function pestañaActiva() {
  const [tab] = await chrome.tabs.query({ active: true, lastFocusedWindow: true });
  return tab;
}

async function leerAhora(tabId) {
  const tab = tabId ? await chrome.tabs.get(tabId).catch(() => null) : await pestañaActiva();
  let info = null;
  let frameId = 0;
  if (tab && /juntadeandalucia\.es/.test(tab.url || '')) {
    try {
      const res = await chrome.scripting.executeScript({ target: { tabId: tab.id, allFrames: true }, func: leerPantalla });
      // Si varios marcos responden, gana la pantalla más concreta
      const prioridad = { valoracion: 4, mapa: 4, area: 3, datos: 2, apartados: 1, valoraciones: 1 };
      const r = res.filter((x) => x.result).sort((a, b) => (prioridad[b.result.pantalla] || 0) - (prioridad[a.result.pantalla] || 0))[0];
      if (r) { info = r.result; frameId = r.frameId; }
    } catch { /* pestaña sin permiso o recargándose */ }
  }
  return { tab, info, frameId };
}

async function leer() {
  if (ocupado) return;
  const { tab, info, frameId } = await leerAhora();
  const firma = JSON.stringify([info, !!datos, ambitoElegido, objetivoElegido]);
  if (firma === ultimaFirma) return;
  ultimaFirma = firma;
  lectura = tab && info ? { tabId: tab.id, frameId, info } : null;
  pintar();
}

async function ejecutar(op, siguiente) {
  if (!lectura) return;
  ocupado = true;
  try {
    const [r] = await chrome.scripting.executeScript({
      target: { tabId: lectura.tabId, frameIds: [lectura.frameId] },
      world: 'MAIN', // en el mundo de la página: Chrome no deja pulsar enlaces javascript: desde el aislado
      func: accionEnPagina,
      args: [op],
    });
    const res = r && r.result;
    if (res && res.ok) estado(siguiente);
    else estado((res && res.error) || 'No se pudo completar', true);
  } catch (e) {
    estado('Error: ' + e.message, true);
  } finally {
    ocupado = false;
  }
}

// ─── Modo automático: el panel dirige cada paso y espera a ver el resultado en la tabla ───
let cancelar = false;
const dormir = (ms) => new Promise((r) => setTimeout(r, ms));

async function accionAuto(op) {
  const { tab, info, frameId } = await leerAhora(lectura.tabId);
  if (!tab || !info) throw new Error('No encuentro la pantalla de Séneca');
  const [r] = await chrome.scripting.executeScript({ target: { tabId: tab.id, frameIds: [frameId] }, world: 'MAIN', func: accionEnPagina, args: [op] });
  const res = r && r.result;
  if (!res || !res.ok) throw new Error((res && res.error) || 'No se pudo completar');
}

// Relee la pantalla hasta que se cumpla la condición (tolera recargas de Séneca)
async function esperar(cond, que, ms = 25000) {
  const fin = Date.now() + ms;
  let vista = 'ninguna reconocida';
  while (Date.now() < fin) {
    if (cancelar) throw new Error('Detenido');
    await dormir(700);
    const { info } = await leerAhora(lectura.tabId);
    if (info) vista = info.pantalla;
    if (info && cond(info)) return info;
  }
  throw new Error(`Séneca no ha mostrado el resultado esperado: ${que} (la extensión ve la pantalla «${vista}»).`);
}

async function automatico(pasos) {
  ocupado = true;
  cancelar = false;
  pintarProgreso('Empezando…');
  try {
    await pasos((msg) => pintarProgreso(msg));
  } catch (e) {
    ocupado = false;
    ultimaFirma = '';
    await leer();
    estado((e.message === 'Detenido' ? 'Detenido. ' : 'Parado: ') + e.message.replace('Detenido', '') + ' Lo ya aplicado está guardado; puedes volver a pulsar el botón para seguir.', e.message !== 'Detenido');
    return;
  }
  ocupado = false;
  ultimaFirma = '';
  await leer();
}

function pintarProgreso(msg) {
  const p = $('pantalla');
  p.replaceChildren(el('p', '', '⏳ ' + msg), boton('Detener', () => { cancelar = true; }, true));
}

const SECCIONES = [
  ['indicadores', 'Indicadores', { num: 'N_IND', td: 'TD_IND', aplicar: 'BOTON_APLICAR_IND', pestanna: 'Indicadores evaluación' }],
  ['contenidos', 'Contenidos', { num: 'N_CONT', td: 'TD_CONT', aplicar: 'BOTON_APLICAR_CONT', pestanna: 'Contenidos' }],
  ['actividades', 'Actividades', { num: 'N_ACT', td: 'TD_ACT', aplicar: 'BOTON_APLICAR_ACT', pestanna: 'Actividades y Tareas' }],
];

function objetivoDeApp(textoSeneca) {
  return todosLosObjetivos().find((x) => iguales(x.obj.objetivo, sinNumero(textoSeneca)));
}

const TABLAS = { indicadores: 'TABLA_INDICADORES', contenidos: 'TABLA_CONTENIDOS', actividades: 'TABLA_ACTIVIDADES', competencias: 'TABLA_COMPETENCIAS' };
const PESTANNAS = { indicadores: 'Indicadores evaluación', contenidos: 'Contenidos', actividades: 'Actividades y Tareas', competencias: 'Contribución competencias' };

// Borra de Séneca los elementos de la lista indicada, esperando a que desaparezca cada uno
async function borrarElementos(clave, textos, valorObj, avance) {
  for (const t of textos) {
    if (cancelar) throw new Error('Detenido');
    avance(`borrando «${t.slice(0, 40)}»…`);
    await accionAuto({ tipo: 'borrarFila', tabla: TABLAS[clave], texto: t, pestanna: PESTANNAS[clave] });
    await esperar((i) => i.pantalla === 'mapa' && i.objetivoValor === valorObj && !i[clave].some((x) => norm(x) === norm(t)), 'borrar «' + t.slice(0, 40) + '»');
  }
}

// ─── Corregir textos con Detalle (mantiene la numeración y no borra nada) ───
let corregirTextos = true;

// Empareja cada texto de Séneca que no coincide con el más parecido de la app (palabras en común)
function emparejar(app, sen) {
  const d = comparar(app, sen);
  const pal = (s) => new Set(norm(s).split(/[^a-z0-9]+/).filter((w) => w.length > 2));
  const parecido = (a, b) => {
    const A = pal(a);
    const B = pal(b);
    if (!A.size || !B.size) return 0;
    let c = 0;
    A.forEach((w) => { if (B.has(w)) c++; });
    return c / (A.size + B.size - c);
  };
  const cand = [];
  d.sobran.forEach((s) => d.faltan.forEach((a) => cand.push([parecido(s, a), s, a])));
  cand.sort((x, y) => y[0] - x[0]);
  const usadosS = new Set();
  const usadosA = new Set();
  const pares = [];
  cand.forEach(([p, s, a]) => {
    if (p >= 0.3 && !usadosS.has(s) && !usadosA.has(a)) { usadosS.add(s); usadosA.add(a); pares.push([s, a]); }
  });
  return { pares, faltan: d.faltan.filter((a) => !usadosA.has(a)), sobran: d.sobran.filter((s) => !usadosS.has(s)) };
}

// Tras Aceptar en un Detalle, Séneca vuelve sola o hay que pulsar Volver
async function volverA(cond, que) {
  try {
    return await esperar(cond, que, 8000);
  } catch (e) {
    if (e.message === 'Detenido') throw e;
    const { info } = await leerAhora(lectura.tabId);
    if (!info || info.pantalla !== 'detalle') throw e;
    await accionAuto({ tipo: 'boton', funcion: 'volver' });
    return esperar(cond, que);
  }
}

async function corregirEnDetalle(tabla, pestanna, viejo, nuevo, pantallaVuelta, avance) {
  if (cancelar) throw new Error('Detenido');
  avance(`corrigiendo «${viejo.slice(0, 40)}»…`);
  await accionAuto({ tipo: 'menuFila', tabla, texto: viejo, opcion: 'Detalle', pestanna });
  await esperar((i) => i.pantalla === 'detalle', 'abrir el Detalle de «' + viejo.slice(0, 40) + '»');
  await accionAuto({ tipo: 'editarDetalle', valor: nuevo });
  return volverA((i) => i.pantalla === pantallaVuelta, 'volver tras corregir «' + viejo.slice(0, 40) + '»');
}

// Tras volver de un Detalle, el mapa puede mostrar otro objetivo: se vuelve a elegir
async function asegurarObjetivo(op) {
  const { info } = await leerAhora(lectura.tabId);
  if (info && info.pantalla === 'mapa' && info.objetivoValor === op.valor) return info;
  await accionAuto({ tipo: 'objetivo', valor: op.valor });
  return esperar((i) => i.pantalla === 'mapa' && i.objetivoValor === op.valor, 'cambio de objetivo');
}

// Recorre todos los objetivos del desplegable del mapa de relaciones: corrige los textos cambiados,
// aplica lo que falta y, si se pide, borra lo que sobra (vaciando antes los objetivos que no están en la app)
async function hacerMapa(avance, borrar) {
  sinProgramaCompleto();
  let info = (await leerAhora(lectura.tabId)).info;
  const todos = info.opcionesObjetivo.map((op) => ({ op, app: objetivoDeApp(op.texto) }));
  const lista = borrar ? todos : todos.filter((x) => x.app);
  if (!lista.length) throw new Error('Ningún objetivo de Séneca coincide con los de la app.');
  for (let k = 0; k < lista.length; k++) {
    const { op, app } = lista[k];
    const etiqueta = `Objetivo ${k + 1}/${lista.length}`;
    if (info.objetivoValor !== op.valor) {
      avance(`${etiqueta}: abriendo…`);
      await accionAuto({ tipo: 'objetivo', valor: op.valor });
      info = await esperar((i) => i.pantalla === 'mapa' && i.objetivoValor === op.valor, 'cambio de objetivo');
    }
    if (app && corregirTextos) {
      for (const [clave] of SECCIONES) {
        for (const [viejo, nuevo] of emparejar(app.obj[clave] || [], info[clave]).pares) {
          await corregirEnDetalle(TABLAS[clave], PESTANNAS[clave], viejo, nuevo, 'mapa', (m) => avance(`${etiqueta}: ${m}`));
          await asegurarObjetivo(op);
          info = await esperar((i) => i.pantalla === 'mapa' && i.objetivoValor === op.valor && i[clave].some((x) => norm(x) === norm(nuevo)), 'texto corregido');
        }
      }
    }
    if (borrar) {
      for (const clave of Object.keys(TABLAS)) {
        const sobran = app ? comparar(app.obj[clave] || [], info[clave]).sobran : info[clave].slice();
        if (sobran.length) await borrarElementos(clave, sobran, op.valor, (m) => avance(`${etiqueta}: ${m}`));
      }
      info = (await leerAhora(lectura.tabId)).info;
      if (!app) continue;
    }
    for (const [clave, nombre, cfg] of SECCIONES) {
      const faltan = comparar(app.obj[clave] || [], info[clave]).faltan;
      if (!faltan.length) continue;
      avance(`${etiqueta}: ${nombre.toLowerCase()} (${faltan.length})…`);
      await accionAuto(Object.assign({ tipo: 'lista', textos: faltan, pulsar: true }, cfg));
      info = await esperar((i) => i.pantalla === 'mapa' && i.objetivoValor === op.valor && !comparar(faltan, i[clave]).faltan.length, nombre.toLowerCase() + ' añadidos');
    }
    for (const c of comparar(app.obj.competencias || [], info.competencias).faltan) {
      const exacto = info.compDisponibles.find((d) => norm(d) === norm(c));
      if (!exacto) continue;
      avance(`${etiqueta}: competencia «${exacto}»…`);
      await accionAuto({ tipo: 'competencia', texto: exacto, pestanna: 'Contribución competencias', pulsar: true });
      info = await esperar((i) => i.pantalla === 'mapa' && i.objetivoValor === op.valor && i.competencias.some((x) => norm(x) === norm(exacto)), 'competencia añadida');
    }
  }
  const sinApp = todos.filter((x) => !x.app).length;
  return `${todos.length - sinApp} objetivo(s) completados.` + (sinApp ? (borrar ? ` ${sinApp} objetivo(s) que no están en la app se han vaciado.` : ` ${sinApp} de Séneca no están en la app y no se han tocado.`) : '');
}

function autoMapa() {
  automatico(async (avance) => {
    ultimoEstado = { msg: 'Listo: ' + await hacerMapa(avance, borrarSobrantes) + (borrarSobrantes ? '' : ' Lo que sobre, bórralo tú.') };
  });
}

// Recorrido completo: Apartados → cada área → objetivos → mapa de relaciones → volver → aceptar → siguiente
let pulsarAceptar = true;

function camposArea(amb, info) {
  const org = amb.organizacion || {};
  const valores = {};
  [['D_TITULO', amb.programa, info.titulo], ['D_ORGANIZACION', org.organizacion, info.organizacion], ['D_RECURSOS', org.recursos, info.recursos]]
    .forEach(([id, app, sen]) => { if (String(app || '').trim() && norm(app) !== norm(sen)) valores[id] = String(app).trim(); });
  // El título es obligatorio en Séneca (sin él no deja Aplicar objetivos): si la app no lo tiene, el nombre del ámbito
  if (!String(info.titulo || '').trim() && !valores.D_TITULO) valores.D_TITULO = amb.ambito;
  return valores;
}

// Lo copiado de una valoración de Séneca no trae contenidos ni actividades: no sirve para rellenar el programa
function sinProgramaCompleto() {
  if (datos && datos.soloEvaluacion) throw new Error('Los datos pegados solo traen una evaluación. Para el programa, copia la ficha en la app con «Copiar para Séneca».');
}

function autoPrograma() {
  automatico(async (avance) => {
    sinProgramaCompleto();
    const hechos = new Set();
    const resumen = [];
    for (let vuelta = 0; vuelta < 40; vuelta++) {
      let info = (await leerAhora(lectura.tabId)).info;
      if (!info) throw new Error('No reconozco la pantalla de Séneca.');

      if (info.pantalla === 'apartados') {
        const sig = datos.ambitos.find((a) => !hechos.has(a.ambito) && info.areas.some((x) => norm(x.area) === norm(a.ambito)));
        if (!sig) break;
        const fila = info.areas.find((x) => norm(x.area) === norm(sig.ambito)).fila;
        avance(`${sig.ambito}: abriendo…`);
        ambitoElegido = sig.ambito;
        await abrirDesdeMenu(`showOpciones(${fila})`, 'Detalle', 'area', 'abrir la propuesta de área');
        continue;
      }
      if (info.pantalla !== 'area') throw new Error('Empieza desde «Apartados del documento» o desde una Propuesta de área.');

      const amb = datos.ambitos.find((a) => a.ambito === elegirAmbito(info));
      if (!amb || hechos.has(amb.ambito)) break;
      hechos.add(amb.ambito);

      if (corregirTextos) {
        for (const [viejo, nuevo] of emparejar(amb.objetivos.map((o) => o.objetivo), info.objetivos).pares) {
          await corregirEnDetalle('TABLA_OBJETIVOS', null, viejo, nuevo, 'area', (m) => avance(`${amb.ambito}: ${m}`));
          info = await esperar((i) => i.pantalla === 'area' && i.objetivos.some((x) => norm(x) === norm(nuevo)), 'objetivo corregido');
        }
      }
      const faltan = comparar(amb.objetivos.map((o) => o.objetivo), info.objetivos).faltan;
      const previos = camposArea(amb, info);
      if (faltan.length && Object.keys(previos).length) {
        // Antes de aplicar objetivos: Séneca exige el título
        avance(`${amb.ambito}: título, organización y recursos…`);
        await accionAuto({ tipo: 'campos', valores: previos });
        await dormir(300);
      }
      if (faltan.length) {
        avance(`${amb.ambito}: añadiendo ${faltan.length} objetivo(s)…`);
        await accionAuto({ tipo: 'lista', num: 'N_OBJ', td: 'TD_OBJ', aplicar: 'BOTON_APLICAR_OBJ', textos: faltan, pulsar: true });
        info = await esperar((i) => i.pantalla === 'area' && !comparar(faltan, i.objetivos).faltan.length, 'objetivos añadidos');
      }
      if (info.objetivos.length) {
        avance(`${amb.ambito}: abriendo el mapa de relaciones…`);
        await abrirDesdeMenu("showOpciones('TABLA_OBJETIVOS', 1, 1", 'Mapa de relaciones', 'mapa', 'abrir el mapa de relaciones');
        resumen.push(amb.ambito + ': ' + await hacerMapa((m) => avance(amb.ambito + ' · ' + m), borrarSobrantes));
        avance(`${amb.ambito}: volviendo…`);
        await accionAuto({ tipo: 'boton', funcion: 'volver' });
        info = await esperar((i) => i.pantalla === 'area', 'volver a la propuesta de área');
      }
      if (borrarSobrantes) {
        // Los objetivos que no están en la app ya se han vaciado en el mapa: ahora se pueden borrar
        for (const t of comparar(amb.objetivos.map((o) => o.objetivo), info.objetivos).sobran) {
          avance(`${amb.ambito}: borrando el objetivo «${t.slice(0, 40)}»…`);
          await accionAuto({ tipo: 'borrarFila', tabla: 'TABLA_OBJETIVOS', texto: t });
          info = await esperar((i) => i.pantalla === 'area' && !i.objetivos.some((x) => norm(x) === norm(t)), 'borrar el objetivo «' + t.slice(0, 40) + '»');
        }
      }

      const valores = camposArea(amb, info);
      if (Object.keys(valores).length) {
        avance(`${amb.ambito}: título, organización y recursos…`);
        await accionAuto({ tipo: 'campos', valores });
      }
      if (!pulsarAceptar) {
        ultimoEstado = { msg: resumen.join(' ') + ` Revisa «${amb.ambito}» y pulsa Aceptar en Séneca. Para la siguiente área, vuelve a pulsar el botón.` };
        return;
      }
      avance(`${amb.ambito}: aceptando…`);
      await accionAuto({ tipo: 'boton', funcion: 'aceptar' });
      info = await esperar((i) => i.pantalla === 'apartados' || (i.pantalla === 'area' && !Object.keys(camposArea(amb, i)).length), 'guardar la propuesta de área');
      if (info.pantalla === 'area') {
        await accionAuto({ tipo: 'boton', funcion: 'volver' });
        await esperar((i) => i.pantalla === 'apartados', 'volver a Apartados');
      }
    }
    const sinArea = datos.ambitos.filter((a) => !hechos.has(a.ambito)).map((a) => a.ambito);
    ultimoEstado = { msg: 'Programa completado. ' + resumen.join(' ') + (sinArea.length ? ` No están en Séneca: ${sinArea.join(', ')} (asígnalas en Datos del PE y vuelve a pulsar).` : '') + (borrarSobrantes ? '' : ' Lo que sobre, bórralo tú.') };
  });
}

// Abre una pantalla desde un menú de fila; si Séneca no cambia de pantalla, lo reintenta (hasta 3 veces)
async function abrirDesdeMenu(fila, opcion, pantalla, que) {
  const origen = (await leerAhora(lectura.tabId)).info;
  for (let intento = 1; ; intento++) {
    await accionAuto({ tipo: 'menu', fila, opcion });
    try {
      return await esperar((i) => i.pantalla === pantalla, que, 9000);
    } catch (e) {
      if (e.message === 'Detenido' || intento >= 3) throw e;
      // Solo se reintenta si Séneca sigue en la pantalla de partida (no si está cargando la nueva)
      const { info } = await leerAhora(lectura.tabId);
      if (info && info.pantalla === pantalla) return info;
      if (!info || !origen || info.pantalla !== origen.pantalla) return esperar((i) => i.pantalla === pantalla, que);
    }
  }
}

// ─── Copiar de Séneca: recorre todas las áreas y objetivos y arma el JSON pae-seneca (sin datos personales) ───
let exportado = null;
let copiaPendiente = false; // solo si el navegador no dejó copiar automáticamente

function autoExportar() {
  automatico(async (avance) => {
    let info = (await leerAhora(lectura.tabId)).info;
    if (!info || info.pantalla !== 'apartados') throw new Error('Empieza desde «Apartados del documento».');
    const ambitos = [];
    for (const fila of info.areas) {
      avance(`${fila.area}: abriendo…`);
      const area = await abrirDesdeMenu(`showOpciones(${fila.fila})`, 'Detalle', 'area', 'abrir la propuesta de área');
      const amb = {
        ambito: fila.area, programa: area.titulo.trim(),
        organizacion: { organizacion: area.organizacion.trim(), recursos: area.recursos.trim() },
        objetivos: area.objetivos.map((t) => ({ objetivo: t, indicadores: [], contenidos: [], actividades: [], competencias: [] })),
      };
      if (area.objetivos.length) {
        avance(`${fila.area}: abriendo el mapa de relaciones…`);
        let mapa = await abrirDesdeMenu("showOpciones('TABLA_OBJETIVOS', 1, 1", 'Mapa de relaciones', 'mapa', 'abrir el mapa de relaciones');
        const opciones = mapa.opcionesObjetivo;
        for (let k = 0; k < opciones.length; k++) {
          const op = opciones[k];
          avance(`${fila.area}: objetivo ${k + 1}/${opciones.length}…`);
          if (mapa.objetivoValor !== op.valor) {
            await accionAuto({ tipo: 'objetivo', valor: op.valor });
            mapa = await esperar((i) => i.pantalla === 'mapa' && i.objetivoValor === op.valor, 'cambio de objetivo');
          }
          const destino = amb.objetivos.find((o) => iguales(sinNumero(op.texto), o.objetivo)) || amb.objetivos[k];
          if (!destino) continue;
          destino.objetivo = sinNumero(op.texto); // el desplegable trae el texto completo
          ['indicadores', 'contenidos', 'actividades', 'competencias'].forEach((c) => { destino[c] = mapa[c].slice(); });
        }
        avance(`${fila.area}: volviendo…`);
        await accionAuto({ tipo: 'boton', funcion: 'volver' });
        await esperar((i) => i.pantalla === 'area', 'volver a la propuesta de área');
      }
      ambitos.push(amb);
      await accionAuto({ tipo: 'boton', funcion: 'volver' });
      await esperar((i) => i.pantalla === 'apartados', 'volver a Apartados');
    }
    exportado = { formato: 'pae-seneca', version: 1, alumno: '', curso: '', unidad: '', fechaElaboracion: '', fechaFinVigencia: '', ambitos };
    chrome.storage.local.set({ exportado });
    const nObj = ambitos.reduce((n, a) => n + a.objetivos.length, 0);
    const resumen = `${ambitos.length} área(s), ${nObj} objetivo(s)`;
    copiaPendiente = !(await copiarTexto(JSON.stringify(exportado, null, 2)));
    ultimoEstado = !copiaPendiente
      ? { msg: `✓ Copiado en el portapapeles: ${resumen}. Pégalo en la app («Importar») o en la IA para editarlo.` }
      : { msg: `Leído de Séneca (${resumen}), pero el navegador no ha dejado copiarlo solo: pulsa «Copiar al portapapeles».`, error: true };
  });
}

// Copia al portapapeles: desde el panel y, si no tiene el foco, desde la pestaña de Séneca
async function copiarTexto(texto) {
  try { await navigator.clipboard.writeText(texto); return true; } catch { /* sin foco */ }
  try {
    const [r] = await chrome.scripting.executeScript({
      target: { tabId: lectura.tabId }, world: 'MAIN', args: [texto],
      func: (t) => navigator.clipboard.writeText(t).then(() => true, () => false),
    });
    if (r && r.result) return true;
  } catch { /* sin permiso */ }
  const ta = document.createElement('textarea');
  ta.value = texto;
  document.body.append(ta);
  ta.select();
  let ok = false;
  try { ok = document.execCommand('copy'); } catch { /* nada */ }
  ta.remove();
  return ok;
}

function pintarExportado(p) {
  if (!exportado || !copiaPendiente) return;
  p.append(boton('Copiar al portapapeles', async () => {
    try {
      await navigator.clipboard.writeText(JSON.stringify(exportado, null, 2));
      copiaPendiente = false;
      ultimoEstado = { msg: '✓ Copiado. Pégalo en la app («Importar») o en la IA para editarlo.' };
      ultimaFirma = '';
      leer();
    } catch (e) { estado('No se pudo copiar: ' + e.message, true); }
  }, true));
}

let borrarSobrantes = false;

function casilla(texto, valor, onChange) {
  const lbl = el('label', 'nota');
  const chk = el('input');
  chk.type = 'checkbox';
  chk.checked = valor;
  chk.addEventListener('change', () => onChange(chk.checked));
  lbl.append(chk, document.createTextNode(' ' + texto));
  lbl.style.display = 'block';
  return lbl;
}

function controlesPrograma(p) {
  p.append(boton('▶ Rellenar todo el programa', () => autoPrograma()));
  p.append(casilla('Pulsar Aceptar al terminar cada área y seguir con la siguiente', pulsarAceptar, (v) => { pulsarAceptar = v; }));
  p.append(casilla('Corregir con «Detalle» los textos que han cambiado (mantiene la numeración)', corregirTextos, (v) => { corregirTextos = v; }));
  p.append(casilla('Borrar en Séneca lo que no está en la app (objetivos, indicadores, contenidos, actividades y competencias)', borrarSobrantes, (v) => { borrarSobrantes = v; }));
}

// ─── Evaluación: valoraciones por trimestre ───
// La 1.ª valoración de la lista (por fecha) es el 1T, la 2.ª el 2T y la 3.ª el 3T. 1T y 2T son «Contínua» y 3T «Final».
const TRIMESTRES = ['1T', '2T', '3T'];
const TIPO_TRIM = { '1T': 'C', '2T': 'C', '3T': 'F' };
const NOMBRE_TIPO = { C: 'Contínua', F: 'Final' };

// Trimestre del calendario escolar: sep–dic 1T, ene–mar 2T, abr–ago 3T
function trimestreCalendario(fecha = new Date()) {
  const m = fecha.getMonth();
  return m >= 8 ? '1T' : m <= 2 ? '2T' : '3T';
}
let trimEval = trimestreCalendario();

const dosCifras = (n) => String(n).padStart(2, '0');
const fechaSeneca = (d) => `${dosCifras(d.getDate())}/${dosCifras(d.getMonth() + 1)}/${d.getFullYear()}`;
function leerFecha(s) {
  const m = String(s || '').match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  return m ? new Date(+m[3], +m[2] - 1, +m[1]) : null;
}

// Valoraciones de la lista ordenadas por fecha (a igual fecha, en el orden de la tabla) con su trimestre
function valoracionesOrdenadas(filas) {
  return filas.map((f, i) => ({ ...f, i, t: (leerFecha(f.fecha) || new Date(0)).getTime() }))
    .sort((a, b) => a.t - b.t || a.i - b.i)
    .map((f, i) => ({ ...f, trimestre: TRIMESTRES[i] || '' }));
}

// Qué hará «Volcar» en el trimestre T: editar la que hay, crear una nueva o parar
function planLista(filas, T) {
  const ord = valoracionesOrdenadas(filas);
  const n = TRIMESTRES.indexOf(T) + 1;
  if (ord.length >= n) return { accion: 'editar', fila: ord[n - 1], ord };
  if (ord.length === n - 1) {
    // La fecha nueva es la de hoy; si la última es de hoy o posterior, el día siguiente a esa (para no cambiar el orden)
    let d = new Date();
    d.setHours(0, 0, 0, 0);
    const ult = ord.length ? leerFecha(ord[ord.length - 1].fecha) : null;
    if (ult && ult >= d) { d = new Date(ult); d.setDate(d.getDate() + 1); }
    return { accion: 'crear', tipo: TIPO_TRIM[T], fecha: fechaSeneca(d), ord, fechaCambiada: !!ult && fechaSeneca(d) !== fechaSeneca(new Date()) };
  }
  return { accion: 'falta', ord, falta: TRIMESTRES[ord.length] };
}

// ¿Traen los datos de la app valoraciones de ese trimestre?
function hayEvaluacion(T) {
  return !!datos && datos.ambitos.some((a) => a.objetivos.some((o) => (o.valoracion && o.valoracion[T]) || (o.evaluacion || []).some((e) => e[T])));
}

// Empareja la valoración de Séneca con los datos de la app y calcula qué hay que escribir para el trimestre T
function planValoracion(info, T) {
  const appObjs = [];
  datos.ambitos.forEach((a) => a.objetivos.forEach((o) => appObjs.push({ ambito: a.ambito, obj: o, usado: false, indUsados: new Set() })));
  const objetivos = {};
  const indicadores = [];
  const res = { objetivos, indicadores, nObj: 0, nInd: 0, cambios: 0, filas: [], noEnSeneca: [], noEnApp: [] };
  const valorDe = (o, texto) => (o.evaluacion || []).find((e) => norm(e.indicador) === norm(texto));
  info.objetivos.forEach((s) => {
    const texto = sinNumero(s.objetivo);
    const cand = (x) => !x.usado && iguales(x.obj.objetivo, texto);
    const app = appObjs.find((x) => cand(x) && norm(x.ambito) === norm(s.area)) || appObjs.find(cand);
    if (!app) {
      res.noEnApp.push(`Objetivo «${texto.slice(0, 60)}»`);
      return;
    }
    app.usado = true;
    const v = app.obj.valoracion && app.obj.valoracion[T];
    if (v) {
      res.nObj++;
      if (v !== s.valor) { objetivos[s.k] = v; res.cambios++; }
      res.filas.push({ estado: v !== s.valor ? 'falta' : 'ok', texto: `${texto.slice(0, 80)}: ${v !== s.valor ? (s.valor || '—') + ' → ' : ''}${v}` });
    }
    s.indicadores.forEach((si) => {
      // Primero en el mismo objetivo; si no, en cualquier otro de la app
      let dueño = app;
      let t = (app.obj.indicadores || []).find((x) => !app.indUsados.has(x) && iguales(x, sinNumero(si.texto)));
      if (!t) {
        for (const otro of appObjs) {
          t = (otro.obj.indicadores || []).find((x) => !otro.indUsados.has(x) && iguales(x, sinNumero(si.texto)));
          if (t) { dueño = otro; break; }
        }
      }
      if (!t) { res.noEnApp.push(`Indicador «${sinNumero(si.texto).slice(0, 60)}»`); return; }
      dueño.indUsados.add(t);
      const e = valorDe(dueño.obj, t);
      const val = e && e[T];
      if (!val) return; // sin valoración en la app para T: no se toca
      res.nInd++;
      const obs = String(e.observaciones || '').trim();
      const cambia = val !== si.valor;
      const cambiaObs = !!obs && norm(obs) !== norm(si.observaciones);
      if (cambia || cambiaObs) {
        indicadores.push({ k: s.k, n: si.n, valor: cambia ? val : '', observaciones: cambiaObs ? obs : null });
        res.cambios++;
      }
      res.filas.push({ estado: cambia || cambiaObs ? 'falta' : 'ok', texto: `  · ${t.slice(0, 70)}: ${cambia ? (si.valor || '—') + ' → ' : ''}${val}${cambiaObs ? ' (+ observaciones)' : ''}` });
    });
  });
  appObjs.forEach((x) => {
    if (!x.usado) { res.noEnSeneca.push(`Objetivo «${x.obj.objetivo.slice(0, 60)}»`); return; }
    (x.obj.indicadores || []).forEach((t) => { if (!x.indUsados.has(t) && !appObjs.some((y) => y.indUsados.has(t))) res.noEnSeneca.push(`Indicador «${t.slice(0, 60)}»`); });
  });
  return res;
}

const resumirLista = (l) => l.slice(0, 6).join('; ') + (l.length > 6 ? `; y ${l.length - 6} más` : '');

function informeValoracion(plan) {
  let msg = `${plan.nObj} objetivo(s) y ${plan.nInd} indicador(es) rellenados (${plan.cambios} cambio(s)).`;
  if (plan.noEnSeneca.length) msg += ` De la app no están en Séneca (${plan.noEnSeneca.length}): ${resumirLista(plan.noEnSeneca)}.`;
  if (plan.noEnApp.length) msg += ` De Séneca no están en la app (${plan.noEnApp.length}): ${resumirLista(plan.noEnApp)}.`;
  return msg;
}

// Rellena la valoración abierta con el trimestre T, pulsa Aceptar y espera a volver a la lista
async function rellenarYAceptar(T, avance, cabecera, minimo) {
  let info = (await leerAhora(lectura.tabId)).info;
  if (cabecera) {
    avance(`${T}: tipo ${NOMBRE_TIPO[cabecera.tipo]} y fecha ${cabecera.fecha}…`);
    await accionAuto({ tipo: 'valoracion', cabecera });
    info = await esperar((i) => i.pantalla === 'valoracion' && i.tipo === cabecera.tipo && i.objetivos.length > 0, 'los objetivos de la valoración nueva');
  }
  if (!info.objetivos.length) throw new Error('La valoración no muestra objetivos.');
  const plan = planValoracion(info, T);
  if (plan.cambios) {
    avance(`${T}: rellenando ${plan.nObj} objetivo(s) y ${plan.nInd} indicador(es)…`);
    await accionAuto({ tipo: 'valoracion', objetivos: plan.objetivos, indicadores: plan.indicadores, pulsar: true });
    await dormir(300);
    // Comprueba que Séneca se ha quedado con todo antes de guardar
    const ahora = (await leerAhora(lectura.tabId)).info;
    if (!ahora || ahora.pantalla !== 'valoracion' || planValoracion(ahora, T).cambios) throw new Error('Séneca no ha aceptado todos los valores escritos.');
  }
  avance(`${T}: aceptando…`);
  await accionAuto({ tipo: 'boton', funcion: 'aceptar' });
  const enLista = (i) => i.pantalla === 'valoraciones' && i.filas.length >= minimo;
  try {
    await esperar(enLista, 'volver a la lista de valoraciones', 10000);
  } catch (e) {
    if (e.message === 'Detenido') throw e;
    // Si Séneca guarda y se queda en el detalle, se vuelve a la lista
    const { info: i } = await leerAhora(lectura.tabId);
    if (!i || i.pantalla !== 'valoracion') throw e;
    await accionAuto({ tipo: 'boton', funcion: 'volver' });
    await esperar(enLista, 'ver la valoración guardada en la lista');
  }
  return plan;
}

function autoVolcarEvaluacion(T) {
  automatico(async (avance) => {
    let info = (await leerAhora(lectura.tabId)).info;
    let cabecera = null;
    let minimo = 1;
    let como = '';
    if (info && info.pantalla === 'valoraciones') {
      const plan = planLista(info.filas, T);
      if (plan.accion === 'falta') throw new Error(`Falta la valoración del ${plan.falta} en Séneca: vuelca antes ese trimestre (no se crea la del ${T} para no desordenarlas).`);
      minimo = TRIMESTRES.indexOf(T) + 1;
      if (plan.accion === 'editar') {
        avance(`${T}: abriendo la valoración del ${plan.fila.fecha}…`);
        await abrirDesdeMenu(`showOpciones(${plan.fila.fila})`, 'Editar', 'valoracion', 'abrir la valoración con Editar');
        como = `editada la del ${plan.fila.fecha}`;
      } else {
        avance(`${T}: creando una valoración nueva…`);
        await accionAuto({ tipo: 'boton', funcion: 'nuevo' });
        await esperar((i) => i.pantalla === 'valoracion', 'abrir una valoración nueva');
        cabecera = { tipo: plan.tipo, fecha: plan.fecha };
        como = `nueva, ${NOMBRE_TIPO[plan.tipo]} con fecha ${plan.fecha}` + (plan.fechaCambiada ? ' (la anterior es de hoy o posterior, y la nueva tiene que ir detrás)' : '');
      }
    } else if (info && info.pantalla === 'valoracion') {
      // Desde el detalle abierto: si es nueva, se elige el tipo del trimestre y se deja la fecha que traiga
      if (!info.tipoBloqueado && (!info.tipo || info.tipo === '-1')) {
        cabecera = { tipo: TIPO_TRIM[T], fecha: info.fecha || fechaSeneca(new Date()) };
        como = `nueva, ${NOMBRE_TIPO[cabecera.tipo]}`;
      } else como = 'la abierta';
    } else throw new Error('Empieza desde la lista de valoraciones o desde una valoración abierta.');
    const plan = await rellenarYAceptar(T, avance, cabecera, minimo);
    ultimoEstado = { msg: `✓ Evaluación del ${T} guardada en Séneca (${como}): ` + informeValoracion(plan) };
  });
}

// Copiar de Séneca la valoración del trimestre T: Editar → leer → Volver (sin guardar)
function autoCopiarEvaluacion(T) {
  automatico(async (avance) => {
    const info = (await leerAhora(lectura.tabId)).info;
    if (!info || info.pantalla !== 'valoraciones') throw new Error('Empieza desde la lista de valoraciones.');
    const ord = valoracionesOrdenadas(info.filas);
    const fila = ord[TRIMESTRES.indexOf(T)];
    if (!fila) throw new Error(`En Séneca no hay valoración del ${T} (hay ${ord.length}).`);
    avance(`${T}: abriendo la valoración del ${fila.fecha}…`);
    const val = await abrirDesdeMenu(`showOpciones(${fila.fila})`, 'Editar', 'valoracion', 'abrir la valoración con Editar');
    await dormir(300);
    const leida = (await leerAhora(lectura.tabId)).info || val;
    avance(`${T}: volviendo sin guardar…`);
    await accionAuto({ tipo: 'boton', funcion: 'volver' });
    await esperar((i) => i.pantalla === 'valoraciones', 'volver a la lista de valoraciones');
    const resumen = await guardarEvaluacionCopiada(leida, T, fila.fecha);
    ultimoEstado = await avisoCopiaEvaluacion(resumen);
  });
}

// Convierte una valoración leída de Séneca en el JSON «solo evaluación» y lo deja en exportado
async function guardarEvaluacionCopiada(leida, T, fecha) {
  const ambitos = [];
  leida.objetivos.forEach((o) => {
    let amb = ambitos.find((a) => norm(a.ambito) === norm(o.area));
    if (!amb) { amb = { ambito: o.area, programa: '', organizacion: { organizacion: '', recursos: '' }, objetivos: [] }; ambitos.push(amb); }
    const obj = {
      objetivo: sinNumero(o.objetivo),
      indicadores: o.indicadores.map((x) => sinNumero(x.texto)).filter(Boolean),
      contenidos: [], actividades: [], competencias: [],
    };
    if (o.valor) obj.valoracion = { [T]: o.valor };
    const ev = o.indicadores.filter((x) => sinNumero(x.texto)).map((x) => ({ indicador: sinNumero(x.texto), [T]: x.valor || '', observaciones: String(x.observaciones || '').trim() }))
      .filter((e) => e[T] || e.observaciones);
    if (ev.length) obj.evaluacion = ev;
    amb.objetivos.push(obj);
  });
  exportado = { formato: 'pae-seneca', version: 1, soloEvaluacion: true, trimestre: T, alumno: '', curso: '', unidad: '', fechaElaboracion: '', fechaFinVigencia: '', ambitos };
  chrome.storage.local.set({ exportado });
  const nInd = leida.objetivos.reduce((n, o) => n + o.indicadores.length, 0);
  return `evaluación del ${T} (${fecha}): ${leida.objetivos.length} objetivo(s), ${nInd} indicador(es)`;
}

async function avisoCopiaEvaluacion(resumen) {
  copiaPendiente = !(await copiarTexto(JSON.stringify(exportado, null, 2)));
  return !copiaPendiente
    ? { msg: `✓ Copiada la ${resumen}. En la app, abre la ficha → «Importar en esta ficha» y pégala: solo cambian las valoraciones.` }
    : { msg: `Leída la ${resumen}, pero el navegador no ha dejado copiarla sola: pulsa «Copiar al portapapeles».`, error: true };
}

// Copia la valoración que está abierta ahora mismo (sin navegar ni guardar)
async function copiarValoracionAbierta(T) {
  const { info } = await leerAhora(lectura.tabId);
  if (!info || info.pantalla !== 'valoracion') { estado('Abre en Séneca una valoración con «Editar».', true); return; }
  const resumen = await guardarEvaluacionCopiada(info, T, info.fecha || '');
  ultimoEstado = await avisoCopiaEvaluacion(resumen);
  ultimaFirma = '';
  leer();
}

function selectorTrimestre(p) {
  p.append(el('div', 'nota', 'Trimestre:'), selector(TRIMESTRES.map((t) => [t, t + (t === trimestreCalendario() ? ' (el actual)' : '')]), trimEval, (v) => { trimEval = v; ultimaFirma = ''; leer(); }));
}

function pintarValoraciones(p, info) {
  $('tituloPantalla').textContent = 'Evaluación: valoraciones';
  selectorTrimestre(p);
  const T = trimEval;
  const ord = valoracionesOrdenadas(info.filas);
  p.append(el('h2', '', 'En Séneca'));
  const ul = el('ul');
  if (!ord.length) ul.append(el('li', '', 'No hay valoraciones todavía.'));
  ord.forEach((f) => {
    const li = el('li', f.trimestre ? (f.trimestre === T ? 'falta' : 'ok') : 'sobra');
    li.append(el('span', 'etq', f.trimestre || 'Sobra'), document.createTextNode(`${f.fecha} · ${f.tipo} · ${f.estado}`));
    ul.append(li);
  });
  p.append(ul, el('p', 'nota', 'Por fecha: la 1.ª es el 1T, la 2.ª el 2T y la 3.ª el 3T.'));
  if (ord.length > 3) p.append(el('p', 'nota', '⚠ Hay más de tres valoraciones: las que sobran no se tocan.'));

  const plan = planLista(info.filas, T);
  p.append(el('h2', '', `Volcar el ${T}`));
  if (!datos) p.append(el('p', 'muted', 'Para volcar la evaluación, pega primero los datos de la app.'));
  else if (plan.accion === 'falta') p.append(el('p', 'nota', `⚠ Falta la valoración del ${plan.falta}: vuelca antes ese trimestre.`));
  else {
    p.append(el('p', 'nota', plan.accion === 'editar'
      ? `Abrirá la del ${plan.fila.fecha} con «Editar», escribirá las valoraciones de la app y pulsará Aceptar.`
      : `Creará una nueva (+) «${NOMBRE_TIPO[plan.tipo]}» con fecha ${plan.fecha}, escribirá las valoraciones de la app y pulsará Aceptar.`));
    if (!hayEvaluacion(T)) p.append(el('p', 'nota', `⚠ Los datos pegados no traen valoraciones del ${T}. En la app, evalúa ese trimestre y vuelve a «Copiar para Séneca».`));
    p.append(boton(`▶ Volcar evaluación del ${T}`, () => autoVolcarEvaluacion(T)));
  }
  p.append(el('h2', '', 'Copiar de Séneca'));
  if (ord.length > TRIMESTRES.indexOf(T)) {
    p.append(boton(`⬇ Copiar evaluación del ${T} de Séneca`, () => autoCopiarEvaluacion(T), true),
      el('p', 'nota', 'La abre con «Editar», la lee y vuelve sin guardar. Pégala en la app con «Importar en esta ficha».'));
  } else p.append(el('p', 'nota', `No hay valoración del ${T} en Séneca para copiar.`));
  pintarExportado(p);
}

function pintarValoracion(p, info) {
  $('tituloPantalla').textContent = 'Evaluación: detalle';
  const nueva = !info.tipoBloqueado && (!info.tipo || info.tipo === '-1');
  if (info.tipo === 'F' && trimEval !== '3T' && !nueva) trimEval = '3T';
  selectorTrimestre(p);
  const T = trimEval;
  p.append(el('p', 'nota', nueva ? `Valoración nueva: se elegirá el tipo «${NOMBRE_TIPO[TIPO_TRIM[T]]}».` : `Valoración ${info.tipo === 'F' ? 'final' : 'continua'} del ${info.fecha}.`));
  if (!nueva) {
    p.append(boton(`⬇ Copiar esta evaluación (${T}) para la app`, () => copiarValoracionAbierta(T), true),
      el('p', 'nota', 'Lee lo que ves en pantalla sin guardar nada. En la app: ficha del alumno → «Importar en esta ficha».'));
    pintarExportado(p);
  }
  if (!datos) { p.append(el('p', 'muted', 'Para volcar aquí la evaluación de la app, pega primero sus datos.')); return; }
  const plan = planValoracion(info, T);
  p.append(el('h2', '', `Valoraciones del ${T} en la app`));
  const ul = el('ul');
  if (!plan.filas.length) ul.append(el('li', '', `La app no tiene valoraciones del ${T} para estos objetivos.`));
  plan.filas.forEach((f) => { const li = el('li', f.estado); li.append(el('span', 'etq', ETIQUETA_EVAL[f.estado]), document.createTextNode(f.texto)); ul.append(li); });
  p.append(ul);
  if (plan.noEnSeneca.length) p.append(el('p', 'nota', `De la app no están en Séneca: ${resumirLista(plan.noEnSeneca)}.`));
  if (plan.noEnApp.length) p.append(el('p', 'nota', `De Séneca no están en la app (no se tocan): ${resumirLista(plan.noEnApp)}.`));
  p.append(boton(`▶ Rellenar con el ${T} y pulsar Aceptar`, () => autoVolcarEvaluacion(T)));
  p.append(el('p', 'nota', 'Nunca pulsa «Finalizar» ni «Borrar valoración».'));
}
const ETIQUETA_EVAL = { ok: '✓ Igual', falta: '✎ Se escribe' };

function boton(texto, onClick, sec) {
  const b = el('button', sec ? 'sec' : '', texto);
  b.addEventListener('click', onClick);
  return b;
}

// ─── Pintado según la pantalla ───
function pintar() {
  const p = $('pantalla');
  p.replaceChildren();
  p.className = '';
  if (!lectura) {
    $('tituloPantalla').textContent = 'Pantalla de Séneca';
    p.className = 'muted';
    p.textContent = 'Abre en Séneca una de estas pantallas del programa específico: Datos del PE, Propuesta de área (Detalle), Mapa de relaciones o la Valoración continua/final (evaluación).';
    return;
  }
  const info = lectura.info;
  if (ultimoEstado && ultimoEstado.pantalla && ultimoEstado.pantalla !== info.pantalla) ultimoEstado = null;
  if (info.pantalla === 'valoraciones' || info.pantalla === 'valoracion') {
    if (info.pantalla === 'valoraciones') pintarValoraciones(p, info); else pintarValoracion(p, info);
    if (ultimoEstado) { ultimoEstado.pantalla = info.pantalla; estado(ultimoEstado.msg, ultimoEstado.error); }
    return;
  }
  if (!datos) {
    if (info.pantalla === 'apartados') {
      $('tituloPantalla').textContent = 'Apartados del documento';
      p.append(boton('⬇ Copiar el programa de Séneca', () => autoExportar(), true));
      pintarExportado(p);
    }
    p.append(el('p', 'muted', 'Para rellenar Séneca, pega primero los datos de la app.'));
    if (ultimoEstado) { ultimoEstado.pantalla = info.pantalla; estado(ultimoEstado.msg, ultimoEstado.error); }
    return;
  }
  if (info.pantalla === 'datos') pintarDatosPE(p, info);
  else if (info.pantalla === 'area') pintarArea(p, info);
  else if (info.pantalla === 'mapa') pintarMapa(p, info);
  else if (info.pantalla === 'apartados') pintarApartados(p, info);
  if (ultimoEstado) { ultimoEstado.pantalla = info.pantalla; estado(ultimoEstado.msg, ultimoEstado.error); }
}

function pintarApartados(p, info) {
  $('tituloPantalla').textContent = 'Apartados del documento';
  const diff = comparar(datos.ambitos.map((a) => a.ambito), info.areas.map((x) => x.area));
  p.append(lista(diff));
  controlesPrograma(p);
  p.append(el('p', 'nota', 'Entra en cada área, añade los objetivos, completa el mapa de relaciones de cada uno y vuelve, sin que toques nada. Se para con «Detener».'));
  if (diff.faltan.length) p.append(el('p', 'nota', 'Las áreas que faltan hay que asignarlas antes en Detalle del PE.'));
  p.append(el('h2', '', 'Copiar de Séneca'));
  p.append(boton('⬇ Copiar el programa de Séneca', () => autoExportar(), true),
    el('p', 'nota', 'Lee todas las áreas y objetivos (sin datos personales) para llevarlos a la app o editarlos con la IA y volver a pegarlos.'));
  pintarExportado(p);
}

function pintarDatosPE(p, info) {
  $('tituloPantalla').textContent = 'Datos del PE: áreas';
  const diff = comparar(datos.ambitos.map((a) => a.ambito), info.asignadas);
  p.append(lista(diff));
  const posibles = diff.faltan.filter((t) => info.disponibles.some((d) => norm(d) === norm(t)));
  const exactos = info.disponibles.filter((d) => posibles.some((t) => norm(t) === norm(d)));
  if (exactos.length) {
    p.append(boton(`Pasar a asignadas ${exactos.length} área(s)`, () => ejecutar({ tipo: 'areas', textos: exactos }, 'Hecho. Revisa y pulsa Aceptar en Séneca.')));
  }
  if (diff.faltan.length > exactos.length) p.append(el('p', 'nota', 'Alguna área de la app no aparece con ese nombre en Séneca: pásala tú a mano.'));
  const n = notaSobran(diff, 'un área');
  if (n) p.append(n);
}

function elegirAmbito(info) {
  if (ambitoElegido && datos.ambitos.some((a) => a.ambito === ambitoElegido)) return ambitoElegido;
  const texto = norm(info.texto);
  const porNombre = datos.ambitos.find((a) => texto.includes(norm(a.ambito)));
  if (porNombre) return porNombre.ambito;
  // Si no, el que más objetivos comparte con la tabla de Séneca
  const sen = new Set(info.objetivos.map(norm));
  let mejor = datos.ambitos[0];
  let max = -1;
  datos.ambitos.forEach((a) => {
    const n = a.objetivos.filter((o) => sen.has(norm(o.objetivo))).length;
    if (n > max) { max = n; mejor = a; }
  });
  return mejor ? mejor.ambito : '';
}

function selector(opciones, valor, onChange) {
  const s = el('select');
  opciones.forEach(([v, t]) => { const o = el('option', '', t); o.value = v; o.selected = v === valor; s.append(o); });
  s.addEventListener('change', () => onChange(s.value));
  return s;
}

function pintarArea(p, info) {
  $('tituloPantalla').textContent = 'Propuesta de área';
  const nombre = elegirAmbito(info);
  const amb = datos.ambitos.find((a) => a.ambito === nombre);
  p.append(el('div', 'nota', 'Ámbito de la app:'), selector(datos.ambitos.map((a) => [a.ambito, a.ambito]), nombre, (v) => { ambitoElegido = v; ultimaFirma = ''; leer(); }));
  if (!amb) return;

  controlesPrograma(p);
  p.append(el('p', 'nota', 'Hace esta área entera (objetivos, mapa de relaciones de cada uno, título, organización y recursos) y sigue con las demás. No borra nada. O paso a paso:'));

  // Título, organización y recursos
  const org = amb.organizacion || {};
  const campos = [
    ['D_TITULO', 'Título', amb.programa, info.titulo],
    ['D_ORGANIZACION', 'Organización', org.organizacion, info.organizacion],
    ['D_RECURSOS', 'Recursos', org.recursos, info.recursos],
  ];
  const cambian = campos.filter(([, , app, sen]) => String(app || '').trim() && norm(app) !== norm(sen));
  p.append(el('h2', '', 'Título, organización y recursos'));
  const ul = el('ul');
  campos.forEach(([, etq, app, sen]) => {
    const vacio = !String(app || '').trim();
    const igual = vacio || norm(app) === norm(sen);
    const li = el('li', igual ? 'ok' : 'falta');
    li.append(el('span', 'etq', etq + (vacio ? ': vacío en la app' : igual ? ': igual' : ': distinto')));
    if (!igual) li.append(el('div', 'nota', 'App: ' + String(app).slice(0, 200)));
    ul.append(li);
  });
  p.append(ul);
  if (cambian.length) {
    const valores = {};
    cambian.forEach(([id, , app]) => { valores[id] = String(app).trim(); });
    p.append(boton(`Escribir lo de la app (${cambian.length})`, () => ejecutar({ tipo: 'campos', valores }, 'Escrito (fondo amarillo). Revisa y pulsa Aceptar en Séneca.')));
  }

  // Objetivos
  p.append(el('h2', '', 'Objetivos'));
  const diff = comparar(amb.objetivos.map((o) => o.objetivo), info.objetivos);
  p.append(lista(diff));
  if (diff.faltan.length) {
    p.append(boton(`Añadir ${diff.faltan.length} objetivo(s) que faltan`, async () => {
      // Séneca exige el título antes de Aplicar
      if (!info.titulo.trim()) await ejecutar({ tipo: 'campos', valores: { D_TITULO: String(amb.programa || '').trim() || amb.ambito } }, '');
      ejecutar({ tipo: 'lista', num: 'N_OBJ', td: 'TD_OBJ', aplicar: 'BOTON_APLICAR_OBJ', textos: diff.faltan },
        'Escritos. Revisa y pulsa Aplicar en Séneca.');
    }));
  }
  const n = notaSobran(diff, 'un objetivo');
  if (n) p.append(n);
  p.append(el('p', 'nota', 'Después, abre cada objetivo con «Mapa de relaciones» para sus indicadores, contenidos, actividades y competencias.'));
}

function todosLosObjetivos() {
  const out = [];
  datos.ambitos.forEach((a) => a.objetivos.forEach((o, i) => out.push({ clave: a.ambito + '|' + i, etiqueta: `${a.ambito} · ${i + 1}. ${o.objetivo.slice(0, 80)}`, obj: o })));
  return out;
}

function pintarMapa(p, info) {
  $('tituloPantalla').textContent = 'Mapa de relaciones';
  const todos = todosLosObjetivos();
  const delSeneca = norm(sinNumero(info.objetivo));
  let actual = todos.find((x) => x.clave === objetivoElegido) || todos.find((x) => norm(x.obj.objetivo) === delSeneca);
  if (!info.objetivo) { p.append(boton('▶ Rellenar todos los objetivos', () => autoMapa())); return; }
  if (!todos.find((x) => x.clave === objetivoElegido) && !actual) {
    p.append(el('p', 'nota', 'El objetivo de Séneca no coincide con ninguno de la app. Elige cuál es:'));
  }
  p.append(boton('▶ Rellenar todos los objetivos', () => autoMapa()),
    casilla('Corregir con «Detalle» los textos que han cambiado', corregirTextos, (v) => { corregirTextos = v; }),
    casilla('Borrar también lo que no está en la app', borrarSobrantes, (v) => { borrarSobrantes = v; }),
    el('p', 'nota', 'Recorre cada objetivo del desplegable y aplica los indicadores, contenidos, actividades y competencias que faltan. O este objetivo paso a paso:'));
  p.append(el('div', 'nota', 'Objetivo de la app:'), selector([['', '—']].concat(todos.map((x) => [x.clave, x.etiqueta])), actual ? actual.clave : '', (v) => { objetivoElegido = v; ultimaFirma = ''; leer(); }));
  if (!actual) return;
  const o = actual.obj;

  const secciones = [
    ['Indicadores', o.indicadores, info.indicadores, { num: 'N_IND', td: 'TD_IND', aplicar: 'BOTON_APLICAR_IND', pestanna: 'Indicadores evaluación' }, 'un indicador'],
    ['Contenidos', o.contenidos, info.contenidos, { num: 'N_CONT', td: 'TD_CONT', aplicar: 'BOTON_APLICAR_CONT', pestanna: 'Contenidos' }, 'un contenido'],
    ['Actividades y tareas', o.actividades, info.actividades, { num: 'N_ACT', td: 'TD_ACT', aplicar: 'BOTON_APLICAR_ACT', pestanna: 'Actividades y Tareas' }, 'una actividad'],
  ];
  secciones.forEach(([titulo, app, sen, cfg, que]) => {
    p.append(el('h2', '', titulo));
    const diff = comparar(app || [], sen);
    p.append(lista(diff));
    if (diff.faltan.length) {
      p.append(boton(`Añadir ${diff.faltan.length} que faltan`, () => ejecutar(
        Object.assign({ tipo: 'lista', textos: diff.faltan }, cfg),
        `Escritos en «${cfg.pestanna}». Revisa y pulsa Aplicar en Séneca.`)));
    }
    const n = notaSobran(diff, que);
    if (n) p.append(n);
  });

  p.append(el('h2', '', 'Competencias'));
  const diffC = comparar(o.competencias || [], info.competencias);
  p.append(lista(diffC));
  const siguiente = diffC.faltan.find((c) => info.compDisponibles.some((d) => norm(d) === norm(c)));
  if (siguiente) {
    const exacto = info.compDisponibles.find((d) => norm(d) === norm(siguiente));
    p.append(boton(`Seleccionar «${exacto}»`, () => ejecutar(
      { tipo: 'competencia', texto: exacto, pestanna: 'Contribución competencias' },
      'Seleccionada. Pulsa Aplicar en Séneca y vuelve aquí para la siguiente.')));
  }
  if (diffC.faltan.length && !siguiente) p.append(el('p', 'nota', 'Las competencias que faltan no aparecen con ese nombre en la lista de Séneca.'));
  const n = notaSobran(diffC, 'una competencia');
  if (n) p.append(n);
}

// ─── Arranque ───
$('leer').addEventListener('click', () => { ultimaFirma = ''; leer(); });
chrome.tabs.onActivated.addListener(() => leer());
chrome.tabs.onUpdated.addListener((id, cambio) => { if (cambio.status === 'complete') leer(); });
setInterval(() => { if (document.visibilityState === 'visible') leer(); }, 3000);

chrome.storage.local.get(['datos', 'exportado'], (d) => {
  if (d.datos) { datos = d.datos; pintarResumen(); }
  if (d.exportado) exportado = d.exportado;
  leer();
});
