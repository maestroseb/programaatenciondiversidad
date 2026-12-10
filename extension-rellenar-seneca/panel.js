// Panel lateral con dos sentidos, que se eligen arriba:
// · App → Séneca: compara la pantalla de Séneca con los datos copiados en la app y escribe lo que falta.
// · Séneca → App: lee el programa o la evaluación de Séneca (sin guardar nada) y lo copia para la app.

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
  // Al repintar el mismo mensaje se conserva lo demás (pantalla, si se acaba de copiar)
  ultimoEstado = ultimoEstado && ultimoEstado.msg === msg && ultimoEstado.error === error ? ultimoEstado : { msg, error };
  let e = $('estado');
  if (!e) { e = el('div'); e.id = 'estado'; e.setAttribute('role', 'status'); $('pantalla').prepend(e); }
  e.textContent = msg;
  e.hidden = !msg;
  e.className = error === 'atencion' ? 'atencion' : error ? 'error' : '';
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
  quitarResultado();
  peElegido = null;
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
  // Un único botón principal: «Pegar» lo es solo mientras no hay datos
  $('pegar').className = datos ? 'mini' : 'pri';
  $('verPegado').className = datos ? 'mini' : 'sec';
  $('limpiarDatos').className = 'mini';
  $('pegar').textContent = datos ? 'Pegar otros datos' : 'Pegar datos copiados';
  $('pistaDatos').hidden = !!datos;
  if (!datos) {
    r.className = 'resumen vacio';
    r.textContent = 'Todavía no hay datos pegados.';
    return;
  }
  const nObj = datos.ambitos.reduce((n, a) => n + a.objetivos.length, 0);
  r.className = 'resumen';
  const conEval = ['1T', '2T', '3T'].filter((t) => datos.ambitos.some((a) => a.objetivos.some((o) => (o.valoracion && o.valoracion[t]) || (o.evaluacion || []).some((e) => e[t]))));
  r.textContent = `${datos.alumno || 'Alumno/a'}${datos.curso ? ' · ' + datos.curso : ''} — ${datos.ambitos.length} ámbitos, ${nObj} objetivos`
    + (conEval.length ? ` · evaluación ${conEval.join(', ')}` : '') + (datos.soloEvaluacion ? ' (solo evaluación)' : '');
  const fechas = TRIMESTRES.filter((t) => fechaCurso(t)).map((t) => `${t} ${fechaCurso(t)}`);
  if (fechas.length) r.textContent += ` · fechas del curso: ${fechas.join(', ')}`;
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
  r.className = 'resumen error';
  r.textContent = err + (datos ? ' Se mantienen los datos anteriores: ' + r.textContent : '');
}
$('limpiarDatos').addEventListener('click', () => {
  datos = null;
  quitarResultado();
  peElegido = null;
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
    const fecha = g('F_VALORACION');
    return { pantalla: 'valoracion', tipo: tipo.value, tipoBloqueado: !!tipo.disabled, fecha: fecha.value, fechaBloqueada: !!(fecha.disabled || fecha.readOnly), objetivos };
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
  // Lista de PE: «PROGRAMA ESPECIFICO (PE)», una fila por PE (curso de creación) y el nombre del alumno
  // en una celda con rowspan sobre sus filas. Séneca pagina ocultando filas (hidden) y deja todas en la tabla.
  const tablaPE = [...document.querySelectorAll('table')].find((t) => t.tHead && /Curso de creaci[oó]n PE/i.test(t.tHead.textContent));
  if (tablaPE && titulos.some((t) => /PROGRAMA ESPEC[IÍ]FICO \(PE\)/i.test(t))) {
    const limpio = (s) => String(s || '').replace(/\s+/g, ' ').trim();
    const celda = (tr, c) => { const td = tr.querySelector('td.snc-col-' + c); return td ? limpio(td.textContent) : ''; };
    const filas = [];
    let nombre = '';
    tablaPE.querySelectorAll('tbody tr').forEach((tr) => {
      // Columna «Nombre»: con varios PE es una celda agrupada (rowspan, sin onclick); con un solo PE
      // la celda es normal y también lleva onclick, así que no se descarta por eso.
      const tdNombre = [...tr.cells].find((td) => td.classList.contains('filaAgrupada') || td.classList.contains('snc-col-0'));
      // El NIE no sale de la página
      if (tdNombre) nombre = limpio(tdNombre.textContent).replace(/\s*-?\s*NIE\s*:.*$/i, '').trim();
      const td = tr.querySelector('td[onclick*="showOpciones("]');
      const m = td && td.getAttribute('onclick').match(/showOpciones\((\d+)\)/);
      if (!m) return;
      filas.push({
        fila: m[1], nombre, creacion: celda(tr, 1), curso: celda(tr, 2), unidad: celda(tr, 3), estado: celda(tr, 4), vigente: celda(tr, 8),
        visible: !tr.hidden && tr.getClientRects().length > 0,
      });
    });
    const nums = [...document.querySelectorAll('a[href*="mostrarPagina("]')].map((a) => +((a.getAttribute('href').match(/mostrarPagina\((\d+)\)/) || [])[1] || 0));
    const activa = document.querySelector('.pagination .page-item.active a[data-numpag], .pagination .active [data-numpag]');
    const anno = g('C_ANNO');
    const op = anno && anno.options ? anno.options[anno.selectedIndex] : null;
    return {
      pantalla: 'listaPE', filas,
      anno: op ? limpio(op.title || op.text) : '',
      pagina: activa ? +activa.getAttribute('data-numpag') : 1,
      paginas: Math.max(1, ...nums),
    };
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
      if (item && op.activa) {
        // Las opciones no disponibles salen en gris (o marcadas como deshabilitadas): no se pulsan
        const txt = item.querySelector('[id^="menuItemText"]') || item;
        const c = (getComputedStyle(txt).color.match(/\d+/g) || []).map(Number);
        const gris = c.length >= 3 && c[0] === c[1] && c[1] === c[2] && c[0] >= 100 && c[0] <= 200;
        if (gris || item.classList.contains('disabled') || item.getAttribute('aria-disabled') === 'true') {
          const cerrarMenu = [...document.querySelectorAll('.firstContextmenuItem')].find((x) => visible(x));
          if (cerrarMenu) cerrarMenu.click();
          return { error: 'En Séneca, «' + op.opcion + '» está deshabilitada para ese PE.' };
        }
      }
      if (item) { item.click(); return { ok: true }; }
    }
    return { error: 'No aparece la opción «' + op.opcion + '» en el menú' };
  }
  if (op.tipo === 'pagina') {
    // Paginación de las listas de Séneca (Paginacion.mostrarPagina(n))
    if (window.Paginacion && typeof window.Paginacion.mostrarPagina === 'function') {
      setTimeout(() => window.Paginacion.mostrarPagina(op.n), 0);
      return { ok: true };
    }
    const a = [...document.querySelectorAll('a[href*="mostrarPagina("]')].find((x) => x.getAttribute('href').includes('mostrarPagina(' + op.n + ')'));
    if (!a) return { error: 'No encuentro la página ' + op.n + ' de la lista' };
    a.click();
    return { ok: true };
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

const alumnoDatos = () => (datos && datos.alumno ? String(datos.alumno) : '');
const notaCopia = () => (copiaPendiente ? 'Falta pasarlo al portapapeles: pulsa «Copiar al portapapeles».' : 'Ya está en el portapapeles: pégalo en la app (paso 2).');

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
      const prioridad = { valoracion: 4, mapa: 4, area: 3, datos: 2, apartados: 1, valoraciones: 1, listaPE: 0.5 };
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
  quitarResultado();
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

// Cada traspaso devuelve su resumen ({ que, alumno, trimestre, cifras, nota }) para el bloque de resultado.
// Un error con .aviso no es un fallo: la maestra tiene que elegir algo en el panel.
async function automatico(pasos) {
  ocupado = true;
  cancelar = false;
  quitarResultado();
  let paso = '';
  pintarProgreso('Empezando…');
  try {
    const r = await pasos((msg) => { paso = msg; pintarProgreso(msg); });
    if (r) resultado = Object.assign({ ok: true, cuando: new Date() }, r);
  } catch (e) {
    ocupado = false;
    ultimaFirma = '';
    const detenido = e.message === 'Detenido';
    if (e.aviso) ultimoEstado = { msg: e.message, error: 'atencion' };
    else {
      resultado = { ok: false, detenido, paso, motivo: detenido ? 'Lo has detenido tú.' : e.message, cuando: new Date() };
      ultimoEstado = null;
    }
    await leer();
    if (!e.aviso) estado((detenido ? 'Detenido. ' : 'Parado: ') + e.message.replace('Detenido', '') + ' Lo ya aplicado está guardado; puedes volver a pulsar el botón para seguir.', !detenido);
    pintarResultado();
    return;
  }
  ocupado = false;
  ultimaFirma = '';
  await leer();
  pintarResultado();
}

// ─── Resultado del último traspaso: check verde (o bloque rojo) arriba del panel ───
let resultado = null;
const fechaHora = (d) => d.toLocaleDateString('es-ES') + ', ' + d.toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' });

// Con el bloque de resultado arriba, el mensaje del paso 2 es solo el detalle (y en un error, lo repetiría)
function ajustarEstado() {
  const e = $('estado');
  if (!e || !resultado) return;
  e.classList.remove('error', 'atencion');
  e.classList.add('detalle');
  if (!resultado.ok) e.hidden = true;
}

function quitarResultado() {
  resultado = null;
  pintarResultado();
}

function pintarResultado() {
  const caja = $('resultado');
  caja.replaceChildren();
  caja.hidden = !resultado;
  if (!resultado) {
    // Al cerrarlo vuelve a verse el mensaje completo
    if (ultimoEstado && $('estado')) estado(ultimoEstado.msg, ultimoEstado.error);
    return;
  }
  const r = resultado;
  caja.className = 'resultado ' + (r.ok ? 'exito' : 'fallo');
  // Éxito: se anuncia sin interrumpir; error: alerta
  caja.setAttribute('role', r.ok ? 'status' : 'alert');
  const circulo = el('div', 'circulo', r.ok ? '✓' : '!');
  circulo.setAttribute('aria-hidden', 'true');
  const cuerpo = el('div', 'cuerpo');
  cuerpo.append(el('h2', '', r.ok ? 'Traspaso completado' : r.detenido ? 'Traspaso detenido' : 'Traspaso no completado'));
  const dl = el('dl');
  const linea = (k, v) => { if (v) dl.append(el('dt', '', k), el('dd', '', v)); };
  if (r.ok) {
    linea('Qué', r.que);
    linea('Alumno/a', r.alumno);
    linea('Trimestre', r.trimestre);
    linea('Fecha', r.fecha);
    linea('Datos', r.cifras);
  } else {
    linea('Paró en', r.paso || 'al empezar');
    linea('Motivo', r.motivo);
  }
  linea('Cuándo', fechaHora(r.cuando));
  cuerpo.append(dl);
  if (r.nota) cuerpo.append(el('p', 'nota', r.nota));
  if (!r.ok && !r.detenido) cuerpo.append(el('p', 'nota', 'Lo ya guardado se queda en Séneca. Corrige lo que se indica y vuelve a pulsar el botón.'));
  const x = el('button', 'cerrar', '×');
  x.type = 'button';
  x.title = 'Cerrar';
  x.setAttribute('aria-label', 'Cerrar el aviso');
  x.addEventListener('click', quitarResultado);
  caja.append(circulo, cuerpo, x);
  ajustarEstado();
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

function pintarProgreso(msg) {
  const p = $('pantalla');
  habilitarSentido(false);
  const pr = el('p', 'progreso', '⏳ ' + msg);
  pr.setAttribute('role', 'status');
  p.replaceChildren(pr, boton('■ Detener', () => { cancelar = true; }, true));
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
    const r = await hacerMapa(avance, borrarSobrantes);
    ultimoEstado = { msg: 'Listo: ' + r + (borrarSobrantes ? '' : ' Lo que sobre, bórralo tú.') };
    return { que: 'Mapa de relaciones: App → Séneca', alumno: alumnoDatos(), cifras: r };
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
    const nObj = datos.ambitos.filter((a) => hechos.has(a.ambito)).reduce((n, a) => n + a.objetivos.length, 0);
    return {
      que: 'Programa completo: App → Séneca', alumno: alumnoDatos(), cifras: `${hechos.size} área(s), ${nObj} objetivo(s)`,
      nota: sinArea.length ? `No están en Séneca: ${sinArea.join(', ')}.` : '',
    };
  });
}

// Abre una pantalla desde un menú de fila; si Séneca no cambia de pantalla, lo reintenta (hasta 3 veces)
async function abrirDesdeMenu(fila, opcion, pantalla, que, activa) {
  const origen = (await leerAhora(lectura.tabId)).info;
  for (let intento = 1; ; intento++) {
    await accionAuto({ tipo: 'menu', fila, opcion, activa: !!activa });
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
      ? { msg: `✓ Programa copiado: ${resumen}.`, copiado: true }
      : { msg: `Leído de Séneca (${resumen}), pero el navegador no ha dejado copiarlo solo: pulsa «Copiar al portapapeles».`, error: true, copiado: true };
    return { que: 'Programa: Séneca → App', cifras: resumen, nota: notaCopia() };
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
      ultimoEstado = { msg: '✓ Copiado en el portapapeles.', copiado: true };
      ultimaFirma = '';
      leer();
    } catch (e) { estado('No se pudo copiar: ' + e.message, true); }
  }));
}

let borrarSobrantes = false;

function casilla(texto, valor, onChange) {
  const lbl = el('label', 'nota');
  const chk = el('input');
  chk.type = 'checkbox';
  chk.checked = valor;
  chk.addEventListener('change', () => onChange(chk.checked));
  lbl.append(chk, document.createTextNode(' ' + texto));
  return lbl;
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

// Fecha del curso para el trimestre T (la misma para todos los alumnos) si la trae la app en «fechasValoracion»
function fechaCurso(T) {
  const d = leerFecha(datos && datos.fechasValoracion && typeof datos.fechasValoracion === 'object' ? datos.fechasValoracion[T] : '');
  return d ? fechaSeneca(d) : null;
}

// ¿La fecha f deja la valoración del trimestre n (1, 2 o 3) en su sitio? Debe ir estrictamente después de la
// anterior y antes de la siguiente (a igual fecha el orden dependería de la tabla). Devuelve el problema o ''.
function rompeOrden(ord, n, f) {
  const t = leerFecha(f).getTime();
  const prev = ord[n - 2];
  const next = ord[n];
  if (prev && prev.t >= t) return `la del ${prev.trimestre} es del ${prev.fecha}`;
  if (next && next.t <= t) return `la del ${next.trimestre} es del ${next.fecha}`;
  return '';
}

// Qué hará «Volcar» en el trimestre T: editar la que hay, crear una nueva o parar.
// Con fecha del curso (fija): la nueva se crea con ella y la existente se cambia a ella, salvo que rompa el orden.
function planLista(filas, T, fija = fechaCurso(T)) {
  const ord = valoracionesOrdenadas(filas);
  const n = TRIMESTRES.indexOf(T) + 1;
  const desorden = (problema) => ({ accion: 'desorden', ord, fija, motivo: `La fecha del ${T} que trae la app (${fija}) desordenaría las valoraciones: ${problema}. Cámbiala en la app (Ajustes → Fechas de evaluación) o corrige las fechas en Séneca.` });
  if (ord.length >= n) {
    const fila = ord[n - 1];
    if (!fija || leerFecha(fija).getTime() === fila.t) return { accion: 'editar', fila, ord, fija };
    const problema = rompeOrden(ord, n, fija);
    return problema ? desorden(problema) : { accion: 'editar', fila, ord, fija, fechaNueva: fija };
  }
  if (ord.length === n - 1 && fija) {
    const problema = rompeOrden(ord, n, fija);
    return problema ? desorden(problema) : { accion: 'crear', tipo: TIPO_TRIM[T], fecha: fija, ord, fija };
  }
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
    avance(cabecera.tipo ? `${T}: tipo ${NOMBRE_TIPO[cabecera.tipo]} y fecha ${cabecera.fecha}…` : `${T}: fecha ${cabecera.fecha}…`);
    await accionAuto({ tipo: 'valoracion', cabecera });
    info = await esperar((i) => i.pantalla === 'valoracion' && (!cabecera.tipo || i.tipo === cabecera.tipo) && i.objetivos.length > 0, 'los objetivos de la valoración');
    const puesta = leerFecha(info.fecha);
    if (cabecera.fecha && (!puesta || puesta.getTime() !== leerFecha(cabecera.fecha).getTime())) {
      throw new Error(`Séneca no ha aceptado la fecha ${cabecera.fecha} (se ve «${info.fecha || 'vacía'}»). No se ha guardado nada.`);
    }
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
  automatico(async (avance) => resumenVolcado(T, await volcarEvaluacion(T, avance)));
}

function resumenVolcado(T, { plan, como, fecha, nota }, alumno) {
  ultimoEstado = { msg: `✓ Evaluación del ${T} guardada en Séneca (${como}): ` + informeValoracion(plan) + (nota ? ' ' + nota : '') };
  const sinPareja = plan.noEnSeneca.length || plan.noEnApp.length ? 'Hay elementos sin pareja: mira el detalle debajo.' : '';
  return {
    que: 'Evaluación: App → Séneca', alumno: alumno || alumnoDatos(), trimestre: `${T} (${como})`, fecha,
    cifras: `${plan.nObj} objetivo(s) y ${plan.nInd} indicador(es) valorados · ${plan.cambios} cambio(s)`,
    nota: [nota, sinPareja].filter(Boolean).join(' '),
  };
}

// Vuelca el trimestre T desde la lista de valoraciones o desde una valoración abierta; devuelve el plan aplicado
async function volcarEvaluacion(T, avance) {
  let info = (await leerAhora(lectura.tabId)).info;
  let cabecera = null;
  let minimo = 1;
  let como = '';
  let fecha = '';
  let nota = '';
  const delCurso = (f, fija) => (fija && f === fija ? `${f} (la del curso)` : f);
  if (info && info.pantalla === 'valoraciones') {
    const plan = planLista(info.filas, T);
    if (plan.accion === 'falta') throw new Error(`Falta la valoración del ${plan.falta} en Séneca: vuelca antes ese trimestre (no se crea la del ${T} para no desordenarlas).`);
    if (plan.accion === 'desorden') throw new Error(plan.motivo + ' No se ha escrito nada.');
    minimo = TRIMESTRES.indexOf(T) + 1;
    if (plan.accion === 'editar') {
      avance(`${T}: abriendo la valoración del ${plan.fila.fecha}…`);
      const abierta = await abrirDesdeMenu(`showOpciones(${plan.fila.fila})`, 'Editar', 'valoracion', 'abrir la valoración con Editar');
      como = `editada la del ${plan.fila.fecha}`;
      fecha = delCurso(plan.fila.fecha, plan.fija);
      if (plan.fechaNueva) {
        if (abierta && !abierta.fechaBloqueada) {
          cabecera = { fecha: plan.fechaNueva };
          como += `, con la fecha cambiada al ${plan.fechaNueva}`;
          fecha = delCurso(plan.fechaNueva, plan.fija);
        } else nota = `Séneca no deja cambiar la fecha de esta valoración: sigue con la del ${plan.fila.fecha} (la del curso es ${plan.fechaNueva}).`;
      }
    } else {
      avance(`${T}: creando una valoración nueva…`);
      await accionAuto({ tipo: 'boton', funcion: 'nuevo' });
      await esperar((i) => i.pantalla === 'valoracion', 'abrir una valoración nueva');
      cabecera = { tipo: plan.tipo, fecha: plan.fecha };
      como = `nueva, ${NOMBRE_TIPO[plan.tipo]} con fecha ${plan.fecha}` + (plan.fechaCambiada ? ' (la anterior es de hoy o posterior, y la nueva tiene que ir detrás)' : '');
      fecha = delCurso(plan.fecha, plan.fija);
    }
  } else if (info && info.pantalla === 'valoracion') {
    // Desde el detalle abierto: si es nueva, se elige el tipo del trimestre y la fecha del curso (o la que traiga)
    if (!info.tipoBloqueado && (!info.tipo || info.tipo === '-1')) {
      const fija = fechaCurso(T);
      cabecera = { tipo: TIPO_TRIM[T], fecha: fija || info.fecha || fechaSeneca(new Date()) };
      como = `nueva, ${NOMBRE_TIPO[cabecera.tipo]}`;
      fecha = delCurso(cabecera.fecha, fija);
    } else {
      como = 'la abierta';
      fecha = info.fecha;
    }
  } else throw new Error('Empieza desde la lista de valoraciones o desde una valoración abierta.');
  const plan = await rellenarYAceptar(T, avance, cabecera, minimo);
  return { plan, como, fecha, nota };
}

// Copiar de Séneca la valoración del trimestre T: Editar → leer → Volver (sin guardar)
function autoCopiarEvaluacion(T) {
  automatico(async (avance) => copiarEvaluacion(T, avance));
}

// Desde la lista de valoraciones: abre la del trimestre T, la lee, vuelve sin guardar y la copia
async function copiarEvaluacion(T, avance, alumno) {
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
  const nInd = leida.objetivos.reduce((n, o) => n + o.indicadores.length, 0);
  return { que: 'Evaluación: Séneca → App', alumno, trimestre: `${T} (valoración del ${fila.fecha})`, cifras: `${leida.objetivos.length} objetivo(s) y ${nInd} indicador(es)`, nota: notaCopia() };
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
    ? { msg: `✓ Copiada la ${resumen}.`, copiado: true }
    : { msg: `Leída la ${resumen}, pero el navegador no ha dejado copiarla sola: pulsa «Copiar al portapapeles».`, error: true, copiado: true };
}

// Copia la valoración que está abierta ahora mismo (sin navegar ni guardar)
async function copiarValoracionAbierta(T) {
  const { info } = await leerAhora(lectura.tabId);
  if (!info || info.pantalla !== 'valoracion') { estado('Abre en Séneca una valoración con «Editar».', true); return; }
  quitarResultado();
  const resumen = await guardarEvaluacionCopiada(info, T, info.fecha || '');
  ultimoEstado = await avisoCopiaEvaluacion(resumen);
  const nInd = info.objetivos.reduce((n, o) => n + o.indicadores.length, 0);
  resultado = { ok: true, cuando: new Date(), que: 'Evaluación: Séneca → App', trimestre: `${T}${info.fecha ? ` (valoración del ${info.fecha})` : ''}`, cifras: `${info.objetivos.length} objetivo(s) y ${nInd} indicador(es)`, nota: notaCopia() };
  ultimaFirma = '';
  await leer();
  pintarResultado();
}

// ─── Lista de PE: localizar al alumno de los datos y abrir su «Valoración continua/final» ───
// Los nombres de Séneca («Apellidos, Nombre») solo se usan en memoria para emparejar; no se guardan.
const MAX_PAGINAS = 15;
let peElegido = null; // { fila, nombre, creacion, curso, unidad, estado } si la maestra ha elegido entre varios
let alumnoElegido = ''; // Séneca → App sin datos pegados: alumno elegido en la lista

const palabras = (s) => norm(String(s || '').replace(/\s*-?\s*NIE\s*:.*$/i, '')).split(/[^a-z0-9]+/).filter(Boolean);

// 2: mismas palabras en cualquier orden; 1: todas las de la app están en Séneca (le faltan apellidos); 0: no
function coincideNombre(app, sen) {
  const A = new Set(palabras(app));
  const B = new Set(palabras(sen));
  if (!A.size || !B.size || ![...A].every((w) => B.has(w))) return 0;
  return A.size === B.size ? 2 : A.size >= 2 ? 1 : 0;
}
const annoDe = (s) => +((String(s || '').match(/(\d{4})/) || [])[1] || 0);
function cursoActual(info) {
  if (info && annoDe(info.anno)) return info.anno;
  const d = new Date();
  const y = d.getMonth() >= 8 ? d.getFullYear() : d.getFullYear() - 1;
  return `${y}-${y + 1}`;
}
const mismaFila = (a, b) => a.fila === b.fila && a.nombre === b.nombre && a.creacion === b.creacion && a.curso === b.curso && a.unidad === b.unidad && a.estado === b.estado;

// Busca el PE del alumno en las filas de la lista: el del curso actual o, si no hay, el más reciente de cada alumno
function buscarPE(info, nombre) {
  if (peElegido) {
    const f = info.filas.find((x) => mismaFila(x, peElegido));
    if (f) return { estado: 'uno', fila: f, elegido: true, actual: cursoActual(info) };
  }
  const exactas = info.filas.filter((f) => coincideNombre(nombre, f.nombre) === 2);
  const filas = exactas.length ? exactas : info.filas.filter((f) => coincideNombre(nombre, f.nombre) === 1);
  const actual = cursoActual(info);
  if (!filas.length) return { estado: 'no', actual };
  let reciente = false;
  let elegibles = [];
  [...new Set(filas.map((f) => f.nombre))].forEach((n) => {
    const suyas = filas.filter((f) => f.nombre === n);
    let est = suyas.filter((f) => annoDe(f.creacion) === annoDe(actual));
    if (!est.length) {
      const max = Math.max(...suyas.map((f) => annoDe(f.creacion)));
      est = suyas.filter((f) => annoDe(f.creacion) === max);
      reciente = true;
    }
    elegibles = elegibles.concat(est);
  });
  // Si hay varios, la unidad de los datos de la app puede deshacer el empate
  if (elegibles.length > 1 && datos && datos.unidad) {
    const u = elegibles.filter((f) => norm(f.unidad) === norm(datos.unidad));
    if (u.length === 1) elegibles = u;
  }
  if (elegibles.length === 1) return { estado: 'uno', fila: elegibles[0], reciente, parcial: !exactas.length, actual };
  return { estado: 'varios', opciones: elegibles, actual };
}

// Alumno que se busca: el de los datos pegados o, si no los hay (Séneca → App), el elegido en la lista
function alumnoBuscado() {
  if (sentido === 'seneca' && alumnoElegido) return alumnoElegido;
  return alumnoDatos() || alumnoElegido;
}

// ¿Acaba la página con filas de ese alumno? (su PE más nuevo puede seguir en la página siguiente)
function alumnoAlFinal(info, nombre) {
  const vis = info.filas.filter((f) => f.visible);
  return vis.length > 0 && coincideNombre(nombre, vis[vis.length - 1].nombre) > 0;
}

// Pasa páginas de la lista hasta ver la fila del PE del alumno; para si hay que elegir entre varios.
// Junta las filas de todas las páginas vistas: el grupo de un alumno puede quedar partido entre dos.
async function localizarPE(nombre, avance) {
  let info = (await leerAhora(lectura.tabId)).info;
  if (!info || info.pantalla !== 'listaPE') throw new Error('Empieza desde la lista de PE («PROGRAMA ESPECIFICO (PE)»).');
  const total = info.paginas;
  const vistas = new Set();
  const filas = [];
  const juntar = (i) => i.filas.forEach((f) => {
    const x = filas.find((y) => mismaFila(y, f));
    if (!x) filas.push(Object.assign({}, f, { pag: f.visible ? i.pagina : 0 }));
    else if (f.visible) x.pag = i.pagina;
  });
  const irA = async (n, que) => {
    avance(que);
    await accionAuto({ tipo: 'pagina', n });
    return esperar((i) => i.pantalla === 'listaPE' && i.pagina === n, `ver la página ${n} de la lista de PE`, 15000);
  };
  let r = null;
  for (let vuelta = 0; vuelta < MAX_PAGINAS; vuelta++) {
    vistas.add(info.pagina);
    juntar(info);
    r = buscarPE(Object.assign({}, info, { filas }), nombre);
    if (r.estado === 'varios') {
      const e = new Error(`Hay ${r.opciones.length} PE que pueden ser de «${nombre}»: elige cuál en la lista de abajo y vuelve a pulsar.`);
      e.aviso = true;
      throw e;
    }
    const orden = [];
    for (let n = info.pagina + 1; n <= total; n++) orden.push(n);
    for (let n = 1; n < info.pagina; n++) orden.push(n);
    const sig = orden.find((n) => !vistas.has(n));
    // Seguir buscando si no está, si su fila es de una página sin ver o si su PE más nuevo puede estar en la siguiente
    const seguir = r.estado === 'no' || !r.fila.pag || (r.reciente && !r.elegido && sig === info.pagina + 1 && alumnoAlFinal(info, nombre));
    if (!seguir || !sig) break;
    info = await irA(sig, `Buscando a ${nombre}: página ${sig} de ${total}…`);
  }
  if (!r || r.estado !== 'uno' || !r.fila.pag) {
    throw new Error(`No encuentro a «${nombre}» en la lista de PE (revisadas ${vistas.size} página(s)). Comprueba en Séneca los filtros (año académico, curso, unidad) y pulsa Refrescar.`);
  }
  if (r.fila.pag !== info.pagina) info = await irA(r.fila.pag, `Volviendo a la página ${r.fila.pag}, donde está su PE…`);
  const fila = info.filas.find((f) => f.visible && mismaFila(f, r.fila));
  if (!fila) throw new Error('La fila de su PE ya no está en la lista de Séneca.');
  return { info, r: Object.assign({}, r, { fila }) };
}

async function abrirValoracionesPE(nombre, avance) {
  const { r } = await localizarPE(nombre, avance);
  avance(`${nombre} (${r.fila.creacion}): abriendo «Valoración continua/final»…`);
  await abrirDesdeMenu(`showOpciones(${r.fila.fila})`, 'Valoración continua/final', 'valoraciones', 'abrir «Valoración continua/final» del PE', true);
  return r.fila;
}

function autoAbrirPE(nombre) {
  automatico(async (avance) => {
    const f = await abrirValoracionesPE(nombre, avance);
    ultimoEstado = { msg: `Abierta la «Valoración continua/final» de ${nombre} (PE ${f.creacion}).` };
  });
}

function autoAbrirYVolcar(nombre, T) {
  automatico(async (avance) => {
    await abrirValoracionesPE(nombre, avance);
    return resumenVolcado(T, await volcarEvaluacion(T, avance), nombre);
  });
}

function autoAbrirYCopiar(nombre, T) {
  automatico(async (avance) => {
    await abrirValoracionesPE(nombre, avance);
    return copiarEvaluacion(T, avance, nombre);
  });
}

// Tarjeta del alumno en la lista de PE; devuelve si se puede pulsar el botón principal
function tarjetaAlumno(p, info, nombre) {
  const r = buscarPE(info, nombre);
  if (r.estado === 'varios') {
    aviso(p, `Hay ${r.opciones.length} PE que pueden ser de «${nombre}». Elige cuál:`, true);
    const ul = el('ul', 'opciones-pe');
    r.opciones.forEach((f) => {
      const li = el('li');
      const b = el('button', 'opcion-pe');
      b.type = 'button';
      b.append(el('b', '', f.nombre), el('span', '', ` · PE ${f.creacion} · ${f.curso} · ${f.unidad} · ${f.estado}`));
      b.addEventListener('click', () => { peElegido = { fila: f.fila, nombre: f.nombre, creacion: f.creacion, curso: f.curso, unidad: f.unidad, estado: f.estado }; ultimaFirma = ''; leer(); });
      li.append(b);
      ul.append(li);
    });
    p.append(ul);
    return false;
  }
  const t = el('div', 'tarjeta-alumno' + (r.estado === 'uno' ? ' encontrado' : ''));
  t.append(el('div', 'etiqueta', 'Alumno/a'));
  if (r.estado === 'uno') {
    const f = r.fila;
    t.append(el('p', 'nombre', `${nombre} (${f.curso}${f.unidad ? ' · ' + f.unidad : ''})`));
    t.append(el('p', 'estado-pe', `✓ Encontrado en Séneca: PE ${f.creacion} · ${f.estado}` + (f.visible ? '' : ' · en otra página de la lista')));
    if (r.reciente && !r.elegido) {
      t.append(el('p', 'nota', info.pagina < info.paginas && alumnoAlFinal(info, nombre)
        ? `Aquí no se ve su PE de ${r.actual}; puede estar en la página siguiente: al pulsar, se comprueba (si no, se usará el de ${f.creacion}).`
        : `⚠ No tiene PE de ${r.actual}: se usará el más reciente (${f.creacion}).`));
    }
    if (r.parcial && !r.elegido) t.append(el('p', 'nota', `⚠ En Séneca se llama «${f.nombre}»: el nombre coincide solo en parte, comprueba que es el mismo alumno.`));
    if (r.elegido) {
      const otro = el('button', 'mini', 'Elegir otro');
      otro.type = 'button';
      otro.addEventListener('click', () => { peElegido = null; ultimaFirma = ''; leer(); });
      t.append(otro);
    }
    p.append(t);
    return true;
  }
  t.append(el('p', 'nombre', nombre));
  if (info.paginas > 1) {
    t.append(el('p', 'nota', `No está en esta página de la lista (${info.pagina} de ${info.paginas}). Al pulsar, lo buscará en las demás.`));
    p.append(t);
    return true;
  }
  p.append(t);
  aviso(p, `⚠ No encuentro a «${nombre}» en la lista de PE. Revisa los filtros de Séneca (año académico, curso, unidad) y pulsa Refrescar.`, true);
  return false;
}

// Selector de alumno con los nombres de la lista (para Séneca → App sin datos, o si los datos no traen alumno)
function selectorAlumno(p, info, valor) {
  const nombres = [...new Set(info.filas.map((f) => f.nombre).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'es'));
  p.append(el('div', 'etiqueta', 'Alumno/a de la lista'));
  p.append(selector([['', '— Elige —']].concat(nombres.map((n) => [n, n])), nombres.includes(valor) ? valor : '', (v) => { alumnoElegido = v; peElegido = null; ultimaFirma = ''; leer(); }, 'Alumno/a de la lista'));
  if (info.paginas > 1) p.append(el('p', 'nota', `Salen los de las páginas cargadas de Séneca (${info.paginas} en total). Si no está, pasa de página en Séneca.`));
}

// App → Séneca en la lista de PE
function pintarListaPE(p, info) {
  if (!datos) {
    aviso(p, 'Pega primero los datos de la app (paso 1): traen el alumno y su evaluación, y el panel abrirá su PE solo.');
    botonCambiar(p, 'seneca', '¿Quieres llevar la evaluación de Séneca a la app?');
    return;
  }
  selectorTrimestre(p, 'Trimestre que vuelcas');
  const T = trimEval;
  const nombre = alumnoBuscado();
  if (!alumnoDatos()) selectorAlumno(p, info, alumnoElegido);
  if (!nombre) return;
  if (!tarjetaAlumno(p, info, nombre)) return;
  if (hayEvaluacion(T)) {
    p.append(boton(`▶ Abrir y volcar evaluación del ${T}`, () => autoAbrirYVolcar(nombre, T)));
    p.append(el('p', 'que-hace', `Abre su PE con «Valoración continua/final», edita la del ${T} (o la crea con + si toca), escribe las valoraciones de la app y pulsa Aceptar. Nunca duplica ni pulsa «Finalizar» o «Borrar».`));
    p.append(boton('Solo abrir «Valoración continua/final»', () => autoAbrirPE(nombre), true));
  } else {
    aviso(p, `⚠ Los datos pegados no traen valoraciones del ${T}. En la app, evalúa ese trimestre y vuelve a «Copiar para Séneca».`, true);
    p.append(boton('▶ Solo abrir «Valoración continua/final»', () => autoAbrirPE(nombre)));
  }
}

// Séneca → App en la lista de PE
function pintarCopiarListaPE(p, info) {
  selectorTrimestre(p, 'Trimestre que copias');
  const T = trimEval;
  const nombre = alumnoBuscado();
  selectorAlumno(p, info, alumnoElegido || (info.filas.find((f) => nombre && coincideNombre(nombre, f.nombre) === 2) || {}).nombre || '');
  if (!nombre) { aviso(p, 'Elige el alumno y el panel abrirá su PE del curso actual para copiar la evaluación.'); return; }
  if (!tarjetaAlumno(p, info, nombre)) return;
  p.append(boton(`⬇ Abrir y copiar evaluación del ${T}`, () => autoAbrirYCopiar(nombre, T), copiaPendiente || recienCopiado()));
  p.append(el('p', 'que-hace', `Abre su PE con «Valoración continua/final», abre la del ${T} con «Editar», la lee y vuelve sin guardar.`));
  p.append(boton('Solo abrir «Valoración continua/final»', () => autoAbrirPE(nombre), true));
  pintarExportado(p);
}

// ─── Opciones del relleno automático (plegables) ───
let verOpciones = false;
let verPasoAPaso = false;

function plegable(titulo, abierto, onToggle) {
  const d = el('details');
  d.open = abierto;
  const s = el('summary');
  if (Array.isArray(titulo)) s.append(...titulo); else s.textContent = titulo;
  d.append(s);
  d.addEventListener('toggle', () => onToggle(d.open));
  return d;
}

// Casillas del modo automático; «Borrar…» marcada se ve siempre (abre el plegable y lo dice en el título)
function opcionesAuto(p, conAceptar) {
  const aviso = el('span', 'peligro', borrarSobrantes ? ' · borrará lo que sobra' : '');
  const d = plegable([document.createTextNode('Opciones del relleno automático'), aviso], verOpciones || borrarSobrantes, (v) => { verOpciones = v; });
  if (conAceptar) d.append(casilla('Pulsar Aceptar al terminar cada área y seguir con la siguiente', pulsarAceptar, (v) => { pulsarAceptar = v; }));
  d.append(casilla('Corregir con «Detalle» los textos que han cambiado (mantiene la numeración)', corregirTextos, (v) => { corregirTextos = v; }));
  d.append(casilla('Borrar en Séneca lo que no está en la app (objetivos, indicadores, contenidos, actividades y competencias)', borrarSobrantes, (v) => {
    borrarSobrantes = v;
    aviso.textContent = v ? ' · borrará lo que sobra' : '';
  }));
  p.append(d);
}

function controlesPrograma(p, queHace) {
  p.append(boton('▶ Rellenar todo el programa', () => autoPrograma()));
  p.append(el('p', 'que-hace', queHace));
  opcionesAuto(p, true);
}

// Paso a paso: escribe en los campos y deja que la maestra revise y guarde
function pasoAPaso(p, faltan) {
  const d = plegable([document.createTextNode('Paso a paso (revisas y guardas tú)'), el('span', 'cuenta', faltan ? ` · faltan ${faltan}` : ' · nada que añadir')],
    verPasoAPaso, (v) => { verPasoAPaso = v; });
  p.append(d);
  return d;
}

function aviso(p, texto, atencion) {
  const d = el('div', 'aviso-pantalla' + (atencion ? ' atencion' : ''), texto);
  p.append(d);
  return d;
}

const FLECHA = '<svg class="flecha" viewBox="0 0 24 24" aria-hidden="true"><path d="M4 12h14m-5-6 6 6-6 6"/></svg>';
function botonCambiar(p, destino, pregunta) {
  if (pregunta) p.append(el('p', 'nota', pregunta));
  const b = el('button', 'cambiar cambiar-' + destino);
  b.type = 'button';
  b.innerHTML = destino === 'app'
    ? '<span>Cambiar a</span><b>App</b>' + FLECHA + '<b>Séneca</b>'
    : '<span>Cambiar a</span><b>Séneca</b>' + FLECHA + '<b>App</b>';
  b.addEventListener('click', () => fijarSentido(destino));
  p.append(b);
}

// ─── Evaluación: pintado ───
function selectorTrimestre(p, etiqueta) {
  p.append(el('div', 'etiqueta', etiqueta));
  const g = el('div', 'trims');
  g.setAttribute('role', 'group');
  g.setAttribute('aria-label', etiqueta);
  TRIMESTRES.forEach((t) => {
    const b = el('button', '', t);
    b.type = 'button';
    b.setAttribute('aria-pressed', String(t === trimEval));
    if (t === trimestreCalendario()) b.append(el('small', '', 'el actual'));
    b.addEventListener('click', () => { trimEval = t; ultimaFirma = ''; leer(); });
    g.append(b);
  });
  p.append(g);
}

function listaValoraciones(p, ord, T) {
  p.append(el('div', 'etiqueta', 'Valoraciones en Séneca'));
  const ul = el('ul');
  if (!ord.length) ul.append(el('li', '', 'No hay valoraciones todavía.'));
  ord.forEach((f) => {
    const li = el('li', f.trimestre ? (f.trimestre === T ? 'elegida' : 'ok') : 'sobra');
    li.append(el('span', 'etq', f.trimestre || 'Sobra'), document.createTextNode(`${f.fecha} · ${f.tipo} · ${f.estado}`));
    ul.append(li);
  });
  p.append(ul, el('p', 'nota', 'Por fecha: la 1.ª es el 1T, la 2.ª el 2T y la 3.ª el 3T.'));
  if (ord.length > 3) p.append(el('p', 'nota', '⚠ Hay más de tres valoraciones: las que sobran no se tocan.'));
}

// App → Séneca: volcar la evaluación desde la lista
function pintarValoraciones(p, info) {
  selectorTrimestre(p, 'Trimestre que vuelcas');
  const T = trimEval;
  const ord = valoracionesOrdenadas(info.filas);
  const plan = planLista(info.filas, T);
  if (!datos) {
    aviso(p, 'Para volcar la evaluación, pega primero los datos de la app (paso 1).');
  } else if (plan.accion === 'falta') {
    aviso(p, `⚠ Falta la valoración del ${plan.falta} en Séneca: vuelca antes ese trimestre.`, true);
  } else if (plan.accion === 'desorden') {
    aviso(p, '⚠ ' + plan.motivo, true);
  } else {
    if (!hayEvaluacion(T)) aviso(p, `⚠ Los datos pegados no traen valoraciones del ${T}. En la app, evalúa ese trimestre y vuelve a «Copiar para Séneca».`, true);
    p.append(boton(`▶ Volcar evaluación del ${T}`, () => autoVolcarEvaluacion(T)));
    const curso = plan.fija ? ' (la del curso)' : '';
    p.append(el('p', 'que-hace', plan.accion === 'editar'
      ? `Abrirá la del ${plan.fila.fecha} con «Editar», ` + (plan.fechaNueva ? `cambiará su fecha al ${plan.fechaNueva}${curso} si Séneca lo permite, ` : '') + 'escribirá las valoraciones de la app y pulsará Aceptar.'
      : `Creará una nueva (+) «${NOMBRE_TIPO[plan.tipo]}» con fecha ${plan.fecha}${curso}, escribirá las valoraciones de la app y pulsará Aceptar.`));
  }
  listaValoraciones(p, ord, T);
}

// Séneca → App: copiar la evaluación desde la lista
function pintarCopiarValoraciones(p, info) {
  selectorTrimestre(p, 'Trimestre que copias');
  const T = trimEval;
  const ord = valoracionesOrdenadas(info.filas);
  if (ord.length > TRIMESTRES.indexOf(T)) {
    p.append(boton(`⬇ Copiar evaluación del ${T} de Séneca`, () => autoCopiarEvaluacion(T), copiaPendiente || recienCopiado()),
      el('p', 'que-hace', 'La abre con «Editar», la lee y vuelve sin guardar.'));
  } else aviso(p, `En Séneca no hay valoración del ${T} para copiar (hay ${ord.length}).`);
  pintarExportado(p);
  listaValoraciones(p, ord, T);
}

const recienCopiado = () => !!(ultimoEstado && ultimoEstado.copiado && exportado);
const esNueva = (info) => !info.tipoBloqueado && (!info.tipo || info.tipo === '-1');

// App → Séneca: rellenar la valoración abierta
function pintarValoracion(p, info) {
  const nueva = esNueva(info);
  if (info.tipo === 'F' && trimEval !== '3T' && !nueva) trimEval = '3T';
  selectorTrimestre(p, 'Trimestre que vuelcas');
  const T = trimEval;
  const fija = fechaCurso(T);
  p.append(el('p', 'nota', nueva ? `Valoración nueva: se elegirá el tipo «${NOMBRE_TIPO[TIPO_TRIM[T]]}»` + (fija ? ` y la fecha ${fija} (la del curso).` : '.') : `Valoración ${info.tipo === 'F' ? 'final' : 'continua'} del ${info.fecha}.`));
  if (!datos) { aviso(p, 'Para volcar aquí la evaluación de la app, pega primero sus datos (paso 1).'); return; }
  const plan = planValoracion(info, T);
  p.append(boton(`▶ Rellenar con el ${T} y pulsar Aceptar`, () => autoVolcarEvaluacion(T)));
  p.append(el('p', 'que-hace', 'Nunca pulsa «Finalizar» ni «Borrar valoración».'));
  p.append(el('div', 'etiqueta', `Valoraciones del ${T} en la app`));
  const ul = el('ul');
  if (!plan.filas.length) ul.append(el('li', '', `La app no tiene valoraciones del ${T} para estos objetivos.`));
  plan.filas.forEach((f) => { const li = el('li', f.estado); li.append(el('span', 'etq', ETIQUETA_EVAL[f.estado]), document.createTextNode(f.texto)); ul.append(li); });
  p.append(ul);
  if (plan.noEnSeneca.length) p.append(el('p', 'nota', `De la app no están en Séneca: ${resumirLista(plan.noEnSeneca)}.`));
  if (plan.noEnApp.length) p.append(el('p', 'nota', `De Séneca no están en la app (no se tocan): ${resumirLista(plan.noEnApp)}.`));
}
const ETIQUETA_EVAL = { ok: '✓ Igual', falta: '✎ Se escribe' };

// Séneca → App: copiar la valoración abierta
function pintarCopiarValoracion(p, info) {
  if (esNueva(info)) {
    aviso(p, 'Esta valoración es nueva y está vacía: no hay nada que copiar. Vuelve a la lista y abre una con «Editar».');
    return;
  }
  if (info.tipo === 'F' && trimEval !== '3T') trimEval = '3T';
  selectorTrimestre(p, '¿De qué trimestre es esta valoración?');
  const T = trimEval;
  p.append(el('p', 'nota', `Valoración ${info.tipo === 'F' ? 'final' : 'continua'} del ${info.fecha}.`));
  p.append(boton(`⬇ Copiar esta evaluación (${T}) para la app`, () => copiarValoracionAbierta(T), copiaPendiente || recienCopiado()),
    el('p', 'que-hace', 'Lee lo que ves en pantalla. No guarda nada.'));
  pintarExportado(p);
}

function boton(texto, onClick, sec) {
  const b = el('button', sec ? 'sec' : 'pri', texto);
  b.type = 'button';
  b.addEventListener('click', onClick);
  return b;
}

// ─── Sentido: App → Séneca (escribe) o Séneca → App (lee) ───
let sentido = 'app';
const NOMBRE_PANTALLA = {
  datos: 'Datos del PE (áreas)', apartados: 'Apartados del documento', area: 'Propuesta de área', mapa: 'Mapa de relaciones',
  valoraciones: 'Valoración continua/final (lista)', valoracion: 'Una valoración abierta', detalle: 'Detalle de un elemento',
  listaPE: 'Lista de PE (alumnos)',
};
const TEXTO_SENTIDO = {
  app: {
    explica: 'El panel <b>escribe en Séneca</b> lo que traes de la app.',
    paso: 'Rellena Séneca', num: '2',
    aviso: 'Los botones ▶ escriben y guardan en Séneca solos (pulsan Aplicar y Aceptar; nunca «Finalizar» ni «Borrar valoración»). En «Paso a paso» solo se escribe: revisas y guardas tú.',
  },
  seneca: {
    explica: 'El panel <b>lee Séneca</b> y lo copia para pegarlo en la app.',
    paso: 'Copia de Séneca', num: '1',
    aviso: 'Este sentido solo lee: no guarda nada en Séneca. Para leer abre las pantallas y vuelve con «Volver», sin pulsar Aceptar.',
  },
};

function fijarSentido(s, guardar = true) {
  if (s !== 'app' && s !== 'seneca') return;
  if (ocupado) return;
  const cambia = s !== sentido;
  sentido = s;
  if (guardar) chrome.storage.local.set({ sentido: s });
  if (cambia) { ultimoEstado = null; peElegido = null; }
  pintarSentido();
  pintar();
}

function pintarSentido() {
  const t = TEXTO_SENTIDO[sentido];
  document.body.dataset.sentido = sentido;
  $('sentidoApp').setAttribute('aria-pressed', String(sentido === 'app'));
  $('sentidoSeneca').setAttribute('aria-pressed', String(sentido === 'seneca'));
  $('explicaSentido').innerHTML = t.explica;
  $('pasoDatos').hidden = sentido !== 'app';
  $('numSeneca').textContent = t.num;
  $('tituloPaso').textContent = t.paso;
  $('aviso').textContent = t.aviso;
}

function habilitarSentido(si) {
  $('sentidoApp').disabled = !si;
  $('sentidoSeneca').disabled = !si;
}

// ─── Pintado según la pantalla y el sentido ───
function pintar() {
  const p = $('pantalla');
  p.replaceChildren();
  habilitarSentido(true);
  const info = lectura && lectura.info;
  // Sin datos pegados, el paso 2 de App → Séneca aún no se puede hacer
  $('pasoSeneca').classList.toggle('inactivo', sentido === 'app' && !datos && !!info && info.pantalla !== 'detalle');
  $('tituloPantalla').textContent = info ? NOMBRE_PANTALLA[info.pantalla] || 'Séneca' : 'ninguna pantalla de Séneca';
  if (!info) {
    pintarSinSeneca(p);
    pintarDestino(null);
    return;
  }
  if (ultimoEstado && ultimoEstado.pantalla && ultimoEstado.pantalla !== info.pantalla) ultimoEstado = null;
  if (info.pantalla === 'detalle') aviso(p, 'Estás editando un elemento. Pulsa Aceptar o Volver en Séneca y el panel seguirá.');
  else if (sentido === 'seneca') pintarLeer(p, info);
  else pintarEscribir(p, info);
  if (ultimoEstado) { ultimoEstado.pantalla = info.pantalla; estado(ultimoEstado.msg, ultimoEstado.error); }
  ajustarEstado();
  pintarDestino(info);
}

function pintarSinSeneca(p) {
  if (sentido === 'seneca') {
    aviso(p, 'Abre Séneca en esta pestaña, en el programa específico del alumno:');
    const ul = el('ul', 'lista-pantallas');
    ul.append(el('li', '', '«Apartados del documento» → para copiar el programa.'), el('li', '', '«Valoración continua/final» o la lista de PE → para copiar la evaluación.'));
    p.append(ul);
    return;
  }
  aviso(p, 'Abre Séneca en esta pestaña, en una pantalla del programa específico del alumno:');
  const ul = el('ul', 'lista-pantallas');
  ['Lista de PE (para la evaluación: el panel abre el alumno)', 'Datos del PE', 'Apartados del documento', 'Propuesta de área (Detalle)', 'Mapa de relaciones', 'Valoración continua/final'].forEach((t) => ul.append(el('li', '', t)));
  p.append(ul);
}

// App → Séneca: solo acciones que escriben
function pintarEscribir(p, info) {
  if (info.pantalla === 'listaPE') return pintarListaPE(p, info);
  if (info.pantalla === 'valoraciones') {
    pintarValoraciones(p, info);
    if (!datos) botonCambiar(p, 'seneca', '¿Quieres llevar la evaluación de Séneca a la app?');
    return;
  }
  if (info.pantalla === 'valoracion') {
    pintarValoracion(p, info);
    if (!datos && !esNueva(info)) botonCambiar(p, 'seneca', '¿Quieres llevar esta evaluación a la app?');
    return;
  }
  if (!datos) {
    aviso(p, 'Primero pega los datos de la app (paso 1, arriba).');
    if (info.pantalla === 'apartados') botonCambiar(p, 'seneca', '¿Quieres llevar el programa de Séneca a la app?');
    return;
  }
  if (datos.soloEvaluacion) aviso(p, '⚠ Los datos pegados solo traen una evaluación: sirven en «Valoración continua/final». Para el programa, en la app usa «Copiar para Séneca».', true);
  if (info.pantalla === 'datos') pintarDatosPE(p, info);
  else if (info.pantalla === 'area') pintarArea(p, info);
  else if (info.pantalla === 'mapa') pintarMapa(p, info);
  else if (info.pantalla === 'apartados') pintarApartados(p, info);
}

// Séneca → App: solo acciones que leen
function pintarLeer(p, info) {
  if (info.pantalla === 'apartados') return pintarCopiarPrograma(p);
  if (info.pantalla === 'listaPE') return pintarCopiarListaPE(p, info);
  if (info.pantalla === 'valoraciones') return pintarCopiarValoraciones(p, info);
  if (info.pantalla === 'valoracion') return pintarCopiarValoracion(p, info);
  aviso(p, `Desde «${NOMBRE_PANTALLA[info.pantalla]}» no se copia nada. Para copiar, ve en Séneca a:`);
  const ul = el('ul', 'lista-pantallas');
  ul.append(el('li', '', '«Apartados del documento» → para copiar el programa completo.'), el('li', '', '«Valoración continua/final» o la lista de PE → para copiar la evaluación.'));
  p.append(ul);
  botonCambiar(p, 'app', '¿Querías rellenar esta pantalla con lo de la app?');
}

function pintarCopiarPrograma(p) {
  p.append(boton('⬇ Copiar el programa completo', () => autoExportar(), copiaPendiente || recienCopiado()));
  p.append(el('p', 'que-hace', 'Abre cada área y cada objetivo, lo lee todo (sin datos personales) y vuelve. No guarda nada.'));
  pintarExportado(p);
}

// Paso 2 de Séneca → App: qué hacer en la app con lo copiado
function pintarDestino(info) {
  const caja = $('pasoApp');
  const d = $('destino');
  d.replaceChildren();
  const copiado = recienCopiado();
  const puedeCopiar = info && (info.pantalla === 'apartados' || info.pantalla === 'valoraciones' || info.pantalla === 'listaPE' || (info.pantalla === 'valoracion' && !esNueva(info)));
  caja.hidden = sentido !== 'seneca' || !(copiado || puedeCopiar);
  if (caja.hidden) return;
  const listo = copiado && !copiaPendiente;
  caja.className = 'paso ' + (listo ? 'listo' : 'espera');
  const evaluacion = copiado ? !!exportado.soloEvaluacion : info.pantalla !== 'apartados';
  d.append(listo ? el('p', 'ahora', '✓ Copiado. Ahora en la app:') : el('p', 'nota', 'Después de copiar, en la app:'));
  const ol = el('ol', 'ruta');
  const paso = (...partes) => {
    const li = el('li');
    partes.forEach((x, i) => li.append(i % 2 ? el('b', '', x) : document.createTextNode(x)));
    ol.append(li);
  };
  paso('Abre la ', 'ficha del alumno', '.');
  paso('Pulsa ', 'Más → Importar en esta ficha…', '');
  paso('Pega ', '(Ctrl+V)', ' y revisa.');
  d.append(ol);
  const nota = el('p', 'nota');
  if (evaluacion) nota.textContent = 'Solo cambian las valoraciones y observaciones; el programa no se toca.';
  else nota.append('¿Alumno sin ficha? En la lista de alumnos: ', el('b', '', 'Importar → Programa pegado'), '.');
  d.append(nota);
}

// ─── App → Séneca: cada pantalla del programa ───
function pintarApartados(p, info) {
  const diff = comparar(datos.ambitos.map((a) => a.ambito), info.areas.map((x) => x.area));
  controlesPrograma(p, 'Entra en cada área, añade los objetivos y su mapa de relaciones y guarda, sin que toques nada. Lo paras con «Detener».');
  p.append(el('div', 'etiqueta', 'Áreas: app y Séneca'), lista(diff));
  if (diff.faltan.length) p.append(el('p', 'nota', 'Las áreas que faltan hay que asignarlas antes en «Datos del PE».'));
}

function pintarDatosPE(p, info) {
  const diff = comparar(datos.ambitos.map((a) => a.ambito), info.asignadas);
  const posibles = diff.faltan.filter((t) => info.disponibles.some((d) => norm(d) === norm(t)));
  const exactos = info.disponibles.filter((d) => posibles.some((t) => norm(t) === norm(d)));
  if (exactos.length) {
    p.append(boton(`▶ Pasar a asignadas ${exactos.length} área(s)`, () => ejecutar({ tipo: 'areas', textos: exactos }, 'Hecho. Revisa y pulsa Aceptar en Séneca.')));
    p.append(el('p', 'que-hace', 'Las pasa a «asignadas». Después pulsa tú Aceptar en Séneca.'));
  } else if (!diff.faltan.length) aviso(p, '✓ Todas las áreas de la app ya están asignadas. Sigue en «Apartados del documento».');
  p.append(el('div', 'etiqueta', 'Áreas: app y Séneca'), lista(diff));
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

function selector(opciones, valor, onChange, etiqueta) {
  const s = el('select');
  if (etiqueta) s.setAttribute('aria-label', etiqueta);
  opciones.forEach(([v, t]) => { const o = el('option', '', t); o.value = v; o.selected = v === valor; s.append(o); });
  s.addEventListener('change', () => onChange(s.value));
  return s;
}

function pintarArea(p, info) {
  const nombre = elegirAmbito(info);
  const amb = datos.ambitos.find((a) => a.ambito === nombre);
  p.append(el('div', 'etiqueta', 'Área de la app que corresponde'),
    selector(datos.ambitos.map((a) => [a.ambito, a.ambito]), nombre, (v) => { ambitoElegido = v; ultimaFirma = ''; leer(); }, 'Área de la app que corresponde'));
  if (!amb) return;

  controlesPrograma(p, 'Hace esta área entera (objetivos, mapa de relaciones, título, organización y recursos) y sigue con las demás.');

  // Paso a paso: título, organización y recursos, y objetivos
  const org = amb.organizacion || {};
  const campos = [
    ['D_TITULO', 'Título', amb.programa, info.titulo],
    ['D_ORGANIZACION', 'Organización', org.organizacion, info.organizacion],
    ['D_RECURSOS', 'Recursos', org.recursos, info.recursos],
  ];
  const cambian = campos.filter(([, , app, sen]) => String(app || '').trim() && norm(app) !== norm(sen));
  const diff = comparar(amb.objetivos.map((o) => o.objetivo), info.objetivos);
  const d = pasoAPaso(p, cambian.length + diff.faltan.length);
  d.append(el('h2', '', 'Título, organización y recursos'));
  const ul = el('ul');
  campos.forEach(([, etq, app, sen]) => {
    const vacio = !String(app || '').trim();
    const igual = vacio || norm(app) === norm(sen);
    const li = el('li', igual ? 'ok' : 'falta');
    li.append(el('span', 'etq', etq + (vacio ? ': vacío en la app' : igual ? ': igual' : ': distinto')));
    if (!igual) li.append(el('div', 'nota', 'App: ' + String(app).slice(0, 200)));
    ul.append(li);
  });
  d.append(ul);
  if (cambian.length) {
    const valores = {};
    cambian.forEach(([id, , app]) => { valores[id] = String(app).trim(); });
    d.append(boton(`Escribir lo de la app (${cambian.length})`, () => ejecutar({ tipo: 'campos', valores }, 'Escrito (fondo amarillo). Revisa y pulsa Aceptar en Séneca.'), true));
  }

  d.append(el('h2', '', 'Objetivos'));
  d.append(lista(diff));
  if (diff.faltan.length) {
    d.append(boton(`Añadir ${diff.faltan.length} objetivo(s) que faltan`, async () => {
      // Séneca exige el título antes de Aplicar
      if (!info.titulo.trim()) await ejecutar({ tipo: 'campos', valores: { D_TITULO: String(amb.programa || '').trim() || amb.ambito } }, '');
      ejecutar({ tipo: 'lista', num: 'N_OBJ', td: 'TD_OBJ', aplicar: 'BOTON_APLICAR_OBJ', textos: diff.faltan },
        'Escritos. Revisa y pulsa Aplicar en Séneca.');
    }, true));
  }
  const n = notaSobran(diff, 'un objetivo');
  if (n) d.append(n);
  d.append(el('p', 'nota', 'Después, abre cada objetivo con «Mapa de relaciones» para sus indicadores, contenidos, actividades y competencias.'));
}

function todosLosObjetivos() {
  const out = [];
  datos.ambitos.forEach((a) => a.objetivos.forEach((o, i) => out.push({ clave: a.ambito + '|' + i, etiqueta: `${a.ambito} · ${i + 1}. ${o.objetivo.slice(0, 80)}`, obj: o })));
  return out;
}

function pintarMapa(p, info) {
  const todos = todosLosObjetivos();
  const delSeneca = norm(sinNumero(info.objetivo));
  const actual = todos.find((x) => x.clave === objetivoElegido) || todos.find((x) => norm(x.obj.objetivo) === delSeneca);
  p.append(boton('▶ Rellenar todos los objetivos', () => autoMapa()),
    el('p', 'que-hace', 'Recorre cada objetivo del desplegable y aplica los indicadores, contenidos, actividades y competencias que faltan.'));
  opcionesAuto(p, false);
  if (!info.objetivo) return;

  const secciones = [
    ['Indicadores', 'indicadores', { num: 'N_IND', td: 'TD_IND', aplicar: 'BOTON_APLICAR_IND', pestanna: 'Indicadores evaluación' }, 'un indicador'],
    ['Contenidos', 'contenidos', { num: 'N_CONT', td: 'TD_CONT', aplicar: 'BOTON_APLICAR_CONT', pestanna: 'Contenidos' }, 'un contenido'],
    ['Actividades y tareas', 'actividades', { num: 'N_ACT', td: 'TD_ACT', aplicar: 'BOTON_APLICAR_ACT', pestanna: 'Actividades y Tareas' }, 'una actividad'],
  ];
  const o = actual && actual.obj;
  const diffs = o ? secciones.map(([, clave]) => comparar(o[clave] || [], info[clave])) : [];
  const diffC = o ? comparar(o.competencias || [], info.competencias) : null;
  const faltan = o ? diffs.reduce((n, x) => n + x.faltan.length, 0) + diffC.faltan.length : 0;
  const d = pasoAPaso(p, faltan);
  if (!actual) d.open = true;
  if (!todos.find((x) => x.clave === objetivoElegido) && !actual) {
    d.append(el('p', 'nota', 'El objetivo de Séneca no coincide con ninguno de la app. Elige cuál es:'));
  }
  d.append(el('div', 'etiqueta', 'Objetivo de la app'), selector([['', '—']].concat(todos.map((x) => [x.clave, x.etiqueta])), actual ? actual.clave : '', (v) => { objetivoElegido = v; ultimaFirma = ''; leer(); }, 'Objetivo de la app'));
  if (!actual) return;

  secciones.forEach(([titulo, , cfg, que], i) => {
    d.append(el('h2', '', titulo));
    const diff = diffs[i];
    d.append(lista(diff));
    if (diff.faltan.length) {
      d.append(boton(`Añadir ${diff.faltan.length} que faltan`, () => ejecutar(
        Object.assign({ tipo: 'lista', textos: diff.faltan }, cfg),
        `Escritos en «${cfg.pestanna}». Revisa y pulsa Aplicar en Séneca.`), true));
    }
    const n = notaSobran(diff, que);
    if (n) d.append(n);
  });

  d.append(el('h2', '', 'Competencias'));
  d.append(lista(diffC));
  const siguiente = diffC.faltan.find((c) => info.compDisponibles.some((x) => norm(x) === norm(c)));
  if (siguiente) {
    const exacto = info.compDisponibles.find((x) => norm(x) === norm(siguiente));
    d.append(boton(`Seleccionar «${exacto}»`, () => ejecutar(
      { tipo: 'competencia', texto: exacto, pestanna: 'Contribución competencias' },
      'Seleccionada. Pulsa Aplicar en Séneca y vuelve aquí para la siguiente.'), true));
  }
  if (diffC.faltan.length && !siguiente) d.append(el('p', 'nota', 'Las competencias que faltan no aparecen con ese nombre en la lista de Séneca.'));
  const n = notaSobran(diffC, 'una competencia');
  if (n) d.append(n);
}

// ─── Arranque ───
$('leer').addEventListener('click', () => { ultimaFirma = ''; leer(); });
$('sentidoApp').addEventListener('click', () => fijarSentido('app'));
$('sentidoSeneca').addEventListener('click', () => fijarSentido('seneca'));
chrome.tabs.onActivated.addListener(() => leer());
chrome.tabs.onUpdated.addListener((id, cambio) => { if (cambio.status === 'complete') leer(); });
setInterval(() => { if (document.visibilityState === 'visible') leer(); }, 3000);

pintarSentido();
pintarResumen();
chrome.storage.local.get(['datos', 'exportado', 'sentido'], (d) => {
  if (d.datos) { datos = d.datos; pintarResumen(); }
  if (d.exportado) exportado = d.exportado;
  if (d.sentido === 'app' || d.sentido === 'seneca') { sentido = d.sentido; pintarSentido(); }
  leer();
});
