// inversiones-bbva-capturar.js — corre ADENTRO de la pestaña de BBVA net cash ya logueada (Claude in Chrome,
// javascript_tool), parada en Inversiones → Cuenta custodia → Resúmenes ("Consulta de E-resumen").
// BBVA bloquea el ingreso automatizado (Akamai): el login lo hace una persona en su Chrome; esto solo navega.
//
// Antes de pegarlo se reemplaza la linea PARAMS. Elige la empresa por CUIT, abre cada cuenta custodia y,
// por cada mes del periodo, toca el icono EXTRACTO capturando la direccion de bbva.docuprint.com que el
// banco abriria en otra pestaña (no abre nada). Devuelve { cuit, empresa, cuentas, capturas: [{cuenta, periodo, url}] }.
// La descarga se hace despues con inversiones-bbva-bajar.js en una pestaña de bbva.docuprint.com.
// Relevado con Joaquin el 03/12/2026.
const PARAMS = { cuit: 'CUIT_DE_11_DIGITOS', desde: 'AAAAMM', hasta: 'AAAAMM' };

const espera = (ms) => new Promise((r) => setTimeout(r, ms));
const cuitGuiones = PARAMS.cuit.replace(/\D/g, '').replace(/^(\d{2})(\d{8})(\d)$/, '$1-$2-$3');

// La pantalla vive en un iframe adentro de componentes con shadow DOM.
function pantalla() {
  let doc = null, win = null;
  const visitar = (root, w) => {
    if (doc) return;
    if (root.querySelector && root.querySelector('#refIdEmpresa')) { doc = root; win = w; return; }
    for (const e of root.querySelectorAll('*')) {
      if (e.shadowRoot) visitar(e.shadowRoot, w);
      if (e.tagName === 'IFRAME') { try { if (e.contentDocument) visitar(e.contentDocument, e.contentWindow); } catch (x) { /* otro dominio */ } }
    }
  };
  visitar(document, window);
  return { doc, win };
}

const filasCuenta = (doc) => [...doc.querySelectorAll('tr')].filter((tr) => tr.querySelector('a.desplegar') && /\d{3}-\d{6}\/\d/.test(tr.innerText));
const filasMes = (raiz) => [...raiz.querySelectorAll('tr')].filter((tr) => tr.cells[0] && /^\s*\d\d-\d\d-\d{4}/.test(tr.cells[0].textContent) && tr.querySelector('a'));

async function resultado() {
  let { doc, win } = pantalla();
  if (!doc) return { error: 'pantalla', mensaje: 'No estoy en Inversiones → Cuenta custodia → Resúmenes ("Consulta de E-resumen").' };

  // 1. empresa por CUIT
  const sel = doc.querySelector('#refIdEmpresa');
  const opciones = [...sel.options].filter((o) => (o.getAttribute('data-content') || '').includes(cuitGuiones));
  if (opciones.length !== 1) {
    return { error: 'empresa_no_encontrada', mensaje: `El usuario ve ${opciones.length} empresas con CUIT ${cuitGuiones} (de ${sel.options.length}).` };
  }
  const firmaCuentas = (d) => filasCuenta(d).map((tr) => tr.innerText.trim()).join('|');
  if (sel.value !== opciones[0].value) {
    const cuentasAntes = firmaCuentas(doc);
    sel.value = opciones[0].value;
    win.jQuery(sel).selectpicker('refresh');
    win.jQuery(sel).trigger('change');
    // La lista vieja queda unos segundos y despues se vacia mientras recarga: se espera una lista
    // de cuentas distinta de la anterior, no vacia e igual en dos lecturas seguidas.
    let lista = false, previa = null;
    for (let i = 0; i < 40 && !lista; i++) {
      await espera(500);
      ({ doc, win } = pantalla());
      const elegida = doc && doc.querySelector('#refIdEmpresa option:checked');
      const f = doc ? firmaCuentas(doc) : '';
      if (elegida && (elegida.getAttribute('data-content') || '').includes(cuitGuiones) && f && f !== cuentasAntes) {
        lista = f === previa;
        previa = f;
      }
    }
    if (!lista && firmaCuentas(doc)) return { error: 'empresa_no_cargo', mensaje: `Elegí ${cuitGuiones} pero la lista de cuentas no se estabilizó.` };
    if (!lista) return { cuit: PARAMS.cuit.replace(/\D/g, ''), empresa: cuitGuiones, cuentas: [], capturas: [], avisos: ['La empresa no tiene cuentas custodia en BBVA.'] };
  }
  const empresa = (doc.querySelector('#refIdEmpresa option:checked').getAttribute('data-content') || '').replace(/<[^>]+>/g, '').trim();

  // 2. por cada cuenta custodia: desplegar y capturar cada mes
  let capturado = null;
  const ventanas = [];
  for (let w = win; w; w = w === w.parent ? null : w.parent) ventanas.push(w);
  const originales = ventanas.map((w) => w.open);
  ventanas.forEach((w) => { w.open = (u) => { capturado = String(u); return null; }; });
  const cuentas = [], capturas = [], avisos = [];
  try {
    const nCuentas = filasCuenta(doc).length;
    for (let k = 0; k < nCuentas; k++) {
      ({ doc, win } = pantalla());
      const fila = filasCuenta(doc)[k];
      const cuenta = fila.innerText.match(/\d{3}-\d{6}\/\d/)[0];
      win.jQuery(fila.querySelector('a.desplegar')).trigger('click');
      // los meses aparecen en la fila de detalle que se abre debajo de la cuenta (o el aviso "no tiene movimientos")
      let meses = null;
      for (let i = 0; i < 30 && meses === null; i++) {
        await espera(500);
        ({ doc, win } = pantalla());
        const abierta = filasCuenta(doc).find((tr) => tr.innerText.includes(cuenta));
        const detalle = abierta && /seleccionada/.test(abierta.className) && abierta.nextElementSibling;
        if (!detalle) continue;
        if (/no tiene movimientos/i.test(detalle.innerText)) meses = [];
        else if (filasMes(detalle).length) meses = filasMes(detalle);
      }
      if (meses === null) { avisos.push(`${cuenta}: no cargó la lista de extractos.`); meses = []; }
      cuentas.push({ cuenta, meses: meses.length });
      for (const tr of meses) {
        const m = tr.innerText.match(/Desde (\d\d)-(\d\d)-(\d{4}) - Hasta (\d\d)-(\d\d)-(\d{4})/);
        if (!m) continue;
        const periodo = m[6] + m[5];
        if (periodo < PARAMS.desde || periodo > PARAMS.hasta) continue;
        capturado = null;
        tr.querySelector('a').click();
        for (let i = 0; i < 30 && !capturado; i++) await espera(300);
        // se devuelve la direccion completa (un identificador suelto de 32 caracteres lo oculta la herramienta)
        const url = capturado && /^https:\/\/bbva\.docuprint\.com\/link\/home\/download\/[A-F0-9]+$/i.test(capturado) ? capturado : null;
        if (url) capturas.push({ cuenta, periodo, url });
        else avisos.push(`${cuenta} ${periodo}: el banco no devolvió la dirección del extracto.`);
        await espera(400);
      }
    }
  } finally {
    ventanas.forEach((w, i) => { w.open = originales[i]; });
  }
  return { cuit: PARAMS.cuit.replace(/\D/g, ''), empresa, cuentas, capturas, avisos };
}

await resultado();
