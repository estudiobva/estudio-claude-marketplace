// inversiones-bbva-lote.js — version "todas las sociedades de una vez" de inversiones-bbva-capturar.js.
// Corre ADENTRO de la pestaña de BBVA net cash ya logueada por una persona (BBVA bloquea el login automatizado),
// parada en Inversiones → Cuenta custodia → Resúmenes ("Consulta de E-resumen").
//
// Arranca un proceso que sigue solo dentro de la pagina y devuelve enseguida: recorre las empresas del selector
// (todas, o las de PARAMS.cuits), abre cada cuenta custodia y junta la direccion de docuprint de cada mes del
// periodo. El avance queda en window.__bvaLote; se consulta con inversiones-bbva-estado.js.
// Unos 20 s por empresa (lo que tarda el banco en cargar cada lista).
//
// Antes de pegarlo se reemplaza la linea PARAMS (cuits: [] = todas las empresas que ve el usuario).
const PARAMS = { cuits: [], desde: '202601', hasta: '202612' };

(() => {
  if (window.__bvaLote && window.__bvaLote.estado === 'corriendo') return { aviso: 'Ya hay un lote corriendo.', hechas: window.__bvaLote.hechas.length };
  const espera = (ms) => new Promise((r) => setTimeout(r, ms));
  const L = window.__bvaLote = { estado: 'corriendo', inicio: new Date().toISOString(), params: PARAMS,
                                 total: 0, hechas: [], errores: [], capturas: [], actual: null };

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
  const firmaCuentas = (d) => filasCuenta(d).map((tr) => tr.innerText.trim()).join('|');
  const cuitDe = (o) => ((o.getAttribute('data-content') || '').match(/\((\d{2}-\d{8}-\d)\)/) || [])[1];

  async function empresa(cuitGuiones) {
    let { doc, win } = pantalla();
    if (!doc) throw new Error('La pestaña salió de "Consulta de E-resumen" (¿se venció la sesión?).');
    const sel = doc.querySelector('#refIdEmpresa');
    const op = [...sel.options].find((o) => cuitDe(o) === cuitGuiones);
    if (!op) throw new Error('El usuario no ve esa empresa.');
    if (sel.value !== op.value) {
      const antes = firmaCuentas(doc);
      sel.value = op.value;
      win.jQuery(sel).selectpicker('refresh');
      win.jQuery(sel).trigger('change');
      // la lista vieja queda unos segundos y despues se vacia: lista distinta, no vacia y estable en dos lecturas
      let lista = false, previa = null;
      for (let i = 0; i < 40 && !lista; i++) {
        await espera(500);
        ({ doc, win } = pantalla());
        const f = doc ? firmaCuentas(doc) : '';
        const el = doc && doc.querySelector('#refIdEmpresa option:checked');
        if (el && cuitDe(el) === cuitGuiones && f && f !== antes) { lista = f === previa; previa = f; }
      }
      if (!lista && doc && firmaCuentas(doc)) throw new Error('La lista de cuentas no se estabilizó.');
      if (!lista) return { cuentas: [], sinCustodia: true };
    }
    let capturado = null;
    const ventanas = [];
    for (let w = win; w; w = w === w.parent ? null : w.parent) ventanas.push(w);
    const originales = ventanas.map((w) => w.open);
    ventanas.forEach((w) => { w.open = (u) => { capturado = String(u); return null; }; });
    const cuentas = [];
    try {
      const n = filasCuenta(doc).length;
      for (let k = 0; k < n; k++) {
        ({ doc, win } = pantalla());
        const fila = filasCuenta(doc)[k];
        const cuenta = fila.innerText.match(/\d{3}-\d{6}\/\d/)[0];
        win.jQuery(fila.querySelector('a.desplegar')).trigger('click');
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
        if (meses === null) { L.errores.push({ cuit: cuitGuiones, cuenta, error: 'no cargó la lista de extractos' }); meses = []; }
        let n2 = 0;
        for (const tr of meses) {
          const m = tr.innerText.match(/Desde (\d\d)-(\d\d)-(\d{4}) - Hasta (\d\d)-(\d\d)-(\d{4})/);
          if (!m) continue;
          const periodo = m[6] + m[5];
          if (periodo < PARAMS.desde || periodo > PARAMS.hasta) continue;
          capturado = null;
          tr.querySelector('a').click();
          for (let i = 0; i < 30 && !capturado; i++) await espera(300);
          if (capturado && /^https:\/\/bbva\.docuprint\.com\/link\/home\/download\/[A-F0-9]+$/i.test(capturado)) {
            L.capturas.push({ cuit: cuitGuiones.replace(/\D/g, ''), cuenta, periodo, url: capturado });
            n2++;
          } else L.errores.push({ cuit: cuitGuiones, cuenta, periodo, error: 'el banco no devolvió la dirección' });
          await espera(400);
        }
        cuentas.push({ cuenta, meses: meses.length, capturados: n2 });
      }
    } finally {
      ventanas.forEach((w, i) => { w.open = originales[i]; });
    }
    return { cuentas };
  }

  (async () => {
    try {
      const { doc } = pantalla();
      if (!doc) throw new Error('No estoy en Inversiones → Cuenta custodia → Resúmenes ("Consulta de E-resumen").');
      const todas = [...doc.querySelectorAll('#refIdEmpresa option')].map(cuitDe).filter(Boolean);
      const pedidas = PARAMS.cuits.map((c) => String(c).replace(/\D/g, '').replace(/^(\d{2})(\d{8})(\d)$/, '$1-$2-$3'));
      const lista = pedidas.length ? pedidas : [...new Set(todas)];
      L.total = lista.length;
      for (const c of pedidas) if (!todas.includes(c)) L.errores.push({ cuit: c, error: 'el usuario no ve esa empresa' });
      for (const c of lista.filter((x) => todas.includes(x))) {
        L.actual = c;
        try {
          const r = await empresa(c);
          L.hechas.push({ cuit: c, ...r });
        } catch (e) {
          L.errores.push({ cuit: c, error: String(e.message || e).slice(0, 120) });
          if (/sali[oó] de/.test(e.message)) break;   // sesion vencida: no tiene sentido seguir
        }
      }
      L.estado = 'terminado';
    } catch (e) {
      L.estado = 'error';
      L.errores.push({ error: String(e.message || e).slice(0, 160) });
    }
    L.actual = null;
    L.fin = new Date().toISOString();
  })();
  return { iniciado: true, empresas: PARAMS.cuits.length || 'todas' };
})();
