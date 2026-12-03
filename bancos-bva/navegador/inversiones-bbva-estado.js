// inversiones-bbva-estado.js — consulta el avance del lote que arrancó inversiones-bbva-lote.js (misma pestaña de BBVA).
// Sin PARAMS.desde devuelve solo el resumen; con PARAMS.desde/cantidad devuelve ese tramo de capturas para
// pasarselo a inversiones-bbva-bajar.js (de a ~120 para que la respuesta no sea enorme).
const PARAMS = { desde: null, cantidad: 120 };

(() => {
  const L = window.__bvaLote;
  if (!L) return { error: 'No hay ningún lote en esta pestaña (¿se recargó la página?).' };
  const r = { estado: L.estado, empresas: `${L.hechas.length + L.errores.filter((e) => !e.cuenta && e.cuit).length}/${L.total}`,
              actual: L.actual, capturas: L.capturas.length, errores: L.errores, inicio: L.inicio, fin: L.fin || null,
              sin_custodia: L.hechas.filter((h) => h.sinCustodia).map((h) => h.cuit),
              con_meses: L.hechas.filter((h) => h.cuentas && h.cuentas.some((c) => c.capturados)).length };
  if (PARAMS.desde != null) r.tramo = L.capturas.slice(PARAMS.desde, PARAMS.desde + PARAMS.cantidad);
  return r;
})();
