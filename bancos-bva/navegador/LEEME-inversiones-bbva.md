# BBVA — resúmenes de cuenta custodia (FCI) para todas las sociedades

BBVA bloquea el ingreso de navegadores automatizados (Akamai, 403): no hay versión con Playwright oculto.
La sesión la abre una persona en su Chrome y Claude (Claude in Chrome) corre estos scripts adentro de esa pestaña.

## Antes de empezar (la persona)
1. Entrar a BBVA net cash en Chrome → **Inversiones → Resúmenes** (cuenta custodia): pantalla "Consulta de E-resumen".
2. Tocar una vez el ícono EXTRACTO de cualquier mes: se abre `Statements.pdf` en `bbva.docuprint.com`. Esa pestaña se deja abierta.
3. Chrome tiene que permitir descargas múltiples para `bbva.docuprint.com` (se habilitó el 03/12/2026).

## Pasos (Claude)
1. **Lote** — en la pestaña de BBVA, `inversiones-bbva-lote.js` con `PARAMS = { cuits: [], desde: 'AAAAMM', hasta: 'AAAAMM' }`
   (`cuits: []` = todas las empresas del selector). Devuelve enseguida; sigue solo (~20 s por empresa).
2. **Avance** — `inversiones-bbva-estado.js` sin `desde`: estado, empresas hechas, capturas y errores. Consultar cada 5–10 min.
3. **Capturas** — cuando `estado` = `terminado`, `inversiones-bbva-estado.js` con `desde: 0, 120, 240…` para traer las direcciones por tramos.
4. **Descarga** — en la pestaña de docuprint, `inversiones-bbva-bajar.js` con `LOTE.capturas` = cada tramo (cada captura trae su CUIT).
5. **Archivo** — `node ~/bva-bancos/scripts/archivar-inversiones-bbva.js --unidad` (mueve de Descargas a
   `[Sociedad]/03-Bancos y Conciliaciones/BBVA/Inversiones/AAAA/`).
6. **Cálculo** — `fci_banco.py` (fuera de este plugin, en ~/bva-playwright/scripts) toma esos PDF.

## Notas
- La herramienta de Claude oculta los identificadores hex sueltos: las capturas viajan como URL completa.
- Si la sesión de BBVA vence, el lote corta con "La pestaña salió de Consulta de E-resumen": volver a entrar y relanzar con
  `cuits` = las que faltan (`estado` las lista).
- Probado empresa por empresa con dos sociedades (03/12/2026). El lote completo todavía NO se corrió contra el banco.
- El banco listó solo ene–sep 2026: a confirmar si muestra meses anteriores u octubre/noviembre más adelante.
