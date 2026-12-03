---
name: inversiones-bbva
description: Baja de BBVA net cash los resúmenes mensuales de CUENTA CUSTODIA (fondos comunes FBA) de una o todas las sociedades del Estudio BVA y los archiva en la unidad. Cada PDF trae, por mes calendario completo, el saldo de cuotapartes al inicio y al cierre con la cotización, y cada compra y venta del mes. Es la fuente del banco para el rendimiento de los FCI de BBVA en el Balance/EERR. BBVA bloquea el ingreso automatizado: la persona entra en su Chrome y Claude corre los scripts con Claude in Chrome. Usar SIEMPRE que pidan "bajar los FCI de BBVA", "resúmenes de cuenta custodia", "FBA Renta Pesos de [sociedad]", "rendimiento de los fondos de BBVA desde el banco" o los resúmenes de inversiones de BBVA de un período.
---

# Resúmenes de cuenta custodia de BBVA (FCI)

**No hay versión oculta con Playwright:** BBVA bloquea el ingreso de navegadores automatizados
(antifraude Akamai, 403 antes de validar la clave). No intentar esquivarlo. La sesión la abre una
persona en su Chrome y Claude corre los scripts de `navegador/` adentro de esa pestaña con
Claude in Chrome (`javascript_tool`), leyendo cada archivo y reemplazando solo su línea `PARAMS`/`LOTE`.

## Antes (la persona)
1. Entrar a BBVA net cash → **Inversiones → Resúmenes** (cuenta custodia): pantalla "Consulta de E-resumen".
2. Tocar una vez el ícono EXTRACTO de cualquier mes: se abre `Statements.pdf` en `bbva.docuprint.com`. Dejar esa pestaña abierta.
3. En Chrome, permitir descargas múltiples para `bbva.docuprint.com` (lo hace la persona, una vez).

## Todas las sociedades (lote)
1. Pestaña de BBVA: `navegador/inversiones-bbva-lote.js` con `PARAMS = { cuits: [], desde: 'AAAAMM', hasta: 'AAAAMM' }`
   (`cuits: []` = todas las empresas del selector). Devuelve enseguida y sigue solo (~20 s por empresa).
2. `navegador/inversiones-bbva-estado.js` sin `desde`: avance y errores. Consultar cada 5–10 minutos, no más seguido.
3. Con `estado: terminado`: `inversiones-bbva-estado.js` con `desde: 0`, `120`, `240`… trae las capturas por tramos.
4. Pestaña de docuprint: `navegador/inversiones-bbva-bajar.js` con `LOTE.capturas` = cada tramo.
5. `cd "${CLAUDE_PLUGIN_ROOT:-.}" && node scripts/archivar-inversiones-bbva.js --unidad`

## Una sociedad
Igual, pero el paso 1–3 es `navegador/inversiones-bbva-capturar.js` con `PARAMS = { cuit, desde, hasta }`
(devuelve las capturas directamente).

## Qué hace cada pieza
- **Empresa:** `select#refIdEmpresa` (bootstrap-select con jQuery) emparejada por el CUIT de `data-content`;
  si el usuario no la ve, error `empresa_no_encontrada` y no entra a otra.
- **Cuentas custodia:** se despliegan de a una (`a.desplegar`); "no tiene movimientos" = sin meses.
- **EXTRACTO:** se intercepta `window.open` y se guarda la URL de docuprint (no se abren pestañas).
  Fuera del navegador esa URL devuelve HTML: el PDF se baja con `fetch` desde la pestaña de docuprint.
- **Archivo:** `[Sociedad]/03-Bancos y Conciliaciones/BBVA/Inversiones/[AAAA]/[sociedad]_bbva_inversiones_[cuenta]_[AAAA-MM].pdf`.
  Nunca pisa (mismo contenido = ya estaba; distinto = `_2`); por defecto mueve desde Descargas (`--dejar` para copiar).

## Límites conocidos
- La herramienta de Claude oculta identificadores hex sueltos: las capturas viajan como URL completa.
- Si la sesión vence, el lote corta ("salió de Consulta de E-resumen"): volver a entrar y relanzar con las que faltan.
- El banco listó ene–sep 2026 en la prueba del 03/12/2026: confirmar si muestra meses anteriores.
- Probado empresa por empresa con dos sociedades; el lote completo todavía no se corrió contra el banco.
