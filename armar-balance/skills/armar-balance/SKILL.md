---
name: armar-balance
description: "Arma el libro de Balance (EECC) prototipo de una o varias sociedades en '0 - ESTUDIO - 00000000000/EERR 2026': Situación Patrimonial, Estado de Resultados, Evolución del Patrimonio Neto, Flujo de Efectivo, Nota 2 y Anexos 1, 2 y 3, con fórmulas y el comparativo del ejercicio anterior, sin leer el EERR (lo reemplaza), a partir del papel de liquidaciones del equipo y de las fuentes acordadas (papel de trabajo mensual, T&S Gastos Varios, DRIVE - FCI, F.931, planes de facilidades, anticipos de Ganancias). También baja de PUB de ARCA el balance presentado del ejercicio anterior (pub-descarga) y guía la transcripción del comparativo al config de la sociedad. Usar SIEMPRE que pidan \"armar el balance de [sociedad]\", \"balances de las que cierran el 30/11\", \"cargar el comparativo\", \"transcribir el balance legalizado/anterior\", \"bajar el balance de PUB\", \"actualizar los balances con [mes]\" o \"regenerar los balances\". No confundir con armado-eerr (arma el EERR mensual) ni con auditor-eerr."
---

# Armar balance

Tres piezas, en este orden:

1. **Config por sociedad** (`EERR 2026/Config Balance/<sociedad>.json` en la unidad): nombre, CUIT, cierre y el **comparativo** del balance anterior. Los configs viven en la unidad, no en el plugin (tienen datos de clientes y el repo es público). Otra carpeta: `BALANCE_CONFIG_DIR` en `~/.fisco-ar/.env` o `--config-dir=`.
2. **Generador** (`scripts/generar_lote.py` → `scripts/armar_balance.py`): lee las fuentes (NO el EERR) y escribe `EERR 2026/Cierre MM-AAAA/BALANCE DD-MM-AAAA - <sociedad> - PROTOTIPO.xlsx`: una carpeta por fecha de cierre (`Cierre 11-2026`, `Cierre 12-2026`…), con el mes primero para que se ordenen por fecha (desde la 0.5.3; antes iban sueltos en `EERR 2026`).
3. **Comparativo**: si el config no lo tiene, se baja el balance anterior de PUB (`scripts/pub-descarga.js`) y se transcribe (ver `transcribir-comparativo.md`).

En Mac usar `python3` (o el `BVA_PYTHON` del `.env`). Antes de la primera corrida: `pip install -r requirements.txt` y `npm install` + `npx playwright install chromium` en la carpeta del plugin.

## Generar los Balances

```bash
cd "${CLAUDE_PLUGIN_ROOT:-.}" && python scripts/generar_lote.py <config> [<config> ...] --destino=<carpeta de prueba>
cd "${CLAUDE_PLUGIN_ROOT:-.}" && python scripts/generar_lote.py <config>
cd "${CLAUDE_PLUGIN_ROOT:-.}" && python scripts/generar_lote.py
```

| Argumento | Para qué |
|---|---|
| `<config>` | Nombre del archivo de config sin `.json` (ej. `sanar-1`). Sin nombres: todas las de la carpeta de configs. |
| `--destino=` | Carpeta de salida, con todos los Balances juntos. Default: `EERR 2026/Cierre MM-AAAA` según el cierre de cada sociedad (pisa el Balance de la sociedad). **Primero generar en una carpeta de prueba** y validar; copiar a la unidad solo si el usuario lo pide. Antes de pisar Balances en la unidad, copiar los actuales a `EERR 2026/Respaldos/AAAA-MM-DD HH.MM` (fecha y hora del respaldo, sin otra palabra); nunca crear carpetas de respaldo sueltas en `EERR 2026`. Quedan solo los **2 respaldos más recientes**: al crear uno nuevo, borrar los más viejos (la unidad los manda a la papelera). |
| `--config-dir=` | Carpeta de configs (default: `EERR 2026/Config Balance`). |

Claves del config: `cierre` (AAAA-MM-DD; default 2026-11-30), `ultimo_mes_con_datos` (AAAAMM; default el mes anterior al actual), `meses_cargados` (pisa el cálculo anterior), `razon_social`, `registro`, `ejercicio_nro`, `bancos`, `fci_2025`, `deudas_bancarias`, `ganancias_2025`, `mapa_anexo2`, `comparativo` (ver `transcribir-comparativo.md`), `retenciones_ganancias` y `prestamos` (ver abajo).

**Colores (desde 0.5.12, regla del 03/12):** la misma lógica en toda línea de 'Resumen Resultados': sin color = fuente principal; AMARILLO = primer respaldo; NARANJA = segundo respaldo; ROJO = el mes ya está liquidado (tiene ventas) y no hay dato: cualquier celda vacía o en 0, de cualquier línea (menos totales, amortización y Otros ingresos). Ventas, IIBB, prorrateo y S&H: papel de liquidaciones del equipo → AUTOMATICO → papel de trabajo mensual. CMV y gastos de compras: papel de trabajo mensual → libro del Portal IVA con el Maestro (rojo en CMV si no hay ninguno). Publicidad y Marquesinas: boleta → papel de liquidaciones → AUTOMATICO / papel de trabajo. Sueldos (F.931), sindicatos y matrícula (T&S) son fuente única: sin color (sueldos en rojo si falta el F.931 de un mes liquidado).

**Vínculos a la fuente (desde 0.5.11, pedido del 03/12):** en 'Resumen Resultados' cada importe (azul subrayado) es un hipervínculo al archivo de donde sale: la celda exacta de la hoja EERR del papel de liquidaciones (o del AUTOMATICO, o del total del papel de trabajo mensual), la hoja 'Compras portal iva' del papel del mes (o el libro del Portal IVA) para compras y gastos, la fila del concepto en el T&S para sindicatos y matrícula, y el PDF del F.931 o de la boleta para sueldos, publicidad y marquesinas. La ruta es RELATIVA a `EERR 2026/Cierre MM-AAAA`, así funciona en Mac y Windows con la unidad sincronizada; si el Balance se abre desde otra carpeta (por ejemplo una de prueba), los vínculos no resuelven.

**El Balance NO lee el EERR (desde 0.5.9, pedido del 02/12: "esta habilidad reemplaza el estado de resultados").** Ventas exentas y gravadas, IIBB, IVA prorrateo, Seguridad e Higiene y Publicidad (meses sin boleta) salen de la hoja EERR del **papel de liquidaciones que usa el equipo** (`AAAA00-liquidaciones-…xlsx` en `01-Impuestos Mensuales` o su carpeta de año; el mes de cada columna se toma de la hoja a la que apuntan las fórmulas). Si ese papel no tiene el mes (o tiene 0 en ventas o IIBB), se usa el papel `… - AUTOMATICO.xlsx` y la celda va en **amarillo**. Si el mes no está en ningún papel de liquidaciones (por ejemplo diciembre 2025 o los meses de 2025 de los cierres de marzo a septiembre), sale del **papel de trabajo mensual** (carpeta del mes, su subcarpeta IVA o `controles/AAAAMM`; hojas LIQUI/tasas-IIBB o Ventas portal iva/imputacion compras) y la celda va en **naranja**. Lo que no está en ningún papel queda vacío y en **rojo** en los meses ya liquidados. Sin color = papel de liquidaciones del equipo. 'Origen por mes', punto 2, muestra el origen de cada mes.

### Validar (sin Excel)

```bash
cd "${CLAUDE_PLUGIN_ROOT:-.}" && python scripts/herramientas/validar.py "<carpeta o archivo BALANCE>"
```

Muestra por Balance: ventas, gastos, resultado, `ESP25dif` (el comparativo cuadra: tiene que dar 0), `A2` (Anexo 2 = gastos del Resumen de Resultados: 0), pendientes/provisorios y errores de fórmulas (tienen que ser 0). Un resultado muy negativo es normal mientras falte el stock final: la existencia inicial ya entra al CMV.

**Papel de trabajo mensual:** se busca en la carpeta del mes y en su subcarpeta `IVA`, con nombre `…papel…` o `Pdetrabajo-AAAAMM…` (nunca "NO VA", "no usar" ni el AUTOMATICO; si hay versiones, la `(vN)` más alta). **Desde 0.5.14 (pedido del 03/12) se aceptan nombres parecidos con errores de tipeo** ("papaeles de trabajo", "papaeles de trababjo", "Pepel de trabajo"): nombre parecido + mismo formato (la hoja de compras con los encabezados del Portal IVA) = papel válido; no se cae al libro del Portal IVA por cómo se escribió el nombre. Se lee la hoja "Compras portal iva" (o "Compras Portal IVA" en el formato Pdetrabajo, que incluye los servicios agregados a mano, como Edesur).

**Compras de mercadería (CMV) y gastos de compras (desde 0.5.7, reunión del 01/12):** en los meses con papel de trabajo mensual se toman TODAS las compras de la hoja "Compras portal iva" y se RECLASIFICAN desde cero con el Maestro de Proveedores (`0 - ESTUDIO/Maestro de Proveedores.xlsx`) por CUIT; la clasificación que trae el papel (columna PROVEEDORES o Rubro EERR) respalda la DDJJ de IVA y no se usa, salvo para un CUIT que no está en el Maestro (se avisa). Importe = no gravado + exento + neto gravado ("Total Neto Gravado" del Portal IVA ya incluye el neto al 0 %: desde 0.5.13 no se suma dos veces; antes las facturas con IVA 0 % salían duplicadas, p. ej. OSDE en Sanar 1). Maestro en "Revisar" o cuenta sin línea → Gastos varios (se avisa); "Bloqueado" y "COMPRA DE EQUIPOS" quedan excluidos (bienes de uso). La cuenta COMISIONES OBRA SOCIAL (Cámara Argentina de Farmacias) va a la línea de la Cámara. En los meses sin papel, el libro del Portal IVA guardado en la carpeta del mes (`AAAAMM - PORTAL IVA - COMPRAS.xlsx`), reclasificado igual con el Maestro.
- **Control de integridad:** 'Origen por mes', punto 2b, compara por mes el total de la hoja (no gravado + exento + neto) con CMV + gastos de compras del Balance (+ excluidos), con fórmulas; el control "Compras: hoja = CMV + gastos" de la hoja Controles da REVISAR si algún mes no cierra.
- **Control contra el papel (desde 0.5.10):** 'Origen por mes' punto 2c compara, mes por mes, ventas, IIBB, IVA prorrateo y Seguridad e Higiene del Balance con la hoja EERR del papel de liquidaciones del equipo (solo meses con ventas cargadas en el papel; `fuentes.papel_eerr`). Cada diferencia da REVISAR y el control de 'Controles' cuenta los meses con diferencia: significa que ese mes salió de otra fuente que el papel (AUTOMATICO o papel de trabajo) o que el papel tiene el dato distinto. El Balance no recalcula nada: solo avisa.
- **Publicidad y Propaganda y Marquesinas (desde 0.5.7):** salen de las boletas de `01-Impuestos Mensuales/AAAAMM/TSH` (o de la carpeta del mes): el tipo se reconoce por el texto ("PUBLICIDAD Y PROPAGANDA" / "MARQUESINAS") y, si el PDF no tiene texto, por el nombre. Se leen los formatos de Quilmes (`IMPORTE:`, recibo `TOTALES`) y de Avellaneda (`Total a pagar: $…`, trimestral, en el mes de su carpeta). Las boletas impresas como imagen no se pueden leer: se listan en 'Origen por mes'. **Desde 0.5.10** los meses sin boleta toman la tasa de la hoja EERR del papel de liquidaciones (`fuentes.papel_pyp`, columna por el encabezado de fecha), no la fila Publicidad del EERR 2026, que también suma las compras de publicidad y puede traer valores viejos; sin papel, esos meses quedan en 0 y se avisa. La publicidad comprada (cuentas PUBLICIDAD del Maestro) va en su propia línea.
- **Sueldos (desde 0.5.7):** todos los meses salen del F.931 (02-Sueldos y F.931/AAAA): remuneración con ART + contribuciones 351/352 ANTES de retenciones (Subtotal contribuciones S.S./O.S., secciones I y II, mismo criterio que f931-sueldos) + 312 + 028. Las cargas sociales a pagar del patrimonial siguen con lo que se ingresa (sección VIII). Sin F.931 en la unidad, el mes queda vacío.
- **T&S Gastos Varios:** no se importa entero; solo conceptos puntuales (Matrícula del Colegio, FATFA, OSPF y ADEF). Otros (ABL, Metrogas fuera de compras) se agregan cuando el equipo arme el mapeo SETI → línea del EERR.

### Saldos que se cargan en el config (desde 0.5.0)

- **`retenciones_ganancias`** (línea d.6): `{importe, cantidad, desde, hasta, corte, consulta, obs}`. Sale de Mis Retenciones de ARCA (`fisco-ar:arca-mis-retenciones`, impuesto 217). Esa consulta es por **año calendario**: bajar los dos años que toca el ejercicio y sumar solo las retenciones con fecha entre el inicio y el cierre. Si se consultó antes del cierre, `corte` es la fecha de la consulta y la línea queda Provisoria.
- **`prestamos`** (línea "Préstamos bancarios"): `{capital, corte, detalle, obs}`. Capital adeudado del cuadro de marcha (`bancos-bva:cuadro-marcha-prestamos`). Hoy ese script solo cubre Macro, Nación, Patagonia y Provincia: si no se encontró préstamo, dejar solo `obs` (sin `capital`), así la línea queda Pendiente y no se informa 0 por un banco que no se pudo revisar.
- **`anticipos_ganancias`** (línea d.7): `{importe, corte, detalle, obs}`. Si está, reemplaza lo que sale de los comprobantes de `04-Balances y EECC/2026/Ganancias`. Sirve cuando no hay VEP con importe en el nombre: con el SCT (`anticipos-sct`), las cuotas vencidas al cierre que ya no figuran como deuda están canceladas; restar las compensadas (acuerdo del 12/11) y dejar en `obs` lo que no se pudo confirmar.
- **`ganancias_2025`**: `saldo_favor` y `quebranto` de la DDJJ de Ganancias del ejercicio anterior (F.713). El acuse de "Presentación de DDJJ y Pagos" no trae importes: hace falta el formulario. Si la DDJJ muestra dos saldos (pág. 1 'Saldo a Favor Contribuyente' y pág. 2 'Saldo a Favor AFIP' por anticipos cancelados con el impuesto a los débitos y créditos), dejar los dos en `nota` sin `saldo_favor` y consultarlo con el socio a cargo.
- **FCI** (b.1…): saldo de la hoja *Valorización Inversión* del último `FONDOS <BANCO> <MES> 2026.xlsx` de `0 - ESTUDIO/DRIVE - FCI/DRIVE - FCI 2026` y rendimiento de la hoja *Consolidado*. La fila se busca por CUIT (con o sin guiones, texto o número) y, si el reporte no trae el CUIT, por el nombre del config (o `fci_alias`: lista de nombres como figuran en el reporte). Si la sociedad no tiene fila de valorización pero sí su hoja de movimientos, el saldo se calcula de esa hoja (cuotapartes × valor de la cuotaparte del reporte). El corte es el mes del reporte: sin reportes recientes queda Provisorio.
- **Sindicatos y obras sociales** (desde 0.5.6): línea propia de gastos, separada de sueldos (F.931) y de compras, con FATFA, OSPF y ADEF pagados por mes según los Gastos Varios de Zetti (T&S, hoja Resumen). Va a la cuenta "Sindicatos y obras sociales" del Anexo 2. No están en el F.931 ni en el libro de compras, así que no se cuentan dos veces. La deuda (h.3) suma el último pago de cada concepto, con el mes más viejo como corte, y avisa si falta OSPF o el sindicato (FATFA o ADEF).
- **Planes de facilidades** (h.4, desde 0.5.8): el saldo sale del informe **más cercano posterior al cierre** (un ejercicio cerrado el 31/07 usa el de 09/2026); si ninguno es posterior, el más nuevo. Los intereses del ejercicio juntan las cuotas pagadas de todos los informes, para no perder los planes cancelados entre uno y otro. Antes: toma, para cada sociedad, el `INFORME_PLANES_FACILIDADES_AAAAMMDD*.xlsx` más nuevo de `0 - ESTUDIO` (`planes-facilidades-arca`) que la trae **relevada** (hoja INFORME: Situación distinta de NO RELEVADA y con presentaciones leídas). Si en el más nuevo quedó sin relevar (ARCA colgado, sin delegación), usa el anterior y lo anota en la observación de la línea, con la fecha de ese informe como corte. Conviene no borrar los informes viejos de `0 - ESTUDIO`.

### Si Excel no recalcula

Los Balances van con recálculo al abrir. Las hojas 'Compras imputadas' y 'Sueldos' del Balance son respaldos armados de las fuentes (papel/libro × Maestro y PDF del F.931), no copias del EERR.

## Comparativo del ejercicio anterior

1. **Buscar el PDF** en `04-Balances y EECC/<año>/EECC Legalizados` de la sociedad. Ojo: hay balances legalizados del año anterior guardados en la carpeta del año de legalización. Verificar siempre el cierre leyendo la carátula.
2. **Si no está, bajarlo de PUB** (solo lectura; nunca toca "Rectificar" ni "Nueva presentación"):
   ```bash
   cd "${CLAUDE_PLUGIN_ROOT:-.}" && node scripts/pub-descarga.js --cuit=<CUIT>[,<CUIT>...] --periodo=2025 [--constancia]
   ```
   Login con la planilla de claves. Si el apoderado de la planilla no representa a la sociedad en PUB, reintenta con el login de `PUB_LOGIN_ALT` (CUIT de una sociedad que entra con el apoderado que representa a más sociedades). Siempre baja el adjunto y lo guarda con el nombre que da ARCA; si ya hay un archivo idéntico no hace nada, y si hay otro con ese nombre guarda el de PUB como `_PUB.pdf`. Estados: `ok`, `sin_presentacion` (no hay balance de ese período en PUB), `sin_representacion` (ningún login la representa), `error`. **El adjunto de PUB puede ser el balance equivocado** (ya pasó: presentación 2025 con el balance 2024 adjunto): verificar el cierre y avisar al usuario.
3. **Transcribir** al config siguiendo `transcribir-comparativo.md` (en esta carpeta). Son PDF escaneados de ~20 páginas: conviene un subagente por sociedad, con ese instructivo, de a 5–9 en paralelo. El control `scripts/herramientas/chk_config.py <config>` tiene que dar 0 (±0,02) en todo.
4. **Regenerar** esas sociedades, validar y copiar a la unidad (con el OK del usuario si pisa archivos).

## Reglas

- Solo lee la unidad, salvo el Balance que escribe y los PDF que baja `pub-descarga`. El papel de trabajo, los papeles de liquidaciones y los EERR no se tocan.
- No pisar un Balance de la unidad sin OK si el usuario no pidió regenerarlo. Antes de pisar, guardar copia.
- Si en el PDF falta el número de registro o hay datos dudosos (FCI sin banco, préstamo sin acreedor, aportes irrevocables), anotarlos en el config y avisar.
