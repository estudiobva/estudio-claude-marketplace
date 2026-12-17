---
name: cuadro-marcha-prestamos
description: Baja el cuadro de marcha (plan de cuotas / cronograma de amortización) de los préstamos vigentes de TODAS las sociedades del Estudio BVA en todos los bancos, con login automático desde Claves_Bancos.xlsx, y deja por préstamo el PDF + la planilla de cuotas y una planilla resumen con todos los préstamos. Lo corre Claude con el script de Playwright scripts/cuadro-marcha.js (navegador oculto). Usar SIEMPRE que pidan "cuadro de marcha", "plan de cuotas del préstamo", "cronograma del préstamo", "préstamos vigentes de las sociedades", "cuánto deben a los bancos", "Excel de préstamos", "préstamos al cierre", "deuda bancaria por sociedad" o el detalle de préstamos para una calificación bancaria.
---

# Cuadro de marcha de préstamos

## Norma, para todos los bancos

1. **El extracto solo sirve para detectar** que hay o hubo un préstamo. Nunca es la fuente del importe, la tasa, las cuotas ni los intereses.
2. **El detalle sale del apartado Préstamos del banco**: los vigentes y también los terminados de pagar en el ejercicio, con las columnas del cuadro de marcha de Macro.
3. **Si el banco no lo muestra**, buscar en finalizados o en solicitudes. Si tampoco está, queda como "falta el detalle del banco" y se pide al oficial de cuenta. Un cálculo es provisorio: va en amarillo y se avisa.
4. **"Sin préstamos" habla solo de los vigentes.** Antes de decir que en el ejercicio no se terminó de pagar ninguno, mirar `terminados`; si dice `sin_leer`, no se sabe.

| Banco | Dónde están los terminados |
|---|---|
| Galicia | "Ir a préstamos finalizados": hasta 12 meses después del último pago. El script avisa si hay; el detalle de cada uno se lee a mano en esa pantalla. |
| Comafi | Los cancelados no se listan. Préstamos → Consultas Solicitudes guarda la solicitud (importe, tasa, sistema y plazo), no las cuotas pagadas. |
| BBVA | Financiación → Préstamos online → pestaña "Cancelados". "Préstamos por convenio" es otra lista: mirarla solo si falta un préstamo que está en los extractos. |
| Santander | Créditos → Préstamos → "Ir a todos tus préstamos" → filtro "Terminado" (24 meses). El enlace solo aparece si la empresa tiene algún préstamo en esa pantalla. Tocar el filtro con el mouse y confirmar que quedó marcado. |
| Macro, Nación, Provincia | El banco no los muestra: `no_lo_muestra`. No quiere decir que no haya: mirar los extractos y, si aparece uno, pedir el detalle al oficial. |
| Hipotecario | El usuario del estudio no ve el apartado de préstamos (ni vigentes). |
| Patagonia | Sin relevar: queda `sin_leer`. |

## Cómo se corre

```bash
cd "${CLAUDE_PLUGIN_ROOT:-.}" && node scripts/cuadro-marcha.js
```

| Flag | Qué hace |
|---|---|
| `--banco` | `todos` (default) o varios separados por coma: hoy `NACION`, `MACRO`, `PATAGONIA`, `PROVINCIA`, `GALICIA`. |
| `--cuit` / `--nombre` | Solo esa sociedad (nombre de la carpeta de la unidad). |
| `--entrar-con` | Galicia: sociedad cuyo usuario ve a todas las empresas (o `GALICIA_ENTRAR_CON` en el `.env`). Sin esto no entra. |
| `--salida` | Default `~/Documents/BVA-salidas/cuadro-marcha/` (o `BVA_SALIDAS_PATH`). |
| `--unidad` | Archiva en `[Sociedad]/03-Bancos y Conciliaciones/[BANCO]/Prestamos/`. |
| `--pendientes[=N]` | Solo lo que falta: saltea las sociedades leídas bien en los últimos N días (default 15) y las suma a la planilla con su fecha. Es lo que hay que correr después de un corte. |
| `--cierre=AAAA-MM-DD` | Capital e intereses pagados a esa fecha, un JSON por sociedad con el formato `prestamos` del config de `armar-balance` (`cierre-<fecha>/prestamos-<sociedad>.json`). Para revisar: no toca los Balances. |
| `--solo-extractos` | No entra a ningún banco: control contra los extractos (y `--cierre`) con lo último leído. |
| `--sin-extractos` | Saltea ese control. |
| `--relevar` | Guarda texto + captura de la pantalla de préstamos de cada empresa en `~/bva-inspeccion/` (para ajustar un banco). |
| `--ver` | Navegador visible. **Solo si el usuario lo pide.** |

Por banco: entra **una sola vez** (los bancos con login único muestran todas las
sociedades), recorre las empresas, las empareja con las carpetas de la unidad
(`lib/prestamos/sociedades.js`: Maestro + nombre de carpeta; si no puede, quedan
en `sin_sociedad` y se guardan en `_sin_sociedad/`; alias en
`~/.fisco-ar/prestamos-alias.json` = `{ "NOMBRE EN EL BANCO": "CUIT" }`), entra a
Préstamos y por cada préstamo vigente guarda:

- `[sociedad]_[banco]_prestamo-[nro]_cuadro-marcha_[AAAA-MM-DD].pdf` + `.csv` (Macro: plan de cuotas completo).
- Provincia no publica el plan de cuotas: `_detalle_` y `_cuotas_` (histórico) en PDF; el contrato mutuo se intenta y, si el banco falla, queda como aviso.

Al final escribe en la carpeta de salida:

- `cuadro-marcha-<fecha>.csv`: **una fila por sociedad y banco** (o por préstamo), con su estado.
- `cuadro-marcha-<fecha>-control-extractos.csv`: préstamos según los extractos depurados vs. el banco.
- `cuadro-marcha-<fecha>.json`: todo junto (se guarda después de cada sociedad).

### Excel con todos los préstamos en formato Macro

```bash
python3 scripts/cuadro-marcha-excel.py --cierre=AAAA-MM-DD --cuit=<CUIT>,<CUIT>
```

No entra a ningún banco: arma un solo Excel con las lecturas guardadas (las del script y las de Chrome). Es
lo que hay que entregar cuando piden el cuadro de marcha de varias sociedades. Hojas **Resumen** (un
préstamo por fila, capital al cierre), **Cuadro de marcha** (todas las cuotas con las columnas de Macro) y
**Estado por banco** (qué falta leer y qué préstamos de los extractos el banco no muestra). Amarillo =
calculado: BBVA y Santander no publican el plan. Si un control no cierra (cuotas que no suman, capital
distinto del que informa el banco) termina con error y lo dice en `controles_que_no_cierran`: no entregarlo.
Requiere `pip install openpyxl`.

Para un cierre, leer y armar **solo las sociedades que cierran ese mes**. La fuente de cada préstamo es la
pantalla del banco; los extractos son control.

Nunca pisa archivos; siempre cierra la sesión del banco. Si se corta (navegador, internet,
sesión vencida, pantalla del banco perdida) vuelve a entrar hasta 2 veces y sigue desde la misma sociedad; si el banco dice
que la sesión anterior sigue abierta, espera 10 minutos y prueba una vez más. Una clave rechazada
no se reintenta nunca.

### Estados

| Estado | Qué significa |
|---|---|
| `con_prestamos` | Leídos todos, con sus archivos. |
| `sin_prestamos` | **El banco dijo** que no tiene vigentes. Es el único estado que permite informar deuda 0. |
| `incompleta` | Hay préstamos (o algo) que no se pudo bajar entero. |
| `no_leida` | No se sabe. Volver a correr con `--pendientes`. |
| `no_figura` | El Maestro dice que opera con ese banco y el usuario no la ve. |
| `banco_no_cubierto` | El script no entra a ese banco: leer la pantalla con Claude in Chrome. |

Además, cada sociedad trae `terminados`: `ninguno` (lo dijo el banco), `hay` (falta el detalle: queda la
captura y lo que mandó el banco en el JSON), `no_lo_muestra` (el banco no tiene dónde verlos) o `sin_leer`.

### Qué mirar siempre y contarle al usuario

1. `resumen.cuotas_vencidas`: cuotas impagas al día de la lectura.
2. `resumen.sin_leer`: nunca decir "no tiene préstamos" de una sociedad de esta lista.
3. `resumen.control_extractos`: `el_banco_no_lo_muestra` (está en el extracto y la pantalla no lo lista),
   `banco_sin_leer` (hay préstamo en un banco que falta leer), `solo_en_banco`. `sin_debitos_recientes`
   = más de 45 días sin cuota: parece terminado, hay que conseguir el detalle.
4. `resumen.terminados`: `falta_el_detalle` y `segun_extractos` se piden al banco; `sin_leer` se informa como no revisado y `el_banco_no_los_muestra` como no comprobable en la pantalla.
5. Avisos `NO CIERRA` o `PLAN INCOMPLETO`: no usar ese préstamo sin mirar el PDF.

Con `--cierre`, si hoy no se pudo leer una sociedad se usa su última lectura buena (hasta 30 días) y
queda dicho en `revisar`.

Límites del cierre: el capital solo sale del plan de cuotas del banco (hoy Macro y Galicia). Los demás
préstamos quedan con `capital: null` y el total en `null`, salvo los que no pagaron ninguna cuota al
cierre (capital = importe acreditado), que es provisorio hasta tener el detalle del banco. El extracto no separa capital de interés. **No reemplazar con
este JSON un config que ya tenga saldos leídos a mano en BBVA, Santander, Galicia o Comafi**: usarlo
para completar y controlar.

## Estado por banco (17/12/2026)

| Banco | Estado |
|---|---|
| Nación (BNA+) | OK con la clave renovada el 17/12: 52 empresas por "Ambientes". Todavía no se vio un préstamo real: si lo hubiera, lo marca `incompleta` y falta relevar esa pantalla. NUNCA `page.goto` adentro: corta la sesión. |
| Macro | OK, 53 empresas. SALIR en una empresa vuelve al selector; en el selector cierra. Si queda una sesión abierta, el banco bloquea 10 min (`sesion_activa`). A veces responde "Actualmente no es posible realizar esta operación" y deja solo el cartel: `pantalla_perdida`, vuelve a entrar solo. Plan de cuotas sin descarga: PDF de la pantalla + CSV, más tasa, monto original y fecha de alta de la solapa Detalle. |
| Patagonia | **Clave vencida** (sigue así el 17/12): no correrlo hasta renovarla. 5 empresas (con CUIT). Lee la tabla de préstamos, pero todavía no se vio una fila real: cotejar con el PDF. Una de ellas: `sin_funcionalidad` (no tiene contratada la consulta). |
| Provincia | OK, una sola empresa. Sin plan de cuotas online; contrato mutuo da error 500 del banco. |
| Hipotecario | Sin navegación: el usuario del estudio no tiene sección de préstamos. |
| Galicia | OK, 58 empresas con un solo login (`--entrar-con`). Lee los datos que el banco manda en JSON: saldo, tasa y plan completo con capital, interés e IVA, más el PDF del banco. No trae la fecha de otorgamiento (sale del extracto). En el menú del préstamo también está "Pagar": el script solo toca "Mostrar detalle". La clave vence por empresa: si el usuario general la tiene vencida en una, prueba UNA vez el usuario propio de la sociedad (lista A-C) y no repite mientras la planilla de claves no cambie; si tampoco entra, queda `no_leida` (no es "sin préstamos"). |
| BBVA, Comafi, Santander | Sin navegación: bloquean el navegador automatizado. Scripts para la sesión abierta por la persona: `navegador/prestamos-bbva.js` y `navegador/prestamos-santander.js`, en tandas de 10; Comafi muestra todas las empresas juntas en Consolidado → Empresas Relacionadas. Lo leído se guarda como `cuadro-marcha-<fecha>.json` en la carpeta de salida (mismo formato, con `saldos` por pago; en Santander, también `datos.desglose_proxima_cuota` = `{ capital, interes, iva }`, que permite separar el IVA; estados extra: `no_figura` y `sin_seccion`) y el script lo toma solo. Leerlos con Claude in Chrome; lo que figure en los extractos sale igual en el control. |

Para sumar un banco: `lib/prestamos/<banco>.js` (ver `lib/prestamos/index.js`) y relevar con `--relevar`.

## Errores

`empresa_equivocada` = el banco no confirmó que abrió la sociedad pedida, así que no se leyó nada.

Cada error trae `code` y `que_hacer`: `credenciales_invalidas` y `bloqueado` no se reintentan;
`sesion_activa` = esperar 10 minutos; `clave_vencida` la cambia una persona; `sin_conexion` =
se cortó internet o la PC se suspendió (mantenerla despierta en corridas largas);
`sin_relevar` = la pantalla de préstamos tiene algo que el script no sabe leer (se guarda la
captura igual).
