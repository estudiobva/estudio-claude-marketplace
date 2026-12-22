# bancos-bva

Plugin de Claude del Estudio BVA para los extractos bancarios, con la misma
estructura que **fisco-ar**: scripts de Playwright + skills que los usan.

| Skill | Qué hace |
|---|---|
| `bancos-setup` | Instala Playwright/Chromium y corre el diagnóstico (`scripts/doctor.js`). |
| `cuadro-marcha-prestamos` | Cuadro de marcha (plan de cuotas) de los préstamos vigentes de todas las sociedades, banco por banco (`scripts/cuadro-marcha.js`), con estado por sociedad, aviso de cuotas vencidas, control contra los extractos, capital a la fecha de cierre y un Excel con todos los préstamos en el formato de Macro (`scripts/cuadro-marcha-excel.py`). |
| `inversiones-galicia` | Extractos mensuales de inversiones (FCI FIMA) de Galicia: posición de fin de mes por fondo y suscripciones/rescates (`scripts/inversiones-galicia.js`), archivados en `03-Bancos y Conciliaciones/FCI/GALICIA/[AAAA]/`. |
| `fci-cuadro-banco` | Cuadro mensual de FCI de una sociedad SOLO desde los resúmenes de inversiones (Galicia), de cuenta custodia (BBVA) y de Comafi Fondos: saldo inicial, compras, rescates, rendimiento, saldo final y cuotapartes, hoja Cuotapartes (movimiento en cantidades y composición al cierre a costo, PEPS), con controles y DRIVE - FCI de SOY solo como control (`scripts/fci/fci_banco.py`, Python). |
| `inversiones-bbva` | Resúmenes mensuales de cuenta custodia (FCI FBA) de BBVA: saldos de cuotapartes con cotización y compras/ventas del mes. La persona entra a BBVA en su Chrome y Claude corre `navegador/inversiones-bbva-*.js` con Claude in Chrome; `scripts/archivar-inversiones-bbva.js` los archiva en `03-Bancos y Conciliaciones/FCI/BBVA/[AAAA]/`. |
| `descarga-extractos-bancarios` | Login al home banking de empresas, descarga, renombrado y archivado en `~/Documents/BVA-salidas/extractos/[Sociedad]/[BANCO]/[AAAA]/` (con `--unidad`, en `03-Bancos y Conciliaciones/[BANCO]/[AAAA]/`). |

```bash
npm install
node scripts/doctor.js
node scripts/extractos-banco.js --nombre="<sociedad>" --banco=todos --desde=202601 --hasta=202606
```

- Bancos con login: Galicia, Comafi, Santander, Hipotecario, Macro, Nación,
  BBVA, Patagonia, Provincia (`lib/bancos/`). Estado real de cada uno: ver abajo.
- Credenciales: `Claves_Bancos.xlsx` (cifrado) vía el mismo `.env` de fisco-ar
  (`~/.fisco-ar/.env`). Ningún script imprime claves.
- Unidad compartida: se detecta sola en Windows (`I:\`) y Mac (Google Drive).

Estructura:

```
.claude-plugin/   plugin.json
lib/              motor (bancos/, prestamos/, extractos.js, claves-bancos.js, rutas-bva.js, + vendorizados de fisco-ar)
scripts/          extractos-banco.js, validar-ingreso.js, archivar-descargas.js, cuadro-marcha.js, cuadro-marcha-excel.py, inversiones-galicia.js, archivar-inversiones-bbva.js, banco-login.js, claves-bancos.js, doctor.js, control.js
skills/           bancos-setup, cuadro-marcha-prestamos, descarga-extractos-bancarios, inversiones-galicia, inversiones-bbva, fci-cuadro-banco
scripts/fci/      fci_banco.py (cuadro FCI desde el banco), fci_rendimiento.py (lector de DRIVE - FCI, solo control)
navegador/        inversiones-bbva-capturar.js, inversiones-bbva-lote.js, inversiones-bbva-estado.js, inversiones-bbva-bajar.js (corren en Chrome con Claude in Chrome)
```

## Salida

`~/Documents/BVA-salidas/extractos/[N] - [Sociedad] - [CUIT]/[BANCO]/[AAAA]/[sociedad]_[banco]_[AAAA-MM]_mensual.pdf`
(`--salida` o `BVA_SALIDAS_PATH`). Con `--unidad`, directo en la unidad compartida:
`[Sociedad]/03-Bancos y Conciliaciones/[BANCO]/[AAAA]/`. Nunca pisa: si el contenido ya
está lo saltea, si hay otro distinto con el mismo nombre agrega `_2`.

## Ingreso validado (19/11/2026, `validar-ingreso.js`)

`node scripts/validar-ingreso.js` prueba una vez el login de cada banco (Galicia: cada
sociedad), oculto, cierra la sesión y deja `~/Documents/BVA-salidas/extractos/ingreso-bancos.json`
con la vía de cada uno. Los bancos `chrome` se bajan por **Claude in Chrome**: la persona
entra en su Chrome (usuario, claves y captcha a mano), Claude navega y descarga, y
`archivar-descargas.js` renombra y archiva desde Descargas igual que el script.

| Banco | Resultado | Vía |
|---|---|---|
| Macro | Entra | script |
| Nación | Entra | script |
| Provincia | Entra | script |
| Hipotecario | Entra (el primer intento, la página de login no cargó en 45 s) | script |
| Comafi | Captcha de Cloudflare | **Claude in Chrome** |
| BBVA (Francés) | Queda en "Verificando tus credenciales" (antibots de Akamai) | **Claude in Chrome** |
| Santander | `ERR_HTTP2_PROTOCOL_ERROR` al abrir el login | **Claude in Chrome** |
| Patagonia | "Existe otra sesión activa para el mismo usuario" | revisar (validar de nuevo cuando nadie lo use) |
| Galicia | Por sociedad: 2 entran, 44 "Tu clave está vencida", 4 rechazadas, 10 sin datos en el Excel. **03/12/2026: era la lista equivocada** (ver abajo) | script |

## Claves de Galicia (03/12/2026)

El bloque Galicia de `Claves_Bancos.xlsx` tiene **dos listas lado a lado que no están
alineadas por fila**: A–C sin encabezado (nombre completo / usuario / clave) y D–F
("Sociedades / USUARIO / CONTRASEÑA"). Hasta la 0.4.0 se leía solo D–F, cuyos usuarios están
vencidos (de ahí las "44 claves vencidas"). Desde la 0.5.0 `lib/claves-bancos.js` usa **A–C**
(el nombre de la columna A se empareja con el CUIT por el Maestro) y D–F queda de respaldo; la
credencial informa `lista: 'A-C' | 'D-F'`. Prueba del 03/12 con las 10 sociedades que cierran
el 30/11: 9 entran a su empresa, 1 con el usuario bloqueado. Filas de A–C sin CUIT (nombre que
el Maestro no reconoce) van por alias en `~/.fisco-ar/prestamos-alias.json`.

## Inversiones de Galicia (FCI)

`node scripts/inversiones-galicia.js --cuit=<CUIT> --desde=202508 --hasta=202607 --unidad`
baja por mes el "Extracto de inversiones" (Cuentas → Resúmenes y extractos → Inversiones):
posición de fin de mes por fondo y suscripciones/rescates. Ver la skill `inversiones-galicia`.

Cambio de empresa (0.6.2, 03/12/2026): el encabezado de Galicia corta los nombres largos en el
medio ("SOY MAGA SOL BER...COMANDITA SIMPLE"); se toma como cambiada si coinciden el principio y
el final con la empresa elegida. Antes daba `empresa_no_encontrada` aunque el banco sí cambiaba.


## Cuenta custodia de BBVA (FCI)

BBVA bloquea el ingreso automatizado, así que no hay script oculto: la persona entra a BBVA net cash
en su Chrome (Inversiones → Resúmenes) y Claude corre `navegador/inversiones-bbva-lote.js` (todas las
empresas) o `inversiones-bbva-capturar.js` (una) en esa pestaña, y `inversiones-bbva-bajar.js` en la pestaña
de `bbva.docuprint.com`; después `node scripts/archivar-inversiones-bbva.js --unidad`. Cada PDF es un mes
calendario completo con saldos de cuotapartes, cotización y compras/ventas. Ver la skill `inversiones-bbva`
y `navegador/LEEME-inversiones-bbva.md`.

## Cuadro FCI desde el banco (0.7.0, 03/12/2026)

`python3 scripts/fci/fci_banco.py --cuit <CUIT> --desde AAAAMM --hasta AAAAMM` arma el cuadro mensual
de FCI con los PDF de `FCI/GALICIA`, `FCI/BBVA` y, desde 0.9.0, `FCI/COMAFI` (reporte global de Comafi Fondos, que se baja a mano) (desde 0.7.1 los resúmenes de inversiones se guardan en la carpeta FCI de la sociedad, junto al cuadro). Regla: el FCI sale solo del
resumen de inversiones/custodia, nunca del extracto de cuenta corriente; si falta, ese banco queda sin
datos y se avisa. DRIVE - FCI (SOY) solo como control. Requiere `pip install openpyxl pdfplumber`.
Ver la skill `fci-cuadro-banco`.

## Estado por banco (primera corrida real, 28-29/09/2026)

Ningún banco tiene todavía descarga automática (`descargar()` en su adaptador): el
script loguea y después la navegación se hace en la ventana (a mano o con
`--control` + `scripts/control.js`).

| Banco | Login | Descarga | Detalle |
|---|---|---|---|
| Macro | OK | OK con `--control` | Selector de empresa: el clic va al botón `#section0_repeatN_actionButtonVerify` (tapa el texto). Cuenta → menú oculto `#menuTableWidget<id> #menu_resumenes`. Filas `a#collectionTable1022_DETAIL` (id repetido: `--n`). El PDF se llama `Resumen.pdf` (sin período). Hay que esperar ~6 s entre descargas (la página recarga). Online solo 13 meses. |
| Nación (BNA+) | OK | OK con `--control` | Cambio de empresa: `#loggedUserMenu` → Ambientes. Cuenta → Más opciones → `[id='account.last.summary.title.label']` → Mostrar más → `#downloadPDFPeriodN`. La "fecha de emisión" de la lista **no** mapea fijo al mes: hay que leer el PERIODO dentro del PDF. La sesión vence a los pocos minutos sin actividad. |
| BBVA (Francés) | **Bloqueado** | — | El formulario se completa (se arregló que la página vaciaba "Código de empresa" al inicializar). Al enviar, `POST aso-live-senda.bbva.com.ar/TechArchitecture/mx/grantingTicket/V02` responde **403** con una página HTML "Algo salió mal — Reference ID: 0.xxxxxxxx.<epoch>.xxxxxxxx" (formato de bloqueo de Akamai), antes de validar la clave. Idéntico con y sin `?260828` en la URL (`BVA_IGNORAR_LINK_EXCEL=1` fuerza la del adaptador). La pantalla queda en "Verificando tus credenciales". |
| Comafi | **Bloqueado** | — | Cloudflare Turnstile. El script ahora lo detecta y espera a la persona, pero el widget responde "La verificación falló" aun tildado a mano. |
| Galicia | Rechazado | — | "Los datos ingresados son incorrectos" con el login de la sociedad probada. Probablemente el dato del archivo de claves: confirmarlo entrando a mano. No se reintenta. |
| Santander | Frenado | — | "Tu contraseña venció": postergar vuelve al login. Hay que renovar la clave. |
| Hipotecario | OK | **Sin resolver** | Selector de empresa por CUIT (`[id='<cuit>']`). La UI nueva no muestra sección de resúmenes: solo Últimos movimientos con "Elegir fecha" y "Descargar". Falta saber dónde están los resúmenes oficiales. |
| Patagonia | Sin probar | — | Ninguna sociedad probada lo tiene. Segundo paso del login nunca visto. |
| Provincia | Sin probar | — | Ninguna sociedad probada lo tiene. |

El motor común (`lib/bancos/comun.js`) ahora: usa el link de `Claves_Bancos.xlsx` si es del
mismo host que el adaptador; revisa y rellena los campos que la página vacía; detecta
captchas (Turnstile, reCAPTCHA, hCaptcha) y los deja a la persona — **nunca** los resuelve
solo ni con servicios externos.
