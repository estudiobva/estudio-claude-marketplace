# estudio-claude-marketplace

Marketplace de plugins de Claude Code del Estudio BVA. Cada carpeta es un plugin:
un script de Playwright y la skill que lo usa.

| Plugin | Qué hace |
|---|---|
| `setup-bva` | Prepara la computadora: programas, marketplace, dependencias, `.env` y diagnóstico. Avisa al abrir Claude si falta algo. |
| `planes-facilidades-arca` | Releva los planes de facilidades de pago en Mis Facilidades (ARCA). |
| `conciliacion-ncr` | Concilia el Portal IVA contra las NCR de Suizo y Monroe y las saca del Libro Compras. |
| `clasificacion-compras` | Clasifica las compras del mes (sin NCR) con el Maestro de Proveedores: cuenta y rubro del EERR, resumen por rubro y proveedores pendientes. |
| `portal-iva-vulcamoia` | Vuelca los zips del Libro IVA Digital (Portal IVA) en los `input_portal` COMPRAS y VENTAS de Vulcamoia: detalle, clasificación de proveedores con su padrón, Resumen por Clasificación y Control con Portal IVA que tiene que dar 0. Skill de Melina. No entra a ARCA. |
| `correos-organismos` | Releva el correo electrónico declarado de cada sociedad en ARCA (Sistema Registral y Domicilio Fiscal Electrónico) y ARBA, y arma un Excel con lo declarado, lo que hay que revisar y lo que falta. AGIP queda a mano. Solo lectura. |
| `anticipos-sct` | Releva los anticipos de Ganancias y Bienes Personales en el SCT (ARCA), con capital e intereses. |
| `deudas-ddjj-sct` | Controla en el SCT (ARCA) las deudas que no son anticipos y las DDJJ pendientes de presentación, en un Excel consolidado. |
| `deudas-arba` | El mismo control en ARBA: deuda por objeto (IIBB, agente de retención y percepción, inmobiliario), DDJJ sin presentar, declarado contra pagado como agente período por período, meses sin DDJJ de anticipo de IIBB y estado oficial del agente, en un Excel consolidado. AGIP queda a mano. Solo lectura. |
| `dfe-arba` | Revisa la bandeja del Domicilio Fiscal Electrónico de ARBA de cada sociedad: intimaciones, notificaciones y avisos, con fechas de notificación y lectura, sin abrir ninguna. Cruza además el Maestro de Sociedades con la planilla de claves. Excel consolidado. Solo lectura. |
| `f931-descarga-arca` | Baja los F.931 presentados desde Declaración en Línea (ARCA), un PDF por período, con login automático desde la planilla de claves. |
| `f931-sueldos` | Completa el cuadro de sueldos de la sociedad con los F.931 en PDF (301, 302, 351/352 sin restar retenciones, L.R.T. total a pagar, nómina, Remun. con ART y 028). |
| `bancos-bva` | Descarga extractos bancarios del home banking de empresas (9 bancos), los renombra y los archiva por sociedad, banco y año. Con `cuadro-marcha.js` baja el plan de cuotas de los préstamos vigentes (hoy Macro, Nación, Patagonia, Provincia y Galicia; BBVA, Santander y Comafi por Chrome) y lo controla contra los extractos de todos los bancos y arma un Excel único en el formato de Macro. |
| `portal-iva-descarga` | Baja del Portal IVA (ARCA) el Libro IVA Compras y Ventas del período, en Excel, y los archiva en la carpeta IVA del mes. |
| `ddjj-iva` | Lee las DDJJ de IVA (F.2051) ya presentadas de un rango de meses: vista previa en PDF e importes de la determinación (débito, crédito, saldos y retenciones) en JSON, y archiva el PDF en la carpeta IVA del mes si falta. Solo lectura. |
| `zetti-subdiario-iva-ventas` | Baja de Zetti (T&S Web) el Subdiario de IVA Ventas (5.6.5) del mes, en Excel ordenado por tipo de comprobante, y lo archiva en la carpeta IVA del mes. Login automático. |
| `zetti-subdiario-iva-compras` | Baja de Zetti (T&S Web) el Subdiario de IVA Compras (5.6.4) del mes, con el formato de la solapa "Compras Zetti" del papel de trabajo, y lo archiva en la carpeta IVA del mes. Login automático. |
| `tys-gastos-varios` | Baja de Zetti (T&S Web) el reporte 4.5.2 GAVA - Gastos Varios, lo resume por concepto y mes y lo cruza con el EERR. Login automático. |
| `cruze-zetti-portaliva-ventas` | Circuito completo de ventas del mes: Portal IVA → Zetti → hojas del papel de trabajo → cruze con las diferencias. |
| `cruce-ventas-3-fuentes` | Ventas del mes desde tres fuentes: Mis Comprobantes emitidos (ARCA), Portal IVA y Zetti 5.6.5, archivadas en la carpeta IVA, y el cruce de las tres con las diferencias explicadas (falta en una fuente, importe distinto, corrimiento de fecha, corte de mes). No toca el papel de trabajo. Login automático. |
| `papel-trabajo-compras` | Circuito completo de compras del mes: Libro Compras actual del Portal IVA (sin NCR) → Zetti → servicios y NCR controlados → cruce, clasificación por proveedor y cuadro de prorrateo en el mismo papel de trabajo. Necesita Excel. |
| `papel-de-trabajo-liquidacion-de-iva` | Etapa 2 del papel de trabajo, de punta a punta con un script de Playwright sobre el mismo papel de la etapa de ventas: Compras Zetti (5.6.4) y Compras portal iva, cruce compras con observaciones, facturas de AySA/EDESUR/METROGAS agregadas con su alícuota, clasificación de proveedores con el Maestro y cuadro resumen de compras con SUMIFS y control. Solo Python y Playwright, no necesita Excel. |
| `facturacion-arca` | Emite facturas de servicios en Comprobantes en Línea (ARCA) para cualquier emisor desde la planilla mensual: validar, dry-run y emisión con código. **Escribe en ARCA.** |
| `armado-eerr` | Arma y actualiza los EERR mensuales (ventas y compras del Portal IVA imputadas con el Maestro, IIBB de la DJ de ARBA, sueldos del F.931, IVA prorrateo, S&H y publicidad del papel de trabajo). Completa solo lo vacío, deja el registro en la hoja Armado y crea el EERR del ejercicio nuevo. Necesita Excel. |
| `auditor-eerr` | Audita los EERR 2026 con 21 controles contra Portal IVA, Zetti, F.931, DJ de ARBA, NCR, el Maestro de Proveedores y el papel de trabajo, y documenta los hallazgos en la hoja Auditorias del mismo EERR (Pendiente/Resuelto/Aprobado). Necesita Excel. |
| `armar-balance` | Libro de Balance (EECC) prototipo por sociedad: los cuatro estados, Nota 2 y Anexos 1–3 con fórmulas y comparativo del ejercicio anterior; `pub-descarga` baja de PUB (ARCA) el balance presentado. Los configs por sociedad viven en la unidad (`EERR 2026/Config Balance`). |
| `papel-trabajo-automatico` | Arma el papel de trabajo unificado de liquidaciones (IVA, IIBB y tasa municipal) de los meses ya presentados desde las fuentes oficiales (libros del Portal IVA, Maestro de Proveedores, DDJJ de IVA y DJ de ARBA) y lo guarda aparte como `... - AUTOMATICO.xlsx`, sin tocar el del equipo. Solo Python. |
| `recibo-pyp-quilmes` | Baja de ARQui (Quilmes) el recibo actual de Publicidad y Propaganda (marquesinas) de cada sociedad, controla CUIT y cuenta, lo archiva en la carpeta TSH del mes y resume importe y vencimiento. Login automático. |
| `ddjj-sshh-quilmes` | Controla en ARQui Quilmes la DDJJ mensual de Seguridad e Higiene de cada sociedad (actividad 477320) contra el papel de trabajo y la DJ de IIBB de ARBA, avisa las que faltan con el monto a declarar y archiva la boleta en la carpeta TSH del mes. Login automático. |
| `constancias-anticipo-arba` | Baja de ARBA (Reimpresión > Constancia anticipo) las constancias de las DDJJ de anticipo de IIBB ya presentadas de cada sociedad, con el detalle de bases e impuesto determinado, y las archiva en la carpeta IIBB del mes con el nombre que ya usa el equipo. Login automático con la CIT. |
| `deducciones-arba` | Deducciones de IIBB que ARBA no toma en la DJ de anticipo: percepciones bancarias sin número y SIRTAC con liquidación repetida. Baja el ZIP de deducciones y el Archivo de deducciones de la DJ, arma los lotes de modificación (M) que ARBA acepta y el Excel de no tomadas, y los archiva en la carpeta del mes. Login automático con la CIT. No sube los lotes. |
| `saldos-farmacias-iva-iibb` | Arma los saldos de IVA (F.2051) e IIBB (ARBA, AGIP o CM03) del mes de cada sociedad para la planilla FARMACIAS SALDO del SharePoint, con controles y DJ faltantes, y deja las DDJJ listas para subir a la carpeta DDJJ IVA-IIBB del mes. Solo lee la unidad. |
| `papel-trabajo-liquidacion-iibb` | Etapa 1 del papel de trabajo de ventas (TSH / IIBB) con un script de Playwright, para el mes en curso (Libro IVA Ventas del borrador) o períodos cerrados (DDJJ presentada): Zetti 5.6.5, Libro IVA Ventas y Mis Comprobantes en la carpeta del mes, papel con depurado y cuadro resumen, y cruce de las tres fuentes separando corrimientos y cortes de mes de las diferencias reales. |

## Instalación

**En Windows (el equipo):** doble clic en `Instalar Claude BVA.cmd`, en la unidad
compartida > `0 - ESTUDIO - 00000000000/999 - AUTOMATIZACION Y PROCESOS/automatizacion_bva/setup/`. Instala los
programas, el marketplace, todos los plugins y sus dependencias, y arma el `.env`.
Requisitos y paso a paso en [setup-bva/README.md](setup-bva/README.md).

**A mano (Mac o para desarrollar):** el repo es privado, hace falta acceso a
`estudiobva/estudio-claude-marketplace` y estar logueado en GitHub (`gh auth login`).

```
/plugin marketplace add estudiobva/estudio-claude-marketplace
/plugin install setup-bva@estudiobva-skills
/plugin install <plugin>@estudiobva-skills        # uno por cada plugin de la tabla
```

Después, y después de cada actualización: `node scripts/dependencias.js` y
`node scripts/configurar.js` desde la carpeta de `setup-bva` (o pedirle a Claude
"revisá el setup del estudio"). Las credenciales van en `~/.fisco-ar/.env`, fuera
del plugin, así que las actualizaciones no lo tocan.

Para actualizar: `/plugin marketplace update estudiobva-skills` (con `setup-bva`
queda en automático).

## Agregar un plugin

1. Carpeta nueva con `.claude-plugin/plugin.json`, `skills/<nombre>/SKILL.md`,
   `scripts/`, `lib/`, `package.json`, `.env.example` y `README.md`.
2. Sumarlo a `plugins` en `.claude-plugin/marketplace.json` con
   `"source": "./<carpeta>"`.
3. En la skill, correr los scripts con `cd "${CLAUDE_PLUGIN_ROOT:-.}" && ...`.
4. Si necesita otra dependencia de npm o Python, declararla en `package.json` /
   `requirements.txt`: `setup-bva` las instala solo con eso.
5. Subir el cambio en una rama propia y mergear por PR (nunca directo a `main`).
