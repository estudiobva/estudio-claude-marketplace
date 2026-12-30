#!/usr/bin/env python3
"""Libro de Balance (EECC) de una sociedad — prototipo (cierre del config "cierre", por defecto 30/11/2026).

Uso: armar_balance.py <salida.xlsx> <config.json>   (acepta también el formato viejo <EERR.xlsx> <salida> <config>, sin leer el EERR)
La config (config/<sociedad>.json) trae los datos de la sociedad y el comparativo del balance legalizado anterior
(si ya está transcripto); sin comparativo, esa columna queda vacía y marcada como pendiente.
NO lee el EERR (02/12/2026): ventas, IIBB, IVA prorrateo, Seguridad e Higiene y Publicidad salen del papel de
liquidaciones del equipo; si le falta el mes, del AUTOMATICO (celda amarilla); si el mes no está en ningún papel de
liquidaciones, del papel de trabajo mensual (celda naranja). Compras: papel mensual o libro del mes con el Maestro.
"""
import re
import sys
import collections
from datetime import datetime, date
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter as L

OUT, CFGP = (sys.argv[2], sys.argv[3]) if len(sys.argv) > 3 else (sys.argv[1], sys.argv[2])
import os
import json
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import alquileres
import fuentes
import version

CFG = json.load(open(CFGP, encoding="utf-8"))
# Cierre del ejercicio (config "cierre" AAAA-MM-DD; por defecto 30/11/2026) → meses, fechas y textos
_C = date.fromisoformat(CFG.get("cierre", "2026-11-30"))
_MES = [((_C.year * 12 + _C.month - 1 - k) // 12, (_C.year * 12 + _C.month - 1 - k) % 12 + 1) for k in range(11, -1, -1)]
fuentes.configurar(CFG["cuit"], meses=[f"{y}{m:02d}" for y, m in _MES])
fuentes.FCI_ALIAS = CFG.get("fci_alias") or [CFG["nombre"]]
fuentes.SIN_NCR = bool(CFG.get("sin_ncr"))
SOC = CFG["razon_social"]
CORTO = CFG["nombre"]
CUIT = fuentes.CUIT_FMT
REG = CFG.get("registro") or "[a completar]"
CIERRE, CIERRE_ANT = _C.strftime("%d/%m/%Y"), _C.replace(year=_C.year - 1).strftime("%d/%m/%Y")
A_ACT, A_ANT = str(_C.year), str(_C.year - 1)
EJ_NRO = CFG.get("ejercicio_nro") or "[a completar]"
COMP = CFG.get("comparativo") or {}
SIN_COMP = "Pendiente: falta el balance legalizado anterior" if not COMP else ""
MESES = [f"{m:02d}-{y}" for y, m in _MES]

NUM = '#,##0.00;(#,##0.00);"-"'
AZUL = PatternFill("solid", fgColor="1F3864")
GRIS = PatternFill("solid", fgColor="D9D9D9")
CELESTE = PatternFill("solid", fgColor="DDEBF7")
AMARILLO = PatternFill("solid", fgColor="FFF2CC")
BLANCO_B = Font(bold=True, color="FFFFFF")
B = Font(bold=True)
TIT = Font(bold=True, size=13)
NOTA = Font(italic=True, size=9, color="595959")
fino = Side(style="thin", color="A6A6A6")
CAJA = Border(top=fino, bottom=fino, left=fino, right=fino)
ARRIBA = Border(top=Side(style="thin"))

wb = openpyxl.Workbook()
wb.remove(wb.active)


def hoja(nombre, titulo, anchos):
    ws = wb.create_sheet(nombre)
    ws["A1"] = f"DENOMINACIÓN DE LA SOCIEDAD: {SOC}   ·   CUIT {CUIT}"
    ws["A2"] = f"EJERCICIO FINALIZADO EL: {CIERRE}   ·   Nº de registro DPPJ: {REG}"
    ws["A3"] = titulo
    ws["A3"].font = TIT
    ws["A1"].font = ws["A2"].font = Font(size=9)
    for i, w in enumerate(anchos, 1):
        ws.column_dimensions[L(i)].width = w
    ws.sheet_view.showGridLines = False
    return ws


def encabezado(ws, fila, textos):
    for i, t in enumerate(textos, 1):
        c = ws.cell(fila, i, t)
        c.font, c.fill, c.border = BLANCO_B, AZUL, CAJA
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[fila].height = 30


def num(c):
    c.number_format = NUM


def total(ws, fila, ncols):
    for i in range(1, ncols + 1):
        c = ws.cell(fila, i)
        c.font, c.fill, c.border = B, GRIS, CAJA


def entrada(c):
    c.fill = AMARILLO


# ---------------------------------------------------------------- papel de liquidaciones (no el EERR)
LIQ, LIQ_NOTAS = fuentes.liquidaciones()
COLOR_AUTO = PatternFill("solid", fgColor="FFFF00")   # salió del papel AUTOMATICO
COLOR_TRAB = PatternFill("solid", fgColor="F4B084")   # salió del papel de trabajo mensual (mes sin papel de liquidaciones)


_HOY = date.today(); _MA = _HOY.year * 12 + _HOY.month - 2  # mes anterior al actual
ULT_DATO = CFG.get("ultimo_mes_con_datos") or f"{_MA // 12}{_MA % 12 + 1:02d}"  # último mes con fuentes en la unidad
HASTA = int(CFG.get("meses_cargados", sum(1 for y, m in _MES if f"{y}{m:02d}" <= ULT_DATO)))


def meses_eerr(nombre, hasta=HASTA, quitar=()):
    """Valores del papel de liquidaciones (equipo → AUTOMATICO → papel de trabajo). Ya no lee el EERR."""
    v = LIQ.get(nombre, [None] * 12)
    return [(v[i] if i < hasta and MESES[i] not in quitar and isinstance(v[i], (int, float)) else None) for i in range(12)]


COLOR_FALTA = PatternFill("solid", fgColor="F8CBAD")  # mes con ventas pero sin el dato en ningún papel


def _mes_con_ventas(i, nombre=None):
    """El mes está liquidado: tiene ventas o, para las líneas de ventas, hay un mes posterior con ventas."""
    hay = lambda k: any(isinstance(LIQ.get(c, [None] * 12)[k], (int, float)) and LIQ[c][k] for c in ("Ventas gravadas", "Ventas exentas y no gravadas"))
    return any(hay(k) for k in range(i, HASTA))  # hay ventas ese mes o en uno posterior: el mes ya se liquidó


def pintar_origen(nombre_liq, fila_rr):
    """Pinta las celdas que no salieron del papel de liquidaciones del equipo (y en rojo las que faltan)."""
    for i, (o, _) in enumerate(fuentes.LIQ_ORIGEN.get(nombre_liq, [])[:HASTA]):
        if LIQ.get(nombre_liq, [None] * 12)[i] is None and _mes_con_ventas(i, nombre_liq):
            rr.cell(fila_rr, 2 + i).fill = COLOR_FALTA
        elif o == "AUTOMATICO":
            rr.cell(fila_rr, 2 + i).fill = COLOR_AUTO
        elif o == "TRABAJO":
            rr.cell(fila_rr, 2 + i).fill = COLOR_TRAB


def obs_origen(nombre_liq):
    o = fuentes.LIQ_ORIGEN.get(nombre_liq, [])[:HASTA]
    a = [MESES[i] for i, x in enumerate(o) if x[0] == "AUTOMATICO"]
    t = [MESES[i] for i, x in enumerate(o) if x[0] == "TRABAJO"]
    v = LIQ.get(nombre_liq, [None] * 12)
    f_ = [MESES[i] for i in range(HASTA) if v[i] is None and _mes_con_ventas(i, nombre_liq)]
    return ((f"AUTOMATICO (amarillo): {', '.join(a)}. " if a else "") + (f"Papel de trabajo mensual (naranja): {', '.join(t)}. " if t else "")
            + (f"Sin dato en ningún papel (rojo): {', '.join(f_)}. " if f_ else ""))


SIN_FALTA = set()   # (fila, mes) que va vacío a propósito: no se pinta en rojo


# Cuenta municipal habilitada durante el ejercicio (config "tasas_desde": {tasa: AAAAMM}): los meses anteriores no llevan boleta
TASAS_DESDE = CFG.get("tasas_desde") or {}
for _t, _d in TASAS_DESDE.items():
    if _t not in ("Seguridad e Higiene", "Publicidad", "Marquesinas") or not (isinstance(_d, str) and len(_d) == 6 and _d.isdigit() and 1 <= int(_d[4:]) <= 12):
        raise SystemExit(f"tasas_desde: {_t!r}: {_d!r} no es una tasa (Seguridad e Higiene, Publicidad, Marquesinas) con su mes AAAAMM")


def _sin_boleta(concepto, i):
    if fuentes.MESES_AAAAMM[i] < TASAS_DESDE.get(concepto, ""):
        return True
    return concepto == "Publicidad" and BOL["trimestral"] and int(fuentes.MESES_AAAAMM[i][4:]) % 3 != 0


def pintar_nivel(fila_rr, i, nivel):
    """Regla de colores (03/12/2026), igual para toda línea: fuente principal sin color, primer respaldo AMARILLO,
    segundo respaldo NARANJA, sin dato en ninguna fuente ROJO."""
    f_ = {2: COLOR_AUTO, 3: COLOR_TRAB, 0: COLOR_FALTA}.get(nivel)
    if f_:
        rr.cell(fila_rr, 2 + i).fill = f_


# Intereses de préstamos pagados en el mes (pantalla del banco / extracto), sin IVA, percepciones ni seguro: config "prestamos"
PRES = CFG.get("prestamos") or {}
PRES_CUOTAS = PRES.get("cuotas", [])
PRES_INT = [round(sum(x["interes"] or 0 for x in PRES_CUOTAS if x["fecha"][:7].replace("-", "") == m), 2) for m in fuentes.MESES_AAAAMM]
ALQ = fuentes.configurar_alquileres()
COMPRAS_V, ORIGEN, COMPARACION = fuentes.compras_por_concepto()
alquileres.asignar_pv(ALQ["grupos"], fuentes.DETALLE_COMPRAS, fuentes.MESES_AAAAMM)
fuentes.CUIT_LOCADORES.update(c for g in ALQ["grupos"] for c in g["cuits"])
MATR, MATR_NOTAS = fuentes.matricula_tys()
SINDM, SIND_POR, SIND_NOTAS = fuentes.sindicatos_mes()
MUNIM, MUNI_NOTAS = fuentes.municipal_mes()
GBM, GB_CUBRE, GB_POR, GB_NOTAS = fuentes.gastos_bancarios()
# Intereses por descubierto (17/12/2026): de los mismos extractos. Las facturas del banco (comisión + interés) se excluyen
DESM, _, DES_POR, DES_NOTAS = fuentes.intereses_descubierto()
FACT_BCO, FACT_BCO_QUEDAN = fuentes.facturas_banco_en_extracto(COMPRAS_V, GB_CUBRE)
TARJ = fuentes.tarjetas_tys()
# Rendimiento FCI (03/12/2026): sale SOLO del Cuadro FCI banco (resumenes de inversiones de Galicia y custodia de BBVA).
FCIB_REND, FCIB_ARCH, FCIB_VINC, FCIB_SALDOS = fuentes.fci_banco()
SIND = fuentes.sindicatos_tys()
BOL = fuentes.boletas_tasas(HASTA)  # Seguridad e Higiene, PyP y Marquesinas: boletas en PDF (reunión 15/12/2026)
PAPEL_PYP = fuentes.papel_pyp()
# control de lo que el Balance copia del EERR contra el papel de liquidaciones (concepto del Balance -> etiqueta del papel)
CTRL_PAPEL = {"Ventas exentas y no gravadas": "Ventas exentas", "Ventas gravadas": "Ventas gravadas", "IIBB": "IIBB",
              "IVA Prorrateo": "IVA Prorrateo", "Seguridad e Higiene": "Seguridad e Higiene"}
PAPEL_EERR = fuentes.papel_eerr(CTRL_PAPEL)
# boleta más de 5 veces el papel: casi seguro una DDJJ municipal mal cargada (corrimiento de decimales); no se toma sin revisar
BOL_DUDOSA = {}
for _i, _v in enumerate((PAPEL_EERR or {}).get("Seguridad e Higiene") or []):
    if BOL["seh"][_i] and isinstance(_v, (int, float)) and _v > 0 and BOL["seh"][_i] > 5 * _v:
        BOL_DUDOSA[_i] = BOL["seh"][_i]
        BOL["avisos"].append(f"{fuentes.MESES_AAAAMM[_i]}: la boleta de Seguridad e Higiene ({BOL['seh'][_i]:,.2f}) es más de 5 veces el papel "
                             f"({_v:,.2f}): no se tomó, revisar la DDJJ municipal")
        BOL["seh"][_i] = None
PLAN_PEND, PLAN_DET, PLAN_INT = fuentes.planes()
INTF = fuentes.intereses_fiscales()
# Impuesto Ley 25.413 (reglas del 22/12/2026). Config "ley_25413": {categoria, desde, saldo_anterior, usado_ddjj, usado_anticipos: {credito, debito}, sct, nota}
LEY_CFG = CFG.get("ley_25413") or {}
LEY = fuentes.ley_25413(LEY_CFG, (COMP.get("nota2") or {}).get("d.5"), bool(COMP))
F931_CARGADOS = []
F931_ULT = next(((m, x) for m in reversed(fuentes.MESES_AAAAMM) for x in [fuentes.f931(m)] if x), (None, None))
NCR = {m: fuentes.ncr_papel(m) for m in fuentes.MESES_AAAAMM if ORIGEN.get(m, ("",))[0] == "Papel"}
MESES_PAPEL = [MESES[i] for i, m in enumerate(fuentes.MESES_AAAAMM) if ORIGEN[m][0] == "Papel"]


# Alquileres (reunión 15/12): factura del locador → contrato de la planilla unificada. Ver alquileres.py
CON_LIBRO = [m in fuentes.CONTROL_COMPRAS for m in fuentes.MESES_AAAAMM]
ALQ_DET, ALQ_FACT = [], [0.0] * 12     # [(nombre, contrato, facturado, costo, resultado)], costo facturado total por mes
ALQ_CONTRATO = [0.0] * 12              # lo que entra por contrato, fuera del libro de compras
for g_ in ALQ["grupos"]:
    fac, cos = [0.0] * 12, [0.0] * 12
    for i, m in enumerate(fuentes.MESES_AAAAMM):
        for concepto, costo, _p, _c, cu, tot_ in fuentes.DETALLE_COMPRAS.get(m, []):
            if cu in g_["cuits"] and concepto == "ALQUILERES":
                fac[i] += tot_
                cos[i] += costo
    res_ = alquileres.resolver(g_, fac, cos, CON_LIBRO, MESES, ALQ["con_planilla"])
    for i, (v, niv, _) in enumerate(res_):
        if niv == 2 and i < HASTA:
            ALQ_CONTRATO[i] += v
    for c_, i, v in g_.get("incluido", []):  # expensas, ABL o AySA que ya vienen en la factura del locador
        ALQ[c_][i] = round(ALQ[c_][i] - v, 2) or None
    ALQ_DET.append((" + ".join(g_["nombres"]), g_["contrato"], fac, cos, res_))
# facturas con cuenta ALQUILERES de un CUIT que no es locador en la planilla: se mantienen y se listan para revisar
ALQ_OTROS = collections.OrderedDict()
for i, m in enumerate(fuentes.MESES_AAAAMM):
    for concepto, costo, prov, _c, cu, tot_ in fuentes.DETALLE_COMPRAS.get(m, []):
        if concepto == "ALQUILERES" and cu not in fuentes.CUIT_LOCADORES:
            ALQ_OTROS.setdefault((cu, prov), [[0.0] * 12, [0.0] * 12])
            ALQ_OTROS[(cu, prov)][0][i] += tot_
            ALQ_OTROS[(cu, prov)][1][i] += costo
MUNIM, MUNI_NIV = alquileres.respaldo(MUNIM, ALQ["abl"])
AGUA_LIBRO = list(COMPRAS_V.get("Agua", [0.0] * 12))
AGUAM, AGUA_NIV = alquileres.respaldo(AGUA_LIBRO, ALQ["aysa"], CON_LIBRO)


def valores_compras(e, hasta=HASTA):
    v = COMPRAS_V.get(e, [0.0] * 12)
    return [(v[i] if i < hasta else None) for i in range(12)]


# ============================================================ Resumen Resultados
PAPEL = f"Papel de liquidaciones del equipo (01-Impuestos Mensuales/AAAA00-liquidaciones…{CORTO.upper()}.xlsx, hoja EERR); sin el mes: AUTOMATICO (amarillo) o papel de trabajo mensual (naranja)"
COMPRAS = ("Papel de trabajo mensual, hoja 'Compras portal iva', reclasificada con el Maestro de Proveedores, en "
           + ", ".join(MESES_PAPEL) + "; meses sin papel: libro de compras con el Maestro (ver 'Origen por mes')")
CMV_F = ("Papel de trabajo mensual, hoja 'Compras portal iva': comprobantes de proveedores que el Maestro clasifica como CMV "
         "(reclasificación desde cero, reunión 01/12). Meses sin papel: libro del Portal IVA del mes con el Maestro. Ver 'Origen por mes'")
F931 = "F.931 (02-Sueldos y F.931/AAAA): contribuciones antes de retenciones (acuerdo 01/12); cargas sociales a revisar con SETI"
TYS = "Zetti T&S Gastos Varios (01-Impuestos Mensuales/AAAAMM/AAAAMM - ZETTI - GASTOS VARIOS.xlsx, hoja Resumen, concepto COLEGIO)"

# (concepto en el EERR, concepto acá, fuente, fase, observación, tipo)
LINEAS = [
    ("Ventas exentas y no gravadas", "Ventas exentas y no gravadas", PAPEL, 1, "", "venta"),
    ("Ventas gravadas", "Ventas gravadas", PAPEL, 1, "", "venta"),
    ("CMV", "Compras de mercadería", CMV_F, 1, "Compras del ejercicio; el CMV sale del Anexo 3 (con existencias)", "compra"),
    ("IIBB", "IIBB", PAPEL, 1, "", "gasto"),
    ("IVA Prorrateo", "IVA Prorrateo", PAPEL, 1, "", "gasto"),
    ("Sueldos y Cargas Sociales", "Sueldos y Cargas Sociales", F931, 1, "Faltan los F.931 de los últimos meses y la información de SETI", "gasto"),
    ("SINDICATOS", "Sindicatos y obras sociales (FATFA, OSPF, ADEF)", TYS.replace("concepto COLEGIO", "conceptos FATFA, OSPF y ADEF"), 1, "Línea aparte de sueldos (F.931) y compras: boletas de FATFA, OSPF y ADEF pagadas por la farmacia (pedido 01/12)", "sind"),
    ("Matricula Colegio Farmaceuticos", "Matricula Colegio Farmaceuticos", TYS, 1, "Acuerdo 12/11: no sale del libro de compras", "matr"),
    ("CAMARA", "Cámara de Farmacias (cuota)", COMPRAS, 1, "Factura de la Cámara de Farmacias; antes el Maestro la imputaba a Matrícula", "gc"),
    ("Seguridad e Higiene", "Seguridad e Higiene", "Boletas municipales de Seguridad e Higiene (01-Impuestos Mensuales/AAAAMM/TSH), reunión 15/12; meses sin boleta: papel de liquidaciones", 1, "Detalle por boleta en la hoja 'Tasas municipales'", "boleta"),
    ("Publicidad", "Publicidad y Propaganda (tasa)", "Boletas de Publicidad y Propaganda (01-Impuestos Mensuales/AAAAMM/TSH), acuerdo 01/12; meses sin boleta: papel de liquidaciones (PyP)", 1, "", "boleta"),
    ("Marquesinas", "Marquesinas (tasa)", "Boletas de Marquesinas (01-Impuestos Mensuales/AAAAMM/TSH), acuerdo 01/12", 1, "", "boleta"),
    ("MUNICIPAL", "Municipalidad (ABL y servicios generales)", TYS.replace("concepto COLEGIO", "conceptos MUNICIPAL ..., IMPUESTO MUNICIPAL, ABL y AGIP INMOBILIARIO Y ABL"), 1, "Línea aparte de S&H, PyP y Marquesinas: tasa por servicios generales / ABL pagada por la farmacia, mes de pago (pedido 03/12). En CABA la boleta de AGIP incluye el inmobiliario", "muni"),
    ("Metrogas", "Metrogas", COMPRAS, 1, "", "gc"),
    ("Agua", "Agua", COMPRAS, 1, "Mes sin factura de agua: columna AySA de la planilla de alquileres (amarillo)", "agua"),
    ("Edesur", "Luz (Edesur)", COMPRAS, 1, "", "gc"),
    ("Gastos Bancarios", "Gastos Bancarios", "Extractos del banco pasados por extractico (03-Bancos y Conciliaciones/[BANCO]/extractos_…-depurados.xlsx, imputación 'Comisiones y gastos'): única fuente (03/12)", 1, "Las facturas del banco del libro de compras NO se usan (quedan excluidas en el control 2b)", "banco"),
    ("Intereses de Prestamos", "Intereses de Prestamos", "Cuadro de marcha de préstamos: solo intereses pagados, no la cuota (acuerdo 12/11)", 2, "Detalle por cuota en la hoja 'Préstamos'. Las facturas del banco del libro de compras (comisión + interés de descubierto) no se suman: ya están en el extracto. Solo quedan las de meses sin extracto", "pres"),
    ("Intereses por descubierto", "Intereses por descubierto", "Extractos del banco pasados por extractico: imputación 'Intereses' y cargos por adelanto en cuenta corriente (17/12)", 1, "Sin IVA ni percepciones. El interés por pagar tarde la tarjeta sale del resumen de la tarjeta: ver hoja 'Tarjetas'", "descub"),
    ("Comisiones de tarjetas", "Comisiones de tarjetas", "Reportes de comisiones de tarjetas (skill a desarrollar)", 2, "Pendiente: faltan las claves de las tarjetas (consulta al cliente). En T&S hay un concepto COMIS (09/2026: $5,6 M) a revisar", "gasto"),
    ("Gastos IVA Compras", "Gastos IVA Compras", COMPRAS, 1, "", "gc"),
    ("ALQUILERES", "Alquileres", "Factura del locador en las compras del mes (costo sin IVA); sin factura: columna Contrato de 0 - ESTUDIO/Alquileres/ALQUILERES AAAA - UNIFICADO.xlsx (reunión 15/12)", 1, "Detalle por locador y alertas en la hoja 'Alquileres'. El mutuo no se toma", "alq"),
    ("EXPENSAS", "Expensas", "0 - ESTUDIO/Alquileres/ALQUILERES AAAA - UNIFICADO.xlsx, columna Expensas (reunión 15/12)", 1, "No están en el libro de compras: no se duplican", "exp"),
    ("GASTOS DE COMERCIALIZACION", "Gastos de comercialización", COMPRAS, 1, "", "gc"),
    ("COMISIONES DE MERCADO LIBRE", "Comisiones de Mercado Libre", COMPRAS, 1, "", "gc"),
    ("COMISIONES DE MERCADO ENVIOS", "Comisiones de Mercado Envíos", COMPRAS, 1, "", "gc"),
    ("GASTOS DE MANTENIMIENTO", "Gastos de mantenimiento", COMPRAS, 1, "", "gc"),
    ("GASTOS DE MANTENIMIENTO BS . USO", "Gastos de mantenimiento bienes de uso", COMPRAS, 1, "", "gc"),
    ("GASTOS DE SISTEMAS", "Gastos de sistemas", COMPRAS, 1, "", "gc"),
    ("GASTOS DE TARJETAS", "Gastos de tarjetas", COMPRAS, 1, "", "gc"),
    ("GASTOS DE TRANSPORTE", "Gastos de transporte", COMPRAS, 1, "", "gc"),
    ("COMBUSTIBLES", "Combustibles", COMPRAS, 1, "", "gc"),
    ("GASTOS VARIOS", "Gastos varios", COMPRAS, 1, "", "gc"),
    ("HONORARIOS POR SERVICIOS", "Honorarios por servicios", COMPRAS, 1, "", "gc"),
    ("IMPRENTA Y PAPELERIA", "Imprenta y papelería", COMPRAS, 1, "", "gc"),
    ("GASTOS DE LIMPIEZA", "Gastos de limpieza", COMPRAS, 1, "", "gc"),
    ("INTERNET/TELEFONIA", "Internet / telefonía", COMPRAS, 1, "", "gc"),
    ("REFRIGERIO", "Refrigerio", COMPRAS, 1, "", "gc"),
    ("GASTOS DE REPRESENTACION", "Gastos de representación", COMPRAS, 1, "", "gc"),
    ("RESIDUOS PATOGENICOS", "Residuos patogénicos", COMPRAS, 1, "", "gc"),
    ("SEGURIDAD", "Seguridad", COMPRAS, 1, "", "gc"),
    ("SERVICIOS FINANCIEROS", "Servicios financieros", COMPRAS, 1, "", "gc"),
    ("SEGUROS", "Seguros", COMPRAS, 1, "", "gc"),
    ("SERVICIOS MEDICOS", "Servicios médicos", COMPRAS, 1, "", "gc"),
    ("UNIFORMES", "Uniformes", COMPRAS, 1, "", "gc"),
    ("PUBLICIDAD COMPRAS", "Publicidad comprada (cartelería, folletos)", COMPRAS, 1, "Cuentas PUBLICIDAD del Maestro; la tasa va en Publicidad y Propaganda", "gc"),
    ("Intereses por Facilidades de Pago", "Intereses por facilidades de pago", "Mis Facilidades ARCA: cuotas pagadas, total pagado − capital, con el resarcitorio de las pagadas fuera de término (0 - ESTUDIO/INFORME_PLANES_FACILIDADES, hojas DETALLE CUOTAS y DETALLE CERRADOS)", 2, (f"PROVISORIO: informe al {(fuentes.PLANES_INT_FECHA or fuentes.PLANES_FECHA):%d/%m/%Y}; faltan las cuotas posteriores y los planes de ARBA. " + ("FALTAN los planes cancelados y caducos: volver a correr planes-facilidades-arca" if fuentes.PLANES_CERRADOS is None else "Incluye planes cancelados/caducos: " + "; ".join(fuentes.PLANES_CERRADOS) if fuentes.PLANES_CERRADOS else "Sin planes cancelados ni caducos con cuotas en el ejercicio") + (". Incluye intereses por pago fuera de término: " + "; ".join(fuentes.PLANES_TARDE) if fuentes.PLANES_TARDE else "")) if fuentes.PLANES_FECHA else "PROVISORIO: sin informe de planes", "planes"),
    ("INTERESES FISCALES", "Intereses fiscales", "Resarcitorios de ARCA: incluidos en el capital de planes hechos en el ejercicio (Mis Facilidades), pagados por VEP y compensados (SCT). Planilla 'Intereses fiscales' de la carpeta del cierre", 1, "Reunión 15/12, regla del 17/12. " + ("; ".join(INTF["notas"]) if INTF["notas"] else "Sin resarcitorios en lo relevado") + ("" if INTF["sct"] else ". FALTA la planilla con el SCT de la sociedad") + ("" if fuentes.PLANES else ". FALTAN los planes: Mis Facilidades sin relevar") + ". No incluye intereses de ARBA ni AGIP. Lo pendiente de pago en el SCT no va a resultados", "intfis"),
    ("IMPUESTO LEY 25413", "Impuesto Ley 25.413", "Lo que no se computa contra Ganancias: 67% del remanente del ejercicio anterior (balance legalizado − DDJJ de Ganancias) y la parte no computable del ejercicio según la categoría MiPyME (extractos)", 1, "Regla del 22/12. El remanente anterior va en el último mes. Lo computable está en Resumen Patrimonial d.5, d.5a y d.5b", "ley"),
    ("Indemnización por Despido", "Indemnización por despido", "Pedido al cliente (liquidación final)", 3, "", "gasto"),
    ("AMORTIZACION", "Amortización bienes de uso", "Anexo 1 (amortización del ejercicio)", 4, "Sale del Anexo 1", "amort"),
]

rr = hoja("Resumen Resultados", "RESUMEN DE RESULTADOS — mensual (hoja de trabajo)",
          [40] + [14] * 12 + [14, 16, 60, 6, 40])
rr["A4"] = ("Colores, igual en toda línea: sin color = fuente principal; AMARILLO = primer respaldo; NARANJA = segundo respaldo; "
            "ROJO = el mes está liquidado y no hay dato (celda vacía o en 0, en cualquier línea). Ventas, IIBB y prorrateo: papel de liquidaciones del "
            "equipo → AUTOMATICO → papel de trabajo mensual. CMV y gastos de compras: papel de trabajo mensual → libro del Portal IVA con el "
            "Maestro. Seguridad e Higiene, Publicidad y Marquesinas: boleta → papel de liquidaciones → AUTOMATICO / papel de trabajo. Sueldos (F.931), "
            "sindicatos y matrícula (T&S) tienen una sola fuente. No se lee el EERR. Columna 'Ajustes' = hoja Ajustes.")
rr["A4"].font = NOTA
encabezado(rr, 5, ["Concepto"] + MESES + ["Ajustes", "Total ejercicio", "Fuente", "Fase", "Observaciones"])
RRF = {}
fila = 6


def rr_linea(nombre, valores, fuente, fase, obs, formula_total=None):
    global fila
    rr.cell(fila, 1, nombre)
    for i, v in enumerate(valores or [None] * 12):
        c = rr.cell(fila, 2 + i, v)
        num(c)
    c = rr.cell(fila, 14, f'=SUMIFS(Ajustes!$F:$F,Ajustes!$D:$D,"Resultados",Ajustes!$E:$E,$A{fila},Ajustes!$I:$I,"<>Descartado")')
    num(c)
    c = rr.cell(fila, 15, formula_total or f"=SUM(B{fila}:N{fila})")
    num(c)
    c.font = B
    rr.cell(fila, 16, fuente)
    rr.cell(fila, 17, fase).alignment = Alignment(horizontal="center")
    rr.cell(fila, 18, obs)
    for col in range(1, 19):
        rr.cell(fila, col).border = CAJA
    RRF[nombre] = fila
    fila += 1


def rr_titulo(t):
    global fila
    rr.cell(fila, 1, t).font = B
    for col in range(1, 19):
        rr.cell(fila, col).fill = CELESTE
    fila += 1


rr_titulo("INGRESOS")
for e, n, f, fa, o, t in LINEAS:
    if t == "venta":
        rr_linea(n, meses_eerr(e), f, fa, obs_origen(e) + o)
        pintar_origen(e, fila - 1)
r1, r2 = RRF["Ventas exentas y no gravadas"], RRF["Ventas gravadas"]
rr.cell(fila, 1, "Total ventas")
for col in range(2, 16):
    num(rr.cell(fila, col, f"=SUM({L(col)}{r1}:{L(col)}{r2})"))
total(rr, fila, 18)
RRF["Total ventas"] = fila
fila += 2

rr_titulo("COSTO")
for e, n, f, fa, o, t in LINEAS:
    if t == "compra":
        vals = [None] * 12
        cmv_p = COMPRAS_V.get("CMV", [0.0] * 12)
        for i, m in enumerate(fuentes.MESES_AAAAMM):
            if i < HASTA and ORIGEN.get(m, ("",))[0] in ("Papel", "Libro"):
                vals[i] = round(cmv_p[i], 2)
        libro = [MESES[i] for i, m in enumerate(fuentes.MESES_AAAAMM[:HASTA]) if ORIGEN.get(m, ("",))[0] == "Libro"]
        o = (f"Del papel mensual: {', '.join(MESES_PAPEL)}. " if MESES_PAPEL else "") + (f"Del libro del Portal IVA (sin papel mensual): {', '.join(libro)}. " if libro else "") + o
        sin = [MESES[i] for i, m in enumerate(fuentes.MESES_AAAAMM[:HASTA]) if vals[i] is None and _mes_con_ventas(i)]
        o = (f"Libro del Portal IVA = respaldo (amarillo). " if libro else "") + (f"Sin papel ni libro de compras (rojo): {', '.join(sin)}. " if sin else "") + o
        rr_linea(n, vals, f, fa, o)
        for i, m in enumerate(fuentes.MESES_AAAAMM[:HASTA]):
            if ORIGEN.get(m, ("",))[0] == "Libro":
                pintar_nivel(fila - 1, i, 2)
            elif vals[i] is None and _mes_con_ventas(i):
                pintar_nivel(fila - 1, i, 0)
fila += 1

rr_titulo("GASTOS")
g_ini = fila
for e, n, f, fa, o, t in LINEAS:
    if t == "gasto":
        vals = meses_eerr(e)
        o_liq = obs_origen(e) if e in LIQ else ""
        if e == "Sueldos y Cargas Sociales":
            # todos los meses desde el F.931 con las contribuciones ANTES de retenciones (acuerdo 01/12); no se lee el EERR
            del_eerr, ret_tot = [], 0.0
            for i in range(HASTA):
                x = fuentes.f931(fuentes.MESES_AAAAMM[i])
                if x:
                    vals[i] = round(x["costo_eerr"], 2)
                    F931_CARGADOS.append(f"{MESES[i]} {x['archivo']}")
                    ret_tot += (x.get("ret_ss") or 0) + (x.get("ret_os") or 0)
                else:
                    vals[i] = None
                    del_eerr.append(MESES[i])
            o = (f"F.931 (remuneración con ART + contribuciones 351/352 sin restar retenciones + L.R.T. total a pagar + 028): {len(F931_CARGADOS)} meses"
                 + (f"; retenciones S.S./O.S. no restadas en total {ret_tot:,.2f}" if ret_tot else "")
                 + (f". Sin F.931 en la unidad: {', '.join(del_eerr)}" if del_eerr else "")
                 + f". Cargado hasta {MESES[HASTA - 1]}; sindicatos en su línea; falta la información de SETI")
        rr_linea(n, vals, f, fa, o_liq + o)
        if e in LIQ:
            pintar_origen(e, fila - 1)
        elif e == "Sueldos y Cargas Sociales":
            for i in range(HASTA):
                if vals[i] is None and _mes_con_ventas(i):
                    pintar_nivel(fila - 1, i, 0)
    elif t == "gc":
        vg = valores_compras(e)
        rr_linea(n, vg, f, fa, o)
        for i, m in enumerate(fuentes.MESES_AAAAMM[:HASTA]):
            if ORIGEN.get(m, ("",))[0] == "Libro" and vg[i]:
                pintar_nivel(fila - 1, i, 2)
    elif t == "pres":
        vg = valores_compras(e)
        pend = sorted({x["banco"] for x in PRES_CUOTAS if x["interes"] is None})
        if FACT_BCO_QUEDAN:
            o += ". Facturas del banco que quedan por falta de extracto: " + ", ".join(f"{m_[4:]}/{m_[2:4]} {v_:,.2f}" for m_, _p, v_ in FACT_BCO_QUEDAN)
        rr_linea(n, [(round((v or 0) + PRES_INT[i], 2) if (v is not None or PRES_INT[i]) else None) for i, v in enumerate(vg)], f, fa,
                 (f"Falta el interés de cuotas de {', '.join(pend)} (ver 'Préstamos'). " if pend else "") + o)
        for i, m in enumerate(fuentes.MESES_AAAAMM[:HASTA]):
            if any(x["interes"] is None and x["fecha"][:7].replace("-", "") == m for x in PRES_CUOTAS):
                pintar_nivel(fila - 1, i, 0)
            elif ORIGEN.get(m, ("",))[0] == "Libro" and vg[i]:
                pintar_nivel(fila - 1, i, 2)
    elif t == "alq":
        sin_libro = [i for i in range(HASTA) if any(x[4][i][1] == 0 for x in ALQ_DET)]
        vg = [(round(a + b, 2) if CON_LIBRO[i] else None) for i, (a, b) in enumerate(zip(COMPRAS_V.get(e, [0.0] * 12), ALQ_CONTRATO))]
        n_rev = sum(1 for x in ALQ_DET for i, y in enumerate(x[4]) if i < HASTA and y[2].count("REVISAR"))
        o2 = (f"Por contrato (amarillo): {', '.join(MESES[i] for i in range(HASTA) if ALQ_CONTRATO[i])}. " if any(ALQ_CONTRATO[:HASTA]) else "") \
            + (f"Sin libro de compras (rojo): {', '.join(MESES[i] for i in sin_libro)}. " if sin_libro else "") \
            + (f"{n_rev} alertas para revisar. " if n_rev else "") + ("; ".join(ALQ["avisos"]) + ". " if ALQ["avisos"] else "")
        rr_linea(n, [(v if i < HASTA else None) for i, v in enumerate(vg)], f, fa, o2 + o)
        for i in range(HASTA):
            if i in sin_libro:
                pintar_nivel(fila - 1, i, 0)
            elif ALQ_CONTRATO[i] or (vg[i] and ORIGEN.get(fuentes.MESES_AAAAMM[i], ("",))[0] == "Libro"):
                pintar_nivel(fila - 1, i, 2)
    elif t == "exp":
        rr_linea(n, [(v if i < HASTA else None) for i, v in enumerate(ALQ["expensas"])], f, fa,
                 o if any(ALQ["expensas"]) else "La planilla de alquileres no trae expensas de esta sociedad")
    elif t == "agua":
        vg = [(v if i < HASTA else None) for i, v in enumerate(AGUAM)]
        rr_linea(n, vg, f, fa, o)
        for i in range(HASTA):
            if AGUA_NIV[i] == 2 or (vg[i] and ORIGEN.get(fuentes.MESES_AAAAMM[i], ("",))[0] == "Libro"):
                pintar_nivel(fila - 1, i, 2)
    elif t == "boleta":
        bol = BOL[{"Seguridad e Higiene": "seh", "Publicidad": "pub"}.get(e, "marq")]
        # respaldo de los meses sin boleta: la tasa del papel de liquidaciones (hoja EERR)
        pp = (PAPEL_PYP or {}).get(e) or [None] * 12
        org = fuentes.LIQ_ORIGEN.get(e, [("", None)] * 12)
        liq = meses_eerr(e) if e in LIQ else [None] * 12
        vals, niv = [None] * 12, [None] * 12
        for i in range(HASTA):
            if bol[i] is not None:
                vals[i] = round(bol[i], 2)
            elif _sin_boleta(e, i):      # publicidad trimestral: los otros meses no llevan boleta aunque el papel la ponga ahí
                SIN_FALTA.add((fila, i))
            elif pp[i] not in (None, 0):
                vals[i], niv[i] = round(pp[i], 2), 2
            elif liq[i] not in (None, 0):
                vals[i], niv[i] = liq[i], 2 if org[i][0] == "" else 3
        cubre = [MESES[i] for i in range(HASTA) if bol[i] is not None]
        recurrente = any(v not in (None, 0) for v in vals)
        for i in range(HASTA):
            if vals[i] is None and recurrente and _mes_con_ventas(i) and (fila, i) not in SIN_FALTA:
                niv[i] = 0
        o2 = (f"Boletas: {len(cubre)} de {HASTA} meses. " if cubre else "Sin boletas en la unidad. ")
        for k, rot in ((2, "Sin boleta, del papel de liquidaciones (amarillo)"), (3, "Sin boleta, del AUTOMATICO o papel de trabajo (naranja)")):
            ms = [MESES[i] for i in range(HASTA) if niv[i] == k]
            o2 += f"{rot}: {', '.join(ms)}. " if ms else ""
        rr_linea(n, vals, f, fa, o2 + ("Trimestral. " if e == "Publicidad" and BOL["trimestral"] else "") + o)
        for i in range(HASTA):
            if niv[i] is not None:
                pintar_nivel(fila - 1, i, niv[i])
    elif t == "planes":
        rr_linea(n, PLAN_INT, f, fa, o)
    elif t == "intfis":
        rr_linea(n, INTF["meses"], f, fa, o)
        if INTF["sct"] and fuentes.PLANES:
            SIN_FALTA.update((fila - 1, i) for i in range(HASTA) if not INTF["meses"][i])   # todo leído: vacío = no hubo
    elif t == "ley":
        vals = list(LEY["resultado"])
        vals[-1] = round(vals[-1] + LEY["ant"]["perdida"], 2)
        rr_linea(n, [v or None for v in vals], f, fa, (f"Categoría {LEY['categoria'].capitalize()}: se computa el {LEY['pct']:.0%}. " if LEY["categoria"] else "FALTA la categoría MiPyME. ")
                 + (f"Remanente anterior: {LEY['ant']['remanente']:,.2f}. " if LEY["ant"]["remanente"] is not None else "FALTA lo usado en la DDJJ de Ganancias anterior. ") + o)
        SIN_FALTA.update((fila - 1, i) for i in range(12) if not vals[i])   # con el 100% computable no hay pérdida
        if LEY["ant"]["perdida"]:
            rr.cell(fila - 1, 13).comment = Comment(f"Incluye {LEY['ant']['perdida']:,.2f}: 67% del remanente del ejercicio anterior", "armar-balance")
    elif t == "matr":
        rr_linea(n, [(v if i < HASTA else None) for i, v in enumerate(MATR)], f, fa, o)
    elif t == "sind":
        falta = fuentes.sind_faltantes([k for k in fuentes.SIND_CLAVES if any(SIND_POR[k][:HASTA])])
        o2 = o + (". Sin pagos en T&S en el ejercicio: " + ", ".join(falta) if falta else "")
        rr_linea(n, [(v if i < HASTA else None) for i, v in enumerate(SINDM)], f, fa, o2)
    elif t == "muni":
        rr_linea(n, [(v if i < HASTA else None) for i, v in enumerate(MUNIM)], f, fa, o + ". Mes sin pago en T&S: columna ABL/Muni de la planilla de alquileres (amarillo)")
        for i in range(HASTA):
            if MUNI_NIV[i] == 2:
                pintar_nivel(fila - 1, i, 2)
    elif t == "banco":
        # rojo = mes liquidado al que le falta el extracto depurado de algún banco de la sociedad
        falta_b = {i: [b for b, ms in sorted(GB_CUBRE.items()) if fuentes.MESES_AAAAMM[i] not in ms] for i in range(HASTA)}
        txt = "; ".join(f"{MESES[i]}: {', '.join(bs)}" for i, bs in falta_b.items() if bs and _mes_con_ventas(i))
        o2 = o + (". Sin extracto depurado (pasar por extractico-bva o bajar el resumen): " + txt if txt else "") + \
             ("" if GB_CUBRE else ". No hay ningún extracto depurado en la carpeta de bancos")
        rr_linea(n, [(v if i < HASTA else None) for i, v in enumerate(GBM)], f, fa, o2)
        for i, bs in falta_b.items():
            if (bs or not GB_CUBRE) and _mes_con_ventas(i):
                pintar_nivel(fila - 1, i, 0)
    elif t == "descub":
        falta_b = {i: [b for b, ms in sorted(GB_CUBRE.items()) if fuentes.MESES_AAAAMM[i] not in ms] for i in range(HASTA)}
        rr_linea(n, [(round(v, 2) if i < HASTA and v is not None else None) for i, v in enumerate(DESM)], f, fa, o)
        for i in range(HASTA):
            if falta_b[i] or not GB_CUBRE:
                if _mes_con_ventas(i):
                    pintar_nivel(fila - 1, i, 0)
            elif not DESM[i]:
                SIN_FALTA.add((fila - 1, i))   # con todos los extractos, 0 = no hubo descubierto
    elif t == "amort":
        rr_linea(n, None, f, fa, o, formula_total=None)  # total se completa abajo (Anexo 1)
        AMORT_ROW = fila - 1
g_fin = fila - 1
# Lo que el equipo cargó a mano en el Balance: se mantiene al regenerar, solo donde la fuente no trae dato (config "cargas_manuales")
MANUAL_USADAS = []
MANUAL_DELTA = {}  # (fila, mes) -> cuánto cambió la carga manual respecto de la fuente (para el control 2b)


def _detalle_manual(x):
    """Reparte una corrección de compras entre los proveedores (config "detalle": [{cuit, importe}]; p. ej. NCR excluidas),
    para que 'Compras imputadas' cierre con el Balance. Solo corre si la corrección se aplicó."""
    dif, suma = x["importe"] - x["reemplaza"], sum(d["importe"] for d in x["detalle"])
    if abs(dif - suma) >= 1:
        raise SystemExit(f"cargas_manuales: el detalle de {x['concepto']} {x['mes']} suma {suma:,.2f} y la corrección es {dif:,.2f}")
    filas_ = fuentes.DETALLE_COMPRAS.get(x["mes"], [])
    for d in x["detalle"]:
        base = next((y for y in filas_ if re.sub(r"\D", "", str(y[4])) == d["cuit"]), None)
        if base is None:
            raise SystemExit(f"cargas_manuales: el CUIT {d['cuit']} no está en las compras de {x['mes']}")
        filas_.append((base[0], d["importe"], *base[2:5], 0.0))


# NC marcadas NO VA en la hoja de compras: ya vienen excluidas de la fuente; queda el detalle en el comentario de la celda
_nombre_linea = {e: n for e, n, *_ in LINEAS}
for m_, nv_ in fuentes.NO_VA.items():
    for e_ in {x[0] for x in nv_}:
        if RRF.get(_nombre_linea.get(e_)):
            y_ = [x for x in nv_ if x[0] == e_]
            rr.cell(RRF[_nombre_linea[e_]], 2 + fuentes.MESES_AAAAMM.index(m_)).comment = Comment(
                f"Sin {len(y_)} NC marcadas NO VA en la hoja de compras ({sum(x[1] for x in y_):,.2f}):\n"
                + "\n".join(f"{x[2]} {x[4]}-{x[5]}: {x[1]:,.2f}" for x in sorted(y_, key=lambda x: x[1])[:12])
                + ("\n…" if len(y_) > 12 else ""), "armar-balance")
for x in CFG.get("cargas_manuales", []):
    f_, i_ = RRF.get(x["concepto"]), (fuentes.MESES_AAAAMM.index(x["mes"]) if x["mes"] in fuentes.MESES_AAAAMM else None)
    if f_ is None or i_ is None:
        raise SystemExit(f"cargas_manuales: no existe {x['concepto']} {x['mes']}")
    c = rr.cell(f_, 2 + i_)
    if x.get("reemplaza") is not None and x.get("importe") is not None:   # corrige la fuente solo mientras traiga el importe errado
        if isinstance(c.value, (int, float)) and abs(c.value - x["importe"]) < 1 and abs(x["importe"] - x["reemplaza"]) >= 1:
            continue   # la fuente ya trae el importe corregido (NC marcadas NO VA o papel arreglado): no se corrige dos veces ni se avisa
        if not (isinstance(c.value, (int, float)) and abs(c.value - x["reemplaza"]) < 1):
            print(f"AVISO cargas_manuales: {x['concepto']} {x['mes']} ya no es {x['reemplaza']:,.2f} sino {c.value}: no se corrigió, revisar", file=sys.stderr)
            c.comment = Comment(f"REVISAR: la fuente cambió, no se aplicó la corrección. {x.get('nota') or ''}", "armar-balance")
            continue
        MANUAL_DELTA[(f_, i_)] = MANUAL_DELTA.get((f_, i_), 0.0) + x["importe"] - c.value
        c.value, c.fill = x["importe"], COLOR_AUTO
        MANUAL_USADAS.append(x)
        if x.get("detalle"):
            _detalle_manual(x)
        if x.get("origen") and x["mes"] in ORIGEN:  # se ve en 'Origen por mes', al lado del archivo del mes
            src_, nota_ = ORIGEN[x["mes"]]
            ORIGEN[x["mes"]] = (src_, nota_ + ("; " if " — " in nota_ else " — ") + x["origen"])
        c.comment = Comment(x.get("nota") or "Corregido a mano", "armar-balance")
    elif x.get("importe") is not None and c.value in (None, 0):
        num(c)
        MANUAL_DELTA[(f_, i_)] = MANUAL_DELTA.get((f_, i_), 0.0) + x["importe"]
        c.value = x["importe"]
        c.fill = COLOR_AUTO
        MANUAL_USADAS.append(x)
        c.comment = Comment(x.get("nota") or "Cargado a mano por el equipo", "armar-balance")
    elif x.get("importe") is None and x.get("nota"):
        c.comment = Comment(x["nota"], x.get("autor", "Equipo"))
rr.cell(fila, 1, "Total gastos")
for col in range(2, 16):
    num(rr.cell(fila, col, f"=SUM({L(col)}{g_ini}:{L(col)}{g_fin})"))
total(rr, fila, 18)
RRF["Total gastos"] = fila
fila += 2

rr_titulo("RESULTADOS FINANCIEROS Y OTROS")
rr_linea("Rendimiento FCI", FCIB_REND,
         "Cuadro FCI banco (bancos-bva, fci-cuadro-banco): bloque TOTAL FCI, columna Rendimiento mensual = Galicia + BBVA, "
         "solo de los resúmenes de inversiones del banco", 2,
         (f"{os.path.basename(FCIB_ARCH)}" if FCIB_ARCH else
          "Falta el Cuadro FCI banco en 03-Bancos y Conciliaciones/FCI: correr fci-cuadro-banco (no se usa DRIVE - FCI)"))
rr_linea("Otros ingresos", None, "Ajuste manual con respaldo", 4, "")
rr.freeze_panes = "B6"

# Sin dato = ROJO (03/12/2026): toda celda vacía o en 0 de un mes ya liquidado (con ventas) se pinta en rojo para
# revisarla, en cualquier línea. Quedan afuera los totales, la amortización (sale del Anexo 1) y Otros ingresos (ajuste manual).
_SIN_ROJO = {"Total ventas", "Total gastos", "Amortización bienes de uso", "Otros ingresos"} | (set() if any(ALQ["expensas"]) else {"Expensas"}) | ({"Rendimiento FCI"} if FCIB_ARCH else set())
VACIAS_ROJO = 0
for _n, _f in RRF.items():
    if _n in _SIN_ROJO:
        continue
    for i in range(HASTA):
        c = rr.cell(_f, 2 + i)
        if isinstance(c.value, str) or not _mes_con_ventas(i) or (_f, i) in SIN_FALTA:
            continue
        if (c.value is None or abs(c.value) < 0.005) and not c.fill.fill_type:
            c.fill = COLOR_FALTA
            VACIAS_ROJO += 1

# ---- vínculos a la fuente (03/12/2026, opción A): cada importe abre el archivo de donde sale, en la celda cuando la hay.
# Ruta RELATIVA a la carpeta del cierre (EERR 2026/Cierre MM-AAAA), así anda en Mac y en las PC con Windows.
import urllib.parse as _up
_BASE_VINC = os.path.join(fuentes.EERR_2026, f"Cierre {_C.strftime('%m-%Y')}")
FONT_VINC = Font(color="1F4E9D", underline="single")


def _vinc(path, loc=None):
    rel = os.path.relpath(path, _BASE_VINC).replace(os.sep, "/")
    return _up.quote(rel) + (f"#{loc}" if loc else "")


N_VINC = 0
for e, n, f, fa, o, t in LINEAS:
    if n not in RRF:
        continue
    r_ = RRF[n]
    for i in range(min(HASTA, 12)):
        c = rr.cell(r_, 2 + i)
        if not isinstance(c.value, (int, float)) or not c.value or (c.comment and c.comment.author == "armar-balance"):
            continue
        v = None
        if t in ("compra", "gc"):
            v = fuentes.VINCULO.get(("COMPRAS", i))
        elif e == "Sueldos y Cargas Sociales":
            x = fuentes.f931(fuentes.MESES_AAAAMM[i])
            v = (x["ruta"], None) if x else None
        elif t == "boleta":
            v = fuentes.VINCULO.get(({"Seguridad e Higiene": "SEH", "Publicidad": "PUB"}.get(e, "MARQ"), i)) or fuentes.VINCULO.get((e, i))
        elif t == "matr":
            v = fuentes.VINCULO.get(("MATR", i))
        elif t == "sind":
            v = fuentes.VINCULO.get(("SIND", i))
        elif t == "muni":
            v = ALQ["vinc"].get(("abl", i)) if MUNI_NIV[i] == 2 else fuentes.VINCULO.get(("MUNI", i))
        elif t == "alq":
            v = ALQ["vinc"].get(("contrato", i)) if ALQ_CONTRATO[i] else fuentes.VINCULO.get(("COMPRAS", i))
        elif t == "pres":
            v = ((os.path.join(fuentes.SOC_DIR, PRES["archivo"]), None) if PRES_INT[i] and PRES.get("archivo") else fuentes.VINCULO.get(("COMPRAS", i)))
        elif t == "exp":
            v = ALQ["vinc"].get(("expensas", i))
        elif t == "agua":
            v = ALQ["vinc"].get(("aysa", i)) if AGUA_NIV[i] == 2 else fuentes.VINCULO.get(("COMPRAS", i))
        elif t in ("banco", "descub"):
            v = fuentes.VINCULO.get(("BANCO" if t == "banco" else "DESCUB", i))
        else:
            v = fuentes.VINCULO.get((e, i))
        if v and v[0] and os.path.exists(v[0]):
            c.hyperlink = _vinc(*v)
            c.hyperlink.tooltip = ("Ir a: " + os.path.basename(v[0]) + (f" → {v[1]}" if v[1] else ""))[:250]
            c.font = FONT_VINC
            N_VINC += 1
_rf = RRF.get("Rendimiento FCI")
for i, v in FCIB_VINC.items():
    c = rr.cell(_rf, 2 + i)
    if _rf and i < 12 and isinstance(c.value, (int, float)) and os.path.exists(v[0]):
        c.hyperlink = _vinc(*v)
        c.hyperlink.tooltip = ("Ir a: " + os.path.basename(v[0]) + f" → {v[1]}")[:250]
        c.font = FONT_VINC
        N_VINC += 1
rr["A4"] = rr["A4"].value + " Los importes en azul subrayado abren el archivo de donde salen (en la celda exacta cuando la hay)."

# ============================================================ Resumen Patrimonial
from datetime import date
EXTR = f"Extracto bancario: saldo al {CIERRE} (03-Bancos y Conciliaciones/[BANCO])"
def d_(aaaamm):  # último día del mes
    import calendar
    a, m = int(aaaamm[:4]), int(aaaamm[4:])
    return date(a, m, calendar.monthrange(a, m)[1])

PS = fuentes.papel_saldos()
ANT_G = fuentes.anticipos_ganancias()
DDJJG = fuentes.ddjj_ganancias()
BANC = fuentes.bancos_carpeta()
LEG = fuentes.legalizado()
N2C = COMP.get("nota2", {})
ant = lambda code: N2C.get(code)
PAPEL_M = (f"Papel de liquidaciones ({PS['archivo']}), hoja del último mes liquidado" if PS else "Papel de liquidaciones del equipo")
pv = lambda k: (PS[k] if PS else (None, None))
CORTE_P = d_(PS["mes"]) if PS else None
sh, sh_f = pv("sh"); pyp, pyp_f = pv("pyp")
r2 = lambda v: None if v is None else round(v, 2)
_ar = lambda v: f"{v:,.2f}".translate(str.maketrans(",.", ".,"))
# Saldos de IVA e IIBB: última DDJJ presentada hasta el cierre (22/12/2026). El papel de liquidaciones solo se compara.
DJ = {}
for _imp, _nom in (("iva", "IVA"), ("iibb", "IIBB")):
    _man = (CFG.get("saldos_ddjj") or {}).get(_imp)   # AGIP, Convenio o lo que no se puede leer: {mes, archivo, presentada, saldos}
    _x = {"avisos": [], **_man} if _man else fuentes.saldos_ddjj(_imp)
    _obs, _s = list(_x["avisos"]), _x.get("saldos") or {}
    if _x["mes"]:
        if _x["mes"] != fuentes.MESES_AAAAMM[-1]:
            _obs.append(f"Última presentada: {_x['mes'][4:]}/{_x['mes'][:4]}. Actualizar con la del cierre" +
                        ("; si ese saldo a pagar ya se pagó, no es deuda al cierre" if max(_s.get("pagar", 0), _s.get("saldo", 0)) > 0 else ""))
        _p = fuentes.papel_saldos(_x["mes"]) or {}
        _v = lambda k: (_p.get(k) or (None,))[0]
        _dif = []
        if _imp == "iva" and _v("saldo_iva") is not None:
            _fav = _v("saldo_iva") < 0
            _dif = [("técnico", _s["tecnico"], max(_v("tecnico") or 0, 0) if _fav else 0),
                    ("libre disponibilidad", _s["libre"], (_v("libre") or 0) if _fav else 0), ("a pagar", _s["pagar"], max(_v("saldo_iva"), 0))]
        elif _imp == "iibb" and _v("iibb") is not None:
            _dif = [("saldo", _s["saldo"], _v("iibb"))]
        _dif = [f"{n} {_ar(b)}" for n, a, b in _dif if abs(a - b) > 1]
        if _dif:
            _obs.append(f"El papel de liquidaciones de {_x['mes'][4:]}/{_x['mes'][:4]} tiene otro importe: " + "; ".join(_dif))
    DJ[_imp] = dict(s=_s, corte=d_(_x["mes"]) if _x["mes"] else None, obs="; ".join(_obs),
                    f=f"DDJJ de {_nom} presentada, último período hasta el cierre" + (f" ({_x['archivo']})" if _x["mes"] else ""),
                    det=f"Período {_x['mes'][4:]}/{_x['mes'][:4]}, presentada el {_x['presentada']}" if _x["mes"] else "")
    print(f"DDJJ {_nom}: {DJ[_imp]['det'] or 'SIN DATO'} {_s} {DJ[_imp]['obs']}")
_iva, _ib = DJ["iva"]["s"], DJ["iibb"]["s"].get("saldo")
D1, D2, I2 = (r2(_iva.get(k)) for k in ("tecnico", "libre", "pagar"))
D4, I1 = (None, None) if _ib is None else (r2(max(-_ib, 0)), r2(max(_ib, 0)))
I4 = r2((sh or 0) + (pyp or 0)) if PS else None
I4_F, I4_C = PAPEL_M + ", bloques TSH y PyP", CORTE_P
if HASTA and BOL["seh"][HASTA - 1] is not None:   # con la boleta del último mes: lo devengado que vence después
    I4_C = d_(fuentes.MESES_AAAAMM[HASTA - 1])
    I4, I4_F = BOL["a_pagar"](I4_C.strftime("%Y%m%d")), "Boletas municipales devengadas hasta el corte y con vencimiento posterior (hoja 'Tasas municipales')"
hj = PS["hoja"] if PS else ""

_n = lambda t: fuentes._sin_tildes(t).lower()
# Bancos: los del balance anterior (config) + los que tienen carpeta en 03-Bancos y Conciliaciones
bancos = [list(b) for b in CFG.get("bancos", [])]
for nom, meses in BANC.items():
    if not any(_n(nom)[:5] in _n(b[0]) for b in bancos):
        bancos.append([f"Banco {nom.title()} Cta. Cte.", None, ""])
filas_a = [("a.1", "Caja en pesos", ant("a.1"), "Pedido a la farmacia (arqueo al cierre); lo cruza la auditoría", 3, None, None, "", "En el pedido al cliente (pedidos centralizados)")]
# Saldo de cada cuenta al cierre (17/12/2026): último movimiento del extracto depurado del mes del cierre. Una cuenta en
# descubierto va en cero acá y con su línea en j) Deudas Financieras.
SALDOS_CIERRE, SALDOS_INICIO, RP_VINC = fuentes.saldos_al_cierre(_C), fuentes.saldos_al_inicio(), {}
_carp = lambda cta: next((nb for nb in BANC if _n(nb)[:5] in _n(cta)), None)
ASIG = {}
for nb in BANC:
    ks = [k for k, b in enumerate(bancos) if _carp(b[0]) == nb]
    puestas, sin_linea = fuentes.asignar_saldos([(bancos[k][0], bancos[k][1]) for k in ks], SALDOS_CIERRE.get(nb.upper(), []),
                                                SALDOS_INICIO.get(nb.upper(), []))
    ASIG.update({ks[i]: v for i, v in puestas.items()})
    for x in sin_linea:
        ASIG[len(bancos)] = (*x, False)
        bancos.append([f"Banco {nb.title()} Cta. Cte. {x[0] or '(otra)'}", None, "Cuenta que no estaba en el balance anterior"])
for k, (cta, v25, obs) in enumerate(bancos):
    carpeta, cod = _carp(cta), f"a.{k + 2}"
    donde, val, corte = (f"03-Bancos y Conciliaciones/{carpeta}" if carpeta else ""), None, None
    if k in ASIG:
        nro, saldo, ruta, dudosa = ASIG[k]
        donde += f", {os.path.basename(ruta)}" + (f" (cuenta {nro})" if nro else "")
        if saldo is None:
            nota = "El saldo del extracto no coincide con el saldo final del banco: revisar"
        else:
            val, corte, RP_VINC[cod] = max(r2(saldo), 0), _C, (ruta, "'Extractos'!A1")
            nota = f"Saldo deudor ({saldo:,.2f}): va en j) Deudas Financieras" if saldo < 0 else ""
        if dudosa:
            nota = "; ".join(filter(None, [nota, "Confirmar que sea esta cuenta: el banco tiene más de una en el balance anterior"]))
    elif carpeta and SALDOS_CIERRE.get(carpeta.upper()):
        nota = f"El extracto de {CIERRE[3:]} es de otra cuenta del banco: confirmar si esta sigue abierta"
    elif carpeta:
        nota = f"Carpeta del banco en la unidad, sin extracto de {CIERRE[3:]}"
    else:
        nota = "En la unidad no hay extractos de este banco: confirmar si sigue abierta"
    filas_a.append((cod, cta, v25, EXTR, 1, val, corte, donde, "; ".join(filter(None, [obs, nota]))))

# Bancos en moneda extranjera (22/12/2026): config "moneda_extranjera": {importe (en pesos), corte, detalle, obs}
ME = CFG.get("moneda_extranjera") or {}
_fch = lambda x: x and date.fromisoformat(x)
filas_a.append(("a.me", "Bancos en moneda extranjera", ant("a.me"), "Extracto de la cuenta en moneda extranjera × tipo de cambio comprador del cierre", 2,
                ME.get("importe"), _fch(ME.get("corte")), ME.get("detalle", ""), ME.get("obs", "") if ME else "Confirmar si la sociedad tiene cuentas en moneda extranjera"))

# Impuesto Ley 25.413 (22/12/2026): saldo anterior, crédito y débito en líneas separadas. Cálculo en fuentes.ley_25413
LEY_CUBRE, LEY_PCT, LEY_ANT = LEY["cubre"], LEY["pct"], LEY["ant"]
LEY_FALTA = []
for b, ms in sorted(LEY_CUBRE.items()):
    f = [m for m in fuentes.MESES_AAAAMM if m not in ms]
    if f:
        LEY_FALTA.append(f"{b} " + (f"{len(f)} meses (de {f[0][4:]}/{f[0][:4]} a {f[-1][4:]}/{f[-1][:4]})" if len(f) > 3
                                    else ", ".join(f"{m[4:]}/{m[:4]}" for m in f)))
LEY_NOM = {"MICRO": "Microempresa", "PEQUEÑA": "Pequeña empresa", "GENERAL": "Régimen general"}.get(LEY["categoria"], LEY["categoria"].capitalize())
LEY_CAT = (f"{LEY_NOM} desde {LEY_CFG.get('desde', 's/d')} (Sistema Registral de ARCA): se computa el {LEY_PCT:.0%}" if LEY["categoria"]
           else f"FALTA la categoría MiPyME: se tomó el {LEY_PCT:.0%}")


def ley_linea(cod, cual, nombre):
    x = LEY["lados"][cual]
    donde = f"Total del ejercicio {x['total']:,.2f}. " + "; ".join(f"{b}: {sum(v or 0 for v in vs):,.2f}" for b, vs in sorted(x["por"].items()))
    obs = "; ".join(filter(None, [
        LEY_CAT, f"Menos {x['usado']:,.2f} usado para pagar anticipos" if x["usado"] else LEY_CFG.get("sct") or "FALTA controlar en el SCT si se usó para pagar anticipos",
        "INCOMPLETO, faltan extractos: " + "; ".join(LEY_FALTA) if LEY_FALTA else "", LEY_CFG.get("nota", "")])) if LEY_CUBRE else "Sin extractos depurados"
    return (cod, nombre, None, f"Extractos bancarios: impuesto al {'crédito' if cual == 'credito' else 'débito'} del ejercicio × % de la categoría MiPyME, menos lo usado en anticipos (SCT)", 1,
            x["valor"], _C if x["valor"] is not None else None, donde if LEY_CUBRE else "", obs)


if LEY_ANT["valor"] is None:
    LEY_ANT_D, LEY_ANT_O = "", "Falta lo usado en la DDJJ de Ganancias anterior (config ley_25413.usado_ddjj)" if LEY_ANT["saldo"] else "Falta el balance legalizado anterior"
else:
    LEY_ANT_D = f"Saldo del balance {LEY_ANT['saldo']:,.2f} − usado en la DDJJ de Ganancias {LEY_ANT['usado'] or 0:,.2f} = remanente {LEY_ANT['remanente']:,.2f}"
    LEY_ANT_O = (f"33% a crédito y {LEY_ANT['perdida']:,.2f} a la cuenta 'Impuesto Ley 25.413'" if LEY_ANT["remanente"] else "Sin remanente") + \
                (f". REVISAR: la DDJJ usó {LEY_ANT['exceso']:,.2f} más que el saldo del balance" if LEY_ANT["exceso"] else "")

NOM_FCI = {"FRANCES": "FCI BBVA (Francés)", "COMAFI": "FCI Comafi", "GALICIA": "FCI Galicia", "HSBC": "FCI HSBC"}
fci25 = CFG.get("fci_2025", {})
filas_b = []
# Saldo FCI (03/12/2026): sale SOLO del Cuadro FCI banco (saldo final del ultimo mes por banco = resumen de inversiones de
# Galicia / cuenta custodia de BBVA). DRIVE - FCI ya no se usa. Sin cuadro, la fila queda Pendiente con el aviso.
FUENTE_FCI = "Cuadro FCI banco (fci-cuadro-banco): saldo final al cierre por banco, de los resúmenes de inversiones del banco"
_cuadro = os.path.basename(FCIB_ARCH) if FCIB_ARCH else ""
for k, banco in enumerate(sorted(set(FCIB_SALDOS) | set(fci25)), 1):
    sal = FCIB_SALDOS.get(banco)
    filas_b.append((f"b.{k}", NOM_FCI.get(banco, f"FCI {banco.title()}"), fci25.get(banco), FUENTE_FCI, 1,
                    sal and r2(sal[0]), sal and d_(sal[1]),
                    f"03-Bancos y Conciliaciones/FCI/{_cuadro}, hoja Cuadro FCI, columna Saldo final" if sal else "",
                    "" if sal else ("El cuadro no trae este banco" if FCIB_ARCH else "Falta el Cuadro FCI banco: correr fci-cuadro-banco")))
    if sal and sal[2]:
        RP_VINC[f"b.{k}"] = (FCIB_ARCH, sal[2])
if not filas_b:
    filas_b = [("b.1", "Fondos comunes de inversión", None, FUENTE_FCI, 1, None, None, "",
                "El Cuadro FCI banco no trae fondos" if FCIB_ARCH else "Falta el Cuadro FCI banco en 03-Bancos y Conciliaciones/FCI: correr fci-cuadro-banco")]

G25 = CFG.get("ganancias_2025") or {}
RET = CFG.get("retenciones_ganancias") or {}
PRES = CFG.get("prestamos") or {}
ANTC = CFG.get("anticipos_ganancias") or {}  # si está, pisa lo que sale de los comprobantes de la carpeta Ganancias
gan_f = f"DDJJ Ganancias 2025 (04-Balances y EECC/2026/Ganancias/{DDJJG})" if DDJJG else "DDJJ Ganancias del ejercicio anterior (no está en 04-Balances y EECC/2026/Ganancias)"
ant_txt = (f"04-Balances y EECC/2026/Ganancias: {ANT_G['n_vep']} cuota(s) por VEP; {ANT_G['n_comp']} 'compensado'" if ANT_G else "")
ant_obs = (f"Incluye las cuotas compensadas (${ANT_G['comp']:,.2f}). Falta controlarlo contra el SCT" if ANT_G else "No hay comprobantes de anticipos en 04-Balances y EECC/2026/Ganancias")
deudas_b = [list(x) for x in CFG.get("deudas_bancarias", [])]
# Cuentas en descubierto al cierre (17/12/2026): saldo del extracto del mes del cierre, cada banco con su línea en j)
_bco = lambda t: (lambda b: "BBVA" if b == "FRANCES" else b)(fuentes._banco_txt(t))
DEUDA_BCO = {}
for _b, _cs in SALDOS_CIERRE.items():
    for _cta, _s, _r in _cs:
        _x = DEUDA_BCO.setdefault(_bco(_b) or _b, {"saldo": 0.0, "cuentas": [], "dudas": []})
        if _s is None:
            _x["dudas"].append(_cta or os.path.basename(_r))
        elif _s < 0:
            _x["saldo"] = round(_x["saldo"] - _s, 2)
            _x["cuentas"].append(f"{_b} cuenta {_cta or 's/n'}: {_s:,.2f} ({os.path.basename(_r)})")
for _b, _x in DEUDA_BCO.items():
    if _x["cuentas"] and not any(_bco(d[0]) == _b for d in deudas_b):
        deudas_b.append([f"Banco {'BBVA (Francés)' if _b == 'BBVA' else _b.title()} Cta. Cte. (saldo deudor)", None, ""])


def deuda_banco(cta, obs):
    """(saldo, corte, dónde, observación) de una línea de saldo deudor; sin extracto del cierre queda Pendiente."""
    x = DEUDA_BCO.get(_bco(cta))
    if not x or (x["dudas"] and not x["cuentas"]):
        return None, None, "", "; ".join(filter(None, [obs, "El saldo del extracto no coincide con el saldo final del banco: revisar" if x else f"Falta el extracto de {CIERRE[3:]}"]))
    return x["saldo"], _C, "; ".join(x["cuentas"]), "; ".join(filter(None, [obs, "" if x["cuentas"] else "Sin descubierto al cierre", "Revisar: " + ", ".join(x["dudas"]) if x["dudas"] else ""]))


# Existencia final (17/12/2026): stock valorizado del cliente. Config "stock": {importe, vencida, valuacion, nota} manda sobre el archivo
STK, STK_CFG = fuentes.stock_final(), CFG.get("stock") or {}
STK_V = STK_CFG["importe"] if STK_CFG.get("importe") is not None else STK["importe"]
if STK_CFG.get("importe") is not None:
    STK_DONDE, STK_OBS = STK_CFG.get("fuente", "Config, clave 'stock'"), STK_CFG.get("nota", "")
elif STK_V is not None:
    STK_DONDE = f"Stock farmacias/{os.path.basename(STK['archivo'])}, hoja {STK['hoja']}: " + ", ".join(f"{n} ({c})" for n, _, c in STK["farmacias"])
    STK_OBS = "; ".join(x for x in ("Falta confirmar si el costo incluye IVA y si hay mercadería vencida", STK["obs"]) if x)
else:
    STK_DONDE, STK_OBS = "", f"Sin existencia final: {STK['motivo']}"
    print(f"AVISO existencia final: {STK['motivo']}", file=sys.stderr)

HASTA_CIERRE = fuentes.MESES_AAAAMM[-1]
SIND_FALTA = fuentes.sind_faltantes([d.split()[0] for d in SIND[2]])
# Agente de recaudación (22/12/2026): config "agente_recaudacion": {importe, corte, detalle, obs}
AGR = CFG.get("agente_recaudacion") or {}

# (código, cuenta, saldo 2025, fuente acordada, fase, saldo según fuente, corte, dónde está el dato, observación)
PAT = [
    ("a", "Caja y Bancos", filas_a),
    ("b", "Inversiones", filas_b),
    ("c", "Créditos por Ventas", [
        ("c.1", "Deudores por ventas", ant("c.1"), "Se pide a SOY: obras sociales y tarjetas a cobrar", 3, None, None, "", "En el pedido al cliente"),
    ]),
    ("d", "Créditos Fiscales", [
        ("d.1", "IVA saldo técnico a favor", ant("d.1"), DJ["iva"]["f"], 1, D1, DJ["iva"]["corte"], DJ["iva"]["det"], DJ["iva"]["obs"]),
        ("d.2", "IVA saldo de libre disponibilidad a favor", ant("d.2"), DJ["iva"]["f"], 1, D2, DJ["iva"]["corte"], DJ["iva"]["det"], DJ["iva"]["obs"]),
        ("d.3", "Saldo a favor Impuesto a las Ganancias", ant("d.3"), gan_f + ", menos lo compensado en el SCT", 1,
         None if G25.get("saldo_favor") is None else r2(G25["saldo_favor"] - (G25.get("compensado") or 0)), _fch(G25.get("fecha")),
         G25.get("nota", ""), "" if G25 else "Falta leer la DDJJ (PDF escaneado)"),
        ("d.4", "Saldo a favor Ingresos Brutos", ant("d.4"), DJ["iibb"]["f"], 1, D4, DJ["iibb"]["corte"], DJ["iibb"]["det"], DJ["iibb"]["obs"]),
        ("d.5", "Crédito Ley 25.413 – saldo del ejercicio anterior", ant("d.5"), "Balance legalizado anterior − lo usado en la DDJJ de Ganancias; del remanente, 33% a crédito y el resto a pérdida", 1,
         LEY_ANT["valor"], _C if LEY_ANT["valor"] is not None else None, LEY_ANT_D, LEY_ANT_O),
        ley_linea("d.5a", "credito", "Impuesto al Crédito bancario Ley 25.413 – ejercicio en curso"),
        ley_linea("d.5b", "debito", "Impuesto al Débito bancario Ley 25.413 – ejercicio en curso"),
        ("d.6", "Retenciones Impuesto a las Ganancias", ant("d.6"), "Mis Retenciones ARCA (fisco-ar arca-mis-retenciones), impuesto 217, fechas del ejercicio", 1,
         RET.get("importe"), RET.get("corte") and date.fromisoformat(RET["corte"]),
         f"{RET.get('cantidad')} retenciones del {RET.get('desde')} al {RET.get('hasta')} (consulta del {RET.get('consulta')})" if RET else "",
         RET.get("obs", "") if RET else "Falta correr la consulta (config: retenciones_ganancias)"),
        ("d.7", "Anticipos Impuesto a las Ganancias", ant("d.7"), "SCT ARCA: todos los anticipos del ejercicio, pagados o compensados (22/12)", 1,
         ANTC.get("importe") if ANTC else (ANT_G and r2(ANT_G["vep"] + ANT_G["comp"])),
         (ANTC.get("corte") and date.fromisoformat(ANTC["corte"])) if ANTC else (ANT_G and date(2026, 11, 19)),
         ANTC.get("detalle", "") if ANTC else ant_txt, ANTC.get("obs", "") if ANTC else ant_obs),
    ]),
    ("e", "Bienes de Cambio", [
        ("e.1", "Mercadería de reventa", ant("e.1"), "Stock valorizado a precio de costo que informa el cliente (SharePoint) → 'Cuadro de stock' (hoja Ajustes)", 3, None,
         _C if STK_V is not None else None, STK_DONDE, STK_OBS),
    ]),
    ("f", "Créditos Fiscales no corrientes", [
        ("f.1", "Quebranto impositivo", ant("f.1"), "DDJJ Ganancias del ejercicio anterior (acumulado al inicio, usado, remanente)", 1,
         G25.get("quebranto"), G25.get("fecha_quebranto") and date.fromisoformat(G25["fecha_quebranto"]), G25.get("nota_quebranto", ""), G25.get("obs_quebranto", "")),
        ("f.2", "Impuesto diferido – ajuste por inflación impositivo", ant("f.2"), "Hoja Ganancias: sesión aparte con el socio a cargo", 4, None, None, "", ""),
    ]),
    ("g", "Deudas Comerciales", [
        ("g.1", "Proveedores", ant("g.1"), "Se pide a SOY: saldo de proveedores al cierre", 3, None, None, "", ""),
    ]),
    ("h", "Deudas Sociales", [
        ("h.1", "Sueldos, cargas sociales y sindicatos a pagar", None if all(ant(k) is None for k in ("h.1", "h.2", "h.3")) else sum(ant(k) or 0 for k in ("h.1", "h.2", "h.3")),
         "Costo del Balance del último mes (hoja Sueldos) + sindicatos (22/12)", 1,
         F931_ULT[1] and r2(F931_ULT[1]["costo_eerr"] + (SIND[0] or 0)), F931_ULT[0] and d_(F931_ULT[0]),
         "; ".join(filter(None, [f"02-Sueldos y F.931/{F931_ULT[0][:4]}/{F931_ULT[1]['archivo']}: {F931_ULT[1]['costo_eerr']:,.2f}" if F931_ULT[1] else "",
                                 "Sindicatos (T&S): " + "; ".join(SIND[2]) if SIND[1] else ""])),
         "; ".join(filter(None, [f"Último F.931 en la unidad: {F931_ULT[0]}" if F931_ULT[0] != HASTA_CIERRE else "",
                                 "Sin pagos en T&S de " + ", ".join(SIND_FALTA) if SIND_FALTA else ""]))),
        ("h.4", "Planes de facilidades de pago ARCA", ant("h.4"), "Mis Facilidades ARCA: capital pendiente, sin intereses futuros", 1, PLAN_PEND if PLAN_DET else None,
         fuentes.PLANES_CORTE if PLAN_DET else None, f"0 - ESTUDIO/{os.path.basename(fuentes.PLANES)}, hoja PLANES VIGENTES" if PLAN_DET else "",
         "; ".join(x for x in [
             ("; ".join(PLAN_DET) + ". Revisar desafectación de pagos") if PLAN_DET else (f"Sin planes vigentes en el informe {os.path.basename(fuentes.PLANES)}" if fuentes.PLANES else "Ningún INFORME_PLANES_FACILIDADES de 0 - ESTUDIO trae la sociedad relevada"),
             (f"No quedó relevada en {', '.join(fuentes.PLANES_SALTEADOS)}: se usa un informe anterior; volver a correr planes-facilidades-arca" if fuentes.PLANES_SALTEADOS and fuentes.PLANES else ""),
         ] if x)),
    ]),
    ("i", "Deudas Fiscales", [
        ("i.1", "IIBB a pagar", ant("i.1"), DJ["iibb"]["f"], 1, I1, DJ["iibb"]["corte"], DJ["iibb"]["det"], DJ["iibb"]["obs"]),
        ("i.2", "IVA a pagar", ant("i.2"), DJ["iva"]["f"], 1, I2, DJ["iva"]["corte"], DJ["iva"]["det"], DJ["iva"]["obs"]),
        ("i.3", "Provisión Impuesto a las Ganancias", ant("i.3"), "Hoja Ganancias: impuesto determinado (fórmula)", 2, None, None, "", ""),
        ("i.4", "Tasas municipales a pagar (Seguridad e Higiene + PyP del último mes)", ant("i.4"), I4_F, 1, I4, I4_C,
         "Seguridad e Higiene, publicidad y marquesinas" if I4_F.startswith("Boletas") else f"hoja {hj}: fila {sh_f} (S&H {sh or 0:,.2f}) + fila {pyp_f} (PyP {pyp or 0:,.2f})" if PS else "", ""),
        ("i.5", "Agente de recaudación: percepciones y retenciones a depositar", ant("i.5"), "ARBA y AGIP: declaración de la 2ª quincena del mes de cierre", 2,
         AGR.get("importe"), _fch(AGR.get("corte")), AGR.get("detalle", ""), AGR.get("obs", "") if AGR else "Falta controlar en ARBA y AGIP si la sociedad es agente"),
    ]),
    ("j", "Deudas Financieras", [(f"j.{k}", cta, v25, EXTR, 1, *deuda_banco(cta, obs)) for k, (cta, v25, obs) in enumerate(deudas_b, 1)] + [
        (f"j.{len(deudas_b) + 1}", "Préstamos bancarios (capital, sin intereses no devengados)", ant("j.prestamos"),
         "Cuadro de marcha de préstamos (bancos-bva): valor nominal sin intereses futuros", 1,
         PRES.get("capital"), PRES.get("corte") and date.fromisoformat(PRES["corte"]), PRES.get("detalle", ""),
         "; ".join(x for x in (PRES.get("obs", ""), CFG.get("obs_prestamos", "")) if x)),
    ]),
    ("k", "Otras Deudas no corrientes", [
        ("k.1", "Impuesto diferido", ant("k.1"), "Hoja Ganancias: sesión aparte con el socio a cargo", 4, None, None, "", ""),
    ]),
]

SIN_DET = COMP.get("rubros_sin_detalle", {})
for letra, rubro, cuentas in PAT:
    if letra in SIN_DET:
        cuentas.append((f"{letra}.s", "Saldo del balance anterior sin detalle por cuenta", SIN_DET[letra],
                        "Balance legalizado anterior: no trae la Nota 2 de este rubro por cuenta", 4, 0, None, "", "Solo para el comparativo"))
# Cuentas que el balance anterior trae y el modelo no tiene (config "cuentas_extra": {letra: [[cuenta, saldo 2025, fuente]]})
for letra, rubro, cuentas in PAT:
    for k, (cta, v25, fte) in enumerate(COMP.get("cuentas_extra", {}).get(letra, []), 1):
        cuentas.append((f"{letra}.x{k}", cta, v25, fte or "A definir", 2, None, None, "", "Cuenta del balance anterior"))

rp = hoja("Resumen Patrimonial", "RESUMEN PATRIMONIAL — recopilación de saldos al cierre (hoja de trabajo)",
          [7, 24, 44, 17, 14, 18, 18, 56, 6, 12, 12, 58, 52])
rp["A4"] = ("'Saldo según fuente' = último dato disponible de la fuente acordada, con su fecha en 'Corte del dato'. "
            f"Si el corte es anterior al {CIERRE} queda Provisorio; vacío = Pendiente. 'Saldo al cierre' = fuente + ajustes.")
rp["A4"].font = NOTA
encabezado(rp, 5, ["Código", "Rubro (Nota 2)", "Cuenta", "Saldo según fuente", "Ajustes", f"Saldo al {CIERRE}",
                   f"Saldo al {CIERRE_ANT}", "Fuente acordada", "Fase", "Estado", "Corte del dato", "Dónde está el dato (archivo, hoja, fila)", "Observaciones"])
RPF = {}
fila = 6
for letra, rubro, cuentas in PAT:
    for cod, cuenta, ant, fuente, fase, valor, corte, donde, obs in cuentas:
        rp.cell(fila, 1, cod)
        rp.cell(fila, 2, f"{letra}) {rubro}")
        rp.cell(fila, 3, cuenta)
        d = rp.cell(fila, 4, valor)
        entrada(d)
        num(d)
        if cod in RP_VINC and isinstance(valor, (int, float)):
            d.hyperlink = _vinc(*RP_VINC[cod])
            d.hyperlink.tooltip = ("Ir a: " + os.path.basename(RP_VINC[cod][0]) + f" → {RP_VINC[cod][1]}")[:250]
            d.font = FONT_VINC
        num(rp.cell(fila, 5, f'=SUMIFS(Ajustes!$F:$F,Ajustes!$D:$D,"Patrimonial",Ajustes!$E:$E,$A{fila},Ajustes!$I:$I,"<>Descartado")'))
        c = rp.cell(fila, 6, f"=N(D{fila})+E{fila}")
        num(c)
        c.font = B
        num(rp.cell(fila, 7, ant))
        rp.cell(fila, 8, fuente)
        rp.cell(fila, 9, fase).alignment = Alignment(horizontal="center")
        rp.cell(fila, 10, f'=IF(D{fila}="","Pendiente",IF(K{fila}="","Cargado",IF(K{fila}<DATE({_C.year},{_C.month},{_C.day}),"Provisorio","Cargado")))')
        k = rp.cell(fila, 11, corte)
        k.number_format = "dd/mm/yyyy"
        entrada(k)
        rp.cell(fila, 12, donde)
        rp.cell(fila, 13, obs)
        for col in range(1, 14):
            rp.cell(fila, col).border = CAJA
            if col in (8, 12, 13):
                rp.cell(fila, col).alignment = Alignment(wrap_text=True, vertical="top")
        RPF[cod] = fila
        fila += 1
for _cod in ("d.5a", "d.5b"):   # con extractos o datos faltantes el crédito queda Provisorio aunque esté el mes del cierre
    if LEY_FALTA or not LEY["categoria"] or not LEY_CFG.get("sct"):
        rp.cell(RPF[_cod], 10, f'=IF(D{RPF[_cod]}="","Pendiente","Provisorio")')
rp.freeze_panes = "D6"
RP_FIN = fila - 1

# ============================================================ Ajustes
aj = hoja("Ajustes", "AJUSTES — cuadro de stock y ajustes manuales (fase 4)", [6, 12, 46, 14, 34, 18, 26, 34, 13, 16])
aj["A5"] = "CUADRO DE STOCK (existencia final)"
aj["A5"].font = B
stock = [("Existencia según inventario de la farmacia al cierre", True),
         ("Menos: mercadería vencida / destruida", True),
         ("Más / menos: diferencias de valuación (costo de reposición)", True)]
for i, (t, inp) in enumerate(stock):
    r = 6 + i
    aj.cell(r, 3, t)
    c = aj.cell(r, 6)
    entrada(c)
    num(c)
aj.cell(9, 3, "Existencia final ajustada → Resumen Patrimonial e.1").font = B
c = aj.cell(9, 6, '=IF(F6="","",F6+N(F7)+N(F8))')
num(c)
c.font = B
STOCK_CELL = "Ajustes!F9"

aj["A11"] = "AJUSTES MANUALES (suman en la hoja destino; 'Descartado' no suma)"
aj["A11"].font = B
encabezado(aj, 12, ["Nº", "Fecha", "Concepto", "Hoja destino", "Línea (concepto exacto o código)", "Importe (+ suma / − resta)",
                    "Contrapartida", "Respaldo (link o archivo)", "Estado", "Responsable"])
dv1 = DataValidation(type="list", formula1='"Resultados,Patrimonial"', allow_blank=True)
dv2 = DataValidation(type="list", formula1='"Propuesto,Aprobado,Descartado"', allow_blank=True)
aj.add_data_validation(dv1)
aj.add_data_validation(dv2)
for r in range(13, 53):
    aj.cell(r, 1, r - 12)
    for col in range(1, 11):
        aj.cell(r, col).border = CAJA
    for col in (2, 3, 4, 5, 6, 7, 8, 9, 10):
        entrada(aj.cell(r, col))
    num(aj.cell(r, 6))
    dv1.add(aj.cell(r, 4))
    dv2.add(aj.cell(r, 9))
aj.freeze_panes = "A13"

# e.1 con fórmula del cuadro de stock
rp.cell(RPF["e.1"], 4, f'=IF({STOCK_CELL}="","",{STOCK_CELL})')
rp.cell(RPF["e.1"], 4).fill = PatternFill()
if STK_V is not None:
    aj["F6"] = STK_V
    if STK_DONDE:
        aj["H6"] = STK_DONDE
        aj["H6"].alignment = Alignment(wrap_text=True, vertical="top")
    if STK_CFG.get("importe") is None:
        for c in (aj["F6"], aj["H6"], rp.cell(RPF["e.1"], 12)):
            c.hyperlink = _vinc(STK["archivo"], f"'{STK['hoja']}'!{STK['celda']}" if STK["celda"] else None)
            c.font = FONT_VINC
    det = ([f"{n}: {v:,.2f}" for n, v, _ in STK["farmacias"]] if len(STK["farmacias"]) > 1 else []) + [f"{k}: {v:,.2f}" for k, v in STK["rubros"].items()]
    aj["F6"].comment = Comment((STK_CFG.get("nota") or "Importe del config") if STK_CFG.get("importe") is not None else
                               f"Stock al {CIERRE} a precio de costo, {STK['unidades']:,.0f} unidades.\n" + "\n".join(det), "armar-balance",
                               width=380, height=60 + 17 * len(det))
if STK_CFG.get("vencida"):
    aj["F7"] = -abs(STK_CFG["vencida"])
if STK_CFG.get("valuacion"):
    aj["F8"] = STK_CFG["valuacion"]

# ============================================================ Anexo 1 Bienes de uso
a1 = hoja("Anexo 1", "ANEXO 1 — EVOLUCIÓN DE LOS BIENES DE USO", [26, 15, 13, 13, 15, 15, 13, 15, 15, 16, 16])
encabezado(a1, 5, ["Rubro", "Valor al inicio", "Altas", "Bajas", "Valor al cierre", "Amort. acum. inicio", "Bajas",
                   "Amort. del ejercicio", "Amort. acum. cierre", f"Valor residual {CIERRE}", f"Valor residual {CIERRE_ANT}"])
for i, rubro in enumerate(["Muebles y útiles", "Instalaciones", "Llave de negocio"]):
    r = 6 + i
    a1.cell(r, 1, rubro)
    for col in (2, 3, 4, 6, 7, 8):
        entrada(a1.cell(r, col))
    a1.cell(r, 5, f"=N(B{r})+N(C{r})-N(D{r})")
    a1.cell(r, 9, f"=N(F{r})-N(G{r})+N(H{r})")
    a1.cell(r, 10, f"=E{r}-I{r}")
    a1.cell(r, 11, 0)
    for col in range(2, 12):
        num(a1.cell(r, col))
        a1.cell(r, col).border = CAJA
a1.cell(9, 1, "TOTALES")
for col in range(2, 12):
    num(a1.cell(9, col, f"=SUM({L(col)}6:{L(col)}8)"))
total(a1, 9, 11)
a1["A11"] = "Fuente: balance anterior (valores de origen) + facturas de compra de bienes de uso del ejercicio (COMPRA DE EQUIPOS en el Maestro). Fase 4."
a1["A11"].font = NOTA
rr.cell(AMORT_ROW, 15, f"='Anexo 1'!H9+N{AMORT_ROW}")

# ============================================================ Clasificación gastos → Anexo 2
# Distribución por función del Anexo 2: la del balance anterior de la sociedad (config "anexo2");
# si todavía no está, % de un balance de referencia como punto de partida (se pueden pisar).
PCT_DEFECTO = {
    "Alquileres y Expensas": (1, 0, 0), "Gastos bancarios": (1, 0, 0), "Gastos de mantenimiento": (1, 0, 0),
    "Gastos de sistemas": (0, 1, 0), "Comisiones de tarjetas": (0, 1, 0), "Movilidad y viáticos": (0.35, 0.65, 0),
    "Honorarios profesionales": (0.2845, 0.7155, 0), "Imprenta y Papelería": (0.4, 0.6, 0),
    "Impuesto a los Ingresos Brutos": (0, 1, 0), "Impuestos, tasas y contribuciones": (1, 0, 0), "Impuesto Ley 25.413": (1, 0, 0), "Intereses": (0, 0, 1),
    "IVA Crédito Fiscal no computable": (0, 1, 0), "Residuos patogénicos": (0, 1, 0),
    "Servicios de luz, gas, teléfono, internet": (0.3, 0.7, 0), "Servicios de vigilancia": (1, 0, 0),
    "Servicios varios": (0.7, 0.3, 0), "Sueldos y cargas sociales": (0, 1, 0), "Sindicatos y obras sociales": (0, 1, 0), "Amortizaciones de bienes de uso": (1, 0, 0),
}
A2C = COMP.get("anexo2", {})
_cuentas = list(PCT_DEFECTO) + [c for c in A2C if c not in PCT_DEFECTO]
CUENTAS = [(c,) + tuple(A2C[c]) if c in A2C else (c, None, None, None, None) for c in _cuentas]
MAPA = {
    "IIBB": "Impuesto a los Ingresos Brutos",
    "IVA Prorrateo": "IVA Crédito Fiscal no computable",
    "Sueldos y Cargas Sociales": "Sueldos y cargas sociales",
    "Sindicatos y obras sociales (FATFA, OSPF, ADEF)": "Sindicatos y obras sociales",
    "Matricula Colegio Farmaceuticos": ("Impuestos, tasas y contribuciones", "A definir con el socio a cargo"),
    "Seguridad e Higiene": "Impuestos, tasas y contribuciones",
    "Publicidad y Propaganda (tasa)": "Impuestos, tasas y contribuciones",
    "Marquesinas (tasa)": "Impuestos, tasas y contribuciones",
    "Municipalidad (ABL y servicios generales)": "Impuestos, tasas y contribuciones",
    "Publicidad comprada (cartelería, folletos)": "Servicios varios",
    "Metrogas": "Servicios de luz, gas, teléfono, internet",
    "Agua": "Servicios de luz, gas, teléfono, internet",
    "Luz (Edesur)": "Servicios de luz, gas, teléfono, internet",
    "Cámara de Farmacias (cuota)": ("Impuestos, tasas y contribuciones", "¿Cuota gremial con cuenta propia?"),
    "Internet / telefonía": "Servicios de luz, gas, teléfono, internet",
    "Gastos Bancarios": "Gastos bancarios",
    "Servicios financieros": "Gastos bancarios",
    "Intereses de Prestamos": "Intereses",
    "Intereses por descubierto": "Intereses",
    "Intereses por facilidades de pago": "Intereses",
    "Intereses fiscales": "Intereses",
    "Impuesto Ley 25.413": "Impuesto Ley 25.413",
    "Comisiones de tarjetas": "Comisiones de tarjetas",
    "Gastos de tarjetas": "Comisiones de tarjetas",
    "Comisiones de Mercado Libre": "Comisiones de tarjetas",
    "Comisiones de Mercado Envíos": ("Comisiones de tarjetas", "¿Movilidad o comisiones?"),
    "Gastos IVA Compras": "Servicios varios",
    "Alquileres": "Alquileres y Expensas",
    "Expensas": "Alquileres y Expensas",
    "Gastos de comercialización": "Servicios varios",
    "Gastos de mantenimiento": "Gastos de mantenimiento",
    "Gastos de mantenimiento bienes de uso": "Gastos de mantenimiento",
    "Gastos de limpieza": "Gastos de mantenimiento",
    "Gastos de sistemas": "Gastos de sistemas",
    "Gastos de transporte": "Movilidad y viáticos",
    "Combustibles": "Movilidad y viáticos",
    "Gastos varios": "Servicios varios",
    "Refrigerio": "Servicios varios",
    "Gastos de representación": "Servicios varios",
    "Uniformes": "Servicios varios",
    "Seguros": ("Servicios varios", "¿Cuenta propia 'Seguros'?"),
    "Honorarios por servicios": "Honorarios profesionales",
    "Servicios médicos": "Honorarios profesionales",
    "Imprenta y papelería": "Imprenta y Papelería",
    "Residuos patogénicos": "Residuos patogénicos",
    "Seguridad": "Servicios de vigilancia",
    "Indemnización por despido": ("Sueldos y cargas sociales", "¿Exponer aparte?"),
    "Amortización bienes de uso": "Amortizaciones de bienes de uso",
}
MAPA.update(CFG.get("mapa_anexo2", {}))
cl = hoja("Clasificación gastos", "CLASIFICACIÓN DE GASTOS → ANEXO 2 (estandarizar con el socio a cargo)",
          [38, 38, 17, 34, 3, 38, 15, 15, 15, 16, 9, 9, 9])
encabezado(cl, 5, ["Línea del Resumen de Resultados", "Cuenta del Anexo 2", "Total ejercicio", "Observación", "",
                   "Cuenta del Anexo 2", f"Adm. {A_ANT}", f"Comerc. {A_ANT}", f"Financ. {A_ANT}", f"Total {A_ANT}", "% Adm.", "% Com.", "% Fin."])
r = 6
for e, n, f, fa, o, t in LINEAS:
    if t not in ("pres", "alq", "exp", "agua", "gasto", "gc", "matr", "sind", "muni", "banco", "descub", "planes", "intfis", "ley", "amort", "boleta"):
        continue
    m = MAPA.get(n, "")
    obs = ""
    if isinstance(m, tuple):
        m, obs = m
    cl.cell(r, 1, n)
    c = cl.cell(r, 2, m)
    entrada(c)
    num(cl.cell(r, 3, f"=INDEX('Resumen Resultados'!$O:$O,MATCH(A{r},'Resumen Resultados'!$A:$A,0))"))
    cl.cell(r, 4, obs)
    for col in range(1, 5):
        cl.cell(r, col).border = CAJA
    r += 1
CL_FIN = r - 1
cl.cell(r, 1, "Total")
num(cl.cell(r, 3, f"=SUM(C6:C{CL_FIN})"))
total(cl, r, 4)
CL_TOT = r
dvc = DataValidation(type="list", formula1=f"=$F$6:$F${5 + len(CUENTAS)}", allow_blank=True)
cl.add_data_validation(dvc)
dvc.add(f"B6:B{CL_FIN}")
for i, (cta, a, cm, fi, tt) in enumerate(CUENTAS):
    rr_ = 6 + i
    cl.cell(rr_, 6, cta)
    for col, v in zip((7, 8, 9, 10), (a, cm, fi, tt)):
        num(cl.cell(rr_, col, v))
    if tt:
        for col, s_ in zip((11, 12, 13), ("G", "H", "I")):
            cl.cell(rr_, col, f"=IF($J{rr_}=0,0,{s_}{rr_}/$J{rr_})").number_format = "0.0%"
    else:
        for col, v in zip((11, 12, 13), PCT_DEFECTO.get(cta, (1, 0, 0))):
            c = cl.cell(rr_, col, v)
            c.number_format = "0.0%"
            entrada(c)
    for col in range(6, 14):
        cl.cell(rr_, col).border = CAJA
cl.cell(5 + len(CUENTAS) + 2, 6, ("Los % por defecto repiten la distribución del Anexo 2 del balance anterior; se pueden pisar." if A2C
       else "Sin balance anterior: los % (amarillo) son los de un balance de referencia como punto de partida; revisar.")).font = NOTA

a2 = hoja("Anexo 2", "ANEXO 2 — CUADRO DE GASTOS (art. 64 ap. I inc. b, Ley 19.550)", [42, 18, 18, 18, 18, 18])
encabezado(a2, 5, ["Nombre de la cuenta", f"Total gastos al {CIERRE}", "Gastos de Administración", "Gastos de Comercialización",
                   "Gastos Financieros", f"Total gastos al {CIERRE_ANT}"])
for i, (cta, a, cm, fi, tt) in enumerate(CUENTAS):
    r = 6 + i
    cr = 6 + i  # misma fila en la tabla de criterio
    a2.cell(r, 1, cta)
    num(a2.cell(r, 2, f"=SUMIFS('Clasificación gastos'!$C:$C,'Clasificación gastos'!$B:$B,A{r})"))
    num(a2.cell(r, 3, f"=B{r}*'Clasificación gastos'!K{cr}"))
    num(a2.cell(r, 4, f"=B{r}*'Clasificación gastos'!L{cr}"))
    num(a2.cell(r, 5, f"=B{r}*'Clasificación gastos'!M{cr}"))
    num(a2.cell(r, 6, tt))
    for col in range(1, 7):
        a2.cell(r, col).border = CAJA
A2_TOT = 6 + len(CUENTAS)
a2.cell(A2_TOT, 1, "TOTALES")
for col in range(2, 7):
    num(a2.cell(A2_TOT, col, f"=SUM({L(col)}6:{L(col)}{A2_TOT - 1})"))
total(a2, A2_TOT, 6)

# ============================================================ Nota 2
n2 = hoja("Nota 2", "NOTA 2 — DETALLE DE LOS PRINCIPALES RUBROS", [52, 20, 20])
encabezado(n2, 5, ["Rubro / cuenta", CIERRE, CIERRE_ANT])
N2TOT = {}
r = 6
for letra, rubro, cuentas in PAT:
    n2.cell(r, 1, f"{letra}) {rubro}").font = B
    for col in range(1, 4):
        n2.cell(r, col).fill = CELESTE
    r += 1
    ini = r
    for cod, cuenta, *_ in cuentas:
        n2.cell(r, 1, "    " + cuenta)
        num(n2.cell(r, 2, f"='Resumen Patrimonial'!F{RPF[cod]}"))
        num(n2.cell(r, 3, f"='Resumen Patrimonial'!G{RPF[cod]}"))
        r += 1
    n2.cell(r, 1, "TOTAL")
    num(n2.cell(r, 2, f"=SUM(B{ini}:B{r - 1})"))
    num(n2.cell(r, 3, f"=SUM(C{ini}:C{r - 1})"))
    total(n2, r, 3)
    N2TOT[letra] = r
    r += 2

# ============================================================ Anexo 3 CMV
a3 = hoja("Anexo 3", "ANEXO 3 — DETERMINACIÓN DEL COSTO DE LAS MERCADERÍAS VENDIDAS", [48, 20, 20])
encabezado(a3, 5, ["", CIERRE, CIERRE_ANT])
filas_a3 = [
    ("EXISTENCIA INICIAL", f"='Resumen Patrimonial'!G{RPF['e.1']}", (COMP.get("anexo3") or [None] * 3)[0]),
    ("MÁS: COMPRAS DEL EJERCICIO (gravadas / no gravadas)", f"='Resumen Resultados'!O{RRF['Compras de mercadería']}", (COMP.get("anexo3") or [None] * 3)[1]),
    ("MENOS: EXISTENCIA FINAL", f"='Resumen Patrimonial'!F{RPF['e.1']}", (COMP.get("anexo3") or [None] * 3)[2]),
]
for i, (t, f, v) in enumerate(filas_a3):
    a3.cell(6 + i, 1, t).font = B
    num(a3.cell(6 + i, 2, f))
    num(a3.cell(6 + i, 3, v))
a3.cell(9, 1, "COSTO DE MERCADERÍAS VENDIDAS")
num(a3.cell(9, 2, "=B6+B7-B8"))
num(a3.cell(9, 3, "=C6+C7-C8" if COMP.get("anexo3") else None))
total(a3, 9, 3)
a3["A11"] = "Si la existencia final no está cargada, el CMV queda igual a las compras + existencia inicial (resultado no definitivo)."
a3["A11"].font = NOTA

# ============================================================ Ganancias
gn = hoja("Ganancias", "IMPUESTO A LAS GANANCIAS — determinación (a completar con el socio a cargo)", [52, 20, 20, 12, 20, 34])
gn["A5"] = "Resultado contable antes de Impuesto a las Ganancias"
gn["A6"] = "Más: gastos no deducibles"
gn["A7"] = "Más / menos: ajuste por inflación impositivo"
gn["A8"] = "Más / menos: otros ajustes impositivos"
gn["A9"] = "Ganancia neta"
gn["A10"] = "Menos: quebrantos de ejercicios anteriores " + (G25.get("nota_quebranto_corta") or "(DDJJ Ganancias del ejercicio anterior)")
gn["A11"] = "GANANCIA NETA IMPONIBLE"
for r in (6, 7, 8, 10):
    entrada(gn.cell(r, 2))
for r in range(5, 12):
    num(gn.cell(r, 2))
    gn.cell(r, 2).border = CAJA
GN_ER = None  # se completa al armar ER
gn["B9"] = "=B5+N(B6)+N(B7)+N(B8)"
gn["B11"] = "=MAX(0,B9-N(B10))"
gn["B10"] = "='Resumen Patrimonial'!F" + str(RPF["f.1"])
gn["A9"].font = gn["A11"].font = B
gn["A13"] = "Escala (Ley 27.630) — ACTUALIZAR a la vigente para el ejercicio"
gn["A13"].font = B
encabezado(gn, 14, ["Ganancia neta imponible acumulada: más de $", "A $", "Pagarán $", "Más el %", "Sobre el excedente de $", "Origen"])
escala = [(0, 34703523.08, 0, 0.25, 0), (34703523.08, 347035230.79, 8675880.77, 0.30, 34703523.08),
          (347035230.79, None, 102375393.08, 0.35, 347035230.79)]
for i, fila_e in enumerate(escala):
    r = 15 + i
    for j, v in enumerate(fila_e):
        c = gn.cell(r, 1 + j, v if v is not None else "En adelante")
        entrada(c)
        c.border = CAJA
        if j == 3:
            c.number_format = "0%"
        elif v is not None:
            num(c)
    gn.cell(r, 6, "Escala del balance 2025 (Nota 5 d)")
gn["A19"] = "¿Escala actualizada para este ejercicio? (SI / NO)"
gn["B19"] = "NO"
entrada(gn["B19"])
gn["A21"] = "IMPUESTO DETERMINADO"
gn["B21"] = "=IF(B11<=0,0,IF(B11<=B15,B11*D15,IF(B11<=B16,C16+(B11-E16)*D16,C17+(B11-E17)*D17)))"
gn["A22"] = "Menos: anticipos (Resumen Patrimonial d.7)"
gn["B22"] = f"='Resumen Patrimonial'!F{RPF['d.7']}"
gn["A23"] = "Menos: retenciones (Resumen Patrimonial d.6)"
gn["B23"] = f"='Resumen Patrimonial'!F{RPF['d.6']}"
gn["A24"] = "Menos: impuesto a los débitos y créditos Ley 25.413 (Resumen Patrimonial d.5, d.5a y d.5b)"
gn["B24"] = "=" + "+".join(f"'Resumen Patrimonial'!F{RPF[k]}" for k in ("d.5", "d.5a", "d.5b"))
gn["A25"] = "Saldo a pagar / (a favor)"
gn["B25"] = "=B21-B22-B23-B24"
for r in range(21, 26):
    num(gn.cell(r, 2))
    gn.cell(r, 2).border = CAJA
gn["A24"].alignment = Alignment(wrap_text=True, vertical="top")
gn["A21"].font = gn["A25"].font = B
gn["A27"] = "El impuesto determinado va al Estado de Resultados y a la Provisión (Resumen Patrimonial i.3). Impuesto diferido: pendiente (el socio a cargo)."
gn["A27"].font = NOTA
rp.cell(RPF["i.3"], 4, "=Ganancias!B21")
rp.cell(RPF["i.3"], 4).fill = PatternFill()
rp.cell(RPF["i.3"], 12, "Fórmula: hoja Ganancias, celda B21")

# ============================================================ Estado de Resultados
er = hoja("Estado de Resultados", "ESTADO DE RESULTADOS COMPARATIVO (expresado en pesos)", [58, 22, 22])
encabezado(er, 5, ["Ejercicio finalizado el:", CIERRE, CIERRE_ANT])
RRO = lambda n: f"'Resumen Resultados'!O{RRF[n]}"
ER25 = COMP.get("er") or [None] * 12
ER = [
    ("Ingresos por ventas de bienes", f"={RRO('Total ventas')}", ER25[0], False),
    ("Costo de las mercaderías vendidas (Anexo 3)", "=-'Anexo 3'!B9", ER25[1], False),
    ("Ganancia Bruta", "=B6+B7", ER25[2], True),
    ("Gastos de Administración (Anexo 2)", f"=-'Anexo 2'!C{A2_TOT}", ER25[3], False),
    ("Gastos de Comercialización (Anexo 2)", f"=-'Anexo 2'!D{A2_TOT}", ER25[4], False),
    ("Gastos Financieros (Anexo 2)", f"=-'Anexo 2'!E{A2_TOT}", ER25[5], False),
    ("Ganancia (Pérdida) Ordinaria", "=B8+B9+B10+B11", ER25[6], True),
    ("Resultado Financiero y por Tenencia (incl. RECPAM)", f"={RRO('Rendimiento FCI')}", ER25[7], False),
    ("Otros Ingresos", f"={RRO('Otros ingresos')}", ER25[8], False),
    ("Ganancia (Pérdida) del ejercicio antes de Impuesto a las Ganancias", "=B12+B13+B14", ER25[9], True),
    ("Impuesto a las Ganancias", "=-Ganancias!B21", ER25[10], False),
    ("RESULTADO DEL EJERCICIO", "=B15+B16", ER25[11], True),
]
for i, (t, f, v, tot) in enumerate(ER):
    r = 6 + i
    er.cell(r, 1, t)
    num(er.cell(r, 2, f))
    num(er.cell(r, 3, v))
    for col in range(1, 4):
        er.cell(r, col).border = CAJA
    if tot:
        total(er, r, 3)
ER_RES = 17
gn["B5"] = "='Estado de Resultados'!B15"
num(gn["B5"])

# ============================================================ Evolución del PN
pn = hoja("Evolución PN", "ESTADO DE EVOLUCIÓN DEL PATRIMONIO NETO", [30, 15, 16, 16, 14, 14, 18, 18, 19, 19])
encabezado(pn, 5, ["Rubros", "Capital social", "Ajuste de capital", "Total aportes", "Reserva legal", "Otras reservas",
                   "Resultados no asignados", "Total ganancias reservadas", f"Total PN {CIERRE}", f"Total PN {CIERRE_ANT}"])
pn.cell(6, 1, "Saldos al inicio")
PN0 = COMP.get("pn_inicio") or {}
for col, k in zip((2, 3, 5, 6, 7), ("capital", "ajuste", "reserva_legal", "otras_reservas", "rna")):
    c = pn.cell(6, col, PN0.get(k))
    num(c)
    if not PN0:
        entrada(c)
pn.cell(7, 1, "Distribución de utilidades / dividendos")
for col in (2, 3, 5, 6, 7):
    entrada(pn.cell(7, col))
    num(pn.cell(7, col))
pn.cell(8, 1, "Resultado del ejercicio")
num(pn.cell(8, 7, f"='Estado de Resultados'!B{ER_RES}"))
pn.cell(9, 1, "Saldos al cierre")
for r in (6, 7, 8, 9):
    if r == 9:
        for col in (2, 3, 5, 6, 7):
            num(pn.cell(9, col, f"=SUM({L(col)}6:{L(col)}8)"))
    num(pn.cell(r, 4, f"=N(B{r})+N(C{r})"))
    num(pn.cell(r, 8, f"=N(E{r})+N(F{r})+N(G{r})"))
    num(pn.cell(r, 9, f"=D{r}+H{r}"))
    for col in range(1, 11):
        pn.cell(r, col).border = CAJA
for r, v in zip((6, 7, 8, 9), COMP.get("pn_2025") or [None] * 4):
    num(pn.cell(r, 10, v))
total(pn, 9, 10)
pn["A11"] = ("Saldos al inicio = saldos al cierre del balance legalizado anterior." if PN0
             else "Pendiente: falta el balance legalizado anterior; cargar los saldos al inicio (amarillo).")
pn["A11"].font = NOTA

# ============================================================ Situación Patrimonial
sp = hoja("Situación Patrimonial", "ESTADO DE SITUACIÓN PATRIMONIAL COMPARATIVO (expresado en pesos)", [52, 22, 22])
encabezado(sp, 5, ["", CIERRE, CIERRE_ANT])
N2 = lambda letra, col: f"='Nota 2'!{col}{N2TOT[letra]}"
SP = [
    ("ACTIVO", None, None, "titulo"),
    ("ACTIVO CORRIENTE", None, None, "sub"),
    ("Caja y Bancos (Nota 2 - a)", N2("a", "B"), N2("a", "C"), ""),
    ("Inversiones (Nota 2 - b)", N2("b", "B"), N2("b", "C"), ""),
    ("Créditos por Ventas (Nota 2 - c)", N2("c", "B"), N2("c", "C"), ""),
    ("Créditos Fiscales (Nota 2 - d)", N2("d", "B"), N2("d", "C"), ""),
    ("Bienes de Cambio (Nota 2 - e)", N2("e", "B"), N2("e", "C"), ""),
    ("TOTAL DE ACTIVO CORRIENTE", "=SUM(B8:B12)", "=SUM(C8:C12)", "tot"),
    ("ACTIVO NO CORRIENTE", None, None, "sub"),
    ("Bienes de Uso (Anexo 1)", "='Anexo 1'!J9", "='Anexo 1'!K9", ""),
    ("Créditos Fiscales no corrientes (Nota 2 - f)", N2("f", "B"), N2("f", "C"), ""),
    ("TOTAL DE ACTIVO NO CORRIENTE", "=B15+B16", "=C15+C16", "tot"),
    ("TOTAL DE ACTIVO", "=B13+B17", "=C13+C17", "tot"),
    ("PASIVO", None, None, "titulo"),
    ("PASIVO CORRIENTE", None, None, "sub"),
    ("Deudas Comerciales (Nota 2 - g)", N2("g", "B"), N2("g", "C"), ""),
    ("Deudas Sociales (Nota 2 - h)", N2("h", "B"), N2("h", "C"), ""),
    ("Deudas Fiscales (Nota 2 - i)", N2("i", "B"), N2("i", "C"), ""),
    ("Deudas Financieras (Nota 2 - j)", N2("j", "B"), N2("j", "C"), ""),
    ("TOTAL DE PASIVO CORRIENTE", "=SUM(B21:B24)", "=SUM(C21:C24)", "tot"),
    ("PASIVO NO CORRIENTE", None, None, "sub"),
    ("Otras Deudas no corrientes (Nota 2 - k)", N2("k", "B"), N2("k", "C"), ""),
    ("TOTAL DE PASIVO NO CORRIENTE", "=B27", "=C27", "tot"),
    ("TOTAL DE PASIVO", "=B25+B28", "=C25+C28", "tot"),
    ("PATRIMONIO NETO (según estado correspondiente)", "='Evolución PN'!I9", "='Evolución PN'!J9", "tot"),
    ("TOTAL DE PASIVO Y PATRIMONIO NETO", "=B29+B30", "=C29+C30", "tot"),
    ("Diferencia Activo − (Pasivo + PN)  → debe dar 0", "=ROUND(B18-B31,2)", "=ROUND(C18-C31,2)" if COMP else None, "dif"),
]
for i, (t, fb, fc, k) in enumerate(SP):
    r = 6 + i
    sp.cell(r, 1, t)
    if fb:
        num(sp.cell(r, 2, fb))
        num(sp.cell(r, 3, fc))
    if k == "titulo":
        sp.cell(r, 1).font = Font(bold=True, underline="single")
    elif k == "sub":
        sp.cell(r, 1).font = B
    elif k == "tot":
        total(sp, r, 3)
    elif k == "dif":
        sp.cell(r, 1).font = NOTA
    if k in ("", "tot", "dif"):
        for col in range(1, 4):
            sp.cell(r, col).border = CAJA
assert sp["A18"].value == "TOTAL DE ACTIVO" and sp["A31"].value.startswith("TOTAL DE PASIVO Y")

# ============================================================ Flujo de efectivo
fe = hoja("Flujo de Efectivo", "ESTADO DE FLUJO DE EFECTIVO COMPARATIVO (método indirecto)", [62, 22, 22])
encabezado(fe, 5, ["", CIERRE, CIERRE_ANT])
EF = lambda col: f"='Situación Patrimonial'!{col}8+'Situación Patrimonial'!{col}9"
var_act = lambda f: f"=-('Situación Patrimonial'!B{f}-'Situación Patrimonial'!C{f})"
var_pas = lambda f: f"='Situación Patrimonial'!B{f}-'Situación Patrimonial'!C{f}"
FE25 = COMP.get("flujo") or [None] * 22
FE = [
    ("Variaciones del efectivo", None, None, "sub"),
    ("Efectivo al inicio del ejercicio", "=C8", FE25[0], ""),                       # 7
    ("Efectivo al cierre del ejercicio", EF("B"), FE25[1], ""),                     # 8
    ("Aumento (Disminución) neto de efectivo", "=B8-B7", FE25[2], "tot"),          # 9
    ("Causas de las variaciones del efectivo", None, None, "sub"),                      # 10
    ("Actividades operativas", None, None, "sub"),                                      # 11
    ("Resultado del ejercicio", f"='Estado de Resultados'!B{ER_RES}", FE25[3], ""),  # 12
    ("Depreciación de bienes de uso", "='Anexo 1'!H9", FE25[4], ""),                          # 13
    ("Créditos por ventas", var_act(10), FE25[5], ""),                             # 14
    ("Créditos fiscales", var_act(11), FE25[6], ""),                                # 15
    ("Bienes de cambio", var_act(12), FE25[7], ""),                                 # 16
    ("Créditos fiscales no corrientes", var_act(16), FE25[8], ""),                    # 17
    ("Deudas comerciales", var_pas(21), FE25[9], ""),                             # 18
    ("Deudas sociales", var_pas(22), FE25[10], ""),                                  # 19
    ("Deudas fiscales", var_pas(23), FE25[11], ""),                                  # 20
    ("Deudas financieras", var_pas(24), FE25[12], ""),                                   # 21
    ("Otras deudas no corrientes", var_pas(27), FE25[13], ""),                                 # 22
    ("Variación RECPAM / resultados financieros", "=-'Estado de Resultados'!B13", FE25[14], ""),  # 23
    ("Flujo neto de efectivo de las actividades operativas", "=SUM(B12:B23)", FE25[15], "tot"),  # 24
    ("Actividades de inversión", None, None, "sub"),                                    # 25
    ("Pago por compras de bienes de uso", "=-'Anexo 1'!C9", FE25[16], ""),                     # 26
    ("Flujo neto de efectivo de las actividades de inversión", "=B26", FE25[17], "tot"),       # 27
    ("Actividades de financiación", None, None, "sub"),                                 # 28
    ("Resultados financieros y por tenencia generados por efectivo", "='Estado de Resultados'!B13", FE25[18], ""),  # 29
    ("Distribución de utilidades", "='Evolución PN'!I7", FE25[19], ""),                        # 30
    ("Flujo neto de efectivo de las actividades de financiación", "=B29+B30", FE25[20], "tot"),  # 31
    ("Aumento (Disminución) neto de efectivo", "=B24+B27+B31", FE25[21], "tot"),   # 32
    ("Diferencia con la variación del efectivo → debe dar 0", "=ROUND(B32-B9,2)", "=ROUND(C32-C9,2)" if COMP.get("flujo") else None, "dif"),
]
for i, (t, fb, fc, k) in enumerate(FE):
    r = 6 + i
    fe.cell(r, 1, t)
    if fb is not None:
        num(fe.cell(r, 2, fb))
        num(fe.cell(r, 3, fc))
    if k == "sub":
        fe.cell(r, 1).font = B
    elif k == "tot":
        total(fe, r, 3)
    elif k == "dif":
        fe.cell(r, 1).font = NOTA
    if k != "sub":
        for col in range(1, 4):
            fe.cell(r, col).border = CAJA
assert fe["A24"].value.startswith("Flujo neto de efectivo de las actividades operativas")
assert fe["A32"].value.startswith("Aumento")
assert sp["A10"].value.startswith("Créditos por Ventas") and sp["A27"].value.startswith("Otras Deudas")
assert er["A17"].value == "RESULTADO DEL EJERCICIO" and er["A13"].value.startswith("Resultado Financiero")

# ============================================================ Respaldos (de las fuentes, no del EERR)
ci = wb.create_sheet("Compras imputadas")
ci["A1"] = "Respaldo: compras por proveedor y mes, reclasificadas con el Maestro de Proveedores (papel mensual o libro del Portal IVA del mes)."
ci["A1"].font = NOTA
encabezado(ci, 3, ["Proveedor", "Cuenta del Maestro", "Línea del Balance"] + MESES + ["Total"])
_acc = collections.OrderedDict()
for i, m in enumerate(fuentes.MESES_AAAAMM):
    for concepto, costo, prov, cuenta, *_ in fuentes.DETALLE_COMPRAS.get(m, []):
        _acc.setdefault((prov, str(cuenta or ""), concepto), [0.0] * 12)[i] += costo
_r = 4
for (prov, cuenta, concepto), vs in sorted(_acc.items(), key=lambda x: -abs(sum(x[1]))):
    ci.cell(_r, 1, prov); ci.cell(_r, 2, cuenta); ci.cell(_r, 3, concepto)
    for i, v in enumerate(vs):
        if v:
            num(ci.cell(_r, 4 + i, round(v, 2)))
    num(ci.cell(_r, 16, f"=SUM(D{_r}:O{_r})"))
    _r += 1
for col, w in zip("ABC", (40, 30, 30)):
    ci.column_dimensions[col].width = w

# Alquileres por locador: contrato, facturado y qué se tomó (reunión 15/12)
al = hoja("Alquileres", "ALQUILERES POR LOCADOR — contrato, facturado y qué se tomó", [46, 12, 18, 18, 18, 14, 80])
al["A3"] = ("El contrato se compara con el TOTAL de la factura (con IVA); al Balance va el costo sin IVA. Sin factura: contrato (amarillo). "
            "Las filas REVISAR son para controlar a mano con la planilla de alquileres.")
al["A3"].font = NOTA
encabezado(al, 5, ["Local — locador", "Mes", "Contrato", "Facturado (total)", "Al Balance", "Origen", "Observación"])
_r = 6
for nom, con_, fac_, cos_, res_ in ALQ_DET:
    for i in range(HASTA):
        v, niv, nota = res_[i]
        if niv is None and not nota:
            continue
        for j, x in enumerate([nom, MESES[i], con_[i] or None, fac_[i] or None, v, {1: "Factura", 2: "Contrato", 0: "Sin libro"}.get(niv, "—"), nota]):
            c = al.cell(_r, 1 + j, x)
            c.border = CAJA
            if j in (2, 3, 4):
                num(c)
        if niv in (0, 2):
            al.cell(_r, 5).fill = COLOR_AUTO if niv == 2 else COLOR_FALTA
        _r += 1
if ALQ_OTROS:
    _r += 1
    al.cell(_r, 1, "Facturas con cuenta ALQUILERES de quien no figura como locador en la planilla (están en el Balance): REVISAR").font = B
    _r += 1
    for (cu, prov), (tt, cc) in ALQ_OTROS.items():
        for i in range(HASTA):
            if tt[i] or cc[i]:
                for j, x in enumerate([f"{prov} ({cu})", MESES[i], None, tt[i], cc[i], "Factura", "REVISAR: no está en la planilla de alquileres"]):
                    c = al.cell(_r, 1 + j, x)
                    c.border = CAJA
                    if j in (3, 4):
                        num(c)
                _r += 1
al.freeze_panes = "C6"

PRES_HOJAS, PRES_CTRL = [], []
if PRES.get("vigentes") or PRES_CUOTAS:
    PRES_HOJAS = ["Préstamos"]
    pz = hoja("Préstamos", "PRÉSTAMOS BANCARIOS — capital al cierre y cuotas pagadas en el ejercicio", [14, 22, 13, 18, 18, 18, 20, 18, 70])
    pz["A4"] = ("Capital al cierre = saldo después de la última cuota pagada hasta el cierre. Al resultado va solo el interés de las cuotas pagadas: "
                "IVA, percepciones y seguro no se suman. AMARILLO = provisorio; ROJO = falta el dato del banco.")
    pz["A4"].font = NOTA
    encabezado(pz, 5, ["Banco", "Préstamo", "Otorgado", "Importe", "Tasa anual", "Capital al cierre", "Cuotas pagadas", "", "Fuente y observación"])
    _r = 6
    for x in PRES.get("vigentes", []):
        for j, v in enumerate([x["banco"], x["nro"], x.get("otorgado") and date.fromisoformat(x["otorgado"]), x.get("importe"), x.get("tna"),
                               x.get("capital"), x.get("pagas"), None, x.get("obs", "")], 1):
            c = pz.cell(_r, j, v)
            c.border = CAJA
            if j in (4, 6):
                num(c)
            elif j == 3:
                c.number_format = "dd/mm/yyyy"
            elif j == 5:
                c.number_format = "0.00%"
        if x.get("capital") is None:
            pz.cell(_r, 6).fill = COLOR_FALTA
        elif x.get("provisorio"):
            pz.cell(_r, 6).fill = COLOR_AUTO
        _r += 1
    pz.cell(_r, 1, "TOTAL")
    num(pz.cell(_r, 6, f"=SUM(F6:F{_r - 1})"))
    total(pz, _r, 9)
    _cap = _r
    _r += 2
    encabezado(pz, _r, ["Banco", "Préstamo", "Fecha de pago", "Cuota pagada", "Capital", "Interés (al Balance)", "IVA, percepciones y seguro", "Saldo de capital", "Observación"])
    _r += 1
    _ini = _r
    for x in sorted(PRES_CUOTAS, key=lambda x: (x["banco"], x["nro"], x["fecha"])):
        for j, v in enumerate([x["banco"], x["nro"], date.fromisoformat(x["fecha"]), x["pagado"], x.get("capital"), x["interes"],
                               (f"=D{_r}-E{_r}-F{_r}" if x["interes"] is not None else None), x.get("saldo"), x.get("obs", "")], 1):
            c = pz.cell(_r, j, v)
            c.border = CAJA
            if 4 <= j <= 8:
                num(c)
            elif j == 3:
                c.number_format = "dd/mm/yyyy"
        if x["interes"] is None:
            pz.cell(_r, 6).fill = COLOR_FALTA
        _r += 1
    if PRES_CUOTAS:
        pz.cell(_r, 1, "TOTAL")
        for j in (4, 5, 6, 7):
            num(pz.cell(_r, j, f"=SUM({L(j)}{_ini}:{L(j)}{_r - 1})"))
        total(pz, _r, 9)
    _prov = sum(1 for x in PRES.get("vigentes", []) if x.get("capital") is None or x.get("provisorio"))
    PRES_CTRL = [("Préstamos: capital de la hoja 'Préstamos' = Resumen Patrimonial", f"=ROUND('Préstamos'!F{_cap}-{PRES.get('capital') or 0},2)",
                  '=IF(ABS(C{r})<1,"OK","REVISAR")', "Revisar el config de préstamos."),
                 ("Préstamos con el capital provisorio o sin leer en el banco", _prov, '=IF(C{r}=0,"OK","PENDIENTE")', "Leer el saldo en la pantalla del banco."),
                 ("Cuotas de préstamos sin el interés separado", sum(1 for x in PRES_CUOTAS if x["interes"] is None),
                  '=IF(C{r}=0,"OK","PENDIENTE")', "Pedir el detalle de la cuota al banco. Ver 'Préstamos'.")]

# ============================================================ Tarjetas (17/12/2026): ¿se pagó el resumen en término?
TARJ_CTRL = []
if TARJ:
    tj = hoja("Tarjetas", "TARJETAS DE LA SOCIEDAD — pago del resumen: T&S contra el extracto", [10, 34, 16, 14, 14, 14, 14, 14, 70])
    tj["A4"] = ("El vencimiento es el que cargó el equipo en T&S. Si el pago es posterior, o no aparece, pedir el resumen de la tarjeta: "
                "el interés financiero y el punitorio solo figuran ahí ('Información sobre intereses').")
    tj["A4"].font = NOTA
    encabezado(tj, 6, ["Mes", "Concepto (T&S)", "Importe", "Vencimiento", "Estado en T&S", "Banco", "Fecha de pago", "Días tarde", "Resultado"])
    for _r, x in enumerate(TARJ, 7):
        _res = ("FUERA DE TÉRMINO: pedir el resumen de la tarjeta" if (x["dias"] or 0) > 0 else "OK" if x["pago"] else "NO ENCONTRADO en los extractos depurados")
        for j, v in enumerate([x["mes"], x["concepto"], x["importe"], x["vto"], x["estado"], x["banco"], x["pago"],
                               max(x["dias"], 0) if x["dias"] is not None else None, _res], 1):
            c = tj.cell(_r, j, v)
            c.border = CAJA
            if j == 3:
                num(c)
            elif j in (4, 7):
                c.number_format = "dd/mm/yyyy"
        if _res != "OK":
            tj.cell(_r, 9).fill = COLOR_FALTA
    _z = 6 + len(TARJ)
    TARJ_CTRL = [("Tarjetas: resúmenes pagados fuera de término", f"=COUNTIF('Tarjetas'!I7:I{_z},\"FUERA*\")", '=IF(C{r}=0,"OK","REVISAR")', "Pedir el resumen de la tarjeta y cargar el interés. Ver 'Tarjetas'."),
                 ("Tarjetas: pagos que no están en los extractos", f"=COUNTIF('Tarjetas'!I7:I{_z},\"NO ENCONTRADO*\")", '=IF(C{r}=0,"OK","PENDIENTE")', "Falta el extracto del mes o se pagó por otro medio. Ver 'Tarjetas'.")]

su = wb.create_sheet("Sueldos")
su["A1"] = "Respaldo: F.931 por mes (02-Sueldos y F.931/AAAA). Contribuciones antes de retenciones (Subtotal), acuerdo 01/12."
su["A1"].font = NOTA
encabezado(su, 3, ["Mes", "Archivo", "Remun. con ART", "351 (subtotal)", "352 (subtotal)", "L.R.T. total a pagar (VI)", "028 Seguro de vida",
                   "Retenciones S.S.", "Retenciones O.S.", "Costo del Balance", "Empleados"])
for i, m in enumerate(fuentes.MESES_AAAAMM[:HASTA]):
    x = fuentes.f931(m)
    if not x:
        continue
    _r = su.max_row + 1
    for j, v in enumerate([MESES[i], x["archivo"], x["rem_art"], x["c351_bal"], x["c352_bal"], x["c312_bal"], x["c028"],
                           x.get("ret_ss"), x.get("ret_os"), x["costo_eerr"], x.get("empleados")]):
        c = su.cell(_r, 1 + j, v)
        if isinstance(v, float):
            num(c)
su.column_dimensions["B"].width = 40

# ============================================================ Origen por mes
og = hoja("Origen por mes", "ORIGEN DE LOS DATOS POR MES (gastos, CMV, Matrícula y FCI)", [12, 16, 46, 18, 18, 18, 60])
r = 5
og.cell(r, 1, "1. Gastos del libro de compras: de dónde sale cada mes").font = B
r += 1
encabezado(og, r, ["Mes", "Origen", "Detalle", "", "", "", ""])
r += 1
for i, m in enumerate(fuentes.MESES_AAAAMM):
    src, nota = ORIGEN[m]
    og.cell(r, 1, MESES[i])
    c = og.cell(r, 2, {"Papel": "Papel de trabajo", "Libro": "Libro Portal IVA + Maestro"}.get(src, "Sin dato"))
    c.fill = PatternFill() if src == "Papel" else COLOR_AUTO if src == "Libro" else COLOR_FALTA
    og.cell(r, 3, nota)
    og.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
    r += 1
og.cell(r, 1, "Reunión del 01/12: todas las compras salen de la hoja 'Compras portal iva' del papel mensual, reclasificadas con el Maestro "
              "(la clasificación del papel respalda la DDJJ de IVA y no se usa); los meses sin papel siguen con el libro de compras y el Maestro.").font = NOTA
r += 1
if CFG.get("sin_ncr"):
    og.cell(r, 1, "Esta sociedad no tiene NCR de recupero: sus notas de crédito de droguería son comunes y se restan"
                  + (f" ({CFG['sin_ncr']})" if isinstance(CFG["sin_ncr"], str) else "") + ".").font = NOTA
    r += 1
r += 1

og.cell(r, 1, "2. Papel de liquidaciones: de dónde sale cada mes de ventas, IIBB, prorrateo, Seguridad e Higiene y Publicidad").font = B
r += 1
encabezado(og, r, ["Concepto"] + MESES[:6] + [""])
r += 1
for c_ in ("Ventas gravadas", "Ventas exentas y no gravadas", "IIBB", "IVA Prorrateo", "Seguridad e Higiene", "Publicidad"):
    for k in range(2):
        og.cell(r, 1, c_ if k == 0 else "")
        for j in range(6):
            i = k * 6 + j
            if i >= HASTA:
                continue
            o_, f_ = fuentes.LIQ_ORIGEN[c_][i]
            cel = og.cell(r, 2 + j, f"{MESES[i]}: " + ("equipo" if (o_ == "" and LIQ[c_][i] is not None) else "AUTOMATICO" if o_ == "AUTOMATICO"
                                                     else "papel de trabajo" if o_ == "TRABAJO" else "sin dato"))
            cel.fill = COLOR_AUTO if o_ == "AUTOMATICO" else COLOR_TRAB if o_ == "TRABAJO" else PatternFill()
        r += 1
og.cell(r, 1, "Archivos: " + "; ".join(LIQ_NOTAS) + ". El Balance no lee el EERR (02/12): amarillo = AUTOMATICO, naranja = papel de trabajo mensual.").font = NOTA
r += 2

# Control de integridad (reunión 01/12): compras gravadas + exentas de la hoja = CMV + gastos de compras del Balance
og.cell(r, 1, "2b. Control de integridad: hoja 'Compras portal iva' = CMV + gastos de compras del Balance").font = B
r += 1
encabezado(og, r, ["Mes", "Archivo", "", "Total hoja (no grav. + exento + neto)", "CMV + gastos de compras en el Balance",
                   "Excluidos (bienes de uso / bloqueados / facturas del banco)", "Diferencia → Resultado"])
r += 1
filas_compras = [RRF[n] for e, n, f, fa, o, t in LINEAS if t in ("gc", "compra", "alq", "agua", "pres")]
lineas_compras = {e for e, n, f, fa, o, t in LINEAS if t in ("gc", "compra", "alq", "agua", "pres")}
OG_CTRL_INI = r
for i, m in enumerate(fuentes.MESES_AAAAMM):
    if i >= HASTA or m not in fuentes.CONTROL_COMPRAS:
        continue
    tot, agg, arch = fuentes.CONTROL_COMPRAS[m]
    # las facturas del banco no van al Balance: los gastos bancarios salen solo del extracto (03/12)
    excl = sum(v for c, v in agg.items() if c.startswith("EXCLUIDO") or c == "Gastos Bancarios")
    sin_linea = {c: v for c, v in agg.items() if c not in lineas_compras and not c.startswith("EXCLUIDO")
                 and c != "Gastos Bancarios" and abs(v) > 0.005}
    col = L(2 + i)
    og.cell(r, 1, MESES[i])
    og.cell(r, 2, arch)
    man_ = {x_: MANUAL_DELTA[(x_, i)] for x_ in filas_compras if (x_, i) in MANUAL_DELTA}  # cargas manuales sobre líneas de compras
    nv_ = sum(x_[1] for x_ in fuentes.NO_VA.get(m, []))  # NC marcadas NO VA: están en la hoja y no en el Balance
    num(og.cell(r, 4, round(tot - nv_ + sum(man_.values()), 2)))
    num(og.cell(r, 5, "=" + "+".join(f"'Resumen Resultados'!{col}{x}" for x in filas_compras)
               + (f"-{round(fuera_, 2)}" if (fuera_ := PRES_INT[i] + ALQ_CONTRATO[i] + (AGUAM[i] if AGUA_NIV[i] == 2 else 0.0)) else "")))  # menos lo que vino de la planilla de alquileres
    num(og.cell(r, 6, round(excl, 2)))
    og.cell(r, 7, f'=IF(ABS(D{r}-E{r}-F{r})<1,"OK","REVISAR: "&TEXT(D{r}-E{r}-F{r},"#,##0.00"))')
    if sin_linea:
        og.cell(r, 3, "Sin línea en el Balance: " + ", ".join(f"{c} {v:,.2f}" for c, v in sin_linea.items()))
    if nv_:
        og.cell(r, 3, "; ".join(filter(None, [og.cell(r, 3).value, f"Hoja {tot:,.2f} sin {len(fuentes.NO_VA[m])} NC marcadas NO VA ({nv_:,.2f})"])))
        og.cell(r, 3).alignment = Alignment(wrap_text=True, vertical="top")
    if man_:
        og.cell(r, 3, "; ".join(filter(None, [og.cell(r, 3).value, f"Hoja {tot:,.2f} más cargas manuales: " + ", ".join(
            f"{rr.cell(x_, 1).value} {v:,.2f}" for x_, v in man_.items())])))
        og.cell(r, 3).alignment = Alignment(wrap_text=True, vertical="top")
    for c_ in range(1, 8):
        og.cell(r, c_).border = CAJA
    r += 1
OG_CTRL_FIN = r - 1
og.cell(r, 1, "Si da REVISAR: hay compras de la hoja que no llegaron al Balance (cuenta del Maestro sin línea, ver columna C) o la hoja cambió después de generar el Balance.").font = NOTA
r += 2

# Control de lo copiado del EERR contra el papel de liquidaciones del equipo (criterio 02/12: todo sale del papel final)
og.cell(r, 1, "2c. Control contra el papel de liquidaciones: ventas, IIBB e IVA prorrateo (las tasas, en la hoja 'Tasas municipales')").font = B
r += 1
OG_PAP_INI, OG_PAP_FIN = r, r - 1
if PAPEL_EERR:
    og.cell(r, 1, f"Papel: {PAPEL_EERR['archivo']} (hoja EERR, nunca el AUTOMATICO). Solo se comparan los meses con ventas cargadas en el papel; "
                  "si da REVISAR, el EERR 2026 tiene un valor viejo o distinto: rehacerlo con armado-eerr --pisar o corregir el papel.").font = NOTA
    r += 1
    encabezado(og, r, ["Mes", "Concepto", "", "Papel de liquidaciones", "Balance (Resumen Resultados)", "Diferencia", "Resultado"])
    r += 1
    OG_PAP_INI = r
    for i in range(HASTA):
        vx, vg = PAPEL_EERR["Ventas exentas y no gravadas"][i], PAPEL_EERR["Ventas gravadas"][i]
        if not ((vx or 0) + (vg or 0)):
            continue
        for e in (x for x in CTRL_PAPEL if x != "Seguridad e Higiene"):
            n_rr = next(n for ee, n, *_ in LINEAS if ee == e)
            vp = PAPEL_EERR[e][i]
            og.cell(r, 1, MESES[i])
            og.cell(r, 2, n_rr)
            num(og.cell(r, 4, round(vp or 0, 2)))
            num(og.cell(r, 5, f"='Resumen Resultados'!{L(2 + i)}{RRF[n_rr]}"))
            num(og.cell(r, 6, f"=E{r}-D{r}"))
            og.cell(r, 7, f'=IF(ABS(F{r})<1,"OK","REVISAR")')
            for c_ in range(1, 8):
                og.cell(r, c_).border = CAJA
            r += 1
    OG_PAP_FIN = r - 1
else:
    og.cell(r, 1, "Sin papel de liquidaciones de la sociedad: no hay con qué comparar.").font = NOTA
    r += 1
r += 1
og.cell(r, 1, "3. Otras fuentes").font = B
r += 1
og.cell(r, 1, "Matrícula Colegio (T&S): " + "; ".join(MATR_NOTAS))
r += 1
og.cell(r, 1, f"Tasas municipales: {len(fuentes.BOLETAS)} renglones de boletas, detalle en la hoja 'Tasas municipales'")
r += 1
og.cell(r, 1, "Sindicatos y obras sociales (T&S): " + ("; ".join(SIND_NOTAS) or "sin pagos de FATFA, OSPF ni ADEF"))
r += 1
og.cell(r, 1, "Gastos bancarios (extractos depurados con extractico, 'Comisiones y gastos'): "
        + ("; ".join(GB_NOTAS) if GB_NOTAS else "sin extractos depurados en la carpeta de bancos")
        + ". Facturas del banco en compras (solo referencia, no van al Balance): "
        + f"{sum(COMPRAS_V.get('Gastos Bancarios', [0.0] * 12)[:HASTA]):,.2f}")
r += 1
og.cell(r, 1, "Intereses por descubierto (mismos extractos): " + ("; ".join(x_ for x_ in DES_NOTAS if not x_.startswith(("Tomados", "NO tomados"))) or "sin cargos")
        + ". Facturas del banco (INTERESES PAGADOS) excluidas porque ya están en el extracto: "
        + (", ".join(f"{m_[4:]}/{m_[2:4]} {p_[:24].strip()} {v_:,.2f}" for m_, p_, v_ in FACT_BCO) or "ninguna"))
r += 1
og.cell(r, 1, "Municipalidad (ABL y servicios generales, T&S): " + ("; ".join(MUNI_NOTAS) or "sin pagos de tasas municipales ni ABL"))
r += 1
og.cell(r, 1, "FCI (rendimiento y saldos): " + (os.path.basename(FCIB_ARCH) if FCIB_ARCH else "sin Cuadro FCI banco"))
r += 1
og.cell(r, 1, f"Planes de facilidades ARCA: {os.path.basename(fuentes.PLANES or '(sin informe)')} (hojas PLANES VIGENTES y DETALLE CUOTAS)")
r += 1
og.cell(r, 1, f"Intereses fiscales: {os.path.basename(INTF['archivo']) if INTF['archivo'] else 'SCT sin leer (falta la planilla Intereses fiscales del cierre)'}. " + "; ".join(INTF["notas"]))

# ============================================================ Ajuste por inflación contable (reunión 15/12/2026)
import ajuste_inflacion
AXI = ajuste_inflacion.agregar(globals(), fuentes.CONFIG_DIR)

# ============================================================ Controles
# ============================================================ Tasas municipales: una fila por mes y tasa, boleta contra papel
tm = hoja("Tasas municipales", "TASAS MUNICIPALES — boleta de cada mes contra el papel de liquidaciones", [12, 28, 18, 18, 18, 16, 90])
tm["A4"] = ("Al resultado va la BOLETA (con recargos); el papel solo cubre los meses sin boleta. El mes es el período que imprime la boleta, no la carpeta. "
            "En Florencio Varela la boleta trae todo junto y la cuota lleva el número del mes en que vence (cuota 11 = octubre).")
tm["A4"].font = NOTA
encabezado(tm, 5, ["Mes", "Tasa", "Boleta", "Papel de liquidaciones", "Diferencia", "Resultado", "Boletas"])
_r = 6
TASAS_FALTAN = []
for _e, _k, _n in (("Seguridad e Higiene", "seh", "Seguridad e Higiene"), ("Publicidad", "pub", "Publicidad y Propaganda"), ("Marquesinas", "marq", "Marquesinas")):
    _pap = (PAPEL_EERR or {}).get(_e) if _k == "seh" else (PAPEL_PYP or {}).get(_e)
    _pap = [(v if isinstance(v, (int, float)) and v else None) for v in (_pap or [None] * 12)]
    if not any(BOL[_k]) and not any(_pap[:HASTA]):
        continue
    for i, m in enumerate(fuentes.MESES_AAAAMM[:HASTA]):
        det = [x for x in fuentes.BOLETAS if x["tipo"] == _k and x["periodo"] == m]
        b_, p_ = BOL[_k][i], _pap[i]
        if b_ is None and _sin_boleta(_e, i):
            continue
        dud = _k == "seh" and i in BOL_DUDOSA
        b_ = BOL_DUDOSA[i] if dud else b_
        res = ("BOLETA DUDOSA" if dud else "FALTA BOLETA" if b_ is None else "SIN PAPEL" if p_ is None else "OK" if abs(b_ - p_) < 1 else "DISTINTO")
        if b_ is None:
            TASAS_FALTAN.append(f"{_n} {MESES[i]}")
        for j, v in enumerate([MESES[i], _n, b_, p_, (f"=C{_r}-D{_r}" if b_ is not None and p_ is not None else None), res,
                               "; ".join(f"{x['archivo']}: {x['importe']:,.2f}" + (f" (recargo {x['recargo']:,.2f})" if x["recargo"] else "")
                                         + (f", vto. {x['vto'][6:]}/{x['vto'][4:6]}/{x['vto'][:4]}" if x["vto"] else "") + (", escaneada" if x["ocr"] else "") for x in det)], 1):
            c = tm.cell(_r, j, v)
            c.border = CAJA
            if j in (3, 4, 5):
                num(c)
        tm.cell(_r, 6).fill = {"FALTA BOLETA": COLOR_AUTO if p_ is not None else COLOR_FALTA, "DISTINTO": COLOR_TRAB, "BOLETA DUDOSA": COLOR_FALTA}.get(res, PatternFill())
        if det:
            c = tm.cell(_r, 3)
            c.hyperlink, c.font = _vinc(det[0]["ruta"]), FONT_VINC
        _r += 1
_r += 1
for _t, _d in TASAS_DESDE.items():
    tm.cell(_r, 1, f"{_t}: cuenta municipal habilitada desde {_d[4:]}-{_d[:4]}; los meses anteriores no llevan boleta.")
    _r += 1
    for i, m in enumerate(fuentes.MESES_AAAAMM):   # si hay un dato anterior al alta, la fecha del config está mal o el dato no corresponde
        _p = ((PAPEL_EERR if _t == "Seguridad e Higiene" else PAPEL_PYP) or {}).get(_t) or [None] * 12
        _b = BOL[{"Seguridad e Higiene": "seh", "Publicidad": "pub"}.get(_t, "marq")][i]
        if m < _d and (_b or (isinstance(_p[i], (int, float)) and _p[i])):
            tm.cell(_r, 1, f"Aviso: {_t} {MESES[i]} es anterior al alta de la cuenta y tiene " + ("boleta (se tomó)" if _b else "importe en el papel (no se tomó)") + ": revisar tasas_desde")
            _r += 1
for x in BOL["avisos"] + [f"{y['archivo']}: {y['importe']:,.2f} reemplazada por una boleta del mismo período con vencimiento posterior" for y in BOL["reemplazadas"]]:
    tm.cell(_r, 1, "Aviso: " + x)
    _r += 1
tm.freeze_panes = "A6"

ct = hoja("Controles", "CONTROLES DEL BALANCE", [6, 70, 20, 14, 60])
encabezado(ct, 5, ["Nº", "Control", "Valor", "Resultado", "Qué hacer"])
RR_V = RRF["Ventas exentas y no gravadas"]
RR_G = RRF["Ventas gravadas"]
RR_S = RRF["Sueldos y Cargas Sociales"]
CONTROLES = [
    ("Situación Patrimonial: Activo − (Pasivo + PN) al cierre", "='Situación Patrimonial'!B32",
     '=IF(C{r}=0,"OK",IF(D7>0,"PENDIENTE","REVISAR"))', "No cierra mientras haya saldos patrimoniales pendientes (control 7)."),
    (f"Situación Patrimonial {A_ANT} (comparativo) cuadra", "='Situación Patrimonial'!C32",
     '=IF(ABS(C{r})<0.05,"OK","REVISAR")', "Transcripción del balance legalizado 2025."),
    ("Flujo de efectivo: variación explicada = variación de caja + inversiones", "='Flujo de Efectivo'!B33",
     '=IF(ABS(C{r})<0.05,"OK",IF(D7>0,"PENDIENTE","REVISAR"))', "Cierra solo cuando cierra la Situación Patrimonial."),
    ("Anexo 2 = total de gastos del Resumen de Resultados",
     f"=ROUND('Anexo 2'!B{A2_TOT}-'Resumen Resultados'!O{RRF['Total gastos']},2)",
     '=IF(ABS(C{r})<0.05,"OK","REVISAR")', "Alguna línea de gastos sin cuenta del Anexo 2 o con cuenta mal escrita."),
    ("Líneas de gastos sin cuenta del Anexo 2", f"=COUNTBLANK('Clasificación gastos'!B6:B{CL_FIN})",
     '=IF(C{r}=0,"OK","REVISAR")', "Completar la columna B de 'Clasificación gastos'."),
    ("Saldos patrimoniales pendientes de cargar", f"=COUNTIF('Resumen Patrimonial'!J6:J{RP_FIN},\"Pendiente\")",
     '=IF(C{r}=0,"OK","PENDIENTE")', "Ver columna Fase en 'Resumen Patrimonial' (1 automática … 4 manual)."),
    ("Saldos patrimoniales provisorios (dato anterior al cierre)", f"=COUNTIF('Resumen Patrimonial'!J6:J{RP_FIN},\"Provisorio\")",
     '=IF(C{r}=0,"OK","PENDIENTE")', "Actualizar con el dato al 30/11 cuando esté (ver columna 'Corte del dato')."),
    ("Meses de ventas sin cargar", f"=COUNTBLANK('Resumen Resultados'!B{RR_V}:M{RR_V})+COUNTBLANK('Resumen Resultados'!B{RR_G}:M{RR_G})",
     '=IF(C{r}=0,"OK","PENDIENTE")', "Cargar desde el papel de liquidaciones (armado-eerr)."),
    ("Meses de sueldos sin cargar (F.931)", f"=COUNTBLANK('Resumen Resultados'!B{RR_S}:M{RR_S})",
     '=IF(C{r}=0,"OK","PENDIENTE")', "Bajar F.931 y cargar."),
    ("Líneas de resultados sin fuente", f"=SUMPRODUCT(('Resumen Resultados'!A6:A{max(RRF.values())}<>\"\")*('Resumen Resultados'!P6:P{max(RRF.values())}=\"\")*(LEFT('Resumen Resultados'!A6:A{max(RRF.values())},5)<>\"Total\")*('Resumen Resultados'!Q6:Q{max(RRF.values())}<>\"\"))",
     '=IF(C{r}=0,"OK","REVISAR")', "Toda línea debe decir de dónde sale."),
    ("Ajustes propuestos sin aprobar", '=COUNTIF(Ajustes!I13:I52,"Propuesto")',
     '=IF(C{r}=0,"OK","PENDIENTE")', "Los propuestos ya suman; el socio a cargo los aprueba o descarta."),
    ("Compras: hoja 'Compras portal iva' = CMV + gastos de compras (meses con REVISAR)",
     (f"=COUNTIF('Origen por mes'!G{OG_CTRL_INI}:G{OG_CTRL_FIN},\"REVISAR*\")" if OG_CTRL_FIN >= OG_CTRL_INI else "Sin meses con papel"),
     '=IF(OR(C{r}=0,C{r}="Sin meses con papel"),"OK","REVISAR")', "Ver 'Origen por mes', punto 2b: compras que no llegaron a ninguna línea del Balance."),
    ("Ventas, IIBB e IVA prorrateo = papel de liquidaciones (meses con diferencia)",
     (f"=COUNTIF('Origen por mes'!G{OG_PAP_INI}:G{OG_PAP_FIN},\"REVISAR\")" if (PAPEL_EERR and OG_PAP_FIN >= OG_PAP_INI) else "Sin papel"),
     '=IF(OR(C{r}=0,C{r}="Sin papel"),"OK","REVISAR")', "Ver 'Origen por mes', punto 2c: el EERR 2026 tiene un valor distinto del papel del equipo."),
    ("Escala de Ganancias actualizada para el ejercicio", "=Ganancias!B19",
     '=IF(C{r}="SI","OK","PENDIENTE")', "Hoy usa la escala del balance 2025."),
    ("Alquileres: meses en que la factura y el contrato no coinciden", '=COUNTIF(Alquileres!G6:G2000,"*REVISAR*")',
     '=IF(C{r}=0,"OK","REVISAR")', "Ver la hoja 'Alquileres' y controlar con la planilla de alquileres."),
    ("Tasas municipales: boletas que faltan en la unidad", '=COUNTIF(\'Tasas municipales\'!F6:F60,"FALTA BOLETA")',
     '=IF(C{r}=0,"OK","PENDIENTE")', "Bajar las boletas a la carpeta TSH del mes. Ver 'Tasas municipales'."),
    ("Tasas municipales: boleta distinta del papel de liquidaciones", '=COUNTIF(\'Tasas municipales\'!F6:F60,"DISTINTO")+COUNTIF(\'Tasas municipales\'!F6:F60,"BOLETA DUDOSA")',
     '=IF(C{r}=0,"OK","REVISAR")', "El Balance usa la boleta; corregir el papel o revisar si hubo rectificativa."),
] + PRES_CTRL + TARJ_CTRL + AXI["controles"]
for i, (t, v, res, que) in enumerate(CONTROLES):
    r = 6 + i
    ct.cell(r, 1, i + 1)
    ct.cell(r, 2, t)
    c = ct.cell(r, 3, v)
    if i < 4:
        num(c)
    ct.cell(r, 4, res.format(r=r)).alignment = Alignment(horizontal="center")
    ct.cell(r, 5, que)
    for col in range(1, 6):
        ct.cell(r, col).border = CAJA
# el control 1 y 3 miran la fila del control 6 (pendientes) → D7 apunta mal; corregir a C11
for r in (6, 8):
    ct.cell(r, 4).value = ct.cell(r, 4).value.replace("D7>0", "C11>0")
rojo = PatternFill("solid", fgColor="F8CBAD")
verde = PatternFill("solid", fgColor="C6EFCE")
naranja = PatternFill("solid", fgColor="FFE699")
fin_ct = 5 + len(CONTROLES)
ct.conditional_formatting.add(f"D6:D{fin_ct}", CellIsRule(operator="equal", formula=['"OK"'], fill=verde))
ct.conditional_formatting.add(f"D6:D{fin_ct}", CellIsRule(operator="equal", formula=['"REVISAR"'], fill=rojo))
ct.conditional_formatting.add(f"D6:D{fin_ct}", CellIsRule(operator="equal", formula=['"PENDIENTE"'], fill=naranja))
rp.conditional_formatting.add(f"J6:J{RP_FIN}", CellIsRule(operator="equal", formula=['"Pendiente"'], fill=naranja))
rp.conditional_formatting.add(f"J6:J{RP_FIN}", CellIsRule(operator="equal", formula=['"Cargado"'], fill=verde))

# ============================================================ Índice
ix = hoja("Índice", f"BALANCE — PROTOTIPO ({CORTO}, ejercicio Nº {EJ_NRO}: 01/{MESES[0].replace('-', '/')} – {CIERRE})", [30, 70, 60])
ix["A4"] = (f"Generado el {datetime.now():%d/%m/%Y %H:%M} con armar-balance {version.instalada() or '(sin versión)'}. Las liquidaciones mensuales (IVA, IIBB, Seguridad e Higiene, Publicidad) NO están acá: "
            "viven en el papel de liquidaciones. Este libro toma de ahí los totales por mes y suma lo que el papel no tiene.")
ix["A4"].font = NOTA
ix["A4"].alignment = Alignment(wrap_text=True)
ix.merge_cells("A4:C4")
ix.row_dimensions[4].height = 30
encabezado(ix, 6, ["Hoja", "Qué es", "De dónde sale"])
INDICE = [
    ("A. ESTADOS PARA PRESENTAR", "", ""),
    ("Situación Patrimonial", "Estado de Situación Patrimonial comparativo", "Nota 2, Anexo 1 y Evolución PN"),
    ("Estado de Resultados", "Estado de Resultados comparativo", "Resumen de Resultados, Anexos 2 y 3, Ganancias"),
    ("Evolución PN", "Estado de Evolución del Patrimonio Neto", f"Saldos al cierre {A_ANT} + resultado del ejercicio"),
    ("Flujo de Efectivo", "Flujo de efectivo, método indirecto", "Variaciones de la Situación Patrimonial"),
    ("Nota 2", "Detalle de los principales rubros (a–k)", "Resumen Patrimonial"),
    ("Anexo 1", "Evolución de los bienes de uso", "Manual (balance anterior + altas del ejercicio)"),
    ("Anexo 2", "Cuadro de gastos (Adm. / Comerc. / Financ.)", "Clasificación gastos"),
    ("Anexo 3", "Costo de las mercaderías vendidas", "Existencias (Resumen Patrimonial) + compras"),
    ("B. HOJAS DE TRABAJO", "", ""),
    ("Resumen Resultados", "Resultados mes por mes, con Fuente y Fase en cada línea", "Papel de liquidaciones, libro de compras + Maestro, F.931"),
    ("Resumen Patrimonial", "Saldos al cierre de cada cuenta, con Fuente, Fase y Estado", "Extractos, papel, SCT, Mis Facilidades, F.931, pedidos"),
    ("Clasificación gastos", "Línea de gastos → cuenta del Anexo 2 y % por función", "Criterio a estandarizar con el socio a cargo"),
    ("Origen por mes", "De dónde sale cada mes de los gastos, comparación papel vs Maestro, CMV y NCR", "Papeles de liquidaciones y mensuales, T&S, DRIVE - FCI"),
    ("Ajustes", "Cuadro de stock + ajustes manuales con estado", "Fase 4 (manual, con respaldo)"),
    ("Ganancias", "Determinación del impuesto", "A completar con el socio a cargo"),
    *AXI["indice"],
    ("Controles", "Semáforo de cierre del balance", "Fórmulas sobre todo el libro"),
    ("C. RESPALDOS", "", ""),
    ("Compras imputadas", "Compras por proveedor y mes", "Papel mensual / libro del Portal IVA × Maestro"),
    ("Tasas municipales", "Boleta de cada mes contra el papel: Seguridad e Higiene, publicidad y marquesinas", "01-Impuestos Mensuales/AAAAMM/TSH"),
    ("Alquileres", "Contrato, facturado y qué se tomó, por locador y mes, con alertas", "Compras del mes y 0 - ESTUDIO/Alquileres"),
    *([("Préstamos", "Capital al cierre y cuotas pagadas, con el interés separado", "Pantalla del préstamo y extractos del banco")] if PRES_HOJAS else []),
    *([("Tarjetas", "Pago de cada resumen de tarjeta: en término, tarde o sin encontrar", "T&S Gastos Varios × extractos del banco")] if TARJ else []),
    ("Sueldos", "F.931 por mes", "PDF del F.931 (02-Sueldos y F.931)"),
]
for i, (h, q, d) in enumerate(INDICE):
    r = 7 + i
    c = ix.cell(r, 1, h)
    if not q:
        c.font = B
        for col in range(1, 4):
            ix.cell(r, col).fill = CELESTE
    else:
        c.hyperlink = f"#'{h}'!A1"
        c.font = Font(color="0563C1", underline="single")
    ix.cell(r, 2, q)
    ix.cell(r, 3, d)
r = 7 + len(INDICE) + 1
ix.cell(r, 1, "FASES").font = B
for j, t in enumerate(["1 — Automática: sale de un script o del papel sin intervención",
                       "2 — Parcial: hay fuente automática pero hay que completar o validar",
                       "3 — Pedido externo: SETI o la farmacia",
                       "4 — Ajuste manual con respaldo"]):
    ix.cell(r + 1 + j, 1, t)
ix.cell(r + 6, 1, "COLORES").font = B
ix.cell(r + 7, 1, "Celda amarilla = se carga a mano").fill = AMARILLO
ix.cell(r + 8, 1, "Sin color = fórmula o dato copiado")

# orden de hojas
orden = ["Índice", "Controles", "Situación Patrimonial", "Estado de Resultados", "Evolución PN", "Flujo de Efectivo",
         "Nota 2", "Anexo 1", "Anexo 2", "Anexo 3", "Resumen Resultados", "Resumen Patrimonial", "Clasificación gastos",
         "Origen por mes", "Ajustes", "Ganancias", *AXI["hojas"], "Compras imputadas", "Alquileres", "Tasas municipales", *PRES_HOJAS, *(["Tarjetas"] if TARJ else []), "Sueldos"]
wb._sheets = [wb[n] for n in orden]
for n in orden[2:10]:
    wb[n].sheet_properties.tabColor = "1F3864"
_R = orden.index("Compras imputadas")  # desde acá, respaldos
for n in orden[10:_R]:
    wb[n].sheet_properties.tabColor = "70AD47"
for n in orden[_R:]:
    wb[n].sheet_properties.tabColor = "A6A6A6"
wb.active = 0
for ws in wb:
    ws.page_setup.orientation = "portrait" if ws.title in orden[2:10] else "landscape"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToHeight = 0
# ============================================================ Ajuste por inflación impositivo (reunión 16/12/2026): va sobre el libro terminado
import ajuste_impositivo
_bal = os.path.join(_BASE_VINC, os.path.basename(OUT))  # el Balance vigente en la unidad: conserva las celdas amarillas de la hoja
for _a in ajuste_impositivo.agregar(wb, FCIB_ARCH, {m: agg.get(fuentes.EXCL_BU, 0.0) for m, (_, agg, _) in fuentes.CONTROL_COMPRAS.items()},
                                    _BASE_VINC, fuentes.CONFIG_DIR, ajuste_impositivo.cargas_previas(_bal)):
    print("AVISO ajuste impositivo:", _a, file=sys.stderr)
from openpyxl.workbook.properties import CalcProperties
wb.calculation = CalcProperties(fullCalcOnLoad=True)
wb.save(OUT)
print("ok", OUT)
