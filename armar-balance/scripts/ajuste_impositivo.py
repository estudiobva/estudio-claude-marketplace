#!/usr/bin/env python3
"""Ajuste por inflación IMPOSITIVO (Ley de Ganancias, t.o. 2019, arts. 105 a 108). Reunión del 16/12/2026.

Agrega al libro de Balance la hoja 'AXI Impositivo', junto a 'Ganancias', con todo en fórmulas:
  - estático: cada cuenta del balance ANTERIOR (art. 107) abierta en computable / no computable, con su norma y motivo;
    el total tiene que dar el activo y el pasivo del balance. Lo que no tiene tratamiento definido no se computa;
  - dinámico: mes a mes, todos los supuestos del art. 106 inc. d), positivos y negativos por separado;
  - FCI a VALOR DE COMPRA, por lote (hoja Cuotapartes del Cuadro FCI banco), nunca a la cotización del cierre.
El total va a Ganancias!B7. No es el ajuste contable (ese está en ajuste_inflacion.py).

Trabaja sobre el libro terminado: lo llama armar_balance al final, y sirve para agregar la hoja a un Balance que ya
existe sin regenerarlo (así no se pierde lo que el equipo cargó a mano):
    python ajuste_impositivo.py "<BALANCE.xlsx>" [...] [--destino=<carpeta>]
Sin --destino escribe sobre el mismo archivo: respaldarlo antes. Si la hoja ya existe, la rehace y conserva las celdas amarillas."""
import copy
import os
import re
import sys
from datetime import date, datetime

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

from ajuste_inflacion import HOJA_I, cargar_indices

HOJA = "AXI Impositivo"
NUM = '#,##0.00;[Red]-#,##0.00;"-"'
AZUL = PatternFill("solid", fgColor="1F3864")
GRIS = PatternFill("solid", fgColor="D9D9D9")
CELESTE = PatternFill("solid", fgColor="DDEBF7")
AMARILLO = PatternFill("solid", fgColor="FFF2CC")
NEGRITA, NOTA = Font(bold=True), Font(italic=True, size=9, color="595959")
_f = Side(style="thin", color="A6A6A6")
CAJA = Border(top=_f, bottom=_f, left=_f, right=_f)
A106, A106B = "Art. 106 a)", "Art. 106 b)"

# Tratamiento por código del 'Resumen Patrimonial': el primero que coincide. SI = computable, NO = no computable,
# VENDIDO = computable en la parte que se vendió en el ejercicio, EXCEDENTE = lo que supera la provisión del impuesto.
TRATO = [
    (r"a\.", "SI", "Art. 107 b)", "Dinero y depósitos: expuestos a la inflación."),
    (r"b\.", "VENDIDO", "Art. 106 a) pto. 7", "FCI: no computable, salvo lo que se vendió en el ejercicio (anteúltimo párrafo del inciso)."),
    (r"c\.1$", "SI", "Art. 107 b)", "Créditos por ventas: expuestos a la inflación."),
    (r"d\.[12]$", "SI", A106, "Crédito de IVA: no está entre los conceptos que se detraen."),
    (r"d\.4$", "SI", A106, "Crédito de Ingresos Brutos, impuesto deducible: no está entre los conceptos que se detraen."),
    (r"d\.([367]|5[ab]?)$", "EXCEDENTE", "Art. 106 a) pto. 16", "Anticipos, retenciones y pagos a cuenta de Ganancias, impuesto no deducible."),
    (r"e\.", "SI", A106, "Bienes de cambio: no están entre los conceptos que se detraen."),
    (r"f\.", "NO", A106, "Quebranto e impuesto diferido: no son un activo para el impuesto."),
    (r"g\.", "SI", A106B + " I pto. 1", "Deuda comercial."),
    (r"h\.[1234]$", "SI", A106B + " I pto. 1", "Deuda por sueldos, cargas sociales y planes."),
    (r"i\.3$", "NO", A106B + " I pto. 1", "Provisión del propio Impuesto a las Ganancias: no es deducible."),
    (r"i\.[1245]$", "SI", A106B + " I pto. 1", "Deuda por impuestos deducibles."),
    (r"j\.", "SI", A106B + " I pto. 1", "Deuda bancaria."),
    (r"k\.1$", "NO", A106B, "Impuesto diferido: no es una deuda para el impuesto."),
]
# Cuentas propias de una sociedad (código .x): se resuelven por el nombre
TRATO_X = [
    (r"provisi[oó]n.*ganancias", "NO", "Art. 106", "Provisión del propio Impuesto a las Ganancias: no es deducible."),
    (r"indemniza", "NO", A106B + " I pto. 1", "Previsión: solo se computan las que admite la ley y por el importe que autoriza."),
    (r"sellos|mis facilidades|plan(es)? de", "SI", A106B + " I pto. 1", "Deuda impositiva cierta."),
]
DEFINIR = ("A DEFINIR", "", "Sin tratamiento definido: no se computa hasta que se defina.")

POSITIVOS = [
    ("1", "Retiros de socios y fondos dispuestos a favor de terceros", None,
     "Entran: retiros de cualquier tipo del titular o socios (también por cuenta particular) y fondos o bienes entregados a terceros. No entran los que devengan intereses o se hicieron en condiciones de mercado. Mes: el del retiro."),
    ("2", "Dividendos o utilidades distribuidas", None, "Entran: los distribuidos en el ejercicio, menos los pagados en acciones liberadas. Mes: el del pago."),
    ("3", "Reducciones de capital", None, "Entran: solo las efectivamente realizadas en el ejercicio."),
    ("4", "Honorarios que superan el límite del art. 91", None,
     "Entran: solo la parte que supera el límite de los honorarios de directores, síndicos, consejo de vigilancia y socios administradores. NO entran los honorarios profesionales (contador, abogado, etc.)."),
    ("5", "FCI comprados en el ejercicio que siguen al cierre, A VALOR DE COMPRA", "FCI",
     "Automático: lotes del punto 4 de esta hoja. Las cuotapartes al cierre se imputan desde la compra más reciente hacia atrás."),
    ("5", "Bienes de uso comprados en el ejercicio que siguen al cierre", "BU",
     "Entran: muebles y útiles, instalaciones, equipos, rodados, inmuebles e intangibles, al costo. Automático: compras del Portal IVA que el Maestro clasifica como equipos."),
    ("5", "Otros bienes no computables comprados en el ejercicio", None,
     "Entran: acciones y participaciones, bienes muebles no amortizables, señas que congelan precio por esos bienes y acciones propias."),
    ("6", "Fondos convertidos en inversiones en el exterior", None, "Entran: fondos o bienes computables que pasan a ser inversiones en el exterior."),
]
NEGATIVOS = [
    ("1", "Aportes de socios y aumentos de capital", None, "Entran: aportes de cualquier tipo, también por cuenta particular. Mes: el del aporte."),
    ("2", "Inversiones en el exterior afectadas a la actividad local", None, "Entran: inversiones del exterior que pasan a generar ganancia argentina."),
    ("3", "Costo de bienes muebles no amortizables vendidos o entregados a socios", None,
     "Entra: el costo impositivo de los bienes del punto 9 del art. 106 a). No entran mercadería, FCI ni bienes de uso amortizables."),
]


def trato(cod, nombre):
    tabla = [(p, t) for p, *t in (TRATO_X if ".x" in cod else [])]
    for p, t in tabla:
        if re.search(p, nombre.lower()):
            return t
    for p, *t in TRATO:
        if ".x" not in cod and re.match(p, cod):
            return t
    # saldo del balance anterior sin detalle: vale solo si todo el rubro tiene el mismo tratamiento
    return list(DEFINIR)


def lotes_fci(cuadro):
    """[(banco, fondo, fecha, cuotapartes, VCP de compra, VCP al cierre, origen)] y parte de las cuotapartes iniciales que sigue al cierre."""
    ws = openpyxl.load_workbook(cuadro, data_only=False)["Cuotapartes"]
    lotes, inicial, r = [], 0.0, 1
    titulo = ""
    while r <= ws.max_row:
        t = str(ws.cell(r, 1).value or "")
        if ": movimiento de cuotapartes" in t:
            for x in range(r + 2, r + 14):  # primer mes con dato
                v = ws.cell(x, 2).value
                if isinstance(v, (int, float)):
                    inicial += v
                    break
        if ": composición de las cuotapartes" in t:
            titulo = t.split(":")[0]
            x = r + 2
            while isinstance(ws.cell(x, 2).value, (int, float)):
                banco, _, fondo = titulo.partition(" - ")
                f = ws.cell(x, 1).value
                lotes.append((banco, fondo, f.date() if isinstance(f, datetime) else f, ws.cell(x, 2).value, ws.cell(x, 3).value,
                              ws.cell(x, 5).value, str(ws.cell(x, 8).value or "")))
                x += 1
            r = x
        r += 1
    queda = sum(l[3] for l in lotes if "suscrip" not in l[6].lower())
    return lotes, (round(min(1.0, queda / inicial), 6) if inicial else 0.0)


def _previas(ws):
    """Celdas amarillas cargadas a mano en la hoja anterior: {(sección, rótulo, columna): valor}."""
    out, sec = {}, ""
    for fila in ws.iter_rows():
        if fila[0].fill.fgColor.rgb == "001F3864" or fila[1].fill.fgColor.rgb == "001F3864":
            sec = str(fila[1].value)
        for c in fila:
            if c.value is not None and c.fill.fgColor.rgb == "00FFF2CC" and not str(c.value).startswith("="):
                out[(sec, str(fila[1].value), c.column)] = c.value
    return out


def agregar(wb, cuadro=None, bienes_uso=None, base_vinc=None, config_dir=None, previas=None):
    """Crea la hoja en el libro wb ya armado. bienes_uso = {AAAAMM: costo}. Devuelve la lista de avisos."""
    avisos = []
    rp, gn, wi, ct, ix = (wb[n] for n in ("Resumen Patrimonial", "Ganancias", HOJA_I, "Controles", "Índice"))
    if HOJA in wb.sheetnames:
        previas = {**(previas or {}), **_previas(wb[HOJA])}
        pos = wb.sheetnames.index(HOJA)
        del wb[HOJA]
        ya = True
    else:
        pos, ya = wb.sheetnames.index("Ganancias") + 1, False
    previas = previas or {}
    usadas = set()

    # meses del ejercicio, tal como están en la hoja de índices (fila 6 = cierre anterior, 7 a 18 = los 12 meses)
    mes = [str(wi.cell(r, 1).value)[:7] for r in range(6, 19)]  # "MM-AAAA"
    ind = cargar_indices(config_dir)
    for i, m in enumerate(mes):
        k = m[3:] + m[:2]
        if wi.cell(6 + i, 2).value is None and k in ind:
            wi.cell(6 + i, 2, ind[k]).fill = PatternFill()
            avisos.append(f"índice {m} cargado")
    k36 = f"{int(mes[12][3:]) - 3}{mes[12][:2]}"

    ws = wb.create_sheet(HOJA, pos)
    for c, v in (("A1", gn["A1"].value), ("A2", gn["A2"].value)):
        ws[c] = v
        ws[c].font = Font(size=9)
    ws["A3"] = "AJUSTE POR INFLACIÓN IMPOSITIVO (Ley de Impuesto a las Ganancias, arts. 105 a 108)"
    ws["A3"].font = Font(bold=True, size=13)
    ws["A4"] = "No es el ajuste contable. El total va a la hoja Ganancias. Celda amarilla = se carga a mano; el resto son fórmulas."
    ws["A4"].font = NOTA
    for i, w in enumerate([9, 62] + [17] * 12 + [18, 18, 110], 1):
        ws.column_dimensions[L(i)].width = w
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "70AD47"

    def cab(r, textos):
        for i, t in enumerate(textos, 1):
            c = ws.cell(r, i, t)
            c.font, c.fill, c.border = Font(bold=True, color="FFFFFF"), AZUL, CAJA
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[r].height = 30

    def poner(r, col, v, fmt=NUM):
        c = ws.cell(r, col, v)
        c.number_format, c.border = fmt, CAJA
        return c

    def manual(r, col, sec, rot, defecto=None, fmt=NUM):
        k = (sec, rot, col)
        v = previas.get(k, defecto)
        usadas.add(k)
        c = poner(r, col, v, fmt)
        c.fill = AMARILLO
        return c

    def tot(r, n):
        for i in range(1, n + 1):
            c = ws.cell(r, i)
            c.font, c.fill, c.border = NEGRITA, GRIS, CAJA

    R0, RP0 = 6, 14  # resumen y parámetros
    S_PAR = "Parámetros"
    # ------------------------------------------------------------ 2. estático
    e0 = RP0 + 12
    S_EST = "2. AJUSTE ESTÁTICO — saldos del balance anterior, cuenta por cuenta"
    cab(e0, ["Código", S_EST, f"Saldo al cierre anterior ({mes[0]})", "¿Computable?", "Computable", "No computable", "Norma", "Motivo"])
    filas = {"A": [], "P": []}
    cods = []
    for r in range(6, rp.max_row + 1):
        cod = rp.cell(r, 1).value
        if isinstance(cod, str) and re.match(r"^[a-k]\.\w+$", cod):
            cods.append((r, cod, str(rp.cell(r, 3).value or "")))
    r = e0 + 1
    SW_FCI, SW_EXC, QUEDA, RATIO = (f"$C${RP0 + x}" for x in (5, 6, 7, 9))

    def fila_est(r, cod, nom, f_saldo, t):
        ws.cell(r, 1, cod).border = CAJA
        ws.cell(r, 2, nom).border = CAJA
        poner(r, 3, f_saldo)
        if t[0] == "A DEFINIR":
            c = manual(r, 4, S_EST, nom, "A DEFINIR", "General")
        else:
            c = poner(r, 4, t[0], "General")
        c.alignment = Alignment(horizontal="center")
        poner(r, 5, f'=IF(D{r}="SI",C{r},IF(D{r}="VENDIDO",IF({SW_FCI}="SI",C{r}*(1-{QUEDA}),0),IF(D{r}="EXCEDENTE",IF({SW_EXC}="SI",C{r}*{RATIO},0),0)))')
        poner(r, 6, f"=C{r}-E{r}")
        ws.cell(r, 7, t[1]).border = CAJA
        ws.cell(r, 8, t[2])

    def bloque(letras, lado, titulo, extra=None):
        nonlocal r
        ws.cell(r, 2, titulo).font = NEGRITA
        for c in range(1, 9):
            ws.cell(r, c).fill = CELESTE
        r += 1
        ini = r
        for rr, cod, nom in cods:
            if cod[0] in letras:
                t = trato(cod, nom)
                if cod.endswith(".s") and cod[0] in "abcefgj":
                    t = next(list(x[1:]) for x in TRATO if re.match(x[0].replace("1$", "."), cod))
                fila_est(r, cod, nom, f"=N('Resumen Patrimonial'!G{rr})", t)
                filas[lado].append((r, cod, nom, t))
                r += 1
        if extra:
            fila_est(r, *extra)
            filas[lado].append((r, extra[0], extra[1], extra[3]))
            r += 1
        ws.cell(r, 2, "Total " + titulo.lower())
        for c in (3, 5, 6):
            poner(r, c, f"=SUM({L(c)}{ini}:{L(c)}{r - 1})")
        tot(r, 8)
        r += 1
        return ini, r - 1

    a_ini, a_tot = bloque("abcdef", "A", "ACTIVO", ("Anexo 1", "Bienes de uso (valor residual)", "=N('Anexo 1'!K9)",
                          ["NO", "Art. 106 a) ptos. 1 a 5", "Bienes de uso e intangibles: no están expuestos a la inflación."]))
    p_ini, p_tot = bloque("ghijk", "P", "PASIVO")
    ws.cell(r, 2, "Control: activo y pasivo de esta hoja = Situación Patrimonial anterior").border = CAJA
    R_CTRL = r
    poner(r, 3, f"=ROUND(ABS(C{a_tot}-N('Situación Patrimonial'!C18))+ABS(C{p_tot}-N('Situación Patrimonial'!C29)),2)")
    ws.cell(r, 4, f'=IF(C{a_tot}=0,"PENDIENTE",IF(C{r}<1,"OK","REVISAR"))').border = CAJA
    ws.cell(r, 5, "PENDIENTE = falta cargar el balance anterior (comparativo) en 'Resumen Patrimonial'.").font = NOTA
    r += 2
    R_EST = r
    for t, f, fm in (("Pasivo computable", f"=E{p_tot}", NUM), ("Menos: activo computable", f"=-E{a_tot}", NUM),
                     ("Base: pasivo − activo computables", f"=C{R_EST}+C{R_EST + 1}", NUM),
                     ("Variación del índice entre el cierre anterior y este cierre", f"=$C${RP0 + 1}-1", "0.00%"),
                     ("AJUSTE ESTÁTICO (positivo: más ganancia · negativo: menos ganancia)", f"=ROUND(C{R_EST + 2}*C{R_EST + 3},2)", NUM)):
        ws.cell(r, 2, t).border = CAJA
        poner(r, 3, f, fm)
        r += 1
    tot(r - 1, 3)
    F_EST = r - 1
    r += 1

    # ------------------------------------------------------------ lotes de FCI (se escriben al final; acá se calcula la posición)
    d0 = r
    n_pos, n_neg = len(POSITIVOS), len(NEGATIVOS)
    fin_din = d0 + 2 + (n_pos + 2) + (n_neg + 2)
    l0 = fin_din + 3
    lotes, queda = lotes_fci(cuadro) if cuadro else ([], 0.0)
    lf_i, lf_f = l0 + 2, l0 + 1 + max(1, len(lotes))

    # ------------------------------------------------------------ 3. dinámico
    S_DIN = "3. AJUSTE DINÁMICO — movimientos del ejercicio, mes a mes (art. 106 d)"
    cab(d0, ["Punto", S_DIN] + mes[1:] + ["Total sin ajustar", "Ajuste", "Qué entra y de dónde sale"])
    ws.cell(d0 + 1, 2, "Coeficiente del mes al cierre (hoja 'Índices FACPCE')").font = NEGRITA
    for i in range(12):
        poner(d0 + 1, 3 + i, f"='{HOJA_I}'!D{7 + i}", "0.000000")
    RC = d0 + 1
    r = d0 + 2
    sumas = {}
    F_MAN = []
    for rot, lista, pre in (("AJUSTE POSITIVO (aumenta la ganancia)", POSITIVOS, "+"), ("AJUSTE NEGATIVO (disminuye la ganancia)", NEGATIVOS, "−")):
        ws.cell(r, 2, rot).font = NEGRITA
        for c in range(1, 18):
            ws.cell(r, c).fill = CELESTE
        r += 1
        ini = r
        for pto, nom, auto, que in lista:
            ws.cell(r, 1, f"{pre} {pto}").border = CAJA
            ws.cell(r, 2, nom).border = CAJA
            for i in range(12):
                m = mes[1 + i]
                if auto == "FCI":
                    poner(r, 3 + i, f'=SUMIFS($G${lf_i}:$G${lf_f},$D${lf_i}:$D${lf_f},{L(3 + i)}${d0},$K${lf_i}:$K${lf_f},"suscripción")')
                else:
                    bu = round((bienes_uso or {}).get(m[3:] + m[:2], 0.0), 2) if auto == "BU" else None
                    manual(r, 3 + i, S_DIN, nom, bu or None)
            if auto != "FCI":
                F_MAN.append(r)
            poner(r, 15, f"=SUM(C{r}:N{r})")
            poner(r, 16, "=ROUND(" + "+".join(f"{L(k)}{r}*{L(k)}${RC}" for k in range(3, 15)) + f"-O{r},2)")
            ws.cell(r, 17, que)
            if nom.startswith("Dividendos"):
                R_DIV = r
            r += 1
        ws.cell(r, 2, "Total " + rot.split(" (")[0].lower())
        for c in list(range(3, 17)):
            poner(r, c, f"=SUM({L(c)}{ini}:{L(c)}{r - 1})")
        tot(r, 17)
        sumas[pre] = r
        r += 1
    assert r == fin_din, (r, fin_din)
    ws.cell(r, 2, "Los importes van sin ajustar, en el mes en que ocurrieron. ARCA pide los positivos y los negativos por separado.").font = NOTA

    # ------------------------------------------------------------ 4. FCI por lote
    S_FCI = "4. FCI AL CIERRE POR COMPRA — de la compra más reciente hacia atrás"
    cab(l0, ["Banco", S_FCI, "Fecha de compra", "Mes", "Cuotapartes", "Valor de compra de la cuotaparte", "COSTO DE COMPRA (va al ajuste)",
             "Valor de la cuotaparte al cierre", "Valor al cierre (NO va al ajuste)", "Diferencia", "Origen", "Control"])
    cierre = mes[12]
    if cuadro:
        c = ws.cell(l0 + 1, 2, "Fuente: " + os.path.basename(cuadro) + ", hoja Cuotapartes")
        if base_vinc:
            import urllib.parse
            c.hyperlink = urllib.parse.quote(os.path.relpath(cuadro, base_vinc).replace(os.sep, "/"))
            c.font = Font(color="1F4E9D", underline="single")
    else:
        ws.cell(l0 + 1, 2, "Falta el Cuadro FCI banco de la sociedad: correr fci-cuadro-banco.").font = NOTA
        avisos.append("sin Cuadro FCI banco")
    r = lf_i
    for banco, fondo, f, cp, vc, vf, ori in lotes:
        ws.cell(r, 1, "Galicia" if banco.startswith("GALICIA") else "BBVA" if banco.startswith("BBVA") else banco)
        ws.cell(r, 2, fondo)
        ws.cell(r, 3, f).number_format = "dd/mm/yyyy"
        ws.cell(r, 4, f"{f.month:02d}-{f.year}" if isinstance(f, date) else "inicial")
        for c, v, fm in ((5, cp, "#,##0.00"), (6, vc, "#,##0.000000"), (7, f"=ROUND(E{r}*F{r},2)", NUM), (8, vf, "#,##0.000000"),
                         (9, f"=ROUND(E{r}*H{r},2)", NUM), (10, f"=I{r}-G{r}", NUM)):
            ws.cell(r, c, v).number_format = fm
        ws.cell(r, 11, ori)
        ult = isinstance(f, date) and f"{f.month:02d}-{f.year}" == cierre and f.day >= 28
        ws.cell(r, 12, "OK" if ult else f'=IF(ABS(F{r}-H{r})<0.000001,"REVISAR: está a valor de cierre","OK")')
        for c in range(1, 13):
            ws.cell(r, c).border = CAJA
        r += 1
    if not lotes:
        ws.cell(r, 2, "Sin cuotapartes al cierre")
        r += 1
    ws.cell(r, 2, "Total")
    for c in (5, 7, 9, 10):
        poner(r, c, f"=SUM({L(c)}{lf_i}:{L(c)}{lf_f})")
    tot(r, 12)
    RL = r
    b_rows = [rr for rr, cod, _ in cods if cod[0] == "b"]
    ws.cell(r + 1, 2, "Control: valor al cierre − FCI del Balance").border = CAJA
    poner(r + 1, 3, f"=ROUND(I{r}-(" + "+".join(f"N('Resumen Patrimonial'!F{x})" for x in b_rows) + "),2)" if b_rows else 0)
    ws.cell(r + 1, 4, f'=IF(COUNTIF(L{lf_i}:L{lf_f},"REVISAR*")>0,"REVISAR",IF(ABS(C{r + 1})<1,"OK","REVISAR"))').border = CAJA
    ws.cell(r + 2, 2, "Si el total de la columna COSTO DE COMPRA es igual al valor al cierre, el dato está mal cargado (salvo compras del último día).").font = NOTA

    # ------------------------------------------------------------ 1. resumen y parámetros
    cab(R0 - 1, ["", "1. RESUMEN", "Importe", "Qué es"])
    res = [("Ajuste estático", f"=IF({{ok}},C{F_EST},0)", "Punto 2"),
           ("Ajuste dinámico positivo", f"=IF({{ok}},P{sumas['+']},0)", "Punto 3"),
           ("Ajuste dinámico negativo", f"=IF({{ok}},-P{sumas['−']},0)", "Punto 3"),
           ("AJUSTE POR INFLACIÓN IMPOSITIVO → Ganancias", f"=C{R0}+C{R0 + 1}+C{R0 + 2}", None)]
    R_AP = RP0 + 4
    for i, (t, f, q) in enumerate(res):
        ws.cell(R0 + i, 2, t).border = CAJA
        poner(R0 + i, 3, f.replace("{ok}", f'$C${R_AP}="SI"'))
        ws.cell(R0 + i, 4, q)
    RT = R0 + 3
    ws.cell(RT, 4, f'=IF(C{RT}>0,"Aumenta la ganancia",IF(C{RT}<0,"Disminuye la ganancia",""))')
    tot(RT, 4)
    ws.cell(RT + 1, 2, "Estado").border = CAJA
    ws.cell(RT + 1, 3, f'=IF(D{R_CTRL}="PENDIENTE","PENDIENTE: falta el balance anterior",IF(D{R_CTRL}="REVISAR","REVISAR: no suma el balance anterior",'
                       f'IF(OR($C${RP0 + 10}<>"SI",COUNTIF(D{a_ini}:D{p_tot},"A DEFINIR")>0,COUNTIF(\'{HOJA_I}\'!E6:E18,"PROVISORIO*")>0),"PROVISORIO: ver Controles","COMPLETO")))').font = NEGRITA

    cab(RP0, ["", S_PAR, "Valor", "Explicación"])
    exc = "D{0}:D{1},\"EXCEDENTE\",C{0}:C{1}".format(a_ini, a_tot - 1)
    prov = [f"C{x}" for x, cod, nom, t in filas["P"] if cod == "i.3"] + [f"(-C{x})" for x, cod, nom, t in filas["A"] if ".x" in cod and re.search(r"provisi.n.*ganancias", nom.lower())]
    ind36 = ind.get(k36)
    par = [
        (f"Coeficiente anual: índice {mes[12]} / índice {mes[0]}", f"='{HOJA_I}'!D6", "0.000000", "Mismos índices que el ajuste contable (IPC de INDEC, publicado por FACPCE)."),
        (f"Índice de 36 meses antes ({k36[4:]}-{k36[:4]})", ind36, "#,##0.0000", "FACPCE. Para controlar si corresponde hacer el ajuste."),
        ("Inflación acumulada en 36 meses", f"=IF(N(C{RP0 + 2})=0,0,'{HOJA_I}'!C18/C{RP0 + 2}-1)", "0.00%", "Art. 106: el ajuste se hace si supera el 100 %."),
        ("¿Corresponde hacer el ajuste?", f'=IF(C{RP0 + 3}>1,"SI","NO")', "General", ""),
        ("¿Computar los FCI que había al inicio y se vendieron en el ejercicio? (SI / NO)", "M:SI", "General",
         "SI = art. 106 a), anteúltimo párrafo: lo vendido en el ejercicio no se detrae. NO = todo FCI queda no computable."),
        ("¿Computar los créditos de Ganancias que superan la provisión? (SI / NO)", "M:NO", "General",
         "NO = texto del art. 106 a) pto. 16. SI = criterio de la Instrucción DGI 236/78: el excedente es un crédito disponible."),
        ("Parte de los FCI iniciales que sigue al cierre", queda, "0.00%", "Cuadro FCI banco: los rescates consumen primero las cuotapartes más viejas."),
        ("Créditos de Ganancias al cierre anterior, menos la provisión", f"=MAX(0,SUMIF({exc})-({'+'.join(prov) or '0'}))", NUM, "Excedente: saldo a favor, retenciones, anticipos e imp. a los débitos y créditos, menos el impuesto de ese ejercicio."),
        ("Excedente sobre el total de esos créditos", f"=IF(SUMIF({exc})<=0,0,C{RP0 + 8}/SUMIF({exc}))", "0.00%", ""),
        ("¿Ya se relevaron retiros, aportes y dividendos de los socios? (SI / NO)", "M:NO", "General", "Cambiar a SI cuando el punto 3 esté completo, aunque no haya habido movimientos."),
    ]
    for i, (t, v, fm, q) in enumerate(par):
        rr = RP0 + 1 + i
        ws.cell(rr, 2, t).border = CAJA
        if isinstance(v, str) and v.startswith("M:"):
            manual(rr, 3, S_PAR, t, v[2:], fm).alignment = Alignment(horizontal="right")
        else:
            poner(rr, 3, v, fm).alignment = Alignment(horizontal="right")
        ws.cell(rr, 4, q).font = NOTA
    if ind36 is None:
        ws.cell(RP0 + 2, 3).fill = AMARILLO
        avisos.append(f"falta el índice {k36}")
    vend = f"SUMIF(D{a_ini}:D{a_tot - 1},\"VENDIDO\",C{a_ini}:C{a_tot - 1})*(1-{QUEDA})*($C${RP0 + 1}-1)"
    ws.cell(RT + 2, 2, "Con la otra opción de FCI, el ajuste total sería").border = CAJA
    poner(RT + 2, 3, f'=ROUND(C{RT}+IF({SW_FCI}="SI",1,-1)*{vend},2)')
    ws.cell(RT + 3, 2, "Con la otra opción de créditos de Ganancias, el ajuste total sería").border = CAJA
    poner(RT + 3, 3, f'=ROUND(C{RT}+IF({SW_EXC}="SI",1,-1)*C{RP0 + 8}*($C${RP0 + 1}-1),2)')
    for k in set(previas) - usadas:
        avisos.append(f"carga manual que no se pudo conservar: {k} = {previas[k]}")

    # ------------------------------------------------------------ Ganancias, Controles, Índice
    b7 = gn["B7"].value
    if b7 not in (None, 0) and HOJA not in str(b7):
        avisos.append(f"Ganancias!B7 tenía {b7}: reemplazado por la fórmula")
    gn["B7"] = f"='{HOJA}'!C{RT}"
    gn["B7"].number_format, gn["B7"].fill = NUM, PatternFill()
    gn["C7"] = f"='{HOJA}'!C{RT + 1}"
    gn["C7"].font = NOTA

    controles = [
        ("Ajuste impositivo: el estático suma el activo y el pasivo del balance anterior", f"='{HOJA}'!C{R_CTRL}", f"='{HOJA}'!D{R_CTRL}",
         f"PENDIENTE: falta el balance anterior. REVISAR: hay una cuenta que no llegó a '{HOJA}'."),
        ("Ajuste impositivo: cuentas sin tratamiento definido (no se computan)",
         f"=SUMPRODUCT(('{HOJA}'!D{a_ini}:D{p_tot}=\"A DEFINIR\")*('{HOJA}'!C{a_ini}:C{p_tot}<>0))", '=IF(C{r}=0,"OK","PENDIENTE")',
         f"Definir SI o NO en la columna ¿Computable? de '{HOJA}'."),
        ("Ajuste impositivo: FCI a valor de compra y saldo igual al Balance", f"='{HOJA}'!C{RL + 1}", f"='{HOJA}'!D{RL + 1}",
         "El FCI va al costo de compra, no al valor de cierre. Ver el punto 4 de la hoja."),
        ("Ajuste impositivo: retiros, aportes y dividendos de socios relevados", f"='{HOJA}'!C{RP0 + 10}",
         f"=IF(AND(N('Evolución PN'!I7)<>0,'{HOJA}'!O{R_DIV}=0),\"REVISAR\",IF(C{{r}}=\"SI\",\"OK\",\"PENDIENTE\"))",
         "Pedir los movimientos del ejercicio con su fecha y cargarlos en el punto 3 de la hoja."),
    ]
    existentes = {ct.cell(r, 2).value: r for r in range(6, ct.max_row + 1) if ct.cell(r, 2).value}
    ult = max(existentes.values())
    nro = max(ct.cell(r, 1).value for r in range(6, ult + 1) if isinstance(ct.cell(r, 1).value, int))
    nuevos = []
    for t, v, f, q in controles:
        r = existentes.get(t)
        if not r:
            ult += 1
            nro += 1
            r = ult
            nuevos.append(r)
            ct.cell(r, 1, nro)
        ct.cell(r, 2, t)
        ct.cell(r, 3, v)
        ct.cell(r, 4, f.replace("{r}", str(r))).alignment = Alignment(horizontal="center")
        ct.cell(r, 5, q)
        for c in range(1, 6):
            ct.cell(r, c).border = CAJA
    if nuevos:
        rg = f"D{nuevos[0]}:D{nuevos[-1]}"
        for t, col in (("OK", "C6EFCE"), ("REVISAR", "F8CBAD"), ("PENDIENTE", "FFE699")):
            ct.conditional_formatting.add(rg, CellIsRule(operator="equal", formula=[f'"{t}"'], fill=PatternFill("solid", bgColor=col, fgColor=col)))

    if not ya:
        fg = next(r for r in range(6, ix.max_row + 1) if ix.cell(r, 1).value == "Ganancias")
        ultima = ix.max_row
        ix.move_range(f"A{fg + 1}:C{ultima}", rows=1)
        for r in range(fg + 2, ultima + 2):
            h = ix.cell(r, 1).hyperlink
            if h:
                h.ref = f"A{r}"
        c = ix.cell(fg + 1, 1, HOJA)
        c.hyperlink, c.font = f"#'{HOJA}'!A1", Font(color="0563C1", underline="single")
        ix.cell(fg + 1, 2, "Ajuste por inflación impositivo: estático, dinámico y FCI a valor de compra")
        ix.cell(fg + 1, 3, "Balance anterior, Índices FACPCE y Cuadro FCI banco")
    ws.freeze_panes = "C5"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    return avisos


def cargas_previas(path):
    """Celdas amarillas de la hoja en un Balance anterior de la misma sociedad, para no perderlas al regenerar."""
    if not (path and os.path.isfile(path)):
        return {}
    w = openpyxl.load_workbook(path)
    return _previas(w[HOJA]) if HOJA in w.sheetnames else {}


def main():
    import fuentes
    arg = [a for a in sys.argv[1:] if not a.startswith("--")]
    dest = next((a.split("=", 1)[1] for a in sys.argv[1:] if a.startswith("--destino=")), None)
    if not arg:
        sys.exit(__doc__)
    for p in arg:
        wb = openpyxl.load_workbook(p)
        cuit = re.search(r"CUIT ([\d-]+)", wb["Ganancias"]["A1"].value)[1]
        wi = wb[HOJA_I]
        meses = [str(wi.cell(r, 1).value)[3:7] + str(wi.cell(r, 1).value)[:2] for r in range(7, 19)]
        fuentes.configurar(cuit, meses)
        _, cuadro, *_ = fuentes.fci_banco()
        fuentes.compras_por_concepto()
        bu = {m: agg.get(fuentes.EXCL_BU, 0.0) for m, (_, agg, _) in fuentes.CONTROL_COMPRAS.items()}
        real = os.path.join(fuentes.EERR_2026, f"Cierre {meses[-1][4:]}-{meses[-1][:4]}")
        av = agregar(wb, cuadro, bu, real, fuentes.CONFIG_DIR)
        out = os.path.join(dest, os.path.basename(p)) if dest else p
        tmp = out + ".tmp"
        wb.save(tmp)
        os.replace(tmp, out)
        print("OK ", os.path.basename(p), "|", "; ".join(av), "| bienes de uso:", {k: round(v, 2) for k, v in bu.items() if v})


if __name__ == "__main__":
    main()
