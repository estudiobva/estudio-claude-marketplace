#!/usr/bin/env python3
"""FCI por sociedad desde DRIVE - FCI (informacion que brinda SOY).

En el plugin se usa SOLO como CONTROL de fci_banco.py: las columnas "SOY (control)" del cuadro.
La fuente del cuadro es siempre el resumen de inversiones del banco.

Fuente: los archivos mensuales del banco en 0 - ESTUDIO/DRIVE - FCI (FONDOS <BANCO> <MES> <AAAA>.xlsx,
HSBC Fondos <Mes> <AAAA>.xlsx). Cada archivo trae Consolidado (rendimiento por CUIT, con la formula que
apunta a la hoja de la sociedad), Valorizacion Inversion (saldo al cierre) y una hoja por sociedad con
saldo inicial (fila 3) y movimientos (compras/suscripciones y ventas/rescates).

Salida por banco y mes: saldo inicial, compras, ventas/rescates, rendimiento, saldo final y un control
(saldo inicial + compras - ventas + rendimiento - saldo final) que tiene que dar cero.

Uso:
  python3 fci_rendimiento.py --cuit 30-00000000-7 --desde 202508 --hasta 202607 [--salida carpeta]
"""
import argparse, collections, datetime as dt, functools, glob, os, re, sys
import openpyxl

def _raiz_unidad():
    """Unidad compartida: BVA_UNIDAD / BVA_UNIDAD_PATH, I:\\ (PCs del estudio) o Google Drive en Mac."""
    import glob as _g
    cand = [os.environ.get(k, "").strip() for k in ("BVA_UNIDAD", "BVA_UNIDAD_PATH")]
    cand = [os.path.expanduser(c) for c in cand if c]
    cand.append(r"I:\Unidades compartidas\BVA - Sociedades Farmaceuticas")
    drives = sorted(_g.glob(os.path.expanduser("~/Library/CloudStorage/GoogleDrive-*")), key=lambda d: "estudiobva" not in d.lower())
    cand += [os.path.join(d, "Unidades compartidas", "BVA - Sociedades Farmaceuticas") for d in drives]
    for c in cand:
        if os.path.isdir(c):
            return c
    sys.exit("No encuentro la unidad compartida: definí BVA_UNIDAD con su ruta.")


UNIDAD = _raiz_unidad()
FCI_ROOT = os.path.join(UNIDAD, "0 - ESTUDIO - 00000000000", "DRIVE - FCI")
MESES = {"ENERO": 1, "FEBRERO": 2, "MARZO": 3, "ABRIL": 4, "MAYO": 5, "JUNIO": 6, "JULIO": 7, "AGOSTO": 8,
         "SEPTIEMBRE": 9, "OCTUBRE": 10, "NOVIEMBRE": 11, "DICIEMBRE": 12}
BANCOS = {"FRANCES": "BBVA (Francés)", "GALICIA": "Galicia", "COMAFI": "Comafi", "HSBC": "HSBC"}


def periodo_banco(path):
    """(aaaamm, banco) de un nombre de archivo, o None si no es un reporte mensual."""
    nom = os.path.basename(path).upper()
    if nom.startswith("FCI ") or "SOCIEDADES FCI" in nom:
        return None
    banco = next((b for b in BANCOS if b in nom), None)
    mes = next((n for k, n in MESES.items() if re.search(rf"\b{k}\b", nom)), None)
    anio = re.search(r"\b(20\d\d)\b", nom)
    if not (banco and mes and anio):
        return None
    return int(anio.group(1)) * 100 + mes, banco


def archivos():
    """Un archivo por (aaaamm, banco); si hay copias '(1)' gana la mas reciente."""
    elegidos = {}
    for f in glob.glob(os.path.join(FCI_ROOT, "DRIVE - FCI 20*", "*.xlsx")):
        pb = periodo_banco(f)
        if not pb:
            continue
        es_copia = os.path.basename(f).upper().startswith("COPIA")
        actual = elegidos.get(pb)
        if actual is None:
            elegidos[pb] = f
        else:
            copia_actual = os.path.basename(actual).upper().startswith("COPIA")
            if (copia_actual and not es_copia) or (copia_actual == es_copia and os.path.getmtime(f) > os.path.getmtime(actual)):
                elegidos[pb] = f
    return elegidos


@functools.lru_cache(maxsize=None)
def _consolidado(path):
    """{cuit: (hoja, rendimiento, nombre)}: la formula de Consolidado dice que hoja es de cada CUIT."""
    wf = openpyxl.load_workbook(path, read_only=True)
    wv = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = {}
    for rf, rv in zip(wf["Consolidado"].iter_rows(values_only=True), wv["Consolidado"].iter_rows(values_only=True)):
        cuits = [v for v in rv if isinstance(v, str) and re.fullmatch(r"\d\d-\d{8}-\d", v)]
        if not cuits:
            continue
        hoja = next((m.group(1) for v in rf if isinstance(v, str) and (m := re.match(r"=\s*'?([^'!]+)'?!", v))), None)
        nums = [v for v in rv if isinstance(v, (int, float))]
        nombre = next((v for v in rv if isinstance(v, str) and v != cuits[0] and not v.startswith("=")), "")
        out[cuits[0]] = (hoja, nums[-1] if nums else None, nombre)
    wf.close()
    wv.close()
    return out


@functools.lru_cache(maxsize=None)
def _valorizacion(path):
    wv = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = {}
    for r in wv["Valorización Inversión"].iter_rows(values_only=True):
        cuits = [v for v in r if isinstance(v, str) and re.fullmatch(r"\d\d-\d{8}-\d", v)]
        nums = [v for v in r if isinstance(v, (int, float))]
        if cuits and nums:
            out[cuits[0]] = nums[-1]
    wv.close()
    return out


@functools.lru_cache(maxsize=None)
def _hoja(path, hoja, aaaamm):
    """Saldo inicial, movimientos y cierre de la hoja de la sociedad.

    Los movimientos fechados fuera del mes del reporte (copias de otro mes o fechas mal tipeadas) se separan.
    El 'Mov del mes' del propio reporte dice cuales suma el banco: si cierra incluyendolos, se incluyen; si no, se excluyen.
    """
    wv = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if hoja not in wv.sheetnames:
        wv.close()
        return None
    ini, filas, cierre, mov_mes, k_cierre = 0.0, [], None, None, None
    for i, r in enumerate(wv[hoja].iter_rows(values_only=True), 1):
        r = tuple(r) + (None,) * (5 - len(r))
        fecha = isinstance(r[0], (dt.datetime, dt.date))
        if not filas and ini == 0.0 and 2 <= i <= 5 and r[0] is None and isinstance(r[4], (int, float)):
            ini = float(r[4])                      # saldo inicial: fila 3 (en algunas hojas, la 4)
        if isinstance(r[0], str) and r[0].strip().lower().startswith("saldo al cierre"):
            nums = [v for v in r[1:] if isinstance(v, (int, float))]
            cierre = nums[2] if len(nums) >= 3 else (nums[-1] if nums else None)   # cuotas, VCP, tenencia
            k_cierre = i
        elif k_cierre and i == k_cierre + 1 and not fecha:
            nums = [v for v in r if isinstance(v, (int, float))]
            mov_mes = nums[-1] if nums else None   # 'Mov del mes $' (a veces sin rotulo)
        if fecha and isinstance(r[4], (int, float)):
            filas.append((r[0], str(r[1]), float(r[4])))
    wv.close()
    en = [f for f in filas if f[0].year * 100 + f[0].month == aaaamm]
    fuera = [f for f in filas if f not in en]
    incluir = False
    if fuera and mov_mes is not None:
        neto_en = sum(f[2] for f in en)
        neto_todo = neto_en + sum(f[2] for f in fuera)
        incluir = abs(ini + neto_todo - mov_mes) < 2 and abs(ini + neto_en - mov_mes) >= 2
    usadas = filas if incluir else en
    compras = sum(f[2] for f in usadas if f[2] >= 0)
    ventas = -sum(f[2] for f in usadas if f[2] < 0)
    fuera_t = tuple((f[0].strftime("%d/%m/%Y"), f[1], f[2]) for f in fuera)
    return ini, compras, ventas, len(usadas), cierre, fuera_t, incluir


def leer(path, cuit):
    """Datos de la sociedad en un archivo: dict o None si no tiene FCI en ese banco/mes."""
    hoja, rend, nombre = _consolidado(path).get(cuit, (None, None, ""))
    val = _valorizacion(path).get(cuit)
    pb = periodo_banco(path)
    h = _hoja(path, hoja, pb[0]) if hoja and pb else None
    if not h:
        return None
    ini, compras, ventas, filas, cierre, fuera, fuera_incl = h
    if cierre is not None:
        fin = 0.0 if abs(cierre) < 1 else cierre
    else:
        fin = val
    dif_val = val if (cierre is not None and val is not None and abs(val - fin) > 1) else None
    if not filas and not ini and not rend and not fin:
        return None
    derivado = False
    if fin is None:
        fin = ini + compras - ventas + (rend or 0.0)
        if abs(fin) < 1:
            fin = 0.0
        else:
            derivado = True          # no figura en Valorizacion Inversion ni en la hoja: se calcula
    return {"hoja": hoja, "ini": ini, "compras": compras, "ventas": ventas, "rend": rend or 0.0,
            "derivado": derivado, "fin": fin, "movs": filas, "nombre": nombre, "archivo": os.path.basename(path),
            "fuera": fuera, "fuera_incl": fuera_incl, "dif_val": dif_val}


MESES_ES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]
NUM = "#,##0.00;[Red]-#,##0.00"


def rango_meses(desde, hasta):
    m, out = desde, []
    while m <= hasta:
        out.append(m)
        m = m + 1 if m % 100 < 12 else (m // 100 + 1) * 100 + 1
    return out


def etiqueta(m):
    return f"{MESES_ES[m % 100 - 1]}-{str(m // 100)[2:]}"


def carpeta_sociedad(cuit):
    digitos = cuit.replace("-", "")
    c = glob.glob(os.path.join(UNIDAD, f"* - {digitos}"))
    return c[0] if c else None


def armar(cuit, desde, hasta):
    """Devuelve (nombre, secciones, notas). Una seccion por banco con filas por mes."""
    arch = archivos()
    meses = rango_meses(desde, hasta)
    cobertura = collections.defaultdict(list)
    for (m, banco) in arch:
        cobertura[banco].append(m)
    datos, notas, nombre = collections.defaultdict(dict), [], ""
    for (m, banco), f in sorted(arch.items()):
        if m in meses:
            d = leer(f, cuit)
            if d:
                nombre = nombre or d["nombre"]
                datos[banco][m] = d
    # saldo sin movimientos ni rendimiento que repite el cierre de OTRO banco del mes anterior (o el arrastre
    # ya detectado del mes anterior en el mismo banco) = arrastre
    for banco in list(datos):
        arr_fin = None
        for m in sorted(datos[banco]):
            d = datos[banco][m]
            quieto = d["movs"] == 0 and not d["rend"] and d["fin"]
            previo = m - 1 if m % 100 > 1 else (m // 100 - 1) * 100 + 12
            otro = quieto and any(b != banco and previo in dm and abs(dm[previo]["fin"] - d["fin"]) < 1 for b, dm in datos.items())
            cadena = quieto and arr_fin is not None and abs(arr_fin - d["fin"]) < 1
            if otro or cadena:
                notas.append(f"{BANCOS[banco]} {etiqueta(m)}: saldo de {d['fin']:,.2f} sin movimientos ni rendimiento, repite un saldo "
                             f"anterior de la sociedad (arrastre); no se suma. Confirmar con tesoreria.")
                arr_fin = d["fin"]
                del datos[banco][m]
            else:
                arr_fin = None
                if m % 100 == 6 and banco == "HSBC" and d["movs"] == 0 and not d["rend"]:
                    notas.append(f"HSBC {etiqueta(m)}: el reporte trae rendimiento 0 (tenencia = movimientos); es estructural, el saldo es real.")
    secciones = {}
    for banco, por_mes in datos.items():
        if not por_mes:
            continue
        primero, ultimo = min(por_mes), max(por_mes)
        cob_max = max(cobertura[banco])
        hasta_b = ultimo
        if por_mes[ultimo]["fin"] > 0.005:
            hasta_b = min(hasta, cob_max)
            lejos = [m for m in meses if cob_max < m <= hasta]
            if lejos and len(lejos) <= 2:
                hasta_b = lejos[-1]
            elif lejos:
                notas.append(f"{BANCOS[banco]}: sin reportes desde {etiqueta(lejos[0])} y la sociedad cerraba {etiqueta(ultimo)} con "
                             f"saldo de {por_mes[ultimo]['fin']:,.2f}; ver si el banco se discontinuó o falta cargar los archivos.")
        filas, prev_d = [], None
        for m in meses:
            if m < primero or m > hasta_b:
                continue
            d = por_mes.get(m)
            filas.append((m, d))
            if d and d["fuera"]:
                det = "; ".join(f"{f} {t} {i:,.2f}" for f, t, i in d["fuera"][:3])
                if d["fuera_incl"]:
                    notas.append(f"{BANCOS[banco]} {etiqueta(m)}: {len(d['fuera'])} movimiento(s) con la fecha mal cargada ({det}); se SUMAN porque "
                                 f"el 'Mov del mes' del reporte los incluye. Corregir la fecha en el reporte.")
                else:
                    notas.append(f"{BANCOS[banco]} {etiqueta(m)}: {len(d['fuera'])} movimiento(s) con fecha fuera del mes, no se suman ({det}); "
                                 f"el 'Mov del mes' del reporte tampoco los suma.")
            if d and d["dif_val"] is not None:
                notas.append(f"{BANCOS[banco]} {etiqueta(m)}: Valorización Inversión dice {d['dif_val']:,.2f} pero la hoja de la sociedad cierra en "
                             f"{d['fin']:,.2f}; se usó el cierre de la hoja. Confirmar contra el extracto.")
            if d and d["derivado"]:
                notas.append(f"{BANCOS[banco]} {etiqueta(m)}: la sociedad no figura en Valorización Inversión; el saldo final se calculó "
                             f"(inicial + compras - ventas + rendimiento del banco). Confirmar contra el extracto.")
            if d and prev_d and abs(d["ini"] - prev_d["fin"]) > 1:
                notas.append(f"{BANCOS[banco]} {etiqueta(m)}: el saldo inicial del reporte ({d['ini']:,.2f}) no coincide con el saldo final "
                             f"del mes anterior ({prev_d['fin']:,.2f}).")
            if d:
                prev_d = d
            if m not in por_mes:
                prev_d = None
                notas.append(f"{BANCOS[banco]} {etiqueta(m)}: no hay reporte del banco en DRIVE - FCI; el mes queda sin dato (s/d).")
        secciones[banco] = filas
    for banco in secciones:
        cob = sorted(cobertura[banco])
        notas.append(f"{BANCOS[banco]}: reportes disponibles en DRIVE - FCI de {etiqueta(cob[0])} a {etiqueta(cob[-1])}.")
    return nombre, secciones, notas


def escribir(cuit, desde, hasta, salida):
    from openpyxl.styles import Font, PatternFill, Alignment
    nombre, secciones, notas = armar(cuit, desde, hasta)
    if not secciones:
        print("Sin FCI para ese CUIT en el periodo")
        return None
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Cuadro FCI"
    cab = PatternFill("solid", fgColor="1F4E78")
    neg = Font(bold=True)
    ws["A1"] = f"{nombre} - CUIT {cuit}"
    ws["A1"].font = neg
    ws["A2"] = f"Fondos Comunes de Inversión - movimientos mensuales {etiqueta(desde)} a {etiqueta(hasta)} (en $)"
    ws["A2"].font = neg
    ws["A3"] = "Rendimiento = Saldo final - Saldo inicial - Compra de cuotapartes + Venta/Rescates. Control = ese rendimiento menos el que informa el banco (tiene que dar 0)."
    fila = 5
    refs, conDatos = {}, set()
    for banco, filas in secciones.items():
        ws.cell(fila, 1, f"{BANCOS[banco].upper()}").font = neg
        fila += 1
        for j, t in enumerate(["Mes", "Saldo inicial", "Compra de cuotapartes", "Venta / Rescates", "Rendimiento mensual",
                               "Saldo final", "% rend. s/ saldo inicial + compras", "Rendimiento según banco", "Control"], 1):
            c = ws.cell(fila, j, t)
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = cab
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        fila += 1
        r0 = fila
        prev = None
        for m, d in filas:
            ws.cell(fila, 1, etiqueta(m))
            if d:
                ws.cell(fila, 2, f"=F{fila-1}" if prev else round(d["ini"], 2))
                ws.cell(fila, 3, round(d["compras"], 2))
                ws.cell(fila, 4, round(d["ventas"], 2))
                ws.cell(fila, 6, round(d["fin"], 2))
                if d["derivado"]:
                    ws.cell(fila, 6).fill = PatternFill("solid", fgColor="FFF2CC")
                ws.cell(fila, 8, round(d["rend"], 2))
                ws.cell(fila, 9, f'=IF(ISNUMBER(E{fila}),ROUND(E{fila}-H{fila},0),"")')
            else:
                ws.cell(fila, 2, f"=F{fila-1}" if prev else None)
                ws.cell(fila, 5, "s/d")
            if d:
                ws.cell(fila, 5, f'=IF(ISNUMBER(F{fila}),F{fila}-B{fila}-C{fila}+D{fila},"s/d")')
            ws.cell(fila, 7, f'=IF(ISNUMBER(E{fila}),IF(B{fila}+C{fila}<>0,E{fila}/(B{fila}+C{fila}),""),"")')
            for j in range(2, 9):
                ws.cell(fila, j).number_format = "0.00%" if j == 7 else NUM
            ws.cell(fila, 9).number_format = NUM
            prev = d
            fila += 1
        r1 = fila - 1
        ws.cell(fila, 1, "TOTAL").font = neg
        ws.cell(fila, 2, f"=B{r0}")
        for j, col in ((3, "C"), (4, "D"), (5, "E"), (8, "H")):
            ws.cell(fila, j, f"=SUM({col}{r0}:{col}{r1})")
        ult = max(r0 + k for k, (_, d) in enumerate(filas) if d)
        ws.cell(fila, 6, f"=F{ult}")
        ws.cell(fila, 9, f"=SUM(I{r0}:I{r1})")
        for j in range(2, 10):
            ws.cell(fila, j).number_format = NUM
            ws.cell(fila, j).font = neg
        refs[banco] = {m: r0 + k for k, (m, _) in enumerate(filas)}
        conDatos.update(r0 + k for k, (_, d) in enumerate(filas) if d)
        fila += 2
    # total de la sociedad
    ws.cell(fila, 1, f"TOTAL FCI {nombre}").font = neg
    fila += 1
    for j, t in enumerate(["Mes", "Saldo inicial", "Compra de cuotapartes", "Venta / Rescates", "Rendimiento mensual",
                           "Saldo final", "% rend. s/ saldo inicial + compras", "Rendimiento según banco", "Control"], 1):
        c = ws.cell(fila, j, t)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = cab
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    fila += 1
    t0 = fila
    meses_t = sorted({m for r in refs.values() for m in r})
    filas_t = {}
    for m in meses_t:
        ws.cell(fila, 1, etiqueta(m))
        pres = [r[m] for r in refs.values() if m in r]
        n_b = len(pres)
        for j, col in ((2, "B"), (3, "C"), (4, "D"), (5, "E"), (6, "F"), (8, "H")):
            celdas = [f"{col}{r}" for r in pres]
            ws.cell(fila, j, f'=IF(COUNT({",".join(celdas)})={n_b},{"+".join(celdas)},"s/d")')
        ws.cell(fila, 7, f'=IF(ISNUMBER(E{fila}),IF(B{fila}+C{fila}<>0,E{fila}/(B{fila}+C{fila}),""),"")')
        ws.cell(fila, 9, f'=IF(ISNUMBER(E{fila}),ROUND(E{fila}-H{fila},0),"")')
        for j in range(2, 10):
            ws.cell(fila, j).number_format = "0.00%" if j == 7 else NUM
        if all(r in conDatos for r in pres):
            filas_t[m] = fila
        fila += 1
    ws.cell(fila, 1, "TOTAL").font = neg
    ws.cell(fila, 2, f"=B{t0}")
    for j, col in ((3, "C"), (4, "D"), (5, "E"), (8, "H"), (9, "I")):
        ws.cell(fila, j, f"=SUM({col}{t0}:{col}{fila-1})")
    ws.cell(fila, 6, f"=F{filas_t[max(filas_t)]}")
    for j in range(2, 10):
        ws.cell(fila, j).number_format = NUM
        ws.cell(fila, j).font = neg
    fila += 2
    ws.cell(fila, 1, "NOTAS").font = neg
    fila += 1
    ws.cell(fila, 1, "Fuente: reportes mensuales del banco en 0 - ESTUDIO/DRIVE - FCI (hojas Consolidado, Valorización Inversión y la hoja de la sociedad). Generado con fci_rendimiento.py.")
    for n in notas:
        fila += 1
        ws.cell(fila, 1, n)
    ws.column_dimensions["A"].width = 12
    for col in "BCDEFH":
        ws.column_dimensions[col].width = 19
    ws.column_dimensions["G"].width = 16
    ws.column_dimensions["I"].width = 14
    os.makedirs(os.path.dirname(salida), exist_ok=True)
    wb.save(salida)
    return salida


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--cuit", required=True)
    ap.add_argument("--desde", type=int, required=True, help="AAAAMM")
    ap.add_argument("--hasta", type=int, required=True, help="AAAAMM")
    ap.add_argument("--salida", help="ruta del .xlsx (por defecto, 03-Bancos y Conciliaciones/FCI de la sociedad)")
    a = ap.parse_args()
    salida = a.salida
    if not salida:
        base = carpeta_sociedad(a.cuit)
        if not base:
            sys.exit("No encuentro la carpeta de la sociedad; pasar --salida")
        nombre = armar(a.cuit, a.desde, a.hasta)[0] or a.cuit
        salida = os.path.join(base, "03-Bancos y Conciliaciones", "FCI",
                              f"{a.desde}-{a.hasta} - Cuadro FCI automatico - {nombre}.xlsx")
    r = escribir(a.cuit, a.desde, a.hasta, salida)
    if r:
        print("Generado:", r)


if __name__ == "__main__":
    sys.exit(main())
