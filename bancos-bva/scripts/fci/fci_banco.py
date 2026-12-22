#!/usr/bin/env python3
"""FCI por sociedad desde el BANCO: rendimiento mes a mes, movimientos y saldos.

Fuentes (SOLO los resumenes de inversiones del banco; el extracto de la cuenta corriente NO se usa):
  - Galicia: "Extracto de inversiones" (Cuentas > Resumenes y extractos > Inversiones), bajado con
    inversiones-galicia a 03-Bancos y Conciliaciones/FCI/GALICIA/AAAA: posicion por fondo y movimientos.
  - BBVA (Frances): resumen de cuenta custodia (Inversiones > Cuenta custodia > Resumenes), bajado con
    inversiones-bbva a 03-Bancos y Conciliaciones/FCI/BBVA/AAAA: saldos y operaciones realizadas.
  - Comafi: "Reporte global" de Comafi Fondos (Inversiones > Fondos Comunes de Inversion > Ingresar > Operaciones >
    Generar reporte), en 03-Bancos y Conciliaciones/FCI/COMAFI/AAAA: operaciones con cuotapartes y valor del dia.
  - Si falta el resumen de inversiones/custodia, ese banco queda SIN DATOS y se avisa en Notas.
  - VCP de CAFCI (api.argentinadatos.com) solo para valuar un mes sin cotizacion en el resumen (queda indicado).
  - DRIVE - FCI (informacion que brinda SOY) se usa solo como CONTROL, nunca como fuente.

Uso:
  python3 fci_banco.py --cuit 30-00000000-7 --desde 202508 --hasta 202607 [--salida archivo.xlsx]
"""
import argparse, collections, datetime as dt, glob, json, os, re, subprocess, sys, time

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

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
CACHE_VCP = os.path.expanduser("~/.cache/bva-fci/vcp")
API = "https://api.argentinadatos.com/v1/finanzas/fci/{cat}/{fecha}"
CATEGORIAS = ["mercadoDinero", "rentaFija"]
# abreviaturas de los resumenes -> nombre de la clase en CAFCI
FONDOS_BBVA = {"FBA RENPEB": "FBA Renta Pesos - Clase B", "FBA RENPEA": "FBA Renta Pesos - Clase A"}
MESES_ES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]
NUM = "#,##0.00;[Red]-#,##0.00"


# ----------------------------------------------------------------------------------------------- utilidades
def norm(s):
    return re.sub(r"[^a-z0-9]", "", (s or "").lower())


def num_ar(s):
    """'1.234.567,89' -> 1234567.89"""
    return float(s.replace(".", "").replace(",", "."))


def etiqueta(m):
    return f"{MESES_ES[m % 100 - 1]}-{str(m // 100)[2:]}"


def rango_meses(desde, hasta):
    m, out = desde, []
    while m <= hasta:
        out.append(m)
        m = m + 1 if m % 100 < 12 else (m // 100 + 1) * 100 + 1
    return out


def fin_de_mes(m):
    y, mm = divmod(m, 100)
    return dt.date(y + (mm == 12), mm % 12 + 1, 1) - dt.timedelta(days=1)


def ultimo_habil(m):
    d = fin_de_mes(m)
    while d.weekday() > 4:
        d -= dt.timedelta(days=1)
    return d


def carpeta_sociedad(cuit):
    c = glob.glob(os.path.join(UNIDAD, f"* - {cuit.replace('-', '')}"))
    return c[0] if c else None


# ----------------------------------------------------------------------------------------------- VCP (CAFCI)
class VCP:
    """Valor cuota parte diario por fondo. Origen de cada valor: CAFCI, banco (precio de la operacion o deducido
    de un rescate total) o interpolado."""

    def __init__(self):
        os.makedirs(CACHE_VCP, exist_ok=True)
        self.serie = collections.defaultdict(dict)      # fondo -> {fecha: (vcp, origen)}
        self.dias_bajados = set()

    def _dia(self, fecha, cat):
        p = os.path.join(CACHE_VCP, f"{fecha.isoformat()}_{cat}.json")
        vacio_viejo = (os.path.exists(p) and os.path.getsize(p) <= 2
                       and time.time() - os.path.getmtime(p) > 3 * 86400 and (dt.date.today() - fecha).days < 400)
        if not os.path.exists(p) or vacio_viejo:          # un dia vacio se reintenta: la API se completa tarde
            url = API.format(cat=cat, fecha=fecha.strftime("%Y/%m/%d"))
            datos = None
            for intento in range(5):
                r = subprocess.run(["curl", "-s", "-m", "30", url], capture_output=True, text=True)
                try:
                    datos = json.loads(r.stdout)
                except ValueError:
                    datos = None
                if isinstance(datos, list):
                    break
                if isinstance(datos, dict) and (datos.get("error") == "Not found" or datos.get("code") == "not_found"):  # feriado: no hay archivo
                    datos = []
                    break
                time.sleep(4 * (intento + 1))           # la API limita la velocidad
            if not isinstance(datos, list):
                return []
            with open(p, "w") as f:
                json.dump(datos, f)
            time.sleep(1.0)
        with open(p) as f:
            return json.load(f)

    def cargar(self, fondos, d0, d1):
        """Baja (o lee de la cache) los dias habiles entre d0 y d1 para los fondos pedidos."""
        claves = {norm(f): f for f in fondos}
        d = d0
        while d <= d1:
            if d.weekday() < 5:
                for cat in CATEGORIAS:
                    hallados = False
                    for x in self._dia(d, cat):
                        f = claves.get(norm(x.get("fondo")))
                        if f and x.get("vcp") and x.get("fecha") == d.isoformat():
                            self.serie[f].setdefault(d, (x["vcp"] / 1000, "CAFCI"))
                            hallados = True
                    if hallados or cat == CATEGORIAS[-1]:
                        break
            d += dt.timedelta(days=1)

    def poner(self, fondo, fecha, valor, origen):
        if fecha not in self.serie[fondo] or self.serie[fondo][fecha][1] == "interpolado":
            self.serie[fondo][fecha] = (valor, origen)

    def tiene(self, fondo, fecha):
        return fecha in self.serie[fondo] and self.serie[fondo][fecha][1] != "interpolado"

    def valor(self, fondo, fecha):
        s = self.serie[fondo]
        if fecha in s:
            return s[fecha]
        reales = sorted(k for k, v in s.items() if v[1] != "interpolado")
        antes = [k for k in reales if k < fecha]
        despues = [k for k in reales if k > fecha]
        if not antes or not despues:
            k = (antes or despues or [None])[-1 if antes else 0]
            if k is None:
                raise ValueError(f"sin VCP de {fondo}")
            return s[k][0], f"VCP del {k:%d/%m/%y} (no hay otro)"
        a, b = antes[-1], despues[0]
        v = s[a][0] * (s[b][0] / s[a][0]) ** ((fecha - a).days / (b - a).days)
        return v, "interpolado"


# ----------------------------------------------------------------------------------------------- Galicia
def ops_galicia(base):
    """Suscripciones y rescates de FCI de los extractos depurados de Galicia (todas las cuentas)."""
    ops, meses, vistos = [], set(), set()
    for carpeta in glob.glob(os.path.join(base, "*")):
        if "GALICIA" not in os.path.basename(carpeta).upper() or not os.path.isdir(carpeta):
            continue
        for f in sorted(glob.glob(os.path.join(carpeta, "**", "*depurad*.xlsx"), recursive=True)):
            m = re.search(r"_(20\d{4})_", os.path.basename(f))
            if m:
                meses.add(int(m.group(1)))
            ws = openpyxl.load_workbook(f, read_only=True, data_only=True).worksheets[0]
            for r in ws.iter_rows(min_row=2, values_only=True):
                r = tuple(r) + (None,) * 8
                desc = (r[1] or "").strip().upper()
                mm = re.match(r"(SUSCRIPCION|RESCATE)\s+(\S+)", desc)
                if not mm or not isinstance(r[3], (int, float)):
                    continue
                fecha = r[0] if isinstance(r[0], (dt.date, dt.datetime)) else dt.datetime.strptime(str(r[0]), "%d/%m/%y")
                fecha = fecha.date() if isinstance(fecha, dt.datetime) else fecha
                fondo_txt = (r[2] or "").split("\n")[0].strip() or mm.group(2)
                clave = (fecha, desc, round(float(r[3]), 2), r[4])
                if clave in vistos:                       # el mismo movimiento en dos archivos
                    continue
                vistos.add(clave)
                imp = -float(r[3])                        # debito en cuenta = suscripcion (+), credito = rescate (-)
                ops.append({"banco": "GALICIA", "fondo_txt": fondo_txt, "fecha": fecha, "tipo": mm.group(1),
                            "importe": imp, "fuente": r[6] or os.path.basename(f),
                            "total": mm.group(1) == "RESCATE" and abs(imp - round(imp)) > 0.001})
    ops.sort(key=lambda o: o["fecha"])                    # estable: dentro del dia, el orden del extracto
    return ops, meses


def fondo_cafci_galicia(txt):
    """'FIMA PREMIUM CLASE A' -> 'Fima Premium - Clase A'"""
    m = re.match(r"(.+?)\s+CLASE\s+(\S+)$", txt.strip(), re.I)
    return f"{m.group(1).title()} - Clase {m.group(2).upper()}" if m else txt.title()


def cuotas_galicia(ops, vcp, fondo, notas):
    """Cuotapartes de cada operacion y saldo de cuotas despues de cada una. Devuelve (apertura, controles)."""
    # VCP faltantes que se pueden deducir: entre dos rescates totales, si hay un solo dia sin VCP
    anclas = [i for i, o in enumerate(ops) if o["total"]]
    for a, b in zip(anclas, anclas[1:]):                  # entre dos rescates totales la tenencia parte de 0
        tramo = ops[a + 1:b + 1]
        faltan = sorted({o["fecha"] for o in tramo if not vcp.tiene(fondo, o["fecha"])})
        if len(faltan) != 1:
            continue
        x = faltan[0]
        resc = -ops[b]["importe"]
        conocidas = sum(o["importe"] / vcp.valor(fondo, o["fecha"])[0] for o in tramo[:-1] if o["fecha"] != x)
        s_x = sum(o["importe"] for o in tramo[:-1] if o["fecha"] == x)
        if ops[b]["fecha"] == x:
            if conocidas:
                v = (resc - s_x) / conocidas
            else:
                continue
        else:
            v_b = vcp.valor(fondo, ops[b]["fecha"])[0]
            den = resc / v_b - conocidas
            if den <= 0 or not s_x:
                continue
            v = s_x / den
        vcp.poner(fondo, x, v, "deducido del banco")
        # el rescate total que abre el tramo (dia x) tambien usa este VCP
    for o in ops:
        o["vcp"], o["vcp_origen"] = vcp.valor(fondo, o["fecha"])
        o["cuotas"] = o["importe"] / o["vcp"]
    controles = []
    if not anclas:
        notas.append(f"Galicia {fondo}: no hay ningún rescate total en los extractos; sin ancla no se puede saber la "
                     f"tenencia con el banco. Hace falta la tenencia de algún día (detalle de inversiones del sitio).")
        return None, controles
    saldo = [None] * len(ops)
    saldo[anclas[0]] = 0.0
    for i in range(anclas[0] - 1, -1, -1):
        saldo[i] = saldo[i + 1] - ops[i + 1]["cuotas"]
    for i in range(anclas[0] + 1, len(ops)):
        if ops[i]["total"]:
            antes = saldo[i - 1]
            controles.append((ops[i]["fecha"], -ops[i]["importe"], antes, -ops[i]["cuotas"], antes + ops[i]["cuotas"]))
            saldo[i] = 0.0
        else:
            saldo[i] = saldo[i - 1] + ops[i]["cuotas"]
    for o, s in zip(ops, saldo):
        o["saldo_cuotas"] = s
    apertura = saldo[0] - ops[0]["cuotas"]
    if apertura < -1:
        notas.append(f"Galicia {fondo}: la tenencia calculada antes de la primera operación da negativa "
                     f"({apertura:,.2f} cuotapartes); faltan extractos o hay un rescate total no detectado.")
    return apertura, controles


# ----------------------------------------------------------------------------------------------- BBVA
def _texto_pdf(path):
    try:
        import pdfplumber
    except ImportError:
        sys.exit("Falta pdfplumber para leer los resúmenes de BBVA: python3 -m pip install --user pdfplumber")
    with pdfplumber.open(path) as pdf:
        return "\n".join((p.extract_text() or "") for p in pdf.pages)


RE_OP = re.compile(r"^(\d\d/\d\d) (\d\d/\d\d) (COMPRA|VENTA) (?:CR|DB) (.+?) ([\d.]+,\d+) ([\d.]+,\d+) [\d.]+,\d+ ([\d.]+,\d+)$")
RE_CAJA = re.compile(r"^(\d\d/\d\d) (?:(\d{3}) )?OPER\.FONDO COMUN DE INVERSI (\S+) (-?[\d.]+,\d+) (-?[\d.]+,\d+)$")
RE_TEN = re.compile(r"^(.+?) (-?[\d.]+,\d+) (-?[\d.]+,\d+) (-?[\d.]+,\d+) ([\d.]+,\d+) ([\d.]+,\d+)$")


def ops_bbva(base):
    """Operaciones de FCI, tenencias y movimientos de cuenta corriente de los resumenes PDF de BBVA.

    Dos lineas identicas dentro de un mismo resumen son dos operaciones (ej. dos rescates iguales el mismo dia);
    solo se descartan las que se repiten en OTRO resumen (solapamiento entre periodos)."""
    por_archivo, tenencias, caja, vistos_caja = [], [], [], set()
    for carpeta in glob.glob(os.path.join(base, "*")):
        nom = os.path.basename(carpeta).upper()
        if not os.path.isdir(carpeta) or not ("BBVA" in nom or "FRANCES" in nom):
            continue
        for f in sorted(glob.glob(os.path.join(carpeta, "**", "*.pdf"), recursive=True)):
            txt = _texto_pdf(f)
            anios = collections.Counter(re.findall(r"\b\d\d/(\d\d)/(\d\d)\b", txt))
            if not anios or ("OPERACIONES REALIZADAS" not in txt and "Inversiones" not in txt and "FONDO COMUN" not in txt):
                continue
            (mes_r, anio_r), _ = anios.most_common(1)[0]
            mes_r, anio_r = int(mes_r), 2000 + int(anio_r)
            cta = re.search(r"CTA\. T[ÍI]TULOS (\d+/\d+)", txt)
            cuenta = cta.group(1) if cta else None
            fuente = os.path.basename(f)
            orden = (anio_r * 100 + mes_r, fuente)
            ops_f, en_ten = [], False

            def fecha_de(ddmm):
                d, m_ = map(int, ddmm.split("/"))
                anio = anio_r - 1 if m_ - mes_r > 6 else (anio_r + 1 if mes_r - m_ > 6 else anio_r)
                return dt.date(anio, m_, d)

            for ln in txt.split("\n"):
                ln = ln.strip()
                if ln.startswith("CONCEPTO SDO. ANT"):
                    en_ten = True
                    continue
                if en_ten:
                    if ln.startswith("TOTAL"):
                        en_ten = False
                        continue
                    mt = RE_TEN.match(ln)
                    if mt and mt.group(1) in FONDOS_BBVA:
                        tenencias.append({"fondo_txt": mt.group(1), "ant": num_ar(mt.group(2)), "mov": num_ar(mt.group(3)),
                                          "act": num_ar(mt.group(4)), "cotiz": num_ar(mt.group(5)), "importe": num_ar(mt.group(6)),
                                          "orden": orden, "cuenta": cuenta, "fuente": fuente})
                mc = RE_CAJA.match(ln)
                if mc and (mc.group(3), mc.group(4)) not in vistos_caja:
                    vistos_caja.add((mc.group(3), mc.group(4)))
                    caja.append({"fecha": fecha_de(mc.group(1)), "importe_cc": num_ar(mc.group(4)), "ref": mc.group(3),
                                 "fuente": fuente, "orden": orden})
                mo = RE_OP.match(ln)
                if mo and mo.group(4) in FONDOS_BBVA:
                    cuotas, precio, imp = num_ar(mo.group(5)), num_ar(mo.group(6)) / 1000, num_ar(mo.group(7))
                    signo = 1 if mo.group(3) == "COMPRA" else -1
                    # el importe que se mueve es cuotas x precio: BBVA a veces parte una orden en dos lineas
                    # (ej. 37.730,20 y 0,16 cuotas) y repite en las dos el total de la orden
                    ops_f.append({"banco": "FRANCES", "fondo_txt": mo.group(4), "fecha": fecha_de(mo.group(1)),
                                  "liq": mo.group(2), "tipo": "SUSCRIPCION" if signo > 0 else "RESCATE",
                                  "importe": signo * cuotas * precio, "importe_informado": signo * imp, "cuotas": signo * cuotas,
                                  "vcp": precio, "vcp_origen": "banco (precio de la operación)", "fuente": fuente,
                                  "orden": orden, "cuenta": cuenta, "total": False})
            por_archivo.append(ops_f)
    # deduplicar solo entre resumenes: para cada operacion se queda el resumen que mas veces la trae
    conteo = collections.defaultdict(collections.Counter)
    for ops_f in por_archivo:
        for o in ops_f:
            conteo[(o["fecha"], o["liq"], o["tipo"], o["fondo_txt"], o["cuotas"], o["importe_informado"])][o["fuente"]] += 1
    ops = []
    for ops_f in por_archivo:
        for o in ops_f:
            c = conteo[(o["fecha"], o["liq"], o["tipo"], o["fondo_txt"], o["cuotas"], o["importe_informado"])]
            if o["fuente"] == max(sorted(c), key=lambda k: c[k]):
                ops.append(o)
    ops.sort(key=lambda o: (o["orden"], o["fecha"]))
    tenencias.sort(key=lambda t: t["orden"])
    caja.sort(key=lambda c: c["fecha"])
    return ops, tenencias, caja


def cuotas_bbva(ops, tenencias, notas, nombre):
    """Saldo de cuotas despues de cada operacion. Cada resumen arranca de su 'SDO. ANT': si no coincide con lo que
    venia (falta un resumen o no se pudo leer), se agrega un AJUSTE y los meses del hueco quedan marcados incompletos.
    Devuelve (ops con ajustes, apertura, controles, meses_incompletos)."""
    controles, incompletos = [], set()
    archivos = sorted({o["orden"] for o in ops if "orden" in o} | {t["orden"] for t in tenencias})
    if not tenencias:
        notas.append(f"{nombre}: ningún resumen trae la sección Inversiones; la tenencia se arma solo con las operaciones desde 0.")
    salida, s, apertura, ult_fecha = [], None, 0.0, None
    for orden in archivos:
        ops_f = [o for o in ops if o.get("orden") == orden]
        t = next((x for x in tenencias if x["orden"] == orden), None)
        if t:
            if s is None:
                s = apertura = t["ant"]
            elif abs(s - t["ant"]) > 1:
                fecha_aj = ops_f[0]["fecha"] if ops_f else (ult_fecha or dt.date.min) + dt.timedelta(days=1)
                notas.append(f"{nombre}: {t['fuente']} arranca con {t['ant']:,.2f} cuotapartes y lo anterior llegaba a {s:,.2f} "
                             f"(diferencia {t['ant'] - s:,.2f}); falta un resumen o no se pudo leer. Se ajustó al saldo del banco y "
                             f"los meses entre {(ult_fecha or fecha_aj):%d/%m/%y} y {fecha_aj:%d/%m/%y} quedan INCOMPLETOS.")
                salida.append({"banco": "FRANCES", "fondo_txt": t["fondo_txt"], "fecha": fecha_aj, "tipo": "AJUSTE",
                               "importe": 0.0, "cuotas": t["ant"] - s, "vcp": 0.0, "vcp_origen": "",
                               "fuente": t["fuente"] + " (SDO. ANT)", "total": False, "ajuste": True})
                d = ult_fecha or fecha_aj
                while d <= fecha_aj:
                    incompletos.add(int(d.strftime("%Y%m")))
                    d += dt.timedelta(days=28)
                incompletos.add(int(fecha_aj.strftime("%Y%m")))
                s = t["ant"]
        elif s is None:
            s = 0.0
        for o in ops_f:
            s += o["cuotas"]
            salida.append(o)
        if t and ops_f:
            controles.append((t["fuente"], t["ant"], t["mov"], t["act"], s, s - t["act"]))
        if t and not ops_f and abs(t["mov"]) > 0.01:
            notas.append(f"{nombre}: {t['fuente']} informa movimientos por {t['mov']:,.2f} cuotapartes pero no se pudo leer ninguna operación.")
            s = t["act"]
        if ops_f:
            ult_fecha = ops_f[-1]["fecha"]
    # cola tomada de la cuenta corriente (sin resumen de titulos)
    for o in ops:
        if "orden" not in o:
            s = (s or 0.0) + o["cuotas"]
            salida.append(o)
    salida.sort(key=lambda o: o["fecha"])
    t_acum = apertura
    for o in salida:
        t_acum += o["cuotas"]
        o["saldo_cuotas"] = t_acum
    return salida, apertura, controles, incompletos


# ----------------------------------------------------------------------------------------------- Galicia: extracto de inversiones
# PDF que baja ~/bva-bancos/scripts/inversiones-galicia.js en 03-Bancos y Conciliaciones/FCI/GALICIA/AAAA/.
# Trae, por cuenta comitente, la "Posicion al dd/mm/aaaa" de cada fondo (cuotas, valor cuota, saldo) y los
# "Movimientos / Operaciones" del mes (fecha, SUSCRIPCION/RESCATE, cuotas, valor, monto neto).
RE_INV_POS = re.compile(r"^(FIMA .+?CLASE [A-Z0-9]+) (\d[\d .,]*?) \$ ([\d.]+,\d+) \$ ([\d.]+,\d+)$")
RE_INV_MOV = re.compile(r"^(\d\d/\d\d/\d{4}) (SUSCRIPCION|RESCATE) ([\d.]+,\d+) \$ ([\d.]+,\d+) \$ ([\d.]+,\d+) (\d\d/\d\d/\d{4})$")


def inversiones_galicia(base):
    """{fondo: {aaaamm: dict(cuotas, vcp, saldo, fecha, fuente)}}, movimientos, años con archivo."""
    pos, por_archivo, anios = collections.defaultdict(dict), [], set()
    for carpeta in [os.path.join(base, "FCI", "GALICIA")]:
        for f in sorted(glob.glob(os.path.join(carpeta, "**", "*.pdf"), recursive=True)):
            txt = _texto_pdf(f)
            # sin tenencia al cierre el extracto no trae "Posicion al": el mes sale de "Operaciones del ... al dd/mm/aaaa"
            mp = (re.search(r"Posicion al (\d\d)/(\d\d)/(\d{4})", txt)
                  or re.search(r"Operaciones del \d\d/\d\d/\d{4} al (\d\d)/(\d\d)/(\d{4})", txt))
            if not mp:
                continue
            fecha_pos = dt.date(int(mp.group(3)), int(mp.group(2)), int(mp.group(1)))
            mes = fecha_pos.year * 100 + fecha_pos.month
            anios.add(fecha_pos.year)
            fondo_mov, movs_f = None, []
            for ln in (l.strip() for l in txt.split("\n")):
                m = RE_INV_POS.match(ln)
                if m:
                    fondo = fondo_cafci_galicia(m.group(1))
                    d = pos[fondo].setdefault(mes, {"cuotas": 0.0, "saldo": 0.0, "vcp": 0.0, "fecha": fecha_pos, "fuente": os.path.basename(f)})
                    d["cuotas"] += num_ar(m.group(2).replace(" ", ""))
                    d["saldo"] += num_ar(m.group(4))
                    d["vcp"] = num_ar(m.group(3))
                    continue
                if ln.startswith("FONDO - "):
                    fondo_mov = fondo_cafci_galicia(ln[8:].strip())
                    continue
                m = RE_INV_MOV.match(ln)
                if m and fondo_mov:
                    signo = 1 if m.group(2) == "SUSCRIPCION" else -1
                    movs_f.append({"banco": "GALICIA", "fondo": fondo_mov, "fondo_txt": fondo_mov,
                                   "fecha": dt.datetime.strptime(m.group(1), "%d/%m/%Y").date(),
                                   "tipo": m.group(2), "cuotas": signo * num_ar(m.group(3)), "vcp": num_ar(m.group(4)),
                                   "importe": signo * num_ar(m.group(5)), "vcp_origen": "banco (extracto de inversiones)",
                                   "fuente": os.path.basename(f), "total": False})
            por_archivo.append(movs_f)
    # el mismo mes bajado dos veces: se queda el archivo que mas veces trae cada movimiento
    conteo = collections.defaultdict(collections.Counter)
    for movs_f in por_archivo:
        for o in movs_f:
            conteo[(o["fondo"], o["fecha"], o["tipo"], o["cuotas"], o["importe"])][o["fuente"]] += 1
    movs = []
    for movs_f in por_archivo:
        for o in movs_f:
            c = conteo[(o["fondo"], o["fecha"], o["tipo"], o["cuotas"], o["importe"])]
            if o["fuente"] == max(sorted(c), key=lambda k: c[k]):
                movs.append(o)
    movs.sort(key=lambda o: o["fecha"])
    return pos, movs, anios


def tabla_inversiones_galicia(fondo, pos_f, movs, meses, anios, vcp, notas, controles, banco="Galicia", documento="extracto de inversiones"):
    """Filas por mes con la posicion y los movimientos que informa el banco."""
    filas, prev_cu = [], None
    con_dato = set(pos_f) | {int(o["fecha"].strftime("%Y%m")) for o in movs if o["fondo"] == fondo}
    ultimo = max(con_dato) if con_dato else None
    for m in meses:
        # despues del ultimo resumen, si quedaba tenencia, el banco todavia no publico el mes: sin datos
        if ultimo and m > ultimo and (pos_f.get(ultimo) or {}).get("cuotas", 0) > 0.01:
            notas.append(f"{banco} {fondo} {etiqueta(m)}: todavía no hay {documento} de ese mes (el último es {etiqueta(ultimo)}); queda sin datos.")
            filas.append((m, None))
            prev_cu = None
            continue
        if m // 100 not in anios:
            filas.append((m, None))
            prev_cu = None
            continue
        p = pos_f.get(m)
        mv = [o for o in movs if o["fondo"] == fondo and int(o["fecha"].strftime("%Y%m")) == m]
        neto = sum(o["cuotas"] for o in mv)
        cu_fin = p["cuotas"] if p else 0.0
        previo = m - 1 if m % 100 > 1 else (m // 100 - 1) * 100 + 12
        p_ant = pos_f.get(previo)
        cu_ini = p_ant["cuotas"] if p_ant else (prev_cu if prev_cu is not None else cu_fin - neto)
        if p_ant:
            v_ini = p_ant["vcp"]
        elif abs(cu_ini) < 0.01:
            v_ini = 0.0
        else:
            v_ini = vcp.valor(fondo, ultimo_habil(previo))[0] if vcp.serie[fondo] else 0.0
            if prev_cu is None:
                notas.append(f"{banco} {fondo} {etiqueta(m)}: no está el {documento} de {etiqueta(previo)}; el saldo "
                             f"inicial ({cu_ini:,.2f} cuotapartes) se valuó con el VCP de CAFCI. Bajar ese mes para tenerlo del banco.")
        if p or mv or abs(cu_ini) > 0.01:
            dif = cu_ini + neto - cu_fin
            controles.append((f"{banco} {fondo}", f"Cuotapartes {etiqueta(m)}: anterior + movimientos - posición", cu_ini, cu_ini + neto, cu_fin, round(dif, 4)))
            if abs(dif) > 0.05:
                notas.append(f"{banco} {fondo} {etiqueta(m)}: la posición anterior más los movimientos da {cu_ini + neto:,.2f} cuotapartes "
                             f"y el extracto informa {cu_fin:,.2f}; falta un movimiento o un extracto.")
        filas.append((m, {"cu_ini": cu_ini, "v_ini": v_ini, "compras": sum(o["importe"] for o in mv if o["importe"] > 0),
                          "ventas": -sum(o["importe"] for o in mv if o["importe"] < 0), "cu_fin": cu_fin,
                          "v_fin": p["vcp"] if p else 0.0, "f_fin": p["fecha"] if p else ultimo_habil(m),
                          "o_fin": f"banco (posición del {documento})" if p else "sin posición en el banco (sin tenencia)",
                          "movs": len(mv)}))
        prev_cu = cu_fin
    return filas


# ----------------------------------------------------------------------------------------------- BBVA: resumen de cuenta custodia
# PDF que baja navegador/inversiones-bbva-*.js y archiva scripts/archivar-inversiones-bbva.js en
# 03-Bancos y Conciliaciones/FCI/BBVA/AAAA/. Mes calendario completo: "PERIODO dd/mm/aaaa AL dd/mm/aaaa",
# SALDOS DISPONIBLES (fondo, saldo anterior, movimientos, saldo actual, cotizacion, importe) y OPERACIONES REALIZADAS.
RE_CUS_TEN = re.compile(r"^(FBA \S+) (-?[\d.]+,\d+) (-?[\d.]+,\d+) (-?[\d.]+,\d+) ([\d.]+,\d+) ([\d.]+,\d+)$")
RE_CUS_OP = re.compile(r"^(\d\d/\d\d) (\d\d/\d\d) (COMPRA|VENTA) (?:CR|DB) (FBA \S+) ([\d.]+,\d+) ([\d.]+,\d+) [\d.]+,\d+ ([\d.]+,\d+)$")


def custodia_bbva(base):
    """Igual que inversiones_galicia: ({fondo: {aaaamm: posicion}}, movimientos, años con archivo)."""
    pos, movs, anios = collections.defaultdict(dict), [], set()
    for carpeta in [os.path.join(base, "FCI", "BBVA")]:
        for f in sorted(glob.glob(os.path.join(carpeta, "**", "*.pdf"), recursive=True)):
            txt = _texto_pdf(f)
            mp = re.search(r"PERIODO (\d\d)/(\d\d)/(\d{4}) AL (\d\d)/(\d\d)/(\d{4})", txt)
            if not mp:
                continue
            fin = dt.date(int(mp.group(6)), int(mp.group(5)), int(mp.group(4)))
            mes = fin.year * 100 + fin.month
            anios.add(fin.year)
            for ln in (l.strip() for l in txt.split("\n")):
                m = RE_CUS_TEN.match(ln)
                if m and m.group(1) in FONDOS_BBVA:
                    fondo = FONDOS_BBVA[m.group(1)]
                    d = pos[fondo].setdefault(mes, {"cuotas": 0.0, "saldo": 0.0, "vcp": 0.0, "fecha": fin, "fuente": os.path.basename(f), "ant": 0.0})
                    d["ant"] += num_ar(m.group(2))
                    d["cuotas"] += num_ar(m.group(4))
                    d["vcp"] = num_ar(m.group(5))
                    d["saldo"] += num_ar(m.group(6))
                    continue
                m = RE_CUS_OP.match(ln)
                if m and m.group(4) in FONDOS_BBVA:
                    dd, mm = map(int, m.group(1).split("/"))
                    anio = fin.year - 1 if mm > fin.month else fin.year
                    signo = 1 if m.group(3) == "COMPRA" else -1
                    cuotas, precio = num_ar(m.group(5)), num_ar(m.group(6)) / 1000
                    # importe = cuotas x precio: BBVA a veces parte una orden en dos lineas y repite el total en las dos
                    movs.append({"banco": "FRANCES", "fondo": FONDOS_BBVA[m.group(4)], "fondo_txt": m.group(4),
                                 "fecha": dt.date(anio, mm, dd), "tipo": "SUSCRIPCION" if signo > 0 else "RESCATE",
                                 "cuotas": signo * cuotas, "vcp": precio, "importe": signo * cuotas * precio,
                                 "vcp_origen": "banco (resumen de cuenta custodia)", "fuente": os.path.basename(f), "total": False})
    movs.sort(key=lambda o: o["fecha"])
    return pos, movs, anios


# ----------------------------------------------------------------------------------------------- Comafi: resumen de cuenta de fondos
# "Reporte global" de Comafi Fondos (Inversiones > Fondos Comunes de Inversion > Ingresar > Operaciones > Generar reporte)
# en 03-Bancos y Conciliaciones/FCI/COMAFI/AAAA/. Trae cada operacion con sus cuotapartes y el valor del dia.
# OJO: "Saldos al cierre" muestra la ultima tenencia con saldo aunque despues se haya rescatado todo, y el CUIT impreso es
# el del banco: la tenencia se arma con las cuotapartes de las operaciones.
RE_COM_OP = re.compile(r"^(\d\d/\d\d/\d{4}) (.*?) ?(Suscripción|Rescate) (Pesos?) ([\d.]+,\d+) ([\d.]+,\d+) ([\d.]+,\d+) (\d+)$")
RE_COM_SAL = re.compile(r"^(\d\d/\d\d/\d{4}) (.*?) ?(Pesos?) ([\d.]+,?\d*) ([\d.]+,\d+) ([\d.]+,\d+)$")
MESES_COM = {"ENE": 1, "FEB": 2, "MAR": 3, "ABR": 4, "MAY": 5, "JUN": 6, "JUL": 7, "AGO": 8, "SEP": 9, "OCT": 10, "NOV": 11, "DIC": 12}


def fondos_comafi(base, vcp, notas, controles):
    """Igual que custodia_bbva: ({fondo: {aaaamm: posicion}}, movimientos, años con archivo)."""
    movs, ini, meses, vistas = [], collections.defaultdict(float), set(), set()
    archivos = sorted(glob.glob(os.path.join(base, "FCI", "COMAFI", "**", "*.pdf"), recursive=True))
    for f in archivos:
        ls = [l.strip() for l in _texto_pdf(f).split("\n")]
        mp = re.search(r"Per[ií]odo: 1 (\w{3})\w*\.? (\d{4}) - \d+ (\w{3})\w*\.? (\d{4})", ls[0])
        if not mp:
            notas.append(f"Comafi: no se pudo leer el período de {os.path.basename(f)}.")
            continue
        d, h = (int(mp.group(k + 1)) * 100 + MESES_COM[mp.group(k).upper()] for k in (1, 3))
        primero = not meses or d < min(meses)
        meses |= set(rango_meses(d, h))
        seccion = ""
        for i, ln in enumerate(ls):
            if ln.startswith("Saldos al inicio"):
                seccion = "ini"
            elif ln == "Operaciones":
                seccion = "ops"
            elif ln.startswith("Saldos al cierre"):
                seccion = "fin"
            m = RE_COM_OP.match(ln) if seccion == "ops" else RE_COM_SAL.match(ln) if seccion == "ini" and primero else None
            if not m:
                continue
            crudo = m.group(2) or f"{ls[i - 1]} {ls[i + 1]}"
            fondo = " - ".join(x.strip() for x in re.sub(r"\s+", " ", crudo).split(" - ")[1:])
            fondo = re.sub(r"\bclase\b", "Clase", fondo.title() if fondo.isupper() or "AHORRO" in fondo else fondo, flags=re.I)
            if seccion == "ini":
                ini[fondo] += num_ar(m.group(4))
                continue
            if m.group(8) in vistas:
                continue
            vistas.add(m.group(8))
            dd, mm, aa = map(int, m.group(1).split("/"))
            s = 1 if m.group(3) == "Suscripción" else -1
            movs.append({"banco": "COMAFI", "fondo": fondo, "fondo_txt": fondo, "fecha": dt.date(aa, mm, dd),
                         "tipo": "SUSCRIPCION" if s > 0 else "RESCATE", "cuotas": s * num_ar(m.group(5)), "vcp": num_ar(m.group(6)),
                         "importe": s * num_ar(m.group(7)), "vcp_origen": "banco (resumen de fondos de Comafi)",
                         "fuente": os.path.basename(f), "total": False})
            if abs(num_ar(m.group(5)) * num_ar(m.group(6)) - num_ar(m.group(7))) > 20:
                notas.append(f"Comafi {fondo} {m.group(1)}: cuotapartes × valor no da el importe de la orden {m.group(8)}.")
    movs.sort(key=lambda o: o["fecha"])
    pos = collections.defaultdict(dict)
    for fondo in sorted(set(ini) | {o["fondo"] for o in movs}):
        for o in movs:
            if o["fondo"] == fondo:
                vcp.poner(fondo, o["fecha"], o["vcp"], "banco (valor de la operación)")
        cu = ini[fondo]
        for m in sorted(meses):
            cu += sum(o["cuotas"] for o in movs if o["fondo"] == fondo and int(o["fecha"].strftime("%Y%m")) == m)
            if abs(cu) < 0.01:
                cu = 0.0
                continue
            uh = ultimo_habil(m)
            if not vcp.tiene(fondo, uh):
                vcp.cargar([fondo], uh, uh)
            v, origen = vcp.valor(fondo, uh)
            pos[fondo][m] = {"cuotas": cu, "saldo": cu * v, "vcp": v, "fecha": uh, "fuente": origen, "ant": 0.0}
            if cu < 0:
                notas.append(f"Comafi {fondo} {etiqueta(m)}: la tenencia da negativa ({cu:,.4f}); falta una suscripción anterior.")
        controles.append((f"Comafi {fondo}", f"Cuotapartes al {etiqueta(max(meses))} según las operaciones", cu, cu, 0.0, round(cu, 4)))
    return pos, movs, {m // 100 for m in meses}, meses


# ----------------------------------------------------------------------------------------------- armado
def tabla_mensual(ops, apertura, meses, vcp, fondo, primera_fecha_dato):
    """Filas por mes: saldo inicial, compras, ventas, saldo final, cuotas y VCP de cierre."""
    filas = []
    for m in meses:
        fin = fin_de_mes(m)
        if fin < primera_fecha_dato:
            filas.append((m, None))
            continue
        ini_m = fin_de_mes(m - 1 if m % 100 > 1 else (m // 100 - 1) * 100 + 12)
        cu_ini = apertura
        cu_fin = apertura
        compras = ventas = 0.0
        n = 0
        for o in ops:
            if o["fecha"] <= ini_m:
                cu_ini = o["saldo_cuotas"]
            if o["fecha"] <= fin:
                cu_fin = o["saldo_cuotas"]
            if ini_m < o["fecha"] <= fin:
                n += 1
                if o["importe"] >= 0:
                    compras += o["importe"]
                else:
                    ventas += -o["importe"]
        d_ini, d_fin = ultimo_habil(int(ini_m.strftime("%Y%m"))), ultimo_habil(m)
        v_ini, o_ini = vcp.valor(fondo, d_ini)
        v_fin, o_fin = vcp.valor(fondo, d_fin)
        cu_ini = 0.0 if abs(cu_ini) < 0.01 else cu_ini
        cu_fin = 0.0 if abs(cu_fin) < 0.01 else cu_fin
        filas.append((m, {"cu_ini": cu_ini, "v_ini": v_ini, "compras": compras, "ventas": ventas, "cu_fin": cu_fin,
                          "v_fin": v_fin, "f_fin": d_fin, "o_fin": o_fin, "movs": n}))
    return filas


def avisar_vcp(tabla, nombre, notas):
    for m, d in tabla:
        if d and d["cu_fin"] and d["o_fin"].startswith("VCP del"):
            notas.append(f"{nombre} {etiqueta(m)}: no hay VCP del {d['f_fin']:%d/%m/%y} (ni CAFCI ni operación del banco); se usó el "
                         f"{d['o_fin'][8:16]}. El saldo de ese mes es PROVISORIO hasta tener el resumen siguiente.")
        elif d and d["cu_fin"] and d["o_fin"] == "interpolado":
            notas.append(f"{nombre} {etiqueta(m)}: VCP del {d['f_fin']:%d/%m/%y} interpolado (CAFCI no lo publica en la API).")


def control_soy(cuit, banco, m):
    """Saldo final y rendimiento segun DRIVE - FCI (informacion de SOY), solo para comparar."""
    try:
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        import fci_rendimiento as soy
        f = soy.archivos().get((m, banco))
        d = soy.leer(f, cuit) if f else None
        return (d["fin"], d["rend"]) if d else (None, None)
    except Exception:
        return None, None


def armar(cuit, desde, hasta):
    base_soc = carpeta_sociedad(cuit)
    if not base_soc:
        sys.exit("No encuentro la carpeta de la sociedad en la unidad")
    base = os.path.join(base_soc, "03-Bancos y Conciliaciones")
    notas, secciones, operaciones, controles = [], [], [], []
    meses = rango_meses(desde, hasta)
    d0 = fin_de_mes(desde) - dt.timedelta(days=62)
    vcp = VCP()

    # --- Galicia: primero el extracto de inversiones del banco (posicion + movimientos); si no hay, el
    # extracto de la cuenta corriente con el VCP de CAFCI y las anclas de los rescates totales.
    pos_inv, movs_inv, anios_inv = inversiones_galicia(base)
    # Regla del estudio (03/12/2026): el FCI sale SOLO del extracto de inversiones (Galicia) o del resumen de cuenta
    # custodia (BBVA). El extracto de la cuenta corriente no se usa para armar el cuadro: solo se mira para
    # avisar que hay FCI y falta bajar el resumen de inversiones.
    og, meses_dep = [], set()
    if not (pos_inv or movs_inv):
        vistos = sorted({o["fondo_txt"] for o in ops_galicia(base)[0]})
        if vistos:
            notas.append(f"Galicia: la cuenta corriente tiene operaciones de FCI ({', '.join(vistos)}) pero no hay extractos de "
                         f"inversiones en FCI/GALICIA; Galicia queda SIN DATOS. Bajarlos con inversiones-galicia.")
    for fondo in sorted(set(pos_inv) | {o["fondo"] for o in movs_inv}):
        if not any(m // 100 in anios_inv for m in meses):
            continue
        vcp.cargar([fondo], d0, d0 + dt.timedelta(days=14))      # solo por si falta el extracto del mes anterior
        tabla = tabla_inversiones_galicia(fondo, pos_inv.get(fondo, {}), movs_inv, meses, anios_inv, vcp, notas, controles)
        if not any(d and (d["cu_fin"] or d["movs"] or d["cu_ini"]) for _, d in tabla):
            continue
        sin_anio = sorted({m // 100 for m in meses} - anios_inv)
        if sin_anio:
            notas.append(f"Galicia {fondo}: no hay extractos de inversiones de {', '.join(map(str, sin_anio))}; esos meses quedan sin datos "
                         f"(bajarlos con inversiones-galicia.js).")
        secciones.append(("GALICIA", fondo, tabla))
        saldo = 0.0
        for o in [x for x in movs_inv if x["fondo"] == fondo]:
            operaciones.append(dict(o, saldo_cuotas=None))
    if pos_inv or movs_inv:
        notas.append("Galicia: tenencia y movimientos del 'Extracto de inversiones' de Galicia Office Banking "
                     "(Cuentas > Resúmenes y extractos > Inversiones), bajados con inversiones-galicia.js.")
    for fondo_txt in sorted({o["fondo_txt"] for o in og}):
        ops = [o for o in og if o["fondo_txt"] == fondo_txt]
        fondo = fondo_cafci_galicia(fondo_txt)
        vcp.cargar([fondo], min(d0, ops[0]["fecha"] - dt.timedelta(days=7)), max(ultimo_habil(hasta), ops[-1]["fecha"]) + dt.timedelta(days=7))
        if not vcp.serie[fondo]:
            notas.append(f"Galicia: el fondo '{fondo_txt}' ({len(ops)} operación/es) no se encontró en CAFCI"
                         + (" (el extracto trae el nombre cortado y no se sabe la clase)" if not re.search(r"CLASE \S+$", fondo_txt) else "")
                         + "; no se puede calcular su tenencia.")
            continue
        apertura, ctl = cuotas_galicia(ops, vcp, fondo, notas)
        if apertura is None:
            continue
        faltan = [m for m in meses if m not in meses_dep and fin_de_mes(m) >= ops[0]["fecha"]]
        if faltan:
            notas.append(f"Galicia: no hay extracto depurado de {', '.join(etiqueta(m) for m in faltan)}; esos meses pueden "
                         f"tener movimientos que no se ven.")
        for c in ctl:
            controles.append(("Galicia " + fondo, f"Rescate total {c[0]:%d/%m/%y}", c[1], c[2], c[3], c[4]))
        primera = min(dt.date(desde // 100, desde % 100, 1), ops[0]["fecha"]) if meses_dep and min(meses_dep) <= desde else ops[0]["fecha"]
        tabla = tabla_mensual(ops, apertura, meses, vcp, fondo, primera)
        avisar_vcp(tabla, "Galicia " + fondo, notas)
        secciones.append(("GALICIA", fondo, tabla))
        operaciones += [dict(o, fondo=fondo) for o in ops]

    # --- BBVA: primero el resumen de cuenta custodia (mes calendario completo); si no hay, los resumenes de la
    # cuenta corriente (seccion titulos) completados con la cuenta corriente.
    pos_cus, movs_cus, anios_cus = custodia_bbva(base)
    for fondo in sorted(set(pos_cus) | {o["fondo"] for o in movs_cus}):
        if not any(m // 100 in anios_cus for m in meses):
            continue
        vcp.cargar([fondo], d0, d0 + dt.timedelta(days=14))
        tabla = tabla_inversiones_galicia(fondo, pos_cus.get(fondo, {}), movs_cus, meses, anios_cus, vcp, notas, controles,
                                          banco="BBVA", documento="resumen de cuenta custodia")
        if not any(d and (d["cu_fin"] or d["movs"] or d["cu_ini"]) for _, d in tabla):
            continue
        sin_anio = sorted({m // 100 for m in meses} - anios_cus)
        if sin_anio:
            notas.append(f"BBVA {fondo}: no hay resúmenes de cuenta custodia de {', '.join(map(str, sin_anio))}; esos meses quedan sin datos.")
        secciones.append(("FRANCES", fondo, tabla))
        operaciones += [dict(o, saldo_cuotas=None) for o in movs_cus if o["fondo"] == fondo]
    if pos_cus or movs_cus:
        notas.append("BBVA: tenencia y operaciones del resumen de cuenta custodia de BBVA net cash "
                     "(Inversiones > Cuenta custodia > Resúmenes), bajado con navegador/inversiones-bbva-*.js.")
    # --- Comafi: resumen de cuenta de fondos ("Reporte global" de Comafi Fondos)
    pos_com, movs_com, anios_com, meses_com = fondos_comafi(base, vcp, notas, controles)
    for fondo in sorted(set(pos_com) | {o["fondo"] for o in movs_com}):
        tabla = tabla_inversiones_galicia(fondo, pos_com.get(fondo, {}), movs_com, meses, anios_com, vcp, notas, controles,
                                          banco="Comafi", documento="resumen de fondos")
        tabla = [(m, dict(d, o_fin=f"cuotapartes de las operaciones × valor del día: {pos_com[fondo][m]['fuente']}")
                  if d and m in pos_com.get(fondo, {}) else d) for m, d in tabla]
        if not any(d and (d["cu_fin"] or d["movs"] or d["cu_ini"]) for _, d in tabla):
            continue
        secciones.append(("COMAFI", fondo, tabla))
        operaciones += [dict(o, saldo_cuotas=None) for o in movs_com if o["fondo"] == fondo]
    if movs_com:
        notas.append(f"Comafi: operaciones del 'Reporte global' de Comafi Fondos ({etiqueta(min(meses_com))} a {etiqueta(max(meses_com))}); "
                     "la tenencia de cada fin de mes son las cuotapartes de las operaciones por el valor del último día hábil.")
        quedan = sorted(f for f, p in pos_com.items() if max(meses_com) in p)
        if quedan and max(meses_com) < hasta:
            notas.append(f"Comafi: el reporte llega a {etiqueta(max(meses_com))} con saldo en {', '.join(quedan)}; falta bajar el reporte "
                         f"hasta {etiqueta(hasta)}.")
    elif not meses_com:
        notas.append("Comafi: no hay reportes en FCI/COMAFI. Si la sociedad tuvo fondos en Comafi en el período, falta bajarlos y volver a correr.")
    ob, ten, caja = [], [], []
    if not (pos_cus or movs_cus):
        o_cc, t_cc, _ = ops_bbva(base)
        vistos = sorted({x["fondo_txt"] for x in o_cc} | {x["fondo_txt"] for x in t_cc})
        if vistos:
            notas.append(f"BBVA: los resúmenes de cuenta corriente muestran FCI ({', '.join(vistos)}) pero no hay resúmenes de cuenta "
                         f"custodia en FCI/BBVA; BBVA queda SIN DATOS. Bajarlos con inversiones-bbva.")
    grupos = sorted({(o["fondo_txt"], o["cuenta"]) for o in ob} | {(t["fondo_txt"], t["cuenta"]) for t in ten}, key=str)
    cuentas = {c for _, c in grupos if c}
    if len(cuentas) == 1:                                  # resumenes sin numero de cuenta legible: a la unica cuenta
        unica = next(iter(cuentas))
        for x in ob + ten:
            x["cuenta"] = x["cuenta"] or unica
        grupos = sorted({(f, unica) for f, _ in grupos})
    for fondo_txt, cuenta in grupos:
        ops = [o for o in ob if o["fondo_txt"] == fondo_txt and o["cuenta"] == cuenta]
        tens = [t for t in ten if t["fondo_txt"] == fondo_txt and t["cuenta"] == cuenta]
        fondo = FONDOS_BBVA[fondo_txt]
        nombre = f"BBVA {fondo}" + (f" (cta. {cuenta})" if len(grupos) > 1 and cuenta else "")
        for o in ops:
            vcp.poner(fondo, o["fecha"], o["vcp"], "banco (precio de la operación)")
        if not ops:
            continue
        vcp.cargar([fondo], min(d0, ops[0]["fecha"] - dt.timedelta(days=7)), ultimo_habil(hasta) + dt.timedelta(days=7))
        corte = max(o["fecha"] for o in ops)
        cola = [c for c in caja if c["fecha"] > corte and abs(c["importe_cc"]) >= 1]
        if cola and len(grupos) == 1:
            for c in cola:
                v, origen = vcp.valor(fondo, c["fecha"])
                ops.append({"banco": "FRANCES", "fondo_txt": fondo_txt, "fecha": c["fecha"],
                            "tipo": "SUSCRIPCION" if c["importe_cc"] < 0 else "RESCATE", "importe": -c["importe_cc"],
                            "cuotas": -c["importe_cc"] / v, "vcp": v, "vcp_origen": origen + " (op. de cuenta corriente)",
                            "fuente": c["fuente"] + " (cuenta corriente)", "total": False})
            notas.append(f"{nombre}: las operaciones del resumen llegan al {corte:%d/%m/%y}; del {cola[0]['fecha']:%d/%m} al "
                         f"{cola[-1]['fecha']:%d/%m/%y} se tomaron los débitos/créditos 'OPER.FONDO COMUN DE INVERSI' de la cuenta "
                         f"corriente con el VCP de CAFCI del día. Cuando llegue el resumen siguiente, volver a correr.")
        elif cola:
            notas.append(f"BBVA: hay movimientos de FCI en la cuenta corriente después del {corte:%d/%m/%y} y la sociedad tiene más de "
                         f"un fondo o cuenta; no se pueden asignar sin el resumen siguiente.")
        if len(grupos) == 1:
            # control: por mes, lo que se movio en la cuenta corriente vs las operaciones del fondo
            for m in sorted({int(c["fecha"].strftime("%Y%m")) for c in caja}):
                if fin_de_mes(m) > max(o["fecha"] for o in ops) or fin_de_mes(m) < min(o["fecha"] for o in ops):
                    continue
                cc = -sum(c["importe_cc"] for c in caja if int(c["fecha"].strftime("%Y%m")) == m)
                fo = sum(o["importe"] for o in ops if int(o["fecha"].strftime("%Y%m")) == m)
                controles.append((nombre, f"Cuenta corriente vs operaciones {etiqueta(m)} ($)", cc, fo, cc, round(cc - fo, 2)))
                if abs(cc - fo) > 10:
                    notas.append(f"{nombre} {etiqueta(m)}: la cuenta corriente movió {cc:,.2f} en FCI y las operaciones del resumen "
                                 f"suman {fo:,.2f} (diferencia {cc - fo:,.2f}).")
        ops, apertura, ctl, incompletos = cuotas_bbva(ops, tens, notas, nombre)
        for c in ctl:
            controles.append((nombre, f"Resumen {c[0]}", c[3], c[4], c[3], c[5]))
            if abs(c[5]) > 1:                             # el banco redondea las cuotas a 2 decimales
                notas.append(f"{nombre}: en {c[0]} las operaciones llevan a {c[4]:,.2f} cuotapartes y el resumen informa "
                             f"{c[3]:,.2f}; falta alguna operación.")
        reales = [o for o in ops if not o.get("ajuste")]
        tabla = tabla_mensual(ops, apertura, meses, vcp, fondo, reales[0]["fecha"].replace(day=1))
        tabla = [(m, dict(d, incompleto=m in incompletos) if d else d) for m, d in tabla]
        avisar_vcp(tabla, nombre, notas)
        secciones.append(("FRANCES", fondo + (f" cta. {cuenta}" if len(grupos) > 1 and cuenta else ""), tabla))
        operaciones += [dict(o, fondo=fondo) for o in ops]

    if not secciones:
        notas.append("No hay extractos de inversiones de Galicia, resúmenes de cuenta custodia de BBVA ni reportes de Comafi Fondos con FCI para el período.")
    interp = sorted({(f, d) for f, s in vcp.serie.items() for d, (v, o) in s.items() if o != "CAFCI"} )
    return base_soc, secciones, operaciones, controles, notas, vcp


# ----------------------------------------------------------------------------------------------- Excel
BANCO_NOM = {"GALICIA": "GALICIA", "FRANCES": "BBVA (FRANCÉS)", "COMAFI": "COMAFI"}
CAB = ["Mes", "Saldo inicial", "Compra de cuotapartes", "Venta / Rescates", "Rendimiento mensual", "Saldo final",
       "% rend. s/ saldo inicial + compras", "Cuotapartes al cierre", "VCP al cierre", "Fecha VCP", "Origen VCP",
       "Saldo final SOY (control)", "Rendimiento SOY (control)", "Dif. rendimiento vs SOY"]


def cabecera(ws, fila, textos):
    for j, t in enumerate(textos, 1):
        c = ws.cell(fila, j, t)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def escribir(cuit, desde, hasta, salida=None, con_soy=True):
    base_soc, secciones, operaciones, controles, notas, vcp = armar(cuit, desde, hasta)
    nombre = re.sub(r"^\d+ - ", "", os.path.basename(base_soc)).rsplit(" - ", 1)[0]
    if not salida:
        salida = os.path.join(base_soc, "03-Bancos y Conciliaciones", "FCI",
                              f"{desde}-{hasta} - Cuadro FCI banco - {nombre.upper()}.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Cuadro FCI"
    neg = Font(bold=True)
    ws["A1"] = f"{nombre.upper()} - CUIT {cuit}"
    ws["A1"].font = neg
    ws["A2"] = f"Fondos Comunes de Inversión - {etiqueta(desde)} a {etiqueta(hasta)} (en $). Fuente: extractos y resúmenes del banco + VCP CAFCI."
    ws["A2"].font = neg
    ws["A3"] = ("Saldo = cuotapartes × VCP del último día hábil del mes. Rendimiento = Saldo final - Saldo inicial - Compras + Ventas. "
                "Las columnas SOY (DRIVE - FCI, información del cliente) son solo control.")
    fila = 5
    refs = {}
    amarillo = PatternFill("solid", fgColor="FFF2CC")
    for banco, fondo, filas in secciones:
        ws.cell(fila, 1, f"{BANCO_NOM[banco]} - {fondo}").font = neg
        fila += 1
        cabecera(ws, fila, CAB)
        fila += 1
        r0 = fila
        previa = False
        for m, d in filas:
            ws.cell(fila, 1, etiqueta(m) + (" (*)" if d and d.get("incompleto") else ""))
            if d is None:
                ws.cell(fila, 2, "sin datos del banco")
                previa = False
                fila += 1
                continue
            ws.cell(fila, 2, f"=F{fila-1}" if previa else round(d["cu_ini"] * d["v_ini"], 2))
            ws.cell(fila, 3, round(d["compras"], 2))
            ws.cell(fila, 4, round(d["ventas"], 2))
            ws.cell(fila, 5, f"=F{fila}-B{fila}-C{fila}+D{fila}")
            ws.cell(fila, 6, f"=ROUND(H{fila}*I{fila},2)")
            ws.cell(fila, 7, f'=IF(B{fila}+C{fila}<>0,E{fila}/(B{fila}+C{fila}),"")')
            ws.cell(fila, 8, round(d["cu_fin"], 4))
            ws.cell(fila, 9, round(d["v_fin"], 6))
            ws.cell(fila, 10, d["f_fin"])
            ws.cell(fila, 11, d["o_fin"])
            if d["o_fin"] != "CAFCI":
                ws.cell(fila, 9).fill = amarillo
            if con_soy:
                s_fin, s_rend = control_soy(cuit, banco, m)
                if s_fin is not None:
                    ws.cell(fila, 12, round(s_fin, 2))
                    ws.cell(fila, 13, round(s_rend, 2))
                    ws.cell(fila, 14, f"=ROUND(E{fila}-M{fila},0)")
            for j in (2, 3, 4, 5, 6, 12, 13, 14):
                ws.cell(fila, j).number_format = NUM
            ws.cell(fila, 7).number_format = "0.00%"
            ws.cell(fila, 8).number_format = "#,##0.0000"
            ws.cell(fila, 9).number_format = "0.000000"
            ws.cell(fila, 10).number_format = "dd/mm/yyyy"
            if d.get("incompleto"):
                for j in range(1, 12):
                    ws.cell(fila, j).fill = PatternFill("solid", fgColor="FCE4D6")
            previa = True
            fila += 1
        r1 = fila - 1
        ws.cell(fila, 1, "TOTAL").font = neg
        con_dato = [r0 + k for k, (_, d) in enumerate(filas) if d]
        if con_dato:
            ws.cell(fila, 2, f"=B{con_dato[0]}")
            ws.cell(fila, 6, f"=F{con_dato[-1]}")
        for j, col in ((3, "C"), (4, "D"), (5, "E"), (13, "M"), (14, "N")):
            ws.cell(fila, j, f"=SUM({col}{r0}:{col}{r1})")
        for j in (2, 3, 4, 5, 6, 13, 14):
            ws.cell(fila, j).number_format = NUM
            ws.cell(fila, j).font = neg
        refs[(banco, fondo)] = {m: r0 + k for k, (m, d) in enumerate(filas) if d}
        fila += 2

    if refs:
        ws.cell(fila, 1, f"TOTAL FCI {nombre.upper()}").font = neg
        fila += 1
        cabecera(ws, fila, CAB[:7])
        fila += 1
        t0 = fila
        for m in rango_meses(desde, hasta):
            pres = [r[m] for r in refs.values() if m in r]
            if not pres:
                continue
            ws.cell(fila, 1, etiqueta(m))
            for j, col in ((2, "B"), (3, "C"), (4, "D"), (5, "E"), (6, "F")):
                ws.cell(fila, j, "=" + "+".join(f"{col}{r}" for r in pres))
                ws.cell(fila, j).number_format = NUM
            ws.cell(fila, 7, f'=IF(B{fila}+C{fila}<>0,E{fila}/(B{fila}+C{fila}),"")')
            ws.cell(fila, 7).number_format = "0.00%"
            fila += 1
        ws.cell(fila, 1, "TOTAL").font = neg
        ws.cell(fila, 2, f"=B{t0}")
        for j, col in ((3, "C"), (4, "D"), (5, "E")):
            ws.cell(fila, j, f"=SUM({col}{t0}:{col}{fila-1})")
        ws.cell(fila, 6, f"=F{fila-1}")
        for j in range(2, 7):
            ws.cell(fila, j).number_format = NUM
            ws.cell(fila, j).font = neg
        fila += 2

    ws.cell(fila, 1, "NOTAS").font = neg
    n_interp = sum(1 for s in vcp.serie.values() for v, o in s.values() if o == "interpolado")
    base_notas = [
        "Galicia: movimientos de los extractos depurados de la cuenta corriente; cuotapartes = importe / VCP del día (CAFCI), "
        "con la tenencia anclada en 0 en cada rescate total (importe con centavos).",
        "BBVA: cuotapartes, precio e importe de 'OPERACIONES REALIZADAS' de cada resumen; la tenencia parte del saldo anterior "
        "del primer resumen y se controla contra la sección Inversiones de cada resumen (hoja Controles).",
        "VCP en amarillo: no viene de CAFCI ese día (deducido de las operaciones del banco o interpolado). Ver hoja VCP.",
        "(*) Mes INCOMPLETO (fila naranja): falta un resumen del banco o no se pudo leer; el saldo se ajustó al del resumen siguiente "
        "y el rendimiento de ese mes no es confiable.",
    ]
    for n in base_notas + notas:
        fila += 1
        ws.cell(fila, 1, n)
    ws.column_dimensions["A"].width = 12
    for col, w in zip("BCDEFGHIJKLMN", (18, 18, 18, 16, 18, 12, 16, 12, 11, 22, 18, 16, 14)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "B5"

    # hoja Cuotapartes (pedido de la reunion del 03/12/2026): la misma informacion del Cuadro FCI en cantidades,
    # y la composicion de las cuotapartes al cierre con su valor de compra (PEPS), para el ajuste por inflacion
    # impositivo. Es solo informativa: el Balance no la lee.
    escribir_cuotapartes(wb, secciones, operaciones, refs, desde, hasta, nombre)

    # hoja Operaciones
    wo = wb.create_sheet("Operaciones")
    cab_o = ["Banco", "Fondo", "Fecha", "Tipo", "Importe $", "VCP", "Origen VCP", "Cuotapartes", "Saldo cuotapartes",
             "Rescate total", "Fuente (archivo del banco)"]
    cabecera(wo, 1, cab_o)
    for i, o in enumerate(sorted(operaciones, key=lambda o: (o["banco"], o["fondo"], o["fecha"])), 2):
        vals = [BANCO_NOM[o["banco"]], o["fondo"], o["fecha"], o["tipo"], round(o["importe"], 2), round(o["vcp"], 6),
                o["vcp_origen"], round(o["cuotas"], 4), round(o.get("saldo_cuotas") or 0, 4), "SÍ" if o["total"] else "", o["fuente"]]
        for j, v in enumerate(vals, 1):
            wo.cell(i, j, v)
        wo.cell(i, 3).number_format = "dd/mm/yyyy"
        wo.cell(i, 5).number_format = NUM
        wo.cell(i, 8).number_format = wo.cell(i, 9).number_format = "#,##0.0000"
    for col, w in zip("ABCDEFGHIJK", (16, 26, 11, 13, 16, 12, 28, 14, 16, 9, 44)):
        wo.column_dimensions[col].width = w
    wo.freeze_panes = "A2"
    wo.auto_filter.ref = f"A1:K{max(2, len(operaciones) + 1)}"

    # hoja Controles
    wc = wb.create_sheet("Controles")
    cabecera(wc, 1, ["Fondo", "Control", "Importe / saldo informado", "Cuotapartes según cadena", "Cuotapartes informadas", "Diferencia (cuotapartes)"])
    for i, c in enumerate(controles, 2):
        for j, v in enumerate(c, 1):
            wc.cell(i, j, round(v, 4) if isinstance(v, float) else v)
        for j in (3, 4, 5, 6):
            wc.cell(i, j).number_format = "#,##0.0000"
    wc.cell(len(controles) + 3, 1, "Galicia: en cada rescate total, las cuotapartes que venían de la cadena tienen que ser las que se rescatan. "
                                   "BBVA: el saldo de cada resumen tiene que salir de las operaciones.")
    for col, w in zip("ABCDEF", (30, 34, 22, 22, 22, 22)):
        wc.column_dimensions[col].width = w

    # hoja VCP
    wv = wb.create_sheet("VCP")
    cabecera(wv, 1, ["Fondo", "Fecha", "VCP", "Origen"])
    i = 2
    for f, s in vcp.serie.items():
        for d in sorted(s):
            if fin_de_mes(desde) - dt.timedelta(days=40) <= d <= fin_de_mes(hasta):
                wv.cell(i, 1, f)
                wv.cell(i, 2, d).number_format = "dd/mm/yyyy"
                wv.cell(i, 3, round(s[d][0], 6))
                wv.cell(i, 4, s[d][1])
                i += 1
    for col, w in zip("ABCD", (28, 12, 14, 32)):
        wv.column_dimensions[col].width = w

    os.makedirs(os.path.dirname(salida), exist_ok=True)
    wb.save(salida)
    return salida, secciones, controles, notas


def lotes_peps(ops, tabla):
    """Composicion de las cuotapartes al cierre del ultimo mes con dato, por PEPS (primero entrado, primero salido).
    Cada suscripcion abre un lote con su VCP de compra; cada rescate consume los lotes mas viejos. Al cierre de cada
    mes el total se ajusta a la tenencia que informa el banco (diferencias de redondeo o meses sin resumen)."""
    con_dato = [(m, d) for m, d in tabla if d]
    if not con_dato:
        return [], None
    m0, d0 = con_dato[0]
    lotes = []                                    # [fecha, cuotas, vcp, origen]
    if d0["cu_ini"] > 0.0001:
        lotes.append([fin_de_mes(m0 - 1 if m0 % 100 > 1 else (m0 // 100 - 1) * 100 + 12), d0["cu_ini"], d0["v_ini"],
                      "tenencia al inicio del período (costo anterior no informado: VCP de ese día)"])
    ops = sorted(ops, key=lambda o: o["fecha"])
    k = 0

    def consumir(c):
        while c > 0.00001 and lotes:
            if lotes[0][1] <= c + 0.00001:
                c -= lotes[0][1]
                lotes.pop(0)
            else:
                lotes[0][1] -= c
                c = 0
    for m, d in con_dato:
        fin = fin_de_mes(m)
        while k < len(ops) and ops[k]["fecha"] <= fin:
            o = ops[k]
            k += 1
            if o["fecha"] <= fin_de_mes(m0 - 1 if m0 % 100 > 1 else (m0 // 100 - 1) * 100 + 12):
                continue                          # ya incluida en la tenencia inicial
            if o["cuotas"] > 0:
                lotes.append([o["fecha"], o["cuotas"], o["vcp"], "suscripción"])
            else:
                consumir(-o["cuotas"])
        tot = sum(l[1] for l in lotes)
        dif = d["cu_fin"] - tot
        if dif < -0.005:
            consumir(-dif)
        elif dif > 0.005:
            lotes.append([fin, dif, d["v_fin"], "ajuste a la tenencia del banco (VCP del cierre del mes)"])
        if d["cu_fin"] < 0.005:
            lotes = []
    return [l for l in lotes if l[1] > 0.00005], con_dato[-1]


def escribir_cuotapartes(wb, secciones, operaciones, refs, desde, hasta, nombre):
    wq = wb.create_sheet("Cuotapartes", 1)
    neg = Font(bold=True)
    wq["A1"] = f"{nombre.upper()} - Cuotapartes de FCI - {etiqueta(desde)} a {etiqueta(hasta)}"
    wq["A1"].font = neg
    wq["A2"] = ("Misma información del Cuadro FCI en cantidad de cuotapartes, y la composición de las cuotapartes al cierre "
                "valuadas a su valor de compra (PEPS) para el ajuste por inflación impositivo. Informativo: no va al Balance.")
    fila = 4
    CQ = "#,##0.0000"
    for banco, fondo, filas in secciones:
        ops = [o for o in operaciones if o["banco"] == banco and fondo.startswith(o["fondo"])]
        rc = refs.get((banco, fondo), {})
        wq.cell(fila, 1, f"{BANCO_NOM[banco]} - {fondo}: movimiento de cuotapartes").font = neg
        fila += 1
        cabecera(wq, fila, ["Mes", "Cuotapartes al inicio", "Cuotapartes suscriptas", "Cuotapartes rescatadas",
                            "Ajuste a la tenencia del banco", "Cuotapartes al cierre", "Control vs Cuadro FCI"])
        fila += 1
        r0, previa = fila, False
        for m, d in filas:
            wq.cell(fila, 1, etiqueta(m))
            if d is None:
                wq.cell(fila, 2, "sin datos del banco")
                previa = False
                fila += 1
                continue
            ini_m = fin_de_mes(m - 1 if m % 100 > 1 else (m // 100 - 1) * 100 + 12)
            del_mes = [o for o in ops if ini_m < o["fecha"] <= fin_de_mes(m)]
            susc = sum(o["cuotas"] for o in del_mes if o["cuotas"] > 0)
            resc = -sum(o["cuotas"] for o in del_mes if o["cuotas"] < 0)
            wq.cell(fila, 2, f"=F{fila-1}" if previa else round(d["cu_ini"], 4))
            wq.cell(fila, 3, round(susc, 4))
            wq.cell(fila, 4, round(resc, 4))
            aj = round(d["cu_fin"] - d["cu_ini"] - susc + resc, 4)
            wq.cell(fila, 5, aj if abs(aj) >= 0.0001 else 0)
            if abs(aj) >= 0.01:
                wq.cell(fila, 5).fill = PatternFill("solid", fgColor="FFF2CC")
            wq.cell(fila, 6, f"=B{fila}+C{fila}-D{fila}+E{fila}")
            if m in rc:
                wq.cell(fila, 7, f"=ROUND(F{fila}-'Cuadro FCI'!H{rc[m]},4)")
            for j in range(2, 8):
                wq.cell(fila, j).number_format = CQ
            previa = True
            fila += 1
        wq.cell(fila, 1, "TOTAL").font = neg
        for j, col in ((3, "C"), (4, "D"), (5, "E")):
            wq.cell(fila, j, f"=SUM({col}{r0}:{col}{fila-1})").number_format = CQ
            wq.cell(fila, j).font = neg
        fila += 2

        lotes, ult = lotes_peps(ops, filas)
        if not ult:
            continue
        m, d = ult
        wq.cell(fila, 1, f"{BANCO_NOM[banco]} - {fondo}: composición de las cuotapartes al {d['f_fin']:%d/%m/%Y} (PEPS)").font = neg
        fila += 1
        if not lotes:
            wq.cell(fila, 1, "Sin cuotapartes al cierre.")
            fila += 2
            continue
        cabecera(wq, fila, ["Fecha de compra", "Cuotapartes", "VCP de compra", "Costo de origen ($)", "VCP al cierre",
                            "Valor al cierre ($)", "Diferencia ($)", "Origen"])
        fila += 1
        l0 = fila
        for f_, cu, v, origen in lotes:
            wq.cell(fila, 1, f_).number_format = "dd/mm/yyyy"
            wq.cell(fila, 2, round(cu, 4)).number_format = CQ
            wq.cell(fila, 3, round(v, 6)).number_format = "0.000000"
            wq.cell(fila, 4, f"=ROUND(B{fila}*C{fila},2)").number_format = NUM
            wq.cell(fila, 5, round(d["v_fin"], 6)).number_format = "0.000000"
            wq.cell(fila, 6, f"=ROUND(B{fila}*E{fila},2)").number_format = NUM
            wq.cell(fila, 7, f"=F{fila}-D{fila}").number_format = NUM
            wq.cell(fila, 8, origen)
            fila += 1
        wq.cell(fila, 1, "TOTAL").font = neg
        for j, col, fmt in ((2, "B", CQ), (4, "D", NUM), (6, "F", NUM), (7, "G", NUM)):
            c = wq.cell(fila, j, f"=SUM({col}{l0}:{col}{fila-1})")
            c.number_format, c.font = fmt, neg
        if m in rc:
            wq.cell(fila + 1, 1, "Control: cuotapartes y valor al cierre vs Cuadro FCI")
            wq.cell(fila + 1, 2, f"=ROUND(B{fila}-'Cuadro FCI'!H{rc[m]},4)").number_format = CQ
            wq.cell(fila + 1, 6, f"=ROUND(F{fila}-'Cuadro FCI'!F{rc[m]},2)").number_format = NUM
        fila += 3
    wq.cell(fila, 1, "PEPS: cada rescate consume las cuotapartes compradas primero; las que quedan al cierre son las de las "
                     "últimas suscripciones, cada una con el VCP del día en que se compró.")
    wq.cell(fila + 1, 1, "Ajuste a la tenencia del banco (amarillo): diferencia entre los movimientos y la tenencia que informa el "
                         "resumen (redondeos o meses sin resumen).")
    wq.column_dimensions["A"].width = 16
    for col, w in zip("BCDEFGH", (18, 16, 18, 18, 18, 16, 60)):
        wq.column_dimensions[col].width = w
    wq.freeze_panes = "A4"


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--cuit", required=True)
    ap.add_argument("--desde", type=int, required=True, help="AAAAMM")
    ap.add_argument("--hasta", type=int, required=True, help="AAAAMM")
    ap.add_argument("--salida", help="ruta del .xlsx (por defecto 03-Bancos y Conciliaciones/FCI de la sociedad)")
    ap.add_argument("--sin-soy", action="store_true", help="no agregar las columnas de control de DRIVE - FCI")
    a = ap.parse_args()
    salida, secciones, controles, notas = escribir(a.cuit, a.desde, a.hasta, a.salida, not a.sin_soy)
    print("Generado:", salida)
    for c in controles:
        print("control", c[0], c[1], f"dif {c[5]:,.4f}")
    for n in notas:
        print("nota:", n)


if __name__ == "__main__":
    main()
