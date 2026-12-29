"""Boletas de tasas municipales en PDF: Seguridad e Higiene, Publicidad y Propaganda y Marquesinas.
Municipios: Quilmes (ARQui), Avellaneda, Florencio Varela, Berazategui, Almirante Brown y CABA (AGIP, anuncios).
El mes sale del PERÍODO que imprime la boleta, no de la carpeta donde quedó guardada. leer() devuelve una lista de
renglones: tipo (seh/pub/marq), periodo AAAAMM, concepto, importe (con recargo), recargo, recibo, cuenta, vto."""
import re
import unicodedata

NOMBRES = {"seh": "Seguridad e Higiene", "pub": "PyP", "marq": "Marquesina"}
_MES = {m: i + 1 for i, m in enumerate("ENERO FEBRERO MARZO ABRIL MAYO JUNIO JULIO AGOSTO SEPTIEMBRE OCTUBRE NOVIEMBRE DICIEMBRE".split())}
_D = r"\d[\d.,]*[.,]\d{2}"          # importe con centavos
_N = r"(?:\d[\d.,]*|\.\d+)"         # cualquier importe de ARQui (56786 | 301830.91 | .01)


def _norm(t):
    t = "".join(c for c in unicodedata.normalize("NFD", t or "") if unicodedata.category(c) != "Mn").upper()
    t = re.sub(r"(?<=[.,]\d\d)(?=20\d\d\.\d\d\.M)", " ", t)      # importe pegado al periodo
    t = re.sub(r"(?<=\d)(?=RECIBO|MUNICIPALIDAD|TOTALES)", " ", t)
    return re.sub(r"[ \t]+", " ", t)


def num(s):
    """1.317.029,21 | 358616.91 | 55,580.00 | 23388,00 | 56786 -> float"""
    s = s.strip().rstrip(".,")
    m = re.match(r"^([\d.,]*?)[.,](\d{1,2})$", s)
    return float((re.sub(r"[.,]", "", m[1]) or "0") + "." + m[2]) if m else float(re.sub(r"[.,]", "", s) or 0)


def _p(a, m):
    return f"{int(a):04d}{int(m):02d}" if 1 <= int(m) <= 12 else None


def _ant(a, m):
    """Mes anterior (municipios que numeran la cuota por el mes en que vence)."""
    a, m = int(a), int(m)
    return _p(a - 1, 12) if m == 1 else _p(a, m - 1)


def _uno(rx, t):
    m = re.search(rx, t)
    return m[1] if m else ""


def _vto(t, rx=""):
    m = re.search(rx + r"(\d\d)/(\d\d)/(20\d\d)", t) if rx else None
    if m:
        return m[3] + m[2] + m[1]
    fs = [f[2] + f[1] + f[0] for f in re.findall(r"\b(\d\d)/(\d\d)/(20\d\d)", t)]
    return max(fs) if fs else ""


def _barras(t):
    return re.findall(r"(?<!\d)\d{36,60}(?!\d)", t)


def _en_barras(t, v):
    """El código de barras de todas las boletas trae el total en centavos, rodeado de ceros."""
    n = str(round(v * 100))
    return any((n if len(n) >= 9 else "0" + n) in b for b in _barras(t))


def _r(tipo, per, imp, recibo="", cuenta="", vto="", concepto="", recargo=0.0):
    return dict(tipo=tipo, periodo=per, concepto=concepto, importe=round(imp, 2), recargo=round(recargo, 2),
                recibo=re.sub(r"\D", "", recibo), cuenta=re.sub(r"[ /]", lambda m: "-" if m[0] == "/" else "", cuenta), vto=vto)


def _quilmes(t):
    """Recibo de ARQui (TASA: 001 / 003 / 011), un renglón por período y concepto; y 'Derechos de Publicidad y Propaganda'."""
    rec, cta, vto = _uno(r"(?<!\d)(1999\d{8})(?!\d)", t), _uno(r"(?<!\d)(\d{9}[-/]\d)(?!\d)", t), _vto(t)
    if "DERECHOS DE PUBLICIDAD" in t and not re.search(r"\b20\d\d\.\d\d\.M", t):
        imp = re.search(r"IMPORTE:?\s*(\d[\d.]*,\d{2})", t) or re.search(r"(\d[\d.]*,\d{2})\s*IMPORTE\b(?!:)", t) \
            or re.search(r"\d\d/\d\d/20\d\d (\d[\d.]*,\d{2})", t)
        mes = re.search(r"\b(\d{1,2})\s*\n?\s*MES\b", t)
        if not (imp and vto):
            return []
        m = int(mes[1]) if mes and 1 <= int(mes[1]) <= 12 else int(vto[4:6])
        return [_r("pub", _p(int(vto[:4]) - (1 if m == 12 and vto[4:6] == "01" else 0), m), num(imp[1]), rec, cta, vto)]
    tipo = ("seh" if re.search(r"\b001\s+SEGURIDAD", t) else "pub" if re.search(r"\b003\s+PUBLICIDAD", t)
            else "marq" if re.search(r"\b011\s+MARQUESINA", t) else None)
    per = sorted(set(re.findall(r"\b(20\d\d)\.(\d\d)\.M\b", t)))
    if not tipo or not per:
        return []
    ren = {}
    if re.search(rf"20\d\d\.\d\d\.M\.[\d.]+\s+{_N}\s+{_N}\s+{_N}", t) and "PERIODO DEUDA" in re.sub(r"\s+", " ", t):
        hall = re.findall(rf"\b(20\d\d)\.(\d\d)\.M\.([\d.]+)\s+({_N})\s+({_N})\s+({_N})", t)
    else:
        hall = [(a, m, c, d, r, x) for d, r, x, a, m, c in
                re.findall(rf"({_D})\s+({_D})\s+({_D})\s+(20\d\d)\.(\d\d)\.M\.([\d.]+)", t)]
    if not hall or len({h[:2] for h in hall}) < len(per):
        ps = re.findall(r"^ ?(20\d\d)\.(\d\d)\.M\.([\d.]+)$", t.split("TOTALES")[0], re.M)
        ds = re.findall(rf"^ ?({_D}) ?$", t.split("TOTALES")[0], re.M)
        if len(ps) == len(per) and len(ds) == 3 * len(ps):
            k = len(ps)
            hall = [(*ps[j], ds[j], ds[k + j], ds[2 * k + j]) for j in range(k)]
    for a, m, c, d, r, x in hall:
        if abs(num(d) + num(r) - num(x)) < 0.02:
            ren[(a, m, c)] = (num(x), num(r))
    tot = [num(x) for x in re.findall(r"(\d[\d.,]*[.,]\d{1,2})\s*TOTALES A PAGAR", t)]
    tot += [num(x) for x in re.findall(r"(?<!CUENTA )TOTALES\s+(\d[\d,.]*[.,]\d{2})\b", t)]
    total = tot[0] if tot else None
    if total and not _en_barras(t, total):
        total = next((v for v in tot if _en_barras(t, v)), None if _barras(t) else total)
    if ren and (total is None or len(per) > 1 or abs(sum(v for v, _ in ren.values()) - total) < 1):
        return [_r(tipo, _p(a, m), v, rec, cta, vto, c, rr) for (a, m, c), (v, rr) in ren.items() if v >= 1]
    if len(per) > 1:
        return []
    if total is None:
        # escaneada: los importes quedan sueltos; vale el que se repite o el que está en el código de barras
        ns = [num(x) for x in re.findall(r"(?<![\d./-])(\d[\d.,]*[.,]\d{2})(?![\d/-])", t)]
        total = next((v for v in sorted(set(ns), reverse=True) if v > 0 and _en_barras(t, v)), None) \
            or next((v for v in sorted(set(ns), reverse=True) if v > 0 and ns.count(v) >= 2), None)
    return [_r(tipo, _p(*per[0]), total, rec, cta, vto)] if total else []


def _avellaneda(t):
    tipo = "seh" if "SEGURIDAD E HIGIENE" in t or "INSP. SEGURIDAD" in t else "pub" if "PUBLICIDAD" in t else None
    per = list(dict.fromkeys(re.findall(r"DDJJ (MENSUAL|TRIMESTRAL) (20\d\d)\s*-\s*(\d{1,2})", t)))
    if tipo == "seh" and not per and _vto(t, r"VENCIMIENTO DEL RECIBO "):     # escaneo con el renglón del período ilegible
        v, x = _vto(t, r"VENCIMIENTO DEL RECIBO "), re.search(r"TOTAL A PAGAR: ?\$ ?(\d[\d.]*,\d{2})", t)
        per = [("MENSUAL", _ant(v[:4], v[4:6])[:4], _ant(v[:4], v[4:6])[4:])] if x else []
    if not tipo or not per:
        return []
    rec = _uno(r"RECIBO[^\d]{0,90}(\d{8})\b", t)
    cta, vto = _uno(r"\b([CW] ?- ?\d+)\b", t), _vto(t, r"VENCIMIENTO DEL RECIBO[^\d]{0,60}(?:\d{8}\s+)?") or _vto(t)
    out = []
    for frec, a, n, d, i, mu, v in re.findall(
            r"DDJJ (MENSUAL|TRIMESTRAL) (20\d\d)\s*-\s*(\d{1,2})[^\0]{0,170}?(\d[\d.]*,\d\d) (\d[\d.]*,\d\d) (\d[\d.]*,\d\d) (\d[\d.]*,\d\d)", t):
        out.append(_r(tipo, _p(a, int(n) * 3 if frec == "TRIMESTRAL" else n), num(v), rec, cta, vto, "", num(i) + num(mu)))
    imp = re.search(r"TOTAL A PAGAR:? ?\$? ?(\d[\d.]*,\d{2})", t)
    if len(per) == 1 and imp and (not out or abs(out[0]["importe"] - num(imp[1])) > 1):
        frec, a, n = per[0]
        out = [_r(tipo, _p(a, int(n) * 3 if frec == "TRIMESTRAL" else n), num(imp[1]), rec, cta, vto)]
    return out


def _avellaneda_pyp_cuota(t):
    """PyP trimestral con el detalle de los carteles ('20261W - cuenta')."""
    c = re.search(r"\b(20\d\d)([1-4]) ?W ?- ?\d{6}", t)
    cta = _uno(r"\b[1-4] ?W ?- ?(\d{6,7}) 20\d\d", t)
    v = re.search(r"\n(\d[\d.]*,\d\d)\n(\d\d)/(\d\d)/(20\d\d)", t)
    return [_r("pub", _p(c[1], int(c[2]) * 3), num(v[1]), "", "W-" + cta, v[4] + v[3] + v[2])] if c and v else []


def _varela(t):
    """Una boleta con todos los conceptos (Seguridad e Higiene, publicidad, espacio público y a veces otro cargo chico).
    La cuota lleva el número del mes en que vence, o sea lo devengado el mes anterior."""
    rec, cta, vto = _uno(r"LIQ\. ?([\d -]+\d)", t), _uno(r"CUENTA ?(\d+)", t), _vto(t, r"VENCIMIENTO ?")
    cab = t.split("TALON MUNICIPALIDAD")[0]
    ren = re.findall(r"\b(20\d\d) ?- ?(TASA[^$]{0,120}?)\b(20\d\d) (\d{4}) \$ ?[\d.,]+ \$ ?(-?[\d.,]+) \$ ?([\d.,]+)", cab)
    unico = len({x[0] for x in ren}) == len(ren)      # una sola cuota: si el escaneo leyó mal un número, manda el vencimiento
    out = []
    for cod, nom, a, c, acc, v in ren:
        if unico and vto and any(x[3] == f"{int(vto[4:6]):04d}" for x in ren):
            a, c = vto[:4], vto[4:6]
        if not 1 <= int(c) <= 12:
            continue
        tipo = "seh" if cod == "2004" or "SEGURIDAD" in nom else "pub" if cod == "2005" or "PUBLICIDAD" in nom else "marq"
        out.append(_r(tipo, _ant(a, c), num(v), rec, cta, vto, cod, num(acc) if "-" not in acc else 0.0))
    tot = re.search(r"IMPORTE A PAGAR \$ ?([\d.,]+\d)", cab)
    falta = num(tot[1]) - sum(x["importe"] for x in out) if tot and out else 0
    if falta > 1 and len({x["periodo"] for x in out}) == 1:    # renglón que el escaneo no leyó: va por diferencia con el total
        out.append(_r("marq" if any(x["tipo"] == "pub" for x in out) else "pub", out[0]["periodo"], falta, rec, cta, vto, "2010" if any(x["tipo"] == "pub" for x in out) else "2005"))
    return out


def _berazategui(t):
    rec, cta, vto = _uno(r"RECIBO:? ?(\d{8,})", t), _uno(r"(?:HABILITACION|CUENTA):? *(\d+)", t), _vto(t, r"VTO:? ?")
    pub = "PUBLICIDAD" in t
    f = re.findall(r"\b(20\d\d) (\d{1,2}) \$ ?([\d.,]+) \$ ?([\d.,]+) \$ ?([\d.,]+) \$ ?([\d.,]+)", t)
    if f:
        return [_r("pub" if pub else "seh", _p(a, int(c) * 3 if pub else c), num(v), rec, cta, vto, "", num(i) + num(m)) for a, c, o, i, m, v in dict.fromkeys(f)]
    per, tot = re.search(r"(?:PERIODO:|HIGIENE) ?(\d{1,2}) ?/ ?(20\d\d)", t), re.search(r"\bTOTAL(?: A PAGAR)? \$ ?(\d[\d.]*,\d\d)", t)
    if not (per and tot):
        return []
    return [_r("pub" if pub else "seh", _p(per[2], int(per[1]) * 3 if pub else per[1]), num(tot[1]), rec, cta, vto)]


def _brown(t):
    per, tot = re.search(r"VENCIMIENTO (\d{1,2})/(20\d\d)", t), re.search(r"IMPORTE NETO \$ ?(\d[\d.]*,\d\d)", t)
    if not (per and tot):
        return []
    return [_r("seh", _ant(per[2], per[1]), num(tot[1]), _uno(r"COMPROB\.: ?(\d+ ?/ ?\d+)", t), _uno(r"COMERCIO: ?(\d+)", t), _vto(t))]


def _agip(t):
    """Anuncio de CABA: tributo anual en cuotas; va el importe del primer vencimiento en el mes de la cuota. Un PDF puede traer
    dos boletas (cuota vencida reliquidada con recargo + cuota del trimestre): salen dos renglones, el primero con reliquidada=True."""
    c = re.findall(r"CUOTA 0?(\d) ?- ?([A-Z]+) ?- ?ANO (20\d\d)", t)
    v = re.findall(r"MONTO DE LA CUOTA \$ ?(\d[\d.]*,\d\d)", t)
    # cuenta del anuncio, sin dígito verificador; la boleta de una cuota reliquidada no la imprime completa: sale del código de barras
    cta = _uno(r"(?<!\d)(003-\d{9})-\d", t)
    if not cta:
        cta = _uno(r"(?<!\d)\d\d100300(\d{9})20\d{6}\d{20,}", t)
        cta = "003-" + cta if cta else ""
    out = [_r("pub", _p(a, _MES[m]), num(x), "", cta, _vto(t)) for (_, m, a), x in dict.fromkeys(zip(c, v)) if m in _MES]
    for a, n, x in dict.fromkeys(re.findall(r"\b(20\d\d) - 00([1-4]) \$ ?(\d[\d.,]*)", t)):     # cuotas vencidas, con intereses
        out.append(dict(_r("pub", _p(a, int(n) * 3), num(x), "", cta, _vto(t)), reliquidada=True))
    # formato 2026 ("1°VTO. … Año … Cuota: 02"): el texto del PDF sale desordenado, así que cuenta, vencimiento, importe en centavos,
    # año y cuota se leen del código de barras; el importe tiene que estar impreso en la boleta
    imp = {num(x) for x in re.findall(r"\$ ?(\d[\d.,]*[.,]\d\d)(?!\d)", t)}
    bar = [b for b in dict.fromkeys(re.findall(r"(?<!\d)\d21003\d{11}(20\d{6})(\d{10})(20\d\d)00([1-4])\d{12}(?!\d)", t)) if int(b[1]) / 100 in imp]
    for f, x, a, n in bar:
        out.append(_r("pub", _p(a, int(n) * 3), int(x) / 100, "", cta, f))
    if not bar:      # escaneada, con el código de barras ilegible: los rótulos, si salieron en orden
        v = re.search(r"1.VTO\. (\d\d)/(\d\d)/(20\d\d) \$ ?(\d[\d.,]*[.,]\d\d)\b(?=[^\0]{0,120}2.VTO)", t)
        q = re.search(r"ANO: ?(20\d\d) CUOTA: ?0?([1-4])\b", t)
        if v and q:
            out.append(_r("pub", _p(q[1], int(q[2]) * 3), num(v[4]), "", cta, v[3] + v[2] + v[1]))
    return out


def leer(texto):
    """Renglones de la boleta (ver arriba). Lista vacía = no se pudo leer."""
    t = _norm(texto)
    muni = ("CABA" if "CONTRIBUCION POR PUBLICIDAD" in t or "ANUNCIO DV" in t else "Florencio Varela" if "VARELA" in t and "TASAS Y DERECHOS" in t
            else "Berazategui" if "BERAZATEGUI" in t and ("HABILITACION" in t or "MUNICIPALIDAD DE BERAZATEGUI" in t)
            else "Almirante Brown" if "ALMIRANTE BROWN" in t
            else "Avellaneda" if re.search(r"DDJJ (MENSUAL|TRIMESTRAL) 20|\b20\d\d[1-4] ?W ?- ?\d{6}", t) or "VENCIMIENTO DEL RECIBO" in t else "Quilmes")
    if "CONTRIBUCION POR PUBLICIDAD" in t or "ANUNCIO DV" in t:
        r = _agip(t)
    elif "VARELA" in t and "TASAS Y DERECHOS MUNICIPALES" in t:
        r = _varela(t)
    elif "MUNICIPALIDAD DE BERAZATEGUI" in t or ("BERAZATEGUI" in t and "HABILITACION" in t):
        r = _berazategui(t)
    elif "ALMIRANTE BROWN" in t:
        r = _brown(t)
    elif re.search(r"DDJJ (MENSUAL|TRIMESTRAL) 20", t) or ("AVELLAN" in t and "VENCIMIENTO DEL RECIBO" in t):
        r = _avellaneda(t)
    elif re.search(r"\b20\d\d[1-4] ?W ?- ?\d{6}", t):
        r = _avellaneda_pyp_cuota(t)
    else:
        r = _quilmes(t)
    r = [x for x in r if x["periodo"] and x["importe"] > 0]
    # control: el total leído tiene que estar en el código de barras (None = la boleta no tiene código legible)
    ctrl = _en_barras(t, sum(x["importe"] for x in r)) or any(_en_barras(t, x["importe"]) for x in r) if _barras(t) and r else None
    return [dict(x, control=ctrl, municipio=muni) for x in r]


def es_ddjj(texto, nombre):
    """DDJJ, acuses de presentación y estados de deuda: no son la boleta."""
    t = _norm(texto)
    return bool(re.search(r"DDJJ|DJJ|ACUSE|ESTADO DEUDA|INFORMACION|[-_ ]DJ\b", nombre.upper())
                or "CARACTER DE LA PRESENTACION" in t or "ACUSE DE PRESENTACION" in t)


def en_cero(texto):
    """Recibo emitido sin importe (la diferencia anual de Seguridad e Higiene cuando no queda saldo)."""
    t = re.sub(r"\s+", " ", _norm(texto))
    return "PERIODO DEUDA RECARGO TOTAL" in t and not re.search(r"(?<![\d.])\d{3,}[.,]\d{1,2}(?![\d.])", t)


def sin_reliquidadas(renglones):
    """Cuota de CABA que se volvió a liquidar con recargo porque estaba impaga: la publicidad va por la boleta ORIGINAL, en el mes
    de la cuota, y el recargo es un interés del mes en que se reliquidó (criterio del estudio, 28/12/2026). Sin la boleta original
    en la unidad, vale la reliquidada. Devuelve (renglones, reliquidadas que se sacaron con su original)."""
    orig = {(x["cuenta"], x["periodo"]): x for x in renglones if x["tipo"] == "pub" and x["municipio"] == "CABA" and not x.get("reliquidada")}
    fuera = [(x, orig[x["cuenta"], x["periodo"]]) for x in renglones if x.get("reliquidada") and (x["cuenta"], x["periodo"]) in orig]
    ids = {id(x) for x, _ in fuera}
    return [x for x in renglones if id(x) not in ids], fuera


def agrupar(renglones):
    """Deja una sola boleta por tasa, cuenta y período. Si hay varias (copias o reimpresiones) vale la de vencimiento más
    nuevo, que es la que trae los recargos que se pagaron; la diferencia anual (concepto .02) se suma aparte.
    Saca las de una cuenta ajena: aparece 1 o 2 veces, mientras otra cuenta del mismo municipio cubre los meses de alrededor
    (en CABA no: cada anuncio tiene su propia cuenta).
    Devuelve (renglones, reemplazados, ajenos)."""
    docs = {}
    for x in renglones:
        k = (x["tipo"], x["municipio"], x["cuenta"], x["periodo"], x["concepto"].endswith(".02"))
        docs.setdefault(k, {}).setdefault(x["ruta"], []).append(x)
    mejor, reemp = {}, []
    for k, d in docs.items():
        tot = {r: round(sum(x["importe"] for x in xs), 2) for r, xs in d.items()}
        gana = max(d, key=lambda r: (d[r][0]["vto"], d[r][0]["recibo"], not d[r][0]["ocr"], len(d[r])))
        mejor[k] = d[gana]
        reemp += [x for r, xs in d.items() for x in xs if abs(tot[r] - tot[gana]) >= 1]
    n = {}
    for t, u, c, p, _ in mejor:
        n.setdefault((t, u), {}).setdefault(c, set()).add(p)
    buenos, ajenos = [], []
    for (t, u, c, p, _), xs in mejor.items():
        cs = n[(t, u)]
        otra = max(cs, key=lambda z: len(cs[z]))
        ajena = u != "CABA" and c != otra and len(cs[c]) <= 2 and len(cs[otra]) >= 4 and min(cs[otra]) <= p <= max(cs[otra])
        (ajenos if ajena else buenos).extend(xs)
    return sorted(buenos, key=lambda x: (x["periodo"], x["tipo"], x["cuenta"])), reemp, ajenos
