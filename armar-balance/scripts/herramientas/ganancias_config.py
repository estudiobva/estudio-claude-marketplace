#!/usr/bin/env python3
"""Arma los datos de Ganancias del config de cada sociedad (reglas del 22/12/2026): claves "ley_25413", "anticipos_ganancias"
y "ganancias_2025" (saldo a favor). Fuentes, ya bajadas:
  - DDJJ de Ganancias anterior (F.713) en 04-Balances y EECC: saldo a favor e impuesto Ley 25.413 usado. PDF escaneado: OCR de macOS;
  - SCT: --sct=<carpeta> con sct-intereses-<cuit>.json (pagos y compensaciones del ejercicio, intereses-fiscales-sct.js);
  - categoría MiPyME: --mipyme=<json> de categoria-mipyme.js (caracterizaciones del Sistema Registral; se puede repetir).
Uso: ganancias_config.py [nombre-config ...] --sct=... --mipyme=... [--config-dir=<carpeta>] [--escribir]
Sin --escribir solo muestra. Lo que no encuentra lo dice y no lo inventa."""
import glob, json, os, re, subprocess, sys, tempfile, unicodedata
from datetime import date
AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(AQUI))
import fuentes

A = [a for a in sys.argv[1:] if not a.startswith("--")]
op = lambda k: [a.split("=", 1)[1] for a in sys.argv[1:] if a.startswith(f"--{k}=")]
CFG_DIR = (op("config-dir") or [fuentes.CONFIG_DIR])[0]
SCT_DIR = (op("sct") or [""])[0]
MIPYME = {}
for f in op("mipyme"):
    MIPYME.update(json.load(open(f, encoding="utf-8")))
CAMPOS = {"saldo_favor": r"Saldo a Favor Contribuyente \$ ([\d.,-]+)",
          "ley_anticipos": r"Anticipos Cancelados con Computo de Impuesto s/los Creditos y Debitos \$ ([\d.,-]+)",
          "ley_dj": r"Computo de Impuestos? Sobre los Creditos y Debitos para Cancelacion de DJ \$ ([\d.,-]+)",
          "determinado": r"Total Impuesto determinado \(Incluye Juegos de azar\) \$ ([\d.,-]+)",
          "retenciones": r"Total Retenciones y Percepciones \$ ([\d.,-]+)", "anticipos": r"Total Anticipos Excepto F.515 \$ ([\d.,-]+)",
          "saldo_previo": r"Saldo a Favor del Periodo Anterior \$ ([\d.,-]+)"}
pesos = lambda v: float(v.replace(".", "").replace(",", "."))
ar = lambda v: f"{v:,.2f}".translate(str.maketrans(",.", ".,"))  # 1.234,56
cuantos = lambda n, uno, mas: f"{n} {uno if n == 1 else mas}"


def texto(pdf):
    from pypdf import PdfReader
    t = " ".join(p.extract_text() or "" for p in PdfReader(pdf).pages)
    if len(t) < 200 and sys.platform == "darwin":
        with tempfile.TemporaryDirectory() as d:
            a, b = os.path.join(d, "l.txt"), os.path.join(d, "o.jsonl")
            open(a, "w", encoding="utf-8").write(pdf)
            subprocess.run(["osascript", "-l", "JavaScript", os.path.join(os.path.dirname(AQUI), "ocr_boletas.js"), a, b], capture_output=True, timeout=180)
            t = json.loads(open(b, encoding="utf-8").readline())["texto"] if os.path.exists(b) else ""
    return re.sub(r"\s+", " ", unicodedata.normalize("NFD", t).encode("ascii", "ignore").decode())


def ddjj(cuit, anio):
    """(archivo, {campo: importe}) de la DDJJ del ejercicio, controlada: los componentes tienen que dar el saldo a favor."""
    for f in sorted(glob.glob(os.path.join(fuentes.UNIDAD, f"* - {cuit}", "04-Balances y EECC", "**", "*.pdf"), recursive=True)):
        b = os.path.basename(f).upper()
        if str(anio) not in b or not re.search(r"F\.?713|DDJJ.*GANANCIAS", b) or "MULTA" in b:
            continue
        t = texto(f)
        x = {k: (lambda m: m and pesos(m.group(1)))(re.search(p, t)) for k, p in CAMPOS.items()}
        if None in x.values():
            print(f"   {os.path.basename(f)}: no se pudo leer {[k for k, v in x.items() if v is None]}")
            continue
        dif = x["retenciones"] + x["anticipos"] + x["saldo_previo"] + x["ley_anticipos"] + x["ley_dj"] - x["determinado"] - x["saldo_favor"]
        if abs(dif) > 1:
            print(f"   {os.path.basename(f)}: los componentes no dan el saldo a favor (diferencia {ar(dif)}), REVISAR")
        return os.path.basename(f), x
    return None, None


for cf in ([os.path.join(CFG_DIR, a + ".json") for a in A] or sorted(glob.glob(os.path.join(CFG_DIR, "*.json")))):
    c = json.load(open(cf, encoding="utf-8"))
    C, cuit = date.fromisoformat(c.get("cierre", "2026-11-30")), re.sub(r"\D", "", c["cuit"])
    print(f"## {c['nombre']}")
    ley = dict(c.get("ley_25413") or {})
    lin = (MIPYME.get(cuit) or {}).get("lineas") or []
    for l in lin:
        m = re.match(r"27[2-6]\s*(Micro|Peque\S+|Mediana)\b.*?(\d\d/\d{4})", l, re.I)
        if m:
            k = m.group(1).upper()
            ley.update(categoria="PEQUEÑA" if k.startswith("PEQ") else "GENERAL" if k.startswith("MED") else k, desde=m.group(2))
    if "categoria" not in ley:
        print("   FALTA la categoría MiPyME")
    arch, dj = ddjj(cuit, C.year - 1)
    if dj:
        ley["usado_ddjj"], ley["fuente_ddjj"] = dj["ley_dj"], arch
    elif not c.get("comparativo"):
        ley["saldo_anterior"] = 0
    else:
        print(f"   FALTA la DDJJ de Ganancias {C.year - 1}")
    f = os.path.join(SCT_DIR, f"sct-intereses-{cuit}.json")
    if SCT_DIR and os.path.exists(f):
        s = json.load(open(f, encoding="utf-8"))
        corte, dia = s["leido"][:10], C.isoformat()
        per = C.year * 10000
        hasta = lambda x: x["fechaOperacion"][:10] <= dia
        gan = lambda x: str(x).startswith("10 ")
        vep = [p for p in s["pagos"] if gan(p["impuesto"]) and p["periodoFiscal"] == per and p.get("estado") == "VALIDO" and not p.get("dePlan") and hasta(p)]
        comp = [x for x in s["compensaciones"] if x["codImpuestoDestino"] == 10 and x["periodoDestino"] == per and x["status"] == "REGISTRADO"
                and "ANTICIPO" in x["subConceptoDestino"] and hasta(x)]
        # lo compensado con saldo a favor de Ganancias después de presentada la DDJJ (vence 5 meses después del cierre anterior)
        d0 = f"{C.year - 1 + (C.month + 5 > 12)}-{(C.month + 4) % 12 + 1:02d}-01"
        usado = [x for x in s["compensaciones"] if x["codImpuestoOrigen"] == 10 and x["status"] == "REGISTRADO" and hasta(x) and x["fechaOperacion"][:10] >= d0
                 and not (x["codImpuestoDestino"] == 10 and x["periodoDestino"] == per - 10000 and "DECLARACI" in x["subConceptoDestino"])]  # pasó a la DDJJ: ya está en su saldo
        ley_c = [x for x in comp if x["codImpuestoOrigen"] != 10]
        otros = sorted({x["impuestoOrigen"] for x in ley_c})
        tv, tc = round(sum(p["importe"] for p in vep), 2), round(sum(x["importe"] for x in comp), 2)
        c["anticipos_ganancias"] = {"importe": round(tv + tc, 2), "corte": dia if corte >= dia else corte,
            "detalle": f"SCT de ARCA (consulta del {date.fromisoformat(corte):%d/%m/%Y}): {cuantos(len(vep), 'pago', 'pagos')} por VEP {ar(tv)} + {cuantos(len(comp), 'compensación', 'compensaciones')} {ar(tc)}",
            "obs": "Todos los anticipos, pagados o compensados (22/12)" if vep or comp else f"El SCT no registra anticipos {C.year}"}
        ley["sct"] = (f"SCT {date.fromisoformat(corte):%d/%m/%Y}: " + (f"REVISAR anticipos compensados con {', '.join(otros)}" if otros else
                      "no se usó para pagar anticipos (todos salen de VEP o de saldo a favor de Ganancias)" if vep or comp else "sin anticipos en el ejercicio"))
        if dj:
            tu = round(sum(x["importe"] for x in usado), 2)
            g = c.setdefault("ganancias_2025", {})
            g.update(saldo_favor=dj["saldo_favor"], compensado=tu, fecha=dia if corte >= dia else corte,
                     nota=f"{arch}: saldo a favor del contribuyente {ar(dj['saldo_favor'])}; compensado en el SCT hasta el cierre {ar(tu)}")
            viejo = round(sum(x["importe"] for x in usado if x["periodoOrigen"] < (C.year - 1) * 10000), 2)
            if viejo:
                print(f"   AVISO: {ar(viejo)} compensados de {ar(tu)} salieron de saldos anteriores a {C.year - 1}, que la DDJJ {C.year - 1} ya había sumado ({ar(dj['saldo_previo'])})")
    else:
        print("   FALTA el relevamiento del SCT")
    c["ley_25413"] = ley
    for k in ("ley_25413", "anticipos_ganancias"):
        print("  ", k, json.dumps(c.get(k), ensure_ascii=False))
    g = c.get("ganancias_2025") or {}
    print("   saldo a favor Ganancias:", g.get("saldo_favor"), "− compensado", g.get("compensado"))
    if "--escribir" in sys.argv:
        json.dump(c, open(cf, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
