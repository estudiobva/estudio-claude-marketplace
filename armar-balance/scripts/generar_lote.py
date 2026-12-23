#!/usr/bin/env python3
"""Genera el Balance de las sociedades de config/*.json (o las pedidas) en '0 - ESTUDIO/EERR 2026/Cierre MM-AAAA'
(una carpeta por fecha de cierre; con --destino, todos juntos en esa carpeta).
Uso: generar_lote.py [nombre-config ...] [--destino=<carpeta>] [--version-vieja]
Antes de empezar compara su versión con la publicada en GitHub: si es vieja y el destino es la unidad, frena (0.5.37).
No lee el EERR (02/12/2026): todo sale del papel de liquidaciones, los papeles mensuales y las fuentes primarias."""
import glob, json, os, shutil, subprocess, sys, tempfile
AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
import fuentes  # resuelve la unidad (BVA_UNIDAD_PATH) y la carpeta de configs
import version
U = fuentes.UNIDAD
args = [a for a in sys.argv[1:] if not a.startswith("--")]
DESTINO = next((a.split("=", 1)[1] for a in sys.argv[1:] if a.startswith("--destino=")), None)
EERR_2026 = os.path.join(U, "0 - ESTUDIO - 00000000000", "EERR 2026")
CFG_DIR = next((a.split("=", 1)[1] for a in sys.argv[1:] if a.startswith("--config-dir=")), fuentes.CONFIG_DIR)
if not os.path.isdir(CFG_DIR):
    sys.exit(f"No encuentro la carpeta de configs: {CFG_DIR} (BALANCE_CONFIG_DIR o --config-dir)")
cfgs = [os.path.join(CFG_DIR, a + ".json") for a in args] or sorted(glob.glob(os.path.join(CFG_DIR, "*.json")))
seguir, aviso = version.chequear(version.en_carpeta(DESTINO or EERR_2026, U), "--version-vieja" in sys.argv[1:])
if not seguir:
    sys.exit(aviso)
print(aviso, flush=True)
tmp = tempfile.mkdtemp()
for cf in cfgs:
    c = json.load(open(cf, encoding="utf-8"))
    from datetime import date
    C = date.fromisoformat(c.get("cierre", "2026-11-30")); ini = (C.year * 12 + C.month - 12)  # mes de inicio (índice absoluto)
    per = f"{ini % 12 + 1:02d}-{ini // 12} a {C.month:02d}-{C.year}"
    # en la unidad, una carpeta por cierre ("Cierre 11-2026"): MM-AAAA para que se ordenen por fecha
    dest = DESTINO or os.path.join(EERR_2026, f"Cierre {C.strftime('%m-%Y')}")
    os.makedirs(dest, exist_ok=True)
    out = os.path.join(dest, f"BALANCE {C.strftime('%d-%m-%Y')} - {c['nombre']} - PROTOTIPO.xlsx")
    r = subprocess.run([sys.executable, os.path.join(AQUI, "armar_balance.py"), out, cf], capture_output=True, text=True)
    print(("OK  " if r.returncode == 0 else "ERR ") + c["nombre"], "" if r.returncode == 0 else r.stderr.strip().splitlines()[-1])
    for a in r.stderr.splitlines():
        if a.startswith("AVISO"):
            print("   ", a)
