"""Versión de armar-balance: la que está corriendo contra la última publicada en GitHub.
Solo lee el plugin.json público del repo; no manda ningún dato. Si no puede verificar, avisa y deja seguir."""
import json, os, re, urllib.request

AQUI = os.path.dirname(os.path.abspath(__file__))
URL = "https://raw.githubusercontent.com/estudiobva/estudio-claude-marketplace/main/armar-balance/.claude-plugin/plugin.json"


def _numero(v):
    """'0.5.36' → (0, 5, 36): se compara como números (0.5.9 es anterior a 0.5.36)."""
    if not re.fullmatch(r"\d+(\.\d+)+", str(v)):
        raise ValueError(f"versión ilegible: {v!r}")
    return tuple(int(x) for x in v.split("."))


def instalada():
    """La de la carpeta que está corriendo (una sesión abierta puede seguir usando una carpeta vieja)."""
    try:
        with open(os.path.join(AQUI, "..", ".claude-plugin", "plugin.json"), encoding="utf-8") as f:
            return json.load(f)["version"]
    except Exception:
        return None


def publicada():
    # BALANCE_VERSION_URL: solo para probar (acepta file://)
    with urllib.request.urlopen(os.environ.get("BALANCE_VERSION_URL") or URL, timeout=5) as r:
        return json.loads(r.read().decode("utf-8"))["version"]


def en_carpeta(ruta, base):
    """¿ruta es base o está adentro? (en Windows puede estar en otro disco)"""
    r, b = (os.path.normcase(os.path.realpath(x)) for x in (ruta, base))
    try:
        return os.path.commonpath([r, b]) == b
    except ValueError:
        return False


def chequear(a_la_unidad, forzar=False):
    """Devuelve (seguir, mensaje). Frena solo si la versión es vieja, el destino es la unidad y no se forzó."""
    mia = instalada()
    try:
        ultima = publicada()
        vieja, sin_publicar = _numero(mia) < _numero(ultima), _numero(mia) > _numero(ultima)
    except Exception as e:
        return True, f"AVISO versión: armar-balance {mia or '(sin versión)'}; no pude verificar si es la última ({type(e).__name__}). Sigo."
    if sin_publicar:
        return True, f"armar-balance {mia} (sin publicar; la última publicada es {ultima})"
    if not vieja:
        return True, f"armar-balance {mia} (última versión)"
    texto = f"armar-balance {mia} está desactualizada: la última publicada es {ultima}."
    if not a_la_unidad:
        return True, f"AVISO versión: {texto} Sigo porque es una carpeta de prueba; actualizar antes de guardar en la unidad."
    if forzar:
        return True, f"AVISO versión: {texto} Sigo por --version-vieja."
    return False, (f"FRENADO: {texto} No se generó ni se pisó ningún Balance de la unidad.\n"
                   "Actualizar el plugin (SKILL.md, 'Versión') y repetir en una sesión nueva. "
                   "Para guardar igual con esta versión: --version-vieja.")
