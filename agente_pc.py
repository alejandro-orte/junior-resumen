"""Agente del computador para la app Dashboard Modernización.

Qué hace: cuando alguien pulsa «🔄 Actualizar datos desde el computador» en la app, este
programa (que debe estar abierto en tu computador) toma los archivos más recientes de tus
carpetas y los sube a GitHub, a una rama aparte llamada «datos» (así no reinicia la app).
La app los lee de ahí y los muestra.

Uso:
    python agente_pc.py            queda escuchando las solicitudes de la app
    python agente_pc.py --ahora    sube los archivos ya, sin esperar una solicitud
Además: lo que se escribe en la app (forecast de instalación, forecast de integración y oferente
de cada sitio) se guarda en GitHub y este agente lo copia a un Excel de tu computador
(«anotaciones_excel» en agente_config.json), unido al nombre del sitio. Ese Excel se vuelve a
generar cada vez que alguien guarda algo en la app, así que no escribas en él: es una copia.
Usa solo la librería estándar de Python. Para que la copia sea un .xlsx con formato instala
openpyxl una vez (pip install openpyxl); sin él, se guarda un .csv que Excel también abre.
"""
import base64
import datetime
import glob
import hashlib
import json
import os
import sys
import time
import urllib.error
import urllib.request
from pathlib import Path

AQUI = Path(__file__).resolve().parent
CONFIG = AQUI / "agente_config.json"
ESTADO = AQUI / ".agente_estado.json"
RUTA = "datos_publicados"

EJEMPLO = {
    "repo": "TU_USUARIO/TU_REPOSITORIO",
    "token": "github_pat_PEGA_AQUI_TU_TOKEN",
    "rama": "datos",
    "api": "https://api.github.com",
    "intervalo_segundos": 20,
    "modo": "archivos",
    "proyecto": "MODERNIZACION_2026",
    "region": "R4",
    "archivos": {
        "rf": r"C:\Users\TU_USUARIO\Documents\exports\rf*.xls",
        "baseline": r"C:\Users\TU_USUARIO\Documents\exports\BaseLine*.xls",
        "concepto": r"C:\Users\TU_USUARIO\Documents\exports\concepto_tss*.xls",
        "crono": r"C:\Users\TU_USUARIO\Documents\exports\Crono_centro*.xlsx",
        "sitios": r"C:\Users\TU_USUARIO\Documents\exports\sitios*.csv",
    },
    "anotaciones_excel": r"C:\Users\TU_USUARIO\Documents\exports\Anotaciones_sitios.xlsx",
}


def log(*a):
    print(datetime.datetime.now().strftime("%H:%M:%S"), *a, flush=True)


def cargar_config():
    if not CONFIG.exists():
        CONFIG.write_text(json.dumps(EJEMPLO, indent=2, ensure_ascii=False), encoding="utf-8")
        print(f"Creé el archivo {CONFIG.name}. Ábrelo, pon tu repositorio, tu token y las "
              "rutas de tus archivos, y vuelve a ejecutar el agente.")
        sys.exit(1)
    cfg = json.loads(CONFIG.read_text(encoding="utf-8"))
    if "TU_USUARIO" in cfg.get("repo", "") or "PEGA_AQUI" in cfg.get("token", ""):
        print(f"Falta completar {CONFIG.name} (repositorio y token).")
        sys.exit(1)
    return cfg


class GitHub:
    def __init__(self, cfg):
        self.cfg = cfg
        self.base = f"{cfg.get('api', 'https://api.github.com')}/repos/{cfg['repo']}"

    def _pedir(self, metodo, ruta, cuerpo=None, crudo=False, ref=True):
        url = f"{self.base}/{ruta}"
        if ref and metodo == "GET" and ruta.startswith("contents/"):
            url += f"?ref={self.cfg['rama']}"
        datos = json.dumps(cuerpo).encode("utf-8") if cuerpo is not None else None
        req = urllib.request.Request(url, data=datos, method=metodo, headers={
            "Authorization": f"Bearer {self.cfg['token']}",
            "Accept": "application/vnd.github.raw+json" if crudo else "application/vnd.github+json",
            "X-GitHub-Api-Version": "2022-11-28",
            "User-Agent": "agente-pc",
            "Content-Type": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=180) as r:
                return r.read()
        except urllib.error.HTTPError as e:
            if e.code == 404:
                return None
            raise RuntimeError(f"GitHub respondió {e.code}: {e.read()[:200]!r}") from e

    def leer(self, ruta):
        return self._pedir("GET", f"contents/{ruta}", crudo=True)

    def escribir(self, ruta, datos: bytes, mensaje):
        actual = self._pedir("GET", f"contents/{ruta}")
        cuerpo = {"message": mensaje, "content": base64.b64encode(datos).decode(),
                  "branch": self.cfg["rama"]}
        if actual:
            cuerpo["sha"] = json.loads(actual).get("sha")
        self._pedir("PUT", f"contents/{ruta}", cuerpo)

    def asegurar_rama(self):
        if self._pedir("GET", f"git/ref/heads/{self.cfg['rama']}", ref=False):
            return
        base = json.loads(self._pedir("GET", "", ref=False)).get("default_branch", "main")
        sha = json.loads(self._pedir("GET", f"git/ref/heads/{base}", ref=False))["object"]["sha"]
        self._pedir("POST", "git/refs", {"ref": f"refs/heads/{self.cfg['rama']}", "sha": sha})
        log(f"Creé la rama «{self.cfg['rama']}» en GitHub.")


def estado():
    try:
        return json.loads(ESTADO.read_text(encoding="utf-8"))
    except Exception:  # noqa: BLE001
        return {}


def guardar_estado(e):
    ESTADO.write_text(json.dumps(e), encoding="utf-8")


def mas_reciente(patron):
    archivos = [f for f in glob.glob(os.path.expandvars(patron)) if os.path.isfile(f)]
    return max(archivos, key=os.path.getmtime) if archivos else None


def subir_archivos(gh, cfg, solicitud_id):
    gh.asegurar_rama()
    try:
        meta = json.loads(gh.leer(f"{RUTA}/meta.json") or b"{}")
    except Exception:  # noqa: BLE001
        meta = {}
    meta.setdefault("archivos", {})
    meta.setdefault("versiones", {})
    meta["origen"] = {}
    meta.setdefault("subidos", {})
    for clave, patron in cfg.get("archivos", {}).items():
        if clave == "sitios" and meta.get("sitios_manual"):
            log("  · sitios: la lista se administra desde la app (pegando nombres); no la reemplazo con el archivo del PC.")
            continue
        ruta = mas_reciente(patron)
        if not ruta:
            log(f"  · {clave}: no encontré archivos con «{patron}»")
            continue
        datos = Path(ruta).read_bytes()
        huella = hashlib.sha1(datos).hexdigest()[:10]
        guardado = f"{clave}{Path(ruta).suffix.lower() or '.dat'}"
        mod = datetime.datetime.fromtimestamp(os.path.getmtime(ruta)).strftime("%d/%m/%Y %H:%M")
        meta["origen"][clave] = {"archivo": os.path.basename(ruta), "modificado": mod}
        if meta["versiones"].get(clave) == huella and meta["archivos"].get(clave) == guardado:
            log(f"  · {clave}: sin cambios ({os.path.basename(ruta)}, {mod})")
            continue
        log(f"  · {clave}: subiendo {os.path.basename(ruta)} ({len(datos) / 1e6:.1f} MB)…")
        gh.escribir(f"{RUTA}/{guardado}", datos, f"Actualización: {guardado}")
        meta["subidos"][clave] = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
        meta["archivos"][clave] = guardado
        meta["versiones"][clave] = huella
    for k in ("modo", "proyecto", "region"):
        if cfg.get(k):
            meta[k] = cfg[k]
    meta["publicado"] = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
    if solicitud_id:
        meta["solicitud"] = solicitud_id
    gh.escribir(f"{RUTA}/meta.json", json.dumps(meta, ensure_ascii=False, indent=1).encode("utf-8"),
                "Datos publicados")
    log("Listo: datos publicados.")


def _fecha_excel(texto):
    try:
        return datetime.datetime.strptime(str(texto).strip(), "%Y-%m-%d").date()
    except ValueError:
        return str(texto).strip() or None


def escribir_anotaciones(destino, crudo: bytes):
    """Escribe el Excel (o un CSV si falta openpyxl) con las anotaciones de la app. Devuelve la ruta."""
    import csv
    import io
    filas = list(csv.reader(io.StringIO(crudo.decode("utf-8-sig"))))
    destino = Path(os.path.expandvars(destino))
    destino.parent.mkdir(parents=True, exist_ok=True)
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ImportError:
        destino = destino.with_suffix(".csv")
        tmp = destino.with_name(destino.name + ".tmp")
        tmp.write_bytes(crudo if crudo.startswith(b"\xef\xbb\xbf") else b"\xef\xbb\xbf" + crudo)
        os.replace(tmp, destino)
        return destino
    enc = filas[0] if filas else []
    wb = Workbook()
    ws = wb.active
    ws.title = "Anotaciones"
    ws.append(enc)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2A78D6")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    es_fecha = {j for j, h in enumerate(enc) if h.startswith("Forecast")}
    for fila in filas[1:]:
        ws.append([_fecha_excel(v) if j in es_fecha and v else v for j, v in enumerate(fila)])
    for j, h in enumerate(enc, start=1):
        ws.column_dimensions[get_column_letter(j)].width = max(12, min(40, len(h) + 4))
        if (j - 1) in es_fecha:
            for c in ws[get_column_letter(j)][1:]:
                c.number_format = "DD/MM/YYYY"
                c.alignment = Alignment(horizontal="center")
    ws.freeze_panes = "B2"
    ws.row_dimensions[1].height = 30
    if len(filas) > 1:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(enc))}{len(filas)}"
    tmp = destino.with_name(destino.stem + ".tmp" + destino.suffix)
    wb.save(tmp)
    os.replace(tmp, destino)   # si el Excel está abierto en el PC, falla y se reintenta luego
    return destino


def bajar_anotaciones(gh, cfg, est):
    """Copia a un Excel del PC lo que se guardó en la app. Solo escribe si hubo cambios."""
    destino = cfg.get("anotaciones_excel")
    if not destino:
        return
    crudo = gh.leer(f"{RUTA}/anotaciones.csv")
    if not crudo:
        return
    huella = hashlib.sha1(crudo).hexdigest()[:10]
    if est.get("anot") == huella and (Path(os.path.expandvars(destino)).exists()
                                     or Path(os.path.expandvars(destino)).with_suffix(".csv").exists()):
        return
    try:
        ruta = escribir_anotaciones(destino, crudo)
    except PermissionError:
        log(f"  · anotaciones: no pude escribir {destino} (¿está abierto en Excel?). Lo reintento.")
        return
    est["anot"] = huella
    guardar_estado(est)
    log(f"  · anotaciones: Excel actualizado → {ruta}")


def main():
    cfg = cargar_config()
    gh = GitHub(cfg)
    if "--ahora" in sys.argv:
        subir_archivos(gh, cfg, None)
        bajar_anotaciones(gh, cfg, estado())
        return
    log(f"Agente listo. Esperando solicitudes de la app (cada {cfg.get('intervalo_segundos', 20)} s). "
        "Deja esta ventana abierta; Ctrl+C para cerrar.")
    est = estado()
    while True:
        try:
            crudo = gh.leer(f"{RUTA}/solicitud.json")
            sid = json.loads(crudo).get("id") if crudo else None
            if sid and sid != est.get("ultimo"):
                log(f"Solicitud {sid}: subiendo los archivos más recientes…")
                subir_archivos(gh, cfg, sid)
                est["ultimo"] = sid
                guardar_estado(est)
            bajar_anotaciones(gh, cfg, est)
        except KeyboardInterrupt:
            raise
        except Exception as e:  # noqa: BLE001
            log(f"Aviso: {e} (reintento)")
        if "--una-vez" in sys.argv:
            return
        time.sleep(int(cfg.get("intervalo_segundos", 20)))


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nAgente cerrado.")
