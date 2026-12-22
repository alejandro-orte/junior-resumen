"""
Dashboard Resumen - Modernización RF (R4 Bogotá)
Dos formas de cargar los datos:
  1) Lista de sitios + export de RF + export de baseline (la app calcula todo), o
  2) El Excel completo de control (lee la pestaña "Resumen" y recalcula desde "Sitios").

Ejecutar:
    pip install -r requirements.txt
    streamlit run app.py
"""

import base64
import datetime
import io
import json
import os
import zipfile
from pathlib import Path
import unicodedata
from zoneinfo import ZoneInfo

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

# ---------------------------------------------------------------------------
# Configuración general
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="Dashboard Resumen · Modernización R4",
    page_icon="📡",
    layout="wide",
)

HOJA = "Resumen"

# Hitos que forman el embudo, en orden de avance. Los demás (negados, cosite)
# se muestran como indicadores aparte.
ORDEN_EMBUDO = [
    "Total Sitios",
    "TSS Cargados",
    "TSS Aprobados",
    "Obra Civil Ok",
    "Diseño TX",
    "RFIC-OK",
    "Instalados",
    "Integrados",
    "InSrv",
]
HITOS_ALERTA = ["CARGA NEGADOS", "COSITE"]

# Paleta categórica (orden fijo, validada para daltonismo) y rampa secuencial azul
COLORES_TERRITORIO = ["#2a78d6", "#eb6834", "#1baf7a", "#eda100",
                      "#e87ba4", "#008300", "#6250d6", "#e34948"]
AZUL = "#2a78d6"
ESCALA_SECUENCIAL = [[0.0, "#cde2fb"], [0.5, "#5598e7"], [1.0, "#0d366b"]]
GRIS = "#8a8984"

# ---------------------------------------------------------------------------
# Estilos
# ---------------------------------------------------------------------------
st.markdown(
    """
    <style>
      .block-container {padding-top: 4.2rem; padding-bottom: 2rem;}
      .kpi {
        border: 1px solid rgba(128,128,128,.25);
        border-radius: 12px;
        padding: 14px 18px;
        background: rgba(128,128,128,.04);
        height: 100%;
      }
      .kpi .lbl {font-size: .82rem; opacity: .7; margin-bottom: 2px;}
      .kpi .val {font-size: 1.9rem; font-weight: 700; line-height: 1.15;}
      .kpi .sub {font-size: .8rem; opacity: .65; margin-top: 2px;}
      .k2 {border: 1px solid rgba(128,128,128,.25); border-radius: 12px; padding: 12px 16px;
           background: rgba(128,128,128,.04); height: 118px; box-sizing: border-box;
           border-left: 5px solid var(--c);}
      .k2 .lbl {font-size: .8rem; opacity: .7; white-space: nowrap; overflow: hidden;
                text-overflow: ellipsis;}
      .k2 .val {font-size: 1.85rem; font-weight: 700; line-height: 1.2;}
      .k2 .sub {font-size: .76rem; opacity: .65; white-space: nowrap;}
      .k2 .bar {height: 5px; border-radius: 3px; background: rgba(128,128,128,.2); margin-top: 7px;}
      .k2 .bar > div {height: 5px; border-radius: 3px; background: var(--c);}
      .k2 .chips {display: flex; gap: 6px; margin-top: 4px;}
      .k2 .chip {font-size: .78rem; padding: 2px 8px; border-radius: 10px; color: #fff; font-weight: 600;}
      .kpi.alerta {border-left: 4px solid #e34948;}
      .kpi.ok {border-left: 4px solid #1baf7a;}
      .kpi.info {border-left: 4px solid #2a78d6;}
      .panel-t {font-size: 1.05rem; font-weight: 600; margin: 0 0 .15rem 0;}
      .panel-s {font-size: .82rem; opacity: .65; margin: 0 0 .6rem 0;}
      .hero {font-size: 3rem; font-weight: 700; line-height: 1; color: #1baf7a;}
      .hero-sub {font-size: .9rem; opacity: .75; margin-top: 6px;}
      .pbar {position: relative; height: 12px; border-radius: 6px;
             background: rgba(128,128,128,.18); margin: 14px 0 6px 0; overflow: hidden;}
      .pbar > div {position: absolute; top: 0; left: 0; height: 100%; border-radius: 6px;}
      .pleg {display: flex; gap: 16px; font-size: .78rem; opacity: .8; flex-wrap: wrap;}
      .dot {display: inline-block; width: 9px; height: 9px; border-radius: 50%;
            margin-right: 5px; vertical-align: middle;}
      .bn-row {margin: 0 0 12px 0;}
      .bn-top {display: flex; justify-content: space-between; font-size: .86rem;}
      .bn-top b {font-variant-numeric: tabular-nums;}
      .bn-bar {height: 6px; border-radius: 3px; background: #eb6834; margin-top: 4px;}
      .chips {display: flex; flex-wrap: wrap; gap: 8px 18px; margin-top: 4px;}
      .chip {font-size: .84rem;}
      .chip b {font-variant-numeric: tabular-nums;}
    </style>
    """,
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------------
# Lectura y normalización de la hoja Resumen
# ---------------------------------------------------------------------------
def _norm(txt) -> str:
    return str(txt).strip().upper()


def parsear_resumen(raw: pd.DataFrame):
    """Convierte la hoja Resumen (sin encabezado) en un DataFrame limpio.

    Estructura esperada:
        fila 0  -> [región, territorio 1..n, columna total, (extras)]
        filas   -> [hito, valor por territorio..., total, (extras)]
    Devuelve (df, territorios, total_col, info) donde df tiene índice = hito.
    """
    raw = raw.dropna(how="all").dropna(axis=1, how="all").reset_index(drop=True)
    encabezado = raw.iloc[0].tolist()
    region = str(encabezado[0]).strip() if pd.notna(encabezado[0]) else "Región"

    # Columnas con encabezado de texto (territorios + total). Se ignoran
    # columnas auxiliares cuyo encabezado es numérico o vacío.
    cols_txt = [i for i, v in enumerate(encabezado[1:], start=1)
                if isinstance(v, str) and v.strip()]
    if len(cols_txt) < 2:
        raise ValueError("No se encontraron columnas de territorios en la hoja Resumen.")

    # La columna total es la que no parece un territorio (p. ej. MODERNIZACION_2026);
    # por defecto, la última columna de texto.
    idx_total = next((i for i in cols_txt if "MODERN" in _norm(encabezado[i])
                      or "TOTAL" in _norm(encabezado[i])), cols_txt[-1])
    idx_terr = [i for i in cols_txt if i != idx_total]

    territorios = [str(encabezado[i]).strip().title() for i in idx_terr]
    total_col = str(encabezado[idx_total]).strip()

    cuerpo = raw.iloc[1:]
    cuerpo = cuerpo[cuerpo[0].notna()]
    df = pd.DataFrame(
        {t: pd.to_numeric(cuerpo[i], errors="coerce").fillna(0).astype(int).values
         for t, i in zip(territorios, idx_terr)},
        index=[str(h).strip() for h in cuerpo[0]],
    )
    df["Total archivo"] = pd.to_numeric(cuerpo[idx_total], errors="coerce").fillna(0).astype(int).values
    df["Total"] = df[territorios].sum(axis=1)
    df.index.name = "Hito"

    # Valor numérico suelto en el encabezado (p. ej. 208) como referencia
    extra_num = next((v for v in encabezado[idx_total + 1:]
                      if pd.api.types.is_number(v) and pd.notna(v) and v), None)

    info = {"region": region, "total_col": total_col, "ref_encabezado": extra_num}
    return df, territorios, total_col, info


# ---------------------------------------------------------------------------
# Recálculo desde la pestaña Sitios (mismas reglas que las fórmulas del
# Resumen, sin los errores de celda: #REF!, territorio equivocado, etc.)
# ---------------------------------------------------------------------------
HOJA_SITIOS = "Sitios"
SIN_TERRITORIO = "Sin territorio"

# Columna de Sitios que usa cada hito en el Resumen original (A=0, B=1, ...)
COL_SITIOS = {"region": 1, "proyecto": 4, "carga": 9}
HITO_COL = {
    "TOTAL SITIOS": None,
    "TSS CARGADOS": 5,    # F  FECHA TSS
    "TSS APROBADOS": 10,  # K  TSS OK
    "OBRA CIVIL OK": 12,  # M  OC
    "DISEÑO TX": 14,      # O  DISEÑO TX
    "RFIC-OK": 13,        # N  RFI-C
    "INSTALADOS": 15,     # P  Fecha Instalación
    "INTEGRADOS": 16,     # Q  Fecha Integración
    "INSRV": 17,          # R  Fecha Inservice
}
HITO_TEXTO = {"CARGA NEGADOS": "NEGADO", "COSITE": "COSITE"}  # columna J
# Estados de la columna "carga" (para la pestaña 📦 Carga)
ORDEN_CARGA = ["Viable", "Pendiente", "Cosite", "Negado", "Con fecha", "Sin dato"]
COLOR_CARGA = {"Viable": "#1baf7a", "Pendiente": "#eda100", "Cosite": "#5598e7",
               "Negado": "#d6453d", "Con fecha": "#8e6bd6", "Sin dato": "#c3c2b7"}
PRIORIDAD_CARGA = ["Negado", "Cosite", "Pendiente", "Viable"]  # si un sitio tiene varios
PREFIJO_CARGA = "Carga · "
PREFIJO_PRES = "Presentación · "
PREFIJO_SPI = "SPI · "
crono_df = None          # Cronograma (Crono) leído; lo llena la carga de archivos
ROJO_CLARO = "#ff4b3e"


def estado_carga(x) -> str:
    """Normaliza el texto de carga: 'NEGADO' -> 'Negado', vacío -> 'Sin dato'."""
    if x is None or x is pd.NaT or (isinstance(x, float) and pd.isna(x)):
        return "Sin dato"
    if hasattr(x, "year"):  # hay sitios con una fecha escrita en la columna carga
        return "Con fecha"
    if hasattr(x, "hour") or (pd.api.types.is_number(x) and x == 0):
        return "Sin dato"  # 0 / 00:00:00 de una fórmula: equivale a vacío
    t = str(x).strip()
    if not t or t.lower() in ("nan", "none", "nat"):
        return "Sin dato"
    return t.capitalize()


def estado_sitio(valores) -> str:
    """Estado de carga de un sitio con varios trabajos: gana el más crítico."""
    v = set(valores)
    for e in PRIORIDAD_CARGA:
        if e in v:
            return e
    otros = sorted(v - {"Sin dato"})
    return otros[0] if otros else "Sin dato"
# Criterio para contar RFIC-OK
RFIC_COMBINADO = "TSS ok + CW Lista + Orden Tx con fecha"
RFIC_COLUMNA = "Fecha en la columna RFIC"


def es_positivo(v) -> bool:
    """Equivale al criterio ">0" de CONTAR.SI.CONJUNTO en Excel."""
    if v is None or (isinstance(v, float) and pd.isna(v)) or v is pd.NaT:
        return False
    if isinstance(v, bool):
        return False
    if isinstance(v, (pd.Timestamp, datetime.datetime, datetime.date)):
        return True
    if isinstance(v, datetime.time):
        return v != datetime.time(0, 0)
    if isinstance(v, (int, float)):
        return v > 0
    return False  # texto, errores (#N/A), etc.


def recalcular_desde_sitios(raw_sitios: pd.DataFrame, df_excel: pd.DataFrame,
                            territorios: list, proyecto: str,
                            criterio: str = RFIC_COLUMNA) -> pd.DataFrame:
    s = raw_sitios.iloc[1:]  # fila 0 = encabezados
    s = s[s[COL_SITIOS["proyecto"]].astype(str).str.strip().str.upper() == _norm(proyecto)]

    mapa = {_norm(t): t for t in territorios}
    terr = s[COL_SITIOS["region"]].map(
        lambda x: mapa.get(_norm(x), SIN_TERRITORIO) if pd.notna(x) else SIN_TERRITORIO)

    columnas = list(territorios)
    if (terr == SIN_TERRITORIO).any():
        columnas.append(SIN_TERRITORIO)

    filas = {}
    for hito in df_excel.index:
        clave = _norm(hito)
        if clave in HITO_COL:
            col = HITO_COL[clave]
            mask = (pd.Series(True, index=s.index) if col is None
                    else s[col].map(es_positivo))
            if clave == "RFIC-OK" and criterio == RFIC_COMBINADO:
                mask = (s[HITO_COL["TSS APROBADOS"]].map(es_positivo)
                        & s[HITO_COL["OBRA CIVIL OK"]].map(es_positivo)
                        & s[HITO_COL["DISEÑO TX"]].map(es_positivo))
        elif clave in HITO_TEXTO:
            mask = s[COL_SITIOS["carga"]].astype(str).str.strip().str.upper() == HITO_TEXTO[clave]
        else:
            filas[hito] = {c: int(df_excel.loc[hito, c]) if c in df_excel.columns else 0
                           for c in columnas}  # hito desconocido: se deja el del Excel
            continue
        filas[hito] = {c: int((mask & (terr == c)).sum()) for c in columnas}

    df = pd.DataFrame.from_dict(filas, orient="index")[columnas]
    df["Total"] = df[columnas].sum(axis=1)
    df.index.name = "Hito"
    sin_terr = s.loc[terr == SIN_TERRITORIO, [0, COL_SITIOS["region"]]].copy()
    sin_terr.columns = ["Sitio", "Región en Sitios"]
    return df, sin_terr.reset_index(drop=True)


# Columnas de fecha que se muestran en el detalle (nombre visible -> columna de Sitios)
COLS_DETALLE = {
    "Fecha TSS": 5, "TSS OK": 10, "Obra civil OK": 12, "Diseño TX": 14, "RFIC": 13,
    "Instalación": 15, "Integración": 16, "InSrv": 17,
}
# Qué columna de fecha corresponde a cada hito del Resumen
HITO_FECHA = {"TSS CARGADOS": "Fecha TSS", "TSS APROBADOS": "TSS OK",
              "OBRA CIVIL OK": "Obra civil OK", "DISEÑO TX": "Diseño TX", "RFIC-OK": "RFIC",
              "INSTALADOS": "Instalación", "INTEGRADOS": "Integración", "INSRV": "InSrv"}
ETAPAS = [  # (nombre, color) de la etapa más temprana a la más avanzada
    ("Sin TSS cargado", "#c3c2b7"), ("TSS por aprobar", "#86b6ef"),
    ("Aprobado, sin instalar", "#5598e7"), ("Instalado, sin integrar", "#256abf"),
    ("Integrado, sin InSrv", "#104281"), ("En servicio", "#1baf7a"),
]
PREFIJO_ETAPA = "Etapa · "


def a_fecha(v):
    if isinstance(v, (pd.Timestamp, datetime.datetime, datetime.date)):
        return pd.Timestamp(v)
    return pd.NaT


def asignar_etapa(det: pd.DataFrame) -> pd.Series:
    """Último hito que cumple cada sitio (cada sitio queda en una sola etapa)."""
    def etapa(r):
        if r["ok_INSRV"]:
            return ETAPAS[5][0]
        if r["ok_INTEGRADOS"]:
            return ETAPAS[4][0]
        if r["ok_INSTALADOS"]:
            return ETAPAS[3][0]
        if r["ok_TSS APROBADOS"]:
            return ETAPAS[2][0]
        if r["ok_TSS CARGADOS"]:
            return ETAPAS[1][0]
        return ETAPAS[0][0]
    return det.apply(etapa, axis=1)


def construir_detalle(raw_sitios: pd.DataFrame, territorios: list, proyecto: str,
                      criterio: str = RFIC_COLUMNA) -> pd.DataFrame:
    """Una fila por sitio del proyecto, con su territorio, fechas y si cumple cada hito."""
    s = raw_sitios.iloc[1:]
    s = s[s[COL_SITIOS["proyecto"]].astype(str).str.strip().str.upper() == _norm(proyecto)]
    mapa = {_norm(t): t for t in territorios}
    det = pd.DataFrame({
        "Sitio": s[0].astype(str).str.strip(),
        "Territorio": s[COL_SITIOS["region"]].map(
            lambda x: mapa.get(_norm(x), SIN_TERRITORIO) if pd.notna(x) else SIN_TERRITORIO),
    })
    for nombre, col in COLS_DETALLE.items():
        det[nombre] = s[col].map(a_fecha)
    for clave, col in HITO_COL.items():
        det["ok_" + clave] = True if col is None else s[col].map(es_positivo)
    if criterio == RFIC_COMBINADO:
        det["ok_RFIC-OK"] = (det["ok_TSS APROBADOS"] & det["ok_OBRA CIVIL OK"]
                             & det["ok_DISEÑO TX"])
        det["RFIC"] = det[["TSS OK", "Obra civil OK", "Diseño TX"]].max(axis=1).where(
            det["ok_RFIC-OK"])
    carga = s[COL_SITIOS["carga"]].astype(str).str.strip().str.upper()
    for clave, txt in HITO_TEXTO.items():
        det["ok_" + clave] = carga == txt
    det["Carga"] = s[COL_SITIOS["carga"]].map(lambda x: x if isinstance(x, str) else "")
    det["Estado carga"] = s[COL_SITIOS["carga"]].map(estado_carga)
    det["Autorización"] = s[3].map(lambda x: x if isinstance(x, str) else "")
    det["Scope"] = s[21].map(lambda x: x if isinstance(x, str) else "") if 21 in s.columns else ""

    det["Etapa"] = asignar_etapa(det)
    return det.reset_index(drop=True)


@st.cache_data(show_spinner="Leyendo archivo…")
def cargar(contenido: bytes, criterio: str = RFIC_COLUMNA):
    tipo = tipo_contenido(contenido)
    if tipo == "cifrado":
        raise ValueError(MENSAJE_CIFRADO)
    if tipo in ("csv", "html"):
        raise ValueError("Este archivo no es un libro de Excel. Para exports de texto o HTML "
                         "usa el modo **Lista de sitios + RF + baseline**.")
    try:
        xls = pd.ExcelFile(io.BytesIO(contenido))  # openpyxl (.xlsx) o xlrd (.xls antiguo)
    except ImportError as e:
        raise ValueError("Este es un Excel antiguo (.xls) y falta la librería 'xlrd' "
                         "(agrégala a requirements.txt) o guárdalo como .xlsx.") from e
    buscar_hoja = lambda n: next((h for h in xls.sheet_names  # noqa: E731
                                  if h.strip().lower() == n.lower()), None)
    hoja = buscar_hoja(HOJA)
    if hoja is None:
        raise ValueError(f"El archivo no tiene una pestaña llamada '{HOJA}'. "
                         f"Pestañas encontradas: {', '.join(xls.sheet_names)}")
    raw = pd.read_excel(xls, sheet_name=hoja, header=None)
    df_excel, territorios, total_col, info = parsear_resumen(raw)

    df_recalc, sin_terr, det, error_recalc = None, None, None, None
    hoja_s = buscar_hoja(HOJA_SITIOS)
    if hoja_s is None:
        error_recalc = f"No existe la pestaña '{HOJA_SITIOS}'; solo se muestra el Resumen del Excel."
    else:
        try:
            raw_s = pd.read_excel(xls, sheet_name=hoja_s, header=None)
            df_recalc, sin_terr = recalcular_desde_sitios(
                raw_s, df_excel, territorios, total_col, criterio)
            det = construir_detalle(raw_s, territorios, total_col, criterio)
        except Exception as e:  # noqa: BLE001
            error_recalc = f"No se pudo recalcular desde '{HOJA_SITIOS}': {e}"
    return df_excel, df_recalc, sin_terr, det, territorios, total_col, info, error_recalc


def buscar(df: pd.DataFrame, nombre: str):
    """Busca un hito sin importar mayúsculas/espacios."""
    for h in df.index:
        if _norm(h) == _norm(nombre):
            return h
    return None


def pct(a, b) -> float:
    return (a / b * 100) if b else 0.0


def kpi(col, etiqueta, valor, sub="", tipo="info"):
    col.markdown(
        f"""<div class="kpi {tipo}">
              <div class="lbl">{etiqueta}</div>
              <div class="val">{valor}</div>
              <div class="sub">{sub}</div>
            </div>""",
        unsafe_allow_html=True,
    )


def kpi2(col, etiqueta, valor, sub="", color="#2a78d6", barra=None, extra=""):
    """Tarjeta de indicador: borde de color, número grande y barra de avance opcional."""
    bar = (f'<div class="bar"><div style="width:{max(0, min(barra, 100)):.0f}%"></div></div>'
           if barra is not None else "")
    col.markdown(
        f'<div class="k2" style="--c:{color}"><div class="lbl">{etiqueta}</div>'
        f'<div class="val">{valor}</div><div class="sub">{sub}</div>{bar}{extra}</div>',
        unsafe_allow_html=True)


def layout_base(fig, alto=380):
    fig.update_layout(
        height=alto,
        margin=dict(l=10, r=20, t=30, b=10),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(size=13),
        hoverlabel=dict(font_size=13),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, x=0),
    )
    fig.update_xaxes(showgrid=False)
    fig.update_yaxes(gridcolor="rgba(128,128,128,.18)", zeroline=False)
    return fig



# ---------------------------------------------------------------------------
# Modo "lista de sitios + RF + baseline"
# ---------------------------------------------------------------------------
RF_REQ = ("Sitio", "Id", "MasterPlan")
BL_REQ = ("Sitio", "Territorio Comercial")
# Hito -> nombres posibles (normalizados) de la columna de RF con su fecha
HITO_RF = {
    "TSS CARGADOS": ("tss",),
    "TSS APROBADOS": ("tss ok",),
    "OBRA CIVIL OK": ("cw lista",),
    "DISEÑO TX": ("orden tx",),
    "RFIC-OK": ("rfic",),
    "INSTALADOS": ("fecha instalacion",),
    "INTEGRADOS": ("fecha integracion",),
    "INSRV": ("fecha insrv", "fecha inservice"),
}
# Hito -> columna de fecha que se muestra en el detalle
HITO_A_DETALLE = {"TSS CARGADOS": "Fecha TSS", "TSS APROBADOS": "TSS OK",
                  "OBRA CIVIL OK": "Obra civil OK", "DISEÑO TX": "Diseño TX",
                  "RFIC-OK": "RFIC", "INSTALADOS": "Instalación",
                  "INTEGRADOS": "Integración", "INSRV": "InSrv"}
ORDEN_HITOS = ["Total Sitios", "TSS Cargados", "TSS Aprobados", "Obra Civil Ok", "Diseño TX",
               "RFIC-OK", "Instalados", "Integrados", "InSrv", "CARGA NEGADOS", "COSITE"]
ORDEN_TERR = ["Bogota Oriente", "Bogota Norte", "Bogota Sur", "Bogota Occidente"]


def _plano(t) -> str:
    """Minúsculas, sin tildes y sin espacios repetidos (para comparar nombres)."""
    s = unicodedata.normalize("NFKD", str(t))
    return " ".join("".join(ch for ch in s if not unicodedata.combining(ch)).lower().split())


def mapa_cols(df: pd.DataFrame) -> dict:
    m = {}
    for c in df.columns:
        m.setdefault(_plano(c), c)
    return m


def decodificar(contenido: bytes) -> str:
    for enc in ("utf-8-sig", "latin-1"):
        try:
            return contenido.decode(enc)
        except UnicodeDecodeError:
            continue
    return contenido.decode("utf-8", errors="ignore")


def limpiar_sitios(valores) -> list:
    """Quita vacíos, encabezado y repetidos (sin importar tildes/mayúsculas)."""
    vistos, salida = set(), []
    for v in valores:
        if v is None or (isinstance(v, float) and pd.isna(v)):
            continue
        n = str(v).strip()
        k = _plano(n)
        if not n or k in ("nan", "sitio", "sitios", "nombre", "none") or k in vistos:
            continue
        vistos.add(k)
        salida.append(n)
    return salida


@st.cache_data(show_spinner=False)
def leer_lista(contenido: bytes, nombre: str) -> tuple:
    n = nombre.lower()
    if n.endswith((".xlsx", ".xlsm")):
        x = pd.ExcelFile(io.BytesIO(contenido), engine="openpyxl")
        t = pd.read_excel(x, x.sheet_names[0], header=None)
        col = 0
        fila0 = [_plano(v) for v in t.iloc[0].tolist()] if len(t) else []
        if "sitio" in fila0:
            col = fila0.index("sitio")
        return tuple(limpiar_sitios(t.iloc[:, col].tolist()))
    lineas = decodificar(contenido).splitlines()
    if n.endswith(".csv"):
        import re
        filas = [re.split(r"[;\t,]", ln) for ln in lineas]
        col = 0
        if filas and "sitio" in [_plano(c) for c in filas[0]]:
            col = [_plano(c) for c in filas[0]].index("sitio")
        return tuple(limpiar_sitios([f[col] if len(f) > col else "" for f in filas]))
    return tuple(limpiar_sitios(lineas))


def es_nokia(v) -> bool:
    """True si la celda es texto y menciona a Nokia (p. ej. «Nokia», «NOKIA»)."""
    return isinstance(v, str) and "nokia" in v.lower()


def _convertir_fechas_texto(df: pd.DataFrame) -> pd.DataFrame:
    """Los exports de texto (csv/html) traen las fechas como texto: se convierten a fecha."""
    conocidas = {n for nombres in HITO_RF.values() for n in nombres}
    for c in df.columns:
        if _plano(c) == "cw lista":
            # «Nokia» en CW Lista cuenta como obra civil lista aunque no tenga fecha
            df["__cw_nokia"] = df[c].map(es_nokia)
        if _plano(c) in conocidas:
            df[c] = pd.to_datetime(df[c], errors="coerce", dayfirst=True, format="mixed")
    return df


MENSAJE_CIFRADO = (
    "Este archivo está **protegido** (cifrado con contraseña o con una etiqueta de "
    "confidencialidad / gestión de derechos) y solo Excel con tu cuenta puede abrirlo; "
    "la app no puede leerlo así. Para usarlo: en Excel ve a *Archivo → Información → "
    "Proteger libro* (o a *Confidencialidad* en la cinta) y quita la protección, o copia las "
    "hojas que necesitas a un libro nuevo y guárdalo. También puedes usar el modo "
    "**Lista de sitios + RF + baseline**, que no necesita este archivo.")


def tipo_contenido(contenido: bytes) -> str:
    """Detecta el formato por el contenido (no por la extensión): muchos '.xls' de los
    sistemas internos son en realidad tablas HTML."""
    if contenido[:4] == b"PK\x03\x04":
        return "xlsx"
    if contenido[:4] == b"\xd0\xcf\x11\xe0":
        # Contenedor OLE: puede ser un .xls real o un libro cifrado (contraseña / IRM)
        if (b"E\x00n\x00c\x00r\x00y\x00p\x00t\x00e\x00d\x00P\x00a\x00c\x00k\x00a\x00g\x00e\x00" in contenido
                or b"D\x00R\x00M\x00E\x00n\x00c\x00r\x00y\x00p\x00t\x00e\x00d\x00" in contenido):
            return "cifrado"
        return "xls"
    muestra = decodificar(contenido[:200000]).lower()
    return "html" if ("<table" in muestra or "<html" in muestra) else "csv"


@st.cache_data(show_spinner="Leyendo archivo…")
def leer_tabla(contenido: bytes, nombre: str, hojas_pref: tuple, requeridas: tuple):
    """Lee un export (xlsx, xls, csv o tabla HTML). Busca la fila de encabezados y la hoja."""
    req = [_plano(r) for r in requeridas]

    def fila_encabezado(crudo):
        for i in range(min(15, len(crudo))):
            celdas = {_plano(c) for c in crudo.iloc[i].tolist() if pd.notna(c)}
            if all(r in celdas for r in req):
                return i
        return None

    tipo = tipo_contenido(contenido)
    if tipo == "cifrado":
        raise ValueError(MENSAJE_CIFRADO)
    if tipo in ("csv", "html"):
        if tipo == "csv":
            crudos = [pd.read_csv(io.StringIO(decodificar(contenido)), sep=None,
                                  engine="python", header=None, dtype=object)]
        else:
            try:
                tablas = pd.read_html(io.StringIO(decodificar(contenido)), header=0)
            except ImportError as e:
                raise ValueError("Falta la librería 'lxml' para leer este tipo de archivo "
                                 "(agrégala a requirements.txt).") from e
            except ValueError as e:
                raise ValueError(f"'{nombre}' no contiene ninguna tabla legible.") from e
            crudos = []
            for t in tablas:
                cab = pd.DataFrame([[str(c) for c in t.columns]])
                t = t.copy()
                t.columns = range(t.shape[1])
                crudos.append(pd.concat([cab, t.astype(object)], ignore_index=True))
        for crudo in crudos:
            i = fila_encabezado(crudo)
            if i is not None:
                df = crudo.iloc[i + 1:].copy()
                df.columns = [str(c) for c in crudo.iloc[i].tolist()]
                df = df.loc[:, ~pd.Index(df.columns).duplicated()].reset_index(drop=True)
                return _convertir_fechas_texto(df)
    else:
        try:
            x = pd.ExcelFile(io.BytesIO(contenido))
        except ImportError as e:
            raise ValueError("Este es un Excel antiguo (.xls binario) y falta la librería "
                             "'xlrd'. Guárdalo como .xlsx o agrega xlrd a requirements.txt.") from e
        pref = [_plano(h) for h in hojas_pref]
        hojas = ([h for h in x.sheet_names if _plano(h) in pref]
                 + [h for h in x.sheet_names if _plano(h) not in pref])
        for h in hojas:
            i = fila_encabezado(pd.read_excel(x, sheet_name=h, header=None, nrows=15))
            if i is not None:
                return pd.read_excel(x, sheet_name=h, header=i)
    raise ValueError(f"No encontré las columnas {', '.join(requeridas)} en '{nombre}'. "
                     "Revisa que sea el export correcto.")


@st.cache_data(show_spinner=False)
def planes_disponibles(rf_bytes: bytes, rf_nombre: str, sitios: tuple) -> list:
    rf = leer_tabla(rf_bytes, rf_nombre, ("RF",), RF_REQ)
    m = mapa_cols(rf)
    claves = {_plano(x) for x in sitios}
    mask = rf[m["sitio"]].map(_plano).isin(claves)
    vc = rf.loc[mask, m["masterplan"]].dropna().astype(str).str.strip().value_counts()
    return list(vc.index)


TIPO_CW_OK = ("nokia", "conjunta")          # «Tipo CW» que da por lista la obra civil sin fecha
TIPO_CW_NA = {"n/a", "na", "n.a", "n.a.", "n a"}


def tipo_cw_ok(v) -> bool:
    """Tipo CW Nokia, Conjunta o N/A: la obra civil no depende de una fecha de CW Lista."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return False
    t = _plano(v)
    return any(x in t for x in TIPO_CW_OK) or t in TIPO_CW_NA


def cw_nokia(r: pd.DataFrame, col, mrf: dict | None = None) -> pd.Series:
    """Trabajos que cuentan como CW Lista OK aunque no tengan fecha:
    • CW Lista dice «Nokia» (en csv/html se guardó aparte al leer), o
    • «Tipo CW» es Nokia, Conjunta o N/A."""
    if "__cw_nokia" in r.columns:
        ok = r["__cw_nokia"].fillna(False).astype(bool)
    else:
        ok = r[col].map(es_nokia)
    c_tipo = (mrf or {}).get("tipo cw")
    if c_tipo is not None and c_tipo in r.columns:
        ok = ok | r[c_tipo].map(tipo_cw_ok)
    return ok


@st.cache_data(show_spinner="Calculando…")
def procesar_archivos(rf_bytes, rf_nombre, bl_bytes, bl_nombre, sitios: tuple, planes: tuple,
                      criterio: str = RFIC_COLUMNA):
    """Arma el resumen por territorio y el detalle por sitio desde RF + baseline."""
    rf = leer_tabla(rf_bytes, rf_nombre, ("RF",), RF_REQ)
    bl = leer_tabla(bl_bytes, bl_nombre, ("baseline",), BL_REQ)
    mrf, mbl = mapa_cols(rf), mapa_cols(bl)
    claves = [_plano(x) for x in sitios]

    # Territorio de cada sitio (baseline)
    t = pd.DataFrame({"k": bl[mbl["sitio"]].map(_plano),
                      "t": bl[mbl["territorio comercial"]].map(
                          lambda x: str(x).strip() if pd.notna(x) else "")})
    t = t[t["t"] != ""].drop_duplicates("k").set_index("k")["t"]
    en_baseline = {_plano(x) for x in bl[mbl["sitio"]].dropna()}
    terr_sitio = [t.get(k, SIN_TERRITORIO) for k in claves]
    # Dueño de la estructura: «Claro» si la columna Propietario Estructura dice Claro; todo lo demás es Cosite
    col_prop = mbl.get("propietario estructura")
    if col_prop:
        _pp = pd.DataFrame({"k": bl[mbl["sitio"]].map(_plano),
                            "p": bl[col_prop].map(lambda x: str(x).strip() if pd.notna(x) and str(x).strip() else "Sin propietario")})
        dueno_sitio = _pp.drop_duplicates("k").set_index("k")["p"]
    else:
        dueno_sitio = None

    # Trabajos de RF de esos sitios y de los MasterPlan elegidos
    r = rf.copy()
    r["_k"] = r[mrf["sitio"]].map(_plano)
    r["_p"] = r[mrf["masterplan"]].astype(str).str.strip()
    r = r[r["_k"].isin(set(claves)) & r["_p"].isin(set(planes))].copy()
    n_jobs = r.groupby("_k").size()

    det = pd.DataFrame({"Sitio": list(sitios), "Territorio": terr_sitio})
    if dueno_sitio is not None:
        det["Propietario"] = [dueno_sitio.get(k, "No está en baseline") for k in claves]
    faltantes = []
    for clave_h, candidatos in HITO_RF.items():
        col = next((mrf[c] for c in candidatos if c in mrf), None)
        if col is None:
            faltantes.append(f"{HITO_A_DETALLE[clave_h]} (columna '{candidatos[0]}')")
            det["ok_" + clave_h] = False
            det[HITO_A_DETALLE[clave_h]] = pd.NaT
            continue
        f = pd.DataFrame({"_k": r["_k"], "f": r[col].map(a_fecha)})
        f["v"] = f["f"].notna()
        if clave_h == "OBRA CIVIL OK":
            f["v"] = f["v"] | cw_nokia(r, col, mrf).values
        ag = f.groupby("_k").agg(count=("v", "sum"), max=("f", "max"))
        ok = (ag["count"] == n_jobs.reindex(ag.index)) & (ag["count"] > 0)
        det["ok_" + clave_h] = [bool(ok.get(k, False)) for k in claves]
        det[HITO_A_DETALLE[clave_h]] = [ag["max"].get(k, pd.NaT) if ok.get(k, False) else pd.NaT
                                        for k in claves]
    det["ok_TOTAL SITIOS"] = True

    # Por qué una obra civil cuenta como lista sin fecha (CW Lista «Nokia» o Tipo CW Nokia/Conjunta/N/A)
    det["CW sin fecha por"] = ""
    c_cw = next((mrf[c] for c in HITO_RF["OBRA CIVIL OK"] if c in mrf), None)
    if c_cw is not None and len(r):
        sin_fecha = r[c_cw].map(a_fecha).isna()
        txt_nok = (r["__cw_nokia"].fillna(False).astype(bool) if "__cw_nokia" in r.columns
                   else r[c_cw].map(es_nokia))
        c_tipo = mrf.get("tipo cw")
        tipo_ok = r[c_tipo].map(tipo_cw_ok) if c_tipo in r.columns else pd.Series(False, index=r.index)
        motivo = pd.Series("", index=r.index)
        motivo[sin_fecha & tipo_ok] = "Tipo CW " + r.loc[sin_fecha & tipo_ok, c_tipo].astype(str).str.strip()
        motivo[sin_fecha & txt_nok] = "CW Lista Nokia"
        por_sitio = motivo.groupby(r["_k"]).agg(lambda x: ", ".join(sorted({v for v in x if v})))
        det["CW sin fecha por"] = [por_sitio.get(k, "") if det_ok else ""
                                   for k, det_ok in zip(claves, det["ok_OBRA CIVIL OK"])]

    # RFIC-OK combinado: cada trabajo debe tener fecha en TSS ok, CW Lista y Orden Tx
    if criterio == RFIC_COMBINADO:
        cols3 = [next((mrf[c] for c in HITO_RF[k] if c in mrf), None)
                 for k in ("TSS APROBADOS", "OBRA CIVIL OK", "DISEÑO TX")]
        if any(c is None for c in cols3):
            faltantes.append("RFIC combinado (falta alguna de: TSS ok, CW Lista, Orden Tx)")
            det["ok_RFIC-OK"] = False
            det["RFIC"] = pd.NaT
        else:
            f3 = pd.DataFrame({i: r[c].map(a_fecha) for i, c in enumerate(cols3)})
            v3 = f3.notna()
            v3[1] = v3[1] | cw_nokia(r, cols3[1], mrf)  # CW Lista sin fecha: Nokia / Conjunta / N/A cuenta como OK
            job_ok = v3.all(axis=1)
            tmp = pd.DataFrame({"_k": r["_k"], "ok": job_ok, "f": f3.max(axis=1).where(job_ok)})
            ag = tmp.groupby("_k").agg(n_ok=("ok", "sum"), mx=("f", "max"))
            ok = (ag["n_ok"] == n_jobs.reindex(ag.index)) & (ag["n_ok"] > 0)
            det["ok_RFIC-OK"] = [bool(ok.get(k, False)) for k in claves]
            det["RFIC"] = [ag["mx"].get(k, pd.NaT) if ok.get(k, False) else pd.NaT
                           for k in claves]

    # Carga: negado / cosite
    ccol = mrf.get("carga")
    if ccol:
        r["_c"] = r[ccol].astype(str).str.strip().str.upper()
        neg = r.assign(x=r["_c"] == "NEGADO").groupby("_k")["x"].any()
        cos = r.assign(x=r["_c"] == "COSITE").groupby("_k")["x"].any()
        primera = r.groupby("_k")[ccol].first()
        est_carga = r[ccol].map(estado_carga).groupby(r["_k"]).agg(estado_sitio)
    else:
        est_carga = pd.Series(dtype=object)
        neg = cos = pd.Series(dtype=bool)
        primera = pd.Series(dtype=object)
        faltantes.append("Carga (columna 'carga')")
    det["ok_CARGA NEGADOS"] = [bool(neg.get(k, False)) for k in claves]
    det["ok_COSITE"] = [bool(cos.get(k, False)) and not bool(neg.get(k, False)) for k in claves]
    det["Carga"] = ["Negado" if neg.get(k, False) else "Cosite" if cos.get(k, False)
                    else (str(primera.get(k, "")) if pd.notna(primera.get(k, "")) else "")
                    for k in claves]
    det["Estado carga"] = [est_carga.get(k, "Sin dato") for k in claves]
    acol = mrf.get("alcance")
    prim_a = r.groupby("_k")[acol].first() if acol else pd.Series(dtype=object)
    det["Autorización"] = [str(prim_a.get(k, "")) if pd.notna(prim_a.get(k, "")) else ""
                           for k in claves]
    det["Scope"] = ""
    det["Trabajos"] = [int(n_jobs.get(k, 0)) for k in claves]
    det["Etapa"] = asignar_etapa(det)

    # Resumen por territorio
    terrs = [x for x in ORDEN_TERR if x in set(terr_sitio)]
    terrs += sorted(x for x in set(terr_sitio) if x not in ORDEN_TERR and x != SIN_TERRITORIO)
    if SIN_TERRITORIO in set(terr_sitio):
        terrs.append(SIN_TERRITORIO)
    filas = {h: {tt: int((det["ok_" + _norm(h)] & (det["Territorio"] == tt)).sum())
                 for tt in terrs} for h in ORDEN_HITOS}
    df = pd.DataFrame.from_dict(filas, orient="index")[terrs]
    df["Total"] = df[terrs].sum(axis=1)
    df.index.name = "Hito"

    sin_terr = pd.DataFrame({
        "Sitio": [x for x, tt in zip(sitios, terr_sitio) if tt == SIN_TERRITORIO],
        "Motivo": ["No aparece en baseline" if _plano(x) not in en_baseline
                   else "En baseline, pero sin 'Territorio Comercial'"
                   for x, tt in zip(sitios, terr_sitio) if tt == SIN_TERRITORIO]})
    calidad = {
        "n_sitios": len(sitios), "n_trabajos": int(len(r)), "planes": list(planes),
        "sin_trabajos": det.loc[det["Trabajos"] == 0, ["Sitio", "Territorio"]].reset_index(drop=True),
        "faltantes": faltantes,
    }
    return df, det, sin_terr, calidad


# ---------------------------------------------------------------------------
# Detalle de sitios al hacer clic
# ---------------------------------------------------------------------------
def leer_click(evento, key):
    """Devuelve el punto clicado solo si la selección de ese gráfico cambió."""
    try:
        puntos = list(evento["selection"]["points"])
    except (KeyError, TypeError, AttributeError):
        try:
            puntos = list(evento.selection.points)
        except AttributeError:
            puntos = []
    firma = repr(puntos)
    if st.session_state.get("_firma_" + key) == firma:
        return None
    st.session_state["_firma_" + key] = firma
    return puntos[0] if puntos else None


def ir_a_detalle(prefijo, ver, territorio="Todos", modo="Cumplen"):
    """Deja el panel de abajo apuntando a lo clicado y abre una ventana emergente con la lista."""
    st.session_state[f"{prefijo}_ver"] = ver
    st.session_state[f"{prefijo}_terr"] = territorio
    st.session_state[f"{prefijo}_modo"] = modo
    try:
        ventana_sitios(ver, territorio, modo)
    except Exception as e:  # noqa: BLE001
        st.warning(f"No pude abrir la ventana emergente ({e}). La lista está en la pestaña "
                   "📋 Tabla › 🔍 Explorar sitios.")


def grafico_clic(fig, key):
    """Muestra un gráfico de Plotly que responde a clics (Streamlit >= 1.35)."""
    return st.plotly_chart(fig, use_container_width=True, on_select="rerun",
                           selection_mode="points", key=key,
                           config={"displayModeBar": False})


def leer_celda(evento, key):
    """Celda clicada en una tabla (fila, columna) solo si la selección cambió."""
    try:
        celdas = list(evento["selection"]["cells"])
    except (KeyError, TypeError, AttributeError):
        try:
            celdas = list(evento.selection.cells)
        except AttributeError:
            celdas = []
    firma = repr(celdas)
    st.session_state["_dbg_" + key] = celdas
    if st.session_state.get("_firma_" + key) == firma:
        return None
    st.session_state["_firma_" + key] = firma
    return celdas[0] if celdas else None


def tabla_clicable(objeto, key, **kw):
    """st.dataframe con selección de casillas (Streamlit >= 1.49). Si la versión instalada
    no lo soporta, se muestra la tabla normal."""
    kw_nuevo = dict(kw)
    if kw_nuevo.pop("use_container_width", False):
        kw_nuevo["width"] = "stretch"
    try:
        ev = st.dataframe(objeto, on_select="rerun", selection_mode="single-cell",
                          key=key, **kw_nuevo)
        st.session_state.pop("_sin_clic_" + key, None)
        return ev
    except Exception as e:  # noqa: BLE001
        st.session_state["_sin_clic_" + key] = str(e)
        st.dataframe(objeto, **kw)
        return None


def clic_en_tabla(evento, key, tabla, prefijo, modo):
    """Si el usuario hizo clic en una casilla, deja el detalle apuntando a ese hito/territorio."""
    celda = leer_celda(evento, key)
    if celda is None:
        return
    try:
        fila, col = celda
    except (TypeError, ValueError):
        return
    if not isinstance(fila, int) or not (0 <= fila < len(tabla)):
        return
    if col in ("Total", "% del total"):
        terr = "Todos"
    elif col in sel_terr:
        terr = col
    else:
        return
    ir_a_detalle(prefijo, tabla.index[fila], terr, modo)


@st.cache_data(show_spinner=False)
def crono_leer(contenido: bytes):
    """Lee la hoja de datos del Crono (una fila por sitio): semana del plan (LB INT), semana pronosticada
    (FC INT REAL), fecha de MOS, estado y comentario. Devuelve un DataFrame normalizado."""
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(contenido), data_only=True, read_only=True)
    for h in wb.sheetnames:
        filas = list(wb[h].iter_rows(values_only=True))
        for i, r in enumerate(filas[:15]):
            cab = [_plano(v) if v is not None else "" for v in r]
            if "sitios mod" in cab and "lb int" in cab:
                ix = {c: cab.index(c) for c in cab if c}
                def val(r_, nombre):
                    j = ix.get(nombre)
                    return r_[j] if j is not None and j < len(r_) else None
                def sem(v):
                    try:
                        return int(float(v))
                    except (TypeError, ValueError):
                        return None
                datos = []
                for r_ in filas[i + 1:]:
                    sitio = val(r_, "sitios mod")
                    if sitio is None or not str(sitio).strip():
                        continue
                    mos = val(r_, "fc mos")
                    datos.append({
                        "Sitio": str(sitio).strip(), "Plan (semana)": sem(val(r_, "lb int")),
                        "Pronóstico (semana)": sem(val(r_, "fc int real")),
                        "MOS pronosticado": mos.date() if isinstance(mos, datetime.datetime) else None,
                        "Estado": str(val(r_, "gap rftool") or "").strip(),
                        "Propietario": str(val(r_, "propietario") or "").strip(),
                        "Comentario": str(val(r_, "comentario") or "").strip()})
                if datos:
                    return pd.DataFrame(datos)
    raise ValueError("No encontré la tabla del Crono (columnas «Sitios MOD» y «LB INT»).")


def _lista_crono(ver):
    """Sitios del Plan de una semana según el Crono. ver = «SPI · plan::49»."""
    sem = int(ver[len(PREFIJO_SPI):].partition("::")[2])
    d = crono_df[crono_df["Plan (semana)"] == sem].copy()
    def situacion(r):
        p, f = r["Plan (semana)"], r["Pronóstico (semana)"]
        if f is None or pd.isna(f):
            return "Sin pronóstico"
        f = int(f)
        return ("Se mantiene en W%d" % p) if f == p else (f"Se adelantó a W{f}" if f < p else f"Se atrasó a W{f}")
    d["Situación"] = d.apply(situacion, axis=1)
    d["_orden"] = d["Pronóstico (semana)"].fillna(99)
    d["MOS pronosticado"] = d["MOS pronosticado"].map(lambda v: "" if v is None or pd.isna(v) else v.strftime("%d/%m/%Y"))
    d["Pronóstico (semana)"] = d["Pronóstico (semana)"].map(lambda v: "" if pd.isna(v) else f"W{int(v)}")
    d["Plan (semana)"] = d["Plan (semana)"].map(lambda v: f"W{int(v)}")
    d = d[["Sitio", "Plan (semana)", "Pronóstico (semana)", "Situación", "MOS pronosticado",
           "Estado", "Propietario", "Comentario", "_orden"]].sort_values(["_orden", "Sitio"]).drop(columns="_orden")
    return d, f"SPI · Plan W{sem} (según el Crono)", None


def obtener_lista(ver, terr_sel, modo):
    """Sitios que cumplen (o no) un hito en un territorio. Devuelve (tabla, título, col_fecha)."""
    if ver.startswith(PREFIJO_SPI) and crono_df is not None:
        return _lista_crono(ver)
    es_etapa = ver.startswith(PREFIJO_ETAPA)
    es_total = _norm(ver) == "TOTAL SITIOS"
    d = det[det["Territorio"].isin(sel_terr)]
    if terr_sel != "Todos":
        d = d[d["Territorio"] == terr_sel]
    col_fecha = None
    if es_etapa:
        d = d[d["Etapa"] == ver[len(PREFIJO_ETAPA):]]
        titulo_lista = ver
    elif ver.startswith(PREFIJO_CARGA):
        d = d[d["Estado carga"] == ver[len(PREFIJO_CARGA):]]
        titulo_lista = ver
    elif ver.startswith(PREFIJO_PRES):
        clave_p, _, sub_p = ver[len(PREFIJO_PRES):].partition("::")
        inc = st.session_state.get("_pres_incluir")
        if inc and "Caja presentación" in d.columns:
            d = d[d["Caja presentación"].isin(inc)]
        if clave_p in ("RFIC OK", "RFIC NOK"):
            d = d[d["Bloque RFIC"] == clave_p]
        elif clave_p != "Meta":
            d = d[d["Caja presentación"] == clave_p]
        if clave_p in CAJAS_CLARO_COSITE or clave_p in CLAVES_ABAJO:
            _cc = claro_o_cosite(d)
            # La columna muestra de quién es la estructura (ATC, UniRed, Claro...); el filtro usa Claro/Cosite
            d = d.assign(**{"Claro / Cosite": d["Propietario"] if "Propietario" in d.columns else _cc})
            if sub_p in ("Claro", "Cosite"):
                d = d[_cc.reindex(d.index) == sub_p]
        titulo_lista = PREFIJO_PRES + clave_p + (f" · {sub_p}" if sub_p else "")
    else:
        clave = _norm(ver)
        if "ok_" + clave in d.columns:
            mask = d["ok_" + clave]
            if not es_total:
                d = d[mask] if modo == "Cumplen" else d[~mask]
        col_fecha = HITO_FECHA.get(clave)
        titulo_lista = ver if es_total else f"{ver} · {modo.lower()}"

    columnas = ["Sitio", "Territorio", "Etapa"]
    if "Claro / Cosite" in d.columns:
        if "Propietario" in d.columns:
            d = d.rename(columns={"Claro / Cosite": "Propietario estructura"})
            columnas.append("Propietario estructura")
        else:
            columnas.append("Claro / Cosite")
    if "Trabajos" in d.columns:
        columnas.append("Trabajos")
    if col_fecha:
        columnas.append(col_fecha)
    columnas += [c for c in COLS_DETALLE if c != col_fecha]
    columnas += [c for c in ("CW sin fecha por", "Carga", "Autorización", "Scope")
                 if c in d.columns and (d[c].astype(str).str.strip() != "").any()]
    d = d[columnas].sort_values(["Territorio", "Sitio"])
    return d, titulo_lista, col_fecha


def config_columnas(col_fecha):
    cfg = {c: st.column_config.DateColumn(c, format="DD/MM/YYYY") for c in COLS_DETALLE}
    if col_fecha:
        cfg[col_fecha] = st.column_config.DateColumn(f"⭐ {col_fecha}", format="DD/MM/YYYY")
    return cfg


def excel_bytes(tabla, hoja="Datos", titulo=None, indice=False, destacar=None):
    """Excel ordenado (con caché: no se vuelve a armar en cada clic si la tabla no cambió)."""
    return _excel_bytes_cache(tabla, hoja, titulo, indice,
                              tuple(sorted(destacar)) if destacar else None)


@st.cache_data(show_spinner=False)
def _excel_bytes_cache(tabla, hoja, titulo, indice, destacar_t):
    """Excel ordenado: título, encabezado azul, filtros, columnas ajustadas y fechas dd/mm/aaaa."""
    destacar = set(destacar_t) if destacar_t else None
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    t = tabla.reset_index() if indice else tabla.copy()
    for c in t.columns:  # fechas sin hora y sin NaT
        if pd.api.types.is_datetime64_any_dtype(t[c]):
            t[c] = t[c].dt.date.where(t[c].notna(), None)
    fila0 = 3 if titulo else 1
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        t.to_excel(w, sheet_name=hoja[:31], index=False, startrow=fila0 - 1)
        ws = w.sheets[hoja[:31]]
        linea = Side(style="thin", color="D9D9D9")
        borde = Border(left=linea, right=linea, top=linea, bottom=linea)
        if titulo:
            ws.cell(1, 1, titulo).font = Font(bold=True, size=14, color="1F3864")
            ws.cell(2, 1, f"Generado el {datetime.date.today():%d/%m/%Y}").font = Font(
                italic=True, size=9, color="7F7F7F")
        for j, col in enumerate(t.columns, start=1):
            h = ws.cell(fila0, j)
            h.font = Font(bold=True, color="FFFFFF")
            h.fill = PatternFill("solid", fgColor="2A78D6")
            h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            h.border = borde
            ancho = max([len(str(col))] + [len(str(x)) for x in t[col].head(500)
                                            if x is not None and not pd.isna(x)])
            ws.column_dimensions[get_column_letter(j)].width = min(max(ancho + 3, 10), 45)
            for i in range(len(t)):
                c = ws.cell(fila0 + 1 + i, j)
                c.border = borde
                if isinstance(c.value, (datetime.date, datetime.datetime)):
                    c.number_format = "DD/MM/YYYY"
                    c.alignment = Alignment(horizontal="center")
                elif isinstance(c.value, (int, float)):
                    c.alignment = Alignment(horizontal="center")
                    if isinstance(c.value, float):
                        c.number_format = "0.0"
                if i % 2 == 1:
                    c.fill = PatternFill("solid", fgColor="F3F7FC")
        if destacar:  # {(fila_0, columna_nombre)} en amarillo
            pos = {c: j for j, c in enumerate(t.columns, start=1)}
            for i, cn in destacar:
                if cn in pos:
                    ws.cell(fila0 + 1 + i, pos[cn]).fill = PatternFill("solid", fgColor="EDA100")
        ws.row_dimensions[fila0].height = 30
        ws.freeze_panes = ws.cell(fila0 + 1, 2 if indice else 1)
        if len(t):
            ws.auto_filter.ref = f"A{fila0}:{get_column_letter(len(t.columns))}{fila0 + len(t)}"
        ws.sheet_view.showGridLines = False
    return buf.getvalue()


XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def boton_excel(d, titulo_lista, terr_sel, key):
    nombre = "".join(ch if ch.isalnum() else "_" for ch in titulo_lista + "_" + terr_sel)
    sub = titulo_lista + ("" if terr_sel == "Todos" else f" · {terr_sel}")
    args = ("⬇️ Descargar lista (Excel)",
            excel_bytes(d, "Sitios", f"Sitios · {sub} ({len(d)})"))
    kw = dict(file_name=f"sitios_{nombre}.xlsx", mime=XLSX_MIME, key=key)
    try:
        st.download_button(*args, on_click="ignore", **kw)  # sin recargar la página
    except TypeError:
        st.download_button(*args, **kw)


@st.dialog("Sitios", width="large")
def ventana_sitios(ver, terr_sel, modo):
    """Ventana emergente con los sitios detrás de la casilla o barra clicada."""
    if det is None:
        return
    d, titulo_lista, col_fecha = obtener_lista(ver, terr_sel, modo)
    st.markdown(f"**{len(d):,} sitio(s)** · {titulo_lista}"
                + ("" if terr_sel == "Todos" else f" · {terr_sel}"))
    if d.empty:
        st.info("No hay sitios con esa condición.")
        return
    st.dataframe(d, hide_index=True, width="stretch", column_config=config_columnas(col_fecha),
                 height=min(38 + 35 * len(d), 420))
    boton_excel(d, titulo_lista, terr_sel, "dlg_dl")


def panel_detalle(prefijo):
    if det is None:
        return
    with st.container(border=True):
        st.markdown('<p class="panel-t">🔍 Sitios detrás de cada número</p>'
                    '<p class="panel-s">Al hacer clic en una barra o casilla se abre una ventana '
                    'con la lista. Aquí abajo también puedes elegir qué ver.</p>',
                    unsafe_allow_html=True)
        opciones_ver = list(df.index) + [PREFIJO_ETAPA + e for e, _ in ETAPAS] + [PREFIJO_CARGA + e for e in ORDEN_CARGA]
        opciones_terr = ["Todos"] + [t for t in sel_terr]
        for k, ops in ((f"{prefijo}_ver", opciones_ver), (f"{prefijo}_terr", opciones_terr)):
            if st.session_state.get(k) not in ops:
                st.session_state[k] = ops[0]
        if st.session_state.get(f"{prefijo}_modo") not in ("Cumplen", "Pendientes"):
            st.session_state[f"{prefijo}_modo"] = "Cumplen"

        c1, c2, c3 = st.columns([3, 2, 2])
        ver = c1.selectbox("Ver", opciones_ver, key=f"{prefijo}_ver")
        terr_sel = c2.selectbox("Territorio", opciones_terr, key=f"{prefijo}_terr")
        es_etapa = ver.startswith((PREFIJO_ETAPA, PREFIJO_CARGA, PREFIJO_PRES))
        es_total = _norm(ver) == "TOTAL SITIOS"
        modo = c3.radio("Mostrar", ["Cumplen", "Pendientes"], key=f"{prefijo}_modo",
                        horizontal=True, disabled=es_etapa or es_total,
                        help="Cumplen: sitios que ya tienen el hito. Pendientes: los que no.")

        d, titulo_lista, col_fecha = obtener_lista(ver, terr_sel, modo)
        st.markdown(f"**{len(d):,} sitio(s)** · {titulo_lista}"
                    + ("" if terr_sel == "Todos" else f" · {terr_sel}"))
        if fuente == FUENTE_EXCEL and not modo_arch:
            st.caption("La lista sale de la pestaña Sitios con el cálculo corregido; puede "
                       "diferir del Resumen del Excel en las celdas con error.")
        if d.empty:
            st.info("No hay sitios con esa condición.")
            return
        st.dataframe(d, hide_index=True, use_container_width=True,
                     column_config=config_columnas(col_fecha),
                     height=min(38 + 35 * len(d), 460))
        boton_excel(d, titulo_lista, terr_sel, f"{prefijo}_dl")


# ---------------------------------------------------------------------------
# Datos publicados: quien administra sube los archivos una vez y los demás solo ven
# ---------------------------------------------------------------------------
DIR_PUB = Path(__file__).parent / "datos_publicados"
RUTA_GH = "datos_publicados"


@st.cache_resource
def _memoria_pub() -> dict:
    return {}


class ArchivoPub:
    """Archivo publicado, con la misma interfaz que un archivo subido (name, getvalue)."""

    def __init__(self, nombre, datos):
        self.name, self._d = nombre, datos

    def getvalue(self):
        return self._d


def _ahora() -> str:
    return datetime.datetime.now(ZoneInfo("America/Bogota")).strftime("%d/%m/%Y %H:%M")


# --- GitHub como almacén (rama aparte: no reinicia la app al guardar) -----------------
def _secreto(nombre, defecto=None):
    """Lee un secreto de Streamlit Cloud o, si no hay, de variables de entorno (Render, etc.)."""
    try:
        v = st.secrets.get(nombre)
        if v:
            return v
    except Exception:  # noqa: BLE001
        pass
    return os.environ.get(nombre) or defecto


def gh_cfg():
    """Configuración de GitHub desde los Secrets o variables de entorno; None si no está configurado."""
    tok, repo = _secreto("GITHUB_TOKEN"), _secreto("GITHUB_REPO")
    if not tok or not repo:
        return None
    return {"token": tok, "repo": repo, "rama": _secreto("GITHUB_RAMA_DATOS", "datos"),
            "api": _secreto("GITHUB_API", "https://api.github.com")}


def _gh(cfg, metodo, ruta, crudo=False, **kw):
    import requests
    h = {"Authorization": f"Bearer {cfg['token']}", "X-GitHub-Api-Version": "2022-11-28",
         "Accept": "application/vnd.github.raw+json" if crudo else "application/vnd.github+json"}
    return requests.request(metodo, f"{cfg['api']}/repos/{cfg['repo']}/{ruta}", headers=h,
                            timeout=120, **kw)


def gh_leer(cfg, ruta):
    r = _gh(cfg, "GET", f"contents/{ruta}", crudo=True, params={"ref": cfg["rama"]})
    if r.status_code == 404:
        return None
    r.raise_for_status()
    return r.content


def gh_asegurar_rama(cfg):
    r = _gh(cfg, "GET", f"git/ref/heads/{cfg['rama']}")
    if r.status_code == 200:
        return
    base = _gh(cfg, "GET", "").json().get("default_branch", "main")
    sha = _gh(cfg, "GET", f"git/ref/heads/{base}").json()["object"]["sha"]
    _gh(cfg, "POST", "git/refs", json={"ref": f"refs/heads/{cfg['rama']}", "sha": sha}
        ).raise_for_status()


def gh_escribir(cfg, ruta, datos: bytes, mensaje: str):
    r = _gh(cfg, "GET", f"contents/{ruta}", params={"ref": cfg["rama"]})
    cuerpo = {"message": mensaje, "content": base64.b64encode(datos).decode(),
              "branch": cfg["rama"]}
    if r.status_code == 200:
        cuerpo["sha"] = r.json().get("sha")
    _gh(cfg, "PUT", f"contents/{ruta}", json=cuerpo).raise_for_status()


def _decodificar_pub(b: bytes) -> str:
    try:
        return b.decode("utf-8-sig")
    except UnicodeDecodeError:
        return b.decode("latin-1")


def pub_meta() -> dict:
    import time
    mem = _memoria_pub()
    cfg = gh_cfg()
    if cfg:
        if time.time() - mem.get("_t", 0) > 20:  # se refresca desde GitHub cada 20 s
            try:
                crudo = gh_leer(cfg, f"{RUTA_GH}/meta.json")
                mem["meta"] = json.loads(crudo) if crudo else {}
            except Exception:  # noqa: BLE001
                mem.setdefault("meta", {})
            mem["_t"] = time.time()
        return mem.get("meta", {})
    if "meta" in mem:
        return mem["meta"]
    try:
        meta = json.loads((DIR_PUB / "meta.json").read_text(encoding="utf-8"))
    except Exception:  # noqa: BLE001
        meta = {}
    return meta


def pub_archivo(clave):
    meta = pub_meta()
    nombre = meta.get("archivos", {}).get(clave)
    if not nombre:
        return None
    mem = _memoria_pub()
    version = f"{meta.get('publicado', '')}|{meta.get('versiones', {}).get(clave, '')}|{nombre}"
    guardado = mem.get("f_" + clave)
    if guardado and guardado[0] == version:
        return ArchivoPub(nombre, guardado[1])
    datos = None
    cfg = gh_cfg()
    try:
        if cfg:
            datos = gh_leer(cfg, f"{RUTA_GH}/{nombre}")
        else:
            datos = mem.get(clave) or (DIR_PUB / nombre).read_bytes()
    except Exception:  # noqa: BLE001
        datos = None
    if datos is None:
        return None
    mem["f_" + clave] = (version, datos)
    return ArchivoPub(nombre, datos)


ETIQ_ARCHIVO = {"sitios": "Lista de sitios", "rf": "Reporte RF", "baseline": "Baseline",
                "spi": "SPI semanal", "crono": "Cronograma (Crono)", "concepto": "Concepto TSS pendientes"}
ORDEN_ARCHIVO = ["rf", "baseline", "sitios", "spi", "crono", "concepto"]


def _edad_dias(texto):
    """Días transcurridos desde una fecha 'dd/mm/aaaa hh:mm' (hora de Bogotá); None si no se entiende."""
    try:
        f = datetime.datetime.strptime(str(texto).strip(), "%d/%m/%Y %H:%M")
    except ValueError:
        return None
    ahora = datetime.datetime.now(ZoneInfo("America/Bogota")).replace(tzinfo=None)
    return max((ahora - f).total_seconds() / 86400, 0)


def fechas_archivos():
    """Una fila por archivo publicado: etiqueta, nombre, fecha del archivo en el PC y fecha en que se subió."""
    meta = pub_meta()
    arch, org, sub = meta.get("archivos", {}), meta.get("origen", {}), meta.get("subidos", {})
    filas = []
    for clave in sorted(arch, key=lambda c: (ORDEN_ARCHIVO.index(c) if c in ORDEN_ARCHIVO else 99, c)):
        o = org.get(clave, {})
        subido = sub.get(clave) or meta.get("publicado") or "—"
        fecha = o.get("modificado") or subido
        dias = _edad_dias(fecha)
        filas.append({"clave": clave, "etiqueta": ETIQ_ARCHIVO.get(clave, clave),
                      "archivo": o.get("archivo") or arch[clave], "fecha": fecha,
                      "subido": subido, "dias": dias})
    return filas


def texto_edad(dias):
    if dias is None:
        return ""
    if dias < 1 / 24:
        return "hace minutos"
    if dias < 1:
        return f"hace {int(dias * 24)} h"
    return f"hace {int(dias)} día(s)"


def marca_vigencia(dias, limite=2):
    return "⚠️" if dias is not None and dias >= limite else "✅"


def pub_guardar(entradas: dict, extra: dict):
    """entradas: {clave: (nombre_original, bytes)}. Con GitHub configurado se guarda allí
    (queda permanente); si no, en memoria y en disco (se pierde al reiniciar la app)."""
    import hashlib
    mem = _memoria_pub()
    meta = json.loads(json.dumps(pub_meta())) if pub_meta() else {}
    meta.setdefault("archivos", {})
    meta.setdefault("versiones", {})
    meta.setdefault("subidos", {})
    cfg = gh_cfg()
    aviso = None
    if cfg:
        try:
            gh_asegurar_rama(cfg)
        except Exception as e:  # noqa: BLE001
            return f"No pude preparar la rama de datos en GitHub: {e}"
    else:
        try:
            DIR_PUB.mkdir(exist_ok=True)
        except Exception as e:  # noqa: BLE001
            aviso = str(e)
    for clave, (nombre, datos) in entradas.items():
        guardado = f"{clave}{Path(nombre).suffix.lower() or '.dat'}"
        meta["archivos"][clave] = guardado
        meta["versiones"][clave] = hashlib.sha1(datos).hexdigest()[:10]
        meta["subidos"][clave] = _ahora()
        if clave == "sitios":
            meta["sitios_manual"] = True   # el agente no debe pisar la lista guardada desde la app
        meta.setdefault("origen", {}).pop(clave, None)   # subido a mano: no hay fecha de archivo del PC
        try:
            if cfg:
                gh_escribir(cfg, f"{RUTA_GH}/{guardado}", datos, f"Datos publicados: {guardado}")
            else:
                (DIR_PUB / guardado).write_bytes(datos)
        except Exception as e:  # noqa: BLE001
            aviso = f"{guardado}: {e}"
    meta.update(extra)
    meta["publicado"] = _ahora()
    for clave in entradas:
        mem.pop("f_" + clave, None)
        mem[clave] = entradas[clave][1]
    mem["meta"] = meta
    mem["_t"] = __import__("time").time()
    texto = json.dumps(meta, ensure_ascii=False, indent=1).encode("utf-8")
    try:
        if cfg:
            gh_escribir(cfg, f"{RUTA_GH}/meta.json", texto, "Datos publicados")
        else:
            (DIR_PUB / "meta.json").write_bytes(texto)
    except Exception as e:  # noqa: BLE001
        aviso = str(e)
    return aviso


def pub_borrar():
    mem = _memoria_pub()
    cfg = gh_cfg()
    if cfg:
        try:
            gh_escribir(cfg, f"{RUTA_GH}/meta.json", b"{}", "Datos publicados quitados")
        except Exception:  # noqa: BLE001
            pass
    else:
        for nombre in list(pub_meta().get("archivos", {}).values()) + ["meta.json"]:
            try:
                (DIR_PUB / nombre).unlink()
            except Exception:  # noqa: BLE001
                pass
    mem.clear()
    mem["meta"] = {}
    mem["_t"] = __import__("time").time()


def solicitar_actualizacion():
    """Pide al computador (agente_pc.py) que suba los archivos más recientes y espera la
    respuesta. Solo con GitHub configurado."""
    import time
    import uuid
    cfg = gh_cfg()
    sid = uuid.uuid4().hex[:10]
    try:
        gh_asegurar_rama(cfg)
        gh_escribir(cfg, f"{RUTA_GH}/solicitud.json",
                    json.dumps({"id": sid, "hora": _ahora()}).encode("utf-8"),
                    "Solicitud de actualización")
    except Exception as e:  # noqa: BLE001
        st.error(f"No pude enviar la solicitud: {e}")
        return
    espera = 180
    barra = st.progress(0.0, text="Pidiendo los datos al computador…")
    t0 = time.time()
    while time.time() - t0 < espera:
        time.sleep(5)
        try:
            crudo = gh_leer(cfg, f"{RUTA_GH}/meta.json")
            meta = json.loads(crudo) if crudo else {}
        except Exception:  # noqa: BLE001
            meta = {}
        if meta.get("solicitud") == sid:
            mem = _memoria_pub()
            for k in [k for k in mem if str(k).startswith("f_")]:
                mem.pop(k)
            mem["meta"], mem["_t"] = meta, time.time()
            barra.progress(1.0, text="Datos actualizados.")
            st.rerun()
        barra.progress(min((time.time() - t0) / espera, 0.99),
                       text="Esperando que el computador envíe los archivos…")
    barra.empty()
    st.warning("El computador no respondió en 3 minutos. Revisa que esté encendido y con el "
               "agente abierto. Mientras tanto se muestran los últimos datos publicados.")


def pub_zip() -> bytes:
    """Paquete con la carpeta datos_publicados (con caché por fecha de publicación)."""
    return _pub_zip_cache(str(pub_meta().get("publicado", "")))


@st.cache_data(show_spinner=False)
def _pub_zip_cache(version: str) -> bytes:
    """Paquete con la carpeta datos_publicados para subirla a GitHub y que no se pierda."""
    buf = io.BytesIO()
    meta = pub_meta()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for clave, nombre in meta.get("archivos", {}).items():
            f = pub_archivo(clave)
            if f is not None:
                z.writestr(f"datos_publicados/{nombre}", f.getvalue())
        z.writestr("datos_publicados/meta.json", json.dumps(meta, ensure_ascii=False, indent=1))
    return buf.getvalue()


def es_administrador() -> bool:
    """Sin ADMIN_PASSWORD en los Secrets, todos pueden publicar. Con clave, solo quien la sepa."""
    clave = _secreto("ADMIN_PASSWORD")
    if not clave:
        return True
    if st.session_state.get("_admin_ok"):
        return True
    with st.sidebar.expander("🔐 Administrador"):
        intento = st.text_input("Clave", type="password", key="clave_admin")
        if intento and intento == clave:
            st.session_state["_admin_ok"] = True
            st.rerun()
        elif intento:
            st.error("Clave incorrecta.")
    return False


def bloque_publicar(entradas: dict, extra: dict):
    """Respaldo de los datos guardados (solo administradores). Los archivos de RF, baseline, SPI y
    Concepto TSS los actualiza el agente del computador; la lista de sitios se guarda con el botón
    «Guardar sitios»."""
    with st.sidebar:
        meta = pub_meta()
        if meta.get("archivos"):
            st.header("📦 Respaldo")
            st.download_button(
                "⬇️ Paquete para GitHub (.zip)", pub_zip(), file_name="datos_publicados.zip",
                mime="application/zip", key="dl_pub_zip",
                help="Descomprime y sube la carpeta datos_publicados a tu repositorio de GitHub: "
                     "así la información se conserva aunque la app se reinicie.")


# ---------------------------------------------------------------------------
# Pantalla aparte: Concepto TSS
# ---------------------------------------------------------------------------
CT_SIN_TERR = "Sin territorio"
CT_ORDEN_AREA = ["RF", "Obra Civil", "Implementacion"]
CT_COLS_SALIDA = ["Sitio", "Días hábiles", "Área sin concepto", "Territorio"]
CT_AZUL_XL = "0070C0"     # encabezado, igual al del Excel de referencia
CT_ZEBRA_XL = "DDEBF7"


# ---------------------------------------------------------------------------
# Lectura de archivos (xlsx, xls real, csv o tabla HTML disfrazada de .xls)
# ---------------------------------------------------------------------------
def _ct_decodificar(b: bytes) -> str:
    for enc in ("utf-8-sig", "latin-1"):
        try:
            return b.decode(enc)
        except UnicodeDecodeError:
            continue
    return b.decode("utf-8", errors="ignore")


@st.cache_data(show_spinner="Leyendo archivo…")
def ct_leer(contenido: bytes, nombre: str, requeridas: tuple) -> pd.DataFrame:
    req = [_plano(r) for r in requeridas]

    def cumple(cols):
        c = {_plano(x) for x in cols}
        return all(r in c for r in req)

    if contenido[:4] == b"\xd0\xcf\x11\xe0" and (
            b"E\x00n\x00c\x00r\x00y\x00p\x00t\x00e\x00d\x00P\x00a\x00c\x00k\x00a\x00g\x00e\x00"
            in contenido):
        raise ValueError("El archivo está protegido con contraseña o permisos. Guárdalo sin "
                         "protección o súbelo como export directo del sistema.")
    if contenido[:4] == b"PK\x03\x04" or contenido[:4] == b"\xd0\xcf\x11\xe0":
        x = pd.ExcelFile(io.BytesIO(contenido))
        for h in x.sheet_names:
            crudo = pd.read_excel(x, sheet_name=h, header=None, nrows=15)
            for i in range(len(crudo)):
                if cumple([c for c in crudo.iloc[i].tolist() if pd.notna(c)]):
                    return pd.read_excel(x, sheet_name=h, header=i)
    else:
        texto = _ct_decodificar(contenido)
        if "<table" in texto[:200000].lower():
            for t in pd.read_html(io.StringIO(texto), header=0):
                if cumple(t.columns):
                    return t
        else:
            t = pd.read_csv(io.StringIO(texto), sep=None, engine="python")
            if cumple(t.columns):
                return t
    raise ValueError(f"No encontré las columnas {', '.join(requeridas)} en '{nombre}'. "
                     "Revisa que sea el reporte correcto.")


def ct_col(df, nombre):
    m = {_plano(c): c for c in df.columns}
    return m.get(_plano(nombre))


# ---------------------------------------------------------------------------
# Procesamiento
# ---------------------------------------------------------------------------
def ct_dias_habiles(desde: pd.Series, hasta: datetime.date) -> pd.Series:
    """Igual que =DIAS.LAB(fecha; AHORA()) - 1 del Excel: lunes a viernes, ambos días incluidos."""
    d = desde.dt.normalize()
    ok = d.notna()
    salida = pd.Series(np.nan, index=desde.index)
    fin = np.datetime64(hasta) + np.timedelta64(1, "D")
    salida[ok] = np.busday_count(d[ok].values.astype("datetime64[D]"), fin) - 1
    return salida.clip(lower=0)


def ct_procesar(rep: pd.DataFrame, base: pd.DataFrame | None, region: str, corte: datetime.date,
             solo_fuera: bool):
    c_reg, c_sit = ct_col(rep, "Region"), ct_col(rep, "Sitio")
    c_dia, c_area = ct_col(rep, "Dia TSS"), ct_col(rep, "Area sin concepto")
    d = rep[[c_reg, c_sit, c_dia, c_area]].copy()
    d.columns = ["Region", "Sitio", "Dia TSS", "Área sin concepto"]
    d = d.dropna(subset=["Sitio"])
    d["Sitio"] = d["Sitio"].astype(str).str.strip()
    d["Área sin concepto"] = d["Área sin concepto"].astype(str).str.strip()
    if region != "Todas":
        d = d[d["Region"].map(_plano) == _plano(region)]
    d["_f"] = pd.to_datetime(d["Dia TSS"], dayfirst=True, format="mixed", errors="coerce")
    d["Días hábiles"] = ct_dias_habiles(d["_f"], corte)
    n_filas = len(d)
    # Un solo registro por sitio y área: se queda el más antiguo (más días)
    d["_k"] = d["Sitio"].map(_plano)  # "Rb" y "RB" son el mismo sitio
    d = (d.sort_values("Días hábiles", ascending=False, na_position="last")
          .drop_duplicates(["_k", "Área sin concepto"]))
    if solo_fuera:
        d = d[d["Días hábiles"] > 5]
    if base is not None:
        cs, ct = ct_col(base, "Sitio"), ct_col(base, "Territorio Comercial")
        mp = (base[[cs, ct]].dropna(subset=[cs]).assign(k=lambda x: x[cs].map(_plano))
              .drop_duplicates("k").set_index("k")[ct])
        d["Territorio"] = d["_k"].map(mp).fillna(CT_SIN_TERR)
        nombre = (base[[cs]].dropna().assign(k=lambda x: x[cs].map(_plano))
                  .drop_duplicates("k").set_index("k")[cs])
        d["Sitio"] = d["_k"].map(nombre).fillna(d["Sitio"])  # escritura oficial del baseline
    else:
        d["Territorio"] = ""
    orden = {a: i for i, a in enumerate(CT_ORDEN_AREA)}
    d["_o"] = d["Área sin concepto"].map(lambda a: orden.get(a, 99))
    d = d.sort_values(["_o", "Días hábiles", "Sitio"], ascending=[True, False, True])
    d["Días hábiles"] = d["Días hábiles"].fillna(0).astype(int)
    return d[CT_COLS_SALIDA].reset_index(drop=True), n_filas


# ---------------------------------------------------------------------------
# Salidas: Excel e imagen
# ---------------------------------------------------------------------------
def ct_excel_bytes(tabla: pd.DataFrame, titulo: str) -> bytes:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        tabla.to_excel(w, sheet_name="Concepto TSS", index=False, startrow=2)
        ws = w.sheets["Concepto TSS"]
        ws.cell(1, 1, titulo).font = Font(bold=True, size=14, color="1F3864")
        linea = Side(style="thin", color="BFBFBF")
        borde = Border(left=linea, right=linea, top=linea, bottom=linea)
        for j, c in enumerate(tabla.columns, start=1):
            h = ws.cell(3, j)
            h.font = Font(bold=True, color="FFFFFF")
            h.fill = PatternFill("solid", fgColor=CT_AZUL_XL)
            h.alignment = Alignment(horizontal="center", vertical="center")
            h.border = borde
            ancho = max([len(str(c))] + [len(str(x)) for x in tabla[c]])
            ws.column_dimensions[get_column_letter(j)].width = min(max(ancho + 4, 12), 45)
            for i in range(len(tabla)):
                cel = ws.cell(4 + i, j)
                cel.border = borde
                cel.alignment = Alignment(
                    horizontal="right" if c == "Días hábiles" else
                    "center" if c == "Territorio" else "left", vertical="center")
                if i % 2 == 0:
                    cel.fill = PatternFill("solid", fgColor=CT_ZEBRA_XL)
        ws.row_dimensions[3].height = 22
        ws.freeze_panes = "A4"
        if len(tabla):
            ws.auto_filter.ref = f"A3:{get_column_letter(len(tabla.columns))}{3 + len(tabla)}"
        ws.sheet_view.showGridLines = False
    return buf.getvalue()


def _ct_fuente(tam: int, negrita: bool = False):
    import os

    import matplotlib
    from PIL import ImageFont
    base = os.path.join(matplotlib.get_data_path(), "fonts", "ttf")
    candidatos = (
        ["/usr/share/fonts/truetype/crosextra/Carlito-Bold.ttf",
         "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
         os.path.join(base, "DejaVuSans-Bold.ttf")] if negrita else
        ["/usr/share/fonts/truetype/crosextra/Carlito-Regular.ttf",
         "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
         os.path.join(base, "DejaVuSans.ttf")])
    for ruta in candidatos:
        if os.path.exists(ruta):
            return ImageFont.truetype(ruta, tam)
    return ImageFont.load_default()


CT_ANCHO_COL = {"Sitio": 430, "Días hábiles": 250, "Área sin concepto": 300, "Territorio": 310}


def ct_imagen_tabla(tabla: pd.DataFrame, titulo: str | None = None) -> bytes:
    """Tabla estilo Excel (encabezado azul, filas alternadas) como PNG para WhatsApp."""
    from PIL import Image, ImageDraw
    cols = list(tabla.columns)
    anchos = [CT_ANCHO_COL.get(c, 300) for c in cols]
    alto_fila, alto_enc = 58, 62
    alto_tit = 76 if titulo else 0
    ancho = sum(anchos)
    img = Image.new("RGB", (ancho, alto_tit + alto_enc + alto_fila * len(tabla) + 2), "white")
    d = ImageDraw.Draw(img)
    f_enc, f_txt, f_tit = _ct_fuente(28, True), _ct_fuente(27), _ct_fuente(38, True)
    if titulo:
        d.text((16, alto_tit // 2), titulo, font=f_tit, fill=(31, 56, 100), anchor="lm")
    y0 = alto_tit
    d.rectangle((0, y0, ancho, y0 + alto_enc), fill=(0, 112, 192))
    x = 0
    for nombre, w in zip(cols, anchos):
        d.text((x + w // 2 - 14, y0 + alto_enc // 2), nombre, font=f_enc, fill="white", anchor="mm")
        bx = x + w - 44  # botón de filtro, como en Excel
        d.rectangle((bx, y0 + 16, bx + 30, y0 + 46), fill=(240, 240, 240), outline=(190, 190, 190))
        d.polygon([(bx + 8, y0 + 27), (bx + 22, y0 + 27), (bx + 15, y0 + 37)], fill=(60, 60, 60))
        x += w
    for i, fila in enumerate(tabla.itertuples(index=False)):
        y = y0 + alto_enc + i * alto_fila
        d.rectangle((0, y, ancho, y + alto_fila), fill=(221, 235, 247) if i % 2 == 0 else "white")
        d.line((0, y + alto_fila, ancho, y + alto_fila), fill=(200, 215, 230), width=1)
        x = 0
        for nombre, valor, w in zip(cols, fila, anchos):
            txt = str(valor)
            cy = y + alto_fila // 2
            if nombre == "Días hábiles":
                d.text((x + w - 96, cy), txt, font=f_txt, fill="black", anchor="rm")
            elif nombre == "Sitio":
                d.text((x + 12, cy), txt, font=f_txt, fill="black", anchor="lm")
            else:
                d.text((x + w // 2, cy), txt, font=f_txt, fill="black", anchor="mm")
            x += w
    buf = io.BytesIO()
    img.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


def ct_boton_copiar(png: bytes):
    """Botón que copia la imagen al portapapeles para pegarla directo en WhatsApp."""
    try:
        import streamlit.components.v1 as components
        b64 = base64.b64encode(png).decode()
        components.html(
            """<style>button{font:14px sans-serif;padding:7px 14px;border:1px solid #bbb;
            border-radius:8px;background:#fff;cursor:pointer}button:hover{background:#f3f3f3}
            span{font:13px sans-serif;margin-left:10px;color:#444}</style>
            <button id="b">📋 Copiar imagen</button><span id="m"></span>
            <script>
            var b64="%s", m=document.getElementById('m');
            document.getElementById('b').onclick=async function(){
              try{
                var bin=atob(b64), u=new Uint8Array(bin.length);
                for(var i=0;i<bin.length;i++)u[i]=bin.charCodeAt(i);
                await navigator.clipboard.write([new ClipboardItem({'image/png':
                  new Blob([u],{type:'image/png'})})]);
                m.textContent='Copiada. Pégala en WhatsApp con Ctrl+V';
              }catch(e){
                m.textContent='No se pudo copiar aquí: clic derecho en la imagen → Copiar imagen';
              }
            };
            </script>""" % b64, height=46)
    except Exception:  # noqa: BLE001
        st.caption("Clic derecho sobre la imagen → Copiar imagen.")


def ct_tabla_html(tabla: pd.DataFrame) -> str:
    """Tabla HTML (texto seleccionable) para copiar y pegar en Excel."""
    import html as _h
    th = "".join(f"<th>{_h.escape(str(c))}</th>" for c in tabla.columns)
    filas = "".join("<tr>" + "".join(f"<td>{_h.escape(str(v))}</td>" for v in f) + "</tr>"
                    for f in tabla.itertuples(index=False))
    return (f"<table class='ctx'><thead><tr>{th}</tr></thead><tbody>{filas}</tbody></table>")


def ct_texto_whatsapp(tabla: pd.DataFrame, area: str) -> str:
    """Versión en texto con formato de WhatsApp (negrita y monoespaciado)."""
    cols = [c for c in tabla.columns if c != "Área sin concepto"]
    filas = [[str(v) for v in f] for f in tabla[cols].itertuples(index=False)]
    w = [max(len(c), *(len(f[i]) for f in filas)) for i, c in enumerate(cols)]
    lin = lambda f: "  ".join(x.ljust(w[i]) for i, x in enumerate(f)).rstrip()  # noqa: E731
    return f"*{area}*\n```\n" + "\n".join([lin(cols)] + [lin(f) for f in filas]) + "\n```"


def pantalla_concepto_tss():
    """Pantalla aparte: Concepto TSS pendiente por sitio y área."""
    st.title("📨 Concepto TSS · sitios pendientes por área")
    st.caption("Sube el reporte de Concepto TSS: se filtra la región, queda un solo registro por "
               "sitio y área, y se generan el Excel y la imagen para WhatsApp.")

    meta_p = pub_meta()
    hay_pub = "concepto" in meta_p.get("archivos", {})
    f_rep = f_bl = None
    if ES_ADMIN or not hay_pub:
        c1, c2 = st.columns(2)
        f_rep = c1.file_uploader("1 · Reporte Concepto TSS (.xls, .xlsx, .csv, .htm, .html)",
                                 type=["xls", "xlsx", "csv", "htm", "html"], key="ct_rep")
        f_bl = c2.file_uploader("2 · Baseline (para el territorio, opcional; .xls, .htm, .html…)",
                                type=["xls", "xlsx", "csv", "htm", "html"], key="ct_bl",
                                help="Se usa solo para poner el territorio comercial de cada sitio.")
    subido_rep, subido_bl = f_rep, f_bl
    f_rep = f_rep or pub_archivo("concepto")
    f_bl = f_bl or pub_archivo("baseline")
    if hay_pub and f_rep is not None and subido_rep is None:
        st.caption(f"📢 Reporte publicado el {meta_p.get('publicado', '—')}"
                   + (" · puedes subir uno nuevo para verlo." if ES_ADMIN else "."))
    if not f_rep:
        st.info("Sube el reporte de Concepto TSS para empezar." if ES_ADMIN or not hay_pub
                else "Todavía no hay un reporte publicado.")
        st.stop()

    try:
        rep = ct_leer(f_rep.getvalue(), f_rep.name, ("Region", "Sitio", "Dia TSS", "Area sin concepto"))
    except Exception as e:  # noqa: BLE001
        st.error(str(e))
        st.stop()
    base = None
    if f_bl:
        try:
            base = ct_leer(f_bl.getvalue(), f_bl.name, ("Sitio", "Territorio Comercial"))
        except Exception as e:  # noqa: BLE001
            st.warning(f"No pude leer el baseline: {e}. Sigo sin territorio.")

    regiones = sorted(rep[ct_col(rep, "Region")].dropna().astype(str).str.strip().unique())
    hoy = datetime.datetime.now(ZoneInfo("America/Bogota")).date()
    o1, o2, o3 = st.columns([2, 2, 3])
    region = o1.selectbox("Región", ["Todas"] + regiones,
                          index=(regiones.index("Centro") + 1) if "Centro" in regiones else 0)
    corte = o2.date_input("Fecha de corte", hoy, help="Los días hábiles se cuentan hasta esta fecha.")
    solo_fuera = o3.checkbox("Solo fuera de ventana (más de 5 días hábiles)", value=False)
    c_tit = st.checkbox("Agregar la fecha de corte al título", value=False)
    c_tit_img = st.checkbox("Escribir también el título dentro de la imagen", value=True, key="c_tit_img")
    por_img = st.slider("Filas por imagen", 10, 60, 30, help="Si hay más filas, se parte en varias "
                                                             "imágenes para que se lean bien en WhatsApp.")

    tabla, n_filas = ct_procesar(rep, base, region, corte, solo_fuera)
    if tabla.empty:
        st.warning("No hay sitios con esa selección.")
        st.stop()
    if base is None:
        tabla = tabla.drop(columns=["Territorio"])

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Sitios únicos", f"{tabla['Sitio'].nunique():,}")
    k2.metric("Registros (sitio + área)", f"{len(tabla):,}", help=f"Había {n_filas:,} filas en el reporte.")
    k3.metric("Fuera de ventana (>5 días)", f"{int((tabla['Días hábiles'] > 5).sum()):,}")
    k4.metric("Máx. días hábiles", f"{int(tabla['Días hábiles'].max())}")

    por_area = tabla["Área sin concepto"].value_counts()
    st.caption("Por área: " + " · ".join(f"**{a}** {int(n)}" for a, n in
                                          por_area.reindex([a for a in CT_ORDEN_AREA if a in por_area.index]
                                                           + [a for a in por_area.index if a not in CT_ORDEN_AREA]).items()))

    if ES_ADMIN and (subido_rep is not None or subido_bl is not None):
        ent = {}
        if subido_rep is not None:
            ent["concepto"] = (subido_rep.name, subido_rep.getvalue())
        if subido_bl is not None:
            ent["baseline"] = (subido_bl.name, subido_bl.getvalue())
        bloque_publicar(ent, {})
    elif ES_ADMIN and hay_pub:
        bloque_publicar({}, {})

    titulo = f"Concepto TSS · {region} · {corte:%d/%m/%Y}"
    areas = ([a for a in CT_ORDEN_AREA if a in por_area.index]
             + [a for a in por_area.index if a not in CT_ORDEN_AREA])

    st.subheader("Para pegar en WhatsApp")
    st.caption("Cada área tiene su título en texto y su imagen. En WhatsApp pega primero la imagen "
               "(Ctrl+V) y en el cuadro de comentario pega el título. Así el título sale en negrita.")
    for area in areas:
        sub = tabla[tabla["Área sin concepto"] == area].drop(columns=["Área sin concepto"])
        partes = [sub.iloc[i:i + por_img] for i in range(0, len(sub), por_img)]
        for n, parte in enumerate(partes, start=1):
            t_txt = f"*{area}*" + (f" · {corte:%d/%m/%Y}" if c_tit else "")
            if len(partes) > 1:
                t_txt += f" ({n}/{len(partes)})"
            st.code(t_txt, language=None)
            png = ct_imagen_tabla(parte, t_txt.replace("*", "") if c_tit_img else None)
            st.image(png, width=560)
            b1, b2 = st.columns([3, 2])
            with b1:
                ct_boton_copiar(png)
            b2.download_button("⬇️ Descargar PNG", png, file_name=f"concepto_tss_{_plano(area).replace(' ', '_')}_{n}.png",
                               mime="image/png", key=f"png_{_plano(area)}_{n}")

    with st.expander("📋 Ver como tabla (para copiar y pegar en Excel)"):
        st.markdown("<style>table.ctx{border-collapse:collapse;width:100%;font-size:14px}"
                    "table.ctx th{background:#0070c0;color:#fff;padding:6px 10px;text-align:center}"
                    "table.ctx td{padding:5px 10px;text-align:center;color:#111}"
                    "table.ctx td:first-child,table.ctx th:first-child{text-align:left}"
                    "table.ctx tr:nth-child(even) td{background:#ddebf7}"
                    "table.ctx tr:nth-child(odd) td{background:#fff}</style>", unsafe_allow_html=True)
        for area in areas:
            sub = tabla[tabla["Área sin concepto"] == area].drop(columns=["Área sin concepto"])
            st.markdown(f"**{area}** · {len(sub)} sitios")
            st.markdown(ct_tabla_html(sub), unsafe_allow_html=True)

    with st.expander("💬 Versión en texto para WhatsApp"):
        st.caption("Con el ícono de copiar de la esquina. WhatsApp muestra el área en negrita y la "
                   "tabla en letra monoespaciada.")
        for area in areas:
            st.code(ct_texto_whatsapp(tabla[tabla["Área sin concepto"] == area], area), language=None)

    st.subheader("Descargas")
    st.download_button("⬇️ Descargar Excel", ct_excel_bytes(tabla, titulo),
                       file_name=f"concepto_tss_{_plano(region).replace(' ', '_')}_{corte:%Y%m%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ---------------------------------------------------------------------------
# Interfaz
# ---------------------------------------------------------------------------
PANTALLA_DASH = "📊 Dashboard Modernización"
PANTALLA_TSS = "📨 Concepto TSS"
def _ir_a_pantalla(p):
    st.session_state["pantalla"] = p


if st.session_state.get("pantalla") not in (PANTALLA_DASH, PANTALLA_TSS):
    st.session_state["pantalla"] = PANTALLA_DASH
with st.sidebar:
    # Selector de pantalla: dos botones grandes; el de la pantalla activa va resaltado en color
    st.markdown("""<style>
    .st-key-nav_dash button,.st-key-nav_tss button{
        min-height:3.6rem;border-radius:16px;border:2px solid rgba(128,128,128,.40);
        transition:transform .08s,box-shadow .15s}
    .st-key-nav_dash button p,.st-key-nav_tss button p{
        font-size:1.2rem !important;font-weight:800 !important;letter-spacing:.2px}
    .st-key-nav_dash button:hover,.st-key-nav_tss button:hover{
        transform:translateY(-1px);box-shadow:0 4px 12px rgba(0,0,0,.18)}
    /* pantalla activa: azul claro */
    .st-key-nav_dash button[kind="primary"],.st-key-nav_tss button[kind="primary"],
    .st-key-nav_dash button[data-testid="stBaseButton-primary"],
    .st-key-nav_tss button[data-testid="stBaseButton-primary"]{
        background:#d6eaff !important;border:2px solid #4a9be8 !important;
        box-shadow:0 4px 12px rgba(74,155,232,.40)}
    .st-key-nav_dash button[kind="primary"] p,.st-key-nav_tss button[kind="primary"] p,
    .st-key-nav_dash button[data-testid="stBaseButton-primary"] p,
    .st-key-nav_tss button[data-testid="stBaseButton-primary"] p{color:#0b3a66 !important}
    /* pantalla no activa: blanco con borde gris */
    .st-key-nav_dash button[kind="secondary"],.st-key-nav_tss button[kind="secondary"],
    .st-key-nav_dash button[data-testid="stBaseButton-secondary"],
    .st-key-nav_tss button[data-testid="stBaseButton-secondary"]{background:#ffffff}
    </style>""", unsafe_allow_html=True)
    _activa = st.session_state["pantalla"]
    for _p, _k in ((PANTALLA_DASH, "nav_dash"), (PANTALLA_TSS, "nav_tss")):
        st.button(("✔  " if _p == _activa else "") + _p, key=_k, width="stretch",
                  type="primary" if _p == _activa else "secondary",
                  on_click=_ir_a_pantalla, args=(_p,))
    pantalla = st.session_state["pantalla"]
ES_ADMIN = es_administrador()
SIT_PC = "📁 Archivo del PC (Excel/CSV)"
SIT_PEGAR = "✍️ Agregar sitios por nombre"


def _sitios_guardados_actuales():
    sp = pub_archivo("sitios")
    if sp is None:
        return []
    try:
        return limpiar_sitios(list(leer_lista(sp.getvalue(), sp.name)))
    except Exception:  # noqa: BLE001
        return []


def cb_guardar_sitios():
    """Suma los nombres pegados a la lista guardada (se ejecuta al pulsar el botón)."""
    guardados = _sitios_guardados_actuales()
    pegados = limpiar_sitios(st.session_state.get("txt_sitios", "").splitlines())
    union = limpiar_sitios(guardados + pegados)
    aviso = pub_guardar({"sitios": ("sitios.txt", "\n".join(union).encode("utf-8"))}, {})
    st.session_state["txt_sitios"] = ""
    st.session_state["_sit_flash"] = (f"Guardé {len(union) - len(guardados)} sitio(s) nuevo(s). "
                                      f"La lista guardada ahora tiene {len(union)}."
                                      + (f" (Aviso: {aviso})" if aviso else ""))


BORRAR_ELEGIDOS = "Solo los que elija"
BORRAR_TODOS = "Todos los sitios guardados"


def cb_quitar_sitios():
    """Borra de la lista guardada los sitios elegidos, o todos (con confirmación)."""
    guardados = _sitios_guardados_actuales()
    if st.session_state.get("sit_borrar_modo") == BORRAR_TODOS:
        if not st.session_state.get("sit_borrar_conf"):
            return
        quedan = []
    else:
        quitar = {_plano(x) for x in st.session_state.get("sit_quitar", [])}
        quedan = [x for x in guardados if _plano(x) not in quitar]
    aviso = pub_guardar({"sitios": ("sitios.txt", "\n".join(quedan).encode("utf-8"))}, {})
    st.session_state["sit_quitar"] = []
    st.session_state["sit_borrar_conf"] = False
    st.session_state["_sit_flash"] = (f"Borré {len(guardados) - len(quedan)} sitio(s). "
                                      f"La lista guardada ahora tiene {len(quedan)}."
                                      + (f" (Aviso: {aviso})" if aviso else ""))


_AGENTE = bool(gh_cfg() and str(_secreto("AGENTE_PC", "")).strip().lower() in ("1", "true", "si", "sí", "yes"))
with st.sidebar:
    _clic_actualizar = False
    if _AGENTE:
        _clic_actualizar = st.button("🔄 Actualizar datos desde el computador",
                                     key="btn_actualizar", width="stretch", type="primary",
                                     help="Le pide al computador de quien administra la app que "
                                          "envíe los archivos más recientes. Tarda 1 o 2 minutos.")
        _ult = pub_meta().get("publicado")
        if _ult:
            st.caption(f"Última actualización: {_ult}")
    _fa = fechas_archivos()
    if _fa:
        st.markdown("**🕒 Fecha de los archivos**")
        for _f in _fa:
            st.markdown(f"{marca_vigencia(_f['dias'])} **{_f['etiqueta']}** · {_f['fecha']}  \n"
                        f"<span style='opacity:.65;font-size:.8em'>{_f['archivo']}"
                        f"{' · ' + texto_edad(_f['dias']) if _f['dias'] is not None else ''}"
                        f"</span>", unsafe_allow_html=True)
        st.caption("⚠️ = el archivo tiene 2 días o más. «Fecha» es la del archivo en el computador "
                   "de quien administra; «Última actualización» es cuándo se envió a la app.")
if _clic_actualizar:
    # Si hay nombres pegados, se guardan en la lista y el cuadro queda vacío para los siguientes
    if st.session_state.get("fuente_sitios") == SIT_PEGAR and st.session_state.get("txt_sitios", "").strip():
        cb_guardar_sitios()
    solicitar_actualizacion()
if pantalla == PANTALLA_TSS:
    pantalla_concepto_tss()
    st.stop()

MODO_ARCHIVOS = "Lista de sitios + RF + baseline"
MODO_EXCEL = "Excel completo de control"
FUENTE_RECALC = "Recalculado (corregido)"
FUENTE_EXCEL = "Resumen del Excel"

_pub = pub_meta()
_arch_pub = _pub.get("archivos", {})
_hay_pub = bool(_arch_pub)
_mostrar_carg = ES_ADMIN or not _hay_pub
with st.sidebar:
    st.header("📂 Datos")
    if _mostrar_carg:
        _modos = [MODO_ARCHIVOS, MODO_EXCEL]
        modo = st.radio("¿Qué vas a subir?", _modos, key="modo_carga",
                        index=1 if _pub.get("modo") == "excel" else 0)
    else:
        modo = MODO_EXCEL if _pub.get("modo") == "excel" else MODO_ARCHIVOS
    modo_arch = modo == MODO_ARCHIVOS
    f_sitios = f_rf = f_bl = archivo = None
    txt_sitios = ""
    proyecto, region_txt = _pub.get("proyecto", "MODERNIZACION_2026"), _pub.get("region", "R4")
    if _hay_pub:
        st.caption(f"📢 Datos publicados el {_pub.get('publicado', '—')}"
                   + (". Si subes archivos nuevos, se usan en vez de los publicados."
                      if ES_ADMIN else "."))
    fuente_sitios = SIT_PC
    _sit_guardados = []
    if modo_arch:
        _sit_pub = "sitios" in _arch_pub
        if _sit_pub:
            try:
                _sp0 = pub_archivo("sitios")
                _sit_guardados = (limpiar_sitios(list(leer_lista(_sp0.getvalue(), _sp0.name)))
                                  if _sp0 is not None else [])
            except Exception:  # noqa: BLE001
                _sit_guardados = []
        st.markdown("""<style>
        .st-key-fuente_sitios{border:2px solid #4f9cf0;border-radius:14px;padding:.6rem .8rem .5rem;
            background:rgba(79,156,240,.10);margin:.2rem 0 .6rem}
        .st-key-fuente_sitios > div > label p,.st-key-fuente_sitios [data-testid="stWidgetLabel"] p{
            font-weight:800;font-size:1.02rem}
        .st-key-fuente_sitios [role="radiogroup"] label{padding:.35rem .5rem;border-radius:10px;
            border:1px solid transparent}
        .st-key-fuente_sitios [role="radiogroup"] label p{font-size:1.02rem;font-weight:600}
        .st-key-fuente_sitios [role="radiogroup"] label:has(input:checked){
            background:rgba(79,156,240,.30);border-color:#4f9cf0}
        .st-key-fuente_sitios [role="radiogroup"] label:has(input:checked) p{font-weight:800}
        </style>""", unsafe_allow_html=True)
        fuente_sitios = st.radio(
            "1 · ¿De dónde salen los sitios?", [SIT_PC, SIT_PEGAR], key="fuente_sitios",
            index=1,   # siempre inicia en «Agregar sitios por nombre»
            help="• Lista guardada: los sitios que ya quedaron guardados en la app (o un archivo del PC "
                 "si eres administrador). No hay que volver a pegarlos.\n"
                 "• Agregar sitios: pega los nombres nuevos. La app te dice cuáles ya estaban y cuáles "
                 "no, los suma a la lista guardada y puedes guardarlos.")
        _flash = st.session_state.pop("_sit_flash", None)
        if _flash:
            st.success(_flash)
        if fuente_sitios == SIT_PEGAR:
            st.text_area("Pega los nombres (uno por línea)", height=120, key="txt_sitios")
            txt_sitios = st.session_state.get("txt_sitios", "")
            _pegados = limpiar_sitios(txt_sitios.splitlines())
            _claves_g = {_plano(x) for x in _sit_guardados}
            _nuevos_sit = [x for x in _pegados if _plano(x) not in _claves_g]
            if _sit_guardados:
                st.caption(f"📋 Lista guardada: {len(_sit_guardados)} sitios.")
            if _pegados:
                st.caption(f"Pegaste {len(_pegados)}: {len(_pegados) - len(_nuevos_sit)} ya estaban · "
                           f"**{len(_nuevos_sit)} nuevos**. Los nuevos ya cuentan en el tablero.")
                if _nuevos_sit:
                    with st.expander(f"Ver los {len(_nuevos_sit)} nuevos"):
                        st.write(", ".join(_nuevos_sit))
            elif not _sit_guardados:
                st.caption("Pega los nombres para empezar.")
            st.button("📢 Guardar sitios", key="btn_guardar_sit", on_click=cb_guardar_sitios,
                      width="stretch", disabled=not _pegados,
                      help="Suma a la lista guardada los nombres pegados que no estaban y deja el "
                           "cuadro vacío para los siguientes. No toca los demás datos. "
                           "Se activa cuando hay nombres pegados.")
        elif _mostrar_carg:
            f_sitios = st.file_uploader("Lista de sitios (.csv, .txt, .xlsx)",
                                        type=["csv", "txt", "xlsx", "xlsm"], key="up_sitios")
            if _sit_pub and f_sitios is None:
                st.caption(f"Se usa la lista guardada ({len(_sit_guardados)} sitios).")
        elif _sit_pub:
            st.caption(f"Se usa la lista guardada ({len(_sit_guardados)} sitios).")
        else:
            st.warning("No hay una lista de sitios guardada. Elige «Agregar sitios» y pega los nombres.")
        if _sit_guardados and modo_arch:
            with st.expander("🗑️ Borrar sitios"):
                _modo_b = st.radio("¿Qué quieres borrar?", [BORRAR_ELEGIDOS, BORRAR_TODOS],
                                   key="sit_borrar_modo")
                if _modo_b == BORRAR_TODOS:
                    _ok_b = st.checkbox(f"Sí, borrar los {len(_sit_guardados)} sitios guardados",
                                        key="sit_borrar_conf")
                else:
                    st.multiselect("Sitios a borrar", _sit_guardados, key="sit_quitar")
                    _ok_b = bool(st.session_state.get("sit_quitar"))
                st.button("🗑️ Borrar sitios", key="btn_quitar_sit", on_click=cb_quitar_sitios,
                          width="stretch", disabled=not _ok_b)
    if modo_arch and _mostrar_carg:
        f_rf = st.file_uploader("2 · Export de RF (.xls, .xlsx, .csv, .htm, .html)",
                                type=["xlsx", "xlsm", "xls", "csv", "htm", "html"], key="up_rf")
        f_bl = st.file_uploader("3 · Export de baseline (.xls, .xlsx, .csv, .htm, .html)",
                                type=["xlsx", "xlsm", "xls", "csv", "htm", "html"], key="up_bl")
        proyecto = st.text_input("Nombre del proyecto", proyecto, key="proy")
        region_txt = st.text_input("Región", region_txt, key="reg")
        if not _hay_pub:
            st.caption("Los archivos no se guardan en ningún lado; solo se procesan en esta "
                       "sesión, salvo que los publiques.")
    elif not modo_arch and _mostrar_carg:
        archivo = st.file_uploader("Sube el control (.xlsx)", type=["xlsx", "xlsm"])
        st.caption("Se lee la pestaña **Resumen** y se recalcula desde **Sitios**.")
    f_spi = None
    if _mostrar_carg:
        f_spi = st.file_uploader("SPI semanal · cuadro de la presentación (.xlsx, opcional)",
                                 type=["xlsx", "xlsm"], key="up_spi",
                                 help="Excel del SPI (hoja «MOD 2026»). En la pestaña Presentación se "
                                      "muestra solo la regional Centro y el mes actual.")

    f_crono = None
    if _mostrar_carg:
        f_crono = st.file_uploader("Crono · sitios del Plan del SPI (.xlsx, opcional)",
                                   type=["xlsx", "xlsm"], key="up_crono",
                                   help="Excel «Crono centro» (hoja Data con Sitios MOD, LB INT y FC INT REAL). "
                                        "Al hacer clic en el Plan de una semana del cuadro SPI se ven sus sitios.")

_spi_subido = f_spi
f_spi = f_spi or pub_archivo("spi")
_ent_spi = {"spi": (_spi_subido.name, _spi_subido.getvalue())} if _spi_subido is not None else {}
_crono_subido = f_crono if "f_crono" in globals() else None
f_crono = _crono_subido or pub_archivo("crono")
if _crono_subido is not None:
    _ent_spi["crono"] = (_crono_subido.name, _crono_subido.getvalue())
if f_crono is not None:
    try:
        crono_df = crono_leer(f_crono.getvalue())
    except Exception as e:  # noqa: BLE001
        crono_df = None
        st.sidebar.warning(f"No pude leer el Crono: {e}")

with st.sidebar:
    st.header("⚙️ Criterio de RFIC-OK")
    criterio_rfic = st.radio(
        "RFIC-OK se cuenta cuando…", [RFIC_COMBINADO, RFIC_COLUMNA], key="criterio_rfic",
        help="• TSS ok + CW Lista + Orden Tx con fecha: el sitio cuenta cuando todos sus "
             "trabajos tienen fecha en esas tres columnas de RF.\n"
             "• Fecha en la columna RFIC: el criterio anterior.\n"
             "No aplica a la vista «Resumen del Excel», que muestra los valores tal cual.")

_t1, _t2 = st.columns([4, 1], vertical_alignment="center")
_t1.title("📡 Dashboard Resumen · Modernización")
presentacion = _t2.toggle("🎞️ Modo presentación", key="presentacion",
                          help="Oculta la barra lateral, las ayudas y los botones para "
                               "proyectar o capturar el tablero.")
_fa_top = fechas_archivos()
if _fa_top:
    st.caption("🕒 Archivos: " + " · ".join(
        f"{marca_vigencia(f['dias'])} {f['etiqueta']} {f['fecha']}" for f in _fa_top))
if presentacion:
    st.markdown("<style>[data-testid='stSidebar'],[data-testid='stSidebarCollapsedControl'],"
                "[data-testid='collapsedControl'],[data-testid='stHeader'],header"
                "{display:none !important}.block-container{padding-top:1rem;"
                "max-width:100%;padding-left:2rem;padding-right:2rem}</style>", unsafe_allow_html=True)


def pista(texto):
    """Ayuda breve que no se muestra en modo presentación."""
    if not presentacion:
        st.caption(texto)



df_excel = sin_terr = det = calidad = error_recalc = None
diferencias = []

if modo_arch:
    _subidos = {"rf": f_rf, "baseline": f_bl}
    if fuente_sitios == SIT_PEGAR:
        sitios = limpiar_sitios(list(_sit_guardados) + txt_sitios.splitlines())
    else:
        sitios = limpiar_sitios(list(leer_lista(f_sitios.getvalue(), f_sitios.name))) if f_sitios else []
        if not sitios and pub_archivo("sitios") is not None:
            _sp = pub_archivo("sitios")
            sitios = limpiar_sitios(list(leer_lista(_sp.getvalue(), _sp.name)))
    f_rf = f_rf or pub_archivo("rf")
    f_bl = f_bl or pub_archivo("baseline")
    if not (f_rf and f_bl and sitios):
        faltan = [n for n, ok in (("la lista de sitios" if fuente_sitios == SIT_PC
                                   else "los nombres de los sitios (pégalos)", bool(sitios)),
                                  ("el export de RF", bool(f_rf)),
                                  ("el export de baseline", bool(f_bl))) if not ok]
        st.info("Para empezar sube " + ", ".join(faltan) + " en la barra lateral.")
        st.stop()
    with st.sidebar:
        st.caption(f"✅ {len(sitios)} sitios en la lista"
                   + (" (guardada + pegados)" if fuente_sitios == SIT_PEGAR else " (lista guardada)"))
    try:
        planes_disp = planes_disponibles(f_rf.getvalue(), f_rf.name, tuple(sitios))
    except Exception as e:  # noqa: BLE001
        st.error(f"No se pudo leer RF: {e}")
        st.stop()
    if not planes_disp:
        st.error("Ninguno de los sitios de la lista aparece en el export de RF. "
                 "Revisa que los nombres coincidan con la columna Sitio de RF.")
        st.stop()
    with st.sidebar:
        st.header("🗂️ Trabajos a contar")
        planes_sel = st.multiselect(
            "MasterPlan incluidos", planes_disp,
            default=[p for p in planes_disp if "modern" in _plano(p)] or planes_disp,
            key="planes", help="Solo los trabajos de estos MasterPlan cuentan. Un sitio cumple "
                               "un hito cuando todos sus trabajos tienen fecha.")
    if not planes_sel:
        st.warning("Elige al menos un MasterPlan.")
        st.stop()
    try:
        df_recalc, det, sin_terr, calidad = procesar_archivos(
            f_rf.getvalue(), f_rf.name, f_bl.getvalue(), f_bl.name,
            tuple(sitios), tuple(planes_sel), criterio_rfic)
    except Exception as e:  # noqa: BLE001
        st.error(f"No se pudo procesar: {e}")
        st.stop()
    if ES_ADMIN:
        _ent = {k: (v.name, v.getvalue()) for k, v in _subidos.items() if v is not None}
        if f_sitios is not None or (fuente_sitios == SIT_PEGAR and txt_sitios.strip()) or not _hay_pub:
            _ent["sitios"] = ("sitios.txt", "\n".join(sitios).encode("utf-8"))
        _ent.update(_ent_spi)
        bloque_publicar(_ent, {"modo": "archivos", "proyecto": proyecto, "region": region_txt})
    total_col = proyecto.strip() or "Proyecto"
    info = {"region": region_txt.strip() or "—", "total_col": total_col, "ref_encabezado": None}
    terr_excel = [c for c in df_recalc.columns if c != "Total"]
    fuente = FUENTE_RECALC
    origen = "lista de sitios + RF + baseline"
else:
    _archivo_subido = archivo
    archivo = archivo or pub_archivo("control")
    if archivo is None:
        st.info("Sube el archivo de control en la barra lateral para ver el resumen.")
        st.stop()
    if ES_ADMIN:
        _ent_x = {"control": (archivo.name, archivo.getvalue())} if _archivo_subido is not None else {}
        _ent_x.update(_ent_spi)
        bloque_publicar(_ent_x, {"modo": "excel"})
    try:
        df_excel, df_recalc, sin_terr, det, terr_excel, total_col, info, error_recalc = cargar(archivo.getvalue(), criterio_rfic)
    except Exception as e:  # noqa: BLE001
        st.error(f"No se pudo leer el archivo: {e}")
        st.stop()

    with st.sidebar:
        st.header("🧮 Fuente de datos")
        if df_recalc is not None:
            fuente = st.radio("Mostrar", [FUENTE_RECALC, FUENTE_EXCEL], index=0,
                              help="Recalculado: cuenta los sitios directamente en la pestaña "
                                   "Sitios con las mismas reglas del Resumen, sin los errores "
                                   "de fórmula. Resumen del Excel: los valores tal cual.")
        else:
            fuente = FUENTE_EXCEL
            st.warning(error_recalc)
    origen = f"`{archivo.name}`"

if fuente == FUENTE_RECALC:
    df = df_recalc
    territorios = [c for c in df.columns if c != "Total"]
else:
    df = df_excel
    territorios = terr_excel

# ---- Comparación Excel vs recalculado ---------------------------------------
if df_excel is not None and df_recalc is not None:
    for h in df_excel.index:
        for t in terr_excel:
            a, b = int(df_excel.loc[h, t]), int(df_recalc.loc[h, t])
            if a != b:
                diferencias.append({"Hito": h, "Columna": t, "Excel": a, "Recalculado": b})
        if SIN_TERRITORIO in df_recalc.columns and df_recalc.loc[h, SIN_TERRITORIO]:
            diferencias.append({"Hito": h, "Columna": SIN_TERRITORIO, "Excel": 0,
                                "Recalculado": int(df_recalc.loc[h, SIN_TERRITORIO])})
        a, b = int(df_excel.loc[h, "Total archivo"]), int(df_recalc.loc[h, "Total"])
        if a != b:
            diferencias.append({"Hito": h, "Columna": "Total", "Excel": a, "Recalculado": b})

st.caption(f"Región **{info['region']}** · Proyecto **{total_col}** · "
           + (f"Fuente: **{origen}**" if modo_arch else f"Fuente: **{fuente}** · Archivo: {origen}")
           + (" · RFIC-OK = TSS ok + CW Lista + Orden Tx" if criterio_rfic == RFIC_COMBINADO
              and fuente == FUENTE_RECALC else ""))

# Filtro de territorios
with st.sidebar:
    st.header("🔎 Filtros")
    sel_terr = st.multiselect("Territorios", territorios, default=territorios,
                              key=f"terr_{fuente}")
if not sel_terr:
    st.warning("Selecciona al menos un territorio.")
    st.stop()

color_terr = {t: COLORES_TERRITORIO[i % len(COLORES_TERRITORIO)]
              for i, t in enumerate(terr_excel)}  # color fijo por territorio
color_terr[SIN_TERRITORIO] = GRIS
dfv = df[sel_terr].copy()
dfv["Total"] = dfv.sum(axis=1)

h_total = buscar(df, "Total Sitios")
h_insrv = buscar(df, "InSrv")
h_inst = buscar(df, "Instalados")
h_tss = buscar(df, "TSS Aprobados")
h_neg = buscar(df, "CARGA NEGADOS")
h_cos = buscar(df, "COSITE")

total = int(dfv.loc[h_total, "Total"]) if h_total else 0
v = lambda h: int(dfv.loc[h, "Total"]) if h else 0  # noqa: E731

# ---- Alertas de calidad de datos ----------------------------------------
alertas = []
if fuente == FUENTE_EXCEL and set(sel_terr) == set(territorios):
    dif = df[df["Total archivo"] != df["Total"]]
    for h, r in dif.iterrows():
        alertas.append(f"**{h}**: el total del archivo ({r['Total archivo']}) no coincide "
                       f"con la suma de territorios ({r['Total']}).")
if fuente == FUENTE_EXCEL and diferencias:
    alertas.append(f"Hay **{len(diferencias)}** celda(s) del Resumen del Excel con errores de "
                   f"fórmula. Cambia a *{FUENTE_RECALC}* o mira la pestaña 🔧 Correcciones.")
if fuente == FUENTE_RECALC and SIN_TERRITORIO in df.columns:
    alertas.append(("Hay sitios sin territorio en baseline" if modo_arch
                    else "Hay sitios del proyecto sin región en la pestaña Sitios")
                   + f"; se muestran en la columna **{SIN_TERRITORIO}** "
                   "(detalle en la última pestaña).")
if modo_arch and calidad is not None:
    if len(calidad["sin_trabajos"]):
        alertas.append(f"**{len(calidad['sin_trabajos'])}** sitio(s) de la lista no tienen "
                       "trabajos de los MasterPlan elegidos en RF: cuentan en el total, pero "
                       "en ningún hito.")
    if calidad["faltantes"]:
        alertas.append("En RF no encontré: " + ", ".join(calidad["faltantes"]) + ".")
if (fuente == FUENTE_EXCEL and info["ref_encabezado"] and h_total
        and int(info["ref_encabezado"]) != int(df.loc[h_total, "Total"])):
    alertas.append(f"El encabezado indica **{int(info['ref_encabezado'])}** sitios, "
                   f"pero el total de sitios es **{int(df.loc[h_total, 'Total'])}**.")
ceros = [h for h in df.index if h != h_total and h not in [h_neg, h_cos]
         and df.loc[h, "Total"] == 0]
if ceros:
    alertas.append(f"Hitos en cero en todos los territorios: **{', '.join(ceros)}** "
                   f"(revisar fórmula u origen del dato).")
if alertas and not presentacion:
    with st.expander(f"⚠️ {len(alertas)} observación(es) sobre los datos", expanded=False):
        for a in alertas:
            st.markdown(f"- {a}")

# ---- KPIs ------------------------------------------------------------------
c = st.columns(6)
pend = total - v(h_insrv)
kpi2(c[0], "Total sitios", f"{total:,}", f"{len(sel_terr)} territorio(s)", GRIS)
kpi2(c[1], "TSS aprobados", f"{v(h_tss):,}", f"{pct(v(h_tss), total):.0f}% del total",
     AZUL, pct(v(h_tss), total))
kpi2(c[2], "Instalados", f"{v(h_inst):,}", f"{pct(v(h_inst), total):.0f}% del total",
     AZUL, pct(v(h_inst), total))
kpi2(c[3], "En servicio", f"{v(h_insrv):,}", f"{pct(v(h_insrv), total):.0f}% del total",
     "#1baf7a", pct(v(h_insrv), total))
kpi2(c[4], "Pendientes InSrv", f"{pend:,}", f"{pct(pend, total):.0f}% del total",
     "#eda100", pct(pend, total))
kpi2(c[5], "Carga con alerta", f"{v(h_neg) + v(h_cos):,}", "", "#d6453d",
     extra=(f'<div class="chips"><span class="chip" style="background:#d6453d">'
            f'{v(h_neg)} Negado</span><span class="chip" style="background:#5598e7">'
            f'{v(h_cos)} Cosite</span></div>'))

st.write("")

_n5 = (int(len(calidad["sin_trabajos"]) + len(sin_terr)) if modo_arch else len(diferencias))
_nombres = ["📊 Resumen", "🎞️ Presentación", "🗺️ Territorios", "📦 Carga", "📋 Tabla"]
if not presentacion:
    _nombres.append(f"🔎 Calidad de datos ({_n5})" if modo_arch else f"🔧 Correcciones ({_n5})")
_tabs = st.tabs(_nombres)
tab1, tab_p, tab2, tab_c, tab4 = _tabs[:5]
tab5 = _tabs[5] if len(_tabs) > 5 else None

hitos_embudo = [buscar(df, h) for h in ORDEN_EMBUDO]
hitos_embudo = [h for h in hitos_embudo if h is not None]
# Agrega hitos no previstos (que no sean alertas) al final del embudo
hitos_embudo += [h for h in df.index if h not in hitos_embudo and h not in [h_neg, h_cos]]

# ---- Tab 1: Embudo ---------------------------------------------------------
VERDE = "#1baf7a"


def titulo(t, sub=""):
    st.markdown(f'<p class="panel-t">{t}</p>' + (f'<p class="panel-s">{sub}</p>' if sub else ""),
                unsafe_allow_html=True)


def html(x):
    """Inserta HTML sin sangrías (Markdown interpreta 4 espacios como bloque de código)."""
    st.markdown(" ".join(l.strip() for l in x.splitlines()), unsafe_allow_html=True)


with tab1:
    col_a, col_b = st.columns([3, 2], gap="large")

    # -- Avance por hito -----------------------------------------------------
    with col_a, st.container(border=True):
        titulo("Avance por hito", f"Sitios que ya cumplen cada hito, sobre {total:,} sitios")
        valores = [int(dfv.loc[h, "Total"]) for h in hitos_embudo]
        colores = [GRIS if val == 0 else (VERDE if h == h_insrv else AZUL)
                   for h, val in zip(hitos_embudo, valores)]
        fig = go.Figure(go.Bar(
            x=valores, y=hitos_embudo, orientation="h",
            marker=dict(color=colores, cornerradius=4),
            text=[f"<b>{val:,}</b>   {pct(val, total):.0f}%" for val in valores],
            textposition="outside", cliponaxis=False,
            textfont=dict(size=13),
            customdata=[pct(val, total) for val in valores],
            hovertemplate="<b>%{y}</b><br>%{x:,} sitios · %{customdata:.1f}% del total<extra></extra>",
        ))
        layout_base(fig, 44 * len(hitos_embudo) + 40)
        fig.update_layout(bargap=0.38, margin=dict(l=10, r=10, t=10, b=10))
        fig.update_yaxes(autorange="reversed", showgrid=False, ticklabelstandoff=10,
                         tickfont=dict(size=13))
        fig.update_xaxes(visible=False, range=[0, max(valores + [1]) * 1.22])
        fig.update_layout(clickmode="event+select")
        pto = leer_click(grafico_clic(fig, "clk_avance"), "clk_avance")
        if pto and pto.get("y") in list(df.index):
            ir_a_detalle("t4", pto["y"])
        pista("👆 Haz clic en una barra para ver sus sitios abajo.")

    with col_b:
        # -- En servicio -----------------------------------------------------
        with st.container(border=True):
            titulo("En servicio")
            p_ins, p_srv = pct(v(h_inst), total), pct(v(h_insrv), total)
            html(
                f"""<div class="hero">{p_srv:.1f}%</div>
                <div class="hero-sub"><b>{v(h_insrv):,}</b> de {total:,} sitios en servicio ·
                faltan <b>{total - v(h_insrv):,}</b></div>
                <div class="pbar">
                  <div style="width:{p_ins:.1f}%; background:#86b6ef;"></div>
                  <div style="width:{p_srv:.1f}%; background:{VERDE};"></div>
                </div>
                <div class="pleg">
                  <span><span class="dot" style="background:{VERDE}"></span>En servicio {p_srv:.0f}%</span>
                  <span><span class="dot" style="background:#86b6ef"></span>Instalados {p_ins:.0f}%</span>
                </div>"""
            )

        # -- Cuellos de botella ---------------------------------------------
        with st.container(border=True):
            titulo("Dónde se quedan los sitios", "Sitios que pasan un hito pero no el siguiente")
            caidas = []
            for x, y in zip(hitos_embudo[:-1], hitos_embudo[1:]):
                vx, vy = int(dfv.loc[x, "Total"]), int(dfv.loc[y, "Total"])
                if vx > 0 and vy > 0 and vx > vy:
                    caidas.append((x, y, vx - vy))
            caidas = sorted(caidas, key=lambda c: -c[2])[:4]
            if caidas:
                mx = caidas[0][2]
                filas_html = "".join(
                    f"""<div class="bn-row"><div class="bn-top">
                          <span>{x} → {y}</span><b>{n:,} sitios</b></div>
                          <div class="bn-bar" style="width:{n / mx * 100:.0f}%"></div></div>"""
                    for x, y, n in caidas)
                html(filas_html)
            else:
                st.caption("Sin caídas entre hitos.")

    # -- Etapa actual de cada sitio ---------------------------------------------
    cadena = [("Sin TSS cargado", h_total, buscar(df, "TSS Cargados"), "#c3c2b7"),
              ("TSS por aprobar", buscar(df, "TSS Cargados"), h_tss, "#86b6ef"),
              ("Aprobado, sin instalar", h_tss, h_inst, "#5598e7"),
              ("Instalado, sin integrar", h_inst, buscar(df, "Integrados"), "#256abf"),
              ("Integrado, sin InSrv", buscar(df, "Integrados"), h_insrv, "#104281"),
              ("En servicio", h_insrv, None, VERDE)]
    if det is not None:
        d_et = det[det["Territorio"].isin(sel_terr)]
        etapas = [(nm, int((d_et["Etapa"] == nm).sum()), col) for nm, col in ETAPAS]
    elif all(c[1] for c in cadena):
        etapas = []
        for nombre, desde, hasta, color in cadena:
            n = v(desde) - (v(hasta) if hasta else 0)
            etapas.append((nombre, max(n, 0), color))
    else:
        etapas = []
    if etapas:
        with st.container(border=True):
            titulo("¿En qué etapa está cada sitio hoy?",
                   "Cada sitio se cuenta una sola vez, en el último hito que cumple")
            fig_e = go.Figure()
            trazas_etapa = []
            for nombre, n, color in etapas:
                if n == 0:
                    continue
                trazas_etapa.append(nombre)
                fig_e.add_bar(
                    x=[n], y=[""], orientation="h", name=nombre,
                    marker=dict(color=color, line=dict(width=0)),
                    text=[f"{n}" if pct(n, total) >= 4 else ""], textposition="inside",
                    insidetextanchor="middle", textfont=dict(size=13),
                    hovertemplate=f"<b>{nombre}</b><br>{n:,} sitios · {pct(n, total):.1f}%<extra></extra>",
                )
            fig_e.update_layout(barmode="stack", showlegend=False, height=70,
                                margin=dict(l=0, r=0, t=0, b=0),
                                paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)")
            fig_e.update_xaxes(visible=False, range=[0, max(total, 1)])
            fig_e.update_yaxes(visible=False)
            fig_e.update_layout(clickmode="event+select")
            pto = leer_click(grafico_clic(fig_e, "clk_etapa"), "clk_etapa")
            if pto is not None and det is not None:
                i = pto.get("curve_number")
                if isinstance(i, int) and 0 <= i < len(trazas_etapa):
                    ir_a_detalle("t4", PREFIJO_ETAPA + trazas_etapa[i])
            chips = "".join(
                f'<span class="chip"><span class="dot" style="background:{c}"></span>'
                f'{nm} <b>{n:,}</b> <span style="opacity:.6">({pct(n, total):.0f}%)</span></span>'
                for nm, n, c in etapas)
            st.markdown(f'<div class="chips">{chips}</div>', unsafe_allow_html=True)


# ---- Tab Presentación (árbol de la meta) -----------------------------------
CAJAS_CLARO_COSITE = ("Pendiente de instalar", "Pendiente carga TSS", "TSS pendientes")
CLAVES_ABAJO = ("RFIC NOK",)   # tarjetas cuyo Claro/Cosite va debajo de la caja (no dentro)


def claro_o_cosite(d):
    """«Claro» o «Cosite» por sitio: según Propietario Estructura del baseline (todo lo que no
    diga Claro es Cosite); si no hay esa columna, según el estado de la carga."""
    if "Propietario" in d.columns:
        es_claro = d["Propietario"].map(_plano) == "claro"
        return pd.Series(np.where(es_claro, "Claro", "Cosite"), index=d.index)
    if "Estado carga" in d.columns:
        return pd.Series(np.where(d["Estado carga"] == "Cosite", "Cosite", "Claro"), index=d.index)
    return pd.Series("Claro", index=d.index)


def clasificar_presentacion(d):
    """Devuelve (Bloque RFIC, Caja) por sitio para el árbol de la pestaña Presentación."""
    def g(c):
        return d[c].astype(bool) if c in d.columns else pd.Series(False, index=d.index)
    rfic, inst, integ = g("ok_RFIC-OK"), g("ok_INSTALADOS"), g("ok_INTEGRADOS")
    tss_c, tss_a, cw, tx = (g("ok_TSS CARGADOS"), g("ok_TSS APROBADOS"),
                            g("ok_OBRA CIVIL OK"), g("ok_DISEÑO TX"))
    est = d["Estado carga"] if "Estado carga" in d.columns else pd.Series("", index=d.index)
    caja = pd.Series("Otros", index=d.index)
    caja[rfic & ~inst & ~integ] = "Pendiente de instalar"
    caja[rfic & inst & ~integ] = "En instalación"
    caja[rfic & integ] = "Integrados"
    nok = ~rfic
    caja[nok & tss_a & cw & ~tx] = "Transmisión"
    caja[nok & tss_a & ~cw] = "Obra civil"
    caja[nok & tss_c & ~tss_a] = "TSS pendientes"
    caja[nok & ~tss_c] = "Pendiente carga TSS"
    caja[nok & (est == "Negado")] = "Carga negada"
    caja[nok & (est == "Cosite")] = "Aval Cosite"
    return pd.Series(np.where(rfic, "RFIC OK", "RFIC NOK"), index=d.index), caja


COLOR_CAJA = {
    "Meta": "#e2231a", "RFIC OK": "#1baf7a", "RFIC NOK": "#ff5a4d",
    "Integrados": "#1baf7a", "En instalación": "#4f9cf0", "Pendiente de instalar": "#9b7bea",
    "Pendiente carga TSS": "#f2b01e", "TSS pendientes": "#f58a3c", "Aval Cosite": "#2fc3e8",
    "Transmisión": "#e86ad0", "Obra civil": "#c9a46a", "Carga negada": "#d6453d",
    "Otros": "#8a8984",
}


def _rgba(hex_, a):
    h = hex_.lstrip("#")
    return f"rgba({int(h[0:2], 16)},{int(h[2:4], 16)},{int(h[4:6], 16)},{a})"


@st.cache_data(show_spinner=False)
def fondo_oscuro(ancho: int, alto: int) -> str:
    """Fondo negro con resplandor rojo en las esquinas y un patrón sutil de hexágonos."""
    import math

    from PIL import Image, ImageDraw
    ancho, alto = int(ancho), int(alto)
    yy, xx = np.mgrid[0:alto, 0:ancho].astype("float32")
    m = float(max(ancho, alto))

    def brillo(cx, cy, radio, p=2.2):
        r = np.sqrt(((xx - cx * ancho) ** 2 + (yy - cy * alto) ** 2)) / (radio * m)
        return np.clip(1 - r, 0, 1) ** p

    base = np.zeros((alto, ancho, 3), dtype="float32") + np.array([10, 5, 7], dtype="float32")
    for cx, cy, rad, col in ((0.0, 0.0, 0.62, (120, 14, 18)), (1.0, 1.0, 0.50, (95, 12, 16)),
                             (0.0, 1.0, 0.40, (45, 8, 10)), (1.0, 0.0, 0.40, (55, 9, 12)),
                             (0.5, 0.5, 0.75, (28, 7, 9))):
        base += brillo(cx, cy, rad)[..., None] * np.array(col, dtype="float32")
    img = Image.fromarray(np.clip(base, 0, 255).astype("uint8"), "RGB").convert("RGBA")

    # Hexágonos: más visibles hacia la derecha, abajo y a la izquierda
    W = np.maximum(np.maximum(brillo(1.0, 1.0, 0.5, 1.2), brillo(0.0, 0.62, 0.30, 1.4) * 0.7),
                   brillo(1.0, 0.0, 0.28, 1.4) * 0.6)
    capa = Image.new("RGBA", img.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(capa)
    lado = max(34, int(m / 26))
    dx, dy = lado * math.sqrt(3), lado * 1.5
    fila = 0
    y = -lado
    while y < alto + lado:
        x = -dx + (dx / 2 if fila % 2 else 0)
        while x < ancho + dx:
            peso = float(W[min(max(int(y), 0), alto - 1), min(max(int(x), 0), ancho - 1)])
            if peso > 0.12:
                pts = [(x + lado * math.cos(math.radians(60 * k + 30)),
                        y + lado * math.sin(math.radians(60 * k + 30))) for k in range(6)]
                d.polygon(pts, outline=(170, 30, 34, int(210 * peso)))
            x += dx
        y += dy
        fila += 1
    img = Image.alpha_composite(img, capa).convert("RGB")
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=86)
    return "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode()


# Logo TEAM R4 + Claro (PNG con fondo transparente, incluido en el código)
LOGO_TEAM_R4_B64 = (
    "iVBORw0KGgoAAAANSUhEUgAAAmwAAAEUCAYAAACWDGoUAAEAAElEQVR4Xuz9a7BtWZodBs0511p7n3PuI28+KrMyK6sy69Fd/ShL"
    "are6ZQthRRhZKJAQwpbAATJGEWDCBgIEgQiQCfEITAgcQQRgftn+If44/IPfCvhBEJhHEHY0EK1+VVV3V9ejKzMrX/fec8/Zez0m"
    "Mcb4vrnmWnvvc869mSUko9mddc/ee70fc445vm+ML4bTLd7w25H2t2z537hlvff1+59ebeLpN/X91ceH6++fzN/1bxz8/vb4rHw3"
    "jlf8e/rCo8Vy07CLqd3mYfc41XvO44OD7eVpH6fx4vA4HvaHy459zNPZ0XPO06DvT/yOlqc+hvvHrqd9id9DCPeqRbTd+pvbWzmW"
    "VcvZjpHt/PYNebu4+6Iv1n7qO3jBtjqu57hkn2eLTZe1vX+QrtPzPZP/qIWQx/3RvuOzNPRf9frn27nfYn9TtTPvo6ydhRC2q+8m"
    "+7yt+opt2C0O8d64n/vV63oHIXTTGKc8Rq2z5edNWWRf/pryFNs8RiwTwi5c5Mn+DqHNV9GX9HXHnKvtzA3bOYspj1w/2PLzftCm"
    "nBfXIcXI96nZz9/3tskUenvXArdyHlNebk0NxzXGPvvx7W2hMSZtO2Afe7sKaoPtFw2Lb/px4rIxZlytpjoP/I3rkmMz4T7Vl5nb"
    "2u3Kcdb3U/vRMaD1/PsqtDHmtvoeDZ+vnj3jv111bN72XP6yfK7feP0WwibGvPHtPsU3/J+w5fmH8FJqpsdlC6GsV7czW/YiNfnj"
    "6gdc+8WCuEbNZgrhg3CV5t8e2t9Pm2ax/Curz48770dDePM7m4NtfxzO+d2Pwv2D39B+Mfyfj37v7e+FUH7/H1Z/36XFI8u3J1Z8"
    "zk7EwdpPodVg7UhzsAag1jS6uDVYA1Dz1Q7B2rJjE1Dz72wgzMsODgDNt6fO70E5qgUoYid3FIkddJpa1pu/Aj2355+OPRX1/mJq"
    "8zReL8DoTa2se1EjjuHuN5Ddyl3aiwKK5ziWO7cb0NUNPy2bd+PW7nwd1u1Fr4tanvwdfVY2HNPc+Txfu+Ox3LrYsWHsH7VTjcCq"
    "+5yvT9U/6TnBhHLeh7/3+PcsnIWpGgK209PY2Xc5P12MARmgqzrUbOt1BGLL1m0E0PBt1+vfM4IndE891/RttTlFATWBK8CaDd/9"
    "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"
)


def preparar_logo(datos: bytes):
    """Deja el logo listo para ponerlo sobre el fondo oscuro: quita el fondo liso o oscuro,
    recorta los márgenes vacíos y lo devuelve (uri, proporción ancho/alto)."""
    try:
        from PIL import Image
        im = Image.open(io.BytesIO(datos)).convert("RGBA")
        arr = np.array(im).astype("float32")
        alfa = arr[..., 3]
        if (alfa < 200).mean() < 0.02:  # sin transparencia real
            maxc = arr[..., :3].max(axis=2)
            if np.median(maxc) < 110:
                # Fondo oscuro (p. ej. un recorte de la diapositiva): lo oscuro se vuelve transparente
                t = np.clip((maxc - 95) / 70, 0, 1)
                alfa = alfa * (t * t * (3 - 2 * t))
            else:
                # Fondo claro liso: se quita el color de las esquinas
                h, w = alfa.shape
                esq = [arr[0, 0, :3], arr[0, w - 1, :3], arr[h - 1, 0, :3], arr[h - 1, w - 1, :3]]
                bg = np.mean(esq, axis=0)
                dist = np.abs(arr[..., :3] - bg).sum(axis=2)
                alfa = alfa * np.clip((dist - 60) / 60, 0, 1)
            arr[..., 3] = alfa
        im = Image.fromarray(arr.astype("uint8"), "RGBA")
        caja = im.getchannel("A").point(lambda v: 255 if v > 40 else 0).getbbox()
        if caja:
            x0, y0, x1, y1 = caja
            px_, py_ = int((x1 - x0) * .06) + 2, int((y1 - y0) * .10) + 2
            im = im.crop((max(x0 - px_, 0), max(y0 - py_, 0),
                          min(x1 + px_, im.size[0]), min(y1 + py_, im.size[1])))
        if max(im.size) > 900:
            im.thumbnail((900, 900))
        buf = io.BytesIO()
        im.save(buf, format="PNG")
        return ("data:image/png;base64," + base64.b64encode(buf.getvalue()).decode(),
                im.size[0] / max(im.size[1], 1))
    except Exception:  # noqa: BLE001
        mime = "image/png" if datos[:4] == b"\x89PNG" else "image/jpeg"
        return f"data:{mime};base64," + base64.b64encode(datos).decode(), 2.5


# ---------------------------------------------------------------------------
# Cuadro SPI (Excel del SPI semanal) para la pestaña Presentación
# ---------------------------------------------------------------------------
MESES_ES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
            "septiembre", "octubre", "noviembre", "diciembre"]


@st.cache_data(show_spinner=False)
def spi_leer(contenido: bytes, mes: int, region: str = "centro", hoja_pref: str = "MOD 2026"):
    """Lee TODOS los meses del trimestre de la hoja del SPI (solo la regional pedida).
    Devuelve {'trimestre', 'regional', 'proyecto', 'mes_actual', 'meses': [{'mes', 'semanas',
    'filas': {'Semanal': [...], 'Acumulado': [...]}}]}. 'mes_actual' es el nombre del mes de hoy."""
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(contenido), data_only=True, read_only=True)
    hojas = ([h for h in wb.sheetnames if _plano(h) == _plano(hoja_pref)]
             + [h for h in wb.sheetnames if _plano(h) != _plano(hoja_pref)])
    for h in hojas:
        filas = [list(r) for r in wb[h].iter_rows(min_row=1, max_row=80, values_only=True)]
        ancho = max((len(r) for r in filas), default=0)
        filas = [r + [None] * (ancho - len(r)) for r in filas]
        enc = None
        for i, r in enumerate(filas):
            pl = [_plano(v) if v is not None else "" for v in r]
            if "regional" in pl and "proyecto" in pl and "tipo" in pl and i >= 2:
                enc = (i, pl.index("regional"))
                break
        if enc is None:
            continue
        i_h, c0 = enc
        r_mes, r_pas, r_sem = filas[i_h - 2], filas[i_h - 1], filas[i_h]
        if "plan" not in [_plano(v) for v in r_pas if v is not None]:
            continue
        # bloques de mes: cada celda con texto en la fila de meses abre un bloque
        inicios = [(c, str(r_mes[c]).strip()) for c in range(c0 + 3, ancho)
                   if r_mes[c] is not None and str(r_mes[c]).strip()]
        if not inicios:
            continue
        meses, regional, proyecto = [], "", ""
        for k, (ini, nombre_mes) in enumerate(inicios):
            fin = (inicios[k + 1][0] if k + 1 < len(inicios) else ancho) - 1
            semanas = [(str(r_sem[c]).strip(), c) for c in range(ini, fin + 1) if _plano(r_pas[c]) == "plan"]
            if not semanas:
                continue
            reg = {"Semanal": None, "Acumulado": None}
            for r in filas[i_h + 1:]:
                if r[c0] is None or _plano(region) not in _plano(r[c0]):
                    continue
                tipo = str(r[c0 + 2]).strip().capitalize()
                if tipo not in reg or reg[tipo] is not None:
                    continue
                regional, proyecto = str(r[c0]).strip(), str(r[c0 + 1] or "").strip()
                reg[tipo] = [(r[c], r[c + 1], r[c + 2]) for _, c in semanas]
            if all(v is None for v in reg.values()):
                continue
            meses.append({"mes": nombre_mes, "semanas": [w for w, _ in semanas],
                          "filas": {t: v for t, v in reg.items() if v is not None}})
        if not meses:
            raise ValueError(f"No encontré la regional «{region}» en la hoja «{h}».")
        # El archivo trae todo el año: se muestra solo el trimestre del mes de hoy (Q4 = oct, nov, dic)
        def _idx(nombre):
            return next((i for i, m in enumerate(MESES_ES) if _plano(nombre) == m), None)
        q = (mes - 1) // 3
        del_trim = [m for m in meses if _idx(m["mes"]) is not None and _idx(m["mes"]) // 3 == q]
        if del_trim:
            # si un mes aparece repetido (p. ej. enero del año siguiente), solo cuenta la primera vez
            vistos, unicos = set(), []
            for m in del_trim:
                if _plano(m["mes"]) not in vistos:
                    vistos.add(_plano(m["mes"])); unicos.append(m)
            meses = unicos
        nums = [_idx(m["mes"]) for m in meses if _idx(m["mes"]) is not None]
        trimestre = f"Q{(min(nums) // 3) + 1}" if nums else ""
        actual = next((m["mes"] for m in meses if _plano(m["mes"]) == MESES_ES[mes - 1]), "")
        return {"trimestre": trimestre, "regional": regional, "proyecto": proyecto,
                "mes_actual": actual, "meses": meses}
    raise ValueError("No encontré la tabla del SPI (columnas Regional, Proyecto y Tipo con "
                     "Plan, Actual y SPI).")


def _spi_total_mes(mes_d: dict) -> dict:
    """Resumen de un mes en una sola columna: Semanal = suma del mes; Acumulado = último dato del mes."""
    def num(v):
        return v if isinstance(v, (int, float)) else None
    out = {}
    for tipo, vals in mes_d["filas"].items():
        if tipo == "Semanal":
            pl = [num(v[0]) for v in vals if num(v[0]) is not None]
            ac = [num(v[1]) for v in vals if num(v[1]) is not None]
            p, a_ = (sum(pl) if pl else None), (sum(ac) if ac else None)
            out[tipo] = (p, a_, (a_ / p) if (p and a_ is not None) else None)
        else:
            con_dato = [v for v in vals if num(v[1]) is not None]
            out[tipo] = (con_dato or vals)[-1]
    return out


@st.cache_data(show_spinner=False)
def spi_imagen(datos: dict, semana_actual: str = ""):
    """Panel del SPI del trimestre con el estilo oscuro del gráfico. Cada mes es un bloque: el mes
    actual se despliega por semanas (Plan, Actual y SPI) con la semana de hoy marcada; los demás
    meses van resumidos en una columna. Los anchos se miden con la tipografía disponible."""
    from PIL import Image, ImageDraw
    S = 2                                           # sobremuestreo para que se vea nítido
    f_tit, f_sub = _ct_fuente(22 * S, True), _ct_fuente(14 * S)
    f_cab, f_men = _ct_fuente(16 * S, True), _ct_fuente(12 * S, True)
    f_num, f_pl = _ct_fuente(20 * S, True), _ct_fuente(18 * S)
    f_pil, f_lab = _ct_fuente(15 * S, True), _ct_fuente(16 * S, True)
    f_mes = _ct_fuente(16 * S, True)
    medidor = ImageDraw.Draw(Image.new("RGBA", (4, 4)))

    def ancho(txt, fuente):
        return medidor.textlength(str(txt), font=fuente) / S

    def fmt(v):
        return "" if v is None or v == "" else (
            f"{int(round(v)):,}" if isinstance(v, (int, float)) else str(v))

    nombre = datos["regional"].replace("_", " ")
    tipos = [t for t in ("Semanal", "Acumulado") if any(t in m["filas"] for m in datos["meses"])]
    # columnas: un grupo (Plan, Actual, SPI) por semana del mes actual o por mes resumido
    grupos = []                                      # (mes, rotulo, valores por tipo, es_mes_actual, es_semana_actual)
    for m in datos["meses"]:
        es_act = _plano(m["mes"]) == _plano(datos.get("mes_actual", ""))
        if es_act:
            for k, sem in enumerate(m["semanas"]):
                grupos.append((m["mes"], sem, {t: m["filas"][t][k] for t in m["filas"]}, True, sem == semana_actual))
        else:
            tot = _spi_total_mes(m)
            grupos.append((m["mes"], "Total mes", tot, False, False))
    todos = [v for g in grupos for t in tipos if t in g[2] for v in g[2][t][:2]]
    w_pl = max([ancho(fmt(v), f_pl) for v in todos] + [ancho("Plan", f_men)]) + 16
    w_ac = max([ancho(fmt(v), f_num) for v in todos] + [ancho("Actual", f_men)]) + 16
    w_sp = max(ancho("100%", f_pil) + 28, ancho("SPI", f_men) + 22)
    w_gr = w_pl + w_ac + w_sp
    titulo = f"SPI {datos.get('trimestre', '')}".strip()
    w_lab = max(ancho(titulo, f_tit), ancho(nombre, f_sub), *(ancho(t, f_lab) for t in tipos)) + 26
    pad, h_mes, h_sem, h_sub, h_fila = 6, 34, 28, 22, 44
    W = int((w_lab + w_gr * len(grupos) + 2 * pad) * S)
    H = int((h_mes + h_sem + h_sub + h_fila * len(tipos) + 2 * pad) * S)
    img = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    BLANCO, MUTE = (255, 255, 255, 255), (205, 188, 190, 255)
    VERDE, AMBAR, ROJO = (27, 175, 122), (242, 176, 30), (255, 90, 77)
    d.rounded_rectangle((0, 0, W - 1, H - 1), radius=14 * S, fill=(255, 255, 255, 16),
                        outline=(255, 255, 255, 70), width=S)
    x0, y0 = pad * S, pad * S
    y_sem = y0 + h_mes * S
    y_datos = y0 + (h_mes + h_sem + h_sub) * S
    # resalta con una banda tenue todo el bloque del mes actual
    gx0 = [x0 + int((w_lab + w_gr * k) * S) for k in range(len(grupos))]
    for k, g in enumerate(grupos):
        if g[3]:
            d.rectangle((gx0[k], y0 + 4 * S, gx0[k] + int(w_gr * S), H - y0 - 4 * S), fill=(226, 35, 26, 30))
    # título del panel (columna izquierda)
    h_cab = h_mes + h_sem + h_sub
    d.text((x0 + 14 * S, y0 + h_cab * S * 0.36), titulo, font=f_tit, fill=BLANCO, anchor="lm")
    d.text((x0 + 14 * S, y0 + h_cab * S * 0.68), nombre, font=f_sub, fill=MUTE, anchor="lm")
    d.line((x0 + 10 * S, y_datos, W - x0 - 10 * S, y_datos), fill=(255, 255, 255, 60), width=S)

    # cabecera de meses (abarca todas las columnas del mes)
    i = 0
    while i < len(grupos):
        j = i
        while j + 1 < len(grupos) and grupos[j + 1][0] == grupos[i][0]:
            j += 1
        es_act = grupos[i][3]
        cx = (gx0[i] + gx0[j] + int(w_gr * S)) // 2
        cy = y0 + h_mes * S // 2
        etq = str(grupos[i][0]).strip().capitalize()
        if es_act:
            etq = f"{etq} · mes actual"
            pw = int(ancho(etq, f_mes) + 28) * S
            d.rounded_rectangle((cx - pw // 2, cy - 14 * S, cx + pw // 2, cy + 14 * S), radius=14 * S,
                                fill=(226, 35, 26, 255), outline=(255, 255, 255, 220), width=S)
            d.text((cx, cy), etq, font=f_mes, fill=BLANCO, anchor="mm")
        else:
            d.text((cx, cy), etq, font=f_mes, fill=BLANCO, anchor="mm")
        i = j + 1

    celdas = []                                      # celdas Plan de la fila Semanal (semana, x, y) en píxeles
    for k, (mes_g, rotulo, vals, es_act, es_sem) in enumerate(grupos):
        gx = gx0[k]
        c_pl = gx + int(w_pl * S) // 2
        c_ac = gx + int((w_pl + w_ac / 2) * S)
        c_sp = gx + int((w_pl + w_ac + w_sp / 2) * S)
        inicio_mes = k == 0 or grupos[k - 1][0] != mes_g
        d.line((gx, (y0 + 8 * S) if inicio_mes else y_sem, gx, H - y0 - 8 * S),
               fill=(255, 255, 255, 55 if inicio_mes else 38), width=S)   # entre semanas no cruza el nombre del mes
        cx, cy = gx + int(w_gr * S) // 2, y_sem + h_sem * S // 2
        if es_sem:
            d.rounded_rectangle((cx - 34 * S, cy - 12 * S, cx + 34 * S, cy + 12 * S), radius=12 * S,
                                fill=(226, 35, 26, 255), outline=(255, 255, 255, 220), width=S)
            d.text((cx, cy), rotulo, font=f_cab, fill=BLANCO, anchor="mm")
        else:
            d.text((cx, cy), rotulo, font=f_cab, fill=MUTE, anchor="mm")
        ys = y_sem + (h_sem + h_sub // 2) * S
        d.text((c_pl, ys), "Plan", font=f_men, fill=MUTE, anchor="mm")
        d.text((c_ac, ys), "Actual", font=f_men, fill=(255, 170, 160, 255), anchor="mm")
        d.text((c_sp, ys), "SPI", font=f_men, fill=MUTE, anchor="mm")
        for fi, tipo in enumerate(tipos):
            if tipo not in vals:
                continue
            pl, ac, spi = vals[tipo]
            cy = y_datos + (fi * h_fila + h_fila // 2) * S
            if tipo == "Semanal" and es_act:
                celdas.append((rotulo, c_pl / S, cy / S, w_pl))
            d.text((c_pl, cy), fmt(pl), font=f_pl, fill=MUTE, anchor="mm")
            d.text((c_ac, cy), fmt(ac), font=f_num, fill=BLANCO, anchor="mm")
            if isinstance(spi, (int, float)):
                col = VERDE if spi >= 1 else AMBAR if spi >= 0.9 else ROJO
                pw, ph = int((w_sp - 14) * S), 26 * S
                d.rounded_rectangle((c_sp - pw // 2, cy - ph // 2, c_sp + pw // 2, cy + ph // 2),
                                    radius=ph // 2, fill=col + (70,), outline=col + (255,), width=S)
                claro = tuple(int(c + (255 - c) * 0.55) for c in col)
                d.text((c_sp, cy), f"{spi * 100:.0f}%", font=f_pil, fill=claro + (255,), anchor="mm")
    for fi, tipo in enumerate(tipos):
        cy = y_datos + (fi * h_fila + h_fila // 2) * S
        d.text((x0 + 14 * S, cy), tipo, font=f_lab, fill=BLANCO, anchor="lm")
        if fi > 0:
            yl = y_datos + fi * h_fila * S
            d.line((x0 + 10 * S, yl, W - x0 - 10 * S, yl), fill=(255, 255, 255, 38), width=S)
    buf = io.BytesIO()
    img.save(buf, format="PNG", optimize=True)
    return ("data:image/png;base64," + base64.b64encode(buf.getvalue()).decode(), W / H,
            (W / S, H / S), celdas)


def spi_figura(spi_pack, conteo_crono, escala=1.0):
    """Cuadro SPI como gráfico propio: la imagen ocupa el área en píxeles de la imagen (ejes con la
    misma escala), así las zonas de clic caen exactamente sobre las celdas Plan, sin importar el ancho
    de la pantalla. conteo_crono = {semana: n} para el aviso al pasar el ratón (o None)."""
    import plotly.graph_objects as go
    uri, asp, (w1, h1), celdas = spi_pack
    fig = go.Figure()
    xs, ys, tx, cd = [], [], [], []
    for rot, cx, cy, wcel in celdas:
        try:
            n_sem = int(str(rot).strip().lstrip("Ww"))
        except ValueError:
            continue
        if conteo_crono is None:
            continue
        xs.append(cx); ys.append(cy); cd.append(f"plan::{n_sem}")
        tx.append(f"<b>Plan {rot}</b><br>{conteo_crono.get(n_sem, 0):,} sitios en el Crono · clic para verlos")
    if xs:
        fig.add_trace(go.Scatter(
            x=xs, y=ys, mode="markers", showlegend=False, customdata=cd, text=tx,
            marker=dict(symbol="square", size=34, color="rgba(255,255,255,0.01)"),
            unselected=dict(marker=dict(opacity=0.01)), selected=dict(marker=dict(opacity=0.01)),
            hovertemplate="%{text}<extra></extra>"))
    fig.add_layout_image(dict(source=uri, xref="x", yref="y", x=0, y=0, sizex=w1, sizey=h1,
                              xanchor="left", yanchor="top", sizing="stretch", layer="below"))
    fig.update_layout(
        height=int(196 * escala), margin=dict(l=0, r=0, t=4, b=0), paper_bgcolor="#0a0507",
        plot_bgcolor="#0a0507", showlegend=False, clickmode="event+select", dragmode=False,
        hoverlabel=dict(bgcolor="#2a1a1d", font_size=14, font_color="#ffffff"),
        xaxis=dict(visible=False, range=[0, w1], fixedrange=True, constrain="domain"),
        yaxis=dict(visible=False, range=[h1, 0], fixedrange=True, scaleanchor="x", scaleratio=1,
                   constrain="domain"))
    mapa = {(round(x, 3), round(y, 3)): k for x, y, k in zip(xs, ys, cd)}
    return fig, mapa


def aclarar(hex_: str, a: float) -> str:
    h = hex_.lstrip("#")
    return "#%02x%02x%02x" % tuple(int(round(int(h[i:i + 2], 16) + (255 - int(h[i:i + 2], 16)) * a))
                                   for i in (0, 2, 4))


def degradado(hex_: str, n: int) -> list:
    """n tonos del mismo color, de más claro (arriba) a más oscuro (abajo)."""
    h = hex_.lstrip("#")
    r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    if n <= 1:
        return [hex_]
    salida = []
    for i in range(n):
        a = 0.55 - 0.95 * i / (n - 1)          # >0 aclara hacia blanco, <0 oscurece hacia negro
        mezcla = (lambda c: c + (255 - c) * a) if a >= 0 else (lambda c: c * (1 + a))
        salida.append("#%02x%02x%02x" % tuple(int(round(mezcla(c))) for c in (r, g, b)))
    return salida


@st.cache_data(show_spinner=False)
def chip_degradado(activo: bool, aspecto: float) -> str:
    """Botón de región con volumen (PNG transparente): sombra, canto con grosor, cara con degradé,
    reflejo brillante arriba y filo de luz. Sirve para el selector de región del árbol."""
    from PIL import Image, ImageChops, ImageDraw, ImageFilter
    S = 3
    H = 64
    W = int(round(H * max(aspecto, 2.0)))
    w, h = W * S, H * S
    marg = 3 * S
    prof = 7 * S                                                  # grosor del canto
    caja = (marg, marg, w - marg, h - marg - prof)                # cara del botón
    radio = (caja[3] - caja[1]) // 2

    def pildora(dy=0, encoge=0):
        m = Image.new("L", (w, h), 0)
        ImageDraw.Draw(m).rounded_rectangle(
            (caja[0] + encoge, caja[1] + dy + encoge, caja[2] - encoge, caja[3] + dy - encoge),
            radius=max(radio - encoge, 2), fill=255)
        return m

    t = np.linspace(0, 1, h, dtype="float32")[:, None]            # vertical
    u = np.linspace(0, 1, w, dtype="float32")[None, :]            # horizontal
    img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    # sombra proyectada
    sombra = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    sombra.putalpha(pildora(prof + 3 * S).filter(ImageFilter.GaussianBlur(4 * S)).point(lambda v: int(v * 0.55)))
    img = Image.alpha_composite(img, sombra)
    # canto (grosor)
    canto_rgb = (92, 6, 14) if activo else (70, 48, 52)
    canto = Image.new("RGBA", (w, h), canto_rgb + (0,))
    canto.putalpha(pildora(prof).point(lambda v: int(v * (1.0 if activo else 0.9))))
    img = Image.alpha_composite(img, canto)
    # cara con degradé
    if activo:
        c1, c2, c3 = (np.array(c, "float32") for c in ((255, 120, 78), (226, 40, 32), (128, 10, 20)))
        mezcla = np.where(u < 0.5, (u / 0.5), ((u - 0.5) / 0.5))[..., None]
        base_h = np.where((u < 0.5)[..., None], c1 * (1 - mezcla) + c2 * mezcla, c2 * (1 - mezcla) + c3 * mezcla)
        vert = (1.18 - 0.42 * np.clip((t - 0.1) / 0.8, 0, 1))[:, :, None]   # luz arriba, sombra abajo
        rgb = np.clip(base_h * vert, 0, 255)
        a_ = np.full((h, w), 255, "float32")
        borde, grosor = (255, 255, 255, 240), 2 * S
        gloss = 120
    else:
        c1, c2 = np.array([255, 255, 255], "float32"), np.array([205, 150, 154], "float32")
        rgb = (c1 * (1 - u[..., None]) + c2 * u[..., None]) * np.ones((h, 1, 1), "float32")
        a_ = np.broadcast_to((0.30 * (1 - t) + 0.07 * t) * 255, (h, w)).astype("float32")
        borde, grosor = (255, 255, 255, 120), int(1.5 * S)
        gloss = 60
    cara = Image.fromarray(np.dstack([rgb, a_]).astype("uint8"), "RGBA")
    base_op = Image.new("RGBA", (w, h), (24, 10, 12, 0))          # base opaca para que el canto no se transparente
    base_op.putalpha(pildora())
    img = Image.alpha_composite(img, base_op)
    cara.putalpha(ImageChops.multiply(cara.getchannel("A"), pildora()))
    img = Image.alpha_composite(img, cara)
    # reflejo brillante en la mitad superior (óvalo claro con desvanecido)
    ref = Image.new("L", (w, h), 0)
    ImageDraw.Draw(ref).rounded_rectangle(
        (caja[0] + 5 * S, caja[1] + 2 * S, caja[2] - 5 * S, (caja[1] + caja[3]) // 2 - S),
        radius=radio // 2, fill=gloss)
    ref = ref.filter(ImageFilter.GaussianBlur(2.5 * S))
    ref = ImageChops.multiply(ref, pildora())
    luz = Image.new("RGBA", (w, h), (255, 255, 255, 0)); luz.putalpha(ref)
    img = Image.alpha_composite(img, luz)
    # sombra interior abajo (volumen) y filo de luz arriba
    inf = Image.new("L", (w, h), 0)
    ImageDraw.Draw(inf).rounded_rectangle(
        (caja[0] + 3 * S, (caja[1] + caja[3]) // 2 + 4 * S, caja[2] - 3 * S, caja[3] - S), radius=radio // 2,
        fill=55 if activo else 25)
    inf = ImageChops.multiply(inf.filter(ImageFilter.GaussianBlur(4 * S)), pildora())
    osc = Image.new("RGBA", (w, h), (0, 0, 0, 0)); osc.putalpha(inf)
    img = Image.alpha_composite(img, osc)
    d = ImageDraw.Draw(img)
    d.rounded_rectangle(caja, radius=radio, outline=borde, width=grosor)
    filo = Image.new("L", (w, h), 0)
    ImageDraw.Draw(filo).rounded_rectangle((caja[0] + S, caja[1] + S, caja[2] - S, caja[3] - S),
                                           radius=radio, outline=255, width=S)
    filo = ImageChops.multiply(filo, Image.fromarray(
        (np.clip(1 - t / 0.5, 0, 1) * np.ones((1, w)) * 255).astype("uint8")))        # solo la parte de arriba
    fl = Image.new("RGBA", (w, h), (255, 255, 255, 0)); fl.putalpha(filo.point(lambda v: int(v * (0.85 if activo else 0.45))))
    img = Image.alpha_composite(img, fl)
    img = img.resize((W, H), Image.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()


def arbol_meta(titulo_txt, etiqueta_meta, n_meta, n_ok, n_nok, hijos_ok, hijos_nok,
               regiones=(), region_sel="Todas", escala=1.0, logo_uri=None, spi_uri=None,
               divisiones=None, sin_titulo=False):
    """Árbol Meta → RFIC OK / RFIC NOK → cajas, con tarjetas clicables. Devuelve (fig, nodos).
    divisiones: {caja: (n_claro, n_cosite)} para mostrar el desglose dentro de la tarjeta."""
    divisiones = divisiones or {}
    R = len(hijos_ok) + len(hijos_nok) + 1
    ys_ok = [R - i for i in range(len(hijos_ok))]
    ys_nok = [R - len(hijos_ok) - 1 - j for j in range(len(hijos_nok))]
    y_ok, y_nok = sum(ys_ok) / len(ys_ok), sum(ys_nok) / len(ys_nok)
    y_meta = (y_ok + y_nok) / 2
    con_chips = len(regiones) > 1
    y_top = R + (1.75 if con_chips else 0.85)
    extra_t = -66 if sin_titulo else (98 if spi_uri else 0)   # sin título arriba: margen mínimo
    alto = int(max(600, 80 * (R + 1) + 120 + (60 if con_chips else 0)) * escala) + int(extra_t * escala)
    px_y = (alto - (90 + extra_t) * escala) / (y_top - 0.15)               # píxeles por unidad vertical (aprox.)
    rx, ry = 10 * escala * 100 / 1400, 10 * escala / px_y   # esquinas de ~10 px
    h = 0.84                              # alto de cada tarjeta (unidades y)

    # (clave, etiqueta, n, x0, x1, y, tamaño del número)
    META = (2, 21)
    PAD = (31, 50)
    HIJO = (67, 88)
    nodos = [("Meta", etiqueta_meta, n_meta, *META, y_meta, 42 * escala),
             ("RFIC OK", "RFIC OK", n_ok, *PAD, y_ok, 36 * escala),
             ("RFIC NOK", "RFIC NOK", n_nok, *PAD, y_nok, 36 * escala)]
    nodos += [(nm, nm, n, *HIJO, y, 30 * escala) for (nm, n), y in zip(hijos_ok, ys_ok)]
    nodos += [(nm, nm, n, *HIJO, y, 30 * escala) for (nm, n), y in zip(hijos_nok, ys_nok)]

    # Las cajas de cada rama van en degradado del color de su padre
    COL = dict(COLOR_CAJA)
    TXT = {}
    for padre, hijos in (("RFIC OK", hijos_ok), ("RFIC NOK", hijos_nok)):
        for (nm, _n), tono in zip(hijos, degradado(COLOR_CAJA[padre], len(hijos))):
            COL[nm] = tono
            TXT[nm] = aclarar(tono, 0.30)   # el texto de las cajas oscuras se mantiene legible

    formas, anot, flechas = [], [], []

    def bloque3d(xa, xb, ya_, yb_, rx_, ry_, prof_y, prof_x, cara, borde, canto, ancho=2, gloss=1.0):
        """Casilla con volumen: sombra, canto con grosor, cara sólida con degradado, filo luminoso y
        reflejo. Todo en coordenadas del gráfico, así lo que se ve coincide con lo que se pulsa."""
        def ruta(dx=0.0, dy=0.0):
            a0, a1, b0, b1 = xa + dx, xb + dx, ya_ + dy, yb_ + dy
            return (f"M {a0 + rx_},{b0} L {a1 - rx_},{b0} Q {a1},{b0} {a1},{b0 + ry_} "
                    f"L {a1},{b1 - ry_} Q {a1},{b1} {a1 - rx_},{b1} L {a0 + rx_},{b1} "
                    f"Q {a0},{b1} {a0},{b1 - ry_} L {a0},{b0 + ry_} Q {a0},{b0} {a0 + rx_},{b0} Z")
        for k, (m, al) in enumerate(((3.0, .12), (2.2, .18), (1.5, .26))):                # sombra difusa
            formas.append(dict(type="path", layer="below", path=ruta(prof_x * m * .8, -prof_y * m),
                               fillcolor=f"rgba(0,0,0,{al})", line_width=0))
        for k in range(3, 0, -1):                                                         # canto con grosor
            f = k / 3
            formas.append(dict(type="path", layer="below", path=ruta(0, -prof_y * f),
                               fillcolor=canto, line=dict(color=borde, width=0.6 if k < 3 else ancho)))
        formas.append(dict(type="path", layer="below", path=ruta(), fillcolor="#160a0c", line_width=0))
        formas.append(dict(type="path", layer="below", path=ruta(), fillcolor=cara,
                           line=dict(color=borde, width=ancho)))
        alto = yb_ - ya_
        ix0, ix1 = xa + rx_ * 0.55, xb - rx_ * 0.55
        for k in range(1, 9):                                                              # degradado de luz (suave)
            formas.append(dict(type="rect", layer="below", line_width=0,
                               fillcolor=f"rgba(255,255,255,{0.028 * gloss})", x0=ix0, x1=ix1,
                               y0=yb_ - alto * (0.14 + 0.08 * k), y1=yb_ - .028))
        for k in range(1, 7):                                                              # base más oscura
            formas.append(dict(type="rect", layer="below", line_width=0,
                               fillcolor="rgba(0,0,0,.05)", x0=ix0, x1=ix1,
                               y0=ya_ + .028, y1=ya_ + alto * (0.06 + 0.07 * k)))
        formas.append(dict(type="rect", layer="below", line_width=0,
                           fillcolor=f"rgba(255,255,255,{.5 * gloss})", x0=xa + rx_ * 1.0, x1=xb - rx_ * 1.0,
                           y0=yb_ - .05, y1=yb_ - .026))                                  # filo superior

    def codo(x_ini, y_ini, x_bus, x_fin, y_fin, color):
        """Línea con esquinas redondeadas: sale del padre, sube/baja por el bus y entra a la caja."""
        d = f"M {x_ini},{y_ini} "
        if abs(y_fin - y_ini) < 1e-6:
            d += f"L {x_fin},{y_fin}"
        else:
            sg = 1 if y_fin > y_ini else -1
            d += (f"L {x_bus - rx},{y_ini} Q {x_bus},{y_ini} {x_bus},{y_ini + sg * ry} "
                  f"L {x_bus},{y_fin - sg * ry} Q {x_bus},{y_fin} {x_bus + rx},{y_fin} "
                  f"L {x_fin},{y_fin}")
        formas.append(dict(type="path", path=d, layer="below",
                           line=dict(color=_rgba(color, .85), width=2.6), fillcolor="rgba(0,0,0,0)"))
        flechas.append((x_fin, y_fin, color))

    # Conectores
    for clave, yp in (("RFIC OK", y_ok), ("RFIC NOK", y_nok)):
        codo(META[1], y_meta, 26, PAD[0] - 0.4, yp, COLOR_CAJA[clave])
    for clave, yp, ys, hijos in (("RFIC OK", y_ok, ys_ok, hijos_ok), ("RFIC NOK", y_nok, ys_nok, hijos_nok)):
        for yh, (nm, _n) in zip(ys, hijos):
            codo(PAD[1], yp, 58.5, HIJO[0] - 0.4, yh, COL[nm])

    # Tarjetas
    imgs_chip = []
    xs_clic, ys_clic, claves_clic, textos = [], [], [], []
    xs_p, ys_p, claves_p, textos_p = [], [], [], []      # marcadores pequeños (píldoras y zona alta)
    for clave, etq, n, x0, x1, y, tam in nodos:
        col = COL.get(clave, GRIS)
        ya, yb = y - h / 2, y + h / 2
        bloque3d(x0, x1, ya, yb, rx, ry, 9 / px_y, 4 / (11.0 * escala),
                 _rgba(col, .20), col, _rgba(col, .50), ancho=2)
        pc = 100.0 if clave == "Meta" else pct(n, n_meta)
        # barra de avance (sobre la meta)
        anc = (x1 - x0) - 2 * rx - 0.4
        formas.append(dict(type="rect", layer="below", line_width=0, fillcolor="rgba(255,255,255,.14)",
                           x0=x0 + rx + 0.2, x1=x0 + rx + 0.2 + anc, y0=ya + 0.07, y1=ya + 0.07 + 0.05))
        formas.append(dict(type="rect", layer="below", line_width=0, fillcolor=col,
                           x0=x0 + rx + 0.2, x1=x0 + rx + 0.2 + anc * min(pc, 100) / 100,
                           y0=ya + 0.07, y1=ya + 0.07 + 0.05))
        h_px = h * px_y
        anot.append(dict(x=x0 + 1.4, y=y, yshift=0.14 * h_px, text=f"<b>{n:,}</b>", showarrow=False,
                         font=dict(size=min(tam * 1.14, 0.40 * h_px), color="#ffffff"),
                         xanchor="left", yanchor="middle"))
        anot.append(dict(x=x0 + 1.4, y=y, yshift=-0.2 * h_px, text=f"<b>{etq}</b>", showarrow=False,
                         font=dict(size=min(16.5 * escala, 0.21 * h_px), color=TXT.get(clave, col)),
                         xanchor="left", yanchor="middle"))
        if clave != "Meta":
            anot.append(dict(x=x1 - 1.2, y=y, yshift=0.14 * h_px, text=f"<b>{pc:.0f}%</b>",
                             showarrow=False, font=dict(size=min(23.5 * escala, 0.33 * h_px),
                                                        color="#ffffff"),
                             xanchor="right", yanchor="middle"))
        abajo = clave in CLAVES_ABAJO
        if clave in divisiones:
            # Claro / Cosite: dos píldoras FUERA de la tarjeta, unidas a ella por un conector
            n_cl, n_co = divisiones[clave]
            fs = min(13.5 * escala, 0.23 * h_px)
            pad = 2
            ppu = 11.0 * escala if escala else 11.0        # píxeles por unidad horizontal (aprox.)
            hp = 0.34                                        # alto de la píldora (unidades y)
            rxp, ryp = 6 * escala * 100 / 1400, 6 * escala / px_y
            pils = []
            # Cosite = relleno azul (siempre); Claro = solo contorno con el color de la tarjeta
            for sub, n_sub, col_f, col_b, col_c in (
                    ("Cosite", n_co, "rgba(40,120,215,.78)", "#7fc0ff", "rgba(18,60,135,.95)"),
                    ("Claro", n_cl, _rgba(col, .16), aclarar(col, .15), _rgba(col, .50))):
                wu = (len(f"{sub} {n_sub:,}") * 0.62 * fs + 2 * (pad + 1) + 8) / ppu
                pils.append((sub, n_sub, col_f, col_b, col_c, wu))
            col_con = _rgba(col, .85)
            if abajo:
                # debajo de la tarjeta, lado a lado y centradas; el conector baja del centro y se reparte
                gap_u = 10 / ppu
                tot = sum(p[5] for p in pils) + gap_u
                xi = (x0 + x1) / 2 - tot / 2
                yp = ya - 0.62
                y_t = yp + hp / 2 + 0.16                    # altura de la barra horizontal del conector
                cx_p = []
                for sub, n_sub, col_f, col_b, col_c, wu in pils:
                    cx_p.append((xi, xi + wu)); xi += wu + gap_u
                xm = (x0 + x1) / 2
                formas.append(dict(type="path", layer="below", fillcolor="rgba(0,0,0,0)",
                                   line=dict(color=col_con, width=2.6),
                                   path=(f"M {xm},{ya} L {xm},{y_t} M {(cx_p[0][0] + cx_p[0][1]) / 2},{y_t} "
                                         f"L {(cx_p[1][0] + cx_p[1][1]) / 2},{y_t} "
                                         f"M {(cx_p[0][0] + cx_p[0][1]) / 2},{y_t} L {(cx_p[0][0] + cx_p[0][1]) / 2},{yp + hp / 2} "
                                         f"M {(cx_p[1][0] + cx_p[1][1]) / 2},{y_t} L {(cx_p[1][0] + cx_p[1][1]) / 2},{yp + hp / 2}")))
                pos = [(p, cx_p[k][0], cx_p[k][1], yp) for k, p in enumerate(pils)]
            else:
                # a la derecha de la tarjeta, una sobre otra; el conector sale del borde y se bifurca
                xb_c = x1 + 1.3
                xa0 = x1 + 2.1
                ys_pp = (y + 0.2, y - 0.2)
                formas.append(dict(type="path", layer="below", fillcolor="rgba(0,0,0,0)",
                                   line=dict(color=col_con, width=2.6),
                                   path=(f"M {x1},{y} L {xb_c},{y} M {xb_c},{ys_pp[0]} L {xb_c},{ys_pp[1]} "
                                         f"M {xb_c},{ys_pp[0]} L {xa0 - 0.4},{ys_pp[0]} "
                                         f"M {xb_c},{ys_pp[1]} L {xa0 - 0.4},{ys_pp[1]}")))
                for yy_ in ys_pp:
                    flechas.append((xa0 - 0.4, yy_, col))
                pos = [(p, xa0, xa0 + p[5], ys_pp[k]) for k, p in enumerate(pils)]
            for (sub, n_sub, col_f, col_b, col_c, wu), xa_p, xb_p, yp in pos:
                # la píldora se dibuja en coordenadas del gráfico: lo que se ve es lo que se pulsa
                bloque3d(xa_p, xb_p, yp - hp / 2, yp + hp / 2, rxp, ryp, 5 / px_y, 3 / ppu,
                         col_f, col_b, col_c, ancho=1.6, gloss=1.2)
                anot.append(dict(
                    x=(xa_p + xb_p) / 2, y=yp, showarrow=False,
                    text=f"{sub} <b>{n_sub:,}</b>", font=dict(size=fs, color="#ffffff"),
                    xanchor="center", yanchor="middle"))
                for fx_ in ((xa_p + (xb_p - xa_p) * 0.28), (xa_p + (xb_p - xa_p) * 0.72)):
                    xs_p.append(fx_); ys_p.append(yp); claves_p.append(f"{clave}::{sub}")
                    textos_p.append(f"<b>{clave} · {sub}</b><br>{n_sub:,} sitios")
        # marcadores grandes que abren la caja completa
        for fx in (x0 + 0.2 * (x1 - x0), (x0 + x1) / 2, x0 + 0.8 * (x1 - x0)):
            xs_clic.append(fx); ys_clic.append(y); claves_clic.append(clave)
            textos.append(f"<b>{etq}</b><br>{n:,} sitios · {pc:.0f}% de la meta")

    # Selector de región dentro del gráfico (casillas clicables)
    if con_chips:
        regs = ["Todas"] + list(regiones)
        ancho, sep, hch = 13.5, 1.2, 0.5
        x_ini = 50 - (len(regs) * ancho + (len(regs) - 1) * sep) / 2 + 4
        yc = R + 1.2
        ya, yb = yc - hch / 2, yc + hch / 2
        rxc, ryc = (hch * px_y / 2) * 100 / 1400, hch / 2
        anot.append(dict(x=x_ini - 1.5, y=yc, text="<b>Región</b>", showarrow=False,
                         font=dict(size=15 * escala, color="#c9b8ba"), xanchor="right", yanchor="middle"))
        for k, rg in enumerate(regs):
            x0 = x_ini + k * (ancho + sep)
            x1 = x0 + ancho
            activo = rg == region_sel
            imgs_chip.append(dict(
                source=chip_degradado(activo, round((ancho * 11.0 * escala) / (hch * px_y) * 2) / 2),
                xref="x", yref="y", x=x0 - 0.25, y=yb + 0.03, sizex=ancho + 0.5, sizey=hch + 0.06,
                xanchor="left", yanchor="top", sizing="stretch", layer="above", opacity=1))
            etq_r = "Todas" if rg == "Todas" else rg.replace("Bogota ", "").replace("Bogotá ", "")
            anot.append(dict(x=(x0 + x1) / 2, y=yc + 0.055 * (hch + 0.06), text=f"<b>{etq_r}</b>", showarrow=False,
                             font=dict(size=17.5 * escala, color="#ffffff" if activo else "#d9c9cb"),
                             xanchor="center", yanchor="middle"))
            for fx in (x0 + 0.25 * ancho, (x0 + x1) / 2, x0 + 0.75 * ancho):
                xs_clic.append(fx); ys_clic.append(yc); claves_clic.append("reg::" + rg)
                textos.append(f"<b>{etq_r}</b>")

    # Puntas de flecha
    fig = go.Figure()
    fig.add_trace(go.Scatter(
        x=[f[0] for f in flechas], y=[f[1] for f in flechas], mode="markers",
        hoverinfo="skip", showlegend=False,
        marker=dict(symbol="triangle-right", size=10, color=[f[2] for f in flechas])))
    fig.add_trace(go.Scatter(
        x=xs_clic, y=ys_clic, mode="markers", showlegend=False, customdata=claves_clic,
        marker=dict(symbol="square", size=58, color="rgba(255,255,255,0.01)"),
        unselected=dict(marker=dict(opacity=0.01)), selected=dict(marker=dict(opacity=0.01)),
        text=textos, hovertemplate="%{text}<extra></extra>"))
    if xs_p:
        fig.add_trace(go.Scatter(
            x=xs_p, y=ys_p, mode="markers", showlegend=False, customdata=claves_p,
            marker=dict(symbol="square", size=22, color="rgba(255,255,255,0.01)"),
            unselected=dict(marker=dict(opacity=0.01)), selected=dict(marker=dict(opacity=0.01)),
            text=textos_p, hovertemplate="%{text}<extra></extra>"))

    if not spi_uri and not sin_titulo:
        anot.append(dict(xref="paper", yref="paper", x=0.5, y=1.0, text=f"<b>{titulo_txt}</b>",
                         showarrow=False, font=dict(size=min(30 * escala, 36), color="#ffffff"),
                         bgcolor="#e2231a", bordercolor="#ffffff", borderwidth=2, borderpad=10,
                         yanchor="bottom"))
    fig.update_layout(
        shapes=formas, annotations=anot, height=alto, clickmode="event+select", dragmode=False,
        paper_bgcolor="#0a0507", plot_bgcolor="rgba(0,0,0,0)", margin=dict(l=10, r=10, t=int((84 + extra_t) * escala), b=10),
        showlegend=False, hoverlabel=dict(bgcolor="#2a1a1d", font_size=14, font_color="#ffffff"),
        xaxis=dict(visible=False, range=[0, 100], fixedrange=True),
        yaxis=dict(visible=False, range=[0.15, y_top], fixedrange=True))
    for _im in imgs_chip:
        fig.add_layout_image(_im)
    if logo_uri:
        # El logo va en la esquina inferior izquierda, debajo de la caja Meta
        uri, aspecto = logo_uri
        y_base = 0.45
        alto_logo = max(min(2.4, (y_meta - h / 2 - 0.25) - y_base), 0.6)
        fig.add_layout_image(dict(
            source=uri, xref="x", yref="y", x=1.0, y=y_base, xanchor="left", yanchor="bottom",
            sizex=28.5, sizey=alto_logo, sizing="contain", layer="above", opacity=1))
    if spi_uri:
        uri_s, asp_s = spi_uri
        mt_px = (84 + extra_t) * escala
        plot_h = alto - mt_px - 10
        caja_px = mt_px - 22
        fig.add_layout_image(dict(
            source=uri_s, xref="paper", yref="paper", x=0.5, y=1 + 8 / plot_h,
            xanchor="center", yanchor="bottom", sizex=0.94, sizey=caja_px / plot_h,
            sizing="contain", layer="above", opacity=1))
    fig.add_layout_image(dict(
        source=fondo_oscuro(1400, alto), xref="paper", yref="paper", x=0, y=1, sizex=1, sizey=1,
        xanchor="left", yanchor="top", sizing="stretch", layer="below"))
    mapa = {(round(x, 3), round(y, 3)): k for x, y, k in zip(xs_clic + xs_p, ys_clic + ys_p, claves_clic + claves_p)}
    return fig, mapa


with tab_p:
    if det is None:
        st.info("Esta pestaña necesita el cálculo desde la pestaña Sitios o el modo lista + RF + baseline.")
    else:
        dall = det[det["Territorio"].isin(sel_terr)].copy()
        dall["Bloque RFIC"], dall["Caja presentación"] = clasificar_presentacion(dall)
        det.loc[dall.index, "Bloque RFIC"] = dall["Bloque RFIC"]
        det.loc[dall.index, "Caja presentación"] = dall["Caja presentación"]
        cajas_ok = ["Integrados", "En instalación", "Pendiente de instalar"]
        cajas_nok = ["Pendiente carga TSS", "TSS pendientes", "Aval Cosite", "Transmisión"]
        extras = ["Obra civil", "Carga negada", "Otros"]
        cuenta_all = dall["Caja presentación"].value_counts()

        # Región: se elige con las casillas dentro del gráfico
        reg_opciones = ["Todas"] + list(sel_terr)
        region_p = st.session_state.get("_pres_region", "Todas")
        if region_p not in reg_opciones:
            region_p = st.session_state["_pres_region"] = "Todas"

        if not presentacion:
            ct1, ct2, ct3 = st.columns([3, 2, 2])
            ct1.text_input("Título", "MODERNIZACIÓN R4 - 4Q", key="pres_titulo")
            ct2.text_input("Etiqueta de la meta", "Meta 4Q", key="pres_meta")
            ct3.select_slider("Tamaño del gráfico", ["Compacto", "Normal", "Grande"],
                              value="Normal", key="pres_tam2")
            logo_up = st.file_uploader("Cambiar el logo (opcional)", type=["png", "jpg", "jpeg"],
                                       key="pres_logo",
                                       help="La app ya trae el logo TEAM R4 + Claro. Sube otro "
                                            "archivo solo si quieres reemplazarlo en esta sesión.")
            if logo_up is not None:
                st.session_state["_pres_logo_v"] = logo_up.getvalue()
            else:
                st.session_state.pop("_pres_logo_v", None)
            st.session_state["_pres_tam_v"] = st.session_state.get("pres_tam2", "Normal")
            st.multiselect(
                "Cajas adicionales dentro de la meta", extras,
                default=[e for e in extras if cuenta_all.get(e, 0) > 0], key="pres_extras",
                format_func=lambda e: f"{e} ({int(cuenta_all.get(e, 0))})",
                help="La meta es la suma de RFIC OK + RFIC NOK. Quita aquí las cajas que no "
                     "deban contarse (por ejemplo Carga negada u Otros).")
            # Se copian a claves propias: los widgets ocultos pierden su valor en modo presentación
            st.session_state["_pres_titulo_v"] = st.session_state.get("pres_titulo", "MODERNIZACIÓN R4 - 4Q")
            st.session_state["_pres_meta_v"] = st.session_state.get("pres_meta", "Meta 4Q")
            st.session_state["_pres_extras_v"] = list(st.session_state.get(
                "pres_extras", [e for e in extras if cuenta_all.get(e, 0) > 0]))
        escala_p = {"Compacto": 0.85, "Normal": 1.0, "Grande": 1.2}.get(
            st.session_state.get("_pres_tam_v", "Normal"), 1.0)
        logo_bytes = st.session_state.get("_pres_logo_v")
        if logo_bytes is None:
            logo_bytes = base64.b64decode(LOGO_TEAM_R4_B64)
        logo_uri = None
        if logo_bytes:
            logo_uri = preparar_logo(logo_bytes)
        spi_uri = None
        if f_spi is not None:
            try:
                _mes_hoy = datetime.datetime.now(ZoneInfo("America/Bogota")).month
                _spi_d = spi_leer(f_spi.getvalue(), _mes_hoy, "centro")
                spi_uri = spi_imagen(_spi_d, f"W{datetime.datetime.now(ZoneInfo('America/Bogota')).isocalendar()[1]}")
                _mes_sem = next((m["semanas"] for m in _spi_d["meses"]
                                 if _plano(m["mes"]) == _plano(_spi_d.get("mes_actual", ""))), [])
                _plan_spi = {}
                _mact = next((m for m in _spi_d["meses"] if _plano(m["mes"]) == _plano(_spi_d.get("mes_actual", ""))), None)
                if _mact and "Semanal" in _mact["filas"]:
                    for _w, _v in zip(_mact["semanas"], _mact["filas"]["Semanal"]):
                        try:
                            _plan_spi[int(str(_w).lstrip("Ww"))] = int(round(_v[0]))
                        except (TypeError, ValueError):
                            pass
                if not presentacion:
                    st.caption(f"📈 Cuadro SPI {_spi_d['trimestre']}: {_spi_d['regional']} · "
                               f"{len(_spi_d['meses'])} meses · archivo {f_spi.name}. Reemplaza al título del gráfico.")
            except Exception as e:  # noqa: BLE001
                _msg = ("el archivo no es un Excel .xlsx válido" if "zip" in str(e).lower() else str(e))
                st.warning(f"No pude leer el SPI: {_msg}. Se muestra el título en su lugar.")
        titulo_p = st.session_state.get("_pres_titulo_v", "MODERNIZACIÓN R4 - 4Q")
        meta_p = st.session_state.get("_pres_meta_v", "Meta 4Q")
        extras_sel = st.session_state.get(
            "_pres_extras_v", [e for e in extras if cuenta_all.get(e, 0) > 0])
        incluidas = cajas_ok + cajas_nok + [e for e in extras if e in extras_sel]
        st.session_state["_pres_incluir"] = incluidas

        dreg = dall if region_p == "Todas" else dall[dall["Territorio"] == region_p]
        dp = dreg[dreg["Caja presentación"].isin(incluidas)]
        n_meta = len(dp)
        n_ok = int((dp["Bloque RFIC"] == "RFIC OK").sum())
        cuenta = dp["Caja presentación"].value_counts()
        extras_nok = [c for c in extras if c in extras_sel and cuenta_all.get(c, 0) > 0]
        hijos_ok = [(c, int(cuenta.get(c, 0))) for c in cajas_ok]
        hijos_nok = [(c, int(cuenta.get(c, 0))) for c in cajas_nok + extras_nok]
        titulo_arbol = titulo_p
        # Dentro de las cajas Pendiente de instalar / Pendiente carga TSS / TSS pendientes:
        # cuántos sitios son de Claro y cuántos de Cosite (columna Propietario Estructura del baseline)
        divisiones_p = {}
        for _caja in CAJAS_CLARO_COSITE:
            _sub = dp[dp["Caja presentación"] == _caja]
            _n_co = int((claro_o_cosite(_sub) == "Cosite").sum())
            divisiones_p[_caja] = (len(_sub) - _n_co, _n_co)
        _nok = dp[dp["Bloque RFIC"] == "RFIC NOK"]
        _n_co = int((claro_o_cosite(_nok) == "Cosite").sum())
        divisiones_p["RFIC NOK"] = (len(_nok) - _n_co, _n_co)

        if n_meta == 0:
            st.info("No hay sitios para esta selección.")
            if st.button("Ver todas las regiones", key="pres_reset_region"):
                st.session_state["_pres_region"] = "Todas"
                st.rerun()
        else:
            if spi_uri:
                # El cuadro SPI va en su propio gráfico (clicable) encima del árbol
                _cc = (crono_df["Plan (semana)"].dropna().astype(int).value_counts().to_dict()
                       if crono_df is not None else None)
                fig_spi, mapa_spi = spi_figura(spi_uri, _cc, escala_p)
                n_spi = st.session_state.get("_spi_n", 0)
                k_spi = f"clk_spi_{n_spi}"
                pto_s = leer_click(grafico_clic(fig_spi, k_spi), k_spi)
                if pto_s and mapa_spi:
                    try:
                        px_, py_ = float(pto_s.get("x", -1)), float(pto_s.get("y", -1))
                        clave_s = min(mapa_spi.items(),
                                      key=lambda kv: (kv[0][0] - px_) ** 2 + (kv[0][1] - py_) ** 2)[1]
                        st.session_state["_abrir_t4"] = (PREFIJO_SPI + clave_s, "Todos")
                    except (TypeError, ValueError):
                        pass
                    st.session_state["_spi_n"] = n_spi + 1
                    st.rerun()
                if _cc is None:
                    pista("ℹ️ Para ver los sitios del Plan al hacer clic, falta cargar el Crono "
                          "(barra lateral › «Crono», o agrégalo al agente del PC).")
                if _cc is not None:
                    _dif = [f"W{w} (SPI {n}, Crono {_cc.get(w, 0)})" for w, n in _plan_spi.items()
                            if _cc.get(w, 0) != n]
                    if _dif:
                        pista("⚠️ El Plan del SPI y el Crono no coinciden en: " + ", ".join(_dif) + ".")
                    else:
                        pista("👆 Haz clic en el Plan de una semana del cuadro SPI para ver sus sitios (del Crono).")
            fig_t, mapa_nodos = arbol_meta(titulo_arbol, meta_p, n_meta, n_ok, n_meta - n_ok,
                                           hijos_ok, hijos_nok, list(sel_terr), region_p,
                                           escala_p, logo_uri, None, divisiones_p, sin_titulo=bool(spi_uri))
            # La clave del gráfico cambia después de cada clic atendido: así la casilla clicada
            # no queda "seleccionada" y volver a pulsarla (o pulsar la misma tras cerrar la
            # ventana) cuenta como un clic nuevo y no como "quitar la selección".
            n_clk = st.session_state.get("_arbol_n", 0)
            k_arbol = f"clk_arbol_{n_clk}"
            pto = leer_click(grafico_clic(fig_t, k_arbol), k_arbol)
            if pto:
                clave_n = mapa_nodos.get((round(float(pto.get("x", -1)), 3),
                                          round(float(pto.get("y", -1)), 3)))
                if clave_n is None and mapa_nodos:
                    # el punto llegó con coordenadas ligeramente distintas: se toma la casilla más cercana
                    try:
                        px_, py_ = float(pto.get("x", -1)), float(pto.get("y", -1))
                        clave_n = min(mapa_nodos.items(),
                                      key=lambda kv: (kv[0][0] - px_) ** 2 + (kv[0][1] - py_) ** 2)[1]
                    except (TypeError, ValueError):
                        clave_n = None
                if clave_n and clave_n.startswith("reg::"):
                    st.session_state["_pres_region"] = clave_n[5:]
                    st.session_state["_arbol_n"] = n_clk + 1
                    st.rerun()
                elif clave_n:
                    st.session_state["_abrir_t4"] = (PREFIJO_PRES + clave_n,
                                                     region_p if region_p != "Todas" else "Todos")
                    st.session_state["_arbol_n"] = n_clk + 1
                    st.rerun()
            _ab = st.session_state.pop("_abrir_t4", None)
            if _ab:
                ir_a_detalle("t4", _ab[0], _ab[1])
            fuera = len(dreg) - n_meta
            if fuera > 0:
                pista(f"La lista tiene {len(dreg):,} sitios; {fuera:,} quedan fuera de la meta "
                      "por las cajas adicionales desmarcadas.")
        pista("👆 Haz clic en una región para filtrar, o en cualquier número para ver sus sitios.")
        if not presentacion:
            with st.expander("ℹ️ ¿Cómo se clasifica cada caja?"):
                st.markdown(
                    f"- **Meta**: suma de RFIC OK + RFIC NOK de la región elegida ({n_meta:,} sitios).\n"
                    f"- **RFIC OK**: cumple el criterio elegido en la barra lateral "
                    f"(*{criterio_rfic}*). Se divide en:\n"
                    "  - **Integrados**: tiene fecha de integración.\n"
                    "  - **En instalación**: tiene fecha de instalación pero no de integración.\n"
                    "  - **Pendiente de instalar**: RFIC OK sin fecha de instalación. Aquí irán "
                    "*Hardware* y *Acceso / MOS* cuando haya datos de HW completo y MOS.\n"
                    "- **RFIC NOK** (el resto), con este orden de prioridad:\n"
                    "  - **Aval Cosite**: la carga está en Cosite.\n"
                    "  - **Pendiente carga TSS**: sin TSS cargado.\n"
                    "  - **TSS pendientes**: TSS cargado pero sin aprobar.\n"
                    "  - **Transmisión**: TSS ok y CW Lista, sin Orden Tx.\n"
                    "  - Cajas extra que solo aparecen si tienen sitios: **Obra civil** (TSS ok sin "
                    "CW Lista), **Carga negada** y **Otros**.")

# ---- Tab 2: Por territorio -------------------------------------------------
with tab2:
    vista_t = st.radio("Ver", ["📈 Avance (%)", "⏳ Pendientes"], horizontal=True,
                       key="vista_terr", label_visibility="collapsed")
    if vista_t.startswith("📈"):
        st.subheader("% de avance por territorio (sobre el total de sitios de cada uno)")
        base = dfv.loc[h_total, sel_terr].replace(0, pd.NA)
        porc = (dfv.loc[hitos_embudo, sel_terr].div(base, axis=1) * 100).astype(float).round(1)

        heat = go.Figure(go.Heatmap(
            z=porc.values, x=sel_terr, y=porc.index,
            colorscale=ESCALA_SECUENCIAL, zmin=0, zmax=100,
            text=[[f"{val:.0f}%<br>({int(dfv.loc[h, t])})" for t, val in zip(sel_terr, fila)]
                  for h, fila in zip(porc.index, porc.values)],
            texttemplate="%{text}", xgap=2, ygap=2,
            hovertemplate="<b>%{x}</b> · %{y}<br>%{z:.1f}% del total<extra></extra>",
            colorbar=dict(title="%", ticksuffix="%"),
        ))
        layout_base(heat, 460)
        heat.update_yaxes(autorange="reversed", showgrid=False)
        st.plotly_chart(heat, use_container_width=True)

        st.subheader("Comparar un hito entre territorios")
        opciones = list(df.index)
        hito_sel = st.selectbox("Hito", opciones,
                                index=opciones.index(h_insrv) if h_insrv in opciones else 0)
        vals = dfv.loc[hito_sel, sel_terr]
        bar = go.Figure(go.Bar(
            x=sel_terr, y=vals.values,
            marker=dict(color=[color_terr[t] for t in sel_terr], cornerradius=4),
            text=[f"{int(x)} · {pct(x, dfv.loc[h_total, t]):.0f}%" for t, x in zip(sel_terr, vals.values)],
            textposition="outside", cliponaxis=False,
            hovertemplate="<b>%{x}</b><br>" + hito_sel + ": %{y}<extra></extra>",
        ))
        layout_base(bar, 360)
        bar.update_yaxes(range=[0, max(vals.max(), 1) * 1.2])
        bar.update_layout(clickmode="event+select")
        pto = leer_click(grafico_clic(bar, "clk_terr"), "clk_terr")
        if pto and pto.get("x") in sel_terr:
            ir_a_detalle("t4", hito_sel, pto["x"])
        pista("👆 Haz clic en un territorio para ver sus sitios abajo.")

    else:
        st.subheader("Sitios pendientes por hito y territorio")
        st.caption("Pendiente = Total sitios del territorio − sitios que ya cumplen el hito.")
        hitos_pend = [h for h in hitos_embudo if h != h_total]
        pend = pd.DataFrame(
            {t: [int(dfv.loc[h_total, t] - dfv.loc[h, t]) for h in hitos_pend] for t in sel_terr},
            index=hitos_pend,
        )
        pend["Total"] = pend.sum(axis=1)
        pend.index.name = "Hito"

        fig_p = go.Figure()
        for t in sel_terr:
            fig_p.add_bar(name=t, y=hitos_pend, x=pend[t], orientation="h",
                          marker=dict(color=color_terr[t], line=dict(width=0)),
                          hovertemplate="<b>" + t + "</b><br>%{y}: %{x} pendientes<extra></extra>")
        fig_p.update_layout(barmode="stack", bargap=.35)
        layout_base(fig_p, 440)
        fig_p.update_yaxes(autorange="reversed", showgrid=False)
        fig_p.update_xaxes(showgrid=True, gridcolor="rgba(128,128,128,.18)")
        fig_p.update_layout(clickmode="event+select")
        pto = leer_click(grafico_clic(fig_p, "clk_pend"), "clk_pend")
        if pto and pto.get("y") in hitos_pend:
            i = pto.get("curve_number")
            terr_clic = sel_terr[i] if isinstance(i, int) and 0 <= i < len(sel_terr) else "Todos"
            ir_a_detalle("t4", pto["y"], terr_clic, "Pendientes")
        pista("👆 Haz clic en un tramo de color para ver los sitios pendientes de ese "
                   "territorio y hito.")

        ev_pend = tabla_clicable(pend, "clk_pend_tabla", use_container_width=True)
        clic_en_tabla(ev_pend, "clk_pend_tabla", pend, "t4", "Pendientes")


# ---- Tab Carga -------------------------------------------------------------
with tab_c:
    dc = det[det["Territorio"].isin(sel_terr)]
    n_c = len(dc)
    cuentas = dc["Estado carga"].value_counts()
    extra = [e for e in cuentas.index if e not in ORDEN_CARGA]  # estados no previstos
    estados = [e for e in ORDEN_CARGA + extra if cuentas.get(e, 0) > 0 or e in ORDEN_CARGA[:4]]
    st.caption("Estado de la carga de cada sitio (columna *carga*). Si un sitio tiene varios "
               "trabajos con estados distintos, se muestra el más crítico: "
               "Negado › Cosite › Pendiente › Viable.")

    cols_e = st.columns(len(estados))
    for ce, e in zip(cols_e, estados):
        n = int(cuentas.get(e, 0))
        color = COLOR_CARGA.get(e, GRIS)
        with ce, st.container(border=True):
            html(f"""<div style="border-left:5px solid {color};padding-left:10px">
                       <div style="font-size:.85rem;opacity:.75">{e}</div>
                       <div style="font-size:1.9rem;font-weight:700;line-height:1.2">{n:,}</div>
                       <div style="font-size:.8rem;opacity:.65">{pct(n, n_c):.0f}% de {n_c:,} sitios</div>
                     </div>""")
            if (not presentacion) and st.button("Ver sitios", key=f"btn_carga_{e}", disabled=n == 0,
                         use_container_width=True):
                ir_a_detalle("t4", PREFIJO_CARGA + e, "Todos")

    with st.container(border=True):
        titulo("Carga por territorio", "Porcentaje de sitios de cada territorio por estado. "
               "Haz clic en un tramo para ver sus sitios.")
        tc = pd.crosstab(dc["Territorio"], dc["Estado carga"]).reindex(
            index=sel_terr, columns=estados, fill_value=0)
        fig_c = go.Figure()
        for e in estados:
            n_e = tc[e].values
            tot_t = tc.sum(axis=1).replace(0, 1).values
            p_e = n_e / tot_t * 100
            fig_c.add_bar(
                name=e, y=list(tc.index), x=p_e, orientation="h",
                marker=dict(color=COLOR_CARGA.get(e, GRIS), line=dict(width=0)),
                text=[f"{p:.0f}%" if p >= 7 else "" for p in p_e], textposition="inside",
                insidetextanchor="middle", textfont=dict(size=13, color="#ffffff"),
                customdata=n_e,
                hovertemplate="<b>%{y}</b> · " + e + "<br>%{customdata} sitios · %{x:.1f}%<extra></extra>")
        fig_c.update_layout(barmode="stack", bargap=.35, clickmode="event+select")
        layout_base(fig_c, 120 + 52 * len(tc))
        fig_c.update_xaxes(range=[0, 100], ticksuffix="%", showgrid=False)
        fig_c.update_yaxes(autorange="reversed", showgrid=False)
        pto = leer_click(grafico_clic(fig_c, "clk_carga"), "clk_carga")
        if pto:
            i = pto.get("curve_number")
            if isinstance(i, int) and 0 <= i < len(estados) and pto.get("y") in sel_terr:
                ir_a_detalle("t4", PREFIJO_CARGA + estados[i], pto["y"])

        with st.expander("Ver números por territorio"):
            tabla_c = tc.copy()
            tabla_c["Total"] = tabla_c.sum(axis=1)
            st.dataframe(tabla_c, use_container_width=True)


# ---- Tab 4: Tabla ----------------------------------------------------------
with tab4:
    st.subheader(f"Hoja Resumen · {fuente}")
    mostrar = dfv.copy()
    if h_total:
        mostrar["% del total"] = (mostrar["Total"] / max(total, 1) * 100).round(1)

    # Celdas que difieren del Excel (solo tiene sentido en la vista recalculada)
    celdas_dif = set()
    if fuente == FUENTE_RECALC:
        todos = set(sel_terr) == set(territorios)
        for d in diferencias:
            if d["Columna"] in sel_terr or (d["Columna"] == "Total" and todos):
                celdas_dif.add((d["Hito"], d["Columna"]))

    def resaltar(data):
        estilos = pd.DataFrame("", index=data.index, columns=data.columns)
        for h, c in celdas_dif:
            if h in estilos.index and c in estilos.columns:
                estilos.loc[h, c] = ("background-color: #eda100; color: #1a1a19; "
                                     "font-weight: 700;")
        return estilos

    vista = st.radio("Vista", ["🗂️ Tarjetas", "📋 Tabla"], horizontal=True,
                     key="vista_resumen", label_visibility="collapsed")
    corto = lambda t: t.replace("Bogota ", "").replace("Bogotá ", "")  # noqa: E731

    if vista.startswith("🗂️"):
        hitos_t = list(df.index)
        n_col = 4
        for i0 in range(0, len(hitos_t), n_col):
            fila_c = st.columns(n_col)
            for cc, h in zip(fila_c, hitos_t[i0:i0 + n_col]):
                n = int(dfv.loc[h, "Total"])
                es_total_h = h == h_total
                color = (GRIS if es_total_h else VERDE if h == h_insrv
                         else "#d6453d" if h == h_neg else "#5598e7" if h == h_cos else AZUL)
                avance = 100 if es_total_h else pct(n, total)
                dif_h = sorted({c for (hh, c) in celdas_dif if hh == h})
                aviso = (f'<div style="font-size:.75rem;color:#b07a00;margin-top:2px">'
                         f'⚠ corregido vs. Excel ({", ".join(corto(x) for x in dif_h)})</div>'
                         if dif_h else "")
                por_terr = " · ".join(
                    f'<span style="color:{color_terr.get(t, GRIS)}">●</span> {corto(t)} '
                    f'<b>{int(dfv.loc[h, t])}</b>' for t in sel_terr
                    if t != SIN_TERRITORIO or int(dfv.loc[h, t]) > 0)
                with cc, st.container(border=True):
                    html(f"""<div style="border-left:5px solid {color};padding-left:10px">
                               <div style="font-size:.85rem;opacity:.75">{h}</div>
                               <div style="font-size:1.9rem;font-weight:700;line-height:1.2">{n:,}</div>
                               <div style="font-size:.8rem;opacity:.65">
                                 {"sitios del proyecto" if es_total_h else f"{avance:.0f}% de {total:,} sitios"}</div>
                               <div style="height:5px;border-radius:3px;background:rgba(128,128,128,.2);margin:6px 0">
                                 <div style="height:5px;border-radius:3px;width:{min(avance, 100):.0f}%;background:{color}"></div></div>
                               <div style="font-size:.72rem;opacity:.8;line-height:1.5">{por_terr}</div>
                               {aviso}
                             </div>""")
                    if det is not None and (not presentacion) and st.button("Ver sitios", key=f"btn_res_{h}",
                                                     use_container_width=True):
                        ir_a_detalle("t4", h, "Todos")
        st.caption("Cada tarjeta muestra el total, el avance sobre el total de sitios y el "
                   "desglose por territorio. Para ver un territorio específico, cambia a la "
                   "vista 📋 Tabla y haz clic en la casilla.")
    else:
        ev_tabla = tabla_clicable(
            mostrar.style
            .background_gradient(cmap="Blues", subset=sel_terr + ["Total"], axis=None)
            .apply(resaltar, axis=None)
            .format({"% del total": "{:.1f}%"} if h_total else {}),
            "clk_tabla", use_container_width=True, height=470,
        )
        clic_en_tabla(ev_tabla, "clk_tabla", mostrar, "t4", "Cumplen")
        if det is not None:
            pista("👆 Haz clic en una casilla: se abre una ventana con los sitios de ese hito "
                       "y territorio. La columna *Total* muestra todos los territorios.")
            if st.session_state.get("_sin_clic_clk_tabla"):
                st.warning("Esta versión de Streamlit no permite hacer clic en casillas "
                           f"(tengo la {getattr(st, '__version__', '?')}; hace falta 1.49 o más). "
                           "Actualiza `requirements.txt` y reinicia la app (Manage app → Reboot). "
                           "Mientras tanto usa el panel 🔍 de abajo. "
                           f"Detalle: {st.session_state['_sin_clic_clk_tabla']}")
            if not presentacion:
                with st.expander("🛠 Diagnóstico del clic"):
                    st.caption(f"Streamlit {getattr(st, '__version__', '?')} · casilla recibida: "
                               f"{st.session_state.get('_dbg_clk_tabla', [])}")
    if celdas_dif:
        st.caption(f"🟨 {len(celdas_dif)} celda(s) resaltada(s): el valor corregido es distinto "
                   f"al de la pestaña Resumen del Excel. Detalle en 🔧 Correcciones.")
    _dest = {(list(mostrar.index).index(h), c) for (h, c) in celdas_dif if h in mostrar.index}
    _tab = mostrar.rename_axis("Hito")
    if not presentacion:
        st.download_button(
            "⬇️ Descargar Excel",
            excel_bytes(_tab, "Resumen", f"Resumen · {fuente}", indice=True, destacar=_dest),
            file_name=f"resumen_{'recalculado' if fuente == FUENTE_RECALC else 'excel'}.xlsx",
            mime=XLSX_MIME,
        )
    if not presentacion:
        with st.expander("🔍 Explorar sitios por hito, territorio o etapa"):
            panel_detalle("t4")

# ---- Tab 5: Correcciones ---------------------------------------------------
def vista_correcciones_excel():
    st.subheader("Diferencias entre el Resumen del Excel y el recálculo")
    if df_recalc is None:
        st.info(error_recalc)
    elif not diferencias:
        st.success("El Resumen del Excel coincide con el recálculo desde la pestaña Sitios.")
    else:
        st.caption("El recálculo cuenta los sitios de la pestaña **Sitios** del proyecto "
                   f"**{total_col}** que tienen fecha en cada hito, igual que las fórmulas "
                   "del Resumen, pero sin sus errores de referencia. El Excel no se modifica.")

        def motivo(d):
            if d["Columna"] == SIN_TERRITORIO:
                return "Sitio sin región en Sitios: el Excel no lo cuenta en ningún territorio"
            if d["Columna"] == "Total":
                return "El total del Excel no coincide con la suma de territorios"
            return "Fórmula del Resumen con referencia errada (#REF!, otro territorio u otra columna)"

        tabla = pd.DataFrame(diferencias)
        tabla["Diferencia"] = tabla["Recalculado"] - tabla["Excel"]
        tabla["Motivo"] = tabla.apply(motivo, axis=1)
        st.dataframe(tabla, hide_index=True, use_container_width=True)

    if sin_terr is not None and len(sin_terr):
        st.markdown(f"**Sitios del proyecto sin región ({len(sin_terr)})** — corregir en la "
                    "pestaña `moder` o en la columna B de `Sitios`:")
        st.dataframe(sin_terr, hide_index=True, use_container_width=True)

    h_rfic = buscar(df, "RFIC-OK")
    if (h_rfic and df_recalc is not None and criterio_rfic == RFIC_COMBINADO
            and int(df_recalc.loc[h_rfic, "Total"]) == 0):
        st.info("**RFIC-OK está en 0:** ningún sitio tiene fecha en TSS OK, obra civil y "
                "diseño TX a la vez.")
    elif h_rfic and df_recalc is not None and int(df_recalc.loc[h_rfic, "Total"]) == 0:
        st.info("**RFIC-OK sigue en 0 aunque ya está bien calculado:** en Sitios un sitio "
                "solo cuenta si **todos** sus trabajos tienen fecha de RFIC, y casi ningún "
                "trabajo la tiene en la pestaña RF. Es un tema de los datos de origen, "
                "no de la fórmula.")


def vista_calidad():
    st.subheader("Calidad de los datos cargados")
    c1, c2, c3 = st.columns(3)
    c1.metric("Sitios en la lista", f"{calidad['n_sitios']:,}")
    c2.metric("Trabajos de RF considerados", f"{calidad['n_trabajos']:,}")
    c3.metric("Sitios sin trabajos en RF", f"{len(calidad['sin_trabajos']):,}")
    st.caption("MasterPlan incluidos: " + ", ".join(calidad["planes"]) + ". "
               "Un sitio cumple un hito cuando **todos** sus trabajos de esos MasterPlan tienen "
               "fecha en la columna correspondiente de RF.")

    if len(sin_terr):
        st.markdown(f"**Sitios sin territorio ({len(sin_terr)})** — revisa el nombre en "
                    "baseline o la columna *Territorio Comercial*:")
        st.dataframe(sin_terr, hide_index=True, use_container_width=True)
    if len(calidad["sin_trabajos"]):
        st.markdown(f"**Sitios sin trabajos en RF ({len(calidad['sin_trabajos'])})** — no "
                    "aparecen en RF con los MasterPlan elegidos (pueden estar bajo otro plan "
                    "o faltar en el export):")
        st.dataframe(calidad["sin_trabajos"], hide_index=True, use_container_width=True)
    if calidad["faltantes"]:
        st.warning("Columnas que no encontré en RF: " + ", ".join(calidad["faltantes"]))
    if not len(sin_terr) and not len(calidad["sin_trabajos"]) and not calidad["faltantes"]:
        st.success("Todos los sitios tienen territorio y trabajos en RF.")

    h_rfic = buscar(df, "RFIC-OK")
    if h_rfic and int(df.loc[h_rfic, "Total"]) == 0 and criterio_rfic == RFIC_COMBINADO:
        st.info("**RFIC-OK está en 0:** ningún sitio tiene TSS ok, CW Lista y Orden Tx con "
                "fecha en todos sus trabajos.")
    elif h_rfic and int(df.loc[h_rfic, "Total"]) == 0:
        st.info("**RFIC-OK está en 0:** casi ningún trabajo tiene fecha de RFIC en RF, y un "
                "sitio solo cuenta cuando todos sus trabajos la tienen. Es un tema de los "
                "datos de origen.")


if tab5 is not None:
    with tab5:
        if modo_arch:
            vista_calidad()
        else:
            vista_correcciones_excel()
