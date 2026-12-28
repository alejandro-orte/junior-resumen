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


# ---------------------------------------------------------------------------
# Anotaciones por sitio: forecast de instalación / integración y oferente
# Se guardan en GitHub (rama «datos», archivo anotaciones.csv) y el agente del PC las copia
# a un Excel. Cada fila va unida al sitio por su nombre.
# ---------------------------------------------------------------------------
ARCH_ANOT = "anotaciones.csv"
ARCH_OFER = "oferentes.json"
COLS_ANOT = ["Sitio", "Territorio", "Etapa", "Forecast instalación", "Semana instalación",
             "Forecast integración", "Semana integración", "Oferente", "Actualizado"]
COLS_ANOT_EDIT = ["Forecast instalación", "Forecast integración", "Oferente"]
COLS_ANOT_VISTA = ["Forecast instalación", "Semana instalación", "Forecast integración",
                   "Semana integración", "Oferente"]


def _semana_iso(f) -> str:
    if f is None or pd.isna(f):
        return ""
    return f"W{pd.Timestamp(f).isocalendar()[1]}"


def _anot_fecha(v):
    """Fecha como texto ISO (aaaa-mm-dd) o '' si está vacía."""
    if v is None or (not isinstance(v, str) and pd.isna(v)) or str(v).strip() == "":
        return ""
    try:
        return pd.Timestamp(v).strftime("%Y-%m-%d")
    except Exception:  # noqa: BLE001
        return ""


def _anot_vacio() -> pd.DataFrame:
    return pd.DataFrame({c: pd.Series(dtype="object") for c in COLS_ANOT})


def _anot_desde_csv(crudo) -> pd.DataFrame:
    """CSV guardado → tabla con las fechas como fecha y las semanas recalculadas."""
    if not crudo:
        df = _anot_vacio()
    else:
        try:
            df = pd.read_csv(io.StringIO(_decodificar_pub(crudo)), dtype=str).fillna("")
        except Exception:  # noqa: BLE001
            df = _anot_vacio()
    for c in COLS_ANOT:
        if c not in df.columns:
            df[c] = ""
    df = df[COLS_ANOT].copy()
    for c in ("Forecast instalación", "Forecast integración"):
        df[c] = pd.to_datetime(df[c].map(_anot_fecha), errors="coerce")
    df["Semana instalación"] = df["Forecast instalación"].map(_semana_iso)
    df["Semana integración"] = df["Forecast integración"].map(_semana_iso)
    return df


def _anot_leer_fresco(nombre):
    """Lee el archivo sin usar la memoria (para guardar sin pisar lo que otro acaba de poner)."""
    cfg = gh_cfg()
    if cfg:
        return gh_leer(cfg, f"{RUTA_GH}/{nombre}")
    try:
        return (DIR_PUB / nombre).read_bytes()
    except Exception:  # noqa: BLE001
        return None


def _anot_escribir(nombre, datos: bytes, mensaje):
    cfg = gh_cfg()
    if cfg:
        gh_asegurar_rama(cfg)
        gh_escribir(cfg, f"{RUTA_GH}/{nombre}", datos, mensaje)
    else:
        DIR_PUB.mkdir(parents=True, exist_ok=True)
        (DIR_PUB / nombre).write_bytes(datos)


def anot_cargar(forzar=False) -> pd.DataFrame:
    """Anotaciones guardadas (se refrescan desde GitHub cada 15 s o al forzar)."""
    import time
    mem = _memoria_pub()
    if forzar or time.time() - mem.get("_t_anot", 0) > 15 or "anot" not in mem:
        try:
            mem["anot"] = _anot_desde_csv(_anot_leer_fresco(ARCH_ANOT))
        except Exception:  # noqa: BLE001
            mem.setdefault("anot", _anot_vacio())
        mem["_t_anot"] = time.time()
    return mem["anot"].copy()


def anot_guardar(cambios: pd.DataFrame) -> int:
    """Une las filas editadas (Sitio, Territorio, Etapa, forecasts, Oferente) con lo ya guardado.
    Una fila sin fechas ni oferente se borra. Devuelve cuántas filas se tocaron."""
    import time
    actual = _anot_desde_csv(_anot_leer_fresco(ARCH_ANOT))
    base = {r["Sitio"]: r for r in actual.to_dict("records") if str(r["Sitio"]).strip()}
    ahora = _ahora()
    n = 0
    for r in cambios.to_dict("records"):
        sitio = str(r.get("Sitio", "")).strip()
        if not sitio:
            continue
        fi, fg = _anot_fecha(r.get("Forecast instalación")), _anot_fecha(r.get("Forecast integración"))
        of = str(r.get("Oferente") or "").strip()
        if of.lower() in ("nan", "none"):
            of = ""
        if not (fi or fg or of):
            n += base.pop(sitio, None) is not None
            continue
        base[sitio] = {"Sitio": sitio, "Territorio": r.get("Territorio", ""), "Etapa": r.get("Etapa", ""),
                       "Forecast instalación": fi, "Semana instalación": _semana_iso(fi or None),
                       "Forecast integración": fg, "Semana integración": _semana_iso(fg or None),
                       "Oferente": of, "Actualizado": ahora}
        n += 1
    filas = []
    for r in base.values():
        fila = dict(r)
        for c in ("Forecast instalación", "Forecast integración"):
            fila[c] = _anot_fecha(fila.get(c))
        filas.append(fila)
    salida = pd.DataFrame(filas, columns=COLS_ANOT).fillna("")
    salida = salida.sort_values(["Territorio", "Sitio"], kind="stable")
    for c, f in (("Semana instalación", "Forecast instalación"), ("Semana integración", "Forecast integración")):
        salida[c] = salida[f].map(lambda v: _semana_iso(v) if v else "")
    _anot_escribir(ARCH_ANOT, salida.to_csv(index=False).encode("utf-8-sig"),
                   f"Anotaciones de sitios ({n} cambio(s))")
    mem = _memoria_pub()
    mem["anot"] = _anot_desde_csv(salida.to_csv(index=False).encode("utf-8"))
    mem["_t_anot"] = time.time()
    # los oferentes escritos quedan también en la lista de opciones
    conocidos = {x.lower() for x in anot_oferentes_lista()}
    for o in salida["Oferente"].unique():
        if o and o.lower() not in conocidos:
            anot_agregar_oferente(o)
    return n


def anot_oferentes_lista() -> list:
    mem = _memoria_pub()
    import time
    if "ofer" not in mem or time.time() - mem.get("_t_ofer", 0) > 15:
        try:
            crudo = _anot_leer_fresco(ARCH_OFER)
            mem["ofer"] = [str(x) for x in json.loads(crudo)] if crudo else []
        except Exception:  # noqa: BLE001
            mem.setdefault("ofer", [])
        mem["_t_ofer"] = time.time()
    return list(mem["ofer"])


def anot_agregar_oferente(nombre) -> bool:
    """Agrega un oferente a la lista de opciones (sin repetir, sin importar mayúsculas)."""
    import time
    nombre = " ".join(str(nombre).split())
    if not nombre:
        return False
    try:
        crudo = _anot_leer_fresco(ARCH_OFER)
        lista = [str(x) for x in json.loads(crudo)] if crudo else []
    except Exception:  # noqa: BLE001
        lista = []
    if nombre.lower() in {x.lower() for x in lista}:
        return False
    lista = sorted(lista + [nombre], key=str.lower)
    _anot_escribir(ARCH_OFER, json.dumps(lista, ensure_ascii=False).encode("utf-8"), "Lista de oferentes")
    mem = _memoria_pub()
    mem["ofer"], mem["_t_ofer"] = lista, time.time()
    return True


def anot_opciones(anot: pd.DataFrame) -> list:
    """Opciones del desplegable: lo ya guardado en el catálogo + lo que haya en las anotaciones."""
    vistos, salida = set(), []
    for o in anot_oferentes_lista() + [str(x) for x in anot["Oferente"].tolist()]:
        o = o.strip()
        if o and o.lower() not in vistos and o.lower() != "nan":
            vistos.add(o.lower())
            salida.append(o)
    return sorted(salida, key=str.lower)


def puede_editar() -> bool:
    """Sin ADMIN_PASSWORD todos editan; con clave, solo quien entró como administrador."""
    return bool(st.session_state.get("_admin_ok")) or not _secreto("ADMIN_PASSWORD")


def _anot_cambiados(base: pd.DataFrame, editado: pd.DataFrame) -> pd.DataFrame:
    """Filas donde cambió alguna de las columnas editables (base y editado tienen el mismo índice)."""
    def norm(df):
        t = pd.DataFrame(index=df.index)
        t["fi"] = df["Forecast instalación"].map(_anot_fecha)
        t["fg"] = df["Forecast integración"].map(_anot_fecha)
        t["of"] = df["Oferente"].map(lambda v: "" if v is None or (not isinstance(v, str) and pd.isna(v))
                                     else str(v).strip())
        return t
    a, b = norm(base), norm(editado.reindex(base.index))
    mask = (a != b).any(axis=1)
    return editado.loc[mask[mask].index]


def _cb_agregar_oferente(key):
    nombre = st.session_state.get(f"{key}_nof", "")
    if not str(nombre).strip():
        st.session_state[f"{key}_msg"] = ("w", "Escribe primero el nombre del oferente.")
        return
    try:
        nuevo = anot_agregar_oferente(nombre)
        st.session_state[f"{key}_msg"] = ("o", f"Oferente «{' '.join(str(nombre).split())}» agregado a la lista."
                                          if nuevo else "Ese oferente ya estaba en la lista.")
        st.session_state[f"{key}_nof"] = ""
    except Exception as e:  # noqa: BLE001
        st.session_state[f"{key}_msg"] = ("e", f"No pude guardar el oferente: {e}")


def _editor_sitios(base, cfg_cols, alto, editable, key):
    """st.data_editor compatible con varias versiones de Streamlit. Devuelve (tabla, None) o (None, error)."""
    kw = dict(hide_index=True, column_config=cfg_cols, height=alto, key=key, num_rows="fixed",
              disabled=[c for c in base.columns if c not in COLS_ANOT_EDIT] if editable else True)
    primero = None
    for extra in ({"width": "stretch"}, {"use_container_width": True}, {}):
        try:
            return st.data_editor(base, **kw, **extra), None
        except Exception as e:  # noqa: BLE001
            primero = primero or e
    return None, f"{type(primero).__name__}: {primero}"


def tabla_sitios(d, col_fecha, key, alto, en_ventana=False):
    """Tabla de sitios con tres columnas para escribir (forecast de instalación, forecast de
    integración y oferente). Devuelve la tabla con lo guardado (para el Excel de la lista)."""
    if "Sitio" not in d.columns:
        st.dataframe(d, hide_index=True, width="stretch", column_config=config_columnas(col_fecha), height=alto)
        return d
    anot = anot_cargar()
    base = d.reset_index(drop=True).merge(
        anot[["Sitio"] + COLS_ANOT_VISTA].drop_duplicates("Sitio"), on="Sitio", how="left")
    base["Oferente"] = base["Oferente"].where(base["Oferente"].fillna("") != "", None)
    editable = puede_editar()
    opciones = anot_opciones(anot)
    cfg_cols = dict(config_columnas(col_fecha))
    rango = dict(min_value=datetime.date(2024, 1, 1), max_value=datetime.date(2030, 12, 31))
    cfg_cols["Forecast instalación"] = st.column_config.DateColumn(
        "📅 Forecast instalación", format="DD/MM/YYYY", help="Haz clic y elige la fecha en el calendario.", **rango)
    cfg_cols["Forecast integración"] = st.column_config.DateColumn(
        "📅 Forecast integración", format="DD/MM/YYYY", help="Haz clic y elige la fecha en el calendario.", **rango)
    cfg_cols["Semana instalación"] = st.column_config.TextColumn("Sem. inst.", width="small")
    cfg_cols["Semana integración"] = st.column_config.TextColumn("Sem. integ.", width="small")
    if opciones:
        cfg_cols["Oferente"] = st.column_config.SelectboxColumn(
            "🏷️ Oferente", options=opciones, width="medium", help="Elige de la lista. Si no está, agrégalo arriba.")
    else:   # aún no hay oferentes guardados: se escribe directo y queda en la lista
        cfg_cols["Oferente"] = st.column_config.TextColumn(
            "🏷️ Oferente", width="medium", help="Escribe el oferente (ej.: HW); quedará en la lista.")

    def refrescar():
        if en_ventana:
            st.rerun(scope="fragment")
        st.rerun()

    if editable:
        st.caption("✏️ Puedes escribir en las columnas **Forecast instalación**, **Forecast integración** y "
                   "**Oferente**. La semana se calcula sola. Pulsa **Guardar** para dejarlo registrado.")
        c1, c2 = st.columns([3, 1.4], vertical_alignment="bottom")
        c1.text_input("Agregar un oferente nuevo a la lista (ej.: HW)", key=f"{key}_nof",
                      placeholder="Escribe el nombre y pulsa «Agregar oferente»")
        c2.button("➕ Agregar oferente", key=f"{key}_baof", width="stretch",
                  on_click=_cb_agregar_oferente, args=(key,))
        _m = st.session_state.pop(f"{key}_msg", None)
        if _m:
            (st.warning if _m[0] == "w" else st.success if _m[0] == "o" else st.error)(_m[1])
    else:
        st.caption("🔒 Solo lectura. Para escribir forecast y oferente, entra como administrador en la barra lateral.")
    nonce = st.session_state.get(f"{key}_n", 0)
    # Las columnas de fecha del reporte deben ser fechas de verdad para que el editor las acepte
    for c in ["Forecast instalación", "Forecast integración", *COLS_DETALLE, col_fecha]:
        if c and c in base.columns:
            base[c] = pd.to_datetime(base[c], errors="coerce")
    SEMS = (("Forecast instalación", "Semana instalación"), ("Forecast integración", "Semana integración"))
    for f_, s_ in SEMS:
        base[s_] = base[f_].map(_semana_iso)
    if not editable:   # sin permiso de edición basta una tabla normal (no usa el editor)
        st.dataframe(base, hide_index=True, width="stretch", column_config=cfg_cols, height=alto)
        return base
    # Copia de trabajo: lo que se va escribiendo, con la semana recalculada al instante
    firma = (tuple(base["Sitio"]), int(pd.util.hash_pandas_object(
        base[COLS_ANOT_EDIT].astype(str), index=False).sum()))
    w = st.session_state.get(f"{key}_w")
    if not w or w["firma"] != firma:
        w = {"firma": firma, "df": base.copy()}
        st.session_state[f"{key}_w"] = w
    ed, err = _editor_sitios(w["df"], cfg_cols, alto, editable, f"{key}_ed{nonce}")
    if ed is None:
        st.warning(f"No pude mostrar la tabla editable ({err}). Aquí está solo para ver.")
        st.dataframe(base, hide_index=True, width="stretch", column_config=config_columnas(col_fecha), height=alto)
        return base
    ed = ed.copy()
    for f_, s_ in SEMS:
        ed[f_] = pd.to_datetime(ed[f_], errors="coerce")
        ed[s_] = ed[f_].map(_semana_iso)
    if any(list(ed[s_]) != list(w["df"][s_]) for _, s_ in SEMS):
        w["df"] = ed                                   # se vuelve a dibujar con la semana puesta
        st.session_state[f"{key}_n"] = nonce + 1
        refrescar()
    if editable:
        cambios = _anot_cambiados(base, ed)   # contra lo guardado
        b1, b2 = st.columns([1.6, 4], vertical_alignment="center")
        if b1.button(f"💾 Guardar {len(cambios)} cambio(s)" if len(cambios) else "💾 Guardar",
                     key=f"{key}_bg", type="primary", disabled=cambios.empty, width="stretch"):
            try:
                n = anot_guardar(cambios[["Sitio"] + [c for c in ("Territorio", "Etapa") if c in cambios.columns]
                                         + COLS_ANOT_EDIT])
                st.session_state.pop(f"{key}_w", None)
                st.session_state[f"{key}_n"] = nonce + 1
                st.toast(f"Guardado: {n} sitio(s) ✅")
                refrescar()
            except Exception as e:  # noqa: BLE001
                st.error(f"No pude guardar: {e}")
        b2.caption("Hay cambios sin guardar." if not cambios.empty else "Todo guardado.")
    return base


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
    d = tabla_sitios(d, col_fecha, "dlg_an", min(38 + 35 * len(d), 420), en_ventana=True)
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
        d = tabla_sitios(d, col_fecha, f"{prefijo}_an", min(38 + 35 * len(d), 460))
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


# ---------------------------------------------------------------------------
# Estado de los programas del computador (agente y robot de descargas)
# ---------------------------------------------------------------------------
ARCH_ESTADO = "estado_agentes.json"


def estado_agentes():
    """Último «latido» que dejó el agente del PC en GitHub (None si no hay)."""
    import time
    mem = _memoria_pub()
    if time.time() - mem.get("_t_estado", 0) > 20:
        try:
            crudo = _anot_leer_fresco(ARCH_ESTADO)
            mem["estado"] = json.loads(crudo) if crudo else None
        except Exception:  # noqa: BLE001
            mem.setdefault("estado", None)
        mem["_t_estado"] = time.time()
    return mem.get("estado")


def _hace(seg) -> str:
    seg = max(int(seg), 0)
    if seg < 90:
        return "hace un momento"
    if seg < 5400:
        return f"hace {round(seg / 60)} min"
    if seg < 172800:
        return f"hace {round(seg / 3600)} h"
    return f"hace {round(seg / 86400)} días"


def lineas_estado_agentes():
    """[(punto de color, título, detalle)] del agente del PC y del robot de descargas."""
    import time
    est = estado_agentes()
    if not est:
        return [("⚪", "Agente del PC", "Sin señal todavía (actualiza agente_pc.py y ábrelo)."),
                ("⚪", "Robot de descargas", "Sin información.")]
    ahora = time.time()
    out = []
    ag = est.get("agente_pc") or {}
    edad = ahora - float(ag.get("t", 0) or 0)
    equipo = f" · {ag['equipo']}" if ag.get("equipo") else ""
    if ag.get("estado") == "detenido":
        out.append(("🔴", "Agente del PC", f"Detenido · {_hace(edad)}{equipo}"))
    elif edad <= 12 * 60:
        sub = f" · última subida {ag['ultima_subida']}" if ag.get("ultima_subida") else ""
        out.append(("🟢", "Agente del PC", f"Corriendo · latido {_hace(edad)}{equipo}{sub}"))
    elif edad <= 60 * 60:
        out.append(("🟠", "Agente del PC", f"Sin señal {_hace(edad)} (¿el computador se durmió o se cerró?)"))
    else:
        out.append(("🔴", "Agente del PC", f"Apagado: sin señal desde {ag.get('latido', '?')}"))
    ro = est.get("robot")
    if not ro:
        out.append(("⚪", "Robot de descargas", "Sin información (falta «estado_robot» en agente_config.json)."))
        return out
    e = str(ro.get("estado", ""))
    fin = f"Última ejecución: {ro['fin']}" if ro.get("fin") else ""
    ok = f"Última descarga buena: {ro['ultimo_ok']}" if ro.get("ultimo_ok") else "Aún sin descargas buenas"
    det = ro.get("detalle") or ""
    if e == "corriendo":
        t0 = float(ro.get("t_inicio", 0) or 0)
        if t0 and ahora - t0 > 90 * 60:
            out.append(("🟠", "Robot de descargas", f"Lleva {_hace(ahora - t0).replace('hace ', '')} ejecutándose (¿se colgó?) · {ok}"))
        else:
            out.append(("🔵", "Robot de descargas", f"Ejecutándose desde las {str(ro.get('inicio', ''))[-5:]} · {ok}"))
    elif e == "ok":
        out.append(("🟢", "Robot de descargas", f"{det} {fin} · {ok}".strip()))
    elif e == "al día":
        out.append(("🟢", "Robot de descargas", f"Revisó y todo estaba al día · {fin} · {ok}"))
    elif e == "sin acceso":
        out.append(("🟠", "Robot de descargas", f"{det or 'Sin acceso a la página (¿VPN?)'} {fin} · {ok}"))
    else:
        out.append(("🔴", "Robot de descargas", f"{det or 'Terminó con error'} {fin} · {ok}"))
    return out


def bloque_estado_agentes():
    st.markdown("**🖥️ Programas del computador**")
    for punto, titulo, detalle in lineas_estado_agentes():
        st.markdown(f"{punto} **{titulo}**  \n<span style='opacity:.7;font-size:.8em'>{detalle}</span>",
                    unsafe_allow_html=True)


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
    if gh_cfg() and puede_editar():   # solo el administrador ve el estado de los programas del PC
        bloque_estado_agentes()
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
    def _fecha_chip(txt):
        """«28/12/2026 07:26» → («28/12/2026», «07:26»)."""
        p = str(txt).split(" ")
        return (p[0], p[1]) if len(p) > 1 else (str(txt), "")

    _chips = ""
    for _f in _fa_top:
        viejo = marca_vigencia(_f["dias"]) == "⚠️"
        dia, hora = _fecha_chip(_f["fecha"])
        edad = texto_edad(_f["dias"]) if _f["dias"] is not None else ""
        nombre_arch = str(_f["archivo"]).replace("'", "")
        _chips += (
            f"<div class='arch-chip {'viejo' if viejo else 'vigente'}' title='{nombre_arch}'>"
            f"<span class='arch-i'>{marca_vigencia(_f['dias'])}</span>"
            f"<div><div class='arch-n'>{_f['etiqueta']}</div>"
            f"<div class='arch-f'><b>{dia}</b> {hora}<span class='arch-e'>{edad}</span></div></div></div>")
    st.markdown(
        "<style>.arch-fila{display:flex;flex-wrap:wrap;align-items:stretch;gap:.5rem;margin:.2rem 0 .7rem}"
        ".arch-chip{display:flex;align-items:center;gap:.6rem;padding:.4rem .9rem .4rem .7rem;border-radius:12px;"
        "border:1.5px solid;border-left-width:5px;line-height:1.25;box-shadow:0 1px 3px rgba(0,0,0,.08)}"
        ".arch-chip.vigente{border-color:#1baf7a;background:rgba(27,175,122,.10)}"
        ".arch-chip.viejo{border-color:#e8a100;background:rgba(237,161,0,.16)}"
        ".arch-i{font-size:1.15rem}"
        ".arch-n{font-size:.78rem;font-weight:700;text-transform:uppercase;letter-spacing:.04em;opacity:.7}"
        ".arch-f{font-size:1.02rem;font-variant-numeric:tabular-nums;white-space:nowrap}"
        ".arch-f b{font-weight:700}"
        ".arch-e{font-size:.8rem;opacity:.7;margin-left:.55rem;padding:.05rem .45rem;border-radius:999px;"
        "background:rgba(128,128,128,.18)}</style>"
        f"<div class='arch-fila'>{_chips}</div>",
        unsafe_allow_html=True)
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
    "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"
    "qajwt3IDVfzuNNoAn6EZSH1Ned7RfHX/tbdFvSyT+mIDqS88BnUXgIqDede7SDx0P0m2JYraU7CnQ7smu3aiv+RrrjP/6Dv+18P7"
    "xJmf/pPf/KZbykKbtnOp+HI2632ukS7+XYMzGp6KXNmNYZP/hx9//0fPN5vf+u6/9fcufPAnfqYaHLyuzarM5ZQ7nQeAwbEAo6cF"
    "qrIFUWRCAJzSxVpttsPs+//68YuvO/Yn/uV3f/ub33XfS65vhuNa88x+25FLpnXPT2Bs0Ip80zr9w//2558cL979lte9+VWTs6fO"
    "SiHyrvOZ01XuetnEjhvrC1e4avk6N6Ullw9CTqdYPMw+msmsftiRRNE5NJsrQ1KnoItEWrzHwFqxZdQU4JRkJUh1m+ey7OCCm1xc"
    "L3/xn/z1H/9z7/mKO2++8aCZ1h33sk56qRC4YTihpPJN16l/+iM/u+n33fLdX/dn/ucPP/rRjw2ycrlRVLsJWdc3ZWfK3IGd9F1u"
    "u0Hp+mXPdiPvRrX3WeV9b791dGH/rBVs8g2FHAGWV6iQBzDN+iQzTIyizlNHWcL4/NnyB/7GwXNvuPG7fvDr3/kl/9OXvOLmbjSc"
    "SrQEnx10HnA99Xu5/zf/+f3qwYdP/uhf/ff/+h9+4Gd/b7nK+q1QGLY1WEunKXOuXGApCQr2wAirLBS7tVnlmSnF9GIOlGYShVqt"
    "rPJC3vySovnBb/3j//tb33jP1779LS/vRsMapcnbThZrLQ36pf/ZX35Q/fKvf/Qv/8KT//7f/KXv/m9HlpcPTTJv3KbPXKGUrbLG"
    "rufaYnLSTUrbP9i4dv99FjYI1cXOL6zets2uaz7Vf7W4Kmh9ruzqHwHAeu3g9DLV+rsVRCHq9ViV3wk60IXRZxcbKVpcEPPm+6kY"
    "CpX6E1dwu1KRI42fMykA1rTTEmXYEp2huFrfSYVuUFPuDOWkVTDk0SiiUo2CCaVjBtV6Jfm54tS+soKnbd2jo/X87MGDr1q58dhb"
    "962s3odrYLOtW+MclbrIcR0G6yPBhU9gBBVgJXqTxuIirsAHvAxl9Jwmjy8x6MQQFNqWJt/TUImPwqmEF1NFP8bqVDAVhqvkirpV"
    "uHRJhj+O75d0lpqLnShk270pzoFDYdOMIk2Z+RiJJU1rt5Xu35IDJJ1pYFhnBv2JQUWErqcMNGHyFJjYYE+VvFOj49SsEArrx5pT"
    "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"
    "4xUrDdFMyvCET5PoOlFmXpgGbtXeQSfHHcnLXEymtVjKCovCqQtC+utoyelmQ55Ryu+D/zCuRFX4rLtOPErP0G3peM4q+/FCaKF+"
    "rfFCTfe/oAHqLMCu3L3brl7HLW3rDeVV25lqbRPWQcLXrfez5h+XXPlB213kuSjzbDZW7BpRWlPXLTWo5rmED99aOBjUqta0vjEi"
    "i9NS2KxrJrkTbeYMoXGEkDI3pumkrDo7blpR9b21cuqVLmXTtlLlUlLnOcU/QaoYKhf2zdydAeMxBjNIRTRtOvrsk+ss8Q5FAVv9"
    "l6+ZVQ1V/DRpWnjLCWQs2m5aWuEK14lOSeMdqqhA6ebGu6b1oqe90N5n8IcvlG2KQi1Q7ZH6a2lCWbtA00aqhZKkaKdKyUrCiaNr"
    "hc473F+sQjvk3n5qPvyrv/jmt7/2ruvf/NqXto+ddznP41Mh6VxcjujCzeP8yIqXHlmkb3zH69Tf/nv/7ss2Lp79pNfkHNo5eScM"
    "RlyrfZ4pj1OoI9mVuXA1Mk7NSORK2M5PyfqehxGqyvu+DEVRQjco1CCpytiSFfCwykXmO+idlDdOt9M24yE7tA8gWELj+F2OQcWg"
    "PW4lXZyS+t7v/kr70z//wXt+75d+/Ste+7Vv+fn1c2ulUAN4ThnKhKE2V9LVTunSNnLkS9v3jVBkO6fuvGOh/aHv/JvvfN2X3nH3"
    "d33bm9qzI583RhAkeZf7bZwmfG5xRWwQ103rjcoaFMihX4ATyivRAbHwtEs4Lul32nc0cM6fd3JQeqt6XhWH/eDcmhwdWKFs8aiH"
    "NdwN8IXbGTWJJy9eclUSOm3NM60pRmsk5sHrbvHGu/jVyzKv979v98v7svFevrLEswK2KT7PutYrgNMrxJzudN6IH7rTBE6vh5B0"
    "ImetS9up5CkWwOmCEdRVcrOZiEnbqMGgT8I04JUCMgA4NZ1q8kyiDJoBKSr1OUkKvalSFg2LUQhFXtTW6JyQFHWylUIj/Q8rKVTp"
    "S2Q5QDFolRW1MR9vNhZHt978tXfeeuvX5nlerU3GjVQ6K2BqGsEhrKMYaKZq+NSuFIAyVu8DwzD45HR9LG6SMthORRaVASub8Ife"
    "LSwVYA1qBEDxMehWITyaK3qay70nIMjfmt0i5gBpuiAZ7MWbTBjNZyxIAFphgN/iWsLCuMdTMhFgMBjTI7y41MU+aXeiHjTpxRAz"
    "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"
    "6ZP7dTK3AicaY7ltgo/2OGZfezb0NNCdQswMzSlueNg1IimqSSn8vKeH7/7Qoz+6P52dPWzbtqmbBtMr33tFlsiDhupNNVIiAFQY"
    "KnmNC5erfrAkEw2x2d0xo7w+buVHmEEQM3cOeDFdBp8sYUcZpOp7wphKpSGUJmVGEtuJEoEooJILXSBxCShivLjm0Zb9hyTMzzQG"
    "mFRlY5k4lfD/wMoyoC1sa6nZuf2XS5yePK7du3HHTk9TJ+UjBczq9ws3eedzeaVsdgezFsCqp2KYUNR2amco0fovvJzgJCL99PgA"
    "Sm3Ssk9jDDjOz1R7PSEY5AIX1WjZh/Fmh/3UF08Z4rZN9CUKYLcZ/MNCR8NZJ7exM26WPjfaCSmYALiJAKJ3q27Tn2um00cffOR7"
    "n/vKczfuTfFlsrZGojLEER0lJEohqx+1pLnMD85bjw7ruGYqQGyK2WO8Rdgf4bZ8DAsNfKCKZKNNS+lnLtY2+65Jfers3Pl0nJNp"
    "JfKBDOR8FPdMsMfmjBQAyi62Bub9ODGT9dpgufvpTy2yZPSj/d6zqN/6APVdwCnap4nouXNkjjAG44WrRJOe8hEmzrsp0+Yoh9nZ"
    "VB8unY2b7AhcQBUFscSM1TozSzDBP8V+R5q8z2Mo1hxYDEuxZRTdgPGuLKeTipmgmXI+mphSOcMAnSm2PPVX03NaiXlOrpplSmvq"
    "fJN915GdVpnWMZu0ytGucw+PJSxMESIu+3laiBZJRLWlLiT6tRc2nM0esTwb3ZY7A/h7NKRXLWYVffk3D4lsfSGE6tK0CW/HnFCi"
    "iNNTwZpmm62L2ebY2YRa1qnOKOuEnLHcWdOHZD/wwYe7f/bf/J0P7p+bfO+P/Jk/lH/5+c7CWH46E4ukccOAVE0mdPvalfy1X/mc"
    "WS2Pbk7m9JtIWFKkaeEdN1JClpXxMByD3O03m+rwzd/8wCPf8Ynqroc/SO1qZbg84GhEweWeNI5+8auH5i996iPpE5984r5f//zT"
    "j374ux76leWxlEDNqXUZmnPbeOs3IfaNo36TM3IrfbTGmhygrQMrpQdiM/KmZL5j5hTXrRIG/I6GnoO+JcNhyjEFihb+PYCqdrEX"
    "Xrz51gv3PPPzP3Xxe//MX0ghwMoHYBvYIJC3jlLo6Ev/6h9xOe1pdfBM7jdtMkhbCuD6E0z1BgYV/fy0/gNrU2V6MePJ9IrRFt5f"
    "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"
    "aqLxQl3gVwtnwA7FrFYc+oz19WFCgmzOhpwtxrH9nLoOZpxs95Tg9x5Tz0igWAm94z6qb75YRBXGYlv0ZGux8o29pgtSk7PHgg6a"
    "TihuwS7anFqLqYv6JBpMZmsCOQ7zb0zfbUyzWKQv/tS/ujg1mz/+7/zI9+SvXY329jKywfzJY8F+13VF3WaZXn72i7gkt1y+fbXd"
    "9Iu+S5PQpTr2ue77XMeQ9M/UMZgqIvWN/zU+9LYJvaHab1577Su/nlbLW6Zqakwtu78JZ0fEvQ3RL35l6f7YH30yP/LYw4+8+tqt"
    "hyZVxhWG5sfmcIwyUzZ3KGfa2xR7m/mvwzlgSUNE/T4eDbngAhcXwOgpCwvtV7hG79DHhEjioA4sROHlHDLlLsRs5jPzRt+9/eLT"
    "P/MT7rWv/oa79upLdPXFZ+nt11+mF7/wi/TMz/9LY+tmM6ne/qKM7NBcZGAD+E9DK404LHtNvVsf5/tAwQTW6+CZEM+F0clQ5gY0"
    "EmYfzuCHf23NfdwbdFhnk7dmwtWkDCqVkK2mOVUEU10LYnPSkUn4q4kz+/FdsKrdkdhOlQz/WUtgNOX9ZruqaG+TxV8J/wOkjnxU"
    "h4z/wZrqOll4qCLjv2T7l6HkpC3VialqaO9mR3WyvZsV1R0Z/k89RaeB08evPTvsy62XftBuIeq21d2RqdTv9KH+oqGLNyxVVR5C"
    "+93a3hp5nqIEogm9XU7AoBZwiuQoDGqNge6U9TmwkgI4ddFCewogKtWigBQQgeSoo4U18wYZcdY6k/vwG830iQcfeuhPOWPqVd+m"
    "BgvCrcHQDuu5TW3ZgoY7Tv5J4LDzXD5dmFNmF3eyswWcSSa8/EkoXf8YIErYXTLtIc9BVn6QP4DGHgNyYA1qDj2ZrqfcB8q9/Ev8"
    "b08Zr5c/JBT0+NPPBXxGsv15e73KApD8WtwASvi/sKmcUKXHNt7nkyGjMYjka6jHeQreGp87XSrscqn8VE7wO94E/BsndAA81Cg4"
    "5S8WTeeW35Qs+rL9chHLhnbZiUIelEMbLnLpJ2XnTvE4KmxoWcCU3T3ZL+T1rcXUyGxqt53ofyxBZfZ99DEGwuO+Xc6hHknKNPGV"
    "2fRwUXH2kXvu/a52b/qRrkdnMz7mVPUmVz3cTVF5LctrIFdbmJdn+GYgHQ8Z/Rno1FaZvaYsCqAi0x+cKlRTEtlq0J9dqKO1mtV/"
    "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"
    "ZI/ivPK+8Of0M7wekevAolAkyJXt8D7Id7avyX7y63zOoPqTbYNwwe/wpWZrMcmw2qCONsYna82XX3/lV7u3rv7L85Mm9DH3jbGd"
    "Naarcu4hVTNs1Gj7lFOoje2dReQ+B2QlJmvDPNmA+JlDGj+Ui8ZG61JveugBbFq4GFZ9FRa2Sz0/r0A65G69SZX1aeKrNPXHaV5V"
    "6ZmbLk/8NH1H/XYCSOXh9MwZPhnbjH60z24R+R06nFO5p99W+/ZiUN+j3bqCHkB07TzlvY7Ma4cI9eW8aO6JYbEy7tY6LucIwjp3"
    "fHCtnl2avfLJR578W8erg70b129dDJujGfWbSWpXkxDbOvcoednVOUaXUrSoMx/aFXxZFDDYHskkBiVIHKyYLJzaE6isqbG5g5AE"
    "NlMucH7eum3y3mRGNL8sZuI1J4yYrn/btN7mmd9PaXloWC1tm+htF1cHtyb3Pfb7f+HRP/A9P7+89sqF1cHN86E7mqZ+08R2PQnd"
    "eppi36AP57Cp2ac09hzuFScM6M4KjcH0Gpdk1dA4KmFin5HKBxk1knMiwsui87TB2Bxy/2ZvbGpTnjbWEPKPDGpliR7VMTOTXW9z"
    "7rKhKesxfdXkfnW72rv3o1e/78k/+t95s2quvfzSubS+3fT9sgrdcRPXyyZ0qzp1hw2f79jWqdvUXfumo8BJGJISjyqfDL4wsQCN"
    "weYA8ya4D7YsAI2ZAFD5kCXmh8C1ydE5X8cr5++Co3ntc4wwnmUwrCMRhJdspYRte4fycfDJCT3B8hWnTNgWZPBDgxqROMJ+5ZvW"
    "mWmTqXJY73IR8dzBC8Sm9vigvvyh7/qN+x5/8svt8Zv7yxtvnkntqk7huA79pk79uoqhrXNoK4w5sb3pMhKrMlPMICJZHA0rEZWO"
    "RINKZWi8ZCqyfnwSWiK1mWBSpEhFcTUzDuvGuXPmyoWLey4FmkaDMQ4NcUumhCnAEQux/XhgIi4grj2iBMycor8glO8ywdi5/DZ/"
    "A3z0PjOo2QdTO7hNoc9PTAoTE/wGsWGYoMmuwxcBRPdmTQ1e68kAqPKbPTFIRZY/VXOi1TFNaE6r7tjYep7TcmnE8B+BqSVRvYds"
    "f/FQpSOyzR6XTgVgDZsD48+cYeaVDg4IbGq/vm3OnTsLkDqE/ZHlD0Z1XCoVu3LSN/WdPFN/K8lTywGc8vDPgLuAU7R7H7vXnPv5"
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
    y_meta = (y_ok + y_nok) / 2 + 0.15     # Meta un poco más arriba que el centro: abajo queda el logo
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
        # En la esquina inferior izquierda del gráfico, con un poco de aire
        ancho_lg = 26.0
        alto_logo = 3.8      # holgado: el ancho manda; con 'contain' y ancla abajo-izquierda queda pegado a la esquina
        fig.add_layout_image(dict(
            source=uri, xref="x", yref="y", x=0.4, y=0.25, xanchor="left", yanchor="bottom",
            sizex=ancho_lg, sizey=alto_logo, sizing="contain", layer="above", opacity=1))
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


def _cb_modo_pres(valor):
    st.session_state["presentacion"] = valor


with tab_p:
    st.markdown("<style>.st-key-btn_modo_pres button{font-size:1.15rem;font-weight:700;padding:.75rem 1rem;"
                "border-radius:12px;box-shadow:0 3px 10px rgba(0,0,0,.18)}"
                ".st-key-btn_modo_pres button p{font-size:1.15rem;font-weight:700}</style>",
                unsafe_allow_html=True)
    if not presentacion:
        _b1, _b2 = st.columns([2, 3], vertical_alignment="center")
        _b1.button("🎞️  Activar modo presentación", key="btn_modo_pres", type="primary", width="stretch",
                   on_click=_cb_modo_pres, args=(True,),
                   help="Oculta la barra lateral, las ayudas y los botones para proyectar o capturar el tablero.")
        _b2.caption("Pantalla limpia para proyectar. Para volver, pulsa «Salir del modo presentación».")
    else:
        _, _b2 = st.columns([5, 1.4])
        _b2.button("⬅️ Salir del modo presentación", key="btn_modo_pres", width="stretch",
                   on_click=_cb_modo_pres, args=(False,))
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
