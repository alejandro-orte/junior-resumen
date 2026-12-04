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
    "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"
    "RU5ErkJggg=="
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
    """Píldora con degradé (PNG transparente) para el selector de región del árbol."""
    from PIL import Image, ImageDraw, ImageFilter
    S = 3
    H = 64
    W = int(round(H * max(aspecto, 2.0)))
    w, h = W * S, H * S
    marg = 3 * S
    caja = (marg, marg, w - marg, h - marg)
    radio = (h - 2 * marg) // 2
    mascara = Image.new("L", (w, h), 0)
    ImageDraw.Draw(mascara).rounded_rectangle(caja, radius=radio, fill=255)
    t = np.linspace(0, 1, h, dtype="float32")[:, None]          # vertical (arriba → abajo)
    u = np.linspace(0, 1, w, dtype="float32")[None, :]          # horizontal (izquierda → derecha)
    if activo:
        # degradé bien visible de izquierda a derecha: naranja-rojo → rojo → granate, con sombra abajo
        c1, c2, c3 = (np.array(c, "float32") for c in ((255, 106, 64), (222, 34, 28), (120, 8, 16)))
        mezcla = np.where(u < 0.5, (u / 0.5), ((u - 0.5) / 0.5))[..., None]
        base_h = np.where((u < 0.5)[..., None], c1 * (1 - mezcla) + c2 * mezcla, c2 * (1 - mezcla) + c3 * mezcla)
        sombra = (1 - 0.30 * t)[:, :, None]                      # abajo ~30 % más oscuro
        rgb = np.clip(base_h * sombra, 0, 255)
        a_ = np.full((h, w), 255, "float32")
        borde, grosor = (255, 255, 255, 235), 2 * S
    else:
        c1, c2 = np.array([255, 255, 255], "float32"), np.array([205, 150, 154], "float32")
        mezcla = u[..., None]
        rgb = (c1 * (1 - mezcla) + c2 * mezcla) * np.ones((h, 1, 1), "float32")
        a_ = np.broadcast_to((0.20 * (1 - t) + 0.04 * t) * 255, (h, w)).astype("float32")
        borde, grosor = (255, 255, 255, 105), int(1.5 * S)
    img = Image.fromarray(np.dstack([rgb, a_]).astype("uint8"), "RGBA")
    # brillo suave en la mitad superior
    brillo = Image.new("L", (w, h), 0)
    ImageDraw.Draw(brillo).rounded_rectangle(
        (marg + 3 * S, marg + 2 * S, w - marg - 3 * S, h // 2), radius=radio // 2,
        fill=70 if activo else 28)
    brillo = brillo.filter(ImageFilter.GaussianBlur(5 * S))
    luz = Image.new("RGBA", (w, h), (255, 255, 255, 0))
    luz.putalpha(brillo)
    img = Image.alpha_composite(img, luz)
    # recorte a la píldora y borde
    alfa_final = Image.composite(img.getchannel("A"), Image.new("L", (w, h), 0), mascara)
    img.putalpha(alfa_final)
    ImageDraw.Draw(img).rounded_rectangle(caja, radius=radio, outline=borde, width=grosor)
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
    HIJO = (67, 86)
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
        formas.append(dict(
            type="path", layer="below",
            path=(f"M {x0 + rx},{ya} L {x1 - rx},{ya} Q {x1},{ya} {x1},{ya + ry} "
                  f"L {x1},{yb - ry} Q {x1},{yb} {x1 - rx},{yb} L {x0 + rx},{yb} "
                  f"Q {x0},{yb} {x0},{yb - ry} L {x0},{ya + ry} Q {x0},{ya} {x0 + rx},{ya} Z"),
            fillcolor=_rgba(col, .16), line=dict(color=col, width=2)))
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
                         font=dict(size=min(tam, 0.36 * h_px), color="#ffffff"),
                         xanchor="left", yanchor="middle"))
        anot.append(dict(x=x0 + 1.4, y=y, yshift=-0.2 * h_px, text=f"<b>{etq}</b>", showarrow=False,
                         font=dict(size=min(15 * escala, 0.19 * h_px), color=TXT.get(clave, col)),
                         xanchor="left", yanchor="middle"))
        if clave != "Meta":
            anot.append(dict(x=x1 - 1.2, y=y, yshift=0.14 * h_px, text=f"<b>{pc:.0f}%</b>",
                             showarrow=False, font=dict(size=min(21 * escala, 0.3 * h_px),
                                                        color="#ffffff"),
                             xanchor="right", yanchor="middle"))
        abajo = clave in CLAVES_ABAJO
        if clave in divisiones:
            # Claro / Cosite: dos píldoras FUERA de la tarjeta, unidas a ella por un conector
            n_cl, n_co = divisiones[clave]
            fs = min(12.5 * escala, 0.21 * h_px)
            pad = 2
            ppu = 11.0 * escala if escala else 11.0        # píxeles por unidad horizontal (aprox.)
            hp = 0.34                                        # alto de la píldora (unidades y)
            rxp, ryp = 6 * escala * 100 / 1400, 6 * escala / px_y
            pils = []
            # Cosite = relleno azul (siempre); Claro = solo contorno con el color de la tarjeta
            for sub, n_sub, col_f, col_b in (("Cosite", n_co, "rgba(40,120,215,.72)", "#7fc0ff"),
                                             ("Claro", n_cl, _rgba(col, .10), aclarar(col, .15))):
                wu = (len(f"{sub} {n_sub:,}") * 0.62 * fs + 2 * (pad + 1) + 8) / ppu
                pils.append((sub, n_sub, col_f, col_b, wu))
            col_con = _rgba(col, .85)
            if abajo:
                # debajo de la tarjeta, lado a lado y centradas; el conector baja del centro y se reparte
                gap_u = 10 / ppu
                tot = sum(p[4] for p in pils) + gap_u
                xi = (x0 + x1) / 2 - tot / 2
                yp = ya - 0.62
                y_t = yp + hp / 2 + 0.16                    # altura de la barra horizontal del conector
                cx_p = []
                for sub, n_sub, col_f, col_b, wu in pils:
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
                pos = [(p, xa0, xa0 + p[4], ys_pp[k]) for k, p in enumerate(pils)]
            for (sub, n_sub, col_f, col_b, wu), xa_p, xb_p, yp in pos:
                # la píldora se dibuja en coordenadas del gráfico: lo que se ve es lo que se pulsa
                formas.append(dict(
                    type="path", layer="below",
                    path=(f"M {xa_p + rxp},{yp - hp / 2} L {xb_p - rxp},{yp - hp / 2} "
                          f"Q {xb_p},{yp - hp / 2} {xb_p},{yp - hp / 2 + ryp} "
                          f"L {xb_p},{yp + hp / 2 - ryp} Q {xb_p},{yp + hp / 2} {xb_p - rxp},{yp + hp / 2} "
                          f"L {xa_p + rxp},{yp + hp / 2} Q {xa_p},{yp + hp / 2} {xa_p},{yp + hp / 2 - ryp} "
                          f"L {xa_p},{yp - hp / 2 + ryp} Q {xa_p},{yp - hp / 2} {xa_p + rxp},{yp - hp / 2} Z"),
                    fillcolor=col_f, line=dict(color=col_b, width=1.8)))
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
            anot.append(dict(x=(x0 + x1) / 2, y=yc, text=f"<b>{etq_r}</b>", showarrow=False,
                             font=dict(size=16 * escala, color="#ffffff" if activo else "#d9c9cb"),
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
        # tarjeta de cristal detrás del logo (mismo estilo que las demás): así queda integrado, no pegado
        _x0, _x1 = 0.9, 25.1
        _y0, _y1 = y_base - 0.12, y_base + alto_logo + 0.12
        _rx, _ry = 9 * escala * 100 / 1400, 9 * escala / px_y
        fig.add_shape(dict(
            type="path", layer="below", fillcolor="rgba(255,255,255,0.06)",
            line=dict(color="rgba(150,190,255,0.55)", width=1.6),
            path=(f"M {_x0 + _rx},{_y0} L {_x1 - _rx},{_y0} Q {_x1},{_y0} {_x1},{_y0 + _ry} "
                  f"L {_x1},{_y1 - _ry} Q {_x1},{_y1} {_x1 - _rx},{_y1} L {_x0 + _rx},{_y1} "
                  f"Q {_x0},{_y1} {_x0},{_y1 - _ry} L {_x0},{_y0 + _ry} Q {_x0},{_y0} {_x0 + _rx},{_y0} Z")))
        fig.add_layout_image(dict(
            source=uri, xref="x", yref="y", x=1.9, y=y_base + 0.05, xanchor="left", yanchor="bottom",
            sizex=22.4, sizey=max(alto_logo - 0.1, 0.5), sizing="contain", layer="above", opacity=1))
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
