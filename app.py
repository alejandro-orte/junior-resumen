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
    "SUVORK5CYII="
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
