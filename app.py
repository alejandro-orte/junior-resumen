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
    "0wleb0jwstA1M6GUuix7SXNqIr/n8++74MxNZtePvOWl7oGjYI4Q6H7Sc/o3aNBan5kz9Pcfuok++uHP0PS2ixgTC7t5prxdLWjl"
    "lkeUQbqE4Q0JCMOxCVE6S1ePFJf+m3/5XerS87eruw8yY3s1aZ9qO2YbVRp/xzIZzAjZY8N4rE8dos202NrI7wM+tjiXMv4VDWRC"
    "YkXS5PcnTOZXy2FNb3gpuV8ozaHyWGWJwpxsSOZ1oG6By8SCgBwoTucNflYl+w2aUY1ex7l7e9bmiBIEOecKP40CRFzAUAgv4LbR"
    "KMFoGJYnjpAvWfea4/vsGQvJb+IdEgDAnn78L54kKJkwT1loxbq3KR5GNJVDSD1+twZM1nm6BqeXt2rnG1j9jUf7+7EPMx7frT8+"
    "zyNjrqsCUSM7pHUdcrR6Hsb3Xc/prHkWq3NVDV2dv8psDZ+pgz5+YrWTV3cylA8bbJQ3ctTLOQ5MDpkcfej8Iw6GWIQTrfq73h9G"
    "rre6vNhIQ68MPjzKNzlqQ4+rGki1zPbjiDENTDzrDa1o2br+MrlFo32JWQSLhzgzkV7msaAIeS7CP6yQgzxKfEokFpFXzU5/7C5D"
    "ziRXgCMlJuBTllksmMeCQ9vwEqEiJ+ZPwjMJryY4KCG5iJB4/b4fWtcKp9cePw9lnUD7V8nTrx5/I9naTv548osIefdXyU89hvQz"
    "UDSSb3gQVIqVxGW/KM5IYuAssN8F9/O6CeAJtGPOqTBjPKKwSCzTXkNg22mVIsQNUFnoLLVepRaMWJQYq1UK9n2voebBHITi2UkQ"
    "x+aKC4WsLQS+NXyUVEIwhqttDORbIUnK0WPvXZJpXa6tNbJmI8kaGYeUZaI6GZ/B6TNeJOFxyoOwe3V93hDrYlmFcLdxpQKhiy6t"
    "sqZQhodwCaZ4ZLMoBYemIYUUPhyQi3BkPuJ/0TSJpmTP1z51za/9zMvUxg2T/vZ7HWVZyM4+DbcMMDkxYejBhxfoHW//K6LWFkra"
    "c1QWkA5ALFITrd21W5WHlymdRtZkyYUsXrtWq9Xft6d72bOuvWr65/7Fy/3Di16tFooaKAY/xRc/FjMMIjMjZ6/ve5n6bezVceXj"
    "SJtnrePfye7GtL+MetTPEWyWesnJtOlni54CAOWMTZ14ll10VjW19km/7wuX+h5QIiiE+g4Z80wbBJ64xGpX6lLjd/yPlx70LCSk"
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
    y_meta = (y_ok + y_nok) / 2 - 0.6      # Meta un poco más abajo: arriba queda el logo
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
        # Arriba a la izquierda, encima de la caja Meta (zona libre)
        y_lg = (y_top - (1.15 if con_chips else 0.3) + (y_meta + h / 2)) / 2 + 0.15
        alto_logo = max(min(3.0, 2 * ((y_top - (1.15 if con_chips else 0.3)) - y_lg)), 1.2)
        fig.add_layout_image(dict(
            source=uri, xref="x", yref="y", x=12.8, y=y_lg, xanchor="center", yanchor="middle",
            sizex=23.6, sizey=alto_logo, sizing="contain", layer="above", opacity=1))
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
