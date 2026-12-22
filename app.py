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
    "G6pFljt5oc5UX9W2T6EhZHWVXGccOH7HGtGXVpBS/mJdi2PRG/DZ6VE5pUuOp4TMN4UkCGyk8ls/ZgetWynaKeCW/cuhKyST2fOJ"
    "t5GA0XO3JplbksO1LXnHiQ33mU/8+6MP/Zdf/I5qWBak4IuFH7xwLcXHkmcZzQyvQrsbYdBM81MGdQyxeSKkk9DDjq8Y7NZZV/fa"
    "1I5ylR27/cxjb//+n/jsePOiVsZ7qEj4B6BEnaE1Qijd8fUkKJBHbjtpfvuT//KOp377c99cjqconPGOv0HQ2cMRV8KFlb8r/PuM"
    "2+5ZePeOveVdfAD3iRnMbDIeQrgm73W368/ce+/nXvet3/fE8NxTuehvIAlNhV6z4/GYwVRmXa/yCFqZaFQ26vdJXyRpVxm6JABQ"
    "SFI9N5VDL6SfVvrU3avTz/7L/+Otj3zxd79JwqaWM1LYvnhoy+DK7kXeyex9v+e7P3Pinvdc2Nm6mGmlLIZA2iJzqsyd7nhXW2wz"
    "TmmFq3Q4ahrRdbYei2531n6LmjzU80GJhJVYPSWJ2sWeK+Xn/tXfffeFs0/e7YysHP90DtvBUzsdFWded/fT3/IDf+oLg82JDqlm"
    "/KcmnnXF1/DLHON/gOcZDhjhduU9yopz3bfj6dn8s//s779/Z+vSqhRZ7ZzBZ8lLJ7EeJ3uZvuved/zO637PA4+Xw0uK51dS7szU"
    "O9NxLps4V/c6DtMvbX7cFoLcqNj2ulpvmkNQo4lJLwVse1oxP1c5zSpeZPCdVMFdj9+jq3hR88iLqRF8WRtFXqIGketbvyxo/GDb"
    "l2OBeeZNnxfM+t3ud3naB7p+x7Zgw+e+c2KznmrhO82ot9oaJfJMdEytxw7qn5JCa+ms0ejyHaIAylmdS4x5w9xfyH6kK2HzXOX0"
    "5cHOSvb2t/7UmVOn3juclFWeZVnIGQe1LmRvUZAcD4cC57k4exfn1tjowQ0hcSQcDp3BCDqmcZUmnZpA0nxf+P/h1xwuedIHRsEF"
    "7z9Ck0es7+PaP9R84B/Mn9keRnNHcGoE2VUDGPxp4kc7FsjxDFoIQdHvLxk/pzo/3I4aQK4LjPWBqV6QLU5mNYCh4WM2Ki5BXNO8"
    "EWsA07i1BFJBqZtBX/t6OKK1bufNDmDJzR2NrUto2Ah3D8pfWFFMdbNqCD/DtL5oJZOmeXCqFUCF9fJQ3gBx7Nk38/4Lf8e5xtE7"
    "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"
    "F4aNKtDggVQWPAAFAx9G89beowJQTZ1QSmg92t4xz585/v67zpz5Lucs2gJkJqVC4gKqHkrKuMYvnqgDzKWmCQjb0PKBIaHWLyT0"
    "AgyGVG4kpLaf3vwhIEJfSlVGIzyGjTBzN03lgFIYfmki5QLliRVKdPNinUhBcI0agCikppvvJ6dFg4lzmPXbAsqo+CWLlYb6osoX"
    "6i2xLXEkW/w6pyYUTmUG/S3QEPdSxAaQlENnNktmLXF3Jp7kG2dH9gR7CQLD08VaOX4d8XAy6wPhdCw/e4TgAG0xmdz6sKb9wh/v"
    "pCJG+k51km2oDS0yMYubhIW4U+GTGKr/0nPDABAFexHaWvLVrCkm3Dv8HbeR9xX2D94zGxtswmsOexRtKqyBhrpA70gJIZBsHU5L"
    "+/rjp+4dDoYXL587+6kjWVGjfD3cDwdf7w2+JCFN7613KGvwXH3FNYNklFcSRYHOK1l75PIUQSrM+buFWn0na5f5kTA+I+HHmaHM"
    "OrchyZ1zRF3s/DWiyU4tj2eFdW5dKDvkQQ6HYhoYDSEZSjyQBk6RagFnETpmbvF08K0NgB8nAfXvOJF/AenfJ3anrJ/tkritIKEB"
    "WStaoquSOl0ajqaqNFZVlUVznFRsanpzAgrQ+kpG5y9sKyH0W8999ev3nPnW93393FNXwhARpDccCv4LIrFNNa1Slhc4kqjzZ0lT"
    "rvXm9ljX1qrJhBPUXP98w4HOKuNodUWJneFYUjf74KP/8cl/rDVclCotYBUtnRd4QsyEH14SUq95FDeisM/QQHrf80ILyQg02FEq"
    "J1lRgd9FMhekciVUL6Ns52sP/sCf/6s/lPU7mdsa1RJDBNq/Z7BvMPnpfe95g/nmb7nvnl//xV/4wLs+8t3/+plHbGa2NqWS0g5F"
    "Vhe9joMjk51Yp8m4rCvs1NbS1KXjbZNTorxD6xArkWk1HVHXpdR5IaQbow3G12KVqsqpze0hV01vDWoFH1BEZSytdJT67//S97tf"
    "+/QXP/Tv/t7f+M7v+b/9d7/8/ENfXs+667V3NZJeXtQ4nKLgUHlZ4RCDNBQOFySOnKHyn/6Vf/1j3/mht9/+I9//vmowqQrYr6XP"
    "Um0sHVrN7dYOm9i/79xTD/6zTldVtZhoNR2L0ufCZ1aKsRCyC/3mGGWTLarptKN+KKQpSMpxuePLrTV0gPvVLv9akWnucJoi0o5J"
    "KtkC8cJU2pFIzSPt+x1OPjrhkm+brxdEAAgX1QkmRTAFUsTtjmEEgHBRx/D1QPCm1QYeRA1MZSVznoH7g7+5eb+IvUyf52v/Zo0f"
    "cuCsQOoXP1wRz9lM9r1FM4fsFLlY854GmZao+0NZgtBW9KSlEr0eSuAjqi1Dn1Sl44YPTM8S8Fop6rL+Qr94w8m77/5RneWdUTU1"
    "vaLAOTPM6E2gFwGPYavp4gwiXDiZswlC86Fp1Lz46eK/W6pfYhk8T4K8cAmcQA0Xuttwwg5qH2xdkEVh8DOxwxSAF5KRwYydYS3+"
    "dudu5dh13ESqCYvj4OL82QCDSfkLqd/Qihr88hpQjF56XIDZpF3jmTpO/OD6Ne62i6pWArWo3gV0TkiT8jip9zfcGjAyepUnNXQm"
    "PO6O9ESpzq8BrmSynJ4tqH2huSY2aITm27Dq0Pwb/KwBkjPeb2MtR1AcA/GyLsnaWujuDdaG4XU1vSSsYqYPR6hPTITDNY/xdcPQ"
    "mXd7OvDwtgRlk9eI95vf39BYBAUXncFjV6GWx73hzJ3v+eJocGE03PlykXeyyjufodGZBENbbFPGJxvfBo0GTOuFghYeRpCgOQQL"
    "Ja561Dco6zzyTxPSpDJ4RWrqaGs2vRd1nqlOXfi+KPnVZaYj67WpGw1rVPn4Pq3QRE1sWwW8jIYQuoReBNekgdsNIR/8INGnPx12"
    "cytuNRXw1gbA+XiQCDNu+fh7hcGQqueviCobSlMJ8RWcHDtCXtqu/GOb+EBqqnF8fFGEtTtQLnhYEL0wYKNMjCnMN0dnM2PHmZvC"
    "tHnV6dUVa6sxOS1FX2UC7aDluMpGQ4IGLZ+/NPZP7SialvyjJPyCusHAQzFk4LCUdGXiUbOjtna2tTHbmS+tcEoZK3LrMyls1XXZ"
    "hrVSj3xhMSYFnVVCVKaU4vg6KVdK0RXKqFUhRKXyiuTOlQu9t3/0tu1/+Jf+9jsPnzz07h974P3+hQGJcztg2fDLLAW6a6aVpXfc"
    "kdEP/aH3yU//5kPf9ZXP/Nqn8u5aNRlvKyW6thBGlJOR03LFUk6wJRO+mginerZjUGg0JDnKPUwCJ8gQwB8Fhwycx2ADMxJqZ6ei"
    "YsXTuKzo6UsVPTchf3FHEYCUHR28Ijkw9NY7jor/5s/+QfGX/h9//yfOPvjFL+lOt6zKyz0lMitc7gF+2HaB9jLuJS68q0p5/J57"
    "Rj//t//BO1eK8oGP/eUfqEmp7NHzsKpJ6TH2lOVpIJd22IdMy2mZT2uL9m+eVi71jqxNZnhSeb0qcrpIRq9QNTgncnWSppfPU7bS"
    "cxi/PC53SHfWfJh5NzPohnfjWpxgsjO5OnXQKIRzqWK8pnlVEMG2Mq0uYlxPDSRJGbxW9/B8nSCAsK0KHjQ1fFNB8MZSwgf44rVS"
    "v9z5W4ldjR8nUuMH6gdi6hfqHwxJcRByToy4+YMIs36ngD9Xy6lzouh0qLK1HOS5kKZSxmHmvRC4xKi3yhmVYewvS85KkrMy81IK"
    "5eXEimxFC/flulxfffOb/+jR1fWjV6ZT080yDEjgIRH8InGc4ets4rFLUQu3h8L5dAOfzFPTR1IM07KWrJGEq/l0QEgvRupJnnRO"
    "svccACGsPFitMEoBGuErp1Hfr0JdHHJ3aM3H/dpPwKuNaiJDX0z58nPG2j42NA41cXyfmIJOfnwhTRoOXqyScfdXatlI5+1QAj6f"
    "s0totyjSB2r2mCavvDjm8aDJpDbtI3EzU3lwLFhij72YMm7b0sRnCYreLOXaFqNmAmV6ZGw8CYJfU3IUSxWbSO91e5Ov/gLFGsT4"
    "WUnp6KinsvoH9GvWkYRW76mTZWI8Kd1aURT33Hn3Bx7+2oMXb3PmeZj2CeHQOI0OYA/whOkl+n/5k8PFTOxaqKEQ4jmhCBoFuHS+"
    "gGCglcJYQOMs9dFhlXsxMpnsydr1nBeDvFJ1WfP3c+Kl35B9P1oZUXesPBpC1qZTdbnTsZjuilTwqdNET58/JWqkghfZwaAjeFfd"
    "wq0Ze6Xxbo34OHmcJNKJIgV86HAdM3arybaAoYatJmKEHa6kqOuarows7Uw97Uzdwn+Dkmh4jX97PrZ0tDUlGpUhVSFtrczWKKcp"
    "zvZTbeyOLoc7masmmR+YbDga6qoeanx+Ny8SfsCoaWn99nTv5w/Pvb9/25NwP6xvWgfZfrz5Ql6PJwWNB3lVVxnV06wa7mTGD1Q1"
    "HGiqphqF5pWplRjVqqOEKsc72m9XWvpcFqKCbq6cgAWtELedIvH0b/7G9/3hP/AtG3fffcI9vQnjWsHPuWsfVkTDStDjl7z+3o++"
    "073lDSfv//x/+OR7NjZWyI2mSEtnpRkUmP9duZ0sq8YZ1QNd1VNNNNGoM7SlkLWpFSqDPKZLGTRX11plhXQD0pWfaONJrlMXTdBy"
    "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"
    "hWSQuGoAf/gLPoDoZWsykUlaugXKKI4+xwTxsnSL0JGAqgqURtZP5IUoFdRIS46soWKZrjlFY9SYswYj5F66K1flvr/+XXLnW79R"
    "mbRjql3mfRVeuis78vG/8/flwtt+VpoTW1Jubyt1UWiYMSznFPkzKcZYQPwCcQnAIYY7/A96yeXjT8uF//Efy+5/+CU5833fLWtv"
    "+kIFgVmokJu5VCFsKPAfvL4rMl0X2OHkCAf7I/qi0mbjs3xmI1YwA2J2KFu08tmxJSrYrt09snub/7c/I80Xf6F4lKobb39YYeY+"
    "Pxo8eEtG4xq7l5PpG18vzateKYv3PyzXf+JtcvDb72KOJO10LNfyiO9e0MoX3fXrUt/1Ejn9Hd8q9Utfoswid+EJUnd//Tfl6s/+"
    "vCyfPC++QW34XqavvEdOfcuf5r/NnXdIsbGmIXcA+dpLefqklBsb/M7qmuXrp8IRgFM8UounzxGo3fTn3iqnv+5PyvTul9Juhaxb"
    "zpF8vgbV7MkTcsu3/mk5+w1fKQcf+aQ8/W9/Vp78sX8j/eGhlKdOcqFANTmT5bJAxSYXA3rYny4ajdq2f1YhWmVkNNy7IjLyHdGx"
    "Pk8gz9NXnhGPWi1yKSqDBzUKdoigjiTG3WwpzpuDwU1HVzB9cHyz8gp4nFgHiyFhqJpojY9v4RnHmatRFrJ/wyAEQbpJSN5NvIuo"
    "wISedxgjy8Dldhngr85lLV+89qIwgDcSf4wbc/+sjcO/aDfdfLO0+xelO7xqn8FK7pxgYPdrZfJ763HhDvsTYVa84+Srf/Mn5fBd"
    "k65rNqRvKnH1pIQfYFWVMFXxRRFdKBDLhwC8hA0MbSIx00Kpy2qALK0BixZ0h1zICfl6iOMVUJypZ8bKJw9JXqVl/mvumR4r53Ts"
    "mUCGtLMCFa70GdfC3rCIAkzl30NBdduehcjQ+aiBtL9tpNHv6OZXc9IAbFavcQwdMNLAFa6UBPZeROEynYJ1F3wd0msL7uZtK5Fv"
    "lJR9jgO3Vm1XeajZnJCo8i7iROHIiBUXszHINxlywX64AWNubP9Qw5q3oB5DtjY53p4jzDS2qMnNgGh8ZgUjO+3VjDWoewe0mO1b"
    "6Cm+EjlS/aiAUPlQKKj1ImoxEPwBoywKyzgjUwzKe5orsuiiQbeh9w/TSsnEMHwHPo8AmpoZo5dJrxmuvAK/VczNwSWIq2ulveH1"
    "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"
    "gbe5hTa1c0oAAAAASUVORK5CYII="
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
        # En el hueco libre entre RFIC OK y RFIC NOK, centrado entre las dos columnas
        alto_logo = max(min(2.6, (y_ok - y_nok) - 1.6), 0.8)
        fig.add_layout_image(dict(
            source=uri, xref="x", yref="y", x=42.0, y=y_meta, xanchor="center", yanchor="middle",
            sizex=23.5, sizey=alto_logo, sizing="contain", layer="above", opacity=1))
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
