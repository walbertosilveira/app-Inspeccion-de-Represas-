import io, math
from datetime import datetime
import pandas as pd
import numpy as np
import streamlit as st
import matplotlib.pyplot as plt
import matplotlib.tri as mtri
from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.ticker import FuncFormatter, MultipleLocator

# === Mapa satelital interactivo ===
import folium
from streamlit_folium import st_folium
from pyproj import Transformer

# === PDF profesional con ReportLab ===
import os
import tempfile
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak, Table, TableStyle, Image
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

# === Informe Word editable ===
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH


st.set_page_config(page_title="Planilla de inspección de represas", layout="wide")
# Portada institucional de la app
if os.path.exists("logo_ministerio.png"):
    col_logo_1, col_logo_2, col_logo_3 = st.columns([1, 2, 1])
    with col_logo_2:
        st.image("logo_ministerio.png", width=420)

st.markdown(
    """
    <h1 style='text-align:center; margin-bottom:0px;'>
        PLANILLA DE INSPECCIÓN
    </h1>
    <h4 style='text-align:center; color: gray; margin-top:0px;'>
        Inspección de Represas de Tierra
    </h4>
    <hr style='margin-top:18px; margin-bottom:24px;'>
    """,
    unsafe_allow_html=True
)

st.write("Carga puntos topográficos, calcula parámetros geométricos y genera un informe PDF/Word estilo planilla de inspección.")

uploaded = st.file_uploader("Subí tu archivo Excel/CSV/TXT", type=["csv", "txt", "xlsx"])

def read_file(file):
    name = file.name.lower()

    def normalizar_si_sin_encabezado(df_tmp, contenido=None):
        """
        Si el archivo viene sin encabezado, Pandas usa la primera fila como nombres de columnas.
        Esta función detecta ese caso y relee/asigna columnas estándar.
        """
        nombres = [str(c).strip().lower() for c in df_tmp.columns]
        claves = {"numero", "número", "x", "y", "z", "descripcion", "descripción", "codigo", "código"}
        tiene_encabezado = any(n in claves for n in nombres)

        if not tiene_encabezado and len(df_tmp.columns) >= 5:
            if contenido is not None:
                df_sin = pd.read_csv(io.StringIO(contenido), sep=None, engine="python", header=None)
            else:
                file.seek(0)
                df_sin = pd.read_csv(file, sep=None, engine="python", header=None)
            df_sin = df_sin.iloc[:, :5].copy()
            df_sin.columns = ["Numero", "X", "Y", "Z", "Descripcion"]
            return df_sin

        return df_tmp

    if name.endswith(".xlsx"):
        df_xlsx = pd.read_excel(file)
        return normalizar_si_sin_encabezado(df_xlsx)

    if name.endswith(".txt") or name.endswith(".csv"):
        content = file.getvalue().decode("utf-8-sig", errors="ignore")
        try:
            df_txt = pd.read_csv(io.StringIO(content), sep=None, engine="python")
        except Exception:
            df_txt = pd.read_csv(io.StringIO(content), sep=r"\s+", header=None)
        return normalizar_si_sin_encabezado(df_txt, content)

    df_csv = pd.read_csv(file, sep=None, engine="python")
    return normalizar_si_sin_encabezado(df_csv)

def norm_text(x):
    return str(x).strip().lower()


def parse_float_manual(valor):
    """Convierte texto manual a float. Acepta coma o punto decimal."""
    if valor is None:
        return None
    txt = str(valor).strip().replace(",", ".")
    if txt == "":
        return None
    try:
        return float(txt)
    except Exception:
        return None


def format_pk(m):
    m = float(m)
    km = int(m // 1000)
    rest = m - km * 1000
    return f"{km}+{rest:06.2f}"

def pk_formatter(x, pos):
    return format_pk(x)

def calcular_distancia_acumulada(df):
    out = df.copy().reset_index(drop=True)
    out["Distancia tramo"] = np.sqrt(out["X"].diff()**2 + out["Y"].diff()**2).fillna(0)
    out["Distancia acumulada"] = out["Distancia tramo"].cumsum()
    out["Progresiva"] = out["Distancia acumulada"].apply(format_pk)
    return out

def calcular_anchos_pares(base_df):
    base_df = base_df.copy()
    base_df["Numero_num"] = pd.to_numeric(base_df["Numero"], errors="coerce")
    base_df = base_df.sort_values("Numero_num").reset_index(drop=True)
    registros = []
    for i in range(0, len(base_df) - 1, 2):
        p1 = base_df.iloc[i]
        p2 = base_df.iloc[i + 1]
        H = math.sqrt((p2["X"] - p1["X"])**2 + (p2["Y"] - p1["Y"])**2)
        registros.append({
            "Base 1": p1["Numero"],
            "Base 2": p2["Numero"],
            "Cota Base 1": p1["Z"],
            "Cota Base 2": p2["Z"],
            "Ancho corona (m)": H,
            "Diferencia cota (m)": p2["Z"] - p1["Z"]
        })
    return pd.DataFrame(registros)


def codigo_simple(valor):
    txt = str(valor).strip().lower()
    reemplazos = {
        "á": "a", "é": "e", "í": "i", "ó": "o", "ú": "u",
        "ñ": "n"
    }
    for a, b in reemplazos.items():
        txt = txt.replace(a, b)
    txt = txt.replace("-", " ")
    txt = " ".join(txt.split())
    return txt

def puntos_por_codigo_sm(data, tipo):
    """
    Devuelve puntos según los códigos nuevos:
    - borde_sm_arriba
    - borde_sm_abajo
    - talud_arriba_sm
    - talud_abajo_sm
    """
    cod = data["Descripcion"].apply(codigo_simple)

    if tipo == "borde_sm_arriba":
        mask = cod.str.contains("borde", na=False) & cod.str.contains("sm", na=False) & cod.str.contains("arriba", na=False)
    elif tipo == "borde_sm_abajo":
        mask = cod.str.contains("borde", na=False) & cod.str.contains("sm", na=False) & cod.str.contains("abajo", na=False)
    elif tipo == "talud_arriba_sm":
        mask = cod.str.contains("talud", na=False) & cod.str.contains("sm", na=False) & cod.str.contains("arriba", na=False)
    elif tipo == "talud_abajo_sm":
        mask = cod.str.contains("talud", na=False) & cod.str.contains("sm", na=False) & cod.str.contains("abajo", na=False)
    else:
        mask = pd.Series([False] * len(data))

    return data[mask].copy()

def calcular_talud_automatico_sm(data, lado):
    """
    Calcula talud automático usando:
    - Aguas arriba: Borde SM-arriba -> punto de menor cota de Talud aguas arriba SM
    - Aguas abajo:  Borde SM-abajo  -> punto de menor cota de Talud agua abajo SM
    """
    if lado == "arriba":
        borde = puntos_por_codigo_sm(data, "borde_sm_arriba")
        talud = puntos_por_codigo_sm(data, "talud_arriba_sm")
    else:
        borde = puntos_por_codigo_sm(data, "borde_sm_abajo")
        talud = puntos_por_codigo_sm(data, "talud_abajo_sm")

    if len(borde) == 0 or len(talud) == 0:
        return None, pd.DataFrame()

    p_sup = borde.iloc[0]
    # Para la relación general del talud se toma el punto de menor cota del talud.
    p_inf = talud.loc[talud["Z"].idxmin()]

    H = math.sqrt((p_inf["X"] - p_sup["X"])**2 + (p_inf["Y"] - p_sup["Y"])**2)
    V = abs(p_inf["Z"] - p_sup["Z"])

    if V == 0:
        return None, pd.DataFrame()

    relacion = H / V

    info = {
        "p_sup": p_sup["Numero"],
        "p_inf": p_inf["Numero"],
        "H": H,
        "V": V,
        "relacion": relacion,
        "cota_sup": p_sup["Z"],
        "cota_inf": p_inf["Z"],
        "lado": lado
    }

    tabla = pd.DataFrame({
        "Talud": ["Aguas arriba" if lado == "arriba" else "Aguas abajo"],
        "Punto superior": [p_sup["Numero"]],
        "Código superior": [p_sup["Descripcion"]],
        "Cota superior": [f"{p_sup['Z']:.3f} m"],
        "Punto inferior": [p_inf["Numero"]],
        "Código inferior": [p_inf["Descripcion"]],
        "Cota inferior": [f"{p_inf['Z']:.3f} m"],
        "H": [f"{H:.3f} m"],
        "V": [f"{V:.3f} m"],
        "Relación": [f"1V : {relacion:.2f}H"]
    })

    return info, tabla



def calcular_altura_maxima_sm(data):
    """
    Calcula altura máxima automática usando:
    - Punto superior: corona SM
    - Punto inferior: punto de menor cota de Talud aguas abajo SM
    """
    cod = data["Descripcion"].apply(codigo_simple)

    mask_corona = cod.str.contains("corona", na=False) & cod.str.contains("sm", na=False)
    corona_sm = data[mask_corona].copy()
    talud_abajo_sm = puntos_por_codigo_sm(data, "talud_abajo_sm")

    if len(corona_sm) == 0 or len(talud_abajo_sm) == 0:
        return None, pd.DataFrame()

    # Se toma como corona el punto de mayor cota de corona SM.
    p_sup = corona_sm.loc[corona_sm["Z"].idxmax()]
    # Se toma como pie del talud aguas abajo el punto de menor cota.
    p_inf = talud_abajo_sm.loc[talud_abajo_sm["Z"].idxmin()]

    altura = abs(float(p_sup["Z"] - p_inf["Z"]))
    distancia_horizontal = math.sqrt(
        (p_inf["X"] - p_sup["X"])**2 +
        (p_inf["Y"] - p_sup["Y"])**2
    )

    info = {
        "p_sup": p_sup["Numero"],
        "p_inf": p_inf["Numero"],
        "z_sup": p_sup["Z"],
        "z_inf": p_inf["Z"],
        "altura": altura,
        "H": distancia_horizontal
    }

    tabla = pd.DataFrame({
        "Parámetro": [
            "Punto superior",
            "Código superior",
            "Cota superior",
            "Punto inferior",
            "Código inferior",
            "Cota inferior",
            "Altura máxima",
            "Distancia horizontal"
        ],
        "Valor": [
            str(p_sup["Numero"]),
            str(p_sup["Descripcion"]),
            f"{p_sup['Z']:.3f} m",
            str(p_inf["Numero"]),
            str(p_inf["Descripcion"]),
            f"{p_inf['Z']:.3f} m",
            f"{altura:.3f} m",
            f"{distancia_horizontal:.3f} m"
        ]
    })

    return info, tabla


def puntos_vertedero_reales(data):
    """
    Selecciona puntos de vertedero reales.
    Excluye códigos ini/fin para que el cálculo use puntos del vertedero.
    """
    cod = data["Descripcion"].apply(codigo_simple)
    mask = cod.str.contains("vertedero", na=False)
    mask = mask & (~cod.str.contains("ini", na=False)) & (~cod.str.contains("fin", na=False))
    return data[mask].copy()

def calcular_vertedero_automatico(data):
    """
    Calcula:
    - ancho del vertedero: distancia entre primer y último punto Vertedero
    - cota mínima del vertedero
    - cota máxima del vertedero
    """
    vert = puntos_vertedero_reales(data)

    if len(vert) == 0:
        return None, pd.DataFrame()

    vert = vert.sort_index().reset_index(drop=True)

    p_ini = vert.iloc[0]
    p_fin = vert.iloc[-1]

    ancho = math.sqrt((p_fin["X"] - p_ini["X"])**2 + (p_fin["Y"] - p_ini["Y"])**2)
    cota_min = float(vert["Z"].min())
    cota_max = float(vert["Z"].max())

    info = {
        "p_ini": p_ini["Numero"],
        "p_fin": p_fin["Numero"],
        "ancho": ancho,
        "cota_min": cota_min,
        "cota_max": cota_max,
        "cantidad_puntos": len(vert)
    }

    tabla = pd.DataFrame({
        "Parámetro": [
            "Punto inicial vertedero",
            "Punto final vertedero",
            "Cantidad de puntos vertedero",
            "Ancho del vertedero",
            "Cota mínima vertedero",
            "Cota máxima vertedero"
        ],
        "Valor": [
            str(p_ini["Numero"]),
            str(p_fin["Numero"]),
            str(len(vert)),
            f"{ancho:.3f} m",
            f"{cota_min:.3f} m",
            f"{cota_max:.3f} m"
        ]
    })

    return info, tabla

def calcular_franquia_automatica_sm(data):
    """
    Franquía = cota mínima de toda la corona - cota mínima de vertedero.
    Usa todos los puntos cuyo código contiene "corona", no solamente "corona SM".
    """
    cod = data["Descripcion"].apply(codigo_simple)
    mask_corona = cod.str.contains("corona", na=False)
    corona_total = data[mask_corona].copy()
    vert = puntos_vertedero_reales(data)

    if len(corona_total) == 0 or len(vert) == 0:
        return None, pd.DataFrame()

    cota_min_corona = float(corona_total["Z"].min())
    cota_min_vertedero = float(vert["Z"].min())
    franquia = cota_min_corona - cota_min_vertedero

    info = {
        "cota_min_corona": cota_min_corona,
        "cota_min_vertedero": cota_min_vertedero,
        "franquia": franquia
    }

    tabla = pd.DataFrame({
        "Parámetro": [
            "Cota mínima de toda la corona",
            "Cota mínima vertedero",
            "Franquía"
        ],
        "Valor": [
            f"{cota_min_corona:.3f} m",
            f"{cota_min_vertedero:.3f} m",
            f"{franquia:.3f} m"
        ]
    })

    return info, tabla



def obtener_puntos_corona_sm(data):
    cod = data["Descripcion"].apply(codigo_simple)
    mask = cod.str.contains("corona", na=False) & cod.str.contains("sm", na=False)
    puntos = data[mask].copy()
    puntos["Numero_num"] = pd.to_numeric(puntos["Numero"], errors="coerce")
    puntos = puntos.sort_values("Numero_num").reset_index(drop=True)
    return puntos

def construir_eje_corona_sm(corona_sm):
    """
    Ordena puntos corona SM y calcula distancia acumulada del eje.
    """
    eje = corona_sm.copy().reset_index(drop=True)
    eje["dx"] = eje["X"].diff()
    eje["dy"] = eje["Y"].diff()
    eje["dist_tramo"] = np.sqrt(eje["dx"]**2 + eje["dy"]**2).fillna(0)
    eje["progresiva_m"] = eje["dist_tramo"].cumsum()
    eje["Progresiva"] = eje["progresiva_m"].apply(format_pk)
    return eje

def vector_tangente_eje(eje, i):
    """
    Calcula vector tangente local del eje en el punto i.
    """
    if len(eje) < 2:
        return None

    if i == 0:
        dx = eje.loc[i + 1, "X"] - eje.loc[i, "X"]
        dy = eje.loc[i + 1, "Y"] - eje.loc[i, "Y"]
    elif i == len(eje) - 1:
        dx = eje.loc[i, "X"] - eje.loc[i - 1, "X"]
        dy = eje.loc[i, "Y"] - eje.loc[i - 1, "Y"]
    else:
        dx = eje.loc[i + 1, "X"] - eje.loc[i - 1, "X"]
        dy = eje.loc[i + 1, "Y"] - eje.loc[i - 1, "Y"]

    norma = math.sqrt(dx**2 + dy**2)
    if norma == 0:
        return None

    tx = dx / norma
    ty = dy / norma
    return tx, ty

def calcular_perfiles_transversales_sm(data, ancho_busqueda=40.0, tolerancia_eje=3.0):
    """
    Para cada punto Corona SM, construye una transversal perpendicular al eje.
    Selecciona puntos cuya distancia longitudinal al eje local sea menor a tolerancia_eje
    y cuya distancia lateral esté dentro de ancho_busqueda.

    Devuelve:
    - resumen de secciones
    - diccionario de perfiles por sección
    """
    corona_sm = obtener_puntos_corona_sm(data)
    if len(corona_sm) < 2:
        return pd.DataFrame(), {}

    eje = construir_eje_corona_sm(corona_sm)
    perfiles = {}
    resumen = []

    for i, centro in eje.iterrows():
        tang = vector_tangente_eje(eje, i)
        if tang is None:
            continue

        tx, ty = tang
        # Vector normal perpendicular
        nx = -ty
        ny = tx

        dx = data["X"].astype(float) - float(centro["X"])
        dy = data["Y"].astype(float) - float(centro["Y"])

        # Coordenada longitudinal respecto al eje local
        long_local = dx * tx + dy * ty
        # Coordenada transversal
        transv = dx * nx + dy * ny

        mask = (abs(long_local) <= tolerancia_eje) & (abs(transv) <= ancho_busqueda)
        perfil = data[mask].copy()
        if len(perfil) < 2:
            continue

        perfil["Distancia transversal (m)"] = transv[mask].to_numpy()
        perfil["Distancia eje local (m)"] = long_local[mask].to_numpy()
        perfil = perfil.sort_values("Distancia transversal (m)").reset_index(drop=True)

        cota_corona = float(centro["Z"])
        cota_min = float(perfil["Z"].min())
        cota_max = float(perfil["Z"].max())
        altura = cota_corona - cota_min

        seccion_id = f"{int(i)+1} - Pto {centro['Numero']} - PK {centro['Progresiva']}"

        perfiles[seccion_id] = perfil

        resumen.append({
            "Sección": seccion_id,
            "Punto Corona SM": centro["Numero"],
            "Progresiva": centro["Progresiva"],
            "Cota Corona SM": round(cota_corona, 3),
            "Cota mínima sección": round(cota_min, 3),
            "Cota máxima sección": round(cota_max, 3),
            "Altura sección (m)": round(altura, 3),
            "Puntos usados": len(perfil)
        })

    resumen_df = pd.DataFrame(resumen)
    if len(resumen_df):
        resumen_df = resumen_df.sort_values("Altura sección (m)", ascending=False).reset_index(drop=True)

    return resumen_df, perfiles

def crear_figura_perfil_transversal(perfil, titulo="Perfil transversal", marcar_puntos=True):
    fig, ax = plt.subplots(figsize=(12, 5.5), dpi=140)

    x = perfil["Distancia transversal (m)"].to_numpy()
    y = perfil["Z"].to_numpy()

    ax.set_facecolor("#FAFAFA")
    ax.plot(x, y, linewidth=2.2, marker="o" if marcar_puntos else None, markersize=4.5)
    ax.fill_between(x, y, min(y) - 0.5, alpha=0.12)

    if marcar_puntos:
        for _, row in perfil.iterrows():
            ax.annotate(
                str(row["Numero"]),
                xy=(row["Distancia transversal (m)"], row["Z"]),
                xytext=(4, 5),
                textcoords="offset points",
                fontsize=7
            )

    ax.axvline(0, linestyle="--", linewidth=1.1)
    ax.set_title(titulo, fontsize=13, fontweight="bold")
    ax.set_xlabel("Distancia transversal respecto al eje Corona SM (m)")
    ax.set_ylabel("Cota (m)")
    ax.grid(which="major", alpha=0.55)
    ax.grid(which="minor", alpha=0.25)
    fig.tight_layout()
    return fig


def preparar_opciones_puntos(data):
    return [
        f"{idx} | Pto {row['Numero']} | {row['Descripcion']} | Z={row['Z']:.3f}"
        for idx, row in data.iterrows()
    ]

def seleccionar_puntos_por_opciones(data, opciones_seleccionadas):
    if not opciones_seleccionadas:
        return pd.DataFrame()
    indices = []
    for op in opciones_seleccionadas:
        try:
            indices.append(int(str(op).split("|")[0].strip()))
        except Exception:
            pass
    if not indices:
        return pd.DataFrame()
    return data.loc[indices].copy().reset_index(drop=True)

def ordenar_perfil_manual(df_puntos):
    """
    Para perfiles manuales, respeta el orden en que el usuario selecciona los puntos.
    Esto es clave para perfiles transversales: por ejemplo 83 -> 84 -> 85 -> 86 -> 87,
    aunque los números no estén perfectamente ordenados en el archivo.
    """
    return df_puntos.copy().reset_index(drop=True)

def crear_perfil_por_puntos(df_puntos, titulo="Perfil", marcar_puntos=True):
    perfil = ordenar_perfil_manual(df_puntos)
    perfil = calcular_distancia_acumulada(perfil)

    fig, ax = plt.subplots(figsize=(12, 5.5), dpi=140)
    x = perfil["Distancia acumulada"].to_numpy()
    y = perfil["Z"].to_numpy()

    ax.set_facecolor("#FAFAFA")
    ax.plot(x, y, linewidth=2.2, marker="o" if marcar_puntos else None, markersize=4.5)
    ax.fill_between(x, y, min(y) - 0.5, alpha=0.12)

    if marcar_puntos:
        for _, row in perfil.iterrows():
            ax.annotate(
                str(row["Numero"]),
                xy=(row["Distancia acumulada"], row["Z"]),
                xytext=(4, 5),
                textcoords="offset points",
                fontsize=7
            )

    ax.set_title(titulo, fontsize=13, fontweight="bold")
    ax.set_xlabel("Distancia acumulada (m)")
    ax.set_ylabel("Cota (m)")
    ax.grid(which="major", alpha=0.55)
    ax.grid(which="minor", alpha=0.25)
    fig.tight_layout()
    return fig, perfil

def crear_figuras_transversales_manuales(secciones_manuales, marcar_puntos=True):
    figs = []
    tablas = {}
    resumen = []

    for nombre, puntos in secciones_manuales.items():
        if puntos is None or len(puntos) < 2:
            continue

        fig, perfil = crear_perfil_por_puntos(
            puntos,
            titulo=f"Perfil transversal - {nombre}",
            marcar_puntos=marcar_puntos
        )

        altura = float(perfil["Z"].max() - perfil["Z"].min())
        resumen.append({
            "Sección": nombre,
            "Puntos": len(perfil),
            "Cota mínima": round(float(perfil["Z"].min()), 3),
            "Cota máxima": round(float(perfil["Z"].max()), 3),
            "Altura sección (m)": round(altura, 3),
            "Longitud perfil (m)": round(float(perfil["Distancia acumulada"].iloc[-1]), 3)
        })

        figs.append((nombre, fig))
        tablas[nombre] = perfil

    resumen_df = pd.DataFrame(resumen)
    if len(resumen_df):
        resumen_df = resumen_df.sort_values("Altura sección (m)", ascending=False).reset_index(drop=True)

    return figs, tablas, resumen_df

def create_mdt_figure(data, cmap="terrain", mostrar_curvas=True, intervalo=0.2, curvas_etiquetas=True, for_pdf=False):
    x, y, z = data["X"].to_numpy(), data["Y"].to_numpy(), data["Z"].to_numpy()
    triang = mtri.Triangulation(x, y)
    fig, ax = plt.subplots(figsize=(8.3, 7.3) if for_pdf else (10, 10), dpi=140)
    mdt = ax.tripcolor(triang, z, shading="gouraud", cmap=cmap)

    if mostrar_curvas:
        start = math.floor(float(np.nanmin(z)) / intervalo) * intervalo
        end = math.ceil(float(np.nanmax(z)) / intervalo) * intervalo
        levels = np.arange(start, end + intervalo, intervalo)
        if len(levels) > 1:
            cs = ax.tricontour(triang, z, levels=levels, linewidths=0.8)
            if curvas_etiquetas:
                ax.clabel(cs, inline=True, fontsize=7, fmt="%.2f")

    ax.scatter(x, y, s=12)
    ax.set_title("Modelo Digital del Terreno", fontsize=13, fontweight="bold")
    ax.set_xlabel("X / Este")
    ax.set_ylabel("Y / Norte")
    ax.set_aspect("equal", adjustable="box")
    ax.grid(alpha=0.25)
    fig.colorbar(mdt, ax=ax, label="Cota (m)")
    fig.tight_layout()
    return fig


def convertir_a_latlon(data, epsg_origen):
    """
    Convierte coordenadas X/Y a Lat/Lon para mostrarlas sobre mapa satelital.
    """
    out = data.copy()

    if epsg_origen == "EPSG:4326 - Lat/Lon":
        out["lon"] = out["X"].astype(float)
        out["lat"] = out["Y"].astype(float)
        return out

    epsg_code = epsg_origen.split(" - ")[0]
    transformer = Transformer.from_crs(epsg_code, "EPSG:4326", always_xy=True)
    lon, lat = transformer.transform(
        out["X"].astype(float).to_numpy(),
        out["Y"].astype(float).to_numpy()
    )
    out["lon"] = lon
    out["lat"] = lat
    return out


def color_punto_por_codigo(descripcion):
    """
    Color visual para puntos del mapa según código.
    """
    cod = codigo_simple(descripcion)

    if "corona" in cod:
        return "#1f77b4"  # azul
    if "vertedero" in cod:
        return "#d62728"  # rojo
    if "talud" in cod and "arriba" in cod:
        return "#2ca02c"  # verde
    if "talud" in cod and "abajo" in cod:
        return "#ff7f0e"  # naranja
    if "borde" in cod:
        return "#9467bd"  # violeta
    if "mojon" in cod:
        return "#000000"  # negro
    return "#444444"


def crear_mapa_satelital(
    data_latlon,
    mostrar_numeros=True,
    tamano_punto=5,
    zoom_inicial=17,
    tamano_etiqueta=12,
    etiquetas_con_fondo=True,
    colorear_por_codigo=True
):
    """
    Crea mapa satelital interactivo con puntos, etiquetas legibles y popups.
    """
    centro_lat = float(data_latlon["lat"].mean())
    centro_lon = float(data_latlon["lon"].mean())

    mapa = folium.Map(
        location=[centro_lat, centro_lon],
        zoom_start=zoom_inicial,
        max_zoom=23,
        control_scale=True,
        tiles=None
    )

    folium.TileLayer(
        tiles="https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}",
        attr="Esri World Imagery",
        name="Satelital",
        overlay=False,
        control=True,
        max_zoom=23,
        max_native_zoom=19
    ).add_to(mapa)

    folium.TileLayer(
        tiles="OpenStreetMap",
        name="Calles",
        overlay=False,
        control=True,
        max_zoom=23
    ).add_to(mapa)

    grupo_puntos = folium.FeatureGroup(name="Puntos relevados", show=True)
    grupo_etiquetas = folium.FeatureGroup(name="Números de puntos", show=mostrar_numeros)

    for _, row in data_latlon.iterrows():
        numero = str(row["Numero"])
        descripcion = str(row["Descripcion"])
        z = float(row["Z"])
        lat = float(row["lat"])
        lon = float(row["lon"])

        color = color_punto_por_codigo(descripcion) if colorear_por_codigo else "#1f77b4"

        popup_html = f"""
        <b>Punto:</b> {numero}<br>
        <b>Descripción:</b> {descripcion}<br>
        <b>Cota:</b> {z:.3f} m<br>
        <b>Lat:</b> {lat:.7f}<br>
        <b>Lon:</b> {lon:.7f}
        """

        folium.CircleMarker(
            location=[lat, lon],
            radius=tamano_punto,
            popup=folium.Popup(popup_html, max_width=260),
            tooltip=f"Punto {numero} | {descripcion} | Z={z:.3f}",
            color=color,
            fill=True,
            fill_color=color,
            fill_opacity=0.9,
            weight=2
        ).add_to(grupo_puntos)

        if mostrar_numeros:
            if etiquetas_con_fondo:
                html_label = f"""
                <div style="
                    font-size: {tamano_etiqueta}px;
                    font-weight: 800;
                    color: #111111;
                    background-color: rgba(255,255,255,0.88);
                    border: 1px solid #111111;
                    border-radius: 4px;
                    padding: 0px 3px;
                    box-shadow: 0px 1px 3px rgba(0,0,0,0.45);
                    transform: translate(8px,-12px);
                    white-space: nowrap;
                    ">
                    {numero}
                </div>
                """
            else:
                html_label = f"""
                <div style="
                    font-size: {tamano_etiqueta}px;
                    font-weight: 900;
                    color: white;
                    text-shadow:
                        -1px -1px 0 #000,
                         1px -1px 0 #000,
                        -1px  1px 0 #000,
                         1px  1px 0 #000;
                    transform: translate(8px,-12px);
                    white-space: nowrap;
                    ">
                    {numero}
                </div>
                """

            folium.Marker(
                location=[lat, lon],
                icon=folium.DivIcon(html=html_label)
            ).add_to(grupo_etiquetas)

    grupo_puntos.add_to(mapa)
    grupo_etiquetas.add_to(mapa)
    folium.LayerControl().add_to(mapa)
    return mapa


def create_profile_figure(
    perfil,
    title_extra="",
    for_pdf=False,
    y_min_manual=None,
    y_max_manual=None,
    mostrar_marcadores=True,
    sombreado=True,
    mostrar_min=True,
    mostrar_max=True,
    min_dx=15,
    min_dy=-35,
    max_dx=-80,
    max_dy=25
):
    fig, ax = plt.subplots(figsize=(11.69, 5.2) if for_pdf else (15, 6), dpi=140)
    perfil = calcular_distancia_acumulada(perfil)
    x = perfil["Distancia acumulada"].to_numpy()
    y = perfil["Z"].to_numpy()

    ymin_default = math.floor(float(np.nanmin(y))*2)/2
    ymax_default = math.ceil(float(np.nanmax(y))*2)/2
    ymin = y_min_manual if y_min_manual is not None else ymin_default
    ymax = y_max_manual if y_max_manual is not None else ymax_default

    ax.set_facecolor("#FAFAFA")

    if sombreado:
        ax.fill_between(x, y, ymin, alpha=0.14)

    marker = "o" if mostrar_marcadores else None
    ax.plot(x, y, linewidth=2.4, marker=marker, markersize=4.5, label="Perfil relevado")
    ax.set_ylim(ymin, ymax)

    ax.xaxis.set_major_formatter(FuncFormatter(pk_formatter))
    ax.xaxis.set_major_locator(MultipleLocator(50))
    ax.xaxis.set_minor_locator(MultipleLocator(10))
    ax.yaxis.set_major_locator(MultipleLocator(0.5))
    ax.yaxis.set_minor_locator(MultipleLocator(0.1))
    ax.grid(which="major", linewidth=0.8, alpha=0.55)
    ax.grid(which="minor", linewidth=0.35, alpha=0.25)
    ax.set_title(f"Perfil longitudinal {title_extra}\nLongitud: {x[-1]:.2f} m", fontsize=13, fontweight="bold")
    ax.set_xlabel("Progresiva / Distancia acumulada (m)")
    ax.set_ylabel("Cota (m)")

    idx_min = int(np.nanargmin(y))
    idx_max = int(np.nanargmax(y))

    if mostrar_min:
        ax.scatter([x[idx_min]], [y[idx_min]], s=60, zorder=5)
        ax.annotate(
            f"Mín: {y[idx_min]:.3f} m\nPK {format_pk(x[idx_min])}",
            xy=(x[idx_min], y[idx_min]),
            xytext=(min_dx, min_dy),
            textcoords="offset points",
            fontsize=8,
            bbox=dict(boxstyle="round,pad=0.3", fc="white", ec="0.65"),
            arrowprops=dict(arrowstyle="->", lw=0.8)
        )

    if mostrar_max:
        ax.scatter([x[idx_max]], [y[idx_max]], s=60, zorder=5)
        ax.annotate(
            f"Máx: {y[idx_max]:.3f} m\nPK {format_pk(x[idx_max])}",
            xy=(x[idx_max], y[idx_max]),
            xytext=(max_dx, max_dy),
            textcoords="offset points",
            fontsize=8,
            bbox=dict(boxstyle="round,pad=0.3", fc="white", ec="0.65"),
            arrowprops=dict(arrowstyle="->", lw=0.8)
        )

    ax.legend()
    fig.tight_layout()
    return fig, perfil
def plot_talud(H, V, punto_sup, punto_inf, relacion, for_pdf=False, titulo="Relación de talud aguas abajo"):
    fig, ax = plt.subplots(figsize=(7.8, 4.2) if for_pdf else (7.2, 4.3), dpi=140)
    ax.set_facecolor("#FAFAFA")
    ax.plot([0, H], [V, 0], linewidth=2.5, marker="o")
    ax.plot([0, 0], [0, V], linestyle="--", linewidth=1.2)
    ax.plot([0, H], [0, 0], linestyle="--", linewidth=1.2)
    ax.text(0, V, f"  Superior\n  Pto {punto_sup}", va="bottom", fontsize=9)
    ax.text(H, 0, f"  Inferior\n  Pto {punto_inf}", va="top", fontsize=9)
    ax.text(H/2, -0.08*max(V,1), f"H = {H:.3f} m", ha="center", va="top")
    ax.text(-0.05*max(H,1), V/2, f"V = {V:.3f} m", ha="right", va="center", rotation=90)
    ax.set_title(f"{titulo} = 1V : {relacion:.2f}H", fontsize=13, fontweight="bold")
    ax.set_xlabel("Horizontal (m)")
    ax.set_ylabel("Vertical (m)")
    ax.set_aspect("equal", adjustable="box")
    ax.grid(alpha=0.25)
    ax.set_xlim(-0.15*max(H,1), H*1.15)
    ax.set_ylim(-0.20*max(V,1), V*1.25)
    fig.tight_layout()
    return fig

def add_header(ax, title):
    ax.axis("off")
    ax.text(0.03, 0.96, title, fontsize=18, fontweight="bold", transform=ax.transAxes, va="top")
    ax.plot([0.03, 0.97], [0.91, 0.91], transform=ax.transAxes, linewidth=1.2)

def text_lines_page(title, lines):
    fig, ax = plt.subplots(figsize=(8.27, 11.69), dpi=140)
    add_header(ax, title)
    y = 0.86
    for line in lines:
        if y < 0.08:
            break
        ax.text(0.06, y, line, fontsize=10.5, transform=ax.transAxes, va="top")
        y -= 0.04 if line else 0.025
    fig.tight_layout()
    return fig

def table_page(title, df_table, max_rows=32):
    fig, ax = plt.subplots(figsize=(11.69, 8.27), dpi=140)
    ax.axis("off")
    ax.set_title(title, fontsize=16, fontweight="bold", loc="left", pad=18)
    show = df_table.head(max_rows).copy()
    table = ax.table(cellText=show.values, colLabels=show.columns, loc="center", cellLoc="center")
    table.auto_set_font_size(False)
    table.set_fontsize(7.5)
    table.scale(1, 1.25)
    fig.tight_layout()
    return fig

def make_planilla_lines(form, auto):
    return [
        "PLANILLA DE INSPECCIÓN",
        "",
        "1. DATOS GENERALES",
        f"1.1 N° de represa: {form['n_represa']}",
        f"1.2 Fecha inspección: {form['fecha']}",
        f"1.3 Curso embalsado: {form['curso']}",
        f"1.4 Nombre del propietario: {form['propietario']}",
        f"1.5 Padrones represa: {form['padrones']}",
        f"    Sección Judicial: {form['seccion']}",
        f"    Departamento: {form['departamento']}",
        "",
        "2. DATOS REPRESA",
        f"2.1 Ancho mínimo de coronamiento: {auto.get('ancho_min', 'S/D')}",
        f"2.2 Sección de máxima altura:",
        f"    Altura del terraplén: {auto.get('altura_max', 'S/D')}",
        f"    Ancho de coronamiento: {auto.get('ancho_prom', 'S/D')}",
        "",
        "2.3 TALUD AGUAS ARRIBA",
        f"    {form['talud_arriba']} Pendiente calculada: {auto.get('talud_arriba_calc', 'S/D')}",
        "",
        "2.4 TALUD AGUAS ABAJO",
        f"    {form['talud_abajo']} Pendiente calculada: {auto.get('talud', 'S/D')}",
        "",
        f"2.5 Cota del Pelo de agua: {form['pelo_agua']}",
        f"2.6 Cota del Coronamiento: {auto.get('cota_corona', 'S/D')}",
        f"2.7 Escala: {form['escala']}",
        f"    Tipo y ubicación aproximada: {form['escala_ubicacion']}",
        f"2.8 Mojón de referencia: {form['mojon']}",
        f"    Ubicación aproximada: {form['mojon_ubicacion']}",
        f"    Cota: {form['mojon_cota']}",
        f"2.9 Origen utilizado en la nivelación: {form['origen']}",
    ]

def make_planilla_lines_2(form, auto):
    return [
        "2.10 OBRAS DE TOMA",
        f"Ubicación: {form['toma_ubicacion']}",
        f"Tipo y diámetro: {form['toma_tipo']}",
        f"Cota de zampeado aguas abajo: {form['toma_zampeado']}",
        "",
        "2.11 SEGURIDAD DE LA REPRESA",
        f"Situación observada hace temer por la seguridad de la obra: {form['seguridad']}",
        f"Comentarios: {form['seguridad_comentarios']}",
        "",
        "2.12 VERTEDERO",
        f"Franquía: {auto.get('franquia', 'S/D')}",
        f"Cota mínima corona utilizada: {auto.get('cota_min_corona_franquia', 'S/D')}",
        f"Cota mínima vertedero utilizada: {auto.get('cota_min_vertedero_franquia', 'S/D')}",
        f"Ubicación: {form['vertedero_ubicacion']}",
        f"Ancho del vertedero: {auto.get('ancho_vertedero', 'S/D')}",
        f"Cotas del vertedero: {auto.get('cotas_vertedero', 'S/D')}",
        f"Comentarios: {form['vertedero_comentarios']}",
        "",
        "2.13 OBSERVACIONES",
        form["observaciones"],
        "",
        "2.14 Forma de acceso a la represa",
        form["acceso"],
        "",
        f"2.15 Inspeccionada por: {form['inspectores']}",
    ]

def build_pdf(form, auto, data, fig_mdt, fig_profile, anchos_df, talud_info, fig_talud, perfil_table, incluir_talud_abajo=True, talud_arriba_info=None, fig_talud_arriba=None, incluir_talud_arriba=False, fig_vertedero=None, perfil_vertedero_table=None, incluir_vertedero=False, transversales_figs=None, transversales_tables=None, incluir_transversales=False):
    buffer = io.BytesIO()
    with PdfPages(buffer) as pdf:
        pdf.savefig(text_lines_page("Planilla de inspección", make_planilla_lines(form, auto)), bbox_inches="tight")
        plt.close()
        pdf.savefig(text_lines_page("Planilla de inspección", make_planilla_lines_2(form, auto)), bbox_inches="tight")
        plt.close()

        pdf.savefig(fig_mdt, bbox_inches="tight")
        plt.close(fig_mdt)
        pdf.savefig(fig_profile, bbox_inches="tight")
        plt.close(fig_profile)

        if anchos_df is not None and len(anchos_df):
            resumen_anchos = pd.DataFrame({
                "Indicador": ["Anchos calculados", "Ancho mínimo", "Ancho máximo", "Ancho promedio"],
                "Valor": [
                    len(anchos_df),
                    f"{fmt3(anchos_df['Ancho corona (m)'].min())} m",
                    f"{fmt3(anchos_df['Ancho corona (m)'].max())} m",
                    f"{fmt3(anchos_df['Ancho corona (m)'].mean())} m",
                ]
            })
            pdf.savefig(table_page("Resumen de anchos de coronamiento", resumen_anchos), bbox_inches="tight")
            plt.close()
            pdf.savefig(table_page("Tabla de anchos de coronamiento", anchos_df.round(3)), bbox_inches="tight")
            plt.close()

        if talud_info:
            talud_df = pd.DataFrame({
                "Parámetro": ["Punto superior", "Punto inferior", "Distancia horizontal H", "Diferencia vertical V", "Relación"],
                "Valor": [talud_info["p_sup"], talud_info["p_inf"], f"{fmt3(talud_info['H'])} m", f"{fmt3(talud_info['V'])} m", f"1V : {fmt3(talud_info['relacion'])}H"]
            })
            pdf.savefig(table_page("Talud aguas abajo", talud_df), bbox_inches="tight")
            plt.close()
            pdf.savefig(fig_talud, bbox_inches="tight")
            plt.close(fig_talud)

        if perfil_table is not None and len(perfil_table):
            pdf.savefig(table_page("Tabla del perfil longitudinal", perfil_table.round(3)), bbox_inches="tight")
            plt.close()

    buffer.seek(0)
    return buffer


# ================================
# PDF PROFESIONAL - VERSION MEJORADA
# Esta funcion reemplaza el PDF viejo sin tocar la parte visual de la app.
# ================================

def _registrar_verdana():
    posibles = [
        r"C:\Windows\Fonts\verdana.ttf",
        r"C:\Windows\Fonts\Verdana.ttf",
    ]
    for fuente in posibles:
        if os.path.exists(fuente):
            try:
                pdfmetrics.registerFont(TTFont("Verdana", fuente))
                return "Verdana"
            except Exception:
                pass
    return "Helvetica"

PDF_FONT = _registrar_verdana()

def _safe_text(x):
    if x is None:
        return ""
    txt = str(x)
    return txt.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("\n", "<br/>")

def _guardar_figura_pdf(fig, nombre):
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=f"_{nombre}.png")
    fig.savefig(tmp.name, dpi=230, bbox_inches="tight")
    plt.close(fig)
    return tmp.name

def _styles_pdf():
    ss = getSampleStyleSheet()

    ss.add(ParagraphStyle(
        name="TituloPlanilla",
        fontName=PDF_FONT,
        fontSize=13,
        leading=16,
        alignment=1,
        spaceAfter=12,
    ))

    ss.add(ParagraphStyle(
        name="Seccion",
        fontName=PDF_FONT,
        fontSize=12,
        leading=15,
        spaceBefore=8,
        spaceAfter=6,
    ))

    ss.add(ParagraphStyle(
        name="Texto",
        fontName=PDF_FONT,
        fontSize=11,
        leading=14,
        spaceAfter=4,
    ))

    ss.add(ParagraphStyle(
        name="TextoChico",
        fontName=PDF_FONT,
        fontSize=9,
        leading=11,
        spaceAfter=3,
    ))

    ss.add(ParagraphStyle(
        name="Caption",
        fontName=PDF_FONT,
        fontSize=9,
        leading=11,
        alignment=1,
        textColor=colors.HexColor("#444444"),
        spaceBefore=3,
        spaceAfter=6,
    ))

    return ss

def _p(texto, estilo):
    return Paragraph(_safe_text(texto), estilo)

def _pb(texto, estilo):
    return Paragraph(f"<b>{_safe_text(texto)}</b>", estilo)

def _linea(label, valor, ss):
    return Paragraph(f"<b>{_safe_text(label)}:</b> {_safe_text(valor)}", ss["Texto"])

def _tabla_pdf(df, font_size=8, header_color="#D9D9D9"):
    data_tbl = [list(df.columns)] + df.astype(str).values.tolist()
    tabla = Table(data_tbl, repeatRows=1)
    tabla.setStyle(TableStyle([
        ("FONTNAME", (0, 0), (-1, -1), PDF_FONT),
        ("FONTSIZE", (0, 0), (-1, -1), font_size),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(header_color)),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.black),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#8A8A8A")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    return tabla

def build_pdf(form, auto, data, fig_mdt, fig_profile, anchos_df, talud_info, fig_talud, perfil_table, incluir_talud_abajo=True, talud_arriba_info=None, fig_talud_arriba=None, incluir_talud_arriba=False, fig_vertedero=None, perfil_vertedero_table=None, incluir_vertedero=False, transversales_figs=None, transversales_tables=None, incluir_transversales=False):
    """
    Informe PDF profesional:
    - A4 vertical
    - margenes uniformes
    - fuente Verdana si esta disponible
    - secciones estilo planilla
    - graficos en paginas separadas
    """
    buffer = io.BytesIO()

    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        leftMargin=2.1 * cm,
        rightMargin=2.0 * cm,
        topMargin=1.8 * cm,
        bottomMargin=1.8 * cm,
        title="Planilla de Inspeccion de Represa",
    )

    ss = _styles_pdf()
    story = []

    # Imagenes temporales
    mdt_path = _guardar_figura_pdf(fig_mdt, "mdt")
    profile_path = _guardar_figura_pdf(fig_profile, "perfil")
    talud_path = _guardar_figura_pdf(fig_talud, "talud") if fig_talud is not None else None
    talud_arriba_path = _guardar_figura_pdf(fig_talud_arriba, "talud_arriba") if fig_talud_arriba is not None else None
    vertedero_path = _guardar_figura_pdf(fig_vertedero, "perfil_vertedero") if fig_vertedero is not None else None
    transversales_paths = []
    if transversales_figs:
        for nombre_sec, fig_sec in transversales_figs:
            transversales_paths.append((nombre_sec, _guardar_figura_pdf(fig_sec, f"transversal_{nombre_sec}")))

    # -------------------------
    # Pagina 1
    # -------------------------
    story.append(_pb("PLANILLA DE INSPECCIÓN", ss["TituloPlanilla"]))

    story.append(_pb("1. DATOS GENERALES", ss["Seccion"]))
    story.append(_linea("1.1 N° de represa (segun listado Depto. Adm. Aguas)", form.get("n_represa", ""), ss))
    story.append(_linea("1.2 Fecha inspeccion", form.get("fecha", ""), ss))
    story.append(_linea("1.3 Curso embalsado", form.get("curso", ""), ss))
    story.append(_linea("1.4 Nombre del propietario", form.get("propietario", ""), ss))
    story.append(_linea("1.5 Padrones represa", form.get("padrones", ""), ss))
    story.append(_linea("Seccion Judicial", form.get("seccion", ""), ss))
    story.append(_linea("Departamento", form.get("departamento", ""), ss))

    story.append(Spacer(1, 0.15 * cm))
    story.append(_pb("2. DATOS REPRESA", ss["Seccion"]))
    story.append(_linea("2.1 Ancho minimo de coronamiento", auto.get("ancho_min", "S/D"), ss))

    story.append(_p("<b>2.2 Seccion de maxima altura</b>", ss["Texto"]))
    story.append(_p(f": Altura del terraplen: {auto.get('altura_max', 'S/D')}", ss["Texto"]))
    story.append(_p(f": Ancho de coronamiento: {auto.get('ancho_prom', 'S/D')}", ss["Texto"]))

    story.append(_pb("2.3 TALUD AGUAS ARRIBA", ss["Seccion"]))
    story.append(_p("(Describir estado actual; pendiente, enrocado, erosiones)", ss["Texto"]))
    story.append(_p(f": {form.get('talud_arriba', '')} Pendiente calculada = {auto.get('talud_arriba_calc', 'S/D')}", ss["Texto"]))

    story.append(_pb("2.4 TALUD AGUAS ABAJO", ss["Seccion"]))
    story.append(_p("(Describir estado actual; pendiente, filtraciones, empastado, erosiones)", ss["Texto"]))
    story.append(_p(f": {form.get('talud_abajo', '')} Pendiente calculada = {auto.get('talud', 'S/D')}", ss["Texto"]))

    story.append(_linea("2.5 Cota del Pelo de agua", form.get("pelo_agua", ""), ss))
    story.append(_linea("2.6 Cota del Coronamiento", auto.get("cota_corona", "S/D"), ss))
    story.append(_linea("2.7 Escala", form.get("escala", ""), ss))
    story.append(_linea("Tipo y ubicacion aproximada", form.get("escala_ubicacion", ""), ss))
    story.append(_linea("2.8 Mojon de referencia", form.get("mojon", ""), ss))
    story.append(_linea("Ubicacion aproximada", form.get("mojon_ubicacion", ""), ss))
    story.append(_linea("Cota", form.get("mojon_cota", ""), ss))
    story.append(_linea("2.9 Origen utilizado en la nivelacion", form.get("origen", ""), ss))

    story.append(PageBreak())

    # -------------------------
    # Pagina 2
    # -------------------------
    story.append(_pb("2.10 OBRAS DE TOMA", ss["Seccion"]))
    story.append(_linea("Ubicacion 1", form.get("toma_ubicacion", ""), ss))
    story.append(_linea("Tipo y diametro 1", form.get("toma_tipo", ""), ss))
    story.append(_linea("Cota de zampeado aguas abajo 1", form.get("toma_zampeado", ""), ss))

    story.append(_pb("2.11 SEGURIDAD DE LA REPRESA", ss["Seccion"]))
    story.append(_linea("(Indicar si la situacion observada hace temer por la seguridad de la obra)", form.get("seguridad", ""), ss))
    story.append(_p(f": {form.get('seguridad_comentarios', '')}", ss["Texto"]))

    story.append(_pb("2.12 VERTEDERO", ss["Seccion"]))
    story.append(_linea("Franquia (cota minima de corona - cota minima del umbral del vertedero)", auto.get("franquia", "S/D"), ss))
    story.append(_linea("Cota minima de corona utilizada", auto.get("cota_min_corona_franquia", "S/D"), ss))
    story.append(_linea("Cota minima de vertedero utilizada", auto.get("cota_min_vertedero_franquia", "S/D"), ss))
    story.append(_linea("Ubicacion", form.get("vertedero_ubicacion", ""), ss))
    story.append(_linea("Ancho del vertedero", auto.get("ancho_vertedero", "S/D"), ss))
    story.append(_p(f": Cotas del vertedero: {auto.get('cotas_vertedero', 'S/D')}", ss["Texto"]))
    story.append(_p(f": {form.get('vertedero_comentarios', '')}", ss["Texto"]))

    story.append(Spacer(1, 0.2 * cm))
    story.append(_p("<b>Comentarios</b>", ss["Texto"]))
    story.append(_p(
        f": La longitud del dique es de {auto.get('longitud', 'S/D')}, "
        f"con anchos de coronamiento entre {auto.get('ancho_min', 'S/D')} y {auto.get('ancho_max', 'S/D')}.",
        ss["Texto"]
    ))

    story.append(_pb("2.13 OBSERVACIONES:", ss["Seccion"]))
    story.append(_p(f": {form.get('observaciones', '')}", ss["Texto"]))

    story.append(_linea("2.14 Forma de acceso a la represa", form.get("acceso", ""), ss))
    story.append(_linea("2.15 Inspeccionada por", form.get("inspectores", ""), ss))

    story.append(PageBreak())

    # -------------------------
    # Pagina 3 - perfil
    # -------------------------
    story.append(_pb("3. Perfiles Longitudinales de Vertedero y Dique", ss["Seccion"]))
    story.append(Image(profile_path, width=16.2 * cm, height=7.2 * cm))
    story.append(_p("Figura 1. Perfil longitudinal generado a partir de los puntos seleccionados.", ss["Caption"]))

    if perfil_table is not None and len(perfil_table):
        tabla_perfil = perfil_table.copy()
        tabla_perfil = tabla_perfil.replace([np.inf, -np.inf], np.nan).fillna("")
        tabla_perfil = tabla_perfil.head(18)
        story.append(_tabla_pdf(tabla_perfil, font_size=7))
        if len(perfil_table) > 18:
            story.append(_p(f"Nota: se muestran las primeras 18 filas de {len(perfil_table)} puntos del perfil.", ss["TextoChico"]))

    story.append(PageBreak())

    # -------------------------
    # Pagina 4 - MDT
    # -------------------------
    story.append(_pb("4. Modelo Digital de Terreno", ss["Seccion"]))
    story.append(Image(mdt_path, width=16.2 * cm, height=13.2 * cm))
    story.append(_p("Figura 2. Modelo Digital del Terreno generado mediante triangulacion TIN.", ss["Caption"]))

    story.append(PageBreak())

    # -------------------------
    # Pagina 5 - anexos
    # -------------------------
    story.append(_pb("5. Anexos", ss["Seccion"]))
    story.append(_pb("5.1 Anchos de coronamiento", ss["Seccion"]))

    if anchos_df is not None and len(anchos_df):
        resumen = pd.DataFrame({
            "Indicador": ["Anchos calculados", "Ancho minimo", "Ancho maximo", "Ancho promedio"],
            "Valor": [
                len(anchos_df),
                f"{fmt3(anchos_df['Ancho corona (m)'].min())} m",
                f"{fmt3(anchos_df['Ancho corona (m)'].max())} m",
                f"{fmt3(anchos_df['Ancho corona (m)'].mean())} m",
            ]
        })
        story.append(_tabla_pdf(resumen, font_size=9))
        story.append(Spacer(1, 0.35 * cm))
        story.append(_tabla_pdf(anchos_df.round(3), font_size=7))
    else:
        story.append(_p("No se calcularon anchos de coronamiento.", ss["Texto"]))

    story.append(PageBreak())

    # -------------------------
    # Pagina 6 - taludes
    # -------------------------
    story.append(_pb("5.2 Taludes", ss["Seccion"]))

    if talud_arriba_info:
        story.append(_pb("5.2.1 Relación de talud aguas arriba", ss["Seccion"]))
        talud_arriba_df = pd.DataFrame({
            "Parametro": ["Punto superior", "Punto inferior", "Distancia horizontal H", "Diferencia vertical V", "Relacion"],
            "Valor": [
                talud_arriba_info["p_sup"],
                talud_arriba_info["p_inf"],
                f"{fmt3(talud_arriba_info['H'])} m",
                f"{fmt3(talud_arriba_info['V'])} m",
                f"1V : {fmt3(talud_arriba_info['relacion'])}H"
            ]
        })
        story.append(_tabla_pdf(talud_arriba_df, font_size=9))
        if incluir_talud_arriba and talud_arriba_path:
            story.append(Spacer(1, 0.35 * cm))
            story.append(Image(talud_arriba_path, width=14.5 * cm, height=8.0 * cm))
            story.append(_p("Figura. Relación de talud aguas arriba.", ss["Caption"]))
        story.append(Spacer(1, 0.35 * cm))

    if talud_info:
        story.append(_pb("5.2.2 Relación de talud aguas abajo", ss["Seccion"]))
        talud_df = pd.DataFrame({
            "Parametro": ["Punto superior", "Punto inferior", "Distancia horizontal H", "Diferencia vertical V", "Relacion"],
            "Valor": [
                talud_info["p_sup"],
                talud_info["p_inf"],
                f"{fmt3(talud_info['H'])} m",
                f"{fmt3(talud_info['V'])} m",
                f"1V : {fmt3(talud_info['relacion'])}H"
            ]
        })
        story.append(_tabla_pdf(talud_df, font_size=9))
        if incluir_talud_abajo and talud_path:
            story.append(Spacer(1, 0.35 * cm))
            story.append(Image(talud_path, width=14.5 * cm, height=8.0 * cm))
            story.append(_p("Figura. Relación de talud aguas abajo.", ss["Caption"]))
    else:
        story.append(_p("No se calculo talud aguas abajo.", ss["Texto"]))

    doc.build(story)
    buffer.seek(0)
    return buffer


def _guardar_figura_word(fig, nombre):
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=f"_{nombre}.png")
    fig.savefig(tmp.name, dpi=220, bbox_inches="tight")
    plt.close(fig)
    return tmp.name

def _docx_line(doc, label, value=""):
    p = doc.add_paragraph()
    r = p.add_run(f"{label}: ")
    r.bold = True
    r.font.name = "Verdana"
    r.font.size = Pt(11)
    r2 = p.add_run(str(value))
    r2.font.name = "Verdana"
    r2.font.size = Pt(11)

def _docx_heading(doc, text):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = True
    r.font.name = "Verdana"
    r.font.size = Pt(12)

def _docx_table(doc, df, max_rows=None):
    if df is None or len(df) == 0:
        doc.add_paragraph("Sin datos.")
        return
    dfx = df.copy()
    if max_rows is not None:
        dfx = dfx.head(max_rows)
    table = doc.add_table(rows=1, cols=len(dfx.columns))
    table.style = "Table Grid"
    for i, col in enumerate(dfx.columns):
        table.rows[0].cells[i].text = str(col)
    for _, row in dfx.iterrows():
        cells = table.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = "" if pd.isna(val) else fmt3(val)


def fmt3(v):
    try:
        if pd.isna(v):
            return ""
    except Exception:
        pass
    try:
        return f"{float(v):.3f}"
    except Exception:
        return str(v)

def build_word(form, auto, data, fig_mdt, fig_profile, anchos_df, talud_info, fig_talud, perfil_table,
               incluir_talud_abajo=True, talud_arriba_info=None, fig_talud_arriba=None, incluir_talud_arriba=False,
               fig_vertedero=None, perfil_vertedero_table=None, incluir_vertedero=False,
               transversales_figs=None, transversales_tables=None, incluir_transversales=False):
    buffer = io.BytesIO()
    doc = Document()
    doc.styles["Normal"].font.name = "Verdana"
    doc.styles["Normal"].font.size = Pt(11)

    sec = doc.sections[0]
    sec.top_margin = Cm(2.5)
    sec.bottom_margin = Cm(2.5)
    sec.left_margin = Cm(3.0)
    sec.right_margin = Cm(2.5)

    mdt_path = _guardar_figura_word(fig_mdt, "mdt_word")
    perfil_path = _guardar_figura_word(fig_profile, "perfil_word")
    talud_path = _guardar_figura_word(fig_talud, "talud_word") if fig_talud is not None else None
    talud_arriba_path = _guardar_figura_word(fig_talud_arriba, "talud_arriba_word") if fig_talud_arriba is not None else None
    vertedero_path = _guardar_figura_word(fig_vertedero, "perfil_vertedero_word") if fig_vertedero is not None else None

    transversales_paths = []
    if transversales_figs:
        for nombre_sec, fig_sec in transversales_figs:
            transversales_paths.append((nombre_sec, _guardar_figura_word(fig_sec, f"transversal_{nombre_sec}_word")))

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("PLANILLA DE INSPECCIÓN")
    r.bold = True
    r.font.name = "Verdana"
    r.font.size = Pt(13)

    _docx_heading(doc, "1. DATOS GENERALES")
    _docx_line(doc, "1.1 N° de represa", form.get("n_represa", ""))
    _docx_line(doc, "1.2 Fecha inspección", form.get("fecha", ""))
    _docx_line(doc, "1.3 Curso embalsado", form.get("curso", ""))
    _docx_line(doc, "1.4 Nombre del propietario", form.get("propietario", ""))
    _docx_line(doc, "1.5 Padrones represa", form.get("padrones", ""))
    _docx_line(doc, "Sección Judicial", form.get("seccion", ""))
    _docx_line(doc, "Departamento", form.get("departamento", ""))

    _docx_heading(doc, "2. DATOS REPRESA")
    _docx_line(doc, "2.1 Ancho mínimo de coronamiento", auto.get("ancho_min", "S/D"))
    _docx_line(doc, "Altura del terraplén", auto.get("altura_max", "S/D"))
    _docx_line(doc, "Ancho de coronamiento", auto.get("ancho_prom", "S/D"))

    _docx_heading(doc, "2.3 TALUD AGUAS ARRIBA")
    doc.add_paragraph(str(form.get("talud_arriba", "")) + " Pendiente calculada = " + str(auto.get("talud_arriba_calc", "S/D")))

    _docx_heading(doc, "2.4 TALUD AGUAS ABAJO")
    doc.add_paragraph(str(form.get("talud_abajo", "")) + " Pendiente calculada = " + str(auto.get("talud", "S/D")))

    _docx_line(doc, "2.5 Cota del Pelo de agua", form.get("pelo_agua", ""))
    _docx_line(doc, "2.6 Cota del Coronamiento", auto.get("cota_corona", "S/D"))
    _docx_line(doc, "2.7 Escala", form.get("escala", ""))
    _docx_line(doc, "Tipo y ubicación aproximada", form.get("escala_ubicacion", ""))
    _docx_line(doc, "2.8 Mojón de referencia", form.get("mojon", ""))
    _docx_line(doc, "Ubicación aproximada", form.get("mojon_ubicacion", ""))
    _docx_line(doc, "Cota", form.get("mojon_cota", ""))
    _docx_line(doc, "2.9 Origen utilizado en la nivelación", form.get("origen", ""))

    doc.add_page_break()

    _docx_heading(doc, "2.10 OBRAS DE TOMA")
    _docx_line(doc, "Ubicación", form.get("toma_ubicacion", ""))
    _docx_line(doc, "Tipo y diámetro", form.get("toma_tipo", ""))
    _docx_line(doc, "Cota de zampeado aguas abajo", form.get("toma_zampeado", ""))

    _docx_heading(doc, "2.11 SEGURIDAD DE LA REPRESA")
    _docx_line(doc, "Situación observada hace temer por la seguridad de la obra", form.get("seguridad", ""))
    doc.add_paragraph(str(form.get("seguridad_comentarios", "")))

    _docx_heading(doc, "2.12 VERTEDERO")
    _docx_line(doc, "Franquía", auto.get("franquia", "S/D"))
    _docx_line(doc, "Cota mínima de corona utilizada", auto.get("cota_min_corona_franquia", "S/D"))
    _docx_line(doc, "Cota mínima de vertedero utilizada", auto.get("cota_min_vertedero_franquia", "S/D"))
    _docx_line(doc, "Ubicación", form.get("vertedero_ubicacion", ""))
    _docx_line(doc, "Ancho del vertedero", auto.get("ancho_vertedero", "S/D"))
    _docx_line(doc, "Cotas del vertedero", auto.get("cotas_vertedero", "S/D"))
    doc.add_paragraph(str(form.get("vertedero_comentarios", "")))

    _docx_heading(doc, "2.13 OBSERVACIONES")
    doc.add_paragraph(str(form.get("observaciones", "")))
    _docx_line(doc, "2.14 Forma de acceso a la represa", form.get("acceso", ""))
    _docx_line(doc, "2.15 Inspeccionada por", form.get("inspectores", ""))

    doc.add_page_break()

    _docx_heading(doc, "3. Perfiles Longitudinales de Vertedero y Dique")
    doc.add_picture(perfil_path, width=Cm(16.2))
    doc.add_paragraph("Figura 1. Perfil longitudinal generado a partir de los puntos seleccionados.")

    if perfil_table is not None and len(perfil_table):
        tabla_perfil = perfil_table.copy().replace([np.inf, -np.inf], np.nan).fillna("")
        _docx_table(doc, tabla_perfil, max_rows=18)
        if len(perfil_table) > 18:
            doc.add_paragraph(f"Nota: se muestran las primeras 18 filas de {len(perfil_table)} puntos del perfil.")

    if incluir_vertedero and vertedero_path:
        doc.add_page_break()
        _docx_heading(doc, "3.1 Perfil longitudinal del vertedero")
        doc.add_picture(vertedero_path, width=Cm(16.2))
        if perfil_vertedero_table is not None and len(perfil_vertedero_table):
            _docx_table(doc, perfil_vertedero_table.copy().replace([np.inf, -np.inf], np.nan).fillna(""), max_rows=18)

    if incluir_transversales and transversales_paths:
        doc.add_page_break()
        _docx_heading(doc, "3.2 Perfiles transversales")
        for nombre_sec, path_sec in transversales_paths:
            _docx_heading(doc, str(nombre_sec))
            doc.add_picture(path_sec, width=Cm(16.2))
            if transversales_tables and nombre_sec in transversales_tables:
                tabla_sec = transversales_tables[nombre_sec].copy()
                cols_sec = [c for c in ["Numero", "Descripcion", "Distancia acumulada", "Z"] if c in tabla_sec.columns]
                if cols_sec:
                    _docx_table(doc, tabla_sec[cols_sec].rename(columns={"Z": "Cota"}).round(3), max_rows=12)

    doc.add_page_break()

    _docx_heading(doc, "4. Modelo Digital de Terreno")
    doc.add_picture(mdt_path, width=Cm(16.2))
    doc.add_paragraph("Figura 2. Modelo Digital del Terreno generado mediante triangulación TIN.")

    doc.add_page_break()

    _docx_heading(doc, "5. Anexos")
    _docx_heading(doc, "5.1 Anchos de coronamiento")

    if anchos_df is not None and len(anchos_df):
        resumen = pd.DataFrame({
            "Indicador": ["Anchos calculados", "Ancho mínimo", "Ancho máximo", "Ancho promedio"],
            "Valor": [
                len(anchos_df),
                f"{fmt3(anchos_df['Ancho corona (m)'].min())} m",
                f"{fmt3(anchos_df['Ancho corona (m)'].max())} m",
                f"{fmt3(anchos_df['Ancho corona (m)'].mean())} m",
            ]
        })
        _docx_table(doc, resumen)
        doc.add_paragraph("")
        _docx_table(doc, anchos_df.round(3))

    _docx_heading(doc, "5.2 Taludes")

    if talud_arriba_info:
        _docx_heading(doc, "5.2.1 Relación de talud aguas arriba")
        talud_arriba_df = pd.DataFrame({
            "Parametro": ["Punto superior", "Punto inferior", "Distancia horizontal H", "Diferencia vertical V", "Relacion"],
            "Valor": [
                talud_arriba_info["p_sup"],
                talud_arriba_info["p_inf"],
                f"{fmt3(talud_arriba_info['H'])} m",
                f"{fmt3(talud_arriba_info['V'])} m",
                f"1V : {fmt3(talud_arriba_info['relacion'])}H"
            ]
        })
        _docx_table(doc, talud_arriba_df)
        if incluir_talud_arriba and talud_arriba_path:
            doc.add_picture(talud_arriba_path, width=Cm(14.5))

    if talud_info:
        _docx_heading(doc, "5.2.2 Relación de talud aguas abajo")
        talud_df = pd.DataFrame({
            "Parametro": ["Punto superior", "Punto inferior", "Distancia horizontal H", "Diferencia vertical V", "Relacion"],
            "Valor": [
                talud_info["p_sup"],
                talud_info["p_inf"],
                f"{fmt3(talud_info['H'])} m",
                f"{fmt3(talud_info['V'])} m",
                f"1V : {fmt3(talud_info['relacion'])}H"
            ]
        })
        _docx_table(doc, talud_df)
        if incluir_talud_abajo and talud_path:
            doc.add_picture(talud_path, width=Cm(14.5))

    doc.save(buffer)
    buffer.seek(0)
    return buffer


if uploaded:
    df = read_file(uploaded)
    st.subheader("Vista previa")
    st.dataframe(df.head(30), use_container_width=True)

    cols = list(df.columns)
    default_num = cols.index("Numero") if "Numero" in cols else 0
    default_x = cols.index("X") if "X" in cols else min(1, len(cols)-1)
    default_y = cols.index("Y") if "Y" in cols else min(2, len(cols)-1)
    default_z = cols.index("Z") if "Z" in cols else min(3, len(cols)-1)
    if "Descripción" in cols:
        default_desc = cols.index("Descripción")
    elif "Descripcion" in cols:
        default_desc = cols.index("Descripcion")
    else:
        default_desc = min(4, len(cols)-1)

    st.subheader("Seleccionar columnas")
    c1, c2, c3, c4, c5 = st.columns(5)
    num_col = c1.selectbox("Numero / ID", cols, index=default_num)
    x_col = c2.selectbox("X / Este", cols, index=default_x)
    y_col = c3.selectbox("Y / Norte", cols, index=default_y)
    z_col = c4.selectbox("Z / Cota", cols, index=default_z)
    desc_col = c5.selectbox("Descripción", cols, index=default_desc)

    data = df[[num_col, x_col, y_col, z_col, desc_col]].copy()
    data.columns = ["Numero", "X", "Y", "Z", "Descripcion"]
    data["X"] = pd.to_numeric(data["X"], errors="coerce")
    data["Y"] = pd.to_numeric(data["Y"], errors="coerce")
    data["Z"] = pd.to_numeric(data["Z"], errors="coerce")
    data = data.dropna(subset=["X", "Y", "Z"]).reset_index(drop=True)
    data["Descripcion_norm"] = data["Descripcion"].apply(norm_text)

    if len(data) < 3:
        st.error("Para generar MDT necesitás al menos 3 puntos.")
        st.stop()

    descripciones = sorted(data["Descripcion_norm"].dropna().unique().tolist())

    st.subheader("Resumen general")
    a, b, c, d = st.columns(4)
    a.metric("Puntos", len(data))
    b.metric("Cota mínima", f"{data['Z'].min():.3f} m")
    c.metric("Cota máxima", f"{data['Z'].max():.3f} m")
    d.metric("Desnivel", f"{data['Z'].max() - data['Z'].min():.3f} m")

    # ==========================================================
    # 1. MAPA SATELITAL
    # ==========================================================
    st.divider()
    st.header("1. Mapa satelital con ubicación de puntos")
    st.write("Mapa interactivo con imagen satelital, puntos relevados y número de cada punto.")

    map_col1, map_col2, map_col3 = st.columns(3)
    sistema_coord = map_col1.selectbox(
        "Sistema de coordenadas de los puntos",
        [
            "EPSG:32721 - UTM 21S",
            "EPSG:32722 - UTM 22S",
            "EPSG:4326 - Lat/Lon"
        ],
        index=0
    )
    mostrar_numeros_mapa = map_col2.checkbox("Mostrar número de cada punto", value=True)
    tamano_punto_mapa = map_col3.slider("Tamaño de puntos en mapa", min_value=2, max_value=12, value=5, step=1)

    map_col4, map_col5, map_col6 = st.columns(3)
    zoom_mapa = map_col4.slider("Zoom inicial del mapa", min_value=12, max_value=23, value=19, step=1)
    tamano_etiqueta_mapa = map_col5.slider("Tamaño de números", min_value=6, max_value=22, value=10, step=1)
    etiquetas_con_fondo = map_col6.checkbox("Etiqueta con fondo blanco", value=True)

    colorear_puntos_mapa = st.checkbox("Colorear puntos según código", value=True)

    filtrar_descripciones_mapa = st.multiselect(
        "Filtrar descripciones en mapa",
        descripciones,
        default=descripciones
    )

    data_mapa_base = data[data["Descripcion_norm"].isin(filtrar_descripciones_mapa)].copy()

    if len(data_mapa_base) == 0:
        st.warning("No hay puntos para mostrar en el mapa con el filtro seleccionado.")
    else:
        try:
            data_latlon = convertir_a_latlon(data_mapa_base, sistema_coord)

            if data_latlon["lat"].between(-90, 90).all() and data_latlon["lon"].between(-180, 180).all():
                mapa_satelital = crear_mapa_satelital(
                    data_latlon,
                    mostrar_numeros=mostrar_numeros_mapa,
                    tamano_punto=tamano_punto_mapa,
                    zoom_inicial=zoom_mapa,
                    tamano_etiqueta=tamano_etiqueta_mapa,
                    etiquetas_con_fondo=etiquetas_con_fondo,
                    colorear_por_codigo=colorear_puntos_mapa
                )

                st_folium(mapa_satelital, width=1200, height=650)

                html_mapa = mapa_satelital.get_root().render()
                st.download_button(
                    "Descargar mapa satelital HTML",
                    data=html_mapa,
                    file_name="Mapa_Satelital_Puntos.html",
                    mime="text/html"
                )

                st.caption("Si los puntos aparecen lejos de la zona real, probá cambiar entre UTM 21S y UTM 22S.")
            else:
                st.error("Las coordenadas convertidas no parecen válidas. Revisá el sistema de coordenadas seleccionado.")
        except Exception as e:
            st.error("No se pudo generar el mapa satelital. Revisá el sistema de coordenadas seleccionado.")
            st.exception(e)

    # ==========================================================
    # 2. CÁLCULOS AUTOMÁTICOS
    # ==========================================================
    st.divider()
    st.header("2. Cálculos automáticos")

    st.info("Nota: el ancho del vertedero se calcula automáticamente entre el primer y último punto con código Vertedero. La franquía se calcula con la cota mínima de toda la corona y la cota mínima de Vertedero.")

    fc1, fc2, fc3 = st.columns(3)
    corona_sel = fc1.selectbox("Descripción de corona", descripciones, index=descripciones.index("corona") if "corona" in descripciones else 0)
    vertedero_sel = fc2.selectbox("Descripción de vertedero", descripciones, index=descripciones.index("vertedero") if "vertedero" in descripciones else (1 if len(descripciones)>1 else 0))
    base_sel = fc3.selectbox("Descripción de base/borde para anchos", descripciones, index=descripciones.index("base") if "base" in descripciones else 0)

    corona = data[data["Descripcion_norm"] == corona_sel].copy()
    vertedero = data[data["Descripcion_norm"] == vertedero_sel].copy()
    base_points = data[data["Descripcion_norm"] == base_sel].copy()
    anchos_df = calcular_anchos_pares(base_points) if len(base_points) >= 2 else pd.DataFrame()

    auto = {}
    if len(corona):
        auto["cota_corona"] = f"Entre {corona['Z'].min():.3f} m y {corona['Z'].max():.3f} m"
        corona_prof = calcular_distancia_acumulada(corona.sort_index())
        auto["longitud"] = f"{corona_prof['Distancia acumulada'].iloc[-1]:.2f} m"
    else:
        auto["cota_corona"] = "S/D"
        auto["longitud"] = "S/D"

    vertedero_auto_info, vertedero_auto_df = calcular_vertedero_automatico(data)
    franquia_auto_info, franquia_auto_df = calcular_franquia_automatica_sm(data)

    if vertedero_auto_info is not None:
        auto["ancho_vertedero"] = f"{vertedero_auto_info['ancho']:.3f} m"
        auto["cotas_vertedero"] = f"Entre {vertedero_auto_info['cota_min']:.3f} m y {vertedero_auto_info['cota_max']:.3f} m"
    else:
        auto["ancho_vertedero"] = "S/D"
        auto["cotas_vertedero"] = "S/D"

    if franquia_auto_info is not None:
        auto["franquia"] = f"{franquia_auto_info['franquia']:.3f} m"
        auto["cota_min_corona_franquia"] = f"{franquia_auto_info['cota_min_corona']:.3f} m"
        auto["cota_min_vertedero_franquia"] = f"{franquia_auto_info['cota_min_vertedero']:.3f} m"
    else:
        auto["franquia"] = "S/D"
        auto["cota_min_corona_franquia"] = "S/D"
        auto["cota_min_vertedero_franquia"] = "S/D"

    if len(anchos_df):
        auto["ancho_min"] = f"{fmt3(anchos_df['Ancho corona (m)'].min())} m"
        auto["ancho_prom"] = f"{fmt3(anchos_df['Ancho corona (m)'].mean())} m"
        auto["ancho_max"] = f"{fmt3(anchos_df['Ancho corona (m)'].max())} m"
    else:
        auto["ancho_min"] = auto["ancho_prom"] = auto["ancho_max"] = "S/D"

    auto["altura_max"] = f"{data['Z'].max() - data['Z'].min():.3f} m"

    r1, r2, r3, r4 = st.columns(4)
    r1.metric("Longitud corona", auto["longitud"])
    r2.metric("Franquía", auto["franquia"])
    r3.metric("Ancho mínimo", auto["ancho_min"])
    r4.metric("Altura / desnivel máx.", auto["altura_max"])

    if len(anchos_df):
        st.subheader("Anchos de coronamiento")
        aa1, aa2, aa3 = st.columns(3)
        aa1.metric("Ancho mínimo", auto["ancho_min"])
        aa2.metric("Ancho máximo", auto["ancho_max"])
        aa3.metric("Ancho promedio", auto["ancho_prom"])
        st.dataframe(anchos_df.round(3), use_container_width=True)

    st.subheader("Vertedero y franquía")
    if vertedero_auto_info is not None:
        vv1, vv2, vv3 = st.columns(3)
        vv1.metric("Ancho vertedero", auto["ancho_vertedero"])
        vv2.metric("Cota mínima vertedero", f"{vertedero_auto_info['cota_min']:.3f} m")
        vv3.metric("Cota máxima vertedero", f"{vertedero_auto_info['cota_max']:.3f} m")
        st.dataframe(vertedero_auto_df, use_container_width=True)
    else:
        st.warning("No se encontraron puntos con código Vertedero para calcular ancho y cotas.")

    if franquia_auto_info is not None:
        ff1, ff2, ff3 = st.columns(3)
        ff1.metric("Cota mínima corona", auto["cota_min_corona_franquia"])
        ff2.metric("Cota mínima vertedero", auto["cota_min_vertedero_franquia"])
        ff3.metric("Franquía", auto["franquia"])
        st.dataframe(franquia_auto_df, use_container_width=True)
    else:
        st.warning("No se pudo calcular la franquía automática. Revisá que existan puntos `corona` y `Vertedero`.")

    # Taludes automáticos SM
    st.subheader("Relación / Pendiente de Taludes")
    st.write(
        "La app calcula la relación de los taludes usando los códigos: "
        "`Borde SM-arriba` con `Talud aguas arriba SM`, y "
        "`Borde SM-abajo` con `Talud agua abajo SM`."
    )

    talud_arriba_auto_info, tabla_talud_arriba_auto = calcular_talud_automatico_sm(data, "arriba")
    talud_abajo_auto_info, tabla_talud_abajo_auto = calcular_talud_automatico_sm(data, "abajo")
    usar_taludes_sm_pdf = True

    tablas_sm = []
    if talud_arriba_auto_info is not None:
        tablas_sm.append(tabla_talud_arriba_auto)
    if talud_abajo_auto_info is not None:
        tablas_sm.append(tabla_talud_abajo_auto)

    talud_arriba_info = None
    fig_talud_arriba = None
    talud_info = None
    fig_talud = None

    if len(tablas_sm) > 0:
        tabla_taludes_sm = pd.concat(tablas_sm, ignore_index=True)
        st.dataframe(tabla_taludes_sm, use_container_width=True)

        if talud_arriba_auto_info is not None:
            st.success(f"Relación de talud aguas arriba: 1V : {talud_arriba_auto_info['relacion']:.2f}H")
            fig_talud_arriba = plot_talud(
                talud_arriba_auto_info["H"],
                talud_arriba_auto_info["V"],
                talud_arriba_auto_info["p_sup"],
                talud_arriba_auto_info["p_inf"],
                talud_arriba_auto_info["relacion"],
                titulo="Relación de talud aguas arriba"
            )
            talud_arriba_info = talud_arriba_auto_info
            auto["talud_arriba_calc"] = f"1V : {talud_arriba_auto_info['relacion']:.2f}H"

        if talud_abajo_auto_info is not None:
            st.success(f"Relación de talud aguas abajo: 1V : {talud_abajo_auto_info['relacion']:.2f}H")
            fig_talud = plot_talud(
                talud_abajo_auto_info["H"],
                talud_abajo_auto_info["V"],
                talud_abajo_auto_info["p_sup"],
                talud_abajo_auto_info["p_inf"],
                talud_abajo_auto_info["relacion"],
                titulo="Relación de talud aguas abajo"
            )
            talud_info = talud_abajo_auto_info
            auto["talud"] = f"1V : {talud_abajo_auto_info['relacion']:.2f}H"

        st.info("Estos valores serán usados en el PDF/Word.")
    else:
        auto["talud_arriba_calc"] = "S/D"
        auto["talud"] = "S/D"
        st.warning("No se encontraron códigos SM suficientes para calcular taludes automáticos.")

    # Altura máxima automática SM
    st.subheader("Altura máxima")
    st.write("La app calcula la altura máxima usando `corona SM` y `Talud aguas abajo SM`.")

    altura_sm_info, altura_sm_df = calcular_altura_maxima_sm(data)

    if altura_sm_info is not None:
        auto["altura_max"] = f"{altura_sm_info['altura']:.3f} m"
        ah1, ah2, ah3 = st.columns(3)
        ah1.metric("Altura máxima SM", f"{altura_sm_info['altura']:.3f} m")
        ah2.metric("Distancia horizontal", f"{altura_sm_info['H']:.3f} m")
        ah3.metric("Puntos usados", f"{altura_sm_info['p_sup']} - {altura_sm_info['p_inf']}")
        st.dataframe(altura_sm_df, use_container_width=True)
    else:
        st.warning("No se encontraron códigos suficientes para calcular la altura máxima SM. Revisá que existan `corona SM` y `Talud aguas abajo SM`.")

    # ==========================================================
    # 3. GRÁFICOS, MDT Y PERFILES
    # ==========================================================
    st.divider()
    st.header("3. Gráficos, MDT y perfiles")

    st.subheader("MDT")
    m1, m2, m3, m4 = st.columns(4)
    cmap = m1.selectbox("Rampa de colores", ["terrain", "viridis", "plasma", "turbo", "jet", "gist_earth"])
    mostrar_curvas = m2.checkbox("Mostrar curvas", True)
    intervalo = m3.number_input("Intervalo curvas (m)", value=0.20, step=0.05, min_value=0.01)
    curvas_etiquetas = m4.checkbox("Etiquetar curvas", True)
    fig_mdt = create_mdt_figure(data, cmap, mostrar_curvas, intervalo, curvas_etiquetas)
    st.pyplot(fig_mdt)

    if fig_talud_arriba is not None:
        st.subheader("Relación de talud aguas arriba")
        st.pyplot(fig_talud_arriba)

    if fig_talud is not None:
        st.subheader("Relación de talud aguas abajo")
        st.pyplot(fig_talud)


    st.subheader("Perfiles transversales - Sección de máxima altura")

    st.write(
        "Seleccioná manualmente los puntos que pertenecen a cada sección transversal. "
        "Cada sección se grafica por separado."
    )

    opciones_todos_puntos = preparar_opciones_puntos(data)

    cant_secciones = st.number_input(
        "Cantidad de perfiles transversales a generar",
        min_value=1,
        max_value=10,
        value=1,
        step=1
    )

    mostrar_num_pt_transv = st.checkbox("Mostrar número de puntos en perfiles transversales", value=True)

    secciones_manuales = {}
    for nsec in range(1, int(cant_secciones) + 1):
        with st.expander(f"Sección transversal {nsec}", expanded=(nsec == 1)):
            nombre_sec = st.text_input(
                f"Nombre de la sección {nsec}",
                value=f"Sección {nsec}",
                key=f"nombre_sec_transv_{nsec}"
            )

            st.caption("Importante: seleccioná los puntos en el orden real del perfil transversal, por ejemplo 83 → 84 → 85 → 86 → 87.")
            puntos_sel = st.multiselect(
                f"Seleccionar puntos de la {nombre_sec}",
                opciones_todos_puntos,
                key=f"puntos_transv_{nsec}"
            )

            puntos_df = seleccionar_puntos_por_opciones(data, puntos_sel)
            if len(puntos_df):
                st.dataframe(puntos_df[["Numero", "Descripcion", "X", "Y", "Z"]], use_container_width=True)

            secciones_manuales[nombre_sec] = puntos_df

    transversales_figs, transversales_tables, resumen_transv_df = crear_figuras_transversales_manuales(
        secciones_manuales,
        marcar_puntos=mostrar_num_pt_transv
    )

    if len(resumen_transv_df):
        st.subheader("Resumen de perfiles transversales")
        st.dataframe(resumen_transv_df, use_container_width=True)
        seccion_max = resumen_transv_df.iloc[0]["Sección"]
        st.success(f"Sección de máxima altura: {seccion_max}")

        for nombre_sec, fig_sec in transversales_figs:
            st.subheader(str(nombre_sec))
            st.pyplot(fig_sec)
            if nombre_sec in transversales_tables:
                tabla_sec = transversales_tables[nombre_sec]
                cols_sec = [c for c in ["Numero", "Descripcion", "Distancia acumulada", "Z"] if c in tabla_sec.columns]
                if cols_sec:
                    st.dataframe(tabla_sec[cols_sec].rename(columns={"Z": "Cota"}).round(3), use_container_width=True)
    else:
        st.info("Seleccioná al menos 2 puntos en una sección transversal para generar gráficos.")

    st.subheader("Perfil longitudinal del vertedero")

    st.write(
        "Este perfil se genera separado del perfil del dique/corona. "
        "Es útil cuando el vertedero no está pegado al dique."
    )

    incluir_perfil_vertedero_informe = st.checkbox(
        "Incluir perfil del vertedero en el informe PDF/Word",
        value=True
    )

    opciones_puntos_app = preparar_opciones_puntos(data)
    opciones_vertedero_default = [
        op for op in opciones_puntos_app
        if "vertedero" in codigo_simple(op)
    ]

    st.caption("El perfil del vertedero también respeta el orden de selección de puntos.")
    puntos_vertedero_sel = st.multiselect(
        "Seleccionar puntos para el perfil del vertedero",
        opciones_puntos_app,
        default=opciones_vertedero_default,
        key="puntos_perfil_vertedero"
    )

    perfil_vertedero_df = seleccionar_puntos_por_opciones(data, puntos_vertedero_sel)
    fig_vertedero = None
    perfil_vertedero_table = None

    if len(perfil_vertedero_df) >= 2:
        fig_vertedero, perfil_vertedero_proc = crear_perfil_por_puntos(
            perfil_vertedero_df,
            titulo="Perfil longitudinal del vertedero",
            marcar_puntos=True
        )
        perfil_vertedero_table = perfil_vertedero_proc[
            ["Numero", "Descripcion", "Progresiva", "Distancia acumulada", "Z"]
        ].rename(columns={"Z": "Cota"})

        st.pyplot(fig_vertedero)
        st.dataframe(perfil_vertedero_table.round(3), use_container_width=True)
    else:
        st.info("Seleccioná al menos 2 puntos para generar el perfil del vertedero.")


    st.subheader("Perfil longitudinal")
    perfil_sel = st.multiselect("Descripción/es para perfil", descripciones, default=[corona_sel])
    perfil = data[data["Descripcion_norm"].isin(perfil_sel)].copy().sort_index().reset_index(drop=True)
    fig_profile = None
    perfil_table = None

    if len(perfil) >= 2:
        perfil_temp = calcular_distancia_acumulada(perfil)

        mp1, mp2, mp3, mp4 = st.columns(4)
        mp1.metric("Puntos perfil", len(perfil))
        mp2.metric("Longitud perfil", f"{perfil_temp['Distancia acumulada'].iloc[-1]:.2f} m")
        mp3.metric("Cota mínima", f"{perfil['Z'].min():.3f} m")
        mp4.metric("Cota máxima", f"{perfil['Z'].max():.3f} m")

        st.subheader("Opciones de escala y visualización del perfil")

        y_min_default = math.floor(float(perfil["Z"].min()) * 2) / 2
        y_max_default = math.ceil(float(perfil["Z"].max()) * 2) / 2

        ep1, ep2, ep3, ep4 = st.columns(4)
        y_min_perfil = ep1.number_input("Cota mínima del gráfico", value=float(y_min_default), step=0.1)
        y_max_perfil = ep2.number_input("Cota máxima del gráfico", value=float(y_max_default), step=0.1)
        mostrar_marcadores = ep3.checkbox("Mostrar marcadores", value=True)
        sombreado_perfil = ep4.checkbox("Sombreado bajo perfil", value=True)

        st.subheader("Carteles de mínima y máxima")
        cp1, cp2 = st.columns(2)
        mostrar_min = cp1.checkbox("Mostrar cartel mínimo", value=True)
        mostrar_max = cp2.checkbox("Mostrar cartel máximo", value=True)
        st.caption("X positivo mueve el cartel a la derecha. Y positivo lo mueve hacia arriba.")

        cmin1, cmin2, cmax1, cmax2 = st.columns(4)
        min_dx = cmin1.slider("Mínimo mover X", -180, 180, 15, 5)
        min_dy = cmin2.slider("Mínimo mover Y", -120, 120, -35, 5)
        max_dx = cmax1.slider("Máximo mover X", -180, 180, -80, 5)
        max_dy = cmax2.slider("Máximo mover Y", -120, 120, 25, 5)

        fig_profile, perfil_proc = create_profile_figure(
            perfil,
            ", ".join(perfil_sel),
            y_min_manual=y_min_perfil,
            y_max_manual=y_max_perfil,
            mostrar_marcadores=mostrar_marcadores,
            sombreado=sombreado_perfil,
            mostrar_min=mostrar_min,
            mostrar_max=mostrar_max,
            min_dx=min_dx,
            min_dy=min_dy,
            max_dx=max_dx,
            max_dy=max_dy
        )

        perfil_table = perfil_proc[["Numero", "Descripcion", "Progresiva", "Distancia acumulada", "Z"]].rename(columns={"Z": "Cota"})
        st.pyplot(fig_profile)
        st.dataframe(perfil_table.round(3), use_container_width=True)
    else:
        st.info("Seleccioná al menos 2 puntos para el perfil.")

    # ==========================================================
    # 4. FORMULARIO
    # ==========================================================
    st.divider()
    st.header("4. Formulario de inspección")
    st.write("Completá esta sección al final, después de revisar el mapa, cálculos y gráficos.")

    with st.expander("1. Datos generales", expanded=True):
        g1, g2 = st.columns(2)
        n_represa = g1.text_input("1.1 N° de represa", "")
        fecha = g2.date_input("1.2 Fecha inspección")
        curso = st.text_input("1.3 Curso embalsado", "")
        propietario = st.text_input("1.4 Nombre del propietario", "")
        p1, p2, p3 = st.columns(3)
        padrones = p1.text_input("1.5 Padrones represa", "")
        seccion = p2.text_input("Sección Judicial", "")
        departamento = p3.text_input("Departamento", "")

    with st.expander("2. Datos descriptivos de represa", expanded=True):
        talud_arriba = st.text_area("2.3 Talud aguas arriba", "Describir estado actual: pendiente, enrocado, erosiones.")
        talud_abajo_txt = st.text_area("2.4 Talud aguas abajo", "Describir estado actual: pendiente, filtraciones, empastado, erosiones.")
        pelo_agua = st.text_input("2.5 Cota del pelo de agua", "")
        escala = st.selectbox("2.7 Escala", ["NO", "SI"])
        escala_ubicacion = st.text_input("Tipo y ubicación aproximada de escala", "")
        mojon = st.selectbox("2.8 Mojón de referencia", ["SI", "NO"])
        mojon_ubicacion = st.text_input("Ubicación aproximada del mojón", "")
        mojon_cota = st.text_input("Cota del mojón", "")
        origen = st.text_input("2.9 Origen utilizado en la nivelación", "Mojón")

    with st.expander("2.10 a 2.15 Obras, seguridad y observaciones", expanded=True):
        toma_ubicacion = st.text_input("2.10 Ubicación obra de toma", "")
        toma_tipo = st.text_input("Tipo y diámetro", "")
        toma_zampeado = st.text_input("Cota de zampeado aguas abajo", "")
        seguridad = st.selectbox("2.11 Seguridad de la represa", ["NO", "SI", "ATENCIÓN"])
        seguridad_comentarios = st.text_area("Comentarios seguridad", "")
        vertedero_ubicacion = st.text_input("2.12 Ubicación vertedero", "")
        vertedero_ancho_manual = st.text_input("Ancho del vertedero (manual - ya no se usa si hay puntos Vertedero)", "")
        vertedero_cota_min_manual = st.text_input("Cota mínima vertedero manual - opcional/no usada en automático", "")
        vertedero_cota_max_manual = st.text_input("Cota máxima vertedero manual - opcional/no usada en automático", "")
        vertedero_comentarios = st.text_area("Comentarios vertedero", "")
        observaciones = st.text_area("2.13 Observaciones", "")
        acceso = st.text_area("2.14 Forma de acceso a la represa", "")
        inspectores = st.text_input("2.15 Inspeccionada por", "")

    form = {
        "n_represa": n_represa, "fecha": fecha.strftime("%d/%m/%Y"), "curso": curso, "propietario": propietario,
        "padrones": padrones, "seccion": seccion, "departamento": departamento,
        "talud_arriba": talud_arriba, "talud_abajo": talud_abajo_txt, "pelo_agua": pelo_agua,
        "escala": escala, "escala_ubicacion": escala_ubicacion, "mojon": mojon, "mojon_ubicacion": mojon_ubicacion,
        "mojon_cota": mojon_cota, "origen": origen, "toma_ubicacion": toma_ubicacion, "toma_tipo": toma_tipo,
        "toma_zampeado": toma_zampeado, "seguridad": seguridad, "seguridad_comentarios": seguridad_comentarios,
        "vertedero_ubicacion": vertedero_ubicacion,
        "vertedero_ancho_manual": vertedero_ancho_manual,
        "vertedero_cota_min_manual": vertedero_cota_min_manual,
        "vertedero_cota_max_manual": vertedero_cota_max_manual,
        "vertedero_comentarios": vertedero_comentarios,
        "observaciones": observaciones, "acceso": acceso, "inspectores": inspectores
    }

    # ==========================================================
    # 5. DESCARGAS
    # ==========================================================
    st.divider()
    st.header("5. Generar informe PDF / Word")
    op_pdf1, op_pdf2 = st.columns(2)
    incluir_grafico_talud_arriba = op_pdf1.checkbox("Incluir relación de Talud Aguas Arriba en el PDF", value=True)
    incluir_grafico_talud_abajo = op_pdf2.checkbox("Incluir relación de Talud Aguas Abajo en el PDF", value=True)

    op_pdf3, op_pdf4 = st.columns(2)
    incluir_transversales_informe = op_pdf3.checkbox("Incluir perfiles transversales en el PDF/Word", value=True)
    incluir_vertedero_informe = op_pdf4.checkbox(
        "Incluir perfil del vertedero en el PDF/Word",
        value=incluir_perfil_vertedero_informe if "incluir_perfil_vertedero_informe" in locals() else True
    )

    if st.button("📄 Generar informe PDF / Word"):
        if fig_profile is None:
            st.error("Primero generá un perfil válido.")
        elif talud_info is None:
            st.error("No se pudo calcular el talud aguas abajo automático SM.")
        else:
            pdf_buffer = build_pdf(
                form, auto, data,
                create_mdt_figure(data, cmap, mostrar_curvas, intervalo, curvas_etiquetas, for_pdf=True),
                create_profile_figure(
                    perfil,
                    ", ".join(perfil_sel),
                    for_pdf=True,
                    y_min_manual=y_min_perfil,
                    y_max_manual=y_max_perfil,
                    mostrar_marcadores=mostrar_marcadores,
                    sombreado=sombreado_perfil,
                    mostrar_min=mostrar_min,
                    mostrar_max=mostrar_max,
                    min_dx=min_dx,
                    min_dy=min_dy,
                    max_dx=max_dx,
                    max_dy=max_dy
                )[0],
                anchos_df,
                talud_info,
                plot_talud(talud_info["H"], talud_info["V"], talud_info["p_sup"], talud_info["p_inf"], talud_info["relacion"], for_pdf=True, titulo="Relación de talud aguas abajo"),
                perfil_table,
                incluir_talud_abajo=incluir_grafico_talud_abajo,
                talud_arriba_info=talud_arriba_info if "talud_arriba_info" in locals() else None,
                fig_talud_arriba=plot_talud(talud_arriba_info["H"], talud_arriba_info["V"], talud_arriba_info["p_sup"], talud_arriba_info["p_inf"], talud_arriba_info["relacion"], for_pdf=True, titulo="Relación de talud aguas arriba") if "talud_arriba_info" in locals() and talud_arriba_info else None,
                incluir_talud_arriba=incluir_grafico_talud_arriba,
                fig_vertedero=crear_perfil_por_puntos(perfil_vertedero_df, titulo="Perfil longitudinal del vertedero", marcar_puntos=True)[0] if "perfil_vertedero_df" in locals() and len(perfil_vertedero_df) >= 2 else None,
                perfil_vertedero_table=perfil_vertedero_table if "perfil_vertedero_table" in locals() else None,
                incluir_vertedero=incluir_vertedero_informe,
                transversales_figs=[(n, crear_perfil_por_puntos(secciones_manuales[n], titulo=f"Perfil transversal - {n}", marcar_puntos=mostrar_num_pt_transv)[0]) for n in secciones_manuales if len(secciones_manuales[n]) >= 2] if "secciones_manuales" in locals() else None,
                transversales_tables=transversales_tables if "transversales_tables" in locals() else None,
                incluir_transversales=incluir_transversales_informe
            )
            st.download_button("Descargar PDF", pdf_buffer, "Planilla_Inspeccion_Represa.pdf", "application/pdf")

            word_buffer = build_word(
                form, auto, data,
                create_mdt_figure(data, cmap, mostrar_curvas, intervalo, curvas_etiquetas, for_pdf=True),
                create_profile_figure(
                    perfil,
                    ", ".join(perfil_sel),
                    for_pdf=True,
                    y_min_manual=y_min_perfil,
                    y_max_manual=y_max_perfil,
                    mostrar_marcadores=mostrar_marcadores,
                    sombreado=sombreado_perfil,
                    mostrar_min=mostrar_min,
                    mostrar_max=mostrar_max,
                    min_dx=min_dx,
                    min_dy=min_dy,
                    max_dx=max_dx,
                    max_dy=max_dy
                )[0],
                anchos_df,
                talud_info,
                plot_talud(talud_info["H"], talud_info["V"], talud_info["p_sup"], talud_info["p_inf"], talud_info["relacion"], for_pdf=True, titulo="Relación de talud aguas abajo"),
                perfil_table,
                incluir_talud_abajo=incluir_grafico_talud_abajo,
                talud_arriba_info=talud_arriba_info if "talud_arriba_info" in locals() else None,
                fig_talud_arriba=plot_talud(talud_arriba_info["H"], talud_arriba_info["V"], talud_arriba_info["p_sup"], talud_arriba_info["p_inf"], talud_arriba_info["relacion"], for_pdf=True, titulo="Relación de talud aguas arriba") if "talud_arriba_info" in locals() and talud_arriba_info else None,
                incluir_talud_arriba=incluir_grafico_talud_arriba,
                fig_vertedero=crear_perfil_por_puntos(perfil_vertedero_df, titulo="Perfil longitudinal del vertedero", marcar_puntos=True)[0] if "perfil_vertedero_df" in locals() and len(perfil_vertedero_df) >= 2 else None,
                perfil_vertedero_table=perfil_vertedero_table if "perfil_vertedero_table" in locals() else None,
                incluir_vertedero=incluir_vertedero_informe,
                transversales_figs=[(n, crear_perfil_por_puntos(secciones_manuales[n], titulo=f"Perfil transversal - {n}", marcar_puntos=mostrar_num_pt_transv)[0]) for n in secciones_manuales if len(secciones_manuales[n]) >= 2] if "secciones_manuales" in locals() else None,
                transversales_tables=transversales_tables if "transversales_tables" in locals() else None,
                incluir_transversales=incluir_transversales_informe
            )
            st.download_button("Descargar Word", word_buffer, "Planilla_Inspeccion_Represa.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document")
else:
    st.info("Subí tu archivo para empezar.")
