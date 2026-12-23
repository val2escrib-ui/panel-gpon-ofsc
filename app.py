import json
from html import escape
import os
import time
import re
import unicodedata
import subprocess
import sys
from pathlib import Path
import numpy as np
import pandas as pd
import pydeck as pdk
import requests
import streamlit as st
from datetime import datetime
from zoneinfo import ZoneInfo

st.set_page_config(
    page_title="Panel de control de distancia CTO – Cliente",
    layout="wide",
)

BASE_DIR = Path(__file__).resolve().parent
LIMPIO_FILE = BASE_DIR / "OFSC_limpio_nap_cliente.xlsx"
ZONAS_FILE = BASE_DIR / "BASE DE ZONAS_DISTRITOS.xlsx"
SUPERVISORES_FILE = BASE_DIR / "Lista_ET_S.xlsx"
PIPELINE_FILE = BASE_DIR / "pipeline_ofsc.py"
OSRM_CACHE_FILE = BASE_DIR / "osrm_peatonal_cache.json"
# Para producción, configurar OSRM_ROUTE_URL con un motor de ruteo autorizado.
# La URL debe incluir /route/v1/<perfil>. Al cambiar de servidor/perfil, limpiar caché.
OSRM_ROUTE_URL = os.getenv("OSRM_ROUTE_URL", "https://routing.openstreetmap.de/routed-foot/route/v1/driving").rstrip("/")
OSRM_TIMEOUT = (5, 15)  # conexión y lectura, en segundos
OSRM_INTERVALO = 1.1   # consultas secuenciales; máximo 1 solicitud/s en servidor público
OSRM_MAX_FALLOS = 3     # evita insistir si el servicio no está disponible
EXPORTAR_FILE = BASE_DIR / "exportar_ofsc.py"
LIMPIAR_FILE = BASE_DIR / "limpiar_ofsc.py"

OPCIONES_TRAMO_RED = ["Vertical", "Horizontal"]
MINUSCULAS_CONECTOR = {"de", "del", "la", "las", "el", "los", "y"}

st.markdown(
    """
    <style>
        .block-container {
            padding-top: 2.5rem;
            padding-bottom: 1.2rem;
            padding-left: 1.6rem;
            padding-right: 1.6rem;
            max-width: 100%;
        }
        [data-testid="stSidebar"] .block-container {
            padding-top: 1.4rem;
            padding-bottom: 1rem;
            padding-left: 1rem;
            padding-right: 1rem;
        }
        [data-testid="stSidebar"] {
            background-color: #FFFFFF;
            border-right: 1px solid #E5EAF2;
        }
        h1 {
            font-size: 2.25rem !important;
            line-height: 1.15 !important;
            margin-top: 0.25rem !important;
            margin-bottom: 0.25rem !important;
            color: #002E8A !important;
            font-weight: 800 !important;
            letter-spacing: -0.015em;
        }
        h2, h3, .stSubheader {
            color: #002E8A !important;
            margin-top: 0.45rem !important;
            margin-bottom: 0.35rem !important;
        }
        [data-testid="stCaptionContainer"] p {
            margin-bottom: 0.45rem !important;
            color: #5B677A !important;
            font-size: 0.92rem !important;
        }
        hr {
            margin-top: 0.55rem !important;
            margin-bottom: 0.55rem !important;
            border-color: #FFE3CF !important;
        }
        [data-testid="stMetric"] {
            background-color: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-top: 3px solid #FF8A3D;
            border-radius: 8px;
            padding: 0.65rem 0.85rem;
        }
        [data-testid="stMetricLabel"] {
            font-size: 0.98rem !important;
            color: #334155 !important;
            font-weight: 600 !important;
        }
        [data-testid="stMetricLabel"] p {
            font-size: 0.98rem !important;
        }
        [data-testid="stMetricValue"] {
            font-size: 2.0rem !important;
            line-height: 1.15 !important;
            color: #002E8A !important;
            font-weight: 800 !important;
        }
        .stTabs [data-baseweb="tab-list"] {
            gap: 0.4rem;
            margin-bottom: 0.35rem;
        }
        .stTabs [data-baseweb="tab"] {
            padding: 0.35rem 0.75rem;
            font-size: 0.92rem;
            color: #334155;
        }
        .stTabs [aria-selected="true"] {
            color: #002E8A !important;
            border-bottom-color: #FF8A3D !important;
            font-weight: 600;
        }
        [data-baseweb="tag"] {
            background-color: #FFF4EC !important;
            color: #002E8A !important;
            border: 1px solid #FFB98A !important;
        }
        .stButton > button, .stDownloadButton > button {
            border-radius: 7px;
            border: 1px solid #93B4E8;
            background-color: #F3F7FD;
            color: #002E8A;
            padding: 0.32rem 0.7rem;
            font-weight: 600;
        }
        .stButton > button:hover, .stDownloadButton > button:hover {
            border-color: #FF8A3D;
            background-color: #FFF4EC;
            color: #002E8A;
        }
        .stButton > button[kind="primary"],
        .stButton > button[data-testid="stBaseButton-primary"] {
            background-color: #002E8A !important;
            border-color: #002E8A !important;
            color: #FFFFFF !important;
        }
        [data-testid="stDataFrame"] {
            border: 1px solid #E2E8F0;
            border-radius: 8px;
        }
    </style>
    """,
    unsafe_allow_html=True,
)


def haversine_metros(lat1: pd.Series, lon1: pd.Series, lat2: pd.Series, lon2: pd.Series) -> pd.Series:
    r = 6371000.0
    phi1 = np.radians(lat1.astype(float))
    phi2 = np.radians(lat2.astype(float))
    dphi = np.radians(lat2.astype(float) - lat1.astype(float))
    dlambda = np.radians(lon2.astype(float) - lon1.astype(float))

    a = np.sin(dphi / 2.0) ** 2 + np.cos(phi1) * np.cos(phi2) * np.sin(dlambda / 2.0) ** 2
    return 2.0 * r * np.arcsin(np.sqrt(np.clip(a, 0.0, 1.0)))


def haversine_punto(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    r = 6371000.0
    phi1, phi2 = np.radians(lat1), np.radians(lat2)
    dphi = np.radians(lat2 - lat1)
    dlambda = np.radians(lon2 - lon1)
    a = np.sin(dphi / 2.0) ** 2 + np.cos(phi1) * np.cos(phi2) * np.sin(dlambda / 2.0) ** 2
    return float(2.0 * r * np.arcsin(np.sqrt(np.clip(a, 0.0, 1.0))))


def cargar_cache_disco() -> dict:
    if not OSRM_CACHE_FILE.exists():
        return {}
    try:
        datos = json.loads(OSRM_CACHE_FILE.read_text(encoding="utf-8"))
        if not isinstance(datos, dict):
            return {}
        return {
            k: v for k, v in datos.items()
            if isinstance(v, dict) and v.get("ok")
            and v.get("dist") is not None and v.get("coords")
        }
    except Exception:
        return {}


def guardar_cache_disco(cache: dict) -> None:
    try:
        OSRM_CACHE_FILE.write_text(json.dumps(cache, ensure_ascii=False), encoding="utf-8")
    except Exception:
        pass


def normalizar_tramo_red(valor: object) -> str:
    if valor is None or (isinstance(valor, float) and np.isnan(valor)):
        return "Horizontal"
    txt = re.sub(r"\s+", " ", str(valor).strip()).lower()
    if "vert" in txt:
        return "Vertical"
    return "Horizontal"


def normalizar_distrito(valor: object) -> str:
    if valor is None or (isinstance(valor, float) and np.isnan(valor)):
        return ""
    s = str(valor).strip()
    if not s:
        return ""

    s = re.sub(r"\s*\([^)]*\)", " ", s)
    s = (
        s.replace("á", "a")
        .replace("é", "e")
        .replace("í", "i")
        .replace("ó", "o")
        .replace("ú", "u")
        .replace("Á", "A")
        .replace("É", "E")
        .replace("Í", "I")
        .replace("Ó", "O")
        .replace("Ú", "U")
    )
    s = re.sub(r"[-–—/]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip().lower()
    if not s:
        return ""

    palabras = s.split(" ")
    return " ".join(
        p if (i > 0 and p in MINUSCULAS_CONECTOR) else p.capitalize()
        for i, p in enumerate(palabras)
    )


@st.cache_data(show_spinner=False)
def cargar_datos(path: Path, mtime: float, zonas_path: Path, zonas_mtime: float) -> pd.DataFrame:
    listas = pd.read_excel(path, sheet_name="listas_ruteo", engine="openpyxl")

    # Franja horaria: conservar los intervalos de OFSC y las órdenes sin dato.
    listas["franja_horaria"] = (
        listas.get("Intervalo de tiempo", pd.Series(pd.NA, index=listas.index))
        .astype("string")
        .str.strip()
        .fillna("Sin dato")
        .replace("", "Sin dato")
    )

    for col in ("cliente_lat", "cliente_lon", "nap_lat", "nap_lon"):
        listas[col] = pd.to_numeric(listas[col], errors="coerce")

    if "Tramo de red" not in listas.columns:
        listas["Tramo de red"] = "Horizontal"
    listas["tramo_red_tipo"] = listas["Tramo de red"].apply(normalizar_tramo_red)

    listas["Distrito"] = listas["Distrito"].apply(normalizar_distrito)

    if zonas_path.exists():
        zonas = pd.read_excel(zonas_path, sheet_name="Hoja1", engine="openpyxl")
        zonas["Distrito"] = zonas["Distrito"].apply(normalizar_distrito)
        zonas = zonas[["Provincia", "Distrito", "Zona operativa", "Bucket"]].drop_duplicates(subset=["Distrito"])
        listas = listas.merge(zonas, on="Distrito", how="left")
    else:
        listas["Provincia"] = ""
        listas["Zona operativa"] = ""
        listas["Bucket"] = ""

    for col in ("Provincia", "Zona operativa", "Bucket"):
        listas[col] = listas[col].fillna("Sin zona").astype(str)

    listas = listas.dropna(subset=["cliente_lat", "cliente_lon", "nap_lat", "nap_lon"]).copy()
    listas["dist_recta_m"] = haversine_metros(
        listas["cliente_lat"],
        listas["cliente_lon"],
        listas["nap_lat"],
        listas["nap_lon"],
    ).round(1)
    listas["dist_nap_m"] = listas["dist_recta_m"]
    return listas


def normalizar_clave(valor: object) -> str:
    """Normalizar nombres OFSC sin recurrir a coincidencias parciales."""
    if pd.isna(valor):
        return ""
    txt = unicodedata.normalize("NFKD", str(valor))
    txt = "".join(c for c in txt if not unicodedata.combining(c))
    return re.sub(r"[\s_]+", " ", txt).strip().casefold()


@st.cache_data(show_spinner=False)
def cargar_supervisores(path: Path, mtime_ns: int) -> tuple[dict[str, str], int]:
    """Leer las hojas con Recurso y Supervisor; no duplicar órdenes ni asignar conflictos."""
    hojas_validas = []
    with pd.ExcelFile(path, engine="openpyxl") as excel:
        for hoja in excel.sheet_names:
            encabezados = excel.parse(hoja, nrows=0).columns
            columnas = {normalizar_clave(col): col for col in encabezados}
            if {"recurso", "supervisor"}.issubset(columnas):
                tabla = excel.parse(hoja, usecols=[columnas["recurso"], columnas["supervisor"]])
                hojas_validas.append(tabla.rename(columns={
                    columnas["recurso"]: "Recurso",
                    columnas["supervisor"]: "Supervisor",
                }))

    if not hojas_validas:
        raise ValueError('No se encontraron las columnas Recurso y Supervisor en Lista_ET_S.xlsx.')

    lista_et = pd.concat(hojas_validas, ignore_index=True)
    lista_et["_recurso"] = lista_et["Recurso"].map(normalizar_clave)
    lista_et["_supervisor"] = lista_et["Supervisor"].map(normalizar_clave)
    lista_et = lista_et.loc[(lista_et["_recurso"] != "") & (lista_et["_supervisor"] != "")]

    directorio = {}
    conflictos = 0
    for recurso, grupo in lista_et.groupby("_recurso", sort=False):
        unicos = grupo.drop_duplicates("_supervisor")
        if len(unicos) > 1:
            directorio[recurso] = "Conflicto de supervisor"
            conflictos += 1
        else:
            directorio[recurso] = str(unicos["Supervisor"].iloc[0]).strip()
    return directorio, conflictos


def extraer_partner(recurso: str) -> str:
    txt = str(recurso).upper()
    if "BMP" in txt:
        return "BMP"
    if "HOME" in txt:
        return "HOME"
    return "OTRO"


@st.cache_data(show_spinner=False)
def construir_casitas_geom(df_coords: pd.DataFrame) -> tuple[list[dict], list[dict]]:
    aros = []
    casas = []
    n_pts = 28

    for row in df_coords.itertuples():
        lat = float(row.cliente_lat)
        lon = float(row.cliente_lon)
        radio_m = 6.5
        dlat = radio_m / 111320.0
        dlon = radio_m / (111320.0 * max(np.cos(np.radians(lat)), 0.1))

        circulo = [
            [
                lon + dlon * np.cos(2 * np.pi * i / n_pts),
                lat + dlat * np.sin(2 * np.pi * i / n_pts),
            ]
            for i in range(n_pts + 1)
        ]
        aros.append({"path": circulo})

        casa = [
            [lon - 0.36 * dlon, lat - 0.45 * dlat],
            [lon + 0.36 * dlon, lat - 0.45 * dlat],
            [lon + 0.36 * dlon, lat + 0.05 * dlat],
            [lon + 0.56 * dlon, lat + 0.05 * dlat],
            [lon, lat + 0.58 * dlat],
            [lon - 0.56 * dlon, lat + 0.05 * dlat],
            [lon - 0.36 * dlon, lat + 0.05 * dlat],
            [lon - 0.36 * dlon, lat - 0.45 * dlat],
        ]
        casas.append({"polygon": casa})

    return aros, casas


def _consultar_osrm_sentido(
    session: requests.Session,
    lat_ini: float,
    lon_ini: float,
    lat_fin: float,
    lon_fin: float,
) -> tuple[list[list[float]], float | None]:
    url = f"{OSRM_ROUTE_URL}/{lon_ini:.6f},{lat_ini:.6f};{lon_fin:.6f},{lat_fin:.6f}"
    params = {
        "overview": "full",
        "alternatives": "true",
        "geometries": "geojson",
        "generate_hints": "false",
    }

    time.sleep(OSRM_INTERVALO)
    try:
        resp = session.get(url, params=params, timeout=OSRM_TIMEOUT)
        if not resp.ok:
            print(f"OSRM: HTTP {resp.status_code}", flush=True)
            return [], None
        datos = resp.json()
        if datos.get("code") != "Ok":
            print(f"OSRM: {datos.get('code', 'Respuesta sin código')}", flush=True)
            return [], None

        routes = datos.get("routes") or []
        validas = [
            r for r in routes
            if isinstance(r.get("geometry", {}).get("coordinates"), list)
            and len(r["geometry"]["coordinates"]) >= 2
            and r.get("distance") is not None
        ]
        if not validas:
            print("OSRM: respuesta sin geometría válida", flush=True)
            return [], None

        mejor = min(validas, key=lambda r: float(r["distance"]))
        coords = [[float(p[0]), float(p[1])] for p in mejor["geometry"]["coordinates"]]
        return coords, round(float(mejor["distance"]), 1)
    except requests.exceptions.Timeout:
        print("OSRM: tiempo de espera agotado", flush=True)
    except requests.exceptions.SSLError:
        print("OSRM: error de certificado TLS/SSL", flush=True)
    except requests.exceptions.ProxyError:
        print("OSRM: error de proxy", flush=True)
    except requests.exceptions.ConnectionError:
        print("OSRM: error de conexión o DNS", flush=True)
    except requests.exceptions.RequestException:
        print("OSRM: error de solicitud HTTP", flush=True)
    except (ValueError, TypeError, KeyError, AttributeError):
        print("OSRM: respuesta JSON o geometría no válida", flush=True)
    return [], None


def _resolver_par_bidireccional(
    key: str,
    n_lat: float,
    n_lon: float,
    c_lat: float,
    c_lon: float,
    ambos_sentidos: bool,
) -> tuple[str, dict]:
    with requests.Session() as session:
        session.headers.update({"User-Agent": "FTTH-Distance-Dashboard/1.0"})
        coords_nc, dist_nc = _consultar_osrm_sentido(session, n_lat, n_lon, c_lat, c_lon)
        candidatos = []
        if dist_nc is not None and coords_nc:
            candidatos.append((dist_nc, coords_nc, "CTO → Cliente"))

        if ambos_sentidos:
            coords_cn, dist_cn = _consultar_osrm_sentido(session, c_lat, c_lon, n_lat, n_lon)
            if dist_cn is not None and coords_cn:
                candidatos.append((dist_cn, coords_cn, "Cliente → CTO"))

        if not candidatos:
            return key, {"ok": False, "dist": None, "sentido": "Recta", "coords": []}

        dist_min, coords_min, sentido = min(candidatos, key=lambda x: x[0])
        return key, {"ok": True, "dist": dist_min, "sentido": sentido, "coords": coords_min}


def muestrear_polyline_en_puntos(
    coords, paso_m=6.0, max_puntos=500
):
    if len(coords) < 2:
        return coords

    arr = np.asarray(coords, dtype=float)[:, :2]

    dist = [
        haversine_punto(a[1], a[0], b[1], b[0])
        for a, b in zip(arr[:-1], arr[1:])
    ]

    acum = np.r_[0, np.cumsum(dist)]

    validos = np.r_[True, np.diff(acum) > 0]
    arr, acum = arr[validos], acum[validos]

    total = acum[-1]

    if total == 0:
        return arr.tolist()

    cantidad = max(2, min(max_puntos,
        int(np.ceil(total / paso_m)) + 1))

    posiciones = np.linspace(0, total, cantidad)

    return np.column_stack((
        np.interp(posiciones, acum, arr[:, 0]),
        np.interp(posiciones, acum, arr[:, 1])
    )).tolist()


def calcular_recorridos_rapido(
    df_coords: pd.DataFrame,
    usar_calles: bool = True,
    ambos_sentidos: bool = True,
    paso_m: float = 6.0,
    tolerancia_m: float = 15.0,
) -> tuple[list[float], list[bool], list[bool], list[str], dict, int, int]:
    cache_disco = cargar_cache_disco()
    pendientes: list[tuple[str, float, float, float, float]] = []
    claves_fila: list[str] = []
    claves_pendientes: set[str] = set()

    for row in df_coords.itertuples():
        c_lat, c_lon = float(row.cliente_lat), float(row.cliente_lon)
        n_lat, n_lon = float(row.nap_lat), float(row.nap_lon)
        recta_m = float(row.dist_recta_m)
        modo_key = "bi" if ambos_sentidos else "nc"
        clave = f"{modo_key}:{n_lat:.5f},{n_lon:.5f}->{c_lat:.5f},{c_lon:.5f}"
        claves_fila.append(clave)

        if (
            usar_calles
            and recta_m > tolerancia_m
            and clave not in cache_disco
            and clave not in claves_pendientes
        ):
            pendientes.append((clave, n_lat, n_lon, c_lat, c_lon))
            claves_pendientes.add(clave)

    if pendientes:
        barra = st.progress(0, text=f"Consultando OSRM (0/{len(pendientes)})...")
        fallos_consecutivos = 0
        hubo_cambios = False

        for completados, (k, nla, nlo, cla, clo) in enumerate(pendientes, start=1):
            _, res = _resolver_par_bidireccional(k, nla, nlo, cla, clo, ambos_sentidos)
            if res.get("ok"):
                cache_disco[k] = res
                hubo_cambios = True
                fallos_consecutivos = 0
            else:
                fallos_consecutivos += 1
            barra.progress(
                completados / len(pendientes),
                text=f"Consultando OSRM ({completados}/{len(pendientes)})...",
            )
            if fallos_consecutivos >= OSRM_MAX_FALLOS:
                print("OSRM: se detuvieron las consultas tras varios fallos consecutivos.", flush=True)
                break

        barra.empty()
        if hubo_cambios:
            guardar_cache_disco(cache_disco)

    distancias: list[float] = []
    es_calle_lista: list[bool] = []
    mismo_lugar_lista: list[bool] = []
    sentidos_lista: list[str] = []
    ok_calles = 0

    for row, clave in zip(df_coords.itertuples(), claves_fila):
        recta_m = float(row.dist_recta_m)
        if recta_m <= tolerancia_m:
            distancias.append(0.0)
            es_calle_lista.append(False)
            mismo_lugar_lista.append(True)
            sentidos_lista.append("Mismo lugar")
            continue

        mismo_lugar_lista.append(False)
        entry = cache_disco.get(clave) if usar_calles else None
        if usar_calles and entry and entry.get("ok") and entry.get("dist") is not None:
            ok_calles += 1
            distancias.append(float(entry["dist"]))
            es_calle_lista.append(True)
            sentidos_lista.append(str(entry.get("sentido") or "Calle"))
        else:
            distancias.append(recta_m)
            es_calle_lista.append(False)
            sentidos_lista.append("Recta (sin ruta OSRM)" if usar_calles else "Recta")

    return distancias, es_calle_lista, mismo_lugar_lista, sentidos_lista, cache_disco, ok_calles, len(df_coords)


def ejecutar_script_ofsc(script_path: Path, etiqueta: str) -> bool:
    with st.spinner(f"Ejecutando {etiqueta}..."):
        proc = subprocess.run(
            [sys.executable, str(script_path)],
            cwd=str(BASE_DIR),
            capture_output=True,
            text=True,
        )
    if proc.returncode == 0:
        st.cache_data.clear()
        st.success(f"{etiqueta} listo.")
        return True
    st.error(f"Falló {etiqueta}.")
    st.code(proc.stderr or proc.stdout)
    return False
if LIMPIO_FILE.exists():
    try:
        tz_lima = ZoneInfo("America/Lima")
        dt_act = datetime.fromtimestamp(LIMPIO_FILE.stat().st_mtime, tz=tz_lima)
    except Exception:
        dt_act = datetime.fromtimestamp(LIMPIO_FILE.stat().st_mtime)
    texto_act = dt_act.strftime("%d/%m/%Y %H:%M:%S")
else:
    texto_act = "Sin archivo"

st.markdown(
    f"""
    <div style="margin-top:0.5rem;margin-bottom:0.85rem;">
        <div style="display:block;font-size:0.85rem;color:#64748B;font-style:italic;letter-spacing:0.01em;margin-bottom:0;">
            Última actualización: {texto_act}
        </div>
        <div style="height:22px;"></div>
        <div style="display:block;font-size:2.75rem;line-height:1.12;color:#002E8A;font-weight:800;letter-spacing:-0.02em;">
            Panel de control de distancia CTO – Cliente
        </div>
        <div style="display:block;font-size:0.96rem;color:#5B677A;margin-top:8px;">
            Instalación-Hogar-Fibra · WINET · BMP/HOME
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

vista_sel = st.radio(
    "Vista",
    ["Distribución de órdenes", "Resumen por partner/distrito", "Mapa Cliente vs CTO"],
    horizontal=True,
    key="vista_activa",
    label_visibility="collapsed",
)

st.divider()

def _filtro_popover(
    label: str,
    opciones: list[str],
    key_prefix: str,
    default: list[str] | None = None,
    altura_lista: int = 180,
) -> list[str]:
    """Conservar selección fuera del ciclo de vida de los widgets de Streamlit."""
    opciones = list(dict.fromkeys(opciones))
    estado = st.session_state.setdefault("filtros_guardados_v3", {})
    previo = estado.get(key_prefix)
    iniciales = set(opciones if default is None else default)

    if previo is None:
        seleccion = iniciales
    else:
        seleccion_previa = set(previo["seleccion"])
        opciones_previas = set(previo["opciones"])
        seleccion = seleccion_previa.intersection(opciones)
        nuevas = set(opciones) - opciones_previas
        if opciones_previas and seleccion_previa == opciones_previas:
            seleccion.update(nuevas)
        else:
            seleccion.update(nuevas.intersection(iniciales))

    def _guardar_seleccion(valores: set[str]) -> None:
        st.session_state["filtros_guardados_v3"][key_prefix] = {
            "opciones": opciones.copy(),
            "seleccion": [op for op in opciones if op in valores],
        }

    _guardar_seleccion(seleccion)

    key_all = f"filtro_v3_{key_prefix}_all"
    keys = {op: f"filtro_v3_{key_prefix}_op_{op}" for op in opciones}

    # Las claves de los checkboxes pueden desaparecer al cargar otra base.
    # Restaurarlas desde el estado persistente antes de crear los widgets.
    for op, key in keys.items():
        st.session_state[key] = op in seleccion
    st.session_state[key_all] = bool(opciones) and all(
        op in seleccion for op in opciones
    )

    def _toggle_all() -> None:
        _guardar_seleccion(set(opciones) if st.session_state[key_all] else set())

    def _toggle_opcion(op: str) -> None:
        valores = set(st.session_state["filtros_guardados_v3"][key_prefix]["seleccion"])
        if st.session_state[keys[op]]:
            valores.add(op)
        else:
            valores.discard(op)
        _guardar_seleccion(valores)

    def _mostrar_opciones() -> None:
        for op, key in keys.items():
            st.checkbox(
                op if op.strip() else "Sin dato",
                key=key,
                on_change=_toggle_opcion,
                args=(op,),
            )

    with st.popover(label, use_container_width=True):
        if not opciones:
            st.caption("Sin opciones disponibles")
        else:
            st.checkbox("Seleccionar todo", key=key_all, on_change=_toggle_all)
            if len(opciones) > 5:
                with st.container(height=altura_lista, border=False):
                    _mostrar_opciones()
            else:
                _mostrar_opciones()

    return st.session_state["filtros_guardados_v3"][key_prefix]["seleccion"]


with st.sidebar:
    st.markdown("### Filtros")

    refrescar = False
    if EXPORTAR_FILE.exists() and LIMPIAR_FILE.exists():
        if st.button("Descargar OFSC", use_container_width=True):
            if ejecutar_script_ofsc(EXPORTAR_FILE, "exportación OFSC"):
                refrescar = ejecutar_script_ofsc(LIMPIAR_FILE, "limpieza OFSC")
    elif EXPORTAR_FILE.exists():
        if st.button("Descargar OFSC", use_container_width=True):
            refrescar = ejecutar_script_ofsc(EXPORTAR_FILE, "exportación OFSC")
    elif PIPELINE_FILE.exists():
        if st.button("Descargar OFSC", use_container_width=True):
            refrescar = ejecutar_script_ofsc(PIPELINE_FILE, "pipeline OFSC")

    if refrescar:
        # Una nueva descarga debe comenzar con los filtros predeterminados.
        st.session_state.pop("filtros_base_v3", None)
        st.rerun()

    if not LIMPIO_FILE.exists():
        st.warning(f"No se encontró `{LIMPIO_FILE.name}`. Ejecuta primero `limpiar_ofsc.py`.")
        st.stop()

    # Restablecer una sola vez por nueva sesión o archivo OFSC actualizado.
    # No restablecer al cambiar un filtro, umbral o vista.
    limpio_stats = LIMPIO_FILE.stat()
    version_base = (4, str(LIMPIO_FILE), limpio_stats.st_mtime_ns, limpio_stats.st_size)
    if st.session_state.get("filtros_base_v3") != version_base:
        st.session_state["filtros_base_v3"] = version_base
        st.session_state["filtros_guardados_v3"] = {}
        st.session_state["solo_alertas_v3"] = False

    zonas_mtime = ZONAS_FILE.stat().st_mtime if ZONAS_FILE.exists() else 0.0
    df_listas = cargar_datos(LIMPIO_FILE, limpio_stats.st_mtime, ZONAS_FILE, zonas_mtime)
    df_listas["partner"] = df_listas["Recurso"].apply(extraer_partner)
    partner_fijo = str(st.secrets.get("PARTNER_FIJO", "")).strip().upper()
    if partner_fijo in {"BMP", "HOME"}:
        df_listas = df_listas[df_listas["partner"] == partner_fijo].copy()



    # Asociación por nombre completo de Recurso, sin eliminar órdenes sin coincidencia.
    df_listas["Supervisor"] = "Sin supervisor"
    if not SUPERVISORES_FILE.exists():
        st.warning(f"No se encontró {SUPERVISORES_FILE.name}. Se mostrarán las órdenes sin supervisor.")
    else:
        try:
            directorio_sup, conflictos_sup = cargar_supervisores(
                SUPERVISORES_FILE, SUPERVISORES_FILE.stat().st_mtime_ns
            )
            df_listas["Supervisor"] = (
                df_listas["Recurso"].map(normalizar_clave).map(directorio_sup)
                .fillna("Sin supervisor")
            )
            sin_sup = int((df_listas["Supervisor"] == "Sin supervisor").sum())
            if sin_sup:
                st.warning(f"{sin_sup} órdenes de la base cargada sin supervisor asociado.")
            if conflictos_sup:
                st.warning(f"{conflictos_sup} recursos con supervisores distintos en {SUPERVISORES_FILE.name}. Revisa la lista.")
        except Exception as exc:
            st.warning(f"No se pudo leer {SUPERVISORES_FILE.name}: {exc}")
    df_listas["Estado de actividad"] = (
        df_listas["Estado de actividad"].astype("string").str.strip()
        .fillna("Sin dato").replace("", "Sin dato")
    )

    if "umbral_m" not in st.session_state:
        st.session_state["umbral_m"] = 100

    def _sync_umbral_slider() -> None:
        st.session_state["umbral_num"] = st.session_state["umbral_slider"]
        st.session_state["umbral_m"] = st.session_state["umbral_slider"]

    if "umbral_slider" not in st.session_state:
        st.session_state["umbral_slider"] = max(50, min(1500, int(st.session_state["umbral_m"])))

    umbral_m = st.slider(
        "Umbral de alerta Cliente–NAP (m)",
        min_value=50,
        max_value=1500,
        step=25,
        key="umbral_slider",
        on_change=_sync_umbral_slider,
    )
    solo_alertas = st.checkbox("Solo órdenes sobre el umbral", key="solo_alertas_v3")

    st.divider()

    if partner_fijo in {"BMP", "HOME"}:
        sel_partner = [partner_fijo]
    else:
        partners = sorted(df_listas["partner"].unique())
        sel_partner = _filtro_popover("Partner", partners, "partner")

    estados = sorted(df_listas["Estado de actividad"].dropna().astype(str).unique())
    estados_por_defecto = [
        estado for estado in estados
        if estado.casefold() in {"pendiente", "en ruta"}
    ]
    sel_estado = _filtro_popover(
        "Estado de actividad", estados, "estado", default=estados_por_defecto
    )

    if "Intervalo de tiempo" not in df_listas.columns:
        st.warning('No se encontró "Intervalo de tiempo" en la hoja listas_ruteo.')

    franjas = sorted(df_listas["franja_horaria"].unique())
    sel_franja = _filtro_popover("Franja horaria", franjas, "franja_horaria")

    distritos = sorted(df_listas["Distrito"].dropna().astype(str).unique())
    sel_distrito = _filtro_popover(
        "Distrito", distritos, "distrito", altura_lista=150
    )

    sel_tramo_red = _filtro_popover(
        "Tramo de red", OPCIONES_TRAMO_RED, "tramo_red", default=["Horizontal"]
    )

    st.divider()

    sel_tipo_tramo = _filtro_popover(
        "Tipo de tramo", ["Tramo lineal", "Tramo por calles"],
        "tipo_tramo", default=["Tramo por calles"]
    )
    chk_tramo_lineal = "Tramo lineal" in sel_tipo_tramo
    chk_tramo_calles = "Tramo por calles" in sel_tipo_tramo

    st.divider()

    if OSRM_CACHE_FILE.exists() and st.button("Limpiar caché local de rutas", use_container_width=True):
        OSRM_CACHE_FILE.unlink(missing_ok=True)
        st.rerun()

tramos_activos = sel_tramo_red if sel_tramo_red else []
df_view = df_listas[
    df_listas["partner"].isin(sel_partner)
    & df_listas["Estado de actividad"].astype(str).isin(sel_estado)
    & df_listas["franja_horaria"].isin(sel_franja)
    & df_listas["tramo_red_tipo"].isin(tramos_activos)
    & df_listas["Distrito"].astype(str).isin(sel_distrito)
].copy()

df_view["alerta_distancia"] = df_view["dist_recta_m"] > umbral_m

cache_disco: dict = {}
ok_calles, total_tramos = 0, 0

if len(df_view):
    dist_calc, es_calle_calc, mismo_lugar_calc, sentidos_calc, cache_disco, ok_calles, total_tramos = (
        calcular_recorridos_rapido(
            df_view[["cliente_lat", "cliente_lon", "nap_lat", "nap_lon", "dist_recta_m", "alerta_distancia"]],
            usar_calles=chk_tramo_calles,
            ambos_sentidos=True,
            paso_m=6.0,
            tolerancia_m=15.0,
        )
    )
    df_view["dist_nap_m"] = dist_calc
    df_view["ruta_por_calle"] = es_calle_calc
    df_view["mismo_lugar"] = mismo_lugar_calc
    df_view["sentido_optimo"] = sentidos_calc

    if chk_tramo_calles:
        elegibles = int((~df_view["mismo_lugar"]).sum())
        fallidas = int((~df_view["mismo_lugar"] & ~df_view["ruta_por_calle"]).sum())
        if fallidas:
            st.warning(
                f"OSRM: {fallidas} de {elegibles} órdenes sin ruta por calles. "
                "Se está usando la distancia recta como estimación; revisa los mensajes "
                "de OSRM en la consola. Las rutas no calculadas se reintentarán "
                "en la siguiente ejecución."
            )

    if chk_tramo_lineal and not chk_tramo_calles:
        df_view["dist_nap_m"] = np.where(df_view["mismo_lugar"], 0.0, df_view["dist_recta_m"])
else:
    df_view["dist_nap_m"] = pd.Series(dtype=float)
    df_view["ruta_por_calle"] = pd.Series(dtype=bool)
    df_view["mismo_lugar"] = pd.Series(dtype=bool)
    df_view["sentido_optimo"] = pd.Series(dtype=str)

df_view["alerta_distancia"] = df_view["dist_nap_m"] > umbral_m
if solo_alertas:
    df_view = df_view[df_view["alerta_distancia"]]

puntos_ruta: list[dict] = []
if len(df_view) and (chk_tramo_lineal or chk_tramo_calles):
    if not cache_disco:
        cache_disco = cargar_cache_disco()
    for row in df_view.itertuples():
        if row.mismo_lugar:
            continue
        color = [74, 247, 7, 255] if row.alerta_distancia else [0, 46, 138, 225]
        if chk_tramo_lineal:
            n_pasos = max(2, min(80, int(row.dist_recta_m // 6.0) + 1))
            ts = np.linspace(0.0, 1.0, n_pasos)
            muestra_lineal = [
                [
                    float(row.nap_lon + (row.cliente_lon - row.nap_lon) * t),
                    float(row.nap_lat + (row.cliente_lat - row.nap_lat) * t),
                ]
                for t in ts
            ]
            for pos in muestra_lineal:
                puntos_ruta.append({"pos": pos, "color": color})

        if chk_tramo_calles:
            clave = f"bi:{row.nap_lat:.5f},{row.nap_lon:.5f}->{row.cliente_lat:.5f},{row.cliente_lon:.5f}"
            entry = cache_disco.get(clave)
            if entry and entry.get("ok") and entry.get("coords"):
                muestra_calle = muestrear_polyline_en_puntos(entry["coords"], paso_m=6.0)
            else:
                n_pasos = max(2, min(80, int(row.dist_recta_m // 6.0) + 1))
                ts = np.linspace(0.0, 1.0, n_pasos)
                muestra_calle = [
                    [
                        float(row.nap_lon + (row.cliente_lon - row.nap_lon) * t),
                        float(row.nap_lat + (row.cliente_lat - row.nap_lat) * t),
                    ]
                    for t in ts
                ]
            for pos in muestra_calle:
                puntos_ruta.append({"pos": pos, "color": color})

total_ord = len(df_view)
total_alertas = int(df_view["alerta_distancia"].sum()) if total_ord else 0
pct_alertas = (total_alertas / total_ord * 100.0) if total_ord else 0.0
max_dist = float(df_view["dist_nap_m"].max()) if total_ord else 0.0
p90_dist = float(np.percentile(df_view["dist_nap_m"], 90)) if total_ord else 0.0
dentro_umbral = total_ord - total_alertas



st.divider()

# Base para las 4 categorías (respeta filtros del sidebar, NO se recorta por umbral ni solo_alertas)
df_dist_base = df_listas[
    df_listas["partner"].isin(sel_partner)
    & df_listas["Estado de actividad"].astype(str).isin(sel_estado)
    & df_listas["franja_horaria"].isin(sel_franja)
    & df_listas["tramo_red_tipo"].isin(tramos_activos)
    & df_listas["Distrito"].astype(str).isin(sel_distrito)
].copy()

if vista_sel == "Distribución de órdenes":
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.markdown(
            f'<div style="background:#fff;border:1px solid #E2E8F0;border-top:3px solid #FF8A3D;border-radius:10px;padding:14px 18px;height:100%;box-sizing:border-box;"><div style="font-size:0.95rem;color:#334155;font-weight:600;">Órdenes planificadas</div><div style="font-size:2.1rem;color:#002E8A;font-weight:800;line-height:1.15;margin-top:6px;">{total_ord}</div></div>',
            unsafe_allow_html=True,
        )
    with c2:
        st.markdown(
            f'<div style="background:#fff;border:1px solid #E2E8F0;border-top:3px solid #FF8A3D;border-radius:10px;padding:14px 18px;height:100%;box-sizing:border-box;"><div style="font-size:0.95rem;color:#334155;font-weight:600;">Por encima del umbral</div><div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap;margin-top:6px;"><span style="font-size:2.1rem;color:#002E8A;font-weight:800;line-height:1.15;">{total_alertas}</span><span style="display:inline-block;padding:2px 9px;border-radius:999px;background:#FDECEC;color:#B42318;font-size:0.82rem;font-weight:700;white-space:nowrap;">{pct_alertas:.1f}% · &gt;{umbral_m} m</span></div></div>',
            unsafe_allow_html=True,
        )
    with c3:
        st.markdown(
            f'<div style="background:#fff;border:1px solid #E2E8F0;border-top:3px solid #FF8A3D;border-radius:10px;padding:14px 18px;height:100%;box-sizing:border-box;"><div style="font-size:0.95rem;color:#334155;font-weight:600;">Distancia máxima</div><div style="font-size:2.1rem;color:#002E8A;font-weight:800;line-height:1.15;margin-top:6px;">{max_dist:.0f} m</div></div>',
            unsafe_allow_html=True,
        )
    with c4:
        st.markdown(
            f'<div style="background:#fff;border:1px solid #E2E8F0;border-top:3px solid #FF8A3D;border-radius:10px;padding:14px 18px;height:100%;box-sizing:border-box;"><div style="font-size:0.95rem;color:#334155;font-weight:600;">Distancia P90</div><div style="font-size:2.1rem;color:#002E8A;font-weight:800;line-height:1.15;margin-top:6px;">{p90_dist:.0f} m</div></div>',
            unsafe_allow_html=True,
        )

    if len(df_dist_base):
        cache_dist = cache_disco or cargar_cache_disco()
        dist_base_vals = []
        for row in df_dist_base.itertuples():
            recta_m = float(row.dist_recta_m)
            if recta_m <= 15.0:
                dist_base_vals.append(0.0)
                continue
            clave = f"bi:{row.nap_lat:.5f},{row.nap_lon:.5f}->{row.cliente_lat:.5f},{row.cliente_lon:.5f}"
            entry = cache_dist.get(clave) if chk_tramo_calles else None
            if chk_tramo_calles and entry and entry.get("ok") and entry.get("dist") is not None:
                dist_base_vals.append(float(entry["dist"]))
            else:
                dist_base_vals.append(recta_m)

        d = pd.Series(dist_base_vals, index=df_dist_base.index)
        total_dist_ord = len(d)
        n_cercana = int((d <= 60).sum())
        n_inter = int(((d > 60) & (d <= 100)).sum())
        n_lejana = int(((d > 100) & (d <= 200)).sum())
        n_crit = int((d > 200).sum())

        def _pct(n: int) -> float:
            return (n / total_dist_ord) * 100.0

        def _poste_svg(color: str) -> str:
            return (
                f'<svg width="34" height="58" viewBox="0 0 34 58" fill="none" xmlns="http://www.w3.org/2000/svg">'
                f'<line x1="17" y1="6" x2="17" y2="54" stroke="{color}" stroke-width="3.5" stroke-linecap="round"/>'
                f'<line x1="6" y1="15" x2="28" y2="15" stroke="{color}" stroke-width="3" stroke-linecap="round"/>'
                f'<line x1="9" y1="23" x2="25" y2="23" stroke="{color}" stroke-width="2.5" stroke-linecap="round"/>'
                f'<line x1="11" y1="54" x2="23" y2="54" stroke="{color}" stroke-width="2.5" stroke-linecap="round"/>'
                f"</svg>"
            )

        d_cerc = "flex" if n_cercana else "none"
        d_int = "flex" if n_inter else "none"
        d_lej = "flex" if n_lejana else "none"
        d_cri = "flex" if n_crit else "none"

        st.markdown(
            f'<div style="background:#fff;border:1px solid #DCE6F5;border-radius:12px;padding:16px 18px;margin-top:12px;margin-bottom:10px;"><div style="display:flex;justify-content:space-between;align-items:baseline;margin-bottom:10px;"><span style="font-size:1.15rem;font-weight:800;color:#002E8A;">Distribución de órdenes por distancia CTO – Cliente</span><span style="font-size:0.85rem;color:#64748B;font-style:italic;"></span></div><div style="display:flex;width:100%;height:26px;border-radius:6px;overflow:hidden;gap:2px;margin-bottom:14px;font-size:0.82rem;font-weight:700;color:#fff;"><div style="width:{_pct(n_cercana):.2f}%;display:{d_cerc};background:#1E9E4A;align-items:center;justify-content:center;white-space:nowrap;">{n_cercana}</div><div style="width:{_pct(n_inter):.2f}%;display:{d_int};background:#F2B705;align-items:center;justify-content:center;white-space:nowrap;">{n_inter}</div><div style="width:{_pct(n_lejana):.2f}%;display:{d_lej};background:#F27405;align-items:center;justify-content:center;white-space:nowrap;">{n_lejana}</div><div style="width:{_pct(n_crit):.2f}%;display:{d_cri};background:#D62839;align-items:center;justify-content:center;white-space:nowrap;">{n_crit}</div></div><div style="display:grid;grid-template-columns:repeat(4,1fr);gap:10px;"><div style="background:#EAF7EE;border-radius:10px;padding:12px;display:flex;gap:10px;align-items:center;">{_poste_svg("#1E9E4A")}<div><div style="font-weight:800;color:#15803D;font-size:1.0rem;">Cercana</div><div style="font-size:0.82rem;color:#475569;">0–60 m</div><div style="font-weight:800;color:#0F172A;font-size:0.98rem;margin-top:2px;">{n_cercana} órdenes</div><span style="display:inline-block;margin-top:4px;padding:1px 7px;border-radius:999px;background:#D1FADF;color:#15803D;font-size:0.78rem;font-weight:700;">{_pct(n_cercana):.1f}%</span></div></div><div style="background:#FFF8E1;border-radius:10px;padding:12px;display:flex;gap:10px;align-items:center;">{_poste_svg("#D99B00")}<div><div style="font-weight:800;color:#B45309;font-size:1.0rem;">Intermedia</div><div style="font-size:0.82rem;color:#475569;">&gt;60–100 m</div><div style="font-weight:800;color:#0F172A;font-size:0.98rem;margin-top:2px;">{n_inter} órdenes</div><span style="display:inline-block;margin-top:4px;padding:1px 7px;border-radius:999px;background:#FEF0C7;color:#B45309;font-size:0.78rem;font-weight:700;">{_pct(n_inter):.1f}%</span></div></div><div style="background:#FFF1E6;border-radius:10px;padding:12px;display:flex;gap:10px;align-items:center;">{_poste_svg("#EA580C")}<div><div style="font-weight:800;color:#C2410C;font-size:1.0rem;">Lejana</div><div style="font-size:0.82rem;color:#475569;">&gt;100–200 m</div><div style="font-weight:800;color:#0F172A;font-size:0.98rem;margin-top:2px;">{n_lejana} órdenes</div><span style="display:inline-block;margin-top:4px;padding:1px 7px;border-radius:999px;background:#FFEDD5;color:#C2410C;font-size:0.78rem;font-weight:700;">{_pct(n_lejana):.1f}%</span></div></div><div style="background:#FDECEC;border-radius:10px;padding:12px;display:flex;gap:10px;align-items:center;">{_poste_svg("#DC2626")}<div><div style="font-weight:800;color:#B91C1C;font-size:1.0rem;">Crítica</div><div style="font-size:0.82rem;color:#475569;">&gt;200 m</div><div style="font-weight:800;color:#0F172A;font-size:0.98rem;margin-top:2px;">{n_crit} órdenes</div><span style="display:inline-block;margin-top:4px;padding:1px 7px;border-radius:999px;background:#FEE2E2;color:#B91C1C;font-size:0.78rem;font-weight:700;">{_pct(n_crit):.1f}%</span></div></div></div><div style="display:flex;justify-content:center;gap:28px;margin-top:12px;padding-top:10px;border-top:1px solid #E2E8F0;font-size:0.92rem;color:#334155;"><span>Hasta {umbral_m} m: <strong style="color:#002E8A;">{dentro_umbral} órdenes</strong></span><span style="color:#CBD5E1;">|</span><span>Por encima del umbral: <strong style="color:#002E8A;">{total_alertas} órdenes</strong></span></div></div>',
            unsafe_allow_html=True,
        )

        opciones_tramo = [
            ("Cercana", n_cercana),
            ("Intermedia", n_inter),
            ("Lejana", n_lejana),
            ("Crítica", n_crit),
        ]
        clave_tramo = "tramo_dist_activo"
        if clave_tramo not in st.session_state:
            st.session_state[clave_tramo] = None

        def _alternar_tramo(nombre: str) -> None:
            actual = st.session_state[clave_tramo]
            st.session_state[clave_tramo] = None if actual == nombre else nombre

        for columna, (nombre, cantidad) in zip(st.columns(4), opciones_tramo):
            with columna:
                st.button(
                    f"{nombre} ({cantidad})",
                    key=f"boton_tramo_dist_{nombre}",
                    type="primary" if st.session_state[clave_tramo] == nombre else "secondary",
                    use_container_width=True,
                    on_click=_alternar_tramo,
                    args=(nombre,),
                )

        tramo_sel = st.session_state[clave_tramo]

        if tramo_sel is not None:
            df_tramo = df_dist_base.assign(_dist_tramo=d)
            if tramo_sel == "Cercana":
                df_tramo = df_tramo[df_tramo["_dist_tramo"] <= 60]
            elif tramo_sel == "Intermedia":
                df_tramo = df_tramo[(df_tramo["_dist_tramo"] > 60) & (df_tramo["_dist_tramo"] <= 100)]
            elif tramo_sel == "Lejana":
                df_tramo = df_tramo[(df_tramo["_dist_tramo"] > 100) & (df_tramo["_dist_tramo"] <= 200)]
            else:
                df_tramo = df_tramo[df_tramo["_dist_tramo"] > 200]

            df_tramo_view = (
                df_tramo.assign(
                    metraje_m=lambda x: x["_dist_tramo"].round(1),
                    alerta=lambda x: np.where(x["_dist_tramo"] > umbral_m, "Sí", "No"),
                )[["Orden de trabajo", "Recurso", "Supervisor", "Distrito", "franja_horaria", "metraje_m", "alerta"]]
                .sort_values("metraje_m", ascending=False)
                .rename(columns={"franja_horaria": "Franja horaria"})
            )
            st.dataframe(
                df_tramo_view,
                width="stretch",
                hide_index=True,
                height=min(38 + 35 * len(df_tramo_view), 320),
            )

        else:
            def _sync_umbral_num() -> None:
                val = int(st.session_state["umbral_num"])
                st.session_state["umbral_m"] = val
                st.session_state["umbral_slider"] = val

            if st.session_state.get("umbral_num") != int(umbral_m):
                st.session_state["umbral_num"] = int(umbral_m)

            col_lbl, col_inp = st.columns([1.4, 1], vertical_alignment="center")
            with col_lbl:
                st.markdown("**Ver órdenes por umbral**")
            with col_inp:
                umbral_box = st.number_input(
                    "Umbral (m)",
                    min_value=50,
                    max_value=1500,
                    step=25,
                    key="umbral_num",
                    label_visibility="collapsed",
                    on_change=_sync_umbral_num,
                )

            mask_umbral = d > umbral_box
            df_umbral_export = df_dist_base.loc[mask_umbral].assign(
                dist_nap_m=d.loc[mask_umbral].round(1),
                alerta_distancia=True,
            ).sort_values("dist_nap_m", ascending=False)

            df_umbral_view = (
                df_umbral_export.assign(
                    metraje_m=df_umbral_export["dist_nap_m"],
                    alerta="Sí",
                )[["Orden de trabajo", "Recurso", "Supervisor", "Distrito", "franja_horaria", "metraje_m", "alerta"]]
                .rename(columns={"franja_horaria": "Franja horaria"})
            )

            if len(df_umbral_view):
                st.dataframe(
                    df_umbral_view,
                    width="stretch",
                    hide_index=True,
                    height=min(38 + 35 * len(df_umbral_view), 340),
                )
                csv_bytes = df_umbral_export.to_csv(index=False).encode("utf-8-sig")
                st.download_button(
                    "Descargar base filtrada (CSV)",
                    data=csv_bytes,
                    file_name="base_filtrada_umbral.csv",
                    mime="text/csv",
                )
            else:
                st.caption(f"No hay órdenes por encima de {umbral_box} m.")

        # Resumen de exposición por zona: usa el umbral global también cuando
        # está abierto el detalle de un tramo y el control numérico está oculto.
        df_zonas_calc = df_dist_base.assign(
            _dist_z=d,
            _alerta_z=d > umbral_m,
        )
        res_zonas = (
            df_zonas_calc.groupby("Zona operativa", as_index=False)
            .agg(
                ordenes=("_dist_z", "size"),
                alertas=("_alerta_z", "sum"),
                max_m=("_dist_z", "max"),
            )
            .assign(pct_alertas=lambda x: 100.0 * x["alertas"] / x["ordenes"])
            .sort_values(["alertas", "pct_alertas", "ordenes"], ascending=False)
        )

        # Si empatan en alertas, priorizar el distrito con la mayor distancia.
        distritos_alerta = (
            df_zonas_calc.loc[df_zonas_calc["_alerta_z"]]
            .assign(Distrito=lambda x: x["Distrito"].fillna("").replace("", "Sin distrito"))
            .groupby(["Zona operativa", "Distrito"], as_index=False)
            .agg(alertas=("_alerta_z", "size"), max_m=("_dist_z", "max"))
            .sort_values(["alertas", "max_m", "Distrito"], ascending=[False, False, True])
            .drop_duplicates("Zona operativa")
            .set_index("Zona operativa")
        )

        filas_html = []
        estilos_td = "padding:12px 10px;border-bottom:1px solid #E2E8F0;vertical-align:middle;"
        for row in res_zonas.itertuples(index=False, name=None):
            zona, ordenes, alertas, max_m, pct_alertas = row
            n_ord, n_ale = int(ordenes), int(alertas)
            pct_ale = float(pct_alertas)
            color_alerta = "#B42318" if n_ale else "#15803D"
            fondo_alerta = "#FDECEC" if n_ale else "#EAF7EE"
            if zona in distritos_alerta.index:
                distrito = distritos_alerta.loc[zona]
                foco = (
                    f"<strong style='color:#002E8A;'>{escape(str(distrito['Distrito']))}</strong>"
                    f"<div style='color:#64748B;font-size:0.78rem;margin-top:3px;'>"
                    f"{int(distrito['alertas'])} de {n_ale} alertas de la zona</div>"
                )
            else:
                foco = "<span style='color:#64748B;'>—</span>"
            max_exceso = max(0.0, float(max_m) - umbral_m)
            exceso_txt = f"+{max_exceso:.1f} m" if n_ale else "—"
            barra = (
                f"<div style='height:6px;background:#E2E8F0;border-radius:5px;overflow:hidden;margin-top:6px;'>"
                f"<div style='width:{pct_ale:.2f}%;height:100%;background:{color_alerta};'></div></div>"
            )
            filas_html.append(
                f"<tr><td style='{estilos_td}font-weight:750;color:#002E8A;'>{escape(str(zona))}</td>"
                f"<td style='{estilos_td}text-align:right;font-weight:750;color:#002E8A;'>{n_ord}</td>"
                f"<td style='{estilos_td}min-width:140px;'>"
                f"<span style='display:inline-block;padding:3px 8px;border-radius:6px;background:{fondo_alerta};"
                f"color:{color_alerta};font-weight:700;white-space:nowrap;'>{n_ale} ({pct_ale:.1f}%)</span>{barra}</td>"
                f"<td style='{estilos_td}min-width:140px;'>{foco}</td>"
                f"<td style='{estilos_td}text-align:right;color:{color_alerta};font-weight:700;white-space:nowrap;'>{exceso_txt}</td></tr>"
            )

        tabla_zonas_html = (
            "<div style='background:#fff;padding:4px 2px 8px;'>"
            "<div style='display:flex;justify-content:space-between;align-items:baseline;gap:12px;flex-wrap:wrap;margin-bottom:10px;'>"
            "<span style='font-size:1.15rem;font-weight:800;color:#002E8A;'>Órdenes por zona operativa</span>"
            f"<span style='color:#475569;font-size:0.85rem;'>Umbral: {umbral_m} m</span></div>"
            "<div style='overflow-x:auto;'><table style='width:100%;border-collapse:collapse;font-size:0.9rem;'>"
            "<thead><tr style='border-bottom:2px solid #DCE6F5;color:#475569;font-size:0.8rem;'>"
            "<th style='padding:10px;text-align:left;'>Zona operativa</th>"
            "<th style='padding:10px;text-align:right;'>Órdenes</th>"
            f"<th style='padding:10px;text-align:left;'>Alertas &gt;{umbral_m} m</th>"
            "<th style='padding:10px;text-align:left;'>Distrito con más alertas</th>"
            "<th style='padding:10px;text-align:right;'>Mayor exceso</th>"
            f"</tr></thead><tbody>{''.join(filas_html)}</tbody></table></div></div>"
        )

        with st.container(border=True):
            st.markdown(tabla_zonas_html, unsafe_allow_html=True)

            # Cada desplegable muestra únicamente las órdenes que exceden el
            # umbral vigente, usando la misma base que el resumen por zona.
            for zona in res_zonas["Zona operativa"]:
                df_alertas_zona = (
                    df_zonas_calc.loc[
                        (df_zonas_calc["Zona operativa"] == zona)
                        & df_zonas_calc["_alerta_z"]
                    ]
                    .sort_values("_dist_z", ascending=False)
                    .assign(metraje_m=lambda x: x["_dist_z"].round(1))
                    [["Orden de trabajo", "Recurso", "Supervisor", "Distrito", "franja_horaria", "metraje_m"]]
                    .rename(columns={
                        "franja_horaria": "Franja horaria",
                        "metraje_m": "Metraje (m)",
                    })
                )

                if not df_alertas_zona.empty:
                    cantidad_alertas = len(df_alertas_zona)
                    etiqueta_alertas = "alerta" if cantidad_alertas == 1 else "alertas"
                    with st.expander(f"{zona} · {cantidad_alertas} {etiqueta_alertas} (>{umbral_m} m)", expanded=False):
                        st.dataframe(
                            df_alertas_zona,
                            width="stretch",
                            hide_index=True,
                            height=min(38 + 35 * len(df_alertas_zona), 340),
                        )
    else:
        st.info("No hay registros con los filtros seleccionados.")

elif vista_sel == "Resumen por partner/distrito":
    if len(df_view):
        res_bucket = (
            df_view.groupby("Bucket", as_index=False)
            .agg(
                ordenes=("Orden de trabajo", "count"),
                alertas=("alerta_distancia", "sum"),
            )
            .sort_values(["alertas", "ordenes"], ascending=[False, False])
        )

        st.markdown("**Órdenes por bucket**")
        for row in res_bucket.itertuples():
            titulo = f"{row.Bucket}  ·  {int(row.ordenes)} órdenes  ·  {int(row.alertas)} alertas"
            with st.expander(titulo, expanded=False):
                df_ordenes_bucket = (
                    df_view[df_view["Bucket"] == row.Bucket]
                    .assign(
                        metraje_m=lambda d: d["dist_nap_m"].round(1),
                        alerta=lambda d: np.where(d["alerta_distancia"], "Sí", "No"),
                    )[["Orden de trabajo", "Recurso", "Supervisor", "Distrito", "metraje_m", "alerta"]]
                    .sort_values("metraje_m", ascending=False)
                )
                alto_ord = 38 + 35 * len(df_ordenes_bucket)
                st.dataframe(
                    df_ordenes_bucket,
                    width="stretch",
                    hide_index=True,
                    height=min(alto_ord, 360),
                )
    else:
        st.info("No hay registros con los filtros seleccionados.")

elif vista_sel == "Mapa Cliente vs CTO":
    if len(df_view):
        col_tabla, col_mapa = st.columns([1.2, 2.3], gap="small")

        df_mapa_base = df_view.reset_index(drop=True).copy()
        dist_m = pd.to_numeric(df_mapa_base["dist_nap_m"], errors="coerce").fillna(0.0)

        masks_tramo = {
            "Cercana": dist_m <= 60,
            "Intermedia": (dist_m > 60) & (dist_m <= 100),
            "Lejana": (dist_m > 100) & (dist_m <= 200),
            "Crítica": dist_m > 200,
        }
        opciones_tramo_mapa = ["Todos"] + [
            f"{nombre} ({int(mascara.sum())})" for nombre, mascara in masks_tramo.items()
        ]

        with col_tabla:
            st.markdown("**Órdenes de instalación**")

            b1, b2 = st.columns(2)
            buscar_ot = b1.text_input("Buscar OT", key="buscar_ot_mapa").strip()
            buscar_recurso = b2.text_input("Buscar recurso", key="buscar_recurso_mapa").strip().upper()

            tramo_mapa_sel = st.selectbox(
                "Tramo de distancia",
                opciones_tramo_mapa,
                index=0,
                key="filtro_tramo_mapa",
            )

            df_filtrado_mapa = df_mapa_base.copy()
            if tramo_mapa_sel != "Todos":
                nombre_tramo = tramo_mapa_sel.split(" (")[0]
                df_filtrado_mapa = df_filtrado_mapa[masks_tramo[nombre_tramo]]
            if buscar_ot:
                df_filtrado_mapa = df_filtrado_mapa[
                    df_filtrado_mapa["Orden de trabajo"].astype(str).str.contains(buscar_ot, case=False, na=False)
                ]
            if buscar_recurso:
                df_filtrado_mapa = df_filtrado_mapa[
                    df_filtrado_mapa["Recurso"].astype(str).str.upper().str.contains(buscar_recurso, na=False)
                ]

            cols_click = ["Orden de trabajo", "Recurso", "Supervisor", "Estado de actividad", "dist_nap_m"]
            df_sorted_click = (
                df_filtrado_mapa[cols_click]
                .sort_values("dist_nap_m", ascending=False)
                .reset_index()
            )

            evento = st.dataframe(
                df_sorted_click[cols_click],
                width="stretch",
                hide_index=True,
                height=410,
                on_select="rerun",
                selection_mode="single-row",
                key="tabla_ordenes_mapa",
            )

            filas_sel = evento.selection.rows if evento and evento.selection else []
            fila_activa = None
            if filas_sel and len(df_sorted_click):
                idx_real = int(df_sorted_click.loc[filas_sel[0], "index"])
                fila_activa = df_mapa_base.loc[idx_real]

        with col_mapa:
            df_capa_ref = fila_activa.to_frame().T if fila_activa is not None else df_filtrado_mapa

            if len(df_capa_ref):
                cache_mapa = cache_disco or cargar_cache_disco()
                puntos_mapa: list[dict] = []
                if chk_tramo_lineal or chk_tramo_calles:
                    for row in df_capa_ref.itertuples():
                        if getattr(row, "mismo_lugar", float(row.dist_recta_m) <= 15.0):
                            continue
                        color = [74, 247, 7, 255] if row.alerta_distancia else [0, 46, 138, 225]
                        if chk_tramo_lineal:
                            n_pasos = max(2, min(80, int(float(row.dist_recta_m) // 6.0) + 1))
                            ts = np.linspace(0.0, 1.0, n_pasos)
                            for t in ts:
                                puntos_mapa.append({
                                    "pos": [
                                        float(row.nap_lon + (row.cliente_lon - row.nap_lon) * t),
                                        float(row.nap_lat + (row.cliente_lat - row.nap_lat) * t),
                                    ],
                                    "color": color,
                                })
                        if chk_tramo_calles:
                            clave = f"bi:{row.nap_lat:.5f},{row.nap_lon:.5f}->{row.cliente_lat:.5f},{row.cliente_lon:.5f}"
                            entry = cache_mapa.get(clave)
                            if entry and entry.get("ok") and entry.get("coords"):
                                muestra = muestrear_polyline_en_puntos(entry["coords"], paso_m=6.0)
                            else:
                                n_pasos = max(2, min(80, int(float(row.dist_recta_m) // 6.0) + 1))
                                ts = np.linspace(0.0, 1.0, n_pasos)
                                muestra = [
                                    [
                                        float(row.nap_lon + (row.cliente_lon - row.nap_lon) * t),
                                        float(row.nap_lat + (row.cliente_lat - row.nap_lat) * t),
                                    ]
                                    for t in ts
                                ]
                            for pos in muestra:
                                puntos_mapa.append({"pos": pos, "color": color})

                aros_cliente, casas_cliente = construir_casitas_geom(
                    df_capa_ref[["cliente_lat", "cliente_lon", "alerta_distancia"]]
                )

                capa_puntitos = pdk.Layer(
                    "ScatterplotLayer",
                    data=puntos_mapa,
                    get_position="pos",
                    get_fill_color="color",
                    get_radius=2.2,
                    radius_min_pixels=2,
                    radius_max_pixels=4,
                    pickable=False,
                )

                capa_aro_cliente = pdk.Layer(
                    "PathLayer",
                    data=aros_cliente,
                    get_path="path",
                    get_color=[0, 46, 138, 245],
                    width_min_pixels=2,
                    pickable=False,
                )

                capa_casitas = pdk.Layer(
                    "PolygonLayer",
                    data=casas_cliente,
                    get_polygon="polygon",
                    get_fill_color=[0, 46, 138, 245],
                    stroked=False,
                    pickable=False,
                )

                capa_naps = pdk.Layer(
                    "ScatterplotLayer",
                    data=df_capa_ref,
                    get_position=["nap_lon", "nap_lat"],
                    get_fill_color=[255, 138, 61, 245],
                    get_radius=12,
                    radius_min_pixels=5,
                    radius_max_pixels=9,
                    stroked=True,
                    get_line_color=[255, 255, 255, 255],
                    line_width_min_pixels=1,
                    pickable=True,
                )

                if fila_activa is not None:
                    lat_centro = (float(fila_activa["cliente_lat"]) + float(fila_activa["nap_lat"])) / 2.0
                    lon_centro = (float(fila_activa["cliente_lon"]) + float(fila_activa["nap_lon"])) / 2.0
                    zoom_actual = 17.2
                    st.caption(
                        f"Acercado a OT **{fila_activa['Orden de trabajo']}** · "
                        f"Recurso: **{fila_activa['Recurso']}** · "
                        f"Supervisor: **{fila_activa['Supervisor']}** · "
                        f"Tramo: **{fila_activa['tramo_red_tipo']}** · "
                        f"Distancia ({fila_activa['sentido_optimo']}): **{fila_activa['dist_nap_m']} m**"
                    )
                else:
                    lats = pd.concat([df_capa_ref["cliente_lat"], df_capa_ref["nap_lat"]])
                    lons = pd.concat([df_capa_ref["cliente_lon"], df_capa_ref["nap_lon"]])
                    lat_centro = float(lats.mean())
                    lon_centro = float(lons.mean())
                    zoom_actual = 14.0 if len(df_capa_ref) > 1 else 16.8
                    st.caption(
                        f"Mostrando {len(df_filtrado_mapa)} orden(es) · Tramo: **{tramo_mapa_sel}**."
                    )

                view_state = pdk.ViewState(
                    latitude=lat_centro,
                    longitude=lon_centro,
                    zoom=zoom_actual,
                    pitch=0,
                )

                deck = pdk.Deck(
                    map_style="https://basemaps.cartocdn.com/gl/positron-gl-style/style.json",
                    initial_view_state=view_state,
                    layers=[capa_puntitos, capa_naps, capa_aro_cliente, capa_casitas],
                    tooltip={
                        "html": (
                            "<b>OT:</b> {Orden de trabajo}<br/>"
                            "<b>Recurso:</b> {Recurso}<br/>"
                            "<b>Supervisor:</b> {Supervisor}<br/>"
                            "<b>Tramo de red:</b> {tramo_red_tipo}<br/>"
                            "<b>Distrito:</b> {Distrito} ({Bucket})<br/>"
                            "<b>Estado:</b> {Estado de actividad}<br/>"
                            "<b>Distancia recorrido:</b> {dist_nap_m} m"
                        ),
                        "style": {"backgroundColor": "#002E8A", "color": "white", "fontSize": "12px"},
                    },
                )
                st.pydeck_chart(deck, width="stretch", height=480, key="mapa_gpon_principal")
                st.caption("Casa: Cliente | Punto naranja: CTO | Recorrido con alerta: verde · Dentro: azul.")
            else:
                st.info(f"No hay órdenes en el tramo **{tramo_mapa_sel}** con los filtros actuales.")
    else:
        st.info("Sin puntos para mostrar en el mapa.")