from concurrent.futures import ThreadPoolExecutor, as_completed
import json
import re
import subprocess
import sys
from pathlib import Path
import numpy as np
import pandas as pd
import pydeck as pdk
import requests
import streamlit as st

st.set_page_config(
    page_title="Panel de control de distancia CTO – Cliente",
    layout="wide",
)

BASE_DIR = Path(__file__).resolve().parent
LIMPIO_FILE = BASE_DIR / "OFSC_limpio_nap_cliente.xlsx"
PIPELINE_FILE = BASE_DIR / "pipeline_ofsc.py"
OSRM_CACHE_FILE = BASE_DIR / "osrm_cache.json"
EXPORTAR_FILE = BASE_DIR / "exportar_ofsc.py"
LIMPIAR_FILE = BASE_DIR / "limpiar_ofsc.py"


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
        return json.loads(OSRM_CACHE_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}


def guardar_cache_disco(cache: dict) -> None:
    try:
        OSRM_CACHE_FILE.write_text(json.dumps(cache, ensure_ascii=False), encoding="utf-8")
    except Exception:
        pass


def normalizar_tramo_red(valor: object) -> str:
    if valor is None or (isinstance(valor, float) and np.isnan(valor)):
        return "Sin especificar"
    txt = re.sub(r"\s+", " ", str(valor).strip()).lower()
    if not txt:
        return "Sin especificar"
    if "vert" in txt:
        return "Vertical"
    if "horiz" in txt:
        return "Horizontal"
    return str(valor).strip()


@st.cache_data(show_spinner=False)
def cargar_datos(path: Path, mtime: float) -> pd.DataFrame:
    listas = pd.read_excel(path, sheet_name="listas_ruteo", engine="openpyxl")

    for col in ("cliente_lat", "cliente_lon", "nap_lat", "nap_lon"):
        listas[col] = pd.to_numeric(listas[col], errors="coerce")

    if "Tramo de red" not in listas.columns:
        listas["Tramo de red"] = "Sin especificar"
    listas["tramo_red_tipo"] = listas["Tramo de red"].apply(normalizar_tramo_red)

    listas = listas.dropna(subset=["cliente_lat", "cliente_lon", "nap_lat", "nap_lon"]).copy()
    listas["dist_recta_m"] = haversine_metros(
        listas["cliente_lat"],
        listas["cliente_lon"],
        listas["nap_lat"],
        listas["nap_lon"],
    ).round(1)
    listas["dist_nap_m"] = listas["dist_recta_m"]
    return listas


def extraer_contrata(recurso: str) -> str:
    txt = str(recurso).upper()
    if "BMP" in txt:
        return "BMP"
    if "HOME" in txt:
        return "HOME"
    return "OTRO"


@st.cache_data(show_spinner=False)
def construir_casitas_geom(df_coords: pd.DataFrame) -> tuple[list[dict], list[dict]]:
    """Genera círculo con borde negro (sin relleno) y casa negra compacta (~6.5 m)."""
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
    url = (
        "https://router.project-osrm.org/route/v1/foot/"
        f"{lon_ini:.6f},{lat_ini:.6f};{lon_fin:.6f},{lat_fin:.6f}"
        "?overview=full&alternatives=true&geometries=geojson"
    )
    try:
        resp = session.get(url, timeout=2.5)
        resp.raise_for_status()
        routes = resp.json().get("routes") or []
        validas = [
            r
            for r in routes
            if isinstance(r.get("geometry", {}).get("coordinates"), list)
            and len(r["geometry"]["coordinates"]) >= 2
            and r.get("distance") is not None
        ]
        if not validas:
            return [], None

        mejor = min(validas, key=lambda r: float(r["distance"]))
        coords = [[float(p[0]), float(p[1])] for p in mejor["geometry"]["coordinates"]]
        return coords, round(float(mejor["distance"]), 1)
    except Exception:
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
    coords: list[list[float]],
    paso_m: float = 6.0,
    max_puntos: int = 120,
) -> list[list[float]]:
    """Distribuye puntitos equidistantes a lo largo de una polilínea [lon, lat]."""
    if len(coords) < 2:
        return coords

    puntos = [coords[0]]
    acumulado = 0.0

    for i in range(1, len(coords)):
        lon0, lat0 = coords[i - 1]
        lon1, lat1 = coords[i]
        seg_m = haversine_punto(lat0, lon0, lat1, lon1)
        if seg_m <= 0:
            continue

        while acumulado + seg_m >= paso_m and len(puntos) < max_puntos:
            restante = paso_m - acumulado
            frac = restante / seg_m
            lat_n = lat0 + (lat1 - lat0) * frac
            lon_n = lon0 + (lon1 - lon0) * frac
            puntos.append([float(lon_n), float(lat_n)])
            lat0, lon0 = lat_n, lon_n
            seg_m = haversine_punto(lat0, lon0, lat1, lon1)
            acumulado = 0.0

        acumulado += seg_m

    puntos.append(coords[-1])
    return puntos


def calcular_recorridos_rapido(
    df_coords: pd.DataFrame,
    usar_calles: bool = True,
    ambos_sentidos: bool = True,
    paso_m: float = 6.0,
    tolerancia_m: float = 15.0,
    max_workers: int = 8,
) -> tuple[list[float], list[bool], list[bool], list[str], list[str], list[dict], int, int]:
    cache_disco = cargar_cache_disco()
    pendientes: list[tuple[str, float, float, float, float]] = []
    claves_fila: list[str] = []

    for row in df_coords.itertuples():
        c_lat, c_lon = float(row.cliente_lat), float(row.cliente_lon)
        n_lat, n_lon = float(row.nap_lat), float(row.nap_lon)
        recta_m = float(row.dist_recta_m)
        modo_key = "bi" if ambos_sentidos else "nc"
        clave = f"{modo_key}:{n_lat:.5f},{n_lon:.5f}->{c_lat:.5f},{c_lon:.5f}"
        claves_fila.append(clave)

        if usar_calles and recta_m > tolerancia_m and clave not in cache_disco:
            pendientes.append((clave, n_lat, n_lon, c_lat, c_lon))

    if pendientes:
        barra = st.progress(0, text=f"Consultando calles en paralelo (0/{len(pendientes)})...")
        completados = 0
        hubo_cambios = False
        with ThreadPoolExecutor(max_workers=max_workers) as pool:
            futuros = {
                pool.submit(_resolver_par_bidireccional, k, nla, nlo, cla, clo, ambos_sentidos): k
                for (k, nla, nlo, cla, clo) in pendientes
            }
            for fut in as_completed(futuros):
                k, res = fut.result()
                cache_disco[k] = res
                hubo_cambios = True
                completados += 1
                barra.progress(
                    completados / len(pendientes),
                    text=f"Consultando calles en paralelo ({completados}/{len(pendientes)})...",
                )
        barra.empty()
        if hubo_cambios:
            guardar_cache_disco(cache_disco)

    distancias: list[float] = []
    es_calle_lista: list[bool] = []
    mismo_lugar_lista: list[bool] = []
    sentidos_lista: list[str] = []
    tipos_tramo_lista: list[str] = []
    puntos: list[dict] = []
    ok_calles = 0

    for row, clave in zip(df_coords.itertuples(), claves_fila):
        c_lat, c_lon = float(row.cliente_lat), float(row.cliente_lon)
        n_lat, n_lon = float(row.nap_lat), float(row.nap_lon)
        recta_m = float(row.dist_recta_m)

        if recta_m <= tolerancia_m:
            distancias.append(0.0)
            es_calle_lista.append(False)
            mismo_lugar_lista.append(True)
            sentidos_lista.append("Mismo lugar")
            tipos_tramo_lista.append("Mismo lugar")
            continue

        mismo_lugar_lista.append(False)
        entry = cache_disco.get(clave) if usar_calles else None

        if usar_calles and entry and entry.get("ok") and entry.get("dist") is not None:
            ok_calles += 1
            dist_uso = float(entry["dist"])
            es_calle = True
            sentido = str(entry.get("sentido") or "Calle")
            tipo_tramo = "Calle"
            muestra = muestrear_polyline_en_puntos(entry["coords"], paso_m=paso_m)
        else:
            es_calle = False
            dist_uso = recta_m
            sentido = "Recta"
            tipo_tramo = "Lineal"
            n_pasos = max(2, min(80, int(recta_m // paso_m) + 1))
            ts = np.linspace(0.0, 1.0, n_pasos)
            muestra = [
                [float(n_lon + (c_lon - n_lon) * t), float(n_lat + (c_lat - n_lat) * t)]
                for t in ts
            ]

        distancias.append(dist_uso)
        es_calle_lista.append(es_calle)
        sentidos_lista.append(sentido)
        tipos_tramo_lista.append(tipo_tramo)

        color = [220, 38, 38, 235] if row.alerta_distancia else [37, 99, 235, 220]
        for pos in muestra:
            puntos.append({"pos": pos, "color": color})

    return (
        distancias,
        es_calle_lista,
        mismo_lugar_lista,
        sentidos_lista,
        tipos_tramo_lista,
        puntos,
        ok_calles,
        len(df_coords),
    )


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


st.title("Panel de control de distancia CTO – Cliente")
st.caption("Instalación-Hogar-Fibra · WINET · BMP/HOME")

with st.sidebar:
    st.header("Filtros")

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
        st.rerun()

    if not LIMPIO_FILE.exists():
        st.warning(f"No se encontró `{LIMPIO_FILE.name}`. Ejecuta primero `limpiar_ofsc.py`.")
        st.stop()

    df_listas = cargar_datos(LIMPIO_FILE, LIMPIO_FILE.stat().st_mtime)
    df_listas["contrata"] = df_listas["Recurso"].apply(extraer_contrata)

    umbral_m = st.slider("Umbral de alerta Cliente–NAP (m)", min_value=50, max_value=1500, value=100, step=25)

    contratas = sorted(df_listas["contrata"].unique())
    sel_contrata = st.multiselect("Contrata", contratas, default=contratas)

    estados = sorted(df_listas["Estado de actividad"].dropna().astype(str).unique())
    sel_estado = st.multiselect("Estado de actividad", estados, default=estados)

    distritos = sorted(df_listas["Distrito"].dropna().astype(str).unique())
    sel_distrito = st.multiselect("Distrito", distritos, default=[])

    opciones_tramo_red = ["Vertical", "Horizontal"]
    extras_tramo_red = sorted(
        x for x in df_listas["tramo_red_tipo"].unique() if x not in opciones_tramo_red
    )
    tramos_red_disp = opciones_tramo_red + extras_tramo_red
    sel_tramo_red = st.multiselect("Tramo de red", tramos_red_disp, default=tramos_red_disp)

    tipos_tramo_disp = ["Calle", "Lineal", "Mismo lugar"]
    sel_tipo_tramo = st.multiselect("Tipo de tramo", tipos_tramo_disp, default=tipos_tramo_disp)

    solo_alertas = st.checkbox("Solo órdenes sobre el umbral", value=False)
    usar_calles = True
    ambos_sentidos = True

    if OSRM_CACHE_FILE.exists() and st.button("Limpiar caché local de rutas"):
        OSRM_CACHE_FILE.unlink(missing_ok=True)
        st.rerun()

df_view = df_listas[
    df_listas["contrata"].isin(sel_contrata)
    & df_listas["Estado de actividad"].astype(str).isin(sel_estado)
    & df_listas["tramo_red_tipo"].isin(sel_tramo_red)
].copy()

if sel_distrito:
    df_view = df_view[df_view["Distrito"].astype(str).isin(sel_distrito)]

df_view["alerta_distancia"] = df_view["dist_recta_m"] > umbral_m

if len(df_view):
    (
        dist_calc,
        es_calle_calc,
        mismo_lugar_calc,
        sentidos_calc,
        tipos_tramo_calc,
        puntos_ruta,
        ok_calles,
        total_tramos,
    ) = calcular_recorridos_rapido(
        df_view[["cliente_lat", "cliente_lon", "nap_lat", "nap_lon", "dist_recta_m", "alerta_distancia"]],
        usar_calles=usar_calles,
        ambos_sentidos=ambos_sentidos,
        paso_m=6.0,
        tolerancia_m=15.0,
    )
    df_view["dist_nap_m"] = dist_calc
    df_view["ruta_por_calle"] = es_calle_calc
    df_view["mismo_lugar"] = mismo_lugar_calc
    df_view["sentido_optimo"] = sentidos_calc
    df_view["tipo_tramo"] = tipos_tramo_calc
else:
    puntos_ruta, ok_calles, total_tramos = [], 0, 0

df_view["alerta_distancia"] = df_view["dist_nap_m"] > umbral_m
if sel_tipo_tramo:
    df_view = df_view[df_view["tipo_tramo"].isin(sel_tipo_tramo)].copy()
else:
    df_view = df_view.iloc[0:0].copy()

if solo_alertas:
    df_view = df_view[df_view["alerta_distancia"]]

# Reconstruir puntos de ruta acordes exactamente a df_view final
puntos_ruta = []
if len(df_view):
    cache_disco = cargar_cache_disco()
    for row in df_view.itertuples():
        if row.mismo_lugar:
            continue
        clave = f"bi:{row.nap_lat:.5f},{row.nap_lon:.5f}->{row.cliente_lat:.5f},{row.cliente_lon:.5f}"
        entry = cache_disco.get(clave)
        color = [220, 38, 38, 235] if row.alerta_distancia else [37, 99, 235, 220]
        if row.tipo_tramo == "Calle" and entry and entry.get("ok") and entry.get("coords"):
            muestra = muestrear_polyline_en_puntos(entry["coords"], paso_m=6.0)
        else:
            n_pasos = max(2, min(80, int(row.dist_recta_m // 6.0) + 1))
            ts = np.linspace(0.0, 1.0, n_pasos)
            muestra = [
                [
                    float(row.nap_lon + (row.cliente_lon - row.nap_lon) * t),
                    float(row.nap_lat + (row.cliente_lat - row.nap_lat) * t),
                ]
                for t in ts
            ]
        for pos in muestra:
            puntos_ruta.append({"pos": pos, "color": color})

c1, c2, c3, c4 = st.columns(4)
c1.metric("Órdenes auditadas", len(df_view))
c2.metric(f"Sobre {umbral_m} m", int(df_view["alerta_distancia"].sum()))
c3.metric("Distancia máxima (m)", f"{df_view['dist_nap_m'].max():.0f}" if len(df_view) else "—")
c4.metric("Distancia p90 (m)", f"{np.percentile(df_view['dist_nap_m'], 90):.0f}" if len(df_view) else "—")

tab_resumen, tab_mapa, tab_tabla = st.tabs(
    ["Resumen por contrata/distrito", "Mapa Cliente vs CTO", "Detalle de órdenes"]
)

with tab_resumen:
    if len(df_view):
        res_contrata = (
            df_view.groupby("contrata", as_index=False)
            .agg(
                ordenes=("Orden de trabajo", "count"),
                alertas=("alerta_distancia", "sum"),
                mediana_m=("dist_nap_m", "median"),
                max_m=("dist_nap_m", "max"),
            )
            .sort_values("alertas", ascending=False)
        )
        st.subheader("Por contrata")
        st.dataframe(res_contrata, width="stretch", hide_index=True)

        res_distrito = (
            df_view.groupby(["Distrito", "contrata"], as_index=False)
            .agg(
                ordenes=("Orden de trabajo", "count"),
                alertas=("alerta_distancia", "sum"),
                mediana_m=("dist_nap_m", "median"),
            )
            .sort_values("alertas", ascending=False)
            .head(25)
        )
        st.subheader("Top 25 distritos con alertas")
        st.dataframe(res_distrito, width="stretch", hide_index=True)
    else:
        st.info("No hay registros con los filtros seleccionados.")

with tab_mapa:
    if len(df_view):
        col_tabla, col_mapa = st.columns([1.25, 2.25], gap="medium")

        df_mapa_base = df_view.reset_index(drop=True).copy()

        with col_tabla:
            st.subheader("Órdenes de instalación")

            b1, b2 = st.columns(2)
            buscar_ot = b1.text_input("Buscar OT", key="buscar_ot_mapa").strip()
            buscar_recurso = b2.text_input("Buscar recurso", key="buscar_recurso_mapa").strip().upper()

            df_filtrado_mapa = df_mapa_base.copy()
            if buscar_ot:
                df_filtrado_mapa = df_filtrado_mapa[
                    df_filtrado_mapa["Orden de trabajo"].astype(str).str.contains(buscar_ot, case=False, na=False)
                ]
            if buscar_recurso:
                df_filtrado_mapa = df_filtrado_mapa[
                    df_filtrado_mapa["Recurso"].astype(str).str.upper().str.contains(buscar_recurso, na=False)
                ]

            cols_click = ["Orden de trabajo", "Recurso", "Estado de actividad", "dist_nap_m"]
            df_sorted_click = (
                df_filtrado_mapa[cols_click]
                .sort_values("dist_nap_m", ascending=False)
                .reset_index()
            )

            evento = st.dataframe(
                df_sorted_click[cols_click],
                width="stretch",
                hide_index=True,
                height=460,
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
            df_capa_ref = df_filtrado_mapa if len(df_filtrado_mapa) else df_mapa_base

            aros_cliente, casas_cliente = construir_casitas_geom(
                df_mapa_base[["cliente_lat", "cliente_lon", "alerta_distancia"]]
            )

            capa_puntitos = pdk.Layer(
                "ScatterplotLayer",
                data=puntos_ruta,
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
                get_color=[17, 24, 39, 245],
                width_min_pixels=2,
                pickable=False,
            )

            capa_casitas = pdk.Layer(
                "PolygonLayer",
                data=casas_cliente,
                get_polygon="polygon",
                get_fill_color=[17, 24, 39, 245],
                stroked=False,
                pickable=False,
            )

            capa_naps = pdk.Layer(
                "ScatterplotLayer",
                data=df_mapa_base,
                get_position=["nap_lon", "nap_lat"],
                get_fill_color=[217, 119, 6, 240],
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
                    f"Tramo: **{fila_activa['tramo_red_tipo']}** · "
                    f"Distancia ({fila_activa['sentido_optimo']}): **{fila_activa['dist_nap_m']} m**"
                )
            else:
                lats = pd.concat([df_capa_ref["cliente_lat"], df_capa_ref["nap_lat"]])
                lons = pd.concat([df_capa_ref["cliente_lon"], df_capa_ref["nap_lon"]])
                lat_centro = float(lats.mean())
                lon_centro = float(lons.mean())
                zoom_actual = 14.0 if len(df_capa_ref) > 1 else 16.8
                st.caption(f"Mostrando {len(df_filtrado_mapa)} orden(es) coincidente(s) en la tabla.")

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
                        "<b>Tramo de red:</b> {tramo_red_tipo}<br/>"
                        "<b>Estado:</b> {Estado de actividad}<br/>"
                        "<b>Distancia recorrido:</b> {dist_nap_m} m"
                    ),
                    "style": {"backgroundColor": "#111827", "color": "white", "fontSize": "12px"},
                },
            )
            st.pydeck_chart(deck, width="stretch", key="mapa_gpon_principal")
            estado_vial = f"Calles resueltas: {ok_calles}/{total_tramos}" if usar_calles else "Modo línea recta"
            st.caption(
                f"Casa: Cliente | Punto ámbar: CTO | Línea roja: sobre umbral · Línea azul: dentro de umbral · {estado_vial}."
            )
    else:
        st.info("Sin puntos para mostrar en el mapa.")

with tab_tabla:
    cols_mostrar = [
        "Fecha",
        "Orden de trabajo",
        "contrata",
        "Recurso",
        "Tramo de red",
        "tramo_red_tipo",
        "tipo_tramo",
        "Estado de actividad",
        "Intervalo de tiempo",
        "Zona de trabajo",
        "Distrito",
        "dist_nap_m",
        "dist_recta_m",
        "sentido_optimo",
        "mismo_lugar",
        "ruta_por_calle",
        "alerta_distancia",
        "cliente_lat",
        "cliente_lon",
        "nap_lat",
        "nap_lon",
    ]
    df_sorted = df_view[cols_mostrar].sort_values("dist_nap_m", ascending=False)
    st.dataframe(df_sorted, width="stretch", hide_index=True)

    csv_bytes = df_sorted.to_csv(index=False).encode("utf-8-sig")
    st.download_button(
        "Descargar base filtrada (CSV)",
        data=csv_bytes,
        file_name="base_filtrada.csv",
        mime="text/csv",
    )