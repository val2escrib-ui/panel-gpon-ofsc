import os
import re
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
import numpy as np
import pandas as pd
from dotenv import load_dotenv

BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env", override=True)

INPUT_FILE = Path(
    os.environ.get(
        "OFSC_ONEDRIVE_FILE",
        str(BASE_DIR / "ENTEL_PERU_actual.xlsx"),
    )
)
OUTPUT_FILE = BASE_DIR / "OFSC_limpio_nap_cliente.xlsx"

COLUMNAS_BASE = [
    "Fecha",
    "Estado de actividad",
    "Intervalo de tiempo",
    "Orden de trabajo",
    "Zona de trabajo",
    "Distrito",
    "Tipo de actividad",
    "Propietario de Red",
    "Recurso",
    "Coordenada X",
    "Coordenada Y",
    "Red grupo 1",
    "Tramo de red",
]

ESTADOS_PERMITIDOS = {
    "no realizado",
    "finalizada",
    "iniciada",
    "en ruta",
    "pendiente",
}

LAT_RE = re.compile(r"<\s*lat\s*>\s*([+-]?\d+(?:[.,]\d+)?)\s*<\s*/\s*lat\s*>", re.IGNORECASE)
LON_RE = re.compile(r"<\s*lon\s*>\s*([+-]?\d+(?:[.,]\d+)?)\s*<\s*/\s*lon\s*>", re.IGNORECASE)

MINUSCULAS_CONECTOR = {"de", "del", "la", "las", "el", "los", "y"}


def _norm_key(name: str) -> str:
    return re.sub(r"\s+", " ", str(name).strip().lower())


def normalizar_distrito(valor: object) -> str:
    """Deja el distrito limpio sin paréntesis tipo (Lima), tildes ni espacios extra."""
    if valor is None or (isinstance(valor, float) and np.isnan(valor)):
        return ""
    s = str(valor).strip()
    if not s:
        return ""

    # Quita sufijos entre paréntesis, ej. "San Luis (Lima)" -> "San Luis"
    s = re.sub(r"\s*\([^)]*\)", " ", s)
    # Quita tildes manteniendo caracteres base
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    # Limpia puntuación sobrante y colapsa espacios
    s = re.sub(r"[-–—/]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip().lower()

    if not s:
        return ""

    palabras = s.split(" ")
    resultado = []
    for i, palabra in enumerate(palabras):
        if i > 0 and palabra in MINUSCULAS_CONECTOR:
            resultado.append(palabra)
        else:
            resultado.append(palabra.capitalize())
    return " ".join(resultado)


def leer_excel_robusto(path: Path) -> pd.DataFrame:
    try:
        return pd.read_excel(path, engine="openpyxl", dtype=str)
    except Exception as exc:
        print(f"Aviso openpyxl ({exc}). Intentando rescate XML básico...")
        with zipfile.ZipFile(path, "r") as zf:
            shared_strings = []
            if "xl/sharedStrings.xml" in zf.namelist():
                root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
                ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
                for si in root.findall("m:si", ns):
                    text = "".join(t.text or "" for t in si.findall(".//m:t", ns))
                    shared_strings.append(text)

            sheet_xml = "xl/worksheets/sheet1.xml"
            if sheet_xml not in zf.namelist():
                raise RuntimeError("No se pudo rescatar sheet1.xml del archivo.")

            root = ET.fromstring(zf.read(sheet_xml))
            ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
            rows = []
            for row in root.findall(".//m:sheetData/m:row", ns):
                vals = []
                for c in row.findall("m:c", ns):
                    t = c.attrib.get("t")
                    v_el = c.find("m:v", ns)
                    val = v_el.text if v_el is not None else ""
                    if t == "s" and val.isdigit():
                        idx = int(val)
                        val = shared_strings[idx] if idx < len(shared_strings) else ""
                    vals.append(val)
                rows.append(vals)

        header = rows[0]
        body = [r + [""] * (len(header) - len(r)) for r in rows[1:]]
        return pd.DataFrame(body, columns=header)


def parse_coord_num(val) -> float:
    if pd.isna(val):
        return np.nan
    s = str(val).strip().replace(",", ".")
    s = re.sub(r"[^\d.\-+]", "", s)
    if s in ("", "-", ".", "+"):
        return np.nan
    try:
        return float(s)
    except ValueError:
        return np.nan


def limpiar_par_peru(lat: float, lon: float):
    """Normaliza signo y detecta inversión lat/lon para Perú (aprox. lat [-18.5, 0], lon [-82, -68])."""
    signo_corregido = False
    invertido = False

    if pd.notna(lat) and pd.notna(lon):
        if (68.0 <= abs(lat) <= 82.0) and (0.5 <= abs(lon) <= 18.5):
            lat, lon = lon, lat
            invertido = True

        if 0.5 <= lat <= 18.5:
            lat = -lat
            signo_corregido = True
        if 68.0 <= lon <= 82.0:
            lon = -lon
            signo_corregido = True

    return lat, lon, signo_corregido, invertido


def extraer_nap_coords(texto) -> tuple[float, float]:
    if pd.isna(texto):
        return np.nan, np.nan
    s = str(texto)
    m_lat = LAT_RE.search(s)
    m_lon = LON_RE.search(s)
    lat = parse_coord_num(m_lat.group(1)) if m_lat else np.nan
    lon = parse_coord_num(m_lon.group(1)) if m_lon else np.nan
    lat, lon, _, _ = limpiar_par_peru(lat, lon)
    return lat, lon


def limpiar_ofsc() -> None:
    if not INPUT_FILE.exists():
        raise FileNotFoundError(f"No existe el archivo de entrada: {INPUT_FILE}")

    df_raw = leer_excel_robusto(INPUT_FILE)
    lookup = {_norm_key(c): c for c in df_raw.columns}

    resolved = {}
    faltantes = []
    for col in COLUMNAS_BASE:
        key = _norm_key(col)
        if key in lookup:
            resolved[col] = lookup[key]
        else:
            faltantes.append(col)

    if faltantes:
        raise KeyError(f"Columnas no encontradas en el Excel: {faltantes}")

    df = pd.DataFrame()
    for col in COLUMNAS_BASE:
        df[col] = df_raw[resolved[col]]

    for c in [
        "Tipo de actividad",
        "Propietario de Red",
        "Recurso",
        "Estado de actividad",
        "Zona de trabajo",
        "Orden de trabajo",
        "Tramo de red",
    ]:
        df[c] = df[c].fillna("").astype(str).str.strip()

    df["Distrito"] = df["Distrito"].apply(normalizar_distrito)

    mask_tipo = df["Tipo de actividad"].str.lower() == "instalación-hogar-fibra"
    mask_prop = df["Propietario de Red"].str.upper() == "WINET"
    mask_rec = df["Recurso"].str.upper().str.contains(r"\b(?:BMP|HOME)\b|BMP|HOME", regex=True)
    mask_estado = df["Estado de actividad"].str.lower().isin(ESTADOS_PERMITIDOS)

    df_f = df[mask_tipo & mask_prop & mask_rec & mask_estado].copy()

    raw_x = df_f["Coordenada X"].apply(parse_coord_num)
    raw_y = df_f["Coordenada Y"].apply(parse_coord_num)

    cli_lat, cli_lon, cli_signo, cli_inv = [], [], [], []
    for x, y in zip(raw_x, raw_y):
        if pd.notna(x) and pd.notna(y) and (68.0 <= abs(x) <= 82.0) and (0.5 <= abs(y) <= 18.5):
            lat_in, lon_in = y, x
            inv_xy = True
        else:
            lat_in, lon_in = x, y
            inv_xy = False

        lat_c, lon_c, s_flag, i_flag = limpiar_par_peru(lat_in, lon_in)
        cli_lat.append(lat_c)
        cli_lon.append(lon_c)
        cli_signo.append(s_flag)
        cli_inv.append(inv_xy or i_flag)

    df_f["cliente_lat"] = cli_lat
    df_f["cliente_lon"] = cli_lon
    df_f["flag_cliente_signo"] = cli_signo
    df_f["flag_cliente_invertida"] = cli_inv

    nap_coords = df_f["Red grupo 1"].apply(extraer_nap_coords)
    df_f["nap_lat"] = [t[0] for t in nap_coords]
    df_f["nap_lon"] = [t[1] for t in nap_coords]

    sin_coords = (
        df_f["cliente_lat"].isna()
        | df_f["cliente_lon"].isna()
        | df_f["nap_lat"].isna()
        | df_f["nap_lon"].isna()
    )
    df_listas = df_f[~sin_coords].copy()
    df_obs = df_f[sin_coords].copy()

    cols_finales = [
        "Fecha",
        "Estado de actividad",
        "Intervalo de tiempo",
        "Orden de trabajo",
        "Zona de trabajo",
        "Distrito",
        "Recurso",
        "Tramo de red",
        "cliente_lat",
        "cliente_lon",
        "nap_lat",
        "nap_lon",
        "flag_cliente_signo",
        "flag_cliente_invertida",
    ]

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        df_listas[cols_finales].to_excel(writer, sheet_name="listas_ruteo", index=False)
        df_obs[cols_finales + ["Red grupo 1"]].to_excel(writer, sheet_name="observados_nap_cli", index=False)

    print(f"Total filtrado: {len(df_f)} | Listas para ruteo: {len(df_listas)} | Observadas: {len(df_obs)}")
    print(f"Guardado en: {OUTPUT_FILE}")


if __name__ == "__main__":
    limpiar_ofsc()