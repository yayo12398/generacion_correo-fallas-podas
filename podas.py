# -*- coding: utf-8 -*-
"""
Created on Wed Jan 21 09:43:32 2026

@author: CL196792678
"""
# -*- coding: utf-8 -*-
r"""
extraer_datos_mysql_rango_filtro_eventos.py

Basado en: extraer_datos_mysql_rango.py (autodetección de columna fecha en eficiencia_tlc)
Cambios implementados:
- Rango dinámico por CLI:
    * Modo lookback: --lookback 7d/14d/1m/1y con --end-date opcional
    * Modo absoluto: --start-date YYYY-MM-DD con --end-date opcional (si no, usa hoy)
- Sin TZ: fechas naive.
- Filtro de fechas se aplica en pandas sobre columna FECHA_INICIO de retim_eventos.
- Filtro por texto en OBS_CC_1 con lista manual de keywords.
- Exporta retim_eventos (filtrado) y retim_eventos_all (sin filtro).

Notas:
- Se mantiene autodetección de columna temporal en telecontrol_systems.eficiencia_tlc
- Se conservan hojas: retim_maniobras, retim_afectaciones, numerador_retim, eficiencia_tlc


py .\podas.py --lookback 7d

py .\podas.py --end-date 2025-01-21 --lookback 14d

py .\podas.py --start-date 2025-01-20

py .\podas.py --start-date 2025-01-20 --end-date 2026-01-21
py .\podas.py --start-date 2025-01-01 --end-date 2026-01-22

"""

import os
import re
import argparse
import pandas as pd
from sqlalchemy import create_engine, text, bindparam

# NOTA DE SEGURIDAD: las credenciales deben definirse como variables de entorno.
# Ejemplo en PowerShell: $env:MYSQL_PASS = "tu_clave"
# Si no están definidas, se usan los valores por defecto (solo para entorno local/corporativo).


# =========================
# 1) CONFIGURACIÓN SALIDA
# =========================
OUT_DIR  = "salidas_sql_fallas_vegetacion"
OUT_NAME = None  # si None -> nombre automático

# =========================
# 2) CREDENCIALES MYSQL
# =========================
IP_MYSQL   = os.getenv("MYSQL_HOST", "")
USER_MYSQL = os.getenv("MYSQL_USER", "")
PASS_MYSQL = os.getenv("MYSQL_PASS", "")
ENGINE_URL = f"mysql+pymysql://{USER_MYSQL}:{PASS_MYSQL}@{IP_MYSQL}/qv_server?charset=utf8mb4"

# =========================
# 3) FILTRO OBS_CC_1
# =========================
COL_TEXTO = "OBS_CC_1"

# Lista manual (tú la pegas aquí)
KEYWORDS_OBS_CC1 = [
    # ejemplos, reemplazar:
    "poda",
    "árbol",
    "ramas",
    "vegetación",
    "gancho",
    "arbol",
    "arboles",
    "palmera",
    "arbusto",
    "palmeras",
    "rbol",
    "rboles",
    "raamas",
]

# True: retim_eventos se queda solo con filas que matchean keywords
# False: retim_eventos no se filtra, solo se anota coincidencias
APLICAR_FILTRO_TEXTO = True

# =========================
# 4) HELPERS RANGO FECHAS (SIN TZ)
# =========================
def parse_lookback(s: str):
    """
    Acepta:
      - '7d'  (días)
      - '2w'  (semanas)
      - '1m'  (meses)
      - '1y'  (años)
    """
    s = (s or "").strip().lower()
    m = re.fullmatch(r"(\d+)([dwmy])", s)
    if not m:
        raise ValueError("Formato lookback inválido. Usa por ejemplo: 7d, 14d, 2w, 1m, 1y")

    n = int(m.group(1))
    u = m.group(2)

    if u == "d":
        return pd.Timedelta(days=n)
    if u == "w":
        return pd.Timedelta(weeks=n)
    if u == "m":
        return pd.DateOffset(months=n)
    if u == "y":
        return pd.DateOffset(years=n)

    raise ValueError("Unidad lookback no soportada (usa d/w/m/y).")


def compute_range_lookback(end_date_str: str | None, lookback: str):
    """
    end_date_str: 'YYYY-MM-DD' (si None -> hoy)
    Retorna (start, end_exclusive) naive.
    """
    end_date = pd.to_datetime(end_date_str).normalize() if end_date_str else pd.Timestamp.today().normalize()
    offset = parse_lookback(lookback)
    start = (end_date - offset).normalize()
    end_exclusive = end_date + pd.Timedelta(days=1)  # incluye end_date completo
    return start, end_exclusive


def compute_range_abs(start_date_str: str, end_date_str: str | None):
    """
    start_date_str: YYYY-MM-DD (inclusivo)
    end_date_str:   YYYY-MM-DD (inclusivo). Si None -> hoy
    """
    start = pd.to_datetime(start_date_str).normalize()
    end_date = pd.to_datetime(end_date_str).normalize() if end_date_str else pd.Timestamp.today().normalize()
    end_exclusive = end_date + pd.Timedelta(days=1)
    return start, end_exclusive


def resolve_range(start_date: str | None, end_date: str | None, lookback: str):
    """
    Si viene start_date -> rango absoluto
    Si no -> lookback
    """
    if start_date:
        return compute_range_abs(start_date, end_date)
    return compute_range_lookback(end_date, lookback)


# =========================
# 5) PARSEO FECHA RETIM (PANDAS)
# =========================
def parse_retim_fecha_series(s: pd.Series) -> pd.Series:
    """
    Convierte FECHA_INICIO a datetime.
    Soporta dd/mm/yyyy, dd/mm/yyyy hh:mm:ss, yyyy-mm-dd, yyyy-mm-dd hh:mm:ss
    """
    if s is None or len(s) == 0:
        return pd.to_datetime(s)

    dt1 = pd.to_datetime(s, errors="coerce", dayfirst=True)
    dt2 = pd.to_datetime(s, errors="coerce", dayfirst=False)
    return dt1.fillna(dt2)


# =========================
# 6) HELPERS FILTRO TEXTO
# =========================
def build_regex_from_keywords(keywords: list[str]) -> str:
    kws = [k.strip() for k in keywords if k and k.strip()]
    if not kws:
        return ""
    # (?:...) evita "match groups" => no warning
    return "(?:" + "|".join(re.escape(k) for k in kws) + ")"

def find_matches(text_value: str, keywords: list[str]) -> str:
    if not isinstance(text_value, str) or not text_value.strip():
        return ""
    tv = text_value.lower()
    hits = [k for k in keywords if k and k.strip() and k.lower() in tv]
    return ";".join(sorted(set(hits)))


# =========================
# 7) QUERY EN CHUNKS POR IDA
# =========================
def read_sql_in_chunks(conn, base_sql: str, ids: list, chunk_size: int = 1000) -> pd.DataFrame:
    """
    Ejecuta un SELECT ... WHERE IDA IN :ids usando bindparam(expanding=True) en chunks.
    """
    if not ids:
        return pd.DataFrame()

    frames = []
    stmt = text(base_sql).bindparams(bindparam("ids", expanding=True))

    for i in range(0, len(ids), chunk_size):
        chunk = ids[i:i + chunk_size]
        df = pd.read_sql_query(stmt, con=conn, params={"ids": chunk})
        frames.append(df)

    if not frames:
        return pd.DataFrame()
    return pd.concat(frames, ignore_index=True)

# =========================
# 8) TRANSFORMACIONES EVENTOS (SSEE/ALIM/CUADRILLA)
# =========================
_RE_CODE_NAME = re.compile(r"^([A-Z]{2}\d{6,})(.*)$")  # robusto para YT... / HA...

def split_codigo_nombre(value: object):
    """
    Separa strings tipo:
      YT001300025SAN_JOSE  -> ("YT001300025", "SAN_JOSE")
      HA1000062PAJARITOS   -> ("HA1000062", "PAJARITOS")
    Si no matchea, deja código vacío y nombre como el original.
    """
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return "", ""
    s = str(value).strip()
    if not s:
        return "", ""
    m = _RE_CODE_NAME.match(s)
    if not m:
        return "", s

    codigo = m.group(1).strip()
    nombre = m.group(2).strip()

    # limpieza de separadores típicos
    nombre = nombre.lstrip("_- ").strip()
    return codigo, nombre


_RE_DF = re.compile(r"\bDF\d{12}\b")

def extract_cuadrillas(obs_value: object) -> str:
    """
    Extrae DF + 12 dígitos desde OBS_CC_1.
    - si hay varios: "DF...;DF..."
    - si no hay: ""
    """
    if obs_value is None or (isinstance(obs_value, float) and pd.isna(obs_value)):
        return ""
    s = str(obs_value)
    codes = _RE_DF.findall(s)
    if not codes:
        return ""
    # únicos preservando orden
    seen = set()
    uniq = []
    for c in codes:
        if c not in seen:
            seen.add(c)
            uniq.append(c)
    return ";".join(uniq)


def build_eventos_fmt(df_eventos: pd.DataFrame) -> pd.DataFrame:
    """
    Genera df igual a retim_eventos, pero:
      - SSEE -> CODIGO_SSEE + SSEE(nombre)
      - LINEA -> CODIGO_ALIM + ALIM(nombre) (y elimina LINEA)
      - OBS_CC_1 -> CUADRILLA (extrae DF##########...)
    """
    df = df_eventos.copy()

    # --- SSEE
    if "SSEE" in df.columns:
        cod_ssee, nom_ssee = zip(*df["SSEE"].apply(split_codigo_nombre).tolist()) if len(df) else ([], [])
        df.insert(df.columns.get_loc("SSEE"), "CODIGO_SSEE", list(cod_ssee))
        df["SSEE"] = list(nom_ssee)

    # --- LINEA -> CODIGO_ALIM + ALIM
    if "LINEA" in df.columns:
        cod_alim, nom_alim = zip(*df["LINEA"].apply(split_codigo_nombre).tolist()) if len(df) else ([], [])
        # insertamos junto a LINEA para quedar ordenado
        idx = df.columns.get_loc("LINEA")
        df.insert(idx, "CODIGO_ALIM", list(cod_alim))
        df.insert(idx + 1, "ALIM", list(nom_alim))
        df.drop(columns=["LINEA"], inplace=True)

    # --- CUADRILLA desde OBS_CC_1
    if "OBS_CC_1" in df.columns:
        df.insert(df.columns.get_loc("OBS_CC_1") + 1, "CUADRILLA", df["OBS_CC_1"].apply(extract_cuadrillas))
    else:
        df["CUADRILLA"] = ""
        
    # --- DURACION a minutos (numérico)
    if "DURACION" in df.columns:
        dur_raw = df["DURACION"].astype(str).str.strip()

        # Convierte "HH:MM:SS" (y variantes) a Timedelta
        td = pd.to_timedelta(dur_raw, errors="coerce")

        # Minutos (float). Ej: 04:06:20 -> 246.3 min aprox
        dur_min = (td.dt.total_seconds() / 60.0).round(1)

        # Reemplaza DURACION por minutos (manteniendo el nombre de columna)
        df["DURACION"] = pd.to_numeric(dur_min, errors="coerce").fillna(0.0)
        df = df.rename(columns={"DURACION": "DURACION [MIN]"})
    return df

# =========================
# 9) RESUMEN NUMERADOR -> AV20 / COMUNAS / CENTRO_MANTENIMIENTO
# =========================
def _unique_join_preserve_order(series: pd.Series) -> str:
    """Une valores únicos preservando orden, ignorando NaN/vacíos."""
    seen = set()
    out = []
    for v in series:
        if pd.isna(v):
            continue
        s = str(v).strip()
        if not s:
            continue
        if s not in seen:
            seen.add(s)
            out.append(s)
    return "; ".join(out)

def build_numerador_resumen(df_num: pd.DataFrame) -> pd.DataFrame:
    """
    Retorna un DF por IDA con columnas:
      - AV20: sum(CLIENTES*DURACION_MIN) donde MAYOR3M/MAYOR3MIN==1
      - SAIDI: string por comuna (horas) basado en AV20/CLIENTES_COMUNA
      - SAIDI_ENEL: sumado por IDA donde condición==1
      - COMUNAS
      - CENTRO_MANTENIMIENTO
    """
    if df_num is None or df_num.empty:
        return pd.DataFrame(columns=["IDA", "AV20", "SAIDI", "SAIDI_ENEL", "COMUNAS", "CENTRO_MANTENIMIENTO"])

    # Columna condición: MAYOR3M o MAYOR3MIN
    cond_col = "MAYOR3M" if "MAYOR3M" in df_num.columns else ("MAYOR3MIN" if "MAYOR3MIN" in df_num.columns else None)
    if cond_col is None:
        raise KeyError("No se encontró columna de condición: 'MAYOR3M' o 'MAYOR3MIN'.")

    # Filtra solo filas válidas
    tmp = df_num.loc[df_num[cond_col].eq(1)].copy()

    # AV20 parcial (clientes-min)
    tmp["AV20_PARCIAL"] = tmp["CLIENTES"] * tmp["DURACION_MIN"]

    # SAIDI_ENEL parcial (ya normalizado, solo sumar)
    if "SAIDI_ENEL" in tmp.columns:
        tmp["SAIDI_ENEL_PARCIAL"] = tmp["SAIDI_ENEL"]
    else:
        tmp["SAIDI_ENEL_PARCIAL"] = 0.0

    # Resumen por IDA (AV20 y SAIDI_ENEL)
    resumen = tmp.groupby("IDA", as_index=False).agg(
        AV20=("AV20_PARCIAL", "sum"),
        SAIDI_ENEL=("SAIDI_ENEL_PARCIAL", "sum"),
        COMUNAS=("NOMBRE_COMUNA", _unique_join_preserve_order),
        CENTRO_MANTENIMIENTO=("CENTRO_MANTENIMIENTO", _unique_join_preserve_order),
    )

    # SAIDI por comuna (string): (AV20_comuna / CLIENTES_COMUNA) / 60 [h]
    # Nota: se calcula usando SOLO filas con condición==1 (coherente con AV20).
    saidi_com = tmp.groupby(["IDA", "NOMBRE_COMUNA", "CLIENTES_COMUNA"], as_index=False).agg(
        AV20_COMUNA=("AV20_PARCIAL", "sum")
    )
    saidi_com["SAIDI_H"] = (saidi_com["AV20_COMUNA"] / saidi_com["CLIENTES_COMUNA"]) / 60.0
    saidi_com["SAIDI_STR"] = saidi_com["NOMBRE_COMUNA"].astype(str) + ": " + saidi_com["SAIDI_H"].map(lambda x: f"{x:.3f}h")

    saidi_str = saidi_com.groupby("IDA", as_index=False).agg(
        SAIDI=("SAIDI_STR", lambda s: "; ".join(s.tolist()))
    )

    # Merge SAIDI string
    resumen = resumen.merge(saidi_str, on="IDA", how="left")
    resumen["SAIDI"] = resumen["SAIDI"].fillna("")

    # Orden de columnas final
    resumen = resumen[["IDA", "AV20", "SAIDI", "SAIDI_ENEL", "COMUNAS", "CENTRO_MANTENIMIENTO"]]
    return resumen


# =========================
# 10) DEDUPLICACIÓN DE EVENTOS DE SISTEMA
# =========================
_DEDUP_SUM_COLS_R1   = ["DURACION [MIN]", "AV20"]   # suma y redondea a 1 decimal
_DEDUP_SUM_COLS_RAW  = ["SAIDI_ENEL"]               # suma sin redondear (valores muy pequeños)
_DEDUP_STR_JOIN_COLS = ["SAIDI"]


def _merge_grupo(group: pd.DataFrame) -> pd.Series:
    """
    Fusiona un grupo de eventos duplicados en una sola fila.
    - IDA           : todos los IDA unidos con ";"
    - FECHA_INICIO  : string del evento más antiguo
    - FECHA_FIN     : string del evento más reciente
    - DURACION [MIN], AV20, SAIDI_ENEL : suma
    - SAIDI         : concatenación de strings únicos (preserva orden)
    - Resto         : primera fila (representativa, la más antigua)
    """
    group = group.drop(columns=["_dedup_key"], errors="ignore").copy()

    if len(group) == 1:
        return group.iloc[0]

    # Ordenar por FECHA_INICIO ascendente para que el representante sea el más antiguo
    dt_ini = pd.to_datetime(group["FECHA_INICIO"], errors="coerce", dayfirst=True)
    group["_dt_sort"] = dt_ini
    group = group.sort_values("_dt_sort")

    rep = group.iloc[0].copy()

    # IDA: concatenar todos
    rep["IDA"] = ";".join(group["IDA"].astype(str).tolist())

    # FECHA_FIN: string del evento más reciente
    if "FECHA_FIN" in group.columns:
        dt_fin = pd.to_datetime(group["FECHA_FIN"], errors="coerce", dayfirst=True)
        if dt_fin.notna().any():
            rep["FECHA_FIN"] = group.loc[dt_fin.idxmax(), "FECHA_FIN"]

    # Columnas numéricas: suma con redondeo
    for col in _DEDUP_SUM_COLS_R1:
        if col in group.columns:
            rep[col] = round(pd.to_numeric(group[col], errors="coerce").fillna(0.0).sum(), 1)
    for col in _DEDUP_SUM_COLS_RAW:
        if col in group.columns:
            rep[col] = pd.to_numeric(group[col], errors="coerce").fillna(0.0).sum()

    # SAIDI: concatenar strings únicos preservando orden
    for col in _DEDUP_STR_JOIN_COLS:
        if col in group.columns:
            partes = list(dict.fromkeys(
                str(v).strip() for v in group[col]
                if pd.notna(v) and str(v).strip()
            ))
            rep[col] = "; ".join(partes)

    rep = rep.drop(labels=["_dt_sort"], errors="ignore")
    return rep


def build_dedup_eventos(df: pd.DataFrame) -> pd.DataFrame:
    """
    Elimina duplicados de sistema: eventos que representan el mismo incidente
    pero fueron registrados múltiples veces en la BD.

    Criterio 1 (principal): mismo CUADRILLA no vacío → mismo incidente.
    Criterio 2 (fallback) : CUADRILLA vacío + mismo OBS_CC_1 no vacío → mismo incidente.
    Sin criterio          : clave única por índice → no se agrupa.

    Columnas al fusionar:
      - IDA            : concatenadas con ";"
      - FECHA_INICIO   : mínima (string del evento más antiguo)
      - FECHA_FIN      : máxima (string del evento más reciente)
      - DURACION [MIN] : suma
      - AV20           : suma
      - SAIDI_ENEL     : suma
      - SAIDI          : concatenación de strings únicos
      - Resto          : primera fila (representativa)
    """
    if df is None or df.empty:
        return df

    df = df.copy().reset_index(drop=True)

    cuad_val = df["CUADRILLA"].fillna("").astype(str).str.strip() if "CUADRILLA" in df.columns else pd.Series([""] * len(df), index=df.index)
    obs_val  = df["OBS_CC_1" ].fillna("").astype(str).str.strip() if "OBS_CC_1"  in df.columns else pd.Series([""] * len(df), index=df.index)

    keys = []
    for idx, (c, o) in enumerate(zip(cuad_val, obs_val)):
        if c:
            keys.append(f"CUAD:{c}")
        elif o:
            keys.append(f"OBS:{o}")
        else:
            keys.append(f"UNICO:{idx}")
    df["_dedup_key"] = keys

    # Separar grupos con múltiples filas de los individuales
    conteo = df["_dedup_key"].value_counts()
    keys_multi = conteo[conteo > 1].index

    if len(keys_multi) == 0:
        df_out = df.drop(columns=["_dedup_key"])
        print("[DEDUP] Sin duplicados detectados.")
        return df_out

    mask_multi = df["_dedup_key"].isin(keys_multi)
    df_single  = df[~mask_multi].drop(columns=["_dedup_key"]).copy()
    df_multi   = df[ mask_multi].copy()

    merged = (
        df_multi
        .groupby("_dedup_key", sort=False)
        .apply(_merge_grupo, include_groups=False)
        .reset_index(drop=True)
    )
    for col in ["_dedup_key", "_dt_sort"]:
        if col in merged.columns:
            merged = merged.drop(columns=[col])

    n_orig   = mask_multi.sum()
    n_merged = len(merged)
    print(f"[DEDUP] {n_orig} eventos duplicados fusionados en {n_merged} ({n_orig - n_merged} filas eliminadas).")

    result = pd.concat([df_single, merged], ignore_index=True)

    # Reordenar por FECHA_INICIO descendente
    if "FECHA_INICIO" in result.columns:
        dt = pd.to_datetime(result["FECHA_INICIO"], errors="coerce", dayfirst=True)
        result = result.assign(_dt=dt).sort_values("_dt", ascending=False).drop(columns=["_dt"])

    return result.reset_index(drop=True)


# =========================
# 11) MAIN
# =========================
def run(
    lookback: str,
    start_date: str | None,
    end_date: str | None,
    *,
    export_excel: bool = True,
    return_payload: bool = False,
):

    # Driver check claro
    try:
        import pymysql  # noqa: F401
    except ModuleNotFoundError:
        raise SystemExit(
            "Falta el driver PyMySQL.\n"
            "Instala con: py -m pip install pymysql\n"
            "Luego reintenta."
        )

    if not (IP_MYSQL and USER_MYSQL and PASS_MYSQL):
        raise SystemExit(
            "Faltan credenciales de MySQL. Define las variables de entorno "
            "MYSQL_HOST, MYSQL_USER y MYSQL_PASS antes de ejecutar.\n"
            'Ejemplo (PowerShell): $env:MYSQL_HOST="..."; $env:MYSQL_USER="..."; $env:MYSQL_PASS="..."'
        )

    start, end_exc = resolve_range(start_date, end_date, lookback)

    out_path = None
    if export_excel:
        os.makedirs(OUT_DIR, exist_ok=True)
        out_name = OUT_NAME or f"podas_{pd.Timestamp.now().strftime('%Y%m%d_%H%M')}.xlsx"
        out_path = os.path.join(OUT_DIR, out_name)

    print(f"[INFO] RANGO (pandas): [{start} → {end_exc}) (END exclusivo)")
    print("[INFO] Conectando a MySQL…")

    engine = create_engine(ENGINE_URL)

    with engine.connect() as conn:
        # 1) Traer retim_eventos (sin filtro SQL) y filtrar en pandas por FECHA_INICIO + OBS_CC_1
        DT_EVENTOS = "COALESCE(STR_TO_DATE(`FECHA_INICIO`,'%d/%m/%Y %H:%i:%s'), STR_TO_DATE(`FECHA_INICIO`,'%d/%m/%Y'))"

        q_eventos = text(f"""
            SELECT
                `IDA`,
                `FECHA_INICIO`,
                `FECHA_FIN`,
                `DURACION`,
                `CAUSA_INTERR`,
                `ORIGEN`,
                `SSEE`,
                `LINEA`,
                `OBS_CC_1`,
                ({DT_EVENTOS}) AS `DT_INI`
            FROM `qv_server`.`retim_eventos`
            WHERE ({DT_EVENTOS}) >= :start AND ({DT_EVENTOS}) < :end
        """)
        
        df_eventos_all = pd.read_sql_query(q_eventos, con=conn, params={"start": start, "end": end_exc})
        df_eventos = df_eventos_all.copy()

        # --- filtro tiempo (pandas) ---- FALLBACK/VALIDACIÓN usando DT_INI (si vino desde SQL)
        if "DT_INI" in df_eventos.columns:
            df_eventos["DT_INI"] = pd.to_datetime(df_eventos["DT_INI"], errors="coerce")
            mask_fecha = (df_eventos["DT_INI"] >= start) & (df_eventos["DT_INI"] < end_exc)
            df_eventos = df_eventos.loc[mask_fecha].copy()
        elif "FECHA_INICIO" in df_eventos.columns:
            # fallback final (solo si por alguna razón no vino DT_INI)
            df_eventos["_DT_INI"] = parse_retim_fecha_series(df_eventos["FECHA_INICIO"])
            mask_fecha = (df_eventos["_DT_INI"] >= start) & (df_eventos["_DT_INI"] < end_exc)
            df_eventos = df_eventos.loc[mask_fecha].copy()
        else:
            print("[WARN] No existe FECHA_INICIO/DT_INI; no se aplica filtro de tiempo.")


        # --- filtro texto OBS_CC_1
        if COL_TEXTO not in df_eventos.columns:
            print(f"[WARN] No existe {COL_TEXTO}; no se aplica filtro de texto.")
            df_eventos["MATCH_KEYWORDS"] = ""
        else:
            df_eventos["MATCH_KEYWORDS"] = df_eventos[COL_TEXTO].apply(lambda x: find_matches(x, KEYWORDS_OBS_CC1))

            if APLICAR_FILTRO_TEXTO:
                mask_txt = df_eventos["MATCH_KEYWORDS"].astype(str).str.len().gt(0)
                df_eventos = df_eventos.loc[mask_txt].copy()


        # limpieza auxiliar
        if "_DT_INI" in df_eventos.columns:
            df_eventos.drop(columns=["_DT_INI"], inplace=True, errors="ignore")

        # IDs finales
        if "IDA" not in df_eventos.columns:
            raise SystemExit("No existe columna IDA en retim_eventos; no se puede propagar el filtro a otras tablas.")

        ids_filtrados = sorted(df_eventos["IDA"].dropna().unique().tolist())

        print(f"[INFO] retim_eventos_all: {len(df_eventos_all)} filas")
        print(f"[INFO] retim_eventos (filtrado): {len(df_eventos)} filas")
        print(f"[INFO] IDAs únicos filtrados: {len(ids_filtrados)}")

        # # 2) Traer retim_afectaciones filtrado por IDA
        # # (sin join a maniobras, porque ya no lo necesitamos)
        # base_afect = """
        #     SELECT *
        #     FROM `qv_server`.`retim_afectaciones`
        #     WHERE `IDA` IN :ids
        # """
        # df_afect = read_sql_in_chunks(conn, base_afect, ids_filtrados, chunk_size=1000)

        # 3) Traer numerador_retim filtrado por IDA
        base_num = """
            SELECT *
            FROM `qv_server`.`numerador_retim`
            WHERE `IDA` IN :ids
        """
        df_num = read_sql_in_chunks(conn, base_num, ids_filtrados, chunk_size=1000)

    # 4) Nueva hoja formateada base
    df_eventos_fmt = build_eventos_fmt(df_eventos)

    # 5) Resumen numerador -> merge a eventos_fmt por IDA individual (antes del dedup)
    df_num_resumen = build_numerador_resumen(df_num)

    if "IDA" in df_eventos_fmt.columns and not df_num_resumen.empty:
        df_eventos_fmt = df_eventos_fmt.merge(df_num_resumen, on="IDA", how="left")
    else:
        df_eventos_fmt["AV20"] = pd.NA
        df_eventos_fmt["COMUNAS"] = ""
        df_eventos_fmt["CENTRO_MANTENIMIENTO"] = ""

    # Escalar AV20 (÷1000) antes del dedup para que la suma posterior sea correcta
    if "AV20" in df_eventos_fmt.columns:
        df_eventos_fmt["AV20"] = (
            pd.to_numeric(df_eventos_fmt["AV20"], errors="coerce")
              .fillna(0.0)
              .div(1000.0)
              .round(1)
        )

    df_eventos_fmt = df_eventos_fmt.drop(columns=["MATCH_KEYWORDS"], errors="ignore")

    # 6) Deduplicación de eventos de sistema
    df_eventos_fmt = build_dedup_eventos(df_eventos_fmt)

    # 7) FRECUENCIA por alimentador (sobre eventos ya deduplicados)
    # Preferimos CODIGO_ALIM; si está vacío/ausente, usamos ALIM.
    if "CODIGO_ALIM" in df_eventos_fmt.columns and df_eventos_fmt["CODIGO_ALIM"].notna().any():
        key_alim = df_eventos_fmt["CODIGO_ALIM"].fillna("").astype(str).str.strip()
        key_alim = key_alim.where(key_alim.ne(""), df_eventos_fmt.get("ALIM", "").fillna("").astype(str).str.strip())
        df_eventos_fmt["FRECUENCIA"] = key_alim.groupby(key_alim).transform("size")
    else:
        key_alim = df_eventos_fmt.get("ALIM", "").fillna("").astype(str).str.strip()
        df_eventos_fmt["FRECUENCIA"] = key_alim.groupby(key_alim).transform("size")

    df_eventos_fmt["FRECUENCIA"] = pd.to_numeric(df_eventos_fmt["FRECUENCIA"], errors="coerce").fillna(0).astype("int64")

    # DT_INI es auxiliar interno (usado solo para filtros); no se exporta
    df_eventos_fmt = df_eventos_fmt.drop(columns=["DT_INI"], errors="ignore")

    # --- ORDEN COLUMNAS retim_eventos_fmt (antes de exportar) ---
    cols_order = [
        "CUADRILLA",
        "IDA",
        "FECHA_INICIO",
        "FECHA_FIN",
        "DURACION [MIN]",
        "CAUSA_INTERR",
        "ORIGEN",
        "CODIGO_SSEE",
        "SSEE",
        "CODIGO_ALIM",
        "ALIM",
        "FRECUENCIA",
        "AV20",
        "SAIDI_ENEL",
        "SAIDI",
        "COMUNAS",
        "CENTRO_MANTENIMIENTO",
        "OBS_CC_1",
        # "MATCH_KEYWORDS",
    ]
    
    # Mantener el orden deseado y, si existiera alguna columna extra, dejarla al final
    cols_exist = [c for c in cols_order if c in df_eventos_fmt.columns]
    cols_extra = [c for c in df_eventos_fmt.columns if c not in cols_exist]
    df_eventos_fmt = df_eventos_fmt[cols_exist + cols_extra]

    # Si quedaron NaN en strings:
    for c in ["COMUNAS", "CENTRO_MANTENIMIENTO"]:
        if c in df_eventos_fmt.columns:
            df_eventos_fmt[c] = df_eventos_fmt[c].fillna("")

    # =========================
    # 11) EXPORT EXCEL (opcional)
    # =========================
    if export_excel:
        print("[INFO] Exportando a Excel…")
        with pd.ExcelWriter(out_path, engine="xlsxwriter") as writer:
            df_eventos_fmt.to_excel(writer, sheet_name="retim_eventos_fmt", index=False)
    
        print(f"[OK] Listo: {out_path}")
        print(f"[RANGO] [{start} → {end_exc})  (END exclusivo)")
    else:
        print("[INFO] export_excel=False -> no se genera Excel intermedio.")
        print(f"[RANGO] [{start} → {end_exc})  (END exclusivo)")
    
    if return_payload:
        return {
            "df_eventos_fmt": df_eventos_fmt,
            "start": start,
            "end_exc": end_exc,
            "out_path": out_path,
        }
    
    # comportamiento histórico (por defecto)
    return out_path


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--lookback", default="7d", help="Ej: 7d, 14d, 2w, 1m, 1y")
    parser.add_argument("--start-date", default=None, help="YYYY-MM-DD (inicio inclusivo). Si se usa, ignora lookback.")
    parser.add_argument("--end-date", default=None, help="YYYY-MM-DD (fin inclusivo). Si se omite, usa hoy.")
    parser.add_argument("--out-name", default=None, help="Nombre del Excel de salida (opcional).")
    args = parser.parse_args()

    if args.out_name:
        OUT_NAME = args.out_name

    run(lookback=args.lookback, start_date=args.start_date, end_date=args.end_date)
