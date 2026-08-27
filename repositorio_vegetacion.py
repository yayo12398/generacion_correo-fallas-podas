# -*- coding: utf-8 -*-
"""
Created on Fri Jan 23 10:28:47 2026

@author: CL196792678
"""

# -*- coding: utf-8 -*-
r"""repositorio_vegetacion.py

Actualiza un repositorio histórico de eventos asociados a vegetación (podas).

Objetivo
--------
- Mantener un Excel maestro con eventos desde 2025 en adelante.
- En cada corrida del correo diario, incorporar nuevos IDA(s) y recalcular
  la columna FRECUENCIA como acumulada histórica (no solo por ventana).

Diseño
------
- "Upsert" por IDA:
    * Si un IDA no existe en el repositorio -> se agrega.
    * Si un IDA ya existe -> se actualizan columnas (excepto FRECUENCIA).
- FRECUENCIA se recalcula sobre TODO el repositorio usando una clave de
  alimentador consistente: preferir CODIGO_ALIM; si está vacío, caer a ALIM.

Dependencias
------------
  pip install pandas openpyxl
"""

import os
import shutil
from datetime import datetime
from typing import Dict, Optional, Tuple

import pandas as pd


DEFAULT_REPO_FILENAME = "00_repositorio_2025_2026.xlsx"


def _log(msg: str) -> None:
    print(f"[REPO] {msg}")


def _safe_parse_datetime(series: pd.Series) -> pd.Series:
    """Parse robusto (dayfirst primero) sin spamear warnings."""
    if series is None:
        return pd.Series(dtype="datetime64[ns]")
    dt = pd.to_datetime(series, errors="coerce", dayfirst=True)
    m = dt.isna()
    if m.any():
        dt2 = pd.to_datetime(series[m], errors="coerce", dayfirst=False)
        dt.loc[m] = dt2
    return dt


def _alim_key(df: pd.DataFrame) -> pd.Series:
    """Clave histórica por alimentador (preferir CODIGO_ALIM, caer a ALIM)."""
    if df is None or df.empty:
        return pd.Series(dtype="object")

    if "CODIGO_ALIM" in df.columns and df["CODIGO_ALIM"].notna().any():
        key = df["CODIGO_ALIM"].fillna("").astype(str).str.strip()
        if "ALIM" in df.columns:
            alim = df["ALIM"].fillna("").astype(str).str.strip()
            key = key.where(key.ne(""), alim)
        return key

    if "ALIM" in df.columns:
        return df["ALIM"].fillna("").astype(str).str.strip()

    return pd.Series([""] * len(df), index=df.index, dtype="object")


def _recompute_frecuencia(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return df

    key = _alim_key(df)
    # claves vacías -> frecuencia 0 para no agrupar todo lo desconocido
    freq = key.groupby(key).transform("size")
    freq = pd.to_numeric(freq, errors="coerce").fillna(0).astype("int64")
    freq = freq.where(key.ne(""), 0)
    df = df.copy()
    df["FRECUENCIA"] = freq
    return df


def _load_excel_sheets(path: str) -> Dict[str, pd.DataFrame]:
    """Carga todas las hojas. Si el archivo no existe, retorna dict vacío."""
    if not os.path.exists(path):
        return {}

    xls = pd.ExcelFile(path)
    out: Dict[str, pd.DataFrame] = {}
    for sh in xls.sheet_names:
        out[sh] = pd.read_excel(xls, sheet_name=sh)
    return out


def _detect_main_sheet(sheets: Dict[str, pd.DataFrame]) -> Optional[str]:
    """Elige hoja principal (preferir retim_eventos_fmt; si no, la que tenga IDA)."""
    if not sheets:
        return None
    if "retim_eventos_fmt" in sheets:
        return "retim_eventos_fmt"
    for sh, df in sheets.items():
        if isinstance(df, pd.DataFrame) and ("IDA" in df.columns):
            return sh
    return next(iter(sheets.keys()))


# -------------------------------------------------------
# DEDUPLICACIÓN DENTRO DEL REPOSITORIO
# -------------------------------------------------------
_REPO_STR_JOIN = ["SAIDI"]   # concatenar strings únicos preservando orden


def _merge_evento_grupo(group: pd.DataFrame) -> pd.Series:
    """Fusiona un grupo de eventos duplicados en una sola fila del repositorio."""
    group = group.copy()

    # IDA: descomponer sub-IDs existentes, deduplicar y ordenar
    all_idas: list[str] = []
    for v in group["IDA"].astype(str):
        all_idas.extend(ida.strip() for ida in v.split(";") if ida.strip())
    merged_ida = ";".join(sorted(dict.fromkeys(all_idas)))

    if len(group) == 1:
        rep = group.iloc[0].copy()
        rep["IDA"] = merged_ida
        return rep

    # Elegir fila representativa: la que tiene más sub-IDs (más completa)
    # En caso de empate, preferir la más antigua
    group["_n_idas"] = group["IDA"].astype(str).apply(lambda x: len(x.split(";")))
    dt_ini = pd.to_datetime(group["FECHA_INICIO"], errors="coerce", dayfirst=True)
    group["_dt_sort"] = dt_ini
    group = group.sort_values(["_n_idas", "_dt_sort"], ascending=[False, True])
    rep = group.iloc[0].copy()
    rep["IDA"] = merged_ida

    # FECHA_INICIO: la más antigua
    if dt_ini.notna().any():
        rep["FECHA_INICIO"] = group.loc[group["_dt_sort"].idxmin(), "FECHA_INICIO"]

    # FECHA_FIN: la más reciente
    if "FECHA_FIN" in group.columns:
        dt_fin = pd.to_datetime(group["FECHA_FIN"], errors="coerce", dayfirst=True)
        if dt_fin.notna().any():
            rep["FECHA_FIN"] = group.loc[dt_fin.idxmax(), "FECHA_FIN"]

    # SAIDI: concatenar strings únicos preservando orden
    for col in _REPO_STR_JOIN:
        if col in group.columns:
            partes = list(dict.fromkeys(
                str(v).strip() for v in group[col] if pd.notna(v) and str(v).strip()
            ))
            rep[col] = "; ".join(partes)

    return rep.drop(labels=["_n_idas", "_dt_sort"], errors="ignore")


def _dedup_df(df: pd.DataFrame) -> pd.DataFrame:
    """
    Fusiona eventos duplicados dentro del repositorio.
    Criterio 1: mismo CUADRILLA no vacío.
    Criterio 2 (fallback): CUADRILLA vacío + mismo OBS_CC_1 no vacío.
    """
    if df is None or df.empty:
        return df

    df = df.copy().reset_index(drop=True)
    cuad = df["CUADRILLA"].fillna("").astype(str).str.strip() if "CUADRILLA" in df.columns else pd.Series([""] * len(df), index=df.index)
    obs  = df["OBS_CC_1" ].fillna("").astype(str).str.strip() if "OBS_CC_1"  in df.columns else pd.Series([""] * len(df), index=df.index)

    keys = [
        f"CUAD:{c}" if c else (f"OBS:{o}" if o else f"UNICO:{i}")
        for i, (c, o) in enumerate(zip(cuad, obs))
    ]
    df["_dedup_key"] = keys

    conteo     = df["_dedup_key"].value_counts()
    keys_multi = conteo[conteo > 1].index

    if len(keys_multi) == 0:
        return df.drop(columns=["_dedup_key"])

    mask_multi = df["_dedup_key"].isin(keys_multi)
    df_single  = df[~mask_multi].drop(columns=["_dedup_key"]).copy()
    df_multi   = df[ mask_multi].copy()

    merged = (
        df_multi
        .groupby("_dedup_key", sort=False)
        .apply(_merge_evento_grupo, include_groups=False)
        .reset_index(drop=True)
    )
    for col in ["_dedup_key", "_dt_sort"]:
        if col in merged.columns:
            merged = merged.drop(columns=[col])

    n_orig = mask_multi.sum()
    _log(f"Dedup repo: {n_orig} duplicados -> {len(merged)} ({n_orig - len(merged)} eliminados).")

    result = pd.concat([df_single, merged], ignore_index=True)

    if "FECHA_INICIO" in result.columns:
        dt = _safe_parse_datetime(result["FECHA_INICIO"])
        result = result.assign(_dt=dt).sort_values("_dt", ascending=False).drop(columns=["_dt"])

    return result.reset_index(drop=True)


def _upsert_by_ida(
    repo_df: pd.DataFrame,
    nuevos_df: pd.DataFrame,
    *,
    id_col: str = "IDA",
    exclude_update_cols: Tuple[str, ...] = ("FRECUENCIA",),
) -> Tuple[pd.DataFrame, int, int]:
    """Upsert por IDA: retorna (df_actualizado, n_insertados, n_actualizados)."""
    if nuevos_df is None or nuevos_df.empty:
        return repo_df.copy(), 0, 0

    if id_col not in nuevos_df.columns:
        raise ValueError(f"El DataFrame de nuevos eventos no contiene la columna '{id_col}'.")

    repo_df = repo_df.copy() if repo_df is not None else pd.DataFrame()

    def _norm_ida(s: pd.Series) -> pd.Series:
        return s.astype(str).str.strip().replace({"": pd.NA})

    nuevos = nuevos_df.copy()
    nuevos[id_col] = _norm_ida(nuevos[id_col])
    nuevos = nuevos.dropna(subset=[id_col]).drop_duplicates(subset=[id_col], keep="last")

    if repo_df.empty:
        out = _recompute_frecuencia(nuevos)
        return out, len(out), 0

    if id_col not in repo_df.columns:
        raise ValueError(
            f"El repositorio existe pero no contiene la columna '{id_col}'. "
            "Revise el archivo y/o la hoja principal."
        )

    repo = repo_df.copy()
    repo[id_col] = _norm_ida(repo[id_col])
    repo = repo.dropna(subset=[id_col])

    repo = repo.set_index(id_col, drop=False)
    nuevos = nuevos.set_index(id_col, drop=False)

    ids_repo = set(repo.index.astype(str).tolist())
    ids_new = set(nuevos.index.astype(str).tolist())

    ids_insert = sorted(list(ids_new - ids_repo))
    ids_update = sorted(list(ids_new & ids_repo))

    # 1) Actualizar existentes (todas las columnas comunes excepto excluidas)
    update_cols = [c for c in nuevos.columns if c in repo.columns and c not in exclude_update_cols]
    if update_cols and ids_update:
        repo.loc[ids_update, update_cols] = nuevos.loc[ids_update, update_cols]

    # 2) Insertar nuevas filas (si hay columnas nuevas, se crean en repo)
    for c in nuevos.columns:
        if c not in repo.columns:
            repo[c] = pd.NA

    if ids_insert:
        to_add = nuevos.loc[ids_insert, repo.columns].copy()
        repo = pd.concat([repo, to_add], axis=0)

    repo = repo.reset_index(drop=True)
    return repo, len(ids_insert), len(ids_update)


def actualizar_repositorio_excel(
    *,
    repo_path: str,
    df_nuevos: pd.DataFrame,
    sheet_name: Optional[str] = None,
    backup: bool = True,
) -> Dict[str, object]:
    """Actualiza el Excel maestro y retorna un resumen de la operación."""

    if df_nuevos is None or df_nuevos.empty:
        return {
            "repo_path": repo_path,
            "changed": False,
            "n_insertados": 0,
            "n_actualizados": 0,
            "n_total": None,
            "main_sheet": sheet_name,
        }

    os.makedirs(os.path.dirname(repo_path) or ".", exist_ok=True)

    sheets = _load_excel_sheets(repo_path)

    main_sheet = sheet_name or _detect_main_sheet(sheets) or "retim_eventos_fmt"
    repo_df = sheets.get(main_sheet, pd.DataFrame())

    updated_df, n_ins, n_upd = _upsert_by_ida(repo_df, df_nuevos)

    # Deduplicar eventos de sistema dentro del repositorio
    updated_df = _dedup_df(updated_df)

    # Recalcular FRECUENCIA sobre el repo ya deduplicado
    updated_df = _recompute_frecuencia(updated_df)

    # Ordenar por FECHA_INICIO descendente
    if "FECHA_INICIO" in updated_df.columns:
        dt = _safe_parse_datetime(updated_df["FECHA_INICIO"])
        updated_df = (
            updated_df.assign(_DT_INI=dt)
                      .sort_values("_DT_INI", ascending=False)
                      .drop(columns=["_DT_INI"], errors="ignore")
        )

    # Backup solo si hubo cambios reales
    if backup and os.path.exists(repo_path) and (n_ins + n_upd) > 0:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        bkp_path = repo_path.replace(".xlsx", f".bak_{ts}.xlsx")
        shutil.copy2(repo_path, bkp_path)
        _log(f"Backup creado: {os.path.basename(bkp_path)}")

    # Reescritura completa (preserva otras hojas si existen)
    sheets[main_sheet] = updated_df
    with pd.ExcelWriter(repo_path, engine="openpyxl") as writer:
        for sh, df in sheets.items():
            if df is None or not isinstance(df, pd.DataFrame):
                continue
            df.to_excel(writer, sheet_name=sh, index=False)

    _log(f"Repositorio actualizado: +{n_ins} insertados, {n_upd} actualizados | total={len(updated_df)}")

    return {
        "repo_path": repo_path,
        "changed": (n_ins + n_upd) > 0,
        "n_insertados": n_ins,
        "n_actualizados": n_upd,
        "n_total": int(len(updated_df)),
        "main_sheet": main_sheet,
    }
