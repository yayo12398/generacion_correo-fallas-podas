# -*- coding: utf-8 -*-
r"""
Created on Wed Jan 21 16:43:51 2026

@author: CL196792678

correo_diario_vegetacion.py

Orquesta:
- Generación de Excel diario (resumen_dia, eventos_dia, reiterados_30d [+ opcional eventos_30d])
- Construcción de correo HTML
- Envío / borrador por Outlook (win32com)

Requisitos:
  py -m pip install pandas xlsxwriter pywin32

Uso típico (borrador):
  py .\correo_diario_vegetacion.py --to "richard.valencia@enel.com; mauricio.jofre@enel.com; rafael.urrutia@enel.com; rodrigo.herrera.external@enel.com; carlos.morales.external@enel.com; rodrigo.cortes@enel.com; maximiliano.ventura@enel.com; david.valverde.external@enel.com; wendy.galarza@enel.com; elvis.quinones.external@enel.com; miguel.san.external@enel.com;" --modo borrador

Envío directo:
  py .\correo_diario_vegetacion.py --to "a@enel.com;b@enel.com" --cc "c@enel.com" --modo enviar

Solo generar Excel (sin Outlook):
  py .\correo_diario_vegetacion.py --modo solo_excel
  

"""

import os
import re
import argparse
from datetime import date, timedelta

import pandas as pd
import sys
import podas # asume podas.py en misma carpeta
import repositorio_vegetacion as repo_veg

# =========================
# DEFAULTS PARA DOBLE CLICK
# =========================
DEFAULT_TO = (
    "diego.lopezm@enel.com; mauricio.jofre@enel.com; rafael.urrutia@enel.com; rodrigo.herrera.external@enel.com; rodrigo.cortes@enel.com; wendy.galarza@enel.com; elvis.quinones.external@enel.com; miguel.san.external@enel.com; matias.contreras.external@enel.com;cristian.munoz@enel.com;jorge.arancibiam@enel.com;claudio.bastias@enel.com;danicastrodiaz@enel.com;camilo.delucaramirez@enel.com;david.flores.external@enel.com;jorge.gomez@enel.com;manuel.millaleo@enel.com")
    
DEFAULT_MODO = "borrador"

# =========================
# CONFIG SALIDA
# =========================
OUT_DIR_CORREO = "salidas_correo_vegetacion"

# Tablas en correo (para evitar correos inmanejables si un día viene gigante)
MAX_ROWS_EVENTOS_EN_CORREO_DEFAULT = 5000  # tú pediste "todas"; dejo alto. Ajustable por CLI.

FIRMA_HTML = """
<div style="font-family:Calibri, Arial, sans-serif; color:#17365D; margin-top:8px;">
  <div style="font-size:12pt; line-height:1.2;">
    Claudio Madrid Muñoz
  </div>

  <div style="font-size:10pt; line-height:1.25;">
    Análisis de la Operación.<br>
    Área Operación de la Red.<br>
    Subgerencia Operación y Mantenimiento.<br>
    <br>
  </div>

  <div style="font-size:12pt; line-height:1.2;">
    Enel Distribución
  </div>

  <div style="font-size:10pt; line-height:1.25;">
    Roger de Flor N° 2725, Santiago, Chile<br>
    Celular: (9) 68430598<br>
    <span style="font-size:12pt;">claudio.madrid.external@enel.com</span>
  </div>
</div>
""".strip()

# =========================
# HELPERS
# =========================
def _parse_fecha_inicio(df: pd.DataFrame) -> pd.Series:
    if "FECHA_INICIO" not in df.columns:
        return pd.to_datetime(pd.Series([pd.NaT] * len(df)))

    s = df["FECHA_INICIO"]

    # 1) intento principal: dayfirst=True (formato chileno)
    dt = pd.to_datetime(s, errors="coerce", dayfirst=True)

    # 2) fallback SOLO donde falló (evita warnings masivos)
    mask_na = dt.isna()
    if mask_na.any():
        dt_fb = pd.to_datetime(s[mask_na], errors="coerce", dayfirst=False)
        dt.loc[mask_na] = dt_fb

    return dt



def alim_key(df: pd.DataFrame) -> pd.Series:
    """
    Clave para agrupar por alimentador: preferir NOMBRE (ALIM).
    """
    if "ALIM" in df.columns:
        s = df["ALIM"].fillna("").astype(str).str.strip()
        if s.ne("").any():
            return s
    if "CODIGO_ALIM" in df.columns:
        return df["CODIGO_ALIM"].fillna("").astype(str).str.strip()
    return pd.Series([""] * len(df))

def av20_max(series: pd.Series) -> float:
    s = pd.to_numeric(series, errors="coerce").fillna(0.0)
    return float(s.max().round(1)) if len(s) else 0.0

def safe_int_series(s: pd.Series) -> pd.Series:
    return pd.to_numeric(s, errors="coerce").fillna(0).astype("int64")

def trunc(text: object, n: int = 90) -> str:
    if not isinstance(text, str):
        return ""
    t = " ".join(text.split())
    return t if len(t) <= n else t[: n - 1] + "…"


# =========================
# DESDE AQUÍ: reemplaza TODO desde `def generar_excel_diario(...):` hasta el final del archivo
# =========================

def _df_to_html_table(
    df: pd.DataFrame,
    cols: list[str] | None = None,
    max_rows: int | None = None,
) -> str:
    """Tabla HTML simple y estable para Outlook."""
    if df is None or df.empty:
        return "<p>(Sin datos)</p>"

    dfx = df.copy()

    if cols:
        cols_ok = [c for c in cols if c in dfx.columns]
        dfx = dfx[cols_ok].copy()

    if max_rows is not None and len(dfx) > max_rows:
        dfx = dfx.head(max_rows).copy()
    # Formato numérico estable para columnas SAIDI_ENEL (min)
    for c in dfx.columns:
        if ("SAIDI_ENEL" in str(c)) or ("SAIDI_ENEL_REGULATORIO" in str(c)):
            ser = pd.to_numeric(dfx[c], errors="coerce")
            dfx[c] = ser.map(lambda x: "" if pd.isna(x) else f"{x:.5f}")
    
    # Presentación: renombrar SAIDI_ENEL -> SAIDI_ENEL_REGULATORIO (solo visual)
    rename_map = {
        c: str(c).replace("SAIDI_ENEL", "SAIDI_ENEL_REGULATORIO")
        for c in dfx.columns
        if "SAIDI_ENEL" in str(c)
    }
    if rename_map:
        dfx = dfx.rename(columns=rename_map)   
        
    # Escape básico para HTML
    def _esc(x):
        if pd.isna(x):
            return ""
        s = str(x)
        s = s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        return s

    # Encabezados (usar dfx)
    headers = "".join(
        f'<th align="center" style="border:1px solid #cfcfcf; padding:6px 8px; text-align:center; vertical-align:middle; white-space:nowrap;">{c}</th>'
        for c in dfx.columns
    )
    
    # Filas (usar dfx + escape)
    rows_html = []
    for _, row in dfx.iterrows():
        tds = []
        for v in row.tolist():
            tds.append(
                f'<td align="center" style="border:1px solid #cfcfcf; padding:6px 8px; text-align:center; vertical-align:middle; white-space:nowrap;">{_esc(v)}</td>'
            )
        rows_html.append("<tr>" + "".join(tds) + "</tr>")
    body = "\n".join(rows_html)


    return f"""
    <div style="width:80%; text-align:left; margin-top:6px; margin-bottom:6px;">
      <table style="
          border-collapse:collapse;
          display:inline-table;
          width:auto;
          max-width:980px;
          table-layout:auto;
          font-family:Calibri, Arial, sans-serif;
          font-size:11pt;
        ">
        <thead>
          <tr style="background:#f2f2f2;">
            {headers}
          </tr>
        </thead>
        <tbody>
          {body}
        </tbody>
      </table>
    </div>
    """

def _safe_parse_dt_ini(df: pd.DataFrame) -> pd.Series:
    """
    Usa DT_INI si existe (aunque no lo uses en Excel). Si no existe, cae a FECHA_INICIO.
    """
    if df is None or df.empty:
        return pd.Series(dtype="datetime64[ns]")

    if "DT_INI" in df.columns:
        return pd.to_datetime(df["DT_INI"], errors="coerce")

    if "FECHA_INICIO" in df.columns:
        # dayfirst=True por default (RETIM suele venir dd/mm/yyyy)
        dt = pd.to_datetime(df["FECHA_INICIO"], errors="coerce", dayfirst=True)
        # fallback por si viene yyyy-mm-dd...
        m = dt.isna()
        if m.any():
            dt2 = pd.to_datetime(df.loc[m, "FECHA_INICIO"], errors="coerce", dayfirst=False)
            dt.loc[m] = dt2
        return dt

    return pd.Series([pd.NaT] * len(df), dtype="datetime64[ns]")

def _build_resumen_general(df_dia_p: pd.DataFrame) -> pd.DataFrame:
    """
    Resumen general del día (si df vacío, deja ceros).
    En esta versión se usa SOLO SAIDI_ENEL (min) como métrica de duración regulatoria.
    Espera columnas típicas: AV20, SAIDI_ENEL.
    """
    n = 0 if df_dia_p is None else len(df_dia_p)

    def _get(col):
        return df_dia_p[col] if (df_dia_p is not None and col in df_dia_p.columns) else None

    av20 = _get("AV20")
    saidi_enel = _get("SAIDI_ENEL")

    max_av20 = float(pd.to_numeric(av20, errors="coerce").max()) if av20 is not None and av20.notna().any() else 0.0
    max_av20 = round(max_av20, 1)
    total_saidi_enel_min = (
        float(pd.to_numeric(saidi_enel, errors="coerce").fillna(0.0).sum())
        if saidi_enel is not None
        else 0.0
    )

    out = pd.DataFrame(
        {
            "MÉTRICA": [
                "Eventos día",
                "AV20 máximo (día)",
                "SAIDI_ENEL total (min) (día)",
            ],
            "VALOR": [
                int(n),
                max_av20,
                round(float(total_saidi_enel_min), 5),
            ],
        }
    )
    return out

def _build_top3_av20_dia(df_dia_p: pd.DataFrame) -> pd.DataFrame:
    if df_dia_p is None or df_dia_p.empty:
        return pd.DataFrame(columns=["ALIM", "AV20_MAX_DIA", "N_EVENTOS_DIA"])

    if "ALIM" not in df_dia_p.columns or "AV20" not in df_dia_p.columns:
        return pd.DataFrame(columns=["ALIM", "AV20_MAX_DIA", "N_EVENTOS_DIA"])

    dfx = df_dia_p.copy()
    dfx["AV20"] = pd.to_numeric(dfx["AV20"], errors="coerce")

    g = (
        dfx.groupby("ALIM", dropna=False)
        .agg(AV20_MAX_DIA=("AV20", "max"), N_EVENTOS_DIA=("AV20", "size"))
        .reset_index()
        .sort_values(["AV20_MAX_DIA", "N_EVENTOS_DIA"], ascending=[False, False])
        .head(3)
    )
    return g


def _build_top3_saidi_enel_dia(df_dia_p: pd.DataFrame) -> pd.DataFrame:
    """
    Top 3 alimentadores por SAIDI_ENEL (min) del día.
    """
    if df_dia_p is None or df_dia_p.empty:
        return pd.DataFrame(columns=["ALIM", "SAIDI_ENEL_MIN_DIA", "N_EVENTOS_DIA"])

    if "ALIM" not in df_dia_p.columns or "SAIDI_ENEL" not in df_dia_p.columns:
        return pd.DataFrame(columns=["ALIM", "SAIDI_ENEL_MIN_DIA", "N_EVENTOS_DIA"])

    dfx = df_dia_p.copy()
    dfx["SAIDI_ENEL"] = pd.to_numeric(dfx["SAIDI_ENEL"], errors="coerce").fillna(0.0)

    g = (
        dfx.groupby("ALIM", dropna=False)
        .agg(SAIDI_ENEL_MIN_DIA=("SAIDI_ENEL", "sum"), N_EVENTOS_DIA=("SAIDI_ENEL", "size"))
        .reset_index()
        .sort_values(["SAIDI_ENEL_MIN_DIA", "N_EVENTOS_DIA"], ascending=[False, False])
        .head(3)
    )

    # Presentación: minutos enteros
    g["SAIDI_ENEL_MIN_DIA"] = g["SAIDI_ENEL_MIN_DIA"].round(5)
    g["N_EVENTOS_DIA"] = g["N_EVENTOS_DIA"].astype(int)
    return g


def _build_reiterados_ventana(df_30d_p: pd.DataFrame) -> pd.DataFrame:
    """
    Reiterados en ventana móvil (por ALIM):
      - EVENTOS_30D
      - SAIDI_ENEL_30D (min)
      - AV20_30D (acumulado)
    """
    if df_30d_p is None or df_30d_p.empty:
        return pd.DataFrame(columns=["ALIM", "EVENTOS_30D", "SAIDI_ENEL_30D", "AV20_30D"])

    if "ALIM" not in df_30d_p.columns:
        return pd.DataFrame(columns=["ALIM", "EVENTOS_30D", "SAIDI_ENEL_30D", "AV20_30D"])

    dfx = df_30d_p.copy()

    # AV20 acumulado (ventana)
    if "AV20" in dfx.columns:
        dfx["AV20"] = pd.to_numeric(dfx["AV20"], errors="coerce").fillna(0.0)
    else:
        dfx["AV20"] = 0.0

    # SAIDI_ENEL en minutos (ventana)
    # (asumimos que SAIDI_ENEL ya viene en minutos)
    if "SAIDI_ENEL" in dfx.columns:
        dfx["SAIDI_ENEL"] = pd.to_numeric(dfx["SAIDI_ENEL"], errors="coerce").fillna(0.0)
    else:
        dfx["SAIDI_ENEL"] = 0.0

    g = (
        dfx.groupby("ALIM", dropna=False)
        .agg(
            EVENTOS_30D=("ALIM", "size"),
            SAIDI_ENEL_30D=("SAIDI_ENEL", "sum"),  # minutos
            AV20_30D=("AV20", "sum"),              # acumulado
        )
        .reset_index()
        .sort_values(["EVENTOS_30D", "SAIDI_ENEL_30D", "AV20_30D"], ascending=[False, False, False])
    )

    # Opcional: si quieres enteros “limpios”
    g["EVENTOS_30D"] = g["EVENTOS_30D"].astype(int)
    g["SAIDI_ENEL_30D"] = g["SAIDI_ENEL_30D"].round(5)
    g["AV20_30D"] = g["AV20_30D"].round(1)

    return g


def construir_html_correo(
    *,
    fecha_obj: pd.Timestamp,
    df_dia_p: pd.DataFrame,
    df_30d_p: pd.DataFrame,
    top3_av20_dia: pd.DataFrame,
    top3_saidi_enel_dia: pd.DataFrame,
    reiterados_30d: pd.DataFrame,
    lookback_reiterados_dias: int,
    max_rows_mail: int = 10,
) -> str:
    """
    Reglas:
    - 0 fallas: no top3 día, no detalle día. Texto "sin eventos", pero se mantiene ventana móvil.
    - 1 falla: solo una tabla (detalle día, 1 fila) + ventana móvil. No top3 día.
    - 2+ fallas: formato actual (top3 + detalle día) + ventana móvil.
    """
    n_dia = 0 if df_dia_p is None else len(df_dia_p)

    f_ini = (fecha_obj - pd.Timedelta(days=2)).normalize() if fecha_obj.normalize().weekday() == 6 else fecha_obj.normalize()
    fstr = f"{f_ini.strftime('%Y-%m-%d')} a {fecha_obj.strftime('%Y-%m-%d')}" if f_ini != fecha_obj.normalize() else fecha_obj.strftime("%Y-%m-%d")

    html = []
    html.append("<html><body style='font-family:Calibri, Arial, sans-serif; font-size:11pt;'>")
    html.append("<p>Estimados/as,</p>")
    # Caso 0 fallas: texto explícito
    if n_dia == 0:
        html.append(
            f"<p><b>No se registraron eventos asociados a vegetación</b> durante el día de ayer.<p>" #"<b>{fstr}</b>. "
            f"De igual forma, se mantiene el análisis de ventana móvil (últimos <b>{lookback_reiterados_dias}</b> días para respectivas gestiones).</p>"
        )

    # Encabezado del día (solo si hay 1 o más fallas)
    if n_dia >= 1:
        html.append(f"<p>Comparto el resumen diario de eventos MT relacionados con vegetación correspondiente al día <b>{fstr}</b>.</p>")
        html.append("<p>Se consideran las métricas asociadas (AV20 y SAIDI_ENEL en minutos), con foco en apoyar la priorización y gestión de podas.</p>")

    # Caso 2+ fallas: Top3 día
    if n_dia >= 2:
        html.append("<h3 style='margin-bottom:6px;'>Top alimentadores por AV20 (día)</h3>")
        html.append(_df_to_html_table(top3_av20_dia))

        html.append("<h3 style='margin-bottom:6px; margin-top:14px;'>Top alimentadores por SAIDI_ENEL (min) (día)</h3>")
        html.append(_df_to_html_table(top3_saidi_enel_dia))

    # Detalle del día (solo si hay 1 o más)
    if n_dia >= 1:
        # En caso 1 falla: esta es la única tabla del día (lo demás es texto y la ventana móvil)
        html.append(f"<h3 style='margin-bottom:6px; margin-top:14px;'>Detalle de fallas del día ({fstr})</h3>")
        
        df_detalle = df_dia_p.copy()
        if "ALIM" not in df_detalle.columns:
            df_detalle["ALIM"] = ""
        
        if "DURACION [MIN]" in df_detalle.columns:
            df_detalle["DURACION AFECTACION [MIN]"] = df_detalle["DURACION [MIN]"]
        elif "DURACION" in df_detalle.columns:
            df_detalle["DURACION AFECTACION [MIN]"] = df_detalle["DURACION"]
        else:
            df_detalle["DURACION AFECTACION [MIN]"] = ""
        
        html.append(
            _df_to_html_table(
                df_detalle,
                cols=["CUADRILLA", "IDA", "ALIM", "DURACION AFECTACION [MIN]", "AV20", "SAIDI_ENEL"],
                max_rows=max_rows_mail,
            )
        )

        # html.append(
        #     _df_to_html_table(
        #         df_dia_p,
        #         cols=["CUADRILLA", "IDA", "DURACION AFECTACION [MIN]", "AV20", "SAIDI_ENEL"],
        #         max_rows=max_rows_mail,
        #     )
        # )

    # Ventana móvil SIEMPRE (0, 1 o 2+)
    html.append(f"<h3 style='margin-bottom:6px; margin-top:14px;'>Top 10 Alimentadores, ventana móvil (últimos {lookback_reiterados_dias} días), valores acumulados. </h3>")
    if reiterados_30d is None or reiterados_30d.empty:
        html.append("<p>No se identifican reiteraciones en la ventana móvil.</p>")
    else:
        max_rows_vm = 10 
        html.append(
            _df_to_html_table(
                reiterados_30d,
                cols=["ALIM", "EVENTOS_30D", "SAIDI_ENEL_30D", "AV20_30D"],
                max_rows=max_rows_vm,
            )
        )
        
    html.append(
        "<p style='margin-top:14px;'>"
        "Carpeta SharePoint (archivos diarios): "
        "<a href='https://enelcom-my.sharepoint.com/:f:/g/personal/claudio_madrid_external_enel_com/IgA3J0-YII_gTJOOl5Lvm0ygAdWhjwn9ABAKWIVZROLuDE4?e=VNIUQ4' "
        "style='color:#0563C1; text-decoration:underline;'>"
        "Abrir carpeta</a>"
        "</p>"
    )
    html.append("<p style='margin-top:14px;'>Saludos,</p>")
    html.append("{{OUTLOOK_SIGNATURE}}")
    html.append("</body></html>")

    return "\n".join(html)


def generar_excel_diario(
    *,
    fecha_obj: pd.Timestamp,
    out_dir: str,
    lookback_reiterados_dias: int = 30,
    include_eventos_30d: bool = True,
    max_rows_mail: int = 40,
) -> tuple[str, str, pd.DataFrame]:
    """
    Genera Excel final y HTML del correo.
    Retorna: (path_excel_final, html_correo, df_dia_p)

    Importante: NO genera Excel intermedio (usa payload de podas.run).
    """
    os.makedirs(out_dir, exist_ok=True)

    # -------------------------
    # 1) Extraer SOLO ventana móvil (lookback_reiterados_dias)
    # -------------------------
    start_lb = fecha_obj - timedelta(days=lookback_reiterados_dias - 1)

    payload = podas.run(
        lookback="1m",  # se ignora si pasas start/end
        start_date=start_lb.strftime("%Y-%m-%d"),
        end_date=fecha_obj.strftime("%Y-%m-%d"),
        export_excel=False,
        return_payload=True,
    )
    df_lb = payload["df_eventos_fmt"].copy()

    # -------------------------
    # 2) Derivar día y 7 días desde df_lb (usando fecha)
    # -------------------------
    dt_ini = _safe_parse_dt_ini(df_lb)
    df_lb = df_lb.copy()
    df_lb["_DT_INI"] = dt_ini

    ini_dia = pd.Timestamp(fecha_obj).normalize()
    fin_dia_exc = ini_dia + pd.Timedelta(days=1)
    # Si fecha_obj es domingo (lunes se ejecuta con fecha_obj=domingo), considerar viernes-sábado-domingo
    if ini_dia.weekday() == 6:  # 0=lunes, ..., 6=domingo
        ini_dia = ini_dia - pd.Timedelta(days=2)  # viernes
        
    ini_7 = ini_dia - pd.Timedelta(days=6)
    fin_7_exc = fin_dia_exc

    df_dia = df_lb.loc[(df_lb["_DT_INI"] >= ini_dia) & (df_lb["_DT_INI"] < fin_dia_exc)].drop(columns=["_DT_INI"], errors="ignore").copy()
    df_7d = df_lb.loc[(df_lb["_DT_INI"] >= ini_7) & (df_lb["_DT_INI"] < fin_7_exc)].drop(columns=["_DT_INI"], errors="ignore").copy()
    df_30d = df_lb.drop(columns=["_DT_INI"], errors="ignore").copy()

    # -------------------------
    # 3) Preparar DataFrames (sin transformaciones adicionales)
    # -------------------------
    df_dia_p = df_dia
    df_7d_p = df_7d
    df_30d_p = df_30d

    n_dia = 0 if df_dia_p is None else len(df_dia_p)

    # -------------------------
    # 4) Construir salidas (resumen/top3/reiterados)
    # -------------------------
    df_resumen = _build_resumen_general(df_dia_p)
    top3_av20_dia = _build_top3_av20_dia(df_dia_p)
    top3_saidi_enel_dia = _build_top3_saidi_enel_dia(df_dia_p)
    reiterados_30d = _build_reiterados_ventana(df_30d_p)

    # -------------------------
    # 5) Construir HTML (según reglas 0/1/2+)
    # -------------------------
    html = construir_html_correo(
        fecha_obj=fecha_obj,
        df_dia_p=df_dia_p,
        df_30d_p=df_30d_p,
        top3_av20_dia=top3_av20_dia,
        top3_saidi_enel_dia=top3_saidi_enel_dia,
        reiterados_30d=reiterados_30d,
        lookback_reiterados_dias=lookback_reiterados_dias,
        max_rows_mail=max_rows_mail,
    )

    # -------------------------
    # 6) Excel final (según reglas)
    #    - 0 fallas: resumen_dia + eventos_7d + reiterados_30d
    #    - 1 falla: excel completo (todo)
    #    - 2+ fallas: formato actual (todo)
    # -------------------------
    ymd = fecha_obj.strftime("%Y-%m-%d")
    out_final = os.path.join(out_dir, f"EVENTOS_VEGETACION_{ymd}.xlsx")

    # Nombres hojas detalle (usa df_*_p para mantener consistencia)
    df_eventos_dia_out = df_dia_p if df_dia_p is not None else pd.DataFrame()
    df_eventos_7d_out = df_7d_p if df_7d_p is not None else pd.DataFrame()
    df_eventos_30d_out = df_30d_p if df_30d_p is not None else pd.DataFrame()

    with pd.ExcelWriter(out_final, engine="xlsxwriter") as writer:
        workbook = writer.book

        # Hoja única de resumen (siempre)
        ws = workbook.add_worksheet("resumen_dia")
        writer.sheets["resumen_dia"] = ws

        fmt_title = workbook.add_format({"bold": True, "font_size": 12})
        fmt_note = workbook.add_format({"italic": True, "font_size": 10, "font_color": "#666666"})

        row = 0
        ws.write(row, 0, "1) Resumen general", fmt_title)
        row += 1
        df_resumen.to_excel(writer, sheet_name="resumen_dia", startrow=row, startcol=0, index=False)
        row += len(df_resumen) + 3

        if n_dia == 0:
            ws.write(
                row,
                0,
                f"Nota: Sin eventos del día. Se mantiene ventana móvil ({lookback_reiterados_dias} días) para gestión.",
                fmt_note,
            )
        else:
            # Para 1 falla: en Excel “todo” (incluye top3), por lo tanto se mantienen.
            ws.write(row, 0, "2) Top 3 alimentadores por AV20 (día)", fmt_title)
            row += 1
            top3_av20_dia.to_excel(writer, sheet_name="resumen_dia", startrow=row, startcol=0, index=False)
            row += len(top3_av20_dia) + 3

            ws.write(row, 0, "3) Top 3 alimentadores por SAIDI_ENEL (min) (día)", fmt_title)
            row += 1
            top3_saidi_enel_dia.to_excel(writer, sheet_name="resumen_dia", startrow=row, startcol=0, index=False)

        # Hojas condicionales
        if n_dia == 0:
            df_eventos_7d_out.to_excel(writer, sheet_name="eventos_7d", index=False)
            reiterados_30d.to_excel(writer, sheet_name="reiterados_30d", index=False)
        else:
            df_eventos_dia_out.to_excel(writer, sheet_name="eventos_dia", index=False)
            df_eventos_7d_out.to_excel(writer, sheet_name="eventos_7d", index=False)

            if include_eventos_30d:
                df_eventos_30d_out.to_excel(writer, sheet_name="eventos_30d", index=False)

            reiterados_30d.to_excel(writer, sheet_name="reiterados_30d", index=False)

    return out_final, html, df_dia_p, df_30d_p

def _enviar_outlook(
    *,
    to: str,
    subject: str,
    html_body: str,
    attachments: list[str] | None = None,
    modo: str = "borrador",
):
    """
    modo: "borrador" | "enviar"
    """
    import win32com.client  # noqa

    outlook = win32com.client.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)

    mail.To = to
    mail.Subject = subject
    # Inserta firma fija (si el marcador no existe, la agrega al final)
    if "{{OUTLOOK_SIGNATURE}}" in html_body:
        html_body = html_body.replace("{{OUTLOOK_SIGNATURE}}", FIRMA_HTML)
    else:
        html_body = html_body + FIRMA_HTML
    
    mail.HTMLBody = html_body

    for p in (attachments or []):
        if p and os.path.exists(p):
            mail.Attachments.Add(os.path.abspath(p))

    if modo.lower() == "enviar":
        mail.Send()
    else:
        mail.Save()  # queda en borradores


def main():
    parser = argparse.ArgumentParser(description="Correo diario de eventos MT relacionados con vegetación.")
    # parser.add_argument("--to", type=str, required=True, help="Destinatarios; separados por ';'")
    # parser.add_argument("--modo", type=str, default="borrador", choices=["borrador", "enviar", "solo_excel"])
    parser.add_argument("--to", type=str, default=None, help="Destinatarios; separados por ';' (si no se indica, usa DEFAULT_TO).")
    parser.add_argument("--modo", type=str, default=DEFAULT_MODO, choices=["borrador", "enviar", "solo_excel"])
    parser.add_argument("--fecha", type=str, default=None, help="Fecha objetivo YYYY-MM-DD (si no, usa ayer).")
    parser.add_argument("--lookback_reiterados_dias", type=int, default=30)
    parser.add_argument("--include_eventos_30d", type=str, default="true", choices=["true", "false"])
    parser.add_argument("--out_dir", type=str, default=OUT_DIR_CORREO)
    parser.add_argument("--max_rows_mail", type=int, default=40)
    # Repositorio histórico
    parser.add_argument("--update_repo", type=str, default="true", choices=["true", "false"],
                        help="Actualizar repositorio histórico (00_repositorio_2025_2026.xlsx).")
    parser.add_argument("--repo_path", type=str, default=None,
                        help="Ruta Excel repositorio. Si no se indica, usa <out_dir>/00_repositorio_2025_2026.xlsx")
    parser.add_argument("--repo_sheet", type=str, default=None,
                        help="Nombre de hoja principal del repositorio (por defecto detecta/retim_eventos_fmt).")
    parser.add_argument("--repo_backup", type=str, default="false", choices=["true", "false"],
                        help="Crear backup .bak_YYYYMMDD_HHMMSS.xlsx antes de sobreescribir el repositorio.")

    args = parser.parse_args()
    # Si se ejecuta sin argumentos (doble click), usar defaults
    if not args.to:
        args.to = DEFAULT_TO
    # Fecha objetivo: si no se pasa, usar AYER
    if args.fecha:
        fecha_obj = pd.Timestamp(args.fecha).normalize()
    else:
        # ayer
        fecha_obj = (pd.Timestamp.now().normalize() - pd.Timedelta(days=1))

    include_eventos_30d = (args.include_eventos_30d.lower() == "true")

    excel_path, html, df_dia_p, df_30d_p = generar_excel_diario(
        fecha_obj=fecha_obj,
        out_dir=args.out_dir,
        lookback_reiterados_dias=int(args.lookback_reiterados_dias),
        include_eventos_30d=include_eventos_30d,
        max_rows_mail=int(args.max_rows_mail),
    )
    # -------------------------
    # Repositorio histórico (upsert + FRECUENCIA acumulada)
    # -------------------------
    update_repo = (args.update_repo.lower() == "true")
    repo_backup = (args.repo_backup.lower() == "true")
    repo_path = args.repo_path or os.path.join(args.out_dir, repo_veg.DEFAULT_REPO_FILENAME)
    
    if update_repo:
        try:
            # Se usa df_30d_p (ventana de 30 días) para capturar también eventos retroactivos
            # o de días donde el script no corrió. El upsert por IDA evita duplicados.
            if df_30d_p is not None and not df_30d_p.empty:
                rep_res = repo_veg.actualizar_repositorio_excel(
                    repo_path=repo_path,
                    df_nuevos=df_30d_p,
                    sheet_name=args.repo_sheet,
                    backup=repo_backup,
                )
                print(
                    f"[OK] Repositorio actualizado: {os.path.basename(rep_res['repo_path'])} | "
                    f"+{rep_res['n_insertados']} insertados, {rep_res['n_actualizados']} actualizados | "
                    f"total={rep_res['n_total']}"
                )
            else:
                print("[INFO] Repositorio: sin eventos en la ventana de 30 dias -> no se actualiza.")
        except Exception as e:
            print(f"[WARN] No se pudo actualizar repositorio: {e}")

    # Asunto usa fecha del día anterior (fecha_obj-1) según tu diseño original
    if fecha_obj.weekday() == 6:  # domingo => lunes al ejecutar con "ayer"
        subject_date = f"{(fecha_obj - pd.Timedelta(days=2)).strftime('%Y-%m-%d')} a {fecha_obj.strftime('%Y-%m-%d')}"
    else:
        subject_date = fecha_obj.strftime("%Y-%m-%d")
    
    subject = f"EVENTOS MT RELACIONADOS CON VEGETACIÓN – Resumen diario ({subject_date})"

    if args.modo == "solo_excel":
        print(f"[OK] Excel generado: {excel_path}")
        return

    _enviar_outlook(
        to=args.to,
        subject=subject,
        html_body=html,
        attachments=[excel_path, repo_path],
        modo=args.modo,
    )

    n_dia = 0 if df_dia_p is None else len(df_dia_p)
    print(f"[OK] Correo listo (modo={args.modo}) | eventos_dia={n_dia} | adjunto={excel_path}")
    # Si se ejecutó por doble click (sin argumentos), evita que la ventana se cierre de inmediato
    # if len(sys.argv) == 1:
    #     input("Listo. Presione Enter para cerrar...")


if __name__ == "__main__":
    main()
