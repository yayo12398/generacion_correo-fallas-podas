# Correo Diario Vegetación — Documentación

Sistema de reporte diario automático de fallas MT asociadas a vegetación (podas) para Enel Distribución Chile.

---

## Archivos del proyecto

| Archivo | Rol |
|---|---|
| `podas.py` | Extracción desde MySQL, transformaciones y formateo del DataFrame de eventos |
| `correo_diario_vegetacion.py` | Orquestador: llama a `podas.py`, genera Excel, construye HTML, envía por Outlook |
| `repositorio_vegetacion.py` | Mantiene el Excel maestro histórico con upsert incremental por IDA |
| `run_correo_diario_vegetacion.bat` | Lanzador de doble clic (sin argumentos, usa defaults) |

---

## Uso por línea de comandos

### Correo diario (uso normal)

```bat
# Doble clic en el .bat — equivale a:
py .\correo_diario_vegetacion.py

# Modo borrador (para revisar antes de enviar):
py .\correo_diario_vegetacion.py --modo borrador

# Envío directo:
py .\correo_diario_vegetacion.py --modo enviar

# Solo generar Excel sin abrir Outlook:
py .\correo_diario_vegetacion.py --modo solo_excel

# Fecha específica (si no se indica, usa ayer):
py .\correo_diario_vegetacion.py --fecha 2026-05-10

# Destinatarios personalizados:
py .\correo_diario_vegetacion.py --to "a@enel.com; b@enel.com"

# Ventana móvil de 60 días en vez de 30:
py .\correo_diario_vegetacion.py --lookback_reiterados_dias 60
```

### Extracción directa (sin correo)

```bat
# Últimos 7 días (por defecto):
py .\podas.py

# Ventana específica:
py .\podas.py --lookback 14d
py .\podas.py --lookback 1m
py .\podas.py --start-date 2026-04-01 --end-date 2026-04-30
```

---

## Flujo completo de ejecución

```
.bat / CLI
    │
    ▼
correo_diario_vegetacion.py  →  main()
    │
    ├─ generar_excel_diario(fecha_obj, lookback_reiterados_dias=30)
    │       │
    │       ├─ podas.run(start_date=fecha-30d, end_date=fecha)
    │       │       │
    │       │       ├─ MySQL: retim_eventos  (filtro fecha + keywords OBS_CC_1)
    │       │       ├─ MySQL: numerador_retim (por IDA)
    │       │       ├─ build_eventos_fmt()   (split SSEE/ALIM, extrae CUADRILLA, convierte DURACION)
    │       │       ├─ merge numerador       (agrega AV20, SAIDI_ENEL, SAIDI, COMUNAS)
    │       │       ├─ build_dedup_eventos() (fusiona duplicados de sistema)
    │       │       └─ FRECUENCIA            (conteo por alimentador, sobre eventos deduplicados)
    │       │
    │       ├─ Derivar df_dia / df_7d / df_30d  (filtros de fecha sobre df_lb)
    │       ├─ EVENTOS_VEGETACION_YYYY-MM-DD.xlsx
    │       │       Hojas: resumen_dia | eventos_dia | eventos_7d | [eventos_30d] | reiterados_30d
    │       └─ construir_html_correo()  (reglas 0 / 1 / 2+ fallas)
    │
    ├─ repositorio_vegetacion.actualizar_repositorio_excel(df_30d_p)
    │       │
    │       ├─ Upsert por IDA sobre 00_repositorio_2025_2026.xlsx
    │       ├─ Recalcula FRECUENCIA histórica
    │       └─ Backup condicional (solo si hubo cambios)
    │
    └─ _enviar_outlook(modo=borrador|enviar)
```

---

## Salidas en disco

| Carpeta | Archivo | Descripción |
|---|---|---|
| `salidas_correo_vegetacion/` | `EVENTOS_VEGETACION_YYYY-MM-DD.xlsx` | Excel diario con resumen y detalle |
| `salidas_correo_vegetacion/` | `00_repositorio_2025_2026.xlsx` | Repositorio histórico acumulado |
| `salidas_sql_fallas_vegetacion/` | `podas_YYYYMMDD_HHMM.xlsx` | Salida directa de `podas.py` (uso manual) |

---

## Estructura del Excel diario

| Hoja | Contenido | Condición |
|---|---|---|
| `resumen_dia` | KPIs del día: n° eventos, AV20 máx, SAIDI total; top 3 AV20 y SAIDI | Siempre |
| `eventos_dia` | Detalle fila a fila del día | Solo si n_dia ≥ 1 |
| `eventos_7d` | Eventos de los últimos 7 días | Siempre |
| `eventos_30d` | Eventos de la ventana móvil completa (30 días) | Configurable |
| `reiterados_30d` | Alimentadores con más fallas en la ventana móvil | Siempre |

---

## Lógica del correo HTML

| Eventos del día | Contenido enviado |
|---|---|
| 0 fallas | Texto "sin eventos" + tabla ventana móvil 30d |
| 1 falla | Párrafo intro + tabla detalle (1 fila) + ventana móvil |
| 2+ fallas | Párrafo intro + Top 3 AV20 + Top 3 SAIDI_ENEL + detalle + ventana móvil |

---

## Columnas del DataFrame de eventos (`df_eventos_fmt`)

| Columna | Tipo | Descripción |
|---|---|---|
| `CUADRILLA` | str | Código(s) de cuadrilla extraídos de OBS_CC_1 (`DF############`) |
| `IDA` | str | ID del evento. Con duplicados de sistema: varios IDA unidos con `";"` |
| `FECHA_INICIO` | str | Fecha/hora inicio del evento (formato original de RETIM) |
| `FECHA_FIN` | str | Fecha/hora fin del evento |
| `DURACION [MIN]` | float | Duración en minutos (convertida de HH:MM:SS). Con dedup: suma de los eventos fusionados |
| `CAUSA_INTERR` | str | Causa de la interrupción |
| `ORIGEN` | str | Origen del evento |
| `CODIGO_SSEE` | str | Código de la subestación |
| `SSEE` | str | Nombre de la subestación |
| `CODIGO_ALIM` | str | Código del alimentador |
| `ALIM` | str | Nombre del alimentador |
| `FRECUENCIA` | int | N° de fallas del mismo alimentador en el período (recalculada tras dedup) |
| `AV20` | float | Clientes × minutos / 1000 (redondeado 1 decimal). Con dedup: suma |
| `SAIDI_ENEL` | float | SAIDI regulatorio en minutos. Con dedup: suma |
| `SAIDI` | str | SAIDI por comuna en horas (`"COMUNA: 0.123h; ..."`) |
| `COMUNAS` | str | Comunas afectadas (separadas por `"; "`) |
| `CENTRO_MANTENIMIENTO` | str | Centro(s) de mantenimiento responsable |
| `OBS_CC_1` | str | Observación original del Centro de Control |
| `DT_INI` | datetime | FECHA_INICIO parseada a datetime (auxiliar, sin timezone) |

---

## Deduplicación de eventos de sistema

El sistema RETIM puede registrar la misma falla física múltiples veces. La función `build_dedup_eventos()` en `podas.py` los fusiona automáticamente. El repositorio aplica la misma lógica mediante `_dedup_df()` en `repositorio_vegetacion.py`.

**Criterio 1 (principal):** Mismo código `CUADRILLA` (ej. `DF123456789012`) → mismo incidente.  
**Criterio 2 (fallback):** `CUADRILLA` vacío + mismo texto exacto en `OBS_CC_1` → mismo incidente.

### En `podas.py` (`build_dedup_eventos`) — eventos frescos de MySQL

**Al fusionar N eventos en 1:**
- `IDA` → todos los IDA originales unidos con `";"`
- `FECHA_INICIO` → la más antigua del grupo
- `FECHA_FIN` → la más reciente del grupo
- `DURACION [MIN]`, `AV20`, `SAIDI_ENEL` → suma
- `SAIDI` → concatenación de strings únicos
- Resto de columnas → del evento representativo (el más antiguo)

### En `repositorio_vegetacion.py` (`_dedup_df` / `_merge_evento_grupo`) — repositorio histórico

El repositorio puede contener filas que ya son el resultado de fusiones previas (el IDA ya tiene la forma `"IDA1;IDA2"`). Por eso la lógica es distinta para evitar doble conteo:

**Al fusionar N filas del repositorio en 1:**
- `IDA` → se descomponen **todos** los sub-IDs (separando por `";"`), se deduplican y se ordenan. Nunca se repite un sub-ID.
- Fila representativa → la que ya tiene **más sub-IDs** (la más completa); en empate, la más antigua.
- `FECHA_INICIO` → la más antigua del grupo.
- `FECHA_FIN` → la más reciente del grupo.
- `SAIDI` → concatenación de strings únicos.
- Métricas numéricas (`DURACION`, `AV20`, `SAIDI_ENEL`) → **no se suman**; se toman de la fila representativa (ya contienen los totales correctos).

---

## Repositorio histórico (`00_repositorio_2025_2026.xlsx`)

- **Hoja principal:** `retim_eventos_fmt`
- **Clave:** columna `IDA`
- **Lógica de actualización:** upsert diario con la ventana de 30 días (`df_30d_p`)
  - IDA nuevo → INSERT
  - IDA existente → UPDATE (excepto columna `FRECUENCIA`)
  - `FRECUENCIA` siempre recalculada sobre el repositorio completo
- **Deduplicación interna:** `_dedup_df()` se aplica tras el upsert para fusionar eventos duplicados que puedan coexistir en el repo
- **Backup:** automático en `*.bak_YYYYMMDD_HHMMSS.xlsx` solo cuando hay cambios

---

## Base de datos MySQL

- **Host:** definido en `MYSQL_HOST` (servidor interno, requiere VPN corporativa)
- **BD:** `qv_server`
- **Tablas:** `retim_eventos`, `numerador_retim`
- **Credenciales:** variables de entorno `MYSQL_HOST`, `MYSQL_USER`, `MYSQL_PASS` (con fallback a valores por defecto)

---

## Filtro de eventos de vegetación

Los eventos se filtran por palabras clave en la columna `OBS_CC_1`:

```python
KEYWORDS_OBS_CC1 = [
    "poda", "árbol", "ramas", "vegetación", "gancho",
    "arbol", "arboles", "palmera", "arbusto", "palmeras",
    "rbol", "rboles",
]
```

Para modificar el criterio: editar la lista `KEYWORDS_OBS_CC1` en `podas.py`.

---

## Dependencias

```
pip install pandas sqlalchemy pymysql xlsxwriter openpyxl pywin32
```

| Paquete | Uso |
|---|---|
| `pandas` | Manipulación de datos |
| `sqlalchemy` + `pymysql` | Conexión MySQL |
| `xlsxwriter` | Escritura de Excel con formato (archivos nuevos) |
| `openpyxl` | Lectura y reescritura del repositorio histórico |
| `pywin32` | Control de Outlook para envío de correos |
