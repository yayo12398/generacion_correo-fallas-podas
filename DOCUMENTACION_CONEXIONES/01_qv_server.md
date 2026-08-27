# Conexión `qv_server` — tablas en uso

Engine único (`create_engine(ENGINE_URL)`, `podas.py:550`), base **`qv_server`**, charset `utf8mb4`.
Credenciales por variables de entorno con fallback (`podas.py:57-60`) — no reproducidas aquí.

> Los **tipos** listados son inferidos del uso en el código (parseos, casts, operaciones). Para tipos
> exactos e índices reales, correr la sonda descrita en el README.

---

## Tabla `retim_eventos`

**Propósito:** registro maestro de eventos/interrupciones MT del sistema RETIM. Es la tabla de entrada
del pipeline: se filtra por rango de fecha (sobre `FECHA_INICIO`) y por palabras clave de vegetación en
`OBS_CC_1`.

- **Filas aprox · tamaño · índices:** _(pendiente de introspección en vivo)_
- **Uso:** `podas.run()` — consulta `SELECT` en `podas.py:556-570`; filtro de fecha/texto en
  `podas.py:576-598`; los IDA resultantes propagan el filtro a `numerador_retim`.

**Consulta típica (`podas.py:556`):**
```sql
SELECT IDA, FECHA_INICIO, FECHA_FIN, DURACION, CAUSA_INTERR, ORIGEN,
       SSEE, LINEA, OBS_CC_1,
       (COALESCE(STR_TO_DATE(FECHA_INICIO,'%d/%m/%Y %H:%i:%s'),
                 STR_TO_DATE(FECHA_INICIO,'%d/%m/%Y'))) AS DT_INI
FROM qv_server.retim_eventos
WHERE (<DT_EVENTOS>) >= :start AND (<DT_EVENTOS>) < :end
```

**Columnas (las que el motor consume):**

| Columna | Tipo (inferido) | Descripción / uso |
|---|---|---|
| `IDA` | str/int | ✅ ID del evento. Clave de merge con `numerador_retim` y de upsert en el repositorio. |
| `FECHA_INICIO` | str (`dd/mm/yyyy [hh:mm:ss]`) | ✅ Fecha/hora inicio. Parseada con `STR_TO_DATE` en SQL y `parse_retim_fecha_series` en pandas; base del filtro de rango. |
| `FECHA_FIN` | str | ✅ Fecha/hora fin del evento. |
| `DURACION` | str (`HH:MM:SS`) | ✅ Convertida a minutos (`DURACION [MIN]`) vía `pd.to_timedelta` en `build_eventos_fmt` (`podas.py:293`). |
| `CAUSA_INTERR` | str | ✅ Causa de la interrupción (se arrastra al Excel/correo). |
| `ORIGEN` | str | ✅ Origen del evento. |
| `SSEE` | str (`CÓDIGO+NOMBRE`) | ✅ Se separa en `CODIGO_SSEE` + `SSEE` con `split_codigo_nombre` (`podas.py:272`). |
| `LINEA` | str (`CÓDIGO+NOMBRE`) | ✅ Se separa en `CODIGO_ALIM` + `ALIM`; la columna `LINEA` se elimina tras el split (`podas.py:278-284`). |
| `OBS_CC_1` | str | ✅ Observación del Centro de Control. Doble uso: filtro por keywords de vegetación (`find_matches`) y extracción de `CUADRILLA` (`DF`+12 dígitos, `extract_cuadrillas`). |
| `DT_INI` | — (calculada en SQL) | Alias derivado en la consulta (no es columna física); fallback de filtro de fecha. No se exporta. |

> **Solo se leen estas 9 columnas** (SELECT acotado). Cualquier otra columna de `retim_eventos` existe
> en la BD pero **no la consume** el pipeline.

---

## Tabla `numerador_retim`

**Propósito:** detalle numérico por evento/comuna (clientes afectados, duración, SAIDI). Alimenta las
métricas agregadas por IDA: AV20, SAIDI por comuna, SAIDI_ENEL, comunas y centro de mantenimiento.

- **Filas aprox · tamaño · índices:** _(pendiente de introspección en vivo)_
- **Uso:** `podas.run()` la trae filtrada por los IDA de eventos de vegetación
  (`read_sql_in_chunks`, `podas.py:625-630`); se agrega en `build_numerador_resumen` (`podas.py:325`).

**Consulta típica (`podas.py:625`):**
```sql
SELECT *
FROM qv_server.numerador_retim
WHERE IDA IN :ids        -- bindparam expanding, en chunks de 1000
```

> Trae `SELECT *`, pero el código solo **consume** las columnas siguientes. Un SELECT acotado a estas
> reduciría el tráfico:

| Columna | Tipo (inferido) | Descripción / uso |
|---|---|---|
| `IDA` | str/int | ✅ Clave de agrupación y de merge con eventos. |
| `MAYOR3M` *o* `MAYOR3MIN` | int (0/1) | ✅ Condición de filtro: solo filas `== 1` entran al cálculo. Se usa la que exista (`podas.py:338`). |
| `CLIENTES` | numérico | ✅ Clientes afectados; factor de `AV20_PARCIAL = CLIENTES * DURACION_MIN`. |
| `DURACION_MIN` | numérico | ✅ Duración en minutos; factor de `AV20_PARCIAL`. |
| `SAIDI_ENEL` | numérico | ✅ SAIDI regulatorio; se suma por IDA (`SAIDI_ENEL_PARCIAL`). |
| `NOMBRE_COMUNA` | str | ✅ Agrupación por comuna para el string SAIDI y lista de `COMUNAS`. |
| `CLIENTES_COMUNA` | numérico | ✅ Denominador del SAIDI por comuna: `(AV20_COMUNA / CLIENTES_COMUNA) / 60` → horas. |
| `CENTRO_MANTENIMIENTO` | str | ✅ Centro(s) de mantenimiento; unidos únicos por IDA. |

**Reglas de derivación (en `build_numerador_resumen`):**
- Solo se consideran filas con `MAYOR3M/MAYOR3MIN == 1`.
- `AV20` (a nivel evento) = `sum(CLIENTES * DURACION_MIN)` por IDA; luego en `run` se divide `/1000` y
  se redondea a 1 decimal antes del dedup (`podas.py:646`).
- `SAIDI` (string) por comuna = `(AV20_comuna / CLIENTES_COMUNA) / 60` en horas, formato `"COMUNA: 0.123h; …"`.
- `COMUNAS` y `CENTRO_MANTENIMIENTO` = valores únicos unidos con `"; "` preservando orden.
