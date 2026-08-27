# Documentación de conexiones y datos — Correo Podas

Referencia de **qué bases de datos consulta** el aplicativo, **con qué tablas y columnas**, y **para
qué**. Sirve de mapa para mantener el proyecto (extracción de fallas MT asociadas a vegetación / podas
para Enel Distribución Chile).

> **Sin credenciales.** Este documento describe solo estructura y uso. Las credenciales viven en
> **variables de entorno** (`MYSQL_HOST`, `MYSQL_USER`, `MYSQL_PASS`) con valores de fallback definidos
> en `podas.py`. No copiar host/usuario/clave aquí — la carpeta se versiona.

> **Nota de origen del esquema.** Las columnas y tablas de esta doc se derivaron del **uso real en el
> código** (consultas `SELECT` y accesos a columnas), no de una introspección en vivo: la sonda contra
> la BD requiere VPN corporativa y aprobación de lectura a producción. Para obtener tipos/índices/filas
> reales, ver [«Cómo introspectar el esquema real»](#cómo-introspectar-el-esquema-real) al final.

---

## Cómo se definen las conexiones

El proyecto usa **una sola conexión**, un engine de SQLAlchemy sobre PyMySQL, definido en `podas.py`
(sección `2) CREDENCIALES MYSQL`).

| Engine / URL | Clave de config | Base de datos | Estado |
|---|---|---|---|
| `create_engine(ENGINE_URL)` en `podas.py:550` | env `MYSQL_HOST` / `MYSQL_USER` / `MYSQL_PASS` (fallback en `podas.py:57-59`) | `qv_server` | **En uso** |

**Atributos comunes de la conexión:**
- Driver: `mysql+pymysql`
- Charset: `utf8mb4`
- La URL se arma en `podas.py:60` (`ENGINE_URL`).
- El engine se abre con `engine.connect()` como contexto (`with`), una vez por corrida (`podas.py:552`).
- Las consultas por lote de IDs usan `bindparam(expanding=True)` en chunks de 1000
  (`read_sql_in_chunks`, `podas.py:190`).

`correo_diario_vegetacion.py` **no** abre conexiones propias: importa `podas` y consume su resultado en
memoria (`import podas`, `podas.run(...)`). `repositorio_vegetacion.py` tampoco toca la BD: solo lee y
reescribe Excel.

---

## Matiz cross-db

En el código **activo no hay consultas cross-db**: las dos tablas usadas se leen calificadas como
`qv_server.retim_eventos` y `qv_server.numerador_retim`, la misma base del engine.

El *docstring* de `podas.py` menciona una tabla histórica `telecontrol_systems.eficiencia_tlc` (otra
base) y `retim_maniobras`, pero **ninguna se consulta en el código actual** — son restos de un script
anterior. Ver `03_declaradas_sin_uso.md`.

---

## Índice de tablas por conexión

Conexión única → base `qv_server`:

| Archivo | Contenido |
|---|---|
| [`01_qv_server.md`](01_qv_server.md) | Tablas **en uso**: `retim_eventos`, `numerador_retim` |
| [`03_declaradas_sin_uso.md`](03_declaradas_sin_uso.md) | Tablas referenciadas pero **sin uso hoy**: `retim_afectaciones` (comentada), `eficiencia_tlc`, `retim_maniobras` (legacy del docstring) |

---

## Mapa rápido (recorrido de datos del app)

| Fase / función | Tabla | Conexión | Archivo |
|---|---|---|---|
| Extracción de eventos por rango de fecha + filtro OBS_CC_1 | `qv_server.retim_eventos` | engine único | `podas.py:556-572` (`run`) |
| Métricas por IDA (AV20, SAIDI, comunas, centro mantención) | `qv_server.numerador_retim` | engine único | `podas.py:625-630` (`run` → `build_numerador_resumen`) |
| Formateo (split SSEE/ALIM, CUADRILLA, DURACIÓN→min) | — (en memoria) | — | `podas.py:262` (`build_eventos_fmt`) |
| Deduplicación de eventos de sistema | — (en memoria) | — | `podas.py:443` (`build_dedup_eventos`) |
| Upsert histórico por IDA | — (Excel, no BD) | — | `repositorio_vegetacion.py:281` |
| Correo HTML + Outlook | — (Excel/COM) | — | `correo_diario_vegetacion.py` |

---

## Cómo introspectar el esquema real

Para completar tipos exactos, índices y nº de filas contra la BD (requiere VPN corporativa), correr
desde la raíz del proyecto un sondeo **de solo lectura** (`SHOW COLUMNS` / `SHOW INDEX` /
`information_schema.TABLES`). Ejemplo mínimo, ejecutable con `! py sonda.py` en la sesión:

```python
import os
from sqlalchemy import create_engine, text
url = (f"mysql+pymysql://{os.getenv('MYSQL_USER')}:{os.getenv('MYSQL_PASS')}"
       f"@{os.getenv('MYSQL_HOST')}/qv_server?charset=utf8mb4")
eng = create_engine(url, connect_args={"connect_timeout": 8})
with eng.connect() as c:
    for t in ("retim_eventos", "numerador_retim"):
        for row in c.execute(text(f"SHOW COLUMNS FROM `qv_server`.`{t}`")):
            print(t, list(row))
```

No dejar el script en el repo tras usarlo.
