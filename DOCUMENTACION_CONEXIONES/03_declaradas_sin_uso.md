# Tablas referenciadas pero sin uso hoy

No hay conexiones declaradas sin uso (la conexión `qv_server` es única y está en uso). Lo que sí hay
son **tablas referenciadas en el código o en comentarios que el pipeline actual no consulta**. Se
documentan aquí para evitar confusión al mantener.

---

## `retim_afectaciones` — consulta comentada

- **Estado:** declarada en el código pero **comentada** (`podas.py:615-622`).
- **Base:** `qv_server` (misma conexión).
- **Motivo:** el bloque que traía `retim_afectaciones` por IDA fue desactivado — un comentario indica
  *«sin join a maniobras, porque ya no lo necesitamos»*. El pipeline actual no la necesita.
- **Efecto:** ninguno. Se puede dejar como costura (por si vuelve a requerirse el detalle de
  afectaciones) o eliminar el bloque comentado sin afectar la app.

---

## `eficiencia_tlc` (base `telecontrol_systems`) — legacy del docstring

- **Estado:** mencionada solo en el *docstring* de cabecera de `podas.py` (líneas 22-23), **sin ninguna
  consulta** en el código.
- **Base:** `telecontrol_systems` — **distinta** de `qv_server` (sería cross-db si se usara).
- **Motivo:** `podas.py` derivó de un script anterior (`extraer_datos_mysql_rango.py`) que sí tenía
  autodetección de columna temporal en `telecontrol_systems.eficiencia_tlc`. Esa funcionalidad no se
  trasladó al pipeline de podas.
- **Efecto:** ninguno. Es solo documentación histórica en el comentario; puede ignorarse.

---

## `retim_maniobras` — legacy del docstring

- **Estado:** mencionada en el *docstring* de `podas.py` (línea 23) como una de las hojas que el script
  original conservaba; **no se consulta** en el código actual.
- **Base:** `qv_server`.
- **Motivo:** igual que arriba — herencia del script previo. El pipeline de podas no la usa.
- **Efecto:** ninguno.

---

**Resumen:** la única tabla desactivada dentro del flujo de podas es `retim_afectaciones` (comentada).
`eficiencia_tlc` y `retim_maniobras` son menciones históricas en comentarios, no consultas.
