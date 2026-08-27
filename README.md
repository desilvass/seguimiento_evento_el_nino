# Dashboard de Seguimiento GIRD — Plan de Contingencia El Niño (MAGP)

Dashboard interactivo en Python (Streamlit), construido sobre 15 campos
específicos de la matriz de seguimiento.

## Campos de trabajo

- CODIGO ACTIVIDAD
- PROCESO GIRD
- ACCIÓN ESPECÍFICA
- DEPENDENCIA NUEVA ESTRUCTURA VICEMINISTERIO
- DEPENDENCIA ANTIGUA ESTRUCTURA MAGP
- INSTITUCIÓN RESPONSABLE
- FECHA DE INCIO DE ACTIVIDAD
- FECHA DE FIN ACTIVIDAD
- PRESUPUESTO TOTAL($)
- PORCENTAJE DE AVANCE DE LA ACTIVIDAD (%)
- ANTICIPO ($)
- COMPROMETIDO A LA FECHA ($)
- DEVENGADO A LA FECHA ($)
- ESTADO ACTUAL
- Observaciones del estado actual

## Instalación y ejecución

```bash
pip install -r requirements.txt
streamlit run dashboard_gird.py
```

Se abrirá en `http://localhost:8501`.

## Archivos

- `dashboard_gird.py` — aplicación Streamlit (todo el dashboard).
- `matriz_original.xlsx` — matriz de datos que se carga por defecto al iniciar.
- `requirements.txt` — dependencias necesarias.

## Actualizar la matriz

Desde la barra lateral, usa **"Subir nueva versión (.xlsx)"** para cargar una
matriz actualizada. Debe mantener los mismos encabezados de columna que el
archivo original (el mapeo de columnas es flexible con tildes, mayúsculas y
saltos de línea, pero necesita el mismo texto base en cada encabezado).
Solo los 15 campos listados arriba se leen; cualquier otra columna de la
matriz se ignora.

Usa **"Restablecer matriz original"** para volver a `matriz_original.xlsx`.

## Contenido del dashboard

- **KPIs (actividades totales, presupuesto total planificado, avance
  promedio, devengado a la fecha) y el pipeline de proceso GIRD se
  actualizan según los filtros elegidos.** Sin filtros muestran el total de
  la matriz; al aplicar un filtro, reflejan solo el subconjunto filtrado (el
  título cambia a "Resumen (filtrado)" para dejarlo claro).
- Pipeline del proceso GIRD (Prevención → Mitigación → Preparación →
  Respuesta → Recuperación) con conteo y presupuesto por etapa.
- Filtros de selección múltiple (proceso GIRD, institución responsable,
  dependencia, estado actual) y búsqueda de texto libre. El filtro de
  **Dependencia se ajusta automáticamente** según la(s) institución(es)
  elegidas, ya que cada dependencia pertenece a una única institución
  responsable.
- Gráficos:
  - Presupuesto total vs. devengado por proceso GIRD.
  - Distribución de actividades por estado actual.
  - **Actividades por dependencia y proceso GIRD** — barras horizontales
    apiladas, una por dependencia (nueva estructura), coloreadas por
    proceso GIRD. Al pasar el cursor se muestra la dependencia antigua
    (estructura MAGP) equivalente.
  - **Avance promedio por dependencia** — barras horizontales con el % de
    avance promedio de las actividades de cada dependencia.
  Todos los gráficos se ajustan a los filtros elegidos (por ejemplo, si
  filtras por institución responsable, solo se ven sus dependencias).
- Tabla de actividades con dependencia nueva y antigua, y columna de **última
  actualización**.

## Filas sin código de actividad

Algunas filas de la matriz no tienen `CODIGO ACTIVIDAD` diligenciado, pero sí
tienen `ACCIÓN ESPECÍFICA` y el resto de los campos — son actividades reales.
El dashboard las conserva y les asigna un código de respaldo estable
(`SIN-COD-F<fila>`, según la fila física del Excel) para poder seguir
filtrándolas y dándoles seguimiento igual que a las demás.

La única fila que **sí se descarta intencionalmente** es la fila de totales
al pie de la matriz (sin acción específica, solo sumas de presupuesto) —
incluirla duplicaría los montos.

## Control de cambios entre cargas

Cada actividad (identificada por su CODIGO ACTIVIDAD) se compara campo por
campo contra la versión previamente cargada. El resultado se guarda en
`historial_actividades.json`, junto al script, y persiste entre reinicios:

- **Última actualización** — fecha/hora en que cambió por última vez alguno
  de los campos de la actividad (visible en la tabla y en el detalle).
- **Registrada desde** — fecha/hora en que la actividad se vio por primera
  vez (visible en el detalle).
- Debajo del título del dashboard se muestra un resumen de la última carga
  (nuevas / modificadas / sin cambios).
- En la barra lateral, el expander **"Historial de cargas"** lista las
  últimas 10 cargas de matriz con su fecha, archivo y conteos.

Si subes el mismo archivo dos veces seguidas no se genera un registro
duplicado (se detecta por huella del contenido del archivo). Al presionar
"Restablecer matriz original" simplemente se vuelve a mostrar el estado ya
registrado para `matriz_original.xlsx`, sin alterar el historial.

Si necesitas reiniciar el historial desde cero, borra el archivo
`historial_actividades.json`.
