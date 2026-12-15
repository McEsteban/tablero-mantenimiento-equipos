# Tablero de Mantenimiento de Equipos

Tablero interactivo para la gestión del mantenimiento industrial: órdenes preventivas y correctivas,
**tiempos de parada**, costos, cumplimiento de la programación y **frecuencia de fallas por equipo** (MTBF).
Lee directamente el reporte en Excel que exporta el sistema de mantenimiento.

[![Pruebas](https://github.com/McEsteban/tablero-mantenimiento-equipos/actions/workflows/pruebas.yml/badge.svg)](https://github.com/McEsteban/tablero-mantenimiento-equipos/actions/workflows/pruebas.yml)
![Python](https://img.shields.io/badge/Python-3.10+-3776AB?logo=python&logoColor=white)
![Streamlit](https://img.shields.io/badge/Streamlit-1.50+-FF4B4B?logo=streamlit&logoColor=white)
![pandas](https://img.shields.io/badge/pandas-2-150458?logo=pandas&logoColor=white)
![Plotly](https://img.shields.io/badge/Plotly-gráficos%20interactivos-3F4F75?logo=plotly&logoColor=white)

<p align="center"><img src="docs/tablero.png" width="900" alt="Resumen general con datos ficticios"></p>

> Los datos incluidos son **100 % ficticios** y se generan con `data/generar_datos_demo.py`.
> Ningún equipo, planta ni persona corresponde a la realidad.

---

## Qué muestra

| Sección | Contenido |
|---|---|
| **Resumen general** | Total de órdenes, aprobadas, ejecutadas sin aprobar y vencidas · órdenes por estado, tipo de mantenimiento, centro de trabajo y tipo de activo · tendencia de los últimos 12 meses. |
| **Paradas y costos** | Horas y días de parada, costo total y promedio · distribución de tiempos · top 10 equipos con más parada · órdenes con costo. |
| **Por tipo de mantenimiento** | Estados, equipos más intervenidos, tiempos y costos de un tipo elegido. |
| **Por equipo** | Historial completo de órdenes de un equipo · **días promedio entre fallas** · preventivos y verificaciones. |
| **Datos** | Tabla completa filtrada con descarga en CSV. |

### Cómo trata los datos
- El reporte trae **varias filas por orden** (una por actividad): el tablero las agrupa en una sola orden.
- Los tiempos de parada y costos se calculan por defecto **solo con órdenes realmente ejecutadas**
  (Aprobado / Ejecutado sin aprobar); una casilla permite incluirlas todas.
- Se descartan fechas fuera de rango (por ejemplo, años mal digitados) antes de calcular duraciones y desviaciones.

---

## Cómo ejecutarlo

```bash
python -m venv .venv
.venv\Scripts\activate                 # Linux/macOS: source .venv/bin/activate
pip install -r requirements.txt
streamlit run app/app.py               # abre http://localhost:8501
```

El repositorio ya trae `data/mantenimiento_demo.xlsx`. Para generar otro juego de datos ficticios:
```bash
python data/generar_datos_demo.py --ordenes 6000 --semilla 7
```

### Usarlo con datos reales
Coloque el reporte exportado (`.xls` o `.xlsx`, título en la fila 1 y encabezados en la fila 3) en `data/`.
El tablero toma **el archivo más reciente** y se refresca cada 15 minutos (o con «🔄 Actualizar ahora»).
El `.gitignore` impide subir a Git cualquier Excel de `data/` que no sea el de demostración.

## Pruebas
```bash
pytest -q        # carga el tablero sin navegador y recorre todas sus opciones buscando errores
```

---

*Autor: Esteban Mayorga Castro*
