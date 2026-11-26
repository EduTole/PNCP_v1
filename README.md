# Explorador PNCP (Streamlit)

App web con la lógica de los comandos de Stata `pncp_cuadro_total`, `pncp_contrib_op`,
`pncp_tabla_efectos`, `pncp_heatmap` y `pncp_top_op`, traducida a Python (no requiere Stata).

| Archivo | Qué es |
|---|---|
| `lanzar_app.ipynb` | Notebook: instala, arranca la app y genera el enlace para compartir |
| `app.py` | Interfaz Streamlit (5 pestañas) |
| `pncp_core.py` | Cálculos (también se puede importar desde Jupyter) |
| `preparar_datos.py` | Crea la versión ligera del Excel del modelo |
| `datos/PNCP_steady_decreto_app.xlsx` | Datos incluidos (pestañas nacional, regional, base_nacional) |

Ejecución rápida sin notebook:  `pip install -r requirements.txt`  y luego  `streamlit run app.py`.

Nombres oficiales: copia `hitos_pncp.xlsx` a `datos/` (o súbelo desde la barra lateral de la app).
