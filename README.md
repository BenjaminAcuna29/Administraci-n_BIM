# Dashboard de presupuesto de construcción

## Ejecución en Windows

Desde esta carpeta, abre PowerShell y ejecuta:

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
streamlit run app.py
```

Si `py` no está disponible, instala Python 3.10 o superior y repite desde la creación del entorno virtual. También puedes iniciar la aplicación directamente con `python -m streamlit run app.py`.

La aplicación abre el libro `.xlsx` presente junto a `app.py` si no se carga otro archivo en el panel lateral. Los informes Excel y HTML se descargan desde la pestaña **Exportar**.

## Criterios de análisis

- Detecta hojas de presupuesto, catálogos y APU a partir de sus encabezados y códigos.
- Vincula partidas con APU por código exacto; no completa vínculos por semejanza.
- Calcula la demanda estimada como `cantidad de partida × rendimiento APU × factor de pérdida`, de acuerdo con las fórmulas del libro (por ejemplo, `H13 = G13 * F13 * D13`).
- Mantiene los totales separados por unidad y precarga como valores editables una superficie de `293,20 m²` y gastos generales de `$187.929.270,00` para calcular el costo por m².
- Permite ajustar la superficie y los gastos generales desde la barra lateral si cambian los valores validados para el proyecto.
- Muestra alertas de fórmulas, datos faltantes, duplicidad de códigos y diferencias entre presupuesto, APU y catálogos.
- Los indicadores resumen muestran el valor completo al pasar el cursor sobre cada tarjeta, aunque la cifra visible se recorte por el ancho disponible.
- Presenta las tablas con encabezados de alto contraste y filas alternadas; permite buscar y descargar cada tabla como CSV.
- Carga automáticamente `PXU_CCPDRZ_FEDERADO_MOD_007_T.ifc` desde la raíz del repositorio (o desde `ifc_viewer/COORDINADO/` como alternativa); también permite reemplazarlo desde el panel lateral, navegarlo en 3D y vincular elementos con partidas. Al guardar una asignación, descarga una copia IFC con el parámetro `Pset_Presupuesto.Codigo_Partida`.
- Lee cantidades Qto_* en unidades SI y, si faltan, calcula bajo demanda el área superficial total y el volumen geométrico del elemento seleccionado.
- El visor usa WebIFC y Three.js desde CDN; necesita conexión a internet para cargar sus módulos y el archivo WASM.
- El tema corporativo se configura en `.streamlit/config.toml`; al desplegar, incluye ese archivo, `ifc_viewer/index.html`, el IFC en una de las rutas indicadas arriba y `app.py`.

Los resultados son una herramienta de revisión y deben contrastarse con el libro fuente antes de usarlos para compras, pagos o decisiones contractuales.
