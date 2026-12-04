# Consolidador de Hojas de Excel

![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)
![GUI](https://img.shields.io/badge/GUI-Tkinter%20%2F%20ttk-4B8BBE)
![Platform](https://img.shields.io/badge/Platform-Linux-FCC624?logo=linux&logoColor=black)
![Excel](https://img.shields.io/badge/Excel-.xls%20%7C%20.xlsx%20%7C%20.xlsm-217346)

Aplicación de escritorio en Python para consolidar hojas de múltiples archivos `.xls`, `.xlsx` y `.xlsm` en un único libro `.xlsx`, preservando estilos, dimensiones de filas y columnas, celdas combinadas y ajustes básicos de impresión.

La lógica de lectura, saneamiento de nombres y consolidación está separada de la interfaz gráfica para facilitar pruebas automatizadas, mantenimiento y futuras ejecuciones por consola (CLI).

## Arquitectura y estructura del proyecto

El proyecto combina una organización en capas con el patrón **Estrategia** para el tratamiento de formatos de Excel y un patrón **MVP** ligero en la interfaz de escritorio:

```text
excel_merger/
├── domain/
│   └── models.py               # Modelos de datos puros (SheetItem, MergeTask, MergeResult)
├── infrastructure/
│   ├── workbook_inspector.py   # Lectura ligera de nombres de hojas (.xls / .xlsx / .xlsm)
│   ├── xls_style_mapper.py     # Conversión con caché de estilos XF de xlrd a openpyxl
│   └── copiers/
│       ├── base.py             # Contrato abstracto SheetCopier
│       ├── xls_copier.py       # Estrategia de copia para archivos .xls
│       └── xlsx_copier.py      # Estrategia de copia para archivos .xlsx y .xlsm
├── application/
│   ├── sheet_catalog.py        # Catálogo en memoria, selección, saneamiento y unicidad
│   └── merge_service.py        # Orquestación de tareas de consolidación y reporte de progreso
├── ui/
│   ├── presenter.py            # Coordina eventos de la UI, hilos y servicios de aplicación
│   ├── main_window.py          # Ventana principal pasiva con Tkinter / ttk
│   └── widgets/
│       ├── toolbar.py          # Barra de acciones generales
│       └── sheets_table.py     # Tabla con selección, edición inline y menú contextual
├── main.py                   # Composición de dependencias e inicio de la aplicación
├── requirements.txt
├── .gitignore
└── README.md
```

### Responsabilidad por capa

- **`domain/`**: Define las estructuras de datos sin lógica de archivos ni dependencias de interfaz.
- **`infrastructure/`**: Aísla `xlrd` y `openpyxl` detrás de `WorkbookInspector` y de implementaciones concretas de `SheetCopier`.
- **`application/`**: Centraliza las reglas de negocio del catálogo (límite de 31 caracteres en nombres de pestañas, reemplazo de caracteres no válidos, prevención de duplicados) y ejecuta la consolidación devolviendo un `MergeResult`.
- **`ui/`**: Mantiene la vista pasiva en `tkinter` / `ttk` y delega en `MergerPresenter` la interacción con `SheetCatalog` y `MergeService` en un hilo de trabajo para no bloquear la ventana.
- **`main.py`**: Ensambla las capas e inicia el bucle principal de la aplicación.

## Requisitos e instalación (Linux)

1. Asegúrate de contar con Python 3.10 o superior y crea/activa un entorno virtual si lo deseas:
   ```bash
   python3 -m venv .venv
   source .venv/bin/activate
   ```

2. Instala las dependencias externas del proyecto:
   ```bash
   pip install -r requirements.txt
   ```

3. Si tu distribución de Linux no incluye `tkinter` por defecto, instálalo desde los repositorios del sistema (ejemplo en Debian/Ubuntu):
   ```bash
   sudo apt install python3-tk
   ```

## Ejecución

Desde la carpeta raíz del proyecto:

```bash
python3 main.py
```

### Uso de la interfaz gráfica

1. **Añadir archivos:** Haz clic en *Añadir Archivos Excel* para cargar uno o varios libros `.xls`, `.xlsx` o `.xlsm` de forma incremental.
2. **Seleccionar hojas:** Marca o desmarca filas en la columna *Copiar*, usa los botones de la barra superior o haz clic derecho sobre una fila para actuar sobre todas las hojas de un mismo archivo o quitarlo de la lista.
3. **Renombrar pestañas:** Haz doble clic sobre *Nombre de Pestaña en Consolidado* para editar el nombre de destino. El sistema limpia caracteres inválidos (`\`, `/`, `:`, `?`, `*`, `[`, `]`), respeta el máximo de 31 caracteres de Excel y evita nombres repetidos en el libro final.
4. **Consolidar:** Pulsa *Crear Archivo Consolidado*, elige la ruta de salida `.xlsx` y sigue el avance en la barra de estado mientras se procesa en segundo plano.

## Uso de la lógica sin interfaz gráfica

Gracias al desacoplamiento por capas, puedes usar `SheetCatalog` y `MergeService` directamente desde un script, una CLI o pruebas unitarias:

```python
from application.merge_service import MergeService
from application.sheet_catalog import SheetCatalog

catalog = SheetCatalog()
_, duplicates, errors = catalog.add_files([
    "datos/reporte_enero.xls",
    "datos/reporte_febrero.xlsx",
])

tasks = catalog.build_tasks()
service = MergeService()
result = service.merge(tasks=tasks, output_path="salida/consolidado.xlsx")

print(f"Hojas copiadas: {result.copied_count}")
print(f"Errores: {result.errors}")
```

## Notas técnicas

- Los valores de celdas en archivos `.xlsx` se leen con `data_only=True` para conservar los valores calculados al consolidar en un nuevo libro `.xlsx`.
- Las incidencias por hoja (por ejemplo, una hoja ausente o un archivo corrupto) se registran en `MergeResult.errors` y `MergeResult.skipped_sheets` sin detener el resto de las tareas válidas.