# Extractor-Data
Extractor de textos y utilidades para Excel

Este repositorio contiene dos utilidades principales para trabajar con texto dentro
de archivos Excel (.xlsx / .xlsm): extracción completa de texto y actualización
de un libro a partir de un TXT generado.

**Contenido**
- `excel_updater.py`: Actualiza celdas y shapes en un workbook a partir de un TXT.
- `Extractor_Data.py`: Extrae texto de celdas, shapes, comentarios, encabezados,
	validaciones, hiperlinks, rangos con nombre y objetos OLE (Windows COM).

**Requisitos**
- Python 3.8+
- `openpyxl` (leer/ escribir celdas, validaciones, headers/footers)
- `lxml` (parsing y parcheo de XML dentro de .xlsx) — usado por `excel_updater.py`
- `pywin32` / COM (solo Windows) — usado por `Extractor_Data.py` para shapes y OLE

Instalación rápida:

```bash
pip install openpyxl lxml pywin32
```

**Notas de plataforma**
- `Extractor_Data.py` usa la API COM de Excel (via `pywin32`), por lo que debe
	ejecutarse en Windows con Excel instalado.
- `excel_updater.py` trabaja directamente sobre la estructura ZIP/XML del archivo
	`.xlsx` y requiere `lxml` para modificar los drawings (shapes/textbox).

**Script: excel_updater.py**
- Propósito: Aplicar cambios descritos en un TXT (generado por `Extractor_Data.py`
	u otro proceso) sobre un `.xlsx`, actualizando celdas y textos dentro de
	drawings (shapes/textbox) sin destruir la estructura del archivo.
- Cómo funciona:
	- Parsea el TXT buscando secciones `HOJA:`, `▸ CELDAS` y `▸ SHAPES`.
	- Actualiza celdas con `openpyxl` (preserva la estructura del workbook).
	- Para shapes, abre el `.xlsx` como ZIP, localiza `xl/drawings/drawingN.xml`
		y parchea los runs/texto usando `lxml`.
	- Guarda un nuevo archivo de salida manteniendo entradas no modificadas.
- Requisitos: `openpyxl`, `lxml`.
- Uso:

```bash
python excel_updater.py --excel "ruta/al/original.xlsx" --txt "SOP1.txt" --salida "salida.xlsx"
```

**Script: Extractor_Data.py**
- Propósito: Realizar una extracción exhaustiva de texto desde un workbook,
	incluyendo:
	- Celdas (valores)
	- Comentarios / notas de celda
	- Encabezados y pies de página
	- Validaciones de datos (mensajes prompt / error)
	- Hiperlinks (texto visible + URL)
	- Ruidos de nombres de rango (Defined Names)
	- Shapes / TextBox / Grupos (via COM)
	- Objetos OLE embebidos que expongan texto (via COM)
- Cómo funciona:
	- Usa `openpyxl` para leer celdas, validaciones, headers/footers y named ranges.
	- Usa la API COM de Excel (via `pywin32`) para enumerar `Shapes`, `GroupItems`
		y `OLEObjects`, extrayendo texto donde sea posible.
	- Genera un TXT formateado con secciones por hoja y tipos de contenido.
- Requisitos: `openpyxl`, `pywin32` (Windows), Excel instalado.
- Uso básico:

1) Editar la lista `ARCHIVOS` dentro de `Extractor_Data.py` con las rutas de
	 los archivos a procesar y el nombre base de salida (`salida`).

2) Ejecutar:

```bash
python Extractor_Data.py
```

Salida:
- Genera archivos `.txt` (un `.txt` por entrada en `ARCHIVOS`) con el texto
	extraído en formato legible (secciones por hoja, shapes numerados, etc.).

**Limitaciones y notas**
- La extracción de shapes y OLE depende de la implementación COM de Excel; no
	funcionará en sistemas sin Excel (Linux/macOS) a menos que use una alternativa.
- `excel_updater.py` espera un TXT con el formato que produce `Extractor_Data.py`
	(secciones `▸ CELDAS` y `▸ SHAPES`). Si el formato difiere, el parser puede
	no reconocer entradas.
- Hacer backups de los archivos `.xlsx` antes de ejecutar actualizaciones.

**Contribuir / Probar**
- Abrir issues con ejemplos de TXT / XLSX si hay casos que no se parsee/actualice.
- Para pruebas rápidas en Windows, crear un `ARCHIVOS` con la ruta absoluta y
	ejecutar `Extractor_Data.py`, luego usar el TXT resultante con
	`excel_updater.py`.

---
Licencia: revisar el archivo `LICENSE` incluido.
