"""
excel_extractor.py  — Extracción TOTAL de texto

Captura:
  ✓ Celdas
  ✓ Shapes / TextBox / Grupos
  ✓ Comentarios y Notas de celda
  ✓ Encabezados y pies de página
  ✓ Validaciones de datos (mensajes)
  ✓ Hiperlinks (texto + URL)
  ✓ Nombres de rangos (Named Ranges)
  ✓ OLE / Embedded Objects con texto

Requiere:
    pip install openpyxl pywin32
"""

import os
import json
import time
import logging
import warnings
import pythoncom
from dataclasses import dataclass, field
from contextlib import contextmanager
import win32com.client as win32
from openpyxl import load_workbook


warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

logging.basicConfig(level=logging.INFO, format="%(levelname)s │ %(message)s")
log = logging.getLogger("ExcelExtractor")

ARCHIVOS = [
    {
        # Ruta del archivo excel
        "excel": r"",
        "salida": "SOP1"
    },
]

TIPOS_CON_TEXTO = {1, 17, 19, 24}
MSO_GROUP = 6
MIN_WIDTH = 10
MIN_HEIGHT = 10
ANCHO_SEPARADOR = 100
SEP_GRUESO = "═" * ANCHO_SEPARADOR
SEP_FINO = "─" * 60

@dataclass(order=True)
class ShapeTexto:
    top: float
    left: float
    nombre: str = field(compare=False)
    texto: str = field(compare=False)


class TextService:

    INVALIDOS = {"", "#N/A", "NONE", "NULL"}

    @classmethod
    def limpiar_texto(cls, valor):
        if valor is None:
            return ""
        texto = str(valor).replace("\r\n", "\n").replace("\r", "\n").strip()
        return "" if texto.upper() in cls.INVALIDOS else texto


class ValidationService:

    @staticmethod
    def validar_archivo(path):
        return os.path.exists(path) and path.lower().endswith((".xlsx", ".xlsm"))

class ExcelManager:

    @staticmethod
    @contextmanager
    def excel_app():
        pythoncom.CoInitialize()
        app = win32.gencache.EnsureDispatch("Excel.Application")
        app.Visible = False
        app.DisplayAlerts = False
        time.sleep(0.5)
        try:
            yield app
        finally:
            try:
                app.Quit()
            except Exception:
                pass
            pythoncom.CoUninitialize()


class WorkbookManager:

    @staticmethod
    def load_openpyxl(path):
        return load_workbook(path, data_only=True)

    @staticmethod
    @contextmanager
    def open_com_workbook(excel_app, path):
        wb = excel_app.Workbooks.Open(os.path.abspath(path), ReadOnly=True)
        try:
            yield wb
        finally:
            try:
                wb.Close(False)
            except Exception:
                pass

class CellExtractor:
    """Extrae texto de celdas."""

    @staticmethod
    def extract(worksheet):
        resultados = []
        for fila in worksheet.iter_rows():
            for celda in fila:
                texto = TextService.limpiar_texto(celda.value)
                if texto:
                    resultados.append({
                        "coordinate": celda.coordinate,
                        "text": texto
                    })
        return resultados


class CommentExtractor:
    """
    Extrae comentarios y notas de celda.
    Usa openpyxl (no necesita COM).
    """

    @staticmethod
    def extract(worksheet):
        resultados = []

        # Comentarios modernos (threaded) — openpyxl >= 3.1
        if hasattr(worksheet, "_comments"):
            for coord, comment in worksheet._comments.items():
                texto = TextService.limpiar_texto(comment.text)
                if texto:
                    resultados.append({
                        "coordinate": str(coord),
                        "author": getattr(comment, "author", ""),
                        "text": texto
                    })

        # Notas legacy (comment attribute en celda)
        for fila in worksheet.iter_rows():
            for celda in fila:
                if celda.comment:
                    texto = TextService.limpiar_texto(celda.comment.text)
                    if texto:
                        # evitar duplicados
                        coords = [r["coordinate"] for r in resultados]
                        if celda.coordinate not in coords:
                            resultados.append({
                                "coordinate": celda.coordinate,
                                "author": celda.comment.author or "",
                                "text": texto
                            })

        return resultados


class HeaderFooterExtractor:
    """
    Extrae encabezados y pies de página (izq / centro / der).
    Usa openpyxl.
    """

    SECCIONES = ["left", "center", "right"]

    @classmethod
    def _parse_seccion(cls, obj):
        """Extrae texto de sección &L &C &R quitando códigos de formato."""
        if obj is None:
            return ""
        texto = str(obj)
        # Quitar códigos Excel: &P, &N, &D, &T, &F, &A, &[Page], etc.
        import re
        texto = re.sub(r"&[A-Z\[\]\"&+\-\d]+", "", texto).strip()
        return texto

    @classmethod
    def extract(cls, worksheet):
        resultados = {}
        ho = worksheet.oddHeader
        fo = worksheet.oddFooter

        for lado in cls.SECCIONES:
            hval = cls._parse_seccion(getattr(ho, lado, None))
            fval = cls._parse_seccion(getattr(fo, lado, None))
            if hval:
                resultados[f"header_{lado}"] = hval
            if fval:
                resultados[f"footer_{lado}"] = fval

        return resultados


class HyperlinkExtractor:
    """
    Extrae hiperlinks: texto visible y URL de destino.
    Usa openpyxl.
    """

    @staticmethod
    def extract(worksheet):
        resultados = []
        for fila in worksheet.iter_rows():
            for celda in fila:
                if celda.hyperlink:
                    url = str(celda.hyperlink.target or "")
                    display = TextService.limpiar_texto(celda.value)
                    if url or display:
                        resultados.append({
                            "coordinate": celda.coordinate,
                            "display_text": display,
                            "url": url
                        })
        return resultados


class DataValidationExtractor:
    """
    Extrae mensajes de validación de datos (prompt y error).
    Usa openpyxl.
    """

    @staticmethod
    def extract(worksheet):
        resultados = []
        for dv in worksheet.data_validations.dataValidation:
            prompt_title = TextService.limpiar_texto(dv.promptTitle)
            prompt = TextService.limpiar_texto(dv.prompt)
            error_title = TextService.limpiar_texto(dv.errorTitle)
            error = TextService.limpiar_texto(dv.error)

            if any([prompt_title, prompt, error_title, error]):
                resultados.append({
                    "ranges": str(dv.sqref),
                    "prompt_title": prompt_title,
                    "prompt": prompt,
                    "error_title": error_title,
                    "error": error
                })
        return resultados


class NamedRangeExtractor:
    """
    Extrae nombres de rangos definidos del workbook.
    Compatible con openpyxl recientes.
    """

    @staticmethod
    def extract_from_workbook(workbook):

        resultados = []

        try:

            # openpyxl moderno
            defined_names = workbook.defined_names.definedName

        except Exception:

            try:
                # fallback versiones viejas
                defined_names = workbook.defined_names.values()

            except Exception:
                defined_names = []

        for defn in defined_names:

            try:

                nombre = TextService.limpiar_texto(defn.name)

                valor = TextService.limpiar_texto(
                    str(getattr(defn, "attr_text", ""))
                )

                if nombre:
                    resultados.append({
                        "name": nombre,
                        "refers_to": valor
                    })

            except Exception:
                continue

        return resultados 

class ShapeExtractor:
    """Extrae texto de Shapes, TextBox y Grupos via COM."""

    @staticmethod
    def _get_text(shape):
        try:
            if shape.TextFrame2.HasText:
                return shape.TextFrame2.TextRange.Text.strip()
        except Exception:
            pass
        try:
            if shape.TextFrame.HasText:
                return shape.TextFrame.Characters().Text.strip()
        except Exception:
            pass
        return ""

    @classmethod
    def _extract_group(cls, group_items, resultados):
        for i in range(1, group_items.Count + 1):
            try:
                shape = group_items.Item(i)
                texto = TextService.limpiar_texto(cls._get_text(shape))
                if texto:
                    resultados.append(ShapeTexto(
                        top=round(shape.Top, 2),
                        left=round(shape.Left, 2),
                        nombre=shape.Name,
                        texto=texto
                    ))
            except Exception:
                continue

    @classmethod
    def extract(cls, sheet_com):
        resultados = []
        for i in range(1, sheet_com.Shapes.Count + 1):
            try:
                shape = sheet_com.Shapes(i)
                if not shape.Visible:
                    continue
                if shape.Width < MIN_WIDTH or shape.Height < MIN_HEIGHT:
                    continue
                if shape.Type == MSO_GROUP:
                    cls._extract_group(shape.GroupItems(), resultados)
                    continue
                texto = TextService.limpiar_texto(cls._get_text(shape))
                if texto:
                    resultados.append(ShapeTexto(
                        top=round(shape.Top, 2),
                        left=round(shape.Left, 2),
                        nombre=shape.Name,
                        texto=texto
                    ))
            except Exception as exc:
                log.debug("Shape omitido: %s", exc)
        resultados.sort()
        return resultados


class OLEExtractor:
    """
    Intenta extraer texto de objetos OLE embebidos via COM.
    Solo captura los que exponen TextFrame.
    """

    @staticmethod
    def extract(sheet_com):
        resultados = []
        try:
            for i in range(1, sheet_com.OLEObjects.Count + 1):
                try:
                    obj = sheet_com.OLEObjects(i)
                    nombre = obj.Name
                    # Intentar leer texto del objeto OLE
                    try:
                        texto = obj.Object.Text
                        texto = TextService.limpiar_texto(texto)
                        if texto:
                            resultados.append({
                                "name": nombre,
                                "text": texto
                            })
                    except Exception:
                        pass
                except Exception:
                    continue
        except Exception:
            pass
        return resultados

class TxtWriter:

    def __init__(self, path):
        self.file = open(path, "w", encoding="utf-8")

    def close(self):
        self.file.close()

    def _w(self, text=""):
        self.file.write(text + "\n")

    def write_header(self, title, excel_path):
        self._w(SEP_GRUESO)
        self._w(title)
        self._w(SEP_GRUESO)
        self._w(f"Archivo: {excel_path}")
        self._w()

    def write_named_ranges(self, named_ranges):
        if not named_ranges:
            return
        self._w(SEP_GRUESO)
        self._w("RANGOS CON NOMBRE (WORKBOOK)")
        self._w(SEP_GRUESO)
        for nr in named_ranges:
            self._w(f"  {nr['name']}  →  {nr['refers_to']}")
        self._w()

    def write_sheet(self, name):
        self._w(SEP_GRUESO)
        self._w(f"HOJA: {name}")
        self._w(SEP_GRUESO)
        self._w()

    def write_cells(self, cells):
        self._w("▸ CELDAS")
        self._w(SEP_FINO)
        if not cells:
            self._w("  (sin contenido)")
            self._w()
            return
        for item in cells:
            self._w(f"  [{item['coordinate']}] {item['text']}")
        self._w()

    def write_comments(self, comments):
        self._w("▸ COMENTARIOS / NOTAS")
        self._w(SEP_FINO)
        if not comments:
            self._w("  (sin comentarios)")
            self._w()
            return
        for c in comments:
            autor = f" — {c['author']}" if c.get("author") else ""
            self._w(f"  [{c['coordinate']}]{autor}")
            for linea in c["text"].splitlines():
                self._w(f"    {linea}")
            self._w()

    def write_header_footer(self, hf):
        self._w("▸ ENCABEZADO / PIE DE PÁGINA")
        self._w(SEP_FINO)
        if not hf:
            self._w("  (sin encabezado/pie)")
            self._w()
            return
        labels = {
            "header_left": "Encabezado Izq",
            "header_center": "Encabezado Centro",
            "header_right": "Encabezado Der",
            "footer_left": "Pie Izq",
            "footer_center": "Pie Centro",
            "footer_right": "Pie Der",
        }
        for key, val in hf.items():
            self._w(f"  {labels.get(key, key)}: {val}")
        self._w()

    def write_hyperlinks(self, links):
        self._w("▸ HIPERLINKS")
        self._w(SEP_FINO)
        if not links:
            self._w("  (sin hiperlinks)")
            self._w()
            return
        for lnk in links:
            self._w(f"  [{lnk['coordinate']}] Texto: {lnk['display_text']}")
            self._w(f"           URL:   {lnk['url']}")
        self._w()

    def write_validations(self, validations):
        self._w("▸ VALIDACIONES DE DATOS (mensajes)")
        self._w(SEP_FINO)
        if not validations:
            self._w("  (sin mensajes de validación)")
            self._w()
            return
        for v in validations:
            self._w(f"  Rango: {v['ranges']}")
            if v["prompt_title"]:
                self._w(f"    Prompt título: {v['prompt_title']}")
            if v["prompt"]:
                self._w(f"    Prompt: {v['prompt']}")
            if v["error_title"]:
                self._w(f"    Error título: {v['error_title']}")
            if v["error"]:
                self._w(f"    Error: {v['error']}")
            self._w()

    def write_shapes(self, shapes):
        self._w("▸ SHAPES / TEXTBOX")
        self._w(SEP_FINO)
        if not shapes:
            self._w("  (sin shapes)")
            self._w()
            return
        for idx, shape in enumerate(shapes, start=1):
            self._w(f"  [{idx:03d}] {shape.nombre} (top={shape.top}, left={shape.left})")
            for linea in shape.texto.splitlines():
                self._w(f"    {linea}")
            self._w()
        self._w(f"  Total Shapes: {len(shapes)}")
        self._w()

    def write_ole(self, ole_objects):
        self._w("▸ OBJETOS OLE / EMBEBIDOS")
        self._w(SEP_FINO)
        if not ole_objects:
            self._w("  (sin objetos OLE con texto)")
            self._w()
            return
        for obj in ole_objects:
            self._w(f"  [{obj['name']}]")
            for linea in obj["text"].splitlines():
                self._w(f"    {linea}")
            self._w()


class ExtractionPipeline:

    def process(self, item):
        ruta_excel = item["excel"]
        salida_base = item["salida"]
        ruta_txt = f"{salida_base}.txt"

        log.info("Procesando: %s", os.path.basename(ruta_excel))

        if not ValidationService.validar_archivo(ruta_excel):
            log.error("Archivo inválido: %s", ruta_excel)
            return False

        try:
            with ExcelManager.excel_app() as excel:
                with WorkbookManager.open_com_workbook(excel, ruta_excel) as wb_com:

                    wb_px = WorkbookManager.load_openpyxl(ruta_excel)
                    writer = TxtWriter(ruta_txt)

                    writer.write_header("EXTRACCIÓN TOTAL DE TEXTO", ruta_excel)

                    # ── Rangos con nombre (nivel workbook) ──────────────────
                    named_ranges = NamedRangeExtractor.extract_from_workbook(wb_px)
                    writer.write_named_ranges(named_ranges)

                    total_hojas = len(wb_px.worksheets)

                    for idx, hoja in enumerate(wb_px.worksheets, start=1):

                        log.info("[%d/%d] Hoja: %s", idx, total_hojas, hoja.title)
                        writer.write_sheet(hoja.title)

                        # ── Celdas ─────────────────────────────────────────
                        cells = CellExtractor.extract(hoja)
                        writer.write_cells(cells)

                        # ── Comentarios / Notas ────────────────────────────
                        comments = CommentExtractor.extract(hoja)
                        writer.write_comments(comments)

                        # ── Encabezado / Pie ───────────────────────────────
                        hf = HeaderFooterExtractor.extract(hoja)
                        writer.write_header_footer(hf)

                        # ── Hiperlinks ─────────────────────────────────────
                        hyperlinks = HyperlinkExtractor.extract(hoja)
                        writer.write_hyperlinks(hyperlinks)

                        # ── Validaciones ───────────────────────────────────
                        validations = DataValidationExtractor.extract(hoja)
                        writer.write_validations(validations)

                        # ── Shapes (COM) ───────────────────────────────────
                        try:
                            hoja_com = wb_com.Sheets(hoja.title)
                            shapes = ShapeExtractor.extract(hoja_com)
                            ole = OLEExtractor.extract(hoja_com)
                        except Exception as exc:
                            log.warning(
                                "No se pudo leer COM de '%s': %s",
                                hoja.title, exc
                            )
                            shapes = []
                            ole = []

                        writer.write_shapes(shapes)
                        writer.write_ole(ole)

                    writer.close()

            log.info("TXT generado: %s", ruta_txt)
            return True

        except Exception as exc:
            log.error("ERROR GENERAL: %s", exc)
            return False


def main():
    ok = 0
    fail = 0
    pipeline = ExtractionPipeline()

    for item in ARCHIVOS:
        resultado = pipeline.process(item)
        if resultado:
            ok += 1
        else:
            fail += 1

    print()
    print(SEP_GRUESO)
    print(f"PROCESO FINALIZADO  ✓ {ok} OK  ✗ {fail} FAIL")
    print(SEP_GRUESO)


if __name__ == "__main__":
    main()