import re
import os
import shutil
import logging
import argparse
import zipfile
from copy import deepcopy
from io import BytesIO

from openpyxl import load_workbook
from lxml import etree

logging.basicConfig(level=logging.INFO, format="%(levelname)s │ %(message)s")
log = logging.getLogger("SOP_Updater")

EXCEL_ORIGINAL = (
    r"C:\Users\pe.intern\Documents\GitHub"
    r"\Exrtractor de contenido SOP"
    r"\75QD6030G 75A51HUA(0037).xlsx"
)
TXT_REGLAS   = r"SOP1.txt"
EXCEL_SALIDA = "SOP1_actualizado.xlsx"

# ── Namespaces ────────────────────────────────────────────────────
XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
A   = "http://schemas.openxmlformats.org/drawingml/2006/main"
R   = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


# ─────────────────────────────────────────────────────────────────
# TXT PARSER  (unchanged from your original)
# ─────────────────────────────────────────────────────────────────

class TxtParser:
    RE_HOJA       = re.compile(r"HOJA:\s*(.+)")
    RE_CELDA      = re.compile(r"^\[([A-Z]+\d+)\]\s*(.*)")
    RE_SHAPE      = re.compile(r"^\[(\d{3})\]\s+(.+?)\s+\(top=")
    RE_SEC_SHAPES = re.compile(r"▸\s*SHAPES")
    RE_SEC_CELDAS = re.compile(r"▸\s*CELDAS")

    def parse(self, path):
        cells, shapes = {}, {}
        hoja_actual = None
        en_shapes = False
        shape_actual = None
        shape_texto = []

        with open(path, "r", encoding="utf-8") as f:
            lines = f.readlines()

        i = 0
        while i < len(lines):
            line = lines[i]
            stripped = line.strip()

            m = self.RE_HOJA.search(stripped)
            if m:
                self._flush_shape(shapes, hoja_actual, shape_actual, shape_texto)
                shape_actual, shape_texto = None, []
                hoja_actual = m.group(1).strip()
                cells.setdefault(hoja_actual, {})
                shapes.setdefault(hoja_actual, {})
                en_shapes = False
                i += 1
                continue

            if self.RE_SEC_SHAPES.search(stripped):
                en_shapes = True; i += 1; continue
            if self.RE_SEC_CELDAS.search(stripped):
                en_shapes = False; i += 1; continue

            if hoja_actual is None:
                i += 1; continue

            if not en_shapes:
                m = self.RE_CELDA.match(stripped)
                if m:
                    coord, valor = m.group(1), m.group(2)
                    j = i + 1
                    while j < len(lines):
                        nl = lines[j]
                        if nl.startswith("  ") or nl.startswith("\t"):
                            valor += "\n" + nl.strip(); j += 1
                        else:
                            break
                    cells[hoja_actual][coord] = valor
                    i = j; continue
            else:
                m = self.RE_SHAPE.match(stripped)
                if m:
                    self._flush_shape(shapes, hoja_actual, shape_actual, shape_texto)
                    shape_actual = m.group(2).strip()
                    shape_texto = []
                    i += 1; continue
                if shape_actual and (line.startswith("    ") or line.startswith("\t")):
                    shape_texto.append(stripped); i += 1; continue
                if shape_actual and stripped == "":
                    self._flush_shape(shapes, hoja_actual, shape_actual, shape_texto)
                    shape_actual, shape_texto = None, []
            i += 1

        self._flush_shape(shapes, hoja_actual, shape_actual, shape_texto)
        return cells, shapes

    @staticmethod
    def _flush_shape(shapes, hoja, nombre, lineas):
        if hoja and nombre and lineas:
            shapes[hoja][nombre] = "\n".join(lineas)


# ─────────────────────────────────────────────────────────────────
# HELPERS — raw-zip XML patching
# ─────────────────────────────────────────────────────────────────

def _sheet_to_drawing_map(zf):
    """
    Returns {sheet_name: "xl/drawings/drawingN.xml", ...}
    by reading xl/workbook.xml → sheet rIds → xl/worksheets/sheetN.xml
    → drawing rId → xl/drawings/drawingN.xml
    """
    # 1. workbook.xml → {rId: sheet_name}
    wb_xml  = etree.fromstring(zf.read("xl/workbook.xml"))
    wb_rels = etree.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    WB_NS   = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

    rid_to_sheet = {}
    for sheet in wb_xml.findall(f"{{{WB_NS}}}sheets/{{{WB_NS}}}sheet"):
        rid  = sheet.get(f"{{{R}}}id")
        name = sheet.get("name")
        rid_to_sheet[rid] = name

    # rId → worksheet target path
    rid_to_target = {}
    for rel in wb_rels.findall("{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"):
        rid_to_target[rel.get("Id")] = rel.get("Target")   # e.g. worksheets/sheet1.xml

    # 2. For each worksheet, find its drawing relationship
    sheet_drawing = {}
    for rid, sheet_name in rid_to_sheet.items():
        ws_target = rid_to_target.get(rid, "")              # worksheets/sheet1.xml
        ws_path   = f"xl/{ws_target}"                       # xl/worksheets/sheet1.xml
        rels_path = ws_path.replace("worksheets/", "worksheets/_rels/") + ".rels"

        if rels_path not in zf.namelist():
            continue

        ws_rels = etree.fromstring(zf.read(rels_path))
        DRAW_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"

        for rel in ws_rels.findall("{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"):
            if rel.get("Type") == DRAW_TYPE:
                # Target is relative: ../drawings/drawing1.xml
                drawing_rel = rel.get("Target")
                # Resolve relative to xl/worksheets/ → xl/drawings/
                drawing_path = os.path.normpath(
                    os.path.join("xl", "worksheets", drawing_rel)
                ).replace("\\", "/")
                sheet_drawing[sheet_name] = drawing_path
                break

    return sheet_drawing


def _patch_drawing_xml(xml_bytes, shape_dict):
    """
    Given raw drawing XML bytes and {shape_name: new_text},
    patch text runs in-place and return modified bytes.
    """
    root = etree.fromstring(xml_bytes)
    updated = []

    for sp in root.iter(f"{{{XDR}}}sp"):
        cNvPr = sp.find(f".//{{{XDR}}}nvSpPr/{{{XDR}}}cNvPr")
        if cNvPr is None:
            continue
        nombre = cNvPr.get("name")
        if nombre not in shape_dict:
            continue

        nuevo_texto = shape_dict[nombre]
        lineas = nuevo_texto.split("\n")

        txBody = sp.find(f".//{{{XDR}}}txBody")
        if txBody is None:
            continue

        paragraphs = txBody.findall(f"{{{A}}}p")
        if not paragraphs:
            continue

        for idx, p in enumerate(paragraphs):
            runs = p.findall(f"{{{A}}}r")
            texto_linea = lineas[idx] if idx < len(lineas) else ""

            if runs:
                primer_run = runs[0]
                t_elem = primer_run.find(f"{{{A}}}t")
                if t_elem is not None:
                    t_elem.text = texto_linea
                for r in runs[1:]:
                    p.remove(r)
            else:
                r_new = etree.SubElement(p, f"{{{A}}}r")
                t_new = etree.SubElement(r_new, f"{{{A}}}t")
                t_new.text = texto_linea

        updated.append(nombre)
        log.info("[SHAPE] '%s' actualizado en XML.", nombre)

    if not updated:
        log.warning("Ningún shape encontrado en este drawing. "
                    "Nombres disponibles: %s",
                    [sp.find(f".//{{{XDR}}}nvSpPr/{{{XDR}}}cNvPr").get("name")
                     for sp in root.iter(f"{{{XDR}}}sp")
                     if sp.find(f".//{{{XDR}}}nvSpPr/{{{XDR}}}cNvPr") is not None])

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


# ─────────────────────────────────────────────────────────────────
# EXCEL UPDATER
# ─────────────────────────────────────────────────────────────────

class ExcelUpdater:

    def __init__(self, excel_path, txt_path, output_path):
        self.excel_path  = excel_path
        self.txt_path    = txt_path
        self.output_path = output_path

    def run(self):
        parser = TxtParser()
        cells, shapes = parser.parse(self.txt_path)

        if not cells and not shapes:
            log.warning("El TXT no contiene celdas ni shapes reconocibles.")
            return

        shutil.copy2(self.excel_path, self.output_path)
        log.info("Copia creada: %s", self.output_path)

        # ── 1. Celdas via openpyxl (sin tocar drawings) ──────────
        # Use keep_vba=True to preserve macros if any; keep_links=False optional
        wb = load_workbook(self.output_path)

        for hoja_nombre, coordenadas in cells.items():
            if hoja_nombre not in wb.sheetnames:
                log.warning("Hoja '%s' no encontrada.", hoja_nombre)
                continue
            ws = wb[hoja_nombre]
            for coord, valor in coordenadas.items():
                try:
                    ws[coord] = valor
                    log.info("[CELDA] %s!%s = %s", hoja_nombre, coord, valor)
                except Exception as e:
                    log.error("[CELDA] Error en %s!%s: %s", hoja_nombre, coord, e)

        # Save to a temp buffer so we don't lose the zip structure
        buf = BytesIO()
        wb.save(buf)
        buf.seek(0)

        # ── 2. Shapes via raw-zip XML patching ───────────────────
        if any(v for v in shapes.values()):
            buf = self._patch_shapes_in_zip(buf, shapes)

        with open(self.output_path, "wb") as f:
            f.write(buf.getvalue())

        log.info("✔ Excel guardado: %s", self.output_path)

    def _patch_shapes_in_zip(self, xlsx_buf, shapes):
        """
        Reads the xlsx (as zip), patches drawing XMLs for the
        requested sheets/shapes, returns a new BytesIO.
        """
        in_zip  = zipfile.ZipFile(xlsx_buf, "r")
        out_buf = BytesIO()
        out_zip = zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED)

        sheet_drawing = _sheet_to_drawing_map(in_zip)
        log.info("Drawing map: %s", sheet_drawing)

        # Build a set of drawing paths we need to patch and what text to put
        drawing_patches = {}   # { drawing_path: {shape_name: text} }
        for sheet_name, shape_dict in shapes.items():
            if not shape_dict:
                continue
            drawing_path = sheet_drawing.get(sheet_name)
            if not drawing_path:
                log.warning("Hoja '%s' no tiene drawing asociado.", sheet_name)
                continue
            drawing_patches.setdefault(drawing_path, {}).update(shape_dict)

        # Copy all files; patch the drawings we care about
        for item in in_zip.infolist():
            data = in_zip.read(item.filename)
            if item.filename in drawing_patches:
                log.info("Parcheando %s ...", item.filename)
                data = _patch_drawing_xml(data, drawing_patches[item.filename])
            out_zip.writestr(item, data)

        in_zip.close()
        out_zip.close()
        out_buf.seek(0)
        return out_buf


# ─────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────

def main():
    ap = argparse.ArgumentParser(description="Actualiza un Excel desde el TXT de extracción SOP.")
    ap.add_argument("--excel",  default=EXCEL_ORIGINAL)
    ap.add_argument("--txt",    default=TXT_REGLAS)
    ap.add_argument("--salida", default=EXCEL_SALIDA)
    args = ap.parse_args()

    ExcelUpdater(args.excel, args.txt, args.salida).run()

if __name__ == "__main__":
    main()