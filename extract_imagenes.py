import argparse
import os
import zipfile
from io import BytesIO
from pathlib import Path
from typing import Dict, Tuple, Optional

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet
from lxml import etree

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "ws": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}

def find_sheet_drawing_rel_id(sheet_xml: bytes) -> Optional[str]:
    """Encuentra el r:id del <drawing> dentro del sheet.xml"""
    root = etree.fromstring(sheet_xml)
    drawing = root.find("ws:drawing", namespaces=NS)
    if drawing is None:
        return None
    return drawing.attrib.get(f"{{{NS['r']}}}id")

def parse_sheet_rels_for_drawing(zipf: zipfile.ZipFile, sheet_index: int) -> Optional[str]:
    """Obtiene la ruta del drawing.xml desde _rels de la hoja."""
    rels_path = f"xl/worksheets/_rels/sheet{sheet_index}.xml.rels"
    try:
        rels_xml = zipf.read(rels_path)
    except KeyError:
        return None

    rel_root = etree.fromstring(rels_xml)
    for rel in rel_root.findall("rel:Relationship", namespaces=NS):
        if rel.attrib.get("Type") == "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing":
            target = rel.attrib.get("Target")
            # Normalmente es ../drawings/drawing#.xml
            # Normalizamos a ruta absoluta dentro del zip
            target_path = Path(f"xl/worksheets/{target}").resolve()
            # Convertimos a str relativo dentro del zip (quita 'worksheets')
            # Caso común: '../drawings/drawing1.xml' -> 'xl/drawings/drawing1.xml'
            parts = target.split("../")
            if len(parts) == 2:
                return f"xl/{parts[1]}"
            return f"xl/worksheets/{target}"
    return None

def parse_drawing_to_anchors(zipf: zipfile.ZipFile, drawing_path: str) -> Dict[str, Tuple[int, int]]:
    """
    Devuelve un mapa: rId (embed id) -> (row, col) de la esquina 'from'
    donde está anclada la imagen.
    """
    drawing_xml = zipf.read(drawing_path)
    root = etree.fromstring(drawing_xml)
    anchors = {}
    for anchor in root.findall("xdr:twoCellAnchor", namespaces=NS):
        pic = anchor.find("xdr:pic", namespaces=NS)
        if pic is None:
            continue
        blip = pic.find("xdr:blipFill/a:blip", namespaces=NS)
        if blip is None:
            continue
        rId = blip.attrib.get(f"{{{NS['r']}}}embed")
        frm = anchor.find("xdr:from", namespaces=NS)
        if frm is None:
            continue
        col = int(frm.find("xdr:col", namespaces=NS).text)
        row = int(frm.find("xdr:row", namespaces=NS).text)
        # Excel usa base 0 aquí; convertimos a base 1
        anchors[rId] = (row + 1, col + 1)
    return anchors

def parse_drawing_rels(zipf: zipfile.ZipFile, drawing_path: str) -> Dict[str, str]:
    """
    Devuelve un mapa: rId -> ruta de media (xl/media/image#.png|jpeg|jpg)
    """
    rels_path = drawing_path.replace("xl/drawings/", "xl/drawings/_rels/") + ".rels"
    rels_xml = zipf.read(rels_path)
    rel_root = etree.fromstring(rels_xml)
    rmap = {}
    for rel in rel_root.findall("rel:Relationship", namespaces=NS):
        rId = rel.attrib.get("Id")
        target = rel.attrib.get("Target")  # e.g., "../media/image1.png"
        if rId and target:
            parts = target.split("../")
            media_path = f"xl/{parts[1]}" if len(parts) == 2 else f"xl/drawings/{target}"
            rmap[rId] = media_path
    return rmap

def find_header_column(ws: Worksheet, header_name: str) -> Optional[int]:
    """Encuentra índice de columna (1-based) por nombre de encabezado 'Clave'."""
    for row in ws.iter_rows(min_row=1, max_row=5):  # busca en primeras 5 filas
        for cell in row:
            if (cell.value or "").strip().lower() == header_name.strip().lower():
                return cell.col_idx
    return None

def get_clave_for_row(ws, row: int, clave_col: int) -> Optional[str]:
    """
    Busca hacia arriba en la columna D hasta encontrar un valor numérico de 4 dígitos.
    """
    for r in range(row, 0, -1):  # busca desde la fila actual hacia arriba
        val = ws.cell(row=r, column=clave_col).value
        if val:
            val_str = str(val).strip()
            # Validar que sea un número de 4 dígitos
            if val_str.isdigit() and len(val_str) == 4:
                return val_str
    return None



def ensure_dir(path: str):
    Path(path).mkdir(parents=True, exist_ok=True)

def main():
    parser = argparse.ArgumentParser(description="Extrae imágenes embebidas de Excel y las nombra por Clave.")
    parser.add_argument("--excel", required=True, help="Ruta al archivo .xlsx")
    parser.add_argument("--sheet", default=None, help="Nombre de la hoja (opcional). Si no se indica, usa la activa.")
    parser.add_argument("--clave_header", default=None, help="Texto del encabezado de la columna Clave (si existe).")
    parser.add_argument("--clave_column", type=int, default=None, help="Número de columna (1-based) donde está la Clave, si no hay encabezado.")
    parser.add_argument("--outdir", default="imagenes", help="Carpeta de salida para las imágenes.")
    args = parser.parse_args()

    ensure_dir(args.outdir)

    # Cargar workbook para leer celdas (valores)
    wb = load_workbook(args.excel, data_only=True)
    ws = wb[args.sheet] if args.sheet else wb.active

    # Encontrar columna de 'Clave'
    if args.clave_column:
      clave_col = args.clave_column
    else:
        clave_col = find_header_column(ws, args.clave_header or "Clave")
        if not clave_col:
            print("No encontré la columna de Clave. Usa --clave_column para indicar el número de columna.")
            return


    # Abrir el .xlsx como zip
    with zipfile.ZipFile(args.excel, "r") as zipf:
        # Determinar índice de hoja (sheetN.xml)
        sheet_names = wb.sheetnames
        sheet_index = sheet_names.index(ws.title) + 1
        sheet_xml_path = f"xl/worksheets/sheet{sheet_index}.xml"

        try:
            sheet_xml = zipf.read(sheet_xml_path)
        except KeyError:
            print(f"No se encontró {sheet_xml_path}.")
            return

        # r:id del drawing en la hoja
        drawing_rel_id = find_sheet_drawing_rel_id(sheet_xml)
        if not drawing_rel_id:
            print("La hoja no tiene dibujos/imágenes embebidas.")
            return

        # Ruta al drawing.xml desde las relaciones de la hoja
        drawing_path = parse_sheet_rels_for_drawing(zipf, sheet_index)
        if not drawing_path:
            print("No se encontró el drawing.xml enlazado a la hoja.")
            return

        # Mapa: rId (embed) -> (row, col)
        anchors = parse_drawing_to_anchors(zipf, drawing_path)
        # Mapa: rId -> ruta media (imagen real)
        rmap = parse_drawing_rels(zipf, drawing_path)

        saved = 0
        skipped = 0

        for rId, (row, col) in anchors.items():
            media_path = rmap.get(rId)
            if not media_path:
                skipped += 1
                continue

            # Leer bytes de imagen
            try:
                img_bytes = zipf.read(media_path)
            except KeyError:
                skipped += 1
                continue

            # Obtener la Clave de esa fila
            clave = get_clave_for_row(ws, row, clave_col)
            if not clave:
                skipped += 1
                continue

            # Determinar extensión original
            ext = Path(media_path).suffix.lower()  # .png, .jpeg, .jpg, etc.
            # Normalizar a .jpg si quieres forzar, pero aquí respetamos el original
            out_path = Path(args.outdir) / f"{clave}{ext}"

            with open(out_path, "wb") as f:
                f.write(img_bytes)
            saved += 1
            print(f"Guardada: {out_path} (fila {row})")

        print(f"Listo. Guardadas: {saved}. Omitidas: {skipped}.")

if __name__ == "__main__":
    main()
