from __future__ import annotations

import json
import os
import re
import tempfile
import unicodedata
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

import ifcopenshell
from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parent
IFC_FILE = ROOT / "ISL_CCPDRZ_ARQ_MOD_005_T_.ifc"
XLSX_FILE = ROOT / "ITEMIZADO G1.xlsx"
PORT = 8765


def normalize(value: Any) -> str:
    text = unicodedata.normalize("NFD", str(value or "").strip().lower())
    text = "".join(character for character in text if unicodedata.category(character) != "Mn")
    return re.sub(r"\s+", " ", text)


def number_or_none(value: Any) -> float | int | None:
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return value
    return None


def extract_materials(sheet: Any) -> list[dict[str, Any]]:
    materials: list[dict[str, Any]] = []
    in_materials = False
    columns: dict[str, int] | None = None

    for row in sheet.iter_rows(values_only=True):
        labels = [normalize(value) for value in row]
        joined = " ".join(label for label in labels if label)

        if not in_materials:
            if re.search(r"\ba\s*[-–]\s*materiales\b", joined):
                in_materials = True
            continue
        if re.search(r"\b[b-d]\s*[-–]", joined) or "subtotal" in joined:
            break

        code_column = next((i for i, label in enumerate(labels) if label in ("codigo", "codigo recurso")), None)
        description_column = next((i for i, label in enumerate(labels) if "descripcion recurso" in label), None)
        if code_column is not None and description_column is not None:
            columns = {
                "code": code_column,
                "description": description_column,
                "quantity": description_column + 1,
                "unit": description_column + 2,
                "unit_cost": description_column + 4,
                "total": description_column + 5,
            }
            continue
        if not columns:
            continue

        description = row[columns["description"]] if columns["description"] < len(row) else None
        if not isinstance(description, str) or not description.strip():
            continue
        code = row[columns["code"]] if columns["code"] < len(row) else ""
        materials.append({
            "code": str(code or "").strip(),
            "description": description.strip(),
            "quantity": number_or_none(row[columns["quantity"]]) if columns["quantity"] < len(row) else None,
            "unit": str(row[columns["unit"]] or "").strip() if columns["unit"] < len(row) else "",
            "unitCost": number_or_none(row[columns["unit_cost"]]) if columns["unit_cost"] < len(row) else None,
            "total": number_or_none(row[columns["total"]]) if columns["total"] < len(row) else None,
        })
    return materials


def load_budget_data() -> dict[str, Any]:
    workbook = load_workbook(XLSX_FILE, data_only=True, read_only=True)
    if "PPTO MODIFICADO" not in workbook.sheetnames:
        raise ValueError("No se encontró la hoja «PPTO MODIFICADO» en el Excel.")

    budget_sheet = workbook["PPTO MODIFICADO"]
    table_rows = budget_sheet.iter_rows(values_only=True)
    header_row = None
    headers: list[str] = []
    for row in table_rows:
        normalized = [normalize(value) for value in row]
        if "item" in normalized and any(name in normalized for name in ("designacion", "actividad")):
            header_row = row
            headers = normalized
            break
    if header_row is None:
        raise ValueError("No se encontró la tabla de partidas en «PPTO MODIFICADO».")

    item_column = headers.index("item")
    description_column = next(i for i, value in enumerate(headers) if value in ("designacion", "actividad"))
    unit_column = next((i for i, value in enumerate(headers) if value in ("u", "unidad")), None)
    quantity_column = next((i for i, value in enumerate(headers) if value in ("cant", "cantidad")), None)
    total_column = next((i for i, value in enumerate(headers) if value == "total"), None)
    value_columns = [i for i, value in enumerate(headers) if value in ("valor", "valor unitario")]
    unit_cost_column = value_columns[0] if value_columns else None

    items: list[dict[str, Any]] = []
    for row in table_rows:
        if item_column >= len(row) or description_column >= len(row):
            continue
        code_value = row[item_column]
        description = row[description_column]
        if not isinstance(code_value, (str, int, float)) or not isinstance(description, str):
            continue
        code = str(code_value).strip()
        if not re.fullmatch(r"\d+(?:\.\d+)*", code) or not description.strip():
            continue
        unit = row[unit_column] if unit_column is not None and unit_column < len(row) else None
        if not unit:
            continue
        items.append({
            "code": code,
            "description": description.strip(),
            "unit": str(unit).strip(),
            "quantity": number_or_none(row[quantity_column]) if quantity_column is not None and quantity_column < len(row) else None,
            "unitCost": number_or_none(row[unit_cost_column]) if unit_cost_column is not None and unit_cost_column < len(row) else None,
            "total": number_or_none(row[total_column]) if total_column is not None and total_column < len(row) else None,
            "materials": extract_materials(workbook[code]) if code in workbook.sheetnames else [],
        })

    workbook.close()
    if not items:
        raise ValueError("No se reconocieron partidas con código, descripción y unidad.")
    return {"source": XLSX_FILE.name, "items": items}


def load_model_codes(path: Path) -> dict[str, Any]:
    model = ifcopenshell.open(str(path))
    assignments: dict[str, set[str]] = {}
    for relation in model.by_type("IfcRelAssociatesClassification"):
        classification = relation.RelatingClassification
        raw_code = (
            getattr(classification, "Identification", None)
            or getattr(classification, "ItemReference", None)
            or ""
        )
        codes = set(re.findall(r"(?<!\d)\d+(?:\.\d+)*(?!\d)", str(raw_code)))
        if not codes:
            continue
        for product in relation.RelatedObjects:
            global_id = getattr(product, "GlobalId", None)
            if global_id:
                assignments.setdefault(global_id, set()).update(codes)

    return {
        "source": path.name,
        "codesByGuid": {guid: sorted(codes) for guid, codes in assignments.items()},
        "classifiedElements": len(assignments),
    }


def load_uploaded_model_codes(content: bytes) -> dict[str, Any]:
    temporary_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(suffix=".ifc", delete=False) as temporary_file:
            temporary_file.write(content)
            temporary_path = Path(temporary_file.name)
        return load_model_codes(temporary_path)
    finally:
        if temporary_path is not None:
            try:
                os.remove(temporary_path)
            except FileNotFoundError:
                pass


def send_json(handler: BaseHTTPRequestHandler, data: dict[str, Any]) -> None:
    body = json.dumps(data, ensure_ascii=False).encode("utf-8")
    handler.send_response(200)
    handler.send_header("Content-Type", "application/json; charset=utf-8")
    handler.send_header("Content-Length", str(len(body)))
    handler.send_header("Cache-Control", "no-store")
    handler.end_headers()
    handler.wfile.write(body)


class Handler(BaseHTTPRequestHandler):
    def do_GET(self) -> None:
        path = urlparse(self.path).path
        if path in ("/", "/index.html"):
            self.send_file(ROOT / "index.html", "text/html; charset=utf-8")
        elif path == "/api/model":
            self.send_file(IFC_FILE, "application/octet-stream")
        elif path == "/api/budget":
            try:
                send_json(self, load_budget_data())
            except Exception as error:
                self.send_error(500, f"No se pudo preparar el presupuesto: {error}")
        elif path == "/api/model-codes":
            try:
                send_json(self, load_model_codes(IFC_FILE))
            except Exception as error:
                self.send_error(500, f"No se pudieron leer los códigos del IFC: {error}")
        elif path == "/api/health":
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.end_headers()
            self.wfile.write(b'{"status":"ok"}')
        else:
            self.send_error(404, "Ruta no encontrada")

    def do_POST(self) -> None:
        if urlparse(self.path).path != "/api/model-codes":
            self.send_error(404, "Ruta no encontrada")
            return
        try:
            content_length = int(self.headers.get("Content-Length", "0"))
            if content_length <= 0 or content_length > 500 * 1024 * 1024:
                self.send_error(413, "Tamaño de IFC no válido.")
                return
            send_json(self, load_uploaded_model_codes(self.rfile.read(content_length)))
        except Exception as error:
            self.send_error(500, f"No se pudieron leer los códigos del IFC: {error}")

    def send_file(self, path: Path, content_type: str) -> None:
        if not path.is_file():
            self.send_error(404, f"No se encontró {path.name}")
            return
        size = path.stat().st_size
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(size))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        with path.open("rb") as file:
            while chunk := file.read(1024 * 1024):
                self.wfile.write(chunk)

    def log_message(self, format_string: str, *args: Any) -> None:
        print(f"{self.address_string()} - {format_string % args}")


if __name__ == "__main__":
    if not IFC_FILE.is_file() or not XLSX_FILE.is_file():
        raise SystemExit("No se encontraron los archivos IFC y Excel esperados en esta carpeta.")
    server = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    print(f"Web disponible en http://127.0.0.1:{PORT}")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nServidor detenido.")
    finally:
        server.server_close()
