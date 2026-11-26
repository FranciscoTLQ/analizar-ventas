#!/usr/bin/env python3
"""Convierte una exportación cruda de ventas a Excel, sin consultar APIs."""
import argparse
from project_paths import ENTRADA, SALIDA
import json
import re
import sys
from datetime import datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

CARPETA = SALIDA / Path("ventas_crudas/2026-08-01_2026-08-31_20261014_094605_370543")
MAX_TEXTO = 32000
CONTROL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def aplanar(value, prefix="", out=None):
    """Conserva cada posición de las listas y todos los campos de los objetos."""
    if out is None:
        out = {}
    if isinstance(value, dict) and value:
        for key, child in value.items():
            # Las claves con puntos/corchetes se escapan para evitar colisiones.
            key = str(key).replace("\\", "\\\\").replace(".", "\\.").replace("[", "\\[").replace("]", "\\]")
            aplanar(child, f"{prefix}.{key}" if prefix else key, out)
    elif isinstance(value, list) and value:
        for n, child in enumerate(value):
            aplanar(child, f"{prefix}[{n}]", out)
    else:
        out[prefix or "valor"] = value
    return out


def valor_excel(field, value):
    if value is None:
        return "null"
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    if isinstance(value, bool):
        return value
    leaf = re.sub(r"\[\d+\]$", "", field.rsplit(".", 1)[-1])
    is_id = leaf == "id" or leaf.endswith("_id") or leaf in {"external_reference", "authorization_code"}
    if isinstance(value, int):
        return str(value) if is_id or len(str(abs(value))) > 15 else value
    if isinstance(value, Decimal):
        # Excel usa 15 dígitos significativos: valores mayores quedan como texto.
        return str(value) if is_id or len(value.as_tuple().digits) > 15 else float(value)
    if isinstance(value, str):
        return CONTROL.sub(lambda match: f"\\u{ord(match.group()):04x}", value)
    return value


def preparar(row):
    result = {}
    for key, value in row.items():
        value = valor_excel(key, value)
        if isinstance(value, str) and len(value) > MAX_TEXTO:
            for n, offset in enumerate(range(0, len(value), MAX_TEXTO), 1):
                result[f"{key} [parte {n}]"] = value[offset:offset + MAX_TEXTO]
        else:
            result[key] = value
    return result


def recoger(folder):
    groups = {}
    files = sorted(folder.rglob("*.json"))
    if not files:
        raise ValueError("La carpeta no contiene archivos JSON.")

    def add(sheet, relative, value, extra=None):
        row = {"__archivo": relative}
        if extra:
            row.update(extra)
        row.update(aplanar(value))
        groups.setdefault(sheet, []).append(preparar(row))

    for file_number, path in enumerate(files, 1):
        if file_number == 1 or file_number % 500 == 0:
            print(f"Leyendo JSON {file_number}/{len(files)}...", flush=True)
        relative = path.relative_to(folder).as_posix()
        try:
            data = json.loads(path.read_text(encoding="utf-8-sig"), parse_float=Decimal)
        except (ValueError, OSError) as exc:
            raise ValueError(f"No se pudo leer {relative}: {exc}") from exc
        if path.name.endswith(".http.json"):
            add("HTTP", relative, data)
        elif relative.startswith("ordenes/"):
            add("Ordenes", relative, data)
        elif relative.startswith("pagos/"):
            add("Pagos", relative, data)
        elif relative.startswith("busquedas/") and isinstance(data, dict):
            results = data.get("results", [])
            if not isinstance(results, list):
                raise ValueError(f"results no es una lista en {relative}")
            add("Busquedas", relative, {k: v for k, v in data.items() if k != "results"},
                {"__cantidad_resultados": len(results)})
            for position, order in enumerate(results):
                add("Resultados_busqueda", relative, order, {"__posicion": position})
        elif path.name == "indice.json" and isinstance(data, dict):
            add("Indice", relative, {k: v for k, v in data.items() if k not in {"ordenes", "errores"}})
            for position, order in enumerate(data.get("ordenes", [])):
                add("Indice_ordenes", relative, order, {"__posicion": position})
                for payment in order.get("pagos", []):
                    add("Orden_pago", relative, {"order_id": order.get("order_id"), **payment})
            for position, error in enumerate(data.get("errores", [])):
                add("Errores", relative, error, {"__posicion": position})
        elif path.name == "cuenta.json":
            add("Cuenta", relative, data)
        else:
            add("Otros", relative, data)
    return groups, len(files)


def escribir(groups, output, additional_sheets=None, header_labels=None):
    wb = Workbook(write_only=True)
    order = ["Ordenes", "Pagos", "Orden_pago", "Errores", "Indice", "Indice_ordenes",
             "Cuenta", "Busquedas", "Resultados_busqueda", "HTTP", "Otros"]
    order = list(additional_sheets or []) + order
    expected = {}
    for name in order:
        rows = groups.get(name)
        if not rows:
            continue
        columns = list(dict.fromkeys(key for row in rows for key in row))
        if len(columns) > 16384:
            raise ValueError(f"{name} supera el límite de 16384 columnas de Excel.")
        if len(rows) > 1048575:
            raise ValueError(f"{name} supera el límite de filas de Excel.")
        sheet = wb.create_sheet(name)
        sheet.freeze_panes = "C2"
        sheet.sheet_view.showGridLines = False
        for n, column in enumerate(columns, 1):
            sheet.column_dimensions[get_column_letter(n)].width = min(55, max(16, len(column) + 2))
        header = []
        for column in columns:
            label = (header_labels or {}).get(name, {}).get(column, column)
            cell = WriteOnlyCell(sheet, value=label)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="174A68")
            cell.data_type = "s"
            header.append(cell)
        sheet.append(header)
        for row in rows:
            cells = []
            for column in columns:
                value = row.get(column)
                cell = WriteOnlyCell(sheet, value=value)
                if isinstance(value, str):
                    # Evita que textos de los JSON se conviertan en fórmulas.
                    cell.data_type = "s"
                    cell.number_format = "@"
                elif isinstance(value, float):
                    cell.number_format = "#,##0.00########"
                cells.append(cell)
            sheet.append(cells)
        sheet.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{len(rows) + 1}"
        expected[name] = (len(rows), len(columns))
        print(f"{name}: {len(rows)} filas, {len(columns)} columnas")
    temporary = output.with_name(output.stem + ".tmp.xlsx")
    try:
        wb.save(temporary)
        check = load_workbook(temporary, read_only=True, data_only=False)
        try:
            for name, (rows, columns) in expected.items():
                count = 0
                for values in check[name].iter_rows(max_col=columns):
                    count += 1
                    if len(values) != columns or any(c.data_type == "f" for c in values):
                        raise ValueError(f"Verificación fallida en {name}.")
                if count != rows + 1:
                    raise ValueError(f"Cantidad de filas incorrecta en {name}.")
        finally:
            check.close()
        temporary.replace(output)
    finally:
        if temporary.exists():
            temporary.unlink()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("carpeta", nargs="?", type=Path, default=CARPETA)
    parser.add_argument("--salida", type=Path, help="Archivo .xlsx de destino")
    args = parser.parse_args()
    folder = args.carpeta.resolve()
    if not folder.is_dir():
        parser.error(f"No existe la carpeta: {folder}")
    output = args.salida or folder / f"ventas_columnas_{datetime.now():%Y%m%d_%H%M%S_%f}.xlsx"
    if output.suffix.lower() != ".xlsx":
        parser.error("La salida debe tener extensión .xlsx")
    if output.exists():
        parser.error("El archivo de salida ya existe. Elegí otro nombre.")
    try:
        groups, files = recoger(folder)
        output.parent.mkdir(parents=True, exist_ok=True)
        escribir(groups, output)
        print(f"JSON procesados: {files}")
        print(f"Excel generado: {output.resolve()}")
        return 0
    except (ValueError, OSError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
