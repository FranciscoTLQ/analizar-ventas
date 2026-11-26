#!/usr/bin/env python3
"""Exporta ventas y pagos de un período y los consolida en un Excel de columnas."""
import argparse
from project_paths import ENTRADA, SALIDA
import getpass
import json
import re
import sys
import time
from contextlib import ExitStack
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory

import requests
from tqdm import tqdm
from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

# Fechas inclusivas, en horario de Argentina. También admiten opciones por consola.
FECHA_DESDE = "2026-08-01"
FECHA_HASTA = "2026-08-31"
ARGENTINA = timezone(timedelta(hours=-3))
ML = "https://api.mercadolibre.com"
MP = "https://api.mercadopago.com"
LIMITE = 50
# Dividir rangos grandes evita depender del límite de offset de orders/search.
MAX_RESULTADOS_POR_RANGO = 1000


class ExportError(Exception):
    pass


def guardar_json(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_suffix(".tmp")
    temporary.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    temporary.replace(path)


def pedir_token(prompt):
    token = getpass.getpass(prompt).strip()
    if not token:
        raise ExportError("El token no puede estar vacío.")
    return token


class Api:
    def __init__(self, ml_token, mp_token, root):
        self.tokens = {ML: ml_token, MP: mp_token}
        self.root = root
        self.session = requests.Session()

    def get(self, base, endpoint, relative, params=None):
        """Guarda el cuerpo original, incluso para respuestas HTTP fallidas."""
        for attempt in range(5):
            try:
                response = self.session.get(
                    base + endpoint, params=params,
                    headers={"Authorization": "Bearer " + self.tokens[base]},
                    timeout=(15, 60), allow_redirects=False,
                )
            except requests.RequestException:
                if attempt == 4:
                    raise ExportError(f"Sin conexión al consultar {endpoint}.") from None
                time.sleep(2 ** attempt)
                continue
            if response.status_code == 401:
                tqdm.write(f"Token inválido o vencido para {base}. Ingresá uno nuevo.")
                self.tokens[base] = pedir_token("Nuevo access token: ")
                continue
            path = self.root / relative
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(response.content)
            guardar_json(path.with_suffix(".http.json"), {
                "endpoint": base + endpoint, "params": params,
                "status_code": response.status_code,
                "consultado_en": datetime.now(ARGENTINA).isoformat(),
                "content_type": response.headers.get("Content-Type"),
            })
            if response.status_code in (429, 500, 502, 503, 504) and attempt < 4:
                retry_after = response.headers.get("Retry-After", "")
                delay = min(float(retry_after), 60) if retry_after.isdigit() else 2 ** attempt
                time.sleep(delay)
                continue
            if response.status_code != 200:
                raise ExportError(f"HTTP {response.status_code} al consultar {endpoint}; respuesta en {relative}.")
            try:
                return response.json()
            except ValueError:
                raise ExportError(f"Respuesta no JSON al consultar {endpoint}; guardada en {relative}.") from None
        raise ExportError(f"No se pudo autenticar la consulta {endpoint}.")


def identificador(value):
    result = str(value)
    if not re.fullmatch(r"[0-9]+", result):
        raise ExportError("La API devolvió un identificador inválido.")
    return result


def iso(value):
    return value.isoformat(timespec="milliseconds")


def buscar_ordenes(api, seller, start, end):
    """Intervalos inclusivos a milisegundos; subdivisión y deduplicación por ID."""
    found = {}
    sequence = 0

    def page(a, b, offset):
        nonlocal sequence
        sequence += 1
        data = api.get(ML, "/orders/search", f"busquedas/{sequence:06d}.json", {
            "seller": seller, "order.date_created.from": iso(a),
            "order.date_created.to": iso(b), "limit": LIMITE, "offset": offset,
            "sort": "date_asc",
        })
        if not isinstance(data, dict) or not isinstance(data.get("results"), list):
            raise ExportError("Formato inesperado en orders/search.")
        total = data.get("paging", {}).get("total")
        if not isinstance(total, int) or total < 0:
            raise ExportError("La búsqueda no devolvió un total válido.")
        return data, total

    def subdividir(a, b):
        milliseconds = round((b - a).total_seconds() * 1000)
        if milliseconds < 1:
            raise ExportError(
                f"No se pudo obtener una busqueda consistente entre {iso(a)} y {iso(b)}.")
        midpoint = a + timedelta(milliseconds=milliseconds // 2)
        visit(a, midpoint)
        visit(midpoint + timedelta(milliseconds=1), b)

    def visit(a, b):
        data, total = page(a, b, 0)
        if total > MAX_RESULTADOS_POR_RANGO:
            subdividir(a, b)
            return
        # No incorporar una pagina hasta verificar el intervalo completo.
        # Si la API repite ordenes, consultar intervalos menores en vez de abortar.
        range_orders = {}
        offset = 0
        consistent = True
        while True:
            results = data["results"]
            if not results and offset < total:
                consistent = False
                break
            for order in results:
                oid = identificador(order.get("id"))
                range_orders[oid] = order
            offset += len(results)
            if offset >= total:
                break
            data, next_total = page(a, b, offset)
            if next_total != total:
                consistent = False
                break
        if not consistent or len(range_orders) != total:
            tqdm.write(
                f"Paginacion inconsistente entre {iso(a)} y {iso(b)}; "
                "reintentando en intervalos mas pequenos.")
            subdividir(a, b)
            return
        new_count = len(range_orders.keys() - found.keys())
        found.update(range_orders)
        search_bar.update(new_count)

    with tqdm(desc="Buscando ordenes", unit="orden", dynamic_ncols=True) as search_bar:
        visit(start, end)
    return found


def exportar_jsons(args):
    try:
        start = datetime.combine(date.fromisoformat(args.desde), datetime.min.time(), ARGENTINA)
        end = datetime.combine(date.fromisoformat(args.hasta) + timedelta(days=1), datetime.min.time(), ARGENTINA)
        end -= timedelta(milliseconds=1)
    except ValueError:
        raise ExportError("Usá fechas válidas con formato AAAA-MM-DD.") from None
    if start > end:
        raise ExportError("La fecha desde debe ser anterior o igual a hasta.")
    ml_token = pedir_token("Access token de Mercado Libre (oculto): ")
    mp_token = getpass.getpass("Access token de Mercado Pago (Enter para usar el mismo): ").strip() or ml_token
    root = Path(args.salida) / f"{args.desde}_{args.hasta}_{datetime.now(ARGENTINA):%Y%m%d_%H%M%S_%f}"
    root.mkdir(parents=True, exist_ok=False)
    api = Api(ml_token, mp_token, root)
    index = {"desde": iso(start), "hasta": iso(end), "criterio": "order.date_created",
             "estado": "en_progreso", "ordenes": [], "errores": []}
    index_path = root / "indice.json"
    guardar_json(index_path, index)
    print("Descargando datos temporales para generar el Excel...")
    payment_cache = {}
    download_resources = ExitStack()
    try:
        user = api.get(ML, "/users/me", "cuenta.json")
        seller = identificador(user.get("id"))
        index["seller_id"] = seller
        print("Buscando órdenes del período (todos los estados)...")
        orders = buscar_ordenes(api, seller, start, end)
        index["total_ordenes_encontradas"] = len(orders)
        guardar_json(index_path, index)
        download_bar = download_resources.enter_context(tqdm(
            orders.items(), total=len(orders), desc="Descargando ordenes y pagos",
            unit="orden", dynamic_ncols=True))
        for oid, search_order in download_bar:
            download_bar.set_postfix(orden=oid, pagos=len(payment_cache), refresh=False)
            entry = {"order_id": oid, "archivo": f"ordenes/{oid}.json", "pagos": []}
            index["ordenes"].append(entry)
            try:
                order = api.get(ML, f"/orders/{oid}", entry["archivo"])
                entry["estado"] = "descargada"
            except ExportError as exc:
                entry["estado"] = "error"
                index["errores"].append({"order_id": oid, "error": str(exc)})
                # La búsqueda también contiene pagos; intentar obtenerlos aunque falle el detalle.
                order = search_order
            ids = {identificador(p["id"]) for p in search_order.get("payments", []) if p.get("id") is not None}
            ids.update(identificador(p["id"]) for p in order.get("payments", []) if p.get("id") is not None)
            for pid in sorted(ids):
                if pid not in payment_cache:
                    payment = {"payment_id": pid, "archivo": f"pagos/{pid}.json"}
                    try:
                        api.get(MP, f"/v1/payments/{pid}", payment["archivo"])
                        payment["estado"] = "descargado"
                    except ExportError as exc:
                        payment["estado"] = "error"
                        payment["error"] = str(exc)
                        index["errores"].append({"payment_id": pid, "error": str(exc)})
                    payment_cache[pid] = payment
                entry["pagos"].append(payment_cache[pid])
            guardar_json(index_path, index)
        index["estado"] = "completo" if not index["errores"] else "incompleto"
    except (ExportError, KeyboardInterrupt) as exc:
        index["estado"] = "incompleto"
        index["errores"].append({"error": str(exc) or "Interrumpido por el usuario."})
        print(f"Exportación interrumpida: {index['errores'][-1]['error']}")
    finally:
        download_resources.close()
        index["finalizado_en"] = datetime.now(ARGENTINA).isoformat()
        guardar_json(index_path, index)
        api.session.close()
    print(f"Estado: {index['estado']}. Órdenes: {len(index['ordenes'])}. Pagos únicos: {len(payment_cache)}.")
    return root, 0 if index["estado"] == "completo" else 1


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

    for path in tqdm(files, desc="Leyendo JSON", unit="archivo", dynamic_ncols=True):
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
        for row in tqdm(rows, desc=f"Excel: {name}", unit="fila", dynamic_ncols=True):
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
        print("Comprimiendo y guardando Excel...", flush=True)
        wb.save(temporary)
        check = load_workbook(temporary, read_only=True, data_only=False)
        try:
            for name, (rows, columns) in expected.items():
                count = 0
                for values in tqdm(check[name].iter_rows(max_col=columns), total=rows + 1, desc=f"Verificando: {name}", unit="fila", dynamic_ncols=True):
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
    parser.add_argument("--desde", default=FECHA_DESDE, help="Primera fecha inclusive, AAAA-MM-DD")
    parser.add_argument("--hasta", default=FECHA_HASTA, help="Última fecha inclusive, AAAA-MM-DD")
    parser.add_argument("--salida", type=Path, default=SALIDA / "ventas_crudas", help="Carpeta donde guardar únicamente el Excel")
    parser.add_argument("--carpeta-json", type=Path,
                        help="Consolidar una exportación existente sin consultar APIs ni pedir tokens")
    args = parser.parse_args()
    started = time.perf_counter()
    print("Tiempo restante estimado por etapa; tiempo total real al finalizar.")
    with ExitStack() as resources:
        try:
            if args.carpeta_json is not None:
                folder = args.carpeta_json.resolve()
                if not folder.is_dir():
                    raise ValueError(f"No existe la carpeta: {folder}")
                status = 0
            else:
                temporary = resources.enter_context(TemporaryDirectory(prefix="ventas_excel_"))
                download_args = argparse.Namespace(**vars(args))
                download_args.salida = Path(temporary)
                folder, status = exportar_jsons(download_args)
            destination = args.carpeta_json.resolve() if args.carpeta_json is not None else args.salida
            output = destination / f"ventas_columnas_{datetime.now(ARGENTINA):%Y%m%d_%H%M%S_%f}.xlsx"
            if output.exists():
                raise ValueError(f"El archivo de salida ya existe: {output}")
            if status:
                index = json.loads((folder / "indice.json").read_text(encoding="utf-8"))
                if not index.get("ordenes"):
                    reason = "; ".join(error.get("error", "") for error in index.get("errores", []))
                    raise ExportError(f"No se descargaron ordenes. No se generara un Excel vacio. {reason}")
            groups, files = recoger(folder)
            output.parent.mkdir(parents=True, exist_ok=True)
            escribir(groups, output)
            print(f"JSON procesados: {files}")
            print(f"Excel generado: {output.resolve()}")
            if status:
                print("ATENCIÓN: la descarga quedó incompleta. El Excel contiene los JSON disponibles; revisá Indice y Errores.")
            return status
        except (ExportError, ValueError, OSError, EOFError) as exc:
            print(f"Error: {exc}", file=sys.stderr)
            return 1
        finally:
            elapsed = round(time.perf_counter() - started)
            hours, rest = divmod(elapsed, 3600)
            minutes, seconds = divmod(rest, 60)
            print(f"Tiempo total de ejecucion: {hours:02d}:{minutes:02d}:{seconds:02d}")


if __name__ == "__main__":
    sys.exit(main())
