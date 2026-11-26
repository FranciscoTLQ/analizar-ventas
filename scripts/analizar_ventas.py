#!/usr/bin/env python3
"""Consulta órdenes, packs, notas y pagos; genera un Excel para pegar en Sheets."""
import argparse
from project_paths import ENTRADA, SALIDA
import os
import re
import time
from datetime import datetime
from decimal import Decimal
from zoneinfo import ZoneInfo

import requests

TAB = "nros de venta sin match"
HEADERS = ["Tipo de ID (API)", "Estado de orden", "Pack ID asociado",
           "Motivo de cancelación", "Importe pagado (ARS)", "Intentos de pago",
           "Resultado de pagos", "Notas de orden", "Conclusión", "Fecha de consulta"]


class Api:
    def __init__(self, token=None, pause=0):
        self.token, self.pause = token, pause
        self.session = requests.Session()

    def call(self, method, url, **kwargs):
        for attempt in range(5):
            token = self.token
            try:
                response = self.session.request(
                    method, url, headers={"Authorization": "Bearer " + token},
                    timeout=(15, 60), **kwargs)
            except requests.RequestException:
                if attempt == 4:
                    raise RuntimeError("Error de conexión; ejecutá nuevamente para continuar.")
                time.sleep(2 ** attempt)
                continue
            time.sleep(self.pause)
            if response.status_code == 401:
                raise RuntimeError("Token vencido o inválido (401). Renovalo y volvé a ejecutar.")
            if response.status_code in (429, 500, 502, 503, 504):
                if attempt < 4:
                    retry = response.headers.get("Retry-After", "")
                    time.sleep(min(float(retry), 60) if retry.isdigit() else 2 ** attempt)
                    continue
                raise RuntimeError("API temporalmente no disponible; reintentá más tarde.")
            try:
                data = response.json()
            except ValueError:
                data = {}
            return response.status_code, data
        raise RuntimeError("No se pudo completar la consulta.")


def normalize(value):
    return str(value or "").strip().casefold()


def valid_id(value):
    text = str(value).strip()
    if not re.fullmatch(r"[0-9]+", text):
        raise RuntimeError(f"Identificador no entero: {text!r}. Corregilo en la hoja como texto.")
    return text


def inspect(code, api):
    base = "https://api.mercadolibre.com"
    order_status, order = api.call("GET", f"{base}/orders/{code}")
    pack_status, pack = api.call("GET", f"{base}/packs/{code}")
    note_status, notes = api.call("GET", f"{base}/orders/{code}/notes")
    errors = []
    if order_status == 200:
        kind = "order_id válido"
    elif pack_status == 200:
        kind = "pack_id válido"
    else:
        kind = "No confirmado"
        errors.append(f"orders HTTP {order_status}; packs HTTP {pack_status}")

    if order_status == 200 and pack_status == 200:
        kind = "order_id y pack_id válidos"

    orders = [order] if order_status == 200 else []
    if pack_status == 200 and not orders:
        for entry in pack.get("orders", []):
            oid = str(entry["id"])
            status, linked = api.call("GET", f"{base}/orders/{oid}")
            if status == 200:
                orders.append(linked)
            else:
                errors.append(f"Orden del pack {oid}: HTTP {status}")

    payment_ids = sorted({str(p["id"]) for o in orders for p in o.get("payments", [])})
    payments = []
    for pid in payment_ids:
        status, payment = api.call("GET", f"https://api.mercadopago.com/v1/payments/{pid}")
        if status == 200:
            payments.append(payment)
        else:
            errors.append(f"Pago {pid}: HTTP {status}")

    if note_status == 200:
        groups = notes if isinstance(notes, list) else [notes]
        note_count = sum(len(g.get("results", [])) for g in groups)
        note_summary = f"{note_count} nota(s)" if note_count else "Sin notas"
    elif order_status != 200 and pack_status == 200:
        note_summary = f"No aplica a pack; /orders/notes HTTP {note_status}"
    else:
        note_summary = f"No verificadas: HTTP {note_status}"
        errors.append(note_summary)

    if order_status == 200 and pack_status not in (200, 400, 404):
        errors.append(f"Consulta pack: HTTP {pack_status}")

    statuses = sorted({o.get("status", "sin estado") for o in orders})
    cancellations = sorted({
        str((o.get("cancel_detail") or {}).get("code") or "")
        for o in orders} - {""})
    packs = sorted({str(o["pack_id"]) for o in orders if o.get("pack_id")})
    if kind == "pack_id válido":
        packs = [code]

    currencies = {o.get("currency_id") for o in orders}
    paid = sum(Decimal(str(o.get("paid_amount") or 0)) for o in orders)
    paid_cell = float(paid) if orders and currencies == {"ARS"} else ""
    if orders and currencies != {"ARS"}:
        paid_cell = "; ".join(f"{o.get('currency_id')}: {o.get('paid_amount', 0)}" for o in orders)

    counts = {}
    for payment in payments:
        key = f"{payment.get('status', '?')} / {payment.get('status_detail', '')}"
        counts[key] = counts.get(key, 0) + 1
    payment_summary = "; ".join(f"{n} × {label}" for label, n in counts.items())
    if not payment_ids:
        payment_summary = "Sin pagos asociados" if orders else "No verificado"

    if errors:
        conclusion = "REVISAR: " + "; ".join(errors)
    elif orders and all(o.get("status") == "cancelled" for o in orders) and paid == 0:
        conclusion = "Compra no cobrada; orden cancelada"
        if cancellations == ["expired_order"]:
            conclusion = "Compra no cobrada; orden vencida"
    elif any(p.get("status") == "approved" for p in payments):
        conclusion = "Tiene pago aprobado; revisar conciliación"
    elif paid > 0:
        conclusion = "Registra importe pagado; revisar conciliación"
    else:
        conclusion = "Sin pago aprobado en consulta; revisar estado"

    # No inferir la causa de falta de match en MADRE.
    return [kind, "; ".join(statuses) or "No verificado",
            "; ".join(packs) or ("Sin pack (null)" if orders else "No verificado"),
            "; ".join(cancellations), paid_cell, len(payment_ids), payment_summary,
            note_summary, conclusion,
            datetime.now(ZoneInfo("America/Argentina/Buenos_Aires")).strftime("%Y-%m-%d %H:%M")]



def main():
    from pathlib import Path
    from getpass import getpass
    from openpyxl import load_workbook, Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    parser = argparse.ArgumentParser(description="Lee un Excel y genera resultados para copiar a Sheets.")
    parser.add_argument("input", nargs="?", default=str(ENTRADA / "entrada.xlsx"))
    parser.add_argument("--output", default=str(SALIDA / "resultado_ventas.xlsx"))
    parser.add_argument("--sheet", help="Por defecto, primera pestaña")
    args = parser.parse_args()
    source_path, output_path = Path(args.input), Path(args.output)
    if source_path.resolve() == output_path.resolve():
        parser.error("La salida debe ser diferente de la entrada.")
    book = load_workbook(source_path, data_only=True, read_only=True)
    if args.sheet and args.sheet not in book.sheetnames:
        parser.error(f"No existe la pestaña {args.sheet!r}. Disponibles: {book.sheetnames}")
    sheet = book[args.sheet] if args.sheet else book.worksheets[0]
    source = [list(row) for row in sheet.iter_rows(max_col=2, values_only=True)]
    book.close()
    while source and not any(v is not None for v in source[-1]):
        source.pop()
    if not source:
        parser.error("El archivo está vacío.")
    source = [[v if v is not None else "" for v in row] for row in source]
    for rn, row in enumerate(source[1:], 2):
        if not any(row):
            continue
        if not row[1]:
            combined = re.fullmatch(r"\s*(\d+)\s*(?:[|;,\t]\s*|\s+)(\S.*?)\s*", str(row[0]), re.IGNORECASE)
            if not combined:
                parser.error(f"Fila {rn}: indicá el estado en B, o junto al código en A.")
            row[0], row[1] = combined.groups()
        # Cualquier estado distinto de No encontrado (TLQV, VBIP u otro)
        # conserva su fila vacía en la salida y no se consulta.
    source = [row + [""] * 10 for row in source]
    pending = []
    for rownum, row in enumerate(source[1:], 2):
        if normalize(row[1]) != "no encontrado":
            continue
        code = valid_id(row[0])
        pending.append((rownum, code))
    token = (os.getenv("MELI_ACCESS_TOKEN") or getpass("Pegá el token de Mercado Libre (no se muestra): ")) if pending else ""
    if pending and not token.strip():
        parser.error("Falta el token.")
    api = Api(token=token.strip(), pause=0.15) if pending else None
    cache = {}
    output_path.parent.mkdir(parents=True, exist_ok=True)
    source[0][2:12] = HEADERS

    def save_excel():
        result = Workbook()
        paste = result.active
        paste.title = "PEGAR EN C1"
        for row in source:
            paste.append(row[2:12])
        for ws in (paste,):
            ws.freeze_panes = "A2"
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="24476B")
            for row in ws:
                for cell in row:
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
                    if isinstance(cell.value, str):
                        cell.data_type = "s"
            for col in range(1, ws.max_column + 1):
                ws.column_dimensions[get_column_letter(col)].width = 24
            ws.column_dimensions["G" if ws == paste else "I"].width = 65
            ws.column_dimensions["I" if ws == paste else "K"].width = 55
            for rn in range(2, ws.max_row + 1):
                ws.row_dimensions[rn].height = 45
        temp = output_path.with_name(output_path.stem + ".tmp.xlsx")
        result.save(temp)
        temp.replace(output_path)
        result.close()

    print(f"Seleccionadas: {len(pending)} filas; {len(set(c for _, c in pending))} códigos.")
    completed = 0
    try:
        for rownum, code in pending:
            values = cache.get(code)
            if not values or str(values[8]).startswith("REVISAR:"):
                values = inspect(code, api)
                cache[code] = values
            source[rownum-1][2:12] = values
            completed += 1
            print(f"Fila {rownum} | {code} | {values[8]}")
            if completed % 20 == 0:
                save_excel()
    finally:
        for rownum, _ in pending[completed:]:
            source[rownum-1][10] = "PENDIENTE: ejecución interrumpida"
        save_excel()
        print(f"Excel guardado: {output_path.resolve()}")
        print(f"Copiá A1:J{len(source)} de 'PEGAR EN C1' y pegá SOLO VALORES desde C1 en Sheets.")
        print("Conservá exactamente el orden de filas del Excel original; no ordenar ni filtrar al pegar.")
        print(f"Filas completadas en esta ejecución: {completed}/{len(pending)}")



if __name__ == "__main__":
    main()

