#!/usr/bin/env python3
"""Enriquece ventas web con GET /v1/payments/{transaction_id}."""
import argparse
from project_paths import ENTRADA, SALIDA
from decimal import Decimal
import os
import re
import sys
import time
from datetime import datetime, timezone
from getpass import getpass
from pathlib import Path

import requests
from openpyxl import load_workbook
from jsons_a_excel import aplanar, preparar, escribir


def payment_id(value):
    if value is None or str(value).strip() == "":
        raise ValueError("Sin transaction_id")
    if isinstance(value, bool):
        raise ValueError("transaction_id inválido")
    if isinstance(value, (float, int)):
        if value != int(value) or value <= 0 or len(str(int(value))) > 15:
            raise ValueError("ID numérico inválido o con riesgo de pérdida de precisión; usar texto")
        value = str(int(value))
    value = str(value).strip()
    if not re.fullmatch(r"[0-9]+", value) or int(value) == 0:
        raise ValueError("transaction_id debe ser un ID de pago numérico de Mercado Pago")
    return value


class Client:
    def __init__(self, token):
        self.session = requests.Session()
        self.session.headers["Authorization"] = "Bearer " + token

    def get(self, pid):
        for attempt in range(5):
            try:
                response = self.session.get(
                    f"https://api.mercadopago.com/v1/payments/{pid}",
                    timeout=(15, 60), allow_redirects=False)
            except requests.RequestException:
                if attempt == 4:
                    return None, {}, "Error de conexión después de 5 intentos"
                time.sleep(2 ** attempt)
                continue
            if response.status_code in (429, 500, 502, 503, 504) and attempt < 4:
                retry = response.headers.get("Retry-After", "")
                time.sleep(min(int(retry), 60) if retry.isdigit() else 2 ** attempt)
                continue
            try:
                data = response.json(parse_float=Decimal)
            except ValueError:
                data = None
            if response.status_code == 200:
                if not isinstance(data, dict) or str(data.get("id")) != pid:
                    return 200, {}, "Respuesta de pago inválida o ID distinto al solicitado"
                return 200, data, ""
            reasons = {401: "Token inválido o vencido", 403: "Sin permisos para consultar este pago",
                       404: "Pago no encontrado para esta credencial; verificar cuenta e ID"}
            return response.status_code, {}, reasons.get(response.status_code,
                                                         f"Error HTTP {response.status_code}")


def result(pid, client):
    status, data, error = client.get(pid)
    metadata = {"__transaction_id": pid,
                "endpoint": f"https://api.mercadopago.com/v1/payments/{pid}",
                "status_code": status, "__consulta": "ERROR" if error else "OK",
                "__observacion": error,
                "consultado_en": datetime.now(timezone.utc).isoformat()}
    return preparar(aplanar(data)) if not error else None, metadata


def save(headers, rows, cache, controls, target):
    # La entrada tiene dos columnas 'id': se conserva por posici?n, sin un dict.
    # escribir acepta filas crudas de pagos y controles con el mismo formato del
    # conversor usado por ventas_columnas_*.xlsx.
    groups = {"Pagos": [p for p, _ in cache.values() if p is not None],
              "HTTP": list(controls.values())}
    # Los nombres internos ?nicos permiten preservar encabezados duplicados.
    keys = [f"__entrada_{i}" for i in range(len(headers))]
    groups["Ventas web"] = [dict(zip(keys, row)) for row in rows]
    escribir(groups, target, additional_sheets=["Ventas web"],
             header_labels={"Ventas web": dict(zip(keys, headers))})


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", nargs="?", default=str(ENTRADA / "Result_5.xlsx"))
    parser.add_argument("--output", default=str(SALIDA / "ventas_web_pagos.xlsx"))
    parser.add_argument("--sheet", help="Por defecto, primera pestaña")
    parser.add_argument("--id-column", default="transaction_id")
    args = parser.parse_args(argv)
    source, target = Path(args.input), Path(args.output)
    if source.resolve() == target.resolve():
        parser.error("La salida debe ser distinta de la entrada")
    if target.exists():
        parser.error("La salida ya existe; elegí otro nombre con --output")
    target.parent.mkdir(parents=True, exist_ok=True)
    book = load_workbook(source, read_only=True, data_only=True)
    try:
        if args.sheet and args.sheet not in book.sheetnames:
            parser.error(f"Pestaña inexistente. Disponibles: {book.sheetnames}")
        sheet = book[args.sheet] if args.sheet else book.worksheets[0]
        rows = list(sheet.iter_rows(values_only=True))
    finally:
        book.close()
    if not rows:
        parser.error("La hoja está vacía")
    headers = list(rows[0])
    matches = [i for i, h in enumerate(headers)
               if str(h or "").strip().casefold() == args.id_column.strip().casefold()]
    if len(matches) != 1:
        parser.error("Debe existir una única columna transaction_id (o la indicada con --id-column) en fila 1")
    token = os.environ.get("MP_ACCESS_TOKEN", "").strip() or getpass(
        "Access token de Mercado Pago de la cuenta WEB (no se guarda): ").strip()
    if not token:
        parser.error("El token no puede estar vacío")
    cache, stopped, errors = {}, False, 0
    controls = {r: {"__fila_excel": r, "__transaction_id": row[matches[0]],
                    "__consulta": "PENDIENTE"} for r, row in enumerate(rows[1:], 2)}
    client = Client(token)
    save(headers, rows[1:], cache, controls, target)
    try:
        for r, row in enumerate(rows[1:], 2):
            try:
                pid = payment_id(row[matches[0]])
                if pid not in cache:
                    cache[pid] = result(pid, client)
                _, metadata = cache[pid]
                values = dict(metadata, __fila_excel=r)
            except ValueError as exc:
                values = {"__fila_excel": r, "__transaction_id": row[matches[0]],
                          "__consulta": "SIN ID" if row[matches[0]] in (None, "") else "ID INV?LIDO",
                          "__observacion": str(exc)}
            controls[r] = values
            errors += values.get("__consulta") != "OK"
            if r % 20 == 0:
                save(headers, rows[1:], cache, controls, target)
                print(f"Procesadas {r - 1}/{len(rows) - 1} filas")
            if values.get("status_code") == 401:
                stopped = True
                print("Token inv?lido/vencido. Se conserva la salida parcial con filas PENDIENTE.")
                break
    except KeyboardInterrupt:
        stopped = True
        print("Interrumpido. Se conserva la salida parcial con filas PENDIENTE.")
    finally:
        client.session.close()
        save(headers, rows[1:], cache, controls, target)
    print(f"Salida: {target.resolve()}; pagos únicos consultados: {len(cache)}; filas a revisar: {errors}")
    return 2 if stopped or errors else 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (OSError, ValueError) as exc:
        print(f"No se pudo completar: {exc}", file=sys.stderr)
        sys.exit(1)
