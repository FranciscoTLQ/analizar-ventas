#!/usr/bin/env python3
"""Exporta respuestas crudas de órdenes de Mercado Libre y sus pagos."""
import argparse
from project_paths import ENTRADA, SALIDA
import getpass
import json
import re
import sys
import time
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

import requests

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
                print(f"Token inválido o vencido para {base}. Ingresá uno nuevo.")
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

    def visit(a, b):
        data, total = page(a, b, 0)
        if total > MAX_RESULTADOS_POR_RANGO:
            milliseconds = round((b - a).total_seconds() * 1000)
            if milliseconds < 1:
                raise ExportError("Demasiadas órdenes en un milisegundo: no se puede paginar con seguridad.")
            midpoint = a + timedelta(milliseconds=milliseconds // 2)
            visit(a, midpoint)
            visit(midpoint + timedelta(milliseconds=1), b)
            return
        range_ids = set()
        offset = 0
        while True:
            results = data["results"]
            if not results and offset < total:
                raise ExportError("Paginación incompleta: página vacía antes de alcanzar el total.")
            for order in results:
                oid = identificador(order.get("id"))
                range_ids.add(oid)
                found[oid] = order
            offset += len(results)
            if offset >= total:
                break
            data, next_total = page(a, b, offset)
            if next_total != total:
                raise ExportError("El total de órdenes cambió durante la búsqueda. Volvé a ejecutar.")
        if len(range_ids) != total:
            raise ExportError("La búsqueda devolvió órdenes duplicadas o faltantes. Volvé a ejecutar.")

    visit(start, end)
    return found


def ejecutar(args):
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
    print(f"Salida: {root.resolve()}")
    payment_cache = {}
    try:
        user = api.get(ML, "/users/me", "cuenta.json")
        seller = identificador(user.get("id"))
        index["seller_id"] = seller
        print("Buscando órdenes del período (todos los estados)...")
        orders = buscar_ordenes(api, seller, start, end)
        index["total_ordenes_encontradas"] = len(orders)
        guardar_json(index_path, index)
        for n, (oid, search_order) in enumerate(orders.items(), 1):
            print(f"[{n}/{len(orders)}] Orden {oid}")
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
        index["finalizado_en"] = datetime.now(ARGENTINA).isoformat()
        guardar_json(index_path, index)
        api.session.close()
    print(f"Estado: {index['estado']}. Órdenes: {len(index['ordenes'])}. Pagos únicos: {len(payment_cache)}.")
    print(f"Índice: {index_path.resolve()}")
    return 0 if index["estado"] == "completo" else 1


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--desde", default=FECHA_DESDE, help="Primera fecha inclusive, AAAA-MM-DD")
    parser.add_argument("--hasta", default=FECHA_HASTA, help="Última fecha inclusive, AAAA-MM-DD")
    parser.add_argument("--salida", default=str(SALIDA / "ventas_crudas"), help="Carpeta de exportaciones")
    args = parser.parse_args()
    try:
        return ejecutar(args)
    except (ExportError, EOFError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
