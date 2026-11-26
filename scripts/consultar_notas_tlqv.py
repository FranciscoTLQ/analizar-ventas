#!/usr/bin/env python3
"""Consulta notas de las órdenes de ORDER_IDS y exporta sus TLQV a Excel."""
import os
from project_paths import SALIDA
import re
import time
from getpass import getpass
from pathlib import Path

import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

# Agregá más órdenes entre comillas, una por línea.
ORDER_IDS = [
    "2000016717430360",
    "2000016550538150",
    "2000016546910684",
    "2000016527248808",
    "2000016517784910",
    "2000016504042934",
    "2000016499704008",
    "2000016499036734",
    "2000016487954380",
    "2000016478915314",
    "2000016468187234",
    "2000016468067886",
    "2000016440966328",
    "2000016439178268",
    "2000016435059248",
    "2000016434998274",
    "2000016426711844",
    "2000016423157366",
    "2000016423157366",
    "2000016421533462",
    "2000016408573464",
    "2000016408360606",
    "2000016408364116",
    "2000016408364114",
    "2000016408360604",
    "2000016406673550",
    "2000016405840806",
    "2000016401935758",
    "2000016388821114",
    "2000016388397154",
    "2000016380579230",
    "2000016379486966",
    "2000016376885840",
    "2000016374385354",
    "2000016337908382",
    "2000016337908382",
    "2000016326221380",
    "2000016317900794",
    "2000016317120074",
    "2000016312231746",
    "2000016305330854",
    "2000016303944688",
    "2000016300337152",
    "2000016288547452",
    "2000016282922808",
    "2000016274367100",
    "2000016260871314",
    "2000016255217306",
    "2000016255182604",
    "2000016207859648",
    "2000016182674820",
    "2000016181616912",
    "2000016166472770",
    "2000016158796422",
    "2000016158794688",
    "2000016158800278",
    "2000016157804470",
    "2000016151398030",
    "2000016151360800",
    "2000016127862386",
    "2000016127862386",
    "2000016121515976",
    "2000016109754852",
    "2000016109754850",
    "2000016109756634",
    "2000016109749726",
    "2000016109751474",
    "2000016109439492",
    "2000016109004228",
    "2000016100416224",
    "2000016099974534",
    "2000016084893722",
    "2000016068763532",
    "2000016062062738",
    "2000016062062740",
    "2000016062062736",
    "2000016062055166",
    "2000016057736684",
    "2000016023365880",
    "2000016023365878",
    "2000016023365876",
    "2000016023365874",
    "2000016015243494",
    "2000016013338912",
    "2000016011214854",
    "2000016004572136",
    "2000015994927520",
    "2000015994696562",
    "2000015982410226",
    "2000015975078406",
    "2000015963947936",
    "2000015961196100",
    "2000015941966492",
    "2000015941966492",
    "2000015936204738",
    "2000015935055740",
    "2000015935067092",
    "2000015935067088",
    "2000015935068714",
    "2000015935055734",
    "2000015930763062",
    "2000015922930272",
    "2000015922930270",
    "2000015922930276",
    "2000015922926840",
    "2000015922926842",
    "2000015922925236",
    "2000015919815692",
    "2000015918303462",
    "2000015916827054",
    "2000015916602994",
    "2000015905721638",
    "2000015903194034",
    "2000015898989596",
    "2000015896638344",
    "2000015896635270",
    "2000015896631652",
    "2000015896631654",
    "2000015896631648",
    "2000015896640046",
    "2000015890579716",
    "2000015871543508",
    "2000015867367882",
    "2000015828849596",
    "2000015826855472",
    "2000015820971528",
    "2000015803800014",
    "2000015787342626",
    "2000015726218578",
    "2000015680307574",
    "2000015660075666",
    "2000015648854476",
    "2000015617741254",
    "2000015602373710",
    "2000015602209228",
    "2000015570281502",
    "2000015530371564",
    "2000015529529146",
    "2000015478424520",
    "2000015362535006",
    "2000015311018750",
    "2000015310500792",
    "2000015266803442",
    "2000015255454562",
    "2000015252961568",
    "2000015252651202",
    "2000015247793554",
    "2000015212063900",
    "2000015182007312",
    "2000015158145132",
    "2000015088352672",
    "2000015075377926",
    "2000015075377926",
    "2000015072915490",
    "2000015043307658",
    "2000015039118204",
    "2000015034710708",
    "2000015033520738",
    "2000015025269074",
    "2000015025269074",
    "2000015020251268",
    "2000015009421082",
    "2000015007711614",
    "2000015005892382",
    "2000014997026978",
    "2000014990699940",
    "2000014659471250",
    "2000014659476910",
    "2000014546942464",
]
OUTPUT = SALIDA / "notas_tlqv.xlsx"
PATTERN = re.compile(r"(?<![A-Za-z0-9])TLQV\s*[-–—]\s*(\d+)(?![A-Za-z0-9])", re.I)


def extract_notes(payload):
    groups = payload if isinstance(payload, list) else [payload]
    if not groups or not all(isinstance(g, dict) and isinstance(g.get("results"), list)
                             for g in groups):
        raise ValueError("Formato inesperado de respuesta; revisar manualmente.")
    notes = [item for group in groups for item in group["results"]]
    if not all(isinstance(n, dict) and isinstance(n.get("note"), str) for n in notes):
        raise ValueError("Formato inesperado de las notas.")
    texts = [n["note"] for n in notes]
    codes = list(dict.fromkeys(
        "TLQV-" + match
        for text in texts for match in PATTERN.findall(text)
    ))
    return codes, texts


def get_notes(session, order_id):
    url = f"https://api.mercadolibre.com/orders/{order_id}/notes"
    for attempt in range(5):
        try:
            response = session.get(url, timeout=(15, 45))
        except requests.RequestException:
            if attempt == 4:
                raise RuntimeError("Error de conexión luego de 5 intentos.")
            time.sleep(2 ** attempt)
            continue
        if response.status_code == 401:
            raise PermissionError("Token vencido o inválido (HTTP 401).")
        if response.status_code == 429 or response.status_code >= 500:
            if attempt < 4:
                delay = response.headers.get("Retry-After", "")
                time.sleep(min(int(delay), 60) if delay.isdigit() else 2 ** attempt)
                continue
        if response.status_code != 200:
            return response.status_code, None
        try:
            return 200, response.json()
        except ValueError:
            raise RuntimeError("La API devolvió una respuesta que no es JSON.")
    raise RuntimeError("No se pudo completar la consulta.")


def save(rows):
    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Notas TLQV"
    ws.append(["Order ID", "TLQV encontrados", "Cantidad de notas", "Resultado", "Texto de notas"])
    for values in rows:
        ws.append(values)
    for row in ws:
        for cell in row:
            if isinstance(cell.value, str):
                cell.data_type = "s"
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="24476B")
    for col, width in {"A": 24, "B": 35, "C": 20, "D": 48, "E": 70}.items():
        ws.column_dimensions[col].width = width
    for cell in ws["A"][1:]:
        cell.number_format = "@"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    temporary = OUTPUT.with_name(OUTPUT.stem + ".tmp.xlsx")
    wb.save(temporary)
    wb.close()
    temporary.replace(OUTPUT)


def main():
    token = os.getenv("MELI_ACCESS_TOKEN") or getpass("Token de Mercado Libre (no se muestra): ")
    if not token.strip():
        raise SystemExit("Falta el token.")
    if any(not re.fullmatch(r"\d+", oid) for oid in ORDER_IDS):
        raise SystemExit("Todos los order_id deben ser strings que contengan solo dígitos.")

    rows = [[oid, "", None, "Pendiente", ""] for oid in ORDER_IDS]
    cache = {}
    with requests.Session() as session:
        session.headers["Authorization"] = "Bearer " + token.strip()
        try:
            for index, oid in enumerate(ORDER_IDS):
                if oid not in cache:
                    try:
                        status, payload = get_notes(session, oid)
                        if status == 200:
                            codes, notes = extract_notes(payload)
                            result = ("TLQV encontrado" if codes else
                                      "Sin TLQV en las notas" if notes else "Sin notas")
                            cache[oid] = ["; ".join(codes), len(notes), result,
                                          "\n".join(notes)[:32767]]
                        else:
                            result = {
                                403: "HTTP 403: acceso denegado; no se verificaron notas",
                                404: "HTTP 404: recurso no encontrado",
                                429: "HTTP 429: límite de consultas",
                            }.get(status, f"HTTP {status}: consulta fallida")
                            cache[oid] = ["", None, result, ""]
                    except PermissionError:
                        rows[index][3] = "HTTP 401: token inválido; consulta pendiente"
                        raise
                    except (RuntimeError, ValueError) as exc:
                        cache[oid] = ["", None, str(exc), ""]
                    time.sleep(0.15)
                rows[index] = [oid] + cache[oid][:]
                print(f"{index + 1}/{len(ORDER_IDS)} | {oid} | {rows[index][1] or rows[index][3]}")
                save(rows)
        except PermissionError as exc:
            print(f"DETENIDO: {exc} Renovalo y volvé a ejecutar.")
        except KeyboardInterrupt:
            print("\nInterrumpido: se guardarán los resultados parciales.")
        finally:
            save(rows)
    print(f"Excel guardado: {OUTPUT}")
    print("Los TLQV repetidos dentro de una misma orden aparecen una sola vez.")


if __name__ == "__main__":
    main()

