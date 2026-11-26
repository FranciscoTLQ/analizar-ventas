#!/usr/bin/env python3
"""Convierte un CSV exportado de DBeaver a .xlsx para ventas_web_mercadopago.py.

Uso:
    python scripts/csv_a_xlsx.py datos/entrada/ventas_web_octubre.csv

Genera el .xlsx al lado del CSV, con el mismo nombre. Nunca sobrescribe.
Las columnas de IDs (id, transaction_id, flokzu_identifier, asin...) quedan
como texto para no perder dígitos; importes y cantidades quedan como números.
"""
import argparse
import csv
import re
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook

NUMERO = re.compile(r"-?\d+(\.\d+)?")
FECHA = re.compile(r"\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}(\.\d+)?")


def leer_texto(ruta):
    datos = ruta.read_bytes()
    for codificacion in ("utf-8-sig", "cp1252"):
        try:
            return datos.decode(codificacion)
        except UnicodeDecodeError:
            continue
    sys.exit("No se pudo leer el CSV (codificación desconocida).")


def es_columna_id(encabezado):
    h = (encabezado or "").strip().lower()
    return h == "id" or h.endswith("_id") or "identifier" in h or h == "asin"


def convertir(valor, es_id):
    if valor is None or valor == "" or valor.upper() == "NULL":
        return None
    if es_id:
        return valor
    if NUMERO.fullmatch(valor) and len(valor.replace("-", "").replace(".", "")) <= 15:
        return float(valor) if "." in valor else int(valor)
    if FECHA.fullmatch(valor):
        return datetime.fromisoformat(valor)
    return valor


def main():
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("csv")
    parser.add_argument("--output", help="Por defecto, mismo nombre con .xlsx")
    args = parser.parse_args()

    origen = Path(args.csv)
    destino = Path(args.output) if args.output else origen.with_suffix(".xlsx")
    if not origen.exists():
        sys.exit(f"No existe el archivo: {origen}")
    if destino.exists():
        sys.exit(f"Ya existe {destino}; borralo o usá --output con otro nombre.")

    texto = leer_texto(origen)
    try:
        dialecto = csv.Sniffer().sniff(texto[:5000], delimiters=",;\t")
    except csv.Error:
        dialecto = csv.excel
    filas = list(csv.reader(texto.splitlines(), dialecto))
    if not filas:
        sys.exit("El CSV está vacío.")

    encabezados = filas[0]
    ids = [es_columna_id(h) for h in encabezados]
    libro = Workbook()
    hoja = libro.active
    hoja.title = "Ventas web"
    hoja.append(encabezados)
    for fila in filas[1:]:
        hoja.append([convertir(v, ids[i] if i < len(ids) else False)
                     for i, v in enumerate(fila)])
    libro.save(destino)

    print(f"Listo: {destino}")
    print(f"{len(filas) - 1} filas, {len(encabezados)} columnas: {', '.join(encabezados)}")
    if not any(h.strip().lower() == "transaction_id" for h in encabezados):
        print("ATENCIÓN: no hay columna transaction_id; revisá la exportación.")


if __name__ == "__main__":
    main()
