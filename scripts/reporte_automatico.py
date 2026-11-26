#!/usr/bin/env python3
"""Genera de una sola vez el reporte de Mercado Libre y el de la web.

Uso normal (sin preguntas, apto para el Programador de tareas):
    python scripts/reporte_automatico.py

Para otro período:
    python scripts/reporte_automatico.py --desde 2026-11-01 --hasta 2026-11-15

Por defecto va desde FECHA_DESDE (en config.env) hasta hoy, ambas inclusive.
Los datos de conexión y los tokens se leen de config.env, en la raíz del
proyecto. Ese archivo queda solo en esta computadora: no se comparte.

No modifica nada en las bases: todas las conexiones se abren en modo
solo lectura. Reutiliza los scripts existentes sin cambiarlos.
"""
import argparse
import contextlib
import getpass
import os
import ssl
import sys
from collections import Counter
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal
from pathlib import Path

import pymysql
from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent))
import exportar_ventas_a_excel as reporte_ml  # noqa: E402
import ventas_web_mercadopago as reporte_web  # noqa: E402
from project_paths import ROOT, SALIDA  # noqa: E402

ARGENTINA = timezone(timedelta(hours=-3))
CONFIG = ROOT / "config.env"

QUERY_WEB = """
SELECT
    orders.id,
    orders.created_at,
    orders.grand_total,
    orders.payment_status,
    payments.id,
    payments.transaction_id,
    payments.amount,
    payments.status,
    payments.installments,
    payments.surcharge_percent,
    payments.surcharge_amount,
    payments.total_charged,
    payments.paid_at,
    products.name,
    products.asin,
    order_items.quantity,
    order_items.unit_amount,
    order_items.total_amount,
    order_items.flokzu_identifier
FROM orders
LEFT JOIN payments
    ON payments.order_id = orders.id
LEFT JOIN order_items
    ON order_items.order_id = orders.id
    AND order_items.deleted_at IS NULL
LEFT JOIN products
    ON products.id = order_items.product_id
WHERE flokzu_identifier IS NOT NULL
  AND orders.created_at >= %s
  AND orders.created_at <  %s
ORDER BY orders.id DESC
"""


class ConfigError(Exception):
    pass


# ---------------------------------------------------------------- utilidades

class Duplicador:
    """Escribe en pantalla y en el archivo de log a la vez."""

    def __init__(self, pantalla, log):
        self.destinos = (pantalla, log)
        self.pantalla, self.log = pantalla, log

    def write(self, texto):
        self.pantalla.write(texto)
        self.pantalla.flush()
        if "\r" not in texto:  # las barras de progreso no se guardan en el log
            self.log.write(texto)
            self.log.flush()

    def flush(self):
        for d in self.destinos:
            d.flush()

    def isatty(self):
        return False


def leer_config():
    if not CONFIG.exists():
        raise ConfigError(f"No existe {CONFIG}. Copiá config.ejemplo.env como config.env y completalo.")
    valores = {}
    for linea in CONFIG.read_text(encoding="utf-8-sig").splitlines():
        linea = linea.strip()
        if not linea or linea.startswith("#") or "=" not in linea:
            continue
        clave, valor = linea.split("=", 1)
        valores[clave.strip()] = valor.strip().strip('"').strip("'")
    return valores


def dato(config, clave):
    valor = config.get(clave, "")
    if not valor or valor.startswith("COMPLETAR"):
        raise ConfigError(f"Falta completar {clave} en config.env")
    return valor


def conectar(config, prefijo):
    """Conecta en solo lectura. Prueba con SSL y, si el servidor no lo usa, sin SSL."""
    parametros = dict(
        host=dato(config, f"{prefijo}_HOST"),
        port=int(dato(config, f"{prefijo}_PUERTO")),
        user=dato(config, f"{prefijo}_USUARIO"),
        password=dato(config, f"{prefijo}_PASSWORD"),
        database=dato(config, f"{prefijo}_BASE"),
        charset="utf8mb4",
        connect_timeout=20,
        read_timeout=300,
    )
    contexto = ssl.create_default_context()
    contexto.check_hostname = False
    contexto.verify_mode = ssl.CERT_NONE
    error = None
    for usar_ssl in (True, False):
        try:
            conexion = pymysql.connect(**parametros, ssl=contexto if usar_ssl else None)
            with conexion.cursor() as cursor:
                cursor.execute("SET SESSION TRANSACTION READ ONLY")
            return conexion
        except pymysql.err.OperationalError as exc:
            error = exc
            if exc.args and exc.args[0] in (1045, 1044, 1049):  # usuario, permisos o base mal
                break
    raise ConfigError(f"No se pudo conectar a {prefijo} ({parametros['host']}): {error}")


def token_ml(config):
    conexion = conectar(config, "DB_API")
    try:
        with conexion.cursor() as cursor:
            cursor.execute("SELECT access_token FROM mercado_libre_tokens ORDER BY id DESC LIMIT 1")
            fila = cursor.fetchone()
    finally:
        conexion.close()
    if not fila or not fila[0]:
        raise ConfigError("La tabla mercado_libre_tokens no devolvió ningún token")
    return str(fila[0]).strip()


@contextlib.contextmanager
def argumentos(lista):
    anteriores = sys.argv
    sys.argv = lista
    try:
        yield
    finally:
        sys.argv = anteriores


# ---------------------------------------------------------------- reportes

def correr_ml(config, desde, hasta, carpeta):
    print("\n=== 1/2 Reporte de Mercado Libre ===")
    print("Tomando el último token de Mercado Libre de la base...")
    token_ml(config)  # valida conexión y token antes de empezar
    original = getpass.getpass

    def responder(prompt=""):
        # Primera pregunta y renovaciones: siempre el token más reciente de la base.
        # Pregunta de Mercado Pago: se deja vacía para reutilizar el mismo.
        if "Mercado Pago" in prompt:
            return ""
        print("(token de Mercado Libre tomado automáticamente de la base)")
        return token_ml(config)

    getpass.getpass = responder
    try:
        with argumentos(["exportar_ventas_a_excel.py", "--desde", desde.isoformat(),
                         "--hasta", hasta.isoformat(), "--salida", str(carpeta)]):
            estado = reporte_ml.main()
    finally:
        getpass.getpass = original
    archivos = sorted(carpeta.glob("ventas_columnas_*.xlsx"))
    if not archivos:
        print("ATENCIÓN: el reporte de Mercado Libre no generó Excel.")
        return False
    archivos[-1].rename(carpeta / f"mercadolibre_{desde}_a_{hasta}.xlsx")
    if estado:
        print("ATENCIÓN: Mercado Libre quedó incompleto; revisá la hoja Errores.")
    return not estado


def valor_excel(valor):
    if isinstance(valor, Decimal):
        return float(valor)
    if isinstance(valor, bytes):
        return valor.decode("utf-8", "replace")
    return valor


def exportar_query_web(config, desde, hasta, destino):
    print("Consultando ventas en la base de la web...")
    inicio = datetime.combine(desde, datetime.min.time())
    fin = datetime.combine(hasta + timedelta(days=1), datetime.min.time())
    conexion = conectar(config, "DB_WEB")
    try:
        with conexion.cursor() as cursor:
            cursor.execute(QUERY_WEB, (inicio, fin))
            encabezados = [c[0] for c in cursor.description]
            filas = cursor.fetchall()
    finally:
        conexion.close()
    libro = Workbook()
    hoja = libro.active
    hoja.title = "Ventas web"
    hoja.append(encabezados)
    for fila in filas:
        valores = [valor_excel(v) for v in fila]
        # El transaction_id va como texto para no perder dígitos.
        i = encabezados.index("transaction_id")
        if valores[i] is not None:
            valores[i] = str(valores[i]).strip()
        hoja.append(valores)
    libro.save(destino)
    print(f"{len(filas)} filas exportadas de la base de la web.")
    return len(filas)


def generar_limpio(origen, destino):
    """Copia del reporte web solo con las filas cuyo pago se encontró (OK)."""
    libro = load_workbook(origen, read_only=True)
    ventas = list(libro["Ventas web"].iter_rows(values_only=True))
    http = list(libro["HTTP"].iter_rows(values_only=True))
    pagos = list(libro["Pagos"].iter_rows(values_only=True)) if "Pagos" in libro.sheetnames else []
    libro.close()
    columna = http[0].index("__consulta")
    fila_col = http[0].index("__fila_excel")
    ok = [i for i, f in enumerate(http[1:], 1) if len(f) > columna and f[columna] == "OK"]
    nuevo = Workbook()
    hojas = [("Ventas web", ventas[:1] + [ventas[i] for i in ok]),
             ("Pagos", pagos),
             ("HTTP", http[:1] + [http[i] for i in ok])]
    nuevo.remove(nuevo.active)
    for nombre, filas in hojas:
        if not filas:
            continue
        hoja = nuevo.create_sheet(nombre)
        for n, fila in enumerate(filas, 1):
            fila = list(fila)
            if nombre == "HTTP" and n > 1:
                fila[fila_col] = n
            hoja.append(fila)
    nuevo.save(destino)
    return len(ok)


def correr_web(config, desde, hasta, carpeta):
    print("\n=== 2/2 Reporte de la web ===")
    token = dato(config, "MP_WEB_ACCESS_TOKEN")
    entrada = carpeta / f"web_query_{desde}_a_{hasta}.xlsx"
    salida = carpeta / f"web_{desde}_a_{hasta}.xlsx"
    if exportar_query_web(config, desde, hasta, entrada) == 0:
        print("No hay ventas web en el período.")
        return True
    anterior = os.environ.get("MP_ACCESS_TOKEN")
    os.environ["MP_ACCESS_TOKEN"] = token
    try:
        reporte_web.main([str(entrada), "--output", str(salida)])
    except SystemExit as exc:
        if exc.code not in (0, None):
            print(f"El script de la web se detuvo: {exc}")
    finally:
        if anterior is None:
            os.environ.pop("MP_ACCESS_TOKEN", None)
        else:
            os.environ["MP_ACCESS_TOKEN"] = anterior
    if not salida.exists():
        print("ATENCIÓN: el reporte web no generó Excel.")
        return False

    libro = load_workbook(salida, read_only=True)
    http = list(libro["HTTP"].iter_rows(values_only=True))
    libro.close()
    c, o = http[0].index("__consulta"), http[0].index("__observacion")
    conteo = Counter(f[c] if len(f) > c else None for f in http[1:])
    print("Resultado web:", ", ".join(f"{k}: {v}" for k, v in conteo.items()))
    no_encontrados = sum(1 for f in http[1:] if len(f) > o and "no encontrado" in str(f[o]))
    if conteo.get("OK", 0) == 0 and no_encontrados:
        print("ATENCIÓN: ningún pago encontrado. MP_WEB_ACCESS_TOKEN no es el de la cuenta web.")
        return False
    limpias = generar_limpio(salida, carpeta / f"web_{desde}_a_{hasta}_limpio.xlsx")
    print(f"Versión limpia generada con {limpias} filas OK.")
    return conteo.get("PENDIENTE", 0) == 0


# ---------------------------------------------------------------- principal

def main():
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--desde", help="Primera fecha inclusive, AAAA-MM-DD (por defecto FECHA_DESDE de config.env)")
    parser.add_argument("--hasta", help="Última fecha inclusive, AAAA-MM-DD (por defecto hoy)")
    parser.add_argument("--solo", choices=["ml", "web"], help="Correr uno solo de los dos reportes")
    args = parser.parse_args()

    ahora = datetime.now(ARGENTINA)
    carpeta_base = SALIDA / "automatico"
    carpeta_base.mkdir(parents=True, exist_ok=True)
    log = (carpeta_base / "logs")
    log.mkdir(exist_ok=True)
    archivo_log = open(log / f"{ahora:%Y%m%d_%H%M%S}.log", "a", encoding="utf-8")
    sys.stdout = Duplicador(sys.__stdout__, archivo_log)
    sys.stderr = Duplicador(sys.__stderr__, archivo_log)

    try:
        config = leer_config()
        desde = date.fromisoformat(args.desde or dato(config, "FECHA_DESDE"))
        hasta = date.fromisoformat(args.hasta) if args.hasta else ahora.date()
        if desde > hasta:
            raise ConfigError("La fecha desde es posterior a la fecha hasta")
        carpeta = carpeta_base / f"{desde}_a_{hasta}_{ahora:%Y%m%d_%H%M%S}"
        n = 2
        while carpeta.exists():
            carpeta = carpeta_base / f"{desde}_a_{hasta}_{ahora:%Y%m%d_%H%M%S}_{n}"
            n += 1
        carpeta.mkdir(parents=True)
        print(f"Período: {desde:%d/%m/%Y} al {hasta:%d/%m/%Y} (inclusive)")
        print(f"Carpeta de salida: {carpeta}")

        resultados = {}
        for nombre, funcion in (("ml", correr_ml), ("web", correr_web)):
            if args.solo and args.solo != nombre:
                continue
            try:
                resultados[nombre] = funcion(config, desde, hasta, carpeta)
            except (ConfigError, pymysql.MySQLError, OSError, ValueError) as exc:
                print(f"ERROR en el reporte {nombre}: {exc}")
                resultados[nombre] = False

        print("\n=== Resumen ===")
        for nombre, bien in resultados.items():
            etiqueta = "Mercado Libre" if nombre == "ml" else "Web"
            print(f"{etiqueta}: {'OK' if bien else 'REVISAR'}")
        print(f"Archivos en: {carpeta}")
        return 0 if all(resultados.values()) else 1
    except (ConfigError, ValueError, OSError) as exc:
        print(f"ERROR: {exc}")
        return 1
    finally:
        sys.stdout, sys.stderr = sys.__stdout__, sys.__stderr__
        archivo_log.close()


if __name__ == "__main__":
    sys.exit(main())
