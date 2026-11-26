# Analisis y exportacion de ventas

Ejecutar desde esta carpeta. Los comandos usan `/` y funcionan en Git Bash y PowerShell.

## Carpetas

- `scripts/`: programas Python y utilidades compartidas.
- `docs/`: instrucciones de cada programa; `docs/LEEME.md` explica el analisis de ventas.
- `datos/entrada/`: Excel originales (`entrada.xlsx`, `Result_1.xlsx`, `Result_5.xlsx`).
- `datos/salida/`: resultados Excel; `ventas_crudas/` conserva las exportaciones existentes.
- `requirements.txt`: dependencias.

## Instalacion

```powershell
py -m pip install -r requirements.txt
```

## Ventas web: consultar pagos de Result_1

```powershell
py scripts/ventas_web_mercadopago.py datos/entrada/Result_1.xlsx --output datos/salida/ventas_web_result1.xlsx
```

La salida debe tener un nombre que no exista. Sin argumentos se usa Result_5.xlsx
como entrada y datos/salida/ventas_web_pagos.xlsx como salida.

## Mercado Libre: enero a julio de 2026

```powershell
py scripts/exportar_ventas_a_excel.py --desde 2026-01-01 --hasta 2026-07-31
```

Guarda el Excel en datos/salida/ventas_crudas/.

## Analizar ventas sin match

```powershell
py scripts/analizar_ventas.py
```

Lee datos/entrada/entrada.xlsx y genera datos/salida/resultado_ventas.xlsx.

## Consultar notas TLQV

```powershell
py scripts/consultar_notas_tlqv.py
```

Editar ORDER_IDS en el script. Genera datos/salida/notas_tlqv.xlsx.

## Exportar JSON o convertirlos a Excel

Consultar docs/EXPORTAR_VENTAS_CRUDAS.md y docs/JSONS_A_EXCEL.md.
Los archivos originales se conservaron con sus nombres; solo cambio su ubicacion.
Las rutas por defecto se calculan desde el proyecto. Las rutas pasadas por consola
se interpretan desde la carpeta actual.

Si habia una ejecucion iniciada antes de esta reorganizacion, puede terminar
escribiendo en la ubicacion anterior. Los nuevos comandos usan esta estructura.
