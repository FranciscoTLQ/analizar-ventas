> Ejecutar los comandos desde la raiz del proyecto. Codigo en scripts/, entradas en datos/entrada/ y resultados por defecto en datos/salida/. Las rutas explicitas se interpretan desde la terminal.

# Ventas web: campos crudos de Mercado Pago

Ejecutar con las dependencias de requirements.txt y jsons_a_excel.py en la misma carpeta:

```powershell
py scripts/ventas_web_mercadopago.py datos/entrada/Result_5.xlsx --output datos/salida/ventas_web_crudas.xlsx
```

Pide el token de la cuenta web oculto o usa MP_ACCESS_TOKEN. No guarda el token.

- Ventas web: todas las filas originales, mismo orden y encabezados (incluidos los dos id); conserva valores guardados, no formulas ni formato.
- Pagos: una fila por pago unico exitoso, TODOS los campos crudos de la API, sin mp_, traducciones ni calculos. Ejemplos: id, status, transaction_amount, transaction_details.net_received_amount, fee_details[0].amount. Incluye campos nuevos presentes en cualquier respuesta.
- HTTP: resultado por fila original: __fila_excel, __transaction_id, endpoint, status_code, consultado_en, __consulta y __observacion. Campos __ son metadatos propios.

Relacionar transaction_id con Pagos.id. __fila_excel cuenta el encabezado como fila 1. Filas sin ID y errores quedan en Ventas web y HTTP, sin inventar pagos. Pagos solo se crea cuando hay respuestas correctas.

Reutiliza el mismo conversor de ventas_columnas_*.xlsx: puntos para objetos, indices [0] para listas; null explicito como texto null, campos ausentes vacios, listas/objetos vacios como [] y {}; IDs como texto, fechas ISO y precision decimal protegida. Textos largos se dividen. Filtros, encabezados y paneles inmovilizados. Verifica filas, columnas y ausencia de formulas accidentales al guardar.

Opciones: --sheet "Result 1", --id-column transaction_id, --output datos/salida/otro.xlsx. No sobrescribe archivos existentes ni modifica el original. Guarda cada 20 filas; Ctrl+C o 401 dejan salida parcial con filas PENDIENTE. Reejecutar desde el original con otro nombre. Codigo 2 indica filas a revisar o ejecucion parcial. Solo consulta ventas del Excel.

Result_5: 254 filas, 193 pagos unicos y 32 filas sin ID. No mezclar monedas al sumar.
API: GET https://api.mercadopago.com/v1/payments/{transaction_id}.
