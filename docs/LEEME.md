> Ejecutar los comandos desde la raiz del proyecto. Codigo en scripts/, entradas en datos/entrada/ y resultados por defecto en datos/salida/. Las rutas explicitas se interpretan desde la terminal.

# Analizar ventas: entrada simple → Excel para pegar

## Entrada

Archivo entrada.xlsx, primera pestaña. Fila 1: encabezados.
Podés usar dos columnas (recomendado):

| Código de referencia (external_reference) | TLQV |
| --- | --- |
| 2000017186329810 | No encontrado |
| 2000017187616564 | TLQV-15049 |

O una sola columna, con código y estado juntos en cada celda:
2000017186329810 | No encontrado
2000017187616564 | TLQV-15049

Un código solo no alcanza para distinguir encontrado de no encontrado.
Guardá los códigos como TEXTO para conservar los 16 dígitos.
Conservá TODAS las filas y su orden, incluidas las que ya tienen TLQV.
El programa ignora columnas adicionales si las hubiera.
Si B contiene fórmulas, el Excel debe incluir los resultados calculados
(por ejemplo, descargándolo desde Sheets).

## Ejecutar en VS Code

Abrí esta carpeta y ejecutá en la terminal:

    py -m pip install -r requirements.txt
    py scripts/analizar_ventas.py datos/entrada/entrada.xlsx

El programa pide tu token sin mostrarlo. No lo guarda.
También admite la variable de entorno MELI_ACCESS_TOKEN.
No requiere credenciales de Google.

Opciones:
    py scripts/analizar_ventas.py datos/entrada/entrada.xlsx --sheet "nros de venta sin match"
    py scripts/analizar_ventas.py datos/entrada/entrada.xlsx --output datos/salida/resultado.xlsx

Requiere Python 3.10 o superior.

## Salida y pegado

Genera resultado_ventas.xlsx con UNA sola pestaña: PEGAR EN C1.
Sus columnas A:J corresponden a las columnas C:L de tu Sheets:
tipo de ID, estado, pack, motivo de cancelación, importe pagado,
intentos, resultado de pagos, notas, conclusión y fecha.

- Fila 1: encabezados.
- Cada fila No encontrado: resultado de las consultas.
- Cada fila con TLQV o Encontrado: diez celdas VACÍAS.
- Conserva huecos, duplicados y posiciones, sin agrupar ni ordenar.

Copiá A1:J hasta la última fila indicada en la terminal, incluyendo los vacíos.
Pegá SOLO VALORES desde C1 en tu pestaña original de Sheets.
No copies solo las filas con resultados: desplazarías el análisis.
No ordenes, filtres, insertes ni elimines filas entre la entrada y el pegado.
El pegado reemplaza el bloque C:L, incluidos los vacíos.
No modifica las columnas A:B ni se conecta a Google.

## Consultas

Para cada código No encontrado:
- /orders/ID
- /packs/ID
- /orders/ID/notes
- /v1/payments/ID por cada pago asociado

Reutiliza resultados de códigos duplicados dentro de la ejecución.
Si el código es pack, consulta sus órdenes; no consulta notas de packs.
Conserva los errores como REVISAR, sin confundir falta de permisos con ID inválido.
No deduce la causa de ausencia en MADRE.

Guarda cada 20 filas y al terminar.
Si se interrumpe, genera salida parcial y marca las filas pendientes.
Ante token vencido, renovalo y ejecutá nuevamente; vuelve a consultar la entrada.
Cerrá el Excel de salida antes de ejecutar para permitir guardarlo.

Se probó con respuestas simuladas: orden cancelada, falta de permisos,
filas encontradas vacías, duplicados y entrada en una o dos columnas.

