> Ejecutar los comandos desde la raiz del proyecto. Codigo en scripts/, entradas en datos/entrada/ y resultados por defecto en datos/salida/. Las rutas explicitas se interpretan desde la terminal.

# Convertir la exportación cruda a Excel

```powershell
py -m pip install -r requirements.txt
py scripts/jsons_a_excel.py
```

La carpeta predeterminada es
`datos/salida/ventas_crudas/2026-08-01_2026-08-31_20261014_094605_370543`.
También podés editar `CARPETA` en el script o indicar otra por consola:

```powershell
py scripts/jsons_a_excel.py "datos/salida/ventas_crudas/OTRA_CARPETA" --salida "datos/salida/ventas.xlsx"
```

No requiere tokens ni consultas a las APIs. Lee todos los JSON de la carpeta y
subcarpetas. Crea un archivo nuevo con fecha y hora dentro de la carpeta original
si no indicás `--salida`. No modifica los JSON ni reemplaza un Excel existente.

- **Ordenes**: una fila por JSON de orden, incluidas las tres respuestas HTTP 206.
- **Pagos**: una fila por JSON de pago.
- **Orden_pago**: relación entre órdenes y pagos según el índice.
- **Errores**, **Indice** e **Indice_ordenes**: estado y registros de la exportación.
- **Cuenta**: datos de la cuenta.
- **Busquedas**: campos de las búsquedas fuera de `results`.
- **Resultados_busqueda**: una fila por resultado, con archivo y posición original.
- **HTTP**: metadatos de las consultas. **Otros**: cualquier otro JSON encontrado.

Solo crea las hojas que tienen datos. Las búsquedas pueden repetir órdenes porque
incluyen páginas y rangos que se subdividieron; no se suman a las filas de Ordenes.

Todos los campos se convierten en columnas: `buyer.id`, `order_items[0].quantity`,
`payments[1].id`, etc. Cada posición de una lista queda separada. Se reúnen las
columnas de todos los registros, aunque un campo solo aparezca en uno de ellos.
`__archivo` permite rastrear la fuente de cada fila. Las columnas que empiezan
con `__` son datos agregados por el conversor.

Los IDs se guardan como texto, los importes como números y las fechas como su
texto ISO original para conservar el huso horario. `null` explícito queda como
texto `null`; un campo ausente queda vacío. Listas y objetos vacíos se representan
como `[]` y `{}`. Los números que exceden la precisión de Excel quedan como texto.
Los textos de más de 32000 caracteres se dividen en columnas `[parte 1]`, etc.
Los caracteres de control no admitidos por Excel se representan como `\uXXXX`.

El Excel tiene filtros, encabezados y paneles inmovilizados. Antes de publicar
el archivo, el script lo reabre y verifica las filas, columnas y ausencia de
fórmulas accidentales. Si algún JSON está mal formado, informa el archivo y
detiene la conversión sin omitirlo silenciosamente.
