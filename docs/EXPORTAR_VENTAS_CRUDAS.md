> Ejecutar los comandos desde la raiz del proyecto. Codigo en scripts/, entradas en datos/entrada/ y resultados por defecto en datos/salida/. Las rutas explicitas se interpretan desde la terminal.

# Exportar ventas y pagos completos

Requiere Python 3.10 o superior. Desde la terminal de esta carpeta:

```powershell
py -m pip install -r requirements.txt
py scripts/exportar_ventas_crudas.py
```

El rango predeterminado es **1 al 31 de agosto de 2026**, inclusive, en horario
de Argentina (UTC-03:00). Se filtra por **fecha de creación de la orden** y se
incluyen todos los estados, incluso canceladas y pendientes. Los pagos se
consultan por los IDs asociados a cada orden, aunque sean de otro mes.

El script pide el token de Mercado Libre sin mostrarlo. Luego permite ingresar
un token de Mercado Pago o presionar Enter para probar con el mismo. No guarda
tokens ni solicita credenciales de la aplicación. Si un token vence (HTTP 401),
solicita otro por consola. Usá una terminal interactiva para el ingreso oculto.

Podés editar `FECHA_DESDE` y `FECHA_HASTA` en el script, o indicar otro rango:

```powershell
py scripts/exportar_ventas_crudas.py --desde 2026-08-01 --hasta 2026-08-31
py scripts/exportar_ventas_crudas.py --desde 2026-09-01 --hasta 2026-09-30 --salida datos/salida/exportaciones
```

## Archivos generados

Cada ejecución crea una carpeta nueva dentro de `datos/salida/ventas_crudas`:

- `ordenes/<order_id>.json`: cuerpo completo original de GET `/orders/{id}`.
- `pagos/<payment_id>.json`: cuerpo completo original de GET `/v1/payments/{id}`.
- `busquedas/`: todas las respuestas de búsqueda y paginación originales.
- `cuenta.json`: respuesta de `/users/me`, usada para identificar al vendedor.
- `*.http.json`: endpoint, parámetros, fecha de consulta y estado HTTP.
- `indice.json`: relación entre órdenes y pagos, archivos, estado y errores.

Los cuerpos se guardan tal como los devuelve la API, sin seleccionar campos ni
redondear importes. JSON es texto y puede abrirse en VS Code o Bloc de notas.
El índice es un archivo adicional generado por el script. Los pagos compartidos
se descargan una sola vez y se referencian desde todas las órdenes asociadas.

La búsqueda pagina y subdivide los rangos con más de 1000 resultados para evitar
offsets grandes. Reintenta fallos transitorios y límites de solicitudes. No
aplica filtros por estado ni exige que las órdenes tengan pagos.

## Cómo verificar el resultado

Revisá `estado` en `indice.json`: `completo` significa que se obtuvieron las
órdenes encontradas y todos los pagos que esas órdenes referencian. Si aparece
`incompleto`, revisá `errores`; el proceso también termina con código 1. Una
respuesta HTTP fallida se conserva en el archivo correspondiente cuando existe.
La descarga ya realizada queda guardada si interrumpís el proceso. Una nueva
ejecución vuelve a descargar el período en otra carpeta; no reanuda la anterior.

Un HTTP 403 de Mercado Pago requiere revisar permisos o usar un token habilitado
para esos pagos. El script no puede obtener campos que la API omita ni pagos que
no estén referenciados en la orden. No incluye endpoints adicionales de envíos,
facturación, notas, reclamos o movimientos contables.

Referencias oficiales:

- https://developers.mercadolibre.com.ar/en_us/order-management
- https://www.mercadopago.com.ar/developers/es/reference/online-payments/checkout-pro-preferences/get-payment/get
