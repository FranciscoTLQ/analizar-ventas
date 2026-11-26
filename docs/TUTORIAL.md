# Tutorial: reportes de ventas de Mercado Libre y de la web

## Para qué sirve

Este proyecto genera dos reportes en Excel:

1. **Ventas de Mercado Libre.** Descarga las órdenes de un rango de fechas desde la API de Mercado Libre, junto con el detalle de cada pago en Mercado Pago.
2. **Ventas de la web.** Parte de un Excel con las ventas de la web, que se obtiene con una query a la base de producción. Con el `transaction_id` (el payment id) de cada venta, consulta el pago en Mercado Pago y agrega esos datos al reporte.

| Reporte | Script | Inputs | Output |
|---|---|---|---|
| **Mercado Libre** | `scripts/exportar_ventas_a_excel.py` | Rango de fechas y token de Mercado Libre | `datos/salida/ventas_crudas/ventas_columnas_<fecha_hora>.xlsx` |
| **Web** | `scripts/ventas_web_mercadopago.py` | Excel exportado de la query SQL (tipo `Result_1.xlsx`) y token de Mercado Pago de la web | El Excel que indiques con `--output` |

---

## 1. Preparación (una sola vez)

### Requisitos

- **Python 3.10 o superior**. Para comprobarlo, ejecutá `py --version`.
- Abrí la terminal (PowerShell o Git Bash) en la **raíz del proyecto**, que es la carpeta `analizar_ventas_vscode`. Todos los comandos de este tutorial se ejecutan desde ahí.

### Módulos de Python

Están listados en `requirements.txt`:

| Módulo | Para qué se usa |
|---|---|
| `requests` | Hacer las consultas a las APIs de Mercado Libre y Mercado Pago |
| `openpyxl` | Leer y escribir los archivos Excel |
| `tqdm` | Mostrar barras de progreso en la terminal |
| `tzdata` | Manejar la zona horaria de Argentina en Windows |

Para instalarlos:

```powershell
py -m pip install -r requirements.txt
```

Los scripts también usan dos archivos auxiliares del proyecto, que tienen que estar en la carpeta `scripts/`: `project_paths.py` y `jsons_a_excel.py`.

---

## 2. Cómo obtener los tokens

Los scripts piden el token al ejecutarse. Lo que escribas no se ve en pantalla y el token no se guarda en ningún archivo.

> No compartas los tokens ni los pegues en archivos del proyecto.

### Token de Mercado Libre (sirve también para Mercado Pago en las ventas de ML)

El token se renueva automáticamente y se guarda en la base **TLQ-api-digitalocean** (base `defaultdb`), en la tabla `mercado_libre_tokens`. Hay que usar el **último token generado** de la columna `access_token`.

1. En tu cliente de base de datos, abrí la conexión **TLQ-api-digitalocean**.
2. Ejecutá:

   ```sql
   SELECT access_token
   FROM defaultdb.mercado_libre_tokens
   ORDER BY id DESC
   LIMIT 1;
   ```

3. Copiá el valor completo. Empieza con `APP_USR-...`.

Tené en cuenta que el token vence a las pocas horas. Si vence en medio de una ejecución, el script pide uno nuevo: volvé a correr la query y pegá el token más reciente.

Para las ventas de Mercado Libre, el token de Mercado Pago es **el mismo**. Cuando el script lo pida, apretá Enter y se reutiliza.

### Token de Mercado Pago de la web

Está en las variables de entorno del proyecto Laravel de la API, en el droplet **tienda-loquieroaca** de DigitalOcean.

1. Entrá al droplet: <https://cloud.digitalocean.com/droplets/475985677?i=acca4f>
2. Abrí la opción **Web Console**.
3. Entrá a la carpeta del proyecto Laravel y mostrá el archivo `.env`:

   ```bash
   cd /var/www/html/api_tlq/
   cat .env
   ```

4. Buscá la línea `MP_ACCESS_TOKEN=` y copiá el valor que está después del `=`.

Para filtrar solo esa línea, en lugar de `cat .env` podés usar `grep MP_ACCESS_TOKEN .env`.

Este token tiene que ser el de la **cuenta web**. Con el de otra cuenta, las consultas devuelven `404 Pago no encontrado`.

---

## 3. Reporte de ventas de Mercado Libre

**Inputs:** el rango de fechas y el token de Mercado Libre.

```powershell
py scripts/exportar_ventas_a_excel.py --desde 2026-10-01 --hasta 2026-10-31
```

1. Cuando pida el **access token de Mercado Libre**, pegá el token obtenido de `mercado_libre_tokens`.
2. Cuando pida el **access token de Mercado Pago**, apretá Enter para usar el mismo.

Sobre las fechas:

- `--desde` y `--hasta` usan el formato `AAAA-MM-DD`. **Las dos fechas se incluyen**, en horario de Argentina. El filtro se aplica sobre la fecha de creación de la orden.
- Si omitís las fechas, se usan las que están por defecto dentro del script (`FECHA_DESDE` y `FECHA_HASTA`).

**Qué hace:**

1. Identifica al vendedor con `/users/me`.
2. Busca todas las órdenes del período, en todos sus estados.
3. Descarga el detalle de cada orden y de cada pago asociado.
4. Junta todo en un solo Excel.

**Output:** `datos/salida/ventas_crudas/ventas_columnas_<fecha_hora>.xlsx`. Las hojas principales son:

- `Ordenes`: el detalle de cada orden.
- `Pagos`: el detalle de cada pago en Mercado Pago.
- `Orden_pago`: la relación entre cada orden y sus pagos.
- `Errores`: las consultas que fallaron.

Si la descarga queda incompleta, el Excel se genera igual con lo que se pudo descargar. En ese caso, revisá las hojas `Indice` y `Errores`.

---

## 4. Reporte de ventas de la web

**Inputs:**

1. El Excel con las ventas de la web, que se genera con la query del punto 5.
2. El token de Mercado Pago de la web.

### Paso 1: generar el Excel desde la base de producción

1. En tu cliente de base de datos, abrí la conexión **TLQ-web-produccion** (base `tlq`). Es la base MySQL de la web en producción, no la de desarrollo.

   Los datos de la conexión (host, puerto, usuario) están en DBeaver: clic derecho en la conexión -> Editar conexión.

2. Abrí una consola sobre esa conexión, pegá la query del punto 5 y ajustá el **rango de fechas**.
3. Ejecutala y exportá el resultado **en formato Excel (.xlsx)**. El nombre del archivo no importa. Te sugerimos guardarlo en `datos/entrada/`, por ejemplo como `datos/entrada/Result_1.xlsx`.

### Paso 2: ejecutar el script

```powershell
py scripts/ventas_web_mercadopago.py datos/entrada/Result_1.xlsx --output datos/salida/ventas_web_octubre_2026.xlsx
```

Cuando lo pida, pegá el `MP_ACCESS_TOKEN` de la web. Si preferís no pegarlo cada vez, podés cargarlo en una variable de entorno antes de ejecutar el script:

```powershell
$env:MP_ACCESS_TOKEN = "APP_USR-..."
```

**Qué hace:** toma la columna `transaction_id` de cada fila, que es el payment id de Mercado Pago, y consulta `GET https://api.mercadopago.com/v1/payments/{transaction_id}`. Si un mismo pago aparece en varias filas, lo consulta una sola vez.

**Output**, con tres hojas:

- `Ventas web`: las filas originales del Excel, sin cambios.
- `Pagos`: todos los campos de cada pago que se pudo consultar. Para cruzar con las ventas, `Pagos.id` se relaciona con `transaction_id`.
- `HTTP`: el resultado de la consulta de cada fila. Indica en `__consulta` si fue `OK`, `SIN ID` o `ERROR`, y en `__observacion` el motivo.

**Opciones útiles:**

| Opción | Uso |
|---|---|
| `--output <ruta>` | Archivo de salida. **No puede existir previamente**: el script nunca sobrescribe. |
| `--sheet "<nombre>"` | Pestaña del Excel a leer. Por defecto usa la primera. |
| `--id-column <columna>` | Columna con el ID de pago. Por defecto es `transaction_id`. |

El script guarda el progreso cada 20 filas. Si lo cortás con Ctrl+C, o si el token vence (error 401), queda una salida parcial en la que las filas sin procesar figuran como `PENDIENTE`. Para completarla, volvé a ejecutar el script con otro nombre de salida.

---

## 5. Query SQL para el Excel de ventas web

Se ejecuta en **TLQ-web-produccion**. Lo único que normalmente hay que cambiar es el **rango de fechas** en el `WHERE`.

```sql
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

  -- RANGO DE FECHAS A MODIFICAR:
  --   desde: primer día incluido, a las 00:00:00 (>=)
  --   hasta: día siguiente al último día incluido, a las 00:00:00 (<)
  AND orders.created_at >= '2026-10-01 00:00:00'
  AND orders.created_at <  '2026-11-30 00:00:00'

ORDER BY orders.id DESC;
```

**Cómo funciona el rango de fechas:** la fecha de inicio se incluye (`>=`) y la de fin no (`<`). Por eso, para incluir un día completo, como fin hay que poner **el día siguiente** a las `00:00:00`.

Por ejemplo, con `< '2026-11-30 00:00:00'` el 30 de noviembre queda afuera. Para incluirlo, poné `< '2026-12-01 00:00:00'`.

Sobre el resultado de la query:

- Tiene dos columnas llamadas `id`: la de la orden y la del pago. Es normal y el script las conserva tal cual.
- Hay una fila por cada producto de la orden. Por eso un mismo `transaction_id` puede repetirse en varias filas.
- Si una orden no tiene pago, su `transaction_id` queda vacío y la fila aparece en la hoja `HTTP` como `SIN ID`.

---

## 6. Problemas frecuentes

| Mensaje | Causa y solución |
|---|---|
| `Token inválido o vencido` (401) | El token venció. Para Mercado Libre, volvé a consultar el último registro de `mercado_libre_tokens`. Para la web, revisá `MP_ACCESS_TOKEN` en el `.env` del droplet. |
| `Pago no encontrado para esta credencial` (404) | El token es de una cuenta distinta a la que cobró la venta. Para ventas web, usá el `MP_ACCESS_TOKEN` del `.env`. |
| `La salida ya existe` | Elegí otro nombre con `--output`. |
| `Debe existir una única columna transaction_id` | El Excel no tiene esa columna en la fila 1, o la tiene repetida. Revisá la exportación o usá `--id-column`. |
| `ModuleNotFoundError` | Faltan módulos. Ejecutá `py -m pip install -r requirements.txt`. |
