> Ejecutar los comandos desde la raiz del proyecto. Codigo en scripts/, entradas en datos/entrada/ y resultados por defecto en datos/salida/. Las rutas explicitas se interpretan desde la terminal.

# Exportar ventas a Excel en un solo paso

El script `exportar_ventas_a_excel.py` es autónomo: reúne la descarga de
`exportar_ventas_crudas.py` y la conversión de `jsons_a_excel.py`.
Los scripts originales se conservan.

Requiere Python 3.10 o superior y las dependencias del proyecto:

```powershell
py -m pip install -r requirements.txt
py scripts/exportar_ventas_a_excel.py --desde 2026-09-01 --hasta 2026-09-30
```

Las fechas son inclusivas, en horario de Argentina. Se usa la fecha de creación
de la orden y se incluyen todos los estados. También podés editar `FECHA_DESDE`
y `FECHA_HASTA` al principio del script; sus valores iniciales son agosto de 2026.

Se solicita el token de Mercado Libre de forma oculta y, después, el de Mercado
Pago (Enter para usar el mismo). Los tokens no se guardan.

Cada ejecución guarda únicamente `ventas_columnas_<fecha>_<hora>.xlsx` dentro
de `datos/salida/ventas_crudas`. Para elegir otra carpeta agregá `--salida datos/salida/exportaciones`.
Los JSON, sus metadatos HTTP y el índice se usan en una carpeta temporal del
sistema que se elimina al finalizar, incluso si ocurre un error o se interrumpe
el proceso con Ctrl+C. No quedan JSON de la ejecución en la carpeta de salida.
El cierre forzado del proceso o del equipo puede impedir la limpieza temporal.

Para descargar enero a julio de 2026, inclusive:

```powershell
py scripts/exportar_ventas_a_excel.py --desde 2026-01-01 --hasta 2026-07-31
```

El Excel conserva las hojas, el orden de columnas, los tipos de celdas y el
formato del conversor original: encabezados, filtros y paneles inmovilizados.
Los campos anidados se expanden a columnas; los IDs se conservan como texto.
Las hojas y columnas presentes dependen de los JSON del período consultado.

Si hay errores de descarga, genera el Excel con los JSON disponibles, muestra
una advertencia y termina con código 1. Revisá las hojas `Indice` y `Errores`.
Un JSON inválido detiene la conversión e informa el archivo afectado.

Para regenerar un Excel sin descargar datos ni ingresar tokens:

```powershell
py scripts/exportar_ventas_a_excel.py --carpeta-json "datos/salida/ventas_crudas/2026-08-01_2026-08-31_20261014_094605_370543"
```

Ese modo crea otro Excel en la carpeta indicada, sin reemplazar el anterior.
No vuelve a consultar las APIs; el estado de la descarga original se conserva
en los datos del índice.

### Progreso y tiempos

Las barras muestran avance, tiempo transcurrido y tiempo restante estimado por
etapa: descarga de ordenes y pagos, lectura de JSON, escritura y verificacion.
La busqueda inicial muestra un contador sin ETA porque el total es desconocido.
La compresion final muestra un aviso sin porcentaje. El tiempo total real se
informa al finalizar. No se estima el tiempo global porque las etapas tienen
costos diferentes y dependen de la API y del volumen de datos.
Actualiza las dependencias con `py -m pip install -r requirements.txt`.
