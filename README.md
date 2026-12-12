# Órdenes de compra y servicio de la Municipalidad Metropolitana de Lima — 2025

Proyecto de práctica de análisis de datos con **Excel, Power Query, Power Pivot y Power BI**. El análisis parte de archivos mensuales reales y compara la evolución de las órdenes no anuladas con los registros que figuran como anulados.

**Autor:** Anthony Crisóstomo Oré.

## Objetivo

Responder tres preguntas:

1. ¿Cómo se distribuyen los montos y la cantidad de órdenes durante 2025?
2. ¿Qué proveedores concentran los mayores montos de órdenes no anuladas?
3. ¿Qué peso tienen las órdenes anuladas y qué registros explican sus mayores montos?

El proyecto incluye preparación de datos, controles de calidad, medidas DAX y dos versiones del informe: Excel y Power BI.

## Vista del informe

### Power BI

![Informe de Power BI con indicadores, evolución mensual y rankings de proveedores](docs/capturas/dashboard_powerbi.png)

### Excel

![Dashboard de Excel con indicadores, análisis mensual, proveedores y hallazgos](docs/capturas/dashboard_excel.png)

Las capturas corresponden a las versiones compartidas durante el desarrollo. Los archivos editables permiten consultar el informe y aplicar los filtros de mes y tipo de orden.

## Fuente y alcance

La fuente es la información pública de **órdenes de compra y servicios registrada en SEACE**, publicada por el OECE, antes OSCE:

- [Acceso oficial al portal de datos abiertos del OECE](https://www.gob.pe/14272-acceder-al-portal-de-datos-abiertos-del-osce).
- [Ficha del conjunto de datos: Órdenes de Compra y/o Servicios](https://www.datosabiertos.gob.pe/dataset/%C3%B3rdenes-de-compra-yo-servicios-de-las-entidades-organismo-supervisor-de-las-contrataciones-0).

Se utilizaron los doce archivos mensuales de 2025 y se delimitó el análisis a:

| Criterio | Selección |
| --- | --- |
| Entidad | Municipalidad Metropolitana de Lima |
| Periodo | 01/01/2025 a 31/12/2025, según `FECHA_DE_EMISION` |
| Moneda del conjunto analizado | Soles |
| Tipos de orden | Compra y servicio |
| Estados observados | Emitida, Comprometida, Devengada y Anulada |
| Identificador usado para contar | `ORDEN`, mediante recuento distinto dentro del alcance seleccionado |

**Los montos registrados no acreditan pagos realizados.** Los meses corresponden a la fecha de emisión; la base utilizada no permite identificar la fecha ni el motivo de anulación.

## Archivos del proyecto

| Archivo | Contenido |
| --- | --- |
| [Ordenes_MML_2025_Excel.xlsm](Ordenes_MML_2025_Excel.xlsm) | Dashboard de Excel, tablas dinámicas, consultas, guía y controles con macros |
| [Ordenes_MML_2025_PowerBI.pbix](Ordenes_MML_2025_PowerBI.pbix) | Modelo, medidas DAX e informe de Power BI |
| `MML_2025_Para_PowerBI.xlsx` (solo local) | Copia intermedia utilizada para la importación; no se incluye en el repositorio |
| `2025/` | Archivos mensuales originales conservados localmente, con sus nombres de descarga |
| `docs/capturas/` | Imágenes de los dashboards |

Los respaldos de trabajo no son entregables principales. Para reproducir la actualización, los archivos originales deben descargarse desde la fuente y la ruta debe configurarse en Power Query.

## Preparación y validación de datos

1. **Consolidación:** importación desde la carpeta de 2025 y combinación de los archivos mensuales mediante Power Query.
2. **Separación de consultas:** conservación de `Ordenes_Original` y creación de `Ordenes_Trabajo` como consulta de referencia para preparar el análisis.
3. **Tipos de datos:** tratamiento de RUC e identificadores como texto, montos como valores numéricos y fechas como fechas. Se corrigieron errores de conversión del identificador del contratista a número.
4. **Revisión de calidad:** comprobación de errores y vacíos en campos clave, filas idénticas, moneda y montos menores o iguales a cero dentro del conjunto seleccionado. No se eliminaron registros únicamente por repetir proveedor o número de orden.
5. **Tratamiento de estados:** conservación de las anuladas en la base y separación analítica mediante filtros y medidas. Una orden anulada no se consideró automáticamente un duplicado.
6. **Conciliación:** comparación de totales anuales y resultados mensuales entre Excel y Power BI. También se comprobaron combinaciones de mes y tipo de orden.

En Power BI se cargó `Ordenes_Trabajo`; las consultas de origen, transformación y revisión se conservaron como apoyo sin crear tablas innecesarias en el modelo.

## Modelo y medidas

El modelo utiliza una tabla de órdenes y una tabla `Calendario`, con un día por fila para 2025. La relación activa conecta `Calendario[Date]` con `Ordenes_Trabajo[FECHA_DE_EMISION]`, de uno a varios y con filtro desde Calendario hacia las órdenes.

Se añadieron año, número de mes y nombre de mes. El nombre de mes se ordena por su número para mantener la secuencia enero–diciembre.

Estas son algunas de las medidas construidas durante la práctica:

```dax
total_monto =
SUM(Ordenes_Trabajo[MONTO_TOTAL_ORDEN_ORIGINAL])

monto_anulado =
CALCULATE(
    [total_monto],
    Ordenes_Trabajo[ESTADOCONTRATACION] = "Anulada"
)

monto_no_anulado =
CALCULATE(
    [total_monto],
    Ordenes_Trabajo[ESTADOCONTRATACION] <> "Anulada"
)

cantidad_ordenes =
DISTINCTCOUNT(Ordenes_Trabajo[ORDEN])

cantidad_ordenes_no_anuladas =
CALCULATE(
    [cantidad_ordenes],
    Ordenes_Trabajo[ESTADOCONTRATACION] <> "Anulada"
)

promedio_monto_no_anulado =
DIVIDE([monto_no_anulado], [cantidad_ordenes_no_anuladas])
```

En este conjunto, “no anuladas” comprende Emitida, Comprometida y Devengada. No significa necesariamente que las órdenes estén pendientes de ejecución. Las medidas se definen por grupo de estado y responden a los filtros de mes y tipo de orden.

También se calcularon:

| Indicador | Definición |
| --- | --- |
| Porcentaje del monto en anuladas | Monto anulado / monto total registrado |
| Porcentaje de órdenes anuladas | Órdenes distintas anuladas / órdenes distintas totales |
| Participación del proveedor, no anuladas | Monto no anulado del proveedor / monto no anulado de todos los proveedores del mismo periodo y tipo seleccionado |
| Participación del proveedor, anuladas | Monto anulado del proveedor / monto anulado de todos los proveedores del mismo periodo y tipo seleccionado |

Para las participaciones se utilizó `REMOVEFILTERS` sobre el nombre del proveedor en el denominador. Así, el total no queda limitado al proveedor de la barra ni a los cinco proveedores visibles. Los porcentajes se aplican a su grupo correspondiente: monto anulado o no anulado.

## Resultados principales

Los siguientes resultados corresponden a **2025 completo, sin filtros adicionales**:

| Indicador | Resultado |
| --- | ---: |
| Monto total registrado, incluidos anulados | S/ 778.529.072,43 |
| Monto no anulado | S/ 733.313.717,62 |
| Órdenes distintas totales | 22.343 |
| Órdenes distintas no anuladas | 22.152 |
| Órdenes distintas anuladas | 191 |
| Monto de órdenes anuladas | S/ 45.215.354,81 |
| Porcentaje del monto en anuladas | 5,81 % |
| Porcentaje de órdenes anuladas | 0,85 % |
| Importe promedio por orden no anulada | S/ 33.103,73 |

### Concentración por proveedores

Los cinco proveedores con mayor monto no anulado reúnen el **39,99 %** de ese monto. INVERSIONES QUINTA HEEREN S.A. representa el **18,53 %**, con S/ 135.908.082,82.

### Pico de octubre

Octubre registra el mayor monto no anulado: **S/ 180.778.788,49**, con **4.125 órdenes distintas**. La orden `O/C-835-2025-OFICINA DE LOGISTICA`, descrita como “Edificio” y con estado Devengada, aporta **S/ 135.908.082,82**. El análisis de detalle permite identificar su aporte al pico sin atribuirle una causa no documentada.

### Anulaciones concentradas por importe

Las anuladas representan el **0,85 % de las órdenes**, pero el **5,81 % del monto registrado**. Una sola orden de ACROW CORPORATION OF AMERICA, por **S/ 30.873.823,20**, concentra el **68,28 % del monto de órdenes anuladas**.

En el detalle de ACROW aparecen dos órdenes diferentes con igual monto y descripción: una anulada y otra devengada. En BOIES SCHILLER FLEXNER LLP también se identificó una coincidencia de monto y descripción entre órdenes con fechas de emisión consecutivas. Son casos para investigar; la coincidencia no demuestra que una orden haya reemplazado a otra.

## Cómo abrir y actualizar

### Excel

1. Abrir `Ordenes_MML_2025_Excel.xlsm` en Excel de escritorio.
2. Consultar la hoja `Guia` y utilizar `01_Dashboard` para explorar resultados.
3. Para actualizar, conservar los doce archivos originales en una carpeta separada del libro y ajustar su ruta en Power Query si cambia la ubicación.
4. Seleccionar **Datos → Actualizar todo** y esperar a que finalicen las consultas y tablas dinámicas.
5. Restablecer los filtros a Todos y conciliar los indicadores con las tablas de apoyo.

Los desplegables personalizados de Excel utilizan macros. La hoja `Hoja2` alimenta el dashboard y conserva su nombre porque las macros la buscan por ese nombre.

### Power BI

1. Abrir `Ordenes_MML_2025_PowerBI.pbix` en Power BI Desktop.
2. Explorar los resultados con los filtros de mes de emisión y tipo de orden.
3. Para actualizar desde las fuentes, revisar la ruta en **Transformar datos**, aplicar los cambios y actualizar el informe.
4. Quitar las selecciones y comprobar los totales anuales de la tabla anterior.

Las consultas se importaron desde Excel a Power BI. Ambos archivos mantienen su propia copia de las consultas: modificar un paso en Excel no modifica automáticamente el paso de Power BI.

Como control adicional, agosto sin anuladas debe mostrar **S/ 70.057.393,70 y 662 órdenes**. Al seleccionar agosto y Orden de Servicio, debe mostrar **S/ 35.456.177,74 y 596 órdenes** en la versión analizada.

## Limitaciones y aprendizaje

- El análisis describe los registros publicados; no es una auditoría de contratación ni un análisis de pagos.
- Una anulación no demuestra ahorro, pérdida ni irregularidad. Tampoco prueba que la entidad haya desistido de la necesidad original.
- Se utiliza la fecha de emisión. No se conoce cuándo ocurrió una anulación ni su motivo.
- Los nombres de proveedores se usan para visualizar los rankings; una ampliación puede incorporar una dimensión de proveedores basada en identificadores para revisar variantes de nombre.
- El recuento distinto utiliza `ORDEN` dentro de una entidad y un año. Si se amplía el alcance, debe revisarse si se necesita una clave compuesta.
- Las actualizaciones de la fuente pueden modificar los valores. No se incluyó una comparación interanual.
- Los hallazgos anuales escritos son referencias del año completo y deben distinguirse de las cifras que cambian con los filtros.

El principal aprendizaje fue que un total correcto matemáticamente puede necesitar otra interpretación: sumar anuladas y no anuladas responde una pregunta distinta de analizar únicamente órdenes no anuladas. Documentar esa decisión fue parte del proyecto.
