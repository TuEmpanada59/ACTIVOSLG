# Calidad de datos — hallazgos en BD_Activos_LG.xlsx

Problemas detectados durante el análisis y la migración del Excel. El ETL
(`etl/importar_excel.py`) corrige lo corregible automáticamente y deja **todo**
registrado en `reporte_calidad.csv` (fila, columna, problema, valor original)
para que nada se pierda en silencio.

## Corregidos automáticamente por el ETL

| Problema | Ejemplo | Corrección |
|---|---|---|
| Categorías con espacios/mayúsculas inconsistentes | `Local` vs `Local `, `ARRENDADO` vs `Arrendado`, `parqueadero` vs `Parqueadero` | Normalización a catálogos y códigos únicos |
| Porcentajes en dos escalas distintas | `%LG = 49.8` pero `% Seguro = 0.0174` | Todo se normaliza a fracción 0–1 (692 valores normalizados) |
| Números como texto en formato colombiano | `  26.154.225 ` (con espacios duros) | Se interpretan puntos de miles y coma decimal |
| Errores de fórmula heredados | `#REF!` (13 filas en Sociedad), `#N/A`, `#DIV/0!` | Se cargan como NULL y quedan en el reporte (49 casos) |
| "Seguro?" con contenido mixto | `S`, `N`, `El Libertador`, `SURA`, `Sin garantía`, `PAGARÉ` | Separado en `asegurado` + `aseguradora` + observación |
| Ciudades sin tilde / variantes | `Medellin`, `Bogota` | Catálogo `ciudad` con nombre oficial y departamento |
| Columna "Fecha Avalúo" que trae años | `2026` en celda de fecha | Se guarda como `avaluo.anio` |
| Guion contable como valor | `-` en Admón Mes | NULL |

## Requieren decisión del negocio (quedan en el reporte)

| Problema | Detalle | Recomendación |
|---|---|---|
| **Matrículas inmobiliarias duplicadas** | `001-1306708`, `001-1306695`, `001-1306707` (2 filas c/u) y `1357649` (5 filas) | Verificar si son englobes/desenglobes o error de captura; luego activar restricción UNIQUE |
| **17 filas sin sociedad propietaria** | Incluye las 13 filas con `#REF!` | Identificar el propietario real de cada inmueble |
| **Incrementos en texto libre** (95 casos) | `22.63 POR CIENTO`, `5499000 MAS IPC MAS 2`, `DTF`, `Ipc mas 1` | Están cargados con tipo `OTRO` y el texto en `detalle`; tipificarlos manualmente |
| **"Fecha Saldo Leasing" con texto** (40 casos) | La celda dice `Vencimiento` en vez de una fecha | Completar la fecha real del saldo |
| **Garantías que no son aseguradoras** | `Depósito de Garantía`, `PAGARÉ`, `ACTA DE CONCILIACIÓN`, `A PRIORI` | Puede ameritar un campo `tipo_garantia` en `contrato` si el negocio distingue garantías ≠ seguros |
| **Proyectos "sufijados" como variantes** | `SAN NICOLAS ETAPA II-VENDIDO`, `-NA`, `-FUTURO`, `MAYORCA-VENTA`, `GRAN VIA MALL-VENDIDO` | El estado ya vive en `inmueble.estado`; conviene unificar estas variantes en un solo proyecto |
| **`Destinacion` vacía en 251 filas** | Principalmente parqueaderos y útiles | Definir destinación por defecto según tipo de inmueble |

## Cómo regenerar el reporte

```bash
python etl/importar_excel.py BD_Activos_LG.xlsx -o activos_lg.db --reporte reporte_calidad.csv
```

El CSV se abre directamente en Excel (UTF-8 con BOM) y puede filtrarse por
columna `problema` para repartir la depuración por responsable.
