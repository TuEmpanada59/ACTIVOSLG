# Modelo de datos — Activos LG

Diseño normalizado del portafolio inmobiliario que hoy vive en `BD_Activos_LG.xlsx`
(hoja "BD": ~100 columnas × 724 filas). El objetivo es una base **ordenada, coherente
y lista para un portal**: cada entidad del negocio tiene su propia tabla, los
catálogos eliminan los valores inconsistentes ("Local" vs "Local ", "ARRENDADO" vs
"Arrendado") y los reportes del Excel se reconstruyen con vistas SQL.

## Diagrama entidad–relación

```mermaid
erDiagram
    ciudad ||--o{ proyecto : "ubicado en"
    proyecto ||--o{ inmueble : "contiene"
    sociedad ||--o{ inmueble : "es propietaria de"
    tipo_inmueble ||--o{ inmueble : "clasifica"
    uso_inmueble ||--o{ inmueble : "clasifica"

    inmueble ||--o{ avaluo : "se valora en"
    inmueble ||--o{ transaccion : "se compra/vende en"
    inmueble ||--o{ leasing : "financiado por"
    inmueble ||--o{ egreso_mensual : "genera"
    inmueble ||--o{ contrato : "se arrienda por"

    entidad_financiera ||--o{ leasing : "otorga"
    concepto_egreso ||--o{ egreso_mensual : "tipifica"

    arrendatario ||--o{ contrato : "firma"
    categoria_marca ||--o{ arrendatario : "clasifica"
    aseguradora ||--o{ contrato : "asegura"

    contrato ||--o{ canon_historico : "historial de canon"
    contrato ||--o{ contrato_incremento : "regla de incremento por año"
    contrato ||--o{ contrato_pct_ventas : "% ventas por año"
```

## Entidades

| Tabla | Qué representa | Origen en el Excel |
|---|---|---|
| `sociedad` | Vehículo propietario (sociedad, fideicomiso, P.A.) con NIT y % de participación LG | Cols. Sociedad, NIT Sociedad, %LG |
| `proyecto` | Centro comercial / edificio / desarrollo | Cols. Proyecto, Dirección, Ciudad, Barrio, GLA |
| `inmueble` | Unidad individual (local, oficina, parqueadero…) con áreas, coeficiente y administración | Cols. Matrícula, No. Local, Nivel, Tipo, Estado, áreas… |
| `avaluo` | Historial de avalúos por inmueble/tipo/año (comercial y catastral) | Cols. Valor Comercial, Avalúo Catastral, Avalúo Catastral 2024… |
| `transaccion` | Compras y ventas con escritura pública | Cols. EP Adquisición/Venta, Vr., Comprador |
| `leasing` | Operaciones de leasing sobre el activo | Cols. Entidad Leasing, Vr., Cuota, Vencimiento, Recompra |
| `arrendatario` | Tercero que arrienda (NIT único, marca, categoría) | Cols. Arrendatario, NIT, Marca, Categoría |
| `contrato` | Contrato de arrendamiento inmueble ↔ arrendatario | Cols. Fecha contrato, Plazo, Vencimientos, Seguro, Comisiones… |
| `canon_historico` | Cada valor de canon en el tiempo (el vigente = fila más reciente) | Col. Cánon Actual Mensual |
| `contrato_incremento` | Regla de incremento por año de contrato (IPC, IPC+puntos, fijo) | Cols. Tipo Incremento + "Incremento Año 2…10" |
| `contrato_pct_ventas` | % de canon sobre ventas por año | Cols. "% VENTAS Año 1…5" |
| `egreso_mensual` | Gasto mensual por inmueble y concepto | Cols. Predial, Seguro, Com. Admón, SSPP, CAM, GMF, Fiducia |
| Catálogos | `ciudad`, `tipo_inmueble`, `uso_inmueble`, `categoria_marca`, `aseguradora`, `entidad_financiera`, `concepto_egreso`, `indice_economico`, `parametro` | valores dispersos en la hoja |

## Vistas (reemplazan las hojas del Excel)

| Vista | Reemplaza | Contenido |
|---|---|---|
| `v_inmueble_detalle` | Hoja **BD** | Una fila por inmueble con proyecto, propietario, avalúos vigentes, contrato y canon; calcula canon/m² y rental rate |
| `v_resumen_proyecto` | Hoja **Exec** | Nº de inmuebles, áreas total/arrendada/disponible, % ocupación, avalúos, arriendo/mes y rental rate por proyecto |
| `v_pyg_proforma` | Hoja **P&G Proforma** | Ingresos (canon, cuota admón) y egresos por concepto y proyecto |
| `v_proximos_vencimientos` | — | Contratos vigentes con próximos vencimientos/incrementos (alertas del portal) |
| `v_vacancia` | — | Inmuebles disponibles con área y costo mensual de la vacancia |
| `v_canon_vigente`, `v_area_inmueble` | — | Auxiliares: canon vigente por contrato y área total por inmueble |

## Decisiones de diseño

1. **Porcentajes como fracción (0–1).** El Excel mezcla `49.8` (=49.8 %) y `0.0626`
   (=6.26 %). En la BD todo porcentaje es fracción; el ETL normaliza y deja
   constancia en el reporte de calidad.
2. **Los valores derivados no se almacenan.** Canon/m², rental rate, área total,
   ocupación y "Vr. Catastral / Vr. Comercial" se calculan en vistas: nunca quedan
   desactualizados.
3. **Historial en vez de "columna del año".** "Avalúo Catastral" y "Avalúo
   Catastral 2024" se convirtieron en filas de `avaluo` con su año; los próximos
   avalúos son un `INSERT`, no una columna nueva.
4. **El canon es un historial.** Cada incremento agrega una fila a
   `canon_historico`; el vigente es la fila más reciente. Esto habilita análisis
   de crecimiento de canon que el Excel no permite.
5. **Incrementos pactados como filas.** Las 10 columnas "Incremento Año N" son
   filas `(contrato, año, tipo, puntos)`. `IPC + 2` se guarda como
   `IPC_MAS_PUNTOS, puntos_ipc = 2`; los textos libres quedan en `detalle` con
   tipo `OTRO` para revisión.
6. **La columna "Seguro?" se separó en tres campos.** `asegurado` (booleano),
   `aseguradora_id` (catálogo) y `pct_seguro`, porque el Excel mezclaba "S", "N",
   "El Libertador", "SURA", "Sin garantía"…
7. **Estados y destinaciones con dominio cerrado** (`CHECK`): `DISPONIBLE`,
   `ARRENDADO`, `VENDIDO`, `NO_DISPONIBLE`, `MI_CERRADA`; así desaparecen las
   variantes de mayúsculas/espacios.
8. **NITs como texto.** Conservan ceros a la izquierda y admiten dígito de
   verificación. `arrendatario.nit` es único (índice parcial).
9. **Matrícula inmobiliaria aún sin UNIQUE.** Es la llave natural del inmueble,
   pero el origen trae 4 matrículas duplicadas (7 filas). Cuando se depuren, el
   índice `idx_inmueble_matricula` debe volverse único parcial.
10. **Trazabilidad de la migración.** `inmueble.consecutivo_origen` conserva el
    "Consec." del Excel y el parámetro `FECHA_CORTE_MIGRACION` registra la fecha
    de corte de los datos migrados.

## Validación contra el Excel

El ETL se corrió contra `BD_Activos_LG.xlsx` y `v_resumen_proyecto` reproduce la
hoja "Exec":

| Proyecto | Arriendo/mes (Excel) | Arriendo/mes (BD) | Rental rate (Excel) | Rental rate (BD) |
|---|---|---|---|---|
| ZONA 2 SUR | 196.208.407 | 196.208.407 | 0,008411 | 0,008411 |
| C.CIAL PUNTO CLAVE | 691.579.846 | 691.579.846 | 0,007349 | 0,007349 |
| CENTRO EMPRESARIAL 2 | 122.205.296 | 122.205.296 | 0,006587 | 0,006587 |
| SAO PAULO PLAZA | 317.848.276 | 317.848.276 | 0,006876 | 0,006876 |

Totales migrados: 725 inmuebles, 34 proyectos, 18 sociedades, 301 arrendatarios,
520 contratos, 2.000 avalúos, 902 reglas de incremento, 2.682 egresos mensuales.
