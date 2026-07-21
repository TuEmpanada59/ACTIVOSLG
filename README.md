# Activos LG — Base de datos del portafolio inmobiliario

Migración del archivo `BD_Activos_LG.xlsx` (una hoja plana de ~100 columnas)
a una base de datos relacional **normalizada, ordenada y coherente**, como
fundación para el futuro portal de gestión de activos.

## Estructura del repositorio

```
db/
  schema.sql          Esquema PostgreSQL (tablas, llaves, catálogos, semillas)
  views.sql           Vistas que replican los reportes del Excel (Exec, P&G, BD)
etl/
  importar_excel.py   Migra el Excel a SQLite, limpia datos y genera reporte de calidad
  requirements.txt
docs/
  modelo-de-datos.md  Diagrama ER, diccionario de datos y decisiones de diseño
  calidad-datos.md    Problemas encontrados en el Excel y cómo se resuelven
```

## Uso rápido

```bash
pip install -r etl/requirements.txt
python etl/importar_excel.py BD_Activos_LG.xlsx -o activos_lg.db
```

Esto genera:

- **`activos_lg.db`** — base SQLite lista para consultar (esquema + datos + vistas).
- **`reporte_calidad.csv`** — cada valor del Excel que no pudo interpretarse o
  fue corregido, con su fila y columna de origen.

Consultas de ejemplo:

```sql
-- Resumen ejecutivo por proyecto (equivale a la hoja "Exec")
SELECT * FROM v_resumen_proyecto ORDER BY arriendo_mes DESC;

-- Contratos próximos a vencer
SELECT * FROM v_proximos_vencimientos ORDER BY proximo_vencimiento LIMIT 20;

-- Vacancia y su costo mensual
SELECT * FROM v_vacancia ORDER BY area_total DESC;
```

## PostgreSQL (producción / portal)

El esquema está escrito en dialecto PostgreSQL (el ETL lo traduce a SQLite
automáticamente para trabajo local):

```bash
psql -d activos_lg -f db/schema.sql -f db/views.sql
# migrar los datos desde la SQLite generada:
pgloader activos_lg.db postgresql://usuario@localhost/activos_lg
```

## Números de la migración (validados contra el Excel)

725 inmuebles · 34 proyectos · 18 sociedades · 301 arrendatarios · 520 contratos ·
2.000 avalúos · 902 reglas de incremento · 2.682 egresos mensuales.
`v_resumen_proyecto` reproduce las cifras de la hoja "Exec" (arriendo mensual y
rental rate por proyecto coinciden al peso — ver `docs/modelo-de-datos.md`).

## Próximo paso: el portal

Con esta base, el portal puede construirse por módulos, todos ya soportados por
el esquema:

1. **Dashboard ejecutivo** — sobre `v_resumen_proyecto` (ocupación, arriendo, rental rate).
2. **Ficha del inmueble** — `v_inmueble_detalle` + historial de avalúos y transacciones.
3. **Gestión de contratos** — alertas de vencimiento e incremento (`v_proximos_vencimientos`).
4. **Vacancia y comercialización** — `v_vacancia` con costo de la vacancia.
5. **P&G proforma** — `v_pyg_proforma` por proyecto o consolidado.
6. **Depuración de datos** — cola de trabajo alimentada por `reporte_calidad.csv`.
