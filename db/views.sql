-- ============================================================================
-- ACTIVOS LG — Vistas de consulta y reportes
-- Replican (ya normalizados) los reportes que hoy viven en el Excel:
--   * v_inmueble_detalle    -> la hoja "BD" (vista plana completa)
--   * v_resumen_proyecto    -> la hoja "Exec" (resumen ejecutivo por proyecto)
--   * v_pyg_proforma        -> la hoja "P&G Proforma" (por proyecto/mes)
--   * v_proximos_vencimientos, v_vacancia -> alertas para el portal
-- SQL portable: funciona en PostgreSQL y SQLite.
-- ============================================================================

-- Área total de cada inmueble (suma de sus componentes de área).
CREATE VIEW v_area_inmueble AS
SELECT
    i.id AS inmueble_id,
    COALESCE(i.area_construida_p1, 0)
      + COALESCE(i.area_mezanine_construida, 0)
      + COALESCE(i.area_libre_privada, 0)
      + COALESCE(i.area_comun_exclusiva, 0) AS area_total
FROM inmueble i;

-- Canon vigente por contrato: la fila más reciente del historial.
CREATE VIEW v_canon_vigente AS
SELECT ch.contrato_id, ch.fecha_desde, ch.valor_mensual
FROM canon_historico ch
WHERE ch.fecha_desde = (
    SELECT MAX(ch2.fecha_desde)
    FROM canon_historico ch2
    WHERE ch2.contrato_id = ch.contrato_id
);

-- ----------------------------------------------------------------------------
-- Vista plana: equivalente a la hoja "BD" original, una fila por inmueble
-- con su contrato vigente (si existe).
-- ----------------------------------------------------------------------------
CREATE VIEW v_inmueble_detalle AS
SELECT
    i.id                        AS inmueble_id,
    s.nombre                    AS sociedad,
    s.nit                       AS nit_sociedad,
    s.participacion_lg,
    p.nombre                    AS proyecto,
    ci.nombre                   AS ciudad,
    p.direccion,
    p.barrio,
    i.matricula_inmobiliaria,
    i.numero_local,
    i.nivel,
    ti.nombre                   AS tipo_inmueble,
    ui.nombre                   AS uso,
    i.destinacion,
    i.estado,
    i.coeficiente,
    ai.area_total,
    i.area_construida_p1,
    i.area_mezanine_construida,
    i.vr_admon_mes,
    av_com.valor                AS avaluo_comercial,
    av_com.anio                 AS anio_avaluo_comercial,
    av_cat.valor                AS avaluo_catastral,
    av_cat.anio                 AS anio_avaluo_catastral,
    c.id                        AS contrato_id,
    a.razon_social              AS arrendatario,
    a.nit                       AS nit_arrendatario,
    a.marca,
    cv.valor_mensual            AS canon_mensual,
    CASE WHEN ai.area_total > 0
         THEN ROUND(cv.valor_mensual / ai.area_total, 2) END AS canon_m2,
    CASE WHEN av_com.valor > 0
         THEN ROUND(cv.valor_mensual / av_com.valor, 6) END  AS rental_rate,
    c.fecha_inicio              AS fecha_contrato,
    c.proximo_vencimiento,
    c.proximo_incremento
FROM inmueble i
JOIN proyecto p        ON p.id = i.proyecto_id
LEFT JOIN ciudad ci    ON ci.id = p.ciudad_id
LEFT JOIN sociedad s   ON s.id = i.sociedad_id
LEFT JOIN tipo_inmueble ti ON ti.id = i.tipo_inmueble_id
LEFT JOIN uso_inmueble ui  ON ui.id = i.uso_inmueble_id
LEFT JOIN v_area_inmueble ai ON ai.inmueble_id = i.id
LEFT JOIN avaluo av_com ON av_com.inmueble_id = i.id AND av_com.tipo = 'COMERCIAL'
    AND av_com.anio = (SELECT MAX(x.anio) FROM avaluo x
                       WHERE x.inmueble_id = i.id AND x.tipo = 'COMERCIAL')
LEFT JOIN avaluo av_cat ON av_cat.inmueble_id = i.id AND av_cat.tipo = 'CATASTRAL'
    AND av_cat.anio = (SELECT MAX(x.anio) FROM avaluo x
                       WHERE x.inmueble_id = i.id AND x.tipo = 'CATASTRAL')
LEFT JOIN contrato c   ON c.inmueble_id = i.id AND c.estado = 'VIGENTE'
LEFT JOIN arrendatario a ON a.id = c.arrendatario_id
LEFT JOIN v_canon_vigente cv ON cv.contrato_id = c.id;

-- ----------------------------------------------------------------------------
-- Resumen ejecutivo por proyecto: equivalente a la hoja "Exec".
-- ----------------------------------------------------------------------------
CREATE VIEW v_resumen_proyecto AS
SELECT
    p.nombre                                        AS proyecto,
    s.nombre                                        AS sociedad,
    s.participacion_lg,
    COUNT(*)                                        AS num_inmuebles,
    SUM(CASE WHEN ti.es_rentable THEN 1 ELSE 0 END) AS num_rentables,
    SUM(ai.area_total)                              AS area_total_m2,
    SUM(CASE WHEN i.estado = 'ARRENDADO'  THEN ai.area_total ELSE 0 END) AS area_arrendada_m2,
    SUM(CASE WHEN i.estado = 'DISPONIBLE' THEN ai.area_total ELSE 0 END) AS area_disponible_m2,
    CASE WHEN SUM(ai.area_total) > 0
         THEN ROUND(SUM(CASE WHEN i.estado = 'ARRENDADO' THEN ai.area_total ELSE 0 END)
                    / SUM(ai.area_total), 4) END    AS ocupacion_area,
    SUM(av_com.valor)                               AS avaluo_comercial,
    SUM(av_cat.valor)                               AS avaluo_catastral,
    SUM(cv.valor_mensual)                           AS arriendo_mes,
    CASE WHEN SUM(av_com.valor) > 0
         THEN ROUND(SUM(cv.valor_mensual) / SUM(av_com.valor), 6) END AS rental_rate
FROM inmueble i
JOIN proyecto p        ON p.id = i.proyecto_id
LEFT JOIN sociedad s   ON s.id = i.sociedad_id
LEFT JOIN tipo_inmueble ti ON ti.id = i.tipo_inmueble_id
LEFT JOIN v_area_inmueble ai ON ai.inmueble_id = i.id
LEFT JOIN avaluo av_com ON av_com.inmueble_id = i.id AND av_com.tipo = 'COMERCIAL'
    AND av_com.anio = (SELECT MAX(x.anio) FROM avaluo x
                       WHERE x.inmueble_id = i.id AND x.tipo = 'COMERCIAL')
LEFT JOIN avaluo av_cat ON av_cat.inmueble_id = i.id AND av_cat.tipo = 'CATASTRAL'
    AND av_cat.anio = (SELECT MAX(x.anio) FROM avaluo x
                       WHERE x.inmueble_id = i.id AND x.tipo = 'CATASTRAL')
LEFT JOIN contrato c   ON c.inmueble_id = i.id AND c.estado = 'VIGENTE'
LEFT JOIN v_canon_vigente cv ON cv.contrato_id = c.id
WHERE i.estado <> 'VENDIDO'
GROUP BY p.nombre, s.nombre, s.participacion_lg;

-- ----------------------------------------------------------------------------
-- P&G proforma mensual por proyecto: ingresos por canon/admón y egresos
-- por concepto (estructura de la hoja "P&G Proforma").
-- ----------------------------------------------------------------------------
CREATE VIEW v_pyg_proforma AS
SELECT
    p.nombre        AS proyecto,
    'INGRESO'       AS naturaleza,
    'CANON_FIJO'    AS concepto,
    SUM(cv.valor_mensual) AS valor_mensual
FROM contrato c
JOIN inmueble i ON i.id = c.inmueble_id
JOIN proyecto p ON p.id = i.proyecto_id
JOIN v_canon_vigente cv ON cv.contrato_id = c.id
WHERE c.estado = 'VIGENTE'
GROUP BY p.nombre

UNION ALL

SELECT
    p.nombre,
    'INGRESO',
    'CUOTA_ADMON',
    SUM(c.vr_reembolso_admon)
FROM contrato c
JOIN inmueble i ON i.id = c.inmueble_id
JOIN proyecto p ON p.id = i.proyecto_id
WHERE c.estado = 'VIGENTE' AND c.vr_reembolso_admon IS NOT NULL
GROUP BY p.nombre

UNION ALL

SELECT
    p.nombre,
    'EGRESO',
    ce.codigo,
    SUM(e.valor_mensual)
FROM egreso_mensual e
JOIN concepto_egreso ce ON ce.id = e.concepto_id
JOIN inmueble i ON i.id = e.inmueble_id
JOIN proyecto p ON p.id = i.proyecto_id
GROUP BY p.nombre, ce.codigo;

-- ----------------------------------------------------------------------------
-- Alertas para el portal
-- ----------------------------------------------------------------------------

-- Contratos vigentes ordenados por próximo vencimiento / incremento.
CREATE VIEW v_proximos_vencimientos AS
SELECT
    p.nombre            AS proyecto,
    i.numero_local,
    a.razon_social      AS arrendatario,
    cv.valor_mensual    AS canon_mensual,
    c.fecha_inicio,
    c.proximo_vencimiento,
    c.proximo_incremento
FROM contrato c
JOIN inmueble i ON i.id = c.inmueble_id
JOIN proyecto p ON p.id = i.proyecto_id
LEFT JOIN arrendatario a ON a.id = c.arrendatario_id
LEFT JOIN v_canon_vigente cv ON cv.contrato_id = c.id
WHERE c.estado = 'VIGENTE'
  AND (c.proximo_vencimiento IS NOT NULL OR c.proximo_incremento IS NOT NULL);

-- Inmuebles disponibles (vacancia) con su área y costo mensual de vacancia.
CREATE VIEW v_vacancia AS
SELECT
    p.nombre            AS proyecto,
    i.numero_local,
    ti.nombre           AS tipo_inmueble,
    i.estado,
    ai.area_total,
    i.vr_admon_mes,
    (SELECT SUM(e.valor_mensual) FROM egreso_mensual e
     WHERE e.inmueble_id = i.id) AS egresos_mes
FROM inmueble i
JOIN proyecto p ON p.id = i.proyecto_id
LEFT JOIN tipo_inmueble ti ON ti.id = i.tipo_inmueble_id
LEFT JOIN v_area_inmueble ai ON ai.inmueble_id = i.id
WHERE i.estado = 'DISPONIBLE';
