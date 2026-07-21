-- ============================================================================
-- ACTIVOS LG — Esquema de base de datos
-- Modelo normalizado del portafolio inmobiliario (origen: BD_Activos_LG.xlsx)
-- Dialecto: PostgreSQL 14+  (el ETL lo traduce automáticamente a SQLite)
--
-- Convenciones:
--   * Tablas en singular, snake_case, sin acentos.
--   * Todos los porcentajes se almacenan como FRACCIÓN (0.498 = 49.8%).
--   * Valores monetarios en COP, NUMERIC(18,2).
--   * Áreas en m2, NUMERIC(12,2).
--   * Estados y clasificaciones cerradas usan códigos en MAYÚSCULAS con
--     CHECK; los catálogos abiertos (tipos, usos, marcas) son tablas.
-- ============================================================================

-- ----------------------------------------------------------------------------
-- 1. CATÁLOGOS
-- ----------------------------------------------------------------------------

CREATE TABLE ciudad (
    id              BIGINT GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    nombre          TEXT NOT NULL UNIQUE,
    departamento    TEXT
);

CREATE TABLE tipo_inmueble (
    id              BIGINT GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    nombre          TEXT NOT NULL UNIQUE,       -- Local, Oficina, Parqueadero, Útil, Burbuja, Cajero, ...
    es_rentable     BOOLEAN NOT NULL DEFAULT TRUE  -- FALSE para Parqueadero/Útil si se excluyen de métricas GLA
);

CREATE TABLE uso_inmueble (
    id              BIGINT GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    nombre          TEXT NOT NULL UNIQUE        -- Comercio, Servicios, IPS, Banco, Lavado de carros, ...
);

CREATE TABLE categoria_marca (
    id              BIGINT GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    nombre          TEXT NOT NULL UNIQUE        -- Moda mixta, Restaurante, Salud, Café, ...
);

CREATE TABLE aseguradora (
    id              BIGINT GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    nombre          TEXT NOT NULL UNIQUE        -- El Libertador, Sura, Unifianza, ...
);

CREATE TABLE entidad_financiera (
    id              BIGINT GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    nombre          TEXT NOT NULL UNIQUE        -- Bancolombia, ...
);

-- Conceptos de ingreso/egreso alineados con la hoja "P&G Proforma".
CREATE TABLE concepto_egreso (
    id              BIGINT GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    codigo          TEXT NOT NULL UNIQUE,       -- PREDIAL, SEGURO_ARRIENDO, GMF_1, ...
    nombre          TEXT NOT NULL,
    descripcion     TEXT
);

COMMENT ON TABLE concepto_egreso IS 'Catálogo de conceptos de gasto mensual por inmueble (estructura del P&G proforma).';

-- Índices macroeconómicos (IPC anual, etc.) para proyecciones de canon.
CREATE TABLE indice_economico (
    id              BIGINT GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    codigo          TEXT NOT NULL,              -- IPC
    anio            INTEGER NOT NULL,
    valor           NUMERIC(9,6) NOT NULL,      -- fracción: 0.0928 = 9.28%
    UNIQUE (codigo, anio)
);

-- Parámetros generales del modelo (GMF, supuestos, fecha de corte...).
CREATE TABLE parametro (
    clave           TEXT PRIMARY KEY,
    valor           TEXT NOT NULL,
    descripcion     TEXT
);

-- ----------------------------------------------------------------------------
-- 2. NÚCLEO: SOCIEDADES, PROYECTOS, INMUEBLES
-- ----------------------------------------------------------------------------

CREATE TABLE sociedad (
    id                  BIGINT GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    nombre              TEXT NOT NULL UNIQUE,
    nit                 TEXT,                   -- texto: conserva ceros y permite dígito de verificación
    tipo                TEXT NOT NULL DEFAULT 'SOCIEDAD'
                        CHECK (tipo IN ('SOCIEDAD','FIDEICOMISO','PATRIMONIO_AUTONOMO')),
    participacion_lg    NUMERIC(9,6),           -- fracción: 0.498 = 49.8% de participación del grupo
    creado_en           TIMESTAMPTZ NOT NULL DEFAULT now()
);

COMMENT ON TABLE sociedad IS 'Vehículo propietario de los inmuebles (sociedad, fideicomiso o patrimonio autónomo).';
COMMENT ON COLUMN sociedad.participacion_lg IS 'Participación del grupo LG en el vehículo, como fracción (0–1).';

CREATE TABLE proyecto (
    id              BIGINT GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    nombre          TEXT NOT NULL UNIQUE,       -- C.C. FUNDADORES, SAN NICOLAS ETAPA II, ...
    ciudad_id       BIGINT REFERENCES ciudad(id),
    direccion       TEXT,
    barrio          TEXT,
    gla_total       NUMERIC(12,2),              -- GLA del proyecto en m2
    creado_en       TIMESTAMPTZ NOT NULL DEFAULT now()
);

COMMENT ON TABLE proyecto IS 'Centro comercial, edificio o desarrollo al que pertenecen los inmuebles.';

CREATE TABLE inmueble (
    id                          BIGINT GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    consecutivo_origen          TEXT,           -- "Consec." de la hoja BD, para trazabilidad de la migración
    proyecto_id                 BIGINT NOT NULL REFERENCES proyecto(id),
    sociedad_id                 BIGINT REFERENCES sociedad(id),   -- propietario actual
    matricula_inmobiliaria      TEXT,
    numero_local                TEXT,
    nivel                       TEXT,
    tipo_inmueble_id            BIGINT REFERENCES tipo_inmueble(id),
    uso_inmueble_id             BIGINT REFERENCES uso_inmueble(id),
    destinacion                 TEXT CHECK (destinacion IN
                                ('ARRIENDO','VENTA','ARRIENDO_VENTA','FUTURO_DESARROLLO')),
    estado                      TEXT NOT NULL DEFAULT 'DISPONIBLE' CHECK (estado IN
                                ('DISPONIBLE','ARRENDADO','VENDIDO','NO_DISPONIBLE','MI_CERRADA')),
    coeficiente                 NUMERIC(12,8),  -- coeficiente de copropiedad (fracción)
    -- Áreas (m2)
    area_construida_p1          NUMERIC(12,2),  -- área construida 1er piso
    area_mezanine_potencial     NUMERIC(12,2),
    area_mezanine_construida    NUMERIC(12,2),
    area_libre_privada          NUMERIC(12,2),
    area_comun_exclusiva        NUMERIC(12,2),  -- área común de uso exclusivo
    capacidad_kva               NUMERIC(10,2),
    -- Administración de copropiedad
    pct_admon_canon             NUMERIC(9,6),   -- % administración / canon (fracción)
    vr_admon_m2_mes             NUMERIC(18,2),
    vr_admon_mes                NUMERIC(18,2),
    -- Adecuaciones
    tiene_adecuaciones          BOOLEAN,
    vr_adecuaciones             NUMERIC(18,2),
    observaciones               TEXT,
    creado_en                   TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE INDEX idx_inmueble_proyecto  ON inmueble (proyecto_id);
CREATE INDEX idx_inmueble_sociedad  ON inmueble (sociedad_id);
CREATE INDEX idx_inmueble_estado    ON inmueble (estado);
-- La matrícula inmobiliaria debería ser única; el origen trae 4 duplicadas,
-- por eso el índice no es UNIQUE todavía. Meta: convertirlo en UNIQUE parcial
-- (WHERE matricula_inmobiliaria IS NOT NULL) cuando se depuren.
CREATE INDEX idx_inmueble_matricula ON inmueble (matricula_inmobiliaria);

COMMENT ON TABLE inmueble IS 'Unidad inmobiliaria individual (local, oficina, parqueadero, útil...).';

-- ----------------------------------------------------------------------------
-- 3. VALORACIÓN Y FINANCIACIÓN
-- ----------------------------------------------------------------------------

-- Historial de avalúos (comercial y catastral) por inmueble y año.
CREATE TABLE avaluo (
    id                  BIGINT GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    inmueble_id         BIGINT NOT NULL REFERENCES inmueble(id) ON DELETE CASCADE,
    tipo                TEXT NOT NULL CHECK (tipo IN ('COMERCIAL','CATASTRAL')),
    anio                INTEGER NOT NULL,
    valor               NUMERIC(18,2),
    valor_m2            NUMERIC(18,2),          -- solo aplica a COMERCIAL
    tarifa_catastro     NUMERIC(9,6),           -- solo aplica a CATASTRAL (fracción, ej. 0.014)
    vr_predial_anual    NUMERIC(18,2),          -- solo aplica a CATASTRAL
    UNIQUE (inmueble_id, tipo, anio)
);

COMMENT ON TABLE avaluo IS 'Historial de avalúos por inmueble; una fila por (inmueble, tipo, año).';

-- Compras y ventas de inmuebles (escrituras).
CREATE TABLE transaccion (
    id                  BIGINT GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    inmueble_id         BIGINT NOT NULL REFERENCES inmueble(id) ON DELETE CASCADE,
    tipo                TEXT NOT NULL CHECK (tipo IN ('ADQUISICION','VENTA')),
    escritura_publica   TEXT,                   -- número de EP
    fecha               DATE,
    valor               NUMERIC(18,2),
    contraparte         TEXT                    -- nombre del comprador / vendedor
);

CREATE INDEX idx_transaccion_inmueble ON transaccion (inmueble_id);

-- Operaciones de leasing habitacional/inmobiliario sobre el activo.
CREATE TABLE leasing (
    id                      BIGINT GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    inmueble_id             BIGINT NOT NULL REFERENCES inmueble(id) ON DELETE CASCADE,
    entidad_financiera_id   BIGINT REFERENCES entidad_financiera(id),
    fecha_corte_saldo       DATE,
    valor_inicial           NUMERIC(18,2),
    cuota_mensual           NUMERIC(18,2),
    fecha_vencimiento       DATE,
    saldo_actual            NUMERIC(18,2),
    valor_recompra          NUMERIC(18,2),
    activo                  BOOLEAN NOT NULL DEFAULT TRUE
);

CREATE INDEX idx_leasing_inmueble ON leasing (inmueble_id);

-- ----------------------------------------------------------------------------
-- 4. ARRENDAMIENTO
-- ----------------------------------------------------------------------------

CREATE TABLE arrendatario (
    id                  BIGINT GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    razon_social        TEXT NOT NULL,
    nit                 TEXT,                   -- NIT o cédula (personas naturales)
    marca               TEXT,                   -- nombre comercial (D1, Crystal, ...)
    categoria_marca_id  BIGINT REFERENCES categoria_marca(id),
    clasificacion_marca TEXT,                   -- Local / Regional / Nacional / Internacional
    telefono            TEXT,
    email               TEXT,
    creado_en           TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE UNIQUE INDEX uq_arrendatario_nit ON arrendatario (nit) WHERE nit IS NOT NULL;
CREATE INDEX idx_arrendatario_nombre ON arrendatario (razon_social);

CREATE TABLE contrato (
    id                          BIGINT GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    inmueble_id                 BIGINT NOT NULL REFERENCES inmueble(id),
    arrendatario_id             BIGINT REFERENCES arrendatario(id),
    arrendador                  TEXT,           -- quién administra el arriendo (Arrend. LG, promotora, ...)
    estado                      TEXT NOT NULL DEFAULT 'VIGENTE'
                                CHECK (estado IN ('VIGENTE','TERMINADO')),
    fecha_inicio                DATE,
    plazo_anios                 NUMERIC(5,2),
    fin_primera_vigencia        DATE,
    proximo_vencimiento         DATE,
    proximo_incremento          DATE,
    -- Canon
    tipo_canon                  TEXT CHECK (tipo_canon IN ('FIJO','VARIABLE','MIXTO')),
    pct_canon_variable          NUMERIC(9,6),   -- % sobre ventas si el canon es variable/mixto (fracción)
    -- Administración
    admon_incluida_canon        BOOLEAN,
    vr_reembolso_admon          NUMERIC(18,2),
    -- Comisiones y seguros
    cobra_comision_arrendamiento BOOLEAN,
    pct_comision_arrendamiento  NUMERIC(9,6),   -- fracción
    asegurado                   BOOLEAN,
    aseguradora_id              BIGINT REFERENCES aseguradora(id),
    pct_seguro                  NUMERIC(9,6),   -- fracción
    observaciones               TEXT,
    creado_en                   TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE INDEX idx_contrato_inmueble     ON contrato (inmueble_id);
CREATE INDEX idx_contrato_arrendatario ON contrato (arrendatario_id);
CREATE INDEX idx_contrato_estado       ON contrato (estado);
CREATE INDEX idx_contrato_prox_vcto    ON contrato (proximo_vencimiento);

COMMENT ON TABLE contrato IS 'Contrato de arrendamiento entre un inmueble y un arrendatario.';

-- Historial del canon: una fila por cada valor pactado o incrementado.
-- El canon vigente es la fila con fecha_desde más reciente (vista v_canon_vigente).
CREATE TABLE canon_historico (
    id              BIGINT GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    contrato_id     BIGINT NOT NULL REFERENCES contrato(id) ON DELETE CASCADE,
    fecha_desde     DATE NOT NULL,
    valor_mensual   NUMERIC(18,2) NOT NULL,
    UNIQUE (contrato_id, fecha_desde)
);

-- Regla de incremento pactada por año de contrato (reemplaza las 10 columnas
-- "Incremento Año N" del Excel).
CREATE TABLE contrato_incremento (
    contrato_id     BIGINT NOT NULL REFERENCES contrato(id) ON DELETE CASCADE,
    anio_contrato   INTEGER NOT NULL CHECK (anio_contrato BETWEEN 1 AND 30),
    tipo            TEXT NOT NULL CHECK (tipo IN ('IPC','IPC_MAS_PUNTOS','FIJO','OTRO')),
    puntos_ipc      NUMERIC(6,3),               -- puntos porcentuales sobre IPC (ej. 2 = IPC + 2)
    pct_fijo        NUMERIC(9,6),               -- fracción, si el incremento es fijo
    detalle         TEXT,                       -- texto original si tipo = OTRO
    PRIMARY KEY (contrato_id, anio_contrato)
);

-- % de canon sobre ventas pactado por año (columnas "% VENTAS Año N" del Excel).
CREATE TABLE contrato_pct_ventas (
    contrato_id     BIGINT NOT NULL REFERENCES contrato(id) ON DELETE CASCADE,
    anio_contrato   INTEGER NOT NULL CHECK (anio_contrato BETWEEN 1 AND 30),
    pct_ventas      NUMERIC(9,6) NOT NULL,      -- fracción
    PRIMARY KEY (contrato_id, anio_contrato)
);

-- ----------------------------------------------------------------------------
-- 5. EGRESOS
-- ----------------------------------------------------------------------------

-- Egreso mensual estimado por inmueble y concepto (base del P&G proforma).
CREATE TABLE egreso_mensual (
    id              BIGINT GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    inmueble_id     BIGINT NOT NULL REFERENCES inmueble(id) ON DELETE CASCADE,
    concepto_id     BIGINT NOT NULL REFERENCES concepto_egreso(id),
    valor_mensual   NUMERIC(18,2) NOT NULL,
    vigente_desde   DATE,                       -- NULL = valor actual de la migración
    UNIQUE (inmueble_id, concepto_id, vigente_desde)
);

CREATE INDEX idx_egreso_inmueble ON egreso_mensual (inmueble_id);

-- ----------------------------------------------------------------------------
-- 6. DATOS SEMILLA DE CATÁLOGOS
-- ----------------------------------------------------------------------------

INSERT INTO concepto_egreso (codigo, nombre, descripcion) VALUES
    ('PREDIAL',            'Impuesto predial (mensualizado)',        'Vr. predial anual / 12'),
    ('SEGURO_ARRIENDO',    'Seguro de arrendamiento',                'Prima del seguro de canon'),
    ('COMISION_ADMON_INMO','Comisión administración inmobiliaria',   'Comisión del administrador inmobiliario'),
    ('SERVICIOS_PUBLICOS', 'Servicios públicos (vacante)',           'Servicios a cargo del propietario en vacancia'),
    ('CAM_VACANTE',        'Cuota administración local vacante',     'CAM a cargo del propietario en vacancia'),
    ('GMF_1',              'GMF componente 1',                       'Gravamen a los movimientos financieros (4x1000)'),
    ('GMF_2',              'GMF componente 2',                       'Gravamen a los movimientos financieros (4x1000)'),
    ('COMISION_FIDUCIARIA','Comisión fiduciaria',                    'Comisión del vehículo fiduciario'),
    ('MANTENIMIENTO',      'Mantenimiento locales',                  'P&G proforma'),
    ('ICA',                'Impuesto industria y comercio',          'P&G proforma'),
    ('COMISION_COLOCACION','Comisión colocación/comercialización',   'P&G proforma'),
    ('GASTOS_GERENCIA',    'Gastos reembolsables gerencia',          'P&G proforma'),
    ('OTROS',              'Otros gastos',                           'P&G proforma');
