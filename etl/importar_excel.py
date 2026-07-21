#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ETL: BD_Activos_LG.xlsx  ->  base de datos normalizada (SQLite).

Lee la hoja "BD" del Excel, limpia y normaliza los datos, y los carga en el
esquema definido en db/schema.sql + db/views.sql. Genera además un reporte
de calidad de datos (CSV) con cada valor que no pudo interpretarse o que
tuvo que corregirse.

Uso:
    python etl/importar_excel.py BD_Activos_LG.xlsx [-o activos_lg.db]
                                 [--reporte reporte_calidad.csv]

La base SQLite resultante es funcional de inmediato (consultas, portal de
prueba). Para PostgreSQL: crear la BD con db/schema.sql + db/views.sql y
copiar los datos (pgloader activos_lg.db postgresql://...).
"""

import argparse
import csv
import datetime as dt
import re
import sqlite3
import sys
import unicodedata
from pathlib import Path

import openpyxl

RAIZ = Path(__file__).resolve().parent.parent
FILA_ENCABEZADO = 5
FILA_DATOS_INICIO = 6

# Columnas de la hoja "BD" (índice 1-based verificado contra el archivo)
COL = {
    "consec": 2, "sociedad": 3, "nit_sociedad": 4, "pct_lg": 5,
    "ep_adq": 6, "vr_adq": 7, "ep_venta": 8, "comprador": 9, "vr_venta": 10,
    "proyecto": 11, "direccion": 12, "ciudad": 13, "barrio": 14, "gla": 15,
    "matricula": 16, "no_local": 17, "nivel": 18, "uso": 19, "tipo": 20,
    "destinacion": 21, "estado": 22, "coef": 23,
    "area_p1": 24, "mez_pot": 25, "mez_cons": 26, "area_libre": 27,
    "area_comun": 28, "kva": 29,
    "pct_admon": 30, "admon_m2": 31, "admon_mes": 32,
    "anio_av_com": 33, "adecuaciones": 34, "vr_adecuaciones": 35,
    "vr_m2_com": 36, "vr_comercial": 37,
    "anio_av_cat": 38, "vr_catastral": 39, "tarifa_cat": 40, "predial_anio": 41,
    "ent_leasing": 43, "f_saldo_leasing": 44, "vr_leasing": 45,
    "cuota_leasing": 46, "f_vto_leasing": 47, "saldo_leasing": 48,
    "vr_recompra": 49, "obs_inmueble": 50, "av_cat_2024": 51,
    "canon": 52,
    "pv1": 55, "pv2": 56, "pv3": 57, "pv4": 58, "pv5": 59,
    "com_arr": 60, "pct_com_arr": 61, "seguro": 62, "pct_seguro": 63,
    "arrendador": 64, "arrendatario": 65, "nit_arr": 66, "marca": 67,
    "cat_marca": 68, "clas_marca": 69,
    "f_contrato": 70, "plazo": 71, "vto_1ra": 72, "prox_vcto": 73,
    "prox_incr": 74, "admon_incl": 75, "reembolso_admon": 76,
    "tipo_incr": 77, "puntos_ipc": 78,
    # Incremento Año 2..10 => columnas 79..88
    "tipo_canon": 89, "pct_canon_var": 90, "obs_contrato": 91,
    "eg_predial": 93, "eg_seguro": 94, "eg_com_admon": 95, "eg_ssppp": 96,
    "eg_cam": 97, "eg_gmf1": 98, "eg_gmf2": 99, "eg_fiducia": 100,
}

ERRORES_EXCEL = {"#REF!", "#N/A", "#VALUE!", "#DIV/0!", "#NAME?", "#NUM!", "#NULL!"}

MAPA_CIUDAD = {
    "medellin": ("Medellín", "Antioquia"), "bogota": ("Bogotá D.C.", "Cundinamarca"),
    "rionegro": ("Rionegro", "Antioquia"), "sabaneta": ("Sabaneta", "Antioquia"),
    "manizales": ("Manizales", "Caldas"), "bello": ("Bello", "Antioquia"),
    "barranquilla": ("Barranquilla", "Atlántico"), "itagui": ("Itagüí", "Antioquia"),
}

MAPA_ESTADO = {
    "disponible": "DISPONIBLE", "arrendado": "ARRENDADO", "vendido": "VENDIDO",
    "no disponible": "NO_DISPONIBLE", "mi cerrada ref rph": "MI_CERRADA",
}

MAPA_DESTINACION = {
    "arriendo": "ARRIENDO", "venta": "VENTA", "arriendo/venta": "ARRIENDO_VENTA",
    "futuro dllo": "FUTURO_DESARROLLO",
}

MAPA_TIPO_INMUEBLE = {"util": "Útil", "sub-ancla": "Sub-ancla"}

MAPA_USO = {
    "comercial": "Comercio", "comercio": "Comercio", "utiles": "Útiles",
    "util": "Útiles", "parqueadero": "Parqueadero", "lavado carro": "Lavado de carros",
    "ips": "IPS", "banco": "Banco", "burbujas": "Burbuja", "burbuja": "Burbuja",
    "cajero": "Cajero", "servicios": "Servicios", "arriendo": "Arriendo",
}

SIN_SEGURO = {"n", "no asegurado", "sin garantia", "sin seguro", "no", "na", "n/a"}

TIPOS_NO_RENTABLES = {"Parqueadero", "Útil"}

# Columna del Excel -> código del concepto de egreso mensual
EGRESOS_MAP = [
    ("eg_predial", "PREDIAL"), ("eg_seguro", "SEGURO_ARRIENDO"),
    ("eg_com_admon", "COMISION_ADMON_INMO"), ("eg_ssppp", "SERVICIOS_PUBLICOS"),
    ("eg_cam", "CAM_VACANTE"), ("eg_gmf1", "GMF_1"), ("eg_gmf2", "GMF_2"),
    ("eg_fiducia", "COMISION_FIDUCIARIA"),
]


class Calidad:
    """Acumula hallazgos de calidad de datos para el reporte CSV."""

    def __init__(self):
        self.filas = []

    def log(self, fila, columna, problema, valor):
        self.filas.append({"fila_excel": fila, "columna": columna,
                           "problema": problema, "valor": str(valor)[:120]})

    def guardar(self, ruta):
        with open(ruta, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=["fila_excel", "columna", "problema", "valor"])
            w.writeheader()
            w.writerows(self.filas)


def limpiar_texto(v):
    """Colapsa espacios/saltos de línea; devuelve None si queda vacío o es error de Excel."""
    if v is None:
        return None
    s = re.sub(r"\s+", " ", str(v)).strip().strip('"')
    if not s or s.upper() in ERRORES_EXCEL:
        return None
    return s


def sin_acentos(s):
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


def a_numero(v, fila, col, calidad, etiqueta):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = limpiar_texto(str(v).replace("\xa0", " "))
    if s is None:
        if v is not None:
            calidad.log(fila, etiqueta, "error_excel_o_vacio", v)
        return None
    if s == "-":  # guion contable = sin valor
        return None
    s = s.replace("$", "").replace("%", "").replace(" ", "")
    if re.fullmatch(r"\d{1,3}(\.\d{3})+(,\d+)?", s):
        # formato colombiano: puntos de miles y coma decimal (26.154.225)
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", "")
    try:
        return float(s)
    except ValueError:
        calidad.log(fila, etiqueta, "no_numerico", v)
        return None


def a_fraccion(v, fila, col, calidad, etiqueta):
    """Normaliza porcentajes a fracción 0–1 (49.8 -> 0.498)."""
    n = a_numero(v, fila, col, calidad, etiqueta)
    if n is None:
        return None
    if n > 1:
        calidad.log(fila, etiqueta, "porcentaje_normalizado_a_fraccion", v)
        return n / 100.0
    return n


def a_fecha(v, fila, calidad, etiqueta):
    if v is None:
        return None
    if isinstance(v, dt.datetime):
        return v.date().isoformat()
    if isinstance(v, dt.date):
        return v.isoformat()
    s = limpiar_texto(v)
    if s is None:
        return None
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y"):
        try:
            return dt.datetime.strptime(s, fmt).date().isoformat()
        except ValueError:
            pass
    calidad.log(fila, etiqueta, "fecha_invalida", v)
    return None


def a_anio(v, fila, calidad, etiqueta):
    """'Fecha Avalúo' llega como año (2024, 2026) o como fecha."""
    if v is None:
        return None
    if isinstance(v, dt.datetime):
        return v.year
    n = a_numero(v, fila, None, calidad, etiqueta)
    if n is not None and 1990 <= n <= 2100:
        return int(n)
    if n is not None:
        calidad.log(fila, etiqueta, "anio_fuera_de_rango", v)
    return None


def interpretar_seguro(v, fila, calidad):
    """La columna 'Seguro?' mezcla S/N con el nombre de la aseguradora."""
    s = limpiar_texto(v)
    if s is None:
        return None, None
    clave = sin_acentos(s).lower()
    if clave in SIN_SEGURO:
        return False, None
    if clave == "s":
        return True, None
    if "libertador" in clave:
        return True, "El Libertador"
    if "sura" in clave:
        return True, "Sura"
    if "unifianza" in clave:
        return True, "Unifianza"
    if "poliza" in clave:
        return True, None
    calidad.log(fila, "Seguro?", "aseguradora_no_reconocida", v)
    return True, s.title()


def interpretar_incremento(v, fila, calidad, etiqueta):
    """Interpreta 'IPC', 'IPC +2', números (fracción o %) o texto libre."""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        pct = v / 100.0 if v > 1 else float(v)
        return ("FIJO", None, pct, None)
    s = limpiar_texto(v)
    if s is None:
        return None
    m = re.match(r"^ipc\s*(?:\+\s*(\d+(?:[.,]\d+)?))?$", sin_acentos(s).lower())
    if m:
        if m.group(1):
            return ("IPC_MAS_PUNTOS", float(m.group(1).replace(",", ".")), None, None)
        return ("IPC", None, None, None)
    calidad.log(fila, etiqueta, "incremento_texto_libre", v)
    return ("OTRO", None, None, s)


def bool_sn(v):
    s = limpiar_texto(v)
    if s is None:
        return None
    return sin_acentos(s).lower() in {"s", "si", "sí", "x", "true", "1"}


def cargar_esquema(con):
    """Traduce el DDL de PostgreSQL a SQLite y lo ejecuta."""
    ddl = (RAIZ / "db" / "schema.sql").read_text(encoding="utf-8")
    ddl += "\n" + (RAIZ / "db" / "views.sql").read_text(encoding="utf-8")
    ddl = ddl.replace("BIGINT GENERATED ALWAYS AS IDENTITY PRIMARY KEY",
                      "INTEGER PRIMARY KEY AUTOINCREMENT")
    ddl = ddl.replace("TIMESTAMPTZ NOT NULL DEFAULT now()",
                      "TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP")
    ddl = re.sub(r"(?m)^COMMENT ON .*?;\s*$", "", ddl, flags=re.S)
    con.executescript(ddl)


class Catalogo:
    """Inserta-o-recupera ids de tablas catálogo por nombre."""

    def __init__(self, con, tabla, columna="nombre"):
        self.con, self.tabla, self.columna = con, tabla, columna
        self.cache = {}

    def id(self, valor, extras=None):
        if valor is None:
            return None
        if valor in self.cache:
            return self.cache[valor]
        fila = self.con.execute(
            f"SELECT id FROM {self.tabla} WHERE {self.columna} = ?", (valor,)).fetchone()
        if fila:
            self.cache[valor] = fila[0]
            return fila[0]
        cols, vals = [self.columna], [valor]
        for k, v in (extras or {}).items():
            cols.append(k)
            vals.append(v)
        cur = self.con.execute(
            f"INSERT INTO {self.tabla} ({', '.join(cols)}) VALUES ({', '.join('?' * len(vals))})",
            vals)
        self.cache[valor] = cur.lastrowid
        return cur.lastrowid


def tipo_sociedad(nombre):
    n = sin_acentos(nombre).upper()
    if "FIDEICOMISO" in n or "FIDUCIARIA" in n:
        return "FIDEICOMISO"
    if n.startswith("P.A") or "PATRIMONIO" in n:
        return "PATRIMONIO_AUTONOMO"
    return "SOCIEDAD"


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("excel", help="Ruta a BD_Activos_LG.xlsx")
    ap.add_argument("-o", "--salida", default="activos_lg.db", help="Base SQLite de salida")
    ap.add_argument("--reporte", default="reporte_calidad.csv", help="Reporte CSV de calidad")
    args = ap.parse_args()

    salida = Path(args.salida)
    if salida.exists():
        salida.unlink()

    calidad = Calidad()
    wb = openpyxl.load_workbook(args.excel, data_only=True)
    ws = wb["BD"]

    con = sqlite3.connect(salida)
    con.execute("PRAGMA foreign_keys = ON")
    cargar_esquema(con)

    cat_ciudad = Catalogo(con, "ciudad")
    cat_tipo = Catalogo(con, "tipo_inmueble")
    cat_uso = Catalogo(con, "uso_inmueble")
    cat_marca = Catalogo(con, "categoria_marca")
    cat_aseg = Catalogo(con, "aseguradora")
    cat_banco = Catalogo(con, "entidad_financiera")
    cat_soc = Catalogo(con, "sociedad")
    cat_proy = Catalogo(con, "proyecto")

    conceptos = {c[1]: c[0] for c in con.execute("SELECT id, codigo FROM concepto_egreso")}
    arrendatarios = {}   # nit o nombre normalizado -> id
    fecha_corte = dt.date.today().isoformat()
    con.execute("INSERT INTO parametro (clave, valor, descripcion) VALUES (?,?,?)",
                ("FECHA_CORTE_MIGRACION", fecha_corte,
                 "Fecha en que se migraron los datos desde BD_Activos_LG.xlsx"))

    n_inmuebles = n_contratos = 0
    matriculas_vistas = {}

    def celda(r, clave):
        return ws.cell(r, COL[clave]).value

    for r in range(FILA_DATOS_INICIO, ws.max_row + 1):
        soc_raw = limpiar_texto(celda(r, "sociedad"))
        proy_raw = limpiar_texto(celda(r, "proyecto"))
        if soc_raw is None and proy_raw is None and celda(r, "consec") is None:
            continue
        if proy_raw is None:
            calidad.log(r, "Proyecto", "fila_sin_proyecto_omitida", soc_raw)
            continue

        # --- Sociedad -------------------------------------------------------
        sociedad_id = None
        if soc_raw:
            pct_lg = a_fraccion(celda(r, "pct_lg"), r, None, calidad, "%LG")
            sociedad_id = cat_soc.id(soc_raw, extras={
                "nit": limpiar_texto(celda(r, "nit_sociedad")),
                "tipo": tipo_sociedad(soc_raw),
                "participacion_lg": pct_lg,
            })
        else:
            calidad.log(r, "Sociedad", "sin_sociedad", "")

        # --- Proyecto -------------------------------------------------------
        ciudad_raw = limpiar_texto(celda(r, "ciudad"))
        ciudad_id = None
        if ciudad_raw:
            clave = sin_acentos(ciudad_raw).lower()
            nombre, depto = MAPA_CIUDAD.get(clave, (ciudad_raw.title(), None))
            ciudad_id = cat_ciudad.id(nombre, extras={"departamento": depto})
        proyecto_id = cat_proy.id(proy_raw, extras={
            "ciudad_id": ciudad_id,
            "direccion": limpiar_texto(celda(r, "direccion")),
            "barrio": (limpiar_texto(celda(r, "barrio")) or "").title() or None,
            "gla_total": a_numero(celda(r, "gla"), r, None, calidad, "GLA Proyecto"),
        })

        # --- Inmueble -------------------------------------------------------
        tipo_raw = limpiar_texto(celda(r, "tipo"))
        tipo_id = None
        if tipo_raw:
            nombre_tipo = MAPA_TIPO_INMUEBLE.get(sin_acentos(tipo_raw).lower(), tipo_raw.title())
            tipo_id = cat_tipo.id(nombre_tipo,
                                  extras={"es_rentable": nombre_tipo not in TIPOS_NO_RENTABLES})
        uso_raw = limpiar_texto(celda(r, "uso"))
        uso_id = None
        if uso_raw:
            uso_id = cat_uso.id(MAPA_USO.get(sin_acentos(uso_raw).lower(), uso_raw.title()))

        estado_raw = limpiar_texto(celda(r, "estado"))
        estado = MAPA_ESTADO.get(sin_acentos(estado_raw or "").lower())
        if estado is None:
            if estado_raw:
                calidad.log(r, "Estado", "estado_no_reconocido", estado_raw)
            estado = "DISPONIBLE"

        dest_raw = limpiar_texto(celda(r, "destinacion"))
        destinacion = MAPA_DESTINACION.get(sin_acentos(dest_raw or "").lower())
        if dest_raw and destinacion is None:
            calidad.log(r, "Destinacion", "destinacion_no_reconocida", dest_raw)

        matricula = limpiar_texto(celda(r, "matricula"))
        if matricula:
            if matricula in matriculas_vistas:
                calidad.log(r, "Matricula", "matricula_duplicada",
                            f"{matricula} (tambien en fila {matriculas_vistas[matricula]})")
            else:
                matriculas_vistas[matricula] = r

        cur = con.execute(
            """INSERT INTO inmueble (consecutivo_origen, proyecto_id, sociedad_id,
                 matricula_inmobiliaria, numero_local, nivel, tipo_inmueble_id,
                 uso_inmueble_id, destinacion, estado, coeficiente,
                 area_construida_p1, area_mezanine_potencial, area_mezanine_construida,
                 area_libre_privada, area_comun_exclusiva, capacidad_kva,
                 pct_admon_canon, vr_admon_m2_mes, vr_admon_mes,
                 tiene_adecuaciones, vr_adecuaciones, observaciones)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (limpiar_texto(celda(r, "consec")), proyecto_id, sociedad_id,
             matricula, limpiar_texto(celda(r, "no_local")),
             limpiar_texto(celda(r, "nivel")), tipo_id, uso_id, destinacion, estado,
             a_numero(celda(r, "coef"), r, None, calidad, "Coef."),
             a_numero(celda(r, "area_p1"), r, None, calidad, "Area 1er Piso"),
             a_numero(celda(r, "mez_pot"), r, None, calidad, "M2 Potencial Mezanine"),
             a_numero(celda(r, "mez_cons"), r, None, calidad, "Mezanine Construido"),
             a_numero(celda(r, "area_libre"), r, None, calidad, "Area Libre Privada"),
             a_numero(celda(r, "area_comun"), r, None, calidad, "Area Comun Uso Exclusivo"),
             a_numero(celda(r, "kva"), r, None, calidad, "Capacidad KVA"),
             a_fraccion(celda(r, "pct_admon"), r, None, calidad, "% Admon/Canon"),
             a_numero(celda(r, "admon_m2"), r, None, calidad, "Vr m2 Admon"),
             a_numero(celda(r, "admon_mes"), r, None, calidad, "Admon Mes"),
             bool_sn(celda(r, "adecuaciones")),
             a_numero(celda(r, "vr_adecuaciones"), r, None, calidad, "Vr Adecuaciones"),
             limpiar_texto(celda(r, "obs_inmueble"))))
        inmueble_id = cur.lastrowid
        n_inmuebles += 1

        # --- Egresos mensuales ---------------------------------------------
        for clave, codigo in EGRESOS_MAP:
            v = a_numero(celda(r, clave), r, None, calidad, clave)
            if v is not None and v != 0:
                con.execute(
                    """INSERT OR IGNORE INTO egreso_mensual
                         (inmueble_id, concepto_id, valor_mensual, vigente_desde)
                       VALUES (?,?,?,?)""",
                    (inmueble_id, conceptos[codigo], round(v, 2), fecha_corte))

        # --- Avalúos --------------------------------------------------------
        vr_com = a_numero(celda(r, "vr_comercial"), r, None, calidad, "Valor Comercial")
        if vr_com is not None:
            anio = a_anio(celda(r, "anio_av_com"), r, calidad, "Fecha Avaluo Comercial") \
                   or dt.date.today().year
            con.execute(
                """INSERT OR IGNORE INTO avaluo (inmueble_id, tipo, anio, valor, valor_m2)
                   VALUES (?,?,?,?,?)""",
                (inmueble_id, "COMERCIAL", anio, vr_com,
                 a_numero(celda(r, "vr_m2_com"), r, None, calidad, "Valor m2")))
        vr_cat = a_numero(celda(r, "vr_catastral"), r, None, calidad, "Avaluo Catastral")
        if vr_cat is not None:
            anio = a_anio(celda(r, "anio_av_cat"), r, calidad, "Fecha Avaluo Catastral") \
                   or dt.date.today().year
            con.execute(
                """INSERT OR IGNORE INTO avaluo (inmueble_id, tipo, anio, valor,
                     tarifa_catastro, vr_predial_anual) VALUES (?,?,?,?,?,?)""",
                (inmueble_id, "CATASTRAL", anio, vr_cat,
                 a_fraccion(celda(r, "tarifa_cat"), r, None, calidad, "Tarifa Catastro"),
                 a_numero(celda(r, "predial_anio"), r, None, calidad, "Vr Predial Año")))
        vr_cat24 = a_numero(celda(r, "av_cat_2024"), r, None, calidad, "Avaluo Catastral 2024")
        if vr_cat24 is not None:
            con.execute(
                """INSERT OR IGNORE INTO avaluo (inmueble_id, tipo, anio, valor)
                   VALUES (?,?,?,?)""",
                (inmueble_id, "CATASTRAL", 2024, vr_cat24))

        # --- Transacciones (adquisición / venta) ----------------------------
        ep_adq = limpiar_texto(celda(r, "ep_adq"))
        vr_adq = a_numero(celda(r, "vr_adq"), r, None, calidad, "Vr Adquisicion")
        if ep_adq or vr_adq:
            con.execute(
                "INSERT INTO transaccion (inmueble_id, tipo, escritura_publica, valor) VALUES (?,?,?,?)",
                (inmueble_id, "ADQUISICION", ep_adq, vr_adq))
        ep_venta = limpiar_texto(celda(r, "ep_venta"))
        vr_venta = a_numero(celda(r, "vr_venta"), r, None, calidad, "Vr Venta")
        comprador = limpiar_texto(celda(r, "comprador"))
        if ep_venta or vr_venta or comprador:
            con.execute(
                """INSERT INTO transaccion (inmueble_id, tipo, escritura_publica,
                     valor, contraparte) VALUES (?,?,?,?,?)""",
                (inmueble_id, "VENTA", ep_venta, vr_venta, comprador))

        # --- Leasing --------------------------------------------------------
        ent = limpiar_texto(celda(r, "ent_leasing"))
        vr_leasing = a_numero(celda(r, "vr_leasing"), r, None, calidad, "Vr Leasing")
        if ent or vr_leasing:
            con.execute(
                """INSERT INTO leasing (inmueble_id, entidad_financiera_id,
                     fecha_corte_saldo, valor_inicial, cuota_mensual,
                     fecha_vencimiento, saldo_actual, valor_recompra)
                   VALUES (?,?,?,?,?,?,?,?)""",
                (inmueble_id, cat_banco.id(ent) if ent else None,
                 a_fecha(celda(r, "f_saldo_leasing"), r, calidad, "Fecha Saldo Leasing"),
                 vr_leasing,
                 a_numero(celda(r, "cuota_leasing"), r, None, calidad, "Cuota Leasing"),
                 a_fecha(celda(r, "f_vto_leasing"), r, calidad, "Fecha Vto Leasing"),
                 a_numero(celda(r, "saldo_leasing"), r, None, calidad, "Vr Actual Leasing"),
                 a_numero(celda(r, "vr_recompra"), r, None, calidad, "Vr Recompra")))

        # --- Arrendatario y contrato ---------------------------------------
        nombre_arr = limpiar_texto(celda(r, "arrendatario"))
        canon = a_numero(celda(r, "canon"), r, None, calidad, "Canon Actual")
        f_contrato = a_fecha(celda(r, "f_contrato"), r, calidad, "Fecha contrato")
        if not (nombre_arr or canon or f_contrato):
            continue

        arrendatario_id = None
        if nombre_arr:
            nit_arr = limpiar_texto(celda(r, "nit_arr"))
            llave = nit_arr or sin_acentos(nombre_arr).upper()
            arrendatario_id = arrendatarios.get(llave)
            if arrendatario_id is None:
                cat_id = None
                cat_raw = limpiar_texto(celda(r, "cat_marca"))
                if cat_raw:
                    cat_id = cat_marca.id(cat_raw.capitalize())
                clas = limpiar_texto(celda(r, "clas_marca"))
                try:
                    cur = con.execute(
                        """INSERT INTO arrendatario (razon_social, nit, marca,
                             categoria_marca_id, clasificacion_marca) VALUES (?,?,?,?,?)""",
                        (nombre_arr, nit_arr, limpiar_texto(celda(r, "marca")),
                         cat_id, clas.title() if clas else None))
                    arrendatario_id = cur.lastrowid
                except sqlite3.IntegrityError:
                    fila_nit = con.execute("SELECT id FROM arrendatario WHERE nit = ?",
                                           (nit_arr,)).fetchone()
                    arrendatario_id = fila_nit[0] if fila_nit else None
                arrendatarios[llave] = arrendatario_id

        asegurado, aseguradora = interpretar_seguro(celda(r, "seguro"), r, calidad)
        pct_var = a_fraccion(celda(r, "pct_canon_var"), r, None, calidad, "% canon variable")
        tipo_canon = None
        tc_raw = limpiar_texto(celda(r, "tipo_canon"))
        if tc_raw:
            tcl = sin_acentos(tc_raw).lower()
            tipo_canon = ("MIXTO" if "mixto" in tcl else
                          "VARIABLE" if "var" in tcl else "FIJO")
        elif pct_var is not None:
            tipo_canon = "MIXTO"

        estado_contrato = "VIGENTE" if estado == "ARRENDADO" else "TERMINADO"
        cur = con.execute(
            """INSERT INTO contrato (inmueble_id, arrendatario_id, arrendador, estado,
                 fecha_inicio, plazo_anios, fin_primera_vigencia, proximo_vencimiento,
                 proximo_incremento, tipo_canon, pct_canon_variable,
                 admon_incluida_canon, vr_reembolso_admon,
                 cobra_comision_arrendamiento, pct_comision_arrendamiento,
                 asegurado, aseguradora_id, pct_seguro, observaciones)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (inmueble_id, arrendatario_id, limpiar_texto(celda(r, "arrendador")),
             estado_contrato, f_contrato,
             a_numero(celda(r, "plazo"), r, None, calidad, "Plazo"),
             a_fecha(celda(r, "vto_1ra"), r, calidad, "VTO 1era Vigencia"),
             a_fecha(celda(r, "prox_vcto"), r, calidad, "Prox VCTO"),
             a_fecha(celda(r, "prox_incr"), r, calidad, "Prox Incremento"),
             tipo_canon, pct_var, bool_sn(celda(r, "admon_incl")),
             a_numero(celda(r, "reembolso_admon"), r, None, calidad, "Vr Reembolso Admon"),
             bool_sn(celda(r, "com_arr")),
             a_fraccion(celda(r, "pct_com_arr"), r, None, calidad, "% Comision Arr"),
             asegurado, cat_aseg.id(aseguradora) if aseguradora else None,
             a_fraccion(celda(r, "pct_seguro"), r, None, calidad, "% Seguro"),
             limpiar_texto(celda(r, "obs_contrato"))))
        contrato_id = cur.lastrowid
        n_contratos += 1

        if canon is not None:
            con.execute(
                "INSERT INTO canon_historico (contrato_id, fecha_desde, valor_mensual) VALUES (?,?,?)",
                (contrato_id, fecha_corte, canon))

        # Incremento año 1 (columnas "Tipo Incremento Año Actual" + "Puntos IPC")
        tipo_incr = limpiar_texto(celda(r, "tipo_incr"))
        puntos = a_numero(celda(r, "puntos_ipc"), r, None, calidad, "Puntos IPC")
        if tipo_incr or puntos is not None:
            interp = interpretar_incremento(tipo_incr or "IPC", r, calidad, "Tipo Incremento")
            if interp:
                tipo_i, pts, pct_f, detalle = interp
                if puntos:
                    tipo_i, pts = "IPC_MAS_PUNTOS", puntos
                con.execute(
                    """INSERT OR REPLACE INTO contrato_incremento
                         (contrato_id, anio_contrato, tipo, puntos_ipc, pct_fijo, detalle)
                       VALUES (?,?,?,?,?,?)""",
                    (contrato_id, 1, tipo_i, pts, pct_f, detalle))
        # Incrementos años 2..10 (columnas 79..88; la 88 es "Año 10" duplicada)
        for offset, anio_c in enumerate(range(2, 11)):
            v = ws.cell(r, 79 + offset).value
            interp = interpretar_incremento(v, r, calidad, f"Incremento Año {anio_c}")
            if interp:
                tipo_i, pts, pct_f, detalle = interp
                con.execute(
                    """INSERT OR REPLACE INTO contrato_incremento
                         (contrato_id, anio_contrato, tipo, puntos_ipc, pct_fijo, detalle)
                       VALUES (?,?,?,?,?,?)""",
                    (contrato_id, anio_c, tipo_i, pts, pct_f, detalle))

        # % ventas por año
        for n_anio, clave in enumerate(["pv1", "pv2", "pv3", "pv4", "pv5"], start=1):
            pv = a_fraccion(celda(r, clave), r, None, calidad, f"% Ventas Año {n_anio}")
            if pv is not None:
                con.execute(
                    """INSERT OR REPLACE INTO contrato_pct_ventas
                         (contrato_id, anio_contrato, pct_ventas) VALUES (?,?,?)""",
                    (contrato_id, n_anio, pv))

    con.commit()

    calidad.guardar(args.reporte)

    def contar(tabla):
        return con.execute(f"SELECT COUNT(*) FROM {tabla}").fetchone()[0]

    print(f"Base de datos generada: {salida}")
    for t in ["sociedad", "proyecto", "ciudad", "inmueble", "avaluo", "transaccion",
              "leasing", "arrendatario", "contrato", "canon_historico",
              "contrato_incremento", "contrato_pct_ventas", "egreso_mensual"]:
        print(f"  {t:22s} {contar(t):6d} filas")
    print(f"Hallazgos de calidad: {len(calidad.filas)} -> {args.reporte}")
    con.close()


if __name__ == "__main__":
    sys.exit(main())
