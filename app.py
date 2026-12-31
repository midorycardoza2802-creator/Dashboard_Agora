import base64
import io
import os
import re
import unicodedata
from datetime import date, datetime, timedelta

import pandas as pd
from sqlalchemy import create_engine, text
from sqlalchemy.engine import URL
import plotly.express as px
import streamlit as st
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# ============================================================
# CONFIGURACIÓN
# ============================================================

st.set_page_config(
    page_title="Dashboard Operativo",
    page_icon="📊",
    layout="wide",
)

APP_DIR = os.path.dirname(os.path.abspath(__file__))
# La base de datos vive en Supabase (PostgreSQL). La URL se configura en Streamlit Secrets.
DATABASE_URL = st.secrets.get("DATABASE_URL", "")
if not DATABASE_URL:
    st.error("Falta configurar DATABASE_URL en Streamlit → Settings → Secrets.")
    st.stop()
# Normaliza URLs postgres:// antiguas y fuerza el driver psycopg2.
if DATABASE_URL.startswith("postgres://"):
    DATABASE_URL = DATABASE_URL.replace("postgres://", "postgresql+psycopg2://", 1)
elif DATABASE_URL.startswith("postgresql://"):
    DATABASE_URL = DATABASE_URL.replace("postgresql://", "postgresql+psycopg2://", 1)
DB_ENGINE = create_engine(DATABASE_URL, pool_pre_ping=True, pool_recycle=1800)

LOGO_AGORA_BASE64 = "UklGRhwIAABXRUJQVlA4WAoAAAAgAAAAxwAAxwAASUNDUMgBAAAAAAHIAAAAAAQwAABtbnRyUkdCIFhZWiAH4AABAAEAAAAAAABhY3NwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAQAA9tYAAQAAAADTLQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAlkZXNjAAAA8AAAACRyWFlaAAABFAAAABRnWFlaAAABKAAAABRiWFlaAAABPAAAABR3dHB0AAABUAAAABRyVFJDAAABZAAAAChnVFJDAAABZAAAAChiVFJDAAABZAAAAChjcHJ0AAABjAAAADxtbHVjAAAAAAAAAAEAAAAMZW5VUwAAAAgAAAAcAHMAUgBHAEJYWVogAAAAAAAAb6IAADj1AAADkFhZWiAAAAAAAABimQAAt4UAABjaWFlaIAAAAAAAACSgAAAPhAAAts9YWVogAAAAAAAA9tYAAQAAAADTLXBhcmEAAAAAAAQAAAACZmYAAPKnAAANWQAAE9AAAApbAAAAAAAAAABtbHVjAAAAAAAAAAEAAAAMZW5VUwAAACAAAAAcAEcAbwBvAGcAbABlACAASQBuAGMALgAgADIAMAAxADZWUDggLgYAAJAoAJ0BKsgAyAA+bTaWSCQjIiEmt1hAgA2JZW7hdJv1IZf9V5r1c/yvju514t3cdj5/Vr3Q/oD2CP1c86X1J+Y/zeP930nXVTc/N7Rv7bfszZuD87uQAcuwuVeEMZTaqBMA9JTvqfv4tLZBwKi/WVLHsg4FRfrKlj2QcCov1lSx7H+xK/FcbRe3sk5fTzPLE5dvmBBnbZ7ItM/O8cq4zC3T+OxG7Y8+hARvhZNQ3579+EXsKT85F6z1T62ugSTZAi7sf7nl3+N/JnfUyjT6ZoLmsOB6sQ+3dsJx/5oqP26fmLGA6V8NamGGOa+ExgXUP1eZIF9iK7uw6CzwiCWwsguWBLZjwd19X8Y9C8WXqP3YctgX4og+1vLNqdLVoDTknVlp0jljjYlfKkIlkMMOYv9ZUseyDgVF+sqWPZBwKi/WVLHsg4FRfrKlj2P4AAD+/6WgAACF6jC16LfzkpuLgS93T7PX1lU6WDpv6ZTgRT5f3zkc63DJIpDsGWrG8u6PzpFtkpKTTHUg9CDbsQyIE+ZvMjWhR0uxH7IZEr1+E+g1mK0GVdcBecIg6TLiojV5s6k7yU7O/5cORm7KIWJZRsehA1kF9GquOqOfviJp6fl1Y14jQogmfPx59p+1N3xySjDMZ8GdsBkS3qNbhQEnzvS4SM7FVqMjsdXDkIl9dI6LP6u8JOwEv/TBY6zqWa4lsi8V+ReBy28oDm/fBecG2Xk2jMkNqW7BZd5E8oDMLWJKhq1uSWifqUEXKkrU2NgzjINM50nTT5MGY8SVOog+odHIMcJzT9PffhQzVcjXL5V9C8iAYJIYhPE0jCPoFtGVIrbggyJPgBs3WW5h6acccQQGKOKa+KvN1s8Mf7/jFWt3ab9AOImWPZUWlHrZfbEwzHMxAgx6bG6/73g1iblcbgsoHnr+K4abfdjQGXOefMfABT5K5fUYO1rrFLkibehqZAnK67c7u4HR5M6fcqytZHtHTpHikPxcPN1Hv1q7q12SKBxHE0JERuCcMGOi27F/FDH5u771JoP00lWQwhU/QNlX2pU8z9/Y23oh32p4ncT/B09mY4R/p+zAe1tB+ISnX5+xWjRKHnEeJJ/FykosYXfY8aqKNDm7yuML9fOJwH5tzc4dVponUm+2ckFtpElBD87AME3Wtysnvqyqev0DBqoiT0LdW1Hz0cDWSmFxK0huSETvSVnRpJqtvj/FZIwR9yRb5Qioz5eQm4qlVyjw3V294XbimK5Hk2SSL0xxFQAxxdw62pHAx5ab01p+KLPd3iSVRayicyuZHlHViIvpnga7CNOI0EXxnZiesLJ01lY7teqcSqCFpVVJpKR9cxe/dIsFDUy/DPQ564lCcoo3ZxTjdu9m1PnlCUa5IyvxhAWz9uoe3094eK8x/g8BHSsFTxTu5ApdyA4MMPdRPF8oWmdpt6pjJI0NS3nLAzN+db+5b8Hu9kG8TXkepf1b8X8hpbrxXlqdcfyrXAcGvp6dUVXFHFajQpxfhBFCMK2KS9OSflaXJFVahACbPrsqxfjxiJb8lRAVlQOzvevOE+8P6mYtudu96zAcwnYojTCv8x9cY7R0Kio3Yifk9a3DuRrpthuiatMyGWB4pzzHdKN50fxbgsXPCdmYuhZokgBq97j+JPnGWX0mzQ/7AJcFtUU1iddxQEptuUsme4RLHRTUUVGCUvybbvR9UityWndbSb3Srjhg22O91CNcEV4+vQjsMVGgzDYuQg9BpyN4hkV9gH2HOpIj7lqIpJWo6XoTcUPM0a5gbpNjMMo9g5CUVqzFV5/+AnTnENk+iPiFoJKcKem8++P+h66vAQUdLOkB4iGJxuak6Dz2V8KdYa9W3XXlvADdlTwPtf5D9uyoBx7FezDSJh+KahfvjrQvv68el1tUopWMWPZ7siYdK5PywXVKJZrpzJ61iStlchgQiyuirvw2J1M9hh+O1eYnmYrXW0j0j0lukVoye5QZUiV0bak8ydXDsKf1iyAGXodeLcc+Ka1trGvZWdcylO1ApFHF8p95FwpH+OWLKvHROhyoDmBsiPahZbd2zAVlmiq5QKHRxJd8980QYcgNKp0Smhl6DqKYbvzAE6Gh7AAAAAAAAAA="

# Identidad visual Ágora
px.defaults.template = "plotly_white"
px.defaults.color_discrete_sequence = ["#63C1D0", "#279EAF", "#8AD5DE", "#477D89", "#A9E6EA"]

st.markdown("""
<style>
    :root {
        --agora-cyan: #63C1D0;
        --agora-cyan-dark: #279EAF;
        --agora-bg: #F4FBFC;
        --agora-text: #29434A;
    }
    .stApp { background: var(--agora-bg); color: var(--agora-text); }
    [data-testid="stHeader"] { background: rgba(244,251,252,0.94); }
    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, #E5F6F8 0%, #F7FCFD 100%);
        border-right: 1px solid #CDECEF;
    }
    [data-testid="stSidebar"] h1, [data-testid="stSidebar"] h2,
    [data-testid="stSidebar"] h3, h1, h2, h3 {
        color: #247F8C !important;
    }
    h1 { letter-spacing: -0.6px; }
    [data-testid="stMetric"] {
        background: #FFFFFF; border: 1px solid #D9EFF1;
        border-left: 4px solid var(--agora-cyan);
        padding: 15px 17px; border-radius: 12px;
        box-shadow: 0 3px 12px rgba(39, 158, 175, 0.07);
    }
    [data-testid="stMetricLabel"] { color: #52747A; font-weight: 600; }
    [data-testid="stMetricValue"] { color: #247F8C; }
    div[data-testid="stTabs"] button[role="tab"] {
        color: #52747A; font-weight: 650; border-radius: 9px 9px 0 0;
    }
    div[data-testid="stTabs"] button[aria-selected="true"] {
        color: #279EAF !important; border-bottom: 3px solid #63C1D0 !important;
    }
    .stButton > button, .stDownloadButton > button {
        background: #279EAF; color: #FFFFFF; border: 0;
        border-radius: 9px; font-weight: 600;
    }
    .stButton > button:hover, .stDownloadButton > button:hover {
        background: #207F8C; color: #FFFFFF;
    }
    div[data-testid="stExpander"] {
        border: 1px solid #D9EFF1; border-radius: 10px; background: #FFFFFF;
    }
</style>
""", unsafe_allow_html=True)



MINIMOS = {
    "CAMINOS DEL INCA": {"autos": 40, "motos": 20},
    "COLONIAL": {"autos": 30, "motos": 30},
    "HIGUERETA": {"autos": 30, "motos": 30},
    "AYACUCHO": {"autos": 30, "motos": 30},
    "CURVA": {"autos": 30, "motos": 30},
    "MONTERRICO": {"autos": 30, "motos": 30},
    "IZAGUIRRE": {"autos": 30, "motos": 25},
    "MIRAFLORES": {"autos": 40, "motos": 20},
    "SAN ISIDRO": {"autos": 40, "motos": 20},
}

TARIFAS = {
    "AUTO 1": 11.00,
    "AUTO 2": 8.90,
    "AUTO 3": 8.50,
    "MOTO": 7.70,
    "MOTO G4": 10.00,
    "MOTO G4 2": 8.80,
}

FACTOR_DOMINGO_FERIADO = 1.35
CATEGORIAS = list(TARIFAS.keys())
TIPOS_BASE_VALIDOS = {"AUTO", "MOTO", "G4"}

EQUIVALENCIAS_TIENDA = {
    "PLAZA VEA CAMINOS DEL INCA": "CAMINOS DEL INCA",
    "PLAZA VEA CAMINOS": "CAMINOS DEL INCA",
    "CAMINOS DEL INCA": "CAMINOS DEL INCA",
    "PLAZA VEA COLONIAL": "COLONIAL",
    "COLONIAL": "COLONIAL",
    "PLAZA VEA HIGUERETA": "HIGUERETA",
    "HIGUERETA": "HIGUERETA",
    "PLAZA VEA AYACUCHO": "AYACUCHO",
    "AYACUCHO": "AYACUCHO",
    "PLAZA VEA LA CURVA": "CURVA",
    "LA CURVA": "CURVA",
    "CURVA": "CURVA",
    "PLAZA VEA MONTERRICO": "MONTERRICO",
    "VIVANDA MONTERRICO": "MONTERRICO",
    "MONTERRICO": "MONTERRICO",
    "PLAZA VEA IZAGUIRRE": "IZAGUIRRE",
    "IZAGUIRRE": "IZAGUIRRE",
    "PLAZA VEA MIRAFLORES": "MIRAFLORES",
    "MIRAFLORES": "MIRAFLORES",
    "PLAZA VEA SAN ISIDRO": "SAN ISIDRO",
    "SAN ISIDRO": "SAN ISIDRO",
    "PROMART ATE": "PROMART ATE",
    "AGORA PROMART ATE": "PROMART ATE",
    "PROMART SALAVERRY": "PROMART SALAVERRY",
    "AGORA PROMART SALAVERRY": "PROMART SALAVERRY",
}


# ============================================================
# FUNCIONES GENERALES
# ============================================================

def normalizar_texto(valor):
    if valor is None:
        return ""

    texto = str(valor).strip()
    texto = re.sub(r"\s+", " ", texto)
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(
        c for c in texto if not unicodedata.combining(c)
    )

    return texto.upper().strip()


def normalizar_tienda(valor):
    """Unifica nombres de tiendas quitando prefijos comerciales AGORA/PVEA."""
    texto = normalizar_texto(valor)

    # Los prefijos AGORA y PVEA no identifican una tienda distinta.
    # Se eliminan en cualquier combinación inicial: "AGORA PVEA MIRAFLORES"
    # y "MIRAFLORES" deben terminar con el mismo nombre normalizado.
    prefijos = ("AGORA ", "PVEA ")
    cambio = True
    while texto and cambio:
        cambio = False
        for prefijo in prefijos:
            if texto.startswith(prefijo):
                texto = texto[len(prefijo):].strip()
                cambio = True
                break

    return EQUIVALENCIAS_TIENDA.get(
        texto,
        texto.title() if texto else "SIN TIENDA"
    )


def normalizar_tienda_prefactura(valor):
    # Mantener la misma regla para prefacturas, asistencias y pedidos.
    return normalizar_tienda(valor)


def a_fecha(valor):
    if valor is None or valor == "":
        return None

    try:
        fecha = pd.to_datetime(valor, errors="coerce")

        if pd.isna(fecha):
            return None

        return fecha.date()

    except Exception:
        return None


def a_fecha_hora(valor):
    if valor is None or valor == "":
        return None

    try:
        resultado = pd.to_datetime(valor, errors="coerce")

        if pd.isna(resultado):
            return None

        return (
            resultado.to_pydatetime()
            if hasattr(resultado, "to_pydatetime")
            else resultado
        )

    except Exception:
        return None


def buscar_columna(headers, opciones):
    mapa = {
        normalizar_texto(h): i
        for i, h in enumerate(headers)
        if h is not None
    }

    for opcion in opciones:
        clave = normalizar_texto(opcion)

        if clave in mapa:
            return mapa[clave]

    return None


# ============================================================
# BASE DE DATOS EN SUPABASE (POSTGRESQL)
# ============================================================

class ResultadoDB:
    """Adaptador pequeño para conservar el uso de fetchone/fetchall del código original."""
    def __init__(self, result):
        self._result = result
    def fetchone(self):
        row = self._result.fetchone()
        return tuple(row) if row is not None else None
    def fetchall(self):
        return [tuple(row) for row in self._result.fetchall()]

class ConexionDB:
    """Mantiene la interfaz usada por el dashboard y ejecuta SQL en PostgreSQL."""
    def __init__(self, engine):
        self._conn = engine.connect()
        self._trans = None
    def _sql(self, sql):
        sql = sql.strip()
        if sql.upper().startswith("PRAGMA TABLE_INFO("):
            tabla = re.search(r"PRAGMA\s+table_info\(([^)]+)\)", sql, re.I).group(1).strip('"`[] ')
            return ("SELECT ordinal_position-1 AS cid, column_name, data_type, "
                    "0 AS notnull, column_default, ordinal_position-1 AS pk "
                    "FROM information_schema.columns WHERE table_schema='public' AND table_name=%s "
                    "ORDER BY ordinal_position", tabla)
        if re.search(r"DELETE\s+FROM\s+sqlite_sequence", sql, re.I):
            return None, None
        # Reemplaza marcadores SQLite ? por %s (los SQL de esta app no contienen ? literales).
        sql = sql.replace("?", "%s")
        # DDL SQLite -> PostgreSQL
        sql = re.sub(r"INTEGER\s+PRIMARY\s+KEY\s+AUTOINCREMENT", "BIGSERIAL PRIMARY KEY", sql, flags=re.I)
        # Compatibilidad de INSERT OR REPLACE para la tabla de pedidos.
        if re.search(r"INSERT\s+OR\s+REPLACE\s+INTO\s+pedidos", sql, re.I):
            sql = re.sub(r"INSERT\s+OR\s+REPLACE\s+INTO", "INSERT INTO", sql, flags=re.I)
            sql += (" ON CONFLICT (job_number) DO UPDATE SET fecha=EXCLUDED.fecha, "
                    "tienda=EXCLUDED.tienda, categoria=EXCLUDED.categoria, "
                    "tipo_base=EXCLUDED.tipo_base, conductor=EXCLUDED.conductor, "
                    "numero_ruta=EXCLUDED.numero_ruta, fecha_carga=EXCLUDED.fecha_carga")
        return sql, None
    def execute(self, sql, params=()):
        translated, special = self._sql(sql)
        if translated is None:
            return ResultadoDB(self._conn.exec_driver_sql("SELECT 1 WHERE FALSE"))
        if special is not None:
            params = (special,)
        return ResultadoDB(self._conn.exec_driver_sql(translated, tuple(params or ())))
    def executemany(self, sql, seq):
        translated, special = self._sql(sql)
        if translated is None:
            return ResultadoDB(self._conn.exec_driver_sql("SELECT 1 WHERE FALSE"))

        # Ejecutar cada fila individualmente evita incompatibilidades de
        # executemany entre SQLAlchemy y el driver PostgreSQL (psycopg).
        # Se mantiene la transacción externa del bloque "with conn:".
        result = None
        for params in seq:
            result = self._conn.exec_driver_sql(
                translated,
                tuple(params or ())
            )
        if result is None:
            result = self._conn.exec_driver_sql("SELECT 1 WHERE FALSE")
        return ResultadoDB(result)
    def __enter__(self):
        # SQLAlchemy abre una transacción implícita al ejecutar el primer SQL.
        # Reutilizamos esa transacción para que las operaciones agrupadas sean atómicas.
        self._trans = self._conn.get_transaction() or self._conn.begin()
        return self
    def __exit__(self, exc_type, exc, tb):
        if self._trans is not None:
            if exc_type is None: self._trans.commit()
            else: self._trans.rollback()
            self._trans = None
        return False
    def commit(self):
        if self._trans is not None:
            self._trans.commit(); self._trans = None
    def close(self):
        self._conn.close()

def conectar_db():
    conn = ConexionDB(DB_ENGINE)

    # Crear todas las tablas dentro de una única transacción y confirmarla.
    # Sin este bloque, SQLAlchemy deja el DDL sin confirmar y otras conexiones
    # (por ejemplo, pd.read_sql_query usando DB_ENGINE) no ven la tabla pedidos.
    with conn:
        conn.execute("""CREATE TABLE IF NOT EXISTS pedidos (
            job_number TEXT PRIMARY KEY, fecha TEXT NOT NULL, tienda TEXT NOT NULL,
            categoria TEXT NOT NULL, tipo_base TEXT, conductor TEXT,
            numero_ruta INTEGER, fecha_carga TEXT NOT NULL)""")
        conn.execute("CREATE TABLE IF NOT EXISTS feriados (fecha TEXT PRIMARY KEY)")
        conn.execute("""CREATE TABLE IF NOT EXISTS cargas (
            id BIGSERIAL PRIMARY KEY, archivo TEXT, fecha_carga TEXT, desde TEXT, hasta TEXT,
            pedidos_guardados INTEGER, fechas_reemplazadas TEXT)""")
        conn.execute("""CREATE TABLE IF NOT EXISTS asistencias (
            id BIGSERIAL PRIMARY KEY, grupo TEXT NOT NULL, fecha TEXT, tienda TEXT,
            tipo_servicio TEXT, documento TEXT, nombre TEXT, monto DOUBLE PRECISION,
            horas DOUBLE PRECISION DEFAULT 0, cantidad_pedidos DOUBLE PRECISION DEFAULT 0,
            tipo_driver TEXT DEFAULT '', archivo TEXT, periodo_inicio TEXT NOT NULL,
            periodo_fin TEXT NOT NULL, fecha_carga TEXT NOT NULL)""")
        conn.execute("""CREATE TABLE IF NOT EXISTS costos_prefactura_driver_mensual (
            id BIGSERIAL PRIMARY KEY, mes TEXT NOT NULL, tienda TEXT NOT NULL,
            monto DOUBLE PRECISION NOT NULL, archivo TEXT, fecha_carga TEXT NOT NULL,
            UNIQUE(mes, tienda))""")
        conn.execute("""CREATE TABLE IF NOT EXISTS gastos_extras (
            id BIGSERIAL PRIMARY KEY, fecha TEXT NOT NULL, tienda TEXT NOT NULL,
            concepto TEXT DEFAULT '', monto DOUBLE PRECISION NOT NULL, archivo TEXT,
            periodo_inicio TEXT NOT NULL, periodo_fin TEXT NOT NULL, fecha_carga TEXT NOT NULL)""")
        conn.execute("""CREATE TABLE IF NOT EXISTS archivo_mes_asignado (
            archivo TEXT PRIMARY KEY, mes TEXT NOT NULL, actualizado TEXT NOT NULL)""")
        conn.execute("""CREATE TABLE IF NOT EXISTS ventas_prefacturas (
            id BIGSERIAL PRIMARY KEY, grupo TEXT NOT NULL, fecha TEXT NOT NULL,
            tienda TEXT NOT NULL, documento TEXT, nombre TEXT, monto DOUBLE PRECISION NOT NULL,
            horas DOUBLE PRECISION DEFAULT 0, archivo TEXT, periodo_inicio TEXT NOT NULL,
            periodo_fin TEXT NOT NULL, fecha_carga TEXT NOT NULL)""")

    return conn


def guardar_importacion(conn, registros, nombre_archivo):
    if not registros:
        raise ValueError(
            "No se encontraron pedidos válidos para guardar."
        )

    df = pd.DataFrame(registros)

    df = df.drop_duplicates(
        subset=["job_number"],
        keep="last"
    )

    fechas = sorted(df["fecha"].unique().tolist())
    fecha_carga = datetime.now().isoformat(timespec="seconds")

    # Reemplaza solamente las fechas incluidas en el Excel.
    with conn:

        for fecha in fechas:
            conn.execute(
                "DELETE FROM pedidos WHERE fecha = ?",
                (fecha,)
            )

        filas = [
            (
                str(r.job_number),
                str(r.fecha),
                str(r.tienda),
                str(r.categoria),
                str(r.tipo_base),
                str(r.conductor),
                int(r.numero_ruta),
                fecha_carga,
            )
            for r in df.itertuples(index=False)
        ]

        conn.executemany("""
            INSERT OR REPLACE INTO pedidos
            (
                job_number, fecha, tienda, categoria,
                tipo_base, conductor, numero_ruta, fecha_carga
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, filas)

        conn.execute("""
            INSERT INTO cargas
            (
                archivo, fecha_carga, desde, hasta,
                pedidos_guardados, fechas_reemplazadas
            )
            VALUES (?, ?, ?, ?, ?, ?)
        """, (
            nombre_archivo,
            fecha_carga,
            min(fechas),
            max(fechas),
            len(df),
            ", ".join(fechas),
        ))

    return len(df), fechas


def leer_historial(conn):
    df = pd.read_sql_query(
        "SELECT * FROM pedidos",
        DB_ENGINE
    )

    if not df.empty:
        df["Fecha"] = pd.to_datetime(
            df["fecha"]
        ).dt.date

        df["Tienda"] = df["tienda"]
        df["Categoría"] = df["categoria"]

    return df


# ============================================================
# PROCESAR EXCEL
# ============================================================

def procesar_excel(archivo):

    contenido = archivo.getvalue()

    libro = load_workbook(
        io.BytesIO(contenido),
        data_only=True,
        read_only=True
    )

    nombre_hoja = (
        "Hoja1"
        if "Hoja1" in libro.sheetnames
        else libro.sheetnames[0]
    )

    ws = libro[nombre_hoja]

    headers = [
        c.value
        for c in next(
            ws.iter_rows(min_row=1, max_row=1)
        )
    ]

    idx = {
        "job": buscar_columna(headers, ["job_number"]),
        "estado": buscar_columna(headers, ["job_status"]),
        "tienda": buscar_columna(headers, ["Tienda"]),
        "fecha": buscar_columna(headers, ["slot_from", "FECHA"]),
        "tipo": buscar_columna(headers, ["TIPO DE AUTO"]),
        "tipo_vehiculo": buscar_columna(headers, ["TIPO DE VEHÍCULO"]),
        "numero_pedidos_td": buscar_columna(
            headers,
            ["NÚMERO DE PEDIDOS TD"]
        ),
        "conductor": buscar_columna(headers, ["driver_name"]),
        "inicio_ruta": buscar_columna(
            headers,
            ["transfer_from_start"]
        ),
        "fin_entrega": buscar_columna(
            headers,
            ["delivered_end"]
        ),
        "dni": buscar_columna(
            headers,
            ["DNI_dirver", "DNI_driver"]
        ),
    }

    requeridas = [
        "job", "estado", "tienda", "fecha",
        "conductor", "inicio_ruta", "fin_entrega"
    ]

    faltantes = [
        k for k in requeridas
        if idx[k] is None
    ]

    if faltantes:
        raise ValueError(
            "Faltan columnas esenciales en Hoja1: "
            + ", ".join(faltantes)
        )

    # Mapa de conductores.
    mapa_nombre = {}
    mapa_dni = {}

    if "BASE CONDUCTORES" in libro.sheetnames:

        wb_base = libro["BASE CONDUCTORES"]
        base_rows = wb_base.iter_rows(values_only=True)
        base_headers = next(base_rows, [])

        i_dni = buscar_columna(base_headers, ["DNI"])
        i_nombre = buscar_columna(
            base_headers,
            ["driver_name"]
        )
        i_tipo = buscar_columna(
            base_headers,
            ["TIPO DE AUTO"]
        )

        if i_nombre is not None and i_tipo is not None:

            for row in base_rows:

                if len(row) <= max(i_nombre, i_tipo):
                    continue

                nombre = normalizar_texto(row[i_nombre])
                tipo = normalizar_texto(row[i_tipo])

                if nombre and tipo in TIPOS_BASE_VALIDOS:
                    mapa_nombre[nombre] = tipo

                if i_dni is not None and len(row) > i_dni:
                    dni = normalizar_texto(row[i_dni])

                    if dni and tipo in TIPOS_BASE_VALIDOS:
                        mapa_dni[dni] = tipo

    max_idx = max(
        i for i in idx.values()
        if i is not None
    )

    # Comprobar si la columna auxiliar tiene resultados.
    helper_tipo_con_resultados = False

    if idx["tipo_vehiculo"] is not None:

        limite_prueba = min(ws.max_row, 1000)

        for fila_prueba in ws.iter_rows(
            min_row=2,
            max_row=limite_prueba,
            max_col=idx["tipo_vehiculo"] + 1,
            values_only=True
        ):

            if len(fila_prueba) > idx["tipo_vehiculo"]:

                candidato = normalizar_texto(
                    fila_prueba[idx["tipo_vehiculo"]]
                )

                if candidato in TIPOS_BASE_VALIDOS:
                    helper_tipo_con_resultados = True
                    break

    registros = []

    conductor_anterior = None
    fin_entrega_anterior = None
    numero_ruta = 0
    filas_leidas = 0
    vacias_consecutivas = 0

    for row in ws.iter_rows(
        min_row=2,
        max_col=max_idx + 1,
        values_only=True
    ):

        job = (
            row[idx["job"]]
            if idx["job"] < len(row)
            else None
        )

        if job is None or str(job).strip() == "":

            vacias_consecutivas += 1

            if vacias_consecutivas >= 10:
                break

            continue

        vacias_consecutivas = 0
        filas_leidas += 1

        estado = normalizar_texto(
            row[idx["estado"]]
        )

        tienda = normalizar_tienda(
            row[idx["tienda"]]
        )

        fecha = a_fecha(
            row[idx["fecha"]]
        )

        conductor_valor = row[idx["conductor"]]

        conductor = (
            str(conductor_valor).strip()
            if conductor_valor is not None
            else ""
        )

        inicio = a_fecha_hora(
            row[idx["inicio_ruta"]]
        )

        fin_actual = a_fecha_hora(
            row[idx["fin_entrega"]]
        )

        cambio_conductor = (
            filas_leidas == 1
            or conductor != conductor_anterior
        )

        nueva_por_hora = (
            inicio is not None
            and fin_entrega_anterior is not None
            and inicio > fin_entrega_anterior
        )

        nueva_ruta = (
            cambio_conductor
            or nueva_por_hora
        )

        if nueva_ruta:
            numero_ruta = 1
        else:
            numero_ruta += 1

        conductor_anterior = conductor
        fin_entrega_anterior = fin_actual

        tipo = ""

        if helper_tipo_con_resultados:

            if (
                idx["tipo_vehiculo"] is not None
                and idx["tipo_vehiculo"] < len(row)
            ):

                candidato = normalizar_texto(
                    row[idx["tipo_vehiculo"]]
                )

                if candidato in TIPOS_BASE_VALIDOS:
                    tipo = candidato

        else:

            if (
                idx["tipo"] is not None
                and idx["tipo"] < len(row)
            ):

                candidato = normalizar_texto(
                    row[idx["tipo"]]
                )

                if candidato in TIPOS_BASE_VALIDOS:
                    tipo = candidato

            if not tipo:
                tipo = mapa_nombre.get(
                    normalizar_texto(conductor),
                    ""
                )

            if (
                not tipo
                and idx["dni"] is not None
                and idx["dni"] < len(row)
            ):

                dni = normalizar_texto(
                    row[idx["dni"]]
                )

                tipo = mapa_dni.get(dni, "")

        numero_para_categoria = numero_ruta

        if (
            idx["numero_pedidos_td"] is not None
            and idx["numero_pedidos_td"] < len(row)
        ):

            valor_numero = row[
                idx["numero_pedidos_td"]
            ]

            try:
                if (
                    valor_numero is not None
                    and str(valor_numero).strip() != ""
                ):
                    numero_para_categoria = int(
                        float(valor_numero)
                    )

            except (TypeError, ValueError):
                pass

        if tipo == "AUTO":

            categoria = (
                f"AUTO {min(numero_para_categoria, 3)}"
            )

        elif tipo == "G4":

            categoria = (
                "MOTO G4"
                if numero_para_categoria == 1
                else "MOTO G4 2"
            )

        elif tipo == "MOTO":

            categoria = "MOTO"

        else:

            categoria = "EXCLUIR"

        if (
            estado == "FINISHED"
            and categoria in CATEGORIAS
            and fecha is not None
            and tienda != "SIN TIENDA"
        ):

            registros.append({
                "job_number": str(job).strip(),
                "fecha": fecha.isoformat(),
                "tienda": tienda,
                "categoria": categoria,
                "tipo_base": tipo,
                "conductor": conductor,
                "numero_ruta": numero_ruta,
            })

    libro.close()

    if not registros:
        raise ValueError(
            "No se encontraron pedidos FINISHED con tipo de vehículo reconocido. "
            "Verifica Hoja1 y BASE CONDUCTORES."
        )

    return registros, filas_leidas, nombre_hoja


# ============================================================
# CÁLCULO DE PREFACTURACIÓN
# ============================================================

def calcular_prefactura(base, feriados):

    if base.empty:
        # Mantener el esquema esperado por Ventas, Costos, Margen y exportación
        # incluso cuando todavía no se han cargado pedidos para el periodo.
        return pd.DataFrame(columns=[
            "Tienda", "Fecha", "Día", "Categoría",
            "AUTO 1", "AUTO 2", "AUTO 3", "MOTO", "MOTO G4", "MOTO G4 2",
            "Autos pedidos", "Motos pedidos",
            "Mínimo autos", "Mínimo motos",
            "Autos asegurables", "Motos asegurables",
            "Domingo", "Feriado", "Tarifa especial", "Factor",
            "Aumento noviembre", "Total (S/)",
        ])

    conteos = (
        base.groupby(["Tienda", "Fecha", "Categoría"])
        .size()
        .unstack(fill_value=0)
        .reset_index()
    )

    for categoria in CATEGORIAS:

        if categoria not in conteos.columns:
            conteos[categoria] = 0

    conteos["Autos pedidos"] = conteos[
        ["AUTO 1", "AUTO 2", "AUTO 3"]
    ].sum(axis=1)

    conteos["Motos pedidos"] = conteos[
        ["MOTO", "MOTO G4", "MOTO G4 2"]
    ].sum(axis=1)

    conteos["Mínimo autos"] = conteos["Tienda"].map(
        lambda t: MINIMOS.get(t, {}).get("autos", 0)
    )

    conteos["Mínimo motos"] = conteos["Tienda"].map(
        lambda t: MINIMOS.get(t, {}).get("motos", 0)
    )

    # Unidades asegurables para alcanzar el mínimo.
    conteos["Autos asegurables"] = (
        conteos["Mínimo autos"]
        - conteos["Autos pedidos"]
    ).clip(lower=0)

    conteos["Motos asegurables"] = (
        conteos["Mínimo motos"]
        - conteos["Motos pedidos"]
    ).clip(lower=0)

    conteos["Domingo"] = (
        pd.to_datetime(conteos["Fecha"])
        .dt.dayofweek.eq(6)
    )

    conteos["Feriado"] = conteos["Fecha"].isin(
        feriados
    )

    conteos["Tarifa especial"] = (
        conteos["Domingo"]
        | conteos["Feriado"]
    )

    conteos["Factor"] = conteos[
        "Tarifa especial"
    ].map(
        lambda x: FACTOR_DOMINGO_FERIADO if x else 1.0
    )

    # Noviembre conserva su aumento histórico de S/ 1.00. En diciembre
    # también se incrementan S/ 1.00 todas las tarifas y tiendas.
    # Excepción adicional: en SAN ISIDRO, durante diciembre, AUTO 1/2/3
    # se valorizan todos con tarifa base S/ 11.00; con el aumento de diciembre
    # el importe unitario final es S/ 12.00 (antes del factor domingo/feriado).
    fechas_calculo = pd.to_datetime(conteos["Fecha"])
    conteos["Aumento noviembre"] = fechas_calculo.dt.month.eq(11)
    conteos["Aumento diciembre"] = fechas_calculo.dt.month.eq(12)
    conteos["Aumento tarifario"] = (
        conteos["Aumento noviembre"] | conteos["Aumento diciembre"]
    )

    for categoria, tarifa in TARIFAS.items():
        tarifa_base = pd.Series(float(tarifa), index=conteos.index, dtype="float64")
        if categoria in ("AUTO 1", "AUTO 2", "AUTO 3"):
            excepcion_san_isidro = (
                conteos["Tienda"].astype(str).str.upper().eq("SAN ISIDRO")
                & conteos["Aumento diciembre"]
            )
            tarifa_base = tarifa_base.where(~excepcion_san_isidro, 11.0)

        tarifa_ajustada = tarifa_base + conteos["Aumento tarifario"].astype(float)
        conteos[f"Tarifa {categoria}"] = tarifa_ajustada * conteos["Factor"]
        conteos[f"Importe {categoria}"] = (
            conteos[categoria] * conteos[f"Tarifa {categoria}"]
        )

    # Los asegurables se valorizan al precio de AUTO 1 y MOTO. La regla
    # especial de San Isidro también aplica a los autos asegurables en diciembre.
    tarifa_auto_asegurable = (
        TARIFAS["AUTO 1"] + conteos["Aumento tarifario"].astype(float)
    )
    tarifa_auto_asegurable = tarifa_auto_asegurable.where(
        ~(conteos["Tienda"].astype(str).str.upper().eq("SAN ISIDRO")
          & conteos["Aumento diciembre"]),
        12.0
    )
    tarifa_moto_asegurable = (
        TARIFAS["MOTO"] + conteos["Aumento tarifario"].astype(float)
    )

    conteos["Importe autos asegurables"] = (
        conteos["Autos asegurables"] * tarifa_auto_asegurable * conteos["Factor"]
    )
    conteos["Importe motos asegurables"] = (
        conteos["Motos asegurables"] * tarifa_moto_asegurable * conteos["Factor"]
    )

    columnas_importe = [
        f"Importe {c}"
        for c in CATEGORIAS
    ]

    conteos["Total (S/)"] = (
        conteos[columnas_importe].sum(axis=1)
        + conteos["Importe autos asegurables"]
        + conteos["Importe motos asegurables"]
    )

    conteos["Tienda con mínimo configurado"] = (
        conteos["Tienda"].isin(MINIMOS)
    )

    conteos.loc[
        ~conteos["Tienda con mínimo configurado"],
        "Total (S/)"
    ] = 0.0

    conteos["Día"] = (
        pd.to_datetime(conteos["Fecha"])
        .dt.day_name()
        .map({
            "Monday": "Lunes",
            "Tuesday": "Martes",
            "Wednesday": "Miércoles",
            "Thursday": "Jueves",
            "Friday": "Viernes",
            "Saturday": "Sábado",
            "Sunday": "Domingo",
        })
    )

    return conteos


# ============================================================
# ASISTENCIAS DE DRIVERS, SHOPPERS Y OPERARIOS
# ============================================================

def procesar_asistencia(archivo, grupo, inicio, fin):
    """
    Procesa asistencias. Para Operarios líderes, el costo se toma
    exclusivamente de DATA!BI y se guarda sin tienda para distribuirlo
    después con la regla 20% San Isidro, 15% Miraflores y resto equitativo.
    Los demás grupos conservan el procesamiento habitual.
    """
    es_lideres = "operario" in str(grupo).lower() or "lider" in str(grupo).lower()
    df = pd.read_excel(archivo, sheet_name="Data")

    if es_lideres:
        if "FECHA ACTIVACIÓN" not in df.columns:
            raise ValueError("No se encontró 'FECHA ACTIVACIÓN' en la hoja Data de líderes.")
        # BI es la columna número 61 (índice 60), independientemente del encabezado.
        if len(df.columns) <= 60:
            raise ValueError("La hoja Data de líderes no contiene la columna BI.")
        col_fecha = "FECHA ACTIVACIÓN"
        costo = df.iloc[:, 60]
        if costo.dtype == "object":
            costo = (costo.astype(str).str.strip()
                     .str.replace("S/", "", regex=False)
                     .str.replace(",", "", regex=False)
                     .str.replace(" ", "", regex=False))
        df = df.copy()
        df["__COSTO_TOTAL"] = pd.to_numeric(costo, errors="coerce").fillna(0.0)
        df[col_fecha] = pd.to_datetime(df[col_fecha], errors="coerce").dt.date
        df = df[df[col_fecha].notna() & df[col_fecha].between(inicio, fin)].copy()

        registros = []
        for row in df.to_dict("records"):
            registros.append((
                grupo, row[col_fecha].isoformat(), "SIN TIENDA", "",
                "", "", float(row["__COSTO_TOTAL"]), 0.0, 0.0, "",
                archivo.name, inicio.isoformat(), fin.isoformat(),
                datetime.now().isoformat(timespec="seconds")
            ))
        if not registros:
            raise ValueError("No se encontraron costos con fecha válida en DATA!BI dentro del periodo.")
        return registros

    requeridas = ["FECHA ACTIVACIÓN", "TIENDA", "TIPO SERVICIO", "NRO. DOC.", "NOMBRE COMPLETO"]
    faltantes = [c for c in requeridas if c not in df.columns]
    if faltantes:
        raise ValueError("Faltan columnas en la hoja Data: " + ", ".join(faltantes))

    col_costo = next((c for c in df.columns if str(c).strip().upper() == "TOTAL A PAGAR RXH"), None)
    if col_costo is None:
        raise ValueError("No se encontró la columna 'TOTAL A PAGAR RXH' en la hoja Data.")

    if len(df.columns) <= 35:
        raise ValueError("El archivo no contiene las columnas U (horas) y AJ (pedidos) del formato esperado.")

    df = df.copy()
    df["__HORAS_U"] = pd.to_numeric(df.iloc[:, 20], errors="coerce").fillna(0)
    df["__PEDIDOS_AJ"] = pd.to_numeric(df.iloc[:, 35], errors="coerce").fillna(0)
    costo = df[col_costo]
    if costo.dtype == "object":
        costo = (costo.astype(str).str.strip()
                 .str.replace("S/", "", regex=False)
                 .str.replace(",", "", regex=False))
    df["__COSTO_TOTAL"] = pd.to_numeric(costo, errors="coerce").fillna(0)

    df["FECHA ACTIVACIÓN"] = pd.to_datetime(df["FECHA ACTIVACIÓN"], errors="coerce").dt.date
    df = df[df["FECHA ACTIVACIÓN"].notna() & df["FECHA ACTIVACIÓN"].between(inicio, fin)].copy()
    df["NRO. DOC."] = df["NRO. DOC."].astype("string").str.strip()
    df["NOMBRE COMPLETO"] = df["NOMBRE COMPLETO"].fillna("").astype(str).str.strip()
    df["TIENDA"] = df["TIENDA"].apply(normalizar_tienda)
    df["TIPO SERVICIO"] = df["TIPO SERVICIO"].fillna("").astype(str).str.strip()

    registros = []
    for row in df.to_dict("records"):
        horas = float(row["__HORAS_U"] or 0)
        pedidos = float(row["__PEDIDOS_AJ"] or 0)
        tipo_driver = (
            "Por hora" if "driver" in grupo.lower() and horas > 0
            else ("Por pedido" if "driver" in grupo.lower() and pedidos > 0 else "")
        )
        registros.append((
            grupo, row["FECHA ACTIVACIÓN"].isoformat(), row["TIENDA"], row["TIPO SERVICIO"],
            str(row["NRO. DOC."]) if pd.notna(row["NRO. DOC."]) else "",
            row["NOMBRE COMPLETO"], float(row["__COSTO_TOTAL"]), horas, pedidos, tipo_driver,
            archivo.name, inicio.isoformat(), fin.isoformat(),
            datetime.now().isoformat(timespec="seconds")
        ))
    if not registros:
        raise ValueError("No se encontraron registros con fecha válida dentro del periodo indicado.")
    return registros


def guardar_asistencias(conn, cargas, inicio, fin):
    grupos = [grupo for grupo, _ in cargas]
    with conn:
        for grupo in grupos:
            conn.execute(
                "DELETE FROM asistencias WHERE grupo=? AND periodo_inicio=? AND periodo_fin=?",
                (grupo, inicio.isoformat(), fin.isoformat())
            )
        for _, registros in cargas:
            conn.executemany("""
                INSERT INTO asistencias (
                    grupo, fecha, tienda, tipo_servicio, documento, nombre,
                    monto, horas, cantidad_pedidos, tipo_driver, archivo, periodo_inicio, periodo_fin, fecha_carga
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, registros)


# ============================================================
# VENTAS DE PREFACTURAS DE PICKERS Y DRIVERS PROMART
# ============================================================

def procesar_prefactura_venta(archivo, grupo, inicio, fin):
    """Lee el detalle diario de la prefactura y devuelve ventas por tienda/fecha."""
    bruto = pd.read_excel(archivo, header=None)

    # Ambos formatos tienen sus encabezados en la fila 9 de Excel.
    encabezado = 8 if grupo == "Pickers" else 9
    if len(bruto) <= encabezado:
        raise ValueError(f"El archivo de {grupo} no contiene el detalle esperado.")

    df = bruto.iloc[encabezado + 1:].copy()
    df.columns = bruto.iloc[encabezado].astype(str).str.strip()
    df = df.loc[:, ~df.columns.astype(str).str.startswith("Unnamed")]

    if grupo == "Pickers":
        col_tienda = "Tienda"
        col_fecha = "Fecha"
        col_monto = "Pago Total"
        col_doc = "DNI / CE"
        col_nombre = "Nombre y Apellidos (Touch)"
    else:
        col_tienda = "Tienda"
        col_fecha = "Fecha"
        col_monto = "Costo Total"
        col_doc = "DNI/DOC"
        col_nombre = "Nombre y Apellidos (Touch)"

    requeridas = [col_tienda, col_fecha, col_monto]
    faltantes = [c for c in requeridas if c not in df.columns]
    if faltantes:
        raise ValueError(
            f"En la prefactura de {grupo} faltan columnas: {', '.join(faltantes)}"
        )

    df = df.copy()
    # Normalizar fechas del Excel y del filtro (pueden llegar como date o datetime).
    inicio = pd.to_datetime(inicio, errors="coerce").date()
    fin = pd.to_datetime(fin, errors="coerce").date()
    df["__fecha"] = pd.to_datetime(df[col_fecha], errors="coerce").dt.date
    df["__monto"] = pd.to_numeric(
        df[col_monto].astype(str).str.replace("S/", "", regex=False)
        .str.replace(",", "", regex=False).str.strip(),
        errors="coerce"
    )
    # En la prefactura de Pickers/Shoppers, las horas están en la columna F (índice 5).
    if grupo == "Pickers":
        horas_col = bruto.iloc[encabezado + 1:, 5]
        df["__horas"] = pd.to_numeric(horas_col, errors="coerce").fillna(0)
    else:
        df["__horas"] = 0.0
    df["__tienda"] = df[col_tienda].apply(normalizar_tienda_prefactura)
    df = df[
        df["__fecha"].notna()
        & df["__fecha"].between(inicio, fin)
        & df["__monto"].notna()
        & (df["__monto"] != 0)
        & (df["__tienda"] != "SIN TIENDA")
    ].copy()

    # La prefactura de Drivers está destinada únicamente a las tiendas Promart.
    if grupo == "Drivers Promart":
        df = df[df["__tienda"].str.startswith("PROMART")].copy()
        if df.empty:
            raise ValueError(
                "La prefactura de Drivers no contiene tiendas Promart dentro del periodo."
            )

    registros = []
    for _, row in df.iterrows():
        documento = ""
        nombre = ""
        if col_doc in df.columns and pd.notna(row.get(col_doc)):
            documento = str(row.get(col_doc)).strip()
        if col_nombre in df.columns and pd.notna(row.get(col_nombre)):
            nombre = str(row.get(col_nombre)).strip()
        registros.append((
            grupo,
            row["__fecha"].isoformat(),
            row["__tienda"],
            documento,
            nombre,
            float(row["__monto"]),
            float(row["__horas"]),
            archivo.name,
            inicio.isoformat(),
            fin.isoformat(),
            datetime.now().isoformat(timespec="seconds"),
        ))

    if not registros:
        fechas_validas = int(df["__fecha"].notna().sum())
        montos_validos = int(df["__monto"].notna().sum())
        raise ValueError(
            f"No se encontraron ventas de {grupo} entre "
            f"{inicio.strftime('%d/%m/%Y')} y {fin.strftime('%d/%m/%Y')}. "
            f"Revisión del archivo: {len(df)} filas después de filtros; "
            f"{fechas_validas} fechas válidas y {montos_validos} montos válidos. "
            f"Verifica que el periodo superior coincida con las fechas del detalle."
        )
    return registros


def guardar_ventas_prefacturas(conn, cargas, inicio, fin):
    with conn:
        for grupo, _ in cargas:
            conn.execute(
                "DELETE FROM ventas_prefacturas WHERE grupo=? AND periodo_inicio=? AND periodo_fin=?",
                (grupo, inicio.isoformat(), fin.isoformat())
            )
        for _, registros in cargas:
            conn.executemany("""
                INSERT INTO ventas_prefacturas (
                    grupo, fecha, tienda, documento, nombre, monto, horas, archivo,
                    periodo_inicio, periodo_fin, fecha_carga
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, registros)


# ============================================================
# PROCESAR Y CONSOLIDAR VARIOS EXCEL DE PEDIDOS DRIVERS
# ============================================================

def procesar_pedidos_drivers(archivos):
    """Limpia varios reportes Drivers y los consolida en un solo DataFrame."""
    reportes = []
    hojas_procesadas = []
    errores = []

    for archivo in archivos:
        try:
            contenido = archivo.getvalue()
            libro = pd.ExcelFile(io.BytesIO(contenido))
            hoja = "Datos" if "Datos" in libro.sheet_names else libro.sheet_names[0]
            df = pd.read_excel(io.BytesIO(contenido), sheet_name=hoja)

            requeridas = [
                "job_status", "subsidiary_name", "slot_from_datetime",
                "driver_id", "delivered_end"
            ]
            faltantes = [c for c in requeridas if c not in df.columns]
            if faltantes:
                raise ValueError("Faltan columnas: " + ", ".join(faltantes))

            df = df[
                df["job_status"].astype("string").str.strip().str.upper().eq("FINISHED")
            ].copy()
            df["subsidiary_name"] = (
                df["subsidiary_name"].astype("string")
                .str.replace(r"\s*-\s*[eEjJ]\s*$", "", regex=True)
                .str.strip()
            )
            df["slot_from_datetime"] = pd.to_datetime(
                df["slot_from_datetime"], errors="coerce"
            ).dt.date

            # Reubicar tipo_de_auto inmediatamente después de driver_id.
            if "tipo_de_auto" in df.columns:
                df = df.drop(columns=["tipo_de_auto"])
            df.insert(df.columns.get_loc("driver_id") + 1, "tipo_de_auto", "")

            # delivery_final va inmediatamente después de delivered_end.
            if "delivery_final" in df.columns:
                df = df.drop(columns=["delivery_final"])
            fecha_final = pd.to_datetime(df["delivered_end"], errors="coerce").dt.date
            df.insert(df.columns.get_loc("delivered_end") + 1, "delivery_final", fecha_final)

            reportes.append(df)
            hojas_procesadas.append(f"{archivo.name} ({hoja})")
        except Exception as exc:
            errores.append(f"{archivo.name}: {exc}")

    if errores:
        raise ValueError("No se pudo procesar uno o más archivos:\n" + "\n".join(errores))
    if not reportes:
        raise ValueError("No se encontraron archivos válidos para consolidar.")

    consolidado = pd.concat(reportes, ignore_index=True, sort=False)
    filas_antes = len(consolidado)
    if "job_number" in consolidado.columns:
        consolidado["job_number"] = consolidado["job_number"].astype("string").str.strip()
        consolidado = consolidado.drop_duplicates(
            subset=["job_number"], keep="last", ignore_index=True
        )
    duplicados_eliminados = filas_antes - len(consolidado)
    return consolidado, hojas_procesadas, duplicados_eliminados


def exportar_pedidos_drivers(consolidado):
    salida = io.BytesIO()
    with pd.ExcelWriter(salida, engine="openpyxl", date_format="DD/MM/YYYY") as writer:
        consolidado.to_excel(writer, index=False, sheet_name="Pedidos Drivers")
        ws = writer.sheets["Pedidos Drivers"]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for col in ws.columns:
            letra = col[0].column_letter
            ancho = min(max(len(str(c.value or "")) for c in col) + 2, 32)
            ws.column_dimensions[letra].width = max(ancho, 12)
        for nombre in ["slot_from_datetime", "delivery_final"]:
            if nombre in consolidado.columns:
                idx = consolidado.columns.get_loc(nombre) + 1
                for fila in range(2, ws.max_row + 1):
                    ws.cell(row=fila, column=idx).number_format = "DD/MM/YYYY"
    salida.seek(0)
    return salida.getvalue()


# ============================================================
# INICIO DEL DASHBOARD
# ============================================================

conn = conectar_db()

# Reinicio total de información del Dashboard Operativo Ágora.
# Conserva la estructura de la base de datos, el código, el logo y los feriados configurados.
with st.sidebar.expander("🧹 Reiniciar dashboard", expanded=False):
    st.warning(
        "Esta acción eliminará todos los pedidos, prefacturas, asistencias "
        "semanales y el historial de cargas. No se puede deshacer."
    )
    confirmar_reinicio = st.checkbox(
        "Confirmo que quiero borrar todos los datos",
        key="agora_confirmar_reinicio_total"
    )
    if st.button(
        "Borrar todos los datos",
        type="primary",
        disabled=not confirmar_reinicio,
        key="agora_btn_reinicio_total"
    ):
        with conn:
            conn.execute("TRUNCATE TABLE pedidos, cargas, asistencias, ventas_prefacturas RESTART IDENTITY")
        # Limpiar estado de carga pendiente para que se pueda empezar desde cero.
        for _key in [
            "excel_semanal",
            "excel_pedidos_drivers_multiple",
            "asist_drivers_pedido",
            "asist_drivers_hora",
            "asist_shoppers",
            "asist_operarios",
            "prefactura_venta_pickers",
            "prefactura_venta_drivers_promart",
        ]:
            st.session_state.pop(_key, None)
        st.session_state["agora_confirmar_reinicio_total"] = False
        st.success(
            "Dashboard reiniciado. Se eliminaron los pedidos, prefacturas, "
            "asistencias y el historial. Ya puedes cargar tus Excel desde cero."
        )
        st.rerun()

logo_col, title_col = st.columns([1, 5], vertical_alignment="center")
with logo_col:
    st.image(base64.b64decode(LOGO_AGORA_BASE64), width=150)
with title_col:
    st.title("Dashboard Operativo")

st.caption(
    "Carga semanal, historial, clasificación de vehículos "
    "y prefacturación según las reglas de CONSOLIDADO DRIVERS."
)

# Fechas globales del periodo: se reutilizan al guardar asistencias y prefacturas.
hoy = date.today()
lunes_actual = hoy - timedelta(days=hoy.weekday())
if st.session_state.pop("_limpiar_archivos_pendiente", False):
    for _key in [
        "excel_semanal",
        "excel_pedidos_drivers_multiple",
        "asist_drivers_pedido",
        "asist_drivers_hora",
        "asist_shoppers",
        "asist_operarios",
        "prefactura_venta_pickers",
        "prefactura_venta_drivers_promart",
        "archivo_gastos_extras",
    ]:
        st.session_state.pop(_key, None)

st.markdown("### Periodo de trabajo")
st.caption(
    "Selecciona aquí el rango exacto que corresponde a la semana que vas a cargar. "
    "Este mismo rango se aplicará a pedidos TD, asistencias, prefacturas y gastos extras."
)
fecha_col_ini, fecha_col_fin = st.columns(2)
with fecha_col_ini:
    periodo_inicio = st.date_input(
        "Fecha inicial de la semana",
        value=st.session_state.get("periodo_inicio_global", lunes_actual),
        key="periodo_inicio_global",
    )
with fecha_col_fin:
    periodo_fin = st.date_input(
        "Fecha final de la semana",
        value=st.session_state.get("periodo_fin_global", periodo_inicio + timedelta(days=6)),
        key="periodo_fin_global",
    )
if periodo_fin < periodo_inicio:
    st.error("La fecha final no puede ser anterior a la fecha inicial.")
else:
    st.info(
        f"Todas las cargas nuevas se limitarán al periodo "
        f"{periodo_inicio.strftime('%d/%m/%Y')} al {periodo_fin.strftime('%d/%m/%Y')}."
    )


# ============================================================
# CARGA DE EXCEL
# ============================================================

with st.expander(
    "➕ Cargar Excel semanal",
    expanded=True
):

    archivos_semanales = st.file_uploader(
        "Selecciona uno o varios Excel semanales de pedidos TD",
        type=["xlsx"],
        accept_multiple_files=True,
        key="excel_semanal",
        help=(
            "Puedes cargar varios reportes semanales a la vez. "
            "Cada archivo debe contener la hoja de pedidos (por ejemplo, Hoja1) "
            "y, de preferencia, BASE CONDUCTORES."
        )
    )

    if archivos_semanales:
        st.caption(
            f"Archivos seleccionados: {len(archivos_semanales)}. "
            "Se consolidarán antes de guardar para evitar que un archivo "
            "sobrescriba las fechas de otro."
        )
        for archivo_semanal in archivos_semanales:
            st.write(f"📄 {archivo_semanal.name}")

        if st.button(
            "Procesar y guardar semanas",
            type="primary",
            key="procesar_guardar_excel_semanal_multiple"
        ):
            try:
                registros_consolidados = []
                total_filas_leidas = 0
                resumen_archivos = []
                nombres_archivos = []

                with st.spinner(
                    "Leyendo, clasificando y consolidando los Excel seleccionados..."
                ):
                    for archivo_semanal in archivos_semanales:
                        registros_archivo, filas_leidas_archivo, hoja_archivo = (
                            procesar_excel(archivo_semanal)
                        )
                        registros_consolidados.extend(registros_archivo)
                        total_filas_leidas += int(filas_leidas_archivo)
                        nombres_archivos.append(archivo_semanal.name)
                        resumen_archivos.append(
                            f"{archivo_semanal.name}: {len(registros_archivo):,} pedidos "
                            f"({filas_leidas_archivo:,} filas revisadas; hoja {hoja_archivo})"
                        )

                    if not registros_consolidados:
                        raise ValueError(
                            "Ninguno de los archivos contiene pedidos válidos para guardar."
                        )

                    # Limitar los pedidos TD al rango de trabajo elegido arriba.
                    # Así una carga con días de otras semanas no los incorpora.
                    total_pedidos_validos = len(registros_consolidados)
                    registros_consolidados = [
                        r for r in registros_consolidados
                        if periodo_inicio.isoformat() <= str(r.get("fecha", "")) <= periodo_fin.isoformat()
                    ]
                    pedidos_fuera_periodo = total_pedidos_validos - len(registros_consolidados)
                    if not registros_consolidados:
                        raise ValueError(
                            "Los archivos no contienen pedidos válidos dentro del rango "
                            f"{periodo_inicio.strftime('%d/%m/%Y')} al {periodo_fin.strftime('%d/%m/%Y')}. "
                            "Cambia el rango o verifica las fechas de los Excel."
                        )

                    nombre_carga = " | ".join(nombres_archivos)
                    cantidad, fechas_guardadas = guardar_importacion(
                        conn,
                        registros_consolidados,
                        nombre_carga
                    )

                st.success(
                    f"Se consolidaron {len(archivos_semanales)} archivo(s) y se guardaron "
                    f"{cantidad:,} pedidos FINISHED únicos dentro del rango seleccionado "
                    f"({periodo_inicio.strftime('%d/%m/%Y')} al {periodo_fin.strftime('%d/%m/%Y')}). "
                    f"Se actualizaron {len(fechas_guardadas)} fecha(s). "
                    "Los pedidos repetidos por job_number se conservaron una sola vez."
                )
                if pedidos_fuera_periodo:
                    st.warning(
                        f"Se excluyeron {pedidos_fuera_periodo:,} pedidos que estaban "
                        "fuera del rango de semana seleccionado."
                    )
                with st.expander("Detalle de archivos procesados", expanded=False):
                    for detalle_archivo in resumen_archivos:
                        st.write(f"• {detalle_archivo}")
                    st.caption(
                        f"Total de filas revisadas entre todos los archivos: "
                        f"{total_filas_leidas:,}."
                    )

                st.session_state["_limpiar_archivos_pendiente"] = True
                st.rerun()

            except Exception as error:
                st.error(
                    f"No pude procesar los Excel seleccionados: {error}"
                )


# ============================================================
# CARGA Y CONSOLIDACIÓN DE PEDIDOS DRIVERS
# ============================================================

with st.expander("🚗 Cargar pedidos Drivers", expanded=False):
    st.caption(
        "Puedes seleccionar varios Excel semanales a la vez. Se conservarán "
        "solo los pedidos FINISHED y se unirán en un único archivo descargable. "
        "Si un job_number aparece repetido, se conservará una sola fila."
    )
    archivos_pedidos_drivers = st.file_uploader(
        "Selecciona uno o varios Excel de pedidos Drivers",
        type=["xlsx"],
        accept_multiple_files=True,
        key="excel_pedidos_drivers_multiple"
    )

    if archivos_pedidos_drivers:
        st.write(f"Archivos seleccionados: **{len(archivos_pedidos_drivers)}**")
        if st.button(
            "Consolidar pedidos Drivers",
            type="primary",
            key="consolidar_pedidos_drivers"
        ):
            try:
                with st.spinner("Procesando y consolidando los Excel de Drivers..."):
                    df_drivers_consolidado, hojas_drivers, duplicados_drivers = (
                        procesar_pedidos_drivers(archivos_pedidos_drivers)
                    )
                    excel_drivers_consolidado = exportar_pedidos_drivers(
                        df_drivers_consolidado
                    )
                st.success(
                    f"Consolidación lista: {len(df_drivers_consolidado):,} pedidos FINISHED "
                    f"de {len(archivos_pedidos_drivers)} archivo(s)."
                )
                if duplicados_drivers:
                    st.info(
                        f"Se eliminaron {duplicados_drivers:,} filas duplicadas "
                        "por job_number."
                    )
                with st.expander("Ver archivos procesados"):
                    for nombre_hoja in hojas_drivers:
                        st.write(f"• {nombre_hoja}")
                st.session_state["_limpiar_archivos_pendiente"] = True
                st.download_button(
                    label="⬇️ Descargar consolidado de pedidos Drivers",
                    data=excel_drivers_consolidado,
                    file_name="Consolidado_pedidos_Drivers.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="descargar_consolidado_pedidos_drivers"
                )
                st.dataframe(
                    df_drivers_consolidado.head(100),
                    use_container_width=True,
                    hide_index=True
                )
            except Exception as error:
                st.error(f"No pude consolidar los pedidos Drivers: {error}")


# ============================================================
# CARGA DE ASISTENCIAS SEMANALES
# ============================================================

with st.expander("👥 Cargar asistencias semanales", expanded=False):
    st.caption(
        "Puedes cargar varios Excel por cada grupo de asistencia. No es obligatorio "
        "tener los cuatro grupos. La información se lee de la hoja Data y se utiliza "
        "TOTAL A PAGAR RXH como costo."
    )
    asistencia_inicio = periodo_inicio
    asistencia_fin = periodo_fin
    st.info(
        f"Periodo seleccionado: {asistencia_inicio.strftime('%d/%m/%Y')} "
        f"al {asistencia_fin.strftime('%d/%m/%Y')}"
    )

    f1 = st.file_uploader(
        "Drivers por pedido (opcional; puedes seleccionar varios)",
        type=["xlsx"], accept_multiple_files=True, key="asist_drivers_pedido"
    )
    f2 = st.file_uploader(
        "Drivers por hora (opcional; puedes seleccionar varios)",
        type=["xlsx"], accept_multiple_files=True, key="asist_drivers_hora"
    )
    f3 = st.file_uploader(
        "Shoppers (opcional; puedes seleccionar varios)",
        type=["xlsx"], accept_multiple_files=True, key="asist_shoppers"
    )
    f4 = st.file_uploader(
        "Operarios líderes, asignadores y EM (opcional; puedes seleccionar varios)",
        type=["xlsx"], accept_multiple_files=True, key="asist_operarios"
    )

    archivos_asistencia = [
        ("Drivers por pedido", f1 or []),
        ("Drivers por hora", f2 or []),
        ("Shoppers", f3 or []),
        ("Operarios líderes", f4 or []),
    ]
    cantidad_archivos_asistencia = sum(len(archivos) for _, archivos in archivos_asistencia)

    if cantidad_archivos_asistencia:
        st.caption(f"Archivos de asistencia seleccionados: {cantidad_archivos_asistencia}")
        for grupo, archivos_grupo in archivos_asistencia:
            for archivo_asistencia in archivos_grupo:
                st.write(f"📄 {grupo}: {archivo_asistencia.name}")

    if st.button(
        "Procesar y guardar asistencias",
        type="primary",
        key="guardar_asistencias"
    ):
        if asistencia_fin < asistencia_inicio:
            st.error("La fecha de fin no puede ser anterior a la fecha de inicio.")
        elif cantidad_archivos_asistencia == 0:
            st.error("Adjunta al menos un Excel de asistencia para poder guardar.")
        else:
            try:
                cargas = []
                detalle_asistencias = []
                with st.spinner("Procesando y consolidando los Excel de asistencias..."):
                    for grupo, archivos_grupo in archivos_asistencia:
                        if archivos_grupo:
                            registros_grupo = []
                            for archivo_asistencia in archivos_grupo:
                                registros_archivo = procesar_asistencia(
                                    archivo_asistencia, grupo,
                                    asistencia_inicio, asistencia_fin
                                )
                                registros_grupo.extend(registros_archivo)
                                detalle_asistencias.append(
                                    f"{grupo}: {archivo_asistencia.name} "
                                    f"({len(registros_archivo):,} registros)"
                                )
                            # Una sola carga por grupo: evita que un archivo del
                            # mismo grupo borre los registros de otro archivo.
                            cargas.append((grupo, registros_grupo))
                    guardar_asistencias(
                        conn, cargas, asistencia_inicio, asistencia_fin
                    )

                st.success(
                    f"Se consolidaron {cantidad_archivos_asistencia} archivo(s) "
                    f"en {len(cargas)} grupo(s) de asistencia. "
                    "Los grupos no seleccionados se conservaron sin cambios."
                )
                with st.expander("Detalle de asistencias procesadas", expanded=False):
                    for detalle in detalle_asistencias:
                        st.write(f"• {detalle}")
                st.session_state["_limpiar_archivos_pendiente"] = True
                st.rerun()
            except Exception as error:
                st.error(f"No pude procesar las asistencias: {error}")


# ============================================================
# CARGA DE PREFACTURAS DE VENTA
# ============================================================

with st.expander("💵 Cargar prefacturas de venta (Pickers y Drivers Promart)", expanded=False):
    st.caption(
        "Puedes cargar varios Excel de Pickers y varios de Drivers Promart. "
        "Cada grupo es opcional e independiente. Pickers se registra por tienda "
        "y fecha; Drivers se incorpora únicamente para las tiendas Promart."
    )
    venta_inicio = periodo_inicio
    venta_fin = periodo_fin
    st.info(
        f"Periodo seleccionado: {venta_inicio.strftime('%d/%m/%Y')} "
        f"al {venta_fin.strftime('%d/%m/%Y')}"
    )

    archivos_pickers = st.file_uploader(
        "Prefacturas de venta de Pickers (opcional; puedes seleccionar varios)",
        type=["xlsx"],
        accept_multiple_files=True,
        key="prefactura_venta_pickers"
    )
    archivos_drivers_promart = st.file_uploader(
        "Prefacturas de venta de Drivers Promart (opcional; puedes seleccionar varios)",
        type=["xlsx"],
        accept_multiple_files=True,
        key="prefactura_venta_drivers_promart"
    )

    cantidad_prefacturas = len(archivos_pickers or []) + len(archivos_drivers_promart or [])
    if cantidad_prefacturas:
        st.caption(f"Prefacturas seleccionadas: {cantidad_prefacturas}")
        for archivo_venta in (archivos_pickers or []):
            st.write(f"📄 Pickers: {archivo_venta.name}")
        for archivo_venta in (archivos_drivers_promart or []):
            st.write(f"📄 Drivers Promart: {archivo_venta.name}")

    if st.button(
        "Procesar y guardar prefacturas de venta",
        type="primary",
        key="guardar_ventas_prefacturas"
    ):
        if venta_fin < venta_inicio:
            st.error("La fecha final no puede ser anterior a la inicial.")
        elif cantidad_prefacturas == 0:
            st.error("Adjunta al menos una prefactura de Pickers o Drivers Promart.")
        else:
            try:
                cargas_venta = []
                detalle_prefacturas = []
                with st.spinner("Leyendo y consolidando las prefacturas seleccionadas..."):
                    for grupo, archivos_grupo in [
                        ("Pickers", archivos_pickers or []),
                        ("Drivers Promart", archivos_drivers_promart or []),
                    ]:
                        if archivos_grupo:
                            registros_grupo = []
                            for archivo_venta in archivos_grupo:
                                registros_archivo = procesar_prefactura_venta(
                                    archivo_venta, grupo, venta_inicio, venta_fin
                                )
                                registros_grupo.extend(registros_archivo)
                                detalle_prefacturas.append(
                                    f"{grupo}: {archivo_venta.name} "
                                    f"({len(registros_archivo):,} registros)"
                                )
                            # Guardar una sola entrada por grupo para que la
                            # limpieza previa del periodo no borre otros archivos.
                            cargas_venta.append((grupo, registros_grupo))

                    guardar_ventas_prefacturas(
                        conn, cargas_venta, venta_inicio, venta_fin
                    )

                st.success(
                    f"Se consolidaron {cantidad_prefacturas} prefactura(s) "
                    f"en {len(cargas_venta)} grupo(s). "
                    "Los grupos que no cargaste se conservaron sin cambios."
                )
                with st.expander("Detalle de prefacturas procesadas", expanded=False):
                    for detalle in detalle_prefacturas:
                        st.write(f"• {detalle}")
                st.session_state["_limpiar_archivos_pendiente"] = True
                st.rerun()
            except Exception as error:
                st.error(f"No pude procesar las prefacturas: {error}")


# ============================================================
# CARGA DE GASTOS EXTRAS
# Formato aceptado: columna A = concepto/item; columna B = monto.
# Se registra como gasto general del periodo, sin asignarlo a una tienda.
# ============================================================

with st.expander("➕ Cargar gastos extras", expanded=False):
    st.caption(
        "Sube el Excel de gastos extras. Se toma siempre la columna B como monto "
        "y la columna A como concepto. El gasto se registra como costo general "
        "del periodo, sin asignarlo a una tienda."
    )
    st.download_button(
        "Descargar plantilla de gastos extras",
        data=pd.DataFrame([{"Item": "Gasto adicional", "Monto": 0.00}]).to_csv(index=False).encode("utf-8-sig"),
        file_name="Plantilla_gastos_extras.csv", mime="text/csv",
    )
    archivo_extras = st.file_uploader(
        "Archivo de gastos extras (Excel o CSV)",
        type=["xlsx", "xlsm", "csv"], key="archivo_gastos_extras"
    )
    if st.button("Procesar y guardar gastos extras", type="primary", key="guardar_gastos_extras"):
        if archivo_extras is None:
            st.error("Primero selecciona un archivo de gastos extras.")
        else:
            try:
                archivo_extras.seek(0)
                if archivo_extras.name.lower().endswith(".csv"):
                    df_extra = pd.read_csv(archivo_extras)
                else:
                    df_extra = pd.read_excel(archivo_extras, engine="openpyxl")

                if df_extra.shape[1] < 2:
                    raise ValueError("El archivo debe tener al menos dos columnas: Item en A y Monto en B.")

                df_extra = df_extra.copy()
                # El monto se toma explícitamente de la segunda columna (B),
                # independientemente del nombre del encabezado.
                col_item = df_extra.columns[0]
                col_monto = df_extra.columns[1]
                df_extra["concepto_limpio"] = df_extra[col_item].fillna("").astype(str).str.strip()

                monto_original = df_extra[col_monto]
                if pd.api.types.is_numeric_dtype(monto_original):
                    df_extra["monto_limpio"] = pd.to_numeric(monto_original, errors="coerce")
                else:
                    monto_txt = monto_original.astype(str).str.strip()
                    monto_txt = monto_txt.str.replace("S/", "", regex=False).str.replace("S/.", "", regex=False)
                    monto_txt = monto_txt.str.replace(" ", "", regex=False)
                    # Admite formatos 1,234.56 y 1.234,56.
                    def _convertir_monto_extra(valor):
                        if valor is None or str(valor).strip().lower() in ("", "nan", "none"):
                            return None
                        valor = str(valor).replace("S/", "").replace("S/.", "").replace(" ", "")
                        if "," in valor and "." in valor:
                            if valor.rfind(",") > valor.rfind("."):
                                valor = valor.replace(".", "").replace(",", ".")
                            else:
                                valor = valor.replace(",", "")
                        elif "," in valor:
                            valor = valor.replace(",", ".")
                        return pd.to_numeric(valor, errors="coerce")
                    df_extra["monto_limpio"] = monto_txt.apply(_convertir_monto_extra)

                # Una fila por item, con fecha del periodo y sin tienda asignada.
                df_extra = df_extra[
                    df_extra["monto_limpio"].notna()
                    & (df_extra["monto_limpio"] != 0)
                ].copy()
                if df_extra.empty:
                    raise ValueError("No encontré importes válidos en la columna B.")

                df_extra["fecha_limpia"] = periodo_inicio
                df_extra["tienda_limpia"] = "SIN TIENDA"
                df_extra["concepto_limpio"] = df_extra["concepto_limpio"].replace("", "Gasto extra")
                f_carga = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

                # Reemplaza la carga de gastos extras del periodo, sin tocar
                # asistencias, ventas, pedidos ni otras tablas.
                with conn:
                    conn.execute(
                        "DELETE FROM gastos_extras WHERE periodo_inicio = ? AND periodo_fin = ?",
                        (str(periodo_inicio), str(periodo_fin))
                    )
                    conn.executemany(
                        """INSERT INTO gastos_extras
                        (fecha, tienda, concepto, monto, archivo, periodo_inicio, periodo_fin, fecha_carga)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                        [
                            (str(r.fecha_limpia), r.tienda_limpia, r.concepto_limpio,
                             float(r.monto_limpio), archivo_extras.name,
                             str(periodo_inicio), str(periodo_fin), f_carga)
                            for r in df_extra.itertuples(index=False)
                        ]
                    )
                st.success(
                    f"Se guardaron {len(df_extra):,} gastos extras por "
                    f"S/ {df_extra['monto_limpio'].sum():,.2f}. "
                    "Los importes se tomaron de la columna B."
                )
                st.session_state["_limpiar_archivos_pendiente"] = True
                st.rerun()
            except Exception as error:
                st.error(f"No pude procesar los gastos extras: {error}")


# ============================================================
# CARGAR HISTORIAL
# ============================================================

historial = leer_historial(conn)

# Los filtros deben mostrarse siempre, incluso si todavía no se han cargado
# pedidos. En ese caso se usa una estructura vacía y fechas de referencia
# para que el usuario pueda elegir semana/mes/acumulado y cargar prefacturas.
if historial.empty:
    st.info(
        "Aún no hay pedidos guardados. Puedes configurar los filtros y cargar "
        "prefacturas o asistencias; los indicadores de pedidos aparecerán "
        "cuando registres información."
    )
    historial = pd.DataFrame(columns=[
        "id", "job_number", "fecha", "tienda", "categoria",
        "Fecha", "Tienda", "Categoría"
    ])


# ============================================================
# FILTROS
# ============================================================

st.sidebar.header("Filtros de consulta")

fechas_disponibles = sorted(historial["Fecha"].dropna().unique())
historial["_inicio_semana"] = pd.to_datetime(historial["Fecha"], errors="coerce").dt.to_period("W-SUN").apply(
    lambda p: p.start_time.date() if pd.notna(p) else None
)
semanas = sorted(s for s in historial["_inicio_semana"].dropna().unique())

# Incorporar meses con prefactura mensual aunque no existan pedidos.
meses_costos_guardados = pd.read_sql_query(
    "SELECT DISTINCT mes FROM costos_prefactura_driver_mensual", DB_ENGINE
)
meses_prefactura = (
    meses_costos_guardados["mes"].dropna().astype(str).tolist()
    if not meses_costos_guardados.empty else []
)
meses_con_pedidos = [pd.Timestamp(f).strftime("%Y-%m") for f in fechas_disponibles]
# Ofrecer meses recientes aunque todavía no tengan pedidos ni prefacturas.
# Esto permite cargar, por ejemplo, la prefactura de noviembre aunque el
# dashboard se abra inicialmente en diciembre.
hoy_mes = date.today().replace(day=1)
meses_referencia = []
for desplazamiento in range(0, 25):
    anio_ref = hoy_mes.year
    mes_ref = hoy_mes.month - desplazamiento
    while mes_ref <= 0:
        mes_ref += 12
        anio_ref -= 1
    meses_referencia.append(f"{anio_ref:04d}-{mes_ref:02d}")
meses_disponibles = sorted(set(meses_con_pedidos + meses_prefactura + meses_referencia))
if not semanas:
    hoy = date.today()
    inicio_semana_referencia = hoy - timedelta(days=hoy.weekday())
    semanas = [inicio_semana_referencia]
if not meses_disponibles:
    meses_disponibles = [date.today().strftime("%Y-%m")]

def etiqueta_semana(inicio):
    fin = inicio + timedelta(days=6)
    numero = pd.Timestamp(inicio).isocalendar().week
    return f"Semana {numero} · {inicio.strftime('%d/%m/%Y')} al {fin.strftime('%d/%m/%Y')}"

mapa_semanas = {etiqueta_semana(s): s for s in semanas}
etiquetas = list(mapa_semanas.keys())

vista = st.sidebar.radio(
    "¿Cómo deseas consultar?",
    ["Por semana", "Por mes", "Acumulado de semanas"],
    index=0,
    key="td_vista_consulta"
)

if vista == "Por semana":
    # La consulta semanal utiliza exactamente el mismo rango global que
    # gobierna las cargas nuevas, para que guardar y consultar no se desalineen.
    inicio = periodo_inicio
    fin = periodo_fin
    inicios = [inicio]
    fechas_seleccionadas = [f for f in fechas_disponibles if inicio <= f <= fin]
    titulo_periodo = (
        f"Semana personalizada · {inicio.strftime('%d/%m/%Y')} "
        f"al {fin.strftime('%d/%m/%Y')}"
    )

elif vista == "Por mes":
    meses = meses_disponibles
    mes_elegido = st.sidebar.selectbox(
        "Selecciona el mes", meses,
        format_func=lambda x: pd.Timestamp(x + "-01").strftime("%B %Y"),
        index=len(meses) - 1,
        key="td_mes_consulta"
    )
    anio, numero_mes = map(int, mes_elegido.split("-"))
    inicio_mes = date(anio, numero_mes, 1)
    fin_mes = (inicio_mes + timedelta(days=32)).replace(day=1) - timedelta(days=1)
    # La vista mensual comprende el mes completo. No se muestra el selector
    # de semanas porque los archivos se controlan desde "Organizar archivos".
    inicios = []
    fechas_seleccionadas = [
        inicio_mes + timedelta(days=i)
        for i in range((fin_mes - inicio_mes).days + 1)
    ]
    titulo_periodo = pd.Timestamp(mes_elegido + "-01").strftime("%B %Y")

else:
    semanas_elegidas = st.sidebar.multiselect(
        "Selecciona una o varias semanas",
        etiquetas,
        default=[etiquetas[-1]] if etiquetas else [],
        key="td_semanas_acumulado"
    )
    inicios = [mapa_semanas[e] for e in semanas_elegidas]
    fechas_seleccionadas = [
        f for f in fechas_disponibles
        if any(s <= f <= s + timedelta(days=6) for s in inicios)
    ]
    titulo_periodo = ", ".join(semanas_elegidas) if semanas_elegidas else "Sin semanas seleccionadas"

# Filtro de archivos cargados: permite incluir/excluir cargas individuales
# dentro del periodo consultado.
archivos_registrados = []
for tabla_archivo in ["asistencias", "ventas_prefacturas", "gastos_extras", "costos_prefactura_driver_mensual"]:
    try:
        _df_archivos = pd.read_sql_query(f"SELECT DISTINCT archivo FROM {tabla_archivo} WHERE COALESCE(archivo, '') <> ''", DB_ENGINE)
        archivos_registrados.extend(_df_archivos["archivo"].dropna().astype(str).tolist())
    except Exception:
        pass
try:
    _df_archivos_pedidos = pd.read_sql_query("SELECT DISTINCT archivo FROM cargas WHERE COALESCE(archivo, '') <> ''", DB_ENGINE)
    archivos_registrados.extend(_df_archivos_pedidos["archivo"].dropna().astype(str).tolist())
except Exception:
    pass
archivos_disponibles = sorted(set(archivos_registrados))
# Las asignaciones se guardan en SQLite para que el mes elegido determine
# automáticamente qué Excel se incluyen en el análisis.
try:
    asignaciones_mes = pd.read_sql_query(
        "SELECT archivo, mes FROM archivo_mes_asignado", DB_ENGINE
    )
except Exception:
    asignaciones_mes = pd.DataFrame(columns=["archivo", "mes"])
mapa_archivo_mes = (
    dict(zip(asignaciones_mes["archivo"].astype(str), asignaciones_mes["mes"].astype(str)))
    if not asignaciones_mes.empty else {}
)
if vista == "Por mes":
    archivos_del_mes = [a for a in archivos_disponibles if mapa_archivo_mes.get(a) == mes_elegido]
    # Al cambiar de mes, el multiselect se reinicia con los archivos asignados
    # a ese mes, sin arrastrar la selección del mes anterior.
    _clave_mes_archivos = f"td_archivos_mes_{mes_elegido}"
    if st.session_state.get("_td_mes_archivos_anterior") != mes_elegido:
        st.session_state[_clave_mes_archivos] = archivos_del_mes
        st.session_state["_td_mes_archivos_anterior"] = mes_elegido
    archivos_seleccionados = st.sidebar.multiselect(
        "Archivos incluidos en el análisis",
        options=archivos_del_mes,
        default=archivos_del_mes,
        help="Solo aparecen los archivos que asignaste a este mes en la pestaña Organizar archivos.",
        key=_clave_mes_archivos
    )
else:
    archivos_seleccionados = st.sidebar.multiselect(
        "Archivos incluidos en el análisis",
        options=archivos_disponibles,
        default=archivos_disponibles,
        help="Desmarca los archivos que quieras excluir temporalmente de los cálculos.",
        key="td_archivos_incluidos"
    )
archivos_todos = set(archivos_seleccionados)

# Las fechas de consulta se construyen desde el periodo elegido, no solo desde
# los días que ya tienen pedidos. Así se muestran prefacturas y asistencias
# incluso cuando todavía no se han cargado pedidos.
if vista == "Por mes":
    _yy, _mm = map(int, mes_elegido.split("-"))
    _ini_periodo = date(_yy, _mm, 1)
    _fin_periodo = (_ini_periodo + timedelta(days=32)).replace(day=1) - timedelta(days=1)
    fechas_seleccionadas = [_ini_periodo + timedelta(days=i) for i in range((_fin_periodo - _ini_periodo).days + 1)]
elif vista == "Por semana":
    # Respetar exactamente el rango personalizado elegido al inicio.
    fechas_seleccionadas = [
        inicio + timedelta(days=i)
        for i in range((fin - inicio).days + 1)
    ]
else:
    _rangos = [(x, x + timedelta(days=6)) for x in inicios]
    fechas_seleccionadas = [d for a,b in _rangos for d in (a + timedelta(days=i) for i in range((b-a).days+1))]

# Esta prefactura especial solo se habilita en la vista mensual.
if vista == "Por mes":
    with st.expander("📥 Cargar prefactura mensual de Drivers", expanded=False):
        st.caption(
            "Archivo mensual: hoja 'CONSOLIDADO DRIVERS'. Se toma la tienda de la columna A "
            "y el costo correspondiente de la columna AF. Si vuelves a cargar el archivo "
            "del mismo mes, se reemplazarán los importes anteriores de ese mes."
        )
        with st.form("form_prefactura_driver_mensual", clear_on_submit=False):
            archivo_costos_driver_mes = st.file_uploader(
                f"Prefactura mensual de Drivers · {mes_elegido}",
                type=["xlsx", "xlsm"],
                accept_multiple_files=False,
                key="prefactura_driver_mensual_upload"
            )
            guardar_prefactura_mensual = st.form_submit_button(
                "Procesar y guardar prefactura mensual de Drivers",
                type="primary",
                use_container_width=False
            )

        if guardar_prefactura_mensual:
            if archivo_costos_driver_mes is None:
                st.error("Primero selecciona el archivo Excel de la prefactura mensual.")
            else:
                try:
                    # Leer por posición física de columnas (A y AF), sin depender
                    # de los nombres de encabezado del Excel.
                    archivo_costos_driver_mes.seek(0)
                    df_mensual = pd.read_excel(
                        archivo_costos_driver_mes,
                        sheet_name="CONSOLIDADO DRIVERS",
                        header=0,
                        usecols=[0, 31],
                        engine="openpyxl"
                    )
                    if df_mensual.shape[1] != 2:
                        raise ValueError(
                            "La hoja 'CONSOLIDADO DRIVERS' no contiene las columnas A y AF."
                        )
                    df_mensual.columns = ["tienda_original", "monto"]
                    df_mensual["tienda"] = df_mensual["tienda_original"].apply(
                        lambda x: normalizar_tienda_prefactura(x) if pd.notna(x) else ""
                    )
                    # Admite números, texto con S/, separadores de miles y decimales.
                    monto_texto = df_mensual["monto"].astype(str).str.strip()
                    monto_texto = monto_texto.str.replace("S/", "", regex=False).str.replace(" ", "", regex=False)
                    monto_texto = monto_texto.str.replace(",", "", regex=False)
                    df_mensual["monto"] = pd.to_numeric(monto_texto, errors="coerce")
                    df_mensual = df_mensual[
                        df_mensual["tienda"].ne("")
                        & df_mensual["tienda"].ne("SIN TIENDA")
                        & df_mensual["monto"].notna()
                    ].copy()
                    if df_mensual.empty:
                        raise ValueError(
                            "No encontré filas válidas. Verifica que las tiendas estén en A "
                            "y los costos numéricos en AF de 'CONSOLIDADO DRIVERS'."
                        )
                    df_mensual = df_mensual.groupby("tienda", as_index=False)["monto"].sum()
                    fecha_carga_mensual = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    with conn:
                        conn.execute(
                            "DELETE FROM costos_prefactura_driver_mensual WHERE mes = ?",
                            (mes_elegido,)
                        )
                        conn.executemany(
                            "INSERT INTO costos_prefactura_driver_mensual "
                            "(mes, tienda, monto, archivo, fecha_carga) VALUES (?, ?, ?, ?, ?)",
                            [
                                (mes_elegido, r.tienda, float(r.monto), archivo_costos_driver_mes.name, fecha_carga_mensual)
                                for r in df_mensual.itertuples(index=False)
                            ]
                        )
                    st.success(
                        f"Prefactura mensual guardada para {mes_elegido}: "
                        f"{len(df_mensual)} tiendas y S/ {df_mensual['monto'].sum():,.2f}."
                    )
                    st.dataframe(
                        df_mensual.rename(columns={"tienda": "Tienda", "monto": "Costo Drivers (S/)"})
                        .style.format({"Costo Drivers (S/)": "S/ {:,.2f}"}),
                        use_container_width=True,
                        hide_index=True
                    )
                except Exception as error:
                    st.error(f"No pude procesar la prefactura mensual: {error}")

if not fechas_seleccionadas:
    st.warning(
        "No hay pedidos guardados para las semanas seleccionadas. "
        "Los filtros permanecen disponibles; carga los archivos que correspondan."
    )


# ============================================================
# FILTRO DE TIENDAS
# ============================================================

tiendas_pedidos = set(historial["Tienda"].dropna().unique())
ventas_guardadas_tiendas = pd.read_sql_query(
    "SELECT DISTINCT tienda FROM ventas_prefacturas", DB_ENGINE
)
tiendas_ventas = set(ventas_guardadas_tiendas["tienda"].dropna().unique()) if not ventas_guardadas_tiendas.empty else set()
# Incluir también las tiendas que aparecen únicamente en asistencias.
# Antes se excluían del multiselect y sus costos quedaban fuera del total.
asistencias_guardadas_tiendas = pd.read_sql_query(
    "SELECT DISTINCT tienda FROM asistencias", DB_ENGINE
)
tiendas_asistencias = set(asistencias_guardadas_tiendas["tienda"].dropna().unique()) if not asistencias_guardadas_tiendas.empty else set()
costos_mensuales_tiendas = pd.read_sql_query(
    "SELECT DISTINCT tienda FROM costos_prefactura_driver_mensual", DB_ENGINE
)
tiendas_costos_mensuales = set(costos_mensuales_tiendas["tienda"].dropna().unique()) if not costos_mensuales_tiendas.empty else set()
tiendas_extras_guardadas = pd.read_sql_query("SELECT DISTINCT tienda FROM gastos_extras", DB_ENGINE)
tiendas_extras = set(tiendas_extras_guardadas["tienda"].dropna().unique()) if not tiendas_extras_guardadas.empty else set()
tiendas_disponibles = sorted(tiendas_pedidos | tiendas_ventas | tiendas_asistencias | tiendas_costos_mensuales | tiendas_extras)


def distribuir_costo_lideres(total, tiendas):
    """
    Distribuye el costo total de Operarios líderes:
    - 20% para San Isidro.
    - 15% para Miraflores.
    - El 65% restante, en partes iguales entre todas las demás tiendas.
    La distribución se calcula sobre el universo completo de tiendas, antes
    de aplicar los filtros visuales.
    """
    total_num = pd.to_numeric(
        pd.Series([total]), errors="coerce"
    ).fillna(0.0).iloc[0]
    total_num = float(total_num)

    # Normaliza y elimina duplicados para evitar que una tienda reciba
    # una asignación distinta por variantes de escritura.
    tiendas_base = set()
    for tienda in tiendas:
        if tienda is None or not str(tienda).strip():
            continue
        tienda_norm = normalizar_tienda(tienda)
        if tienda_norm and tienda_norm.upper() not in {
            "SIN TIENDA", "OTRAS TIENDAS (SIN REGISTRO)", "NONE", "NAN"
        }:
            tiendas_base.add(tienda_norm)

    san_isidro = normalizar_tienda("SAN ISIDRO")
    miraflores = normalizar_tienda("MIRAFLORES")
    otras = sorted(
        t for t in tiendas_base
        if t not in {san_isidro, miraflores}
    )

    asignaciones = [
        {"tienda": san_isidro, "monto": total_num * 0.20},
        {"tienda": miraflores, "monto": total_num * 0.15},
    ]

    if otras:
        monto_por_otra = total_num * 0.65 / len(otras)
        asignaciones.extend(
            {"tienda": tienda, "monto": monto_por_otra}
            for tienda in otras
        )
    else:
        # No se pierde el 65% si todavía no hay otras tiendas registradas.
        asignaciones.append({
            "tienda": "OTRAS TIENDAS (SIN REGISTRO)",
            "monto": total_num * 0.65
        })

    resultado = pd.DataFrame(asignaciones, columns=["tienda", "monto"])
    resultado["monto"] = resultado["monto"].astype(float)
    return resultado

tiendas_seleccionadas = st.sidebar.multiselect(
    "Tiendas",
    tiendas_disponibles,
    default=tiendas_disponibles
)


# ============================================================
# FERIADOS
# ============================================================

feriados_guardados = {
    date.fromisoformat(r[0])
    for r in conn.execute(
        "SELECT fecha FROM feriados"
    ).fetchall()
}

fechas_para_feriado = sorted(
    set(fechas_disponibles)
)

feriados_seleccionados = st.sidebar.multiselect(
    "Fechas que son feriado",
    fechas_para_feriado,
    default=[
        f for f in feriados_guardados
        if f in fechas_para_feriado
    ],
    format_func=lambda f: f.strftime("%d/%m/%Y"),
    help=(
        "Los domingos se reconocen automáticamente. "
        "Marca aquí los feriados que correspondan."
    )
)

with conn:

    conn.execute(
        "DELETE FROM feriados"
    )

    conn.executemany(
        "INSERT INTO feriados(fecha) VALUES (?)",
        [
            (f.isoformat(),)
            for f in feriados_seleccionados
        ]
    )


# ============================================================
# BASE FILTRADA Y RESUMEN
# ============================================================

base = historial[
    historial["Fecha"].isin(fechas_seleccionadas)
    & historial["Tienda"].isin(tiendas_seleccionadas)
].copy()
if archivos_disponibles:
    # Filtrado defensivo: algunas bases/versiones antiguas pueden devolver
    # columnas distintas en la tabla cargas. Nunca se indexa una columna
    # sin comprobar primero que exista realmente.
    _cargas_sel = pd.read_sql_query("SELECT * FROM cargas", DB_ENGINE)
    _cargas_sel.columns = [str(c).strip().lower() for c in _cargas_sel.columns]
    _fechas_carga_ok = []

    if archivos_todos and not _cargas_sel.empty:
        if "archivo" in _cargas_sel.columns and "fecha_carga" in _cargas_sel.columns:
            _archivos_col = _cargas_sel.get("archivo", pd.Series(index=_cargas_sel.index, dtype="object"))
            _fechas_col = _cargas_sel.get("fecha_carga", pd.Series(index=_cargas_sel.index, dtype="object"))
            _coinciden = []
            for _archivo_val, _fecha_val in zip(_archivos_col.tolist(), _fechas_col.tolist()):
                _partes = [parte.strip() for parte in str(_archivo_val or "").split(" | ")]
                _coinciden.append(
                    pd.notna(_fecha_val)
                    and any(nombre in _partes for nombre in archivos_todos)
                )
            if len(_coinciden) == len(_cargas_sel):
                _fechas_carga_ok = _fechas_col.loc[_coinciden].dropna().astype(str).tolist()

    if not archivos_todos:
        base = base.iloc[0:0]
    elif _fechas_carga_ok and "fecha_carga" in base.columns:
        base = base[base["fecha_carga"].astype(str).isin(_fechas_carga_ok)]
    # Si el esquema heredado no permite relacionar archivos y fechas,
    # se mantiene la base sin aplicar un filtro incorrecto ni provocar KeyError.

if base.empty:

    st.warning(
        "No hay pedidos para los filtros seleccionados."
    )



resumen = calcular_prefactura(
    base,
    set(feriados_seleccionados)
)

asistencias = pd.read_sql_query("SELECT * FROM asistencias", DB_ENGINE)
if not asistencias.empty:
    asistencias["Fecha"] = pd.to_datetime(asistencias["fecha"], errors="coerce").dt.date
    asistencias = asistencias[
        asistencias["Fecha"].isin(fechas_seleccionadas)
        & asistencias["archivo"].astype(str).isin(archivos_todos)
        & (
            asistencias["tienda"].isin(tiendas_seleccionadas)
            | asistencias["tienda"].eq("SIN TIENDA")
            # Las asistencias de líderes se distribuyen entre tiendas y no
            # deben filtrarse usando la tienda declarada en el Excel.
            | asistencias["grupo"].astype(str).str.contains("operario", case=False, na=False)
        )
    ].copy()

# Gastos extras filtrados por las mismas fechas y tiendas de la consulta.
gastos_extras = pd.read_sql_query("SELECT * FROM gastos_extras", DB_ENGINE)
if not gastos_extras.empty:
    gastos_extras["Fecha"] = pd.to_datetime(gastos_extras["fecha"], errors="coerce").dt.date
    gastos_extras = gastos_extras[
        gastos_extras["Fecha"].isin(fechas_seleccionadas)
        & gastos_extras["archivo"].astype(str).isin(archivos_todos)
        & (
            gastos_extras["tienda"].isin(tiendas_seleccionadas)
            | gastos_extras["tienda"].eq("SIN TIENDA")
        )
    ].copy()
else:
    gastos_extras = pd.DataFrame(columns=["Fecha", "tienda", "concepto", "monto"])

# Los gastos extras son costos generales del periodo y deben formar parte
# del costo total utilizado para calcular la utilidad y el margen global.
if not gastos_extras.empty:
    gastos_extras["monto"] = pd.to_numeric(gastos_extras["monto"], errors="coerce").fillna(0.0)
costo_extras_total = float(gastos_extras["monto"].sum()) if not gastos_extras.empty else 0.0

if not asistencias.empty:
    resumen_asistencia = asistencias.groupby("grupo", as_index=False).agg(
        Trabajadores=("documento", "nunique"), Costo=("monto", "sum")
    )
    total_personal = int(asistencias["documento"].nunique())
    costo_personal = float(asistencias["monto"].sum())
else:
    resumen_asistencia = pd.DataFrame(columns=["grupo", "Trabajadores", "Costo"])
    total_personal = 0
    costo_personal = 0.0

# Ventas: prefacturación TD calculada con los pedidos + prefacturas de Pickers
# y Drivers Promart. Las prefacturas se filtran por las fechas reales del detalle.
ventas = pd.read_sql_query("SELECT * FROM ventas_prefacturas", DB_ENGINE)
if not ventas.empty:
    ventas["Fecha"] = pd.to_datetime(ventas["fecha"], errors="coerce").dt.date
    ventas = ventas[
        ventas["Fecha"].isin(fechas_seleccionadas)
        & ventas["archivo"].astype(str).isin(archivos_todos)
        & ventas["tienda"].isin(tiendas_seleccionadas)
    ].copy()
    resumen_ventas_prefacturas = ventas.groupby(
        ["tienda", "grupo"], as_index=False
    ).agg(Venta=("monto", "sum"))
    ventas_prefacturas_tienda = ventas.groupby("tienda", as_index=False).agg(
        Venta_prefacturas=("monto", "sum")
    )
else:
    resumen_ventas_prefacturas = pd.DataFrame(
        columns=["tienda", "grupo", "Venta"]
    )
    ventas_prefacturas_tienda = pd.DataFrame(
        columns=["tienda", "Venta_prefacturas"]
    )

# En la vista mensual, incorporar también la prefactura mensual de Drivers
# (hoja CONSOLIDADO DRIVERS, columnas A y AF) a la pestaña Ventas,
# agrupada por tienda. La misma carga ya alimenta los costos de Delivery.
ventas_driver_mensual_tienda = pd.DataFrame(columns=["tienda", "Venta_driver_mensual"])
venta_driver_mensual_total = 0.0
if vista == "Por mes":
    _venta_driver_mensual = pd.read_sql_query(
        text("SELECT tienda, monto, archivo FROM costos_prefactura_driver_mensual WHERE mes = :mes"),
        DB_ENGINE, params={"mes": mes_elegido}
    )
    if not _venta_driver_mensual.empty:
        _venta_driver_mensual = _venta_driver_mensual[
            _venta_driver_mensual["archivo"].astype(str).isin(archivos_todos)
        ].copy()
        _venta_driver_mensual["monto"] = pd.to_numeric(
            _venta_driver_mensual["monto"], errors="coerce"
        ).fillna(0.0)
        _venta_driver_mensual = _venta_driver_mensual[
            _venta_driver_mensual["tienda"].isin(tiendas_seleccionadas)
        ].copy()
        ventas_driver_mensual_tienda = _venta_driver_mensual.groupby(
            "tienda", as_index=False
        ).agg(Venta_driver_mensual=("monto", "sum"))
        venta_driver_mensual_total = float(
            ventas_driver_mensual_tienda["Venta_driver_mensual"].sum()
        )

# La venta TD ya se calcula en la prefacturación diaria existente.
ventas_td_tienda = resumen.groupby("Tienda", as_index=False).agg(
    Venta_TD=("Total (S/)", "sum")
).rename(columns={"Tienda": "tienda"})
ventas_td_tienda = ventas_td_tienda[
    ventas_td_tienda["tienda"].isin(tiendas_seleccionadas)
]
if not ventas_driver_mensual_tienda.empty:
    ventas_td_tienda = ventas_td_tienda.merge(
        ventas_driver_mensual_tienda, on="tienda", how="outer"
    ).fillna(0)
    ventas_td_tienda["Venta_TD"] = (
        ventas_td_tienda["Venta_TD"] + ventas_td_tienda["Venta_driver_mensual"]
    )
    ventas_td_tienda = ventas_td_tienda[["tienda", "Venta_TD"]]
ventas_por_tienda = pd.merge(
    ventas_td_tienda, ventas_prefacturas_tienda, on="tienda", how="outer"
).fillna(0)
ventas_por_tienda["Venta_total"] = (
    ventas_por_tienda["Venta_TD"] + ventas_por_tienda["Venta_prefacturas"]
)

resumen_ventas_td = ventas_td_tienda[["tienda", "Venta_TD"]].rename(
    columns={"Venta_TD": "Venta"}
)
resumen_ventas_td["grupo"] = "Drivers TD"
resumen_ventas = pd.concat(
    [resumen_ventas_td[["tienda", "grupo", "Venta"]],
     resumen_ventas_prefacturas[["tienda", "grupo", "Venta"]]],
    ignore_index=True
)

venta_total = float(ventas_por_tienda["Venta_total"].sum()) if not ventas_por_tienda.empty else 0.0
costos_por_tienda = (
    asistencias.groupby("tienda", as_index=False).agg(Costo_total=("monto", "sum"))
    if not asistencias.empty else pd.DataFrame(columns=["tienda", "Costo_total"])
)
rentabilidad = pd.merge(
    ventas_por_tienda[["tienda", "Venta_total"]], costos_por_tienda,
    on="tienda", how="outer"
).fillna(0)
if not rentabilidad.empty:
    rentabilidad["Utilidad"] = rentabilidad["Venta_total"] - rentabilidad["Costo_total"]
    rentabilidad["Margen (%)"] = rentabilidad.apply(
        lambda r: (r["Utilidad"] / r["Venta_total"] * 100)
        if r["Venta_total"] else 0.0, axis=1
    )
costo_total_personal = float(asistencias["monto"].sum()) if not asistencias.empty else 0.0
costo_total_general = costo_total_personal + costo_extras_total
utilidad_total = venta_total - costo_total_general
margen_total = (utilidad_total / venta_total * 100) if venta_total else 0.0


# ============================================================
# INDICADORES Y VISTAS DE VENTAS, COSTOS Y MARGEN
# ============================================================

total_pedidos = len(base)
total_autos = int(base["Categoría"].isin(["AUTO 1", "AUTO 2", "AUTO 3"]).sum())
total_motos = int((base["Categoría"] == "MOTO").sum())
total_g4_total = int(base["Categoría"].isin(["MOTO G4", "MOTO G4 2"]).sum())
total_estimado = float(resumen["Total (S/)"].sum())

# Resumen diario de trabajadores, pedidos y ventas. No se muestran nombres individuales.
base_trab = base.copy()
# La consulta puede no contener pedidos o puede venir de una versión de la
# tabla historial sin la columna conductor. En ese caso no debe detenerse
# el dashboard: se crea una serie vacía para el resumen de trabajadores.
if "conductor" in base_trab.columns:
    columna_conductor = base_trab["conductor"]
elif "Conductor" in base_trab.columns:
    columna_conductor = base_trab["Conductor"]
elif "driver_name" in base_trab.columns:
    columna_conductor = base_trab["driver_name"]
else:
    columna_conductor = pd.Series("", index=base_trab.index, dtype="object")

base_trab["Conductor"] = columna_conductor.fillna("").astype(str).str.strip()
base_trab["Trabajador_id"] = base_trab["Conductor"]
base_trab = base_trab[base_trab["Trabajador_id"] != ""].copy()

def tarifa_driver_individual(fila):
    tarifa = float(TARIFAS.get(fila["Categoría"], 0.0))
    fecha_fila = fila["Fecha"]
    tienda_fila = str(fila.get("Tienda", fila.get("tienda", ""))).strip().upper()
    if fecha_fila.month == 12 and tienda_fila == "SAN ISIDRO" and fila["Categoría"] in ("AUTO 1", "AUTO 2", "AUTO 3"):
        tarifa = 11.0
    if fecha_fila.month in (11, 12):
        tarifa += 1.0
    if fecha_fila.weekday() == 6 or fecha_fila in set(feriados_seleccionados):
        tarifa *= FACTOR_DOMINGO_FERIADO
    return tarifa

# pandas puede devolver un DataFrame (en vez de una Serie) al aplicar
# una función por filas sobre un DataFrame vacío. Evitamos asignar ese
# resultado bidimensional a una sola columna.
if base_trab.empty:
    base_trab["Venta calculada"] = pd.Series(index=base_trab.index, dtype="float64")
else:
    base_trab["Venta calculada"] = base_trab.apply(tarifa_driver_individual, axis=1)

ventas_pickers = ventas[ventas["grupo"].eq("Pickers")].copy() if not ventas.empty else pd.DataFrame()
ventas_driver_promart = ventas[ventas["grupo"].eq("Drivers Promart")].copy() if not ventas.empty else pd.DataFrame()

# Identificador único por documento; si no existe, se utiliza el nombre.
def agregar_id_trabajador(df, documento_col="documento", nombre_col="nombre"):
    df = df.copy()
    documento = df[documento_col].fillna("").astype(str).str.strip() if documento_col in df.columns else pd.Series("", index=df.index)
    nombre = df[nombre_col].fillna("").astype(str).str.strip() if nombre_col in df.columns else pd.Series("", index=df.index)
    df["Trabajador_id"] = documento.where(documento.ne(""), nombre)
    return df[df["Trabajador_id"].ne("")].copy()

base_trab = agregar_id_trabajador(base_trab, "", "Conductor")
if not ventas_driver_promart.empty:
    promart_personal = agregar_id_trabajador(ventas_driver_promart)
else:
    promart_personal = pd.DataFrame(columns=["Fecha", "Trabajador_id", "monto"])
if not ventas_pickers.empty:
    pickers_personal = agregar_id_trabajador(ventas_pickers)
else:
    pickers_personal = pd.DataFrame(columns=["Fecha", "Trabajador_id", "monto"])

# Ventas diarias Drivers = prefactura TD + prefacturas de Drivers Promart.
# Ventas por tienda: TD + Drivers Promart; Pickers como venta de shoppers.
venta_drivers_tienda = ventas_td_tienda.rename(columns={"tienda": "Tienda", "Venta_TD": "Venta Drivers"})
if not ventas_driver_promart.empty:
    promart_tienda = ventas_driver_promart.groupby("tienda", as_index=False).agg(Venta_promart=("monto", "sum"))
    promart_tienda = promart_tienda.rename(columns={"tienda": "Tienda"})
    venta_drivers_tienda = venta_drivers_tienda.merge(promart_tienda, on="Tienda", how="outer").fillna(0)
    venta_drivers_tienda["Venta Drivers"] = venta_drivers_tienda["Venta Drivers"] + venta_drivers_tienda["Venta_promart"]
else:
    venta_drivers_tienda["Venta_promart"] = 0.0
venta_drivers_tienda = venta_drivers_tienda[["Tienda", "Venta Drivers"]]
if not ventas_pickers.empty:
    venta_shoppers_tienda = ventas_pickers.groupby("tienda", as_index=False).agg(Venta_Shoppers=("monto", "sum")).rename(columns={"tienda": "Tienda"})
else:
    venta_shoppers_tienda = pd.DataFrame(columns=["Tienda", "Venta_Shoppers"])

# Resumen operativo por tienda.
ordenes_tienda = base.groupby("Tienda", as_index=False).agg(Pedidos_Drivers=("job_number", "nunique"))
if not asistencias.empty:
    asist_tienda = asistencias[~asistencias["grupo"].astype(str).str.contains("picker|shopper", case=False, na=False)].copy()
    asist_tienda["Trabajador_id"] = asist_tienda["documento"].fillna("").astype(str).str.strip()
    asist_tienda.loc[asist_tienda["Trabajador_id"] == "", "Trabajador_id"] = asist_tienda["nombre"].fillna("").astype(str).str.strip()
    personal_tienda = asist_tienda.groupby("tienda", as_index=False).agg(
        Trabajadores_unicos=("Trabajador_id", "nunique"), Horas_trabajadas=("horas", "sum")
    ).rename(columns={"tienda": "Tienda"})
else:
    personal_tienda = pd.DataFrame(columns=["Tienda", "Trabajadores_unicos", "Horas_trabajadas"])
# Las horas de Shoppers/Pickers provienen de la columna F de su prefactura.
if not ventas_pickers.empty:
    horas_pickers_tienda = ventas_pickers.groupby("tienda", as_index=False).agg(Horas_pickers=("horas", "sum")).rename(columns={"tienda": "Tienda"})
    personal_tienda = personal_tienda.merge(horas_pickers_tienda, on="Tienda", how="outer").fillna(0)
    personal_tienda["Horas_trabajadas"] = personal_tienda.get("Horas_trabajadas", 0) + personal_tienda["Horas_pickers"]
    personal_tienda = personal_tienda.drop(columns=["Horas_pickers"], errors="ignore")
resumen_tiendas = ordenes_tienda.rename(columns={"Tienda": "Tienda"})
resumen_tiendas = resumen_tiendas.merge(personal_tienda, on="Tienda", how="outer")
resumen_tiendas = resumen_tiendas.merge(venta_drivers_tienda, on="Tienda", how="outer")
resumen_tiendas = resumen_tiendas.merge(venta_shoppers_tienda, on="Tienda", how="outer").fillna(0)

# Margen global según venta total registrada y costos de asistencias.
venta_total = float(ventas_por_tienda["Venta_total"].sum()) if not ventas_por_tienda.empty else 0.0
costo_total_personal = float(asistencias["monto"].sum()) if not asistencias.empty else 0.0
costo_total_general = costo_total_personal + costo_extras_total
utilidad_total = venta_total - costo_total_general
margen_total = (utilidad_total / venta_total * 100) if venta_total else 0.0
costos_por_tienda = (asistencias.groupby("tienda", as_index=False).agg(Costo_total=("monto", "sum"))
                     if not asistencias.empty else pd.DataFrame(columns=["tienda", "Costo_total"]))
rentabilidad = pd.merge(ventas_por_tienda[["tienda", "Venta_total"]], costos_por_tienda,
                        left_on="tienda", right_on="tienda", how="outer").fillna(0)
if not rentabilidad.empty:
    rentabilidad["Utilidad"] = rentabilidad["Venta_total"] - rentabilidad["Costo_total"]
    rentabilidad["Margen (%)"] = rentabilidad.apply(
        lambda r: r["Utilidad"] / r["Venta_total"] * 100 if r["Venta_total"] else 0.0, axis=1
    )

# Organizar archivos va primero para que la pestaña siempre quede visible,
# incluso en ventanas estrechas donde Streamlit desplaza las pestañas finales.
pest_archivos, pest_ventas, pest_costos, pest_margen = st.tabs(["🗂️ Organizar archivos", "💵 Ventas", "👥 Costos", "📊 Resumen y margen"])
with pest_ventas:
    st.subheader("Resumen de ventas Drivers y Pickers")
    venta_drivers_total = (
        float(resumen["Total (S/)"].sum())
        + (float(ventas_driver_promart["monto"].sum()) if not ventas_driver_promart.empty else 0.0)
        + venta_driver_mensual_total
    )
    venta_pickers_total = float(ventas_pickers["monto"].sum()) if not ventas_pickers.empty else 0.0
    venta_comercial_total = venta_drivers_total + venta_pickers_total

    kpi_drivers, kpi_pickers, kpi_total = st.columns(3)
    kpi_drivers.metric("Venta Drivers", f"S/ {venta_drivers_total:,.2f}")
    kpi_pickers.metric("Venta Pickers / Shoppers", f"S/ {venta_pickers_total:,.2f}")
    kpi_total.metric("Venta total", f"S/ {venta_comercial_total:,.2f}")

    # Resumen consolidado por tienda: tabla y gráfico en el mismo bloque.
    st.subheader("Ventas por tienda")
    ventas_tienda = resumen_tiendas[["Tienda", "Venta Drivers", "Venta_Shoppers"]].copy()
    ventas_tienda = ventas_tienda.rename(columns={"Venta_Shoppers": "Venta Pickers"})
    ventas_tienda["Venta total"] = ventas_tienda["Venta Drivers"].fillna(0) + ventas_tienda["Venta Pickers"].fillna(0)
    ventas_tienda = ventas_tienda.sort_values("Venta total", ascending=False)
    fila_total_ventas = pd.DataFrame([{
        "Tienda": "TOTAL",
        "Venta Drivers": ventas_tienda["Venta Drivers"].sum(),
        "Venta Pickers": ventas_tienda["Venta Pickers"].sum(),
        "Venta total": ventas_tienda["Venta total"].sum()
    }])
    ventas_tienda_mostrar = pd.concat([ventas_tienda, fila_total_ventas], ignore_index=True)
    st.dataframe(
        ventas_tienda_mostrar.style.format({
            "Venta Drivers": "S/ {:,.2f}",
            "Venta Pickers": "S/ {:,.2f}",
            "Venta total": "S/ {:,.2f}"
        }),
        use_container_width=True, hide_index=True
    )
    graf_ventas_tienda = ventas_tienda.melt(
        id_vars="Tienda",
        value_vars=["Venta Drivers", "Venta Pickers"],
        var_name="Servicio",
        value_name="Venta (S/)"
    )
    if not graf_ventas_tienda.empty:
        st.plotly_chart(
            px.bar(graf_ventas_tienda, x="Tienda", y="Venta (S/)", color="Servicio", barmode="group",
                   labels={"Tienda": "Tienda", "Venta (S/)": "Venta (S/)"}),
            use_container_width=True, key="td_ventas_tienda_consolidado"
        )
    else:
        st.info("No hay ventas por tienda para mostrar.")

    # Evolución diaria con detalle tabular.
    st.subheader("Ventas por día")
    ventas_dia_td = resumen.groupby("Fecha", as_index=False).agg(Venta_Drivers=("Total (S/)", "sum")) if not resumen.empty else pd.DataFrame(columns=["Fecha", "Venta_Drivers"])
    if not ventas_driver_promart.empty:
        promart_dia = ventas_driver_promart.groupby("Fecha", as_index=False).agg(Venta_Promart=("monto", "sum"))
        ventas_dia_td = ventas_dia_td.merge(promart_dia, on="Fecha", how="outer").fillna(0)
        ventas_dia_td["Venta_Drivers"] = ventas_dia_td["Venta_Drivers"] + ventas_dia_td["Venta_Promart"]
    if not ventas_pickers.empty:
        pickers_dia = ventas_pickers.groupby("Fecha", as_index=False).agg(Venta_Pickers=("monto", "sum"))
    else:
        pickers_dia = pd.DataFrame(columns=["Fecha", "Venta_Pickers"])
    ventas_dia_td = ventas_dia_td.merge(pickers_dia, on="Fecha", how="outer").fillna(0)
    if not ventas_dia_td.empty:
        ventas_dia_td["Venta total"] = ventas_dia_td["Venta_Drivers"] + ventas_dia_td["Venta_Pickers"]
        ventas_dia_td = ventas_dia_td.sort_values("Fecha")
        fila_total_dia = pd.DataFrame([{
            "Fecha": "TOTAL",
            "Venta_Drivers": ventas_dia_td["Venta_Drivers"].sum(),
            "Venta_Pickers": ventas_dia_td["Venta_Pickers"].sum(),
            "Venta total": ventas_dia_td["Venta total"].sum()
        }])
        st.dataframe(
            pd.concat([ventas_dia_td, fila_total_dia], ignore_index=True).style.format({
                "Venta_Drivers": "S/ {:,.2f}",
                "Venta_Pickers": "S/ {:,.2f}",
                "Venta total": "S/ {:,.2f}"
            }),
            use_container_width=True, hide_index=True
        )
        # Plotly recibe los datos en formato largo para evitar errores cuando
        # Fecha contiene objetos date/string mezclados o las series tienen tipos distintos.
        ventas_grafico_dia = ventas_dia_td.copy()
        ventas_grafico_dia["Fecha"] = pd.to_datetime(
            ventas_grafico_dia["Fecha"], errors="coerce"
        )
        for _col_venta in ["Venta_Drivers", "Venta_Pickers", "Venta total"]:
            ventas_grafico_dia[_col_venta] = pd.to_numeric(
                ventas_grafico_dia[_col_venta], errors="coerce"
            ).fillna(0.0)
        ventas_grafico_dia = ventas_grafico_dia.dropna(subset=["Fecha"])
        ventas_grafico_dia = ventas_grafico_dia.melt(
            id_vars=["Fecha"],
            value_vars=["Venta_Drivers", "Venta_Pickers", "Venta total"],
            var_name="Servicio",
            value_name="Venta (S/)"
        )
        st.plotly_chart(
            px.line(
                ventas_grafico_dia,
                x="Fecha",
                y="Venta (S/)",
                color="Servicio",
                markers=True,
                labels={"Fecha": "Fecha", "Venta (S/)": "Venta (S/)"}
            ),
            use_container_width=True,
            key="td_evolucion_diaria_ventas"
        )
    else:
        st.info("No hay ventas diarias para mostrar.")

    # Indicadores operativos complementarios.
    st.subheader("Productividad operativa")
    op1, op2 = st.columns(2)
    with op1:
        st.markdown("**Distribución de pedidos Drivers por tipo de vehículo**")
        conteo_tipo = base["Categoría"].replace({"AUTO 1": "AUTO", "AUTO 2": "AUTO", "AUTO 3": "AUTO", "MOTO G4": "G4", "MOTO G4 2": "G4"}).value_counts().rename_axis("Tipo").reset_index(name="Pedidos")
        if not conteo_tipo.empty:
            st.plotly_chart(px.pie(conteo_tipo, names="Tipo", values="Pedidos", hole=0.45), use_container_width=True, key="td_distribucion_pedidos_tipo")
        else:
            st.info("No hay pedidos de Drivers para mostrar.")
    with op2:
        st.markdown("**Distribución de horas trabajadas por tienda**")
        horas_plot = personal_tienda[personal_tienda["Horas_trabajadas"] > 0]
        if not horas_plot.empty:
            st.plotly_chart(px.pie(horas_plot, names="Tienda", values="Horas_trabajadas", hole=0.45), use_container_width=True, key="td_distribucion_horas_tienda")
        else:
            st.info("No se encontraron horas de asistencia para el periodo.")


    # La prefactura de Drivers solo se muestra dentro de la pestaña Ventas.
    # ============================================================
    # PREFACTURACIÓN ESTIMADA
    # ============================================================

    st.divider()

    st.header(
        "💰 Prefactura Drivers"
    )

    st.caption(
        "Los mínimos se aplican por tienda y por día. "
        "En el acumulado se suman los importes diarios calculados; "
        "no se vuelven a aplicar mínimos al total."
    )


    no_configuradas = sorted(
        set(
            resumen.loc[
                resumen["Mínimo autos"] == 0,
                "Tienda"
            ].unique()
        )
    )

    if no_configuradas:

        st.warning(
            "No se calculará prefacturación para tiendas "
            "sin mínimos configurados: "
            + ", ".join(no_configuradas)
        )


    # ============================================================
    # TABLA DE PREFACTURACIÓN DIARIA
    # ============================================================

    columnas = [
        "Tienda",
        "Fecha",
        "Día",
        "Autos pedidos",
        "Motos pedidos",
        "Mínimo autos",
        "Mínimo motos",
        "Autos asegurables",
        "Motos asegurables",
        "Feriado",
        "Total (S/)"
    ]

    tabla = resumen[columnas].copy()

    tabla["Fecha"] = (
        pd.to_datetime(tabla["Fecha"])
        .dt.strftime("%d/%m/%Y")
    )

    tabla["Total (S/)"] = tabla[
        "Total (S/)"
    ].map(
        lambda x: f"S/ {x:,.2f}"
    )

    st.dataframe(
        tabla,
        use_container_width=True,
        hide_index=True
    )


    # ============================================================
    # ACUMULADO POR TIENDA
    # ============================================================

    st.subheader(
        "Acumulado por tienda"
    )

    acumulado_tienda = (
        resumen.groupby("Tienda", as_index=False)
        .agg(
            Autos=("Autos pedidos", "sum"),
            Motos=("Motos pedidos", "sum"),
            Adicionales_autos=("Autos asegurables", "sum"),
            Adicionales_motos=("Motos asegurables", "sum"),
            Total_estimado=("Total (S/)", "sum"),
        )
    )

    acumulado_tienda = acumulado_tienda.rename(
        columns={
            "Adicionales_autos": "Autos asegurables",
            "Adicionales_motos": "Motos asegurables",
            "Total_estimado": "Total (S/)",
        }
    )

    acumulado_tienda["Total (S/)"] = (
        acumulado_tienda["Total (S/)"]
        .map(lambda x: f"S/ {x:,.2f}")
    )

    st.dataframe(
        acumulado_tienda,
        use_container_width=True,
        hide_index=True
    )


    # ============================================================
    # DESCARGA DEL CUADRO DE PREFACTURACIÓN EN EXCEL
    # ============================================================

    st.divider()

    st.subheader(
        "📥 Descargar cuadro de prefacturación"
    )

    st.caption(
        "El Excel respeta las fechas, semanas y tiendas seleccionadas. "
        "Incluye el detalle diario y el resumen acumulado por tienda."
    )


    # Hoja 1: detalle diario.
    detalle_excel = resumen[[
        "Tienda",
        "Fecha",
        "Día",
        "Autos pedidos",
        "Motos pedidos",
        "Mínimo autos",
        "Mínimo motos",
        "Autos asegurables",
        "Motos asegurables",
        "Feriado",
        "Total (S/)"
    ]].copy()

    detalle_excel["Fecha"] = pd.to_datetime(
        detalle_excel["Fecha"]
    )


    # Hoja 2: resumen por tienda.
    resumen_excel = (
        resumen.groupby("Tienda", as_index=False)
        .agg(
            **{
                "Autos pedidos": ("Autos pedidos", "sum"),
                "Motos pedidos": ("Motos pedidos", "sum"),
                "Autos asegurables": ("Autos asegurables", "sum"),
                "Motos asegurables": ("Motos asegurables", "sum"),
                "Total (S/)": ("Total (S/)", "sum"),
            }
        )
    )


    # Fila del total general.
    fila_total = pd.DataFrame([{
        "Tienda": "TOTAL DEL PERIODO",
        "Autos pedidos": resumen_excel["Autos pedidos"].sum(),
        "Motos pedidos": resumen_excel["Motos pedidos"].sum(),
        "Autos asegurables": resumen_excel["Autos asegurables"].sum(),
        "Motos asegurables": resumen_excel["Motos asegurables"].sum(),
        "Total (S/)": resumen_excel["Total (S/)"].sum(),
    }])

    resumen_excel = pd.concat(
        [resumen_excel, fila_total],
        ignore_index=True
    )


    # Crear el archivo Excel en memoria.
    archivo_excel = io.BytesIO()

    with pd.ExcelWriter(
        archivo_excel,
        engine="openpyxl",
        date_format="DD/MM/YYYY"
    ) as writer:

        detalle_excel.to_excel(
            writer,
            sheet_name="Detalle diario",
            index=False
        )

        resumen_excel.to_excel(
            writer,
            sheet_name="Resumen por tienda",
            index=False
        )

        # Formato visual de las hojas.
        for nombre_hoja in [
            "Detalle diario",
            "Resumen por tienda"
        ]:

            ws = writer.sheets[nombre_hoja]

            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            ws.row_dimensions[1].height = 30

            for celda in ws[1]:

                celda.font = Font(
                    bold=True,
                    color="FFFFFF"
                )

                celda.fill = PatternFill(
                    fill_type="solid",
                    fgColor="1F4E78"
                )

                celda.alignment = Alignment(
                    horizontal="center",
                    vertical="center",
                    wrap_text=True
                )

            # Ajustar ancho de columnas.
            for col_idx in range(1, ws.max_column + 1):

                letra = get_column_letter(col_idx)

                valores = [
                    str(
                        ws.cell(row=r, column=col_idx).value or ""
                    )
                    for r in range(1, ws.max_row + 1)
                ]

                ancho = max(
                    max(map(len, valores), default=10) + 3,
                    12
                )

                ws.column_dimensions[letra].width = min(
                    ancho,
                    30
                )

            # Formato de fecha y moneda.
            if nombre_hoja == "Detalle diario":

                for fila in range(2, ws.max_row + 1):

                    ws.cell(
                        row=fila,
                        column=2
                    ).number_format = "DD/MM/YYYY"

                money_col = 17

            else:

                money_col = 6

            for fila in range(2, ws.max_row + 1):

                ws.cell(
                    row=fila,
                    column=money_col
                ).number_format = '"S/ "#,##0.00'


    # Botón de descarga.
    st.download_button(
        label="⬇️ Descargar prefacturación estimada (Excel)",
        data=archivo_excel.getvalue(),
        file_name="Prefacturacion_estimada_TD.xlsx",
        mime=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        type="primary",
    )


    # ============================================================
    # DESCARGAS ADICIONALES
    # ============================================================

    csv_resumen = resumen.to_csv(
        index=False
    ).encode("utf-8-sig")

    st.download_button(
        "⬇️ Descargar prefacturación diaria (CSV)",
        data=csv_resumen,
        file_name="prefacturacion_diaria_td.csv",
        mime="text/csv",
    )


    csv_pedidos = base.to_csv(
        index=False
    ).encode("utf-8-sig")

    st.download_button(
        "⬇️ Descargar pedidos clasificados (CSV)",
        data=csv_pedidos,
        file_name="pedidos_td_clasificados.csv",
        mime="text/csv",
    )


with pest_costos:
    st.subheader("Resumen de costos")
    costos_base = asistencias.copy() if not asistencias.empty else pd.DataFrame(columns=["Fecha", "grupo", "tienda", "monto"])
    if not costos_base.empty:
        costos_base["monto"] = pd.to_numeric(costos_base["monto"], errors="coerce").fillna(0)
        _grupo = costos_base["grupo"].astype(str).str.lower()
        costos_picking = costos_base[_grupo.str.contains("shopper|picker", na=False)].copy()
        costos_lideres_raw = costos_base[_grupo.str.contains("operario", na=False)].copy()
        costos_delivery = costos_base[_grupo.str.contains("driver", na=False)].copy()
        if not costos_lideres_raw.empty:
            total_lideres = float(costos_lideres_raw["monto"].sum())
            costos_lideres = distribuir_costo_lideres(total_lideres, tiendas_disponibles)
            costos_lideres = costos_lideres[costos_lideres["tienda"].isin(tiendas_seleccionadas)].copy()
            costos_picking = pd.concat([costos_picking, costos_lideres], ignore_index=True)
    else:
        costos_picking = costos_base.copy(); costos_delivery = costos_base.copy()
    # Delivery se calcula exclusivamente con asistencias de Drivers por pedido
    # y Drivers por hora. La prefactura mensual que alimenta Ventas no se reutiliza
    # como costo para evitar confundir ingresos con costos.
    costo_picking_total = float(costos_picking["monto"].sum()) if not costos_picking.empty else 0.0
    costo_delivery_total = float(costos_delivery["monto"].sum()) if not costos_delivery.empty else 0.0
    costo_extras_total = float(gastos_extras["monto"].sum()) if not gastos_extras.empty else 0.0
    costo_total_mostrado = costo_picking_total + costo_delivery_total + costo_extras_total
    k1,k2,k3,k4 = st.columns(4)
    k1.metric("Costo Picking", f"S/ {costo_picking_total:,.2f}")
    k2.metric("Costo Delivery", f"S/ {costo_delivery_total:,.2f}")
    k3.metric("Extras", f"S/ {costo_extras_total:,.2f}")
    k4.metric("Costo total", f"S/ {costo_total_mostrado:,.2f}")

    def mostrar_costos_servicio(df_servicio, titulo, key):
        st.subheader(f"Costos por tienda – {titulo}")
        if df_servicio.empty:
            st.info(f"Aún no hay costos de {titulo.lower()} para los filtros seleccionados.")
            return
        resumen_tienda = df_servicio.groupby("tienda", as_index=False).agg(Costo=("monto", "sum")).sort_values("Costo", ascending=False)
        total = pd.DataFrame([{"tienda":"TOTAL", "Costo":resumen_tienda["Costo"].sum()}])
        st.dataframe(pd.concat([resumen_tienda,total], ignore_index=True).rename(columns={"tienda":"Tienda"}).style.format({"Costo":"S/ {:,.2f}"}), use_container_width=True, hide_index=True)
        st.plotly_chart(px.bar(resumen_tienda, x="tienda", y="Costo", text_auto=".2s", labels={"tienda":"Tienda", "Costo":"Costo (S/)"}), use_container_width=True, key=f"{key}_grafico")

    mostrar_costos_servicio(costos_picking, "Picking", "costos_picking_tienda")
    mostrar_costos_servicio(costos_delivery, "Delivery", "costos_delivery_tienda")

    st.subheader("Gastos extras por tienda")
    if gastos_extras.empty:
        st.info("No hay gastos extras para los filtros seleccionados.")
    else:
        extra_tienda = gastos_extras.groupby("tienda", as_index=False).agg(Costo=("monto", "sum")).sort_values("Costo", ascending=False)
        st.dataframe(extra_tienda.rename(columns={"tienda":"Tienda"}).style.format({"Costo":"S/ {:,.2f}"}), use_container_width=True, hide_index=True)
        st.plotly_chart(px.bar(extra_tienda, x="tienda", y="Costo", text_auto=".2s", labels={"tienda":"Tienda", "Costo":"Extras (S/)"}), use_container_width=True, key="costos_extras_tienda_grafico")

with pest_margen:
    # Espacio reservado al inicio para la descarga Excel de los cuadros de margen.
    descarga_cuadros_margen = st.container()

    # Preparar aquí los resúmenes diarios usados por los gráficos de margen.
    # No depender de variables creadas dentro de otras pestañas/ramas condicionales.
    ventas_dia = ventas_dia_td.copy() if "ventas_dia_td" in locals() else pd.DataFrame(
        columns=["Fecha", "Venta total"]
    )
    if not ventas_dia.empty:
        ventas_dia = ventas_dia[ventas_dia["Fecha"].astype(str).str.upper() != "TOTAL"].copy()
        ventas_dia["Fecha"] = pd.to_datetime(ventas_dia["Fecha"], errors="coerce")
        ventas_dia["Venta total"] = pd.to_numeric(
            ventas_dia["Venta total"], errors="coerce"
        ).fillna(0.0)
        ventas_dia = ventas_dia.dropna(subset=["Fecha"]).groupby(
            "Fecha", as_index=False
        ).agg(**{"Venta total": ("Venta total", "sum")})

    if not asistencias.empty:
        costos_dia = asistencias.copy()
        costos_dia["Fecha"] = pd.to_datetime(costos_dia["Fecha"], errors="coerce")
        costos_dia["monto"] = pd.to_numeric(costos_dia["monto"], errors="coerce").fillna(0.0)
        costos_dia = costos_dia.dropna(subset=["Fecha"]).groupby(
            "Fecha", as_index=False
        ).agg(Costo_total=("monto", "sum"))
    else:
        costos_dia = pd.DataFrame(columns=["Fecha", "Costo_total"])

    # Asegurar el esquema antes y después del merge. En periodos sin ventas
    # o sin asistencias, pandas puede devolver un DataFrame sin alguna de las
    # columnas esperadas según el origen de los datos.
    if "Fecha" not in ventas_dia.columns:
        ventas_dia["Fecha"] = pd.Series(dtype="datetime64[ns]")
    if "Venta total" not in ventas_dia.columns:
        ventas_dia["Venta total"] = 0.0
    if "Fecha" not in costos_dia.columns:
        costos_dia["Fecha"] = pd.Series(dtype="datetime64[ns]")
    if "Costo_total" not in costos_dia.columns:
        costos_dia["Costo_total"] = 0.0

    margen_dia = ventas_dia[["Fecha", "Venta total"]].merge(
        costos_dia[["Fecha", "Costo_total"]], on="Fecha", how="outer"
    ).fillna(0)
    for _col in ["Venta total", "Costo_total"]:
        if _col not in margen_dia.columns:
            margen_dia[_col] = 0.0
        margen_dia[_col] = pd.to_numeric(
            margen_dia[_col], errors="coerce"
        ).fillna(0.0)

    if not margen_dia.empty:
        margen_dia["Utilidad"] = margen_dia["Venta total"] - margen_dia["Costo_total"]
        margen_dia["Margen (%)"] = (
            margen_dia["Utilidad"].div(
                margen_dia["Venta total"].replace(0, pd.NA)
            ) * 100
        ).fillna(0.0)
        margen_dia = margen_dia.sort_values("Fecha")

    st.subheader("Resumen de venta, costo y margen")
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Venta total", f"S/ {venta_total:,.2f}")
    m2.metric("Costo total", f"S/ {costo_total_general:,.2f}")
    m3.metric("Utilidad", f"S/ {utilidad_total:,.2f}")
    m4.metric("Margen", f"{margen_total:,.2f}%")

    # Evolución general de ventas, costos y margen.
    st.subheader("Ventas")
    v1, v2 = st.columns(2)
    with v1:
        st.markdown("**Ventas por tienda**")
        if not ventas_por_tienda.empty:
            st.plotly_chart(
                px.bar(ventas_por_tienda, x="tienda", y="Venta_total",
                       labels={"tienda": "Tienda", "Venta_total": "Venta (S/)"}),
                use_container_width=True, key="td_margin_sales_store"
            )
        else:
            st.info("No hay ventas por tienda para mostrar.")
    with v2:
        st.markdown("**Ventas por día**")
        if not ventas_dia.empty:
            st.plotly_chart(
                px.bar(ventas_dia, x="Fecha", y="Venta total",
                       labels={"Venta total": "Venta (S/)"}),
                use_container_width=True, key="td_margin_sales_day"
            )
        else:
            st.info("No hay ventas diarias para mostrar.")

    st.subheader("Costos")
    c1, c2 = st.columns(2)
    with c1:
        st.markdown("**Costos por tienda**")
        if not costos_por_tienda.empty:
            st.plotly_chart(
                px.bar(costos_por_tienda, x="tienda", y="Costo_total",
                       labels={"tienda": "Tienda", "Costo_total": "Costo (S/)"}),
                use_container_width=True, key="td_margin_cost_store"
            )
        else:
            st.info("No hay costos por tienda para mostrar.")
    with c2:
        st.markdown("**Costos por día**")
        if not costos_dia.empty:
            st.plotly_chart(
                px.bar(costos_dia, x="Fecha", y="Costo_total",
                       labels={"Costo_total": "Costo (S/)"}),
                use_container_width=True, key="td_margin_cost_day"
            )
        else:
            st.info("No hay costos diarios para mostrar.")

    st.subheader("Margen")
    g1, g2 = st.columns(2)
    with g1:
        st.markdown("**Margen por tienda**")
        if not rentabilidad.empty:
            st.plotly_chart(
                px.bar(rentabilidad, x="tienda", y="Margen (%)",
                       labels={"tienda": "Tienda", "Margen (%)": "Margen (%)"}),
                use_container_width=True, key="td_margin_pct_store"
            )
        else:
            st.info("No hay margen por tienda para mostrar.")
    with g2:
        st.markdown("**Margen por día**")
        if not margen_dia.empty:
            st.plotly_chart(
                px.line(margen_dia, x="Fecha", y="Margen (%)", markers=True,
                        labels={"Margen (%)": "Margen (%)"}),
                use_container_width=True, key="td_margin_pct_day"
            )
        else:
            st.info("No hay margen diario para mostrar.")

    # Tabla detallada por tienda: Picking (RXH + líderes) y Delivery (Drivers).
    st.markdown("---")
    st.subheader("Margen por tienda")

    # Picking: venta de prefactura Pickers/Shoppers.
    if not ventas_pickers.empty:
        venta_picking_tienda = ventas_pickers.groupby("tienda", as_index=False).agg(
            **{"Venta Picking": ("monto", "sum")}
        )
    else:
        venta_picking_tienda = pd.DataFrame(columns=["tienda", "Venta Picking"])

    # Delivery: venta de Drivers TD más la prefactura de Drivers Promart.
    if not resumen.empty:
        venta_delivery_tienda = resumen.groupby("Tienda", as_index=False).agg(
            **{"Venta Delivery": ("Total (S/)", "sum")}
        ).rename(columns={"Tienda": "tienda"})
    else:
        venta_delivery_tienda = pd.DataFrame(columns=["tienda", "Venta Delivery"])
    if not ventas_driver_promart.empty:
        promart_delivery = ventas_driver_promart.groupby("tienda", as_index=False).agg(
            **{"Venta Delivery Promart": ("monto", "sum")}
        )
        venta_delivery_tienda = venta_delivery_tienda.merge(promart_delivery, on="tienda", how="outer")
        venta_delivery_tienda["Venta Delivery"] = venta_delivery_tienda.get("Venta Delivery", 0).fillna(0) + venta_delivery_tienda["Venta Delivery Promart"].fillna(0)
        venta_delivery_tienda = venta_delivery_tienda.drop(columns=["Venta Delivery Promart"], errors="ignore")

    # En la vista mensual, sumar también la venta de la prefactura mensual
    # de Drivers (CONSOLIDADO DRIVERS, columnas A y AF). Esta fuente ya está
    # filtrada por mes, archivo seleccionado y tiendas seleccionadas arriba.
    if vista == "Por mes" and not ventas_driver_mensual_tienda.empty:
        mensual_delivery = ventas_driver_mensual_tienda.rename(
            columns={"Venta_driver_mensual": "Venta Delivery mensual"}
        ).copy()
        venta_delivery_tienda = venta_delivery_tienda.merge(
            mensual_delivery, on="tienda", how="outer"
        )
        if "Venta Delivery" not in venta_delivery_tienda.columns:
            venta_delivery_tienda["Venta Delivery"] = 0.0
        venta_delivery_tienda["Venta Delivery"] = (
            pd.to_numeric(venta_delivery_tienda["Venta Delivery"], errors="coerce").fillna(0.0)
            + pd.to_numeric(venta_delivery_tienda["Venta Delivery mensual"], errors="coerce").fillna(0.0)
        )
        venta_delivery_tienda = venta_delivery_tienda.drop(
            columns=["Venta Delivery mensual"], errors="ignore"
        )

    if "Venta Delivery" not in venta_delivery_tienda.columns:
        venta_delivery_tienda["Venta Delivery"] = 0.0
    venta_delivery_tienda["Venta Delivery"] = pd.to_numeric(
        venta_delivery_tienda["Venta Delivery"], errors="coerce"
    ).fillna(0.0)

    # Costos de Pickers por RXH y costo de Operarios líderes.
    if not asistencias.empty:
        _asist_margen = asistencias.copy()
        _asist_margen["monto"] = pd.to_numeric(_asist_margen["monto"], errors="coerce").fillna(0)
        costos_rxh_tienda = (
            _asist_margen[_asist_margen["grupo"].astype(str).str.contains("shopper|picker", case=False, na=False)]
            .groupby("tienda", as_index=False).agg(**{"Costo RXH": ("monto", "sum")})
        )
        _lideres_margen = _asist_margen[
            _asist_margen["grupo"].astype(str).str.contains("operario", case=False, na=False)
        ]
        if not _lideres_margen.empty:
            _lideres_distribuidos = distribuir_costo_lideres(
                _lideres_margen["monto"].sum(), tiendas_disponibles
            )
            _lideres_distribuidos = _lideres_distribuidos[
                _lideres_distribuidos["tienda"].isin(tiendas_seleccionadas)
            ]
            costos_lideres_tienda = _lideres_distribuidos.rename(
                columns={"monto": "Costo líderes"}
            )
        else:
            costos_lideres_tienda = pd.DataFrame(columns=["tienda", "Costo líderes"])
        costos_delivery_tienda = (
            _asist_margen[_asist_margen["grupo"].astype(str).str.contains("driver", case=False, na=False)]
            .groupby("tienda", as_index=False).agg(**{"Costo asistencia Drivers": ("monto", "sum")})
        )
    else:
        costos_rxh_tienda = pd.DataFrame(columns=["tienda", "Costo RXH"])
        costos_lideres_tienda = pd.DataFrame(columns=["tienda", "Costo líderes"])
        costos_delivery_tienda = pd.DataFrame(columns=["tienda", "Costo asistencia Drivers"])

    # Los gastos extras se incorporan al costo y al margen por tienda.
    if not gastos_extras.empty:
        costos_extras_tienda = gastos_extras.groupby("tienda", as_index=False).agg(**{"Costo extras": ("monto", "sum")})
    else:
        costos_extras_tienda = pd.DataFrame(columns=["tienda", "Costo extras"])

    # Los costos Delivery provienen únicamente de las asistencias de Drivers.
    # La prefactura mensual se utiliza en Ventas y no se toma como costo.

    margen_tienda = venta_picking_tienda.merge(venta_delivery_tienda, on="tienda", how="outer")
    for _df_cost in [costos_rxh_tienda, costos_lideres_tienda, costos_delivery_tienda, costos_extras_tienda]:
        margen_tienda = margen_tienda.merge(_df_cost, on="tienda", how="outer")

    columnas_importe = [
        "Venta Picking", "Costo RXH", "Costo líderes", "Venta Delivery",
        "Costo asistencia Drivers", "Costo extras"
    ]
    for col in columnas_importe:
        if col not in margen_tienda.columns:
            margen_tienda[col] = 0.0
        margen_tienda[col] = pd.to_numeric(margen_tienda[col], errors="coerce").fillna(0.0)

    tabla_margen_tienda = pd.DataFrame()
    tabla_margen_general = pd.DataFrame()

    if margen_tienda.empty:
        st.info("No hay información suficiente para mostrar el margen por tienda.")
    else:
        margen_tienda["Costo total Picking"] = margen_tienda["Costo RXH"] + margen_tienda["Costo líderes"]
        margen_tienda["Margen Picking (S/)"] = margen_tienda["Venta Picking"] - margen_tienda["Costo total Picking"]
        margen_tienda["Margen Picking (%)"] = (
            margen_tienda["Margen Picking (S/)"].div(margen_tienda["Venta Picking"].replace(0, pd.NA)) * 100
        ).fillna(0.0)
        margen_tienda["Margen Delivery (S/)"] = margen_tienda["Venta Delivery"] - margen_tienda["Costo asistencia Drivers"]
        margen_tienda["Margen Delivery (%)"] = (
            margen_tienda["Margen Delivery (S/)"].div(margen_tienda["Venta Delivery"].replace(0, pd.NA)) * 100
        ).fillna(0.0)
        margen_tienda["Costo total general"] = margen_tienda["Costo total Picking"] + margen_tienda["Costo asistencia Drivers"] + margen_tienda["Costo extras"]
        margen_tienda["Margen general (S/)"] = margen_tienda["Venta Picking"] + margen_tienda["Venta Delivery"] - margen_tienda["Costo total general"]
        margen_tienda["Margen general (%)"] = (margen_tienda["Margen general (S/)"].div((margen_tienda["Venta Picking"] + margen_tienda["Venta Delivery"]).replace(0, pd.NA)) * 100).fillna(0.0)

        columnas_margen = [
            "tienda", "Venta Picking", "Costo total Picking", "Costo RXH", "Costo líderes",
            "Margen Picking (S/)", "Margen Picking (%)", "Venta Delivery",
            "Costo asistencia Drivers", "Margen Delivery (S/)", "Margen Delivery (%)"
        ]
        tabla_margen_tienda = margen_tienda[columnas_margen].sort_values("tienda").copy()

        total_venta_picking = margen_tienda["Venta Picking"].sum()
        total_costo_rxh = margen_tienda["Costo RXH"].sum()
        total_costo_lideres = margen_tienda["Costo líderes"].sum()
        total_costo_picking = total_costo_rxh + total_costo_lideres
        total_margen_picking = total_venta_picking - total_costo_picking
        total_venta_delivery = margen_tienda["Venta Delivery"].sum()
        total_costo_delivery = margen_tienda["Costo asistencia Drivers"].sum()
        total_margen_delivery = total_venta_delivery - total_costo_delivery

        fila_total_margen = {
            "tienda": "TOTAL",
            "Venta Picking": total_venta_picking,
            "Costo total Picking": total_costo_picking,
            "Costo RXH": total_costo_rxh,
            "Costo líderes": total_costo_lideres,
            "Margen Picking (S/)": total_margen_picking,
            "Margen Picking (%)": total_margen_picking / total_venta_picking * 100 if total_venta_picking else 0.0,
            "Venta Delivery": total_venta_delivery,
            "Costo asistencia Drivers": total_costo_delivery,
            "Margen Delivery (S/)": total_margen_delivery,
            "Margen Delivery (%)": total_margen_delivery / total_venta_delivery * 100 if total_venta_delivery else 0.0,
        }
        tabla_margen_tienda = pd.concat([tabla_margen_tienda, pd.DataFrame([fila_total_margen])], ignore_index=True)

        formato_margen = {
            col: "S/ {:,.2f}" for col in [
                "Venta Picking", "Costo total Picking", "Costo RXH", "Costo líderes",
                "Margen Picking (S/)", "Venta Delivery", "Costo asistencia Drivers",
                "Margen Delivery (S/)"
            ]
        }
        formato_margen.update({"Margen Picking (%)": "{:,.2f}%", "Margen Delivery (%)": "{:,.2f}%"})
        estilos_encabezados = [
            {"selector": "th.col1, th.col2, th.col5, th.col6",
             "props": [("background-color", "#159DB5"), ("color", "white"), ("font-weight", "bold"), ("text-align", "center")]},
            {"selector": "th.col3, th.col4",
             "props": [("background-color", "#D9F2F5"), ("color", "#174B55"), ("font-weight", "bold"), ("text-align", "center")]},
            {"selector": "th.col7, th.col8, th.col9, th.col10",
             "props": [("background-color", "#147D91"), ("color", "white"), ("font-weight", "bold"), ("text-align", "center")]},
        ]
        st.dataframe(
            tabla_margen_tienda.style.format(formato_margen).set_table_styles(estilos_encabezados, overwrite=False),
            use_container_width=True, hide_index=True
        )

        # Resumen general por tienda: venta total menos costos de Picking y Delivery.
        st.subheader("Margen general por tienda")
        margen_general_tienda = margen_tienda[["tienda"]].copy()
        margen_general_tienda["Venta total"] = margen_tienda["Venta Picking"] + margen_tienda["Venta Delivery"]
        margen_general_tienda["Costo Picking"] = margen_tienda["Costo total Picking"]
        margen_general_tienda["Costo Delivery"] = margen_tienda["Costo asistencia Drivers"]
        margen_general_tienda["Extras"] = margen_tienda["Costo extras"]
        margen_general_tienda["Costo total"] = margen_general_tienda["Costo Picking"] + margen_general_tienda["Costo Delivery"] + margen_general_tienda["Extras"]
        margen_general_tienda["Margen total (S/)"] = margen_general_tienda["Venta total"] - margen_general_tienda["Costo total"]
        margen_general_tienda["Margen total (%)"] = (
            margen_general_tienda["Margen total (S/)"].div(margen_general_tienda["Venta total"].replace(0, pd.NA)) * 100
        ).fillna(0.0)
        margen_general_tienda = margen_general_tienda.sort_values("tienda")

        total_venta_general = margen_general_tienda["Venta total"].sum()
        total_costo_picking_general = margen_general_tienda["Costo Picking"].sum()
        total_costo_delivery_general = margen_general_tienda["Costo Delivery"].sum()
        total_costo_general = total_costo_picking_general + total_costo_delivery_general + margen_general_tienda["Extras"].sum()
        total_margen_general = total_venta_general - total_costo_general
        fila_total_general = {
            "tienda": "TOTAL",
            "Venta total": total_venta_general,
            "Costo Picking": total_costo_picking_general,
            "Costo Delivery": total_costo_delivery_general,
            "Extras": margen_general_tienda["Extras"].sum(),
            "Costo total": total_costo_general,
            "Margen total (S/)": total_margen_general,
            "Margen total (%)": total_margen_general / total_venta_general * 100 if total_venta_general else 0.0
        }
        tabla_margen_general = pd.concat([margen_general_tienda, pd.DataFrame([fila_total_general])], ignore_index=True)
        st.dataframe(
            tabla_margen_general.rename(columns={"tienda": "Tienda"}).style.format({
                "Venta total": "S/ {:,.2f}", "Costo Picking": "S/ {:,.2f}",
                "Costo Delivery": "S/ {:,.2f}", "Extras": "S/ {:,.2f}", "Costo total": "S/ {:,.2f}",
                "Margen total (S/)": "S/ {:,.2f}", "Margen total (%)": "{:,.2f}%"
            }),
            use_container_width=True, hide_index=True
        )

    # Crear el Excel exclusivamente con cuadros e indicadores; no exportar gráficos.
    resumen_exportacion = pd.DataFrame([
        {"Indicador": "Venta total", "Monto": float(venta_total)},
        {"Indicador": "Costo total", "Monto": float(costo_total_general)},
        {"Indicador": "Utilidad", "Monto": float(utilidad_total)},
        {"Indicador": "Margen (%)", "Monto": float(margen_total)},
    ])
    salida_margen = io.BytesIO()
    with pd.ExcelWriter(salida_margen, engine="openpyxl") as writer:
        resumen_exportacion.to_excel(writer, index=False, sheet_name="Resumen")
        if not tabla_margen_tienda.empty:
            tabla_margen_tienda.to_excel(writer, index=False, sheet_name="Margen por tienda")
        else:
            pd.DataFrame(columns=["Tienda"]).to_excel(
                writer, index=False, sheet_name="Margen por tienda"
            )
        if not tabla_margen_general.empty:
            tabla_margen_general.rename(columns={"tienda": "Tienda"}).to_excel(
                writer, index=False, sheet_name="Margen general"
            )
        else:
            pd.DataFrame(columns=["Tienda"]).to_excel(
                writer, index=False, sheet_name="Margen general"
            )

        # Formato uniforme para lectura y análisis en Excel.
        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cells in ws.columns:
                max_len = max(
                    (len(str(cell.value)) for cell in cells if cell.value is not None),
                    default=10,
                )
                ws.column_dimensions[cells[0].column_letter].width = min(max(max_len + 3, 14), 30)
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="247F8C")
                cell.alignment = Alignment(horizontal="center")

    salida_margen.seek(0)
    with descarga_cuadros_margen:
        st.markdown("### 📥 Descargar cuadros de margen")
        st.caption(
            "Descarga los indicadores y las tablas de margen en un solo Excel. "
            "No incluye gráficos y respeta los filtros seleccionados."
        )
        st.download_button(
            "⬇️ Descargar cuadros de margen (Excel)",
            data=salida_margen.getvalue(),
            file_name="Resumen_y_margen.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="descargar_cuadros_margen_excel",
            use_container_width=True,
        )

    st.caption("El margen Picking considera los costos RXH de Shoppers y los costos de Operarios líderes. El margen Delivery considera las ventas Drivers y sus costos de asistencia.")


with pest_archivos:
    st.subheader("Asignar archivos a cada mes")
    st.caption(
        "Selecciona el mes en el desplegable que aparece junto a cada archivo. "
        "Después pulsa Guardar asignaciones. Al consultar ese mes, el filtro "
        "incluirá automáticamente los archivos que hayas asignado."
    )
    meses_asignables = sorted(set(meses_disponibles) | set(mapa_archivo_mes.values()))
    opciones_mes = ["Sin asignar"] + meses_asignables

    def _etiqueta_mes_archivo(valor):
        if valor == "Sin asignar":
            return valor
        try:
            return pd.Timestamp(str(valor) + "-01").strftime("%B %Y").capitalize()
        except Exception:
            return str(valor)

    if not archivos_disponibles:
        st.info("Todavía no hay archivos cargados para organizar.")
    else:
        st.markdown("**Archivo** · **Mes al que corresponde**")
        selecciones_archivos = {}
        for idx_archivo, nombre_archivo in enumerate(archivos_disponibles):
            col_archivo, col_mes = st.columns([3.2, 1.5], vertical_alignment="center")
            with col_archivo:
                st.write(nombre_archivo)
            valor_guardado = mapa_archivo_mes.get(nombre_archivo, "Sin asignar")
            if valor_guardado not in opciones_mes:
                valor_guardado = "Sin asignar"
            with col_mes:
                selecciones_archivos[nombre_archivo] = st.selectbox(
                    "Mes asignado",
                    options=opciones_mes,
                    index=opciones_mes.index(valor_guardado),
                    format_func=_etiqueta_mes_archivo,
                    key=f"td_mes_archivo_select_{idx_archivo}",
                    label_visibility="collapsed",
                )

        if st.button("💾 Guardar asignaciones", type="primary", key="td_guardar_asignaciones_mes"):
            fecha_actualizacion = datetime.now().isoformat(timespec="seconds")
            with conn:
                for nombre_archivo, mes_asignado in selecciones_archivos.items():
                    if mes_asignado == "Sin asignar":
                        conn.execute("DELETE FROM archivo_mes_asignado WHERE archivo = ?", (nombre_archivo,))
                    else:
                        conn.execute(
                            "INSERT INTO archivo_mes_asignado (archivo, mes, actualizado) VALUES (?, ?, ?) "
                            "ON CONFLICT(archivo) DO UPDATE SET mes=excluded.mes, actualizado=excluded.actualizado",
                            (nombre_archivo, mes_asignado, fecha_actualizacion),
                        )
            st.success("Asignaciones guardadas. Los filtros mensuales se actualizarán automáticamente.")
            st.rerun()


# ============================================================
# HISTORIAL DE CARGAS
# ============================================================

with st.expander("Historial de cargas", expanded=False):
    # Reúne los Excel guardados en pedidos, asistencias y prefacturas.
    historial_cargas = pd.read_sql_query(
        """
        SELECT id, 'Pedidos TD' AS tipo, archivo, fecha_carga, desde AS periodo_inicio,
               hasta AS periodo_fin, pedidos_guardados AS registros
        FROM cargas
        UNION ALL
        SELECT MIN(id) AS id, grupo AS tipo, archivo, fecha_carga,
               periodo_inicio, periodo_fin, COUNT(*) AS registros
        FROM asistencias
        GROUP BY grupo, archivo, fecha_carga, periodo_inicio, periodo_fin
        UNION ALL
        SELECT MIN(id) AS id, grupo AS tipo, archivo, fecha_carga,
               periodo_inicio, periodo_fin, COUNT(*) AS registros
        FROM ventas_prefacturas
        GROUP BY grupo, archivo, fecha_carga, periodo_inicio, periodo_fin
        UNION ALL
        SELECT MIN(id) AS id, 'Gastos extras' AS tipo, archivo, fecha_carga,
               periodo_inicio, periodo_fin, COUNT(*) AS registros
        FROM gastos_extras
        GROUP BY archivo, fecha_carga, periodo_inicio, periodo_fin
        UNION ALL
        SELECT MIN(id) AS id, 'Prefactura mensual Drivers' AS tipo, archivo, fecha_carga,
               mes AS periodo_inicio, mes AS periodo_fin, COUNT(*) AS registros
        FROM costos_prefactura_driver_mensual
        GROUP BY archivo, fecha_carga, mes
        ORDER BY fecha_carga DESC
        """,
        DB_ENGINE
    )

    if historial_cargas.empty:
        st.info("Todavía no hay archivos registrados en el historial.")
    else:
        st.caption("Aquí aparecen los Excel procesados y guardados. Puedes eliminar cada carga individualmente.")
        for idx, carga in historial_cargas.iterrows():
            c1, c2, c3, c4 = st.columns([5, 2, 2, 1])
            nombre = str(carga["archivo"] or "Archivo sin nombre")
            periodo = f"{carga['periodo_inicio']} al {carga['periodo_fin']}"
            with c1:
                st.markdown(f"**{nombre}**")
                st.caption(f"{carga['tipo']} · {periodo} · {int(carga['registros'] or 0):,} registros")
            with c2:
                st.caption("Fecha de carga")
                st.write(str(carga["fecha_carga"]))
            with c3:
                st.caption("Periodo")
                st.write(periodo)
            with c4:
                if st.button("🗑️", key=f"eliminar_carga_{idx}_{carga['tipo']}_{carga['id']}", help=f"Eliminar {nombre}"):
                    tipo = str(carga["tipo"])
                    archivo = nombre
                    fecha_carga = str(carga["fecha_carga"])
                    inicio = str(carga["periodo_inicio"])
                    fin = str(carga["periodo_fin"])
                    with conn:
                        if tipo == "Pedidos TD":
                            # Solo elimina los pedidos pertenecientes a esa carga concreta.
                            conn.execute("DELETE FROM pedidos WHERE fecha_carga = ?", (fecha_carga,))
                            conn.execute("DELETE FROM cargas WHERE id = ?", (int(carga["id"]),))
                        elif tipo in ("Drivers por pedido", "Drivers por hora", "Shoppers", "Operarios líderes"):
                            conn.execute(
                                "DELETE FROM asistencias WHERE grupo = ? AND archivo = ? AND fecha_carga = ? AND periodo_inicio = ? AND periodo_fin = ?",
                                (tipo, archivo, fecha_carga, inicio, fin)
                            )
                        elif tipo == "Gastos extras":
                            conn.execute(
                                "DELETE FROM gastos_extras WHERE archivo = ? AND fecha_carga = ? AND periodo_inicio = ? AND periodo_fin = ?",
                                (archivo, fecha_carga, inicio, fin)
                            )
                        elif tipo == "Prefactura mensual Drivers":
                            conn.execute(
                                "DELETE FROM costos_prefactura_driver_mensual WHERE archivo = ? AND fecha_carga = ? AND mes = ?",
                                (archivo, fecha_carga, inicio)
                            )
                        else:
                            conn.execute(
                                "DELETE FROM ventas_prefacturas WHERE grupo = ? AND archivo = ? AND fecha_carga = ? AND periodo_inicio = ? AND periodo_fin = ?",
                                (tipo, archivo, fecha_carga, inicio, fin)
                            )
                    # Si ya no queda ninguna carga con ese nombre, limpiar su asignación mensual.
                    _restantes = 0
                    for _tabla in ("cargas", "asistencias", "ventas_prefacturas", "gastos_extras", "costos_prefactura_driver_mensual"):
                        try:
                            _restantes += int(conn.execute(
                                f"SELECT COUNT(*) FROM {_tabla} WHERE archivo = ?", (nombre,)
                            ).fetchone()[0])
                        except Exception:
                            pass
                    if _restantes == 0:
                        with conn:
                            conn.execute("DELETE FROM archivo_mes_asignado WHERE archivo = ?", (nombre,))
                    st.success(f"Se eliminó la carga: {nombre}")
                    st.rerun()
            st.divider()


st.caption("Los pedidos, asistencias, prefacturas e historial se guardan de forma persistente en Supabase.")
