import os
import io
import re
import hmac
import json
import time
import calendar
from collections import deque
from datetime import date, datetime, timedelta
from flask import Flask, request, jsonify, render_template_string
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import text
import openpyxl

try:
    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    from googleapiclient.http import MediaIoBaseDownload
    HAS_GOOGLE_API = True
except ImportError:
    HAS_GOOGLE_API = False

app = Flask(__name__)

# Configuración PostgreSQL (auto-detecta psycopg2 o psycopg3)
db_url = os.environ.get("DATABASE_URL", "sqlite:///tms_flota.db")
if db_url.startswith("postgres://"):
    db_url = db_url.replace("postgres://", "postgresql://", 1)
if db_url.startswith("postgresql://"):
    try:
        import psycopg2  # noqa: F401
    except ImportError:
        try:
            import psycopg  # noqa: F401
            db_url = db_url.replace("postgresql://", "postgresql+psycopg://", 1)
        except ImportError:
            pass

app.config["SQLALCHEMY_DATABASE_URI"] = db_url
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
app.config["JSON_AS_ASCII"] = False

db = SQLAlchemy(app)

# ==============================================================================
# PARÁMETROS OPERACIONALES Y DE JORNADA
# ==============================================================================
MAX_CONDUCCION_DIA = 10.0       # Máximo 10,0 h conducción diaria
MAX_CONDUCCION_MES = 180.0      # Máximo 180,0 h conducción mensual
MAX_ESPERA_MES = 88.0           # Máximo 88,0 h espera mensual (separada de las 180 h)
TRAMO_CONTINUO_MAX = 5.0        # Máximo 5,0 h continuas sin descanso
DESCANSO_CADA_5H = 2.0          # Descanso mínimo obligatorio de 2,0 h cada 5,0 h conducidas
DESCANSO_POR_HORA = 0.4         # 24 minutos por cada hora conducida
MIN_DOMINGOS_LIBRES = 2         # Mínimo 2 domingos libres al mes

VALOR_VIATICO_DIA = 11000       # $11.000 CLP/día (descontado por día de ausencia)
VALOR_FERIADO_DIA = 40000       # $40.000 CLP/día trabajado en feriado

ESTADOS_AUSENCIA = ["Permiso", "Licencia Médica", "Vacaciones", "Taller", "Otro"]
AUSENCIA_NORMALIZADA = {
    "PERMISO": "Permiso",
    "PERMISO POR DUELO": "Permiso",
    "EXAMENES": "Permiso",
    "EXÁMENES": "Permiso",
    "LICENCIA": "Licencia Médica",
    "LICENCIA MEDICA": "Licencia Médica",
    "LICENCIA MÉDICA": "Licencia Médica",
    "LICENCIA - INDEFINIDA": "Licencia Médica",
    "VACACIONES": "Vacaciones",
    "TALLER": "Taller",
    "OTRO": "Otro",
}
ESTADOS_LIBRES = {
    "", "LIBRE", "L", "DESCANSO", "DESC", "FERIADO", "OFF",
    "SIN PROGRAMA", "SIN_REGISTRO", "DISPONIBLE SAN JAVIER", "DISPONIBLE"
}

CATEGORIAS_CONTINGENCIA = [
    "Permiso / Ausencia",
    "Mantención",
    "Avería en Ruta",
    "Pinchazo de Neumático",
    "Frenada Brusca",
    "Incidente / Seguridad",
    "Otro",
]

FERIADOS_CHILE = {
    "2026-01-01": "Año Nuevo",
    "2026-04-03": "Viernes Santo",
    "2026-04-04": "Sábado Santo",
    "2026-05-01": "Día Nacional del Trabajo",
    "2026-05-21": "Día de las Glorias Navales",
    "2026-06-21": "Día Nacional de los Pueblos Indígenas",
    "2026-06-29": "San Pedro y San Pablo",
    "2026-07-16": "Día de la Virgen del Carmen",
    "2026-08-15": "Asunción de la Virgen",
    "2026-09-18": "Independencia Nacional",
    "2026-09-19": "Día de las Glorias del Ejército",
    "2026-10-12": "Encuentro de Dos Mundos",
    "2026-10-31": "Día de las Iglesias Evangélicas",
    "2026-11-01": "Día de Todos los Santos",
    "2026-12-08": "Inmaculada Concepción",
    "2026-12-25": "Navidad",
    "2027-01-01": "Año Nuevo",
}

MESES_ES = {
    "ENE": 1, "ENERO": 1,
    "FEB": 2, "FEBRERO": 2,
    "MAR": 3, "MARZO": 3,
    "ABR": 4, "ABRIL": 4,
    "MAY": 5, "MAYO": 5,
    "JUN": 6, "JUNIO": 6,
    "JUL": 7, "JULIO": 7,
    "AGO": 8, "AGOSTO": 8,
    "SEP": 9, "SEPT": 9, "SEPTIEMBRE": 9, "SETIEMBRE": 9, "SEPTIEMPRE": 9,
    "OCT": 10, "OCTUBRE": 10,
    "NOV": 11, "NOVIEMBRE": 11, "NOVIEBRE": 11,
    "DIC": 12, "DICIEMBRE": 12,
}

# Glosario de siglas operacionales CMPC / Transportes Mimbral
GLOSARIO_ZONAS = {
    "SAI": "San Antonio",
    "STGO": "Santiago",
    "VALPO": "Valparaíso",
    "CMPC": "CMPC Maule",
    "MIMBRAL": "C.C. Mimbral (San Javier)",
    "SITIO": "Sitio Santiago",
    "SJ": "San Javier",
    "MAULE": "CMPC Maule",
    "CORONEL": "Coronel",
    "LOTA": "Lota",
    "TALCAHUANO": "Talcahuano",
}

NOMBRES_COMPLETOS_SEED = {
    "L. VERGARA": "Leonardo Vergara",
    "V. ORELLANA": "Víctor Miguel Orellana Rosales",
    "J. BENAVIDES": "José Benavides",
    "C. GONZALES": "Christian Alex González Yáñez",
    "C. GONZALEZ": "Christian Alex González Yáñez",
    "R. LUNA": "Rodrigo Luna",
    "D. ROMERO": "Daniel Romero",
    "C. BRAVO": "Carlos Bravo",
    "R. FAUNDEZ": "Raúl Hernán Faúndez Benavides",
    "M. RETAMAL": "Marcelo Retamal",
    "V. BAHAMONDES": "Víctor Bahamondes",
    "M. RODRIGUEZ": "Mario Andrés Rodríguez",
    "M. ARAVENA": "Mario Enrique Aravena López",
    "A. JAQUE": "Alejandro Jaque",
    "P. GAJARDO": "Patricio Gajardo",
    "C. QUIROZ": "Cristian Quiroz",
    "C. ROTTIER": "Carlos Rottier",
    "M. GONZALEZ": "Héctor Mauricio González Burgos",
    "J. ZAPATA": "José Ignacio González Zapata",
    "R. GONZALEZ": "Ramón González López",
    "L. SAEZ": "Luis Sáez",
    "R. RECABAL": "Roberto Recabal",
    "M. CACERES": "Marcelo Cáceres",
    "N. LARA": "Nicolás Lara",
    "G. NORAMBUENA": "Gonzalo Norambuena",
    "A. SALAZAR": "Andrés Salazar",
    "J. CARDENAS": "Juan Cárdenas",
    "M. PAZ": "Marcelo Paz",
    "J. LAGOS": "Jorge Lagos",
    "D. JELVEZ": "Daniel Jélvez",
    "A. VALDES": "Alejandro Valdés",
    "E. MORALES": "Eduardo Morales",
    "L. BECERRA": "Luis Becerra",
    "V. CID": "Víctor Cid",
}

LAST_SYNC_INFO = {"timestamp": None, "resumen": "Sin sincronización reciente"}

# ==============================================================================
# MODELOS POSTGRESQL
# ==============================================================================
class Chofer(db.Model):
    __tablename__ = "choferes"
    id = db.Column(db.Integer, primary_key=True)
    codigo = db.Column(db.String(32), default="")
    trio = db.Column(db.String(24), default="T01")
    nombre_corto = db.Column(db.String(120), nullable=False)
    nombre_completo = db.Column(db.String(180), default="")
    tracto = db.Column(db.String(32), default="PENDIENTE")
    semirremolque = db.Column(db.String(32), default="PENDIENTE")
    equipo = db.Column(db.String(32), default="CORTINA")
    tara = db.Column(db.Integer, default=0)
    telefono = db.Column(db.String(32), default="")
    estado = db.Column(db.String(32), default="Activo")
    observaciones = db.Column(db.Text, default="")

    @property
    def es_activo(self):
        return (self.estado or "").strip().lower() == "activo"

    @property
    def nombre_display(self):
        return formatear_nombre_completo(self.nombre_completo, self.nombre_corto)


class ProgramacionDiaria(db.Model):
    __tablename__ = "programacion_diaria"
    id = db.Column(db.Integer, primary_key=True)
    fecha = db.Column(db.Date, nullable=False)
    chofer_id = db.Column(db.Integer, db.ForeignKey("choferes.id"), nullable=False)
    estado_turno = db.Column(db.String(60), default="LIBRE")
    tipo_retorno = db.Column(db.String(80), default="")
    hora_presentacion = db.Column(db.String(60), default="")
    destino = db.Column(db.String(255), default="")
    ot = db.Column(db.String(60), default="")
    horas_conduccion = db.Column(db.Float, nullable=True)
    horas_espera = db.Column(db.Float, nullable=True)
    horas_descanso = db.Column(db.Float, nullable=True)
    max_tramo_continuo = db.Column(db.Float, nullable=True)
    observacion = db.Column(db.String(255), default="")
    # Columnas operacionales agregadas de forma no destructiva
    hora_descarga = db.Column(db.String(40), default="")
    zona_retorno = db.Column(db.String(60), default="")
    programado_manana = db.Column(db.String(180), default="")
    trazabilidad = db.Column(db.Text, default="")
    bono_feriado_aplicado = db.Column(db.Boolean, default=False)


class ParametrosLegales(db.Model):
    __tablename__ = "parametros_legales"
    id = db.Column(db.Integer, primary_key=True)
    meta_diaria = db.Column(db.Integer, default=15)
    hrs_carga = db.Column(db.Float, default=2.0)
    hrs_ida = db.Column(db.Float, default=5.0)
    hrs_descarga = db.Column(db.Float, default=2.0)
    hrs_vuelta = db.Column(db.Float, default=5.0)
    tope_ordinaria = db.Column(db.Float, default=180.0)
    tope_espera = db.Column(db.Float, default=88.0)
    min_domingos = db.Column(db.Integer, default=2)
    feriado_navidad = db.Column(db.Boolean, default=False)
    google_sheets_csv_url = db.Column(db.Text, default="")


class BitacoraContingencia(db.Model):
    __tablename__ = "bitacora_contingencia"
    id = db.Column(db.Integer, primary_key=True)
    fecha = db.Column(db.Date, nullable=False)
    tipo = db.Column(db.String(64), default="Permiso / Ausencia")
    chofer_afectado = db.Column(db.String(120), default="")
    unidad = db.Column(db.String(64), default="")
    solucion = db.Column(db.Text, default="")
    estado = db.Column(db.String(32), default="Abierto")
    observaciones = db.Column(db.Text, default="")


class FeriadoManual(db.Model):
    __tablename__ = "feriados_manuales"
    id = db.Column(db.Integer, primary_key=True)
    fecha = db.Column(db.String(10), nullable=False, unique=True)
    descripcion = db.Column(db.String(120), default="Feriado Operacional")
    activo = db.Column(db.Boolean, default=True)


def normalizar_texto(val: str) -> str:
    if not val:
        return ""
    s = str(val).upper().strip()
    s = (
        s.replace("Á", "A").replace("É", "E").replace("Í", "I")
         .replace("Ó", "O").replace("Ú", "U").replace("Ñ", "N")
    )
    return re.sub(r"\s+", " ", s)


def _title_case_es(texto: str) -> str:
    if not texto:
        return ""
    partes = re.split(r"(\s+)", texto.strip())
    res = []
    for p in partes:
        if not p.strip():
            res.append(p)
        elif p.upper() in ("DE", "DEL", "LA", "LAS", "LOS", "Y", "EX"):
            res.append(p.lower())
        else:
            res.append(p[0].upper() + p[1:].lower())
    out = "".join(res)
    return out[0].upper() + out[1:] if out else ""


def formatear_nombre_completo(nombre_completo: str, nombre_corto: str) -> str:
    nc = (nombre_completo or "").strip()
    ns = (nombre_corto or "").strip()
    if nc and not re.match(r"^[A-ZÁÉÍÓÚÑ]\.\s*", nc.upper()):
        return _title_case_es(nc)
    clave_seed = normalizar_texto(ns)
    if clave_seed in NOMBRES_COMPLETOS_SEED:
        return NOMBRES_COMPLETOS_SEED[clave_seed]
    if ns and not re.match(r"^[A-ZÁÉÍÓÚÑ]\.\s*", ns.upper()):
        return _title_case_es(ns)
    return _title_case_es(nc or ns)


def expandir_zona(val: str) -> str:
    if not val:
        return ""
    raw = str(val).strip()
    norm = normalizar_texto(raw)
    if norm in GLOSARIO_ZONAS:
        return GLOSARIO_ZONAS[norm]
    for k, v in GLOSARIO_ZONAS.items():
        if re.search(rf"\b{k}\b", norm):
            return v
    return _title_case_es(raw)


def expandir_glosario_ruta(texto: str) -> str:
    if not texto:
        return ""
    s = str(texto).strip()
    # Reemplazos de siglas operacionales exactas (respetando bordes de palabra)
    s = re.sub(r"\bCMPC(?:\s+MAULE)?\b", "CMPC Maule", s, flags=re.IGNORECASE)
    s = re.sub(r"\bSAI\b", "San Antonio", s, flags=re.IGNORECASE)
    s = re.sub(r"\bSTGO\b", "Santiago", s, flags=re.IGNORECASE)
    s = re.sub(r"\bVALPO\b", "Valparaíso", s, flags=re.IGNORECASE)
    s = re.sub(r"\bMIMBRAL\b", "C.C. Mimbral (San Javier)", s, flags=re.IGNORECASE)
    s = re.sub(r"\bSITIO\b", "Sitio Santiago", s, flags=re.IGNORECASE)
    return re.sub(r"\s+", " ", s).strip()


def formatear_hora_celda(val) -> str:
    if val is None:
        return ""
    if isinstance(val, datetime):
        return val.strftime("%H:%M")
    if hasattr(val, "strftime") and not isinstance(val, date):
        return val.strftime("%H:%M")
    if isinstance(val, (int, float)):
        # Serial numérico de hora en Excel (fracción del día entre 0 y 1)
        if 0 < float(val) < 1.0:
            total_min = int(round(float(val) * 24 * 60))
            hh = (total_min // 60) % 24
            mm = total_min % 60
            return f"{hh:02d}:{mm:02d}"
        return ""
    txt = str(val).strip()
    if not txt or txt.upper() in ("NONE", "NAN", "-"):
        return ""
    m_hm = re.search(r"(\d{1,2}:\d{2})", txt)
    if m_hm:
        m_dia = re.search(r"(LUNES|MARTES|MIERCOLES|MIÉRCOLES|JUEVES|VIERNES|SABADO|SÁBADO|DOMINGO)", txt.upper())
        if m_dia:
            return f"{_title_case_es(m_dia.group(1))} {m_hm.group(1)}"
        return m_hm.group(1)
    m_am = re.search(r"\b(\d{1,2})\s*(AM|PM|HRS|H)\b", txt.upper())
    if m_am:
        return f"{int(m_am.group(1)):02d}:00"
    return txt[:38]


def extraer_hora_texto(texto: str) -> str:
    if not texto:
        return ""
    m = re.search(r"\b(\d{1,2}:\d{2})\b", str(texto))
    if m:
        return m.group(1)
    m2 = re.search(r"\b(\d{1,2})\s*(?:AM|PM|HRS)\b", str(texto).upper())
    if m2:
        return f"{int(m2.group(1)):02d}:00"
    return ""


def init_db():
    try:
        db.create_all()
    except Exception:
        db.session.rollback()
    if "postgresql" in app.config["SQLALCHEMY_DATABASE_URI"]:
        alter_stmts = [
            "ALTER TABLE programacion_diaria ADD COLUMN IF NOT EXISTS ot VARCHAR(40) DEFAULT ''",
            "ALTER TABLE programacion_diaria ADD COLUMN IF NOT EXISTS horas_conduccion DOUBLE PRECISION",
            "ALTER TABLE programacion_diaria ADD COLUMN IF NOT EXISTS horas_espera DOUBLE PRECISION",
            "ALTER TABLE programacion_diaria ADD COLUMN IF NOT EXISTS horas_descanso DOUBLE PRECISION",
            "ALTER TABLE programacion_diaria ADD COLUMN IF NOT EXISTS max_tramo_continuo DOUBLE PRECISION",
            "ALTER TABLE programacion_diaria ADD COLUMN IF NOT EXISTS observacion VARCHAR(255) DEFAULT ''",
            "ALTER TABLE programacion_diaria ADD COLUMN IF NOT EXISTS hora_descarga VARCHAR(60) DEFAULT ''",
            "ALTER TABLE programacion_diaria ADD COLUMN IF NOT EXISTS zona_retorno VARCHAR(80) DEFAULT ''",
            "ALTER TABLE programacion_diaria ADD COLUMN IF NOT EXISTS programado_manana VARCHAR(255) DEFAULT ''",
            "ALTER TABLE programacion_diaria ADD COLUMN IF NOT EXISTS trazabilidad TEXT DEFAULT ''",
            "ALTER TABLE programacion_diaria ALTER COLUMN estado_turno TYPE VARCHAR(60)",
            "ALTER TABLE programacion_diaria ALTER COLUMN tipo_retorno TYPE VARCHAR(80)",
            "ALTER TABLE programacion_diaria ALTER COLUMN hora_presentacion TYPE VARCHAR(60)",
            "ALTER TABLE programacion_diaria ALTER COLUMN destino TYPE VARCHAR(255)",
            "ALTER TABLE programacion_diaria ALTER COLUMN ot TYPE VARCHAR(60)",
            "ALTER TABLE programacion_diaria ALTER COLUMN hora_descarga TYPE VARCHAR(60)",
            "ALTER TABLE programacion_diaria ALTER COLUMN zona_retorno TYPE VARCHAR(80)",
            "ALTER TABLE programacion_diaria ALTER COLUMN programado_manana TYPE VARCHAR(255)",
            "ALTER TABLE programacion_diaria ADD COLUMN IF NOT EXISTS bono_feriado_aplicado BOOLEAN DEFAULT FALSE",
        ]
        for stmt in alter_stmts:
            try:
                db.session.execute(text(stmt))
                db.session.commit()
            except Exception:
                db.session.rollback()

    try:
        actualizados_nombres = 0
        for ch in Chofer.query.all():
            nc_act = (ch.nombre_completo or "").strip()
            if not nc_act or re.match(r"^[A-ZÁÉÍÓÚÑ]\.\s*", nc_act.upper()):
                clave = normalizar_texto(ch.nombre_corto)
                if clave in NOMBRES_COMPLETOS_SEED:
                    ch.nombre_completo = NOMBRES_COMPLETOS_SEED[clave]
                    actualizados_nombres += 1
        if actualizados_nombres:
            db.session.commit()
    except Exception:
        db.session.rollback()

    param = ParametrosLegales.query.first()
    if not param:
        param = ParametrosLegales(
            meta_diaria=15,
            hrs_carga=2.0,
            hrs_ida=5.0,
            hrs_descarga=2.0,
            hrs_vuelta=5.0,
            tope_ordinaria=MAX_CONDUCCION_MES,
            tope_espera=MAX_ESPERA_MES,
            min_domingos=MIN_DOMINGOS_LIBRES,
            feriado_navidad=False,
        )
        db.session.add(param)
        db.session.commit()


# ==============================================================================
# HELPERS DE FECHAS DD-MM-YYYY Y GOOGLE DRIVE JSON
# ==============================================================================
def cargar_credenciales_json():
    raw_json = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
    if raw_json:
        return json.loads(raw_json)
    b64_json = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON_B64", "").strip()
    if b64_json:
        import base64
        return json.loads(base64.b64decode(b64_json).decode("utf-8"))
    ruta = os.environ.get("GOOGLE_APPLICATION_CREDENTIALS", "/app/credentials/service_account.json")
    if ruta and os.path.exists(ruta):
        with open(ruta, "r", encoding="utf-8") as f:
            return json.load(f)
    return None


def construir_servicio_drive_readonly():
    if not HAS_GOOGLE_API:
        raise RuntimeError("Faltan paquetes google-api-python-client o google-auth.")
    info = cargar_credenciales_json()
    if not info:
        raise RuntimeError("Configure GOOGLE_SERVICE_ACCOUNT_JSON en Coolify.")
    creds = service_account.Credentials.from_service_account_info(
        info, scopes=["https://www.googleapis.com/auth/drive.readonly"]
    )
    return build("drive", "v3", credentials=creds, cache_discovery=False)


def normalizar_patente(val: str) -> str:
    if not val:
        return ""
    return re.sub(r"[^A-Z0-9]", "", normalizar_texto(val))


def limpiar_ot(val) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    if not s or s.upper() in ("NONE", "NAN", "NULL", "-"):
        return ""
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".", 1)[0]
    return s


def es_codigo_zona_o_destino(patente_norm: str) -> bool:
    if not patente_norm:
        return True
    return bool(re.fullmatch(r"(?:CMPC|CMCP|DYC|STGO|VALPO|SAI|MAULE|CORONEL|LOTA|VI|RUTA|RET|SITIO)\d{1,3}", patente_norm))


def formatear_fecha_cl(fecha_iso: str) -> str:
    if not fecha_iso:
        return ""
    m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", str(fecha_iso).strip())
    if m:
        return f"{m.group(3)}-{m.group(2)}-{m.group(1)}"
    return str(fecha_iso)


def parsear_fecha_iso(val, default_year: int = 2026):
    if isinstance(val, datetime):
        return val.date().isoformat()
    if isinstance(val, date):
        return val.isoformat()
    if not val:
        return ""
    txt = str(val).strip()
    m = re.search(r"\b(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})\b", txt)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if y < 100:
            y += 2000
        if 1 <= mo <= 12 and 1 <= d <= 31:
            return f"{y:04d}-{mo:02d}-{d:02d}"
    m = re.search(r"\b(\d{4})-(\d{2})-(\d{2})\b", txt)
    if m:
        return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    txt_norm = normalizar_texto(txt)
    m_mes_dia = re.search(r"\b(\d{1,2})\s+(?:DE\s+)?([A-Z]{3,11})(?:\s+(\d{4}))?\b", txt_norm)
    if m_mes_dia:
        d = int(m_mes_dia.group(1))
        mes_str = m_mes_dia.group(2)
        y = int(m_mes_dia.group(3)) if m_mes_dia.group(3) else default_year
        if mes_str in MESES_ES and 1 <= d <= 31:
            return f"{y:04d}-{MESES_ES[mes_str]:02d}-{d:02d}"
    m_dia_mes = re.search(r"\b([A-Z]{3,11})\s+(\d{1,2})(?:\s+(\d{4}))?\b", txt_norm)
    if m_dia_mes:
        mes_str = m_dia_mes.group(1)
        d = int(m_dia_mes.group(2))
        y = int(m_dia_mes.group(3)) if m_dia_mes.group(3) else default_year
        if mes_str in MESES_ES and 1 <= d <= 31:
            return f"{y:04d}-{MESES_ES[mes_str]:02d}-{d:02d}"
    return ""


def extraer_fecha_hoja(titulo_hoja: str, year: int, month: int):
    if not titulo_hoja:
        return ""
    f_directa = parsear_fecha_iso(titulo_hoja, default_year=year)
    if f_directa:
        return f_directa
    t_norm = normalizar_texto(titulo_hoja)
    m_dm = re.search(r"\b(\d{1,2})[-/.](\d{1,2})\b", t_norm)
    if m_dm:
        d, mo = int(m_dm.group(1)), int(m_dm.group(2))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            return f"{year:04d}-{mo:02d}-{d:02d}"
    for nom_mes, num_mes in MESES_ES.items():
        if re.search(rf"\b{nom_mes}\b", t_norm):
            m_d = re.search(r"\b(\d{1,2})\b", t_norm)
            dia = int(m_d.group(1)) if m_d and 1 <= int(m_d.group(1)) <= 31 else 1
            return f"{year:04d}-{num_mes:02d}-{dia:02d}"
    m_solo_dia = re.search(r"\b(?:LUNES|MARTES|MIERCOLES|JUEVES|VIERNES|SABADO|DOMINGO)\s+(\d{1,2})\b", t_norm)
    if m_solo_dia:
        d_num = int(m_solo_dia.group(1))
        max_d = calendar.monthrange(year, month)[1]
        if 1 <= d_num <= max_d:
            return f"{year:04d}-{month:02d}-{d_num:02d}"
    return ""


def _buscar_archivo_drive(service, nombre_archivo: str, file_id_env: str = ""):
    env_id = os.environ.get(file_id_env, "").strip() if file_id_env else ""
    if env_id:
        return service.files().get(fileId=env_id, fields="id,name,mimeType,modifiedTime").execute()
    q = f"name = '{nombre_archivo}' and trashed = false"
    res = service.files().list(q=q, pageSize=10, fields="files(id,name,mimeType,modifiedTime)").execute()
    files = res.get("files", [])
    if files:
        return files[0]
    raise FileNotFoundError(f"No se encontró '{nombre_archivo}' en Google Drive.")


def _descargar_xlsx_bytes(service, file_meta: dict) -> bytes:
    fid = file_meta["id"]
    mime = file_meta.get("mimeType", "")
    if mime == "application/vnd.google-apps.spreadsheet":
        request_dl = service.files().export_media(
            fileId=fid,
            mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    else:
        request_dl = service.files().get_media(fileId=fid)
    buf = io.BytesIO()
    downloader = MediaIoBaseDownload(buf, request_dl)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    return buf.getvalue()


def _resolver_chofer_exacto(c_norm: str, choferes_db):
    """
    Resuelve choferes en formatos 'M.Rodriguez', 'M. RODRIGUEZ', 'C.Rottier',
    'Mario Andres Rodriguez Lefipan', 'J. ZAPATA', etc., preservando iniciales de 1 letra
    y evitando colisiones entre homónimos (ej. múltiples González).
    """
    if not c_norm:
        return None
    c_limpio = re.sub(r"\(.*?\)", " ", c_norm).strip()
    partes_raw = [t for t in re.split(r"[\s.\-/]+", c_limpio) if t]
    if not partes_raw:
        return None

    palabras_busq = [t for t in partes_raw if len(t) > 1]
    if not palabras_busq:
        return None
    inicial_busq = partes_raw[0][0]

    # Variantes ortográficas frecuentes de apellidos (ej. GONZALES vs GONZALEZ, JELVES vs JELVEZ)
    def norm_ap(s):
        return s.replace("Z", "S")

    palabras_busq_s = {norm_ap(p) for p in palabras_busq}

    mejor = None
    mejor_score = 0

    for ch in choferes_db:
        n_db = normalizar_texto(ch.nombre_corto)
        nc_db = normalizar_texto(ch.nombre_completo)
        if not n_db and not nc_db:
            continue
        if c_limpio == n_db or (nc_db and c_limpio == nc_db):
            return ch

        partes_corto = [t for t in re.split(r"[\s.\-/]+", n_db) if t]
        partes_comp = [t for t in re.split(r"[\s.\-/]+", nc_db) if t] if nc_db else []

        palabras_corto = [t for t in partes_corto if len(t) > 1]
        palabras_comp = [t for t in partes_comp if len(t) > 1]

        inicial_db = partes_corto[0][0] if partes_corto else (partes_comp[0][0] if partes_comp else "")
        inicial_comp = partes_comp[0][0] if partes_comp else inicial_db

        # Apellido principal de nombre_corto (última palabra) y apellidos de nombre_completo
        ap_corto = norm_ap(palabras_corto[-1]) if palabras_corto else ""
        aps_comp = {norm_ap(p) for p in palabras_comp[1:]} if len(palabras_comp) >= 2 else set()

        match_ap_corto = bool(ap_corto and ap_corto in palabras_busq_s)
        match_ap_comp = bool(aps_comp and (aps_comp & palabras_busq_s))

        if not match_ap_corto and not match_ap_comp:
            continue

        coincide_inicial = (
            (inicial_db and inicial_busq == inicial_db)
            or (inicial_comp and inicial_busq == inicial_comp)
            or any(p.startswith(inicial_db) and len(p) > 2 for p in palabras_busq if inicial_db)
        )

        # Si el apellido es muy común (ej. GONZALEZ), exigir coincidencia de inicial o segundo apellido
        es_comun = "GONZALES" in palabras_busq_s or "RODRIGUES" in palabras_busq_s or "MORALES" in palabras_busq_s
        match_dos_palabras = len(palabras_busq_s & {norm_ap(p) for p in (palabras_comp or palabras_corto)}) >= 2

        if not coincide_inicial and not match_dos_palabras:
            continue
        if es_comun and not coincide_inicial and not match_dos_palabras:
            continue

        score = (3 if match_ap_corto else 2) + (2 if coincide_inicial else 0) + (2 if match_dos_palabras else 0)
        if score > mejor_score:
            mejor_score = score
            mejor = ch

    return mejor


def _clasificar_retorno(detalle_col_g: str, en_por_descargar: bool):
    """
    Diferencia claramente entre Retorno con Carga, Retorno Vacío y Por Descargar
    según la columna G de la planilla CMPC.
    """
    txt = str(detalle_col_g or "").strip()
    norm = normalizar_texto(txt)
    if en_por_descargar:
        return ("POR DESCARGAR", expandir_glosario_ruta(txt))
    if any(k in norm for k in ("VACIO", "SIN CARGA", "RETORNA VACIO", "RET VACIO")):
        return ("RETORNO VACÍO", expandir_glosario_ruta(txt))
    if txt:
        return ("RETORNO CON CARGA", expandir_glosario_ruta(txt))
    return ("RETORNO", "")


def parsear_cmpc_operacional(xlsx_bytes: bytes, year: int, month: int):
    """
    Parser estructurado para la planilla diaria CMPC (fuente principal):
    - Cols A–D: DISPONIBILIZADOS (Viajando Hoy) y DISPONIBLE/DISPONIBLES (San Javier sin carga CMPC),
      más cabecera de ausencias (Licencia, Permiso, Exámenes).
    - Cols E–H: Retornos (E=hora descarga, F=conductor, G=con carga / vacío, H=zona STGO/VALPO/SAI)
      y POR DESCARGAR.
    - Col J (índice 9): Viajes programados para el día siguiente.
    Incluye 2 días de margen antes/después del mes para armar trazabilidad entre hojas (ej. 30 Nov -> 1 Dic -> 2 Dic).
    """
    t0 = time.monotonic()
    max_segundos = 24.0
    max_filas_por_hoja = 600

    num_dias = calendar.monthrange(year, month)[1]
    rango_ini = date(year, month, 1) - timedelta(days=2)
    rango_fin = date(year, month, num_dias) + timedelta(days=2)

    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), read_only=True, data_only=True)
    registros = []
    viajes_manana_por_fecha = {}  # fecha_hoy_iso -> list of strings from Col J

    try:
        for ws in wb.worksheets:
            if time.monotonic() - t0 > max_segundos:
                break
            fecha_hoja = extraer_fecha_hoja(ws.title, year, month)
            if not fecha_hoja:
                continue
            try:
                f_dt = date.fromisoformat(fecha_hoja)
            except ValueError:
                continue
            if not (rango_ini <= f_dt <= rango_fin):
                continue

            sec_izq = "CABECERA"
            sec_der = "RETORNOS"
            filas_vistas = 0

            for row in ws.iter_rows(values_only=True):
                filas_vistas += 1
                if filas_vistas > max_filas_por_hoja:
                    break
                if not row or all(v is None or str(v).strip() == "" for v in row):
                    continue

                def celda(idx):
                    return row[idx] if idx < len(row) and row[idx] is not None else ""

                col_a = str(celda(0)).strip()
                col_b = str(celda(1)).strip()
                col_c = str(celda(2)).strip()
                col_d = str(celda(3)).strip()
                col_e = str(celda(4)).strip()
                col_f = str(celda(5)).strip()
                col_g = str(celda(6)).strip()
                col_h = str(celda(7)).strip()
                col_j = str(celda(9)).strip()

                a_norm = normalizar_texto(col_a)
                b_norm = normalizar_texto(col_b)
                e_norm = normalizar_texto(col_e)
                f_norm = normalizar_texto(col_f)

                # Detectar cambios de sección en Bloque Izquierdo (Cols A-D)
                # IMPORTANTE: DISPONIBILIZADOS (viajando hoy) vs DISPONIBLES (sin carga en San Javier)
                # están en la misma columna B; se diferencian por el encabezado de bloque.
                es_hdr_disponibilizados = (
                    "DISPONIBILIZADO" in b_norm or "DISPONIBILIZADO" in a_norm
                    or b_norm in ("PROGRAMA", "PROGRAMACION", "PROGRAMADOS", "VIAJANDO")
                )
                es_hdr_disponibles = (
                    not es_hdr_disponibilizados
                    and (
                        ("DISPONIBLE" in b_norm and len(b_norm) <= 32)
                        or ("DISPONIBLE" in a_norm and len(a_norm) <= 32)
                    )
                )
                if es_hdr_disponibilizados:
                    sec_izq = "DISPONIBILIZADOS"
                    continue
                if es_hdr_disponibles:
                    sec_izq = "DISPONIBLES"
                    continue

                # Detectar cambios de sección en Bloque Derecho (Cols E-H)
                if "POR DESCARGAR" in e_norm or "POR DESCARGAR" in f_norm:
                    sec_der = "POR_DESCARGAR"
                elif "RETORNO" in e_norm or "DESCARGADO" in e_norm or "HORA DESCARGA" in e_norm:
                    sec_der = "RETORNOS"

                # 1) Bloque Izquierdo: Ausencias en Cabecera, Viajando Hoy (Disponibilizados) o Disponibles San Javier
                if col_b and b_norm not in ("CONDUCTOR", "CHOFER", "DISPONIBILIZADOS", "DISPONIBLE", "DISPONIBLES", "PROGRAMA"):
                    aus_cab = normalizar_ausencia(col_a) or normalizar_ausencia(col_c)
                    if sec_izq == "CABECERA" and aus_cab:
                        registros.append({
                            "fuente": "CMPC",
                            "hoja": ws.title,
                            "fecha": fecha_hoja,
                            "bloque": "AUSENCIA",
                            "estado_op": aus_cab,
                            "conductor_raw": col_b,
                            "conductor_norm": b_norm,
                            "hora_descarga": "",
                            "hora_presentacion": "",
                            "destino": expandir_glosario_ruta(col_c or col_a),
                            "ot": limpiar_ot(col_d),
                            "tipo_retorno": "",
                            "zona_retorno": "",
                            "patente": "",
                        })
                    elif sec_izq == "DISPONIBILIZADOS":
                        registros.append({
                            "fuente": "CMPC",
                            "hoja": ws.title,
                            "fecha": fecha_hoja,
                            "bloque": "VIAJANDO_HOY",
                            "estado_op": "VIAJANDO HOY",
                            "conductor_raw": col_b,
                            "conductor_norm": b_norm,
                            "hora_descarga": formatear_hora_celda(celda(0)),
                            "hora_presentacion": extraer_hora_texto(col_c),
                            "destino": expandir_glosario_ruta(col_c),
                            "ot": limpiar_ot(col_d),
                            "tipo_retorno": "",
                            "zona_retorno": "",
                            "patente": "",
                        })
                    elif sec_izq == "DISPONIBLES":
                        registros.append({
                            "fuente": "CMPC",
                            "hoja": ws.title,
                            "fecha": fecha_hoja,
                            "bloque": "DISPONIBLE_SJ",
                            "estado_op": "DISPONIBLE SAN JAVIER",
                            "conductor_raw": col_b,
                            "conductor_norm": b_norm,
                            "hora_descarga": formatear_hora_celda(celda(0)),
                            "hora_presentacion": extraer_hora_texto(col_c),
                            "destino": (f"Orden #{col_c.split('.')[0]}" if re.fullmatch(r"\d+(?:\.0+)?", col_c) else expandir_glosario_ruta(col_c)) if col_c else "San Javier (Sin carga CMPC)",
                            "ot": limpiar_ot(col_d),
                            "tipo_retorno": "",
                            "zona_retorno": "San Javier",
                            "patente": "",
                        })

                # 2) Bloque Derecho: Retornos (Con Carga / Vacío) y Por Descargar (Cols E-H)
                if col_f and f_norm not in ("CONDUCTOR", "CHOFER", "POR DESCARGAR", "RETORNOS", "RETORNO"):
                    tipo_ret, detalle_ret = _clasificar_retorno(col_g, sec_der == "POR_DESCARGAR")
                    zona_exp = expandir_zona(col_h)
                    registros.append({
                        "fuente": "CMPC",
                        "hoja": ws.title,
                        "fecha": fecha_hoja,
                        "bloque": "POR_DESCARGAR" if sec_der == "POR_DESCARGAR" else "RETORNO",
                        "estado_op": tipo_ret,
                        "conductor_raw": col_f,
                        "conductor_norm": f_norm,
                        "hora_descarga": formatear_hora_celda(celda(4)),
                        "hora_presentacion": "",
                        "destino": detalle_ret,
                        "ot": "",
                        "tipo_retorno": tipo_ret,
                        "zona_retorno": zona_exp,
                        "patente": "",
                    })

                # 3) Columna J: Viajes programados para el día de mañana
                if col_j and normalizar_texto(col_j) not in ("MANANA", "MAÑANA", "PROGRAMA MANANA", "PROGRAMACION"):
                    viajes_manana_por_fecha.setdefault(fecha_hoja, []).append(expandir_glosario_ruta(col_j))
    finally:
        try:
            wb.close()
        except Exception:
            pass

    return registros, viajes_manana_por_fecha


def parsear_coordinacion_cmcp(xlsx_bytes: bytes, year: int, month: int):
    """
    Respaldo: lee COORDINACION_CMCP.xlsx en streaming para cruzar patentes, OTs y nombres completos.
    """
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), read_only=True, data_only=True)
    registros = []
    prefijo = f"{year}-{month:02d}-"

    try:
        for ws in wb.worksheets:
            fecha_hoja = extraer_fecha_hoja(ws.title, year, month)
            fecha_bloque = fecha_hoja
            col_map = {}

            for row in ws.iter_rows(values_only=True):
                if not row or all(v is None or str(v).strip() == "" for v in row):
                    continue

                line_txt = " ".join(str(v) for v in row if v is not None).upper()
                f_detectada = parsear_fecha_iso(line_txt, default_year=year)
                if f_detectada and ("NRO" in line_txt or "OT" in line_txt or len([x for x in row if x is not None]) <= 4):
                    fecha_bloque = f_detectada

                celdas_norm = [normalizar_texto(str(v)) if v is not None else "" for v in row]
                if any(k in celdas_norm for k in ("CONDUCTOR", "CHOFER")) and any(k in celdas_norm for k in ("TRACTO", "PATENTE", "OT")):
                    col_map = {}
                    for idx, h in enumerate(celdas_norm):
                        if h in ("CONDUCTOR", "CHOFER", "NOMBRE"):
                            col_map["conductor"] = idx
                        elif h in ("TRACTO", "PATENTE", "PATENTE TRACTO", "UNIDAD"):
                            col_map["tracto"] = idx
                        elif h in ("REMOLQUE", "SEMIRREMOLQUE", "PATENTE REMOLQUE"):
                            col_map["remolque"] = idx
                        elif h in ("OT", "N OT", "ORDEN", "PLANILLA"):
                            col_map["ot"] = idx
                        elif h in ("DESTINO",):
                            col_map["destino"] = idx
                        elif "FECHA" in h:
                            col_map.setdefault("fecha", idx)
                    continue

                if not col_map:
                    continue

                cond_raw = row[col_map["conductor"]] if "conductor" in col_map and col_map["conductor"] < len(row) else ""
                if not cond_raw or normalizar_texto(str(cond_raw)) in ("CONDUCTOR", "CHOFER", "TOTAL", ""):
                    continue

                tracto_raw = row[col_map["tracto"]] if "tracto" in col_map and col_map["tracto"] < len(row) else ""
                ot_raw = row[col_map["ot"]] if "ot" in col_map and col_map["ot"] < len(row) else ""
                dest_raw = row[col_map["destino"]] if "destino" in col_map and col_map["destino"] < len(row) else ""
                f_celda = ""
                if "fecha" in col_map and col_map["fecha"] < len(row):
                    f_celda = parsear_fecha_iso(row[col_map["fecha"]], default_year=year)

                fecha_iso = f_celda or fecha_bloque or fecha_hoja
                if not fecha_iso or not fecha_iso.startswith(prefijo):
                    continue

                pat_norm = normalizar_patente(str(tracto_raw))
                if es_codigo_zona_o_destino(pat_norm):
                    pat_norm = ""

                registros.append({
                    "fuente": "COORDINACION_CMCP",
                    "hoja": ws.title,
                    "fecha": fecha_iso,
                    "conductor_raw": str(cond_raw).strip(),
                    "conductor_norm": normalizar_texto(str(cond_raw)),
                    "patente": pat_norm,
                    "ot": limpiar_ot(ot_raw),
                    "destino": expandir_glosario_ruta(str(dest_raw).strip()) if dest_raw is not None else "",
                })
    finally:
        wb.close()

    return registros


def auditar_y_cruzar_drive(choferes_db, progs_db, year: int, month: int, persistir: bool = True):
    """
    Fuente principal: CMPC (hojas diarias con Cols A-D, E-H, J y hoja siguiente).
    Respaldo: COORDINACION_CMCP.xlsx (patentes, OTs y nombres completos).
    Arma trazabilidad unida entre hojas (día previo -> hoy -> mañana) y guarda en PostgreSQL.
    """
    service = construir_servicio_drive_readonly()
    meta_cmpc = _buscar_archivo_drive(service, "CMPC", "DRIVE_FILE_ID_CMPC")
    bytes_cmpc = _descargar_xlsx_bytes(service, meta_cmpc)
    recs_cmpc, col_j_por_fecha = parsear_cmpc_operacional(bytes_cmpc, year, month)

    recs_coord = []
    meta_coord = {"name": "COORDINACION_CMCP.xlsx", "modifiedTime": ""}
    try:
        meta_coord = _buscar_archivo_drive(service, "COORDINACION_CMCP.xlsx", "DRIVE_FILE_ID_COORDINACION")
        bytes_coord = _descargar_xlsx_bytes(service, meta_coord)
        recs_coord = parsear_coordinacion_cmcp(bytes_coord, year, month)
    except Exception:
        pass

    por_patente = {}
    for ch in choferes_db:
        p_tr = normalizar_patente(ch.tracto)
        if p_tr and not es_codigo_zona_o_destino(p_tr) and p_tr != "PENDIENTE":
            por_patente[p_tr] = ch

    prog_index = {(p.chofer_id, p.fecha.isoformat()): p for p in progs_db}
    alertas_auditoria = []
    alertas_vistas = set()
    cruces_validados = []
    turnos_actualizados = 0

    def add_alerta(alerta_obj):
        sig = (alerta_obj["tipo"], alerta_obj["detalle"])
        if sig not in alertas_vistas:
            alertas_vistas.add(sig)
            alertas_auditoria.append(alerta_obj)

    # 1) Agrupar eventos de CMPC por (chofer_id, fecha_iso) para consolidar bloques izquierdo + derecho
    eventos_por_ch_fecha = {}
    for rec in recs_cmpc:
        ch = _resolver_chofer_exacto(rec["conductor_norm"], choferes_db)
        if not ch:
            continue
        key = (ch.id, rec["fecha"])
        eventos_por_ch_fecha.setdefault(key, []).append(rec)

    # 2) Enriquecer con COORDINACION_CMCP.xlsx (OTs, nombres completos y auditoría de patentes)
    ot_por_ch_fecha = {}
    ots_vistas = {}
    for rec in recs_coord:
        fecha_iso = rec["fecha"]
        fecha_cl = formatear_fecha_cl(fecha_iso)
        pat = rec["patente"]
        c_norm = rec["conductor_norm"]

        ch_by_name = _resolver_chofer_exacto(c_norm, choferes_db)
        ch_by_pat = por_patente.get(pat) if pat else None

        if persistir and ch_by_name and len(rec["conductor_raw"].split()) >= 2 and not re.match(r"^[A-Z]\.", rec["conductor_raw"].upper()):
            nc_act = (ch_by_name.nombre_completo or "").strip()
            if not nc_act or re.match(r"^[A-Z]\.", nc_act.upper()):
                ch_by_name.nombre_completo = _title_case_es(rec["conductor_raw"])

        if ch_by_name and ch_by_pat and ch_by_name.id != ch_by_pat.id:
            pat_db = normalizar_patente(ch_by_name.tracto)
            if pat_db and pat_db != pat:
                add_alerta({
                    "nivel": "CRITICA",
                    "categoria": "Flota y Patentes",
                    "tipo": "CRUCE_CHOFER_PATENTE",
                    "fecha": fecha_cl,
                    "fuente": "COORDINACION_CMCP",
                    "detalle": f"{fecha_cl} ({rec['hoja']}): '{_title_case_es(rec['conductor_raw'])}' tiene {ch_by_name.tracto} en TMS, pero figura con {pat} ({ch_by_pat.nombre_display}).",
                })

        ot_val = rec["ot"]
        if ot_val:
            clave_ot = (ot_val, fecha_iso)
            if clave_ot in ots_vistas and ots_vistas[clave_ot] != (c_norm, pat):
                add_alerta({
                    "nivel": "CRITICA",
                    "categoria": "Coordinación y OTs",
                    "tipo": "OT_DUPLICADA",
                    "fecha": fecha_cl,
                    "fuente": "COORDINACION_CMCP",
                    "detalle": f"{fecha_cl} ({rec['hoja']}): OT {ot_val} duplicada con distintos datos ({_title_case_es(rec['conductor_raw'])} / {pat}).",
                })
            else:
                ots_vistas[clave_ot] = (c_norm, pat)

        ch_res = ch_by_name or ch_by_pat
        if ch_res and ot_val:
            ot_por_ch_fecha[(ch_res.id, fecha_iso)] = (ot_val, rec["destino"])

    # 3) Procesar cada (chofer, fecha) con trazabilidad unida (Ayer -> Hoy -> Mañana)
    chofer_por_id = {c.id: c for c in choferes_db}
    todas_llaves = sorted(set(eventos_por_ch_fecha.keys()) | set(ot_por_ch_fecha.keys()))

    for (ch_id, fecha_iso) in todas_llaves:
        ch = chofer_por_id[ch_id]
        evs = eventos_por_ch_fecha.get((ch_id, fecha_iso), [])
        ot_respaldo, dest_respaldo = ot_por_ch_fecha.get((ch_id, fecha_iso), ("", ""))

        # Determinar estado consolidado del día
        ev_aus = next((e for e in evs if e["bloque"] == "AUSENCIA"), None)
        ev_viaje = next((e for e in evs if e["bloque"] == "VIAJANDO_HOY"), None)
        ev_ret = next((e for e in evs if e["bloque"] in ("RETORNO", "POR_DESCARGAR")), None)
        ev_disp = next((e for e in evs if e["bloque"] == "DISPONIBLE_SJ"), None)

        if ev_aus:
            estado_final = ev_aus["estado_op"]
        elif ev_viaje:
            estado_final = "VIAJANDO HOY"
        elif ev_ret:
            estado_final = ev_ret["estado_op"]
        elif ev_disp:
            estado_final = "DISPONIBLE SAN JAVIER"
        else:
            estado_final = "VIAJANDO HOY"

        hora_desc = (ev_ret["hora_descarga"] if ev_ret and ev_ret["hora_descarga"] else
                     (ev_viaje["hora_descarga"] if ev_viaje and ev_viaje["hora_descarga"] else
                      (ev_disp["hora_descarga"] if ev_disp else "")))
        hora_pres = (ev_viaje.get("hora_presentacion", "") if ev_viaje else
                     (ev_disp.get("hora_presentacion", "") if ev_disp else ""))
        tipo_ret = ev_ret["tipo_retorno"] if ev_ret else ""
        zona_ret = ev_ret["zona_retorno"] if ev_ret else (ev_disp["zona_retorno"] if ev_disp else "")
        destino_final = (
            (ev_viaje["destino"] if ev_viaje and ev_viaje["destino"] else "")
            or (ev_ret["destino"] if ev_ret and ev_ret["destino"] else "")
            or (ev_disp["destino"] if ev_disp and ev_disp["destino"] else "")
            or dest_respaldo
        )
        ot_final = (ev_viaje["ot"] if ev_viaje and ev_viaje["ot"] else "") or ot_respaldo

        # Trazabilidad unida: revisar día previo (ej. 30 Nov) y día siguiente (ej. 2 Dic + Col J)
        f_dt = date.fromisoformat(fecha_iso)
        ayer_iso = (f_dt - timedelta(days=1)).isoformat()
        manana_iso = (f_dt + timedelta(days=1)).isoformat()

        pasos_traza = []
        evs_ayer = eventos_por_ch_fecha.get((ch_id, ayer_iso), [])
        ev_ayer_viaje = next((e for e in evs_ayer if e["bloque"] == "VIAJANDO_HOY"), None)
        if ev_ayer_viaje:
            pasos_traza.append(f"Salió {formatear_fecha_cl(ayer_iso)[:5]} ({ev_ayer_viaje['destino'] or 'CMPC Maule'})")
        if hora_desc:
            pasos_traza.append(f"Descargó {hora_desc}")
        if ev_viaje:
            pasos_traza.append(f"Viaja hoy: {ev_viaje['destino'] or 'Ruta CMPC'}")
        if ev_ret:
            if tipo_ret == "POR DESCARGAR":
                z_txt = f" en {zona_ret}" if zona_ret else ""
                pasos_traza.append(f"Por descargar{z_txt}: {ev_ret['destino'] or 'Sin detalle'}")
            else:
                z_txt = f" (desde {zona_ret})" if zona_ret else ""
                pasos_traza.append(f"{tipo_ret}{z_txt}: {ev_ret['destino'] or 'Sin detalle'}")
        if ev_disp:
            pasos_traza.append("Disponible San Javier")

        # Programado para mañana: hoja siguiente o coincidencia en Col J
        evs_manana = eventos_por_ch_fecha.get((ch_id, manana_iso), [])
        prog_manana_txt = ""
        ev_man_viaje = next((e for e in evs_manana if e["bloque"] == "VIAJANDO_HOY"), None)
        if ev_man_viaje:
            prog_manana_txt = f"{formatear_fecha_cl(manana_iso)[:5]}: {ev_man_viaje['destino'] or 'Programado CMPC'}"
        else:
            # Revisar si aparece el apellido en Col J del día actual
            ap_ch = normalizar_texto(ch.nombre_corto).split()[-1] if ch.nombre_corto else ""
            if ap_ch and len(ap_ch) > 2:
                for item_j in col_j_por_fecha.get(fecha_iso, []):
                    if ap_ch in normalizar_texto(item_j):
                        prog_manana_txt = f"Col J: {item_j}"
                        break

        traza_str = " → ".join(pasos_traza)

        # Guardar en PostgreSQL (sin sobrescribir ausencias manuales)
        prog_db = prog_index.get((ch_id, fecha_iso))
        est_db_up = (prog_db.estado_turno or "LIBRE").strip().upper() if prog_db else "SIN_REGISTRO"

        if est_db_up in ("PERMISO", "LICENCIA MEDICA", "LICENCIA MÉDICA", "VACACIONES", "TALLER") and estado_final not in ESTADOS_AUSENCIA and estado_final != "DISPONIBLE SAN JAVIER":
            add_alerta({
                "nivel": "CRITICA",
                "categoria": "Ausencias vs Ruta",
                "tipo": "TRABAJO_EN_AUSENCIA",
                "fecha": formatear_fecha_cl(fecha_iso),
                "fuente": "CMPC",
                "detalle": f"{formatear_fecha_cl(fecha_iso)}: {ch.nombre_display} figura con '{prog_db.estado_turno}' en TMS pero aparece en '{estado_final}'.",
            })
        elif persistir:
            en_camion_sync = estado_final in ("VIAJANDO HOY", "RETORNO CON CARGA", "RETORNO VACÍO", "RETORNO", "POR DESCARGAR")
            hc_def = 0.0 if not en_camion_sync else (5.0 if "RETORNO" in estado_final else 10.0)
            he_def = 0.0 if not en_camion_sync else (2.0 if "RETORNO" in estado_final else 4.0)
            hd_def = 0.0 if not en_camion_sync else (2.0 if "RETORNO" in estado_final else 4.0)

            if not prog_db:
                prog_db = ProgramacionDiaria(
                    chofer_id=ch_id,
                    fecha=f_dt,
                    estado_turno=estado_final,
                    tipo_retorno=tipo_ret[:60],
                    destino=destino_final[:160],
                    ot=ot_final[:40],
                    hora_descarga=hora_desc[:40],
                    hora_presentacion=hora_pres[:32],
                    zona_retorno=zona_ret[:60],
                    programado_manana=prog_manana_txt[:180],
                    trazabilidad=traza_str,
                    horas_conduccion=hc_def,
                    horas_espera=he_def,
                    horas_descanso=hd_def,
                    max_tramo_continuo=5.0 if en_camion_sync else 0.0,
                )
                db.session.add(prog_db)
                prog_index[(ch_id, fecha_iso)] = prog_db
            else:
                prog_db.estado_turno = estado_final
                prog_db.tipo_retorno = tipo_ret[:60]
                if destino_final:
                    prog_db.destino = destino_final[:160]
                if ot_final:
                    prog_db.ot = ot_final[:40]
                prog_db.hora_descarga = hora_desc[:40]
                if hora_pres:
                    prog_db.hora_presentacion = hora_pres[:32]
                prog_db.zona_retorno = zona_ret[:60]
                prog_db.programado_manana = prog_manana_txt[:180]
                prog_db.trazabilidad = traza_str
                if prog_db.horas_conduccion is None or (en_camion_sync and prog_db.horas_conduccion == 0):
                    prog_db.horas_conduccion = hc_def
                    prog_db.horas_espera = he_def
                    prog_db.horas_descanso = hd_def
                    prog_db.max_tramo_continuo = 5.0 if en_camion_sync else 0.0
            turnos_actualizados += 1

        if fecha_iso.startswith(f"{year}-{month:02d}-"):
            cruces_validados.append({
                "fecha": formatear_fecha_cl(fecha_iso),
                "fuente": "CMPC" if evs else "COORDINACION_CMCP",
                "hoja": evs[0]["hoja"] if evs else "",
                "chofer_tms": ch.nombre_display,
                "trio": ch.trio,
                "patente": ch.tracto or "PENDIENTE",
                "ot": ot_final,
                "destino": destino_final,
                "estado_tms": estado_final,
            })

    if persistir:
        db.session.commit()

    ahora_str = datetime.now().strftime("%d-%m-%Y %H:%M:%S")
    LAST_SYNC_INFO["timestamp"] = ahora_str
    LAST_SYNC_INFO["resumen"] = f"Actualizado {ahora_str} ({turnos_actualizados} turnos)"

    return {
        "status": "ok",
        "periodo": f"{month:02d}-{year}",
        "ultima_actualizacion": ahora_str,
        "archivos": {
            "cmpc": {"name": meta_cmpc.get("name"), "modifiedTime": meta_cmpc.get("modifiedTime"), "registros": len(recs_cmpc)},
            "coordinacion_cmcp": {"name": meta_coord.get("name"), "modifiedTime": meta_coord.get("modifiedTime"), "registros": len(recs_coord)},
        },
        "total_registros_leidos": len(recs_cmpc) + len(recs_coord),
        "turnos_actualizados": turnos_actualizados,
        "cruces_count": len(cruces_validados),
        "alertas_count": len(alertas_auditoria),
        "alertas": alertas_auditoria,
        "cruces": cruces_validados[:120],
    }


# ==============================================================================
# CÁLCULO OPERACIONAL Y DE JORNADA
# ==============================================================================
def normalizar_ausencia(estado_raw: str):
    if not estado_raw:
        return None
    clave = normalizar_texto(estado_raw)
    if clave in AUSENCIA_NORMALIZADA:
        return AUSENCIA_NORMALIZADA[clave]
    for k, v in AUSENCIA_NORMALIZADA.items():
        if k in clave:
            return v
    return None


def obtener_horas_turno(prog: ProgramacionDiaria, param: ParametrosLegales):
    est_raw = (prog.estado_turno or "LIBRE").strip()
    est_up = est_raw.upper()

    ausencia_cat = normalizar_ausencia(est_raw)
    if ausencia_cat:
        hc = float(prog.horas_conduccion or 0.0)
        he = float(prog.horas_espera or 0.0)
        hd = float(prog.horas_descanso or 0.0)
        mc = float(prog.max_tramo_continuo or hc)
        return (hc > 0, ausencia_cat, hc, he, hd, mc)

    if est_up in ESTADOS_LIBRES:
        return (False, None, 0.0, 0.0, 0.0, 0.0)

    if prog.horas_conduccion is not None:
        hc = float(prog.horas_conduccion)
        he = float(prog.horas_espera or 0.0)
        hd = float(prog.horas_descanso if prog.horas_descanso is not None else round(hc * DESCANSO_POR_HORA, 2))
        mc = float(prog.max_tramo_continuo if prog.max_tramo_continuo is not None else min(hc, 5.0))
        return (True, None, hc, he, hd, mc)

    hrs_ida = max(float(param.hrs_ida or 5.0), 5.0)
    hrs_vuelta = max(float(param.hrs_vuelta or 5.0), 5.0)
    hrs_carga = float(param.hrs_carga or 2.0)
    hrs_descarga = float(param.hrs_descarga or 2.0)

    if any(tok in est_up for tok in ("CARGA", "IDA", "SALIDA")):
        hc = min(hrs_ida, MAX_CONDUCCION_DIA)
        he = hrs_carga
        hd = round(hc * DESCANSO_POR_HORA, 2)
        mc = min(hc, 5.0)
    elif any(tok in est_up for tok in ("RETORNO", "VUELTA", "DESCARGA")):
        hc = min(hrs_vuelta, MAX_CONDUCCION_DIA)
        he = hrs_descarga
        hd = round(hc * DESCANSO_POR_HORA, 2)
        mc = min(hc, 5.0)
    else:
        hc = min(hrs_ida + hrs_vuelta, MAX_CONDUCCION_DIA)
        he = hrs_carga + hrs_descarga
        hd = round(hc * DESCANSO_POR_HORA, 2)
        mc = min(hc / 2.0, 5.0)

    return (True, None, round(hc, 2), round(he, 2), round(hd, 2), round(mc, 2))


def obtener_feriados_activos(year: int, month: int):
    prefijo = f"{year}-{month:02d}-"
    feriados = {f: desc for f, desc in FERIADOS_CHILE.items() if f.startswith(prefijo)}
    manuales = FeriadoManual.query.filter(
        FeriadoManual.fecha.like(f"{prefijo}%"),
        FeriadoManual.activo.is_(True)
    ).all()
    for m in manuales:
        feriados[m.fecha] = m.descripcion
    return feriados


def evaluar_conductor_mes(chofer: Chofer, year: int, month: int, prog_map: dict, feriados_mes: dict, param: ParametrosLegales):
    num_dias = calendar.monthrange(year, month)[1]
    domingos_mes = {
        date(year, month, d).isoformat()
        for d in range(1, num_dias + 1)
        if date(year, month, d).weekday() == 6
    }

    total_conduccion = 0.0
    total_espera = 0.0
    total_descanso = 0.0
    vueltas = 0
    dias_trabajados = 0
    dias_ausencia = 0
    desglose_ausencias = {k: 0 for k in ESTADOS_AUSENCIA}
    dias_feriados_trabajados = 0
    domingos_trabajados = set()
    alertas = []
    nombre_full = chofer.nombre_display

    tracto_val = (chofer.tracto or "PENDIENTE").strip().upper()
    semi_val = (chofer.semirremolque or "PENDIENTE").strip().upper()
    if chofer.es_activo and (tracto_val in ("", "PENDIENTE", "SIN ASIGNAR") or semi_val in ("", "PENDIENTE", "SIN ASIGNAR")):
        alertas.append({
            "nivel": "MEDIA",
            "categoria": "Flota y Patentes",
            "tipo": "PATENTE_PENDIENTE",
            "conductor": nombre_full,
            "trio": chofer.trio,
            "fecha": f"{month:02d}-{year}",
            "detalle": f"{nombre_full} ({chofer.trio}): patente tracto/semirremolque pendiente."
        })

    for d in range(1, num_dias + 1):
        f_str = date(year, month, d).isoformat()
        f_cl = formatear_fecha_cl(f_str)
        p = prog_map.get(f_str)
        if not p:
            continue

        en_camion, ausencia_cat, h_cond, h_esp, h_desc, max_cont = obtener_horas_turno(p, param)

        if ausencia_cat:
            dias_ausencia += 1
            desglose_ausencias[ausencia_cat] += 1
            if en_camion:
                alertas.append({
                    "nivel": "ALTA",
                    "categoria": "Ausencias vs Ruta",
                    "tipo": "AUSENCIA_CON_HORAS",
                    "conductor": nombre_full,
                    "trio": chofer.trio,
                    "fecha": f_cl,
                    "detalle": f"{nombre_full} ({chofer.trio}) tiene '{ausencia_cat}' el {f_cl} pero registra horas en camión."
                })
            continue

        if en_camion:
            dias_trabajados += 1
            est_up = (p.estado_turno or "").upper()
            if "RETORNO" not in est_up and "VUELTA" not in est_up:
                vueltas += 1
            total_conduccion += h_cond
            total_espera += h_esp
            total_descanso += h_desc

            es_dom_o_fer = (f_str in domingos_mes) or (f_str in feriados_mes)
            if f_str in domingos_mes:
                domingos_trabajados.add(f_str)
            if es_dom_o_fer and bool(getattr(p, "bono_feriado_aplicado", False)):
                dias_feriados_trabajados += 1

            if h_cond > MAX_CONDUCCION_DIA:
                alertas.append({
                    "nivel": "CRITICA",
                    "categoria": "Control de Jornada",
                    "tipo": "EXCESO_DIARIO_10H",
                    "conductor": nombre_full,
                    "trio": chofer.trio,
                    "fecha": f_cl,
                    "detalle": f"{nombre_full} ({chofer.trio}) condujo {h_cond:.1f} h el {f_cl} (tope diario 10,0 h)."
                })

            descanso_req = round(h_cond * DESCANSO_POR_HORA, 2)
            if max_cont > TRAMO_CONTINUO_MAX and h_desc < DESCANSO_CADA_5H:
                alertas.append({
                    "nivel": "ALTA",
                    "categoria": "Descansos Obligatorios",
                    "tipo": "DESCANSO_5H_INSUFICIENTE",
                    "conductor": nombre_full,
                    "trio": chofer.trio,
                    "fecha": f_cl,
                    "detalle": f"{nombre_full} ({chofer.trio}): {max_cont:.1f} h continuas el {f_cl} con {h_desc:.1f} h descanso (mín. 2,0 h cada 5 h)."
                })
            elif h_cond > 0 and (h_desc + 0.05) < descanso_req:
                alertas.append({
                    "nivel": "MEDIA",
                    "categoria": "Descansos Obligatorios",
                    "tipo": "DESCANSO_24MIN_INSUFICIENTE",
                    "conductor": nombre_full,
                    "trio": chofer.trio,
                    "fecha": f_cl,
                    "detalle": f"{nombre_full} ({chofer.trio}): {h_desc:.1f} h descanso el {f_cl}; requiere {descanso_req:.1f} h (24 min/h)."
                })

    domingos_libres = len(domingos_mes - domingos_trabajados)

    if round(total_conduccion, 2) > MAX_CONDUCCION_MES:
        alertas.append({
            "nivel": "CRITICA",
            "categoria": "Control de Jornada",
            "tipo": "EXCESO_MENSUAL_180H",
            "conductor": nombre_full,
            "trio": chofer.trio,
            "fecha": f"{month:02d}-{year}",
            "detalle": f"{nombre_full} ({chofer.trio}): {total_conduccion:.1f} h manejo (tope 180,0 h) | {domingos_libres} dom. libres."
        })

    if round(total_espera, 2) > MAX_ESPERA_MES:
        alertas.append({
            "nivel": "ALTA",
            "categoria": "Control de Jornada",
            "tipo": "EXCESO_ESPERA_88H",
            "conductor": nombre_full,
            "trio": chofer.trio,
            "fecha": f"{month:02d}-{year}",
            "detalle": f"{nombre_full} ({chofer.trio}): {total_espera:.1f} h espera (tope separado 88,0 h)."
        })

    if chofer.es_activo and domingos_libres < MIN_DOMINGOS_LIBRES:
        alertas.append({
            "nivel": "CRITICA",
            "categoria": "Descansos Obligatorios",
            "tipo": "DOMINGOS_INSUFICIENTES",
            "conductor": nombre_full,
            "trio": chofer.trio,
            "fecha": f"{month:02d}-{year}",
            "detalle": f"{nombre_full} ({chofer.trio}): solo {domingos_libres} domingo(s) libre(s) en el mes (mínimo 2)."
        })

    viatico_pagar = dias_trabajados * VALOR_VIATICO_DIA
    viatico_descontado = dias_ausencia * VALOR_VIATICO_DIA
    bono_feriados = dias_feriados_trabajados * VALOR_FERIADO_DIA
    cumple = not any(a["tipo"] != "PATENTE_PENDIENTE" for a in alertas)

    return {
        "id": chofer.id,
        "codigo": chofer.codigo,
        "trio": chofer.trio,
        "nombre": nombre_full,
        "nombre_corto": chofer.nombre_corto,
        "tracto": tracto_val or "PENDIENTE",
        "remolque": semi_val or "PENDIENTE",
        "tipo_equipo": chofer.equipo or "CORTINA",
        "telefono": chofer.telefono or "",
        "estado_chofer": chofer.estado or "Activo",
        "activo": chofer.es_activo,
        "vueltas": vueltas,
        "horas_conduccion": round(total_conduccion, 1),
        "pct_conduccion": min(100, round((total_conduccion / MAX_CONDUCCION_MES) * 100)),
        "saldo_conduccion": round(MAX_CONDUCCION_MES - total_conduccion, 1),
        "horas_espera": round(total_espera, 1),
        "pct_espera": min(100, round((total_espera / MAX_ESPERA_MES) * 100)),
        "saldo_espera": round(MAX_ESPERA_MES - total_espera, 1),
        "horas_descanso": round(total_descanso, 1),
        "domingos_libres": domingos_libres,
        "dias_trabajados": dias_trabajados,
        "dias_ausencia": dias_ausencia,
        "desglose_ausencias": desglose_ausencias,
        "viatico_pagar": viatico_pagar,
        "viatico_descontado": viatico_descontado,
        "feriados_trabajados": dias_feriados_trabajados,
        "bono_feriados": bono_feriados,
        "total_liquidacion_extras": viatico_pagar + bono_feriados,
        "cumple": cumple,
        "alertas": alertas,
    }


# ==============================================================================
# RUTAS API
# ==============================================================================
@app.route("/api/health")
def health():
    return jsonify({
        "status": "ok",
        "sistema": "TMS Transportes Mimbral",
        "database": "postgresql" if "postgresql" in app.config["SQLALCHEMY_DATABASE_URI"] else "sqlite",
        "choferes_registrados": Chofer.query.count(),
        "turnos_programados": ProgramacionDiaria.query.count(),
        "ultima_sync": LAST_SYNC_INFO,
    })


@app.route("/api/dashboard")
def api_dashboard():
    hoy_dt = date.today()
    year = int(request.args.get("year", hoy_dt.year))
    month = int(request.args.get("month", hoy_dt.month))
    fecha_foco_str = request.args.get("fecha_foco", "").strip()
    num_dias = calendar.monthrange(year, month)[1]
    f_ini = date(year, month, 1)
    f_fin = date(year, month, num_dias)

    if fecha_foco_str:
        try:
            foco_dt = date.fromisoformat(fecha_foco_str)
        except ValueError:
            foco_dt = hoy_dt if (hoy_dt.year == year and hoy_dt.month == month) else f_ini
    else:
        foco_dt = hoy_dt if (hoy_dt.year == year and hoy_dt.month == month) else f_ini

    manana_dt = foco_dt + timedelta(days=1)
    param = ParametrosLegales.query.first() or ParametrosLegales()
    choferes = Chofer.query.order_by(Chofer.trio, Chofer.id).all()
    choferes.sort(key=lambda c: (not c.es_activo, c.trio or "ZZZ", c.id))

    rango_ini = min(f_ini, foco_dt - timedelta(days=1))
    rango_fin = max(f_fin, manana_dt)
    progs = ProgramacionDiaria.query.filter(
        ProgramacionDiaria.fecha >= rango_ini,
        ProgramacionDiaria.fecha <= rango_fin
    ).all()

    feriados_mes = obtener_feriados_activos(year, month)

    prog_por_chofer = {}
    despachos_mes = 0
    for p in progs:
        f_str = p.fecha.isoformat()
        prog_por_chofer.setdefault(p.chofer_id, {})[f_str] = p
        if f_ini <= p.fecha <= f_fin:
            en_camion, ausencia_cat, *_ = obtener_horas_turno(p, param)
            est_up = (p.estado_turno or "").upper()
            if en_camion and not ausencia_cat and "RETORNO" not in est_up and "VUELTA" not in est_up:
                despachos_mes += 1

    resultados = []
    todas_alertas = []
    for ch in choferes:
        ev = evaluar_conductor_mes(ch, year, month, prog_por_chofer.get(ch.id, {}), feriados_mes, param)
        resultados.append(ev)
        todas_alertas.extend(ev["alertas"])

    foco_iso = foco_dt.isoformat()
    manana_iso = manana_dt.isoformat()
    operacion_hoy = []

    viajando_hoy_cnt = 0
    retornos_carga_cnt = 0
    retornos_vacio_cnt = 0
    disponibles_sj_cnt = 0
    programados_manana_cnt = 0
    ausentes_hoy_cnt = 0

    for ch in choferes:
        nombre_full = ch.nombre_display
        pmap = prog_por_chofer.get(ch.id, {})
        p_hoy = pmap.get(foco_iso)
        p_man = pmap.get(manana_iso)

        if p_hoy:
            en_cam, aus, hc, he, hd, _ = obtener_horas_turno(p_hoy, param)
            est_hoy = aus if aus else (p_hoy.estado_turno or "LIBRE")
            est_up = est_hoy.upper()
            hora_desc = p_hoy.hora_descarga or ""
            tipo_ret = p_hoy.tipo_retorno or ""
            zona_ret = p_hoy.zona_retorno or ""
            traza = p_hoy.trazabilidad or ""
            prog_man = p_hoy.programado_manana or ""
            dest_hoy = p_hoy.destino or ""
            ot_hoy = p_hoy.ot or ""
        else:
            en_cam, aus, hc, he, hd = (False, None, 0.0, 0.0, 0.0)
            est_hoy = "LIBRE"
            est_up = "LIBRE"
            hora_desc = tipo_ret = zona_ret = traza = prog_man = dest_hoy = ot_hoy = ""

        # Si hay turno cargado en la hoja de mañana, mostrarlo como programado para mañana
        if not prog_man and p_man:
            en_m, aus_m, *_ = obtener_horas_turno(p_man, param)
            if en_m and not aus_m:
                prog_man = f"{formatear_fecha_cl(manana_iso)[:5]}: {p_man.destino or p_man.estado_turno}"

        if aus:
            ausentes_hoy_cnt += 1
        elif "DISPONIBLE" in est_up:
            disponibles_sj_cnt += 1
        elif "RETORNO CON CARGA" in est_up or "RETORNO CON CARGA" in tipo_ret.upper() or "R-CARGA" in tipo_ret.upper():
            retornos_carga_cnt += 1
        elif "RETORNO VAC" in est_up or "RETORNO VAC" in tipo_ret.upper() or "VACIO" in tipo_ret.upper():
            retornos_vacio_cnt += 1
        elif "RETORNO" in est_up:
            retornos_carga_cnt += 1
        elif en_cam:
            viajando_hoy_cnt += 1

        if prog_man:
            programados_manana_cnt += 1

        operacion_hoy.append({
            "chofer_id": ch.id,
            "trio": ch.trio,
            "nombre": nombre_full,
            "activo": ch.es_activo,
            "tracto": ch.tracto or "PENDIENTE",
            "remolque": ch.semirremolque or "PENDIENTE",
            "estado_hoy": est_hoy,
            "en_ruta": en_cam,
            "es_ausencia": bool(aus),
            "horas_hoy": hc,
            "hora_descarga": hora_desc,
            "hora_presentacion": (p_hoy.hora_presentacion or "") if p_hoy else "",
            "destino_hoy": dest_hoy,
            "ot_hoy": ot_hoy,
            "tipo_retorno": tipo_ret,
            "zona_retorno": zona_ret,
            "programado_manana": prog_man,
            "trazabilidad": traza,
            "bono_feriado_aplicado": bool(getattr(p_hoy, "bono_feriado_aplicado", False)) if p_hoy else False,
            "es_dom_o_fer": (foco_dt.weekday() == 6) or (foco_iso in feriados_mes),
        })

    activos = [r for r in resultados if r["activo"]]
    cumplen = sum(1 for r in activos if r["cumple"])
    max_cond = max((r["horas_conduccion"] for r in activos), default=0.0)
    max_esp = max((r["horas_espera"] for r in activos), default=0.0)
    total_bono_feriados = sum(r["bono_feriados"] for r in resultados)
    total_viaticos_desc = sum(r["viatico_descontado"] for r in resultados)

    matriz = []
    for ch in choferes:
        pmap = prog_por_chofer.get(ch.id, {})
        dias = []
        for d in range(1, num_dias + 1):
            dt = date(year, month, d)
            f_str = dt.isoformat()
            p = pmap.get(f_str)
            if p:
                en_cam, aus, hc, he, hd, mc = obtener_horas_turno(p, param)
                est_lbl = aus if aus else (p.estado_turno or "LIBRE")
            else:
                en_cam, aus, hc, he, hd, mc = (False, None, 0.0, 0.0, 0.0, 0.0)
                est_lbl = "LIBRE"

            dias.append({
                "fecha": f_str,
                "fecha_cl": formatear_fecha_cl(f_str),
                "dia": d,
                "dia_sem": ["Lun", "Mar", "Mié", "Jue", "Vie", "Sáb", "Dom"][dt.weekday()],
                "es_domingo": dt.weekday() == 6,
                "es_sabado": dt.weekday() == 5,
                "es_feriado": f_str in feriados_mes,
                "estado": est_lbl,
                "en_camion": en_cam,
                "es_ausencia": bool(aus),
                "horas_conduccion": hc,
                "horas_espera": he,
                "horas_descanso": hd,
                "destino": p.destino if p else "",
                "ot": p.ot if p else "",
                "bono_feriado_aplicado": bool(getattr(p, "bono_feriado_aplicado", False)) if p else False,
            })
        matriz.append({
            "chofer_id": ch.id,
            "trio": ch.trio,
            "nombre": ch.nombre_display,
            "tracto": ch.tracto or "PENDIENTE",
            "activo": ch.es_activo,
            "dias": dias,
        })

    contingencias = [
        {
            "id": b.id,
            "fecha_iso": b.fecha.isoformat() if b.fecha else "",
            "fecha": formatear_fecha_cl(b.fecha.isoformat()) if b.fecha else "",
            "tipo": b.tipo,
            "chofer_afectado": b.chofer_afectado,
            "unidad": b.unidad,
            "solucion": b.solucion,
            "estado": b.estado,
            "observaciones": b.observaciones or "",
        }
        for b in BitacoraContingencia.query.order_by(BitacoraContingencia.fecha.desc(), BitacoraContingencia.id.desc()).limit(100).all()
    ]

    return jsonify({
        "year": year,
        "month": month,
        "fecha_foco": foco_iso,
        "fecha_foco_cl": formatear_fecha_cl(foco_iso),
        "fecha_manana": manana_iso,
        "fecha_manana_cl": formatear_fecha_cl(manana_iso),
        "ultima_sync": LAST_SYNC_INFO,
        "feriados": feriados_mes,
        "categorias_contingencia": CATEGORIAS_CONTINGENCIA,
        "kpis": {
            "viajando_hoy": viajando_hoy_cnt,
            "retornos_carga": retornos_carga_cnt,
            "retornos_vacio": retornos_vacio_cnt,
            "disponibles_sj": disponibles_sj_cnt,
            "programados_manana": programados_manana_cnt,
            "ausentes_hoy": ausentes_hoy_cnt,
            "despachos_mes": despachos_mes,
            "cumplen_jornada": cumplen,
            "total_activos": len(activos),
            "sobre_tope": len(activos) - cumplen,
            "max_conduccion": max_cond,
            "max_espera": max_esp,
            "total_bono_feriados": total_bono_feriados,
            "total_viaticos_descontados": total_viaticos_desc,
        },
        "operacion_hoy": operacion_hoy,
        "alertas": todas_alertas,
        "conductores": resultados,
        "matriz": matriz,
        "contingencias": contingencias,
    })


@app.route("/api/turno", methods=["POST"])
def actualizar_turno():
    data = request.get_json(force=True)
    chofer_id = int(data["chofer_id"])
    f_dt = date.fromisoformat(data["fecha"])
    estado = (data.get("estado") or "LIBRE").strip()

    p = ProgramacionDiaria.query.filter_by(chofer_id=chofer_id, fecha=f_dt).first()
    if not p:
        p = ProgramacionDiaria(chofer_id=chofer_id, fecha=f_dt)
        db.session.add(p)

    p.estado_turno = estado
    aus = normalizar_ausencia(estado)
    if aus or estado.upper() in ESTADOS_LIBRES:
        p.horas_conduccion = float(data.get("horas_conduccion", 0.0))
        p.horas_espera = float(data.get("horas_espera", 0.0))
        p.horas_descanso = float(data.get("horas_descanso", 0.0))
        p.max_tramo_continuo = float(data.get("max_tramo_continuo", 0.0))
    else:
        p.horas_conduccion = float(data.get("horas_conduccion", 10.0))
        p.horas_espera = float(data.get("horas_espera", 4.0))
        p.horas_descanso = float(data.get("horas_descanso", 4.0))
        p.max_tramo_continuo = float(data.get("max_tramo_continuo", 5.0))

    if "destino" in data:
        p.destino = expandir_glosario_ruta(data["destino"])[:160]
    if "ot" in data:
        p.ot = limpiar_ot(data["ot"])[:40]
    if "RETORNO" in estado.upper():
        p.tipo_retorno = estado
    if "bono_feriado_aplicado" in data:
        p.bono_feriado_aplicado = bool(data["bono_feriado_aplicado"])

    db.session.commit()
    return jsonify({"status": "ok"})


@app.route("/api/feriados", methods=["POST"])
def agregar_feriado():
    data = request.get_json(force=True)
    fecha = data["fecha"].strip()
    desc = data.get("descripcion", "Feriado Operacional").strip()
    fm = FeriadoManual.query.filter_by(fecha=fecha).first()
    if not fm:
        fm = FeriadoManual(fecha=fecha, descripcion=desc, activo=True)
        db.session.add(fm)
    else:
        fm.descripcion = desc
        fm.activo = True
    db.session.commit()
    return jsonify({"status": "ok"})


@app.route("/api/flota/<int:chofer_id>", methods=["POST"])
def actualizar_flota(chofer_id):
    data = request.get_json(force=True)
    ch = Chofer.query.get_or_404(chofer_id)
    if "trio" in data and data["trio"].strip():
        ch.trio = data["trio"].strip().upper()
    if "nombre_completo" in data and data["nombre_completo"].strip():
        ch.nombre_completo = _title_case_es(data["nombre_completo"].strip())
    if "tracto" in data:
        ch.tracto = data["tracto"].strip().upper() or "PENDIENTE"
    if "remolque" in data:
        ch.semirremolque = data["remolque"].strip().upper() or "PENDIENTE"
    if "tipo_equipo" in data:
        ch.equipo = data["tipo_equipo"].strip().upper()
    if "estado" in data and data["estado"].strip():
        ch.estado = data["estado"].strip()
    db.session.commit()
    return jsonify({"status": "ok"})


@app.route("/api/flota/<int:chofer_id>", methods=["DELETE"])
def eliminar_chofer(chofer_id):
    master_env = os.environ.get("MASTER_KEY", "").strip()
    if not master_env:
        return jsonify({
            "status": "error",
            "error": "Borrado bloqueado: configure MASTER_KEY en Coolify."
        }), 403
    data = request.get_json(silent=True) or {}
    clave_ingresada = str(data.get("master_key") or request.headers.get("X-Master-Key") or "").strip()
    if not clave_ingresada or not hmac.compare_digest(clave_ingresada, master_env):
        return jsonify({
            "status": "error",
            "error": "Clave Maestra incorrecta. El conductor no fue eliminado."
        }), 403

    ch = Chofer.query.get_or_404(chofer_id)
    ProgramacionDiaria.query.filter_by(chofer_id=ch.id).delete()
    db.session.delete(ch)
    db.session.commit()
    return jsonify({"status": "ok", "deleted_id": chofer_id})


# ==============================================================================
# CONTINGENCIAS: CREAR, EDITAR Y BORRADO PROTEGIDO CON MASTER_KEY
# ==============================================================================
@app.route("/api/contingencia", methods=["POST"])
def crear_contingencia():
    data = request.get_json(force=True)
    f_iso = parsear_fecha_iso(data.get("fecha", "")) or date.today().isoformat()
    b = BitacoraContingencia(
        fecha=date.fromisoformat(f_iso),
        tipo=data.get("tipo", "Permiso / Ausencia").strip(),
        chofer_afectado=data.get("chofer_afectado", "").strip(),
        unidad=data.get("unidad", "").strip().upper(),
        solucion=data.get("solucion", "").strip(),
        estado=data.get("estado", "Abierto").strip(),
        observaciones=data.get("observaciones", "").strip(),
    )
    db.session.add(b)
    db.session.commit()
    return jsonify({"status": "ok", "id": b.id})


@app.route("/api/contingencia/<int:cont_id>", methods=["PUT", "POST"])
def editar_contingencia(cont_id):
    data = request.get_json(force=True)
    b = BitacoraContingencia.query.get_or_404(cont_id)
    if data.get("fecha"):
        f_iso = parsear_fecha_iso(data["fecha"])
        if f_iso:
            b.fecha = date.fromisoformat(f_iso)
    if "tipo" in data:
        b.tipo = data["tipo"].strip()
    if "chofer_afectado" in data:
        b.chofer_afectado = data["chofer_afectado"].strip()
    if "unidad" in data:
        b.unidad = data["unidad"].strip().upper()
    if "solucion" in data:
        b.solucion = data["solucion"].strip()
    if "estado" in data:
        b.estado = data["estado"].strip()
    if "observaciones" in data:
        b.observaciones = data["observaciones"].strip()
    db.session.commit()
    return jsonify({"status": "ok", "id": b.id})


@app.route("/api/contingencia/<int:cont_id>", methods=["DELETE"])
def eliminar_contingencia(cont_id):
    master_env = os.environ.get("MASTER_KEY", "").strip()
    if not master_env:
        return jsonify({
            "status": "error",
            "error": "Borrado bloqueado: configure la variable MASTER_KEY en Coolify para habilitar eliminaciones."
        }), 403
    data = request.get_json(silent=True) or {}
    clave_ingresada = str(data.get("master_key") or request.headers.get("X-Master-Key") or "").strip()
    if not clave_ingresada or not hmac.compare_digest(clave_ingresada, master_env):
        return jsonify({
            "status": "error",
            "error": "Clave Maestra incorrecta. El registro permanece resguardado."
        }), 403

    b = BitacoraContingencia.query.get_or_404(cont_id)
    db.session.delete(b)
    db.session.commit()
    return jsonify({"status": "ok", "deleted_id": cont_id})


@app.route("/api/drive/sync", methods=["GET", "POST"])
def api_drive_sync():
    hoy_dt = date.today()
    payload = request.get_json(silent=True) or {}
    year = int(payload.get("year") or request.args.get("year") or hoy_dt.year)
    month = int(payload.get("month") or request.args.get("month") or hoy_dt.month)
    num_dias = calendar.monthrange(year, month)[1]
    f_ini = date(year, month, 1) - timedelta(days=2)
    f_fin = date(year, month, num_dias) + timedelta(days=2)

    choferes = Chofer.query.all()
    progs = ProgramacionDiaria.query.filter(
        ProgramacionDiaria.fecha >= f_ini,
        ProgramacionDiaria.fecha <= f_fin
    ).all()

    try:
        resultado = auditar_y_cruzar_drive(choferes, progs, year, month, persistir=True)
        return jsonify(resultado)
    except Exception as exc:
        db.session.rollback()
        return jsonify({
            "status": "error",
            "credenciales_configuradas": bool(cargar_credenciales_json()),
            "error": str(exc),
            "alertas": [],
            "cruces": [],
        }), 200


@app.route("/api/gps/sync", methods=["POST"])
def api_gps_sync():
    payload = request.get_json(force=True) or {}
    eventos = payload.get("registros", [])
    choferes = {normalizar_patente(c.tracto): c for c in Chofer.query.all() if c.tracto}
    actualizados = 0
    for ev in eventos:
        pat = normalizar_patente(ev.get("patente", ""))
        ch = choferes.get(pat)
        f_iso = parsear_fecha_iso(ev.get("fecha", ""))
        if not ch or not f_iso:
            continue
        f_dt = date.fromisoformat(f_iso)
        p = ProgramacionDiaria.query.filter_by(chofer_id=ch.id, fecha=f_dt).first()
        if not p:
            p = ProgramacionDiaria(chofer_id=ch.id, fecha=f_dt)
            db.session.add(p)
        if not normalizar_ausencia(p.estado_turno):
            p.estado_turno = ev.get("estado") or ("VIAJANDO HOY" if float(ev.get("horas_conduccion", 0)) > 0 else "LIBRE")
        p.horas_conduccion = float(ev.get("horas_conduccion", p.horas_conduccion or 0.0))
        p.horas_espera = float(ev.get("horas_espera", p.horas_espera or 0.0))
        p.horas_descanso = float(ev.get("horas_descanso", p.horas_descanso or 0.0))
        p.max_tramo_continuo = float(ev.get("max_tramo_continuo", min(p.horas_conduccion, 5.0)))
        actualizados += 1
    db.session.commit()
    return jsonify({"status": "ok", "actualizados": actualizados})


@app.route("/api/reemplazos")
def recomendar_reemplazos():
    fecha_str = request.args.get("fecha", date.today().isoformat())
    dt = date.fromisoformat(fecha_str)
    dt_next = date.fromordinal(dt.toordinal() + 1)
    num_dias = calendar.monthrange(dt.year, dt.month)[1]
    f_ini = date(dt.year, dt.month, 1)
    f_fin = date(dt.year, dt.month, num_dias)

    param = ParametrosLegales.query.first() or ParametrosLegales()
    choferes = Chofer.query.all()
    progs = ProgramacionDiaria.query.filter(
        ProgramacionDiaria.fecha >= f_ini,
        ProgramacionDiaria.fecha <= f_fin
    ).all()

    p_por_ch = {}
    for p in progs:
        p_por_ch.setdefault(p.chofer_id, {})[p.fecha] = p

    candidatos = []
    for ch in choferes:
        if not ch.es_activo:
            continue
        pmap = p_por_ch.get(ch.id, {})
        p_hoy = pmap.get(dt)
        p_man = pmap.get(dt_next)
        est_hoy = (p_hoy.estado_turno if p_hoy else "LIBRE").strip().upper()
        est_man = (p_man.estado_turno if p_man else "LIBRE").strip().upper()

        if est_hoy in ESTADOS_LIBRES and est_man in ESTADOS_LIBRES:
            h_mes = sum(obtener_horas_turno(x, param)[2] for x in pmap.values())
            if h_mes + 10.0 <= MAX_CONDUCCION_MES:
                candidatos.append({
                    "chofer_id": ch.id,
                    "trio": ch.trio,
                    "nombre": ch.nombre_display,
                    "tracto": ch.tracto or "PENDIENTE",
                    "horas_acumuladas": round(h_mes, 1),
                    "holgura": round(MAX_CONDUCCION_MES - h_mes, 1),
                })

    candidatos.sort(key=lambda x: (x["trio"] not in ("VOL", "RES", "RESERVA"), x["horas_acumuladas"]))
    return jsonify({"fecha": fecha_str, "fecha_cl": formatear_fecha_cl(fecha_str), "candidatos": candidatos})


@app.route("/")
def index():
    return render_template_string(HTML_TEMPLATE)


HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>TMS Transportes Mimbral — Coordinación & Control de Flota</title>
  <link href="https://fonts.googleapis.com/css2?family=Roboto:wght@400;500;700;900&display=swap" rel="stylesheet">
  <style>
    :root {
      --bg: #090d16; --surface: #111827; --surface2: #1a2234; --border: #263147;
      --text: #f8fafc; --muted: #94a3b8; --accent: #f97316; --accent-hover: #ea580c;
      --blue: #3b82f6; --green: #10b981; --amber: #f59e0b; --red: #ef4444; --purple: #8b5cf6;
    }
    * { box-sizing: border-box; font-family: 'Roboto', sans-serif; }
    body { margin: 0; background: var(--bg); color: var(--text); }
    .navbar {
      background: linear-gradient(90deg, #0f172a 0%, #172033 100%);
      border-bottom: 1px solid var(--border); padding: 14px 24px;
      display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 14px;
    }
    .brand { display: flex; align-items: center; gap: 14px; }
    .logo-box {
      background: linear-gradient(135deg, #f97316, #ea580c); color: #fff;
      font-weight: 900; font-size: 16px; padding: 10px 14px; border-radius: 10px;
      box-shadow: 0 4px 14px rgba(249, 115, 22, 0.35); letter-spacing: .6px;
    }
    .live-pill {
      display: inline-flex; align-items: center; gap: 6px; font-size: 11px; font-weight: 700;
      padding: 4px 10px; border-radius: 999px; background: rgba(16, 185, 129, 0.14); color: #34d399;
      border: 1px solid rgba(16, 185, 129, 0.3); cursor: pointer;
    }
    .pulse-dot { width: 8px; height: 8px; border-radius: 50%; background: #10b981; animation: pulse 1.8s infinite; }
    @keyframes pulse { 0% { opacity: 1; transform: scale(1); } 50% { opacity: .4; transform: scale(1.25); } 100% { opacity: 1; transform: scale(1); } }
    .controls { display: flex; gap: 8px; align-items: center; flex-wrap: wrap; }
    select, input, textarea, button {
      background: var(--surface2); color: var(--text); border: 1px solid var(--border);
      padding: 8px 12px; border-radius: 8px; font-size: 13px; outline: none;
    }
    select:focus, input:focus, textarea:focus { border-color: var(--accent); }
    button { cursor: pointer; font-weight: 500; transition: all .15s ease; }
    button:hover { filter: brightness(1.08); }
    .btn-accent { background: var(--accent); border-color: var(--accent); color: #fff; font-weight: 700; }
    .btn-primary { background: var(--blue); border-color: var(--blue); color: #fff; }
    .btn-green { background: #059669; border-color: #059669; color: #fff; }
    .btn-danger { background: rgba(239,68,68,.2); border-color: rgba(239,68,68,.45); color: #f87171; }
    .container { max-width: 1640px; margin: 0 auto; padding: 18px 24px; }
    .tabs { display: flex; gap: 8px; flex-wrap: wrap; margin-bottom: 18px; }
    .tab {
      padding: 10px 18px; border-radius: 10px; background: var(--surface);
      border: 1px solid var(--border); color: var(--muted); font-weight: 500;
    }
    .tab.active {
      background: linear-gradient(135deg, #f97316, #ea580c); color: #fff;
      border-color: var(--accent); box-shadow: 0 4px 12px rgba(249, 115, 22, 0.25);
    }
    .kpis { display: grid; grid-template-columns: repeat(auto-fit, minmax(190px, 1fr)); gap: 14px; margin-bottom: 18px; }
    .kpi {
      background: var(--surface); border: 1px solid var(--border); border-radius: 12px;
      padding: 14px 16px; position: relative; overflow: hidden;
    }
    .kpi::before { content: ""; position: absolute; top: 0; left: 0; right: 0; height: 3px; background: var(--kpi-color, var(--accent)); }
    .kpi-title { font-size: 11px; color: var(--muted); text-transform: uppercase; letter-spacing: .6px; font-weight: 700; }
    .kpi-val { font-size: 25px; font-weight: 900; margin: 6px 0 4px; }
    .kpi-sub { font-size: 12px; color: var(--muted); }
    .grid-2 { display: grid; grid-template-columns: 1.4fr 1fr; gap: 18px; }
    @media (max-width: 1020px) { .grid-2 { grid-template-columns: 1fr; } }
    .panel { background: var(--surface); border: 1px solid var(--border); border-radius: 12px; padding: 16px; overflow-x: auto; margin-bottom: 16px; }
    .panel-hdr { display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; margin-bottom: 12px; }
    .panel-title { margin: 0; font-size: 15px; font-weight: 700; display: flex; align-items: center; gap: 8px; }
    table { width: 100%; border-collapse: collapse; font-size: 12.5px; }
    th, td { padding: 9px 10px; border-bottom: 1px solid var(--border); text-align: left; vertical-align: middle; }
    th { color: var(--muted); font-weight: 700; font-size: 11px; text-transform: uppercase; letter-spacing: .4px; background: var(--surface2); position: sticky; top: 0; z-index: 2; white-space: nowrap; }
    tr:hover td { background: rgba(255,255,255,0.025); }
    .badge { padding: 3px 9px; border-radius: 999px; font-size: 11px; font-weight: 700; display: inline-block; white-space: nowrap; }
    .ok { background: rgba(16,185,129,.18); color: #34d399; border: 1px solid rgba(16,185,129,.35); }
    .ruta { background: rgba(59,130,246,.2); color: #60a5fa; border: 1px solid rgba(59,130,246,.35); }
    .ret { background: rgba(249,115,22,.2); color: #fb923c; border: 1px solid rgba(249,115,22,.35); }
    .vacio { background: rgba(168,85,247,.2); color: #c084fc; border: 1px solid rgba(168,85,247,.35); }
    .disp { background: rgba(6,182,212,.18); color: #22d3ee; border: 1px solid rgba(6,182,212,.35); }
    .bad { background: rgba(239,68,68,.2); color: #f87171; border: 1px solid rgba(239,68,68,.35); }
    .lib { background: rgba(148,163,184,.12); color: #94a3b8; }
    .trio-tag { background: #1e293b; color: #f97316; font-weight: 700; padding: 3px 7px; border-radius: 6px; font-size: 11px; border: 1px solid #334155; white-space: nowrap; }
    .traza-txt { font-size: 11.5px; color: #cbd5e1; max-width: 340px; white-space: normal; line-height: 1.35; }
    .filter-chips { display: flex; gap: 6px; flex-wrap: wrap; }
    .fchip { padding: 6px 11px; font-size: 12px; border-radius: 999px; background: var(--surface2); border: 1px solid var(--border); color: var(--muted); }
    .fchip.active { background: var(--accent); border-color: var(--accent); color: #fff; font-weight: 700; }
    .prog-bar { width: 85px; height: 6px; background: #1e293b; border-radius: 999px; overflow: hidden; display: inline-block; vertical-align: middle; margin-left: 6px; }
    .prog-fill { height: 100%; border-radius: 999px; }
    .alerta-group { background: var(--surface2); border: 1px solid var(--border); border-radius: 10px; padding: 10px 12px; margin-bottom: 10px; }
    .alerta-group-hdr { display: flex; justify-content: space-between; align-items: center; cursor: pointer; font-weight: 700; font-size: 13px; }
    .alerta-item { font-size: 12.5px; padding: 7px 10px; margin-top: 6px; border-radius: 6px; border-left: 3px solid var(--amber); background: rgba(245,158,11,.08); }
    .alerta-item.CRITICA { border-left-color: var(--red); background: rgba(239,68,68,.12); }
    .alerta-item.ALTA { border-left-color: var(--accent); background: rgba(249,115,22,.10); }
    .hidden { display: none !important; }
    .cell-btn { padding: 4px 6px; font-size: 10.5px; font-weight: 700; border-radius: 5px; min-width: 44px; text-align: center; border: 1px solid transparent; }
    .cell-btn:hover { border-color: #fff; transform: scale(1.05); }
    .sticky-col { position: sticky; left: 0; background: var(--surface); z-index: 1; }
    .sticky-col-2 { position: sticky; left: 54px; background: var(--surface); z-index: 1; }
    .modal-bg { position: fixed; inset: 0; background: rgba(0,0,0,.72); display: flex; align-items: center; justify-content: center; z-index: 50; }
    .modal { background: var(--surface); border: 1px solid var(--border); border-radius: 14px; padding: 20px; width: 470px; max-width: 94vw; }
    .form-row { margin-bottom: 10px; }
    .form-row label { display: block; font-size: 12px; color: var(--muted); margin-bottom: 4px; }
    .form-row input, .form-row select, .form-row textarea { width: 100%; }
  </style>
</head>
<body>
  <div class="navbar">
    <div class="brand">
      <div class="logo-box">TMS</div>
      <div>
        <div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap;">
          <span style="font-size:19px;font-weight:900;">TMS Transportes Mimbral</span>
          <span class="live-pill" onclick="toggleAutoRefresh()" title="Clic para activar/pausar actualización automática cada 60s">
            <span class="pulse-dot"></span> <span id="liveText">AUTO-ACTUALIZACIÓN ON</span>
          </span>
        </div>
        <div id="subtituloOperativo" style="font-size:12px;color:var(--muted);margin-top:2px;">Cargando coordinación de hoy...</div>
      </div>
    </div>
    <div class="controls">
      <select id="mesSelect" onchange="cambiarMes()">
        <option value="2026-11">Noviembre 2026</option>
        <option value="2026-12" selected>Diciembre 2026</option>
        <option value="2027-01">Enero 2027</option>
      </select>
      <input type="date" id="fechaFocoInput" title="Fecha operativa" onchange="cargarTodo()" />
      <button class="btn-accent" id="btnSyncTop" onclick="sincronizarDrive()">Sincronizar Drive (JSON)</button>
      <button class="btn-green" onclick="copiarWhatsapp()">Reporte WhatsApp</button>
    </div>
  </div>

  <div class="container">
    <div class="tabs">
      <button class="tab active" onclick="verTab('hoy', this)">Coordinación</button>
      <button class="tab" onclick="verTab('matriz', this)">Programación</button>
      <button class="tab" onclick="verTab('viaticos', this)">Viáticos y Feriados</button>
      <button class="tab" onclick="verTab('flota', this)">Flota</button>
      <button class="tab" onclick="verTab('contingencias', this)">Contingencias</button>
    </div>

    <div class="kpis" id="kpiContainer"></div>

    <!-- TAB 1: COORDINACIÓN DE HOY (FLOTA EN OPERACIÓN A ANCHO COMPLETO) -->
    <div id="tab-hoy">
      <div class="panel">
        <div class="panel-hdr">
          <div>
            <h3 class="panel-title">Coordinación de Hoy — Flota en Operación (<span id="lblFechaFoco" style="color:var(--accent);">--</span>)</h3>
            <div style="font-size:12px;color:var(--muted);margin-top:2px;">Fuente principal: planilla diaria CMPC (Cols A–J) + respaldo OTs/patentes.</div>
          </div>
          <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
            <input type="text" id="buscadorChofer" placeholder="Buscar conductor, patente o ruta..." oninput="renderOperacionHoy()" style="width:230px;" />
          </div>
        </div>
        <div class="filter-chips" style="margin-bottom:12px;">
          <button class="fchip active" onclick="setFiltroHoy('TODOS', this)">Todos</button>
          <button class="fchip" onclick="setFiltroHoy('VIAJANDO', this)">Viajando Hoy</button>
          <button class="fchip" onclick="setFiltroHoy('RET_CARGA', this)">Retorno con Carga</button>
          <button class="fchip" onclick="setFiltroHoy('RET_VACIO', this)">Retorno Vacío</button>
          <button class="fchip" onclick="setFiltroHoy('DISPONIBLE', this)">Disponibles San Javier</button>
          <button class="fchip" onclick="setFiltroHoy('MANANA', this)">Programados Mañana</button>
          <button class="fchip" onclick="setFiltroHoy('AUSENCIA', this)">Ausencias</button>
        </div>
        <table>
          <thead>
            <tr>
              <th>Trío</th>
              <th>Conductor</th>
              <th>Tracto / Remolque</th>
              <th>Estado Hoy</th>
              <th>Hora Llegada / Descarga</th>
              <th>Hora Carga</th>
              <th>Ruta / Destino / Trazabilidad</th>
              <th>Retorno & Zona</th>
              <th>Programado Mañana (<span id="lblFechaManana">--</span>)</th>
              <th>Acción</th>
            </tr>
          </thead>
          <tbody id="hoyBody"></tbody>
        </table>
      </div>

      <!-- PANEL SEPARADO: DISPONIBLES EN SAN JAVIER (SIN CARGA CMPC) -->
      <div class="panel" id="panelDisponiblesSJ" style="border-color:rgba(6,182,212,.45);">
        <div class="panel-hdr">
          <div>
            <h3 class="panel-title" style="color:#22d3ee;">Equipos Disponibles en San Javier — Sin Carga CMPC (<span id="cntDispSJ">0</span>)</h3>
            <div style="font-size:12px;color:var(--muted);margin-top:2px;">Separados automáticamente del bloque DISPONIBLES (Col B) con su hora de llegada/descarga (Col A).</div>
          </div>
        </div>
        <table>
          <thead>
            <tr>
              <th>Trío</th>
              <th>Conductor</th>
              <th>Tracto / Remolque</th>
              <th>Hora Llegada / Descarga</th>
              <th>Flete Comercial / Detalle</th>
              <th>Programado Mañana</th>
              <th>Acción</th>
            </tr>
          </thead>
          <tbody id="dispSJBody"></tbody>
        </table>
      </div>

      <div class="grid-2">
        <div class="panel">
          <div class="panel-hdr">
            <h3 class="panel-title">Centro de Alertas (<span id="alertCount">0</span>)</h3>
          </div>
          <div id="alertList"></div>
        </div>
        <div class="panel">
          <div class="panel-hdr">
            <h3 class="panel-title">Reemplazos Disponibles Hoy</h3>
          </div>
          <div id="reempList"></div>
        </div>
      </div>
    </div>

    <!-- TAB 2: PROGRAMACIÓN (100% CLIQUEABLE, SIN SÁBADO) -->
    <div id="tab-matriz" class="panel hidden">
      <div class="panel-hdr">
        <div>
          <h3 class="panel-title">Programación Mensual — 11 Tríos</h3>
          <div style="font-size:12px;color:var(--muted);">Elige un botón de acción rápida y haz clic directo en cualquier día (sin escribir), o usa Ficha Detallada.</div>
        </div>
        <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
          <select id="filtroTrioMatriz" onchange="renderMatriz()">
            <option value="TODOS">Todos los Tríos</option>
          </select>
          <input type="date" id="feriadoManualInput" title="Agregar feriado manual" />
          <button onclick="agregarFeriado()">+ Feriado ($40k)</button>
        </div>
      </div>
      <div id="paletaEstados" style="display:flex;gap:6px;flex-wrap:wrap;margin-bottom:12px;padding:10px;background:var(--surface2);border:1px solid var(--border);border-radius:10px;align-items:center;">
        <span style="font-size:11.5px;color:var(--muted);font-weight:700;margin-right:4px;">CLIC RÁPIDO:</span>
        <button type="button" class="pal-btn" data-est="MODAL" onclick="seleccionarPincel('MODAL', this)" style="outline:2px solid #fff;background:rgba(249,115,22,.18);color:#fb923c;">Ficha Detallada</button>
        <button type="button" class="pal-btn" data-est="VIAJANDO HOY" onclick="seleccionarPincel('VIAJANDO HOY', this)" style="background:rgba(59,130,246,.2);color:#60a5fa;">Viajando Hoy (10h)</button>
        <button type="button" class="pal-btn" data-est="RETORNO CON CARGA" onclick="seleccionarPincel('RETORNO CON CARGA', this)" style="background:rgba(249,115,22,.2);color:#fb923c;">Retorno c/Carga (5h)</button>
        <button type="button" class="pal-btn" data-est="RETORNO VACÍO" onclick="seleccionarPincel('RETORNO VACÍO', this)" style="background:rgba(168,85,247,.2);color:#c084fc;">Retorno Vacío (5h)</button>
        <button type="button" class="pal-btn" data-est="DISPONIBLE SAN JAVIER" onclick="seleccionarPincel('DISPONIBLE SAN JAVIER', this)" style="background:rgba(6,182,212,.18);color:#22d3ee;">Disponible SJ</button>
        <button type="button" class="pal-btn" data-est="LIBRE" onclick="seleccionarPincel('LIBRE', this)" style="background:rgba(148,163,184,.15);color:#cbd5e1;">Libre</button>
        <button type="button" class="pal-btn" data-est="Permiso" onclick="seleccionarPincel('Permiso', this)" style="background:rgba(239,68,68,.2);color:#f87171;">Permiso</button>
        <button type="button" class="pal-btn" data-est="Licencia Médica" onclick="seleccionarPincel('Licencia Médica', this)" style="background:rgba(239,68,68,.2);color:#f87171;">Licencia</button>
        <button type="button" class="pal-btn" data-est="Vacaciones" onclick="seleccionarPincel('Vacaciones', this)" style="background:rgba(239,68,68,.2);color:#f87171;">Vacaciones</button>
        <button type="button" class="pal-btn" data-est="Taller" onclick="seleccionarPincel('Taller', this)" style="background:rgba(239,68,68,.2);color:#f87171;">Taller</button>
      </div>
      <div id="matrizWrap"></div>
    </div>

    <!-- TAB 3: VIÁTICOS Y FERIADOS -->
    <div id="tab-viaticos" class="panel hidden">
      <h3 class="panel-title" style="margin-bottom:12px;">Control Mensual — Conducción (180h), Espera (88h), Viáticos ($11k) y Feriados ($40k)</h3>
      <table>
        <thead>
          <tr>
            <th>Trío</th><th>Conductor</th><th>Tracto / Remolque</th><th>Vueltas</th>
            <th>Manejo (180h)</th><th>Saldo</th><th>Espera (88h)</th><th>Descanso</th>
            <th>Dom. Libres</th><th>Ausencias</th><th>Viático Desc.</th><th>Feriados</th><th>Bono Feriado</th><th>Estado</th>
          </tr>
        </thead>
        <tbody id="viaticosBody"></tbody>
      </table>
    </div>

    <!-- TAB 4: FLOTA -->
    <div id="tab-flota" class="panel hidden">
      <h3 class="panel-title" style="margin-bottom:12px;">Maestra de Conductores (Nombres Completos) & Flota</h3>
      <table>
        <thead><tr><th>Trío</th><th>Nombre Completo</th><th>Equipo</th><th>Tracto</th><th>Remolque</th><th>Estado</th><th>Guardar</th></tr></thead>
        <tbody id="flotaBody"></tbody>
      </table>
    </div>

    <!-- TAB 5: CONTINGENCIAS (RESGUARDADAS CON CLAVE MAESTRA) & AUDITORÍA DRIVE -->
    <div id="tab-contingencias" class="hidden">
      <div class="panel">
        <div class="panel-hdr">
          <div>
            <h3 class="panel-title">Registro Resguardado de Contingencias</h3>
            <div style="font-size:12px;color:var(--muted);margin-top:2px;">Permisos, mantenciones, averías en ruta, pinchazos de neumáticos, frenadas bruscas e incidentes. Eliminar requiere Clave Maestra.</div>
          </div>
          <button class="btn-accent" onclick="abrirModalContingencia(null)">+ Nueva Contingencia</button>
        </div>
        <table>
          <thead>
            <tr>
              <th>Fecha</th><th>Categoría</th><th>Conductor</th><th>Unidad</th>
              <th>Solución / Detalle</th><th>Estado</th><th>Acciones</th>
            </tr>
          </thead>
          <tbody id="contBody"></tbody>
        </table>
      </div>

      <div class="panel">
        <div class="panel-hdr">
          <div>
            <h3 class="panel-title">Auditoría Google Drive (CMPC & COORDINACION_CMCP.xlsx)</h3>
            <div id="driveSyncStatus" style="font-size:12px;color:var(--muted);margin-top:4px;">Pulsa "Sincronizar Drive (JSON)" para actualizar desde Google Drive.</div>
          </div>
          <button class="btn-accent" onclick="sincronizarDrive()">Sincronizar Drive (JSON)</button>
        </div>
        <div id="driveAlertsBox" style="margin-bottom:12px;"></div>
        <table>
          <thead><tr><th>Fecha</th><th>Fuente</th><th>Hoja</th><th>Conductor</th><th>Trío</th><th>Patente</th><th>OT</th><th>Destino</th><th>Estado</th></tr></thead>
          <tbody id="driveCrucesBody"><tr><td colspan="9" style="color:var(--muted);">Pulsa "Sincronizar Drive (JSON)" para ver el detalle de sincronización.</td></tr></tbody>
        </table>
      </div>
    </div>
  </div>

  <!-- MODAL EDICIÓN CLIC-RÁPIDO DE TURNO -->
  <div id="modalTurno" class="modal-bg hidden" onclick="if(event.target===this)cerrarModal()">
    <div class="modal">
      <h3 style="margin-top:0;" id="modalTitulo">Asignar Turno</h3>
      <div class="form-row">
        <label>1. Haz clic en el estado</label>
        <div id="modalEstadoBtns" style="display:grid;grid-template-columns:repeat(3,1fr);gap:6px;">
          <button type="button" class="m-chip" data-val="VIAJANDO HOY" onclick="setModalEstado('VIAJANDO HOY')">Viajando Hoy</button>
          <button type="button" class="m-chip" data-val="RETORNO CON CARGA" onclick="setModalEstado('RETORNO CON CARGA')">Retorno c/Carga</button>
          <button type="button" class="m-chip" data-val="RETORNO VACÍO" onclick="setModalEstado('RETORNO VACÍO')">Retorno Vacío</button>
          <button type="button" class="m-chip" data-val="DISPONIBLE SAN JAVIER" onclick="setModalEstado('DISPONIBLE SAN JAVIER')">Disponible SJ</button>
          <button type="button" class="m-chip" data-val="LIBRE" onclick="setModalEstado('LIBRE')">Libre</button>
          <button type="button" class="m-chip" data-val="Permiso" onclick="setModalEstado('Permiso')">Permiso</button>
          <button type="button" class="m-chip" data-val="Licencia Médica" onclick="setModalEstado('Licencia Médica')">Licencia</button>
          <button type="button" class="m-chip" data-val="Vacaciones" onclick="setModalEstado('Vacaciones')">Vacaciones</button>
          <button type="button" class="m-chip" data-val="Taller" onclick="setModalEstado('Taller')">Taller</button>
        </div>
        <input type="hidden" id="mEstado" value="VIAJANDO HOY" />
      </div>
      <div class="form-row">
        <label>2. Destino rápido (clic para seleccionar)</label>
        <div style="display:flex;gap:6px;flex-wrap:wrap;margin-bottom:6px;">
          <button type="button" class="cell-btn lib" onclick="document.getElementById('mDestino').value='CMPC Maule - San Antonio'">CMPC Maule → San Antonio</button>
          <button type="button" class="cell-btn lib" onclick="document.getElementById('mDestino').value='CMPC Maule - Valparaíso'">CMPC Maule → Valparaíso</button>
          <button type="button" class="cell-btn lib" onclick="document.getElementById('mDestino').value='Sitio Santiago - C.C. Mimbral (San Javier)'">Sitio Santiago → Mimbral</button>
          <button type="button" class="cell-btn lib" onclick="document.getElementById('mDestino').value='CMPC Maule - Coronel'">CMPC Maule → Coronel</button>
        </div>
        <input type="text" id="mDestino" placeholder="Opcional: otro destino..." />
      </div>
      <div style="display:grid;grid-template-columns:1fr 1fr 1fr 1fr;gap:6px;">
        <div class="form-row"><label>Cond. (h)</label><input type="number" step="0.5" id="mHCond"></div>
        <div class="form-row"><label>Espera (h)</label><input type="number" step="0.5" id="mHEsp"></div>
        <div class="form-row"><label>Desc. (h)</label><input type="number" step="0.5" id="mHDesc"></div>
        <div class="form-row"><label>OT</label><input type="text" id="mOt"></div>
      </div>
      <div class="form-row" style="margin-top:8px;padding:8px 10px;background:var(--surface2);border:1px solid var(--border);border-radius:8px;display:flex;align-items:center;gap:8px;">
        <input type="checkbox" id="mBonoFeriado" style="width:auto;" />
        <label for="mBonoFeriado" style="margin:0;color:#34d399;font-weight:500;cursor:pointer;">Aplicar Bono Feriado / Domingo ($40.000) — solo manual</label>
      </div>
      <div style="display:flex;justify-content:flex-end;gap:8px;margin-top:12px;">
        <button onclick="cerrarModal()">Cancelar</button>
        <button class="btn-accent" onclick="guardarModalTurno()">Guardar Turno</button>
      </div>
    </div>
  </div>

  <!-- MODAL CREAR / EDITAR CONTINGENCIA -->
  <div id="modalCont" class="modal-bg hidden" onclick="if(event.target===this)cerrarModalCont()">
    <div class="modal">
      <h3 style="margin-top:0;" id="contModalTitulo">Nueva Contingencia</h3>
      <input type="hidden" id="cId" value="" />
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;">
        <div class="form-row"><label>Fecha</label><input type="date" id="cFecha" /></div>
        <div class="form-row">
          <label>Categoría</label>
          <select id="cTipo">
            <option value="Permiso / Ausencia">Permiso / Ausencia</option>
            <option value="Mantención">Mantención</option>
            <option value="Avería en Ruta">Avería en Ruta</option>
            <option value="Pinchazo de Neumático">Pinchazo de Neumático</option>
            <option value="Frenada Brusca">Frenada Brusca</option>
            <option value="Incidente / Seguridad">Incidente / Seguridad</option>
            <option value="Otro">Otro</option>
          </select>
        </div>
      </div>
      <div style="display:grid;grid-template-columns:1.3fr 1fr;gap:8px;">
        <div class="form-row">
          <label>Conductor</label>
          <select id="cChofer" onchange="autocompletarUnidadCont()"></select>
        </div>
        <div class="form-row"><label>Unidad / Patente</label><input type="text" id="cUnidad" placeholder="Ej. WBGC99" /></div>
      </div>
      <div class="form-row">
        <label>Estado</label>
        <select id="cEstado">
          <option value="Abierto">Abierto</option>
          <option value="En Gestión">En Gestión</option>
          <option value="Resuelto">Resuelto</option>
        </select>
      </div>
      <div class="form-row"><label>Solución / Acción Tomada</label><textarea id="cSolucion" rows="2" placeholder="Describe qué ocurrió y la acción tomada..."></textarea></div>
      <div class="form-row"><label>Observaciones adicionales</label><input type="text" id="cObs" placeholder="Opcional..." /></div>
      <div style="display:flex;justify-content:flex-end;gap:8px;margin-top:12px;">
        <button onclick="cerrarModalCont()">Cancelar</button>
        <button class="btn-accent" onclick="guardarContingencia()">Guardar Registro</button>
      </div>
    </div>
  </div>

<script>
let DATA = null;
let MODAL_CTX = null;
let AUTO_REFRESH = true;
let PINCEL_ACTUAL = 'MODAL';
let FILTRO_HOY = 'TODOS';

function seleccionarPincel(est, btn) {
  PINCEL_ACTUAL = est;
  document.querySelectorAll('.pal-btn').forEach(b => { b.style.outline = 'none'; b.style.boxShadow = 'none'; });
  btn.style.outline = '2px solid #fff';
  btn.style.boxShadow = '0 0 10px rgba(255,255,255,.35)';
}

function setFiltroHoy(val, btn) {
  FILTRO_HOY = val;
  document.querySelectorAll('.fchip').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  renderOperacionHoy();
}

function toggleAutoRefresh() {
  AUTO_REFRESH = !AUTO_REFRESH;
  document.getElementById('liveText').textContent = AUTO_REFRESH ? 'AUTO-ACTUALIZACIÓN ON' : 'AUTO-ACTUALIZACIÓN PAUSADA';
}

function verTab(id, btn) {
  document.querySelectorAll('.tab').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  ['hoy','matriz','viaticos','flota','contingencias'].forEach(t => {
    document.getElementById('tab-' + t).classList.toggle('hidden', t !== id);
  });
}

function cambiarMes() {
  const ym = document.getElementById('mesSelect').value;
  const fInput = document.getElementById('fechaFocoInput');
  if (ym === '2026-12') fInput.value = '2026-12-01';
  else if (ym === '2026-11') fInput.value = '2026-11-30';
  else fInput.value = ym + '-01';
  cargarTodo();
}

async function cargarTodo() {
  const [y, m] = document.getElementById('mesSelect').value.split('-');
  const fFoco = document.getElementById('fechaFocoInput').value || '2026-12-02';
  const res = await fetch(`/api/dashboard?year=${y}&month=${m}&fecha_foco=${fFoco}`);
  DATA = await res.json();

  document.getElementById('fechaFocoInput').value = DATA.fecha_foco;
  document.getElementById('lblFechaFoco').textContent = DATA.fecha_foco_cl;
  document.getElementById('lblFechaManana').textContent = DATA.fecha_manana_cl;
  const syncTxt = DATA.ultima_sync && DATA.ultima_sync.timestamp ? ` • Sync Drive: ${DATA.ultima_sync.timestamp}` : '';
  document.getElementById('subtituloOperativo').textContent =
    `Coordinación de Hoy (${DATA.fecha_foco_cl}) • ${DATA.kpis.viajando_hoy} viajando • ${DATA.kpis.disponibles_sj} disponibles en San Javier${syncTxt}`;

  poblarFiltroTrios();
  renderKPIs();
  renderOperacionHoy();
  renderAlertasOrganicas();
  renderViaticos();
  renderMatriz();
  renderFlota();
  renderContingencias();
  buscarReemplazos();
}

function poblarFiltroTrios() {
  const sel = document.getElementById('filtroTrioMatriz');
  const actual = sel.value;
  const trios = [...new Set(DATA.matriz.map(m => m.trio))];
  sel.innerHTML = '<option value="TODOS">Todos los Tríos (' + trios.length + ')</option>' +
    trios.map(t => `<option value="${t}">${t}</option>`).join('');
  if ([...sel.options].some(o => o.value === actual)) sel.value = actual;
}

function renderKPIs() {
  const k = DATA.kpis;
  const totRet = k.retornos_carga + k.retornos_vacio;
  document.getElementById('kpiContainer').innerHTML = `
    <div class="kpi" style="--kpi-color:#3b82f6;"><div class="kpi-title">Viajando Hoy (${DATA.fecha_foco_cl})</div><div class="kpi-val" style="color:#60a5fa;">${k.viajando_hoy}</div><div class="kpi-sub">${k.ausentes_hoy} con ausencia hoy</div></div>
    <div class="kpi" style="--kpi-color:#f97316;"><div class="kpi-title">Retornos Hoy</div><div class="kpi-val" style="color:#fb923c;">${totRet}</div><div class="kpi-sub">${k.retornos_carga} con carga • ${k.retornos_vacio} vacíos</div></div>
    <div class="kpi" style="--kpi-color:#06b6d4;"><div class="kpi-title">Disponibles San Javier</div><div class="kpi-val" style="color:#22d3ee;">${k.disponibles_sj}</div><div class="kpi-sub">Sin carga CMPC asignada</div></div>
    <div class="kpi" style="--kpi-color:#8b5cf6;"><div class="kpi-title">Programados Mañana (${DATA.fecha_manana_cl})</div><div class="kpi-val" style="color:#c084fc;">${k.programados_manana}</div><div class="kpi-sub">Viajes agendados día siguiente</div></div>
    <div class="kpi" style="--kpi-color:#10b981;"><div class="kpi-title">Despachos Mes & Jornada</div><div class="kpi-val" style="color:#34d399;">${k.despachos_mes}</div><div class="kpi-sub">Cumplen: ${k.cumplen_jornada}/${k.total_activos} • Bono: $${k.total_bono_feriados.toLocaleString('es-CL')}</div></div>
  `;
}

function badgeEstadoOp(est, esAus) {
  const u = (est || '').toUpperCase();
  if (esAus) return `<span class="badge bad">${est}</span>`;
  if (u.includes('DISPONIBLE')) return `<span class="badge disp">Disponible San Javier</span>`;
  if (u.includes('RETORNO VAC')) return `<span class="badge vacio">Retorno Vacío</span>`;
  if (u.includes('RETORNO CON CARGA')) return `<span class="badge ret">Retorno con Carga</span>`;
  if (u.includes('RETORNO')) return `<span class="badge ret">${est}</span>`;
  if (u.includes('VIAJANDO') || u.includes('RUTA') || u.includes('CARGA') || u.includes('DESCARGAR')) return `<span class="badge ruta">${est}</span>`;
  return `<span class="badge lib">LIBRE</span>`;
}

function renderOperacionHoy() {
  const q = (document.getElementById('buscadorChofer').value || '').toLowerCase().trim();
  const matchQ = (o) => {
    if (!q) return true;
    const hay = `${o.nombre} ${o.tracto} ${o.trio} ${o.destino_hoy} ${o.trazabilidad} ${o.zona_retorno}`.toLowerCase();
    return hay.includes(q);
  };

  // Separar explícitamente los Disponibles en San Javier del resto de la flota en operación
  const dispList = DATA.operacion_hoy.filter(o => matchQ(o) && (o.estado_hoy || '').toUpperCase().includes('DISPONIBLE'));
  document.getElementById('cntDispSJ').textContent = dispList.length;
  document.getElementById('dispSJBody').innerHTML = dispList.length ? dispList.map(o => `
    <tr>
      <td><span class="trio-tag">${o.trio}</span></td>
      <td style="white-space:nowrap;"><strong>${o.nombre}</strong></td>
      <td style="white-space:nowrap;">${o.tracto} / ${o.remolque}</td>
      <td style="white-space:nowrap;color:#22d3ee;font-weight:700;">${o.hora_descarga || '<span style="color:var(--muted);">Sin hora</span>'}</td>
      <td><div class="traza-txt">${o.destino_hoy || 'San Javier (Sin carga CMPC)'}</div></td>
      <td><div class="traza-txt" style="color:#c084fc;">${o.programado_manana || '<span style="color:var(--muted);">-</span>'}</div></td>
      <td><button class="cell-btn" style="background:var(--surface2);color:var(--text);" onclick="abrirModal(${o.chofer_id},'${o.nombre.replace(/'/g,"\\'")}','${DATA.fecha_foco}','${DATA.fecha_foco_cl}','${o.estado_hoy}',${o.horas_hoy},4,4,'${o.ot_hoy}','${o.destino_hoy.replace(/'/g,"\\'")}',${o.bono_feriado_aplicado})">Editar</button></td>
    </tr>
  `).join('') : '<tr><td colspan="7" style="color:var(--muted);">Sin equipos en bloque DISPONIBLES para esta fecha. Pulsa "Sincronizar Drive (JSON)" para actualizar desde la planilla CMPC.</td></tr>';

  const lista = DATA.operacion_hoy.filter(o => {
    if (!matchQ(o)) return false;
    const u = (o.estado_hoy || '').toUpperCase();
    const tr = (o.tipo_retorno || '').toUpperCase();
    if (FILTRO_HOY === 'TODOS') return !u.includes('DISPONIBLE');
    if (FILTRO_HOY === 'VIAJANDO') return o.en_ruta && !u.includes('RETORNO') && !u.includes('DISPONIBLE');
    if (FILTRO_HOY === 'RET_CARGA') return u.includes('RETORNO CON CARGA') || tr.includes('RETORNO CON CARGA') || tr.includes('R-CARGA');
    if (FILTRO_HOY === 'RET_VACIO') return u.includes('RETORNO VAC') || tr.includes('RETORNO VAC');
    if (FILTRO_HOY === 'DISPONIBLE') return u.includes('DISPONIBLE');
    if (FILTRO_HOY === 'MANANA') return Boolean(o.programado_manana);
    if (FILTRO_HOY === 'AUSENCIA') return o.es_ausencia;
    return true;
  });

  document.getElementById('hoyBody').innerHTML = lista.map(o => {
    const esPorDesc = (o.tipo_retorno || '').toUpperCase().includes('POR DESCARGAR') || (o.estado_hoy || '').toUpperCase().includes('POR DESCARGAR');
    const lblZona = esPorDesc ? 'Descarga en' : 'Origen';
    const retCell = o.tipo_retorno
      ? `${badgeEstadoOp(o.tipo_retorno, false)}${o.zona_retorno ? `<div style="font-size:11px;color:var(--muted);margin-top:2px;">${lblZona}: ${o.zona_retorno}</div>` : ''}`
      : '<span style="color:var(--muted);">-</span>';
    const rutaCell = o.trazabilidad
      ? `<div class="traza-txt">${o.trazabilidad}</div>`
      : (o.destino_hoy ? `<div class="traza-txt">${o.destino_hoy}${o.ot_hoy ? ' <span style="color:#60a5fa;">(OT ' + o.ot_hoy + ')</span>' : ''}</div>` : '<span style="color:var(--muted);">-</span>');
    return `
    <tr>
      <td><span class="trio-tag">${o.trio}</span></td>
      <td style="white-space:nowrap;"><strong>${o.nombre}</strong></td>
      <td style="white-space:nowrap;">${o.tracto} / ${o.remolque}</td>
      <td>${badgeEstadoOp(o.estado_hoy, o.es_ausencia)}</td>
      <td style="white-space:nowrap;color:#fbbf24;font-weight:700;">${o.hora_descarga || '<span style="color:var(--muted);">-</span>'}</td>
      <td style="white-space:nowrap;color:#60a5fa;font-weight:500;">${o.hora_presentacion || '<span style="color:var(--muted);">-</span>'}</td>
      <td>${rutaCell}</td>
      <td>${retCell}</td>
      <td><div class="traza-txt" style="color:#c084fc;">${o.programado_manana || '<span style="color:var(--muted);">-</span>'}</div></td>
      <td><button class="cell-btn" style="background:var(--surface2);color:var(--text);" onclick="abrirModal(${o.chofer_id},'${o.nombre.replace(/'/g,"\\'")}','${DATA.fecha_foco}','${DATA.fecha_foco_cl}','${o.estado_hoy}',${o.horas_hoy},4,4,'${o.ot_hoy}','${o.destino_hoy.replace(/'/g,"\\'")}',${o.bono_feriado_aplicado})">Editar</button></td>
    </tr>
  `}).join('');
}

function renderAlertasOrganicas() {
  const visibles = DATA.alertas.filter(a => a.tipo !== 'PATENTE_PENDIENTE');
  document.getElementById('alertCount').textContent = visibles.length;
  if (!visibles.length) {
    document.getElementById('alertList').innerHTML = '<div class="badge ok">Operación en cumplimiento — Sin alertas activas</div>';
    return;
  }
  const grupos = {};
  visibles.forEach(a => {
    const cat = a.categoria || 'Operación';
    grupos[cat] = grupos[cat] || [];
    grupos[cat].push(a);
  });
  document.getElementById('alertList').innerHTML = Object.entries(grupos).map(([cat, items], idx) => `
    <div class="alerta-group">
      <div class="alerta-group-hdr" onclick="document.getElementById('grp-${idx}').classList.toggle('hidden')">
        <span>${cat}</span>
        <span class="badge ${items.some(i=>i.nivel==='CRITICA')?'bad':'ret'}">${items.length}</span>
      </div>
      <div id="grp-${idx}" class="${idx > 0 ? 'hidden' : ''}">
        ${items.slice(0, 12).map(a => `<div class="alerta-item ${a.nivel}">${a.detalle}</div>`).join('')}
      </div>
    </div>
  `).join('');
}

function renderViaticos() {
  document.getElementById('viaticosBody').innerHTML = DATA.conductores.map(c => {
    const barColor = c.horas_conduccion > 180 ? '#ef4444' : (c.horas_conduccion > 155 ? '#f59e0b' : '#10b981');
    return `
    <tr>
      <td><span class="trio-tag">${c.trio}</span></td>
      <td><strong>${c.nombre}</strong></td>
      <td>${c.tracto} / ${c.remolque}</td>
      <td>${c.vueltas}</td>
      <td>
        <strong style="color:${barColor};">${c.horas_conduccion} h</strong>
        <div class="prog-bar"><div class="prog-fill" style="width:${c.pct_conduccion}%;background:${barColor};"></div></div>
      </td>
      <td style="color:${c.saldo_conduccion<0?'#f87171':'#34d399'};font-weight:700;">${c.saldo_conduccion>=0?'+':''}${c.saldo_conduccion} h</td>
      <td style="color:${c.horas_espera>88?'#f87171':'#fbbf24'};">${c.horas_espera} h</td>
      <td>${c.horas_descanso} h</td>
      <td>${c.domingos_libres}</td>
      <td>${c.dias_ausencia} d</td>
      <td style="color:#f87171;">-$${c.viatico_descontado.toLocaleString('es-CL')}</td>
      <td>${c.feriados_trabajados} d</td>
      <td style="color:#34d399;">+$${c.bono_feriados.toLocaleString('es-CL')}</td>
      <td><span class="badge ${c.cumple?'ok':'bad'}">${c.cumple?'OK':'ALERTA'}</span></td>
    </tr>
  `}).join('');
}

function renderMatriz() {
  if (!DATA.matriz.length) return;
  const filtroTrio = document.getElementById('filtroTrioMatriz').value;
  const filasFiltradas = DATA.matriz.filter(m => filtroTrio === 'TODOS' || m.trio === filtroTrio);

  const diasHdr = DATA.matriz[0].dias.map(d => {
    const color = d.es_feriado ? '#34d399' : (d.es_domingo ? '#f87171' : (d.es_sabado ? '#fb923c' : '#94a3b8'));
    return `<th style="text-align:center;color:${color};min-width:48px;"><div>${d.dia}${d.es_feriado?'★':''}</div><div style="font-size:10px;">${d.dia_sem}</div></th>`;
  }).join('');

  const rows = filasFiltradas.map(m => {
    const tds = m.dias.map(d => {
      const u = (d.estado || '').toUpperCase();
      let cls = 'lib', lbl = 'LIB';
      if (d.es_ausencia) { cls = 'bad'; lbl = d.estado.slice(0,4).toUpperCase(); }
      else if (u.includes('DISPONIBLE')) { cls = 'disp'; lbl = 'DISP'; }
      else if (u.includes('RETORNO VAC')) { cls = 'vacio'; lbl = 'VAC'; }
      else if (u.includes('RETORNO')) { cls = 'ret'; lbl = 'RET'; }
      else if (d.en_camion) { cls = 'ruta'; lbl = 'RUTA'; }
      return `<td style="text-align:center;padding:4px;"><button class="cell-btn ${cls}" title="${d.fecha_cl}: ${d.estado} ${d.destino}" onclick="clicCeldaMatriz(${m.chofer_id},'${m.nombre.replace(/'/g,"\\'")}','${d.fecha}','${d.fecha_cl}','${d.estado}',${d.horas_conduccion},${d.horas_espera},${d.horas_descanso},'${d.ot}','${d.destino.replace(/'/g,"\\'")}',${d.bono_feriado_aplicado})">${lbl}</button></td>`;
    }).join('');
    return `<tr><td class="sticky-col"><span class="trio-tag">${m.trio}</span></td><td class="sticky-col-2"><strong>${m.nombre}</strong></td>${tds}</tr>`;
  }).join('');

  document.getElementById('matrizWrap').innerHTML = `<table><thead><tr><th class="sticky-col">Trío</th><th class="sticky-col-2">Conductor</th>${diasHdr}</tr></thead><tbody>${rows}</tbody></table>`;
}

async function clicCeldaMatriz(choferId, nombre, fechaIso, fechaCl, estado, hCond, hEsp, hDesc, ot, destino, bonoAplicado=false) {
  if (PINCEL_ACTUAL !== 'MODAL') {
    const est = PINCEL_ACTUAL;
    let hc = 0, he = 0, hd = 0;
    if (est === 'VIAJANDO HOY') { hc = 10; he = 4; hd = 4; }
    else if (est.includes('RETORNO')) { hc = 5; he = 2; hd = 2; }
    await fetch('/api/turno', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({ chofer_id: choferId, fecha: fechaIso, estado: est, horas_conduccion: hc, horas_espera: he, horas_descanso: hd })
    });
    cargarTodo();
    return;
  }
  abrirModal(choferId, nombre, fechaIso, fechaCl, estado, hCond, hEsp, hDesc, ot, destino, bonoAplicado);
}

function setModalEstado(est) {
  document.getElementById('mEstado').value = est;
  document.querySelectorAll('.m-chip').forEach(b => {
    const activo = b.dataset.val === est;
    b.style.background = activo ? 'var(--accent)' : 'var(--surface2)';
    b.style.color = activo ? '#fff' : 'var(--text)';
    b.style.borderColor = activo ? 'var(--accent)' : 'var(--border)';
  });
  ajustarHorasDefecto();
}

function abrirModal(choferId, nombre, fechaIso, fechaCl, estado, hCond, hEsp, hDesc, ot, destino, bonoAplicado=false) {
  MODAL_CTX = { chofer_id: choferId, fecha: fechaIso };
  document.getElementById('modalTitulo').textContent = `${nombre} — ${fechaCl}`;
  const validos = ['VIAJANDO HOY','RETORNO CON CARGA','RETORNO VACÍO','DISPONIBLE SAN JAVIER','LIBRE','Permiso','Licencia Médica','Vacaciones','Taller'];
  const estInit = validos.includes(estado) ? estado : 'VIAJANDO HOY';
  setModalEstado(estInit);
  if (hCond > 0) document.getElementById('mHCond').value = hCond;
  if (hEsp > 0) document.getElementById('mHEsp').value = hEsp;
  if (hDesc > 0) document.getElementById('mHDesc').value = hDesc;
  document.getElementById('mOt').value = ot || '';
  document.getElementById('mDestino').value = destino || '';
  document.getElementById('mBonoFeriado').checked = Boolean(bonoAplicado);
  document.getElementById('modalTurno').classList.remove('hidden');
}

function cerrarModal() { document.getElementById('modalTurno').classList.add('hidden'); }

function ajustarHorasDefecto() {
  const est = document.getElementById('mEstado').value;
  if (est === 'VIAJANDO HOY') { document.getElementById('mHCond').value = 10; document.getElementById('mHEsp').value = 4; document.getElementById('mHDesc').value = 4; }
  else if (est.includes('RETORNO')) { document.getElementById('mHCond').value = 5; document.getElementById('mHEsp').value = 2; document.getElementById('mHDesc').value = 2; }
  else { document.getElementById('mHCond').value = 0; document.getElementById('mHEsp').value = 0; document.getElementById('mHDesc').value = 0; }
}

async function guardarModalTurno() {
  await fetch('/api/turno', {
    method: 'POST',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({
      chofer_id: MODAL_CTX.chofer_id,
      fecha: MODAL_CTX.fecha,
      estado: document.getElementById('mEstado').value,
      horas_conduccion: parseFloat(document.getElementById('mHCond').value || '0'),
      horas_espera: parseFloat(document.getElementById('mHEsp').value || '0'),
      horas_descanso: parseFloat(document.getElementById('mHDesc').value || '0'),
      ot: document.getElementById('mOt').value,
      destino: document.getElementById('mDestino').value,
      bono_feriado_aplicado: document.getElementById('mBonoFeriado').checked,
    })
  });
  cerrarModal();
  cargarTodo();
}

function renderFlota() {
  const triosOps = ['T01','T02','T03','T04','T05','T06','T07','T08','T09','T10','T11','RESERVA','VOL','INACTIVO'];
  const estadosOps = ['Activo', 'Inactivo', 'Reserva', 'Licencia Médica', 'Vacaciones'];
  document.getElementById('flotaBody').innerHTML = DATA.conductores.map(c => {
    const tActual = (c.trio || 'T01').toUpperCase();
    const tLista = triosOps.includes(tActual) ? triosOps : [tActual, ...triosOps];
    const eActual = c.estado_chofer || 'Activo';
    const eLista = estadosOps.some(e => e.toLowerCase() === eActual.toLowerCase()) ? estadosOps : [eActual, ...estadosOps];
    return `
    <tr>
      <td>
        <select id="trio-${c.id}" style="font-weight:700;color:#f97316;padding:6px 8px;">
          ${tLista.map(t => `<option value="${t}" ${t===tActual?'selected':''}>${t}</option>`).join('')}
        </select>
      </td>
      <td><input id="nm-${c.id}" value="${c.nombre}" style="width:230px;font-weight:700;"></td>
      <td>${c.tipo_equipo}</td>
      <td><input id="tr-${c.id}" value="${c.tracto}" style="width:105px;"></td>
      <td><input id="rm-${c.id}" value="${c.remolque}" style="width:105px;"></td>
      <td>
        <select id="est-${c.id}" style="padding:6px 8px;font-weight:700;color:${c.activo?'#34d399':'#f87171'};">
          ${eLista.map(e => `<option value="${e}" ${e.toLowerCase()===eActual.toLowerCase()?'selected':''}>${e}</option>`).join('')}
        </select>
      </td>
      <td style="white-space:nowrap;">
        <button class="btn-accent" onclick="guardarFlota(${c.id})" style="margin-right:4px;">Guardar</button>
        <button class="btn-danger" onclick="eliminarChofer(${c.id}, '${c.nombre.replace(/'/g,"\\'")}')">Eliminar 🔒</button>
      </td>
    </tr>
  `}).join('');
}

async function guardarFlota(id) {
  const res = await fetch('/api/flota/' + id, {
    method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({
      trio: document.getElementById('trio-' + id).value,
      nombre_completo: document.getElementById('nm-' + id).value,
      tracto: document.getElementById('tr-' + id).value,
      remolque: document.getElementById('rm-' + id).value,
      estado: document.getElementById('est-' + id).value
    })
  });
  if (res.ok) await cargarTodo();
}

async function eliminarChofer(id, nombre) {
  const clave = prompt('Eliminar conductor "' + nombre + '" y su programación. Ingrese la Clave Maestra:');
  if (clave === null) return;
  const res = await fetch('/api/flota/' + id, {
    method: 'DELETE',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({ master_key: clave })
  });
  const d = await res.json();
  if (!res.ok) {
    alert(d.error || 'No autorizado.');
    return;
  }
  await cargarTodo();
}

// === CONTINGENCIAS CRUD + CLAVE MAESTRA ===
function renderContingencias() {
  const rows = DATA.contingencias.length ? DATA.contingencias.map(b => {
    const estCls = b.estado === 'Resuelto' ? 'ok' : (b.estado === 'En Gestión' ? 'ret' : 'bad');
    return `
    <tr>
      <td style="white-space:nowrap;">${b.fecha}</td>
      <td><span class="badge ruta">${b.tipo}</span></td>
      <td><strong>${b.chofer_afectado}</strong></td>
      <td>${b.unidad || '-'}</td>
      <td><div class="traza-txt">${b.solucion}${b.observaciones ? `<div style="color:var(--muted);font-size:11px;">${b.observaciones}</div>` : ''}</div></td>
      <td><span class="badge ${estCls}">${b.estado}</span></td>
      <td style="white-space:nowrap;">
        <button class="cell-btn" style="background:var(--surface2);color:var(--text);margin-right:4px;" onclick='abrirModalContingencia(${JSON.stringify(b)})'>Editar</button>
        <button class="cell-btn btn-danger" onclick="eliminarContingencia(${b.id})">Borrar 🔒</button>
      </td>
    </tr>`;
  }).join('') : '<tr><td colspan="7" style="color:var(--muted);">Sin contingencias registradas.</td></tr>';
  document.getElementById('contBody').innerHTML = rows;
}

function abrirModalContingencia(item) {
  const selCh = document.getElementById('cChofer');
  selCh.innerHTML = '<option value="">-- Seleccionar conductor --</option>' +
    DATA.conductores.map(c => `<option value="${c.nombre}" data-unidad="${c.tracto}">${c.nombre} (${c.trio})</option>`).join('') +
    '<option value="Otro / General">Otro / General</option>';

  if (item) {
    document.getElementById('contModalTitulo').textContent = 'Editar Contingencia #' + item.id;
    document.getElementById('cId').value = item.id;
    document.getElementById('cFecha').value = item.fecha_iso || DATA.fecha_foco;
    document.getElementById('cTipo').value = item.tipo || 'Permiso / Ausencia';
    if (![...selCh.options].some(o => o.value === item.chofer_afectado) && item.chofer_afectado) {
      selCh.innerHTML += `<option value="${item.chofer_afectado}">${item.chofer_afectado}</option>`;
    }
    selCh.value = item.chofer_afectado || '';
    document.getElementById('cUnidad').value = item.unidad || '';
    document.getElementById('cEstado').value = item.estado || 'Abierto';
    document.getElementById('cSolucion').value = item.solucion || '';
    document.getElementById('cObs').value = item.observaciones || '';
  } else {
    document.getElementById('contModalTitulo').textContent = 'Nueva Contingencia';
    document.getElementById('cId').value = '';
    document.getElementById('cFecha').value = DATA.fecha_foco;
    document.getElementById('cTipo').value = 'Permiso / Ausencia';
    selCh.value = '';
    document.getElementById('cUnidad').value = '';
    document.getElementById('cEstado').value = 'Abierto';
    document.getElementById('cSolucion').value = '';
    document.getElementById('cObs').value = '';
  }
  document.getElementById('modalCont').classList.remove('hidden');
}

function autocompletarUnidadCont() {
  const sel = document.getElementById('cChofer');
  const opt = sel.options[sel.selectedIndex];
  if (opt && opt.dataset.unidad && opt.dataset.unidad !== 'PENDIENTE') {
    document.getElementById('cUnidad').value = opt.dataset.unidad;
  }
}

function cerrarModalCont() { document.getElementById('modalCont').classList.add('hidden'); }

async function guardarContingencia() {
  const id = document.getElementById('cId').value;
  const body = {
    fecha: document.getElementById('cFecha').value,
    tipo: document.getElementById('cTipo').value,
    chofer_afectado: document.getElementById('cChofer').value,
    unidad: document.getElementById('cUnidad').value,
    estado: document.getElementById('cEstado').value,
    solucion: document.getElementById('cSolucion').value,
    observaciones: document.getElementById('cObs').value,
  };
  const url = id ? `/api/contingencia/${id}` : '/api/contingencia';
  const method = id ? 'PUT' : 'POST';
  await fetch(url, { method, headers: {'Content-Type': 'application/json'}, body: JSON.stringify(body) });
  cerrarModalCont();
  await cargarTodo();
}

async function eliminarContingencia(id) {
  const clave = prompt('Registro protegido. Ingrese la Clave Maestra para eliminar la contingencia #' + id + ':');
  if (clave === null) return;
  const res = await fetch(`/api/contingencia/${id}`, {
    method: 'DELETE',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({ master_key: clave })
  });
  const d = await res.json();
  if (!res.ok) {
    alert(d.error || 'No autorizado.');
    return;
  }
  await cargarTodo();
}

async function agregarFeriado() {
  const fecha = document.getElementById('feriadoManualInput').value;
  if (!fecha) return alert('Selecciona una fecha primero.');
  const descripcion = prompt('Nombre del feriado:', 'Feriado Operacional') || 'Feriado Operacional';
  await fetch('/api/feriados', {
    method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({ fecha, descripcion })
  });
  cargarTodo();
}

async function buscarReemplazos() {
  const fecha = DATA.fecha_foco;
  const res = await fetch(`/api/reemplazos?fecha=${fecha}`);
  const d = await res.json();
  document.getElementById('reempList').innerHTML = d.candidatos.length
    ? d.candidatos.slice(0, 8).map(c => `<div style="padding:7px 0;border-bottom:1px solid var(--border);font-size:12.5px;display:flex;justify-content:space-between;">
        <span><span class="trio-tag">${c.trio}</span> <strong>${c.nombre}</strong> (${c.tracto})</span>
        <span style="color:#34d399;font-weight:700;">+${c.holgura}h disp.</span>
      </div>`).join('')
    : '<div class="badge bad">Sin choferes libres hoy y mañana. Activar volante.</div>';
}

async function sincronizarDrive() {
  const [y, m] = document.getElementById('mesSelect').value.split('-');
  const btn = document.getElementById('btnSyncTop');
  const st = document.getElementById('driveSyncStatus');
  btn.disabled = true;
  btn.textContent = 'Sincronizando...';
  st.textContent = 'Leyendo CMPC (Cols A–J) y COORDINACION_CMCP.xlsx desde Google Drive...';
  try {
    const res = await fetch(`/api/drive/sync?year=${y}&month=${m}`);
    const d = await res.json();
    if (d.status !== 'ok') {
      st.innerHTML = `<span style="color:#f87171;">Error: ${d.error}</span>`;
      return;
    }
    st.innerHTML = `<span style="color:#34d399;">Sincronizado OK (${d.ultima_actualizacion})</span> • Leídos: <b>${d.total_registros_leidos}</b> • Turnos actualizados: <b>${d.turnos_actualizados}</b> • Alertas: <b>${d.alertas_count}</b>`;
    document.getElementById('driveAlertsBox').innerHTML = d.alertas.length
      ? d.alertas.map(a => `<div class="alerta-item ${a.nivel}"><strong>[${a.categoria}]</strong> ${a.detalle}</div>`).join('')
      : '<div class="badge ok">Sin inconsistencias en las planillas de Drive</div>';
    document.getElementById('driveCrucesBody').innerHTML = d.cruces.length
      ? d.cruces.map(c => `<tr><td>${c.fecha}</td><td>${c.fuente}</td><td>${c.hoja}</td><td><strong>${c.chofer_tms}</strong></td><td><span class="trio-tag">${c.trio}</span></td><td>${c.patente}</td><td>${c.ot || '-'}</td><td>${c.destino || '-'}</td><td><span class="badge ruta">${c.estado_tms}</span></td></tr>`).join('')
      : '<tr><td colspan="9" style="color:var(--muted);">No se encontraron registros en este mes.</td></tr>';
    await cargarTodo();
  } finally {
    btn.disabled = false;
    btn.textContent = 'Sincronizar Drive (JSON)';
  }
}

function copiarWhatsapp() {
  const k = DATA.kpis;
  const txt = `*TMS TRANSPORTES MIMBRAL — ${DATA.fecha_foco_cl}*\n` +
    `• Viajando Hoy: ${k.viajando_hoy} | Ausentes: ${k.ausentes_hoy}\n` +
    `• Retornos Hoy: ${k.retornos_carga} con carga / ${k.retornos_vacio} vacíos\n` +
    `• Disponibles San Javier: ${k.disponibles_sj}\n` +
    `• Programados Mañana (${DATA.fecha_manana_cl}): ${k.programados_manana}\n` +
    `• Despachos Mes: ${k.despachos_mes} | Cumplimiento Jornada: ${k.cumplen_jornada}/${k.total_activos}`;
  navigator.clipboard.writeText(txt);
  alert('Reporte copiado al portapapeles.');
}

document.getElementById('fechaFocoInput').value = '2026-12-02';
cargarTodo();
setInterval(() => {
  if (AUTO_REFRESH && document.getElementById('modalTurno').classList.contains('hidden') && document.getElementById('modalCont').classList.contains('hidden')) {
    cargarTodo();
  }
}, 60000);
</script>
</body>
</html>
"""

with app.app_context():
    init_db()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000)
