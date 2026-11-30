import os
import io
import re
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
# PARÁMETROS LEGALES Y OPERACIONALES (ART. 25 BIS CHILE)
# ==============================================================================
MAX_CONDUCCION_DIA = 10.0       # Máximo 10,0 h conducción diaria
MAX_CONDUCCION_MES = 180.0      # Máximo 180,0 h conducción mensual (Art. 25 bis)
MAX_ESPERA_MES = 88.0           # Máximo 88,0 h espera mensual (separada de las 180 h)
TRAMO_CONTINUO_MAX = 5.0        # Máximo 5,0 h continuas sin descanso
DESCANSO_CADA_5H = 2.0          # Descanso mínimo de 2,0 h cada 5,0 h conducidas
DESCANSO_POR_HORA = 0.4         # 24 minutos por cada hora conducida
MIN_DOMINGOS_LIBRES = 2         # Mínimo 2 domingos libres al mes

VALOR_VIATICO_DIA = 11000       # $11.000 CLP/día (descontado por día de ausencia)
VALOR_FERIADO_DIA = 40000       # $40.000 CLP/día trabajado en feriado

ESTADOS_AUSENCIA = ["Permiso", "Licencia Médica", "Vacaciones", "Taller", "Otro"]
AUSENCIA_NORMALIZADA = {
    "PERMISO": "Permiso",
    "PERMISO POR DUELO": "Permiso",
    "LICENCIA": "Licencia Médica",
    "LICENCIA MEDICA": "Licencia Médica",
    "LICENCIA MÉDICA": "Licencia Médica",
    "VACACIONES": "Vacaciones",
    "TALLER": "Taller",
    "OTRO": "Otro",
}
ESTADOS_LIBRES = {"", "LIBRE", "L", "DESCANSO", "DESC", "FERIADO", "OFF", "SIN PROGRAMA", "SIN_REGISTRO"}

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
    "SEP": 9, "SEPT": 9, "SEPTIEMBRE": 9, "SETIEMBRE": 9,
    "OCT": 10, "OCTUBRE": 10,
    "NOV": 11, "NOVIEMBRE": 11, "NOVIEBRE": 11,
    "DIC": 12, "DICIEMBRE": 12,
}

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


class ProgramacionDiaria(db.Model):
    __tablename__ = "programacion_diaria"
    id = db.Column(db.Integer, primary_key=True)
    fecha = db.Column(db.Date, nullable=False)
    chofer_id = db.Column(db.Integer, db.ForeignKey("choferes.id"), nullable=False)
    estado_turno = db.Column(db.String(40), default="LIBRE")
    tipo_retorno = db.Column(db.String(60), default="")
    hora_presentacion = db.Column(db.String(32), default="")
    destino = db.Column(db.String(120), default="")
    ot = db.Column(db.String(40), default="")
    horas_conduccion = db.Column(db.Float, nullable=True)
    horas_espera = db.Column(db.Float, nullable=True)
    horas_descanso = db.Column(db.Float, nullable=True)
    max_tramo_continuo = db.Column(db.Float, nullable=True)
    observacion = db.Column(db.String(255), default="")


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
    tipo = db.Column(db.String(64), default="Reemplazo")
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
        ]
        for stmt in alter_stmts:
            try:
                db.session.execute(text(stmt))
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
# HELPERS DE NORMALIZACIÓN, FECHAS DD-MM-YYYY Y GOOGLE DRIVE JSON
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


def normalizar_texto(val: str) -> str:
    if not val:
        return ""
    s = str(val).upper().strip()
    s = (
        s.replace("Á", "A").replace("É", "E").replace("Í", "I")
         .replace("Ó", "O").replace("Ú", "U").replace("Ñ", "N")
    )
    return re.sub(r"\s+", " ", s)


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
    return bool(re.fullmatch(r"(?:CMPC|CMCP|DYC|STGO|VALPO|SAI|MAULE|CORONEL|LOTA|VI|RUTA|RET)\d{1,3}", patente_norm))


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
    # 1) DD-MM-YYYY o DD/MM/YYYY
    m = re.search(r"\b(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})\b", txt)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if y < 100:
            y += 2000
        if 1 <= mo <= 12 and 1 <= d <= 31:
            return f"{y:04d}-{mo:02d}-{d:02d}"
    # 2) YYYY-MM-DD
    m = re.search(r"\b(\d{4})-(\d{2})-(\d{2})\b", txt)
    if m:
        return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    # 3) Texto español: 'SABADO 28 NOVIEMBRE', 'LUNES 30 NOV', '18 NOVIEBRE'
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
    # DD-MM o DD/MM
    m_dm = re.search(r"\b(\d{1,2})[-/](\d{1,2})\b", t_norm)
    if m_dm:
        d, mo = int(m_dm.group(1)), int(m_dm.group(2))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            return f"{year:04d}-{mo:02d}-{d:02d}"
    # Mes en español + día opcional
    for nom_mes, num_mes in MESES_ES.items():
        if re.search(rf"\b{nom_mes}\b", t_norm):
            m_d = re.search(r"\b(\d{1,2})\b", t_norm)
            dia = int(m_d.group(1)) if m_d and 1 <= int(m_d.group(1)) <= 31 else 1
            return f"{year:04d}-{num_mes:02d}-{dia:02d}"
    # Solo día de semana + número (ej. "LUNES 30", "SABADO 28") -> asume mes seleccionado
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


def parsear_coordinacion_cmcp(xlsx_bytes: bytes, year: int, month: int):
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
                semi_raw = row[col_map["remolque"]] if "remolque" in col_map and col_map["remolque"] < len(row) else ""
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
                    "remolque": normalizar_patente(str(semi_raw)),
                    "ot": limpiar_ot(ot_raw),
                    "destino": str(dest_raw).strip() if dest_raw is not None else "",
                    "tipo_mov": "IDA_TRONCAL",
                })
    finally:
        wb.close()

    return registros


def parsear_cmpc_retornos(xlsx_bytes: bytes, year: int, month: int):
    t0 = time.monotonic()
    max_segundos = 22.0
    max_filas_por_hoja = 1200

    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), read_only=True, data_only=True)
    registros = []
    prefijo = f"{year}-{month:02d}-"
    patente_re = re.compile(r"\b([A-Z]{2,4}\s*-?\s*\d{2,4})\b")
    chofer_re = re.compile(r"^[A-ZÁÉÍÓÚÑ]\.[A-ZÁÉÍÓÚÑa-z]+")

    try:
        for ws in wb.worksheets:
            if time.monotonic() - t0 > max_segundos:
                break
            fecha_hoja = extraer_fecha_hoja(ws.title, year, month)
            ventana = deque(maxlen=6)
            filas_vistas = 0
            fecha_bloque = fecha_hoja

            for row in ws.iter_rows(values_only=True):
                filas_vistas += 1
                if filas_vistas > max_filas_por_hoja:
                    break
                if (filas_vistas & 127) == 0 and (time.monotonic() - t0 > max_segundos):
                    break
                if not row:
                    continue

                no_vacios = [v for v in row if v is not None and str(v).strip() != ""]
                if not no_vacios:
                    continue
                ventana.append(no_vacios[:12])

                for val in no_vacios[:12]:
                    txt = str(val).strip()
                    if len(txt) < 3 or len(txt) > 120:
                        continue
                    f_celda = parsear_fecha_iso(txt, default_year=year)
                    if f_celda:
                        fecha_bloque = f_celda

                    txt_up = txt.upper()
                    es_retorno = ("RETORNO" in txt_up) or ("RET." in txt_up)
                    es_chofer_compacto = bool(chofer_re.match(txt))

                    if es_retorno or es_chofer_compacto:
                        f_detectada = f_celda
                        if not f_detectada:
                            for prev_vals in reversed(ventana):
                                for c_val in prev_vals:
                                    f_tmp = parsear_fecha_iso(c_val, default_year=year)
                                    if f_tmp:
                                        f_detectada = f_tmp
                                        break
                                if f_detectada:
                                    break
                        if not f_detectada:
                            f_detectada = fecha_bloque or fecha_hoja
                        if not f_detectada or not f_detectada.startswith(prefijo):
                            continue

                        patente_cercana = ""
                        for c_val in no_vacios[:12]:
                            m_pat = patente_re.search(str(c_val).upper())
                            if m_pat:
                                cand_pat = normalizar_patente(m_pat.group(1))
                                if not es_codigo_zona_o_destino(cand_pat):
                                    patente_cercana = cand_pat
                                    break

                        registros.append({
                            "fuente": "CMPC",
                            "hoja": ws.title,
                            "fecha": f_detectada,
                            "conductor_raw": txt,
                            "conductor_norm": normalizar_texto(txt),
                            "patente": patente_cercana,
                            "remolque": "",
                            "ot": "",
                            "destino": txt,
                            "tipo_mov": "RETORNO" if es_retorno else "MOVIMIENTO_CMPC",
                        })
                        break
    finally:
        try:
            wb.close()
        except Exception:
            pass

    return registros


def _resolver_chofer_exacto(c_norm: str, choferes_db):
    if not c_norm:
        return None
    tokens_busqueda = [t for t in re.split(r"[\s.]+", c_norm) if len(t) > 1]
    if not tokens_busqueda:
        return None

    mejor = None
    mejor_score = 0
    for ch in choferes_db:
        n_db = normalizar_texto(ch.nombre_corto)
        nc_db = normalizar_texto(ch.nombre_completo)
        if not n_db and not nc_db:
            continue
        if c_norm == n_db or (nc_db and c_norm == nc_db):
            return ch

        toks_db = [t for t in re.split(r"[\s.]+", n_db) if len(t) > 1]
        if not toks_db:
            continue
        apellido_db = toks_db[-1]
        inicial_db = toks_db[0][0] if toks_db[0] else ""
        if apellido_db not in tokens_busqueda:
            continue

        inicial_planilla = tokens_busqueda[0][0] if tokens_busqueda[0] else ""
        coincide_nombre = (
            (inicial_db and inicial_planilla and inicial_db == inicial_planilla)
            or any(t.startswith(inicial_db) and len(t) > 2 for t in tokens_busqueda if inicial_db)
            or any(len(t) > 2 and t in c_norm for t in toks_db[:-1])
        )
        if len(toks_db) >= 2 and not coincide_nombre:
            continue

        score = 2 + (1 if coincide_nombre else 0)
        if score > mejor_score:
            mejor_score = score
            mejor = ch
    return mejor


def auditar_y_cruzar_drive(choferes_db, progs_db, year: int, month: int, persistir: bool = True):
    """
    Sincroniza COORDINACION_CMCP.xlsx y CMPC desde Drive para el mes (year, month),
    actualiza los turnos detectados en PostgreSQL (sin sobrescribir ausencias manuales)
    y retorna el cruce limpio + alertas orgánicas.
    """
    service = construir_servicio_drive_readonly()
    meta_coord = _buscar_archivo_drive(service, "COORDINACION_CMCP.xlsx", "DRIVE_FILE_ID_COORDINACION")
    meta_cmpc = _buscar_archivo_drive(service, "CMPC", "DRIVE_FILE_ID_CMPC")

    bytes_coord = _descargar_xlsx_bytes(service, meta_coord)
    bytes_cmpc = _descargar_xlsx_bytes(service, meta_cmpc)

    recs_coord = parsear_coordinacion_cmcp(bytes_coord, year, month)
    recs_cmpc = parsear_cmpc_retornos(bytes_cmpc, year, month)
    todos_recs = recs_coord + recs_cmpc

    recs_unicos = []
    vistos_reg = set()
    for r in todos_recs:
        clave_r = (r["fuente"], r["fecha"], r["conductor_norm"], r["patente"], r["ot"], r["tipo_mov"])
        if clave_r in vistos_reg:
            continue
        vistos_reg.add(clave_r)
        recs_unicos.append(r)

    por_patente = {}
    for ch in choferes_db:
        p_tr = normalizar_patente(ch.tracto)
        if p_tr and not es_codigo_zona_o_destino(p_tr) and p_tr != "PENDIENTE":
            por_patente[p_tr] = ch

    prog_index = {(p.chofer_id, p.fecha.isoformat()): p for p in progs_db}

    alertas_auditoria = []
    alertas_vistas = set()
    ots_por_fecha = {}
    cruces_validados = []
    turnos_actualizados = 0

    def add_alerta(alerta_obj):
        sig = (alerta_obj["tipo"], alerta_obj["detalle"])
        if sig not in alertas_vistas:
            alertas_vistas.add(sig)
            alertas_auditoria.append(alerta_obj)

    for rec in recs_unicos:
        fecha_iso = rec["fecha"]
        fecha_cl = formatear_fecha_cl(fecha_iso)
        pat = rec["patente"]
        c_norm = rec["conductor_norm"]

        ch_by_name = _resolver_chofer_exacto(c_norm, choferes_db)
        ch_by_pat = por_patente.get(pat) if pat else None

        if ch_by_name and ch_by_pat and ch_by_name.id != ch_by_pat.id:
            pat_chofer_db = normalizar_patente(ch_by_name.tracto)
            if pat_chofer_db and pat_chofer_db != pat:
                add_alerta({
                    "nivel": "CRITICA",
                    "categoria": "Flota y Patentes",
                    "tipo": "CRUCE_CHOFER_PATENTE",
                    "fecha": fecha_cl,
                    "fuente": rec["fuente"],
                    "ot": rec["ot"],
                    "detalle": (
                        f"{fecha_cl} ({rec['hoja']}): '{rec['conductor_raw']}' tiene asignado {ch_by_name.tracto} en TMS, "
                        f"pero figura con patente {pat} ({ch_by_pat.nombre_corto})."
                    )
                })
        elif pat and not ch_by_pat and not ch_by_name:
            add_alerta({
                "nivel": "ALTA",
                "categoria": "Flota y Patentes",
                "tipo": "PATENTE_NO_ENCONTRADA",
                "fecha": fecha_cl,
                "fuente": rec["fuente"],
                "ot": rec["ot"],
                "detalle": f"{fecha_cl} ({rec['hoja']}): Patente '{pat}' no registrada en maestra ({rec['conductor_raw']})."
            })

        ot_val = limpiar_ot(rec.get("ot"))
        if ot_val:
            clave_ot = (ot_val, fecha_iso)
            firma_actual = (c_norm, pat)
            if clave_ot in ots_por_fecha and ots_por_fecha[clave_ot] != firma_actual:
                add_alerta({
                    "nivel": "CRITICA",
                    "categoria": "Coordinación y OTs",
                    "tipo": "OT_DUPLICADA",
                    "fecha": fecha_cl,
                    "fuente": rec["fuente"],
                    "ot": ot_val,
                    "detalle": f"{fecha_cl} ({rec['hoja']}): OT {ot_val} duplicada con distintos datos ({rec['conductor_raw']} / {pat})."
                })
            else:
                ots_por_fecha[clave_ot] = firma_actual

        ch_resuelto = ch_by_name or ch_by_pat
        if ch_resuelto:
            prog_db = prog_index.get((ch_resuelto.id, fecha_iso))
            est_db = (prog_db.estado_turno or "LIBRE").strip().upper() if prog_db else "SIN_REGISTRO"

            if est_db in ("PERMISO", "LICENCIA MEDICA", "LICENCIA MÉDICA", "VACACIONES", "TALLER"):
                add_alerta({
                    "nivel": "CRITICA",
                    "categoria": "Ausencias vs Ruta",
                    "tipo": "TRABAJO_EN_AUSENCIA",
                    "fecha": fecha_cl,
                    "fuente": rec["fuente"],
                    "ot": ot_val,
                    "detalle": (
                        f"{fecha_cl} ({rec['hoja']}): {ch_resuelto.nombre_corto} figura con '{prog_db.estado_turno}' "
                        f"en TMS pero registra {rec['tipo_mov']} ({pat or ch_resuelto.tracto})."
                    )
                })
            elif persistir:
                nuevo_estado = "RETORNO" if rec["tipo_mov"] == "RETORNO" else "EN RUTA"
                if not prog_db:
                    prog_db = ProgramacionDiaria(
                        chofer_id=ch_resuelto.id,
                        fecha=date.fromisoformat(fecha_iso),
                        estado_turno=nuevo_estado,
                        destino=rec.get("destino", "")[:120],
                        ot=ot_val[:40],
                        horas_conduccion=5.0 if nuevo_estado == "RETORNO" else 10.0,
                        horas_espera=2.0 if nuevo_estado == "RETORNO" else 4.0,
                        horas_descanso=2.0 if nuevo_estado == "RETORNO" else 4.0,
                        max_tramo_continuo=5.0,
                    )
                    db.session.add(prog_db)
                    prog_index[(ch_resuelto.id, fecha_iso)] = prog_db
                    turnos_actualizados += 1
                else:
                    if est_db in ESTADOS_LIBRES or (est_db == "EN RUTA" and nuevo_estado == "RETORNO"):
                        prog_db.estado_turno = nuevo_estado
                    if ot_val and not prog_db.ot:
                        prog_db.ot = ot_val[:40]
                    if rec.get("destino") and not prog_db.destino:
                        prog_db.destino = rec["destino"][:120]
                    if prog_db.horas_conduccion is None:
                        prog_db.horas_conduccion = 5.0 if nuevo_estado == "RETORNO" else 10.0
                        prog_db.horas_espera = 2.0 if nuevo_estado == "RETORNO" else 4.0
                        prog_db.horas_descanso = 2.0 if nuevo_estado == "RETORNO" else 4.0
                        prog_db.max_tramo_continuo = 5.0
                    turnos_actualizados += 1

            cruces_validados.append({
                "fecha": fecha_cl,
                "fuente": rec["fuente"],
                "hoja": rec["hoja"],
                "chofer_tms": ch_resuelto.nombre_corto,
                "trio": ch_resuelto.trio,
                "patente": pat or ch_resuelto.tracto,
                "ot": ot_val,
                "destino": rec.get("destino", ""),
                "tipo_mov": rec["tipo_mov"],
                "estado_tms": prog_db.estado_turno if prog_db else est_db,
            })

    if persistir and turnos_actualizados > 0:
        db.session.commit()

    return {
        "status": "ok",
        "periodo": f"{month:02d}-{year}",
        "archivos": {
            "coordinacion_cmcp": {"name": meta_coord.get("name"), "modifiedTime": meta_coord.get("modifiedTime"), "registros": len(recs_coord)},
            "cmpc": {"name": meta_cmpc.get("name"), "modifiedTime": meta_cmpc.get("modifiedTime"), "registros": len(recs_cmpc)},
        },
        "total_registros_leidos": len(recs_unicos),
        "turnos_actualizados": turnos_actualizados,
        "cruces_count": len(cruces_validados),
        "alertas_count": len(alertas_auditoria),
        "alertas": alertas_auditoria,
        "cruces": cruces_validados[:120],
    }


# ==============================================================================
# CÁLCULO OPERACIONAL Y ART. 25 BIS
# ==============================================================================
def normalizar_ausencia(estado_raw: str):
    if not estado_raw:
        return None
    clave = estado_raw.strip().upper()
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

    tracto_val = (chofer.tracto or "PENDIENTE").strip().upper()
    semi_val = (chofer.semirremolque or "PENDIENTE").strip().upper()
    if chofer.es_activo and (tracto_val in ("", "PENDIENTE", "SIN ASIGNAR") or semi_val in ("", "PENDIENTE", "SIN ASIGNAR")):
        alertas.append({
            "nivel": "MEDIA",
            "categoria": "Flota y Patentes",
            "tipo": "PATENTE_PENDIENTE",
            "conductor": chofer.nombre_corto,
            "trio": chofer.trio,
            "fecha": f"{month:02d}-{year}",
            "detalle": f"{chofer.nombre_corto} ({chofer.trio}): patente tracto/semirremolque pendiente."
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
                    "conductor": chofer.nombre_corto,
                    "trio": chofer.trio,
                    "fecha": f_cl,
                    "detalle": f"{chofer.nombre_corto} ({chofer.trio}) tiene '{ausencia_cat}' el {f_cl} pero registra horas en camión."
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

            if f_str in domingos_mes:
                domingos_trabajados.add(f_str)
            if f_str in feriados_mes:
                dias_feriados_trabajados += 1

            if h_cond > MAX_CONDUCCION_DIA:
                alertas.append({
                    "nivel": "CRITICA",
                    "categoria": "Jornada Art. 25 bis",
                    "tipo": "EXCESO_DIARIO_10H",
                    "conductor": chofer.nombre_corto,
                    "trio": chofer.trio,
                    "fecha": f_cl,
                    "detalle": f"{chofer.nombre_corto} ({chofer.trio}) condujo {h_cond:.1f} h el {f_cl} (tope diario 10,0 h)."
                })

            descanso_req = round(h_cond * DESCANSO_POR_HORA, 2)
            if max_cont > TRAMO_CONTINUO_MAX and h_desc < DESCANSO_CADA_5H:
                alertas.append({
                    "nivel": "ALTA",
                    "categoria": "Descansos Obligatorios",
                    "tipo": "DESCANSO_5H_INSUFICIENTE",
                    "conductor": chofer.nombre_corto,
                    "trio": chofer.trio,
                    "fecha": f_cl,
                    "detalle": f"{chofer.nombre_corto} ({chofer.trio}): {max_cont:.1f} h continuas el {f_cl} con {h_desc:.1f} h descanso (mín. 2,0 h cada 5 h)."
                })
            elif h_cond > 0 and (h_desc + 0.05) < descanso_req:
                alertas.append({
                    "nivel": "MEDIA",
                    "categoria": "Descansos Obligatorios",
                    "tipo": "DESCANSO_24MIN_INSUFICIENTE",
                    "conductor": chofer.nombre_corto,
                    "trio": chofer.trio,
                    "fecha": f_cl,
                    "detalle": f"{chofer.nombre_corto} ({chofer.trio}): {h_desc:.1f} h descanso el {f_cl}; requiere {descanso_req:.1f} h (24 min/h)."
                })

    domingos_libres = len(domingos_mes - domingos_trabajados)

    if round(total_conduccion, 2) > MAX_CONDUCCION_MES:
        alertas.append({
            "nivel": "CRITICA",
            "categoria": "Jornada Art. 25 bis",
            "tipo": "EXCESO_MENSUAL_180H",
            "conductor": chofer.nombre_corto,
            "trio": chofer.trio,
            "fecha": f"{month:02d}-{year}",
            "detalle": f"{chofer.nombre_corto} ({chofer.trio}): {total_conduccion:.1f} h manejo (tope 180,0 h) | {domingos_libres} dom. libres."
        })

    if round(total_espera, 2) > MAX_ESPERA_MES:
        alertas.append({
            "nivel": "ALTA",
            "categoria": "Jornada Art. 25 bis",
            "tipo": "EXCESO_ESPERA_88H",
            "conductor": chofer.nombre_corto,
            "trio": chofer.trio,
            "fecha": f"{month:02d}-{year}",
            "detalle": f"{chofer.nombre_corto} ({chofer.trio}): {total_espera:.1f} h espera (tope separado 88,0 h)."
        })

    if chofer.es_activo and domingos_libres < MIN_DOMINGOS_LIBRES:
        alertas.append({
            "nivel": "CRITICA",
            "categoria": "Descansos Obligatorios",
            "tipo": "DOMINGOS_INSUFICIENTES",
            "conductor": chofer.nombre_corto,
            "trio": chofer.trio,
            "fecha": f"{month:02d}-{year}",
            "detalle": f"{chofer.nombre_corto} ({chofer.trio}): solo {domingos_libres} domingo(s) libre(s) en el mes (mínimo 2)."
        })

    viatico_pagar = dias_trabajados * VALOR_VIATICO_DIA
    viatico_descontado = dias_ausencia * VALOR_VIATICO_DIA
    bono_feriados = dias_feriados_trabajados * VALOR_FERIADO_DIA
    cumple = not any(a["tipo"] != "PATENTE_PENDIENTE" for a in alertas)

    return {
        "id": chofer.id,
        "codigo": chofer.codigo,
        "trio": chofer.trio,
        "nombre": chofer.nombre_corto,
        "nombre_completo": chofer.nombre_completo,
        "tracto": tracto_val or "PENDIENTE",
        "remolque": semi_val or "PENDIENTE",
        "tipo_equipo": chofer.equipo or "CORTINA",
        "telefono": chofer.telefono or "",
        "estado_chofer": chofer.estado or "Activo",
        "activo": chofer.es_activo,
        "vueltas": vueltas,
        "horas_conduccion": round(total_conduccion, 1),
        "saldo_conduccion": round(MAX_CONDUCCION_MES - total_conduccion, 1),
        "horas_espera": round(total_espera, 1),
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
        "database": "postgresql" if "postgresql" in app.config["SQLALCHEMY_DATABASE_URI"] else "sqlite",
        "choferes_registrados": Chofer.query.count(),
        "turnos_programados": ProgramacionDiaria.query.count(),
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
            foco_dt = hoy_dt if (hoy_dt.year == year and hoy_dt.month == month) else f_fin
    else:
        foco_dt = hoy_dt if (hoy_dt.year == year and hoy_dt.month == month) else f_fin

    # Sábado inmediatamente anterior (o día laboral previo) para responder "quiénes viajaron el sábado"
    offset_sab = (foco_dt.weekday() - 5) % 7
    if offset_sab == 0:
        offset_sab = 7
    sabado_dt = foco_dt - timedelta(days=offset_sab)

    param = ParametrosLegales.query.first() or ParametrosLegales()
    choferes = Chofer.query.order_by(Chofer.trio, Chofer.id).all()
    choferes.sort(key=lambda c: (not c.es_activo, c.trio or "ZZZ", c.id))

    # Traer programación del mes + el sábado previo por si cruza de mes
    rango_ini = min(f_ini, sabado_dt)
    rango_fin = max(f_fin, foco_dt)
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

    # Vista operativa del día foco (Hoy) y del Sábado anterior
    foco_iso = foco_dt.isoformat()
    sab_iso = sabado_dt.isoformat()
    operacion_hoy = []
    viajaron_sabado = []

    for ch in choferes:
        pmap = prog_por_chofer.get(ch.id, {})
        p_hoy = pmap.get(foco_iso)
        if p_hoy:
            en_cam, aus, hc, he, hd, _ = obtener_horas_turno(p_hoy, param)
            est_hoy = aus if aus else (p_hoy.estado_turno or "LIBRE")
        else:
            en_cam, aus, hc, he, hd = (False, None, 0.0, 0.0, 0.0)
            est_hoy = "LIBRE"

        p_sab = pmap.get(sab_iso)
        sab_en_cam = False
        sab_est = "LIBRE"
        sab_dest = ""
        sab_ot = ""
        if p_sab:
            sab_en_cam, sab_aus, *_ = obtener_horas_turno(p_sab, param)
            sab_est = sab_aus if sab_aus else (p_sab.estado_turno or "LIBRE")
            sab_dest = p_sab.destino or ""
            sab_ot = p_sab.ot or ""

        if sab_en_cam:
            viajaron_sabado.append({
                "chofer_id": ch.id,
                "trio": ch.trio,
                "nombre": ch.nombre_corto,
                "tracto": ch.tracto or "PENDIENTE",
                "remolque": ch.semirremolque or "PENDIENTE",
                "estado": sab_est,
                "destino": sab_dest,
                "ot": sab_ot,
            })

        operacion_hoy.append({
            "chofer_id": ch.id,
            "trio": ch.trio,
            "nombre": ch.nombre_corto,
            "activo": ch.es_activo,
            "tracto": ch.tracto or "PENDIENTE",
            "remolque": ch.semirremolque or "PENDIENTE",
            "estado_hoy": est_hoy,
            "en_ruta": en_cam,
            "es_ausencia": bool(aus),
            "horas_hoy": hc,
            "destino_hoy": p_hoy.destino if p_hoy else "",
            "ot_hoy": p_hoy.ot if p_hoy else "",
            "viajo_sabado": sab_en_cam,
            "estado_sabado": sab_est,
            "destino_sabado": sab_dest,
        })

    activos = [r for r in resultados if r["activo"]]
    cumplen = sum(1 for r in activos if r["cumple"])
    en_ruta_hoy_cnt = sum(1 for o in operacion_hoy if o["en_ruta"])
    ausentes_hoy_cnt = sum(1 for o in operacion_hoy if o["es_ausencia"])
    max_cond = max((r["horas_conduccion"] for r in activos), default=0.0)
    max_esp = max((r["horas_espera"] for r in activos), default=0.0)
    min_dom = min((r["domingos_libres"] for r in activos), default=0)
    patentes_pend = sum(
        1 for r in activos
        if r["tracto"] in ("", "PENDIENTE", "SIN ASIGNAR") or r["remolque"] in ("", "PENDIENTE", "SIN ASIGNAR")
    )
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
                "max_tramo_continuo": mc,
                "destino": p.destino if p else "",
                "ot": p.ot if p else "",
            })
        matriz.append({
            "chofer_id": ch.id,
            "trio": ch.trio,
            "nombre": ch.nombre_corto,
            "tracto": ch.tracto or "PENDIENTE",
            "activo": ch.es_activo,
            "dias": dias,
        })

    contingencias = [
        {
            "id": b.id,
            "fecha": formatear_fecha_cl(b.fecha.isoformat()) if b.fecha else "",
            "tipo": b.tipo,
            "chofer_afectado": b.chofer_afectado,
            "unidad": b.unidad,
            "solucion": b.solucion,
            "estado": b.estado,
        }
        for b in BitacoraContingencia.query.order_by(BitacoraContingencia.fecha.desc(), BitacoraContingencia.id.desc()).limit(50).all()
    ]

    return jsonify({
        "year": year,
        "month": month,
        "fecha_foco": foco_iso,
        "fecha_foco_cl": formatear_fecha_cl(foco_iso),
        "fecha_sabado": sab_iso,
        "fecha_sabado_cl": formatear_fecha_cl(sab_iso),
        "feriados": feriados_mes,
        "estados_ausencia": ESTADOS_AUSENCIA,
        "kpis": {
            "en_ruta_hoy": en_ruta_hoy_cnt,
            "ausentes_hoy": ausentes_hoy_cnt,
            "viajaron_sabado": len(viajaron_sabado),
            "despachos_mes": despachos_mes,
            "cumplen_art25": cumplen,
            "total_activos": len(activos),
            "sobre_tope": len(activos) - cumplen,
            "max_conduccion": max_cond,
            "max_espera": max_esp,
            "min_domingos": min_dom,
            "patentes_pendientes": patentes_pend,
            "total_bono_feriados": total_bono_feriados,
            "total_viaticos_descontados": total_viaticos_desc,
        },
        "operacion_hoy": operacion_hoy,
        "viajaron_sabado": viajaron_sabado,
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
        p.destino = data["destino"]
    if "ot" in data:
        p.ot = data["ot"]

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
    if "tracto" in data:
        ch.tracto = data["tracto"].strip().upper() or "PENDIENTE"
    if "remolque" in data:
        ch.semirremolque = data["remolque"].strip().upper() or "PENDIENTE"
    if "tipo_equipo" in data:
        ch.equipo = data["tipo_equipo"].strip().upper()
    if "estado" in data:
        ch.estado = data["estado"].strip()
    db.session.commit()
    return jsonify({"status": "ok"})


@app.route("/api/drive/sync", methods=["GET", "POST"])
def api_drive_sync():
    hoy_dt = date.today()
    payload = request.get_json(silent=True) or {}
    year = int(payload.get("year") or request.args.get("year") or hoy_dt.year)
    month = int(payload.get("month") or request.args.get("month") or hoy_dt.month)
    num_dias = calendar.monthrange(year, month)[1]
    f_ini = date(year, month, 1)
    f_fin = date(year, month, num_dias)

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
                    "nombre": ch.nombre_corto,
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
  <title>TMS Flota CMPC — Coordinación & Art. 25 bis</title>
  <link href="https://fonts.googleapis.com/css2?family=Roboto:wght@400;500;700&display=swap" rel="stylesheet">
  <style>
    :root {
      --bg: #0b1120; --card: #131c31; --card2: #0f172a; --border: #23304d; --text: #f1f5f9;
      --muted: #94a3b8; --blue: #2563eb; --green: #10b981; --amber: #f59e0b; --red: #ef4444;
    }
    * { box-sizing: border-box; font-family: 'Roboto', sans-serif; }
    body { margin: 0; background: var(--bg); color: var(--text); padding: 18px; }
    .topbar { display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 12px; margin-bottom: 16px; }
    .brand { display: flex; align-items: center; gap: 12px; }
    .logo { background: #ea580c; color: #fff; font-weight: 700; padding: 10px 14px; border-radius: 10px; letter-spacing: .5px; }
    .controls { display: flex; gap: 8px; align-items: center; flex-wrap: wrap; }
    select, input, button { background: var(--card); color: var(--text); border: 1px solid var(--border); padding: 8px 12px; border-radius: 8px; font-size: 13px; }
    button { cursor: pointer; font-weight: 500; transition: opacity .15s; }
    button:hover { opacity: .9; }
    .btn-primary { background: var(--blue); border-color: var(--blue); }
    .btn-orange { background: #ea580c; border-color: #ea580c; }
    .btn-green { background: #059669; border-color: #059669; }
    .tabs { display: flex; gap: 8px; flex-wrap: wrap; margin-bottom: 16px; border-bottom: 1px solid var(--border); padding-bottom: 10px; }
    .tab { padding: 9px 15px; border-radius: 8px; background: var(--card); border: 1px solid var(--border); color: var(--muted); }
    .tab.active { background: var(--blue); color: #fff; border-color: var(--blue); }
    .kpis { display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 12px; margin-bottom: 18px; }
    .kpi { background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 14px; }
    .kpi-title { font-size: 11px; color: var(--muted); text-transform: uppercase; letter-spacing: .5px; }
    .kpi-val { font-size: 24px; font-weight: 700; margin: 6px 0 4px; }
    .kpi-sub { font-size: 12px; color: var(--muted); }
    .grid-main { display: grid; grid-template-columns: 1.5fr 1fr; gap: 16px; }
    @media (max-width: 1000px) { .grid-main { grid-template-columns: 1fr; } }
    .panel { background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 16px; overflow-x: auto; margin-bottom: 16px; }
    .panel-hdr { display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px; margin-bottom: 12px; }
    .alerta-group { background: var(--card2); border: 1px solid var(--border); border-radius: 10px; padding: 10px 12px; margin-bottom: 10px; }
    .alerta-group-hdr { display: flex; justify-content: space-between; align-items: center; cursor: pointer; font-weight: 500; font-size: 13px; }
    .alerta-item { font-size: 12.5px; padding: 7px 10px; margin-top: 6px; border-radius: 6px; border-left: 3px solid var(--amber); background: rgba(245,158,11,.08); }
    .alerta-item.CRITICA { border-left-color: var(--red); background: rgba(239,68,68,.12); }
    .alerta-item.ALTA { border-left-color: #f97316; background: rgba(249,115,22,.10); }
    table { width: 100%; border-collapse: collapse; font-size: 12.5px; }
    th, td { padding: 8px 10px; border-bottom: 1px solid var(--border); text-align: left; white-space: nowrap; }
    th { color: var(--muted); font-weight: 500; background: var(--card2); position: sticky; top: 0; z-index: 2; }
    .badge { padding: 3px 8px; border-radius: 999px; font-size: 11px; font-weight: 700; display: inline-block; }
    .ok { background: rgba(16,185,129,.18); color: #34d399; }
    .ruta { background: rgba(37,99,235,.22); color: #60a5fa; }
    .ret { background: rgba(245,158,11,.22); color: #fbbf24; }
    .bad { background: rgba(239,68,68,.22); color: #f87171; }
    .lib { background: rgba(148,163,184,.12); color: #94a3b8; }
    .hidden { display: none !important; }
    .cell-btn { padding: 4px 6px; font-size: 11px; border-radius: 5px; min-width: 44px; text-align: center; border: 1px solid transparent; }
    .cell-btn:hover { border-color: #fff; }
    .sticky-col { position: sticky; left: 0; background: var(--card); z-index: 1; }
    .sticky-col-2 { position: sticky; left: 48px; background: var(--card); z-index: 1; }
    .modal-bg { position: fixed; inset: 0; background: rgba(0,0,0,.65); display: flex; align-items: center; justify-content: center; z-index: 50; }
    .modal { background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 20px; width: 380px; max-width: 92vw; }
    .form-row { margin-bottom: 10px; }
    .form-row label { display: block; font-size: 12px; color: var(--muted); margin-bottom: 4px; }
    .form-row input, .form-row select { width: 100%; }
  </style>
</head>
<body>
  <div class="topbar">
    <div class="brand">
      <div class="logo">TMS</div>
      <div>
        <div style="font-size:18px;font-weight:700;">Coordinación Flota CMPC & Art. 25 bis</div>
        <div id="subtituloOperativo" style="font-size:12px;color:var(--muted);">Cargando estado operativo...</div>
      </div>
    </div>
    <div class="controls">
      <select id="mesSelect" onchange="cambiarMes()">
        <option value="2026-11" selected>Noviembre 2026</option>
        <option value="2026-12">Diciembre 2026</option>
        <option value="2027-01">Enero 2027</option>
      </select>
      <input type="date" id="fechaFocoInput" title="Fecha operativa a consultar" onchange="cargarTodo()" />
      <button class="btn-orange" id="btnSyncTop" onclick="sincronizarDrive()">Sincronizar Drive (JSON)</button>
      <button class="btn-green" onclick="copiarWhatsapp()">Reporte WhatsApp</button>
    </div>
  </div>

  <div class="tabs">
    <button class="tab active" onclick="verTab('hoy', this)">1. Coordinación Hoy & Sábado</button>
    <button class="tab" onclick="verTab('matriz', this)">2. Programación 11 Tríos</button>
    <button class="tab" onclick="verTab('art25', this)">3. Art. 25 bis, Viáticos & Feriados</button>
    <button class="tab" onclick="verTab('flota', this)">4. Flota & Patentes</button>
    <button class="tab" onclick="verTab('drive', this)">5. Auditoría Drive & Contingencias</button>
  </div>

  <div class="kpis" id="kpiContainer"></div>

  <!-- TAB 1: COORDINACIÓN HOY, SÁBADO Y ALERTAS ORGÁNICAS -->
  <div id="tab-hoy">
    <div class="grid-main">
      <div class="panel">
        <div class="panel-hdr">
          <h3 style="margin:0;">Estado en Vivo de la Flota (<span id="lblFechaFoco">--</span>)</h3>
          <div style="display:flex;gap:8px;flex-wrap:wrap;">
            <select id="filtroEstadoHoy" onchange="renderOperacionHoy()">
              <option value="TODOS">Todos los conductores</option>
              <option value="RUTA">Solo En Ruta / Retorno Hoy</option>
              <option value="SABADO">Viajaron el Sábado</option>
              <option value="LIBRE">Libres / Disponibles Hoy</option>
              <option value="AUSENCIA">Con Permiso / Licencia / Taller</option>
            </select>
          </div>
        </div>
        <table>
          <thead>
            <tr>
              <th>Trío</th><th>Conductor</th><th>Tracto / Remolque</th>
              <th>Estado Hoy</th><th>Destino / OT Hoy</th><th>Sábado (<span id="lblFechaSab">--</span>)</th><th>Acción</th>
            </tr>
          </thead>
          <tbody id="hoyBody"></tbody>
        </table>
      </div>

      <div>
        <div class="panel">
          <div class="panel-hdr">
            <h3 style="margin:0;">Viajaron el Sábado (<span id="cntSabado">0</span>)</h3>
            <span class="badge ret" id="badgeFechaSab">--</span>
          </div>
          <div id="listaSabado" style="font-size:12.5px;"></div>
        </div>

        <div class="panel">
          <div class="panel-hdr">
            <h3 style="margin:0;">Alertas Agrupadas (<span id="alertCount">0</span>)</h3>
          </div>
          <div id="alertList"></div>
        </div>

        <div class="panel">
          <div class="panel-hdr">
            <h3 style="margin:0;">Reemplazos Disponibles</h3>
          </div>
          <div id="reempList"></div>
        </div>
      </div>
    </div>
  </div>

  <!-- TAB 2: MATRIZ SIMPLIFICADA DE 11 TRÍOS -->
  <div id="tab-matriz" class="panel hidden">
    <div class="panel-hdr">
      <div>
        <h3 style="margin:0;">Malla Mensual — 11 Tríos & Ausencias</h3>
        <div style="font-size:12px;color:var(--muted);">Haz clic en cualquier día para asignar Ruta, Retorno, Libre o Ausencia ($11.000/día).</div>
      </div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;">
        <select id="filtroTrioMatriz" onchange="renderMatriz()">
          <option value="TODOS">Todos los Tríos</option>
        </select>
        <input type="date" id="feriadoManualInput" title="Agregar feriado manual" />
        <button onclick="agregarFeriado()">+ Feriado ($40k)</button>
      </div>
    </div>
    <div id="matrizWrap"></div>
  </div>

  <!-- TAB 3: CONTROL ART 25 BIS -->
  <div id="tab-art25" class="panel hidden">
    <h3 style="margin-top:0;">Control Mensual Art. 25 bis: Conducción (180h), Espera (88h), Viáticos ($11k) y Feriados ($40k)</h3>
    <table>
      <thead>
        <tr>
          <th>Trío</th><th>Conductor</th><th>Tracto / Remolque</th><th>Vueltas</th>
          <th>Manejo (180h)</th><th>Saldo</th><th>Espera (88h)</th><th>Descanso</th>
          <th>Dom. Libres</th><th>Ausencias</th><th>Viático Desc.</th><th>Feriados</th><th>Bono Feriado</th><th>Estado</th>
        </tr>
      </thead>
      <tbody id="art25Body"></tbody>
    </table>
  </div>

  <!-- TAB 4: FLOTA -->
  <div id="tab-flota" class="panel hidden">
    <h3 style="margin-top:0;">Maestra de Flota, Tractos y Semirremolques</h3>
    <table>
      <thead><tr><th>Trío</th><th>Conductor</th><th>Equipo</th><th>Tracto</th><th>Remolque</th><th>Estado</th><th>Guardar</th></tr></thead>
      <tbody id="flotaBody"></tbody>
    </table>
  </div>

  <!-- TAB 5: AUDITORÍA DRIVE & CONTINGENCIAS -->
  <div id="tab-drive" class="panel hidden">
    <div class="panel-hdr">
      <div>
        <h3 style="margin:0;">Sincronización Google Drive (COORDINACION_CMCP.xlsx & CMPC)</h3>
        <div id="driveSyncStatus" style="font-size:12px;color:var(--muted);margin-top:4px;">Pulsa "Sincronizar Drive (JSON)" para importar los viajes del mes seleccionado.</div>
      </div>
      <button class="btn-orange" onclick="sincronizarDrive()">Sincronizar Drive (JSON)</button>
    </div>
    <div id="driveAlertsBox" style="margin-bottom:14px;"></div>
    <h4 style="margin:10px 0 8px;">Registros Sincronizados en el Mes (DD-MM-YYYY)</h4>
    <table>
      <thead><tr><th>Fecha</th><th>Fuente</th><th>Hoja</th><th>Chofer TMS</th><th>Trío</th><th>Patente</th><th>OT</th><th>Estado</th></tr></thead>
      <tbody id="driveCrucesBody"><tr><td colspan="8" style="color:var(--muted);">Aún no sincronizado en esta sesión.</td></tr></tbody>
    </table>
    <h4 style="margin:18px 0 8px;">Bitácora de Contingencias</h4>
    <table>
      <thead><tr><th>Fecha</th><th>Tipo</th><th>Chofer Afectado</th><th>Unidad</th><th>Solución</th><th>Estado</th></tr></thead>
      <tbody id="contBody"></tbody>
    </table>
  </div>

  <!-- MODAL EDICIÓN RÁPIDA DE TURNO -->
  <div id="modalTurno" class="modal-bg hidden" onclick="if(event.target===this)cerrarModal()">
    <div class="modal">
      <h3 style="margin-top:0;" id="modalTitulo">Editar Turno</h3>
      <div class="form-row">
        <label>Estado Operativo / Ausencia</label>
        <select id="mEstado" onchange="ajustarHorasDefecto()">
          <option value="EN RUTA">EN RUTA (10h conducción / 4h espera)</option>
          <option value="RETORNO">RETORNO (5h conducción / 2h espera)</option>
          <option value="CARGA">CARGA / IDA (5h conducción / 2h espera)</option>
          <option value="LIBRE">LIBRE</option>
          <option value="Permiso">Permiso (-$11.000 viático)</option>
          <option value="Licencia Médica">Licencia Médica (-$11.000 viático)</option>
          <option value="Vacaciones">Vacaciones (-$11.000 viático)</option>
          <option value="Taller">Taller (-$11.000 viático)</option>
          <option value="Otro">Otro (-$11.000 viático)</option>
        </select>
      </div>
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;">
        <div class="form-row"><label>Horas Conducción (máx 10)</label><input type="number" step="0.5" id="mHCond"></div>
        <div class="form-row"><label>Horas Espera</label><input type="number" step="0.5" id="mHEsp"></div>
        <div class="form-row"><label>Horas Descanso</label><input type="number" step="0.5" id="mHDesc"></div>
        <div class="form-row"><label>OT / Planilla</label><input type="text" id="mOt"></div>
      </div>
      <div class="form-row"><label>Destino / Ruta</label><input type="text" id="mDestino"></div>
      <div style="display:flex;justify-content:flex-end;gap:8px;margin-top:14px;">
        <button onclick="cerrarModal()">Cancelar</button>
        <button class="btn-primary" onclick="guardarModalTurno()">Guardar Turno</button>
      </div>
    </div>
  </div>

<script>
let DATA = null;
let MODAL_CTX = null;

function verTab(id, btn) {
  document.querySelectorAll('.tab').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  ['hoy','matriz','art25','flota','drive'].forEach(t => {
    document.getElementById('tab-' + t).classList.toggle('hidden', t !== id);
  });
}

function cambiarMes() {
  const ym = document.getElementById('mesSelect').value;
  const fInput = document.getElementById('fechaFocoInput');
  if (ym === '2026-11') fInput.value = '2026-11-30';
  else fInput.value = ym + '-01';
  cargarTodo();
}

async function cargarTodo() {
  const [y, m] = document.getElementById('mesSelect').value.split('-');
  const fFoco = document.getElementById('fechaFocoInput').value || '2026-11-30';
  const res = await fetch(`/api/dashboard?year=${y}&month=${m}&fecha_foco=${fFoco}`);
  DATA = await res.json();

  document.getElementById('fechaFocoInput').value = DATA.fecha_foco;
  document.getElementById('lblFechaFoco').textContent = DATA.fecha_foco_cl;
  document.getElementById('lblFechaSab').textContent = DATA.fecha_sabado_cl;
  document.getElementById('badgeFechaSab').textContent = DATA.fecha_sabado_cl;
  document.getElementById('subtituloOperativo').textContent =
    `Hoy: ${DATA.fecha_foco_cl} • Sábado: ${DATA.fecha_sabado_cl} • ${DATA.kpis.en_ruta_hoy} en ruta • ${DATA.kpis.viajaron_sabado} viajaron sábado`;

  poblarFiltroTrios();
  renderKPIs();
  renderOperacionHoy();
  renderViajaronSabado();
  renderAlertasOrganicas();
  renderArt25();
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
  document.getElementById('kpiContainer').innerHTML = `
    <div class="kpi"><div class="kpi-title">En Ruta Hoy (${DATA.fecha_foco_cl})</div><div class="kpi-val" style="color:#60a5fa;">${k.en_ruta_hoy}</div><div class="kpi-sub">${k.ausentes_hoy} con ausencia hoy</div></div>
    <div class="kpi"><div class="kpi-title">Viajaron Sábado (${DATA.fecha_sabado_cl})</div><div class="kpi-val" style="color:#fbbf24;">${k.viajaron_sabado}</div><div class="kpi-sub">Turnos activos sábado</div></div>
    <div class="kpi"><div class="kpi-title">Despachos Mes</div><div class="kpi-val" style="color:#38bdf8;">${k.despachos_mes}</div><div class="kpi-sub">Meta: 15/día Lun-Sáb</div></div>
    <div class="kpi"><div class="kpi-title">Cumplen Art. 25 bis</div><div class="kpi-val" style="color:${k.sobre_tope?'#fbbf24':'#34d399'};">${k.cumplen_art25}/${k.total_activos}</div><div class="kpi-sub">Máx: ${k.max_conduccion}h / 180h</div></div>
    <div class="kpi"><div class="kpi-title">Bono Feriados ($40k)</div><div class="kpi-val" style="color:#34d399;">$${k.total_bono_feriados.toLocaleString('es-CL')}</div><div class="kpi-sub">Viáticos desc: -$${k.total_viaticos_descontados.toLocaleString('es-CL')}</div></div>
  `;
}

function badgeEstado(est, enRuta, esAus) {
  if (esAus) return `<span class="badge bad">${est}</span>`;
  if (!enRuta) return `<span class="badge lib">LIBRE</span>`;
  if (est.toUpperCase().includes('RETORNO')) return `<span class="badge ret">${est}</span>`;
  return `<span class="badge ruta">${est}</span>`;
}

function renderOperacionHoy() {
  const filtro = document.getElementById('filtroEstadoHoy').value;
  const lista = DATA.operacion_hoy.filter(o => {
    if (filtro === 'RUTA') return o.en_ruta;
    if (filtro === 'SABADO') return o.viajo_sabado;
    if (filtro === 'LIBRE') return !o.en_ruta && !o.es_ausencia && o.activo;
    if (filtro === 'AUSENCIA') return o.es_ausencia;
    return true;
  });

  document.getElementById('hoyBody').innerHTML = lista.map(o => `
    <tr>
      <td><strong>${o.trio}</strong></td>
      <td>${o.nombre}</td>
      <td>${o.tracto} / ${o.remolque}</td>
      <td>${badgeEstado(o.estado_hoy, o.en_ruta, o.es_ausencia)}</td>
      <td>${o.destino_hoy || o.ot_hoy ? `${o.destino_hoy} ${o.ot_hoy ? '(OT ' + o.ot_hoy + ')' : ''}` : '<span style="color:var(--muted);">-</span>'}</td>
      <td>${o.viajo_sabado ? `<span class="badge ok">${o.estado_sabado}</span> ${o.destino_sabado}` : '<span style="color:var(--muted);">No viajó</span>'}</td>
      <td><button class="cell-btn" style="background:var(--card2);" onclick="abrirModal(${o.chofer_id},'${o.nombre}','${DATA.fecha_foco}','${DATA.fecha_foco_cl}','${o.estado_hoy}',${o.horas_hoy},4,4,'${o.ot_hoy}','${o.destino_hoy}')">Editar</button></td>
    </tr>
  `).join('');
}

function renderViajaronSabado() {
  const vs = DATA.viajaron_sabado;
  document.getElementById('cntSabado').textContent = vs.length;
  document.getElementById('listaSabado').innerHTML = vs.length
    ? vs.map(v => `<div style="padding:6px 0;border-bottom:1px solid var(--border);display:flex;justify-content:space-between;gap:8px;">
        <span><strong>${v.trio}</strong> ${v.nombre} (${v.tracto})</span>
        <span style="color:#fbbf24;">${v.destino || v.estado}</span>
      </div>`).join('')
    : '<div style="color:var(--muted);">Sin movimientos registrados ese sábado. Pulsa "Sincronizar Drive (JSON)" si aún no importas la planilla.</div>';
}

function renderAlertasOrganicas() {
  const visibles = DATA.alertas.filter(a => a.tipo !== 'PATENTE_PENDIENTE');
  document.getElementById('alertCount').textContent = visibles.length;
  if (!visibles.length) {
    document.getElementById('alertList').innerHTML = '<div class="badge ok">Operación limpia — Sin infracciones Art. 25 bis</div>';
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

function renderArt25() {
  document.getElementById('art25Body').innerHTML = DATA.conductores.map(c => `
    <tr>
      <td><strong>${c.trio}</strong></td>
      <td>${c.nombre}</td>
      <td>${c.tracto} / ${c.remolque}</td>
      <td>${c.vueltas}</td>
      <td style="color:${c.horas_conduccion>180?'#f87171':'#f1f5f9'};font-weight:700;">${c.horas_conduccion} h</td>
      <td style="color:${c.saldo_conduccion<0?'#f87171':'#34d399'};">${c.saldo_conduccion>=0?'+':''}${c.saldo_conduccion} h</td>
      <td style="color:${c.horas_espera>88?'#f87171':'#fbbf24'};">${c.horas_espera} h</td>
      <td>${c.horas_descanso} h</td>
      <td>${c.domingos_libres}</td>
      <td>${c.dias_ausencia} d</td>
      <td style="color:#f87171;">-$${c.viatico_descontado.toLocaleString('es-CL')}</td>
      <td>${c.feriados_trabajados} d</td>
      <td style="color:#34d399;">+$${c.bono_feriados.toLocaleString('es-CL')}</td>
      <td><span class="badge ${c.cumple?'ok':'bad'}">${c.cumple?'OK':'ALERTA'}</span></td>
    </tr>
  `).join('');
}

function renderMatriz() {
  if (!DATA.matriz.length) return;
  const filtroTrio = document.getElementById('filtroTrioMatriz').value;
  const filasFiltradas = DATA.matriz.filter(m => filtroTrio === 'TODOS' || m.trio === filtroTrio);

  const diasHdr = DATA.matriz[0].dias.map(d => {
    const color = d.es_feriado ? '#34d399' : (d.es_domingo ? '#f87171' : (d.es_sabado ? '#fbbf24' : '#94a3b8'));
    return `<th style="text-align:center;color:${color};min-width:48px;"><div>${d.dia}${d.es_feriado?'★':''}</div><div style="font-size:10px;">${d.dia_sem}</div></th>`;
  }).join('');

  const rows = filasFiltradas.map(m => {
    const tds = m.dias.map(d => {
      let cls = 'lib';
      let lbl = 'LIB';
      if (d.es_ausencia) { cls = 'bad'; lbl = d.estado.slice(0,4).toUpperCase(); }
      else if (d.en_camion) {
        cls = d.estado.toUpperCase().includes('RETORNO') ? 'ret' : 'ruta';
        lbl = d.estado.toUpperCase().includes('RETORNO') ? 'RET' : 'RUTA';
      }
      return `<td style="text-align:center;padding:4px;"><button class="cell-btn ${cls}" title="${d.fecha_cl}: ${d.estado} ${d.destino}" onclick="abrirModal(${m.chofer_id},'${m.nombre}','${d.fecha}','${d.fecha_cl}','${d.estado}',${d.horas_conduccion},${d.horas_espera},${d.horas_descanso},'${d.ot}','${d.destino}')">${lbl}</button></td>`;
    }).join('');
    return `<tr><td class="sticky-col"><strong>${m.trio}</strong></td><td class="sticky-col-2">${m.nombre}</td>${tds}</tr>`;
  }).join('');

  document.getElementById('matrizWrap').innerHTML = `<table><thead><tr><th class="sticky-col">Trío</th><th class="sticky-col-2">Conductor</th>${diasHdr}</tr></thead><tbody>${rows}</tbody></table>`;
}

function abrirModal(choferId, nombre, fechaIso, fechaCl, estado, hCond, hEsp, hDesc, ot, destino) {
  MODAL_CTX = { chofer_id: choferId, fecha: fechaIso };
  document.getElementById('modalTitulo').textContent = `${nombre} — ${fechaCl}`;
  const sel = document.getElementById('mEstado');
  sel.value = [...sel.options].some(o => o.value === estado) ? estado : 'EN RUTA';
  document.getElementById('mHCond').value = hCond || 0;
  document.getElementById('mHEsp').value = hEsp || 0;
  document.getElementById('mHDesc').value = hDesc || 0;
  document.getElementById('mOt').value = ot || '';
  document.getElementById('mDestino').value = destino || '';
  document.getElementById('modalTurno').classList.remove('hidden');
}

function cerrarModal() {
  document.getElementById('modalTurno').classList.add('hidden');
}

function ajustarHorasDefecto() {
  const est = document.getElementById('mEstado').value;
  if (est === 'EN RUTA') { document.getElementById('mHCond').value = 10; document.getElementById('mHEsp').value = 4; document.getElementById('mHDesc').value = 4; }
  else if (est === 'RETORNO' || est === 'CARGA') { document.getElementById('mHCond').value = 5; document.getElementById('mHEsp').value = 2; document.getElementById('mHDesc').value = 2; }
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
    })
  });
  cerrarModal();
  cargarTodo();
}

function renderFlota() {
  document.getElementById('flotaBody').innerHTML = DATA.conductores.map(c => `
    <tr>
      <td><strong>${c.trio}</strong></td>
      <td>${c.nombre}</td>
      <td>${c.tipo_equipo}</td>
      <td><input id="tr-${c.id}" value="${c.tracto}" style="width:110px;"></td>
      <td><input id="rm-${c.id}" value="${c.remolque}" style="width:110px;"></td>
      <td>${c.estado_chofer}</td>
      <td><button class="btn-primary" onclick="guardarFlota(${c.id})">Guardar</button></td>
    </tr>
  `).join('');
}

function renderContingencias() {
  const rows = DATA.contingencias.length ? DATA.contingencias.map(b => `
    <tr><td>${b.fecha}</td><td>${b.tipo}</td><td>${b.chofer_afectado}</td><td>${b.unidad}</td><td>${b.solucion}</td><td>${b.estado}</td></tr>
  `).join('') : '<tr><td colspan="6" style="color:var(--muted);">Sin contingencias registradas.</td></tr>';
  document.getElementById('contBody').innerHTML = rows;
}

async function guardarFlota(id) {
  await fetch('/api/flota/' + id, {
    method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({
      tracto: document.getElementById('tr-' + id).value,
      remolque: document.getElementById('rm-' + id).value
    })
  });
  cargarTodo();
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
    ? d.candidatos.slice(0, 8).map(c => `<div style="padding:6px 0;border-bottom:1px solid var(--border);font-size:12.5px;"><strong>${c.nombre} (${c.trio})</strong> — ${c.tracto} • Holgura: +${c.holgura}h</div>`).join('')
    : '<div class="badge bad">Sin choferes libres hoy y mañana. Activar volante.</div>';
}

async function sincronizarDrive() {
  const [y, m] = document.getElementById('mesSelect').value.split('-');
  const btn = document.getElementById('btnSyncTop');
  const st = document.getElementById('driveSyncStatus');
  btn.disabled = true;
  btn.textContent = 'Sincronizando...';
  st.textContent = 'Leyendo COORDINACION_CMCP.xlsx y CMPC desde Google Drive...';
  try {
    const res = await fetch(`/api/drive/sync?year=${y}&month=${m}`);
    const d = await res.json();
    if (d.status !== 'ok') {
      st.innerHTML = `<span style="color:#f87171;">Error: ${d.error}</span>`;
      return;
    }
    st.innerHTML = `<span style="color:#34d399;">Sincronizado OK (${d.periodo})</span> • Leídos: <b>${d.total_registros_leidos}</b> • Turnos cargados al TMS: <b>${d.turnos_actualizados}</b> • Alertas: <b>${d.alertas_count}</b>`;
    document.getElementById('driveAlertsBox').innerHTML = d.alertas.length
      ? d.alertas.map(a => `<div class="alerta-item ${a.nivel}"><strong>[${a.categoria}]</strong> ${a.detalle}</div>`).join('')
      : '<div class="badge ok">Sin inconsistencias en las planillas de Drive</div>';
    document.getElementById('driveCrucesBody').innerHTML = d.cruces.length
      ? d.cruces.map(c => `<tr><td>${c.fecha}</td><td>${c.fuente}</td><td>${c.hoja}</td><td>${c.chofer_tms}</td><td>${c.trio}</td><td>${c.patente}</td><td>${c.ot || '-'}</td><td>${c.estado_tms}</td></tr>`).join('')
      : '<tr><td colspan="8" style="color:var(--muted);">No se encontraron registros con fecha en este mes.</td></tr>';
    await cargarTodo();
  } finally {
    btn.disabled = false;
    btn.textContent = 'Sincronizar Drive (JSON)';
  }
}

function copiarWhatsapp() {
  const k = DATA.kpis;
  const txt = `*REPORTE FLOTA CMPC — ${DATA.fecha_foco_cl}*\n` +
    `• En Ruta Hoy: ${k.en_ruta_hoy} | Ausentes: ${k.ausentes_hoy}\n` +
    `• Viajaron Sábado (${DATA.fecha_sabado_cl}): ${k.viajaron_sabado}\n` +
    `• Despachos Mes: ${k.despachos_mes} | Cumplen Art. 25 bis: ${k.cumplen_art25}/${k.total_activos}\n` +
    `• Bono Feriados ($40k/d): $${k.total_bono_feriados.toLocaleString('es-CL')}`;
  navigator.clipboard.writeText(txt);
  alert('Reporte copiado al portapapeles.');
}

document.getElementById('fechaFocoInput').value = '2026-11-30';
cargarTodo();
</script>
</body>
</html>
"""

with app.app_context():
    init_db()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000)
