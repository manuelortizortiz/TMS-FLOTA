import os
import calendar
from datetime import date, datetime
from flask import Flask, request, jsonify, render_template_string
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import text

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

import io
import json
import re
import openpyxl

try:
    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    from googleapiclient.http import MediaIoBaseDownload
    HAS_GOOGLE_API = True
except ImportError:
    HAS_GOOGLE_API = False

try:
    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    from googleapiclient.http import MediaIoBaseDownload
    HAS_GOOGLE_API = True
except ImportError:
    HAS_GOOGLE_API = False


def cargar_credenciales_json():
    """
    Carga credenciales de Cuenta de Servicio desde:
    1) GOOGLE_SERVICE_ACCOUNT_JSON (string JSON en env)
    2) GOOGLE_SERVICE_ACCOUNT_JSON_B64 (base64 en env)
    3) GOOGLE_APPLICATION_CREDENTIALS o /app/credentials/service_account.json
    """
    raw_json = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
    if raw_json:
        return json.loads(raw_json)

    b64_json = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON_B64", "").strip()
    if b64_json:
        import base64
        decoded = base64.b64decode(b64_json).decode("utf-8")
        return json.loads(decoded)

    ruta = os.environ.get("GOOGLE_APPLICATION_CREDENTIALS", "/app/credentials/service_account.json")
    if ruta and os.path.exists(ruta):
        with open(ruta, "r", encoding="utf-8") as f:
            return json.load(f)

    return None


def construir_servicio_drive_readonly():
    if not HAS_GOOGLE_API:
        raise RuntimeError("Faltan paquetes google-api-python-client o google-auth en la imagen.")
    info = cargar_credenciales_json()
    if not info:
        raise RuntimeError(
            "No se encontraron credenciales JSON de Cuenta de Servicio. "
            "Configure GOOGLE_SERVICE_ACCOUNT_JSON (o GOOGLE_APPLICATION_CREDENTIALS) en Coolify."
        )
    creds = service_account.Credentials.from_service_account_info(
        info,
        scopes=["https://www.googleapis.com/auth/drive.readonly"]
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


def normalizar_rut(val: str) -> str:
    if not val:
        return ""
    limpio = re.sub(r"[^0-9K]", "", normalizar_texto(val))
    if len(limpio) > 1:
        return f"{limpio[:-1].lstrip('0')}-{limpio[-1]}"
    return limpio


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
    "NOV": 11, "NOVIEMBRE": 11,
    "DIC": 12, "DICIEMBRE": 12,
}


def parsear_fecha_iso(val, default_year: int = 2026):
    if isinstance(val, datetime):
        return val.date().isoformat()
    if isinstance(val, date):
        return val.isoformat()
    if not val:
        return ""
    txt = str(val).strip()
    # 1) Formato explícito DD-MM-YYYY o DD/MM/YYYY (ej. 30-11-2026 o 01/12/2026)
    m = re.search(r"\b(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})\b", txt)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if y < 100:
            y += 2000
        if 1 <= mo <= 12 and 1 <= d <= 31:
            return f"{y:04d}-{mo:02d}-{d:02d}"
    # 2) Formato ISO YYYY-MM-DD
    m = re.search(r"\b(\d{4})-(\d{2})-(\d{2})\b", txt)
    if m:
        return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    # 3) Detectar fechas tipo 'LUNES 13 JULIO', '01 DIC', 'DICIEMBRE 2026'
    txt_norm = normalizar_texto(txt)
    m_mes_dia = re.search(r"\b(\d{1,2})\s+(?:DE\s+)?([A-Z]{3,10})(?:\s+(\d{4}))?\b", txt_norm)
    if m_mes_dia:
        d = int(m_mes_dia.group(1))
        mes_str = m_mes_dia.group(2)
        y = int(m_mes_dia.group(3)) if m_mes_dia.group(3) else default_year
        if mes_str in MESES_ES and 1 <= d <= 31:
            return f"{y:04d}-{MESES_ES[mes_str]:02d}-{d:02d}"
    m_dia_mes = re.search(r"\b([A-Z]{3,10})\s+(\d{1,2})(?:\s+(\d{4}))?\b", txt_norm)
    if m_dia_mes:
        mes_str = m_dia_mes.group(1)
        d = int(m_dia_mes.group(2))
        y = int(m_dia_mes.group(3)) if m_dia_mes.group(3) else default_year
        if mes_str in MESES_ES and 1 <= d <= 31:
            return f"{y:04d}-{MESES_ES[mes_str]:02d}-{d:02d}"
    return ""


def formatear_fecha_cl(fecha_iso: str) -> str:
    """Convierte YYYY-MM-DD a DD-MM-YYYY para visualización y alertas."""
    if not fecha_iso:
        return ""
    m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", str(fecha_iso).strip())
    if m:
        return f"{m.group(3)}-{m.group(2)}-{m.group(1)}"
    return str(fecha_iso)


def extraer_fecha_hoja(titulo_hoja: str, year: int, month: int):
    """
    Extrae una fecha YYYY-MM-DD desde el nombre de la hoja (soporta DD-MM-YYYY, DD/MM/YYYY,
    DD-MM, día/mes o mes/año).
    """
    if not titulo_hoja:
        return ""
    f_directa = parsear_fecha_iso(titulo_hoja, default_year=year)
    if f_directa:
        return f_directa
    t_norm = normalizar_texto(titulo_hoja)
    # Formato DD-MM o DD/MM sin año en el nombre de la hoja (ej. '01-12' o '30-11')
    m_dm = re.search(r"\b(\d{1,2})[-/](\d{1,2})\b", t_norm)
    if m_dm:
        d, mo = int(m_dm.group(1)), int(m_dm.group(2))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            return f"{year:04d}-{mo:02d}-{d:02d}"
    m_ym = re.search(r"\b(20\d{2})[-_/](\d{1,2})\b", t_norm)
    if m_ym:
        y, mo = int(m_ym.group(1)), int(m_ym.group(2))
        if 1 <= mo <= 12:
            return f"{y:04d}-{mo:02d}-01"
    for nom_mes, num_mes in MESES_ES.items():
        if re.search(rf"\b{nom_mes}\b", t_norm):
            m_d = re.search(r"\b(\d{1,2})\b", t_norm)
            dia = int(m_d.group(1)) if m_d and 1 <= int(m_d.group(1)) <= 31 else 1
            return f"{year:04d}-{num_mes:02d}-{dia:02d}"
    return ""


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
    """
    Evita confundir etiquetas de ruta/bodega (ej. CMPC04, DYC05, STGO08, SAI01) con patentes reales.
    """
    if not patente_norm:
        return True
    if re.fullmatch(r"(?:CMPC|CMCP|DYC|STGO|VALPO|SAI|MAULE|CORONEL|LOTA|VI|RUTA|RET)\d{1,3}", patente_norm):
        return True
    return False


def _buscar_archivo_drive(service, nombre_archivo: str, file_id_env: str = ""):
    env_id = os.environ.get(file_id_env, "").strip() if file_id_env else ""
    if env_id:
        meta = service.files().get(fileId=env_id, fields="id,name,mimeType,modifiedTime").execute()
        return meta

    q = f"name = '{nombre_archivo}' and trashed = false"
    res = service.files().list(q=q, pageSize=10, fields="files(id,name,mimeType,modifiedTime)").execute()
    files = res.get("files", [])
    if files:
        return files[0]
    raise FileNotFoundError(f"No se encontró '{nombre_archivo}' en Google Drive con la Cuenta de Servicio.")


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
    """
    Lee COORDINACION_CMCP.xlsx en modo streaming (read_only=True), usando la fecha de la fila,
    del bloque diario o del nombre de la hoja cuando la celda no trae fecha.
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
                if f_detectada and ("NRO" in line_txt or "OT" in line_txt or len([x for x in row if x is not None]) <= 3):
                    fecha_bloque = f_detectada

                celdas_norm = [normalizar_texto(str(v)) if v is not None else "" for v in row]
                if any(k in celdas_norm for k in ("CONDUCTOR", "CHOFER")) and any(k in celdas_norm for k in ("TRACTO", "PATENTE", "OT")):
                    col_map = {}
                    for idx, h in enumerate(celdas_norm):
                        if h in ("CONDUCTOR", "CHOFER", "NOMBRE"):
                            col_map["conductor"] = idx
                        elif h in ("RUT",):
                            col_map["rut"] = idx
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

                rut_raw = row[col_map["rut"]] if "rut" in col_map and col_map["rut"] < len(row) else ""
                tracto_raw = row[col_map["tracto"]] if "tracto" in col_map and col_map["tracto"] < len(row) else ""
                semi_raw = row[col_map["remolque"]] if "remolque" in col_map and col_map["remolque"] < len(row) else ""
                ot_raw = row[col_map["ot"]] if "ot" in col_map and col_map["ot"] < len(row) else ""
                dest_raw = row[col_map["destino"]] if "destino" in col_map and col_map["destino"] < len(row) else ""
                f_celda = ""
                if "fecha" in col_map and col_map["fecha"] < len(row):
                    f_celda = parsear_fecha_iso(row[col_map["fecha"]], default_year=year)

                fecha_iso = f_celda or fecha_bloque or fecha_hoja
                # Si la hoja trae solo un día como "LUNES 30" o "SABADO 15 FERIADO", inferir YYYY-MM-DD del mes solicitado
                if not fecha_iso and ws.title:
                    m_dia_sol = re.search(r"\b(\d{1,2})\b", normalizar_texto(ws.title))
                    if m_dia_sol:
                        d_num = int(m_dia_sol.group(1))
                        max_d = calendar.monthrange(year, month)[1]
                        if 1 <= d_num <= max_d:
                            fecha_iso = f"{year:04d}-{month:02d}-{d_num:02d}"
                if fecha_iso and not fecha_iso.startswith(prefijo):
                    continue

                pat_norm = normalizar_patente(str(tracto_raw))
                if es_codigo_zona_o_destino(pat_norm):
                    pat_norm = ""

                registros.append({
                    "fuente": "COORDINACION_CMCP",
                    "hoja": ws.title,
                    "fecha": fecha_iso or "",
                    "conductor_raw": str(cond_raw).strip(),
                    "conductor_norm": normalizar_texto(str(cond_raw)),
                    "rut_norm": normalizar_rut(str(rut_raw)),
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
    """
    Lee el archivo CMPC en modo streaming (read_only=True), usando la fecha de filas
    cercanas o del nombre de la hoja cuando no viene fecha explícita.
    """
    import time
    from collections import deque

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
                        if not f_detectada and ws.title:
                            m_dia_sol = re.search(r"\b(\d{1,2})\b", normalizar_texto(ws.title))
                            if m_dia_sol:
                                d_num = int(m_dia_sol.group(1))
                                max_d = calendar.monthrange(year, month)[1]
                                if 1 <= d_num <= max_d:
                                    f_detectada = f"{year:04d}-{month:02d}-{d_num:02d}"

                        if f_detectada and not f_detectada.startswith(prefijo):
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
                            "fecha": f_detectada or "",
                            "conductor_raw": txt,
                            "conductor_norm": normalizar_texto(txt),
                            "rut_norm": "",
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
    """
    Busca coincidencia de chofer por nombre normalizado completo o inicial+apellido exacto
    (evita que 'GONZALEZ' coincida con múltiples González distintos).
    """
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

        # Apellido principal suele ser el último token en nombre_corto (ej. 'J. ZAPATA' -> 'ZAPATA')
        apellido_db = toks_db[-1]
        inicial_db = toks_db[0][0] if toks_db[0] else ""

        # Nombre en planilla puede venir como 'JOSE IGNACIO GONZALEZ ZAPATA' o 'J. ZAPATA'
        tiene_apellido = apellido_db in tokens_busqueda
        if not tiene_apellido:
            continue

        # Verificar si inicial o nombre coincide para evitar colisión entre homónimos de apellido
        inicial_planilla = tokens_busqueda[0][0] if tokens_busqueda[0] else ""
        coincide_nombre = (
            (inicial_db and inicial_planilla and inicial_db == inicial_planilla)
            or any(t.startswith(inicial_db) and len(t) > 2 for t in tokens_busqueda if inicial_db)
            or any(len(t) > 2 and t in c_norm for t in toks_db[:-1])
        )

        # Si el planillero puso solo apellido o nombre distinto, no forzar match ambiguo
        if len(toks_db) >= 2 and not coincide_nombre:
            continue

        score = 2 + (1 if coincide_nombre else 0)
        if score > mejor_score:
            mejor_score = score
            mejor = ch

    return mejor


def auditar_y_cruzar_drive(choferes_db, progs_db, year: int, month: int):
    """
    Sincroniza COORDINACION_CMCP.xlsx y CMPC desde Google Drive vía Cuenta de Servicio JSON,
    deduplica registros, resuelve fechas desde fila/bloque/hoja y genera alertas limpias.
    """
    service = construir_servicio_drive_readonly()
    meta_coord = _buscar_archivo_drive(service, "COORDINACION_CMCP.xlsx", "DRIVE_FILE_ID_COORDINACION")
    meta_cmpc = _buscar_archivo_drive(service, "CMPC", "DRIVE_FILE_ID_CMPC")

    bytes_coord = _descargar_xlsx_bytes(service, meta_coord)
    bytes_cmpc = _descargar_xlsx_bytes(service, meta_cmpc)

    recs_coord = parsear_coordinacion_cmcp(bytes_coord, year, month)
    recs_cmpc = parsear_cmpc_retornos(bytes_cmpc, year, month)
    todos_recs = recs_coord + recs_cmpc

    # Deduplicar registros idénticos de planilla
    recs_unicos = []
    vistos_reg = set()
    for r in todos_recs:
        clave_r = (
            r["fuente"],
            r["fecha"],
            r["conductor_norm"],
            r["patente"],
            r["ot"],
            r["tipo_mov"],
        )
        if clave_r in vistos_reg:
            continue
        vistos_reg.add(clave_r)
        recs_unicos.append(r)

    por_patente = {}
    for ch in choferes_db:
        p_tr = normalizar_patente(ch.tracto)
        if p_tr and not es_codigo_zona_o_destino(p_tr) and p_tr != "PENDIENTE":
            por_patente[p_tr] = ch

    prog_index = {}
    for p in progs_db:
        prog_index[(p.chofer_id, p.fecha.isoformat())] = p

    alertas_auditoria = []
    alertas_vistas = set()
    ots_por_fecha = {}
    cruces_validados = []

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

        # 1) Detectar cruce inconsistente de Chofer vs Patente (solo cuando ambos se identifican con certeza)
        if ch_by_name and ch_by_pat and ch_by_name.id != ch_by_pat.id:
            pat_chofer_db = normalizar_patente(ch_by_name.tracto)
            if pat_chofer_db and pat_chofer_db != pat:
                add_alerta({
                    "nivel": "CRITICA",
                    "tipo": "CRUCE_CHOFER_PATENTE",
                    "fecha": fecha_cl or "SIN_FECHA",
                    "fuente": rec["fuente"],
                    "ot": rec["ot"],
                    "detalle": (
                        f"[{rec['fuente']} - {fecha_cl or 'SIN_FECHA'} ({rec['hoja']})] Chofer '{rec['conductor_raw']}' "
                        f"tiene asignado {ch_by_name.tracto} en TMS, pero figura con patente {pat} ({ch_by_pat.nombre_corto})."
                    )
                })
        elif pat and not ch_by_pat and not ch_by_name:
            add_alerta({
                "nivel": "ALTA",
                "tipo": "PATENTE_NO_ENCONTRADA",
                "fecha": fecha_cl or "SIN_FECHA",
                "fuente": rec["fuente"],
                "ot": rec["ot"],
                "detalle": f"[{rec['fuente']} - {fecha_cl or 'SIN_FECHA'} ({rec['hoja']})] Patente '{pat}' no registrada en maestra de choferes ({rec['conductor_raw']})."
            })

        # 2) Detectar OT duplicada o cancelada
        ot_val = limpiar_ot(rec.get("ot"))
        if ot_val:
            ot_up = ot_val.upper()
            if "CANCEL" in ot_up or "ANUL" in ot_up:
                add_alerta({
                    "nivel": "ALTA",
                    "tipo": "OT_CANCELADA",
                    "fecha": fecha_cl or "SIN_FECHA",
                    "fuente": rec["fuente"],
                    "ot": ot_val,
                    "detalle": f"[{rec['fuente']} - {fecha_cl or 'SIN_FECHA'} ({rec['hoja']})] OT marcada como cancelada/anulada: {ot_val} ({rec['conductor_raw']})."
                })
            clave_ot = (ot_val, fecha_iso)
            firma_actual = (c_norm, pat)
            if clave_ot in ots_por_fecha and ots_por_fecha[clave_ot] != firma_actual:
                add_alerta({
                    "nivel": "CRITICA",
                    "tipo": "OT_DUPLICADA",
                    "fecha": fecha_cl or "SIN_FECHA",
                    "fuente": rec["fuente"],
                    "ot": ot_val,
                    "detalle": f"[{rec['fuente']} - {fecha_cl or 'SIN_FECHA'} ({rec['hoja']})] OT {ot_val} asignada a distintos datos ({rec['conductor_raw']} / {pat})."
                })
            else:
                ots_por_fecha[clave_ot] = firma_actual

        # 3) Cruzar contra programación diaria del TMS y detectar horas/estados inconsistentes
        ch_resuelto = ch_by_name or ch_by_pat
        if ch_resuelto:
            prog_db = prog_index.get((ch_resuelto.id, fecha_iso)) if fecha_iso else None
            est_db = (prog_db.estado_turno or "LIBRE").strip().upper() if prog_db else "SIN_REGISTRO"
            hc_db = float(prog_db.horas_conduccion or 0.0) if prog_db else 0.0

            if est_db in ("PERMISO", "LICENCIA MEDICA", "LICENCIA MÉDICA", "VACACIONES", "TALLER"):
                add_alerta({
                    "nivel": "CRITICA",
                    "tipo": "TRABAJO_EN_AUSENCIA",
                    "fecha": fecha_cl or "SIN_FECHA",
                    "fuente": rec["fuente"],
                    "ot": ot_val,
                    "detalle": (
                        f"[{rec['fuente']} - {fecha_cl or 'SIN_FECHA'} ({rec['hoja']})] {ch_resuelto.nombre_corto} figura en '{prog_db.estado_turno}' "
                        f"en el TMS pero registra movimiento ({rec['tipo_mov']}) con patente {pat or ch_resuelto.tracto}."
                    )
                })

            if hc_db > 10.0:
                add_alerta({
                    "nivel": "CRITICA",
                    "tipo": "HORAS_INCONSISTENTES_10H",
                    "fecha": fecha_cl or "SIN_FECHA",
                    "fuente": rec["fuente"],
                    "ot": ot_val,
                    "detalle": f"[{rec['fuente']} - {fecha_cl or 'SIN_FECHA'} ({rec['hoja']})] {ch_resuelto.nombre_corto} registra {hc_db:.1f} h en TMS (excede tope diario 10,0 h)."
                })

            cruces_validados.append({
                "fecha": fecha_cl or "SIN_FECHA",
                "fuente": rec["fuente"],
                "chofer_tms": ch_resuelto.nombre_corto,
                "trio": ch_resuelto.trio,
                "patente": pat or ch_resuelto.tracto,
                "ot": ot_val,
                "tipo_mov": rec["tipo_mov"],
                "estado_tms": est_db,
            })

    return {
        "status": "ok",
        "periodo": f"{year}-{month:02d}",
        "archivos": {
            "coordinacion_cmcp": {"name": meta_coord.get("name"), "modifiedTime": meta_coord.get("modifiedTime"), "registros": len(recs_coord)},
            "cmpc": {"name": meta_cmpc.get("name"), "modifiedTime": meta_cmpc.get("modifiedTime"), "registros": len(recs_cmpc)},
        },
        "total_registros_leidos": len(recs_unicos),
        "cruces_count": len(cruces_validados),
        "alertas_count": len(alertas_auditoria),
        "alertas": alertas_auditoria,
        "cruces": cruces_validados[:100],
    }


# ==============================================================================
# PARÁMETROS LEGALES Y OPERACIONALES (FASE 1 CONFIRMADA)
# ==============================================================================
MAX_CONDUCCION_DIA = 10.0       # Máximo 10,0 h conducción diaria
MAX_CONDUCCION_MES = 180.0      # Máximo 180,0 h conducción mensual (Art. 25 bis)
MAX_ESPERA_MES = 88.0           # Máximo 88,0 h espera mensual (separada de las 180 h)
TRAMO_CONTINUO_MAX = 5.0        # Máximo 5,0 h continuas sin descanso
DESCANSO_CADA_5H = 2.0          # Descanso mínimo de 2,0 h cada 5,0 h conducidas
DESCANSO_POR_HORA = 0.4         # 24 minutos por cada hora conducida (24/60 = 0.4)
MIN_DOMINGOS_LIBRES = 2         # Mínimo 2 domingos libres al mes

VALOR_VIATICO_DIA = 11000       # $11.000 CLP/día (se descuenta por día de ausencia)
VALOR_FERIADO_DIA = 40000       # $40.000 CLP/día basta con estar en el camión ese día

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
ESTADOS_LIBRES = {"", "LIBRE", "L", "DESCANSO", "DESC", "FERIADO", "OFF", "SIN PROGRAMA"}

FERIADOS_CHILE = {
    # 2026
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
    # 2027
    "2027-01-01": "Año Nuevo",
    "2027-03-26": "Viernes Santo",
    "2027-03-27": "Sábado Santo",
    "2027-05-01": "Día Nacional del Trabajo",
    "2027-05-21": "Día de las Glorias Navales",
    "2027-06-21": "Día Nacional de los Pueblos Indígenas",
    "2027-06-28": "San Pedro y San Pablo",
    "2027-07-16": "Día de la Virgen del Carmen",
    "2027-08-15": "Asunción de la Virgen",
    "2027-09-18": "Independencia Nacional",
    "2027-09-19": "Día de las Glorias del Ejército",
    "2027-10-11": "Encuentro de Dos Mundos",
    "2027-10-31": "Día de las Iglesias Evangélicas",
    "2027-11-01": "Día de Todos los Santos",
    "2027-12-08": "Inmaculada Concepción",
    "2027-12-25": "Navidad",
}

# ==============================================================================
# MODELOS MAPEADOS AL ESQUEMA REAL DE POSTGRESQL EN PRODUCCIÓN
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
    # Columnas agregadas de forma no destructiva para Fase 1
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


# ==============================================================================
# INICIALIZACIÓN Y MIGRACIÓN NO DESTRUCTIVA
# ==============================================================================
def init_db():
    try:
        db.create_all()
    except Exception:
        db.session.rollback()
    is_pg = "postgresql" in app.config["SQLALCHEMY_DATABASE_URI"]
    if is_pg:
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

    # Sincronizar parámetros legales base si la tabla existe vacía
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
# UTILIDADES DE CLASIFICACIÓN Y CÁLCULO ART. 25 BIS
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
    """
    Devuelve (en_camion, ausencia_cat, h_cond, h_esp, h_desc, max_cont).
    Usa valores explícitos si el coordinador/GPS los ingresó; si vienen NULL de la malla
    original, infiere horas base compatibles con tope 10 h/día y 2 h descanso cada 5 h.
    """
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

    # Está operando en el camión
    if prog.horas_conduccion is not None:
        hc = float(prog.horas_conduccion)
        he = float(prog.horas_espera or 0.0)
        hd = float(prog.horas_descanso if prog.horas_descanso is not None else round(hc * DESCANSO_POR_HORA, 2))
        mc = float(prog.max_tramo_continuo if prog.max_tramo_continuo is not None else min(hc, 5.0))
        return (True, None, hc, he, hd, mc)

    # Estimación base para filas heredadas de programacion_diaria sin horas explícitas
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
        # Turno completo / RUTA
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
            "tipo": "PATENTE_PENDIENTE",
            "conductor": chofer.nombre_corto,
            "trio": chofer.trio,
            "fecha": f"{year}-{month:02d}",
            "detalle": f"Patente pendiente: {chofer.nombre_corto} ({chofer.trio}) — completar en Flota & Patentes."
        })

    for d in range(1, num_dias + 1):
        f_str = date(year, month, d).isoformat()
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
                    "tipo": "AUSENCIA_CON_HORAS",
                    "conductor": chofer.nombre_corto,
                    "trio": chofer.trio,
                    "fecha": f_str,
                    "detalle": f"{chofer.nombre_corto} ({chofer.trio}) tiene '{ausencia_cat}' el {f_str} pero registra horas en camión."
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

            # Regla 1: Máximo 10,0 h conducción diaria
            if h_cond > MAX_CONDUCCION_DIA:
                alertas.append({
                    "nivel": "CRITICA",
                    "tipo": "EXCESO_DIARIO_10H",
                    "conductor": chofer.nombre_corto,
                    "trio": chofer.trio,
                    "fecha": f_str,
                    "detalle": f"{chofer.nombre_corto} ({chofer.trio}) condujo {h_cond:.1f} h el {f_str} (tope diario 10,0 h)."
                })

            # Regla 3: Descanso 2 h cada 5 h continuas o 24 min por hora manejada
            descanso_req = round(h_cond * DESCANSO_POR_HORA, 2)
            if max_cont > TRAMO_CONTINUO_MAX and h_desc < DESCANSO_CADA_5H:
                alertas.append({
                    "nivel": "ALTA",
                    "tipo": "DESCANSO_5H_INSUFICIENTE",
                    "conductor": chofer.nombre_corto,
                    "trio": chofer.trio,
                    "fecha": f_str,
                    "detalle": f"{chofer.nombre_corto} ({chofer.trio}) condujo {max_cont:.1f} h continuas el {f_str} con {h_desc:.1f} h de descanso (mín. 2,0 h cada 5 h)."
                })
            elif h_cond > 0 and (h_desc + 0.05) < descanso_req:
                alertas.append({
                    "nivel": "MEDIA",
                    "tipo": "DESCANSO_24MIN_INSUFICIENTE",
                    "conductor": chofer.nombre_corto,
                    "trio": chofer.trio,
                    "fecha": f_str,
                    "detalle": f"{chofer.nombre_corto} ({chofer.trio}) registra {h_desc:.1f} h de descanso el {f_str}; requiere {descanso_req:.1f} h (24 min/h)."
                })

    domingos_libres = len(domingos_mes - domingos_trabajados)

    # Regla 1: Tope mensual 180,0 h conducción (sin incluir espera)
    if round(total_conduccion, 2) > MAX_CONDUCCION_MES:
        alertas.append({
            "nivel": "CRITICA",
            "tipo": "EXCESO_MENSUAL_180H",
            "conductor": chofer.nombre_corto,
            "trio": chofer.trio,
            "fecha": f"{year}-{month:02d}",
            "detalle": f"Art. 25 bis: {chofer.nombre_corto} ({chofer.trio}) — Manejo {total_conduccion:.1f} h (tope 180,0 h) | Dom. libres: {domingos_libres}."
        })

    # Regla 2: Tope mensual 88,0 h espera (separado de las 180 h)
    if round(total_espera, 2) > MAX_ESPERA_MES:
        alertas.append({
            "nivel": "ALTA",
            "tipo": "EXCESO_ESPERA_88H",
            "conductor": chofer.nombre_corto,
            "trio": chofer.trio,
            "fecha": f"{year}-{month:02d}",
            "detalle": f"Espera Art. 25 bis: {chofer.nombre_corto} ({chofer.trio}) — Espera {total_espera:.1f} h (tope 88,0 h)."
        })

    # Regla legal: Mínimo 2 domingos libres
    if chofer.es_activo and domingos_libres < MIN_DOMINGOS_LIBRES:
        alertas.append({
            "nivel": "CRITICA",
            "tipo": "DOMINGOS_INSUFICIENTES",
            "conductor": chofer.nombre_corto,
            "trio": chofer.trio,
            "fecha": f"{year}-{month:02d}",
            "detalle": f"Descanso dominical: {chofer.nombre_corto} ({chofer.trio}) tiene {domingos_libres} dom. libre(s) (mínimo 2)."
        })

    # Regla 4 y 5: Viáticos ($11.000/día descontado en ausencias) y Feriados ($40.000/día)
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
        "reglas": {
            "max_conduccion_dia": MAX_CONDUCCION_DIA,
            "max_conduccion_mes": MAX_CONDUCCION_MES,
            "max_espera_mes": MAX_ESPERA_MES,
            "descanso_cada_5h": DESCANSO_CADA_5H,
            "viatico_dia_clp": VALOR_VIATICO_DIA,
            "feriado_dia_clp": VALOR_FERIADO_DIA,
        }
    })


@app.route("/api/dashboard")
def api_dashboard():
    year = int(request.args.get("year", 2026))
    month = int(request.args.get("month", 12))
    num_dias = calendar.monthrange(year, month)[1]
    f_ini = date(year, month, 1)
    f_fin = date(year, month, num_dias)

    param = ParametrosLegales.query.first() or ParametrosLegales()
    choferes = Chofer.query.order_by(Chofer.trio, Chofer.id).all()
    choferes.sort(key=lambda c: (not c.es_activo, c.trio or "ZZZ", c.id))

    progs = ProgramacionDiaria.query.filter(
        ProgramacionDiaria.fecha >= f_ini,
        ProgramacionDiaria.fecha <= f_fin
    ).all()

    feriados_mes = obtener_feriados_activos(year, month)

    prog_por_chofer = {}
    despachos_mes = 0
    for p in progs:
        f_str = p.fecha.isoformat()
        prog_por_chofer.setdefault(p.chofer_id, {})[f_str] = p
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

    activos = [r for r in resultados if r["activo"]]
    cumplen = sum(1 for r in activos if r["cumple"])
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
                "dia": d,
                "es_domingo": dt.weekday() == 6,
                "es_feriado": f_str in feriados_mes,
                "estado": est_lbl,
                "en_camion": en_cam,
                "es_ausencia": bool(aus),
                "horas_conduccion": hc,
                "horas_espera": he,
                "horas_descanso": hd,
                "max_tramo_continuo": mc,
                "destino": p.destino if p else "",
                "tipo_retorno": p.tipo_retorno if p else "",
                "ot": p.ot if p else "",
            })
        matriz.append({
            "chofer_id": ch.id,
            "trio": ch.trio,
            "nombre": ch.nombre_corto,
            "activo": ch.es_activo,
            "dias": dias,
        })

    contingencias = [
        {
            "id": b.id,
            "fecha": b.fecha.isoformat() if b.fecha else "",
            "tipo": b.tipo,
            "chofer_afectado": b.chofer_afectado,
            "unidad": b.unidad,
            "solucion": b.solucion,
            "estado": b.estado,
            "observaciones": b.observaciones,
        }
        for b in BitacoraContingencia.query.order_by(BitacoraContingencia.fecha.desc(), BitacoraContingencia.id.desc()).limit(50).all()
    ]

    return jsonify({
        "year": year,
        "month": month,
        "feriados": feriados_mes,
        "estados_ausencia": ESTADOS_AUSENCIA,
        "kpis": {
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
    if "tipo_retorno" in data:
        p.tipo_retorno = data["tipo_retorno"]
    if "ot" in data:
        p.ot = data["ot"]
    if "observacion" in data:
        p.observacion = data["observacion"]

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


@app.route("/api/contingencia", methods=["POST"])
def registrar_contingencia():
    data = request.get_json(force=True)
    b = BitacoraContingencia(
        fecha=date.fromisoformat(data["fecha"]),
        tipo=data.get("tipo", "Permiso / Reemplazo"),
        chofer_afectado=data.get("chofer_afectado", ""),
        unidad=data.get("unidad", ""),
        solucion=data.get("solucion", ""),
        estado=data.get("estado", "Resuelto"),
        observaciones=data.get("observaciones", ""),
    )
    db.session.add(b)
    db.session.commit()
    return jsonify({"status": "ok", "id": b.id})


@app.route("/api/drive/sync", methods=["GET", "POST"])
def api_drive_sync():
    payload = request.get_json(silent=True) or {}
    year = int(payload.get("year") or request.args.get("year") or 2026)
    month = int(payload.get("month") or request.args.get("month") or 12)
    num_dias = calendar.monthrange(year, month)[1]
    f_ini = date(year, month, 1)
    f_fin = date(year, month, num_dias)

    choferes = Chofer.query.all()
    progs = ProgramacionDiaria.query.filter(
        ProgramacionDiaria.fecha >= f_ini,
        ProgramacionDiaria.fecha <= f_fin
    ).all()

    try:
        resultado = auditar_y_cruzar_drive(choferes, progs, year, month)
        return jsonify(resultado)
    except Exception as exc:
        return jsonify({
            "status": "error",
            "credenciales_configuradas": bool(cargar_credenciales_json()),
            "error": str(exc),
            "alertas": [],
            "cruces": [],
        }), 200


@app.route("/api/reemplazos")
def recomendar_reemplazos():
    fecha_str = request.args.get("fecha", "2026-12-01")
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
    return jsonify({"fecha": fecha_str, "candidatos": candidatos})


@app.route("/")
def index():
    return render_template_string(HTML_TEMPLATE)


HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>TMS — Control Flota & Art. 25 bis (Chile)</title>
  <link href="https://fonts.googleapis.com/css2?family=Roboto:wght@400;500;700&display=swap" rel="stylesheet">
  <style>
    :root {
      --bg: #0b1120; --card: #131c31; --border: #23304d; --text: #f1f5f9;
      --muted: #94a3b8; --blue: #2563eb; --green: #10b981; --amber: #f59e0b; --red: #ef4444;
    }
    * { box-sizing: border-box; font-family: 'Roboto', sans-serif; }
    body { margin: 0; background: var(--bg); color: var(--text); padding: 18px; }
    .topbar { display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 12px; margin-bottom: 16px; }
    .brand { display: flex; align-items: center; gap: 12px; }
    .logo { background: var(--blue); color: #fff; font-weight: 700; padding: 10px 12px; border-radius: 10px; }
    .controls { display: flex; gap: 10px; align-items: center; flex-wrap: wrap; }
    select, input, button { background: var(--card); color: var(--text); border: 1px solid var(--border); padding: 8px 12px; border-radius: 8px; font-size: 13px; }
    button { cursor: pointer; font-weight: 500; }
    .btn-primary { background: var(--blue); border-color: var(--blue); }
    .btn-green { background: #059669; border-color: #059669; }
    .tabs { display: flex; gap: 8px; flex-wrap: wrap; margin-bottom: 18px; }
    .tab { padding: 9px 15px; border-radius: 8px; background: var(--card); border: 1px solid var(--border); color: var(--muted); }
    .tab.active { background: var(--blue); color: #fff; border-color: var(--blue); }
    .kpis { display: grid; grid-template-columns: repeat(auto-fit, minmax(175px, 1fr)); gap: 12px; margin-bottom: 18px; }
    .kpi { background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 14px; }
    .kpi-title { font-size: 11px; color: var(--muted); text-transform: uppercase; letter-spacing: .5px; }
    .kpi-val { font-size: 24px; font-weight: 700; margin: 6px 0 4px; }
    .kpi-sub { font-size: 12px; color: var(--muted); }
    .grid-2 { display: grid; grid-template-columns: 2fr 1fr; gap: 16px; }
    @media (max-width: 900px) { .grid-2 { grid-template-columns: 1fr; } }
    .panel { background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 16px; overflow-x: auto; }
    .alerta { border-radius: 8px; padding: 10px 12px; margin-bottom: 8px; font-size: 13px; border-left: 4px solid var(--amber); background: rgba(245,158,11,.08); }
    .alerta.CRITICA { border-left-color: var(--red); background: rgba(239,68,68,.12); }
    .alerta.ALTA { border-left-color: #f97316; background: rgba(249,115,22,.10); }
    table { width: 100%; border-collapse: collapse; font-size: 12.5px; }
    th, td { padding: 8px 10px; border-bottom: 1px solid var(--border); text-align: left; white-space: nowrap; }
    th { color: var(--muted); font-weight: 500; background: #0f172a; position: sticky; top: 0; }
    .badge { padding: 3px 8px; border-radius: 999px; font-size: 11px; font-weight: 700; }
    .ok { background: rgba(16,185,129,.18); color: #34d399; }
    .bad { background: rgba(239,68,68,.2); color: #f87171; }
    .warn { background: rgba(245,158,11,.2); color: #fbbf24; }
    .hidden { display: none; }
    .cell-btn { padding: 3px 6px; font-size: 11px; border-radius: 5px; }
  </style>
</head>
<body>
  <div class="topbar">
    <div class="brand">
      <div class="logo">TMS</div>
      <div>
        <div style="font-size:18px;font-weight:700;">Control Flota & Art. 25 bis (Chile)</div>
        <div style="font-size:12px;color:var(--muted);">11 Tríos • Tope 10h/día (2h desc/5h) • 180h Manejo • 88h Espera • PostgreSQL</div>
      </div>
    </div>
    <div class="controls">
      <select id="mesSelect" onchange="cargarTodo()">
        <option value="2026-12" selected>Diciembre 2026</option>
        <option value="2026-11">Noviembre 2026</option>
        <option value="2027-01">Enero 2027</option>
      </select>
      <input type="date" id="feriadoManualInput" title="Agregar feriado manual" />
      <button onclick="agregarFeriado()">+ Feriado ($40k)</button>
      <button class="btn-green" onclick="copiarWhatsapp()">Copiar Reporte WhatsApp</button>
    </div>
  </div>

  <div class="tabs">
    <button class="tab active" onclick="verTab('panel', this)">Panel & Alertas</button>
    <button class="tab" onclick="verTab('matriz', this)">Matriz 11 Tríos & Permisos</button>
    <button class="tab" onclick="verTab('art25', this)">Control Art. 25 bis & Viáticos</button>
    <button class="tab" onclick="verTab('flota', this)">Flota & Patentes</button>
    <button class="tab" onclick="verTab('contingencia', this)">Contingencias & Drive/GPS</button>
  </div>

  <div class="kpis" id="kpiContainer"></div>

  <div id="tab-panel" class="grid-2">
    <div class="panel">
      <h3 style="margin-top:0;">Centro de Alertas Operacionales & Art. 25 bis (<span id="alertCount">0</span>)</h3>
      <div id="alertList"></div>
    </div>
    <div class="panel">
      <h3 style="margin-top:0;">Recomendador de Reemplazo</h3>
      <p style="font-size:12px;color:var(--muted);">Choferes LIBRES hoy, sin carga mañana y con holgura bajo 180 h:</p>
      <div style="display:flex;gap:8px;margin-bottom:12px;">
        <input type="date" id="fechaReemp" value="2026-12-01" onchange="buscarReemplazos()" />
        <button class="btn-primary" onclick="buscarReemplazos()">Buscar</button>
      </div>
      <div id="reempList"></div>
    </div>
  </div>

  <div id="tab-matriz" class="panel hidden">
    <h3 style="margin-top:0;">Programación Diaria, Permisos y Feriados (Clic en cualquier celda para editar estado/horas)</h3>
    <div id="matrizWrap"></div>
  </div>

  <div id="tab-art25" class="panel hidden">
    <h3 style="margin-top:0;">Liquidación Art. 25 bis: Manejo (180h), Espera (88h), Viáticos ($11k) y Feriados ($40k)</h3>
    <table>
      <thead>
        <tr>
          <th>Trío</th><th>Conductor</th><th>Tracto / Remolque</th><th>Vueltas</th>
          <th>Manejo (180h)</th><th>Saldo Cond.</th><th>Espera (88h)</th><th>Descanso</th>
          <th>Dom. Libres</th><th>Ausencias</th><th>Viático Desc.</th><th>Feriados</th><th>Bono Feriado</th><th>Estado</th>
        </tr>
      </thead>
      <tbody id="art25Body"></tbody>
    </table>
  </div>

  <div id="tab-flota" class="panel hidden">
    <h3 style="margin-top:0;">Asignación de Tractos y Semirremolques</h3>
    <table>
      <thead><tr><th>Trío</th><th>Conductor</th><th>Tipo</th><th>Tracto</th><th>Remolque</th><th>Estado</th><th>Acción</th></tr></thead>
      <tbody id="flotaBody"></tbody>
    </table>
  </div>

  <div id="tab-contingencia" class="panel hidden">
    <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;margin-bottom:12px;">
      <div>
        <h3 style="margin:0;">Auditoría Google Drive (JSON) — COORDINACION_CMCP.xlsx & CMPC</h3>
        <div id="driveSyncStatus" style="font-size:12px;color:var(--muted);margin-top:4px;">Listo para sincronizar vía Cuenta de Servicio (solo lectura).</div>
      </div>
      <button class="btn-primary" onclick="sincronizarDrive()">Sincronizar Drive (JSON)</button>
    </div>
    <div id="driveAlertsBox" style="margin-bottom:14px;"></div>
    <h4 style="margin:12px 0 8px;">Cruces Validados (Chofer + Patente + Fecha + OT)</h4>
    <table>
      <thead><tr><th>Fecha</th><th>Fuente</th><th>Chofer TMS</th><th>Trío</th><th>Patente</th><th>OT</th><th>Movimiento</th><th>Estado TMS</th></tr></thead>
      <tbody id="driveCrucesBody"><tr><td colspan="8" style="color:var(--muted);">Pulse "Sincronizar Drive (JSON)" para cruzar planillas.</td></tr></tbody>
    </table>
    <h4 style="margin:18px 0 8px;">Bitácora de Contingencias</h4>
    <table>
      <thead><tr><th>Fecha</th><th>Tipo</th><th>Chofer Afectado</th><th>Unidad</th><th>Solución</th><th>Estado</th></tr></thead>
      <tbody id="contBody"></tbody>
    </table>
  </div>

<script>
let DATA = null;

function verTab(id, btn) {
  document.querySelectorAll('.tab').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  ['panel','matriz','art25','flota','contingencia'].forEach(t => {
    document.getElementById('tab-' + t).classList.toggle('hidden', t !== id);
  });
}

async function cargarTodo() {
  const [y, m] = document.getElementById('mesSelect').value.split('-');
  const res = await fetch(`/api/dashboard?year=${y}&month=${m}`);
  DATA = await res.json();
  renderKPIs();
  renderAlertas();
  renderArt25();
  renderMatriz();
  renderFlota();
  renderContingencias();
  buscarReemplazos();
}

function renderKPIs() {
  const k = DATA.kpis;
  document.getElementById('kpiContainer').innerHTML = `
    <div class="kpi"><div class="kpi-title">Despachos Mes</div><div class="kpi-val" style="color:#38bdf8;">${k.despachos_mes}</div><div class="kpi-sub">Meta: 15/día Lun-Sáb</div></div>
    <div class="kpi"><div class="kpi-title">Cumplimiento Art. 25 bis</div><div class="kpi-val" style="color:${k.sobre_tope?'#fbbf24':'#34d399'};">${k.cumplen_art25}/${k.total_activos}</div><div class="kpi-sub">${k.sobre_tope} con alertas</div></div>
    <div class="kpi"><div class="kpi-title">Máx. Manejo Ord.</div><div class="kpi-val" style="color:${k.max_conduccion>180?'#f87171':'#34d399'};">${k.max_conduccion} h</div><div class="kpi-sub">Tope: 180h/mes • 10h/día</div></div>
    <div class="kpi"><div class="kpi-title">Máx. Espera Mes</div><div class="kpi-val" style="color:${k.max_espera>88?'#f87171':'#fbbf24'};">${k.max_espera} h</div><div class="kpi-sub">Tope separado: 88,0 h</div></div>
    <div class="kpi"><div class="kpi-title">Mín. Domingos Libres</div><div class="kpi-val" style="color:${k.min_domingos<2?'#f87171':'#34d399'};">${k.min_domingos} dom</div><div class="kpi-sub">Exigencia: ≥2/mes</div></div>
    <div class="kpi"><div class="kpi-title">Bono Feriados ($40k)</div><div class="kpi-val" style="color:#34d399;">$${k.total_bono_feriados.toLocaleString('es-CL')}</div><div class="kpi-sub">Viáticos desc.: -$${k.total_viaticos_descontados.toLocaleString('es-CL')}</div></div>
    <div class="kpi"><div class="kpi-title">Patentes Pendientes</div><div class="kpi-val" style="color:#fbbf24;">${k.patentes_pendientes}</div><div class="kpi-sub">${k.total_activos - k.patentes_pendientes}/${k.total_activos} completas</div></div>
  `;
}

function renderAlertas() {
  document.getElementById('alertCount').textContent = DATA.alertas.length;
  const html = DATA.alertas.length ? DATA.alertas.map(a =>
    `<div class="alerta ${a.nivel}"><strong>[${a.nivel}]</strong> ${a.detalle}</div>`
  ).join('') : '<div class="badge ok">Sin alertas activas — 100% en cumplimiento</div>';
  document.getElementById('alertList').innerHTML = html;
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
      <td><span class="badge ${c.cumple?'ok':'bad'}">${c.cumple?'CUMPLE':'ALERTA'}</span></td>
    </tr>
  `).join('');
}

function renderMatriz() {
  if (!DATA.matriz.length) return;
  const diasHdr = DATA.matriz[0].dias.map(d =>
    `<th style="text-align:center;color:${d.es_feriado?'#34d399':(d.es_domingo?'#f87171':'#94a3b8')};">${d.dia}${d.es_feriado?'★':''}</th>`
  ).join('');
  const rows = DATA.matriz.map(m => {
    const tds = m.dias.map(d => {
      let cls = '';
      let lbl = d.estado.slice(0,4).toUpperCase();
      if (d.es_ausencia) { cls = 'bad'; }
      else if (d.en_camion) { cls = 'ok'; lbl = `${d.estado.slice(0,3).toUpperCase()} ${d.horas_conduccion}h`; }
      else { lbl = 'LIB'; }
      return `<td style="text-align:center;"><button class="cell-btn ${cls}" onclick="editarCelda(${m.chofer_id},'${d.fecha}','${d.estado}',${d.horas_conduccion},${d.horas_espera},${d.horas_descanso})">${lbl}</button></td>`;
    }).join('');
    return `<tr><td><strong>${m.trio}</strong></td><td>${m.nombre}</td>${tds}</tr>`;
  }).join('');
  document.getElementById('matrizWrap').innerHTML = `<table><thead><tr><th>Trío</th><th>Conductor</th>${diasHdr}</tr></thead><tbody>${rows}</tbody></table>`;
}

async function editarCelda(choferId, fecha, estActual, hCond, hEsp, hDesc) {
  const nuevoEstado = prompt(`Estado para ${fecha}:\nOpciones: CARGA, RETORNO, RUTA, LIBRE, Permiso, Licencia Médica, Vacaciones, Taller, Otro`, estActual);
  if (nuevoEstado === null) return;
  const estTrim = nuevoEstado.trim();
  let hc = 0, he = 0, hd = 0, mc = 0;
  if (!['LIBRE', 'Permiso', 'Licencia Médica', 'Vacaciones', 'Taller', 'Otro'].includes(estTrim)) {
    hc = parseFloat(prompt("Horas conducción (máx 10.0):", hCond || 10.0) || "10.0");
    he = parseFloat(prompt("Horas espera:", hEsp || 4.0) || "4.0");
    hd = parseFloat(prompt("Horas descanso (mín 2h cada 5h / 24min/h):", hDesc || 4.0) || "4.0");
    mc = parseFloat(prompt("Tramo continuo máximo sin descanso (h):", Math.min(hc, 5.0)) || "5.0");
  }
  await fetch('/api/turno', {
    method: 'POST',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({
      chofer_id: choferId, fecha, estado: estTrim,
      horas_conduccion: hc, horas_espera: he, horas_descanso: hd, max_tramo_continuo: mc
    })
  });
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
  `).join('') : '<tr><td colspan="6" style="color:var(--muted);">Sin registros de contingencia aún.</td></tr>';
  document.getElementById('contBody').innerHTML = rows;
}

async function guardarFlota(id) {
  const tracto = document.getElementById('tr-' + id).value;
  const remolque = document.getElementById('rm-' + id).value;
  await fetch('/api/flota/' + id, {
    method: 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({ tracto, remolque })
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
  const fecha = document.getElementById('fechaReemp').value;
  const res = await fetch(`/api/reemplazos?fecha=${fecha}`);
  const d = await res.json();
  document.getElementById('reempList').innerHTML = d.candidatos.length
    ? d.candidatos.map(c => `<div class="alerta" style="border-left-color:var(--green);background:rgba(16,185,129,.08);"><strong>${c.nombre} (${c.trio})</strong> — ${c.tracto} • Acum: ${c.horas_acumuladas}h (Holgura: +${c.holgura}h)</div>`).join('')
    : '<div class="alerta CRITICA">No hay choferes libres sin carga al día siguiente. Activar chofer volante.</div>';
}


async function sincronizarDrive() {
  const [y, m] = document.getElementById('mesSelect').value.split('-');
  const st = document.getElementById('driveSyncStatus');
  st.textContent = 'Consultando Google Drive vía Cuenta de Servicio JSON...';
  const res = await fetch(`/api/drive/sync?year=${y}&month=${m}`);
  const d = await res.json();
  if (d.status !== 'ok') {
    st.innerHTML = `<span style="color:#f87171;">Error de conexión Drive: ${d.error}</span>`;
    return;
  }
  st.innerHTML = `<span style="color:#34d399;">Sincronizado OK</span> • Registros leídos: <b>${d.total_registros_leidos}</b> • Cruces: <b>${d.cruces_count}</b> • Alertas auditoría: <b>${d.alertas_count}</b>`;
  document.getElementById('driveAlertsBox').innerHTML = d.alertas.length
    ? d.alertas.map(a => `<div class="alerta ${a.nivel}"><strong>[${a.nivel} - ${a.tipo}]</strong> ${a.detalle}</div>`).join('')
    : '<div class="badge ok">Sin inconsistencias detectadas entre Drive y TMS</div>';
  document.getElementById('driveCrucesBody').innerHTML = d.cruces.length
    ? d.cruces.map(c => `<tr><td>${c.fecha}</td><td>${c.fuente}</td><td>${c.chofer_tms}</td><td>${c.trio}</td><td>${c.patente}</td><td>${c.ot || '-'}</td><td>${c.tipo_mov}</td><td>${c.estado_tms}</td></tr>`).join('')
    : '<tr><td colspan="8" style="color:var(--muted);">Sin registros del mes en las planillas.</td></tr>';
}

function copiarWhatsapp() {
  const k = DATA.kpis;
  const txt = `*REPORTE FLOTA CMPC (${DATA.month}/${DATA.year})*\n` +
    `• Despachos mes: ${k.despachos_mes}\n` +
    `• Cumplimiento Art. 25 bis: ${k.cumplen_art25}/${k.total_activos}\n` +
    `• Máx. Manejo: ${k.max_conduccion}h / 180h | Máx. Espera: ${k.max_espera}h / 88h\n` +
    `• Bono Feriados ($40k/d): $${k.total_bono_feriados.toLocaleString('es-CL')}\n` +
    `• Alertas activas: ${DATA.alertas.length}`;
  navigator.clipboard.writeText(txt);
  alert('Reporte copiado al portapapeles.');
}

cargarTodo();
</script>
</body>
</html>
"""

with app.app_context():
    init_db()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000)
