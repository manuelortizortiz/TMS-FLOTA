import os
import io
import csv
import calendar
import datetime
import urllib.parse
import requests
from flask import Flask, render_template, request, jsonify, Response
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy.exc import IntegrityError
from sqlalchemy.dialects.postgresql import insert as pg_insert

app = Flask(__name__)


def detect_pg_driver() -> str:
    try:
        import psycopg  # noqa: F401
        return "postgresql+psycopg"
    except ImportError:
        pass
    try:
        import psycopg2  # noqa: F401
        return "postgresql+psycopg2"
    except ImportError:
        pass
    return "postgresql"


def build_db_uri() -> str:
    raw = (os.environ.get("DATABASE_URL") or "").strip().strip('"').strip("'")
    if raw.startswith("DATABASE_URL="):
        raw = raw[len("DATABASE_URL="):].strip().strip('"').strip("'")
    if not raw or set(raw) <= {".", "•", "*"} or "://" not in raw:
        print(f"[TMS-DB] DATABASE_URL inválida (len={len(raw)}, prefix={raw[:12]!r}). Usando respaldo SQLite local.", flush=True)
        return "sqlite:///tms_local.db"
    pg_scheme = detect_pg_driver()
    if raw.startswith("postgres://"):
        raw = f"{pg_scheme}://" + raw[len("postgres://"):]
    elif raw.startswith("postgresql://"):
        raw = f"{pg_scheme}://" + raw[len("postgresql://"):]
    if "@" in raw:
        scheme, rest = raw.split("://", 1)
        creds, host_part = rest.rsplit("@", 1)
        if ":" in creds:
            user, pwd = creds.split(":", 1)
            pwd_safe = urllib.parse.quote(urllib.parse.unquote(pwd), safe="")
            safe_uri = f"{scheme}://{user}:{pwd_safe}@{host_part}"
            print(f"[TMS-DB] Conectando a {scheme}://{user}:***@{host_part}", flush=True)
            return safe_uri
    return raw


app.config["SQLALCHEMY_DATABASE_URI"] = build_db_uri()
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "tms-flota-art25bis-2026")

db = SQLAlchemy(app)

REF_MONDAY = datetime.date(2026, 11, 30)  # Lunes ancla ciclo 11 Tríos


# ==============================================================================
# MODELOS POSTGRESQL / SQLALCHEMY
# ==============================================================================
class Chofer(db.Model):
    __tablename__ = "choferes"
    id = db.Column(db.Integer, primary_key=True)
    codigo = db.Column(db.String(20), unique=True, nullable=False)
    trio = db.Column(db.String(20), nullable=False)  # T01..T11, INACTIVO, VACANTE, RESERVA
    nombre_corto = db.Column(db.String(80), nullable=False)
    nombre_completo = db.Column(db.String(140), nullable=False)
    tracto = db.Column(db.String(20), default="PENDIENTE")
    semirremolque = db.Column(db.String(20), default="PENDIENTE")
    equipo = db.Column(db.String(30), default="CORTINA")
    tara = db.Column(db.Integer, nullable=True)
    telefono = db.Column(db.String(30), default="")
    estado = db.Column(db.String(30), default="Activo")
    observaciones = db.Column(db.Text, default="")

    def to_dict(self):
        return {
            "id": self.id,
            "codigo": self.codigo,
            "trio": self.trio,
            "nombre_corto": self.nombre_corto,
            "nombre_completo": self.nombre_completo,
            "tracto": self.tracto,
            "semirremolque": self.semirremolque,
            "equipo": self.equipo,
            "tara": self.tara,
            "telefono": self.telefono,
            "estado": self.estado,
            "observaciones": self.observaciones,
        }


class ProgramacionDiaria(db.Model):
    __tablename__ = "programacion_diaria"
    id = db.Column(db.Integer, primary_key=True)
    fecha = db.Column(db.Date, nullable=False, index=True)
    chofer_id = db.Column(db.Integer, db.ForeignKey("choferes.id"), nullable=False, index=True)
    estado_turno = db.Column(db.String(20), nullable=False, default="LIBRE")  # CARGA, RETORNO, LIBRE, LICENCIA, VACACIONES
    tipo_retorno = db.Column(db.String(20), nullable=False, default="-")      # R-CARGA, R-VACIO, -
    hora_presentacion = db.Column(db.String(10), default="")
    destino = db.Column(db.String(80), default="")

    __table_args__ = (
        db.UniqueConstraint("fecha", "chofer_id", name="uq_fecha_chofer"),
    )


class BitacoraContingencia(db.Model):
    __tablename__ = "bitacora_contingencia"
    id = db.Column(db.Integer, primary_key=True)
    fecha = db.Column(db.Date, nullable=False, default=datetime.date.today)
    tipo = db.Column(db.String(40), nullable=False)
    chofer_afectado = db.Column(db.String(80), nullable=False)
    unidad = db.Column(db.String(50), default="")
    solucion = db.Column(db.Text, default="")
    estado = db.Column(db.String(30), default="Abierto")
    observaciones = db.Column(db.Text, default="")

    def to_dict(self):
        return {
            "id": self.id,
            "fecha": self.fecha.isoformat(),
            "tipo": self.tipo,
            "chofer_afectado": self.chofer_afectado,
            "unidad": self.unidad,
            "solucion": self.solucion,
            "estado": self.estado,
            "observaciones": self.observaciones,
        }


class ParametrosLegales(db.Model):
    __tablename__ = "parametros_legales"
    id = db.Column(db.Integer, primary_key=True)
    meta_diaria = db.Column(db.Integer, default=15)
    hrs_carga = db.Column(db.Float, default=8.0)
    hrs_ida = db.Column(db.Float, default=4.5)
    hrs_descarga = db.Column(db.Float, default=4.0)
    hrs_vuelta = db.Column(db.Float, default=4.5)
    tope_ordinaria = db.Column(db.Float, default=180.0)
    tope_espera = db.Column(db.Float, default=88.0)
    min_domingos = db.Column(db.Integer, default=2)
    feriado_navidad = db.Column(db.Boolean, default=False)
    google_sheets_csv_url = db.Column(db.Text, default="")

    def to_dict(self):
        return {
            "meta_diaria": self.meta_diaria,
            "hrs_carga": self.hrs_carga,
            "hrs_ida": self.hrs_ida,
            "hrs_descarga": self.hrs_descarga,
            "hrs_vuelta": self.hrs_vuelta,
            "tope_ordinaria": self.tope_ordinaria,
            "tope_espera": self.tope_espera,
            "min_domingos": self.min_domingos,
            "feriado_navidad": self.feriado_navidad,
            "google_sheets_csv_url": self.google_sheets_csv_url or "",
        }


# ==============================================================================
# MOTOR 11 TRÍOS Y CARGA INICIAL (SEED)
# ==============================================================================
SEED_DRIVERS = [
    {
        "trio": "T01",
        "codigo": "CHO-01",
        "nombre_corto": "J. BENAVIDES",
        "nombre_completo": "JOSE BENAVIDES VIELMA",
        "tracto": "PJJV19",
        "semirremolque": "PWYK95",
        "equipo": "CORTINA",
        "tara": 15740,
        "telefono": "966160551",
        "estado": "Activo",
        "observaciones": "Lunes 30/11 00:06 (San Antonio DYC)"
    },
    {
        "trio": "T01",
        "codigo": "CHO-02",
        "nombre_corto": "C. GONZALES",
        "nombre_completo": "CHRISTIAN ALEX GONZALEZ YAÑEZ",
        "tracto": "WBGC99",
        "semirremolque": "PXRZ97",
        "equipo": "CORTINA",
        "tara": 15880,
        "telefono": "967790499",
        "estado": "Activo",
        "observaciones": "Lunes 30/11 01:05 (San Antonio DYC)"
    },
    {
        "trio": "T01",
        "codigo": "CHO-03",
        "nombre_corto": "V. ORELLANA",
        "nombre_completo": "VICTOR MIGUEL ORELLANA ROSALES",
        "tracto": "JWRP14",
        "semirremolque": "HXDJ45",
        "equipo": "RAMPLA",
        "tara": 15650,
        "telefono": "934689810",
        "estado": "Activo",
        "observaciones": "Volvió vacío Sáb 28/11 -> Lunes 30/11 01:10 (San Antonio DYC)"
    },
    {
        "trio": "T02",
        "codigo": "CHO-04",
        "nombre_corto": "R. LUNA",
        "nombre_completo": "JOSE RENE LUNA PARRA",
        "tracto": "LGSY77",
        "semirremolque": "HGJX82",
        "equipo": "RAMPLA",
        "tara": 15120,
        "telefono": "982346564",
        "estado": "Activo",
        "observaciones": "Lunes 30/11 02:00 (San Antonio DYC)"
    },
    {
        "trio": "T02",
        "codigo": "CHO-05",
        "nombre_corto": "C. BRAVO",
        "nombre_completo": "CLAUDIO ENRIQUEZ BRAVO CONCHA",
        "tracto": "KPXJ81",
        "semirremolque": "PWYK96",
        "equipo": "CORTINA",
        "tara": 15290,
        "telefono": "939210374",
        "estado": "Activo",
        "observaciones": "Lunes 30/11 02:10 (San Antonio DYC)"
    },
    {
        "trio": "T02",
        "codigo": "CHO-06",
        "nombre_corto": "D. ROMERO",
        "nombre_completo": "DIEGO ANTONIO ROMERO GONZALEZ",
        "tracto": "PJJT52",
        "semirremolque": "PWYV75",
        "equipo": "CORTINA",
        "tara": 17660,
        "telefono": "959035530",
        "estado": "Activo",
        "observaciones": "Disponible -> Reemplaza a E. Morales (Licencia) | Lunes 30/11 03:05 (San Antonio DYC)"
    },
    {
        "trio": "T03",
        "codigo": "CHO-07",
        "nombre_corto": "R. FAUNDEZ",
        "nombre_completo": "RAUL HERNAN FAUNDEZ BENAVIDES",
        "tracto": "RSLX81",
        "semirremolque": "TWVB74",
        "equipo": "CORTINA",
        "tara": 14650,
        "telefono": "939442105",
        "estado": "Activo",
        "observaciones": "Lunes 30/11 05:00 (San Antonio DYC)"
    },
    {
        "trio": "T03",
        "codigo": "CHO-08",
        "nombre_corto": "M. RETAMAL",
        "nombre_completo": "FROILAN MARCELO RETAMAL",
        "tracto": "SVZH62",
        "semirremolque": "PWVS48",
        "equipo": "CORTINA",
        "tara": 17310,
        "telefono": "994973904",
        "estado": "Activo",
        "observaciones": "Lunes 30/11 05:05 (San Antonio DYC)"
    },
    {
        "trio": "T03",
        "codigo": "CHO-09",
        "nombre_corto": "V. BAHAMONDES",
        "nombre_completo": "VICTOR BAHAMONDES JARA",
        "tracto": "KPXJ80",
        "semirremolque": "HXGC27",
        "equipo": "RAMPLA",
        "tara": 14650,
        "telefono": "987326149",
        "estado": "Activo",
        "observaciones": "Lunes 30/11 05:30 (San Antonio DYC)"
    },
    {
        "trio": "T04",
        "codigo": "CHO-10",
        "nombre_corto": "M. RODRIGUEZ",
        "nombre_completo": "MARIO ANDRES RODRIGUEZ LEFIPAN",
        "tracto": "PENDIENTE",
        "semirremolque": "PENDIENTE",
        "equipo": "CORTINA",
        "tara": 17360,
        "telefono": "997999991",
        "estado": "Activo",
        "observaciones": "Lunes 30/11 06:10 (San Antonio DYC) — Completar patentes"
    },
    {
        "trio": "T04",
        "codigo": "CHO-11",
        "nombre_corto": "M. ARAVENA",
        "nombre_completo": "MARIO ENRIQUE ARAVENA LOPEZ",
        "tracto": "GYYB14",
        "semirremolque": "KDJV15",
        "equipo": "RAMPLA",
        "tara": 16850,
        "telefono": "982341545",
        "estado": "Activo",
        "observaciones": "Lunes 30/11 08:00 (San Antonio DYC)"
    },
    {
        "trio": "T04",
        "codigo": "CHO-12",
        "nombre_corto": "A. JAQUE",
        "nombre_completo": "ANGELO JAQUE BECERRA",
        "tracto": "WBGF70",
        "semirremolque": "PXFJ25",
        "equipo": "CORTINA",
        "tara": None,
        "telefono": "951417468",
        "estado": "Activo",
        "observaciones": "Lunes 30/11 08:05 (San Antonio DYC)"
    },
    {
        "trio": "T05",
        "codigo": "CHO-13",
        "nombre_corto": "P. GAJARDO",
        "nombre_completo": "PEDRO IGNACIO GAJARDO MUÑOZ",
        "tracto": "KSRD39",
        "semirremolque": "PXGV13",
        "equipo": "CORTINA",
        "tara": 16550,
        "telefono": "966160418",
        "estado": "Activo",
        "observaciones": "Lunes 30/11 08:10 (San Antonio DYC) -> Mié libre"
    },
    {
        "trio": "T05",
        "codigo": "CHO-14",
        "nombre_corto": "C. QUIROZ",
        "nombre_completo": "CARLOS ANDRES QUIROZ MORALES",
        "tracto": "HTSR59",
        "semirremolque": "HXDJ43",
        "equipo": "RAMPLA",
        "tara": 15120,
        "telefono": "987324217",
        "estado": "Activo",
        "observaciones": "Lunes 30/11 09:05 (San Antonio DYC) -> Mié libre"
    },
    {
        "trio": "T05",
        "codigo": "CHO-15",
        "nombre_corto": "C. ROTTIER",
        "nombre_completo": "CRISTIAN ROTTIER BARRIOS",
        "tracto": "PCFZ19",
        "semirremolque": "PXCZ90",
        "equipo": "CORTINA",
        "tara": 17640,
        "telefono": "957094319",
        "estado": "Activo",
        "observaciones": "Lunes 30/11 11:05 (Valparaíso) -> Mié libre"
    },
    {
        "trio": "T06",
        "codigo": "CHO-16",
        "nombre_corto": "M. GONZALEZ",
        "nombre_completo": "HECTOR MAURICIO GONZALEZ BURGOS",
        "tracto": "VGDB89",
        "semirremolque": "PWVS47",
        "equipo": "CORTINA",
        "tara": 15630,
        "telefono": "934107680",
        "estado": "Activo",
        "observaciones": "Fuera de base: MEDLOG SAI-VALPO (1) -> Carga Mar 01/12"
    },
    {
        "trio": "T06",
        "codigo": "CHO-17",
        "nombre_corto": "R. GONZALEZ",
        "nombre_completo": "RAMON GONZALEZ LOPEZ",
        "tracto": "HYKZ33",
        "semirremolque": "PWYV74",
        "equipo": "CORTINA",
        "tara": 17700,
        "telefono": "957094323",
        "estado": "Activo",
        "observaciones": "Fuera de base: MEDLOG VALPO - SANTIAGO MTS -> Carga Mar 01/12"
    },
    {
        "trio": "T06",
        "codigo": "CHO-18",
        "nombre_corto": "J. ZAPATA",
        "nombre_completo": "JOSE IGNACIO GONZALEZ ZAPATA",
        "tracto": "JCHP56",
        "semirremolque": "KDJZ25",
        "equipo": "CORTINA",
        "tara": 16500,
        "telefono": "976645164",
        "estado": "Activo",
        "observaciones": "Fuera de base: MEDLOG SAI-VALPO (2) -> Carga Mar 01/12"
    },
    {
        "trio": "T07",
        "codigo": "CHO-19",
        "nombre_corto": "M. CACERES",
        "nombre_completo": "JOSE MIGUEL CACERES SALAS",
        "tracto": "TFYH65",
        "semirremolque": "PXPD33",
        "equipo": "CORTINA",
        "tara": 15650,
        "telefono": "992990037",
        "estado": "Activo",
        "observaciones": "Libre fin de semana -> Carga Mar 01/12"
    },
    {
        "trio": "T07",
        "codigo": "CHO-20",
        "nombre_corto": "L. SAEZ",
        "nombre_completo": "LUIS ALEJANDRO SAEZ CASTRO",
        "tracto": "LDYS60",
        "semirremolque": "PXPD39",
        "equipo": "CORTINA",
        "tara": 17580,
        "telefono": "988198918",
        "estado": "Activo",
        "observaciones": "DISPONIBLE en San Javier (volvió vacío Sáb) -> Lun libre, carga Mar 01/12"
    },
    {
        "trio": "T07",
        "codigo": "CHO-21",
        "nombre_corto": "R. RECABAL",
        "nombre_completo": "RODOLFO RECABAL MOLINA",
        "tracto": "SRPP19",
        "semirremolque": "PXDB43",
        "equipo": "CORTINA",
        "tara": 17610,
        "telefono": "965975955",
        "estado": "Activo",
        "observaciones": "Volvió vacío Sáb 28/11 06:00 -> Lun libre, carga Mar 01/12"
    },
    {
        "trio": "T08",
        "codigo": "CHO-22",
        "nombre_corto": "N. LARA",
        "nombre_completo": "NELSON ALEXIS LARA AGURTO",
        "tracto": "KPHC62",
        "semirremolque": "PXDB23",
        "equipo": "CORTINA",
        "tara": 15930,
        "telefono": "942395055",
        "estado": "Activo",
        "observaciones": "DISPONIBLE en San Javier (volvió vacío Sáb) -> Lun libre, carga Mar 01/12"
    },
    {
        "trio": "T08",
        "codigo": "CHO-23",
        "nombre_corto": "G. NORAMBUENA",
        "nombre_completo": "GONZALO NORAMBUENA GARCIA",
        "tracto": "SYHW99",
        "semirremolque": "PXCZ89",
        "equipo": "CORTINA",
        "tara": 17100,
        "telefono": "994899569",
        "estado": "Activo",
        "observaciones": "DISPONIBLE en San Javier (volvió vacío Sáb) -> Lun libre, carga Mar 01/12"
    },
    {
        "trio": "T08",
        "codigo": "CHO-24",
        "nombre_corto": "L. VERGARA",
        "nombre_completo": "LEONARDO ANDRES VERGARA POBLETE",
        "tracto": "LKBP98",
        "semirremolque": "KDJV14",
        "equipo": "RAMPLA",
        "tara": 16620,
        "telefono": "977595020",
        "estado": "Activo",
        "observaciones": "DISPONIBLE en San Javier (volvió vacío Sáb) -> Lun libre, carga Mar 01/12"
    },
    {
        "trio": "T09",
        "codigo": "CHO-25",
        "nombre_corto": "J. LAGOS",
        "nombre_completo": "JOSE ANIBAL LAGOS FLORES",
        "tracto": "PENDIENTE",
        "semirremolque": "PENDIENTE",
        "equipo": "CORTINA",
        "tara": 18110,
        "telefono": "942975190",
        "estado": "Activo",
        "observaciones": "Volvió vacío Sáb 28/11 06:29 -> Lun libre, carga Mar 01/12 — Completar patentes"
    },
    {
        "trio": "T09",
        "codigo": "CHO-26",
        "nombre_corto": "D. HIGUERAS",
        "nombre_completo": "DIEGO HIGUERAS (CHOFER NUEVO)",
        "tracto": "PENDIENTE",
        "semirremolque": "PENDIENTE",
        "equipo": "PENDIENTE",
        "tara": None,
        "telefono": "",
        "estado": "Activo",
        "observaciones": "Chofer nuevo — DISPONIBLE en San Javier -> Lun libre, carga Mar 01/12 (patente por agregar)"
    },
    {
        "trio": "T09",
        "codigo": "CHO-27",
        "nombre_corto": "D. JELVEZ",
        "nombre_completo": "DANIEL ANTONIO JELVEZ RAMOS",
        "tracto": "HTSR60",
        "semirremolque": "HXDJ42",
        "equipo": "RAMPLA",
        "tara": 17050,
        "telefono": "966770953",
        "estado": "Activo",
        "observaciones": "Volvió vacío Sáb 28/11 09:00 -> Lun libre, carga Mar 01/12"
    },
    {
        "trio": "T10",
        "codigo": "CHO-28",
        "nombre_corto": "A. SALAZAR",
        "nombre_completo": "ALEXIS SALAZAR VALDES",
        "tracto": "KPHC63",
        "semirremolque": "PXDB44",
        "equipo": "CORTINA",
        "tara": 15520,
        "telefono": "998889534",
        "estado": "Activo",
        "observaciones": "Volvió vacío Sáb 28/11 09:29 -> Lun libre, carga Mar 01/12"
    },
    {
        "trio": "T10",
        "codigo": "CHO-29",
        "nombre_corto": "J. CARDENAS",
        "nombre_completo": "JOSE ALEXIS CARDENAS VALDES",
        "tracto": "LDYS59",
        "semirremolque": "TWVB16",
        "equipo": "CORTINA",
        "tara": 14870,
        "telefono": "987699791",
        "estado": "Activo",
        "observaciones": "Descarga Dom 29/11 AM y vuelve vacío -> Lun libre, carga Mar 01/12"
    },
    {
        "trio": "T10",
        "codigo": "CHO-30",
        "nombre_corto": "M. PAZ",
        "nombre_completo": "MAURICIO IGNACIO PAZ OSES",
        "tracto": "KSRD40",
        "semirremolque": "PXFJ26",
        "equipo": "CORTINA",
        "tara": 17720,
        "telefono": "964158219",
        "estado": "Activo",
        "observaciones": "Descarga Dom 29/11 AM y vuelve vacío -> Lun libre, carga Mar 01/12"
    },
    {
        "trio": "T11",
        "codigo": "CHO-31",
        "nombre_corto": "A. VALDES",
        "nombre_completo": "ABEL VALDES VILLALOBOS",
        "tracto": "LCSR26",
        "semirremolque": "TWVB71",
        "equipo": "CORTINA",
        "tara": 14610,
        "telefono": "934283069",
        "estado": "Activo",
        "observaciones": "Descarga Dom 29/11 y vuelve vacío -> Lun/Mar libre, carga Mié 02/12"
    },
    {
        "trio": "T11",
        "codigo": "CHO-32",
        "nombre_corto": "L. CARTER",
        "nombre_completo": "LUIS ALEJANDRO CARTER GONZALEZ",
        "tracto": "JCHP57",
        "semirremolque": "JWPG33",
        "equipo": "RAMPLA",
        "tara": 18090,
        "telefono": "994999455",
        "estado": "Activo",
        "observaciones": "Descarga Dom 29/11 y vuelve vacío -> Lun/Mar libre, carga Mié 02/12"
    },
    {
        "trio": "T11",
        "codigo": "CHO-33",
        "nombre_corto": "R. YAÑEZ",
        "nombre_completo": "RODRIGO ALEJANDRO YAÑEZ MUÑOZ",
        "tracto": "LCRS27",
        "semirremolque": "HXGC26",
        "equipo": "RAMPLA",
        "tara": 16360,
        "telefono": "942892925",
        "estado": "Activo",
        "observaciones": "Descarga Dom 29/11 y vuelve vacío -> Lun/Mar libre, carga Mié 02/12"
    },
    {
        "trio": "INACTIVO",
        "codigo": "BAJA-01",
        "nombre_corto": "V. CID",
        "nombre_completo": "VICTOR HUGO CID JARA",
        "tracto": "HTSR61",
        "semirremolque": "HGKX81",
        "equipo": "RAMPLA",
        "tara": 18210,
        "telefono": "958563731",
        "estado": "Licencia Indef.",
        "observaciones": "Licencia médica indefinida — unidad liberada como reserva"
    },
    {
        "trio": "INACTIVO",
        "codigo": "BAJA-02",
        "nombre_corto": "L. BECERRA",
        "nombre_completo": "LEANDRO VLADIMIR BECERRA BASTIAS",
        "tracto": "PCFZ20",
        "semirremolque": "KDJH44",
        "equipo": "RAMPLA",
        "tara": 18200,
        "telefono": "957822486",
        "estado": "Licencia Indef.",
        "observaciones": "Licencia médica indefinida — unidad liberada como reserva"
    },
    {
        "trio": "VACANTE",
        "codigo": "BAJA-03",
        "nombre_corto": "VACANTE (Despedido)",
        "nombre_completo": "VACANTE POR CONTRATAR",
        "tracto": "SIN ASIGNAR",
        "semirremolque": "SIN ASIGNAR",
        "equipo": "-",
        "tara": None,
        "telefono": "",
        "estado": "Despedido",
        "observaciones": "Cupo vacante por despido — prioridad contratar reemplazo"
    },
    {
        "trio": "INACTIVO",
        "codigo": "BAJA-04",
        "nombre_corto": "E. MORALES",
        "nombre_completo": "EDGAR MORALES HERRERA",
        "tracto": "PENDIENTE",
        "semirremolque": "PENDIENTE",
        "equipo": "CORTINA",
        "tara": 15650,
        "telefono": "957094321",
        "estado": "Licencia",
        "observaciones": "Con licencia médica — reemplazado en T02 por D. Romero (PJJT52/PWYV75)"
    },
    {
        "trio": "RESERVA",
        "codigo": "RES-01",
        "nombre_corto": "Sin asignar (ex I. González)",
        "nombre_completo": "IVAN GONZALEZ ORDENES",
        "tracto": "WBGF80",
        "semirremolque": "PXRZ93",
        "equipo": "CORTINA",
        "tara": 18200,
        "telefono": "984463329",
        "estado": "Disponible",
        "observaciones": "Figura en Excel CMPC bajo IVAN GONZALEZ ORDENES"
    },
    {
        "trio": "RESERVA",
        "codigo": "RES-02",
        "nombre_corto": "Sin asignar (ex J. Sepúlveda)",
        "nombre_completo": "JUAN IGNACIO SEPULVEDA ARELLANO",
        "tracto": "JWRP15",
        "semirremolque": "HXDJ41",
        "equipo": "RAMPLA",
        "tara": 15800,
        "telefono": "982890635",
        "estado": "Disponible",
        "observaciones": "Figura en Excel CMPC bajo JUAN IGNACIO SEPULVEDA ARELLANO"
    }
]


def get_loading_trios_11(d: datetime.date) -> set:
    if d.weekday() == 6:  # Domingo: solo descargas
        return set()
    delta = (d - REF_MONDAY).days
    idx = (delta // 7) * 6 + (delta % 7)
    start_t = (idx * 5) % 11
    return {((start_t + k) % 11) + 1 for k in range(5)}


def get_default_status(trio_code: str, d: datetime.date, feriado_navidad: bool = False) -> str:
    if not trio_code.startswith("T"):
        return "LIBRE"
    trio_num = int(trio_code[1:])
    if feriado_navidad and d == datetime.date(2026, 12, 25):
        return "LIBRE"
    if trio_num in get_loading_trios_11(d):
        return "CARGA"
    yesterday = d - datetime.timedelta(days=1)
    if not (feriado_navidad and yesterday == datetime.date(2026, 12, 25)):
        if trio_num in get_loading_trios_11(yesterday):
            return "RETORNO"
    return "LIBRE"


def ensure_month_schedule(year: int, month: int):
    """Genera y persiste automáticamente el mes solicitado de forma segura ante concurrencia."""
    num_days = calendar.monthrange(year, month)[1]
    start_d = datetime.date(year, month, 1)
    end_d = datetime.date(year, month, num_days)

    existing = ProgramacionDiaria.query.filter(
        ProgramacionDiaria.fecha >= start_d,
        ProgramacionDiaria.fecha <= end_d
    ).count()

    if existing > 0:
        return

    active_drivers = Chofer.query.filter(Chofer.trio.like("T%")).order_by(Chofer.id).all()
    if not active_drivers:
        return

    params = ParametrosLegales.query.first()
    navidad = params.feriado_navidad if params else False

    loaded_counts = {drv.id: 0 for drv in active_drivers}
    ret_day_cnt = 0
    dicts_to_add = []

    for day in range(1, num_days + 1):
        d = datetime.date(year, month, day)
        day_statuses = {drv.id: get_default_status(drv.trio, d, navidad) for drv in active_drivers}
        returning = [drv for drv in active_drivers if day_statuses[drv.id] == "RETORNO"]

        chosen_loaded = set()
        if returning:
            target = 8 if (ret_day_cnt % 2 == 0) else 7
            ret_day_cnt += 1
            returning.sort(key=lambda x: (loaded_counts[x.id], x.id))
            chosen_loaded = {x.id for x in returning[:target]}
            for x in returning[:target]:
                loaded_counts[x.id] += 1

        for drv in active_drivers:
            st = day_statuses[drv.id]
            if st == "RETORNO":
                tr = "R-CARGA" if drv.id in chosen_loaded else "R-VACIO"
            else:
                tr = "-"
            dicts_to_add.append({
                "fecha": d,
                "chofer_id": drv.id,
                "estado_turno": st,
                "tipo_retorno": tr,
                "hora_presentacion": "",
                "destino": "",
            })

    if not dicts_to_add:
        return

    try:
        if db.engine.dialect.name == "postgresql":
            stmt = pg_insert(ProgramacionDiaria.__table__).values(dicts_to_add)
            stmt = stmt.on_conflict_do_nothing(index_elements=["fecha", "chofer_id"])
            db.session.execute(stmt)
        else:
            db.session.bulk_insert_mappings(ProgramacionDiaria, dicts_to_add)
        db.session.commit()
    except IntegrityError:
        db.session.rollback()


def seed_database():
    try:
        if ParametrosLegales.query.count() == 0:
            db.session.add(ParametrosLegales())
            db.session.commit()
    except IntegrityError:
        db.session.rollback()

    try:
        if Chofer.query.count() == 0:
            if db.engine.dialect.name == "postgresql":
                stmt = pg_insert(Chofer.__table__).values(SEED_DRIVERS)
                stmt = stmt.on_conflict_do_nothing(index_elements=["codigo"])
                db.session.execute(stmt)
            else:
                for item in SEED_DRIVERS:
                    db.session.add(Chofer(**item))
            db.session.commit()
    except IntegrityError:
        db.session.rollback()

    try:
        if BitacoraContingencia.query.count() == 0:
            initial_logs = [
                BitacoraContingencia(
                    fecha=datetime.date(2026, 11, 29),
                    tipo="Licencia Médica",
                    chofer_afectado="V. CID",
                    unidad="HTSR61 / HGKX81",
                    solucion="Reestructuración a 11 Tríos (33 activos); Rampla pasa a reserva",
                    estado="Abierto",
                    observaciones="Licencia médica indefinida",
                ),
                BitacoraContingencia(
                    fecha=datetime.date(2026, 11, 29),
                    tipo="Licencia Médica",
                    chofer_afectado="L. BECERRA",
                    unidad="PCFZ20 / KDJH44",
                    solucion="Reestructuración a 11 Tríos (33 activos); Rampla pasa a reserva",
                    estado="Abierto",
                    observaciones="Licencia médica indefinida",
                ),
                BitacoraContingencia(
                    fecha=datetime.date(2026, 11, 29),
                    tipo="Licencia Médica",
                    chofer_afectado="E. MORALES",
                    unidad="Pendiente",
                    solucion="Reemplazado en T02 por D. ROMERO (PJJT52 / PWYV75)",
                    estado="En Gestión",
                    observaciones="Mantiene cobertura 15/día con 33 activos",
                ),
                BitacoraContingencia(
                    fecha=datetime.date(2026, 11, 29),
                    tipo="Vacante",
                    chofer_afectado="VACANTE (Despedido)",
                    unidad="Por confirmar",
                    solucion="Iniciar reclutamiento para recuperar colchón de dotación",
                    estado="En Gestión",
                    observaciones="Prioridad contratar reemplazo para volver a 12 Tríos",
                ),
            ]
            db.session.bulk_save_objects(initial_logs)
            db.session.commit()
    except IntegrityError:
        db.session.rollback()

    ensure_month_schedule(2026, 12)


with app.app_context():
    try:
        db.create_all()
    except IntegrityError:
        db.session.rollback()
    seed_database()


# ==============================================================================
# RUTAS WEB & API REST
# ==============================================================================
@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/health")
def health():
    return jsonify({
        "status": "ok",
        "database": "postgresql" if "postgresql" in app.config["SQLALCHEMY_DATABASE_URI"] else "sqlite",
        "choferes_registrados": Chofer.query.count(),
    })


@app.route("/api/state")
def get_state():
    year = request.args.get("year", 2026, type=int)
    month = request.args.get("month", 12, type=int)
    ensure_month_schedule(year, month)

    num_days = calendar.monthrange(year, month)[1]
    start_d = datetime.date(year, month, 1)
    end_d = datetime.date(year, month, num_days)

    params = ParametrosLegales.query.first()
    p_dict = params.to_dict()

    all_drivers = Chofer.query.order_by(Chofer.id).all()
    active_drivers = [c for c in all_drivers if c.trio.startswith("T")]
    other_drivers = [c for c in all_drivers if not c.trio.startswith("T")]

    sched_rows = ProgramacionDiaria.query.filter(
        ProgramacionDiaria.fecha >= start_d,
        ProgramacionDiaria.fecha <= end_d
    ).all()

    sched_map = {}
    for row in sched_rows:
        d_str = row.fecha.isoformat()
        sched_map.setdefault(str(row.chofer_id), {})[d_str] = {
            "estado_turno": row.estado_turno,
            "tipo_retorno": row.tipo_retorno,
        }

    days_list = []
    dow_es = ["Lun", "Mar", "Mié", "Jue", "Vie", "Sáb", "Dom"]
    for day in range(1, num_days + 1):
        d = datetime.date(year, month, day)
        days_list.append({
            "date": d.isoformat(),
            "day": day,
            "dow": dow_es[d.weekday()],
            "is_sunday": d.weekday() == 6,
        })

    # Cálculo Art. 25 bis + Alertas en tiempo real
    art25_list = []
    alerts = []
    daily_counts = {d["date"]: {"CARGA": 0, "RETORNO": 0, "LIBRE": 0, "R-CARGA": 0, "R-VACIO": 0} for d in days_list}

    for drv in active_drivers:
        drv_sched = sched_map.get(str(drv.id), {})
        viajes = 0
        retornos = 0
        libres = 0
        dom_libres = 0
        ret_carga = 0
        ret_vacio = 0
        prev_st = None
        colision = False

        for d_info in days_list:
            dt = d_info["date"]
            cell = drv_sched.get(dt, {"estado_turno": "LIBRE", "tipo_retorno": "-"})
            st = cell["estado_turno"]
            tr = cell["tipo_retorno"]

            if st == "CARGA":
                viajes += 1
                daily_counts[dt]["CARGA"] += 1
                if prev_st == "CARGA":
                    colision = True
            elif st == "RETORNO":
                retornos += 1
                daily_counts[dt]["RETORNO"] += 1
            elif st == "LIBRE":
                libres += 1
                daily_counts[dt]["LIBRE"] += 1
                if d_info["is_sunday"]:
                    dom_libres += 1

            if tr == "R-CARGA":
                ret_carga += 1
                daily_counts[dt]["R-CARGA"] += 1
            elif tr == "R-VACIO":
                ret_vacio += 1
                daily_counts[dt]["R-VACIO"] += 1

            prev_st = st

        hrs_cond = viajes * (p_dict["hrs_ida"] + p_dict["hrs_vuelta"])
        hrs_cd_brutas = viajes * (p_dict["hrs_carga"] + p_dict["hrs_descarga"])
        hrs_espera = min(hrs_cd_brutas, p_dict["tope_espera"])
        hrs_aux = max(0.0, hrs_cd_brutas - hrs_espera)
        hrs_ord = hrs_cond + hrs_aux
        margen = p_dict["tope_ordinaria"] - hrs_ord
        cumple = (hrs_ord <= p_dict["tope_ordinaria"]) and (dom_libres >= p_dict["min_domingos"])

        art25_list.append({
            "chofer_id": drv.id,
            "trio": drv.trio,
            "nombre_corto": drv.nombre_corto,
            "tracto": drv.tracto,
            "semirremolque": drv.semirremolque,
            "viajes": viajes,
            "retornos": retornos,
            "libres": libres,
            "dom_libres": dom_libres,
            "ret_carga": ret_carga,
            "ret_vacio": ret_vacio,
            "hrs_cond": round(hrs_cond, 1),
            "hrs_espera": round(hrs_espera, 1),
            "hrs_aux": round(hrs_aux, 1),
            "hrs_ord": round(hrs_ord, 1),
            "margen": round(margen, 1),
            "cumple": cumple,
            "colision": colision,
        })

        if not cumple:
            alerts.append({
                "level": "danger",
                "title": f"Art. 25 bis: {drv.nombre_corto} ({drv.trio})",
                "detail": f"Jornada Ord. {hrs_ord:.1f}h (tope {p_dict['tope_ordinaria']}h) | Dom. libres: {dom_libres}.",
            })
        if colision:
            alerts.append({
                "level": "danger",
                "title": f"Colisión <48h: {drv.nombre_corto} ({drv.trio})",
                "detail": "Tiene dos turnos de CARGA consecutivos sin ciclo de retorno/descanso.",
            })
        if drv.tracto == "PENDIENTE":
            alerts.append({
                "level": "warning",
                "title": f"Patente pendiente: {drv.nombre_corto} ({drv.trio})",
                "detail": "Completar patente de tracto y semirremolque en pestaña Flota & Patentes.",
            })

    # Alertas déficit diario (< meta_diaria en días hábiles)
    for d_info in days_list:
        dt = d_info["date"]
        if not d_info["is_sunday"]:
            if p_dict["feriado_navidad"] and dt == "2026-12-25":
                continue
            cnt = daily_counts[dt]["CARGA"]
            if cnt < p_dict["meta_diaria"]:
                alerts.append({
                    "level": "danger",
                    "title": f"Déficit de flota el {d_info['dow']} {dt}",
                    "detail": f"Solo {cnt} camiones programados a cargar (meta: {p_dict['meta_diaria']}).",
                })

    logs = [x.to_dict() for x in BitacoraContingencia.query.order_by(BitacoraContingencia.id.desc()).all()]

    return jsonify({
        "year": year,
        "month": month,
        "days": days_list,
        "params": p_dict,
        "active_drivers": [c.to_dict() for c in active_drivers],
        "other_drivers": [c.to_dict() for c in other_drivers],
        "schedule": sched_map,
        "daily_counts": daily_counts,
        "art25": art25_list,
        "alerts": alerts,
        "contingencies": logs,
    })


@app.route("/api/schedule/update", methods=["POST"])
def update_schedule():
    data = request.get_json(force=True)
    chofer_id = int(data["chofer_id"])
    fecha = datetime.date.fromisoformat(data["fecha"])
    row = ProgramacionDiaria.query.filter_by(chofer_id=chofer_id, fecha=fecha).first()
    if not row:
        row = ProgramacionDiaria(chofer_id=chofer_id, fecha=fecha)
        db.session.add(row)

    if "estado_turno" in data:
        row.estado_turno = data["estado_turno"]
        if row.estado_turno != "RETORNO":
            row.tipo_retorno = "-"
        elif row.tipo_retorno == "-":
            row.tipo_retorno = "R-VACIO"
    if "tipo_retorno" in data:
        row.tipo_retorno = data["tipo_retorno"]

    db.session.commit()
    return jsonify({"ok": True})


@app.route("/api/driver/update", methods=["POST"])
def update_driver():
    data = request.get_json(force=True)
    drv = Chofer.query.get_or_404(int(data["id"]))
    for field in ["trio", "nombre_corto", "nombre_completo", "tracto", "semirremolque", "equipo", "telefono", "estado", "observaciones"]:
        if field in data:
            setattr(drv, field, str(data[field]).strip())
    if "tara" in data and data["tara"] not in (None, ""):
        drv.tara = int(data["tara"])
    db.session.commit()
    return jsonify({"ok": True, "driver": drv.to_dict()})


@app.route("/api/params/update", methods=["POST"])
def update_params():
    data = request.get_json(force=True)
    params = ParametrosLegales.query.first()
    prev_navidad = params.feriado_navidad

    for field in ["meta_diaria", "hrs_carga", "hrs_ida", "hrs_descarga", "hrs_vuelta", "tope_ordinaria", "tope_espera", "min_domingos", "feriado_navidad", "google_sheets_csv_url"]:
        if field in data:
            setattr(params, field, data[field])

    db.session.commit()

    # Si cambió el switch de Navidad (25/12/2026), actualizar el 25/12 y 26/12 en BD
    if "feriado_navidad" in data and data["feriado_navidad"] != prev_navidad:
        d25 = datetime.date(2026, 12, 25)
        d26 = datetime.date(2026, 12, 26)
        active_drivers = Chofer.query.filter(Chofer.trio.like("T%")).all()
        for drv in active_drivers:
            for d in (d25, d26):
                row = ProgramacionDiaria.query.filter_by(chofer_id=drv.id, fecha=d).first()
                if row:
                    new_st = get_default_status(drv.trio, d, params.feriado_navidad)
                    row.estado_turno = new_st
                    row.tipo_retorno = "R-VACIO" if new_st == "RETORNO" else "-"
        db.session.commit()

    return jsonify({"ok": True, "params": params.to_dict()})


@app.route("/api/contingency/add", methods=["POST"])
def add_contingency():
    data = request.get_json(force=True)
    item = BitacoraContingencia(
        fecha=datetime.date.fromisoformat(data.get("fecha", datetime.date.today().isoformat())),
        tipo=data.get("tipo", "Licencia Médica"),
        chofer_afectado=data.get("chofer_afectado", ""),
        unidad=data.get("unidad", ""),
        solucion=data.get("solucion", ""),
        estado=data.get("estado", "Abierto"),
        observaciones=data.get("observaciones", ""),
    )
    db.session.add(item)
    db.session.commit()
    return jsonify({"ok": True, "item": item.to_dict()})


@app.route("/api/sync/google-sheets", methods=["POST"])
def sync_google_sheets():
    """Sincroniza patentes/estados desde una planilla de Google Sheets publicada como CSV."""
    data = request.get_json(force=True)
    url = data.get("url", "").strip()
    if not url:
        return jsonify({"ok": False, "error": "URL de Google Sheets CSV vacía."}), 400

    params = ParametrosLegales.query.first()
    params.google_sheets_csv_url = url
    db.session.commit()

    try:
        resp = requests.get(url, timeout=15)
        resp.raise_for_status()
        reader = csv.DictReader(io.StringIO(resp.text))
        updated = 0
        for row in reader:
            norm = {k.strip().upper(): (v.strip() if v else "") for k, v in row.items() if k}
            codigo = norm.get("ID") or norm.get("CODIGO")
            nombre = norm.get("CHOFER") or norm.get("NOMBRE_CORTO")
            drv = None
            if codigo:
                drv = Chofer.query.filter_by(codigo=codigo).first()
            if not drv and nombre:
                drv = Chofer.query.filter(Chofer.nombre_corto.ilike(nombre)).first()
            if drv:
                if norm.get("TRACTO"):
                    drv.tracto = norm["TRACTO"].upper()
                if norm.get("SEMIRREMOLQUE") or norm.get("REMOLQUE"):
                    drv.semirremolque = (norm.get("SEMIRREMOLQUE") or norm.get("REMOLQUE")).upper()
                if norm.get("ESTADO"):
                    drv.estado = norm["ESTADO"]
                updated += 1
        db.session.commit()
        return jsonify({"ok": True, "updated": updated})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/export/csv")
def export_csv():
    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(["TRIO", "CODIGO", "CHOFER", "NOMBRE_COMPLETO", "TRACTO", "SEMIRREMOLQUE", "EQUIPO", "TARA", "TELEFONO", "ESTADO", "OBSERVACIONES"])
    for c in Chofer.query.order_by(Chofer.id).all():
        writer.writerow([c.trio, c.codigo, c.nombre_corto, c.nombre_completo, c.tracto, c.semirremolque, c.equipo, c.tara or "", c.telefono, c.estado, c.observaciones])
    return Response(
        output.getvalue(),
        mimetype="text/csv",
        headers={"Content-Disposition": "attachment; filename=dotacion_flota_tms.csv"}
    )


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
