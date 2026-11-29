import os
import calendar
from datetime import date, datetime
from flask import Flask, request, jsonify, render_template_string
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import text

app = Flask(__name__)

# Configuración PostgreSQL (compatible con psycopg2 y psycopg3)
db_url = os.environ.get("DATABASE_URL", "sqlite:///tms_flota.db")
if db_url.startswith("postgres://"):
    db_url = db_url.replace("postgres://", "postgresql://", 1)

app.config["SQLALCHEMY_DATABASE_URI"] = db_url
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
app.config["JSON_AS_ASCII"] = False

db = SQLAlchemy(app)

# ==============================================================================
# PARÁMETROS LEGALES Y OPERACIONALES (FASE 1)
# ==============================================================================
MAX_CONDUCCION_DIA = 10.0       # Máximo 10,0 h conducción diaria
MAX_CONDUCCION_MES = 180.0      # Máximo 180,0 h conducción mensual (Art. 25 bis)
MAX_ESPERA_MES = 88.0           # Máximo 88,0 h espera mensual (separada de las 180 h)
TRAMO_CONTINUO_MAX = 5.0        # Máximo 5,0 h continuas sin descanso
DESCANSO_CADA_5H = 2.0          # Descanso mínimo de 2,0 h cada 5,0 h conducidas
DESCANSO_POR_HORA = 0.4         # 24 minutos por cada hora conducida (24/60 = 0.4)
MIN_DOMINGOS_LIBRES = 2         # Mínimo 2 domingos libres al mes

VALOR_VIATICO_DIA = 11000       # $11.000 CLP/día (se descuenta por día de ausencia)
VALOR_FERIADO_DIA = 40000       # $40.000 CLP/día por operar en el camión en feriado

ESTADOS_AUSENCIA = ["Permiso", "Licencia Médica", "Vacaciones", "Taller", "Otro"]
ESTADOS_EN_CAMION = {"RUTA", "CARGA", "TRANSITO", "DESCARGA", "RETORNO", "TURNO"}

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
# MODELOS POSTGRESQL / SQLALCHEMY
# ==============================================================================
class Chofer(db.Model):
    __tablename__ = "choferes"
    id = db.Column(db.Integer, primary_key=True)
    trio = db.Column(db.String(16), nullable=False, default="T01")
    nombre = db.Column(db.String(120), nullable=False, unique=True)
    rut = db.Column(db.String(24), default="")
    tracto = db.Column(db.String(24), default="PENDIENTE")
    remolque = db.Column(db.String(24), default="PENDIENTE")
    tipo_equipo = db.Column(db.String(24), default="CORTINA")
    activo = db.Column(db.Boolean, default=True)


class TurnoDiario(db.Model):
    __tablename__ = "turnos_diarios"
    id = db.Column(db.Integer, primary_key=True)
    chofer_id = db.Column(db.Integer, db.ForeignKey("choferes.id"), nullable=False)
    fecha = db.Column(db.String(10), nullable=False)  # YYYY-MM-DD
    estado = db.Column(db.String(32), nullable=False, default="LIBRE")
    ot = db.Column(db.String(40), default="")
    destino = db.Column(db.String(80), default="")
    retorno = db.Column(db.String(80), default="")
    horas_conduccion = db.Column(db.Float, default=0.0)
    horas_espera = db.Column(db.Float, default=0.0)
    horas_descanso = db.Column(db.Float, default=0.0)
    max_tramo_continuo = db.Column(db.Float, default=0.0)
    observacion = db.Column(db.String(255), default="")

    __table_args__ = (
        db.UniqueConstraint("chofer_id", "fecha", name="uq_chofer_fecha"),
    )


class FeriadoManual(db.Model):
    __tablename__ = "feriados_manuales"
    id = db.Column(db.Integer, primary_key=True)
    fecha = db.Column(db.String(10), nullable=False, unique=True)
    descripcion = db.Column(db.String(120), default="Feriado Operacional")
    activo = db.Column(db.Boolean, default=True)


class Contingencia(db.Model):
    __tablename__ = "contingencias"
    id = db.Column(db.Integer, primary_key=True)
    fecha = db.Column(db.String(10), nullable=False)
    chofer_titular = db.Column(db.String(120), nullable=False)
    chofer_reemplazo = db.Column(db.String(120), nullable=False)
    motivo = db.Column(db.String(80), default="Permiso")
    detalle = db.Column(db.String(255), default="")
    creado_en = db.Column(db.DateTime, default=datetime.utcnow)


# ==============================================================================
# MIGRACIÓN SEGURA Y SEMILLA INICIAL (39 CHOFERES, SIN DUPLICADOS)
# ==============================================================================
SEED_CHOFERES = [
    ("T01", "J. BENAVIDES", "15.755.602-9", "PJJV19", "PWYK95", "CORTINA", True),
    ("T01", "C. BRAVO", "14.494.536-0", "KPXJ81", "PWYK96", "CORTINA", True),
    ("T01", "A. VALDES", "15.149.876-0", "LCSR26", "TWVB71", "CORTINA", True),
    ("T02", "J. LAGOS", "11.374.301-8", "JWRP13", "PXGV10", "CORTINA", True),
    ("T02", "E. MORALES", "17.147.466-3", "SRPP18", "PXDB71", "CORTINA", True),
    ("T02", "D. ROMERO", "19.010.011-1", "PJJT52", "PWYV75", "CORTINA", True),
    ("T03", "V. BAHAMONDES", "13.205.715-K", "KPXJ80", "HXGC27", "RAMPLA", True),
    ("T03", "R. LUNA", "07.916.230-2", "LGYS77", "HGKX82", "RAMPLA", True),
    ("T03", "V. ORELLANA", "16.294.066-K", "JWRP14", "HXDJ45", "RAMPLA", True),
    ("T04", "M. RODRIGUEZ", "17.653.833-3", "PENDIENTE", "PENDIENTE", "CORTINA", True),
    ("T04", "M. ARAVENA", "10.542.435-3", "GYYB14", "KDJV15", "RAMPLA", True),
    ("T04", "A. JAQUE", "19.575.427-6", "WBGF70", "PXFJ25", "CORTINA", True),
    ("T05", "P. GAJARDO", "18.343.248-6", "KSRD39", "PXGV13", "CORTINA", True),
    ("T05", "C. QUIROZ", "18.576.334-K", "HTSR59", "HXDJ43", "RAMPLA", True),
    ("T05", "C. ROTTIER", "14.499.277-6", "PCFZ19", "PXCZ90", "CORTINA", True),
    ("T06", "M. GONZALEZ", "08.805.041-K", "VGDB89", "PWVS47", "CORTINA", True),
    ("T06", "R. GONZALEZ", "13.575.947-3", "HYKZ33", "PWYV74", "CORTINA", True),
    ("T06", "J. ZAPATA", "19.009.982-2", "JCHP56", "KDJZ25", "CORTINA", True),
    ("T07", "M. CACERES", "14.054.366-7", "TFYH65", "PXPD33", "CORTINA", True),
    ("T07", "L. SAEZ", "15.149.904-K", "LDYS60", "PXPD39", "CORTINA", True),
    ("T07", "R. RECABAL", "16.541.712-7", "SRPP19", "PXDB43", "CORTINA", True),
    ("T08", "N. LARA", "16.793.122-7", "KPHC62", "PXDB23", "CORTINA", True),
    ("T08", "G. NORAMBUENA", "17.498.304-6", "SYHW99", "PXCZ89", "CORTINA", True),
    ("T08", "L. VERGARA", "08.791.636-7", "LKBP98", "KDJV14", "RAMPLA", True),
    ("T09", "I. SEPULVEDA", "18.360.423-6", "