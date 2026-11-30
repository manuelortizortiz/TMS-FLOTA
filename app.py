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
    ("T09", "I. SEPULVEDA", "18.360.423-6", "JWRP15", "HXDJ41", "RAMPLA", True),
    ("T09", "D. JELVEZ", "17.901.365-7", "HTSR60", "HXDJ42", "RAMPLA", True),
    ("T09", "R. FAUNDEZ", "17.146.676-8", "RSLX81", "TWVB74", "CORTINA", True),
    ("T10", "V. CID", "18.895.006-K", "HTSR61", "HGKX81", "RAMPLA", True),
    ("T10", "L. BECERRA", "18.746.574-5", "PCFZ20", "KDJH44", "RAMPLA", True),
    ("T10", "J. CARDENAS", "17.003.572-0", "LDYS59", "TWVB16", "RAMPLA", True),
    ("T11", "A. SALAZAR", "15.150.888-K", "KPHC63", "PXDB44", "CORTINA", True),
    ("T11", "M. PAZ", "17.146.744-6", "KSRD40", "PXFJ26", "CORTINA", True),
    ("T11", "M. RETAMAL", "14.479.854-6", "SVZH62", "PWVS48", "CORTINA", True),
    # 6 Volantes / Reserva (39 registros totales)
    ("VOL", "J. LARA", "09.825.912-0", "LKBP95", "KDJH43", "RAMPLA", False),
    ("VOL", "L. CARTER", "07.853.979-8", "JCHP57", "JWPG33", "RAMPLA", False),
    ("VOL", "R. YAÑEZ", "15.151.176-7", "LCSR27", "HXGC26", "RAMPLA", False),
    ("VOL", "C. GONZALEZ", "09.161.708-0", "WBGC99", "PXRZ97", "CORTINA", False),
    ("VOL", "I. GONZALEZ", "15.561.018-2", "WBGF80", "PXRZ93", "CORTINA", False),
    ("VOL", "D. HIGUERAS", "21.248.805-4", "PENDIENTE", "PENDIENTE", "CORTINA", False),
]


def init_db():
    db.create_all()
    alter_stmts = [
        "ALTER TABLE turnos_diarios ADD COLUMN IF NOT EXISTS horas_conduccion FLOAT DEFAULT 0.0",
        "ALTER TABLE turnos_diarios ADD COLUMN IF NOT EXISTS horas_espera FLOAT DEFAULT 0.0",
        "ALTER TABLE turnos_diarios ADD COLUMN IF NOT EXISTS horas_descanso FLOAT DEFAULT 0.0",
        "ALTER TABLE turnos_diarios ADD COLUMN IF NOT EXISTS max_tramo_continuo FLOAT DEFAULT 0.0",
        "ALTER TABLE turnos_diarios ADD COLUMN IF NOT EXISTS ot VARCHAR(40) DEFAULT ''",
        "ALTER TABLE turnos_diarios ADD COLUMN IF NOT EXISTS destino VARCHAR(80) DEFAULT ''",
        "ALTER TABLE turnos_diarios ADD COLUMN IF NOT EXISTS retorno VARCHAR(80) DEFAULT ''",
        "ALTER TABLE turnos_diarios ADD COLUMN IF NOT EXISTS observacion VARCHAR(255) DEFAULT ''",
    ]
    for stmt in alter_stmts:
        try:
            db.session.execute(text(stmt))
            db.session.commit()
        except Exception:
            db.session.rollback()

    if Chofer.query.count() == 0:
        for trio, nombre, rut, tracto, remolque, tipo, activo in SEED_CHOFERES:
            db.session.add(Chofer(
                trio=trio,
                nombre=nombre,
                rut=rut,
                tracto=tracto,
                remolque=remolque,
                tipo_equipo=tipo,
                activo=activo,
            ))
        db.session.commit()
        generar_malla_base(2026, 12)


def generar_malla_base(year: int, month: int):
    """Genera programación base de 11 tríos (15 camiones/día Lun-Sáb) si el mes está vacío."""
    prefijo = f"{year}-{month:02d}-"
    if TurnoDiario.query.filter(TurnoDiario.fecha.like(f"{prefijo}%")).count() > 0:
        return

    choferes = Chofer.query.filter_by(activo=True).order_by(Chofer.trio, Chofer.id).all()
    num_dias = calendar.monthrange(year, month)[1]

    for idx, ch in enumerate(choferes):
        trio_num = int(ch.trio.replace("T", "")) if ch.trio.startswith("T") else 1
        pos_en_trio = idx % 3
        for d in range(1, num_dias + 1):
            dt = date(year, month, d)
            fecha_str = dt.isoformat()
            if dt.weekday() == 6:
                semana = (d - 1) // 7
                trabaja = (semana % 3 == pos_en_trio) and (trio_num <= 5)
            else:
                trabaja = ((d + trio_num + pos_en_trio) % 3 != 0)

            if trabaja:
                db.session.add(TurnoDiario(
                    chofer_id=ch.id,
                    fecha=fecha_str,
                    estado="RUTA",
                    destino="SAN ANTONIO DYC",
                    horas_conduccion=9.5,
                    horas_espera=4.0,
                    horas_descanso=4.0,
                    max_tramo_continuo=4.8,
                ))
            else:
                db.session.add(TurnoDiario(
                    chofer_id=ch.id,
                    fecha=fecha_str,
                    estado="LIBRE",
                    horas_conduccion=0.0,
                    horas_espera=0.0,
                    horas_descanso=0.0,
                    max_tramo_continuo=0.0,
                ))
    db.session.commit()


# ==============================================================================
# MOTOR DE EVALUACIÓN ART. 25 BIS, PERMISOS, VIÁTICOS Y FERIADOS
# ==============================================================================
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


def evaluar_conductor_mes(chofer: Chofer, year: int, month: int, turnos_map: dict, feriados_mes: dict):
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

    if chofer.activo and (chofer.tracto == "PENDIENTE" or chofer.remolque == "PENDIENTE"):
        alertas.append({
            "nivel": "MEDIA",
            "tipo": "PATENTE_PENDIENTE",
            "conductor": chofer.nombre,
            "trio": chofer.trio,
            "fecha": f"{year}-{month:02d}",
            "detalle": f"Patente pendiente: {chofer.nombre} ({chofer.trio}) — completar en Flota & Patentes."
        })

    for d in range(1, num_dias + 1):
        fecha_str = date(year, month, d).isoformat()
        t = turnos_map.get(fecha_str)
        if not t:
            continue

        estado = (t.estado or "LIBRE").strip()
        h_cond = float(t.horas_conduccion or 0.0)
        h_esp = float(t.horas_espera or 0.0)
        h_desc = float(t.horas_descanso or 0.0)
        max_cont = float(t.max_tramo_continuo or h_cond)

        en_camion = (estado.upper() in ESTADOS_EN_CAMION) or (h_cond > 0)

        if estado in ESTADOS_AUSENCIA:
            dias_ausencia += 1
            desglose_ausencias[estado] += 1
            if en_camion:
                alertas.append({
                    "nivel": "ALTA",
                    "tipo": "AUSENCIA_CON_HORAS",
                    "conductor": chofer.nombre,
                    "trio": chofer.trio,
                    "fecha": fecha_str,
                    "detalle": f"{chofer.nombre} ({chofer.trio}) tiene '{estado}' el {fecha_str} pero registra horas en camión."
                })
            continue

        if en_camion:
            dias_trabajados += 1
            vueltas += 1
            total_conduccion += h_cond
            total_espera += h_esp
            total_descanso += h_desc

            if fecha_str in domingos_mes:
                domingos_trabajados.add(fecha_str)

            if fecha_str in feriados_mes:
                dias_feriados_trabajados += 1

            # Regla 1: Máximo 10,0 h conducción diaria
            if h_cond > MAX_CONDUCCION_DIA:
                alertas.append({
                    "nivel": "CRITICA",
                    "tipo": "EXCESO_DIARIO_10H",
                    "conductor": chofer.nombre,
                    "trio": chofer.trio,
                    "fecha": fecha_str,
                    "detalle": f"{chofer.nombre} ({chofer.trio}) condujo {h_cond:.1f} h el {fecha_str} (tope diario 10,0 h)."
                })

            # Regla 3: Descanso 2 h cada 5 h continuas o 24 min por hora manejada
            descanso_req = round(h_cond * DESCANSO_POR_HORA, 2)
            if max_cont > TRAMO_CONTINUO_MAX and h_desc < DESCANSO_CADA_5H:
                alertas.append({
                    "nivel": "ALTA",
                    "tipo": "DESCANSO_5H_INSUFICIENTE",
                    "conductor": chofer.nombre,
                    "trio": chofer.trio,
                    "fecha": fecha_str,
                    "detalle": f"{chofer.nombre} ({chofer.trio}) condujo {max_cont:.1f} h continuas el {fecha_str} con {h_desc:.1f} h de descanso (mín. 2,0 h cada 5 h)."
                })
            elif h_cond > 0 and h_desc < descanso_req:
                alertas.append({
                    "nivel": "MEDIA",
                    "tipo": "DESCANSO_24MIN_INSUFICIENTE",
                    "conductor": chofer.nombre,
                    "trio": chofer.trio,
                    "fecha": fecha_str,
                    "detalle": f"{chofer.nombre} ({chofer.trio}) registra {h_desc:.1f} h de descanso el {fecha_str}; requiere {descanso_req:.1f} h (24 min/h)."
                })

    domingos_libres = len(domingos_mes - domingos_trabajados)

    # Regla 1: Tope mensual 180,0 h conducción
    if round(total_conduccion, 2) > MAX_CONDUCCION_MES:
        alertas.append({
            "nivel": "CRITICA",
            "tipo": "EXCESO_MENSUAL_180H",
            "conductor": chofer.nombre,
            "trio": chofer.trio,
            "fecha": f"{year}-{month:02d}",
            "detalle": f"Art. 25 bis: {chofer.nombre} ({chofer.trio}) — Conducción {total_conduccion:.1f} h (tope 180,0 h) | Dom. libres: {domingos_libres}."
        })

    # Regla 2: Tope mensual 88,0 h espera (separado de las 180 h)
    if round(total_espera, 2) > MAX_ESPERA_MES:
        alertas.append({
            "nivel": "ALTA",
            "tipo": "EXCESO_ESPERA_88H",
            "conductor": chofer.nombre,
            "trio": chofer.trio,
            "fecha": f"{year}-{month:02d}",
            "detalle": f"Espera Art. 25 bis: {chofer.nombre} ({chofer.trio}) — Espera {total_espera:.1f} h (tope 88,0 h)."
        })

    # Regla legal: Mínimo 2 domingos libres
    if chofer.activo and domingos_libres < MIN_DOMINGOS_LIBRES:
        alertas.append({
            "nivel": "CRITICA",
            "tipo": "DOMINGOS_INSUFICIENTES",
            "conductor": chofer.nombre,
            "trio": chofer.trio,
            "fecha": f"{year}-{month:02d}",
            "detalle": f"Descanso dominical: {chofer.nombre} ({chofer.trio}) tiene {domingos_libres} dom. libre(s) (mínimo 2)."
        })

    # Regla 4 y 5: Viáticos ($11.000/día descontado en ausencias) y Feriados ($40.000/día)
    viatico_pagar = dias_trabajados * VALOR_VIATICO_DIA
    viatico_descontado = dias_ausencia * VALOR_VIATICO_DIA
    bono_feriados = dias_feriados_trabajados * VALOR_FERIADO_DIA

    cumple = not any(a["tipo"] != "PATENTE_PENDIENTE" for a in alertas)

    return {
        "id": chofer.id,
        "trio": chofer.trio,
        "nombre": chofer.nombre,
        "rut": chofer.rut,
        "tracto": chofer.tracto,
        "remolque": chofer.remolque,
        "tipo_equipo": chofer.tipo_equipo,
        "activo": chofer.activo,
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
    generar_malla_base(year, month)

    prefijo = f"{year}-{month:02d}-"
    choferes = Chofer.query.order_by(Chofer.activo.desc(), Chofer.trio, Chofer.id).all()
    turnos = TurnoDiario.query.filter(TurnoDiario.fecha.like(f"{prefijo}%")).all()
    feriados_mes = obtener_feriados_activos(year, month)

    turnos_por_chofer = {}
    despachos_mes = 0
    for t in turnos:
        turnos_por_chofer.setdefault(t.chofer_id, {})[t.fecha] = t
        if (t.estado or "").upper() in ESTADOS_EN_CAMION:
            despachos_mes += 1

    resultados = []
    todas_alertas = []
    for ch in choferes:
        ev = evaluar_conductor_mes(ch, year, month, turnos_por_chofer.get(ch.id, {}), feriados_mes)
        resultados.append(ev)
        todas_alertas.extend(ev["alertas"])

    activos = [r for r in resultados if r["activo"]]
    cumplen = sum(1 for r in activos if r["cumple"])
    max_cond = max((r["horas_conduccion"] for r in activos), default=0.0)
    max_esp = max((r["horas_espera"] for r in activos), default=0.0)
    min_dom = min((r["domingos_libres"] for r in activos), default=0)
    patentes_pend = sum(1 for r in activos if r["tracto"] == "PENDIENTE" or r["remolque"] == "PENDIENTE")
    total_bono_feriados = sum(r["bono_feriados"] for r in resultados)
    total_viaticos_desc = sum(r["viatico_descontado"] for r in resultados)

    num_dias = calendar.monthrange(year, month)[1]
    matriz = []
    for ch in choferes:
        tmap = turnos_por_chofer.get(ch.id, {})
        dias = []
        for d in range(1, num_dias + 1):
            f_str = date(year, month, d).isoformat()
            t = tmap.get(f_str)
            dias.append({
                "fecha": f_str,
                "dia": d,
                "es_domingo": date(year, month, d).weekday() == 6,
                "es_feriado": f_str in feriados_mes,
                "estado": t.estado if t else "LIBRE",
                "horas_conduccion": t.horas_conduccion if t else 0.0,
                "horas_espera": t.horas_espera if t else 0.0,
                "horas_descanso": t.horas_descanso if t else 0.0,
                "max_tramo_continuo": t.max_tramo_continuo if t else 0.0,
                "destino": t.destino if t else "",
                "retorno": t.retorno if t else "",
                "ot": t.ot if t else "",
            })
        matriz.append({
            "chofer_id": ch.id,
            "trio": ch.trio,
            "nombre": ch.nombre,
            "activo": ch.activo,
            "dias": dias,
        })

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
    })


@app.route("/api/turno", methods=["POST"])
def actualizar_turno():
    data = request.get_json(force=True)
    chofer_id = int(data["chofer_id"])
    fecha = data["fecha"]
    estado = data.get("estado", "LIBRE").strip()

    t = TurnoDiario.query.filter_by(chofer_id=chofer_id, fecha=fecha).first()
    if not t:
        t = TurnoDiario(chofer_id=chofer_id, fecha=fecha)
        db.session.add(t)

    t.estado = estado
    if estado in ESTADOS_AUSENCIA or estado.upper() == "LIBRE":
        t.horas_conduccion = float(data.get("horas_conduccion", 0.0))
        t.horas_espera = float(data.get("horas_espera", 0.0))
        t.horas_descanso = float(data.get("horas_descanso", 0.0))
        t.max_tramo_continuo = float(data.get("max_tramo_continuo", 0.0))
    else:
        t.horas_conduccion = float(data.get("horas_conduccion", 9.5))
        t.horas_espera = float(data.get("horas_espera", 4.0))
        t.horas_descanso = float(data.get("horas_descanso", 4.0))
        t.max_tramo_continuo = float(data.get("max_tramo_continuo", 4.8))

    if "destino" in data:
        t.destino = data["destino"]
    if "retorno" in data:
        t.retorno = data["retorno"]
    if "ot" in data:
        t.ot = data["ot"]

    db.session.commit()
    return jsonify({"status": "ok"})


@app.route("/api/feriados", methods=["POST"])
def agregar_feriado():
    data = request.get_json(force=True)
    fecha = data["fecha"].strip()
    desc = data.get("descripcion", "Feriado Manual").strip()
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
        ch.remolque = data["remolque"].strip().upper() or "PENDIENTE"
    if "tipo_equipo" in data:
        ch.tipo_equipo = data["tipo_equipo"].strip().upper()
    db.session.commit()
    return jsonify({"status": "ok"})


@app.route("/api/reemplazos")
def recomendar_reemplazos():
    fecha = request.args.get("fecha", "2026-12-01")
    dt = date.fromisoformat(fecha)
    dt_next = date.fromordinal(dt.toordinal() + 1).isoformat()
    year, month = dt.year, dt.month
    prefijo = f"{year}-{month:02d}-"

    choferes = Chofer.query.all()
    turnos_mes = TurnoDiario.query.filter(TurnoDiario.fecha.like(f"{prefijo}%")).all()
    t_por_ch = {}
    for t in turnos_mes:
        t_por_ch.setdefault(t.chofer_id, {})[t.fecha] = t

    candidatos = []
    for ch in choferes:
        tmap = t_por_ch.get(ch.id, {})
        t_hoy = tmap.get(fecha)
        t_man = tmap.get(dt_next)
        est_hoy = t_hoy.estado if t_hoy else "LIBRE"
        est_man = t_man.estado if t_man else "LIBRE"
        if est_hoy == "LIBRE" and est_man == "LIBRE":
            h_mes = sum(float(x.horas_conduccion or 0.0) for x in tmap.values())
            if h_mes + 9.5 <= MAX_CONDUCCION_MES:
                candidatos.append({
                    "chofer_id": ch.id,
                    "trio": ch.trio,
                    "nombre": ch.nombre,
                    "tracto": ch.tracto,
                    "horas_acumuladas": round(h_mes, 1),
                    "holgura": round(MAX_CONDUCCION_MES - h_mes, 1),
                })

    candidatos.sort(key=lambda x: (x["trio"] != "VOL", x["horas_acumuladas"]))
    return jsonify({"fecha": fecha, "candidatos": candidatos})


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
        <div style="font-size:12px;color:var(--muted);">11 Tríos • 33 Activos (39 Total) • Tope 10h/día • 180h Manejo • 88h Espera • PostgreSQL</div>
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
    <button class="tab" onclick="verTab('integraciones', this)">Drive Excel & GPS DS Solution</button>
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
    <h3 style="margin-top:0;">Programación Diaria, Permisos y Feriados (Clic en celda para editar estado/horas)</h3>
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
      <thead><tr><th>Trío</th><th>Conductor</th><th>Tipo</th><th>Tracto</th><th>Remolque</th><th>Acción</th></tr></thead>
      <tbody id="flotaBody"></tbody>
    </table>
  </div>

  <div id="tab-integraciones" class="panel hidden">
    <h3 style="margin-top:0;">Sincronización Google Drive (JSON) & Planilla GPS DS Solution</h3>
    <p style="font-size:13px;color:var(--muted);">
      • <b>Fase 2 (Google Drive JSON):</b> Lectura automática de <code>COORDINACION_CMCP.xlsx</code> y <code>CMPC</code> cruzando por Chofer + Patente + Fecha.<br>
      • <b>Fase 3 (DS Solution):</b> Importador de planilla de equipos GPS para tiempos reales de conducción, pausas 2h/5h y retornos.
    </p>
  </div>

<script>
let DATA = null;

function verTab(id, btn) {
  document.querySelectorAll('.tab').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  ['panel','matriz','art25','flota','integraciones'].forEach(t => {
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
      let cls = 'warn';
      let lbl = d.estado.slice(0,4).toUpperCase();
      if (d.estado === 'RUTA') { cls = 'ok'; lbl = `${d.horas_conduccion}h`; }
      else if (d.estado === 'LIBRE') { cls = ''; lbl = 'LIB'; }
      else { cls = 'bad'; }
      return `<td style="text-align:center;"><button class="cell-btn ${cls}" onclick="editarCelda(${m.chofer_id},'${d.fecha}','${d.estado}',${d.horas_conduccion},${d.horas_espera},${d.horas_descanso})">${lbl}</button></td>`;
    }).join('');
    return `<tr><td><strong>${m.trio}</strong></td><td>${m.nombre}</td>${tds}</tr>`;
  }).join('');
  document.getElementById('matrizWrap').innerHTML = `<table><thead><tr><th>Trío</th><th>Conductor</th>${diasHdr}</tr></thead><tbody>${rows}</tbody></table>`;
}

async function editarCelda(choferId, fecha, estActual, hCond, hEsp, hDesc) {
  const nuevoEstado = prompt(`Estado para ${fecha}:\nOpciones: RUTA, LIBRE, Permiso, Licencia Médica, Vacaciones, Taller, Otro`, estActual);
  if (nuevoEstado === null) return;
  let hc = 0, he = 0, hd = 0, mc = 0;
  if (!['LIBRE', 'Permiso', 'Licencia Médica', 'Vacaciones', 'Taller', 'Otro'].includes(nuevoEstado.trim())) {
    hc = parseFloat(prompt("Horas conducción (máx 10.0):", hCond || 9.5) || "9.5");
    he = parseFloat(prompt("Horas espera:", hEsp || 4.0) || "4.0");
    hd = parseFloat(prompt("Horas descanso (mín 2h cada 5h / 24min/h):", hDesc || 4.0) || "4.0");
    mc = parseFloat(prompt("Tramo continuo máximo sin descanso (h):", Math.min(hc, 5.0)) || "4.8");
  }
  await fetch('/api/turno', {
    method: 'POST',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({
      chofer_id: choferId, fecha, estado: nuevoEstado.trim(),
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
      <td><button class="btn-primary" onclick="guardarFlota(${c.id})">Guardar</button></td>
    </tr>
  `).join('');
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
