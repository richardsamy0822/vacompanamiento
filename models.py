from flask_sqlalchemy import SQLAlchemy
from datetime import datetime

db = SQLAlchemy()

class Usuario(db.Model):
    __tablename__ = 'usuarios'
    id = db.Column(db.Integer, primary_key=True)
    usuario = db.Column(db.String(50), unique=True, nullable=False)
    nombre = db.Column(db.String(100), nullable=False)
    perfil = db.Column(db.String(20), nullable=False)
    password_hash = db.Column(db.String(255))

class Jardin(db.Model):
    __tablename__ = 'jardines'
    id = db.Column(db.Integer, primary_key=True)
    codigo_sirbe = db.Column(db.String(20), unique=True, nullable=False)
    nombre = db.Column(db.String(200), nullable=False)
    subdireccion_local = db.Column(db.String(100))
    localidad = db.Column(db.String(100))
    direccion = db.Column(db.String(200))
    telefono = db.Column(db.String(50))
    responsable = db.Column(db.String(100))
    modalidad_operacion = db.Column(db.String(100))
    modalidad_servicio = db.Column(db.String(100))

class TalentoHumano(db.Model):
    __tablename__ = 'talento_humano'
    id = db.Column(db.Integer, primary_key=True)
    jardin_id = db.Column(db.Integer, db.ForeignKey('jardines.id'), nullable=False)
    numero_contrato = db.Column(db.String(50))
    tipo_contrato = db.Column(db.String(50))
    primer_nombre = db.Column(db.String(50), nullable=False)
    segundo_nombre = db.Column(db.String(50))
    primer_apellido = db.Column(db.String(50), nullable=False)
    segundo_apellido = db.Column(db.String(50))
    nivel_asignado = db.Column(db.String(50))
    perfil = db.Column(db.String(50), nullable=False)

class VisitaAcompanamiento(db.Model):
    __tablename__ = 'visitas_acompanamiento'
    id = db.Column(db.Integer, primary_key=True)
    jardin_id = db.Column(db.Integer, db.ForeignKey('jardines.id'), nullable=False)
    fecha_visita = db.Column(db.DateTime, default=datetime.utcnow)
    visita_realizada_por = db.Column(db.String(100))
    perfil_visita = db.Column(db.String(50))
    recibe_visita = db.Column(db.String(100))
    perfil_recibe = db.Column(db.String(50))
    cobertura_autorizada = db.Column(db.Integer, default=0)
    sala_materna_atencion = db.Column(db.Integer, default=0)
    caminadores_atencion = db.Column(db.Integer, default=0)
    parvulos_atencion = db.Column(db.Integer, default=0)
    prejardin_atencion = db.Column(db.Integer, default=0)
    jardin_atencion = db.Column(db.Integer, default=0)
    jardin_nocturno_atencion = db.Column(db.Integer, default=0)
    iluminacion = db.Column(db.String(50))
    ventilacion = db.Column(db.String(50))
    pisos_generales = db.Column(db.String(50))
    pintura = db.Column(db.String(50))
    agua = db.Column(db.String(10))
    luz = db.Column(db.String(10))
    internet = db.Column(db.String(10))

class VisitaNutricion(db.Model):
    __tablename__ = 'visitas_nutricion'
    id = db.Column(db.Integer, primary_key=True)
    jardin_id = db.Column(db.Integer, db.ForeignKey('jardines.id'), nullable=False)
    fecha_visita = db.Column(db.DateTime, default=datetime.utcnow)
    elementos_falta = db.Column(db.String(50))
    falta_deposito = db.Column(db.String(10))
    falta_medidas = db.Column(db.String(10))
    equipos_frio = db.Column(db.String(10))
    licuadora = db.Column(db.String(10))
    estufa = db.Column(db.String(10))
    almacenamiento_alimentos = db.Column(db.String(50))
    formatos_alimentos = db.Column(db.String(10))
    documentos_alimentos = db.Column(db.String(10))
    practicas_th = db.Column(db.String(10))
    consulta_manipula = db.Column(db.String(10))
    cumple_minuta = db.Column(db.String(10))
    cumple_porciones = db.Column(db.String(10))
    acta_sanitaria = db.Column(db.String(10))
    plan_saneamiento = db.Column(db.String(10))

class VisitaArquitecta(db.Model):
    __tablename__ = 'visitas_arquitectas'
    id = db.Column(db.Integer, primary_key=True)
    jardin_id = db.Column(db.Integer, db.ForeignKey('jardines.id'), nullable=False)
    fecha_visita = db.Column(db.DateTime, default=datetime.utcnow)
    cambio_clima = db.Column(db.String(10))
    directorio_emergencias = db.Column(db.String(10))
    bomberos = db.Column(db.String(10))
    nivel_riesgo_bomberos = db.Column(db.String(50))
    protocolos = db.Column(db.String(10))
    medicamentos = db.Column(db.String(10))
    plan_riesgos = db.Column(db.String(10))
    poliza = db.Column(db.String(10))
    dotacion = db.Column(db.String(10))
    colchones = db.Column(db.String(10))
    comedores = db.Column(db.String(10))
    estado_comedores = db.Column(db.String(50))
    mesas = db.Column(db.String(10))
    sillas = db.Column(db.String(10))
    mesas_comedor = db.Column(db.String(10))
    botiquines = db.Column(db.String(10))
    falta_botiquin = db.Column(db.String(10))