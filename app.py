from flask import Flask, render_template, request, redirect, url_for, flash, send_file, jsonify
from models import db, Usuario, Jardin, TalentoHumano, VisitaAcompanamiento, VisitaNutricion, VisitaArquitecta
from config import Config
from datetime import datetime, timedelta
import json
from io import BytesIO
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os

app = Flask(__name__)
app.config.from_object(Config)
db.init_app(app)

# ============================================================
# INICIALIZAR BASE DE DATOS
# ============================================================
with app.app_context():
    if not os.path.exists('data'):
        os.makedirs('data')
    db.create_all()
    print("✅ Base de datos creada/verificada")

# ============================================================
# RUTA: PÁGINA PRINCIPAL
# ============================================================
@app.route('/')
def index():
    jardines = Jardin.query.all()
    return render_template('index.html', jardines=jardines)

# ============================================================
# RUTA: DETALLE DE UN JARDÍN
# ============================================================
@app.route('/jardin/<int:jardin_id>')
def jardin_detalle(jardin_id):
    jardin = Jardin.query.get_or_404(jardin_id)
    personal = TalentoHumano.query.filter_by(jardin_id=jardin_id).all()
    historico_visitas = VisitaAcompanamiento.query.filter_by(jardin_id=jardin_id).order_by(VisitaAcompanamiento.fecha_visita.desc()).all()
    historico_nutricion = VisitaNutricion.query.filter_by(jardin_id=jardin_id).order_by(VisitaNutricion.fecha_visita.desc()).all()
    historico_arquitectas = VisitaArquitecta.query.filter_by(jardin_id=jardin_id).order_by(VisitaArquitecta.fecha_visita.desc()).all()
    return render_template('jardin_detalle.html', 
                         jardin=jardin, 
                         personal=personal, 
                         historico_visitas=historico_visitas,
                         historico_nutricion=historico_nutricion,
                         historico_arquitectas=historico_arquitectas)

# ============================================================
# RUTAS: VISITA DE ACOMPAÑAMIENTO
# ============================================================
@app.route('/jardin/<int:jardin_id>/visita', methods=['GET', 'POST'])
def visita_acompanamiento(jardin_id):
    jardin = Jardin.query.get_or_404(jardin_id)
    if request.method == 'POST':
        nueva_visita = VisitaAcompanamiento(
            jardin_id=jardin_id,
            visita_realizada_por=request.form.get('visita_realizada_por', ''),
            perfil_visita=request.form.get('perfil_visita', ''),
            recibe_visita=request.form.get('recibe_visita', ''),
            perfil_recibe=request.form.get('perfil_recibe', ''),
            cobertura_autorizada=request.form.get('cobertura_autorizada', 0, type=int),
            sala_materna_atencion=request.form.get('sala_materna_atencion', 0, type=int),
            caminadores_atencion=request.form.get('caminadores_atencion', 0, type=int),
            parvulos_atencion=request.form.get('parvulos_atencion', 0, type=int),
            prejardin_atencion=request.form.get('prejardin_atencion', 0, type=int),
            jardin_atencion=request.form.get('jardin_atencion', 0, type=int),
            jardin_nocturno_atencion=request.form.get('jardin_nocturno_atencion', 0, type=int),
            iluminacion=request.form.get('iluminacion', ''),
            ventilacion=request.form.get('ventilacion', ''),
            pisos_generales=request.form.get('pisos_generales', ''),
            pintura=request.form.get('pintura', ''),
            agua=request.form.get('agua', ''),
            luz=request.form.get('luz', ''),
            internet=request.form.get('internet', '')
        )
        db.session.add(nueva_visita)
        db.session.commit()
        flash('¡Visita guardada exitosamente!', 'success')
        return redirect(url_for('jardin_detalle', jardin_id=jardin_id))
    return render_template('visita_acompanamiento.html', jardin=jardin)

@app.route('/visita/<int:visita_id>')
def visita_detalle(visita_id):
    visita = VisitaAcompanamiento.query.get_or_404(visita_id)
    jardin = Jardin.query.get(visita.jardin_id)
    return render_template('visita_detalle.html', visita=visita, jardin=jardin)

@app.route('/visita/<int:visita_id>/editar', methods=['GET', 'POST'])
def visita_editar(visita_id):
    visita = VisitaAcompanamiento.query.get_or_404(visita_id)
    jardin = Jardin.query.get(visita.jardin_id)
    if request.method == 'POST':
        # Actualizar campos...
        db.session.commit()
        flash('Visita actualizada', 'success')
        return redirect(url_for('visita_detalle', visita_id=visita.id))
    return render_template('visita_editar.html', visita=visita, jardin=jardin)

# ============================================================
# RUTAS: VISITA DE NUTRICIÓN
# ============================================================
@app.route('/jardin/<int:jardin_id>/nutricion', methods=['GET', 'POST'])
def visita_nutricion(jardin_id):
    jardin = Jardin.query.get_or_404(jardin_id)
    if request.method == 'POST':
        nueva = VisitaNutricion(
            jardin_id=jardin_id,
            elementos_falta=request.form.get('elementos_falta', ''),
            falta_deposito=request.form.get('falta_deposito', ''),
            falta_medidas=request.form.get('falta_medidas', ''),
            equipos_frio=request.form.get('equipos_frio', ''),
            licuadora=request.form.get('licuadora', ''),
            estufa=request.form.get('estufa', ''),
            almacenamiento_alimentos=request.form.get('almacenamiento_alimentos', ''),
            formatos_alimentos=request.form.get('formatos_alimentos', ''),
            documentos_alimentos=request.form.get('documentos_alimentos', ''),
            practicas_th=request.form.get('practicas_th', ''),
            consulta_manipula=request.form.get('consulta_manipula', ''),
            cumple_minuta=request.form.get('cumple_minuta', ''),
            cumple_porciones=request.form.get('cumple_porciones', ''),
            acta_sanitaria=request.form.get('acta_sanitaria', ''),
            plan_saneamiento=request.form.get('plan_saneamiento', '')
        )
        db.session.add(nueva)
        db.session.commit()
        flash('¡Visita de Nutrición guardada!', 'success')
        return redirect(url_for('jardin_detalle', jardin_id=jardin_id))
    return render_template('visita_nutricion.html', jardin=jardin)

@app.route('/nutricion/<int:nutricion_id>')
def nutricion_detalle(nutricion_id):
    visita = VisitaNutricion.query.get_or_404(nutricion_id)
    jardin = Jardin.query.get(visita.jardin_id)
    return render_template('nutricion_detalle.html', visita=visita, jardin=jardin)

# ============================================================
# RUTAS: VISITA DE ARQUITECTAS
# ============================================================
@app.route('/jardin/<int:jardin_id>/arquitecta', methods=['GET', 'POST'])
def visita_arquitecta(jardin_id):
    jardin = Jardin.query.get_or_404(jardin_id)
    if request.method == 'POST':
        nueva = VisitaArquitecta(
            jardin_id=jardin_id,
            cambio_clima=request.form.get('cambio_clima', ''),
            directorio_emergencias=request.form.get('directorio_emergencias', ''),
            bomberos=request.form.get('bomberos', ''),
            nivel_riesgo_bomberos=request.form.get('nivel_riesgo_bomberos', ''),
            protocolos=request.form.get('protocolos', ''),
            medicamentos=request.form.get('medicamentos', ''),
            plan_riesgos=request.form.get('plan_riesgos', ''),
            poliza=request.form.get('poliza', ''),
            dotacion=request.form.get('dotacion', ''),
            colchones=request.form.get('colchones', ''),
            comedores=request.form.get('comedores', ''),
            estado_comedores=request.form.get('estado_comedores', ''),
            mesas=request.form.get('mesas', ''),
            sillas=request.form.get('sillas', ''),
            mesas_comedor=request.form.get('mesas_comedor', ''),
            botiquines=request.form.get('botiquines', ''),
            falta_botiquin=request.form.get('falta_botiquin', '')
        )
        db.session.add(nueva)
        db.session.commit()
        flash('¡Visita de Arquitectas guardada!', 'success')
        return redirect(url_for('jardin_detalle', jardin_id=jardin_id))
    return render_template('visita_arquitecta.html', jardin=jardin)

@app.route('/arquitecta/<int:arquitecta_id>')
def arquitecta_detalle(arquitecta_id):
    visita = VisitaArquitecta.query.get_or_404(arquitecta_id)
    jardin = Jardin.query.get(visita.jardin_id)
    return render_template('arquitecta_detalle.html', visita=visita, jardin=jardin)

# ============================================================
# RUTAS: TALENTO HUMANO (TH)
# ============================================================
@app.route('/jardin/<int:jardin_id>/personal/agregar', methods=['GET', 'POST'])
def personal_agregar(jardin_id):
    jardin = Jardin.query.get_or_404(jardin_id)
    if request.method == 'POST':
        nuevo = TalentoHumano(
            jardin_id=jardin_id,
            primer_nombre=request.form.get('primer_nombre', ''),
            segundo_nombre=request.form.get('segundo_nombre', ''),
            primer_apellido=request.form.get('primer_apellido', ''),
            segundo_apellido=request.form.get('segundo_apellido', ''),
            perfil=request.form.get('perfil', ''),
            nivel_asignado=request.form.get('nivel_asignado', ''),
            numero_contrato=request.form.get('numero_contrato', ''),
            tipo_contrato=request.form.get('tipo_contrato', '')
        )
        db.session.add(nuevo)
        db.session.commit()
        flash('Personal agregado', 'success')
        return redirect(url_for('jardin_detalle', jardin_id=jardin_id))
    return render_template('personal_agregar.html', jardin=jardin)

@app.route('/personal/<int:personal_id>/editar', methods=['GET', 'POST'])
def personal_editar(personal_id):
    personal = TalentoHumano.query.get_or_404(personal_id)
    jardin = Jardin.query.get(personal.jardin_id)
    if request.method == 'POST':
        # Actualizar campos...
        db.session.commit()
        flash('Personal actualizado', 'success')
        return redirect(url_for('jardin_detalle', jardin_id=jardin.id))
    return render_template('personal_editar.html', personal=personal, jardin=jardin)

@app.route('/personal/<int:personal_id>/eliminar', methods=['POST'])
def personal_eliminar(personal_id):
    personal = TalentoHumano.query.get_or_404(personal_id)
    jardin_id = personal.jardin_id
    db.session.delete(personal)
    db.session.commit()
    flash('Personal eliminado', 'success')
    return redirect(url_for('jardin_detalle', jardin_id=jardin_id))

# ============================================================
# RUTA: GENERAR ACTA (CON IA - VERSIÓN COMPLETA)
# ============================================================
@app.route('/visita/<int:visita_id>/acta')
def generar_acta(visita_id):
    visita = VisitaAcompanamiento.query.get_or_404(visita_id)
    jardin = Jardin.query.get(visita.jardin_id)
    return render_template('acta_visita.html', visita=visita, jardin=jardin, timedelta=timedelta)

@app.route('/visita/<int:visita_id>/acta/word')
def descargar_acta_word(visita_id):
    visita = VisitaAcompanamiento.query.get_or_404(visita_id)
    jardin = Jardin.query.get(visita.jardin_id)
    doc = Document()
    doc.add_heading('ACTA DE VISITA DE ACOMPAÑAMIENTO', 0)
    doc.add_paragraph(f'Jardín: {jardin.nombre}')
    doc.add_paragraph(f'Código SIRBE: {jardin.codigo_sirbe}')
    doc.add_paragraph(f'Fecha: {visita.fecha_visita.strftime("%d/%m/%Y %H:%M")}')
    doc.add_paragraph(f'Visita realizada por: {visita.visita_realizada_por or "No registrado"}')
    doc.add_paragraph(f'Recibe: {visita.recibe_visita or "No registrado"}')
    doc.add_paragraph(f'Cobertura autorizada: {visita.cobertura_autorizada or 0}')
    doc.add_paragraph(f'Iluminación: {visita.iluminacion or "No evaluado"}')
    doc.add_paragraph(f'Ventilación: {visita.ventilacion or "No evaluado"}')
    doc.add_paragraph(f'Pisos: {visita.pisos_generales or "No evaluado"}')
    doc.add_paragraph(f'Paredes: {visita.pintura or "No evaluado"}')
    doc.add_paragraph(f'Agua: {visita.agua or "No evaluado"}')
    doc.add_paragraph(f'Luz: {visita.luz or "No evaluado"}')
    doc.add_paragraph(f'Internet: {visita.internet or "No evaluado"}')
    file_stream = BytesIO()
    doc.save(file_stream)
    file_stream.seek(0)
    return send_file(file_stream, as_attachment=True, download_name=f'Acta_{jardin.codigo_sirbe}_{visita.fecha_visita.strftime("%Y%m%d")}.docx', mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document')

# ============================================================
# API PARA POWER AUTOMATE
# ============================================================
@app.route('/api/power-automate/<int:visita_id>')
def api_power_automate(visita_id):
    visita = VisitaAcompanamiento.query.get_or_404(visita_id)
    jardin = Jardin.query.get(visita.jardin_id)
    html_acta = f"""
    <h1>ACTA DE VISITA</h1>
    <p><strong>Jardín:</strong> {jardin.nombre}</p>
    <p><strong>Código:</strong> {jardin.codigo_sirbe}</p>
    <p><strong>Fecha:</strong> {visita.fecha_visita.strftime('%d/%m/%Y %H:%M')}</p>
    <p><strong>Visitante:</strong> {visita.visita_realizada_por or 'No registrado'}</p>
    <p><strong>Recibe:</strong> {visita.recibe_visita or 'No registrado'}</p>
    <p><strong>Cobertura:</strong> {visita.cobertura_autorizada or 0}</p>
    <hr>
    <h3>Infraestructura</h3>
    <p>Iluminación: {visita.iluminacion or 'No evaluado'}</p>
    <p>Ventilación: {visita.ventilacion or 'No evaluado'}</p>
    <p>Pisos: {visita.pisos_generales or 'No evaluado'}</p>
    <p>Paredes: {visita.pintura or 'No evaluado'}</p>
    <p>Agua: {visita.agua or 'No evaluado'}</p>
    <p>Luz: {visita.luz or 'No evaluado'}</p>
    <p>Internet: {visita.internet or 'No evaluado'}</p>
    """
    return jsonify({
        'visita': {
            'id': visita.id,
            'fecha': visita.fecha_visita.strftime('%d/%m/%Y %H:%M'),
            'realizada_por': visita.visita_realizada_por or 'No registrado',
            'recibe': visita.recibe_visita or 'No registrado',
            'cobertura': visita.cobertura_autorizada or 0
        },
        'jardin': {
            'nombre': jardin.nombre,
            'codigo': jardin.codigo_sirbe,
            'localidad': jardin.localidad or 'No registrada',
        },
        'acta_html': html_acta
    })

# ============================================================
# INICIAR LA APLICACIÓN
# ============================================================
if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=10000)