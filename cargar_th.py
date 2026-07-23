import pandas as pd
from app import app
from models import db, Jardin, TalentoHumano

archivo_excel = "VACOMPANAMIENTO.xlsx"

print("📂 Leyendo archivo Excel para TH...")

try:
    df = pd.read_excel(archivo_excel, sheet_name='TH')
    print(f"✅ Archivo leído correctamente. {len(df)} filas encontradas.")
except Exception as e:
    print(f"❌ ERROR: {e}")
    exit()

agregados = 0
errores = 0

with app.app_context():
    for index, row in df.iterrows():
        try:
            codigo = str(row.get('CÓDIGO SIRBE', '')).strip()
            if not codigo or codigo == 'nan':
                continue
            
            # Buscar el jardín por código SIRBE
            jardin = Jardin.query.filter_by(codigo_sirbe=codigo).first()
            if not jardin:
                continue
            
            # Datos del personal
            primer_nombre = str(row.get('PRIMER NOMBRE', '')).strip()
            segundo_nombre = str(row.get('SEGUNDO NOMBRE', '')).strip()
            primer_apellido = str(row.get('PRIMER APELLIDO', '')).strip()
            segundo_apellido = str(row.get('SEGUNDO APELLIDO', '')).strip()
            perfil = str(row.get('PERFIL', '')).strip()
            nivel = str(row.get('NIVEL ASIGNADO', '')).strip()
            num_contrato = str(row.get('NÚMERO CONTRATO', '')).strip()
            tipo_contrato = str(row.get('TIPO CONTRATO', '')).strip()
            
            # Verificar si ya existe
            existe = TalentoHumano.query.filter_by(
                jardin_id=jardin.id,
                primer_nombre=primer_nombre,
                primer_apellido=primer_apellido
            ).first()
            
            if existe:
                continue
            
            nuevo = TalentoHumano(
                jardin_id=jardin.id,
                primer_nombre=primer_nombre if primer_nombre != 'nan' else '',
                segundo_nombre=segundo_nombre if segundo_nombre != 'nan' else '',
                primer_apellido=primer_apellido if primer_apellido != 'nan' else '',
                segundo_apellido=segundo_apellido if segundo_apellido != 'nan' else '',
                perfil=perfil if perfil != 'nan' else '',
                nivel_asignado=nivel if nivel != 'nan' else '',
                numero_contrato=num_contrato if num_contrato != 'nan' else '',
                tipo_contrato=tipo_contrato if tipo_contrato != 'nan' else ''
            )
            
            db.session.add(nuevo)
            agregados += 1
            
        except Exception as e:
            errores += 1
            print(f"❌ Error en fila {index + 2}: {e}")
    
    db.session.commit()
    
    print("\n" + "=" * 50)
    print("📊 RESUMEN TH")
    print("=" * 50)
    print(f"✅ Personal agregado: {agregados}")
    print(f"❌ Errores: {errores}")
    print(f"📚 Total en base de datos: {TalentoHumano.query.count()}")
    print("=" * 50)