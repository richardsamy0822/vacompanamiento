import pandas as pd
from app import app
from models import db, Jardin

# Ruta del archivo Excel
archivo_excel = "VACOMPANAMIENTO.xlsx"

print("📂 Leyendo archivo Excel...")

# Leer la hoja 'Unidades'
try:
    df = pd.read_excel(archivo_excel, sheet_name='Unidades')
    print(f"✅ Archivo leído correctamente. {len(df)} filas encontradas.")
except FileNotFoundError:
    print(f"❌ ERROR: No se encontró el archivo '{archivo_excel}'")
    print("   Asegúrate de que el archivo está en la carpeta del proyecto.")
    exit()
except Exception as e:
    print(f"❌ ERROR al leer el archivo: {e}")
    exit()

# Contador de jardines agregados
agregados = 0
errores = 0

with app.app_context():
    for index, row in df.iterrows():
        try:
            # Obtener datos de la fila
            codigo = str(row.get('Código SIRBE', '')).strip()
            nombre = str(row.get('Unidad Operativa', '')).strip()
            subdireccion = str(row.get('Subdirección Local', '')).strip()
            localidad = str(row.get('Localidad', '')).strip()
            
            # Si no hay código o nombre, saltar
            if not codigo or codigo == 'nan' or not nombre or nombre == 'nan':
                continue
            
            # Verificar si el jardín ya existe
            existe = Jardin.query.filter_by(codigo_sirbe=codigo).first()
            if existe:
                print(f"⏭️  Saltando {codigo} - {nombre[:30]}... (ya existe)")
                continue
            
            # Crear el jardín
            nuevo_jardin = Jardin(
                codigo_sirbe=codigo,
                nombre=nombre,
                subdireccion_local=subdireccion if subdireccion != 'nan' else '',
                localidad=localidad if localidad != 'nan' else ''
            )
            
            db.session.add(nuevo_jardin)
            agregados += 1
            
            # Mostrar progreso cada 10 jardines
            if agregados % 10 == 0:
                print(f"   📊 Procesando... {agregados} jardines agregados")
                
        except Exception as e:
            errores += 1
            print(f"❌ Error en fila {index + 2}: {e}")
    
    # Guardar todos los cambios
    db.session.commit()
    
    print("\n" + "=" * 50)
    print("📊 RESUMEN FINAL")
    print("=" * 50)
    print(f"✅ Jardines agregados: {agregados}")
    print(f"❌ Errores: {errores}")
    print(f"📚 Total en base de datos: {Jardin.query.count()}")
    print("=" * 50)

# Mostrar algunos ejemplos
with app.app_context():
    print("\n📋 ÚLTIMOS 5 JARDINES AGREGADOS:")
    for jardin in Jardin.query.order_by(Jardin.id.desc()).limit(5).all():
        print(f"   {jardin.codigo_sirbe} - {jardin.nombre[:50]}...")