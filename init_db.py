from app import app
from models import db, Jardin
import os

# Crear la carpeta data si no existe
if not os.path.exists('data'):
    os.makedirs('data')
    print("📁 Carpeta data creada")

with app.app_context():
    # Crear todas las tablas
    db.create_all()
    print("✅ Base de datos creada")
    
    # Verificar si ya hay jardines
    if Jardin.query.count() == 0:
        print("📊 Agregando jardines de prueba...")
        
        jardines = [
            Jardin(
                codigo_sirbe="10118",
                nombre="10118-JARDIN INFANTIL DIURNO-JS SERVITA",
                subdireccion_local="USAQUEN",
                localidad="USAQUEN"
            ),
            Jardin(
                codigo_sirbe="111526",
                nombre="111526-JARDIN INFANTIL DIURNO-JS NOGAL",
                subdireccion_local="USAQUEN",
                localidad="USAQUEN"
            ),
            Jardin(
                codigo_sirbe="121637",
                nombre="121637-JARDIN INFANTIL DIURNO-CASA DE LAS HADAS",
                subdireccion_local="CHAPINERO",
                localidad="CHAPINERO"
            )
        ]
        
        for j in jardines:
            db.session.add(j)
        
        db.session.commit()
        print(f"✅ {Jardin.query.count()} jardines agregados correctamente")
    else:
        print(f"✅ Ya existen {Jardin.query.count()} jardines en la base de datos")