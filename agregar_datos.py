from app import app
from models import db, Jardin

with app.app_context():
    # Crear jardines de prueba
    j1 = Jardin(
        codigo_sirbe="10118",
        nombre="10118-JARDIN INFANTIL DIURNO-JS SERVITA",
        subdireccion_local="USAQUEN",
        localidad="USAQUEN"
    )
    j2 = Jardin(
        codigo_sirbe="111526",
        nombre="111526-JARDIN INFANTIL DIURNO-JS NOGAL",
        subdireccion_local="USAQUEN",
        localidad="USAQUEN"
    )
    j3 = Jardin(
        codigo_sirbe="121637",
        nombre="121637-JARDIN INFANTIL DIURNO-CASA DE LAS HADAS",
        subdireccion_local="CHAPINERO",
        localidad="CHAPINERO"
    )
    
    db.session.add(j1)
    db.session.add(j2)
    db.session.add(j3)
    db.session.commit()
    
    print("✅ Jardines agregados correctamente")
    print(f"Total de jardines: {Jardin.query.count()}")