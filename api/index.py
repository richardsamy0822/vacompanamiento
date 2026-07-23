import sys
import os

# Agregar la ruta del proyecto al PATH de Python
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

# Importar la aplicación Flask original
from app import app as application

# Vercel necesita que se exporte 'app'
app = application