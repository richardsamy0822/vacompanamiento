import os

class Config:
    SECRET_KEY = os.environ.get('SECRET_KEY') or 'clave-secreta-12345'
    
    # Usar PostgreSQL de Neon.tech
    DATABASE_URL = os.environ.get('DATABASE_URL')
    
    # Si no está definida, usar SQLite (para desarrollo local)
    if DATABASE_URL:
        SQLALCHEMY_DATABASE_URI = DATABASE_URL
    else:
        SQLALCHEMY_DATABASE_URI = 'sqlite:///data/vacompanamiento.db'
    
    SQLALCHEMY_TRACK_MODIFICATIONS = False
    SQLALCHEMY_ENGINE_OPTIONS = {
        "pool_size": 5,
        "pool_recycle": 60,
        "pool_pre_ping": True,
    }