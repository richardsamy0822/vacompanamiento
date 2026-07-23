#!/bin/bash

# Crear la carpeta data si no existe
mkdir -p data

# Inicializar la base de datos con datos de prueba
python init_db.py

# Iniciar la aplicación con Gunicorn
gunicorn app:app