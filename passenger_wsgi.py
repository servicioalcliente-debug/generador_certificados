import os
import sys

# Añade el directorio actual al path de Python
sys.path.insert(0, os.path.dirname(__file__))

# Importa la aplicación Flask desde app.py
from app import app as application
