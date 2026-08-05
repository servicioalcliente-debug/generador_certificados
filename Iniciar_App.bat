@echo off
echo Instalando dependencias...
pip install -r requirements.txt
echo.
echo Iniciando el servidor...
start http://127.0.0.1:5001
python app.py
pause
