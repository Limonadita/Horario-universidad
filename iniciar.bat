@echo off
cd /d "%~dp0"
echo Instalando lo necesario (solo tarda la primera vez)...
python -m pip install -r requirements.txt
echo Abriendo la app en tu navegador...
python -m streamlit run app.py
pause
