@echo off
setlocal

cd /d "C:\Users\Usuario\Desktop\Inventario App\Inventario"

REM Inicia Streamlit usando el mismo Python con el que instalaste streamlit
python -m streamlit run streamlit_app.py

pause
