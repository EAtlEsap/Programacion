@echo off
title Lanzador Programador CETAP
echo Iniciando el Servidor de Planificacion Academica...
echo Por favor, no cierres esta ventana mientras uses la aplicacion.
echo.
:: Navega a la carpeta donde está tu archivo de Python (opcional si lo pones en la misma carpeta)
cd /d "%~dp0"
:: Ejecuta Streamlit en el puerto por defecto y abre el navegador automáticamente
python -m streamlit run app.py
pause