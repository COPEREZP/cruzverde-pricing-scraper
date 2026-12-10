@echo off
REM Ejecuta el scraper de Cruz Verde. Este archivo es el que corre el Programador de tareas a las 20:30.
REM Si usas Anaconda, cambia "python" por la ruta completa de tu python.exe
REM (la obtienes escribiendo "where python" en Anaconda Prompt), por ejemplo:
REM set PYTHON_EXE=C:\Users\const\anaconda3\python.exe

set PYTHON_EXE=python

cd /d "%~dp0"
"%PYTHON_EXE%" cruzverde_scraper.py
