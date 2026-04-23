@echo off
setlocal

set "SCRIPT_DIR=%~dp0"
cd /d "%SCRIPT_DIR%"

set "VENV_DIR=%SCRIPT_DIR%.venv"
set "PYTHON_IN_VENV=%VENV_DIR%\Scripts\python.exe"

echo ================================
echo   CCQ - ASSEMBLAGE V5.1.1 PREMIUM
echo ================================
echo.

where py >nul 2>nul
if errorlevel 1 (
  echo [ERREUR] Le lanceur Python ^("py"^) est introuvable sur cette machine.
  pause
  exit /b 1
)

if not exist "%PYTHON_IN_VENV%" (
  echo [INFO] Creation du .venv local...
  py -m venv "%VENV_DIR%"
  if errorlevel 1 goto :error
)

echo [INFO] Installation / verification des dependances dans .venv ...
"%PYTHON_IN_VENV%" -m pip install --upgrade pip
if errorlevel 1 goto :error
"%PYTHON_IN_VENV%" -m pip install python-docx docxcompose lxml
if errorlevel 1 goto :error

if not exist sortie mkdir sortie

echo.
echo [INFO] Lancement de l'assemblage automatique...
"%PYTHON_IN_VENV%" "%SCRIPT_DIR%merge_livre_docx_v5_1_1_premium.py"
if errorlevel 1 goto :error

echo.
echo [OK] Production terminee.
echo Fichier : sortie\CCQ-Livre-v5_1_1-premium-A5.docx
pause
exit /b 0

:error
echo.
echo [ERREUR] Echec pendant la construction du livre.
pause
exit /b 1
