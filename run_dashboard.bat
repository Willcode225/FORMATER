@echo off
setlocal

cd /d "%~dp0"

echo ==========================================
echo  ExcelFlow Dashboard - Demarrage
echo ==========================================
echo.

where python >nul 2>nul
if %errorlevel% neq 0 (
  echo [ERREUR] Python n'est pas detecte dans le PATH.
  echo Installe Python puis relance ce script.
  pause
  exit /b 1
)

echo [1/2] Installation / verification des dependances...
python -m pip install -r requirements.txt
if %errorlevel% neq 0 (
  echo [ERREUR] Echec pendant l'installation des dependances.
  pause
  exit /b 1
)

echo.
echo [2/2] Lancement du dashboard Streamlit...
python -m streamlit run app.py

echo.
echo Le dashboard est arrete.
pause

