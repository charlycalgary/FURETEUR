@echo off
cd /d "%~dp0"
echo Installation des modules (premiere fois seulement)...
python -m pip install --quiet pandas requests openpyxl
echo.
echo Recherche des contrats en cours... (10 a 30 minutes la premiere fois)
python fureteur.py
echo.
echo Termine. Le fichier Excel est dans ce dossier.
pause
