@echo off
cd /d "%~dp0"
echo Instalando bibliotecas...
python -m pip install -r requirements.txt
echo.
echo Pronto! Agora de dois cliques em iniciar.bat
pause
