@echo off
cd /d "%~dp0"
echo Instalando ferramentas...
python -m pip install -r requirements.txt pyinstaller
echo.
echo Gerando ControleHoras.exe (leva 1-2 minutos)...
python -m PyInstaller --onefile --noconsole --clean --noconfirm --name ControleHoras ^
  --hidden-import pynput.keyboard._win32 --hidden-import pynput.mouse._win32 ^
  controle_horas.py
if not exist "dist\ControleHoras.exe" (
  echo.
  echo ERRO: o .exe nao foi gerado. Veja as mensagens acima.
  pause
  exit /b 1
)
copy /y "dist\ControleHoras.exe" "ControleHoras.exe" >nul
rmdir /s /q build dist >nul 2>&1
del /q ControleHoras.spec >nul 2>&1
echo.
echo Pronto! ControleHoras.exe criado nesta pasta.
echo Copie ele para o outro PC (de preferencia junto com a planilha).
pause
