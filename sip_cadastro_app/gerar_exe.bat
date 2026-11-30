@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ============================================
echo  Gerando SIP-Cadastro.exe
echo ============================================
echo.
echo [1/2] Instalando dependencias (requests, openpyxl, pyinstaller)...
py -m pip install --upgrade pip
py -m pip install -r requirements.txt pyinstaller
if errorlevel 1 goto erro
echo.
echo [2/2] Gerando o executavel...
py -m PyInstaller --noconfirm --clean --onefile --windowed --name "SIP-Cadastro" app_sip.py
if errorlevel 1 goto erro
echo.
echo Pronto! O programa esta em:  dist\SIP-Cadastro.exe
echo Copie esse arquivo para quem vai usar (nao precisa instalar Python).
pause
exit /b 0

:erro
echo.
echo Algo deu errado. Confira se o Python esta instalado (comando "py") e se ha acesso a internet.
pause
exit /b 1
