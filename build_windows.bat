@echo off
REM Gera o programa (pasta dist\PD7Lab_ExtractorPDF) e, se o Inno Setup 6
REM estiver instalado, o instalador em dist\.

echo ====================================
echo Gerando o programa para Windows...
echo ====================================
echo.

if not exist "venv" (
    echo Criando ambiente virtual...
    python -m venv venv
)
call venv\Scripts\activate.bat

echo Instalando dependencias...
python -m pip install --upgrade pip
pip install -r requirements.txt -r requirements-dev.txt

echo Rodando os testes...
python -m pytest -q tests
if errorlevel 1 (
    echo Testes falharam. Build cancelado.
    goto fim
)

echo Gerando a pasta do programa...
pyinstaller --noconfirm build_windows.spec
if errorlevel 1 goto fim

for /f %%v in ('python -c "from extrator.config import VERSAO; print(VERSAO)"') do set VERSAO=%%v

set ISCC="%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if exist %ISCC% (
    echo Gerando o instalador %VERSAO%...
    %ISCC% /DAppVersion=%VERSAO% installer.iss
    echo.
    echo Instalador: dist\PD7Lab_Extrator_Instalador_%VERSAO%.exe
) else (
    echo Inno Setup 6 nao encontrado: instalador nao gerado.
    echo Baixe em https://jrsoftware.org/isinfo.php
    echo Programa sem instalador: dist\PD7Lab_ExtractorPDF\PD7Lab_ExtractorPDF.exe
)

:fim
call venv\Scripts\deactivate.bat
echo.
pause
