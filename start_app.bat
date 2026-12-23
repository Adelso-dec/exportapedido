@echo off
setlocal enabledelayedexpansion
cd /d "%~dp0"

rem Procura o executavel na pasta dist_v* mais recente (ordenado por nome,
rem entao vX.Y.Z precisa manter o padrao de versionamento por extenso, ex.
rem dist_v1.1.0 vem depois de dist_v1.0.1).
set "EXE_NOME="
for /f "delims=" %%D in ('dir /b /ad /o-n "dist_v*" 2^>nul') do (
    if not defined EXE_NOME (
        for /f "delims=" %%F in ('dir /s /b "%%D\*.exe" 2^>nul') do (
            if not defined EXE_NOME set "EXE_NOME=%%F"
        )
    )
)

if defined EXE_NOME (
    echo Iniciando aplicativo Exporta Pedido...
    echo Executavel: !EXE_NOME!
    "!EXE_NOME!"
    goto :fim
)

if exist "dist\web_app\web_app.exe" (
    echo Iniciando aplicativo Exporta Pedido...
    cd dist\web_app
    web_app.exe
    goto :fim
)

if exist "dist_new\web_app\web_app.exe" (
    echo Iniciando aplicativo Exporta Pedido...
    cd dist_new\web_app
    web_app.exe
    goto :fim
)

echo Executavel nao encontrado em nenhuma pasta dist_v*, dist ou dist_new.
echo.
echo Voce pode executar o projeto pela fonte com:
echo     python web_app.py
echo.
pause

:fim
