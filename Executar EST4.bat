@echo off
chcp 65001 >nul
setlocal
pushd "%~dp0"
title EST4 - Extracao de Falhas

where py >nul 2>&1
if %errorlevel%==0 (
    py -3 "%~dp0EST4_Extrator.py" %*
    goto fim
)

where python >nul 2>&1
if %errorlevel%==0 (
    python "%~dp0EST4_Extrator.py" %*
    goto fim
)

echo.
echo ============================================================
echo PYTHON NAO ENCONTRADO NESTE COMPUTADOR
echo ============================================================
echo.
echo Esta versao ainda precisa do Python 3 instalado.
echo Quando empacotarmos como EXE, essa instalacao deixara de ser necessaria.
echo.

:fim
echo.
pause
popd
endlocal
