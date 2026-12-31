@echo off
setlocal
set "PYTHONUTF8=1"
set "PYTHONPATH=%~dp0src;%PYTHONPATH%"
if not defined EXCELCLI_PYTHON if exist "%~dp0.excelcli.local.cmd" call "%~dp0.excelcli.local.cmd"
if not defined EXCELCLI_PYTHON set "EXCELCLI_PYTHON=python"
"%EXCELCLI_PYTHON%" -B -m excelcli %*
exit /b %ERRORLEVEL%
