@echo off
setlocal
set "PYTHONUTF8=1"
set "PYTHONPATH=%~dp0src;%PYTHONPATH%"
if exist "%~dp0.wordcli.local.cmd" call "%~dp0.wordcli.local.cmd"
if defined WORDCLI_PYTHON (
    "%WORDCLI_PYTHON%" -m wordcli %*
) else (
    python -m wordcli %*
)
exit /b %ERRORLEVEL%
