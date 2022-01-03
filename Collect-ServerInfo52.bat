@echo off
setlocal

pushd "%~dp0"
openfiles > NUL 2>&1 
if not %ERRORLEVEL% == 0 (
  echo àÍî å†å¿Ç≈é¿çsÇ≥ÇÍÇΩÇΩÇﬂä«óùé“å†å¿Ç≈çƒé¿çsÇµÇ‹Ç∑ÅB
  powershell start-process \"%~f0\" -Verb runas
  goto exit
)
rem ------------------
rem PowerShell Script
rem ------------------
powershell -NoProfile -ExecutionPolicy Unrestricted  "%cd%\Collect-ServerInfo52.ps1 -Verbose"
powershell -NoProfile -ExecutionPolicy Unrestricted  "%cd%\Collect-ServerInfo52.ps1 -Verbose -Excel"
powershell -NoProfile -ExecutionPolicy Unrestricted  "%cd%\Collect-ServerInfo52.ps1 -Verbose -Html"

popd

pause
