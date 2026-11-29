@echo off
rem Starts A.L.P.H.A Nexus with the local app helper (needed to open laptop apps by voice).
cd /d "%~dp0"
where py >nul 2>nul && (py -3 nexus_server.py & goto done)
where python >nul 2>nul && (python nexus_server.py & goto done)
echo Python 3 is required. Install it from python.org and tick "Add python.exe to PATH".
:done
pause
