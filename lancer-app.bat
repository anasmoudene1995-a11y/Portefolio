@echo off
echo Demarrage de Portefolio sur http://localhost:8080 ...
start "" http://localhost:8080
powershell -ExecutionPolicy Bypass -File "%~dp0serve.ps1" -Port 8080
