@echo off
cd /d "%~dp0"
echo Starting Local PDF Toolbox at http://127.0.0.1:8080/
python -m http.server 8080
pause
