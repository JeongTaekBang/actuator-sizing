@echo off
chcp 65001 > nul
rem NOAH MA/MS + Sambo gearbox sizing screen - http://localhost:8510 (close this window to stop)
rem Python: runtime\python.exe next to this file (a distribution made by tools\make_dist.py), else the conda env of the development PC.
cd /d "%~dp0"
set "PY=%~dp0runtime\python.exe"
if not exist "%PY%" set "PY=%LOCALAPPDATA%\miniconda3\envs\actuator-sizing\python.exe"
"%PY%" -X utf8 main.py
pause
