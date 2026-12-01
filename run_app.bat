@echo off
chcp 65001 > nul
rem NOAH MA/MS + Sambo gearbox sizing screen - http://localhost:8510 (close this window to stop)
cd /d "%~dp0"
"%LOCALAPPDATA%\miniconda3\envs\actuator-sizing\python.exe" -X utf8 main.py
pause
