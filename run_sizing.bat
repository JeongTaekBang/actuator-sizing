@echo off
chcp 65001 > nul
rem Drop a filled-in input Excel file (templates\sst_batch_input.xlsx) on this file.
rem It is sized and <name>_datasheet.xlsx is written next to it. The input file is not changed.
cd /d "%~dp0"
set "PY=%LOCALAPPDATA%\miniconda3\envs\actuator-sizing\python.exe"
if "%~1"=="" goto usage
set "FORCE="
if not exist "%~dpn1_datasheet.xlsx" goto size
choice /m "%~n1_datasheet.xlsx already exists. Overwrite it"
if errorlevel 2 goto done
set "FORCE=--force"
:size
"%PY%" -X utf8 -m sizing run "%~1" %FORCE%
goto done
:usage
echo Drop a filled-in input Excel file on run_sizing.bat, or run:  run_sizing.bat INPUT.xlsx
echo A blank input file is in templates\sst_batch_input.xlsx
:done
pause
