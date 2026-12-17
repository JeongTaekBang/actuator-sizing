@echo off
chcp 65001 > nul
rem Drop one or more filled-in input Excel files (templates\valve_input.xlsx) on this file.
rem Each is sized and <name>_datasheet.xlsx is written next to it. The input files are not changed.
rem The files are taken by their full path, so this also works when it is run from another folder.
rem The exit code is 1 when any file could not be sized (0 when all were), so another program can tell.
rem Python: runtime\python.exe next to this file (a distribution made by tools\make_dist.py), else the conda env of the development PC.
set "HERE=%~dp0"
set "PY=%HERE%runtime\python.exe"
if not exist "%PY%" set "PY=%LOCALAPPDATA%\miniconda3\envs\actuator-sizing\python.exe"
set "FAILED=0"
if "%~1"=="" goto usage
:next
if "%~1"=="" goto done
set "INPUT=%~f1"
set "FORCE="
if not exist "%~dpn1_datasheet.xlsx" goto size
choice /m "%~n1_datasheet.xlsx already exists. Overwrite it"
if errorlevel 2 goto skip
set "FORCE=--force"
:size
pushd "%HERE%"
"%PY%" -X utf8 -m sizing run "%INPUT%" %FORCE%
if errorlevel 1 set "FAILED=1"
popd
:skip
shift /1
goto next
:usage
echo Drop filled-in input Excel files on run_sizing.bat, or run:  run_sizing.bat INPUT.xlsx [INPUT2.xlsx ...]
echo A blank input file is in templates\valve_input.xlsx
:done
pause
exit /b %FAILED%
