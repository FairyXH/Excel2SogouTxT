@echo off
cd /d "%~dp0"
pyinstaller --onefile -w main.py
move /Y dist\main.exe .
rd /s /q dist
rd /s /q build
del /f /q *.spec
exit