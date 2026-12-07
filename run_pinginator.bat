@echo off
rem Launch Pinginator without a console window.
cd /d "%~dp0"
start "" pythonw -m pinginator
