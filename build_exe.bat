@echo off
rem Build dist\Pinginator.exe and dist\Pinginator-<version>.zip
rem Needs Python on this PC (only for building; the .exe itself does not need Python).
setlocal
cd /d "%~dp0"

if not exist "build\venv\Scripts\python.exe" (
    echo Creating build environment in build\venv ...
    python -m venv build\venv || goto :fail
)
echo Installing build tools ...
build\venv\Scripts\python.exe -m pip install --quiet --disable-pip-version-check -r packaging\requirements-build.txt || goto :fail

if not exist "packaging\pinginator.ico" (
    build\venv\Scripts\python.exe packaging\make_icon.py || goto :fail
)

echo Building ...
build\venv\Scripts\python.exe packaging\build.py || goto :fail
echo.
echo Done.
exit /b 0

:fail
echo.
echo Build FAILED - see the messages above.
exit /b 1
