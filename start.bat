@echo off
setlocal
cd /d "%~dp0"
set "PYTHONHOME="
set "PYTHONPATH="
set "VENV=%USERPROFILE%\.portfolio-chatbot-venv"
set "PY=%VENV%\Scripts\python.exe"
set "DONE=%VENV%\installed.txt"

rem Fast start: packages are already installed and the list has not changed
if not exist "%PY%" goto prepare
fc /b requirements.txt "%DONE%" >nul 2>&1
if not errorlevel 1 goto run

:prepare
call :check
if not errorlevel 1 goto install

echo Preparing Python. This can take a minute, please do not close this window...
call :make py -3
if not errorlevel 1 goto install
call :make python
if not errorlevel 1 goto install
call :make_uv
if not errorlevel 1 goto install

echo.
echo Could not prepare Python. Installed versions:
py -0p
where python
echo Install Python from https://www.python.org/downloads/ and run this file again.
pause
exit /b 1

:install
echo Installing packages, only needed the first time...
"%PY%" -m pip install -q --disable-pip-version-check -r requirements.txt
if errorlevel 1 (
  echo.
  echo Package installation failed. The reason is in the lines above.
  pause
  exit /b 1
)
copy /y requirements.txt "%DONE%" >nul

:run
echo Starting...
"%PY%" app.py --open
if %errorlevel%==1 del "%DONE%" >nul 2>&1
pause
exit /b 0

:check
if not exist "%PY%" exit /b 1
"%PY%" -m pip --version >nul 2>&1
exit /b %errorlevel%

:make
%* --version >nul 2>&1
if errorlevel 1 exit /b 1
if exist "%VENV%" rmdir /s /q "%VENV%"
%* -m venv "%VENV%"
call :check
if not errorlevel 1 exit /b 0
if not exist "%PY%" exit /b 1
"%PY%" -m ensurepip --default-pip
call :check
exit /b %errorlevel%

:make_uv
where uv >nul 2>&1
if errorlevel 1 exit /b 1
if exist "%VENV%" rmdir /s /q "%VENV%"
uv venv --seed --python 3.12 "%VENV%"
call :check
exit /b %errorlevel%
