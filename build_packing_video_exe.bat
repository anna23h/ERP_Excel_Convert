@echo off
setlocal
REM ============================================
REM Build PackingVideo (packing desk recorder) into dist\PackingVideo\ + zip,
REM with Python runtime and ffmpeg.exe bundled. Needs ffmpeg on PATH:
REM   winget install Gyan.FFmpeg
REM Keep this .bat ASCII-only (Chinese breaks on GBK consoles).
REM ============================================
cd /d "%~dp0"

set "PY="
py -3 --version >nul 2>&1 && set "PY=py -3"
if not defined PY ( python --version >nul 2>&1 && set "PY=python" )
if not defined PY (
  echo Python 3 not found. Install it from https://www.python.org/downloads/
  goto end
)
echo Using Python: %PY%

%PY% -m pip install -r requirements-dev.txt
if errorlevel 1 goto fail

%PY% packing_video\build_exe.py %*
if errorlevel 1 goto fail
goto end

:fail
echo.
echo Build failed. Read the error lines ABOVE this message.

:end
echo.
pause
endlocal
