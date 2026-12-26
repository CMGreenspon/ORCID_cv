@echo off
setlocal

REM Run from the repo folder so "import orcid_cv" resolves
cd /d "%~dp0"

call "%LOCALAPPDATA%\miniforge3\Scripts\activate.bat" orcid_cv
if errorlevel 1 (
    echo Failed to activate conda environment "orcid_cv".
    pause
    exit /b 1
)

REM Any arguments (e.g. --mode papers) are passed through to my_cv.py
python my_cv.py %*
set EXITCODE=%ERRORLEVEL%

if not %EXITCODE%==0 (
    echo.
    echo my_cv.py exited with error code %EXITCODE%.
    pause
)

endlocal & exit /b %EXITCODE%
