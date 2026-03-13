@echo off
cd /d "%~dp0"

echo ============================================================
echo  KindleSync
echo ============================================================
echo.

py sync.py %*

echo.
if %ERRORLEVEL% == 0 (
    echo Done.
) else (
    echo Finished with errors. Check the output above.
)

echo.
pause
