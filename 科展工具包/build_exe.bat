@echo off
cd /d "%~dp0"
echo ===== Build exe (PyInstaller) =====
echo.
echo   1 = Folder version (faster start, recommended)
echo   2 = Single exe version (-F, slower start)
echo.
set /p MODE=Choose 1 or 2 and press Enter: 
set OPT=
rem Icon: if app.ico sits next to this file, it is used for the exe AND bundled for the window icon.
set ICONFILE=app.ico
set ICONOPT=
if exist "%ICONFILE%" set ICONOPT=--icon "%ICONFILE%" --add-data "%ICONFILE%;."
if "%MODE%"=="2" set OPT=--onefile
echo.
echo [1/2] Installing / updating PyInstaller
python -m pip install --upgrade pyinstaller
if errorlevel 1 goto fail
echo.
echo [2/2] Building. The first time takes a while, please wait.
python -m PyInstaller --noconfirm --clean --windowed %OPT% --name ScienceFairTool --collect-submodules modes --collect-submodules startup --collect-data sv_ttk --collect-all plotly %ICONOPT% main.py
if errorlevel 1 goto fail
echo.
if "%MODE%"=="2" (
  echo Done. Your exe is dist\ScienceFairTool.exe
) else (
  echo Done. Copy the WHOLE folder dist\ScienceFairTool to another PC and run ScienceFairTool.exe
)
pause
exit /b 0
:fail
echo.
echo Build failed. Please copy the error messages above and send them to Claude.
pause
exit /b 1
