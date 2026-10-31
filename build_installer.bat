@echo off
setlocal
cd /d "%~dp0"
title Creation de l'installateur Docx vers PDF

echo.
echo === 1/3  Installation des dependances Python ===
python -m pip install -r requirements.txt pyinstaller
if errorlevel 1 goto :err

echo.
echo === 2/3  Creation de l'application (PyInstaller) ===
python -m PyInstaller --noconfirm --clean --onedir --windowed --name DocxToPDF ^
  --icon icon.ico --add-data "icon.ico;." ^
  --hidden-import win32com.client --hidden-import pythoncom ^
  --collect-all customtkinter --collect-all tkinterdnd2 ^
  DocxToPDF.py
if errorlevel 1 goto :err

echo.
echo === 3/3  Creation de l'installateur (Inno Setup) ===
call :find_iscc
if not defined ISCC (
  echo Inno Setup est introuvable, installation automatique via winget...
  winget install -e --id JRSoftware.InnoSetup --accept-package-agreements --accept-source-agreements
  call :find_iscc
)
if not defined ISCC (
  echo.
  echo Installez Inno Setup 6 : https://jrsoftware.org/isdl.php  puis relancez ce script.
  goto :err
)
"%ISCC%" installer.iss
if errorlevel 1 goto :err

echo.
echo ============================================================
echo  Termine !  Votre installateur :
echo  %~dp0installer_output\DocxToPDF_Setup.exe
echo ============================================================
explorer "%~dp0installer_output"
pause
exit /b 0

:find_iscc
set "ISCC="
if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if exist "%ProgramFiles%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles%\Inno Setup 6\ISCC.exe"
if exist "%LocalAppData%\Programs\Inno Setup 6\ISCC.exe" set "ISCC=%LocalAppData%\Programs\Inno Setup 6\ISCC.exe"
exit /b 0

:err
echo.
echo *** Une erreur est survenue, voir les messages ci-dessus. ***
pause
exit /b 1
