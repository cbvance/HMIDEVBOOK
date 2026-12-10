@echo off
rem Builds the portable HMIDEVBOOK folder and zip. Run from this folder on Windows.
rem
rem   dist\HMIDEVBOOK\HMIDEVBOOK.exe          the program (keep the whole folder together)
rem   dist\HMIDEVBOOK-<version>-win64.zip     the same folder, zipped for release
rem
rem Tesseract is bundled when it is installed in C:\Program Files\Tesseract-OCR
rem (or the folder named in TESSERACT_DIR). Install it first with:
rem   choco install tesseract
rem
rem Optional settings (environment variables):
rem   PYTHON              python to use, default "py"
rem   TESSERACT_DIR       folder holding tesseract.exe
rem   REQUIRE_TESSERACT   set to 1 to stop the build when Tesseract is missing
setlocal
cd /d "%~dp0"
if not defined PYTHON set "PYTHON=py"
if not defined TESSERACT_DIR set "TESSERACT_DIR=%ProgramFiles%\Tesseract-OCR"
set "OUT=dist\HMIDEVBOOK"

%PYTHON% -m pip install -r requirements.txt pyinstaller || goto :err
%PYTHON% tests\test_hmidevbook.py || goto :err

set "VER="
for /f "tokens=2" %%v in ('%PYTHON% hmidevbook.py --version') do set "VER=%%v"
if not defined VER goto :err

%PYTHON% -m PyInstaller --noconfirm --clean --windowed --name HMIDEVBOOK hmidevbook.py || goto :err
if not exist "%OUT%\HMIDEVBOOK.exe" goto :err
copy /y USER-GUIDE.txt "%OUT%\" >nul || goto :err
copy /y LICENSE.txt "%OUT%\" >nul || goto :err

if exist "%TESSERACT_DIR%\tesseract.exe" goto :tess
if defined REQUIRE_TESSERACT goto :notess
echo.
echo NOTE: Tesseract was not found in "%TESSERACT_DIR%".
echo       The build carries on without it. Drawing-only P^&IDs will then need
echo       Tesseract installed on the computer that runs HMIDEVBOOK.
goto :zip

:tess
mkdir "%OUT%\tesseract\tessdata" || goto :err
copy /y "%TESSERACT_DIR%\tesseract.exe" "%OUT%\tesseract\" >nul || goto :err
copy /y "%TESSERACT_DIR%\*.dll" "%OUT%\tesseract\" >nul || goto :err
copy /y "%TESSERACT_DIR%\tessdata\eng.traineddata" "%OUT%\tesseract\tessdata\" >nul || goto :err
copy /y third_party\tesseract\LICENSE.txt "%OUT%\tesseract\" >nul || goto :err
copy /y third_party\tesseract\NOTICE.txt "%OUT%\tesseract\" >nul || goto :err
"%OUT%\tesseract\tesseract.exe" --version || goto :err

:zip
if exist "dist\HMIDEVBOOK-%VER%-win64.zip" del "dist\HMIDEVBOOK-%VER%-win64.zip"
%PYTHON% -c "import shutil; shutil.make_archive(r'dist\HMIDEVBOOK-%VER%-win64', 'zip', r'dist\HMIDEVBOOK')" || goto :err
echo.
echo Built: %OUT%\HMIDEVBOOK.exe
echo Zip:   dist\HMIDEVBOOK-%VER%-win64.zip
exit /b 0

:notess
echo Tesseract was not found in "%TESSERACT_DIR%" and REQUIRE_TESSERACT is set.
:err
echo BUILD STOPPED
exit /b 1
