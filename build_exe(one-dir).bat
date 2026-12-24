@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion
rem ===== CarLog.exe build, ONE-DIR (PyInstaller). Run this file inside the folder that has main.py =====
rem Result: C:\DrivingLog_build\CarLog\CarLog.exe  (keep the whole CarLog folder together)
rem The build uses a CLEAN COPY of the program (C:\DrivingLog_build\src) made from main.py + config/data/core/ui,
rem exactly like "python main.py" does. Old stray copies in the project root are NOT bundled (they are listed below).
set APPNAME=CarLog
set OUTDIR=C:\DrivingLog_build
set MODE=--noconsole
rem (MODE: use --console instead of --noconsole to see error messages while testing)

cd /d "%~dp0"
if not exist main.py ( echo main.py not found in %cd% & pause & exit /b 1 )

python -m pip install --upgrade pyinstaller pywin32 pillow
if errorlevel 1 ( echo pip install failed & pause & exit /b 1 )

set STAGE=%OUTDIR%\src
if not exist "%OUTDIR%" mkdir "%OUTDIR%"
if errorlevel 1 ( echo cannot create %OUTDIR% & pause & exit /b 1 )
if exist "%STAGE%" rmdir /s /q "%STAGE%"
mkdir "%STAGE%"
copy /y main.py "%STAGE%\" >nul
if exist car.ico copy /y car.ico "%STAGE%\" >nul
for %%F in (config data core ui) do (
  if exist "%cd%\%%F" robocopy "%cd%\%%F" "%STAGE%\%%F" *.py /S /XD __pycache__ /NFL /NDL /NJH /NJS /NP >nul
)

rem root-level .py files: copy only those that do not also exist in config/data/core/ui; list the ignored (stale) ones
powershell -NoProfile -Command "$names = foreach ($d in 'config','data','core','ui') { if (Test-Path $d) { Get-ChildItem $d -Recurse -Filter *.py | Select-Object -ExpandProperty Name } }; $root = Get-ChildItem -Filter *.py | Where-Object { $_.Name -ne 'main.py' }; foreach ($f in $root) { if ($names -contains $f.Name) { Write-Host ('[IGNORED stale copy in project root] ' + $f.Name) } else { Copy-Item $f.FullName -Destination '%STAGE%' } }"

set PATHS=--paths "%STAGE%"
for %%F in (config data core ui) do (
  if exist "%STAGE%\%%F" set PATHS=!PATHS! --paths "%STAGE%\%%F"
)

set ICON=
set DATA=
if exist car.ico ( set ICON=--icon "%cd%\car.ico" & set DATA=--add-data "%cd%\car.ico;." )

python -m PyInstaller --noconfirm --clean --onedir %MODE% --name %APPNAME% %ICON% %DATA% %PATHS% ^
  --distpath "%OUTDIR%" --workpath "%OUTDIR%\work" --specpath "%OUTDIR%" ^
  --hidden-import win32com.client --hidden-import pythoncom --hidden-import pywintypes ^
  --hidden-import PIL.Image --hidden-import PIL.ImageTk ^
  "%STAGE%\main.py"
if errorlevel 1 ( echo BUILD FAILED & pause & exit /b 1 )

echo.
echo Done: %OUTDIR%\%APPNAME%\%APPNAME%.exe
pause
