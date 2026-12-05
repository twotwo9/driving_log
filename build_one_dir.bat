@echo off
setlocal EnableExtensions DisableDelayedExpansion
rem build_exe(one-dir): Run beside main.py. Supports root-level and config/data/core/ui module layouts.
rem Output goes to a SHORT folder (OUTROOT) because Windows fails on paths longer than 260 characters.
rem The build uses a STAGE copy: root modules first, then config/data/core/ui modules on top, so the folder copies win over stale root copies (same priority as main.py).
set "PYTHON_EXE="
set "APP_NAME=Driving Log Application"
set "OUTROOT=C:\DDL_build"
set "RC=1"
cd /d "%~dp0"
if errorlevel 1 goto :badfolder
set "PY="
if defined PYTHON_EXE set PY="%PYTHON_EXE%"
if defined PY goto :checkpython
python -c "import sys" >nul 2>nul
if not errorlevel 1 set "PY=python"
if defined PY goto :checkpython
py -3 -c "import sys" >nul 2>nul
if not errorlevel 1 set "PY=py -3"
if not defined PY goto :nopython
:checkpython
echo [1/5] Checking Python...
%PY% -c "import sys; print(sys.executable); print(sys.version); sys.exit(0 if sys.platform=='win32' else 1)"
if errorlevel 1 goto :nopython

echo [2/5] Checking project modules...
if not exist "main.py" goto :missingmain
rem Resolve module names using the same folder priority as main.py, without importing them.
%PY% -c "import sys,importlib.util; from pathlib import Path; folders=[Path(p) for p in ('config','data','core','ui') if Path(p).is_dir()]; sys.path[:0]=[str(p.resolve()) for p in folders]; names=['settings','specs','storage','excel_io','engine','ui_main','ui_report','ui_report_settings','logsheet_config','logsheet_util','logsheet_read','logsheet_out','logsheet_run','logsheet_console','report_control','report_titlebar','env_store','ui_env_tab','ui_screen','ui_paths','ui_journal','ui_fillup','ui_pin','journal_io','fillup_io']; found={n:importlib.util.find_spec(n) for n in names}; [print(('FOUND: '+n+' -> '+str(s.origin)) if s else ('MISSING MODULE: '+n+'.py')) for n,s in found.items()]; sys.exit(0 if all(found.values()) else 1)"
if errorlevel 1 goto :missingmodules
rem Notice only: same-named copies in the project root are replaced by the config/data/core/ui copies in the build (see STAGE below).
%PY% -c "from pathlib import Path; r=Path('.'); subs=[p for d in ('config','data','core','ui') if (r/d).is_dir() for p in (r/d).glob('*.py')]; dup=sorted(set(p.name for p in subs if (r/p.name).exists())); print('NOTE: stale root copies replaced by folder copies in this build: '+', '.join(dup) if dup else 'No duplicate module names in root.')"

echo [3/5] Checking dependencies...
%PY% -c "import PyInstaller,pandas,openpyxl,PIL,tkinter,win32com.client,pythoncom,pywintypes; print('PyInstaller',PyInstaller.__version__)"
if not errorlevel 1 goto :depsready
echo Required packages are missing. Install without upgrading existing packages?
choice /C YN /N /M "Install [Y/N]: "
if errorlevel 2 goto :depsfailed
%PY% -m pip install pyinstaller pandas openpyxl pillow pywin32
if errorlevel 1 goto :depsfailed
%PY% -c "import PyInstaller,pandas,openpyxl,PIL,tkinter,win32com.client,pythoncom,pywintypes"
if errorlevel 1 goto :depsfailed
:depsready
echo [4/5] Preparing icon...
set "ICONOPT="
if exist "car.ico" goto :iconready
set "ICOGEN="
if exist "make_car_icon.py" set "ICOGEN=make_car_icon.py"
if not defined ICOGEN if exist "_dev\make_car_icon.py" set "ICOGEN=_dev\make_car_icon.py"
if defined ICOGEN %PY% "%ICOGEN%"
if exist "car.ico" goto :iconready
if exist "_dev\car_fallback.ico" copy /y "_dev\car_fallback.ico" "car.ico" >nul
if not exist "car.ico" goto :noicon
:iconready
set ICONOPT=--icon "%CD%\car.ico" --add-data "%CD%\car.ico;."
goto :build
:noicon
echo WARNING: car.ico unavailable. Using default icon.
:build
echo [5/5] Building one-dir package...
echo Close the old EXE. Existing output may require replacement confirmation.
set "STAGE=%OUTROOT%\stage"
if exist "%STAGE%" rmdir /s /q "%STAGE%"
mkdir "%STAGE%"
if not exist "%STAGE%" goto :stagefailed
copy /y "*.py" "%STAGE%\" >nul
for %%D in (config data core ui) do if exist "%%D\*.py" copy /y "%%D\*.py" "%STAGE%\" >nul
if not exist "%STAGE%\main.py" goto :stagefailed
findstr /c:"add_env_tab" "%STAGE%\ui_screen.py" >nul 2>nul
if errorlevel 1 echo WARNING: ui_screen.py in the build has no environment-settings tab code. Check the config/data/core/ui folders.
if not errorlevel 1 echo OK: build uses ui_screen.py with the environment-settings tab.
%PY% -m PyInstaller -y --onedir --noconsole --clean ^
 --name "%APP_NAME%" ^
 --distpath "%OUTROOT%\dist" --workpath "%OUTROOT%\work" --specpath "%OUTROOT%" ^
 --exclude-module jedi --exclude-module parso --exclude-module IPython --exclude-module ipykernel --exclude-module ipywidgets --exclude-module notebook ^
 --paths "%STAGE%" ^
 --hidden-import PIL._tkinter_finder ^
 --hidden-import win32com.client --hidden-import pythoncom --hidden-import pywintypes ^
 --hidden-import ui_report --hidden-import ui_report_settings ^
 --hidden-import logsheet_config --hidden-import logsheet_util ^
 --hidden-import logsheet_read --hidden-import logsheet_out ^
 --hidden-import logsheet_run --hidden-import logsheet_console ^
 --hidden-import report_control --hidden-import report_titlebar ^
 --hidden-import env_store --hidden-import ui_env_tab ^
 %ICONOPT% "%STAGE%\main.py"
if errorlevel 1 goto :buildfailed
if not exist "%OUTROOT%\dist\%APP_NAME%\%APP_NAME%.exe" goto :buildfailed
set "RC=0"
echo BUILD COMPLETE: "%OUTROOT%\dist\%APP_NAME%\%APP_NAME%.exe"
echo Copy the ENTIRE application folder, including _internal if present.
echo Excel data files and templates are not bundled automatically.
echo GUI EXE has no console. For CLI run: python main.py --cli
goto :finish
:badfolder
echo ERROR: Cannot open project directory.
goto :finish
:nopython
echo ERROR: Working Windows Python not found. Set PYTHON_EXE at the top.
goto :finish
:missingmain
echo ERROR: Put this BAT beside main.py.
goto :finish
:missingmodules
echo ERROR: Module lookup failed. See MISSING MODULE above.
echo Searched: config, data, core, ui, and the project root.
echo Do not move working source files just to satisfy a build script.
goto :finish
:depsfailed
echo ERROR: Dependency check/install failed for the selected Python.
echo Read the package error above; Tcl/Tk may require repairing Python.
goto :finish
:stagefailed
echo ERROR: Could not prepare the build stage folder: %STAGE%
goto :finish
:buildfailed
echo ERROR: Build failed. Read the error above.
echo Warnings: %OUTROOT%\work\%APP_NAME%\warn-%APP_NAME%.txt
echo If the error says No such file or directory with a very long path, set OUTROOT at the top to a shorter folder.
:finish
echo.
pause
exit /b %RC%

