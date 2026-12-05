@echo off
setlocal
cd /d "%~dp0"
title exe 만들기

rem ===================================================================
rem  build_exe.bat - main.py 와 같은 폴더의 프로그램을 exe 한 개로 묶는다. (PyInstaller)
rem  사용법: 이 파일을 main.py 가 있는 폴더에 두고 더블클릭 (또는 명령 프롬프트에서 build_exe.bat)
rem  결과  : dist 폴더와 이 폴더에 EXE_NAME 이름의 exe 가 만들어진다.
rem  아래 [설정] 값만 필요할 때 고친다.
rem ===================================================================

rem ---- [설정] ----
set "EXE_NAME=DrivingLog"
set "ENTRY=main.py"
set "ICON=car.ico"
rem  WINDOW_MODE : --noconsole = 검은 창 없이 실행 / --console = 검은 창(오류 문구 확인용)을 함께 띄움
set "WINDOW_MODE=--noconsole"
rem ----------------

echo ==================================================
echo   exe 만들기 : %EXE_NAME%.exe
echo ==================================================

if not exist "%ENTRY%" goto no_entry

rem ---- 1. 파이썬 찾기 ----
set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY where python >nul 2>nul && set "PY=python"
if not defined PY goto no_python
echo [1/5] 파이썬: %PY%

rem ---- 2. 필요한 패키지 확인 (없으면 설치) ----
echo [2/5] 필요한 패키지 확인
set "FAIL="
call :need PyInstaller pyinstaller
call :need win32com pywin32
call :need PIL pillow
call :need openpyxl openpyxl
call :need pandas pandas
if defined FAIL goto pip_fail

rem ---- 3. 아이콘 ----
echo [3/5] 아이콘 확인
set "ICON_ARGS="
if exist "%ICON%" goto icon_ok
if exist make_car_icon.py %PY% make_car_icon.py
if exist "%ICON%" goto icon_ok
echo     %ICON% 이 없어 기본 아이콘으로 만듭니다.
goto step4
:icon_ok
set ICON_ARGS=--icon "%ICON%" --add-data "%ICON%;."
echo     아이콘: %ICON%

rem ---- 4. 이전 결과 정리 ----
:step4
echo [4/5] 이전 결과 정리
if exist "dist\%EXE_NAME%.exe" del /q "dist\%EXE_NAME%.exe"
if exist "dist\%EXE_NAME%.exe" goto exe_locked
if exist build rmdir /s /q build

rem ---- 5. 만들기 ----
echo [5/5] exe 만드는 중입니다. 몇 분 걸릴 수 있습니다.
%PY% -m PyInstaller --noconfirm --clean --onefile %WINDOW_MODE% --name "%EXE_NAME%" %ICON_ARGS% ^
  --hidden-import win32timezone --hidden-import win32com.client --hidden-import pythoncom --hidden-import pywintypes ^
  --hidden-import ui_journal --hidden-import journal_io --hidden-import fillup_io --hidden-import ui_fillup ^
  "%ENTRY%"
if errorlevel 1 goto build_fail
if not exist "dist\%EXE_NAME%.exe" goto build_fail

copy /y "dist\%EXE_NAME%.exe" "%~dp0%EXE_NAME%.exe" >nul
if errorlevel 1 goto copy_fail

echo.
echo ==================================================
echo   완료: %~dp0%EXE_NAME%.exe
echo   (같은 파일이 dist 폴더에도 있습니다)
echo   처음 한 번은 exe 를 실행해서 화면과 엑셀 저장이 되는지 확인하세요.
echo ==================================================
goto done

:no_entry
echo [오류] %ENTRY% 가 없습니다. 이 파일을 main.py 가 있는 폴더에 두고 다시 실행하세요.
goto done

:no_python
echo [오류] 파이썬을 찾지 못했습니다. https://www.python.org 에서 파이썬을 설치하고
echo        설치할 때 "Add python.exe to PATH" 를 체크한 뒤 다시 실행하세요.
goto done

:pip_fail
echo [오류] 패키지를 설치하지 못했습니다. 인터넷 연결을 확인한 뒤 다시 실행하세요.
goto done

:exe_locked
echo [오류] dist\%EXE_NAME%.exe 를 지울 수 없습니다. 실행 중이면 프로그램을 닫고 다시 실행하세요.
goto done

:build_fail
echo.
echo [오류] exe 를 만들지 못했습니다. 위 메시지를 확인하세요.
goto done

:copy_fail
echo.
echo [안내] exe 는 만들어졌지만 이 폴더로 복사하지 못했습니다. (같은 이름의 exe 가 실행 중일 수 있습니다)
echo        dist\%EXE_NAME%.exe 를 직접 복사해서 쓰세요.
goto done

:need
%PY% -c "import %~1" >nul 2>nul
if not errorlevel 1 exit /b 0
echo     %~2 설치 중...
%PY% -m pip install %~2
if errorlevel 1 set "FAIL=1"
exit /b 0

:done
echo.
pause
endlocal
