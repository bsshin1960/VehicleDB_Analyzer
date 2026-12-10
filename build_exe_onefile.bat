@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"

echo ============================================================
echo  DataToChart.exe 단일 파일(OneFile) 빌드
echo  - 실행 파일 1개(DataToChart.exe)만으로 단독 실행 가능
echo  - 관련 라이브러리가 내장되어 파일 크기가 큼 (~92 MB)
echo ============================================================
echo.

set "PY_CMD="
where python >nul 2>nul
if not errorlevel 1 (
  python -c "import sys" >nul 2>nul
  if not errorlevel 1 set "PY_CMD=python"
)
if "%PY_CMD%"=="" (
  where py >nul 2>nul
  if not errorlevel 1 set "PY_CMD=py"
)
if "%PY_CMD%"=="" (
  echo [오류] Python을 찾을 수 없습니다. 먼저 Python을 설치해 주세요.
  pause
  exit /b 1
)

"%PY_CMD%" -m PyInstaller --version >nul 2>nul
if errorlevel 1 (
  echo PyInstaller가 설치되어 있지 않아 자동 설치합니다...
  "%PY_CMD%" -m pip install pyinstaller
  if errorlevel 1 (
    echo [오류] PyInstaller 설치에 실패했습니다.
    pause
    exit /b 1
  )
)

echo [빌드 시작] 실행 중인 DataToChart.exe가 있다면 먼저 닫아 주세요.
"%PY_CMD%" -m PyInstaller --noconfirm --clean --onefile --windowed ^
  --name DataToChart ^
  --distpath . ^
  --workpath build_onefile ^
  --specpath build_onefile ^
  --exclude-module PySide6 ^
  --exclude-module shiboken6 ^
  --exclude-module torch ^
  --exclude-module scipy ^
  --exclude-module numba ^
  --exclude-module llvmlite ^
  --exclude-module IPython ^
  --exclude-module jupyter ^
  --exclude-module pytest ^
  "DataToChart\blf_gui_app.py"

if errorlevel 1 (
  echo.
  echo [오류] DataToChart.exe (OneFile) 빌드에 실패했습니다.
  pause
  exit /b 1
)

if exist build_onefile rmdir /s /q build_onefile

echo.
echo ============================================================
echo  빌드 완료: %~dp0DataToChart.exe
echo  (이 파일 1개만 있으면 다른 PC에서도 단독 실행 가능합니다.)
echo ============================================================
pause
