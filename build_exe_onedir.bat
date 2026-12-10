@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"

echo ============================================================
echo  VehicleDB_Analyzer.exe 폴더 배포형 [OneDir] 빌드
echo  - 출력 폴더: Create_onedir\VehicleDB_Analyzer.exe + _internal
echo  - 실행 파일 크기가 작고 초기 실행 속도가 빠름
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

echo [빌드 시작] 실행 중인 VehicleDB_Analyzer.exe가 있다면 먼저 닫아 주세요.
if exist build_onedir_dist rmdir /s /q build_onedir_dist

"%PY_CMD%" -m PyInstaller --noconfirm --clean --onedir --windowed ^
  --name VehicleDB_Analyzer ^
  --distpath build_onedir_dist ^
  --workpath build_onedir ^
  --specpath build_onedir ^
  --exclude-module PySide6 ^
  --exclude-module shiboken6 ^
  --exclude-module torch ^
  --exclude-module scipy ^
  --exclude-module numba ^
  --exclude-module llvmlite ^
  --exclude-module IPython ^
  --exclude-module jupyter ^
  --exclude-module pytest ^
  "blf_gui_app.py"

if errorlevel 1 (
  echo.
  echo [오류] VehicleDB_Analyzer.exe [OneDir] 빌드에 실패했습니다.
  pause
  exit /b 1
)

if exist Create_onedir rmdir /s /q Create_onedir
move "build_onedir_dist\VehicleDB_Analyzer" "Create_onedir" >nul
if exist build_onedir_dist rmdir /s /q build_onedir_dist
if exist build_onedir rmdir /s /q build_onedir

echo.
echo ============================================================
echo  빌드 완료: %~dp0Create_onedir\VehicleDB_Analyzer.exe
echo  [Create_onedir 폴더의 VehicleDB_Analyzer.exe 와 _internal 을 함께 보관하세요.]
echo ============================================================
pause
