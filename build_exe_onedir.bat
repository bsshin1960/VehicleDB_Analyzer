@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"

echo ============================================================
echo  DataToChart.exe 폴더 배포형(OneDir) 빌드
echo  - 실행 파일(.exe) 자체 크기가 매우 작고 초기 실행이 빠름
echo  - 같은 폴더의 _internal 폴더와 함께 있어야 실행 가능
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

echo [빌드 시작] 기존 소스 폴더(DataToChart\)와 충돌하지 않도록 dist_onedir\DataToChart\ 에 생성합니다.
"%PY_CMD%" -m PyInstaller --noconfirm --clean --onedir --windowed ^
  --name DataToChart ^
  --distpath dist_onedir ^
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
  "DataToChart\blf_gui_app.py"

if errorlevel 1 (
  echo.
  echo [오류] DataToChart.exe (OneDir) 빌드에 실패했습니다.
  pause
  exit /b 1
)

if exist build_onedir rmdir /s /q build_onedir

echo.
echo ============================================================
echo  빌드 완료: %~dp0dist_onedir\DataToChart\DataToChart.exe
echo  (dist_onedir\DataToChart 폴더 전체를 함께 복사해야 실행됩니다.)
echo ============================================================
pause
