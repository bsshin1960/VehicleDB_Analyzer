# 차량 평가 데이터 분석기 (`VehicleDB_Analyzer`)

VSB → BLF → CSV 변환 및 선택 시그널 엑셀 차트·통계 요약·연료비/CO₂ 분석을 수행하는 Windows 데스크톱 프로그램입니다.  
이 폴더 단독으로 실행 및 EXE 빌드가 가능합니다.

## 구성

- `blf_gui_app.py`: VSB → BLF → CSV 변환 및 엑셀 차트·통계 요약·연료비/CO₂ 분석기 메인 소스 (PyQt6 + python-can + cantools)
- `CSV 이름 변경.xlsx`: CSV 시그널 한글 표시명 매핑 및 기본 핵심 항목 기준 파일
- `핵심항목/`: 사용자 지정 핵심 시그널 프리셋 저장 폴더 (`.json` / `.txt`)
- `requirements.txt`: Python 필수 패키지 목록
- `build_exe_onedir.bat`: 폴더 배포형 실행 파일 빌드 (`Create_onedir\VehicleDB_Analyzer.exe`)
- `build_exe_onefile.bat`: 단일 실행 파일 빌드 (`Create_onefile\VehicleDB_Analyzer.exe`)
- `프로그램 사용 설명서.pdf` / `프로그램 사용 설명서.html`: 사용 설명서

## 설치 및 실행 (Python 3.10+)

1. 필수 패키지 설치 (최초 1회):
   ```bat
   pip install -r requirements.txt
   ```
2. 프로그램 실행:
   ```bat
   python blf_gui_app.py
   ```

## EXE 실행 파일 빌드

- **폴더 배포형 (`Create_onedir\VehicleDB_Analyzer.exe`, 초기 실행 빠름)**:
  `build_exe_onedir.bat` 실행
- **단일 파일형 (`Create_onefile\VehicleDB_Analyzer.exe`, 파일 1개 배포)**:
  `build_exe_onefile.bat` 실행
