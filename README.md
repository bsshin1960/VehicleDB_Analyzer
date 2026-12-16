# 차량 평가 데이터 분석기 (`VehicleDB_Analyzer`)

VSB → BLF → CSV 변환 및 선택 시그널 엑셀 차트·통계 요약·연료비/CO₂ 분석을 수행하는 Windows 데스크톱 프로그램입니다.  
이 폴더 단독으로 실행 및 EXE 빌드가 가능합니다.

## 구성

- `blf_gui_app.py`: VSB → BLF → CSV 변환 및 엑셀 차트·통계 요약·연료비/CO₂ 분석기 메인 소스 (PyQt6 + python-can + cantools)
- `CSV 항목 이름 변경.xlsx`: CSV 시그널 한글 표시명 매핑 및 기본 핵심 항목 기준 파일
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

## 클라우드 연동 (`Cloud Explorer`)

- 1단계 `[파일 병합]` 오른쪽의 **`클라우드`** 버튼을 누르면 `CloudExplorer.exe`가 실행됩니다(이미 트레이 대기 중이면 0.1초 만에 즉시 복원).
- `Cloud Explorer` 우측에서 폴더·파일(`.vsb` / `.blf`)을 선택한 뒤 **`✔ 선택`** 버튼을 누르면 입력창에 자동 입력되며, 이후 **`파일 병합` → `① VSB→BLF` → `② BLF→CSV` → `③ 차트 그리기` → `통계 요약 시트 저장`** 결과가 모두 **원본과 동일한 구글 드라이브 폴더에 자동 저장**됩니다.
- `Cloud Explorer`는 하루 1회 승인 사용자 이름 인증이 필요하며, `X` 닫기 시 작업표시줄 우측 하단 트레이에 대기합니다(완전 종료: 트레이 아이콘 우클릭 → `완전 종료`).

<!-- [외부 배포 시 삭제 가능: 관리자 전용 보안/단축키 안내] -->
## 🔒 관리자 전용 비밀 가이드 (외부 배포 시 삭제)

- **비밀 단축키** (화면 및 트레이 메뉴에 일절 표시되지 않음):
  - `Ctrl + Shift + L`: 관리자(`신보성`) 로그인 상태에서만 **관리자 창**(`📋 접속 로그` / `👥 승인 사용자 관리`) 열기 (일반 사용자가 눌러도 무반응)
  - `Ctrl + Shift + U`: **사용자 전환** 창 열기
- **초기 기본 승인 사용자 (7명)**: `신보성`(관리자·삭제 불가), `이재능`, `남봉현`, `남달우`, `박진우`, `김종헌`, `나종성` (`Ctrl + Shift + L` → `승인 사용자 관리` 탭에서 재빌드 없이 추가·삭제 가능)
- **암호화 저장 파일** (`%LOCALAPPDATA%\CloudExplorer\`):
  - `access_audit.log.enc` (Fernet 암호화 접속·작업 로그, 관리자만 복호화 열람/CSV 내보내기 가능)
  - `allowed_users.enc` (Fernet 암호화 승인 사용자 목록)
  - `auth_session.json` (당일 1회 인증 세션, HMAC-SHA256 서명)
