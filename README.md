# 차량 평가 데이터 분석기 (`VehicleDB_Analyzer` V0.5)

VSB → BLF → CSV 변환(전력·전력량 자동 계산 포함) 및 선택 시그널 엑셀 차트·통계 요약·연료비/CO₂ 분석, 구글 드라이브(`Cloud Explorer`) 연동을 지원하는 Windows 데스크톱 프로그램입니다.  
이 폴더 단독은 물론, 상위 폴더(`VehicleDB` · `VehicleDB_Analyzer` 폴더 옆)에서 실행해도 자동으로 경로를 탐색해 동작합니다.

## 구성

- `blf_gui_app.py`: 메인 GUI 소스 (PyQt6 + python-can + cantools + openpyxl + matplotlib)
- `CSV 항목 이름 변경.xlsx`: CSV 시그널 한글 표시명 매핑 및 **★기본핵심항목 (31개)** 기준 파일
  - 기존 29개(PTO상태~UI 충전에러) + **30번 `전력[W]`** (`V×A`) + **31번 `전력량[Wh]`** (`∑V×A×Δh`)
- `핵심항목/`: 사용자 지정 핵심 시그널 프리셋 저장 폴더 (`.json` / `.txt`)
- `Cloud_Explorer/`: 구글 드라이브 듀얼 탐색기 및 자동 업로드 모듈 (`CloudExplorer.exe`)
- `requirements.txt`: Python 필수 패키지 목록
- `build_exe_onedir.bat`: 폴더 배포형 실행 파일 빌드 (`Create_onedir\VehicleDB_Analyzer.exe`)
- `build_exe_onefile.bat`: 단일 실행 파일 빌드 (`Create_onefile\VehicleDB_Analyzer.exe`)
- `프로그램 사용 설명서.pdf` / `프로그램 사용 설명서.html`: 사용 설명서 (부록 A: V0.5·클라우드 / 부록 B: 관리자 전용 가이드)

## V0.5 주요 기능

- **BLF → CSV 전력·전력량 자동 계산**: `배터리전압[V]` × `배터리전류[A]` = **`전력[W]`**, 누적 **`전력량[Wh]`** 컬럼을 CSV 생성 시 자동 추가하며 `CSV 항목 이름 변경.xlsx` (31개) 및 `★기본핵심항목 (31개)`에 즉시 반영됩니다.
- **모든 파일 다중 선택**: `VSB 찾기` / `BLF 찾기` / `CSV 찾기`(Ctrl/Shift), 탐색기 다중 드래그&드롭, `Cloud Explorer`의 `✔ 선택` 모두 여러 파일 동시 선택·일괄 변환을 지원합니다.
- **동일 파일 존재 시 한글 확인 팝업**: `VSB→BLF`, `BLF→CSV`, `CSV→XLSX` 변환 전 저장 폴더에 동일 파일이 있으면 **`[건너뛰기]` / `[덮어쓰기]` / `[취소]`** 한글 팝업이 표시됩니다(기본 권장: 건너뛰기).
- **클라우드 연동 (`Cloud Explorer`)**: 1단계 `[클라우드]` 버튼 → `[✔ 선택]`으로 시작하면 **`파일 병합` → `① VSB→BLF` → `② BLF→CSV` → `③ 차트 그리기` → `통계 요약 시트 저장`** 결과가 모두 원본과 동일한 구글 드라이브 폴더에 순차 자동 저장됩니다.
- **상위 폴더 실행 지원**: 실행 파일이 상위 폴더에 있어도 `CloudExplorer.exe`, `CSV 항목 이름 변경.xlsx`, `핵심항목\`을 자동 탐색하며, 환경변수 `CLOUD_EXPLORER_EXE` · 시스템 `PATH` · 1회 직접 지정 기억도 지원합니다.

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

- **폴더 배포형 (`Create_onedir\VehicleDB_Analyzer.exe`, 초기 실행 빠름)**: `build_exe_onedir.bat` 실행
- **단일 파일형 (`Create_onefile\VehicleDB_Analyzer.exe`, 파일 1개 배포)**: `build_exe_onefile.bat` 실행

<!-- [외부 배포 시 삭제 가능: 관리자 전용 보안 가이드] -->
## 🔒 관리자 전용 보안 가이드 (외부 배포 시 삭제)

- **램 상주 인증 & 완전 종료**: `Cloud Explorer`가 트레이(초록색 드라이브 아이콘)에 램 상주 중이면 재인증 없이 0.1초 만에 복원되며, 트레이 우클릭 → **`완전 종료`** 후 재실행 시 승인 사용자 이름 인증을 다시 요구합니다(3회 실패 시 자동 종료).
- **관리자(`신보성`) 전용 메뉴 & 단축키**:
  - 관리자 로그인 시 상단 헤더 **`[⚙ 관리자]`** 버튼 및 트레이 **`[⚙ 관리자 메뉴]`** 표시 (일반 사용자 화면에는 표시되지 않음)
  - 단축키 `Ctrl + Shift + L`: 관리자 창 열기 (`📋 접속 로그` 복호화 조회·CSV 내보내기 / `👥 승인 사용자 관리` 추가·삭제)
  - 단축키 `Ctrl + Shift + U`: 사용자 전환
- **초기 기본 승인 사용자 (7명)**: `신보성`(관리자·삭제 불가), `이재능`, `남봉현`, `남달우`, `박진우`, `김종헌`, `나종성` (관리자 창에서 재빌드 없이 직접 추가·삭제 가능)
- **암호화 저장 파일** (`%LOCALAPPDATA%\CloudExplorer\`): `access_audit.log.enc` (접속 로그), `allowed_users.enc` (승인 사용자 목록), `auth_session.json` (세션)
