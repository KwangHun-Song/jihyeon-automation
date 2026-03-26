# 설계 문서

## 1. 아키텍처 개요

```
┌─────────────────────────────────────────────────────┐
│                      main.py                        │
│              CLI 진입점 / 명령 라우팅                  │
└────────────────┬────────────────┬───────────────────┘
                 │                │
        fetch 명령               merge 명령
                 │                │
                 ▼                ▼
       ┌──────────────┐   ┌──────────────────┐
       │ mail_reader  │   │  excel_merger    │
       │ .py          │   │  .py             │
       │              │   │                  │
       │ Outlook COM  │   │ output/ 폴더 탐색 │
       │ 메일 필터링   │   │ 월별 파일 수집    │
       │ 첨부파일 저장 │   │ 시트 복사 & 통합  │
       └──────┬───────┘   └──────────────────┘
              │
              ▼
         output/
         ├── 0101.xlsx
         ├── 0102.xlsx
         └── ...
```

---

## 2. 모듈 설계

### 2-1. `main.py` — CLI 진입점

**역할**: 커맨드라인 인자를 파싱하여 각 모듈을 호출한다.

```
명령어:
  python main.py fetch              # 메일 수집 및 첨부파일 저장
  python main.py merge --month <M>  # 월별 통합 엑셀 생성
  python main.py fetch merge --month <M>  # 두 작업 연속 실행
```

**사용 라이브러리**: `argparse`

---

### 2-2. `mail_reader.py` — Outlook 메일 읽기 및 첨부파일 저장

**역할**: Outlook COM API를 통해 메일을 필터링하고 첨부 엑셀 파일을 저장한다.

#### 주요 함수

```python
def get_outlook_inbox() -> win32com.client.Dispatch:
    """Outlook 애플리케이션에 연결하고 받은편지함 폴더를 반환한다."""

def filter_target_mails(inbox, filter_config: dict) -> list:
    """
    필터 조건에 맞는 메일 목록을 반환한다.

    filter_config 예시:
    {
        "sender": "jihyeon@example.com",   # 발신자 이메일 (부분 일치)
        "subject_keyword": "[일일보고]",     # 제목 포함 키워드
    }
    """

def save_attachment(mail_item, output_dir: Path) -> Path | None:
    """
    메일에서 .xlsx 첨부파일을 찾아 output_dir에 저장한다.
    파일명: 메일 수신 날짜 기준 {MMDD}.xlsx
    이미 같은 이름의 파일이 존재하면 덮어쓰지 않고 건너뛴다.
    반환: 저장된 파일 경로 (없으면 None)
    """

def fetch_attachments(filter_config: dict, output_dir: Path) -> list[Path]:
    """
    전체 수집 흐름을 실행한다.
    반환: 저장 성공한 파일 경로 목록
    """
```

#### 처리 흐름

```
Outlook 연결
    └─ 받은편지함 접근
        └─ 메일 순회
            └─ 필터 조건 확인 (발신자 / 제목 키워드)
                └─ 조건 일치 시: 첨부파일 탐색
                    └─ .xlsx 파일 존재 시: {MMDD}.xlsx 로 output/ 에 저장
```

#### 예외 처리

| 상황 | 처리 방식 |
|------|---------|
| Outlook 미실행 / 미로그인 | 명확한 오류 메시지 출력 후 종료 |
| 첨부파일 없는 메일 | 건너뜀 (로그 출력) |
| 동일 날짜 파일 이미 존재 | 건너뜀 (덮어쓰기 안 함, 로그 출력) |
| 첨부파일이 여러 개인 메일 | 첫 번째 .xlsx 파일만 저장 |

---

### 2-3. `excel_merger.py` — 월별 엑셀 통합 파일 생성

**역할**: output/ 폴더에서 특정 월의 파일들을 찾아 하나의 엑셀로 통합한다.

#### 주요 함수

```python
def find_monthly_files(output_dir: Path, month: int) -> list[Path]:
    """
    output_dir 에서 {MMDD}.xlsx 패턴의 파일 중
    지정한 월(month)에 해당하는 파일을 날짜 순으로 반환한다.
    예: month=3 → [0301.xlsx, 0302.xlsx, ..., 0326.xlsx]
    """

def copy_sheet(src_wb, dst_wb, sheet_name: str) -> None:
    """
    src_wb의 활성 시트를 dst_wb에 sheet_name으로 복사한다.
    """

def merge_to_excel(files: list[Path], output_path: Path) -> None:
    """
    files 목록의 각 엑셀 파일을 읽어 단일 엑셀 파일로 통합한다.
    시트 이름: 각 파일의 stem (예: '0301')
    결과 파일: output_path 에 저장
    """

def create_monthly_report(output_dir: Path, month: int, year: int) -> Path:
    """
    전체 통합 흐름을 실행한다.
    결과 파일명: {YYYY}_{MM}.xlsx  (예: 2025_03.xlsx)
    반환: 생성된 파일 경로
    """
```

#### 처리 흐름

```
month, year 입력
    └─ output/ 에서 해당 월 파일 목록 수집 (날짜 순 정렬)
        └─ 새 워크북 생성
            └─ 각 파일 순회
                └─ 파일 열기 → 활성 시트 읽기 → 새 워크북에 시트로 추가
        └─ {YYYY}_{MM}.xlsx 로 저장
```

#### 예외 처리

| 상황 | 처리 방식 |
|------|---------|
| 해당 월 파일 없음 | 오류 메시지 출력 후 종료 |
| 개별 파일 읽기 실패 | 해당 파일 건너뜀 (로그 출력), 나머지 계속 처리 |
| 출력 파일 이미 존재 | 덮어쓰기 (실행 시 경고 출력) |

---

## 3. 필터 설정 파일 (`filter.txt`)

메일 제목 필터 패턴을 코드 외부 파일로 관리한다.
스크립트 실행 디렉토리에 `filter.txt` 파일을 두고, 한 줄에 하나의 정규표현식 패턴을 작성한다.

### 파일 형식

```
# filter.txt (# 으로 시작하는 줄은 주석)
\[일일보고\].*
주간.*리포트
```

- 빈 줄과 `#` 주석 줄은 무시
- 패턴이 여러 개이면 **OR 조건**으로 동작 (하나라도 일치하면 대상 메일)
- Python `re` 모듈의 정규표현식 문법 사용

### 로딩 함수 (`mail_reader.py` 내)

```python
def load_filter_patterns(filter_file: Path = Path("filter.txt")) -> list[str]:
    """
    filter.txt 를 읽어 유효한 정규표현식 패턴 목록을 반환한다.
    파일이 없으면 오류 메시지 출력 후 종료.
    패턴이 유효하지 않은 정규표현식이면 해당 줄을 건너뜀 (경고 출력).
    """

def match_subject(subject: str, patterns: list[str]) -> bool:
    """
    메일 제목이 패턴 목록 중 하나라도 일치(re.search)하면 True 반환.
    """
```

### 필터링 2단계 구조

Outlook COM API는 정규표현식을 직접 지원하지 않으므로 아래 두 단계로 처리한다.

```
[1단계] Outlook Restrict() — 서버 측 빠른 필터
    └─ 첨부파일이 있는 메일만 사전 추출 (속도 최적화)
    └─ DASL 쿼리 예시:
       "@SQL=""urn:schemas:httpmail:hasattachment"" = True"

[2단계] Python re.search() — 정밀 정규표현식 필터
    └─ filter.txt 의 패턴을 메일 제목에 적용
    └─ 하나라도 일치하면 대상 메일로 확정
```

---

## 4. 설정 관리

하드코딩을 피하기 위해 `config.py` 에 설정값을 분리한다.

```python
# config.py

# filter.txt 파일 경로 (스크립트 실행 디렉토리 기준)
FILTER_FILE = "filter.txt"

# 첨부파일 저장 경로 (프로젝트 루트 기준 상대 경로)
OUTPUT_DIR = "output"

# 통합 엑셀 저장 경로
REPORT_DIR = "output"
```

---

## 5. 디렉토리 구조

```
jihyeon_automation/
├── docs/
│   ├── concept.md
│   └── design.md               # 이 문서
├── src/
│   ├── main.py                 # CLI 진입점
│   ├── mail_reader.py          # Outlook 연동 및 첨부파일 저장
│   ├── excel_merger.py         # 월별 엑셀 통합
│   └── config.py               # 설정값 모음
├── output/                     # 첨부파일 저장 폴더 (git 미추적)
├── filter.txt                  # 메일 제목 정규표현식 패턴 (사용자 편집)
├── requirements.txt
└── .gitignore
```

---

## 6. 의존성 (`requirements.txt`)

```
pywin32>=306
openpyxl>=3.1.0
```

---

## 7. 환경 구성 가이드 (새 PC 기준)

### 사전 조건

- Windows OS
- Microsoft Outlook 설치 및 계정 로그인 상태
- Python 3.10 이상 설치 (`python --version` 으로 확인)
- Git 설치

### 설치 및 초기 설정 (순서대로 실행)

```bash
# 1. 저장소 클론
git clone <repository-url>
cd jihyeon_automation

# 2. 가상 환경 생성 및 활성화
python -m venv .venv
.venv\Scripts\activate

# 3. 의존성 설치
pip install -r requirements.txt

# 4. 첨부파일 저장 폴더 생성
mkdir output

# 5. 메일 제목 필터 파일 생성
#    아래 명령으로 filter.txt 를 만들고, 원하는 정규표현식 패턴을 한 줄씩 입력한다.
copy NUL filter.txt
notepad filter.txt
```

### `filter.txt` 작성 방법

```
# filter.txt
# '#' 으로 시작하는 줄은 주석, 빈 줄은 무시됨
# 패턴은 Python 정규표현식(re.search) 문법을 사용
# 여러 패턴은 OR 조건으로 동작

\[일일보고\].*
주간.*리포트
```

### 실행

```bash
# 첨부파일 수집
python src/main.py fetch

# 월별 통합 엑셀 생성 (예: 3월)
python src/main.py merge --month 3

# 수집 + 통합 한 번에
python src/main.py fetch merge --month 3
```

---

## 8. 실행 시나리오

### 시나리오 A: 오늘 수신된 메일의 첨부파일 수집

```bash
python src/main.py fetch
```

```
[INFO] Outlook 연결 완료
[INFO] 받은편지함 메일 수 탐색 중...
[INFO] 조건 일치 메일: 1건
[INFO] 저장 완료: output/0326.xlsx
[INFO] 완료. 저장된 파일: 1개
```

### 시나리오 B: 3월 통합 엑셀 생성

```bash
python src/main.py merge --month 3
```

```
[INFO] 3월 파일 탐색 중... (output/)
[INFO] 발견된 파일: 22개 (0303.xlsx ~ 0326.xlsx)
[INFO] 통합 엑셀 생성 중...
[INFO] 완료: output/2025_03.xlsx (시트 22개)
```

### 시나리오 C: 수집 + 통합 한 번에 실행

```bash
python src/main.py fetch merge --month 3
```

---

## 9. 미확정 사항 (구현 전 확인 필요)

- [ ] filter.txt 에 들어갈 초기 정규표현식 패턴 확정
- [ ] 첨부 엑셀 내 시트가 여러 개인 경우: 첫 번째 시트만 가져올지 전부 가져올지
- [ ] 통합 엑셀의 저장 위치: `output/` 와 같은 폴더 vs 별도 폴더
- [ ] 연도 처리: 기본값을 현재 연도로 할지, 항상 명시적으로 입력받을지
