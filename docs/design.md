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
       └──────┬───────┘   └────────┬─────────┘
              │                    │
              ▼                    ▼
         output/             output/merged/
         ├── 260301.xlsx     └── 2603.xlsx
         ├── 260302.xlsx
         └── ...
```

---

## 2. 파일명 규칙

| 파일 종류 | 형식 | 예시 |
|----------|------|------|
| 첨부파일 (개별) | `{YYMMDD}.xlsx` | `260326.xlsx` |
| 통합 파일 (월별) | `{YYMM}.xlsx` | `2603.xlsx` |

- `YY`: 연도 하위 2자리 (기본값: 현재 연도, 예: 2026 → `26`)
- `MM`: 2자리 월 (예: `03`)
- `DD`: 2자리 일 (예: `26`)

---

## 3. 모듈 설계

### 3-1. `main.py` — CLI 진입점

**역할**: 커맨드라인 인자를 파싱하여 각 모듈을 호출한다.

```
명령어:
  python main.py fetch                        # 메일 수집 및 첨부파일 저장
  python main.py merge --month <M>            # 월별 통합 엑셀 생성 (연도 기본값: 현재 연도)
  python main.py merge --month <M> --year <YY>  # 연도 명시
  python main.py fetch merge --month <M>      # 두 작업 연속 실행
```

**사용 라이브러리**: `argparse`

---

### 3-2. `mail_reader.py` — Outlook 메일 읽기 및 첨부파일 저장

**역할**: Outlook COM API를 통해 메일을 필터링하고 첨부 엑셀 파일을 저장한다.

#### 주요 함수

```python
def load_filter_keywords(filter_file: Path = Path("filter.txt")) -> list[str]:
    """
    filter.txt 를 읽어 검색 키워드 목록을 반환한다.
    - '#' 으로 시작하는 줄과 빈 줄은 무시
    - 파일이 없으면 오류 메시지 출력 후 종료
    """

def match_subject(subject: str, keywords: list[str]) -> bool:
    """
    메일 제목에 키워드 중 하나라도 포함(대소문자 무시)되면 True 반환.
    """

def get_outlook_inbox():
    """Outlook 애플리케이션에 연결하고 받은편지함 폴더를 반환한다."""

def filter_target_mails(inbox, keywords: list[str]) -> list:
    """
    1단계: Restrict() 로 첨부파일 있는 메일만 추출
    2단계: 제목에 키워드 포함 여부 확인
    반환: 조건 일치 메일 목록
    """

def save_attachment(mail_item, output_dir: Path) -> Path | None:
    """
    메일에서 첫 번째 .xlsx 첨부파일을 찾아 output_dir 에 저장한다.
    파일명: 메일 수신 날짜 기준 {YYMMDD}.xlsx  (예: 260326.xlsx)
    이미 같은 이름의 파일이 존재하면 덮어쓰지 않고 건너뜀.
    반환: 저장된 파일 경로 (없으면 None)
    """

def fetch_attachments(output_dir: Path) -> list[Path]:
    """전체 수집 흐름을 실행한다. 반환: 저장 성공한 파일 경로 목록"""
```

#### 처리 흐름

```
filter.txt 로드 → 키워드 목록 확보
    └─ Outlook 연결 → 받은편지함 접근
        └─ Restrict(): 첨부파일 있는 메일만 추출
            └─ 제목에 키워드 포함 여부 확인
                └─ 일치 시: 첫 번째 .xlsx 첨부파일 → {YYMMDD}.xlsx 로 저장
```

#### 예외 처리

| 상황 | 처리 방식 |
|------|---------|
| Outlook 미실행 / 미로그인 | 명확한 오류 메시지 출력 후 종료 |
| `filter.txt` 없음 | 오류 메시지 출력 후 종료 |
| 첨부파일 없는 메일 | 건너뜀 (로그 출력) |
| `.xlsx` 외 첨부파일만 있는 메일 | 건너뜀 (로그 출력) |
| 동일 날짜 파일 이미 존재 | 건너뜀 (덮어쓰기 안 함, 로그 출력) |
| 첨부파일이 여러 개인 메일 | 첫 번째 `.xlsx` 파일만 저장 |

---

### 3-3. `excel_merger.py` — 월별 엑셀 통합 파일 생성

**역할**: `output/` 폴더에서 특정 월의 파일들을 찾아 `output/merged/` 에 통합 파일을 생성한다.

#### 주요 함수

```python
def find_monthly_files(output_dir: Path, year: int, month: int) -> list[Path]:
    """
    output_dir 에서 {YYMMDD}.xlsx 패턴의 파일 중
    지정한 연도·월에 해당하는 파일을 날짜 순으로 반환한다.
    예: year=26, month=3 → [260301.xlsx, 260302.xlsx, ..., 260326.xlsx]
    """

def copy_first_sheet(src_wb, dst_wb, sheet_name: str) -> None:
    """
    src_wb 의 첫 번째 시트를 dst_wb 에 sheet_name 으로 복사한다.
    나머지 시트는 무시한다.
    """

def merge_to_excel(files: list[Path], output_path: Path) -> None:
    """
    files 목록의 각 엑셀 파일의 첫 번째 시트를 읽어 단일 엑셀로 통합한다.
    시트 이름: 각 파일의 stem (예: '260301')
    결과 파일: output_path 에 저장
    """

def create_monthly_report(output_dir: Path, year: int, month: int) -> Path:
    """
    전체 통합 흐름을 실행한다.
    결과 파일: output_dir/merged/{YYMM}.xlsx  (예: output/merged/2603.xlsx)
    반환: 생성된 파일 경로
    """
```

#### 처리 흐름

```
year, month 입력
    └─ output/ 에서 해당 연도·월 파일 목록 수집 (날짜 순 정렬)
        └─ output/merged/ 폴더 없으면 자동 생성
            └─ 새 워크북 생성
                └─ 각 파일 순회
                    └─ 파일 열기 → 첫 번째 시트 읽기 → 새 워크북에 시트로 추가
            └─ output/merged/{YYMM}.xlsx 로 저장
```

#### 예외 처리

| 상황 | 처리 방식 |
|------|---------|
| 해당 월 파일 없음 | 오류 메시지 출력 후 종료 |
| 개별 파일 읽기 실패 | 해당 파일 건너뜀 (로그 출력), 나머지 계속 처리 |
| 출력 파일 이미 존재 | 덮어쓰기 (실행 시 경고 출력) |

---

## 4. 필터 설정 파일 (`filter.txt`)

메일 제목 검색 키워드를 코드 외부 파일로 관리한다.
스크립트 실행 디렉토리에 `filter.txt` 파일을 두고, 한 줄에 키워드 하나씩 작성한다.

### 파일 형식

```
# filter.txt
# '#' 으로 시작하는 줄은 주석, 빈 줄은 무시됨
# 키워드를 한 줄에 하나씩 입력 (여러 개는 OR 조건)

일일보고
주간리포트
```

- 빈 줄과 `#` 주석 줄은 무시
- 키워드가 여러 개이면 **OR 조건** (하나라도 포함되면 대상 메일)
- 대소문자 구분 없음
- ※ 정규표현식 지원은 추후 추가 예정

### 필터링 2단계 구조

```
[1단계] Outlook Restrict() — 서버 측 빠른 필터
    └─ 첨부파일이 있는 메일만 사전 추출 (속도 최적화)

[2단계] Python str.find() — 키워드 포함 여부 확인
    └─ filter.txt 의 키워드를 메일 제목에서 검색
    └─ 하나라도 포함되면 대상 메일로 확정
```

---

## 5. 설정 관리 (`config.py`)

```python
# config.py

# filter.txt 파일 경로 (스크립트 실행 디렉토리 기준)
FILTER_FILE = "filter.txt"

# 첨부파일 저장 경로
OUTPUT_DIR = "output"

# 통합 엑셀 저장 경로 (OUTPUT_DIR 하위 폴더)
MERGED_DIR = "output/merged"
```

---

## 6. 디렉토리 구조

```
jihyeon_automation/
├── docs/
│   ├── concept.md
│   ├── design.md               # 이 문서
│   └── plan.md
├── src/
│   ├── main.py                 # CLI 진입점
│   ├── mail_reader.py          # Outlook 연동 및 첨부파일 저장
│   ├── excel_merger.py         # 월별 엑셀 통합
│   └── config.py               # 설정값 모음
├── output/                     # 첨부파일 저장 폴더 (git 미추적)
│   └── merged/                 # 통합 엑셀 저장 폴더 (자동 생성)
├── filter.txt                  # 메일 제목 검색 키워드 (사용자 편집)
├── requirements.txt
└── .gitignore
```

---

## 7. 의존성 (`requirements.txt`)

```
pywin32>=306
openpyxl>=3.1.0
```

---

## 8. 환경 구성 가이드 (새 PC 기준)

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

# 5. 메일 제목 필터 파일 생성 후 키워드 입력
copy NUL filter.txt
notepad filter.txt
```

### `filter.txt` 작성 방법

```
# filter.txt
# '#' 으로 시작하는 줄은 주석, 빈 줄은 무시됨
# 검색할 키워드를 한 줄에 하나씩 입력

일일보고
```

### 실행

```bash
# 첨부파일 수집
python src/main.py fetch

# 월별 통합 엑셀 생성 (예: 3월, 연도 기본값: 현재 연도)
python src/main.py merge --month 3

# 연도 명시 (예: 2025년 3월)
python src/main.py merge --month 3 --year 25

# 수집 + 통합 한 번에
python src/main.py fetch merge --month 3
```

---

## 9. 실행 시나리오

### 시나리오 A: 오늘 수신된 메일의 첨부파일 수집

```bash
python src/main.py fetch
```

```
[INFO] filter.txt 로드 완료 (키워드 1개)
[INFO] Outlook 연결 완료
[INFO] 조건 일치 메일: 1건
[INFO] 저장 완료: output/260326.xlsx
[INFO] 완료. 저장된 파일: 1개
```

### 시나리오 B: 3월 통합 엑셀 생성

```bash
python src/main.py merge --month 3
```

```
[INFO] 3월 파일 탐색 중... (output/, 연도: 26)
[INFO] 발견된 파일: 22개 (260303.xlsx ~ 260326.xlsx)
[INFO] 통합 엑셀 생성 중...
[INFO] 완료: output/merged/2603.xlsx (시트 22개)
```

### 시나리오 C: 수집 + 통합 한 번에 실행

```bash
python src/main.py fetch merge --month 3
```
