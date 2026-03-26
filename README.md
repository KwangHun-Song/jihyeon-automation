# jihyeon_automation

Outlook 수신 메일에서 첨부 엑셀 파일을 자동으로 수집하고, 월별 통합 엑셀 파일을 생성하는 Python 자동화 스크립트.

---

## 사전 조건

| 항목 | 요구 사항 |
|------|---------|
| OS | Windows (Outlook COM API 사용) |
| Microsoft Outlook | 설치 및 계정 로그인 상태 |
| Python | 3.10 이상 |
| Git | 설치되어 있을 것 |

Python 버전 확인:

```
python --version
```

---

## 환경 구성 (처음 한 번만)

### 1. 저장소 클론

```
git clone <repository-url>
cd jihyeon_automation
```

### 2. 가상 환경 생성 및 활성화

```
python -m venv .venv
.venv\Scripts\activate
```

> 이후 터미널을 새로 열 때마다 가상 환경 활성화가 필요합니다.
> 프롬프트 앞에 `(.venv)` 가 표시되면 활성화 상태입니다.

### 3. 의존성 설치

```
pip install -r requirements.txt
```

### 4. 메일 제목 필터 파일 생성

```
copy filter.txt.example filter.txt
notepad filter.txt
```

`filter.txt` 를 열어 수집 대상 메일 제목에 포함된 키워드를 입력합니다.

```
# filter.txt
# '#' 으로 시작하는 줄은 주석, 빈 줄은 무시됨
# 키워드를 한 줄에 하나씩 입력 (여러 개는 OR 조건)

일일보고
```

- 키워드가 여러 개이면 **OR 조건**으로 동작합니다 (하나라도 포함되면 대상 메일).
- 대소문자를 구분하지 않습니다.

---

## 실행 방법

> 실행 전 가상 환경이 활성화된 상태(`(.venv)`)인지 확인하세요.

### 첨부파일 수집 (Outlook → output 폴더)

Outlook 받은편지함에서 조건에 맞는 메일의 첨부 엑셀 파일을 `output/` 폴더에 저장합니다.

```
python src/main.py fetch
```

저장 파일명 규칙: `{YYMMDD}.xlsx` (메일 수신 날짜 기준)
예) 2026년 3월 26일 수신 → `260326.xlsx`

---

### 월별 통합 엑셀 생성

`output/` 폴더의 해당 월 파일들을 하나의 엑셀로 통합합니다.

```
python src/main.py merge --month <월>
```

예시:

```
# 현재 연도(기본값)의 3월 통합
python src/main.py merge --month 3

# 연도를 직접 지정 (2025년 3월)
python src/main.py merge --month 3 --year 25
```

결과 파일 저장 위치: `output/merged/{YYMM}.xlsx`
예) 2026년 3월 → `output/merged/2603.xlsx`

시트 이름은 원본 파일명(확장자 제외)으로 자동 생성됩니다.
예) `260301.xlsx` → 시트 이름 `260301`

---

### 수집 + 통합 한 번에 실행

```
python src/main.py fetch merge --month <월>
```

예시:

```
python src/main.py fetch merge --month 3
```

`fetch` 를 먼저 실행한 뒤 `merge` 를 이어서 실행합니다.

---

## 폴더 구조

```
jihyeon_automation/
├── src/
│   ├── main.py             # CLI 진입점
│   ├── mail_reader.py      # Outlook 연동 및 첨부파일 저장
│   ├── excel_merger.py     # 월별 엑셀 통합
│   └── config.py           # 경로 설정
├── output/                 # 수집된 첨부파일 저장 폴더
│   └── merged/             # 통합 엑셀 저장 폴더 (자동 생성)
├── docs/                   # 설계 문서
├── filter.txt              # 메일 제목 검색 키워드 (직접 편집)
├── filter.txt.example      # 키워드 파일 예시
├── requirements.txt        # Python 의존성 목록
└── .gitignore
```

---

## 출력 메시지 안내

| 메시지 | 의미 |
|--------|------|
| `[INFO] ...` | 정상 처리 |
| `[SKIP] ...` | 조건 미충족으로 건너뜀 (오류 아님) |
| `[WARN] ...` | 주의 필요 (처리는 계속됨) |
| `[ERROR] ...` | 오류 발생 (처리 중단) |

---

## 자주 발생하는 오류

### `filter.txt 파일이 없습니다`

`filter.txt` 가 없거나 프로젝트 루트 폴더에 없는 경우입니다.

```
copy filter.txt.example filter.txt
```

### `Outlook 에 연결할 수 없습니다`

Outlook 이 실행 중인지, 계정에 로그인된 상태인지 확인하세요.

### `해당 월에 해당하는 파일이 없습니다`

`output/` 폴더에 해당 월의 파일(`{YYMMDD}.xlsx` 형식)이 없는 경우입니다.
먼저 `fetch` 를 실행하거나, 파일명 형식이 올바른지 확인하세요.

### `이미 존재하는 파일을 덮어씁니다` (WARN)

통합 엑셀(`output/merged/`)이 이미 있을 때 덮어씁니다. 오류는 아닙니다.

### `이미 존재함: {파일명}` (SKIP)

같은 날짜의 첨부파일이 이미 저장되어 있어 건너뜁니다. 덮어쓰지 않습니다.
