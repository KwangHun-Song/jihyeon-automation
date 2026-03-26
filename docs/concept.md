# 프로젝트 컨셉 문서

## 개요

Outlook 수신 메일에서 첨부 엑셀 파일을 자동으로 수집하고, 월별로 통합된 엑셀 파일을 생성하는 Python 자동화 스크립트.

새로운 PC에서도 환경을 갖추고 바로 실행할 수 있도록 설치 명령어부터 실행 방법까지 제공하는 것이 최종 목표.

---

## 구현 기능

### 1. Outlook 메일 읽기

- 특정 규칙(컨벤션)에 맞는 메일을 필터링하여 읽는다.
- 대상 메일 식별 기준: 발신자, 제목 패턴 등 (추후 확정)

### 2. 첨부 엑셀 파일 저장

- 대상 메일에 첨부된 `.xlsx` 파일을 지정 폴더에 저장한다.
- 파일명은 메일 **수신 날짜** 기준으로 `{MMDD}.xlsx` 형식으로 저장한다.
  - 예: `0326.xlsx`

### 3. 새 통합 엑셀 파일 생성

- 특정 월을 입력받아 해당 월에 해당하는 파일들(`0101.xlsx` ~ `0131.xlsx` 등)을 탐색한다.
- 각 파일의 내용을 하나의 새 엑셀 파일에 시트로 취합한다.
  - 시트 이름: 원본 파일명 (확장자 제외, 예: `0301`)
  - 예: 3월이면 최대 31개의 시트 생성 (`0301` ~ `0331`)
- 생성된 통합 파일명 규칙: 추후 확정 (예: `2025_03.xlsx`)

---

## 기술 스택

| 구분 | 라이브러리 | 용도 |
|------|-----------|------|
| Outlook 연동 | `pywin32` (`win32com.client`) | Windows COM을 통해 Outlook 제어 |
| 엑셀 처리 | `openpyxl` | 엑셀 파일 읽기 / 쓰기 / 시트 복사 |
| 파일 시스템 | `pathlib`, `os` | 경로 처리, 파일 탐색 |
| 날짜 처리 | `datetime` | 수신 날짜 파싱 및 월별 파일 필터링 |

> 실행 환경: **Windows** (Outlook COM API 의존)

---

## 파일 구조 (예정)

```
jihyeon_automation/
├── docs/
│   └── concept.md          # 이 문서
├── src/
│   └── main.py             # 진입점 (전체 자동화 실행)
│   └── mail_reader.py      # Outlook 메일 읽기 및 첨부파일 저장
│   └── excel_merger.py     # 월별 엑셀 통합 파일 생성
├── output/                 # 저장된 첨부 엑셀 파일 보관 폴더
├── requirements.txt        # 의존성 목록
└── .gitignore
```

---

## 실행 환경 구성 (새 PC 기준)

### 사전 조건

- Windows OS
- Microsoft Outlook 설치 및 계정 로그인 상태
- Python 3.10 이상 설치

### 설치 명령어 (순서대로 실행)

```bash
# 1. 저장소 클론
git clone <repository-url>
cd jihyeon_automation

# 2. 가상 환경 생성 및 활성화
python -m venv .venv
.venv\Scripts\activate

# 3. 의존성 설치
pip install -r requirements.txt
```

### 실행

```bash
# 첨부파일 수집 (Outlook → output 폴더)
python src/main.py fetch

# 월별 통합 엑셀 생성 (예: 3월)
python src/main.py merge --month 3
```

---

## 미확정 사항 (구현 전 확인 필요)

- [ ] 메일 필터링 기준 (제목 패턴, 발신자 주소 등)
- [ ] 첨부파일 저장 폴더 경로 (절대 경로 vs 상대 경로)
- [ ] 통합 엑셀 파일명 규칙
- [ ] 동일 날짜 메일이 여러 개일 경우 처리 방식 (덮어쓰기 vs 접미사 추가)
- [ ] 첨부파일이 여러 개인 메일 처리 방식
