# 개발 계획 문서

## 개발 단계 개요

```
Phase 1  환경 및 뼈대         → 실행 가능한 빈 구조 확보
Phase 2  엑셀 통합 기능       → Outlook 없이 독립 검증 가능
Phase 3  Outlook 연동         → 메일 읽기 및 첨부파일 저장
Phase 4  통합 및 마무리       → 전체 흐름 연결, 가이드 완성
```

---

## Phase 1 — 프로젝트 뼈대 구성

**목표**: 실행 환경과 파일 구조를 확보한다.

### 작업 목록

- [ ] `requirements.txt` 작성 (`pywin32`, `openpyxl`)
- [ ] `src/config.py` 작성 (경로, 파일명 상수 정의)
- [ ] `src/main.py` 작성 (argparse 기반 CLI, fetch/merge 서브커맨드)
- [ ] `output/` 폴더 생성 및 `.gitkeep` 추가
- [ ] `filter.txt.example` 샘플 파일 작성 (주석 포함한 예시 키워드)
- [ ] `.gitignore` 에 `output/**/*.xlsx` 추가

### 완료 기준

```bash
python src/main.py --help              # 오류 없이 도움말 출력
python src/main.py fetch               # "구현 예정" 메시지 출력
python src/main.py merge --month 3    # "구현 예정" 메시지 출력
```

---

## Phase 2 — 엑셀 통합 기능 구현

**목표**: Outlook 없이 로컬 파일만으로 통합 엑셀 생성 기능을 완성하고 검증한다.

### 작업 목록

- [ ] `src/excel_merger.py` 구현
  - [ ] `find_monthly_files()` — `{YYMMDD}.xlsx` 패턴 파일 탐색 및 날짜 순 정렬
  - [ ] `copy_first_sheet()` — 첫 번째 시트만 복사 (나머지 무시)
  - [ ] `merge_to_excel()` — 파일 목록 → 통합 워크북 생성
  - [ ] `create_monthly_report()` — `output/merged/{YYMM}.xlsx` 저장
- [ ] `main.py` 의 `merge` 커맨드에 `excel_merger` 연결

### 검증 방법

```
output/ 폴더에 샘플 엑셀 파일(260301.xlsx, 260302.xlsx, ...)을 수동으로 넣고
python src/main.py merge --month 3 실행
→ output/merged/2603.xlsx 생성 확인
→ 시트 개수, 시트 이름(260301 등), 셀 내용 육안 확인
```

### 완료 기준

- 샘플 파일 기준으로 통합 엑셀이 정확히 생성됨
- `output/merged/` 폴더가 없으면 자동 생성됨
- 해당 월 파일 없음 / 파일 읽기 실패 등 예외 상황에서 명확한 메시지 출력

---

## Phase 3 — Outlook 연동 기능 구현

**목표**: Outlook에서 조건에 맞는 메일을 찾아 첨부파일을 저장한다.

### 작업 목록

- [ ] `src/mail_reader.py` 구현
  - [ ] `load_filter_keywords()` — `filter.txt` 읽기 (주석·빈 줄 무시)
  - [ ] `match_subject()` — 제목 키워드 포함 여부 확인 (대소문자 무시)
  - [ ] `get_outlook_inbox()` — Outlook COM 연결
  - [ ] `filter_target_mails()` — 1단계(Restrict) + 2단계(키워드 검색) 필터링
  - [ ] `save_attachment()` — 첫 번째 `.xlsx` 저장, 파일명 `{YYMMDD}.xlsx` 변환
  - [ ] `fetch_attachments()` — 전체 수집 흐름
- [ ] `main.py` 의 `fetch` 커맨드에 `mail_reader` 연결

### 검증 방법

```
실제 Outlook 에 테스트 메일(엑셀 첨부)을 보낸 뒤
filter.txt 에 해당 제목 키워드를 입력하고
python src/main.py fetch 실행
→ output/{YYMMDD}.xlsx 저장 확인
```

### 완료 기준

- 조건 일치 메일의 첨부파일이 올바른 이름으로 저장됨
- Outlook 미실행, `filter.txt` 없음, 첨부파일 없음, 중복 파일 등 예외 상황에서 명확한 메시지 출력

---

## Phase 4 — 통합 및 마무리

**목표**: 전체 흐름을 연결하고 새 PC에서 바로 사용할 수 있는 상태로 완성한다.

### 작업 목록

- [ ] `fetch → merge` 연속 실행 흐름 검증
- [ ] 전체 시나리오 A / B / C 실제 환경에서 동작 확인
- [ ] 로그 출력 통일 (성공 / 건너뜀 / 오류 구분)
- [ ] `README.md` 작성 (환경 구성 가이드 요약 + 실행 명령어)

### 완료 기준

- 새 PC에서 가이드 명령어만 따라 실행했을 때 전체 흐름이 동작함
- `filter.txt` 가 없을 경우 안내 메시지와 함께 종료됨
- `README.md` 만 읽어도 환경 구성부터 실행까지 완료 가능

---

## 의존성 및 제약

| 항목 | 내용 |
|------|------|
| OS | Windows 필수 (Outlook COM API 의존) |
| Outlook | 설치 및 로그인 상태여야 함 |
| Python | 3.10 이상 |
| 외부 API | 없음 (로컬 COM 인터페이스만 사용) |

---

## 확정된 사항

| 항목 | 결정 내용 |
|------|---------|
| 파일명 형식 | `{YYMMDD}.xlsx` (예: `260326.xlsx`) / 통합 파일: `{YYMM}.xlsx` (예: `2603.xlsx`) |
| 통합 엑셀 저장 위치 | `output/merged/` (실행 시 자동 생성) |
| 여러 시트 처리 | 첫 번째 시트만 사용, 나머지 무시 |
| 제목 필터 방식 | 단순 키워드 포함 검색 (정규표현식은 추후 추가 예정) |
| 연도 처리 | 현재 연도 기본값 (`--year` 옵션으로 명시 가능) |
