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
- [ ] `filter.txt` 샘플 파일 작성 (주석 포함한 예시 패턴)
- [ ] `.gitignore` 에 `output/*.xlsx` 추가

### 완료 기준

```bash
python src/main.py --help   # 오류 없이 도움말 출력
python src/main.py fetch    # "구현 예정" 메시지 출력
python src/main.py merge --month 3  # "구현 예정" 메시지 출력
```

---

## Phase 2 — 엑셀 통합 기능 구현

**목표**: Outlook 없이 로컬 파일만으로 통합 엑셀 생성 기능을 완성하고 검증한다.

### 작업 목록

- [ ] `src/excel_merger.py` 구현
  - [ ] `find_monthly_files()` — 월별 파일 탐색 및 날짜 순 정렬
  - [ ] `copy_sheet()` — 단일 시트 복사
  - [ ] `merge_to_excel()` — 파일 목록 → 통합 워크북 생성
  - [ ] `create_monthly_report()` — 전체 흐름 실행, 결과 파일 저장
- [ ] `main.py` 의 `merge` 커맨드에 `excel_merger` 연결

### 검증 방법

```
output/ 폴더에 샘플 엑셀 파일(0301.xlsx, 0302.xlsx, ...)을 수동으로 넣고
python src/main.py merge --month 3 실행
→ output/2025_03.xlsx 생성 확인
→ 시트 개수, 시트 이름, 셀 내용 육안 확인
```

### 완료 기준

- 샘플 파일 기준으로 통합 엑셀이 정확히 생성됨
- 해당 월 파일 없음 / 파일 읽기 실패 등 예외 상황에서 명확한 메시지 출력

---

## Phase 3 — Outlook 연동 기능 구현

**목표**: Outlook에서 조건에 맞는 메일을 찾아 첨부파일을 저장한다.

### 작업 목록

- [ ] `src/mail_reader.py` 구현
  - [ ] `load_filter_patterns()` — `filter.txt` 읽기 및 정규표현식 유효성 검사
  - [ ] `match_subject()` — 제목 정규표현식 매칭
  - [ ] `get_outlook_inbox()` — Outlook COM 연결
  - [ ] `filter_target_mails()` — 1단계(Restrict) + 2단계(re.search) 필터링
  - [ ] `save_attachment()` — 첨부파일 저장, 파일명 `{MMDD}.xlsx` 변환
  - [ ] `fetch_attachments()` — 전체 수집 흐름
- [ ] `main.py` 의 `fetch` 커맨드에 `mail_reader` 연결

### 검증 방법

```
실제 Outlook 에 테스트 메일(엑셀 첨부)을 보낸 뒤
filter.txt 에 해당 제목 패턴을 입력하고
python src/main.py fetch 실행
→ output/{MMDD}.xlsx 저장 확인
```

### 완료 기준

- 조건 일치 메일의 첨부파일이 올바른 이름으로 저장됨
- Outlook 미실행, 첨부파일 없음, 중복 파일 등 예외 상황에서 명확한 메시지 출력
- `filter.txt` 패턴이 잘못된 정규표현식일 경우 해당 줄 건너뜀 + 경고 출력

---

## Phase 4 — 통합 및 마무리

**목표**: 전체 흐름을 연결하고 새 PC에서 바로 사용할 수 있는 상태로 완성한다.

### 작업 목록

- [ ] `fetch → merge` 연속 실행 흐름 검증
- [ ] 전체 시나리오 A / B / C 실제 환경에서 동작 확인
- [ ] 로그 출력 통일 (성공 / 건너뜀 / 오류 구분)
- [ ] `filter.txt.example` 파일 추가 (저장소에 포함되는 참고용 예시)
- [ ] `concept.md` / `design.md` 미확정 사항 최종 확정 반영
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

## 미확정 사항 해소 전 블로커

아래 항목이 결정되지 않으면 해당 Phase 진행 불가.

| Phase | 블로커 | 담당 |
|-------|--------|------|
| Phase 2 | 통합 엑셀 저장 위치 (`output/` 동일 폴더 vs 별도) | 확인 필요 |
| Phase 2 | 첨부 엑셀 내 시트가 여러 개인 경우 처리 방식 | 확인 필요 |
| Phase 3 | `filter.txt` 초기 정규표현식 패턴 | 확인 필요 |
| Phase 4 | 연도 처리 방식 (현재 연도 기본값 vs 명시적 입력) | 확인 필요 |
