from pathlib import Path

# 프로젝트 루트 (src/ 의 상위 폴더)
BASE_DIR = Path(__file__).resolve().parent.parent

# 메일 제목 검색 키워드 파일
FILTER_FILE = BASE_DIR / "filter.txt"

# 첨부파일 저장 폴더
OUTPUT_DIR = BASE_DIR / "output"

# 통합 엑셀 저장 폴더
MERGED_DIR = OUTPUT_DIR / "merged"
