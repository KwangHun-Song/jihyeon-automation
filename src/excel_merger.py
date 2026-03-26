import sys
from pathlib import Path

import openpyxl
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

sys.path.insert(0, str(Path(__file__).resolve().parent))
import config


def find_monthly_files(output_dir: Path, year: int, month: int) -> list[Path]:
    """
    output_dir 에서 {YYMMDD}.xlsx 패턴의 파일 중
    지정한 연도·월에 해당하는 파일을 날짜 순으로 반환한다.
    예: year=26, month=3 → [260301.xlsx, 260302.xlsx, ..., 260326.xlsx]
    """
    prefix = f"{year:02d}{month:02d}"
    files = [
        f for f in output_dir.glob(f"{prefix}??.xlsx")
        if f.is_file() and f.stem.isdigit() and len(f.stem) == 6
    ]
    return sorted(files, key=lambda f: f.stem)


def copy_first_sheet(src_wb: Workbook, dst_wb: Workbook, sheet_name: str) -> None:
    """
    src_wb 의 첫 번째 시트를 dst_wb 에 sheet_name 으로 복사한다.
    나머지 시트는 무시한다.
    """
    src_ws = src_wb.worksheets[0]
    dst_ws = dst_wb.create_sheet(title=sheet_name)

    # 셀 값 복사
    for row in src_ws.iter_rows():
        for cell in row:
            dst_ws.cell(row=cell.row, column=cell.column, value=cell.value)

    # 열 너비 복사
    for col_letter, col_dim in src_ws.column_dimensions.items():
        dst_ws.column_dimensions[col_letter].width = col_dim.width

    # 행 높이 복사
    for row_idx, row_dim in src_ws.row_dimensions.items():
        dst_ws.row_dimensions[row_idx].height = row_dim.height


def merge_to_excel(files: list[Path], output_path: Path) -> None:
    """
    files 목록의 각 엑셀 파일의 첫 번째 시트를 읽어 단일 엑셀로 통합한다.
    시트 이름: 각 파일의 stem (예: '260301')
    결과 파일: output_path 에 저장
    """
    dst_wb = Workbook()
    # 기본 시트 제거
    dst_wb.remove(dst_wb.active)

    for file in files:
        try:
            src_wb = openpyxl.load_workbook(file, data_only=True)
            copy_first_sheet(src_wb, dst_wb, sheet_name=file.stem)
            print(f"[INFO] 추가됨: {file.name}")
        except Exception as e:
            print(f"[WARN] 건너뜀 ({file.name}): {e}")

    if output_path.exists():
        print(f"[WARN] 이미 존재하는 파일을 덮어씁니다: {output_path}")

    dst_wb.save(output_path)


def create_monthly_report(output_dir: Path, year: int, month: int) -> Path:
    """
    전체 통합 흐름을 실행한다.
    결과 파일: output_dir/merged/{YYMM}.xlsx  (예: output/merged/2603.xlsx)
    반환: 생성된 파일 경로
    """
    print(f"[INFO] {month}월 파일 탐색 중... ({output_dir}, 연도: {year:02d})")

    files = find_monthly_files(output_dir, year, month)

    if not files:
        print(f"[ERROR] {year:02d}{month:02d}에 해당하는 파일이 없습니다. output/ 폴더를 확인하세요.")
        sys.exit(1)

    print(f"[INFO] 발견된 파일: {len(files)}개 ({files[0].name} ~ {files[-1].name})")

    merged_dir = output_dir / "merged"
    merged_dir.mkdir(parents=True, exist_ok=True)

    output_path = merged_dir / f"{year:02d}{month:02d}.xlsx"

    print("[INFO] 통합 엑셀 생성 중...")
    merge_to_excel(files, output_path)

    print(f"[INFO] 완료: {output_path} (시트 {len(files)}개)")
    return output_path
