import argparse
import sys
from datetime import datetime
from pathlib import Path

# config 는 같은 패키지 내에서 import
sys.path.insert(0, str(Path(__file__).resolve().parent))
import config


def cmd_fetch(_args):
    from mail_reader import fetch_attachments
    fetch_attachments(config.OUTPUT_DIR)


def cmd_merge(args):
    from excel_merger import create_monthly_report

    year = args.year if args.year is not None else int(datetime.now().strftime("%y"))
    month = args.month
    create_monthly_report(config.OUTPUT_DIR, year, month)


def build_parser():
    parser = argparse.ArgumentParser(
        prog="main.py",
        description="Outlook 첨부 엑셀 수집 및 월별 통합 도구",
    )
    subparsers = parser.add_subparsers(dest="commands", metavar="명령어")
    subparsers.required = False

    # fetch 서브커맨드
    subparsers.add_parser("fetch", help="Outlook 메일에서 첨부파일 수집")

    # merge 서브커맨드
    merge_parser = subparsers.add_parser("merge", help="월별 통합 엑셀 생성")
    merge_parser.add_argument(
        "--month", type=int, required=True, metavar="M", help="통합할 월 (1~12)"
    )
    merge_parser.add_argument(
        "--year",
        type=int,
        default=None,
        metavar="YY",
        help="연도 하위 2자리 (기본값: 현재 연도)",
    )

    return parser


def main():
    parser = build_parser()

    # 'fetch merge --month 3' 처럼 두 명령을 연속으로 받기 위해 argv 를 직접 분리
    argv = sys.argv[1:]

    # fetch 와 merge 가 동시에 있는지 확인
    has_fetch = "fetch" in argv
    has_merge = "merge" in argv

    if has_fetch and has_merge:
        # fetch 먼저 실행
        cmd_fetch(argparse.Namespace())

        # merge 부분만 파싱
        merge_idx = argv.index("merge")
        merge_args = parser.parse_args(argv[merge_idx:])
        cmd_merge(merge_args)
        return

    args = parser.parse_args(argv)

    if args.commands == "fetch":
        cmd_fetch(args)
    elif args.commands == "merge":
        cmd_merge(args)
    else:
        parser.print_help()


if __name__ == "__main__":
    main()
