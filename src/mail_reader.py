import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import config


def load_filter_keywords(filter_file: Path = config.FILTER_FILE) -> list[str]:
    """
    filter.txt 를 읽어 검색 키워드 목록을 반환한다.
    - '#' 으로 시작하는 줄과 빈 줄은 무시
    - 파일이 없으면 오류 메시지 출력 후 종료
    """
    if not filter_file.exists():
        print(
            f"[ERROR] {filter_file} 파일이 없습니다.\n"
            "filter.txt.example 을 복사한 뒤 키워드를 입력하세요.\n"
            "  copy filter.txt.example filter.txt"
        )
        sys.exit(1)

    keywords = []
    with filter_file.open(encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if line and not line.startswith("#"):
                keywords.append(line)

    if not keywords:
        print(f"[ERROR] {filter_file} 에 유효한 키워드가 없습니다. 키워드를 한 줄에 하나씩 입력하세요.")
        sys.exit(1)

    print(f"[INFO] filter.txt 로드 완료 (키워드 {len(keywords)}개)")
    return keywords


def match_subject(subject: str, keywords: list[str]) -> bool:
    """
    메일 제목에 키워드 중 하나라도 포함(대소문자 무시)되면 True 반환.
    """
    subject_lower = subject.lower()
    return any(kw.lower() in subject_lower for kw in keywords)


def get_outlook_inbox():
    """Outlook 애플리케이션에 연결하고 받은편지함 폴더를 반환한다."""
    try:
        import win32com.client
    except ImportError:
        print("[ERROR] pywin32 가 설치되지 않았습니다. pip install pywin32 를 실행하세요.")
        sys.exit(1)

    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")
        inbox = namespace.GetDefaultFolder(6)  # 6 = 받은편지함
        print("[INFO] Outlook 연결 완료")
        return inbox
    except Exception as e:
        print(
            f"[ERROR] Outlook 에 연결할 수 없습니다: {e}\n"
            "Outlook 이 실행 중이고 계정에 로그인된 상태인지 확인하세요."
        )
        sys.exit(1)


def filter_target_mails(inbox, keywords: list[str]) -> list:
    """
    1단계: Restrict() 로 첨부파일 있는 메일만 추출
    2단계: 제목에 키워드 포함 여부 확인
    반환: 조건 일치 메일 목록
    """
    # 1단계: 서버 측 필터 (첨부파일 있는 메일)
    restricted = inbox.Items.Restrict("[Attachments] > 0")

    # 2단계: 키워드 필터
    matched = [
        mail for mail in restricted
        if match_subject(getattr(mail, "Subject", ""), keywords)
    ]

    print(f"[INFO] 조건 일치 메일: {len(matched)}건")
    return matched


def save_attachment(mail_item, output_dir: Path) -> "Path | None":
    """
    메일에서 첫 번째 .xlsx 첨부파일을 찾아 output_dir 에 저장한다.
    파일명: 메일 수신 날짜 기준 {YYMMDD}.xlsx  (예: 260326.xlsx)
    이미 같은 이름의 파일이 존재하면 덮어쓰지 않고 건너뜀.
    반환: 저장된 파일 경로 (없으면 None)
    """
    received = mail_item.ReceivedTime
    # ReceivedTime 은 pywintypes.datetime 이므로 strftime 사용 가능
    date_str = received.strftime("%y%m%d")
    target_name = f"{date_str}.xlsx"
    target_path = output_dir / target_name

    if target_path.exists():
        print(f"[SKIP] 이미 존재함: {target_name}")
        return None

    # 첫 번째 .xlsx 첨부파일 탐색
    attachments = mail_item.Attachments
    xlsx_attachment = None
    for i in range(1, attachments.Count + 1):
        att = attachments.Item(i)
        if att.FileName.lower().endswith(".xlsx"):
            xlsx_attachment = att
            break

    if xlsx_attachment is None:
        subject = getattr(mail_item, "Subject", "(제목 없음)")
        print(f"[SKIP] .xlsx 첨부파일 없음: {subject!r}")
        return None

    output_dir.mkdir(parents=True, exist_ok=True)
    xlsx_attachment.SaveAsFile(str(target_path))
    print(f"[INFO] 저장 완료: {target_path}")
    return target_path


def fetch_attachments(output_dir: Path) -> list[Path]:
    """전체 수집 흐름을 실행한다. 반환: 저장 성공한 파일 경로 목록"""
    keywords = load_filter_keywords()
    inbox = get_outlook_inbox()
    mails = filter_target_mails(inbox, keywords)

    saved = []
    for mail in mails:
        path = save_attachment(mail, output_dir)
        if path:
            saved.append(path)

    print(f"[INFO] 완료. 저장된 파일: {len(saved)}개")
    return saved
