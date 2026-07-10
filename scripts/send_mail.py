# -*- coding: utf-8 -*-
"""회의록 메일 발송 스크립트 — Gmail SMTP (STARTTLS).

사용법:
  python send_mail.py --to a@x.com,b@y.com --subject "제목" --body 본문.txt --attach 회의록.docx [--test]

  --to      수신자 (쉼표 구분). --test 사용 시 무시됨
  --subject 메일 제목
  --body    본문 텍스트 파일 경로 (UTF-8)
  --attach  첨부 파일 경로 (여러 번 지정 가능)
  --test    테스트 모드: 수신자를 TEST_RECIPIENT로 강제

인증: 환경변수 GMAIL_SENDER (발신자 Gmail 주소),
      GMAIL_APP_PASSWORD (Gmail 앱 비밀번호 16자리),
      GMAIL_TEST_RECIPIENT (테스트 수신자, 생략 시 발신자와 동일)
"""
import argparse
import os
import smtplib
import sys
from datetime import datetime
from email.message import EmailMessage
from pathlib import Path

SENDER = os.environ.get("GMAIL_SENDER", "")
TEST_RECIPIENT = os.environ.get("GMAIL_TEST_RECIPIENT", SENDER)
SMTP_HOST = "smtp.gmail.com"
SMTP_PORT = 587


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--to", default="")
    ap.add_argument("--subject", required=True)
    ap.add_argument("--body", required=True, help="본문 텍스트 파일 경로")
    ap.add_argument("--attach", action="append", default=[])
    ap.add_argument("--test", action="store_true")
    args = ap.parse_args()

    if not SENDER:
        sys.exit("오류: 환경변수 GMAIL_SENDER(발신자 Gmail 주소)가 설정되지 않았습니다.")

    password = os.environ.get("GMAIL_APP_PASSWORD", "").replace(" ", "")
    if not password:
        sys.exit("오류: 환경변수 GMAIL_APP_PASSWORD가 설정되지 않았습니다.")

    if args.test:
        recipients = [TEST_RECIPIENT]
        print(f"[테스트 모드] 수신자를 {TEST_RECIPIENT} 로 강제합니다.")
    else:
        recipients = [r.strip() for r in args.to.split(",") if r.strip()]
        if not recipients:
            sys.exit("오류: --to 수신자가 없습니다. (테스트는 --test 사용)")

    body = Path(args.body).read_text(encoding="utf-8")

    msg = EmailMessage()
    msg["From"] = SENDER
    msg["To"] = ", ".join(recipients)
    msg["Subject"] = args.subject
    msg.set_content(body)

    for path in args.attach:
        p = Path(path)
        msg.add_attachment(
            p.read_bytes(),
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.wordprocessingml.document"
            if p.suffix == ".docx" else "octet-stream",
            filename=p.name,
        )

    try:
        with smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=30) as smtp:
            smtp.starttls()
            smtp.login(SENDER, password)
            smtp.send_message(msg)
    except smtplib.SMTPAuthenticationError:
        sys.exit("발송 실패: Gmail 인증 오류 — 앱 비밀번호를 확인하세요.")
    except Exception as e:
        sys.exit(f"발송 실패: {e}")

    stamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    print(f"발송 성공 [{stamp}]")
    print(f"  수신자: {', '.join(recipients)}")
    print(f"  제목: {args.subject}")
    print(f"  첨부: {', '.join(Path(a).name for a in args.attach) or '없음'}")


if __name__ == "__main__":
    main()
