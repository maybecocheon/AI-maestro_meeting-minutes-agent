# 회의록 발송 에이전트 — 사용 안내

녹취록을 올리면 회의록(.docx)을 작성해 팀원들에게 Gmail로 자동 발송하는 Claude Code 에이전트입니다.
(세팅 완료: 2026. 7. 10. / 작업 기획서: `2026-07-10/회의록_발송_에이전트_작업기획서.md`)

## 사용법 (평상시)

1. 회의 녹취록 파일(txt 또는 pdf)을 **`inbox/`** 폴더에 넣는다.
2. 이 폴더에서 Claude Code를 열고 말한다: **"inbox 녹취록 처리해줘"**
3. 에이전트가 자동으로 수행:
   - 오늘 날짜 폴더(`YYYY-MM-DD/`) 생성
   - 녹취록 분석 → 회의록 .docx 작성 (요약·주요의견·결정사항·할 일 포함)
   - `config/recipients.md`의 팀원에게 메일 발송 (본문 요약 + .docx 첨부)
   - `발송로그.md` 기록, 녹취록은 `processed/`로 이동

## 설정 변경

| 바꾸고 싶은 것 | 위치 |
|---|---|
| 팀원(수신자) 추가·삭제 | `config/recipients.md` 표 수정 |
| 회의록 서식·항목 | `CLAUDE.md` + `scripts/make_minutes.py` |
| 발신 계정 | `scripts/send_mail.py`의 `SENDER` + 환경변수 `GMAIL_APP_PASSWORD` 재설정 |
| 메일 제목·본문 형식 | `CLAUDE.md`의 "메일 발송" 절 |

## 구성 요소

```
CLAUDE.md                        에이전트 동작 규칙 (핵심)
.claude/skills/ddokham-meeting-minute/   회의록 서식 스킬 (단일 표 6행 규격)
config/recipients.md             발신자·팀원 명단
scripts/make_minutes.py          회의록 .docx 생성기 (python-docx)
scripts/send_mail.py             Gmail SMTP 발송기 (--test: 테스트 발송)
inbox/                           녹취록 투입구
processed/                       처리 완료 녹취록 보관
YYYY-MM-DD/                      작업일별 산출물 (회의록·메일본문·발송로그)
```

## 사전 요건

- Python 3.x + `python-docx` (설치됨)
- 환경변수 `GMAIL_APP_PASSWORD` — Gmail 앱 비밀번호 (설정됨). 만료·변경 시:
  ```powershell
  [Environment]::SetEnvironmentVariable('GMAIL_APP_PASSWORD', '새16자리', 'User')
  ```

## 문제 해결

- **인증 오류로 발송 실패** → 앱 비밀번호 재발급 후 환경변수 재설정 (https://myaccount.google.com/apppasswords)
- **pdf 녹취록 인식 실패** → txt로 변환해 다시 inbox에 투입
- **회의장소 등 정보 누락** → 회의록에 "(녹취록 미기재)"로 표기됨. 녹취록 상단에 `[장소] ...` 형식으로 적어주면 반영됨
