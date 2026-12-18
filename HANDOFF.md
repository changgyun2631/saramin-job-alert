# HANDOFF

## 2026-12-18 18:00 | Claude | 텔레그램·메일 전송 실패 원인 수정
- **변경 파일**: `alert.py`(send_mail, LIST_HTTP·fetch_web), `test_alert.py`(메일 폴백 테스트)
- **핵심 변경**: 메일은 Gmail 465가 끊기면(SMTPServerDisconnected) 587 STARTTLS로 번갈아 두 바퀴 재시도하고 실패 단계를 경고에 적음. 사람인 검색 목록(fetch_web)만 404도 재시도.
- **결정 이유**: 12/17~18 텔레그램 경고 = 사람인 검색 404(04:42·06:18 KST) + 메일 `SMTPServerDisconnected`. 텔레그램 전송 자체는 정상.
- **실패·함정**: 404 재시도를 전역 HTTP에 걸면 마감 공고 상세 페이지 404마다 수 분 지연 → 목록 세션(LIST_HTTP)만 적용. 메일 원인(GitHub 클라우드 IP의 Gmail 465 차단)은 가설이며 단계 기록으로 확인 예정.
- **검증**: `PYTHONUTF8=1 python test_alert.py` OK, 수동 실행(run 50261171256) 성공. 실제 메일 도착은 미검증(사용자 확인 대기).
- **추가 확인(18:20)**: 수동 실행 경고 = 465·587 모두 `로그인` 단계 SMTPServerDisconnected. 집 PC에서 stock `send_report_mail.py`(같은 Gmail 계정)로 테스트해도 동일 실패 → GitHub IP 차단 아님, Gmail 앱 비밀번호/계정 쪽 문제로 추정.
- **다음 할 일**: 사용자가 Gmail 앱 비밀번호 재발급 → GitHub Secret `MAIL_PASSWORD`와 stock `app/mail_config.json` 갱신 후 수동 실행으로 재확인.
