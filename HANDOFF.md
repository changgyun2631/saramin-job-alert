# HANDOFF

## 2026-12-23 14:00 | Claude | 텔레그램에 HTML 첨부 + 목록 20건 확대
- **변경 파일**: `alert.py`(send·message·line·write_html), `template.html`(카드 meta), `test_alert.py`, `README.md`
- **핵심 변경**: `send()`가 `jobs.xlsx`→`jobs.html` 순으로 sendDocument(attach=False면 없음). 신규·마감 목록 각 최대 20건(`신규 상위 20`). `line()`에서 회사명을 20자로 잘라(escape 전) 40줄이 꽉 차도 4096자 이내(테스트 최악 3383자). HTML 카드에 `발견 YYYY-MM-DD` 추가(엑셀 발견일과 일치). 메일 첨부는 xlsx만 그대로.
- **검증**: `PYTHONUTF8=1 python test_alert.py` OK. 현재 jobs.json으로 임시 폴더에 만든 jobs.html을 브라우저로 열어 카드 287개 모두 `발견` 날짜 표시, 콘솔 오류 없음. main 반영(d23bb29) 후 수동 실행(run 51249466414) 성공 = 텔레그램 API가 메시지·xlsx·html 전송을 모두 수락(이번 신규 5건·마감임박 0건). 20건이 꽉 찬 실제 메시지, 휴대폰 화면 표시, 메일 도착은 미검증.
- **다음 할 일**: 텔레그램에 파일 2개가 왔는지, 휴대폰에서 HTML이 열리는지 사용자 확인.

## 2026-12-18 18:30 | Claude | 메일 발송 복구 (Gmail 앱 비밀번호 거부 = 진짜 원인)
- **변경 파일**: `alert.py`(send_mail: PLAIN만 시도, 535는 재시도 없이 바로 올림), `test_alert.py`
- **핵심 변경**: 진짜 원인은 Gmail 535(아이디/비밀번호 거부). smtplib.login()이 PLAIN 거부 후 AUTH LOGIN(초기응답)을 또 시도하고 Gmail이 연결을 끊어 `SMTPServerDisconnected`로 가려져 있었음. 사용자가 GitHub Secret `MAIL_USER`·`MAIL_PASSWORD`를 새 앱 비밀번호로 재등록 → 메일 도착 확인.
- **실패·함정**: 'GitHub IP 차단' 가설은 틀렸음(집 PC·가짜 계정 테스트로 반증). `SMTPException`은 `OSError` 하위라 `except OSError`가 인증 오류까지 잡음 → 인증 오류를 먼저 걸러야 함.
- **검증**: `PYTHONUTF8=1 python test_alert.py` OK, 수동 실행 후 네이버로 메일 도착(사용자 확인).
- **다음 할 일**: stock `app/mail_config.json`의 password는 옛 값(사용자가 원하면 새 값으로 교체, Claude는 비밀번호를 입력하지 않음).

## 2026-12-18 18:00 | Claude | 텔레그램·메일 전송 실패 원인 수정
- **변경 파일**: `alert.py`(send_mail, LIST_HTTP·fetch_web), `test_alert.py`(메일 폴백 테스트)
- **핵심 변경**: 메일은 Gmail 465가 끊기면(SMTPServerDisconnected) 587 STARTTLS로 번갈아 두 바퀴 재시도하고 실패 단계를 경고에 적음. 사람인 검색 목록(fetch_web)만 404도 재시도.
- **결정 이유**: 12/17~18 텔레그램 경고 = 사람인 검색 404(04:42·06:18 KST) + 메일 `SMTPServerDisconnected`. 텔레그램 전송 자체는 정상.
- **실패·함정**: 404 재시도를 전역 HTTP에 걸면 마감 공고 상세 페이지 404마다 수 분 지연 → 목록 세션(LIST_HTTP)만 적용. 메일 원인(GitHub 클라우드 IP의 Gmail 465 차단)은 가설이며 단계 기록으로 확인 예정.
- **검증**: `PYTHONUTF8=1 python test_alert.py` OK, 수동 실행(run 50261171256) 성공. 실제 메일 도착은 미검증(사용자 확인 대기).
- **추가 확인(18:20)**: 수동 실행 경고 = 465·587 모두 `로그인` 단계 SMTPServerDisconnected. 집 PC에서 stock `send_report_mail.py`(같은 Gmail 계정)로 테스트해도 동일 실패 → GitHub IP 차단 아님, Gmail 앱 비밀번호/계정 쪽 문제로 추정.
- **다음 할 일**: 사용자가 Gmail 앱 비밀번호 재발급 → GitHub Secret `MAIL_PASSWORD`와 stock `app/mail_config.json` 갱신 후 수동 실행으로 재확인.
