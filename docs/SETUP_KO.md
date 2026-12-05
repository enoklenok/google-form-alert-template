# 설치 및 설정 가이드

## 1. 새 시연 환경 준비

- Google 계정, 새 비공개 스프레드시트, 새 Google Form을 준비합니다.
- 행사명: AI Productivity Workshop. 질문 예시: Full Name, Email, City, Occupation, Referral.
- 기존 운영 데이터, Bot Token, Chat ID, 수신 주소를 복사하지 않습니다.
- 검수된 공개용 템플릿 복제본이 있으면 이용합니다. 기존 스크립트·트리거·Script Properties·연결된 폼을 먼저 확인하고 정리하세요. 검수되지 않은 기존 스크립트를 실행하지 않습니다.

## 2. Apps Script 설치 (최초 1회)

템플릿 사본에는 Apps Script가 포함됩니다. 시트의 사용자 메뉴가 표시되면 아래의 수동 설치 단계는 건너뛰세요. 수동 설치가 필요하면 Google Sheets → 확장 프로그램 → Apps Script를 엽니다. 새로 만든 프로젝트에서 `src/*.js` 파일별로 스크립트 파일(.gs)을 만들고 내용을 복사합니다. `BotTokenDialog.html`은 HTML 파일로 추가합니다. 프로젝트 설정에서 manifest 표시를 켜고 `appsscript.json`을 적용합니다. 기본 빈 Code.gs에 동일 함수가 중복 정의되지 않도록 합니다.

저장 후 시트를 새로고침합니다. **Google Form Alert Template → 초기 설정 / UI 적용**을 선택하고 Google 권한 승인 화면을 확인합니다. 기존 운영 프로젝트에는 설치하지 마세요.

## 3. 폼과 시트 연결

Google Form의 응답 탭 → 스프레드시트 연결 → 기존 스프레드시트 선택. 실제 생성된 응답 탭 이름을 Setup C2에 입력합니다. 예제 Response는 가상 데이터이므로 실제 신청 탭과 구분합니다. 제출시간 열 제목이 Timestamp 또는 타임스탬프 등 실제 헤더와 일치하도록 C13을 설정합니다.

## 4. Setup

파란색 Value 열만 수정합니다.

| 설정 | 입력값 |
|---|---|
| RESPONSE_SHEET | 실제 응답 탭 이름 |
| TELEGRAM_CHAT_ID | 알림을 받을 테스트 그룹·채널 ID |
| TELEGRAM_THREAD_ID | 토픽 ID (선택) |
| TIMEZONE | 예: Asia/Seoul |
| MESSAGE_TITLE | 알림 제목 |
| SHOW_COUNT / COUNT_LABEL | 누적 제출 수 표시 여부·이름 |
| SHOW_SUBMITTED_TIME / TIME_LABEL | 제출시간 표시 여부·이름 |
| HASHTAGS | 공백으로 구분한 해시태그 |
| PROTECT_CONTENT | 전달·저장 제한 (완전한 유출 방지 아님) |
| TIMESTAMP_HEADER | 제출시간 열 제목 |
| TELEGRAM_ENABLED | 자동 Telegram 발송 여부 (초기 OFF) |
| EMAIL_ENABLED | 자동 이메일 발송 여부 (초기 OFF) |
| EMAIL_RECIPIENT_HEADER | 이메일 응답 열 제목 |
| EMAIL_SENDER_NAME | 발신자 표시 이름 (실제 주소는 실행 계정) |
| EMAIL_REPLY_TO | 회신 주소 (선택) |
| EMAIL_TEST_MODE | 테스트 모드 (초기 ON) |
| EMAIL_TEST_RECIPIENT | 본인이 관리하는 테스트 수신 이메일 |

## 5. Fields

메뉴의 응답 항목 불러오기를 실행합니다. 이미 있는 매핑은 보존되므로 실제 폼에 없는 예제 헤더는 표시 해제하거나 제거합니다. Enabled 체크, Section, Source Header, Telegram Label, Type, Sensitive, Privacy를 설정합니다. 이메일은 Mask, 불필요한 개인정보는 Hidden을 권장합니다.

## 6. Email

Email C열에서 제목, 본문, 서명, 행사명, 포인트 색상을 수정합니다. `{{Full Name}}`처럼 실제 응답 열 제목을 넣으면 각 응답의 값으로 바뀝니다. 존재하지 않는 변수는 오류 처리됩니다. 미리보기에서 출력 내용을 확인하세요.

## 7. Telegram 연결

BotFather에서 시연용 봇을 발급하고 본인의 테스트 그룹에 추가합니다. 발송 권한을 확인합니다. 메뉴의 Bot Token 설정에서 토큰을 직접 입력하고 저장 및 연결 확인을 실행합니다. 토큰은 채팅·메일·공개 소스에 붙여넣지 않습니다. Setup에 해당 그룹 ID와 필요한 경우 토픽 ID를 입력합니다.

## 8. 테스트 및 자동화 시작

- 자동발송 두 채널 OFF, Email TEST MODE ON 유지.
- Telegram 테스트 메뉴는 설정된 그룹으로 실제 메시지를 보냅니다. 대상 확인 후 실행합니다.
- 이메일 미리보기와 이메일 테스트 메뉴를 실행합니다. 테스트 이메일은 지정된 본인 주소로만 발송됩니다.
- 실제 제출 이벤트를 시험할 때는 테스트 그룹과 주소를 재확인하고 필요한 채널만 ON으로 설정합니다. 설정 검사 후 메뉴에서 제출 트리거를 설치합니다. 동일 프로젝트의 다른 계정에서 생성한 트리거도 없는지 확인합니다.
- 가상 응답을 새로 제출하여 Telegram 수신·이메일 수신·로그를 확인합니다.
- 테스트 이후 두 채널 OFF, 테스트 모드 ON으로 복구합니다.

실제 참가자에게 발송할 때만 검증된 대상과 템플릿을 확인하고 테스트 모드를 OFF로 전환하세요. 자동발송 OFF와 별개로 수동 전송 메뉴는 실제 메시지를 보낼 수 있습니다.

## 오류가 발생하면

Email Log의 SENT는 MailApp이 오류 없이 반환된 기록이며 받은편지함 도착을 보장하지 않습니다. FAILED_CONFIG는 설정 수정 후 재시도 여부를 확인합니다. FAILED_REVIEW 또는 CLAIMED는 수신 여부를 직접 확인해야 하는 상태이며 재전송 메뉴로 처리할 수 없습니다. Telegram 재전송은 API 거절이 확인되고 원본 응답이 같은 행에 남은 오류에만 적용됩니다. 이메일 재시도 역시 원본 응답과 발송 모드가 같아야 합니다. 이전 버전에서 생성된 오류 로그에는 새 응답 식별 정보가 없으므로 수동으로 재전송할 수 없습니다. Telegram 전송 기록은 Script Properties 용량 한도에 도달하면 새 요청이 차단되므로 대량 운영 전 저장 용량을 확인하세요.
