# Google Form Alert Template

Google Forms로 신청을 받으면 Telegram 알림과 맞춤형 이메일을 자동으로 전송하는 Google Sheets 기반 업무 자동화 템플릿입니다. 메시지 구성과 발송 조건은 코드 수정 없이 시트에서 설정합니다.

**V0.3.1 · 비공개 검증 중**

![Google Forms 제출부터 Telegram 및 이메일 발송까지](assets/flow.png)

공개용 Google Sheets 템플릿 링크는 실환경 검증과 공개 승인이 끝나면 안내합니다.

## 주요 기능

- Google Forms 신규 응답 감지 및 Telegram 그룹·토픽 알림
- 설정 시트에서 메시지 제목, 항목, 순서, 해시태그 변경
- 필드별 개인정보 전체 표시 / 마스킹 / 숨김
- Telegram 및 이메일 독립 자동발송 스위치
- HTML 이메일과 `{{Full Name}}` 같은 응답 변수
- 이메일 테스트 모드, 발송 로그, 오류 기록 및 수동 복구

## 시작하기

1. 공개용 Google Sheets 템플릿의 사본을 만들고 새 Google Form의 응답 저장 위치를 해당 사본으로 지정합니다.
2. 시트를 새로고침하고 **Google Form Alert Template → 초기 설정 / UI 적용**을 실행합니다.
3. **Setup**에 실제 응답 탭과 사용할 발송 채널을 지정합니다. **Fields**에서 표시 항목과 개인정보 처리 방식을 정합니다.
4. Telegram을 쓸 경우 Bot Token과 채팅방을 설정합니다. 이메일을 쓸 경우 **Email** 탭에서 제목과 본문을 작성하고, Setup에서 테스트 수신 주소를 지정합니다.
5. 필요한 채널만 켜고 제출 트리거를 설치한 뒤 가상 응답을 제출합니다.

상세 안내: [설치 및 설정 가이드](docs/SETUP_KO.md)

## 구조

```mermaid
flowchart TD
    A[Google Forms] --> B[Google Sheets Response]
    B --> C[Apps Script form submit trigger]
    D[Setup / Fields / Email] --> C
    C --> E[Telegram Bot API]
    C --> F[MailApp]
    C --> G[Email Log / Error Log]
```

## 안전한 사용

- Bot Token은 Script Properties로 저장하며 저장소·시트·캡처 화면에 공개하지 않습니다.
- 편집자는 연결된 스크립트와 그 실행 권한에 접근할 수 있으므로 신뢰하는 사용자에게만 편집 권한을 부여하세요.
- 기본값: Telegram OFF, Email OFF, Email TEST MODE ON. 발송 대상은 직접 확인합니다.
- 수동 테스트와 선택 행 전송은 자동발송 스위치와 별개입니다. 테스트 전 대상이 맞는지 확인하세요.
- Telegram은 Script Properties에, 이메일은 Email Log에 발송 시도와 결과를 저장합니다. 결과가 불명확한 건은 수신 여부를 직접 확인하세요. 중복 방지 기록은 발송 상태 확인에 필요합니다.
- Apps Script 실행 시간 및 발송 할당량의 영향을 받습니다. 대규모 캠페인 이메일이나 다중 폼 처리는 이 배포 범위에 포함되지 않습니다.

## 검증

Node.js에서 `node tests/test_form_alert.js` 실행. Google 서비스 모의 테스트이며 실제 메시지를 보내지 않습니다. [검증 결과](docs/QA.md)

실환경 수신과 외부 계정 복제의 검증 상태는 QA 문서에서 확인할 수 있습니다.

## 라이선스

재배포 권한 확인 후 이 항목을 확정합니다.
