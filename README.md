# Google Form Alert Template

Google Form에 응답이 들어오면 Google Apps Script가 Telegram 알림과 HTML 이메일을 보냅니다. 행사마다 알림 스크립트를 새로 만드는 일을 줄이고, 비개발자도 시트에서 발송 대상과 메시지를 설정할 수 있도록 만들었습니다.

![Google Forms에서 Telegram과 이메일로 이어지는 발송 흐름](assets/flow.png)

- **Telegram** · 그룹이나 토픽에 알림을 보내고, 응답 항목별로 전체 표시·마스킹·숨김을 선택합니다.
- **이메일** · 제목과 본문에 `{{Full Name}}`처럼 응답값을 넣고, 테스트 모드에서 지정한 주소로 확인합니다.
- 두 채널은 따로 켤 수 있으며, 발송 기록과 오류는 시트에서 확인합니다.

## 시작하기

1. [Google Sheets 템플릿 복제](https://docs.google.com/spreadsheets/d/1u1FKsXRunHIu_1v1C8ds_WUQExvV0UfjPAznlSm8ZVU/copy)에서 사본을 만들고, Google Form 응답 저장 위치로 해당 사본을 선택합니다.
2. 시트 메뉴에서 **Google Form Alert Template → 초기 설정 / UI 적용**을 실행합니다.
3. **Setup**에서 응답 탭과 발송 채널을 지정하고, **Fields**에서 알림 항목을 설정합니다. 이메일을 쓸 경우 **Email** 탭에서 메시지를 작성합니다.
4. 설정을 검사하고 제출 트리거를 설치한 뒤, 새 가상 응답으로 발송을 확인합니다.

[한국어 설치 가이드](docs/SETUP_KO.md)

[MIT License](LICENSE)
