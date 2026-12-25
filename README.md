# Auditflow

> 이 저장소는 v0.7.43에서 업데이트를 멈췄습니다. 받은 버전은 계속 쓸 수 있습니다. 이후 바뀐 감사기준과 법규는 반영되지 않으니 쓰기 전에 확인하세요. 다음 버전은 웹앱으로 준비하고 있습니다. 소식은 [interloop.kr](https://interloop.kr)에 올립니다.

회계감사 조서 초안 작성을 돕는 Claude 플러그인입니다. 계정별 감사절차에 따라 조서 초안을 쓰고, 검산을 마친 조서를 담당 회계사에게 넘깁니다. 회계 판단이 필요한 곳에서만 객관식으로 묻습니다.

지금은 베타입니다. 안내: [interloop.kr/beta](https://interloop.kr/beta)

## 설치

### Claude 앱(웹·데스크톱)

1. 사이드바에서 **Plugins**를 엽니다.
2. **Add** → **Add marketplace**를 누르고 `interloop-kr/auditflow-public`을 입력합니다.
3. 목록에 나온 **Auditflow**를 **Install**합니다.
4. 새 대화에서 "Auditflow 사용법 알려 줘"라고 입력해 설치를 확인합니다.

새 버전은 마켓플레이스의 **Check for updates**로 받습니다. **Sync automatically**를 켜 두면 자동으로 받습니다.

### Claude Code

```
/plugin install auditflow --marketplace interloop-kr/auditflow-public
```

## 이용 환경

- Claude Pro 이상 요금제
- K-IFRS나 일반기업회계기준을 쓰는 일반 기업의 외부감사. 금융업(은행·보험·증권 등)은 본 베타버전의 적용범위에 포함되지 않습니다.

## 데이터

플러그인은 인터루프 서버로 아무것도 보내지 않습니다. 올린 자료는 사용자의 Claude가 사용자의 요금제 약관에 따라 처리합니다. 고객 자료를 올리기 전에 소속 법인의 외부 AI 사용 정책을 확인하세요.

만든 조서와 판단은 초안입니다. 검토와 감사 판단의 책임은 담당 회계사와 소속 법인에 있습니다.

## 저장소 구성

| 경로 | 내용 |
| --- | --- |
| `.claude-plugin/marketplace.json` | 마켓플레이스 정의(이름 `interloop`) |
| `plugins/auditflow/` | 플러그인 본체. 사용법은 `plugins/auditflow/README.md` |

## 라이선스

Apache License 2.0(`LICENSE`). 플러그인에 동봉한 감사조서서식은 한국공인회계사회 서식의 형식 정리본이며 저작권은 원저작자에게 있습니다(`NOTICE`).

## 문의

ops@interloop.kr. 이 저장소는 배포용이라 이슈와 PR을 받지 않습니다. 고객 자료가 담길 수 있는 내용은 보내지 마세요.
