# Audit Marketing Report Skill

업데이트된 광고·마케팅 리포트를 먼저 검수하고, 검증된 데이터만으로 한국어 주간 코멘트 또는 캠페인 코멘트를 작성하는 Codex 스킬입니다.

지원 형식: `.xlsb`, `.xlsx`, `.xlsm`, `.csv`, `.tsv`

## 주요 기능

- 주차 요약과 매체·캠페인·기획전·상품·요일 합계 대사
- CTR, CPC, CVR, CPA, 객단가, ROAS 산식 검증
- 전주 대비 증감과 `%`/`%p` 표현 확인
- 기간 필터 누락, 누적 데이터 혼입, 지연 전환 탐지
- 네이버 SA, 브랜드검색, 파워링크, 쇼핑검색, 네이버 GFA 등의 코멘트 작성
- 데이터 오류가 있으면 최종 코멘트 확정을 막고 수정 지점을 안내

## 저장소 구조

```text
skills/audit-marketing-report/
├── SKILL.md
├── agents/openai.yaml
├── references/
│   ├── comment-style.md
│   └── report-schema.md
└── scripts/audit_report.py
```

## 설치

### Codex에 요청하기

Codex에서 다음과 같이 요청합니다.

```text
https://github.com/Gosome95/report-skil/tree/main/skills/audit-marketing-report 경로의 스킬을 설치해줘.
```

설치 후 다음 대화부터 `$audit-marketing-report`를 사용할 수 있습니다.

### 설치 도구 직접 실행하기

Codex의 기본 스킬 설치 도구가 있는 환경에서는 다음 명령을 사용할 수 있습니다.

```powershell
python "$env:USERPROFILE\.codex\skills\.system\skill-installer\scripts\install-skill-from-github.py" `
  --repo Gosome95/report-skil `
  --path skills/audit-marketing-report
```

이미 같은 이름의 스킬이 설치되어 있으면 기존 폴더를 백업하거나 제거한 후 다시 설치해야 합니다.

## 사용 방법

리포트 파일을 첨부하거나 로컬 경로를 알려주고 다음처럼 요청합니다.

```text
$audit-marketing-report 이 업데이트된 주간 리포트의 데이터 정합성을 검사하고,
검증된 수치만 사용해서 매체별 코멘트를 작성해줘.
```

검수만 실행하려면 다음과 같이 요청합니다.

```text
$audit-marketing-report 이 파일의 기간, 합계, KPI 산식, WoW를 검수해줘.
오류가 있으면 위치와 수정 방법을 표로 정리해줘.
```

커스텀 타겟이나 캠페인 분석에도 사용할 수 있습니다.

```text
$audit-marketing-report 상시 캠페인과 커스텀 타겟을 비교해줘.
CTR, CPC, 구매 CVR, CPA, 객단가, ROAS를 검수한 뒤 최종 제언을 작성해줘.
```

## 검사 결과 해석

| 상태 | 의미 | 코멘트 처리 |
| --- | --- | --- |
| `PASS` | 주요 정합성 검사를 통과 | 최종 코멘트 작성 가능 |
| `WARN` | 지연 전환, 빈 코멘트, 작은 표본 등 확인 필요 | 주의사항을 표시하고 작성 가능 |
| `FAIL` | 합계·기간·산식 등 핵심 오류 | 수정 전에는 최종 코멘트 확정 금지 |

기본 결과는 다음 순서로 제공됩니다.

1. 검수 결과
2. 정합성 이슈
3. 검증된 성과 요약
4. 매체·캠페인별 코멘트 초안
5. 추가 확인이 필요한 운영 정보

## 검사 스크립트 직접 실행

Python 3.10 이상을 권장합니다.

```powershell
python -m pip install openpyxl pyxlsb
python skills/audit-marketing-report/scripts/audit_report.py "C:\path\to\report.xlsb" --format markdown
```

- `.xlsb`: `pyxlsb` 필요
- `.xlsx`, `.xlsm`: `openpyxl` 필요
- `.csv`, `.tsv`: Python 표준 라이브러리만 사용

스크립트는 원본 파일을 수정하지 않습니다. `FAIL`은 검사 실행 실패가 아니라 리포트 데이터에 차단 오류가 발견되었다는 뜻입니다.

## 검수 원칙

- 원본 리포트를 기본적으로 읽기 전용으로 처리합니다.
- 동일 범위의 요약과 상세 합계가 일치하지 않으면 상세 코멘트를 확정하지 않습니다.
- 비용 기준은 리포트에 선언된 VAT·마크업 기준을 따릅니다.
- 트래픽 캠페인은 CTR·CPC, 전환 캠페인은 CVR·CPA·ROAS 중심으로 평가합니다.
- 근거가 없는 프로모션 효과, 계절성, 이용자 의도는 사실처럼 단정하지 않습니다.

## 데이터 보안

이 저장소에는 예시 광고주 데이터, 이메일 주소, 연락처, 원본 리포트가 포함되어 있지 않습니다. 실제 리포트를 공유하거나 실행할 때에는 조직의 데이터 보안 정책과 개인정보 처리 기준을 먼저 확인하세요.

## 제한 사항

- 자동 검사기는 요약 및 코멘트 영역을 우선 검사하며, 최종 분석에서는 세부 시트의 대표 수치를 추가로 확인해야 합니다.
- 피벗 테이블이나 외부 연결을 직접 새로 고치지 않습니다. 대신 갱신 누락으로 의심되는 합계 차이를 탐지합니다.
- 지연 전환과 무비용 매출은 오류로 단정하지 않고 확인이 필요한 항목으로 분류합니다.
