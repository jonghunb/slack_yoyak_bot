# 📊 Sancho Review Summary Slack Bot

AWS Lambda 위에서 동작하는 Slack 봇으로, 교육 만족도 조사 파일(CSV/XLSX)을 업로드하면 자동으로 점수를 분석하고 AI 기반 피드백 요약을 Slack 채널에 전송합니다.

---

## 🏗️ 아키텍처

```
Slack 사용자
    │
    │ /요약아도와줘 (슬래시 명령어)
    ▼
AWS Lambda (slack_bolt)
    │
    ├── 모달 팝업 → 파일 업로드
    │
    └── 비동기 Lambda 재호출 (InvocationType='Event')
            │
            ├── DynamoDB (분석 결과 저장)
            ├── Amazon Bedrock (Claude) → 피드백 AI 요약
            └── Slack 채널 메시지 전송
```

---

## ✨ 주요 기능

| 기능 | 설명 |
|------|------|
| 📁 파일 업로드 | Slack 모달을 통해 CSV 또는 XLSX 파일 업로드 |
| 📊 만족도 점수 분석 | 1~5점 척도 컬럼 자동 탐지 및 평균 계산 |
| 🤖 AI 피드백 요약 | Amazon Bedrock (Claude Sonnet)으로 주관식 피드백 요약 |
| 💾 결과 저장 | DynamoDB에 분석 결과 자동 저장 |
| 📎 포맷팅된 XLSX 반환 | 컬럼 너비 자동 조정 + 줄바꿈 적용된 XLSX를 스레드에 첨부 |
| ⚡ 비동기 처리 | Lambda 3초 제한을 우회하기 위해 자기 자신을 비동기로 재호출 |

---

## 📂 파일명 규칙

업로드하는 파일명은 아래 형식을 반드시 따라야 합니다.

```
YYMMDD_기관명_교육명_기타.xlsx
```

**예시:**
```
260507_삼성전자_파이썬입문_1반.xlsx
250315_카카오_머신러닝기초.csv
```

| 파트 | 설명 |
|------|------|
| `YYMMDD` | 교육 날짜 (연도 2자리 + 월 2자리 + 일 2자리) |
| `기관명` | 교육을 진행한 기관명 |
| `교육명` | 교육 과목 또는 프로그램 이름 |

---

## 🚀 사용 방법

1. Slack 채널에서 `/요약아도와줘` 입력
2. 팝업 모달에서 만족도 조사 XLSX 또는 CSV 파일 선택
3. **분석 시작** 버튼 클릭
4. 잠시 후 채널에 분석 결과 메시지 자동 전송

**결과 메시지 구성:**
- 메인 메시지: 항목별 만족도 평균 점수 + DB 저장 상태
- 스레드 1: AI가 요약한 Good Things / Bad Things 피드백
- 스레드 2: 포맷팅된 XLSX 원본 파일 첨부

---

## ⚙️ 환경 변수

| 변수명 | 설명 | 필수 |
|--------|------|------|
| `BOT_TOKEN` | Slack Bot OAuth Token (`xoxb-...`) | ✅ |
| `SLACK_SIGNING_SECRET` | Slack 앱 Signing Secret | ✅ |
| `DYNAMODB_TABLE_NAME` | DynamoDB 테이블 이름 (기본값: `sancho_SatisfactionSurveyResults`) | ⬜ |
| `AWS_LAMBDA_FUNCTION_NAME` | 비동기 재호출을 위한 현재 Lambda 함수 이름 | ✅ |

---

## 🛠️ 설치 및 배포

### 1. 의존성 설치

```bash
pip install slack-bolt slack-sdk boto3 openpyxl
```

### 2. Lambda 레이어 구성 (권장)

```bash
mkdir python
pip install slack-bolt slack-sdk openpyxl -t python/
zip -r layer.zip python/
# AWS Console 또는 CLI로 Lambda Layer 등록
```

### 3. Lambda 함수 설정

- **런타임:** Python 3.11 이상
- **핸들러:** `sancho-review-summary-slack-bot.lambda_handler`
- **타임아웃:** 30초 (비동기 호출이므로 메인 핸들러는 짧아도 됨)
- **메모리:** 512MB 이상 권장

### 4. IAM 권한

Lambda 실행 역할에 아래 권한 필요:

```json
{
  "Effect": "Allow",
  "Action": [
    "dynamodb:PutItem",
    "dynamodb:GetItem",
    "bedrock:InvokeModel",
    "lambda:InvokeFunction"
  ],
  "Resource": "*"
}
```

### 5. Slack 앱 설정

- **Slash Commands:** `/요약아도와줘` 등록 (Request URL → API Gateway 엔드포인트)
- **OAuth Scopes:**
  - `chat:write`
  - `files:read`
  - `files:write`
  - `commands`
  - `reactions:write`

---

## 🗄️ DynamoDB 테이블 구조

**테이블명:** `sancho_SatisfactionSurveyResults`  
**파티션 키:** `id` (String)

| 필드 | 타입 | 설명 |
|------|------|------|
| `id` | String | `기관명#날짜#교육명#타임스탬프` 형식의 고유 ID |
| `institution` | String | 기관명 |
| `education_date` | String | 교육 날짜 (`YYYY-MM-DD`) |
| `education_name` | String | 교육명 |
| `satisfaction_summary` | Map | 항목별 평균 점수 및 응답자 수 |
| `original_filename` | String | 업로드된 원본 파일명 |
| `created_at` | String | 레코드 생성 시각 (ISO 8601) |
| `timestamp` | String | 타임스탬프 (`YYYYMMDDHHmmss`) |

---

## 🤖 AI 모델

- **모델:** `us.anthropic.claude-sonnet-4-20250514-v1:0` (Amazon Bedrock)
- **리전:** `us-east-1`
- **용도:** 주관식 피드백의 Good Things / Bad Things 분류 및 요약

---

## 📁 프로젝트 구조

```
slack_review_bot/
├── sancho-review-summary-slack-bot.py   # 메인 Lambda 함수
└── README.md                            # 이 파일
```

---

## 📌 주요 함수 설명

| 함수 | 역할 |
|------|------|
| `lambda_handler` | Lambda 진입점. 비동기 호출과 Slack 이벤트를 분기 처리 |
| `handle_satisfaction_analysis_command` | `/요약아도와줘` 슬래시 명령어 처리, 모달 팝업 표시 |
| `handle_csv_file_selection` | 파일 선택 액션 ack 처리 |
| `handle_csv_upload_submission` | 모달 제출 처리. 즉시 ack 후 비동기 Lambda 재호출 |
| `process_satisfaction_async` | 파일 다운로드 → 변환 → 분석 → Slack 전송 전체 흐름 |
| `analyze_satisfaction` | CSV 파싱 후 1~5점 컬럼 자동 탐지 및 평균 계산, Slack 전송 |
| `analyze_feedback` | 피드백 컬럼 탐지 후 Bedrock Claude로 Good/Bad 요약 |
| `convert_xlsx_to_csv` | XLSX → CSV 변환 (openpyxl 사용) |
| `convert_csv_to_xlsx` | CSV → XLSX 변환 (컬럼 너비/줄바꿈 포맷 적용) |
| `save_to_dynamodb` | 분석 결과를 DynamoDB에 저장 |
| `parse_filename_info` | 파일명에서 날짜, 기관명, 교육명 파싱 |
| `convert_floats_to_decimal` | float 값을 DynamoDB 저장용 Decimal로 변환 |

---

## ⚠️ 주의사항

- 만족도 컬럼은 **값이 1~5 사이의 숫자**이고 **3개 이상의 응답**이 있어야 자동 탐지됩니다.
- 피드백 컬럼은 헤더에 `좋`, `아쉬`, `개선` 등의 키워드가 포함되어야 자동 탐지됩니다.
- Lambda 타임아웃(3초 제한) 문제를 비동기 재호출(`InvocationType='Event'`)로 우회합니다. 실제 분석은 별도 Lambda 실행으로 처리됩니다.
- `openpyxl`이 설치되지 않은 경우 XLSX 지원이 비활성화됩니다.
