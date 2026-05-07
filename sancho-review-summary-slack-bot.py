import os
import json
import boto3
import urllib.request
import csv
import io
from slack_bolt import App
from slack_bolt.adapter.aws_lambda import SlackRequestHandler
from slack_sdk import WebClient
from datetime import datetime
from decimal import Decimal


try:
    from openpyxl import load_workbook, Workbook
    from openpyxl.styles import Alignment
    XLSX_SUPPORT = True
except ImportError:
    XLSX_SUPPORT = False
    print("Warning: openpyxl not installed. XLSX support disabled.")

# Slack 앱 초기화
app = App(
    token=os.environ.get("BOT_TOKEN"),
    signing_secret=os.environ.get("SLACK_SIGNING_SECRET"),
    process_before_response=True
)

# AWS 클라이언트 초기화
bedrock_client = boto3.client('bedrock-runtime', region_name='us-east-1')
dynamodb = boto3.resource('dynamodb')
lambda_client = boto3.client('lambda')

DYNAMODB_TABLE_NAME = os.environ.get("DYNAMODB_TABLE_NAME", "sancho_SatisfactionSurveyResults")

# DynamoDB 테이블 참조
satisfaction_table = dynamodb.Table(DYNAMODB_TABLE_NAME)


# 파일명에서 교육 정보 파싱
def parse_filename_info(file_name):
    try:
        base_name = file_name.rsplit('.', 1)[0]
        parts = base_name.split('_')
        
        if len(parts) < 3:
            print(f"파일명 형식이 올바르지 않습니다: {file_name}")
            return None
        
        date_str = parts[0]
        if len(date_str) == 6:
            year = "20" + date_str[:2]
            month = date_str[2:4]
            day = date_str[4:6]
            education_date = f"{year}-{month}-{day}"
        else:
            education_date = date_str
        
        return {
            "education_date": education_date,
            "institution": parts[1],
            "education_name": parts[2]
        }
        
    except Exception as e:
        print(f"Error parsing filename: {str(e)}")
        return None


# Float을 Decimal로 변환
def convert_floats_to_decimal(obj):
    if isinstance(obj, float):
        return Decimal(str(obj))
    elif isinstance(obj, dict):
        return {k: convert_floats_to_decimal(v) for k, v in obj.items()}
    elif isinstance(obj, list):
        return [convert_floats_to_decimal(item) for item in obj]
    return obj


# DynamoDB 저장
def save_to_dynamodb(file_info, satisfaction_summary, file_name):
    try:
        timestamp = datetime.now().strftime('%Y%m%d%H%M%S')
        unique_id = f"{file_info['institution']}#{file_info['education_date']}#{file_info['education_name']}#{timestamp}"
        
        satisfaction_summary_decimal = convert_floats_to_decimal(satisfaction_summary)
        
        item = {
            "id": unique_id,
            "institution": file_info["institution"],
            "education_date": file_info["education_date"],
            "education_name": file_info["education_name"],
            "satisfaction_summary": satisfaction_summary_decimal,
            "original_filename": file_name,
            "created_at": datetime.now().isoformat(),
            "timestamp": timestamp
        }
        
        satisfaction_table.put_item(Item=item)
        print(f"✅ DynamoDB 저장 완료: {file_info['institution']} - {file_info['education_name']}")
        return True
        
    except Exception as e:
        print(f"❌ DynamoDB 저장 실패: {str(e)}")
        import traceback
        print(traceback.format_exc())
        return False


# 슬래시 명령어
@app.command("/요약아도와줘")
def handle_satisfaction_analysis_command(ack, body, client):
    ack()
    
    try:
        channel_id = body["channel_id"]
        user_id = body["user_id"]
        trigger_id = body["trigger_id"]
        
        view = {
            "type": "modal",
            "callback_id": "csv_upload_modal",
            "private_metadata": json.dumps({
                "channel_id": channel_id,
                "user_id": user_id
            }),
            "title": {"type": "plain_text", "text": "만족도 분석"},
            "submit": {"type": "plain_text", "text": "분석 시작"},
            "close": {"type": "plain_text", "text": "취소"},
            "blocks": [
                {
                    "type": "header",
                    "text": {"type": "plain_text", "text": "만족도 XLSX 파일 업로드"}
                },
                {
                    "type": "section",
                    "text": {
                        "type": "mrkdwn",
                        "text": "만족도 조사 결과 XLSX 파일을 업로드해주세요.\n\n*파일명 형식:* `YYMMDD_기관명_교육명_...`"
                    }
                },
                {
                    "type": "input",
                    "block_id": "csv_input_block",
                    "label": {"type": "plain_text", "text": "CSV/XLSX 파일"},
                    "element": {
                        "type": "file_input",
                        "action_id": "csv_file_input",
                        "filetypes": ["csv", "xlsx"],
                        "max_files": 1
                    }
                }
            ]
        }
        
        client.views_open(trigger_id=trigger_id, view=view)
        print(f"✅ 모달 열림: user {user_id}")
        
    except Exception as e:
        print(f"❌ 모달 오류: {str(e)}")


# 파일 선택 액션
@app.action("csv_file_input")
def handle_csv_file_selection(ack):
    ack()




# XLSX -> CSV 변환
def convert_xlsx_to_csv(file_content):
    try:
        if not XLSX_SUPPORT:
            return None
        
        workbook = load_workbook(io.BytesIO(file_content), data_only=True)
        sheet = workbook.active
        
        csv_data = io.StringIO()
        csv_writer = csv.writer(csv_data)
        
        for row in sheet.iter_rows(values_only=True):
            cleaned_row = [str(cell) if cell is not None else '' for cell in row]
            csv_writer.writerow(cleaned_row)
        
        return csv_data.getvalue()
        
    except Exception as e:
        print(f"XLSX to CSV 변환 실패: {str(e)}")
        return None


def convert_csv_to_xlsx(csv_content, original_filename):
    try:
        if not XLSX_SUPPORT:
            return None, None
        
        csv_reader = csv.reader(io.StringIO(csv_content))
        workbook = Workbook()
        sheet = workbook.active
        
        rows_data = list(csv_reader)
        for row in rows_data:
            sheet.append(row)
        
        # ✅ 컬럼별 너비 자동 조정 + wrap_text 적용
        for col_cells in sheet.columns:
            max_length = 0
            col_letter = col_cells[0].column_letter
            
            for cell in col_cells:
                if cell.value:
                    cell_len = sum(2 if ord(c) > 127 else 1 for c in str(cell.value))
                    max_length = max(max_length, cell_len)
            
            # 컬럼 성격에 따라 너비 분류
            if max_length <= 6:
                # 숫자, 점수, 짧은 값 (예: "5", "10분반")
                width = 8
            elif max_length <= 20:
                # 이름, 기관명, 짧은 텍스트
                width = 18
            else:
                # 피드백 등 긴 텍스트 → 30 고정 + 줄바꿈
                width = 30
            
            sheet.column_dimensions[col_letter].width = width
            
            # 긴 텍스트 컬럼은 줄바꿈 적용
            if max_length > 20:
                for cell in col_cells:
                    cell.alignment = Alignment(wrap_text=True, vertical='top')
        
        # 행 높이: 피드백 줄바꿈 고려해 여유롭게
        for row in sheet.iter_rows():
            sheet.row_dimensions[row[0].row].height = 40
        
        xlsx_buffer = io.BytesIO()
        workbook.save(xlsx_buffer)
        xlsx_buffer.seek(0)
        
        return xlsx_buffer.read(), original_filename.rsplit('.', 1)[0] + '.xlsx'
        
    except Exception as e:
        print(f"CSV to XLSX 변환 실패: {str(e)}")
        return None, None


# 모달 제출 핸들러 (즉시 응답만)
@app.view("csv_upload_modal")
def handle_csv_upload_submission(ack, body, client, view):
    """모달 제출 처리 - 즉시 응답 후 비동기 Lambda 호출"""
    
    # 즉시 응답
    ack()
    print("✅ 모달 제출 완료")
    
    # 메타데이터 파싱
    metadata = json.loads(view.get('private_metadata', '{}'))
    channel_id = metadata.get('channel_id')
    user_id = metadata.get('user_id')
    
    try:
        # 파일 정보 추출
        file_objects = view['state']['values']['csv_input_block']['csv_file_input']['files']
        
        if not file_objects:
            client.chat_postEphemeral(
                channel=channel_id,
                user=user_id,
                text="업로드된 파일이 없습니다."
            )
            return
        
        file = file_objects[0]
        file_name = file.get('name', '')
        file_url = file.get('url_private_download') or file.get('url_private')
        
        if not file_url:
            raise Exception("파일 URL을 가져올 수 없습니다.")
        
        # 비동기 Lambda 호출 (자기 자신을 다시 호출)
        payload = {
            "action": "process_satisfaction",
            "channel_id": channel_id,
            "user_id": user_id,
            "file_name": file_name,
            "file_url": file_url
        }
        
        # 비동기 호출 (InvocationType='Event')
        lambda_client.invoke(
            FunctionName=os.environ.get('AWS_LAMBDA_FUNCTION_NAME'),
            InvocationType='Event',
            Payload=json.dumps(payload)
        )
        
        print("✅ 비동기 분석 작업 시작됨")
        
    except Exception as e:
        print(f"❌ 모달 제출 오류: {str(e)}")
        import traceback
        print(traceback.format_exc())
        
        try:
            client.chat_postMessage(
                channel=channel_id,
                text=f"<@{user_id}>님, 오류가 발생했습니다: {str(e)}"
            )
        except:
            pass


# 비동기 분석 함수
def process_satisfaction_async(event):
    """비동기로 호출되는 분석 함수"""
    try:
        channel_id = event['channel_id']
        user_id = event['user_id']
        file_name = event['file_name']
        file_url = event['file_url']
        
        print(f"📊 비동기 분석 시작: {file_name}")
        
        # Slack 클라이언트 초기화
        client = WebClient(token=os.environ.get("BOT_TOKEN"))
        
        # 파일명 파싱
        file_info = parse_filename_info(file_name)
        if not file_info:
            client.chat_postMessage(
                channel=channel_id,
                text=f"<@{user_id}>님, 파일명 형식이 올바르지 않습니다.\n형식: `YYMMDD_기관명_교육명_...`"
            )
            return {'statusCode': 400, 'body': 'Invalid filename'}
        
        # 파일 다운로드
        print("📥 파일 다운로드 중...")
        token = os.environ.get("BOT_TOKEN")
        headers = {"Authorization": f"Bearer {token}"}
        req = urllib.request.Request(file_url, headers=headers)
        
        with urllib.request.urlopen(req) as response:
            file_content = response.read()
        
        print(f"✅ 파일 다운로드 완료: {len(file_content)} bytes")
        
        if file_name.lower().endswith('.xlsx'):
            print("🔄 XLSX → CSV 변환 중...")
            csv_content = convert_xlsx_to_csv(file_content)
            if not csv_content:
                raise Exception("XLSX 파일 변환 실패")
            
            # ✅ 핵심 수정: 원본 파일 그대로 쓰지 말고 다시 변환해서 포맷 적용
            xlsx_file_content, xlsx_file_name = convert_csv_to_xlsx(csv_content, file_name)
            if not xlsx_file_content:
                xlsx_file_content = file_content  # 실패 시에만 원본 폴백
                xlsx_file_name = file_name

        elif file_name.lower().endswith('.csv'):
            print("🔄 CSV → XLSX 변환 중...")
            csv_content = file_content.decode('utf-8')
            xlsx_file_content, xlsx_file_name = convert_csv_to_xlsx(csv_content, file_name)
            if not xlsx_file_content:
                xlsx_file_content = file_content
                xlsx_file_name = file_name
        
        # 만족도 분석 실행
        analyze_satisfaction(csv_content, xlsx_file_name, xlsx_file_content, 
                           channel_id, user_id, client, file_info)
        
        print("✅ 비동기 분석 완료")
        return {'statusCode': 200, 'body': 'Success'}
        
    except Exception as e:
        print(f"❌ 비동기 분석 오류: {str(e)}")
        import traceback
        print(traceback.format_exc())
        
        try:
            client = WebClient(token=os.environ.get("BOT_TOKEN"))
            client.chat_postMessage(
                channel=event.get('channel_id'),
                text=f"<@{event.get('user_id')}>님, 분석 중 오류가 발생했습니다: {str(e)}"
            )
        except:
            pass
        
        return {'statusCode': 500, 'body': str(e)}


# 만족도 분석
def analyze_satisfaction(csv_content, file_name, file_content, channel_id, user_id, client, file_info):
    try:
        print("📊 만족도 점수 분석 중...")
        
        # CSV 파싱
        csv_reader = csv.DictReader(io.StringIO(csv_content))
        rows = list(csv_reader)
        
        if not rows:
            raise Exception("CSV 파일이 비어있습니다.")
        
        # 만족도 컬럼 찾기
        satisfaction_columns = {}
        all_columns = rows[0].keys()
        
        for col in all_columns:
            numeric_values = []
            for row in rows:
                value = row.get(col, '').strip()
                if value and value.replace('.', '').replace('-', '').isdigit():
                    try:
                        num_val = float(value)
                        if 1 <= num_val <= 5:
                            numeric_values.append(num_val)
                    except:
                        pass
            
            if len(numeric_values) >= 3:
                avg = sum(numeric_values) / len(numeric_values)
                satisfaction_columns[col] = {
                    'average': round(avg, 2),
                    'count': len(numeric_values)
                }
        
        if not satisfaction_columns:
            raise Exception("만족도 컬럼을 찾을 수 없습니다.")
        
        # 결과 포맷팅
        result_lines = [f"*[{file_info['institution']} - {file_info['education_name']}]*"]
        result_lines.append(f"만족도 제출일: {file_info['education_date']}")
        result_lines.append("")
        
        for col_name, data in satisfaction_columns.items():
            result_lines.append(
                f"• {col_name} : *{data['average']:.2f}*/5.0 ({data['count']}명 응답)"
            )
        
        analysis_result = '\n'.join(result_lines)
        
        # DynamoDB 저장
        satisfaction_summary = {
            "scores": satisfaction_columns,
            "total_respondents": max([d['count'] for d in satisfaction_columns.values()])
        }
        
        db_saved = save_to_dynamodb(file_info, satisfaction_summary, file_name)
        db_status = "✅ DB 저장 완료" if db_saved else "⚠️ DB 저장 실패"
        
        # Slack 메시지 전송
        print("📤 Slack 메시지 전송 중...")
        response = client.chat_postMessage(
            channel=channel_id,
            text=f"<@{user_id}>님의 만족도 분석이 완료되었습니다.",
            blocks=[
                {
                    "type": "section",
                    "text": {"type": "mrkdwn", "text": analysis_result}
                },
                {
                    "type": "context",
                    "elements": [{"type": "mrkdwn", "text": db_status}]
                }
            ]
        )
        
        message_ts = response['ts']
        print(f"✅ 메인 메시지 전송 완료 (ts: {message_ts})")
        
        # 💯 리액션 추가
        try:
            client.reactions_add(
                channel=channel_id,
                timestamp=message_ts,
                name="100"
            )
            print("✅ 리액션 추가 완료: :100:")
        except Exception as e:
            print(f"⚠️ 리액션 추가 실패: {str(e)}")
        
        # 피드백 분석 (스레드)
        print("💬 피드백 분석 중...")
        feedback_result = analyze_feedback(csv_content)
        
        client.chat_postMessage(
            channel=channel_id,
            thread_ts=message_ts,
            text=feedback_result
        )
        print("✅ 피드백 분석 전송 완료")
        
        # XLSX 파일 업로드 (스레드)
        print("📎 XLSX 파일 업로드 중...")
        client.files_upload_v2(
            channel=channel_id,
            thread_ts=message_ts,
            content=file_content,
            filename=file_name,
            title="만족도 조사 원본 데이터"
        )
        print("✅ XLSX 파일 업로드 완료")
        
    except Exception as e:
        print(f"❌ 만족도 분석 오류: {str(e)}")
        import traceback
        print(traceback.format_exc())
        
        client.chat_postMessage(
            channel=channel_id,
            text=f"<@{user_id}>님, 만족도 분석 중 오류가 발생했습니다: {str(e)}"
        )

# 피드백 분석
def analyze_feedback(csv_content):
    try:
        print("🔍 피드백 컬럼 찾기...")
        
        csv_reader = csv.DictReader(io.StringIO(csv_content))
        rows = list(csv_reader)
        
        if not rows:
            return "\n_피드백 데이터가 없습니다._"
        
        all_columns = list(rows[0].keys())
        
        # 피드백 컬럼 찾기
        good_keywords = ['좋', 'good', '잘', '긍정', '장점']
        bad_keywords = ['아쉬', '개선', '부족', 'bad', '단점', '불만', '어려', '힘들']
        
        good_column = None
        bad_column = None
        
        for col in all_columns:
            col_lower = col.lower()
            
            if not good_column:
                for keyword in good_keywords:
                    if keyword in col_lower:
                        good_column = col
                        break
            
            if not bad_column:
                for keyword in bad_keywords:
                    if keyword in col_lower:
                        bad_column = col
                        break
        
        if not good_column and not bad_column:
            return "\n_피드백 컬럼을 찾을 수 없습니다._"
        
        print(f"✅ 피드백 컬럼 발견: 좋은점={good_column}, 나쁜점={bad_column}")
        
        # 피드백 데이터 추출
        good_feedbacks = []
        bad_feedbacks = []
        
        for row in rows:
            if good_column and good_column in row:
                feedback = row[good_column].strip()
                if feedback and len(feedback) >= 2:
                    good_feedbacks.append(feedback)
            
            if bad_column and bad_column in row:
                feedback = row[bad_column].strip()
                if feedback and len(feedback) >= 2:
                    bad_feedbacks.append(feedback)
        
        if not good_feedbacks and not bad_feedbacks:
            return "\n_피드백 데이터가 없습니다._"
        
        # 피드백 데이터 준비
        feedback_data = ""
        
        if good_feedbacks:
            feedback_data += f"좋았던 점:\n"
            for i, fb in enumerate(good_feedbacks, 1):
                feedback_data += f"{i}. {fb}\n"
            feedback_data += "\n"
        
        if bad_feedbacks:
            feedback_data += f"아쉬웠던 점:\n"
            for i, fb in enumerate(bad_feedbacks, 1):
                feedback_data += f"{i}. {fb}\n"
        
        # Bedrock 호출
        print("🤖 Bedrock으로 피드백 요약 중...")
        
        prompt = f"""다음은 만족도 조사 피드백입니다. 이 중에서 가장 유의미하고 구체적인 피드백만 선별해주세요.

{feedback_data}

요구사항:
1. Good Things (좋았던 점):
   - 비슷한 의견들을 그룹화하여 핵심만 추출
   - 간결하게 요약하여 최대 5개 항목으로 정리
   - "없다", "없습니다", "없음" 등 무의미한 응답은 제외

2. Bad Things (아쉬웠던 점):
   - **절대 요약하지 말고, 원본 텍스트를 그대로 사용**
   - 가장 구체적이고 유의미한 피드백만 선별
   - "없다", "없습니다", "없음" 등 무의미한 응답은 제외
   - 최대 5개까지 선별

3. 형식:

Good Things
1. [요약된 내용]
2. [요약된 내용]

Bad Things
1. [원본 텍스트 그대로]
2. [원본 텍스트 그대로]"""

        bedrock_response = bedrock_client.invoke_model(
            modelId='us.anthropic.claude-sonnet-4-20250514-v1:0',
            contentType='application/json',
            accept='application/json',
            body=json.dumps({
                "anthropic_version": "bedrock-2023-05-31",
                "max_tokens": 2000,
                "messages": [
                    {
                        "role": "user",
                        "content": prompt
                    }
                ]
            })
        )
        
        response_body = json.loads(bedrock_response['body'].read())
        feedback_result = response_body['content'][0]['text']
        
        print("✅ Bedrock 피드백 요약 완료")
        return feedback_result
        
    except Exception as e:
        print(f"❌ 피드백 분석 오류: {str(e)}")
        import traceback
        print(traceback.format_exc())
        return "\n_피드백 분석 중 오류가 발생했습니다._"


# Lambda 핸들러
def lambda_handler(event, context):
    print(f"📥 Event received")
    
    # 비동기 분석 작업인지 확인
    if isinstance(event, dict) and event.get('action') == 'process_satisfaction':
        print("🚀 비동기 만족도 분석 호출 감지")
        return process_satisfaction_async(event)
    
    # 일반 Slack 이벤트 처리
    slack_handler = SlackRequestHandler(app=app)
    return slack_handler.handle(event, context)