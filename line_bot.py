import os
import io
import json
from datetime import datetime
from fastapi import FastAPI, Request, HTTPException
from PIL import Image
import gspread
from google.oauth2.service_account import Credentials
from google import genai
from google.genai import types

from linebot.v3 import WebhookHandler
from linebot.v3.exceptions import InvalidSignatureError
from linebot.v3.messaging import (
    Configuration,
    ApiClient,
    MessagingApi,
    MessagingApiBlob,
    ReplyMessageRequest,
    TextMessage,
    StickerMessage,
)
from linebot.v3.webhooks import MessageEvent, ImageMessageContent

# ===== 設定區（請填入你的金鑰）=====
LINE_CHANNEL_ACCESS_TOKEN = os.getenv("LINE_CHANNEL_ACCESS_TOKEN", "")
LINE_CHANNEL_SECRET = os.getenv("LINE_CHANNEL_SECRET", "")
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "")
GOOGLE_SHEET_NAME = "罰單轉責管理總表"

# 公司車主名稱與統編對照表
COMPANY_TAX_IDS = {
    "赫茲租賃有限公司": "23384513",
    "赫茲國際有限公司": "53900070",
    "赫日國際有限公司": "83786580",
    "尚鼎租賃有限公司": "50850836",
    "地然懺路有限公司": "50802877",
    "尚允租賃有限公司": "96847510",
    "尚御租賃有限公司": "96776000",
}
# =================================

app = FastAPI()
configuration = Configuration(access_token=LINE_CHANNEL_ACCESS_TOKEN)
handler = WebhookHandler(LINE_CHANNEL_SECRET)
gemini_client = genai.Client(api_key=GEMINI_API_KEY)

# 連線 Google Sheets
scopes = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]
google_creds_json = os.getenv("GOOGLE_CREDENTIALS_JSON")
if google_creds_json:
    creds_dict = json.loads(google_creds_json)
    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
else:
    creds = Credentials.from_service_account_file("credentials.json", scopes=scopes)
gs_client = gspread.authorize(creds)
sheet = gs_client.open(GOOGLE_SHEET_NAME).sheet1


def get_group_name(source):
    """取得傳送照片的群組名稱（當作分店名稱）"""
    if source.type == "group":
        try:
            with ApiClient(configuration) as api_client:
                line_bot_api = MessagingApi(api_client)
                summary = line_bot_api.get_group_summary(source.group_id)
                return summary.group_name
        except Exception:
            return f"群組_{source.group_id[-6:]}"
    return "個人私訊"


@app.get("/")
@app.head("/")
async def health_check():
    """健康檢查首頁（給 UptimeRobot 喚醒用）"""
    return {"status": "ok", "message": "LINE 罰單機器人運作中"}


@app.post("/callback")
async def callback(request: Request):
    signature = request.headers.get("X-Line-Signature", "")
    body = await request.body()
    try:
        handler.handle(body.decode("utf-8"), signature)
    except InvalidSignatureError:
        raise HTTPException(status_code=400, detail="Invalid signature")
    return "OK"


@handler.add(MessageEvent, message=ImageMessageContent)
def handle_image_message(event):
    message_id = event.message.id
    branch_name = get_group_name(event.source)

    # 1. 從 LINE 下載罰單照片
    with ApiClient(configuration) as api_client:
        blob_api = MessagingApiBlob(api_client)
        image_bytes = blob_api.get_message_content(message_id)

    image = Image.open(io.BytesIO(image_bytes))

    # 2. 交給 Gemini 辨識罰單
    prompt = """
    請辨識這張台灣交通違規舉發通知單（罰單），並以 JSON 格式回傳以下欄位，找不到請填空字串 ""：
    {
      "plate_number": "車號，如 ABC-1234",
      "ticket_no": "舉發單號，英數字組合",
      "violation_time": "違規日期與時間",
      "location": "違規地點",
      "due_date": "應到案日期（請務必換算成西元 YYYY-MM-DD 格式，例如民國115年12月31日請回傳 2026-12-31）",
      "owner_name": "車主名稱／被通知人／受處分人／公司名稱。請優先比對以下名單：赫茲租賃有限公司、赫茲國際有限公司、赫日國際有限公司、尚鼎租賃有限公司、地然懺路有限公司、尚允租賃有限公司、尚御租賃有限公司",
      "fine_amount": "罰鍰金額（純數字，不含 NT$ 或逗號，例如 1200；若紅單有多個金額請抓取『應繳金額』或『罰鍰金額』的純數字）"
    }
    """
    response = None
    last_error = None
    for model_name in ["gemini-3.5-flash-lite", "gemini-2.5-flash"]:
        try:
            response = gemini_client.models.generate_content(
                model=model_name,
                contents=[image, prompt],
                config=types.GenerateContentConfig(response_mime_type="application/json")
            )
            break
        except Exception as e:
            last_error = e
            continue

    if response is None:
        # 若所有模型皆暫時忙碌，先回覆提醒訊息避免無聲失敗
        with ApiClient(configuration) as api_client:
            line_bot_api = MessagingApi(api_client)
            line_bot_api.reply_message_with_http_info(
                ReplyMessageRequest(
                    reply_token=event.reply_token,
                    messages=[
                        TextMessage(text="⚠️ 目前 AI 辨識系統忙碌中（暫時性塞車），請稍後 1～2 分鐘再重新傳送這張紅單照片喔！")
                    ],
                )
            )
        print(f"Gemini API Error: {last_error}")
        return

    data = json.loads(response.text)

    # 自動配對公司統編
    owner_name = str(data.get("owner_name", "")).strip()
    owner_tax_id = ""
    for comp_name, tax_id in COMPANY_TAX_IDS.items():
        # 完整比對或前四個字模糊比對（防止 AI 漏字）
        if comp_name in owner_name or comp_name[:4] in owner_name:
            owner_name = comp_name  # 統一校正為標準公司名稱
            owner_tax_id = tax_id
            break
    # 進階模糊比對（處理如「尚御國際有限公司」等簡寫或不同尾字）
    if not owner_tax_id and owner_name:
        if "尚御" in owner_name:
            owner_tax_id = "96776000"
        elif "尚允" in owner_name:
            owner_tax_id = "96847510"
        elif "尚鼎" in owner_name:
            owner_tax_id = "50850836"
        elif "地然" in owner_name:
            owner_tax_id = "50802877"
        elif "赫日" in owner_name:
            owner_tax_id = "83786580"
        elif "赫茲" in owner_name:
            owner_tax_id = "53900070" if "國際" in owner_name else "23384513"

    # 3. 寫入 Google 試算表
    now = datetime.now()
    case_id = f"T{now.strftime('%Y%m%d%H%M%S')}"
    receive_time = now.strftime("%Y-%m-%d %H:%M")
    due_date = str(data.get("due_date", "")).strip()
    fine_amount = str(data.get("fine_amount", "")).replace(",", "").replace("NT$", "").strip()

    row = [
        case_id,                        # A: 案件編號
        receive_time,                   # B: 收單時間
        branch_name,                    # C: 來源分店
        data.get("plate_number", ""),   # D: 車號
        data.get("ticket_no", ""),      # E: 單號
        data.get("violation_time", ""), # F: 違規時間
        data.get("location", ""),       # G: 違規地點
        "",                             # H: 負責專員（空白＝待領單）
        "目前在燕巢",                   # I: 是否收到紅單
        "待領單",                       # J: 目前進度
        "",                             # K: 是否需轉責
        "",                             # L: 駕駛人姓名
        "",                             # M: 駕駛人證號與電話
        "",                             # N: 左營取單時間
        "",                             # O: 寄出備註
        "",                             # P: 寄出時間
        due_date,                       # Q: 到案日（AI 自動辨識）
        owner_name,                     # R: 車主名稱（AI 自動辨識）
        owner_tax_id,                   # S: 車主統編（自動配對）
        fine_amount                     # T: 罰單金額（AI 自動辨識）
    ]
    sheet.append_row(row)

    # 4. 在 LINE 群組回覆確認訊息
    owner_display = f"{owner_name} ({owner_tax_id})" if owner_tax_id else (owner_name if owner_name else "未辨識")
    reply_text = (
        f"✅ 罰單已自動建檔！\n"
        f"案件編號：{case_id}\n"
        f"來源分店：{branch_name}\n"
        f"車主/統編：{owner_display}\n"
        f"車號：{data.get('plate_number', '未辨識')}\n"
        f"單號：{data.get('ticket_no', '未辨識')}\n"
        f"到案日：{due_date if due_date else '未辨識'}\n"
        f"金額：{fine_amount if fine_amount else '未辨識'}\n"
        f"狀態：待專員領單"
    )
    with ApiClient(configuration) as api_client:
        line_bot_api = MessagingApi(api_client)
        line_bot_api.reply_message_with_http_info(
            ReplyMessageRequest(
                reply_token=event.reply_token,
                messages=[
                    TextMessage(text=reply_text),
                    StickerMessage(package_id="446", sticker_id="1988"),
                ],
            )
        )
