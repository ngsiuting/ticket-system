# ... existing code ...
    # 2. 交給 Gemini 辨識罰單
    prompt = """
    請辨識這張台灣交通違規舉發通知單（罰單），並以 JSON 格式回傳以下欄位，找不到請填空字串 ""：
    {
      "plate_number": "車號，如 ABC-1234",
      "ticket_no": "舉發單號，英數字組合",
      "violation_time": "違規日期與時間",
      "location": "違規地點",
      "due_date": "應到案日期（請務必換算成西元 YYYY-MM-DD 格式，例如民國115年12月31日請回傳 2026-12-31）"
    }
    """
    response = gemini_client.models.generate_content(
        model="gemini-3.5-flash-lite",
        contents=[image, prompt],
        config=types.GenerateContentConfig(response_mime_type="application/json")
    )
    data = json.loads(response.text)

    # 3. 寫入 Google 試算表
    now = datetime.now()
    case_id = f"T{now.strftime('%Y%m%d%H%M%S')}"
    receive_time = now.strftime("%Y-%m-%d %H:%M")
    due_date = str(data.get("due_date", "")).strip()

    row = [
        case_id,                        # A: 案件編號
        receive_time,                   # B: 收單時間
        branch_name,                    # C: 來源分店
        data.get("plate_number", ""),   # D: 車號
        data.get("ticket_no", ""),      # E: 單號
        data.get("violation_time", ""), # F: 違規時間
        data.get("location", ""),       # G: 違規地點
        "",                             # H: 負責專員（空白＝待領單）
        "未收到",                       # I: 是否收到紅單
        "待領單",                       # J: 目前進度
        "",                             # K: 是否需轉責
        "",                             # L: 駕駛人姓名
        "",                             # M: 駕駛人證號與電話
        "",                             # N: 左營取單時間
        "",                             # O: 寄出備註
        "",                             # P: 寄出時間
        due_date                        # Q: 到案日（AI 自動辨識）
    ]
    sheet.append_row(row)

    # 4. 在 LINE 群組回覆確認訊息
    reply_text = (
        f"✅ 罰單已自動建檔！\n"
        f"案件編號：{case_id}\n"
        f"來源分店：{branch_name}\n"
        f"車號：{data.get('plate_number', '未辨識')}\n"
        f"單號：{data.get('ticket_no', '未辨識')}\n"
        f"到案日：{due_date if due_date else '未辨識'}\n"
        f"狀態：待專員領單"
    )
# ... existing code ...
