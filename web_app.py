import os
from datetime import datetime, date
import pandas as pd
import gspread
import streamlit as st
from docxtpl import DocxTemplate
from google.oauth2.service_account import Credentials

# ==================== 網頁基本設定 ====================
st.set_page_config(page_title="罰單轉責派工系統", layout="wide")

GOOGLE_SHEET_NAME = "罰單轉責管理總表"

# 固定選項清單
STAFF_LIST = ["Sam", "Pocky", "溫溫", "Jerry", "Sue", "紹謙"]
BRANCH_LIST = ["左營門市", "板橋門市"]
RED_TICKET_OPTS = ["目前在燕巢", "左營已收到", "板橋已收到"]
STATUS_OPTS = [
    "處理中",
    "待左營寄出",
    "已寄出板橋",
    "板橋已收到紅單",
    "待客人補件",
    "已印轉責單待寄",
    "已寄監理站",
    "已結案",
    "已處理",
]
TRANSFER_OPTS = ["", "是（需轉責給客人）", "否（不需轉責/公司處理）"]

# 公司車主名稱與統編對照表（供舊單快選與自動帶出）
COMPANY_TAX_IDS = {
    "": "",
    "赫茲租賃有限公司": "23384513",
    "赫茲國際有限公司": "53900070",
    "赫日國際有限公司": "83786580",
    "尚鼎租賃有限公司": "50850836",
    "地然懺路有限公司": "50802877",
    "尚允租賃有限公司": "96847510",
    "尚御租賃有限公司": "96776000",
}


# ==================== Google 試算表連線與讀取 ====================
@st.cache_resource
def get_sheet():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    # 優先讀取 Streamlit Cloud 的 Secrets（雲端版）
    if "gcp_service_account" in st.secrets:
        creds = Credentials.from_service_account_info(
            st.secrets["gcp_service_account"], scopes=scopes
        )
    else:
        # 若在自己電腦本機測試，則讀取 credentials.json
        creds = Credentials.from_service_account_file("credentials.json", scopes=scopes)

    client = gspread.authorize(creds)
    return client.open(GOOGLE_SHEET_NAME).sheet1


def load_data():
    sheet = get_sheet()
    all_values = sheet.get_all_values()
    if len(all_values) < 2:
        return pd.DataFrame()

    # 自動處理第一列標題：去空白，並避免重複或空白標題導致報錯
    raw_headers = [str(h).strip() for h in all_values[0]]
    headers = []
    seen = {}
    for i, h in enumerate(raw_headers):
        name = h if h else f"未命名_{i+1}"
        if name in seen:
            seen[name] += 1
            name = f"{name}_{seen[name]}"
        else:
            seen[name] = 1
        headers.append(name)

    # 補齊每列長度，避免後面儲存格為空時欄位對不齊
    rows = [r + [""] * (len(headers) - len(r)) for r in all_values[1:]]
    df = pd.DataFrame(rows, columns=headers)

    if not df.empty:
        # 記住 Google Sheet 原本的列號（第 1 列是標題，資料從第 2 列開始）
        df["row_idx"] = df.index + 2
        # 確保新增的欄位即使在舊資料中尚未存在也不會報錯
        for col in ["左營取單時間", "寄出備註", "寄出時間", "到案日", "車主名稱", "車主統編"]:
            if col not in df.columns:
                df[col] = ""
    return df


# ==================== 共用函式：渲染單筆案件編輯卡片 ====================
def render_case_card(row, sheet, section_prefix):
    r = int(row["row_idx"])
    pickup_time = row["左營取單時間"] if row["左營取單時間"] else "尚未記錄"

    # 計算到案日與距離到期天數
    raw_due = str(row["到案日"]).strip()
    due_date_val = None
    days_left = None
    due_badge = "未設定"
    if raw_due:
        try:
            due_date_val = datetime.strptime(raw_due, "%Y-%m-%d").date()
            days_left = (due_date_val - date.today()).days
            if days_left < 0:
                due_badge = f"🔴 {raw_due}（已逾期 {-days_left} 天！）"
            elif days_left <= 14:
                due_badge = f"🔴 {raw_due}（剩 {days_left} 天！急件）"
            else:
                due_badge = f"{raw_due}（剩 {days_left} 天）"
        except ValueError:
            due_badge = raw_due

    title = (
        f"【{row['目前進度']}】 {row['來源分店']} ｜ "
        f"專員：{row['負責專員']} ｜ 車號：{row['車號']} ｜ "
        f"單號：{row['單號']} ｜ 到案日：{due_badge}（左營取單：{pickup_time}）"
    )

    with st.expander(title, expanded=True):
        # 若距離到案日在 14 天內（含逾期），顯示醒目紅色警告橫幅
        if days_left is not None and days_left <= 14:
            if days_left < 0:
                st.error(f"⚠️ **紅單已逾期 {-days_left} 天！**（到案日：{raw_due}），請立即優先處理！")
            else:
                st.error(f"⚠️ **紅單即將到期（剩餘 {days_left} 天）！**（到案日：{raw_due}），請於兩週內優先處理！")

        # 第一排：可改派專員、紅單狀態、目前進度、是否轉責
        col_s, col_a, col_b, col_c = st.columns(4)

        curr_staff = row["負責專員"] if row["負責專員"] in STAFF_LIST else STAFF_LIST[0]
        new_staff = col_s.selectbox(
            "負責專員（可改派）",
            STAFF_LIST,
            index=STAFF_LIST.index(curr_staff),
            key=f"{section_prefix}_staff_{r}",
        )

        curr_red = row["是否收到紅單"] if row["是否收到紅單"] in RED_TICKET_OPTS else "目前在燕巢"
        new_red = col_a.selectbox(
            "是否收到紅單",
            RED_TICKET_OPTS,
            index=RED_TICKET_OPTS.index(curr_red),
            key=f"{section_prefix}_red_{r}",
        )

        curr_status = row["目前進度"] if row["目前進度"] in STATUS_OPTS else "處理中"
        new_status = col_b.selectbox(
            "目前進度",
            STATUS_OPTS,
            index=STATUS_OPTS.index(curr_status),
            key=f"{section_prefix}_status_{r}",
        )

        curr_transfer = row["是否需轉責"] if row["是否需轉責"] in TRANSFER_OPTS else ""
        new_transfer = col_c.selectbox(
            "是否需要轉責",
            TRANSFER_OPTS,
            index=TRANSFER_OPTS.index(curr_transfer),
            key=f"{section_prefix}_trans_{r}",
        )

        # 第一排之二：紅單到案日（到期日）
        d_col1, d_col2 = st.columns([1.5, 2.5])
        selected_due_date = d_col1.date_input(
            "📅 紅單到案日（到期日）",
            value=due_date_val,
            format="YYYY-MM-DD",
            key=f"{section_prefix}_due_{r}",
        )
        new_due_str = selected_due_date.strftime("%Y-%m-%d") if selected_due_date else ""
        if days_left is not None and days_left <= 14:
            d_col2.markdown(f"<br><span style='color:#d93025; font-weight:bold;'>🔴 注意：距離到期僅剩 {days_left} 天（2 週內急件）</span>", unsafe_allow_html=True)

        # 第二排：寄出備註與寄出時間（左營寄出板橋紅單用）
        st.markdown("##### 📦 寄出備註（左營寄出板橋紅單 / 寄件單號紀錄）")
        m1, m2 = st.columns([3, 1.2])
        mail_note = m1.text_input(
            "寄出備註",
            value=str(row["寄出備註"]),
            placeholder="例如：12/19 郵局掛號寄板橋，單號 1234567890",
            key=f"{section_prefix}_mail_note_{r}",
        )
        mail_time_display = str(row["寄出時間"]) if row["寄出時間"] else "尚未記錄"
        m2.text_input(
            "寄出時間",
            value=mail_time_display,
            disabled=True,
            key=f"{section_prefix}_mail_time_show_{r}",
        )

        # 第三排：若需轉責給客人，展開歸責資料填寫
        driver_name = str(row["駕駛人姓名"])
        driver_id = ""
        driver_phone = ""
        owner_name = ""
        owner_id = ""

        if new_transfer == "是（需轉責給客人）":
            st.markdown("##### 📝 填寫歸責駕駛人（客人）資料")
            d1, d2, d3 = st.columns(3)
            driver_name = d1.text_input(
                "駕駛人姓名",
                value=str(row["駕駛人姓名"]),
                key=f"{section_prefix}_dname_{r}",
            )
            driver_id = d2.text_input(
                "駕駛人身分(居留)證字號/護照",
                value="",
                key=f"{section_prefix}_did_{r}",
            )
            driver_phone = d3.text_input(
                "駕駛人電話",
                value="",
                key=f"{section_prefix}_dphone_{r}",
            )

            o1, o2 = st.columns(2)
            # 直接從 Google 試算表 R 欄（車主名稱）與 S 欄（車主統編）帶入
            curr_comp = str(row.get("車主名稱", "")).strip()
            curr_tax = str(row.get("車主統編", "")).strip()

            # 若試算表 S 欄（車主統編）是空的，
