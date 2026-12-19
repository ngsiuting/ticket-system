import os
from datetime import datetime, date, timedelta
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
    "已告知客人，待客人支付",
    "協助客人付款",
    "已印轉責單待寄",
    "已寄監理站",
    "已結案",
    "已處理",
]
TRANSFER_OPTS = ["", "是（需轉責給客人）", "否（不需轉責/公司處理）"]
PAYMENT_METHODS = ["", "轉帳", "現金", "刷卡", "LINE Pay", "TAPPAY", "其他"]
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


def match_company_tax_id(owner_name):
    """依據車主名稱自動配對統編（支援簡寫或不同尾字，如『尚御國際有限公司』）"""
    name = str(owner_name or "").strip()
    if not name:
        return ""
    for comp_name, tax_id in COMPANY_TAX_IDS.items():
        if comp_name and (comp_name in name or comp_name[:4] in name):
            return tax_id
    if "尚御" in name:
        return "96776000"
    if "尚允" in name:
        return "96847510"
    if "尚鼎" in name:
        return "50850836"
    if "地然" in name:
        return "50802877"
    if "赫日" in name:
        return "83786580"
    if "赫茲" in name:
        return "53900070" if "國際" in name else "23384513"
    return ""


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
        for col in [
            "左營取單時間",
            "寄出備註",
            "寄出時間",
            "到案日",
            "車主名稱",
            "車主統編",
            "罰單金額",
            "通知客人支付時間",
            "客人支付時間",
            "客人支付方式",
            "客人支付金額",
            "我方繳費時間",
            "請款時間",
        ]:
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
            d_col2.markdown(
                f"<br><span style='color:#d93025; font-weight:bold;'>🔴 注意：距離到期僅剩 {days_left} 天（2 週內急件）</span>",
                unsafe_allow_html=True,
            )

        # 自動生成通知客人訊息（AI 自動帶入金額，一鍵複製）
        st.markdown("##### 💬 通知客人訊息（點右上角即可一鍵複製）")
        msg_col1, msg_col2 = st.columns([1.2, 2.8])
        default_amount = str(row.get("罰單金額", "")).strip() or "1200"
        msg_amount = msg_col1.text_input(
            "罰單金額（AI 自動帶入，可微調）",
            value=default_amount,
            key=f"{section_prefix}_msg_amt_{r}",
        )
        # 計算繳費期限：到案日前 14 天，轉成民國年 YYY/MM/DD
        if selected_due_date:
            pay_deadline = selected_due_date - timedelta(days=14)
            roc_deadline = f"{pay_deadline.year - 1911}/{pay_deadline.strftime('%m/%d')}"
        else:
            roc_deadline = "YYY/MM/DD"

        # 帶入車號、違規日期與統編
        plate_str = str(row.get("車號", "")).strip()
        vio_time_str = str(row.get("違規時間", "")).strip()
        owner_name_for_msg = str(row.get("車主名稱", "")).strip()
        tax_id_for_msg = str(row.get("車主統編", "")).strip() or match_company_tax_id(owner_name_for_msg)

        customer_msg = (
            f"您好，您有於向本公司承租車輛{plate_str}，有收到您在{vio_time_str}的違規罰單，照片提供給您看。\n\n"
            f"請於{roc_deadline}前至四大超商完成補單並繳費，若期限內未繳納，此罰單將移轉到您的名下，提醒您記點達6點會被吊銷駕照唷!\n\n"
            f'於四大超商多功能事務機輸入"車號"及"統編"即可完成補單唷!\n'
            f"車號：{plate_str}\n"
            f"統編：{tax_id_for_msg}\n"
            f"罰單金額：NT${msg_amount}"
        )
        msg_col2.code(customer_msg, language="text")

        # 第二排：寄出備註與寄出時間（只有選了「已寄出板橋」或已有寄出紀錄時才顯示）
        mail_note = str(row["寄出備註"])
        if new_status in ["已寄出板橋", "板橋已收到紅單"] or mail_note or row["寄出時間"]:
            st.markdown("##### 📦 寄出備註（左營寄出板橋紅單 / 寄件單號紀錄）")
            m1, m2 = st.columns([3, 1.2])
            mail_note = m1.text_input(
                "寄出備註",
                value=mail_note,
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

        # 第二排之二：協助客人付款紀錄（選了「協助客人付款」或已有紀錄時展開）
        notify_pay_time = str(row.get("通知客人支付時間", "")).strip()
        cust_pay_time = str(row.get("客人支付時間", "")).strip()
        cust_pay_method = str(row.get("客人支付方式", "")).strip()
        cust_pay_amount = str(row.get("客人支付金額", "")).strip()
        our_pay_time = str(row.get("我方繳費時間", "")).strip()
        claim_time = str(row.get("請款時間", "")).strip()

        if new_status == "協助客人付款" or any(
            [notify_pay_time, cust_pay_time, cust_pay_method, cust_pay_amount, our_pay_time, claim_time]
        ):
            st.markdown("##### 💳 協助客人付款紀錄與統計")

            def _parse_date(val):
                s = str(val or "").strip()
                if not s:
                    return None
                try:
                    return datetime.strptime(s[:10], "%Y-%m-%d").date()
                except ValueError:
                    return None

            p1, p2, p3 = st.columns(3)
            notify_pay_date = p1.date_input(
                "1. 通知客人支付日期",
                value=_parse_date(notify_pay_time),
                format="YYYY-MM-DD",
                key=f"{section_prefix}_npay_{r}",
            )
            notify_pay_time = notify_pay_date.strftime("%Y-%m-%d") if notify_pay_date else ""

            cust_pay_date = p2.date_input(
                "2. 客人支付日期",
                value=_parse_date(cust_pay_time),
                format="YYYY-MM-DD",
                key=f"{section_prefix}_cpay_{r}",
            )
            cust_pay_time = cust_pay_date.strftime("%Y-%m-%d") if cust_pay_date else ""

            method_idx = PAYMENT_METHODS.index(cust_pay_method) if cust_pay_method in PAYMENT_METHODS else 0
            cust_pay_method = p3.selectbox(
                "3. 客人支付方式",
                PAYMENT_METHODS,
                index=method_idx,
                key=f"{section_prefix}_pmeth_{r}",
            )

            p4, p5, p6 = st.columns(3)
            cust_pay_amount = p4.text_input(
                "4. 客人支付金額",
                value=cust_pay_amount or msg_amount,
                placeholder="例如：1200",
                key=f"{section_prefix}_pamt_{r}",
            )
            our_pay_date = p5.date_input(
                "5. 我們什麼時候繳費（日期）",
                value=_parse_date(our_pay_time),
                format="YYYY-MM-DD",
                key=f"{section_prefix}_opay_{r}",
            )
            our_pay_time = our_pay_date.strftime("%Y-%m-%d") if our_pay_date else ""

            claim_date = p6.date_input(
                "6. 請款日期",
                value=_parse_date(claim_time),
                format="YYYY-MM-DD",
                key=f"{section_prefix}_claimt_{r}",
            )
            claim_time = claim_date.strftime("%Y-%m-%d") if claim_date else ""

        # 第三排：若需轉責給客人，展開歸責資料填寫
        driver_name = str(row["駕駛人姓名"])
        driver_id = ""
        driver_phone = ""
        owner_name = str(row.get("車主名稱", "")).strip()
        owner_id = str(row.get("車主統編", "")).strip() or match_company_tax_id(owner_name)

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
            owner_name = o1.text_input(
                "原被通知人姓名/公司名稱（AI自動帶入，可微調）",
                value=owner_name,
                key=f"{section_prefix}_oname_{r}",
            )
            # 若試算表 S 欄為空或使用者修改了公司名稱，自動模糊比對統編
            auto_tax = owner_id if owner_id else match_company_tax_id(owner_name)
            owner_id = o2.text_input(
                "原被通知人統編/證號（AI自動配對，可微調）",
                value=auto_tax,
                key=f"{section_prefix}_oid_{r}",
            )

        btn1, btn2 = st.columns([1, 2])
        if btn1.button("💾 儲存進度與資料", key=f"{section_prefix}_save_{r}"):
            if new_status == "已寄出板橋":
                sheet.update_cell(r, 3, "板橋門市")  # C欄：同步更新負責門市
                if not row["寄出時間"]:
                    sheet.update_cell(r, 16, datetime.now().strftime("%Y-%m-%d %H:%M"))  # P欄：寄出時間
            sheet.update_cell(r, 8, new_staff)     # H欄：負責專員
            sheet.update_cell(r, 9, new_red)       # I欄：是否收到紅單
            sheet.update_cell(r, 10, new_status)   # J欄：目前進度
            sheet.update_cell(r, 11, new_transfer) # K欄：是否需轉責
            sheet.update_cell(r, 12, driver_name)  # L欄：駕駛人姓名
            sheet.update_cell(r, 13, f"{driver_id} / {driver_phone}")  # M欄：證號與電話
            sheet.update_cell(r, 15, mail_note)    # O欄：寄出備註
            sheet.update_cell(r, 17, new_due_str)  # Q欄：到案日
            sheet.update_cell(r, 18, owner_name)   # R欄：車主名稱
            sheet.update_cell(r, 19, owner_id)     # S欄：車主統編
            sheet.update_cell(r, 20, msg_amount)   # T欄：罰單金額
            sheet.update_cell(r, 21, notify_pay_time) # U欄：通知客人支付時間
            sheet.update_cell(r, 22, cust_pay_time)   # V欄：客人支付時間
            sheet.update_cell(r, 23, cust_pay_method) # W欄：客人支付方式
            sheet.update_cell(r, 24, cust_pay_amount) # X欄：客人支付金額
            sheet.update_cell(r, 25, our_pay_time)    # Y欄：我方繳費時間
            sheet.update_cell(r, 26, claim_time)      # Z欄：請款時間
            st.success("✅ 已更新至 Google 試算表！")
            st.rerun()

        if new_transfer == "是（需轉責給客人）":
            if btn2.button("📄 生成歸責實際駕駛人申請書 (Word)", key=f"{section_prefix}_pdf_{r}", type="primary"):
                if not os.path.exists("template.docx"):
                    st.error("找不到 template.docx 範本檔！")
                else:
                    now = datetime.now()
                    apply_date = f"{now.year - 1911} 年 {now.month} 月 {now.day} 日"
                    doc = DocxTemplate("template.docx")
                    doc.render(
                        {
                            "apply_date": apply_date,
                            "plate_no": str(row["車號"]),
                            "ticket_no": str(row["單號"]),
                            "owner_name": owner_name,
                            "owner_id": owner_id,
                            "owner_phone": "07-345-7900",
                            "driver_name": driver_name,
                            "driver_id": driver_id,
                            "driver_phone": driver_phone,
                        }
                    )
                    tmp_docx = f"temp_{row['案件編號']}.docx"
                    doc.save(tmp_docx)
                    dl_name = f"歸責申請書_{row['車號']}_{driver_name}.docx"
                    with open(tmp_docx, "rb") as f:
                        st.download_button(
                            label=f"⬇️ 點擊下載 {dl_name}",
                            data=f.read(),
                            file_name=dl_name,
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            key=f"{section_prefix}_dl_{r}",
                        )
                    os.remove(tmp_docx)


# ==================== 主畫面開始 ====================
st.title("🚗 多分店罰單轉責派工系統")

with st.sidebar:
    st.header("專員設定")
    current_user = st.selectbox("選擇目前操作專員", STAFF_LIST, key="sidebar_user")
    if st.button("🔄 重新整理最新資料", use_container_width=True):
        st.rerun()

df = load_data()
if df.empty:
    st.info("目前試算表尚無罰單資料。")
    st.stop()

sheet = get_sheet()

tab1, tab2, tab3, tab4, tab5 = st.tabs(
    ["🟡 待領單 / 分派", "🔵 左營處理中", "🟣 板橋處理中", "🟢 已處理案件", "📊 全公司總表查詢"]
)

# ==================== 分頁一：待領單 / 分派 ====================
with tab1:
    pending_df = df[df["負責專員"] == ""]
    st.write(f"目前共有 **{len(pending_df)}** 張待領單紅單")
    for _, row in pending_df.iterrows():
        r = int(row["row_idx"])
        with st.container(border=True):
            c1, c2, c3, c4 = st.columns([2, 2, 2.5, 2.5])
            c1.markdown(f"**{row['來源分店']}**\n\n單號：`{row['單號']}`")
            c2.markdown(f"**車號：`{row['車號']}`**\n\n{row['違規時間']}")
            c3.markdown(f"地點：{row['違規地點']}\n\n到案日：`{row['到案日'] if row['到案日'] else '未辨識'}`")
            with c4:
                default_staff_idx = STAFF_LIST.index(current_user) if current_user in STAFF_LIST else 0
                sel_staff = st.selectbox("左營取單人員", STAFF_LIST, index=default_staff_idx, key=f"claim_staff_{r}")
                sel_branch = st.selectbox("分派負責門市", BRANCH_LIST, key=f"claim_branch_{r}")
                if st.button("🙋‍♂️ 取單並分派", key=f"claim_btn_{r}", type="primary"):
                    pickup_now = datetime.now().strftime("%Y-%m-%d %H:%M")
                    init_status = "待左營寄出" if sel_branch == "板橋門市" else "處理中"
                    sheet.update_cell(r, 3, sel_branch)   # C欄：負責門市
                    sheet.update_cell(r, 8, sel_staff)    # H欄：負責專員
                    sheet.update_cell(r, 10, init_status) # J欄：目前進度
                    sheet.update_cell(r, 14, pickup_now)  # N欄：左營取單時間
                    st.success(f"✅ 已由 {sel_staff} 取單並分派給 {sel_branch}！")
                    st.rerun()

# ==================== 分頁二：左營處理中 ====================
with tab2:
    zuoying_df = df[
        (df["負責專員"] != "")
        & (df["目前進度"] != "已處理")
        & (~df["目前進度"].isin(["已寄出板橋", "板橋已收到紅單"]))
        & (
            (df["來源分店"] == "左營門市")
            | (df["目前進度"] == "待左營寄出")
        )
    ]

    # 批次寄出板橋操作區
    if not zuoying_df.empty:
        with st.expander("📦 批次寄出板橋（一鍵更新多張紅單）", expanded=False):
            options_map = {
                f"{row['車號']} ｜ {row['單號']} ｜ {row['目前進度']} (列{int(row['row_idx'])})": int(row["row_idx"])
                for _, row in zuoying_df.iterrows()
            }
            selected_labels = st.multiselect(
                "勾選要一起寄出板橋的紅單",
                options=list(options_map.keys()),
                key="batch_mail_select",
            )
            batch_note = st.text_input(
                "統一填寫寄出備註",
                placeholder="例如：12/19 郵局掛號寄板橋，單號 1234567890",
                key="batch_mail_note",
            )
            if st.button("🚀 一鍵批次寄出板橋", type="primary", key="batch_mail_btn"):
                if not selected_labels:
                    st.warning("請先勾選至少一張紅單！")
                else:
                    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
                    for label in selected_labels:
                        rr = options_map[label]
                        sheet.update_cell(rr, 3, "板橋門市")
                        sheet.update_cell(rr, 10, "已寄出板橋")
                        if batch_note:
                            sheet.update_cell(rr, 15, batch_note)
                        sheet.update_cell(rr, 16, now_str)
                    st.success(f"✅ 已成功批次寄出 {len(selected_labels)} 張紅單至板橋！")
                    st.rerun()

    st.write(f"目前共有 **{len(zuoying_df)}** 張左營處理中（含待左營寄出之板橋紅單）")
    for _, row in zuoying_df.iterrows():
        render_case_card(row, sheet, "zy")

# ==================== 分頁三：板橋處理中 ====================
with tab3:
    banqiao_df = df[
        (df["負責專員"] != "")
        & (df["目前進度"] != "已處理")
        & (
            (df["目前進度"].isin(["已寄出板橋", "板橋已收到紅單"]))
            | (
                (df["來源分店"] == "板橋門市")
                & (df["目前進度"] != "待左營寄出")
            )
        )
    ]
    st.write(f"目前共有 **{len(banqiao_df)}** 張板橋處理中案件")
    for _, row in banqiao_df.iterrows():
        render_case_card(row, sheet, "bq")

# ==================== 分頁四：已處理案件 ====================
with tab4:
    done_df = df[df["目前進度"] == "已處理"]
    if done_df.empty:
        st.info("目前尚無已處理案件。")
    else:
        st.dataframe(done_df.drop(columns=["row_idx"]), use_container_width=True)

# ==================== 分頁五：全公司總表查詢 ====================
with tab5:
    st.dataframe(df.drop(columns=["row_idx"]), use_container_width=True)
