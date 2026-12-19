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

            # 若試算表 S 欄（車主統編）是空的，但 R 欄有公司名稱，自動從對照表補齊統編
            if not curr_tax and curr_comp:
                for comp_name, tax_id in COMPANY_TAX_IDS.items():
                    if comp_name and (comp_name in curr_comp or comp_name[:4] in curr_comp):
                        curr_tax = tax_id
                        break

            owner_name = o1.text_input(
                "原被通知人姓名/公司名稱（AI自動帶入，可微調）",
                value=curr_comp,
                key=f"{section_prefix}_oname_{r}",
            )
            owner_id = o2.text_input(
                "原被通知人統編/證號（AI自動配對，可微調）",
                value=curr_tax,
                key=f"{section_prefix}_oid_{r}",
            )

        # 第四排：儲存按鈕 & 產生 Word 申請書按鈕
        btn1, btn2 = st.columns([1, 2])
        if btn1.button("💾 儲存進度與資料", key=f"{section_prefix}_save_{r}"):
            try:
                sheet.update_cell(r, 8, new_staff)    # H欄：負責專員（支援改派）
                sheet.update_cell(r, 9, new_red)      # I欄：是否收到紅單
                sheet.update_cell(r, 10, new_status)  # J欄：目前進度
                sheet.update_cell(r, 11, new_transfer)  # K欄：是否需轉責
                sheet.update_cell(r, 12, driver_name)   # L欄：駕駛人姓名
                sheet.update_cell(r, 13, f"{driver_id} / {driver_phone}")  # M欄
                sheet.update_cell(r, 15, mail_note)   # O欄：寄出備註
                sheet.update_cell(r, 17, new_due_str) # Q欄：到案日
                if new_transfer == "是（需轉責給客人）":
                    sheet.update_cell(r, 18, owner_name)  # R欄：車主名稱
                    sheet.update_cell(r, 19, owner_id)    # S欄：車主統編

                # 若進度改為「已寄出板橋」：同步把負責門市改為「板橋門市」，並自動壓上寄出時間
                if new_status == "已寄出板橋":
                    sheet.update_cell(r, 3, "板橋門市")  # C欄：負責門市
                    if not row["寄出時間"]:
                        sheet.update_cell(
                            r, 16, datetime.now().strftime("%Y-%m-%d %H:%M")
                        )  # P欄：寄出時間

                st.success("✅ 已更新至 Google 試算表！")
                st.rerun()
            except Exception as e:
                st.error(f"儲存失敗，請稍後再試：{e}")

        if new_transfer == "是（需轉責給客人）":
            if btn2.button(
                "📄 生成歸責實際駕駛人申請書 (Word)",
                key=f"{section_prefix}_docx_{r}",
                type="primary",
            ):
                if not os.path.exists("template.docx"):
                    st.error("找不到 template.docx 範本檔！請確認已上傳至 GitHub。")
                else:
                    try:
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
                    except Exception as e:
                        st.error(f"產生 Word 檔失敗：{e}")


# ==================== 側邊欄：專員登入 ====================
st.sidebar.title("👤 專員登入")
agent_name = st.sidebar.selectbox("請選擇你的名字（用於領單）", STAFF_LIST)
if st.sidebar.button("🔄 重新整理最新資料"):
    st.rerun()

st.title("🚗 多分店罰單轉責派工與追蹤系統")

df = load_data()
if df.empty:
    st.info("目前尚無任何罰單資料，請先在 LINE 群組上傳罰單照片。")
    st.stop()

sheet = get_sheet()

# ==================== 五大分頁 ====================
tab1, tab2, tab3, tab4, tab5 = st.tabs(
    [
        "🟡 待領單區（左營取單）",
        "🔵 左營處理中",
        "🟣 板橋處理中",
        "🟢 已處理案件",
        "📊 全公司總表查詢",
    ]
)

# ==================== 分頁一：待領單區（左營取單與分派） ====================
with tab1:
    pending_df = df[df["負責專員"] == ""]
    branches = ["全部"] + sorted(pending_df["來源分店"].unique().tolist())
    sel_branch = st.selectbox("依來源分店篩選", branches)

    if sel_branch != "全部":
        pending_df = pending_df[pending_df["來源分店"] == sel_branch]

    st.write(f"目前共有 **{len(pending_df)}** 張待領罰單（左營人員取單並分派門市）")
    for _, row in pending_df.iterrows():
        with st.container(border=True):
            c1, c2, c3, c4, c5 = st.columns([2, 2, 2.5, 1.8, 1.5])
            c1.markdown(f"**{row['來源分店']}**\n\n單號：`{row['單號']}`")
            c2.markdown(f"**車號：`{row['車號']}`**\n\n{row['違規時間']}")
            c3.markdown(f"地點：{row['違規地點']}\n\n收單時間：{row['收單時間']}")
            selected_branch = c4.selectbox(
                "分派負責門市",
                BRANCH_LIST,
                key=f"branch_{row['案件編號']}",
            )
            if c5.button(
                "🙋‍♂️ 取單並分派",
                key=f"claim_{row['案件編號']}",
                type="primary",
            ):
                r = int(row["row_idx"])
                now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
                init_status = "待左營寄出" if selected_branch == "板橋門市" else "處理中"
                sheet.update_cell(r, 3, selected_branch)  # C欄：負責門市
                sheet.update_cell(r, 8, agent_name)       # H欄：負責專員
                sheet.update_cell(r, 10, init_status)     # J欄：目前進度
                sheet.update_cell(r, 14, now_str)         # N欄：左營取單時間
                st.success(
                    f"已由 {agent_name} 取單並分派給「{selected_branch}」：{row['車號']}（取單時間：{now_str}）"
                )
                st.rerun()

# ==================== 分頁二：左營處理中 ====================
# 包含：左營門市且非「已寄出板橋／板橋已收到紅單」的未已處理案件 + 板橋門市「待左營寄出」案件
with tab2:
    zuoying_df = df[
        (df["負責專員"] != "")
        & (df["目前進度"] != "已處理")
        & (~df["目前進度"].isin(["已寄出板橋", "板橋已收到紅單"]))
        & (
            (df["來源分店"] == "左營門市")
            | ((df["來源分店"] == "板橋門市") & (df["目前進度"] == "待左營寄出"))
        )
    ]
    st.write(f"目前共有 **{len(zuoying_df)}** 張左營處理中／待寄出案件")
    if zuoying_df.empty:
        st.info("目前沒有左營處理中或待寄出的案件。")
    else:
        # ---------- 📦 批次寄出板橋專區 ----------
        with st.expander("📦 批次寄出板橋（一次勾選多張、統一填寫寄件單號與備註）", expanded=False):
            # 建立好辨識的顯示名稱對應到 row_idx
            option_map = {
                f"【{row['目前進度']}】 {row['車號']} ｜ 單號：{row['單號']}（專員：{row['負責專員']}）": int(row["row_idx"])
                for _, row in zuoying_df.iterrows()
            }
            selected_labels = st.multiselect(
                "選擇要一起寄出板橋的紅單（可多選）",
                options=list(option_map.keys()),
                key="batch_bq_select",
            )
            batch_note = st.text_input(
                "統一寄出備註（例如：郵局掛號單號）",
                placeholder="例如：12/19 郵局掛號寄板橋，單號 1234567890",
                key="batch_bq_note",
            )
            if st.button("🚀 一鍵批次標記為「已寄出板橋」", type="primary", key="batch_bq_btn"):
                if not selected_labels:
                    st.warning("請先勾選至少一張要寄出的紅單！")
                else:
                    try:
                        now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
                        for label in selected_labels:
                            r = option_map[label]
                            sheet.update_cell(r, 3, "板橋門市")      # C欄：負責門市
                            sheet.update_cell(r, 10, "已寄出板橋")   # J欄：目前進度
                            sheet.update_cell(r, 15, batch_note)    # O欄：寄出備註
                            sheet.update_cell(r, 16, now_str)       # P欄：寄出時間
                        st.success(f"✅ 已成功批次寄出 {len(selected_labels)} 張紅單至「🟣 板橋處理中」！")
                        st.rerun()
                    except Exception as e:
                        st.error(f"批次更新失敗，請稍後再試：{e}")

        for _, row in zuoying_df.iterrows():
            render_case_card(row, sheet, "zy")

# ==================== 分頁三：板橋處理中 ====================
# 只要進度是「已寄出板橋」或「板橋已收到紅單」，或負責門市為「板橋門市」且非「待左營寄出」「已處理」，一律顯示在這
with tab3:
    banqiao_df = df[
        (df["負責專員"] != "")
        & (df["目前進度"] != "已處理")
        & (
            df["目前進度"].isin(["已寄出板橋", "板橋已收到紅單"])
            | ((df["來源分店"] == "板橋門市") & (df["目前進度"] != "待左營寄出"))
        )
    ]
    st.write(f"目前共有 **{len(banqiao_df)}** 張板橋處理中案件（左營已寄出／已收件）")
    if banqiao_df.empty:
        st.info("目前沒有板橋處理中的案件。")
    else:
        for _, row in banqiao_df.iterrows():
            render_case_card(row, sheet, "bq")

# ==================== 分頁四：已處理案件 ====================
with tab4:
    done_df = df[df["目前進度"] == "已處理"]
    st.write(f"目前共有 **{len(done_df)}** 張已處理案件")
    if done_df.empty:
        st.info("目前尚無「已處理」的案件。")
    else:
        st.dataframe(done_df.drop(columns=["row_idx"]), use_container_width=True)

# ==================== 分頁五：總表查詢 ====================
with tab5:
    st.dataframe(df.drop(columns=["row_idx"]), use_container_width=True)
