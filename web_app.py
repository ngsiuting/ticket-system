import subprocess
import streamlit as st
import pandas as pd
import gspread
from google.oauth2.service_account import Credentials
from datetime import datetime
import os
from docxtpl import DocxTemplate

st.set_page_config(page_title="罰單轉責派工系統", layout="wide")

GOOGLE_SHEET_NAME = "罰單轉責管理總表"

@st.cache_resource
def get_sheet():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive"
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
    # 補齊每列長度，避免有些儲存格後面是空的
    rows = [r + [""] * (len(headers) - len(r)) for r in all_values[1:]]
    df = pd.DataFrame(rows, columns=headers)
    if not df.empty:
        # 記住 Google Sheet 原本的列號（第 1 列是標題，資料從第 2 列開始）
        df["row_idx"] = df.index + 2
        # 確保新增的 3 個欄位即使在舊資料中還沒填也不會報錯
        for col in ["左營取單時間", "寄出備註", "寄出時間"]:
            if col not in df.columns:
                df[col] = ""
    return df

# 固定選項清單
STAFF_LIST = ["Sam", "Pocky", "溫溫", "Jerry", "Sue", "紹謙"]
BRANCH_LIST = ["左營門市", "板橋門市"]
STATUS_OPTS = ["處理中", "待左營寄出", "已寄出板橋", "待客人補件", "已印轉責單待寄", "已寄監理站", "已結案", "已處理"]

# 側邊欄：專員身分切換（改為下拉選單）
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

# 四大分頁
tab1, tab2, tab3, tab4 = st.tabs(["🟡 待領單區（左營取單）", "🔵 我的案件（處理與轉責）", "🟢 已處理案件", "📊 全公司總表查詢"])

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
                key=f"branch_{row['案件編號']}"
            )
            if c5.button("🙋‍♂️ 取單並分派", key=f"claim_{row['案件編號']}", type="primary"):
                r = int(row["row_idx"])
                now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
                init_status = "待左營寄出" if selected_branch == "板橋門市" else "處理中"
                sheet.update_cell(r, 3, selected_branch)  # C欄：負責門市
                sheet.update_cell(r, 8, agent_name)       # H欄：負責專員
                sheet.update_cell(r, 10, init_status)     # J欄：目前進度
                sheet.update_cell(r, 14, now_str)         # N欄：左營取單時間
                st.success(f"已由 {agent_name} 取單並分派給「{selected_branch}」：{row['車號']}（取單時間：{now_str}）")
                st.rerun()

# ==================== 分頁二：我的案件（排除「已處理」） ====================
with tab2:
    my_df = df[(df["負責專員"] == agent_name) & (df["目前進度"] != "已處理")]
    if my_df.empty:
        st.info("你目前沒有處理中的案件，請先至「待領單區」領單，或至「已處理案件」查看歷史資料。")
    else:
        for _, row in my_df.iterrows():
            r = int(row["row_idx"])
            pickup_time = row["左營取單時間"] if row["左營取單時間"] else "尚未記錄"
            with st.expander(f"【{row['目前進度']}】 {row['來源分店']} ｜ 車號：{row['車號']} ｜ 單號：{row['單號']}（左營取單：{pickup_time}）", expanded=True):
                col_a, col_b, col_c = st.columns(3)
                
                # 1. 是否收到實體紅單
                red_ticket_opts = ["未收到", "已收到實體紅單", "電子通知單"]
                curr_red = row["是否收到紅單"] if row["是否收到紅單"] in red_ticket_opts else "未收到"
                new_red = col_a.selectbox("是否收到紅單", red_ticket_opts, index=red_ticket_opts.index(curr_red), key=f"red_{r}")
                
                # 2. 目前進度（含「待左營寄出」、「已寄出板橋」、「已處理」）
                curr_status = row["目前進度"] if row["目前進度"] in STATUS_OPTS else "處理中"
                new_status = col_b.selectbox("目前進度", STATUS_OPTS, index=STATUS_OPTS.index(curr_status), key=f"status_{r}")
                
                # 3. 是否需要轉責
                transfer_opts = ["", "是（需轉責給客人）", "否（不需轉責/公司處理）"]
                curr_transfer = row["是否需轉責"] if row["是否需轉責"] in transfer_opts else ""
                new_transfer = col_c.selectbox("是否需要轉責", transfer_opts, index=transfer_opts.index(curr_transfer), key=f"trans_{r}")

                # 寄出備註（特別用於左營寄出板橋紅單時記錄）
                st.markdown("##### 📦 寄出備註（左營寄出板橋紅單 / 寄件單號紀錄）")
                m1, m2 = st.columns([3, 1.2])
                mail_note = m1.text_input(
                    "寄出備註",
                    value=str(row["寄出備註"]),
                    placeholder="例如：12/19 郵局掛號寄板橋，單號 1234567890",
                    key=f"mail_note_{r}"
                )
                mail_time_display = str(row["寄出時間"]) if row["寄出時間"] else "尚未記錄"
                m2.text_input("寄出時間", value=mail_time_display, disabled=True, key=f"mail_time_show_{r}")

                # 當選擇「需要轉責」時，展開客人資料輸入框
                driver_name = row["駕駛人姓名"]
                driver_id = ""
                driver_phone = ""
                owner_name = ""
                owner_id = ""

                if new_transfer == "是（需轉責給客人）":
                    st.markdown("##### 📝 填寫歸責駕駛人（客人）資料")
                    d1, d2, d3 = st.columns(3)
                    driver_name = d1.text_input("駕駛人姓名", value=str(row["駕駛人姓名"]), key=f"dname_{r}")
                    driver_id = d2.text_input("駕駛人身分(居留)證字號/護照", value="", key=f"did_{r}")
                    driver_phone = d3.text_input("駕駛人電話", value="", key=f"dphone_{r}")

                    o1, o2 = st.columns(2)
                    owner_name = o1.text_input("原被通知人姓名/公司名稱（選填）", value="", key=f"oname_{r}")
                    owner_id = o2.text_input("原被通知人統編/證號（選填）", value="", key=f"oid_{r}")

                btn1, btn2 = st.columns([1, 2])
                if btn1.button("💾 儲存進度與資料", key=f"save_{r}"):
                    sheet.update_cell(r, 9, new_red)
                    sheet.update_cell(r, 10, new_status)
                    sheet.update_cell(r, 11, new_transfer)
                    sheet.update_cell(r, 12, driver_name)
                    sheet.update_cell(r, 13, f"{driver_id} / {driver_phone}")
                    sheet.update_cell(r, 15, mail_note)  # O欄：寄出備註
                    # 如果進度改成「已寄出板橋」且原本還沒有寄出時間，自動幫你壓上當下時間
                    if new_status == "已寄出板橋" and not row["寄出時間"]:
                        sheet.update_cell(r, 16, datetime.now().strftime("%Y-%m-%d %H:%M"))  # P欄：寄出時間
                    st.success("已更新至 Google 試算表！")
                    st.rerun()

                if new_transfer == "是（需轉責給客人）":
                    if btn2.button("📄 生成歸責實際駕駛人申請書 (Word)", key=f"pdf_{r}", type="primary"):
                        if not os.path.exists("template.docx"):
                            st.error("找不到 template.docx 範本檔！")
                        else:
                            now = datetime.now()
                            apply_date = f"{now.year - 1911} 年 {now.month} 月 {now.day} 日"
                            doc = DocxTemplate("template.docx")
                            doc.render({
                                "apply_date": apply_date,
                                "plate_no": str(row["車號"]),
                                "ticket_no": str(row["單號"]),
                                "owner_name": owner_name,
                                "owner_id": owner_id,
                                "owner_phone": "07-345-7900",
                                "driver_name": driver_name,
                                "driver_id": driver_id,
                                "driver_phone": driver_phone,
                            })
                            tmp_docx = f"temp_{row['案件編號']}.docx"
                            doc.save(tmp_docx)
                            dl_name = f"歸責申請書_{row['車號']}_{driver_name}.docx"
                            with open(tmp_docx, "rb") as f:
                                st.download_button(
                                    label=f"⬇️ 點擊下載 {dl_name}",
                                    data=f.read(),
                                    file_name=dl_name,
                                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                    key=f"dl_{r}"
                                )
                            os.remove(tmp_docx)

# ==================== 分頁三：已處理案件 ====================
with tab3:
    done_df = df[df["目前進度"] == "已處理"]
    st.write(f"目前共有 **{len(done_df)}** 張已處理案件")
    if done_df.empty:
        st.info("目前尚無「已處理」的案件。")
    else:
        st.dataframe(done_df.drop(columns=["row_idx"]), use_container_width=True)

# ==================== 分頁四：總表查詢 ====================
with tab4:
    st.dataframe(df.drop(columns=["row_idx"]), use_container_width=True)
