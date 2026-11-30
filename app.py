import json
import os
from google import genai
from google.genai import types
import pandas as pd
from pydantic import BaseModel, Field
from schedule_engine import (
    CODE_TO_SHIFT,
    EDITOR_DROPDOWN_OPTIONS,
    SHIFT_OPTIONS,
    compute_statistics,
    create_empty_schedule,
    export_to_excel,
    get_days_in_month,
    import_from_excel,
    normalize_schedule_codes,
)
import streamlit as st

st.set_page_config(
    page_title="臺北市立浩然敬老院 - 護理人員排班系統",
    page_icon="🏥",
    layout="wide",
)

# 初始化 Session State
if "is_admin" not in st.session_state:
    st.session_state.is_admin = False
if "year" not in st.session_state:
    st.session_state.year = 2027
if "month" not in st.session_state:
    st.session_state.month = 1
if "required_off" not in st.session_state:
    st.session_state.required_off = 11
if "schedule_df" not in st.session_state:
    st.session_state.schedule_df = create_empty_schedule(2027, 1)
if "backup_df" not in st.session_state:
    st.session_state.backup_df = None


class StaffScheduleItem(BaseModel):
    staff_id: int = Field(description="人員編號 (1~12)")
    name: str = Field(description="人員姓名")
    shifts: list[str] = Field(
        description="該員當月每日班別陣列，長度必須等於當月總天數，僅能使用合法班別代碼"
    )


class AIScheduleResponse(BaseModel):
    reasoning: str = Field(description="簡述本次排班考量的規則與人力分配邏輯")
    schedules: list[StaffScheduleItem]


def generate_ai_schedule(
    df: pd.DataFrame, year: int, month: int, required_off: int, user_prompt: str
) -> tuple[pd.DataFrame, str]:
    api_key = st.secrets.get("GEMINI_API_KEY") or os.environ.get(
        "GEMINI_API_KEY"
    )
    if not api_key:
        raise ValueError(
            "尚未設定 GEMINI_API_KEY，請至 Streamlit Secrets 新增。"
        )

    client = genai.Client(api_key=api_key)
    days_info = get_days_in_month(year, month)
    num_days = len(days_info)
    day_cols = [str(d) for d, _, _ in days_info]

    calendar_desc = ", ".join(
        [f"{d}日(週{wd})" for d, wd, _ in days_info]
    )

    current_state = []
    for _, row in df.iterrows():
        locked_shifts = {
            c: str(row[c]).strip()
            for c in day_cols
            if str(row[c]).strip() not in ["", "None", "nan"]
        }
        current_state.append({
            "staff_id": int(row["編號"]),
            "zone": row["分區"] if row["分區"] else "安養區",
            "name": row["姓名"],
            "locked_shifts": locked_shifts,
        })

    system_instruction = f"""
你是台灣長照機構（臺北市立浩然敬老院）的專業護理排班助手。
請根據使用者提供的文字規則與目前班表狀態，為 {year}年{month}月（共 {num_days} 天）生成完整班表。

【嚴格遵守規則】
1. 合法班別代碼僅限：{SHIFT_OPTIONS[1:]}（空白請用 ""，但請盡量將所有空格排滿班別或排休）。
2. locked_shifts 中已經填好的日期與班別「絕對不可更動」，必須原封不動保留在對應日期的位置。
3. 每位人員的 shifts 陣列長度必須精準等於 {num_days}（索引 0 代表 1 日，依序類推）。
4. 護理勞基法與基本安全防呆：
   - 避免「大夜」結束後隔天直接接「白」或「早」，大夜後建議安排「排休」或繼續「大」。
   - 避免連續工作超過 6 天未排休。
   - 「地」、「感」不計入白班照護人力。
"""

    prompt_content = f"""
【當月日期與星期對照】
{calendar_desc}

【當月應休天數目標】
{required_off} 天（排休）

【目前人員與已鎖定班別】
{json.dumps(current_state, ensure_ascii=False, indent=2)}

【排班者文字指令與規則】
{user_prompt}
"""

    response = client.models.generate_content(
        model="gemini-4-hydrogen",
        contents=prompt_content,
        config=types.GenerateContentConfig(
            system_instruction=system_instruction,
            response_mime_type="application/json",
            response_schema=AIScheduleResponse,
            temperature=0.2,
            thinking_config=types.ThinkingConfig(thinking_budget=1024),
        ),
    )

    result_data = json.loads(response.text)
    new_df = df.copy()

    for item in result_data["schedules"]:
        sid = item["staff_id"]
        shifts = item["shifts"]
        if len(shifts) != num_days:
            continue
        row_idx = new_df.index[new_df["編號"] == sid].tolist()
        if row_idx:
            idx = row_idx[0]
            for d_idx, val in enumerate(shifts):
                col_name = str(d_idx + 1)
                orig_val = str(df.at[idx, col_name]).strip()
                if orig_val not in ["", "None", "nan"]:
                    new_df.at[idx, col_name] = orig_val
                else:
                    clean_val = val.strip() if val.strip() in SHIFT_OPTIONS else ""
                    new_df.at[idx, col_name] = clean_val

    return new_df, result_data["reasoning"]


# ==========================================
# 側邊欄：權限管理、檔案匯入/匯出
# ==========================================
with st.sidebar:
    st.header("🔐 系統權限控制")
    if not st.session_state.is_admin:
        st.info("目前為【唯讀檢視模式】，僅供查詢班表。")
        pwd_input = st.text_input("輸入排班管理密碼以解鎖編輯", type="password")
        if st.button("解鎖編輯模式", use_container_width=True):
            correct_pwd = st.secrets.get("ADMIN_PASSWORD", "1234")
            if pwd_input == correct_pwd:
                st.session_state.is_admin = True
                st.rerun()
            else:
                st.error("密碼錯誤，無法進入編輯模式。")
    else:
        st.success("✅ 已解鎖【排班編輯模式】")
        if st.button("鎖定並返回檢視模式", use_container_width=True):
            st.session_state.is_admin = False
            st.rerun()

    st.divider()

    if st.session_state.is_admin:
        st.subheader("📅 班表月份設定")
        col_y, col_m = st.columns(2)
        with col_y:
            sel_year = st.number_input(
                "西元年",
                min_value=2024,
                max_value=2035,
                value=st.session_state.year,
            )
        with col_m:
            sel_month = st.selectbox(
                "月份",
                options=list(range(1, 13)),
                index=st.session_state.month - 1,
            )
        sel_off = st.number_input(
            "當月應休 (OFF 天數)",
            min_value=0,
            max_value=20,
            value=st.session_state.required_off,
        )

        if (
            sel_year != st.session_state.year
            or sel_month != st.session_state.month
        ):
            if st.button("切換月份（建立新空白表）", use_container_width=True):
                st.session_state.year = sel_year
                st.session_state.month = sel_month
                st.session_state.required_off = sel_off
                st.session_state.schedule_df = create_empty_schedule(
                    sel_year, sel_month
                )
                st.rerun()
        else:
            st.session_state.required_off = sel_off

        st.divider()
        st.subheader("📂 匯入舊班表 (.xlsx)")
        uploaded_file = st.file_uploader(
            "上傳本系統匯出的 Excel 繼續編輯", type=["xlsx"]
        )
        if uploaded_file is not None:
            if st.button("確認載入此檔案", use_container_width=True):
                try:
                    y, m, off, loaded_df = import_from_excel(
                        uploaded_file.read()
                    )
                    st.session_state.year = y
                    st.session_state.month = m
                    st.session_state.required_off = off
                    st.session_state.schedule_df = normalize_schedule_codes(
                        loaded_df, y, m
                    )
                    st.success(f"成功載入 {y-1911}年{m}月 班表！")
                    st.rerun()
                except Exception as e:
                    st.error(f"匯入失敗：{e}")

    st.divider()
    st.subheader("📥 匯出核章版 Excel")
    excel_bytes = export_to_excel(
        st.session_state.schedule_df,
        st.session_state.year,
        st.session_state.month,
        st.session_state.required_off,
    )
    roc_y = st.session_state.year - 1911
    st.download_button(
        label=f"下載 {roc_y}年{st.session_state.month}月 班表 (.xlsx)",
        data=excel_bytes,
        file_name=f"浩然敬老院_安養區班表_{roc_y}年{st.session_state.month}月.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )


# ==========================================
# 主畫面標題與班表顯示
# ==========================================
