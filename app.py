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
4. 機構專屬人員與班別配置紅線（請逐日精準計算）：
   - 每日照護人力標準（安養區 9 號不計入照護人力；「地」、「感」亦不計入白班人力）：
     * 每日「白班（白、白☆）」計入人力者需有 2～3 名（且早班＋白班合計頂多 3 人）。
     * 每日「早班（早）」需有 1 名。
     * 每日「小夜（小）」精準配置 1 名。
     * 每日「大夜（大）」精準配置 1 名。
   - 特殊人員限制：
     * 安養區 1 號（王韻寧）：每月安排 2 次「小夜（小）」，盡量排在同一個週末（週六、週日），其餘平日只上「白」或「排休」。
     * 安養區 9 號（王佳瑜）：只能上「白」（或「排休」），不輪值早、小、大夜，且目前不計入每日照護人力加總。
     * 致中組 10 號（林雅慧）：不輪值小夜與大夜；每月安排 2 天例假日（週六、週日）「白」，盡量排在同一個週末。
     * 安養區 6 號（許智淵）與感控 12 號（陳樹蘭）：除週六、週日例假日外，每週一至週五平日最少必須有 1 人出感控班（「感」）；12 號不輪值小夜與大夜。
5. 護理勞基法與基本安全防呆：
   - 避免「大夜」結束後隔天直接接「白」或「早」，大夜後請安排連續「排休」。
   - 避免連續工作超過 6 天未排休。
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

    candidate_models = [
        "gemini-4-hydrogen",
        "gemini-3.5-flash-lite",
        "gemini-3.8-flash",
    ]

    response = None
    used_model = ""
    last_error = None

    for model_name in candidate_models:
        try:
            response = client.models.generate_content(
                model=model_name,
                contents=prompt_content,
                config=types.GenerateContentConfig(
                    system_instruction=system_instruction,
                    response_mime_type="application/json",
                    response_schema=AIScheduleResponse,
                    temperature=0.2,
                ),
            )
            used_model = model_name
            break
        except Exception as e:
            last_error = e
            err_msg = str(e)
            if any(
                code in err_msg
                for code in [
                    "503",
                    "429",
                    "404",
                    "400",
                    "UNAVAILABLE",
                    "RESOURCE_EXHAUSTED",
                ]
            ):
                continue
            raise e

    if response is None:
        raise RuntimeError(
            f"所有備援模型目前皆忙碌中，請稍後再試。（最後錯誤：{last_error}）"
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
                    clean_val = (
                        val.strip() if val.strip() in SHIFT_OPTIONS else ""
                    )
                    new_df.at[idx, col_name] = clean_val

    note_with_model = (
        f"（使用模型：`{used_model}`）\n\n{result_data['reasoning']}"
    )
    return new_df, note_with_model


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
roc_year = st.session_state.year - 1911
st.title(
    f"臺北市立浩然敬老院保健養護組安養區 {roc_year} 年 {st.session_state.month} 月份 護理人員班表 ( {st.session_state.required_off}天 OFF )"
)

days_info = get_days_in_month(st.session_state.year, st.session_state.month)
day_cols = [str(d) for d, _, _ in days_info]

# ==========================================
# 編輯模式專區
# ==========================================
if st.session_state.is_admin:
    with st.expander("🤖 Gemini AI 智慧排班助手（點擊展開）", expanded=True):
        st.caption(
            "提示：系統會自動鎖定下方表格中「已經填好」的排休與班別，AI 只會針對「空白格」進行填補。"
        )
        default_prompt = (
            "1. 保留目前表格中已填寫的排休與班別不動。\n"
            "2. 安養區（2~8號）每日需有2-3名白班、1名早班、1 名小夜、1 名大夜照護人力。\n"
            "3. 致中組（10號）與感控（12號）不輪值小夜與大夜。\n"
            "4. 安養區9號只能上白班，但目前不算人力。\n"
            "5. 安養區6號與感控12號除禮拜六日例假日外，最少必須一人出感控班。\n"
            "6. 致中組10號每個月安排兩天例假日白班，盡量排在同一個周末。\n"
            "7. 安養區1號每個月上2次小夜班，盡量排在同一個周末，平日只上白班。\n"
            f"8. 每位同仁當月排休總天數盡量接近 {st.session_state.required_off} 天，大夜班結束後請安排連續排休。"
        )
        ai_prompt = st.text_area(
            "輸入本月排班規則與同仁需求：", value=default_prompt, height=210
        )

        c_ai1, c_ai2, _ = st.columns([1.5, 1.5, 4])
        with c_ai1:
            if st.button(
                "✨ 執行 AI 自動排班", type="primary", use_container_width=True
            ):
                with st.spinner(
                    "Gemini 正在計算最佳班表組合（若遇尖峰塞車將自動切換備援模型）..."
                ):
                    try:
                        st.session_state.backup_df = (
                            st.session_state.schedule_df.copy()
                        )
                        updated_df, reasoning = generate_ai_schedule(
                            st.session_state.schedule_df,
                            st.session_state.year,
                            st.session_state.month,
                            st.session_state.required_off,
                            ai_prompt,
                        )
                        st.session_state.schedule_df = updated_df
                        st.session_state.last_ai_note = reasoning
                        st.rerun()
                    except Exception as e:
                        st.error(f"AI 排班發生錯誤：{e}")
        with c_ai2:
            if st.session_state.backup_df is not None:
                if st.button("↩️ 還原 AI 排班前狀態", use_container_width=True):
                    st.session_state.schedule_df = (
                        st.session_state.backup_df.copy()
                    )
                    st.session_state.backup_df = None
                    st.rerun()

        if "last_ai_note" in st.session_state and st.session_state.last_ai_note:
            st.info(f"**AI 排班說明：** {st.session_state.last_ai_note}")

    # 代碼速填與對照表
    with st.expander("⌨️ 鍵盤代碼對照與整月速填工具（點擊展開）", expanded=False):
        st.markdown(
            "**代碼對照（表格內直接輸入代碼或選取皆可）：** "
            "`2`➡白 ｜ `3`➡排休 ｜ `4`➡早 ｜ `5`➡小 ｜ `6`➡大 ｜ `7`➡補 ｜ "
            "`8`➡地 ｜ `9`➡感 ｜ `\\2`➡休2 ｜ `*2`➡白☆ ｜ `11`➡公假 ｜ `12`➡颱 ｜ `R`➡重複前一天"
        )
        q_col1, q_col2, q_col3, q_col4 = st.columns([1.5, 1, 3.5, 1.2])
        staff_names = [
            f"{int(r['編號'])} - {r['姓名']}"
            for _, r in st.session_state.schedule_df.iterrows()
        ]
        with q_col1:
            target_staff = st.selectbox("選擇要速填的人員", options=staff_names)
        with q_col2:
            start_day = st.number_input(
                "起始日", min_value=1, max_value=len(days_info), value=1
            )
        with q_col3:
            code_seq = st.text_input(
                "輸入代碼序列（可用逗號分隔，如：2,2,3,4,5,6,R 或單碼連打如 223456）",
                placeholder="例如：3,3,2,2,2,R,3 或 6663322",
            )
        with q_col4:
            st.write("")
            st.write("")
            if st.button("⚡ 套用代碼", use_container_width=True):
                if code_seq.strip():
                    sid = int(target_staff.split(" - ")[0])
                    row_idx = st.session_state.schedule_df.index[
                        st.session_state.schedule_df["編號"] == sid
                    ].tolist()[0]

                    if "," in code_seq or " " in code_seq:
                        tokens = [
                            t.strip()
                            for t in code_seq.replace(" ", ",").split(",")
                            if t.strip()
                        ]
                    else:
                        tokens = list(code_seq.strip())

                    temp_df = st.session_state.schedule_df.copy()
                    for offset, token in enumerate(tokens):
                        target_d = start_day + offset
                        if target_d <= len(days_info):
                            temp_df.at[row_idx, str(target_d)] = token

                    st.session_state.schedule_df = normalize_schedule_codes(
                        temp_df, st.session_state.year, st.session_state.month
                    )
                    st.rerun()

    st.subheader(
        "✏️ 班表編輯區（點選儲存格可下拉選擇，或直接輸入代碼 `2`~`12` / `R` 自動轉換）"
    )

    display_edit_df = st.session_state.schedule_df.fillna("")

    column_config = {
        "分區": st.column_config.TextColumn("分區", width="small"),
        "編號": st.column_config.NumberColumn("編號", disabled=True, width="small"),
        "姓名": st.column_config.TextColumn("姓名", width="small"),
        "已公休天數": st.column_config.NumberColumn(
            "已公休天數", min_value=0, max_value=365, step=1, width="small"
        ),
        "公休": st.column_config.NumberColumn(
            "公休", min_value=0, max_value=365, step=1, width="small"
        ),
    }
    for d, wd, _ in days_info:
        column_config[str(d)] = st.column_config.SelectboxColumn(
            label=f"{d}\n({wd})",
            options=EDITOR_DROPDOWN_OPTIONS,
            width="small",
        )

    edited_df = st.data_editor(
        display_edit_df,
        column_config=column_config,
        hide_index=True,
        use_container_width=True,
        height=465,
        key="schedule_editor",
    )

    converted_df = normalize_schedule_codes(
        edited_df, st.session_state.year, st.session_state.month
    )
    if not converted_df.equals(st.session_state.schedule_df):
        st.session_state.schedule_df = converted_df
        st.rerun()
    else:
        st.session_state.schedule_df = converted_df

# ==========================================
# 即時視覺化預覽與統計表
# ==========================================
personal_stats, daily_stats = compute_statistics(
    st.session_state.schedule_df,
    st.session_state.year,
    st.session_state.month,
)

preview_df = pd.concat(
    [
        st.session_state.schedule_df[["分區", "編號", "姓名"] + day_cols],
        personal_stats,
    ],
    axis=1,
)

rename_map = {str(d): f"{d}({wd})" for d, wd, _ in days_info}
weekend_display_cols = {f"{d}({wd})" for d, wd, is_wk in days_info if is_wk}
preview_display_df = preview_df.rename(columns=rename_map)


def style_main_table(df_to_style: pd.DataFrame):
    styles = pd.DataFrame("", index=df_to_style.index, columns=df_to_style.columns)
    for col in df_to_style.columns:
        if col in weekend_display_cols:
            styles[col] += "background-color: #FFF5F5;"
        if col == "假日放假天數":
            styles[col] += "background-color: #F4B084; color: #9C0006; font-weight: bold;"
        elif col == "排休天數":
            styles[col] += "background-color: #FFFF00; color: #0000FF; font-weight: bold;"
        elif col in [
            "早班天數",
            "白班8-5天數",
            "小夜天數",
            "大夜天數",
            "已公休天數",
            "公休",
        ]:
            styles[col] += "color: #FF0000; font-weight: bold;"

    for r_idx in df_to_style.index:
        for col in rename_map.values():
            val = str(df_to_style.at[r_idx, col]).strip()
            if val == "排休":
                styles.at[r_idx, col] = (
                    "background-color: #A6A6A6; color: #FFFFFF; font-weight: bold;"
                )
            elif val == "大":
                styles.at[r_idx, col] += "color: #1F4E79; font-weight: bold;"
            elif val == "小":
                styles.at[r_idx, col] += "color: #375623; font-weight: bold;"
            elif val == "感":
                styles.at[r_idx, col] += "color: #7030A0; font-weight: bold;"
    return styles


st.subheader("📊 即時班表總覽與個人時數統計")
st.dataframe(
    preview_display_df.style.apply(style_main_table, axis=None),
    hide_index=True,
    use_container_width=True,
    height=465,
)

st.subheader("🚨 每日各班別照護人力檢核（排除9號與地/感｜早1、白2~3、小1、大1、平日感控≧1）")
daily_with_check = daily_stats.copy()

# 計算 6 號與 12 號的每日感控班（「感」）人數
ic_df = st.session_state.schedule_df[
    st.session_state.schedule_df["編號"].isin([6, 12])
]
ic_counts = {}
for d, _, _ in days_info:
    c = str(d)
    ic_counts[c] = sum(
        1 for val in ic_df[c].tolist() if str(val).strip() == "感"
    )
daily_with_check.loc["感控人力(6/12號)"] = pd.Series(ic_counts)

daily_display_df = daily_with_check.rename(columns=rename_map)


def style_daily_table(df_daily: pd.DataFrame):
    styles = pd.DataFrame("", index=df_daily.index, columns=df_daily.columns)
    for col in df_daily.columns:
        is_wk = col in weekend_display_cols

        # 白班照護人力：標準 2~3 人
        w_val = df_daily.at["白班照護人力", col]
        if w_val < 2:
            styles.at["白班照護人力", col] = (
                "background-color: #FF0000; color: #FFFFFF; font-weight: bold;"
            )
        elif w_val > 3:
            styles.at["白班照護人力", col] = (
                "background-color: #FFC000; color: #000000; font-weight: bold;"
            )

        # 早班照護人力：標準 1 人
        e_val = df_daily.at["早班照護人力", col]
        if e_val == 0:
            styles.at["早班照護人力", col] = (
                "background-color: #FF0000; color: #FFFFFF; font-weight: bold;"
            )
        elif e_val > 1:
            styles.at["早班照護人力", col] = (
                "background-color: #FFC000; color: #000000; font-weight: bold;"
            )

        # 小夜與大夜照護人力：標準 1 人
        for row_label in ["小夜照護人力", "大夜照護人力"]:
            val = df_daily.at[row_label, col]
            if val == 0:
                styles.at[row_label, col] = (
                    "background-color: #FF0000; color: #FFFFFF; font-weight: bold;"
                )
            elif val == 1:
                styles.at[row_label, col] = (
                    "background-color: #E2EFDA; color: #375623; font-weight: bold;"
                )
            elif val > 1:
                styles.at[row_label, col] = (
                    "background-color: #FFC000; color: #000000; font-weight: bold;"
                )

        # 感控人力(6/12號)：平日（非週末）至少 1 人出「感」
        ic_val = df_daily.at["感控人力(6/12號)", col]
        if not is_wk and ic_val == 0:
            styles.at["感控人力(6/12號)", col] = (
                "background-color: #FF0000; color: #FFFFFF; font-weight: bold;"
            )
        elif not is_wk and ic_val >= 1:
            styles.at["感控人力(6/12號)", col] = (
                "background-color: #E2EFDA; color: #375623; font-weight: bold;"
            )

    return styles


st.dataframe(
    daily_display_df.style.apply(style_daily_table, axis=None),
    use_container_width=True,
)

st.caption(
    "班別時間說明：地 / 白 08:30-17:00 ｜ 早 08:00-16:00 ｜ 小 16:00-24:00 ｜ 大 24:00-08:00"
)
