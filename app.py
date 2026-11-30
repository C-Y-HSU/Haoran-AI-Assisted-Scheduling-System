import calendar
import io
import json
from typing import Dict, List, Tuple
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

# 正式班別代碼
SHIFT_OPTIONS = [
    "",
    "白",
    "排休",
    "早",
    "小",
    "大",
    "補",
    "地",
    "感",
    "休2",
    "白☆",
    "公假",
    "颱",
]

# 原系統鍵盤代碼對照表（支援數字與符號輸入）
CODE_TO_SHIFT = {
    "2": "白",
    "3": "排休",
    "4": "早",
    "5": "小",
    "6": "大",
    "7": "補",
    "8": "地",
    "9": "感",
    "\\2": "休2",
    "/2": "休2",
    "*2": "白☆",
    "11": "公假",
    "12": "颱",
    "0": "",
}

# 給編輯器下拉選單使用的選項清單
EDITOR_DROPDOWN_OPTIONS = (
    SHIFT_OPTIONS + [k for k in CODE_TO_SHIFT.keys() if k != "0"] + ["R", "r"]
)

WEEKDAY_MAP = {0: "一", 1: "二", 2: "三", 3: "四", 4: "五", 5: "六", 6: "日"}

# 初始人員名單
DEFAULT_STAFF = [
    {"分區": "", "編號": 1, "姓名": "王韻寧", "已公休天數": 0, "公休": 30},
    {"分區": "", "編號": 2, "姓名": "陳盈利", "已公休天數": 0, "公休": 30},
    {"分區": "", "編號": 3, "姓名": "張麗貞", "已公休天數": 0, "公休": 41},
    {"分區": "", "編號": 4, "姓名": "韋祐新", "已公休天數": 0, "公休": 14},
    {"分區": "", "編號": 5, "姓名": "林昱璇", "已公休天數": 0, "公休": 30},
    {"分區": "", "編號": 6, "姓名": "許智淵", "已公休天數": 0, "公休": 30},
    {"分區": "", "編號": 7, "姓名": "陳帝云", "已公休天數": 0, "公休": 38},
    {"分區": "", "編號": 8, "姓名": "楊舒婷", "已公休天數": 0, "公休": 28},
    {"分區": "", "編號": 9, "姓名": "王佳瑜", "已公休天數": 0, "公休": 0},
    {"分區": "致中組", "編號": 10, "姓名": "林雅慧", "已公休天數": 0, "公休": 28},
    {"分區": "致中組", "編號": 11, "姓名": "賴稟諭", "已公休天數": 0, "公休": 41},
    {"分區": "感控", "編號": 12, "姓名": "陳樹蘭", "已公休天數": 0, "公休": 30},
]


def get_days_in_month(year: int, month: int) -> List[Tuple[int, str, bool]]:
    """取得該月每日資訊: (日, 星期中文, 是否為週末)"""
    num_days = calendar.monthrange(year, month)[1]
    days_info = []
    for d in range(1, num_days + 1):
        wd = calendar.weekday(year, month, d)
        days_info.append((d, WEEKDAY_MAP[wd], wd >= 5))
    return days_info


def normalize_schedule_codes(
    df: pd.DataFrame, year: int, month: int
) -> pd.DataFrame:
    """將表格中的數字代碼（如 2, 3, *2, R）自動轉換為正式中文班別"""
    days_info = get_days_in_month(year, month)
    day_cols = [str(d) for d, _, _ in days_info]
    clean_df = df.copy()

    for idx in clean_df.index:
        for d_idx, col in enumerate(day_cols):
            raw_val = clean_df.at[idx, col]
            if pd.isna(raw_val) or str(raw_val).strip() in ["", "None", "nan"]:
                clean_df.at[idx, col] = ""
                continue

            val_str = str(raw_val).strip()
            if val_str.upper() == "R":
                if d_idx > 0:
                    prev_col = day_cols[d_idx - 1]
                    clean_df.at[idx, col] = clean_df.at[idx, prev_col]
                else:
                    clean_df.at[idx, col] = ""
            elif val_str in CODE_TO_SHIFT:
                clean_df.at[idx, col] = CODE_TO_SHIFT[val_str]
            elif val_str in SHIFT_OPTIONS:
                clean_df.at[idx, col] = val_str
            else:
                clean_df.at[idx, col] = ""

    return clean_df


def create_empty_schedule(year: int, month: int) -> pd.DataFrame:
    """建立空白月班表 DataFrame"""
    days_info = get_days_in_month(year, month)
    rows = []
    for staff in DEFAULT_STAFF:
        row = {
            "分區": staff["分區"],
            "編號": staff["編號"],
            "姓名": staff["姓名"],
        }
        for d, _, _ in days_info:
            row[str(d)] = ""
        row["已公休天數"] = staff["已公休天數"]
        row["公休"] = staff["公休"]
        rows.append(row)
    return pd.DataFrame(rows)


def compute_statistics(
    df: pd.DataFrame, year: int, month: int
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """計算右側個人統計欄位與下方每日各班別照護人力

    規則：
    - 白班照護人力：計入「白」、「白☆」，但排除「地」、「感」以及安養區 9 號（王佳瑜）
    - 早班照護人力：計入「早」（排除 9 號）
    - 小夜／大夜照護人力：計入「小」、「大」（排除 9 號）
    - 假日放假天數：週末排休/休2/公假之天數
    - 排休天數：排休、休2 總天數
    """
    days_info = get_days_in_month(year, month)
    day_cols = [str(d) for d, _, _ in days_info]
    weekend_cols = {str(d) for d, _, is_wk in days_info if is_wk}

    stat_rows = []
    for _, r in df.iterrows():
        shifts = [str(r.get(c, "")).strip() for c in day_cols]
        early_cnt = shifts.count("早")
        day_cnt = shifts.count("白") + shifts.count("白☆")
        evening_cnt = shifts.count("小")
        night_cnt = shifts.count("大")
        off_cnt = shifts.count("排休") + shifts.count("休2")

        holiday_off_cnt = sum(
            1
            for c in weekend_cols
            if str(r.get(c, "")).strip() in ["排休", "休2", "公假"]
        )

        stat_rows.append({
            "早班天數": early_cnt,
            "白班8-5天數": day_cnt,
            "小夜天數": evening_cnt,
            "大夜天數": night_cnt,
            "已公休天數": int(
                pd.to_numeric(r.get("已公休天數", 0), errors="coerce") or 0
            ),
            "公休": int(pd.to_numeric(r.get("公休", 0), errors="coerce") or 0),
            "假日放假天數": holiday_off_cnt,
            "排休天數": off_cnt,
        })

    personal_stats_df = pd.DataFrame(stat_rows)

    # 計算每日照護人力（安養區 9 號目前不計入照護人力）
    countable_df = df[df["編號"] != 9]

    daily_counts = {
        "白班照護人力": {},
        "早班照護人力": {},
        "小夜照護人力": {},
        "大夜照護人力": {},
    }
    for c in day_cols:
        col_vals = [str(val).strip() for val in countable_df[c].tolist()]
        daily_counts["白班照護人力"][c] = sum(
            1 for v in col_vals if v in ["白", "白☆"]
        )
        daily_counts["早班照護人力"][c] = sum(1 for v in col_vals if v == "早")
        daily_counts["小夜照護人力"][c] = sum(1 for v in col_vals if v == "小")
        daily_counts["大夜照護人力"][c] = sum(1 for v in col_vals if v == "大")

    daily_df = pd.DataFrame(daily_counts).T
    return personal_stats_df, daily_df


def export_to_excel(
    df: pd.DataFrame, year: int, month: int, required_off_days: int
) -> bytes:
    """產出與機構格式 100% 相符的核章版 Excel (.xlsx)"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{year-1911}年{month}月班表"

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1

    days_info = get_days_in_month(year, month)
    num_days = len(days_info)
    personal_stats, daily_stats = compute_statistics(df, year, month)

    roc_year = year - 1911
    total_cols = 3 + num_days + 8

    font_title = Font(name="標楷體", size=16, bold=True)
    font_header = Font(name="標楷體", size=11, bold=True)
    font_wknd = Font(name="標楷體", size=11, bold=True, color="FF0000")
    font_body = Font(name="標楷體", size=11)
    font_red_num = Font(name="Times New Roman", size=11, color="FF0000")
    font_alert_zero = Font(
        name="Times New Roman", size=11, bold=True, italic=True, color="FFFFFF"
    )
    font_alert_warn = Font(
        name="Times New Roman", size=11, bold=True, color="000000"
    )
    font_footer = Font(name="標楷體", size=10)

    fill_gray = PatternFill(
        start_color="A6A6A6", end_color="A6A6A6", fill_type="solid"
    )
    fill_red = PatternFill(
        start_color="FF0000", end_color="FF0000", fill_type="solid"
    )
    fill_orange = PatternFill(
        start_color="FFC000", end_color="FFC000", fill_type="solid"
    )
    fill_yellow = PatternFill(
        start_color="FFFF00", end_color="FFFF00", fill_type="solid"
    )
    fill_salmon = PatternFill(
        start_color="F4B084", end_color="F4B084", fill_type="solid"
    )

    thin_side = Side(style="thin", color="000000")
    border_all = Border(
        left=thin_side, right=thin_side, top=thin_side, bottom=thin_side
    )
    align_center = Alignment(
        horizontal="center", vertical="center", wrap_text=True
    )

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    title_cell = ws.cell(
        row=1,
        column=1,
        value=f"臺北市立浩然敬老院保健養護組安養區 {roc_year} 年 {month} 月份 護理人員班表 ( {required_off_days}天 OFF )",
    )
    title_cell.font = font_title
    title_cell.alignment = align_center
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:A3")
    ws["A2"] = "分區"
    ws.merge_cells("B2:C2")
    ws["B2"] = "日期"
    ws.merge_cells("B3:C3")
    ws["B3"] = "姓   名  \\  星期"

    for idx, (d, wd_str, is_wk) in enumerate(days_info):
        col = 4 + idx
        c_day = ws.cell(row=2, column=col, value=d)
        c_wd = ws.cell(row=3, column=col, value=wd_str)
        c_day.font = font_wknd if is_wk else font_header
        c_wd.font = font_wknd if is_wk else font_header
        c_day.alignment = align_center
        c_wd.alignment = align_center

    stat_headers = [
        "早班天數",
        "白班8-5天數",
        "小夜天數",
        "大夜天數",
        "已公休天數",
        "公休",
        "假日放假天數",
        "排休天數",
    ]
    for s_idx, s_title in enumerate(stat_headers):
        col = 4 + num_days + s_idx
        ws.merge_cells(start_row=2, start_column=col, end_row=3, end_column=col)
        c_stat = ws.cell(row=2, column=col, value=s_title)
        c_stat.font = font_header
        c_stat.alignment = align_center
        if s_title == "假日放假天數":
            c_stat.fill = fill_salmon
        elif s_title == "排休天數":
            c_stat.fill = fill_yellow

    for r in [2, 3]:
        ws.row_dimensions[r].height = 20
        for c in range(1, total_cols + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = border_all
            if not cell.alignment.horizontal:
                cell.alignment = align_center
            if not cell.font.name:
                cell.font = font_header

    start_staff_row = 4
    for r_idx, row in df.iterrows():
        excel_row = start_staff_row + r_idx
        ws.row_dimensions[excel_row].height = 22

        ws.cell(row=excel_row, column=1, value=row["分區"]).font = font_body
        ws.cell(row=excel_row, column=2, value=row["編號"]).font = font_body
        ws.cell(row=excel_row, column=3, value=row["姓名"]).font = font_body

        for idx, (d, _, _) in enumerate(days_info):
            col = 4 + idx
            val = str(row.get(str(d), "")).strip()
            cell = ws.cell(row=excel_row, column=col)
            if val == "排休":
                cell.value = ""
                cell.fill = fill_gray
            else:
                cell.value = val
                cell.font = font_body

        p_stat = personal_stats.iloc[r_idx]
        for s_idx, s_title in enumerate(stat_headers):
            col = 4 + num_days + s_idx
            cell = ws.cell(
                row=excel_row, column=col, value=int(p_stat[s_title])
            )
            cell.font = font_red_num
            if s_title == "假日放假天數":
                cell.fill = fill_salmon
            elif s_title == "排休天數":
                cell.fill = fill_yellow

        for c in range(1, total_cols + 1):
            ws.cell(row=excel_row, column=c).border = border_all
            ws.cell(row=excel_row, column=c).alignment = align_center

    ws.merge_cells(
        start_row=start_staff_row,
        start_column=1,
        end_row=start_staff_row + 8,
        end_column=1,
    )
    ws.merge_cells(
        start_row=start_staff_row + 9,
        start_column=1,
        end_row=start_staff_row + 10,
        end_column=1,
    )

    summary_start_row = start_staff_row + len(df)
    summary_labels = [
        "白班照護人力",
        "早班照護人力",
        "小夜照護人力",
        "大夜照護人力",
    ]
    for s_idx, label in enumerate(summary_labels):
        r_num = summary_start_row + s_idx
        ws.row_dimensions[r_num].height = 20
        ws.merge_cells(start_row=r_num, start_column=1, end_row=r_num, end_column=3)
        lbl_cell = ws.cell(row=r_num, column=1, value=label)
        lbl_cell.font = font_header
        lbl_cell.alignment = align_center

        for idx, (d, _, _) in enumerate(days_info):
            col = 4 + idx
            cnt = int(daily_stats.loc[label, str(d)])
            c_val = ws.cell(row=r_num, column=col, value=cnt)
            c_val.alignment = align_center
            c_val.font = font_body

            if label in ["小夜照護人力", "大夜照護人力"]:
                if cnt == 0:
                    c_val.fill = fill_red
                    c_val.font = font_alert_zero
                elif cnt > 1:
                    c_val.fill = fill_orange
                    c_val.font = font_alert_warn

        for c in range(1, 4 + num_days):
            ws.cell(row=r_num, column=c).border = border_all

    info_row = summary_start_row + 4
    ws.row_dimensions[info_row].height = 18
    ws.merge_cells(start_row=info_row, start_column=1, end_row=info_row, end_column=3)
    ws.cell(row=info_row, column=1, value="輪休").font = font_footer
    ws.cell(row=info_row, column=1).alignment = align_center

    ws.merge_cells(start_row=info_row, start_column=4, end_row=info_row, end_column=9)
    ws.cell(row=info_row, column=4, value="地   白 08:30-17:00").font = font_footer

    ws.merge_cells(start_row=info_row, start_column=10, end_row=info_row, end_column=15)
    ws.cell(row=info_row, column=10, value="早 08:00-16:00").font = font_footer

    ws.merge_cells(start_row=info_row, start_column=16, end_row=info_row, end_column=21)
    ws.cell(row=info_row, column=16, value="小 16:00-24:00").font = font_footer

    ws.merge_cells(start_row=info_row, start_column=22, end_row=info_row, end_column=27)
    ws.cell(row=info_row, column=22, value="大 24:00-08:00").font = font_footer

    sign_row_1 = info_row + 1
    ws.row_dimensions[sign_row_1].height = 24
    sign_titles = [
        (1, "排班者："),
        (6, "單位主管："),
        (12, "人事室："),
        (18, "秘書："),
        (23, "副院長："),
        (29, "院長："),
    ]
    for col_pos, text in sign_titles:
        c = ws.cell(row=sign_row_1, column=col_pos, value=text)
        c.font = font_header

    sign_row_2 = info_row + 2
    ws.row_dimensions[sign_row_2].height = 24
    ws.cell(row=sign_row_2, column=1, value="小組長：").font = font_header
    ws.cell(row=sign_row_2, column=6, value="敬會護理長：").font = font_header

    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 4
    ws.column_dimensions["C"].width = 9
    for idx in range(num_days):
        col_letter = get_column_letter(4 + idx)
        ws.column_dimensions[col_letter].width = 3.6
    for s_idx in range(8):
        col_letter = get_column_letter(4 + num_days + s_idx)
        ws.column_dimensions[col_letter].width = 5.2

    ws.views.sheetView[0].showGridLines = False

    meta_ws = wb.create_sheet(title="_SystemData")
    meta_ws.sheet_state = "hidden"
    meta_payload = {
        "year": year,
        "month": month,
        "required_off_days": required_off_days,
        "records": df.to_dict(orient="records"),
    }
    meta_ws["A1"] = json.dumps(meta_payload, ensure_ascii=False)

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()


def import_from_excel(file_bytes: bytes) -> Tuple[int, int, int, pd.DataFrame]:
    """從本系統匯出的 Excel 讀取班表狀態"""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    if "_SystemData" in wb.sheetnames:
        raw_json = wb["_SystemData"]["A1"].value
        payload = json.loads(raw_json)
        df = pd.DataFrame(payload["records"])
        return (
            payload["year"],
            payload["month"],
            payload["required_off_days"],
            df,
        )
    raise ValueError("此 Excel 檔案非本系統匯出格式，請確認上傳正確的班表檔案。")
