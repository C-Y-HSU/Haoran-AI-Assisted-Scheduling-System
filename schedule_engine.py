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
    "/2": "休2",  # 方便鍵盤順手輸入
    "*2": "白☆",
    "11": "公假",
    "12": "颱",
    "0": "",     # 輸入 0 可快速清除該格
}

# 給編輯器下拉選單使用的選項清單（同時包含中文班別與數字代碼，讓鍵盤直打數字也能通過驗證）
EDITOR_DROPDOWN_OPTIONS = SHIFT_OPTIONS + [
    k for k in CODE_TO_SHIFT.keys() if k != "0"
] + ["R", "r"]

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


def normalize_schedule_codes(df: pd.DataFrame, year: int, month: int) -> pd.DataFrame:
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
            # 處理 R -> Repeat（複製前一天班別）
            if val_str.upper() == "R":
                if d_idx > 0:
                    prev_col = day_cols[d_idx - 1]
                    clean_df.at[idx, col] = clean_df.at[idx, prev_col]
                else:
                    clean_df.at[idx, col] = ""
            # 處理代碼轉換
            elif val_str in CODE_TO_SHIFT:
                clean_df.at[idx, col] = CODE_TO_SHIFT[val_str]
            # 合法正式班別保留
            elif val_str in SHIFT_OPTIONS:
                clean_df.at[idx, col] = val_str
            else:
                clean_df.at[idx, col] = ""

    return clean_df
