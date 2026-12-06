#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
台中市高檔餐廳整理清單（頂級精選版）資料驗證與多格式輸出建置腳本

功能：
1. 驗證 data/taichung_fine_dining.json 之完整性、唯一性、枚舉合法性、商午邏輯一致性與連結格式。
2. 產出 4 個工作表的商業級 Excel 檔案：台中高檔餐廳整理清單.xlsx
   - 工作表 1：完整清單（21 欄、自動篩選、凍結窗格、色標分類、可點擊超連結）
   - 工作表 2：平日商業午餐專區（依商午優先與價位由低到高排序）
   - 工作表 3：米其林與五星飯店精選
   - 工作表 4：分類統計總覽（採用 Excel 動態 COUNTIF/COUNTIFS/SUM 公式＋2025-2026 異動避雷表）
3. 產出 UTF-8 with BOM CSV：台中高檔餐廳整理清單.csv
4. 產出繁體中文完整閱讀指南：台中高檔餐廳分類指南.md
5. 自動重新讀取產出檔案，執行端對端自我驗證。
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
from collections import Counter
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT_DIR = Path(__file__).resolve().parent.parent
DATA_PATH = ROOT_DIR / "data" / "taichung_fine_dining.json"
XLSX_PATH = ROOT_DIR / "台中高檔餐廳整理清單.xlsx"
CSV_PATH = ROOT_DIR / "台中高檔餐廳整理清單.csv"
MD_PATH = ROOT_DIR / "台中高檔餐廳分類指南.md"

VALID_CATEGORIES = [
    "西式 Fine Dining",
    "牛排與鐵板燒",
    "日式無菜單與割烹",
    "頂級燒肉",
    "中式",
    "港式與粵菜",
    "泰式與東南亞",
    "高端鍋物",
    "高檔 Buffet",
    "高端餐酒館",
    "法式盤飾甜點",
    "高檔蔬食",
]

VALID_PRICE_TIERS = [
    "$$ (1,000–1,999)",
    "$$$ (2,000–3,499)",
    "$$$$ (3,500–5,999)",
    "$$$$$ (6,000+)",
]

VALID_LUNCH_STATUSES = [
    "有（平日商業午餐）",
    "有（午間限定套餐）",
    "午晚同價",
    "無（僅供晚餐或僅假日午間）",
]

COLUMNS: list[tuple[str, str]] = [
    ("id", "編號"),
    ("name", "餐廳名稱"),
    ("category", "主類別"),
    ("subcategory", "子類別／料理風格"),
    ("venue_type", "餐廳型態／所屬飯店"),
    ("district", "行政區"),
    ("area", "商圈／地段"),
    ("status_2026", "2026營業狀態"),
    ("price_tier", "價位分級"),
    ("price_range", "人均消費區間 (NT$)"),
    ("fee_and_water", "服務費與水資規定"),
    ("weekday_lunch_status", "有無平日商業午餐"),
    ("lunch_price", "商午／午間價位 (NT$)"),
    ("lunch_hours", "午間供應星期與時段"),
    ("honors", "榮譽標籤"),
    ("google_rating", "Google 評分"),
    ("booking_method", "訂位方式"),
    ("booking_difficulty", "訂位難度"),
    ("deposit_policy", "訂金／低消規定"),
    ("booking_url", "官方／訂位連結"),
    ("highlights", "特色亮點與備註"),
]


def is_valid_url(url: str) -> bool:
    try:
        parsed = urlparse(url.strip())
        return parsed.scheme in ("http", "https") and bool(parsed.netloc) and "." in parsed.netloc
    except Exception:
        return False


def validate_data(payload: dict[str, Any], strict: bool = True) -> list[str]:
    errors: list[str] = []
    restaurants = payload.get("restaurants", [])

    if not isinstance(restaurants, list) or not restaurants:
        errors.append("restaurants 陣列為空或格式錯誤")
        return errors

    count = len(restaurants)
    if strict and not (65 <= count <= 85):
        errors.append(f"總筆數 {count} 超出核准計畫目標區間 (65–85 家)")

    seen_ids: set[str] = set()
    seen_names: set[str] = set()
    cat_counter: Counter[str] = Counter()

    for idx, r in enumerate(restaurants, start=1):
        prefix = f"第 {idx} 筆 ({r.get('id', '無ID')} {r.get('name', '無名稱')})"

        for key, label in COLUMNS:
            val = r.get(key)
            if val is None or (isinstance(val, str) and not val.strip()):
                errors.append(f"{prefix} 缺少必填欄位「{label}」({key})")

        rid = r.get("id", "")
        if not re.match(r"^TC-\d{3}$", rid):
            errors.append(f"{prefix} 編號格式應為 TC-XXX，目前為 {rid}")
        if rid in seen_ids:
            errors.append(f"{prefix} 編號重複: {rid}")
        seen_ids.add(rid)

        name = r.get("name", "").strip()
        if name in seen_names:
            errors.append(f"{prefix} 餐廳名稱重複: {name}")
        seen_names.add(name)

        cat = r.get("category", "")
        if cat not in VALID_CATEGORIES:
            errors.append(f"{prefix} 主類別不合法: {cat}")
        else:
            cat_counter[cat] += 1

        pt = r.get("price_tier", "")
        if pt not in VALID_PRICE_TIERS:
            errors.append(f"{prefix} 價位分級不合法: {pt}")

        status = r.get("status_2026", "")
        if not status.startswith("營業中"):
            errors.append(f"{prefix} 2026營業狀態非營業中: {status}")

        ls = r.get("weekday_lunch_status", "")
        lp = r.get("lunch_price", "")
        lmp = r.get("lunch_min_price")
        if ls not in VALID_LUNCH_STATUSES:
            errors.append(f"{prefix} 有無平日商業午餐枚舉不合法: {ls}")
        else:
            if ls == "無（僅供晚餐或僅假日午間）":
                if lp != "無":
                    errors.append(f"{prefix} 無平日午餐卻填寫商午價位: {lp}")
                if lmp is not None:
                    errors.append(f"{prefix} 無平日午餐時 lunch_min_price 應為 null")
            elif ls in ("有（平日商業午餐）", "有（午間限定套餐）"):
                if lp == "無" or not re.search(r"\d", lp):
                    errors.append(f"{prefix} 標註「{ls}」但商午／午間價位無具體金額: {lp}")
                if not isinstance(lmp, int) or lmp <= 0:
                    errors.append(f"{prefix} 標註「{ls}」但 lunch_min_price 非正整數: {lmp}")

        diff = r.get("booking_difficulty", "")
        if not any(diff.startswith(p) for p in ("高（", "中（", "低（")):
            errors.append(f"{prefix} 訂位難度格式應以「高（／中（／低（」開頭: {diff}")

        url = r.get("booking_url", "")
        if not is_valid_url(url) or "%EB%B3%91" in url or url.rstrip("/") in ("https://inline.app", "https://inline.app/zh-TW"):
            errors.append(f"{prefix} 官方／訂位連結格式無效或為通用首頁: {url}")

    for cat in VALID_CATEGORIES:
        if cat_counter[cat] < 2:
            errors.append(f"主類別「{cat}」家數不足（目前 {cat_counter[cat]} 家，至少須 2 家）")

    return errors


def display_width(text: str) -> int:
    w = 0
    for ch in str(text):
        w += 2 if ord(ch) > 127 else 1
    return w


def build_excel(payload: dict[str, Any]) -> None:
    restaurants: list[dict[str, Any]] = payload["restaurants"]
    closed_list: list[dict[str, Any]] = payload.get("excluded_or_closed_2025_2026", [])
    meta: dict[str, Any] = payload["metadata"]

    wb = openpyxl.Workbook()

    # 樣式定義
    font_name = "Microsoft JhengHei"
    header_fill = PatternFill("solid", fgColor="1B365D")
    sub_header_fill = PatternFill("solid", fgColor="2C5282")
    section_fill = PatternFill("solid", fgColor="EDF2F7")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    white_fill = PatternFill("solid", fgColor="FFFFFF")

    fill_lunch_biz = PatternFill("solid", fgColor="DDF3E4")      # 平日商業午餐：清新綠
    fill_lunch_set = PatternFill("solid", fgColor="E3F2FD")      # 午間限定套餐：淺天藍
    fill_lunch_same = PatternFill("solid", fgColor="F5F5F5")     # 午晚同價：淺米灰
    fill_lunch_none = PatternFill("solid", fgColor="FCE4EC")     # 無：淺粉紅

    fill_star3 = PatternFill("solid", fgColor="FFF3CD")          # 三星：金黃
    fill_star1 = PatternFill("solid", fgColor="FFE8CC")          # 一星/綠星：暖琥珀
    fill_selected = PatternFill("solid", fgColor="EDE7F6")       # 米其林入選：淺紫
    fill_hotel = PatternFill("solid", fgColor="E0F2F1")          # 五星飯店：淺青

    fill_tier = {
        "$$ (1,000–1,999)": PatternFill("solid", fgColor="E8F5E9"),
        "$$$ (2,000–3,499)": PatternFill("solid", fgColor="FFF8E1"),
        "$$$$ (3,500–5,999)": PatternFill("solid", fgColor="FBE9E7"),
        "$$$$$ (6,000+)": PatternFill("solid", fgColor="F3E5F5"),
    }

    thin_side = Side(style="thin", color="D0D7DE")
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    header_font = Font(name=font_name, size=11, bold=True, color="FFFFFF")
    body_font = Font(name=font_name, size=10, color="1F2937")
    bold_font = Font(name=font_name, size=10, bold=True, color="111827")
    link_font = Font(name=font_name, size=10, color="1D4ED8", underline="single")
    title_font = Font(name=font_name, size=14, bold=True, color="1B365D")
    note_font = Font(name=font_name, size=9, italic=True, color="4B5563")

    align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_right = Alignment(horizontal="right", vertical="center", wrap_text=True)

    # ------------------------------------------------------------------
    # 工作表 1：完整清單
    # ------------------------------------------------------------------
    ws1 = wb.active
    ws1.title = "完整清單"
    ws1.views.sheetView[0].showGridLines = True

    for col_idx, (_, label) in enumerate(COLUMNS, start=1):
        cell = ws1.cell(row=1, column=col_idx, value=label)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = align_center
        cell.border = border_cell
    ws1.row_dimensions[1].height = 30

    col_widths_ws1 = {
        1: 10,  # 編號
        2: 28,  # 餐廳名稱
        3: 18,  # 主類別
        4: 26,  # 子類別
        5: 26,  # 型態／飯店
        6: 10,  # 行政區
        7: 28,  # 商圈／地段
        8: 22,  # 營業狀態
        9: 19,  # 價位分級
        10: 30, # 人均消費區間
        11: 28, # 服務費與水資
        12: 22, # 有無商午
        13: 26, # 商午價位
        14: 30, # 午間時段
        15: 26, # 榮譽標籤
        16: 15, # Google評分
        17: 20, # 訂位方式
        18: 24, # 訂位難度
        19: 32, # 訂金低消
        20: 18, # 官方連結
        21: 44, # 特色亮點
    }

    center_cols = {1, 3, 6, 9, 12, 16, 20}

    for row_idx, r in enumerate(restaurants, start=2):
        base_fill = zebra_fill if row_idx % 2 == 0 else white_fill
        for col_idx, (key, _) in enumerate(COLUMNS, start=1):
            val = r[key]
            cell = ws1.cell(row=row_idx, column=col_idx)
            cell.border = border_cell
            cell.fill = base_fill
            cell.font = bold_font if col_idx == 2 else body_font
            cell.alignment = align_center if col_idx in center_cols else align_left

            if key == "booking_url":
                cell.value = "開啟官網／訂位"
                cell.hyperlink = val
                cell.font = link_font
            else:
                cell.value = val

            # 條件語意色標
            if key == "price_tier" and val in fill_tier:
                cell.fill = fill_tier[val]
            elif key == "weekday_lunch_status":
                if val == "有（平日商業午餐）":
                    cell.fill = fill_lunch_biz
                    cell.font = Font(name=font_name, size=10, bold=True, color="14532D")
                elif val == "有（午間限定套餐）":
                    cell.fill = fill_lunch_set
                    cell.font = Font(name=font_name, size=10, bold=True, color="1E3A8A")
                elif val == "午晚同價":
                    cell.fill = fill_lunch_same
                else:
                    cell.fill = fill_lunch_none
                    cell.font = Font(name=font_name, size=10, color="881337")
            elif key == "honors":
                if "2026 米其林三星" in val:
                    cell.fill = fill_star3
                    cell.font = Font(name=font_name, size=10, bold=True, color="92400E")
                elif any(k in val for k in ("2026 米其林一星", "2026 新晉米其林一星", "2025–2026 米其林綠星")):
                    cell.fill = fill_star1
                    cell.font = Font(name=font_name, size=10, bold=True, color="9A3412")
                elif any(k in val for k in ("2026 米其林入選", "2026 米其林新入選", "蟬聯米其林入選")):
                    cell.fill = fill_selected
                    cell.font = Font(name=font_name, size=10, bold=True, color="4C1D95")
                elif "五星飯店" in val:
                    cell.fill = fill_hotel

        ws1.row_dimensions[row_idx].height = 46

    for col_idx, width in col_widths_ws1.items():
        ws1.column_dimensions[get_column_letter(col_idx)].width = width

    ws1.freeze_panes = "C2"
    ws1.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}{len(restaurants) + 1}"

    # ------------------------------------------------------------------
    # 工作表 2：平日商業午餐專區
    # ------------------------------------------------------------------
    ws2 = wb.create_sheet(title="平日商業午餐專區")
    lunch_items = [
        r for r in restaurants
        if r["weekday_lunch_status"] in ("有（平日商業午餐）", "有（午間限定套餐）")
    ]
    # 排序：先平日商業午餐，再午間限定套餐；同類型依最低午間價位由低到高
    lunch_items.sort(
        key=lambda x: (
            0 if x["weekday_lunch_status"] == "有（平日商業午餐）" else 1,
            x["lunch_min_price"] or 999999,
            x["id"],
        )
    )

    ws2_cols = [
        ("id", "編號", 10, True),
        ("name", "餐廳名稱", 28, False),
        ("category", "主類別", 18, True),
        ("district", "行政區", 10, True),
        ("weekday_lunch_status", "商午類型", 22, True),
        ("cp_tag", "CP 值亮點標籤", 18, True),
        ("lunch_price", "商午／午間價位 (NT$)", 28, False),
        ("lunch_hours", "午間供應星期與時段", 32, False),
        ("price_range", "正餐／晚間價位對照", 30, False),
        ("fee_and_water", "服務費與水資規定", 26, False),
        ("honors", "榮譽標籤", 24, False),
        ("google_rating", "Google 評分", 14, True),
        ("booking_url", "官方／訂位連結", 18, True),
        ("highlights", "特色亮點與備註", 42, False),
    ]

    for col_idx, (_, label, width, _) in enumerate(ws2_cols, start=1):
        c = ws2.cell(row=1, column=col_idx, value=label)
        c.font = header_font
        c.fill = PatternFill("solid", fgColor="1E4D3B")
        c.alignment = align_center
        c.border = border_cell
        ws2.column_dimensions[get_column_letter(col_idx)].width = width
    ws2.row_dimensions[1].height = 30

    for row_idx, r in enumerate(lunch_items, start=2):
        base_fill = zebra_fill if row_idx % 2 == 0 else white_fill
        lmp = r["lunch_min_price"] or 0
        if lmp <= 1000:
            cp_tag = "千元內超高 CP 值"
        elif lmp <= 1500:
            cp_tag = "NT$1,500 內精選"
        elif lmp <= 2000:
            cp_tag = "兩千元內星級／精緻"
        else:
            cp_tag = "高端午宴省荷包"

        for col_idx, (key, _, _, is_center) in enumerate(ws2_cols, start=1):
            c = ws2.cell(row=row_idx, column=col_idx)
            c.border = border_cell
            c.fill = base_fill
            c.font = bold_font if col_idx == 2 else body_font
            c.alignment = align_center if is_center else align_left

            if key == "cp_tag":
                c.value = cp_tag
                if lmp <= 1000:
                    c.fill = PatternFill("solid", fgColor="BBF7D0")
                    c.font = Font(name=font_name, size=10, bold=True, color="14532D")
                elif lmp <= 1500:
                    c.fill = PatternFill("solid", fgColor="DCFCE7")
                    c.font = Font(name=font_name, size=10, bold=True, color="166534")
                elif lmp <= 2000:
                    c.fill = PatternFill("solid", fgColor="DBEAFE")
                    c.font = Font(name=font_name, size=10, bold=True, color="1E40AF")
                else:
                    c.fill = PatternFill("solid", fgColor="FEF3C7")
            elif key == "booking_url":
                c.value = "開啟官網／訂位"
                c.hyperlink = r[key]
                c.font = link_font
            else:
                val = r[key]
                c.value = val
                if key == "weekday_lunch_status":
                    c.fill = fill_lunch_biz if val == "有（平日商業午餐）" else fill_lunch_set
        ws2.row_dimensions[row_idx].height = 44

    ws2.freeze_panes = "C2"
    ws2.auto_filter.ref = f"A1:{get_column_letter(len(ws2_cols))}{len(lunch_items) + 1}"

    # ------------------------------------------------------------------
    # 工作表 3：米其林與五星飯店精選
    # ------------------------------------------------------------------
    ws3 = wb.create_sheet(title="米其林與五星飯店精選")

    def prestige_rank(r: dict[str, Any]) -> tuple[int, str]:
        h = r["honors"]
        vt = r["venue_type"]
        if "2026 米其林三星" in h:
            return (1, r["id"])
        if "2026 米其林一星" in h or "2026 新晉米其林一星" in h:
            return (2, r["id"])
        if "2025–2026 米其林綠星" in h:
            return (3, r["id"])
        if "2026 米其林入選" in h or "2026 米其林新入選" in h or "蟬聯米其林入選" in h:
            return (4, r["id"])
        if "500 盤" in h or "500盤" in h:
            return (5, r["id"])
        if "五星飯店館內" in vt:
            return (6, r["id"])
        return (99, r["id"])

    prestige_items = [r for r in restaurants if prestige_rank(r)[0] < 99]
    prestige_items.sort(key=prestige_rank)

    ws3_cols = [
        ("id", "編號", 10, True),
        ("name", "餐廳名稱", 28, False),
        ("honors", "榮譽標籤", 28, False),
        ("venue_type", "餐廳型態／所屬飯店", 28, False),
        ("category", "主類別", 18, True),
        ("district", "行政區", 10, True),
        ("price_tier", "價位分級", 19, True),
        ("price_range", "人均消費區間 (NT$)", 30, False),
        ("weekday_lunch_status", "有無平日商業午餐", 22, True),
        ("lunch_price", "商午／午間價位 (NT$)", 26, False),
        ("google_rating", "Google 評分", 14, True),
        ("booking_difficulty", "訂位難度", 24, False),
        ("booking_url", "官方／訂位連結", 18, True),
    ]

    for col_idx, (_, label, width, _) in enumerate(ws3_cols, start=1):
        c = ws3.cell(row=1, column=col_idx, value=label)
        c.font = header_font
        c.fill = PatternFill("solid", fgColor="6B2137")
        c.alignment = align_center
        c.border = border_cell
        ws3.column_dimensions[get_column_letter(col_idx)].width = width
    ws3.row_dimensions[1].height = 30

    for row_idx, r in enumerate(prestige_items, start=2):
        base_fill = zebra_fill if row_idx % 2 == 0 else white_fill
        for col_idx, (key, _, _, is_center) in enumerate(ws3_cols, start=1):
            c = ws3.cell(row=row_idx, column=col_idx)
            c.border = border_cell
            c.fill = base_fill
            c.font = bold_font if col_idx == 2 else body_font
            c.alignment = align_center if is_center else align_left
            if key == "booking_url":
                c.value = "開啟官網／訂位"
                c.hyperlink = r[key]
                c.font = link_font
            else:
                val = r[key]
                c.value = val
                if key == "honors":
                    if "2026 米其林三星" in val:
                        c.fill = fill_star3
                        c.font = Font(name=font_name, size=10, bold=True, color="92400E")
                    elif any(k in val for k in ("2026 米其林一星", "2026 新晉米其林一星", "2025–2026 米其林綠星")):
                        c.fill = fill_star1
                        c.font = Font(name=font_name, size=10, bold=True, color="9A3412")
                    elif any(k in val for k in ("2026 米其林入選", "2026 米其林新入選", "蟬聯米其林入選")):
                        c.fill = fill_selected
                        c.font = Font(name=font_name, size=10, bold=True, color="4C1D95")
                    elif "五星飯店" in val:
                        c.fill = fill_hotel
                elif key == "weekday_lunch_status":
                    if val == "有（平日商業午餐）":
                        c.fill = fill_lunch_biz
                    elif val == "有（午間限定套餐）":
                        c.fill = fill_lunch_set
                    elif val == "無（僅供晚餐或僅假日午間）":
                        c.fill = fill_lunch_none
        ws3.row_dimensions[row_idx].height = 40

    ws3.freeze_panes = "C2"
    ws3.auto_filter.ref = f"A1:{get_column_letter(len(ws3_cols))}{len(prestige_items) + 1}"

    # ------------------------------------------------------------------
    # 工作表 4：分類統計總覽（Excel 動態公式 + 2025-2026 異動避雷表）
    # ------------------------------------------------------------------
    ws4 = wb.create_sheet(title="分類統計總覽")
    last_row_ws1 = len(restaurants) + 1

    ws4.merge_cells("A1:G1")
    ws4["A1"] = f"{meta['title']} — 統計總覽（核實日期：{meta['verified_date']}）"
    ws4["A1"].font = title_font
    ws4["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws4.row_dimensions[1].height = 30

    ws4.merge_cells("A2:G2")
    ws4["A2"] = "以下統計均採用 Excel 動態公式連動「完整清單」工作表，後續自行增刪餐廳時將自動更新。"
    ws4["A2"].font = note_font
    ws4.row_dimensions[2].height = 20

    # 表 A：料理主類別統計
    row = 4
    ws4.merge_cells(f"A{row}:G{row}")
    ws4[f"A{row}"] = "一、依料理主類別統計"
    ws4[f"A{row}"].font = Font(name=font_name, size=11, bold=True, color="1B365D")
    ws4[f"A{row}"].fill = section_fill
    ws4.row_dimensions[row].height = 24
    row += 1

    headers_a = [
        "料理主類別",
        "總家數",
        "占總數比例",
        "有平日商業午餐",
        "有午間限定套餐",
        "午晚同價",
        "僅晚餐／假日午",
    ]
    for col_idx, h in enumerate(headers_a, start=1):
        c = ws4.cell(row=row, column=col_idx, value=h)
        c.font = header_font
        c.fill = sub_header_fill
        c.alignment = align_center
        c.border = border_cell
    ws4.row_dimensions[row].height = 24
    start_cat_row = row + 1

    for idx, cat in enumerate(VALID_CATEGORIES):
        r_num = start_cat_row + idx
        ws4.cell(row=r_num, column=1, value=cat).alignment = align_left
        ws4.cell(row=r_num, column=2, value=f'=COUNTIF(完整清單!$C$2:$C${last_row_ws1}, A{r_num})').alignment = align_center
        ws4.cell(row=r_num, column=3, value=f'=B{r_num}/$B${start_cat_row + len(VALID_CATEGORIES)}').alignment = align_center
        ws4.cell(row=r_num, column=3).number_format = "0.0%"
        ws4.cell(
            row=r_num,
            column=4,
            value=f'=COUNTIFS(完整清單!$C$2:$C${last_row_ws1}, A{r_num}, 完整清單!$L$2:$L${last_row_ws1}, "有（平日商業午餐）")',
        ).alignment = align_center
        ws4.cell(
            row=r_num,
            column=5,
            value=f'=COUNTIFS(完整清單!$C$2:$C${last_row_ws1}, A{r_num}, 完整清單!$L$2:$L${last_row_ws1}, "有（午間限定套餐）")',
        ).alignment = align_center
        ws4.cell(
            row=r_num,
            column=6,
            value=f'=COUNTIFS(完整清單!$C$2:$C${last_row_ws1}, A{r_num}, 完整清單!$L$2:$L${last_row_ws1}, "午晚同價")',
        ).alignment = align_center
        ws4.cell(
            row=r_num,
            column=7,
            value=f'=COUNTIFS(完整清單!$C$2:$C${last_row_ws1}, A{r_num}, 完整清單!$L$2:$L${last_row_ws1}, "無（僅供晚餐或僅假日午間）")',
        ).alignment = align_center
        for ci in range(1, 8):
            c = ws4.cell(row=r_num, column=ci)
            c.font = body_font
            c.border = border_cell
            if idx % 2 == 1:
                c.fill = zebra_fill
        ws4.row_dimensions[r_num].height = 22

    total_cat_row = start_cat_row + len(VALID_CATEGORIES)
    ws4.cell(row=total_cat_row, column=1, value="合計").alignment = align_center
    for ci in (2, 4, 5, 6, 7):
        col_l = get_column_letter(ci)
        ws4.cell(row=total_cat_row, column=ci, value=f"=SUM({col_l}{start_cat_row}:{col_l}{total_cat_row - 1})").alignment = align_center
    ws4.cell(row=total_cat_row, column=3, value=f"=SUM(C{start_cat_row}:C{total_cat_row - 1})").alignment = align_center
    ws4.cell(row=total_cat_row, column=3).number_format = "0.0%"
    for ci in range(1, 8):
        c = ws4.cell(row=total_cat_row, column=ci)
        c.font = bold_font
        c.fill = section_fill
        c.border = border_cell
    ws4.row_dimensions[total_cat_row].height = 24

    # 表 B：價位分級統計 + 行政區分佈（上下排列清晰易讀）
    row = total_cat_row + 2
    ws4.merge_cells(f"A{row}:D{row}")
    ws4[f"A{row}"] = "二、依價位分級統計"
    ws4[f"A{row}"].font = Font(name=font_name, size=11, bold=True, color="1B365D")
    ws4[f"A{row}"].fill = section_fill
    ws4.row_dimensions[row].height = 24

    ws4.merge_cells(f"E{row}:G{row}")
    ws4[f"E{row}"] = "三、依行政區分佈統計"
    ws4[f"E{row}"].font = Font(name=font_name, size=11, bold=True, color="1B365D")
    ws4[f"E{row}"].fill = section_fill
    row += 1

    for ci, h in enumerate(["價位分級", "家數", "占比", "具商午／午間限定"], start=1):
        c = ws4.cell(row=row, column=ci, value=h)
        c.font = header_font
        c.fill = sub_header_fill
        c.alignment = align_center
        c.border = border_cell
    for ci, h in enumerate(["行政區", "家數", "占比"], start=5):
        c = ws4.cell(row=row, column=ci, value=h)
        c.font = header_font
        c.fill = sub_header_fill
        c.alignment = align_center
        c.border = border_cell
    ws4.row_dimensions[row].height = 24

    districts_sorted = [d for d, _ in Counter(r["district"] for r in restaurants).most_common()]
    max_rows_bc = max(len(VALID_PRICE_TIERS), len(districts_sorted))
    start_bc = row + 1

    for i in range(max_rows_bc):
        r_num = start_bc + i
        ws4.row_dimensions[r_num].height = 22
        if i < len(VALID_PRICE_TIERS):
            pt = VALID_PRICE_TIERS[i]
            ws4.cell(row=r_num, column=1, value=pt).alignment = align_left
            ws4.cell(row=r_num, column=2, value=f'=COUNTIF(完整清單!$I$2:$I${last_row_ws1}, A{r_num})').alignment = align_center
            ws4.cell(row=r_num, column=3, value=f'=B{r_num}/$B${total_cat_row}').alignment = align_center
            ws4.cell(row=r_num, column=3).number_format = "0.0%"
            ws4.cell(
                row=r_num,
                column=4,
                value=(
                    f'=COUNTIFS(完整清單!$I$2:$I${last_row_ws1}, A{r_num}, 完整清單!$L$2:$L${last_row_ws1}, "有（平日商業午餐）")'
                    f'+COUNTIFS(完整清單!$I$2:$I${last_row_ws1}, A{r_num}, 完整清單!$L$2:$L${last_row_ws1}, "有（午間限定套餐）")'
                ),
            ).alignment = align_center
            for ci in range(1, 5):
                c = ws4.cell(row=r_num, column=ci)
                c.font = body_font
                c.border = border_cell
                if ci == 1:
                    c.fill = fill_tier[pt]

        if i < len(districts_sorted):
            dist = districts_sorted[i]
            ws4.cell(row=r_num, column=5, value=dist).alignment = align_center
            ws4.cell(row=r_num, column=6, value=f'=COUNTIF(完整清單!$F$2:$F${last_row_ws1}, E{r_num})').alignment = align_center
            ws4.cell(row=r_num, column=7, value=f'=F{r_num}/$B${total_cat_row}').alignment = align_center
            ws4.cell(row=r_num, column=7).number_format = "0.0%"
            for ci in range(5, 8):
                c = ws4.cell(row=r_num, column=ci)
                c.font = body_font
                c.border = border_cell
                if i % 2 == 1:
                    c.fill = zebra_fill

    # 表 D：2025–2026 已歇業／暫停營業排除名單（避雷備忘）
    row = start_bc + max_rows_bc + 2
    ws4.merge_cells(f"A{row}:G{row}")
    ws4[f"A{row}"] = "四、2025–2026 重大歇業／暫停營業／暫停內用排除名單（避雷備忘錄，未計入主清單）"
    ws4[f"A{row}"].font = Font(name=font_name, size=11, bold=True, color="991B1B")
    ws4[f"A{row}"].fill = PatternFill("solid", fgColor="FEE2E2")
    ws4.row_dimensions[row].height = 24
    row += 1

    ws4.merge_cells(f"B{row}:C{row}")
    ws4.merge_cells(f"E{row}:G{row}")
    for ci, txt in [(1, "餐廳名稱"), (2, "原定位／榮譽"), (4, "2026 最新狀態"), (5, "核實說明")]:
        c = ws4.cell(row=row, column=ci, value=txt)
        c.font = header_font
        c.fill = PatternFill("solid", fgColor="7F1D1D")
        c.alignment = align_center
        c.border = border_cell
    for ci in (3, 6, 7):
        ws4.cell(row=row, column=ci).border = border_cell
        ws4.cell(row=row, column=ci).fill = PatternFill("solid", fgColor="7F1D1D")
    ws4.row_dimensions[row].height = 24

    for idx, item in enumerate(closed_list):
        r_num = row + 1 + idx
        ws4.merge_cells(f"B{r_num}:C{r_num}")
        ws4.merge_cells(f"E{r_num}:G{r_num}")
        ws4.cell(row=r_num, column=1, value=item["name"]).alignment = align_left
        ws4.cell(row=r_num, column=2, value=item["former_status"]).alignment = align_left
        ws4.cell(row=r_num, column=4, value=item["status_2026"]).alignment = align_center
        ws4.cell(row=r_num, column=5, value=item["note"]).alignment = align_left
        for ci in range(1, 8):
            c = ws4.cell(row=r_num, column=ci)
            c.font = bold_font if ci == 1 else body_font
            c.border = border_cell
            if idx % 2 == 1:
                c.fill = zebra_fill
        ws4.row_dimensions[r_num].height = 34

    ws4_widths = {1: 26, 2: 16, 3: 16, 4: 22, 5: 18, 6: 16, 7: 22}
    for ci, w in ws4_widths.items():
        ws4.column_dimensions[get_column_letter(ci)].width = w

    wb.save(XLSX_PATH)


def build_csv(payload: dict[str, Any]) -> None:
    restaurants = payload["restaurants"]
    with CSV_PATH.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow([label for _, label in COLUMNS])
        for r in restaurants:
            writer.writerow([r[key] for key, _ in COLUMNS])


def md_escape(text: str) -> str:
    return str(text).replace("|", "\\|").replace("\n", " ")


def build_markdown(payload: dict[str, Any]) -> None:
    meta = payload["metadata"]
    restaurants: list[dict[str, Any]] = payload["restaurants"]
    closed_list: list[dict[str, Any]] = payload.get("excluded_or_closed_2025_2026", [])

    total = len(restaurants)
    biz_lunch = [r for r in restaurants if r["weekday_lunch_status"] == "有（平日商業午餐）"]
    set_lunch = [r for r in restaurants if r["weekday_lunch_status"] == "有（午間限定套餐）"]
    biz_lunch.sort(key=lambda x: (x["lunch_min_price"] or 999999, x["id"]))
    set_lunch.sort(key=lambda x: (x["lunch_min_price"] or 999999, x["id"]))

    cat_counts = Counter(r["category"] for r in restaurants)
    tier_counts = Counter(r["price_tier"] for r in restaurants)
    dist_counts = Counter(r["district"] for r in restaurants)

    lines: list[str] = []
    lines.append(f"# {meta['title']}")
    lines.append("")
    lines.append(f"> **核實日期**：{meta['verified_date']} ｜ **收錄家數**：{total} 家（全數為 2026 年 11 月核實營業中之頂級代表名店）  ")
    lines.append("> **配套檔案**：同目錄下另附 `台中高檔餐廳整理清單.xlsx`（4 工作表動態統計＋篩選）與 `台中高檔餐廳整理清單.csv`（UTF-8 BOM）。")
    lines.append("")

    # 目錄
    lines.append("## 快速導覽目錄")
    lines.append("- [總覽統計與分佈](#總覽統計與分佈)")
    lines.append("- [平日商業午餐高 CP 值精選榜](#平日商業午餐高-cp-值精選榜)")
    lines.append("- [2026 台中米其林與五星級飯店速查表](#2026-台中米其林與五星級飯店速查表)")
    lines.append("- [十二大料理類別完整分類清單](#十二大料理類別完整分類清單)")
    for idx, cat in enumerate(VALID_CATEGORIES, start=1):
        lines.append(f"  - {idx}. {cat}（{cat_counts[cat]} 家）")
    lines.append("- [2025–2026 重大歇業與暫停營業避雷備忘錄](#20252026-重大歇業與暫停營業避雷備忘錄)")
    lines.append("- [資料來源與核實說明](#資料來源與核實說明)")
    lines.append("")

    # 總覽統計
    lines.append("## 總覽統計與分佈")
    lines.append("")
    lines.append(f"- **收錄總家數**：**{total} 家**（涵蓋 12 個料理主類別、8 間台中主要五星級飯店餐飲與 2026 台中米其林全數營業中星級／綠星／高檔入選名店）")
    lines.append(f"- **平日商業午餐／午間優惠方案**：明確提供「平日商業午餐」共 **{len(biz_lunch)} 家**、提供「午間限定較低價套餐」共 **{len(set_lunch)} 家**（合計 **{len(biz_lunch) + len(set_lunch)} 家** 具平日午間省荷包選項）。")
    lines.append("")
    lines.append("| 價位分級 | 家數 | 行政區分佈（全部行政區） | 家數 |")
    lines.append("| :--- | :---: | :--- | :---: |")
    all_dists = dist_counts.most_common()
    for i in range(max(len(VALID_PRICE_TIERS), len(all_dists))):
        pt_str = VALID_PRICE_TIERS[i] if i < len(VALID_PRICE_TIERS) else ""
        pt_cnt = str(tier_counts[pt_str]) if pt_str else ""
        d_str = all_dists[i][0] if i < len(all_dists) else ""
        d_cnt = str(all_dists[i][1]) if d_str else ""
        lines.append(f"| {pt_str} | {pt_cnt} | {d_str} | {d_cnt} |")
    lines.append("")

    # 商午精選榜
    lines.append("## 平日商業午餐高 CP 值精選榜")
    lines.append("")
    lines.append("### A. 明確提供「平日商業午餐／平日午間優惠方案」（共 " + str(len(biz_lunch)) + " 家，依價位由低到高）")
    lines.append("")
    lines.append("| 餐廳名稱 | 主類別 | 行政區 | 商午價位 (NT$) | 供應星期與時段 | 正餐價位對照 | 訂位連結 |")
    lines.append("| :--- | :--- | :---: | :--- | :--- | :--- | :---: |")
    for r in biz_lunch:
        lines.append(
            f"| **{md_escape(r['name'])}** | {md_escape(r['category'])} | {r['district']} | "
            f"{md_escape(r['lunch_price'])} | {md_escape(r['lunch_hours'])} | "
            f"{md_escape(r['price_range'])} | [前往]({r['booking_url']}) |"
        )
    lines.append("")

    lines.append("### B. 提供「午間限定較低價套餐／低消」（共 " + str(len(set_lunch)) + " 家，適合高質感商務午宴）")
    lines.append("")
    lines.append("| 餐廳名稱 | 主類別 | 行政區 | 午間限定價位 (NT$) | 供應星期與時段 | 晚間價位對照 | 訂位連結 |")
    lines.append("| :--- | :--- | :---: | :--- | :--- | :--- | :---: |")
    for r in set_lunch:
        lines.append(
            f"| **{md_escape(r['name'])}** | {md_escape(r['category'])} | {r['district']} | "
            f"{md_escape(r['lunch_price'])} | {md_escape(r['lunch_hours'])} | "
            f"{md_escape(r['price_range'])} | [前往]({r['booking_url']}) |"
        )
    lines.append("")

    # 米其林與五星飯店速查表
    lines.append("## 2026 台中米其林與五星級飯店速查表")
    lines.append("")
    lines.append("### 2026 台中營業中米其林星級與綠星餐廳")
    lines.append("")
    stars = [
        r for r in restaurants
        if any(k in r["honors"] for k in ("2026 米其林三星", "2026 米其林一星", "2026 新晉米其林一星", "2025–2026 米其林綠星"))
    ]
    stars.sort(
        key=lambda r: (
            0 if "三星" in r["honors"] else (1 if "一星" in r["honors"] else 2),
            r["id"],
        )
    )
    lines.append("| 餐廳名稱 | 2026 米其林榮譽 | 主類別 | 行政區 | 人均消費區間 (NT$) | 有無平日商午 | 訂位連結 |")
    lines.append("| :--- | :--- | :--- | :---: | :--- | :--- | :---: |")
    for r in stars:
        lines.append(
            f"| **{md_escape(r['name'])}** | {md_escape(r['honors'])} | {r['category']} | {r['district']} | "
            f"{md_escape(r['price_range'])} | {r['weekday_lunch_status']} | [前往]({r['booking_url']}) |"
        )
    lines.append("")
    lines.append("> 註：2026 米其林一星「L'Atelier par Yao」自 2026 年 8 月底起暫停營業中，詳見文末避雷備忘錄。")
    lines.append("")

    lines.append("### 五星級飯店館內指標餐廳（依所屬飯店分組）")
    lines.append("")
    hotels = [r for r in restaurants if "五星飯店館內" in r["venue_type"]]
    hotels.sort(key=lambda x: (x["venue_type"], x["id"]))
    lines.append("| 所屬飯店／樓層 | 餐廳名稱 | 主類別 | 人均消費區間 (NT$) | 有無平日商業午餐 | 訂位連結 |")
    lines.append("| :--- | :--- | :--- | :--- | :--- | :---: |")
    for r in hotels:
        lines.append(
            f"| {md_escape(r['venue_type'])} | **{md_escape(r['name'])}** | {r['category']} | "
            f"{md_escape(r['price_range'])} | {r['weekday_lunch_status']} | [前往]({r['booking_url']}) |"
        )
    lines.append("")

    # 十二大料理主類別分章
    lines.append("## 十二大料理類別完整分類清單")
    lines.append("")
    for idx, cat in enumerate(VALID_CATEGORIES, start=1):
        items = [r for r in restaurants if r["category"] == cat]
        lines.append(f"### {idx}. {cat}（{len(items)} 家）")
        lines.append("")
        if cat == "法式盤飾甜點":
            lines.append("> **特別說明**：台中最具代表性之米其林入選盤飾甜點 **UNA-VERSE**（原套餐 NT$2,880+10%）目前官方 IG 公告「內用服務暫停中」，已移列文末異動備忘錄；本類收錄 2026 年 11 月確實可內用之五星飯店法式午茶與預約制盤飾甜點沙龍。")
            lines.append("")
        if cat == "高檔蔬食":
            lines.append("> **特別說明**：昔日七期素食懷石指標「鈺善閣（台中店）」已結束營業；此外，日式懷石名店「飛花落院」與法式私宅「中山招待所」亦可提前預訂同價位精緻蔬食套餐。")
            lines.append("")

        lines.append("| 編號 | 餐廳名稱 | 風格／型態 | 行政區・地段 | 價位分級＆區間 | 服務費／水資 | 平日商業午餐與午間時段 | 榮譽＆評分 | 訂位難度＆訂金 | 連結 |")
        lines.append("| :---: | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :---: |")
        for r in items:
            lunch_col = f"**{r['weekday_lunch_status']}**<br>{r['lunch_price']}<br>（{r['lunch_hours']}）"
            honor_col = f"{r['honors']}<br>Google {r['google_rating']}"
            book_col = f"{r['booking_method']}<br>{r['booking_difficulty']}<br>{r['deposit_policy']}"
            style_col = f"{r['subcategory']}<br>*{r['venue_type']}*"
            price_col = f"**{r['price_tier']}**<br>{r['price_range']}"
            loc_col = f"**{r['district']}**<br>{r['area']}"
            lines.append(
                f"| {r['id']} | **{md_escape(r['name'])}**<br><sub>{md_escape(r['highlights'])}</sub> | "
                f"{md_escape(style_col)} | {md_escape(loc_col)} | {md_escape(price_col)} | "
                f"{md_escape(r['fee_and_water'])} | {md_escape(lunch_col)} | {md_escape(honor_col)} | "
                f"{md_escape(book_col)} | [官網／訂位]({r['booking_url']}) |"
            )
        lines.append("")

    # 避雷備忘錄
    lines.append("## 2025–2026 重大歇業與暫停營業避雷備忘錄")
    lines.append("")
    lines.append("以下餐廳常出現在舊版網路推薦文章中，惟經 2026 年 11 月即時核實已歇業、撤台、暫停營業或暫停內用，**均未計入上述 85 家營業中清單**：")
    lines.append("")
    lines.append("| 餐廳名稱 | 原定位／榮譽 | 2026 最新狀態 | 核實說明 |")
    lines.append("| :--- | :--- | :--- | :--- |")
    for item in closed_list:
        lines.append(
            f"| **{md_escape(item['name'])}** | {md_escape(item['former_status'])} | "
            f"**{md_escape(item['status_2026'])}** | {md_escape(item['note'])} |"
        )
    lines.append("")

    # 資料來源
    lines.append("## 資料來源與核實說明")
    lines.append("")
    for src in meta["sources"]:
        lines.append(f"- {src}")
    lines.append("")
    for note in meta["notes"]:
        lines.append(f"- {note}")
    lines.append("")

    MD_PATH.write_text("\n".join(lines), encoding="utf-8")


def verify_outputs(payload: dict[str, Any]) -> list[str]:
    errs: list[str] = []
    expected_count = len(payload["restaurants"])

    # 1. 驗證 Excel
    wb = openpyxl.load_workbook(XLSX_PATH, data_only=False)
    expected_sheets = ["完整清單", "平日商業午餐專區", "米其林與五星飯店精選", "分類統計總覽"]
    if wb.sheetnames != expected_sheets:
        errs.append(f"Excel 工作表名稱不符：{wb.sheetnames} != {expected_sheets}")
    else:
        ws1 = wb["完整清單"]
        if ws1.max_row != expected_count + 1:
            errs.append(f"Excel 完整清單列數不符：{ws1.max_row - 1} != {expected_count}")
        if ws1.max_column != len(COLUMNS):
            errs.append(f"Excel 完整清單欄數不符：{ws1.max_column} != {len(COLUMNS)}")
        # 驗證超連結寫入
        missing_links = [
            row_i for row_i in range(2, ws1.max_row + 1)
            if not ws1.cell(row=row_i, column=20).hyperlink
        ]
        if missing_links:
            errs.append(f"Excel 完整清單缺少超連結列：{missing_links[:5]}")
        # 驗證公式存在
        ws4 = wb["分類統計總覽"]
        formula_cells = [
            c.value for row in ws4.iter_rows(values_only=False) for c in row
            if isinstance(c.value, str) and c.value.startswith("=")
        ]
        if len(formula_cells) < 50:
            errs.append(f"Excel 分類統計總覽動態公式數量偏低（僅 {len(formula_cells)} 個）")

    # 2. 驗證 CSV（含 UTF-8 BOM 與列數）
    raw = CSV_PATH.read_bytes()
    if not raw.startswith(b"\xef\xbb\xbf"):
        errs.append("CSV 缺少 UTF-8 BOM 表頭（Windows Excel 開啟可能亂碼）")
    with CSV_PATH.open("r", encoding="utf-8-sig", newline="") as f:
        rows = list(csv.reader(f))
    if len(rows) != expected_count + 1:
        errs.append(f"CSV 列數不符：{len(rows) - 1} != {expected_count}")
    if len(rows[0]) != len(COLUMNS):
        errs.append(f"CSV 欄數不符：{len(rows[0])} != {len(COLUMNS)}")

    # 3. 驗證 Markdown
    md_text = MD_PATH.read_text(encoding="utf-8")
    for r in payload["restaurants"]:
        if r["id"] not in md_text:
            errs.append(f"Markdown 遺漏編號：{r['id']} ({r['name']})")
    for cat in VALID_CATEGORIES:
        if f"{cat}（" not in md_text:
            errs.append(f"Markdown 遺漏分類標題：{cat}")

    return errs


def main() -> int:
    parser = argparse.ArgumentParser(description="驗證並建置台中市高檔餐廳整理清單多格式檔案")
    parser.add_argument("--strict", action="store_true", help="啟用嚴格區間與完整性驗證")
    args = parser.parse_args()

    if not DATA_PATH.exists():
        print(f"[ERROR] 找不到主資料檔：{DATA_PATH}", file=sys.stderr)
        return 1

    payload = json.loads(DATA_PATH.read_text(encoding="utf-8"))
    errors = validate_data(payload, strict=args.strict)
    if errors:
        print(f"[FAIL] 資料驗證失敗，共 {len(errors)} 項錯誤：", file=sys.stderr)
        for e in errors:
            print(f"  - {e}", file=sys.stderr)
        return 1

    build_excel(payload)
    build_csv(payload)
    build_markdown(payload)

    out_errors = verify_outputs(payload)
    if out_errors:
        print(f"[FAIL] 輸出檔案回讀驗證失敗，共 {len(out_errors)} 項錯誤：", file=sys.stderr)
        for e in out_errors:
            print(f"  - {e}", file=sys.stderr)
        return 1

    restaurants = payload["restaurants"]
    biz_cnt = sum(1 for r in restaurants if r["weekday_lunch_status"] == "有（平日商業午餐）")
    set_cnt = sum(1 for r in restaurants if r["weekday_lunch_status"] == "有（午間限定套餐）")
    same_cnt = sum(1 for r in restaurants if r["weekday_lunch_status"] == "午晚同價")
    none_cnt = sum(1 for r in restaurants if r["weekday_lunch_status"] == "無（僅供晚餐或僅假日午間）")

    print("[OK] 資料檢核與三格式檔案建置＋回讀驗證全部通過！")
    print(f"  - 總計收錄：{len(restaurants)} 家營業中頂級餐廳（涵蓋 {len(VALID_CATEGORIES)} 大主類別）")
    print(f"  - 商午統計：平日商業午餐 {biz_cnt} 家｜午間限定套餐 {set_cnt} 家｜午晚同價 {same_cnt} 家｜僅晚餐/假日午 {none_cnt} 家")
    print(f"  - 避雷備忘：{len(payload.get('excluded_or_closed_2025_2026', []))} 家 2025–2026 歇業／暫停名單")
    print(f"  - 輸出檔案：\n    1. {XLSX_PATH}\n    2. {CSV_PATH}\n    3. {MD_PATH}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
