#!/usr/bin/env python3
"""
从《崔玉涛42天月子餐食谱-1.xlsx》生成自包含的移动端单文件 index.html。
用法：python3 build.py
"""
from __future__ import annotations

import json
import re
from datetime import datetime
from pathlib import Path
import openpyxl

ROOT = Path(__file__).resolve().parent
EXCEL_PATH = ROOT / "崔玉涛42天月子餐食谱-1.xlsx"
TEMPLATE_PATH = ROOT / "template.html"
OUTPUT_PATH = ROOT / "index.html"

MEAL_SLOTS = [
    {"key": "breakfast", "name": "早餐", "time": "08:00 前", "hour": 8, "kind": "main"},
    {"key": "snack_am", "name": "上午加餐", "time": "10:00", "hour": 10, "kind": "snack"},
    {"key": "lunch", "name": "中餐", "time": "12:00", "hour": 12, "kind": "main"},
    {"key": "snack_pm", "name": "下午加餐", "time": "15:00", "hour": 15, "kind": "snack"},
    {"key": "dinner", "name": "晚餐", "time": "18:00", "hour": 18, "kind": "main"},
    {"key": "snack_night", "name": "晚间加餐", "time": "21:00", "hour": 21, "kind": "snack"},
]

WARN_KEYWORDS = ("堵奶", "待定", "上火", "少油", "慎")


def clean_text(value: object) -> str:
    if value is None:
        return ""
    text = str(value).replace("\r\n", "\n").replace("\r", "\n").strip()
    return re.sub(r"\n{2,}", "\n", text)


def parse_week_header(raw: str) -> tuple[int, str, str]:
    lines = [line.strip() for line in clean_text(raw).split("\n") if line.strip()]
    first = lines[0] if lines else ""
    m = re.search(r"第\s*(\d+)\s*周", first)
    week_num = int(m.group(1)) if m else 1
    subtitle = lines[1] if len(lines) > 1 else ""
    subtitle_clean = re.sub(r"[（(][^）)]*天[）)]", "", subtitle).strip()
    return week_num, f"第 {week_num} 周", subtitle_clean or subtitle


def parse_dish_line(line: str) -> dict:
    """拆分单行菜品：主菜名 + 括号备选/备注 + 是否包含注意事项。"""
    text = line.strip()
    # 匹配尾部或中间的中文/英文括号内容
    m = re.match(r"^([^（(]+?)[（(]([^）)]+)[）)](.*)$", text)
    if not m:
        is_warn = any(k in text for k in WARN_KEYWORDS)
        return {"name": text, "alt": "", "warn": is_warn, "raw": text}

    main_part = (m.group(1).strip() + m.group(3).strip()).strip()
    bracket_part = m.group(2).strip()
    is_warn = any(k in text for k in WARN_KEYWORDS)

    # 如果括号内容是警告/待定，保留为 warnNote；否则作为可替换项
    if any(k in bracket_part for k in WARN_KEYWORDS):
        return {
            "name": main_part or text,
            "alt": "",
            "warn": True,
            "warnText": bracket_part,
            "raw": text,
        }
    return {
        "name": main_part or text,
        "alt": bracket_part,
        "warn": is_warn,
        "warnText": "",
        "raw": text,
    }


def parse_meal_cell(raw: object) -> list[dict]:
    text = clean_text(raw)
    if not text:
        return []
    lines = [ln.strip() for ln in text.split("\n") if ln.strip()]
    return [parse_dish_line(ln) for ln in lines]


def load_excel_data(path: Path) -> dict:
    wb = openpyxl.load_workbook(path, data_only=True)
    ws_meals = wb["42天月子餐食谱"]
    ws_notes = wb["每周注意事项"]

    weeks_map: dict[int, dict] = {}
    for r in range(3, ws_notes.max_row + 1):
        w_raw = ws_notes.cell(r, 1).value
        note_raw = ws_notes.cell(r, 2).value
        if not w_raw:
            continue
        week_num, label, goal = parse_week_header(str(w_raw))
        note_text = clean_text(note_raw)
        paragraphs = [p.strip() for p in note_text.split("\n") if p.strip()]
        weeks_map[week_num] = {
            "week": week_num,
            "label": label,
            "goal": goal,
            "range": f"{(week_num - 1) * 7 + 1}–{week_num * 7} 天",
            "noteSummary": paragraphs[0][:44] + ("…" if len(paragraphs[0]) > 44 else "") if paragraphs else "",
            "noteParagraphs": paragraphs,
        }

    days: list[dict] = []
    for r in range(3, ws_meals.max_row + 1):
        w_raw = ws_meals.cell(r, 1).value
        day_in_week_raw = ws_meals.cell(r, 2).value
        postpartum_raw = ws_meals.cell(r, 3).value
        if not w_raw and not postpartum_raw:
            continue
        week_num, label, goal = parse_week_header(str(w_raw))
        if week_num not in weeks_map:
            weeks_map[week_num] = {
                "week": week_num,
                "label": label,
                "goal": goal,
                "range": f"{(week_num - 1) * 7 + 1}–{week_num * 7} 天",
                "noteSummary": "",
                "noteParagraphs": [],
            }
        day_index = len(days) + 1
        m_day = re.search(r"(\d+)", str(postpartum_raw or ""))
        day_num = int(m_day.group(1)) if m_day else day_index
        m_diw = re.search(r"(\d+)", str(day_in_week_raw or ""))
        day_in_week = int(m_diw.group(1)) if m_diw else ((day_num - 1) % 7 + 1)

        meals = []
        for idx, slot in enumerate(MEAL_SLOTS):
            cell_val = ws_meals.cell(r, 4 + idx).value
            dishes = parse_meal_cell(cell_val)
            meals.append({
                "key": slot["key"],
                "name": slot["name"],
                "time": slot["time"],
                "hour": slot["hour"],
                "kind": slot["kind"],
                "dishes": dishes,
            })

        days.append({
            "day": day_num,
            "week": week_num,
            "dayInWeek": day_in_week,
            "title": f"产后第 {day_num} 天",
            "meals": meals,
        })

    weeks = [weeks_map[k] for k in sorted(weeks_map.keys())]
    return {
        "title": "42 天月子餐食谱",
        "sourceFile": path.name,
        "generatedAt": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "totalDays": len(days),
        "weeks": weeks,
        "days": days,
    }


def main() -> None:
    if not EXCEL_PATH.exists():
        raise FileNotFoundError(f"找不到数据文件：{EXCEL_PATH}")
    if not TEMPLATE_PATH.exists():
        raise FileNotFoundError(f"找不到模板文件：{TEMPLATE_PATH}")

    data = load_excel_data(EXCEL_PATH)
    template = TEMPLATE_PATH.read_text(encoding="utf-8")
    payload = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
    if "__MEAL_DATA__" not in template:
        raise ValueError("template.html 中缺少 __MEAL_DATA__ 占位符")

    output_html = template.replace("__MEAL_DATA__", payload)
    OUTPUT_PATH.write_text(output_html, encoding="utf-8")
    print(f"已生成 {OUTPUT_PATH.name}（共 {data['totalDays']} 天，{len(data['weeks'])} 周，数据源：{EXCEL_PATH.name}）")


if __name__ == "__main__":
    main()
