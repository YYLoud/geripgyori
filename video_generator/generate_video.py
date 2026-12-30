#!/usr/bin/env python3
"""PGY 老年醫學 Orientation & 教學活動表 — 9:16 自動配音＋字幕影片產生器。

使用方式範例:
  python video_generator/generate_video.py \
      --include-orientation \
      --schedule "115年10月_老年醫學科教學活動表.docx" \
      --output "video_generator/output/demo_115年10月_orientation_9x16.mp4"
"""

from __future__ import annotations

import argparse
import asyncio
import functools
import gc
import io
import json
import math
import os
import re
import shutil
import subprocess
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import edge_tts
import imageio_ffmpeg
from PIL import Image, ImageDraw, ImageFont

# ---------------------------------------------------------------------------
# 常數與主題設定
# ---------------------------------------------------------------------------
W, H = 1080, 1920
CONTENT_MAX_Y = 1540  # 字幕安全區為 y = 1560..1845，所有卡片嚴格維持在 1540 以上
FOOTER_Y = 1875

LEAD_IN_SEC = 0.30
TAIL_OUT_SEC = 0.40

FONT_BOLD_PATH = r"C:\Windows\Fonts\msjhbd.ttc"
FONT_REG_PATH = r"C:\Windows\Fonts\msjh.ttc"

LINUX_BOLD_FONT_CANDIDATES = (
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/noto-cjk/NotoSansCJK-Bold.ttc",
)
LINUX_REG_FONT_CANDIDATES = (
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
)


@functools.lru_cache(maxsize=4)
def _resolve_font_spec(bold: bool = True) -> tuple[str, int]:
    """依作業系統自動解析繁體中文字型路徑與 TTC index（Windows 微軟正黑體 / Linux Noto Sans CJK TC）。"""
    env_key = "GERI_FONT_BOLD" if bold else "GERI_FONT_REG"
    env_val = os.environ.get(env_key, "").strip()
    if env_val and Path(env_val).is_file():
        return (env_val, 0)

    win_path = FONT_BOLD_PATH if bold else FONT_REG_PATH
    if Path(win_path).is_file():
        return (win_path, 0)

    # Linux / Docker：優先用 fc-match 精準取得繁體中文（TC）的檔案路徑與 TTC index
    fc_match = shutil.which("fc-match")
    if fc_match:
        pattern = "Noto Sans CJK TC:bold" if bold else "Noto Sans CJK TC:regular"
        try:
            proc = subprocess.run(
                [fc_match, "-f", "%{file}|%{index}", pattern],
                capture_output=True,
                text=True,
                timeout=5,
            )
            if proc.returncode == 0 and "|" in proc.stdout:
                fpath, idx_str = proc.stdout.strip().rsplit("|", 1)
                if fpath and Path(fpath).is_file():
                    return (fpath, int(idx_str) if idx_str.isdigit() else 0)
        except Exception:  # noqa: BLE001
            pass

    candidates = LINUX_BOLD_FONT_CANDIDATES if bold else LINUX_REG_FONT_CANDIDATES
    for cand in candidates:
        if Path(cand).is_file():
            # Debian fonts-noto-cjk 的 NotoSansCJK-*.ttc 通常 index 3 為 TC
            return (cand, 3 if cand.lower().endswith(".ttc") else 0)

    raise FileNotFoundError(
        "找不到可用的繁體中文字型（Windows 需微軟正黑體，Linux 需安裝 fonts-noto-cjk 或設定 GERI_FONT_BOLD / GERI_FONT_REG）。"
    )


def _resolve_subtitle_font() -> str:
    env_font = os.environ.get("GERI_SUBTITLE_FONT", "").strip()
    if env_font:
        return env_font
    return "Microsoft JhengHei" if os.name == "nt" else "Noto Sans CJK TC"

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

THEMES: dict[str, dict[str, Any]] = {
    "coral": {
        "name": "活力暖陽",
        "bg": "#FFFBF5",
        "bgAlt": "#FFF2E6",
        "primary": "#FF6B4A",
        "secondary": "#0D9488",
        "accent": "#F59E0B",
        "purple": "#7C3AED",
        "danger": "#DC2626",
        "dangerBg": "#FEF2F2",
        "dangerBorder": "#FCA5A5",
        "dark": "#1E293B",
        "muted": "#475569",
        "cardBg": "#FFFFFF",
        "cardBorder": "#FDE2D2",
        "coverGrad": ("#FF6B4A", "#FF8E53"),
    },
    "ocean": {
        "name": "新光亮彩",
        "bg": "#F0F7FF",
        "bgAlt": "#E0EEFF",
        "primary": "#1B5E8A",
        "secondary": "#0EA5E9",
        "accent": "#F59E0B",
        "purple": "#10B981",
        "danger": "#DC2626",
        "dangerBg": "#FEF2F2",
        "dangerBorder": "#FCA5A5",
        "dark": "#0D1B2A",
        "muted": "#475569",
        "cardBg": "#FFFFFF",
        "cardBorder": "#CBE0F5",
        "coverGrad": ("#1B5E8A", "#0EA5E9"),
    },
    "mint": {
        "name": "清新薄荷",
        "bg": "#F2FBF8",
        "bgAlt": "#E0F7EF",
        "primary": "#0284C7",
        "secondary": "#10B981",
        "accent": "#F97316",
        "purple": "#6366F1",
        "danger": "#DC2626",
        "dangerBg": "#FEF2F2",
        "dangerBorder": "#FCA5A5",
        "dark": "#0F172A",
        "muted": "#475569",
        "cardBg": "#FFFFFF",
        "cardBorder": "#BFEAD9",
        "coverGrad": ("#0284C7", "#10B981"),
    },
}

DEFAULT_CONTACTS = [
    {"role": "臨床老師", "name": "陳霈容 醫師", "ext": "852091", "note": "老年醫學科"},
    {"role": "臨床老師", "name": "葉鎧境 醫師", "ext": "851939", "note": "老年醫學科"},
    {"role": "臨床老師", "name": "林威佑 醫師", "ext": "851880", "note": "老年醫學科"},
    {"role": "臨床老師", "name": "葉勁甫 醫師", "ext": "852112", "note": "老年醫學科"},
    {"role": "個管師", "name": "林威翰", "ext": "810906", "note": "PAC（骨折／衰弱高齡）"},
    {"role": "個管師", "name": "陳慧", "ext": "—", "note": "PAC（中風）"},
    {"role": "專科護理師", "name": "郭渝萱", "ext": "810949", "note": "紙本作業繳交"},
    {"role": "科助理", "name": "戴翌安", "ext": "810238", "note": "A014833@ms.skh.org.tw"},
]


# ---------------------------------------------------------------------------
# 1. DOCX 解析模組（移植自 ig_懶人包產生器.html）
# ---------------------------------------------------------------------------
def read_docx_xml(docx_path: Path) -> ET.Element:
    """讀取 .docx 內部的 word/document.xml 並回傳根節點。"""
    with zipfile.ZipFile(docx_path, "r") as zf:
        if "word/document.xml" not in zf.namelist():
            raise ValueError(f"在 {docx_path} 中找不到 word/document.xml")
        xml_bytes = zf.read("word/document.xml")
    return ET.fromstring(xml_bytes)


def get_para_text(p_elem: ET.Element) -> str:
    """擷取段落內所有 w:t 文字。"""
    parts = [t.text for t in p_elem.iter(f"{W_NS}t") if t.text]
    return "".join(parts).strip()


def get_cell_paras(tc_elem: ET.Element) -> list[dict[str, str]]:
    """擷取儲存格內每個非空段落文字及其文字顏色。"""
    res: list[dict[str, str]] = []
    for p in tc_elem.iter(f"{W_NS}p"):
        text = get_para_text(p)
        if not text:
            continue
        color = ""
        for c in p.iter(f"{W_NS}color"):
            val = c.attrib.get(f"{W_NS}val") or c.attrib.get("val") or ""
            if val and val != "auto":
                color = val
                break
        res.append({"text": text, "color": color})
    return res


def get_table_rows(tbl_elem: ET.Element) -> list[list[list[dict[str, str]]]]:
    """擷取表格每一列與每一儲存格的段落列表。"""
    rows: list[list[list[dict[str, str]]]] = []
    for child in tbl_elem:
        if child.tag == f"{W_NS}tr":
            cells: list[list[dict[str, str]]] = []
            for tc in child:
                if tc.tag == f"{W_NS}tc":
                    cells.append(get_cell_paras(tc))
            rows.append(cells)
    return rows


def get_default_orientation(year: str = "115", month: str = "11", has_outreach: bool = True) -> dict[str, Any]:
    return {
        "year": year,
        "month": month,
        "hasOutreach": has_outreach,
        "contacts": [dict(c) for c in DEFAULT_CONTACTS],
    }


def parse_orientation_docx(docx_path: Path) -> dict[str, Any]:
    root = read_docx_xml(docx_path)
    body = root.find(f"{W_NS}body")
    if body is None:
        raise ValueError(f"在 {docx_path} 中找不到 body 節點")

    all_text = [t for p in body.iter(f"{W_NS}p") if (t := get_para_text(p))]
    full = "\n".join(all_text)

    year, month = "115", "6"
    ym = re.search(r"(\d{2,3})年\s*(\d{1,2})月", full)
    if ym:
        year, month = ym.group(1), ym.group(2)
    has_outreach = "本月無院外訓練" not in full

    contacts: list[dict[str, str]] = []
    for tbl in body.iter(f"{W_NS}tbl"):
        rows = get_table_rows(tbl)
        if len(rows) > 1 and len(rows[0]) >= 3:
            h0 = rows[0][0][0]["text"] if rows[0][0] else ""
            if "身份" in h0:
                for row in rows[1:]:
                    contacts.append({
                        "role": "".join(x["text"] for x in row[0]) if len(row) > 0 else "",
                        "name": "".join(x["text"] for x in row[1]) if len(row) > 1 else "",
                        "ext": "".join(x["text"] for x in row[2]) if len(row) > 2 else "",
                        "note": "".join(x["text"] for x in row[3]) if len(row) > 3 else "",
                    })

    if not contacts:
        contacts = get_default_orientation(year, month, has_outreach)["contacts"]

    return {
        "year": year,
        "month": month,
        "hasOutreach": has_outreach,
        "contacts": contacts,
    }


def _event_sort_key(ev: dict[str, str]) -> int:
    src = f"{ev.get('date', '')} {ev.get('text', '')}"
    m = re.search(r"(\d{1,2})/(\d{1,2})", src)
    base = int(m.group(1)) * 100 + int(m.group(2)) if m else 9999
    tie = 0 if ev.get("kind") == "outreach" else 1
    return base * 10 + tie


def parse_schedule_docx(docx_path: Path) -> dict[str, Any]:
    root = read_docx_xml(docx_path)
    body = root.find(f"{W_NS}body")
    if body is None:
        raise ValueError(f"在 {docx_path} 中找不到 body 節點")

    tables = list(body.iter(f"{W_NS}tbl"))
    if not tables:
        raise ValueError("在教學活動表中找不到表格")

    # Table 0: 月曆
    cal_rows = get_table_rows(tables[0])
    title_str = cal_rows[0][0][0]["text"] if (cal_rows and cal_rows[0] and cal_rows[0][0]) else ""
    year, month = "115", "10"
    ym = re.search(r"(\d{2,3})年\s*(\d{1,2})月", title_str)
    if not ym:
        # 備援：若標題在表格外的段落，也一併搜尋年份與月份
        body_head = "\n".join(get_para_text(p) for p in list(body.iter(f"{W_NS}p"))[:15])
        ym = re.search(r"(\d{2,3})年\s*(\d{1,2})月", body_head)
    if ym:
        year, month = ym.group(1), ym.group(2)

    weekdays = ["W1", "W2", "W3", "W4", "W5"]
    special_events: list[dict[str, str]] = []

    r = 2
    while r + 1 < len(cal_rows):
        date_row = cal_rows[r]
        content_row = cal_rows[r + 1]
        week_outreach: list[dict[str, str]] = []
        for c in range(5):
            if c >= len(date_row) or not date_row[c]:
                continue
            date_txt = date_row[c][0]["text"]
            if not date_txt:
                continue
            m_date = re.match(r"^(\d{1,2})/(\d{1,2})$", date_txt)
            if m_date and int(m_date.group(1)) != int(month):
                continue

            items = content_row[c] if c < len(content_row) else []
            for item in items:
                txt = item["text"]
                color = item.get("color", "")
                if txt == "假日":
                    special_events.append({"date": date_txt, "dow": weekdays[c], "text": "國定／休假日", "kind": "holiday"})
                elif color == "4A7C59" or "院外訓練同步進行" in txt:
                    week_outreach.append({"date": date_txt, "dow": weekdays[c]})
                elif "回饋會議" in txt or "院外訓練回饋" in txt:
                    special_events.append({"date": date_txt, "dow": weekdays[c], "text": txt, "kind": "feedback"})
                elif weekdays[c] == "W1" and "13:10" in txt and "團隊會議" in txt:
                    special_events.append({"date": date_txt, "dow": "W1", "text": "13:10 跨團隊會議", "kind": "mon1310"})
                elif "神放跨科討論會" in txt:
                    special_events.append({"date": date_txt, "dow": weekdays[c], "text": txt, "kind": "neuro"})
                elif re.search(r"journal\s*reading", txt, re.IGNORECASE):
                    special_events.append({"date": date_txt, "dow": weekdays[c], "text": "Journal Reading（09:00 晨會時段）", "kind": "journal"})

        if len(week_outreach) == 1:
            special_events.append({
                "date": week_outreach[0]["date"],
                "dow": week_outreach[0]["dow"],
                "text": "院外訓練（同步進行）",
                "kind": "outreach",
            })
        elif len(week_outreach) == 5:
            special_events.append({
                "date": f"{week_outreach[0]['date']}–{week_outreach[4]['date']}",
                "dow": "",
                "text": "院外訓練週（W1–W5 同步進行）",
                "kind": "outreach",
            })
        elif len(week_outreach) > 1:
            joined = "、".join(f"{x['date']}({x['dow']})" for x in week_outreach)
            special_events.append({
                "date": "院外訓練",
                "dow": "",
                "text": f"{joined} 院外訓練",
                "kind": "outreach",
            })
        r += 2

    special_events.sort(key=_event_sort_key)

    # Table 1: 固定每週教學活動參考表
    weekly_ref: list[dict[str, str]] = []
    if len(tables) >= 2:
        ref_rows = get_table_rows(tables[1])
        current_week = ""
        for row in ref_rows[1:]:
            offset = 0
            if len(row) == 5:
                first_txt = "".join(x["text"] for x in row[0])
                if first_txt:
                    current_week = first_txt
                offset = 1
            else:
                first_txt = "".join(x["text"] for x in row[0]) if row else ""
                if first_txt and re.match(r"^W\d", first_txt):
                    current_week = first_txt
                    offset = 1
                else:
                    offset = 0

            if len(row) >= offset + 4:
                time_s = "".join(x["text"] for x in row[offset])
                act_s = "".join(x["text"] for x in row[offset + 1])
                loc_s = "".join(x["text"] for x in row[offset + 2])
                doc_s = "".join(x["text"] for x in row[offset + 3])
                if act_s:
                    weekly_ref.append({
                        "week": current_week,
                        "time": time_s,
                        "act": act_s,
                        "loc": loc_s,
                        "doc": doc_s,
                    })

    # Table 2: 門診教學時段
    clinic_sessions: list[dict[str, str]] = []
    if len(tables) >= 3:
        c_rows = get_table_rows(tables[2])
        for row in c_rows[1:]:
            if len(row) >= 6:
                clinic_sessions.append({
                    "date": "".join(x["text"] for x in row[0]),
                    "dow": "".join(x["text"] for x in row[1]),
                    "time": "".join(x["text"] for x in row[2]),
                    "trainee": "".join(x["text"] for x in row[3]),
                    "loc": "".join(x["text"] for x in row[4]),
                    "doc": "".join(x["text"] for x in row[5]),
                })

    if not weekly_ref and not special_events and not clinic_sessions:
        raise ValueError(
            "「教學活動表」欄位未能解析出任何月曆、固定行程或門診時段——"
            "請確認是否誤把「Orientation 手冊」或「院外訓練」檔案上傳到「教學活動表」這一格！"
        )

    return {
        "year": year,
        "month": month,
        "specialEvents": special_events,
        "weeklyRef": weekly_ref,
        "clinicSessions": clinic_sessions,
    }


def parse_outreach_docx(docx_path: Path) -> dict[str, Any]:
    root = read_docx_xml(docx_path)
    body = root.find(f"{W_NS}body")
    if body is None:
        raise ValueError(f"在 {docx_path} 中找不到 body 節點")

    lines = [t for p in body.iter(f"{W_NS}p") if (t := get_para_text(p))]
    full = "\n".join(lines)

    month = ""
    m_match = re.search(r"(\d{1,2})\s*月\s*課程表", full)
    if m_match:
        month = m_match.group(1)

    topic = "認識高血壓"
    t_match = re.search(r"本次演講主題為[『「]([^』」]+)[』」]", full)
    if t_match:
        topic = t_match.group(1).strip()

    report_date = "（請見群組公告）"
    r_match = re.search(r"成果報告[：:]\s*([^\n]+?上午\s*11\s*點)", full)
    if r_match:
        report_date = r_match.group(1).strip()

    presenter = ""
    wed_date = ""
    doctor_days: list[dict[str, Any]] = []
    tables = list(body.iter(f"{W_NS}tbl"))
    if tables:
        rows = get_table_rows(tables[0])
        header_row = rows[0] if rows else []
        wed_col_idx = -1
        for idx, cell in enumerate(header_row):
            if "星期三" in "".join(x["text"] for x in cell):
                wed_col_idx = idx
                break
        if wed_col_idx == -1 and len(header_row) >= 4:
            wed_col_idx = 3

        out_row = next((r for r in rows if r and "院外訓練" in "".join(x["text"] for x in r[0])), None)
        in_row = next((r for r in rows if r and "院內留守" in "".join(x["text"] for x in r[0])), None)

        if wed_col_idx != -1 and wed_col_idx < len(header_row):
            h_txt = " ".join(x["text"] for x in header_row[wed_col_idx])
            dm = re.search(r"(\d{1,2}/\d{1,2})", h_txt)
            if dm:
                wed_date = dm.group(1)
            if out_row and wed_col_idx < len(out_row):
                names = [x["text"].strip() for x in out_row[wed_col_idx] if x["text"].strip() and "暫停" not in x["text"]]
                if names:
                    presenter = "、".join(names)

        dow_chars = ["一", "二", "三", "四", "五"]
        doc_map: dict[str, list[str]] = {}
        max_col = min(5, len(header_row) - 1)
        for c in range(1, max_col + 1):
            h_txt = " ".join(x["text"] for x in header_row[c])
            dm = re.search(r"(\d{1,2}/\d{1,2})", h_txt)
            wm = re.search(r"星期([一二三四五])", h_txt)
            dow_ch = wm.group(1) if wm else dow_chars[c - 1]
            day_lbl = f"{dm.group(1)}({dow_ch})" if dm else f"星期{dow_ch}"

            if in_row and c < len(in_row):
                for x in in_row[c]:
                    nm = re.sub(r"\(pm\s*off\)", "", x["text"], flags=re.IGNORECASE).strip()
                    if nm and nm != "—" and nm not in doc_map:
                        doc_map[nm] = []
            if out_row and c < len(out_row):
                for x in out_row[c]:
                    nm = x["text"].strip()
                    if nm and "暫停" not in nm:
                        doc_map.setdefault(nm, []).append(day_lbl)

        for name, days in doc_map.items():
            doctor_days.append({"name": name, "days": days})

    return {
        "month": month,
        "topic": topic,
        "reportDate": report_date,
        "presenter": presenter,
        "wedDate": wed_date,
        "doctorDays": doctor_days,
    }


# ---------------------------------------------------------------------------
# 2. 分鏡與口語講稿產生
# ---------------------------------------------------------------------------
def _dow_zh(dow: str) -> str:
    mapping = {"W1": "週一", "W2": "週二", "W3": "週三", "W4": "週四", "W5": "週五"}
    return mapping.get(dow, dow)


def _spoken_date(text: str) -> str:
    """將 10/8 格式轉為 10月8日，避免 TTS 誤讀為分數。"""
    return re.sub(r"(\d{1,2})/(\d{1,2})", r"\1月\2日", text)


def _spoken_doc(doc: str) -> str:
    doc = doc.strip()
    if doc.endswith("醫師") or doc.endswith("主任") or doc.endswith("老師"):
        return doc
    return f"{doc} 醫師"


def _fmt_spoken_hm(h: int, m: int, include_period: bool = True) -> str:
    if h < 12:
        period, h12 = "上午", h
    elif h == 12:
        period, h12 = "中午", 12
    elif h < 18:
        period, h12 = "下午", h - 12
    else:
        period, h12 = "晚上", h - 12
    prefix = period if include_period else ""
    return f"{prefix}{h12}點{m}分" if m else f"{prefix}{h12}點"


def _spoken_time_range(match: re.Match[str]) -> str:
    h1, m1, h2, m2 = (int(match.group(i)) for i in range(1, 5))
    start_str = _fmt_spoken_hm(h1, m1, include_period=True)
    # 若起訖在同一時段（例如 11:00-12:00 或 14:00-16:00），結束時間省略重複的上午/下午
    same_period = (h1 < 12 and h2 <= 12) or (12 < h1 < 18 and 12 < h2 < 18) or (h1 >= 18 and h2 >= 18)
    end_str = _fmt_spoken_hm(h2, m2, include_period=not same_period)
    return f"{start_str}至{end_str}"


def _spoken_event_text(text: str) -> str:
    """整理活動字串（如 07:30 神內晨會12:30 神內午餐會、11:00-12:00 回饋會議）以便流暢朗讀。"""
    s = text.replace("／", "或").replace("（", "，").replace("）", "")
    # 先在緊貼中文字後的時間前補頓號，但不破壞時間區間（如 11:00-12:00）
    s = re.sub(r"(?<=[^\d\s、，；\-–—~～至到])(\d{1,2}:\d{2})", r"、\1", s)
    # 將時間區間（11:00-12:00、14:00~15:30）轉為自然口語（上午11點至12點、下午2點至3點30分）
    s = re.sub(r"(\d{1,2}):(\d{2})\s*[-–—~～]\s*(\d{1,2}):(\d{2})", _spoken_time_range, s)
    s = re.sub(r"^[、，]+|[、，]+$", "", s)
    return s


def build_storyboard(
    orientation: dict[str, Any] | None,
    schedule: dict[str, Any] | None,
    outreach: dict[str, str] | None,
) -> dict[str, Any]:
    """組裝各頁投影片資料與台灣臨床口語講稿。"""
    slides: list[dict[str, Any]] = []

    if orientation:
        yr = orientation["year"]
        mo = orientation["month"]
        has_out = orientation["hasOutreach"]

        # 1. 封面
        outreach_bullet = (
            "院外訓練：養護機構與錸工場參訪"
            if has_out
            else "本月專注院內訓練（無院外參訪）"
        )
        outreach_nar = (
            "第二，院外訓練會安排養護機構與錸工場參訪。"
            if has_out
            else "第二，本月專注在院內訓練，沒有院外參訪。"
        )
        slides.append({
            "id": "ori-cover",
            "kind": "ori_cover",
            "tag": f"{yr}年 {mo}月 · 新光醫院",
            "title": "PGY 老年醫學科 Orientation",
            "narration": (
                f"歡迎來到新光醫院老年醫學科！這是 {yr} 年 {mo} 月的 PGY Orientation 影音導覽。"
                "本次導覽包含三個重點：第一，院內訓練包含急性病房照護與教學門診；"
                f"{outreach_nar}"
                "第三，帶大家快速掌握本月的作業清單、臨床 SOP 與重要聯絡分機。"
            ),
            "data": {
                "year": yr,
                "month": mo,
                "bullets": [
                    "院內訓練：急性病房照護 ＋ 教學門診",
                    outreach_bullet,
                    "快速掌握：作業清單、臨床 SOP 與聯絡分機",
                ],
            },
        })

        # 2. 訓練架構 & 值班規範
        slides.append({
            "id": "ori-arch",
            "kind": "ori_arch",
            "tag": "01 · 訓練架構與作息",
            "title": "訓練架構 & 值班規範",
            "narration": (
                "先看整體的訓練架構與值班規範。院內訓練包含急性照護病房的 Primary 與 Combined care，"
                "以及老年醫學科教學門診，每人至少參與兩次；門診跟診時間為上午診 08:30 開始、下午診 14:00 開始。"
                + (
                    "院外訓練包含養護機構參訪，認識長照體系實務運作；"
                    "錸工場參訪僅安排一位學員前往，前往者需要準備三十分鐘的衛教簡報。"
                    "特別提醒，院外訓練是和院內訓練同步進行，且每個人的院外訓練行程不同，"
                    "當沒有被安排到院外訓練行程時，就需要留在院內進行臨床照顧。"
                    "請務必詳閱「院外訓練 Orientation」Word 檔，上面會有詳細行程表以及參加的時間。"
                    if has_out
                    else "本月無院外訓練，可以專注於院內病房與門診學習。"
                )
                + "作息與值班規範方面，早上 07:30 上班、接新病人到下午 16:30、17:00 交班。"
                "每月值班上限原則為 6 班，採復健科與老年醫學科共同值班。"
                "最後提醒，遇到病人病情不穩、家屬要求解釋或處置有疑慮時，請務必立即通知主治醫師。"
            ),
            "data": {
                "hasOutreach": has_out,
                "inpatient": [
                    "急性照護病房：Primary & Combined care",
                    "老年醫學科門診：教學門診（至少 2 次）",
                    "跟診時間：上午診 08:30 開始 ／ 下午診 14:00 開始",
                ],
                "outreach": (
                    [
                        "養護機構參訪：長照體系實務運作",
                        "錸工場參訪（僅 1 位）：前往者需備 30 分鐘衛教簡報",
                        "院外與院內訓練同步進行，且每人行程不同；未被安排院外行程時，須留在院內進行臨床照顧",
                        "請詳閱「院外訓練 Orientation」Word 檔（含行程與時間）",
                    ]
                    if has_out
                    else ["本月無院外訓練，專注於院內病房與門診"]
                ),
                "duty": [
                    "上班 07:30 ｜ 接新病人至 16:30 ｜ 交班 17:00",
                    "值班上限：每月原則 6 班（復健＋老醫共同值班）",
                    "病情不穩、家屬要求解釋或處置疑慮請立即通知主治醫師",
                ],
            },
        })

        # 3. 本月必交作業 Checklist
        tasks = [
            {"tag": "口頭", "color": "primary", "text": "CGA 周全性評估報告 × 2 次（於團隊會議簡報）"},
            {
                "tag": "口頭",
                "color": "primary",
                "text": "期刊研讀 20 分鐘（僅參訪錸工場者免）" if has_out else "期刊研讀（含簡報，每人約 20 分鐘）",
            },
            {"tag": "紀錄", "color": "secondary", "text": "晨會記錄 ＋ 教學住診記錄單（至少 4 份）"},
            {"tag": "紀錄", "color": "secondary", "text": "教學門診記錄單（4–6 份）＋ 學習護照"},
            {"tag": "評量", "color": "purple", "text": "360 度評量（至少完成 1 次）"},
        ]
        if has_out:
            tasks.append({"tag": "院外", "color": "accent", "text": "院外心得報告 ＋ 錸工場衛教簡報（前往者製作）"})

        slides.append({
            "id": "ori-tasks",
            "kind": "ori_tasks",
            "tag": "02 · 完訓必看",
            "title": "本月必交作業 Checklist",
            "narration": (
                "接著確認本月必交作業清單。紙本作業請繳交給郭渝萱專科護理師或林威翰個管師，"
                "電子檔則上傳至 Line 群組記事本提供的 OneDrive 資料夾。"
                "具體項目共有"
                + ("六項：" if has_out else "五項：")
                + "第一，CGA 周全性評估報告兩次，於團隊會議簡報；"
                + (
                    "第二，期刊研讀二十分鐘，僅參訪錸工場的學員可免除；"
                    if has_out
                    else "第二，期刊研讀含簡報，每人約二十分鐘；"
                )
                + "第三，晨會記錄加上教學住診記錄單至少四份；"
                "第四，教學門診記錄單四到六份加上學習護照；"
                "第五，360 度評量至少完成一次"
                + ("；第六，院外心得報告加上錸工場衛教簡報，衛教簡報由前往該機構的學員製作。" if has_out else "。")
            ),
            "data": {
                "paperSubmit": "紙本繳交：郭渝萱 專科護理師 ／ 林威翰 個管師",
                "digitalSubmit": "電子檔：OneDrive 資料夾（見 Line 群組記事本）",
                "tasks": tasks,
            },
        })

        # 4. 4 大臨床 SOP
        slides.append({
            "id": "ori-sop",
            "kind": "ori_sop",
            "tag": "03 · 臨床工作提醒",
            "title": "4 大臨床 SOP 快速記憶",
            "narration": (
                "這頁整理四個最重要的臨床工作 SOP。"
                "第一，收案會診：會診單要註明老醫會診，社工欄勾選特殊個案中的其他；"
                "如果復健科曾經會診，請聯絡劉芯妤醫師，分機 851527，調整排程。"
                "第二，陽光復能專案：時間是每週二、週四下午 15:00 到 16:00，選定病人後依序執行。"
                "開立 Order 請在 Other 文字醫囑輸入 7K 老醫陽光復能專案 15:00 到 16:00；"
                "寫紀錄則在 Other Note 填寫參與 7K 老醫陽光復能專案 15:00 到 16:00。"
                "第三，出院轉機構：出院時須再附最新病摘，包含機構要求的報告，以及更新後的用藥；"
                "若需要做 COVID 快篩，請務必在上午先做，因為救護車大約上午十點到十一點會來接送。"
                "第四，CGA 電子檔命名：格式為評估日期、病人姓名加上病歷號，上傳至簡報資料夾，"
                "例如 20251218 王大明 12345678。"
            ),
            "data": {
                "cards": [
                    {
                        "badge": "01 收案會診",
                        "color": "primary",
                        "lines": [
                            "會診單註明「老醫會診」；社工勾「特殊個案 → 其他」",
                            "若復健科曾會診，聯絡劉芯妤醫師 (851527) 調整排程",
                        ],
                    },
                    {
                        "badge": "02 陽光復能專案",
                        "color": "accent",
                        "lines": [
                            "時間：每週二、四 15:00–16:00（選定病人後依序執行）",
                            "開 Order：Other 文字醫囑 → 7K 老醫陽光復能專案 15:00–16:00",
                            "寫紀錄：Other Note → 參與 7K 老醫陽光復能專案 15:00–16:00",
                        ],
                    },
                    {
                        "badge": "03 出院轉機構",
                        "color": "secondary",
                        "lines": [
                            "出院須再附最新病摘（含機構要求報告）與更新用藥",
                            "若需 COVID 快篩請「上午」先做（救護車約 10–11 點接）",
                        ],
                    },
                    {
                        "badge": "04 CGA 電子檔命名",
                        "color": "purple",
                        "lines": [
                            "格式：評估日期－病人姓名－病歷號（上傳簡報資料夾）",
                            "範例：20251218 王大明 12345678",
                        ],
                    },
                ]
            },
        })

        # 5. 重要聯絡人 & 分機
        docs = [c for c in orientation["contacts"] if "老師" in c["role"] or "醫師" in c["role"]]
        staff = [c for c in orientation["contacts"] if c not in docs]
        doc_names = "、".join(_spoken_doc(d["name"]) for d in docs[:4])
        staff_desc = "；".join(
            f"{s['role']}{s['name']}"
            + (f"，負責{s['note']}" if s.get("note") and "@" not in s["note"] else "，負責行政聯絡")
            for s in staff[:4]
        )
        slides.append({
            "id": "ori-contacts",
            "kind": "ori_contacts",
            "tag": "04 · 截圖保存",
            "title": "重要聯絡人 & 分機速查",
            "narration": (
                f"這一頁建議截圖保存。畫面上方是我們老年醫學科的臨床指導老師，包含{doc_names}，"
                "每位老師的院內分機號碼都已經列在卡片上。"
                f"下方則是團隊夥伴的聯絡資訊，包含：{staff_desc}。"
                "遇到臨床或行政問題，都可以照畫面上的分機或信箱隨時聯繫。"
            ),
            "data": {"contacts": orientation["contacts"]},
        })

        # 6. 腦中風急症 (1/2)
        slides.append({
            "id": "ori-stroke-1",
            "kind": "ori_stroke_1",
            "tag": "05 · 急症必備 (1/2)",
            "title": "腦中風急症辨別 & 求助",
            "narration": (
                "接著是急症必備第一頁：腦中風急症辨別與求助。"
                "初期如果不確定如何開立醫囑，可以先從全院組套的神經科中，參考急診神經科會診單。"
                "請記住黃金治療時間：發作或距離最後正常 4.5 小時內，評估施打血栓溶解劑 rt-PA；"
                "發作或距離最後正常 24 小時內且懷疑大血管阻塞，則評估動脈取栓 EVT。"
                "當病人出現以下症狀時要強烈懷疑大血管阻塞："
                "像大片腦半球中風的表現，包含意識改變、雙眼偏一邊、單側偏癱與失語症；"
                "像腦幹中風的表現，包含意識改變、雙眼偏一邊或脫窗、面癱、臉麻、嗆咳、口齒不清與舌頭偏。"
                "此時請立即聯絡神經科二線，聯絡前先備妥發作或最後正常時間、病史、V/S、F/S 以及是否服用抗凝血劑；"
                "並同步開立緊急檢驗，包含 Hemogram、PT/APTT、生化、troponin 與血糖；"
                "緊急影像檢查則安排 Brain NCCT 加上 CTA 與 CTP。"
            ),
            "data": {
                "tip": "初期可先參考急診神經科會診單開立醫囑（全院組套 → 神經科）",
                "timeItems": [
                    "發作 or 距離最後正常 4.5 小時內 → 血栓溶解劑 (rt-PA)",
                    "發作 or 距離最後正常 24 小時內且大血管阻塞 → 動脈取栓 (EVT)",
                ],
                "lvoSigns": [
                    ("像大片腦半球中風：", "意識改變、雙眼偏一邊、單側偏癱、失語症"),
                    ("像腦幹中風：", "意識改變、雙眼偏一邊/脫窗、面癱、臉麻、嗆咳、口齒不清、舌頭偏"),
                ],
                "actionItems": [
                    "準備資訊：發作或最後正常時間、病史、V/S、F/S、是否服抗凝血劑",
                    "緊急檢驗：Hemogram、PT/APTT、biochemistry、troponin、glucose",
                    "緊急檢查：Brain NCCT + CTA + CTP",
                ],
            },
        })

        # 7. 腦中風急症 (2/2)
        slides.append({
            "id": "ori-stroke-2",
            "kind": "ori_stroke_2",
            "tag": "06 · 急症必備 (2/2)",
            "title": "中風惡化處理 & 危險因子",
            "narration": (
                "急症必備第二頁：中風惡化處理與危險因子調控目標。"
                "如果病人出現中風症狀惡化，可能原因包含原中風惡化、轉出血、新中風，"
                "或是 Stroke mimics，例如感染、休克、脫水、低血糖、電解質異常與中風後癲癇。"
                "緊急檢驗請開立 Hemogram、生化、troponin、血糖與 infection profile；"
                "緊急檢查為 Brain NCCT，視情況加上 CTA 與 CTP。"
                "在危險因子與調控目標方面：血壓一般急性期維持小於 220/120，施打 rt-PA 須小於 180/105，接受 EVT 須小於 160/90；"
                "慢性期血壓目標小於 130/80，緊急降壓首選藥物為 Labetalol；"
                "血糖控制小於 180，血脂小於 70；"
                "若合併心房顫動，則評估使用抗凝血劑與心律控制。"
            ),
            "data": {
                "worsening": [
                    "可能原因：原中風惡化、轉出血、新中風、Stroke mimics（感染、休克、脫水、低血糖、電解質、中風後癲癇）",
                    "緊急檢驗：Hemogram、biochemistry、troponin、glucose、infection profile",
                    "緊急檢查：Brain NCCT (+ CTA + CTP)",
                ],
                "targets": [
                    ("血壓：", "< 220/120 ｜ rt-PA < 180/105 ｜ EVT < 160/90"),
                    ("慢性期血壓：", "< 130/80 ｜ 緊急降壓首選：Labetalol"),
                    ("血糖與血脂：", "血糖 < 180 ｜ 血脂 < 70"),
                    ("心房顫動：", "Anticoagulant + rate control"),
                ],
            },
        })

    # --- B. 教學活動表頁面 ---
    if schedule:
        yr = schedule["year"]
        mo = schedule["month"]
        weekly_ref = schedule.get("weeklyRef", [])
        special_events = schedule.get("specialEvents", [])
        clinic_sessions = schedule.get("clinicSessions", [])

        mon1310_dates = [
            e["date"]
            for e in special_events
            if e.get("kind") == "mon1310" or (e.get("dow") == "W1" and "13:10" in e.get("text", ""))
        ]
        neuro_dates = [
            e["date"]
            for e in special_events
            if e.get("kind") == "neuro" or "神放跨科討論會" in e.get("text", "")
        ]

        # 逐日完整唸出 W1..W5 每週固定教學行程
        grouped_weekly: dict[str, list[dict[str, str]]] = {k: [] for k in ["W1", "W2", "W3", "W4", "W5"]}
        for it in weekly_ref:
            if it.get("week") in grouped_weekly:
                grouped_weekly[it["week"]].append(it)

        mon_note = (
            f"特別留意，{'、'.join(_spoken_date(d) for d in mon1310_dates)} 這幾天的跨團隊會議改為 13:10 召開。"
            if mon1310_dates
            else ""
        )
        day_parts = [
            f"週一有住診教學與個案討論，時間由主治醫師另排，以及中午 12:10 在友誼大樓會議室的跨團隊會議。{mon_note}"
        ]
        for wk in ["W2", "W3", "W4", "W5"]:
            items = grouped_weekly[wk]
            if not items and wk != "W3":
                continue
            if wk == "W3":
                base_items = [it for it in items if "神放跨科討論會" not in it.get("act", "")]
                neuro_item = next((it for it in items if "神放跨科討論會" in it.get("act", "")), None)
                item_strs = []
                for it in base_items:
                    doc_part = f"，由{_spoken_doc(it['doc'])}指導" if it.get("doc") else ""
                    item_strs.append(f"{it['time']} 的{it['act']}，地點在{it['loc']}{doc_part}")
                if neuro_dates:
                    loc_part = f"，地點在{neuro_item['loc']}" if neuro_item and neuro_item.get("loc") else ""
                    item_strs.append(
                        f"15:30 的神放跨科討論會僅在特定日期召開，本月為 {'、'.join(_spoken_date(d) for d in neuro_dates)}{loc_part}"
                    )
                else:
                    item_strs.append("神放跨科討論會僅特定日期召開，本月無安排")
                if item_strs:
                    day_parts.append(f"{_dow_zh(wk)}安排了" + "；".join(item_strs) + "。")
                continue

            item_strs = []
            for it in items:
                doc_part = f"，由{_spoken_doc(it['doc'])}指導" if it.get("doc") else ""
                if wk == "W5" and "全院晨會" in it.get("act", ""):
                    item_strs.append(f"{it['time']} 的全院晨會，地點在{it['loc']}，請注意醫院公布日期")
                else:
                    item_strs.append(f"{it['time']} 的{it['act']}，地點在{it['loc']}{doc_part}")
            day_parts.append(f"{_dow_zh(wk)}安排了" + "；".join(item_strs) + "。")

        try:
            is_116 = int(yr) >= 116
        except (TypeError, ValueError):
            is_116 = False

        morning_nar = (
            "另外提醒，自 116 年 1 月起，週四早上 07:30 的住院醫師晨會已經取消；"
            "週五早上 07:30 的全院晨會改為每月第 1、3 週，請注意醫院公布日期。"
            if is_116
            else "另外補充，週四與週五早上 07:30 另有住院醫師晨會與全院晨會，週五全院晨會請注意醫院公布日期。"
        )
        slides.append({
            "id": "sch-weekly",
            "kind": "sch_weekly",
            "tag": f"{yr}年{mo}月 教學活動",
            "title": "每週固定教學行程一覽",
            "narration": (
                f"接著來看 {yr} 年 {mo} 月每週固定的教學行程。"
                + "".join(day_parts)
                + morning_nar
            ),
            "data": {
                "year": yr,
                "month": mo,
                "is116": is_116,
                "weeklyRef": weekly_ref,
                "mon1310Dates": mon1310_dates,
                "neuroDates": neuro_dates,
            },
        })

        # 特別活動分頁（每頁最多 6 筆，全部唸出）
        if special_events:
            has_holiday = any(e.get("kind") == "holiday" for e in special_events)
            base_title = "特別活動 & 休假提醒" if has_holiday else "特別活動提醒"
            spoken_title = "特別活動和休假提醒" if has_holiday else "特別活動提醒"
            per_page = 6
            total_parts = math.ceil(len(special_events) / per_page)
            for idx in range(0, len(special_events), per_page):
                chunk = special_events[idx : idx + per_page]
                part_idx = idx // per_page + 1
                suffix = f" ({part_idx}/{total_parts})" if total_parts > 1 else ""
                ev_phrases = []
                for ev in chunk:
                    dow_s = _dow_zh(ev.get("dow", ""))
                    prefix = f"{_spoken_date(ev['date'])} {dow_s}".strip()
                    ev_text = _spoken_event_text(ev["text"])
                    ev_phrases.append(f"{prefix} 為 {ev_text}")
                nar = (
                    f"{'這頁是本月的' + spoken_title if part_idx == 1 else '接著看下一頁的特別活動與提醒'}。"
                    + "；".join(ev_phrases)
                    + "。請大家提前把這些日期記下來。"
                )
                slides.append({
                    "id": f"sch-special-{part_idx}",
                    "kind": "sch_special",
                    "tag": f"{yr}年{mo}月 重點異動",
                    "title": f"{base_title}{suffix}",
                    "narration": nar,
                    "data": {"events": chunk},
                })

        # 門診教學時段（每頁最多 5 筆，全部場次與地點都唸出）
        if clinic_sessions:
            per_page = 5
            total_parts = math.ceil(len(clinic_sessions) / per_page)
            for idx in range(0, len(clinic_sessions), per_page):
                chunk = clinic_sessions[idx : idx + per_page]
                part_idx = idx // per_page + 1
                suffix = f" ({part_idx}/{total_parts})" if total_parts > 1 else ""
                session_phrases = []
                for s in chunk:
                    trainee = s["trainee"] or "排定學員"
                    dow_zh = _dow_zh(s.get("dow", ""))
                    session_phrases.append(
                        f"{_spoken_date(s['date'])} {dow_zh} {s['time']}，學員 {trainee} 醫師，由{_spoken_doc(s['doc'])}指導，地點在{s['loc']}"
                    )
                intro = (
                    f"接下來是 {mo} 月份的門診教學時段安排，上午診 08:30 開始、下午診 14:00 開始："
                    if part_idx == 1
                    else "繼續看下一頁的門診教學時段："
                )
                nar = intro + "；".join(session_phrases) + "。請各位學員留意報到時間與診間地點。"
                slides.append({
                    "id": f"sch-clinic-{part_idx}",
                    "kind": "sch_clinic",
                    "tag": f"{yr}年{mo}月 門診教學",
                    "title": f"門診教學時段表{suffix}",
                    "narration": nar,
                    "data": {"sessions": chunk},
                })

    # --- C. 院外訓練 Orientation ---
    if outreach:
        o_mo = outreach.get("month", "")
        o_prefix = f"{o_mo}月 " if o_mo else ""
        doc_days = outreach.get("doctorDays") or []
        out_rules = [
            "院外與院內訓練同步進行，且每人行程不同；沒有被安排到院外訓練行程時，請留在院內進行臨床照顧工作",
            "若該時段有院外訓練：請完整參與院外訓練活動，勿遲到早退",
            "請務必閱覽「院外訓練 Orientation」Word 檔，上面有詳細行程表以及參加的時間",
        ]
        if doc_days:
            roster_phrases = []
            for item in doc_days:
                days_list = item.get("days") or []
                if days_list:
                    d_str = "、".join(_spoken_date(d) for d in days_list)
                    roster_phrases.append(f"{item['name']}醫師為 {d_str}")
                else:
                    roster_phrases.append(f"{item['name']}醫師無院外行程，全週留在院內")
            roster_nar = "本週各醫師院外訓練日期如下：" + "；".join(roster_phrases) + "。"
        else:
            roster_nar = "各醫師院外訓練日期請參閱群組公告或 Word 行程表。"

        slides.append({
            "id": "out-roster",
            "kind": "out_roster",
            "tag": f"{o_prefix}院外訓練 Orientation",
            "title": "各醫師外訓日期 & 出勤規範",
            "narration": (
                f"接著來看 {o_prefix}院外訓練排班名單與出勤規範。"
                + roster_nar
                + "出勤規範請務必遵守：第一，院外訓練是和院內訓練同步進行，且每個人的院外訓練行程不同，"
                "當沒有被安排到院外訓練行程時，就需要留在院內進行臨床照顧工作；"
                "第二，若該時段有安排院外訓練，請完整參與院外訓練活動，切勿遲到早退；"
                "第三，請務必閱覽「院外訓練 Orientation」Word 檔，上面有詳細行程表以及參加的時間。"
            ),
            "data": {"doctorDays": doc_days, "rules": out_rules},
        })

        wed_date = (outreach.get("wedDate") or "").strip()
        presenter = (outreach.get("presenter") or "").strip()
        wed_spoken = f"{_spoken_date(wed_date)} 週三下午" if wed_date else "週三下午"
        presenter_spoken = f"由{presenter}醫師負責" if presenter else "由週三院外訓練名單安排的學員負責"
        slides.append({
            "id": "out-cover",
            "kind": "out_cover",
            "tag": f"{o_prefix}院外訓練 Orientation",
            "title": "院外訓練重點 & 簡報任務",
            "narration": (
                f"接著說明 {o_prefix}院外訓練的重點與簡報任務。本次參訪機構為臺北市私立貴族老人長期照顧中心養護型與錸工場。"
                f"{wed_spoken}的錸工場衛教簡報{presenter_spoken}，預定主題為「{outreach['topic']}」，"
                "請準備約三十分鐘給參與錸工場長者的衛教簡報。"
                "參考資料路徑在 OneDrive 的 PGY 老年醫學參考資料裡的衛教參考資料，"
                "現場流程依序為衛教簡報、長者提問與錸工場參訪。"
                f"另外，線上成果報告會議時間訂在 {outreach['reportDate']}，"
                "每人請準備約十分鐘的院外訓練心得簡報與其他成員分享；"
                "因為採視訊會議形式，請自備可視訊設備，屆時會提供會議連結。"
            ),
            "data": outreach,
        })
        slides.append({
            "id": "out-topics",
            "kind": "out_topics",
            "tag": f"{o_prefix}院外訓練 Orientation",
            "title": "注意事項 & 10 大學習重點",
            "narration": (
                "院外訓練注意事項與繳交作業：請務必攜帶白袍至機構，有任何問題立即通知臨床老師或在 Line 群組詢問；"
                "應繳交作業為學習心得報告簡報，包含學習歷程與心得回饋。"
                "接著帶大家看十大學習重點與主題："
                "第一，養護機構設置標準與軟硬體；"
                "第二，跨團隊會議的參與；"
                "第三，住民生活評估，包含 CGA；"
                "第四，住民失能失智預防；"
                "第五，住民用藥評估；"
                "第六，住民急性醫療預防與處置；"
                "第七，養護機構住民照護品質指標；"
                "第八，養護機構的感染控制；"
                "第九，認識長照專業團隊角色；"
                "第十，跨專業團隊合作與運作。"
            ),
            "data": {},
        })
        slides.append({
            "id": "out-locations",
            "kind": "out_locations",
            "tag": f"{o_prefix}截圖保存",
            "title": "院外機構地點 & 交通指引",
            "narration": (
                "這頁提供兩個院外機構的聯絡窗口與交通指引，建議截圖保存。"
                "第一家是貴族老人長期照顧中心養護型，連繫窗口為張妤安督導，電話 02-28965555 或 02-28954492；"
                "地址在台北市北投區大業路 452 巷 2 號。"
                "搭捷運請乘淡水紅線到北投站，步行約兩分鐘；"
                "搭公車可搭 218、302、308、631、632 或指南客運 2 路、5 路至大業路口二，或搭 266 至大業路三下車。"
                "另外提醒一下，機構內有一隻白色狗狗叫 HARU，叫聲比較大聲，請大家留意。"
                "第二家是週三下午參訪的錸工場，地址在新北市永和區永和路二段 116 號 3 樓；"
                "請搭捷運到頂溪站 1 號出口，左轉直走過馬路後再左轉，入口就在光南旁邊。"
                "祝大家在老年醫學科學習愉快、收穫滿滿！"
            ),
            "data": {},
        })

    # 補上結束語到最後一張投影片
    if slides and not outreach:
        slides[-1]["narration"] += " 以上就是本月的 Orientation 重點，祝大家在老年醫學科學習愉快、收穫滿滿！"

    return {
        "meta": {
            "orientation": bool(orientation),
            "schedule": bool(schedule),
            "outreach": bool(outreach),
            "slideCount": len(slides),
        },
        "slides": slides,
    }


# ---------------------------------------------------------------------------
# 3. Pillow 9:16 投影片繪圖引擎（1080 x 1920，無 Emoji 亂碼）
# ---------------------------------------------------------------------------
@functools.lru_cache(maxsize=64)
def _font(size: int, bold: bool = True) -> ImageFont.FreeTypeFont:
    path, index = _resolve_font_spec(bold)
    return ImageFont.truetype(path, size=size, index=index)


def _hex_rgb(hx: str) -> tuple[int, int, int]:
    hx = hx.lstrip("#")
    return (int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16))


def _blend_rgb(c1: tuple[int, int, int], c2: tuple[int, int, int], t: float) -> tuple[int, int, int]:
    return (
        int(c1[0] + (c2[0] - c1[0]) * t),
        int(c1[1] + (c2[1] - c1[1]) * t),
        int(c1[2] + (c2[2] - c1[2]) * t),
    )


def _wrap_text(draw: ImageDraw.ImageDraw, text: str, font: ImageFont.FreeTypeFont, max_width: int) -> list[str]:
    lines: list[str] = []
    for para in text.split("\n"):
        cur = ""
        for ch in para:
            test = cur + ch
            if draw.textlength(test, font=font) > max_width and cur:
                lines.append(cur)
                cur = ch
            else:
                cur = test
        if cur or not para:
            lines.append(cur)
    return lines


def _draw_wrapped(
    draw: ImageDraw.ImageDraw,
    text: str,
    x: int,
    y: int,
    max_width: int,
    line_height: int,
    fill: str,
    font: ImageFont.FreeTypeFont,
    max_lines: int | None = None,
) -> int:
    lines = _wrap_text(draw, text, font, max_width)
    if max_lines is not None and len(lines) > max_lines:
        lines = lines[:max_lines]
        if len(lines[-1]) > 1:
            lines[-1] = lines[-1][:-1] + "…"
    for idx, line in enumerate(lines):
        draw.text((x, y + idx * line_height), line, font=font, fill=fill)
    return len(lines) * line_height


def _draw_round_rect(
    draw: ImageDraw.ImageDraw,
    xy: tuple[int, int, int, int],
    radius: int,
    fill: str | None = None,
    outline: str | None = None,
    width: int = 3,
) -> None:
    draw.rounded_rectangle(xy, radius=radius, fill=fill, outline=outline, width=width if outline else 0)


def _draw_badge(
    draw: ImageDraw.ImageDraw,
    text: str,
    x: int,
    y: int,
    bg: str,
    fg: str,
    font_size: int = 28,
    pad_x: int = 24,
    pad_y: int = 10,
) -> tuple[int, int]:
    f = _font(font_size, bold=True)
    tw = int(math.ceil(draw.textlength(text, font=f)))
    bw = tw + pad_x * 2
    bh = font_size + pad_y * 2 + 4
    _draw_round_rect(draw, (x, y, x + bw, y + bh), radius=bh // 2, fill=bg)
    draw.text((x + pad_x, y + bh // 2), text, font=f, fill=fg, anchor="lm")
    return bw, bh


def _create_base_canvas(theme: dict[str, Any]) -> tuple[Image.Image, ImageDraw.ImageDraw]:
    img = Image.new("RGB", (W, H), theme["bg"])
    draw = ImageDraw.Draw(img, "RGBA")
    return img, draw


def _draw_chrome(
    draw: ImageDraw.ImageDraw,
    theme: dict[str, Any],
    tag_text: str,
    slide_title: str,
    page_num: int,
    total_pages: int,
) -> None:
    # 柔和幾何裝飾圓
    p_rgb = _hex_rgb(theme["primary"])
    s_rgb = _hex_rgb(theme["secondary"])
    draw.ellipse((W - 260, -120, W + 140, 280), fill=(*p_rgb, 20))
    draw.ellipse((-120, H - 300, 260, H + 80), fill=(*s_rgb, 18))

    # 頂部色條
    draw.rectangle((0, 0, W, 18), fill=theme["primary"])

    # Tag Badge & Page Counter
    _draw_badge(draw, tag_text, 64, 62, theme["bgAlt"], theme["primary"], font_size=28, pad_x=24, pad_y=10)
    p_str = f"{page_num} / {total_pages}"
    pf = _font(30, bold=True)
    pw = draw.textlength(p_str, font=pf)
    draw.text((W - 64 - pw, 88), p_str, font=pf, fill=theme["muted"], anchor="lm")

    # 主標題（自適應縮放以免超寬）
    title_size = 56
    tf = _font(title_size, bold=True)
    while draw.textlength(slide_title, font=tf) > W - 128 and title_size > 40:
        title_size -= 2
        tf = _font(title_size, bold=True)
    draw.text((64, 146), slide_title, font=tf, fill=theme["dark"])

    # 標題底線
    _draw_round_rect(draw, (64, 224, 196, 234), radius=5, fill=theme["accent"])

    # 字幕安全區淡提示線（極淡，維持底部乾淨）
    draw.line((64, 1555, W - 64, 1555), fill=(*p_rgb, 35), width=2)

    # 頁尾（位於字幕區最下方，不與字幕衝突）
    ff = _font(24, bold=True)
    draw.text((64, FOOTER_Y), "新光醫院 老年醫學科 · PGY Orientation", font=ff, fill=theme["muted"], anchor="lb")


def _draw_cover_slide(slide: dict[str, Any], theme: dict[str, Any], page_num: int, total_pages: int) -> Image.Image:
    img = Image.new("RGB", (W, H))
    c1 = _hex_rgb(theme["coverGrad"][0])
    c2 = _hex_rgb(theme["coverGrad"][1])
    px = img.load()
    for y in range(H):
        t = y / (H - 1)
        row_col = _blend_rgb(c1, c2, t)
        for x in range(W):
            px[x, y] = row_col

    draw = ImageDraw.Draw(img, "RGBA")
    draw.ellipse((W - 360, -100, W + 180, 440), fill=(255, 255, 255, 36))
    draw.ellipse((-160, H - 520, 320, H - 40), fill=(255, 255, 255, 30))

    _draw_badge(draw, slide["tag"], 72, 110, (255, 255, 255, 58), "#FFFFFF", font_size=34, pad_x=30, pad_y=14)

    draw.text((72, 240), "PGY 老年醫學科", font=_font(84, True), fill="#FFFFFF")
    draw.text((72, 355), "Orientation 影音導覽", font=_font(82, True), fill="#FFFBEB")

    # 白色主卡（嚴格控制在 y <= 1460）
    card_y, card_h = 520, 820
    _draw_round_rect(draw, (72, card_y, W - 72, card_y + card_h), radius=36, fill="#FFFFFF")

    draw.text((116, card_y + 52), "歡迎加入老年醫學科！", font=_font(44, True), fill=theme["primary"])
    _draw_round_rect(draw, (116, card_y + 118, 256, card_y + 126), radius=4, fill=theme["accent"])

    bullets = slide["data"]["bullets"]
    by = card_y + 170
    step = 195
    for idx, b in enumerate(bullets):
        box_fill = theme["bgAlt"] if idx % 2 == 0 else theme["bg"]
        _draw_round_rect(draw, (116, by, W - 116, by + step - 28), radius=24, fill=box_fill)
        # 編號圓標
        cx, cy = 170, by + (step - 28) // 2
        draw.ellipse((cx - 26, cy - 26, cx + 26, cy + 26), fill=theme["primary"] if idx % 2 == 0 else theme["secondary"])
        draw.text((cx, cy), str(idx + 1), font=_font(28, True), fill="#FFFFFF", anchor="mm")
        _draw_wrapped(draw, b, 220, by + 32, W - 360, 48, theme["dark"], _font(36, True), max_lines=2)
        by += step

    p_str = f"{page_num} / {total_pages}"
    pf = _font(32, True)
    pw = draw.textlength(p_str, font=pf)
    draw.text((W - 72 - pw, FOOTER_Y), p_str, font=pf, fill="#FFFFFF", anchor="lb")
    draw.text((72, FOOTER_Y), "新光醫院 老年醫學科 · 導覽影片", font=_font(28, True), fill="#FFFFFF", anchor="lb")
    return img


def _draw_arch_slide(slide: dict[str, Any], theme: dict[str, Any], page_num: int, total_pages: int) -> Image.Image:
    img, draw = _create_base_canvas(theme)
    _draw_chrome(draw, theme, slide["tag"], slide["title"], page_num, total_pages)
    d = slide["data"]

    y = 256
    # Card 1: 院內訓練
    c1_h = 330
    _draw_round_rect(draw, (64, y, W - 64, y + c1_h), radius=26, fill=theme["cardBg"], outline=theme["cardBorder"], width=3)
    _draw_badge(draw, "院內訓練", 96, y + 24, theme["primary"], "#FFFFFF", 28, 22, 9)
    ly = y + 98
    for idx, line in enumerate(d["inpatient"]):
        col = theme["primary"] if idx == 2 else theme["dark"]
        fsize = 30 if idx == 2 else 33
        h_used = _draw_wrapped(draw, f"• {line}", 96, ly, W - 192, 42, col, _font(fsize, True), max_lines=2)
        ly += h_used + 22
    y += c1_h + 24

    # Card 2: 院外訓練
    c2_h = 468 if d["hasOutreach"] else 230
    _draw_round_rect(draw, (64, y, W - 64, y + c2_h), radius=26, fill=theme["cardBg"], outline=theme["cardBorder"], width=3)
    _draw_badge(draw, "院外訓練", 96, y + 24, theme["secondary"], "#FFFFFF", 28, 22, 9)
    ly = y + 96
    for idx, line in enumerate(d["outreach"]):
        if not d["hasOutreach"]:
            col = theme["muted"]
            fsize = 33
        elif idx == 2:
            col = theme["secondary"]
            fsize = 28
        elif idx == 3:
            col = theme["primary"]
            fsize = 28
        else:
            col = theme["dark"]
            fsize = 31
        h_used = _draw_wrapped(draw, f"• {line}", 96, ly, W - 192, 40, col, _font(fsize, True), max_lines=3)
        ly += h_used + 18
    y += c2_h + 24

    # Card 3: 作息與值班
    c3_h = CONTENT_MAX_Y - y
    _draw_round_rect(draw, (64, y, W - 64, y + c3_h), radius=26, fill=theme["bgAlt"], outline=theme["accent"], width=3)
    _draw_badge(draw, "作息與值班規範", 96, y + 24, theme["accent"], "#FFFFFF", 28, 22, 9)
    ly = y + 98
    for idx, line in enumerate(d["duty"]):
        col = theme["dark"] if idx < 2 else theme["danger"]
        f = _font(32 if idx < 2 else 29, True)
        h_used = _draw_wrapped(draw, f"• {line}", 96, ly, W - 192, 42, col, f, max_lines=2)
        ly += h_used + 22
    return img


def _draw_tasks_slide(slide: dict[str, Any], theme: dict[str, Any], page_num: int, total_pages: int) -> Image.Image:
    img, draw = _create_base_canvas(theme)
    _draw_chrome(draw, theme, slide["tag"], slide["title"], page_num, total_pages)
    d = slide["data"]

    # 頂部繳交條
    y = 260
    banner_h = 152
    _draw_round_rect(draw, (64, y, W - 64, y + banner_h), radius=24, fill=theme["bgAlt"], outline=theme["accent"], width=3)
    draw.text((92, y + 26), d["paperSubmit"], font=_font(31, True), fill=theme["dark"])
    draw.text((92, y + 84), d["digitalSubmit"], font=_font(28, True), fill=theme["muted"])
    y += banner_h + 28

    tasks = d["tasks"]
    avail_h = CONTENT_MAX_Y - y
    gap = 20
    row_h = min(168, (avail_h - gap * (len(tasks) - 1)) // max(1, len(tasks)))
    for item in tasks:
        _draw_round_rect(draw, (64, y, W - 64, y + row_h), radius=22, fill=theme["cardBg"], outline=theme["cardBorder"], width=2)
        tag_color = theme.get(item["color"], theme["primary"])
        bw, bh = _draw_badge(draw, item["tag"], 88, y + (row_h - 52) // 2, tag_color, "#FFFFFF", 26, 22, 10)
        tx = 88 + bw + 24
        lines = _wrap_text(draw, item["text"], _font(32, True), (W - 64) - tx - 24)
        lh = 42
        top_y = y + (row_h - len(lines[:2]) * lh) // 2
        for li, l in enumerate(lines[:2]):
            draw.text((tx, top_y + li * lh), l, font=_font(32, True), fill=theme["dark"])
        y += row_h + gap
    return img


def _draw_sop_slide(slide: dict[str, Any], theme: dict[str, Any], page_num: int, total_pages: int) -> Image.Image:
    img, draw = _create_base_canvas(theme)
    _draw_chrome(draw, theme, slide["tag"], slide["title"], page_num, total_pages)
    cards = slide["data"]["cards"]

    y = 260
    gap = 22
    heights = [258 if len(c["lines"]) < 3 else 340 for c in cards]
    total_h = sum(heights) + gap * (len(cards) - 1)
    scale = min(1.0, (CONTENT_MAX_Y - y) / total_h)

    for c, raw_h in zip(cards, heights):
        ch = int(raw_h * scale)
        col = theme.get(c["color"], theme["primary"])
        _draw_round_rect(draw, (64, y, W - 64, y + ch), radius=24, fill=theme["cardBg"], outline=theme["cardBorder"], width=3)
        _draw_round_rect(draw, (64, y, 80, y + ch), radius=8, fill=col)
        _draw_badge(draw, c["badge"], 104, y + 22, col, "#FFFFFF", 28, 22, 9)

        ly = y + 88
        step = 48 if len(c["lines"]) < 3 else 46
        fsize = 28 if len(c["lines"]) >= 3 else 30
        for idx, line in enumerate(c["lines"]):
            lcol = theme["dark"] if idx == 0 or len(c["lines"]) >= 3 else theme["muted"]
            h_used = _draw_wrapped(draw, line, 104, ly, W - 196, int(step * 0.85), lcol, _font(fsize, True), max_lines=2)
            ly += max(step, h_used + 8)
        y += ch + gap
    return img


def _draw_contacts_slide(slide: dict[str, Any], theme: dict[str, Any], page_num: int, total_pages: int) -> Image.Image:
    img, draw = _create_base_canvas(theme)
    _draw_chrome(draw, theme, slide["tag"], slide["title"], page_num, total_pages)
    contacts = slide["data"]["contacts"]

    docs = [c for c in contacts if "老師" in c["role"] or "醫師" in c["role"]]
    staff = [c for c in contacts if c not in docs]

    y = 264
    draw.text((64, y), "老年醫學科 臨床老師", font=_font(34, True), fill=theme["primary"])
    y += 56

    box_w = (W - 128 - 24) // 2
    box_h = 166
    for idx, d in enumerate(docs[:4]):
        col = idx % 2
        row = idx // 2
        bx = 64 + col * (box_w + 24)
        by = y + row * (box_h + 20)
        _draw_round_rect(draw, (bx, by, bx + box_w, by + box_h), radius=22, fill=theme["cardBg"], outline=theme["cardBorder"], width=3)
        draw.text((bx + 28, by + 28), d["name"], font=_font(36, True), fill=theme["dark"])
        draw.text((bx + 28, by + 90), f"分機 {d['ext']}", font=_font(38, True), fill=theme["primary"])

    y += 2 * (box_h + 20) + 32
    draw.text((64, y), "專科護理師 ／ 個管師 ／ 科助理", font=_font(34, True), fill=theme["secondary"])
    y += 56

    row_h = min(132, (CONTENT_MAX_Y - y - 16 * 3) // max(1, min(4, len(staff))))
    for s in staff[:4]:
        _draw_round_rect(draw, (64, y, W - 64, y + row_h), radius=20, fill=theme["cardBg"], outline=theme["cardBorder"], width=2)
        _draw_badge(draw, s["role"], 86, y + (row_h - 48) // 2, theme["bgAlt"], theme["secondary"], 24, 16, 8)
        draw.text((284, y + row_h // 2), s["name"], font=_font(34, True), fill=theme["dark"], anchor="lm")
        ext_txt = f"分機 {s['ext']}" if s["ext"] != "—" else "院內聯絡"
        draw.text((464, y + row_h // 2), ext_txt, font=_font(30, True), fill=theme["primary"], anchor="lm")
        _draw_wrapped(draw, s["note"], 668, y + row_h // 2 - 18, W - 750, 34, theme["muted"], _font(23, True), max_lines=2)
        y += row_h + 16
    return img


def _draw_stroke1_slide(slide: dict[str, Any], theme: dict[str, Any], page_num: int, total_pages: int) -> Image.Image:
    img, draw = _create_base_canvas(theme)
    _draw_chrome(draw, theme, slide["tag"], slide["title"], page_num, total_pages)
    d = slide["data"]

    y = 258
    # 提示條
    _draw_round_rect(draw, (64, y, W - 64, y + 72), radius=16, fill=theme["dangerBg"], outline=theme["dangerBorder"], width=2)
    draw.text((88, y + 36), d["tip"], font=_font(26, True), fill=theme["danger"], anchor="lm")
    y += 94

    # 1. Time is money
    c1_h = 250
    _draw_round_rect(draw, (64, y, W - 64, y + c1_h), radius=22, fill=theme["dangerBg"], outline=theme["dangerBorder"], width=3)
    draw.text((92, y + 22), "Time is money! 黃金治療時間", font=_font(36, True), fill=theme["danger"])
    ly = y + 84
    for item in d["timeItems"]:
        h_used = _draw_wrapped(draw, f"• {item}", 92, ly, W - 184, 42, theme["dark"], _font(29, True), max_lines=2)
        ly += h_used + 14
    y += c1_h + 24

    # 2. 強烈懷疑大血管阻塞
    c2_h = 370
    _draw_round_rect(draw, (64, y, W - 64, y + c2_h), radius=22, fill=theme["cardBg"], outline=theme["cardBorder"], width=3)
    _draw_badge(draw, "強烈懷疑大血管阻塞（符合任一症狀）", 92, y + 22, theme["danger"], "#FFFFFF", 26, 20, 9)
    sy = y + 96
    for head, desc in d["lvoSigns"]:
        draw.text((92, sy), head, font=_font(29, True), fill=theme["danger"])
        h_used = _draw_wrapped(draw, desc, 112, sy + 42, W - 204, 40, theme["dark"], _font(28, True), max_lines=2)
        sy += 42 + h_used + 22
    y += c2_h + 24

    # 3. 立即聯絡神經科二線
    c3_h = CONTENT_MAX_Y - y
    _draw_round_rect(draw, (64, y, W - 64, y + c3_h), radius=22, fill=theme["bgAlt"], outline=theme["primary"], width=3)
    _draw_badge(draw, "立即聯絡神經科二線 & 緊急檢驗檢查", 92, y + 22, theme["primary"], "#FFFFFF", 26, 20, 9)
    ly = y + 96
    for idx, item in enumerate(d["actionItems"]):
        col = theme["danger"] if idx == 2 else theme["dark"]
        h_used = _draw_wrapped(draw, f"• {item}", 92, ly, W - 184, 40, col, _font(28, True), max_lines=2)
        ly += h_used + 18
    return img


def _draw_stroke2_slide(slide: dict[str, Any], theme: dict[str, Any], page_num: int, total_pages: int) -> Image.Image:
    img, draw = _create_base_canvas(theme)
    _draw_chrome(draw, theme, slide["tag"], slide["title"], page_num, total_pages)
    d = slide["data"]

    y = 264
    c1_h = 520
    _draw_round_rect(draw, (64, y, W - 64, y + c1_h), radius=24, fill=theme["cardBg"], outline=theme["cardBorder"], width=3)
    _draw_badge(draw, "如何處理中風症狀惡化", 92, y + 26, theme["danger"], "#FFFFFF", 30, 22, 10)
    ay = y + 108
    for idx, item in enumerate(d["worsening"]):
        col = theme["danger"] if idx == 2 else theme["dark"]
        f = _font(32 if idx == 2 else 30, True)
        h_used = _draw_wrapped(draw, f"• {item}", 92, ay, W - 184, 46, col, f, max_lines=4)
        ay += h_used + 26
    y += c1_h + 32

    c2_h = CONTENT_MAX_Y - y
    _draw_round_rect(draw, (64, y, W - 64, y + c2_h), radius=24, fill=theme["bgAlt"], outline=theme["primary"], width=3)
    _draw_badge(draw, "危險因子與調控目標", 92, y + 26, theme["primary"], "#FFFFFF", 30, 22, 10)
    by = y + 114
    for idx, (label, val) in enumerate(d["targets"]):
        col = theme["danger"] if idx == 1 else theme["dark"]
        h_used = _draw_wrapped(draw, f"• {label}{val}", 92, by, W - 184, 48, col, _font(33, True), max_lines=2)
        by += h_used + 32
    return img


def _draw_sch_weekly_slide(slide: dict[str, Any], theme: dict[str, Any], page_num: int, total_pages: int) -> Image.Image:
    img, draw = _create_base_canvas(theme)
    _draw_chrome(draw, theme, slide["tag"], slide["title"], page_num, total_pages)
    d = slide["data"]

    week_order = ["W1", "W2", "W3", "W4", "W5"]
    grouped: dict[str, list[dict[str, str]]] = {k: [] for k in week_order}
    for item in d["weeklyRef"]:
        if item["week"] in grouped:
            grouped[item["week"]].append(item)

    mon1310 = d.get("mon1310Dates") or []
    neuro_dates = d.get("neuroDates") or []
    day_names = {"W1": "週一 W1", "W2": "週二 W2", "W3": "週三 W3", "W4": "週四 W4", "W5": "週五 W5"}
    day_colors = {
        "W1": theme["primary"],
        "W2": theme["secondary"],
        "W3": theme["purple"],
        "W4": theme["accent"],
        "W5": "#EC4899",
    }

    y = 260
    footer_note_h = 92
    avail_h = CONTENT_MAX_Y - y - footer_note_h
    gap = 18
    card_h = (avail_h - gap * 4) // 5

    for wk in week_order:
        items = grouped[wk]
        _draw_round_rect(draw, (64, y, W - 64, y + card_h), radius=24, fill=theme["cardBg"], outline=theme["cardBorder"], width=3)
        _draw_round_rect(draw, (64, y, 250, y + card_h), radius=24, fill=day_colors[wk])
        draw.text((157, y + card_h // 2), day_names[wk], font=_font(36, True), fill="#FFFFFF", anchor="mm")

        tx = 278
        max_tw = W - 64 - tx - 24
        if wk == "W1":
            draw.text((tx, y + 24), "住診教學、個案討論（VS 另排時間）", font=_font(30, True), fill=theme["dark"])
            draw.text((tx, y + 74), "12:10 跨團隊會議｜友誼大樓會議室", font=_font(26, True), fill=theme["muted"])
            if mon1310:
                draw.text((tx, y + 124), f"異動：{'、'.join(mon1310)} 改為 13:10 召開", font=_font(28, True), fill=theme["primary"])
        elif wk == "W3":
            base_items = [it for it in items if "神放跨科討論會" not in it.get("act", "")]
            neuro_loc_item = next((it for it in items if "神放跨科討論會" in it.get("act", "")), None)
            if len(base_items) >= 2:
                _draw_wrapped(draw, f"{base_items[0]['time']} {base_items[0]['act']}（{base_items[0]['loc']}）", tx, y + 20, max_tw, 34, theme["dark"], _font(25, True), max_lines=1)
                _draw_wrapped(draw, f"{base_items[1]['time']} {base_items[1]['act']}（{base_items[1]['loc']}）", tx, y + 70, max_tw, 34, theme["dark"], _font(25, True), max_lines=1)
            elif len(base_items) == 1:
                it = base_items[0]
                _draw_wrapped(draw, f"{it['time']}  {it['act']}", tx, y + 20, max_tw, 36, theme["dark"], _font(29, True), max_lines=1)
                loc_str = f"地點：{it['loc']}" + (f" · {it['doc']}" if it.get("doc") else "")
                _draw_wrapped(draw, loc_str, tx, y + 70, max_tw, 34, theme["muted"], _font(25, True), max_lines=1)
            if neuro_dates:
                loc_hint = f"（{neuro_loc_item['loc']}）" if neuro_loc_item and neuro_loc_item.get("loc") else "（僅特定日期）"
                _draw_wrapped(draw, f"★ 15:30 神放跨科討論會：{'、'.join(neuro_dates)}{loc_hint}", tx, y + 122, max_tw, 34, theme["purple"], _font(24, True), max_lines=1)
            else:
                _draw_wrapped(draw, "※ 神放跨科討論會僅特定日期召開（本月無）", tx, y + 122, max_tw, 34, theme["muted"], _font(24, True), max_lines=1)
        elif len(items) == 1:
            it = items[0]
            _draw_wrapped(draw, f"{it['time']}  {it['act']}", tx, y + 36, max_tw, 42, theme["dark"], _font(34, True), max_lines=2)
            loc_str = f"地點：{it['loc']}" + (f" · {it['doc']}" if it.get("doc") else "")
            _draw_wrapped(draw, loc_str, tx, y + 118, max_tw, 36, theme["muted"], _font(28, True), max_lines=1)
        elif len(items) > 1:
            iy = y + 20
            step = 64 if len(items) == 2 else 50
            for it in items[:3]:
                is_fri_grand = wk == "W5" and "全院晨會" in it.get("act", "")
                label = (
                    f"{it['time']} 全院晨會（請注意醫院公布日期｜{it['loc']}）"
                    if is_fri_grand
                    else f"{it['time']} {it['act']}（{it['loc']}）"
                )
                fsize = 23 if is_fri_grand else (30 if len(items) == 2 else 25)
                _draw_wrapped(draw, label, tx, iy, max_tw, 34, theme["dark"], _font(fsize, True), max_lines=1)
                iy += step
        y += card_h + gap

    is_116 = bool(d.get("is116"))
    if not is_116:
        try:
            is_116 = int(d.get("year", 0)) >= 116
        except (TypeError, ValueError):
            is_116 = False
    morning_note = (
        "116/1 起：週四住院醫師晨會取消；週五全院晨會第 1、3 週（請注意醫院公布日期）"
        if is_116
        else "補充：週四、週五 07:30 另有住院醫師晨會／全院晨會（週五請注意醫院公布日期）"
    )
    _draw_wrapped(draw, morning_note, 64, y + 6, W - 128, 36, theme["primary"] if is_116 else theme["muted"], _font(25, True), max_lines=2)
    return img


def _draw_sch_special_slide(slide: dict[str, Any], theme: dict[str, Any], page_num: int, total_pages: int) -> Image.Image:
    img, draw = _create_base_canvas(theme)
    _draw_chrome(draw, theme, slide["tag"], slide["title"], page_num, total_pages)
    events = slide["data"]["events"]

    y = 264
    avail_h = CONTENT_MAX_Y - y
    gap = 20
    row_h = min(192, (avail_h - gap * (len(events) - 1)) // max(1, len(events)))
    day_colors = {
        "W1": theme["primary"],
        "W2": theme["secondary"],
        "W3": theme["purple"],
        "W4": theme["accent"],
        "W5": "#EC4899",
    }

    for ev in events:
        is_hol = ev.get("kind") == "holiday"
        is_out = ev.get("kind") == "outreach"
        badge_bg = "#15803D" if is_out else day_colors.get(ev.get("dow", ""), theme["primary"])
        card_bg = "#F8FAFC" if is_hol else ("#F0FDF4" if is_out else theme["cardBg"])
        badge_label = f"{ev['date']} ({ev['dow']})" if ev.get("dow") else ev["date"]

        _draw_round_rect(draw, (64, y, W - 64, y + row_h), radius=24, fill=card_bg, outline=theme["cardBorder"], width=3)
        bw, _ = _draw_badge(draw, badge_label, 88, y + (row_h - 56) // 2, badge_bg, "#FFFFFF", 26, 20, 12)
        tx = 88 + bw + 24
        max_tw = W - 64 - tx - 24
        f = _font(32, True)
        lines = _wrap_text(draw, ev["text"], f, max_tw)[:2]
        lh = 42
        top_y = y + (row_h - len(lines) * lh) // 2
        for li, l in enumerate(lines):
            draw.text((tx, top_y + li * lh), l, font=f, fill=theme["dark"])
        y += row_h + gap
    return img


def _draw_sch_clinic_slide(slide: dict[str, Any], theme: dict[str, Any], page_num: int, total_pages: int) -> Image.Image:
    img, draw = _create_base_canvas(theme)
    _draw_chrome(draw, theme, slide["tag"], slide["title"], page_num, total_pages)
    sessions = slide["data"]["sessions"]

    y = 256
    # 跟診時間提示條
    banner_h = 66
    _draw_round_rect(draw, (64, y, W - 64, y + banner_h), radius=16, fill=theme["bgAlt"], outline=theme["primary"], width=2)
    draw.text((92, y + banner_h // 2), "跟診時間：上午診 08:30 開始 ｜ 下午診 14:00 開始", font=_font(29, True), fill=theme["primary"], anchor="lm")
    y += banner_h + 22

    avail_h = CONTENT_MAX_Y - y
    gap = 20
    row_h = min(216, (avail_h - gap * (len(sessions) - 1)) // max(1, len(sessions)))

    for s in sessions:
        _draw_round_rect(draw, (64, y, W - 64, y + row_h), radius=24, fill=theme["cardBg"], outline=theme["cardBorder"], width=3)
        _draw_round_rect(draw, (64, y, 290, y + row_h), radius=24, fill=theme["secondary"])
        draw.text((177, y + row_h // 2 - 26), s["date"], font=_font(42, True), fill="#FFFFFF", anchor="mm")
        draw.text((177, y + row_h // 2 + 28), f"{s['dow']} · {s['time']}", font=_font(28, True), fill="#FFFFFF", anchor="mm")

        tx = 320
        draw.text((tx, y + 24), f"學員：{s['trainee'] or '未指定學員'}", font=_font(38, True), fill=theme["primary"])
        draw.text((tx, y + 86), f"地點：{s['loc']}", font=_font(29, True), fill=theme["dark"])
        draw.text((tx, y + 134), f"指導：由 {s['doc']} 指導", font=_font(27, True), fill=theme["muted"])
        y += row_h + gap
    return img


def _draw_out_roster_slide(slide: dict[str, Any], theme: dict[str, Any], page_num: int, total_pages: int) -> Image.Image:
    img, draw = _create_base_canvas(theme)
    _draw_chrome(draw, theme, slide["tag"], slide["title"], page_num, total_pages)
    d = slide["data"]
    doc_days = d.get("doctorDays") or []
    rules = d.get("rules") or [
        "院外與院內訓練同步進行，且每人行程不同；沒有被安排到院外訓練行程時，請留在院內進行臨床照顧工作",
        "若該時段有院外訓練：請完整參與院外訓練活動，勿遲到早退",
        "請務必閱覽「院外訓練 Orientation」Word 檔，上面有詳細行程表以及參加的時間",
    ]

    y = 256
    # Card 1: 各醫師外訓日期
    count = len(doc_days)
    compact = count >= 5
    name_f = _font(28 if compact else 32, True)
    day_f = _font(26 if compact else 30, True)
    line_h = 36 if compact else 42
    pad_y = 14 if compact else 18
    row_gap = 12 if compact else 16
    name_col_w = 190
    day_max_w = W - 196 - name_col_w - 40

    row_layouts = []
    for item in doc_days[:6]:
        days_list = item.get("days") or []
        days_txt = "、".join(days_list) if days_list else "無（全週院內）"
        d_lines = _wrap_text(draw, days_txt, day_f, day_max_w)[:2]
        r_h = max(line_h, len(d_lines) * line_h) + pad_y * 2
        row_layouts.append((item["name"], d_lines, bool(days_list), r_h))

    c1_header = 92
    c1_body = (
        sum(r[3] for r in row_layouts) + row_gap * (len(row_layouts) - 1)
        if row_layouts
        else 110
    )
    c1_h = min(680, c1_header + c1_body + 24)
    _draw_round_rect(draw, (64, y, W - 64, y + c1_h), radius=24, fill=theme["cardBg"], outline=theme["cardBorder"], width=3)
    _draw_round_rect(draw, (64, y, 80, y + c1_h), radius=8, fill=theme["primary"])
    _draw_badge(draw, "本週各醫師院外訓練日期", 104, y + 22, theme["primary"], "#FFFFFF", 28, 20, 9)

    ry = y + c1_header
    if row_layouts:
        for name, d_lines, has_days, r_h in row_layouts:
            if ry + r_h > y + c1_h - 12:
                break
            _draw_round_rect(draw, (104, ry, W - 92, ry + r_h), radius=14, fill=theme["bgAlt"], outline=theme["cardBorder"], width=2)
            draw.text((124, ry + pad_y), name, font=name_f, fill=theme["dark"])
            dy = ry + pad_y
            for l in d_lines:
                draw.text((124 + name_col_w, dy), l, font=day_f, fill=theme["primary"] if has_days else theme["muted"])
                dy += line_h
            ry += r_h + row_gap
    else:
        _draw_wrapped(
            draw,
            "請參閱群組公告或 Word 行程表（排班系統產生排班表後會自動帶入）",
            104,
            ry + 8,
            W - 208,
            42,
            theme["muted"],
            _font(29, True),
            max_lines=2,
        )

    y += c1_h + 26

    # Card 2: 出勤規範
    c2_h = CONTENT_MAX_Y - y
    _draw_round_rect(draw, (64, y, W - 64, y + c2_h), radius=24, fill=theme["cardBg"], outline=theme["accent"], width=3)
    _draw_round_rect(draw, (64, y, 80, y + c2_h), radius=8, fill=theme["accent"])
    _draw_badge(draw, "院外訓練出勤規範（請務必遵守）", 104, y + 22, theme["accent"], "#FFFFFF", 28, 20, 9)

    ny = y + 96
    draw.text((104, ny), "有被安排參與院外訓練者：", font=_font(31, True), fill=theme["dark"])
    ny += 52
    rule_colors = [theme["dark"], theme["accent"], theme["primary"]]
    tight = (y + c2_h - ny) < 340
    rf = _font(27 if tight else 30, True)
    rlh = 38 if tight else 44
    rgap = 16 if tight else 24
    for idx, rule_txt in enumerate(rules):
        col = rule_colors[idx % len(rule_colors)]
        h_used = _draw_wrapped(draw, f"• {rule_txt}", 104, ny, W - 208, rlh, col, rf, max_lines=3)
        ny += h_used + rgap
    return img


def _draw_out_cover_slide(slide: dict[str, Any], theme: dict[str, Any], page_num: int, total_pages: int) -> Image.Image:
    img, draw = _create_base_canvas(theme)
    _draw_chrome(draw, theme, slide["tag"], slide["title"], page_num, total_pages)
    d = slide["data"]

    y = 256
    _draw_round_rect(draw, (64, y, W - 64, y + 86), radius=20, fill=theme["bgAlt"], outline=theme["cardBorder"], width=2)
    draw.text((92, y + 43), "臺北市私立貴族老人長期照顧中心（養護型）＋ 錸工場", font=_font(31, True), fill=theme["primary"], anchor="lm")
    y += 110

    wed_date = (d.get("wedDate") or "").strip()
    wed_label = f"{wed_date} (W3) 下午" if wed_date else "週三下午"
    presenter_raw = (d.get("presenter") or "").strip()
    presenter_txt = presenter_raw or "依週三院外訓練名單"
    topic_txt = (d.get("topic") or "認識高血壓").strip().strip("『「』」")

    c1_h = 620
    _draw_round_rect(draw, (64, y, W - 64, y + c1_h), radius=24, fill=theme["cardBg"], outline=theme["cardBorder"], width=3)
    _draw_round_rect(draw, (64, y, 80, y + c1_h), radius=8, fill=theme["primary"])
    _draw_badge(draw, f"{wed_label} · 錸工場衛教簡報", 104, y + 22, theme["primary"], "#FFFFFF", 27, 20, 9)

    # 高亮框：簡報醫師 & 預定主題
    hl_y = y + 96
    hl_h = 166
    _draw_round_rect(draw, (104, hl_y, W - 92, hl_y + hl_h), radius=18, fill=theme["bgAlt"], outline=theme["cardBorder"], width=2)
    draw.text((126, hl_y + 22), f"簡報醫師：{presenter_txt}", font=_font(34, True), fill=theme["dark"] if presenter_raw else theme["muted"])
    _draw_wrapped(draw, f"預定主題：『{topic_txt}』", 126, hl_y + 84, W - 246, 44, theme["primary"], _font(35, True), max_lines=2)

    ay = hl_y + hl_h + 26
    ay += _draw_wrapped(draw, "• 準備約 30 分鐘衛教簡報（對象：參與錸工場之長者）", 104, ay, W - 208, 44, theme["dark"], _font(30, True)) + 18
    ay += _draw_wrapped(draw, "• 參考路徑：OneDrive > PGY老年醫學參考資料 > 衛教參考資料", 104, ay, W - 208, 44, theme["muted"], _font(29, True)) + 18
    _draw_wrapped(draw, "• 流程：衛教簡報 → 長者提問 → 錸工場參訪", 104, ay, W - 208, 44, theme["secondary"], _font(30, True))
    y += c1_h + 26

    c2_h = CONTENT_MAX_Y - y
    _draw_round_rect(draw, (64, y, W - 64, y + c2_h), radius=24, fill=theme["cardBg"], outline=theme["cardBorder"], width=3)
    _draw_round_rect(draw, (64, y, 80, y + c2_h), radius=8, fill=theme["secondary"])
    _draw_badge(draw, "成果報告（線上會議）", 104, y + 22, theme["secondary"], "#FFFFFF", 28, 20, 9)
    by = y + 100
    draw.text((104, by), f"時間：{d['reportDate']}", font=_font(35, True), fill=theme["secondary"])
    by += 64
    by += _draw_wrapped(draw, "• 每人準備約 10 分鐘「院外訓練心得」簡報與成員分享", 104, by, W - 208, 44, theme["dark"], _font(30, True)) + 16
    _draw_wrapped(draw, "• 採視訊會議形式，請自備可視訊設備（屆時提供連結）", 104, by, W - 208, 44, theme["muted"], _font(29, True))
    return img


def _draw_out_topics_slide(slide: dict[str, Any], theme: dict[str, Any], page_num: int, total_pages: int) -> Image.Image:
    img, draw = _create_base_canvas(theme)
    _draw_chrome(draw, theme, slide["tag"], slide["title"], page_num, total_pages)

    y = 264
    n_h = 250
    _draw_round_rect(draw, (64, y, W - 64, y + n_h), radius=22, fill=theme["bgAlt"], outline=theme["accent"], width=3)
    _draw_badge(draw, "注意事項 & 繳交作業", 92, y + 22, theme["accent"], "#FFFFFF", 26, 20, 9)
    ny = y + 92
    ny += _draw_wrapped(draw, "• 請攜帶白袍至機構；有問題立即通知臨床老師或於 Line 群組詢問", 92, ny, W - 184, 42, theme["dark"], _font(29, True)) + 16
    _draw_wrapped(draw, "• 應繳交作業：學習心得報告（學習歷程及心得回饋，製作簡報）", 92, ny, W - 184, 42, theme["primary"], _font(29, True))
    y += n_h + 28

    draw.text((64, y), "PGY 學員 10 大學習重點", font=_font(34, True), fill=theme["dark"])
    y += 58

    topics = [
        "1. 養護機構設置標準與軟硬體",
        "2. 跨團隊會議的參與",
        "3. 住民生活評估 (含 CGA)",
        "4. 住民失能失智預防",
        "5. 住民用藥評估",
        "6. 住民急性醫療預防與處置",
        "7. 養護機構住民照護品質指標",
        "8. 養護機構的感染控制",
        "9. 認識長照專業團隊角色",
        "10. 跨專業團隊合作與運作",
    ]
    col_w = (W - 128 - 22) // 2
    avail_h = CONTENT_MAX_Y - y
    gap = 18
    row_h = (avail_h - gap * 4) // 5
    for idx, tp in enumerate(topics):
        col = 0 if idx < 5 else 1
        row = idx % 5
        bx = 64 + col * (col_w + 22)
        by = y + row * (row_h + gap)
        _draw_round_rect(draw, (bx, by, bx + col_w, by + row_h), radius=18, fill=theme["cardBg"], outline=theme["cardBorder"], width=2)
        lines = _wrap_text(draw, tp, _font(28, True), col_w - 40)[:2]
        lh = 36
        top_y = by + (row_h - len(lines) * lh) // 2
        for li, l in enumerate(lines):
            draw.text((bx + 20, top_y + li * lh), l, font=_font(28, True), fill=theme["dark"])
    return img


def _draw_out_locations_slide(slide: dict[str, Any], theme: dict[str, Any], page_num: int, total_pages: int) -> Image.Image:
    img, draw = _create_base_canvas(theme)
    _draw_chrome(draw, theme, slide["tag"], slide["title"], page_num, total_pages)

    y = 256
    c1_h = 770
    _draw_round_rect(draw, (64, y, W - 64, y + c1_h), radius=26, fill=theme["cardBg"], outline=theme["cardBorder"], width=3)
    _draw_round_rect(draw, (64, y, 80, y + c1_h), radius=8, fill=theme["primary"])
    _draw_badge(draw, "貴族老人長期照顧中心（養護型）", 104, y + 24, theme["primary"], "#FFFFFF", 28, 22, 10)
    ay = y + 104
    ay += _draw_wrapped(draw, "連繫窗口：張妤安督導 02-28965555、02-28954492", 104, ay, W - 208, 44, theme["primary"], _font(31, True)) + 22
    ay += _draw_wrapped(draw, "地址：台北市北投區大業路 452 巷 2 號", 104, ay, W - 208, 44, theme["dark"], _font(31, True)) + 22
    ay += _draw_wrapped(draw, "捷運：淡水線（紅線）「北投站」步行約 2 分鐘", 104, ay, W - 208, 44, theme["secondary"], _font(30, True)) + 22
    ay += _draw_wrapped(draw, "公車：218、302、308、631、632、指南客運 2／5 至「大業路口二」；266 至「大業路三」下車", 104, ay, W - 208, 42, theme["muted"], _font(28, True)) + 22

    # 機構狗狗 HARU 提醒框
    dog_text = "提醒：機構內有白色狗狗「HARU」，叫聲比較大聲，請大家留意一下"
    dog_font = _font(28, True)
    dog_lines = _wrap_text(draw, dog_text, dog_font, W - 244)
    dog_box_h = len(dog_lines) * 40 + 28
    _draw_round_rect(draw, (104, ay, W - 92, ay + dog_box_h), radius=14, fill=theme["bgAlt"], outline=theme["accent"], width=2)
    _draw_wrapped(draw, dog_text, 124, ay + 14, W - 244, 40, theme["accent"], dog_font)

    y += c1_h + 26

    c2_h = CONTENT_MAX_Y - y
    _draw_round_rect(draw, (64, y, W - 64, y + c2_h), radius=26, fill=theme["cardBg"], outline=theme["cardBorder"], width=3)
    _draw_round_rect(draw, (64, y, 80, y + c2_h), radius=8, fill=theme["secondary"])
    _draw_badge(draw, "錸工場（週三下午參訪）", 104, y + 24, theme["secondary"], "#FFFFFF", 28, 22, 10)
    by = y + 104
    by += _draw_wrapped(draw, "地址：新北市永和區永和路二段 116 號 3 樓", 104, by, W - 208, 44, theme["dark"], _font(31, True)) + 22
    _draw_wrapped(draw, "捷運：頂溪站 1 號出口左轉 → 直走過馬路 → 左轉（入口在光南旁邊）", 104, by, W - 208, 44, theme["secondary"], _font(30, True))
    return img


RENDERERS = {
    "ori_cover": _draw_cover_slide,
    "ori_arch": _draw_arch_slide,
    "ori_tasks": _draw_tasks_slide,
    "ori_sop": _draw_sop_slide,
    "ori_contacts": _draw_contacts_slide,
    "ori_stroke_1": _draw_stroke1_slide,
    "ori_stroke_2": _draw_stroke2_slide,
    "sch_weekly": _draw_sch_weekly_slide,
    "sch_special": _draw_sch_special_slide,
    "sch_clinic": _draw_sch_clinic_slide,
    "out_roster": _draw_out_roster_slide,
    "out_cover": _draw_out_cover_slide,
    "out_topics": _draw_out_topics_slide,
    "out_locations": _draw_out_locations_slide,
}


def render_slide(slide: dict[str, Any], theme: dict[str, Any], page_num: int, total_pages: int, out_png: Path) -> None:
    renderer = RENDERERS.get(slide["kind"])
    if renderer is None:
        raise ValueError(f"未知的投影片類型：{slide['kind']}")
    img = renderer(slide, theme, page_num, total_pages)
    img.save(out_png, format="PNG")


def render_slide_bytes(
    slide: dict[str, Any],
    theme: dict[str, Any],
    page_num: int,
    total_pages: int,
    thumb_width: int | None = 360,
) -> bytes:
    """渲染單頁投影片並回傳 PNG bytes（可選擇等比例縮放作預覽縮圖）。"""
    renderer = RENDERERS.get(slide["kind"])
    if renderer is None:
        raise ValueError(f"未知的投影片類型：{slide['kind']}")
    img = renderer(slide, theme, page_num, total_pages)
    if thumb_width and thumb_width < img.width:
        thumb_h = max(1, int(round(img.height * (thumb_width / img.width))))
        img = img.resize((thumb_width, thumb_h), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


# ---------------------------------------------------------------------------
# 4. 發音替換、edge-tts 合成與字幕對齊
# ---------------------------------------------------------------------------
@dataclass
class SubtitleCue:
    start: float
    end: float
    text: str


def load_pronunciation(path: Path) -> dict[str, list[list[str]]]:
    if not path.exists():
        return {"tts_replace": [], "subtitle_restore": []}
    return json.loads(path.read_text(encoding="utf-8"))


_DIGIT_TO_ZH = str.maketrans("0123456789", "零一二三四五六七八九")
_ZH_TO_DIGIT = str.maketrans("零一二三四五六七八九", "0123456789")
_EXT_NUM_RE = re.compile(r"(分機|簡碼|專線|電話|病歷號)(\s*)(\d{3,10})")
_EXT_ZH_RE = re.compile(r"(分機|簡碼|專線|電話|病歷號)(\s*)([零一二三四五六七八九]{3,10})")


def apply_tts_pronunciation(text: str, rules: dict[str, list[list[str]]]) -> str:
    res = text
    for pattern, repl in rules.get("tts_replace", []):
        res = res.replace(pattern, repl)
    # 將分機／簡碼／專線／電話／病歷號後的連續數字轉為逐字中文數字，避免 TTS 唸成「幾萬幾千」
    res = _EXT_NUM_RE.sub(lambda m: f"{m.group(1)}{m.group(2)}{m.group(3).translate(_DIGIT_TO_ZH)}", res)
    return res


def restore_subtitle_terms(text: str, rules: dict[str, list[list[str]]]) -> str:
    res = text
    for spoken, display in rules.get("subtitle_restore", []):
        res = res.replace(spoken, display)
    # 字幕還原回阿拉伯數字（例如「分機 八五一五二七」→「分機 851527」）
    res = _EXT_ZH_RE.sub(lambda m: f"{m.group(1)}{m.group(2)}{m.group(3).translate(_ZH_TO_DIGIT)}", res)
    # 整理英文縮寫之間多餘空白與首尾標點
    res = re.sub(r"\s{2,}", " ", res).strip()
    res = res.strip("，、；：")
    if res.endswith("。"):
        res = res[:-1]
    for open_b, close_b in [("（", "）"), ("(", ")"), ("【", "】"), ("「", "」"), ("『", "』")]:
        if res.endswith(close_b) and open_b not in res:
            res = res[:-1]
        if res.startswith(open_b) and close_b not in res:
            res = res[1:]
        if res.endswith(open_b):
            res = res[:-1]
        if res.startswith(close_b):
            res = res[1:]
    return res.strip()


def _cjk_weight(text: str) -> float:
    w = 0.0
    for ch in text:
        if ord(ch) > 127:
            w += 1.0
        elif ch != " ":
            w += 0.55
    return w


FALLBACK_VOICES = [
    "zh-TW-HsiaoChenNeural",
    "zh-TW-HsiaoYuNeural",
    "zh-TW-YunJheNeural",
]


async def _try_tts_once(
    spoken_text: str,
    voice: str,
    rate: str,
    mp3_path: Path,
    boundary: str = "WordBoundary",
) -> list[dict[str, Any]]:
    communicate = edge_tts.Communicate(spoken_text, voice=voice, rate=rate, boundary=boundary)
    boundaries: list[dict[str, Any]] = []
    audio_bytes = 0
    with mp3_path.open("wb") as f:
        async for chunk in communicate.stream():
            ctype = chunk.get("type")
            if ctype == "audio":
                data = chunk["data"]
                f.write(data)
                audio_bytes += len(data)
            elif ctype in ("WordBoundary", "SentenceBoundary"):
                boundaries.append({
                    "type": ctype,
                    "start": chunk["offset"] / 10_000_000.0,
                    "duration": chunk["duration"] / 10_000_000.0,
                    "text": chunk.get("text", ""),
                })
    if audio_bytes == 0:
        raise RuntimeError(f"語音服務未回傳任何音訊資料（voice={voice}）")
    return boundaries


async def _synthesize_one_tts(
    spoken_text: str,
    voice: str,
    rate: str,
    mp3_path: Path,
) -> list[dict[str, Any]]:
    # 先對指定聲線重試 2 次（處理 Edge TTS 暫時性 1006 斷線），若仍失敗則自動切換備援台灣聲線
    attempts: list[tuple[str, str]] = [
        (voice, "WordBoundary"),
        (voice, "WordBoundary"),
        (voice, "SentenceBoundary"),
    ]
    for fb in FALLBACK_VOICES:
        if fb != voice:
            attempts.append((fb, "WordBoundary"))

    last_err: Exception | None = None
    for idx, (v, bnd) in enumerate(attempts):
        try:
            if idx > 0:
                await asyncio.sleep(min(2.0, 0.7 * idx))
            if v != voice:
                print(f"  [TTS 備援] {voice} 暫時無法連線，改用 {v} 合成語音...")
            return await _try_tts_once(spoken_text, voice=v, rate=rate, mp3_path=mp3_path, boundary=bnd)
        except Exception as exc:  # noqa: BLE001
            last_err = exc
            print(f"  [TTS 重試 {idx + 1}/{len(attempts)}] voice={v} ({bnd}) 失敗：{exc}")
    raise RuntimeError(f"所有台灣語音皆暫時無法連線，請稍後再試或檢查網路。最後錯誤：{last_err}") from last_err


def probe_audio_duration(ffmpeg_exe: str, audio_path: Path) -> float:
    proc = subprocess.run(
        [ffmpeg_exe, "-i", str(audio_path)],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    m = re.search(r"Duration:\s*(\d+):(\d+):(\d+(?:\.\d+)?)", proc.stderr)
    if not m:
        raise RuntimeError(f"無法偵測音檔長度：{audio_path}\n{proc.stderr}")
    return int(m.group(1)) * 3600 + int(m.group(2)) * 60 + float(m.group(3))


def build_cues_from_boundaries(
    spoken_text: str,
    boundaries: list[dict[str, Any]],
    audio_dur: float,
    pron_rules: dict[str, list[list[str]]],
) -> list[SubtitleCue]:
    """將 WordBoundary 聚合成每行約 14-17 字的精準字幕。"""
    word_events = [b for b in boundaries if b["type"] == "WordBoundary" and b["text"].strip()]
    if not word_events:
        # 備援：依標點分段並按字數比例分配時間
        parts = [p.strip() for p in re.split(r"[。！？；，、\n]+", spoken_text) if p.strip()]
        if not parts:
            parts = [spoken_text]
        total_chars = sum(max(1.0, _cjk_weight(p)) for p in parts)
        cues: list[SubtitleCue] = []
        t = 0.0
        for p in parts:
            dur = audio_dur * (max(1.0, _cjk_weight(p)) / total_chars)
            txt = restore_subtitle_terms(p, pron_rules)
            if txt:
                cues.append(SubtitleCue(start=t, end=min(audio_dur, t + dur), text=txt))
            t += dur
        return cues

    # 依原始 spoken_text 掃描以保留標點斷句線索
    tokens: list[dict[str, Any]] = []
    cursor = 0
    for idx, ev in enumerate(word_events):
        tok = ev["text"].strip()
        pos = spoken_text.find(tok, cursor)
        punct_after = ""
        if pos != -1:
            end_pos = pos + len(tok)
            cursor = end_pos
            while cursor < len(spoken_text) and spoken_text[cursor] in "，。、；！？：「」『』（）(),.!?;: ":
                if spoken_text[cursor] != " ":
                    punct_after += spoken_text[cursor]
                cursor += 1
        tokens.append({
            "text": tok,
            "start": ev["start"],
            "end": ev["start"] + max(0.05, ev["duration"]),
            "punct": punct_after,
            "gap_next": (
                word_events[idx + 1]["start"] - (ev["start"] + ev["duration"])
                if idx + 1 < len(word_events)
                else 0.0
            ),
        })

    cues = []
    buf_tokens: list[dict[str, Any]] = []
    for tok in tokens:
        buf_tokens.append(tok)
        joined = "".join(
            (t["text"] + (" " if t["text"].isascii() else "")) for t in buf_tokens
        ).strip()
        weight = _cjk_weight(joined)
        has_hard_punct = any(ch in tok["punct"] for ch in "。！？；\n")
        has_soft_punct = any(ch in tok["punct"] for ch in "，、：")
        long_pause = tok["gap_next"] > 0.25

        should_flush = (
            has_hard_punct
            or (has_soft_punct and weight >= 7.0)
            or (long_pause and weight >= 6.0)
            or weight >= 16.0
        )
        if should_flush:
            raw_line = _join_tokens_text(buf_tokens)
            clean_line = restore_subtitle_terms(raw_line, pron_rules)
            if clean_line:
                cues.append(SubtitleCue(
                    start=buf_tokens[0]["start"],
                    end=min(audio_dur, buf_tokens[-1]["end"] + 0.06),
                    text=clean_line,
                ))
            buf_tokens = []

    if buf_tokens:
        raw_line = _join_tokens_text(buf_tokens)
        clean_line = restore_subtitle_terms(raw_line, pron_rules)
        if clean_line:
            cues.append(SubtitleCue(
                start=buf_tokens[0]["start"],
                end=min(audio_dur, buf_tokens[-1]["end"] + 0.06),
                text=clean_line,
            ))

    # 確保單調不重疊
    for i in range(1, len(cues)):
        if cues[i].start < cues[i - 1].end:
            cues[i].start = cues[i - 1].end
        if cues[i].end <= cues[i].start:
            cues[i].end = min(audio_dur, cues[i].start + 0.25)
    return cues


def _join_tokens_text(buf_tokens: list[dict[str, Any]]) -> str:
    out = ""
    for i, t in enumerate(buf_tokens):
        txt = t["text"]
        if i > 0 and out and out[-1].isascii() and out[-1].isalnum() and txt and txt[0].isascii() and txt[0].isalnum():
            out += " "
        out += txt
        if t["punct"] and t["punct"][-1] in "，、：。！？；":
            out += t["punct"]
    return out


# ---------------------------------------------------------------------------
# 5. SRT / ASS 匯出與 FFmpeg 合成
# ---------------------------------------------------------------------------
def _fmt_srt_time(sec: float) -> str:
    ms = max(0, int(round(sec * 1000)))
    h = ms // 3_600_000
    m = (ms % 3_600_000) // 60_000
    s = (ms % 60_000) // 1000
    rem = ms % 1000
    return f"{h:02d}:{m:02d}:{s:02d},{rem:03d}"


def _fmt_ass_time(sec: float) -> str:
    cs = max(0, int(round(sec * 100)))
    h = cs // 360_000
    m = (cs % 360_000) // 6000
    s = (cs % 6000) // 100
    rem = cs % 100
    return f"{h:d}:{m:02d}:{s:02d}.{rem:02d}"


def write_srt(cues: list[SubtitleCue], srt_path: Path) -> None:
    lines: list[str] = []
    for idx, c in enumerate(cues, 1):
        lines.append(str(idx))
        lines.append(f"{_fmt_srt_time(c.start)} --> {_fmt_srt_time(c.end)}")
        lines.append(c.text)
        lines.append("")
    srt_path.write_text("\n".join(lines), encoding="utf-8")


def write_ass(cues: list[SubtitleCue], ass_path: Path) -> None:
    sub_font = _resolve_subtitle_font()
    header = (
        "[Script Info]\n"
        "ScriptType: v4.00+\n"
        "PlayResX: 1080\n"
        "PlayResY: 1920\n"
        "WrapStyle: 1\n"
        "ScaledBorderAndShadow: yes\n\n"
        "[V4+ Styles]\n"
        "Format: Name, Fontname, Fontsize, PrimaryColour, SecondaryColour, OutlineColour, BackColour, "
        "Bold, Italic, Underline, StrikeOut, ScaleX, ScaleY, Spacing, Angle, BorderStyle, Outline, Shadow, "
        "Alignment, MarginL, MarginR, MarginV, Encoding\n"
        f"Style: Default,{sub_font},54,&H00FFFFFF,&H000000FF,&H990F172A,&H990F172A,"
        "-1,0,0,0,100,100,1,0,3,16,0,2,60,60,150,1\n\n"
        "[Events]\n"
        "Format: Layer, Start, End, Style, Name, MarginL, MarginR, MarginV, Effect, Text\n"
    )
    events = []
    for c in cues:
        safe_txt = c.text.replace("{", "(").replace("}", ")").replace("\n", r"\N")
        events.append(f"Dialogue: 0,{_fmt_ass_time(c.start)},{_fmt_ass_time(c.end)},Default,,0,0,0,,{safe_txt}")
    ass_path.write_text(header + "\n".join(events) + "\n", encoding="utf-8")


def _run_ffmpeg(cmd: list[str], cwd: Path | None = None) -> None:
    proc = subprocess.run(
        cmd,
        cwd=str(cwd) if cwd else None,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    if proc.returncode != 0:
        raise RuntimeError(f"FFmpeg 執行失敗：\n指令: {' '.join(cmd)}\n錯誤輸出:\n{proc.stderr[-1500:]}")


def build_video(
    storyboard: dict[str, Any],
    output_mp4: Path,
    voice: str,
    rate: str,
    theme_key: str,
    pron_rules: dict[str, list[list[str]]],
    keep_temp: bool = False,
    progress_cb: Callable[[int, str], None] | None = None,
) -> dict[str, Any]:
    def _report(pct: int, msg: str) -> None:
        if progress_cb:
            progress_cb(pct, msg)

    _report(2, "準備工作區與載入設定...")
    ffmpeg_exe = shutil.which("ffmpeg") or imageio_ffmpeg.get_ffmpeg_exe()
    theme = THEMES[theme_key]
    slides = storyboard["slides"]
    if not slides:
        raise ValueError("分鏡腳本中沒有任何投影片，請檢查輸入檔案。")

    output_mp4.parent.mkdir(parents=True, exist_ok=True)
    srt_path = output_mp4.with_suffix(".srt")
    storyboard_path = output_mp4.parent / f"{output_mp4.stem}_storyboard.json"
    storyboard_path.write_text(json.dumps(storyboard, ensure_ascii=False, indent=2), encoding="utf-8")

    temp_root = Path(tempfile.mkdtemp(prefix="geri_video_"))
    print(f"[1/4] 暫存目錄：{temp_root}")

    try:
        total = len(slides)
        all_cues: list[SubtitleCue] = []
        clip_paths: list[Path] = []
        cumulative_start = 0.0

        low_mem = bool(
            os.environ.get("RENDER")
            or os.environ.get("CLOUD_MODE") == "1"
            or os.environ.get("LOW_MEM_MODE") == "1"
        )
        ff_threads = os.environ.get("FFMPEG_THREADS", "").strip()
        if not ff_threads and low_mem:
            ff_threads = "1"
        thread_args = ["-threads", ff_threads] if ff_threads else []
        video_fps = "15" if low_mem else "30"
        input_fps = "2" if low_mem else "30"
        x264_low_mem_args = (
            ["-preset", "ultrafast", "-x264-params", "rc-lookahead=10:ref=1:bframes=0"]
            if low_mem
            else ["-preset", "veryfast"]
        )

        for idx, slide in enumerate(slides, 1):
            pct = int(5 + (idx - 1) / total * 72)
            _report(pct, f"正在合成第 {idx}/{total} 頁語音與畫面：{slide['title']}")
            print(f"[2/4] 處理第 {idx}/{total} 頁：{slide['title']}")
            png_path = temp_root / f"slide_{idx:02d}.png"
            mp3_path = temp_root / f"slide_{idx:02d}.mp3"
            clip_path = temp_root / f"slide_{idx:02d}.mp4"

            render_slide(slide, theme, idx, total, png_path)
            if low_mem:
                with Image.open(png_path) as im:
                    im.resize((720, 1280), Image.Resampling.LANCZOS).save(png_path, format="PNG")

            spoken = apply_tts_pronunciation(slide["narration"], pron_rules)
            boundaries = asyncio.run(_synthesize_one_tts(spoken, voice=voice, rate=rate, mp3_path=mp3_path))
            audio_dur = probe_audio_duration(ffmpeg_exe, mp3_path)

            raw_cues = build_cues_from_boundaries(spoken, boundaries, audio_dur, pron_rules)
            for c in raw_cues:
                all_cues.append(SubtitleCue(
                    start=cumulative_start + LEAD_IN_SEC + c.start,
                    end=cumulative_start + LEAD_IN_SEC + c.end,
                    text=c.text,
                ))

            slide_dur = LEAD_IN_SEC + audio_dur + TAIL_OUT_SEC
            delay_ms = int(round(LEAD_IN_SEC * 1000))
            _run_ffmpeg([
                ffmpeg_exe, "-y",
                "-loop", "1", "-framerate", input_fps, "-i", str(png_path),
                "-i", str(mp3_path),
                "-af", f"adelay={delay_ms}|{delay_ms},apad=pad_dur={TAIL_OUT_SEC}",
                "-t", f"{slide_dur:.3f}",
                "-c:v", "libx264", *thread_args, *x264_low_mem_args, "-tune", "stillimage",
                "-pix_fmt", "yuv420p", "-r", video_fps,
                "-c:a", "aac", "-b:a", "128k", "-ar", "44100", "-ac", "2",
                str(clip_path),
            ])
            clip_paths.append(clip_path)
            cumulative_start += slide_dur
            if low_mem:
                png_path.unlink(missing_ok=True)
                mp3_path.unlink(missing_ok=True)
                gc.collect()

        _report(80, "正在產生同步 SRT 與 ASS 字幕檔...")
        print("[3/4] 產生 SRT 與 ASS 字幕檔...")
        write_srt(all_cues, srt_path)
        ass_path = temp_root / "subtitles.ass"
        write_ass(all_cues, ass_path)

        _report(86, "正在串接影片並燒錄繁體中文字幕（MP4）...")
        print("[4/4] 串接片段並燒錄繁體中文字幕...")
        concat_txt = temp_root / "concat_list.txt"
        concat_txt.write_text(
            "\n".join(f"file '{p.name}'" for p in clip_paths) + "\n",
            encoding="utf-8",
        )
        merged_mp4 = temp_root / "merged.mp4"
        _run_ffmpeg(
            [ffmpeg_exe, "-y", "-f", "concat", "-safe", "0", "-i", "concat_list.txt", "-c", "copy", "merged.mp4"],
            cwd=temp_root,
        )

        # 使用 cwd=temp_root 與相對檔名 ass=subtitles.ass，避開 Windows 路徑冒號跳脫問題
        final_crf = "23" if low_mem else "20"
        _run_ffmpeg(
            [
                ffmpeg_exe, "-y",
                "-i", str(merged_mp4),
                "-vf", "ass=subtitles.ass",
                "-c:v", "libx264", *thread_args, *x264_low_mem_args, "-pix_fmt", "yuv420p", "-crf", final_crf, "-movflags", "+faststart",
                "-c:a", "copy",
                str(output_mp4.resolve()),
            ],
            cwd=temp_root,
        )
        _report(100, "影片製作完成！")
        print(f"\n完成！已輸出：\n  影片：{output_mp4}\n  字幕：{srt_path}\n  腳本：{storyboard_path}")
        return {
            "mp4": str(output_mp4),
            "srt": str(srt_path),
            "storyboard": str(storyboard_path),
            "duration": round(cumulative_start, 2),
            "size_bytes": output_mp4.stat().st_size,
        }
    finally:
        if keep_temp:
            print(f"已保留暫存資料夾：{temp_root}")
        else:
            shutil.rmtree(temp_root, ignore_errors=True)


# ---------------------------------------------------------------------------
# 6. CLI 入口
# ---------------------------------------------------------------------------
def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="PGY 老年醫學 Orientation 9:16 自動配音與字幕影片產生器")
    parser.add_argument("--orientation", type=Path, help="Orientation 手冊 .docx 路徑")
    parser.add_argument("--include-orientation", action="store_true", help="未提供 Orientation docx 時使用內建新光老醫預設內容")
    parser.add_argument("--schedule", type=Path, help="老年醫學科教學活動表 .docx 路徑")
    parser.add_argument("--outreach", type=Path, help="院外訓練 Orientation .docx 路徑")
    parser.add_argument("--script-json", type=Path, help="載入已編輯的分鏡 JSON（跳過 docx 解析）")
    parser.add_argument("--export-script-only", action="store_true", help="只輸出 storyboard JSON，不合成影片")
    parser.add_argument("--voice", default="zh-TW-HsiaoChenNeural", help="edge-tts 語音名稱（預設 zh-TW-HsiaoChenNeural）")
    parser.add_argument("--rate", default="+5%", help="語速調整（預設 +5%%）")
    parser.add_argument("--theme", choices=list(THEMES.keys()), default="coral", help="視覺主題（coral / ocean / mint）")
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("video_generator/output/PGY_老年醫學_Orientation_9x16.mp4"),
        help="輸出 MP4 路徑",
    )
    parser.add_argument(
        "--pronunciation",
        type=Path,
        default=Path(__file__).resolve().parent / "pronunciation.json",
        help="發音對照表 JSON 路徑",
    )
    parser.add_argument("--keep-temp", action="store_true", help="保留暫存圖片與音檔以便除錯")
    return parser.parse_args()


def main() -> None:
    args = parse_args()

    if args.script_json:
        storyboard = json.loads(args.script_json.read_text(encoding="utf-8"))
    else:
        schedule_data = parse_schedule_docx(args.schedule) if args.schedule else None
        outreach_data = parse_outreach_docx(args.outreach) if args.outreach else None

        if args.orientation:
            orientation_data = parse_orientation_docx(args.orientation)
        elif args.include_orientation:
            yr = schedule_data["year"] if schedule_data else "115"
            mo = schedule_data["month"] if schedule_data else "11"
            has_out = True
            if schedule_data:
                has_out = any(e.get("kind") == "outreach" for e in schedule_data.get("specialEvents", [])) or True
            orientation_data = get_default_orientation(year=yr, month=mo, has_outreach=has_out)
        else:
            orientation_data = None

        if not any([orientation_data, schedule_data, outreach_data]):
            raise SystemExit("請至少提供 --orientation、--include-orientation、--schedule、--outreach 或 --script-json 其中一項。")

        storyboard = build_storyboard(orientation_data, schedule_data, outreach_data)

    if args.export_script_only:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        sb_path = args.output.parent / f"{args.output.stem}_storyboard.json"
        sb_path.write_text(json.dumps(storyboard, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"已匯出分鏡腳本：{sb_path}（共 {len(storyboard['slides'])} 頁）")
        return

    pron_rules = load_pronunciation(args.pronunciation)
    build_video(
        storyboard=storyboard,
        output_mp4=args.output,
        voice=args.voice,
        rate=args.rate,
        theme_key=args.theme,
        pron_rules=pron_rules,
        keep_temp=args.keep_temp,
    )


if __name__ == "__main__":
    main()
