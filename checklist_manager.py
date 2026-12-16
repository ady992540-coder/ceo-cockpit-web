"""
================================================================
  ĐỌC CHECKLIST + KẾ HOẠCH — BẢN GỌN CHỈ ĐỌC CHO WEB 24/7
================================================================

Chỉ giữ những hàm ceo_cockpit.py cần: load_config, sa_sheets,
read_table, read_plan và bảng RUN_PALETTE. Không chứa bí mật,
không ghi Google Sheet.
"""

from __future__ import annotations

import json
import os
from pathlib import Path

from google.oauth2.service_account import Credentials as SACred
from googleapiclient.discovery import build

BASE = Path(__file__).resolve().parent
LIST_TAB = "Checklist"
PLAN_TAB = "Kế hoạch"
SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]

STATUS_TEXT = {
    "pending": "⬜ Chưa làm",
    "doing": "⏳ Đang làm",
    "done": "✅ Hoàn thành",
    "blocked": "⛔ Tắc",
}
TEXT_STATUS = {v: k for k, v in STATUS_TEXT.items()}

RUN_PALETTE = [
    ("FFD6D6", "F26D6D"), ("D6FFE2", "6DF294"), ("EED6FF", "BB6DF2"),
    ("FFFAD6", "F2E26D"), ("D6F8FF", "6DDCF2"), ("FFD6EC", "F26DB5"),
    ("E0FFD6", "8EF26D"), ("D8D6FF", "736DF2"), ("FFE4D6", "F29A6D"),
    ("D6FFF0", "6DF2C0"), ("FCD6FF", "E76DF2"), ("F6FFD6", "D6F26D"),
    ("D6EBFF", "6DAFF2"), ("FFD6DF", "F26D89"), ("D6FFDA", "6DF278"),
    ("E6D6FF", "9F6DF2"), ("FFF1D6", "F2C66D"), ("D6FFFD", "6DF2ED"),
    ("FFD6F5", "F26DD1"), ("E9FFD6", "AAF26D"), ("D6DDFF", "6D83F2"),
    ("FFDBD6", "F27E6D"), ("D6FFE7", "6DF2A5"), ("F3D6FF", "CC6DF2"),
    ("FFFFD6", "F2F26D"), ("D6F3FF", "6DCBF2"), ("FFD6E7", "F26DA4"),
    ("DBFFD6", "7DF26D"), ("DDD6FF", "846DF2"), ("FFE9D6", "F2AB6D"),
    ("D6FFF5", "6DF2D1"), ("FFD6FD", "F26DEC"), ("F1FFD6", "C5F26D"),
    ("D6E5FF", "6D9EF2"), ("FFD6D9", "F26D78"), ("D6FFDF", "6DF289"),
    ("EBD6FF", "B06DF2"), ("FFF7D6", "F2D76D"), ("D6FBFF", "6DE6F2"),
    ("FFD6EF", "F26DC0"), ("E4FFD6", "99F26D"), ("D6D8FF", "6D72F2"),
    ("FFE1D6", "F28F6D"), ("D6FFED", "6DF2B6"), ("F8D6FF", "DD6DF2"),
    ("FAFFD6", "E1F26D"), ("D6EEFF", "6DBAF2"), ("FFD6E2", "F26D93"),
    ("D6FFD6", "6DF26E"), ("E2D6FF", "956DF2"),
]

DEFAULT_HEADERS = [
    "Run", "Ngày", "Nhiệm vụ", "STT", "Ký hiệu nguyên công", "Tên nguyên công",
    "Đặc điểm nguyên công", "Bậc thợ", "Tên thiết bị", "Số lượng",
    "Thời gian định mức (s)", "Phút", "Link tham khảo đối chiếu",
    "Trạng thái", "Ghi chú", "Cập nhật lúc",
]
FIELD_HEADER = {
    "run": "Run", "date": "Ngày", "task": "Nhiệm vụ", "item_no": "STT",
    "item": "Tên nguyên công", "status": "Trạng thái",
    "note": "Ghi chú", "updated": "Cập nhật lúc",
}
HEADER_ALIAS = {"Hạng mục": "Tên nguyên công"}
PLAN_HEADERS = ["Mốc", "Mục tiêu", "Việc chính", "Kết quả mong đợi",
                "Hạn hoàn thành", "Trạng thái", "Ghi chú", "Cập nhật lúc"]


def _sa_file() -> Path:
    raw = os.getenv("GOOGLE_CREDENTIALS_FILE", "").strip()
    if raw and Path(raw).is_file():
        return Path(raw)
    mac_dinh = Path("/etc/secrets/fb_sheet_sa.json")
    if mac_dinh.is_file():
        return mac_dinh
    chuoi = (os.getenv("GOOGLE_CREDENTIALS", "")
             or os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON", "")).strip()
    if chuoi:
        tam = Path("/tmp/fb_sheet_sa.json")
        if not tam.is_file():
            tam.write_text(chuoi, encoding="utf-8")
        return tam
    return BASE / "fb_sheet_sa.json"


def sa_sheets():
    creds = SACred.from_service_account_file(str(_sa_file()), scopes=SCOPES)
    return build("sheets", "v4", credentials=creds, cache_discovery=False)


def load_config() -> dict:
    raw = os.getenv("CHECKLIST_CONFIG_FILE", "").strip()
    p = Path(raw) if raw else (BASE / "checklist_config.json")
    if p.is_file():
        return json.loads(p.read_text(encoding="utf-8"))
    sid = os.getenv("CHECKLIST_SPREADSHEET_ID", "").strip()
    if not sid:
        raise SystemExit("❌ Chưa có checklist_config.json hoặc CHECKLIST_SPREADSHEET_ID")
    url = (os.getenv("CHECKLIST_URL", "").strip()
           or f"https://docs.google.com/spreadsheets/d/{sid}/edit")
    return {"spreadsheet_id": sid, "url": url}


def header_logical(h):
    hh = HEADER_ALIAS.get(str(h).strip(), str(h).strip())
    for logical, target in FIELD_HEADER.items():
        if hh == target:
            return logical
    return None


def read_table(svc, sid):
    vals = svc.spreadsheets().values().get(
        spreadsheetId=sid,
        range=f"'{LIST_TAB}'!A1:AZ100000").execute().get("values", [])
    if not vals:
        return list(DEFAULT_HEADERS), []

    headers = [str(x).strip() for x in vals[0]]
    while headers and not headers[-1]:
        headers.pop()
    if not headers:
        headers = list(DEFAULT_HEADERS)

    rows = []
    for raw in vals[1:]:
        if not any(str(x).strip() for x in raw):
            continue
        row = {"raw": {}, "run": "", "date": "", "task": "", "item_no": 0,
               "item": "", "status": "pending", "note": "", "updated": ""}
        for i, h in enumerate(headers):
            v = raw[i] if i < len(raw) else ""
            row["raw"][h] = v
            logical = header_logical(h)
            if logical == "status":
                row["status"] = TEXT_STATUS.get(str(v).strip(), "pending")
            elif logical == "item_no":
                try:
                    row["item_no"] = int(str(v).strip())
                except Exception:
                    row["item_no"] = 0
            elif logical:
                row[logical] = str(v).strip()
        rows.append(row)
    rows.sort(key=lambda r: (r["run"], r["item_no"]))
    return headers, rows


def read_plan(svc, sid):
    vals = svc.spreadsheets().values().get(
        spreadsheetId=sid,
        range=f"'{PLAN_TAB}'!A1:H100000").execute().get("values", [])
    if not vals:
        return list(PLAN_HEADERS), []
    actual = [str(x).strip() for x in vals[0]]
    rows = []
    for raw in vals[1:]:
        if not any(str(x).strip() for x in raw):
            continue
        row = {"milestone": "", "goal": "", "tasks": "", "result": "",
               "due": "", "status": "pending", "note": "", "updated": ""}
        for i, h in enumerate(actual):
            v = raw[i] if i < len(raw) else ""
            s = str(v).strip()
            if h == "Mốc":
                row["milestone"] = s
            elif h == "Mục tiêu":
                row["goal"] = s
            elif h == "Việc chính":
                row["tasks"] = s
            elif h == "Kết quả mong đợi":
                row["result"] = s
            elif h == "Hạn hoàn thành":
                row["due"] = s
            elif h == "Trạng thái":
                row["status"] = TEXT_STATUS.get(s, "pending")
            elif h == "Ghi chú":
                row["note"] = s
            elif h == "Cập nhật lúc":
                row["updated"] = s
        rows.append(row)
    return actual, rows
