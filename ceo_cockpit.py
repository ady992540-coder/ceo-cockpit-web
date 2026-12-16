"""
================================================================
  CEO COCKPIT — DASHBOARD ĐIỀU HÀNH DÙNG CHUNG CHO TOÀN DỰ ÁN
================================================================

CÁCH DÙNG:
    python ceo_cockpit.py                # xuất Google Sheet + tạo HTML
    python ceo_cockpit.py --sheet-only   # chỉ xuất Google Sheet
    python ceo_cockpit.py --html-only    # chỉ tạo tệp ceo_cockpit.html

KẾT QUẢ:
    - Google Sheet 'CEO Cockpit' (khóa Ceo_Cockpit) trong thư mục Drive
      Bao_Cao_Quan_Ly, chia sẻ quyền Người chỉnh sửa cho toàn bộ Gmail.
    - Tệp ceo_cockpit.html tự chứa (CSS/JS nhúng), mở trực tiếp bằng
      trình duyệt.

NGUYÊN TẮC CHUNG CHO MỌI BÁO CÁO:
    - Số liệu lấy trực tiếp từ Google Sheet nguồn có thẩm quyền.
    - Thiếu dữ liệu -> hiển thị 'N/A', KHÔNG hiển thị 0.
    - Không ghi tệp .xlsx xuống máy.
    - Mọi chuỗi tiếng Việt có dấu đầy đủ (theo AGENTS.md).

GHI CHÚ:
    - Tái sử dụng nguồn: Checklist tiến độ, Kế hoạch 1-3-6-12 tháng,
      Telegram Alive, Session Telegram, DeepSeek Gmail, YouTube Login,
      Chi phí API DeepSeek, Cảnh báo dịch vụ Render, UptimeRobot,
      Giao dịch USDT và registry báo cáo.
    - Hàm xây dựng báo cáo khác có thể dùng lại _e, _fmt_pct, _chip, _barra.
"""

from __future__ import annotations

import argparse
import html
import json
import math
import re
import traceback
from datetime import date, datetime
from pathlib import Path

import sheet_reports as sr

BASE = Path(__file__).resolve().parent
OUTPUT_HTML = BASE / "ceo_cockpit.html"
SHEET_KEY = "Ceo_Cockpit"
SHEET_NAME = "CEO Cockpit"

TRANG_THAI_KE_HOACH = {
    "pending": ("🟡 Chưa bắt đầu", "vang", 0.0),
    "doing": ("🔵 Đang thực hiện", "xanhduong", 0.5),
    "done": ("🟢 Hoàn thành", "xanhla", 1.0),
    "blocked": ("🔴 Đang tắc", "do", 0.0),
}

MAU_CO_CAU = {
    "done": "#3b82f6",
    "pending": "#f59e0b",
    "doing": "#8b5cf6",
    "blocked": "#ef4444",
}


# ================================================================
#  TIỆN ÍCH DÙNG CHUNG
# ================================================================
def _e(value) -> str:
    """Escape HTML an toàn, giữ nguyên tiếng Việt có dấu."""
    return html.escape(str(value if value is not None else ""))


def _cat(text, limit: int) -> str:
    text = str(text or "")
    return text if len(text) <= limit else text[:limit - 1] + "…"


def _fmt_pct(x, dec: int = 1) -> str:
    if x is None:
        return "N/A"
    try:
        return f"{float(x) * 100:.{dec}f}".replace(".", ",") + "%"
    except (TypeError, ValueError):
        return "N/A"


def _fmt_so(x, dec: int = 0) -> str:
    if x is None:
        return "N/A"
    try:
        s = f"{float(x):,.{dec}f}"
    except (TypeError, ValueError):
        return "N/A"
    return s.replace(",", "_").replace(".", ",").replace("_", ".")


def _so_vn(value):
    """Chuyển chuỗi số kiểu Việt Nam ('0,086297', '3,414', '48.3481 USD') -> float."""
    s = str(value or "").strip()
    if not s or s in ("—", "-"):
        return None
    s = s.replace("USD", "").replace("%", "").strip()
    s = re.sub(r"[^\d,.\-]", "", s)
    if not s or s in ("-", ".", ","):
        return None
    if "," in s and "." in s:
        s = s.replace(",", "")
    elif "," in s:
        phan_thap_phan = s.split(",")[-1]
        s = s.replace(",", "") if len(phan_thap_phan) == 3 else s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def _ngay_tu_chuoi(value):
    s = str(value or "").strip()
    if not s:
        return None
    for fmt in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(s[:10], fmt).date()
        except ValueError:
            pass
    return None


def _so_run(run_id: str) -> int:
    m = re.search(r"(\d+)", str(run_id or ""))
    return int(m.group(1)) if m else 0


def _tach_bang(rows, header_key: str = "STT"):
    """Tìm dòng tiêu đề có ô đầu == header_key; trả về (headers, data)."""
    h = None
    for i, r in enumerate(rows or []):
        if r and str(r[0]).strip() == header_key:
            h = i
            break
    if h is None:
        return [], []
    headers = [str(x).strip() if x is not None else "" for x in rows[h]]
    data = [[str(v).strip() if v is not None else "" for v in r]
            for r in rows[h + 1:]
            if r and any(str(v).strip() for v in r)]
    return headers, data


def _bang_tu_dong_dau(rows):
    """Dùng khi dòng đầu tiên của tab chính là tiêu đề cột."""
    if not rows:
        return [], []
    headers = [str(x).strip() if x is not None else "" for x in rows[0]]
    data = [[str(v).strip() if v is not None else "" for v in r]
            for r in rows[1:]
            if r and any(str(v).strip() for v in r)]
    return headers, data


def _cot(headers, *ten):
    for t in ten:
        for i, h in enumerate(headers):
            if h.strip().lower() == t.strip().lower():
                return i
    for t in ten:
        for i, h in enumerate(headers):
            if t.strip().lower() in h.strip().lower():
                return i
    return None


def _val(row, idx):
    if idx is None or idx < 0 or idx >= len(row):
        return ""
    return row[idx]


def _lay_tq(tong_quan: dict, *tu_khoa):
    for k, v in tong_quan.items():
        if all(tk.lower() in k.lower() for tk in tu_khoa):
            return v
    return ""


def _mau_ty_le(ty_le) -> str:
    if ty_le is None:
        return "xam"
    if ty_le >= 0.9:
        return "xanhla"
    if ty_le >= 0.7:
        return "xanhduong"
    if ty_le >= 0.5:
        return "vang"
    return "do"


def _mau_run(run_id: str):
    try:
        import checklist_manager as cm
        palette = cm.RUN_PALETTE
        if palette:
            nums = _so_run(run_id)
            idx = (nums - 1) % len(palette) if nums else 0
            return palette[idx]
    except Exception:
        pass
    return ("D6E5FF", "6D9EF2")


def _chip(text, mau: str = "xam") -> str:
    return f'<span class="chip-tt {_e(mau)}">{_e(text)}</span>'


def _barra(ty_le, mau: str = "xanhduong") -> str:
    pct = 0.0 if ty_le is None else max(0.0, min(1.0, float(ty_le)))
    return (f'<div class="barra"><div class="barra-fill {_e(mau)}" '
            f'style="width:{pct * 100:.1f}%"></div></div>')


def _bang(headers, rows_html) -> str:
    ths = "".join(f"<th>{_e(h)}</th>" for h in headers)
    return (f'<div class="bang-boc"><table class="bang"><thead><tr>{ths}</tr></thead>'
            f'<tbody>{"".join(rows_html)}</tbody></table></div>')


def _the_td(row, idx):
    return row[idx] if idx is not None and idx < len(row) else ""


# ================================================================
#  NẠP NGUỒN DỮ LIỆU
# ================================================================
def _nap_checklist(nguon):
    out = {"items": [], "runs": [], "plan": [], "url": "", "done": 0, "total": 0,
           "doing": 0, "pending": 0, "blocked": 0}
    try:
        import checklist_manager as cm
        cfg = cm.load_config()
        out["url"] = cfg.get("url", "")
        svc = cm.sa_sheets()
        _headers, rows = cm.read_table(svc, cfg["spreadsheet_id"])
        out["items"] = rows

        run_map = {}
        for r in rows:
            rid = r.get("run", "")
            if not rid:
                continue
            g = run_map.setdefault(rid, {
                "run": rid, "task": r.get("task", ""), "ngay": r.get("date", ""),
                "done": 0, "doing": 0, "pending": 0, "blocked": 0, "tong": 0,
            })
            g["tong"] += 1
            st = r.get("status", "pending")
            if st in ("done", "doing", "pending", "blocked"):
                g[st] += 1
            if not g["task"] and r.get("task"):
                g["task"] = r["task"]

        runs = []
        for g in run_map.values():
            pct = (g["done"] / g["tong"]) if g["tong"] else None
            if g["tong"] and g["done"] == g["tong"]:
                tt, mau = "🟢 Hoàn thành", "xanhla"
            elif g["blocked"] > 0:
                tt, mau = "🟠 Cần chú ý", "cam"
            elif g["doing"] > 0:
                tt, mau = "🔵 Đang triển khai", "xanhduong"
            else:
                tt, mau = "🟡 Chờ xử lý", "vang"
            g["pct"] = pct
            g["trang_thai"] = tt
            g["mau_tt"] = mau
            runs.append(g)
        runs.sort(key=lambda x: _so_run(x["run"]), reverse=True)
        out["runs"] = runs
        out["done"] = sum(1 for r in rows if r.get("status") == "done")
        out["total"] = len(rows)
        out["doing"] = sum(1 for r in rows if r.get("status") == "doing")
        out["pending"] = sum(1 for r in rows if r.get("status") == "pending")
        out["blocked"] = sum(1 for r in rows if r.get("status") == "blocked")

        try:
            _ph, plans = cm.read_plan(svc, cfg["spreadsheet_id"])
            out["plan"] = plans
        except Exception:
            out["plan"] = []

        nguon.append({"ten": "Checklist tiến độ", "trang_thai": "OK",
                      "so_dong": len(rows),
                      "ghi_chu": f"{len(runs)} nhiệm vụ · {len(out['plan'])} mốc kế hoạch"})
    except Exception as exc:
        nguon.append({"ten": "Checklist tiến độ", "trang_thai": "Lỗi",
                      "so_dong": 0, "ghi_chu": str(exc)[:160]})
    return out


def _nap_telegram(nguon):
    out = {"tong": None, "song": None, "chet": None,
           "username_chet": None, "khong_ro": None}
    try:
        headers, data = _tach_bang(sr.latest_data("Bao_Cao_Telegram_Alive", "Kết Quả"))
        i_id = _cot(headers, "Telegram ID")
        i_kq = _cot(headers, "Kết quả")
        if data and i_id is not None and i_kq is not None:
            by_id = {}
            for r in data:
                tid = _val(r, i_id)
                if not tid:
                    continue
                by_id.setdefault(tid, []).append(_val(r, i_kq))
            song = chet = user_chet = khong_ro = 0
            for res in by_id.values():
                if "Còn sống" in res:
                    song += 1
                elif "Tài khoản chết" in res:
                    chet += 1
                elif any("Username" in x for x in res):
                    user_chet += 1
                else:
                    khong_ro += 1
            # Dòng không có Telegram ID: phân loại theo kết quả và vẫn cộng
            # vào tổng (không bỏ qua), để khớp dòng tổng hợp của báo cáo.
            khong_kiem_tra = 0
            khong_co_id = 0
            for r in data:
                if _val(r, i_id):
                    continue
                khong_co_id += 1
                kq = _val(r, i_kq)
                if "Còn sống" in kq:
                    song += 1
                elif "Tài khoản chết" in kq:
                    chet += 1
                elif "Username" in kq:
                    user_chet += 1
                else:
                    khong_ro += 1
                    khong_kiem_tra += 1
            tong = len(by_id) + khong_co_id
            out.update({"tong": tong, "song": song, "chet": chet,
                        "username_chet": user_chet, "khong_ro": khong_ro})
            nguon.append({"ten": "Telegram Alive", "trang_thai": "OK",
                          "so_dong": len(data),
                          "ghi_chu": f"{song}/{tong} tài khoản còn sống · "
                                     f"{khong_kiem_tra} chưa kiểm tra được"})
        else:
            nguon.append({"ten": "Telegram Alive", "trang_thai": "Trống",
                          "so_dong": 0, "ghi_chu": "Chưa có dữ liệu"})
    except Exception as exc:
        nguon.append({"ten": "Telegram Alive", "trang_thai": "Lỗi",
                      "so_dong": 0, "ghi_chu": str(exc)[:160]})
    return out


def _nap_session(nguon):
    out = {"tong": None, "hop_le": None, "mat": None}
    try:
        headers, data = _tach_bang(
            sr.latest_data("Bao_Cao_Tong_Hop_Session", "Tong Hop Session"))
        i_tt = _cot(headers, "Trạng thái session")
        if data:
            hop_le = mat = 0
            for r in data:
                tt = _val(r, i_tt).lower()
                if "hiệu lực" in tt:
                    hop_le += 1
                elif "thu hồi" in tt or "không thể" in tt:
                    mat += 1
            out.update({"tong": len(data), "hop_le": hop_le, "mat": mat})
            nguon.append({"ten": "Session Telegram", "trang_thai": "OK",
                          "so_dong": len(data),
                          "ghi_chu": f"{hop_le}/{len(data)} session còn hiệu lực"})
        else:
            nguon.append({"ten": "Session Telegram", "trang_thai": "Trống",
                          "so_dong": 0, "ghi_chu": "Chưa có dữ liệu"})
    except Exception as exc:
        nguon.append({"ten": "Session Telegram", "trang_thai": "Lỗi",
                      "so_dong": 0, "ghi_chu": str(exc)[:160]})
    return out


def _nap_deepseek_gmail(nguon):
    out = {"tong": None, "dang_ky": None, "da_mua": None}
    try:
        headers, data = _tach_bang(
            sr.latest_data("Bao_Cao_DeepSeek_Gmail", "Tổng hợp"))
        i_dk = _cot(headers, "Đã đăng ký DeepSeek?")
        i_mua = _cot(headers, "Đã mua API key?")
        if data:
            dang_ky = sum(1 for r in data if _val(r, i_dk).strip() == "Có")
            da_mua = sum(1 for r in data if _val(r, i_mua).strip() == "Có")
            out.update({"tong": len(data), "dang_ky": dang_ky, "da_mua": da_mua})
            nguon.append({"ten": "DeepSeek Gmail", "trang_thai": "OK",
                          "so_dong": len(data),
                          "ghi_chu": f"{dang_ky}/{len(data)} Gmail đã đăng ký"})
        else:
            nguon.append({"ten": "DeepSeek Gmail", "trang_thai": "Trống",
                          "so_dong": 0, "ghi_chu": "Chưa có dữ liệu"})
    except Exception as exc:
        nguon.append({"ten": "DeepSeek Gmail", "trang_thai": "Lỗi",
                      "so_dong": 0, "ghi_chu": str(exc)[:160]})
    return out


def _nap_youtube(nguon):
    out = {"tong": None, "ok": None, "go": None, "ban_quyen": None}
    try:
        headers, data = _tach_bang(
            sr.latest_data("Bao_Cao_YouTube_Login", "Tổng hợp"))
        i_kl = _cot(headers, "Kết luận")
        if data:
            ok = sum(1 for r in data if _val(r, i_kl).startswith("🟢"))
            go = sum(1 for r in data if "kênh đã bị gỡ" in _val(r, i_kl))
            ban_quyen = sum(1 for r in data if "bản quyền" in _val(r, i_kl))
            out.update({"tong": len(data), "ok": ok, "go": go,
                        "ban_quyen": ban_quyen})
            nguon.append({"ten": "YouTube Login", "trang_thai": "OK",
                          "so_dong": len(data),
                          "ghi_chu": f"{ok}/{len(data)} tài khoản bình thường"})
        else:
            nguon.append({"ten": "YouTube Login", "trang_thai": "Trống",
                          "so_dong": 0, "ghi_chu": "Chưa có dữ liệu"})
    except Exception as exc:
        nguon.append({"ten": "YouTube Login", "trang_thai": "Lỗi",
                      "so_dong": 0, "ghi_chu": str(exc)[:160]})
    return out


def _nap_chi_phi(nguon):
    out = {"tong_quan": {}, "ngay": []}
    try:
        rows = sr.latest_data("Bao_Cao_Chi_Phi_DeepSeek", "Tổng quan")
        tq = {}
        for r in rows:
            if len(r) >= 2:
                k = str(r[0]).strip()
                if k and k != "Chỉ số":
                    tq[k] = str(r[1]).strip()
        out["tong_quan"] = tq

        rows2 = sr.latest_data("Bao_Cao_Chi_Phi_DeepSeek", "Theo ngày")
        headers, data = _bang_tu_dong_dau(rows2)
        i_ngay = _cot(headers, "Ngày")
        i_cp = _cot(headers, "Chi phí")
        i_rq = _cot(headers, "Request")
        i_tr = _cot(headers, "Token cache trúng")
        i_tt = _cot(headers, "Token cache trượt")
        i_ra = _cot(headers, "Token ra")
        i_tk = _cot(headers, "Tổng token")
        i_gc = _cot(headers, "Ghi chú")
        for r in data:
            ngay = _val(r, i_ngay)
            # Bỏ dòng tổng hợp (vd 'TỔNG') — chỉ lấy ngày hợp lệ.
            if not ngay or not _ngay_tu_chuoi(ngay):
                continue
            out["ngay"].append({
                "ngay": ngay,
                "chi_phi": _so_vn(_val(r, i_cp)) or 0.0,
                "request": _so_vn(_val(r, i_rq)) or 0.0,
                "token_trung": _so_vn(_val(r, i_tr)) or 0.0,
                "token_truot": _so_vn(_val(r, i_tt)) or 0.0,
                "token_ra": _so_vn(_val(r, i_ra)) or 0.0,
                "tong_token": _so_vn(_val(r, i_tk)) or 0.0,
                "ghi_chu": _val(r, i_gc),
            })
        if tq or out["ngay"]:
            nguon.append({"ten": "Chi phí API DeepSeek", "trang_thai": "OK",
                          "so_dong": len(out["ngay"]),
                          "ghi_chu": f"{len(out['ngay'])} ngày có số liệu"})
        else:
            nguon.append({"ten": "Chi phí API DeepSeek", "trang_thai": "Trống",
                          "so_dong": 0, "ghi_chu": "Chưa có dữ liệu"})
    except Exception as exc:
        nguon.append({"ten": "Chi phí API DeepSeek", "trang_thai": "Lỗi",
                      "so_dong": 0, "ghi_chu": str(exc)[:160]})
    return out


def _bang_dict(headers, data):
    return [{h: _the_td(r, i) for i, h in enumerate(headers) if h} for r in data]


def _nap_render(nguon):
    out = {"monitors": [], "van_de": [], "ok": None, "tong": None,
           "bo_qua": None, "can_kiem_tra": None, "cap_nhat": ""}
    try:
        headers, data = _bang_tu_dong_dau(
            sr.latest_data("Canh_Bao_Service_Render", "Tổng quan"))
        monitors = _bang_dict(headers, data)
        out["monitors"] = monitors
        out["tong"] = len(monitors)
        out["ok"] = sum(1 for m in monitors
                        if str(m.get("Kết luận", "")).startswith("🟢"))
        out["bo_qua"] = sum(1 for m in monitors
                            if str(m.get("Kết luận", "")).startswith("🔵"))
        out["can_kiem_tra"] = len(monitors) - out["ok"] - out["bo_qua"]
        out["cap_nhat"] = monitors[0].get("Cập nhật lúc", "") if monitors else ""

        headers_vd, data_vd = _bang_tu_dong_dau(
            sr.latest_data("Canh_Bao_Service_Render", "Vấn đề"))
        out["van_de"] = _bang_dict(headers_vd, data_vd)
        if monitors:
            nguon.append({"ten": "Cảnh báo dịch vụ Render", "trang_thai": "OK",
                          "so_dong": len(monitors),
                          "ghi_chu": f"{out['ok']}/{out['tong']} dịch vụ ổn định"})
        else:
            nguon.append({"ten": "Cảnh báo dịch vụ Render", "trang_thai": "Trống",
                          "so_dong": 0, "ghi_chu": "Chưa có dữ liệu"})
    except Exception as exc:
        nguon.append({"ten": "Cảnh báo dịch vụ Render", "trang_thai": "Lỗi",
                      "so_dong": 0, "ghi_chu": str(exc)[:160]})
    return out


def _nap_uptime(nguon):
    out = {"headers": [], "rows": []}
    try:
        headers, data = _bang_tu_dong_dau(
            sr.latest_data("UptimeRobot_Hang_Ngay", "Tổng quan"))
        out["headers"] = headers
        out["rows"] = data
        nguon.append({"ten": "UptimeRobot hằng ngày",
                      "trang_thai": "OK" if data else "Trống",
                      "so_dong": len(data),
                      "ghi_chu": f"{len(data)} monitor" if data else "Chưa có dữ liệu"})
    except Exception as exc:
        nguon.append({"ten": "UptimeRobot hằng ngày", "trang_thai": "Lỗi",
                      "so_dong": 0, "ghi_chu": str(exc)[:160]})
    return out


def _nap_usdt(nguon):
    out = {"headers": [], "rows": []}
    try:
        headers, data = _tach_bang(
            sr.latest_data("Bao_Cao_Giao_Dich_USDT", "Số dư quan sát"))
        out["headers"] = headers
        out["rows"] = data
        nguon.append({"ten": "Giao dịch USDT (số dư quan sát)",
                      "trang_thai": "OK" if data else "Trống",
                      "so_dong": len(data),
                      "ghi_chu": f"{len(data)} dòng" if data else "Chưa có dữ liệu"})
    except Exception as exc:
        nguon.append({"ten": "Giao dịch USDT (số dư quan sát)", "trang_thai": "Lỗi",
                      "so_dong": 0, "ghi_chu": str(exc)[:160]})
    return out


def _nap_registry(nguon):
    out = {"danh_muc": [], "files_count": 0, "drive_url": "",
           "overview_url": "", "sheet_url": ""}
    try:
        reg = sr._load_registry()
        reports = reg.get("reports", {})
        out["files_count"] = len(reg.get("files", {}))
        for key, entry in reports.items():
            if key == SHEET_KEY:
                continue
            out["danh_muc"].append({
                "loai": key,
                "ten": entry.get("name", key),
                "cap_nhat": entry.get("updated", "") or "Chưa rõ",
                "url": entry.get("url", ""),
            })
        out["danh_muc"].sort(
            key=lambda x: _ngay_tu_chuoi(x.get("cap_nhat", "")) or date.min,
            reverse=True)
        cfg = sr._load_config()
        out["drive_url"] = cfg.get("folder_url") or (
            f"https://drive.google.com/drive/folders/{cfg.get('folder_id', '')}"
            if cfg.get("folder_id") else "")
        out["overview_url"] = reports.get("Tong_Quan_Bao_Cao", {}).get("url", "")
        out["sheet_url"] = reports.get(SHEET_KEY, {}).get("url", "")
        nguon.append({"ten": "Danh mục báo cáo (registry)", "trang_thai": "OK",
                      "so_dong": len(out["danh_muc"]),
                      "ghi_chu": f"{out['files_count']} tệp đã chuyển lên Drive"})
    except Exception as exc:
        nguon.append({"ten": "Danh mục báo cáo (registry)", "trang_thai": "Lỗi",
                      "so_dong": 0, "ghi_chu": str(exc)[:160]})
    return out


# ================================================================
#  XÂY MÔ HÌNH DỮ LIỆU
# ================================================================
def xay_mo_hinh():
    nguon = []
    cl = _nap_checklist(nguon)
    tg = _nap_telegram(nguon)
    ss = _nap_session(nguon)
    ds = _nap_deepseek_gmail(nguon)
    yt = _nap_youtube(nguon)
    cp = _nap_chi_phi(nguon)
    rd = _nap_render(nguon)
    up = _nap_uptime(nguon)
    usdt = _nap_usdt(nguon)
    rg = _nap_registry(nguon)

    try:
        from google_accounts import ACCOUNTS
        n_gmail = len(ACCOUNTS)
    except Exception:
        n_gmail = None

    # ---- KPI ----
    kpis = []
    if cl["total"]:
        so_run_xong = sum(1 for g in cl["runs"]
                          if g["tong"] and g["done"] == g["tong"])
        kpis.append({
            "khoa": "tien-do", "ico": "📈", "nhan": "Tiến độ công việc",
            "gia_tri": _fmt_pct(cl["done"] / cl["total"]),
            "badge": f"✅ {cl['done']}/{cl['total']} hạng mục",
            "ghi_chu": f"{so_run_xong}/{len(cl['runs'])} nhiệm vụ hoàn thành 100%",
            "mau": "xanhduong",
        })
    else:
        kpis.append({
            "khoa": "tien-do", "ico": "📈", "nhan": "Tiến độ công việc",
            "gia_tri": "N/A", "badge": "Chưa có dữ liệu",
            "ghi_chu": "", "mau": "xanhduong",
        })

    if rd["tong"]:
        if rd["can_kiem_tra"]:
            badge_dv = f"⚠️ {rd['can_kiem_tra']} cần kiểm tra"
        elif rd["bo_qua"]:
            badge_dv = f"🔵 {rd['bo_qua']} bỏ qua 503"
        else:
            badge_dv = "🟢 Không có cảnh báo"
        kpis.append({
            "khoa": "dich-vu", "ico": "🛡️", "nhan": "Dịch vụ ổn định",
            "gia_tri": _fmt_pct(rd["ok"] / rd["tong"]),
            "badge": badge_dv,
            "ghi_chu": f"{rd['ok']}/{rd['tong']} dịch vụ Render ổn định",
            "mau": "xanhla",
        })
    else:
        kpis.append({
            "khoa": "dich-vu", "ico": "🛡️", "nhan": "Dịch vụ ổn định",
            "gia_tri": "N/A", "badge": "Chưa có dữ liệu",
            "ghi_chu": "", "mau": "xanhla",
        })

    if ss["tong"]:
        kpis.append({
            "khoa": "session", "ico": "🔐", "nhan": "Session Telegram hiệu lực",
            "gia_tri": _fmt_pct(ss["hop_le"] / ss["tong"]),
            "badge": f"🟢 {ss['hop_le']}/{ss['tong']} session",
            "ghi_chu": f"{ss['mat']} session mất / thu hồi",
            "mau": "tim",
        })
    else:
        kpis.append({
            "khoa": "session", "ico": "🔐", "nhan": "Session Telegram hiệu lực",
            "gia_tri": "N/A", "badge": "Chưa có dữ liệu",
            "ghi_chu": "", "mau": "tim",
        })

    if cl["total"]:
        con_lai = cl["total"] - cl["done"]
        kpis.append({
            "khoa": "con-lai", "ico": "⚠️", "nhan": "Hạng mục còn lại",
            "gia_tri": str(con_lai),
            "badge": f"⛔ {cl['blocked']} tắc · ⏳ {cl['doing']} đang làm",
            "ghi_chu": f"{cl['pending']} hạng mục chờ xử lý",
            "mau": "cam",
        })
    else:
        kpis.append({
            "khoa": "con-lai", "ico": "⚠️", "nhan": "Hạng mục còn lại",
            "gia_tri": "N/A", "badge": "Chưa có dữ liệu",
            "ghi_chu": "", "mau": "cam",
        })

    # ---- Cơ cấu trạng thái ----
    co_cau = [
        {"nhan": "Hoàn thành", "gia_tri": cl["done"], "mau": MAU_CO_CAU["done"]},
        {"nhan": "Chờ xử lý", "gia_tri": cl["pending"], "mau": MAU_CO_CAU["pending"]},
        {"nhan": "Đang làm", "gia_tri": cl["doing"], "mau": MAU_CO_CAU["doing"]},
        {"nhan": "Tắc", "gia_tri": cl["blocked"], "mau": MAU_CO_CAU["blocked"]},
    ]

    # ---- Sức khỏe vận hành ----
    suc_khoe = []
    if rd["tong"]:
        ty_le = rd["ok"] / rd["tong"]
        suc_khoe.append({"nhan": "Dịch vụ & hạ tầng Render", "ty_le": ty_le,
                         "dat": rd["ok"], "tong": rd["tong"], "mau": _mau_ty_le(ty_le),
                         "mo_ta": f"{rd['ok']}/{rd['tong']} dịch vụ ổn định"})
    if ss["tong"]:
        ty_le = ss["hop_le"] / ss["tong"]
        suc_khoe.append({"nhan": "Session Telegram hiệu lực", "ty_le": ty_le,
                         "dat": ss["hop_le"], "tong": ss["tong"], "mau": _mau_ty_le(ty_le),
                         "mo_ta": f"{ss['hop_le']}/{ss['tong']} session còn hiệu lực"})
    if yt["tong"]:
        ty_le = yt["ok"] / yt["tong"]
        suc_khoe.append({"nhan": "Tài khoản YouTube bình thường", "ty_le": ty_le,
                         "dat": yt["ok"], "tong": yt["tong"], "mau": _mau_ty_le(ty_le),
                         "mo_ta": f"{yt['ok']}/{yt['tong']} tài khoản · {yt['go']} kênh bị gỡ"})
    if tg["tong"]:
        ty_le = tg["song"] / tg["tong"]
        suc_khoe.append({"nhan": "Telegram còn sống", "ty_le": ty_le,
                         "dat": tg["song"], "tong": tg["tong"], "mau": _mau_ty_le(ty_le),
                         "mo_ta": f"{tg['song']}/{tg['tong']} tài khoản · {tg['khong_ro']} chưa rõ"})
    if cl["total"]:
        ty_le = cl["done"] / cl["total"]
        suc_khoe.append({"nhan": "Checklist hoàn thành", "ty_le": ty_le,
                         "dat": cl["done"], "tong": cl["total"], "mau": _mau_ty_le(ty_le),
                         "mo_ta": f"{cl['done']}/{cl['total']} hạng mục"})

    if not suc_khoe:
        badge_sk = {"nhan": "N/A — chưa có dữ liệu", "mau": "xam"}
    elif any(x["ty_le"] < 0.5 for x in suc_khoe):
        badge_sk = {"nhan": "🔴 Rủi ro", "mau": "do"}
    elif any(x["ty_le"] < 0.9 for x in suc_khoe):
        badge_sk = {"nhan": "🟡 Cần chú ý", "mau": "vang"}
    else:
        badge_sk = {"nhan": "🟢 Ổn định", "mau": "xanhla"}

    # ---- Top nhiệm vụ trọng điểm ----
    chua_xong = [g for g in cl["runs"] if g["tong"] and g["done"] < g["tong"]]
    chua_xong.sort(key=lambda g: (
        0 if g["blocked"] else 1 if g["doing"] else 2,
        g["pct"] if g["pct"] is not None else 0,
    ))
    top_cong_viec = chua_xong[:6]

    # ---- Kế hoạch chiến lược ----
    ke_hoach = []
    for p in cl["plan"]:
        st = p.get("status", "pending")
        nhan_tt, mau_tt, pct = TRANG_THAI_KE_HOACH.get(
            st, TRANG_THAI_KE_HOACH["pending"])
        ke_hoach.append({
            "moc": p.get("milestone", ""),
            "muc_tieu": p.get("goal", ""),
            "viec_chinh": p.get("tasks", ""),
            "ket_qua": p.get("result", ""),
            "han": p.get("due", ""),
            "trang_thai": nhan_tt,
            "mau": mau_tt,
            "pct": pct,
            "ghi_chu": p.get("note", ""),
        })

    # ---- Ngoại lệ vận hành ----
    ngoai_le = []
    for v in rd["van_de"]:
        ngoai_le.append({
            "muc_do": v.get("Mức độ", "") or "🟡 Cần kiểm tra",
            "nguon": "Dịch vụ Render",
            "doi_tuong": v.get("Monitor", ""),
            "van_de": v.get("Vấn đề", ""),
            "goi_y": v.get("Gợi ý xử lý", "") or "—",
            "link": v.get("URL", ""),
        })
    for r in cl["items"]:
        if r.get("status") == "blocked":
            ngoai_le.append({
                "muc_do": "🔴 Tắc",
                "nguon": "Checklist",
                "doi_tuong": f"{r.get('run', '')} · mục {r.get('item_no', '')}",
                "van_de": r.get("item", ""),
                "goi_y": r.get("note", "") or "Mở khóa hạng mục rồi cập nhật trạng thái.",
                "link": cl["url"],
            })

    # ---- Dữ liệu cho bộ lọc ngày phía trình duyệt ----
    theo_ngay = {}
    for r in cl["items"]:
        ngay = str(r.get("date", "")).strip()
        d = theo_ngay.setdefault(
            ngay, {"done": 0, "doing": 0, "pending": 0, "blocked": 0, "tong": 0})
        d["tong"] += 1
        st = r.get("status", "pending")
        if st in d:
            d[st] += 1
    du_lieu = {
        "theoNgay": theo_ngay,
        "chiPhi": [{"ngay": x["ngay"], "chiPhi": x["chi_phi"],
                    "request": x["request"], "token": x["tong_token"]}
                   for x in cp["ngay"]],
        "runs": [{"run": g["run"], "ngay": g["ngay"]} for g in cl["runs"]],
    }

    # ---- Khoảng ngày mặc định ----
    ngay_list = []
    for x in cp["ngay"]:
        d = _ngay_tu_chuoi(x["ngay"])
        if d:
            ngay_list.append(d)
    for r in cl["items"]:
        d = _ngay_tu_chuoi(r.get("date", ""))
        if d:
            ngay_list.append(d)
    all_co_ngay = (
        bool(cl["items"])
        and all(_ngay_tu_chuoi(r.get("date", "")) for r in cl["items"])
        and all(_ngay_tu_chuoi(x["ngay"]) for x in cp["ngay"])
    )
    if ngay_list and all_co_ngay:
        tu_ngay = min(ngay_list).strftime("%d/%m/%Y")
        den_ngay = max(ngay_list).strftime("%d/%m/%Y")
    else:
        tu_ngay = den_ngay = ""

    return {
        "cap_nhat": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
        "nguon": nguon,
        "kpi": kpis,
        "chi_phi_tong_quan": cp["tong_quan"],
        "chi_phi_ngay": cp["ngay"],
        "co_cau": co_cau,
        "suc_khoe": suc_khoe,
        "badge_suc_khoe": badge_sk,
        "top_cong_viec": top_cong_viec,
        "ke_hoach": ke_hoach,
        "ngoai_le": ngoai_le,
        "monitors": rd["monitors"],
        "render_cap_nhat": rd["cap_nhat"],
        "render_ok": rd["ok"], "render_tong": rd["tong"],
        "render_bo_qua": rd["bo_qua"], "render_can_kiem_tra": rd["can_kiem_tra"],
        "uptime_headers": up["headers"], "uptime_rows": up["rows"],
        "usdt_headers": usdt["headers"], "usdt_rows": usdt["rows"],
        "telegram": tg, "session": ss, "deepseek_gmail": ds, "youtube": yt,
        "runs": cl["runs"], "cl_done": cl["done"], "cl_total": cl["total"],
        "cl_doing": cl["doing"], "cl_pending": cl["pending"],
        "cl_blocked": cl["blocked"],
        "checklist_url": cl["url"], "drive_url": rg["drive_url"],
        "overview_url": rg["overview_url"], "sheet_url": rg["sheet_url"],
        "danh_muc": rg["danh_muc"], "files_count": rg["files_count"],
        "n_gmail": n_gmail,
        "tu_ngay": tu_ngay, "den_ngay": den_ngay,
        "du_lieu": du_lieu,
    }


# ================================================================
#  CSS + JS CỦA TRANG HTML
# ================================================================
_CSS = r"""
:root{
  --nen:#f4f6fb; --trang:#ffffff; --chu:#111827; --chu-nhat:#6b7280;
  --vien:#e5e7eb; --bong:0 4px 18px rgba(15,23,42,.06);
  --xanhduong:#3b82f6; --xanhla:#22c55e; --tim:#8b5cf6;
  --cam:#f59e0b; --do:#ef4444; --vang:#eab308;
}
*{box-sizing:border-box}
html{scroll-behavior:smooth}
body{margin:0;background:var(--nen);color:var(--chu);
  font-family:"Segoe UI",system-ui,-apple-system,Arial,sans-serif;font-size:14px;line-height:1.45}
a{color:#2563eb;text-decoration:none}
a:hover{text-decoration:underline}
.na{padding:18px;color:#6b7280;font-size:13px;text-align:center}

/* ---------- Sidebar ---------- */
.sidebar{position:fixed;inset:0 auto 0 0;width:236px;background:var(--trang);
  border-right:1px solid var(--vien);overflow-y:auto;padding:16px 12px;z-index:30}
.logo{display:flex;align-items:center;gap:10px;padding:4px 8px 14px}
.logo-ico{width:34px;height:34px;border-radius:10px;display:flex;align-items:center;
  justify-content:center;background:linear-gradient(135deg,#4f7cff,#8b5cf6);color:#fff;font-size:17px}
.logo b{display:block;font-size:13.5px}
.logo small{display:block;color:var(--chu-nhat);font-size:10.5px;margin-top:1px}
.nav-title{font-size:10.5px;letter-spacing:.8px;color:#9ca3af;text-transform:uppercase;
  margin:14px 10px 6px;font-weight:600}
.nav-item{display:flex;align-items:center;gap:8px;padding:9px 11px;border-radius:10px;
  color:#374151;font-size:13px;margin-bottom:2px}
.nav-item:hover{background:#f3f4f6;text-decoration:none}
.nav-item.active{background:#eef2f7;color:#111827;font-weight:600}
.nav-badge{margin-left:auto;background:#fee2e2;color:#b91c1c;border-radius:999px;
  font-size:10px;font-weight:700;padding:1px 7px}
.nav-sep{height:1px;background:var(--vien);margin:12px 8px}

/* ---------- Topbar ---------- */
.topbar{position:sticky;top:0;z-index:20;display:flex;align-items:center;gap:14px;
  height:56px;margin-left:236px;padding:0 24px;background:rgba(255,255,255,.92);
  backdrop-filter:blur(6px);border-bottom:1px solid var(--vien)}
.tim-kiem{display:flex;align-items:center;gap:8px;flex:0 1 380px;background:#f3f4f6;
  border:1px solid #e5e7eb;border-radius:999px;padding:7px 14px;color:#6b7280;font-size:12.5px}
.tim-kiem input{border:0;background:transparent;outline:none;width:100%;
  font-size:12.5px;color:#111827;font-family:inherit}
.topbar-phai{margin-left:auto;display:flex;align-items:center;gap:12px;color:var(--chu-nhat);font-size:11.5px}
.avatar{width:32px;height:32px;border-radius:50%;display:flex;align-items:center;
  justify-content:center;background:linear-gradient(135deg,#f472b6,#a855f7);color:#fff;
  font-size:10.5px;font-weight:700}

/* ---------- Main ---------- */
.main{margin-left:236px;padding:20px 24px 40px}
.tieu-de-trang{display:flex;justify-content:space-between;align-items:flex-end;
  gap:14px;flex-wrap:wrap}
.tieu-de-trang h1{margin:0 0 3px;font-size:24px;letter-spacing:-.1px}
.mo-ta{margin:0;font-size:12.5px;color:var(--chu-nhat)}
.loc-ngay{display:flex;align-items:center;gap:8px;flex-wrap:wrap;background:var(--trang);
  border:1px solid var(--vien);border-radius:12px;padding:8px 10px;box-shadow:0 1px 2px rgba(15,23,42,.03)}
.loc-ngay label{display:flex;align-items:center;gap:6px;font-size:11.5px;color:#6b7280}
.loc-ngay input{width:92px;padding:6px 8px;border:1px solid #d1d5db;border-radius:8px;
  font-size:12px;font-family:inherit;color:#111827}
.nut-ap-dung{background:#111827;color:#fff;border:0;border-radius:8px;padding:7px 14px;
  font-size:12px;font-weight:600;cursor:pointer;font-family:inherit}
.nut-ap-dung:hover{background:#000}
.nut-xoa-loc{background:transparent;border:1px solid #d1d5db;border-radius:8px;
  padding:7px 10px;font-size:12px;color:#374151;cursor:pointer;font-family:inherit}
.nut-xoa-loc:hover{background:#f9fafb}

.thanh-tab{display:flex;gap:3px;flex-wrap:wrap;margin:14px 0 4px}
.tab-link{padding:8px 12px;border-radius:8px;font-size:12.5px;color:#4b5563}
.tab-link:hover{background:#eef2f7;text-decoration:none}
.tab-link.active{background:#e3e8ef;color:#111827;font-weight:600}
.nhac-loc{font-size:11.5px;color:var(--chu-nhat);margin-bottom:10px}

.chao{display:flex;justify-content:space-between;align-items:center;gap:18px;
  flex-wrap:wrap;margin:6px 0 4px}
.chao h2{margin:0 0 4px;font-size:20px}
.chao p{margin:0;color:var(--chu-nhat);font-size:12.5px}
.chips{display:flex;gap:8px;flex-wrap:wrap}
.chip{display:inline-flex;align-items:center;gap:6px;background:var(--trang);
  border:1px solid var(--vien);border-radius:999px;padding:6px 12px;
  font-size:11.5px;color:#374151;box-shadow:0 1px 2px rgba(15,23,42,.03)}

/* ---------- KPI cards ---------- */
.kpi-grid{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:16px;margin:16px 0 18px}
.kpi-card{border-radius:18px;padding:16px 18px;color:#fff;position:relative;
  overflow:hidden;box-shadow:0 10px 24px rgba(15,23,42,.12);min-height:138px}
.kpi-xanhduong{background:linear-gradient(135deg,#4f7cff 0%,#8b5cf6 100%)}
.kpi-xanhla{background:linear-gradient(135deg,#22c55e 0%,#16a34a 100%)}
.kpi-tim{background:linear-gradient(135deg,#8b5cf6 0%,#a855f7 100%)}
.kpi-cam{background:linear-gradient(135deg,#fb923c 0%,#f59e0b 100%)}
.kpi-dau{display:flex;justify-content:space-between;gap:8px;position:relative}
.kpi-nhan{font-size:12.5px;opacity:.94;display:flex;align-items:center;gap:6px}
.kpi-value{font-size:30px;font-weight:800;letter-spacing:-.5px;margin:8px 0 6px;line-height:1}
.kpi-badge{display:inline-block;background:rgba(255,255,255,.22);padding:3px 8px;
  border-radius:999px;font-size:11px;font-weight:600;white-space:nowrap}
.kpi-chan{font-size:11px;opacity:.88;margin-top:10px}
.kpi-spark{width:78px;height:40px;margin-top:14px;opacity:.85;flex:none}

/* ---------- Bố cục card ---------- */
.luoi-3{display:grid;grid-template-columns:1.75fr 1fr 1fr;gap:16px;margin-bottom:16px}
.luoi-2{display:grid;grid-template-columns:1fr 1fr;gap:16px;margin-bottom:16px}
.luoi-so{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:12px;margin-bottom:16px}
.the{background:var(--trang);border:1px solid var(--vien);border-radius:16px;
  padding:16px 18px;box-shadow:var(--bong)}
.panel-dau{display:flex;justify-content:space-between;align-items:flex-start;
  gap:10px;margin-bottom:10px}
.panel-dau h3{margin:0;font-size:14.5px;font-weight:700}
.panel-phu{margin:3px 0 0;font-size:11.5px;color:var(--chu-nhat)}
.panel-dau > a{font-size:12px;white-space:nowrap}

.so-card{padding:14px 16px}
.so-nhan{font-size:11px;color:var(--chu-nhat);text-transform:uppercase;letter-spacing:.4px}
.so-gt{font-size:22px;font-weight:800;margin:5px 0 3px}
.so-phu{font-size:11px;color:var(--chu-nhat)}

/* ---------- Thanh tiến độ ---------- */
.barra{height:8px;background:#eef2f7;border-radius:999px;overflow:hidden;flex:1;min-width:50px}
.barra-fill{height:100%;border-radius:999px;background:#3b82f6}
.barra-fill.xanhla{background:#22c55e}
.barra-fill.xanhduong{background:#3b82f6}
.barra-fill.tim{background:#8b5cf6}
.barra-fill.cam{background:#f59e0b}
.barra-fill.vang{background:#eab308}
.barra-fill.do{background:#ef4444}
.barra-fill.xam{background:#9ca3af}
.tiendo-o{display:flex;align-items:center;gap:8px}
.tiendo-o .barra{width:70px;flex:none}
.tiendo-o span{font-size:11.5px;color:#374151;min-width:42px;text-align:right}

/* ---------- Chips trạng thái ---------- */
.chip-tt{display:inline-flex;align-items:center;gap:3px;padding:3px 9px;border-radius:999px;
  font-size:11px;font-weight:600;white-space:nowrap}
.chip-tt.xanhla{background:#dcfce7;color:#166534}
.chip-tt.xanhduong{background:#dbeafe;color:#1d4ed8}
.chip-tt.tim{background:#ede9fe;color:#6d28d9}
.chip-tt.vang{background:#fef9c3;color:#854d0e}
.chip-tt.cam{background:#ffedd5;color:#c2410c}
.chip-tt.do{background:#fee2e2;color:#b91c1c}
.chip-tt.xam{background:#f3f4f6;color:#4b5563}
.chip-run{display:inline-block;padding:2px 8px;border-radius:999px;border:1px solid;
  font-size:11px;font-weight:600;color:#1f2937}

/* ---------- Bảng ---------- */
.bang-boc{overflow:auto;max-height:560px}
.bang{width:100%;border-collapse:collapse;font-size:12.5px}
.bang th{text-align:left;font-size:11px;color:var(--chu-nhat);font-weight:600;
  padding:8px 8px;border-bottom:1px solid #e5e7eb;white-space:nowrap;
  position:sticky;top:0;background:#fff;z-index:1}
.bang td{padding:9px 8px;border-bottom:1px solid #f1f5f9;vertical-align:middle}
.bang tbody tr:hover{background:#f9fafb}
.bang-gon td{padding:8px 6px}
.ten-viec{font-weight:600;max-width:230px}
.phu{font-size:11px;color:var(--chu-nhat);margin-top:2px}

/* ---------- Biểu đồ ---------- */
.chart{width:100%;height:auto;display:block}
.chart-legend{display:flex;gap:14px;align-items:center;flex-wrap:wrap;
  font-size:11.5px;color:var(--chu-nhat);margin-bottom:4px}
.cham{display:inline-block;width:8px;height:8px;border-radius:50%;margin-right:5px}
.chart-tong{margin-left:auto;font-weight:600;color:#374151}

/* ---------- Donut ---------- */
.donut-wrap{display:flex;align-items:center;gap:18px;flex-wrap:wrap}
.donut{width:150px;height:150px;flex:none}
.donut-legend{list-style:none;margin:0;padding:0;font-size:12px;flex:1;min-width:140px}
.donut-legend li{display:flex;align-items:center;gap:8px;margin:7px 0}
.donut-ten{flex:1}
.donut-legend b{font-weight:700}
.donut-legend small{color:var(--chu-nhat);min-width:34px;text-align:right}

/* ---------- Sức khỏe ---------- */
.sk-list{display:flex;flex-direction:column;gap:12px}
.sk-row{display:flex;gap:10px;align-items:flex-start}
.sk-ico{font-size:15px;width:20px;text-align:center;flex:none;margin-top:1px}
.sk-giua{flex:1;min-width:0}
.sk-top{display:flex;justify-content:space-between;gap:10px;font-size:12px;margin-bottom:5px}
.sk-top b{font-weight:700}
.sk-giua small{display:block;color:var(--chu-nhat);font-size:10.5px;margin-top:4px}

/* ---------- Tab panel ---------- */
.tab-panel{display:none}
.tab-panel.active{display:block}
.tieu-de-muc{margin:8px 0 14px}
.tieu-de-muc h2{margin:0 0 4px;font-size:19px}
.tieu-de-muc p{margin:0;color:var(--chu-nhat);font-size:12.5px}
.khoi-cach{margin-bottom:16px}

/* ---------- Footer ---------- */
.chan-trang{margin-top:24px;border-top:1px solid var(--vien);padding-top:12px;
  display:flex;justify-content:space-between;gap:10px;flex-wrap:wrap;
  font-size:11.5px;color:var(--chu-nhat)}

/* ---------- Responsive ---------- */
@media (max-width:1200px){
  .luoi-3{grid-template-columns:1fr 1fr}
  .luoi-3 > .the:first-child{grid-column:1 / -1}
}
@media (max-width:900px){
  .sidebar{display:none}
  .main{margin-left:0;padding:16px 14px 32px}
  .topbar{margin-left:0;padding:0 14px}
  .kpi-grid{grid-template-columns:repeat(2,minmax(0,1fr))}
  .luoi-3,.luoi-2{grid-template-columns:1fr}
  .luoi-3 > .the:first-child{grid-column:auto}
}
@media (max-width:560px){
  .kpi-grid{grid-template-columns:1fr}
  .tim-kiem{display:none}
  .topbar-phai .cap-nhat-txt{display:none}
}
@media print{
  .sidebar,.topbar,.loc-ngay,.thanh-tab{display:none}
  .main{margin:0;padding:0}
  .tab-panel{display:block !important}
  .bang-boc{max-height:none;overflow:visible}
}
"""

_JS = r"""
const DU_LIEU = __DU_LIEU__;
const NS_SVG = "http://www.w3.org/2000/svg";

function _parseNgay(s) {
  s = String(s || "").trim();
  let m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return new Date(+m[3], +m[2] - 1, +m[1]);
  m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  return null;
}

function _fmtNgay(d) {
  if (!d) return "";
  const dd = String(d.getDate()).padStart(2, "0");
  const mm = String(d.getMonth() + 1).padStart(2, "0");
  return dd + "/" + mm + "/" + d.getFullYear();
}

function _fmtPctJs(x) {
  if (x === null || x === undefined || isNaN(x)) return "N/A";
  return (x * 100).toFixed(1).replace(".", ",") + "%";
}

let BO_LOC = { tu: null, den: null, active: false };

function _trongKhoang(ngayStr) {
  if (!BO_LOC.active) return true;
  const d = _parseNgay(ngayStr);
  if (!d) return false;
  if (BO_LOC.tu && d < BO_LOC.tu) return false;
  if (BO_LOC.den && d > BO_LOC.den) return false;
  return true;
}

function _veBieuDoChiPhi(rows) {
  const svg = document.getElementById("chartChiPhi");
  if (!svg) return;
  while (svg.firstChild) svg.removeChild(svg.firstChild);

  function el(tag, attrs, text) {
    const n = document.createElementNS(NS_SVG, tag);
    if (attrs) {
      Object.keys(attrs).forEach(function (k) { n.setAttribute(k, attrs[k]); });
    }
    if (text !== undefined && text !== null) n.textContent = text;
    svg.appendChild(n);
    return n;
  }

  if (!rows || !rows.length) {
    el("text", { x: 325, y: 115, "text-anchor": "middle", "font-size": "13", fill: "#9ca3af" },
       "N/A — chưa có dữ liệu chi phí trong khoảng");
    return;
  }

  const W = 650, H = 230, L = 50, R = 48, T = 18, B = 34;
  const pw = W - L - R, ph = H - T - B;
  let maxChi = 0, maxReq = 0;
  rows.forEach(function (r) {
    maxChi = Math.max(maxChi, +r.chiPhi || 0);
    maxReq = Math.max(maxReq, +r.request || 0);
  });
  if (maxChi <= 0) maxChi = 1;
  if (maxReq <= 0) maxReq = 1;

  for (let i = 0; i <= 4; i++) {
    const y = T + (ph * i) / 4;
    el("line", { x1: L, y1: y, x2: W - R, y2: y, stroke: "#eef2f7", "stroke-width": "1" });
    el("text", { x: L - 6, y: y + 4, "text-anchor": "end", "font-size": "10", fill: "#9ca3af" },
       "$" + (maxChi * (1 - i / 4)).toFixed(2));
    el("text", { x: W - R + 6, y: y + 4, "text-anchor": "start", "font-size": "10", fill: "#9ca3af" },
       String(Math.round(maxReq * (1 - i / 4))));
  }
  el("text", { x: L, y: 10, "font-size": "9.5", fill: "#9ca3af" }, "Chi phí (USD)");
  el("text", { x: W - R, y: 10, "text-anchor": "end", "font-size": "9.5", fill: "#9ca3af" }, "Request");

  const step = pw / rows.length;
  const bw = Math.max(4, Math.min(22, step * 0.55));
  const pts = [];
  rows.forEach(function (r, i) {
    const cx = L + step * i + step / 2;
    const cp = +r.chiPhi || 0;
    const h = Math.max((cp / maxChi) * ph, 1);
    const rect = el("rect", {
      x: (cx - bw / 2).toFixed(1),
      y: (T + ph - h).toFixed(1),
      width: bw.toFixed(1),
      height: h.toFixed(1),
      rx: "3",
      fill: "#6366f1",
      opacity: "0.85"
    });
    const title = document.createElementNS(NS_SVG, "title");
    title.textContent = r.ngay + " · $" + cp.toFixed(4) + " · " + (r.request || 0) + " request";
    rect.appendChild(title);
    const cy = T + ph - ((+r.request || 0) / maxReq) * ph;
    pts.push([cx, cy]);
    if (rows.length <= 16 || i % 2 === 0 || i === rows.length - 1) {
      el("text", {
        x: cx.toFixed(1), y: H - 10, "text-anchor": "middle", "font-size": "10", fill: "#6b7280"
      }, String(r.ngay || "").slice(0, 5));
    }
  });
  if (pts.length > 1) {
    el("polyline", {
      points: pts.map(function (p) { return p[0].toFixed(1) + "," + p[1].toFixed(1); }).join(" "),
      fill: "none", stroke: "#22c55e", "stroke-width": "2",
      "stroke-linejoin": "round", "stroke-linecap": "round"
    });
  }
  pts.forEach(function (p) {
    el("circle", {
      cx: p[0].toFixed(1), cy: p[1].toFixed(1), r: "3",
      fill: "#ffffff", stroke: "#22c55e", "stroke-width": "2"
    });
  });
}

function _capNhatBang() {
  const o = document.getElementById("oTimKiem");
  const q = (o ? o.value : "").toLowerCase().trim();
  document.querySelectorAll("tr.tim-duoc").forEach(function (tr) {
    const coNgay = tr.hasAttribute("data-ngay");
    const ngayOk = !coNgay || _trongKhoang(tr.getAttribute("data-ngay"));
    const timOk = !q || tr.textContent.toLowerCase().indexOf(q) >= 0;
    tr.style.display = (ngayOk && timOk) ? "" : "none";
  });
}

function _capNhatTheoLoc() {
  const nhac = document.getElementById("nhacLoc");
  if (nhac) {
    if (BO_LOC.active) {
      const tu = BO_LOC.tu ? _fmtNgay(BO_LOC.tu) : "…";
      const den = BO_LOC.den ? _fmtNgay(BO_LOC.den) : "…";
      nhac.textContent = "Đang lọc: " + tu + " → " + den;
    } else {
      nhac.textContent = "Đang xem toàn bộ dữ liệu";
    }
  }

  const tn = (DU_LIEU && DU_LIEU.theoNgay) ? DU_LIEU.theoNgay : {};
  let done = 0, tong = 0, doing = 0, blocked = 0, pending = 0, coDuLieu = false;
  Object.keys(tn).forEach(function (ngay) {
    if (_trongKhoang(ngay)) {
      const v = tn[ngay];
      done += v.done || 0;
      doing += v.doing || 0;
      blocked += v.blocked || 0;
      pending += v.pending || 0;
      tong += v.tong || 0;
      coDuLieu = true;
    }
  });

  const gtTd = document.getElementById("gt-tien-do");
  const bdTd = document.getElementById("bd-tien-do");
  if (gtTd) {
    if (!coDuLieu || tong === 0) {
      gtTd.textContent = "N/A";
      if (bdTd) bdTd.textContent = "Chưa có dữ liệu trong khoảng";
    } else {
      gtTd.textContent = _fmtPctJs(done / tong);
      if (bdTd) bdTd.textContent = "✅ " + done + "/" + tong + " hạng mục";
    }
  }

  const gtCl = document.getElementById("gt-con-lai");
  const bdCl = document.getElementById("bd-con-lai");
  if (gtCl) {
    if (!coDuLieu || tong === 0) {
      gtCl.textContent = "N/A";
      if (bdCl) bdCl.textContent = "Chưa có dữ liệu trong khoảng";
    } else {
      gtCl.textContent = String(tong - done);
      if (bdCl) bdCl.textContent = "⛔ " + blocked + " tắc · ⏳ " + doing + " đang làm";
    }
  }

  const rows = [];
  ((DU_LIEU && DU_LIEU.chiPhi) ? DU_LIEU.chiPhi : []).forEach(function (r) {
    if (_trongKhoang(r.ngay)) rows.push(r);
  });
  _veBieuDoChiPhi(rows);

  const tomTat = document.getElementById("tongChiPhiKhoang");
  if (tomTat) {
    if (!rows.length) {
      tomTat.textContent = "N/A — không có dữ liệu chi phí trong khoảng";
    } else {
      let s = 0;
      rows.forEach(function (r) { s += +r.chiPhi || 0; });
      tomTat.textContent = "Tổng chi phí trong khoảng: $" + s.toFixed(2);
    }
  }

  _capNhatBang();
}

function apDungLoc(ev) {
  if (ev) ev.preventDefault();
  const tuEl = document.getElementById("tuNgay");
  const denEl = document.getElementById("denNgay");
  const tuStr = (tuEl ? tuEl.value : "").trim();
  const denStr = (denEl ? denEl.value : "").trim();
  const tu = _parseNgay(tuStr);
  const den = _parseNgay(denStr);
  if (tuStr && !tu) {
    alert("Từ ngày không đúng định dạng dd/mm/yyyy.");
    return false;
  }
  if (denStr && !den) {
    alert("Đến ngày không đúng định dạng dd/mm/yyyy.");
    return false;
  }
  if (tu && den && tu > den) {
    alert("Từ ngày phải nhỏ hơn hoặc bằng Đến ngày.");
    return false;
  }
  BO_LOC = { tu: tu, den: den, active: !!(tu || den) };
  _capNhatTheoLoc();
  return false;
}

function xoaLoc() {
  const tuEl = document.getElementById("tuNgay");
  const denEl = document.getElementById("denNgay");
  if (tuEl) tuEl.value = "";
  if (denEl) denEl.value = "";
  BO_LOC = { tu: null, den: null, active: false };
  _capNhatTheoLoc();
}

function moTab(id, ev) {
  if (ev) ev.preventDefault();
  document.querySelectorAll(".tab-panel").forEach(function (p) {
    p.classList.toggle("active", p.id === id);
  });
  document.querySelectorAll("[data-tab]").forEach(function (a) {
    a.classList.toggle("active", a.getAttribute("data-tab") === id);
  });
  window.scrollTo({ top: 0, behavior: "smooth" });
  return false;
}

(function khoiTao() {
  const tuEl = document.getElementById("tuNgay");
  const denEl = document.getElementById("denNgay");
  const tu = _parseNgay(tuEl ? tuEl.value : "");
  const den = _parseNgay(denEl ? denEl.value : "");
  BO_LOC = { tu: tu, den: den, active: !!(tu || den) };
  _capNhatTheoLoc();
  const oTim = document.getElementById("oTimKiem");
  if (oTim) oTim.addEventListener("input", _capNhatBang);
})();
"""


# ================================================================
#  RENDER HTML
# ================================================================
def _kpi_html(kpis):
    pieces = []
    for k in kpis:
        khoa = k["khoa"]
        pieces.append(
            f'<div class="kpi-card kpi-{_e(k["mau"])}" id="kpi-{_e(khoa)}">'
            f'<div class="kpi-dau"><div>'
            f'<div class="kpi-nhan"><span>{k.get("ico", "")}</span> {_e(k["nhan"])}</div>'
            f'<div class="kpi-value" id="gt-{_e(khoa)}">{_e(k["gia_tri"])}</div>'
            f'<div class="kpi-badge" id="bd-{_e(khoa)}">{_e(k["badge"])}</div>'
            f'</div>'
            f'<svg class="kpi-spark" viewBox="0 0 120 60" aria-hidden="true">'
            f'<path d="M0,48 C15,42 22,52 35,40 C48,28 58,44 72,28 C86,14 98,24 120,8" '
            f'fill="none" stroke="rgba(255,255,255,.5)" stroke-width="2.5" stroke-linecap="round"/>'
            f'</svg></div>'
            f'<div class="kpi-chan">{_e(k.get("ghi_chu", ""))}</div>'
            f'</div>')
    return "".join(pieces)


def _donut_html(co_cau):
    tong = sum((x["gia_tri"] or 0) for x in co_cau)
    if tong <= 0:
        return '<div class="na">N/A — chưa có dữ liệu hạng mục</div>', ""
    r = 54.0
    cx = cy = 76.0
    start = 0.0
    paths = []
    for x in co_cau:
        v = x["gia_tri"] or 0
        if v <= 0:
            continue
        frac = v / tong
        f = min(frac, 0.9999)
        a0 = -math.pi / 2 + 2 * math.pi * start
        a1 = a0 + 2 * math.pi * f
        x0, y0 = cx + r * math.cos(a0), cy + r * math.sin(a0)
        x1, y1 = cx + r * math.cos(a1), cy + r * math.sin(a1)
        large = 1 if f > 0.5 else 0
        d = f"M {x0:.2f} {y0:.2f} A {r:.1f} {r:.1f} 0 {large} 1 {x1:.2f} {y1:.2f}"
        paths.append(
            f'<path d="{d}" fill="none" stroke="{_e(x["mau"])}" stroke-width="22">'
            f'<title>{_e(x["nhan"])}: {v} ({_fmt_pct(frac)})</title></path>')
        start += frac
    svg = (
        '<svg class="donut" viewBox="0 0 152 152" role="img" '
        'aria-label="Cơ cấu trạng thái hạng mục">'
        + "".join(paths)
        + '<circle cx="76" cy="76" r="34" fill="#ffffff"/>'
        + f'<text x="76" y="72" text-anchor="middle" font-size="19" '
          f'font-weight="800" fill="#111827">{tong}</text>'
        + '<text x="76" y="88" text-anchor="middle" font-size="9.5" '
          'fill="#6b7280">hạng mục</text>'
        + '</svg>')
    legend = []
    for x in co_cau:
        v = x["gia_tri"] or 0
        frac = (v / tong) if tong else 0
        legend.append(
            f'<li><span class="cham" style="background:{_e(x["mau"])}"></span>'
            f'<span class="donut-ten">{_e(x["nhan"])}</span>'
            f'<b>{_fmt_pct(frac)}</b><small>{v}</small></li>')
    return svg, f'<ul class="donut-legend">{"".join(legend)}</ul>'


def _suc_khoe_html(suc_khoe):
    icons = ["🏗️", "🔐", "▶️", "📡", "✅", "📊"]
    rows = []
    for i, x in enumerate(suc_khoe):
        ty_le = x.get("ty_le")
        pct = 0.0 if ty_le is None else max(0.0, min(1.0, float(ty_le)))
        rows.append(
            f'<div class="sk-row"><span class="sk-ico">{icons[i % len(icons)]}</span>'
            f'<div class="sk-giua">'
            f'<div class="sk-top"><span>{_e(x["nhan"])}</span><b>{_fmt_pct(ty_le)}</b></div>'
            f'<div class="barra"><div class="barra-fill {_e(x.get("mau", "xanhduong"))}" '
            f'style="width:{pct * 100:.1f}%"></div></div>'
            f'<small>{_e(x.get("mo_ta", ""))}</small>'
            f'</div></div>')
    if not rows:
        rows.append('<div class="na">N/A — chưa có dữ liệu sức khỏe vận hành</div>')
    return "".join(rows)


def _top_html(top):
    if not top:
        return '<div class="na">🟢 Tất cả nhiệm vụ đã hoàn thành.</div>'
    rows = []
    for g in top:
        pct = g["pct"] or 0
        nen, dam = _mau_run(g["run"])
        rows.append(
            f'<tr class="tim-duoc">'
            f'<td class="ten-viec" title="{_e(g["task"])}">{_e(_cat(g["task"], 46))}</td>'
            f'<td><span class="chip-run" style="background:#{_e(nen)};'
            f'border-color:#{_e(dam)};">{_e(g["run"])}</span></td>'
            f'<td><div class="tiendo-o">{_barra(pct, g["mau_tt"])}'
            f'<span>{_fmt_pct(pct)}</span></div></td>'
            f'<td>{_chip(g["trang_thai"], g["mau_tt"])}</td>'
            f'</tr>')
    return _bang(["Nhiệm vụ", "Mã", "Tiến độ", "Trạng thái"], rows)


def _ke_hoach_bang(ke_hoach, chi_tiet=False):
    if not ke_hoach:
        return '<div class="na">N/A — chưa có kế hoạch 1-3-6-12 tháng.</div>'
    rows = []
    for p in ke_hoach:
        pct = p.get("pct", 0.0)
        if chi_tiet:
            rows.append(
                f'<tr class="tim-duoc">'
                f'<td><b>{_e(p["moc"])}</b></td>'
                f'<td>{_e(p["muc_tieu"])}</td>'
                f'<td>{_e(p["viec_chinh"])}</td>'
                f'<td>{_e(p["ket_qua"])}</td>'
                f'<td>{_e(p["han"] or "—")}</td>'
                f'<td>{_chip(p["trang_thai"], p["mau"])}</td>'
                f'<td><div class="tiendo-o">{_barra(pct, p["mau"])}'
                f'<span>{_fmt_pct(pct)}</span></div></td>'
                f'<td>{_e(p.get("ghi_chu", "") or "—")}</td>'
                f'</tr>')
        else:
            rows.append(
                f'<tr class="tim-duoc">'
                f'<td><b>{_e(p["moc"])}</b><div class="phu">{_e(p["muc_tieu"])}</div></td>'
                f'<td>{_e(_cat(p["ket_qua"], 40))}</td>'
                f'<td>{_e(p["han"] or "—")}</td>'
                f'<td><div class="tiendo-o">{_barra(pct, p["mau"])}'
                f'<span>{_fmt_pct(pct)}</span></div>'
                f'<div class="phu">{_e(p["trang_thai"])}</div></td>'
                f'</tr>')
    if chi_tiet:
        return _bang(["Mốc", "Mục tiêu", "Việc chính", "Kết quả mong đợi",
                      "Hạn hoàn thành", "Trạng thái", "Tiến độ", "Ghi chú"], rows)
    return _bang(["Mục tiêu", "Kết quả mong đợi", "Hạn", "Tiến độ"], rows)


def _bang_monitor(monitors):
    if not monitors:
        return '<div class="na">N/A — chưa có dữ liệu dịch vụ Render.</div>'
    rows = []
    for mon in monitors:
        url = str(mon.get("URL", "") or "")
        url_cell = (f'<a href="{_e(url)}" target="_blank" rel="noopener">'
                    f'{_e(_cat(url, 42))}</a>') if url else "—"
        rows.append(
            f'<tr class="tim-duoc">'
            f'<td>{_e(mon.get("Cập nhật lúc", ""))}</td>'
            f'<td><b>{_e(mon.get("Monitor", ""))}</b></td>'
            f'<td>{url_cell}</td>'
            f'<td>{_e(mon.get("UptimeRobot", ""))}</td>'
            f'<td>{_e(mon.get("HTTP", ""))}</td>'
            f'<td>{_e(mon.get("Phản hồi (ms)", ""))}</td>'
            f'<td>{_e(mon.get("Service Render", ""))}</td>'
            f'<td>{_e(mon.get("Kết luận", ""))}</td>'
            f'<td>{_e(mon.get("Gợi ý xử lý", ""))}</td>'
            f'</tr>')
    return _bang(["Thời điểm", "Monitor", "URL", "UptimeRobot", "HTTP",
                  "Phản hồi (ms)", "Service Render", "Kết luận", "Gợi ý xử lý"], rows)


def _bang_raw(headers, rows, tim=True):
    if not headers or not rows:
        return '<div class="na">N/A — chưa có dữ liệu.</div>'
    out = []
    for r in rows:
        attrs = ' class="tim-duoc"' if tim else ""
        tds = "".join(f"<td>{_e(v)}</td>" for v in r)
        out.append(f"<tr{attrs}>{tds}</tr>")
    return _bang(headers, out)


def _bang_chi_phi(ngay_rows):
    if not ngay_rows:
        return '<div class="na">N/A — chưa có dữ liệu chi phí theo ngày.</div>'
    out = []
    for x in ngay_rows:
        cp_txt = "$" + _fmt_so(x["chi_phi"], 4)
        out.append(
            f'<tr class="tim-duoc" data-ngay="{_e(x["ngay"])}">'
            f'<td>{_e(x["ngay"])}</td>'
            f'<td>{_e(cp_txt)}</td>'
            f'<td>{_fmt_so(x["request"])}</td>'
            f'<td>{_fmt_so(x["token_trung"])}</td>'
            f'<td>{_fmt_so(x["token_truot"])}</td>'
            f'<td>{_fmt_so(x["token_ra"])}</td>'
            f'<td>{_fmt_so(x["tong_token"])}</td>'
            f'<td>{_e(x.get("ghi_chu", ""))}</td>'
            f'</tr>')
    return _bang(["Ngày", "Chi phí (USD)", "Request", "Token cache trúng",
                  "Token cache trượt", "Token ra", "Tổng token", "Ghi chú"], out)


def _bang_tien_do(runs):
    if not runs:
        return '<div class="na">N/A — chưa có dữ liệu nhiệm vụ.</div>'
    out = []
    for g in runs:
        pct = g["pct"] or 0
        nen, dam = _mau_run(g["run"])
        out.append(
            f'<tr class="tim-duoc" data-ngay="{_e(g.get("ngay", ""))}">'
            f'<td><span class="chip-run" style="background:#{_e(nen)};'
            f'border-color:#{_e(dam)};">{_e(g["run"])}</span></td>'
            f'<td>{_e(g["task"])}</td>'
            f'<td>{_e(g.get("ngay", "") or "—")}</td>'
            f'<td>{g["done"]}/{g["tong"]}</td>'
            f'<td><div class="tiendo-o">{_barra(pct, g["mau_tt"])}'
            f'<span>{_fmt_pct(pct)}</span></div></td>'
            f'<td>{_chip(g["trang_thai"], g["mau_tt"])}</td>'
            f'</tr>')
    return _bang(["Run", "Nhiệm vụ", "Ngày", "Hạng mục", "Tiến độ", "Trạng thái"], out)


def _bang_ngoai_le(ngoai_le):
    if not ngoai_le:
        return '<div class="na">🟢 Không có ngoại lệ vận hành.</div>'
    out = []
    for x in ngoai_le:
        link = str(x.get("link", "") or "")
        link_html = (f'<a href="{_e(link)}" target="_blank" rel="noopener">Mở</a>'
                     if link else "—")
        out.append(
            f'<tr class="tim-duoc">'
            f'<td>{_e(x.get("muc_do", ""))}</td>'
            f'<td>{_e(x.get("nguon", ""))}</td>'
            f'<td><b>{_e(x.get("doi_tuong", ""))}</b></td>'
            f'<td>{_e(x.get("van_de", ""))}</td>'
            f'<td>{_e(x.get("goi_y", ""))}</td>'
            f'<td>{link_html}</td>'
            f'</tr>')
    return _bang(["Mức độ", "Nguồn", "Đối tượng", "Vấn đề", "Gợi ý xử lý", "Liên kết"], out)


def _bang_danh_muc(danh_muc):
    if not danh_muc:
        return '<div class="na">N/A — chưa có báo cáo nào trong registry.</div>'
    out = []
    for i, x in enumerate(danh_muc, 1):
        url = str(x.get("url", "") or "")
        link_html = (f'<a href="{_e(url)}" target="_blank" rel="noopener">Mở Google Sheet</a>'
                     if url else "—")
        out.append(
            f'<tr class="tim-duoc">'
            f'<td>{i}</td>'
            f'<td>{_e(x.get("loai", ""))}</td>'
            f'<td>{_e(x.get("ten", ""))}</td>'
            f'<td>{_e(x.get("cap_nhat", ""))}</td>'
            f'<td>{link_html}</td>'
            f'</tr>')
    return _bang(["STT", "Loại báo cáo", "Tên Google Sheet", "Cập nhật", "Link"], out)


def _bang_nguon(nguon):
    if not nguon:
        return '<div class="na">N/A — chưa có thông tin nguồn dữ liệu.</div>'
    out = []
    for x in nguon:
        tt = x.get("trang_thai", "")
        mau = "xanhla" if tt == "OK" else "do" if tt == "Lỗi" else "vang"
        out.append(
            f'<tr class="tim-duoc">'
            f'<td><b>{_e(x.get("ten", ""))}</b></td>'
            f'<td>{_chip(tt, mau)}</td>'
            f'<td>{x.get("so_dong", 0)}</td>'
            f'<td>{_e(x.get("ghi_chu", ""))}</td>'
            f'</tr>')
    return _bang(["Nguồn dữ liệu", "Trạng thái", "Số dòng", "Ghi chú"], out)


def _so_card(nhan, gia_tri, phu=""):
    return (f'<div class="the so-card"><div class="so-nhan">{_e(nhan)}</div>'
            f'<div class="so-gt">{_e(gia_tri)}</div>'
            f'<div class="so-phu">{_e(phu)}</div></div>')


def _url_bao_cao(m, loai):
    for x in m["danh_muc"]:
        if x["loai"] == loai:
            return x.get("url", "")
    return ""


def tao_html(m):
    kpi_html = _kpi_html(m["kpi"])
    donut_svg, donut_legend = _donut_html(m["co_cau"])
    suc_khoe_html = _suc_khoe_html(m["suc_khoe"])
    badge_sk = m["badge_suc_khoe"]
    top_html = _top_html(m["top_cong_viec"])
    ke_hoach_html = _ke_hoach_bang(m["ke_hoach"])
    sheet_url = m.get("sheet_url") or "#"
    checklist_url = m.get("checklist_url") or "#"
    drive_url = m.get("drive_url") or "#"
    overview_url = m.get("overview_url") or "#"

    # ---- Chips lời chào ----
    chips = [
        '<span class="chip">🧩 Quản lý GitHub</span>',
        f'<span class="chip">📊 {len(m["danh_muc"])} báo cáo</span>',
        f'<span class="chip">📋 {len(m["runs"])} nhiệm vụ</span>',
    ]
    if m.get("n_gmail") is not None:
        chips.append(f'<span class="chip">👥 {m["n_gmail"]} Gmail</span>')
    chips.append(f'<span class="chip">📁 {m["files_count"]} tệp Drive</span>')

    # ---- Thẻ tab ----
    tabs = [
        ("tab-tong-quan", "Tổng quan"),
        ("tab-suc-khoe", "Sức khỏe vận hành"),
        ("tab-tai-chinh", "Tài chính"),
        ("tab-tien-do", "Tiến độ công việc"),
        ("tab-ke-hoach", "Kế hoạch"),
        ("tab-ngoai-le", "Ngoại lệ vận hành"),
        ("tab-danh-muc", "Danh mục báo cáo"),
    ]
    tabs_html = []
    for tid, nhan in tabs:
        active = " active" if tid == "tab-tong-quan" else ""
        tabs_html.append(
            f'<a href="#{tid}" class="tab-link{active}" data-tab="{tid}" '
            f'onclick="return moTab(\'{tid}\', event)">{_e(nhan)}</a>')

    ngoai_le_count = len(m["ngoai_le"])
    badge_le = f'<span class="nav-badge">{ngoai_le_count}</span>' if ngoai_le_count else ""

    # ---- Bảng tab Sức khỏe vận hành ----
    tg, ss, ds, yt = m["telegram"], m["session"], m["deepseek_gmail"], m["youtube"]
    so_cards = "".join([
        _so_card("Telegram còn sống",
                 f"{tg['song']}/{tg['tong']}" if tg["tong"] else "N/A",
                 f"Chết: {tg['chet']} · Username chết: {tg['username_chet']} · Chưa rõ: {tg['khong_ro']}"
                 if tg["tong"] else "Chưa có dữ liệu"),
        _so_card("Session Telegram",
                 f"{ss['hop_le']}/{ss['tong']}" if ss["tong"] else "N/A",
                 f"Mất / thu hồi: {ss['mat']}" if ss["tong"] else "Chưa có dữ liệu"),
        _so_card("Gmail đăng ký DeepSeek",
                 f"{ds['dang_ky']}/{ds['tong']}" if ds["tong"] else "N/A",
                 f"Đã mua API key: {ds['da_mua']}" if ds["tong"] else "Chưa có dữ liệu"),
        _so_card("YouTube bình thường",
                 f"{yt['ok']}/{yt['tong']}" if yt["tong"] else "N/A",
                 f"Kênh bị gỡ: {yt['go']} · Chặn bản quyền: {yt['ban_quyen']}"
                 if yt["tong"] else "Chưa có dữ liệu"),
        _so_card("Dịch vụ Render ổn định",
                 f"{m['render_ok']}/{m['render_tong']}" if m["render_tong"] else "N/A",
                 f"Cần kiểm tra: {m['render_can_kiem_tra']} · Bỏ qua 503: {m['render_bo_qua']}"
                 if m["render_tong"] else "Chưa có dữ liệu"),
    ])

    # ---- Bảng tab Tài chính ----
    tq = m["chi_phi_tong_quan"]
    so_du = _lay_tq(tq, "Số dư còn lại")
    tong_cp = _lay_tq(tq, "Tổng chi phí từ trước")
    cp_thang = _lay_tq(tq, "Chi phí trong tháng")
    so_request = _lay_tq(tq, "Số request trong tháng")
    tong_token = _lay_tq(tq, "Tổng token trong tháng")
    tai_chinh_cards = "".join([
        _so_card("Số dư còn lại", so_du or "N/A", "Topped-up balance"),
        _so_card("Tổng chi phí từ trước đến nay", tong_cp or "N/A", "Đơn vị: USD"),
        _so_card("Chi phí trong tháng", cp_thang or "N/A", "Đơn vị: USD"),
        _so_card("Số request trong tháng", so_request or "N/A", "Gọi API DeepSeek"),
        _so_card("Tổng token trong tháng", tong_token or "N/A", "Đầu vào + đầu ra"),
    ])
    chi_phi_url = _url_bao_cao(m, "Bao_Cao_Chi_Phi_DeepSeek")
    chi_phi_link = (f'<a href="{_e(chi_phi_url)}" target="_blank" rel="noopener">'
                    f'Mở báo cáo chi phí →</a>') if chi_phi_url else ""

    # ---- Tab khác ----
    chi_phi_bang = _bang_chi_phi(m["chi_phi_ngay"])
    usdt_bang = _bang_raw(m["usdt_headers"], m["usdt_rows"])
    monitor_bang = _bang_monitor(m["monitors"])
    uptime_bang = _bang_raw(m["uptime_headers"], m["uptime_rows"])
    tien_do_bang = _bang_tien_do(m["runs"])
    ke_hoach_chi_tiet = _ke_hoach_bang(m["ke_hoach"], chi_tiet=True)
    ngoai_le_bang = _bang_ngoai_le(m["ngoai_le"])
    danh_muc_bang = _bang_danh_muc(m["danh_muc"])
    nguon_bang = _bang_nguon(m["nguon"])

    du_lieu_json = json.dumps(m["du_lieu"], ensure_ascii=False).replace("</", "<\\/")
    js = _JS.replace("__DU_LIEU__", du_lieu_json)

    return f"""<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>CEO Cockpit — Dashboard điều hành</title>
<style>{_CSS}</style>
</head>
<body>

<aside class="sidebar">
  <div class="logo">
    <div class="logo-ico">📊</div>
    <div><b>Quản lý GitHub</b><small>Điều hành &amp; Báo cáo</small></div>
  </div>
  <nav>
    <div class="nav-title">Điều hành &amp; Quản trị</div>
    <a href="#tab-tong-quan" class="nav-item active" data-tab="tab-tong-quan" onclick="return moTab('tab-tong-quan', event)">🏠 Tổng quan</a>
    <a href="#tab-suc-khoe" class="nav-item" data-tab="tab-suc-khoe" onclick="return moTab('tab-suc-khoe', event)">💚 Sức khỏe vận hành</a>
    <a href="#tab-tai-chinh" class="nav-item" data-tab="tab-tai-chinh" onclick="return moTab('tab-tai-chinh', event)">💵 Tài chính &amp; Chi phí</a>
    <a href="#tab-ke-hoach" class="nav-item" data-tab="tab-ke-hoach" onclick="return moTab('tab-ke-hoach', event)">🎯 Kế hoạch chiến lược</a>
    <div class="nav-title">Công việc</div>
    <a href="#tab-tien-do" class="nav-item" data-tab="tab-tien-do" onclick="return moTab('tab-tien-do', event)">📋 Tiến độ công việc</a>
    <a href="#tab-ngoai-le" class="nav-item" data-tab="tab-ngoai-le" onclick="return moTab('tab-ngoai-le', event)">⚠️ Ngoại lệ vận hành {badge_le}</a>
    <div class="nav-title">Nguồn &amp; Liên kết</div>
    <a href="#tab-danh-muc" class="nav-item" data-tab="tab-danh-muc" onclick="return moTab('tab-danh-muc', event)">🗂️ Danh mục báo cáo</a>
    <a href="#tab-nguon" class="nav-item" data-tab="tab-nguon" onclick="return moTab('tab-nguon', event)">🔍 Nguồn dữ liệu</a>
    <div class="nav-sep"></div>
    <a href="{_e(checklist_url)}" class="nav-item" target="_blank" rel="noopener">✅ Checklist (Google Sheet)</a>
    <a href="{_e(drive_url)}" class="nav-item" target="_blank" rel="noopener">📁 Thư mục báo cáo (Drive)</a>
    <a href="{_e(overview_url)}" class="nav-item" target="_blank" rel="noopener">🧭 Trang tổng quan báo cáo</a>
    <a href="{_e(sheet_url)}" class="nav-item" target="_blank" rel="noopener">📊 Mở CEO Cockpit (Google Sheet)</a>
  </nav>
</aside>

<header class="topbar">
  <div class="tim-kiem">
    <span>🔎</span>
    <input id="oTimKiem" type="search" placeholder="Tìm báo cáo, nhiệm vụ, dịch vụ..." aria-label="Tìm kiếm">
  </div>
  <div class="topbar-phai">
    <span class="cap-nhat-txt">🕒 {_e(m["cap_nhat"])}</span>
    <div class="avatar">CEO</div>
  </div>
</header>

<main class="main">
  <div class="tieu-de-trang">
    <div>
      <h1>CEO Cockpit</h1>
      <p class="mo-ta">Số liệu lấy trực tiếp từ nguồn có thẩm quyền; N/A là chưa có dữ liệu, không phải 0.</p>
    </div>
    <form class="loc-ngay" id="formLoc" onsubmit="return apDungLoc(event)">
      <label>Từ ngày <input type="text" id="tuNgay" value="{_e(m["tu_ngay"])}" placeholder="dd/mm/yyyy"></label>
      <label>Đến ngày <input type="text" id="denNgay" value="{_e(m["den_ngay"])}" placeholder="dd/mm/yyyy"></label>
      <button type="submit" class="nut-ap-dung">Áp dụng</button>
      <button type="button" class="nut-xoa-loc" onclick="xoaLoc()">Xóa lọc</button>
    </form>
  </div>

  <div class="thanh-tab" role="tablist">{"".join(tabs_html)}</div>
  <div class="nhac-loc" id="nhacLoc">Đang xem toàn bộ dữ liệu</div>

  <!-- ================= TAB TỔNG QUAN ================= -->
  <section id="tab-tong-quan" class="tab-panel active">
    <div class="chao">
      <div>
        <h2>Xin chào, Chủ dự án 👋</h2>
        <p>Bức tranh điều hành tổng hợp: tiến độ công việc, sức khỏe vận hành, chi phí API và kế hoạch chiến lược.</p>
      </div>
      <div class="chips">{"".join(chips)}</div>
    </div>

    <div class="kpi-grid">{kpi_html}</div>

    <div class="luoi-3">
      <div class="the">
        <div class="panel-dau">
          <div>
            <h3>Chi phí API DeepSeek theo ngày</h3>
            <p class="panel-phu">Cột: chi phí (USD) · Đường: số request · Nguồn: Bao_Cao_Chi_Phi_DeepSeek</p>
          </div>
        </div>
        <div class="chart-legend">
          <span><i class="cham" style="background:#6366f1"></i> Chi phí (USD)</span>
          <span><i class="cham" style="background:#22c55e"></i> Request</span>
          <span class="chart-tong" id="tongChiPhiKhoang"></span>
        </div>
        <svg id="chartChiPhi" class="chart" viewBox="0 0 650 230" preserveAspectRatio="xMidYMid meet" role="img" aria-label="Biểu đồ chi phí API DeepSeek theo ngày"></svg>
      </div>

      <div class="the">
        <div class="panel-dau">
          <div>
            <h3>Cơ cấu trạng thái hạng mục</h3>
            <p class="panel-phu">Nguồn: Checklist tiến độ · {m["cl_total"]} hạng mục</p>
          </div>
        </div>
        <div class="donut-wrap">{donut_svg}{donut_legend}</div>
      </div>

      <div class="the">
        <div class="panel-dau">
          <div>
            <h3>Sức khỏe vận hành</h3>
            <p class="panel-phu">Nguồn: báo cáo vận hành mới nhất</p>
          </div>
          {_chip(badge_sk["nhan"], badge_sk["mau"])}
        </div>
        <div class="sk-list">{suc_khoe_html}</div>
      </div>
    </div>

    <div class="luoi-2">
      <div class="the">
        <div class="panel-dau">
          <div>
            <h3>Top nhiệm vụ trọng điểm</h3>
            <p class="panel-phu">Nhiệm vụ chưa hoàn thành, ưu tiên việc đang tắc / đang làm</p>
          </div>
          <a href="#tab-tien-do" data-tab="tab-tien-do" onclick="return moTab('tab-tien-do', event)">Xem tất cả →</a>
        </div>
        {top_html}
      </div>

      <div class="the">
        <div class="panel-dau">
          <div>
            <h3>Kế hoạch chiến lược 1-3-6-12 tháng</h3>
            <p class="panel-phu">Nguồn: tab Kế hoạch trong Google Sheet checklist</p>
          </div>
          <a href="{_e(checklist_url)}" target="_blank" rel="noopener">Mở kế hoạch →</a>
        </div>
        {ke_hoach_html}
      </div>
    </div>
  </section>

  <!-- ================= TAB SỨC KHỎE VẬN HÀNH ================= -->
  <section id="tab-suc-khoe" class="tab-panel">
    <div class="tieu-de-muc">
      <h2>Sức khỏe vận hành</h2>
      <p>Chi tiết dịch vụ Render, UptimeRobot và tài khoản theo báo cáo mới nhất.</p>
    </div>
    <div class="luoi-so">{so_cards}</div>
    <div class="the khoi-cach">
      <div class="panel-dau">
        <div>
          <h3>Dịch vụ Render</h3>
          <p class="panel-phu">Nguồn: Canh_Bao_Service_Render · cập nhật {_e(m["render_cap_nhat"] or "N/A")} · {m["render_tong"] or 0} dịch vụ</p>
        </div>
      </div>
      {monitor_bang}
    </div>
    <div class="the">
      <div class="panel-dau">
        <div>
          <h3>UptimeRobot hằng ngày</h3>
          <p class="panel-phu">Nguồn: UptimeRobot_Hang_Ngay</p>
        </div>
      </div>
      {uptime_bang}
    </div>
  </section>

  <!-- ================= TAB TÀI CHÍNH ================= -->
  <section id="tab-tai-chinh" class="tab-panel">
    <div class="tieu-de-muc">
      <h2>Tài chính &amp; Chi phí</h2>
      <p>Chi phí API DeepSeek và số dư quan sát trên sàn. Đơn vị gốc của báo cáo là USD.</p>
    </div>
    <div class="luoi-so">{tai_chinh_cards}</div>
    <div class="the khoi-cach">
      <div class="panel-dau">
        <div>
          <h3>Chi phí API DeepSeek theo ngày</h3>
          <p class="panel-phu">Nguồn: Bao_Cao_Chi_Phi_DeepSeek / Theo ngày</p>
        </div>
        {chi_phi_link}
      </div>
      {chi_phi_bang}
    </div>
    <div class="the">
      <div class="panel-dau">
        <div>
          <h3>Số dư quan sát (USDT)</h3>
          <p class="panel-phu">Nguồn: Bao_Cao_Giao_Dich_USDT / Số dư quan sát</p>
        </div>
      </div>
      {usdt_bang}
    </div>
  </section>

  <!-- ================= TAB TIẾN ĐỘ CÔNG VIỆC ================= -->
  <section id="tab-tien-do" class="tab-panel">
    <div class="tieu-de-muc">
      <h2>Tiến độ công việc</h2>
      <p>{len(m["runs"])} nhiệm vụ · {m["cl_done"]}/{m["cl_total"]} hạng mục hoàn thành · {m["cl_doing"]} đang làm · {m["cl_pending"]} chờ xử lý · {m["cl_blocked"]} tắc.</p>
    </div>
    <div class="the">
      <div class="panel-dau">
        <div>
          <h3>Danh sách nhiệm vụ</h3>
          <p class="panel-phu">Nguồn: Checklist tiến độ trên Google Sheet</p>
        </div>
        <a href="{_e(checklist_url)}" target="_blank" rel="noopener">Mở checklist →</a>
      </div>
      {tien_do_bang}
    </div>
  </section>

  <!-- ================= TAB KẾ HOẠCH ================= -->
  <section id="tab-ke-hoach" class="tab-panel">
    <div class="tieu-de-muc">
      <h2>Kế hoạch chiến lược 1-3-6-12 tháng</h2>
      <p>Nguồn: tab Kế hoạch trong Google Sheet checklist.</p>
    </div>
    <div class="the">
      <div class="panel-dau">
        <div>
          <h3>Các mốc kế hoạch</h3>
          <p class="panel-phu">Tiến độ mốc: Chưa bắt đầu 0% · Đang thực hiện 50% · Hoàn thành 100%</p>
        </div>
      </div>
      {ke_hoach_chi_tiet}
    </div>
  </section>

  <!-- ================= TAB NGOẠI LỆ ================= -->
  <section id="tab-ngoai-le" class="tab-panel">
    <div class="tieu-de-muc">
      <h2>Ngoại lệ vận hành</h2>
      <p>Vấn đề dịch vụ Render và hạng mục checklist đang tắc cần xử lý.</p>
    </div>
    <div class="the">
      <div class="panel-dau">
        <div>
          <h3>Danh sách ngoại lệ ({ngoai_le_count})</h3>
          <p class="panel-phu">Nguồn: Canh_Bao_Service_Render / Vấn đề và Checklist tiến độ</p>
        </div>
      </div>
      {ngoai_le_bang}
    </div>
  </section>

  <!-- ================= TAB DANH MỤC BÁO CÁO ================= -->
  <section id="tab-danh-muc" class="tab-panel">
    <div class="tieu-de-muc">
      <h2>Danh mục báo cáo</h2>
      <p>{len(m["danh_muc"])} báo cáo trên Google Sheet · {m["files_count"]} tệp đã chuyển lên Drive.</p>
    </div>
    <div class="the">
      <div class="panel-dau">
        <div>
          <h3>Tất cả báo cáo</h3>
          <p class="panel-phu">Nguồn: sheet_reports_registry.json · bấm “Mở Google Sheet” để xem</p>
        </div>
      </div>
      {danh_muc_bang}
    </div>
  </section>

  <!-- ================= TAB NGUỒN DỮ LIỆU ================= -->
  <section id="tab-nguon" class="tab-panel">
    <div class="tieu-de-muc">
      <h2>Nguồn dữ liệu</h2>
      <p>Trạng thái đọc từng nguồn Google Sheet. Nguồn lỗi hoặc trống sẽ hiển thị N/A thay vì 0.</p>
    </div>
    <div class="the">
      <div class="panel-dau">
        <div>
          <h3>Kiểm tra nguồn</h3>
          <p class="panel-phu">Cập nhật lúc {_e(m["cap_nhat"])}</p>
        </div>
      </div>
      {nguon_bang}
    </div>
  </section>

  <footer class="chan-trang">
    <div>📌 Số liệu lấy trực tiếp từ Google Sheet nguồn có thẩm quyền. N/A = chưa có dữ liệu, không phải 0.</div>
    <div>⏱️ Cập nhật lúc: {_e(m["cap_nhat"])} · <a href="{_e(sheet_url)}" target="_blank" rel="noopener">Mở Google Sheet CEO Cockpit</a></div>
  </footer>
</main>

<script>{js}</script>
</body>
</html>
"""


# ================================================================
#  XUẤT GOOGLE SHEET
# ================================================================
def tao_tabs_sheet(m):
    now = m["cap_nhat"]
    tabs = {}

    # 1. Tổng quan
    tq = [["Nhóm", "Chỉ số", "Giá trị", "Ghi chú", "Cập nhật lúc"]]
    for k in m["kpi"]:
        ghi_chu = k.get("badge", "")
        if k.get("ghi_chu"):
            ghi_chu += " · " + k["ghi_chu"]
        tq.append(["KPI", k["nhan"], k["gia_tri"], ghi_chu, now])
    tq.append(["Thông tin", "Số báo cáo", len(m["danh_muc"]),
               f"Tệp đã chuyển lên Drive: {m['files_count']}", now])
    tq.append(["Thông tin", "Số nhiệm vụ checklist", len(m["runs"]),
               f"{m['cl_done']}/{m['cl_total']} hạng mục hoàn thành", now])
    tq.append(["Thông tin", "Số Gmail", m["n_gmail"] if m["n_gmail"] is not None else "N/A",
               "Nguồn: google_accounts.py", now])
    tq.append(["Thông tin", "Số ngoại lệ", len(m["ngoai_le"]),
               "Xem tab Ngoại lệ", now])
    tq.append(["Nguyên tắc", "N/A", "Chưa có dữ liệu",
               "Không hiển thị 0 khi thiếu dữ liệu", now])
    tabs["Tổng quan"] = tq

    # 2. Sức khỏe vận hành
    sk = [["Chỉ số", "Tỷ lệ (%)", "Đạt", "Tổng", "Mô tả"]]
    for x in m["suc_khoe"]:
        ty_le = x.get("ty_le")
        sk.append([x["nhan"], round(ty_le * 100, 1) if ty_le is not None else "N/A",
                   x.get("dat", ""), x.get("tong", ""), x.get("mo_ta", "")])
    sk.append([])
    sk.append(["BẢNG DỊCH VỤ RENDER", "", "", "", ""])
    if m["monitors"]:
        sk.append(["Thời điểm", "Monitor", "URL", "UptimeRobot", "HTTP",
                   "Phản hồi (ms)", "Service Render", "Kết luận", "Gợi ý xử lý"])
        for mon in m["monitors"]:
            sk.append([mon.get(h, "") for h in (
                "Cập nhật lúc", "Monitor", "URL", "UptimeRobot", "HTTP",
                "Phản hồi (ms)", "Service Render", "Kết luận", "Gợi ý xử lý")])
    else:
        sk.append(["Chưa có dữ liệu dịch vụ Render"])
    sk.append([])
    sk.append(["UPTIMEROBOT HẰNG NGÀY", "", "", "", ""])
    if m["uptime_headers"] and m["uptime_rows"]:
        sk.append(m["uptime_headers"])
        for r in m["uptime_rows"]:
            sk.append(r)
    else:
        sk.append(["Chưa có dữ liệu UptimeRobot"])
    sk.append([])
    sk.append(["TÓM TẮT TÀI KHOẢN", "Giá trị", "", "", ""])
    tg, ss, ds, yt = m["telegram"], m["session"], m["deepseek_gmail"], m["youtube"]
    sk.append(["Telegram còn sống",
               f"{tg['song']}/{tg['tong']}" if tg["tong"] else "N/A",
               f"Chết: {tg['chet']} · Username chết: {tg['username_chet']} · Chưa rõ: {tg['khong_ro']}"
               if tg["tong"] else "", "", ""])
    sk.append(["Session Telegram",
               f"{ss['hop_le']}/{ss['tong']}" if ss["tong"] else "N/A",
               f"Mất / thu hồi: {ss['mat']}" if ss["tong"] else "", "", ""])
    sk.append(["DeepSeek Gmail",
               f"{ds['dang_ky']}/{ds['tong']}" if ds["tong"] else "N/A",
               f"Đã mua API key: {ds['da_mua']}" if ds["tong"] else "", "", ""])
    sk.append(["YouTube bình thường",
               f"{yt['ok']}/{yt['tong']}" if yt["tong"] else "N/A",
               f"Kênh bị gỡ: {yt['go']} · Chặn bản quyền: {yt['ban_quyen']}"
               if yt["tong"] else "", "", ""])
    tabs["Sức khỏe vận hành"] = sk

    # 3. Tài chính - DeepSeek
    tc = [["Chỉ số", "Giá trị"]]
    if m["chi_phi_tong_quan"]:
        for k, v in m["chi_phi_tong_quan"].items():
            tc.append([k, v])
    else:
        tc.append(["Chưa có dữ liệu", "N/A"])
    tabs["Tài chính - DeepSeek"] = tc

    # 4. Chi phí theo ngày
    cp = [["Ngày", "Chi phí (USD)", "Request", "Token cache trúng",
           "Token cache trượt", "Token ra", "Tổng token", "Ghi chú"]]
    for x in m["chi_phi_ngay"]:
        cp.append([x["ngay"], round(x["chi_phi"], 6), int(x["request"]),
                   int(x["token_trung"]), int(x["token_truot"]),
                   int(x["token_ra"]), int(x["tong_token"]), x.get("ghi_chu", "")])
    if len(cp) == 1:
        cp.append(["Chưa có dữ liệu", "N/A"])
    tabs["Chi phí theo ngày"] = cp

    # 5. Tiến độ công việc
    td = [["Run", "Nhiệm vụ", "Ngày", "Đã xong", "Tổng", "Tiến độ (%)", "Trạng thái"]]
    for g in m["runs"]:
        td.append([g["run"], g["task"], g.get("ngay", ""), g["done"], g["tong"],
                   round((g["pct"] or 0) * 100, 1), g["trang_thai"]])
    if len(td) == 1:
        td.append(["Chưa có dữ liệu"])
    tabs["Tiến độ công việc"] = td

    # 6. Kế hoạch
    kh = [["Mốc", "Mục tiêu", "Việc chính", "Kết quả mong đợi",
           "Hạn hoàn thành", "Trạng thái", "Tiến độ (%)", "Ghi chú"]]
    for p in m["ke_hoach"]:
        kh.append([p["moc"], p["muc_tieu"], p["viec_chinh"], p["ket_qua"],
                   p["han"], p["trang_thai"], round((p["pct"] or 0) * 100, 1),
                   p.get("ghi_chu", "")])
    if len(kh) == 1:
        kh.append(["Chưa có kế hoạch", "N/A"])
    tabs["Kế hoạch"] = kh

    # 7. Ngoại lệ
    nl = [["Mức độ", "Nguồn", "Đối tượng", "Vấn đề", "Gợi ý xử lý", "Liên kết"]]
    for x in m["ngoai_le"]:
        nl.append([x.get("muc_do", ""), x.get("nguon", ""), x.get("doi_tuong", ""),
                   x.get("van_de", ""), x.get("goi_y", ""), x.get("link", "")])
    if len(nl) == 1:
        nl.append(["🟢 Không có ngoại lệ"])
    tabs["Ngoại lệ"] = nl

    # 8. Danh mục báo cáo
    dm = [["STT", "Loại báo cáo", "Tên Google Sheet", "Cập nhật", "Link"]]
    for i, x in enumerate(m["danh_muc"], 1):
        dm.append([i, x.get("loai", ""), x.get("ten", ""),
                   x.get("cap_nhat", ""), x.get("url", "")])
    if len(dm) == 1:
        dm.append(["Chưa có báo cáo"])
    tabs["Danh mục báo cáo"] = dm

    # 9. Nguồn dữ liệu
    ng = [["Nguồn dữ liệu", "Trạng thái", "Số dòng", "Ghi chú"]]
    for x in m["nguon"]:
        ng.append([x.get("ten", ""), x.get("trang_thai", ""),
                   x.get("so_dong", 0), x.get("ghi_chu", "")])
    tabs["Nguồn dữ liệu"] = ng

    return tabs


def xuat_google_sheet(m):
    tabs = tao_tabs_sheet(m)
    entry = sr.publish_data(SHEET_NAME, tabs, key=SHEET_KEY)
    try:
        sr.share_file(entry["id"], "writer", entry.get("owner"))
    except Exception as exc:
        print(f"⚠️ Chưa chia sẻ được cho toàn bộ Gmail: {str(exc)[:120]}")
    return entry


# ================================================================
#  CLI
# ================================================================
def main():
    parser = argparse.ArgumentParser(
        description="CEO Cockpit — dashboard điều hành dùng chung cho toàn dự án")
    parser.add_argument("--sheet-only", action="store_true",
                        help="Chỉ xuất Google Sheet, không tạo HTML")
    parser.add_argument("--html-only", action="store_true",
                        help="Chỉ tạo tệp ceo_cockpit.html, không xuất Google Sheet")
    args = parser.parse_args()

    try:
        m = xay_mo_hinh()
        if not args.html_only:
            entry = xuat_google_sheet(m)
            m["sheet_url"] = entry.get("url", "") or m.get("sheet_url", "")
            print(f"🟢 Google Sheet CEO Cockpit: {m['sheet_url']}")
        elif not m.get("sheet_url"):
            print("ℹ️ Chưa có Google Sheet CEO Cockpit — chạy không kèm --html-only để xuất.")

        if not args.sheet_only:
            html_text = tao_html(m)
            OUTPUT_HTML.write_text(html_text, encoding="utf-8")
            print(f"🟢 Trang HTML: {OUTPUT_HTML}")

        for k in m["kpi"]:
            print(f"   {k['nhan']}: {k['gia_tri']} ({k['badge']})")
        print(f"   Nguồn đọc được: "
              f"{sum(1 for n in m['nguon'] if n['trang_thai'] == 'OK')}/{len(m['nguon'])}"
              f" · Ngoại lệ: {len(m['ngoai_le'])}")
    except Exception:
        traceback.print_exc()
        raise SystemExit("❌ Không tạo được CEO Cockpit.")


if __name__ == "__main__":
    main()
