# CEO Cockpit Web (mã nguồn deploy Render)

Web dashboard điều hành CEO Cockpit chạy 24/7, đọc dữ liệu thật từ Google
Sheet nguồn qua Service Account. Kho mã này **chỉ chứa mã nguồn**, không chứa
dữ liệu, API key hay bí mật.

## Thành phần

- `ceo_cockpit_web.py` — HTTP server (đọc dữ liệu, cache HTML, `/health`, Basic Auth).
- `ceo_cockpit.py` — dựng mô hình dữ liệu và giao diện CEO Cockpit.
- `sheet_reports.py` — bản gọn chỉ đọc Google Sheet báo cáo (dựng registry từ trang tổng quan).
- `checklist_manager.py` — bản gọn chỉ đọc Checklist tiến độ + Kế hoạch.
- `requirements-cockpit.txt` — gói Python tối thiểu.

## Cấu hình bắt buộc (đặt trên Render)

| Biến / Secret File | Ý nghĩa |
|---|---|
| Secret File `fb_sheet_sa.json` | Service Account JSON đọc Google Sheet |
| `GOOGLE_CREDENTIALS_FILE` | `/etc/secrets/fb_sheet_sa.json` |
| `TONG_QUAN_SHEET_ID` | ID Google Sheet `Tong_Quan_Bao_Cao` (dựng registry báo cáo) |
| `CHECKLIST_SPREADSHEET_ID` | ID Google Sheet Checklist tiến độ |
| `CEO_COCKPIT_SHEET_URL` | URL Google Sheet `CEO Cockpit` |
| `DRIVE_REPORTS_FOLDER_URL` | URL thư mục báo cáo trên Drive |
| `COCKPIT_USER` / `COCKPIT_PASSWORD` | Bảo vệ Basic Auth cho trang `/` |
| `COCKPIT_CACHE_SECONDS` | Thời gian cache HTML (mặc định 300 giây) |

`/health` không yêu cầu đăng nhập để UptimeRobot ping giữ dịch vụ thức 24/24.

## Chạy local

```bash
pip install -r requirements-cockpit.txt
set GOOGLE_CREDENTIALS_FILE=...\fb_sheet_sa.json
set SHEET_REPORTS_REGISTRY_FILE=...\sheet_reports_registry.json
set CHECKLIST_CONFIG_FILE=...\checklist_config.json
python ceo_cockpit_web.py --port 8080
# Mở http://127.0.0.1:8080/
```
