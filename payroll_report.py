# -*- coding: utf-8 -*-
"""
打工工時與薪資自動核對月報表（簡潔版 HTML 產生器）
大學《程式語言(一)》期末專題

功能特色：
1. 僅使用 Python 內建標準函式庫（csv、datetime、json、os、webbrowser），免安裝任何外部套件。
2. 若同目錄找不到 work_log.csv，會自動建立一份包含 10 筆測試資料的範例檔
   （涵蓋一般班、含休息扣時的長班、跨日班 22:00～02:00、國定假日雙倍薪班）。
3. 精準換算跨日工時、扣除休息分鐘數、計算一般薪資與國定假日雙倍加給，
   並透過 json.dumps(..., ensure_ascii=False) 嵌入單一獨立的 index.html。
4. 簡潔清爽、無多餘視覺裝飾的互動式介面（支援 RWD、GitHub Pages 單檔部署與列印 PDF）：
   - 頂部 4 張摘要卡片（本月預估總薪資、總工時、出勤天數、國定假日加給）
   - 月底薪資單對帳區（即時核對差額與異常提醒）
   - 出勤明細表格（篩選、收合式新增表單、刪除、列印／存成 PDF）
   - 前端調整時薪、匯入／匯出 CSV、localStorage 自動儲存與重置回範例資料

執行方式：
    python payroll_report.py
"""

# ============================================================
# A. 匯入 Python 內建標準函式庫（僅使用題目允許之 5 個模組）
# ============================================================
import csv
from datetime import datetime, timedelta
import json
import os
import webbrowser

# ============================================================
# B. 全域設定區（可依需求自訂預設基本時薪與月份標題）
# ============================================================
APP_TITLE = "打工工時與薪資月報表"
REPORT_MONTH_TITLE = "2026 年 10 月"
DEFAULT_HOURLY_WAGE = 196  # 預設基本時薪（新台幣／小時）

CSV_FILENAME = "work_log.csv"
HTML_FILENAME = "index.html"
STORAGE_KEY = "payroll_report_state_v1"

CSV_FIELDNAMES = [
    "date",
    "start_time",
    "end_time",
    "break_minutes",
    "is_holiday",
    "note",
]

WEEKDAY_LABELS = ["一", "二", "三", "四", "五", "六", "日"]

# 自動建立範例 work_log.csv 使用的 10 筆測試資料
SAMPLE_WORK_LOG = [
    {
        "date": "2026-10-02",
        "start_time": "18:00",
        "end_time": "22:00",
        "break_minutes": "0",
        "is_holiday": "N",
        "note": "平日晚班",
    },
    {
        "date": "2026-10-04",
        "start_time": "09:00",
        "end_time": "17:30",
        "break_minutes": "30",
        "is_holiday": "N",
        "note": "週末全天班（扣休30分）",
    },
    {
        "date": "2026-10-07",
        "start_time": "17:30",
        "end_time": "21:30",
        "break_minutes": "0",
        "is_holiday": "N",
        "note": "平日晚班",
    },
    {
        "date": "2026-10-09",
        "start_time": "22:00",
        "end_time": "02:00",
        "break_minutes": "0",
        "is_holiday": "N",
        "note": "跨日夜班（連假前夕盤點）",
    },
    {
        "date": "2026-10-10",
        "start_time": "10:00",
        "end_time": "18:30",
        "break_minutes": "30",
        "is_holiday": "Y",
        "note": "國慶日國定假日支援",
    },
    {
        "date": "2026-10-14",
        "start_time": "18:00",
        "end_time": "22:30",
        "break_minutes": "0",
        "is_holiday": "N",
        "note": "平日晚班",
    },
    {
        "date": "2026-10-17",
        "start_time": "09:00",
        "end_time": "18:00",
        "break_minutes": "60",
        "is_holiday": "N",
        "note": "週末長班（午休60分）",
    },
    {
        "date": "2026-10-21",
        "start_time": "22:30",
        "end_time": "03:00",
        "break_minutes": "30",
        "is_holiday": "N",
        "note": "跨日大夜班（進貨整理）",
    },
    {
        "date": "2026-10-25",
        "start_time": "12:00",
        "end_time": "17:00",
        "break_minutes": "0",
        "is_holiday": "Y",
        "note": "國定假日門市支援",
    },
    {
        "date": "2026-10-29",
        "start_time": "17:15",
        "end_time": "21:30",
        "break_minutes": "0",
        "is_holiday": "N",
        "note": "月底結帳晚班",
    },
]


# ============================================================
# C. CSV 讀寫與範例檔建立
# ============================================================
def ensure_sample_csv(csv_path: str) -> bool:
    """若班表 CSV 不存在則自動建立範例檔；回傳是否新建立。"""
    if os.path.exists(csv_path):
        return False

    with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_FIELDNAMES)
        writer.writeheader()
        writer.writerows(SAMPLE_WORK_LOG)
    return True


def load_csv_rows(csv_path: str) -> list[dict]:
    """讀取 CSV 班表（優先 UTF-8 BOM，若失敗則自動改用 Big5/cp950）。"""
    encodings = ("utf-8-sig", "cp950")
    last_error = None

    for enc in encodings:
        try:
            with open(csv_path, "r", encoding=enc, newline="") as f:
                reader = csv.DictReader(f)
                rows = []
                for row in reader:
                    if not row:
                        continue
                    cleaned = {
                        key: (str(val).strip() if val is not None else "")
                        for key, val in row.items()
                        if key is not None
                    }
                    if not any(cleaned.values()):
                        continue
                    rows.append(cleaned)
                return rows
        except UnicodeDecodeError as err:
            last_error = err

    raise ValueError(f"無法解析 CSV 檔案編碼（{csv_path}）：{last_error}")


# ============================================================
# D. 工時與薪資核心計算邏輯
# ============================================================
def round_twd(value: float) -> int:
    """非負金額四捨五入（採常見進位規則，與 JS Math.round 保持完全一致）。"""
    return int(round(value, 6) + 0.5)


def calculate_shift(raw_row: dict, hourly_wage: float, row_id: int) -> dict:
    """計算單筆班表的跨日判斷、實際工時與薪資明細。"""
    date_str = raw_row.get("date", "").strip()
    start_time = raw_row.get("start_time", "").strip()
    end_time = raw_row.get("end_time", "").strip()
    break_raw = raw_row.get("break_minutes", "0").strip()
    holiday_raw = raw_row.get("is_holiday", "N").strip().upper()
    note = raw_row.get("note", "").strip()

    start_dt = datetime.strptime(f"{date_str} {start_time}", "%Y-%m-%d %H:%M")
    end_dt = datetime.strptime(f"{date_str} {end_time}", "%Y-%m-%d %H:%M")

    # 跨日班判斷：下班時間小於上班時間，視為隔日下班
    is_overnight = end_dt < start_dt
    if is_overnight:
        end_dt += timedelta(days=1)

    raw_minutes = int((end_dt - start_dt).total_seconds() // 60)
    if raw_minutes <= 0:
        raise ValueError(
            f"第 {row_id} 筆班表（{date_str} {start_time}-{end_time}）上下班時間不可相同。"
        )

    break_minutes = max(0, int(break_raw or "0"))
    net_minutes = max(0, raw_minutes - break_minutes)
    work_hours = round(net_minutes / 60, 2)

    is_holiday = "Y" if holiday_raw == "Y" else "N"
    base_pay = round_twd(work_hours * hourly_wage)
    holiday_extra = base_pay if is_holiday == "Y" else 0
    daily_pay = base_pay + holiday_extra
    weekday = WEEKDAY_LABELS[start_dt.weekday()]

    return {
        "id": row_id,
        "date": date_str,
        "weekday": weekday,
        "start_time": start_time,
        "end_time": end_time,
        "break_minutes": break_minutes,
        "is_holiday": is_holiday,
        "is_overnight": is_overnight,
        "raw_minutes": raw_minutes,
        "net_minutes": net_minutes,
        "work_hours": work_hours,
        "base_pay": base_pay,
        "holiday_extra": holiday_extra,
        "daily_pay": daily_pay,
        "note": note,
    }


def process_records(raw_rows: list[dict], hourly_wage: float) -> list[dict]:
    """批次換算並依日期與上班時間排序，重新編號 id（1..N）。"""
    records = []
    for idx, row in enumerate(raw_rows, start=1):
        records.append(calculate_shift(row, hourly_wage, idx))

    records.sort(key=lambda r: (r["date"], r["start_time"]))
    for idx, record in enumerate(records, start=1):
        record["id"] = idx
    return records


def summarize_payroll(records: list[dict], hourly_wage: float) -> dict:
    """彙總本月出勤天數、總工時、一般薪資、國定假日加給與預估總薪資。"""
    attendance_days = len({r["date"] for r in records})
    shift_count = len(records)
    total_hours = round(sum(r["work_hours"] for r in records), 2)
    total_break_minutes = sum(r["break_minutes"] for r in records)
    overnight_count = sum(1 for r in records if r["is_overnight"])
    holiday_count = sum(1 for r in records if r["is_holiday"] == "Y")
    regular_pay = sum(r["base_pay"] for r in records)
    holiday_extra_pay = sum(r["holiday_extra"] for r in records)
    estimated_total_pay = sum(r["daily_pay"] for r in records)

    return {
        "hourly_wage": hourly_wage,
        "attendance_days": attendance_days,
        "shift_count": shift_count,
        "total_hours": total_hours,
        "total_break_minutes": total_break_minutes,
        "overnight_count": overnight_count,
        "holiday_count": holiday_count,
        "regular_pay": regular_pay,
        "holiday_extra_pay": holiday_extra_pay,
        "estimated_total_pay": estimated_total_pay,
    }


def to_safe_json(data: dict) -> str:
    """使用 json.dumps(..., ensure_ascii=False) 並跳脫 HTML 敏感字元避免破壞 script 標籤。"""
    raw_json = json.dumps(data, ensure_ascii=False, indent=2)
    return (
        raw_json.replace("<", "\\u003c")
        .replace(">", "\\u003e")
        .replace("&", "\\u0026")
    )


def escape_html_text(text: str) -> str:
    """安全跳脫嵌入 HTML 標籤內的純文字。"""
    return (
        str(text)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


# ============================================================
# E. 簡潔版單檔 HTML 組裝（CSS / Body / JS 分離，免跳脫大括號）
# ============================================================
def build_css() -> str:
    """回傳簡潔扁平風格 CSS（一般字串，不使用 f-string）。"""
    return """
    :root {
      --bg: #f8fafc;
      --surface: #ffffff;
      --surface-soft: #f8fafc;
      --text: #0f172a;
      --sub: #64748b;
      --border: #e2e8f0;
      --input-border: #cbd5e1;
      --primary: #2563eb;
      --primary-hover: #1d4ed8;
      --green-bg: #ecfdf5;
      --green-border: #a7f3d0;
      --green-text: #065f46;
      --red-bg: #fef2f2;
      --red-border: #fecaca;
      --red-text: #991b1b;
      --blue-bg: #eff6ff;
      --blue-border: #bfdbfe;
      --blue-text: #1e40af;
      --purple-bg: #f3e8ff;
      --purple-text: #6b21a8;
      --rose-bg: #ffe4e6;
      --rose-text: #be123c;
    }

    * {
      box-sizing: border-box;
      margin: 0;
      padding: 0;
    }

    body {
      font-family: "Noto Sans TC", "PingFang TC", "Microsoft JhengHei", system-ui, -apple-system, sans-serif;
      background: var(--bg);
      color: var(--text);
      line-height: 1.5;
      padding: 28px 16px 40px;
    }

    .container {
      max-width: 880px;
      margin: 0 auto;
      display: flex;
      flex-direction: column;
      gap: 16px;
    }

    /* 頂部單列標題與工具列 */
    .top-bar {
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: center;
      gap: 12px;
      padding: 4px 2px;
    }

    .title-group {
      display: flex;
      align-items: baseline;
      gap: 10px;
      flex-wrap: wrap;
    }

    .title-group h1 {
      font-size: 1.35rem;
      font-weight: 800;
      letter-spacing: -0.01em;
    }

    .month-label {
      font-size: 0.92rem;
      color: var(--sub);
      font-weight: 500;
    }

    .top-actions {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 8px;
    }

    .wage-inline {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      font-size: 0.85rem;
      color: var(--sub);
      font-weight: 600;
      margin-right: 4px;
    }

    .wage-inline input {
      width: 84px;
      padding: 6px 8px;
      border: 1px solid var(--input-border);
      border-radius: 8px;
      font-size: 0.9rem;
      font-weight: 700;
      color: var(--text);
      background: #ffffff;
      text-align: right;
      font-family: inherit;
    }

    .wage-inline input:focus {
      outline: none;
      border-color: var(--primary);
      box-shadow: 0 0 0 3px rgba(37, 99, 235, 0.12);
    }

    /* 按鈕 */
    .btn {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      padding: 6px 12px;
      border-radius: 8px;
      border: 1px solid var(--border);
      background: #ffffff;
      color: #334155;
      font-size: 0.84rem;
      font-weight: 600;
      cursor: pointer;
      font-family: inherit;
      white-space: nowrap;
      transition: background-color 0.15s ease, border-color 0.15s ease;
    }

    .btn:hover {
      background: #f1f5f9;
      border-color: var(--input-border);
    }

    .btn-primary {
      background: var(--primary);
      border-color: var(--primary);
      color: #ffffff;
    }

    .btn-primary:hover {
      background: var(--primary-hover);
      border-color: var(--primary-hover);
    }

    .btn-subtle {
      background: transparent;
      border-color: transparent;
      color: var(--sub);
      padding: 6px 8px;
    }

    .btn-subtle:hover {
      background: #e2e8f0;
      color: var(--text);
      border-color: transparent;
    }

    .btn-delete {
      background: transparent;
      border: none;
      color: var(--sub);
      font-size: 0.82rem;
      font-weight: 600;
      cursor: pointer;
      padding: 3px 6px;
      border-radius: 6px;
      font-family: inherit;
    }

    .btn-delete:hover {
      background: var(--red-bg);
      color: var(--red-text);
    }

    /* 平面白卡片 */
    .card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 12px;
      padding: 18px 20px;
      box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
    }

    .section-title {
      font-size: 0.96rem;
      font-weight: 700;
      color: var(--text);
      margin-bottom: 12px;
    }

    /* 頂部 4 張摘要卡片 */
    .stats-grid {
      display: grid;
      grid-template-columns: repeat(4, minmax(0, 1fr));
      gap: 12px;
    }

    .stat-card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 12px;
      padding: 15px 16px;
      box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
      display: flex;
      flex-direction: column;
      gap: 4px;
    }

    .stat-label {
      font-size: 0.8rem;
      color: var(--sub);
      font-weight: 600;
    }

    .stat-value {
      font-size: 1.42rem;
      font-weight: 800;
      color: var(--text);
      font-variant-numeric: tabular-nums;
      letter-spacing: -0.02em;
    }

    .stat-value.primary {
      color: var(--primary);
    }

    .stat-sub {
      font-size: 0.78rem;
      color: var(--sub);
    }

    /* 月底薪資單對帳區 */
    .reconcile-grid {
      display: grid;
      grid-template-columns: repeat(4, minmax(0, 1fr));
      gap: 12px;
      align-items: end;
    }

    .field {
      display: flex;
      flex-direction: column;
      gap: 4px;
      min-width: 0;
    }

    .field label {
      font-size: 0.8rem;
      font-weight: 600;
      color: #475569;
    }

    .field input,
    .field select {
      width: 100%;
      padding: 8px 10px;
      border: 1px solid var(--input-border);
      border-radius: 8px;
      font-size: 0.9rem;
      color: var(--text);
      background: #ffffff;
      font-family: inherit;
    }

    .field input:focus,
    .field select:focus {
      outline: none;
      border-color: var(--primary);
      box-shadow: 0 0 0 3px rgba(37, 99, 235, 0.12);
    }

    .metric-box {
      padding: 8px 12px;
      border-radius: 8px;
      background: var(--surface-soft);
      border: 1px solid var(--border);
    }

    .metric-label {
      font-size: 0.76rem;
      color: var(--sub);
      font-weight: 600;
    }

    .metric-value {
      font-size: 1.08rem;
      font-weight: 800;
      color: var(--text);
      font-variant-numeric: tabular-nums;
      margin-top: 1px;
    }

    .metric-value.ok {
      color: var(--green-text);
    }

    .metric-value.short {
      color: var(--red-text);
    }

    .reconcile-status {
      margin-top: 12px;
      padding: 9px 12px;
      border-radius: 8px;
      font-size: 0.88rem;
      font-weight: 600;
      color: var(--sub);
      background: var(--surface-soft);
      border: 1px solid var(--border);
    }

    .reconcile-status.ok {
      background: var(--green-bg);
      border-color: var(--green-border);
      color: var(--green-text);
    }

    .reconcile-status.short {
      background: var(--red-bg);
      border-color: var(--red-border);
      color: var(--red-text);
    }

    .reconcile-status.over {
      background: var(--blue-bg);
      border-color: var(--blue-border);
      color: var(--blue-text);
    }

    /* 出勤明細卡片工具列 */
    .table-toolbar {
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: center;
      gap: 10px;
      margin-bottom: 14px;
    }

    .filter-group {
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
    }

    .filter-btn {
      padding: 5px 12px;
      border-radius: 999px;
      border: 1px solid var(--border);
      background: #ffffff;
      color: #475569;
      font-size: 0.82rem;
      font-weight: 600;
      cursor: pointer;
      font-family: inherit;
      transition: all 0.15s ease;
    }

    .filter-btn:hover {
      background: #f1f5f9;
    }

    .filter-btn.active {
      background: var(--text);
      border-color: var(--text);
      color: #ffffff;
    }

    .toolbar-actions {
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
    }

    /* 可收合的新增班表表單 */
    .add-panel {
      display: none;
      background: var(--surface-soft);
      border: 1px solid var(--border);
      border-radius: 10px;
      padding: 14px;
      margin-bottom: 14px;
    }

    .add-panel.open {
      display: block;
    }

    .add-grid {
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 10px;
    }

    .add-footer {
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: center;
      gap: 10px;
      margin-top: 12px;
    }

    .add-hint {
      font-size: 0.8rem;
      color: var(--purple-text);
      font-weight: 600;
      min-height: 18px;
    }

    .add-btns {
      display: flex;
      gap: 8px;
    }

    .form-error {
      display: none;
      margin-top: 10px;
      padding: 8px 10px;
      border-radius: 8px;
      background: var(--red-bg);
      border: 1px solid var(--red-border);
      color: var(--red-text);
      font-size: 0.84rem;
      font-weight: 600;
    }

    .form-error.show {
      display: block;
    }

    /* 出勤明細表格（精簡 7 欄） */
    .table-wrap {
      width: 100%;
      overflow-x: auto;
    }

    table {
      width: 100%;
      border-collapse: collapse;
      min-width: 640px;
      font-size: 0.88rem;
    }

    thead th {
      text-align: left;
      font-size: 0.78rem;
      font-weight: 700;
      color: var(--sub);
      padding: 9px 10px;
      border-bottom: 1px solid var(--border);
      white-space: nowrap;
    }

    tbody td {
      padding: 11px 10px;
      border-bottom: 1px solid #f1f5f9;
      vertical-align: middle;
    }

    tbody tr:last-child td {
      border-bottom: none;
    }

    tbody tr:hover {
      background: #f8fafc;
    }

    .num {
      text-align: right;
      font-variant-numeric: tabular-nums;
      white-space: nowrap;
    }

    .nowrap {
      white-space: nowrap;
    }

    .weekday {
      color: var(--sub);
      font-size: 0.8rem;
      margin-left: 4px;
    }

    .pay-cell {
      font-weight: 700;
      color: var(--text);
    }

    .badge {
      display: inline-block;
      padding: 1px 7px;
      border-radius: 999px;
      font-size: 0.72rem;
      font-weight: 700;
      vertical-align: middle;
    }

    .badge-overnight {
      background: var(--purple-bg);
      color: var(--purple-text);
      margin-left: 6px;
    }

    .badge-holiday {
      background: var(--rose-bg);
      color: var(--rose-text);
      margin-right: 6px;
    }

    .note-cell {
      color: #334155;
      max-width: 240px;
      word-break: break-word;
    }

    .empty-row td {
      text-align: center;
      color: var(--sub);
      padding: 28px 12px;
    }

    /* 簡短提示訊息 */
    .toast {
      position: fixed;
      bottom: 20px;
      left: 50%;
      transform: translateX(-50%) translateY(10px);
      background: #0f172a;
      color: #ffffff;
      padding: 8px 16px;
      border-radius: 999px;
      font-size: 0.84rem;
      font-weight: 600;
      opacity: 0;
      pointer-events: none;
      transition: opacity 0.2s ease, transform 0.2s ease;
      z-index: 99;
      max-width: calc(100vw - 32px);
      text-align: center;
    }

    .toast.show {
      opacity: 1;
      transform: translateX(-50%) translateY(0);
    }

    /* RWD */
    @media (max-width: 720px) {
      body {
        padding: 16px 12px 32px;
      }

      .stats-grid,
      .reconcile-grid {
        grid-template-columns: repeat(2, minmax(0, 1fr));
      }

      .add-grid {
        grid-template-columns: repeat(2, minmax(0, 1fr));
      }

      .stat-value {
        font-size: 1.24rem;
      }

      .card {
        padding: 15px 14px;
      }
    }

    @media (max-width: 480px) {
      .add-grid {
        grid-template-columns: 1fr;
      }

      .top-actions {
        width: 100%;
      }
    }

    /* 列印／存成 PDF */
    @media print {
      @page {
        size: A4 portrait;
        margin: 12mm;
      }

      body {
        background: #ffffff;
        padding: 0;
      }

      .card,
      .stat-card {
        box-shadow: none;
        break-inside: avoid;
      }

      .no-print,
      .col-actions,
      .toast {
        display: none !important;
      }

      .table-wrap {
        overflow: visible;
      }

      table {
        min-width: 0;
        font-size: 0.82rem;
      }
    }
    """


def build_body(app_title: str, report_month: str, default_hourly_wage: int) -> str:
    """回傳簡潔版 HTML 主體結構。"""
    safe_title = escape_html_text(app_title)
    safe_month = escape_html_text(report_month)
    return f"""
  <div class="container">
    <!-- 單列標題與工具列 -->
    <header class="top-bar">
      <div class="title-group">
        <h1>{safe_title}</h1>
        <span class="month-label" id="monthLabel">{safe_month}</span>
      </div>
      <div class="top-actions no-print">
        <label class="wage-inline" for="hourlyWageInput">
          時薪 NT$
          <input type="number" id="hourlyWageInput" min="1" step="1" value="{default_hourly_wage}">
        </label>
        <button type="button" class="btn" id="importCsvBtn">匯入 CSV</button>
        <input type="file" id="csvFileInput" accept=".csv,text/csv" hidden>
        <button type="button" class="btn" id="exportCsvBtn">匯出 CSV</button>
        <button type="button" class="btn btn-subtle" id="resetDataBtn">重置回範例資料</button>
      </div>
    </header>

    <!-- 頂部摘要卡片（4 格） -->
    <section class="stats-grid" aria-label="本月薪資與工時摘要">
      <div class="stat-card">
        <span class="stat-label">本月預估總薪資</span>
        <span class="stat-value primary" id="statTotalPay">NT$ 0</span>
        <span class="stat-sub" id="statTotalPaySub">一般薪資 NT$ 0</span>
      </div>
      <div class="stat-card">
        <span class="stat-label">總工時（小時）</span>
        <span class="stat-value" id="statTotalHours">0.00</span>
      </div>
      <div class="stat-card">
        <span class="stat-label">出勤天數</span>
        <span class="stat-value" id="statAttendanceDays">0 天</span>
      </div>
      <div class="stat-card">
        <span class="stat-label">國定假日加給</span>
        <span class="stat-value" id="statHolidayExtra">NT$ 0</span>
      </div>
    </section>

    <!-- 月底薪資單對帳 -->
    <section class="card" aria-label="月底薪資單對帳">
      <h2 class="section-title">月底薪資單對帳</h2>
      <div class="reconcile-grid">
        <div class="field">
          <label for="deductionInput">勞健保／自訂扣款</label>
          <input type="number" id="deductionInput" min="0" step="1" value="0" placeholder="0">
        </div>
        <div class="field">
          <label for="actualPaidInput">實際入帳金額（薪資單）</label>
          <input type="number" id="actualPaidInput" min="0" step="1" placeholder="輸入實領金額">
        </div>
        <div class="metric-box">
          <div class="metric-label">應領淨額</div>
          <div class="metric-value" id="netExpectedValue">NT$ 0</div>
        </div>
        <div class="metric-box">
          <div class="metric-label">實際入帳差額</div>
          <div class="metric-value" id="diffValue">—</div>
        </div>
      </div>
      <div class="reconcile-status" id="reconcileBanner">輸入薪資單「實際入帳金額」即可自動核對差額</div>
    </section>

    <!-- 出勤明細與可收合新增表單 -->
    <section class="card" aria-label="出勤明細">
      <div class="table-toolbar">
        <div class="filter-group no-print" role="tablist" aria-label="班表篩選">
          <button type="button" class="filter-btn active" data-filter="all" id="filterAllBtn">全部</button>
          <button type="button" class="filter-btn" data-filter="holiday" id="filterHolidayBtn">僅看國定假日</button>
          <button type="button" class="filter-btn" data-filter="overnight" id="filterOvernightBtn">僅看跨日班</button>
        </div>
        <div class="toolbar-actions no-print">
          <button type="button" class="btn btn-primary" id="toggleAddFormBtn">＋ 新增班表紀錄</button>
          <button type="button" class="btn" id="printBtn">列印／存成 PDF</button>
        </div>
      </div>

      <!-- 收合式新增班表表單 -->
      <div class="add-panel no-print" id="addFormPanel">
        <form id="addShiftForm" novalidate>
          <div class="add-grid">
            <div class="field">
              <label for="shiftDate">日期</label>
              <input type="date" id="shiftDate" required>
            </div>
            <div class="field">
              <label for="shiftStart">上班時間</label>
              <input type="time" id="shiftStart" value="18:00" required>
            </div>
            <div class="field">
              <label for="shiftEnd">下班時間</label>
              <input type="time" id="shiftEnd" value="22:00" required>
            </div>
            <div class="field">
              <label for="shiftBreak">休息扣時(分)</label>
              <input type="number" id="shiftBreak" min="0" step="5" value="0">
            </div>
            <div class="field">
              <label for="shiftHoliday">國定假日</label>
              <select id="shiftHoliday">
                <option value="N">否（1x）</option>
                <option value="Y">是（2x）</option>
              </select>
            </div>
            <div class="field">
              <label for="shiftNote">備註</label>
              <input type="text" id="shiftNote" placeholder="例如：晚班、支援">
            </div>
          </div>
          <div class="add-footer">
            <span class="add-hint" id="overnightHint"></span>
            <div class="add-btns">
              <button type="button" class="btn" id="cancelAddBtn">取消</button>
              <button type="submit" class="btn btn-primary">儲存新增</button>
            </div>
          </div>
          <div class="form-error" id="formError" role="alert"></div>
        </form>
      </div>

      <!-- 精簡 7 欄出勤明細表 -->
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>日期</th>
              <th>上下班時間</th>
              <th class="num">休息扣時</th>
              <th class="num">實際工時</th>
              <th class="num">當日薪資</th>
              <th>備註</th>
              <th class="col-actions" style="text-align: center;">操作</th>
            </tr>
          </thead>
          <tbody id="shiftTableBody"></tbody>
        </table>
      </div>
    </section>
  </div>

  <div class="toast" id="toastBar" role="status" aria-live="polite"></div>
    """


def build_script() -> str:
    """回傳內嵌 JavaScript（使用 raw string，避免跳脫大括號與正則表達式）。"""
    return r"""
    (function () {
      "use strict";

      const STORAGE_KEY = INITIAL_DATA.storage_key || "payroll_report_state_v1";
      const WEEKDAY_LABELS = ["日", "一", "二", "三", "四", "五", "六"];
      const CSV_HEADERS = ["date", "start_time", "end_time", "break_minutes", "is_holiday", "note"];

      const els = {
        monthLabel: document.getElementById("monthLabel"),
        hourlyWageInput: document.getElementById("hourlyWageInput"),
        importCsvBtn: document.getElementById("importCsvBtn"),
        csvFileInput: document.getElementById("csvFileInput"),
        exportCsvBtn: document.getElementById("exportCsvBtn"),
        resetDataBtn: document.getElementById("resetDataBtn"),
        statTotalPay: document.getElementById("statTotalPay"),
        statTotalPaySub: document.getElementById("statTotalPaySub"),
        statTotalHours: document.getElementById("statTotalHours"),
        statAttendanceDays: document.getElementById("statAttendanceDays"),
        statHolidayExtra: document.getElementById("statHolidayExtra"),
        deductionInput: document.getElementById("deductionInput"),
        actualPaidInput: document.getElementById("actualPaidInput"),
        netExpectedValue: document.getElementById("netExpectedValue"),
        diffValue: document.getElementById("diffValue"),
        reconcileBanner: document.getElementById("reconcileBanner"),
        filterAllBtn: document.getElementById("filterAllBtn"),
        filterHolidayBtn: document.getElementById("filterHolidayBtn"),
        filterOvernightBtn: document.getElementById("filterOvernightBtn"),
        toggleAddFormBtn: document.getElementById("toggleAddFormBtn"),
        printBtn: document.getElementById("printBtn"),
        addFormPanel: document.getElementById("addFormPanel"),
        addShiftForm: document.getElementById("addShiftForm"),
        cancelAddBtn: document.getElementById("cancelAddBtn"),
        shiftDate: document.getElementById("shiftDate"),
        shiftStart: document.getElementById("shiftStart"),
        shiftEnd: document.getElementById("shiftEnd"),
        shiftBreak: document.getElementById("shiftBreak"),
        shiftHoliday: document.getElementById("shiftHoliday"),
        shiftNote: document.getElementById("shiftNote"),
        overnightHint: document.getElementById("overnightHint"),
        formError: document.getElementById("formError"),
        shiftTableBody: document.getElementById("shiftTableBody"),
        toastBar: document.getElementById("toastBar"),
      };

      let state = createDefaultState();
      let currentFilter = "all";
      let toastTimer = null;

      function createDefaultState() {
        return {
          hourlyWage: Number(INITIAL_DATA.default_hourly_wage) || 196,
          deduction: 0,
          actualPaid: "",
          rawRecords: (INITIAL_DATA.records || []).map(function (r) {
            return {
              date: r.date,
              start_time: r.start_time,
              end_time: r.end_time,
              break_minutes: Number(r.break_minutes) || 0,
              is_holiday: r.is_holiday === "Y" ? "Y" : "N",
              note: r.note || "",
            };
          }),
        };
      }

      function loadState() {
        try {
          const savedRaw = localStorage.getItem(STORAGE_KEY);
          if (!savedRaw) return;
          const saved = JSON.parse(savedRaw);
          if (!saved || !Array.isArray(saved.rawRecords)) return;

          state.hourlyWage = Number(saved.hourlyWage) > 0
            ? Number(saved.hourlyWage)
            : Number(INITIAL_DATA.default_hourly_wage) || 196;
          state.deduction = Number(saved.deduction) >= 0 ? Math.round(Number(saved.deduction)) : 0;
          state.actualPaid = saved.actualPaid === "" || saved.actualPaid === null || saved.actualPaid === undefined
            ? ""
            : String(saved.actualPaid);
          state.rawRecords = saved.rawRecords.map(function (r) {
            return {
              date: String(r.date || "").trim(),
              start_time: String(r.start_time || "").trim(),
              end_time: String(r.end_time || "").trim(),
              break_minutes: Math.max(0, parseInt(r.break_minutes, 10) || 0),
              is_holiday: String(r.is_holiday || "N").trim().toUpperCase() === "Y" ? "Y" : "N",
              note: String(r.note || "").trim(),
            };
          }).filter(function (r) {
            return /^\d{4}-\d{2}-\d{2}$/.test(r.date) &&
              /^\d{2}:\d{2}$/.test(r.start_time) &&
              /^\d{2}:\d{2}$/.test(r.end_time);
          });
        } catch (_err) {
          state = createDefaultState();
        }
      }

      function saveState() {
        try {
          localStorage.setItem(STORAGE_KEY, JSON.stringify({
            hourlyWage: state.hourlyWage,
            deduction: state.deduction,
            actualPaid: state.actualPaid,
            rawRecords: state.rawRecords,
          }));
        } catch (_err) {
          // 瀏覽器停用 localStorage 時維持本次畫面資料
        }
      }

      function showToast(message) {
        els.toastBar.textContent = message;
        els.toastBar.classList.add("show");
        if (toastTimer) clearTimeout(toastTimer);
        toastTimer = setTimeout(function () {
          els.toastBar.classList.remove("show");
        }, 2400);
      }

      function formatCurrency(num) {
        return "NT$ " + Math.round(Number(num) || 0).toLocaleString("zh-TW");
      }

      function formatNumber(num) {
        return Math.round(Number(num) || 0).toLocaleString("zh-TW");
      }

      function roundHalfUp(value) {
        return Math.floor(Number(value.toFixed(6)) + 0.5);
      }

      function escapeHtml(str) {
        return String(str)
          .replace(/&/g, "&amp;")
          .replace(/</g, "&lt;")
          .replace(/>/g, "&gt;")
          .replace(/"/g, "&quot;")
          .replace(/'/g, "&#39;");
      }

      function timeToMinutes(hhmm) {
        const parts = String(hhmm).split(":");
        return (parseInt(parts[0], 10) * 60) + parseInt(parts[1], 10);
      }

      function getWeekdayLabel(dateStr) {
        const parts = String(dateStr).split("-");
        if (parts.length !== 3) return "";
        const d = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
        if (isNaN(d.getTime())) return "";
        return WEEKDAY_LABELS[d.getDay()];
      }

      function calculateShiftRecord(raw, hourlyWage, id) {
        const startMin = timeToMinutes(raw.start_time);
        let endMin = timeToMinutes(raw.end_time);
        const isOvernight = endMin < startMin;
        if (isOvernight) endMin += 1440;

        const rawMinutes = Math.max(0, endMin - startMin);
        const breakMinutes = Math.max(0, parseInt(raw.break_minutes, 10) || 0);
        const netMinutes = Math.max(0, rawMinutes - breakMinutes);
        const workHours = Number((netMinutes / 60).toFixed(2));
        const isHoliday = raw.is_holiday === "Y" ? "Y" : "N";
        const basePay = roundHalfUp(workHours * hourlyWage);
        const holidayExtra = isHoliday === "Y" ? basePay : 0;

        return {
          id: id,
          date: raw.date,
          weekday: getWeekdayLabel(raw.date),
          start_time: raw.start_time,
          end_time: raw.end_time,
          break_minutes: breakMinutes,
          is_holiday: isHoliday,
          is_overnight: isOvernight,
          work_hours: workHours,
          base_pay: basePay,
          holiday_extra: holidayExtra,
          daily_pay: basePay + holidayExtra,
          note: raw.note || "",
        };
      }

      function getComputedRecords() {
        const wage = state.hourlyWage > 0 ? state.hourlyWage : 196;
        const sorted = state.rawRecords.slice().sort(function (a, b) {
          if (a.date !== b.date) return a.date.localeCompare(b.date);
          return a.start_time.localeCompare(b.start_time);
        });
        return sorted.map(function (raw, idx) {
          return calculateShiftRecord(raw, wage, idx);
        });
      }

      function computeSummary(records) {
        const uniqueDates = new Set();
        let totalHours = 0;
        let regularPay = 0;
        let holidayExtraPay = 0;
        let estimatedTotalPay = 0;

        records.forEach(function (r) {
          uniqueDates.add(r.date);
          totalHours += r.work_hours;
          regularPay += r.base_pay;
          holidayExtraPay += r.holiday_extra;
          estimatedTotalPay += r.daily_pay;
        });

        return {
          attendanceDays: uniqueDates.size,
          totalHours: Number(totalHours.toFixed(2)),
          regularPay: regularPay,
          holidayExtraPay: holidayExtraPay,
          estimatedTotalPay: estimatedTotalPay,
        };
      }

      function renderReconciliation(estimatedTotalPay) {
        const deduction = Math.max(0, Math.round(Number(state.deduction) || 0));
        const netExpected = estimatedTotalPay - deduction;
        els.netExpectedValue.textContent = formatCurrency(netExpected);

        if (state.actualPaid === "" || state.actualPaid === null || state.actualPaid === undefined) {
          els.diffValue.textContent = "—";
          els.diffValue.className = "metric-value";
          els.reconcileBanner.className = "reconcile-status";
          els.reconcileBanner.textContent = "輸入薪資單「實際入帳金額」即可自動核對差額";
          return;
        }

        const actualPaid = Math.round(Number(state.actualPaid) || 0);
        const diff = actualPaid - netExpected;
        const absText = formatNumber(Math.abs(diff));

        if (diff === 0) {
          els.diffValue.textContent = "NT$ 0";
          els.diffValue.className = "metric-value ok";
          els.reconcileBanner.className = "reconcile-status ok";
          els.reconcileBanner.textContent = "✅ 對帳無誤";
        } else if (diff < 0) {
          els.diffValue.textContent = "-" + formatCurrency(Math.abs(diff));
          els.diffValue.className = "metric-value short";
          els.reconcileBanner.className = "reconcile-status short";
          els.reconcileBanner.textContent = "⚠️ 短少 " + absText + " 元，建議向雇主確認";
        } else {
          els.diffValue.textContent = "+" + formatCurrency(diff);
          els.diffValue.className = "metric-value ok";
          els.reconcileBanner.className = "reconcile-status over";
          els.reconcileBanner.textContent = "實際入帳多出 " + absText + " 元";
        }
      }

      function renderAll() {
        const records = getComputedRecords();
        const summary = computeSummary(records);

        els.statTotalPay.textContent = formatCurrency(summary.estimatedTotalPay);
        els.statTotalPaySub.textContent = "一般薪資 " + formatCurrency(summary.regularPay);
        els.statTotalHours.textContent = summary.totalHours.toFixed(2);
        els.statAttendanceDays.textContent = summary.attendanceDays + " 天";
        els.statHolidayExtra.textContent = formatCurrency(summary.holidayExtraPay);

        const filtered = records.filter(function (r) {
          if (currentFilter === "holiday") return r.is_holiday === "Y";
          if (currentFilter === "overnight") return r.is_overnight;
          return true;
        });

        if (filtered.length === 0) {
          const msg = records.length === 0
            ? "目前尚無班表紀錄，點擊「＋ 新增班表紀錄」或匯入 CSV。"
            : "此篩選條件下沒有符合的班表。";
          els.shiftTableBody.innerHTML =
            "<tr class=\"empty-row\"><td colspan=\"7\">" + escapeHtml(msg) + "</td></tr>";
        } else {
          els.shiftTableBody.innerHTML = filtered.map(function (r) {
            const overnightBadge = r.is_overnight
              ? "<span class=\"badge badge-overnight\">跨日</span>"
              : "";
            const holidayBadge = r.is_holiday === "Y"
              ? "<span class=\"badge badge-holiday\">國定假日 2x</span>"
              : "";
            const breakText = r.break_minutes > 0 ? r.break_minutes + " 分" : "—";
            const noteText = r.note ? escapeHtml(r.note) : (holidayBadge ? "" : "—");
            const deleteKey = escapeHtml(
              r.date + "|" + r.start_time + "|" + r.end_time + "|" +
              r.break_minutes + "|" + r.is_holiday + "|" + r.note
            );

            return (
              "<tr>" +
              "<td class=\"nowrap\">" + escapeHtml(r.date) +
                "<span class=\"weekday\">(" + escapeHtml(r.weekday) + ")</span></td>" +
              "<td class=\"nowrap\">" + escapeHtml(r.start_time) + " – " + escapeHtml(r.end_time) + overnightBadge + "</td>" +
              "<td class=\"num\">" + breakText + "</td>" +
              "<td class=\"num\">" + r.work_hours.toFixed(2) + "</td>" +
              "<td class=\"num pay-cell\">" + formatCurrency(r.daily_pay) + "</td>" +
              "<td class=\"note-cell\">" + holidayBadge + noteText + "</td>" +
              "<td class=\"col-actions\" style=\"text-align:center;\">" +
                "<button type=\"button\" class=\"btn-delete\" data-delete-key=\"" + deleteKey + "\">刪除</button>" +
              "</td>" +
              "</tr>"
            );
          }).join("");
        }

        renderReconciliation(summary.estimatedTotalPay);
      }

      function updateOvernightHint() {
        const start = els.shiftStart.value;
        const end = els.shiftEnd.value;
        if (start && end && timeToMinutes(end) < timeToMinutes(start)) {
          els.overnightHint.textContent = "跨日班，自動視為隔日下班";
        } else {
          els.overnightHint.textContent = "";
        }
      }

      function showFormError(msg) {
        if (!msg) {
          els.formError.textContent = "";
          els.formError.classList.remove("show");
          return;
        }
        els.formError.textContent = msg;
        els.formError.classList.add("show");
      }

      function toggleAddPanel(forceOpen) {
        const shouldOpen = typeof forceOpen === "boolean"
          ? forceOpen
          : !els.addFormPanel.classList.contains("open");
        els.addFormPanel.classList.toggle("open", shouldOpen);
        if (shouldOpen) {
          showFormError("");
          updateOvernightHint();
        }
      }

      function handleAddShift(event) {
        event.preventDefault();
        showFormError("");

        const dateVal = els.shiftDate.value.trim();
        const startVal = els.shiftStart.value.trim();
        const endVal = els.shiftEnd.value.trim();
        const breakVal = parseInt(els.shiftBreak.value, 10);
        const holidayVal = els.shiftHoliday.value === "Y" ? "Y" : "N";
        const noteVal = els.shiftNote.value.trim();

        if (!/^\d{4}-\d{2}-\d{2}$/.test(dateVal)) {
          showFormError("請選擇正確的日期。");
          return;
        }
        if (!/^\d{2}:\d{2}$/.test(startVal) || !/^\d{2}:\d{2}$/.test(endVal)) {
          showFormError("請輸入正確的上下班時間。");
          return;
        }
        if (startVal === endVal) {
          showFormError("上班時間與下班時間不可相同。");
          return;
        }

        const startMin = timeToMinutes(startVal);
        let endMin = timeToMinutes(endVal);
        if (endMin < startMin) endMin += 1440;
        const cleanBreak = isNaN(breakVal) ? 0 : breakVal;
        if (cleanBreak < 0 || cleanBreak >= endMin - startMin) {
          showFormError("休息扣時必須介於 0 與總時長之間。");
          return;
        }

        state.rawRecords.push({
          date: dateVal,
          start_time: startVal,
          end_time: endVal,
          break_minutes: cleanBreak,
          is_holiday: holidayVal,
          note: noteVal,
        });

        saveState();
        renderAll();
        els.shiftNote.value = "";
        toggleAddPanel(false);
        showToast("已新增班表");
      }

      function handleDeleteClick(event) {
        const btn = event.target.closest("[data-delete-key]");
        if (!btn) return;
        const key = btn.getAttribute("data-delete-key");
        const index = state.rawRecords.findIndex(function (r) {
          const itemKey = r.date + "|" + r.start_time + "|" + r.end_time + "|" +
            r.break_minutes + "|" + r.is_holiday + "|" + (r.note || "");
          return itemKey === key;
        });
        if (index === -1) return;
        state.rawRecords.splice(index, 1);
        saveState();
        renderAll();
        showToast("已刪除該筆班表");
      }

      function parseCsvText(text) {
        const cleanText = text.replace(/^\uFEFF/, "");
        const rows = [];
        let row = [];
        let cell = "";
        let inQuotes = false;

        for (let i = 0; i < cleanText.length; i += 1) {
          const ch = cleanText[i];
          const next = cleanText[i + 1];

          if (inQuotes) {
            if (ch === "\"" && next === "\"") {
              cell += "\"";
              i += 1;
            } else if (ch === "\"") {
              inQuotes = false;
            } else {
              cell += ch;
            }
          } else {
            if (ch === "\"") {
              inQuotes = true;
            } else if (ch === ",") {
              row.push(cell);
              cell = "";
            } else if (ch === "\r" && next === "\n") {
              row.push(cell);
              rows.push(row);
              row = [];
              cell = "";
              i += 1;
            } else if (ch === "\n" || ch === "\r") {
              row.push(cell);
              rows.push(row);
              row = [];
              cell = "";
            } else {
              cell += ch;
            }
          }
        }
        if (cell.length > 0 || row.length > 0) {
          row.push(cell);
          rows.push(row);
        }
        return rows.filter(function (r) {
          return r.some(function (v) { return String(v).trim() !== ""; });
        });
      }

      function handleImportCsv(event) {
        const file = event.target.files && event.target.files[0];
        if (!file) return;

        const reader = new FileReader();
        reader.onload = function () {
          try {
            const matrix = parseCsvText(String(reader.result || ""));
            if (matrix.length < 2) {
              showToast("匯入失敗：CSV 內容不足");
              return;
            }
            const header = matrix[0].map(function (h) { return String(h).trim(); });
            const missing = CSV_HEADERS.filter(function (col) { return header.indexOf(col) === -1; });
            if (missing.length > 0) {
              showToast("匯入失敗：缺少欄位 " + missing.join(", "));
              return;
            }

            const colIdx = {};
            CSV_HEADERS.forEach(function (col) { colIdx[col] = header.indexOf(col); });

            const imported = [];
            for (let i = 1; i < matrix.length; i += 1) {
              const r = matrix[i];
              const dateVal = String(r[colIdx.date] || "").trim();
              const startVal = String(r[colIdx.start_time] || "").trim();
              const endVal = String(r[colIdx.end_time] || "").trim();
              const breakVal = Math.max(0, parseInt(String(r[colIdx.break_minutes] || "0").trim(), 10) || 0);
              const holidayVal = String(r[colIdx.is_holiday] || "N").trim().toUpperCase() === "Y" ? "Y" : "N";
              const noteVal = String(r[colIdx.note] || "").trim();

              if (!/^\d{4}-\d{2}-\d{2}$/.test(dateVal) ||
                  !/^\d{2}:\d{2}$/.test(startVal) ||
                  !/^\d{2}:\d{2}$/.test(endVal) ||
                  startVal === endVal) {
                continue;
              }
              const startMin = timeToMinutes(startVal);
              let endMin = timeToMinutes(endVal);
              if (endMin < startMin) endMin += 1440;
              if (breakVal >= endMin - startMin) continue;

              imported.push({
                date: dateVal,
                start_time: startVal,
                end_time: endVal,
                break_minutes: breakVal,
                is_holiday: holidayVal,
                note: noteVal,
              });
            }

            if (imported.length === 0) {
              showToast("匯入失敗：沒有有效資料");
              return;
            }

            state.rawRecords = imported;
            saveState();
            renderAll();
            showToast("已匯入 " + imported.length + " 筆班表");
          } catch (_err) {
            showToast("匯入失敗：無法讀取檔案");
          }
        };
        reader.readAsText(file, "utf-8");
        event.target.value = "";
      }

      function escapeCsvCell(value) {
        const str = String(value === null || value === undefined ? "" : value);
        if (str.indexOf(",") !== -1 || str.indexOf("\"") !== -1 || str.indexOf("\n") !== -1 || str.indexOf("\r") !== -1) {
          return "\"" + str.replace(/"/g, "\"\"") + "\"";
        }
        return str;
      }

      function handleExportCsv() {
        const records = getComputedRecords();
        const lines = [CSV_HEADERS.join(",")];
        records.forEach(function (r) {
          lines.push([
            escapeCsvCell(r.date),
            escapeCsvCell(r.start_time),
            escapeCsvCell(r.end_time),
            escapeCsvCell(r.break_minutes),
            escapeCsvCell(r.is_holiday),
            escapeCsvCell(r.note),
          ].join(","));
        });

        const blob = new Blob(["\uFEFF" + lines.join("\r\n") + "\r\n"], { type: "text/csv;charset=utf-8;" });
        const url = URL.createObjectURL(blob);
        const link = document.createElement("a");
        link.href = url;
        link.download = "work_log.csv";
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        URL.revokeObjectURL(url);
        showToast("已匯出 work_log.csv");
      }

      function handleResetData() {
        if (!window.confirm("確定要重置回預設範例資料嗎？")) return;
        try {
          localStorage.removeItem(STORAGE_KEY);
        } catch (_err) {
          // 忽略瀏覽器限制
        }
        state = createDefaultState();
        syncInputsFromState();
        currentFilter = "all";
        updateFilterButtons();
        toggleAddPanel(false);
        renderAll();
        showToast("已重置回範例資料");
      }

      function syncInputsFromState() {
        els.hourlyWageInput.value = state.hourlyWage;
        els.deductionInput.value = state.deduction;
        els.actualPaidInput.value = state.actualPaid;
      }

      function updateFilterButtons() {
        [els.filterAllBtn, els.filterHolidayBtn, els.filterOvernightBtn].forEach(function (btn) {
          btn.classList.toggle("active", btn.getAttribute("data-filter") === currentFilter);
        });
      }

      function initDefaultShiftDate() {
        const records = getComputedRecords();
        if (records.length > 0) {
          els.shiftDate.value = records[records.length - 1].date;
        } else {
          const today = new Date();
          els.shiftDate.value = today.getFullYear() + "-" +
            String(today.getMonth() + 1).padStart(2, "0") + "-" +
            String(today.getDate()).padStart(2, "0");
        }
      }

      // 事件綁定
      els.hourlyWageInput.addEventListener("input", function () {
        const val = parseFloat(els.hourlyWageInput.value);
        if (val > 0) {
          state.hourlyWage = val;
          saveState();
          renderAll();
        }
      });

      els.deductionInput.addEventListener("input", function () {
        const val = parseFloat(els.deductionInput.value);
        state.deduction = val >= 0 ? Math.round(val) : 0;
        saveState();
        renderAll();
      });

      els.actualPaidInput.addEventListener("input", function () {
        const raw = els.actualPaidInput.value.trim();
        state.actualPaid = raw === "" ? "" : String(Math.max(0, Math.round(parseFloat(raw) || 0)));
        saveState();
        renderAll();
      });

      els.toggleAddFormBtn.addEventListener("click", function () {
        toggleAddPanel();
      });
      els.cancelAddBtn.addEventListener("click", function () {
        toggleAddPanel(false);
      });
      els.shiftStart.addEventListener("input", updateOvernightHint);
      els.shiftEnd.addEventListener("input", updateOvernightHint);
      els.addShiftForm.addEventListener("submit", handleAddShift);
      els.shiftTableBody.addEventListener("click", handleDeleteClick);

      [els.filterAllBtn, els.filterHolidayBtn, els.filterOvernightBtn].forEach(function (btn) {
        btn.addEventListener("click", function () {
          currentFilter = btn.getAttribute("data-filter");
          updateFilterButtons();
          renderAll();
        });
      });

      els.printBtn.addEventListener("click", function () {
        window.print();
      });
      els.importCsvBtn.addEventListener("click", function () {
        els.csvFileInput.click();
      });
      els.csvFileInput.addEventListener("change", handleImportCsv);
      els.exportCsvBtn.addEventListener("click", handleExportCsv);
      els.resetDataBtn.addEventListener("click", handleResetData);

      // 初始化
      loadState();
      syncInputsFromState();
      initDefaultShiftDate();
      renderAll();
    })();
    """


def build_html(payload: dict) -> str:
    """組裝完整單檔 index.html。"""
    initial_json = to_safe_json(payload)
    css = build_css()
    body = build_body(
        payload["app_title"],
        payload["report_month"],
        payload["default_hourly_wage"],
    )
    script = build_script()

    return (
        "<!DOCTYPE html>\n"
        "<html lang=\"zh-Hant\">\n"
        "<head>\n"
        "  <meta charset=\"UTF-8\">\n"
        "  <meta name=\"viewport\" content=\"width=device-width, initial-scale=1.0\">\n"
        f"  <title>{escape_html_text(payload['app_title'])}（{escape_html_text(payload['report_month'])}）</title>\n"
        f"  <style>{css}\n  </style>\n"
        "</head>\n"
        "<body>\n"
        f"{body}\n"
        "  <script>\n"
        f"    const INITIAL_DATA = {initial_json};\n"
        f"{script}\n"
        "  </script>\n"
        "</body>\n"
        "</html>\n"
    )


# ============================================================
# F. 主程式入口
# ============================================================
def print_console_summary(csv_path: str, html_path: str, created_sample: bool, summary: dict) -> None:
    """在終端機印出本月工時與薪資核對彙總資訊。"""
    print("=" * 60)
    print(f"  {APP_TITLE}（{REPORT_MONTH_TITLE}）")
    print("=" * 60)
    if created_sample:
        print(f"[建立範例] 找不到 {CSV_FILENAME}，已自動建立 10 筆測試班表。")
    print(f"班表來源：{csv_path}")
    print(f"輸出網頁：{html_path}")
    print("-" * 60)
    print(f"預設時薪：{DEFAULT_HOURLY_WAGE:,} 元／小時")
    print(f"出勤天數：{summary['attendance_days']} 天（共 {summary['shift_count']} 筆班表）")
    print(f"總工時  ：{summary['total_hours']:.2f} 小時（休息扣時 {summary['total_break_minutes']} 分鐘）")
    print(f"跨日班數：{summary['overnight_count']} 筆")
    print(f"國定假日：{summary['holiday_count']} 筆")
    print(f"一般薪資：NT$ {summary['regular_pay']:,}")
    print(f"假日加給：NT$ {summary['holiday_extra_pay']:,}")
    print(f"預估總薪：NT$ {summary['estimated_total_pay']:,}")
    print("=" * 60)


def open_in_browser(file_path: str) -> None:
    """自動以系統預設瀏覽器開啟產出的 index.html。"""
    try:
        file_url = "file:///" + os.path.abspath(file_path).replace(os.sep, "/").lstrip("/")
        webbrowser.open(file_url)
    except Exception as err:
        print(f"[提醒] 無法自動開啟瀏覽器（{err}），請手動雙擊開啟：{file_path}")


def main() -> None:
    """主程式：確保 CSV 存在 -> 計算工時薪資 -> 輸出 index.html -> 開啟瀏覽器。"""
    base_dir = os.path.dirname(os.path.abspath(__file__))
    csv_path = os.path.join(base_dir, CSV_FILENAME)
    html_path = os.path.join(base_dir, HTML_FILENAME)

    created_sample = ensure_sample_csv(csv_path)
    raw_rows = load_csv_rows(csv_path)
    records = process_records(raw_rows, DEFAULT_HOURLY_WAGE)
    summary = summarize_payroll(records, DEFAULT_HOURLY_WAGE)

    payload = {
        "app_title": APP_TITLE,
        "report_month": REPORT_MONTH_TITLE,
        "default_hourly_wage": DEFAULT_HOURLY_WAGE,
        "storage_key": STORAGE_KEY,
        "summary": summary,
        "records": records,
    }

    html_content = build_html(payload)
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html_content)

    print_console_summary(csv_path, html_path, created_sample, summary)
    open_in_browser(html_path)


if __name__ == "__main__":
    main()
