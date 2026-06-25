#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ASO HCMP – Bộ chuyển đổi dữ liệu hằng tháng
============================================
Chuyển file Excel ASO sang JSON nén (.json.gz) để website đọc.

CÁCH DÙNG (mỗi tháng 1 lần):
  1) Đặt file Excel mới vào thư mục  data/   (vd: data/Data_ASO_HCMP.xlsx)
  2) Mở terminal tại thư mục dự án, chạy:
         python convert.py
  3) Script tạo ra  data/data.json.gz  và  data/meta.json
  4) Push 2 file đó lên GitHub là xong.

KHÔNG cần sửa code nếu file Excel giữ nguyên cấu trúc cột.
Nếu đổi tên file Excel, sửa biến SOURCE_XLSX bên dưới.
"""

import openpyxl, json, gzip, os, sys, datetime, re

# ----- CẤU HÌNH -----
SOURCE_XLSX = "data/Data_ASO_HCMP.xlsx"   # đổi tại đây nếu tên file khác
SHEET_NAME  = None                         # None = sheet đầu tiên
OUT_JSON_GZ = "data/data.json.gz"
OUT_META    = "data/meta.json"

# Các cột dùng để LỌC trên web (theo đúng header trong Excel)
FILTER_COLS = [
    "Group", "Tên SS", "DisName", "RouteName",
    "RouteType", "UrbanRural", "OutletTypeDetail",
    "OutletChannel", "Segment", "Phan Loai KH chi tiet",
]

def clean(v):
    if v is None:
        return ""
    if isinstance(v, str):
        return v.strip()
    if isinstance(v, datetime.datetime):
        return v.strftime("%Y-%m-%d")
    return v

def detect_months(headers):
    """Tìm các tháng có trong dữ liệu từ cột 'Đạt LRB <Mon>'<year>'."""
    months = []
    for h in headers:
        m = re.search(r"Đạt LRB\s+([A-Za-z]{3})'?(\d{2})", str(h))
        if m:
            months.append(f"{m.group(1)}'{m.group(2)}")
    return months

def main():
    if not os.path.exists(SOURCE_XLSX):
        print(f"[LỖI] Không tìm thấy file: {SOURCE_XLSX}")
        print("      Hãy đặt file Excel vào thư mục data/ rồi chạy lại.")
        sys.exit(1)

    print(f"Đang đọc {SOURCE_XLSX} ...")
    wb = openpyxl.load_workbook(SOURCE_XLSX, read_only=True, data_only=True)
    ws = wb[SHEET_NAME] if SHEET_NAME else wb.worksheets[0]

    it = ws.iter_rows(values_only=True)
    headers = [clean(h) if h is not None else f"col{i}" for i, h in enumerate(next(it))]

    data_rows = []
    for r in it:
        if all(c is None or c == "" for c in r):
            continue
        data_rows.append([clean(c) for c in r])

    print(f"  -> {len(data_rows):,} dòng, {len(headers)} cột")

    months = detect_months(headers)
    # build danh sách giá trị lọc (distinct, đã sort)
    idx = {h: i for i, h in enumerate(headers)}
    filters = {}
    for col in FILTER_COLS:
        if col in idx:
            i = idx[col]
            vals = sorted({str(row[i]) for row in data_rows if row[i] not in ("", None)})
            filters[col] = vals

    payload = {"headers": headers, "rows": data_rows}

    raw = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    with gzip.open(OUT_JSON_GZ, "wb", compresslevel=9) as f:
        f.write(raw)

    meta = {
        "updated_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "source_file": os.path.basename(SOURCE_XLSX),
        "n_rows": len(data_rows),
        "n_cols": len(headers),
        "months": months,
        "filter_cols": FILTER_COLS,
        "filters": filters,
        "headers": headers,
    }
    with open(OUT_META, "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False, indent=0)

    size_mb = os.path.getsize(OUT_JSON_GZ) / 1024 / 1024
    print(f"\n✓ Hoàn tất!")
    print(f"  data.json.gz : {size_mb:.1f} MB")
    print(f"  Các tháng    : {', '.join(months) if months else '(không phát hiện)'}")
    print(f"  Cập nhật lúc : {meta['updated_at']}")
    print(f"\nBước tiếp theo: push 2 file data/data.json.gz và data/meta.json lên GitHub.")

if __name__ == "__main__":
    main()
