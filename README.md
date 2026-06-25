# ASO HCMP – Customer Dashboard

Trang web tra cứu & theo dõi thông tin khách hàng (outlet) kênh TT & AFH – HCMP.
Chạy hoàn toàn tĩnh trên **GitHub Pages**, dữ liệu cập nhật **hằng tháng** từ file Excel.

3 màn hình:
- **Tổng hợp KPI** – % đạt chỉ tiêu LRB, đăng ký trưng bày, E-Frame, tủ lạnh, sản lượng LRB/Aqua/Tea, breakdown theo từng SS.
- **Danh sách outlet** – lọc theo Group / SS / Nhà phân phối / Route / Channel / Segment…, sắp xếp, tìm nhanh.
- **Tra cứu outlet** – gõ tên hoặc mã, xem hồ sơ 1 outlet với chỉ số theo từng tháng.

---

## 📁 Cấu trúc thư mục

```
aso-dashboard/
├── index.html          ← trang web (không cần sửa)
├── convert.py          ← script chuyển Excel → dữ liệu web (chạy mỗi tháng)
├── data/
│   ├── Data_ASO_HCMP.xlsx   ← file Excel gốc (KHÔNG đẩy lên GitHub)
│   ├── data.json.gz         ← dữ liệu web đã nén (tự sinh ra)
│   └── meta.json            ← thông tin tháng/bộ lọc (tự sinh ra)
├── .gitignore
└── README.md
```

---

## 🚀 Cài đặt lần đầu (1 lần duy nhất)

**Yêu cầu trên laptop:**
- [Python 3](https://www.python.org/downloads/) (khi cài tick chọn *Add to PATH*)
- [Git](https://git-scm.com/downloads)
- 1 tài khoản GitHub (miễn phí)

**Bước 1 – Cài thư viện đọc Excel** (mở Terminal / Command Prompt):
```bash
pip install openpyxl
```

**Bước 2 – Tạo repo trên GitHub**
1. Vào github.com → **New repository** → đặt tên ví dụ `aso-hcmp` → chọn **Public** → Create.
2. Trên laptop, mở terminal tại thư mục `aso-dashboard` và chạy:
```bash
git init
git add .
git commit -m "Khởi tạo ASO dashboard"
git branch -M main
git remote add origin https://github.com/<TÊN-GITHUB>/aso-hcmp.git
git push -u origin main
```

**Bước 3 – Bật GitHub Pages**
1. Vào repo trên GitHub → **Settings** → **Pages**.
2. Mục *Source* chọn branch **main**, thư mục **/ (root)** → **Save**.
3. Đợi ~1 phút, link sẽ hiện ở đầu trang:
   `https://<TÊN-GITHUB>.github.io/aso-hcmp/`
4. Gửi link này cho team. Xong.

> ⚠️ Repo **Public** nghĩa là ai có link đều xem được. Nếu data nhạy cảm, xem mục *Bảo mật* bên dưới.

---

## 🔄 Cập nhật dữ liệu HẰNG THÁNG (3 bước, ~2 phút)

Mỗi tháng khi có file Excel mới:

**1. Thay file Excel**
Copy file Excel mới vào thư mục `data/`, **đặt đúng tên** `Data_ASO_HCMP.xlsx` (ghi đè file cũ).
> Nếu file tháng mới có tên khác, hoặc mở `convert.py` sửa dòng `SOURCE_XLSX`, hoặc đổi tên file cho khớp.

**2. Chạy script chuyển đổi**
Mở terminal tại thư mục `aso-dashboard`, chạy:
```bash
python convert.py
```
Script tự đọc Excel, phát hiện các tháng, và sinh lại `data/data.json.gz` + `data/meta.json`.
Bạn sẽ thấy thông báo số dòng, danh sách tháng và thời điểm cập nhật.

**3. Đẩy lên GitHub**
```bash
git add data/data.json.gz data/meta.json
git commit -m "Cập nhật data thang <tháng/năm>"
git push
```
Sau ~1 phút trang web tự cập nhật. Team chỉ cần **tải lại trang (Ctrl+F5)**.

---

## 📋 Yêu cầu về file Excel mỗi tháng

Để không phải sửa code, file Excel mới cần **giữ nguyên cấu trúc cột** như file mẫu:
- Hàng đầu tiên là tiêu đề cột (header), dữ liệu bắt đầu từ hàng 2.
- Các cột dimension: `Group, Tên SS, DisName, DisCode, OutletCode, OutletName, RouteName, RouteType, UrbanRural, OutletTypeDetail, OutletChannel, Segment, Phan Loai KH chi tiet`…
- Các cột chỉ số theo tháng giữ đúng quy ước đặt tên, ví dụ:
  `Target Jun'26`, `Đạt LRB Jun'26`, `Jun'26 - LRB`, `Jun'26 - LRB - AQUA`, `Jun'26 - Tea`, `Đăng ký LRB Jun'26`.

Script **tự nhận diện tháng mới** qua các cột `Đạt LRB <Tháng>'<Năm>` — chỉ cần thêm cột đúng quy ước là dashboard tự hiện thêm tháng, **không phải sửa gì**.

> Nếu thêm/bớt cột bộ lọc, mở `convert.py` chỉnh danh sách `FILTER_COLS`.

---

## 🔐 Lưu ý bảo mật

- File Excel gốc **không** được đẩy lên GitHub (đã chặn trong `.gitignore`). Chỉ data đã trích xuất (`.json.gz`) được public.
- Repo Public = bất kỳ ai có link đều xem được dữ liệu trong `data.json.gz`.
- Nếu cần giới hạn người xem:
  - **Cách 1 (đơn giản):** đổi repo sang **Private**, nâng GitHub Pages (cần GitHub Team/Enterprise) hoặc dùng host nội bộ.
  - **Cách 2:** host file trên **SharePoint/OneDrive nội bộ PepsiCo** thay vì GitHub Pages — chỉ người trong công ty truy cập được.
  - Cân nhắc bỏ bớt cột nhạy cảm trong `convert.py` trước khi public.

---

## 🛠️ Xử lý sự cố nhanh

| Hiện tượng | Cách xử lý |
|---|---|
| Trang báo "Không tải được dữ liệu" | Kiểm tra đã `git push` cả `data.json.gz` và `meta.json` chưa |
| Thiếu tháng mới | Kiểm tra file Excel có cột `Đạt LRB <Tháng>'<Năm>` đúng quy ước |
| `convert.py` báo không tìm thấy file | Đặt đúng tên `Data_ASO_HCMP.xlsx` trong `data/`, hoặc sửa `SOURCE_XLSX` |
| Team thấy data cũ | Bảo họ nhấn **Ctrl + F5** (xóa cache) |
| `pip`/`git` báo "command not found" | Cài lại Python/Git và tick *Add to PATH* |
