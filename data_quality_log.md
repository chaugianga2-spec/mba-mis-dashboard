# Nhật Ký Kiểm Toán & Làm Sạch Dữ Liệu (Data Quality Audit Log)

- **Tệp dữ liệu gốc:** `MBA_MIS_DuLieu_Kho_StarSchema.xlsx` (sheet xử lý: `Fact_XuatKho`)
- **Tệp dữ liệu đã làm sạch:** `data/cleaned/MBA_MIS_DuLieu_Kho_StarSchema_Cleaned.xlsx`
- **Script thực thi:** `scripts/etl_clean_and_verify.py`
- **Phạm vi kỳ dữ liệu:** `2025-01-01` đến `2025-06-30` (6 tháng)
- **Nguyên tắc kiểm toán (AI Audit):** Chỉ thực hiện đúng 5 quy tắc làm sạch theo thứ tự quy định; không tự ý chỉnh sửa số liệu gốc ngoài 5 quy tắc.

---

## 1. Tổng Quan Trước và Sau Làm Sạch (`Fact_XuatKho`)

| Chỉ tiêu | Trước làm sạch (Raw Excel VLOOKUP) | Sau làm sạch (Clean) | Chênh lệch (Sau - Trước) |
| :--- | ---: | ---: | ---: |
| Số dòng giao dịch | 1,000 | 992 | -8 |
| Tổng số lượng xuất (`So_Luong`) | 4,493 | 4,023 | -470 |
| Tổng doanh thu xuất (`Thanh_Tien`, VNĐ) | 2,783,394,000 | 2,578,735,000 | -204,659,000 |
| Số dòng bị lỗi `#N/A` khi VLOOKUP | 10 | 0 | -10 |
| Tổng số dòng lỗi đã xử lý | — | **48** (duy nhất: 48) | 8 dòng loại bỏ, 40 dòng chuẩn hóa giữ lại |

> **Ghi chú đối chiếu:** Trong tệp Excel gốc, 10 dòng có dấu cách thừa ở `Ma_Hang` khiến công thức `VLOOKUP(..., FALSE)` trả về `#N/A` (không cộng được vào doanh thu ban đầu). Bước 1 khôi phục lại doanh thu hợp lệ của 10 dòng này trước khi Bước 3 và Bước 4 loại bỏ các dòng trùng lặp và ngoại lai.

---

## 2. Chi Tiết Từng Bước Làm Sạch (Theo Đúng Thứ Tự 1 → 5)

| Bước | Quy tắc làm sạch | Số dòng bị ảnh hưởng | Dòng (Trước → Sau) | Chênh lệch SL | Chênh lệch Doanh thu (VNĐ) |
| :---: | :--- | ---: | :---: | ---: | ---: |
| 1 | Chuẩn hóa chuỗi `Ma_Hang` (strip) & Ánh xạ lại từ `Dim_HangHoa` | 10 | 1,000 → 1,000 | +0 | +7,961,000 |
| 2 | Chuẩn hóa cột `Ngay_Xuat` về chuẩn `YYYY-MM-DD` | 10 | 1,000 → 1,000 | +0 | +0 |
| 3 | Loại bỏ các dòng trùng lặp hoàn toàn 100% (`drop_duplicates`) | 6 | 1,000 → 994 | -25 | -10,570,000 |
| 4 | Loại bỏ giá trị ngoại lai cột `So_Luong` (`<= 0` hoặc `> 100`) | 2 | 994 → 992 | -445 | -202,050,000 |
| 5 | Điền khuyết cột `Kenh_Phan_Phoi_Hoac_Bo_Phan` bằng `"Chưa phân loại"` | 20 | 992 → 992 | +0 | +0 |

### Bước 1: Chuẩn hóa chuỗi `Ma_Hang` (strip) & Ánh xạ lại từ `Dim_HangHoa`
- **Số dòng bị ảnh hưởng:** `10` dòng
- **Cách xử lý:** Loại bỏ khoảng trắng thừa đầu/cuối ở `Ma_Hang`; ánh xạ lại `Ten_Hang`, `Nhom_Hang`, `Don_Vi`, `Don_Gia` (`Gia_Xuat`), `Gia_Nhap` từ `Dim_HangHoa` và tính lại `Thanh_Tien = So_Luong * Don_Gia`. Khôi phục hoàn toàn 10 dòng trước đó bị lỗi `#N/A` do VLOOKUP không khớp.
- **Tác động số lượng:** `4,493` → `4,493` (chênh lệch: `+0`)
- **Tác động doanh thu:** `2,783,394,000` VNĐ → `2,791,355,000` VNĐ (chênh lệch: `+7,961,000` VNĐ)

| Dòng Excel | Số phiếu | `Ma_Hang` gốc | `Ma_Hang` sau strip | Số lượng | Doanh thu khôi phục (VNĐ) |
| :---: | :---: | :---: | :---: | ---: | ---: |
| 24 | XK0023 | `' HH004'` | `HH004` | 1 | 5,200,000 |
| 30 | XK0029 | `'HH020 '` | `HH020` | 5 | 425,000 |
| 166 | XK0165 | `' HH002 '` | `HH002` | 1 | 450,000 |
| 320 | XK0317 | `' HH020'` | `HH020` | 2 | 170,000 |
| 612 | XK0606 | `'HH008 '` | `HH008` | 3 | 174,000 |
| 638 | XK0632 | `' HH015 '` | `HH015` | 5 | 290,000 |
| 805 | XK0798 | `' HH018'` | `HH018` | 2 | 64,000 |
| 806 | XK0799 | `'HH010 '` | `HH010` | 2 | 300,000 |
| 907 | XK0900 | `' HH020 '` | `HH020` | 8 | 680,000 |
| 993 | XK0986 | `' HH017'` | `HH017` | 8 | 208,000 |

### Bước 2: Chuẩn hóa cột `Ngay_Xuat` về chuẩn `YYYY-MM-DD`
- **Số dòng bị ảnh hưởng:** `10` dòng
- **Cách xử lý:** Phát hiện 10 dòng lưu ngày dạng chuỗi văn bản lẫn lộn (định dạng `MM/DD/YYYY` trong khi các ô chuẩn Excel là ngày trong kỳ 2025-01-01 → 2025-06-30). Chuyển toàn bộ về kiểu `datetime` chuẩn `YYYY-MM-DD`, đảm bảo mọi giao dịch nằm đúng trục thời gian và khớp thứ tự ngày của các phiếu liền kề.
- **Tác động số lượng:** `4,493` → `4,493` (chênh lệch: `+0`)
- **Tác động doanh thu:** `2,791,355,000` VNĐ → `2,791,355,000` VNĐ (chênh lệch: `+0` VNĐ)

| Dòng Excel | Số phiếu | `Ngay_Xuat` gốc | Định dạng phát hiện | `Ngay_Xuat` sau chuẩn hóa |
| :---: | :---: | :---: | :--- | :---: |
| 43 | XK0042 | `01/10/2025` | String_MM/DD/YYYY (xác thực theo kỳ báo cáo) | `2025-01-10` |
| 54 | XK0053 | `01/13/2025` | String_MM/DD/YYYY | `2025-01-13` |
| 140 | XK0139 | `01/30/2025` | String_MM/DD/YYYY | `2025-01-30` |
| 181 | XK0180 | `02/10/2025` | String_MM/DD/YYYY (xác thực theo kỳ báo cáo) | `2025-02-10` |
| 234 | XK0232 | `02/21/2025` | String_MM/DD/YYYY | `2025-02-21` |
| 254 | XK0252 | `02/24/2025` | String_MM/DD/YYYY | `2025-02-24` |
| 466 | XK0462 | `03/31/2025` | String_MM/DD/YYYY | `2025-03-31` |
| 530 | XK0526 | `04/12/2025` | String_MM/DD/YYYY (xác thực theo kỳ báo cáo) | `2025-04-12` |
| 578 | XK0573 | `04/21/2025` | String_MM/DD/YYYY | `2025-04-21` |
| 743 | XK0737 | `05/19/2025` | String_MM/DD/YYYY | `2025-05-19` |

### Bước 3: Loại bỏ các dòng trùng lặp hoàn toàn 100% (`drop_duplicates`)
- **Số dòng bị ảnh hưởng:** `6` dòng
- **Cách xử lý:** Áp dụng `drop_duplicates(subset=ORIGINAL_TX_COLS, keep='first')` trên toàn bộ 8 trường giao dịch gốc (`STT`, `Ngay_Xuat`, `So_Phieu`, `Ma_Hang`, `So_Luong`, `Kenh_Phan_Phoi_Hoac_Bo_Phan`, `Nguoi_Xuat`, `Ghi_Chu`). Giữ lại bản ghi đầu tiên và loại bỏ bản ghi trùng lặp.
- **Tác động số lượng:** `4,493` → `4,468` (chênh lệch: `-25`)
- **Tác động doanh thu:** `2,791,355,000` VNĐ → `2,780,785,000` VNĐ (chênh lệch: `-10,570,000` VNĐ)

| Dòng Excel (bị xóa) | STT | Ngày xuất | Số phiếu | Mã hàng | Tên hàng | Số lượng | Doanh thu loại bỏ (VNĐ) |
| :---: | :---: | :---: | :---: | :---: | :--- | ---: | ---: |
| 219 | 217 | 2025-02-17 | XK0217 | HH007 | Bút bi Thiên Long TL-027 | 10 | 380,000 |
| 285 | 282 | 2025-03-03 | XK0282 | HH015 | Nước uống đóng bình Lavie 19L | 3 | 174,000 |
| 412 | 408 | 2025-03-27 | XK0408 | HH015 | Nước uống đóng bình Lavie 19L | 8 | 464,000 |
| 561 | 556 | 2025-04-17 | XK0556 | HH005 | Tai nghe Sony WH-1000XM5 | 1 | 7,000,000 |
| 580 | 574 | 2025-04-21 | XK0574 | HH012 | Ghế công thái học văn phòng | 1 | 2,500,000 |
| 761 | 754 | 2025-05-23 | XK0754 | HH017 | Băng keo trong cuộn lớn | 2 | 52,000 |

### Bước 4: Loại bỏ giá trị ngoại lai cột `So_Luong` (`<= 0` hoặc `> 100`)
- **Số dòng bị ảnh hưởng:** `2` dòng
- **Cách xử lý:** Lọc bỏ các giao dịch có `So_Luong <= 0` (lỗi nhập âm) hoặc `So_Luong > 100` (lỗi gõ dư chữ số gây phồng doanh thu và sai lệch tồn kho).
- **Tác động số lượng:** `4,468` → `4,023` (chênh lệch: `-445`)
- **Tác động doanh thu:** `2,780,785,000` VNĐ → `2,578,735,000` VNĐ (chênh lệch: `-202,050,000` VNĐ)

| Dòng Excel (bị xóa) | Ngày xuất | Số phiếu | Mã hàng | Tên hàng | Số lượng | Doanh thu loại bỏ (VNĐ) | Phân loại ngoại lai |
| :---: | :---: | :---: | :---: | :--- | ---: | ---: | :--- |
| 600 | 2025-04-24 | XK0594 | HH006 | Giấy A4 Double A 80gsm | -5 | -450,000 | Số lượng <= 0 (âm/bằng 0) |
| 793 | 2025-05-27 | XK0786 | HH002 | Chuột không dây Logitech MX | 450 | 202,500,000 | Số lượng > 100 (đột biến bất thường) |

### Bước 5: Điền khuyết cột `Kenh_Phan_Phoi_Hoac_Bo_Phan` bằng `"Chưa phân loại"`
- **Số dòng bị ảnh hưởng:** `20` dòng
- **Cách xử lý:** Thay thế toàn bộ giá trị `NaN`/`NULL`/rỗng tại cột `Kenh_Phan_Phoi_Hoac_Bo_Phan` bằng nhãn `"Chưa phân loại"` để giữ nguyên doanh thu/sản lượng và tránh sót dữ liệu khi phân tích theo kênh.
- **Tác động số lượng:** `4,023` → `4,023` (chênh lệch: `+0`)
- **Tác động doanh thu:** `2,578,735,000` VNĐ → `2,578,735,000` VNĐ (chênh lệch: `+0` VNĐ)

- **Danh sách 20 phiếu được gán `"Chưa phân loại"`:** XK0076 (dòng 77), XK0095 (dòng 96), XK0143 (dòng 144), XK0280 (dòng 282), XK0368 (dòng 371), XK0393 (dòng 396), XK0404 (dòng 407), XK0459 (dòng 463), XK0467 (dòng 471), XK0513 (dòng 517), XK0592 (dòng 598), XK0626 (dòng 632), XK0629 (dòng 635), XK0723 (dòng 729), XK0768 (dòng 775), XK0835 (dòng 842), XK0872 (dòng 879), XK0893 (dòng 900), XK0903 (dòng 910), XK0964 (dòng 971)

---

## 3. Bảng Kiểm Chứng Độc Lập 5 Con Số

| STT | Chỉ tiêu kiểm chứng | Giá trị sau làm sạch | Ghi chú xác thực |
| :---: | :--- | ---: | :--- |
| 1 | Tổng doanh thu xuất kho sau làm sạch | **2,578,735,000 VNĐ** | Trên 992 giao dịch hợp lệ |
| 2 | Tổng số lượng xuất sau làm sạch | **4,023** | Tổng cột `So_Luong` sau khi loại 6 trùng lặp & 2 ngoại lai |
| 3 | Doanh thu nhóm Điện tử & Tỷ trọng (%) | **1,994,260,000 VNĐ (77.33%)** | 6 mã SKU thuộc nhóm `Điện tử` |
| 4 | Tồn kho cuối kỳ của SKU bán chạy nhất (theo sản lượng) | **148 Hộp** | `HH007` – Bút bi Thiên Long TL-027 (`Ton_Dau_Ky`=320 + `Tong_Nhap`=980 - `Tong_Xuat`=1,152; `Ton_Min`=120, `Ton_Max`=500) |
| 5 | Tổng số dòng lỗi đã xử lý | **48 dòng** | 10 lỗi khoảng trắng + 10 lỗi định dạng ngày + 6 dòng trùng lặp + 2 ngoại lai + 20 thiếu kênh (0 dòng trùng đa lỗi) |

---

## 4. Tổng Hợp Tồn Kho Cuối Kỳ & Giá Trị Vượt `Ton_Max` / Dưới `Ton_Min` Theo Nhóm Hàng

*(Định giá tồn kho theo **Giá vốn nhập kho (`Gia_Nhap`)** để phục vụ bài toán giải phóng vốn lưu động và giảm 25% chi phí lưu kho)*

| Nhóm hàng | Số SKU | SKU vượt Max | SKU dưới Min | Tồn cuối kỳ (SL) | Giá trị tồn cuối kỳ (VNĐ) | Tỷ trọng vốn tồn (%) | SL vượt Max | Giá trị tồn vượt `Ton_Max` (VNĐ) | Tỷ trọng vốn vượt Max (%) | SL thiếu dưới `Ton_Min` | Giá trị cần bổ sung đạt `Ton_Min` (VNĐ) |
| :--- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| Điện tử | 6 | 3 | 2 | 254 | 2,212,830,000 | 86.09% | 128 | 1,391,600,000 | 89.09% | 13 | 5,210,000 |
| Nội thất | 4 | 2 | 0 | 118 | 311,600,000 | 12.12% | 56 | 170,000,000 | 10.88% | 0 | 0 |
| Văn phòng phẩm | 6 | 1 | 2 | 637 | 30,201,000 | 1.18% | 9 | 495,000 | 0.03% | 52 | 1,076,000 |
| Hàng tiêu dùng | 4 | 0 | 2 | 255 | 15,625,000 | 0.61% | 0 | 0 | 0.00% | 31 | 1,362,000 |
| **TỔNG CỘNG** | **20** | **6** | **6** | **1,264** | **2,570,256,000** | **100.00%** | **193** | **1,562,095,000** | **100.00%** | **96** | **7,648,000** |

### Chi Tiết Tồn Kho Cuối Kỳ Theo Từng Mã SKU

| Mã hàng | Tên hàng | Nhóm hàng | Tồn đầu kỳ | Tổng nhập | Tổng xuất | Tồn cuối kỳ | Ton_Min | Ton_Max | Trạng thái | Giá trị tồn cuối kỳ (VNĐ) | Giá trị vượt Max (VNĐ) | Giá trị dưới Min (VNĐ) |
| :---: | :--- | :--- | ---: | ---: | ---: | ---: | ---: | ---: | :---: | ---: | ---: | ---: |
| HH001 | Máy tính xách tay Dell Latitude | Điện tử | 26 | 119 | 63 | 82 | 5 | 30 | Vượt Ton_Max | 1,517,000,000 | 962,000,000 | 0 |
| HH005 | Tai nghe Sony WH-1000XM5 | Điện tử | 20 | 96 | 27 | 89 | 5 | 20 | Vượt Ton_Max | 516,200,000 | 400,200,000 | 0 |
| HH013 | Tủ hồ sơ sắt 4 ngăn | Nội thất | 15 | 55 | 25 | 45 | 3 | 12 | Vượt Ton_Max | 144,000,000 | 105,600,000 | 0 |
| HH011 | Bàn làm việc gỗ công nghiệp 1m4 | Nội thất | 18 | 50 | 27 | 41 | 4 | 18 | Vượt Ton_Max | 114,800,000 | 64,400,000 | 0 |
| HH004 | Màn hình Samsung 27" IPS | Điện tử | 28 | 54 | 50 | 32 | 6 | 25 | Vượt Ton_Max | 134,400,000 | 29,400,000 | 0 |
| HH016 | Sổ tay bìa da A5 | Văn phòng phẩm | 130 | 175 | 146 | 159 | 30 | 150 | Vượt Ton_Max | 8,745,000 | 495,000 | 0 |
| HH002 | Chuột không dây Logitech MX | Điện tử | 45 | 53 | 89 | 9 | 20 | 90 | Dưới Ton_Min | 3,150,000 | 0 | 3,850,000 |
| HH009 | Hộp mực in HP 85A chính hãng | Điện tử | 22 | 86 | 92 | 16 | 18 | 65 | Dưới Ton_Min | 10,880,000 | 0 | 1,360,000 |
| HH015 | Nước uống đóng bình Lavie 19L | Hàng tiêu dùng | 80 | 356 | 414 | 22 | 50 | 180 | Dưới Ton_Min | 924,000 | 0 | 1,176,000 |
| HH018 | Giấy note 3M Post-it | Văn phòng phẩm | 95 | 70 | 150 | 15 | 50 | 220 | Dưới Ton_Min | 330,000 | 0 | 770,000 |
| HH017 | Băng keo trong cuộn lớn | Văn phòng phẩm | 110 | 110 | 177 | 43 | 60 | 250 | Dưới Ton_Min | 774,000 | 0 | 306,000 |
| HH020 | Nước rửa tay Lifebuoy 500ml | Hàng tiêu dùng | 60 | 128 | 171 | 17 | 20 | 100 | Dưới Ton_Min | 1,054,000 | 0 | 186,000 |
| HH003 | Bàn phím cơ Corsair K60 | Điện tử | 22 | 49 | 45 | 26 | 10 | 50 | An toàn | 31,200,000 | 0 | 0 |
| HH012 | Ghế công thái học văn phòng | Nội thất | 18 | 49 | 45 | 22 | 6 | 25 | An toàn | 41,800,000 | 0 | 0 |
| HH014 | Bảng kính từ tính 1m2x2m4 | Nội thất | 16 | 30 | 36 | 10 | 4 | 16 | An toàn | 11,000,000 | 0 | 0 |
| HH006 | Giấy A4 Double A 80gsm | Văn phòng phẩm | 160 | 840 | 816 | 184 | 90 | 350 | An toàn | 12,512,000 | 0 | 0 |
| HH007 | Bút bi Thiên Long TL-027 | Văn phòng phẩm | 320 | 980 | 1,152 | 148 | 120 | 500 | An toàn | 4,144,000 | 0 | 0 |
| HH008 | Bìa còng đựng hồ sơ A4 | Văn phòng phẩm | 110 | 188 | 210 | 88 | 40 | 200 | An toàn | 3,696,000 | 0 | 0 |
| HH010 | Cà phê hòa tan G7 hộp 50 gói | Hàng tiêu dùng | 65 | 196 | 168 | 93 | 25 | 120 | An toàn | 10,695,000 | 0 | 0 |
| HH019 | Khăn giấy hộp Pulppy | Hàng tiêu dùng | 85 | 158 | 120 | 123 | 50 | 220 | An toàn | 2,952,000 | 0 | 0 |
