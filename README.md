# MBA MIS — Hệ Thống Hỗ Trợ Quyết Định Quản Trị Tồn Kho & Tối Ưu Chi Phí Lưu Kho

Ứng dụng BI tương tác xây dựng bằng **Python (`pandas`, `openpyxl`, `streamlit`, `plotly`)** phục vụ bài toán quản trị dự án MIS bậc MBA:
> *"Cơ cấu lại hạn mức nhập hàng và giải phóng vốn tồn kho ở những nhóm hàng nào trong 6 tháng tới để giảm 25% chi phí lưu kho mà không làm đứt gãy cung ứng?"*

---

## 1. Mục đích sản phẩm
Sản phẩm cung cấp một quy trình khép kín từ **làm sạch dữ liệu có kiểm toán (ETL Audit Trail)** đến **Dashboard ra quyết định đa cấp độ**:
- **Tab 1 — Trang Điều Hành (Executive Summary):** Trả lời tức thì câu hỏi quản trị trọng tâm với 5 chỉ số KPI cốt lõi và 3 biểu đồ tương ứng 3 câu hỏi nghiệp vụ (tập trung vốn dư thừa, tác động tồn kho đến điểm hài lòng/chờ giao, và áp lực xuất kho theo thứ trong tuần & cuối tháng).
- **Tab 2 — Trang Chẩn Đoán & Khoan Sâu (Diagnostic):** Cho phép lọc đa chiều (`Nhom_Hang`, `Kenh_Phan_Phoi_Hoac_Bo_Phan`, `Trang_Thai_Ton`, khoảng thời gian) và hiển thị bảng 20 mã SKU có tô màu cảnh báo đỏ (`Dưới Ton_Min`) / vàng (`Vượt Ton_Max`) kèm khuyến nghị hành động cụ thể từng mã.
- **Tab 3 — Giả Lập Độ Nhạy & Thanh Trượt Quyết Định (What-If & Sensitivity Analysis):** Cho phép lãnh đạo kiểm nghiệm trực tiếp tỷ lệ cắt giảm tồn vượt `Ton_Max` ở nhóm Điện tử & Nội thất (0%–100%, mặc định 45%) và cú sốc nhu cầu 6 tháng tới (-20% đến +20%) để đánh giá đồng thời mục tiêu giảm 25% chi phí lưu kho và rủi ro đứt gãy cung ứng (tồn âm).

---

## 2. Nguồn dữ liệu & Cấu trúc dự án

| Tệp / Thư mục | Mô tả |
| :--- | :--- |
| `MBA_MIS_DuLieu_Kho_StarSchema.xlsx` | Dữ liệu kho gốc (4 sheets Star Schema: `Dim_HangHoa`, `Fact_XuatKho`, `Fact_NhapKho`, `Survey_HaiLong_ChatLuong`), chứa 48 dòng lỗi chất lượng dữ liệu ở `Fact_XuatKho`. |
| `scripts/etl_clean_and_verify.py` | Script ETL thực hiện đúng 5 bước làm sạch có kiểm soát, tái tính toàn bộ giá trị từ `Dim_HangHoa` và kiểm chứng độc lập 5 con số. |
| `data/cleaned/MBA_MIS_DuLieu_Kho_StarSchema_Cleaned.xlsx` | Tệp dữ liệu sạch đầu ra gồm 6 sheets (`Dim_HangHoa`, `Fact_XuatKho`, `Fact_NhapKho`, `Survey_HaiLong_ChatLuong`, `TonKho_Theo_SKU`, `TonKho_Theo_NhomHang`) dùng làm nguồn duy nhất cho Dashboard. |
| `docs/data_quality_log.md` | Nhật ký kiểm toán dữ liệu (AI Audit Log) ghi nhận từng bước xử lý, danh sách dòng Excel bị ảnh hưởng và chênh lệch doanh thu/số lượng trước–sau. |
| `app.py` | Ứng dụng web BI tương tác (Streamlit + Plotly) gồm 3 Tab và mô phỏng What-If. |

### Tóm tắt 5 con số kiểm chứng sau làm sạch (Kỳ 01/01/2025 – 30/06/2025)
- **Tổng doanh thu xuất kho sạch:** `2,578,735,000 VNĐ` (992 giao dịch)
- **Tổng số lượng xuất sạch:** `4,023 đơn vị`
- **Doanh thu nhóm Điện tử:** `1,994,260,000 VNĐ` (`77.33%`)
- **Tồn cuối kỳ SKU bán chạy nhất (theo sản lượng):** `HH007` – Bút bi Thiên Long TL-027 còn `148 Hộp` (`Đầu kỳ 320 + Nhập 980 - Xuất 1,152`)
- **Tổng số dòng lỗi đã xử lý:** `48 dòng` (10 strip `Ma_Hang` + 10 chuẩn hóa ngày + 6 trùng lặp + 2 ngoại lai + 20 thiếu kênh)

---

## 3. Hướng dẫn cài đặt, cập nhật dữ liệu & khởi chạy

### Yêu cầu môi trường
- Python 3.10+ (đã kiểm thử trên Python 3.12)
- Các thư viện: `pandas`, `openpyxl`, `streamlit`, `plotly`

```bash
pip install pandas openpyxl streamlit plotly
```

### Quy trình cập nhật dữ liệu mới (Monthly / Periodic Refresh)
1. Thay thế hoặc cập nhật tệp nguồn `MBA_MIS_DuLieu_Kho_StarSchema.xlsx` tại thư mục gốc dự án (giữ nguyên cấu trúc 4 sheets Star Schema).
2. Chạy lại script ETL để làm sạch, tái kiểm chứng 5 con số và cập nhật nhật ký kiểm toán:
   ```bash
   python scripts/etl_clean_and_verify.py
   ```
3. Kiểm tra bảng kiểm chứng trên terminal và tệp `docs/data_quality_log.md` để xác nhận không phát sinh lỗi schema mới.
4. Khởi chạy Dashboard tương tác:
   ```bash
   streamlit run app.py
   ```
   *(Nếu ứng dụng đang mở sẵn, bấm `Clear cache` / `Rerun` trên giao diện Streamlit để nạp tệp sạch mới nhất.)*

---

## 4. Người duy trì (Maintainer)
- **Đơn vị chịu trách nhiệm:** Nhóm dự án MBA MIS — Bộ phận Phân tích Dữ liệu & Hệ thống Thông tin Quản lý (Kỹ sư Dữ liệu & Chuyên gia BI).
- **Chu kỳ rà soát:** Kiểm toán chất lượng dữ liệu đầu vào (`docs/data_quality_log.md`) và rà soát hạn mức `Ton_Min` / `Ton_Max` định kỳ cuối mỗi tháng trước giai đoạn cao điểm xuất kho (ngày 21–31).

---

## 5. Ba giới hạn kỹ thuật đã biết (Known Technical Limitations)

1. **Giả định chi phí lưu kho tuyến tính theo giá trị vốn tồn (`Gia_Nhap`):**
   Mô hình What-If quy đổi trực tiếp tỷ lệ giảm giá trị tồn kho thành tỷ lệ giảm chi phí lưu kho (giả định hệ số chi phí lưu kho đồng nhất giữa các nhóm hàng). Thực tế chi phí kho bãi bao gồm cả phần định phí (thuê mặt bằng, nhân sự kho) và chi phí chiếm dụng thể tích không gian — đặc biệt nhóm *Nội thất* có kích thước cồng kềnh hơn nhiều so với *Điện tử* trên cùng một đơn vị giá trị vốn.
2. **Độ dài chuỗi thời gian mới đạt 6 tháng & chưa có Lead Time thực tế theo từng nhà cung cấp:**
   Dữ liệu sạch hiện phủ giai đoạn `01/01/2025 – 30/06/2025` (6 tháng), chưa đủ chu kỳ tối thiểu 12–24 tháng để bóc tách yếu tố mùa vụ cuối năm (Q3–Q4/Tết) và thiếu trường thời gian giao hàng thực tế (`Lead_Time_Days`) cho từng nhà cung cấp. Do đó, mô phỏng biến động nhu cầu (-20% đến +20%) đang đánh giá theo cú sốc cộng dồn 6 tháng trên lượng tồn đệm thay vì tính tồn kho an toàn động (Dynamic Safety Stock theo công thức $Z \cdot \sigma_{DL}$).
3. **Khuyết thông tin kênh ở 20 giao dịch gốc & chưa có dữ liệu chi phí đặt hàng (`S`):**
   20 dòng khuyết `Kenh_Phan_Phoi_Hoac_Bo_Phan` được gán `"Chưa phân loại"` nhằm bảo toàn tổng doanh thu nhưng làm giảm độ chi tiết khi khoan sâu theo từng kênh/phòng ban. Đồng thời, dữ liệu đầu vào chưa có chi phí hành chính/vận chuyển cố định mỗi lần đặt hàng nên chưa thể tích hợp trực tiếp mô hình lượng đặt hàng kinh tế tối ưu (EOQ) vào khuyến nghị quy mô lô nhập.
