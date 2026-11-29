# MBA MIS — Hệ Thống Hỗ Trợ Quyết Định Quản Trị Tồn Kho & Tối Ưu Chi Phí Lưu Kho

Ứng dụng BI tương tác xây dựng bằng **Python (`pandas`, `openpyxl`, `streamlit`, `plotly`)** phục vụ bài toán quản trị dự án MIS bậc MBA:
> *"Cơ cấu lại hạn mức nhập hàng và giải phóng vốn tồn kho ở những nhóm hàng nào trong 6 tháng tới để giảm 25% chi phí lưu kho mà không làm đứt gãy cung ứng?"*

- **Đường link triển khai công khai (Streamlit Community Cloud):** https://mba-mis-dashboard-jlqyxzvwz4kxyy2qzqqjnr.streamlit.app/
- **Mã nguồn GitHub:** `https://github.com/chaugianga2-spec/mba-mis-dashboard`
- **Phiên bản hiện tại:** `v1.1` *(Đã nâng cấp giao diện & trải nghiệm dựa trên kiểm thử thực tế với 5 người dùng — xem chi tiết tại [`docs/user_testing_and_operations.md`](docs/user_testing_and_operations.md))*

---

## 1. Mục đích sản phẩm
Sản phẩm cung cấp một quy trình khép kín từ **làm sạch dữ liệu có kiểm toán (ETL Audit Trail)** đến **Dashboard ra quyết định đa cấp độ**:
- **Tab 1 — Trang Điều Hành (Executive Summary):** Trả lời tức thì câu hỏi quản trị trọng tâm với 5 chỉ số KPI cốt lõi và 3 biểu đồ tương ứng 3 câu hỏi nghiệp vụ (tập trung vốn dư thừa, tác động tồn kho đến điểm hài lòng/chờ giao, và áp lực xuất kho theo thứ trong tuần & cuối tháng).
- **Tab 2 — Trang Chẩn Đoán & Khoan Sâu (Diagnostic):** Bộ lọc đa chiều (`Nhom_Hang`, `Kenh_Phan_Phoi_Hoac_Bo_Phan`, `Trang_Thai_Ton`, khoảng thời gian), hướng dẫn mở Sidebar trên điện thoại + nút **Đặt lại bộ lọc mặc định**, bộ lọc nhanh **Chỉ hiện các mã cảnh báo**, chế độ bảng **Gọn (9 cột) / Đầy đủ (15 cột)** giảm kéo ngang, và nút xuất trực tiếp **CSV (UTF-8-SIG)** & **Excel (.xlsx)**.
- **Tab 3 — Giả Lập Độ Nhạy & Thanh Trượt Quyết Định (What-If & Sensitivity Analysis):** Hiển thị minh bạch **công thức tính mục tiêu 25%** (`642.6 triệu VNĐ`) & **lý do chọn mốc mặc định 45%** (`695.1 triệu VNĐ` ròng = `27.04%`), cùng 2 thanh trượt độ nhạy để kiểm nghiệm đồng thời chi phí lưu kho tiết kiệm và rủi ro đứt gãy cung ứng (tồn âm) khi nhu cầu biến động `-20%` đến `+20%`.

---

## 2. Nguồn dữ liệu & Cấu trúc dự án

| Tệp / Thư mục | Mô tả |
| :--- | :--- |
| `MBA_MIS_DuLieu_Kho_StarSchema.xlsx` | Dữ liệu kho gốc (4 sheets Star Schema: `Dim_HangHoa`, `Fact_XuatKho`, `Fact_NhapKho`, `Survey_HaiLong_ChatLuong`), chứa 48 dòng lỗi chất lượng dữ liệu ở `Fact_XuatKho`. |
| `scripts/etl_clean_and_verify.py` | Script ETL thực hiện đúng 5 bước làm sạch có kiểm soát, tái tính toàn bộ giá trị từ `Dim_HangHoa` và kiểm chứng độc lập 5 con số. |
| `data/cleaned/MBA_MIS_DuLieu_Kho_StarSchema_Cleaned.xlsx` | Tệp dữ liệu sạch đầu ra gồm 6 sheets (`Dim_HangHoa`, `Fact_XuatKho`, `Fact_NhapKho`, `Survey_HaiLong_ChatLuong`, `TonKho_Theo_SKU`, `TonKho_Theo_NhomHang`) dùng làm nguồn duy nhất cho Dashboard. |
| `docs/data_quality_log.md` | Nhật ký kiểm toán dữ liệu (AI Audit Log) ghi nhận từng bước xử lý, danh sách dòng Excel bị ảnh hưởng và chênh lệch doanh thu/số lượng trước–sau. |
| `docs/user_testing_and_operations.md` | Báo cáo kiểm thử thực tế với 5 người dùng, bảng đối chiếu cải tiến Trước–Sau (v1.0 → v1.1), ước tính chi phí vận hành 1 năm và kế hoạch bàn giao duy trì hệ thống. |
| `app.py` | Ứng dụng web BI tương tác (Streamlit + Plotly) gồm 3 Tab, hỗ trợ xuất CSV/Excel và mô phỏng What-If. |
| `requirements.txt` & `.gitignore` | Cấu hình triển khai môi trường Linux trên Streamlit Community Cloud và loại trừ tệp tạm/tệp thực thi nặng. |

### Tóm tắt 5 con số kiểm chứng sau làm sạch (Kỳ 01/01/2025 – 30/06/2025)
- **Tổng doanh thu xuất kho sạch:** `2,578,735,000 VNĐ` (992 giao dịch)
- **Tổng số lượng xuất sạch:** `4,023 đơn vị`
- **Doanh thu nhóm Điện tử:** `1,994,260,000 VNĐ` (`77.33%`)
- **Tồn cuối kỳ SKU bán chạy nhất (theo sản lượng):** `HH007` – Bút bi Thiên Long TL-027 còn `148 Hộp` (`Đầu kỳ 320 + Nhập 980 - Xuất 1,152`)
- **Tổng số dòng lỗi đã xử lý:** `48 dòng` (10 strip `Ma_Hang` + 10 chuẩn hóa ngày + 6 trùng lặp + 2 ngoại lai + 20 thiếu kênh)

---

## 3. Nhật ký nâng cấp sau kiểm thử người dùng (`v1.0` → `v1.1`)
1. **Hỗ trợ thiết bị di động & nút Đặt lại bộ lọc (từ góp ý Người dùng 01 — Quản lý kho):** Bổ sung hướng dẫn mở Sidebar trên màn hình nhỏ (`>`), tóm tắt bộ lọc đang bật ngay trong Tab 2 và nút **🔄 Đặt lại bộ lọc mặc định** dùng `session_state` ở cả Sidebar lẫn Tab 2.
2. **Giảm kéo ngang & xuất báo cáo hành động (từ góp ý Người dùng 02 — Nhân viên kinh doanh):** Bổ sung bộ lọc nhanh **🚨 Chỉ hiện các mã cảnh báo (`Vượt Ton_Max` / `Dưới Ton_Min`)**, chế độ bảng **Gọn (9 cột trọng tâm) / Đầy đủ (15 cột)** và 2 nút tải **CSV (UTF-8-SIG)** / **Excel (.xlsx)**.
3. **Minh bạch công thức 25% & lý do mốc 45% (từ góp ý Người dùng 03 — Học viên MBA):** Bổ sung khung giải thích trực quan ngay đầu Tab 3 để người không chuyên hiểu ngay điểm hòa vốn (`41.15%` gộp / `41.64%` ròng) và biên an toàn của mốc mặc định `45%`.

---

## 4. Hướng dẫn cài đặt, cập nhật dữ liệu & khởi chạy

### Yêu cầu môi trường
- Python 3.10+ (đã kiểm thử trên Python 3.12 và Linux container Streamlit Community Cloud)
- Các thư viện trong `requirements.txt`: `streamlit`, `plotly`, `pandas`, `openpyxl`

```bash
pip install -r requirements.txt
```

### Quy trình cập nhật dữ liệu mới (Monthly Refresh)
1. Cập nhật tệp nguồn `MBA_MIS_DuLieu_Kho_StarSchema.xlsx` tại thư mục gốc dự án (giữ nguyên cấu trúc 4 sheets Star Schema).
2. Chạy script ETL để làm sạch, tái kiểm chứng 5 con số và sinh nhật ký kiểm toán mới:
   ```bash
   python scripts/etl_clean_and_verify.py
   ```
3. Kiểm tra bảng kiểm chứng trên terminal và `docs/data_quality_log.md`.
4. Chạy cục bộ bằng `streamlit run app.py` hoặc đẩy tệp `data/cleaned/MBA_MIS_DuLieu_Kho_StarSchema_Cleaned.xlsx` lên nhánh `main` của GitHub để Streamlit Cloud tự động cập nhật trong ~10 giây.

---

## 5. Người duy trì (Maintainer) & Chuyển giao vận hành
- **Giai đoạn dự án MBA:** Nhóm dự án MBA MIS — Bộ phận Phân tích Dữ liệu & BI.
- **Sau khi kết thúc môn học / áp dụng tại doanh nghiệp:**
  - *Chủ sở hữu nghiệp vụ (Business Owner):* **Trưởng phòng Kho vận / Chuỗi cung ứng** (phê duyệt điều chỉnh `Ton_Min`/`Ton_Max` hằng quý).
  - *Người vận hành & bảo trì dữ liệu (Data Steward):* **Chuyên viên Kiểm soát Tồn kho / Chuyên viên BI nội bộ** (chạy ETL & cập nhật dữ liệu vào ngày mùng 1 hằng tháng; xem chi tiết chi phí vận hành & rủi ro tại [`docs/user_testing_and_operations.md`](docs/user_testing_and_operations.md)).

---

## 6. Ba giới hạn kỹ thuật đã biết (Known Technical Limitations)

1. **Giả định chi phí lưu kho tuyến tính theo giá trị vốn tồn (`Gia_Nhap`):**
   Mô hình What-If quy đổi trực tiếp tỷ lệ giảm giá trị tồn kho thành tỷ lệ giảm chi phí lưu kho (giả định hệ số chi phí lưu kho đồng nhất giữa các nhóm hàng). Thực tế chi phí kho bãi bao gồm cả định phí (thuê mặt bằng, nhân sự kho) và chi phí chiếm dụng thể tích không gian — đặc biệt nhóm *Nội thất* cồng kềnh hơn nhiều so với *Điện tử* trên cùng một đơn vị giá vốn.
2. **Độ dài chuỗi thời gian mới đạt 6 tháng & chưa có Lead Time thực tế theo từng nhà cung cấp:**
   Dữ liệu sạch hiện phủ giai đoạn `01/01/2025 – 30/06/2025` (6 tháng), chưa đủ chu kỳ tối thiểu 12–24 tháng để bóc tách mùa vụ cuối năm (Q3–Q4/Tết) và thiếu trường thời gian giao hàng thực tế (`Lead_Time_Days`) cho từng nhà cung cấp để tính tồn kho an toàn động (Dynamic Safety Stock theo công thức $Z \cdot \sigma_{DL}$).
3. **Khuyết thông tin kênh ở 20 giao dịch gốc & chưa có dữ liệu chi phí đặt hàng (`S`):**
   20 dòng khuyết `Kenh_Phan_Phoi_Hoac_Bo_Phan` được gán `"Chưa phân loại"` nhằm bảo toàn tổng doanh thu nhưng làm giảm độ chi tiết theo kênh/phòng ban. Đồng thời, dữ liệu đầu vào chưa có chi phí hành chính/vận chuyển cố định mỗi lần đặt hàng nên chưa tích hợp trực tiếp công thức lượng đặt hàng kinh tế tối ưu (EOQ).
