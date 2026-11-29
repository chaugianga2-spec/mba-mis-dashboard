# MBA MIS — Hệ Thống Hỗ Trợ Quyết Định Quản Trị Tồn Kho & Tối Ưu Chi Phí Lưu Kho

Ứng dụng BI tương tác xây dựng bằng **Python (`pandas`, `openpyxl`, `streamlit`, `plotly`)** phục vụ bài toán quản trị dự án MIS bậc MBA:
> *"Cơ cấu lại hạn mức nhập hàng và giải phóng vốn tồn kho ở những nhóm hàng nào trong 6 tháng tới để giảm 25% chi phí lưu kho mà không làm đứt gãy cung ứng?"*

- **Đường link triển khai công khai (Streamlit Community Cloud):** https://mba-mis-dashboard-jlqyxzvwz4kxyy2qzqqjnr.streamlit.app/
- **Mã nguồn GitHub:** `https://github.com/chaugianga2-spec/mba-mis-dashboard`
- **Phiên bản hiện tại:** `v1.3` *(Đã chuẩn hóa theo 5 tiêu chí Dashboard doanh nghiệp và kiểm thử thực tế với 5 người dùng — xem chi tiết tại [`docs/user_testing_and_operations.md`](docs/user_testing_and_operations.md))*

---

## 1. Mục đích sản phẩm
Sản phẩm cung cấp một quy trình khép kín từ **làm sạch dữ liệu có kiểm toán (ETL Audit Trail)** đến **Dashboard ra quyết định đa cấp độ**:
- **Tab 1 — Trang Điều Hành (Executive Summary):** Trả lời tức thì câu hỏi quản trị trọng tâm trong 30 giây với 5 chỉ số KPI cốt lõi và 3 nhóm biểu đồ tương ứng 3 câu hỏi nghiệp vụ (tập trung vốn dư thừa, tác động tồn kho đến điểm hài lòng/chờ giao, và áp lực xuất kho theo thứ trong tuần & cuối tháng).
- **Tab 2 — Trang Chẩn Đoán & Khoan Sâu (Diagnostic):** Bộ lọc đa chiều ở Sidebar (`Nhom_Hang`, `Kenh_Phan_Phoi_Hoac_Bo_Phan`, `Trang_Thai_Ton`, khoảng thời gian), thanh lọc nhanh 1 chạm (*Tất cả 20 SKU* / *Chỉ hiện SKU cảnh báo*), nút đặt lại bộ lọc mặc định, bảng tinh gọn 9 cột cốt lõi không cuộn ngang và chức năng xuất trực tiếp CSV (`UTF-8-SIG`) / Excel (`.xlsx`).
- **Tab 3 — Giả Lập Độ Nhạy & Thanh Trượt Quyết Định (What-If & Sensitivity Analysis):** Minh bạch công thức mục tiêu 25% (`642,6 triệu VNĐ`), hộp kết luận hành động tự động đổi màu (Xanh/Vàng/Đỏ), bảng "3 việc cần làm ngay trong tuần tới" cho bộ phận Mua hàng và Kho, cùng 2 thanh trượt độ nhạy kiểm nghiệm đồng thời chi phí lưu kho tiết kiệm và rủi ro đứt gãy cung ứng (tồn âm) khi nhu cầu biến động `-20%` đến `+20%`.

---

## 2. Nguồn dữ liệu & Cấu trúc dự án

| Tệp / Thư mục | Mô tả |
| :--- | :--- |
| `MBA_MIS_DuLieu_Kho_StarSchema.xlsx` | Dữ liệu kho gốc (4 sheets Star Schema: `Dim_HangHoa`, `Fact_XuatKho`, `Fact_NhapKho`, `Survey_HaiLong_ChatLuong`), chứa 48 dòng lỗi chất lượng dữ liệu ở `Fact_XuatKho`. |
| `scripts/etl_clean_and_verify.py` | Script ETL thực hiện đúng 5 bước làm sạch có kiểm soát, tái tính toàn bộ giá trị từ `Dim_HangHoa` và kiểm chứng độc lập 5 con số. |
| `data/cleaned/MBA_MIS_DuLieu_Kho_StarSchema_Cleaned.xlsx` | Tệp dữ liệu sạch đầu ra gồm 6 sheets (`Dim_HangHoa`, `Fact_XuatKho`, `Fact_NhapKho`, `Survey_HaiLong_ChatLuong`, `TonKho_Theo_SKU`, `TonKho_Theo_NhomHang`) dùng làm nguồn duy nhất cho Dashboard. |
| `docs/data_quality_log.md` | Nhật ký kiểm toán dữ liệu (AI Audit Log) ghi nhận từng bước xử lý, danh sách dòng Excel bị ảnh hưởng và chênh lệch doanh thu/số lượng trước–sau. |
| `docs/user_testing_and_operations.md` | Báo cáo kiểm thử thực tế với 5 người dùng, bảng đối chiếu cải tiến Trước–Sau và hồ sơ vận hành chi tiết. |
| `app.py` | Ứng dụng web BI tương tác (Streamlit + Plotly) gồm 3 Tab, hỗ trợ xuất CSV/Excel và mô phỏng What-If. |
| `requirements.txt` & `.gitignore` | Cấu hình triển khai môi trường Linux trên Streamlit Community Cloud và loại trừ tệp tạm/tệp thực thi nặng. |

### Tóm tắt 5 con số kiểm chứng sau làm sạch (Kỳ 01/01/2025 – 30/06/2025)
- **Tổng doanh thu xuất kho sạch:** `2,578,735,000 VNĐ` (992 giao dịch)
- **Tổng số lượng xuất sạch:** `4,023 đơn vị`
- **Doanh thu nhóm Điện tử:** `1,994,260,000 VNĐ` (`77.33%`)
- **Tồn cuối kỳ SKU bán chạy nhất (theo sản lượng):** `HH007` – Bút bi Thiên Long TL-027 còn `148 Hộp` (`Đầu kỳ 320 + Nhập 980 - Xuất 1,152`)
- **Tổng số dòng lỗi đã xử lý:** `48 dòng` (10 strip `Ma_Hang` + 10 chuẩn hóa ngày + 6 trùng lặp + 2 ngoại lai + 20 thiếu kênh)

---

## 3. Nhật ký nâng cấp sau kiểm thử người dùng (`v1.0` → `v1.3`)
1. **Hỗ trợ thiết bị di động & tối ưu không gian hiển thị (từ góp ý Người dùng 01 — Quản lý kho):** Mặc định thu gọn Sidebar (`initial_sidebar_state="collapsed"`), bổ sung hướng dẫn mở bộ lọc (`>`), tóm tắt trạng thái lọc và nút đặt lại bộ lọc mặc định ở cả Sidebar lẫn Tab 2.
2. **Giảm kéo ngang, lọc nhanh cảnh báo & xuất báo cáo (từ góp ý Người dùng 02 — Nhân viên kinh doanh):** Bổ sung thanh lọc nhanh 1 chạm (*Tất cả 20 SKU* / *Chỉ hiện SKU cảnh báo*), tinh gọn bảng SKU về 9 cột cốt lõi vừa khung màn hình và bổ sung 2 nút tải CSV (`UTF-8-SIG`) / Excel (`.xlsx`).
3. **Minh bạch công thức 25%, khắc phục chồng chữ & định hướng hành động (từ góp ý Người dùng 03 — Học viên MBA):** Bổ sung giải thích công thức mục tiêu 25% và lý do chọn mốc 45%, tách Biểu đồ 3 thành 2 cột độc lập, chuẩn hóa 4 màu ngữ nghĩa, thêm hộp kết luận hành động tự động đổi màu và bảng "3 việc cần làm ngay trong tuần tới".

---

## 4. Hướng dẫn cài đặt, cập nhật dữ liệu & khởi chạy

### Yêu cầu môi trường
- Python 3.10+ (đã kiểm thử trên Python 3.12 và Linux container Streamlit Community Cloud)
- Các thư viện trong `requirements.txt`: `streamlit`, `plotly`, `pandas`, `openpyxl`

```bash
pip install -r requirements.txt
```

### Quy trình cập nhật dữ liệu định kỳ (4 bước)
1. Cập nhật tệp nguồn `MBA_MIS_DuLieu_Kho_StarSchema.xlsx` tại thư mục gốc dự án (giữ nguyên cấu trúc 4 sheets Star Schema).
2. Chạy script ETL để làm sạch, tái kiểm chứng 5 con số và sinh nhật ký kiểm toán mới:
   ```bash
   python scripts/etl_clean_and_verify.py
   ```
3. Kiểm tra bảng kiểm chứng độc lập 5 con số trên terminal và tệp `docs/data_quality_log.md`.
4. Chạy cục bộ bằng `streamlit run app.py` hoặc đẩy tệp `data/cleaned/MBA_MIS_DuLieu_Kho_StarSchema_Cleaned.xlsx` lên nhánh `main` của GitHub để Streamlit Cloud tự động cập nhật sau khoảng 10–15 giây.

---

## 5. Ba giới hạn kỹ thuật đã biết (Known Technical Limitations)

1. **Giả định chi phí lưu kho tuyến tính theo giá trị vốn tồn (`Gia_Nhap`):**
   Mô hình What-If quy đổi trực tiếp tỷ lệ giảm giá trị tồn kho thành tỷ lệ giảm chi phí lưu kho (giả định hệ số chi phí lưu kho đồng nhất giữa các nhóm hàng). Thực tế chi phí kho bãi bao gồm cả định phí (thuê mặt bằng, nhân sự kho) và chi phí chiếm dụng thể tích không gian — đặc biệt nhóm *Nội thất* cồng kềnh hơn nhiều so với *Điện tử* trên cùng một đơn vị giá vốn.
2. **Độ dài chuỗi thời gian mới đạt 6 tháng & chưa có Lead Time thực tế theo từng nhà cung cấp:**
   Dữ liệu sạch hiện phủ giai đoạn `01/01/2025 – 30/06/2025` (6 tháng), chưa đủ chu kỳ tối thiểu 12–24 tháng để bóc tách mùa vụ cuối năm (Q3–Q4/Tết) và thiếu trường thời gian giao hàng thực tế (`Lead_Time_Days`) cho từng nhà cung cấp để tính tồn kho an toàn động (Dynamic Safety Stock theo công thức $Z \cdot \sigma_{DL}$).
3. **Khuyết thông tin kênh ở 20 giao dịch gốc & chưa có dữ liệu chi phí đặt hàng (`S`):**
   20 dòng khuyết `Kenh_Phan_Phoi_Hoac_Bo_Phan` được gán `"Chưa phân loại"` nhằm bảo toàn tổng doanh thu nhưng làm giảm độ chi tiết theo kênh/phòng ban. Đồng thời, dữ liệu đầu vào chưa có chi phí hành chính/vận chuyển cố định mỗi lần đặt hàng nên chưa tích hợp trực tiếp công thức lượng đặt hàng kinh tế tối ưu (EOQ).

---

## 6. Ước Tính Chi Phí Vận Hành 1 Năm & Kế Hoạch Duy Trì Sau Môn Học

### 6.1. Bảng ước tính chi phí vận hành 1 năm (So sánh 2 phương án)

| Hạng mục | Phương án hiện tại: Gói Cloud miễn phí (GitHub Public + Streamlit Community Cloud) | Phương án mở rộng: Bảo mật nội bộ (Server/VPS nội bộ hoặc GitHub Private) | Ghi chú triển khai |
| :--- | :--- | :--- | :--- |
| **Hạ tầng & Công cụ** | `0 VNĐ / năm` | `~3.000.000 VNĐ / năm` | Phương án mở rộng bổ sung kiểm soát truy cập nội bộ, không phụ thuộc kho công khai. |
| **Nhân sự vận hành định kỳ** | `~18 giờ / năm` (`~1,5 giờ / tháng`) | `~18 giờ / năm` (`~1,5 giờ / tháng`) | Chạy `scripts/etl_clean_and_verify.py`, kiểm tra 5 con số kiểm chứng và rà soát cảnh báo trước ngày 20 hằng tháng. |
| **Bảo trì & cập nhật SKU/ngưỡng** | `~4 giờ / năm` | `~4 giờ / năm` | Cập nhật danh mục SKU mới, rà soát ngưỡng `Ton_Min`/`Ton_Max` và kiểm thử tương thích thư viện định kỳ. |
| **Tổng nguồn lực vận hành / năm** | **`0 VNĐ` + `~22 giờ công / năm`** | **`~3.000.000 VNĐ` + `~22 giờ công / năm`** | Tỷ suất hoàn vốn rất cao so với giá trị vốn tồn kho được giải phóng (`643+ triệu VNĐ`). |

### 6.2. Ba rủi ro vận hành kỹ thuật cần kiểm soát
1. **Ứng dụng tự "ngủ đông" (App Hibernation):** Trên gói Streamlit Community Cloud miễn phí, ứng dụng sẽ tự chuyển sang chế độ ngủ nếu quá 7 ngày không có lượt truy cập, dẫn đến độ trễ khoảng 15–20 giây để khởi động lại ở lần truy cập kế tiếp. Khắc phục bằng việc duy trì lịch rà soát định kỳ hằng tuần hoặc chuyển sang phương án Server/VPS nội bộ khi vận hành chính thức.
2. **Lệch cấu trúc tệp Excel đầu vào (Schema Drift):** Nếu nhân sự nhập liệu tự ý đổi tên cột hoặc tên 4 sheet chuẩn Star Schema (`Dim_HangHoa`, `Fact_XuatKho`, `Fact_NhapKho`, `Survey_HaiLong_ChatLuong`), quy trình ETL sẽ báo lỗi và dừng xử lý. Khắc phục bằng cách khóa mẫu biểu nhập liệu chuẩn và bắt buộc kiểm tra nhật ký `docs/data_quality_log.md` sau mỗi lần chạy ETL.
3. **Rủi ro lộ lọt dữ liệu nội bộ:** Nếu nhân sự vận hành quên bước ẩn danh hoặc mã hóa dữ liệu nhạy cảm trước khi đẩy tệp lên kho lưu trữ công khai (GitHub Public), thông tin giá vốn và đơn hàng của doanh nghiệp có thể bị công khai. Khắc phục bằng quy trình rà soát bắt buộc trước khi đẩy mã và ưu tiên chuyển sang kho GitHub Private hoặc máy chủ nội bộ khi áp dụng dữ liệu kinh doanh thực tế.

### 6.3. Kế hoạch duy trì hệ thống khi nhóm kết thúc môn học
- **Người tiếp nhận bàn giao:** **Chuyên viên Kế toán Kho / Nhân viên Tổng hợp Vận hành** thuộc bộ phận **Kho vận – Hành chính** (chịu trách nhiệm chạy cập nhật dữ liệu hằng tháng và lập báo cáo cảnh báo gửi Trưởng bộ phận trước ngày 20).
- **Quy trình bàn giao:** Nhóm thực hiện bàn giao trọn bộ mã nguồn (`app.py`, `scripts/etl_clean_and_verify.py`, `requirements.txt`, `.gitignore`), tài liệu hướng dẫn vận hành 4 bước (`README.md`), nhật ký kiểm toán mẫu (`docs/data_quality_log.md`), và tổ chức chạy thử trực tiếp **01 chu kỳ dữ liệu thực tế** cùng người tiếp nhận trước khi kết thúc tuần 6 nhằm bảo đảm hệ thống vận hành độc lập và liên tục sau khi môn học kết thúc.
