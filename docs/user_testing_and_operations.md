# Báo Cáo Kiểm Thử Người Dùng Thực Tế & Kế Hoạch Vận Hành 1 Năm (MBA MIS)

- **Ứng dụng triển khai:** [MBA MIS Inventory Dashboard (Streamlit Cloud)](https://mba-mis-dashboard-jlqyxzvwz4kxyy2qzqqjnr.streamlit.app/)
- **Phiên bản nâng cấp:** `v1.0` → `v1.2` (Hoàn thiện UX/UI 30 giây & khắc phục triệt để chồng chữ biểu đồ Plotly)
- **Quy mô kiểm thử:** 5 người dùng thực tế (3 người ngoài lớp đại diện người dùng nghiệp vụ doanh nghiệp + 2 học viên MBA trong lớp)

---

## 1. Bảng Tổng Hợp Phản Hồi Từ 5 Người Dùng Thực Tế (Đã Ẩn Danh)

| Mã người dùng | Vai trò & Nhóm đối tượng | Thiết bị thử nghiệm | Nội dung góp ý thực tế | Ưu tiên | Trạng thái xử lý |
| :---: | :--- | :--- | :--- | :---: | :---: |
| **Người dùng 01** | Quản lý kho *(Ngoài lớp)* | Điện thoại (Chrome Mobile) | Trên điện thoại thanh bộ lọc Sidebar bị ẩn nên khó tìm; cần thu gọn mặc định khi xem biểu đồ, thêm hướng dẫn mở bộ lọc và nút đặt lại bộ lọc mặc định. | **Cao** | **Đã triển khai (`v1.2`)** |
| **Người dùng 02** | Nhân viên kinh doanh *(Ngoài lớp)* | Laptop 14" (Edge) | Bảng 20 SKU ở Tab 2 nhiều cột phải kéo ngang; giao diện nhiều chữ rối mắt và nhãn cột trên biểu đồ bị sát/chồng nhau; cần bộ lọc nhanh mã cảnh báo và nút tải CSV/Excel. | **Cao** | **Đã triển khai (`v1.2`)** |
| **Người dùng 03** | Học viên MBA *(Trong lớp)* | Laptop 15.6" (Chrome) | Ở Tab 3, cần hiển thị rõ công thức tính mục tiêu giảm 25% chi phí lưu kho và chú thích tại sao chọn mốc mặc định 45% (nên đặt gọn trong khung đóng mở để không dài trang). | **Cao** | **Đã triển khai (`v1.2`)** |
| **Người dùng 04** | Kế toán tổng hợp *(Ngoài lớp)* | Máy tính để bàn 24" | Đánh giá cao định giá tồn kho theo `Gia_Nhap` và bảng kiểm chứng 5 con số; đề xuất Phase 2 bổ sung định giá theo lô nhập FIFO khi giá NCC thay đổi giữa các tháng. | Trung bình | **Backlog (Phase 2)** |
| **Người dùng 05** | Học viên MBA *(Trong lớp)* | Máy tính bảng iPad | Bố cục 3 Tab rõ ràng, dễ thuyết trình; đề xuất Phase 2 kết nối tự động API từ ERP/Google Sheets thay vì upload file Excel hằng tháng. | Trung bình | **Backlog (Phase 2)** |

---

## 2. Bảng Đối Chiếu Trước – Sau Cho Các Nâng Cấp Trên `app.py` (`v1.0` → `v1.2`)

| STT | Nguồn góp ý | Trước khi chỉnh sửa (`v1.0`) | Sau khi nâng cấp (`v1.2` trong `app.py`) | Hiệu quả cải thiện |
| :---: | :--- | :--- | :--- | :--- |
| **1** | **Người dùng 01** *(Quản lý kho)* | • Sidebar mở mặc định làm hẹp màn hình biểu đồ; trên điện thoại ẩn không có hướng dẫn.<br>• Phải xóa thủ công từng mục để đặt lại bộ lọc. | • Đặt `initial_sidebar_state="collapsed"` để khung biểu đồ rộng tối đa.<br>• Thêm thanh hướng dẫn mở Sidebar (`>`) + trạng thái lọc hiện tại ngay đầu Tab 2 và nút **`🔄 Đặt lại bộ lọc`** ở cả Sidebar lẫn Tab 2. | Đọc trọn biểu đồ trên laptop/điện thoại ngay lập tức; thao tác lọc và đặt lại chỉ mất 1 click. |
| **2** | **Người dùng 02** *(Kinh doanh & UX Review)* | • Bảng SKU luôn hiện đủ 15 cột và cả 20 mã, phải kéo ngang nhiều; chưa có nút xuất file.<br>• Thẻ `.insight-box` dài dòng; Biểu đồ 3 ghép 2 subplot hẹp dễ đè nhãn trục X; nhãn `outside` chạm tiêu đề / `add_hline`. | • Tab 2 mặc định chế độ **Gọn (8 cột chính)**, thêm checkbox **🚨 Chỉ hiện mã cảnh báo** và 2 nút tải **📥 CSV (UTF-8-SIG)** / **📥 Excel (.xlsx)**.<br>• Thu gọn mỗi nhận xét xuống 1 dòng <25 từ + `st.expander("💡 Xem giải thích chi tiết")` đóng mặc định.<br>• Tách Biểu đồ 3 thành **2 cột `st.columns(2)` độc lập**, nới biên trục Y +25%, thêm `uniformtext_minsize=9`, `cliponaxis=False`, và rút gọn nhãn `add_hline`/`add_vline`. | Nắm bắt thông điệp cốt lõi trong **30 giây**; 0 lỗi chồng chữ trên mọi biểu đồ; xuất danh sách đặt/xả hàng tức thì. |
| **3** | **Người dùng 03** *(Học viên MBA)* | • Tab 3 chưa trình bày rõ công thức tính mục tiêu 25% và lý do chọn mốc mặc định 45%. | • Bổ sung dòng tóm tắt 1 dòng (`Mục tiêu 25% = 642.6tr • hòa vốn 41.6% • mặc định 45%`) kèm `st.expander("📐 Xem công thức mục tiêu 25% & lý do chọn mốc mặc định 45%")` và thu gọn mục README vào expander. | Minh bạch cơ sở tài chính cho người không chuyên mà vẫn giữ Tab 3 gọn gàng, thoáng mắt. |

---

## 3. Kế Hoạch Vận Hành & Ước Tính Chi Phí 1 Năm (12 Tháng)

### 3.1. Ước tính chi phí vận hành 12 tháng (So sánh 2 phương án)

| Hạng mục chi phí | Phương án A: Streamlit Cloud *(Pilot / SME)* | Phương án B: Cloud VPS nội bộ *(Chính thức — có bảo mật)* | Cơ sở ước tính |
| :--- | ---: | ---: | :--- |
| **1. Hạ tầng chạy ứng dụng (12 tháng)** | `0 VNĐ` | `4,800,000 VNĐ` | VPS 2 vCPU / 2–4 GB RAM (~400k/tháng), không ngủ đông, giới hạn IP/VPN công ty. |
| **2. Tên miền & SSL** | `0 VNĐ` | `400,000 VNĐ` | Tên miền nội bộ + chứng chỉ SSL miễn phí (Let's Encrypt). |
| **3. Nhân sự vận hành & ETL hằng tháng** | `9,000,000 VNĐ` | `9,000,000 VNĐ` | ~3 giờ/tháng × 12 tháng × 250,000 VNĐ/giờ (chạy ETL, kiểm tra 5 số & `data_quality_log.md`). |
| **4. Bảo trì kỹ thuật & kiểm toán 6 tháng/lần** | `3,000,000 VNĐ` | `4,800,000 VNĐ` | Kiểm toán định kỳ + kiểm thử khi nâng cấp phiên bản thư viện. |
| **5. Đào tạo người dùng cuối** | `1,500,000 VNĐ` | `2,000,000 VNĐ` | Hướng dẫn Quản lý kho, Kinh doanh, Mua hàng khai thác Dashboard. |
| **TỔNG CHI PHÍ VẬN HÀNH 1 NĂM (TCO)** | **`13,500,000 VNĐ`** | **`21,000,000 VNĐ`** | Tương đương **1.1 – 1.75 triệu VNĐ/tháng**. |

> **Hiệu quả đầu tư (ROI):** Giải phóng ròng **695.1 triệu VNĐ** vốn ở mốc mặc định 45% → tiết kiệm ước tính **`~139.0 triệu VNĐ/năm`** chi phí lưu kho (hệ số 20%/năm), gấp **6.6x – 10.3x** chi phí vận hành năm đầu (hoàn vốn **< 2 tháng**).

### 3.2. Rủi ro kỹ thuật & Biện pháp ứng phó
1. **Ngủ đông ứng dụng (App Sleeping trên gói miễn phí):** Đánh thức tự động trong ~20 giây hoặc chuyển sang **Phương án B (VPS/Docker 24/7)** khi đưa vào vận hành chính thức.
2. **Lệch định dạng / đổi tên cột file Excel nguồn:** Khóa mẫu file nhập liệu (`Template`) và kiểm tra bắt buộc tên cột ngay đầu `scripts/etl_clean_and_verify.py` (dừng sớm nếu sai schema).
3. **Bảo mật dữ liệu doanh nghiệp trên kho Public:** Chuyển repository sang **Private** hoặc triển khai nội bộ sau VPN + đăng nhập công ty trước khi nạp dữ liệu kinh doanh thật.
4. **Thay đổi phiên bản thư viện Python:** Ghim phiên bản cố định trong `requirements.txt` (`streamlit==1.67.0`, `plotly==7.2.0`, `pandas==3.1.1`, `openpyxl==3.1.5`) cho môi trường sản xuất.

### 3.3. Vị trí nhân sự duy trì sau khi nhóm kết thúc môn học
- **Chủ sở hữu nghiệp vụ (Business Owner):** **Trưởng phòng Kho vận / Chuỗi cung ứng** — phê duyệt điều chỉnh `Ton_Min` / `Ton_Max` hằng quý và giám sát tái bổ sung 6 SKU cảnh báo trước ngày 18–20 hằng tháng.
- **Người vận hành kỹ thuật (Data Steward / Maintainer):** **Chuyên viên Kiểm soát Tồn kho hoặc Chuyên viên BI nội bộ** — chạy `scripts/etl_clean_and_verify.py` vào ngày mùng 1–2 hằng tháng, rà soát `docs/data_quality_log.md` và cập nhật file sạch lên hệ thống.
- **Hỗ trợ hạ tầng (khi dùng Phương án B):** **Chuyên viên IT nội bộ** — quản trị uptime VPS, sao lưu hằng tuần và phân quyền truy cập.
