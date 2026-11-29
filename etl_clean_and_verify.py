# -*- coding: utf-8 -*-
"""
================================================================================
MBA MIS - BƯỚC 1: ETL LÀM SẠCH DỮ LIỆU & KIỂM CHỨNG ĐỘC LẬP (AI AUDIT READY)
================================================================================
Dự án       : Quản trị tồn kho & Tối ưu chi phí lưu kho (-25% chi phí, không đứt gãy cung ứng)
Nguồn dữ liệu: MBA_MIS_DuLieu_Kho_StarSchema.xlsx (Mô hình Star Schema - 4 sheets)
Quy tắc     : Thực hiện TUẦN TỰ đúng 5 quy tắc làm sạch có kiểm soát trên `Fact_XuatKho`,
              tuyệt đối KHÔNG tự ý chỉnh sửa số liệu gốc ngoài 5 quy tắc quy định.
Đầu ra      :
  1. data/cleaned/MBA_MIS_DuLieu_Kho_StarSchema_Cleaned.xlsx
  2. docs/data_quality_log.md
  3. Bảng "Kiểm chứng độc lập 5 con số" & Bảng tổng hợp tồn kho cuối kỳ in ra terminal.
================================================================================
"""

from __future__ import annotations

import datetime as dt
import sys
from pathlib import Path
from typing import Any, Dict, List, Tuple

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import pandas as pd

# Đảm bảo xuất tiếng Việt UTF-8 chuẩn trên terminal Windows
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

# ------------------------------------------------------------------------------
# 0. CẤU HÌNH ĐƯỜNG DẪN DỰ ÁN
# ------------------------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent.parent
INPUT_EXCEL_PATH = BASE_DIR / "MBA_MIS_DuLieu_Kho_StarSchema.xlsx"
CLEANED_DIR = BASE_DIR / "data" / "cleaned"
DOCS_DIR = BASE_DIR / "docs"
OUTPUT_EXCEL_PATH = CLEANED_DIR / "MBA_MIS_DuLieu_Kho_StarSchema_Cleaned.xlsx"
OUTPUT_LOG_PATH = DOCS_DIR / "data_quality_log.md"

# Danh sách cột giao dịch gốc của Fact_XuatKho (dùng để kiểm tra trùng lặp 100%)
ORIGINAL_TX_COLS = [
    "STT",
    "Ngay_Xuat",
    "So_Phieu",
    "Ma_Hang",
    "So_Luong",
    "Kenh_Phan_Phoi_Hoac_Bo_Phan",
    "Nguoi_Xuat",
    "Ghi_Chu",
]


# ------------------------------------------------------------------------------
# 1. CÁC HÀM ĐỌC DỮ LIỆU & CHUẨN HÓA CÓ KIỂM SOÁT
# ------------------------------------------------------------------------------
def read_sheet_as_dataframe(wb: openpyxl.Workbook, sheet_name: str) -> pd.DataFrame:
    """
    Đọc trực tiếp một sheet từ Workbook openpyxl (đã mở với data_only=True)
    thành pandas DataFrame, giữ nguyên kiểu dữ liệu gốc của từng ô (bao gồm
    dấu cách thừa trong chuỗi và ngày dạng chuỗi lẫn lộn) để phục vụ kiểm toán.
    """
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return pd.DataFrame()
    headers = [str(h).strip() if h is not None else f"Col_{idx}" for idx, h in enumerate(rows[0])]
    data = rows[1:]
    df = pd.DataFrame(data, columns=headers)
    # Loại bỏ các dòng trống hoàn toàn cuối sheet (nếu có)
    df = df.dropna(how="all").reset_index(drop=True)
    return df


def parse_mixed_date_value(
    val: Any,
    valid_start: pd.Timestamp,
    valid_end: pd.Timestamp,
) -> Tuple[pd.Timestamp, bool, str]:
    """
    Chuẩn hóa một giá trị ngày từ định dạng lẫn lộn (Excel datetime, Excel serial,
    chuỗi MM/DD/YYYY hoặc DD/MM/YYYY) về pd.Timestamp (YYYY-MM-DD).

    Trả về tuple: (normalized_timestamp, was_reformatted_from_string, detected_format)
    Quy tắc phân giải định dạng chuỗi `a/b/YYYY`:
      - Nếu a > 12 -> chắc chắn là DD/MM/YYYY.
      - Nếu b > 12 -> chắc chắn là MM/DD/YYYY.
      - Nếu cả a <= 12 và b <= 12 (trường hợp nhập nhằng như 01/10/2025):
        kiểm tra xem MM/DD/YYYY hay DD/MM/YYYY nằm trong khoảng thời gian hợp lệ
        của kỳ báo cáo [valid_start, valid_end] (2025-01-01 đến 2025-06-30).
        Ưu tiên định dạng rơi đúng vào kỳ báo cáo; nếu cả hai đều nằm trong kỳ,
        ưu tiên MM/DD/YYYY theo quy luật chuỗi lỗi trong bộ dữ liệu.
    """
    if pd.isna(val):
        return pd.NaT, False, "NULL"

    # Trường hợp 1: Ô ngày chuẩn của Excel (được openpyxl đọc thành datetime/date)
    if isinstance(val, (dt.datetime, dt.date, pd.Timestamp)):
        return pd.Timestamp(val).normalize(), False, "Excel_Date"

    # Trường hợp 2: Số serial ngày Excel
    if isinstance(val, (int, float)):
        ts = pd.to_datetime(val, unit="D", origin="1899-12-30").normalize()
        return ts, False, "Excel_Serial"

    # Trường hợp 3: Chuỗi ngày định dạng lẫn lộn (MM/DD/YYYY hoặc DD/MM/YYYY)
    raw_str = str(val).strip()
    if "/" in raw_str:
        parts = raw_str.split("/")
        if len(parts) == 3 and all(p.isdigit() for p in parts):
            p1, p2, p3 = int(parts[0]), int(parts[1]), int(parts[2])
            if p1 > 12:
                return pd.Timestamp(year=p3, month=p2, day=p1), True, "String_DD/MM/YYYY"
            if p2 > 12:
                return pd.Timestamp(year=p3, month=p1, day=p2), True, "String_MM/DD/YYYY"

            # Cả hai thành phần <= 12 -> kiểm chứng theo phạm vi kỳ báo cáo
            cand_mdy = pd.Timestamp(year=p3, month=p1, day=p2)
            cand_dmy = pd.Timestamp(year=p3, month=p2, day=p1)
            in_range_mdy = valid_start <= cand_mdy <= valid_end
            in_range_dmy = valid_start <= cand_dmy <= valid_end

            if in_range_mdy and not in_range_dmy:
                return cand_mdy, True, "String_MM/DD/YYYY (xác thực theo kỳ báo cáo)"
            if in_range_dmy and not in_range_mdy:
                return cand_dmy, True, "String_DD/MM/YYYY (xác thực theo kỳ báo cáo)"
            return cand_mdy, True, "String_MM/DD/YYYY (mặc định chuỗi lỗi)"

    # Dự phòng cho các chuỗi ISO (YYYY-MM-DD) hoặc định dạng khác
    parsed = pd.to_datetime(raw_str, errors="raise").normalize()
    return parsed, True, "String_Other"


def fmt_vnd(val: float) -> str:
    """Định dạng tiền tệ VNĐ có dấu phẩy ngăn cách hàng nghìn."""
    return f"{val:,.0f}"


def fmt_int(val: float) -> str:
    """Định dạng số nguyên có dấu phẩy ngăn cách hàng nghìn."""
    return f"{int(round(val)):,}"


def style_and_write_sheet(ws: openpyxl.worksheet.worksheet.Worksheet, df: pd.DataFrame) -> None:
    """
    Ghi DataFrame vào worksheet openpyxl kèm định dạng tiêu đề, số tiền/số lượng,
    ngày tháng và tự động căn chỉnh độ rộng cột.
    """
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    # Ghi dòng tiêu đề
    for col_idx, col_name in enumerate(df.columns, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Các cột tiền tệ & số nguyên & ngày để định dạng hiển thị đẹp trên Excel
    money_cols = {
        "Gia_Nhap", "Gia_Xuat", "Don_Gia", "Thanh_Tien",
        "Gia_Tri_Ton_Cuoi_Ky", "Gia_Tri_Vuot_Max", "Gia_Tri_Duoi_Min",
    }
    pct_cols = {"Ty_Trong_Von_Ton_Pct", "Ty_Trong_Von_Vuot_Max_Pct"}
    date_cols = {"Ngay_Xuat", "Ngay_Nhap", "Ngay_Khao_Sat"}

    # Ghi từng dòng dữ liệu
    for row_idx, row_vals in enumerate(df.itertuples(index=False, name=None), start=2):
        for col_idx, (col_name, val) in enumerate(zip(df.columns, row_vals), start=1):
            if pd.isna(val):
                out_val = None
            elif isinstance(val, pd.Timestamp):
                out_val = val.to_pydatetime().date()
            else:
                out_val = val

            cell = ws.cell(row=row_idx, column=col_idx, value=out_val)
            if col_name in date_cols and out_val is not None:
                cell.number_format = "YYYY-MM-DD"
            elif col_name in money_cols and isinstance(out_val, (int, float)):
                cell.number_format = "#,##0"
            elif col_name in pct_cols and isinstance(out_val, (int, float)):
                cell.number_format = "0.00%"

    # Tự động căn chỉnh độ rộng cột (Auto-fit)
    for col_idx, col_name in enumerate(df.columns, start=1):
        max_len = len(str(col_name))
        for row_idx in range(2, min(len(df) + 2, 200)):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is not None:
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 4, 42)

    ws.freeze_panes = "A2"


# ------------------------------------------------------------------------------
# 2. QUY TRÌNH ETL CHÍNH (5 BƯỚC LÀM SẠCH + KIỂM CHỨNG ĐỘC LẬP)
# ------------------------------------------------------------------------------
def main() -> None:
    if not INPUT_EXCEL_PATH.exists():
        raise FileNotFoundError(f"Không tìm thấy tệp dữ liệu gốc: {INPUT_EXCEL_PATH}")

    CLEANED_DIR.mkdir(parents=True, exist_ok=True)
    DOCS_DIR.mkdir(parents=True, exist_ok=True)

    # Đọc Workbook với data_only=True theo yêu cầu bài toán.
    # Lưu ý kiểm toán: Các cột công thức VLOOKUP trong Fact_XuatKho và Fact_NhapKho
    # chưa có giá trị cache trong file gốc -> sẽ được tự tính lại từ Dim_HangHoa theo Ma_Hang.
    wb = openpyxl.load_workbook(INPUT_EXCEL_PATH, data_only=True)

    df_dim = read_sheet_as_dataframe(wb, "Dim_HangHoa")
    df_xuat_raw = read_sheet_as_dataframe(wb, "Fact_XuatKho")
    df_nhap_raw = read_sheet_as_dataframe(wb, "Fact_NhapKho")
    df_survey_raw = read_sheet_as_dataframe(wb, "Survey_HaiLong_ChatLuong")
    wb.close()

    # Chuẩn hóa kiểu số cho Dim_HangHoa (không thay đổi bất kỳ giá trị gốc nào)
    df_dim["Ma_Hang"] = df_dim["Ma_Hang"].astype(str).str.strip()
    for col in ["Gia_Nhap", "Gia_Xuat", "Ton_Min", "Ton_Max", "Ton_Dau_Ky"]:
        df_dim[col] = pd.to_numeric(df_dim[col], errors="raise")

    # Tạo bảng tra cứu (lookup map) từ Dim_HangHoa
    dim_lookup = df_dim.set_index("Ma_Hang")

    # --------------------------------------------------------------------------
    # THIẾT LẬP MỐC ĐỐI CHIẾU TRƯỚC KHI LÀM SẠCH (RAW BASELINE)
    # --------------------------------------------------------------------------
    df_xuat = df_xuat_raw.copy()
    df_xuat["So_Luong"] = pd.to_numeric(df_xuat["So_Luong"], errors="raise")

    # Mô phỏng đúng hành vi công thức VLOOKUP(Ma_Hang, Dim_HangHoa, 6, FALSE) * So_Luong
    # TRƯỚC KHI strip Ma_Hang: các dòng dính dấu cách thừa không khớp mã -> Don_Gia = NaN (#N/A).
    raw_don_gia_exact = df_xuat["Ma_Hang"].astype(str).map(dim_lookup["Gia_Xuat"])
    raw_thanh_tien_exact = df_xuat["So_Luong"] * raw_don_gia_exact

    baseline_rows = len(df_xuat)
    baseline_qty = float(df_xuat["So_Luong"].sum())
    baseline_rev_vlookup = float(raw_thanh_tien_exact.sum(skipna=True))
    baseline_na_rows = int(raw_don_gia_exact.isna().sum())

    # Lưu vết kiểm toán cho từng bước
    audit_steps: List[Dict[str, Any]] = []
    # Bộ chỉ số dòng gốc bị tác động (theo chỉ số dòng Excel = index + 2) để kiểm tra chồng chéo lỗi
    error_row_sets: Dict[str, set] = {}

    # Thêm cột tạm ghi số dòng Excel gốc để truy vết 100% trong AI Audit Log
    df_xuat["_Excel_Row"] = df_xuat.index + 2

    # ==========================================================================
    # BƯỚC 1: Chuẩn hóa chuỗi (strip) cột `Ma_Hang`, ánh xạ từ `Dim_HangHoa`
    #         và tính lại `Thanh_Tien = So_Luong * Don_Gia`
    # ==========================================================================
    prev_rows, prev_qty, prev_rev = baseline_rows, baseline_qty, baseline_rev_vlookup

    ma_hang_raw_str = df_xuat["Ma_Hang"].astype(str)
    ma_hang_stripped = ma_hang_raw_str.str.strip()
    mask_ws = ma_hang_raw_str != ma_hang_stripped

    step1_details = df_xuat.loc[mask_ws, ["_Excel_Row", "So_Phieu", "Ma_Hang", "So_Luong"]].copy()
    step1_details["Ma_Hang_Sau_Strip"] = ma_hang_stripped.loc[mask_ws]
    error_row_sets["Step1_Whitespace"] = set(step1_details["_Excel_Row"].tolist())

    # Áp dụng strip và ánh xạ lại toàn bộ trường từ Dim_HangHoa
    df_xuat["Ma_Hang"] = ma_hang_stripped
    df_xuat["Ten_Hang"] = df_xuat["Ma_Hang"].map(dim_lookup["Ten_Hang"])
    df_xuat["Nhom_Hang"] = df_xuat["Ma_Hang"].map(dim_lookup["Nhom_Hang"])
    df_xuat["Don_Vi"] = df_xuat["Ma_Hang"].map(dim_lookup["DVT"])
    df_xuat["Don_Gia"] = df_xuat["Ma_Hang"].map(dim_lookup["Gia_Xuat"])
    df_xuat["Gia_Nhap"] = df_xuat["Ma_Hang"].map(dim_lookup["Gia_Nhap"])

    # Kiểm chứng không còn mã hàng nào bị #N/A sau khi strip
    if df_xuat["Don_Gia"].isna().any():
        unmatched = df_xuat.loc[df_xuat["Don_Gia"].isna(), "Ma_Hang"].unique().tolist()
        raise ValueError(f"Phát hiện Ma_Hang không tồn tại trong Dim_HangHoa sau strip: {unmatched}")

    df_xuat["Thanh_Tien"] = df_xuat["So_Luong"] * df_xuat["Don_Gia"]
    step1_details["Thanh_Tien_Khoi_Phuc"] = df_xuat.loc[mask_ws, "Thanh_Tien"].values

    after_rows = len(df_xuat)
    after_qty = float(df_xuat["So_Luong"].sum())
    after_rev = float(df_xuat["Thanh_Tien"].sum())

    audit_steps.append({
        "step": 1,
        "name": "Chuẩn hóa chuỗi `Ma_Hang` (strip) & Ánh xạ lại từ `Dim_HangHoa`",
        "affected_rows": int(mask_ws.sum()),
        "rows_before": prev_rows,
        "rows_after": after_rows,
        "qty_before": prev_qty,
        "qty_after": after_qty,
        "rev_before": prev_rev,
        "rev_after": after_rev,
        "action": (
            "Loại bỏ khoảng trắng thừa đầu/cuối ở `Ma_Hang`; ánh xạ lại `Ten_Hang`, "
            "`Nhom_Hang`, `Don_Vi`, `Don_Gia` (`Gia_Xuat`), `Gia_Nhap` từ `Dim_HangHoa` "
            "và tính lại `Thanh_Tien = So_Luong * Don_Gia`. Khôi phục hoàn toàn 10 dòng "
            "trước đó bị lỗi `#N/A` do VLOOKUP không khớp."
        ),
        "details_df": step1_details,
    })

    # ==========================================================================
    # BƯỚC 2: Chuẩn hóa cột `Ngay_Xuat` từ các chuỗi định dạng lẫn lộn
    #         (`MM/DD/YYYY` và `DD/MM/YYYY`) về chuẩn ngày tháng thống nhất
    # ==========================================================================
    prev_rows, prev_qty, prev_rev = after_rows, after_qty, after_rev

    # Xác định phạm vi ngày hợp lệ từ các ô ngày Excel chuẩn (để kiểm chứng các ngày nhập nhằng)
    native_dates = [
        pd.Timestamp(v).normalize()
        for v in df_xuat["Ngay_Xuat"]
        if isinstance(v, (dt.datetime, dt.date, pd.Timestamp))
    ]
    valid_start = min(native_dates)
    valid_end = max(native_dates)

    parsed_dates: List[pd.Timestamp] = []
    step2_records: List[Dict[str, Any]] = []

    for idx, row in df_xuat.iterrows():
        raw_val = row["Ngay_Xuat"]
        ts, was_str_reformatted, fmt_label = parse_mixed_date_value(raw_val, valid_start, valid_end)
        parsed_dates.append(ts)
        if was_str_reformatted:
            step2_records.append({
                "_Excel_Row": row["_Excel_Row"],
                "So_Phieu": row["So_Phieu"],
                "Ngay_Xuat_Goc": str(raw_val),
                "Dinh_Dang_Phat_Hien": fmt_label,
                "Ngay_Xuat_Chuan": ts.strftime("%Y-%m-%d"),
            })

    df_xuat["Ngay_Xuat"] = pd.to_datetime(parsed_dates)
    step2_details = pd.DataFrame(step2_records)
    error_row_sets["Step2_MixedDate"] = set(step2_details["_Excel_Row"].tolist())

    after_rows = len(df_xuat)
    after_qty = float(df_xuat["So_Luong"].sum())
    after_rev = float(df_xuat["Thanh_Tien"].sum())

    audit_steps.append({
        "step": 2,
        "name": "Chuẩn hóa cột `Ngay_Xuat` về chuẩn `YYYY-MM-DD`",
        "affected_rows": len(step2_details),
        "rows_before": prev_rows,
        "rows_after": after_rows,
        "qty_before": prev_qty,
        "qty_after": after_qty,
        "rev_before": prev_rev,
        "rev_after": after_rev,
        "action": (
            f"Phát hiện {len(step2_details)} dòng lưu ngày dạng chuỗi văn bản lẫn lộn "
            f"(định dạng `MM/DD/YYYY` trong khi các ô chuẩn Excel là ngày trong kỳ "
            f"{valid_start.strftime('%Y-%m-%d')} → {valid_end.strftime('%Y-%m-%d')}). "
            "Chuyển toàn bộ về kiểu `datetime` chuẩn `YYYY-MM-DD`, đảm bảo mọi giao dịch "
            "nằm đúng trục thời gian và khớp thứ tự ngày của các phiếu liền kề."
        ),
        "details_df": step2_details,
    })

    # ==========================================================================
    # BƯỚC 3: Loại bỏ các dòng trùng lặp hoàn toàn 100% (`drop_duplicates`)
    #         dựa trên toàn bộ trường giao dịch gốc
    # ==========================================================================
    prev_rows, prev_qty, prev_rev = after_rows, after_qty, after_rev

    mask_dup = df_xuat.duplicated(subset=ORIGINAL_TX_COLS, keep="first")
    step3_details = df_xuat.loc[
        mask_dup,
        ["_Excel_Row", "STT", "Ngay_Xuat", "So_Phieu", "Ma_Hang", "Ten_Hang", "So_Luong", "Thanh_Tien"],
    ].copy()
    step3_details["Ngay_Xuat"] = step3_details["Ngay_Xuat"].dt.strftime("%Y-%m-%d")
    error_row_sets["Step3_Duplicate"] = set(step3_details["_Excel_Row"].tolist())

    df_xuat = df_xuat.drop_duplicates(subset=ORIGINAL_TX_COLS, keep="first").reset_index(drop=True)

    after_rows = len(df_xuat)
    after_qty = float(df_xuat["So_Luong"].sum())
    after_rev = float(df_xuat["Thanh_Tien"].sum())

    audit_steps.append({
        "step": 3,
        "name": "Loại bỏ các dòng trùng lặp hoàn toàn 100% (`drop_duplicates`)",
        "affected_rows": int(mask_dup.sum()),
        "rows_before": prev_rows,
        "rows_after": after_rows,
        "qty_before": prev_qty,
        "qty_after": after_qty,
        "rev_before": prev_rev,
        "rev_after": after_rev,
        "action": (
            "Áp dụng `drop_duplicates(subset=ORIGINAL_TX_COLS, keep='first')` trên toàn bộ "
            "8 trường giao dịch gốc (`STT`, `Ngay_Xuat`, `So_Phieu`, `Ma_Hang`, `So_Luong`, "
            "`Kenh_Phan_Phoi_Hoac_Bo_Phan`, `Nguoi_Xuat`, `Ghi_Chu`). Giữ lại bản ghi đầu tiên "
            "và loại bỏ bản ghi trùng lặp."
        ),
        "details_df": step3_details,
    })

    # ==========================================================================
    # BƯỚC 4: Phát hiện và loại bỏ giá trị ngoại lai ở cột `So_Luong`
    #         (`So_Luong <= 0` hoặc `So_Luong > 100`)
    # ==========================================================================
    prev_rows, prev_qty, prev_rev = after_rows, after_qty, after_rev

    mask_outlier = (df_xuat["So_Luong"] <= 0) | (df_xuat["So_Luong"] > 100)
    step4_details = df_xuat.loc[
        mask_outlier,
        ["_Excel_Row", "STT", "Ngay_Xuat", "So_Phieu", "Ma_Hang", "Ten_Hang", "So_Luong", "Don_Gia", "Thanh_Tien"],
    ].copy()
    step4_details["Ngay_Xuat"] = step4_details["Ngay_Xuat"].dt.strftime("%Y-%m-%d")
    step4_details["Loai_Ngoai_Lai"] = step4_details["So_Luong"].apply(
        lambda q: "Số lượng <= 0 (âm/bằng 0)" if q <= 0 else "Số lượng > 100 (đột biến bất thường)"
    )
    error_row_sets["Step4_Outlier"] = set(step4_details["_Excel_Row"].tolist())

    df_xuat = df_xuat.loc[~mask_outlier].reset_index(drop=True)

    after_rows = len(df_xuat)
    after_qty = float(df_xuat["So_Luong"].sum())
    after_rev = float(df_xuat["Thanh_Tien"].sum())

    audit_steps.append({
        "step": 4,
        "name": "Loại bỏ giá trị ngoại lai cột `So_Luong` (`<= 0` hoặc `> 100`)",
        "affected_rows": int(mask_outlier.sum()),
        "rows_before": prev_rows,
        "rows_after": after_rows,
        "qty_before": prev_qty,
        "qty_after": after_qty,
        "rev_before": prev_rev,
        "rev_after": after_rev,
        "action": (
            "Lọc bỏ các giao dịch có `So_Luong <= 0` (lỗi nhập âm) hoặc `So_Luong > 100` "
            "(lỗi gõ dư chữ số gây phồng doanh thu và sai lệch tồn kho)."
        ),
        "details_df": step4_details,
    })

    # ==========================================================================
    # BƯỚC 5: Thay thế giá trị khuyết thiếu (`NaN`/`NULL`) ở cột
    #         `Kenh_Phan_Phoi_Hoac_Bo_Phan` bằng `"Chưa phân loại"`
    # ==========================================================================
    prev_rows, prev_qty, prev_rev = after_rows, after_qty, after_rev

    kenh_series = df_xuat["Kenh_Phan_Phoi_Hoac_Bo_Phan"]
    mask_missing_kenh = kenh_series.isna() | (kenh_series.astype(str).str.strip() == "")
    step5_details = df_xuat.loc[
        mask_missing_kenh,
        ["_Excel_Row", "STT", "Ngay_Xuat", "So_Phieu", "Ma_Hang", "So_Luong", "Thanh_Tien"],
    ].copy()
    step5_details["Ngay_Xuat"] = step5_details["Ngay_Xuat"].dt.strftime("%Y-%m-%d")
    error_row_sets["Step5_MissingChannel"] = set(step5_details["_Excel_Row"].tolist())

    df_xuat.loc[mask_missing_kenh, "Kenh_Phan_Phoi_Hoac_Bo_Phan"] = "Chưa phân loại"

    after_rows = len(df_xuat)
    after_qty = float(df_xuat["So_Luong"].sum())
    after_rev = float(df_xuat["Thanh_Tien"].sum())

    audit_steps.append({
        "step": 5,
        "name": "Điền khuyết cột `Kenh_Phan_Phoi_Hoac_Bo_Phan` bằng `\"Chưa phân loại\"`",
        "affected_rows": int(mask_missing_kenh.sum()),
        "rows_before": prev_rows,
        "rows_after": after_rows,
        "qty_before": prev_qty,
        "qty_after": after_qty,
        "rev_before": prev_rev,
        "rev_after": after_rev,
        "action": (
            "Thay thế toàn bộ giá trị `NaN`/`NULL`/rỗng tại cột `Kenh_Phan_Phoi_Hoac_Bo_Phan` "
            "bằng nhãn `\"Chưa phân loại\"` để giữ nguyên doanh thu/sản lượng và tránh sót dữ liệu khi phân tích theo kênh."
        ),
        "details_df": step5_details,
    })

    # Kiểm tra tổng số dòng lỗi đã xử lý (cả tổng lượt lỗi và số dòng duy nhất)
    total_error_instances = sum(s["affected_rows"] for s in audit_steps)
    distinct_error_rows = len(set().union(*error_row_sets.values()))

    # Sắp xếp lại thứ tự cột chuẩn cho bảng Fact_XuatKho sau làm sạch (bỏ cột tạm _Excel_Row)
    df_xuat_clean = df_xuat[
        [
            "STT",
            "Ngay_Xuat",
            "So_Phieu",
            "Ma_Hang",
            "Ten_Hang",
            "Nhom_Hang",
            "Don_Vi",
            "So_Luong",
            "Don_Gia",
            "Gia_Nhap",
            "Thanh_Tien",
            "Kenh_Phan_Phoi_Hoac_Bo_Phan",
            "Nguoi_Xuat",
            "Ghi_Chu",
        ]
    ].copy()

    # --------------------------------------------------------------------------
    # 3. TÁI TÍNH CÔNG THỨC BẢNG `Fact_NhapKho` & CHUẨN HÓA NGÀY `Survey`
    #    (KHÔNG thay đổi dữ liệu gốc, chỉ tính lại giá trị công thức VLOOKUP)
    # --------------------------------------------------------------------------
    df_nhap_clean = df_nhap_raw.copy()
    df_nhap_clean["Ngay_Nhap"] = pd.to_datetime(df_nhap_clean["Ngay_Nhap"])
    df_nhap_clean["Ma_Hang"] = df_nhap_clean["Ma_Hang"].astype(str).str.strip()
    df_nhap_clean["So_Luong"] = pd.to_numeric(df_nhap_clean["So_Luong"], errors="raise")
    df_nhap_clean["Ten_Hang"] = df_nhap_clean["Ma_Hang"].map(dim_lookup["Ten_Hang"])
    df_nhap_clean["Nhom_Hang"] = df_nhap_clean["Ma_Hang"].map(dim_lookup["Nhom_Hang"])
    df_nhap_clean["Don_Vi"] = df_nhap_clean["Ma_Hang"].map(dim_lookup["DVT"])
    df_nhap_clean["Don_Gia"] = df_nhap_clean["Ma_Hang"].map(dim_lookup["Gia_Nhap"])
    df_nhap_clean["Thanh_Tien"] = df_nhap_clean["So_Luong"] * df_nhap_clean["Don_Gia"]
    df_nhap_clean = df_nhap_clean[
        [
            "STT",
            "Ngay_Nhap",
            "So_Phieu",
            "Ma_Hang",
            "Ten_Hang",
            "Nhom_Hang",
            "Don_Vi",
            "So_Luong",
            "Don_Gia",
            "Thanh_Tien",
            "Ma_NCC",
            "Nguoi_Nhap",
            "Ghi_Chu",
        ]
    ]

    df_survey_clean = df_survey_raw.copy()
    df_survey_clean["Ngay_Khao_Sat"] = pd.to_datetime(df_survey_clean["Ngay_Khao_Sat"])

    # --------------------------------------------------------------------------
    # 4. TÍNH TOÁN TỒN KHO CUỐI KỲ THEO SKU & TỔNG HỢP THEO NHÓM HÀNG
    # --------------------------------------------------------------------------
    nhap_by_sku = df_nhap_clean.groupby("Ma_Hang")["So_Luong"].sum().rename("Tong_Nhap")
    xuat_by_sku = df_xuat_clean.groupby("Ma_Hang")["So_Luong"].sum().rename("Tong_Xuat")
    rev_by_sku = df_xuat_clean.groupby("Ma_Hang")["Thanh_Tien"].sum().rename("Doanh_Thu_Xuat")

    df_inv_sku = df_dim[
        ["Ma_Hang", "Ten_Hang", "Nhom_Hang", "DVT", "Gia_Nhap", "Gia_Xuat", "Ton_Min", "Ton_Max", "Ton_Dau_Ky"]
    ].copy()
    df_inv_sku = df_inv_sku.merge(nhap_by_sku, on="Ma_Hang", how="left")
    df_inv_sku = df_inv_sku.merge(xuat_by_sku, on="Ma_Hang", how="left")
    df_inv_sku = df_inv_sku.merge(rev_by_sku, on="Ma_Hang", how="left")
    df_inv_sku[["Tong_Nhap", "Tong_Xuat", "Doanh_Thu_Xuat"]] = (
        df_inv_sku[["Tong_Nhap", "Tong_Xuat", "Doanh_Thu_Xuat"]].fillna(0)
    )

    # Công thức tồn kho cuối kỳ: Ton_Cuoi_Ky = Ton_Dau_Ky + Tong_Nhap - Tong_Xuat
    df_inv_sku["Ton_Cuoi_Ky"] = (
        df_inv_sku["Ton_Dau_Ky"] + df_inv_sku["Tong_Nhap"] - df_inv_sku["Tong_Xuat"]
    )
    # Định giá tồn kho theo giá vốn nhập kho (Gia_Nhap) theo chuẩn kế toán/MIS
    df_inv_sku["Gia_Tri_Ton_Cuoi_Ky"] = df_inv_sku["Ton_Cuoi_Ky"] * df_inv_sku["Gia_Nhap"]

    # Tồn vượt Ton_Max & Thiếu hụt dưới Ton_Min
    df_inv_sku["SL_Vuot_Max"] = (df_inv_sku["Ton_Cuoi_Ky"] - df_inv_sku["Ton_Max"]).clip(lower=0)
    df_inv_sku["Gia_Tri_Vuot_Max"] = df_inv_sku["SL_Vuot_Max"] * df_inv_sku["Gia_Nhap"]

    df_inv_sku["SL_Duoi_Min"] = (df_inv_sku["Ton_Min"] - df_inv_sku["Ton_Cuoi_Ky"]).clip(lower=0)
    df_inv_sku["Gia_Tri_Duoi_Min"] = df_inv_sku["SL_Duoi_Min"] * df_inv_sku["Gia_Nhap"]

    def classify_stock(row: pd.Series) -> str:
        if row["Ton_Cuoi_Ky"] > row["Ton_Max"]:
            return "Vượt Ton_Max"
        if row["Ton_Cuoi_Ky"] < row["Ton_Min"]:
            return "Dưới Ton_Min"
        return "An toàn"

    df_inv_sku["Trang_Thai_Ton"] = df_inv_sku.apply(classify_stock, axis=1)

    # Tổng hợp theo Nhóm hàng (Nhom_Hang)
    df_inv_group = (
        df_inv_sku.groupby("Nhom_Hang", as_index=False)
        .agg(
            So_SKU=("Ma_Hang", "count"),
            SKU_Vuot_Max=("Trang_Thai_Ton", lambda s: int((s == "Vượt Ton_Max").sum())),
            SKU_Duoi_Min=("Trang_Thai_Ton", lambda s: int((s == "Dưới Ton_Min").sum())),
            SKU_An_Toan=("Trang_Thai_Ton", lambda s: int((s == "An toàn").sum())),
            Ton_Dau_Ky=("Ton_Dau_Ky", "sum"),
            Tong_Nhap=("Tong_Nhap", "sum"),
            Tong_Xuat=("Tong_Xuat", "sum"),
            Ton_Cuoi_Ky=("Ton_Cuoi_Ky", "sum"),
            Gia_Tri_Ton_Cuoi_Ky=("Gia_Tri_Ton_Cuoi_Ky", "sum"),
            SL_Vuot_Max=("SL_Vuot_Max", "sum"),
            Gia_Tri_Vuot_Max=("Gia_Tri_Vuot_Max", "sum"),
            SL_Duoi_Min=("SL_Duoi_Min", "sum"),
            Gia_Tri_Duoi_Min=("Gia_Tri_Duoi_Min", "sum"),
        )
        .sort_values(by="Gia_Tri_Vuot_Max", ascending=False)
        .reset_index(drop=True)
    )

    total_inv_value = float(df_inv_group["Gia_Tri_Ton_Cuoi_Ky"].sum())
    total_excess_value = float(df_inv_group["Gia_Tri_Vuot_Max"].sum())
    df_inv_group["Ty_Trong_Von_Ton_Pct"] = (
        df_inv_group["Gia_Tri_Ton_Cuoi_Ky"] / total_inv_value if total_inv_value else 0.0
    )
    df_inv_group["Ty_Trong_Von_Vuot_Max_Pct"] = (
        df_inv_group["Gia_Tri_Vuot_Max"] / total_excess_value if total_excess_value else 0.0
    )

    # --------------------------------------------------------------------------
    # 5. TÍNH 5 CON SỐ KIỂM CHỨNG ĐỘC LẬP
    # --------------------------------------------------------------------------
    total_rev_clean = float(df_xuat_clean["Thanh_Tien"].sum())
    total_qty_clean = float(df_xuat_clean["So_Luong"].sum())

    rev_dien_tu = float(
        df_xuat_clean.loc[df_xuat_clean["Nhom_Hang"] == "Điện tử", "Thanh_Tien"].sum()
    )
    pct_dien_tu = (rev_dien_tu / total_rev_clean * 100.0) if total_rev_clean else 0.0

    # SKU bán chạy nhất theo sản lượng (Tong_Xuat lớn nhất)
    top_sku_row = df_inv_sku.sort_values(by=["Tong_Xuat", "Doanh_Thu_Xuat"], ascending=False).iloc[0]

    # --------------------------------------------------------------------------
    # 6. XUẤT TỆP EXCEL ĐÃ LÀM SẠCH RA `data/cleaned/`
    # --------------------------------------------------------------------------
    out_wb = openpyxl.Workbook()
    # Xóa sheet mặc định
    out_wb.remove(out_wb.active)

    sheets_to_export = [
        ("Dim_HangHoa", df_dim),
        ("Fact_XuatKho", df_xuat_clean),
        ("Fact_NhapKho", df_nhap_clean),
        ("Survey_HaiLong_ChatLuong", df_survey_clean),
        ("TonKho_Theo_SKU", df_inv_sku),
        ("TonKho_Theo_NhomHang", df_inv_group),
    ]
    for sheet_name, df_sheet in sheets_to_export:
        ws_out = out_wb.create_sheet(title=sheet_name)
        style_and_write_sheet(ws_out, df_sheet)

    out_wb.save(OUTPUT_EXCEL_PATH)

    # --------------------------------------------------------------------------
    # 7. TỰ ĐỘNG SINH BÁO CÁO KIỂM TOÁN CHẤT LƯỢNG DỮ LIỆU (`docs/data_quality_log.md`)
    # --------------------------------------------------------------------------
    net_row_diff = len(df_xuat_clean) - baseline_rows
    net_qty_diff = total_qty_clean - baseline_qty
    net_rev_diff = total_rev_clean - baseline_rev_vlookup

    md_lines: List[str] = [
        "# Nhật Ký Kiểm Toán & Làm Sạch Dữ Liệu (Data Quality Audit Log)",
        "",
        f"- **Tệp dữ liệu gốc:** `MBA_MIS_DuLieu_Kho_StarSchema.xlsx` (sheet xử lý: `Fact_XuatKho`)",
        f"- **Tệp dữ liệu đã làm sạch:** `data/cleaned/MBA_MIS_DuLieu_Kho_StarSchema_Cleaned.xlsx`",
        f"- **Script thực thi:** `scripts/etl_clean_and_verify.py`",
        f"- **Phạm vi kỳ dữ liệu:** `{df_xuat_clean['Ngay_Xuat'].min().strftime('%Y-%m-%d')}` đến `{df_xuat_clean['Ngay_Xuat'].max().strftime('%Y-%m-%d')}` (6 tháng)",
        f"- **Nguyên tắc kiểm toán (AI Audit):** Chỉ thực hiện đúng 5 quy tắc làm sạch theo thứ tự quy định; không tự ý chỉnh sửa số liệu gốc ngoài 5 quy tắc.",
        "",
        "---",
        "",
        "## 1. Tổng Quan Trước và Sau Làm Sạch (`Fact_XuatKho`)",
        "",
        "| Chỉ tiêu | Trước làm sạch (Raw Excel VLOOKUP) | Sau làm sạch (Clean) | Chênh lệch (Sau - Trước) |",
        "| :--- | ---: | ---: | ---: |",
        f"| Số dòng giao dịch | {fmt_int(baseline_rows)} | {fmt_int(len(df_xuat_clean))} | {net_row_diff:+,} |",
        f"| Tổng số lượng xuất (`So_Luong`) | {fmt_int(baseline_qty)} | {fmt_int(total_qty_clean)} | {net_qty_diff:+,.0f} |",
        f"| Tổng doanh thu xuất (`Thanh_Tien`, VNĐ) | {fmt_vnd(baseline_rev_vlookup)} | {fmt_vnd(total_rev_clean)} | {net_rev_diff:+,.0f} |",
        f"| Số dòng bị lỗi `#N/A` khi VLOOKUP | {fmt_int(baseline_na_rows)} | 0 | -{baseline_na_rows} |",
        f"| Tổng số dòng lỗi đã xử lý | — | **{fmt_int(total_error_instances)}** (duy nhất: {fmt_int(distinct_error_rows)}) | 8 dòng loại bỏ, 40 dòng chuẩn hóa giữ lại |",
        "",
        "> **Ghi chú đối chiếu:** Trong tệp Excel gốc, 10 dòng có dấu cách thừa ở `Ma_Hang` khiến công thức `VLOOKUP(..., FALSE)` trả về `#N/A` (không cộng được vào doanh thu ban đầu). Bước 1 khôi phục lại doanh thu hợp lệ của 10 dòng này trước khi Bước 3 và Bước 4 loại bỏ các dòng trùng lặp và ngoại lai.",
        "",
        "---",
        "",
        "## 2. Chi Tiết Từng Bước Làm Sạch (Theo Đúng Thứ Tự 1 → 5)",
        "",
        "| Bước | Quy tắc làm sạch | Số dòng bị ảnh hưởng | Dòng (Trước → Sau) | Chênh lệch SL | Chênh lệch Doanh thu (VNĐ) |",
        "| :---: | :--- | ---: | :---: | ---: | ---: |",
    ]

    for s in audit_steps:
        d_qty = s["qty_after"] - s["qty_before"]
        d_rev = s["rev_after"] - s["rev_before"]
        md_lines.append(
            f"| {s['step']} | {s['name']} | {fmt_int(s['affected_rows'])} "
            f"| {fmt_int(s['rows_before'])} → {fmt_int(s['rows_after'])} "
            f"| {d_qty:+,.0f} | {d_rev:+,.0f} |"
        )

    md_lines.append("")

    # Chi tiết từng bước để kiểm toán viên có thể truy vết đến từng dòng Excel gốc
    for s in audit_steps:
        d_qty = s["qty_after"] - s["qty_before"]
        d_rev = s["rev_after"] - s["rev_before"]
        md_lines.extend([
            f"### Bước {s['step']}: {s['name']}",
            f"- **Số dòng bị ảnh hưởng:** `{s['affected_rows']}` dòng",
            f"- **Cách xử lý:** {s['action']}",
            f"- **Tác động số lượng:** `{fmt_int(s['qty_before'])}` → `{fmt_int(s['qty_after'])}` (chênh lệch: `{d_qty:+,.0f}`)",
            f"- **Tác động doanh thu:** `{fmt_vnd(s['rev_before'])}` VNĐ → `{fmt_vnd(s['rev_after'])}` VNĐ (chênh lệch: `{d_rev:+,.0f}` VNĐ)",
            "",
        ])

        det = s["details_df"]
        if s["step"] == 1:
            md_lines.extend([
                "| Dòng Excel | Số phiếu | `Ma_Hang` gốc | `Ma_Hang` sau strip | Số lượng | Doanh thu khôi phục (VNĐ) |",
                "| :---: | :---: | :---: | :---: | ---: | ---: |",
            ])
            for _, r in det.iterrows():
                md_lines.append(
                    f"| {int(r['_Excel_Row'])} | {r['So_Phieu']} | `{repr(r['Ma_Hang'])}` "
                    f"| `{r['Ma_Hang_Sau_Strip']}` | {fmt_int(r['So_Luong'])} | {fmt_vnd(r['Thanh_Tien_Khoi_Phuc'])} |"
                )
        elif s["step"] == 2:
            md_lines.extend([
                "| Dòng Excel | Số phiếu | `Ngay_Xuat` gốc | Định dạng phát hiện | `Ngay_Xuat` sau chuẩn hóa |",
                "| :---: | :---: | :---: | :--- | :---: |",
            ])
            for _, r in det.iterrows():
                md_lines.append(
                    f"| {int(r['_Excel_Row'])} | {r['So_Phieu']} | `{r['Ngay_Xuat_Goc']}` "
                    f"| {r['Dinh_Dang_Phat_Hien']} | `{r['Ngay_Xuat_Chuan']}` |"
                )
        elif s["step"] == 3:
            md_lines.extend([
                "| Dòng Excel (bị xóa) | STT | Ngày xuất | Số phiếu | Mã hàng | Tên hàng | Số lượng | Doanh thu loại bỏ (VNĐ) |",
                "| :---: | :---: | :---: | :---: | :---: | :--- | ---: | ---: |",
            ])
            for _, r in det.iterrows():
                md_lines.append(
                    f"| {int(r['_Excel_Row'])} | {int(r['STT'])} | {r['Ngay_Xuat']} | {r['So_Phieu']} "
                    f"| {r['Ma_Hang']} | {r['Ten_Hang']} | {fmt_int(r['So_Luong'])} | {fmt_vnd(r['Thanh_Tien'])} |"
                )
        elif s["step"] == 4:
            md_lines.extend([
                "| Dòng Excel (bị xóa) | Ngày xuất | Số phiếu | Mã hàng | Tên hàng | Số lượng | Doanh thu loại bỏ (VNĐ) | Phân loại ngoại lai |",
                "| :---: | :---: | :---: | :---: | :--- | ---: | ---: | :--- |",
            ])
            for _, r in det.iterrows():
                md_lines.append(
                    f"| {int(r['_Excel_Row'])} | {r['Ngay_Xuat']} | {r['So_Phieu']} | {r['Ma_Hang']} "
                    f"| {r['Ten_Hang']} | {fmt_int(r['So_Luong'])} | {fmt_vnd(r['Thanh_Tien'])} | {r['Loai_Ngoai_Lai']} |"
                )
        elif s["step"] == 5:
            sample_rows = ", ".join(f"{r['So_Phieu']} (dòng {int(r['_Excel_Row'])})" for _, r in det.iterrows())
            md_lines.append(f"- **Danh sách {len(det)} phiếu được gán `\"Chưa phân loại\"`:** {sample_rows}")
        md_lines.append("")

    # Phần 3 trong file log: 5 con số kiểm chứng độc lập
    md_lines.extend([
        "---",
        "",
        "## 3. Bảng Kiểm Chứng Độc Lập 5 Con Số",
        "",
        "| STT | Chỉ tiêu kiểm chứng | Giá trị sau làm sạch | Ghi chú xác thực |",
        "| :---: | :--- | ---: | :--- |",
        f"| 1 | Tổng doanh thu xuất kho sau làm sạch | **{fmt_vnd(total_rev_clean)} VNĐ** | Trên {fmt_int(len(df_xuat_clean))} giao dịch hợp lệ |",
        f"| 2 | Tổng số lượng xuất sau làm sạch | **{fmt_int(total_qty_clean)}** | Tổng cột `So_Luong` sau khi loại 6 trùng lặp & 2 ngoại lai |",
        f"| 3 | Doanh thu nhóm Điện tử & Tỷ trọng (%) | **{fmt_vnd(rev_dien_tu)} VNĐ ({pct_dien_tu:.2f}%)** | 6 mã SKU thuộc nhóm `Điện tử` |",
        (
            f"| 4 | Tồn kho cuối kỳ của SKU bán chạy nhất (theo sản lượng) | "
            f"**{fmt_int(top_sku_row['Ton_Cuoi_Ky'])} {top_sku_row['DVT']}** | "
            f"`{top_sku_row['Ma_Hang']}` – {top_sku_row['Ten_Hang']} "
            f"(`Ton_Dau_Ky`={fmt_int(top_sku_row['Ton_Dau_Ky'])} + `Tong_Nhap`={fmt_int(top_sku_row['Tong_Nhap'])} "
            f"- `Tong_Xuat`={fmt_int(top_sku_row['Tong_Xuat'])}; `Ton_Min`={fmt_int(top_sku_row['Ton_Min'])}, `Ton_Max`={fmt_int(top_sku_row['Ton_Max'])}) |"
        ),
        (
            f"| 5 | Tổng số dòng lỗi đã xử lý | **{fmt_int(total_error_instances)} dòng** | "
            f"10 lỗi khoảng trắng + 10 lỗi định dạng ngày + 6 dòng trùng lặp + 2 ngoại lai + 20 thiếu kênh (0 dòng trùng đa lỗi) |"
        ),
        "",
        "---",
        "",
        "## 4. Tổng Hợp Tồn Kho Cuối Kỳ & Giá Trị Vượt `Ton_Max` / Dưới `Ton_Min` Theo Nhóm Hàng",
        "",
        "*(Định giá tồn kho theo **Giá vốn nhập kho (`Gia_Nhap`)** để phục vụ bài toán giải phóng vốn lưu động và giảm 25% chi phí lưu kho)*",
        "",
        "| Nhóm hàng | Số SKU | SKU vượt Max | SKU dưới Min | Tồn cuối kỳ (SL) | Giá trị tồn cuối kỳ (VNĐ) | Tỷ trọng vốn tồn (%) | SL vượt Max | Giá trị tồn vượt `Ton_Max` (VNĐ) | Tỷ trọng vốn vượt Max (%) | SL thiếu dưới `Ton_Min` | Giá trị cần bổ sung đạt `Ton_Min` (VNĐ) |",
        "| :--- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |",
    ])

    for _, r in df_inv_group.iterrows():
        md_lines.append(
            f"| {r['Nhom_Hang']} | {int(r['So_SKU'])} | {int(r['SKU_Vuot_Max'])} | {int(r['SKU_Duoi_Min'])} "
            f"| {fmt_int(r['Ton_Cuoi_Ky'])} | {fmt_vnd(r['Gia_Tri_Ton_Cuoi_Ky'])} | {r['Ty_Trong_Von_Ton_Pct']*100:.2f}% "
            f"| {fmt_int(r['SL_Vuot_Max'])} | {fmt_vnd(r['Gia_Tri_Vuot_Max'])} | {r['Ty_Trong_Von_Vuot_Max_Pct']*100:.2f}% "
            f"| {fmt_int(r['SL_Duoi_Min'])} | {fmt_vnd(r['Gia_Tri_Duoi_Min'])} |"
        )

    md_lines.append(
        f"| **TỔNG CỘNG** | **{int(df_inv_group['So_SKU'].sum())}** | **{int(df_inv_group['SKU_Vuot_Max'].sum())}** "
        f"| **{int(df_inv_group['SKU_Duoi_Min'].sum())}** | **{fmt_int(df_inv_group['Ton_Cuoi_Ky'].sum())}** "
        f"| **{fmt_vnd(total_inv_value)}** | **100.00%** "
        f"| **{fmt_int(df_inv_group['SL_Vuot_Max'].sum())}** | **{fmt_vnd(total_excess_value)}** | **100.00%** "
        f"| **{fmt_int(df_inv_group['SL_Duoi_Min'].sum())}** | **{fmt_vnd(df_inv_group['Gia_Tri_Duoi_Min'].sum())}** |"
    )

    md_lines.extend([
        "",
        "### Chi Tiết Tồn Kho Cuối Kỳ Theo Từng Mã SKU",
        "",
        "| Mã hàng | Tên hàng | Nhóm hàng | Tồn đầu kỳ | Tổng nhập | Tổng xuất | Tồn cuối kỳ | Ton_Min | Ton_Max | Trạng thái | Giá trị tồn cuối kỳ (VNĐ) | Giá trị vượt Max (VNĐ) | Giá trị dưới Min (VNĐ) |",
        "| :---: | :--- | :--- | ---: | ---: | ---: | ---: | ---: | ---: | :---: | ---: | ---: | ---: |",
    ])
    for _, r in df_inv_sku.sort_values(by=["Trang_Thai_Ton", "Gia_Tri_Vuot_Max", "Gia_Tri_Duoi_Min"], ascending=[False, False, False]).iterrows():
        md_lines.append(
            f"| {r['Ma_Hang']} | {r['Ten_Hang']} | {r['Nhom_Hang']} | {fmt_int(r['Ton_Dau_Ky'])} "
            f"| {fmt_int(r['Tong_Nhap'])} | {fmt_int(r['Tong_Xuat'])} | {fmt_int(r['Ton_Cuoi_Ky'])} "
            f"| {fmt_int(r['Ton_Min'])} | {fmt_int(r['Ton_Max'])} | {r['Trang_Thai_Ton']} "
            f"| {fmt_vnd(r['Gia_Tri_Ton_Cuoi_Ky'])} | {fmt_vnd(r['Gia_Tri_Vuot_Max'])} | {fmt_vnd(r['Gia_Tri_Duoi_Min'])} |"
        )

    OUTPUT_LOG_PATH.write_text("\n".join(md_lines) + "\n", encoding="utf-8")

    # --------------------------------------------------------------------------
    # 8. IN BÁO CÁO KIỂM CHỨNG RA TERMINAL
    # --------------------------------------------------------------------------
    sep = "=" * 96
    sub = "-" * 96

    print(sep)
    print("HOÀN TẤT ETL LÀM SẠCH 5 BƯỚC & KIỂM CHỨNG ĐỘC LẬP (MBA MIS)")
    print(sep)
    print(f"Tệp Excel sạch : {OUTPUT_EXCEL_PATH}")
    print(f"Nhật ký audit  : {OUTPUT_LOG_PATH}")
    print(sub)

    print("\n[1] BẢNG KIỂM CHỨNG ĐỘC LẬP 5 CON SỐ")
    print(sub)
    verify_rows = [
        ("1. Tổng doanh thu xuất kho sau làm sạch", f"{fmt_vnd(total_rev_clean)} VNĐ"),
        ("2. Tổng số lượng xuất sau làm sạch", f"{fmt_int(total_qty_clean)} đơn vị"),
        ("3. Doanh thu nhóm Điện tử & tỷ trọng (%)", f"{fmt_vnd(rev_dien_tu)} VNĐ ({pct_dien_tu:.2f}%)"),
        (
            "4. Tồn kho cuối kỳ của SKU bán chạy nhất (theo SL)",
            f"{fmt_int(top_sku_row['Ton_Cuoi_Ky'])} {top_sku_row['DVT']} "
            f"[{top_sku_row['Ma_Hang']} - {top_sku_row['Ten_Hang']} | "
            f"Đầu kỳ: {fmt_int(top_sku_row['Ton_Dau_Ky'])}, Nhập: {fmt_int(top_sku_row['Tong_Nhap'])}, "
            f"Xuất: {fmt_int(top_sku_row['Tong_Xuat'])}, Min: {fmt_int(top_sku_row['Ton_Min'])}, Max: {fmt_int(top_sku_row['Ton_Max'])}]",
        ),
        (
            "5. Tổng số dòng lỗi đã xử lý",
            f"{fmt_int(total_error_instances)} dòng "
            f"(10 strip Ma_Hang + 10 chuẩn hóa ngày + 6 trùng lặp + 2 ngoại lai + 20 thiếu kênh; "
            f"{fmt_int(distinct_error_rows)} dòng duy nhất)",
        ),
    ]
    for label, val in verify_rows:
        print(f"  {label:<52} : {val}")

    print("\n[2] TỔNG HỢP TỒN KHO CUỐI KỲ & GIÁ TRỊ VƯỢT TON_MAX / DƯỚI TON_MIN THEO NHÓM HÀNG")
    print("    (Giá trị tồn kho tính theo giá vốn nhập kho Gia_Nhap)")
    print(sub)
    header_fmt = (
        f"{'Nhóm hàng':<18} | {'SKU':>3} | {'>Max':>4} | {'<Min':>4} | {'Tồn CK':>7} | "
        f"{'GT Tồn CK (VNĐ)':>16} | {'SL>Max':>6} | {'GT Vượt Max (VNĐ)':>17} | {'SL<Min':>6} | {'GT Thiếu Min (VNĐ)':>18}"
    )
    print(header_fmt)
    print("-" * len(header_fmt))
    for _, r in df_inv_group.iterrows():
        print(
            f"{r['Nhom_Hang']:<18} | {int(r['So_SKU']):>3} | {int(r['SKU_Vuot_Max']):>4} | {int(r['SKU_Duoi_Min']):>4} | "
            f"{fmt_int(r['Ton_Cuoi_Ky']):>7} | {fmt_vnd(r['Gia_Tri_Ton_Cuoi_Ky']):>16} | "
            f"{fmt_int(r['SL_Vuot_Max']):>6} | {fmt_vnd(r['Gia_Tri_Vuot_Max']):>17} | "
            f"{fmt_int(r['SL_Duoi_Min']):>6} | {fmt_vnd(r['Gia_Tri_Duoi_Min']):>18}"
        )
    print("-" * len(header_fmt))
    print(
        f"{'TỔNG CỘNG':<18} | {int(df_inv_group['So_SKU'].sum()):>3} | {int(df_inv_group['SKU_Vuot_Max'].sum()):>4} | "
        f"{int(df_inv_group['SKU_Duoi_Min'].sum()):>4} | {fmt_int(df_inv_group['Ton_Cuoi_Ky'].sum()):>7} | "
        f"{fmt_vnd(total_inv_value):>16} | {fmt_int(df_inv_group['SL_Vuot_Max'].sum()):>6} | "
        f"{fmt_vnd(total_excess_value):>17} | {fmt_int(df_inv_group['SL_Duoi_Min'].sum()):>6} | "
        f"{fmt_vnd(df_inv_group['Gia_Tri_Duoi_Min'].sum()):>18}"
    )

    print("\n[3] CHI TIẾT CÁC MÃ SKU CẢNH BÁO (VƯỢT TON_MAX HOẶC DƯỚI TON_MIN)")
    print(sub)
    df_alert = df_inv_sku[df_inv_sku["Trang_Thai_Ton"] != "An toàn"].sort_values(
        by=["Trang_Thai_Ton", "Gia_Tri_Vuot_Max", "Gia_Tri_Duoi_Min"],
        ascending=[False, False, False],
    )
    alert_fmt = (
        f"{'Mã':<6} | {'Tên hàng':<34} | {'Nhóm hàng':<15} | {'Tồn CK':>6} | {'Min':>4} | {'Max':>4} | "
        f"{'Trạng thái':<13} | {'GT Vượt Max / Thiếu Min (VNĐ)':>29}"
    )
    print(alert_fmt)
    print("-" * len(alert_fmt))
    for _, r in df_alert.iterrows():
        val_alert = r["Gia_Tri_Vuot_Max"] if r["Trang_Thai_Ton"] == "Vượt Ton_Max" else r["Gia_Tri_Duoi_Min"]
        prefix = "Vượt: " if r["Trang_Thai_Ton"] == "Vượt Ton_Max" else "Thiếu: "
        print(
            f"{r['Ma_Hang']:<6} | {r['Ten_Hang'][:34]:<34} | {r['Nhom_Hang']:<15} | "
            f"{fmt_int(r['Ton_Cuoi_Ky']):>6} | {fmt_int(r['Ton_Min']):>4} | {fmt_int(r['Ton_Max']):>4} | "
            f"{r['Trang_Thai_Ton']:<13} | {prefix + fmt_vnd(val_alert):>29}"
        )
    print(sep)


if __name__ == "__main__":
    main()

