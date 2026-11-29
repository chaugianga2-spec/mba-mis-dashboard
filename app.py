# -*- coding: utf-8 -*-
"""
================================================================================
MBA MIS - BƯỚC 2: DASHBOARD ĐIỀU HÀNH, CHẨN ĐOÁN & MÔ PHỎNG ĐỘ NHẠY (WHAT-IF)
================================================================================
Ứng dụng    : Quản trị Tồn kho & Tối ưu Chi phí Lưu kho (Streamlit + Plotly)
Nguồn dữ liệu: data/cleaned/MBA_MIS_DuLieu_Kho_StarSchema_Cleaned.xlsx (6 sheets)
Cấu trúc    :
  - Tab 1: Trang Điều Hành (Executive Summary) — 5 KPI + 3 Biểu đồ câu hỏi nghiệp vụ
  - Tab 2: Trang Chẩn Đoán & Khoan Sâu (Diagnostic) — Sidebar Slicer + Bảng 20 SKU tô màu cảnh báo
  - Tab 3: Giả Lập Độ Nhạy & Thanh Trượt Quyết Định (What-If) + README & Giới hạn mô hình
================================================================================
"""

from __future__ import annotations

from pathlib import Path
from typing import Dict

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st

# ------------------------------------------------------------------------------
# 1. CẤU HÌNH TRANG & GIAO DIỆN CHUYÊN NGHIỆP
# ------------------------------------------------------------------------------
st.set_page_config(
    page_title="MBA MIS — Quản Trị Tồn Kho & Tối Ưu Chi Phí Lưu Kho",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="expanded",
)

# CSS tùy biến giúp thẻ KPI, tiêu đề kết luận quản trị và bảng dữ liệu sắc nét
st.markdown(
    """
    <style>
        .main-banner {
            background: linear-gradient(135deg, #1B365D 0%, #274C77 100%);
            color: #FFFFFF;
            padding: 1.25rem 1.5rem;
            border-radius: 12px;
            border-left: 6px solid #F59E0B;
            margin-bottom: 1.25rem;
            box-shadow: 0 4px 12px rgba(27, 54, 93, 0.15);
        }
        .main-banner .kicker {
            font-size: 0.8rem;
            text-transform: uppercase;
            letter-spacing: 0.08em;
            color: #FCD34D;
            font-weight: 700;
            margin-bottom: 0.35rem;
        }
        .main-banner h2 {
            color: #FFFFFF !important;
            margin: 0 !important;
            font-size: 1.38rem !important;
            line-height: 1.4 !important;
            font-weight: 700 !important;
        }
        .kpi-card {
            background-color: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-top: 4px solid #1B365D;
            border-radius: 10px;
            padding: 0.9rem 1rem;
            box-shadow: 0 2px 6px rgba(15, 23, 42, 0.05);
            height: 100%;
        }
        .kpi-card.warn { border-top-color: #D97706; }
        .kpi-card.danger { border-top-color: #DC2626; }
        .kpi-card.teal { border-top-color: #0F766E; }
        .kpi-label {
            font-size: 0.82rem;
            color: #475569;
            font-weight: 600;
            margin-bottom: 0.35rem;
        }
        .kpi-value {
            font-size: 1.55rem;
            font-weight: 800;
            color: #0F172A;
            line-height: 1.2;
        }
        .kpi-sub {
            font-size: 0.78rem;
            color: #64748B;
            margin-top: 0.3rem;
        }
        .insight-box {
            background-color: #F8FAFC;
            border-left: 4px solid #0F766E;
            padding: 0.8rem 1rem;
            border-radius: 6px;
            font-size: 0.9rem;
            color: #1E293B;
            margin-top: 0.5rem;
            margin-bottom: 1rem;
        }
        .section-title {
            font-size: 1.1rem;
            font-weight: 700;
            color: #1B365D;
            margin-top: 0.5rem;
            margin-bottom: 0.5rem;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

# Bảng màu chuẩn quản trị
NAVY = "#1B365D"
BLUE = "#2563EB"
TEAL = "#0F766E"
AMBER = "#D97706"
RED = "#DC2626"
SLATE = "#64748B"

# Đường dẫn tệp dữ liệu sạch
BASE_DIR = Path(__file__).resolve().parent
DATA_PATH = BASE_DIR / "data" / "cleaned" / "MBA_MIS_DuLieu_Kho_StarSchema_Cleaned.xlsx"


# ------------------------------------------------------------------------------
# 2. ĐỌC DỮ LIỆU TỪ EXCEL SẠCH (CACHED)
# ------------------------------------------------------------------------------
@st.cache_data(show_spinner="Đang tải dữ liệu Star Schema đã làm sạch...")
def load_cleaned_data(file_path: Path) -> Dict[str, pd.DataFrame]:
    if not file_path.exists():
        raise FileNotFoundError(
            f"Không tìm thấy tệp dữ liệu sạch tại: {file_path}. "
            "Vui lòng chạy scripts/etl_clean_and_verify.py trước."
        )
    sheets = {
        "dim": pd.read_excel(file_path, sheet_name="Dim_HangHoa"),
        "xuat": pd.read_excel(file_path, sheet_name="Fact_XuatKho"),
        "nhap": pd.read_excel(file_path, sheet_name="Fact_NhapKho"),
        "survey": pd.read_excel(file_path, sheet_name="Survey_HaiLong_ChatLuong"),
        "sku": pd.read_excel(file_path, sheet_name="TonKho_Theo_SKU"),
        "nhom": pd.read_excel(file_path, sheet_name="TonKho_Theo_NhomHang"),
    }
    sheets["xuat"]["Ngay_Xuat"] = pd.to_datetime(sheets["xuat"]["Ngay_Xuat"])
    sheets["nhap"]["Ngay_Nhap"] = pd.to_datetime(sheets["nhap"]["Ngay_Nhap"])
    sheets["survey"]["Ngay_Khao_Sat"] = pd.to_datetime(sheets["survey"]["Ngay_Khao_Sat"])
    return sheets


def fmt_ty(vnd: float) -> str:
    return f"{vnd / 1e9:,.2f} tỷ"


def fmt_trieu(vnd: float) -> str:
    return f"{vnd / 1e6:,.1f} triệu"


def fmt_vnd(vnd: float) -> str:
    return f"{vnd:,.0f} VNĐ"


def build_sku_recommendation(row: pd.Series) -> str:
    """Sinh khuyến nghị hành động cụ thể cho từng mã SKU dựa trên trạng thái và quy mô tồn."""
    status = row["Trang_Thai_Ton"]
    nhom = row["Nhom_Hang"]
    if status == "Vượt Ton_Max":
        if nhom in ("Điện tử", "Nội thất"):
            return (
                f"Ưu tiên giảm nhập / xả tồn {int(row['SL_Vuot_Max'])} {row['DVT']} "
                f"(giải phóng tối đa {fmt_trieu(row['Gia_Tri_Vuot_Max'])}); siết trần Ton_Max."
            )
        return (
            f"Tạm dừng nhập mới cho tới khi tồn về dưới {int(row['Ton_Max'])} {row['DVT']} "
            f"(dư {int(row['SL_Vuot_Max'])} {row['DVT']})."
        )
    if status == "Dưới Ton_Min":
        return (
            f"KHẨN CẤP: Nhập bổ sung tối thiểu {int(row['SL_Duoi_Min'])} {row['DVT']} "
            f"({fmt_trieu(row['Gia_Tri_Duoi_Min'])}); nâng điểm tái đặt hàng trước ngày 20 hằng tháng."
        )
    return "Duy trì hạn mức hiện tại; theo dõi chu kỳ xuất cao điểm Thứ 2 & cuối tháng."


# Tải dữ liệu
data = load_cleaned_data(DATA_PATH)
df_dim = data["dim"]
df_xuat = data["xuat"]
df_nhap = data["nhap"]
df_survey = data["survey"]
df_sku = data["sku"].copy()
df_nhom = data["nhom"].copy()

df_sku["Khuyen_Nghi_Hanh_Dong"] = df_sku.apply(build_sku_recommendation, axis=1)

# ------------------------------------------------------------------------------
# 3. THANH BÊN (SIDEBAR SLICER — BỘ LỌC CHO TRANG CHẨN ĐOÁN & KHOAN SÂU)
# ------------------------------------------------------------------------------
with st.sidebar:
    st.markdown("### 🎛️ Bộ Lọc Chẩn Đoán (Slicer)")
    st.caption(
        "Bộ lọc bên dưới áp dụng trực tiếp cho **Tab 2 (Chẩn Đoán & Khoan Sâu)**. "
        "Tab 1 giữ nguyên số liệu điều hành toàn doanh nghiệp; Tab 3 dùng thanh trượt kịch bản."
    )

    all_groups = sorted(df_sku["Nhom_Hang"].unique().tolist())
    sel_groups = st.multiselect(
        "Nhóm hàng (`Nhom_Hang`)",
        options=all_groups,
        default=all_groups,
    )

    all_channels = sorted(df_xuat["Kenh_Phan_Phoi_Hoac_Bo_Phan"].unique().tolist())
    sel_channels = st.multiselect(
        "Kênh phân phối / Bộ phận",
        options=all_channels,
        default=all_channels,
    )

    status_order = ["Dưới Ton_Min", "Vượt Ton_Max", "An toàn"]
    sel_statuses = st.multiselect(
        "Trạng thái tồn kho (`Trang_Thai_Ton`)",
        options=status_order,
        default=status_order,
    )

    min_date = df_xuat["Ngay_Xuat"].min().date()
    max_date = df_xuat["Ngay_Xuat"].max().date()
    sel_date_range = st.date_input(
        "Khoảng thời gian xuất kho",
        value=(min_date, max_date),
        min_value=min_date,
        max_value=max_date,
    )

    st.divider()
    st.markdown("**Nguồn dữ liệu chuẩn hóa:**")
    st.code("MBA_MIS_DuLieu_Kho_StarSchema_Cleaned.xlsx", language=None)
    st.caption("Kỳ dữ liệu: 01/01/2025 – 30/06/2025 (992 giao dịch xuất sạch, 180 phiếu nhập, 30 khảo sát).")

# Chuẩn hóa giá trị khoảng ngày từ date_input
if isinstance(sel_date_range, (tuple, list)) and len(sel_date_range) == 2:
    start_date, end_date = sel_date_range[0], sel_date_range[1]
else:
    start_date, end_date = min_date, max_date

# ------------------------------------------------------------------------------
# 4. KHỞI TẠO 3 TAB CHÍNH
# ------------------------------------------------------------------------------
st.title("📦 Hệ Thống Hỗ Trợ Quyết Định Quản Trị Tồn Kho (MBA MIS)")

tab1, tab2, tab3 = st.tabs(
    [
        "📊 Tab 1: Trang Điều Hành (Executive Summary)",
        "🔍 Tab 2: Chẩn Đoán & Khoan Sâu (Diagnostic)",
        "🎚️ Tab 3: Giả Lập Độ Nhạy & Quyết Định (What-If)",
    ]
)

# ==============================================================================
# TAB 1: TRANG ĐIỀU HÀNH (EXECUTIVE SUMMARY)
# ==============================================================================
with tab1:
    # Tiêu đề quản trị dạng câu kết luận (Management Conclusion Headline)
    st.markdown(
        """
        <div class="main-banner">
            <div class="kicker">Kết luận quản trị trọng tâm • Kỳ 6 tháng đầu năm 2025</div>
            <h2>Giải phóng 643+ triệu vốn tồn vượt mức ở nhóm Điện tử &amp; Nội thất giúp giảm 25% chi phí lưu kho mà không đứt gãy cung ứng</h2>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Tính đúng 5 KPI điều hành
    kpi_total_rev = float(df_xuat["Thanh_Tien"].sum())
    kpi_total_inv = float(df_sku["Gia_Tri_Ton_Cuoi_Ky"].sum())
    kpi_excess_val = float(df_sku["Gia_Tri_Vuot_Max"].sum())
    kpi_under_min_cnt = int((df_sku["Trang_Thai_Ton"] == "Dưới Ton_Min").sum())
    kpi_avg_csat = float(df_survey["Diem_Hai_Long_1_5"].mean())
    kpi_shortage_cost = float(df_sku["Gia_Tri_Duoi_Min"].sum())
    kpi_excess_pct = kpi_excess_val / kpi_total_inv * 100

    c1, c2, c3, c4, c5 = st.columns(5)
    with c1:
        st.markdown(
            f"""
            <div class="kpi-card">
                <div class="kpi-label">1. Tổng doanh thu xuất</div>
                <div class="kpi-value">{fmt_ty(kpi_total_rev)}</div>
                <div class="kpi-sub">{fmt_trieu(kpi_total_rev)} • 992 phiếu sạch</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with c2:
        st.markdown(
            f"""
            <div class="kpi-card teal">
                <div class="kpi-label">2. Giá trị tồn cuối kỳ</div>
                <div class="kpi-value">{fmt_ty(kpi_total_inv)}</div>
                <div class="kpi-sub">{fmt_trieu(kpi_total_inv)} • {int(df_sku['Ton_Cuoi_Ky'].sum()):,} đơn vị</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with c3:
        st.markdown(
            f"""
            <div class="kpi-card warn">
                <div class="kpi-label">3. Vốn tồn vượt Ton_Max</div>
                <div class="kpi-value">{fmt_ty(kpi_excess_val)}</div>
                <div class="kpi-sub">Chiếm {kpi_excess_pct:.1f}% tổng vốn tồn (6 SKU)</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with c4:
        st.markdown(
            f"""
            <div class="kpi-card danger">
                <div class="kpi-label">4. SKU cảnh báo dưới Ton_Min</div>
                <div class="kpi-value">{kpi_under_min_cnt} SKU</div>
                <div class="kpi-sub">Cần {fmt_trieu(kpi_shortage_cost)} để bù đạt Min</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with c5:
        st.markdown(
            f"""
            <div class="kpi-card">
                <div class="kpi-label">5. Điểm hài lòng TB (Khảo sát)</div>
                <div class="kpi-value">{kpi_avg_csat:.2f} / 5.0</div>
                <div class="kpi-sub">30 khảo sát • 40% phản ánh thiếu hàng</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.markdown("<br>", unsafe_allow_html=True)

    # --- BIỂU ĐỒ 1 & BIỂU ĐỒ 2 (Hàng trên) ---
    col_left, col_right = st.columns([1.15, 1.0])

    with col_left:
        # Biểu đồ 1: Phân bổ vốn tồn & vốn vượt Max theo nhóm hàng
        df_nhom_plot = df_nhom.copy()
        df_nhom_plot["Von_Trong_Han_Muc_Tr"] = (
            df_nhom_plot["Gia_Tri_Ton_Cuoi_Ky"] - df_nhom_plot["Gia_Tri_Vuot_Max"]
        ) / 1e6
        df_nhom_plot["Von_Vuot_Max_Tr"] = df_nhom_plot["Gia_Tri_Vuot_Max"] / 1e6
        df_nhom_plot["Tong_Von_Tr"] = df_nhom_plot["Gia_Tri_Ton_Cuoi_Ky"] / 1e6

        fig1 = go.Figure()
        fig1.add_trace(
            go.Bar(
                name="Vốn tồn trong hạn mức (≤ Ton_Max)",
                x=df_nhom_plot["Nhom_Hang"],
                y=df_nhom_plot["Von_Trong_Han_Muc_Tr"],
                marker_color=NAVY,
                text=df_nhom_plot["Von_Trong_Han_Muc_Tr"].apply(lambda v: f"{v:,.0f}tr" if v >= 30 else ""),
                textposition="inside",
                hovertemplate="<b>%{x}</b><br>Vốn trong hạn mức: %{y:,.1f} triệu VNĐ<extra></extra>",
            )
        )
        fig1.add_trace(
            go.Bar(
                name="Vốn tồn vượt Ton_Max (cần giải phóng)",
                x=df_nhom_plot["Nhom_Hang"],
                y=df_nhom_plot["Von_Vuot_Max_Tr"],
                marker_color=AMBER,
                text=df_nhom_plot["Von_Vuot_Max_Tr"].apply(lambda v: f"{v:,.1f}tr" if v >= 10 else ""),
                textposition="outside",
                hovertemplate="<b>%{x}</b><br>Vốn vượt Ton_Max: %{y:,.1f} triệu VNĐ<extra></extra>",
            )
        )
        fig1.add_hline(
            y=kpi_total_inv * 0.25 / 1e6,
            line_dash="dot",
            line_color=RED,
            annotation_text="Ngưỡng giải phóng 25% vốn tồn (~643 triệu)",
            annotation_position="top right",
            annotation_font_color=RED,
        )
        fig1.update_layout(
            barmode="stack",
            title=dict(
                text="<b>1. Vốn tồn kho & vốn vượt Ton_Max tập trung ở nhóm hàng nào?</b>",
                font=dict(size=15, color=NAVY),
            ),
            yaxis_title="Giá trị tồn kho (Triệu VNĐ theo giá nhập)",
            xaxis_title="Nhóm hàng",
            legend=dict(orientation="h", yanchor="bottom", y=-0.25, xanchor="center", x=0.5),
            margin=dict(t=55, b=70, l=50, r=20),
            height=420,
            plot_bgcolor="white",
        )
        fig1.update_yaxes(gridcolor="#E2E8F0")
        st.plotly_chart(fig1, width="stretch")
        st.markdown(
            """
            <div class="insight-box">
                <b>Phát hiện trọng yếu:</b> Riêng <b>Điện tử (1,391.6 tr)</b> và <b>Nội thất (170.0 tr)</b> chiếm
                <b>99.97%</b> tổng vốn tồn vượt <code>Ton_Max</code> (1,561.6 / 1,562.1 triệu). Chỉ cần cắt giảm
                <b>41.2%–45%</b> phần dư thừa ở 2 nhóm này là vượt mục tiêu giảm 25% chi phí lưu kho.
            </div>
            """,
            unsafe_allow_html=True,
        )

    with col_right:
        # Biểu đồ 2: Tương quan giữa trạng thái tồn kho và điểm hài lòng / số ngày chờ giao
        df_surv_merged = df_survey.merge(
            df_sku[["Ma_Hang", "Trang_Thai_Ton"]],
            left_on="Ma_Hang_Lien_Quan",
            right_on="Ma_Hang",
            how="left",
        )
        status_cat = ["Dưới Ton_Min", "An toàn", "Vượt Ton_Max"]
        df_surv_agg = (
            df_surv_merged.groupby("Trang_Thai_Ton", as_index=False)
            .agg(
                So_Khao_Sat=("Ma_Khao_Sat", "count"),
                Diem_HL_TB=("Diem_Hai_Long_1_5", "mean"),
                Cho_Giao_TB=("Thoi_Gian_Cho_Giao_Ngay", "mean"),
                Ty_Le_Thieu=("Gap_Tinh_Trang_Thieu_Hang", lambda s: (s == "Có").mean() * 100),
            )
        )
        df_surv_agg["Trang_Thai_Ton"] = pd.Categorical(
            df_surv_agg["Trang_Thai_Ton"], categories=status_cat, ordered=True
        )
        df_surv_agg = df_surv_agg.sort_values("Trang_Thai_Ton")

        bar_colors = [RED, TEAL, AMBER]
        fig2 = make_subplots(specs=[[{"secondary_y": True}]])
        fig2.add_trace(
            go.Bar(
                name="Điểm hài lòng TB (thang 1–5)",
                x=df_surv_agg["Trang_Thai_Ton"],
                y=df_surv_agg["Diem_HL_TB"],
                marker_color=bar_colors,
                text=df_surv_agg["Diem_HL_TB"].apply(lambda v: f"{v:.2f} ★"),
                textposition="outside",
                width=0.45,
                customdata=df_surv_agg[["So_Khao_Sat", "Ty_Le_Thieu"]],
                hovertemplate=(
                    "<b>%{x}</b><br>Điểm hài lòng TB: %{y:.2f}/5<br>"
                    "Số khảo sát: %{customdata[0]}<br>Tỷ lệ gặp thiếu hàng: %{customdata[1]:.0f}%<extra></extra>"
                ),
            ),
            secondary_y=False,
        )
        fig2.add_trace(
            go.Scatter(
                name="Số ngày chờ giao TB (ngày)",
                x=df_surv_agg["Trang_Thai_Ton"],
                y=df_surv_agg["Cho_Giao_TB"],
                mode="lines+markers+text",
                line=dict(color=NAVY, width=3),
                marker=dict(size=10, color=NAVY),
                text=df_surv_agg["Cho_Giao_TB"].apply(lambda v: f"{v:.2f} ngày"),
                textposition="top center",
                hovertemplate="<b>%{x}</b><br>Thời gian chờ giao TB: %{y:.2f} ngày<extra></extra>",
            ),
            secondary_y=True,
        )
        fig2.update_layout(
            title=dict(
                text="<b>2. Trạng thái tồn kho tác động ra sao đến hài lòng & chờ giao?</b>",
                font=dict(size=15, color=NAVY),
            ),
            legend=dict(orientation="h", yanchor="bottom", y=-0.25, xanchor="center", x=0.5),
            margin=dict(t=55, b=70, l=45, r=45),
            height=420,
            plot_bgcolor="white",
        )
        fig2.update_yaxes(title_text="Điểm hài lòng TB (1–5)", range=[0, 5.8], gridcolor="#E2E8F0", secondary_y=False)
        fig2.update_yaxes(title_text="Số ngày chờ giao TB (ngày)", range=[0, 6.0], secondary_y=True)
        st.plotly_chart(fig2, width="stretch")
        st.markdown(
            """
            <div class="insight-box">
                <b>Phát hiện trọng yếu:</b> Hàng <b>Dưới Ton_Min</b> khiến <b>100%</b> khách bị thiếu hàng, chờ giao
                <b>4.75 ngày</b> và hài lòng tụt còn <b>1.75/5</b>. Ngược lại, tồn <b>Vượt Ton_Max</b> chỉ cải thiện
                <code>+0.25</code> điểm so với <b>An toàn (4.50/5)</b> nhưng giam tới 1.56 tỷ vốn!
            </div>
            """,
            unsafe_allow_html=True,
        )

    # --- BIỂU ĐỒ 3: Xu hướng xuất kho theo Thứ trong tuần & Cuối tháng ---
    df_time = df_xuat.copy()
    dow_labels = {
        0: "Thứ 2",
        1: "Thứ 3",
        2: "Thứ 4",
        3: "Thứ 5",
        4: "Thứ 6",
        5: "Thứ 7",
        6: "Chủ nhật",
    }
    df_time["DOW_Num"] = df_time["Ngay_Xuat"].dt.day_of_week
    df_time["Thu_Trong_Tuan"] = df_time["DOW_Num"].map(dow_labels)
    df_dow = (
        df_time.groupby(["DOW_Num", "Thu_Trong_Tuan"], as_index=False)
        .agg(Tong_SL=("So_Luong", "sum"), So_Phieu=("So_Phieu", "count"), Doanh_Thu=("Thanh_Tien", "sum"))
        .sort_values("DOW_Num")
    )

    df_time["Giai_Doan_Thang"] = pd.cut(
        df_time["Ngay_Xuat"].dt.day,
        bins=[0, 10, 20, 31],
        labels=["Đầu tháng (Ngày 1–10)", "Giữa tháng (Ngày 11–20)", "Cuối tháng (Ngày 21–31)"],
    )
    df_eom = (
        df_time.groupby("Giai_Doan_Thang", observed=False, as_index=False)
        .agg(Tong_SL=("So_Luong", "sum"), So_Phieu=("So_Phieu", "count"), Doanh_Thu=("Thanh_Tien", "sum"))
    )
    df_eom["Ty_Trong_SL"] = df_eom["Tong_SL"] / df_eom["Tong_SL"].sum() * 100

    fig3 = make_subplots(
        rows=1,
        cols=2,
        column_widths=[0.58, 0.42],
        subplot_titles=(
            "Sản lượng xuất theo Thứ trong tuần",
            "Sản lượng xuất theo Giai đoạn trong tháng",
        ),
    )

    dow_colors = [RED if d == 0 else NAVY for d in df_dow["DOW_Num"]]
    fig3.add_trace(
        go.Bar(
            x=df_dow["Thu_Trong_Tuan"],
            y=df_dow["Tong_SL"],
            marker_color=dow_colors,
            text=df_dow["Tong_SL"].apply(lambda v: f"{int(v):,}"),
            textposition="outside",
            customdata=df_dow[["So_Phieu", "Doanh_Thu"]],
            hovertemplate=(
                "<b>%{x}</b><br>Tổng SL xuất: %{y:,} đv<br>"
                "Số phiếu: %{customdata[0]}<br>Doanh thu: %{customdata[1]:,.0f} VNĐ<extra></extra>"
            ),
            showlegend=False,
        ),
        row=1,
        col=1,
    )

    eom_colors = [SLATE, BLUE, RED]
    fig3.add_trace(
        go.Bar(
            x=df_eom["Giai_Doan_Thang"],
            y=df_eom["Tong_SL"],
            marker_color=eom_colors,
            text=df_eom.apply(lambda r: f"{int(r['Tong_SL']):,} ({r['Ty_Trong_SL']:.1f}%)", axis=1),
            textposition="outside",
            customdata=df_eom[["So_Phieu", "Doanh_Thu"]],
            hovertemplate=(
                "<b>%{x}</b><br>Tổng SL xuất: %{y:,} đv<br>"
                "Số phiếu: %{customdata[0]}<br>Doanh thu: %{customdata[1]:,.0f} VNĐ<extra></extra>"
            ),
            showlegend=False,
        ),
        row=1,
        col=2,
    )

    fig3.update_layout(
        title=dict(
            text="<b>3. Áp lực xuất kho dồn vào thứ mấy trong tuần và giai đoạn nào trong tháng?</b>",
            font=dict(size=15, color=NAVY),
        ),
        height=390,
        margin=dict(t=75, b=45, l=50, r=25),
        plot_bgcolor="white",
    )
    fig3.update_yaxes(title_text="Tổng số lượng xuất (đơn vị)", gridcolor="#E2E8F0", range=[0, 1550], row=1, col=1)
    fig3.update_yaxes(title_text="Tổng số lượng xuất (đơn vị)", gridcolor="#E2E8F0", range=[0, 2200], row=1, col=2)
    st.plotly_chart(fig3, width="stretch")
    st.markdown(
        """
        <div class="insight-box">
            <b>Phát hiện trọng yếu:</b> Nhu cầu xuất kho tập trung đột biến vào <b>Thứ 2 (1,312 đv — 32.6% sản lượng tuần)</b>
            và <b>Cuối tháng ngày 21–31 (1,869 đv — 46.5% sản lượng tháng)</b>. Đây là nguyên nhân trực tiếp làm 6 mã bán chạy
            rơi xuống dưới <code>Ton_Min</code> vào cuối tháng; cần thiết lập lịch tái bổ sung trước ngày 18–20 hằng tháng.
        </div>
        """,
        unsafe_allow_html=True,
    )


# ==============================================================================
# TAB 2: TRANG CHẨN ĐOÁN & KHOAN SÂU (DIAGNOSTIC)
# ==============================================================================
with tab2:
    st.markdown("### 🔍 Chẩn Đoán & Khoan Sâu Theo Bộ Lọc Sidebar")

    # Áp dụng đồng thời cả 4 Slicer từ Sidebar
    df_xuat_filt = df_xuat[
        (df_xuat["Nhom_Hang"].isin(sel_groups))
        & (df_xuat["Kenh_Phan_Phoi_Hoac_Bo_Phan"].isin(sel_channels))
        & (df_xuat["Ngay_Xuat"].dt.date >= start_date)
        & (df_xuat["Ngay_Xuat"].dt.date <= end_date)
    ].copy()

    # Giữ lại các giao dịch thuộc mã SKU có trạng thái tồn được chọn
    valid_skus_by_status = df_sku[
        (df_sku["Nhom_Hang"].isin(sel_groups))
        & (df_sku["Trang_Thai_Ton"].isin(sel_statuses))
    ]["Ma_Hang"].tolist()
    df_xuat_filt = df_xuat_filt[df_xuat_filt["Ma_Hang"].isin(valid_skus_by_status)]

    # Tính tổng xuất & doanh thu trong bộ lọc cho từng SKU
    filt_by_sku = (
        df_xuat_filt.groupby("Ma_Hang", as_index=False)
        .agg(SL_Xuat_Loc=("So_Luong", "sum"), Doanh_Thu_Loc=("Thanh_Tien", "sum"))
    )

    df_sku_filt = df_sku[
        (df_sku["Nhom_Hang"].isin(sel_groups))
        & (df_sku["Trang_Thai_Ton"].isin(sel_statuses))
    ].merge(filt_by_sku, on="Ma_Hang", how="left")
    df_sku_filt[["SL_Xuat_Loc", "Doanh_Thu_Loc"]] = df_sku_filt[["SL_Xuat_Loc", "Doanh_Thu_Loc"]].fillna(0)

    # Sắp xếp ưu tiên các mã cảnh báo lên đầu
    priority_map = {"Dưới Ton_Min": 0, "Vượt Ton_Max": 1, "An toàn": 2}
    df_sku_filt["_prio"] = df_sku_filt["Trang_Thai_Ton"].map(priority_map)
    df_sku_filt = df_sku_filt.sort_values(
        by=["_prio", "Gia_Tri_Vuot_Max", "Gia_Tri_Duoi_Min"],
        ascending=[True, False, False],
    ).drop(columns=["_prio"]).reset_index(drop=True)

    # Thanh KPI động theo bộ lọc
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Số SKU đang hiển thị", f"{len(df_sku_filt)} / 20 SKU")
    m2.metric("Doanh thu xuất (theo bộ lọc)", fmt_trieu(df_xuat_filt["Thanh_Tien"].sum()))
    m3.metric("Sản lượng xuất (theo bộ lọc)", f"{int(df_xuat_filt['So_Luong'].sum()):,} đv")
    m4.metric("Vốn tồn vượt Max (SKU đang lọc)", fmt_trieu(df_sku_filt["Gia_Tri_Vuot_Max"].sum()))

    st.markdown(
        '<div class="section-title">Bảng chi tiết mã SKU có tô màu cảnh báo & khuyến nghị hành động</div>',
        unsafe_allow_html=True,
    )
    st.caption(
        "🟥 **Màu đỏ**: `Dưới Ton_Min` (nguy cơ đứt gãy cung ứng — ưu tiên bổ sung ngay) • "
        "🟨 **Màu vàng**: `Vượt Ton_Max` (tồn dư giam vốn — ưu tiên cắt giảm nhập / giải phóng vốn) • "
        "🟩 **Màu xanh**: `An toàn`."
    )

    display_cols = [
        "Ma_Hang",
        "Ten_Hang",
        "Nhom_Hang",
        "Trang_Thai_Ton",
        "Ton_Dau_Ky",
        "Tong_Nhap",
        "Tong_Xuat",
        "SL_Xuat_Loc",
        "Ton_Cuoi_Ky",
        "Ton_Min",
        "Ton_Max",
        "Gia_Tri_Ton_Cuoi_Ky",
        "Gia_Tri_Vuot_Max",
        "Gia_Tri_Duoi_Min",
        "Khuyen_Nghi_Hanh_Dong",
    ]
    df_table = df_sku_filt[display_cols].rename(
        columns={
            "Ma_Hang": "Mã SKU",
            "Ten_Hang": "Tên hàng hóa",
            "Nhom_Hang": "Nhóm hàng",
            "Trang_Thai_Ton": "Trạng thái",
            "Ton_Dau_Ky": "Tồn ĐK",
            "Tong_Nhap": "Nhập 6T",
            "Tong_Xuat": "Xuất 6T",
            "SL_Xuat_Loc": "Xuất (Lọc)",
            "Ton_Cuoi_Ky": "Tồn CK",
            "Ton_Min": "Min",
            "Ton_Max": "Max",
            "Gia_Tri_Ton_Cuoi_Ky": "GT Tồn CK (VNĐ)",
            "Gia_Tri_Vuot_Max": "GT Vượt Max (VNĐ)",
            "Gia_Tri_Duoi_Min": "GT Thiếu Min (VNĐ)",
            "Khuyen_Nghi_Hanh_Dong": "Khuyến nghị hành động cụ thể",
        }
    )

    def highlight_inventory_status(row: pd.Series) -> list[str]:
        status = row["Trạng thái"]
        if status == "Dưới Ton_Min":
            return ["background-color: #FEE2E2; color: #991B1B; font-weight: 600;"] * len(row)
        if status == "Vượt Ton_Max":
            return ["background-color: #FEF3C7; color: #92400E; font-weight: 600;"] * len(row)
        return ["background-color: #ECFDF5; color: #065F46;"] * len(row)

    if df_table.empty:
        st.warning("Không có mã SKU nào khớp với bộ lọc hiện tại. Vui lòng chọn thêm Nhóm hàng hoặc Trạng thái tồn kho trên Sidebar.")
    else:
        styled_table = (
            df_table.style.apply(highlight_inventory_status, axis=1)
            .format(
                {
                    "Tồn ĐK": "{:,.0f}",
                    "Nhập 6T": "{:,.0f}",
                    "Xuất 6T": "{:,.0f}",
                    "Xuất (Lọc)": "{:,.0f}",
                    "Tồn CK": "{:,.0f}",
                    "Min": "{:,.0f}",
                    "Max": "{:,.0f}",
                    "GT Tồn CK (VNĐ)": "{:,.0f}",
                    "GT Vượt Max (VNĐ)": "{:,.0f}",
                    "GT Thiếu Min (VNĐ)": "{:,.0f}",
                }
            )
        )
        st.dataframe(styled_table, width="stretch", height=520)

    # Hai biểu đồ khoan sâu bổ trợ cho Trang Chẩn Đoán
    st.markdown("<br>", unsafe_allow_html=True)
    d_col1, d_col2 = st.columns(2)

    with d_col1:
        if not df_xuat_filt.empty:
            df_chan = (
                df_xuat_filt.groupby("Kenh_Phan_Phoi_Hoac_Bo_Phan", as_index=False)
                .agg(Doanh_Thu=("Thanh_Tien", "sum"), So_Luong=("So_Luong", "sum"), So_Phieu=("So_Phieu", "count"))
                .sort_values("Doanh_Thu", ascending=True)
            )
            df_chan["Doanh_Thu_Tr"] = df_chan["Doanh_Thu"] / 1e6
            fig_chan = px.bar(
                df_chan,
                x="Doanh_Thu_Tr",
                y="Kenh_Phan_Phoi_Hoac_Bo_Phan",
                orientation="h",
                text=df_chan["Doanh_Thu_Tr"].apply(lambda v: f"{v:,.1f} tr"),
                color="Doanh_Thu_Tr",
                color_continuous_scale="Blues",
                title="<b>Doanh thu xuất kho theo Kênh / Bộ phận (theo bộ lọc)</b>",
                labels={
                    "Doanh_Thu_Tr": "Doanh thu (Triệu VNĐ)",
                    "Kenh_Phan_Phoi_Hoac_Bo_Phan": "Kênh / Bộ phận",
                },
            )
            fig_chan.update_traces(textposition="outside")
            fig_chan.update_layout(
                coloraxis_showscale=False,
                height=380,
                margin=dict(t=55, b=40, l=20, r=55),
                plot_bgcolor="white",
            )
            st.plotly_chart(fig_chan, width="stretch")
        else:
            st.info("Không có giao dịch xuất kho khớp với tổ hợp bộ lọc hiện tại.")

    with d_col2:
        if not df_sku_filt.empty:
            df_ratio = df_sku_filt.copy()
            df_ratio["Ty_Le_Ton_Max_Pct"] = df_ratio["Ton_Cuoi_Ky"] / df_ratio["Ton_Max"] * 100
            df_ratio["GT_Ton_Tr"] = df_ratio["Gia_Tri_Ton_Cuoi_Ky"] / 1e6
            fig_map = px.bar(
                df_ratio.sort_values("Ty_Le_Ton_Max_Pct", ascending=True),
                x="Ty_Le_Ton_Max_Pct",
                y="Ma_Hang",
                orientation="h",
                color="Trang_Thai_Ton",
                color_discrete_map={
                    "Dưới Ton_Min": RED,
                    "Vượt Ton_Max": AMBER,
                    "An toàn": TEAL,
                },
                hover_data=["Ten_Hang", "Ton_Cuoi_Ky", "Ton_Min", "Ton_Max", "GT_Ton_Tr"],
                text=df_ratio.sort_values("Ty_Le_Ton_Max_Pct", ascending=True)["Ty_Le_Ton_Max_Pct"].apply(
                    lambda v: f"{v:.0f}%"
                ),
                title="<b>Mức đầy tồn kho so với trần Ton_Max (%) theo từng SKU</b>",
                labels={
                    "Ty_Le_Ton_Max_Pct": "% Tồn cuối kỳ / Ton_Max",
                    "Ma_Hang": "Mã SKU",
                    "Trang_Thai_Ton": "Trạng thái",
                },
            )
            fig_map.add_vline(x=100, line_dash="dash", line_color=AMBER, annotation_text="Trần 100% Ton_Max")
            fig_map.update_traces(textposition="outside")
            fig_map.update_layout(
                height=380,
                margin=dict(t=55, b=40, l=20, r=45),
                plot_bgcolor="white",
                legend=dict(orientation="h", yanchor="bottom", y=-0.25, xanchor="center", x=0.5),
            )
            st.plotly_chart(fig_map, width="stretch")
        else:
            st.info("Vui lòng chọn ít nhất 1 nhóm hàng và 1 trạng thái tồn kho trên Sidebar.")


# ==============================================================================
# TAB 3: GIẢ LẬP ĐỘ NHẠY & THANH TRƯỢT QUYẾT ĐỊNH (WHAT-IF & SENSITIVITY)
# ==============================================================================
with tab3:
    st.markdown("### 🎚️ Giả Lập Độ Nhạy & Thanh Trượt Quyết Định (6 Tháng Tới)")
    st.caption(
        "Điều chỉnh hai thanh trượt bên dưới để kiểm nghiệm tác động đồng thời của **chính sách cắt giảm tồn vượt mức** "
        "và **cú sốc nhu cầu thị trường** lên mục tiêu giảm **25% chi phí lưu kho** và rủi ro **đứt gãy cung ứng**."
    )

    s_col1, s_col2 = st.columns(2)
    with s_col1:
        cut_excess_pct = st.slider(
            "Thanh trượt 1 — Tỷ lệ cắt giảm phần tồn vượt `Ton_Max` ở nhóm Điện tử & Nội thất (%)",
            min_value=0,
            max_value=100,
            value=45,
            step=1,
            help="Mức tối thiểu để đạt mục tiêu giảm 25% vốn & chi phí lưu kho là 41.15% (~642.6 triệu VNĐ).",
        )
    with s_col2:
        demand_change_pct = st.slider(
            "Thanh trượt 2 — Biến động nhu cầu xuất kho 6 tháng tới (%)",
            min_value=-20,
            max_value=20,
            value=0,
            step=1,
            help="Kiểm tra sức chịu đựng của tồn kho khi nhu cầu xuất kho tăng/giảm đột biến trong 6 tháng tới.",
        )

    opt_col1, opt_col2 = st.columns([1.4, 1.0])
    with opt_col1:
        replenish_under_min = st.checkbox(
            "Bật cơ chế bổ sung hàng đạt chuẩn `Ton_Min` cho 6 SKU thiếu hụt (+7.65 triệu VNĐ)",
            value=True,
            help="Khi bật, 6 mã đang dưới Ton_Min sẽ được tái cấp hàng bổ sung về đúng ngưỡng Ton_Min đầu chu kỳ.",
        )
    with opt_col2:
        holding_rate_pct = st.number_input(
            "Hệ số chi phí lưu kho giả định (%/năm trên giá trị tồn)",
            min_value=5.0,
            max_value=40.0,
            value=20.0,
            step=1.0,
            help="Dùng để quy đổi % giảm tồn kho thành số tiền chi phí lưu kho tiết kiệm ước tính (VNĐ/năm). "
            "Lưu ý: Tỷ lệ % giảm chi phí lưu kho luôn bằng % giảm giá trị tồn kho, không phụ thuộc hệ số này.",
        )

    # --- TÍNH TOÁN MÔ HÌNH WHAT-IF CHO TỪNG SKU ---
    df_sim = df_sku.copy()
    is_target_group = df_sim["Nhom_Hang"].isin(["Điện tử", "Nội thất"])

    # 1. Cắt giảm phần tồn vượt Ton_Max ở nhóm Điện tử & Nội thất
    df_sim["SL_Cat_Giam_Vuot_Max"] = 0.0
    df_sim.loc[is_target_group, "SL_Cat_Giam_Vuot_Max"] = (
        df_sim.loc[is_target_group, "SL_Vuot_Max"] * (cut_excess_pct / 100.0)
    )
    df_sim["Von_Giai_Phong_VND"] = df_sim["SL_Cat_Giam_Vuot_Max"] * df_sim["Gia_Nhap"]

    # 2. Bổ sung cho 6 SKU đang dưới Ton_Min (nếu bật cơ chế)
    df_sim["SL_Bo_Sung_Min"] = df_sim["SL_Duoi_Min"] if replenish_under_min else 0.0
    df_sim["Von_Bo_Sung_Min_VND"] = df_sim["SL_Bo_Sung_Min"] * df_sim["Gia_Nhap"]

    # Tồn kho sau cơ cấu hạn mức (trước biến động nhu cầu 6 tháng tới)
    df_sim["Ton_Sau_Co_Cau"] = (
        df_sim["Ton_Cuoi_Ky"] - df_sim["SL_Cat_Giam_Vuot_Max"] + df_sim["SL_Bo_Sung_Min"]
    )

    # 3. Mô phỏng nhu cầu 6 tháng tới với biến động demand_change_pct
    # Giả định kế hoạch nhập 6 tháng tới cân bằng theo nhu cầu cơ sở 6T cũ (Tong_Xuat) đã điều chỉnh phần cắt/bù,
    # nên phần chênh lệch nhu cầu đột biến = Tong_Xuat * (demand_change_pct / 100) tác động trực tiếp vào tồn đệm.
    df_sim["Nhu_Cau_6T_Moi"] = df_sim["Tong_Xuat"] * (1.0 + demand_change_pct / 100.0)
    df_sim["Chenh_Lech_Nhu_Cau"] = df_sim["Nhu_Cau_6T_Moi"] - df_sim["Tong_Xuat"]
    df_sim["Ton_Du_Kien_Sau_6T"] = df_sim["Ton_Sau_Co_Cau"] - df_sim["Chenh_Lech_Nhu_Cau"]

    def classify_sim_risk(row: pd.Series) -> str:
        if row["Ton_Du_Kien_Sau_6T"] < 0:
            return "ĐỨT GÃY (Tồn âm)"
        if row["Ton_Du_Kien_Sau_6T"] < row["Ton_Min"]:
            return "Cảnh báo (< Ton_Min)"
        if row["Ton_Du_Kien_Sau_6T"] > row["Ton_Max"]:
            return "Vẫn vượt Ton_Max"
        return "An toàn"

    df_sim["Ket_Qua_Kich_Ban"] = df_sim.apply(classify_sim_risk, axis=1)

    # Các chỉ số tổng hợp kịch bản
    total_inv_base = float(df_sim["Gia_Tri_Ton_Cuoi_Ky"].sum())
    gross_released = float(df_sim["Von_Giai_Phong_VND"].sum())
    replenish_spend = float(df_sim["Von_Bo_Sung_Min_VND"].sum())
    net_released = gross_released - replenish_spend

    gross_cost_save_pct = (gross_released / total_inv_base) * 100.0
    net_cost_save_pct = (net_released / total_inv_base) * 100.0
    annual_holding_saved_vnd = net_released * (holding_rate_pct / 100.0)

    stockout_skus = df_sim[df_sim["Ton_Du_Kien_Sau_6T"] < 0]
    under_min_sim_skus = df_sim[
        (df_sim["Ton_Du_Kien_Sau_6T"] >= 0) & (df_sim["Ton_Du_Kien_Sau_6T"] < df_sim["Ton_Min"])
    ]

    # Hiển thị 4 thẻ kết quả What-If
    w1, w2, w3, w4 = st.columns(4)
    w1.metric(
        "Vốn giải phóng (Điện tử & Nội thất)",
        fmt_trieu(gross_released),
        delta=f"Ròng sau bù Min: {fmt_trieu(net_released)}",
    )
    target_gap = net_cost_save_pct - 25.0
    w2.metric(
        "% Chi phí lưu kho tiết kiệm (Ròng)",
        f"{net_cost_save_pct:.2f}%",
        delta=f"{target_gap:+.2f}% so với mục tiêu 25%",
        delta_color="normal" if target_gap >= 0 else "inverse",
    )
    w3.metric(
        "Chi phí lưu kho tiết kiệm ước tính/năm",
        fmt_trieu(annual_holding_saved_vnd),
        delta=f"Hệ số {holding_rate_pct:.0f}%/năm • Gộp: {gross_cost_save_pct:.2f}%",
    )
    w4.metric(
        "Rủi ro đứt gãy cung ứng (Tồn âm)",
        f"{len(stockout_skus)} SKU",
        delta=(
            "Không đứt gãy cung ứng ✓"
            if len(stockout_skus) == 0
            else f"Có {len(stockout_skus)} mã bị tồn âm!"
        ),
        delta_color="normal" if len(stockout_skus) == 0 else "inverse",
    )

    # Hộp đánh giá tự động kịch bản hiện tại
    if net_cost_save_pct >= 25.0 and len(stockout_skus) == 0:
        st.success(
            f"✅ **KỊCH BẢN ĐẠT CẢ 2 MỤC TIÊU:** Giải phóng **{fmt_trieu(net_released)}** vốn ròng "
            f"(giảm **{net_cost_save_pct:.2f}%** chi phí lưu kho ≥ mục tiêu 25%) và **0 SKU bị đứt gãy cung ứng** "
            f"khi nhu cầu biến động `{demand_change_pct:+d}%`."
        )
    elif len(stockout_skus) > 0:
        bad_list = ", ".join(
            f"{r['Ma_Hang']} ({r['Ton_Du_Kien_Sau_6T']:.1f})" for _, r in stockout_skus.iterrows()
        )
        st.error(
            f"🚨 **CẢNH BÁO ĐỨT GÃY CUNG ỨNG:** Với biến động nhu cầu `{demand_change_pct:+d}%`, có "
            f"**{len(stockout_skus)} mã SKU rơi vào trạng thái tồn âm**: `{bad_list}`. "
            "Cần tăng điểm tái đặt hàng định kỳ (ROP) hoặc nâng tồn đệm an toàn cho nhóm bán nhanh này!"
        )
    else:
        st.warning(
            f"⚠️ **CHƯA ĐẠT MỤC TIÊU 25% CHI PHÍ LƯU KHO:** Mức tiết kiệm ròng hiện tại là **{net_cost_save_pct:.2f}%** "
            f"(còn thiếu `{25.0 - net_cost_save_pct:.2f}%`). Hãy kéo Thanh trượt 1 lên từ **42%** trở lên."
        )

    # Hai biểu đồ What-If trực quan
    sim_c1, sim_c2 = st.columns([0.95, 1.15])

    with sim_c1:
        # Biểu đồ độ nhạy: % tiết kiệm chi phí lưu kho theo Thanh trượt 1 (0% -> 100%)
        excess_dt_nt_total = float(df_sku.loc[df_sku["Nhom_Hang"].isin(["Điện tử", "Nội thất"]), "Gia_Tri_Vuot_Max"].sum())
        xs = list(range(0, 101, 5))
        ys_net = [((excess_dt_nt_total * (p / 100.0) - replenish_spend) / total_inv_base) * 100.0 for p in xs]

        fig_sens = go.Figure()
        fig_sens.add_trace(
            go.Scatter(
                x=xs,
                y=ys_net,
                mode="lines",
                name="% Tiết kiệm chi phí lưu kho (Ròng)",
                line=dict(color=NAVY, width=3),
                hovertemplate="Cắt giảm vượt Max: %{x}%<br>Tiết kiệm chi phí lưu kho: %{y:.2f}%<extra></extra>",
            )
        )
        fig_sens.add_hline(
            y=25.0,
            line_dash="dash",
            line_color=RED,
            annotation_text="Mục tiêu giảm 25% chi phí lưu kho",
            annotation_position="bottom right",
            annotation_font_color=RED,
        )
        fig_sens.add_trace(
            go.Scatter(
                x=[cut_excess_pct],
                y=[net_cost_save_pct],
                mode="markers+text",
                name="Kịch bản đang chọn",
                marker=dict(size=14, color=TEAL if net_cost_save_pct >= 25 else AMBER, line=dict(color="white", width=2)),
                text=[f"  ({cut_excess_pct}%, {net_cost_save_pct:.1f}%)"],
                textposition="middle right",
            )
        )
        fig_sens.update_layout(
            title=dict(
                text="<b>Độ nhạy: % Giảm chi phí lưu kho theo tỷ lệ cắt tồn dư</b>",
                font=dict(size=14, color=NAVY),
            ),
            xaxis_title="Tỷ lệ cắt giảm phần vượt Ton_Max — Điện tử & Nội thất (%)",
            yaxis_title="% Chi phí lưu kho tiết kiệm",
            height=400,
            margin=dict(t=55, b=50, l=50, r=30),
            plot_bgcolor="white",
            legend=dict(orientation="h", yanchor="bottom", y=-0.25, xanchor="center", x=0.5),
        )
        fig_sens.update_yaxes(gridcolor="#E2E8F0")
        st.plotly_chart(fig_sens, width="stretch")

    with sim_c2:
        # Biểu đồ stress-test tồn kho dự kiến 20 SKU dưới cú sốc nhu cầu
        df_stress = df_sim.sort_values("Ton_Du_Kien_Sau_6T", ascending=True)
        fig_stress = px.bar(
            df_stress,
            x="Ton_Du_Kien_Sau_6T",
            y="Ma_Hang",
            orientation="h",
            color="Ket_Qua_Kich_Ban",
            color_discrete_map={
                "ĐỨT GÃY (Tồn âm)": RED,
                "Cảnh báo (< Ton_Min)": AMBER,
                "Vẫn vượt Ton_Max": BLUE,
                "An toàn": TEAL,
            },
            hover_data=["Ten_Hang", "Nhom_Hang", "Ton_Sau_Co_Cau", "Chenh_Lech_Nhu_Cau", "Ton_Min", "Ton_Max"],
            title=f"<b>Stress-test tồn kho 20 SKU khi nhu cầu biến động {demand_change_pct:+d}%</b>",
            labels={
                "Ton_Du_Kien_Sau_6T": "Tồn kho dự kiến sau 6 tháng (đơn vị)",
                "Ma_Hang": "Mã SKU",
                "Ket_Qua_Kich_Ban": "Kết quả kịch bản",
            },
        )
        fig_stress.add_vline(x=0, line_color=RED, line_width=2, annotation_text="Ngưỡng đứt gãy (0)")
        fig_stress.update_layout(
            height=400,
            margin=dict(t=55, b=50, l=20, r=25),
            plot_bgcolor="white",
            legend=dict(orientation="h", yanchor="bottom", y=-0.25, xanchor="center", x=0.5),
        )
        fig_stress.update_xaxes(gridcolor="#E2E8F0")
        st.plotly_chart(fig_stress, width="stretch")

    # Bảng kết quả mô phỏng chi tiết 20 SKU
    with st.expander("📋 Xem bảng chi tiết mô phỏng What-If cho toàn bộ 20 SKU", expanded=False):
        sim_view = df_sim[
            [
                "Ma_Hang",
                "Ten_Hang",
                "Nhom_Hang",
                "Ton_Cuoi_Ky",
                "SL_Cat_Giam_Vuot_Max",
                "SL_Bo_Sung_Min",
                "Ton_Sau_Co_Cau",
                "Nhu_Cau_6T_Moi",
                "Ton_Du_Kien_Sau_6T",
                "Ton_Min",
                "Ton_Max",
                "Von_Giai_Phong_VND",
                "Ket_Qua_Kich_Ban",
            ]
        ].rename(
            columns={
                "Ma_Hang": "Mã SKU",
                "Ten_Hang": "Tên hàng",
                "Nhom_Hang": "Nhóm hàng",
                "Ton_Cuoi_Ky": "Tồn hiện tại",
                "SL_Cat_Giam_Vuot_Max": "SL cắt vượt Max",
                "SL_Bo_Sung_Min": "SL bù Min",
                "Ton_Sau_Co_Cau": "Tồn sau cơ cấu",
                "Nhu_Cau_6T_Moi": "Nhu cầu 6T mới",
                "Ton_Du_Kien_Sau_6T": "Tồn dự kiến 6T",
                "Ton_Min": "Min",
                "Ton_Max": "Max",
                "Von_Giai_Phong_VND": "Vốn giải phóng (VNĐ)",
                "Ket_Qua_Kich_Ban": "Trạng thái kịch bản",
            }
        )

        def style_sim_row(row: pd.Series) -> list[str]:
            st_val = row["Trạng thái kịch bản"]
            if st_val == "ĐỨT GÃY (Tồn âm)":
                return ["background-color: #FEE2E2; color: #991B1B; font-weight: 700;"] * len(row)
            if st_val == "Cảnh báo (< Ton_Min)":
                return ["background-color: #FEF3C7; color: #92400E; font-weight: 600;"] * len(row)
            return [""] * len(row)

        st.dataframe(
            sim_view.style.apply(style_sim_row, axis=1).format(
                {
                    "Tồn hiện tại": "{:,.0f}",
                    "SL cắt vượt Max": "{:,.1f}",
                    "SL bù Min": "{:,.0f}",
                    "Tồn sau cơ cấu": "{:,.1f}",
                    "Nhu cầu 6T mới": "{:,.1f}",
                    "Tồn dự kiến 6T": "{:,.1f}",
                    "Min": "{:,.0f}",
                    "Max": "{:,.0f}",
                    "Vốn giải phóng (VNĐ)": "{:,.0f}",
                }
            ),
            width="stretch",
            height=420,
        )

    # --- PHẦN README & GIỚI HẠN MÔ HÌNH Ở CUỐI TRANG THEO YÊU CẦU DỰ ÁN ---
    st.divider()
    st.markdown("### 📘 README & Giới Hạn Mô Hình (Governance & Model Limitations)")
    r_col1, r_col2 = st.columns(2)
    with r_col1:
        st.markdown(
            """
            **1. Mục đích sản phẩm & Nguồn dữ liệu**
            - **Mục đích:** Hỗ trợ Ban Giám Đốc và Quản lý Chuỗi cung ứng ra quyết định cơ cấu lại hạn mức nhập hàng (`Ton_Min` / `Ton_Max`) và giải phóng vốn tồn kho trong 6 tháng tới nhằm giảm **25% chi phí lưu kho** mà **không gây đứt gãy cung ứng**.
            - **Nguồn dữ liệu:** `data/cleaned/MBA_MIS_DuLieu_Kho_StarSchema_Cleaned.xlsx` (6 sheets Star Schema đã làm sạch kiểm toán qua `scripts/etl_clean_and_verify.py`, nhật ký tại `docs/data_quality_log.md`).
            - **Quy trình cập nhật định kỳ:** Đặt tệp Excel nguồn mới vào thư mục gốc → chạy `python scripts/etl_clean_and_verify.py` → khởi động lại hoặc bấm `Rerun` trên Streamlit.
            - **Người duy trì (Maintainer):** Nhóm dự án MBA MIS — Vai trò Kỹ sư Dữ liệu & Nhà phân tích BI (Kiểm toán định kỳ hằng tháng).
            """
        )
    with r_col2:
        st.markdown(
            """
            **2. Ba giới hạn kỹ thuật đã biết (Known Limitations)**
            1. **Giả định chi phí lưu kho tuyến tính theo giá vốn:** Mô hình giả định chi phí lưu kho tỷ lệ thuận với giá trị hàng tồn theo `Gia_Nhap`, chưa tách riêng chi phí cố định (thuê kho, khấu hao kệ) và hệ số chiếm dụng thể tích kho (ví dụ nhóm *Nội thất* cồng kềnh tốn diện tích m³ cao hơn trên mỗi đồng giá vốn).
            2. **Dữ liệu lịch sử mới phủ 6 tháng & thiếu Lead Time thực tế từng nhà cung cấp:** Chuỗi dữ liệu từ `01/01/2025` đến `30/06/2025` chưa phản ánh đầy đủ tính mùa vụ 12 tháng (cao điểm Q4/Tết) và chưa có độ lệch chuẩn thời gian giao hàng (Lead Time variance) để tính tồn kho an toàn động (Dynamic Safety Stock).
            3. **Dữ liệu phân bổ kênh chưa đầy đủ 100% & chưa có chi phí đặt hàng (`S`):** Có 20 giao dịch gốc khuyết `Kenh_Phan_Phoi_Hoac_Bo_Phan` được gán nhãn `"Chưa phân loại"` theo quy tắc ETL, đồng thời bộ dữ liệu chưa ghi nhận chi phí đặt hàng/vận chuyển mỗi lô để tính lượng đặt hàng tối ưu EOQ.
            """
        )
