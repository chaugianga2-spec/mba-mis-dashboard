# -*- coding: utf-8 -*-
"""
================================================================================
MBA MIS - DASHBOARD ĐIỀU HÀNH, CHẨN ĐOÁN & GIẢ LẬP WHAT-IF (CHUẨN 5 TIÊU CHÍ)
================================================================================
Tiêu chí thiết kế: Informative • Clarity • Design • Interactivity • Actionable Insights
Nguồn dữ liệu    : data/cleaned/MBA_MIS_DuLieu_Kho_StarSchema_Cleaned.xlsx (6 sheets)
Bảng màu ngữ nghĩa (4 màu nhất quán toàn ứng dụng):
  - Xanh Navy (#1B365D)      : Số liệu chuẩn / nền điều hành
  - Xanh Teal (#0F766E)      : Trạng thái An toàn / Đạt mục tiêu
  - Vàng Hổ phách (#D97706)  : Cảnh báo Vượt Ton_Max (dư thừa giam vốn)
  - Đỏ (#DC2626)             : Cảnh báo khẩn cấp Dưới Ton_Min / Đứt gãy cung ứng
================================================================================
"""

from __future__ import annotations

import io
from pathlib import Path
from typing import Dict

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ------------------------------------------------------------------------------
# 1. CẤU HÌNH TRANG & BẢNG MÀU NGỮ NGHĨA 4 MÀU NHẤT QUÁN
# ------------------------------------------------------------------------------
st.set_page_config(
    page_title="MBA MIS — Quản Trị Tồn Kho",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="collapsed",
)

NAVY = "#1B365D"   # Số liệu chuẩn
TEAL = "#0F766E"   # An toàn / Đạt mục tiêu
AMBER = "#D97706"  # Cảnh báo Vượt Ton_Max
RED = "#DC2626"    # Cảnh báo khẩn cấp Dưới Ton_Min / Đứt gãy

st.markdown(
    f"""
    <style>
        .block-container {{ padding-top: 3.2rem !important; padding-bottom: 2rem; }}
        div[data-testid="stTabs"] > div:first-child {{
            position: sticky;
            top: 2.8rem;
            background-color: #FFFFFF;
            z-index: 999;
            padding-top: 0.4rem;
            padding-bottom: 0.2rem;
            border-bottom: 1px solid #E2E8F0;
        }}
        .main-banner {{
            background: linear-gradient(135deg, {NAVY} 0%, #244775 100%);
            color: #FFFFFF;
            padding: 1rem 1.35rem;
            border-radius: 10px;
            border-left: 6px solid {AMBER};
            margin-bottom: 1rem;
            box-shadow: 0 3px 10px rgba(27, 54, 93, 0.14);
        }}
        .main-banner .kicker {{
            font-size: 0.75rem;
            text-transform: uppercase;
            letter-spacing: 0.08em;
            color: #FCD34D;
            font-weight: 700;
            margin-bottom: 0.25rem;
        }}
        .main-banner h2 {{
            color: #FFFFFF !important;
            margin: 0 !important;
            font-size: 1.24rem !important;
            line-height: 1.35 !important;
            font-weight: 700 !important;
        }}
        .kpi-card {{
            background-color: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-top: 4px solid {NAVY};
            border-radius: 10px;
            padding: 0.78rem 0.9rem;
            box-shadow: 0 1px 4px rgba(15, 23, 42, 0.05);
        }}
        .kpi-card.teal {{ border-top-color: {TEAL}; }}
        .kpi-card.amber {{ border-top-color: {AMBER}; }}
        .kpi-card.red {{ border-top-color: {RED}; }}
        .kpi-label {{
            font-size: 0.78rem;
            color: #475569;
            font-weight: 600;
            margin-bottom: 0.25rem;
        }}
        .kpi-value {{
            font-size: 1.48rem;
            font-weight: 800;
            color: {NAVY};
            line-height: 1.15;
        }}
        .kpi-sub {{
            font-size: 0.75rem;
            color: #64748B;
            margin-top: 0.22rem;
        }}
        .takeaway {{
            background-color: #F8FAFC;
            border-left: 3px solid {TEAL};
            padding: 0.45rem 0.75rem;
            border-radius: 6px;
            font-size: 0.85rem;
            color: #1E293B;
            margin-top: 0.15rem;
            margin-bottom: 0.4rem;
        }}
        .filter-bar {{
            background-color: #F1F5F9;
            border-left: 4px solid {NAVY};
            padding: 0.48rem 0.85rem;
            border-radius: 6px;
            font-size: 0.84rem;
            color: {NAVY};
            margin-bottom: 0.75rem;
        }}
        .decision-box {{
            padding: 0.9rem 1.15rem;
            border-radius: 10px;
            margin-top: 0.5rem;
            margin-bottom: 0.85rem;
            font-size: 0.93rem;
            line-height: 1.45;
        }}
        .decision-ok {{
            background-color: #ECFDF5;
            border: 1px solid #A7F3D0;
            border-left: 6px solid {TEAL};
            color: #065F46;
        }}
        .decision-warn {{
            background-color: #FFFBEB;
            border: 1px solid #FDE68A;
            border-left: 6px solid {AMBER};
            color: #92400E;
        }}
        .decision-danger {{
            background-color: #FEF2F2;
            border: 1px solid #FECACA;
            border-left: 6px solid {RED};
            color: #991B1B;
        }}
    </style>
    """,
    unsafe_allow_html=True,
)

# Đường dẫn tương đối chuẩn Linux / Windows
BASE_DIR = Path(__file__).resolve().parent
DATA_PATH = BASE_DIR / "data" / "cleaned" / "MBA_MIS_DuLieu_Kho_StarSchema_Cleaned.xlsx"


# ------------------------------------------------------------------------------
# 2. TẢI DỮ LIỆU SẠCH & HÀM TIỆN ÍCH
# ------------------------------------------------------------------------------
@st.cache_data(show_spinner="Đang tải dữ liệu Star Schema...")
def load_cleaned_data(file_path: Path) -> Dict[str, pd.DataFrame]:
    if not file_path.exists():
        raise FileNotFoundError(
            f"Không tìm thấy tệp dữ liệu sạch: {file_path}. "
            "Vui lòng chạy scripts/etl_clean_and_verify.py hoặc tải thư mục data/ lên GitHub."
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
    return f"{vnd / 1e6:,.1f} tr"


def build_sku_action(row: pd.Series) -> str:
    """Đề xuất hành động ngắn gọn, cụ thể theo từng mã SKU."""
    status = row["Trang_Thai_Ton"]
    if status == "Vượt Ton_Max":
        if row["Nhom_Hang"] in ("Điện tử", "Nội thất"):
            return f"Giảm nhập / xả {int(row['SL_Vuot_Max'])} {row['DVT']}"
        return f"Tạm dừng nhập (dư {int(row['SL_Vuot_Max'])})"
    if status == "Dưới Ton_Min":
        return f"Bổ sung ngay ≥{int(row['SL_Duoi_Min'])} {row['DVT']}"
    return "Duy trì hạn mức"


def format_capital_delta(row: pd.Series) -> str:
    """Hiển thị gọn giá trị vốn vượt Max hoặc thiếu Min vào 1 cột duy nhất."""
    if row["Gia_Tri_Vuot_Max"] > 0:
        return f"Vượt {fmt_trieu(row['Gia_Tri_Vuot_Max'])}"
    if row["Gia_Tri_Duoi_Min"] > 0:
        return f"Thiếu {fmt_trieu(row['Gia_Tri_Duoi_Min'])}"
    return "—"


def to_excel_bytes(df_export: pd.DataFrame, sheet_name: str = "SKU_DaLoc") -> bytes:
    """Xuất DataFrame ra tệp Excel (.xlsx) trong bộ nhớ."""
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_export.to_excel(writer, index=False, sheet_name=sheet_name)
    return buffer.getvalue()


data = load_cleaned_data(DATA_PATH)
df_xuat = data["xuat"]
df_survey = data["survey"]
df_sku = data["sku"].copy()
df_nhom = data["nhom"].copy()
df_sku["Hanh_Dong_De_Xuat"] = df_sku.apply(build_sku_action, axis=1)

# Khởi tạo session_state cho 4 bộ lọc Sidebar & bộ lọc nhanh Tab 2
all_groups = sorted(df_sku["Nhom_Hang"].unique().tolist())
all_channels = sorted(df_xuat["Kenh_Phan_Phoi_Hoac_Bo_Phan"].unique().tolist())
status_order = ["Dưới Ton_Min", "Vượt Ton_Max", "An toàn"]
min_date = df_xuat["Ngay_Xuat"].min().date()
max_date = df_xuat["Ngay_Xuat"].max().date()

st.session_state.setdefault("flt_groups", all_groups)
st.session_state.setdefault("flt_channels", all_channels)
st.session_state.setdefault("flt_statuses", status_order)
st.session_state.setdefault("flt_date_range", (min_date, max_date))
st.session_state.setdefault("flt_quick_mode", "Tất cả 20 SKU")


def reset_all_filters() -> None:
    st.session_state["flt_groups"] = list(all_groups)
    st.session_state["flt_channels"] = list(all_channels)
    st.session_state["flt_statuses"] = list(status_order)
    st.session_state["flt_date_range"] = (min_date, max_date)
    st.session_state["flt_quick_mode"] = "Tất cả 20 SKU"


# ------------------------------------------------------------------------------
# 3. SIDEBAR SLICER (MẶC ĐỊNH THU GỌN — 4 BỘ LỌC CHO TAB 2)
# ------------------------------------------------------------------------------
with st.sidebar:
    st.markdown("### 🎛️ Bộ Lọc Chẩn Đoán (Tab 2)")
    st.button("🔄 Đặt lại bộ lọc", key="btn_reset_sidebar", on_click=reset_all_filters, width="stretch")
    sel_groups = st.multiselect("Nhóm hàng", options=all_groups, key="flt_groups")
    sel_channels = st.multiselect("Kênh phân phối / Bộ phận", options=all_channels, key="flt_channels")
    sel_statuses = st.multiselect("Trạng thái tồn kho", options=status_order, key="flt_statuses")
    sel_date_range = st.date_input(
        "Khoảng thời gian xuất kho",
        min_value=min_date,
        max_value=max_date,
        key="flt_date_range",
    )
    st.divider()
    st.caption("Kỳ dữ liệu: 01/01/2025 – 30/06/2025 • 992 giao dịch sạch.")

if isinstance(sel_date_range, (tuple, list)) and len(sel_date_range) == 2:
    start_date, end_date = sel_date_range[0], sel_date_range[1]
else:
    start_date, end_date = min_date, max_date

# ------------------------------------------------------------------------------
# 4. TIÊU ĐỀ ỨNG DỤNG & 3 TAB PHÂN CẤP 3 TẦNG
# ------------------------------------------------------------------------------
st.markdown("### 📦 Quản Trị Tồn Kho & Tối Ưu Chi Phí Lưu Kho (MBA MIS)")

tab1, tab2, tab3 = st.tabs(
    [
        "📊 Tab 1: Điều Hành (30s Overview)",
        "🔍 Tab 2: Chẩn Đoán SKU (Diagnostic)",
        "🎚️ Tab 3: Giả Lập & Hành Động (What-If)",
    ]
)

# ==============================================================================
# TAB 1: TRANG ĐIỀU HÀNH (INFORMATIVE & CLARITY — ĐỌC HIỂU TRONG 30 GIÂY)
# ==============================================================================
with tab1:
    # Tầng 1: Kết luận quản trị (1 câu dưới 25 từ)
    st.markdown(
        """
        <div class="main-banner">
            <div class="kicker">Kết luận quản trị trọng tâm • Kỳ 6 tháng đầu năm 2025</div>
            <h2>Giải phóng 643+ triệu vốn tồn vượt mức ở nhóm Điện tử &amp; Nội thất giúp giảm 25% chi phí lưu kho</h2>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Tầng 2: Đúng 5 thẻ KPI kiểm chứng độc lập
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
            f"""<div class="kpi-card">
                <div class="kpi-label">Tổng doanh thu xuất</div>
                <div class="kpi-value">{fmt_ty(kpi_total_rev)}</div>
                <div class="kpi-sub">992 giao dịch sạch</div>
            </div>""",
            unsafe_allow_html=True,
        )
    with c2:
        st.markdown(
            f"""<div class="kpi-card teal">
                <div class="kpi-label">Giá trị tồn cuối kỳ</div>
                <div class="kpi-value">{fmt_ty(kpi_total_inv)}</div>
                <div class="kpi-sub">{int(df_sku['Ton_Cuoi_Ky'].sum()):,} đơn vị</div>
            </div>""",
            unsafe_allow_html=True,
        )
    with c3:
        st.markdown(
            f"""<div class="kpi-card amber">
                <div class="kpi-label">Vốn vượt Ton_Max</div>
                <div class="kpi-value">{fmt_ty(kpi_excess_val)}</div>
                <div class="kpi-sub">{kpi_excess_pct:.1f}% tổng tồn • 6 SKU</div>
            </div>""",
            unsafe_allow_html=True,
        )
    with c4:
        st.markdown(
            f"""<div class="kpi-card red">
                <div class="kpi-label">SKU dưới Ton_Min</div>
                <div class="kpi-value">{kpi_under_min_cnt} SKU</div>
                <div class="kpi-sub">Cần bù {fmt_trieu(kpi_shortage_cost)}</div>
            </div>""",
            unsafe_allow_html=True,
        )
    with c5:
        st.markdown(
            f"""<div class="kpi-card">
                <div class="kpi-label">Điểm hài lòng TB</div>
                <div class="kpi-value">{kpi_avg_csat:.2f} / 5.0</div>
                <div class="kpi-sub">30 phiếu khảo sát</div>
            </div>""",
            unsafe_allow_html=True,
        )

    st.markdown("<div style='height: 0.75rem;'></div>", unsafe_allow_html=True)

    # Tầng 3: Biểu đồ trả lời câu hỏi nghiệp vụ (4 màu ngữ nghĩa, không chồng chữ)
    col_left, col_right = st.columns(2, gap="medium")

    with col_left:
        df_nhom_plot = df_nhom.copy()
        df_nhom_plot["Trong_Han_Muc_Tr"] = (
            df_nhom_plot["Gia_Tri_Ton_Cuoi_Ky"] - df_nhom_plot["Gia_Tri_Vuot_Max"]
        ) / 1e6
        df_nhom_plot["Vuot_Max_Tr"] = df_nhom_plot["Gia_Tri_Vuot_Max"] / 1e6
        max_y1 = float((df_nhom_plot["Gia_Tri_Ton_Cuoi_Ky"] / 1e6).max())

        fig1 = go.Figure()
        fig1.add_trace(
            go.Bar(
                name="Vốn trong hạn mức (≤ Max)",
                x=df_nhom_plot["Nhom_Hang"],
                y=df_nhom_plot["Trong_Han_Muc_Tr"],
                marker_color=NAVY,
                text=df_nhom_plot["Trong_Han_Muc_Tr"].apply(lambda v: f"{v:,.0f}tr" if v >= 120 else ""),
                textposition="inside",
                insidetextanchor="middle",
                textfont=dict(color="white", size=11),
                cliponaxis=False,
                hovertemplate="<b>%{x}</b><br>Trong hạn mức: %{y:,.1f} triệu<extra></extra>",
            )
        )
        fig1.add_trace(
            go.Bar(
                name="Vốn vượt Ton_Max",
                x=df_nhom_plot["Nhom_Hang"],
                y=df_nhom_plot["Vuot_Max_Tr"],
                marker_color=AMBER,
                text=df_nhom_plot["Vuot_Max_Tr"].apply(lambda v: f"+{v:,.0f}tr" if v >= 5 else ""),
                textposition="outside",
                constraintext="none",
                textfont=dict(color=AMBER, size=11),
                cliponaxis=False,
                hovertemplate="<b>%{x}</b><br>Vượt Ton_Max: %{y:,.1f} triệu<extra></extra>",
            )
        )
        fig1.add_hline(
            y=kpi_total_inv * 0.25 / 1e6,
            line_dash="dot",
            line_color=RED,
            annotation_text="Mục tiêu: 25% (~643tr)",
            annotation_position="top right",
            annotation_font=dict(color=RED, size=11),
        )
        fig1.update_layout(
            barmode="stack",
            title=dict(
                text="<b>1. Vốn tồn & vốn vượt Max tập trung ở nhóm nào?</b>",
                font=dict(size=14, color=NAVY),
                x=0,
            ),
            yaxis=dict(title="Triệu VNĐ", range=[0, max_y1 * 1.25], gridcolor="#E2E8F0"),
            xaxis=dict(title="", tickangle=0),
            uniformtext=dict(minsize=9, mode="hide"),
            legend=dict(orientation="h", yanchor="top", y=-0.16, xanchor="center", x=0.5),
            margin=dict(t=65, b=75, l=55, r=20),
            height=390,
            plot_bgcolor="white",
        )
        st.plotly_chart(fig1, width="stretch")
        st.markdown(
            '<div class="takeaway">💡 <b>Điện tử & Nội thất</b> chiếm <b>99.97%</b> tổng vốn vượt Max (1.56 tỷ).</div>',
            unsafe_allow_html=True,
        )
        with st.expander("💡 Xem phân tích chi tiết"):
            st.write(
                "Nhóm Điện tử dư 1,391.6 triệu (89.1%) và Nội thất dư 170.0 triệu (10.9%). "
                "Chỉ cần cắt giảm 41.6%–45% phần vượt Max của 2 nhóm này là đạt mục tiêu giảm 25% chi phí lưu kho."
            )

    with col_right:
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

        fig2 = go.Figure()
        fig2.add_trace(
            go.Bar(
                name="Điểm hài lòng (1–5)",
                x=df_surv_agg["Trang_Thai_Ton"],
                y=df_surv_agg["Diem_HL_TB"],
                marker_color=[RED, TEAL, AMBER],
                width=0.42,
                text=df_surv_agg["Diem_HL_TB"].apply(lambda v: f"{v:.2f} ★"),
                textposition="inside",
                insidetextanchor="middle",
                textfont=dict(color="white", size=12),
                cliponaxis=False,
                customdata=df_surv_agg[["So_Khao_Sat", "Ty_Le_Thieu"]],
                hovertemplate=(
                    "<b>%{x}</b><br>Điểm hài lòng: %{y:.2f}/5<br>"
                    "Số khảo sát: %{customdata[0]} • Thiếu hàng: %{customdata[1]:.0f}%<extra></extra>"
                ),
                yaxis="y",
            )
        )
        fig2.add_trace(
            go.Scatter(
                name="Chờ giao TB (ngày)",
                x=df_surv_agg["Trang_Thai_Ton"],
                y=df_surv_agg["Cho_Giao_TB"],
                mode="lines+markers+text",
                line=dict(color=NAVY, width=3),
                marker=dict(size=9, color=NAVY),
                text=df_surv_agg["Cho_Giao_TB"].apply(lambda v: f"{v:.1f} ngày"),
                textposition=["top center", "bottom center", "top center"],
                textfont=dict(color=NAVY, size=11),
                cliponaxis=False,
                hovertemplate="<b>%{x}</b><br>Thời gian chờ giao: %{y:.2f} ngày<extra></extra>",
                yaxis="y2",
            )
        )
        fig2.update_layout(
            title=dict(
                text="<b>2. Tồn kho ảnh hưởng ra sao đến hài lòng & chờ giao?</b>",
                font=dict(size=14, color=NAVY),
                x=0,
            ),
            xaxis=dict(title="", tickangle=0),
            yaxis=dict(title="Điểm hài lòng", range=[0, 6.2], gridcolor="#E2E8F0"),
            yaxis2=dict(
                title="Ngày chờ giao",
                range=[0, 6.5],
                overlaying="y",
                side="right",
                showgrid=False,
            ),
            uniformtext=dict(minsize=9, mode="hide"),
            legend=dict(orientation="h", yanchor="top", y=-0.16, xanchor="center", x=0.5),
            margin=dict(t=65, b=75, l=50, r=65),
            height=390,
            plot_bgcolor="white",
        )
        st.plotly_chart(fig2, width="stretch")
        st.markdown(
            '<div class="takeaway">💡 <b>Dưới Ton_Min</b> kéo hài lòng xuống <b>1.75★</b> và chờ giao <b>4.75 ngày</b>.</div>',
            unsafe_allow_html=True,
        )
        with st.expander("💡 Xem phân tích chi tiết"):
            st.write(
                "100% phản hồi ở nhóm Dưới Ton_Min gặp tình trạng thiếu hàng. Ngược lại, tồn Vượt Ton_Max "
                "chỉ nhích +0.25 điểm so với An toàn (4.50 → 4.75) nhưng giam tới 1.56 tỷ vốn lưu động."
            )

    # Biểu đồ 3 tách thành 2 cột độc lập (thứ trong tuần & giai đoạn tháng)
    df_time = df_xuat.copy()
    dow_labels = {0: "Thứ 2", 1: "Thứ 3", 2: "Thứ 4", 3: "Thứ 5", 4: "Thứ 6", 5: "Thứ 7", 6: "CN"}
    df_time["DOW_Num"] = df_time["Ngay_Xuat"].dt.day_of_week
    df_time["Thu"] = df_time["DOW_Num"].map(dow_labels)
    df_dow = (
        df_time.groupby(["DOW_Num", "Thu"], as_index=False)
        .agg(Tong_SL=("So_Luong", "sum"), So_Phieu=("So_Phieu", "count"))
        .sort_values("DOW_Num")
    )

    df_time["Giai_Doan"] = pd.cut(
        df_time["Ngay_Xuat"].dt.day,
        bins=[0, 10, 20, 31],
        labels=["Đầu tháng<br>(1–10)", "Giữa tháng<br>(11–20)", "Cuối tháng<br>(21–31)"],
    )
    df_eom = (
        df_time.groupby("Giai_Doan", observed=False, as_index=False)
        .agg(Tong_SL=("So_Luong", "sum"), So_Phieu=("So_Phieu", "count"))
    )
    df_eom["Ty_Trong"] = df_eom["Tong_SL"] / df_eom["Tong_SL"].sum() * 100

    c3_left, c3_right = st.columns(2, gap="medium")

    with c3_left:
        max_dow = float(df_dow["Tong_SL"].max())
        fig3a = go.Figure(
            go.Bar(
                x=df_dow["Thu"],
                y=df_dow["Tong_SL"],
                marker_color=[RED if d == 0 else NAVY for d in df_dow["DOW_Num"]],
                text=df_dow["Tong_SL"].apply(lambda v: f"{int(v):,}"),
                textposition="outside",
                cliponaxis=False,
                customdata=df_dow[["So_Phieu"]],
                hovertemplate="<b>%{x}</b><br>SL xuất: %{y:,} đv<br>Số phiếu: %{customdata[0]}<extra></extra>",
            )
        )
        fig3a.update_layout(
            title=dict(text="<b>3a. Xuất kho dồn vào thứ mấy trong tuần?</b>", font=dict(size=14, color=NAVY), x=0),
            yaxis=dict(title="Số lượng xuất (đv)", range=[0, max_dow * 1.25], gridcolor="#E2E8F0"),
            xaxis=dict(title="", tickangle=0),
            uniformtext=dict(minsize=9, mode="hide"),
            margin=dict(t=65, b=50, l=55, r=20),
            height=340,
            plot_bgcolor="white",
        )
        st.plotly_chart(fig3a, width="stretch")

    with c3_right:
        max_eom = float(df_eom["Tong_SL"].max())
        fig3b = go.Figure(
            go.Bar(
                x=df_eom["Giai_Doan"].astype(str),
                y=df_eom["Tong_SL"],
                marker_color=[NAVY, NAVY, RED],
                width=0.48,
                text=df_eom.apply(lambda r: f"{int(r['Tong_SL']):,} ({r['Ty_Trong']:.0f}%)", axis=1),
                textposition="outside",
                cliponaxis=False,
                customdata=df_eom[["So_Phieu"]],
                hovertemplate="<b>%{x}</b><br>SL xuất: %{y:,} đv<br>Số phiếu: %{customdata[0]}<extra></extra>",
            )
        )
        fig3b.update_layout(
            title=dict(text="<b>3b. Xuất kho dồn vào giai đoạn nào trong tháng?</b>", font=dict(size=14, color=NAVY), x=0),
            yaxis=dict(title="Số lượng xuất (đv)", range=[0, max_eom * 1.25], gridcolor="#E2E8F0"),
            xaxis=dict(title="", tickangle=0),
            uniformtext=dict(minsize=9, mode="hide"),
            margin=dict(t=65, b=55, l=55, r=20),
            height=340,
            plot_bgcolor="white",
        )
        st.plotly_chart(fig3b, width="stretch")

    st.markdown(
        '<div class="takeaway">💡 Áp lực dồn vào <b>Thứ 2 (32.6%)</b> &amp; <b>Cuối tháng 21–31 (46.5%)</b> → châm hàng trước ngày 18.</div>',
        unsafe_allow_html=True,
    )
    with st.expander("💡 Xem phân tích chi tiết"):
        st.write(
            "Sản lượng xuất cuối tháng (1,869 đv) cao gần gấp đôi đầu tháng (1,015 đv), lý giải trực tiếp vì sao "
            "6 mã tiêu hao nhanh thường xuyên rơi xuống dưới Ton_Min vào tuần cuối mỗi tháng."
        )


# ==============================================================================
# TAB 2: CHẨN ĐOÁN SKU (INTERACTIVITY — LỌC 1 CLICK, BẢNG 9 CỘT KHÔNG CUỘN NGANG)
# ==============================================================================
with tab2:
    h1, h2 = st.columns([3.6, 1.0])
    with h1:
        st.markdown("#### 🔍 Chẩn Đoán & Khoan Sâu Theo Mã SKU")
    with h2:
        st.button("🔄 Đặt lại bộ lọc", key="btn_reset_tab2", on_click=reset_all_filters, width="stretch")

    st.markdown(
        f"""
        <div class="filter-bar">
            📱 Mở thanh lọc chi tiết bằng nút <b><code>&gt;</code></b> góc trên trái •
            Đang lọc: <b>{len(sel_groups)}/4</b> nhóm • <b>{len(sel_channels)}/{len(all_channels)}</b> kênh •
            <b>{len(sel_statuses)}/3</b> trạng thái • <code>{start_date.strftime('%d/%m')}–{end_date.strftime('%d/%m/%Y')}</code>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Thanh lọc nhanh 1 cú nhấp chuột ngay đầu trang
    quick_mode = st.radio(
        "Lọc nhanh danh sách SKU:",
        options=["Tất cả 20 SKU", "Chỉ hiện SKU cảnh báo (Vượt Max / Dưới Min)"],
        horizontal=True,
        key="flt_quick_mode",
    )

    effective_statuses = (
        [s for s in sel_statuses if s != "An toàn"]
        if quick_mode == "Chỉ hiện SKU cảnh báo (Vượt Max / Dưới Min)"
        else list(sel_statuses)
    )

    df_xuat_filt = df_xuat[
        (df_xuat["Nhom_Hang"].isin(sel_groups))
        & (df_xuat["Kenh_Phan_Phoi_Hoac_Bo_Phan"].isin(sel_channels))
        & (df_xuat["Ngay_Xuat"].dt.date >= start_date)
        & (df_xuat["Ngay_Xuat"].dt.date <= end_date)
    ].copy()

    valid_skus = df_sku[
        (df_sku["Nhom_Hang"].isin(sel_groups)) & (df_sku["Trang_Thai_Ton"].isin(effective_statuses))
    ]["Ma_Hang"].tolist()
    df_xuat_filt = df_xuat_filt[df_xuat_filt["Ma_Hang"].isin(valid_skus)]

    filt_by_sku = df_xuat_filt.groupby("Ma_Hang", as_index=False).agg(
        SL_Xuat_Loc=("So_Luong", "sum"), Doanh_Thu_Loc=("Thanh_Tien", "sum")
    )
    df_sku_filt = df_sku[
        (df_sku["Nhom_Hang"].isin(sel_groups)) & (df_sku["Trang_Thai_Ton"].isin(effective_statuses))
    ].merge(filt_by_sku, on="Ma_Hang", how="left")
    df_sku_filt[["SL_Xuat_Loc", "Doanh_Thu_Loc"]] = df_sku_filt[["SL_Xuat_Loc", "Doanh_Thu_Loc"]].fillna(0)

    priority_map = {"Dưới Ton_Min": 0, "Vượt Ton_Max": 1, "An toàn": 2}
    df_sku_filt["_p"] = df_sku_filt["Trang_Thai_Ton"].map(priority_map)
    df_sku_filt = (
        df_sku_filt.sort_values(by=["_p", "Gia_Tri_Vuot_Max", "Gia_Tri_Duoi_Min"], ascending=[True, False, False])
        .drop(columns=["_p"])
        .reset_index(drop=True)
    )

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("SKU hiển thị", f"{len(df_sku_filt)} / 20")
    m2.metric("Doanh thu (lọc)", fmt_trieu(df_xuat_filt["Thanh_Tien"].sum()))
    m3.metric("Sản lượng xuất (lọc)", f"{int(df_xuat_filt['So_Luong'].sum()):,} đv")
    m4.metric("Vốn vượt Max", fmt_trieu(df_sku_filt["Gia_Tri_Vuot_Max"].sum()))

    # Bảng 9 cột cốt lõi hiển thị vừa 1 màn hình (không cuộn ngang)
    if df_sku_filt.empty:
        df_table_9 = pd.DataFrame()
    else:
        df_table_9 = pd.DataFrame(
            {
                "Mã SKU": df_sku_filt["Ma_Hang"],
                "Tên hàng": df_sku_filt["Ten_Hang"],
                "Nhóm hàng": df_sku_filt["Nhom_Hang"],
                "Trạng thái": df_sku_filt["Trang_Thai_Ton"],
                "Tồn CK": df_sku_filt["Ton_Cuoi_Ky"],
                "Min": df_sku_filt["Ton_Min"],
                "Max": df_sku_filt["Ton_Max"],
                "Vốn vượt Max / Thiếu Min": [format_capital_delta(r) for _, r in df_sku_filt.iterrows()],
                "Hành động đề xuất": df_sku_filt["Hanh_Dong_De_Xuat"],
            }
        )

    # Bảng đầy đủ để xuất file CSV/Excel phục vụ mua hàng
    df_export = df_sku_filt[
        [
            "Ma_Hang", "Ten_Hang", "Nhom_Hang", "Trang_Thai_Ton",
            "Ton_Dau_Ky", "Tong_Nhap", "Tong_Xuat", "SL_Xuat_Loc",
            "Ton_Cuoi_Ky", "Ton_Min", "Ton_Max",
            "Gia_Tri_Ton_Cuoi_Ky", "Gia_Tri_Vuot_Max", "Gia_Tri_Duoi_Min", "Hanh_Dong_De_Xuat",
        ]
    ]

    dl1, dl2, dl3 = st.columns([0.85, 0.85, 2.5])
    with dl1:
        st.download_button(
            "📥 Tải CSV",
            data=df_export.to_csv(index=False).encode("utf-8-sig"),
            file_name="MBA_MIS_SKU_DaLoc.csv",
            mime="text/csv",
            width="stretch",
            disabled=df_export.empty,
        )
    with dl2:
        st.download_button(
            "📥 Tải Excel",
            data=to_excel_bytes(df_export) if not df_export.empty else b"",
            file_name="MBA_MIS_SKU_DaLoc.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
            disabled=df_export.empty,
        )
    with dl3:
        st.caption("🟥 Dưới Ton_Min • 🟨 Vượt Ton_Max • 🟩 An toàn")

    def highlight_status(row: pd.Series) -> list[str]:
        st_val = row["Trạng thái"]
        if st_val == "Dưới Ton_Min":
            return ["background-color: #FEE2E2; color: #991B1B; font-weight: 600;"] * len(row)
        if st_val == "Vượt Ton_Max":
            return ["background-color: #FEF3C7; color: #92400E; font-weight: 600;"] * len(row)
        return ["background-color: #ECFDF5; color: #065F46;"] * len(row)

    if df_table_9.empty:
        st.warning("Không có mã SKU nào khớp bộ lọc. Bấm **🔄 Đặt lại bộ lọc** ở góc trên bên phải.")
    else:
        st.dataframe(
            df_table_9.style.apply(highlight_status, axis=1).format(
                {"Tồn CK": "{:,.0f}", "Min": "{:,.0f}", "Max": "{:,.0f}"}
            ),
            width="stretch",
            height=470,
            hide_index=True,
            column_config={
                "Tên hàng": st.column_config.TextColumn("Tên hàng", width="medium"),
                "Hành động đề xuất": st.column_config.TextColumn("Hành động đề xuất", width="large"),
            },
        )

    st.markdown("<div style='height: 0.6rem;'></div>", unsafe_allow_html=True)
    d1, d2 = st.columns(2, gap="medium")

    with d1:
        if not df_xuat_filt.empty:
            df_chan = (
                df_xuat_filt.groupby("Kenh_Phan_Phoi_Hoac_Bo_Phan", as_index=False)
                .agg(Doanh_Thu=("Thanh_Tien", "sum"))
                .sort_values("Doanh_Thu", ascending=True)
            )
            df_chan["DT_Tr"] = df_chan["Doanh_Thu"] / 1e6
            max_ch = float(df_chan["DT_Tr"].max())
            fig_chan = px.bar(
                df_chan,
                x="DT_Tr",
                y="Kenh_Phan_Phoi_Hoac_Bo_Phan",
                orientation="h",
                text=df_chan["DT_Tr"].apply(lambda v: f"{v:,.0f}tr"),
                color_discrete_sequence=[NAVY],
                title="<b>Doanh thu xuất kho đang phân bổ vào kênh nào?</b>",
                labels={"DT_Tr": "Triệu VNĐ", "Kenh_Phan_Phoi_Hoac_Bo_Phan": ""},
            )
            fig_chan.update_traces(textposition="outside", cliponaxis=False)
            fig_chan.update_layout(
                xaxis=dict(range=[0, max_ch * 1.25], gridcolor="#E2E8F0"),
                uniformtext=dict(minsize=9, mode="hide"),
                height=360,
                margin=dict(t=60, b=45, l=10, r=45),
                plot_bgcolor="white",
            )
            st.plotly_chart(fig_chan, width="stretch")
        else:
            st.info("Không có giao dịch xuất kho cho bộ lọc hiện tại.")

    with d2:
        if not df_sku_filt.empty:
            df_ratio = df_sku_filt.copy()
            df_ratio["Pct_Max"] = df_ratio["Ton_Cuoi_Ky"] / df_ratio["Ton_Max"] * 100
            df_ratio = df_ratio.sort_values("Pct_Max", ascending=True)
            max_pct = float(df_ratio["Pct_Max"].max())
            fig_map = px.bar(
                df_ratio,
                x="Pct_Max",
                y="Ma_Hang",
                orientation="h",
                color="Trang_Thai_Ton",
                color_discrete_map={"Dưới Ton_Min": RED, "Vượt Ton_Max": AMBER, "An toàn": TEAL},
                text=df_ratio["Pct_Max"].apply(lambda v: f"{v:.0f}%"),
                hover_data=["Ten_Hang", "Ton_Cuoi_Ky", "Ton_Min", "Ton_Max"],
                title="<b>Mã SKU nào đang vượt trần Ton_Max nhiều nhất?</b>",
                labels={"Pct_Max": "% Tồn CK / Ton_Max", "Ma_Hang": "", "Trang_Thai_Ton": ""},
            )
            fig_map.add_vline(
                x=100,
                line_dash="dash",
                line_color=AMBER,
                annotation_text="Max (100%)",
                annotation_position="bottom right",
                annotation_font=dict(color=AMBER, size=11),
            )
            fig_map.update_traces(textposition="outside", cliponaxis=False)
            fig_map.update_layout(
                xaxis=dict(range=[0, max(130.0, max_pct * 1.25)], gridcolor="#E2E8F0"),
                uniformtext=dict(minsize=9, mode="hide"),
                height=360,
                margin=dict(t=60, b=65, l=10, r=40),
                plot_bgcolor="white",
                legend=dict(orientation="h", yanchor="top", y=-0.18, xanchor="center", x=0.5),
            )
            st.plotly_chart(fig_map, width="stretch")
        else:
            st.info("Chưa chọn SKU nào để hiển thị.")


# ==============================================================================
# TAB 3: GIẢ LẬP WHAT-IF & KẾ HOẠCH HÀNH ĐỘNG (ACTIONABLE INSIGHTS)
# ==============================================================================
with tab3:
    st.markdown("#### 🎚️ Giả Lập Độ Nhạy & Quyết Định 6 Tháng Tới")
    st.caption("Mục tiêu 25% = **642.6 triệu** (hòa vốn **41.6%**) • Mặc định **45%** tạo biên an toàn **+2.0%**.")

    with st.expander("📐 Xem phân tích chi tiết công thức 25% & lý do chọn mốc 45%", expanded=False):
        st.markdown(
            """
            - **Công thức mục tiêu 25%:** Tổng vốn tồn cuối kỳ = **2,570.3 triệu VNĐ** (`Gia_Nhap`) → giảm 25% chi phí lưu kho cần giải phóng tối thiểu `2,570.3 × 25% = 642.6 triệu VNĐ`.
            - **Ngưỡng hòa vốn Điện tử & Nội thất:** Tổng tồn vượt Max của 2 nhóm = **1,561.6 triệu** (99.97% toàn kho) → cần cắt tối thiểu `41.15%` gộp (`41.64%` ròng sau khi trừ `7.65 triệu` bù 6 mã dưới Min).
            - **Lý do chọn mốc mặc định 45%:** Đạt **27.04%** tiết kiệm ròng (**695.1 triệu**), vượt mục tiêu +2.04%, dễ triển khai mà không cần chiết khấu xả hàng sâu.
            """
        )

    s1, s2 = st.columns(2, gap="medium")
    with s1:
        cut_excess_pct = st.slider(
            "1. Cắt giảm phần tồn vượt `Ton_Max` — Điện tử & Nội thất (%)",
            min_value=0,
            max_value=100,
            value=45,
            step=1,
        )
    with s2:
        demand_change_pct = st.slider(
            "2. Biến động nhu cầu xuất kho 6 tháng tới (%)",
            min_value=-20,
            max_value=20,
            value=0,
            step=1,
        )

    o1, o2 = st.columns([1.5, 1.0])
    with o1:
        replenish_under_min = st.checkbox(
            "Bổ sung 6 SKU thiếu đạt `Ton_Min` (+7.65 triệu VNĐ)",
            value=True,
        )
    with o2:
        holding_rate_pct = st.number_input(
            "Hệ số chi phí lưu kho (%/năm)",
            min_value=5.0,
            max_value=40.0,
            value=20.0,
            step=1.0,
        )

    # Tính toán mô hình What-If
    df_sim = df_sku.copy()
    is_target = df_sim["Nhom_Hang"].isin(["Điện tử", "Nội thất"])
    df_sim["SL_Cat_Giam"] = 0.0
    df_sim.loc[is_target, "SL_Cat_Giam"] = df_sim.loc[is_target, "SL_Vuot_Max"] * (cut_excess_pct / 100.0)
    df_sim["Von_Giai_Phong"] = df_sim["SL_Cat_Giam"] * df_sim["Gia_Nhap"]
    df_sim["SL_Bo_Sung"] = df_sim["SL_Duoi_Min"] if replenish_under_min else 0.0
    df_sim["Von_Bo_Sung"] = df_sim["SL_Bo_Sung"] * df_sim["Gia_Nhap"]
    df_sim["Ton_Sau_Co_Cau"] = df_sim["Ton_Cuoi_Ky"] - df_sim["SL_Cat_Giam"] + df_sim["SL_Bo_Sung"]
    df_sim["Nhu_Cau_6T_Moi"] = df_sim["Tong_Xuat"] * (1.0 + demand_change_pct / 100.0)
    df_sim["Ton_Du_Kien_6T"] = df_sim["Ton_Sau_Co_Cau"] - (df_sim["Nhu_Cau_6T_Moi"] - df_sim["Tong_Xuat"])

    def classify_sim(row: pd.Series) -> str:
        if row["Ton_Du_Kien_6T"] < 0:
            return "Đứt gãy (<0)"
        if row["Ton_Du_Kien_6T"] < row["Ton_Min"]:
            return "Dưới Min"
        if row["Ton_Du_Kien_6T"] > row["Ton_Max"]:
            return "Vượt Max"
        return "An toàn"

    df_sim["Trang_Thai_Moi"] = df_sim.apply(classify_sim, axis=1)

    total_inv_base = float(df_sim["Gia_Tri_Ton_Cuoi_Ky"].sum())
    gross_released = float(df_sim["Von_Giai_Phong"].sum())
    replenish_spend = float(df_sim["Von_Bo_Sung"].sum())
    net_released = gross_released - replenish_spend
    net_save_pct = (net_released / total_inv_base) * 100.0
    annual_saved = net_released * (holding_rate_pct / 100.0)
    stockout_skus = df_sim[df_sim["Ton_Du_Kien_6T"] < 0]

    w1, w2, w3, w4 = st.columns(4)
    w1.metric("Vốn giải phóng (ròng)", fmt_trieu(net_released), delta=f"Gộp: {fmt_trieu(gross_released)}")
    w2.metric(
        "Giảm chi phí lưu kho",
        f"{net_save_pct:.2f}%",
        delta=f"{net_save_pct - 25.0:+.2f}% vs mục tiêu 25%",
        delta_color="normal" if net_save_pct >= 25.0 else "inverse",
    )
    w3.metric("Tiết kiệm ước tính/năm", fmt_trieu(annual_saved), delta=f"Hệ số {holding_rate_pct:.0f}%/năm")
    w4.metric(
        "SKU đứt gãy (tồn âm)",
        f"{len(stockout_skus)} SKU",
        delta="Không đứt gãy" if len(stockout_skus) == 0 else "Cần nâng ROP!",
        delta_color="normal" if len(stockout_skus) == 0 else "inverse",
    )

    # Hộp kết luận hành động nổi bật tự đổi màu Xanh / Vàng / Đỏ ngay phía trên biểu đồ
    if len(stockout_skus) > 0:
        bad_codes = ", ".join(stockout_skus["Ma_Hang"].tolist())
        st.markdown(
            f"""
            <div class="decision-box decision-danger">
                🚨 <b>KẾT LUẬN HÀNH ĐỘNG (CẢNH BÁO ĐỎ — RỦI RO ĐỨT HÀNG):</b>
                Khi nhu cầu biến động <b>{demand_change_pct:+d}%</b>, có <b>{len(stockout_skus)} SKU bị tồn âm</b>
                (<code>{bad_codes}</code>). <b>Hành động ngay:</b> Giữ kế hoạch cắt tồn dư Điện tử/Nội thất nhưng
                phải <b>nâng điểm tái đặt hàng (ROP)</b> cho các mã tiêu hao nhanh trước khi áp dụng.
            </div>
            """,
            unsafe_allow_html=True,
        )
    elif net_save_pct >= 25.0:
        st.markdown(
            f"""
            <div class="decision-box decision-ok">
                ✅ <b>KẾT LUẬN HÀNH ĐỘNG (MÀU XANH — SẴN SÀNG PHÊ DUYỆT):</b>
                Cắt <b>{cut_excess_pct}%</b> tồn vượt Max nhóm Điện tử &amp; Nội thất giúp giải phóng ròng
                <b>{fmt_trieu(net_released)}</b> (giảm <b>{net_save_pct:.2f}%</b> chi phí lưu kho ≥ mục tiêu 25%,
                tiết kiệm <b>{fmt_trieu(annual_saved)}/năm</b>) và <b>0 SKU đứt gãy cung ứng</b>.
            </div>
            """,
            unsafe_allow_html=True,
        )
    else:
        st.markdown(
            f"""
            <div class="decision-box decision-warn">
                ⚠️ <b>KẾT LUẬN HÀNH ĐỘNG (CẢNH BÁO VÀNG — CHƯA ĐẠT 25%):</b>
                Kịch bản hiện tại mới tiết kiệm <b>{net_save_pct:.2f}%</b> chi phí lưu kho (thiếu
                <b>{25.0 - net_save_pct:.2f}%</b>). Hãy tăng Thanh trượt 1 lên tối thiểu <b>42%–45%</b> để đạt mục tiêu.
            </div>
            """,
            unsafe_allow_html=True,
        )

    # Bảng tóm tắt ngắn gọn: 3 việc cần làm ngay trong tuần tới cho Mua hàng & Kho
    stockout_note = (
        f"Nâng ngay điểm tái đặt hàng (ROP) cho {len(stockout_skus)} mã tồn âm ({', '.join(stockout_skus['Ma_Hang'].tolist())})."
        if len(stockout_skus) > 0
        else "Khóa lịch kiểm đếm chiều Thứ 6 & ngày 18 hằng tháng để đón đỉnh Thứ 2 (32.6%) và Cuối tháng (46.5%)."
    )
    df_actions_week = pd.DataFrame(
        [
            {
                "Ưu tiên": "Việc 1",
                "Bộ phận phụ trách": "Mua hàng",
                "Hành động cần làm ngay trong tuần tới": (
                    f"Tạm dừng nhập mới & siết trần Ton_Max cho 5 mã Điện tử/Nội thất dư lớn nhất "
                    f"(HH001, HH005, HH013, HH011, HH004) — mục tiêu cắt {cut_excess_pct}% phần vượt Max."
                ),
                "Kết quả kỳ vọng": f"Giải phóng {fmt_trieu(gross_released)} vốn",
            },
            {
                "Ưu tiên": "Việc 2",
                "Bộ phận phụ trách": "Mua hàng & Kho",
                "Hành động cần làm ngay trong tuần tới": (
                    "Đặt bổ sung khẩn cấp 6 mã đang dưới Ton_Min (HH002, HH009, HH015, HH017, HH018, HH020) "
                    "đưa về mức an toàn trước đợt xuất cuối tháng."
                ),
                "Kết quả kỳ vọng": "Chặn 100% lỗi thiếu hàng (vốn chỉ 7.6 tr)",
            },
            {
                "Ưu tiên": "Việc 3",
                "Bộ phận phụ trách": "Kho vận",
                "Hành động cần làm ngay trong tuần tới": stockout_note,
                "Kết quả kỳ vọng": "Hài lòng ≥4.5★, chờ giao ≤1.5 ngày",
            },
        ]
    )
    st.markdown("**📌 3 việc cần làm ngay trong tuần tới (Mua hàng & Kho):**")
    st.table(df_actions_week.set_index("Ưu tiên"))

    # 2 biểu đồ What-If chuẩn 4 màu ngữ nghĩa, không chồng chữ
    sc1, sc2 = st.columns(2, gap="medium")

    with sc1:
        excess_dt_nt = float(df_sku.loc[df_sku["Nhom_Hang"].isin(["Điện tử", "Nội thất"]), "Gia_Tri_Vuot_Max"].sum())
        xs = list(range(0, 101, 5))
        ys = [((excess_dt_nt * (p / 100.0) - replenish_spend) / total_inv_base) * 100.0 for p in xs]

        fig_sens = go.Figure()
        fig_sens.add_trace(
            go.Scatter(
                x=xs,
                y=ys,
                mode="lines",
                name="% Tiết kiệm ròng",
                line=dict(color=NAVY, width=3),
                hovertemplate="Cắt %{x}% → Tiết kiệm %{y:.1f}%<extra></extra>",
            )
        )
        fig_sens.add_hline(
            y=25.0,
            line_dash="dash",
            line_color=RED,
            annotation_text="Mục tiêu: 25%",
            annotation_position="bottom right",
            annotation_font=dict(color=RED, size=11),
        )
        fig_sens.add_trace(
            go.Scatter(
                x=[cut_excess_pct],
                y=[net_save_pct],
                mode="markers+text",
                name="Đang chọn",
                marker=dict(size=12, color=TEAL if net_save_pct >= 25 else AMBER, line=dict(color="white", width=2)),
                text=[f"{net_save_pct:.1f}%"],
                textposition="top left",
                cliponaxis=False,
            )
        )
        fig_sens.update_layout(
            title=dict(text="<b>Cắt giảm bao nhiêu % tồn dư để đạt mục tiêu?</b>", font=dict(size=14, color=NAVY), x=0),
            xaxis=dict(title="Tỷ lệ cắt tồn vượt Max (%)", range=[-3, 105]),
            yaxis=dict(title="% Giảm chi phí", range=[min(-5.0, min(ys) - 3), max(ys) * 1.25], gridcolor="#E2E8F0"),
            height=380,
            margin=dict(t=65, b=70, l=55, r=25),
            plot_bgcolor="white",
            legend=dict(orientation="h", yanchor="top", y=-0.18, xanchor="center", x=0.5),
        )
        st.plotly_chart(fig_sens, width="stretch")

    with sc2:
        df_stress = df_sim.sort_values("Ton_Du_Kien_6T", ascending=True)
        min_x = float(df_stress["Ton_Du_Kien_6T"].min())
        max_x = float(df_stress["Ton_Du_Kien_6T"].max())
        fig_stress = px.bar(
            df_stress,
            x="Ton_Du_Kien_6T",
            y="Ma_Hang",
            orientation="h",
            color="Trang_Thai_Moi",
            color_discrete_map={"Đứt gãy (<0)": RED, "Dưới Min": AMBER, "Vượt Max": NAVY, "An toàn": TEAL},
            hover_data=["Ten_Hang", "Ton_Sau_Co_Cau", "Ton_Min", "Ton_Max"],
            title=f"<b>Mã SKU nào rủi ro tồn âm khi nhu cầu {demand_change_pct:+d}%?</b>",
            labels={"Ton_Du_Kien_6T": "Tồn dự kiến 6 tháng (đv)", "Ma_Hang": "", "Trang_Thai_Moi": ""},
        )
        fig_stress.add_vline(
            x=0,
            line_color=RED,
            line_width=2,
        )
        fig_stress.add_annotation(
            x=0,
            y=1.02,
            xref="x",
            yref="paper",
            xanchor="center",
            yanchor="bottom",
            text="<b>Ngưỡng 0</b>",
            showarrow=False,
            font=dict(color=RED, size=11),
            bgcolor="rgba(255,255,255,0.9)",
        )
        fig_stress.update_traces(cliponaxis=False)
        fig_stress.update_layout(
            xaxis=dict(range=[min(-25.0, min_x * 1.25), max_x * 1.22], gridcolor="#E2E8F0"),
            uniformtext=dict(minsize=9, mode="hide"),
            height=380,
            margin=dict(t=80, b=70, l=10, r=25),
            plot_bgcolor="white",
            legend=dict(orientation="h", yanchor="top", y=-0.18, xanchor="center", x=0.5),
        )
        st.plotly_chart(fig_stress, width="stretch")

    with st.expander("📋 Xem bảng chi tiết mô phỏng 20 SKU", expanded=False):
        sim_view = df_sim[
            ["Ma_Hang", "Ten_Hang", "Nhom_Hang", "Ton_Cuoi_Ky", "SL_Cat_Giam", "SL_Bo_Sung", "Ton_Du_Kien_6T", "Trang_Thai_Moi"]
        ].rename(
            columns={
                "Ma_Hang": "Mã SKU", "Ten_Hang": "Tên hàng", "Nhom_Hang": "Nhóm hàng",
                "Ton_Cuoi_Ky": "Tồn hiện tại", "SL_Cat_Giam": "Cắt vượt Max",
                "SL_Bo_Sung": "Bù Min", "Ton_Du_Kien_6T": "Tồn dự kiến 6T", "Trang_Thai_Moi": "Trạng thái",
            }
        )
        st.dataframe(
            sim_view.style.format(
                {"Tồn hiện tại": "{:,.0f}", "Cắt vượt Max": "{:,.1f}", "Bù Min": "{:,.0f}", "Tồn dự kiến 6T": "{:,.1f}"}
            ),
            width="stretch",
            height=380,
            hide_index=True,
        )

    with st.expander("📘 README, Chi phí vận hành 1 năm & 3 Giới hạn kỹ thuật", expanded=False):
        r1, r2, r3 = st.columns(3)
        with r1:
            st.markdown(
                """
                **Thông tin sản phẩm & bàn giao**
                - **Mục đích:** Tối ưu hạn mức nhập (`Ton_Min`/`Ton_Max`) để giảm **25% chi phí lưu kho** mà không đứt hàng.
                - **Nguồn dữ liệu:** `data/cleaned/MBA_MIS_DuLieu_Kho_StarSchema_Cleaned.xlsx` (kiểm toán tại `docs/data_quality_log.md`).
                - **Cập nhật định kỳ:** Chạy `python scripts/etl_clean_and_verify.py` và rà soát cảnh báo trước ngày 20 hằng tháng.
                - **Tiếp nhận duy trì sau môn học:** Chuyên viên Kế toán Kho / Nhân viên Tổng hợp Vận hành (Kho vận – Hành chính); bàn giao trọn bộ mã nguồn và chạy thử 1 chu kỳ dữ liệu thật trước cuối tuần 6.
                """
            )
        with r2:
            st.markdown(
                """
                **Ước tính chi phí vận hành 1 năm & Rủi ro**
                - **Phương án Cloud miễn phí** (GitHub Public + Streamlit Cloud): Hạ tầng **0 VNĐ/năm**, nhân sự vận hành **~18 giờ/năm** (~1,5 giờ/tháng) + bảo trì SKU/ngưỡng **~4 giờ/năm** (tổng **~22 giờ/năm**).
                - **Phương án mở rộng bảo mật nội bộ** (VPS/Server nội bộ hoặc GitHub Private): Hạ tầng **~3.000.000 VNĐ/năm** + **~22 giờ/năm** vận hành & bảo trì.
                - **3 rủi ro kỹ thuật cần kiểm soát:** (1) App ngủ đông sau 7 ngày không truy cập (khởi động lại 15–20s); (2) Lệch cấu trúc tệp Excel nguồn (Schema Drift); (3) Lộ dữ liệu nội bộ nếu quên ẩn danh khi đẩy lên kho công khai.
                """
            )
        with r3:
            st.markdown(
                """
                **3 Giới hạn kỹ thuật đã biết**
                1. **Chi phí lưu kho tuyến tính theo giá vốn (`Gia_Nhap`):** Chưa tách định phí kho bãi và thể tích chiếm chỗ (nhóm Nội thất cồng kềnh).
                2. **Chuỗi dữ liệu 6 tháng & thiếu Lead Time thực tế:** Chưa phủ mùa vụ 12 tháng (Q4/Tết) và độ lệch chuẩn giao hàng để tính Safety Stock động.
                3. **20 phiếu khuyết kênh & thiếu chi phí đặt hàng (`S`):** 20 dòng gán `"Chưa phân loại"` và chưa có chi phí cố định mỗi lô đặt để tính EOQ.
                """
            )
