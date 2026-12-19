import streamlit as st
import pandas as pd
import plotly.express as px
import io
import html
import os
import re
import hashlib
import calendar
import urllib.request
import urllib.error
from datetime import date, datetime, timedelta
from openpyxl.styles import PatternFill, Font

st.set_page_config(
    page_title="Báo Cáo Xuất Hàng & Sử Dụng Sợi Korea",
    page_icon=None,
    layout="wide",
    initial_sidebar_state="auto",
)

# =============================================================================
# GIAO DIỆN & CSS CHUYÊN NGHIỆP (EXECUTIVE BI DASHBOARD)
# =============================================================================
st.markdown(
    """
    <style>
    /* Nền tổng thể dịu mắt để các thẻ trắng nổi bật */
    .stApp {
        background-color: #F4F7FB;
    }
    .block-container {
        padding-top: 1.5rem !important;
        padding-bottom: 2rem !important;
    }

    /* Banner tiêu đề chính */
    .dashboard-header {
        background: linear-gradient(135deg, #1E3A8A 0%, #2563EB 65%, #3B82F6 100%);
        padding: 20px 26px;
        border-radius: 14px;
        color: #FFFFFF;
        margin-bottom: 18px;
        box-shadow: 0 4px 14px rgba(30, 58, 138, 0.16);
        display: flex;
        justify-content: space-between;
        align-items: center;
        flex-wrap: wrap;
        gap: 12px;
    }
    .dashboard-title {
        font-size: 24px;
        font-weight: 800;
        letter-spacing: 0.4px;
        margin: 0;
        color: #FFFFFF;
    }
    .dashboard-subtitle {
        font-size: 13.5px;
        color: #DBEAFE;
        margin-top: 4px;
    }
    .period-badge {
        background: rgba(255, 255, 255, 0.16);
        border: 1px solid rgba(255, 255, 255, 0.35);
        padding: 8px 14px;
        border-radius: 999px;
        font-size: 13px;
        font-weight: 600;
        color: #FFFFFF;
        backdrop-filter: blur(4px);
    }

    /* Nhãn phân nhóm KPI */
    .section-kicker {
        font-size: 12px;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.8px;
        color: #475569;
        margin: 4px 0 10px 0;
        padding-left: 10px;
        border-left: 4px solid #2563EB;
        line-height: 1.2;
    }

    /* Thẻ KPI khoa học */
    .kpi-card {
        background: #FFFFFF;
        border-radius: 12px;
        padding: 14px 16px;
        border: 1px solid #E2E8F0;
        border-top: 4px solid var(--accent, #2563EB);
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
        transition: transform 0.15s ease, box-shadow 0.15s ease;
        height: 100%;
    }
    .kpi-card:hover {
        transform: translateY(-2px);
        box-shadow: 0 6px 16px rgba(15, 23, 42, 0.08);
    }
    .kpi-header {
        display: flex;
        justify-content: space-between;
        align-items: center;
        margin-bottom: 6px;
    }
    .kpi-label {
        font-size: 11.5px;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.4px;
        color: #64748B;
    }
    .kpi-icon {
        font-size: 16px;
        background: var(--icon-bg, #EFF6FF);
        width: 28px;
        height: 28px;
        border-radius: 8px;
        display: flex;
        align-items: center;
        justify-content: center;
    }
    .kpi-value {
        font-size: 24px;
        font-weight: 800;
        color: #0F172A;
        line-height: 1.2;
        margin-bottom: 2px;
    }
    .kpi-unit {
        font-size: 13px;
        font-weight: 600;
        color: #64748B;
        margin-left: 3px;
    }
    .kpi-sub {
        font-size: 11.5px;
        color: #94A3B8;
        margin-top: 2px;
    }

    /* Tabs kiểu gạch chân */
    .stTabs [data-baseweb="tab-list"] {
        gap: 6px;
        background: transparent;
        padding: 0;
        border: none;
        border-bottom: 2px solid #E2E8F0;
        box-shadow: none;
    }
    .stTabs [data-baseweb="tab"] {
        background: transparent;
        border-radius: 8px 8px 0 0;
        padding: 12px 22px;
        font-weight: 700;
        font-size: 14px;
        letter-spacing: 0.4px;
        color: #64748B;
        height: auto;
    }
    .stTabs [data-baseweb="tab"]:hover { color: #1E3A8A; background: #EAF1FB; }
    .stTabs [aria-selected="true"] {
        color: #1E3A8A !important;
        background: #FFFFFF !important;
        box-shadow: inset 0 3px 0 #2563EB;
    }
    .stTabs [data-baseweb="tab-highlight"] { background-color: #2563EB !important; height: 3px !important; }
    .stTabs [data-baseweb="tab-border"] { display: none; }

    /* Ô màu trong chú giải */
    .sw {
        display: inline-block; width: 10px; height: 10px; border-radius: 3px;
        margin-right: 6px; vertical-align: -1px;
    }

    /* Container trắng cho bảng & biểu đồ */
    div[data-testid="stVerticalBlockBorderWrapper"] {
        background-color: #FFFFFF;
        border-radius: 12px !important;
        border: 1px solid #E2E8F0 !important;
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
        padding: 12px 14px !important;
    }

    /* Tiêu đề khối */
    div[data-testid="stVerticalBlockBorderWrapper"] h4 {
        font-size: 16px !important;
        font-weight: 800 !important;
        color: #0F172A;
        padding: 0 0 0 10px !important;
        margin-bottom: 8px;
        border-left: 4px solid #2563EB;
        line-height: 1.25;
    }

    /* Tiêu đề cột bảng xuống dòng gọn gàng */
    [data-testid="stDataFrame"] th {
        white-space: normal !important;
        word-wrap: break-word !important;
        line-height: 1.2 !important;
    }

    /* Tabs cuộn ngang khi màn hình hẹp */
    .stTabs [data-baseweb="tab-list"] {
        overflow-x: auto;
        flex-wrap: nowrap;
        scrollbar-width: none;
    }
    .stTabs [data-baseweb="tab-list"]::-webkit-scrollbar { display: none; }
    .stTabs [data-baseweb="tab"] { white-space: nowrap; }

    /* Thẻ đánh dấu hàng KPI (ẩn) */
    div[data-testid="stElementContainer"]:has(.kpi-row-marker) { display: none; }

    /* Thẻ dạng card (chế độ xem di động) */
    .item-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-left: 5px solid var(--tone, #94A3B8);
        border-radius: 12px;
        padding: 12px 14px;
        margin-bottom: 10px;
        box-shadow: 0 1px 4px rgba(15, 23, 42, 0.05);
    }
    .item-card-top {
        display: flex;
        justify-content: space-between;
        align-items: flex-start;
        gap: 8px;
    }
    .item-name { font-size: 14px; font-weight: 700; color: #0F172A; line-height: 1.3; }
    .item-meta { font-size: 11.5px; color: #64748B; margin-top: 2px; }
    .item-pct {
        font-size: 13px; font-weight: 800; color: #0F172A;
        background: var(--tone-bg, #E5E7EB);
        padding: 3px 9px; border-radius: 999px; white-space: nowrap;
    }
    .item-bar {
        height: 7px; background: #E2E8F0; border-radius: 999px;
        margin: 10px 0 8px 0; overflow: hidden;
    }
    .item-bar > span {
        display: block; height: 100%;
        background: var(--tone, #2563EB); border-radius: 999px;
    }
    .item-grid {
        display: grid;
        grid-template-columns: repeat(3, 1fr);
        gap: 6px;
        text-align: center;
    }
    .item-grid div { background: #F8FAFC; border-radius: 8px; padding: 6px 4px; }
    .item-grid b { display: block; font-size: 14px; color: #0F172A; }
    .item-grid small { font-size: 10px; color: #64748B; text-transform: uppercase; letter-spacing: 0.3px; }

    /* ===== TABLET (<= 992px) ===== */
    @media (max-width: 992px) {
        .dashboard-title { font-size: 21px; }
        .kpi-value { font-size: 21px; }
    }

    /* ===== ĐIỆN THOẠI (<= 768px) ===== */
    @media (max-width: 768px) {
        .block-container {
            padding: 0.8rem 0.7rem 1.5rem 0.7rem !important;
        }
        .dashboard-header {
            padding: 14px 16px;
            border-radius: 12px;
            margin-bottom: 12px;
        }
        .dashboard-title { font-size: 17px; line-height: 1.25; }
        .dashboard-subtitle { font-size: 12px; }
        .period-badge { font-size: 11.5px; padding: 6px 11px; }

        /* Lưới KPI: 2 thẻ trên 1 hàng thay vì xếp dọc từng thẻ */
        div[data-testid="stElementContainer"]:has(.kpi-row-marker) + div[data-testid="stHorizontalBlock"] {
            flex-wrap: wrap !important;
            gap: 0.55rem !important;
        }
        div[data-testid="stElementContainer"]:has(.kpi-row-marker) + div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"],
        div[data-testid="stElementContainer"]:has(.kpi-row-marker) + div[data-testid="stHorizontalBlock"] > div[data-testid="column"] {
            flex: 1 1 calc(50% - 0.55rem) !important;
            min-width: calc(50% - 0.55rem) !important;
            width: calc(50% - 0.55rem) !important;
        }
        .kpi-card { padding: 10px 11px; border-radius: 10px; }
        .kpi-label { font-size: 10px; letter-spacing: 0.2px; }
        .kpi-icon { width: 24px; height: 24px; font-size: 13px; }
        .kpi-value { font-size: 18px; }
        .kpi-unit { font-size: 11px; }
        .kpi-sub { font-size: 10.5px; }
        .section-kicker { font-size: 11px; }

        .stTabs [data-baseweb="tab"] { padding: 7px 12px; font-size: 13px; }
        div[data-testid="stVerticalBlockBorderWrapper"] {
            padding: 8px 8px !important;
        }
        h4 { font-size: 16px !important; }

        /* Nút tải xuống full-width cho dễ chạm */
        .stDownloadButton button { width: 100%; }
    }

    /* Điện thoại rất nhỏ (<= 380px): 1 thẻ / hàng */
    @media (max-width: 380px) {
        div[data-testid="stElementContainer"]:has(.kpi-row-marker) + div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"],
        div[data-testid="stElementContainer"]:has(.kpi-row-marker) + div[data-testid="stHorizontalBlock"] > div[data-testid="column"] {
            flex: 1 1 100% !important;
            min-width: 100% !important;
        }
    }
    </style>
    """,
    unsafe_allow_html=True,
)


CHART_COLORS = [
    "#1E3A8A", "#2563EB", "#38BDF8", "#14B8A6",
    "#F59E0B", "#8B5CF6", "#EC4899", "#64748B",
]
MONTH_COLORS = {"NOV": "#BFDBFE", "DEC": "#60A5FA", "JAN": "#2563EB", "FEB": "#1E3A8A"}


def style_fig(fig, height=360, legend_bottom=True):
    """Định dạng thống nhất cho mọi biểu đồ."""
    fig.update_layout(
        height=height,
        margin=dict(t=16, b=12, l=8, r=8),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Inter, Segoe UI, Roboto, sans-serif", size=12.5, color="#334155"),
        hoverlabel=dict(bgcolor="#0F172A", font=dict(color="#FFFFFF", size=12.5), bordercolor="#0F172A"),
        colorway=CHART_COLORS,
    )
    if legend_bottom:
        fig.update_layout(
            legend=dict(
                orientation="h", y=-0.12, x=0.5, xanchor="center",
                font=dict(size=12), bgcolor="rgba(0,0,0,0)",
            )
        )
    return fig


PLOT_CONFIG = {"displayModeBar": False}


def kpi_row_marker():
    """Đánh dấu hàng KPI kế tiếp để CSS xếp 2 thẻ / hàng trên điện thoại."""
    st.markdown('<span class="kpi-row-marker"></span>', unsafe_allow_html=True)


def render_item_cards(df, max_cards=60):
    """Hiển thị danh sách mã hàng dạng thẻ (thân thiện với điện thoại)."""
    if df.empty:
        st.info("Không có mã hàng nào phù hợp bộ lọc.")
        return
    shown = df.head(max_cards)
    html_parts = []
    for _, r in shown.iterrows():
        pct_str = str(r["Tỷ lệ %"]).strip()
        if pct_str == "-":
            tone, tone_bg, width = "#94A3B8", "#E5E7EB", 0
        else:
            try:
                pv = float(pct_str.replace("%", ""))
            except ValueError:
                pv = 0.0
            width = min(max(pv, 0), 100)
            if pv > 100:
                tone, tone_bg = "#0EA5E9", "#E0F2FE"
            else:
                tone, tone_bg = "#EC4899", "#FCE7F3"
        html_parts.append(
            f'<div class="item-card" style="--tone:{tone}; --tone-bg:{tone_bg};">'
            f'<div class="item-card-top"><div>'
            f'<div class="item-name">{html.escape(str(r["TÊN HÀNG"]))}</div>'
            f'<div class="item-meta">{html.escape(str(r["MÃ ERP"]))} • {html.escape(str(r["MÀU SẮC"]))}</div>'
            f'</div><div class="item-pct">{pct_str}</div></div>'
            f'<div class="item-bar"><span style="width:{width}%;"></span></div>'
            f'<div class="item-grid">'
            f'<div><b>{int(r["ODER CẦN XUẤT"]):,}</b><small>Cần xuất</small></div>'
            f'<div><b>{int(r["THỰC XUẤT"]):,}</b><small>Thực xuất</small></div>'
            f'<div><b>{int(r["REMAIN"]):,}</b><small>Remain</small></div>'
            f'</div></div>'
        )
    st.markdown("".join(html_parts), unsafe_allow_html=True)
    if len(df) > max_cards:
        st.caption(f"Hiển thị {max_cards}/{len(df)} mã đầu tiên. Dùng bộ lọc hoặc chuyển sang chế độ Bảng để xem đầy đủ.")


def render_kpi_card(label, value, unit="", accent="#2563EB", icon="", icon_bg="#EFF6FF", sub=""):
    sub_html = f'<div class="kpi-sub">{sub}</div>' if sub else ""
    unit_html = f'<span class="kpi-unit">{unit}</span>' if unit else ""
    st.markdown(
        f"""
        <div class="kpi-card" style="--accent: {accent}; --icon-bg: {icon_bg};">
            <div class="kpi-header">
                <span class="kpi-label">{label}</span>
            </div>
            <div class="kpi-value">{value}{unit_html}</div>
            {sub_html}
        </div>
        """,
        unsafe_allow_html=True,
    )


MONTH_CONFIG = {
    "NOV (11/2026)": {"code": "NOV", "year": 2026, "month": 11},
    "DEC (12/2026)": {"code": "DEC", "year": 2026, "month": 12},
    "JAN (01/2027)": {"code": "JAN", "year": 2027, "month": 1},
    "FEB (02/2027)": {"code": "FEB", "year": 2027, "month": 2},
}
MONTH_ORDER = ["NOV", "DEC", "JAN", "FEB"]

# Các ngày nghỉ lễ chính thức theo Luật Lao động Việt Nam (2026 - 2027)
VN_HOLIDAYS = {
    date(2026, 1, 1),
    date(2026, 4, 26),  # Giỗ Tổ Hùng Vương 2026
    date(2026, 4, 30),
    date(2026, 5, 1),
    date(2026, 9, 2),
    date(2026, 9, 3),
    date(2027, 1, 1),   # Tết Dương lịch 2027
    # Tết Nguyên Đán 2027 (Mùng 1 là 06/02/2027 - 5 ngày nghỉ theo luật)
    date(2027, 2, 5),
    date(2027, 2, 6),
    date(2027, 2, 7),
    date(2027, 2, 8),
    date(2027, 2, 9),
    date(2027, 4, 16),  # Giỗ Tổ Hùng Vương 2027
    date(2027, 4, 30),
    date(2027, 5, 1),
    date(2027, 9, 2),
}


def count_remaining_working_days(year: int, month: int, ref_date: date = None) -> int:
    """Đếm số ngày làm việc từ ngày hiện tại đến hết tháng báo cáo (trừ Chủ Nhật và ngày lễ VN).
    Nếu ngày hiện tại đã qua tháng báo cáo thì trả về 0.
    """
    if ref_date is None:
        ref_date = date.today()
    last_day = date(year, month, calendar.monthrange(year, month)[1])

    if ref_date > last_day:
        return 0

    working_days = 0
    cur = ref_date
    while cur <= last_day:
        if cur.weekday() != 6 and cur not in VN_HOLIDAYS:
            working_days += 1
        cur += timedelta(days=1)
    return working_days


GSHEET_CONFIG_FILE = "gsheet_link.txt"


def load_saved_gsheet_url() -> str:
    if os.path.exists(GSHEET_CONFIG_FILE):
        try:
            with open(GSHEET_CONFIG_FILE, "r", encoding="utf-8") as f:
                return f.read().strip()
        except Exception:
            return ""
    return ""


def save_gsheet_url(url: str):
    try:
        with open(GSHEET_CONFIG_FILE, "w", encoding="utf-8") as f:
            f.write(url.strip())
    except Exception:
        pass


def extract_gsheet_id(url: str):
    if not url:
        return None
    match = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", url.strip())
    if match:
        return match.group(1)
    # Trường hợp người dùng dán trực tiếp Spreadsheet ID
    if re.fullmatch(r"[a-zA-Z0-9-_]{20,}", url.strip()):
        return url.strip()
    return None


@st.cache_data(ttl=30, show_spinner=False)
def fetch_gsheet_bytes(sheet_id: str):
    """Tải toàn bộ Google Sheet dưới dạng file .xlsx (giữ nguyên tất cả các Sheet)."""
    export_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx"
    req = urllib.request.Request(
        export_url,
        headers={"User-Agent": "Mozilla/5.0"},
    )
    with urllib.request.urlopen(req, timeout=25) as resp:
        data_bytes = resp.read()
    # Kiểm tra xem Google có trả về trang đăng nhập HTML thay vì file xlsx không
    if data_bytes[:2] != b"PK":
        raise PermissionError(
            "Không thể đọc file từ Google Sheets. Vui lòng bật quyền chia sẻ "
            "'Bất kỳ ai có đường liên kết -> Người xem' cho file Google Sheets này."
        )
    fetched_time = datetime.now().strftime("%H:%M:%S %d/%m/%Y")
    data_hash = hashlib.md5(data_bytes).hexdigest()
    return data_bytes, fetched_time, data_hash


@st.cache_data
def get_sheet_names_from_bytes(file_bytes: bytes):
    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    return xls.sheet_names


@st.cache_data
def load_and_clean_data(file_bytes: bytes, sheet_name: str):
    raw_df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet_name, header=None)
    header_row2 = raw_df.iloc[2]
    data = raw_df.iloc[3:].copy()

    info_cols = {
        0: "ERP SW CODE",
        1: "New ERP Code",
        2: "Item Name",
        3: "Color",
        4: "Weight (kg/pcs)",
        5: "Fabric Weight",
        6: "Yarn",
        7: "REMAIN_INIT",
        8: "Order_NOV",
        9: "Order_DEC",
        10: "Order_JAN",
        11: "Order_FEB",
        12: "Export_NOV",
        13: "Export_DEC",
        14: "Export_JAN",
        15: "Export_FEB",
    }

    df_info = data.iloc[:, :16].rename(columns=info_cols)
    df_info["Item Name"] = df_info["Item Name"].ffill()

    valid_mask = df_info["ERP SW CODE"].notna() | df_info["New ERP Code"].notna()
    df_info = df_info[valid_mask].reset_index(drop=True)

    # Tự động tìm cột "QUY TRÌNH ĐẶC BIỆT" / "QUY TRÌNH ĐẶT BIỆT" ở bất kỳ vị trí cột nào
    special_col_idx = None
    for col_i in range(raw_df.shape[1]):
        for r_i in range(min(3, raw_df.shape[0])):
            val = str(raw_df.iloc[r_i, col_i]).strip().upper()
            if "QUY TRÌNH" in val or "QUY TRINH" in val:
                special_col_idx = col_i
                break
        if special_col_idx is not None:
            break

    if special_col_idx is not None:
        df_info["QUY TRÌNH ĐẶC BIỆT"] = (
            data.loc[valid_mask].iloc[:, special_col_idx]
            .fillna("")
            .astype(str)
            .str.strip()
            .reset_index(drop=True)
        )
        has_special_col = True
    else:
        df_info["QUY TRÌNH ĐẶC BIỆT"] = ""
        has_special_col = False

    num_cols = [
        "Weight (kg/pcs)", "Fabric Weight", "REMAIN_INIT",
        "Order_NOV", "Order_DEC", "Order_JAN", "Order_FEB",
        "Export_NOV", "Export_DEC", "Export_JAN", "Export_FEB",
    ]
    for col in num_cols:
        df_info[col] = pd.to_numeric(df_info[col], errors="coerce").fillna(0)

    df_info["ERP SW CODE"] = (
        df_info["ERP SW CODE"].astype(str).str.replace(".0", "", regex=False)
    )
    df_info["New ERP Code"] = df_info["New ERP Code"].astype(str)
    df_info["Item Name"] = df_info["Item Name"].fillna("N/A").astype(str)
    df_info["Color"] = df_info["Color"].fillna("N/A").astype(str)
    df_info["Yarn"] = (
        df_info["Yarn"].fillna("N/A").astype(str).str.strip().str.upper()
    )

    date_data = data.loc[valid_mask].iloc[:, 16:].reset_index(drop=True)
    date_headers = header_row2.iloc[16:]

    daily_dict = {}
    for idx, col_val in enumerate(date_headers):
        parsed_date = pd.to_datetime(col_val, errors="coerce")
        if pd.notna(parsed_date):
            date_str = parsed_date.strftime("%Y-%m-%d")
            col_num = pd.to_numeric(date_data.iloc[:, idx], errors="coerce").fillna(0)
            if date_str in daily_dict:
                daily_dict[date_str] += col_num
            else:
                daily_dict[date_str] = col_num

    df_daily = pd.DataFrame(daily_dict)
    df_daily = df_daily.reindex(sorted(df_daily.columns), axis=1)

    return df_info, df_daily, has_special_col


def compute_monthly_metrics(df_info, df_daily, m_code, selected_date_cols=None):
    """Tính toán đồng bộ:
    - ODER REMAIN THÁNG TRƯỚC: lũy kế từ REMAIN + Order tháng trước - Thực xuất tháng trước
    - ODER CẦN XUẤT = ODER THÁNG NÀY + ODER REMAIN THÁNG TRƯỚC
    - REMAIN = ODER CẦN XUẤT - THỰC XUẤT
    - Tỷ lệ % = 1 - (REMAIN / ODER THÁNG NÀY):
        + Nếu ODER THÁNG NÀY == 0 hoặc giá trị <= 0 -> hiển thị "-"
        + Nếu giá trị > 0 -> hiển thị dạng %
    """
    df_calc = df_info.copy()
    prev_balance = df_calc["REMAIN_INIT"].copy()

    target_idx = MONTH_ORDER.index(m_code)
    for prev_m in MONTH_ORDER[:target_idx]:
        prev_balance = (
            prev_balance
            + df_calc[f"Order_{prev_m}"]
            - df_calc[f"Export_{prev_m}"]
        )

    df_calc["MÃ ERP"] = df_calc["ERP SW CODE"]
    df_calc["TÊN HÀNG"] = df_calc["Item Name"]
    df_calc["MÀU SẮC"] = df_calc["Color"]
    df_calc["ODER REMAIN THÁNG TRƯỚC"] = prev_balance
    df_calc["ODER THÁNG NÀY"] = df_calc[f"Order_{m_code}"]
    df_calc["ODER CẦN XUẤT"] = (
        df_calc["ODER THÁNG NÀY"] + df_calc["ODER REMAIN THÁNG TRƯỚC"]
    )

    if selected_date_cols is not None and len(selected_date_cols) > 0:
        df_calc["THỰC XUẤT"] = df_daily[selected_date_cols].sum(axis=1)
    else:
        df_calc["THỰC XUẤT"] = df_calc[f"Export_{m_code}"]

    df_calc["REMAIN"] = df_calc["ODER CẦN XUẤT"] - df_calc["THỰC XUẤT"]

    def calc_pct_num(row):
        ord_m = row["ODER THÁNG NÀY"]
        rem = row["REMAIN"]
        if ord_m == 0:
            return None
        val = (1.0 - (rem / ord_m)) * 100.0
        return round(val, 1)

    df_calc["PCT_NUM"] = df_calc.apply(calc_pct_num, axis=1)
    df_calc["Tỷ lệ %"] = df_calc["PCT_NUM"].apply(
        lambda v: f"{v:.1f}%" if (pd.notna(v) and v > 0) else "-"
    )
    return df_calc


def style_export_row(row):
    """Tô màu dòng theo Tỷ lệ % hiển thị và làm nổi bật dòng TỔNG CỘNG."""
    if row["MÃ ERP"] == "TỔNG CỘNG":
        bg = "background-color: #FEF3C7; color: #111827; font-weight: bold;"
        return [bg] * len(row)

    pct_str = str(row["Tỷ lệ %"]).strip()
    if pct_str == "-":
        bg = "background-color: #E5E7EB; color: #111827;"
    else:
        try:
            pct_val = float(pct_str.replace("%", ""))
            if pct_val <= 100:
                bg = "background-color: #FCE7F3; color: #111827;"
            else:
                bg = "background-color: #E0F2FE; color: #111827;"
        except ValueError:
            bg = "background-color: #E5E7EB; color: #111827;"
    return [bg] * len(row)


# --- SIDEBAR: NGUỒN DỮ LIỆU (GOOGLE SHEETS TỰ ĐỘNG / EXCEL) ---
st.sidebar.header("Nguồn dữ liệu")
data_source = st.sidebar.radio(
    "Chọn nguồn dữ liệu",
    ["Google Sheets (Tự động cập nhật)", "Tải file Excel (.xlsx)"],
    index=0,
    label_visibility="collapsed",
)

file_bytes = None
last_updated_str = ""
active_sheet_id = None
auto_refresh_sec = 0

if data_source.startswith("Google"):
    default_url = load_saved_gsheet_url()
    gsheet_url = st.sidebar.text_input(
        "Link Google Sheets",
        value=default_url,
        placeholder="https://docs.google.com/spreadsheets/d/...",
        help="Mở Google Sheets → Chia sẻ → 'Bất kỳ ai có đường liên kết' (Người xem) rồi dán link vào đây.",
    )

    c_save, c_refresh = st.sidebar.columns(2)
    if c_save.button("Lưu link", use_container_width=True):
        if gsheet_url.strip():
            save_gsheet_url(gsheet_url.strip())
            st.sidebar.success("Đã lưu link mặc định!")
    if c_refresh.button("Làm mới ngay", use_container_width=True):
        fetch_gsheet_bytes.clear()
        st.rerun()

    auto_opt = st.sidebar.selectbox(
        "Tự động kiểm tra file gốc đổi",
        ["Mỗi 30 giây", "Mỗi 1 phút", "Mỗi 5 phút", "Tắt (chỉ làm mới thủ công)"],
        index=1,
    )
    auto_map = {
        "Mỗi 30 giây": 30,
        "Mỗi 1 phút": 60,
        "Mỗi 5 phút": 300,
        "Tắt (chỉ làm mới thủ công)": 0,
    }
    auto_refresh_sec = auto_map[auto_opt]

    if gsheet_url.strip():
        active_sheet_id = extract_gsheet_id(gsheet_url)
        if active_sheet_id:
            if gsheet_url.strip() != default_url:
                save_gsheet_url(gsheet_url.strip())
            try:
                with st.spinner("Đang đồng bộ dữ liệu từ Google Sheets..."):
                    file_bytes, last_updated_str, current_hash = fetch_gsheet_bytes(active_sheet_id)
                st.session_state["last_gsheet_hash"] = current_hash
                st.sidebar.caption(f"Đã kết nối Google Sheets • Cập nhật: **{last_updated_str}**")
            except PermissionError as pe:
                st.sidebar.error(str(pe))
            except urllib.error.HTTPError as he:
                st.sidebar.error(
                    f"Lỗi truy cập Google Sheets (HTTP {he.code}). "
                    "Hãy kiểm tra lại link và bật quyền chia sẻ 'Bất kỳ ai có đường liên kết -> Người xem'."
                )
            except Exception as ex:
                st.sidebar.error(f"Không thể tải dữ liệu từ Google Sheets: {ex}")
        else:
            st.sidebar.warning("Link Google Sheets chưa đúng định dạng.")
else:
    uploaded_file = st.sidebar.file_uploader("Chọn file Excel (.xlsx)", type=["xlsx"])
    if uploaded_file is not None:
        file_bytes = uploaded_file.getvalue()
        last_updated_str = datetime.now().strftime("%H:%M:%S %d/%m/%Y")

# Tự động kiểm tra ngầm sự thay đổi của Google Sheets gốc và cập nhật ngay khi có thay đổi
if active_sheet_id and auto_refresh_sec > 0 and hasattr(st, "fragment"):
    @st.fragment(run_every=auto_refresh_sec)
    def _watch_gsheet_changes():
        try:
            fetch_gsheet_bytes.clear()
            _, _, new_hash = fetch_gsheet_bytes(active_sheet_id)
            if (
                "last_gsheet_hash" in st.session_state
                and new_hash != st.session_state["last_gsheet_hash"]
            ):
                st.session_state["last_gsheet_hash"] = new_hash
                st.rerun()
        except Exception:
            pass

    _watch_gsheet_changes()

if file_bytes is not None:
    sheet_names = get_sheet_names_from_bytes(file_bytes)
    selected_sheet = st.sidebar.selectbox("Chọn Sheet", sheet_names)

    df_info, df_daily, has_special_col = load_and_clean_data(file_bytes, selected_sheet)

    # --- SIDEBAR: CHỌN THÁNG & NGÀY BÁO CÁO ---
    st.sidebar.header("Kỳ báo cáo")
    month_labels = list(MONTH_CONFIG.keys())
    today_dt = date.today()
    default_month_idx = 0
    for idx_m, lbl_m in enumerate(month_labels):
        cfg_m = MONTH_CONFIG[lbl_m]
        if cfg_m["year"] == today_dt.year and cfg_m["month"] == today_dt.month:
            default_month_idx = idx_m
            break

    selected_month_label = st.sidebar.selectbox(
        "Chọn tháng cần báo cáo", month_labels, index=default_month_idx
    )
    m_cfg = MONTH_CONFIG[selected_month_label]
    m_code = m_cfg["code"]
    m_year = m_cfg["year"]
    m_num = m_cfg["month"]

    month_date_cols = [
        col for col in df_daily.columns
        if pd.to_datetime(col).year == m_year
        and pd.to_datetime(col).month == m_num
    ]

    if month_date_cols:
        month_dates = [pd.to_datetime(d).date() for d in month_date_cols]
        min_d, max_d = min(month_dates), max(month_dates)

        start_d = st.sidebar.date_input(
            "Từ ngày", value=min_d, min_value=min_d, max_value=max_d
        )
        end_d = st.sidebar.date_input(
            "Đến ngày", value=max_d, min_value=min_d, max_value=max_d
        )
        if start_d > end_d:
            start_d, end_d = end_d, start_d

        selected_date_cols = [
            col for col in month_date_cols
            if start_d <= pd.to_datetime(col).date() <= end_d
        ]
    else:
        start_d, end_d = None, None
        selected_date_cols = []
        st.sidebar.info(f"Chưa có dữ liệu xuất theo ngày trong tháng {m_code}.")

    # Tính dữ liệu cho tháng đang chọn
    df_calc = compute_monthly_metrics(df_info, df_daily, m_code, selected_date_cols)

    # --- SIDEBAR: BỘ LỌC SẢN PHẨM ---
    st.sidebar.header("Bộ lọc sản phẩm")
    items = sorted(df_calc["TÊN HÀNG"].dropna().unique())
    selected_items = st.sidebar.multiselect(
        "Tên sản phẩm (chọn nhiều)",
        items,
        placeholder="Chọn một hoặc nhiều sản phẩm...",
    )

    colors = sorted(df_calc["MÀU SẮC"].dropna().unique())
    selected_colors = st.sidebar.multiselect(
        "Màu sắc (chọn nhiều)",
        colors,
        placeholder="Chọn một hoặc nhiều màu...",
    )

    st.sidebar.markdown("**Lọc Tỷ lệ % (Từ → Đến)**")
    valid_pcts = df_calc["PCT_NUM"].dropna()
    pos_pcts = valid_pcts[valid_pcts > 0]
    max_pct_data = float(max(100.0, pos_pcts.max())) if not pos_pcts.empty else 100.0
    c_from, c_to = st.sidebar.columns(2)
    pct_from = c_from.number_input(
        "Từ (%)", min_value=0.0, max_value=max_pct_data, value=0.0, step=5.0
    )
    pct_to = c_to.number_input(
        "Đến (%)", min_value=0.0, max_value=max_pct_data, value=max_pct_data, step=5.0
    )
    if pct_from > pct_to:
        pct_from, pct_to = pct_to, pct_from
    include_dash_pct = st.sidebar.checkbox("Bao gồm dòng Tỷ lệ '-'", value=True)

    st.sidebar.markdown("**Lọc ODER CẦN XUẤT**")
    need_filter_mode = st.sidebar.selectbox(
        "Điều kiện Order cần xuất",
        [
            "Tất cả",
            "Cần xuất (> 0)",
            "Không cần xuất / Đã dư (<= 0)",
            "Lọc theo khoảng (Từ → Đến)",
        ],
        label_visibility="collapsed",
    )

    need_min_data = int(df_calc["ODER CẦN XUẤT"].min())
    need_max_data = int(df_calc["ODER CẦN XUẤT"].max())
    need_from, need_to = need_min_data, need_max_data
    if need_filter_mode == "Lọc theo khoảng (Từ → Đến)":
        nc1, nc2 = st.sidebar.columns(2)
        need_from = nc1.number_input("Từ (pcs)", value=0, step=100)
        need_to = nc2.number_input("Đến (pcs)", value=max(need_max_data, 0), step=100)
        if need_from > need_to:
            need_from, need_to = need_to, need_from

    # Áp dụng bộ lọc cho Báo cáo Xuất hàng
    mask = pd.Series(True, index=df_calc.index)
    if selected_items:
        mask &= df_calc["TÊN HÀNG"].isin(selected_items)
    if selected_colors:
        mask &= df_calc["MÀU SẮC"].isin(selected_colors)

    is_pos_pct = df_calc["PCT_NUM"].notna() & (df_calc["PCT_NUM"] > 0)
    in_pct_range = is_pos_pct & (df_calc["PCT_NUM"] >= pct_from) & (df_calc["PCT_NUM"] <= pct_to)
    if include_dash_pct:
        mask &= in_pct_range | (~is_pos_pct)
    else:
        mask &= in_pct_range

    if need_filter_mode == "Cần xuất (> 0)":
        mask &= df_calc["ODER CẦN XUẤT"] > 0
    elif need_filter_mode == "Không cần xuất / Đã dư (<= 0)":
        mask &= df_calc["ODER CẦN XUẤT"] <= 0
    elif need_filter_mode == "Lọc theo khoảng (Từ → Đến)":
        mask &= (df_calc["ODER CẦN XUẤT"] >= need_from) & (
            df_calc["ODER CẦN XUẤT"] <= need_to
        )

    df_view = df_calc[mask].copy().reset_index(drop=True)

    period_text = (
        f"{start_d.strftime('%d/%m/%Y')} → {end_d.strftime('%d/%m/%Y')}"
        if start_d and end_d
        else f"Tháng {m_code}"
    )

    # =========================================================================
    # HEADER BANNER CHÍNH
    # =========================================================================
    st.markdown(
        f"""
        <div class="dashboard-header">
            <div>
                <div class="dashboard-title">BÁO CÁO XUẤT HÀNG & SỬ DỤNG SỢI KOREA</div>
                <div class="dashboard-subtitle">Hệ thống theo dõi tiến độ xuất hàng, tồn dư container & định mức sợi theo tháng</div>
            </div>
            <div class="period-badge">Kỳ báo cáo: {selected_month_label} &nbsp;|&nbsp; {period_text}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # =========================================================================
    # TABS CHUYỂN ĐỔI GIỮA 2 BÁO CÁO
    # =========================================================================
    tab_export, tab_yarn = st.tabs([
        "BÁO CÁO XUẤT HÀNG",
        "BÁO CÁO TÌNH HÌNH SỬ DỤNG SỢI",
    ])

    # =========================================================================
    # TAB 1: BÁO CÁO XUẤT HÀNG
    # =========================================================================
    with tab_export:
        total_order_m = df_view["ODER THÁNG NÀY"].sum()
        total_need = df_view["ODER CẦN XUẤT"].sum()
        total_exp = df_view["THỰC XUẤT"].sum()
        total_rem = df_view["REMAIN"].sum()
        if total_order_m != 0:
            raw_total_pct = round((1.0 - (total_rem / total_order_m)) * 100.0, 1)
            total_pct_str = f"{raw_total_pct:.1f}%" if raw_total_pct > 0 else "-"
        else:
            total_pct_str = "-"
        total_missing = max(total_rem, 0)

        # Tính 3 chỉ số ODER REMAIN (> 0)
        df_rem_pos = df_view[df_view["REMAIN"] > 0]
        order_remain_qty = df_rem_pos["REMAIN"].sum()
        order_remain_kg = (df_rem_pos["REMAIN"] * df_rem_pos["Weight (kg/pcs)"]).sum()
        cont_remain = order_remain_kg / 6000.0

        top_left, top_right = st.columns([2.35, 1.15], gap="medium")

        with top_left:
            st.markdown(
                f'<div class="section-kicker">Tổng quan tiến độ xuất hàng — Tháng {m_code}</div>',
                unsafe_allow_html=True,
            )
            kpi_row_marker()
            k1, k2, k3, k4 = st.columns(4, gap="small")
            with k1:
                render_kpi_card(
                    "ODER CẦN XUẤT",
                    f"{int(total_need):,}",
                    "pcs",
                    accent="#2563EB",
                    icon="",
                    icon_bg="#EFF6FF",
                    sub=f"Order gốc: {int(total_order_m):,} pcs",
                )
            with k2:
                render_kpi_card(
                    "THỰC XUẤT",
                    f"{int(total_exp):,}",
                    "pcs",
                    accent="#10B981",
                    icon="",
                    icon_bg="#ECFDF5",
                    sub=f"Kỳ {period_text}",
                )
            with k3:
                render_kpi_card(
                    "REMAIN TỔNG",
                    f"{int(total_rem):,}",
                    "pcs",
                    accent="#F59E0B",
                    icon="",
                    icon_bg="#FFFBEB",
                    sub="Cần xuất - Thực xuất",
                )
            with k4:
                render_kpi_card(
                    "TỶ LỆ HOÀN THÀNH",
                    total_pct_str,
                    "",
                    accent="#8B5CF6",
                    icon="",
                    icon_bg="#F5F3FF",
                    sub="1 - (Remain / Order tháng)",
                )

            st.markdown("<div style='height:14px;'></div>", unsafe_allow_html=True)
            st.markdown(
                f'<div class="section-kicker">Phân tích tồn dư cần xuất thêm (REMAIN &gt; 0) — Tháng {m_code}</div>',
                unsafe_allow_html=True,
            )
            kpi_row_marker()
            r1, r2, r3 = st.columns(3, gap="small")
            with r1:
                render_kpi_card(
                    f"ODER REMAIN {m_code}",
                    f"{int(order_remain_qty):,}",
                    "pcs",
                    accent="#EF4444",
                    icon="",
                    icon_bg="#FEF2F2",
                    sub=f"Tổng {len(df_rem_pos)} mã còn thiếu",
                )
            with r2:
                render_kpi_card(
                    f"KHỐI LƯỢNG ODER REMAIN {m_code}",
                    f"{order_remain_kg:,.1f}",
                    "kg",
                    accent="#0EA5E9",
                    icon="",
                    icon_bg="#F0F9FF",
                    sub="Quy đổi theo Weight (kg/pcs)",
                )
            with r3:
                render_kpi_card(
                    "SỐ LƯỢNG CONT REMAIN",
                    f"{cont_remain:,.2f}",
                    "cont",
                    accent="#14B8A6",
                    icon="",
                    icon_bg="#F0FDFA",
                    sub="Định mức 6,000 kg / cont",
                )

        with top_right:
            with st.container(border=True):
                st.markdown(
                    '<div class="section-kicker" style="margin-top:0;">Biểu đồ tổng tiến độ</div>',
                    unsafe_allow_html=True,
                )
                if total_exp > 0 or total_missing > 0:
                    done_ratio = (
                        round((total_exp / (total_exp + total_missing)) * 100, 1)
                        if (total_exp + total_missing) > 0
                        else 0.0
                    )
                    total_pie_df = pd.DataFrame({
                        "Trạng thái": ["Thực xuất", "Còn thiếu"],
                        "Số lượng": [total_exp, total_missing],
                    })
                    fig_total_pie = px.pie(
                        total_pie_df,
                        names="Trạng thái",
                        values="Số lượng",
                        hole=0.74,
                        color="Trạng thái",
                        color_discrete_map={"Thực xuất": "#2563EB", "Còn thiếu": "#E2E8F0"},
                    )
                    fig_total_pie.update_traces(
                        textinfo="none",
                        sort=False,
                        direction="clockwise",
                        marker=dict(line=dict(color="#FFFFFF", width=3)),
                        hovertemplate="<b>%{label}</b><br>%{value:,.0f} pcs<br>%{percent}<extra></extra>",
                    )
                    style_fig(fig_total_pie, height=250)
                    fig_total_pie.update_layout(
                        margin=dict(t=6, b=6, l=6, r=6),
                        legend=dict(orientation="h", y=-0.04, x=0.5, xanchor="center", font=dict(size=12)),
                        annotations=[
                            dict(
                                text=f"<b>{done_ratio}%</b>",
                                x=0.5, y=0.54, font=dict(size=30, color="#0F172A"),
                                showarrow=False,
                            ),
                            dict(
                                text="ĐÃ XUẤT / CẦN XUẤT",
                                x=0.5, y=0.40, font=dict(size=10.5, color="#64748B"),
                                showarrow=False,
                            ),
                        ],
                    )
                    st.plotly_chart(
                        fig_total_pie,
                        use_container_width=True,
                        config=PLOT_CONFIG,
                    )
                else:
                    st.info("Chưa có số liệu để vẽ biểu đồ tổng.")

        st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)

        col_table, col_summary = st.columns([2.55, 1.05], gap="medium")

        with col_table:
            with st.container(border=True):
                st.markdown("#### Bảng tiến độ xuất hàng")

                table_filter_mode = st.radio(
                    "Chế độ hiển thị dữ liệu:",
                    ["ODER REMAIN (REMAIN > 0)", "ODER OVER (REMAIN < 0)", "ALL DATA"],
                    index=2,
                    horizontal=True,
                    label_visibility="collapsed",
                )

                view_mode = st.radio(
                    "Kiểu hiển thị:",
                    ["Bảng", "Thẻ"],
                    index=0,
                    horizontal=True,
                    label_visibility="collapsed",
                    key="table_view_mode",
                )
                card_mode = view_mode == "Thẻ"

                st.markdown(
                    """
                    <div style="display:flex; gap:10px; font-size:12px; margin-bottom:10px; flex-wrap:wrap;">
                        <span style="background:#E5E7EB; color:#111827; padding:3px 9px; border-radius:6px; font-weight:500;"><i class="sw" style="background:#CBD5E1"></i>Xám nhạt: Tỷ lệ '-' (≤ 0% hoặc Order=0)</span>
                        <span style="background:#FCE7F3; color:#111827; padding:3px 9px; border-radius:6px; font-weight:500;"><i class="sw" style="background:#F9A8D4"></i>Hồng nhạt: 0% &lt; Tỷ lệ % ≤ 100%</span>
                        <span style="background:#E0F2FE; color:#111827; padding:3px 9px; border-radius:6px; font-weight:500;"><i class="sw" style="background:#7DD3FC"></i>Xanh da trời nhạt: Tỷ lệ % &gt; 100%</span>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

                display_cols = [
                    "MÃ ERP",
                    "TÊN HÀNG",
                    "MÀU SẮC",
                    "ODER REMAIN THÁNG TRƯỚC",
                    "ODER THÁNG NÀY",
                    "ODER CẦN XUẤT",
                    "THỰC XUẤT",
                    "REMAIN",
                    "Tỷ lệ %",
                ]

                if table_filter_mode.startswith("ODER REMAIN"):
                    df_table_source = df_view[df_view["REMAIN"] > 0].copy().reset_index(drop=True)
                elif table_filter_mode.startswith("ODER OVER"):
                    df_table_source = df_view[df_view["REMAIN"] < 0].copy().reset_index(drop=True)
                else:
                    df_table_source = df_view.copy().reset_index(drop=True)

                table_df = df_table_source[display_cols].copy()

                # Tính dòng TỔNG CỘNG
                sum_prev = table_df["ODER REMAIN THÁNG TRƯỚC"].sum()
                sum_order = table_df["ODER THÁNG NÀY"].sum()
                sum_need = table_df["ODER CẦN XUẤT"].sum()
                sum_exp = table_df["THỰC XUẤT"].sum()
                sum_rem = table_df["REMAIN"].sum()
                if sum_order != 0:
                    sum_pct_val = round((1.0 - (sum_rem / sum_order)) * 100.0, 1)
                    sum_pct_str = f"{sum_pct_val:.1f}%" if sum_pct_val > 0 else "-"
                else:
                    sum_pct_str = "-"

                total_table_row = pd.DataFrame([{
                    "MÃ ERP": "TỔNG CỘNG",
                    "TÊN HÀNG": f"({len(table_df)} mã)",
                    "MÀU SẮC": "",
                    "ODER REMAIN THÁNG TRƯỚC": sum_prev,
                    "ODER THÁNG NÀY": sum_order,
                    "ODER CẦN XUẤT": sum_need,
                    "THỰC XUẤT": sum_exp,
                    "REMAIN": sum_rem,
                    "Tỷ lệ %": sum_pct_str,
                }])

                table_df_with_total = pd.concat(
                    [table_df, total_table_row], ignore_index=True
                )
                styled_df = table_df_with_total.style.apply(style_export_row, axis=1)

                def _show_table(styled, **kwargs):
                    if card_mode:
                        render_item_cards(
                            df_table_source.sort_values("REMAIN", ascending=False)
                        )
                    else:
                        st.dataframe(styled, **kwargs)

                _show_table(
                    styled_df,
                    hide_index=True,
                    use_container_width=True,
                    height=500,
                    column_config={
                        "MÃ ERP": st.column_config.TextColumn("MÃ\nERP", width="small"),
                        "TÊN HÀNG": st.column_config.TextColumn("TÊN HÀNG", width="medium"),
                        "MÀU SẮC": st.column_config.TextColumn("MÀU\nSẮC", width="small"),
                        "ODER REMAIN THÁNG TRƯỚC": st.column_config.NumberColumn(
                            "ODER REMAIN\nTHÁNG TRƯỚC", format="%d", width="small"
                        ),
                        "ODER THÁNG NÀY": st.column_config.NumberColumn(
                            "ODER\nTHÁNG NÀY", format="%d", width="small"
                        ),
                        "ODER CẦN XUẤT": st.column_config.NumberColumn(
                            "ODER\nCẦN XUẤT", format="%d", width="small"
                        ),
                        "THỰC XUẤT": st.column_config.NumberColumn(
                            "THỰC\nXUẤT", format="%d", width="small"
                        ),
                        "REMAIN": st.column_config.NumberColumn(
                            "REMAIN", format="%d", width="small"
                        ),
                        "Tỷ lệ %": st.column_config.TextColumn(
                            "Tỷ lệ\n%", width="small"
                        ),
                    },
                )

                st.markdown(
                    f"""
                    <div style="background:#FEF3C7; color:#111827; padding:9px 14px; border-radius:8px; font-size:12.5px; font-weight:600; display:flex; justify-content:space-between; flex-wrap:wrap; gap:10px; border:1px solid #F59E0B; margin-top:6px;">
                        <span>TỔNG ({len(table_df)} mã)</span>
                        <span>Remain tháng trước: {int(sum_prev):,}</span>
                        <span>Order tháng này: {int(sum_order):,}</span>
                        <span>Order cần xuất: {int(sum_need):,}</span>
                        <span>Thực xuất: {int(sum_exp):,}</span>
                        <span>Remain: {int(sum_rem):,}</span>
                        <span>Tỷ lệ: {sum_pct_str}</span>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

        with col_summary:
            with st.container(border=True):
                st.markdown("#### Quy trình đặc biệt")

                rem_work_days = count_remaining_working_days(m_year, m_num)
                today_str = date.today().strftime("%d/%m/%Y")
                if rem_work_days > 0:
                    st.markdown(
                        f"""
                        <div style="background:#EFF6FF; color:#1E40AF; padding:7px 10px; border-radius:8px; font-size:12px; margin-bottom:10px; border:1px solid #BFDBFE;">
                            Từ <b>{today_str}</b> đến hết <b>{m_code}</b> (trừ CN & lễ): <b>{rem_work_days} ngày</b>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )
                else:
                    st.markdown(
                        f"""
                        <div style="background:#F1F5F9; color:#475569; padding:7px 10px; border-radius:8px; font-size:12px; margin-bottom:10px; border:1px solid #CBD5E1;">
                            Tháng <b>{m_code}</b> đã kết thúc (<b>0 ngày</b> còn lại)
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )

                if not has_special_col:
                    st.warning(
                        "Không tìm thấy cột **QUY TRÌNH ĐẶC BIỆT** trong file Excel."
                    )

                proc_series = df_table_source["QUY TRÌNH ĐẶC BIỆT"].astype(str).str.upper()

                def sum_col_by_keyword(pattern, col_name, only_positive=False):
                    m_kw = proc_series.str.contains(pattern, case=False, na=False, regex=True)
                    vals = df_table_source.loc[m_kw, col_name]
                    if only_positive:
                        vals = vals[vals > 0]
                    return int(vals.sum())

                def format_avg(rem_val):
                    if rem_work_days <= 0:
                        return "-"
                    return f"{rem_val / rem_work_days:,.1f}"

                special_specs = [
                    ("BEST MC ODER", r"BEST\s*MC"),
                    ("HAND SEWWING ODER", r"HAND\s*SEW"),
                    ("EMBROIDERY ODER", r"THÊU|THEU|EMBROIDERY"),
                    ("LOOP ODER", r"LOOP"),
                    ("BATH ROBE", r"BATH\s*ROBE"),
                ]

                summary_items = []
                for label, pat in special_specs:
                    ord_val = sum_col_by_keyword(pat, "ODER THÁNG NÀY")
                    rem_val = sum_col_by_keyword(pat, "REMAIN", only_positive=True)
                    summary_items.append((label, ord_val, rem_val, format_avg(rem_val)))

                total_special_order = sum(item[1] for item in summary_items)
                total_special_remain = sum(item[2] for item in summary_items)
                summary_items.append(
                    (
                        "TỔNG CỘNG",
                        total_special_order,
                        total_special_remain,
                        format_avg(total_special_remain),
                    )
                )

                df_special_summary = pd.DataFrame(
                    summary_items,
                    columns=[
                        "QUY TRÌNH ĐẶC BIỆT",
                        "ODER THÁNG NÀY (pcs)",
                        "TỔNG REMAIN (pcs)",
                        "TRUNG BÌNH (pcs/ngày)",
                    ],
                )

                st.dataframe(
                    df_special_summary,
                    hide_index=True,
                    use_container_width=True,
                    height=248,
                    column_config={
                        "QUY TRÌNH ĐẶC BIỆT": st.column_config.TextColumn(
                            "QUY TRÌNH\nĐẶC BIỆT", width="medium"
                        ),
                        "ODER THÁNG NÀY (pcs)": st.column_config.NumberColumn(
                            "ODER\nTHÁNG NÀY", format="%d", width="small"
                        ),
                        "TỔNG REMAIN (pcs)": st.column_config.NumberColumn(
                            "TỔNG\nREMAIN", format="%d", width="small"
                        ),
                        "TRUNG BÌNH (pcs/ngày)": st.column_config.TextColumn(
                            "TRUNG\nBÌNH", width="small"
                        ),
                    },
                )

        st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            sheet_exp_name = f"Bao_Cao_{m_code}"
            table_df_with_total.to_excel(writer, index=False, sheet_name=sheet_exp_name)
            ws = writer.sheets[sheet_exp_name]
            fill_gray = PatternFill(start_color="E5E7EB", end_color="E5E7EB", fill_type="solid")
            fill_pink = PatternFill(start_color="FCE7F3", end_color="FCE7F3", fill_type="solid")
            fill_blue = PatternFill(start_color="E0F2FE", end_color="E0F2FE", fill_type="solid")
            fill_total = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
            bold_font = Font(bold=True)

            for idx_row, row_data in table_df_with_total.iterrows():
                excel_row = idx_row + 2
                if row_data["MÃ ERP"] == "TỔNG CỘNG":
                    for col_idx in range(1, len(display_cols) + 1):
                        cell = ws.cell(row=excel_row, column=col_idx)
                        cell.fill = fill_total
                        cell.font = bold_font
                else:
                    pct_str = str(row_data["Tỷ lệ %"]).strip()
                    if pct_str == "-":
                        row_fill = fill_gray
                    else:
                        try:
                            pct_val = float(pct_str.replace("%", ""))
                            row_fill = fill_pink if pct_val <= 100 else fill_blue
                        except ValueError:
                            row_fill = fill_gray
                    for col_idx in range(1, len(display_cols) + 1):
                        ws.cell(row=excel_row, column=col_idx).fill = row_fill

            df_special_summary.to_excel(
                writer, index=False, sheet_name="Tong_Hop_Quy_Trinh"
            )

        st.download_button(
            label=f"Tải xuống báo cáo xuất hàng tháng {m_code} (.xlsx)",
            data=buffer.getvalue(),
            file_name=f"Bao_cao_xuat_hang_Korea_{m_code}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

    # =========================================================================
    # TAB 2: BÁO CÁO TÌNH HÌNH SỬ DỤNG SỢI THEO TỪNG THÁNG
    # =========================================================================
    with tab_yarn:
        with st.container(border=True):
            opt1, opt2, opt3 = st.columns([1.2, 1.3, 1.5])
            with opt1:
                weight_basis = st.radio(
                    "Định mức trọng lượng (kg/pcs)",
                    ["Fabric Weight (Trọng lượng sợi mộc)", "Weight (Trọng lượng thành phẩm)"],
                    index=0,
                )
                weight_col = (
                    "Fabric Weight"
                    if weight_basis.startswith("Fabric Weight")
                    else "Weight (kg/pcs)"
                )

            with opt2:
                qty_basis = st.radio(
                    "Cơ sở tính lượng sợi cần dùng",
                    [
                        "Theo ODER CẦN XUẤT (chỉ tính mã > 0)",
                        "Theo ODER THÁNG NÀY (Order gốc)",
                    ],
                    index=0,
                )

            with opt3:
                all_yarns = sorted(df_info["Yarn"].dropna().unique())
                selected_yarns = st.multiselect(
                    "Lọc theo loại sợi (chọn nhiều)",
                    all_yarns,
                    placeholder="Tất cả loại sợi...",
                )

        yarn_base_mask = pd.Series(True, index=df_info.index)
        if selected_items:
            yarn_base_mask &= df_info["Item Name"].isin(selected_items)
        if selected_colors:
            yarn_base_mask &= df_info["Color"].isin(selected_colors)
        if selected_yarns:
            yarn_base_mask &= df_info["Yarn"].isin(selected_yarns)

        # --- PHẦN 1: CHI TIẾT THÁNG ĐANG CHỌN ---
        df_y_cur = df_calc[yarn_base_mask].copy()
        if qty_basis.startswith("Theo ODER CẦN XUẤT"):
            df_y_cur["QTY_NEED"] = df_y_cur["ODER CẦN XUẤT"].clip(lower=0)
        else:
            df_y_cur["QTY_NEED"] = df_y_cur["ODER THÁNG NÀY"].clip(lower=0)

        df_y_cur["Sợi cần dùng (kg)"] = df_y_cur["QTY_NEED"] * df_y_cur[weight_col]
        df_y_cur["Sợi đã xuất (kg)"] = df_y_cur["THỰC XUẤT"] * df_y_cur[weight_col]
        df_y_cur["Sợi còn cần (kg)"] = (
            df_y_cur["Sợi cần dùng (kg)"] - df_y_cur["Sợi đã xuất (kg)"]
        ).clip(lower=0)

        yarn_cur_summary = (
            df_y_cur.groupby("Yarn", as_index=False)
            .agg(
                **{
                    "Số mã hàng": ("MÃ ERP", "count"),
                    "SL cần sản xuất (pcs)": ("QTY_NEED", "sum"),
                    "SL thực xuất (pcs)": ("THỰC XUẤT", "sum"),
                    "Sợi cần dùng (kg)": ("Sợi cần dùng (kg)", "sum"),
                    "Sợi đã xuất (kg)": ("Sợi đã xuất (kg)", "sum"),
                    "Sợi còn cần (kg)": ("Sợi còn cần (kg)", "sum"),
                }
            )
            .rename(columns={"Yarn": "LOẠI SỢI"})
            .sort_values(by="Sợi cần dùng (kg)", ascending=False)
            .reset_index(drop=True)
        )

        total_yarn_need = yarn_cur_summary["Sợi cần dùng (kg)"].sum()
        total_yarn_used = yarn_cur_summary["Sợi đã xuất (kg)"].sum()
        total_yarn_rem = yarn_cur_summary["Sợi còn cần (kg)"].sum()
        yarn_pct_done = (
            round((total_yarn_used / total_yarn_need) * 100, 1)
            if total_yarn_need > 0
            else 0.0
        )

        yarn_cur_summary["Tỷ trọng (%)"] = (
            (yarn_cur_summary["Sợi cần dùng (kg)"] / total_yarn_need * 100).round(1)
            if total_yarn_need > 0
            else 0.0
        )

        st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
        kpi_row_marker()
        yk1, yk2, yk3, yk4 = st.columns(4, gap="small")
        with yk1:
            render_kpi_card(
                "TỔNG SỢI CẦN DÙNG",
                f"{total_yarn_need:,.1f}",
                "kg",
                accent="#2563EB",
                icon="",
                icon_bg="#EFF6FF",
                sub=f"Tháng {m_code} ({weight_col})",
            )
        with yk2:
            render_kpi_card(
                "SỢI ĐÃ XUẤT TRONG KỲ",
                f"{total_yarn_used:,.1f}",
                "kg",
                accent="#10B981",
                icon="",
                icon_bg="#ECFDF5",
                sub=f"Kỳ {period_text}",
            )
        with yk3:
            render_kpi_card(
                "SỢI CÒN CẦN THÊM",
                f"{total_yarn_rem:,.1f}",
                "kg",
                accent="#F59E0B",
                icon="",
                icon_bg="#FFFBEB",
                sub="Cần chuẩn bị sản xuất",
            )
        with yk4:
            render_kpi_card(
                "TỶ LỆ ĐÃ DÙNG",
                f"{yarn_pct_done}%",
                "",
                accent="#8B5CF6",
                icon="",
                icon_bg="#F5F3FF",
                sub="Sợi đã xuất / Tổng cần dùng",
            )

        st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)

        yc_left, yc_right = st.columns([1.8, 1], gap="medium")

        with yc_left:
            with st.container(border=True):
                st.markdown(f"#### Chi tiết nhu cầu sợi theo từng loại — Tháng {m_code}")
                st.dataframe(
                    yarn_cur_summary,
                    hide_index=True,
                    use_container_width=True,
                    height=420,
                    column_config={
                        "SL cần sản xuất (pcs)": st.column_config.NumberColumn(format="%d"),
                        "SL thực xuất (pcs)": st.column_config.NumberColumn(format="%d"),
                        "Sợi cần dùng (kg)": st.column_config.NumberColumn(format="%.1f"),
                        "Sợi đã xuất (kg)": st.column_config.NumberColumn(format="%.1f"),
                        "Sợi còn cần (kg)": st.column_config.NumberColumn(format="%.1f"),
                        "Tỷ trọng (%)": st.column_config.ProgressColumn(
                            format="%.1f%%", min_value=0, max_value=100
                        ),
                    },
                )

        with yc_right:
            with st.container(border=True):
                st.markdown(f"#### Tỷ trọng từng loại sợi ({m_code})")
                pie_yarn = yarn_cur_summary[yarn_cur_summary["Sợi cần dùng (kg)"] > 0]
                if not pie_yarn.empty:
                    fig_yarn_pie = px.pie(
                        pie_yarn,
                        names="LOẠI SỢI",
                        values="Sợi cần dùng (kg)",
                        hole=0.62,
                        color_discrete_sequence=CHART_COLORS,
                    )
                    fig_yarn_pie.update_traces(
                        textinfo="percent",
                        textposition="inside",
                        insidetextorientation="horizontal",
                        textfont=dict(size=12, color="#FFFFFF"),
                        marker=dict(line=dict(color="#FFFFFF", width=2.5)),
                        hovertemplate="<b>%{label}</b><br>%{value:,.1f} kg<br>%{percent}<extra></extra>",
                    )
                    style_fig(fig_yarn_pie, height=360)
                    fig_yarn_pie.update_layout(
                        legend=dict(
                            orientation="h", y=-0.05, x=0.5, xanchor="center",
                            font=dict(size=11.5),
                        ),
                        annotations=[
                            dict(
                                text=f"<b>{pie_yarn['Sợi cần dùng (kg)'].sum():,.0f}</b>",
                                x=0.5, y=0.56, font=dict(size=22, color="#0F172A"),
                                showarrow=False,
                            ),
                            dict(
                                text="kg cần dùng",
                                x=0.5, y=0.45, font=dict(size=11, color="#64748B"),
                                showarrow=False,
                            ),
                        ],
                    )
                    st.plotly_chart(
                        fig_yarn_pie,
                        use_container_width=True,
                        config=PLOT_CONFIG,
                    )
                else:
                    st.info("Không có nhu cầu sợi trong tháng này.")

        st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)

        # --- PHẦN 2: TỔNG HỢP NHU CẦU SỢI THEO TỪNG THÁNG (NOV -> DEC -> JAN -> FEB) ---
        with st.container(border=True):
            st.markdown("#### Tổng hợp lượng sợi cần dùng theo từng tháng (kg)")

            monthly_yarn_records = []
            for m in MONTH_ORDER:
                df_m = compute_monthly_metrics(df_info, df_daily, m, selected_date_cols=None)
                df_m = df_m[yarn_base_mask].copy()
                if qty_basis.startswith("Theo ODER CẦN XUẤT"):
                    q_need = df_m["ODER CẦN XUẤT"].clip(lower=0)
                else:
                    q_need = df_m["ODER THÁNG NÀY"].clip(lower=0)
                df_m["Yarn_kg"] = q_need * df_m[weight_col]
                grp = df_m.groupby("Yarn")["Yarn_kg"].sum()
                for yarn_type, kg_val in grp.items():
                    monthly_yarn_records.append(
                        {"LOẠI SỢI": yarn_type, "THÁNG": m, "Sợi cần dùng (kg)": round(kg_val, 1)}
                    )

            df_monthly_yarn = pd.DataFrame(monthly_yarn_records)

            if not df_monthly_yarn.empty:
                pivot_yarn = (
                    df_monthly_yarn.pivot(
                        index="LOẠI SỢI", columns="THÁNG", values="Sợi cần dùng (kg)"
                    )
                    .reindex(columns=MONTH_ORDER, fill_value=0.0)
                    .fillna(0.0)
                )
                pivot_yarn["TỔNG CỘNG (kg)"] = pivot_yarn.sum(axis=1).round(1)
                pivot_yarn = pivot_yarn.sort_values(
                    by="TỔNG CỘNG (kg)", ascending=False
                ).reset_index()

                total_row = {"LOẠI SỢI": "TỔNG CỘNG"}
                for col_m in MONTH_ORDER + ["TỔNG CỘNG (kg)"]:
                    total_row[col_m] = round(pivot_yarn[col_m].sum(), 1)
                pivot_yarn_display = pd.concat(
                    [pivot_yarn, pd.DataFrame([total_row])], ignore_index=True
                )

                st.dataframe(
                    pivot_yarn_display,
                    hide_index=True,
                    use_container_width=True,
                    column_config={
                        col_m: st.column_config.NumberColumn(
                            f"{col_m} (kg)" if col_m in MONTH_ORDER else col_m,
                            format="%.1f",
                        )
                        for col_m in MONTH_ORDER + ["TỔNG CỘNG (kg)"]
                    },
                )

                df_chart_m = df_monthly_yarn[df_monthly_yarn["Sợi cần dùng (kg)"] > 0]
                if not df_chart_m.empty:
                    fig_yarn_bar = px.bar(
                        df_chart_m,
                        x="LOẠI SỢI",
                        y="Sợi cần dùng (kg)",
                        color="THÁNG",
                        barmode="group",
                        category_orders={"THÁNG": MONTH_ORDER},
                        color_discrete_map=MONTH_COLORS,
                    )
                    fig_yarn_bar.update_traces(
                        marker=dict(line=dict(width=0)),
                        hovertemplate="<b>%{x}</b><br>%{fullData.name}: %{y:,.1f} kg<extra></extra>",
                    )
                    style_fig(fig_yarn_bar, height=400)
                    fig_yarn_bar.update_layout(
                        bargap=0.22,
                        bargroupgap=0.06,
                        hovermode="x unified",
                        margin=dict(t=10, b=10, l=8, r=8),
                        legend=dict(
                            title=None, orientation="h", y=1.08, x=0, xanchor="left",
                            font=dict(size=12),
                        ),
                    )
                    fig_yarn_bar.update_xaxes(
                        title=None, tickangle=-30, showgrid=False,
                        linecolor="#CBD5E1", tickfont=dict(size=11.5),
                    )
                    fig_yarn_bar.update_yaxes(
                        title=None, gridcolor="#E8EDF4", zeroline=False,
                        tickformat=",.0f", ticksuffix=" kg", tickfont=dict(size=11),
                    )
                    st.plotly_chart(
                        fig_yarn_bar,
                        use_container_width=True,
                        config=PLOT_CONFIG,
                    )

                yarn_buf = io.BytesIO()
                with pd.ExcelWriter(yarn_buf, engine="openpyxl") as writer:
                    yarn_cur_summary.to_excel(
                        writer, index=False, sheet_name=f"Chi_Tiet_Soi_{m_code}"
                    )
                    pivot_yarn_display.to_excel(
                        writer, index=False, sheet_name="Tong_Hop_Theo_Thang"
                    )

                st.download_button(
                    label="Tải xuống báo cáo sử dụng sợi (.xlsx)",
                    data=yarn_buf.getvalue(),
                    file_name=f"Bao_cao_su_dung_soi_Korea_{m_code}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                )
else:
    st.markdown(
        """
        <div class="dashboard-header">
            <div>
                <div class="dashboard-title">BÁO CÁO XUẤT HÀNG & SỬ DỤNG SỢI KOREA</div>
                <div class="dashboard-subtitle">Dán link Google Sheets hoặc tải lên file Excel ở thanh bên trái để bắt đầu xem báo cáo</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.info(
        "Dán **Link Google Sheets** (đã bật chia sẻ *Bất kỳ ai có đường liên kết -> Người xem*) "
        "hoặc chọn chế độ **Tải file Excel (.xlsx)** ở thanh bên trái."
    )
