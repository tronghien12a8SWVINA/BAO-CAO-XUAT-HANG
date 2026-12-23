import streamlit as st
import pandas as pd
import plotly.express as px
import csv
import inspect
import io
import html
import numbers
import os
import re
import hashlib
import calendar
import urllib.request
import urllib.error
from urllib.parse import parse_qsl, urlencode, urlsplit, urlunsplit
from datetime import date, datetime, timedelta
from openpyxl.styles import PatternFill, Font, Alignment

st.set_page_config(
    page_title="Korea Yarn & Shipment Report",
    page_icon=None,
    layout="wide",
    initial_sidebar_state="collapsed",
)

# =============================================================================
# ĐA NGÔN NGỮ: TIẾNG VIỆT / ENGLISH / 한국어
# =============================================================================
LANGS = {"vi": "Tiếng Việt", "en": "English", "ko": "한국어"}


def _t(vi, en, ko):
    return {"vi": vi, "en": en, "ko": ko}


TR = {
    "lang_label": _t("Ngôn ngữ", "Language", "언어"),
    "src_header": _t("Nguồn dữ liệu", "Data source", "데이터 소스"),
    "src_gs": _t("Google Sheets / Drive (Tự động cập nhật)", "Google Sheets / Drive (auto-sync)", "Google Sheets / Drive (자동 동기화)"),
    "src_erp": _t("Link báo cáo ERP (CSV, mạng nội bộ)", "ERP report link (CSV, internal network)", "ERP 보고서 링크 (CSV, 사내망)"),
    "src_xlsx": _t("Tải file Excel / CSV", "Upload Excel / CSV file", "Excel / CSV 파일 업로드"),
    "erp_link": _t("Link báo cáo ERP", "ERP report link", "ERP 보고서 링크"),
    "erp_help": _t(
        "Dán link CSV ở ô cuối trang danh sách báo cáo ERP (dạng http://máy-chủ:cổng/report/tên-báo-cáo?key=...&format=csv). App tự thêm &format=csv và bỏ tham số để trống.",
        "Paste the CSV link from the last box on the ERP report list page (http://server:port/report/report-name?key=...&format=csv). The app adds &format=csv and drops empty parameters automatically.",
        "ERP 보고서 목록 페이지 마지막 칸의 CSV 링크를 붙여넣으세요 (http://서버:포트/report/보고서명?key=...&format=csv). &format=csv는 자동 추가되고 빈 매개변수는 제거됩니다.",
    ),
    "erp_security": _t(
        "Link chứa key của phòng: được ẩn khi nhập, không lưu vào file và không hiển thị lại. Chỉ chia sẻ trong phòng.",
        "The link contains your department key: it is masked, never saved to a file and never shown again. Share only within your department.",
        "링크에는 부서 키가 포함됩니다: 입력 시 가려지고 파일에 저장되거나 다시 표시되지 않습니다. 부서 내에서만 공유하세요.",
    ),
    "erp_using_default": _t("Đang dùng link ERP mặc định đã cấu hình bảo mật.", "Using the securely configured default ERP link.", "보안 설정된 기본 ERP 링크를 사용 중입니다."),
    "erp_bad_link": _t(
        "Link chưa đúng. Cần dạng http://máy-chủ:cổng/report/tên-báo-cáo?key=...&format=csv",
        "Invalid link. Expected http://server:port/report/report-name?key=...&format=csv",
        "링크가 올바르지 않습니다. http://서버:포트/report/보고서명?key=...&format=csv 형식이어야 합니다.",
    ),
    "erp_list_page": _t(
        "Đây là link trang danh sách. Hãy chép link CSV của báo cáo ở ô cuối trang đó.",
        "This is the report list page link. Copy the report's CSV link from the last box on that page.",
        "보고서 목록 페이지 링크입니다. 해당 페이지 마지막 칸의 CSV 링크를 복사하세요.",
    ),
    "erp_empty_param": _t(
        "Đã bỏ tham số để trống: {p}",
        "Dropped empty parameter(s): {p}",
        "빈 매개변수를 제거했습니다: {p}",
    ),
    "erp_format_forced": _t("Đã dùng &format=csv cho link này.", "Using &format=csv for this link.", "이 링크에 &format=csv를 적용했습니다."),
    "connected_erp": _t(
        "Đã nhận dữ liệu từ ERP • Cập nhật: **{t}**",
        "Data received from ERP • Updated: **{t}**",
        "ERP에서 데이터 수신 • 업데이트: **{t}**",
    ),
    "erp_err_conn": _t(
        "Không mở được link ERP (hết thời gian chờ). Máy chạy báo cáo phải nối mạng công ty và máy chủ ERP đang bật. Nếu báo cáo chạy trên Internet (Streamlit Cloud) thì không vào được mạng nội bộ: hãy mở link CSV trên máy công ty, lưu file rồi dùng mục 'Tải file Excel / CSV'.",
        "Cannot open the ERP link (timed out). The machine running the report must be on the company network and the ERP server must be up. If the report runs on the Internet (Streamlit Cloud) it cannot reach the internal network: open the CSV link on a company PC, save the file, then use 'Upload Excel / CSV file'.",
        "ERP 링크를 열 수 없습니다 (시간 초과). 보고서를 실행하는 PC가 사내망에 연결되어 있고 ERP 서버가 켜져 있어야 합니다. 인터넷(Streamlit Cloud)에서 실행 중이면 사내망에 접속할 수 없습니다: 회사 PC에서 CSV 링크를 열어 파일을 저장한 뒤 'Excel / CSV 파일 업로드'를 사용하세요.",
    ),
    "erp_401": _t("401 · Sai hoặc thiếu API key. Chép lại đúng key= IT đã gửi.", "401 · Wrong or missing API key. Copy the exact key= that IT sent.", "401 · API 키가 없거나 잘못되었습니다. IT가 보낸 key=를 정확히 복사하세요."),
    "erp_403": _t("403 · Phòng bạn không có quyền xem báo cáo này. Xin quyền qua IT nếu thật sự cần.", "403 · Your department cannot view this report. Request access via IT if needed.", "403 · 귀 부서는 이 보고서를 볼 권한이 없습니다. 필요하면 IT에 요청하세요."),
    "erp_404": _t("404 · Không có báo cáo. Đối chiếu tên báo cáo trên link với trang danh sách.", "404 · Report not found. Check the report name in the link against the list page.", "404 · 보고서를 찾을 수 없습니다. 링크의 보고서 이름을 목록 페이지와 대조하세요."),
    "erp_400": _t("400 · Lỗi khi chạy báo cáo. Kiểm tra kiểu tham số (ví dụ TopN=abc); vẫn lỗi thì gửi link cho IT.", "400 · Error running the report. Check parameter types (e.g. TopN=abc); if it persists send the link to IT.", "400 · 보고서 실행 오류. 매개변수 형식을 확인하세요 (예: TopN=abc). 계속되면 IT에 링크를 보내세요."),
    "erp_http_other": _t("Máy chủ ERP trả về lỗi HTTP {code}. Báo IT kèm ảnh chụp màn hình.", "The ERP server returned HTTP {code}. Tell IT with a screenshot.", "ERP 서버가 HTTP {code} 오류를 반환했습니다. 스크린샷과 함께 IT에 알려 주세요."),
    "erp_not_csv": _t("Máy chủ trả về trang web thay vì CSV. Hãy dùng link có &format=csv.", "The server returned a web page instead of CSV. Use a link with &format=csv.", "서버가 CSV 대신 웹 페이지를 반환했습니다. &format=csv 링크를 사용하세요."),
    "erp_empty": _t("Bảng trống, 0 dòng. Thường do tham số để trống (ví dụ TopN=): bỏ tham số đó hoặc điền giá trị.", "Empty table, 0 rows. Usually caused by an empty parameter (e.g. TopN=): remove it or give a value.", "빈 표 (0행). 보통 빈 매개변수(예: TopN=) 때문입니다: 제거하거나 값을 입력하세요."),
    "gs_link": _t("Link Google Sheets / Google Drive", "Google Sheets / Google Drive link", "Google Sheets / Google Drive 링크"),
    "gs_help": _t(
        "Dán link Google Sheets hoặc link file Excel (.xlsx) lưu trên Google Drive. Chia sẻ file: 'Bất kỳ ai có đường liên kết' (Người xem).",
        "Paste a Google Sheets link, or the link of an Excel (.xlsx) file stored on Google Drive. Share it as 'Anyone with the link' (Viewer).",
        "Google Sheets 링크 또는 Google Drive에 저장된 Excel(.xlsx) 파일 링크를 붙여넣으세요. '링크가 있는 모든 사용자'(뷰어)로 공유하세요.",
    ),
    "err_perm_drive": _t(
        "Không đọc được file trên Google Drive. Hãy chia sẻ file ở chế độ 'Bất kỳ ai có đường liên kết' (Người xem) và dán đúng link của file.",
        "Cannot read the file on Google Drive. Share it as 'Anyone with the link' (Viewer) and paste the file's own link.",
        "Google Drive 파일을 읽을 수 없습니다. '링크가 있는 모든 사용자'(뷰어)로 공유하고 파일 자체의 링크를 붙여넣으세요.",
    ),
    "ship_src_drive": _t("File CSV hóa đơn trên Google Drive", "Invoice CSV file on Google Drive", "Google Drive의 송장 CSV 파일"),
    "ship_drive_link": _t("Link file CSV hóa đơn trên Drive", "Invoice CSV link on Drive", "Drive의 송장 CSV 링크"),
    "ship_drive_help": _t(
        "File commercial-invoice-by-order.csv do tool tự động lưu vào Drive. Chuột phải file → Chia sẻ → 'Bất kỳ ai có đường liên kết' (Người xem) → Sao chép đường liên kết.",
        "The commercial-invoice-by-order.csv saved to Drive by the download tool. Right-click → Share → 'Anyone with the link' (Viewer) → Copy link.",
        "다운로드 도구가 Drive에 저장한 commercial-invoice-by-order.csv. 우클릭 → 공유 → '링크가 있는 모든 사용자'(뷰어) → 링크 복사.",
    ),
    "ship_connected_drive": _t("Đã kết nối file hóa đơn trên Drive • Cập nhật: {t}", "Invoice file on Drive connected • Updated: {t}", "Drive 송장 파일 연결됨 • 업데이트: {t}"),
    "ship_drive_bad_link": _t("Link chưa đúng. Cần link file Drive (drive.google.com/file/d/...) hoặc link Google Sheets.", "Invalid link. Use a Drive file link (drive.google.com/file/d/...) or a Google Sheets link.", "링크가 올바르지 않습니다. Drive 파일 링크(drive.google.com/file/d/...) 또는 Google Sheets 링크를 사용하세요."),
    "btn_save": _t("Lưu link", "Save link", "링크 저장"),
    "saved_ok": _t("Đã lưu link mặc định!", "Default link saved!", "기본 링크가 저장되었습니다!"),
    "btn_refresh": _t("Làm mới ngay", "Refresh now", "지금 새로고침"),
    "auto_label": _t("Tự động kiểm tra file gốc đổi", "Auto-check source for changes", "원본 변경 자동 확인"),
    "auto_30": _t("Mỗi 30 giây", "Every 30 seconds", "30초마다"),
    "auto_60": _t("Mỗi 1 phút", "Every 1 minute", "1분마다"),
    "auto_300": _t("Mỗi 5 phút", "Every 5 minutes", "5분마다"),
    "auto_0": _t("Tắt (chỉ làm mới thủ công)", "Off (manual refresh only)", "끄기 (수동 새로고침만)"),
    "syncing_erp": _t("Đang lấy số xuất hàng từ ERP...", "Fetching shipments from ERP...", "ERP에서 출고 데이터를 가져오는 중..."),
    "syncing": _t("Đang đồng bộ dữ liệu từ Google Sheets...", "Syncing data from Google Sheets...", "Google Sheets에서 데이터 동기화 중..."),
    "connected": _t(
        "Đã kết nối Google • Cập nhật: **{t}**",
        "Connected to Google • Updated: **{t}**",
        "Google 연결됨 • 업데이트: **{t}**",
    ),
    "err_perm": _t(
        "Không thể đọc file từ Google Sheets. Vui lòng bật quyền chia sẻ 'Bất kỳ ai có đường liên kết -> Người xem' cho file này.",
        "Cannot read the file from Google Sheets. Please enable sharing 'Anyone with the link -> Viewer' for this file.",
        "Google Sheets 파일을 읽을 수 없습니다. '링크가 있는 모든 사용자 -> 뷰어' 공유를 켜 주세요.",
    ),
    "err_http": _t(
        "Lỗi truy cập Google Sheets (HTTP {code}). Hãy kiểm tra lại link và quyền chia sẻ.",
        "Google Sheets access error (HTTP {code}). Please check the link and sharing permission.",
        "Google Sheets 접근 오류 (HTTP {code}). 링크와 공유 권한을 확인하세요.",
    ),
    "err_load": _t(
        "Không thể tải dữ liệu từ Google Sheets: {ex}",
        "Unable to load data from Google Sheets: {ex}",
        "Google Sheets에서 데이터를 불러올 수 없습니다: {ex}",
    ),
    "warn_link": _t("Link Google Sheets chưa đúng định dạng.", "The Google Sheets link format is invalid.", "Google Sheets 링크 형식이 올바르지 않습니다."),
    "upload_label": _t("Chọn file Excel (.xlsx) hoặc CSV", "Choose Excel (.xlsx) or CSV file", "Excel (.xlsx) 또는 CSV 파일 선택"),
    "sheet_label": _t("Chọn Sheet", "Select sheet", "시트 선택"),
    "period_header": _t("Kỳ báo cáo", "Reporting period", "보고 기간"),
    "month_label": _t("Chọn tháng cần báo cáo", "Select reporting month", "보고 월 선택"),
    "date_from": _t("Từ ngày", "From date", "시작일"),
    "date_to": _t("Đến ngày", "To date", "종료일"),
    "no_daily": _t(
        "Chưa có hóa đơn xuất hàng từ ERP trong tháng {m}: thực xuất = 0.",
        "No shipment invoices from ERP in {m} yet: shipped = 0.",
        "{m}에는 ERP 출고 송장이 아직 없습니다: 출고 = 0.",
    ),
    "ship_header": _t("Dữ liệu xuất hàng (ERP)", "Shipment data (ERP)", "출고 데이터 (ERP)"),
    "ship_src_erp": _t("Link API ERP (hóa đơn xuất hàng)", "ERP API link (shipment invoices)", "ERP API 링크 (출고 송장)"),
    "ship_src_csv": _t("Tải file CSV hóa đơn từ ERP", "Upload ERP invoice CSV file", "ERP 송장 CSV 파일 업로드"),
    "ship_upload": _t("Chọn file CSV hóa đơn (commercial-invoice-by-order)", "Choose invoice CSV (commercial-invoice-by-order)", "송장 CSV 선택 (commercial-invoice-by-order)"),
    "ship_auto_range": _t(
        "Tự đặt khoảng ngày (SDATE/EDATE) theo các tháng của báo cáo",
        "Set the date range (SDATE/EDATE) automatically from the report months",
        "보고서 월 기준으로 기간(SDATE/EDATE) 자동 설정",
    ),
    "ship_range_note": _t("Khoảng ngày lấy từ ERP: {a} → {b}", "Date range requested from ERP: {a} → {b}", "ERP 조회 기간: {a} → {b}"),
    "ship_loaded": _t(
        "Hóa đơn ERP: {rows} dòng • ngày {a} → {b} • khớp {n} mã hàng ({q} pcs)",
        "ERP invoices: {rows} rows • {a} → {b} • matched {n} items ({q} pcs)",
        "ERP 송장: {rows}행 • {a} → {b} • {n}개 품목 일치 ({q} pcs)",
    ),
    "ship_none": _t(
        "Chưa có dữ liệu xuất hàng: dán link API ERP hoặc tải file CSV hóa đơn. Khi chưa có, thực xuất tạm tính bằng 0.",
        "No shipment data yet: paste the ERP API link or upload the invoice CSV. Until then shipped is shown as 0.",
        "출고 데이터가 없습니다: ERP API 링크를 붙여넣거나 송장 CSV를 업로드하세요. 그 전에는 출고가 0으로 표시됩니다.",
    ),
    "ship_missing": _t(
        "File hóa đơn thiếu cột bắt buộc: {cols}. Cần có ItemCode, DateInvoice, PcsQty.",
        "The invoice file lacks required column(s): {cols}. ItemCode, DateInvoice and PcsQty are required.",
        "송장 파일에 필수 열이 없습니다: {cols}. ItemCode, DateInvoice, PcsQty가 필요합니다.",
    ),
    "ship_unmatched": _t(
        "{n} mã trong hóa đơn không có trong danh sách báo cáo ({q} pcs): đã bỏ qua.",
        "{n} invoice item code(s) are not in the report list ({q} pcs): ignored.",
        "송장의 {n}개 품목 코드가 보고서 목록에 없습니다 ({q} pcs): 제외됨.",
    ),
    "ship_bad_rows": _t(
        "{n} dòng bị bỏ do ngày hoặc số lượng không hợp lệ.",
        "{n} row(s) skipped because of an invalid date or quantity.",
        "날짜 또는 수량이 올바르지 않아 {n}행을 제외했습니다.",
    ),
    "ship_updated": _t("Số xuất (ERP) cập nhật lúc {t}", "Shipments (ERP) updated at {t}", "출고(ERP) 업데이트: {t}"),
    "filter_header": _t("Bộ lọc sản phẩm", "Product filters", "제품 필터"),
    "f_items": _t("Tên sản phẩm (chọn nhiều)", "Item name (multi-select)", "품명 (다중 선택)"),
    "f_items_ph": _t("Chọn một hoặc nhiều sản phẩm...", "Choose one or more items...", "품목을 하나 이상 선택..."),
    "f_colors": _t("Màu sắc (chọn nhiều)", "Color (multi-select)", "색상 (다중 선택)"),
    "f_colors_ph": _t("Chọn một hoặc nhiều màu...", "Choose one or more colors...", "색상을 하나 이상 선택..."),
    "f_pct": _t("Lọc Tỷ lệ % (Từ → Đến)", "Filter Rate % (From → To)", "달성률 % 필터 (시작 → 끝)"),
    "from_pct": _t("Từ (%)", "From (%)", "시작 (%)"),
    "to_pct": _t("Đến (%)", "To (%)", "끝 (%)"),
    "incl_dash": _t("Bao gồm dòng Tỷ lệ '-'", "Include rows with Rate '-'", "달성률 '-' 행 포함"),
    "f_need": _t("Lọc ODER CẦN XUẤT", "Filter ORDER TO SHIP", "출하 필요 수량 필터"),
    "need_cond": _t("Điều kiện Order cần xuất", "Order-to-ship condition", "출하 필요 조건"),
    "need_all": _t("Tất cả", "All", "전체"),
    "need_pos": _t("Cần xuất (> 0)", "Needs shipping (> 0)", "출하 필요 (> 0)"),
    "need_neg": _t("Không cần xuất / Đã dư (<= 0)", "No need / Over-shipped (<= 0)", "출하 불필요 / 초과 (<= 0)"),
    "need_range": _t("Lọc theo khoảng (Từ → Đến)", "Filter by range (From → To)", "범위 필터 (시작 → 끝)"),
    "from_pcs": _t("Từ (pcs)", "From (pcs)", "시작 (pcs)"),
    "to_pcs": _t("Đến (pcs)", "To (pcs)", "끝 (pcs)"),
    "header_title": _t("BÁO CÁO XUẤT HÀNG & SỬ DỤNG SỢI KOREA", "KOREA SHIPMENT & YARN USAGE REPORT", "한국 출하 및 원사 사용 보고서"),
    "header_sub": _t(
        "Hệ thống theo dõi tiến độ xuất hàng, tồn dư container & định mức sợi theo tháng",
        "Monthly tracking of shipment progress, remaining containers and yarn requirements",
        "월별 출하 진행률, 잔여 컨테이너 및 원사 소요량 관리 시스템",
    ),
    "period_badge": _t("Kỳ báo cáo: {m}  |  {p}", "Period: {m}  |  {p}", "보고 기간: {m}  |  {p}"),
    "tab_export": _t("BÁO CÁO XUẤT HÀNG", "SHIPMENT REPORT", "출하 보고서"),
    "tab_yarn": _t("BÁO CÁO TÌNH HÌNH SỬ DỤNG SỢI", "YARN USAGE REPORT", "원사 사용 보고서"),
    "kick_overview": _t(
        "Tổng quan tiến độ xuất hàng — Tháng {m}",
        "Shipment progress overview — {m}",
        "출하 진행 현황 — {m}",
    ),
    "kpi_need": _t("ODER CẦN XUẤT", "ORDER TO SHIP", "출하 필요 수량"),
    "kpi_need_sub": _t("Order gốc: {n} pcs", "Original order: {n} pcs", "원 오더: {n} pcs"),
    "kpi_exp": _t("THỰC XUẤT", "SHIPPED", "실제 출하"),
    "kpi_exp_sub": _t("Kỳ {p}", "Period {p}", "기간 {p}"),
    "kpi_rem": _t("REMAIN TỔNG", "TOTAL REMAIN", "총 잔량"),
    "kpi_rem_sub": _t(
        "Chỉ cộng mã còn thiếu (REMAIN > 0)",
        "Only items still short (REMAIN > 0)",
        "부족 품목만 합산 (REMAIN > 0)",
    ),
    "kpi_rate": _t("TỶ LỆ HOÀN THÀNH", "COMPLETION RATE", "달성률"),
    "kpi_rate_sub": _t("1 - (Remain / Order tháng)", "1 - (Remain / Monthly order)", "1 - (잔량 / 월 오더)"),
    "kick_remain": _t(
        "Phân tích tồn dư cần xuất thêm (REMAIN > 0) — Tháng {m}",
        "Remaining quantity to ship (REMAIN > 0) — {m}",
        "추가 출하 필요 잔량 분석 (REMAIN > 0) — {m}",
    ),
    "kpi_rem_qty": _t("ODER REMAIN {m}", "REMAIN ORDER {m}", "잔여 오더 {m}"),
    "kpi_rem_qty_sub": _t("Tổng {n} mã còn thiếu", "{n} items still short", "부족 품목 {n}개"),
    "kpi_rem_kg": _t("KHỐI LƯỢNG ODER REMAIN {m}", "REMAIN ORDER WEIGHT {m}", "잔여 오더 중량 {m}"),
    "kpi_rem_kg_sub": _t("Quy đổi theo Weight (kg/pcs)", "Converted by Weight (kg/pcs)", "중량(kg/pcs) 기준 환산"),
    "kpi_cont": _t("SỐ LƯỢNG CONT REMAIN", "REMAINING CONTAINERS", "잔여 컨테이너 수"),
    "kpi_cont_sub": _t("Định mức 6,000 kg / cont", "Standard 6,000 kg / container", "기준 6,000 kg / 컨테이너"),
    "chart_total": _t("Biểu đồ tổng tiến độ", "Overall progress", "전체 진행률"),
    "pie_done": _t("Thực xuất", "Shipped", "출하 완료"),
    "pie_missing": _t("Còn thiếu", "Remaining", "미출하"),
    "pie_state": _t("Trạng thái", "Status", "상태"),
    "pie_qty": _t("Số lượng", "Quantity", "수량"),
    "pie_center": _t("ĐÃ XUẤT / CẦN XUẤT", "SHIPPED / REQUIRED", "출하 / 필요"),
    "no_chart": _t("Chưa có số liệu để vẽ biểu đồ tổng.", "No data available for the chart.", "차트를 그릴 데이터가 없습니다."),
    "tbl_title": _t("Bảng tiến độ xuất hàng", "Shipment progress table", "출하 진행 현황표"),
    "mode_remain": _t("ODER REMAIN (REMAIN > 0)", "REMAIN ORDERS (REMAIN > 0)", "잔여 오더 (REMAIN > 0)"),
    "mode_over": _t("ODER OVER (REMAIN < 0)", "OVER-SHIPPED (REMAIN < 0)", "초과 출하 (REMAIN < 0)"),
    "mode_all": _t("TẤT CẢ DỮ LIỆU", "ALL DATA", "전체 데이터"),
    "view_table": _t("Bảng", "Table", "표"),
    "view_card": _t("Thẻ", "Cards", "카드"),
    "legend_gray": _t("Xám nhạt: Tỷ lệ '-' (≤ 0% hoặc Order = 0)", "Light gray: Rate '-' (≤ 0% or Order = 0)", "연회색: 달성률 '-' (≤ 0% 또는 오더 = 0)"),
    "legend_pink": _t("Hồng nhạt: 0% < Tỷ lệ % ≤ 100%", "Light pink: 0% < Rate % ≤ 100%", "연분홍: 0% < 달성률 % ≤ 100%"),
    "legend_blue": _t("Xanh da trời nhạt: Tỷ lệ % > 100%", "Light blue: Rate % > 100%", "연하늘: 달성률 % > 100%"),
    "col_erp": _t("MÃ ERP", "ERP CODE", "ERP 코드"),
    "col_item": _t("TÊN HÀNG", "ITEM NAME", "품명"),
    "col_color": _t("MÀU SẮC", "COLOR", "색상"),
    "col_prev": _t("ODER REMAIN THÁNG TRƯỚC", "PREV. MONTH REMAIN", "전월 잔량"),
    "col_order": _t("ODER THÁNG NÀY", "THIS MONTH ORDER", "당월 오더"),
    "col_need": _t("ODER CẦN XUẤT", "ORDER TO SHIP", "출하 필요 수량"),
    "col_exp": _t("THỰC XUẤT", "SHIPPED", "실제 출하"),
    "col_rem": _t("REMAIN", "REMAIN", "잔량"),
    "col_pct": _t("Tỷ lệ %", "Rate %", "달성률 %"),
    "total_label": _t("TỔNG CỘNG", "TOTAL", "합계"),
    "total_items": _t("({n} mã)", "({n} items)", "({n}개 품목)"),
    "s_prev": _t("Remain tháng trước", "Prev. month remain", "전월 잔량"),
    "s_order": _t("Order tháng này", "This month order", "당월 오더"),
    "s_need": _t("Order cần xuất", "Order to ship", "출하 필요"),
    "s_exp": _t("Thực xuất", "Shipped", "출하"),
    "s_rem": _t("Remain", "Remain", "잔량"),
    "s_rate": _t("Tỷ lệ", "Rate", "달성률"),
    "note_remain": _t(
        "Cột REMAIN ở dòng tổng chỉ cộng các giá trị dương (đã loại bỏ giá trị âm).",
        "The REMAIN total only adds positive values (negative values excluded).",
        "합계의 잔량은 양수 값만 합산합니다 (음수 제외).",
    ),
    "card_need": _t("Cần xuất", "To ship", "출하 필요"),
    "card_exp": _t("Thực xuất", "Shipped", "출하"),
    "card_rem": _t("Remain", "Remain", "잔량"),
    "cards_more": _t(
        "Hiển thị {a}/{b} mã đầu tiên. Dùng bộ lọc hoặc chuyển sang chế độ Bảng để xem đầy đủ.",
        "Showing the first {a}/{b} items. Use filters or switch to Table view to see all.",
        "처음 {a}/{b}개 품목만 표시합니다. 필터를 사용하거나 표 보기로 전환하세요.",
    ),
    "cards_empty": _t("Không có mã hàng nào phù hợp bộ lọc.", "No items match the filters.", "필터에 맞는 품목이 없습니다."),
    "search_ph": _t("Tìm mã ERP, tên hàng hoặc màu...", "Search ERP code, item or color...", "ERP 코드, 품명 또는 색상 검색..."),
    "sort_label": _t("Sắp xếp", "Sort", "정렬"),
    "sort_file": _t("Thứ tự trong file gốc", "Original file order", "원본 파일 순서"),
    "sort_remain": _t("REMAIN giảm dần", "REMAIN high → low", "잔량 많은 순"),
    "sort_pct": _t("Tỷ lệ % giảm dần", "Rate % high → low", "달성률 높은 순"),
    "sort_need": _t("ODER CẦN XUẤT giảm dần", "ORDER TO SHIP high → low", "출하 필요 수량 많은 순"),
    "showing": _t("Đang hiển thị {a} / {b} mã", "Showing {a} / {b} items", "{b}개 중 {a}개 표시 중"),
    "more_btn": _t("Xem thêm {n} mã", "Show {n} more", "{n}개 더 보기"),
    "err_format": _t(
        "Không đọc được dữ liệu từ sheet này. Vui lòng kiểm tra đúng mẫu file (tiêu đề ở dòng 3, dữ liệu từ dòng 4). Chi tiết: {ex}",
        "Cannot read data from this sheet. Please check the file template (headers on row 3, data from row 4). Details: {ex}",
        "이 시트의 데이터를 읽을 수 없습니다. 파일 양식(3행 제목, 4행부터 데이터)을 확인하세요. 상세: {ex}",
    ),
    "err_empty": _t("Sheet này chưa có dòng dữ liệu nào.", "This sheet has no data rows.", "이 시트에 데이터 행이 없습니다."),
    "data_updated": _t("Dữ liệu cập nhật lúc {t}", "Data updated at {t}", "데이터 업데이트: {t}"),
    "special_title": _t("Quy trình đặc biệt", "Special processes", "특수 공정"),
    "days_left": _t(
        "Từ <b>{d}</b> đến hết <b>{m}</b> (trừ CN & lễ): <b>{n} ngày</b>",
        "From <b>{d}</b> to end of <b>{m}</b> (excl. Sundays & holidays): <b>{n} days</b>",
        "<b>{d}</b>부터 <b>{m}</b> 말까지 (일요일·공휴일 제외): <b>{n}일</b>",
    ),
    "month_over": _t(
        "Tháng <b>{m}</b> đã kết thúc (<b>0 ngày</b> còn lại)",
        "<b>{m}</b> has ended (<b>0 days</b> left)",
        "<b>{m}</b> 종료 (잔여 <b>0일</b>)",
    ),
    "no_special_col": _t(
        "Không tìm thấy cột **QUY TRÌNH ĐẶC BIỆT** trong file Excel.",
        "Column **SPECIAL PROCESS (QUY TRÌNH ĐẶC BIỆT)** not found in the Excel file.",
        "Excel 파일에서 **특수 공정 (QUY TRÌNH ĐẶC BIỆT)** 열을 찾을 수 없습니다.",
    ),
    "sp_col": _t("QUY TRÌNH ĐẶC BIỆT", "SPECIAL PROCESS", "특수 공정"),
    "sp_order": _t("ODER THÁNG NÀY", "THIS MONTH ORDER", "당월 오더"),
    "sp_remain": _t("TỔNG REMAIN", "TOTAL REMAIN", "총 잔량"),
    "sp_avg": _t("TRUNG BÌNH (pcs/ngày)", "AVG (pcs/day)", "일평균 (pcs/일)"),
    "dl_export": _t(
        "Tải xuống báo cáo xuất hàng tháng {m} (.xlsx)",
        "Download shipment report {m} (.xlsx)",
        "{m} 출하 보고서 다운로드 (.xlsx)",
    ),
    "weight_label": _t("Định mức trọng lượng (kg/pcs)", "Weight basis (kg/pcs)", "중량 기준 (kg/pcs)"),
    "w_fabric": _t("Fabric Weight (Trọng lượng sợi mộc)", "Fabric Weight (greige yarn weight)", "Fabric Weight (원단 중량)"),
    "w_finish": _t("Weight (Trọng lượng thành phẩm)", "Weight (finished product weight)", "Weight (완제품 중량)"),
    "qty_label": _t("Cơ sở tính lượng sợi cần dùng", "Basis for yarn requirement", "소요 원사량 산정 기준"),
    "q_need": _t("Theo ODER CẦN XUẤT (chỉ tính mã > 0)", "By ORDER TO SHIP (items > 0 only)", "출하 필요 수량 기준 (0 초과 품목만)"),
    "q_order": _t("Theo ODER THÁNG NÀY (Order gốc)", "By THIS MONTH ORDER (original)", "당월 오더 기준 (원 오더)"),
    "yarn_filter": _t("Lọc theo loại sợi (chọn nhiều)", "Filter by yarn type (multi-select)", "원사 종류 필터 (다중 선택)"),
    "yarn_ph": _t("Tất cả loại sợi...", "All yarn types...", "모든 원사 종류..."),
    "yk_need": _t("TỔNG SỢI CẦN DÙNG", "TOTAL YARN REQUIRED", "총 소요 원사"),
    "yk_need_sub": _t("Tháng {m} ({w})", "{m} ({w})", "{m} ({w})"),
    "yk_used": _t("SỢI ĐÃ XUẤT TRONG KỲ", "YARN SHIPPED IN PERIOD", "기간 내 출고 원사"),
    "yk_rem": _t("SỢI CÒN CẦN THÊM", "YARN STILL NEEDED", "추가 필요 원사"),
    "yk_rem_sub": _t("Cần chuẩn bị sản xuất", "To prepare for production", "생산 준비 필요"),
    "yk_rate": _t("TỶ LỆ ĐÃ DÙNG", "USAGE RATE", "사용률"),
    "yk_rate_sub": _t("Sợi đã xuất / Tổng cần dùng", "Yarn shipped / Total required", "출고 원사 / 총 소요량"),
    "yarn_detail": _t(
        "Chi tiết nhu cầu sợi theo từng loại — Tháng {m}",
        "Yarn demand by type — {m}",
        "원사 종류별 소요량 — {m}",
    ),
    "yc_type": _t("LOẠI SỢI", "YARN TYPE", "원사 종류"),
    "yc_items": _t("Số mã hàng", "Items", "품목 수"),
    "yc_qty": _t("SL cần sản xuất (pcs)", "Qty to produce (pcs)", "생산 필요 수량 (pcs)"),
    "yc_shipped": _t("SL thực xuất (pcs)", "Qty shipped (pcs)", "출하 수량 (pcs)"),
    "yc_need_kg": _t("Sợi cần dùng (kg)", "Yarn required (kg)", "소요 원사 (kg)"),
    "yc_used_kg": _t("Sợi đã xuất (kg)", "Yarn shipped (kg)", "출고 원사 (kg)"),
    "yc_rem_kg": _t("Sợi còn cần (kg)", "Yarn remaining (kg)", "잔여 원사 (kg)"),
    "yc_share": _t("Tỷ trọng (%)", "Share (%)", "비중 (%)"),
    "yarn_share_title": _t("Tỷ trọng từng loại sợi ({m})", "Yarn share by type ({m})", "원사 종류별 비중 ({m})"),
    "pie_center_kg": _t("kg cần dùng", "kg required", "kg 소요"),
    "no_yarn": _t("Không có nhu cầu sợi trong tháng này.", "No yarn demand this month.", "이번 달 원사 소요량이 없습니다."),
    "monthly_title": _t(
        "Tổng hợp lượng sợi cần dùng theo từng tháng (kg)",
        "Monthly yarn requirement (kg)",
        "월별 소요 원사량 (kg)",
    ),
    "month_col": _t("THÁNG", "MONTH", "월"),
    "total_kg_col": _t("TỔNG CỘNG (kg)", "TOTAL (kg)", "합계 (kg)"),
    "dl_yarn": _t("Tải xuống báo cáo sử dụng sợi (.xlsx)", "Download yarn usage report (.xlsx)", "원사 사용 보고서 다운로드 (.xlsx)"),
    "welcome_sub": _t(
        "Dán link báo cáo ERP / Google Sheets hoặc tải file Excel, CSV ở thanh bên trái để bắt đầu xem báo cáo",
        "Paste an ERP report / Google Sheets link or upload an Excel or CSV file in the sidebar to start",
        "사이드바에 ERP 보고서 / Google Sheets 링크를 붙여넣거나 Excel, CSV 파일을 업로드하여 시작하세요",
    ),
    "welcome_info": _t(
        "Dán **Link Google Sheets** (đã bật chia sẻ *Bất kỳ ai có đường liên kết -> Người xem*) hoặc chọn chế độ **Tải file Excel (.xlsx)** ở thanh bên trái.",
        "Paste a **Google Sheets link** (sharing set to *Anyone with the link -> Viewer*) or choose **Upload Excel file (.xlsx)** in the sidebar.",
        "사이드바에서 **Google Sheets 링크**(공유: *링크가 있는 모든 사용자 -> 뷰어*)를 붙여넣거나 **Excel 파일 업로드 (.xlsx)**를 선택하세요.",
    ),
}

LANG = "vi"


def t(key, **kw):
    s = TR[key].get(LANG) or TR[key]["vi"]
    return s.format(**kw) if kw else s


# Tên cột nội bộ (giữ nguyên để tính toán) -> khóa dịch hiển thị
COLKEY = {
    "MÃ ERP": "col_erp",
    "TÊN HÀNG": "col_item",
    "MÀU SẮC": "col_color",
    "ODER REMAIN THÁNG TRƯỚC": "col_prev",
    "ODER THÁNG NÀY": "col_order",
    "ODER CẦN XUẤT": "col_need",
    "THỰC XUẤT": "col_exp",
    "REMAIN": "col_rem",
    "Tỷ lệ %": "col_pct",
}
TOTAL_MARK = "TỔNG CỘNG"

# =============================================================================
# GIAO DIỆN & CSS (EXECUTIVE BI DASHBOARD - BẢNG MÀU TƯƠI SÁNG)
# =============================================================================
st.markdown(
    """
    <style>
    html, body, [class*="st-"], .stMarkdown, label, p { font-size: 16px; }
    .stApp {
        background: linear-gradient(180deg, #EAF2FF 0%, #F6F9FF 38%, #FFF8EE 100%);
        background-attachment: fixed;
    }
    .block-container { padding-top: 1.4rem !important; padding-bottom: 2.4rem !important; }

    /* ---------- Nút mở/đóng thanh bên (thanh bên ẩn khi không dùng) ---------- */
    [data-testid="stExpandSidebarButton"], [data-testid="collapsedControl"] button,
    [data-testid="stSidebarCollapseButton"] button {
        background: linear-gradient(135deg, #1D4ED8, #06B6D4) !important;
        color: #FFFFFF !important; border-radius: 12px !important;
        box-shadow: 0 6px 14px rgba(29,78,216,0.30);
    }
    [data-testid="stExpandSidebarButton"] svg, [data-testid="collapsedControl"] svg,
    [data-testid="stSidebarCollapseButton"] svg { color: #FFFFFF !important; fill: #FFFFFF !important; }
    [data-testid="stExpandSidebarButton"]:hover { filter: brightness(1.1); }

    /* ---------- Sidebar ---------- */
    section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #E3EEFF 0%, #EEF6FF 55%, #F4EEFF 100%);
        border-right: 1px solid #C7D9F5;
    }
    section[data-testid="stSidebar"] h2,
    section[data-testid="stSidebar"] h3 {
        color: #1E3A8A; font-weight: 800; font-size: 19px;
        padding-bottom: 4px; border-bottom: 3px solid #38BDF8; display: inline-block;
    }
    section[data-testid="stSidebar"] label p { font-size: 15px; font-weight: 600; color: #1E293B; }

    /* ---------- Banner ---------- */
    .dashboard-header {
        position: relative; overflow: hidden;
        background: linear-gradient(120deg, #0B1F5C 0%, #1D4ED8 48%, #06B6D4 100%);
        padding: 26px 28px; border-radius: 20px; color: #FFFFFF; margin-bottom: 20px;
        box-shadow: 0 10px 28px rgba(29, 78, 216, 0.28);
        display: flex; flex-direction: column; align-items: center; text-align: center; gap: 10px;
    }
    .dashboard-header::before {
        content: ""; position: absolute; right: -60px; top: -80px; width: 260px; height: 260px;
        border-radius: 50%; background: rgba(255,255,255,0.10);
    }
    .dashboard-header::after {
        content: ""; position: absolute; left: -50px; bottom: -90px; width: 220px; height: 220px;
        border-radius: 50%; background: rgba(251,191,36,0.20);
    }
    .dashboard-header > * { position: relative; z-index: 1; }
    .dashboard-title { font-size: 30px; font-weight: 900; letter-spacing: 0.6px; margin: 0; color: #FFFFFF; line-height: 1.2; }
    .dashboard-subtitle { font-size: 16px; color: #DBF4FF; margin-top: 4px; }
    .period-badge {
        background: rgba(255,255,255,0.18); border: 1px solid rgba(255,255,255,0.55);
        padding: 9px 20px; border-radius: 999px; font-size: 15px; font-weight: 700; color: #FFFFFF;
        backdrop-filter: blur(4px);
    }

    /* ---------- Nhãn nhóm ---------- */
    .section-kicker {
        display: flex; align-items: center; justify-content: center; gap: 14px;
        font-size: 14.5px; font-weight: 800; text-transform: uppercase; letter-spacing: 0.9px;
        color: #1E3A8A; margin: 6px 0 12px 0; text-align: center;
    }
    .section-kicker::before, .section-kicker::after {
        content: ""; flex: 1; height: 3px; border-radius: 3px;
        background: linear-gradient(90deg, transparent, #38BDF8);
    }
    .section-kicker::after { background: linear-gradient(90deg, #38BDF8, transparent); }

    /* ---------- Thẻ KPI ---------- */
    .kpi-card {
        position: relative; overflow: hidden; text-align: center; container-type: inline-size;
        background: linear-gradient(135deg, var(--c1), var(--c2));
        border-radius: 18px; padding: 18px 12px 16px 12px; color: #FFFFFF; height: 100%;
        box-shadow: 0 8px 20px -6px var(--c1);
        transition: transform 0.15s ease, box-shadow 0.15s ease;
    }
    .kpi-card::after {
        content: ""; position: absolute; right: -28px; top: -28px; width: 110px; height: 110px;
        border-radius: 50%; background: rgba(255,255,255,0.16);
    }
    .kpi-card:hover { transform: translateY(-3px); box-shadow: 0 14px 26px -8px var(--c1); }
    .kpi-card > * { position: relative; z-index: 1; }
    .kpi-label {
        font-size: 13.5px; font-weight: 800; text-transform: uppercase; letter-spacing: 0.6px;
        color: rgba(255,255,255,0.92); display: block; margin-bottom: 6px;
    }
    .kpi-value { font-size: clamp(17px, 13cqw, 34px); font-weight: 900; color: #FFFFFF; line-height: 1.15; margin-bottom: 4px; white-space: nowrap; }
    .kpi-unit { font-size: 16px; font-weight: 700; color: rgba(255,255,255,0.88); margin-left: 5px; }
    .kpi-sub { font-size: 13px; color: rgba(255,255,255,0.88); margin-top: 3px; }

    /* ---------- Tabs ---------- */
    .stTabs [data-baseweb="tab-list"], [data-testid="stTabs"] [role="tablist"] {
        gap: 8px; background: #FFFFFF; padding: 7px; border-radius: 16px;
        border: 1px solid #D6E4FA; box-shadow: 0 4px 12px rgba(30,64,175,0.08);
        overflow-x: auto; flex-wrap: nowrap; scrollbar-width: none; justify-content: center;
    }
    .stTabs [data-baseweb="tab-list"]::-webkit-scrollbar, [data-testid="stTabs"] [role="tablist"]::-webkit-scrollbar { display: none; }
    .stTabs [data-baseweb="tab"], [data-testid="stTabs"] [role="tab"] {
        border-radius: 11px; padding: 11px 24px; font-weight: 800; font-size: 15.5px;
        letter-spacing: 0.4px; color: #475569; height: auto; white-space: nowrap; background: transparent;
    }
    .stTabs [data-baseweb="tab"]:hover, [data-testid="stTabs"] [role="tab"]:hover { background: #EAF2FF; color: #1D4ED8; }
    .stTabs [aria-selected="true"], [data-testid="stTabs"] [role="tab"][aria-selected="true"] {
        background: linear-gradient(135deg, #1D4ED8, #06B6D4) !important;
        color: #FFFFFF !important; box-shadow: 0 6px 14px rgba(29,78,216,0.30);
    }
    .stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"],
    [data-testid="stTabs"] [data-baseweb="tab-highlight"], [data-testid="stTabs"] [data-baseweb="tab-border"],
    [data-testid="stTabs"] [role="tablist"] > :not([role="tab"]) { display: none !important; }
    [data-testid="stTabs"] [class*="SelectionIndicator"] { display: none !important; }
    [data-testid="stTabs"] [role="tab"] p { font-size: 15.5px; font-weight: 800; color: inherit; margin: 0; }

    /* ---------- Khung trắng ---------- */
    div[data-testid="stVerticalBlockBorderWrapper"] {
        background-color: #FFFFFF; border-radius: 18px !important;
        border: 1px solid #D6E4FA !important; box-shadow: 0 6px 18px rgba(30,64,175,0.07);
        padding: 14px 16px !important;
    }
    div[data-testid="stVerticalBlock"]:has(> div[data-testid="stElementContainer"] h4) {
        background-color: #FFFFFF; border-radius: 18px !important; border: 1px solid #D6E4FA !important;
        box-shadow: 0 6px 18px rgba(30,64,175,0.07); padding: 14px 16px !important;
    }
    div[data-testid="stVerticalBlockBorderWrapper"] h4, .stApp h4 {
        text-align: center; font-size: 19px !important; font-weight: 900 !important;
        color: #1E3A8A; padding: 0 0 12px 0 !important; margin-bottom: 8px; line-height: 1.25;
        background: linear-gradient(90deg, #1D4ED8, #06B6D4) bottom center / 64px 4px no-repeat;
    }

    /* ---------- Bảng HTML căn giữa ---------- */
    .tbl-wrap {
        overflow: auto; border-radius: 14px; border: 1px solid #CFE0F7; background: #FFFFFF;
    }
    table.tbl { border-collapse: separate; border-spacing: 0; width: 100%; min-width: 640px; text-align: center; }
    table.tbl thead th {
        position: sticky; top: 0; z-index: 2; text-align: center; vertical-align: middle;
        background: linear-gradient(135deg, #1E3A8A, #2563EB); color: #FFFFFF;
        font-size: 14px; font-weight: 800; padding: 12px 8px; line-height: 1.25;
        border-right: 1px solid rgba(255,255,255,0.18);
    }
    table.tbl tbody td {
        text-align: center; vertical-align: middle; font-size: 15.5px; color: #0F172A;
        padding: 10px 8px; border-bottom: 1px solid #E6EEF9; white-space: nowrap;
    }
    table.tbl tbody td.neg { color: #DC2626; font-weight: 700; }
    table.tbl tbody tr:hover td { filter: brightness(0.96); }
    table.tbl tr.total td {
        position: sticky; bottom: 0; z-index: 1; background: #FDE68A !important;
        font-weight: 900; color: #111827; border-top: 2px solid #F59E0B;
    }
    .bar { position: relative; min-width: 120px; height: 24px; background: #E2E8F0; border-radius: 999px; overflow: hidden; }
    .bar > span { position: absolute; left: 0; top: 0; bottom: 0; background: linear-gradient(90deg, #06B6D4, #2563EB); border-radius: 999px; }
    .bar > b { position: relative; z-index: 1; font-size: 13.5px; line-height: 24px; color: #0F172A; }

    /* ---------- Chú giải / ghi chú ---------- */
    .legend-row { display: flex; gap: 10px; font-size: 13.5px; margin: 4px 0 12px 0; flex-wrap: wrap; justify-content: center; }
    .legend-row span { background: #F1F5F9; color: #111827; padding: 5px 12px; border-radius: 8px; font-weight: 600; }
    .sw { display: inline-block; width: 12px; height: 12px; border-radius: 3px; margin-right: 7px; vertical-align: -1px; }
    .sum-bar {
        background: linear-gradient(90deg, #FEF3C7, #FDE68A); color: #111827; padding: 11px 16px;
        border-radius: 12px; font-size: 14.5px; font-weight: 700; display: flex; justify-content: space-around;
        flex-wrap: wrap; gap: 8px 16px; border: 1px solid #F59E0B; margin-top: 10px; text-align: center;
    }
    .info-chip {
        text-align: center; padding: 9px 12px; border-radius: 12px; font-size: 14px; margin-bottom: 12px;
        background: #E0F2FE; color: #075985; border: 1px solid #7DD3FC;
    }
    .info-chip.off { background: #F1F5F9; color: #475569; border-color: #CBD5E1; }
    .note-small { text-align: center; font-size: 13px; color: #64748B; margin-top: 6px; }

    /* ---------- Thẻ mã hàng (chế độ Thẻ, mặc định) ---------- */
    .cards-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(300px, 1fr)); gap: 10px; }
    .item-card {
        background: #FFFFFF; border: 1px solid #D6E4FA; border-left: 5px solid var(--tone, #94A3B8);
        border-radius: 12px; padding: 9px 11px; text-align: center; min-width: 0;
        box-shadow: 0 2px 8px rgba(30,64,175,0.07);
    }
    .item-row { display: flex; align-items: center; gap: 7px; flex-wrap: nowrap; min-width: 0; }
    .item-erp {
        flex: 0 0 auto; font-size: 12.5px; font-weight: 800; color: #1E3A8A;
        background: #E8F0FE; padding: 2px 7px; border-radius: 6px;
    }
    .item-name {
        flex: 1 1 auto; min-width: 0; font-size: 14.5px; font-weight: 800; color: #0F172A;
        white-space: nowrap; overflow: hidden; text-overflow: ellipsis; text-align: left;
    }
    .item-color {
        flex: 0 1 auto; max-width: 78px; font-size: 12.5px; color: #475569; font-weight: 600;
        white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
    }
    .item-pct {
        flex: 0 0 auto; font-size: 13px; font-weight: 900; color: #0F172A;
        background: var(--tone-bg, #E5E7EB); padding: 2px 9px; border-radius: 999px;
    }
    .item-bar { height: 6px; background: #E2E8F0; border-radius: 999px; margin: 8px 0 7px 0; overflow: hidden; }
    .item-bar > span { display: block; height: 100%; background: var(--tone, #2563EB); border-radius: 999px; }
    .item-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 6px; }
    .item-grid div { background: #F1F6FE; border-radius: 8px; padding: 4px 2px; }
    .item-grid b { display: block; font-size: 14.5px; color: #0F172A; line-height: 1.2; }
    .item-grid small { font-size: 10.5px; color: #64748B; text-transform: uppercase; letter-spacing: 0.3px; }

    .item-card { transition: transform 0.12s ease, box-shadow 0.12s ease; }
    .item-card:hover { transform: translateY(-2px); box-shadow: 0 8px 18px rgba(30,64,175,0.16); }
    .count-badge { text-align: center; font-size: 13.5px; font-weight: 700; color: #475569; margin: 2px 0 10px 0; }
    .updated-note { font-size: 13px; color: #DBF4FF; opacity: 0.92; }

    /* ---------- Nút tải xuống ---------- */
    .stDownloadButton { display: flex; justify-content: center; }
    .stDownloadButton button {
        background: linear-gradient(135deg, #1D4ED8, #06B6D4); color: #FFFFFF; border: none;
        font-weight: 800; font-size: 16px; padding: 0.7rem 1.8rem; border-radius: 14px;
        box-shadow: 0 8px 18px rgba(29,78,216,0.28);
    }
    .stDownloadButton button:hover { filter: brightness(1.08); color: #FFFFFF; }

    div[data-testid="stElementContainer"]:has(.kpi-row-marker) { display: none; }
    div[data-testid="stRadio"] > div[role="radiogroup"] { justify-content: center; }

    /* ===== TABLET ===== */
    @media (max-width: 992px) {
        .dashboard-title { font-size: 25px; }
        .kpi-value { font-size: 29px; }
    }

    /* ===== ĐIỆN THOẠI ===== */
    @media (max-width: 768px) {
        .block-container { padding: 0.8rem 0.65rem 1.5rem 0.65rem !important; }
        .dashboard-header { padding: 18px 14px; border-radius: 16px; }
        .dashboard-title { font-size: 20px; }
        .dashboard-subtitle { font-size: 13.5px; }
        .period-badge { font-size: 13px; padding: 7px 14px; }
        div[data-testid="stElementContainer"]:has(.kpi-row-marker) + div[data-testid="stHorizontalBlock"] {
            flex-wrap: wrap !important; gap: 0.6rem !important;
        }
        div[data-testid="stElementContainer"]:has(.kpi-row-marker) + div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"],
        div[data-testid="stElementContainer"]:has(.kpi-row-marker) + div[data-testid="stHorizontalBlock"] > div[data-testid="column"] {
            flex: 1 1 calc(50% - 0.6rem) !important; min-width: calc(50% - 0.6rem) !important;
            width: calc(50% - 0.6rem) !important;
        }
        .kpi-card { padding: 14px 8px 12px 8px; border-radius: 14px; }
        .kpi-label { font-size: 11.5px; }
        .kpi-value { font-size: 23px; }
        .kpi-unit { font-size: 13px; }
        .kpi-sub { font-size: 11.5px; }
        .section-kicker { font-size: 12.5px; gap: 8px; }
        .stTabs [data-baseweb="tab"] { padding: 9px 14px; font-size: 13.5px; }
        div[data-testid="stVerticalBlockBorderWrapper"] { padding: 10px 8px !important; }
        div[data-testid="stVerticalBlockBorderWrapper"] h4 { font-size: 16.5px !important; }
        table.tbl tbody td { font-size: 14px; padding: 9px 6px; }
        .stDownloadButton button { width: 100%; }
    }
    @media (max-width: 380px) {
        div[data-testid="stElementContainer"]:has(.kpi-row-marker) + div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"],
        div[data-testid="stElementContainer"]:has(.kpi-row-marker) + div[data-testid="stHorizontalBlock"] > div[data-testid="column"] {
            flex: 1 1 100% !important; min-width: 100% !important; width: 100% !important;
        }
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# =============================================================================
# TIỆN ÍCH GIAO DIỆN
# =============================================================================
CHART_COLORS = [
    "#2563EB", "#06B6D4", "#10B981", "#F59E0B",
    "#EF4444", "#8B5CF6", "#EC4899", "#64748B",
]
MONTH_PALETTE = [
    "#06B6D4", "#2563EB", "#8B5CF6", "#EC4899", "#F59E0B", "#10B981",
    "#EF4444", "#14B8A6", "#6366F1", "#F97316", "#84CC16", "#64748B",
]
PLOT_CONFIG = {"displayModeBar": False}


def _has_width(fn):
    try:
        return "width" in inspect.signature(fn).parameters
    except (TypeError, ValueError):
        return False


# use_container_width đã bị loại bỏ ở Streamlit mới -> tự chọn tham số phù hợp phiên bản
STRETCH_PLOT = {"width": "stretch"} if _has_width(st.plotly_chart) else {"use_container_width": True}
STRETCH_BTN = {"width": "stretch"} if _has_width(st.button) else {"use_container_width": True}
CARDS_STEP = 60

THEMES = {
    "blue": ("#1D4ED8", "#3B82F6"),
    "green": ("#059669", "#34D399"),
    "amber": ("#D97706", "#FBBF24"),
    "violet": ("#7C3AED", "#A78BFA"),
    "red": ("#DC2626", "#FB7185"),
    "cyan": ("#0891B2", "#22D3EE"),
    "teal": ("#0D9488", "#2DD4BF"),
}


def style_fig(fig, height=360, legend_bottom=True):
    """Định dạng thống nhất cho mọi biểu đồ."""
    fig.update_layout(
        height=height,
        margin=dict(t=16, b=12, l=8, r=8),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Inter, Segoe UI, Roboto, sans-serif", size=14, color="#1E293B"),
        hoverlabel=dict(bgcolor="#0F172A", font=dict(color="#FFFFFF", size=14), bordercolor="#0F172A"),
        colorway=CHART_COLORS,
    )
    if legend_bottom:
        fig.update_layout(
            legend=dict(
                orientation="h", y=-0.1, x=0.5, xanchor="center",
                font=dict(size=13.5), bgcolor="rgba(0,0,0,0)",
            )
        )
    return fig


def kpi_row_marker():
    """Đánh dấu hàng KPI kế tiếp để CSS xếp 2 thẻ / hàng trên điện thoại."""
    st.markdown('<span class="kpi-row-marker"></span>', unsafe_allow_html=True)


def render_kpi_card(label, value, unit="", theme="blue", sub=""):
    c1, c2 = THEMES[theme]
    unit_html = f'<span class="kpi-unit">{unit}</span>' if unit else ""
    sub_html = f'<div class="kpi-sub">{sub}</div>' if sub else ""
    st.markdown(
        f'<div class="kpi-card" style="--c1:{c1}; --c2:{c2};">'
        f'<span class="kpi-label">{label}</span>'
        f'<div class="kpi-value">{value}{unit_html}</div>'
        f"{sub_html}</div>",
        unsafe_allow_html=True,
    )


def html_table(df, headers=None, fmt=None, row_style=None, raw_cols=(), max_height=None, is_total=None):
    """Bảng HTML căn giữa, cỡ chữ lớn, tiêu đề cố định, cuộn ngang trên điện thoại."""
    headers = headers or {}
    fmt = fmt or {}
    cols = list(df.columns)
    head = "".join(f"<th>{html.escape(str(headers.get(c, c)))}</th>" for c in cols)
    columns = [df[c].tolist() for c in cols]
    total_label = t("total_label")
    body = []
    for row_vals in zip(*columns):
        r = dict(zip(cols, row_vals))
        total = bool(is_total(r)) if is_total else False
        style = row_style(r) if (row_style and not total) else ""
        cells = []
        for c, v in zip(cols, row_vals):
            cls = ""
            if c in raw_cols and c in fmt:
                txt = fmt[c](v)
            elif isinstance(v, numbers.Number) and not isinstance(v, bool):
                if pd.isna(v):
                    txt = "-"
                else:
                    f = fmt.get(c)
                    txt = f(v) if callable(f) else (f.format(v) if f else f"{v:,.0f}")
                    if v < 0:
                        cls = ' class="neg"'
            else:
                sv = str(v)
                txt = html.escape(total_label if sv == TOTAL_MARK else sv)
            cells.append(f"<td{cls}>{txt}</td>")
        tr_attr = ' class="total"' if total else (f' style="background:{style};"' if style else "")
        body.append(f"<tr{tr_attr}>{''.join(cells)}</tr>")
    h = f"max-height:{max_height}px;" if max_height else ""
    return (
        f'<div class="tbl-wrap" style="{h}"><table class="tbl"><thead><tr>{head}</tr></thead>'
        f'<tbody>{"".join(body)}</tbody></table></div>'
    )


def pct_row_bg(row):
    """Màu nền dòng theo Tỷ lệ % hiển thị."""
    pct_str = str(row["Tỷ lệ %"]).strip()
    if pct_str == "-":
        return "#E5E7EB"
    try:
        return "#FCE7F3" if float(pct_str.replace("%", "")) <= 100 else "#E0F2FE"
    except ValueError:
        return "#E5E7EB"


def render_item_cards(df, max_cards=CARDS_STEP):
    """Thẻ mã hàng theo ĐÚNG thứ tự của df (mặc định = thứ tự trong file gốc)."""
    if df.empty:
        st.info(t("cards_empty"))
        return
    shown = df.head(max_cards)
    lbl_need, lbl_exp, lbl_rem = t("card_need"), t("card_exp"), t("card_rem")
    parts = []
    for erp, nm, col, pct_str, need, exp, rem in zip(
        shown["MÃ ERP"].tolist(), shown["TÊN HÀNG"].tolist(), shown["MÀU SẮC"].tolist(),
        shown["Tỷ lệ %"].tolist(), shown["ODER CẦN XUẤT"].tolist(),
        shown["THỰC XUẤT"].tolist(), shown["REMAIN"].tolist(),
    ):
        pct_str = str(pct_str).strip()
        if pct_str == "-":
            tone, tone_bg, width = "#94A3B8", "#E5E7EB", 0
        else:
            try:
                pv = float(pct_str.replace("%", ""))
            except ValueError:
                pv = 0.0
            width = min(max(pv, 0), 100)
            tone, tone_bg = ("#0EA5E9", "#E0F2FE") if pv > 100 else ("#EC4899", "#FCE7F3")
        name = html.escape(str(nm))
        color = html.escape(str(col))
        parts.append(
            f'<div class="item-card" style="--tone:{tone}; --tone-bg:{tone_bg};">'
            f'<div class="item-row">'
            f'<span class="item-erp">{html.escape(str(erp))}</span>'
            f'<span class="item-name" title="{name}">{name}</span>'
            f'<span class="item-color" title="{color}">{color}</span>'
            f'<span class="item-pct">{pct_str}</span></div>'
            f'<div class="item-bar"><span style="width:{width}%;"></span></div>'
            f'<div class="item-grid">'
            f'<div><b>{int(need):,}</b><small>{lbl_need}</small></div>'
            f'<div><b>{int(exp):,}</b><small>{lbl_exp}</small></div>'
            f'<div><b>{int(rem):,}</b><small>{lbl_rem}</small></div>'
            f"</div></div>"
        )
    st.markdown(f'<div class="cards-grid">{"".join(parts)}</div>', unsafe_allow_html=True)


def _more_cards():
    st.session_state["cards_limit"] = st.session_state.get("cards_limit", CARDS_STEP) + CARDS_STEP


@st.cache_data(show_spinner=False)
def build_shipment_xlsx(table_df_with_total, sp_df, display_cols, m_code, lang):
    """Dựng file Excel báo cáo xuất hàng (được cache để không dựng lại ở mỗi lần tương tác)."""
    buffer = io.BytesIO()
    export_headers = {c: t(COLKEY[c]) for c in display_cols}
    export_df = table_df_with_total.copy()
    export_df.loc[export_df["MÃ ERP"] == TOTAL_MARK, "MÃ ERP"] = t("total_label")
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        sheet_exp_name = f"Report_{m_code}"
        export_df.rename(columns=export_headers).to_excel(writer, index=False, sheet_name=sheet_exp_name)
        ws = writer.sheets[sheet_exp_name]
        fill_gray = PatternFill(start_color="E5E7EB", end_color="E5E7EB", fill_type="solid")
        fill_pink = PatternFill(start_color="FCE7F3", end_color="FCE7F3", fill_type="solid")
        fill_blue = PatternFill(start_color="E0F2FE", end_color="E0F2FE", fill_type="solid")
        fill_total = PatternFill(start_color="FDE68A", end_color="FDE68A", fill_type="solid")
        bold_font = Font(bold=True)
        center = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for col_idx in range(1, len(display_cols) + 1):
            ws.cell(row=1, column=col_idx).alignment = center
            ws.cell(row=1, column=col_idx).font = bold_font
            ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = 18

        erp_list = table_df_with_total["MÃ ERP"].tolist()
        pct_list = table_df_with_total["Tỷ lệ %"].tolist()
        for idx_row, (erp, pct_raw) in enumerate(zip(erp_list, pct_list)):
            excel_row = idx_row + 2
            is_tot = erp == TOTAL_MARK
            if is_tot:
                row_fill = fill_total
            else:
                pct_str = str(pct_raw).strip()
                if pct_str == "-":
                    row_fill = fill_gray
                else:
                    try:
                        row_fill = fill_pink if float(pct_str.replace("%", "")) <= 100 else fill_blue
                    except ValueError:
                        row_fill = fill_gray
            for col_idx in range(1, len(display_cols) + 1):
                cell = ws.cell(row=excel_row, column=col_idx)
                cell.fill = row_fill
                cell.alignment = center
                if is_tot:
                    cell.font = bold_font

        sp_export = sp_df.copy()
        sp_export.loc[sp_export["QUY TRÌNH ĐẶC BIỆT"] == TOTAL_MARK, "QUY TRÌNH ĐẶC BIỆT"] = t("total_label")
        sp_export.rename(columns={
            "QUY TRÌNH ĐẶC BIỆT": t("sp_col"),
            "ODER THÁNG NÀY (pcs)": t("sp_order"),
            "TỔNG REMAIN (pcs)": t("sp_remain"),
            "TRUNG BÌNH (pcs/ngày)": t("sp_avg"),
        }).to_excel(writer, index=False, sheet_name="Special_Process")
    return buffer.getvalue()


@st.cache_data(show_spinner=False)
def build_yarn_xlsx(yarn_cur_summary, pivot_yarn_display, pivot_headers, m_code, lang):
    """Dựng file Excel báo cáo sợi (cache theo dữ liệu + ngôn ngữ)."""
    yarn_buf = io.BytesIO()
    yarn_export = yarn_cur_summary.rename(columns={
        "LOẠI SỢI": t("yc_type"), "Số mã hàng": t("yc_items"),
        "SL cần sản xuất (pcs)": t("yc_qty"), "SL thực xuất (pcs)": t("yc_shipped"),
        "Sợi cần dùng (kg)": t("yc_need_kg"), "Sợi đã xuất (kg)": t("yc_used_kg"),
        "Sợi còn cần (kg)": t("yc_rem_kg"), "Tỷ trọng (%)": t("yc_share"),
    })
    pivot_export = pivot_yarn_display.copy()
    pivot_export.loc[pivot_export["LOẠI SỢI"] == TOTAL_MARK, "LOẠI SỢI"] = t("total_label")
    pivot_export = pivot_export.rename(columns=pivot_headers)
    with pd.ExcelWriter(yarn_buf, engine="openpyxl") as writer:
        yarn_export.to_excel(writer, index=False, sheet_name=f"Yarn_Detail_{m_code}")
        pivot_export.to_excel(writer, index=False, sheet_name="Monthly_Summary")
    return yarn_buf.getvalue()


# =============================================================================
# CẤU HÌNH THÁNG / NGÀY LỄ
# =============================================================================
# Danh sách tháng được ĐỌC TỰ ĐỘNG từ tiêu đề cột trong file gốc (NOV, DEC, JAN, ...).
# Chèn thêm cột tháng mới vào file gốc là báo cáo tự nhận. Biến này được gán lại sau khi đọc file.
MONTH_ORDER = ["NOV", "DEC", "JAN", "FEB", "MAR"]
MONTH_META = {}  # mã tháng -> (năm, tháng); được gán lại sau khi đọc file

# Chỉ dùng khi file KHÔNG có tên tháng ở dòng tiêu đề (mẫu cũ, vị trí cột cố định)
LEGACY_MONTHS = [
    {"code": "NOV", "year": 2026, "month": 11},
    {"code": "DEC", "year": 2026, "month": 12},
    {"code": "JAN", "year": 2027, "month": 1},
    {"code": "FEB", "year": 2027, "month": 2},
]
MONTH_ABBR = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"]
_MONTH_RE = re.compile(r"^(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[A-Z]*\.?$")
_THANG_RE = re.compile(r"^(?:THÁNG|THANG|T)\s*0?(\d{1,2})$")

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
INVOICE_CONFIG_FILE = "invoice_link.txt"


def load_saved_link(path: str) -> str:
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return f.read().strip()
        except Exception:
            return ""
    return ""


def save_link_to(path: str, url: str):
    try:
        with open(path, "w", encoding="utf-8") as f:
            f.write(url.strip())
    except Exception:
        pass


def load_saved_gsheet_url() -> str:
    return load_saved_link(GSHEET_CONFIG_FILE)


def save_gsheet_url(url: str):
    save_link_to(GSHEET_CONFIG_FILE, url)


def parse_google_link(url: str, bare_kind: str = "sheet"):
    """Nhận dạng link Google: ("sheet", id) cho Google Sheets, ("drive", id) cho file lưu trên Drive.
    Dán trực tiếp ID thì coi là loại bare_kind. Không nhận ra -> None."""
    u = (url or "").strip()
    if not u:
        return None
    m = re.search(r"/spreadsheets/d/([\w-]+)", u)
    if m:
        return "sheet", m.group(1)
    m = (re.search(r"drive\.google\.com/file/d/([\w-]+)", u)
         or re.search(r"drive\.google\.com/(?:open|uc)\?(?:[^#\s]*&)?id=([\w-]+)", u)
         or re.search(r"drive\.usercontent\.google\.com/download\?(?:[^#\s]*&)?id=([\w-]+)", u))
    if m:
        return "drive", m.group(1)
    if re.fullmatch(r"[\w-]{20,}", u):
        return bare_kind, u
    return None


def extract_gsheet_id(url: str):
    ref = parse_google_link(url)
    return ref[1] if ref else None


def _http_get(url: str, timeout: int = 40) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read()


def _looks_html(b: bytes) -> bool:
    return b.lstrip()[:15].lower().startswith((b"<!doctype", b"<html"))


@st.cache_data(ttl=300, show_spinner=False)
def fetch_google_file(ref: str):
    """Tải file từ Google: ref = 'sheet:<id>' (xuất xlsx) hoặc 'drive:<id>' (file bất kỳ lưu trên Drive, vd .xlsx/.csv).
    Trả về (bytes, giờ tải, md5)."""
    kind, fid = ref.split(":", 1)
    if kind == "sheet":
        data_bytes = _http_get(f"https://docs.google.com/spreadsheets/d/{fid}/export?format=xlsx", 25)
        if data_bytes[:2] != b"PK":   # Google trả về trang đăng nhập thay vì file xlsx
            raise PermissionError("gsheet_not_shared")
    else:
        data_bytes = _http_get(f"https://drive.google.com/uc?export=download&id={fid}")
        if _looks_html(data_bytes):   # có thể là trang xác nhận: thử máy chủ tải trực tiếp
            data_bytes = _http_get(f"https://drive.usercontent.google.com/download?id={fid}&export=download&confirm=t")
        if _looks_html(data_bytes) or not data_bytes:
            raise PermissionError("drive_not_shared")
    return data_bytes, datetime.now().strftime("%H:%M:%S %d/%m/%Y"), hashlib.md5(data_bytes).hexdigest()


def mask_key(text) -> str:
    """Che key API trong mọi thông báo lỗi (key là chìa khoá vào dữ liệu của cả phòng)."""
    return re.sub(r"(key=)[^&\s]+", r"\1***", str(text), flags=re.I)


def default_erp_url() -> str:
    """Link ERP mặc định lấy từ st.secrets / biến môi trường ERP_REPORT_URL (không đưa key vào mã nguồn)."""
    val = ""
    try:
        val = st.secrets.get("ERP_REPORT_URL", "")
    except Exception:
        val = ""
    return str(val or os.environ.get("ERP_REPORT_URL", "")).strip()


def normalize_erp_url(url: str):
    """Chuẩn hoá link Report API theo hướng dẫn: ép &format=csv, bỏ tham số để trống.
    Trả về (url_mới | None, danh_sách_cảnh_báo)."""
    parts = urlsplit(url.strip())
    if parts.scheme not in ("http", "https") or not parts.netloc:
        return None, [("erp_bad_link", {})]
    warns = []
    if parts.path in ("", "/"):
        warns.append(("erp_list_page", {}))
    kept, dropped, fmt_ok = [], [], False
    for k, v in parse_qsl(parts.query, keep_blank_values=True):
        if k == "format":
            fmt_ok = v == "csv"
            continue
        if v == "":
            dropped.append(k)
            continue
        kept.append((k, v))
    if dropped:
        warns.append(("erp_empty_param", {"p": ", ".join(dropped)}))
    if not fmt_ok:
        warns.append(("erp_format_forced", {}))
    kept.append(("format", "csv"))
    new_url = urlunsplit((parts.scheme, parts.netloc, parts.path, urlencode(kept), ""))
    return new_url, warns


@st.cache_data(ttl=60, show_spinner=False)
def fetch_erp_bytes(url: str):
    """Tải CSV từ Report API của ERP (máy chủ cũng giữ kết quả tạm 60 giây nên cache 60 giây)."""
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0", "Accept": "text/csv,*/*"})
    with urllib.request.urlopen(req, timeout=25) as resp:
        data_bytes = resp.read()
    head = data_bytes[:300].lstrip(b"\xef\xbb\xbf \r\n\t").lower()
    if head.startswith(b"<!doctype") or head.startswith(b"<html"):
        raise ValueError("erp_not_csv")
    if not data_bytes.strip():
        raise ValueError("erp_empty")
    fetched_time = datetime.now().strftime("%H:%M:%S %d/%m/%Y")
    return data_bytes, fetched_time, hashlib.md5(data_bytes).hexdigest()


def _fmt_date_like(sample: str, d: date) -> str:
    """Định dạng ngày d giống mẫu sample đang có trong link (yyyy-mm-dd, yyyymmdd hoặc mm/dd/yyyy)."""
    sample = (sample or "").strip()
    if re.fullmatch(r"\d{8}", sample):
        return d.strftime("%Y%m%d")
    if re.fullmatch(r"\d{1,2}/\d{1,2}/\d{4}", sample):
        return d.strftime("%m/%d/%Y")
    return d.strftime("%Y-%m-%d")


def set_erp_date_range(url: str, d_from: date, d_to: date) -> str:
    """Đặt tham số SDATE/EDATE của link ERP (giữ nguyên định dạng ngày đang dùng trong link)."""
    parts = urlsplit(url)
    pairs = parse_qsl(parts.query, keep_blank_values=True)
    sample = {k.lower(): v for k, v in pairs}
    out, seen = [], set()
    for k, v in pairs:
        kl = k.lower()
        if kl == "sdate":
            out.append((k, _fmt_date_like(v, d_from)))
            seen.add("sdate")
        elif kl == "edate":
            out.append((k, _fmt_date_like(v, d_to)))
            seen.add("edate")
        else:
            out.append((k, v))
    if "sdate" not in seen:
        out.append(("SDATE", _fmt_date_like(sample.get("sdate", ""), d_from)))
    if "edate" not in seen:
        out.append(("EDATE", _fmt_date_like(sample.get("edate", ""), d_to)))
    return urlunsplit((parts.scheme, parts.netloc, parts.path, urlencode(out), ""))


class InvoiceFormatError(ValueError):
    def __init__(self, missing):
        super().__init__("invoice columns missing: " + ", ".join(missing))
        self.missing = list(missing)


INVOICE_COLS = {"itemcode": "ItemCode", "dateinvoice": "DateInvoice", "pcsqty": "PcsQty"}


def norm_item_code(v) -> str:
    """Chuẩn hoá mã hàng để đối chiếu: bỏ khoảng trắng, đuôi .0 và các số 0 đứng đầu (008899 == 8899)."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    s_ = str(v).strip().upper()
    if s_ in ("", "NAN", "NONE", "NULL"):
        return ""
    if re.fullmatch(r"\d+\.0+", s_):
        s_ = s_.split(".")[0]
    return s_.lstrip("0") or "0"


@st.cache_data(show_spinner=False)
def parse_invoice_bytes(file_bytes: bytes):
    """Đọc báo cáo hóa đơn xuất hàng của ERP (CSV hoặc Excel). Chỉ dùng 3 cột:
    ItemCode (mã hàng), DateInvoice (ngày xuất), PcsQty (số lượng pcs).
    Trả về (bảng [code, day, qty] đã cộng gộp theo mã + ngày, thống kê)."""
    if file_bytes[:2] == b"PK":
        raw = pd.read_excel(io.BytesIO(file_bytes), dtype=str).fillna("")
    else:
        try:
            text = file_bytes.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = file_bytes.decode("cp1252", errors="replace")
        raw = pd.read_csv(io.StringIO(text), dtype=str, keep_default_na=False)
    names = {re.sub(r"[^a-z0-9]", "", str(c).lower()): c for c in raw.columns}
    missing = [label for key, label in INVOICE_COLS.items() if key not in names]
    if missing:
        raise InvoiceFormatError(missing)
    inv = pd.DataFrame({
        "code": raw[names["itemcode"]].map(norm_item_code),
        "d_raw": raw[names["dateinvoice"]].astype(str).str.strip(),
        "q_raw": raw[names["pcsqty"]].astype(str).str.replace(",", "", regex=False).str.strip(),
    })
    day = pd.to_datetime(inv["d_raw"], format="%Y%m%d", errors="coerce")
    left = day.isna() & (inv["d_raw"] != "")
    if left.any():
        import warnings
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            day[left] = pd.to_datetime(inv.loc[left, "d_raw"], errors="coerce")
    inv["day"] = day.dt.normalize()
    inv["qty"] = pd.to_numeric(inv["q_raw"], errors="coerce")
    bad = inv["day"].isna() | inv["qty"].isna() | (inv["code"] == "")
    stats = {
        "rows": int(len(inv)),
        "bad_rows": int(bad.sum()),
        "d_min": inv.loc[~bad, "day"].min() if (~bad).any() else None,
        "d_max": inv.loc[~bad, "day"].max() if (~bad).any() else None,
    }
    good = inv.loc[~bad, ["code", "day", "qty"]]
    grouped = good.groupby(["code", "day"], as_index=False)["qty"].sum()
    return grouped, stats


def split_item_codes(v) -> list:
    """Một ô ERP SW CODE có thể chứa nhiều mã ngăn bởi ; , | hoặc khoảng trắng (vd '8970;014652').
    Trả về danh sách mã đã chuẩn hoá, không trùng, giữ thứ tự."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return []
    out = []
    for part in re.split(r"[;,|\s]+", str(v)):
        c = norm_item_code(part)
        if c and c not in out:
            out.append(c)
    return out


def build_daily_from_invoices(grouped, df_info):
    """Ghép số xuất theo ItemCode (so với ERP SW CODE) và ngày DateInvoice vào đúng dòng của df_info.
    Trả về (df_daily: mỗi cột là một ngày yyyy-mm-dd, cùng chỉ mục với df_info, thống kê)."""
    # Mỗi dòng báo cáo có thể có nhiều mã (8970;014652): số xuất của dòng = TỔNG PcsQty của tất cả các mã đó.
    pairs = (
        pd.DataFrame({"row": df_info.index, "code": df_info["ERP SW CODE"].map(split_item_codes)})
        .explode("code")
        .dropna(subset=["code"])
        .drop_duplicates("code")                  # một mã chỉ thuộc về dòng đầu tiên chứa nó
    )
    in_list = grouped["code"].isin(set(pairs["code"]))
    matched = grouped[in_list].merge(pairs, on="code")
    if matched.empty:
        daily = pd.DataFrame(index=df_info.index)
    else:
        pv = matched.assign(day=matched["day"].dt.strftime("%Y-%m-%d")).pivot_table(
            index="row", columns="day", values="qty", aggfunc="sum", fill_value=0.0
        )
        pv = pv.reindex(sorted(pv.columns), axis=1)
        daily = pv.reindex(df_info.index).fillna(0.0)
    un = grouped[~in_list]
    stats = {
        "matched_items": int(matched["row"].nunique()),   # số dòng báo cáo có số xuất
        "matched_pcs": float(matched["qty"].sum()),
        "unmatched_items": int(un["code"].nunique()),
        "unmatched_pcs": float(un["qty"].sum()),
    }
    return daily, stats


def parse_csv_raw(file_bytes: bytes) -> pd.DataFrame:
    """Đọc CSV (UTF-8, có/không BOM) thành lưới thô giống cách đọc Excel (header=None)."""
    try:
        text = file_bytes.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = file_bytes.decode("utf-8", errors="replace")
    rows = list(csv.reader(io.StringIO(text)))
    width = max((len(r) for r in rows), default=0)
    grid = [
        [(c if c.strip() != "" else None) for c in r] + [None] * (width - len(r))
        for r in rows
    ]
    return pd.DataFrame(grid, dtype=object)


@st.cache_data
def get_sheet_names_from_bytes(file_bytes: bytes):
    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    return xls.sheet_names


def parse_month_cell(v):
    """Nhận ra ô tiêu đề là tên tháng (NOV, Dec, MARCH, 'THÁNG 3', 'T3'...). Trả về số tháng 1-12 hoặc None."""
    if v is None or isinstance(v, (datetime, date)):
        return None
    if isinstance(v, float) and pd.isna(v):
        return None
    txt = str(v).strip().upper()
    m = _MONTH_RE.match(txt)
    if m:
        return MONTH_ABBR.index(m.group(1)) + 1
    m = _THANG_RE.match(txt)
    if m and 1 <= int(m.group(1)) <= 12:
        return int(m.group(1))
    return None


def detect_month_blocks(raw_df):
    """Tìm khối cột ORDER theo tháng và khối cột XUẤT HÀNG theo tháng từ dòng tiêu đề (dòng 3).
    Hai khối có thể nằm sát nhau, nên tách bằng: (1) nhãn nhóm ở dòng 2 đổi (vd 'ODER THEO THÁNG' ->
    'BÁO CÁO XUẤT HÀNG THEO THÁNG'), hoặc (2) tên tháng lặp lại (NOV xuất hiện lần nữa).
    Chèn thêm cột tháng vào khối nào thì khối đó dài ra.
    Trả về (order_run, export_run), mỗi phần tử là (chỉ_số_cột, số_tháng); None nếu không nhận ra."""
    hdr = raw_df.iloc[2]
    grp = raw_df.iloc[1] if raw_df.shape[0] > 1 else None

    def label_at(i):
        if grp is None:
            return ""
        v = grp.iloc[i]
        return "" if (v is None or (isinstance(v, float) and pd.isna(v))) else str(v).strip().upper()

    runs, cur, cur_label = [], [], ""
    for i in range(4, raw_df.shape[1]):
        mn = parse_month_cell(hdr.iloc[i])
        if not mn:
            if cur:
                runs.append(cur)
                cur, cur_label = [], ""
            continue
        lbl = label_at(i)
        if cur and ((lbl and cur_label and lbl != cur_label) or mn in {m for _, m in cur}):
            runs.append(cur)
            cur, cur_label = [], ""
        if not cur:
            cur_label = lbl
        elif not cur_label:
            cur_label = lbl   # cột chèn thêm ở đầu khối có thể chưa có nhãn nhóm
        cur.append((i, mn))
    if cur:
        runs.append(cur)
    if not runs:
        return None
    return runs[0], (runs[1] if len(runs) > 1 else [])


def assign_years(month_nums, ref_date):
    """Suy ra năm của từng tháng: sang tháng nhỏ hơn hoặc bằng tháng trước (DEC -> JAN) thì tăng 1 năm.
    Năm bắt đầu được chọn sao cho dải tháng chứa tháng hiện tại (hoặc gần tháng hiện tại nhất)."""
    ref_i = ref_date.year * 12 + ref_date.month - 1
    best = None
    for y0 in (ref_date.year - 1, ref_date.year, ref_date.year + 1):
        years = [y0]
        for k in range(1, len(month_nums)):
            years.append(years[-1] + (1 if month_nums[k] <= month_nums[k - 1] else 0))
        first_i = years[0] * 12 + month_nums[0] - 1
        last_i = years[-1] * 12 + month_nums[-1] - 1
        dist = 0 if first_i <= ref_i <= last_i else min(abs(ref_i - first_i), abs(ref_i - last_i))
        key = (dist, abs(ref_i - first_i))
        if best is None or key < best[0]:
            best = (key, years)
    return best[1]


@st.cache_data
def load_and_clean_data(file_bytes: bytes, sheet_name: str, is_csv: bool = False, ref_day: str = ""):
    if is_csv:
        raw_df = parse_csv_raw(file_bytes)
    else:
        raw_df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet_name, header=None)
    header_row2 = raw_df.iloc[2]
    data = raw_df.iloc[3:].copy()

    # ---- Khối tháng: tự phát hiện từ tiêu đề; không có thì dùng bố cục cũ (vị trí cột cố định) ----
    blocks = detect_month_blocks(raw_df)
    if blocks is not None:
        order_run, export_run = blocks
        export_by_month = {}
        for ci, mn in export_run:
            export_by_month.setdefault(mn, ci)
        month_defs = [
            {"month": mn, "order_col": ci, "export_col": export_by_month.get(mn)}
            for ci, mn in order_run
        ]
    else:
        month_defs = [
            {"month": m["month"], "order_col": 8 + k, "export_col": 12 + k, "year": m["year"], "code": m["code"]}
            for k, m in enumerate(LEGACY_MONTHS)
        ]

    # Năm của từng tháng suy ra từ ngày hôm nay (số xuất hàng nay lấy từ ERP, không đọc cột xuất nhập tay)
    if blocks is not None:
        ref = pd.Timestamp(ref_day) if ref_day else pd.Timestamp(date.today())
        years = assign_years([m["month"] for m in month_defs], ref)
        used = set()
        for m, y in zip(month_defs, years):
            code = MONTH_ABBR[m["month"] - 1]
            if code in used:
                code = f"{code}{y % 100:02d}"
            used.add(code)
            m["year"], m["code"] = y, code

    fixed_cols = {
        0: "ERP SW CODE", 1: "New ERP Code", 2: "Item Name", 3: "Color",
        4: "Weight (kg/pcs)", 5: "Fabric Weight", 6: "Yarn", 7: "REMAIN_INIT",
    }
    df_info = data.iloc[:, :8].rename(columns=fixed_cols).copy()
    for m in month_defs:
        df_info[f"Order_{m['code']}"] = data.iloc[:, m["order_col"]]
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

    num_cols = ["Weight (kg/pcs)", "Fabric Weight", "REMAIN_INIT"]
    for m in month_defs:
        num_cols.append(f"Order_{m['code']}")
    for col in num_cols:
        df_info[col] = pd.to_numeric(df_info[col], errors="coerce").fillna(0)

    df_info["ERP SW CODE"] = (
        df_info["ERP SW CODE"].astype(str).str.strip().str.replace(r"\.0(?=$|[;,|\s])", "", regex=True)
    )
    df_info["New ERP Code"] = df_info["New ERP Code"].astype(str)
    df_info["Item Name"] = df_info["Item Name"].fillna("N/A").astype(str)
    df_info["Color"] = df_info["Color"].fillna("N/A").astype(str)
    df_info["Yarn"] = (
        df_info["Yarn"].fillna("N/A").astype(str).str.strip().str.upper()
    )

    months = [{"code": m["code"], "year": m["year"], "month": m["month"]} for m in month_defs]
    return df_info, has_special_col, months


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

    # Thực xuất của từng tháng = tổng số lượng các hóa đơn ERP có DateInvoice trong tháng đó (df_daily).
    daily_idx = pd.to_datetime(pd.Index(df_daily.columns)) if len(df_daily.columns) else None
    _zero = pd.Series(0.0, index=df_calc.index)

    def month_export(code):
        ym = MONTH_META.get(code)
        if ym is not None and daily_idx is not None:
            cols = df_daily.columns[(daily_idx.year == ym[0]) & (daily_idx.month == ym[1])]
            if len(cols):
                return df_daily[list(cols)].sum(axis=1)
        return _zero

    target_idx = MONTH_ORDER.index(m_code)
    for prev_m in MONTH_ORDER[:target_idx]:
        prev_balance = (
            prev_balance
            + df_calc[f"Order_{prev_m}"]
            - month_export(prev_m)
        )

    df_calc["MÃ ERP"] = df_calc["ERP SW CODE"]
    df_calc["TÊN HÀNG"] = df_calc["Item Name"]
    df_calc["MÀU SẮC"] = df_calc["Color"]
    df_calc["ODER REMAIN THÁNG TRƯỚC"] = prev_balance
    df_calc["ODER THÁNG NÀY"] = df_calc[f"Order_{m_code}"]
    df_calc["ODER CẦN XUẤT"] = (
        df_calc["ODER THÁNG NÀY"] + df_calc["ODER REMAIN THÁNG TRƯỚC"]
    )

    if selected_date_cols is None:
        # Không chọn khoảng ngày -> tính cả tháng
        df_calc["THỰC XUẤT"] = month_export(m_code)
    elif len(selected_date_cols) == 0:
        # Khoảng ngày được chọn không có hóa đơn -> chưa xuất gì
        df_calc["THỰC XUẤT"] = 0.0
    else:
        df_calc["THỰC XUẤT"] = df_daily[selected_date_cols].sum(axis=1)

    df_calc["REMAIN"] = df_calc["ODER CẦN XUẤT"] - df_calc["THỰC XUẤT"]

    ord_vals = df_calc["ODER THÁNG NÀY"].tolist()
    rem_vals = df_calc["REMAIN"].tolist()
    pct_vals = [
        float("nan") if o == 0 else round((1.0 - (r / o)) * 100.0, 1)
        for o, r in zip(ord_vals, rem_vals)
    ]
    df_calc["PCT_NUM"] = pd.Series(pct_vals, index=df_calc.index, dtype="float64")
    df_calc["Tỷ lệ %"] = [f"{v:.1f}%" if v > 0 else "-" for v in pct_vals]  # NaN > 0 là False -> "-"
    return df_calc


# =============================================================================
# SIDEBAR: NGÔN NGỮ + NGUỒN DỮ LIỆU
# =============================================================================
st.sidebar.header("Ngôn ngữ / Language / 언어")
lang_code = st.sidebar.radio(
    "lang",
    options=list(LANGS.keys()),
    format_func=lambda k: LANGS[k],
    horizontal=True,
    label_visibility="collapsed",
    key="lang_code",
)
LANG = lang_code

st.sidebar.header(t("src_header"))
_erp_default = default_erp_url()
SRC_LABEL = {"gs": "src_gs", "file": "src_xlsx"}
data_source = st.sidebar.radio(
    "src",
    options=["gs", "file"],
    format_func=lambda k: t(SRC_LABEL[k]),
    index=0,
    label_visibility="collapsed",
)

file_bytes = None
last_updated_str = ""
is_csv = False
active_fetch = None   # hàm tải có cache (để tự làm mới) + tham số của nó
active_arg = None
auto_refresh_sec = 0

if data_source == "gs":
    default_url = load_saved_gsheet_url()
    gsheet_url = st.sidebar.text_input(
        t("gs_link"),
        value=default_url,
        placeholder="https://docs.google.com/spreadsheets/d/...",
        help=t("gs_help"),
    )

    c_save, c_refresh = st.sidebar.columns(2)
    if c_save.button(t("btn_save"), **STRETCH_BTN):
        if gsheet_url.strip():
            save_gsheet_url(gsheet_url.strip())
            st.sidebar.success(t("saved_ok"))
    if c_refresh.button(t("btn_refresh"), **STRETCH_BTN):
        fetch_google_file.clear()
        st.rerun()

    auto_refresh_sec = st.sidebar.selectbox(
        t("auto_label"),
        options=[30, 60, 300, 0],
        index=1,
        format_func=lambda v: t(f"auto_{v}"),
        key="auto_gs",
    )

    if gsheet_url.strip():
        _gs_ref = parse_google_link(gsheet_url, "sheet")
        _gs_id = f"{_gs_ref[0]}:{_gs_ref[1]}" if _gs_ref else None
        if _gs_id:
            if gsheet_url.strip() != default_url:
                save_gsheet_url(gsheet_url.strip())
            try:
                with st.spinner(t("syncing")):
                    file_bytes, last_updated_str, current_hash = fetch_google_file(_gs_id)
                is_csv = not file_bytes.startswith(b"PK")   # file Drive có thể là .csv
                st.session_state["last_gsheet_hash"] = current_hash
                active_fetch, active_arg = fetch_google_file, _gs_id
                st.sidebar.caption(t("connected", t=last_updated_str))
            except PermissionError as pe:
                st.sidebar.error(t("err_perm_drive" if "drive" in str(pe) else "err_perm"))
            except urllib.error.HTTPError as he:
                st.sidebar.error(t("err_http", code=he.code))
            except Exception as ex:
                st.sidebar.error(t("err_load", ex=mask_key(ex)))
        else:
            st.sidebar.warning(t("warn_link"))

else:
    uploaded_file = st.sidebar.file_uploader(t("upload_label"), type=["xlsx", "csv"])
    if uploaded_file is not None:
        file_bytes = uploaded_file.getvalue()
        is_csv = uploaded_file.name.lower().endswith(".csv")
        last_updated_str = datetime.now().strftime("%H:%M:%S %d/%m/%Y")

def start_watch(fetch_fn, arg, hash_key, every):
    """Tự kiểm tra ngầm nguồn dữ liệu (Google Sheets / ERP); có thay đổi thì tải lại báo cáo."""
    if fetch_fn is None or not every or not hasattr(st, "fragment"):
        return

    @st.fragment(run_every=every)
    def _watch():
        try:
            fetch_fn.clear()
            _, _, new_hash = fetch_fn(arg)
            if hash_key in st.session_state and new_hash != st.session_state[hash_key]:
                st.session_state[hash_key] = new_hash
                st.rerun()
        except Exception:
            pass

    _watch()


start_watch(active_fetch, active_arg, "last_gsheet_hash", auto_refresh_sec)

if file_bytes is not None:
    if is_csv:
        selected_sheet = "CSV"  # CSV chỉ có một bảng
    else:
        try:
            sheet_names = get_sheet_names_from_bytes(file_bytes)
        except Exception as ex:
            st.error(t("err_format", ex=mask_key(ex)))
            st.stop()
        selected_sheet = st.sidebar.selectbox(t("sheet_label"), sheet_names)

    try:
        df_info, has_special_col, months = load_and_clean_data(
            file_bytes, selected_sheet, is_csv, date.today().isoformat()
        )
    except Exception as ex:
        st.error(t("err_format", ex=mask_key(ex)))
        st.stop()
    if df_info.empty:
        st.warning(t("err_empty"))
        st.stop()

    # Danh sách tháng lấy từ file gốc (tự thêm khi chèn cột tháng mới)
    MONTH_ORDER = [m["code"] for m in months]
    MONTH_META = {m["code"]: (m["year"], m["month"]) for m in months}

    # --- SIDEBAR: SỐ XUẤT HÀNG LẤY TỰ ĐỘNG TỪ ERP (ItemCode · DateInvoice · PcsQty) ---
    st.sidebar.header(t("ship_header"))
    ship_src = st.sidebar.radio(
        "ship_src",
        options=["drive", "erp", "csv"],
        format_func=lambda k: t(f"ship_src_{k}"),
        label_visibility="collapsed",
        key="ship_src",
    )
    inv_bytes, inv_updated = None, ""
    if ship_src == "drive":
        _inv_saved = load_saved_link(INVOICE_CONFIG_FILE)
        inv_link = st.sidebar.text_input(
            t("ship_drive_link"), value=_inv_saved,
            placeholder="https://drive.google.com/file/d/.../view", help=t("ship_drive_help"),
        )
        if st.sidebar.button(t("btn_refresh"), key="inv_refresh", **STRETCH_BTN):
            fetch_google_file.clear()
            st.rerun()
        ship_refresh_sec = st.sidebar.selectbox(
            t("auto_label"), options=[60, 300, 0], index=0,
            format_func=lambda v: t(f"auto_{v}"), key="auto_inv_drive",
        )
        if inv_link.strip():
            _inv_ref = parse_google_link(inv_link, "drive")
            if _inv_ref is None:
                st.sidebar.warning(t("ship_drive_bad_link"))
            else:
                if inv_link.strip() != _inv_saved:
                    save_link_to(INVOICE_CONFIG_FILE, inv_link)
                _inv_arg = f"{_inv_ref[0]}:{_inv_ref[1]}"
                try:
                    with st.spinner(t("syncing_erp")):
                        inv_bytes, inv_updated, _inv_hash = fetch_google_file(_inv_arg)
                    st.session_state["last_ship_hash"] = _inv_hash
                    st.sidebar.caption(t("ship_connected_drive", t=inv_updated))
                    start_watch(fetch_google_file, _inv_arg, "last_ship_hash", ship_refresh_sec)
                except PermissionError as pe:
                    st.sidebar.error(t("err_perm_drive" if "drive" in str(pe) else "err_perm"))
                except urllib.error.HTTPError as he:
                    st.sidebar.error(t("err_http", code=he.code))
                except Exception as ex:
                    st.sidebar.error(t("err_load", ex=mask_key(ex)))
    elif ship_src == "erp":
        erp_typed = st.sidebar.text_input(
            t("erp_link"),
            value="",
            type="password",  # che key khi nhập; không điền sẵn để key mặc định không bị gửi xuống trình duyệt
            placeholder="http://...:9997/report/commercial-invoice-by-order?key=...",
            help=t("erp_help"),
        )
        erp_raw = erp_typed.strip() or _erp_default
        if _erp_default and not erp_typed.strip():
            st.sidebar.caption(t("erp_using_default"))
        st.sidebar.caption(t("erp_security"))
        ship_auto_range = st.sidebar.checkbox(t("ship_auto_range"), value=True, key="ship_auto_range")
        if st.sidebar.button(t("btn_refresh"), key="erp_refresh", **STRETCH_BTN):
            fetch_erp_bytes.clear()
            st.rerun()
        ship_refresh_sec = st.sidebar.selectbox(
            t("auto_label"), options=[60, 300, 0], index=0,
            format_func=lambda v: t(f"auto_{v}"), key="auto_erp",
        )
        if erp_raw:
            erp_url, erp_warns = normalize_erp_url(erp_raw)
            if erp_url is None:
                st.sidebar.warning(t("erp_bad_link"))
            else:
                for wkey, wkw in erp_warns:
                    st.sidebar.caption(t(wkey, **wkw))
                if ship_auto_range:
                    _r_from = date(months[0]["year"], months[0]["month"], 1)
                    _r_to = date(
                        months[-1]["year"], months[-1]["month"],
                        calendar.monthrange(months[-1]["year"], months[-1]["month"])[1],
                    )
                    erp_url = set_erp_date_range(erp_url, _r_from, _r_to)
                    st.sidebar.caption(t("ship_range_note", a=_r_from.strftime("%d/%m/%Y"), b=_r_to.strftime("%d/%m/%Y")))
                try:
                    with st.spinner(t("syncing_erp")):
                        inv_bytes, inv_updated, _inv_hash = fetch_erp_bytes(erp_url)
                    st.session_state["last_ship_hash"] = _inv_hash
                    st.sidebar.caption(t("connected_erp", t=inv_updated))
                    start_watch(fetch_erp_bytes, erp_url, "last_ship_hash", ship_refresh_sec)
                except urllib.error.HTTPError as he:
                    msg_key = {400: "erp_400", 401: "erp_401", 403: "erp_403", 404: "erp_404"}.get(he.code)
                    st.sidebar.error(t(msg_key) if msg_key else t("erp_http_other", code=he.code))
                except ValueError as ve:
                    st.sidebar.error(t(str(ve)) if str(ve) in TR else t("err_load", ex=mask_key(ve)))
                except OSError:  # URLError, timeout, không nối được mạng nội bộ
                    st.sidebar.error(t("erp_err_conn"))
                except Exception as ex:
                    st.sidebar.error(t("err_load", ex=mask_key(ex)))
    else:
        inv_file = st.sidebar.file_uploader(t("ship_upload"), type=["csv", "xlsx"], key="ship_upload")
        if inv_file is not None:
            inv_bytes = inv_file.getvalue()
            inv_updated = datetime.now().strftime("%H:%M:%S %d/%m/%Y")

    df_daily = pd.DataFrame(index=df_info.index)   # cột = ngày xuất (yyyy-mm-dd), dòng = từng mã hàng
    if inv_bytes is not None:
        try:
            inv_grouped, inv_stats = parse_invoice_bytes(inv_bytes)
        except InvoiceFormatError as ie:
            st.sidebar.error(t("ship_missing", cols=", ".join(ie.missing)))
        except Exception as ex:
            st.sidebar.error(t("err_format", ex=mask_key(ex)))
        else:
            df_daily, ship_stats = build_daily_from_invoices(inv_grouped, df_info)
            if inv_stats["d_min"] is not None:
                st.sidebar.caption(t(
                    "ship_loaded", rows=f"{inv_stats['rows']:,}",
                    a=inv_stats["d_min"].strftime("%d/%m/%Y"), b=inv_stats["d_max"].strftime("%d/%m/%Y"),
                    n=ship_stats["matched_items"], q=f"{ship_stats['matched_pcs']:,.0f}",
                ))
            if ship_stats["unmatched_items"]:
                st.sidebar.caption(t("ship_unmatched", n=ship_stats["unmatched_items"], q=f"{ship_stats['unmatched_pcs']:,.0f}"))
            if inv_stats["bad_rows"]:
                st.sidebar.caption(t("ship_bad_rows", n=inv_stats["bad_rows"]))
    else:
        st.sidebar.info(t("ship_none"))

    # --- SIDEBAR: CHỌN THÁNG & NGÀY BÁO CÁO ---
    st.sidebar.header(t("period_header"))
    month_cfg = {f"{m['code']} ({m['month']:02d}/{m['year']})": m for m in months}
    month_labels = list(month_cfg.keys())
    today_dt = date.today()
    default_month_idx = 0
    for idx_m, lbl_m in enumerate(month_labels):
        cfg_m = month_cfg[lbl_m]
        if cfg_m["year"] == today_dt.year and cfg_m["month"] == today_dt.month:
            default_month_idx = idx_m
            break
    else:
        # hôm nay không nằm trong danh sách: chọn tháng gần nhất
        if (today_dt.year, today_dt.month) > (months[-1]["year"], months[-1]["month"]):
            default_month_idx = len(month_labels) - 1

    selected_month_label = st.sidebar.selectbox(
        t("month_label"), month_labels, index=default_month_idx
    )
    m_cfg = month_cfg[selected_month_label]
    m_code = m_cfg["code"]
    m_year = m_cfg["year"]
    m_num = m_cfg["month"]

    _daily_idx = pd.to_datetime(pd.Index(df_daily.columns))
    _in_month = (_daily_idx.year == m_year) & (_daily_idx.month == m_num)
    month_date_cols = list(df_daily.columns[_in_month])
    month_dates = [d.date() for d in _daily_idx[_in_month]]

    if month_date_cols:
        min_d, max_d = min(month_dates), max(month_dates)

        start_d = st.sidebar.date_input(
            t("date_from"), value=min_d, min_value=min_d, max_value=max_d
        )
        end_d = st.sidebar.date_input(
            t("date_to"), value=max_d, min_value=min_d, max_value=max_d
        )
        if start_d > end_d:
            start_d, end_d = end_d, start_d

        selected_date_cols = [
            col for col, d in zip(month_date_cols, month_dates) if start_d <= d <= end_d
        ]
    else:
        start_d, end_d = None, None
        selected_date_cols = []  # chưa có hóa đơn trong tháng -> thực xuất = 0
        st.sidebar.info(t("no_daily", m=m_code))

    # Tính dữ liệu cho tháng đang chọn
    df_calc = compute_monthly_metrics(df_info, df_daily, m_code, selected_date_cols)

    # --- SIDEBAR: BỘ LỌC SẢN PHẨM ---
    st.sidebar.header(t("filter_header"))
    items = sorted(df_calc["TÊN HÀNG"].dropna().unique())
    selected_items = st.sidebar.multiselect(
        t("f_items"), items, placeholder=t("f_items_ph"),
    )

    colors = sorted(df_calc["MÀU SẮC"].dropna().unique())
    selected_colors = st.sidebar.multiselect(
        t("f_colors"), colors, placeholder=t("f_colors_ph"),
    )

    st.sidebar.markdown(f"**{t('f_pct')}**")
    valid_pcts = df_calc["PCT_NUM"].dropna()
    pos_pcts = valid_pcts[valid_pcts > 0]
    max_pct_data = float(max(100.0, pos_pcts.max())) if not pos_pcts.empty else 100.0
    c_from, c_to = st.sidebar.columns(2)
    pct_from = c_from.number_input(
        t("from_pct"), min_value=0.0, max_value=max_pct_data, value=0.0, step=5.0
    )
    pct_to = c_to.number_input(
        t("to_pct"), min_value=0.0, max_value=max_pct_data, value=max_pct_data, step=5.0
    )
    if pct_from > pct_to:
        pct_from, pct_to = pct_to, pct_from
    include_dash_pct = st.sidebar.checkbox(t("incl_dash"), value=True)

    st.sidebar.markdown(f"**{t('f_need')}**")
    need_filter_mode = st.sidebar.selectbox(
        t("need_cond"),
        options=["all", "pos", "neg", "range"],
        format_func=lambda k: t(f"need_{k}"),
        label_visibility="collapsed",
    )

    need_min_data = int(df_calc["ODER CẦN XUẤT"].min())
    need_max_data = int(df_calc["ODER CẦN XUẤT"].max())
    need_from, need_to = need_min_data, need_max_data
    if need_filter_mode == "range":
        nc1, nc2 = st.sidebar.columns(2)
        need_from = nc1.number_input(t("from_pcs"), value=0, step=100)
        need_to = nc2.number_input(t("to_pcs"), value=max(need_max_data, 0), step=100)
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

    if need_filter_mode == "pos":
        mask &= df_calc["ODER CẦN XUẤT"] > 0
    elif need_filter_mode == "neg":
        mask &= df_calc["ODER CẦN XUẤT"] <= 0
    elif need_filter_mode == "range":
        mask &= (df_calc["ODER CẦN XUẤT"] >= need_from) & (
            df_calc["ODER CẦN XUẤT"] <= need_to
        )

    df_view = df_calc[mask].copy().reset_index(drop=True)

    period_text = (
        f"{start_d.strftime('%d/%m/%Y')} → {end_d.strftime('%d/%m/%Y')}"
        if start_d and end_d
        else m_code
    )

    # =========================================================================
    # HEADER BANNER CHÍNH
    # =========================================================================
    st.markdown(
        f'<div class="dashboard-header">'
        f'<div><div class="dashboard-title">{t("header_title")}</div>'
        f'<div class="dashboard-subtitle">{t("header_sub")}</div></div>'
        f'<div class="period-badge">{t("period_badge", m=selected_month_label, p=period_text)}</div>'
        + (f'<div class="updated-note">{t("data_updated", t=last_updated_str)}</div>' if last_updated_str else "")
        + (f'<div class="updated-note">{t("ship_updated", t=inv_updated)}</div>' if inv_updated else "")
        + "</div>",
        unsafe_allow_html=True,
    )

    # =========================================================================
    # TABS CHUYỂN ĐỔI GIỮA 2 BÁO CÁO
    # =========================================================================
    tab_export, tab_yarn = st.tabs([t("tab_export"), t("tab_yarn")])

    # =========================================================================
    # TAB 1: BÁO CÁO XUẤT HÀNG
    # =========================================================================
    with tab_export:
        total_order_m = df_view["ODER THÁNG NÀY"].sum()
        total_need = df_view["ODER CẦN XUẤT"].sum()
        total_exp = df_view["THỰC XUẤT"].sum()

        # REMAIN TỔNG: chỉ cộng các giá trị dương (loại bỏ giá trị âm)
        df_rem_pos = df_view[df_view["REMAIN"] > 0]
        total_rem_pos = df_rem_pos["REMAIN"].sum()
        if total_order_m != 0:
            raw_total_pct = round((1.0 - (total_rem_pos / total_order_m)) * 100.0, 1)
            total_pct_str = f"{raw_total_pct:.1f}%" if raw_total_pct > 0 else "-"
        else:
            total_pct_str = "-"
        total_missing = max(total_rem_pos, 0)

        # 3 chỉ số ODER REMAIN (> 0)
        order_remain_qty = total_rem_pos
        order_remain_kg = (df_rem_pos["REMAIN"] * df_rem_pos["Weight (kg/pcs)"]).sum()
        cont_remain = order_remain_kg / 6000.0

        top_left, top_right = st.columns([2.35, 1.15], gap="medium")

        with top_left:
            st.markdown(
                f'<div class="section-kicker">{t("kick_overview", m=m_code)}</div>',
                unsafe_allow_html=True,
            )
            kpi_row_marker()
            k1, k2, k3, k4 = st.columns(4, gap="small")
            with k1:
                render_kpi_card(
                    t("kpi_need"), f"{int(total_need):,}", "pcs", "blue",
                    t("kpi_need_sub", n=f"{int(total_order_m):,}"),
                )
            with k2:
                render_kpi_card(
                    t("kpi_exp"), f"{int(total_exp):,}", "pcs", "green",
                    t("kpi_exp_sub", p=period_text),
                )
            with k3:
                render_kpi_card(
                    t("kpi_rem"), f"{int(total_rem_pos):,}", "pcs", "amber",
                    t("kpi_rem_sub"),
                )
            with k4:
                render_kpi_card(
                    t("kpi_rate"), total_pct_str, "", "violet", t("kpi_rate_sub"),
                )

            st.markdown("<div style='height:16px;'></div>", unsafe_allow_html=True)
            st.markdown(
                f'<div class="section-kicker">{t("kick_remain", m=m_code)}</div>',
                unsafe_allow_html=True,
            )
            kpi_row_marker()
            r1, r2, r3 = st.columns(3, gap="small")
            with r1:
                render_kpi_card(
                    t("kpi_rem_qty", m=m_code), f"{int(order_remain_qty):,}", "pcs", "red",
                    t("kpi_rem_qty_sub", n=len(df_rem_pos)),
                )
            with r2:
                render_kpi_card(
                    t("kpi_rem_kg", m=m_code), f"{order_remain_kg:,.1f}", "kg", "cyan",
                    t("kpi_rem_kg_sub"),
                )
            with r3:
                render_kpi_card(
                    t("kpi_cont"), f"{cont_remain:,.2f}", "cont", "teal", t("kpi_cont_sub"),
                )

        with top_right:
            with st.container(border=True):
                st.markdown(f"#### {t('chart_total')}")
                if total_exp > 0 or total_missing > 0:
                    done_ratio = (
                        round((total_exp / (total_exp + total_missing)) * 100, 1)
                        if (total_exp + total_missing) > 0
                        else 0.0
                    )
                    total_pie_df = pd.DataFrame({
                        t("pie_state"): [t("pie_done"), t("pie_missing")],
                        t("pie_qty"): [total_exp, total_missing],
                    })
                    fig_total_pie = px.pie(
                        total_pie_df,
                        names=t("pie_state"),
                        values=t("pie_qty"),
                        hole=0.7,
                        color=t("pie_state"),
                        color_discrete_map={t("pie_done"): "#10B981", t("pie_missing"): "#F97316"},
                    )
                    fig_total_pie.update_traces(
                        textinfo="none",
                        sort=False,
                        direction="clockwise",
                        marker=dict(line=dict(color="#FFFFFF", width=3)),
                        hovertemplate="<b>%{label}</b><br>%{value:,.0f} pcs<br>%{percent}<extra></extra>",
                    )
                    style_fig(fig_total_pie, height=270)
                    fig_total_pie.update_layout(
                        margin=dict(t=6, b=6, l=6, r=6),
                        annotations=[
                            dict(
                                text=f"<b>{done_ratio}%</b>",
                                x=0.5, y=0.55, font=dict(size=34, color="#0F172A"),
                                showarrow=False,
                            ),
                            dict(
                                text=t("pie_center"),
                                x=0.5, y=0.40, font=dict(size=12, color="#64748B"),
                                showarrow=False,
                            ),
                        ],
                    )
                    st.plotly_chart(fig_total_pie, config=PLOT_CONFIG, **STRETCH_PLOT)
                else:
                    st.info(t("no_chart"))

        st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)

        col_table, col_summary = st.columns([2.55, 1.05], gap="medium")

        with col_table:
            with st.container(border=True):
                st.markdown(f"#### {t('tbl_title')}")

                table_filter_mode = st.radio(
                    "mode",
                    options=["remain", "over", "all"],
                    format_func=lambda k: t(f"mode_{k}"),
                    index=2,
                    horizontal=True,
                    label_visibility="collapsed",
                )
                view_mode = st.radio(
                    "view",
                    options=["card", "table"],
                    format_func=lambda k: t(f"view_{k}"),
                    index=0,
                    horizontal=True,
                    label_visibility="collapsed",
                    key="table_view_mode",
                )
                card_mode = view_mode == "card"

                fs1, fs2 = st.columns([2, 1])
                search_q = fs1.text_input(
                    "search", placeholder=t("search_ph"), label_visibility="collapsed", key="item_search",
                )
                sort_key = fs2.selectbox(
                    "sort",
                    options=["file", "remain", "pct", "need"],
                    format_func=lambda k: f"{t('sort_label')}: {t(f'sort_{k}')}",
                    label_visibility="collapsed",
                    key="item_sort",
                )

                st.markdown(
                    '<div class="legend-row">'
                    f'<span><i class="sw" style="background:#CBD5E1"></i>{t("legend_gray")}</span>'
                    f'<span><i class="sw" style="background:#F9A8D4"></i>{t("legend_pink")}</span>'
                    f'<span><i class="sw" style="background:#7DD3FC"></i>{t("legend_blue")}</span>'
                    "</div>",
                    unsafe_allow_html=True,
                )

                display_cols = [
                    "MÃ ERP", "TÊN HÀNG", "MÀU SẮC", "ODER REMAIN THÁNG TRƯỚC",
                    "ODER THÁNG NÀY", "ODER CẦN XUẤT", "THỰC XUẤT", "REMAIN", "Tỷ lệ %",
                ]

                if table_filter_mode == "remain":
                    df_table_source = df_view[df_view["REMAIN"] > 0].copy().reset_index(drop=True)
                elif table_filter_mode == "over":
                    df_table_source = df_view[df_view["REMAIN"] < 0].copy().reset_index(drop=True)
                else:
                    df_table_source = df_view.copy().reset_index(drop=True)

                # Tìm kiếm theo mã ERP / tên hàng / màu sắc (áp dụng cho bảng, thẻ, dòng tổng, quy trình đặc biệt)
                q = (search_q or "").strip().lower()
                if q:
                    hay = (
                        df_table_source["MÃ ERP"].astype(str) + " "
                        + df_table_source["TÊN HÀNG"].astype(str) + " "
                        + df_table_source["MÀU SẮC"].astype(str)
                    ).str.lower()
                    df_table_source = df_table_source[hay.str.contains(q, regex=False)].reset_index(drop=True)

                # Mặc định giữ nguyên THỨ TỰ TRONG FILE GỐC; chỉ đổi khi người dùng chọn
                sort_cols = {"remain": "REMAIN", "pct": "PCT_NUM", "need": "ODER CẦN XUẤT"}
                if sort_key in sort_cols:
                    df_table_source = df_table_source.sort_values(
                        sort_cols[sort_key], ascending=False, na_position="last", kind="stable"
                    ).reset_index(drop=True)

                table_df = df_table_source[display_cols].copy()

                # Dòng TỔNG CỘNG: cột REMAIN chỉ cộng giá trị dương
                # (riêng chế độ "OVER" thì cộng chính các giá trị âm đang hiển thị)
                sum_prev = table_df["ODER REMAIN THÁNG TRƯỚC"].sum()
                sum_order = table_df["ODER THÁNG NÀY"].sum()
                sum_need = table_df["ODER CẦN XUẤT"].sum()
                sum_exp = table_df["THỰC XUẤT"].sum()
                if table_filter_mode == "over":
                    sum_rem = table_df["REMAIN"].sum()
                else:
                    sum_rem = table_df.loc[table_df["REMAIN"] > 0, "REMAIN"].sum()
                if sum_order != 0:
                    sum_pct_val = round((1.0 - (sum_rem / sum_order)) * 100.0, 1)
                    sum_pct_str = f"{sum_pct_val:.1f}%" if sum_pct_val > 0 else "-"
                else:
                    sum_pct_str = "-"

                total_table_row = pd.DataFrame([{
                    "MÃ ERP": TOTAL_MARK,
                    "TÊN HÀNG": t("total_items", n=len(table_df)),
                    "MÀU SẮC": "",
                    "ODER REMAIN THÁNG TRƯỚC": sum_prev,
                    "ODER THÁNG NÀY": sum_order,
                    "ODER CẦN XUẤT": sum_need,
                    "THỰC XUẤT": sum_exp,
                    "REMAIN": sum_rem,
                    "Tỷ lệ %": sum_pct_str,
                }])
                table_df_with_total = pd.concat([table_df, total_table_row], ignore_index=True)

                # Số thẻ hiển thị: reset về mặc định khi đổi bộ lọc / tìm kiếm / sắp xếp
                _sig = (table_filter_mode, q, sort_key, m_code, len(df_table_source), selected_sheet)
                if st.session_state.get("cards_sig") != _sig:
                    st.session_state["cards_sig"] = _sig
                    st.session_state["cards_limit"] = CARDS_STEP
                cards_limit = st.session_state.get("cards_limit", CARDS_STEP)
                shown_n = min(len(df_table_source), cards_limit) if card_mode else len(df_table_source)
                st.markdown(
                    f'<div class="count-badge">{t("showing", a=shown_n, b=len(df_table_source))}</div>',
                    unsafe_allow_html=True,
                )

                if card_mode:
                    render_item_cards(df_table_source, cards_limit)
                    if len(df_table_source) > cards_limit:
                        st.button(
                            t("more_btn", n=min(CARDS_STEP, len(df_table_source) - cards_limit)),
                            key="cards_more", on_click=_more_cards, **STRETCH_BTN,
                        )
                else:
                    st.markdown(
                        html_table(
                            table_df_with_total,
                            headers={c: t(COLKEY[c]) for c in display_cols},
                            row_style=pct_row_bg,
                            is_total=lambda r: r["MÃ ERP"] == TOTAL_MARK,
                            max_height=560,
                        ),
                        unsafe_allow_html=True,
                    )

                st.markdown(
                    '<div class="sum-bar">'
                    f'<span>{t("total_label")} {t("total_items", n=len(table_df))}</span>'
                    f'<span>{t("s_prev")}: {int(sum_prev):,}</span>'
                    f'<span>{t("s_order")}: {int(sum_order):,}</span>'
                    f'<span>{t("s_need")}: {int(sum_need):,}</span>'
                    f'<span>{t("s_exp")}: {int(sum_exp):,}</span>'
                    f'<span>{t("s_rem")}: {int(sum_rem):,}</span>'
                    f'<span>{t("s_rate")}: {sum_pct_str}</span>'
                    "</div>"
                    f'<div class="note-small">{t("note_remain")}</div>',
                    unsafe_allow_html=True,
                )

        with col_summary:
            with st.container(border=True):
                st.markdown(f"#### {t('special_title')}")

                rem_work_days = count_remaining_working_days(m_year, m_num)
                today_str = date.today().strftime("%d/%m/%Y")
                if rem_work_days > 0:
                    st.markdown(
                        f'<div class="info-chip">{t("days_left", d=today_str, m=m_code, n=rem_work_days)}</div>',
                        unsafe_allow_html=True,
                    )
                else:
                    st.markdown(
                        f'<div class="info-chip off">{t("month_over", m=m_code)}</div>',
                        unsafe_allow_html=True,
                    )

                if not has_special_col:
                    st.warning(t("no_special_col"))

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
                    (TOTAL_MARK, total_special_order, total_special_remain, format_avg(total_special_remain))
                )

                df_special_summary = pd.DataFrame(
                    summary_items,
                    columns=["QUY TRÌNH ĐẶC BIỆT", "ODER THÁNG NÀY (pcs)", "TỔNG REMAIN (pcs)", "TRUNG BÌNH (pcs/ngày)"],
                )
                st.markdown(
                    html_table(
                        df_special_summary,
                        headers={
                            "QUY TRÌNH ĐẶC BIỆT": t("sp_col"),
                            "ODER THÁNG NÀY (pcs)": t("sp_order"),
                            "TỔNG REMAIN (pcs)": t("sp_remain"),
                            "TRUNG BÌNH (pcs/ngày)": t("sp_avg"),
                        },
                        is_total=lambda r: r["QUY TRÌNH ĐẶC BIỆT"] == TOTAL_MARK,
                    ),
                    unsafe_allow_html=True,
                )

        st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)

        # ----- Xuất Excel (tiêu đề theo ngôn ngữ đang chọn; được cache) -----
        export_bytes = build_shipment_xlsx(table_df_with_total, df_special_summary, display_cols, m_code, LANG)

        st.download_button(
            label=t("dl_export", m=m_code),
            data=export_bytes,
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
                    t("weight_label"),
                    options=["fabric", "finish"],
                    format_func=lambda k: t("w_fabric") if k == "fabric" else t("w_finish"),
                    index=0,
                )
                weight_col = "Fabric Weight" if weight_basis == "fabric" else "Weight (kg/pcs)"

            with opt2:
                qty_basis = st.radio(
                    t("qty_label"),
                    options=["need", "order"],
                    format_func=lambda k: t("q_need") if k == "need" else t("q_order"),
                    index=0,
                )

            with opt3:
                all_yarns = sorted(df_info["Yarn"].dropna().unique())
                selected_yarns = st.multiselect(
                    t("yarn_filter"), all_yarns, placeholder=t("yarn_ph"),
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
        if qty_basis == "need":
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

        st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)
        kpi_row_marker()
        yk1, yk2, yk3, yk4 = st.columns(4, gap="small")
        with yk1:
            render_kpi_card(
                t("yk_need"), f"{total_yarn_need:,.1f}", "kg", "blue",
                t("yk_need_sub", m=m_code, w=weight_col),
            )
        with yk2:
            render_kpi_card(
                t("yk_used"), f"{total_yarn_used:,.1f}", "kg", "green", t("kpi_exp_sub", p=period_text),
            )
        with yk3:
            render_kpi_card(
                t("yk_rem"), f"{total_yarn_rem:,.1f}", "kg", "amber", t("yk_rem_sub"),
            )
        with yk4:
            render_kpi_card(
                t("yk_rate"), f"{yarn_pct_done}%", "", "violet", t("yk_rate_sub"),
            )

        st.markdown("<div style='height:14px;'></div>", unsafe_allow_html=True)

        yc_left, yc_right = st.columns([1.8, 1], gap="medium")

        with yc_left:
            with st.container(border=True):
                st.markdown(f"#### {t('yarn_detail', m=m_code)}")
                st.markdown(
                    html_table(
                        yarn_cur_summary,
                        headers={
                            "LOẠI SỢI": t("yc_type"),
                            "Số mã hàng": t("yc_items"),
                            "SL cần sản xuất (pcs)": t("yc_qty"),
                            "SL thực xuất (pcs)": t("yc_shipped"),
                            "Sợi cần dùng (kg)": t("yc_need_kg"),
                            "Sợi đã xuất (kg)": t("yc_used_kg"),
                            "Sợi còn cần (kg)": t("yc_rem_kg"),
                            "Tỷ trọng (%)": t("yc_share"),
                        },
                        fmt={
                            "Sợi cần dùng (kg)": "{:,.1f}",
                            "Sợi đã xuất (kg)": "{:,.1f}",
                            "Sợi còn cần (kg)": "{:,.1f}",
                            "Tỷ trọng (%)": lambda v: (
                                f'<div class="bar"><span style="width:{min(max(float(v), 0), 100)}%"></span>'
                                f"<b>{float(v):.1f}%</b></div>"
                            ),
                        },
                        raw_cols=("Tỷ trọng (%)",),
                        max_height=440,
                    ),
                    unsafe_allow_html=True,
                )

        with yc_right:
            with st.container(border=True):
                st.markdown(f"#### {t('yarn_share_title', m=m_code)}")
                pie_yarn = yarn_cur_summary[yarn_cur_summary["Sợi cần dùng (kg)"] > 0]
                if not pie_yarn.empty:
                    fig_yarn_pie = px.pie(
                        pie_yarn,
                        names="LOẠI SỢI",
                        values="Sợi cần dùng (kg)",
                        hole=0.58,
                        color_discrete_sequence=CHART_COLORS,
                        labels={"LOẠI SỢI": t("yc_type"), "Sợi cần dùng (kg)": t("yc_need_kg")},
                    )
                    fig_yarn_pie.update_traces(
                        textinfo="percent",
                        textposition="inside",
                        insidetextorientation="horizontal",
                        textfont=dict(size=14, color="#FFFFFF"),
                        marker=dict(line=dict(color="#FFFFFF", width=2.5)),
                        hovertemplate="<b>%{label}</b><br>%{value:,.1f} kg<br>%{percent}<extra></extra>",
                    )
                    style_fig(fig_yarn_pie, height=380)
                    fig_yarn_pie.update_layout(
                        annotations=[
                            dict(
                                text=f"<b>{pie_yarn['Sợi cần dùng (kg)'].sum():,.0f}</b>",
                                x=0.5, y=0.57, font=dict(size=24, color="#0F172A"),
                                showarrow=False,
                            ),
                            dict(
                                text=t("pie_center_kg"),
                                x=0.5, y=0.45, font=dict(size=12, color="#64748B"),
                                showarrow=False,
                            ),
                        ],
                    )
                    st.plotly_chart(fig_yarn_pie, config=PLOT_CONFIG, **STRETCH_PLOT)
                else:
                    st.info(t("no_yarn"))

        st.markdown("<div style='height:14px;'></div>", unsafe_allow_html=True)

        # --- PHẦN 2: TỔNG HỢP NHU CẦU SỢI THEO TỪNG THÁNG (NOV -> DEC -> JAN -> FEB) ---
        with st.container(border=True):
            st.markdown(f"#### {t('monthly_title')}")

            monthly_yarn_records = []
            for m in MONTH_ORDER:
                df_m = compute_monthly_metrics(df_info, df_daily, m, selected_date_cols=None)
                df_m = df_m[yarn_base_mask].copy()
                if qty_basis == "need":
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
                pivot_yarn.columns.name = None

                total_row = {"LOẠI SỢI": TOTAL_MARK}
                for col_m in MONTH_ORDER + ["TỔNG CỘNG (kg)"]:
                    total_row[col_m] = round(pivot_yarn[col_m].sum(), 1)
                pivot_yarn_display = pd.concat(
                    [pivot_yarn, pd.DataFrame([total_row])], ignore_index=True
                )

                pivot_headers = {"LOẠI SỢI": t("yc_type"), "TỔNG CỘNG (kg)": t("total_kg_col")}
                for m in MONTH_ORDER:
                    pivot_headers[m] = f"{m} (kg)"
                st.markdown(
                    html_table(
                        pivot_yarn_display,
                        headers=pivot_headers,
                        fmt={c: "{:,.1f}" for c in MONTH_ORDER + ["TỔNG CỘNG (kg)"]},
                        is_total=lambda r: r["LOẠI SỢI"] == TOTAL_MARK,
                        max_height=460,
                    ),
                    unsafe_allow_html=True,
                )

                df_chart_m = df_monthly_yarn[df_monthly_yarn["Sợi cần dùng (kg)"] > 0]
                if not df_chart_m.empty:
                    st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)
                    fig_yarn_bar = px.bar(
                        df_chart_m,
                        x="LOẠI SỢI",
                        y="Sợi cần dùng (kg)",
                        color="THÁNG",
                        barmode="group",
                        category_orders={"THÁNG": MONTH_ORDER},
                        color_discrete_map={c: MONTH_PALETTE[i % len(MONTH_PALETTE)] for i, c in enumerate(MONTH_ORDER)},
                        labels={
                            "LOẠI SỢI": t("yc_type"),
                            "THÁNG": t("month_col"),
                            "Sợi cần dùng (kg)": t("yc_need_kg"),
                        },
                    )
                    fig_yarn_bar.update_traces(
                        marker=dict(line=dict(width=0)),
                        hovertemplate="<b>%{x}</b><br>%{fullData.name}: %{y:,.1f} kg<extra></extra>",
                    )
                    style_fig(fig_yarn_bar, height=420)
                    fig_yarn_bar.update_layout(
                        bargap=0.22,
                        bargroupgap=0.06,
                        hovermode="x unified",
                        margin=dict(t=10, b=10, l=8, r=8),
                        legend=dict(
                            title=None, orientation="h", y=1.1, x=0.5, xanchor="center",
                            font=dict(size=14),
                        ),
                    )
                    fig_yarn_bar.update_xaxes(
                        title=None, tickangle=-30, showgrid=False,
                        linecolor="#CBD5E1", tickfont=dict(size=13),
                    )
                    fig_yarn_bar.update_yaxes(
                        title=None, gridcolor="#E3ECF8", zeroline=False,
                        tickformat=",.0f", ticksuffix=" kg", tickfont=dict(size=12.5),
                    )
                    st.plotly_chart(fig_yarn_bar, config=PLOT_CONFIG, **STRETCH_PLOT)

                # ----- Xuất Excel báo cáo sợi (được cache) -----
                yarn_bytes = build_yarn_xlsx(yarn_cur_summary, pivot_yarn_display, pivot_headers, m_code, LANG)

                st.download_button(
                    label=t("dl_yarn"),
                    data=yarn_bytes,
                    file_name=f"Bao_cao_su_dung_soi_Korea_{m_code}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                )
else:
    st.markdown(
        f'<div class="dashboard-header"><div>'
        f'<div class="dashboard-title">{t("header_title")}</div>'
        f'<div class="dashboard-subtitle">{t("welcome_sub")}</div>'
        f"</div></div>",
        unsafe_allow_html=True,
    )
    st.info(t("welcome_info"))
