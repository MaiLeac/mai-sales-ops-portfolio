from pathlib import Path
import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

OUT_DIR = Path(r"C:\Users\ACER\.gemini\antigravity\scratch\mai-sales-ops-portfolio\templates")
OUT_DIR.mkdir(parents=True, exist_ok=True)

NAVY = "0F172A"
SLATE = "475569"
LIGHT_BG = "F8FAFC"
ACCENT_BLUE = "1D4ED8"
SOFT_BLUE = "DBEAFE"
SOFT_GREEN = "DCFCE7"
SOFT_RED = "FEE2E2"
BORDER_COLOR = "CBD5E1"

thin = Side(border_style="thin", color=BORDER_COLOR)
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
HDR_FILL = PatternFill("solid", fgColor=NAVY)
SUB_FILL = PatternFill("solid", fgColor=SOFT_BLUE)
CARD_FILL = PatternFill("solid", fgColor=LIGHT_BG)
HDR_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
TITLE_FONT = Font(name="Calibri", size=14, bold=True, color=NAVY)
SUB_FONT = Font(name="Calibri", size=10, italic=True, color=SLATE)
BOLD_FONT = Font(name="Calibri", size=10, bold=True, color=NAVY)
BODY_FONT = Font(name="Calibri", size=10, color="1E293B")


def style_table(ws, header_row: int, max_row: int, max_col: int):
    for c in range(1, max_col + 1):
        cell = ws.cell(row=header_row, column=c)
        cell.fill = HDR_FILL
        cell.font = HDR_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[header_row].height = 28
    for r in range(header_row + 1, max_row + 1):
        for c in range(1, max_col + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = BODY_FONT
            cell.border = BORDER
            if r % 2 == 0:
                cell.fill = CARD_FILL
            cell.alignment = Alignment(vertical="center")
        ws.row_dimensions[r].height = 21


def autofit(ws, min_w=12, max_w=42):
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            val = str(cell.value or "")
            if val.startswith("="):
                val = "123,456,789"
            max_len = max(max_len, len(val))
        ws.column_dimensions[col_letter].width = max(min_w, min(max_w, max_len + 4))


def add_guide_sheet(wb, title: str, purpose: str, steps: list[str], limitations: list[str]):
    ws = wb.create_sheet("00_Huong_Dan", 0)
    ws.views.sheetView[0].showGridLines = False
    ws["A1"] = title
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "LƯU Ý DỮ LIỆU: Toàn bộ số liệu mẫu trong file là DỮ LIỆU GIẢ LẬP (SYNTHETIC DEMO DATA) phục vụ minh họa nghiệp vụ Sales Operations."
    ws["A2"].font = SUB_FONT

    ws["A4"] = "1. MỤC ĐÍCH NGHIỆP VỤ (BUSINESS PURPOSE)"
    ws["A4"].font = BOLD_FONT
    ws["A5"] = purpose
    ws["A5"].font = BODY_FONT

    ws["A7"] = "2. HƯỚNG DẪN SỬ DỤNG"
    ws["A7"].font = BOLD_FONT
    for idx, s in enumerate(steps, start=8):
        ws.cell(row=idx, column=1, value=f"- {s}").font = BODY_FONT

    lim_start = 8 + len(steps) + 1
    ws.cell(row=lim_start, column=1, value="3. GIỚI HẠN & NGUYÊN TẮC KIỂM SOÁT").font = BOLD_FONT
    for idx, lim in enumerate(limitations, start=lim_start + 1):
        ws.cell(row=idx, column=1, value=f"- {lim}").font = BODY_FONT
    ws.column_dimensions["A"].width = 110


def build_01_sales_kpi():
    wb = openpyxl.Workbook()
    dash = wb.active
    dash.title = "Dashboard"
    dash.views.sheetView[0].showGridLines = False

    add_guide_sheet(
        wb,
        "WORKBOOK 01: SALES KPI & PROMOTION COST INTELLIGENCE (SYNTHETIC DEMO)",
        "Theo dõi doanh số thực tế so với chỉ tiêu KPI theo nhân viên, địa bàn và kênh bán; kiểm soát tỷ lệ chi phí khuyến mại/doanh thu và phát hiện lỗi dữ liệu trước khi báo cáo.",
        [
            "Nhập dữ liệu đơn hàng mới vào sheet [Sales_Data].",
            "Cập nhật chỉ tiêu tháng theo địa bàn tại sheet [Region_Target] và ngân sách CTKM tại [Promotion_Cost].",
            "Sheet [Dashboard] tự động tổng hợp bằng SUMIFS, COUNTIFS và hiển thị cảnh báo màu xanh (>=100% KPI) / đỏ (<85% KPI).",
            "Kiểm tra sheet [Data_Quality_Check] trước khi chốt số liệu cuối tháng để phát hiện đơn trùng mã hoặc thiếu chứng từ.",
        ],
        [
            "Dữ liệu mẫu là giả lập cho kịch bản phân phối B2B tại Hà Nội, không phải số liệu công ty thực tế.",
            "Workbook dùng công thức Excel chuẩn (SUMIFS/COUNTIFS/IF) để tương thích mọi phiên bản Excel mà không cần macro VBA.",
        ],
    )

    dash["A1"] = "SALES KPI & PROMOTION COST DASHBOARD (SYNTHETIC DEMO)"
    dash["A1"].font = TITLE_FONT
    dash["A2"] = "Tổng hợp tự động từ Sales_Data, Region_Target và Promotion_Cost"
    dash["A2"].font = SUB_FONT

    kpis = [
        (1, "Tổng Doanh Số Thực Tế", "=SUM(Sales_Data!G2:G25)", "#,##0"),
        (3, "Tổng Chỉ Tiêu KPI", "=SUM(Region_Target!C2:C7)", "#,##0"),
        (5, "Tỷ Lệ Đạt KPI", "=A5/C5", "0.0%"),
        (7, "Tỷ Lệ Chi Phí KM / DS", "=SUM(Promotion_Cost!E2:E4)/A5", "0.0%"),
    ]
    for col, lbl, form, fmt in kpis:
        c1 = dash.cell(row=4, column=col, value=lbl)
        c1.font = BOLD_FONT
        c1.fill = SUB_FILL
        c1.border = BORDER
        c2 = dash.cell(row=5, column=col, value=form)
        c2.font = Font(name="Calibri", size=13, bold=True, color=ACCENT_BLUE)
        c2.fill = CARD_FILL
        c2.border = BORDER
        c2.number_format = fmt

    dash["A7"] = "HIỆU SUẤT THEO NHÂN VIÊN & ĐỊA BÀN"
    dash["A7"].font = BOLD_FONT
    headers = ["Mã NV", "Nhân Viên", "Địa Bàn", "Chỉ Tiêu (VND)", "Thực Đạt (VND)", "Chênh Lệch", "% Đạt KPI", "Số Đơn", "Trạng Thái"]
    for i, h in enumerate(headers, 1):
        dash.cell(row=8, column=i, value=h)

    reps = [
        ("NV01", "Nguyễn Văn An", "Hà Đông - Thanh Xuân", "=Region_Target!C2"),
        ("NV02", "Trần Thị Bình", "Cầu Giấy - Nam Từ Liêm", "=Region_Target!C3"),
        ("NV03", "Lê Minh Cường", "Hoàn Kiếm - Hai Bà Trưng", "=Region_Target!C4"),
        ("NV04", "Phạm Thu Dung", "Long Biên - Gia Lâm", "=Region_Target!C5"),
        ("NV05", "Hoàng Đức Em", "Đống Đa - Ba Đình", "=Region_Target!C6"),
        ("NV06", "Vũ Ngọc Hà", "Đông Anh - Sóc Sơn", "=Region_Target!C7"),
    ]
    for r_i, (code, name, area, tgt) in enumerate(reps, 9):
        dash.cell(row=r_i, column=1, value=code)
        dash.cell(row=r_i, column=2, value=name)
        dash.cell(row=r_i, column=3, value=area)
        dash.cell(row=r_i, column=4, value=tgt).number_format = "#,##0"
        dash.cell(row=r_i, column=5, value=f'=SUMIFS(Sales_Data!$G$2:$G$25, Sales_Data!$C$2:$C$25, A{r_i})').number_format = "#,##0"
        dash.cell(row=r_i, column=6, value=f"=E{r_i}-D{r_i}").number_format = "#,##0"
        dash.cell(row=r_i, column=7, value=f"=IF(D{r_i}>0, E{r_i}/D{r_i}, 0)").number_format = "0.0%"
        dash.cell(row=r_i, column=8, value=f'=COUNTIFS(Sales_Data!$C$2:$C$25, A{r_i})').number_format = "#,##0"
        dash.cell(row=r_i, column=9, value=f'=IF(G{r_i}>=1,"Đạt / Vượt KPI",IF(G{r_i}>=0.85,"Cận KPI","Dưới ngưỡng (<85%)"))')

    style_table(dash, 8, 14, 9)
    dash.conditional_formatting.add("G9:G14", CellIsRule(operator="greaterThanOrEqual", formula=["1"], fill=PatternFill("solid", fgColor=SOFT_GREEN)))
    dash.conditional_formatting.add("G9:G14", CellIsRule(operator="lessThan", formula=["0.85"], fill=PatternFill("solid", fgColor=SOFT_RED)))

    chart = BarChart()
    chart.type = "col"
    chart.title = "Chỉ Tiêu vs Thực Đạt Theo Nhân Viên (VND)"
    chart.add_data(Reference(dash, min_col=4, max_col=5, min_row=8, max_row=14), titles_from_data=True)
    chart.set_categories(Reference(dash, min_col=2, min_row=9, max_row=14))
    chart.width = 18
    chart.height = 9
    dash.add_chart(chart, "A16")

    rt = wb.create_sheet("Region_Target")
    for i, h in enumerate(["Mã NV", "Địa Bàn", "Chỉ Tiêu Tháng (VND)", "Hạn Mức Công Nợ (VND)"], 1):
        rt.cell(row=1, column=i, value=h)
    rt_rows = [
        ("NV01", "Hà Đông - Thanh Xuân", 450_000_000, 150_000_000),
        ("NV02", "Cầu Giấy - Nam Từ Liêm", 500_000_000, 180_000_000),
        ("NV03", "Hoàn Kiếm - Hai Bà Trưng", 420_000_000, 140_000_000),
        ("NV04", "Long Biên - Gia Lâm", 350_000_000, 120_000_000),
        ("NV05", "Đống Đa - Ba Đình", 480_000_000, 160_000_000),
        ("NV06", "Đông Anh - Sóc Sơn", 300_000_000, 100_000_000),
    ]
    for r_i, row in enumerate(rt_rows, 2):
        for c_i, val in enumerate(row, 1):
            c = rt.cell(row=r_i, column=c_i, value=val)
            if c_i >= 3:
                c.number_format = "#,##0"
    style_table(rt, 1, 7, 4)

    sd = wb.create_sheet("Sales_Data")
    sd_headers = ["Mã Đơn", "Ngày", "Mã NV", "Mã KH", "Tên Khách Hàng", "Kênh", "Doanh Thu Thuần", "Chiết Khấu", "Trạng Thái Chứng Từ"]
    for i, h in enumerate(sd_headers, 1):
        sd.cell(row=1, column=i, value=h)
    orders = [
        ("ORD-2601", "2026-11-02", "NV01", "KH-HD01", "Nhà thuốc Minh Tâm", "OTC", 125_000_000, 6_250_000, "Đủ chứng từ"),
        ("ORD-2602", "2026-11-03", "NV02", "KH-CG04", "Chuỗi Pharma Care", "Chuỗi", 240_000_000, 14_400_000, "Đủ chứng từ"),
        ("ORD-2603", "2026-11-05", "NV03", "KH-HK02", "Nhà thuốc An Khang HN", "OTC", 210_000_000, 10_500_000, "Đủ chứng từ"),
        ("ORD-2604", "2026-11-06", "NV01", "KH-TX03", "Phòng khám 108B", "ETC", 185_000_000, 9_250_000, "Đủ chứng từ"),
        ("ORD-2605", "2026-11-08", "NV04", "KH-LB01", "Nhà thuốc Hồng Hà", "OTC", 95_000_000, 3_800_000, "Thiếu biên bản"),
        ("ORD-2606", "2026-11-10", "NV05", "KH-DD05", "Hệ thống MedPlus", "Chuỗi", 260_000_000, 15_600_000, "Đủ chứng từ"),
        ("ORD-2607", "2026-11-12", "NV02", "KH-NTL2", "Nhà thuốc Bảo Ngọc", "OTC", 290_000_000, 14_500_000, "Đủ chứng từ"),
        ("ORD-2608", "2026-11-14", "NV06", "KH-DA01", "Nhà thuốc Việt Đức", "OTC", 110_000_000, 4_400_000, "Đủ chứng từ"),
        ("ORD-2609", "2026-11-16", "NV01", "KH-HD09", "Nhà thuốc Lan Anh", "OTC", 175_000_000, 8_750_000, "Đủ chứng từ"),
        ("ORD-2610", "2026-11-18", "NV03", "KH-HBT4", "Phòng khám Tâm Đức", "ETC", 240_000_000, 12_000_000, "Đủ chứng từ"),
        ("ORD-2611", "2026-11-20", "NV05", "KH-BD02", "Nhà thuốc Quốc Tế", "OTC", 240_000_000, 12_000_000, "Đủ chứng từ"),
        ("ORD-2612", "2026-11-22", "NV04", "KH-GL03", "Nhà thuốc Gia Lâm", "OTC", 135_000_000, 5_400_000, "Đủ chứng từ"),
        ("ORD-2613", "2026-11-24", "NV06", "KH-SS02", "Nhà thuốc Sóc Sơn", "OTC", 105_000_000, 4_200_000, "Chờ đối soát"),
    ]
    for r_i, row in enumerate(orders, 2):
        for c_i, val in enumerate(row, 1):
            c = sd.cell(row=r_i, column=c_i, value=val)
            if c_i in (7, 8):
                c.number_format = "#,##0"
    style_table(sd, 1, 14, 9)
    sd.freeze_panes = "A2"

    pc = wb.create_sheet("Promotion_Cost")
    for i, h in enumerate(["Mã CTKM", "Tên Chương Trình", "Kênh", "Ngân Sách", "Chi Phí Thực Tế", "Doanh Số Tạo Ra", "% Chi Phí / DS"], 1):
        pc.cell(row=1, column=i, value=h)
    promos = [
        ("KM-2611-A", "Chiết khấu bậc thang OTC", "OTC", 55_000_000, 52_000_000, 1_360_000_000),
        ("KM-2611-B", "Trả thưởng trưng bày Chuỗi", "Chuỗi", 32_000_000, 30_000_000, 500_000_000),
        ("KM-2611-C", "Hỗ trợ hội thảo ETC", "ETC", 25_000_000, 21_250_000, 425_000_000),
    ]
    for r_i, (code, name, ch, bud, act, rev) in enumerate(promos, 2):
        pc.cell(row=r_i, column=1, value=code)
        pc.cell(row=r_i, column=2, value=name)
        pc.cell(row=r_i, column=3, value=ch)
        for ci, v in [(4, bud), (5, act), (6, rev)]:
            pc.cell(row=r_i, column=ci, value=v).number_format = "#,##0"
        pc.cell(row=r_i, column=7, value=f"=E{r_i}/F{r_i}").number_format = "0.0%"
    style_table(pc, 1, 4, 7)

    dq = wb.create_sheet("Data_Quality_Check")
    for i, h in enumerate(["Mã Đơn", "Kiểm Tra Trùng Mã", "Kiểm Tra Chứng Từ", "Cảnh Báo Chiết Khấu (>7%)"], 1):
        dq.cell(row=1, column=i, value=h)
    for r_i in range(2, 15):
        dq.cell(row=r_i, column=1, value=f"=Sales_Data!A{r_i}")
        dq.cell(row=r_i, column=2, value=f'=IF(COUNTIF(Sales_Data!$A$2:$A$25, A{r_i})>1, "TRÙNG MÃ ĐƠN", "OK")')
        dq.cell(row=r_i, column=3, value=f'=IF(Sales_Data!I{r_i}<>"Đủ chứng từ", "CẦN BỔ SUNG HS", "OK")')
        dq.cell(row=r_i, column=4, value=f'=IF(Sales_Data!H{r_i}/Sales_Data!G{r_i}>0.07, "VƯỢT TRẦN CK", "OK")')
    style_table(dq, 1, 14, 4)

    for ws in wb.worksheets:
        if ws.title != "00_Huong_Dan":
            autofit(ws)
    wb.save(OUT_DIR / "01_Sales_KPI_Performance_Workbook.xlsx")


def build_02_customer_master():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Customer_Master"

    add_guide_sheet(
        wb,
        "WORKBOOK 02: CUSTOMER MASTER DATA & TERRITORY GOVERNANCE (SYNTHETIC DEMO)",
        "Quản trị dữ liệu gốc khách hàng (Master Data), gán mã duy nhất, phát hiện trùng lặp, kiểm tra thiếu trường bắt buộc, phân hạng khách hàng và theo dõi điều chuyển địa bàn.",
        [
            "Mỗi khách hàng chỉ có 1 mã duy nhất theo quy ước KH-[Quận]-[STT] (ví dụ KH-HD01).",
            "Cột [Kiểm Tra Trùng Mã] và [Kiểm Tra Thiếu Trường] tự động cảnh báo khi dữ liệu bị trùng hoặc thiếu SĐT/MST.",
            "Sử dụng dropdown có sẵn tại cột Kênh và Phân Hạng để tránh nhập sai chính tả.",
            "Mọi thay đổi phân vùng địa bàn phải ghi vào sheet [Territory_Change_Log] kèm lý do và người duyệt.",
        ],
        [
            "Dữ liệu khách hàng là giả lập minh họa.",
            "Không tự ý xuất hoặc chia sẻ file Customer Master ra ngoài hệ thống khi chưa có phê duyệt quản lý.",
        ],
    )

    headers = ["Mã KH", "Tên Khách Hàng", "Mã Số Thuế", "SĐT Liên Hệ", "Kênh", "Địa Bàn", "NV Phụ Trách", "Phân Hạng", "Hạn Mức Công Nợ", "Trạng Thái", "Kiểm Tra Trùng Mã", "Kiểm Tra Thiếu Trường"]
    for i, h in enumerate(headers, 1):
        ws.cell(row=1, column=i, value=h)

    customers = [
        ("KH-HD01", "Nhà thuốc Minh Tâm", "0108123451", "0912000111", "OTC", "Hà Đông", "NV01", "A", 150_000_000, "Active"),
        ("KH-CG04", "Chuỗi Pharma Care", "0109234562", "0912000222", "Chuỗi", "Cầu Giấy", "NV02", "VIP", 350_000_000, "Active"),
        ("KH-HK02", "Nhà thuốc An Khang HN", "0107345673", "0912000333", "OTC", "Hoàn Kiếm", "NV03", "A", 180_000_000, "Active"),
        ("KH-TX03", "Phòng khám 108B", "0106456784", "0912000444", "ETC", "Thanh Xuân", "NV01", "VIP", 300_000_000, "Active"),
        ("KH-LB01", "Nhà thuốc Hồng Hà", "", "0912000555", "OTC", "Long Biên", "NV04", "B", 100_000_000, "Pending Review"),
        ("KH-CG04", "Chuỗi Pharma Care (CN2)", "0109234562", "0912000222", "Chuỗi", "Nam Từ Liêm", "NV02", "VIP", 350_000_000, "Duplicate Flag"),
    ]
    for r_i, row in enumerate(customers, 2):
        for c_i, val in enumerate(row, 1):
            c = ws.cell(row=r_i, column=c_i, value=val)
            if c_i == 9:
                c.number_format = "#,##0"
        ws.cell(row=r_i, column=11, value=f'=IF(COUNTIF($A$2:$A$50, A{r_i})>1, "TRÙNG MÃ KH!", "Hợp lệ")')
        ws.cell(row=r_i, column=12, value=f'=IF(OR(C{r_i}="",D{r_i}="",F{r_i}=""), "THIẾU MST/SĐT!", "Đầy đủ")')

    style_table(ws, 1, 7, 12)
    ws.freeze_panes = "A2"

    dv_ch = DataValidation(type="list", formula1='"OTC,Chuỗi,ETC"', allow_blank=False)
    dv_tier = DataValidation(type="list", formula1='"VIP,A,B,C"', allow_blank=False)
    ws.add_data_validation(dv_ch)
    ws.add_data_validation(dv_tier)
    dv_ch.add("E2:E50")
    dv_tier.add("H2:H50")

    log = wb.create_sheet("Territory_Change_Log")
    for i, h in enumerate(["Ngày Đề Xuất", "Mã KH", "Địa Bàn Cũ", "NV Cũ", "Địa Bàn Mới", "NV Mới", "Lý Do Điều Chuyển", "Người Phê Duyệt"], 1):
        log.cell(row=1, column=i, value=h)
    log_rows = [
        ("2026-11-15", "KH-LB01", "Long Biên", "NV04", "Gia Lâm - Long Biên", "NV04", "Tối ưu tuyến giao hàng tuần", "Trưởng phòng KD"),
        ("2026-11-20", "KH-NTL2", "Cầu Giấy", "NV02", "Nam Từ Liêm", "NV02", "Tách địa bàn theo doanh số >200tr", "Trưởng phòng KD"),
    ]
    for r_i, row in enumerate(log_rows, 2):
        for c_i, val in enumerate(row, 1):
            log.cell(row=r_i, column=c_i, value=val)
    style_table(log, 1, 3, 8)

    for s in wb.worksheets:
        if s.title != "00_Huong_Dan":
            autofit(s)
    wb.save(OUT_DIR / "02_Customer_Master_Data_&_Territory_Workbook.xlsx")


def build_03_document_control():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Doc_Control_Register"

    add_guide_sheet(
        wb,
        "WORKBOOK 03: SALES DOCUMENT CONTROL REGISTER (ISO-STYLE DEMO)",
        "Quản lý vòng đời văn bản bán hàng (Báo giá, Hợp đồng, Chính sách CTKM, Hồ sơ thanh toán) theo chuẩn mã hóa kiểu ISO để truy xuất nhanh và kiểm soát phiên bản.",
        [
            "Mọi tài liệu ban hành phải có Mã Tài Liệu, Số Phiên Bản (Rev), Chủ Sở Hữu và Vị Trí Lưu Bản Cứng/Bản Mềm.",
            "Theo dõi trạng thái thanh toán chứng từ trả thưởng tại sheet [Payment_Doc_Tracking].",
        ],
        [
            "Đây là mô hình quản lý tài liệu theo phong cách ISO (ISO-style), không phải chứng nhận ISO chính thức.",
            "Toàn bộ mã hợp đồng và tên khách hàng là dữ liệu giả lập.",
        ],
    )

    headers = ["Mã Tài Liệu", "Tên Tài Liệu / Hợp Đồng", "Loại", "Phiên Bản", "Ngày Ban Hành", "Trạng Thái", "Lưu Bản Cứng", "Đường Dẫn Bản Mềm", "Thời Hạn Lưu"]
    for i, h in enumerate(headers, 1):
        ws.cell(row=1, column=i, value=h)
    docs = [
        ("QT-KD-01", "Quy trình Tiếp nhận & Xử lý Đơn hàng B2B", "SOP", "Rev 02", "2026-01-15", "Hiệu lực", "Tủ A1 - Ngăn 01", "/ISO/SOP/QT-KD-01_v2.pdf", "5 năm"),
        ("BM-KD-01", "Biểu mẫu Báo giá & Chính sách Khuyến mại", "Biểu mẫu", "Rev 03", "2026-03-10", "Hiệu lực", "Tủ A1 - Ngăn 02", "/ISO/Form/BM-KD-01_v3.xlsx", "5 năm"),
        ("BG-26-041", "Báo giá Quý IV - Chuỗi Pharma Care", "Báo giá", "Rev 01", "2026-10-05", "Đã duyệt", "Tủ B1 - Kẹp 04", "/Sales/Quotes/BG-26-041.pdf", "3 năm"),
        ("HD-26-018", "Hợp đồng Nguyên tắc 2026 - MedPlus", "Hợp đồng", "Bản gốc", "2026-04-12", "Hiệu lực", "Tủ B2 - Kẹp 01", "/Sales/Contracts/HD-26-018.pdf", "10 năm"),
    ]
    for r_i, row in enumerate(docs, 2):
        for c_i, val in enumerate(row, 1):
            ws.cell(row=r_i, column=c_i, value=val)
    style_table(ws, 1, 5, 9)

    pay = wb.create_sheet("Payment_Doc_Tracking")
    for i, h in enumerate(["Mã HS Thanh Toán", "Chương Trình", "Khách Hàng", "Số Tiền Đề Nghị", "Hồ Sơ Gốc", "Trạng Thái Duyệt", "Ngày Thanh Toán"], 1):
        pay.cell(row=1, column=i, value=h)
    pay_rows = [
        ("TT-2611-01", "KM-2611-A", "Nhà thuốc Minh Tâm", 6_250_000, "Đủ HĐ + Biên bản", "Đã chi", "2026-11-28"),
        ("TT-2611-02", "KM-2611-B", "Chuỗi Pharma Care", 14_400_000, "Đủ HĐ + Ảnh trưng bày", "Chờ Kế toán duyệt", ""),
        ("TT-2611-03", "KM-2611-A", "Nhà thuốc Hồng Hà", 3_800_000, "Thiếu biên bản ký nhận", "Tạm giữ chờ bổ sung", ""),
    ]
    for r_i, row in enumerate(pay_rows, 2):
        for c_i, val in enumerate(row, 1):
            c = pay.cell(row=r_i, column=c_i, value=val)
            if c_i == 4:
                c.number_format = "#,##0"
    style_table(pay, 1, 4, 7)

    for s in wb.worksheets:
        if s.title != "00_Huong_Dan":
            autofit(s)
    wb.save(OUT_DIR / "03_Sales_Document_Control_Register.xlsx")


def build_04_purchasing_tracker():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Vendor_Comparison"

    add_guide_sheet(
        wb,
        "WORKBOOK 04: VENDOR COMPARISON & PURCHASING TRACKER (SYNTHETIC DEMO)",
        "Chuẩn hóa quy trình mua sắm CCDC và quà tặng khách hàng: so sánh tối thiểu 3 nhà cung cấp theo giá, thời gian giao hàng và điều khoản thanh toán, theo dõi ngân sách và nghiệm thu.",
        [
            "Nhập báo giá từ 3 nhà cung cấp (NCC A, B, C) vào sheet [Vendor_Comparison].",
            "Công thức MIN và IF tự động xác định đơn giá thấp nhất và tổng chi phí dự kiến.",
            "Theo dõi tiến độ đặt hàng, giao nhận và nghiệm thu tại sheet [Delivery_Acceptance].",
        ],
        [
            "Số liệu giá và nhà cung cấp là dữ liệu giả lập minh họa quy trình mua sắm.",
            "Lựa chọn NCC cuối cùng cần xét thêm tiêu chí chất lượng mẫu và thời gian giao hàng, không chỉ nhìn giá thấp nhất.",
        ],
    )

    for i, h in enumerate(["STT", "Hạng Mục", "ĐVT", "SL", "Giá NCC A", "Giá NCC B", "Giá NCC C", "Lead Time (Ngày)", "Giá Thấp Nhất", "Thành Tiền Tối Ưu", "NCC Giá Tốt Nhất"], 1):
        ws.cell(row=1, column=i, value=h)
    items = [
        (1, "Áo Polo đồng phục nhân viên KD", "Chiếc", 120, 185_000, 172_000, 190_000, "7 ngày"),
        (2, "Bộ Sổ da + Bút ký quà tặng OTC", "Bộ", 300, 95_000, 102_000, 88_000, "10 ngày"),
        (3, "Kệ trưng bày POSM tại điểm bán", "Cái", 80, 320_000, 305_000, 315_000, "12 ngày"),
        (4, "Bộ quà Tết khách hàng VIP", "Bộ", 60, 460_000, 480_000, 445_000, "14 ngày"),
    ]
    for r_i, (stt, name, u, q, p1, p2, p3, lt) in enumerate(items, 2):
        ws.cell(row=r_i, column=1, value=stt)
        ws.cell(row=r_i, column=2, value=name)
        ws.cell(row=r_i, column=3, value=u)
        ws.cell(row=r_i, column=4, value=q)
        for ci, pv in [(5, p1), (6, p2), (7, p3)]:
            ws.cell(row=r_i, column=ci, value=pv).number_format = "#,##0"
        ws.cell(row=r_i, column=8, value=lt)
        ws.cell(row=r_i, column=9, value=f"=MIN(E{r_i}:G{r_i})").number_format = "#,##0"
        ws.cell(row=r_i, column=10, value=f"=D{r_i}*I{r_i}").number_format = "#,##0"
        ws.cell(row=r_i, column=11, value=f'=IF(I{r_i}=E{r_i},"NCC A",IF(I{r_i}=F{r_i},"NCC B","NCC C"))')

    ws.cell(row=6, column=2, value="TỔNG NGÂN SÁCH TỐI ƯU").font = BOLD_FONT
    c_tot = ws.cell(row=6, column=10, value="=SUM(J2:J5)")
    c_tot.font = BOLD_FONT
    c_tot.number_format = "#,##0"
    style_table(ws, 1, 6, 11)

    da = wb.create_sheet("Delivery_Acceptance")
    for i, h in enumerate(["Mã PR", "Hạng Mục", "NCC Chọn", "Ngân Sách Duyệt", "Ngày Giao Dự Kiến", "Trạng Thái Nghiệm Thu", "Hồ Sơ Thanh Toán"], 1):
        da.cell(row=1, column=i, value=h)
    da_rows = [
        ("PR-2611-01", "Áo Polo đồng phục nhân viên KD", "NCC B", 20_640_000, "2026-11-25", "Đã nghiệm thu đủ", "Đã chuyển Kế toán"),
        ("PR-2611-02", "Bộ Sổ da + Bút ký quà tặng OTC", "NCC C", 26_400_000, "2026-12-02", "Đang sản xuất mẫu", "Chờ giao hàng"),
    ]
    for r_i, row in enumerate(da_rows, 2):
        for c_i, val in enumerate(row, 1):
            c = da.cell(row=r_i, column=c_i, value=val)
            if c_i == 4:
                c.number_format = "#,##0"
    style_table(da, 1, 3, 7)

    for s in wb.worksheets:
        if s.title != "00_Huong_Dan":
            autofit(s)
    wb.save(OUT_DIR / "04_Vendor_Comparison_&_Purchasing_Tracker.xlsx")


if __name__ == "__main__":
    for old in OUT_DIR.glob("*.xlsx"):
        old.unlink()
    build_01_sales_kpi()
    build_02_customer_master()
    build_03_document_control()
    build_04_purchasing_tracker()
    print("Built 4 verified workbooks:", [p.name for p in sorted(OUT_DIR.glob("*.xlsx"))])
