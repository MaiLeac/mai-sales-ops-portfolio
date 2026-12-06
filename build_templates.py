from pathlib import Path
import openpyxl
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

OUT_DIR = Path(r"C:\Users\ACER\.gemini\antigravity\scratch\mai-sales-ops-portfolio\templates")
OUT_DIR.mkdir(parents=True, exist_ok=True)

NAVY = "0F172A"
SLATE = "334155"
LIGHT_BG = "F8FAFC"
ACCENT_BLUE = "1D4ED8"
SOFT_BLUE = "DBEAFE"
SOFT_GREEN = "DCFCE7"
SOFT_RED = "FEE2E2"
SOFT_AMBER = "FEF3C7"
BORDER_COLOR = "CBD5E1"

thin_side = Side(border_style="thin", color=BORDER_COLOR)
BORDER = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
HDR_FILL = PatternFill("solid", fgColor=NAVY)
SUB_FILL = PatternFill("solid", fgColor=SOFT_BLUE)
CARD_FILL = PatternFill("solid", fgColor=LIGHT_BG)
HDR_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
TITLE_FONT = Font(name="Calibri", size=15, bold=True, color=NAVY)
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


def autofit(ws, min_w=12, max_w=38):
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            val = str(cell.value or "")
            if val.startswith("="):
                val = "123,456,789"
            max_len = max(max_len, len(val))
        ws.column_dimensions[col_letter].width = max(min_w, min(max_w, max_len + 4))


def build_sales_kpi_workbook():
    wb = openpyxl.Workbook()

    # 1. Dashboard sheet
    dash = wb.active
    dash.title = "Dashboard"
    dash.views.sheetView[0].showGridLines = False

    dash["A1"] = "SALES KPI & PROMOTION COST DASHBOARD (DEMO TEMPLATE)"
    dash["A1"].font = TITLE_FONT
    dash["A2"] = "Dữ liệu minh họa (Synthetic Demo Data) | Tự động tổng hợp bằng SUMIFS / COUNTIFS từ sheet Sales_Data & Promotion_Cost"
    dash["A2"].font = SUB_FONT

    # KPI Summary Cards (Row 4-5)
    cards = [
        ("A", "Tổng Doanh Số Thực Tế (VND)", "=SUM(Sales_Data!G2:G25)", "#,##0"),
        ("C", "Tổng Chỉ Tiêu KPI (VND)", "=SUM(Region_Target!C2:C7)", "#,##0"),
        ("E", "Tỷ Lệ Đạt KPI Toàn Team", "=B5/D5", "0.0%"),
        ("G", "Tổng Chi Phí KM & Trả Thưởng", "=SUM(Promotion_Cost!E2:E13)", "#,##0"),
    ]
    for col_letter, label, formula, num_fmt in cards:
        col_idx = openpyxl.utils.column_index_from_string(col_letter)
        c1 = dash.cell(row=4, column=col_idx, value=label)
        c1.font = BOLD_FONT
        c1.fill = SUB_FILL
        c1.border = BORDER
        c2 = dash.cell(row=5, column=col_idx + 1 if False else col_idx, value=formula)
        # Put label in col_idx, value in row 5 same col
        c2.font = Font(name="Calibri", size=14, bold=True, color=ACCENT_BLUE)
        c2.fill = CARD_FILL
        c2.border = BORDER
        c2.number_format = num_fmt

    dash["E5"] = "=A5/C5"
    dash["E5"].number_format = "0.0%"

    # Rep Summary Table (Rows 8..14)
    dash["A7"] = "BẢNG TỔNG HỢP KPI THEO NHÂN VIÊN KINH DOANH"
    dash["A7"].font = BOLD_FONT
    rep_headers = ["Mã NV", "Nhân Viên Kinh Doanh", "Địa Bàn", "Chỉ Tiêu (VND)", "Thực Đạt (VND)", "% Hoàn Thành", "Số Đơn", "Đánh Giá"]
    for idx, h in enumerate(rep_headers, 1):
        dash.cell(row=8, column=idx, value=h)

    reps = [
        ("NV01", "Nguyễn Văn An", "Hà Đông - Thanh Xuân", "=Region_Target!C2"),
        ("NV02", "Trần Thị Bình", "Cầu Giấy - Nam Từ Liêm", "=Region_Target!C3"),
        ("NV03", "Lê Minh Cường", "Hoàn Kiếm - Hai Bà Trưng", "=Region_Target!C4"),
        ("NV04", "Phạm Thu Dung", "Long Biên - Gia Lâm", "=Region_Target!C5"),
        ("NV05", "Hoàng Đức Em", "Đống Đa - Ba Đình", "=Region_Target!C6"),
        ("NV06", "Vũ Ngọc Hà", "Đông Anh - Sóc Sơn", "=Region_Target!C7"),
    ]
    for i, (code, name, area, target_ref) in enumerate(reps, start=9):
        dash.cell(row=i, column=1, value=code)
        dash.cell(row=i, column=2, value=name)
        dash.cell(row=i, column=3, value=area)
        c_tgt = dash.cell(row=i, column=4, value=target_ref)
        c_tgt.number_format = "#,##0"
        c_act = dash.cell(row=i, column=5, value=f'=SUMIFS(Sales_Data!$G$2:$G$25, Sales_Data!$C$2:$C$25, A{i})')
        c_act.number_format = "#,##0"
        c_pct = dash.cell(row=i, column=6, value=f"=IF(D{i}>0, E{i}/D{i}, 0)")
        c_pct.number_format = "0.0%"
        c_cnt = dash.cell(row=i, column=7, value=f'=COUNTIFS(Sales_Data!$C$2:$C$25, A{i})')
        c_cnt.number_format = "#,##0"
        dash.cell(row=i, column=8, value=f'=IF(F{i}>=1, "Đạt / Vượt KPI", IF(F{i}>=0.85, "Cận KPI", "Cần hỗ trợ"))')

    style_table(dash, 8, 14, 8)
    dash.conditional_formatting.add(
        "F9:F14",
        CellIsRule(operator="greaterThanOrEqual", formula=["1"], fill=PatternFill("solid", fgColor=SOFT_GREEN)),
    )
    dash.conditional_formatting.add(
        "F9:F14",
        CellIsRule(operator="lessThan", formula=["0.85"], fill=PatternFill("solid", fgColor=SOFT_RED)),
    )

    # Bar Chart: Target vs Actual
    chart1 = BarChart()
    chart1.type = "col"
    chart1.style = 10
    chart1.title = "Doanh Số Thực Tế vs Chỉ Tiêu (VND)"
    chart1.y_axis.title = "VND"
    data_ref = Reference(dash, min_col=4, max_col=5, min_row=8, max_row=14)
    cats_ref = Reference(dash, min_col=2, min_row=9, max_row=14)
    chart1.add_data(data_ref, titles_from_data=True)
    chart1.set_categories(cats_ref)
    chart1.width = 16
    chart1.height = 9
    dash.add_chart(chart1, "A16")

    # 2. Region_Target sheet
    rt = wb.create_sheet("Region_Target")
    rt_headers = ["Mã NV", "Địa Bàn Phụ Trách", "Chỉ Tiêu Tháng (VND)", "Hạn Mức Công Nợ (VND)"]
    for idx, h in enumerate(rt_headers, 1):
        rt.cell(row=1, column=idx, value=h)
    rt_rows = [
        ("NV01", "Hà Đông - Thanh Xuân", 450_000_000, 150_000_000),
        ("NV02", "Cầu Giấy - Nam Từ Liêm", 500_000_000, 180_000_000),
        ("NV03", "Hoàn Kiếm - Hai Bà Trưng", 420_000_000, 140_000_000),
        ("NV04", "Long Biên - Gia Lâm", 350_000_000, 120_000_000),
        ("NV05", "Đống Đa - Ba Đình", 480_000_000, 160_000_000),
        ("NV06", "Đông Anh - Sóc Sơn", 300_000_000, 100_000_000),
    ]
    for r_idx, row in enumerate(rt_rows, 2):
        for c_idx, val in enumerate(row, 1):
            cell = rt.cell(row=r_idx, column=c_idx, value=val)
            if c_idx >= 3:
                cell.number_format = "#,##0"
    style_table(rt, 1, 7, 4)

    # 3. Sales_Data sheet
    sd = wb.create_sheet("Sales_Data")
    sd_headers = ["Mã Đơn", "Ngày", "Mã NV", "Mã KH", "Tên Khách Hàng", "Kênh", "Doanh Thu Thuần (VND)", "Chiết Khấu (VND)", "Trạng Thái HS"]
    for idx, h in enumerate(sd_headers, 1):
        sd.cell(row=1, column=idx, value=h)
    sample_orders = [
        ("ORD-2601", "2026-11-02", "NV01", "KH-HD01", "Nhà thuốc Minh Tâm", "OTC", 125_000_000, 6_250_000, "Đủ chứng từ"),
        ("ORD-2602", "2026-11-03", "NV02", "KH-CG04", "Chuỗi Pharma Care", "Chuỗi", 210_000_000, 12_600_000, "Đủ chứng từ"),
        ("ORD-2603", "2026-11-05", "NV03", "KH-HK02", "Nhà thuốc An Khang HN", "OTC", 145_000_000, 7_250_000, "Đủ chứng từ"),
        ("ORD-2604", "2026-11-06", "NV01", "KH-TX03", "Phòng khám Đa khoa 108B", "ETC", 185_000_000, 9_250_000, "Đủ chứng từ"),
        ("ORD-2605", "2026-11-08", "NV04", "KH-LB01", "Nhà thuốc Hồng Hà", "OTC", 95_000_000, 3_800_000, "Chờ ký biên bản"),
        ("ORD-2606", "2026-11-10", "NV05", "KH-DD05", "Hệ thống MedPlus", "Chuỗi", 240_000_000, 14_400_000, "Đủ chứng từ"),
        ("ORD-2607", "2026-11-12", "NV02", "KH-NTL2", "Nhà thuốc Bảo Ngọc", "OTC", 165_000_000, 8_250_000, "Đủ chứng từ"),
        ("ORD-2608", "2026-11-14", "NV06", "KH-DA01", "Nhà thuốc Việt Đức", "OTC", 110_000_000, 4_400_000, "Đủ chứng từ"),
        ("ORD-2609", "2026-11-16", "NV01", "KH-HD09", "Nhà thuốc Lan Anh", "OTC", 175_000_000, 8_750_000, "Đủ chứng từ"),
        ("ORD-2610", "2026-11-18", "NV03", "KH-HBT4", "Phòng khám Tâm Đức", "ETC", 190_000_000, 9_500_000, "Đủ chứng từ"),
        ("ORD-2611", "2026-11-20", "NV05", "KH-BD02", "Nhà thuốc Quốc Tế", "OTC", 260_000_000, 13_000_000, "Đủ chứng từ"),
        ("ORD-2612", "2026-11-22", "NV04", "KH-GL03", "Nhà thuốc Gia Lâm", "OTC", 135_000_000, 5_400_000, "Đủ chứng từ"),
        ("ORD-2613", "2026-11-24", "NV02", "KH-CG08", "Nhà thuốc Thăng Long", "OTC", 155_000_000, 7_750_000, "Đủ chứng từ"),
        ("ORD-2614", "2026-11-26", "NV06", "KH-SS02", "Nhà thuốc Sóc Sơn", "OTC", 105_000_000, 4_200_000, "Chờ đối soát"),
        ("ORD-2615", "2026-11-28", "NV03", "KH-HK07", "Nhà thuốc Tràng Tiền", "OTC", 115_000_000, 5_750_000, "Đủ chứng từ"),
    ]
    for r_idx, row in enumerate(sample_orders, 2):
        for c_idx, val in enumerate(row, 1):
            cell = sd.cell(row=r_idx, column=c_idx, value=val)
            if c_idx in (7, 8):
                cell.number_format = "#,##0"
    style_table(sd, 1, 16, 9)
    sd.freeze_panes = "A2"

    # 4. Promotion_Cost sheet
    pc = wb.create_sheet("Promotion_Cost")
    pc_headers = ["Mã CTKM", "Tên Chương Trình", "Kênh Áp Dụng", "Ngân Sách Duyệt (VND)", "Chi Phí Thực Tế (VND)", "Doanh Số Tạo Ra (VND)", "Tỷ Lệ Chi Phí / DS"]
    for idx, h in enumerate(pc_headers, 1):
        pc.cell(row=1, column=idx, value=h)
    promos = [
        ("KM-2611-A", "Chiết khấu bậc thang Nhà thuốc OTC", "OTC", 45_000_000, 41_500_000, 1_100_000_000),
        ("KM-2611-B", "Trả thưởng trưng bày Chuỗi nhà thuốc", "Chuỗi", 30_000_000, 27_000_000, 450_000_000),
        ("KM-2611-C", "Hỗ trợ hội thảo Phòng khám ETC", "ETC", 25_000_000, 18_750_000, 375_000_000),
    ]
    for r_idx, (code, name, ch, bud, act, rev) in enumerate(promos, 2):
        pc.cell(row=r_idx, column=1, value=code)
        pc.cell(row=r_idx, column=2, value=name)
        pc.cell(row=r_idx, column=3, value=ch)
        for col_i, val in [(4, bud), (5, act), (6, rev)]:
            c = pc.cell(row=r_idx, column=col_i, value=val)
            c.number_format = "#,##0"
        c_ratio = pc.cell(row=r_idx, column=7, value=f"=E{r_idx}/F{r_idx}")
        c_ratio.number_format = "0.0%"
    style_table(pc, 1, 4, 7)

    for ws in wb.worksheets:
        autofit(ws)
    wb.save(OUT_DIR / "01_Sales_KPI_&_Promotion_Dashboard_Template.xlsx")


def build_iso_register_workbook():
    wb = openpyxl.Workbook()

    ws1 = wb.active
    ws1.title = "BM-KD-01_Ho_So_ISO"
    ws1["A1"] = "DANH MỤC KIỂM SOÁT HỒ SƠ & VĂN BẢN BÁN HÀNG THEO CHUẨN ISO 9001"
    ws1["A1"].font = TITLE_FONT
    ws1["A2"] = "Mã biểu mẫu: BM-KD-01 | Phiên bản: Rev 01 | Chủ sở hữu: Bộ phận Sales Admin"
    ws1["A2"].font = SUB_FONT

    headers = ["Mã Tài Liệu", "Tên Văn Bản / Hợp Đồng", "Loại Hồ Sơ", "Phiên Bản", "Ngày Ban Hành", "Bộ Phận Liên Quan", "Vị Trí Lưu Bản Cứng", "Đường Dẫn Bản Mềm", "Trạng Thái"]
    for i, h in enumerate(headers, 1):
        ws1.cell(row=4, column=i, value=h)
    rows = [
        ("QT-KD-01", "Quy trình Tiếp nhận & Xử lý Đơn hàng B2B", "Quy trình (SOP)", "Rev 02", "2026-01-15", "Kinh doanh - Kho - Kế toán", "Tủ A1 - Ngăn 01", "/ISO/01_Quy_Trinh/QT-KD-01_v2.pdf", "Hiệu lực"),
        ("QT-KD-02", "Quy trình Khởi tạo & Bảo mật Data Khách hàng", "Quy trình (SOP)", "Rev 01", "2026-02-01", "Sales Admin - TGĐ", "Tủ A1 - Ngăn 01", "/ISO/01_Quy_Trinh/QT-KD-02_v1.pdf", "Hiệu lực"),
        ("BM-KD-01", "Biểu mẫu Báo giá & Chính sách Khuyến mại", "Biểu mẫu", "Rev 03", "2026-03-10", "Kinh doanh - Tài chính", "Tủ A1 - Ngăn 02", "/ISO/02_Bieu_Mau/BM-KD-01_Bao_Gia.xlsx", "Hiệu lực"),
        ("BM-KD-02", "Phiếu Đề nghị Thanh toán Trả thưởng Khách hàng", "Biểu mẫu", "Rev 01", "2026-04-01", "Sales Admin - Kế toán", "Tủ A2 - Ngăn 01", "/ISO/02_Bieu_Mau/BM-KD-02_Tra_Thuong.xlsx", "Hiệu lực"),
        ("HD-26-001", "Hợp đồng Nguyên tắc - Chuỗi Pharma Care", "Hợp đồng KH", "Bản gốc", "2026-05-12", "Kinh doanh - Pháp chế", "Tủ B1 - Kẹp 01", "/ISO/03_Hop_Dong/2026/HD-26-001.pdf", "Đang hiệu lực"),
        ("HD-26-002", "Phụ lục Chính sách Thưởng Quý IV - MedPlus", "Phụ lục HĐ", "Bản gốc", "2026-10-01", "Kinh doanh - Kế toán", "Tủ B1 - Kẹp 02", "/ISO/03_Hop_Dong/2026/HD-26-002.pdf", "Đang hiệu lực"),
    ]
    for r_idx, row in enumerate(rows, 5):
        for c_idx, val in enumerate(row, 1):
            ws1.cell(row=r_idx, column=c_idx, value=val)
    style_table(ws1, 4, 10, 9)
    ws1.freeze_panes = "A5"

    ws2 = wb.create_sheet("BM-KD-02_Master_Data_KH")
    m_headers = ["Mã KH", "Tên Khách Hàng", "Nhóm Kênh", "Địa Bàn", "NV Phụ Trách", "Hạn Mức Tín Dụng", "Trạng Thái Data", "Kiểm Tra Trùng Mã"]
    for i, h in enumerate(m_headers, 1):
        ws2.cell(row=1, column=i, value=h)
    m_rows = [
        ("KH-HD01", "Nhà thuốc Minh Tâm", "OTC", "Hà Đông", "NV01", 150_000_000, "Đã chuẩn hóa"),
        ("KH-CG04", "Chuỗi Pharma Care", "Chuỗi", "Cầu Giấy", "NV02", 300_000_000, "Đã chuẩn hóa"),
        ("KH-HK02", "Nhà thuốc An Khang HN", "OTC", "Hoàn Kiếm", "NV03", 120_000_000, "Đã chuẩn hóa"),
        ("KH-TX03", "Phòng khám Đa khoa 108B", "ETC", "Thanh Xuân", "NV01", 250_000_000, "Đã chuẩn hóa"),
    ]
    for r_idx, row in enumerate(m_rows, 2):
        for c_idx, val in enumerate(row, 1):
            c = ws2.cell(row=r_idx, column=c_idx, value=val)
            if c_idx == 6:
                c.number_format = "#,##0"
        ws2.cell(row=r_idx, column=8, value=f'=IF(COUNTIF($A$2:$A$100, A{r_idx})>1, "TRÙNG MÃ!", "Hợp lệ")')
    style_table(ws2, 1, 5, 8)

    for ws in wb.worksheets:
        autofit(ws)
    wb.save(OUT_DIR / "02_ISO_Document_&_Customer_Master_Register.xlsx")


def build_purchasing_workbook():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "So_Sanh_Bao_Gia_NCC"
    ws["A1"] = "BẢNG SO SÁNH BÁO GIÁ NHÀ CUNG CẤP (CCDC & QUÀ TẶNG KHÁCH HÀNG)"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "Áp dụng quy trình đối chiếu tối thiểu 3 báo giá trước khi trình duyệt mua sắm"
    ws["A2"].font = SUB_FONT

    headers = ["STT", "Hạng Mục Cần Mua", "ĐVT", "Số Lượng", "Đơn Giá NCC A", "Đơn Giá NCC B", "Đơn Giá NCC C", "Giá Tốt Nhất", "Thành Tiền Tối Ưu", "NCC Đề Xuất"]
    for i, h in enumerate(headers, 1):
        ws.cell(row=4, column=i, value=h)
    items = [
        (1, "Áo đồng phục Polo nhân viên kinh doanh", "Chiếc", 120, 185_000, 172_000, 190_000),
        (2, "Sổ da + Bút ký in logo tặng khách hàng OTC", "Bộ", 300, 95_000, 102_000, 88_000),
        (3, "Kệ trưng bày POSM tại điểm bán", "Cái", 80, 320_000, 305_000, 315_000),
        (4, "Bộ ấm chén quà Tết tri ân khách hàng VIP", "Bộ", 60, 460_000, 480_000, 445_000),
    ]
    for idx, (stt, name, unit, qty, p1, p2, p3) in enumerate(items, 5):
        ws.cell(row=idx, column=1, value=stt)
        ws.cell(row=idx, column=2, value=name)
        ws.cell(row=idx, column=3, value=unit)
        ws.cell(row=idx, column=4, value=qty)
        for col_i, price in [(5, p1), (6, p2), (7, p3)]:
            c = ws.cell(row=idx, column=col_i, value=price)
            c.number_format = "#,##0"
        c_min = ws.cell(row=idx, column=8, value=f"=MIN(E{idx}:G{idx})")
        c_min.number_format = "#,##0"
        c_tot = ws.cell(row=idx, column=9, value=f"=D{idx}*H{idx}")
        c_tot.number_format = "#,##0"
        ws.cell(row=idx, column=10, value=f'=IF(H{idx}=E{idx},"NCC A",IF(H{idx}=F{idx},"NCC B","NCC C"))')

    ws.cell(row=9, column=2, value="TỔNG NGÂN SÁCH DỰ KIẾN").font = BOLD_FONT
    c_sum = ws.cell(row=9, column=9, value="=SUM(I5:I8)")
    c_sum.font = BOLD_FONT
    c_sum.number_format = "#,##0"

    style_table(ws, 4, 9, 10)
    autofit(ws)
    wb.save(OUT_DIR / "03_Purchasing_&_Gift_Supply_Tracker.xlsx")


if __name__ == "__main__":
    build_sales_kpi_workbook()
    build_iso_register_workbook()
    build_purchasing_workbook()
    print("Generated 3 Excel templates successfully in", OUT_DIR)
