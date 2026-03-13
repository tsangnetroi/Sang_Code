import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
# Dữ liệu ví dụ (mỗi đơn có ngày bán)
orders = [
    {"Date": "2026-01-10", "Product": "A", "Price": 10000, "Qty": 2},
    {"Date": "2026-01-15", "Product": "B", "Price": 20000, "Qty": 1},
    {"Date": "2026-02-05", "Product": "C", "Price": 15000, "Qty": 3},
    {"Date": "2026-02-20", "Product": "D", "Price": 10000, "Qty": 4},
]
# Tạo dataframe
df = pd.DataFrame(orders)
# Chuyển cột ngày sang dạng datetime
df["Date"] = pd.to_datetime(df["Date"])
# Tính tổng tiền mỗi đơn
df["Total"] = df["Price"] * df["Qty"]
# Tạo cột tháng
df["Month"] = df["Date"].dt.to_period("M")
# Nhóm theo tháng và tính tổng doanh thu
monthly = df.groupby("Month")["Total"].sum().reset_index()
# thêm STT
monthly.insert(0, "STT", range(1, len(monthly) + 1))
# đổi tên cột
monthly.columns = ["STT", "THÁNG", "DOANH THU"]
# Xuất Excel
file = "bao_cao_thang.xlsx"
monthly.to_excel(file, index=False, startrow=3)
# Mở file để chỉnh format
wb = load_workbook(file)
ws = wb.active
# Tiêu đề
ws["A1"] = "BÁO CÁO DOANH THU THEO THÁNG"
ws.merge_cells("A1:C1")
ws["A1"].font = Font(size=12, bold=True)
ws["A1"].alignment = Alignment(horizontal="center")
# Header style
for cell in ws[4]:
    cell.font = Font(bold=True)
    cell.alignment = Alignment(horizontal="center")
# Kẻ bảng
thin = Side(style="thin")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
for row in ws.iter_rows(min_row=4, max_row=4 + len(monthly), min_col=1, max_col=3):
    for cell in row:
        cell.border = border
        cell.alignment = Alignment(horizontal="center")
# Tổng doanh thu
row_total = len(monthly) + 6
ws[f"A{row_total}"] = "TỔNG CỘNG"
ws[f"C{row_total}"] = monthly["DOANH THU"].sum()
ws[f"A{row_total}"].font = Font(bold=True)
ws[f"C{row_total}"].font = Font(bold=True)
# Auto giãn cột
for i, col in enumerate(ws.iter_cols(min_col=1, max_col=3), 1):
    max_length = 0
    column_letter = get_column_letter(i)
    for cell in col[3:]:  # bỏ qua tiêu đề
        if cell.value:
            max_length = max(max_length, len(str(cell.value)))
    ws.column_dimensions[column_letter].width = max_length + 4
# Lưu file
wb.save(file)
print("Xuất báo cáo tháng thành công!")