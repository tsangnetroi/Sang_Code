import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.cell.cell import MergedCell
#Dữ liệu thử nghiệm
orders = [
    {"Product": "Sản phẩm A", "Price": 10000, "Slg": 20},
    {"Product": "Sản phẩm B", "Price": 20000, "Slg": 10},
    {"Product": "Sản phẩm C", "Price": 30000, "Slg": 5},
]
#Chuyển đổi dữ liệu thành bảng và thêm cột tổng tiền
df = pd.DataFrame(orders)
df["Total"] = df["Price"] * df["Slg"]
rvn_day = df["Total"].sum()
#Xuất file excel, ví dụ ngày
report_day = "13-03-2026"
file = f"bao_cao_ngay_{report_day}.xlsx"
df.to_excel(file, index=False, startrow=2)
#Mở file excel để trang trí cho đẹp :}}
wb = load_workbook(file)
ws = wb.active
#Tiêu đề
ws["A1"] = "BÁO CÁO DOANH THU"
ws["A2"] = f"Ngày {report_day}"
ws.merge_cells("A1:D1")
ws.merge_cells("A2:D2")
ws["A1"].font = Font(size=16, bold=True)
ws["A1"].alignment = Alignment(horizontal="center")
ws["A2"].alignment = Alignment(horizontal="center")
#Kẻ bảng
thin = Side(style="thin")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
for row in ws.iter_rows(min_row=3, max_row=3 + len(df), min_col=1, max_col=4):
    for cell in row:
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center")
for cell in ws[3]:
    cell.font = Font(bold=True)
#Tổng doanh thu
row_total = len(df) + 4
ws[f"A{row_total}"] = "Tổng doanh thu:"
ws[f"B{row_total}"] = rvn_day
ws[f"A{row_total}"].font = Font(bold=True)
ws[f"B{row_total}"].font = Font(bold=True)
#Căn chỉnh sao cho vừa
from openpyxl.utils import get_column_letter
for i, col in enumerate(ws.iter_cols(min_col=1, max_col=4), 1):
    max_length = 0
    column_letter = get_column_letter(i)
    for cell in col:
        if cell.value:
            length = len(str(cell.value))
            if length > max_length:
                max_length = length
    ws.column_dimensions[column_letter].width = max_length + 4
#Lưu file
wb.save(file)
print("Xuất báo cáo thành công!")