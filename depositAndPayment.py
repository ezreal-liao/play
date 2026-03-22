from openpyxl import Workbook
from datetime import datetime
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from config import NUMBER_FORMAT, CURRENT_YEAR

import os

COLOR_RED = "FF0000"
COLOR_YELLOW = "FFFF00"
COLOR_BLUE = "00B0F0"
COLOR_PINK = "F2DCDB"

THIN_BORDER = Side(border_style="thin", color="000000")
BORDER = Border(top=THIN_BORDER, left=THIN_BORDER, right=THIN_BORDER, bottom=THIN_BORDER)

MONEY_COLUMN_INDEX = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 16, 19]
EXPENSE_COLUMN_INDEX = [3, 4, 7, 8, 11, 12]

def write_deposit_and_ap_detail(items, output_path):
    workbook = Workbook()
    sheet = workbook.create_sheet(f"{CURRENT_YEAR}USD")
    data = [None] * 20
    data[0] = "付款编号"
    data[1] = "AP"
    data[3] = "AP Expense"
    data[5] = "Purchase"
    data[7] = "Purchase Expense"
    data[9] = "Deposit"
    data[11] = "Deposit Expense"
    data[13] = "Total"

    sheet.append(data)
    data = ["", "C", "X", "C", "X", "C", "X", "C", "X", "C", "X", "C", "X", "", "", "", "Deposit Sum", "", "", "Purchase Sum"]
    sheet.append(data)

    populate_data(items, sheet)
    sum_row_no = len(items) + 2
    data = ["合计：", f"=SUM(B3:B{sum_row_no})", f'=SUM(C3:C{sum_row_no})', f'=SUM(D3:D{sum_row_no})', f'=SUM(E3:E{sum_row_no})', f'=SUM(F3:F{sum_row_no})', f'=SUM(G3:G{sum_row_no})', f'=SUM(H3:H{sum_row_no})', f'=SUM(I3:I{sum_row_no})', f'=SUM(J3:J{sum_row_no})', f'=SUM(K3:K{sum_row_no})', f'=SUM(L3:L{sum_row_no})', f'=SUM(M3:M{sum_row_no})', f'=SUM(N3:N{sum_row_no})', "", "", f'=SUM(Q3:Q{sum_row_no})', "", "", f'=SUM(T3:T{sum_row_no})']
    sheet.append(data)

    format_sheet(sheet)

    if not os.path.exists(output_path):
        os.makedirs(output_path)

    workbook.remove(workbook["Sheet"])
    workbook.save(output_path + f"\\Deposit & AP Details {CURRENT_YEAR}_{datetime.now().strftime('%Y-%m-%d-%H-%M-%S')}.xlsx")


def populate_data(items, sheet):
    row_no = 3
    for file, item_by_class in items.items():
        c_ap_items = []
        x_ap_items = []
        c_p_items = []
        x_p_items = []
        c_d_items = []
        x_d_items = []

        for class_type, class_items in item_by_class.items():
            class_name = class_type[2:]
            if class_name == "purchase":
                for item in class_items:
                    if item.Dept == "C":
                        if item.Remark.startswith("AP"):
                            c_ap_items.append(item)
                        else:
                            c_p_items.append(item)
                    else:
                        if item.Remark.startswith("AP"):
                            x_ap_items.append(item)
                        else:
                            x_p_items.append(item)

            if class_name == "deposit":
                for item in class_items:
                    if item.Dept == "C":
                        c_d_items.append(item)
                    else:
                        x_d_items.append(item)

        c_ap_total = sum(item.GrossAmount + item.DepositUSD + item.Refund for item in c_ap_items)
        x_ap_total = sum(item.GrossAmount + item.DepositUSD + item.Refund for item in x_ap_items)
        c_p_total = sum(item.GrossAmount + item.DepositUSD + item.Refund for item in c_p_items)
        x_p_total = sum(item.GrossAmount + item.DepositUSD + item.Refund for item in x_p_items)
        c_d_total = sum(item.GrossAmount + item.DepositUSD + item.Refund for item in c_d_items)
        x_d_total = sum(item.GrossAmount + item.DepositUSD + item.Refund for item in x_d_items)
        c_ap_expense = sum(item.Charge for item in c_ap_items)
        x_ap_expense = sum(item.Charge for item in x_ap_items)
        c_p_expense = sum(item.Charge for item in c_p_items)
        x_p_expense = sum(item.Charge for item in x_p_items)
        c_d_expense = sum(item.Charge for item in c_d_items)
        x_d_expense = sum(item.Charge for item in x_d_items)

        c_ap_total = c_ap_total if not c_ap_total == 0 else None
        x_ap_total = x_ap_total if not x_ap_total == 0 else None
        c_p_total = c_p_total if not c_p_total == 0 else None
        x_p_total = x_p_total if not x_p_total == 0 else None
        c_d_total = c_d_total if not c_d_total == 0 else None
        x_d_total = x_d_total if not x_d_total == 0 else None
        c_ap_expense = c_ap_expense if not c_ap_expense == 0 else None
        x_ap_expense = x_ap_expense if not x_ap_expense == 0 else None
        c_p_expense = c_p_expense if not c_p_expense == 0 else None
        x_p_expense = x_p_expense if not x_p_expense == 0 else None
        c_d_expense = c_d_expense if not c_d_expense == 0 else None
        x_d_expense = x_d_expense if not x_d_expense == 0 else None

        data = [file, c_ap_total, x_ap_total, c_ap_expense, x_ap_expense, c_p_total, x_p_total, c_p_expense, x_p_expense, c_d_total, x_d_total, c_d_expense, x_d_expense, f'=SUM(B{row_no}:M{row_no})', "", "", f'=SUM(J{row_no}:K{row_no})', "", "", f'=SUM(F{row_no}:G{row_no})']
        sheet.append(data)
        row_no += 1


def format_sheet(sheet):
    for row in sheet:
        for index in MONEY_COLUMN_INDEX:
            row[index].number_format = NUMBER_FORMAT

        for index in EXPENSE_COLUMN_INDEX:
            row[index].fill = PatternFill(fgColor=COLOR_PINK, fill_type="solid")

        for index in range(len(row)):
            row[index].alignment = Alignment(horizontal="center")
            sheet.row_dimensions[row[index].row].hight = 40
            row[index].font = Font(name="Times New Roman", size=12)
            row[index].border = BORDER

    for column in sheet.columns:
        cells = [cell for cell in column if cell.value and len(str(cell.value)) > 0]
        total_length = sum(len(str(cell.value)) for cell in cells)
        avg_width = total_length / len(cells) if len(cells) > 0 else total_length
        adjusted_width = avg_width + 6 if avg_width <= 48 else 48
        sheet.column_dimensions[column[0].column_letter].width = adjusted_width
    for index in range(len(sheet[1])):
        sheet[1][index].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        sheet[1][index].font = Font(name="Times New Roman", size=12, bold=True)
    for index in range(len(sheet[2])):
        sheet[2][index].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        sheet[2][index].font = Font(name="Times New Roman", size=12, bold=True)


    sheet[1][1].fill = PatternFill(fgColor=COLOR_RED, fill_type="solid")
    sheet[1][5].fill = PatternFill(fgColor=COLOR_YELLOW, fill_type="solid")
    sheet[1][9].fill = PatternFill(fgColor=COLOR_BLUE, fill_type="solid")

    sheet.merge_cells('A1:A2')
    sheet.merge_cells('N1:N2')
    sheet.merge_cells('B1:C1')
    sheet.merge_cells('D1:E1')
    sheet.merge_cells('F1:G1')
    sheet.merge_cells('H1:I1')
    sheet.merge_cells('J1:K1')
    sheet.merge_cells('L1:M1')

    sheet.freeze_panes = "A3"
