from types import NoneType

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from mapping import Dept, Supplier, CompanyName, OurACRef, SupplierInvoice, BeneficiaryName, SCAmount, SFDate, BeneficiaryBank, SwiftCode, ACNo, GrossAmount, DepositUSD, ChargeNew, Refund, NetPayableUSD, Remark, RefNo
from datetime import datetime
from config import NUMBER_FORMAT, CURRENT_YEAR

import os


NUMBER_FORMAT_USD = '"US"$#,##0.00'
NUMBER_FORMAT_HKD = '"HKD"#,##0.00'
NUMBER_FORMAT_EUR = '"EUR"#,##0.00'
NORMAL_NUMBER_FORMAT = '#,##0.00'
MONEY_COLUMN_INDEX = [4,5,6,9,10]
ZOOM_SCALE = 64


def extract_year_from_path(path):
    return path.split("\\")[-1]

def write_ocean(items, output_path):
    workbook = Workbook()
    for year_path, items_by_year in items.items():
        sheet = workbook.create_sheet(f"{extract_year_from_path(year_path)}")
        data = ["A/C Name", "A/C No", "Bank Name", "Swift Code", "Amount \n(USD)", "Amount \n(HKD)", "Amount \n(EUR)", "Container", "Invoice", "Dept C", "Dept X", "Remark", "Ref"]
        sheet.append(data)
        for item in items_by_year:
            data = [None] * 13
            data[0] = item.ACName
            data[1] = item.ACNo
            data[2] = item.BankName
            data[3] = item.SwiftCode
            data[4] = item.AmountUSD
            data[5] = item.AmountHKD
            data[6] = item.AmountEUR
            data[7] = item.Container
            data[8] = item.Invoice
            data[9] = item.DeptC
            data[10] = item.DeptX
            data[11] = item.Remark
            data[12] = item.Ref
            sheet.append(data)

        data = [None] * 13
        line_count = len(items_by_year)
        data[3] = "Total:"
        data[4] = f"=SUM(E2:E{line_count+1})"
        data[5] = f"=SUM(F2:F{line_count+1})"
        data[6] = f"=SUM(G2:G{line_count+1})"
        data[9] = f"=SUM(J2:J{line_count+1})"
        data[10] = f"=SUM(K2:K{line_count+1})"
        sheet.append(data)
        data = [None] * 13
        data[8] = "Total:"
        data[9] = f"=J{line_count+2}+K{line_count+2}"
        sheet.append(data)
        format_sheet(sheet)

    if not os.path.exists(output_path):
        os.makedirs(output_path)

    workbook.remove(workbook["Sheet"])
    workbook.save(output_path + f"\\Ocean freight payment summary - {datetime.now().strftime('%Y-%m-%d-%H-%M-%S')}.xlsx")


def format_sheet(sheet):
    for row in sheet:
        row[4].number_format = NUMBER_FORMAT_USD
        row[5].number_format = NUMBER_FORMAT_HKD
        row[6].number_format = NUMBER_FORMAT_EUR
        row[9].number_format = NORMAL_NUMBER_FORMAT
        row[10].number_format = NORMAL_NUMBER_FORMAT
        for index in range(len(row)):
            row[index].font = Font(name="Times New Roman", size=16)
            if index == 1:
                row[index].alignment = Alignment(horizontal="center", vertical="center")
            else:
                if index in MONEY_COLUMN_INDEX:
                    row[index].alignment = Alignment(horizontal="center", vertical="center")
                else:
                    row[index].alignment = Alignment(horizontal="left", vertical="center")

    for index in range(len(sheet[1])):
        sheet[1][index].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        sheet[1][index].font = Font(name="Times New Roman", size=16, bold=True)

    for column in sheet.columns:
        cells = [cell for cell in column if cell.value and len(str(cell.value)) > 0]
        max_length = 0
        for cell in cells:
            length = len(str(cell.value))
            if length > max_length:
                max_length = length
        sheet.column_dimensions[column[0].column_letter].width = max_length + 8

    for row in range(1, sheet.max_row + 1):
        if row == 1:
            sheet.row_dimensions[row].height = 60
        else:
            sheet.row_dimensions[row].height = 45

    for index in range(len(sheet[1])):
        sheet[sheet.max_row - 1][index].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        sheet[sheet.max_row - 1][index].font = Font(name="Times New Roman", size=16, bold=True)
        sheet[sheet.max_row][index].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        sheet[sheet.max_row][index].font = Font(name="Times New Roman", size=16, bold=True)

    sheet.merge_cells(f'J{sheet.max_row}:K{sheet.max_row}')
    sheet.freeze_panes = "A2"
    sheet.sheet_view.zoomScale = ZOOM_SCALE


