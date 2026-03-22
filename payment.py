from openpyxl import Workbook
from datetime import datetime
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from util import to_str
from config import NUMBER_FORMAT, CURRENT_YEAR

import os

COLOR_RGB = "CCFFCC"
ZOOM_SCALE = 60
THIN_BORDER = Side(border_style="thin", color="000000")
BORDER = Border(top=THIN_BORDER, left=THIN_BORDER, right=THIN_BORDER, bottom=THIN_BORDER)

# TODO update this in 2027
DEPT_MAP = {
    "X23" : "PX23",
    "X24" : "PX24",
    "X25" : "PX25",
    "X26" : "PX26",
    "W23" : "PW23",
    "W24" : "PW24",
    "W25" : "PW25",
    "W26" : "PW26",
    "C23" : "PCBY",
    "C24" : "PCBX",
    "C25" : "PCBW",
    "C26" : "PCBF"
}

REMARK_TYPES = ["10% DEPOSIT", "15% DEPOSIT", "20% DEPOSIT", "25% DEPOSIT", "30% DEPOSIT", "50% DEPOSIT", "DEPOSIT III", "DEPOSIT II", "DEPOSIT", "INVOICE BAL. PAYMENT", "BAL. PAYMENT", "FINAL PAYMENT", "INVOICE FULLY PAYMENT", "FULLY PAYMENT", "PARTIAL PAYMENT", "PURCHASE", "AP-2023", "AP-2024", "AP-2025", "Cancel the order", "LESS:Advance deposit", "Advance deposit"]
MONEY_COLUMN_INDEX = [3, 5, 6, 7, 8]

class ContinueOuterLoop(Exception): pass

def check_our_ac_ref(items):
    try:
        for item in items:
            for ref_no in DEPT_MAP.values():
                if ref_no in item.OurACRef:
                    raise ContinueOuterLoop
            return item.OurACRef
    except ContinueOuterLoop:
        pass

def check_remark(items):
    for item in items:
        if not get_remark_type(item):
            return item.Remark.replace("\n", "") + "， 文件： " + to_str(item.RefNo)

def get_remark_type(item):
    for remark_type in REMARK_TYPES:
        if remark_type in item.Remark:
            if remark_type == 'FULLY PAYMENT' or remark_type == 'PURCHASE' or remark_type.startswith('AP-20'):
                return 'FULLY PAYMENT'
            else:
                return remark_type

def write_payment_note(items, output_path):
    workbook = Workbook()
    sheet = workbook.create_sheet("payment note")
    data = [None] * 13
    data[3] = "=SUM(D3:D10000)"
    data[5] = "=SUM(F3:F10000)"
    data[6] = "=SUM(G3:G10000)"
    data[7] = "=SUM(H3:H10000)"
    data[8] = "=SUM(I3:I10000)"
    data[9] = "=SUM(J3:J10000)"
    data[10] = "=SUM(K3:K10000)"
    sheet.append(data)
    data = ["Date", "Supplier", "Beneficiary's Name", "Net Payable \nUSD", "Remark", f"Dept C \n{CURRENT_YEAR}", f"Dept X \n{CURRENT_YEAR}", f"Dept C \n{CURRENT_YEAR - 1}", f"Dept X \n{CURRENT_YEAR - 1}", f"Dept C \n{CURRENT_YEAR - 2}", f"Dept X \n{CURRENT_YEAR - 2}"]
    sheet.append(data)

    populate_data(items, sheet)

    format_sheet(sheet)

    if not os.path.exists(output_path):
        os.makedirs(output_path)

    workbook.remove(workbook["Sheet"])
    workbook.save(output_path + f"\\Payment Note {CURRENT_YEAR}_{datetime.now().strftime('%Y-%m-%d-%H-%M-%S')}.xlsx")


def populate_data(items, sheet):
    for file, all_items in items.items():
        items_by_beneficiary_name = {}
        for item in all_items:
            if item.BeneficiaryName + item.Supplier in items_by_beneficiary_name:
                items_by_beneficiary_name[item.BeneficiaryName + item.Supplier].append(item)
            else:
                items_by_beneficiary_name[item.BeneficiaryName + item.Supplier] = [item]

        for beneficiary_name_and_supplier, b_items in items_by_beneficiary_name.items():
            invalid_ref = check_our_ac_ref(b_items)
            if invalid_ref:
                print(f"根据合同号找不到组别, 合同号: {invalid_ref}")
                continue
            invalid_remark = check_remark(b_items)
            if invalid_remark:
                print(f"未分类的Remark, Remark: {invalid_remark}")
                continue
            data = [None] * 13
            data[1] = b_items[0].Supplier
            data[2] = b_items[0].BeneficiaryName

            cur_year_suffix = str(CURRENT_YEAR - 2000)
            pre_year_suffix = str(CURRENT_YEAR - 2001)
            pre_pre_year_suffix = str(CURRENT_YEAR - 2002)
            c_sum_cur = sum(item.NetPayableUSD for item in b_items if DEPT_MAP[f"C{cur_year_suffix}"] in item.OurACRef)
            c_sum_pre = sum(item.NetPayableUSD for item in b_items if DEPT_MAP[f"C{pre_year_suffix}"] in item.OurACRef)
            xw_sum_cur = sum(item.NetPayableUSD for item in b_items if DEPT_MAP[f"X{cur_year_suffix}"] in item.OurACRef or DEPT_MAP[f"W{cur_year_suffix}"] in item.OurACRef)
            xw_sum_pre = sum(item.NetPayableUSD for item in b_items if DEPT_MAP[f"X{pre_year_suffix}"] in item.OurACRef or DEPT_MAP[f"W{pre_year_suffix}"] in item.OurACRef)
            c_sum_pre_pre = sum(item.NetPayableUSD for item in b_items if DEPT_MAP[f"C{pre_pre_year_suffix}"] in item.OurACRef)
            xw_sum_pre_pre = sum(item.NetPayableUSD for item in b_items if DEPT_MAP[f"X{pre_pre_year_suffix}"] in item.OurACRef or DEPT_MAP[f"W{pre_pre_year_suffix}"] in item.OurACRef)
            total = c_sum_cur + c_sum_pre + xw_sum_cur + xw_sum_pre + c_sum_pre_pre + xw_sum_pre_pre
            data[3] = total
            data[5] = c_sum_cur if c_sum_cur > 0 else None
            data[6] = xw_sum_cur if xw_sum_cur > 0 else None
            data[7] = c_sum_pre if c_sum_pre > 0 else None
            data[8] = xw_sum_pre if xw_sum_pre > 0 else None
            data[9] = c_sum_pre_pre if c_sum_pre_pre > 0 else None
            data[10] = xw_sum_pre_pre if xw_sum_pre_pre > 0 else None

            ref_by_remark_type = {}
            for item in b_items:
                remark_type = get_remark_type(item)
                if remark_type in ref_by_remark_type:
                    ref_by_remark_type[remark_type].append(item.OurACRef)
                else:
                    ref_by_remark_type[remark_type] = [item.OurACRef]
            remark_summary = ""
            for remark_type, refs in ref_by_remark_type.items():
                remark_summary = remark_summary + remark_type + " FOR " + "/".join(refs) + ", "
            remark_summary = remark_summary.strip(" ").strip(",")
            data[4] = remark_summary
            sheet.append(data)


def format_sheet(sheet):
    for row in sheet:
        row[0].number_format = "dd-mmm-yy"
        row[3].number_format = NUMBER_FORMAT
        row[5].number_format = NUMBER_FORMAT
        row[6].number_format = NUMBER_FORMAT
        row[7].number_format = NUMBER_FORMAT
        row[8].number_format = NUMBER_FORMAT
        row[9].number_format = NUMBER_FORMAT
        row[10].number_format = NUMBER_FORMAT
        for index in range(len(row)):
            row[index].font = Font(name="Arial", size=16)
            if index == 1:
                row[index].alignment = Alignment(horizontal="center", vertical="center")
            else:
                if index in MONEY_COLUMN_INDEX:
                    row[index].alignment = Alignment(horizontal="right", vertical="center")
                else:
                    row[index].alignment = Alignment(horizontal="left", vertical="center")

            row[index].border = BORDER
    for column in sheet.columns:
        cells = [cell for cell in column if cell.value and len(str(cell.value)) > 0]
        max_length = 0
        for cell in cells:
            length = len(str(cell.value))
            if length > max_length:
                max_length = length
        # total_length = sum(len(str(cell.value)) for cell in cells)
        # avg_width = total_length / len(cells) if len(cells) > 0 else total_length
        # adjusted_width = avg_width + 12 if avg_width <= 64 else 64
        sheet.column_dimensions[column[0].column_letter].width = max_length + 8

    sheet.column_dimensions['C'].width = 88
    sheet.column_dimensions['E'].width = 118


    for index in range(len(sheet[1])):
        sheet[1][index].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        sheet[1][index].font = Font(name="Arial", size=16, bold=True, color="0000FF")

    for index in range(len(sheet[2])):
        sheet[2][index].fill = PatternFill(fgColor=COLOR_RGB, fill_type="solid")
        sheet[2][index].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if index > 4:
            sheet[2][index].font = Font(name="Arial", size=15, bold=True)
        else:
            sheet[2][index].font = Font(name="Arial", size=18, bold=True)


    for row in range(1, sheet.max_row + 1):
        if row == 2:
            sheet.row_dimensions[row].height = 60
        else:
            sheet.row_dimensions[row].height = 35.1
    sheet.freeze_panes = "A3"
    sheet.sheet_view.zoomScale = ZOOM_SCALE

