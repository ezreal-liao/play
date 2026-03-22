from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from mapping import Dept, Supplier, CompanyName, OurACRef, SupplierInvoice, BeneficiaryName, SCAmount, SFDate, BeneficiaryBank, SwiftCode, ACNo, GrossAmount, DepositUSD, ChargeNew, Refund, NetPayableUSD, Remark, RefNo
from datetime import datetime
from config import NUMBER_FORMAT, CURRENT_YEAR

import os

COLOR_RGB = "D8E4BC"
ZOOM_SCALE = 60
THIN_BORDER = Side(border_style="thin", color="000000")
BORDER = Border(top=THIN_BORDER, left=THIN_BORDER, right=THIN_BORDER, bottom=THIN_BORDER)

def extract_month_from_path(path):
    return path.split("\\")[-1]

def write_summary(items, output_path):
    workbook = Workbook()

    write_monthly_summary(items, workbook)

    write_annual_summary(items, workbook)

    if not os.path.exists(output_path):
        os.makedirs(output_path)

    workbook.remove(workbook["Sheet"])
    workbook.save(output_path + f"\\{CURRENT_YEAR} USD Payment statement summary_{datetime.now().strftime('%Y-%m-%d-%H-%M-%S')}.xlsx")


def write_annual_summary(items, workbook):
    annual_sheet = workbook.create_sheet("总表")
    annual_sheet.append(
        [Dept, Supplier, CompanyName, SupplierInvoice, OurACRef, SCAmount, SFDate, BeneficiaryName, BeneficiaryBank,
         SwiftCode, ACNo, GrossAmount, DepositUSD, ChargeNew, Refund, NetPayableUSD, Remark, RefNo])
    class_map = {}
    for sub_dict in items.values():
        for key, value in sub_dict.items():
            if key in class_map:
                class_map[key].extend(value)
            else:
                class_map[key] = value

    cur_year_suffix = str(CURRENT_YEAR - 2000)
    pre_year_suffix = str(CURRENT_YEAR - 2001)
    sorted_types = [f"{pre_year_suffix}purchase", f"{pre_year_suffix}deposit",  f"{cur_year_suffix}purchase", f"{cur_year_suffix}deposit"]
    sorted_class_map = {k:class_map[k] for k in sorted_types if k in class_map}
    for typed, typedItems in sorted_class_map.items():
        data = [None] * 18
        year = CURRENT_YEAR - 1
        remark = "DEPOSIT"
        if typed == f"{cur_year_suffix}deposit" or typed == f"{cur_year_suffix}purchase":
            year = CURRENT_YEAR
        if typed == f"{cur_year_suffix}purchase":
            remark = "PURCHASE"
        if typed == f"{pre_year_suffix}purchase":
            remark = "AP/PURCHASE"
        data[2] = str(year) + " " + remark
        data[16] = remark
        annual_sheet.append(data)
        for item in typedItems:
            item_data = [None] * 18
            item_data[0] = item.Dept
            item_data[1] = item.Supplier
            item_data[2] = item.CompanyName
            item_data[3] = item.SupplierInvoice
            item_data[4] = item.OurACRef
            item_data[5] = item.SCAmount
            item_data[6] = item.SFDate
            item_data[7] = item.BeneficiaryName
            item_data[8] = item.BeneficiaryBank
            item_data[9] = item.SwiftCode
            item_data[10] = item.ACNo
            item_data[11] = item.GrossAmount
            item_data[12] = item.DepositUSD
            item_data[13] = item.Charge
            item_data[14] = item.Refund
            item_data[15] = item.NetPayableUSD
            item_data[16] = item.Remark
            item_data[17] = item.RefNo

            annual_sheet.append(item_data)
    annual_all_items = [item for sublist in sorted_class_map.values() for item in sublist]
    annual_gross_amount_sum = sum(item.GrossAmount for item in annual_all_items if
                                  isinstance(item.GrossAmount, float) or isinstance(item.GrossAmount, int))
    annual_deposit_usd_sum = sum(item.DepositUSD for item in annual_all_items if
                                 isinstance(item.DepositUSD, float) or isinstance(item.DepositUSD, int))
    annual_charge_sum = sum(
        item.Charge for item in annual_all_items if isinstance(item.Charge, float) or isinstance(item.Charge, int))
    annual_refund_sum = sum(item.Refund for item in annual_all_items if
                                isinstance(item.Refund, float) or isinstance(item.Refund, int))
    annual_net_payable_usd_sum = sum(item.NetPayableUSD for item in annual_all_items if
                                     isinstance(item.NetPayableUSD, float) or isinstance(item.NetPayableUSD, int))
    data = [None] * 18
    data[10] = "T.T. Stettlement (汇款总金额）"
    data[11] = annual_gross_amount_sum
    data[12] = annual_deposit_usd_sum
    data[13] = annual_charge_sum
    data[14] = annual_refund_sum
    data[15] = annual_net_payable_usd_sum
    annual_sheet.append(data)
    for row in annual_sheet:
        row[5].number_format = NUMBER_FORMAT
        row[6].number_format = "dd-mmm-yy"
        row[11].number_format = NUMBER_FORMAT
        row[12].number_format = NUMBER_FORMAT
        row[13].number_format = NUMBER_FORMAT
        row[14].number_format = NUMBER_FORMAT
        row[15].number_format = NUMBER_FORMAT
        if not row[1].value:
            for cell in row:
                cell.fill = PatternFill(fgColor=COLOR_RGB, fill_type="solid")
        for cell in row:
            annual_sheet.row_dimensions[cell.row].hight = 100
            cell.font = Font(name="Times New Roman", size=16, bold=True)
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            cell.border = BORDER

    for column in annual_sheet.columns:
        cells = [cell for cell in column]
        total_length = sum(len(str(cell.value)) for cell in cells if len(str(cell.value)) > 0)
        avg_width = total_length / len(cells)
        adjusted_width = avg_width + 10 if avg_width <= 64 else 64
        annual_sheet.column_dimensions[column[0].column_letter].width = adjusted_width
    annual_sheet.freeze_panes = "G2"
    annual_sheet.sheet_view.zoomScale = ZOOM_SCALE


def write_monthly_summary(items, workbook):
    for path, value in items.items():
        sheet = workbook.create_sheet(extract_month_from_path(path))
        sheet.append(
            [Dept, Supplier, CompanyName, SupplierInvoice, OurACRef, SCAmount, SFDate, BeneficiaryName, BeneficiaryBank,
             SwiftCode, ACNo, GrossAmount, DepositUSD, ChargeNew, Refund, NetPayableUSD, Remark, RefNo])

        # 動態計算年份後綴（當前年份往前1年到當前年份）
        cur_year_suffix = str(CURRENT_YEAR - 2000)
        pre_year_suffix = str(CURRENT_YEAR - 2001)
        sorted_types = [f"{pre_year_suffix}purchase", f"{pre_year_suffix}deposit", f"{cur_year_suffix}purchase", f"{cur_year_suffix}deposit"]
        sorted_items = {k:value[k] for k in sorted_types if k in value}
        all_items = [item for sublist in sorted_items.values() for item in sublist]

        for item in all_items:
            if not (isinstance(item.GrossAmount, float) or isinstance(item.GrossAmount, int)):
                print(f"not amount gross: {item.GrossAmount}, refNo: {item.RefNo}, our ac ref: {item.OurACRef}")
            if not (isinstance(item.DepositUSD, float) or isinstance(item.DepositUSD, int)):
                print(f"not amount deposit: {item.DepositUSD}, refNo: {item.RefNo}, our ac ref: {item.OurACRef}")
            if not (isinstance(item.Charge, float) or isinstance(item.Charge, int)):
                print(f"not amount charge: {item.Charge}, refNo: {item.RefNo}, our ac ref: {item.OurACRef}")
            if not (isinstance(item.Refund, float) or isinstance(item.Refund, int)):
                print(f"not amount refund: {item.Refund}, refNo: {item.RefNo}, our ac ref: {item.OurACRef}")
            if not (isinstance(item.NetPayableUSD, float) or isinstance(item.NetPayableUSD, int)):
                print(f"not amount netpayable: {item.NetPayableUSD}, refNo: {item.RefNo}, our ac ref: {item.OurACRef}")

        gross_amount_sum = sum(item.GrossAmount for item in all_items if
                               isinstance(item.GrossAmount, float) or isinstance(item.GrossAmount, int))
        deposit_usd_sum = sum(item.DepositUSD for item in all_items if
                              isinstance(item.DepositUSD, float) or isinstance(item.DepositUSD, int))
        charge_sum = sum(
            item.Charge for item in all_items if isinstance(item.Charge, float) or isinstance(item.Charge, int))
        refund_sum = sum(item.Refund for item in all_items if
                             isinstance(item.Refund, float) or isinstance(item.Refund, int))
        net_payable_usd_sum = sum(item.NetPayableUSD for item in all_items if
                                  isinstance(item.NetPayableUSD, float) or isinstance(item.NetPayableUSD, int))

        for typed, typedItems in sorted_items.items():
            data = [None] * 18
            year = CURRENT_YEAR - 1
            remark = "DEPOSIT"
            if typed == f"{cur_year_suffix}deposit" or typed == f"{cur_year_suffix}purchase":
                year = CURRENT_YEAR
            if typed == f"{cur_year_suffix}purchase":
                remark = "PURCHASE"
            if typed == f"{pre_year_suffix}purchase":
                remark = "AP/PURCHASE"
            data[2] = str(year) + " " + remark
            data[16] = remark
            sheet.append(data)
            for item in typedItems:
                item_data = [None] * 18
                item_data[0] = item.Dept
                item_data[1] = item.Supplier
                item_data[2] = item.CompanyName
                item_data[3] = item.SupplierInvoice
                item_data[4] = item.OurACRef
                item_data[5] = item.SCAmount
                item_data[6] = item.SFDate
                item_data[7] = item.BeneficiaryName
                item_data[8] = item.BeneficiaryBank
                item_data[9] = item.SwiftCode
                item_data[10] = item.ACNo
                item_data[11] = item.GrossAmount
                item_data[12] = item.DepositUSD
                item_data[13] = item.Charge
                item_data[14] = item.Refund
                item_data[15] = item.NetPayableUSD
                item_data[16] = item.Remark
                item_data[17] = item.RefNo

                sheet.append(item_data)

        data = [None] * 18
        data[10] = "T.T. Stettlement (汇款总金额）"
        data[11] = gross_amount_sum
        data[12] = deposit_usd_sum
        data[13] = charge_sum
        data[14] = refund_sum
        data[15] = net_payable_usd_sum
        sheet.append(data)


        for row in sheet:
            row[5].number_format = NUMBER_FORMAT
            row[6].number_format = "dd-mmm-yy"
            row[11].number_format = NUMBER_FORMAT
            row[12].number_format = NUMBER_FORMAT
            row[13].number_format = NUMBER_FORMAT
            row[14].number_format = NUMBER_FORMAT
            row[15].number_format = NUMBER_FORMAT
            if not row[1].value:
                for cell in row:
                    cell.fill = PatternFill(fgColor=COLOR_RGB, fill_type="solid")
            for cell in row:
                cell.font = Font(name="Times New Roman", size=16, bold=True)
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                cell.border = BORDER

        for column in sheet.columns:
            cells = [cell for cell in column if cell.value]
            total_length = sum(len(str(cell.value)) for cell in cells if len(str(cell.value)) > 0)
            avg_width = total_length / len(cells)
            adjusted_width = avg_width + 10 if avg_width <= 64 else 64
            sheet.column_dimensions[column[0].column_letter].width = adjusted_width

        for row in range(1, sheet.max_row + 1):
            sheet.row_dimensions[row].height = 40

        sheet.sheet_view.zoomScale = ZOOM_SCALE
        sheet.freeze_panes = "G2"
