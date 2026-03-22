from openpyxl import Workbook
from datetime import datetime
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from itertools import groupby
from config import NUMBER_FORMAT, RECEIVING_REPORT_MONTH, CURRENT_YEAR
import os

COLOR_RGB = "D9D9D9"
ZOOM_SCALE = 60
THIN_BORDER = Side(border_style="thin", color="000000")
BORDER = Border(top=THIN_BORDER, left=THIN_BORDER, right=THIN_BORDER, bottom=THIN_BORDER)

def extract_month_from_path(path):
    return path.split("\\")[-1]

def extract_month_number_from(path):
    return path.split("\\")[-1][0]

def float_compare(a, b, epsilon=1e-2):
    return abs(a - b) < epsilon

def build_data_from_record(record, item, month_no, is_normal):
    if not float_compare(record.SCAmount, item.SCAmount):
        print(f"合同金额不一致， excel: {item.RefNo}, 合同号：{item.OurACRef}, 金额： {item.SCAmount} vs {record.SCAmount}")
    data = [None] * (12 + month_no * 4)
    data[0] = item.Dept
    data[1] = item.Supplier
    data[2] = item.OurACRef
    data[3] = item.SCAmount

    # get charge
    p_last_date = max(date for date in record.PDict.keys())
    p_last_date_with_0_second = p_last_date.replace(second=0)
    charge_items = {date: amount for date, amount in record.PDict.items() if date >= p_last_date_with_0_second}
    if len(charge_items) <= 1:
        charge = None
    else:
        the_first_p_date = min(charge_items.keys())
        del charge_items[the_first_p_date]
        charge = sum(charge_items.values())
        for date in charge_items.keys():
            del record.PDict[date]
    data[6 + month_no * 2] = charge

    if is_normal:
        p_last_date = max(date for date in record.PDict.keys())
        p_last_date_with_1st = datetime(p_last_date.year, p_last_date.month, 1)
        r_dict_before_p_last_month = {k:v for k,v in record.RDict.items() if k < p_last_date_with_1st}
        r_amount_sum_before_p_last_month = sum(r_dict_before_p_last_month.values())
        r_left_dates = {date for date in record.RDict.keys() if date >= p_last_date_with_1st}
        if len(r_left_dates) == 0:
            r_left_date = datetime(datetime.now().year, month_no, 1)
        else:
            r_left_date = min(r_left_dates)
        record.RDict = {k:v for k,v in record.RDict.items() if k >= p_last_date_with_1st}
        if r_left_date in record.RDict:
            record.RDict[r_left_date] = record.RDict[r_left_date] + r_amount_sum_before_p_last_month
        else:
            record.RDict[r_left_date] = r_amount_sum_before_p_last_month

    p_dict_cur = {k:v for k,v in record.PDict.items() if k >= datetime(CURRENT_YEAR, 1, 1)}
    p_dict_pre = {k:v for k,v in record.PDict.items() if k < datetime(CURRENT_YEAR, 1, 1)}
    r_dict_cur = {k:v for k,v in record.RDict.items() if k >= datetime(CURRENT_YEAR, 1, 1)}
    r_dict_pre = {k:v for k,v in record.RDict.items() if k < datetime(CURRENT_YEAR, 1, 1)}

    p_date_by_month = {}
    p_amount_by_month = {}

    for date, p in p_dict_cur.items():
        if date.month in p_date_by_month:
            p_date_by_month[date.month].append(date)
        else:
            p_date_by_month[date.month] = [date]
        if date.month in p_amount_by_month:
            p_amount_by_month[date.month].append(p)
        else:
            p_amount_by_month[date.month] = [p]

    p_last_date_by_month = { month: max(dates, key=lambda date: date.month) for month, dates in p_date_by_month.items() }
    p_amount_sum_by_month = { month: sum(amounts) for month, amounts in p_amount_by_month.items() }

    r_date_by_month = {}
    r_amount_by_month = {}
    for date, r in r_dict_cur.items():
        if date.month in r_date_by_month:
            r_date_by_month[date.month].append(date)
        else:
            r_date_by_month[date.month] = [date]
        if date.month in r_amount_by_month:
            r_amount_by_month[date.month].append(r)
        else:
            r_amount_by_month[date.month] = [r]

    r_last_date_by_month = { month: max(dates, key=lambda date: date.month) for month, dates in r_date_by_month.items() }
    r_amount_sum_by_month = { month: sum(amounts) for month, amounts in r_amount_by_month.items() }

    if len(p_dict_pre) > 0:
        p_date_pre = next(iter(p_dict_pre))
        p_value_pre = p_dict_pre[p_date_pre]
        data[4] = p_value_pre
        data[5] = p_date_pre

    if len(r_dict_pre) > 0:
        r_date_pre = next(iter(r_dict_pre))
        r_value_pre = r_dict_pre[r_date_pre]
        data[8 + month_no * 2] = r_value_pre
        data[9 + month_no * 2] = r_date_pre

    for month, p_date in p_last_date_by_month.items():
        if month <= month_no:
            data[4 + 2 * month] = p_amount_sum_by_month[month]
            data[5 + 2 * month] = p_date

    for month, r_date in r_last_date_by_month.items():
        if month <= month_no:
            data[8 + month_no * 2 + month * 2] = r_amount_sum_by_month[month]
            data[9 + month_no * 2 + month * 2] = r_date

    return data


def create_sheet(month, workbook):
    sheet = workbook.create_sheet(f"{month}月")
    data = [None] * (12 + month * 4)
    data[3] = "=SUM(D3:D10000)"
    data[4] = "=SUM(E3:E10000)"
    for i in range(1, month + 1):
        letter = get_column_letter(5 + i * 2)
        data[4 + i * 2] = f"=SUM({letter}3:{letter}10000)"
    letter = get_column_letter(7 + month * 2)
    data[6 + month * 2] = f"=SUM({letter}3:{letter}10000)"
    letter = get_column_letter(8 + month * 2)
    data[7 + month * 2] = f"=SUM({letter}3:{letter}10000)"
    letter = get_column_letter(9 + month * 2)
    data[8 + month * 2] = f"=SUM({letter}3:{letter}10000)"
    for i in range(1, month + 1):
        letter = get_column_letter(9 + month * 2 + i * 2)
        data[8 + month * 2 + i * 2] = f"=SUM({letter}3:{letter}10000)"

    letter = get_column_letter(11 + month * 4)
    data[10 + month * 4] = f"=SUM({letter}3:{letter}10000)"
    sheet.append(data)

    data = ["部门", "厂号", "合同号", "合同金额", "往年付款", "日期"]
    for i in range(1, month + 1):
        data.extend([f"{i}月份付款", "日期"])
    data.extend(["费用", "未付款", "往年收货", "日期"])
    for i in range(1, month + 1):
        data.extend([f"{i}月份收货", "日期"])
    data.extend(["已付款未收货", "备注"])
    sheet.append(data)
    return sheet

def write_report(items, records, output_path, pre_items=None):
    workbook = Workbook()
    sheet_dict = {}
    normal_record_dict = {}
    un_received_records = []
    deposit_items = [item for sublist in items.values() for type_name, typed_list in sublist.items() if "deposit" in type_name for item in typed_list ]
    deposit_items.sort(key=lambda x:x.OurACRef)
    grouped_item = {k: list(v) for k, v in groupby(deposit_items, key=lambda x:x.OurACRef)}
    item_by_our_ref = { our_ref.strip(): max(items, key=lambda item: item.RefNo) for our_ref, items in grouped_item.items() }
    
    # 如果有 pre_items，構建 pre_item_by_our_ref 並合併到 item_by_our_ref
    if pre_items:
        pre_deposit_items = [item for sublist in pre_items.values() for type_name, typed_list in sublist.items() if "deposit" in type_name for item in typed_list ]
        pre_deposit_items.sort(key=lambda x:x.OurACRef)
        pre_grouped_item = {k: list(v) for k, v in groupby(pre_deposit_items, key=lambda x:x.OurACRef)}
        pre_item_by_our_ref = { our_ref.strip(): max(items, key=lambda item: item.RefNo) for our_ref, items in pre_grouped_item.items() }
        # 合併 pre_item_by_our_ref 到 item_by_our_ref
        item_by_our_ref.update(pre_item_by_our_ref)
    sorted_records = sorted(records, key=lambda record: min(record.PDict.keys()))
    for record in sorted_records:
        p_sum = sum(p for p in record.PDict.values())
        refund = item_by_our_ref[record.OurACRef.strip()].Refund if record.OurACRef.strip() in item_by_our_ref else 0
        actual_sc_amount = record.SCAmount + refund
        if not float_compare(p_sum, actual_sc_amount) and p_sum < actual_sc_amount:
            continue

        r_sum = sum(r for r in record.RDict.values())

        if p_sum < r_sum and not float_compare(p_sum, r_sum):
            gap = r_sum - p_sum
            sorted_r_dates = sorted(record.RDict.keys(), reverse=True)
            for date in sorted_r_dates:
                if record.RDict[date] > gap or float_compare(record.RDict[date], gap):
                    record.RDict[date] = record.RDict[date] - gap
                    break
                else:
                    gap = gap - record.RDict[date]
                    del record.RDict[date]
            last_r_date = max(date for date in record.RDict.keys())
            print(f"p_total < r_total, p_total = {p_sum}, r_total = {r_sum}, 已调整, 合同号：{record.OurACRef}, 最後收貨日期： {last_r_date}")
            #recalculate p_sum and r_sum
            p_sum = sum(p for p in record.PDict.values())
            r_sum = sum(r for r in record.RDict.values())

        all_dates = []

        all_dates.extend(record.RDict.keys())
        all_dates.extend(record.PDict.keys())
        last_date = max(date for date in all_dates if date >= datetime(CURRENT_YEAR, 1, 1))
        last_month = last_date.month
        if len(RECEIVING_REPORT_MONTH) > 0 and not last_month in RECEIVING_REPORT_MONTH and not last_month == datetime.now().month:
            continue

        if float_compare(p_sum, r_sum):
            if last_month in normal_record_dict:
                normal_record_dict[last_month].append(build_data_from_record(record, item_by_our_ref[record.OurACRef.strip()], last_month, is_normal=True))
            else:
                normal_record_dict[last_month] = [build_data_from_record(record, item_by_our_ref[record.OurACRef.strip()], last_month, is_normal=True)]
        if not float_compare(p_sum, r_sum) and p_sum > r_sum:
            unreceived_report_month = datetime.now().month
            if datetime.now().year > CURRENT_YEAR:
                unreceived_report_month = 12
            un_received_records.append(build_data_from_record(record, item_by_our_ref[record.OurACRef.strip()], unreceived_report_month, is_normal=False))

    all_month = []
    all_month.extend(normal_record_dict.keys())
    report_month = datetime.now().month
    if datetime.now().year > CURRENT_YEAR:
        report_month = 12
    all_month.append(report_month)
    print(f"all_month: {all_month}")
    sorted_month = sorted(set(all_month))
    for month in sorted_month:
        sheet_dict[month] = create_sheet(month, workbook)

    current_month_row_num = 3
    for data in un_received_records:
        # 未付款
        data[7 + report_month * 2] = get_unpaid_formular(report_month, current_month_row_num)
        # 已付款未收货
        data[10 + report_month * 4] = get_paid_unreceived_formular(report_month, current_month_row_num)
        sheet_dict[report_month].append(data)
        current_month_row_num += 1

    empty_row = [None] * (12 + report_month * 4)
    empty_row[2] = "以下為已收完貨"
    sheet_dict[report_month].append(empty_row)

    for month, datas in normal_record_dict.items():
        if month == report_month:
            current_row_num = current_month_row_num + 1
        else:
            current_row_num = 3

        for data in datas:
            # 未付款
            data[7 + month * 2] = get_unpaid_formular(month, current_row_num)
            # 已付款未收货
            data[10 + month * 4] = get_paid_unreceived_formular(month, current_row_num)
            sheet_dict[month].append(data)
            current_row_num += 1

    for month, sheet in sheet_dict.items():
        format_sheet(month, sheet)

    if not os.path.exists(output_path):
        os.makedirs(output_path)

    workbook.remove(workbook["Sheet"])
    workbook.save(output_path + f"\\UBL预付款收货报告{CURRENT_YEAR}_{datetime.now().strftime('%Y-%m-%d-%H-%M-%S')}.xlsx")


def get_unpaid_formular(month, row_no):
    formular = f'=SUM(D{row_no}-E{row_no}'
    for i in range(1, month + 1):
        letter = get_column_letter(5 + i * 2)
        formular += f'-{letter}{row_no}'
    letter = get_column_letter(7 + month * 2)
    formular += f'-{letter}{row_no})'
    return formular

def get_paid_unreceived_formular(month, row_no):
    formular = f'=SUM(E{row_no}'
    for i in range(1, month + 1):
        letter = get_column_letter(5 + i * 2)
        formular += f'+{letter}{row_no}'
    letter = get_column_letter(7 + month * 2)
    formular += f'+{letter}{row_no}'
    letter = get_column_letter(9 + month * 2)
    formular += f'-{letter}{row_no}'
    for i in range(1, month + 1):
        letter = get_column_letter(9 + month * 2 + i * 2)
        formular += f'-{letter}{row_no}'
    formular += ')'
    return formular

def format_sheet(month_no, sheet):
    for row in sheet:
        row[3].number_format = NUMBER_FORMAT
        row[4].number_format = NUMBER_FORMAT
        row[5].number_format = "dd-mmm-yy"
        for i in range(1, month_no + 1):
            row[4 + i * 2].number_format = NUMBER_FORMAT
            row[5 + i * 2].number_format = "dd-mmm-yy"
        row[6 + month_no * 2].number_format = NUMBER_FORMAT
        row[7 + month_no * 2].number_format = NUMBER_FORMAT
        row[8 + month_no * 2].number_format = NUMBER_FORMAT
        row[9 + month_no * 2].number_format = "dd-mmm-yy"
        for i in range(1, month_no + 1):
            row[8 + month_no * 2 + i * 2].number_format = NUMBER_FORMAT
            row[9 + month_no * 2 + i * 2].number_format = "dd-mmm-yy"
        row[10 + month_no * 4].number_format = NUMBER_FORMAT

        for cell in row:
            cell.font = Font(name="Times New Roman", size=16)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = BORDER
    for column in sheet.columns:
        cells = [cell for cell in column if cell.value and len(str(cell.value)) > 0]
        if len(cells) > 0:
            total_length = sum(len(str(cell.value)) for cell in cells)
            avg_width = total_length / len(cells)
            adjusted_width = avg_width + 10 if avg_width <= 64 else 64
            sheet.column_dimensions[column[0].column_letter].width = adjusted_width
    for cell in sheet[2]:
        cell.fill = PatternFill(fgColor=COLOR_RGB, fill_type="solid")
        cell.font = Font(name="Times New Roman", size=16, bold=True)

    for row in range(1, sheet.max_row + 1):
        sheet.row_dimensions[row].height = 35.1
    sheet.freeze_panes = "E3"
    sheet.sheet_view.zoomScale = ZOOM_SCALE


