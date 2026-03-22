import os
from mapping import Dept, Supplier, CompanyName, OurACRef, SupplierInvoice, BeneficiaryName, SCAmount, SFDate, BeneficiaryBank, SwiftCode, ACNo, GrossAmount, Charge, ChargeNew, Refund, DepositUSD, NetPayableUSD, Remark, DepositClass, PurchaseClass, APPurchaseClass, EndRow
from dataclasses import dataclass
from openpyxl import load_workbook
from config import CURRENT_YEAR, ORDER_NO_PRE_PRE, HALLOWEEN_PRE_PRE, CHRISTMAS_PRE_PRE, ORDER_NO_PRE, HALLOWEEN_PRE, CHRISTMAS_PRE, ORDER_NO, HALLOWEEN, CHRISTMAS, ORDER_CONTRACT_COLUMN_NAME, HALLOWEEN_CONTRACT_COLUMN_NAME, CHRISTMAS_CONTRACT_COLUMN_NAME, ORDER_AMOUNT_COLUMN_NAME, HALLOWEEN_AMOUNT_COLUMN_NAME, CHRISTMAS_AMOUNT_COLUMN_NAME
from datetime import datetime
from config import TESTSHEET
import re

def list_subfolders(path):
    return [f.path for f in os.scandir(path) if f.is_dir()]


def list_files(path):
    return [f.path for f in os.scandir(path) if f.is_file() and not "~" in f.name]


def extract_ref_no_from_file_path(path):
    return path.split("\\")[-1].strip(".xlsx")


def read_file_xlsx(file_path, title = None):
    workbook = load_workbook(filename=file_path, data_only=True)
    sheet = workbook.active
    if title:
        sheet = workbook[title]
    header_row_no = next((x for x in sheet["A"] if x.value and x.value.replace(" ", "") == Dept.replace(" ", "")), None).row
    # print(f"header_row_no： {header_row_no}")
    header_row = sheet[header_row_no]

    # print(f"file_path: {file_path}")
    dept_col_no = 0
    supplier_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == Supplier.replace(" ", "")), None).column - 1
    company_name_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == CompanyName.replace(" ", "")), None).column - 1
    supplier_invoice_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == SupplierInvoice.replace(" ", "")), None).column - 1
    ourACRef_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == OurACRef.replace(" ", "")), None).column - 1
    beneficiaryName_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == BeneficiaryName.replace(" ", "")), None).column - 1
    SCAmount_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == SCAmount.replace(" ", "")), None).column - 1
    SFDate_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == SFDate.replace(" ", "")), None).column - 1
    BeneficiaryBank_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == BeneficiaryBank.replace(" ", "")), None).column - 1
    SwiftCode_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == SwiftCode.replace(" ", "")), None).column - 1
    ACNo_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == ACNo.replace(" ", "")), None).column - 1
    GrossAmount_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == GrossAmount.replace(" ", "")), None).column - 1
    DepositUSD_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == DepositUSD.replace(" ", "")), None).column - 1
    charge_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == Charge.replace(" ", "") or x.value.replace(" ", "") == ChargeNew.replace(" ", "")), None).column - 1
    refund_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == Refund.replace(" ", "")), None).column - 1

    NetPayableUSD_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == NetPayableUSD.replace(" ", "")), None).column - 1
    Remark_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == Remark.replace(" ", "")), None).column - 1

    # 動態計算年份範圍（當前年份往前2年到當前年份）
    years = list(range(CURRENT_YEAR - 2, CURRENT_YEAR + 1))
    
    # 動態初始化年份相關的row_number變量
    deposit_row_numbers = {}
    purchase_row_numbers = {}
    for year in years:
        deposit_row_numbers[year] = 0
        purchase_row_numbers[year] = 0

    for i, row in enumerate(sheet.rows):
        year = row[company_name_col_no].value
        remark = row[Remark_col_no].value
        year_str = str(year)
        
        # 檢查是否為目標年份之一
        if year_str in [str(y) for y in years]:
            year_int = int(year_str)
            if remark and remark.replace(" ", "") == DepositClass.replace(" ", ""):
                deposit_row_numbers[year_int] = i + 1
            if remark and (remark.replace(" ", "") == APPurchaseClass.replace(" ", "") or remark.replace(" ", "") == PurchaseClass.replace(" ", "")):
                purchase_row_numbers[year_int] = i + 1

    # 動態構建row_map
    row_map = {}
    for year in years:
        year_suffix = str(year)[-2:]  # 獲取年份後兩位，如 2023 -> "23"
        row_map[f"{year_suffix}deposit"] = deposit_row_numbers[year]
        row_map[f"{year_suffix}purchase"] = purchase_row_numbers[year]
    # print(f"row_map: {row_map}")

    filtered_row_map = {k: v for k,v in row_map.items() if v > 0}
    sorted_row_map = dict(sorted(filtered_row_map.items(), key=lambda item: item[1]))
    # print(f"sorted: {sorted_row_map}")
    values = list(sorted_row_map.values())
    mapped_row_dict = {k: [values[i], values[i+1]] if i < len(values) - 1 else [values[i], sheet.max_row] for i,k in enumerate(sorted_row_map)}
    # print(f"mapped_row_dict for {file_path}: {mapped_row_dict}")

    items_by_class = {}
    for key, value in mapped_row_dict.items():
        items = []
        for index in range(value[0], value[1]):
            row = sheet[index]
            if row[dept_col_no].value and not EndRow in row[dept_col_no].value:
                item = Item(Dept = row[dept_col_no].value, Supplier=row[supplier_col_no].value, CompanyName=row[company_name_col_no].value, SupplierInvoice=row[supplier_invoice_col_no].value, OurACRef=row[ourACRef_col_no].value, SCAmount=row[SCAmount_col_no].value, SFDate=row[SFDate_col_no].value, BeneficiaryName=row[beneficiaryName_col_no].value, BeneficiaryBank=row[BeneficiaryBank_col_no].value, SwiftCode=row[SwiftCode_col_no].value, ACNo=row[ACNo_col_no].value, GrossAmount=row[GrossAmount_col_no].value, DepositUSD=row[DepositUSD_col_no].value, Charge=row[charge_col_no].value, Refund=row[refund_col_no].value, NetPayableUSD=row[NetPayableUSD_col_no].value, Remark=row[Remark_col_no].value, RefNo=extract_ref_no_from_file_path(file_path))
                items.append(item)
        items_by_class[key] = items

    if title:
        for key, value in items_by_class.items():
            print(f"item size for {key}: {len(value)}")

    return items_by_class


def read_file_xlsx_flat(file_path, title = None):
    workbook = load_workbook(filename=file_path, data_only=True)
    sheet = workbook.active
    if title:
        sheet = workbook[title]
    header_row_no = next((x for x in sheet["A"] if x.value and x.value.replace(" ", "") == Dept.replace(" ", "")), None).row
    # print(f"header_row_no： {header_row_no}")
    header_row = sheet[header_row_no]

    # print(f"load file: {file_path}")
    # print(f"header_row_no: {header_row_no}")
    dept_col_no = 0
    supplier_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == Supplier.replace(" ", "")), None).column - 1
    company_name_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == CompanyName.replace(" ", "")), None).column - 1
    supplier_invoice_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == SupplierInvoice.replace(" ", "")), None).column - 1
    ourACRef_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == OurACRef.replace(" ", "")), None).column - 1
    beneficiaryName_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == BeneficiaryName.replace(" ", "")), None).column - 1
    SCAmount_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == SCAmount.replace(" ", "")), None).column - 1
    SFDate_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == SFDate.replace(" ", "")), None).column - 1
    BeneficiaryBank_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == BeneficiaryBank.replace(" ", "")), None).column - 1
    SwiftCode_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == SwiftCode.replace(" ", "")), None).column - 1
    ACNo_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == ACNo.replace(" ", "")), None).column - 1
    GrossAmount_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == GrossAmount.replace(" ", "")), None).column - 1
    DepositUSD_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == DepositUSD.replace(" ", "")), None).column - 1
    charge_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "").replace(" ", "") == Charge.replace(" ", "") or x.value.replace(" ", "").replace(" ", "") == ChargeNew.replace(" ", "")), None).column - 1
    refund_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == Refund.replace(" ", "")), None).column - 1
    NetPayableUSD_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == NetPayableUSD.replace(" ", "")), None).column - 1
    Remark_col_no = next((x for x in header_row if x.value and x.value.replace(" ", "") == Remark.replace(" ", "")), None).column - 1

    items = []
    for index in range(header_row_no + 1, sheet.max_row + 1):
        row = sheet[index]
        if row[dept_col_no].value and not EndRow in row[dept_col_no].value:
            item = Item(Dept = row[dept_col_no].value, Supplier=row[supplier_col_no].value, CompanyName=row[company_name_col_no].value, SupplierInvoice=row[supplier_invoice_col_no].value, OurACRef=row[ourACRef_col_no].value, SCAmount=row[SCAmount_col_no].value, SFDate=row[SFDate_col_no].value, BeneficiaryName=row[beneficiaryName_col_no].value, BeneficiaryBank=row[BeneficiaryBank_col_no].value, SwiftCode=row[SwiftCode_col_no].value, ACNo=row[ACNo_col_no].value, GrossAmount=row[GrossAmount_col_no].value, DepositUSD=row[DepositUSD_col_no].value, Charge=row[charge_col_no].value, Refund=row[refund_col_no].value, NetPayableUSD=row[NetPayableUSD_col_no].value, Remark=row[Remark_col_no].value, RefNo=extract_ref_no_from_file_path(file_path))
            items.append(item)

    if title:
        print(f"item size for {file_path}: {len(items)}")

    return items


def read_daily(path):
    month_folders = list_subfolders(path)
    sorted_month_folders = sorted(month_folders, key=lambda x:int(x.split("\\")[1][:-1]))

    print(f"sorted_month_folders: {sorted_month_folders}")
    month_dict = {}
    for month_folder in sorted_month_folders:
        files = list_files(month_folder)
        # print(f"files in {month_folder}： {files}")
        items = {}
        if TESTSHEET != "" and not (TESTSHEET in month_folder):
            print(f"not test folder, skip. {month_folder}")
            continue
        for file in files:
            file_data = read_file_xlsx(file)
            for key, value in file_data.items():
                if key in items:
                    items[key] = items[key] + value
                else:
                    items[key] = value
        #
        # for key, value in items.items():
        #     print(f"item size for {key}: {len(value)}")
        month_dict[month_folder] = items

    # for key, value in month_dict.items():
    #     all_items = [item for sublist in value.values() for item in sublist]
    #     print(f"items for {key}, total size: {len(all_items)}")
    #     for itemKey, itemValue in value.items():
    #         print(f"items for {key}: class: {itemKey}, item size: {len(itemValue)}")
    return month_dict


def read_by_excel(path):
    month_folders = list_subfolders(path)
    sorted_month_folders = sorted(month_folders, key=lambda x:int(x.split("\\")[1][:-1]))

    items = {}
    for month_folder in sorted_month_folders:
        files = list_files(month_folder)
        # print(f"files in {month_folder}： {files}")
        for file in files:
            file_data = read_file_xlsx_flat(file)
            items[extract_ref_no_from_file_path(file)] = file_data

    return items


def read_by_excel_by_class(path):
    month_folders = list_subfolders(path)
    sorted_month_folders = sorted(month_folders, key=lambda x:int(x.split("\\")[1][:-1]))

    items = {}
    for month_folder in sorted_month_folders:
        files = list_files(month_folder)
        # print(f"files in {month_folder}： {files}")
        for file in files:
            file_data = read_file_xlsx(file)
            items[extract_ref_no_from_file_path(file)] = file_data

    return items


def read_all_p_r_records(deposit_contracts, pre_deposit_contracts=None):
    # 合併 deposit_contracts 和 pre_deposit_contracts
    all_deposit_contracts = deposit_contracts
    if pre_deposit_contracts:
        all_deposit_contracts = list(set(deposit_contracts + pre_deposit_contracts))
    
    order_p_r_records = read_p_r_records(ORDER_NO, ORDER_CONTRACT_COLUMN_NAME, ORDER_AMOUNT_COLUMN_NAME, all_deposit_contracts)
    halloween_p_r_records = read_p_r_records(HALLOWEEN, HALLOWEEN_CONTRACT_COLUMN_NAME, HALLOWEEN_AMOUNT_COLUMN_NAME, all_deposit_contracts)
    christmas_p_r_records = read_p_r_records(CHRISTMAS, CHRISTMAS_CONTRACT_COLUMN_NAME, CHRISTMAS_AMOUNT_COLUMN_NAME, all_deposit_contracts)
    pre_order_p_r_records = read_p_r_records(ORDER_NO_PRE, ORDER_CONTRACT_COLUMN_NAME, ORDER_AMOUNT_COLUMN_NAME, all_deposit_contracts)
    pre_halloween_p_r_records = read_p_r_records(HALLOWEEN_PRE, HALLOWEEN_CONTRACT_COLUMN_NAME, HALLOWEEN_AMOUNT_COLUMN_NAME, all_deposit_contracts)
    pre_christmas_p_r_records = read_p_r_records(CHRISTMAS_PRE, CHRISTMAS_CONTRACT_COLUMN_NAME, CHRISTMAS_AMOUNT_COLUMN_NAME, all_deposit_contracts)
    pre_pre_order_p_r_records = read_p_r_records(ORDER_NO_PRE_PRE, ORDER_CONTRACT_COLUMN_NAME, ORDER_AMOUNT_COLUMN_NAME, all_deposit_contracts)
    pre_pre_halloween_p_r_records = read_p_r_records(HALLOWEEN_PRE_PRE, HALLOWEEN_CONTRACT_COLUMN_NAME, HALLOWEEN_AMOUNT_COLUMN_NAME, all_deposit_contracts)
    pre_pre_christmas_p_r_records = read_p_r_records(CHRISTMAS_PRE_PRE, CHRISTMAS_CONTRACT_COLUMN_NAME, CHRISTMAS_AMOUNT_COLUMN_NAME, all_deposit_contracts)
    return order_p_r_records + halloween_p_r_records + christmas_p_r_records + pre_order_p_r_records + pre_halloween_p_r_records + pre_christmas_p_r_records + pre_pre_order_p_r_records + pre_pre_halloween_p_r_records + pre_pre_christmas_p_r_records

def read_p_r_records(file_path, our_ac_ref_name, sc_amount_name, deposit_contracts):
    if len(file_path) == 0:
        return []
    print(f"load {file_path} ...")
    workbook = load_workbook(filename=file_path, data_only=True)
    sheet = workbook["USD"]
    header_row_no = next((x for x in sheet["A"] if x.value and x.value == our_ac_ref_name), None).row
    header_row = sheet[header_row_no]
    sc_amount_col_no = next((x for x in header_row if x.value and x.value == sc_amount_name), None).column - 1
    p_col_no_list = [x.column - 1 for x in header_row if x.value and re.search(r"P\d+$", x.value)]
    r_col_no_list = [x.column - 1 for x in header_row if x.value and re.search(r"R\d+$", x.value)]

    records = []
    print(f"max row: {sheet.max_row}")
    for index in range(header_row_no + 1, sheet.max_row + 1):
        row = sheet[index]
        our_ac_ref = row[0].value
        if not our_ac_ref:
            continue
        our_ac_ref = our_ac_ref.replace(" ", "")
        if not our_ac_ref in deposit_contracts:
            print(f"{our_ac_ref} not in deposit contracts")
            continue

        p_dict = {}
        for col_no in p_col_no_list:
            if row[col_no].value:
                p_dict[row[col_no+1].value.replace(second=len(p_dict))] = row[col_no].value
        r_dict = {}
        for col_no in r_col_no_list:
            if row[col_no].value:
                # print(f"file: {file_path}, row_num: {index}")
                r_dict[row[col_no+1].value.replace(second=len(r_dict))] = row[col_no].value

        all_p_pre = all(date < datetime(CURRENT_YEAR, 1, 1) for date in p_dict.keys())
        all_r_pre = all(date < datetime(CURRENT_YEAR, 1, 1) for date in r_dict.keys())

        if len(p_dict) == 0 or (all_p_pre and all_r_pre):
            continue

        p_dict_pre = {k:v for k,v in p_dict.items() if k < datetime(CURRENT_YEAR, 1, 1)}
        p_dict_cur = {k:v for k,v in p_dict.items() if k >= datetime(CURRENT_YEAR, 1, 1) and k < datetime(CURRENT_YEAR + 1, 1, 1)}
        r_dict_pre = {k:v for k,v in r_dict.items() if k < datetime(CURRENT_YEAR, 1, 1)}
        r_dict_cur = {k:v for k,v in r_dict.items() if k >= datetime(CURRENT_YEAR, 1, 1) and k < datetime(CURRENT_YEAR + 1, 1, 1)}

        if len(p_dict_pre) > 0:
            last_p_date_pre = max(p_dict_pre.keys())
            p_sum_pre = sum(v for v in p_dict_pre.values())
            p_dict_cur[last_p_date_pre] = p_sum_pre

        if len(r_dict_pre) > 0:
            last_r_date_pre = max(r_dict_pre.keys())
            r_sum_pre = sum(v for v in r_dict_pre.values())
            r_dict_cur[last_r_date_pre] = r_sum_pre

        record = PayReceiveRecord(OurACRef = our_ac_ref, SCAmount=row[sc_amount_col_no].value, PDict=p_dict_cur, RDict=r_dict_cur)
        records.append(record)

    return records


@dataclass
class Item:
    Dept: str
    Supplier: str
    CompanyName: str
    SupplierInvoice: str
    OurACRef: str
    SCAmount: float
    SFDate: str
    BeneficiaryName: str
    BeneficiaryBank: str
    SwiftCode: str
    ACNo: str
    GrossAmount: float
    DepositUSD: float
    Charge: float
    Refund: float
    NetPayableUSD: float
    Remark: str
    RefNo: str

    def __lt__(self, other):
        return self.Supplier < other.Supplier


@dataclass
class PayReceiveRecord:
    OurACRef: str
    SCAmount: float
    PDict: dict
    RDict: dict

    def __lt__(self, other):
        return self.OurACRef < other.OurACRef

