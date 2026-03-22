import os
from mapping import ACName, ACNoOcean, BankName, SwiftCodeOcean, Container, AmountHKD, AmountUSD, AmountEUR, Total
from dataclasses import dataclass
from openpyxl import load_workbook
from config import CURRENT_YEAR, ORDER_NO_PRE, HALLOWEEN_PRE, CHRISTMAS_PRE, ORDER_NO, HALLOWEEN, CHRISTMAS, ORDER_CONTRACT_COLUMN_NAME, HALLOWEEN_CONTRACT_COLUMN_NAME, CHRISTMAS_CONTRACT_COLUMN_NAME, ORDER_AMOUNT_COLUMN_NAME, HALLOWEEN_AMOUNT_COLUMN_NAME, CHRISTMAS_AMOUNT_COLUMN_NAME
from datetime import datetime
from config import TESTSHEET
import re

def list_subfolders(path):
    return [f.path for f in os.scandir(path) if f.is_dir()]


def list_files(path):
    return [f.path for f in os.scandir(path) if f.is_file() and not "~" in f.name]


def extract_file_name_from_file_path(path):
    return path.split("\\")[-1].strip(".xlsx").strip(".xls")


def read_file_xlsx_flat(file_path):
    workbook = load_workbook(filename=file_path, data_only=True)
    all_sheets = workbook.worksheets
    ocean_items = []
    print(f"file_path: {file_path}")

    for sheet in all_sheets:
        print(f"sheet.title: {sheet.title}")

        ref = extract_file_name_from_file_path(file_path) + "-" + sheet.title
        ac_name = next((x.value.split(":")[-1].strip(" ") for x in sheet["A"] if x.value and ACName.replace(" ", "") in str(x.value).replace(" ", "")), None)
        ac_no = next((x.value.split(":")[-1].strip(" ") for x in sheet["A"] if x.value and ACNoOcean.replace(" ", "") in str(x.value).replace(" ", "")), None)
        bank_name = next((x.value.split(":")[-1].strip(" ") for x in sheet["A"] if x.value and BankName.replace(" ", "") in str(x.value).replace(" ", "")), None)
        swift_code = next((x.value.split(":")[-1].strip(" ") for x in sheet["A"] if x.value and SwiftCodeOcean.replace(" ", "") in str(x.value).replace(" ", "")), None)
        table_header_row = next((x.row for x in sheet["A"] if x.value and str(x.value).replace(" ", "").startswith(Container.replace(" ", ""), None)))
        table_end_row = next((x.row for x in sheet["A"] if x.value and Total.replace(" ", "") in str(x.value).replace(" ", "")), None)
        print(f"table_heaer_row: {table_header_row}")

        amount_type = sheet["E"][table_header_row-1].value
        amount_hkd = None
        amount_usd = None
        amount_eur = None
        if amount_type.replace(" ", "") == AmountHKD:
            amount_hkd = sheet["E"][table_end_row-1].value
        elif amount_type.replace(" ", "") == AmountUSD:
            amount_usd = sheet["E"][table_end_row-1].value
        elif amount_type.replace(" ", "") == AmountEUR:
            amount_eur = sheet["E"][table_end_row-1].value
        else:
            raise Exception(f"unexpected amount type: {amount_type}")
        dept_c = sheet["C"][table_end_row-1].value
        dept_x = sheet["D"][table_end_row-1].value
        containers = []
        invoices = []
        remarks = []
        for index in range(table_header_row + 2, table_end_row):
            row = sheet[index]
            if row[0].value:
                containers.append(row[0].value)
            if row[1].value:
                invoices.append(row[1].value)
            if row[5].value:
                remarks.append(row[5].value)

        ocean_items.append(OceanItem(ACName=ac_name, ACNo=ac_no, BankName=bank_name, SwiftCode=swift_code, AmountHKD=amount_hkd, AmountUSD=amount_usd, AmountEUR=amount_eur, Container=",".join(containers), Invoice=",".join(invoices), DeptC=dept_c, DeptX=dept_x, Remark=",".join(remarks), Ref=ref))

    return ocean_items


def read_ocean_items(path):
    year_folders = list_subfolders(path)
    print(f"year_folders: {year_folders}")
    items = {}
    for year_folder in year_folders:
        files = list_files(year_folder)
        # print(f"files in {year_folder}： {files}")
        file_datas = []
        for file in files:
            file_data = read_file_xlsx_flat(file)
            file_datas.extend(file_data)
        items[year_folder] = file_datas

    return items


@dataclass
class OceanItem:
    ACName: str
    ACNo: str
    SwiftCode: str
    BankName: str
    AmountHKD: float
    AmountUSD: float
    AmountEUR: float
    Container: str
    Invoice: str
    DeptC: str
    DeptX: str
    Remark: str
    Ref: str

    def __lt__(self, other):
        return self.Supplier < other.Supplier
