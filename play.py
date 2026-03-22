from config import FOLDER, PRE_FOLDER, OUTPUT, TESTPATH, TESTSHEET, TESTFILE, SUMMARY, RECEIVING_REPORT, PAYMENT_NOTE, DEPOSIT_AND_AP_DETAIL, OCEAN_FREIGHT_PAYMENT_SUMMARY, OCEAN_FREIGHT_PAYMENT_FOLDER
from fileLoader import read_daily, read_file_xlsx, read_by_excel, read_all_p_r_records, read_by_excel_by_class
from oceanPaymentFileLoader import read_ocean_items
from summary import write_summary
from report import write_report
from payment import write_payment_note
from depositAndPayment import write_deposit_and_ap_detail
from oceanPaymentSummar import write_ocean

print(f"folderPath: {FOLDER}" )
print(f"outputPath: {OUTPUT}" )

def play():
    try:
        play_without_try()
    except Exception as e:
        print(f"error: {e}")

def play_without_try():
    if SUMMARY:
        items = read_daily(FOLDER)
        write_summary(items, OUTPUT)
    if RECEIVING_REPORT:
        items = read_daily(FOLDER)
        pre_items = read_daily(PRE_FOLDER)
        print("finished loading files.")
        deposit_contracts = [item.OurACRef for sublist in items.values() for type_name, typed_list in sublist.items() if "deposit" in type_name for item in typed_list ]
        pre_deposit_contracts = [item.OurACRef for sublist in pre_items.values() for type_name, typed_list in sublist.items() if "deposit" in type_name for item in typed_list ]
        records = read_all_p_r_records(deposit_contracts, pre_deposit_contracts)
        write_report(items, records, OUTPUT, pre_items)
    if PAYMENT_NOTE:
        items = read_by_excel(FOLDER)
        write_payment_note(items, OUTPUT)
    if DEPOSIT_AND_AP_DETAIL:
        items = read_by_excel_by_class(FOLDER)
        write_deposit_and_ap_detail(items, OUTPUT)
    if OCEAN_FREIGHT_PAYMENT_SUMMARY:
        items = read_ocean_items(OCEAN_FREIGHT_PAYMENT_FOLDER)
        write_ocean(items, OUTPUT)


# read_file_xlsx(TESTPATH, TESTSHEET)
# play()
play_without_try()
input("按任意键退出。。。")
