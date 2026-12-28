import openpyxl as op
import os
import msvcrt as mv
from datetime import datetime

FILENAME = "Restaurant_Bills.xlsx"
WB_Main = None

# Default menu items for quick billing (price in INR)
MENU_ITEMS = {
    "1": ("Paneer Butter Masala", 260.0),
    "2": ("Butter Naan", 45.0),
    "3": ("Veg Biryani", 220.0),
    "4": ("Dal Makhani", 210.0),
    "5": ("Cold Coffee", 110.0),
}

if os.path.exists(FILENAME):
    WB_Main = op.load_workbook(FILENAME)
else:
    wb = op.Workbook()
    ws2 = wb.create_sheet("RECORD_INFO")
    ws1 = wb.active
    ws1.title = "Bill_Info"
    ws2.append(["RECORD_NO"])
    heading = ["BN", "CUSTOMER_NAME", "TABLE_NO", "ITEMS", "TOTAL_AMT", "BILL_DATE"]
    ws1.append(heading)
    wb.save(FILENAME)
    WB_Main = op.load_workbook(FILENAME)


def autoID():
    ws2 = WB_Main["RECORD_INFO"]
    if ws2.max_row == 1:
        last_id = 1000
    else:
        last_id = ws2.cell(row=ws2.max_row, column=1).value
    new_id = int(last_id) + 1
    return new_id


def calculate_bill_from_menu():
    print("\nQuick Menu:")
    for key, (item_name, price) in MENU_ITEMS.items():
        print(f"  {key}. {item_name:<24} Rs.{price:.2f}")
    print("  0. Finish / Custom Entry")

    selected_items = []
    subtotal = 0.0

    while True:
        choice = input("Select menu item number (or 0 to finish): ").strip()
        if choice == "0":
            break
        elif choice in MENU_ITEMS:
            item_name, price = MENU_ITEMS[choice]
            try:
                qty = int(input(f"Enter quantity for {item_name}: ").strip())
                if qty <= 0:
                    print("Quantity must be greater than 0.")
                    continue
            except ValueError:
                print("Invalid quantity. Defaulting to 1.")
                qty = 1
            line_total = price * qty
            subtotal += line_total
            selected_items.append(f"{item_name} x{qty}")
            print(f"Added {item_name} x{qty} = Rs.{line_total:.2f}")
        else:
            print("Invalid option. Try again.")

    if not selected_items:
        custom_items = input("Enter items manually (e.g. Burger x2, Fries x1): ").strip()
        try:
            subtotal = float(input("Enter subtotal amount (Rs.): ").strip())
        except ValueError:
            subtotal = 0.0
        items_str = custom_items if custom_items else "General Order"
    else:
        items_str = ", ".join(selected_items)

    gst = round(subtotal * 0.05, 2)
    grand_total = round(subtotal + gst, 2)
    print(f"Subtotal: Rs.{subtotal:.2f} | GST (5%): Rs.{gst:.2f} | Total: Rs.{grand_total:.2f}")
    return items_str, grand_total


def addBillModule():
    os.system("cls")
    print("Add Bill Module.. ")
    print("Enter Restaurant Bill Details --- \n")
    data = []
    temp = bill_id_num = autoID()
    bill_no = "BILL" + str(bill_id_num)
    data.append(bill_no)
    print(f"Bill Number -- {bill_no}")
    customer_name = input("Enter Customer Name -- ").strip()
    table_no = input("Enter Table Number (e.g. T1 / Takeaway) -- ").strip().upper()
    items_str, total_amt = calculate_bill_from_menu()
    bill_date = datetime.now().strftime("%Y-%m-%d %H:%M")

    data.extend([customer_name, table_no, items_str, total_amt, bill_date])
    ws1 = WB_Main["Bill_Info"]
    ws1.append(data)
    ws2 = WB_Main["RECORD_INFO"]
    ws2.append([temp])
    print("\nBill successfully generated and saved!")
    WB_Main.save(FILENAME)


def showBillsModule():
    os.system("cls")
    print("Show Bills Module.. ")
    ws1 = WB_Main["Bill_Info"]
    h = ["BN", "CUSTOMER_NAME", "TABLE_NO", "ITEMS", "TOTAL_AMT", "BILL_DATE"]
    print(f"{h[0]:<12}{h[1]:<20}{h[2]:<12}{h[3]:<30}{h[4]:<12}{h[5]:<18}")
    print("-" * 104)
    grand_revenue = 0.0
    for row in ws1.iter_rows(min_row=2, values_only=True):
        if row and row[0] is not None:
            amt = float(row[4]) if row[4] is not None else 0.0
            grand_revenue += amt
            items_display = str(row[3])[:28]
            print(f"{str(row[0]):<12}{str(row[1]):<20}{str(row[2]):<12}{items_display:<30}{amt:<12.2f}{str(row[5]):<18}")
    print("-" * 104)
    print(f"Total Revenue Across All Bills: Rs.{grand_revenue:.2f}")


def searchBillModule():
    os.system("cls")
    print("Search Bill Module.. ")
    temp = input("Enter Bill Number to search (e.g. BILL1001) -- ").strip()
    ws1 = WB_Main["Bill_Info"]
    h = ["BN", "CUSTOMER_NAME", "TABLE_NO", "ITEMS", "TOTAL_AMT", "BILL_DATE"]
    print(f"{h[0]:<12}{h[1]:<20}{h[2]:<12}{h[3]:<30}{h[4]:<12}{h[5]:<18}")
    print("-" * 104)
    for row in ws1.iter_rows(min_row=2, values_only=True):
        if row and str(row[0]).upper() == temp.upper():
            amt = float(row[4]) if row[4] is not None else 0.0
            items_display = str(row[3])[:28]
            print(f"{str(row[0]):<12}{str(row[1]):<20}{str(row[2]):<12}{items_display:<30}{amt:<12.2f}{str(row[5]):<18}")
            break
    else:
        print("Bill record not found.")


def modifyBillModule():
    os.system("cls")
    print("Modify Bill Module.. ")
    temp = input("Enter Bill Number to modify (e.g. BILL1001) -- ").strip()
    ws1 = WB_Main["Bill_Info"]
    h = ["BN", "CUSTOMER_NAME", "TABLE_NO", "ITEMS", "TOTAL_AMT", "BILL_DATE"]
    print(f"{h[0]:<12}{h[1]:<20}{h[2]:<12}{h[3]:<30}{h[4]:<12}{h[5]:<18}")
    print("-" * 104)
    for row in range(2, ws1.max_row + 1):
        if str(ws1.cell(row, 1).value).upper() == temp.upper():
            amt = float(ws1.cell(row, 5).value or 0.0)
            items_display = str(ws1.cell(row, 4).value or "")[:28]
            print(f"{str(ws1.cell(row, 1).value):<12}{str(ws1.cell(row, 2).value):<20}{str(ws1.cell(row, 3).value):<12}{items_display:<30}{amt:<12.2f}{str(ws1.cell(row, 6).value):<18}")
            print("\nWhat do you want to modify.. \n1. Customer Name\n2. Table Number\n3. Items Ordered\n4. Total Amount\n5. All Bill Details")
            c = mv.getch().decode().lower()
            if c == "1":
                ws1.cell(row, 2).value = input("Enter Customer Name -- ").strip()
            elif c == "2":
                ws1.cell(row, 3).value = input("Enter Table Number -- ").strip().upper()
            elif c == "3":
                ws1.cell(row, 4).value = input("Enter Items Ordered -- ").strip()
            elif c == "4":
                try:
                    ws1.cell(row, 5).value = float(input("Enter Total Amount (Rs.) -- ").strip())
                except ValueError:
                    print("Invalid amount. Keeping existing value.")
            elif c == "5":
                ws1.cell(row, 2).value = input("Enter Customer Name -- ").strip()
                ws1.cell(row, 3).value = input("Enter Table Number -- ").strip().upper()
                ws1.cell(row, 4).value = input("Enter Items Ordered -- ").strip()
                try:
                    ws1.cell(row, 5).value = float(input("Enter Total Amount (Rs.) -- ").strip())
                except ValueError:
                    print("Invalid amount. Keeping existing value.")
                ws1.cell(row, 6).value = datetime.now().strftime("%Y-%m-%d %H:%M")
            WB_Main.save(FILENAME)
            print("\nBill successfully modified")
            updated_amt = float(ws1.cell(row, 5).value or 0.0)
            updated_items = str(ws1.cell(row, 4).value or "")[:28]
            print(f"\n{str(ws1.cell(row, 1).value):<12}{str(ws1.cell(row, 2).value):<20}{str(ws1.cell(row, 3).value):<12}{updated_items:<30}{updated_amt:<12.2f}{str(ws1.cell(row, 6).value):<18}")
            break
    else:
        print("Bill record not found.")


def deleteBillModule():
    os.system("cls")
    print("Delete Bill Module.. ")
    temp = input("Enter Bill Number to Delete (e.g. BILL1001) -- ").strip()
    ws1 = WB_Main["Bill_Info"]
    h = ["BN", "CUSTOMER_NAME", "TABLE_NO", "ITEMS", "TOTAL_AMT", "BILL_DATE"]
    print(f"{h[0]:<12}{h[1]:<20}{h[2]:<12}{h[3]:<30}{h[4]:<12}{h[5]:<18}")
    print("-" * 104)
    for row in range(2, ws1.max_row + 1):
        if str(ws1.cell(row, 1).value).upper() == temp.upper():
            amt = float(ws1.cell(row, 5).value or 0.0)
            items_display = str(ws1.cell(row, 4).value or "")[:28]
            print(f"{str(ws1.cell(row, 1).value):<12}{str(ws1.cell(row, 2).value):<20}{str(ws1.cell(row, 3).value):<12}{items_display:<30}{amt:<12.2f}{str(ws1.cell(row, 6).value):<18}")
            print("\nYou want to delete.. Press 1 else any key")
            c = mv.getch().decode().lower()
            if c == "1":
                ws1.delete_rows(row)
                WB_Main.save(FILENAME)
                print("\nBill successfully deleted")
                break
    else:
        print("Bill record not found.")


def MainModule():
    os.system("cls")
    print("----------Restaurant Billing System")
    print("1. Add Bill")
    print("2. Show Bills")
    print("3. Search Bill")
    print("4. Modify Bill")
    print("5. Delete Bill")
    print("Choose any of them.. ")
    c = mv.getch().decode().lower()
    if c == "1":
        addBillModule()
    elif c == "2":
        showBillsModule()
    elif c == "3":
        searchBillModule()
    elif c == "4":
        modifyBillModule()
    elif c == "5":
        deleteBillModule()
    print("\nDo you want to continue.. Press 1 else any key... ")
    c = mv.getch().decode().lower()
    if c == "1":
        MainModule()


MainModule()