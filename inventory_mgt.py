
import openpyxl as op
import os
import msvcrt as mv

FILENAME = "Inventory.xlsx"
WB_Main = None
LOW_STOCK_LIMIT = 10


# Create or load Excel Workbook
if os.path.exists(FILENAME):
    WB_Main = op.load_workbook(FILENAME)
else:
    wb = op.Workbook()

    ws2 = wb.create_sheet("RECORD_INFO")
    ws1 = wb.active
    ws1.title = "Inventory_info"

    ws2.append(["RECORD_NO"])

    heading = [
        "PRODUCT_ID", "PRODUCT_NAME", "CATEGORY", "BRAND",
        "PRICE", "SUPPLIER", "SUPPLIER_CONTACT", "QUANTITY"
    ]

    ws1.append(heading)
    wb.save(FILENAME)
    WB_Main = op.load_workbook(FILENAME)


# Generate Automatic Product ID
def autoID():

    ws2 = WB_Main['RECORD_INFO']

    if ws2.max_row == 1:
        last_id = 1000
    else:
        last_id = ws2.cell(
            row=ws2.max_row, column=1
        ).value

    new_id = last_id + 1
    return new_id


# Display Product Heading
def showHeading():

    h = [
        "PRODUCT_ID", "PRODUCT_NAME", "CATEGORY", "BRAND",
        "PRICE", "SUPPLIER", "SUPPLIER_CONTACT", "QUANTITY"
    ]

    print(
        f"{h[0]:<12}{h[1]:<20}{h[2]:<15}"
        f"{h[3]:<15}{h[4]:<12}{h[5]:<18}"
        f"{h[6]:<18}{h[7]:<10}"
    )

    print("-" * 120)


# Display One Product Record
def showRecord(row):

    print(
        f"{str(row[0]):<12}{str(row[1]):<20}"
        f"{str(row[2]):<15}{str(row[3]):<15}"
        f"{str(row[4]):<12}{str(row[5]):<18}"
        f"{str(row[6]):<18}{str(row[7]):<10}"
    )


# Low Stock Alert
def checkStock(quantity):

    if quantity < LOW_STOCK_LIMIT:
        print("\n*** LOW STOCK ALERT! ***")
        print("Product quantity is below 10.")
        print("Please restock this product.")


# Add Product Module
def addDetailModule():

    os.system("cls")

    print("Add Product Module..\n")
    print("Enter Product Details ---\n")

    data = []

    temp = autoID()
    id = "PROD" + str(temp)

    data.append(id)

    print(f"Product ID -- {id}")

    data.append(input("Enter Product Name -- "))
    data.append(input("Enter Product Category -- "))
    data.append(input("Enter Product Brand -- "))

    try:
        price = float(input("Enter Product Price -- "))
        if price < 0:
            print("Price cannot be negative.")
            return
    except ValueError:
        print("Invalid price.")
        return

    data.append(price)

    data.append(input("Enter Supplier Name -- "))
    data.append(input("Enter Supplier Contact -- "))

    try:
        quantity = int(input("Enter Product Quantity -- "))
        if quantity < 0:
            print("Quantity cannot be negative.")
            return
    except ValueError:
        print("Invalid quantity.")
        return

    data.append(quantity)

    ws1 = WB_Main['Inventory_info']
    ws1.append(data)

    ws2 = WB_Main['RECORD_INFO']
    ws2.append([temp])

    WB_Main.save(FILENAME)

    print("\nProduct successfully added!")

    checkStock(quantity)


# Show All Products Module
def showDetailModule():

    os.system("cls")

    print("Show Inventory Module..\n")

    ws1 = WB_Main['Inventory_info']

    showHeading()

    for row in ws1.iter_rows(min_row=2, values_only=True):

        showRecord(row)

        if row[7] < LOW_STOCK_LIMIT:
            print(" " * 10 + "*** LOW STOCK ***")

    if ws1.max_row == 1:
        print("No products available.")


# Search Product Module
def searchDetailModule():

    os.system("cls")

    print("Search Product Module..\n")

    temp = input("Enter Product ID to search -- ").upper()

    ws1 = WB_Main['Inventory_info']

    showHeading()

    for row in ws1.iter_rows(min_row=2, values_only=True):

        if row[0] == temp:

            showRecord(row)
            checkStock(row[7])
            break

    else:
        print("Product not found.")


# Modify Product Module
def modifyDetailModule():

    os.system("cls")

    print("Modify Product Module..\n")

    temp = input("Enter Product ID to modify -- ").upper()

    ws1 = WB_Main['Inventory_info']

    for row in range(2, ws1.max_row + 1):

        if ws1.cell(row, 1).value == temp:

            print("\nProduct Details:\n")

            showHeading()

            data = [
                ws1.cell(row, col).value
                for col in range(1, 9)
            ]

            showRecord(data)

            print(
                "\nWhat do you want to modify?\n"
                "1. Product Name\n"
                "2. Product Category\n"
                "3. Product Brand\n"
                "4. Product Price\n"
                "5. Supplier Name\n"
                "6. Supplier Contact\n"
                "7. Product Quantity\n"
                "8. All Records\n"
            )

            c = mv.getch().decode().lower()

            if c in ['1', '2', '3', '5', '6']:

                col = int(c) + 1

                if c == '1':
                    value = input("Enter Product Name -- ")
                elif c == '2':
                    value = input("Enter Product Category -- ")
                elif c == '3':
                    value = input("Enter Product Brand -- ")
                elif c == '5':
                    value = input("Enter Supplier Name -- ")
                else:
                    value = input("Enter Supplier Contact -- ")

                ws1.cell(row, col).value = value

            elif c == '4':

                try:
                    value = float(input("Enter Product Price -- "))
                    if value < 0:
                        print("Price cannot be negative.")
                        return
                    ws1.cell(row, 5).value = value
                except ValueError:
                    print("Invalid price.")
                    return

            elif c == '7':

                try:
                    value = int(input("Enter Product Quantity -- "))
                    if value < 0:
                        print("Quantity cannot be negative.")
                        return
                    ws1.cell(row, 8).value = value
                except ValueError:
                    print("Invalid quantity.")
                    return

            elif c == '8':

                ws1.cell(row, 2).value = input("Enter Product Name -- ")
                ws1.cell(row, 3).value = input("Enter Product Category -- ")
                ws1.cell(row, 4).value = input("Enter Product Brand -- ")

                try:
                    price = float(input("Enter Product Price -- "))
                    quantity = int(input("Enter Product Quantity -- "))

                    if price < 0 or quantity < 0:
                        print("Price and quantity cannot be negative.")
                        return

                except ValueError:
                    print("Invalid price or quantity.")
                    return

                ws1.cell(row, 5).value = price
                ws1.cell(row, 6).value = input("Enter Supplier Name -- ")
                ws1.cell(row, 7).value = input("Enter Supplier Contact -- ")
                ws1.cell(row, 8).value = quantity

            else:
                print("Invalid choice.")
                return

            WB_Main.save(FILENAME)

            print("\nProduct successfully modified!")

            updated_data = [
                ws1.cell(row, col).value
                for col in range(1, 9)
            ]

            print("\nUpdated Product Details:\n")
            showHeading()
            showRecord(updated_data)

            checkStock(ws1.cell(row, 8).value)

            break

    else:
        print("Product not found.")


# Delete Product Module
def deleteRecordModule():

    os.system("cls")

    print("Delete Product Module..\n")

    temp = input("Enter Product ID to delete -- ").upper()

    ws1 = WB_Main['Inventory_info']

    for row in range(2, ws1.max_row + 1):

        if ws1.cell(row, 1).value == temp:

            data = [
                ws1.cell(row, col).value
                for col in range(1, 9)
            ]

            showHeading()
            showRecord(data)

            print("\nYou want to delete this product?")
            print("Press 1 to delete, else any key.")

            c = mv.getch().decode().lower()

            if c == '1':

                ws1.delete_rows(row)

                WB_Main.save(FILENAME)

                print("\nProduct successfully deleted.")

            else:
                print("\nDeletion cancelled.")

            break

    else:
        print("Product not found.")


# Update Stock Module (NEW FEATURE)
def updateStockModule():

    os.system("cls")

    print("Update Stock Module..\n")

    temp = input("Enter Product ID -- ").upper()

    ws1 = WB_Main['Inventory_info']

    for row in range(2, ws1.max_row + 1):

        if ws1.cell(row, 1).value == temp:

            product_name = ws1.cell(row, 2).value
            quantity = ws1.cell(row, 8).value

            print(f"\nProduct Name -- {product_name}")
            print(f"Available Stock -- {quantity}")

            print(
                "\n1. Add Stock"
                "\n2. Remove Stock"
            )

            c = mv.getch().decode().lower()

            if c == '1':

                try:
                    amount = int(input("\nEnter quantity to add -- "))

                    if amount <= 0:
                        print("Enter a positive quantity.")
                        return

                    ws1.cell(row, 8).value = quantity + amount

                except ValueError:
                    print("Invalid quantity.")
                    return

            elif c == '2':

                try:
                    amount = int(input("\nEnter quantity to remove -- "))

                    if amount <= 0:
                        print("Enter a positive quantity.")
                        return

                    if amount > quantity:
                        print("Insufficient stock available.")
                        return

                    ws1.cell(row, 8).value = quantity - amount

                except ValueError:
                    print("Invalid quantity.")
                    return

            else:
                print("Invalid choice.")
                return

            WB_Main.save(FILENAME)

            print("\nStock successfully updated!")
            print("Updated Quantity --", ws1.cell(row, 8).value)

            checkStock(ws1.cell(row, 8).value)

            break

    else:
        print("Product not found.")


# Main Menu Module
def MainModule():

    while True:

        os.system("cls")

        print("====================================")
        print("      INVENTORY MANAGEMENT SYSTEM")
        print("====================================")

        print("\n1. Add Product")
        print("2. Show Products")
        print("3. Search Product")
        print("4. Modify Product")
        print("5. Delete Product")
        print("6. Update Stock")
        print("7. Exit")

        print("\nChoose any of them.. ")

        c = mv.getch().decode().lower()

        if c == '1':
            addDetailModule()

        elif c == '2':
            showDetailModule()

        elif c == '3':
            searchDetailModule()

        elif c == '4':
            modifyDetailModule()

        elif c == '5':
            deleteRecordModule()

        elif c == '6':
            updateStockModule()

        elif c == '7':
            print("\nThank you for using Inventory Management System!")
            break

        else:
            print("\nInvalid choice.")

        print("\nPress 1 to continue, else any key to exit...")
        c = mv.getch().decode().lower()

        if c != '1':
            print("\nThank you!")
            break


MainModule()
