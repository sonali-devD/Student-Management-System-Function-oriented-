import os
import openpyxl

EXCEL_FILE = "students.xlsx"


def initialize_excel():
    """Creates the Excel file with headers if it doesn't exist."""
    if not os.path.exists(EXCEL_FILE):
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = "Student Records"
        sheet.append(["Name", "Class", "Address", "Phone Number"])
        workbook.save(EXCEL_FILE)


def menu():
    print("\nStudent Management System - Function Oriented")
    print("Command Line Project")
    print("1. New Student")
    print("2. View Student")
    print("3. Delete Student")
    print("4. Delete All Records")
    print("5. Exit")


def new_std():
    username = input("Enter Username: ")
    std_class = input("Enter Your Class: ")
    address = input("Enter Your Address: ")
    contact_no = input("Enter Phone No: ")

    workbook = openpyxl.load_workbook(EXCEL_FILE)
    sheet = workbook.active

    sheet.append([username, std_class, address, contact_no])
    workbook.save(EXCEL_FILE)
    print("Your Record has Been Saved!")


def view_std():
    workbook = openpyxl.load_workbook(EXCEL_FILE)
    sheet = workbook.active

    print("\n--- Student Records ---")
    if sheet.max_row <= 1:
        print("No student records found in Excel.")
        return

    # Header with fixed column widths
    header = f"{'Name':<15} | {'Class':<10} | {'Address':<20} | {'Phone':<15}"
    print(header)
    print("-" * len(header))  # Separator line matching total width

    # Rows formatted with identical fixed widths
    for row in sheet.iter_rows(min_row=2, values_only=True):
        name = str(row[0]) if row[0] is not None else ""
        std_cls = str(row[1]) if row[1] is not None else ""
        addr = str(row[2]) if row[2] is not None else ""
        phone = str(row[3]) if row[3] is not None else ""

        print(f"{name:<15} | {std_cls:<10} | {addr:<20} | {phone:<15}")


def delete_std():
    target_name = input("Enter Student Name You Want to Delete: ")
    

    workbook = openpyxl.load_workbook(EXCEL_FILE)
    sheet = workbook.active

    found = False

    for row_idx in range(sheet.max_row, 1, -1):
        cell_value = sheet.cell(row=row_idx, column=1).value
        if cell_value and str(cell_value).strip().lower() == target_name:
            sheet.delete_rows(row_idx)
            found = True
            break

    if found:
        workbook.save(EXCEL_FILE)
        print(f"'{target_name}' Student Record Deleted Successfully from Excel!")
    else:
        print(f"No student record found with name '{target_name}'.")


def delete_all_std():
    confirm = input("Are you sure you want to delete ALL records? (y/n): ").strip().lower()
    if confirm != 'y':
        print("Deletion canceled.")
        return

    workbook = openpyxl.load_workbook(EXCEL_FILE)
    sheet = workbook.active

    if sheet.max_row <= 1:
        print("No records to delete.")
        return

    # Delete all rows from row 2 onwards
    sheet.delete_rows(2, amount=sheet.max_row - 1)
    workbook.save(EXCEL_FILE)
    print("All student records have been deleted successfully!")


def exit_std():
    print("Thank you!")


# Initialize Excel file on startup
initialize_excel()

while True:
    menu()

    try:
        ch = int(input("Enter your choice: "))
    except ValueError:
        print("Please enter a valid number.")
        continue

    if ch == 1:
        new_std()

    elif ch == 2:
        view_std()

    elif ch == 3:
        delete_std()

    elif ch == 4:
        delete_all_std()

    elif ch == 5:
        exit_std()
        break

    else:
        print("Enter valid choice")
