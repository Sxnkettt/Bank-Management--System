"""
Bank Management System (BMS)
Technology: Python
Data storage: Excel (.xlsx)
Library: openpyxl

Install dependency:
    pip install openpyxl

Run:
    python bank_management_system.py
"""

from pathlib import Path
from openpyxl import Workbook, load_workbook

EXCEL_FILE = Path(__file__).parent / "bank_database.xlsx"
SHEET_NAME = "Accounts"
HEADERS = ["Account Number", "Customer Name", "Contact Number", "Address", "Balance"]


def initialize_database():
    """Create the Excel database if it does not already exist."""
    if not EXCEL_FILE.exists():
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = SHEET_NAME
        sheet.append(HEADERS)
        workbook.save(EXCEL_FILE)
        print(f"Created Excel database: {EXCEL_FILE}")


def load_database():
    """Open the Excel database and return its workbook and worksheet."""
    initialize_database()
    workbook = load_workbook(EXCEL_FILE)
    sheet = workbook[SHEET_NAME]
    return workbook, sheet


def find_account_by_contact(sheet, contact):
    """Return the worksheet row number for a contact, or None if not found."""
    for row_number in range(2, sheet.max_row + 1):
        saved_contact = str(sheet.cell(row=row_number, column=3).value or "").strip()
        if saved_contact == contact:
            return row_number
    return None


def get_positive_or_zero_amount(prompt):
    """Read a valid non-negative amount from the user."""
    while True:
        try:
            amount = float(input(prompt))
            if amount < 0:
                print("Amount cannot be negative. Please try again.")
            else:
                return round(amount, 2)
        except ValueError:
            print("Please enter a valid number.")


def create_account():
    """Collect customer details and save a new account in Excel."""
    print("\n--- Create Account ---")
    name = input("Enter customer name: ").strip()
    while not name:
        print("Customer name cannot be empty.")
        name = input("Enter customer name: ").strip()

    contact = input("Enter contact number: ").strip()
    while not contact.isdigit() or len(contact) < 7 or len(contact) > 15:
        print("Enter a valid contact number (7 to 15 digits).")
        contact = input("Enter contact number: ").strip()

    address = input("Enter address: ").strip()
    initial_balance = get_positive_or_zero_amount("Enter initial balance: ")

    workbook, sheet = load_database()

    if find_account_by_contact(sheet, contact) is not None:
        print("Error: This contact number is already registered.")
        workbook.close()
        return

    # Generate the next account number while preserving existing records.
    account_numbers = []
    for row_number in range(2, sheet.max_row + 1):
        value = sheet.cell(row=row_number, column=1).value
        if isinstance(value, int):
            account_numbers.append(value)

    account_number = max(account_numbers, default=1000) + 1

    sheet.append([account_number, name, contact, address, initial_balance])
    workbook.save(EXCEL_FILE)
    workbook.close()

    print("Account created successfully!")
    print(f"Your account number is: {account_number}")


def deposit():
    """Deposit money into an account identified by contact number."""
    print("\n--- Deposit ---")
    contact = input("Enter customer contact number: ").strip()

    workbook, sheet = load_database()
    row_number = find_account_by_contact(sheet, contact)

    if row_number is None:
        print("Error: Account not found.")
        workbook.close()
        return

    amount = get_positive_or_zero_amount("Enter deposit amount: ")
    if amount == 0:
        print("Deposit amount must be greater than zero.")
        workbook.close()
        return

    balance_cell = sheet.cell(row=row_number, column=5)
    balance_cell.value = round(float(balance_cell.value or 0) + amount, 2)

    workbook.save(EXCEL_FILE)
    new_balance = balance_cell.value
    workbook.close()

    print(f"Deposit successful. Available balance: {new_balance:.2f}")


def withdraw():
    """Withdraw money if the account has sufficient funds."""
    print("\n--- Withdraw ---")
    contact = input("Enter customer contact number: ").strip()

    workbook, sheet = load_database()
    row_number = find_account_by_contact(sheet, contact)

    if row_number is None:
        print("Error: Account not found.")
        workbook.close()
        return

    amount = get_positive_or_zero_amount("Enter withdrawal amount: ")
    if amount == 0:
        print("Withdrawal amount must be greater than zero.")
        workbook.close()
        return

    balance_cell = sheet.cell(row=row_number, column=5)
    current_balance = float(balance_cell.value or 0)

    if amount > current_balance:
        print("Error: Insufficient balance. Withdrawal cancelled.")
        workbook.close()
        return

    balance_cell.value = round(current_balance - amount, 2)
    workbook.save(EXCEL_FILE)
    new_balance = balance_cell.value
    workbook.close()

    print(f"Withdrawal successful. Available balance: {new_balance:.2f}")


def view_balance():
    """Display account information using the registered contact number."""
    print("\n--- View Balance ---")
    contact = input("Enter customer contact number: ").strip()

    workbook, sheet = load_database()
    row_number = find_account_by_contact(sheet, contact)

    if row_number is None:
        print("Error: Account not found.")
        workbook.close()
        return

    print("\nAccount Details")
    print("------------------------------")
    print(f"Account Number : {sheet.cell(row_number, 1).value}")
    print(f"Customer Name : {sheet.cell(row_number, 2).value}")
    print(f"Contact Number: {sheet.cell(row_number, 3).value}")
    print(f"Address       : {sheet.cell(row_number, 4).value}")
    print(f"Balance       : {float(sheet.cell(row_number, 5).value or 0):.2f}")
    print("------------------------------")

    workbook.close()


def main():
    """Display the menu repeatedly until the user chooses Exit."""
    initialize_database()

    while True:
        print("\n========== BANK MANAGEMENT SYSTEM ==========")
        print("1. Create Account")
        print("2. Deposit")
        print("3. Withdraw")
        print("4. View Balance")
        print("5. Exit")
        print("============================================")

        choice = input("Enter your choice (1-5): ").strip()

        if choice == "1":
            create_account()
        elif choice == "2":
            deposit()
        elif choice == "3":
            withdraw()
        elif choice == "4":
            view_balance()
        elif choice == "5":
            print("Thank you for using the Bank Management System!")
            break
        else:
            print("Invalid choice. Please select a number from 1 to 5.")


if __name__ == "__main__":
    main()
