
import os
from openpyxl import Workbook, load_workbook

FILE_NAME = "bank_data.xlsx"


def create_excel():
    if not os.path.exists(FILE_NAME):
        wb = Workbook()
        ws = wb.active
        ws.title = "Bank Accounts"

        ws.append([
            "Account Number",
            "Customer Name",
            "Contact Number",
            "Address",
            "Balance"
        ])

        wb.save(FILE_NAME)


def load_data():
    return load_workbook(FILE_NAME)



def generate_account_number():
    wb = load_data()
    ws = wb.active

    if ws.max_row == 1:
        return 1001

    account_numbers = [
        ws.cell(row=i, column=1).value
        for i in range(2, ws.max_row + 1)
    ]

    return max(account_numbers) + 1



def find_customer(contact):
    wb = load_data()
    ws = wb.active

    for row in range(2, ws.max_row + 1):
        if str(ws.cell(row, 3).value) == contact:
            return row

    return None



def create_account():
    print("\n----- CREATE ACCOUNT -----")

    name = input("Enter Customer Name: ").strip()

    if not name:
        print("Name cannot be empty!")
        return

    contact = input("Enter Contact Number: ").strip()

    if not contact.isdigit() or len(contact) != 10:
        print("Enter valid 10 digit contact number!")
        return

    if find_customer(contact):
        print("Contact Number Already Registered!")
        return

    address = input("Enter Address: ").strip()

    if not address:
        print("Address cannot be empty!")
        return

    try:
        balance = float(input("Enter Initial Balance: "))

        if balance < 0:
            print("Balance cannot be negative!")
            return

    except ValueError:
        print("Enter a valid amount!")
        return

    account_number = generate_account_number()

    wb = load_data()
    ws = wb.active

    ws.append([
        account_number,
        name,
        contact,
        address,
        balance
    ])

    wb.save(FILE_NAME)

    print("\nAccount Created Successfully!")
    print("Your Account Number:", account_number)



def deposit():
    print("\n----- DEPOSIT MONEY -----")

    contact = input("Enter Contact Number: ").strip()

    row = find_customer(contact)

    if row is None:
        print("Account Not Found!")
        return

    try:
        amount = float(input("Enter Deposit Amount: "))

        if amount <= 0:
            print("Enter Amount Greater Than Zero!")
            return

    except ValueError:
        print("Invalid Amount!")
        return

    wb = load_data()
    ws = wb.active

    balance = float(ws.cell(row, 5).value)
    balance += amount

    ws.cell(row, 5).value = balance

    wb.save(FILE_NAME)

    print("Deposit Successful!")
    print("Updated Balance:", balance)


def withdraw():
    print("\n----- WITHDRAW MONEY -----")

    contact = input("Enter Contact Number: ").strip()

    row = find_customer(contact)

    if row is None:
        print("Account Not Found!")
        return

    try:
        amount = float(input("Enter Withdrawal Amount: "))

        if amount <= 0:
            print("Enter Amount Greater Than Zero!")
            return

    except ValueError:
        print("Invalid Amount!")
        return

    wb = load_data()
    ws = wb.active

    balance = float(ws.cell(row, 5).value)

    if amount > balance:
        print("Insufficient Balance!")
        return

    balance -= amount

    ws.cell(row, 5).value = balance

    wb.save(FILE_NAME)

    print("Withdrawal Successful!")
    print("Remaining Balance:", balance)


def view_balance():
    print("\n----- VIEW ACCOUNT DETAILS -----")

    contact = input("Enter Contact Number: ").strip()

    row = find_customer(contact)

    if row is None:
        print("Account Not Found!")
        return

    wb = load_data()
    ws = wb.active

    print("\nAccount Details")
    print("--------------------------")
    print("Account Number:", ws.cell(row, 1).value)
    print("Customer Name:", ws.cell(row, 2).value)
    print("Contact Number:", ws.cell(row, 3).value)
    print("Address:", ws.cell(row, 4).value)
    print("Available Balance:", ws.cell(row, 5).value)
    print("--------------------------")



def main():
    create_excel()

    while True:
        print("\n================================")
        print("      BANK MANAGEMENT SYSTEM")
        print("================================")
        print("1. Create Account")
        print("2. Deposit Money")
        print("3. Withdraw Money")
        print("4. View Balance")
        print("5. Exit")
        print("================================")

        choice = input("Enter Your Choice (1-5): ")

        if choice == "1":
            create_account()

        elif choice == "2":
            deposit()

        elif choice == "3":
            withdraw()

        elif choice == "4":
            view_balance()

        elif choice == "5":
            print("\nThank You for Using Bank Management System!")
            print("Application Closed.")
            break

        else:
            print("Invalid Choice! Please Try Again.")



if __name__ == "__main__":
    main()
