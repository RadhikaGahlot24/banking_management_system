import os
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

FILENAME = "Bank_Account_Management.xlsx"

# -------------------- WORKBOOK SETUP --------------------
def setup_workbook():
    if os.path.exists(FILENAME):
        wb = load_workbook(FILENAME)
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Customers"
        ws.append(["CUSTOMER_ID", "CUSTOMER_NAME", "PHONE", "EMAIL", "CITY", "DATE_CREATED"])

        ws = wb.create_sheet("Accounts")
        ws.append(["ACCOUNT_NO", "CUSTOMER_ID", "ACCOUNT_TYPE", "OPENING_DATE",
                   "OPENING_BALANCE", "CURRENT_BALANCE", "STATUS"])

        ws = wb.create_sheet("Transactions")
        ws.append(["TRANSACTION_ID", "DATE_TIME", "ACCOUNT_NO", "TRANSACTION_TYPE",
                   "AMOUNT", "BALANCE_AFTER", "DESCRIPTION", "RELATED_ACCOUNT"])

        ws = wb.create_sheet("ID_INFO")
        ws.append(["CUSTOMER_ID", "ACCOUNT_NO", "TRANSACTION_ID"])
        ws.append([1000, 1000000001, 5000])

        wb.save(FILENAME)

    # Ensure required sheets/headers exist when workbook was created separately.
    required = {
        "Customers": ["CUSTOMER_ID", "CUSTOMER_NAME", "PHONE", "EMAIL", "CITY", "DATE_CREATED"],
        "Accounts": ["ACCOUNT_NO", "CUSTOMER_ID", "ACCOUNT_TYPE", "OPENING_DATE",
                     "OPENING_BALANCE", "CURRENT_BALANCE", "STATUS"],
        "Transactions": ["TRANSACTION_ID", "DATE_TIME", "ACCOUNT_NO", "TRANSACTION_TYPE",
                         "AMOUNT", "BALANCE_AFTER", "DESCRIPTION", "RELATED_ACCOUNT"],
        "ID_INFO": ["CUSTOMER_ID", "ACCOUNT_NO", "TRANSACTION_ID"]
    }
    for sheet_name, headers in required.items():
        if sheet_name not in wb.sheetnames:
            ws = wb.create_sheet(sheet_name)
            ws.append(headers)
    info = wb["ID_INFO"]
    if info.max_row < 2:
        info.append([1000, 1000000001, 5000])
    wb.save(FILENAME)
    return wb


WB = setup_workbook()


def next_id(column):
    ws = WB["ID_INFO"]
    current = ws.cell(row=2, column=column).value
    current = int(current or 0) + 1
    ws.cell(row=2, column=column).value = current
    WB.save(FILENAME)
    return current


def find_account(account_no):
    ws = WB["Accounts"]
    for row in range(2, ws.max_row + 1):
        if str(ws.cell(row, 1).value) == str(account_no):
            return row
    return None


def find_customer(customer_id):
    ws = WB["Customers"]
    for row in range(2, ws.max_row + 1):
        if str(ws.cell(row, 1).value) == str(customer_id):
            return row
    return None


def account_is_active(account_no):
    row = find_account(account_no)
    if row is None:
        print("Account not found.")
        return None
    if WB["Accounts"].cell(row, 7).value != "ACTIVE":
        print("This account is not active.")
        return None
    return row


def record_transaction(account_no, transaction_type, amount, balance_after,
                       description="", related_account=""):
    transaction_id = next_id(3)
    WB["Transactions"].append([
        "TXN" + str(transaction_id),
        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        str(account_no),
        transaction_type,
        round(float(amount), 2),
        round(float(balance_after), 2),
        description,
        str(related_account) if related_account else ""
    ])
    WB.save(FILENAME)


def money(value):
    return f"Rs. {float(value):,.2f}"


# -------------------- CUSTOMER & ACCOUNT MODULES --------------------
def create_customer():
    print("\n--- CREATE CUSTOMER ---")
    name = input("Customer name: ").strip()
    phone = input("Phone number: ").strip()
    email = input("Email: ").strip()
    city = input("City: ").strip()

    if not name or not phone:
        print("Name and phone number are required.")
        return

    customer_id = next_id(1)
    WB["Customers"].append([
        "CUS" + str(customer_id), name, phone, email, city,
        datetime.now().strftime("%Y-%m-%d")
    ])
    WB.save(FILENAME)
    print("Customer created successfully. Customer ID:", "CUS" + str(customer_id))


def open_account():
    print("\n--- OPEN BANK ACCOUNT ---")
    customer_id = input("Enter Customer ID (e.g. CUS1001): ").strip().upper()
    if find_customer(customer_id) is None:
        print("Customer not found. Create the customer first.")
        return

    print("Account types: 1. Savings  2. Current")
    choice = input("Choose account type: ").strip()
    if choice == "1":
        account_type = "SAVINGS"
    elif choice == "2":
        account_type = "CURRENT"
    else:
        print("Invalid account type.")
        return

    try:
        opening_balance = float(input("Opening deposit (Rs.): "))
        if opening_balance < 0:
            print("Opening deposit cannot be negative.")
            return
    except ValueError:
        print("Please enter a valid amount.")
        return

    account_no = next_id(2)
    account_no = str(account_no)
    date_now = datetime.now().strftime("%Y-%m-%d")
    WB["Accounts"].append([
        account_no, customer_id, account_type, date_now,
        round(opening_balance, 2), round(opening_balance, 2), "ACTIVE"
    ])
    WB.save(FILENAME)

    if opening_balance > 0:
        record_transaction(account_no, "OPENING_DEPOSIT", opening_balance,
                           opening_balance, "Initial account deposit")
    print("Account opened successfully.")
    print("Account Number:", account_no)
    print("Current Balance:", money(opening_balance))


def show_customer_accounts():
    customer_id = input("Enter Customer ID: ").strip().upper()
    customer_row = find_customer(customer_id)
    if customer_row is None:
        print("Customer not found.")
        return
    c = WB["Customers"]
    print("\nCustomer:", c.cell(customer_row, 2).value)
    print("Customer ID:", customer_id)
    print("\nACCOUNT NO.       TYPE       BALANCE          STATUS")
    print("-" * 60)
    found = False
    for row in WB["Accounts"].iter_rows(min_row=2, values_only=True):
        if str(row[1]).upper() == customer_id:
            found = True
            print(f"{str(row[0]):<18}{str(row[2]):<11}{money(row[5]):<17}{row[6]}")
    if not found:
        print("No accounts found for this customer.")


# -------------------- TRANSACTION MODULES --------------------
def deposit():
    print("\n--- CASH DEPOSIT ---")
    account_no = input("Account number: ").strip()
    row = account_is_active(account_no)
    if row is None:
        return
    try:
        amount = float(input("Deposit amount (Rs.): "))
        if amount <= 0:
            print("Amount must be greater than zero.")
            return
    except ValueError:
        print("Please enter a valid amount.")
        return

    ws = WB["Accounts"]
    balance = float(ws.cell(row, 6).value or 0) + amount
    ws.cell(row, 6).value = round(balance, 2)
    WB.save(FILENAME)
    record_transaction(account_no, "DEPOSIT", amount, balance, "Cash deposit")
    print("Deposit successful. New balance:", money(balance))


def withdraw():
    print("\n--- CASH WITHDRAWAL ---")
    account_no = input("Account number: ").strip()
    row = account_is_active(account_no)
    if row is None:
        return
    try:
        amount = float(input("Withdrawal amount (Rs.): "))
        if amount <= 0:
            print("Amount must be greater than zero.")
            return
    except ValueError:
        print("Please enter a valid amount.")
        return

    ws = WB["Accounts"]
    balance = float(ws.cell(row, 6).value or 0)
    if amount > balance:
        print("Insufficient balance. Available balance:", money(balance))
        return

    balance -= amount
    ws.cell(row, 6).value = round(balance, 2)
    WB.save(FILENAME)
    record_transaction(account_no, "WITHDRAWAL", amount, balance, "Cash withdrawal")
    print("Withdrawal successful. Remaining balance:", money(balance))


def transfer():
    print("\n--- ACCOUNT TO ACCOUNT TRANSFER ---")
    source = input("From account number: ").strip()
    source_row = account_is_active(source)
    if source_row is None:
        return
    destination = input("To account number: ").strip()
    destination_row = account_is_active(destination)
    if destination_row is None:
        return
    if source == destination:
        print("Source and destination accounts must be different.")
        return

    try:
        amount = float(input("Transfer amount (Rs.): "))
        if amount <= 0:
            print("Amount must be greater than zero.")
            return
    except ValueError:
        print("Please enter a valid amount.")
        return

    accounts = WB["Accounts"]
    source_balance = float(accounts.cell(source_row, 6).value or 0)
    destination_balance = float(accounts.cell(destination_row, 6).value or 0)
    if amount > source_balance:
        print("Insufficient balance.")
        return

    source_balance -= amount
    destination_balance += amount
    accounts.cell(source_row, 6).value = round(source_balance, 2)
    accounts.cell(destination_row, 6).value = round(destination_balance, 2)
    WB.save(FILENAME)

    record_transaction(source, "TRANSFER_OUT", amount, source_balance,
                       "Transfer to another account", destination)
    record_transaction(destination, "TRANSFER_IN", amount, destination_balance,
                       "Transfer received from another account", source)
    print("Transfer completed successfully.")
    print("Source balance:", money(source_balance))
    print("Destination balance:", money(destination_balance))


def balance_inquiry():
    print("\n--- BALANCE INQUIRY ---")
    account_no = input("Account number: ").strip()
    row = find_account(account_no)
    if row is None:
        print("Account not found.")
        return
    accounts = WB["Accounts"]
    customer_id = accounts.cell(row, 2).value
    customer_row = find_customer(customer_id)
    customer_name = WB["Customers"].cell(customer_row, 2).value if customer_row else "Unknown"
    print("Account Number :", account_no)
    print("Customer Name  :", customer_name)
    print("Account Type   :", accounts.cell(row, 3).value)
    print("Account Status :", accounts.cell(row, 7).value)
    print("Available Balance:", money(accounts.cell(row, 6).value or 0))


def mini_statement():
    print("\n--- ACCOUNT STATEMENT ---")
    account_no = input("Account number: ").strip()
    if find_account(account_no) is None:
        print("Account not found.")
        return

    print(f"\nTransactions for account {account_no}")
    print("-" * 100)
    print(f"{'TXN ID':<13}{'DATE/TIME':<21}{'TYPE':<19}{'AMOUNT':<16}{'BALANCE':<16}DESCRIPTION")
    print("-" * 100)
    found = False
    rows = list(WB["Transactions"].iter_rows(min_row=2, values_only=True))
    for item in rows:
        if str(item[2]) == account_no:
            found = True
            print(f"{str(item[0]):<13}{str(item[1]):<21}{str(item[3]):<19}"
                  f"{money(item[4]):<16}{money(item[5]):<16}{str(item[6] or '')}")
    if not found:
        print("No transactions found.")


# -------------------- ACCOUNT ADMINISTRATION --------------------
def close_account():
    print("\n--- CLOSE ACCOUNT ---")
    account_no = input("Account number: ").strip()
    row = account_is_active(account_no)
    if row is None:
        return
    accounts = WB["Accounts"]
    balance = float(accounts.cell(row, 6).value or 0)
    if balance != 0:
        print("Account cannot be closed while balance is non-zero.")
        print("Please withdraw or transfer the remaining balance first.")
        return
    confirm = input("Type YES to confirm account closure: ").strip().upper()
    if confirm == "YES":
        accounts.cell(row, 7).value = "CLOSED"
        WB.save(FILENAME)
        print("Account closed successfully.")
    else:
        print("Account closure cancelled.")


def list_all_accounts():
    print("\n--- ALL BANK ACCOUNTS ---")
    print(f"{'ACCOUNT NO.':<16}{'CUSTOMER ID':<15}{'TYPE':<12}{'BALANCE':<18}{'STATUS'}")
    print("-" * 75)
    for row in WB["Accounts"].iter_rows(min_row=2, values_only=True):
        print(f"{str(row[0]):<16}{str(row[1]):<15}{str(row[2]):<12}"
              f"{money(row[5]):<18}{row[6]}")


# -------------------- MAIN MENU --------------------
def main():
    while True:
        print("\n" + "=" * 48)
        print("       BANK ACCOUNT MANAGEMENT SYSTEM")
        print("=" * 48)
        print("1.  Create Customer")
        print("2.  Open Bank Account")
        print("3.  View Customer Accounts")
        print("4.  Deposit Money")
        print("5.  Withdraw Money")
        print("6.  Transfer Money")
        print("7.  Balance Inquiry")
        print("8.  Mini Statement / Transaction History")
        print("9.  Close Bank Account")
        print("10. Show All Accounts")
        print("0.  Exit")
        choice = input("\nEnter your choice: ").strip()

        if choice == "1":
            create_customer()
        elif choice == "2":
            open_account()
        elif choice == "3":
            show_customer_accounts()
        elif choice == "4":
            deposit()
        elif choice == "5":
            withdraw()
        elif choice == "6":
            transfer()
        elif choice == "7":
            balance_inquiry()
        elif choice == "8":
            mini_statement()
        elif choice == "9":
            close_account()
        elif choice == "10":
            list_all_accounts()
        elif choice == "0":
            WB.save(FILENAME)
            print("Thank you for using Bank Account Management System.")
            break
        else:
            print("Invalid choice. Please try again.")


if __name__ == "__main__":
    main()
