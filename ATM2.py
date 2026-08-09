import os
from datetime import datetime
import pandas as pd

# ============================================================
# ATM  EXCEL 
# ============================================================

CUSTOMERS_FILE = r"D:\ATM\Customers.xlsx"
TRANSACTIONS_FILE = r"D:\ATM\Transactions.xlsx"


# ------------------------------------------------------------
# READ CUSTOMERS
# ------------------------------------------------------------
def read_customers():
    try:
        return pd.read_excel(CUSTOMERS_FILE)
    except FileNotFoundError:
        print("Customers.xlsx file not found!")
        print("Please create it inside D:\\ATM")
        return None


# ------------------------------------------------------------
# SAVE CUSTOMERS
# ------------------------------------------------------------
def save_customers(df):
    df.to_excel(CUSTOMERS_FILE, index=False)


# ------------------------------------------------------------
# READ TRANSACTIONS
# ------------------------------------------------------------
def read_transactions():
    try:
        return pd.read_excel(TRANSACTIONS_FILE)
    except FileNotFoundError:
        print("Transactions.xlsx file not found!")
        print("Please create it inside D:\\ATM")
        return None


# ------------------------------------------------------------
# SAVE TRANSACTIONS
# ------------------------------------------------------------
def save_transactions(df):
    df.to_excel(TRANSACTIONS_FILE, index=False)


# ------------------------------------------------------------
# GENERATE ACCOUNT NUMBER
# ------------------------------------------------------------
def generate_account_number(customers):
    if customers.empty or "Account_No" not in customers.columns:
        return "1001"

    try:
        last_acc = customers["Account_No"].astype(int).max()
        return str(last_acc + 1)
    except (ValueError, KeyError):
        return str(1000 + len(customers) + 1)


# ------------------------------------------------------------
# GENERATE TRANSACTION ID
# ------------------------------------------------------------
def generate_transaction_id(df):
    if df.empty:
        return "TXN001"

    number = len(df) + 1
    return f"TXN{number:03d}"


# ------------------------------------------------------------
# ADD TRANSACTION
# ------------------------------------------------------------
def add_transaction(account_no, transaction_type, amount, balance):

    transactions = read_transactions()

    if transactions is None:
        return

    transaction_id = generate_transaction_id(transactions)

    now = datetime.now()

    new_transaction = {
        "Transaction_ID": transaction_id,
        "Account_No": account_no,
        "Date": now.strftime("%Y-%m-%d"),
        "Time": now.strftime("%H:%M:%S"),
        "Transaction_Type": transaction_type,
        "Amount": amount,
        "Balance_After": balance,
    }

    transactions.loc[len(transactions)] = new_transaction

    save_transactions(transactions)


# ------------------------------------------------------------
# CREATE NEW ACCOUNT (NEW FUNCTION)
# ------------------------------------------------------------
def create_account():

    customers = read_customers()

    if customers is None:
        return

    print("\n==============================")
    print("      CREATE NEW ACCOUNT")
    print("==============================")

    name = input("Enter Full Name: ").strip()
    phone = input("Enter Phone Number: ").strip()
    address = input("Enter Address: ").strip()

    # PIN input validation
    while True:
        pin = input("Set 4-Digit PIN: ").strip()
        if len(pin) == 4 and pin.isdigit():
            break
        print("Invalid PIN! Must be exactly 4 digits.")

    # Initial deposit validation
    while True:
        try:
            initial_deposit = float(
                input("Enter Initial Deposit Amount: ₹")
            )
            if initial_deposit > 0:
                break
            print("Amount must be greater than zero.")
        except ValueError:
            print("Please enter a valid numeric amount.")

    account_no = generate_account_number(customers)

    new_customer = {
        "Account_No": account_no,
        "Customer_Name": name,
        "Phone_Number": phone,
        "Address": address,
        "PIN": pin,
        "Balance": initial_deposit,
    }

    customers.loc[len(customers)] = new_customer
    save_customers(customers)

    # Record the initial deposit transaction in Transactions.xlsx
    add_transaction(
        account_no, "Initial Deposit", initial_deposit, initial_deposit
    )

    print("\n==============================================")
    print("      ACCOUNT CREATED SUCCESSFULLY!")
    print("==============================================")
    print(f"Account Holder : {name}")
    print(f"Account Number : {account_no}")
    print(f"Opening Balance: ₹{initial_deposit:,.2f}")
    print("==============================================\n")


# ------------------------------------------------------------
# FIND CUSTOMER
# ------------------------------------------------------------
def find_customer(customers, account_no):

    result = customers[customers["Account_No"].astype(str) == str(account_no)]

    if result.empty:
        return None

    return result.index[0]


# ------------------------------------------------------------
# LOGIN
# ------------------------------------------------------------
def login():

    customers = read_customers()

    if customers is None:
        return None, None

    print("\n==============================")
    print("        ATM LOGIN")
    print("==============================")

    account_no = input("Enter Account Number: ").strip()
    pin = input("Enter PIN: ").strip()

    index = find_customer(customers, account_no)

    if index is None:
        print("\nInvalid Account Number!")
        return None, None

    stored_pin = str(customers.loc[index, "PIN"]).strip()

    if stored_pin != pin:
        print("\nInvalid PIN!")
        return None, None

    print("\nLogin Successful!")
    print("Welcome,", customers.loc[index, "Customer_Name"])

    return customers, index


# ------------------------------------------------------------
# CHECK BALANCE
# ------------------------------------------------------------
def check_balance(customers, index):

    balance = float(customers.loc[index, "Balance"])

    print("\n------------------------------")
    print("        BALANCE")
    print("------------------------------")
    print(f"Available Balance: ₹{balance:,.2f}")
    print("------------------------------")


# ------------------------------------------------------------
# DEPOSIT
# ------------------------------------------------------------
def deposit(customers, index):

    try:
        amount = float(input("Enter Deposit Amount: ₹"))

        if amount <= 0:
            print("Amount must be greater than zero.")
            return

        old_balance = float(customers.loc[index, "Balance"])
        new_balance = old_balance + amount

        customers.loc[index, "Balance"] = new_balance

        save_customers(customers)

        account_no = customers.loc[index, "Account_No"]

        add_transaction(account_no, "Deposit", amount, new_balance)

        print("\nDeposit Successful!")
        print(f"Deposited Amount: ₹{amount:,.2f}")
        print(f"New Balance: ₹{new_balance:,.2f}")

    except ValueError:
        print("Please enter a valid amount.")


# ------------------------------------------------------------
# WITHDRAW
# ------------------------------------------------------------
def withdraw(customers, index):

    try:
        amount = float(input("Enter Withdrawal Amount: ₹"))

        if amount <= 0:
            print("Amount must be greater than zero.")
            return

        old_balance = float(customers.loc[index, "Balance"])

        if amount > old_balance:
            print("\nInsufficient Balance!")
            print(f"Available Balance: ₹{old_balance:,.2f}")
            return

        new_balance = old_balance - amount

        customers.loc[index, "Balance"] = new_balance

        save_customers(customers)

        account_no = customers.loc[index, "Account_No"]

        add_transaction(account_no, "Withdrawal", amount, new_balance)

        print("\nWithdrawal Successful!")
        print(f"Withdrawn Amount: ₹{amount:,.2f}")
        print(f"Remaining Balance: ₹{new_balance:,.2f}")

    except ValueError:
        print("Please enter a valid amount.")


# ------------------------------------------------------------
# MINI STATEMENT
# ------------------------------------------------------------
def mini_statement(customers, index):

    account_no = customers.loc[index, "Account_No"]

    transactions = read_transactions()

    if transactions is None:
        return

    account_transactions = transactions[
        transactions["Account_No"].astype(str) == str(account_no)
    ]

    print("\n==============================================")
    print("              MINI STATEMENT")
    print("==============================================")

    if account_transactions.empty:
        print("No transactions found.")
        return

    print(
        f"{'ID':<10}"
        f"{'Date':<13}"
        f"{'Type':<15}"
        f"{'Amount':>12}"
        f"{'Balance':>15}"
    )

    print("-" * 65)

    for _, row in account_transactions.tail(10).iterrows():

        print(
            f"{str(row['Transaction_ID']):<10}"
            f"{str(row['Date']):<13}"
            f"{str(row['Transaction_Type']):<15}"
            f"₹{float(row['Amount']):>10,.2f}"
            f"₹{float(row['Balance_After']):>13,.2f}"
        )

    print("==============================================")


# ------------------------------------------------------------
# ATM MENU
# ------------------------------------------------------------
def atm_menu(customers, index):

    while True:

        print("\n")
        print("================================")
        print("          ATM MENU")
        print("================================")
        print("1. Check Balance")
        print("2. Deposit")
        print("3. Withdraw")
        print("4. Mini Statement")
        print("5. Logout")
        print("================================")

        choice = input("Enter your choice: ").strip()

        if choice == "1":

            check_balance(customers, index)

        elif choice == "2":

            deposit(customers, index)

        elif choice == "3":

            withdraw(customers, index)

        elif choice == "4":

            mini_statement(customers, index)

        elif choice == "5":

            print("\nThank you for using the ATM.")
            break

        else:

            print("\nInvalid choice. Please try again.")


# ------------------------------------------------------------
# MAIN PROGRAM (UPDATED FOR NEW ACCOUNT CHOICE)
# ------------------------------------------------------------
def main():

    print("\n")
    print("########################################")
    print("#                                      #")
    print("#          PYTHON ATM SYSTEM           #")
    print("#          EXCEL DATABASE              #")
    print("#                                      #")
    print("########################################")

    if not os.path.exists(CUSTOMERS_FILE):
        print("\nERROR: Customers.xlsx not found.")
        print("Create the file here:")
        print(CUSTOMERS_FILE)
        return

    if not os.path.exists(TRANSACTIONS_FILE):
        print("\nERROR: Transactions.xlsx not found.")
        print("Create the file here:")
        print(TRANSACTIONS_FILE)
        return

    while True:
        print("\n==============================")
        print("        MAIN SYSTEM MENU")
        print("==============================")
        print("1. Login to Existing Account")
        print("2. Create New Account")
        print("3. Exit System")
        print("==============================")

        main_choice = input("Select an option (1-3): ").strip()

        if main_choice == "1":
            customers, index = login()
            if customers is not None:
                atm_menu(customers, index)
        elif main_choice == "2":
            create_account()
        elif main_choice == "3":
            print("\nATM session closed.")
            break
        else:
            print("\nInvalid option. Please try again.")


# ------------------------------------------------------------
# START PROGRAM
# ------------------------------------------------------------
if __name__ == "__main__":
    main()
