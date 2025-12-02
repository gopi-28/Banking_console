import random
import openpyxl
import os
from datetime import datetime

# -------------------------------
# STEP 1: Initialize storage
# -------------------------------

bank_accounts = {}
file_name = "bank_data.xlsx"

# -------------------------------
# Helper function to safely save workbook
# -------------------------------
def safe_save():
    try:
        workbook.save(file_name)
    except PermissionError:
        print("Error: Cannot save Excel file. Make sure it is not open in another program.")
    except Exception as e:
        print(f"Unexpected error while saving file: {e}")

# Load Excel if exists, else create a new one
if os.path.exists(file_name):
    workbook = openpyxl.load_workbook(file_name)
    if "Accounts" not in workbook.sheetnames:
        accounts_sheet = workbook.create_sheet("Accounts")
        accounts_sheet.append(["Account No", "Name", "Address", "Phone", "PIN", "Balance"])
    else:
        accounts_sheet = workbook["Accounts"]

    if "Transactions" not in workbook.sheetnames:
        sheet = workbook.create_sheet("Transactions")
        sheet.append(["Date & Time", "Account No", "Transaction Type", "Amount", "Balance"])
    else:
        sheet = workbook["Transactions"]

else:
    workbook = openpyxl.Workbook()
    accounts_sheet = workbook.active
    accounts_sheet.title = "Accounts"
    accounts_sheet.append(["Account No", "Name", "Address", "Phone", "PIN", "Balance"])
    sheet = workbook.create_sheet("Transactions")
    sheet.append(["Date & Time", "Account No", "Transaction Type", "Amount", "Balance"])
    safe_save()

# Load accounts into dictionary
for row in accounts_sheet.iter_rows(min_row=2, values_only=True):
    acc_no, name, address, phone, pin, balance = row
    bank_accounts[acc_no] = {
        "name": name,
        "address": address,
        "phone": phone,
        "pin": str(pin),
        "balance": float(balance),
        "transactions": []
    }

# -------------------------------
# STEP 2: Helper Functions
# -------------------------------

def save_transaction(acc_no, trans_type, amount, balance):
    time_now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    sheet.append([time_now, acc_no, trans_type, amount, balance])
    safe_save()

def save_account_to_excel(acc_no, account):
    accounts_sheet.append([acc_no, account["name"], account["address"],
                           account["phone"], account["pin"], account["balance"]])
    safe_save()

def update_balance_in_excel(acc_no, new_balance):
    for row in accounts_sheet.iter_rows(min_row=2):
        if row[0].value == acc_no:
            row[5].value = new_balance
            break
    safe_save()

def generate_acc_no():
    return "ACC" + str(random.randint(10**10, (10**11)-1))

def generate_otp():
    return random.randint(1000, 9999)

# -------------------------------
# STEP 3: Core Banking Features
# -------------------------------

def create_account():
    print("\n--- Create New Account ---")
    name = input("Enter Name: ")
    address = input("Enter Address: ")
    phone = input("Enter Phone Number: ")
    pin = input("Set a 4-digit PIN: ")
    balance = float(input("Enter Initial Deposit (min 1000): "))

    if balance < 1000:
        print(" Minimum deposit should be 1000. Account not created!")
        return

    acc_no = generate_acc_no()
    bank_accounts[acc_no] = {
        "name": name,
        "address": address,
        "phone": phone,
        "pin": pin,
        "balance": balance,
        "transactions": []
    }

    save_account_to_excel(acc_no, bank_accounts[acc_no])
    save_transaction(acc_no, "Initial Deposit", balance, balance)
    print(f"\n Account created successfully! Your Account Number is {acc_no}")

def deposit():
    acc_no = input("Enter Account Number: ")
    if acc_no in bank_accounts:
        pin = input("Enter PIN: ")
        if pin == bank_accounts[acc_no]["pin"]:
            amount = float(input("Enter Amount to Deposit: "))
            bank_accounts[acc_no]["balance"] += amount
            update_balance_in_excel(acc_no, bank_accounts[acc_no]["balance"])
            save_transaction(acc_no, "Deposit", amount, bank_accounts[acc_no]["balance"])
            print(" Deposit successful! Current Balance:", bank_accounts[acc_no]["balance"])
        else:
            print(" Wrong PIN!")
    else:
        print(" Account not found!")

def withdraw():
    acc_no = input("Enter Account Number: ")
    if acc_no in bank_accounts:
        pin = input("Enter PIN: ")
        if pin == bank_accounts[acc_no]["pin"]:
            amount = float(input("Enter Amount to Withdraw: "))
            if amount <= bank_accounts[acc_no]["balance"]:
                bank_accounts[acc_no]["balance"] -= amount
                update_balance_in_excel(acc_no, bank_accounts[acc_no]["balance"])
                save_transaction(acc_no, "Withdraw", amount, bank_accounts[acc_no]["balance"])
                print(" Withdrawal successful! Current Balance:", bank_accounts[acc_no]["balance"])
            else:
                print(" Insufficient balance!")
        else:
            print(" Wrong PIN!")
    else:
        print(" Account not found!")

def transfer():
    from_acc = input("Enter Your Account Number: ")
    to_acc = input("Enter Receiver Account Number: ")
    if from_acc in bank_accounts and to_acc in bank_accounts:
        pin = input("Enter Your PIN: ")
        if pin == bank_accounts[from_acc]["pin"]:
            amount = float(input("Enter Amount to Transfer: "))
            if amount <= bank_accounts[from_acc]["balance"]:
                bank_accounts[from_acc]["balance"] -= amount
                bank_accounts[to_acc]["balance"] += amount

                update_balance_in_excel(from_acc, bank_accounts[from_acc]["balance"])
                update_balance_in_excel(to_acc, bank_accounts[to_acc]["balance"])

                save_transaction(from_acc, f"Transfer to {to_acc}", amount, bank_accounts[from_acc]["balance"])
                save_transaction(to_acc, f"Transfer from {from_acc}", amount, bank_accounts[to_acc]["balance"])

                print(" Transfer successful!")
            else:
                print(" Insufficient balance!")
        else:
            print(" Wrong PIN!")
    else:
        print(" Account not found!")

def check_balance():
    acc_no = input("Enter Account Number: ")
    if acc_no in bank_accounts:
        pin = input("Enter PIN: ")
        if pin == bank_accounts[acc_no]["pin"]:
            print(" Current Balance:", bank_accounts[acc_no]["balance"])
        else:
            print(" Wrong PIN!")
    else:
        print(" Account not found!")

def forgot_pin():
    print("\n--- Forgot PIN ---")
    acc_no = input("Enter your Account Number: ")
    phone = input("Enter your Registered Phone Number: ")

    if acc_no in bank_accounts and bank_accounts[acc_no]["phone"] == phone:
        otp = generate_otp()
        print(f" Your OTP is: {otp}")  # In practice, this would be sent via SMS

        entered_otp = int(input("Enter the OTP: "))
        if entered_otp == otp:
            new_pin = input("Enter your new 4-digit PIN: ")
            bank_accounts[acc_no]["pin"] = new_pin
            for row in accounts_sheet.iter_rows(min_row=2):
                if row[0].value == acc_no:
                    row[4].value = new_pin
                    break
            safe_save()
            print(" PIN reset successful!")
        else:
            print(" Incorrect OTP. PIN reset failed.")
    else:
        print(" Account not found or phone mismatch!")

# -------------------------------
# STEP 4: Main Menu Loop
# -------------------------------

while True:
    print("\n--- Banking System ---")
    print("1. Create Account")
    print("2. Deposit")
    print("3. Withdraw")
    print("4. Transfer")
    print("5. Balance Enquiry")
    print("6. Forgot PIN")
    print("7. Exit")

    choice = input("Enter choice: ")

    if choice == '1':
        create_account()
    elif choice == '2':
        deposit()
    elif choice == '3':
        withdraw()
    elif choice == '4':
        transfer()
    elif choice == '5':
        check_balance()
    elif choice == '6':
        forgot_pin()
    elif choice == '7':
        print(" Thank you for using our banking system!")
        break
    else:
        print(" Invalid choice! Try again.")
