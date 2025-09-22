
from openpyxl import Workbook, load_workbook
from datetime import datetime

class Account:
    def __init__(self, account_number, account_holder, balance):
        self.account_number = account_number
        self.account_holder = account_holder
        self.balance = balance
        self.transactions = []

    def deposit(self, amount):
        self.balance += amount
        transaction = Transaction(
            f"T{len(self.transactions) + 1:03}",
            self.account_number,
            amount,
            "Deposit",
            datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        )
        self.transactions.append(transaction)
        return transaction

    def withdraw(self, amount):
        if amount > self.balance:
            return None  # Insufficient funds
        self.balance -= amount
        transaction = Transaction(
            f"T{len(self.transactions) + 1:03}",
            self.account_number,
            amount,
            "Withdrawal",
            datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        )
        self.transactions.append(transaction)
        return transaction

    def check_balance(self):
        return self.balance

    def view_transactions(self):
        return [t.to_dict() for t in self.transactions]
    
class Transaction:
    def __init__(self, transaction_id, account_number, amount, transaction_type, date):
        self.transaction_id = transaction_id
        self.account_number = account_number
        self.amount = amount
        self.transaction_type = transaction_type
        self.date = date

    def to_dict(self):
        return {
            "Transaction ID": self.transaction_id,
            "Account Number": self.account_number,
            "Amount": self.amount,
            "Type": self.transaction_type,
            "Date": self.date
        }    


class ATM:
    def __init__(self):
        self.accounts = []

    def load_data(self, accounts_file, transactions_file):
        try:
            wb_accounts = load_workbook(accounts_file)
            accounts_sheet = wb_accounts.active
            for row in accounts_sheet.iter_rows(min_row=2, values_only=True):
                account = Account(row[0], row[1], row[2])
                self.accounts.append(account)

            wb_transactions = load_workbook(transactions_file)
            transactions_sheet = wb_transactions.active
            for row in transactions_sheet.iter_rows(min_row=2, values_only=True):
                account = self.find_account(row[1])
                if account:
                    transaction = Transaction(row[0], row[1], row[2], row[3], row[4])
                    account.transactions.append(transaction)
        except FileNotFoundError:
            print("Excel files not found. Starting with an empty system.")

    def save_data(self, accounts_file, transactions_file):
        wb_accounts = Workbook()
        accounts_sheet = wb_accounts.active
        accounts_sheet.append(["Account Number", "Account Holder", "Balance"])
        for account in self.accounts:
            accounts_sheet.append([account.account_number, account.account_holder, account.balance])
        wb_accounts.save(accounts_file)

        wb_transactions = Workbook()
        transactions_sheet = wb_transactions.active
        transactions_sheet.append(["Transaction ID", "Account Number", "Amount", "Type", "Date"])
        for account in self.accounts:
            for transaction in account.transactions:
                transactions_sheet.append(list(transaction.to_dict().values()))
        wb_transactions.save(transactions_file)

    def find_account(self, account_number):
        for account in self.accounts:
            if account.account_number == account_number:
                return account
        return None

    def menu(self):
        print("Welcome to the ATM System!")
        account_number = input("Enter your account number: ")
        account = self.find_account(account_number)
        if not account:
            print("Account not found!")
            return

        print(f"Login successful! Welcome, {account.account_holder}.")
        while True:
            print("\n1. Check Balance")
            print("2. Withdraw Money")
            print("3. Deposit Money")
            print("4. View Transaction History")
            print("5. Exit")
            choice = input("Choose an option: ")

            if choice == "1":
                print(f"Current Balance: ${account.check_balance():.2f}")
            elif choice == "2":
                amount = float(input("Enter amount to withdraw: "))
                transaction = account.withdraw(amount)
                if transaction:
                    print(f"Withdrawal successful! New balance: ${account.check_balance():.2f}")
                else:
                    print("Insufficient funds!")
            elif choice == "3":
                amount = float(input("Enter amount to deposit: "))
                transaction = account.deposit(amount)
                print(f"Deposit successful! New balance: ${account.check_balance():.2f}")
            elif choice == "4":
                print("Transaction History:")
                for t in account.view_transactions():
                    print(t)
            elif choice == "5":
                print("Exiting... Goodbye!")
                break
            else:
                print("Invalid option. Try again.")

    def populate_default_data(self):
        # Create example accounts
        account1 = Account("123456", "John Doe", 1000.00)
        account2 = Account("654321", "Jane Smith", 2000.00)
        account3 = Account("234568", "sami", 3000.00)
        account4 = Account("102040", "Jaden Smith", 5000.00)
        account5 = Account("203040", "Will Smith", 10000.00)

        # Add accounts to the system
        self.accounts.append(account1)
        self.accounts.append(account2)
        self.accounts.append(account3)
        self.accounts.append(account4)
        self.accounts.append(account5)

        # Perform some sample transactions
        account1.deposit(500)
        account1.withdraw(200)
        account2.deposit(1000)
        account2.withdraw(500)
        account3.deposit(1000)
        account3.withdraw(500)
        account4.deposit(1000)
        account4.withdraw(500)
        account5.deposit(1000)
        account5.withdraw(500)

        # Save the data to Excel
        self.save_data('accounts.xlsx', 'transactions.xlsx')
        print("Default data populated successfully!")

if __name__ == "__main__":
    atm = ATM()
    atm.populate_default_data()  # Populates and saves initial data
    atm.load_data('accounts.xlsx', 'transactions.xlsx')
    atm.menu()
    atm.save_data('accounts.xlsx', 'transactions.xlsx')
