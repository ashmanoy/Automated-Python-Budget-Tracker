import datetime
import openpyxl
import sys
import time
from openpyxl import load_workbook
from datetime import date, datetime

wb = load_workbook("BRAIN_B_SHEET.xlsx")  # Loads the workbook.
sheet = wb["Main"]  # Selects the Main worksheet.

user_choice = ""  # Stores the selected menu option.

today = date.today()

BOLD = "\033[1m"
RESET = "\033[0m"

def type_print(*values, delay=0.0020, sep=" ", end="\n"):
    output = sep.join(str(value) for value in values) + end
    for character in output:
        sys.stdout.write(character)
        sys.stdout.flush()
        time.sleep(delay)

def sum_column(column):
    return sum(
        sheet[f"{column}{row}"].value or 0
        for row in range(3, 1001)
    )

type_print("""
        +-------------------------------------------------+
        |  BBBB   RRRR    AAA   IIIII  N   N       BBBB   |
        |  B   B  R   R  A   A    I    NN  N       B   B  |
        |  BBBB   RRRR   AAAAA    I    N N N  ---  BBBB   |
        |  B   B  R  R   A   A    I    N  NN       B   B  |
        |  BBBB   R   R  A   A  IIIII  N   N       BBBB   |
        |                                                 |
        |              PERSONAL FINANCE TRACKER           |
        +-------------------------------------------------+
    """)

while user_choice != 6: #Continues loop until user has chosen 6 in the menu

    # Category functions to validate source, income, and expense entries

    #Other
    def other():
        source = ""  # Stores the source name.
        while source.strip() == "":
            source = input("\n\nSource >> ")  # Reads the source name.
            if source.strip() == "":
                print("Source cannot be blank. Please type something.")

        while True:
            transaction_choice = input(  # Stores the selected transaction option.
                f"\n\n\n\n\nCurrent Source: {source} \n\n1. Income\n2. Expense\n\n>>"
            ).strip()
            if transaction_choice in ("1", "2"):
                break
            print("Please type 1 for Income or 2 for Expense")

        if transaction_choice == "1":
            while True:
                try:
                    income = float(input("Income amount >> "))  # Stores income as a float.
                    break
                except ValueError:
                    print("Please input a valid number for income.")
            print(source, income)
            transaction_type = "income"  # Labels the transaction direction.
            transaction_amount = income  # Stores the selected amount.
        elif transaction_choice == "2":
            while True:
                try:
                    expense = float(input("Expense amount >> "))  # Stores expense as a float.
                    break
                except ValueError:
                    print("Please input a valid number for expense.")
            transaction_type = "expense"  # Labels the transaction direction.
            transaction_amount = expense  # Stores the selected amount.

        return {
            "source": source,
            "transaction_type": transaction_type,
            "amount": transaction_amount,
        }
        
    # Gas          
    def gas():
        source = ""  # Stores the source name.
        while source.strip() == "":
            source = input("\n\n\n\n\nSource >> ")  # Reads the source name.
            if source.strip() == "":
                print("Source cannot be blank. Please type something.")

        while True:
            transaction_choice = input(  # Stores the selected transaction option.
                f"\n\n\n\n\nCurrent Source: {source} \n\n1. Income\n2. Expense\n\n>>"
            ).strip()
            if transaction_choice in ("1", "2"):
                break
            print("Please type 1 for Income or 2 for Expense")

        if transaction_choice == "1":
            while True:
                try:
                    gas_income = float(input("Income amount >> "))  # Stores income as a float.
                    break
                except ValueError:
                    print("Please input a valid number for income.")
            transaction_type = "income"  # Labels the transaction direction.
            transaction_amount = gas_income  # Stores the selected amount.
        elif transaction_choice == "2":
            while True:
                try:
                    gas_expense = float(input("Expense amount >> "))  # Stores expense as a float.
                    break
                except ValueError:
                    print("Please input a valid number for expense.")
            transaction_type = "expense"  # Labels the transaction direction.
            transaction_amount = gas_expense  # Stores the selected amount.

        return {
            "source": source,
            "transaction_type": transaction_type,
            "amount": transaction_amount,
        }

    #School Needs
    def school_needs():
        source = ""  # Stores the source name.
        while source.strip() == "":
            source = input("\n\n\n\n\nSource >> ")  # Reads the source name.
            if source.strip() == "":
                print("Source cannot be blank. Please type something.")

        while True:
            transaction_choice = input(  # Stores the selected transaction option.
                f"\n\n\n\n\nCurrent Source: {source} \n\n1. Income\n2. Expense\n\n>>"
            ).strip()
            if transaction_choice in ("1", "2"):
                break
            print("Please type 1 for Income or 2 for Expense")

        if transaction_choice == "1":
            while True:
                try:
                    school_income = float(input("Income amount >> "))  # Stores income as a float.
                    break
                except ValueError:
                    print("Please input a valid number for income.")
            transaction_type = "income"  # Labels the transaction direction.
            transaction_amount = school_income  # Stores the selected amount.
        elif transaction_choice == "2":
            while True:
                try:
                    school_expense = float(input("Expense amount >> "))  # Stores expense as a float.
                    break
                except ValueError:
                    print("Please input a valid number for expense.")
            transaction_type = "expense"  # Labels the transaction direction.
            transaction_amount = school_expense  # Stores the selected amount.

        return {
            "source": source,
            "transaction_type": transaction_type,
            "amount": transaction_amount,
        }

    #Gym
    def gym():
        source = ""  # Stores the source name.
        while source.strip() == "":
            source = input("\n\n\n\n\nSource >> ")  # Reads the source name.
            if source.strip() == "":
                print("Source cannot be blank. Please type something.")

        while True:
            transaction_choice = input(  # Stores the selected transaction option.
                f"\n\n\n\n\nCurrent Source: {source} \n\n1. Income\n2. Expense\n\n>>"
            ).strip()
            if transaction_choice in ("1", "2"):
                break
            print("Please type 1 for Income or 2 for Expense")

        if transaction_choice == "1":
            while True:
                try:
                    gym_income = float(input("Income amount >> "))  # Stores income as a float.
                    break
                except ValueError:
                    print("Please input a valid number for income.")
            transaction_type = "income"  # Labels the transaction direction.
            transaction_amount = gym_income  # Stores the selected amount.
        elif transaction_choice == "2":
            while True:
                try:
                    gym_expense = float(input("Expense amount >> "))  # Stores expense as a float.
                    break
                except ValueError:
                    print("Please input a valid number for expense.")
            transaction_type = "expense"  # Labels the transaction direction.
            transaction_amount = gym_expense  # Stores the selected amount.

        return {
            "source": source,
            "transaction_type": transaction_type,
            "amount": transaction_amount,
        }
        
    def savings_deposit():
        while True:
            try:
                deposit_amount = float(input("Deposit amount >> "))
                return deposit_amount
            except ValueError:
                print("Please input a valid number for the deposit.")

    #Total of all categories
    other_total = sum_column("J") - sum_column("K")
    gas_total = sum_column("N") - sum_column("O")
    school_needs_total = sum_column("R") - sum_column("S")
    gym_total = sum_column("V") - sum_column("W")
    savings_deposit_total = (
        -sum_column("Y")
        if sheet["Y3"].value not in (None, "")
        else ""
    )
    total = (
        other_total
        + gas_total
        + school_needs_total
        + gym_total
        + (savings_deposit_total or 0)
    )

    

    print(f"{BOLD}=== RUNNING TOTAL ===\n{RESET}")
    print("Other: ", other_total)
    print("Gas: ", gas_total)
    print("School Needs: ", school_needs_total)
    print("Gym: ", gym_total)
    print("Savings Deposit: ", savings_deposit_total)
    print("Total: ", total)

    #User choice menu
    while True:
        menu_choice_input = input(
            f"\n{BOLD}=== CATEGORIES ===\n{RESET}\n1. Other\n2. Gas\n3. School Needs\n4. Gym\n5. Savings Deposit\n6. Exit Program\n\n>>> "
        ).strip()  # Receives the menu choice.
        if menu_choice_input in ("1", "2", "3", "4", "5", "6"):
            menu = int(menu_choice_input)
            break
        print("Please type a number from 1 to 6.")

    if menu == 1:
        transaction = other()

        row = next(
            (r for r in range(3, 1001) if sheet[f"I{r}"].value is None),
            None
        )

        if row is None: 
            print("The Other category is full.")
        else:
            sheet[f"H{row}"] = today
            sheet[f"I{row}"] = transaction["source"]

            amount_col = "J" if transaction["transaction_type"] == "income" else "K"
            sheet[f"{amount_col}{row}"] = transaction["amount"]

            wb.save("BRAIN_B_SHEET.xlsx")
        
    elif menu == 2:
        transaction = gas()

        row = next(
            (r for r in range(3, 1001) if sheet[f"M{r}"].value is None),
            None
        )

        if row is None:
            print("The Gas category is full.")
        else:
            sheet[f"L{row}"] = today
            sheet[f"M{row}"] = transaction["source"]

            amount_col = "N" if transaction["transaction_type"] == "income" else "O"
            sheet[f"{amount_col}{row}"] = transaction["amount"]

            wb.save("BRAIN_B_SHEET.xlsx")

    elif menu == 3:        
        transaction = school_needs()

        row = next(
            (r for r in range(3, 1001) if sheet[f"Q{r}"].value is None),
            None
        )

        if row is None:
            print("The School Needs category is full.")
        else:
            sheet[f"P{row}"] = today
            sheet[f"Q{row}"] = transaction["source"]

            amount_col = "R" if transaction["transaction_type"] == "income" else "S"
            sheet[f"{amount_col}{row}"] = transaction["amount"]

            wb.save("BRAIN_B_SHEET.xlsx")

    elif menu == 4:
        transaction = gym()

        row = next(
            (r for r in range(3, 1001) if sheet[f"U{r}"].value is None),
            None
        )

        if row is None:
            print("The Gym category is full.")
        else:
            sheet[f"T{row}"] = today
            sheet[f"U{row}"] = transaction["source"]

            amount_col = "V" if transaction["transaction_type"] == "income" else "W"
            sheet[f"{amount_col}{row}"] = transaction["amount"]

            wb.save("BRAIN_B_SHEET.xlsx")

    elif menu == 5:
        deposit_amount = savings_deposit()

        row = next(
            (r for r in range(3, 1001) if sheet[f"Y{r}"].value is None),
            None
        )

        if row is None:
            print("The Savings Deposit category is full.")
        else:
            sheet[f"X{row}"] = today
            sheet[f"Y{row}"] = deposit_amount

            wb.save("BRAIN_B_SHEET.xlsx")

    elif menu == 6:
        print("Program ended succesfully")
        break



