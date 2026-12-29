import datetime
import openpyxl
from openpyxl import load_workbook

wb = load_workbook("BRAIN_B_SHEET.xlsx", data_only=True)  # Loads the workbook.
sheet = wb["Main"]  # Selects the Main worksheet.

user_choice = ""  # Stores the selected menu option.

while user_choice != 6: #Continues loop until user has chosen 6 in the menu

    # Category functions to validate source, income, and expense entries

    #Other
    def category_other():
        other_source = ""  # Stores the source name.
        while other_source.strip() == "":
            other_source = input("\n\nSource >> ")  # Reads the source name.
            if other_source.strip() == "":
                print("Source cannot be blank. Please type something.")

        while True:
            user_choice_other_income_or_expense = input(  # Stores the transaction type.
                f"\n\n\n\n\nCurrent Source: {other_source} \n\n1. Income\n2. Expense\n\n>>"
            ).strip()
            if user_choice_other_income_or_expense in ("1", "2"):
                break
            print("Please type 1 for Income or 2 for Expense")

        if user_choice_other_income_or_expense == "1":
            while True:
                try:
                    other_income = float(input("Income amount >> "))  # Stores income as a float.
                    break
                except ValueError:
                    print("Please input a valid number for income.")
            print(other_source, other_income)
            transaction_type = "income"  # Labels the transaction direction.
            transaction_amount = other_income  # Stores the selected amount.
        elif user_choice_other_income_or_expense == "2":
            while True:
                try:
                    other_expense = float(input("Expense amount >> "))  # Stores expense as a float.
                    break
                except ValueError:
                    print("Please input a valid number for expense.")
            transaction_type = "expense"  # Labels the transaction direction.
            transaction_amount = other_expense  # Stores the selected amount.

        return {
            "source": other_source,
            "transaction_type": transaction_type,
            "amount": transaction_amount,
        }
        
    # Gas          
    def category_gas():
        gas_source = ""  # Stores the source name.
        while gas_source.strip() == "":
            gas_source = input("\n\n\n\n\nSource >> ")  # Reads the source name.
            if gas_source.strip() == "":
                print("Source cannot be blank. Please type something.")

        while True:
            user_choice_gas_income_or_expense = input(  # Stores the transaction type.
                f"\n\n\n\n\nCurrent Source: {gas_source} \n\n1. Income\n2. Expense\n\n>>"
            ).strip()
            if user_choice_gas_income_or_expense in ("1", "2"):
                break
            print("Please type 1 for Income or 2 for Expense")

        if user_choice_gas_income_or_expense == "1":
            while True:
                try:
                    gas_income = float(input("Income amount >> "))  # Stores income as a float.
                    break
                except ValueError:
                    print("Please input a valid number for income.")
            transaction_type = "income"  # Labels the transaction direction.
            transaction_amount = gas_income  # Stores the selected amount.
        elif user_choice_gas_income_or_expense == "2":
            while True:
                try:
                    gas_expense = float(input("Expense amount >> "))  # Stores expense as a float.
                    break
                except ValueError:
                    print("Please input a valid number for expense.")
            transaction_type = "expense"  # Labels the transaction direction.
            transaction_amount = gas_expense  # Stores the selected amount.

        return {
            "source": gas_source,
            "transaction_type": transaction_type,
            "amount": transaction_amount,
        }

    #School Needs
    def category_school_needs():
        school_source = ""  # Stores the source name.
        while school_source.strip() == "":
            school_source = input("\n\n\n\n\nSource >> ")  # Reads the source name.
            if school_source.strip() == "":
                print("Source cannot be blank. Please type something.")

        while True:
            user_choice_school_income_or_expense = input(  # Stores the transaction type.
                f"\n\n\n\n\nCurrent Source: {school_source} \n\n1. Income\n2. Expense\n\n>>"
            ).strip()
            if user_choice_school_income_or_expense in ("1", "2"):
                break
            print("Please type 1 for Income or 2 for Expense")

        if user_choice_school_income_or_expense == "1":
            while True:
                try:
                    school_income = float(input("Income amount >> "))  # Stores income as a float.
                    break
                except ValueError:
                    print("Please input a valid number for income.")
            transaction_type = "income"  # Labels the transaction direction.
            transaction_amount = school_income  # Stores the selected amount.
        elif user_choice_school_income_or_expense == "2":
            while True:
                try:
                    school_expense = float(input("Expense amount >> "))  # Stores expense as a float.
                    break
                except ValueError:
                    print("Please input a valid number for expense.")
            transaction_type = "expense"  # Labels the transaction direction.
            transaction_amount = school_expense  # Stores the selected amount.

        return {
            "source": school_source,
            "transaction_type": transaction_type,
            "amount": transaction_amount,
        }

    #Gym
    def category_gym():
        gym_source = ""  # Stores the source name.
        while gym_source.strip() == "":
            gym_source = input("\n\n\n\n\nSource >> ")  # Reads the source name.
            if gym_source.strip() == "":
                print("Source cannot be blank. Please type something.")

        while True:
            user_choice_gym_income_or_expense = input(  # Stores the transaction type.
                f"\n\n\n\n\nCurrent Source: {gym_source} \n\n1. Income\n2. Expense\n\n>>"
            ).strip()
            if user_choice_gym_income_or_expense in ("1", "2"):
                break
            print("Please type 1 for Income or 2 for Expense")

        if user_choice_gym_income_or_expense == "1":
            while True:
                try:
                    gym_income = float(input("Income amount >> "))  # Stores income as a float.
                    break
                except ValueError:
                    print("Please input a valid number for income.")
            transaction_type = "income"  # Labels the transaction direction.
            transaction_amount = gym_income  # Stores the selected amount.
        elif user_choice_gym_income_or_expense == "2":
            while True:
                try:
                    gym_expense = float(input("Expense amount >> "))  # Stores expense as a float.
                    break
                except ValueError:
                    print("Please input a valid number for expense.")
            transaction_type = "expense"  # Labels the transaction direction.
            transaction_amount = gym_expense  # Stores the selected amount.

        return {
            "source": gym_source,
            "transaction_type": transaction_type,
            "amount": transaction_amount,
        }

    # Savings Deposit
    def category_savings_deposit():
        other_source = input("Source >> ")  # Stores the savings source.
        print(other_source)

    #Total of all categories
    print("\n\n\n\n\n")
    print("Running Total: \n")
    print("Other: ", sheet["B2"].value)
    print("Gas: ", sheet["B3"].value)
    print("School Needs: ", sheet["B4"].value)
    print("Gym: ", sheet["B5"].value)
    print("Savings Deposit: ", sheet["B6"].value)
    print("Total: ", sheet["B7"].value)

    #User choice menu
    while True:
        menu_choice_input = input(
            "\nCategories:\n\n1. Other\n2. Gas\n3. School Needs\n4. Gym\n5. Savings Deposit\n6. Exit Program\n\n>>> "
        ).strip()  # Receives the menu choice.
        if menu_choice_input in ("1", "2", "3", "4", "5", "6"):
            menu_user_choice = int(menu_choice_input)
            break
        print("Please type a number from 1 to 6.")

    if menu_user_choice == 1:
        category_other()
    elif menu_user_choice == 2:
        category_gas()
    elif menu_user_choice == 3:        
        category_school_needs()
    elif menu_user_choice == 4:
        category_gym()
    elif menu_user_choice == 5:
        category_savings_deposit()
    elif menu_user_choice == 6:
        print("Program ended succesfully")
        break




