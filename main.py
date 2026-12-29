import openpyxl
from openpyxl import load_workbook

wb = load_workbook("BRAIN_B_SHEET.xlsx", data_only=True)
sheet = wb["Main"] #opens the main sheet

user_choice = ""

while user_choice != 6: #Continues loop until user has chosen 6 in the menu

    # Categories

    def category_other():
        other_source = "" 
        while other_source.strip() == "":
            other_source = input("\n\nSource >> ")
            if other_source.strip() == "":
                print("Source cannot be blank. Please type something.")

        user_choice_other_income_or_source = ""
        while user_choice_other_income_or_source not in ("1", "2"):
            user_choice_other_income_or_source = input(
                f"\n\n\n\n\nCurrent Source: {other_source} \n\n1. Income\n2. Expense\n\n>>"
            ).strip()
            if user_choice_other_income_or_source not in ("1", "2"):
                print("Please type 1 for Income or 2 for Expense")

        if user_choice_other_income_or_source == "1":
            other_income = ""
            while other_income.strip() == "":
                other_income = input("Income amount >> ")
                if other_income.strip() == "":
                    print("Please input the amount of income")
        elif user_choice_other_income_or_source == "2":
            other_expense = ""
            while other_expense.strip() == "":
                other_expense = input("Expense amount >> ")
                if other_expense.strip() == "":
                    print("Please input the amount of expense")

    def category_gas():
        gas_source = ""
        while gas_source.strip() == "":
            gas_source = input("\n\n\n\n\nSource >> ")
            if gas_source.strip() == "":
                print("Source cannot be blank. Please type something.")

        user_choice_gas_income_or_expense = ""
        while user_choice_gas_income_or_expense not in ("1", "2"):
            user_choice_gas_income_or_expense = input(
                f"\n\n\n\n\nCurrent Source: {gas_source} \n\n1. Income\n2. Expense\n\n>>"
            ).strip()
            if user_choice_gas_income_or_expense not in ("1", "2"):
                print("Please type 1 for Income or 2 for Expense")

        if user_choice_gas_income_or_expense == "1":
            gas_income = ""
            while gas_income.strip() == "":
                gas_income = input("Income amount >> ")
                if gas_income.strip() == "":
                    print("Please input the amount of income")
        elif user_choice_gas_income_or_expense == "2":
            gas_expense = ""
            while gas_expense.strip() == "":
                gas_expense = input("Expense amount >> ")
                if gas_expense.strip() == "":
                    print("Please input the amount of expense")


    def category_school_needs():
        school_source = ""
        while school_source.strip() == "":
            school_source = input("\n\n\n\n\nSource >> ")
            if school_source.strip() == "":
                print("Source cannot be blank. Please type something.")

        user_choice_school_income_or_expense = ""
        while user_choice_school_income_or_expense not in ("1", "2"):
            user_choice_school_income_or_expense = input(
                f"\n\n\n\n\nCurrent Source: {school_source} \n\n1. Income\n2. Expense\n\n>>"
            ).strip()
            if user_choice_school_income_or_expense not in ("1", "2"):
                print("Please type 1 for Income or 2 for Expense")

        if user_choice_school_income_or_expense == "1":
            school_income = ""
            while school_income.strip() == "":
                school_income = input("Income amount >> ")
                if school_income.strip() == "":
                    print("Please input the amount of income")
        elif user_choice_school_income_or_expense == "2":
            school_expense = ""
            while school_expense.strip() == "":
                school_expense = input("Expense amount >> ")
                if school_expense.strip() == "":
                    print("Please input the amount of expense")


    def category_gym():
        gym_source = ""
        while gym_source.strip() == "":
            gym_source = input("\n\n\n\n\nSource >> ")
            if gym_source.strip() == "":
                print("Source cannot be blank. Please type something.")

        user_choice_gym_income_or_expense = ""
        while user_choice_gym_income_or_expense not in ("1", "2"):
            user_choice_gym_income_or_expense = input(
                f"\n\n\n\n\nCurrent Source: {gym_source} \n\n1. Income\n2. Expense\n\n>>"
            ).strip()
            if user_choice_gym_income_or_expense not in ("1", "2"):
                print("Please type 1 for Income or 2 for Expense")

        if user_choice_gym_income_or_expense == "1":
            gym_income = ""
            while gym_income.strip() == "":
                gym_income = input("Income amount >> ")
                if gym_income.strip() == "":
                    print("Please input the amount of income")
        elif user_choice_gym_income_or_expense == "2":
            gym_expense = ""
            while gym_expense.strip() == "":
                gym_expense = input("Expense amount >> ")
                if gym_expense.strip() == "":
                    print("Please input the amount of expense")

    def category_savings_deposit():
        other_source = input("Source >> ")
        print(other_source)

    #Total of all categories
    print("\n\n\n\n\n")
    print("Running Total: \n")
    print("Other: ", sheet["B2"].value)
    print("Gas: ", sheet["B3"].value)
    print("School Needs: ", sheet["B4"].value)
    print("Gym: ", sheet["B5"].value)
    print("Savings Deposit: ", sheet["B6"].value)

    #User choice menu
    user_choice = int(input("\nCategories:\n\n1. Other\n2. Gas\n3. School Needs\n4. Gym\n5. Savings Deposit\n6. Exit Program\n\n>>> "))

    if user_choice == 1:
        category_other()
    elif user_choice == 2:
        category_gas()
    elif user_choice == 3:        
        category_school_needs()
    elif user_choice == 4:
        category_gym()
    elif user_choice == 5:
        category_savings_deposit()
    elif user_choice == 6:
        print("Program ended succesfully")
        break






