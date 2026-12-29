import openpyxl
from openpyxl import load_workbook

wb = load_workbook("BRAIN_B_SHEET.xlsx", data_only=True)
sheet = wb["Main"] #opens the main sheet

user_choice = ""

while user_choice != 6: #Continues loop until user has chosen 6 in the menu

    # Categories

    #Other
    def category_other():
        other_source = "" 
        while other_source.strip() == "":
            other_source = input("\n\nSource >> ")
            if other_source.strip() == "":
                print("Source cannot be blank. Please type something.")

        while True:
            user_choice_other_income_or_expense = input(
                f"\n\n\n\n\nCurrent Source: {other_source} \n\n1. Income\n2. Expense\n\n>>"
            ).strip()
            if user_choice_other_income_or_expense in ("1", "2"):
                break
            print("Please type 1 for Income or 2 for Expense")

        if user_choice_other_income_or_expense == "1":
            while True:
                try:
                    other_income = float(input("Income amount >> "))
                    break
                except ValueError:
                    print("Please input a valid number for income.")
            print(other_source, other_income)
        elif user_choice_other_income_or_expense == "2":
            while True:
                try:
                    other_expense = float(input("Expense amount >> "))
                    break
                except ValueError:
                    print("Please input a valid number for expense.")
                    
    def category_gas():
        gas_source = ""
        while gas_source.strip() == "":
            gas_source = input("\n\n\n\n\nSource >> ")
            if gas_source.strip() == "":
                print("Source cannot be blank. Please type something.")

        while True:
            user_choice_gas_income_or_expense = input(
                f"\n\n\n\n\nCurrent Source: {gas_source} \n\n1. Income\n2. Expense\n\n>>"
            ).strip()
            if user_choice_gas_income_or_expense in ("1", "2"):
                break
            print("Please type 1 for Income or 2 for Expense")

        if user_choice_gas_income_or_expense == "1":
            while True:
                try:
                    gas_income = float(input("Income amount >> "))
                    break
                except ValueError:
                    print("Please input a valid number for income.")
        elif user_choice_gas_income_or_expense == "2":
            while True:
                try:
                    gas_expense = float(input("Expense amount >> "))
                    break
                except ValueError:
                    print("Please input a valid number for expense.")


    def category_school_needs():
        school_source = ""
        while school_source.strip() == "":
            school_source = input("\n\n\n\n\nSource >> ")
            if school_source.strip() == "":
                print("Source cannot be blank. Please type something.")

        while True:
            user_choice_school_income_or_expense = input(
                f"\n\n\n\n\nCurrent Source: {school_source} \n\n1. Income\n2. Expense\n\n>>"
            ).strip()
            if user_choice_school_income_or_expense in ("1", "2"):
                break
            print("Please type 1 for Income or 2 for Expense")

        if user_choice_school_income_or_expense == "1":
            while True:
                try:
                    school_income = float(input("Income amount >> "))
                    break
                except ValueError:
                    print("Please input a valid number for income.")
        elif user_choice_school_income_or_expense == "2":
            while True:
                try:
                    school_expense = float(input("Expense amount >> "))
                    break
                except ValueError:
                    print("Please input a valid number for expense.")


    def category_gym():
        gym_source = ""
        while gym_source.strip() == "":
            gym_source = input("\n\n\n\n\nSource >> ")
            if gym_source.strip() == "":
                print("Source cannot be blank. Please type something.")

        while True:
            user_choice_gym_income_or_expense = input(
                f"\n\n\n\n\nCurrent Source: {gym_source} \n\n1. Income\n2. Expense\n\n>>"
            ).strip()
            if user_choice_gym_income_or_expense in ("1", "2"):
                break
            print("Please type 1 for Income or 2 for Expense")

        if user_choice_gym_income_or_expense == "1":
            while True:
                try:
                    gym_income = float(input("Income amount >> "))
                    break
                except ValueError:
                    print("Please input a valid number for income.")
        elif user_choice_gym_income_or_expense == "2":
            while True:
                try:
                    gym_expense = float(input("Expense amount >> "))
                    break
                except ValueError:
                    print("Please input a valid number for expense.")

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
    print("Total: ", sheet["B7"].value)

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






