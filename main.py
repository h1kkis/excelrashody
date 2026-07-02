from datetime import date

from storage import reset_excel_file, save_expense


if __name__ == "__main__":
    expenses = []

    категория = input("Введите категорию расхода: ")

    while True:
        try:
            сумма = int(input("Введите сумму расхода: "))
            break
        except ValueError:
            print("Пожалуйста, введите корректную сумму.")

    expense = save_expense(категория, сумма)
    expenses.append(expense)

    while True:
        confirm = input("Добавить ещё расход? (да/нет): ")

        if confirm.lower() == "да":
            категория = input("Введите категорию расхода: ")

            while True:
                try:
                    сумма = int(input("Введите сумму расхода: "))
                    break
                except ValueError:
                    print("Пожалуйста, введите корректную сумму.")

            expense = save_expense(категория, сумма)
            expenses.append(expense)

        elif confirm.lower() == "нет":
            break
        else:
            print("Введите корректный ответ (да/нет)")

    print("\nВсе расходы:")
    for item in expenses:
        print(f"{item['date']} | {item['category']}: {item['amount']}")
