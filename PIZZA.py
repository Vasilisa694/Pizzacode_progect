from collections import Counter
import datetime
import os
import openpyxl
from openpyxl.styles import Alignment, Font

# Базовое меню
menu = {
    "Пицца пеперони": 500,
    "картофель фри": 200,
    "кола": 100,
    "сырные палочки": 300,
    "пицца маргарита": 450,
    "пицца BBQ": 550,
    "паста болоньезе": 375,
    "комбо 3 в 1": 750,
}

ADMIN_PASSWORD = "admin123"
EXCEL_FILE = "pizzeria_orders.xlsx"
CHECKS_FILE = "all_checks.txt"


# --- Функция сохранения заказа и чека ---
def process_order(cart_list, menu_dict):
  if not cart_list:
    print("\nКорзина пуста. Заказ отменен.")
    return

  item_counts = Counter(cart_list)
  now = datetime.datetime.now()
  order_id = now.strftime("%H%M%S")
  date_str = now.strftime("%d.%m.%Y %H:%M")

  receipt_lines = [
      "=" * 42,
      "            ЧЕК ПИЦЦЕРИИ              ",
      f"Чек №: {order_id} | Дата: {date_str}",
      "-" * 42,
      f"{'Блюдо':<22} {'Кол-во':>6} {'Сумма':>12}",
      "-" * 42,
  ]

  total_sum = 0
  order_rows = []

  for item_name, qty in item_counts.items():
    price = menu_dict[item_name]
    subtotal = price * qty
    total_sum += subtotal
    receipt_lines.append(f"{item_name:<22} {qty:>6} {subtotal:>10} руб.")
    order_rows.append([order_id, date_str, item_name, price, qty, subtotal])

  receipt_lines.extend([
      "-" * 42,
      f"{'ИТОГО К ОПЛАТЕ:':<28} {total_sum:>10} руб.",
      "=" * 42,
      "",
  ])

  receipt_text = "\n".join(receipt_lines)
  print("\n" + receipt_text)

  # Дозапись чека в текстовый файл
  with open(CHECKS_FILE, "a", encoding="utf-8") as file:
    file.write(receipt_text + "\n")

  # Дозапись в Excel (с проверкой существования файла)
  if os.path.exists(EXCEL_FILE):
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active
  else:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Продажи"
    headers = [
        "№ Чека",
        "Дата и время",
        "Блюдо",
        "Цена (руб.)",
        "Кол-во",
        "Сумма (руб.)",
    ]
    ws.append(headers)
    for cell in ws[1]:
      cell.font = Font(bold=True)
      cell.alignment = Alignment(horizontal="center")

  for row in order_rows:
    ws.append(row)

  ws.append(["", "", "ИТОГО ПО ЧЕКУ:", "", "", total_sum])
  ws[ws.max_row][2].font = Font(bold=True)
  ws[ws.max_row][5].font = Font(bold=True)

  for col in ws.columns:
    max_len = max(len(str(cell.value or "")) for cell in col)
    ws.column_dimensions[col[0].column_letter].width = max_len + 4

  try:
    wb.save(EXCEL_FILE)
    print("Заказ успешно записан в базу!")
  except PermissionError:
    print(
        f"ОШИБКА: Закройте файл '{EXCEL_FILE}' в Excel, чтобы сохранить данные!"
    )


# --- 1. Режим покупателя ---
def user_mode():
  cart = []
  print("\n--- Меню пиццерии ---")
  for dish, price in menu.items():
    if dish == "комбо 3 в 1":
      print(
          f"{dish} (пицца пеперони + кола + картофель фри) — {price} руб."
      )
    else:
      print(f"{dish} — {price} руб.")

  while True:
    choice = input(
        "\nЧто хотите заказать? (введите название или 'стоп' для оплаты): "
    ).strip()
    if choice.lower() == "стоп":
      break
    if choice in menu:
      cart.append(choice)
      print(f"'{choice}' добавлен(а) в корзину!")
    else:
      print("Такого блюда нет. Проверьте правильность написания.")

  process_order(cart, menu)


# --- 2. Режим администратора ---
def admin_mode():
  password = input("\nВведите пароль администратора: ").strip()
  if password != ADMIN_PASSWORD:
    print("Неверный пароль! Доступ запрещен.")
    return

  while True:
    print("\n=== ПАНЕЛЬ АДМИНИСТРАТОРА ===")
    print("1. Посмотреть общую выручку и статистику из Excel")
    print("2. Добавить новое блюдо в меню")
    print("3. Изменить цену существующего блюда")
    print("4. Удалить блюдо из меню")
    print("5. Посмотреть все сохраненные чеки")
    print("0. Выйти в главное меню")

    action = input("Выберите действие: ").strip()

    if action == "1":
      if not os.path.exists(EXCEL_FILE):
        print("База заказов пока пуста.")
      else:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb.active
        total_revenue = 0
        orders_count = 0
        for row in ws.iter_rows(min_row=2, values_only=True):
          if row[2] == "ИТОГО ПО ЧЕКУ:":
            total_revenue += row[5]
            orders_count += 1
        print(
            f"\nВсего закрытых чеков: {orders_count} | Общая выручка:"
            f" {total_revenue} руб."
        )

    elif action == "2":
      new_dish = input("Введите название нового блюда: ").strip()
      try:
        new_price = int(input("Введите цену (руб.): ").strip())
        menu[new_dish] = new_price
        print(f"Блюдо '{new_dish}' ({new_price} руб.) добавлено в меню!")
      except ValueError:
        print("Ошибка: цена должна быть числом.")

    elif action == "3":
      dish_name = input("Введите точное название блюда из меню: ").strip()
      if dish_name in menu:
        try:
          new_price = int(input(f"Новая цена для '{dish_name}': ").strip())
          menu[dish_name] = new_price
          print("Цена успешно обновлена!")
        except ValueError:
          print("Ошибка: цена должна быть числом.")
      else:
        print("Блюдо не найдено в меню.")

    elif action == "4":
      dish_name = input("Введите название блюда для удаления: ").strip()
      if dish_name in menu:
        del menu[dish_name]
        print(f"Блюдо '{dish_name}' удалено.")
      else:
        print("Блюдо не найдено.")

    elif action == "5":
      if os.path.exists(CHECKS_FILE):
        with open(CHECKS_FILE, "r", encoding="utf-8") as f:
          print("\n" + f.read())
      else:
        print("Файл с чеками пока не создан.")

    elif action == "0":
      break
    else:
      print("Неизвестная команда.")


# --- Главное меню программы ---
while True:
  print("\n===============================")
  print("  ДОБРО ПОЖАЛОВАТЬ В ПИЦЦЕРИЮ  ")
  print("===============================")
  print("1. Сделать заказ (Покупатель)")
  print("2. Вход для администратора")
  print("0. Выход из программы")

  role = input("Выберите режим: ").strip()

  if role == "1":
    user_mode()
  elif role == "2":
    admin_mode()
  elif role == "0":
    print("Работа программы завершена.")
    break
  else:
    print("Введите 1, 2 или 0.")

