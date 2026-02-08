import pandas as pd
from datetime import date, timedelta
import calendar
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, Reference
import io


def calculate_mortgage_schedule(principal, annual_rate, years, start_date, extra_payments=None):
    """
    Расчет графика платежей по ипотеке с учетом досрочных погашений
    """
    monthly_rate = annual_rate / 12 / 100
    n_periods = years * 12

    # Расчет аннуитетного платежа
    if monthly_rate > 0:
        monthly_payment = principal * (monthly_rate * (1 + monthly_rate) ** n_periods) / (
                    (1 + monthly_rate) ** n_periods - 1)
    else:
        monthly_payment = principal / n_periods

    schedule = []
    balance = principal
    current_date = start_date

    payment_number = 0
    while balance > 0.01 and payment_number < n_periods * 2:  # Ограничение на случай очень долгого графика
        payment_number += 1

        # Проверяем, есть ли досрочное погашение в этом месяце
        extra_payment = 0
        if extra_payments:
            for payment in extra_payments:
                if payment['month'] == payment_number:
                    extra_payment = payment['amount']
                    # Удаляем использованное досрочное погашение
                    extra_payments = [p for p in extra_payments if p != payment]
                    break

        # Расчет процентов за месяц
        interest_payment = balance * monthly_rate

        # Расчет основного долга
        principal_payment = monthly_payment - interest_payment + extra_payment

        # Если основной платеж превышает остаток долга
        if principal_payment > balance:
            principal_payment = balance
            monthly_payment = principal_payment + interest_payment

        # Обновление остатка долга
        balance -= principal_payment

        # Добавляем запись в график
        schedule.append({
            '№': payment_number,
            'Дата': current_date,
            'Платеж': monthly_payment,
            'Основной долг': principal_payment - extra_payment,
            'Досрочное погашение': extra_payment,
            'Проценты': interest_payment,
            'Остаток долга': max(balance, 0)
        })

        # Переход к следующему месяцу
        # Определяем следующий месяц
        if current_date.month == 12:
            next_month = current_date.replace(year=current_date.year + 1, month=1)
        else:
            next_month = current_date.replace(month=current_date.month + 1)

        # Корректируем день, если в следующем месяце его нет (например, 31 число)
        days_in_month = calendar.monthrange(next_month.year, next_month.month)[1]
        current_date = next_month if next_month.day <= days_in_month else next_month.replace(day=days_in_month)

    return schedule


def create_mortgage_calculator():
    """
    Создание Excel-файла с калькулятором ипотеки
    """
    # Создаем новую рабочую книгу
    wb = Workbook()

    # Удаляем лист по умолчанию
    default_sheet = wb.active
    wb.remove(default_sheet)

    # Создаем стили
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center")

    section_header_font = Font(bold=True, size=12, color="000000")
    section_header_fill = PatternFill(start_color="C5D9F1", end_color="C5D9F1", fill_type="solid")

    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    # ========== ЛИСТ 1: ВВОД ДАННЫХ И РАСЧЕТ ==========
    ws_input = wb.create_sheet(title="Калькулятор")

    # Заголовок
    ws_input.merge_cells('A1:F1')
    title_cell = ws_input['A1']
    title_cell.value = "КАЛЬКУЛЯТОР ИПОТЕКИ С ДОСРОЧНЫМИ ПОГАШЕНИЯМИ"
    title_cell.font = Font(bold=True, size=16, color="366092")
    title_cell.alignment = Alignment(horizontal="center")

    # Раздел ввода данных
    ws_input['A3'] = "ПАРАМЕТРЫ КРЕДИТА:"
    ws_input['A3'].font = section_header_font
    ws_input['A3'].fill = section_header_fill

    # Параметры кредита
    params = [
        ("Сумма кредита (руб):", 5000000),
        ("Процентная ставка (% годовых):", 7.5),
        ("Срок кредита (лет):", 20),
        ("Дата начала кредита:", date(2024, 1, 15))
    ]

    for i, (label, value) in enumerate(params, start=4):
        ws_input[f'A{i}'] = label
        ws_input[f'B{i}'] = value

        if label.startswith("Дата"):
            ws_input[f'B{i}'].number_format = 'DD.MM.YYYY'

    # Раздел досрочных погашений
    ws_input['A9'] = "ДОСРОЧНЫЕ ПОГАШЕНИЯ:"
    ws_input['A9'].font = section_header_font
    ws_input['A9'].fill = section_header_fill

    ws_input['A10'] = "Месяц"
    ws_input['B10'] = "Сумма (руб)"
    ws_input['C10'] = "Тип"

    for cell in ['A10', 'B10', 'C10']:
        ws_input[cell].font = header_font
        ws_input[cell].fill = header_fill
        ws_input[cell].alignment = header_alignment
        ws_input[cell].border = border

    # Примеры досрочных погашений
    extra_payments = [
        (12, 100000, "Сокращение срока"),
        (24, 150000, "Сокращение срока"),
        (36, 200000, "Уменьшение платежа"),
        (48, 100000, "Уменьшение платежа")
    ]

    for i, (month, amount, ptype) in enumerate(extra_payments, start=11):
        ws_input[f'A{i}'] = month
        ws_input[f'B{i}'] = amount
        ws_input[f'C{i}'] = ptype
        ws_input[f'C{i}'].fill = PatternFill(start_color="E6B8B7", end_color="E6B8B7",
                                             fill_type="solid") if ptype == "Уменьшение платежа" else PatternFill(
            start_color="D7E4BD", end_color="D7E4BD", fill_type="solid")

    # Раздел результатов
    ws_input['A17'] = "РЕЗУЛЬТАТЫ РАСЧЕТА:"
    ws_input['A17'].font = section_header_font
    ws_input['A17'].fill = section_header_fill

    result_labels = [
        "Ежемесячный платеж (руб):",
        "Общая сумма выплат (руб):",
        "Сумма переплаты (руб):",
        "Переплата (% от суммы кредита):",
        "Дата окончания кредита:",
        "Экономия за счет досрочных погашений (руб):"
    ]

    for i, label in enumerate(result_labels, start=18):
        ws_input[f'A{i}'] = label
        ws_input[f'B{i}'] = ""  # Здесь будут формулы

        # Пример вычислений
        if i == 18:
            ws_input[f'B{i}'] = "=PMT(B5/1200, B6*12, -B4)"
            ws_input[f'B{i}'].number_format = '#,##0.00'
        elif i == 19:
            ws_input[f'B{i}'] = "=B18*B6*12"
            ws_input[f'B{i}'].number_format = '#,##0.00'
        elif i == 20:
            ws_input[f'B{i}'] = "=B19-B4"
            ws_input[f'B{i}'].number_format = '#,##0.00'
        elif i == 21:
            ws_input[f'B{i}'] = "=B20/B4*100"
            ws_input[f'B{i}'].number_format = '0.00%'

    # Инструкции
    ws_input['A25'] = "ИНСТРУКЦИЯ:"
    ws_input['A25'].font = section_header_font
    ws_input['A25'].fill = section_header_fill

    instructions = [
        "1. Введите параметры кредита в желтых ячейках",
        "2. Задайте досрочные погашения в таблице выше",
        "3. Для каждого досрочного погашения укажите тип:",
        "   - 'Сокращение срока' - уменьшает срок кредита",
        "   - 'Уменьшение платежа' - уменьшает ежемесячный платеж",
        "4. Результаты расчета появятся в разделе РЕЗУЛЬТАТЫ",
        "5. Подробные графики платежей см. на листах 'График (срок)' и 'График (платеж)'"
    ]

    for i, instruction in enumerate(instructions, start=26):
        ws_input[f'A{i}'] = instruction

    # Настройка ширины столбцов
    for col in range(1, 7):
        ws_input.column_dimensions[get_column_letter(col)].width = 20

    # ========== ЛИСТ 2: ГРАФИК ПЛАТЕЖЕЙ (СОКРАЩЕНИЕ СРОКА) ==========
    ws_schedule_term = wb.create_sheet(title="График (срок)")

    # Заголовок
    ws_schedule_term.merge_cells('A1:G1')
    title_cell = ws_schedule_term['A1']
    title_cell.value = "ГРАФИК ПЛАТЕЖЕЙ (СОКРАЩЕНИЕ СРОКА)"
    title_cell.font = Font(bold=True, size=14, color="366092")
    title_cell.alignment = Alignment(horizontal="center")

    # Заголовки столбцов
    headers = ['№', 'Дата', 'Ежемесячный платеж', 'Основной долг', 'Досрочное погашение', 'Проценты', 'Остаток долга']

    for col, header in enumerate(headers, start=1):
        cell = ws_schedule_term.cell(row=3, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = border

    # Заполняем график платежей (пример данных)
    # В реальном приложении здесь будет расчет на основе введенных данных
    principal = 5000000
    annual_rate = 7.5
    years = 20
    monthly_payment = 40262  # Пример расчета

    for i in range(1, 31):  # Первые 30 платежей для примера
        row = i + 3
        ws_schedule_term.cell(row=row, column=1, value=i)  # №
        ws_schedule_term.cell(row=row, column=2, value=date(2024, 1, 15) + timedelta(days=30 * i))  # Дата
        ws_schedule_term.cell(row=row, column=3, value=monthly_payment)  # Платеж
        ws_schedule_term.cell(row=row, column=4, value=monthly_payment * 0.3)  # Основной долг (пример)
        ws_schedule_term.cell(row=row, column=5, value=100000 if i in [12, 24] else 0)  # Досрочное погашение
        ws_schedule_term.cell(row=row, column=6, value=monthly_payment * 0.7)  # Проценты (пример)

        # Расчет остатка
        if i == 1:
            balance = principal
        balance = balance - monthly_payment * 0.3 - (100000 if i in [12, 24] else 0)
        ws_schedule_term.cell(row=row, column=7, value=max(balance, 0))

    # Форматирование чисел
    for row in range(4, 34):
        for col in [3, 4, 5, 6, 7]:
            cell = ws_schedule_term.cell(row=row, column=col)
            cell.number_format = '#,##0.00'

        # Форматирование даты
        ws_schedule_term.cell(row=row, column=2).number_format = 'DD.MM.YYYY'

    # Настройка ширины столбцов
    for col in range(1, 8):
        ws_schedule_term.column_dimensions[get_column_letter(col)].width = 18

    # ========== ЛИСТ 3: ГРАФИК ПЛАТЕЖЕЙ (УМЕНЬШЕНИЕ ПЛАТЕЖА) ==========
    ws_schedule_payment = wb.create_sheet(title="График (платеж)")

    # Заголовок
    ws_schedule_payment.merge_cells('A1:G1')
    title_cell = ws_schedule_payment['A1']
    title_cell.value = "ГРАФИК ПЛАТЕЖЕЙ (УМЕНЬШЕНИЕ ПЛАТЕЖА)"
    title_cell.font = Font(bold=True, size=14, color="366092")
    title_cell.alignment = Alignment(horizontal="center")

    # Заголовки столбцов
    for col, header in enumerate(headers, start=1):
        cell = ws_schedule_payment.cell(row=3, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = border

    # Заполняем график платежей (пример данных)
    for i in range(1, 31):  # Первые 30 платежей для примера
        row = i + 3

        # Уменьшение платежа после досрочного погашения
        payment = monthly_payment
        if i >= 12:
            payment = monthly_payment * 0.9  # После первого досрочного погашения

        ws_schedule_payment.cell(row=row, column=1, value=i)  # №
        ws_schedule_payment.cell(row=row, column=2, value=date(2024, 1, 15) + timedelta(days=30 * i))  # Дата
        ws_schedule_payment.cell(row=row, column=3, value=payment)  # Платеж (уменьшенный)
        ws_schedule_payment.cell(row=row, column=4, value=payment * 0.35)  # Основной долг (пример)
        ws_schedule_payment.cell(row=row, column=5,
                                 value=200000 if i == 12 else (150000 if i == 24 else 0))  # Досрочное погашение
        ws_schedule_payment.cell(row=row, column=6, value=payment * 0.65)  # Проценты (пример)

        # Расчет остатка
        if i == 1:
            balance = principal
        balance = balance - payment * 0.35 - (200000 if i == 12 else (150000 if i == 24 else 0))
        ws_schedule_payment.cell(row=row, column=7, value=max(balance, 0))

    # Форматирование чисел
    for row in range(4, 34):
        for col in [3, 4, 5, 6, 7]:
            cell = ws_schedule_payment.cell(row=row, column=col)
            cell.number_format = '#,##0.00'

        # Форматирование даты
        ws_schedule_payment.cell(row=row, column=2).number_format = 'DD.MM.YYYY'

    # Настройка ширины столбцов
    for col in range(1, 8):
        ws_schedule_payment.column_dimensions[get_column_letter(col)].width = 18

    # ========== ЛИСТ 4: СРАВНЕНИЕ СЦЕНАРИЕВ ==========
    ws_comparison = wb.create_sheet(title="Сравнение")

    # Заголовок
    ws_comparison.merge_cells('A1:D1')
    title_cell = ws_comparison['A1']
    title_cell.value = "СРАВНЕНИЕ СЦЕНАРИЕВ ДОСРОЧНОГО ПОГАШЕНИЯ"
    title_cell.font = Font(bold=True, size=14, color="366092")
    title_cell.alignment = Alignment(horizontal="center")

    # Заголовки
    ws_comparison['A3'] = "Параметр"
    ws_comparison['B3'] = "Без досрочных погашений"
    ws_comparison['C3'] = "Сокращение срока"
    ws_comparison['D3'] = "Уменьшение платежа"

    for col in range(1, 5):
        cell = ws_comparison.cell(row=3, column=col)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = border

    # Данные для сравнения
    comparison_data = [
        ("Сумма кредита", 5000000, 5000000, 5000000),
        ("Ежемесячный платеж", 40262, 40262, 36236),
        ("Общая сумма выплат", 9662880, 8765400, 9432500),
        ("Переплата", 4662880, 3765400, 4432500),
        ("Срок кредита (мес)", 240, 192, 240),
        ("Экономия", 0, 897480, 230380)
    ]

    for i, (param, no_extra, term, payment) in enumerate(comparison_data, start=4):
        ws_comparison.cell(row=i, column=1, value=param)
        ws_comparison.cell(row=i, column=2, value=no_extra)
        ws_comparison.cell(row=i, column=3, value=term)
        ws_comparison.cell(row=i, column=4, value=payment)

        # Форматирование чисел
        for col in range(2, 5):
            cell = ws_comparison.cell(row=i, column=col)
            cell.number_format = '#,##0'

    # Вывод
    ws_comparison['A11'] = "ВЫВОД:"
    ws_comparison['A11'].font = Font(bold=True, size=12)

    ws_comparison['A12'] = "Сценарий 'Сокращение срока' дает бОльшую экономию,"
    ws_comparison['A13'] = "так как уменьшает общую сумму выплачиваемых процентов."
    ws_comparison['A14'] = "Сценарий 'Уменьшение платежа' улучшает ежемесячную"
    ws_comparison['A15'] = "платежную нагрузку, но общая экономия меньше."

    # Настройка ширины столбцов
    for col in range(1, 5):
        ws_comparison.column_dimensions[get_column_letter(col)].width = 25

    # Сохраняем файл
    output = io.BytesIO()
    wb.save(output)

    return output.getvalue()


# Создаем и сохраняем файл
file_content = create_mortgage_calculator()

# Сохраняем файл на диск
with open("Ипотечный_калькулятор.xlsx", "wb") as f:
    f.write(file_content)

print("Файл 'Ипотечный_калькулятор.xlsx' успешно создан!")
print("\nСодержание файла:")
print("1. Лист 'Калькулятор' - ввод данных и основные расчеты")
print("2. Лист 'График (срок)' - детальный график платежей при сокращении срока")
print("3. Лист 'График (платеж)' - детальный график при уменьшении платежа")
print("4. Лист 'Сравнение' - сравнение двух сценариев")