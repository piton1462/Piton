import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

def create_excel_file():
    # Создаем новую книгу
    wb = openpyxl.Workbook()
    
    # Удаляем лист по умолчанию
    wb.remove(wb.active)
    
    # Создаем заголовки для различных типов окон
    window_types = [
        "Расчет материалов для окон",
        "Одностворчатое окно",
        "Двухстворчатое окно", 
        "Трехстворчатое окно",
        "Балконный блок"
    ]
    
    # Создаем листы
    sheets = {}
    for window_type in window_types:
        sheet = wb.create_sheet(title=window_type)
        sheets[window_type] = sheet
        
        # Применяем стили к заголовку
        sheet['A1'] = f"{window_type}"
        sheet['A1'].font = Font(size=16, bold=True)
        sheet['A1'].alignment = Alignment(horizontal="center")
        
        # Добавляем основную таблицу для расчета материалов
        if window_type == "Расчет материалов для окон":
            setup_main_calculation_sheet(sheet)
        else:
            setup_individual_window_sheet(sheet, window_type)
    
    # Сохраняем файл
    wb.save("materials_calculator.xlsx")
    print("Excel файл 'materials_calculator.xlsx' успешно создан!")

def setup_main_calculation_sheet(sheet):
    """Настройка главного листа для общего расчета"""
    headers = ["Тип окна", "Количество", "Ед. изм.", "Примечание"]
    
    # Заголовки
    for col, header in enumerate(headers, 1):
        cell = sheet.cell(row=3, column=col, value=header)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="CCCCCC", end_color="CCCCCC", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")
    
    # Типы окон для выбора
    window_rows = [
        "Одностворчатое окно",
        "Двухстворчатое окно", 
        "Трехстворчатое окно",
        "Балконный блок"
    ]
    
    for row, window_type in enumerate(window_rows, 4):
        sheet.cell(row=row, column=1, value=window_type)
        
    # Устанавливаем ширину столбцов
    for col in range(1, len(headers)+1):
        sheet.column_dimensions[get_column_letter(col)].width = 20

def setup_individual_window_sheet(sheet, window_type):
    """Настройка листа для конкретного типа окна"""
    headers = ["Материал", "Количество", "Ед. изм.", "Цена за ед.", "Общая стоимость", "Примечание"]
    
    # Заголовки
    for col, header in enumerate(headers, 1):
        cell = sheet.cell(row=3, column=col, value=header)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="CCCCCC", end_color="CCCCCC", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")
    
    # Образцы строк для материалов
    materials = [
        "Пластиковый профиль",
        "Стеклопакет",
        "Фурнитура",
        "Уплотнитель",
        "Монтажная пена",
        "Саморезы",
        "Дюбеля",
        "Подоконник",
        "Откосы",
        "Отлив"
    ]
    
    for row, material in enumerate(materials, 4):
        sheet.cell(row=row, column=1, value=material)
    
    # Устанавливаем ширину столбцов
    for col in range(1, len(headers)+1):
        sheet.column_dimensions[get_column_letter(col)].width = 15
    
    # Добавляем формулу для общей стоимости в 5-м столбце
    for row in range(4, len(materials)+4):
        cost_cell = f"E{row}"
        qty_cell = f"B{row}"
        price_cell = f"D{row}"
        sheet[cost_cell] = f"={qty_cell}*{price_cell}"

if __name__ == "__main__":
    create_excel_file()