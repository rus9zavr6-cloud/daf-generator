#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import openpyxl
import json
from openpyxl.utils import get_column_letter

def analyze_excel_structure(filename):
    """Анализирует структуру Excel файла и возвращает данные о листах"""
    
    wb = openpyxl.load_workbook(filename)
    result = {
        "sheets": [],
        "analysis": {}
    }
    
    print(f"📊 Анализ файла: {filename}")
    print(f"🔢 Количество листов: {len(wb.sheetnames)}")
    print(f"📋 Названия листов: {wb.sheetnames}")
    
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        print(f"\n📄 Лист: '{sheet_name}'")
        
        sheet_info = {
            "name": sheet_name,
            "headers": [],
            "sample_data": [],
            "structure": {
                "max_row": ws.max_row,
                "max_col": ws.max_column,
                "has_data": ws.max_row > 1
            }
        }
        
        # Читаем заголовки (первые 3 строки)
        headers = []
        for row_idx in range(1, min(4, ws.max_row + 1)):
            row_data = []
            for col_idx in range(1, min(ws.max_column + 1, 26)):  # Ограничиваем A-Z
                cell_value = ws.cell(row=row_idx, column=col_idx).value
                if cell_value is not None:
                    col_letter = get_column_letter(col_idx)
                    row_data.append(f"{col_letter}: {cell_value}")
                else:
                    row_data.append("")
            headers.append(row_data)
        
        sheet_info["headers"] = headers
        
        # Читаем примеры данных (строки 4-8 если есть)
        sample_data = []
        for row_idx in range(4, min(9, ws.max_row + 1)):
            row_data = []
            for col_idx in range(1, min(ws.max_column + 1, 20)):
                cell_value = ws.cell(row=row_idx, column=col_idx).value
                if cell_value is not None:
                    col_letter = get_column_letter(col_idx)
                    row_data.append(f"{col_letter}: {cell_value}")
                else:
                    row_data.append("")
            if any(row_data):  # Добавляем только непустые строки
                sample_data.append(row_data)
        
        sheet_info["sample_data"] = sample_data
        
        print(f"  📏 Размер: {ws.max_row} строк × {ws.max_column} колонок")
        print(f"  📋 Заголовки (строки 1-3):")
        for i, header_row in enumerate(headers):
            if any(header_row):
                print(f"    Строка {i+1}: {header_row[:10]}")  # Показываем первые 10 колонок
        
        if sample_data:
            print(f"  📊 Примеры данных (строки 4+):")
            for i, data_row in enumerate(sample_data[:3]):  # Показываем первые 3 строки данных
                print(f"    Строка {i+4}: {data_row[:5]}")  # Показываем первые 5 колонок
        
        result["sheets"].append(sheet_info)
    
    # Специальный анализ для листов "Внос данных" и "Обучение"
    data_input_sheet = None
    training_sheet = None
    
    for sheet_info in result["sheets"]:
        if "внос" in sheet_info["name"].lower() or "данн" in sheet_info["name"].lower():
            data_input_sheet = sheet_info
        elif "обучен" in sheet_info["name"].lower():
            training_sheet = sheet_info
    
    result["analysis"] = {
        "data_input_sheet": data_input_sheet,
        "training_sheet": training_sheet
    }
    
    return result

if __name__ == "__main__":
    result = analyze_excel_structure("optimization.xlsx")
    
    # Сохраняем анализ в JSON файл
    with open("excel_analysis.json", "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    
    print(f"\n✅ Анализ сохранен в excel_analysis.json")
    
    # Выводим краткий отчет
    print(f"\n📊 КРАТКИЙ ОТЧЕТ:")
    if result["analysis"]["data_input_sheet"]:
        print(f"✅ Найден лист с данными: '{result['analysis']['data_input_sheet']['name']}'")
    if result["analysis"]["training_sheet"]:
        print(f"✅ Найден лист с обучением: '{result['analysis']['training_sheet']['name']}'")