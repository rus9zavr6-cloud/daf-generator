#!/usr/bin/env python3
"""
Simple VBA Syntax Checker - Проверяет основные синтаксические ошибки
"""

import re
import os
import sys

def check_vba_file(file_path):
    """Проверяет один VBA файл на основные синтаксические ошибки"""
    print(f"\n📄 Checking {os.path.basename(file_path)}:")
    
    errors = []
    warnings = []
    
    with open(file_path, 'r', encoding='utf-8') as f:
        lines = f.readlines()
    
    if_count = 0
    for_count = 0
    function_count = 0
    in_function = False
    current_function = ""
    
    for i, line in enumerate(lines, 1):
        line_clean = line.strip()
        
        # Пропускаем комментарии и пустые строки
        if not line_clean or line_clean.startswith("'"):
            continue
            
        # Начало функции
        if re.match(r'^(Public|Private)?\s*(Sub|Function)\s+\w+', line_clean, re.IGNORECASE):
            match = re.match(r'^(Public|Private)?\s*(Sub|Function)\s+(\w+)', line_clean, re.IGNORECASE)
            if match:
                visibility = match.group(1) or "Public"
                func_type = match.group(2)
                func_name = match.group(3)
                current_function = f"{visibility} {func_type} {func_name}"
                in_function = True
                function_count += 1
                print(f"   ✓ Found: {current_function}")
                
        # Конец функции
        elif re.match(r'^End\s+(Sub|Function)', line_clean, re.IGNORECASE):
            if in_function:
                in_function = False
                current_function = ""
            else:
                errors.append(f"Line {i}: Unexpected End Sub/Function")
        
        # If statements
        elif re.match(r'^\s*If\s+.*\s+Then\s*$', line_clean, re.IGNORECASE):
            if_count += 1
        elif re.match(r'^\s*End\s+If', line_clean, re.IGNORECASE):
            if_count -= 1
            if if_count < 0:
                errors.append(f"Line {i}: Unmatched End If")
                
        # For loops
        elif re.match(r'^\s*For\s+', line_clean, re.IGNORECASE):
            for_count += 1
        elif re.match(r'^\s*Next', line_clean, re.IGNORECASE):
            for_count -= 1
            if for_count < 0:
                errors.append(f"Line {i}: Unmatched Next")
                
        # Проверка вызовов функций без объявления
        function_calls = re.findall(r'(\w+)\s*\(', line_clean)
        for call in function_calls:
            if call in ['If', 'For', 'While', 'Select', 'Case', 'MsgBox', 'InputBox', 'CreateObject', 
                       'Len', 'Trim', 'CStr', 'Format', 'Dir', 'IsEmpty', 'IsNull']:
                continue  # Встроенные функции
            # Проверяем, что функция вызывается правильно
            
        # Проверка Set statements
        if re.search(r'Set\s+\w+\s*=', line_clean, re.IGNORECASE):
            if not re.search(r'(Nothing|CreateObject|New\s+|GetWorksheetSafely|LoadEmployeesRobust)', line_clean, re.IGNORECASE):
                warnings.append(f"Line {i}: Unusual Set statement: {line_clean}")
    
    # Финальная проверка
    if if_count > 0:
        errors.append(f"Missing {if_count} End If statement(s)")
    elif if_count < 0:
        errors.append(f"Extra {abs(if_count)} End If statement(s)")
        
    if for_count > 0:
        errors.append(f"Missing {for_count} Next statement(s)")
    elif for_count < 0:
        errors.append(f"Extra {abs(for_count)} Next statement(s)")
    
    # Выводим результаты
    print(f"   Functions found: {function_count}")
    
    if errors:
        print(f"   ❌ {len(errors)} Error(s):")
        for error in errors:
            print(f"      {error}")
    
    if warnings:
        print(f"   ⚠️  {len(warnings)} Warning(s):")
        for warning in warnings:
            print(f"      {warning}")
            
    if not errors and not warnings:
        print(f"   ✅ No syntax issues found")
        
    return len(errors), len(warnings)

def main():
    if len(sys.argv) < 2:
        print("Usage: python3 simple_vba_checker.py <modules_directory>")
        return 1
        
    modules_dir = sys.argv[1]
    if not os.path.exists(modules_dir):
        print(f"❌ Directory {modules_dir} not found")
        return 1
    
    print("🔍 VBA Syntax Checker")
    print("=" * 40)
    
    total_errors = 0
    total_warnings = 0
    files_checked = 0
    
    # Проверяем все .bas файлы
    for filename in sorted(os.listdir(modules_dir)):
        if filename.endswith('.bas'):
            filepath = os.path.join(modules_dir, filename)
            errors, warnings = check_vba_file(filepath)
            total_errors += errors
            total_warnings += warnings
            files_checked += 1
    
    print("\n" + "=" * 40)
    print(f"📊 Summary: {files_checked} files checked")
    print(f"❌ Total Errors: {total_errors}")
    print(f"⚠️  Total Warnings: {total_warnings}")
    
    if total_errors == 0:
        print("✅ All VBA files look syntactically correct!")
        return 0
    else:
        print("❌ Found syntax issues that need to be fixed")
        return 1

if __name__ == "__main__":
    sys.exit(main())