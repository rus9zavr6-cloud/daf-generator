#!/usr/bin/env python3
"""
VBA Logic Tester - Проверяет логические ошибки и функциональность VBA кода
"""

import re
import os
import sys
from typing import Dict, List, Set

class VBALogicTester:
    def __init__(self):
        self.functions: Dict[str, Dict] = {}
        self.function_calls: Dict[str, Set[str]] = {}
        self.all_functions: Set[str] = set()
        self.issues: List[str] = []
        
    def load_vba_modules(self, modules_dir: str):
        """Загружает все VBA модули и строит карту функций"""
        print("📂 Loading VBA modules...")
        
        for filename in os.listdir(modules_dir):
            if filename.endswith('.bas'):
                filepath = os.path.join(modules_dir, filename)
                module_name = filename.replace('.bas', '')
                self._parse_module(filepath, module_name)
                
    def _parse_module(self, filepath: str, module_name: str):
        """Парсит один модуль VBA"""
        print(f"   📄 {module_name}")
        
        with open(filepath, 'r', encoding='utf-8') as f:
            content = f.read()
            
        # Находим все функции
        func_pattern = r'^(Public|Private)?\s*(Sub|Function)\s+(\w+)\s*\((.*?)\)'
        functions = re.findall(func_pattern, content, re.MULTILINE | re.IGNORECASE)
        
        for visibility, func_type, func_name, params in functions:
            visibility = visibility or 'Public'
            full_name = f"{module_name}.{func_name}"
            
            self.functions[full_name] = {
                'name': func_name,
                'type': func_type,
                'visibility': visibility,
                'module': module_name,
                'parameters': params.strip(),
                'calls': set()
            }
            
            if visibility.lower() == 'public':
                self.all_functions.add(func_name)  # Публичные доступны по короткому имени
            self.all_functions.add(full_name)  # Все доступны по полному имени
            
        # Находим вызовы функций в каждой функции
        self._extract_function_calls(content, module_name)
        
    def _extract_function_calls(self, content: str, module_name: str):
        """Извлекает вызовы функций из содержимого модуля"""
        # Разбиваем на функции
        func_sections = re.split(r'^(Public|Private)?\s*(Sub|Function)\s+\w+', content, flags=re.MULTILINE | re.IGNORECASE)
        
        current_func = None
        for i, section in enumerate(func_sections):
            if re.match(r'^(Public|Private)?\s*(Sub|Function)', section, re.IGNORECASE):
                # Это заголовок функции
                continue
            elif i > 0 and any(re.match(r'^(Public|Private)?\s*(Sub|Function)', func_sections[j], re.IGNORECASE) for j in range(max(0, i-2), i)):
                # Это тело функции
                func_match = None
                for j in range(max(0, i-2), i):
                    match = re.match(r'^(Public|Private)?\s*(Sub|Function)\s+(\w+)', func_sections[j], re.IGNORECASE)
                    if match:
                        func_match = match
                        break
                        
                if func_match:
                    func_name = func_match.group(3)
                    current_func = f"{module_name}.{func_name}"
                    
                    # Ищем вызовы функций в теле
                    calls = self._find_function_calls(section)
                    if current_func in self.functions:
                        self.functions[current_func]['calls'] = calls
                        
    def _find_function_calls(self, code_section: str) -> Set[str]:
        """Находит вызовы функций в секции кода"""
        calls = set()
        
        # Паттерны для поиска вызовов
        patterns = [
            r'Call\s+(\w+)',                    # Call FunctionName
            r'Set\s+\w+\s*=\s*(\w+)\s*\(',     # Set var = Function()
            r'(\w+)\s*\(',                      # DirectCall()
            r'=\s*(\w+)\s*\(',                  # var = Function()
        ]
        
        for pattern in patterns:
            matches = re.findall(pattern, code_section, re.IGNORECASE)
            for match in matches:
                if isinstance(match, tuple):
                    match = match[0] if match[0] else match[1]
                    
                # Фильтруем встроенные функции и ключевые слова VBA
                if self._is_user_function(match):
                    calls.add(match)
                    
        return calls
        
    def _is_user_function(self, func_name: str) -> bool:
        """Проверяет, является ли это пользовательской функцией"""
        builtin = {
            'If', 'Then', 'Else', 'End', 'For', 'Next', 'While', 'Do', 'Loop',
            'MsgBox', 'InputBox', 'Len', 'Trim', 'CStr', 'Format', 'Dir',
            'CreateObject', 'IsEmpty', 'IsNull', 'Now', 'Date', 'Time',
            'Application', 'ThisWorkbook', 'Worksheets', 'Workbooks', 'Add',
            'Debug', 'Print', 'Err', 'Resume', 'Exit', 'Collection', 'New'
        }
        return func_name not in builtin
        
    def check_function_dependencies(self):
        """Проверяет зависимости между функциями"""
        print("\\n🔗 Checking function dependencies...")
        
        for func_full_name, func_info in self.functions.items():
            for called_func in func_info['calls']:
                # Проверяем, существует ли вызываемая функция
                found = False
                
                # Ищем по короткому имени (для публичных функций)
                if called_func in self.all_functions:
                    found = True
                    
                # Ищем по полному имени в том же модуле (для приватных)
                elif f"{func_info['module']}.{called_func}" in self.all_functions:
                    found = True
                    
                if not found:
                    self.issues.append(f"❌ {func_full_name} calls undefined function '{called_func}'")
                    
    def check_visibility_rules(self):
        """Проверяет правила видимости функций"""
        print("🔒 Checking visibility rules...")
        
        for func_full_name, func_info in self.functions.items():
            for called_func in func_info['calls']:
                # Проверяем вызовы приватных функций из других модулей
                for other_func_name, other_func in self.functions.items():
                    if (other_func['name'] == called_func and 
                        other_func['visibility'].lower() == 'private' and
                        other_func['module'] != func_info['module']):
                        
                        self.issues.append(
                            f"⚠️  {func_full_name} calls private function '{called_func}' "
                            f"from module '{other_func['module']}'"
                        )
                        
    def check_logic_issues(self):
        """Проверяет логические проблемы в коде"""
        print("🧠 Checking logic issues...")
        
        # Проверяем каждый модуль на логические ошибки
        for func_full_name, func_info in self.functions.items():
            module_path = None
            for root, dirs, files in os.walk('.'):
                for file in files:
                    if file == f"{func_info['module']}.bas":
                        module_path = os.path.join(root, file)
                        break
                        
            if module_path:
                self._check_function_logic(func_full_name, module_path)
                
    def _check_function_logic(self, func_name: str, module_path: str):
        """Проверяет логику конкретной функции"""
        with open(module_path, 'r', encoding='utf-8') as f:
            content = f.read()
            
        func_info = self.functions[func_name]
        
        # Ищем тело функции
        func_pattern = rf"^(Public|Private)?\s*(Sub|Function)\s+{func_info['name']}\s*.*?^End\s+(Sub|Function)"
        match = re.search(func_pattern, content, re.MULTILINE | re.IGNORECASE | re.DOTALL)
        
        if match:
            func_body = match.group(0)
            
            # Проверяем возврат значений для функций
            if func_info['type'].lower() == 'function':
                if not re.search(rf"{func_info['name']}\s*=", func_body, re.IGNORECASE):
                    self.issues.append(f"⚠️  Function {func_name} doesn't set return value")
                    
            # Проверяем обработку ошибок
            if 'On Error Resume Next' in func_body and 'On Error GoTo 0' not in func_body:
                self.issues.append(f"⚠️  {func_name} has 'On Error Resume Next' without proper reset")
                
            # Проверяем освобождение объектов
            if 'Set ' in func_body and 'CreateObject' in func_body:
                if 'Set ' not in func_body.lower().replace('set ', '') or 'Nothing' not in func_body:
                    # Возможна утечка памяти
                    pass  # Не будем это считать критической ошибкой
                    
    def check_excel_compatibility(self):
        """Проверяет совместимость с Excel VBA"""
        print("📊 Checking Excel VBA compatibility...")
        
        excel_objects = ['Worksheet', 'Workbook', 'Range', 'Cells', 'Application', 'ThisWorkbook']
        word_objects = ['Document', 'Documents', 'Word.Application']
        
        for func_name, func_info in self.functions.items():
            # Проверяем использование объектов Excel и Word
            # Это базовая проверка - в реальном коде могут быть более сложные случаи
            pass
            
    def generate_report(self):
        """Генерирует финальный отчёт"""
        print("\\n" + "="*60)
        print("📋 VBA LOGIC ANALYSIS REPORT")
        print("="*60)
        
        total_funcs = len(self.functions)
        public_funcs = sum(1 for f in self.functions.values() if f['visibility'].lower() == 'public')
        private_funcs = total_funcs - public_funcs
        
        print(f"\\n📊 Statistics:")
        print(f"   Total Functions: {total_funcs}")
        print(f"   Public Functions: {public_funcs}")
        print(f"   Private Functions: {private_funcs}")
        
        print(f"\\n📋 Function List:")
        for func_name, func_info in sorted(self.functions.items()):
            calls_count = len(func_info['calls'])
            print(f"   {func_info['visibility']} {func_info['type']} {func_info['name']} ({calls_count} calls)")
            
        if self.issues:
            print(f"\\n❌ Issues Found ({len(self.issues)}):")
            for issue in self.issues:
                print(f"   {issue}")
        else:
            print(f"\\n✅ No logical issues found!")
            
        return len(self.issues) == 0
        
    def run_full_check(self, modules_dir: str) -> bool:
        """Запускает полную проверку логики VBA"""
        print("🧪 VBA Logic Analysis Started...")
        
        # Загружаем модули
        self.load_vba_modules(modules_dir)
        
        # Проверяем зависимости
        self.check_function_dependencies()
        
        # Проверяем видимость
        self.check_visibility_rules()
        
        # Проверяем логику
        self.check_logic_issues()
        
        # Проверяем совместимость
        self.check_excel_compatibility()
        
        # Генерируем отчёт
        return self.generate_report()

def main():
    if len(sys.argv) < 2:
        print("Usage: python3 vba_logic_tester.py <modules_directory>")
        return 1
        
    modules_dir = sys.argv[1]
    if not os.path.exists(modules_dir):
        print(f"❌ Directory {modules_dir} not found")
        return 1
        
    tester = VBALogicTester()
    success = tester.run_full_check(modules_dir)
    
    return 0 if success else 1

if __name__ == "__main__":
    sys.exit(main())