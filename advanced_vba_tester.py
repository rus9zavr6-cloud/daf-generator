#!/usr/bin/env python3
"""
Advanced VBA Tester - Продвинутый анализатор VBA модулей
Проверяет межмодульные вызовы, синтаксис, логические ошибки
"""

import re
import os
import sys
from typing import Dict, List, Optional, Set, Tuple
from dataclasses import dataclass, field

@dataclass
class VBAFunction:
    name: str
    type: str  # 'Sub' or 'Function'
    visibility: str  # 'Public' or 'Private'
    parameters: List[str] = field(default_factory=list)
    body: List[str] = field(default_factory=list)
    calls: Set[str] = field(default_factory=set)
    variables: Set[str] = field(default_factory=set)
    line_start: int = 0
    line_end: int = 0

@dataclass
class VBAModule:
    name: str
    file_path: str
    functions: Dict[str, VBAFunction] = field(default_factory=dict)
    global_variables: List[str] = field(default_factory=list)
    errors: List[str] = field(default_factory=list)

class AdvancedVBAAnalyzer:
    def __init__(self):
        self.modules: Dict[str, VBAModule] = {}
        self.all_public_functions: Dict[str, str] = {}  # func_name -> module_name
        self.all_private_functions: Dict[str, str] = {}  # func_name -> module_name
        self.undefined_calls: List[str] = []
        self.visibility_errors: List[str] = []
        self.syntax_errors: List[str] = []
        
        # Built-in VBA functions and objects
        self.builtin_functions = {
            'MsgBox', 'InputBox', 'Len', 'Trim', 'CStr', 'Format', 'Dir',
            'CreateObject', 'IsEmpty', 'IsNull', 'Now', 'Date', 'Time',
            'Application', 'ThisWorkbook', 'Worksheets', 'Workbooks',
            'Debug', 'Err', 'Resume', 'Exit', 'End', 'Call', 'Set',
            'Collection', 'Add', 'Count', 'Item'
        }
        
        self.builtin_objects = {
            'Worksheet', 'Workbook', 'Range', 'Cells', 'Object',
            'String', 'Integer', 'Long', 'Double', 'Boolean', 'Variant',
            'Collection', 'Dictionary'
        }
        
    def load_all_modules(self, modules_path: str):
        """Загружает все VBA модули из папки"""
        print(f"📂 Loading modules from {modules_path}")
        
        for file_name in os.listdir(modules_path):
            if file_name.endswith('.bas'):
                file_path = os.path.join(modules_path, file_name)
                print(f"   📄 {file_name}")
                
                module = self._load_module_from_file(file_path)
                self.modules[module.name] = module
                
                # Регистрируем публичные и приватные функции
                for func_name, func in module.functions.items():
                    if func.visibility.lower() == 'public':
                        self.all_public_functions[func_name] = module.name
                    else:
                        key = f"{module.name}.{func_name}"
                        self.all_private_functions[key] = module.name
                        
    def _load_module_from_file(self, file_path: str) -> VBAModule:
        """Загружает один VBA модуль"""
        module_name = os.path.basename(file_path).replace('.bas', '')
        
        with open(file_path, 'r', encoding='utf-8') as f:
            lines = f.readlines()
            
        module = VBAModule(name=module_name, file_path=file_path)
        self._parse_module_content(module, lines)
        return module
        
    def _parse_module_content(self, module: VBAModule, lines: List[str]):
        """Парсит содержимое VBA модуля"""
        i = 0
        while i < len(lines):
            line = lines[i].strip()
            
            # Пропускаем комментарии и пустые строки
            if not line or line.startswith("'") or line.startswith("Option"):
                i += 1
                continue
                
            # Глобальные переменные
            if self._is_global_variable(line):
                module.global_variables.append(line)
                
            # Функции и процедуры
            elif self._is_function_start(line):
                func, end_line = self._parse_function(lines, i)
                if func:
                    module.functions[func.name] = func
                    self._analyze_function_calls(func, module.name)
                i = end_line
            else:
                i += 1
                
    def _is_global_variable(self, line: str) -> bool:
        """Проверяет глобальные переменные"""
        patterns = [
            r'^(Public|Private|Global)\\s+(\\w+)\\s+As\\s+',
            r'^Dim\\s+\\w+\\s+As\\s+',
            r'^Const\\s+\\w+'
        ]
        return any(re.match(pattern, line, re.IGNORECASE) for pattern in patterns)
        
    def _is_function_start(self, line: str) -> bool:
        """Проверяет начало функции"""
        pattern = r'^(Public|Private)?\\s*(Sub|Function)\\s+\\w+'
        return re.match(pattern, line, re.IGNORECASE) is not None
        
    def _parse_function(self, lines: List[str], start_idx: int) -> Tuple[Optional[VBAFunction], int]:
        """Парсит функцию"""
        header_line = lines[start_idx].strip()
        
        # Парсинг заголовка
        match = re.match(r'^(Public|Private)?\\s*(Sub|Function)\\s+(\\w+)\\s*(\\([^)]*\\))?', 
                        header_line, re.IGNORECASE)
        
        if not match:
            return None, start_idx + 1
            
        visibility = (match.group(1) or 'Public').title()
        func_type = match.group(2).title()
        func_name = match.group(3)
        params_str = match.group(4) or '()'
        
        # Поиск конца функции
        body = []
        i = start_idx + 1
        end_pattern = f"End\\s+{func_type}"
        
        while i < len(lines):
            line = lines[i].strip()
            if re.match(end_pattern, line, re.IGNORECASE):
                break
            body.append(lines[i].rstrip())
            i += 1
            
        function = VBAFunction(
            name=func_name,
            type=func_type,
            visibility=visibility,
            parameters=self._parse_parameters(params_str),
            body=body,
            line_start=start_idx + 1,
            line_end=i + 1
        )
        
        return function, i + 1
        
    def _parse_parameters(self, params_str: str) -> List[str]:
        """Парсит параметры"""
        params_str = params_str.strip('()')
        if not params_str:
            return []
            
        params = []
        for param in params_str.split(','):
            param = param.strip()
            if param:
                # Извлекаем имя параметра (до "As" если есть)
                param_name = param.split()[0]
                params.append(param_name)
        return params
        
    def _analyze_function_calls(self, func: VBAFunction, module_name: str):
        """Анализирует вызовы функций в теле функции"""
        for line_num, line in enumerate(func.body, func.line_start + 1):
            line = line.strip()
            
            # Поиск вызовов функций
            patterns = [
                r'Call\\s+(\\w+)',           # Call FunctionName
                r'Set\\s+\\w+\\s*=\\s*(\\w+)\\s*\\(',  # Set obj = Function()
                r'(\\w+)\\s*\\(',            # DirectCall()
                r'=\\s*(\\w+)\\s*\\(',       # var = Function()
            ]
            
            for pattern in patterns:
                matches = re.findall(pattern, line, re.IGNORECASE)
                for match in matches:
                    if isinstance(match, tuple):
                        match = [m for m in match if m][0]  # Первый непустой
                    
                    # Игнорируем встроенные функции и ключевые слова
                    if match and match not in self.builtin_functions:
                        func.calls.add(match)
                        
            # Поиск объявлений переменных
            var_patterns = [
                r'Dim\\s+(\\w+)',
                r'Set\\s+(\\w+)\\s*='
            ]
            
            for pattern in var_patterns:
                matches = re.findall(pattern, line, re.IGNORECASE)
                for match in matches:
                    func.variables.add(match)
                    
    def check_function_calls(self):
        """Проверяет корректность вызовов функций"""
        print("🔍 Checking function calls...")
        
        for module_name, module in self.modules.items():
            for func_name, func in module.functions.items():
                for called_func in func.calls:
                    # Проверяем существование вызываемой функции
                    found = False
                    
                    # 1. Публичные функции (доступны из любого модуля)
                    if called_func in self.all_public_functions:
                        found = True
                        
                    # 2. Приватные функции (только в том же модуле)
                    elif f"{module_name}.{called_func}" in self.all_private_functions:
                        found = True
                        
                    # 3. Встроенные функции VBA
                    elif called_func in self.builtin_functions:
                        found = True
                        
                    if not found:
                        error = f"❌ {module_name}.{func_name} calls undefined '{called_func}'"
                        self.undefined_calls.append(error)
                        
                    # Проверяем видимость
                    elif called_func in self.all_private_functions.values() and module_name != self.all_private_functions.get(f"{module_name}.{called_func}"):
                        # Попытка вызвать приватную функцию из другого модуля
                        owner_module = None
                        for key, owner in self.all_private_functions.items():
                            if key.endswith(f".{called_func}"):
                                owner_module = owner
                                break
                                
                        if owner_module and owner_module != module_name:
                            error = f"⚠️  {module_name}.{func_name} calls private '{called_func}' from {owner_module}"
                            self.visibility_errors.append(error)
                            
    def check_syntax_issues(self):
        """Проверяет синтаксические проблемы"""
        print("🔍 Checking syntax issues...")
        
        for module_name, module in self.modules.items():
            for func_name, func in module.functions.items():
                self._check_function_syntax(func, module_name)
                
    def _check_function_syntax(self, func: VBAFunction, module_name: str):
        """Проверяет синтаксис одной функции"""
        if_count = 0
        for_count = 0
        select_count = 0
        
        for i, line in enumerate(func.body):
            line_clean = line.strip()
            line_num = func.line_start + i + 1
            
            # If...End If
            if re.match(r'^\\s*If\\s+.*\\s+Then\\s*$', line_clean, re.IGNORECASE):
                if_count += 1
            elif re.match(r'^\\s*End\\s+If', line_clean, re.IGNORECASE):
                if_count -= 1
                if if_count < 0:
                    self.syntax_errors.append(f"❌ {module_name}.{func.name}:{line_num} - Unmatched End If")
                    
            # For...Next
            elif re.match(r'^\\s*For\\s+', line_clean, re.IGNORECASE):
                for_count += 1
            elif re.match(r'^\\s*Next', line_clean, re.IGNORECASE):
                for_count -= 1
                if for_count < 0:
                    self.syntax_errors.append(f"❌ {module_name}.{func.name}:{line_num} - Unmatched Next")
                    
            # Select Case...End Select
            elif re.match(r'^\\s*Select\\s+Case', line_clean, re.IGNORECASE):
                select_count += 1
            elif re.match(r'^\\s*End\\s+Select', line_clean, re.IGNORECASE):
                select_count -= 1
                
            # Проверка корректности Set
            if re.search(r'Set\\s+\\w+\\s*=', line_clean, re.IGNORECASE):
                if not re.search(r'(Nothing|CreateObject|New\\s+|GetWorksheetSafely|LoadEmployeesRobust)', line_clean, re.IGNORECASE):
                    # Возможная проблема с Set
                    pass
                    
        # Финальная проверка балансировки
        if if_count != 0:
            self.syntax_errors.append(f"❌ {module_name}.{func.name} - Unbalanced If...End If ({if_count})")
        if for_count != 0:
            self.syntax_errors.append(f"❌ {module_name}.{func.name} - Unbalanced For...Next ({for_count})")
        if select_count != 0:
            self.syntax_errors.append(f"❌ {module_name}.{func.name} - Unbalanced Select...End Select ({select_count})")
            
    def generate_detailed_report(self) -> Dict:
        """Генерирует подробный отчёт"""
        total_functions = sum(len(module.functions) for module in self.modules.values())
        total_public = len(self.all_public_functions)
        total_private = len(self.all_private_functions)
        
        report = {
            'summary': {
                'modules': len(self.modules),
                'total_functions': total_functions,
                'public_functions': total_public,
                'private_functions': total_private,
                'total_errors': len(self.undefined_calls) + len(self.visibility_errors) + len(self.syntax_errors)
            },
            'modules': {},
            'errors': {
                'undefined_calls': self.undefined_calls,
                'visibility_errors': self.visibility_errors,
                'syntax_errors': self.syntax_errors
            }
        }
        
        # Детали по модулям
        for name, module in self.modules.items():
            report['modules'][name] = {
                'functions': len(module.functions),
                'function_list': list(module.functions.keys()),
                'global_variables': len(module.global_variables)
            }
            
        return report
        
    def run_full_analysis(self, modules_path: str) -> bool:
        """Запускает полный анализ"""
        print("🚀 Starting Advanced VBA Analysis...")
        
        # Загружаем модули
        self.load_all_modules(modules_path)
        
        # Проверяем вызовы функций
        self.check_function_calls()
        
        # Проверяем синтаксис
        self.check_syntax_issues()
        
        # Генерируем отчёт
        report = self.generate_detailed_report()
        
        # Выводим результаты
        self._print_report(report)
        
        # Возвращаем True если нет ошибок
        return report['summary']['total_errors'] == 0
        
    def _print_report(self, report: Dict):
        """Выводит отчёт на экран"""
        print("\\n" + "="*60)
        print("📊 ADVANCED VBA ANALYSIS REPORT")
        print("="*60)
        
        s = report['summary']
        print(f"\\n📋 Summary:")
        print(f"   Modules: {s['modules']}")
        print(f"   Functions: {s['total_functions']} (Public: {s['public_functions']}, Private: {s['private_functions']})")
        print(f"   Total Errors: {s['total_errors']}")
        
        print(f"\\n📂 Modules Details:")
        for name, details in report['modules'].items():
            print(f"   {name}: {details['functions']} functions, {details['global_variables']} globals")
            for func_name in details['function_list']:
                func = self.modules[name].functions[func_name]
                print(f"      {func.visibility} {func.type} {func_name}({len(func.parameters)} params)")
                
        # Ошибки
        errors = report['errors']
        
        if errors['undefined_calls']:
            print(f"\\n❌ Undefined Function Calls ({len(errors['undefined_calls'])}):")
            for error in errors['undefined_calls']:
                print(f"   {error}")
                
        if errors['visibility_errors']:
            print(f"\\n⚠️  Visibility Errors ({len(errors['visibility_errors'])}):")
            for error in errors['visibility_errors']:
                print(f"   {error}")
                
        if errors['syntax_errors']:
            print(f"\\n🔥 Syntax Errors ({len(errors['syntax_errors'])}):")
            for error in errors['syntax_errors']:
                print(f"   {error}")
                
        if s['total_errors'] == 0:
            print(f"\\n✅ All VBA modules are correct!")
        else:
            print(f"\\n❌ Found {s['total_errors']} issues that need to be fixed")

def main():
    if len(sys.argv) < 2:
        print("Usage: python3 advanced_vba_tester.py <modules_directory>")
        return 1
        
    modules_path = sys.argv[1]
    if not os.path.exists(modules_path):
        print(f"❌ Directory {modules_path} not found")
        return 1
        
    analyzer = AdvancedVBAAnalyzer()
    success = analyzer.run_full_analysis(modules_path)
    
    return 0 if success else 1

if __name__ == "__main__":
    sys.exit(main())