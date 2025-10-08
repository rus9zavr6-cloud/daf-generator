#!/usr/bin/env python3
"""
VBA Testing Environment - Симулятор Excel для проверки VBA модулей
Проверяет синтаксис, структуру функций и их взаимодействие
"""

import re
import os
import sys
from typing import Dict, List, Optional, Tuple
from dataclasses import dataclass

@dataclass
class VBAFunction:
    name: str
    type: str  # 'Sub' or 'Function'
    visibility: str  # 'Public' or 'Private'
    parameters: List[str]
    body: List[str]
    line_start: int
    line_end: int

@dataclass
class VBAModule:
    name: str
    file_path: str
    functions: List[VBAFunction]
    variables: List[str]
    errors: List[str]

class VBAAnalyzer:
    def __init__(self):
        self.modules: Dict[str, VBAModule] = {}
        self.function_calls: Dict[str, List[str]] = {}
        self.undefined_functions: List[str] = []
        self.syntax_errors: List[str] = []
        
    def load_module_from_file(self, file_path: str) -> VBAModule:
        """Загружает VBA модуль из файла и анализирует его структуру"""
        module_name = os.path.basename(file_path).replace('.bas', '')
        
        with open(file_path, 'r', encoding='utf-8') as f:
            lines = f.readlines()
            
        module = VBAModule(
            name=module_name,
            file_path=file_path,
            functions=[],
            variables=[],
            errors=[]
        )
        
        self._parse_module_content(module, lines)
        return module
        
    def _parse_module_content(self, module: VBAModule, lines: List[str]):
        """Парсит содержимое VBA модуля"""
        i = 0
        while i < len(lines):
            line = lines[i].strip()
            
            # Пропускаем комментарии и пустые строки
            if not line or line.startswith("'"):
                i += 1
                continue
                
            # Объявления переменных
            if self._is_variable_declaration(line):
                module.variables.append(line)
                
            # Функции и процедуры
            elif self._is_function_start(line):
                func, end_line = self._parse_function(lines, i)
                if func:
                    module.functions.append(func)
                i = end_line
                
            i += 1
            
    def _is_variable_declaration(self, line: str) -> bool:
        """Проверяет, является ли строка объявлением переменной"""
        patterns = [
            r'^Dim\s+\w+',
            r'^Private\s+\w+',
            r'^Public\s+\w+',
            r'^Global\s+\w+',
            r'^Const\s+\w+'
        ]
        return any(re.match(pattern, line, re.IGNORECASE) for pattern in patterns)
        
    def _is_function_start(self, line: str) -> bool:
        """Проверяет, является ли строка началом функции или процедуры"""
        patterns = [
            r'^(Public|Private)?\s*(Sub|Function)\s+\w+',
        ]
        return any(re.match(pattern, line, re.IGNORECASE) for pattern in patterns)
        
    def _parse_function(self, lines: List[str], start_idx: int) -> Tuple[Optional[VBAFunction], int]:
        """Парсит функцию или процедуру"""
        header_line = lines[start_idx].strip()
        
        # Парсинг заголовка функции
        match = re.match(r'^(Public|Private)?\s*(Sub|Function)\s+(\w+)\s*(\([^)]*\))?', 
                        header_line, re.IGNORECASE)
        
        if not match:
            return None, start_idx + 1
            
        visibility = match.group(1) or 'Public'
        func_type = match.group(2)
        func_name = match.group(3)
        params_str = match.group(4) or '()'
        
        # Парсинг параметров
        parameters = self._parse_parameters(params_str)
        
        # Поиск конца функции
        body = []
        i = start_idx + 1
        end_keyword = f"End {func_type}"
        
        while i < len(lines):
            line = lines[i].strip()
            if line.lower().startswith(end_keyword.lower()):
                break
            body.append(lines[i].rstrip())
            i += 1
            
        function = VBAFunction(
            name=func_name,
            type=func_type,
            visibility=visibility,
            parameters=parameters,
            body=body,
            line_start=start_idx + 1,
            line_end=i + 1
        )
        
        return function, i + 1
        
    def _parse_parameters(self, params_str: str) -> List[str]:
        """Парсит параметры функции"""
        params_str = params_str.strip('()')
        if not params_str:
            return []
            
        params = []
        for param in params_str.split(','):
            param = param.strip()
            if param:
                params.append(param)
        return params
        
    def analyze_function_calls(self, module: VBAModule):
        """Анализирует вызовы функций в модуле"""
        for func in module.functions:
            calls = []
            for line in func.body:
                # Поиск вызовов функций
                patterns = [
                    r'Call\s+(\w+)',  # Call FunctionName
                    r'(\w+)\s*\(',   # FunctionName()
                    r'=\s*(\w+)\s*\(' # var = FunctionName()
                ]
                
                for pattern in patterns:
                    matches = re.findall(pattern, line, re.IGNORECASE)
                    for match in matches:
                        if isinstance(match, tuple):
                            match = match[0] if match[0] else match[1]
                        calls.append(match)
                        
            self.function_calls[f"{module.name}.{func.name}"] = calls
            
    def check_undefined_functions(self):
        """Проверяет неопределённые функции"""
        all_functions = set()
        
        # Собираем все определённые функции
        for module in self.modules.values():
            for func in module.functions:
                all_functions.add(func.name)
                
        # Добавляем встроенные VBA функции
        builtin_functions = {
            'MsgBox', 'InputBox', 'Len', 'Trim', 'CStr', 'Format', 'Dir',
            'CreateObject', 'Set', 'IsEmpty', 'IsNull', 'Worksheets',
            'ThisWorkbook', 'Application', 'Debug', 'Now', 'Date', 'Time'
        }
        all_functions.update(builtin_functions)
        
        # Проверяем вызовы функций
        for caller, calls in self.function_calls.items():
            for called_func in calls:
                if called_func not in all_functions:
                    self.undefined_functions.append(f"{caller} calls undefined {called_func}")
                    
    def validate_syntax(self, module: VBAModule):
        """Базовая проверка синтаксиса VBA"""
        errors = []
        
        for func in module.functions:
            # Проверка парных конструкций
            if_count = 0
            for_count = 0
            
            for i, line in enumerate(func.body):
                line_clean = line.strip()
                
                # Проверка If...End If
                if re.match(r'^\s*If\s+', line_clean, re.IGNORECASE):
                    if not re.search(r'\s+Then\s*$', line_clean, re.IGNORECASE):
                        errors.append(f"{module.name}.{func.name}:{i+1} - Missing 'Then' after If")
                    if_count += 1
                elif re.match(r'^\s*End\s+If', line_clean, re.IGNORECASE):
                    if_count -= 1
                    
                # Проверка For...Next
                elif re.match(r'^\s*For\s+', line_clean, re.IGNORECASE):
                    for_count += 1
                elif re.match(r'^\s*Next', line_clean, re.IGNORECASE):
                    for_count -= 1
                    
                # Проверка правильности вызовов Set
                if re.search(r'Set\s+\w+\s*=', line_clean, re.IGNORECASE):
                    if 'Nothing' not in line_clean and 'CreateObject' not in line_clean and 'GetWorksheetSafely' not in line_clean:
                        # Проверяем, что это объектная переменная
                        pass
                        
            # Проверка балансировки
            if if_count != 0:
                errors.append(f"{module.name}.{func.name} - Unbalanced If...End If statements")
            if for_count != 0:
                errors.append(f"{module.name}.{func.name} - Unbalanced For...Next statements")
                
        module.errors.extend(errors)
        self.syntax_errors.extend(errors)
        
    def run_full_analysis(self, modules_path: str) -> Dict[str, List[str]]:
        """Запускает полный анализ всех модулей"""
        print("🔍 VBA Analysis Started...")
        
        # Загружаем все .bas файлы
        for file_name in os.listdir(modules_path):
            if file_name.endswith('.bas'):
                file_path = os.path.join(modules_path, file_name)
                print(f"📄 Loading {file_name}...")
                
                module = self.load_module_from_file(file_path)
                self.modules[module.name] = module
                
                # Анализируем модуль
                self.analyze_function_calls(module)
                self.validate_syntax(module)
                
        # Проверяем неопределённые функции
        self.check_undefined_functions()
        
        # Формируем отчёт
        return self._generate_report()
        
    def _generate_report(self) -> Dict[str, List[str]]:
        """Генерирует отчёт об ошибках"""
        report = {
            'syntax_errors': self.syntax_errors,
            'undefined_functions': self.undefined_functions,
            'modules_summary': [],
            'function_calls_summary': []
        }
        
        for module_name, module in self.modules.items():
            summary = f"Module {module_name}: {len(module.functions)} functions, {len(module.errors)} errors"
            report['modules_summary'].append(summary)
            
        for caller, calls in self.function_calls.items():
            if calls:
                report['function_calls_summary'].append(f"{caller} → {', '.join(calls)}")
                
        return report

def main():
    """Основная функция для тестирования VBA модулей"""
    if len(sys.argv) < 2:
        print("Usage: python3 test_vba_environment.py <modules_directory>")
        return
        
    modules_path = sys.argv[1]
    if not os.path.exists(modules_path):
        print(f"❌ Directory {modules_path} not found")
        return
        
    analyzer = VBAAnalyzer()
    report = analyzer.run_full_analysis(modules_path)
    
    print("\n📊 VBA ANALYSIS REPORT")
    print("=" * 50)
    
    print("\n📋 Modules Summary:")
    for summary in report['modules_summary']:
        print(f"  {summary}")
        
    print(f"\n🔗 Function Calls ({len(report['function_calls_summary'])}):")
    for call in report['function_calls_summary'][:10]:  # Показываем первые 10
        print(f"  {call}")
    if len(report['function_calls_summary']) > 10:
        print(f"  ... and {len(report['function_calls_summary']) - 10} more")
        
    print(f"\n❌ Syntax Errors ({len(report['syntax_errors'])}):")
    for error in report['syntax_errors']:
        print(f"  {error}")
        
    print(f"\n❓ Undefined Functions ({len(report['undefined_functions'])}):")
    for undefined in report['undefined_functions']:
        print(f"  {undefined}")
        
    if not report['syntax_errors'] and not report['undefined_functions']:
        print("\n✅ All VBA modules look good!")
    else:
        print(f"\n❌ Found {len(report['syntax_errors'])} syntax errors and {len(report['undefined_functions'])} undefined functions")
        
    return len(report['syntax_errors']) + len(report['undefined_functions'])

if __name__ == "__main__":
    exit_code = main()
    sys.exit(exit_code)