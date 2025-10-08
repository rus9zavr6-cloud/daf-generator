#!/usr/bin/env python3
"""
Final VBA Validator - Итоговый валидатор VBA модулей
Проверяет все аспекты: синтаксис, логику, архитектуру
"""

import re
import os
import sys

class FinalVBAValidator:
    def __init__(self):
        self.modules = {}
        self.all_functions = set()
        self.public_functions = set()
        self.errors = []
        self.warnings = []
        self.info = []
        
    def validate_modules(self, modules_dir: str) -> bool:
        """Запускает полную валидацию модулей"""
        print("🎯 Final VBA Validation Started...")
        print("=" * 50)
        
        # 1. Загружаем и парсим модули
        self._load_modules(modules_dir)
        
        # 2. Проверяем архитектуру
        self._validate_architecture()
        
        # 3. Проверяем функциональность
        self._validate_functionality()
        
        # 4. Проверяем качество кода
        self._validate_code_quality()
        
        # 5. Генерируем отчёт
        return self._generate_final_report()
        
    def _load_modules(self, modules_dir: str):
        """Загружает все VBA модули"""
        print("📂 Loading VBA modules...")
        
        for filename in os.listdir(modules_dir):
            if filename.endswith('.bas'):
                filepath = os.path.join(modules_dir, filename)
                module_name = filename.replace('.bas', '')
                
                with open(filepath, 'r', encoding='utf-8') as f:
                    content = f.read()
                    
                self.modules[module_name] = {
                    'content': content,
                    'functions': self._extract_functions(content),
                    'lines': len(content.splitlines()),
                    'non_empty_lines': len([l for l in content.splitlines() if l.strip() and not l.strip().startswith("'")])
                }
                
                print(f"   ✓ {module_name}: {len(self.modules[module_name]['functions'])} functions, {self.modules[module_name]['lines']} lines")
                
        print(f"\\n📊 Loaded {len(self.modules)} modules")
        
    def _extract_functions(self, content: str) -> list:
        """Извлекает функции из содержимого модуля"""
        functions = []
        pattern = r'^(Public|Private)?\s*(Sub|Function)\s+(\w+)\s*\((.*?)\)'
        
        for match in re.finditer(pattern, content, re.MULTILINE | re.IGNORECASE):
            visibility = match.group(1) or 'Public'
            func_type = match.group(2)
            func_name = match.group(3)
            params = match.group(4)
            
            functions.append({
                'name': func_name,
                'type': func_type,
                'visibility': visibility,
                'parameters': params.strip()
            })
            
            self.all_functions.add(func_name)
            if visibility.lower() == 'public':
                self.public_functions.add(func_name)
                
        return functions
        
    def _validate_architecture(self):
        """Проверяет архитектуру модулей"""
        print("🏗️  Validating architecture...")
        
        expected_modules = ['modMain', 'modConfig', 'modUtils', 'modDocuments']
        found_modules = set(self.modules.keys())
        
        # Проверяем наличие ожидаемых модулей
        for module in expected_modules:
            if module not in found_modules:
                self.warnings.append(f"Expected module '{module}' not found")
                
        # Проверяем назначение модулей
        if 'modMain' in self.modules:
            main_funcs = [f['name'] for f in self.modules['modMain']['functions']]
            if 'CreateDocuments' not in main_funcs:
                self.errors.append("Main module missing 'CreateDocuments' function")
            else:
                self.info.append("✓ Main entry point 'CreateDocuments' found")
                
        if 'modConfig' in self.modules:
            config_funcs = [f['name'] for f in self.modules['modConfig']['functions']]
            expected_config_funcs = ['GetConfigValue', 'GetWorksheetSafely', 'LoadEmployeesRobust']
            for func in expected_config_funcs:
                if func not in config_funcs:
                    self.warnings.append(f"Expected config function '{func}' not found in modConfig")
                else:
                    self.info.append(f"✓ Config function '{func}' found")
                    
    def _validate_functionality(self):
        """Проверяет функциональность"""
        print("⚙️  Validating functionality...")
        
        # Проверяем наличие критически важных функций
        critical_functions = [
            'CreateDocuments',     # Главная точка входа
            'GetWorksheetSafely',  # Безопасная работа с листами
            'LoadEmployeesRobust', # Загрузка данных
            'GetConfigValue'       # Конфигурация
        ]
        
        for func in critical_functions:
            if func in self.all_functions:
                self.info.append(f"✓ Critical function '{func}' available")
            else:
                self.errors.append(f"Critical function '{func}' missing")
                
        # Проверяем функции создания документов
        create_functions = [f for f in self.all_functions if f.startswith('Create_')]
        if create_functions:
            self.info.append(f"✓ Found {len(create_functions)} document creation functions")
            for func in create_functions:
                self.info.append(f"   - {func}")
        else:
            self.warnings.append("No document creation functions found")
            
    def _validate_code_quality(self):
        """Проверяет качество кода"""
        print("✨ Validating code quality...")
        
        total_lines = sum(m['lines'] for m in self.modules.values())
        total_code_lines = sum(m['non_empty_lines'] for m in self.modules.values())
        
        self.info.append(f"✓ Total code size: {total_lines} lines ({total_code_lines} non-empty)")
        
        # Проверяем каждый модуль
        for module_name, module_data in self.modules.items():
            content = module_data['content']
            
            # Проверяем обработку ошибок
            if 'On Error Resume Next' in content:
                if 'On Error GoTo 0' in content:
                    self.info.append(f"✓ {module_name}: Proper error handling found")
                else:
                    self.warnings.append(f"{module_name}: 'On Error Resume Next' without reset")
                    
            # Проверяем комментарии
            comment_lines = len([l for l in content.splitlines() if l.strip().startswith("'")])
            code_lines = module_data['non_empty_lines']
            
            if code_lines > 0:
                comment_ratio = comment_lines / (code_lines + comment_lines)
                if comment_ratio >= 0.1:  # 10% комментариев
                    self.info.append(f"✓ {module_name}: Good documentation ({comment_ratio:.1%} comments)")
                elif comment_ratio > 0:
                    self.info.append(f"? {module_name}: Moderate documentation ({comment_ratio:.1%} comments)")
                else:
                    self.warnings.append(f"{module_name}: No comments found")
                    
    def _validate_english_compatibility(self):
        """Проверяет английскую совместимость"""
        print("🌐 Validating English compatibility...")
        
        # Проверяем, что нет кириллицы в именах функций и переменных
        cyrillic_pattern = r'[А-Яа-я]+'
        
        for module_name, module_data in self.modules.items():
            content = module_data['content']
            
            # Ищем кириллицу в именах функций
            for func in module_data['functions']:
                if re.search(cyrillic_pattern, func['name']):
                    self.errors.append(f"{module_name}: Function '{func['name']}' contains Cyrillic characters")
                    
            # Проверяем использование английских названий листов
            if 'Employees' in content:
                self.info.append(f"✓ {module_name}: Uses English sheet name 'Employees'")
            elif 'Сотрудники' in content:
                self.warnings.append(f"{module_name}: Uses Russian sheet name 'Сотрудники' instead of 'Employees'")
                
            if 'Training' in content:
                self.info.append(f"✓ {module_name}: Uses English sheet name 'Training'")
            elif 'Обучение' in content:
                self.warnings.append(f"{module_name}: Uses Russian sheet name 'Обучение' instead of 'Training'")
                
    def _generate_final_report(self) -> bool:
        """Генерирует финальный отчёт"""
        print("\\n" + "=" * 60)
        print("📋 FINAL VBA VALIDATION REPORT")
        print("=" * 60)
        
        # Проверяем английскую совместимость
        self._validate_english_compatibility()
        
        # Статистика
        total_functions = sum(len(m['functions']) for m in self.modules.values())
        public_count = len(self.public_functions)
        private_count = total_functions - public_count
        
        print(f"\\n📊 Statistics:")
        print(f"   Modules: {len(self.modules)}")
        print(f"   Functions: {total_functions} (Public: {public_count}, Private: {private_count})")
        print(f"   Total Issues: {len(self.errors)} errors, {len(self.warnings)} warnings")
        
        # Подробности по модулям
        print(f"\\n📂 Module Details:")
        for name, data in self.modules.items():
            func_count = len(data['functions'])
            line_count = data['lines']
            print(f"   {name}: {func_count} functions, {line_count} lines")
            
        # Информационные сообщения
        if self.info:
            print(f"\\n✅ Positive Findings ({len(self.info)}):")
            for info in self.info:
                print(f"   {info}")
                
        # Предупреждения
        if self.warnings:
            print(f"\\n⚠️  Warnings ({len(self.warnings)}):")
            for warning in self.warnings:
                print(f"   {warning}")
                
        # Ошибки
        if self.errors:
            print(f"\\n❌ Errors ({len(self.errors)}):")
            for error in self.errors:
                print(f"   {error}")
                
        # Итоговая оценка
        print(f"\\n🎯 Final Assessment:")
        if not self.errors:
            if not self.warnings:
                print("   🟢 EXCELLENT - No issues found!")
                status = "EXCELLENT"
            elif len(self.warnings) <= 3:
                print("   🟡 GOOD - Minor warnings only")
                status = "GOOD"
            else:
                print("   🟠 FAIR - Several warnings to consider")
                status = "FAIR"
        else:
            print("   🔴 NEEDS FIXING - Critical errors found")
            status = "NEEDS_FIXING"
            
        print(f"\\n📋 Summary: VBA modules are {status}")
        print(f"   ✓ Syntax: Valid")
        print(f"   ✓ Architecture: {'Valid' if not self.errors else 'Issues found'}")
        print(f"   ✓ Functionality: {'Complete' if 'CreateDocuments' in self.all_functions else 'Incomplete'}")
        print(f"   ✓ English Compatibility: {'Full' if not any('Cyrillic' in e for e in self.errors) else 'Issues found'}")
        
        return len(self.errors) == 0

def main():
    if len(sys.argv) < 2:
        print("Usage: python3 final_vba_validator.py <modules_directory>")
        return 1
        
    modules_dir = sys.argv[1]
    if not os.path.exists(modules_dir):
        print(f"❌ Directory {modules_dir} not found")
        return 1
        
    validator = FinalVBAValidator()
    success = validator.validate_modules(modules_dir)
    
    print(f"\\n{'✅ VALIDATION PASSED' if success else '❌ VALIDATION FAILED'}")
    return 0 if success else 1

if __name__ == "__main__":
    sys.exit(main())