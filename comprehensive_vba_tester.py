#!/usr/bin/env python3
"""
Comprehensive VBA Tester - Тестирует все возможные комбинации VBA кода
Проверяет различные конфигурации и находит все ошибки
"""

import json
import base64
import subprocess
import os
import sys
import tempfile
import shutil
from typing import Dict, List, Tuple, Any
import itertools

class ComprehensiveVBATester:
    def __init__(self, server_url: str):
        self.server_url = server_url
        self.test_results = []
        self.failed_tests = []
        self.passed_tests = []
        
    def generate_test_configurations(self) -> List[Dict]:
        """Генерирует различные тестовые конфигурации"""
        
        # Базовые варианты компаний
        companies = [
            {"name": "ООО Тест", "director": "Иванов И.И.", "hr_specialist": "Петрова П.П."},
            {"name": "Test Corp", "director": "Smith J.", "hr_specialist": "Johnson M."},
            {"name": "АО ГазТранс", "director": "Сидоров С.С.", "hr_specialist": "Козлова К.К."}
        ]
        
        # Различные комбинации типов документов
        document_combinations = [
            ["ОТ"],
            ["ИОТ"], 
            ["Протокол"],
            ["ОТ", "ИОТ"],
            ["ОТ", "Протокол"],
            ["ИОТ", "Протокол"],
            ["ОТ", "ИОТ", "Протокол"],
            ["ОТ", "ИОТ", "Протокол", "Электробезопасность"],
        ]
        
        # Различные папки
        folder_combinations = [
            [],
            ["Обучение"],
            ["Медосмотр"], 
            ["Обучение", "Медосмотр"],
            ["Обучение", "Медосмотр", "Инструктажи"]
        ]
        
        # Папки сотрудников
        employee_folder_combinations = [
            ["Инструктажи"],
            ["Обучение по ОТ"],
            ["Медосмотр"],
            ["Инструктажи", "Обучение по ОТ"],
            ["Инструктажи", "Медосмотр"],
            ["Инструктажи", "Обучение по ОТ", "Медосмотр"],
            ["Инструктажи", "Обучение по ОТ", "Медосмотр", "Документы", "Стажировка"]
        ]
        
        configurations = []
        
        # Генерируем все комбинации (но ограничиваем для практичности)
        for i, (company, docs, folders, emp_folders) in enumerate(itertools.product(
            companies[:2],  # Берем первые 2 компании
            document_combinations[:4],  # Первые 4 комбинации документов  
            folder_combinations[:3],  # Первые 3 комбинации папок
            employee_folder_combinations[:3]  # Первые 3 комбинации папок сотрудников
        )):
            config = {
                "test_id": f"test_{i+1:03d}",
                "company_info": company,
                "document_config": {
                    "document_types": docs,
                    "folders": folders,
                    "employee_folders": emp_folders
                },
                "output_format": "json"
            }
            configurations.append(config)
            
        return configurations[:20]  # Ограничиваем 20 тестами для начала
    
    def test_vba_generation(self, config: Dict) -> Tuple[bool, str, Dict]:
        """Тестирует генерацию VBA для одной конфигурации"""
        test_id = config["test_id"]
        print(f"\n🧪 Testing {test_id}: {len(config['document_config']['document_types'])} docs, {len(config['document_config']['employee_folders'])} folders")
        
        try:
            # Генерируем VBA
            cmd = [
                "curl", "-X", "POST", f"{self.server_url}/api/generate",
                "-H", "Content-Type: application/json",
                "-d", json.dumps(config)
            ]
            
            result = subprocess.run(cmd, capture_output=True, text=True, timeout=30)
            
            if result.returncode != 0:
                return False, f"HTTP request failed: {result.stderr}", {}
                
            # Парсим ответ
            try:
                response_data = json.loads(result.stdout)
            except json.JSONDecodeError as e:
                return False, f"Invalid JSON response: {e}", {}
                
            if "archive" not in response_data:
                return False, f"No archive in response: {response_data}", {}
                
            # Извлекаем архив
            try:
                zip_data = base64.b64decode(response_data["archive"])
            except Exception as e:
                return False, f"Failed to decode archive: {e}", {}
                
            # Создаем временную папку и извлекаем архив
            with tempfile.TemporaryDirectory() as temp_dir:
                zip_path = os.path.join(temp_dir, "test_archive.zip")
                
                with open(zip_path, "wb") as f:
                    f.write(zip_data)
                    
                # Извлекаем архив
                extract_cmd = ["unzip", "-q", "-o", zip_path, "-d", temp_dir]
                extract_result = subprocess.run(extract_cmd, capture_output=True, text=True)
                
                if extract_result.returncode != 0:
                    return False, f"Failed to extract archive: {extract_result.stderr}", {}
                    
                # Анализируем извлеченные модули
                modules_dir = os.path.join(temp_dir, "Modules")
                if not os.path.exists(modules_dir):
                    return False, "Modules directory not found in archive", {}
                    
                # Запускаем валидацию
                validation_result = self.validate_extracted_modules(modules_dir, config)
                
                return validation_result
                
        except subprocess.TimeoutExpired:
            return False, "Request timeout", {}
        except Exception as e:
            return False, f"Unexpected error: {e}", {}
    
    def validate_extracted_modules(self, modules_dir: str, config: Dict) -> Tuple[bool, str, Dict]:
        """Валидирует извлеченные VBA модули"""
        validation_results = {
            "modules_found": [],
            "functions_found": [],
            "function_calls": [],
            "undefined_calls": [],
            "syntax_errors": [],
            "missing_functions": []
        }
        
        try:
            # Проверяем наличие файлов модулей
            expected_modules = ["modMain.bas", "modConfig.bas", "modUtils.bas", "modDocuments.bas"]
            
            for module_file in expected_modules:
                module_path = os.path.join(modules_dir, module_file)
                if os.path.exists(module_path):
                    validation_results["modules_found"].append(module_file)
                    
                    # Анализируем содержимое модуля
                    with open(module_path, 'r', encoding='utf-8') as f:
                        content = f.read()
                        
                    # Проверяем размер (не должен быть пустым или слишком маленьким)
                    if len(content.strip()) < 50:
                        validation_results["syntax_errors"].append(f"{module_file} is too small or empty")
                        continue
                        
                    # Ищем функции
                    functions = self.find_functions_in_content(content)
                    validation_results["functions_found"].extend([f"{module_file}:{func}" for func in functions])
                    
                    # Ищем вызовы функций
                    calls = self.find_function_calls_in_content(content)
                    validation_results["function_calls"].extend([f"{module_file}:{call}" for call in calls])
                else:
                    validation_results["syntax_errors"].append(f"Missing module: {module_file}")
            
            # Проверяем критические функции
            all_functions = [f.split(':')[1] for f in validation_results["functions_found"] if ':' in f]
            
            critical_functions = [
                "CreateDocuments",
                "GetWorksheetSafely", 
                "LoadEmployeesRobust",
                "CreateEmployeeFoldersRobust",
                "GetConfigValue"
            ]
            
            for func in critical_functions:
                if func not in all_functions:
                    validation_results["missing_functions"].append(func)
            
            # Проверяем вызовы неопределённых функций
            all_calls = [c.split(':')[1] for c in validation_results["function_calls"] if ':' in c]
            
            for call in set(all_calls):
                if call not in all_functions and not self.is_builtin_vba_function(call):
                    validation_results["undefined_calls"].append(call)
            
            # Специальная проверка для CreateEmployeeFoldersRobust
            create_folders_defined = "CreateEmployeeFoldersRobust" in all_functions
            create_folders_called = "CreateEmployeeFoldersRobust" in all_calls
            
            if create_folders_called and not create_folders_defined:
                validation_results["undefined_calls"].append("CreateEmployeeFoldersRobust - CALLED BUT NOT DEFINED")
            
            # Определяем успешность теста
            has_errors = (
                len(validation_results["syntax_errors"]) > 0 or
                len(validation_results["undefined_calls"]) > 0 or 
                len(validation_results["missing_functions"]) > 0 or
                len(validation_results["modules_found"]) < 4
            )
            
            if has_errors:
                error_msg = f"Validation failed: {len(validation_results['syntax_errors'])} syntax errors, {len(validation_results['undefined_calls'])} undefined calls, {len(validation_results['missing_functions'])} missing functions"
                return False, error_msg, validation_results
            else:
                success_msg = f"Validation passed: {len(validation_results['functions_found'])} functions found, {len(validation_results['modules_found'])} modules"
                return True, success_msg, validation_results
                
        except Exception as e:
            return False, f"Validation error: {e}", validation_results
    
    def find_functions_in_content(self, content: str) -> List[str]:
        """Находит все функции в содержимом VBA"""
        import re
        
        functions = []
        pattern = r'^\s*(Public|Private)?\s*(Sub|Function)\s+(\w+)'
        
        for line in content.splitlines():
            match = re.match(pattern, line, re.IGNORECASE)
            if match:
                functions.append(match.group(3))
                
        return functions
    
    def find_function_calls_in_content(self, content: str) -> List[str]:
        """Находит все вызовы функций в содержимом VBA"""
        import re
        
        calls = []
        patterns = [
            r'Call\s+(\w+)',           # Call FunctionName
            r'(\w+)\s*\(',            # FunctionName()
        ]
        
        for line in content.splitlines():
            for pattern in patterns:
                matches = re.findall(pattern, line, re.IGNORECASE)
                for match in matches:
                    if isinstance(match, tuple):
                        match = match[0] if match[0] else match[1]
                    if self.is_likely_function_call(match):
                        calls.append(match)
                        
        return list(set(calls))  # Убираем дубли
    
    def is_likely_function_call(self, name: str) -> bool:
        """Проверяет, является ли имя вызовом функции"""
        # Исключаем ключевые слова VBA и очевидно не функции
        excluded = {
            'If', 'Then', 'Else', 'End', 'For', 'Next', 'While', 'Do', 'Loop',
            'Dim', 'As', 'Set', 'Let', 'Call', 'Sub', 'Function', 'True', 'False',
            'And', 'Or', 'Not', 'Exit', 'Resume', 'GoTo', 'Return'
        }
        return name not in excluded and len(name) > 2
    
    def is_builtin_vba_function(self, name: str) -> bool:
        """Проверяет, является ли функция встроенной в VBA"""
        builtin_functions = {
            'MsgBox', 'InputBox', 'Len', 'Trim', 'CStr', 'Format', 'Dir',
            'CreateObject', 'IsEmpty', 'IsNull', 'Now', 'Date', 'Time',
            'Application', 'ThisWorkbook', 'Worksheets', 'Workbooks',
            'Debug', 'Print', 'Err', 'Chr', 'Replace', 'Left', 'Right', 
            'Mid', 'InStr', 'UCase', 'LCase', 'Val', 'CInt', 'CLng',
            'MkDir', 'Collection', 'Add', 'Dictionary', 'Item', 'Count'
        }
        return name in builtin_functions
    
    def run_comprehensive_tests(self) -> Dict:
        """Запускает комплексное тестирование"""
        print("🚀 Starting Comprehensive VBA Testing...")
        print("=" * 60)
        
        # Генерируем тестовые конфигурации
        test_configs = self.generate_test_configurations()
        print(f"📋 Generated {len(test_configs)} test configurations")
        
        # Запускаем тесты
        for i, config in enumerate(test_configs, 1):
            print(f"\\n[{i}/{len(test_configs)}]", end=" ")
            
            success, message, details = self.test_vba_generation(config)
            
            test_result = {
                "config": config,
                "success": success,
                "message": message,
                "details": details
            }
            
            self.test_results.append(test_result)
            
            if success:
                self.passed_tests.append(test_result)
                print(f"✅ PASSED - {message}")
            else:
                self.failed_tests.append(test_result)
                print(f"❌ FAILED - {message}")
                
                # Показываем детали ошибки
                if details.get("undefined_calls"):
                    print(f"   🔍 Undefined calls: {', '.join(details['undefined_calls'])}")
                if details.get("missing_functions"):
                    print(f"   🔍 Missing functions: {', '.join(details['missing_functions'])}")
                if details.get("syntax_errors"):
                    print(f"   🔍 Syntax errors: {', '.join(details['syntax_errors'])}")
        
        # Генерируем финальный отчёт
        return self.generate_comprehensive_report()
    
    def generate_comprehensive_report(self) -> Dict:
        """Генерирует комплексный отчёт"""
        print("\\n" + "=" * 60)
        print("📊 COMPREHENSIVE VBA TEST REPORT")
        print("=" * 60)
        
        total_tests = len(self.test_results)
        passed_count = len(self.passed_tests)
        failed_count = len(self.failed_tests)
        
        print(f"\\n📈 Test Summary:")
        print(f"   Total Tests: {total_tests}")
        print(f"   Passed: {passed_count} ({passed_count/total_tests*100:.1f}%)")
        print(f"   Failed: {failed_count} ({failed_count/total_tests*100:.1f}%)")
        
        if failed_count > 0:
            print(f"\\n❌ Failed Tests Analysis:")
            
            # Анализируем общие проблемы
            all_undefined_calls = []
            all_missing_functions = []
            all_syntax_errors = []
            
            for test in self.failed_tests:
                details = test.get("details", {})
                all_undefined_calls.extend(details.get("undefined_calls", []))
                all_missing_functions.extend(details.get("missing_functions", []))
                all_syntax_errors.extend(details.get("syntax_errors", []))
            
            # Находим самые частые проблемы
            from collections import Counter
            
            if all_undefined_calls:
                print(f"\\n🔍 Most Common Undefined Calls:")
                for call, count in Counter(all_undefined_calls).most_common(5):
                    print(f"   {call}: {count} occurrences")
            
            if all_missing_functions:
                print(f"\\n🔍 Most Common Missing Functions:")
                for func, count in Counter(all_missing_functions).most_common(5):
                    print(f"   {func}: {count} occurrences")
            
            if all_syntax_errors:
                print(f"\\n🔍 Most Common Syntax Errors:")
                for error, count in Counter(all_syntax_errors).most_common(5):
                    print(f"   {error}: {count} occurrences")
        
        # Рекомендации по исправлению
        print(f"\\n💡 Recommendations:")
        if failed_count == 0:
            print("   🎉 All tests passed! VBA generation is working correctly.")
        else:
            print("   🔧 Focus on fixing the most common issues listed above")
            print("   🔍 Check function visibility (Public vs Private)")
            print("   📋 Verify all called functions are properly defined")
            print("   🏗️ Ensure proper module structure and distribution")
        
        success_rate = passed_count / total_tests if total_tests > 0 else 0
        
        report = {
            "total_tests": total_tests,
            "passed": passed_count,
            "failed": failed_count,
            "success_rate": success_rate,
            "passed_tests": self.passed_tests,
            "failed_tests": self.failed_tests,
            "all_results": self.test_results
        }
        
        print(f"\\n🎯 Overall Success Rate: {success_rate*100:.1f}%")
        
        if success_rate >= 0.9:
            print("🟢 EXCELLENT - VBA generation is highly reliable")
        elif success_rate >= 0.7:
            print("🟡 GOOD - Some issues need attention")
        elif success_rate >= 0.5:
            print("🟠 FAIR - Significant issues found")
        else:
            print("🔴 POOR - Major problems need immediate fixing")
        
        return report

def main():
    if len(sys.argv) < 2:
        print("Usage: python3 comprehensive_vba_tester.py <server_url>")
        print("Example: python3 comprehensive_vba_tester.py https://3000-sandbox-id.e2b.dev")
        return 1
    
    server_url = sys.argv[1]
    
    tester = ComprehensiveVBATester(server_url)
    report = tester.run_comprehensive_tests()
    
    # Возвращаем код ошибки если есть проваленные тесты
    return 0 if report["failed"] == 0 else 1

if __name__ == "__main__":
    sys.exit(main())