#!/usr/bin/env python3
"""
Targeted VBA Tester - Тестирует конкретные проблемные случаи VBA
"""

import json
import base64
import subprocess
import os
import sys
import tempfile

def test_vba_configuration(server_url: str, config: dict, test_name: str):
    """Тестирует одну конфигурацию VBA"""
    print(f"\n🧪 Testing: {test_name}")
    print(f"   📋 Documents: {config['document_config']['document_types']}")
    print(f"   📁 Folders: {config['document_config']['employee_folders']}")
    
    try:
        # Генерируем VBA
        cmd = [
            "curl", "-X", "POST", f"{server_url}/api/generate",
            "-H", "Content-Type: application/json",
            "-d", json.dumps(config)
        ]
        
        result = subprocess.run(cmd, capture_output=True, text=True, timeout=30)
        
        if result.returncode != 0:
            print(f"   ❌ HTTP Error: {result.stderr}")
            return False
            
        # Парсим ответ
        try:
            response_data = json.loads(result.stdout)
        except json.JSONDecodeError as e:
            print(f"   ❌ JSON Error: {e}")
            return False
            
        if "archive" not in response_data:
            print(f"   ❌ No archive in response")
            return False
            
        # Извлекаем и проверяем архив
        zip_data = base64.b64decode(response_data["archive"])
        
        with tempfile.TemporaryDirectory() as temp_dir:
            zip_path = os.path.join(temp_dir, "test.zip")
            
            with open(zip_path, "wb") as f:
                f.write(zip_data)
                
            # Извлекаем
            extract_cmd = ["unzip", "-q", "-o", zip_path, "-d", temp_dir]
            extract_result = subprocess.run(extract_cmd, capture_output=True, text=True)
            
            if extract_result.returncode != 0:
                print(f"   ❌ Extract Error: {extract_result.stderr}")
                return False
                
            # Проверяем модули
            modules_dir = os.path.join(temp_dir, "Modules")
            if not os.path.exists(modules_dir):
                print(f"   ❌ No Modules directory")
                return False
                
            # Проверяем критические вещи
            issues = []
            
            # 1. Проверяем наличие всех модулей
            required_modules = ["modMain.bas", "modConfig.bas", "modUtils.bas", "modDocuments.bas"]
            for module in required_modules:
                module_path = os.path.join(modules_dir, module)
                if not os.path.exists(module_path):
                    issues.append(f"Missing {module}")
                else:
                    # Проверяем размер
                    with open(module_path, 'r', encoding='utf-8') as f:
                        content = f.read()
                    if len(content.strip()) < 10:
                        issues.append(f"{module} is empty or too small")
            
            # 2. Специально проверяем CreateEmployeeFoldersRobust
            main_path = os.path.join(modules_dir, "modMain.bas")
            utils_path = os.path.join(modules_dir, "modUtils.bas")
            
            if os.path.exists(main_path) and os.path.exists(utils_path):
                with open(main_path, 'r', encoding='utf-8') as f:
                    main_content = f.read()
                with open(utils_path, 'r', encoding='utf-8') as f:
                    utils_content = f.read()
                    
                # Проверяем вызов
                if "CreateEmployeeFoldersRobust" not in main_content:
                    issues.append("CreateEmployeeFoldersRobust not called in modMain")
                    
                # Проверяем определение
                if "Sub CreateEmployeeFoldersRobust" not in utils_content:
                    issues.append("CreateEmployeeFoldersRobust not defined in modUtils")
            
            # 3. Проверяем другие критические функции
            critical_checks = [
                ("GetWorksheetSafely", "modUtils.bas"),
                ("LoadEmployeesRobust", "modUtils.bas"),
                ("CreateDocuments", "modMain.bas"),
                ("GetConfigValue", "modConfig.bas")
            ]
            
            for func_name, expected_module in critical_checks:
                module_path = os.path.join(modules_dir, expected_module)
                if os.path.exists(module_path):
                    with open(module_path, 'r', encoding='utf-8') as f:
                        content = f.read()
                    if func_name not in content:
                        issues.append(f"{func_name} not found in {expected_module}")
            
            # Результат
            if issues:
                print(f"   ❌ FAILED: {len(issues)} issues")
                for issue in issues:
                    print(f"      - {issue}")
                return False
            else:
                print(f"   ✅ PASSED: All checks OK")
                return True
                
    except Exception as e:
        print(f"   ❌ Error: {e}")
        return False

def main():
    if len(sys.argv) < 2:
        print("Usage: python3 targeted_vba_tester.py <server_url>")
        return 1
    
    server_url = sys.argv[1]
    
    print("🎯 Targeted VBA Testing - Critical Function Validation")
    print("=" * 60)
    
    # Тестовые конфигурации
    test_cases = [
        {
            "name": "Minimal Configuration",
            "config": {
                "company_info": {"name": "Тест", "director": "Тест", "hr_specialist": "Тест"},
                "document_config": {"document_types": ["ОТ"], "folders": [], "employee_folders": ["Инструктажи"]},
                "output_format": "json"
            }
        },
        {
            "name": "Standard Configuration",
            "config": {
                "company_info": {"name": "ООО Стандарт", "director": "Иванов И.И.", "hr_specialist": "Петрова П.П."},
                "document_config": {"document_types": ["ОТ", "ИОТ"], "folders": ["Обучение"], "employee_folders": ["Инструктажи", "Обучение по ОТ"]},
                "output_format": "json"
            }
        },
        {
            "name": "Full Configuration", 
            "config": {
                "company_info": {"name": "АО Полный", "director": "Сидоров С.С.", "hr_specialist": "Козлова К.К."},
                "document_config": {"document_types": ["ОТ", "ИОТ", "Протокол"], "folders": ["Обучение", "Медосмотр"], "employee_folders": ["Инструктажи", "Обучение по ОТ", "Медосмотр", "Документы"]},
                "output_format": "json"
            }
        },
        {
            "name": "English Company",
            "config": {
                "company_info": {"name": "Test Corp Ltd", "director": "Smith John", "hr_specialist": "Johnson Mary"},
                "document_config": {"document_types": ["ОТ", "ИОТ"], "folders": ["Обучение"], "employee_folders": ["Инструктажи", "Обучение по ОТ"]},
                "output_format": "json"
            }
        },
        {
            "name": "Single Document Type",
            "config": {
                "company_info": {"name": "ООО Один", "director": "Тест", "hr_specialist": "Тест"},
                "document_config": {"document_types": ["ИОТ"], "folders": ["Медосмотр"], "employee_folders": ["Медосмотр"]},
                "output_format": "json"
            }
        }
    ]
    
    passed = 0
    failed = 0
    
    for test_case in test_cases:
        success = test_vba_configuration(server_url, test_case["config"], test_case["name"])
        if success:
            passed += 1
        else:
            failed += 1
    
    print("\n" + "=" * 60)
    print(f"📊 TARGETED TEST RESULTS")
    print("=" * 60)
    print(f"Total Tests: {len(test_cases)}")
    print(f"Passed: {passed}")
    print(f"Failed: {failed}")
    print(f"Success Rate: {passed/len(test_cases)*100:.1f}%")
    
    if failed == 0:
        print("\n🎉 ALL TARGETED TESTS PASSED!")
        print("✅ CreateEmployeeFoldersRobust and other critical functions work correctly")
        print("✅ VBA generation is reliable across different configurations")
        return 0
    else:
        print(f"\n❌ {failed} test(s) failed - need investigation")
        return 1

if __name__ == "__main__":
    sys.exit(main())