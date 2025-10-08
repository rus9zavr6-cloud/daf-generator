#!/usr/bin/env python3
"""
Document Functions Tester - Specific test for Create_* functions
Tests that document functions are properly generated and callable
"""

import requests
import json
import base64
import zipfile
import io
import re

def test_document_functions():
    """Test that Create_* document functions are properly generated"""
    
    print("🔍 Testing Document Function Generation...")
    
    # Test different document configurations
    test_configs = [
        {
            "name": "Latin Codes Test", 
            "config": {
                "client": {"name": "Test Company"},
                "documents": [
                    {"name": "Safety Training", "code": "OT", "enabled": True},
                    {"name": "Job Safety", "code": "IOT", "enabled": True}, 
                    {"name": "Electrical Safety", "code": "EB", "enabled": True}
                ],
                "output_format": "json"
            },
            "expected": ["Create_SafetyTraining", "Create_JobSafety", "Create_ElectricalSafety"]
        },
        {
            "name": "Russian Codes Test",
            "config": {
                "client": {"name": "Test Company"},
                "documents": [
                    {"name": "Охрана труда", "code": "ОТ", "enabled": True},
                    {"name": "Инструкция", "code": "ИОТ", "enabled": True}
                ],
                "output_format": "json"
            },
            "expected": ["Create_SafetyTraining", "Create_JobSafety"]
        },
        {
            "name": "Mixed Codes Test",
            "config": {
                "client": {"name": "Test Company"},
                "documents": [
                    {"name": "Protocol", "code": "Protocol_EB", "enabled": True},
                    {"name": "Medical Check", "code": "Medical", "enabled": True}
                ],
                "output_format": "json"
            },
            "expected": ["Create_Protocol_ElectricalSafety", "Create_Medical"]
        }
    ]
    
    all_success = True
    
    for test_case in test_configs:
        print(f"\n📋 Testing: {test_case['name']}")
        
        # Generate VBA
        response = requests.post(
            "http://localhost:3000/api/generate",
            json=test_case["config"],
            headers={"Content-Type": "application/json"}
        )
        
        if response.status_code != 200:
            print(f"   ❌ Request failed: {response.status_code}")
            all_success = False
            continue
            
        data = response.json()
        
        if not data.get("success"):
            print(f"   ❌ Generation failed: {data.get('error')}")
            all_success = False
            continue
        
        # Extract modules
        archive_data = base64.b64decode(data["archive"])
        modules = {}
        
        with zipfile.ZipFile(io.BytesIO(archive_data)) as zip_file:
            for file_info in zip_file.infolist():
                if file_info.filename.endswith('.bas'):
                    module_name = file_info.filename.split('/')[-1]
                    content = zip_file.read(file_info.filename).decode('utf-8')
                    modules[module_name] = content
        
        # Find function definitions and calls
        found_definitions = set()
        found_calls = set()
        
        for module_name, content in modules.items():
            
            # Find Create_* function definitions  
            def_pattern = r'Public\s+Sub\s+(Create_\w+)\s*\('
            for match in re.finditer(def_pattern, content, re.IGNORECASE):
                found_definitions.add(match.group(1))
            
            # Find Create_* function calls
            call_pattern = r'Call\s+(Create_\w+)\s*\('  
            for match in re.finditer(call_pattern, content, re.IGNORECASE):
                found_calls.add(match.group(1))
        
        # Check results
        success = True
        
        print(f"   📄 Generated functions: {sorted(found_definitions)}")
        print(f"   📞 Called functions: {sorted(found_calls)}")
        print(f"   🎯 Expected functions: {test_case['expected']}")
        
        # Verify all expected functions are defined
        for expected_func in test_case["expected"]:
            if expected_func not in found_definitions:
                print(f"   ❌ Missing definition: {expected_func}")
                success = False
        
        # Verify all called functions are defined
        for called_func in found_calls:
            if called_func not in found_definitions:
                print(f"   ❌ Undefined call: {called_func}")
                success = False
        
        # Verify calls match expected functions (at least some)
        if not any(expected in found_calls for expected in test_case["expected"]):
            print(f"   ❌ No expected functions are being called")
            success = False
        
        if success:
            print(f"   ✅ {test_case['name']} PASSED")
        else:
            print(f"   ❌ {test_case['name']} FAILED") 
            all_success = False
    
    return all_success

def main():
    """Main execution"""
    
    print("=" * 70)
    print("Document Functions Tester - Create_* Functions Validation")
    print("=" * 70)
    
    success = test_document_functions()
    
    print("\n" + "=" * 70)
    if success:
        print("🎉 ALL DOCUMENT FUNCTIONS TESTS PASSED!")
        print("✅ All Create_* functions are properly defined and callable.")
        print("✅ No 'Sub or Function not defined' errors should occur.")
    else:
        print("❌ Document functions tests failed!")
        print("🔧 Please check function name mapping and generation.")
    print("=" * 70)
    
    return 0 if success else 1

if __name__ == "__main__":
    import sys
    sys.exit(main())