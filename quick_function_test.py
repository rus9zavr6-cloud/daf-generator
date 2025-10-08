#!/usr/bin/env python3
"""
Quick Function Test - Test the specific codes that cause errors
"""

import requests
import json
import base64
import zipfile
import io
import re

def test_specific_function():
    """Test specific function that was causing 'Sub or Function not defined' error"""
    
    print("🔍 Testing Specific Function: Create_SafetyTraining")
    
    # Test with the exact config that caused the original error
    config = {
        "client": {"name": "Test Company"},
        "documents": [
            {"name": "Safety Training", "code": "OT", "enabled": True}
        ],
        "output_format": "json"
    }
    
    response = requests.post(
        "http://localhost:3000/api/generate",
        json=config,
        headers={"Content-Type": "application/json"}
    )
    
    if response.status_code != 200:
        print(f"❌ Request failed: {response.status_code}")
        return False
        
    data = response.json()
    
    if not data.get("success"):
        print(f"❌ Generation failed: {data.get('error')}")
        return False
    
    # Extract modules
    archive_data = base64.b64decode(data["archive"])
    modules = {}
    
    with zipfile.ZipFile(io.BytesIO(archive_data)) as zip_file:
        for file_info in zip_file.infolist():
            if file_info.filename.endswith('.bas'):
                module_name = file_info.filename.split('/')[-1]
                content = zip_file.read(file_info.filename).decode('utf-8')
                modules[module_name] = content
    
    print(f"✅ Extracted {len(modules)} modules: {list(modules.keys())}")
    
    # Check for the specific function
    main_content = modules.get('modMain.bas', '')
    documents_content = modules.get('modDocuments.bas', '')
    
    # Find the function call in main
    call_match = re.search(r'Call\s+(Create_\w+)\s*\(emp\)', main_content, re.IGNORECASE)
    if call_match:
        called_function = call_match.group(1)
        print(f"✅ Found function call: {called_function}")
    else:
        print("❌ No Create_* function call found in main module")
        return False
    
    # Find the function definition in documents
    def_pattern = rf'Public\s+Sub\s+{re.escape(called_function)}\s*\('
    def_match = re.search(def_pattern, documents_content, re.IGNORECASE)
    if def_match:
        print(f"✅ Found function definition: {called_function}")
    else:
        print(f"❌ Function definition for {called_function} not found in modDocuments.bas")
        
        # Show what functions ARE defined
        all_defs = re.findall(r'Public\s+Sub\s+(Create_\w+)\s*\(', documents_content, re.IGNORECASE)
        print(f"   Available functions: {all_defs}")
        return False
    
    # Check that all other utility functions are Public
    utils_content = modules.get('modUtils.bas', '')
    
    required_utils = [
        'CreateEmployeeFoldersRobust', 
        'CleanFileName', 
        'LoadEmployeesRobust',
        'GetWorksheetSafely'
    ]
    
    for util_func in required_utils:
        util_pattern = rf'Public\s+(?:Sub|Function)\s+{re.escape(util_func)}\s*\('
        if re.search(util_pattern, utils_content, re.IGNORECASE):
            print(f"✅ {util_func} is Public")
        else:
            print(f"❌ {util_func} is not Public or not found")
            return False
    
    print("🎉 ALL FUNCTIONS VALIDATED SUCCESSFULLY!")
    print("✅ Function calls match definitions")
    print("✅ All cross-module functions are Public")
    print("✅ No 'Sub or Function not defined' errors should occur")
    
    return True

def main():
    success = test_specific_function()
    return 0 if success else 1

if __name__ == "__main__":
    import sys
    sys.exit(main())