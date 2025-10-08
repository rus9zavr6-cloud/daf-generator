#!/usr/bin/env python3
"""
VBA Functions Validator - Check for undefined functions
Tests all function calls and definitions to prevent "Sub or Function not defined" errors
"""

import requests
import json
import base64
import zipfile
import io
import re
from typing import Dict, List, Set, Tuple

def validate_vba_functions():
    """Validate all VBA function calls and definitions"""
    
    print("🔍 Validating VBA Function Definitions and Calls...")
    
    # Generate VBA code with documents
    config = {
        "client": {"name": "Test Company"},
        "documents": [
            {"name": "Safety Training", "code": "OT", "enabled": True},
            {"name": "Job Safety", "code": "IOT", "enabled": True}, 
            {"name": "Electrical Safety", "code": "EB", "enabled": True}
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
    
    # Decode and extract modules
    archive_data = base64.b64decode(data["archive"])
    modules = {}
    
    with zipfile.ZipFile(io.BytesIO(archive_data)) as zip_file:
        for file_info in zip_file.infolist():
            if file_info.filename.endswith('.bas'):
                module_name = file_info.filename.split('/')[-1]
                content = zip_file.read(file_info.filename).decode('utf-8')
                modules[module_name] = content
    
    print(f"✅ Extracted {len(modules)} VBA modules")
    
    # Analyze functions
    all_functions = {}  # function_name -> (module, visibility, type)
    all_calls = {}      # function_name -> [(module, line_num), ...]
    
    # Find all function definitions
    for module_name, content in modules.items():
        
        # Find Public/Private Sub/Function definitions
        function_pattern = r'^\s*(Public|Private)\s+(Sub|Function)\s+(\w+)\s*\('
        for match in re.finditer(function_pattern, content, re.MULTILINE | re.IGNORECASE):
            visibility = match.group(1).lower()
            func_type = match.group(2).lower() 
            func_name = match.group(3)
            all_functions[func_name] = (module_name, visibility, func_type)
    
    # Find all function calls
    for module_name, content in modules.items():
        
        # Find "Call FunctionName(" patterns
        call_pattern = r'Call\s+(\w+)\s*\('
        for match in re.finditer(call_pattern, content, re.IGNORECASE):
            func_name = match.group(1)
            line_num = content[:match.start()].count('\n') + 1
            
            if func_name not in all_calls:
                all_calls[func_name] = []
            all_calls[func_name].append((module_name, line_num))
        
        # Find direct function calls (without Call)
        direct_call_pattern = r'^\s*(\w+)\s*\('
        for match in re.finditer(direct_call_pattern, content, re.MULTILINE):
            func_name = match.group(1)
            line_num = content[:match.start()].count('\n') + 1
            
            # Skip VBA built-ins and keywords
            if func_name.lower() not in ['if', 'for', 'dim', 'set', 'with', 'end', 'next', 'else']:
                if func_name not in all_calls:
                    all_calls[func_name] = []
                all_calls[func_name].append((module_name, line_num))
    
    # Report findings
    print(f"\n📊 Analysis Results:")
    print(f"   Functions defined: {len(all_functions)}")
    print(f"   Function calls found: {len(all_calls)}")
    
    print(f"\n🔧 Defined Functions:")
    for func_name, (module, visibility, func_type) in all_functions.items():
        print(f"   {visibility.capitalize()} {func_type.capitalize()} {func_name} (in {module})")
    
    print(f"\n📞 Function Calls:")
    for func_name, calls in all_calls.items():
        print(f"   {func_name}:")
        for module, line_num in calls:
            print(f"     - Called from {module}, line {line_num}")
    
    # Check for undefined functions
    issues = []
    
    for called_func, calls in all_calls.items():
        if called_func not in all_functions:
            # Check if it's a VBA built-in
            vba_builtins = [
                'MsgBox', 'Dir', 'Format', 'Len', 'Trim', 'CStr', 'Left', 'Replace',
                'CreateObject', 'MkDir', 'Date', 'Now', 'Chr', 'Exit', 'Resume'
            ]
            
            if called_func not in vba_builtins:
                for module, line_num in calls:
                    issues.append(f"❌ UNDEFINED: {called_func} called in {module}:{line_num}")
    
    # Check for cross-module calls with wrong visibility
    for called_func, calls in all_calls.items():
        if called_func in all_functions:
            func_module, visibility, _ = all_functions[called_func]
            
            for call_module, line_num in calls:
                if call_module != func_module and visibility == 'private':
                    issues.append(f"⚠️  VISIBILITY: Private function {called_func} called from different module {call_module}:{line_num}")
    
    # Report issues
    if issues:
        print(f"\n❌ Found {len(issues)} issues:")
        for issue in issues:
            print(f"   {issue}")
        return False
    else:
        print(f"\n✅ All function calls are properly defined!")
        print(f"✅ All cross-module functions have Public visibility!")
        return True

def main():
    """Main execution"""
    
    print("=" * 70)
    print("VBA Functions Validator - Prevent 'Sub or Function not defined' Errors")
    print("=" * 70)
    
    success = validate_vba_functions()
    
    print("\n" + "=" * 70)
    if success:
        print("🎉 ALL FUNCTIONS VALIDATED SUCCESSFULLY!")
        print("✅ No 'Sub or Function not defined' errors should occur.")
        print("✅ All cross-module calls use Public functions.")
    else:
        print("❌ Function validation failed!")
        print("🔧 Please fix undefined functions or visibility issues.")
    print("=" * 70)
    
    return 0 if success else 1

if __name__ == "__main__":
    import sys
    sys.exit(main())