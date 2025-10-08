#!/usr/bin/env python3
"""
Check Parameter Type Fix in Generated VBA
"""

import requests
import json
import base64
import zipfile
import io
import re

def test_parameter_fix():
    """Check the parameter type fix in generated VBA"""
    
    print("🔍 Checking Parameter Type Fix in Generated VBA...")
    
    # Generate VBA code
    config = {
        "client": {"name": "Test Company"},
        "documents": [{"name": "Test Doc", "code": "OT", "enabled": True}],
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
        
    # Decode the ZIP archive
    archive_data = base64.b64decode(data["archive"])
    
    # Extract VBA modules from ZIP
    with zipfile.ZipFile(io.BytesIO(archive_data)) as zip_file:
        
        # Read modMain.bas
        try:
            main_content = zip_file.read("Modules/modMain.bas").decode('utf-8')
            utils_content = zip_file.read("Modules/modUtils.bas").decode('utf-8')
            
            print("✅ Successfully extracted VBA modules")
            
        except Exception as e:
            print(f"❌ Failed to extract modules: {e}")
            return False
    
    # Check parameter types
    print("\n🔍 Analyzing Parameter Types...")
    
    # Check main module variable declaration
    main_var_match = re.search(r'Dim\s+(emp)\s+As\s+(\w+)', main_content, re.IGNORECASE)
    if main_var_match:
        var_name = main_var_match.group(1)
        var_type = main_var_match.group(2)
        print(f"✅ Main module variable: Dim {var_name} As {var_type}")
    else:
        print("❌ Could not find 'emp' variable declaration in main module")
        return False
    
    # Check function definition in utils module
    func_def_match = re.search(r'Public\s+Sub\s+CreateEmployeeFoldersRobust\s*\(\s*(\w+)\s+As\s+(\w+)\s*\)', utils_content, re.IGNORECASE)
    if func_def_match:
        param_name = func_def_match.group(1)
        param_type = func_def_match.group(2)
        print(f"✅ Function parameter: {param_name} As {param_type}")
    else:
        print("❌ Could not find CreateEmployeeFoldersRobust function definition")
        return False
    
    # Check function call in main module
    func_call_match = re.search(r'Call\s+CreateEmployeeFoldersRobust\s*\(\s*(\w+)\s*\)', main_content, re.IGNORECASE)
    if func_call_match:
        call_param = func_call_match.group(1)
        print(f"✅ Function call: Call CreateEmployeeFoldersRobust({call_param})")
    else:
        print("❌ Could not find CreateEmployeeFoldersRobust function call")
        return False
    
    # Verify types match
    if var_type == param_type:
        print(f"\n🎉 SUCCESS! Parameter types match!")
        print(f"   Variable type: {var_type}")
        print(f"   Function parameter type: {param_type}")
        print(f"   This should fix the 'ByRef argument type mismatch' error!")
        return True
    else:
        print(f"\n❌ MISMATCH! Parameter types still don't match:")
        print(f"   Variable type: {var_type}")
        print(f"   Function parameter type: {param_type}")
        return False

def main():
    """Main execution"""
    
    print("=" * 60)
    print("VBA Parameter Type Fix Verification")
    print("=" * 60)
    
    success = test_parameter_fix()
    
    print("\n" + "=" * 60)
    if success:
        print("✅ PARAMETER TYPE FIX VERIFIED!")
        print("🎯 The ByRef argument type mismatch error should now be resolved.")
        print("📝 You can now use the generated VBA code in Excel without the runtime error.")
    else:
        print("❌ Parameter type fix verification failed.")
        print("🔧 Additional corrections may be needed.")
    print("=" * 60)
    
    return 0 if success else 1

if __name__ == "__main__":
    import sys
    sys.exit(main())