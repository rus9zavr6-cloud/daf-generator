#!/usr/bin/env python3
"""
Diagnostic VBA Generator - Create VBA code with detailed debugging
"""

import requests
import json

def generate_diagnostic_vba():
    """Generate VBA with enhanced debugging to find the actual problem"""
    
    print("🔍 Generating Diagnostic VBA Code...")
    
    # Configuration with debugging enabled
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
    
    # Create enhanced diagnostic VBA
    diagnostic_vba = """
'
' ===================================================================
' DIAGNOSTIC VBA - Enhanced Debugging Version
' ===================================================================
'
Option Explicit

' Global debugging variables
Dim g_debugLog As String
Dim g_processedCount As Long
Dim g_errorCount As Long

Public Sub DiagnosticCreateDocuments()
    ' Enhanced diagnostic version of CreateDocuments
    
    ' Initialize debugging
    g_debugLog = "=== DIAGNOSTIC START ===" & vbCrLf
    g_processedCount = 0
    g_errorCount = 0
    
    On Error GoTo ErrorHandler
    Application.ScreenUpdating = False
    
    g_debugLog = g_debugLog & "Step 1: Checking worksheet..." & vbCrLf
    
    ' Check if Employees worksheet exists
    Dim ws As Worksheet
    Set ws = GetWorksheetSafely("Employees")
    If ws Is Nothing Then
        ' Try Russian name as fallback
        Set ws = GetWorksheetSafely("Сотрудники")
        If ws Is Nothing Then
            g_debugLog = g_debugLog & "ERROR: No 'Employees' or 'Сотрудники' sheet found!" & vbCrLf
            g_debugLog = g_debugLog & "Available sheets: " & GetAvailableSheetNames() & vbCrLf
            GoTo ShowDebugResults
        Else
            g_debugLog = g_debugLog & "Found Russian sheet: Сотрудники" & vbCrLf
        End If
    Else
        g_debugLog = g_debugLog & "Found English sheet: Employees" & vbCrLf
    End If
    
    g_debugLog = g_debugLog & "Step 2: Analyzing worksheet data..." & vbCrLf
    
    ' Check worksheet structure
    g_debugLog = g_debugLog & "Sheet name: " & ws.Name & vbCrLf
    g_debugLog = g_debugLog & "Used range: " & ws.UsedRange.Address & vbCrLf
    
    ' Check first few rows
    Dim row As Long
    For row = 1 To 10
        Dim cellValue As String
        cellValue = Trim(CStr(ws.Cells(row, "B").Value))
        If Len(cellValue) > 0 Then
            g_debugLog = g_debugLog & "Row " & row & " Col B: '" & cellValue & "'" & vbCrLf
        End If
    Next row
    
    g_debugLog = g_debugLog & "Step 3: Loading employees..." & vbCrLf
    
    ' Load employees with detailed logging
    Dim employees As Collection
    Set employees = LoadEmployeesRobustDiagnostic(ws)
    
    g_debugLog = g_debugLog & "Employees loaded: " & employees.Count & vbCrLf
    
    If employees.Count = 0 Then
        g_debugLog = g_debugLog & "ERROR: No employees found in data rows 3-30!" & vbCrLf
        GoTo ShowDebugResults
    End If
    
    g_debugLog = g_debugLog & "Step 4: Processing employees..." & vbCrLf
    
    ' Process each employee with debugging
    Dim emp As Object
    Dim empIndex As Long
    empIndex = 1
    
    For Each emp In employees
        g_debugLog = g_debugLog & "Employee " & empIndex & ": " & emp("FIO") & vbCrLf
        
        ' Check folder creation
        g_debugLog = g_debugLog & "  Creating folders..." & vbCrLf
        Call CreateEmployeeFoldersRobustDiagnostic(emp)
        
        ' Check document creation
        g_debugLog = g_debugLog & "  Creating documents..." & vbCrLf
        Call Create_SafetyTrainingDiagnostic(emp)
        
        g_processedCount = g_processedCount + 1
        empIndex = empIndex + 1
    Next emp
    
ShowDebugResults:
    Application.ScreenUpdating = True
    
    ' Show detailed debug information
    g_debugLog = g_debugLog & "=== DIAGNOSTIC END ===" & vbCrLf
    g_debugLog = g_debugLog & "Processed: " & g_processedCount & " employees" & vbCrLf
    g_debugLog = g_debugLog & "Errors: " & g_errorCount & vbCrLf
    
    ' Display in message box (split if too long)
    Dim debugLen As Long
    debugLen = Len(g_debugLog)
    
    If debugLen > 1000 Then
        MsgBox Left(g_debugLog, 1000) & vbCrLf & vbCrLf & "... (output truncated, see full log)", _
               vbInformation, "Diagnostic Results (Part 1)"
        MsgBox Right(g_debugLog, debugLen - 1000), vbInformation, "Diagnostic Results (Part 2)"
    Else
        MsgBox g_debugLog, vbInformation, "Diagnostic Results"
    End If
    
    Exit Sub
    
ErrorHandler:
    Application.ScreenUpdating = True
    g_debugLog = g_debugLog & "CRITICAL ERROR: " & Err.Description & vbCrLf
    MsgBox "Critical Error: " & Err.Description & vbCrLf & vbCrLf & g_debugLog, _
           vbCritical, "Diagnostic Error"
End Sub

Public Function LoadEmployeesRobustDiagnostic(ws As Worksheet) As Collection
    ' Enhanced employee loading with detailed logging
    Set LoadEmployeesRobustDiagnostic = New Collection
    
    On Error Resume Next
    
    Dim row As Long
    Dim foundEmployees As Long
    foundEmployees = 0
    
    For row = 3 To 30
        ' Check if row has any data in column B (FIO)
        Dim fioValue As String
        fioValue = Trim(CStr(ws.Cells(row, "B").Value))
        
        If Len(fioValue) > 0 Then
            Dim emp As Object
            Set emp = CreateObject("Scripting.Dictionary")
            
            ' Load employee data with logging
            emp("ROW") = row
            emp("FIO") = fioValue
            emp("POSITION") = Trim(CStr(ws.Cells(row, "C").Value))
            emp("DEPARTMENT") = Trim(CStr(ws.Cells(row, "D").Value))
            emp("HIRE_DATE") = ws.Cells(row, "E").Value
            emp("FLAG") = ws.Cells(row, "A").Value
            
            LoadEmployeesRobustDiagnostic.Add emp
            foundEmployees = foundEmployees + 1
            
            g_debugLog = g_debugLog & "  Found: " & fioValue & " (" & emp("POSITION") & ")" & vbCrLf
        End If
    Next row
    
    g_debugLog = g_debugLog & "Total employees found: " & foundEmployees & vbCrLf
    
    On Error GoTo 0
End Function

Public Sub CreateEmployeeFoldersRobustDiagnostic(emp As Object)
    ' Enhanced folder creation with detailed logging
    On Error Resume Next
    
    Dim basePath As String
    basePath = "C:\\Employees"  ' Default path
    
    g_debugLog = g_debugLog & "    Base path: " & basePath & vbCrLf
    
    Dim employeeName As String
    employeeName = CleanFileName(emp("FIO"))
    
    g_debugLog = g_debugLog & "    Clean name: " & employeeName & vbCrLf
    
    ' Create main employee folder
    Dim employeeFolder As String
    employeeFolder = basePath & "\\" & employeeName
    
    g_debugLog = g_debugLog & "    Creating: " & employeeFolder & vbCrLf
    
    ' Try to create folder
    If Dir(employeeFolder, vbDirectory) = "" Then
        MkDir employeeFolder
        If Err.Number <> 0 Then
            g_debugLog = g_debugLog & "    ERROR creating folder: " & Err.Description & vbCrLf
            g_errorCount = g_errorCount + 1
        Else
            g_debugLog = g_debugLog & "    Folder created successfully!" & vbCrLf
        End If
    Else
        g_debugLog = g_debugLog & "    Folder already exists" & vbCrLf
    End If
    
    On Error GoTo 0
End Sub

Public Sub Create_SafetyTrainingDiagnostic(emp As Object)
    ' Enhanced document creation with detailed logging
    On Error Resume Next
    
    g_debugLog = g_debugLog & "    Creating Safety Training document..." & vbCrLf
    
    ' Check template path
    Dim templatePath As String
    templatePath = "C:\\Templates\\SafetyTraining.docx"
    
    g_debugLog = g_debugLog & "    Template: " & templatePath & vbCrLf
    
    If Dir(templatePath) = "" Then
        g_debugLog = g_debugLog & "    WARNING: Template not found!" & vbCrLf
        
        ' Try alternative paths
        templatePath = "C:\\Templates\\OT.docx"
        g_debugLog = g_debugLog & "    Trying: " & templatePath & vbCrLf
        
        If Dir(templatePath) = "" Then
            g_debugLog = g_debugLog & "    ERROR: No template found!" & vbCrLf
            g_errorCount = g_errorCount + 1
            Exit Sub
        End If
    End If
    
    g_debugLog = g_debugLog & "    Template found, creating Word document..." & vbCrLf
    
    ' Try to create Word application
    Dim wordApp As Object
    Set wordApp = CreateObject("Word.Application")
    
    If wordApp Is Nothing Then
        g_debugLog = g_debugLog & "    ERROR: Cannot create Word application!" & vbCrLf
        g_errorCount = g_errorCount + 1
        Exit Sub
    End If
    
    g_debugLog = g_debugLog & "    Word application created successfully!" & vbCrLf
    
    ' Close Word (just testing)
    wordApp.Quit
    Set wordApp = Nothing
    
    g_debugLog = g_debugLog & "    Document creation test completed!" & vbCrLf
    
    On Error GoTo 0
End Sub

' Standard utility functions
Public Function GetWorksheetSafely(sheetName As String) As Worksheet
    On Error Resume Next
    Set GetWorksheetSafely = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
End Function

Public Function GetAvailableSheetNames() As String
    Dim sheetList As String
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If Len(sheetList) > 0 Then sheetList = sheetList & ", "
        sheetList = sheetList & ws.Name
    Next ws
    GetAvailableSheetNames = sheetList
End Function

Public Function CleanFileName(fileName As String) As String
    If Len(Trim(fileName)) = 0 Then
        CleanFileName = "Employee_" & Format(Now, "yyyymmdd")
        Exit Function
    End If
    
    Dim result As String
    result = Trim(fileName)
    
    ' Replace invalid characters
    result = Replace(result, "\\", "_")
    result = Replace(result, "/", "_")
    result = Replace(result, ":", "_")
    result = Replace(result, "*", "_")
    result = Replace(result, "?", "_")
    result = Replace(result, Chr(34), "_")
    result = Replace(result, "<", "_")
    result = Replace(result, ">", "_")
    result = Replace(result, "|", "_")
    
    If Len(result) > 50 Then result = Left(result, 50)
    If Len(result) = 0 Then result = "Employee"
    
    CleanFileName = result
End Function
"""
    
    # Save to file
    with open('/home/user/webapp/DIAGNOSTIC_VBA_CODE.bas', 'w', encoding='utf-8') as f:
        f.write(diagnostic_vba)
    
    print("✅ Diagnostic VBA code generated!")
    print("📄 Saved to: DIAGNOSTIC_VBA_CODE.bas")
    print("\n📋 Инструкции:")
    print("1. Скопируйте код из файла DIAGNOSTIC_VBA_CODE.bas")
    print("2. Вставьте в новый модуль в Excel VBA (Alt+F11)")
    print("3. Запустите макрос: DiagnosticCreateDocuments")
    print("4. Получите детальную диагностику проблемы")
    
    return True

def main():
    return generate_diagnostic_vba()

if __name__ == "__main__":
    import sys
    success = main()
    sys.exit(0 if success else 1)