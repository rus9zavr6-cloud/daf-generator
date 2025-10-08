'
' ===================================================================
' Document Automation Framework (DAF) v3.0 - English Edition
' Professional VBA Code Generator - No Encoding Issues
' ===================================================================
' Client: ООО "ГТК-ДВ"
' Generated: 10/8/2025, 12:24:19 PM
' ===================================================================
'
' FEATURES:
' - Robust error handling for missing files and columns
' - Works with missing worksheets gracefully
' - Comprehensive logging and user feedback
' - Safe column access with fallback values
' - Multiple template location support
'
' INSTALLATION:
' 1. Open Excel file with employee data
' 2. Press Alt+F11 to open VBA editor
' 3. Import all .bas files from Modules folder
' 4. Save as .xlsm file
' 5. Run CreateDocuments macro
'
' ===================================================================

'
' ===================================================================
' Main Module - Document Creation System (English Edition)
' ===================================================================

Option Explicit

' Global error tracking variables
Dim g_errorLog As String
Dim g_processedCount As Long
Dim g_errorCount As Long

' === PUBLIC MACROS ===

Public Sub CreateDocuments()
    ' Main macro for document generation with robust error handling
    ' Processes employees from "Employees" sheet (rows 3-7)
    
    ' Initialize error tracking
    g_errorLog = ""
    g_processedCount = 0
    g_errorCount = 0
    
    On Error GoTo ErrorHandler
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    ' Check if input worksheet exists
    Dim ws As Worksheet
    Set ws = GetWorksheetSafely("Employees")
    If ws Is Nothing Then
        MsgBox "Worksheet 'Employees' not found!" & vbCrLf & _
               "Available sheets: " & GetAvailableSheetNames(), _
               vbExclamation, "Sheet Not Found"
        Exit Sub
    End If
    
    ' Load employees with error handling
    Dim employees As Collection
    Set employees = LoadEmployeesRobust(ws)
    
    If employees.Count = 0 Then
        MsgBox "No employee data found in 'Employees' sheet!" & vbCrLf & _
               "Please check rows 3-7 for employee data.", _
               vbExclamation, "No Data Found"
        Exit Sub
    End If
    
    ' Process each employee
    Dim emp As Variant
    For Each emp In employees
        ' Create employee folders with error handling
        Call CreateEmployeeFoldersRobust(emp)
        
        Call Create_SafetyTraining(emp)
        Call Create__SafetyTraining(emp)
        Call Create_____________________(emp)
        Call Create_ElectricalSafety(emp)
        
        g_processedCount = g_processedCount + 1
    Next emp
    
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    ' Show completion summary
    Call ShowProcessingSummary
    
    Exit Sub
    
ErrorHandler:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    g_errorCount = g_errorCount + 1
    g_errorLog = g_errorLog & "Main Error: " & Err.Description & vbCrLf
    MsgBox "Critical Error in main process:" & vbCrLf & Err.Description, _
           vbCritical, "Processing Error"
End Sub

' === ALTERNATIVE MACRO NAMES ===

Public Sub Generate()
    ' Alternative name for CreateDocuments
    Call CreateDocuments
End Sub

Public Sub ProcessEmployees()
    ' Alternative name for CreateDocuments
    Call CreateDocuments
End Sub