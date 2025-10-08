'
' ===================================================================
' Utility Functions - English Edition
' ===================================================================

Public Function GetWorksheetSafely(sheetName As String) As Worksheet
    ' Safely get worksheet, return Nothing if not found
    On Error Resume Next
    Set GetWorksheetSafely = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
End Function

Public Function GetAvailableSheetNames() As String
    ' Get list of available sheet names
    Dim sheetList As String
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If Len(sheetList) > 0 Then sheetList = sheetList & ", "
        sheetList = sheetList & ws.Name
    Next ws
    GetAvailableSheetNames = sheetList
End Function

Public Function LoadEmployeesRobust(ws As Worksheet) As Collection
    ' Load employee data with comprehensive error handling
    Set LoadEmployeesRobust = New Collection
    
    On Error Resume Next
    
    Dim row As Long
    For row = 3 To 30
        ' Check if row has any data
        If Len(Trim(CStr(ws.Cells(row, "B").Value))) > 0 Then
            Dim emp As Object
            Set emp = CreateObject("Scripting.Dictionary")
            
            ' Load employee data safely
            emp("ROW") = row
            emp("FIO") = Trim(CStr(ws.Cells(row, "B").Value))
            emp("POSITION") = Trim(CStr(ws.Cells(row, "C").Value))
            emp("DEPARTMENT") = Trim(CStr(ws.Cells(row, "D").Value))
            emp("HIRE_DATE") = ws.Cells(row, "E").Value
            emp("FLAG") = ws.Cells(row, "A").Value
            
            LoadEmployeesRobust.Add emp
        End If
    Next row
    
    On Error GoTo 0
End Function

Public Function CleanFileName(fileName As String) As String
    ' Clean filename for Windows compatibility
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

Public Sub CreateEmployeeFoldersRobust(emp As Object)
    ' Create folder structure with error handling
    On Error Resume Next
    
    Dim basePath As String
    basePath = GetConfigValue("EMPLOYEES_PATH")
    
    Dim employeeName As String
    employeeName = CleanFileName(emp("FIO"))
    
    ' Create main employee folder
    Dim employeeFolder As String
    employeeFolder = basePath & "\\" & employeeName
    CreateFolderIfNotExists employeeFolder
    
    ' Create subfolders
    CreateFolderIfNotExists employeeFolder & "\\Documents"
    CreateFolderIfNotExists employeeFolder & "\\Training"
    CreateFolderIfNotExists employeeFolder & "\\Medical"
    
    On Error GoTo 0
End Sub

Public Sub CreateFolderIfNotExists(folderPath As String)
    ' Create folder with error handling
    On Error Resume Next
    If Dir(folderPath, vbDirectory) = "" Then
        MkDir folderPath
        If Err.Number <> 0 Then
            g_errorLog = g_errorLog & "Failed to create folder: " & folderPath & vbCrLf
        End If
    End If
    On Error GoTo 0
End Sub

Public Sub ShowProcessingSummary()
    ' Show comprehensive processing summary
    Dim summary As String
    summary = "Processing completed!" & vbCrLf & vbCrLf
    summary = summary & "Successfully processed: " & g_processedCount & " employees" & vbCrLf
    
    If g_errorCount > 0 Then
        summary = summary & "Errors encountered: " & g_errorCount & vbCrLf & vbCrLf
        summary = summary & "Error details:" & vbCrLf & g_errorLog
        MsgBox summary, vbExclamation, "Processing Complete (with errors)"
    Else
        summary = summary & "No errors encountered!"
        MsgBox summary, vbInformation, "Processing Complete"
    End If
End Sub