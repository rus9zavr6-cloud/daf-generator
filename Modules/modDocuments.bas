'

' ===================================================================

' Document Processing Module - English Edition

' ===================================================================



Private Sub Create_SafetyTraining(emp As Object)
    ' Create document: Охрана труда
    
    On Error Resume Next
    
    ' Check if employee has required data
    If Len(Trim(emp("FIO"))) = 0 Then
        g_errorLog = g_errorLog & "Skipping employee with empty name" & vbCrLf
        Exit Sub
    End If
    
    ' Try multiple template locations
    Dim templatePath As String
    Dim templateFound As Boolean
    templateFound = False
    
    ' Primary template location
    templatePath = GetConfigValue("TEMPLATES_PATH") & "\\SafetyTraining.docx"
    If Dir(templatePath) <> "" Then templateFound = True
    
    ' Try alternative template names
    If Not templateFound Then
        templatePath = GetConfigValue("TEMPLATES_PATH") & "\\Охрана труда.docx"
        If Dir(templatePath) <> "" Then templateFound = True
    End If
    
    ' Try backup location
    If Not templateFound Then
        templatePath = GetConfigValue("BACKUP_PATH") & "\\SafetyTraining.docx"
        If Dir(templatePath) <> "" Then templateFound = True
    End If
    
    ' Skip if no template found
    If Not templateFound Then
        g_errorLog = g_errorLog & "Template not found for Охрана труда: " & emp("FIO") & vbCrLf
        g_errorCount = g_errorCount + 1
        Exit Sub
    End If
    
    ' Create Word document
    Call ProcessWordDocument(templatePath, emp, "SafetyTraining")
    
    On Error GoTo 0
End Sub

Private Sub Create__SafetyTraining(emp As Object)
    ' Create document: Инструкция по охране труда
    
    On Error Resume Next
    
    ' Check if employee has required data
    If Len(Trim(emp("FIO"))) = 0 Then
        g_errorLog = g_errorLog & "Skipping employee with empty name" & vbCrLf
        Exit Sub
    End If
    
    ' Try multiple template locations
    Dim templatePath As String
    Dim templateFound As Boolean
    templateFound = False
    
    ' Primary template location
    templatePath = GetConfigValue("TEMPLATES_PATH") & "\\_SafetyTraining.docx"
    If Dir(templatePath) <> "" Then templateFound = True
    
    ' Try alternative template names
    If Not templateFound Then
        templatePath = GetConfigValue("TEMPLATES_PATH") & "\\Инструкция по охране труда.docx"
        If Dir(templatePath) <> "" Then templateFound = True
    End If
    
    ' Try backup location
    If Not templateFound Then
        templatePath = GetConfigValue("BACKUP_PATH") & "\\_SafetyTraining.docx"
        If Dir(templatePath) <> "" Then templateFound = True
    End If
    
    ' Skip if no template found
    If Not templateFound Then
        g_errorLog = g_errorLog & "Template not found for Инструкция по охране труда: " & emp("FIO") & vbCrLf
        g_errorCount = g_errorCount + 1
        Exit Sub
    End If
    
    ' Create Word document
    Call ProcessWordDocument(templatePath, emp, "_SafetyTraining")
    
    On Error GoTo 0
End Sub

Private Sub Create_____________________(emp As Object)
    ' Create document: Первичный инструктаж по ОТ
    
    On Error Resume Next
    
    ' Check if employee has required data
    If Len(Trim(emp("FIO"))) = 0 Then
        g_errorLog = g_errorLog & "Skipping employee with empty name" & vbCrLf
        Exit Sub
    End If
    
    ' Try multiple template locations
    Dim templatePath As String
    Dim templateFound As Boolean
    templateFound = False
    
    ' Primary template location
    templatePath = GetConfigValue("TEMPLATES_PATH") & "\\____________________.docx"
    If Dir(templatePath) <> "" Then templateFound = True
    
    ' Try alternative template names
    If Not templateFound Then
        templatePath = GetConfigValue("TEMPLATES_PATH") & "\\Первичный инструктаж по ОТ.docx"
        If Dir(templatePath) <> "" Then templateFound = True
    End If
    
    ' Try backup location
    If Not templateFound Then
        templatePath = GetConfigValue("BACKUP_PATH") & "\\____________________.docx"
        If Dir(templatePath) <> "" Then templateFound = True
    End If
    
    ' Skip if no template found
    If Not templateFound Then
        g_errorLog = g_errorLog & "Template not found for Первичный инструктаж по ОТ: " & emp("FIO") & vbCrLf
        g_errorCount = g_errorCount + 1
        Exit Sub
    End If
    
    ' Create Word document
    Call ProcessWordDocument(templatePath, emp, "____________________")
    
    On Error GoTo 0
End Sub

Private Sub Create_ElectricalSafety(emp As Object)
    ' Create document: Электробезопасность
    
    On Error Resume Next
    
    ' Check if employee has required data
    If Len(Trim(emp("FIO"))) = 0 Then
        g_errorLog = g_errorLog & "Skipping employee with empty name" & vbCrLf
        Exit Sub
    End If
    
    ' Try multiple template locations
    Dim templatePath As String
    Dim templateFound As Boolean
    templateFound = False
    
    ' Primary template location
    templatePath = GetConfigValue("TEMPLATES_PATH") & "\\ElectricalSafety.docx"
    If Dir(templatePath) <> "" Then templateFound = True
    
    ' Try alternative template names
    If Not templateFound Then
        templatePath = GetConfigValue("TEMPLATES_PATH") & "\\Электробезопасность.docx"
        If Dir(templatePath) <> "" Then templateFound = True
    End If
    
    ' Try backup location
    If Not templateFound Then
        templatePath = GetConfigValue("BACKUP_PATH") & "\\ElectricalSafety.docx"
        If Dir(templatePath) <> "" Then templateFound = True
    End If
    
    ' Skip if no template found
    If Not templateFound Then
        g_errorLog = g_errorLog & "Template not found for Электробезопасность: " & emp("FIO") & vbCrLf
        g_errorCount = g_errorCount + 1
        Exit Sub
    End If
    
    ' Create Word document
    Call ProcessWordDocument(templatePath, emp, "ElectricalSafety")
    
    On Error GoTo 0
End Sub

'
' ===================================================================
' Word Document Processing - English Edition
' ===================================================================

Private Sub ProcessWordDocument(templatePath As String, emp As Object, docType As String)
    ' Process Word document with robust error handling
    
    On Error Resume Next
    
    ' Create Word application
    Dim wordApp As Object
    Set wordApp = CreateObject("Word.Application")
    
    If wordApp Is Nothing Then
        g_errorLog = g_errorLog & "Failed to create Word application" & vbCrLf
        g_errorCount = g_errorCount + 1
        Exit Sub
    End If
    
    wordApp.Visible = False
    wordApp.DisplayAlerts = False
    
    ' Open template
    Dim doc As Object
    Set doc = wordApp.Documents.Open(templatePath)
    
    If doc Is Nothing Then
        g_errorLog = g_errorLog & "Failed to open template: " & templatePath & vbCrLf
        g_errorCount = g_errorCount + 1
        wordApp.Quit
        Exit Sub
    End If
    
    ' Replace placeholders
    Call ReplaceDocumentPlaceholders(doc, emp)
    
    ' Save document
    Dim outputPath As String
    outputPath = GetConfigValue("EMPLOYEES_PATH") & "\\" & _
                 CleanFileName(emp("FIO")) & "\\Documents\\" & _
                 docType & "_" & CleanFileName(emp("FIO")) & "_" & _
                 Format(Now, "yyyymmdd") & ".docx"
    
    ' Ensure output folder exists
    Dim outputFolder As String
    outputFolder = GetConfigValue("EMPLOYEES_PATH") & "\\" & _
                   CleanFileName(emp("FIO")) & "\\Documents"
    CreateFolderIfNotExists outputFolder
    
    doc.SaveAs2 outputPath
    
    If Err.Number <> 0 Then
        g_errorLog = g_errorLog & "Failed to save " & docType & " for " & emp("FIO") & vbCrLf
        g_errorCount = g_errorCount + 1
    End If
    
    ' Cleanup
    doc.Close
    wordApp.Quit
    Set doc = Nothing
    Set wordApp = Nothing
    
    On Error GoTo 0
End Sub

Private Sub ReplaceDocumentPlaceholders(doc As Object, emp As Object)
    ' Replace placeholders with employee data
    
    On Error Resume Next
    
    ' Define placeholder mappings
    Dim placeholders As Object
    Set placeholders = CreateObject("Scripting.Dictionary")
    
    ' Add employee data with safe fallbacks
    placeholders("{{FIO}}") = GetSafeValue(emp, "FIO", "[Name Not Specified]")
    placeholders("{{POSITION}}") = GetSafeValue(emp, "POSITION", "[Position Not Specified]")
    placeholders("{{DEPARTMENT}}") = GetSafeValue(emp, "DEPARTMENT", "[Department Not Specified]")
    placeholders("{{HIRE_DATE}}") = GetSafeValue(emp, "HIRE_DATE", Format(Date, "dd.mm.yyyy"))
    placeholders("{{TODAY}}") = Format(Date, "dd.mm.yyyy")
    placeholders("{{CLIENT_NAME}}") = GetConfigValue("CLIENT_NAME")
    
    ' Perform replacements
    Dim placeholder As Variant
    For Each placeholder In placeholders.Keys
        ' Replace in main document
        With doc.Range.Find
            .Text = placeholder
            .Replacement.Text = placeholders(placeholder)
            .Execute Replace:=2
        End With
    Next placeholder
    
    On Error GoTo 0
End Sub

Private Function GetSafeValue(emp As Object, key As String, fallback As String) As String
    ' Safely get employee value with fallback
    On Error Resume Next
    If emp.Exists(key) Then
        Dim value As String
        value = Trim(CStr(emp(key)))
        If Len(value) > 0 Then
            GetSafeValue = value
        Else
            GetSafeValue = fallback
        End If
    Else
        GetSafeValue = fallback
    End If
    On Error GoTo 0
End Function