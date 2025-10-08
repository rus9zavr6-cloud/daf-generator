// English VBA Generator - No encoding issues!
// All function names, comments and strings in English

import { normalizeEnhancedConfig } from './configNormalizer'

export function generateEnglishVBA(config: any): Record<string, string> {
  config = normalizeEnhancedConfig(config)

  const clientName = config.client?.name || 'Client'
  
  // Return properly structured modules
  const modules: Record<string, string> = {}
  
  // Main module (English only)
  modules['modMain.bas'] = [
    generateEnglishHeader(clientName),
    generateEnglishMainModule(config)
  ].join('\n\n')
  
  // Configuration module (English only) 
  modules['modConfig.bas'] = generateEnglishConfigModule(config)
  
  // Utility functions (English only)
  modules['modUtils.bas'] = generateEnglishUtilityFunctions()
  
  // Document creation functions (English only)
  const enabledDocs = config.documents?.filter((doc: any) => doc.enabled !== false) || []
  const documentFunctions = enabledDocs.map((doc: any) => 
    generateEnglishDocumentFunction(doc, config)
  )
  
  // Word processing functions go to modDocuments
  modules['modDocuments.bas'] = [
    "'",
    "' ===================================================================",
    "' Document Processing Module - English Edition", 
    "' ===================================================================",
    "",
    ...documentFunctions,
    generateEnglishPlaceholderCode()
  ].join('\n\n')
  
  return modules
}

function generateEnglishHeader(clientName: string): string {
  return [
    "'",
    "' ===================================================================",
    "' Document Automation Framework (DAF) v3.0 - English Edition", 
    "' Professional VBA Code Generator - No Encoding Issues",
    "' ===================================================================",
    `' Client: ${clientName}`,
    `' Generated: ${new Date().toLocaleString('en-US')}`,
    "' ===================================================================",
    "'",
    "' FEATURES:",
    "' - Robust error handling for missing files and columns",
    "' - Works with missing worksheets gracefully",
    "' - Comprehensive logging and user feedback",
    "' - Safe column access with fallback values",
    "' - Multiple template location support",
    "'",
    "' INSTALLATION:",
    "' 1. Open Excel file with employee data",
    "' 2. Press Alt+F11 to open VBA editor",
    "' 3. Import all .bas files from Modules folder",
    "' 4. Save as .xlsm file",
    "' 5. Run CreateDocuments macro",
    "'",
    "' ==================================================================="
  ].join('\n')
}

function generateEnglishMainModule(config: any): string {
  // Use English sheet names for full compatibility
  const inputSheet = 'Employees'
  const dataRowStart = config.input_structure?.data_rows?.[0] || 3
  const dataRowEnd = config.input_structure?.data_rows?.[1] || 30
  const enabledDocs = config.documents?.filter((doc: any) => doc.enabled !== false) || []

  const lines = [
    "'",
    "' ===================================================================",
    "' Main Module - Document Creation System (English Edition)",
    "' ===================================================================",
    "",
    "Option Explicit",
    "",
    "' Global error tracking variables",
    "Dim g_errorLog As String",
    "Dim g_processedCount As Long",
    "Dim g_errorCount As Long",
    "",
    "' === PUBLIC MACROS ===",
    "",
    "Public Sub CreateDocuments()",
    "    ' Main macro for document generation with robust error handling",
    `    ' Processes employees from \"${inputSheet}\" sheet (rows ${dataRowStart}-${dataRowEnd})`,
    "    ",
    "    ' Initialize error tracking",
    "    g_errorLog = \"\"",
    "    g_processedCount = 0",
    "    g_errorCount = 0",
    "    ",
    "    On Error GoTo ErrorHandler",
    "    Application.ScreenUpdating = False",
    "    Application.DisplayAlerts = False",
    "    ",
    "    ' Check if input worksheet exists",
    "    Dim ws As Worksheet",
    `    Set ws = GetWorksheetSafely(\"${inputSheet}\")`,
    "    If ws Is Nothing Then",
    `        MsgBox \"Worksheet '${inputSheet}' not found!\" & vbCrLf & _`,
    "               \"Available sheets: \" & GetAvailableSheetNames(), _",
    "               vbExclamation, \"Sheet Not Found\"",
    "        Exit Sub",
    "    End If",
    "    ",
    "    ' Load employees with error handling",
    "    Dim employees As Collection",
    "    Set employees = LoadEmployeesRobust(ws)",
    "    ",
    "    If employees.Count = 0 Then",
    `        MsgBox \"No employee data found in '${inputSheet}' sheet!\" & vbCrLf & _`,
    `               \"Please check rows ${dataRowStart}-${dataRowEnd} for employee data.\", _`,
    "               vbExclamation, \"No Data Found\"",
    "        Exit Sub",
    "    End If",
    "    ",
    "    ' Process each employee",
    "    Dim emp As Object",
    "    For Each emp In employees",
    "        ' Create employee folders with error handling",
    "        Call CreateEmployeeFoldersRobust(emp)",
    "        "
  ]

  // Add English function calls for documents
  enabledDocs.forEach((doc: any) => {
    const safeName = createEnglishSafeName(doc.code || doc.type || doc.name || 'Document')
    lines.push(`        Call Create_${safeName}(emp)`)
  })

  lines.push(
    "        ",
    "        g_processedCount = g_processedCount + 1",
    "    Next emp",
    "    ",
    "    Application.ScreenUpdating = True",
    "    Application.DisplayAlerts = True",
    "    ",
    "    ' Show completion summary",
    "    Call ShowProcessingSummary",
    "    ",
    "    Exit Sub",
    "    ",
    "ErrorHandler:",
    "    Application.ScreenUpdating = True",
    "    Application.DisplayAlerts = True",
    "    g_errorCount = g_errorCount + 1",
    "    g_errorLog = g_errorLog & \"Main Error: \" & Err.Description & vbCrLf",
    "    MsgBox \"Critical Error in main process:\" & vbCrLf & Err.Description, _",
    "           vbCritical, \"Processing Error\"",
    "End Sub",
    "",
    "' === ALTERNATIVE MACRO NAMES ===",
    "",
    "Public Sub Generate()",
    "    ' Alternative name for CreateDocuments",
    "    Call CreateDocuments",
    "End Sub",
    "",
    "Public Sub ProcessEmployees()",
    "    ' Alternative name for CreateDocuments", 
    "    Call CreateDocuments",
    "End Sub"
  )

  return lines.join('\n')
}

function generateEnglishConfigModule(config: any): string {
  // Use English sheet names for full compatibility
  const inputSheet = 'Employees'
  const trainingSheet = 'Training'
  const medicalSheet = 'Medical'
  const clientName = config.client?.name || 'Client'

  return [
    "'",
    "' ===================================================================",
    "' Configuration Module - English Edition",
    "' ===================================================================",
    "",
    "Private configDict As Object",
    "",
    "Private Sub InitializeConfig()",
    "    If configDict Is Nothing Then",
    "        Set configDict = CreateObject(\"Scripting.Dictionary\")",
    "        ",
    "        ' File paths configuration",
    "        configDict(\"TEMPLATES_PATH\") = \"C:\\\\Templates\"",
    "        configDict(\"EMPLOYEES_PATH\") = \"C:\\\\Employees\"",
    "        configDict(\"BACKUP_PATH\") = \"C:\\\\Backup_Templates\"",
    "        ",
    "        ' Sheet configuration (English names for full compatibility)",
    `        configDict(\"INPUT_SHEET\") = \"${inputSheet}\"`,
    `        configDict(\"TRAINING_SHEET\") = \"${trainingSheet}\"`,
    `        configDict(\"MEDICAL_SHEET\") = \"${medicalSheet}\"`,
    "        ",
    "        ' Client information",
    `        configDict(\"CLIENT_NAME\") = \"${clientName}\"`,
    `        configDict(\"CLIENT_INN\") = \"${config.client?.inn || ''}\"`,
    "        ",
    "        ' Column configuration with fallbacks",
    "        Call InitializeColumnConfig",
    "    End If",
    "End Sub",
    "",
    "Private Sub InitializeColumnConfig()",
    "    ' Define expected columns with fallback positions",
    "    configDict(\"COL_FLAG\") = \"A\"",
    "    configDict(\"COL_FIO\") = \"B\"",
    "    configDict(\"COL_POSITION\") = \"C\"",
    "    configDict(\"COL_DEPARTMENT\") = \"D\"",
    "    configDict(\"COL_HIRE_DATE\") = \"E\"",
    "    configDict(\"COL_BIRTH_DATE\") = \"F\"",
    "End Sub",
    "",
    "Public Function GetConfigValue(key As String) As String",
    "    Call InitializeConfig",
    "    If configDict.Exists(key) Then",
    "        GetConfigValue = configDict(key)",
    "    Else",
    "        GetConfigValue = \"\"",
    "    End If",
    "End Function"
  ].join('\n')
}

function generateEnglishUtilityFunctions(): string {
  return [
    "'",
    "' ===================================================================",
    "' Utility Functions - English Edition",
    "' ===================================================================",
    "",
    "Public Function GetWorksheetSafely(sheetName As String) As Worksheet",
    "    ' Safely get worksheet with fallback options",
    "    On Error Resume Next",
    "    ",
    "    ' Try exact name first",
    "    Set GetWorksheetSafely = ThisWorkbook.Worksheets(sheetName)",
    "    If Not GetWorksheetSafely Is Nothing Then Exit Function",
    "    ",
    "    ' Try Russian equivalent if English failed",
    "    If sheetName = \"Employees\" Then",
    "        Set GetWorksheetSafely = ThisWorkbook.Worksheets(\"Сотрудники\")",
    "        If Not GetWorksheetSafely Is Nothing Then Exit Function",
    "    End If",
    "    ",
    "    If sheetName = \"Training\" Then",
    "        Set GetWorksheetSafely = ThisWorkbook.Worksheets(\"Обучение\")",
    "        If Not GetWorksheetSafely Is Nothing Then Exit Function",
    "    End If",
    "    ",
    "    If sheetName = \"Medical\" Then",
    "        Set GetWorksheetSafely = ThisWorkbook.Worksheets(\"Медосмотр\")",
    "        If Not GetWorksheetSafely Is Nothing Then Exit Function",
    "    End If",
    "    ",
    "    ' Return Nothing if not found",
    "    Set GetWorksheetSafely = Nothing",
    "    On Error GoTo 0",
    "End Function",
    "",
    "Public Function GetAvailableSheetNames() As String",
    "    ' Get list of available sheet names",
    "    Dim sheetList As String",
    "    Dim ws As Worksheet",
    "    For Each ws In ThisWorkbook.Worksheets",
    "        If Len(sheetList) > 0 Then sheetList = sheetList & \", \"",
    "        sheetList = sheetList & ws.Name",
    "    Next ws",
    "    GetAvailableSheetNames = sheetList",
    "End Function",
    "",
    "Public Function LoadEmployeesRobust(ws As Worksheet) As Collection",
    "    ' Load employee data with comprehensive error handling and logging",
    "    Set LoadEmployeesRobust = New Collection",
    "    ",
    "    On Error Resume Next",
    "    ",
    "    ' Log worksheet info for debugging",
    "    g_errorLog = g_errorLog & \"Loading from sheet: \" & ws.Name & vbCrLf",
    "    g_errorLog = g_errorLog & \"Used range: \" & ws.UsedRange.Address & vbCrLf",
    "    ",
    "    Dim row As Long",
    "    Dim foundEmployees As Long",
    "    foundEmployees = 0",
    "    ",
    "    ' Check broader range and log findings",
    "    For row = 1 To 50  ' Expanded range for debugging",
    "        Dim cellValue As String",
    "        cellValue = Trim(CStr(ws.Cells(row, \"B\").Value))",
    "        ",
    "        ' Log first few non-empty cells for debugging",
    "        If Len(cellValue) > 0 And foundEmployees < 5 Then",
    "            g_errorLog = g_errorLog & \"Row \" & row & \": '\" & cellValue & \"'\" & vbCrLf",
    "        End If",
    "        ",
    "        ' Only process data rows (skip headers)",
    "        If row >= 3 And Len(cellValue) > 0 Then",
    "            Dim emp As Object",
    "            Set emp = CreateObject(\"Scripting.Dictionary\")",
    "            ",
    "            ' Load employee data safely",
    "            emp(\"ROW\") = row",
    "            emp(\"FIO\") = cellValue",
    "            emp(\"POSITION\") = Trim(CStr(ws.Cells(row, \"C\").Value))",
    "            emp(\"DEPARTMENT\") = Trim(CStr(ws.Cells(row, \"D\").Value))",
    "            emp(\"HIRE_DATE\") = ws.Cells(row, \"E\").Value",
    "            emp(\"FLAG\") = ws.Cells(row, \"A\").Value",
    "            ",
    "            LoadEmployeesRobust.Add emp",
    "            foundEmployees = foundEmployees + 1",
    "            ",
    "            ' Stop at reasonable limit",
    "            If foundEmployees >= 100 Then Exit For",
    "        End If",
    "    Next row",
    "    ",
    "    g_errorLog = g_errorLog & \"Total employees loaded: \" & foundEmployees & vbCrLf",
    "    ",
    "    On Error GoTo 0",
    "End Function",
    "",
    "Public Function CleanFileName(fileName As String) As String",
    "    ' Clean filename for Windows compatibility",
    "    If Len(Trim(fileName)) = 0 Then",
    "        CleanFileName = \"Employee_\" & Format(Now, \"yyyymmdd\")",
    "        Exit Function",
    "    End If",
    "    ",
    "    Dim result As String",
    "    result = Trim(fileName)",
    "    ",
    "    ' Replace invalid characters",
    "    result = Replace(result, \"\\\\\", \"_\")",
    "    result = Replace(result, \"/\", \"_\")",
    "    result = Replace(result, \":\", \"_\")",
    "    result = Replace(result, \"*\", \"_\")",
    "    result = Replace(result, \"?\", \"_\")",
    "    result = Replace(result, Chr(34), \"_\")",
    "    result = Replace(result, \"<\", \"_\")",
    "    result = Replace(result, \">\", \"_\")",
    "    result = Replace(result, \"|\", \"_\")",
    "    ",
    "    If Len(result) > 50 Then result = Left(result, 50)",
    "    If Len(result) = 0 Then result = \"Employee\"",
    "    ",
    "    CleanFileName = result",
    "End Function",
    "",
    "Public Sub CreateEmployeeFoldersRobust(emp As Object)",
    "    ' Create folder structure with error handling and multiple path options",
    "    On Error Resume Next",
    "    ",
    "    Dim basePath As String",
    "    basePath = GetSafeEmployeesPath()",
    "    ",
    "    Dim employeeName As String",
    "    employeeName = CleanFileName(emp(\"FIO\"))",
    "    ",
    "    g_errorLog = g_errorLog & \"Creating folders for: \" & employeeName & vbCrLf",
    "    g_errorLog = g_errorLog & \"Base path: \" & basePath & vbCrLf",
    "    ",
    "    ' Create main employee folder",
    "    Dim employeeFolder As String", 
    "    employeeFolder = basePath & \"\\\\\" & employeeName",
    "    ",
    "    g_errorLog = g_errorLog & \"Employee folder: \" & employeeFolder & vbCrLf",
    "    ",
    "    CreateFolderIfNotExists employeeFolder",
    "    ",
    "    ' Create subfolders only if main folder was created successfully",
    "    If Dir(employeeFolder, vbDirectory) <> \"\" Then",
    "        CreateFolderIfNotExists employeeFolder & \"\\\\Documents\"",
    "        CreateFolderIfNotExists employeeFolder & \"\\\\Training\"", 
    "        CreateFolderIfNotExists employeeFolder & \"\\\\Medical\"",
    "        g_errorLog = g_errorLog & \"Subfolders created successfully\" & vbCrLf",
    "    Else",
    "        g_errorLog = g_errorLog & \"Failed to create main folder\" & vbCrLf",
    "        g_errorCount = g_errorCount + 1",
    "    End If",
    "    ",
    "    On Error GoTo 0",
    "End Sub",
    "",
    "Private Function GetSafeEmployeesPath() As String",
    "    ' Get safe path for employee folders with fallback options",
    "    Dim testPaths As Variant",
    "    testPaths = Array( _",
    "        GetConfigValue(\"EMPLOYEES_PATH\"), _",
    "        \"C:\\\\Employees\", _",
    "        Environ(\"USERPROFILE\") & \"\\\\Documents\\\\Employees\", _",
    "        Environ(\"TEMP\") & \"\\\\Employees\" _",
    "    )",
    "    ",
    "    Dim i As Integer",
    "    For i = 0 To UBound(testPaths)",
    "        Dim testPath As String",
    "        testPath = testPaths(i)",
    "        ",
    "        If Len(testPath) > 0 Then",
    "            ' Try to create test folder to verify write access",
    "            On Error Resume Next",
    "            If Dir(testPath, vbDirectory) = \"\" Then MkDir testPath",
    "            ",
    "            If Err.Number = 0 And Dir(testPath, vbDirectory) <> \"\" Then",
    "                GetSafeEmployeesPath = testPath",
    "                On Error GoTo 0",
    "                Exit Function",
    "            End If",
    "            On Error GoTo 0",
    "        End If",
    "    Next i",
    "    ",
    "    ' Fallback to current directory",
    "    GetSafeEmployeesPath = CurDir & \"\\\\Employees\"",
    "    On Error Resume Next",
    "    If Dir(GetSafeEmployeesPath, vbDirectory) = \"\" Then MkDir GetSafeEmployeesPath",
    "    On Error GoTo 0",
    "End Function",
    "",
    "Public Sub CreateFolderIfNotExists(folderPath As String)",
    "    ' Create folder with error handling",
    "    On Error Resume Next",
    "    If Dir(folderPath, vbDirectory) = \"\" Then",
    "        MkDir folderPath",
    "        If Err.Number <> 0 Then",
    "            g_errorLog = g_errorLog & \"Failed to create folder: \" & folderPath & vbCrLf",
    "        End If",
    "    End If",
    "    On Error GoTo 0",
    "End Sub",
    "",
    "Public Sub ShowProcessingSummary()",
    "    ' Show comprehensive processing summary",
    "    Dim summary As String",
    "    summary = \"Processing completed!\" & vbCrLf & vbCrLf",
    "    summary = summary & \"Successfully processed: \" & g_processedCount & \" employees\" & vbCrLf",
    "    ",
    "    If g_errorCount > 0 Then",
    "        summary = summary & \"Errors encountered: \" & g_errorCount & vbCrLf & vbCrLf",
    "        summary = summary & \"Error details:\" & vbCrLf & g_errorLog",
    "        MsgBox summary, vbExclamation, \"Processing Complete (with errors)\"",
    "    Else",
    "        summary = summary & \"No errors encountered!\"",
    "        MsgBox summary, vbInformation, \"Processing Complete\"",
    "    End If",
    "End Sub"
  ].join('\n')
}

function generateEnglishDocumentFunction(doc: any, config: any): string {
  const safeName = createEnglishSafeName(doc.code || doc.type || doc.name || 'Document')
  const docName = doc.name || doc.code || 'Document'
  
  return [
    `Public Sub Create_${safeName}(emp As Object)`,
    `    ' Create document: ${docName}`,
    "    ",
    "    On Error Resume Next",
    "    ",
    "    ' Check if employee has required data",
    "    If Len(Trim(emp(\"FIO\"))) = 0 Then",
    "        g_errorLog = g_errorLog & \"Skipping employee with empty name\" & vbCrLf",
    "        Exit Sub",
    "    End If",
    "    ",
    "    ' Try multiple template locations",
    "    Dim templatePath As String",
    "    Dim templateFound As Boolean",
    "    templateFound = False",
    "    ",
    "    ' Primary template location",
    `    templatePath = GetConfigValue(\"TEMPLATES_PATH\") & \"\\\\${safeName}.docx\"`,
    "    If Dir(templatePath) <> \"\" Then templateFound = True",
    "    ",
    "    ' Try alternative template names",
    "    If Not templateFound Then",
    `        templatePath = GetConfigValue(\"TEMPLATES_PATH\") & \"\\\\${docName}.docx\"`,
    "        If Dir(templatePath) <> \"\" Then templateFound = True",
    "    End If",
    "    ",
    "    ' Try backup location",
    "    If Not templateFound Then",
    `        templatePath = GetConfigValue(\"BACKUP_PATH\") & \"\\\\${safeName}.docx\"`,
    "        If Dir(templatePath) <> \"\" Then templateFound = True",
    "    End If",
    "    ",
    "    ' Skip if no template found",
    "    If Not templateFound Then",
    `        g_errorLog = g_errorLog & \"Template not found for ${docName}: \" & emp(\"FIO\") & vbCrLf`,
    "        g_errorCount = g_errorCount + 1",
    "        Exit Sub",
    "    End If",
    "    ",
    "    ' Create Word document",
    "    Call ProcessWordDocument(templatePath, emp, \"" + safeName + "\")",
    "    ",
    "    On Error GoTo 0",
    "End Sub"
  ].join('\n')
}

function generateEnglishPlaceholderCode(): string {
  return [
    "'",
    "' ===================================================================",
    "' Word Document Processing - English Edition",
    "' ===================================================================",
    "",
    "Public Sub ProcessWordDocument(templatePath As String, emp As Object, docType As String)",
    "    ' Process Word document with robust error handling",
    "    ",
    "    On Error Resume Next",
    "    ",
    "    ' Create Word application",
    "    Dim wordApp As Object",
    "    Set wordApp = CreateObject(\"Word.Application\")",
    "    ",
    "    If wordApp Is Nothing Then",
    "        g_errorLog = g_errorLog & \"Failed to create Word application\" & vbCrLf",
    "        g_errorCount = g_errorCount + 1",
    "        Exit Sub",
    "    End If",
    "    ",
    "    wordApp.Visible = False",
    "    wordApp.DisplayAlerts = False",
    "    ",
    "    ' Open template",
    "    Dim doc As Object",
    "    Set doc = wordApp.Documents.Open(templatePath)",
    "    ",
    "    If doc Is Nothing Then",
    "        g_errorLog = g_errorLog & \"Failed to open template: \" & templatePath & vbCrLf",
    "        g_errorCount = g_errorCount + 1",
    "        wordApp.Quit",
    "        Exit Sub",
    "    End If",
    "    ",
    "    ' Replace placeholders",
    "    Call ReplaceDocumentPlaceholders(doc, emp)",
    "    ",
    "    ' Save document",
    "    Dim outputPath As String",
    "    outputPath = GetConfigValue(\"EMPLOYEES_PATH\") & \"\\\\\" & _",
    "                 CleanFileName(emp(\"FIO\")) & \"\\\\Documents\\\\\" & _",
    "                 docType & \"_\" & CleanFileName(emp(\"FIO\")) & \"_\" & _",
    "                 Format(Now, \"yyyymmdd\") & \".docx\"",
    "    ",
    "    ' Ensure output folder exists",
    "    Dim outputFolder As String",
    "    outputFolder = GetConfigValue(\"EMPLOYEES_PATH\") & \"\\\\\" & _",
    "                   CleanFileName(emp(\"FIO\")) & \"\\\\Documents\"",
    "    CreateFolderIfNotExists outputFolder",
    "    ",
    "    doc.SaveAs2 outputPath",
    "    ",
    "    If Err.Number <> 0 Then",
    "        g_errorLog = g_errorLog & \"Failed to save \" & docType & \" for \" & emp(\"FIO\") & vbCrLf",
    "        g_errorCount = g_errorCount + 1",
    "    End If",
    "    ",
    "    ' Cleanup",
    "    doc.Close",
    "    wordApp.Quit",
    "    Set doc = Nothing",
    "    Set wordApp = Nothing",
    "    ",
    "    On Error GoTo 0",
    "End Sub",
    "",
    "Public Sub ReplaceDocumentPlaceholders(doc As Object, emp As Object)",
    "    ' Replace placeholders with employee data",
    "    ",
    "    On Error Resume Next",
    "    ",
    "    ' Define placeholder mappings",
    "    Dim placeholders As Object",
    "    Set placeholders = CreateObject(\"Scripting.Dictionary\")",
    "    ",
    "    ' Add employee data with safe fallbacks",
    "    placeholders(\"{{FIO}}\") = GetSafeValue(emp, \"FIO\", \"[Name Not Specified]\")",
    "    placeholders(\"{{POSITION}}\") = GetSafeValue(emp, \"POSITION\", \"[Position Not Specified]\")",
    "    placeholders(\"{{DEPARTMENT}}\") = GetSafeValue(emp, \"DEPARTMENT\", \"[Department Not Specified]\")",
    "    placeholders(\"{{HIRE_DATE}}\") = GetSafeValue(emp, \"HIRE_DATE\", Format(Date, \"dd.mm.yyyy\"))",
    "    placeholders(\"{{TODAY}}\") = Format(Date, \"dd.mm.yyyy\")",
    "    placeholders(\"{{CLIENT_NAME}}\") = GetConfigValue(\"CLIENT_NAME\")",
    "    ",
    "    ' Perform replacements",
    "    Dim placeholder As Variant",
    "    For Each placeholder In placeholders.Keys",
    "        ' Replace in main document",
    "        With doc.Range.Find",
    "            .Text = placeholder",
    "            .Replacement.Text = placeholders(placeholder)",
    "            .Execute Replace:=2",
    "        End With",
    "    Next placeholder",
    "    ",
    "    On Error GoTo 0",
    "End Sub",
    "",
    "Public Function GetSafeValue(emp As Object, key As String, fallback As String) As String",
    "    ' Safely get employee value with fallback",
    "    On Error Resume Next",
    "    If emp.Exists(key) Then",
    "        Dim value As String",
    "        value = Trim(CStr(emp(key)))",
    "        If Len(value) > 0 Then",
    "            GetSafeValue = value",
    "        Else",
    "            GetSafeValue = fallback",
    "        End If",
    "    Else",
    "        GetSafeValue = fallback",
    "    End If",
    "    On Error GoTo 0",
    "End Function"
  ].join('\n')
}

function createEnglishSafeName(name: string): string {
  // Convert to safe English name
  let result = name
  
  // Map common terms to English (both Russian and Latin codes)
  const codeMapping: Record<string, string> = {
    // Russian codes
    'ОТ': 'SafetyTraining',
    'ИОТ': 'JobSafety',
    'Протокол': 'Protocol',
    'Инструктаж': 'Briefing',
    'Электробезопасность': 'ElectricalSafety',
    'Пожарный': 'FireSafety',
    'Медосмотр': 'Medical',
    'Обучение': 'Training',
    // Latin codes (commonly used) - EXACT matches first
    'OT': 'SafetyTraining',
    'IOT': 'JobSafety', 
    'EB': 'ElectricalSafety',
    'PP': 'FireSafety',
    'Medical': 'Medical',
    'Training': 'Training',
    // Common name variations
    'Safety Training': 'SafetyTraining',
    'Job Safety': 'JobSafety',
    'Electrical Safety': 'ElectricalSafety'
  }
  
  // Try exact match first (case insensitive)
  const upperResult = result.toUpperCase()
  for (const [code, replacement] of Object.entries(codeMapping)) {
    if (upperResult === code.toUpperCase()) {
      result = replacement
      break
    }
  }
  
  // If no exact match, try partial matches
  if (result === name) { // Original unchanged
    for (const [code, replacement] of Object.entries(codeMapping)) {
      const regex = new RegExp(code, 'gi')
      result = result.replace(regex, replacement)
    }
  }
  
  // Clean up for VBA compatibility  
  result = result.replace(/[^a-zA-Z0-9_]/g, '_')
  result = result.replace(/^(\d)/, '_$1') // Can't start with digit
  result = result.substring(0, 50) // VBA limit
  
  if (result.length === 0) result = 'Document'
  
  return result
}