// Excel-compatible VBA Generator
// Generates VBA code with Latin characters for Excel compatibility

import { normalizeEnhancedConfig } from './configNormalizer'
import { convertToVBAEncoding, createVBASafeName } from '../utils/encoding'

export function generateExcelCompatibleVBA(config: any): string {
  config = normalizeEnhancedConfig(config)

  const clientName = convertToVBAEncoding(config.client?.name || 'Client')
  const modules = []

  // Header comment
  modules.push(generateHeader(clientName))
  
  // Main module
  modules.push(generateMainModule(config))
  
  // Configuration module
  modules.push(generateConfigModule(config))
  
  // Utility functions
  modules.push(generateUtilityFunctions())

  return modules.join('\n\n')
}

function generateHeader(clientName: string): string {
  return [
    "'",
    "' ===================================================================",
    "' Document Automation Framework (DAF) v2.1 - Excel Compatible",
    "' Sistema avtomatizatsii dokumentooborota",
    "' (Document Automation System)",
    "' ===================================================================",
    `' Client: ${clientName}`,
    `' Generated: ${new Date().toLocaleString('en-US')}`,
    "' ===================================================================",
    "'",
    "' INSTALLATION INSTRUCTIONS:",
    "' 1. Open Excel file with employee data",
    "' 2. Press Alt+F11 to open VBA editor",
    "' 3. Create new module (Insert -> Module)",
    "' 4. Copy and paste this code",
    "' 5. Save as .xlsm file",
    "' 6. Run \"CreateDocuments\" macro",
    "'",
    "' ==================================================================="
  ].join('\n')
}

function generateMainModule(config: any): string {
  const inputSheet = config.sheets?.input_name || 'Сотрудники'
  const dataRowStart = config.input_structure?.data_rows?.[0] || 3
  const dataRowEnd = config.input_structure?.data_rows?.[1] || 7
  const enabledDocs = config.documents?.filter((doc: any) => doc.enabled !== false) || []
  const clientName = convertToVBAEncoding(config.client?.name || 'Client')

  const lines = [
    "'",
    "' ===================================================================",
    "' Main Module - Document Creation System",
    "' ===================================================================",
    "",
    "Option Explicit",
    "",
    "' === PUBLIC MACROS ===",
    "",
    "Public Sub CreateDocuments()",
    "    ' Main macro for document generation",
    `    ' Processes employees from \"${inputSheet}\" sheet (rows ${dataRowStart}-${dataRowEnd})`,
    "    ",
    "    On Error GoTo ErrorHandler",
    "    Application.ScreenUpdating = False",
    "    ",
    "    Dim ws As Worksheet",
    `    Set ws = ThisWorkbook.Worksheets(\"${inputSheet}\")`,
    "    ",
    "    Dim employees As Collection",
    "    Set employees = LoadEmployees(ws)",
    "    ",
    "    Dim processedCount As Long",
    "    processedCount = 0",
    "    ",
    "    Dim emp As Variant",
    "    For Each emp In employees",
    "        ' Create employee folders",
    "        Call CreateEmployeeFolders(emp)",
    "        "
  ]

  // Add document creation calls
  enabledDocs.forEach((doc: any) => {
    const safeName = createVBASafeName(doc.code || doc.type || doc.name || 'Document')
    lines.push(`        Call Create_${safeName}(emp)`)
  })

  lines.push(
    "        ",
    "        processedCount = processedCount + 1",
    "    Next emp",
    "    ",
    "    Application.ScreenUpdating = True",
    "    ",
    "    ' Show completion message",
    "    MsgBox \"Processing completed!\" & vbCrLf & _",
    "           \"Employees processed: \" & processedCount, _",
    "           vbInformation, \"Document Generation\"",
    "    ",
    "    Exit Sub",
    "    ",
    "ErrorHandler:",
    "    Application.ScreenUpdating = True",
    "    MsgBox \"Error: \" & Err.Description, vbCritical, \"Generation Error\"",
    "End Sub",
    "",
    "' === ALTERNATIVE MACRO NAMES ===",
    "",
    "Public Sub Sozdat()",
    "    ' Alternative name for Russian users",
    "    Call CreateDocuments",
    "End Sub",
    "",
    "Public Sub GenerateDocuments()",
    "    ' Alternative name",
    "    Call CreateDocuments",
    "End Sub"
  )

  return lines.join('\n')
}

function generateConfigModule(config: any): string {
  const clientName = convertToVBAEncoding(config.client?.name || 'Client')
  const templatesPath = convertToVBAEncoding(config.paths?.templates || 'C:\\\\Templates')
  const employeesPath = convertToVBAEncoding(config.paths?.employees || 'C:\\\\Employees')
  const inputSheet = config.sheets?.input_name || 'Сотрудники'

  return [
    "'",
    "' ===================================================================",
    "' Configuration Module",
    "' ===================================================================",
    "",
    "Private configDict As Object",
    "",
    "Private Sub InitializeConfig()",
    "    If configDict Is Nothing Then",
    "        Set configDict = CreateObject(\"Scripting.Dictionary\")",
    "        ",
    "        ' File paths",
    `        configDict(\"TEMPLATES_PATH\") = \"${templatesPath}\"`,
    `        configDict(\"EMPLOYEES_PATH\") = \"${employeesPath}\"`,
    "        ",
    "        ' Sheet names",
    `        configDict(\"INPUT_SHEET\") = \"${inputSheet}\"`,
    "        ",
    "        ' Client info",
    `        configDict(\"CLIENT_NAME\") = \"${clientName}\"`,
    `        configDict(\"CLIENT_INN\") = \"${config.client?.inn || ''}\"`,
    "    End If",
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

function generateUtilityFunctions(): string {
  return [
    "'",
    "' ===================================================================",
    "' Utility Functions",
    "' ===================================================================",
    "",
    "Public Sub CreateFolderIfNotExists(folderPath As String)",
    "    ' Create folder if it doesn't exist",
    "    If Dir(folderPath, vbDirectory) = \"\" Then",
    "        MkDir folderPath",
    "    End If",
    "End Sub",
    "",
    "Public Function CleanFileName(fileName As String) As String",
    "    ' Remove invalid characters from file name",
    "    Dim result As String",
    "    result = fileName",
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
    "    CleanFileName = Trim(result)",
    "End Function",
    "",
    "Private Function LoadEmployees(ws As Worksheet) As Collection",
    "    ' Load employee data from Excel sheet",
    "    Set LoadEmployees = New Collection",
    "    ",
    "    Dim row As Long",
    "    For row = 3 To 30 ' Default range",
    "        ' Skip empty rows",
    "        If Len(Trim(ws.Cells(row, \"B\").Value)) > 0 Then",
    "            ",
    "            Dim emp As Object",
    "            Set emp = CreateObject(\"Scripting.Dictionary\")",
    "            ",
    "            ' Load basic employee data",
    "            emp(\"FIO\") = ws.Cells(row, \"B\").Value",
    "            emp(\"POSITION\") = ws.Cells(row, \"C\").Value",
    "            emp(\"DEPARTMENT\") = ws.Cells(row, \"D\").Value",
    "            ",
    "            LoadEmployees.Add emp",
    "        End If",
    "    Next row",
    "End Function",
    "",
    "Private Sub CreateEmployeeFolders(emp As Object)",
    "    ' Create folder structure for employee",
    "    ",
    "    Dim basePath As String",
    "    basePath = GetConfigValue(\"EMPLOYEES_PATH\")",
    "    ",
    "    Dim employeeName As String", 
    "    employeeName = CleanFileName(emp(\"FIO\"))",
    "    ",
    "    ' Create main employee folder",
    "    Dim employeeFolder As String",
    "    employeeFolder = basePath & \"\\\\\" & employeeName",
    "    CreateFolderIfNotExists employeeFolder",
    "    ",
    "    ' Create subfolders",
    "    CreateFolderIfNotExists employeeFolder & \"\\\\Documents\"",
    "    CreateFolderIfNotExists employeeFolder & \"\\\\Training\"",
    "End Sub"
  ].join('\n')
}