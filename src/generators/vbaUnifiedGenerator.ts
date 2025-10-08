// Enhanced VBA Generator - создает готовый к импорту VBA код
// Все модули объединены в один файл для простоты копирования в VBA редактор

import { normalizeEnhancedConfig } from './configNormalizer'
import { convertToVBAEncoding, generateVBAComment, generateVBAString, createVBASafeName } from '../utils/encoding'

export function generateUnifiedVBACode(config: any): string {
  // Normalize configuration for enhanced features 
  config = normalizeEnhancedConfig(config)

  const modules = []

  // Header comment with VBA-safe encoding
  const clientName = convertToVBAEncoding(config.client.name || 'Not specified')
  const industry = convertToVBAEncoding(config.client.industry || 'Not specified')
  
  modules.push(`'
' ===================================================================
' Document Automation Framework (DAF) v2.1
' Sistema avtomatizatsii dokumentooborota (Document Automation System)
' ===================================================================
' Client: ${clientName}
' Industry: ${industry}
' Generated: ${new Date().toLocaleString('en-US')}
' ===================================================================
'
' INSTALLATION INSTRUCTIONS:
' 1. Open Excel file with employee data
' 2. Press Alt+F11 to open VBA editor
' 3. Create new module (Insert -> Module)
' 4. Copy and paste all this code
' 5. Save file with macro support (.xlsm)
' 6. Run "Sozdat" macro to generate documents
'
' ===================================================================
`)

  // Generate all modules
  modules.push(generateModMain(config))
  modules.push(generateModConfig(config))
  modules.push(generateModWordManager(config))
  modules.push(generateModUtils(config))

  // Optional modules based on features
  if (config.features.registry) {
    modules.push(generateModRegistry(config))
  }

  if (config.features.training_sheet) {
    modules.push(generateModTraining(config))
  }

  if (config.features.medical_sheet) {
    modules.push(generateModMedical(config))
  }

  if (config.features.journals) {
    modules.push(generateModJournals(config))
  }

  if (config.features.eisot_xml) {
    modules.push(generateModEISOT(config))
  }

  if (config.features.calculated_placeholders) {
    modules.push(generateModFormulas(config))
  }

  return modules.join('\n\n')
}

function ensureConfigDefaults(config: any) {
  // Handle case where config.client is a string
  if (typeof config.client === 'string') {
    const clientName = config.client
    config.client = { name: clientName }
  } else {
    config.client = config.client || {}
  }
  config.client.name = config.client.name || 'ООО "ГТК-ДВ"'
  config.client.inn = config.client.inn || '7708294400'

  config.features = config.features || {}
  config.settings = config.settings || {}
  config.sheets = config.sheets || {}
  config.paths = config.paths || {}
  config.input_structure = config.input_structure || { columns: {}, data_rows: [3, 7] }
  config.documents = config.documents || []
  config.training_structure = config.training_structure || { types: [] }
  config.folder_structure = config.folder_structure || { employee_folders: [] }

  // Default paths
  config.paths.templates = config.paths.templates || 'C:\\Шаблоны'
  config.paths.employees = config.paths.employees || 'C:\\Сотрудники'
  config.paths.training = config.paths.training || 'C:\\Обучение'
  config.paths.instructions = config.paths.instructions || 'C:\\Инструктажи и стажировка'
  config.paths.docs = config.paths.docs || 'C:\\Документы'
  config.paths.journals = config.paths.journals || 'C:\\Инструктажи и ЭБ'

  // Default columns
  if (!config.input_structure.columns.flag) {
    config.input_structure.columns = {
      flag: { pos: 'A', name: 'Флаг' },
      fio: { pos: 'B', name: 'ФИО' },
      position: { pos: 'C', name: 'Должность' },
      department: { pos: 'D', name: 'Подразделение' },
      hire_date: { pos: 'E', name: 'Дата приёма' },
      birth_date: { pos: 'F', name: 'Дата рождения' }
    }
  }
}

function generateModMain(config: any): string {
  const clientName = convertToVBAEncoding(config.client?.name || 'Client')
  const inputSheet = config.sheets?.input_name || 'Сотрудники'
  const flagCol = config.input_structure?.columns?.flag?.pos || 'A'
  const fioCol = config.input_structure?.columns?.fio?.pos || 'B'
  const positionCol = config.input_structure?.columns?.position?.pos || 'C'
  const dataRowStart = config.input_structure?.data_rows?.[0] || 3
  const dataRowEnd = config.input_structure?.data_rows?.[1] || 7

  const enabledDocs = config.documents?.filter((doc: any) => doc.enabled !== false) || []
  const docTypes = enabledDocs.map((doc: any) => convertToVBAEncoding(doc.code || doc.type || doc.name || 'Document')).join(', ')

  return `'
' ===================================================================
' modMain - Main system automation module
' ===================================================================

Option Explicit

' === PUBLIC MACROS ===

Public Sub Sozdat()
    ' Main document creation macro
    ' Processes employees from sheet "${inputSheet}" (rows ${dataRowStart}-${dataRowEnd})
    ' Generates documents: ${docTypes}
    
    On Error GoTo ErrorHandler
    Application.ScreenUpdating = False
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("${inputSheet}")
    
    Dim employees As Collection
    Set employees = LoadEmployees(ws)
    
    Dim processedCount As Long
    processedCount = 0
    
    Dim emp As Variant
    For Each emp In employees
        ' Create employee folder
        Call CreateEmployeeFolders(emp)
        
        ' Generate documents
${enabledDocs.map((doc: any) => `        Call CreateDocument_${createVBASafeName(doc.code || doc.type || doc.name || 'Document')}(emp)`).join('\n')}
        
        ' Update tracking sheets
        ${config.features.training_sheet ? 'Call UpdateTrainingSheet(emp)' : ''}
        ${config.features.medical_sheet ? 'Call UpdateMedicalSheet(emp)' : ''}
        ${config.features.registry ? 'Call UpdateRegistrySheet(emp)' : ''}
        
        processedCount = processedCount + 1
    Next emp
    
    Application.ScreenUpdating = True
    MsgBox "Processing completed!" & vbCrLf & _
           "Processed employees: " & processedCount, vbInformation, "${clientName}"
    
    Exit Sub
    
ErrorHandler:
    Application.ScreenUpdating = True
    MsgBox "Error: " & Err.Description, vbCritical, "Document creation error"
End Sub

Private Function LoadEmployees(ws As Worksheet) As Collection
    ' Loads employee list from Excel sheet
    Set LoadEmployees = New Collection
    
    Dim row As Long
    For row = ${dataRowStart} To ${dataRowEnd}
        ' Проверяем флаг выбора (если есть)
        Dim flagValue As String
        flagValue = Trim(CStr(ws.Cells(row, "${flagCol}").Value))
        
        ' Пропускаем пустые строки и строки с флагом "0"
        If flagValue = "" Or flagValue = "0" Then
            GoTo NextEmployee
        End If
        
        ' Создаем объект сотрудника
        Dim emp As Object
        Set emp = CreateObject("Scripting.Dictionary")
        
        emp("ФИО") = Trim(CStr(ws.Cells(row, "${fioCol}").Value))
        emp("Должность") = Trim(CStr(ws.Cells(row, "${positionCol}").Value))
        ${Object.entries(config.input_structure?.columns || {}).map(([key, col]: [string, any]) => 
          key !== 'flag' && key !== 'fio' && key !== 'position' ? 
          `emp("${col.name}") = Trim(CStr(ws.Cells(row, "${col.pos}").Value))` : ''
        ).filter(Boolean).join('\n        ')}
        emp("Строка") = row
        
        ' Пропускаем сотрудников без ФИО
        If emp("ФИО") <> "" Then
            LoadEmployees.Add emp
        End If
        
NextEmployee:
    Next row
End Function

Private Sub CreateEmployeeFolders(emp As Object)
    ' Создает структуру папок для сотрудника
    Dim basePath As String
    basePath = CFG_Get("Путь_Сотрудники") & "\\" & emp("ФИО")
    
    ' Создаем основную папку сотрудника
    Call UTIL_CreateFolder(basePath)
    
    ' Создаем подпапки
${config.folder_structure?.employee_folders?.map((folder: string) => 
    `    Call UTIL_CreateFolder(basePath & "\\${folder}")`
  ).join('\n') || '    Call UTIL_CreateFolder(basePath & "\\Документы")'}
End Sub

${enabledDocs.map((doc: any) => generateDocumentCreationSub(doc, config)).join('\n\n')}
`
}

function generateDocumentCreationSub(doc: any, config: any): string {
  const subName = (doc.code || doc.type || doc.name || 'Document').replace(/\s+/g, '_')
  const docType = doc.code || doc.type || doc.name || 'Document'
  const templatePath = doc.templates_by_role 
    ? `CFG_ResolveTemplate("${docType}", emp("Должность"))`
    : `CFG_Get("Путь_Шаблоны") & "\\" & "${docType}.docx"`

  return `Private Sub CreateDocument_${subName}(emp As Object)
    ' Создание документа: ${docType}
    
    Dim templatePath As String
    ${doc.templates_by_role ? 
      `templatePath = ${templatePath}
    If Len(templatePath) = 0 Then Exit Sub` :
      `templatePath = ${templatePath}`
    }
    
    Dim outputPath As String
    outputPath = CFG_Get("Путь_Сотрудники") & "\\" & emp("ФИО") & "\\${doc.type}_" & _
                 Format(Now(), "yyyy-mm-dd") & ".docx"
    
    ' Создание документа
    Call WORD_CreateDocument(templatePath, outputPath, emp)
End Sub`
}

function generateModConfig(config: any): string {
  return `'
' ===================================================================
' modConfig - Управление конфигурацией системы
' ===================================================================

Option Explicit

Private configCache As Object

Public Function CFG_Get(key As String) As String
    ' Получает значение конфигурации по ключу
    If configCache Is Nothing Then
        Call InitializeConfig
    End If
    
    If configCache.Exists(key) Then
        CFG_Get = configCache(key)
    Else
        CFG_Get = ""
    End If
End Function

Public Sub CFG_Set(key As String, value As String)
    ' Устанавливает значение конфигурации
    If configCache Is Nothing Then
        Call InitializeConfig
    End If
    
    configCache(key) = value
End Sub

Public Function CFG_ResolveTemplate(docType As String, position As String) As String
    ' Определяет путь к шаблону по должности
    Dim basePath As String
    basePath = CFG_Get("Путь_Шаблоны")
    
    ' Пробуем найти специфичный шаблон для должности
    Dim specificTemplate As String
    specificTemplate = basePath & "\\" & docType & "_" & position & ".docx"
    
    If UTIL_FileExists(specificTemplate) Then
        CFG_ResolveTemplate = specificTemplate
    Else
        ' Используем общий шаблон
        CFG_ResolveTemplate = basePath & "\\" & docType & ".docx"
    End If
End Function

Private Sub InitializeConfig()
    ' Инициализирует конфигурацию с значениями по умолчанию
    Set configCache = CreateObject("Scripting.Dictionary")
    
    ' Настройки системы
    ${Object.entries(config.settings || {}).map(([key, value]) => 
      `configCache("${key}") = "${value}"`
    ).join('\n    ')}
    
    ' Пути к папкам
    configCache("Путь_Шаблоны") = "${config.paths?.templates || 'C:\\Шаблоны'}"
    configCache("Путь_Сотрудники") = "${config.paths?.employees || 'C:\\Сотрудники'}"
    configCache("Путь_Обучение") = "${config.paths?.training || 'C:\\Обучение'}"
    configCache("Путь_Инструктажи") = "${config.paths?.instructions || 'C:\\Инструктажи и стажировка'}"
    configCache("Путь_Документы") = "${config.paths?.docs || 'C:\\Документы'}"
    configCache("Путь_Журналы") = "${config.paths?.journals || 'C:\\Инструктажи и ЭБ'}"
    
    ' Информация о клиенте
    configCache("ИНН_Работодателя") = "${config.client?.inn || ''}"
    configCache("Наименование_Работодателя") = "${config.client?.name || ''}"
    
    ' Названия листов Excel
    configCache("Лист_Сотрудники") = "${config.sheets?.input_name || 'Сотрудники'}"
    configCache("Лист_Обучение") = "${config.sheets?.training_name || 'Обучение'}"
    configCache("Лист_Медосмотр") = "${config.sheets?.medical_name || 'Медосмотр'}"
    configCache("Лист_Реестр") = "${config.sheets?.registry_name || 'Реестр'}"
End Sub`
}

function generateModWordManager(config: any): string {
  return `'
' ===================================================================
' modWordManager - Управление документами Word
' ===================================================================

Option Explicit

Public Sub WORD_CreateDocument(templatePath As String, outputPath As String, emp As Object)
    ' Создает документ Word на основе шаблона с заменой плейсхолдеров
    
    On Error GoTo ErrorHandler
    
    ' Проверяем существование шаблона
    If Not UTIL_FileExists(templatePath) Then
        MsgBox "Шаблон не найден: " & templatePath, vbExclamation
        Exit Sub
    End If
    
    ' Создаем объект Word
    Dim wordApp As Object
    Set wordApp = CreateObject("Word.Application")
    wordApp.Visible = False
    
    ' Открываем шаблон
    Dim doc As Object
    Set doc = wordApp.Documents.Open(templatePath)
    
    ' Заменяем плейсхолдеры
    Call ReplaceWordPlaceholders(doc, emp)
    
    ' Сохраняем документ
    Call UTIL_CreateFolder(UTIL_GetDirectoryName(outputPath))
    doc.SaveAs2 outputPath
    doc.Close
    
    ' Закрываем Word если больше нет документов
    If wordApp.Documents.Count = 0 Then
        wordApp.Quit
    End If
    
    Set doc = Nothing
    Set wordApp = Nothing
    
    Exit Sub
    
ErrorHandler:
    If Not doc Is Nothing Then doc.Close SaveChanges:=False
    If Not wordApp Is Nothing And wordApp.Documents.Count = 0 Then wordApp.Quit
    
    MsgBox "Ошибка создания документа: " & Err.Description & vbCrLf & _
           "Шаблон: " & templatePath, vbCritical
End Sub

Private Sub ReplaceWordPlaceholders(doc As Object, emp As Object)
    ' Заменяет плейсхолдеры в документе Word данными сотрудника
    
    ' Стандартные замены
    Call ReplaceInDocument(doc, "{ФИО}", emp("ФИО"))
    Call ReplaceInDocument(doc, "{Должность}", emp("Должность"))
    
    ' Замены для всех колонок
${Object.entries(config.input_structure?.columns || {}).map(([key, col]: [string, any]) => 
    `    Call ReplaceInDocument(doc, "{${col.name}}", emp("${col.name}"))`
  ).join('\n')}
    
    ' Системные замены
    Call ReplaceInDocument(doc, "{Дата}", Format(Now(), "dd.mm.yyyy"))
    Call ReplaceInDocument(doc, "{Год}", Format(Now(), "yyyy"))
    Call ReplaceInDocument(doc, "{Организация}", CFG_Get("Наименование_Работодателя"))
    Call ReplaceInDocument(doc, "{ИНН}", CFG_Get("ИНН_Работодателя"))
    
    ${config.features.calculated_placeholders ? 'Call ReplaceCalculatedPlaceholders(doc, emp)' : ''}
End Sub

Private Sub ReplaceInDocument(doc As Object, placeholder As String, value As String)
    ' Заменяет плейсхолдер в документе
    With doc.Range.Find
        .Text = placeholder
        .Replacement.Text = value
        .Forward = True
        .Wrap = 1 ' wdFindContinue
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = False
        .MatchSoundsLike = False
        .MatchAllWordForms = False
        .Execute Replace:=2 ' wdReplaceAll
    End With
End Sub`
}

function generateModUtils(config: any): string {
  return `'
' ===================================================================
' modUtils - Вспомогательные функции
' ===================================================================

Option Explicit

Public Function UTIL_FileExists(filePath As String) As Boolean
    ' Проверяет существование файла
    UTIL_FileExists = (Dir(filePath) <> "")
End Function

Public Function UTIL_FolderExists(folderPath As String) As Boolean
    ' Проверяет существование папки
    UTIL_FolderExists = (Dir(folderPath, vbDirectory) <> "")
End Function

Public Sub UTIL_CreateFolder(folderPath As String)
    ' Создает папку и все родительские папки при необходимости
    If Not UTIL_FolderExists(folderPath) Then
        Dim parentPath As String
        parentPath = UTIL_GetDirectoryName(folderPath)
        
        If parentPath <> folderPath Then
            Call UTIL_CreateFolder(parentPath)
        End If
        
        MkDir folderPath
    End If
End Sub

Public Function UTIL_GetDirectoryName(filePath As String) As String
    ' Возвращает путь к директории файла
    Dim pos As Long
    pos = InStrRev(filePath, "\\")
    
    If pos > 0 Then
        UTIL_GetDirectoryName = Left(filePath, pos - 1)
    Else
        UTIL_GetDirectoryName = ""
    End If
End Function

Public Function UTIL_GetFileName(filePath As String) As String
    ' Возвращает имя файла без пути
    Dim pos As Long
    pos = InStrRev(filePath, "\\")
    
    If pos > 0 Then
        UTIL_GetFileName = Right(filePath, Len(filePath) - pos)
    Else
        UTIL_GetFileName = filePath
    End If
End Function

Public Function UTIL_FormatDate(dateValue As Variant, Optional formatString As String = "dd.mm.yyyy") As String
    ' Форматирует дату
    If IsDate(dateValue) Then
        UTIL_FormatDate = Format(CDate(dateValue), formatString)
    Else
        UTIL_FormatDate = ""
    End If
End Function

Public Function UTIL_CleanFileName(fileName As String) As String
    ' Очищает имя файла от недопустимых символов
    Dim cleanName As String
    cleanName = fileName
    
    ' Заменяем недопустимые символы
    cleanName = Replace(cleanName, "/", "_")
    cleanName = Replace(cleanName, "\\", "_")
    cleanName = Replace(cleanName, ":", "_")
    cleanName = Replace(cleanName, "*", "_")
    cleanName = Replace(cleanName, "?", "_")
    cleanName = Replace(cleanName, """", "_")
    cleanName = Replace(cleanName, "<", "_")
    cleanName = Replace(cleanName, ">", "_")
    cleanName = Replace(cleanName, "|", "_")
    
    UTIL_CleanFileName = cleanName
End Function`
}

function generateModRegistry(config: any): string {
  return `'
' ===================================================================
' modRegistry - Управление реестром документов
' ===================================================================

Option Explicit

Public Sub UpdateRegistrySheet(emp As Object)
    ' Обновляет реестр документов новой записью
    
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Dim registrySheetName As String
    registrySheetName = CFG_Get("Лист_Реестр")
    
    ' Проверяем существование листа
    Set ws = Nothing
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(registrySheetName)
    On Error GoTo ErrorHandler
    
    If ws Is Nothing Then
        ' Создаем лист реестра
        Set ws = ThisWorkbook.Worksheets.Add
        ws.Name = registrySheetName
        Call CreateRegistryHeaders(ws)
    End If
    
    ' Находим следующую свободную строку
    Dim nextRow As Long
    nextRow = ws.Cells(ws.Rows.Count, 1).End(-4162).Row + 1 ' xlUp = -4162
    
    ' Добавляем запись
    ws.Cells(nextRow, 1).Value = nextRow - 1 ' Номер записи
    ws.Cells(nextRow, 2).Value = Format(Now(), "dd.mm.yyyy")
    ws.Cells(nextRow, 3).Value = emp("ФИО")
    ws.Cells(nextRow, 4).Value = emp("Должность")
    ws.Cells(nextRow, 5).Value = "Создан пакет документов"
    ws.Cells(nextRow, 6).Value = "${config.client?.name || 'Организация'}"
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Ошибка обновления реестра: " & Err.Description, vbExclamation
End Sub

Private Sub CreateRegistryHeaders(ws As Worksheet)
    ' Создает заголовки для листа реестра
    ws.Cells(1, 1).Value = "№"
    ws.Cells(1, 2).Value = "Дата"
    ws.Cells(1, 3).Value = "ФИО"
    ws.Cells(1, 4).Value = "Должность"
    ws.Cells(1, 5).Value = "Действие"
    ws.Cells(1, 6).Value = "Организация"
    
    ' Форматирование заголовков
    With ws.Range("A1:F1")
        .Font.Bold = True
        .Interior.Color = RGB(200, 200, 200)
        .Borders.Weight = 2
    End With
End Sub`
}

function generateModTraining(config: any): string {
  const trainingTypes = config.training_structure?.types || []
  
  return `'
' ===================================================================
' modTraining - Управление листом обучения
' ===================================================================

Option Explicit

Public Sub UpdateTrainingSheet(emp As Object)
    ' Обновляет лист обучения записями о различных видах обучения
    
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Dim trainingSheetName As String
    trainingSheetName = CFG_Get("Лист_Обучение")
    
    ' Проверяем существование листа
    Set ws = Nothing
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(trainingSheetName)
    On Error GoTo ErrorHandler
    
    If ws Is Nothing Then
        ' Создаем лист обучения
        Set ws = ThisWorkbook.Worksheets.Add
        ws.Name = trainingSheetName
        Call CreateTrainingHeaders(ws)
    End If
    
${trainingTypes.map((type: any, index: number) => `
    ' ${type.name}
    Call AddTrainingRecord(ws, emp, "${type.name}", ${type.period}, ${type.offset_days})`).join('')}
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Ошибка обновления листа обучения: " & Err.Description, vbExclamation
End Sub

Private Sub AddTrainingRecord(ws As Worksheet, emp As Object, trainingType As String, periodDays As Long, offsetDays As Long)
    ' Добавляет запись об обучении
    
    ' Находим следующую свободную строку
    Dim nextRow As Long
    nextRow = ws.Cells(ws.Rows.Count, 1).End(-4162).Row + 1 ' xlUp = -4162
    
    Dim hireDate As Date
    If IsDate(emp("${config.input_structure?.columns?.hire_date?.name || 'Дата приёма'}")) Then
        hireDate = CDate(emp("${config.input_structure?.columns?.hire_date?.name || 'Дата приёма'}"))
    Else
        hireDate = Now()
    End If
    
    ' Рассчитываем даты
    Dim trainingDate As Date
    Dim nextTrainingDate As Date
    
    trainingDate = DateAdd("d", offsetDays, hireDate)
    
    If periodDays > 0 Then
        nextTrainingDate = DateAdd("d", periodDays, trainingDate)
    Else
        nextTrainingDate = trainingDate
    End If
    
    ' Заполняем строку
    ws.Cells(nextRow, 1).Value = emp("ФИО")
    ws.Cells(nextRow, 2).Value = emp("Должность")
    ws.Cells(nextRow, 3).Value = trainingType
    ws.Cells(nextRow, 4).Value = Format(trainingDate, "dd.mm.yyyy")
    If periodDays > 0 Then
        ws.Cells(nextRow, 5).Value = Format(nextTrainingDate, "dd.mm.yyyy")
        ws.Cells(nextRow, 6).Value = periodDays & " дней"
    Else
        ws.Cells(nextRow, 5).Value = "Однократно"
        ws.Cells(nextRow, 6).Value = "-"
    End If
    ws.Cells(nextRow, 7).Value = Format(Now(), "dd.mm.yyyy")
End Sub

Private Sub CreateTrainingHeaders(ws As Worksheet)
    ' Создает заголовки для листа обучения
    ws.Cells(1, 1).Value = "ФИО сотрудника"
    ws.Cells(1, 2).Value = "Должность"
    ws.Cells(1, 3).Value = "Вид обучения"
    ws.Cells(1, 4).Value = "Дата обучения"
    ws.Cells(1, 5).Value = "Следующее обучение"
    ws.Cells(1, 6).Value = "Периодичность"
    ws.Cells(1, 7).Value = "Дата создания записи"
    
    ' Форматирование заголовков
    With ws.Range("A1:G1")
        .Font.Bold = True
        .Interior.Color = RGB(200, 200, 200)
        .Borders.Weight = 2
    End With
    
    ' Автоширина колонок
    ws.Columns("A:G").AutoFit
End Sub`
}

function generateModMedical(config: any): string {
  return `'
' ===================================================================
' modMedical - Управление листом медосмотров
' ===================================================================

Option Explicit

Public Sub UpdateMedicalSheet(emp As Object)
    ' Обновляет лист медосмотров
    
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Dim medicalSheetName As String
    medicalSheetName = CFG_Get("Лист_Медосмотр")
    
    ' Проверяем существование листа
    Set ws = Nothing
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(medicalSheetName)
    On Error GoTo ErrorHandler
    
    If ws Is Nothing Then
        ' Создаем лист медосмотров
        Set ws = ThisWorkbook.Worksheets.Add
        ws.Name = medicalSheetName
        Call CreateMedicalHeaders(ws)
    End If
    
    ' Находим следующую свободную строку
    Dim nextRow As Long
    nextRow = ws.Cells(ws.Rows.Count, 1).End(-4162).Row + 1 ' xlUp = -4162
    
    ' Заполняем данные
    ws.Cells(nextRow, 1).Value = emp("ФИО")
    ws.Cells(nextRow, 2).Value = emp("Должность")
    ws.Cells(nextRow, 3).Value = Format(Now(), "dd.mm.yyyy")
    ws.Cells(nextRow, 4).Value = Format(DateAdd("yyyy", 1, Now()), "dd.mm.yyyy")
    ws.Cells(nextRow, 5).Value = "Годен"
    ws.Cells(nextRow, 6).Value = Format(Now(), "dd.mm.yyyy")
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Ошибка обновления листа медосмотров: " & Err.Description, vbExclamation
End Sub

Private Sub CreateMedicalHeaders(ws As Worksheet)
    ' Создает заголовки для листа медосмотров
    ws.Cells(1, 1).Value = "ФИО сотрудника"
    ws.Cells(1, 2).Value = "Должность"
    ws.Cells(1, 3).Value = "Дата медосмотра"
    ws.Cells(1, 4).Value = "Действителен до"
    ws.Cells(1, 5).Value = "Статус"
    ws.Cells(1, 6).Value = "Дата создания записи"
    
    ' Форматирование заголовков
    With ws.Range("A1:F1")
        .Font.Bold = True
        .Interior.Color = RGB(200, 200, 200)
        .Borders.Weight = 2
    End With
End Sub`
}

function generateModJournals(config: any): string {
  return `'
' ===================================================================
' modJournals - Управление журналами инструктажей
' ===================================================================

Option Explicit

Public Sub UpdateJournalSheets(emp As Object)
    ' Обновляет журналы инструктажей
    
    Call UpdateJournal_Primary(emp)
    Call UpdateJournal_Repeat(emp)
    Call UpdateJournal_Safety(emp)
End Sub

Private Sub UpdateJournal_Primary(emp As Object)
    ' Журнал первичных инструктажей
    Dim ws As Worksheet
    Set ws = GetOrCreateJournalSheet("Журнал_Первичные", "Журнал первичных инструктажей")
    
    Dim nextRow As Long
    nextRow = ws.Cells(ws.Rows.Count, 1).End(-4162).Row + 1
    
    ws.Cells(nextRow, 1).Value = nextRow - 1
    ws.Cells(nextRow, 2).Value = Format(Now(), "dd.mm.yyyy")
    ws.Cells(nextRow, 3).Value = emp("ФИО")
    ws.Cells(nextRow, 4).Value = emp("Должность")
    ws.Cells(nextRow, 5).Value = "Первичный инструктаж по охране труда"
    ws.Cells(nextRow, 6).Value = "Проведен"
End Sub

Private Sub UpdateJournal_Repeat(emp As Object)
    ' Журнал повторных инструктажей
    Dim ws As Worksheet
    Set ws = GetOrCreateJournalSheet("Журнал_Повторные", "Журнал повторных инструктажей")
    
    Dim nextRow As Long
    nextRow = ws.Cells(ws.Rows.Count, 1).End(-4162).Row + 1
    
    ws.Cells(nextRow, 1).Value = nextRow - 1
    ws.Cells(nextRow, 2).Value = Format(DateAdd("d", 180, Now()), "dd.mm.yyyy")
    ws.Cells(nextRow, 3).Value = emp("ФИО")
    ws.Cells(nextRow, 4).Value = emp("Должность")
    ws.Cells(nextRow, 5).Value = "Повторный инструктаж (через 6 месяцев)"
    ws.Cells(nextRow, 6).Value = "Запланирован"
End Sub

Private Sub UpdateJournal_Safety(emp As Object)
    ' Журнал по электробезопасности
    Dim ws As Worksheet
    Set ws = GetOrCreateJournalSheet("Журнал_ЭБ", "Журнал по электробезопасности")
    
    Dim nextRow As Long
    nextRow = ws.Cells(ws.Rows.Count, 1).End(-4162).Row + 1
    
    ws.Cells(nextRow, 1).Value = nextRow - 1
    ws.Cells(nextRow, 2).Value = Format(DateAdd("yyyy", 1, Now()), "dd.mm.yyyy")
    ws.Cells(nextRow, 3).Value = emp("ФИО")
    ws.Cells(nextRow, 4).Value = emp("Должность")
    ws.Cells(nextRow, 5).Value = "Обучение по электробезопасности"
    ws.Cells(nextRow, 6).Value = "Запланировано"
End Sub

Private Function GetOrCreateJournalSheet(sheetName As String, title As String) As Worksheet
    ' Получает лист журнала или создает новый
    Set GetOrCreateJournalSheet = Nothing
    
    On Error Resume Next
    Set GetOrCreateJournalSheet = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    
    If GetOrCreateJournalSheet Is Nothing Then
        Set GetOrCreateJournalSheet = ThisWorkbook.Worksheets.Add
        GetOrCreateJournalSheet.Name = sheetName
        
        ' Создаем заголовки
        With GetOrCreateJournalSheet
            .Cells(1, 1).Value = title
            .Range("A1:F1").Merge
            .Range("A1").Font.Bold = True
            .Range("A1").Font.Size = 14
            .Range("A1").HorizontalAlignment = -4108 ' xlCenter
            
            .Cells(3, 1).Value = "№"
            .Cells(3, 2).Value = "Дата"
            .Cells(3, 3).Value = "ФИО"
            .Cells(3, 4).Value = "Должность"
            .Cells(3, 5).Value = "Тип инструктажа"
            .Cells(3, 6).Value = "Статус"
            
            .Range("A3:F3").Font.Bold = True
            .Range("A3:F3").Interior.Color = RGB(200, 200, 200)
        End With
    End If
End Function`
}

function generateModEISOT(config: any): string {
  return `'
' ===================================================================
' modEISOT - Экспорт в формат ЕИСОТ XML
' ===================================================================

Option Explicit

Public Sub ExportToEISOT()
    ' Экспортирует данные в формат ЕИСОТ XML
    
    On Error GoTo ErrorHandler
    
    Dim xmlContent As String
    xmlContent = CreateEISOTXML()
    
    Dim filePath As String
    filePath = CFG_Get("Путь_Документы") & "\\EISOT_Export_" & Format(Now(), "yyyy-mm-dd_hh-nn-ss") & ".xml"
    
    ' Сохраняем XML файл
    Call SaveTextFile(filePath, xmlContent)
    
    MsgBox "Экспорт в ЕИСОТ завершен!" & vbCrLf & _
           "Файл: " & filePath, vbInformation, "Экспорт ЕИСОТ"
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Ошибка экспорта ЕИСОТ: " & Err.Description, vbCritical
End Sub

Private Function CreateEISOTXML() As String
    ' Создает XML в формате ЕИСОТ
    
    Dim xml As String
    xml = "<?xml version=""1.0"" encoding=""utf-8""?>" & vbCrLf
    xml = xml & "<EisotData>" & vbCrLf
    xml = xml & "  <Organization>" & vbCrLf
    xml = xml & "    <Name>" & CFG_Get("Наименование_Работодателя") & "</Name>" & vbCrLf
    xml = xml & "    <INN>" & CFG_Get("ИНН_Работодателя") & "</INN>" & vbCrLf
    xml = xml & "    <ExportDate>" & Format(Now(), "yyyy-mm-dd") & "</ExportDate>" & vbCrLf
    xml = xml & "  </Organization>" & vbCrLf
    xml = xml & "  <Employees>" & vbCrLf
    
    ' Добавляем данные сотрудников (пример)
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(CFG_Get("Лист_Сотрудники"))
    
    Dim row As Long
    For row = ${config.input_structure?.data_rows?.[0] || 3} To ${config.input_structure?.data_rows?.[1] || 7}
        If Trim(ws.Cells(row, "${config.input_structure?.columns?.fio?.pos || 'B'}").Value) <> "" Then
            xml = xml & "    <Employee>" & vbCrLf
            xml = xml & "      <FIO>" & ws.Cells(row, "${config.input_structure?.columns?.fio?.pos || 'B'}").Value & "</FIO>" & vbCrLf
            xml = xml & "      <Position>" & ws.Cells(row, "${config.input_structure?.columns?.position?.pos || 'C'}").Value & "</Position>" & vbCrLf
            xml = xml & "      <ExportDate>" & Format(Now(), "yyyy-mm-dd") & "</ExportDate>" & vbCrLf
            xml = xml & "    </Employee>" & vbCrLf
        End If
    Next row
    
    xml = xml & "  </Employees>" & vbCrLf
    xml = xml & "</EisotData>"
    
    CreateEISOTXML = xml
End Function

Private Sub SaveTextFile(filePath As String, content As String)
    ' Сохраняет текстовый файл
    Dim fileNum As Integer
    fileNum = FreeFile
    
    Open filePath For Output As #fileNum
    Print #fileNum, content
    Close #fileNum
End Sub`
}

function generateModFormulas(config: any): string {
  return `'
' ===================================================================
' modFormulas - Вычисляемые плейсхолдеры
' ===================================================================

Option Explicit

Public Sub ReplaceCalculatedPlaceholders(doc As Object, emp As Object)
    ' Заменяет вычисляемые плейсхолдеры в документе
    
    ' Возрастные расчеты
    If emp("${config.input_structure?.columns?.birth_date?.name || 'Дата рождения'}") <> "" Then
        Dim age As Long
        age = DateDiff("yyyy", CDate(emp("${config.input_structure?.columns?.birth_date?.name || 'Дата рождения'}")), Now())
        Call ReplaceInDocument(doc, "{Возраст}", CStr(age))
        Call ReplaceInDocument(doc, "{ВозрастЛет}", CStr(age) & " лет")
    End If
    
    ' Стаж работы
    If emp("${config.input_structure?.columns?.hire_date?.name || 'Дата приёма'}") <> "" Then
        Dim workYears As Long
        Dim workMonths As Long
        Dim hireDate As Date
        hireDate = CDate(emp("${config.input_structure?.columns?.hire_date?.name || 'Дата приёма'}"))
        
        workYears = DateDiff("yyyy", hireDate, Now())
        workMonths = DateDiff("m", hireDate, Now()) - (workYears * 12)
        
        Call ReplaceInDocument(doc, "{СтажГоды}", CStr(workYears))
        Call ReplaceInDocument(doc, "{СтажМесяцы}", CStr(workMonths))
        Call ReplaceInDocument(doc, "{СтажПолный}", CStr(workYears) & " лет " & CStr(workMonths) & " месяцев")
    End If
    
    ' Даты обучения и инструктажей
    Dim today As Date
    today = Now()
    
    Call ReplaceInDocument(doc, "{ДатаОТ}", Format(DateAdd("d", 4, today), "dd.mm.yyyy"))
    Call ReplaceInDocument(doc, "{ДатаИОТ}", Format(today, "dd.mm.yyyy"))
    Call ReplaceInDocument(doc, "{ДатаЭБ}", Format(DateAdd("yyyy", 1, today), "dd.mm.yyyy"))
    Call ReplaceInDocument(doc, "{ДатаПовторный}", Format(DateAdd("d", 180, today), "dd.mm.yyyy"))
    
    ' Номера протоколов (автоинкремент)
    Call ReplaceInDocument(doc, "{НомерПротокола}", GenerateProtocolNumber())
    
    ' Текущий год и месяц
    Call ReplaceInDocument(doc, "{ТекущийГод}", Format(Now(), "yyyy"))
    Call ReplaceInDocument(doc, "{ТекущийМесяц}", Format(Now(), "mm"))
    Call ReplaceInDocument(doc, "{ТекущийМесяцТекст}", Format(Now(), "mmmm"))
End Sub

Private Function GenerateProtocolNumber() As String
    ' Генерирует уникальный номер протокола
    Dim protocolNum As String
    protocolNum = Format(Now(), "yyyy") & "-" & Format(Now(), "mm") & "-" & _
                  Format(Int(Rnd() * 9000) + 1000, "0000")
    GenerateProtocolNumber = protocolNum
End Function`
}