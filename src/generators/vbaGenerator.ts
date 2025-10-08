import { normalizeEnhancedConfig, getColumnPos, getColumnName, hasColumn, generateVBAColumnAssignments } from './configNormalizer'

function obsoleteNormalizeEnhancedConfig(config: any) {
  // Handle legacy client format
  if (typeof config.client === 'string') {
    const clientName = config.client
    config.client = { name: clientName }
  } else {
    config.client = config.client || {}
  }
  config.client.name = config.client.name || 'ООО "ГТК-ДВ"'
  config.client.inn = config.client.inn || '7708294400'
  config.client.industry = config.client.industry || 'mining'

  // Ensure all required objects exist
  config.features = config.features || {}
  config.settings = config.settings || {}
  config.sheets = config.sheets || {}
  config.paths = config.paths || {}
  config.input_structure = config.input_structure || { columns: {}, data_rows: [3, 7] }
  config.documents = config.documents || []
  config.training_structure = config.training_structure || { types: [] }
  config.folder_structure = config.folder_structure || { employee_folders: [] }

  // Normalize paths
  config.paths.templates = config.paths.templates || 'C:\\Шаблоны'
  config.paths.employees = config.paths.employees || 'C:\\Сотрудники'
  config.paths.training = config.paths.training || 'C:\\Обучение'
  config.paths.instructions = config.paths.instructions || 'C:\\Инструктажи и стажировка'
  config.paths.docs = config.paths.docs || 'C:\\Документы'
  config.paths.journals = config.paths.journals || 'C:\\Инструктажи и ЭБ'

  // Normalize column structure - handle both old and new formats
  if (!config.input_structure.columns.flag || typeof config.input_structure.columns.flag === 'string') {
    // Old format - convert to new format
    const oldColumns = config.input_structure.columns
    config.input_structure.columns = {
      flag: { pos: oldColumns.flag || 'A', name: 'Флаг' },
      fio: { pos: oldColumns.fio || 'B', name: 'ФИО' },
      position: { pos: oldColumns.position || 'C', name: 'Должность' },
      department: { pos: oldColumns.department || 'D', name: 'Подразделение' },
      hire_date: { pos: oldColumns.hire_date || 'E', name: 'Дата приёма' },
      birth_date: { pos: oldColumns.birth_date || 'F', name: 'Дата рождения' }
    }
  }

  // Ensure sheets have default names
  config.sheets.input_name = config.sheets.input_name || 'Сотрудники'
  config.sheets.training_name = config.sheets.training_name || 'Обучение'
  config.sheets.medical_name = config.sheets.medical_name || 'Медосмотр'
  config.sheets.registry_name = config.sheets.registry_name || 'Реестр'

  // Default documents if empty
  if (!config.documents || config.documents.length === 0) {
    config.documents = [
      { type: 'ОТ', name: 'Охрана труда', templates_by_role: false, enabled: true },
      { type: 'ИОТ', name: 'Инструкция по охране труда', templates_by_role: true, enabled: true },
      { type: 'Первичный инструктаж', name: 'Первичный инструктаж по ОТ', templates_by_role: false, enabled: true },
      { type: 'Электробезопасность', name: 'Электробезопасность', templates_by_role: false, enabled: true }
    ]
  }

  // Default training types if empty
  if (!config.training_structure.types || config.training_structure.types.length === 0) {
    config.training_structure.types = [
      { name: 'Первичный инструктаж', period: 0, offset_days: 0 },
      { name: 'Повторный инструктаж', period: 180, offset_days: 0 },
      { name: 'Стажировка', period: 0, offset_days: 3 },
      { name: 'Обучение ОТ', period: 1095, offset_days: 30 },
      { name: 'Электробезопасность', period: 365, offset_days: 365 }
    ]
  }

  // Default employee folders if empty
  if (!config.folder_structure.employee_folders || config.folder_structure.employee_folders.length === 0) {
    config.folder_structure.employee_folders = [
      'Инструктажи',
      'Обучение по ОТ',
      'Медосмотр',
      'Документы',
      'Стажировка'
    ]
  }

  return config
}

export async function generateVBAModules(config: any) {
  // Normalize configuration for enhanced features
  config = normalizeEnhancedConfig(config)
  
  const modules: Record<string, string> = {}
  
  // Always generate core modules
  modules['modMain.bas'] = generateModMain(config)
  modules['modConfig.bas'] = generateModConfig(config)
  modules['modWordManager.bas'] = generateModWordManager(config)
  modules['modUtils.bas'] = generateModUtils(config)
  
  // Optional modules based on features
  if (config.features.registry) {
    modules['modRegistry.bas'] = generateModRegistry(config)
  }
  
  if (config.features.training_sheet) {
    modules['modTraining.bas'] = generateModTraining(config)
  }
  
  if (config.features.medical_sheet) {
    modules['modMedical.bas'] = generateModMedical(config)
  }
  
  if (config.features.journals) {
    modules['modJournals.bas'] = generateModJournals(config)
  }
  
  if (config.features.eisot_xml) {
    modules['modEISOT.bas'] = generateModEISOT(config)
  }
  
  if (config.features.calculated_placeholders) {
    modules['modFormulas.bas'] = generateModFormulas(config)
  }
  
  return modules
}

function generateModMain(config: any): string {
  const clientName = config.client?.name || "DAF Client"
  const inputSheet = config.sheets?.input_name || "Сотрудники"
  const flagCol = getColumnPos(config, 'flag', 'A')
  const fioCol = getColumnPos(config, 'fio', 'B')
  const positionCol = getColumnPos(config, 'position', 'C')
  const dataRowStart = config.input_structure?.data_rows?.[0] || 3
  const dataRowEnd = config.input_structure?.data_rows?.[1] || 7
  
  // Get enabled documents
  const enabledDocs = config.documents?.filter((doc: any) => doc.enabled !== false) || []
  const docTypes = enabledDocs.map((doc: any) => doc.type).join(', ')
  
  return `' === modMain.bas ===
' Описание: Главный оркестратор системы автоматизации документооборота
' Автор: DAF Generator v2.0
' Дата: ${new Date().toISOString().split('T')[0]}
' Конфигурация: ${clientName}

Option Explicit

' === ПУБЛИЧНЫЕ МАКРОСЫ (вызываются кнопками) ===

Public Sub Создать()
    ' Главный макрос: создание полного пакета документов
    ' 1. Загружает данные из листа "${inputSheet}" (строки ${config.input_structure?.data_rows?.[0] || 3}-${config.input_structure?.data_rows?.[1] || 7})
    ' 2. Для каждого сотрудника (где флаг ${flagCol}="1" или все, если флагов нет):
    '    - Определяет шаблоны по должности
    '    - Создаёт документы (${config.documents?.map(d => d.type).join(', ') || 'ОТ, ИОТ, инструктажи'})
    '    - Обновляет листы (${config.features.training_sheet ? 'Обучение, ' : ''}${config.features.medical_sheet ? 'Медосмотр, ' : ''}${config.features.registry ? 'Реестр' : ''})
    ' 3. Показывает итоговое сообщение
    
    On Error GoTo ErrorHandler
    
    Application.ScreenUpdating = False
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("${inputSheet}")
    
    Dim employees As Collection
    Set employees = LoadEmployees(ws)
    
    Dim processedCount As Long
    processedCount = 0
    
    Dim emp As Object
    For Each emp In employees
        ProcessEmployee emp
        processedCount = processedCount + 1
    Next emp
    
    Application.ScreenUpdating = True
    
    MsgBox "Готово! Обработано сотрудников: " & processedCount, vbInformation, "Система автоматизации"
    
    Exit Sub
    
ErrorHandler:
    Application.ScreenUpdating = True
    MsgBox "Ошибка: " & Err.Description, vbCritical, "Система автоматизации"
End Sub

${config.features.journals ? `
Public Sub СоздатьЖурналыОбщие()
    ' Создание общих журналов (несколько сотрудников в одном файле)
    ' - Уплотняет отмеченных сотрудников в {{ФИО1}}, {{ФИО2}}...
    ' - Скрывает лишние строки белым цветом
    
    On Error GoTo ErrorHandler
    
    Application.ScreenUpdating = False
    
    ' Реализация создания общих журналов
    Call Journals_Group
    
    Application.ScreenUpdating = True
    MsgBox "Общие журналы созданы!", vbInformation
    
    Exit Sub
    
ErrorHandler:
    Application.ScreenUpdating = True
    MsgBox "Ошибка создания журналов: " & Err.Description, vbCritical
End Sub

Public Sub СоздатьЖурналыОтдельные()
    ' Создание отдельных журналов (по одному файлу на сотрудника)
    
    On Error GoTo ErrorHandler
    
    Application.ScreenUpdating = False
    
    ' Реализация создания отдельных журналов
    Call Journals_Single
    
    Application.ScreenUpdating = True
    MsgBox "Отдельные журналы созданы!", vbInformation
    
    Exit Sub
    
ErrorHandler:
    Application.ScreenUpdating = True
    MsgBox "Ошибка создания журналов: " & Err.Description, vbCritical
End Sub
` : ''}

Public Sub ПротоколИОТ()
    ' Отдельная кнопка: создаёт только Протокол ИОТ + Электробезопасность
    ' Обновляет лист "Обучение" (только строку "ИОТ,ЭБ")
    
    On Error GoTo ErrorHandler
    
    Application.ScreenUpdating = False
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("${inputSheet}")
    
    Dim employees As Collection
    Set employees = LoadEmployees(ws)
    
    Dim processedCount As Long
    processedCount = 0
    
    Dim emp As Object
    For Each emp In employees
        ProcessEmployeeIOT emp
        processedCount = processedCount + 1
    Next emp
    
    Application.ScreenUpdating = True
    
    MsgBox "Протоколы ИОТ созданы! Обработано сотрудников: " & processedCount, vbInformation
    
    Exit Sub
    
ErrorHandler:
    Application.ScreenUpdating = True
    MsgBox "Ошибка: " & Err.Description, vbCritical
End Sub

' === ВНУТРЕННИЕ ФУНКЦИИ ===

Private Function LoadEmployees(ws As Worksheet) As Collection
    ' Читает лист "${inputSheet}", возвращает коллекцию объектов EmployeeData
    
    Set LoadEmployees = New Collection
    
    Dim startRow As Long: startRow = ${config.input_structure?.data_rows?.[0] || 3}
    Dim endRow As Long: endRow = ${config.input_structure?.data_rows?.[1] || 7}
    
    Dim flagCol As String: flagCol = "${getColumnPos(config, 'flag', 'A')}"
    Dim fioCol As String: fioCol = "${getColumnPos(config, 'fio', 'E')}"
    Dim positionCol As String: positionCol = "${getColumnPos(config, 'position', 'F')}"
    ${hasColumn(config, 'conduct_date') ? `Dim conductDateCol As String: conductDateCol = "${getColumnPos(config, 'conduct_date')}"` : ''}
    ${hasColumn(config, 'shift') ? `Dim shiftCol As String: shiftCol = "${getColumnPos(config, 'shift')}"` : ''}
    ${hasColumn(config, 'internship_days') ? `Dim internshipDaysCol As String: internshipDaysCol = "${getColumnPos(config, 'internship_days')}"` : ''}
    ${hasColumn(config, 'department') ? `Dim departmentCol As String: departmentCol = "${getColumnPos(config, 'department')}"` : ''}
    ${hasColumn(config, 'birth_date') ? `Dim birthDateCol As String: birthDateCol = "${getColumnPos(config, 'birth_date')}"` : ''}
    ${hasColumn(config, 'snils') ? `Dim snilsCol As String: snilsCol = "${getColumnPos(config, 'snils')}"` : ''}
    ${hasColumn(config, 'medical_exam') ? `Dim medicalExamCol As String: medicalExamCol = "${getColumnPos(config, 'medical_exam')}"` : ''}
    ${hasColumn(config, 'psych_exam') ? `Dim psychExamCol As String: psychExamCol = "${getColumnPos(config, 'psych_exam')}"` : ''}
    
    Dim i As Long
    For i = startRow To endRow
        ' Проверяем флаг отбора (если есть)
        If Len(flagCol) > 0 Then
            If ws.Range(flagCol & i).Value <> "1" Then
                GoTo NextRow
            End If
        End If
        
        ' Проверяем наличие ФИО
        If Len(Trim(ws.Range(fioCol & i).Value)) = 0 Then
            GoTo NextRow
        End If
        
        ' Создаем объект сотрудника
        Dim emp As Object
        Set emp = CreateObject("Scripting.Dictionary")
        
        ' Обязательные поля
        emp("ФИО") = Trim(ws.Range(fioCol & i).Value)
        emp("Должность") = Trim(ws.Range(positionCol & i).Value)
        
        ' Условные поля (только если колонки существуют)
        ${hasColumn(config, 'conduct_date') ? `emp("ДатаПроведения") = ws.Range(conductDateCol & i).Value` : 'emp("ДатаПроведения") = Date'}
        ${hasColumn(config, 'shift') ? `emp("Вахта") = Trim(ws.Range(shiftCol & i).Value)` : 'emp("Вахта") = "1"'}
        ${hasColumn(config, 'internship_days') ? `emp("ДнейСтажировки") = ws.Range(internshipDaysCol & i).Value` : 'emp("ДнейСтажировки") = 0'}
        ${hasColumn(config, 'department') ? `emp("Отдел") = Trim(ws.Range(departmentCol & i).Value)` : 'emp("Отдел") = ""'}
        ${hasColumn(config, 'birth_date') ? `emp("ДатаРождения") = ws.Range(birthDateCol & i).Value` : ''}
        ${hasColumn(config, 'snils') ? `emp("СНИЛС") = Trim(ws.Range(snilsCol & i).Value)` : ''}
        ${hasColumn(config, 'medical_exam') ? `emp("Медосмотр") = ws.Range(medicalExamCol & i).Value` : ''}
        ${hasColumn(config, 'psych_exam') ? `emp("ПсихОсв") = ws.Range(psychExamCol & i).Value` : ''}
        
        LoadEmployees.Add emp
        
NextRow:
    Next i
End Function

Private Sub ProcessEmployee(emp As Object)
    ' Обработка одного сотрудника:
    ' 1. Создание папок
    ' 2. Создание документов
    ' 3. Обновление листов
    
    Dim wordApp As Object
    Set wordApp = GetWordApp()
    
    ' Создаем папки
    Call CreateEmployeeFolders(emp)
    
${config.documents?.map((doc: any) => {
    if (doc.enabled) {
      return `    ' Создаем документ: ${doc.type}
    Call CreateDocument_${(doc.code || doc.type || doc.name || 'Document').replace(/[^a-zA-Z0-9]/g, '')}(emp, wordApp)`
    }
  }).join('\n') || '    \' Документы не выбраны'}
    
${config.features.training_sheet ? '    \' Обновляем лист "Обучение"\n    Call TRAIN_Upsert(emp("ФИО"), emp("Вахта"), emp("ДатаПроведения"), emp("ДатаПроведения"))' : ''}

${config.features.medical_sheet ? '    \' Обновляем лист "Медосмотр"\n    Call MED_Upsert(emp("ФИО"), emp("Вахта"), emp("Должность"), emp("ДатаПроведения"), emp("ДатаПроведения"))' : ''}
    
    ReleaseWordApp
End Sub

Private Sub ProcessEmployeeIOT(emp As Object)
    ' Обработка сотрудника только для ИОТ
    
    Dim wordApp As Object
    Set wordApp = GetWordApp()
    
    ' Создаем папки
    Call CreateEmployeeFolders(emp)
    
    ' Создаем только ИОТ документы
    Call CreateDocument_ПротоколИОТ(emp, wordApp)
    
${config.features.training_sheet ? '    \' Обновляем только ИОТ в листе "Обучение"\n    Call TRAIN_Upsert(emp("ФИО"), emp("Вахта"), emp("ДатаПроведения"), Empty)' : ''}
    
    ReleaseWordApp
End Sub

Private Sub CreateEmployeeFolders(emp As Object)
    ' Создает структуру папок для сотрудника
    
    Dim basePath As String
    basePath = CFG_GetPath("FOLDER_EMPLOYEE", emp)
    
    EnsureFolder basePath
    EnsureFolder CFG_GetPath("FOLDER_TRAINING", emp)
    EnsureFolder CFG_GetPath("FOLDER_INSTRUCTIONS", emp)
    EnsureFolder CFG_GetPath("FOLDER_DOCS", emp)
End Sub

${config.documents?.map((doc: any) => {
    if (!doc.enabled) return ''
    
    const safeName = (doc.code || doc.type || doc.name || 'Document').replace(/[^a-zA-Z0-9]/g, '')
    return `
Private Sub CreateDocument_${safeName}(emp As Object, wordApp As Object)
    ' Создание документа: ${doc.type}
    
    Dim templatePath As String
    ${doc.templates_by_role ? 
      `templatePath = CFG_ResolveTemplate("${doc.type}", emp("Должность"))
    If Len(templatePath) = 0 Then Exit Sub` :
      `templatePath = CFG_Get("Путь_Шаблоны") & "\\" & "${doc.type}.docx"`
    }
    
    Dim outputPath As String
    outputPath = CFG_GetPath("FOLDER_TRAINING", emp) & "\\" & "${doc.type} - " & SafeFileName(emp("ФИО")) & " - " & Format(emp("ДатаПроведения"), "dd.mm.yyyy") & ".docx"
    
    ' Создаем документ
    CreateDocument templatePath, outputPath, emp
    
${config.features.registry && (doc.type.includes('Протокол') || doc.type.includes('Protocol')) ? 
  `    ' Добавляем в реестр
    Dim regNumber As String
    regNumber = NextRegistryNumber("${doc.type.includes('ИОТ') || doc.type.includes('IOT') ? 'ИОТ' : 'ОТ'}", Format(emp("ДатаПроведения"), "dd.mm.yyyy"))
    Call RegistryAdd("${doc.type.includes('ИОТ') || doc.type.includes('IOT') ? 'ИОТ' : 'ОТ'}", Format(emp("ДатаПроведения"), "dd.mm.yyyy"), "${doc.type}", emp("ФИО"), regNumber)` : 
  ''
}
End Sub`
  }).join('\n') || ''}

' === ГЕНЕРИРОВАНО DAF Generator v2.0 ===
' Дата генерации: ${new Date().toISOString()}
' Клиент: ${clientName}
`
}

function generateModConfig(config: any): string {
  return `' === modConfig.bas ===
' Описание: Конфигурация системы - чтение настроек из листа "Ключи"
' Автор: DAF Generator v2.0
' Дата: ${new Date().toISOString().split('T')[0]}

Option Explicit

' Кэш настроек для оптимизации производительности
Private configCache As Object

Public Function CFG_Get(key As String, Optional defaultValue As Variant) As Variant
    ' Универсальная функция получения настройки
    ' Ищет ключ в листе "Ключи" (таблица F:G)
    ' Примеры ключей:
    '   "ОТ_Смещение_дней" → 4
    '   "Путь_Шаблоны" → "Шаблон"
    '   "ЕИСОТ_Диапазон_Excel" → "A10:A20"
    
    On Error GoTo ErrorHandler
    
    ' Инициализируем кэш при первом вызове
    If configCache Is Nothing Then
        Set configCache = CreateObject("Scripting.Dictionary")
        LoadConfigCache
    End If
    
    ' Проверяем кэш
    If configCache.Exists(key) Then
        CFG_Get = configCache(key)
        Exit Function
    End If
    
    ' Возвращаем значение по умолчанию, если не найдено
    If Not IsMissing(defaultValue) Then
        CFG_Get = defaultValue
    Else
        CFG_Get = ""
    End If
    
    Exit Function
    
ErrorHandler:
    If Not IsMissing(defaultValue) Then
        CFG_Get = defaultValue
    Else
        CFG_Get = ""
    End If
End Function

Private Sub LoadConfigCache()
    ' Загружает все настройки из листа "Ключи" в кэш
    
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("${config.sheets?.keys || 'Ключи'}")
    
    ' Читаем таблицу основных настроек (F:G)
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "F").End(xlUp).Row
    
    Dim i As Long
    For i = 2 To lastRow
        Dim key As String, value As Variant
        key = Trim(ws.Cells(i, "F").Value)
        value = ws.Cells(i, "G").Value
        
        If Len(key) > 0 Then
            configCache(key) = value
        End If
    Next i
    
    ' Устанавливаем значения по умолчанию
    SetDefaultConfig
    
    Exit Sub
    
ErrorHandler:
    ' В случае ошибки устанавливаем минимальную конфигурацию
    SetDefaultConfig
End Sub

Private Sub SetDefaultConfig()
    ' Устанавливает значения по умолчанию из конфигурации генератора
    
    If Not configCache.Exists("ОТ_Смещение_дней") Then configCache("ОТ_Смещение_дней") = ${config.settings?.ot_offset_days || 4}
    If Not configCache.Exists("ИОТ_Использовать_стажировку") Then configCache("ИОТ_Использовать_стажировку") = ${config.settings?.iot_use_internship ? 'TRUE' : 'FALSE'}
    If Not configCache.Exists("ИОТ_Смещение_дней") Then configCache("ИОТ_Смещение_дней") = ${config.settings?.iot_offset_days || 0}
    If Not configCache.Exists("ЭБ_Смещение_от_ИОТ_дней") Then configCache("ЭБ_Смещение_от_ИОТ_дней") = ${config.settings?.eb_offset_days || 365}
    If Not configCache.Exists("Путь_Шаблоны") Then configCache("Путь_Шаблоны") = "${config.paths?.templates || 'Шаблон'}"
    If Not configCache.Exists("Путь_Сотрудники") Then configCache("Путь_Сотрудники") = "${config.paths?.employees || 'Сотрудники'}"
    If Not configCache.Exists("ИНН_Работодателя") Then configCache("ИНН_Работодателя") = "${config.client?.inn || ''}"
    If Not configCache.Exists("Наименование_Работодателя") Then configCache("Наименование_Работодателя") = "${config.client?.name || ''}"
End Sub

Public Function CFG_GetPath(pathVar As String, context As Object) As String
    ' Строит путь к папке из таблицы "Структура папок"
    ' pathVar: "FOLDER_TRAINING", "FOLDER_EMPLOYEE"
    ' context: Dictionary с плейсхолдерами ({{ФИО}})
    ' Возвращает: "C:\\Проекты\\Сотрудники\\Иванов И.И.\\Обучение"
    
    On Error GoTo ErrorHandler
    
    Select Case pathVar
        Case "FOLDER_EMPLOYEE"
            CFG_GetPath = CFG_Get("Путь_Сотрудники") & "\\\\" & SafeFileName(context("ФИО"))
        Case "FOLDER_TRAINING"
            CFG_GetPath = CFG_GetPath("FOLDER_EMPLOYEE", context) & "\\\\${config.paths?.training || 'Обучение'}"
        Case "FOLDER_INSTRUCTIONS"
            CFG_GetPath = CFG_GetPath("FOLDER_EMPLOYEE", context) & "\\\\${config.paths?.instructions || 'Инструктажи и стажировка'}"
        Case "FOLDER_DOCS"
            CFG_GetPath = CFG_GetPath("FOLDER_EMPLOYEE", context) & "\\\\${config.paths?.docs || 'Документы'}"
        Case Else
            CFG_GetPath = ""
    End Select
    
    Exit Function
    
ErrorHandler:
    CFG_GetPath = ""
End Function

Public Function CFG_ResolveTemplate(docType As String, role As String) As String
    ' Выбор шаблона по должности из таблицы "Выбор шаблонов" (O:Q)
    ' docType: "ПротоколОТ", "ЛистОзнакомления", "ExcelПротокол"
    ' role: "Водитель автомобиля..."
    ' Возвращает: "Протокол ОТп.docx" или "" если не найдено
    
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("${config.sheets?.keys || 'Ключи'}")
    
    ' Ищем в таблице выбора шаблонов (столбцы O:Q)
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "O").End(xlUp).Row
    
    Dim normalizedRole As String
    normalizedRole = Norm(role)
    
    Dim bestMatch As String
    Dim bestPriority As Long
    bestPriority = 0
    
    Dim i As Long
    For i = 2 To lastRow
        Dim configDocType As String, mask As String, template As String
        configDocType = Trim(ws.Cells(i, "O").Value)
        mask = Trim(ws.Cells(i, "P").Value)
        template = Trim(ws.Cells(i, "Q").Value)
        
        If configDocType = docType And Len(template) > 0 Then
            Dim priority As Long
            priority = GetMaskPriority(mask, normalizedRole)
            
            If priority > bestPriority Then
                bestMatch = template
                bestPriority = priority
            End If
        End If
    Next i
    
    If Len(bestMatch) > 0 Then
        CFG_ResolveTemplate = CFG_Get("Путь_Шаблоны") & "\\\\" & bestMatch
    Else
        CFG_ResolveTemplate = ""
    End If
    
    Exit Function
    
ErrorHandler:
    CFG_ResolveTemplate = ""
End Function

Private Function GetMaskPriority(mask As String, role As String) As Long
    ' Определяет приоритет совпадения маски с должностью
    ' Точное совпадение = 100
    ' Маска с * = 50
    ' Маска "*" (любая) = 10
    ' Нет совпадения = 0
    
    If mask = "*" Then
        GetMaskPriority = 10
        Exit Function
    End If
    
    If InStr(mask, "*") = 0 Then
        ' Точное совпадение
        If Norm(mask) = role Then
            GetMaskPriority = 100
        Else
            GetMaskPriority = 0
        End If
        Exit Function
    End If
    
    ' Маска с *
    If role Like Norm(mask) Then
        GetMaskPriority = 50
    Else
        GetMaskPriority = 0
    End If
End Function

' === ГЕНЕРИРОВАНО DAF Generator v2.0 ===`
}

function generateModWordManager(config: any): string {
  return `' === modWordManager.bas ===
' Описание: Управление Word - единый экземпляр для всех операций (оптимизация скорости)
' Автор: DAF Generator v2.0
' Дата: ${new Date().toISOString().split('T')[0]}

Option Explicit

' Глобальные переменные для управления Word
Private m_WordApp As Object
Private m_RefCount As Long

Public Function GetWordApp() As Object
    ' Создаёт Word при первом вызове, затем возвращает существующий
    ' Увеличивает счётчик ссылок
    
    On Error GoTo ErrorHandler
    
    If m_WordApp Is Nothing Then
        Set m_WordApp = CreateObject("Word.Application")
        m_WordApp.Visible = False
        m_WordApp.DisplayAlerts = False
    End If
    
    m_RefCount = m_RefCount + 1
    Set GetWordApp = m_WordApp
    
    Exit Function
    
ErrorHandler:
    ' Если не удалось создать Word, возвращаем Nothing
    Set GetWordApp = Nothing
End Function

Public Sub ReleaseWordApp()
    ' Уменьшает счётчик ссылок
    ' Закрывает Word, когда счётчик = 0
    
    m_RefCount = m_RefCount - 1
    
    If m_RefCount <= 0 Then
        CloseWordApp
    End If
End Sub

Private Sub CloseWordApp()
    ' Закрывает Word принудительно
    
    On Error Resume Next
    
    If Not m_WordApp Is Nothing Then
        m_WordApp.Quit False
        Set m_WordApp = Nothing
    End If
    
    m_RefCount = 0
End Sub

Public Function CreateDocument(templatePath As String, outputPath As String, _
                               data As Object) As Boolean
    ' Универсальная функция создания документа:
    ' 1. Копирует шаблон в outputPath (с автоинкрементом " - копия N")
    ' 2. Открывает в Word
    ' 3. Заменяет плейсхолдеры {{ключ}} на значения из data
    ' 4. Обрабатывает условные блоки {{#IF...}}
    ' 5. Сохраняет и закрывает
    
    On Error GoTo ErrorHandler
    
    CreateDocument = False
    
    ' Проверяем существование шаблона
    If Dir(templatePath) = "" Then
        Debug.Print "Шаблон не найден: " & templatePath
        Exit Function
    End If
    
    ' Получаем уникальный путь для выходного файла
    Dim uniquePath As String
    uniquePath = GetUniqueFilePath(outputPath)
    
    ' Копируем шаблон
    FileCopy templatePath, uniquePath
    
    ' Получаем Word
    Dim wordApp As Object
    Set wordApp = GetWordApp()
    If wordApp Is Nothing Then Exit Function
    
    ' Открываем документ
    Dim doc As Object
    Set doc = wordApp.Documents.Open(uniquePath)
    
    ' Заменяем плейсхолдеры
    ReplacePlaceholdersInDoc doc, data
    
    ' Сохраняем и закрываем
    doc.Save
    doc.Close False
    
    CreateDocument = True
    
    Exit Function
    
ErrorHandler:
    On Error Resume Next
    If Not doc Is Nothing Then doc.Close False
    CreateDocument = False
    Debug.Print "Ошибка создания документа: " & Err.Description
End Function

Private Sub ReplacePlaceholdersInDoc(doc As Object, data As Object)
    ' Заменяет плейсхолдеры {{ключ}} в документе Word
    
    On Error Resume Next
    
    ' Применяем вычисляемые плейсхолдеры
${config.features.calculated_placeholders ? '    CALC_ApplyAll data' : '    \' Вычисляемые плейсхолдеры отключены'}
    
    ' Заменяем в основном тексте
    Dim key As Variant
    For Each key In data.Keys
        Dim placeholder As String
        placeholder = "{{" & key & "}}"
        
        Dim value As String
        If IsDate(data(key)) Then
            value = Format(data(key), "dd.mm.yyyy")
        Else
            value = CStr(data(key))
        End If
        
        With doc.Content.Find
            .Text = placeholder
            .Replacement.Text = value
            .Execute Replace:=2 ' wdReplaceAll
        End With
    Next key
    
    ' Заменяем в колонтитулах
    ReplacePlaceholdersInHeadersFooters doc, data
End Sub

Private Sub ReplacePlaceholdersInHeadersFooters(doc As Object, data As Object)
    ' Заменяет плейсхолдеры в колонтитулах
    
    On Error Resume Next
    
    Dim section As Object
    For Each section In doc.Sections
        ' Headers
        Dim header As Object
        For Each header In section.Headers
            If header.Exists Then
                ReplacePlaceholdersInRange header.Range, data
            End If
        Next header
        
        ' Footers  
        Dim footer As Object
        For Each footer In section.Footers
            If footer.Exists Then
                ReplacePlaceholdersInRange footer.Range, data
            End If
        Next footer
    Next section
End Sub

Private Sub ReplacePlaceholdersInRange(rng As Object, data As Object)
    ' Заменяет плейсхолдеры в указанном диапазоне
    
    On Error Resume Next
    
    Dim key As Variant
    For Each key In data.Keys
        Dim placeholder As String
        placeholder = "{{" & key & "}}"
        
        Dim value As String
        If IsDate(data(key)) Then
            value = Format(data(key), "dd.mm.yyyy")
        Else
            value = CStr(data(key))
        End If
        
        With rng.Find
            .Text = placeholder
            .Replacement.Text = value
            .Execute Replace:=2 ' wdReplaceAll
        End With
    Next key
End Sub

' === ГЕНЕРИРОВАНО DAF Generator v2.0 ===`
}

function generateModUtils(config: any): string {
  return `' === modUtils.bas ===
' Описание: Утилиты - общие вспомогательные функции
' Автор: DAF Generator v2.0
' Дата: ${new Date().toISOString().split('T')[0]}

Option Explicit

Public Function Norm(s As String) As String
    ' Нормализация текста: нижний регистр, ё→е, убрать лишние пробелы
    
    Dim result As String
    result = Trim(LCase(s))
    
    ' Заменяем ё на е
    result = Replace(result, "ё", "е")
    
    ' Убираем множественные пробелы
    Do While InStr(result, "  ") > 0
        result = Replace(result, "  ", " ")
    Loop
    
    Norm = result
End Function

Public Function FindCol(ws As Worksheet, headerText As String) As Long
    ' Поиск колонки по заголовку (проверяет строки 1-3)
    ' Использует нормализацию и частичное совпадение
    
    Dim normalizedHeader As String
    normalizedHeader = Norm(headerText)
    
    Dim col As Long
    Dim row As Long
    
    For row = 1 To 3
        For col = 1 To 20 ' Проверяем первые 20 колонок
            Dim cellValue As String
            cellValue = Norm(ws.Cells(row, col).Value)
            
            If Len(cellValue) > 0 And InStr(cellValue, normalizedHeader) > 0 Then
                FindCol = col
                Exit Function
            End If
        Next col
    Next row
    
    FindCol = 0 ' Не найдено
End Function

Public Sub EnsureFolder(path As String)
    ' Создаёт папку (рекурсивно), если её нет
    
    On Error GoTo ErrorHandler
    
    If Dir(path, vbDirectory) <> "" Then Exit Sub
    
    ' Создаем родительскую папку рекурсивно
    Dim parentPath As String
    parentPath = Left(path, InStrRev(path, "\\") - 1)
    
    If Len(parentPath) > 3 Then ' Не корневая папка диска
        EnsureFolder parentPath
    End If
    
    MkDir path
    
    Exit Sub
    
ErrorHandler:
    ' Игнорируем ошибки (папка может уже существовать)
End Sub

Public Function SafeFileName(s As String) As String
    ' Очищает имя файла от недопустимых символов
    ' \\ / : * ? " < > | → заменяются на пробел
    
    Dim result As String
    result = s
    
    Dim invalidChars As Variant
    invalidChars = Array("\\", "/", ":", "*", "?", """", "<", ">", "|")
    
    Dim i As Long
    For i = LBound(invalidChars) To UBound(invalidChars)
        result = Replace(result, invalidChars(i), " ")
    Next i
    
    ' Убираем множественные пробелы и обрезаем
    Do While InStr(result, "  ") > 0
        result = Replace(result, "  ", " ")
    Loop
    
    SafeFileName = Trim(result)
End Function

Public Function GetUniqueFilePath(basePath As String) As String
    ' Возвращает уникальный путь:
    ' file.docx → file - копия.docx → file - копия 2.docx
    
    If Dir(basePath) = "" Then
        GetUniqueFilePath = basePath
        Exit Function
    End If
    
    Dim pathPart As String, extension As String
    Dim dotPos As Long
    dotPos = InStrRev(basePath, ".")
    
    If dotPos > 0 Then
        pathPart = Left(basePath, dotPos - 1)
        extension = Mid(basePath, dotPos)
    Else
        pathPart = basePath
        extension = ""
    End If
    
    Dim copyPath As String
    copyPath = pathPart & " - копия" & extension
    
    If Dir(copyPath) = "" Then
        GetUniqueFilePath = copyPath
        Exit Function
    End If
    
    Dim counter As Long
    counter = 2
    
    Do
        copyPath = pathPart & " - копия " & counter & extension
        If Dir(copyPath) = "" Then
            GetUniqueFilePath = copyPath
            Exit Function
        End If
        counter = counter + 1
    Loop While counter < 1000 ' Защита от бесконечного цикла
    
    ' Если не удалось найти уникальное имя
    GetUniqueFilePath = pathPart & " - " & Format(Now, "yyyymmdd_hhnnss") & extension
End Function

Public Function ReplacePlaceholders(text As String, data As Object) As String
    ' Заменяет {{ключ}} на значения из Dictionary
    
    Dim result As String
    result = text
    
    Dim key As Variant
    For Each key In data.Keys
        Dim placeholder As String
        placeholder = "{{" & key & "}}"
        
        Dim value As String
        If IsDate(data(key)) Then
            value = Format(data(key), "dd.mm.yyyy")
        ElseIf IsNumeric(data(key)) Then
            value = CStr(data(key))
        Else
            value = CStr(data(key))
        End If
        
        result = Replace(result, placeholder, value)
    Next key
    
    ReplacePlaceholders = result
End Function

Public Function ParseFIO(fullName As String) As Object
    ' Разбирает ФИО на составляющие
    ' Возвращает Dictionary с ключами: Фамилия, Имя, Отчество
    
    Set ParseFIO = CreateObject("Scripting.Dictionary")
    
    Dim parts As Variant
    parts = Split(Trim(fullName), " ")
    
    ParseFIO("Фамилия") = ""
    ParseFIO("Имя") = ""
    ParseFIO("Отчество") = ""
    
    If UBound(parts) >= 0 Then ParseFIO("Фамилия") = Trim(parts(0))
    If UBound(parts) >= 1 Then ParseFIO("Имя") = Trim(parts(1))
    If UBound(parts) >= 2 Then ParseFIO("Отчество") = Trim(parts(2))
End Function

' === ГЕНЕРИРОВАНО DAF Generator v2.0 ===`
}

function generateModRegistry(config: any): string {
  return `' === modRegistry.bas ===
' Описание: Реестр протоколов - управление нумерацией протоколов ОТ/ИОТ с годовой сериализацией
' Автор: DAF Generator v2.0
' Дата: ${new Date().toISOString().split('T')[0]}

Option Explicit

Public Function NextRegistryNumber(kind As String, dateRus As String) As String
    ' kind: "ОТ" или "ИОТ"
    ' dateRus: "25.12.2025"
    ' Возвращает: "13/2025"
    ' 
    ' Алгоритм:
    ' 1. Извлекает год из dateRus
    ' 2. Синхронизируется с реестром (учитывает ручные правки)
    ' 3. Инкрементирует счётчик для серии "РеестрПротоколов_{kind}"
    ' 4. Возвращает N/YYYY
    
    On Error GoTo ErrorHandler
    
    Dim year As Long
    year = CLng(Right(dateRus, 4))
    
    ' Синхронизируем счётчик с реестром
    Call EnsureSeriesCounterMatchesMax(kind, year)
    
    ' Получаем следующий номер
    Dim nextNumber As Long
    nextNumber = GetNextSeriesNumber(kind, year)
    
    NextRegistryNumber = nextNumber & "/" & year
    
    Exit Function
    
ErrorHandler:
    NextRegistryNumber = "1/" & Format(Now, "yyyy")
    Debug.Print "Ошибка генерации номера реестра: " & Err.Description
End Function

Public Sub RegistryAdd(kind As String, dateRus As String, title As String, _
                       fio As String, number As String)
    ' Добавляет запись в реестр (лист "${config.sheets?.registry || 'Реестр номеров протоколов'}")
    ' Не трогает счётчики (номер уже сформирован)
    
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Set ws = GetOrCreateSheet("${config.sheets?.registry || 'Реестр номеров протоколов'}")
    
    ' Создаем заголовки при первом использовании
    If ws.Cells(1, 1).Value = "" Then
        ws.Cells(1, 1).Value = "Дата протокола"
        ws.Cells(1, 2).Value = "Номер протокола"
        ws.Cells(1, 3).Value = "Вид обучения"
        ws.Cells(1, 4).Value = "ФИО"
        
        ' Форматируем заголовки
        With ws.Range("A1:D1")
            .Font.Bold = True
            .Interior.Color = RGB(220, 230, 241)
        End With
    End If
    
    ' Находим следующую пустую строку
    Dim nextRow As Long
    nextRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    
    ' Добавляем запись
    ws.Cells(nextRow, 1).Value = dateRus
    ws.Cells(nextRow, 2).Value = number
    ws.Cells(nextRow, 3).Value = title
    ws.Cells(nextRow, 4).Value = fio
    
    Exit Sub
    
ErrorHandler:
    Debug.Print "Ошибка добавления в реестр: " & Err.Description
End Sub

Public Sub СинхронизироватьСчётчики()
    ' Публичный макрос: приводит счётчики в соответствие с реестром
    ' Используется при ручном исправлении номеров в реестре
    
    On Error GoTo ErrorHandler
    
    Application.ScreenUpdating = False
    
    Call SyncAllCounters
    
    Application.ScreenUpdating = True
    
    MsgBox "Счётчики синхронизированы с реестром!", vbInformation
    
    Exit Sub
    
ErrorHandler:
    Application.ScreenUpdating = True
    MsgBox "Ошибка синхронизации: " & Err.Description, vbCritical
End Sub

Private Sub EnsureSeriesCounterMatchesMax(kind As String, year As Long)
    ' Автоматическая синхронизация перед выдачей номера
    ' Находит максимальный N в реестре для kind/year
    ' Устанавливает счётчик = max(N)
    
    On Error Resume Next
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("${config.sheets?.registry || 'Реестр номеров протоколов'}")
    If ws Is Nothing Then Exit Sub
    
    ' Ищем максимальный номер в реестре для данного вида и года
    Dim maxNumber As Long
    maxNumber = 0
    
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    Dim i As Long
    For i = 2 To lastRow
        Dim regDate As String, regNumber As String, regKind As String
        regDate = Trim(ws.Cells(i, 1).Value)
        regNumber = Trim(ws.Cells(i, 2).Value)
        regKind = Trim(ws.Cells(i, 3).Value)
        
        ' Проверяем год
        If Right(regDate, 4) = CStr(year) Then
            ' Проверяем вид протокола
            If (kind = "ОТ" And InStr(regKind, "ОТ") > 0 And InStr(regKind, "ИОТ") = 0) Or _
               (kind = "ИОТ" And InStr(regKind, "ИОТ") > 0) Then
                
                ' Извлекаем номер
                Dim numberPart As Long
                If InStr(regNumber, "/") > 0 Then
                    numberPart = CLng(Left(regNumber, InStr(regNumber, "/") - 1))
                    If numberPart > maxNumber Then maxNumber = numberPart
                End If
            End If
        End If
    Next i
    
    ' Устанавливаем счётчик
    Call SetSeriesCounter(kind, year, maxNumber)
End Sub

Private Function GetNextSeriesNumber(kind As String, year As Long) As Long
    ' Получает и инкрементирует счётчик для серии
    
    Dim ws As Worksheet
    Set ws = GetOrCreateSheet("Счётчики", True) ' Скрытый лист
    
    ' Создаем заголовки при первом использовании
    If ws.Cells(1, 1).Value = "" Then
        ws.Cells(1, 1).Value = "Ключ"
        ws.Cells(1, 2).Value = "Год"
        ws.Cells(1, 3).Value = "Текущее"
        ws.Cells(1, 4).Value = "Обновлено"
        
        With ws.Range("A1:D1")
            .Font.Bold = True
            .Interior.Color = RGB(220, 230, 241)
        End With
    End If
    
    Dim seriesKey As String
    seriesKey = "РеестрПротоколов_" & kind
    
    ' Ищем существующую запись
    Dim foundRow As Long
    foundRow = FindCounterRow(ws, seriesKey, year)
    
    Dim currentValue As Long
    
    If foundRow > 0 Then
        ' Обновляем существующую запись
        currentValue = ws.Cells(foundRow, 3).Value + 1
        ws.Cells(foundRow, 3).Value = currentValue
        ws.Cells(foundRow, 4).Value = Now
    Else
        ' Создаем новую запись
        currentValue = 1
        Dim nextRow As Long
        nextRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
        
        ws.Cells(nextRow, 1).Value = seriesKey
        ws.Cells(nextRow, 2).Value = year
        ws.Cells(nextRow, 3).Value = currentValue
        ws.Cells(nextRow, 4).Value = Now
    End If
    
    GetNextSeriesNumber = currentValue
End Function

Private Sub SetSeriesCounter(kind As String, year As Long, value As Long)
    ' Устанавливает значение счётчика
    
    Dim ws As Worksheet
    Set ws = GetOrCreateSheet("Счётчики", True)
    
    Dim seriesKey As String
    seriesKey = "РеестрПротоколов_" & kind
    
    Dim foundRow As Long
    foundRow = FindCounterRow(ws, seriesKey, year)
    
    If foundRow > 0 Then
        ws.Cells(foundRow, 3).Value = value
        ws.Cells(foundRow, 4).Value = Now
    End If
End Sub

Private Function FindCounterRow(ws As Worksheet, seriesKey As String, year As Long) As Long
    ' Находит строку счётчика по ключу и году
    
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    Dim i As Long
    For i = 2 To lastRow
        If ws.Cells(i, 1).Value = seriesKey And ws.Cells(i, 2).Value = year Then
            FindCounterRow = i
            Exit Function
        End If
    Next i
    
    FindCounterRow = 0
End Function

Private Function GetOrCreateSheet(sheetName As String, Optional hidden As Boolean = False) As Worksheet
    ' Получает лист по имени или создаёт новый
    
    On Error Resume Next
    Set GetOrCreateSheet = ThisWorkbook.Worksheets(sheetName)
    
    If GetOrCreateSheet Is Nothing Then
        Set GetOrCreateSheet = ThisWorkbook.Worksheets.Add
        GetOrCreateSheet.Name = sheetName
        
        If hidden Then
            GetOrCreateSheet.Visible = xlSheetHidden
        End If
    End If
    
    On Error GoTo 0
End Function

Private Sub SyncAllCounters()
    ' Синхронизирует все счётчики с реестром
    
    Call EnsureSeriesCounterMatchesMax("ОТ", CLng(Format(Now, "yyyy")))
    Call EnsureSeriesCounterMatchesMax("ИОТ", CLng(Format(Now, "yyyy")))
    
    ' Также синхронизируем прошлые годы, если есть записи
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("${config.sheets?.registry || 'Реестр номеров протоколов'}")
    If ws Is Nothing Then Exit Sub
    
    ' Находим все уникальные годы в реестре
    Dim years As Object
    Set years = CreateObject("Scripting.Dictionary")
    
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    Dim i As Long
    For i = 2 To lastRow
        Dim regDate As String
        regDate = Trim(ws.Cells(i, 1).Value)
        If Len(regDate) >= 4 Then
            Dim yearStr As String
            yearStr = Right(regDate, 4)
            If IsNumeric(yearStr) Then
                years(yearStr) = True
            End If
        End If
    Next i
    
    ' Синхронизируем каждый год
    Dim year As Variant
    For Each year In years.Keys
        Call EnsureSeriesCounterMatchesMax("ОТ", CLng(year))
        Call EnsureSeriesCounterMatchesMax("ИОТ", CLng(year))
    Next year
End Sub

' === ГЕНЕРИРОВАНО DAF Generator v2.0 ===`
}

function generateModTraining(config: any): string {
  if (!config.features.training_sheet) return ''
  
  return `' === modTraining.bas ===
' Описание: Управление листом "Обучение" (5 видов обучения с разными сроками)
' Автор: DAF Generator v2.0
' Дата: ${new Date().toISOString().split('T')[0]}

Option Explicit

Public Sub TRAIN_Upsert(fio As String, shift As String, dateIOT As Variant, _
                        dateOT As Variant)
    ' Создаёт/обновляет 5 строк для сотрудника
    ' dateIOT: заполняет только "ИОТ,ЭБ"
    ' dateOT: заполняет "ПП,СИЗ,ВФ" и "ОТ - модуль В"
    ' Для "Удостоверение A III" и "Доп.Квалификация" оставляет дату пустой
    '
    ' Формулы:
    ' F (Годен до) = ДАТА(ГОД(D)+E; МЕСЯЦ(D); ДЕНЬ(D))
    ' G (Осталось дней) = ЕСЛИ(D<>""; F-$N$1; "")
    ' N1 = СЕГОДНЯ()
    
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Set ws = GetOrCreateSheet("${config.sheets?.training || 'Обучение'}")
    
    ' Создаем заголовки при первом использовании
    If ws.Cells(1, 1).Value = "" Then
        Call CreateTrainingHeaders(ws)
    End If
    
    ' Обновляем формулу текущей даты
    ws.Range("N1").Formula = "=СЕГОДНЯ()"
    
    ' Массив видов обучения с их сроками
    Dim trainingTypes As Variant
    trainingTypes = Array( _
        Array("ИОТ,ЭБ", 1), _
        Array("ПП,СИЗ,ВФ", 3), _
        Array("ОТ - модуль В", 1), _
        Array("Удостоверение A III", 10), _
        Array("Доп.Квалификация (пишем тут если есть)", 0) _
    )
    
    Dim i As Long
    For i = LBound(trainingTypes) To UBound(trainingTypes)
        Dim trainingType As String
        Dim termYears As Long
        trainingType = trainingTypes(i)(0)
        termYears = trainingTypes(i)(1)
        
        ' Находим или создаем строку для этого вида обучения
        Dim row As Long
        row = FindTrainingRow(ws, fio, trainingType)
        
        If row = 0 Then
            ' Создаем новую строку
            row = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
            ws.Cells(row, 1).Value = shift ' Вахта
            ws.Cells(row, 2).Value = fio ' Сотрудник
            ws.Cells(row, 3).Value = trainingType ' Вид обучения
            ws.Cells(row, 5).Value = termYears ' Срок (лет)
        End If
        
        ' Заполняем дату проверки в зависимости от типа
        Dim checkDate As Variant
        Select Case trainingType
            Case "ИОТ,ЭБ"
                If Not IsEmpty(dateIOT) Then checkDate = dateIOT
            Case "ПП,СИЗ,ВФ", "ОТ - модуль В"
                If Not IsEmpty(dateOT) Then checkDate = dateOT
            Case Else
                ' Для остальных типов дату не устанавливаем автоматически
                checkDate = Empty
        End Select
        
        If Not IsEmpty(checkDate) Then
            ws.Cells(row, 4).Value = checkDate ' Дата проверки
        End If
        
        ' Устанавливаем формулы
        If termYears > 0 Then
            ' Формула "Годен до": ДАТА(ГОД(D)+E;МЕСЯЦ(D);ДЕНЬ(D))
            ws.Cells(row, 6).Formula = "=ЕСЛИ(D" & row & "<>"""";ДАТА(ГОД(D" & row & ")+E" & row & ";МЕСЯЦ(D" & row & ");ДЕНЬ(D" & row & "));"""")"
        End If
        
        ' Формула "Осталось дней": ЕСЛИ(D<>""; F-$N$1; "")
        ws.Cells(row, 7).Formula = "=ЕСЛИ(D" & row & "<>"""";F" & row & "-$N$1;"""")"
    Next i
    
    Exit Sub
    
ErrorHandler:
    Debug.Print "Ошибка обновления обучения для " & fio & ": " & Err.Description
End Sub

Private Function FindTrainingRow(ws As Worksheet, fio As String, _
                                 kind As String) As Long
    ' Поиск существующей строки по ФИО + Вид обучения
    ' Использует нормализацию (ё→е, лишние пробелы)
    
    FindTrainingRow = 0
    
    Dim normalizedFio As String, normalizedKind As String
    normalizedFio = Norm(fio)
    normalizedKind = Norm(kind)
    
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    
    Dim i As Long
    For i = 2 To lastRow
        Dim rowFio As String, rowKind As String
        rowFio = Norm(ws.Cells(i, 2).Value)
        rowKind = Norm(ws.Cells(i, 3).Value)
        
        If rowFio = normalizedFio And rowKind = normalizedKind Then
            FindTrainingRow = i
            Exit Function
        End If
    Next i
End Function

Private Sub CreateTrainingHeaders(ws As Worksheet)
    ' Создает заголовки для листа обучения
    
    ws.Cells(1, 1).Value = "Вахта"
    ws.Cells(1, 2).Value = "Сотрудник"
    ws.Cells(1, 3).Value = "Вид обучения"
    ws.Cells(1, 4).Value = "Дата проверки"
    ws.Cells(1, 5).Value = "Срок (лет)"
    ws.Cells(1, 6).Value = "Годен до"
    ws.Cells(1, 7).Value = "Осталось дней"
    
    ' Форматируем заголовки
    With ws.Range("A1:G1")
        .Font.Bold = True
        .Interior.Color = RGB(220, 230, 241)
        .Borders.LineStyle = xlContinuous
    End With
    
    ' Устанавливаем ширину колонок
    ws.Columns("A:A").ColumnWidth = 8  ' Вахта
    ws.Columns("B:B").ColumnWidth = 25 ' Сотрудник
    ws.Columns("C:C").ColumnWidth = 35 ' Вид обучения
    ws.Columns("D:D").ColumnWidth = 12 ' Дата проверки
    ws.Columns("E:E").ColumnWidth = 10 ' Срок (лет)
    ws.Columns("F:F").ColumnWidth = 12 ' Годен до
    ws.Columns("G:G").ColumnWidth = 15 ' Осталось дней
    
    ' Устанавливаем формулу текущей даты
    ws.Range("N1").Formula = "=СЕГОДНЯ()"
    ws.Range("N1").NumberFormat = "dd.mm.yyyy"
End Sub

Private Function GetOrCreateSheet(sheetName As String) As Worksheet
    ' Получает лист по имени или создаёт новый
    
    On Error Resume Next
    Set GetOrCreateSheet = ThisWorkbook.Worksheets(sheetName)
    
    If GetOrCreateSheet Is Nothing Then
        Set GetOrCreateSheet = ThisWorkbook.Worksheets.Add
        GetOrCreateSheet.Name = sheetName
    End If
    
    On Error GoTo 0
End Function

' === ГЕНЕРИРОВАНО DAF Generator v2.0 ===`
}

function generateModMedical(config: any): string {
  if (!config.features.medical_sheet) return ''
  
  return `' === modMedical.bas ===
' Описание: Управление листом "Медосмотр" (сроки действия медосмотров)
' Автор: DAF Generator v2.0
' Дата: ${new Date().toISOString().split('T')[0]}

Option Explicit

Public Sub MED_Upsert(fio As String, shift As String, role As String, _
                      psyDate As Variant, medDate As Variant)
    ' Создаёт/обновляет строку для сотрудника
    ' Срок действия определяется по маскам из "Ключи" (I:J):
    '   *Учетчик* → 2 года
    '   *Водитель* → 1 год
    '   По умолчанию → 1 год
    '
    ' Формулы аналогичны modTraining (F, G)
    ' M1 = СЕГОДНЯ()
    
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Set ws = GetOrCreateSheet("${config.sheets?.medical || 'Медосмотр'}")
    
    ' Создаем заголовки при первом использовании
    If ws.Cells(1, 1).Value = "" Then
        Call CreateMedicalHeaders(ws)
    End If
    
    ' Обновляем формулу текущей даты
    ws.Range("M1").Formula = "=СЕГОДНЯ()"
    
    ' Находим или создаем строку для сотрудника
    Dim row As Long
    row = FindMedicalRow(ws, fio)
    
    If row = 0 Then
        ' Создаем новую строку
        row = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
        ws.Cells(row, 1).Value = shift ' Вахта
        ws.Cells(row, 2).Value = fio ' Сотрудник
    End If
    
    ' Заполняем даты
    If Not IsEmpty(psyDate) Then
        ws.Cells(row, 3).Value = psyDate ' Псих освед.
    End If
    
    If Not IsEmpty(medDate) Then
        ws.Cells(row, 4).Value = medDate ' Медосмотр
    End If
    
    ' Определяем срок по должности
    Dim termYears As Long
    termYears = GetTermYearsByRole(role)
    ws.Cells(row, 5).Value = termYears ' Срок (лет)
    
    ' Устанавливаем формулы
    ' Формула "Годен до": ДАТА(ГОД(D)+E;МЕСЯЦ(D);ДЕНЬ(D))
    ws.Cells(row, 6).Formula = "=ЕСЛИ(D" & row & "<>"""";ДАТА(ГОД(D" & row & ")+E" & row & ";МЕСЯЦ(D" & row & ");ДЕНЬ(D" & row & "));"""")"
    
    ' Формула "Осталось дней": ЕСЛИ(D<>""; F-$M$1; "")
    ws.Cells(row, 7).Formula = "=ЕСЛИ(D" & row & "<>"""";F" & row & "-$M$1;"""")"
    
    Exit Sub
    
ErrorHandler:
    Debug.Print "Ошибка обновления медосмотра для " & fio & ": " & Err.Description
End Sub

Private Function GetTermYearsByRole(role As String) As Long
    ' Читает таблицу "Ключи" (I:J): маска должности → срок в годах
    
    On Error GoTo ErrorHandler
    
    GetTermYearsByRole = 1 ' По умолчанию 1 год
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("${config.sheets?.keys || 'Ключи'}")
    If ws Is Nothing Then Exit Function
    
    Dim normalizedRole As String
    normalizedRole = Norm(role)
    
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "I").End(xlUp).Row
    
    Dim bestMatch As Long
    bestMatch = 1
    Dim bestPriority As Long
    bestPriority = 0
    
    Dim i As Long
    For i = 2 To lastRow
        Dim mask As String, years As Long
        mask = Trim(ws.Cells(i, "I").Value)
        years = ws.Cells(i, "J").Value
        
        If Len(mask) > 0 And years > 0 Then
            Dim priority As Long
            priority = GetRoleMaskPriority(mask, normalizedRole)
            
            If priority > bestPriority Then
                bestMatch = years
                bestPriority = priority
            End If
        End If
    Next i
    
    GetTermYearsByRole = bestMatch
    
    Exit Function
    
ErrorHandler:
    GetTermYearsByRole = 1
End Function

Private Function GetRoleMaskPriority(mask As String, role As String) As Long
    ' Определяет приоритет совпадения маски с должностью для медосмотра
    
    If mask = "*" Then
        GetRoleMaskPriority = 10
        Exit Function
    End If
    
    If InStr(mask, "*") = 0 Then
        ' Точное совпадение
        If Norm(mask) = role Then
            GetRoleMaskPriority = 100
        Else
            GetRoleMaskPriority = 0
        End If
        Exit Function
    End If
    
    ' Маска с *
    If role Like Norm(mask) Then
        GetRoleMaskPriority = 50
    Else
        GetRoleMaskPriority = 0
    End If
End Function

Private Function FindMedicalRow(ws As Worksheet, fio As String) As Long
    ' Поиск существующей строки по ФИО
    
    FindMedicalRow = 0
    
    Dim normalizedFio As String
    normalizedFio = Norm(fio)
    
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    
    Dim i As Long
    For i = 2 To lastRow
        Dim rowFio As String
        rowFio = Norm(ws.Cells(i, 2).Value)
        
        If rowFio = normalizedFio Then
            FindMedicalRow = i
            Exit Function
        End If
    Next i
End Function

Private Sub CreateMedicalHeaders(ws As Worksheet)
    ' Создает заголовки для листа медосмотра
    
    ws.Cells(1, 1).Value = "Вахта"
    ws.Cells(1, 2).Value = "Сотрудник"
    ws.Cells(1, 3).Value = "Псих освед."
    ws.Cells(1, 4).Value = "Медосмотр"
    ws.Cells(1, 5).Value = "Срок (лет)"
    ws.Cells(1, 6).Value = "Годен до"
    ws.Cells(1, 7).Value = "Осталось дней"
    
    ' Форматируем заголовки
    With ws.Range("A1:G1")
        .Font.Bold = True
        .Interior.Color = RGB(255, 230, 220)
        .Borders.LineStyle = xlContinuous
    End With
    
    ' Устанавливаем ширину колонок
    ws.Columns("A:A").ColumnWidth = 8  ' Вахта
    ws.Columns("B:B").ColumnWidth = 25 ' Сотрудник
    ws.Columns("C:C").ColumnWidth = 12 ' Псих освед.
    ws.Columns("D:D").ColumnWidth = 12 ' Медосмотр
    ws.Columns("E:E").ColumnWidth = 10 ' Срок (лет)
    ws.Columns("F:F").ColumnWidth = 12 ' Годен до
    ws.Columns("G:G").ColumnWidth = 15 ' Осталось дней
    
    ' Устанавливаем формулу текущей даты
    ws.Range("M1").Formula = "=СЕГОДНЯ()"
    ws.Range("M1").NumberFormat = "dd.mm.yyyy"
End Sub

Private Function GetOrCreateSheet(sheetName As String) As Worksheet
    ' Получает лист по имени или создаёт новый
    
    On Error Resume Next
    Set GetOrCreateSheet = ThisWorkbook.Worksheets(sheetName)
    
    If GetOrCreateSheet Is Nothing Then
        Set GetOrCreateSheet = ThisWorkbook.Worksheets.Add
        GetOrCreateSheet.Name = sheetName
    End If
    
    On Error GoTo 0
End Function

' === ГЕНЕРИРОВАНО DAF Generator v2.0 ===`
}

function generateModJournals(config: any): string {
  if (!config.features.journals) return ''
  
  return `' === modJournals.bas ===
' Описание: Журналы инструктажей - создание общих/отдельных журналов
' Автор: DAF Generator v2.0
' Дата: ${new Date().toISOString().split('T')[0]}

Option Explicit

Public Sub Journals_Group()
    ' Создание общих журналов (несколько сотрудников в одном файле)
    ' 1. Собирает данные отмеченных сотрудников (${config.input_structure?.columns?.flag || 'A'}="1")
    ' 2. Уплотняет в {{ФИО1}}..{{ФИО5}}, {{Должность1}}..{{Должность5}}
    ' 3. Создаёт документы из шаблонов:
    '    - Вводный инструктаж.docx
    '    - ГО и ЧС.docx
    '    - Пожарный инструктаж.docx
    ' 4. Скрывает строки после (cnt * 2), где cnt = количество сотрудников
    
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("${config.sheets?.input || 'Внос данных'}")
    
    Dim picked As Long
    Dim groupDict As Object
    Set groupDict = BuildGroupDict(ws, 5, picked) ' Максимум 5 сотрудников в группе
    
    If picked = 0 Then
        MsgBox "Нет отмеченных сотрудников для создания журналов!", vbExclamation
        Exit Sub
    End If
    
    Dim wordApp As Object
    Set wordApp = GetWordApp()
    
    ' Создаём журналы
    Call CreateGroupJournal("Вводный инструктаж", groupDict, picked, wordApp)
    Call CreateGroupJournal("ГО и ЧС", groupDict, picked, wordApp)
    Call CreateGroupJournal("Пожарный инструктаж", groupDict, picked, wordApp)
    
    ReleaseWordApp
    
    MsgBox "Общие журналы созданы! Сотрудников в группе: " & picked, vbInformation
    
    Exit Sub
    
ErrorHandler:
    ReleaseWordApp
    MsgBox "Ошибка создания общих журналов: " & Err.Description, vbCritical
End Sub

Public Sub Journals_Single()
    ' Создание отдельных журналов (по одному файлу на сотрудника)
    
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("${config.sheets?.input || 'Внос данных'}")
    
    Dim employees As Collection
    Set employees = LoadJournalEmployees(ws)
    
    If employees.Count = 0 Then
        MsgBox "Нет отмеченных сотрудников для создания журналов!", vbExclamation
        Exit Sub
    End If
    
    Dim wordApp As Object
    Set wordApp = GetWordApp()
    
    Dim emp As Object
    For Each emp In employees
        Call CreateSingleJournal("Вводный инструктаж", emp, wordApp)
        Call CreateSingleJournal("ГО и ЧС", emp, wordApp)
        Call CreateSingleJournal("Пожарный инструктаж", emp, wordApp)
    Next emp
    
    ReleaseWordApp
    
    MsgBox "Отдельные журналы созданы! Обработано сотрудников: " & employees.Count, vbInformation
    
    Exit Sub
    
ErrorHandler:
    ReleaseWordApp
    MsgBox "Ошибка создания отдельных журналов: " & Err.Description, vbCritical
End Sub

Private Function BuildGroupDict(ws As Worksheet, maxCnt As Long, _
                                ByRef picked As Long) As Object
    ' Собирает данные в Dictionary:
    ' {"ФИО1": "Иванов", "Должность1": "Водитель", ...}
    
    Set BuildGroupDict = CreateObject("Scripting.Dictionary")
    picked = 0
    
    Dim startRow As Long: startRow = ${config.input_structure?.data_rows?.[0] || 3}
    Dim endRow As Long: endRow = ${config.input_structure?.data_rows?.[1] || 7}
    
    Dim flagCol As String: flagCol = "${config.input_structure?.columns?.flag || 'A'}"
    Dim fioCol As String: fioCol = "${config.input_structure?.columns?.fio || 'E'}"
    Dim roleCol As String: roleCol = "${config.input_structure?.columns?.role || 'F'}"
    
    Dim i As Long
    For i = startRow To endRow
        If picked >= maxCnt Then Exit For
        
        ' Проверяем флаг отбора
        If ws.Range(flagCol & i).Value = "1" Then
            Dim fio As String, role As String
            fio = Trim(ws.Range(fioCol & i).Value)
            role = Trim(ws.Range(roleCol & i).Value)
            
            If Len(fio) > 0 Then
                picked = picked + 1
                BuildGroupDict("ФИО" & picked) = fio
                BuildGroupDict("Должность" & picked) = role
            End If
        End If
    Next i
    
    ' Заполняем пустые слоты
    Dim j As Long
    For j = picked + 1 To maxCnt
        BuildGroupDict("ФИО" & j) = ""
        BuildGroupDict("Должность" & j) = ""
    Next j
    
    ' Добавляем общую информацию
    BuildGroupDict("Организация") = CFG_Get("Журналы_Организация", "${config.client?.name || 'Организация'}")
    BuildGroupDict("Подразделение") = CFG_Get("Журналы_Подразделение", "Подразделение")
    BuildGroupDict("ИнструкторФИО") = CFG_Get("Журналы_ИнструкторФИО", "Инструктор")
    BuildGroupDict("ИнструкторДолжность") = CFG_Get("Журналы_ИнструкторДолжность", "Должность инструктора")
    BuildGroupDict("НомерДокумента") = CFG_Get("Журналы_НомерДокумента", "№ документа")
End Function

Private Function LoadJournalEmployees(ws As Worksheet) As Collection
    ' Загружает данные отмеченных сотрудников для отдельных журналов
    
    Set LoadJournalEmployees = New Collection
    
    Dim startRow As Long: startRow = ${config.input_structure?.data_rows?.[0] || 3}
    Dim endRow As Long: endRow = ${config.input_structure?.data_rows?.[1] || 7}
    
    Dim flagCol As String: flagCol = "${config.input_structure?.columns?.flag || 'A'}"
    Dim fioCol As String: fioCol = "${config.input_structure?.columns?.fio || 'E'}"
    Dim roleCol As String: roleCol = "${config.input_structure?.columns?.role || 'F'}"
    
    Dim i As Long
    For i = startRow To endRow
        If ws.Range(flagCol & i).Value = "1" Then
            Dim fio As String, role As String
            fio = Trim(ws.Range(fioCol & i).Value)
            role = Trim(ws.Range(roleCol & i).Value)
            
            If Len(fio) > 0 Then
                Dim emp As Object
                Set emp = CreateObject("Scripting.Dictionary")
                emp("ФИО") = fio
                emp("Должность") = role
                emp("Организация") = CFG_Get("Журналы_Организация", "${config.client?.name || 'Организация'}")
                emp("Подразделение") = CFG_Get("Журналы_Подразделение", "Подразделение")
                emp("ИнструкторФИО") = CFG_Get("Журналы_ИнструкторФИО", "Инструктор")
                emp("ИнструкторДолжность") = CFG_Get("Журналы_ИнструкторДолжность", "Должность инструктора")
                emp("НомерДокумента") = CFG_Get("Журналы_НомерДокумента", "№ документа")
                
                LoadJournalEmployees.Add emp
            End If
        End If
    Next i
End Function

Private Sub CreateGroupJournal(journalType As String, groupDict As Object, _
                              employeeCount As Long, wordApp As Object)
    ' Создаёт один общий журнал для группы сотрудников
    
    Dim templatePath As String
    templatePath = CFG_Get("Путь_Шаблоны") & "\\\\" & journalType & ".docx"
    
    If Dir(templatePath) = "" Then
        Debug.Print "Шаблон журнала не найден: " & templatePath
        Exit Sub
    End If
    
    Dim outputPath As String
    outputPath = CFG_Get("Путь_${config.paths?.journals || 'Журналы'}", "${config.paths?.journals || 'Инструктажи и ЭБ'}") & "\\\\" & _
                journalType & " - Группа " & employeeCount & " чел - " & Format(Now, "dd.mm.yyyy") & ".docx"
    
    ' Создаём документ
    If CreateDocument(templatePath, outputPath, groupDict) Then
        ' Скрываем лишние строки
        Call HideExtraRows(outputPath, employeeCount, wordApp)
    End If
End Sub

Private Sub CreateSingleJournal(journalType As String, emp As Object, wordApp As Object)
    ' Создаёт отдельный журнал для одного сотрудника
    
    Dim templatePath As String
    templatePath = CFG_Get("Путь_Шаблоны") & "\\\\" & journalType & ".docx"
    
    If Dir(templatePath) = "" Then
        Debug.Print "Шаблон журнала не найден: " & templatePath
        Exit Sub
    End If
    
    Dim outputPath As String
    outputPath = CFG_Get("Путь_${config.paths?.journals || 'Журналы'}", "${config.paths?.journals || 'Инструктажи и ЭБ'}") & "\\\\" & _
                journalType & " - " & SafeFileName(emp("ФИО")) & " - " & Format(Now, "dd.mm.yyyy") & ".docx"
    
    ' Создаём документ
    CreateDocument templatePath, outputPath, emp
End Sub

Private Sub HideExtraRows(docPath As String, keepRows As Long, wordApp As Object)
    ' Скрывает строки в Word-таблице начиная с (keepRows + 1)
    ' Метод: белый цвет шрифта, пустой текст
    
    On Error Resume Next
    
    Dim doc As Object
    Set doc = wordApp.Documents.Open(docPath)
    
    ' Ищем таблицы в документе
    Dim tbl As Object
    For Each tbl In doc.Tables
        ' Предполагаем, что строки сотрудников начинаются с 3-й строки
        ' и каждый сотрудник занимает 2 строки
        Dim startHideRow As Long
        startHideRow = 3 + (keepRows * 2)
        
        If tbl.Rows.Count >= startHideRow Then
            Dim rowIndex As Long
            For rowIndex = startHideRow To tbl.Rows.Count
                ' Скрываем строку (белый цвет + пустой текст)
                With tbl.Rows(rowIndex)
                    .Range.Font.Color = RGB(255, 255, 255) ' Белый цвет
                    .Range.Text = "" ' Очищаем текст
                End With
            Next rowIndex
        End If
    Next tbl
    
    doc.Save
    doc.Close False
End Sub

' === ГЕНЕРИРОВАНО DAF Generator v2.0 ===`
}

function generateModEISOT(config: any): string {
  if (!config.features.eisot_xml) return ''
  
  return `' === modEISOT.bas ===
' Описание: Генерация XML для ЕИСОТ - создание XML-файлов для загрузки в систему ЕИСОТ
' Автор: DAF Generator v2.0
' Дата: ${new Date().toISOString().split('T')[0]}

Option Explicit

Public Sub EISOT_Generate(excelPath As String, data As Object, outputFolder As String)
    ' excelPath: путь к файлу "Протокол ОТп.xlsx"
    ' data: Dictionary с полями (ФИО, СНИЛС, Должность, ДатаПротокола, НомерПротокола)
    ' outputFolder: папка для сохранения XML
    '
    ' Алгоритм:
    ' 1. Открывает excelPath (ReadOnly)
    ' 2. Читает диапазон из настройки "ЕИСОТ_Диапазон_Excel" (по умолчанию A10:A20)
    ' 3. Для каждой ячейки с текстом, содержащим ключевые слова:
    '    - "первой помощи" → learnProgramId = "1"
    '    - "средств индивидуальной защиты" → "2"
    '    - "безопасные методы" → "4"
    '    - "подъемные сооружения" → "16"
    '    - "ручной инструмент" → "28"
    ' 4. Генерирует XML-блок для каждой программы
    ' 5. Сохраняет в outputFolder\\ЕИСОТ.xml
    
    On Error GoTo ErrorHandler
    
    ' Проверяем существование Excel-файла
    If Dir(excelPath) = "" Then
        Debug.Print "Excel-протокол не найден для ЕИСОТ: " & excelPath
        Exit Sub
    End If
    
    ' Открываем Excel-файл (ReadOnly)
    Dim xlApp As Object
    Set xlApp = CreateObject("Excel.Application")
    xlApp.Visible = False
    xlApp.DisplayAlerts = False
    
    Dim wb As Object
    Set wb = xlApp.Workbooks.Open(excelPath, ReadOnly:=True)
    
    Dim ws As Object
    Set ws = wb.Worksheets(CFG_Get("ЕИСОТ_Лист", "Протокол"))
    
    ' Читаем программы из указанного диапазона
    Dim programs As Collection
    Set programs = ReadProgramsFromRange(ws, CFG_Get("ЕИСОТ_Диапазон_Excel", "A10:A20"))
    
    ' Закрываем Excel
    wb.Close False
    xlApp.Quit
    Set wb = Nothing
    Set xlApp = Nothing
    
    ' Генерируем XML
    If programs.Count > 0 Then
        Dim xmlContent As String
        xmlContent = BuildEISOTXml(data, programs)
        
        ' Сохраняем XML
        EnsureFolder outputFolder
        Dim xmlPath As String
        xmlPath = outputFolder & "\\\\ЕИСОТ.xml"
        
        SaveTextFile xmlPath, xmlContent
        
        Debug.Print "ЕИСОТ XML создан: " & xmlPath & " (программ: " & programs.Count & ")"
    End If
    
    Exit Sub
    
ErrorHandler:
    ' Закрываем Excel в случае ошибки
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    If Not xlApp Is Nothing Then xlApp.Quit
    Debug.Print "Ошибка генерации ЕИСОТ XML: " & Err.Description
End Sub

Private Function ReadProgramsFromRange(ws As Object, rangeName As String) As Collection
    ' Читает программы обучения из указанного диапазона
    
    Set ReadProgramsFromRange = New Collection
    
    On Error GoTo ErrorHandler
    
    Dim rng As Object
    Set rng = ws.Range(rangeName)
    
    Dim cell As Object
    For Each cell In rng.Cells
        Dim cellText As String
        cellText = Trim(cell.Value)
        
        If Len(cellText) > 0 Then
            Dim programId As String
            programId = MapProgramNameToId(cellText)
            
            If Len(programId) > 0 Then
                Dim program As Object
                Set program = CreateObject("Scripting.Dictionary")
                program("Id") = programId
                program("Title") = cellText
                
                ReadProgramsFromRange.Add program
            End If
        End If
    Next cell
    
    Exit Function
    
ErrorHandler:
    Debug.Print "Ошибка чтения программ ЕИСОТ: " & Err.Description
End Function

Private Function MapProgramNameToId(text As String) As String
    ' Преобразует название программы в learnProgramId
    
    Dim lowerText As String
    lowerText = Norm(text)
    
    ' Маппинг программ на ID
    If InStr(lowerText, "первой помощи") > 0 Then
        MapProgramNameToId = "1"
    ElseIf InStr(lowerText, "средств индивидуальной защиты") > 0 Or InStr(lowerText, "сиз") > 0 Then
        MapProgramNameToId = "2"
    ElseIf InStr(lowerText, "безопасные методы") > 0 Or InStr(lowerText, "безопасности труда") > 0 Then
        MapProgramNameToId = "4"
    ElseIf InStr(lowerText, "подъемные сооружения") > 0 Or InStr(lowerText, "кран") > 0 Then
        MapProgramNameToId = "16"
    ElseIf InStr(lowerText, "ручной инструмент") > 0 Or InStr(lowerText, "электроинструмент") > 0 Then
        MapProgramNameToId = "28"
    Else
        MapProgramNameToId = "" ' Неизвестная программа
    End If
End Function

Private Function BuildEISOTXml(data As Object, programs As Collection) As String
    ' Создаёт XML-содержимое для ЕИСОТ
    
    Dim xml As String
    xml = "<?xml version='1.0' encoding='utf-8'?>" & vbCrLf
    xml = xml & "<RegistrySet xsi:noNamespaceSchemaLocation='schema.xsd' " & vbCrLf
    xml = xml & "             xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance'>" & vbCrLf
    
    ' Разбираем ФИО
    Dim fioDict As Object
    Set fioDict = ParseFIO(data("ФИО"))
    
    ' Создаём блок для каждой программы
    Dim program As Object
    For Each program In programs
        xml = xml & BuildXmlRecord(data, fioDict, program)
    Next program
    
    xml = xml & "</RegistrySet>" & vbCrLf
    
    BuildEISOTXml = xml
End Function

Private Function BuildXmlRecord(data As Object, fioDict As Object, program As Object) As String
    ' Создаёт блок <RegistryRecord> с полями:
    ' <Worker>, <Organization>, <Test>
    
    Dim xml As String
    xml = "  <RegistryRecord>" & vbCrLf
    
    ' Worker
    xml = xml & "    <Worker>" & vbCrLf
    xml = xml & "      <LastName>" & XmlEscape(fioDict("Фамилия")) & "</LastName>" & vbCrLf
    xml = xml & "      <FirstName>" & XmlEscape(fioDict("Имя")) & "</FirstName>" & vbCrLf
    xml = xml & "      <MiddleName>" & XmlEscape(fioDict("Отчество")) & "</MiddleName>" & vbCrLf
    xml = xml & "      <Snils>" & XmlEscape(data("СНИЛС")) & "</Snils>" & vbCrLf
    xml = xml & "      <Position>" & XmlEscape(data("Должность")) & "</Position>" & vbCrLf
    xml = xml & "      <EmployerInn>" & XmlEscape(CFG_Get("ИНН_Работодателя", "${config.client?.inn || ''}")) & "</EmployerInn>" & vbCrLf
    xml = xml & "      <EmployerTitle>" & XmlEscape(CFG_Get("Наименование_Работодателя", "${config.client?.name || ''}")) & "</EmployerTitle>" & vbCrLf
    xml = xml & "    </Worker>" & vbCrLf
    
    ' Organization
    xml = xml & "    <Organization>" & vbCrLf
    xml = xml & "      <Inn>" & XmlEscape(CFG_Get("ИНН_Работодателя", "${config.client?.inn || ''}")) & "</Inn>" & vbCrLf
    xml = xml & "      <Title>" & XmlEscape(CFG_Get("Наименование_Работодателя", "${config.client?.name || ''}")) & "</Title>" & vbCrLf
    xml = xml & "    </Organization>" & vbCrLf
    
    ' Test
    xml = xml & "    <Test isPassed=\"true\" learnProgramId=\"" & program("Id") & "\">" & vbCrLf
    xml = xml & "      <Date>" & FormatDateForEISOT(data("ДатаПротокола")) & "</Date>" & vbCrLf
    xml = xml & "      <ProtocolNumber>" & XmlEscape(data("НомерПротокола")) & "</ProtocolNumber>" & vbCrLf
    xml = xml & "      <LearnProgramTitle>" & XmlEscape(program("Title")) & "</LearnProgramTitle>" & vbCrLf
    xml = xml & "    </Test>" & vbCrLf
    
    xml = xml & "  </RegistryRecord>" & vbCrLf
    
    BuildXmlRecord = xml
End Function

Private Function XmlEscape(text As String) As String
    ' Экранирует специальные символы для XML
    
    Dim result As String
    result = text
    
    result = Replace(result, "&", "&amp;")
    result = Replace(result, "<", "&lt;")
    result = Replace(result, ">", "&gt;")
    result = Replace(result, """", "&quot;")
    result = Replace(result, "'", "&apos;")
    
    XmlEscape = result
End Function

Private Function FormatDateForEISOT(dateValue As Variant) As String
    ' Форматирует дату для ЕИСОТ (yyyy-mm-dd)
    
    If IsDate(dateValue) Then
        FormatDateForEISOT = Format(dateValue, "yyyy-mm-dd")
    Else
        FormatDateForEISOT = Format(Now, "yyyy-mm-dd")
    End If
End Function

Private Sub SaveTextFile(filePath As String, content As String)
    ' Сохраняет текст в файл с кодировкой UTF-8
    
    On Error GoTo ErrorHandler
    
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    Dim file As Object
    Set file = fso.CreateTextFile(filePath, True)
    
    file.Write content
    file.Close
    
    Exit Sub
    
ErrorHandler:
    Debug.Print "Ошибка сохранения XML файла: " & Err.Description
End Sub

' === ГЕНЕРИРОВАНО DAF Generator v2.0 ===`
}

function generateModFormulas(config: any): string {
  if (!config.features.calculated_placeholders) return ''
  
  return `' === modFormulas.bas ===
' Описание: Вычисляемые плейсхолдеры - интерпретация формул из листа "Ключи"
' Автор: DAF Generator v2.0
' Дата: ${new Date().toISOString().split('T')[0]}

Option Explicit

Public Function CALC_Evaluate(formula As String, context As Object) As Variant
    ' formula: "=ДатаПроведения + ОТ_Смещение_дней"
    ' context: Dictionary с базовыми значениями
    '
    ' Алгоритм:
    ' 1. Убирает "=" в начале
    ' 2. Заменяет имена переменных на значения из context
    ' 3. Заменяет функции:
    '    LEFT → Left$
    '    ДАТА → DateSerial
    '    + (для дат) → DateAdd("d", ...)
    ' 4. Выполняет через Evaluate() или Application.Evaluate()
    ' 5. Возвращает результат
    
    On Error GoTo ErrorHandler
    
    Dim processedFormula As String
    processedFormula = Trim(formula)
    
    ' Убираем = в начале
    If Left(processedFormula, 1) = "=" Then
        processedFormula = Mid(processedFormula, 2)
    End If
    
    ' Заменяем переменные на значения
    processedFormula = SubstituteVariables(processedFormula, context)
    
    ' Заменяем функции
    processedFormula = ReplaceFunctions(processedFormula)
    
    ' Вычисляем результат
    CALC_Evaluate = Application.Evaluate(processedFormula)
    
    Exit Function
    
ErrorHandler:
    CALC_Evaluate = formula ' Возвращаем исходную формулу при ошибке
    Debug.Print "Ошибка вычисления формулы '" & formula & "': " & Err.Description
End Function

Public Sub CALC_ApplyAll(ByRef data As Object)
    ' Применяет все формулы из таблицы "Вычисляемые плейсхолдеры"
    ' к словарю data
    '
    ' Пример:
    ' data("ДатаПроведения") = #2025-12-25#
    ' data("ОТ_Смещение_дней") = 4
    ' → data("ДатаОТ") = #2025-12-29#
    
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("${config.sheets?.keys || 'Ключи'}")
    If ws Is Nothing Then Exit Sub
    
    ' Читаем таблицу вычисляемых плейсхолдеров (N:P)
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "N").End(xlUp).Row
    
    ' Создаем расширенный контекст (базовые данные + настройки)
    Dim context As Object
    Set context = CreateExtendedContext(data)
    
    Dim i As Long
    For i = 2 To lastRow
        Dim placeholderName As String, formula As String
        placeholderName = Trim(ws.Cells(i, "N").Value)
        formula = Trim(ws.Cells(i, "O").Value)
        
        If Len(placeholderName) > 0 And Len(formula) > 0 Then
            Dim result As Variant
            result = CALC_Evaluate(formula, context)
            
            ' Добавляем результат в основной объект данных
            data(placeholderName) = result
            
            ' Также добавляем в контекст для последующих вычислений
            context(placeholderName) = result
        End If
    Next i
    
    Exit Sub
    
ErrorHandler:
    Debug.Print "Ошибка применения формул: " & Err.Description
End Sub

Private Function CreateExtendedContext(data As Object) As Object
    ' Создаёт расширенный контекст с базовыми данными и настройками
    
    Set CreateExtendedContext = CreateObject("Scripting.Dictionary")
    
    ' Копируем базовые данные
    Dim key As Variant
    For Each key In data.Keys
        CreateExtendedContext(key) = data(key)
    Next key
    
    ' Добавляем настройки из конфигурации
    CreateExtendedContext("ОТ_Смещение_дней") = CFG_Get("ОТ_Смещение_дней", ${config.settings?.ot_offset_days || 4})
    CreateExtendedContext("ИОТ_Смещение_дней") = CFG_Get("ИОТ_Смещение_дней", ${config.settings?.iot_offset_days || 0})
    CreateExtendedContext("ЭБ_Смещение_от_ИОТ_дней") = CFG_Get("ЭБ_Смещение_от_ИОТ_дней", ${config.settings?.eb_offset_days || 365})
    CreateExtendedContext("Пожарный_Смещение_дней") = CFG_Get("Пожарный_Смещение_дней", 1)
    
    ' Добавляем разбор ФИО
    If CreateExtendedContext.Exists("ФИО") Then
        Dim fioDict As Object
        Set fioDict = ParseFIO(CreateExtendedContext("ФИО"))
        CreateExtendedContext("Фамилия") = fioDict("Фамилия")
        CreateExtendedContext("Имя") = fioDict("Имя")
        CreateExtendedContext("Отчество") = fioDict("Отчество")
    End If
End Function

Private Function SubstituteVariables(formula As String, context As Object) As String
    ' Заменяет имена переменных на их значения
    
    Dim result As String
    result = formula
    
    Dim key As Variant
    For Each key In context.Keys
        Dim keyStr As String
        keyStr = CStr(key)
        
        ' Заменяем только целые слова (не части слов)
        If InStr(result, keyStr) > 0 Then
            Dim value As String
            If IsDate(context(key)) Then
                value = "#" & Format(context(key), "mm/dd/yyyy") & "#"
            ElseIf IsNumeric(context(key)) Then
                value = CStr(context(key))
            Else
                value = """" & Replace(CStr(context(key)), """", """""") & """"
            End If
            
            result = ReplaceWholeWord(result, keyStr, value)
        End If
    Next key
    
    SubstituteVariables = result
End Function

Private Function ReplaceWholeWord(text As String, word As String, replacement As String) As String
    ' Заменяет только целые слова (не части слов)
    
    Dim result As String
    result = text
    
    Dim pos As Long
    pos = 1
    
    Do
        pos = InStr(pos, result, word)
        If pos = 0 Then Exit Do
        
        ' Проверяем, что это целое слово
        Dim beforeChar As String, afterChar As String
        If pos > 1 Then beforeChar = Mid(result, pos - 1, 1) Else beforeChar = " "
        If pos + Len(word) <= Len(result) Then afterChar = Mid(result, pos + Len(word), 1) Else afterChar = " "
        
        ' Символы-разделители
        If Not IsAlphaNumeric(beforeChar) And Not IsAlphaNumeric(afterChar) Then
            ' Заменяем
            result = Left(result, pos - 1) & replacement & Mid(result, pos + Len(word))
            pos = pos + Len(replacement)
        Else
            pos = pos + 1
        End If
    Loop
    
    ReplaceWholeWord = result
End Function

Private Function IsAlphaNumeric(char As String) As Boolean
    ' Проверяет, является ли символ буквой или цифрой
    
    If Len(char) = 0 Then
        IsAlphaNumeric = False
        Exit Function
    End If
    
    Dim code As Long
    code = Asc(char)
    
    ' A-Z, a-z, 0-9, А-Я, а-я, _
    IsAlphaNumeric = (code >= 65 And code <= 90) Or _
                     (code >= 97 And code <= 122) Or _
                     (code >= 48 And code <= 57) Or _
                     (code >= 192 And code <= 255) Or _
                     (code = 95) ' _
End Function

Private Function ReplaceFunctions(formula As String) As String
    ' Заменяет специальные функции на VBA-эквиваленты
    
    Dim result As String
    result = formula
    
    ' LEFT(текст, количество) → Left(текст, количество)
    result = Replace(result, "LEFT(", "Left(", , , vbTextCompare)
    
    ' ДАТА(год, месяц, день) → DateSerial(год, месяц, день)
    result = Replace(result, "ДАТА(", "DateSerial(", , , vbTextCompare)
    
    ' MID(текст, начало, длина) → Mid(текст, начало, длина)
    result = Replace(result, "MID(", "Mid(", , , vbTextCompare)
    
    ' CHAR(код) → Chr(код)
    result = Replace(result, "CHAR(", "Chr(", , , vbTextCompare)
    
    ReplaceFunctions = result
End Function

' === ГЕНЕРИРОВАНО DAF Generator v2.0 ===`
}