'
' ===================================================================
' Document Automation Framework (DAF) v2.1
' Система автоматизации документооборота
' ===================================================================
' Клиент: Тест
' Отрасль: Не указана
' Дата генерации: 05.10.2025, 16:46:23
' ===================================================================
'
' ИНСТРУКЦИЯ ПО УСТАНОВКЕ:
' 1. Откройте Excel файл с данными сотрудников
' 2. Нажмите Alt+F11 для открытия VBA редактора
' 3. Создайте новый модуль (Insert -> Module)
' 4. Скопируйте и вставьте весь этот код
' 5. Сохраните файл с поддержкой макросов (.xlsm)
' 6. Запустите макрос "Создать" для генерации документов
'
' ===================================================================


'
' ===================================================================
' modMain - Главный модуль системы автоматизации
' ===================================================================

Option Explicit

' === ПУБЛИЧНЫЕ МАКРОСЫ ===

Public Sub Создать()
    ' Главный макрос создания документов
    ' Обрабатывает сотрудников из листа "Сотрудники" (строки 3-7)
    ' Генерирует документы: 
    
    On Error GoTo ErrorHandler
    Application.ScreenUpdating = False
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Сотрудники")
    
    Dim employees As Collection
    Set employees = LoadEmployees(ws)
    
    Dim processedCount As Long
    processedCount = 0
    
    Dim emp As Variant
    For Each emp In employees
        ' Создание папки сотрудника
        Call CreateEmployeeFolders(emp)
        
        ' Генерация документов

        
        ' Обновление листов учёта
        
        
        
        
        processedCount = processedCount + 1
    Next emp
    
    Application.ScreenUpdating = True
    MsgBox "Обработка завершена!" & vbCrLf & _
           "Обработано сотрудников: " & processedCount, vbInformation, "Тест"
    
    Exit Sub
    
ErrorHandler:
    Application.ScreenUpdating = True
    MsgBox "Ошибка: " & Err.Description, vbCritical, "Ошибка создания документов"
End Sub

Private Function LoadEmployees(ws As Worksheet) As Collection
    ' Загружает список сотрудников из листа Excel
    Set LoadEmployees = New Collection
    
    Dim row As Long
    For row = 3 To 7
        ' Проверяем флаг выбора (если есть)
        Dim flagValue As String
        flagValue = Trim(CStr(ws.Cells(row, "A").Value))
        
        ' Пропускаем пустые строки и строки с флагом "0"
        If flagValue = "" Or flagValue = "0" Then
            GoTo NextEmployee
        End If
        
        ' Создаем объект сотрудника
        Dim emp As Object
        Set emp = CreateObject("Scripting.Dictionary")
        
        emp("ФИО") = Trim(CStr(ws.Cells(row, "B").Value))
        emp("Должность") = Trim(CStr(ws.Cells(row, "C").Value))
        emp("Подразделение") = Trim(CStr(ws.Cells(row, "D").Value))
        emp("Дата приёма") = Trim(CStr(ws.Cells(row, "E").Value))
        emp("Дата рождения") = Trim(CStr(ws.Cells(row, "F").Value))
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
    basePath = CFG_Get("Путь_Сотрудники") & "\" & emp("ФИО")
    
    ' Создаем основную папку сотрудника
    Call UTIL_CreateFolder(basePath)
    
    ' Создаем подпапки
    Call UTIL_CreateFolder(basePath & "\Документы")
End Sub




'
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
    specificTemplate = basePath & "\" & docType & "_" & position & ".docx"
    
    If UTIL_FileExists(specificTemplate) Then
        CFG_ResolveTemplate = specificTemplate
    Else
        ' Используем общий шаблон
        CFG_ResolveTemplate = basePath & "\" & docType & ".docx"
    End If
End Function

Private Sub InitializeConfig()
    ' Инициализирует конфигурацию с значениями по умолчанию
    Set configCache = CreateObject("Scripting.Dictionary")
    
    ' Настройки системы
    
    
    ' Пути к папкам
    configCache("Путь_Шаблоны") = "C:\Шаблоны"
    configCache("Путь_Сотрудники") = "C:\Сотрудники"
    configCache("Путь_Обучение") = "C:\Обучение"
    configCache("Путь_Инструктажи") = "C:\Инструктажи и стажировка"
    configCache("Путь_Документы") = "C:\Документы"
    configCache("Путь_Журналы") = "C:\Инструктажи и ЭБ"
    
    ' Информация о клиенте
    configCache("ИНН_Работодателя") = "7708294400"
    configCache("Наименование_Работодателя") = "Тест"
    
    ' Названия листов Excel
    configCache("Лист_Сотрудники") = "Сотрудники"
    configCache("Лист_Обучение") = "Обучение"
    configCache("Лист_Медосмотр") = "Медосмотр"
    configCache("Лист_Реестр") = "Реестр"
End Sub

'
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
    Call ReplaceInDocument(doc, "{Флаг}", emp("Флаг"))
    Call ReplaceInDocument(doc, "{ФИО}", emp("ФИО"))
    Call ReplaceInDocument(doc, "{Должность}", emp("Должность"))
    Call ReplaceInDocument(doc, "{Подразделение}", emp("Подразделение"))
    Call ReplaceInDocument(doc, "{Дата приёма}", emp("Дата приёма"))
    Call ReplaceInDocument(doc, "{Дата рождения}", emp("Дата рождения"))
    
    ' Системные замены
    Call ReplaceInDocument(doc, "{Дата}", Format(Now(), "dd.mm.yyyy"))
    Call ReplaceInDocument(doc, "{Год}", Format(Now(), "yyyy"))
    Call ReplaceInDocument(doc, "{Организация}", CFG_Get("Наименование_Работодателя"))
    Call ReplaceInDocument(doc, "{ИНН}", CFG_Get("ИНН_Работодателя"))
    
    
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
End Sub

'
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
    pos = InStrRev(filePath, "\")
    
    If pos > 0 Then
        UTIL_GetDirectoryName = Left(filePath, pos - 1)
    Else
        UTIL_GetDirectoryName = ""
    End If
End Function

Public Function UTIL_GetFileName(filePath As String) As String
    ' Возвращает имя файла без пути
    Dim pos As Long
    pos = InStrRev(filePath, "\")
    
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
    cleanName = Replace(cleanName, "\", "_")
    cleanName = Replace(cleanName, ":", "_")
    cleanName = Replace(cleanName, "*", "_")
    cleanName = Replace(cleanName, "?", "_")
    cleanName = Replace(cleanName, """", "_")
    cleanName = Replace(cleanName, "<", "_")
    cleanName = Replace(cleanName, ">", "_")
    cleanName = Replace(cleanName, "|", "_")
    
    UTIL_CleanFileName = cleanName
End Function
