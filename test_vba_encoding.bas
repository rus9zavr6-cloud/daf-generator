' === modMain.bas ===
' Описание: Главный оркестратор системы автоматизации документооборота
' Автор: DAF Generator v2.0
' Дата: 2025-10-05
' Конфигурация: ООО 

Option Explicit

' === ПУБЛИЧНЫЕ МАКРОСЫ (вызываются кнопками) ===

Public Sub Создать()
    ' Главный макрос: создание полного пакета документов
    ' 1. Загружает данные из листа "Сотрудники" (строки 3-30)
    ' 2. Для каждого сотрудника (где флаг A="1" или все, если флагов нет):
    '    - Определяет шаблоны по должности
    '    - Создаёт документы (ОТ, ИОТ, Первичный инструктаж, Электробезопасность)
    '    - Обновляет листы (Обучение, Медосмотр, Реестр)
    ' 3. Показывает итоговое сообщение
    
    On Error GoTo ErrorHandler
    
    Application.ScreenUpdating = False
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Сотрудники")
    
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


Public Sub ПротоколИОТ()
    ' Отдельная кнопка: создаёт только Протокол ИОТ + Электробезопасность
    ' Обновляет лист "Обучение" (только строку "ИОТ,ЭБ")
    
    On Error GoTo ErrorHandler
    
    Application.ScreenUpdating = False
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Сотрудники")
    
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
    ' Читает лист "Сотрудники", возвращает коллекцию объектов EmployeeData
    
    Set LoadEmployees = New Collection
    
    Dim startRow As Long: startRow = 3
    Dim endRow As Long: endRow = 30
    
    Dim flagCol As String: flagCol = "A"
    Dim fioCol As String: fioCol = "E"
    Dim positionCol As String: positionCol = "F"
    Dim conductDateCol As String: conductDateCol = "B"
    Dim shiftCol As String: shiftCol = "C"
    Dim internshipDaysCol As String: internshipDaysCol = "D"
    Dim departmentCol As String: departmentCol = "G"
    Dim birthDateCol As String: birthDateCol = "H"
    Dim snilsCol As String: snilsCol = "I"
    Dim medicalExamCol As String: medicalExamCol = "J"
    Dim psychExamCol As String: psychExamCol = "K"
    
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
        emp("ДатаПроведения") = ws.Range(conductDateCol & i).Value
        emp("Вахта") = Trim(ws.Range(shiftCol & i).Value)
        emp("ДнейСтажировки") = ws.Range(internshipDaysCol & i).Value
        emp("Отдел") = Trim(ws.Range(departmentCol & i).Value)
        emp("ДатаРождения") = ws.Range(birthDateCol & i).Value
        emp("СНИЛС") = Trim(ws.Range(snilsCol & i).Value)
        emp("Медосмотр") = ws.Range(medicalExamCol & i).Value
        emp("ПсихОсв") = ws.Range(psychExamCol & i).Value
        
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
    
    ' Создаем документ: ОТ
    Call CreateDocument_(emp, wordApp)
    ' Создаем документ: ИОТ
    Call CreateDocument_(emp, wordApp)
    ' Создаем документ: Первичный инструктаж
    Call CreateDocument_(emp, wordApp)
    ' Создаем документ: Электробезопасность
    Call CreateDocument_(emp, wordApp)
    
    ' Обновляем лист "Обучение"
    Call TRAIN_Upsert(emp("ФИО"), emp("Вахта"), emp("ДатаПроведения"), emp("ДатаПроведения"))

    ' Обновляем лист "Медосмотр"
    Call MED_Upsert(emp("ФИО"), emp("Вахта"), emp("Должность"), emp("ДатаПроведения"), emp("ДатаПроведения"))
    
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
    
    ' Обновляем только ИОТ в листе "Обучение"
    Call TRAIN_Upsert(emp("ФИО"), emp("Вахта"), emp("ДатаПроведения"), Empty)
    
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


Private Sub CreateDocument_(emp As Object, wordApp As Object)
    ' Создание документа: ОТ
    
    Dim templatePath As String
    templatePath = CFG_Get("Путь_Шаблоны") & "\" & "ОТ.docx"
    
    Dim outputPath As String
    outputPath = CFG_GetPath("FOLDER_TRAINING", emp) & "\" & "ОТ - " & SafeFileName(emp("ФИО")) & " - " & Format(emp("ДатаПроведения"), "dd.mm.yyyy") & ".docx"
    
    ' Создаем документ
    CreateDocument templatePath, outputPath, emp
    

End Sub

Private Sub CreateDocument_(emp As Object, wordApp As Object)
    ' Создание документа: ИОТ
    
    Dim templatePath As String
    templatePath = CFG_ResolveTemplate("ИОТ", emp("Должность"))
    If Len(templatePath) = 0 Then Exit Sub
    
    Dim outputPath As String
    outputPath = CFG_GetPath("FOLDER_TRAINING", emp) & "\" & "ИОТ - " & SafeFileName(emp("ФИО")) & " - " & Format(emp("ДатаПроведения"), "dd.mm.yyyy") & ".docx"
    
    ' Создаем документ
    CreateDocument templatePath, outputPath, emp
    

End Sub

Private Sub CreateDocument_(emp As Object, wordApp As Object)
    ' Создание документа: Первичный инструктаж
    
    Dim templatePath As String
    templatePath = CFG_Get("Путь_Шаблоны") & "\" & "Первичный инструктаж.docx"
    
    Dim outputPath As String
    outputPath = CFG_GetPath("FOLDER_TRAINING", emp) & "\" & "Первичный инструктаж - " & SafeFileName(emp("ФИО")) & " - " & Format(emp("ДатаПроведения"), "dd.mm.yyyy") & ".docx"
    
    ' Создаем документ
    CreateDocument templatePath, outputPath, emp
    

End Sub

Private Sub CreateDocument_(emp As Object, wordApp As Object)
    ' Создание документа: Электробезопасность
    
    Dim templatePath As String
    templatePath = CFG_Get("Путь_Шаблоны") & "\" & "Электробезопасность.docx"
    
    Dim outputPath As String
    outputPath = CFG_GetPath("FOLDER_TRAINING", emp) & "\" & "Электробезопасность - " & SafeFileName(emp("ФИО")) & " - " & Format(emp("ДатаПроведения"), "dd.mm.yyyy") & ".docx"
    
    ' Создаем документ
    CreateDocument templatePath, outputPath, emp
    

End Sub

' === ГЕНЕРИРОВАНО DAF Generator v2.0 ===
' Дата генерации: 2025-10-05T17:29:35.177Z
' Клиент: ООО 

