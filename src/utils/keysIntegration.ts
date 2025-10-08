// Keys.csv integration utility for VBA generator

import { parseKeysCSV, type KeysConfig } from '../generators/keysParser'

export function integrateKeysIntoConfig(config: any, keysCSVContent: string): any {
  const keysConfig = parseKeysCSV(keysCSVContent)
  
  // Интегрируем основные настройки в config.settings
  if (!config.settings) config.settings = {}
  
  const mainSettings = keysConfig.mainSettings
  
  // Переносим ключевые настройки
  if (mainSettings['ОТ_Смещение_дней']) {
    config.settings.ot_offset_days = parseInt(mainSettings['ОТ_Смещение_дней'])
  }
  if (mainSettings['ИОТ_Смещение_дней']) {
    config.settings.iot_offset_days = parseInt(mainSettings['ИОТ_Смещение_дней'])
  }
  if (mainSettings['ЭБ_Смещение_от_ИОТ_дней']) {
    config.settings.eb_offset_days = parseInt(mainSettings['ЭБ_Смещение_от_ИОТ_дней'])
  }
  if (mainSettings['ИОТ_Использовать_стажировку']) {
    config.settings.iot_use_internship = mainSettings['ИОТ_Использовать_стажировку'] === 'TRUE'
  }
  
  // Обновляем пути
  if (!config.paths) config.paths = {}
  if (mainSettings['Путь_Шаблоны']) {
    config.paths.templates = mainSettings['Путь_Шаблоны']
  }
  if (mainSettings['Путь_Сотрудники']) {
    config.paths.employees = mainSettings['Путь_Сотрудники']
  }
  
  // Обновляем информацию о клиенте
  if (!config.client) config.client = {}
  if (mainSettings['ИНН_Работодателя']) {
    config.client.inn = mainSettings['ИНН_Работодателя']
  }
  if (mainSettings['Наименование_Работодателя']) {
    config.client.name = mainSettings['Наименование_Работодателя']
  }
  
  // Добавляем конфигурацию ключей для использования в VBA генераторе
  config._keysConfig = keysConfig
  
  return config
}

export function generateVBAWithKeysConfig(config: any): string {
  const keysConfig = config._keysConfig as KeysConfig
  if (!keysConfig) return ''
  
  // Генерируем VBA код для работы с конфигурацией из Keys.csv
  const vbaCode = `
' === Конфигурация из Keys.csv ===

Private Function CFG_GetTemplateByRole(docType As String, role As String) As String
    ' Выбор шаблона по должности из таблицы "Выбор шаблонов"
    
    Dim normalizedRole As String
    normalizedRole = LCase(Trim(role))
    
    Dim bestMatch As String
    Dim bestPriority As Long
    bestPriority = 0
    
${keysConfig.templateSelection.map(rule => `
    ' Правило: ${rule.docType} -> ${rule.mask} -> ${rule.template}
    If "${rule.docType}" = docType Then
        Dim priority As Long
        priority = GetMaskPriority("${rule.mask}", normalizedRole)
        If priority > bestPriority Then
            bestMatch = "${rule.template}"
            bestPriority = priority
        End If
    End If`).join('')}
    
    If Len(bestMatch) > 0 Then
        CFG_GetTemplateByRole = CFG_Get("Путь_Шаблоны") & "\\" & bestMatch
    Else
        CFG_GetTemplateByRole = ""
    End If
End Function

Private Function CFG_GetDepartmentByRole(role As String) As String
    ' Определяет отдел по должности из таблицы "Отделы по должности"
    
    Dim normalizedRole As String
    normalizedRole = LCase(Trim(role))
    
${keysConfig.departmentsByRole.map(rule => `
    ' Правило: ${rule.mask} -> ${rule.department}
    If normalizedRole Like LCase("${rule.mask}") Then
        CFG_GetDepartmentByRole = "${rule.department}"
        Exit Function
    End If`).join('')}
    
    ' Отдел по умолчанию
    CFG_GetDepartmentByRole = ""
End Function

Private Function CFG_GetMedicalTermByRole(role As String) As Long
    ' Определяет срок медосмотра по должности из таблицы "Сроки медосмотра"
    
    Dim normalizedRole As String
    normalizedRole = LCase(Trim(role))
    
${keysConfig.medicalTerms.map(rule => `
    ' Правило: ${rule.mask} -> ${rule.years} лет
    If normalizedRole Like LCase("${rule.mask}") Then
        CFG_GetMedicalTermByRole = ${rule.years}
        Exit Function
    End If`).join('')}
    
    ' Срок по умолчанию
    CFG_GetMedicalTermByRole = 1
End Function

${keysConfig.calculatedPlaceholders.length > 0 ? `
Private Function CFG_CalculatePlaceholder(placeholderName As String, context As Object) As Variant
    ' Вычисляет значения для вычисляемых плейсхолдеров из таблицы "Вычисляемые плейсхолдеры"
    
    Select Case placeholderName
${keysConfig.calculatedPlaceholders.map(placeholder => `
        Case "${placeholder.name}"
            ' ${placeholder.description}
            ' Формула: ${placeholder.formula}
            CFG_CalculatePlaceholder = CFG_EvaluateFormula("${placeholder.formula}", context)`).join('')}
        Case Else
            CFG_CalculatePlaceholder = ""
    End Select
End Function

Private Function CFG_EvaluateFormula(formula As String, context As Object) As Variant
    ' Упрощенный интерпретатор формул (базовые операции)
    ' В реальной реализации здесь должен быть полный парсер формул
    
    Dim result As String
    result = formula
    
    ' Заменяем переменные из контекста
    Dim key As Variant
    For Each key In context.Keys
        result = Replace(result, key, CStr(context(key)))
    Next key
    
    ' Заменяем настройки из CFG_Get
    ${Object.keys(keysConfig.mainSettings).map(key => `
    result = Replace(result, "${key}", CFG_Get("${key}"))`).join('')}
    
    ' Простые вычисления (только сложение дат и чисел)
    If InStr(result, "+") > 0 Then
        ' Базовая поддержка сложения
        Dim parts As Variant
        parts = Split(result, "+")
        If UBound(parts) = 1 Then
            If IsDate(Trim(parts(0))) And IsNumeric(Trim(parts(1))) Then
                CFG_EvaluateFormula = CDate(Trim(parts(0))) + CLng(Trim(parts(1)))
                Exit Function
            End If
        End If
    End If
    
    CFG_EvaluateFormula = result
End Function` : ''}
`
  
  return vbaCode
}

export function generateKeysConfigVBA(keysConfig: KeysConfig): string {
  // Генерируем VBA код для загрузки настроек из листа "Ключи"
  return `
Private Sub SetKeysConfiguration()
    ' Загружает конфигурацию из файла Keys.csv в кэш
    
    ' Основные настройки
${Object.entries(keysConfig.mainSettings).map(([key, value]) => 
    `    configCache("${key}") = "${value}"`
).join('\n')}
    
    ' Дополнительные таблицы загружаются динамически при обращении
End Sub
`
}