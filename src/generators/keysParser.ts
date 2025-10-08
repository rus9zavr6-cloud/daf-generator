// Keys CSV parser - парсит конфигурационный файл "Ключи.csv"

export interface KeysConfig {
  mainSettings: Record<string, string>
  medicalTerms: Array<{ mask: string; years: number }>
  departmentsByRole: Array<{ mask: string; department: string }>
  calculatedPlaceholders: Array<{ name: string; formula: string; description: string }>
  templateSelection: Array<{ docType: string; mask: string; template: string }>
  folderStructure: Array<{ level: number; parent: string; name: string; variable: string }>
}

export function parseKeysCSV(csvContent: string): KeysConfig {
  const lines = csvContent.split('\n').map(line => line.trim())
  
  const result: KeysConfig = {
    mainSettings: {},
    medicalTerms: [],
    departmentsByRole: [],
    calculatedPlaceholders: [],
    templateSelection: [],
    folderStructure: []
  }
  
  let currentSection = ''
  let skipNext = false
  
  for (const line of lines) {
    // Пропускаем пустые строки и комментарии
    if (!line || line.startsWith('#')) {
      // Определяем секцию по комментарию
      if (line.includes('F:G - Основные настройки')) {
        currentSection = 'mainSettings'
        skipNext = true
      } else if (line.includes('I:J - Сроки медосмотра')) {
        currentSection = 'medicalTerms'
        skipNext = true
      } else if (line.includes('L:M - Отделы по должности')) {
        currentSection = 'departmentsByRole'
        skipNext = true
      } else if (line.includes('N:P - Вычисляемые плейсхолдеры')) {
        currentSection = 'calculatedPlaceholders'
        skipNext = true
      } else if (line.includes('O:Q - Выбор шаблонов')) {
        currentSection = 'templateSelection'
        skipNext = true
      } else if (line.includes('R:U - Структура папок')) {
        currentSection = 'folderStructure'
        skipNext = true
      }
      continue
    }
    
    // Пропускаем заголовки
    if (skipNext) {
      skipNext = false
      continue
    }
    
    // Парсим CSV строку
    const values = parseCSVLine(line)
    if (values.length < 2) continue
    
    switch (currentSection) {
      case 'mainSettings':
        result.mainSettings[values[0]] = values[1]
        break
        
      case 'medicalTerms':
        if (values[0] !== 'Маска должности') {
          result.medicalTerms.push({
            mask: values[0],
            years: parseInt(values[1]) || 1
          })
        }
        break
        
      case 'departmentsByRole':
        if (values[0] !== 'Маска должности') {
          result.departmentsByRole.push({
            mask: values[0],
            department: values[1]
          })
        }
        break
        
      case 'calculatedPlaceholders':
        if (values[0] !== 'Имя плейсхолдера' && values.length >= 3) {
          result.calculatedPlaceholders.push({
            name: values[0],
            formula: values[1],
            description: values[2] || ''
          })
        }
        break
        
      case 'templateSelection':
        if (values[0] !== 'Тип документа' && values.length >= 3) {
          result.templateSelection.push({
            docType: values[0],
            mask: values[1],
            template: values[2]
          })
        }
        break
        
      case 'folderStructure':
        if (values[0] !== 'Уровень' && values.length >= 4) {
          result.folderStructure.push({
            level: parseInt(values[0]) || 1,
            parent: values[1],
            name: values[2],
            variable: values[3]
          })
        }
        break
    }
  }
  
  return result
}

function parseCSVLine(line: string): string[] {
  const result: string[] = []
  let current = ''
  let inQuotes = false
  let i = 0
  
  while (i < line.length) {
    const char = line[i]
    
    if (char === '"') {
      if (inQuotes && line[i + 1] === '"') {
        // Escaped quote
        current += '"'
        i += 2
      } else {
        inQuotes = !inQuotes
        i++
      }
    } else if (char === ',' && !inQuotes) {
      result.push(current)
      current = ''
      i++
    } else {
      current += char
      i++
    }
  }
  
  result.push(current)
  return result
}

export function generateKeysSheetFromConfig(keysConfig: KeysConfig): any {
  return {
    sheets: {
      'Ключи': {
        tables: {
          'Основные настройки (F:G)': Object.entries(keysConfig.mainSettings).map(([key, value]) => [key, value]),
          'Сроки медосмотра (I:J)': [
            ['Маска должности', 'Срок (лет)'],
            ...keysConfig.medicalTerms.map(item => [item.mask, item.years.toString()])
          ],
          'Отделы по должности (L:M)': [
            ['Маска должности', 'Отдел'],
            ...keysConfig.departmentsByRole.map(item => [item.mask, item.department])
          ],
          'Вычисляемые плейсхолдеры (N:P)': [
            ['Имя плейсхолдера', 'Формула', 'Описание'],
            ...keysConfig.calculatedPlaceholders.map(item => [item.name, item.formula, item.description])
          ],
          'Выбор шаблонов (O:Q)': [
            ['Тип документа', 'Маска должности', 'Имя файла шаблона'],
            ...keysConfig.templateSelection.map(item => [item.docType, item.mask, item.template])
          ],
          'Структура папок (R:U)': [
            ['Уровень', 'Родитель', 'Имя папки', 'Переменная'],
            ...keysConfig.folderStructure.map(item => [item.level.toString(), item.parent, item.name, item.variable])
          ]
        }
      }
    },
    instructions: `
Лист "Ключи" содержит следующие таблицы конфигурации:

1. F:G - Основные настройки системы
2. I:J - Сроки медосмотров по должностям  
3. L:M - Отделы/службы по должностям
4. N:P - Вычисляемые плейсхолдеры для документов
5. O:Q - Выбор шаблонов по должностям
6. R:U - Структура папок сотрудников

Импортируйте данные в соответствующие диапазоны Excel.
Используйте маски с * для частичного совпадения должностей.
`
  }
}