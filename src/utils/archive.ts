// Archive utility for creating ZIP files with generated content
export async function createZipArchive(content: {
  modules: Record<string, string>
  keysSheet: any
  config: any
  readme: string
}): Promise<ArrayBuffer> {
  
  // In a real Cloudflare Workers environment, we would use a ZIP library
  // For now, we'll create a simple archive structure
  
  const files: Record<string, string> = {}
  
  // Add VBA modules
  Object.entries(content.modules).forEach(([filename, code]) => {
    files[`Modules/${filename}`] = code
  })
  
  // Add Keys sheet as CSV
  if (content.keysSheet.sheets && content.keysSheet.sheets['Ключи']) {
    const keysContent = generateKeysCSV(content.keysSheet.sheets['Ключи'])
    files['Sheets/Ключи.csv'] = keysContent
    files['Sheets/README.txt'] = content.keysSheet.instructions
  }
  
  // Add config file
  files['config.json'] = JSON.stringify(content.config, null, 2)
  
  // Add README
  files['README.txt'] = content.readme
  
  // Add installation instructions
  files['INSTALL.md'] = generateInstallInstructions(content.config)
  
  // Create a simple archive representation
  // In production, this would use a proper ZIP library like JSZip
  return createSimpleArchive(files)
}

function generateKeysCSV(keysSheet: any): string {
  let csv = '# Лист "Ключи" - конфигурационные таблицы\n'
  csv += '# Импортируйте данные в соответствующие диапазоны Excel\n\n'
  
  Object.entries(keysSheet.tables).forEach(([tableName, tableData]: [string, any]) => {
    csv += `# ${tableName}\n`
    
    if (Array.isArray(tableData)) {
      tableData.forEach(row => {
        if (Array.isArray(row)) {
          csv += row.map(cell => `"${String(cell).replace(/"/g, '""')}"`).join(',') + '\n'
        }
      })
    }
    
    csv += '\n'
  })
  
  return csv
}

function generateInstallInstructions(config: any): string {
  return `# Инструкция по установке DAF ${config.client?.name || 'Client'}

## Быстрая установка

1. **Откройте Excel-файл** (например, "Оптимизация.xlsx")

2. **Импортируйте VBA модули:**
   - Нажмите Alt+F11 (редактор VBA)
   - File → Import File...
   - Выберите ВСЕ файлы из папки Modules/
   - Нажмите "Открыть"

3. **Создайте лист "Ключи":**
   - В Excel: правый клик по вкладке листа → "Вставить"
   - Выберите "Лист"
   - Переименуйте в "Ключи"
   - Импортируйте данные из файла Sheets/Ключи.csv

4. **Создайте кнопки:**
   - Вставка → Фигуры → Прямоугольник
   - Правый клик → "Назначить макрос"
   - Выберите макрос и нажмите OK
   - Повторите для всех макросов

## Доступные макросы

${generateMacrosList(config)}

## Структура папок

Создайте следующую структуру рядом с Excel-файлом:

\`\`\`
📁 ${config.paths?.templates || 'Шаблон'}/
  📁 ФИО/
    📁 ${config.paths?.training || 'Обучение'}/
      📄 Протокол ОТ.docx
      📄 Протокол ИОТ.docx
      📄 (другие шаблоны...)
    📁 ${config.paths?.instructions || 'Инструктажи и стажировка'}/
      📄 Первичный инструктаж.docx
      📄 Электробезопасность.docx
      📄 (другие шаблоны...)
  📄 Лист ознакомления.docx

📁 ${config.paths?.employees || 'Сотрудники'}/
  (создаётся автоматически)
\`\`\`

## Настройка

Все настройки находятся в листе "Ключи":
- Смещение дат (ОТ, ИОТ, ЭБ)
- Выбор шаблонов по должности
- Сроки медосмотров
- Отделы по должностям
- Структура папок

## Поддержка

По вопросам обращайтесь к разработчику системы.

---
Сгенерировано DAF Generator v2.0
Дата: ${new Date().toISOString().split('T')[0]}
Клиент: ${config.client?.name || 'N/A'}
`
}

function generateMacrosList(config: any): string {
  const macros = ['• **Создать** — Полный пакет документов']
  
  if (config.features?.journals) {
    macros.push('• **СоздатьЖурналыОбщие** — Общие журналы (несколько сотрудников)')
    macros.push('• **СоздатьЖурналыОтдельные** — Отдельные журналы (по одному)')
  }
  
  macros.push('• **ПротоколИОТ** — Только ИОТ + Электробезопасность')
  
  if (config.features?.registry) {
    macros.push('• **СинхронизироватьСчётчики** — Обновить реестр протоколов')
  }
  
  return macros.join('\n')
}

async function createSimpleArchive(files: Record<string, string>): Promise<ArrayBuffer> {
  // Create a simple archive format for demonstration
  // In production, use JSZip or similar library
  
  const archive = {
    format: 'DAF_Archive_v2.0',
    timestamp: new Date().toISOString(),
    files: files
  }
  
  const jsonString = JSON.stringify(archive, null, 2)
  const encoder = new TextEncoder()
  return encoder.encode(jsonString).buffer
}

export function base64ToArrayBuffer(base64: string): ArrayBuffer {
  const binaryString = atob(base64)
  const bytes = new Uint8Array(binaryString.length)
  for (let i = 0; i < binaryString.length; i++) {
    bytes[i] = binaryString.charCodeAt(i)
  }
  return bytes.buffer
}

export function arrayBufferToBase64(buffer: ArrayBuffer): string {
  let binary = ''
  const bytes = new Uint8Array(buffer)
  const len = bytes.byteLength
  for (let i = 0; i < len; i++) {
    binary += String.fromCharCode(bytes[i])
  }
  return btoa(binary)
}