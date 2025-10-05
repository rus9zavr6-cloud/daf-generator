import { Hono } from 'hono'
import { cors } from 'hono/cors'
import { serveStatic } from 'hono/cloudflare-workers'
import { renderer } from './renderer'
import { generateVBAModules } from './generators/vbaGenerator'
import { generateKeysSheet } from './generators/keysGenerator'
import { createZipArchive } from './utils/archive'

const app = new Hono()

// Enable CORS for frontend-backend communication
app.use('/api/*', cors())

// Serve static files from public directory
app.use('/static/*', serveStatic({ root: './public' }))

// Serve favicon from root
app.get('/favicon.ico', (c) => {
  return c.text('', 404)  // Simple 404 for favicon to prevent console errors
})

app.use(renderer)

// Main page - DAF Generator Wizard
app.get('/', (c) => {
  return c.render(
    <div className="min-h-screen bg-gradient-to-br from-blue-50 to-indigo-100">
      <div id="daf-app" className="container mx-auto px-4 py-8">
        <div className="max-w-4xl mx-auto">
          <div className="text-center mb-8">
            <h1 className="text-4xl font-bold text-gray-800 mb-4">
              <i className="fas fa-cogs mr-3"></i>
              Document Automation Framework Generator
            </h1>
            <p className="text-lg text-gray-600 mb-6">
              Генератор систем автоматизации документооборота v2.0
            </p>
          </div>
          
          {/* Wizard Container */}
          <div className="bg-white rounded-lg shadow-xl p-8">
            <div id="wizard-container">
              {/* Progress Bar */}
              <div className="mb-8">
                <div className="flex justify-between items-center mb-4">
                  <span className="text-sm font-medium text-gray-500">Прогресс</span>
                  <span className="text-sm font-medium text-gray-500"><span id="current-step">1</span> из 7</span>
                </div>
                <div className="w-full bg-gray-200 rounded-full h-2">
                  <div id="progress-bar" className="bg-blue-600 h-2 rounded-full transition-all duration-300" style={{width: "14%"}}></div>
                </div>
              </div>
              
              {/* Steps Container */}
              <div id="steps-container">
                {/* Step 1: Client Info */}
                <div id="step-1" className="step active">
                  <h2 className="text-2xl font-semibold text-gray-800 mb-6">
                    <i className="fas fa-building mr-2"></i>
                    Информация о клиенте
                  </h2>
                  <div className="space-y-6">
                    <div>
                      <label className="block text-sm font-medium text-gray-700 mb-2">Название организации</label>
                      <input type="text" id="client-name" className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" placeholder="ООО &quot;ГТК-ДВ&quot;" defaultValue="ООО &quot;ГТК-ДВ&quot;" />
                    </div>
                    <div>
                      <label className="block text-sm font-medium text-gray-700 mb-2">Отрасль</label>
                      <select id="industry" className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500">
                        <option value="mining">Горнодобывающая промышленность</option>
                        <option value="construction">Строительство</option>
                        <option value="manufacturing">Производство</option>
                        <option value="transport">Транспорт и логистика</option>
                        <option value="other">Другое</option>
                      </select>
                    </div>
                    <div>
                      <label className="block text-sm font-medium text-gray-700 mb-2">ИНН</label>
                      <input type="text" id="inn" className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" placeholder="7708294400" defaultValue="7708294400" />
                    </div>
                  </div>
                </div>
              </div>
              
              {/* Navigation Buttons */}
              <div className="flex justify-between mt-8">
                <button id="prev-btn" className="px-6 py-2 bg-gray-300 text-gray-700 rounded-md hover:bg-gray-400 transition-colors" disabled={true}>Назад</button>
                <button id="next-btn" className="px-6 py-2 bg-blue-600 text-white rounded-md hover:bg-blue-700 transition-colors">Далее</button>
              </div>
            </div>
            
            {/* Generation Result */}
            <div id="generation-result" className="hidden">
              <div className="text-center py-8">
                <i className="fas fa-check-circle text-green-500 text-6xl mb-4"></i>
                <h2 className="text-2xl font-semibold text-gray-800 mb-4">Генерация завершена!</h2>
                <p className="text-gray-600 mb-6">VBA модули успешно сгенерированы</p>
                <div className="space-y-4">
                  <div id="generation-stats" className="bg-gray-50 rounded-lg p-4 text-sm text-gray-600"></div>
                  <button id="download-btn" className="px-8 py-3 bg-green-600 text-white rounded-md hover:bg-green-700 transition-colors">
                    <i className="fas fa-download mr-2"></i>
                    Скачать архив
                  </button>
                  <button id="new-project-btn" className="px-8 py-3 bg-blue-600 text-white rounded-md hover:bg-blue-700 transition-colors ml-4">
                    <i className="fas fa-plus mr-2"></i>
                    Новый проект
                  </button>
                </div>
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  )
})

// API Routes
app.post('/api/generate', async (c) => {
  try {
    const config = await c.req.json()
    
    console.log('Generating VBA modules with config:', config)
    
    // Generate VBA modules
    const vbaModules = await generateVBAModules(config)
    
    // Generate Keys sheet
    const keysSheet = await generateKeysSheet(config)
    
    // Create archive
    const archiveBuffer = await createZipArchive({
      modules: vbaModules,
      keysSheet: keysSheet,
      config: config,
      readme: generateReadme(config)
    })
    
    // Return archive as base64
    const base64Archive = arrayBufferToBase64(archiveBuffer)
    
    return c.json({
      success: true,
      archive: base64Archive,
      stats: {
        modulesCount: Object.keys(vbaModules).length,
        linesCount: Object.values(vbaModules).reduce((sum, code) => sum + code.split('\n').length, 0),
        features: Object.keys(config.features).filter(k => config.features[k]).length
      }
    })
  } catch (error) {
    console.error('Generation error:', error)
    return c.json({ success: false, error: error.message }, 500)
  }
})

// Configuration validation
app.post('/api/validate', async (c) => {
  try {
    const config = await c.req.json()
    
    // Basic validation
    const errors = []
    
    if (!config.client?.name) errors.push('Название организации обязательно')
    if (!config.client?.inn) errors.push('ИНН обязателен')
    if (!config.documents?.length) errors.push('Выберите хотя бы один тип документа')
    
    return c.json({
      valid: errors.length === 0,
      errors: errors
    })
  } catch (error) {
    return c.json({ valid: false, errors: ['Ошибка валидации'] }, 400)
  }
})

// Helper functions
function generateReadme(config) {
  return `═══════════════════════════════════════════════════════════
  СИСТЕМА АВТОМАТИЗАЦИИ ДОКУМЕНТООБОРОТА
  Клиент: ${config.client.name}
  Дата генерации: ${new Date().toISOString().split('T')[0]}
  Версия: 2.0
═══════════════════════════════════════════════════════════

СОДЕРЖИМОЕ ПАКЕТА:
------------------
📁 Modules/       — VBA модули (.bas файлы)
📁 Sheets/        — Предзаполненный лист "Ключи"
📄 config.json    — Конфигурация системы
📄 INSTALL.md     — Подробная инструкция

БЫСТРАЯ УСТАНОВКА:
------------------
1. Откройте ваш Excel-файл (например, "Оптимизация.xlsx")

2. Нажмите Alt+F11 (открыть редактор VBA)

3. Импортируйте модули:
   • File → Import File...
   • Выберите ВСЕ файлы из папки Modules/
   • Нажмите "Открыть"

4. Импортируйте лист "Ключи":
   • В Excel: правый клик по вкладке листа → "Переместить/Скопировать"
   • Выберите файл Sheets/Ключи.xlsx
   • Скопируйте лист в вашу книгу

5. Создайте кнопки:
   • Вставка → Фигуры → Прямоугольник
   • Правый клик → "Назначить макрос" → выберите "Создать"
   • Повторите для других макросов (см. список ниже)

ДОСТУПНЫЕ МАКРОСЫ:
------------------
• Создать                    — Полный пакет документов
${config.features.journals ? '• СоздатьЖурналыОбщие        — Общие журналы\n• СоздатьЖурналыОтдельные    — Отдельные журналы\n' : ''}
• ПротоколИОТ                — Только ИОТ + ЭБ
${config.features.registry ? '• СинхронизироватьСчётчики   — Обновить реестр\n' : ''}

${generateFolderStructure(config)}

ПОДДЕРЖКА:
----------
По вопросам обращайтесь к разработчику.

═══════════════════════════════════════════════════════════`
}

function generateFolderStructure(config) {
  return `СТРУКТУРА ПАПОК:
----------------
Создайте следующую структуру рядом с Excel-файлом:

📁 ${config.paths.templates}/
  📁 ФИО/
    📁 ${config.paths.training || 'Обучение'}/
      📄 Протокол ОТ.docx
      📄 Протокол ОТп.docx
      📄 Протокол ОТупр.docx
      📄 Протокол ИОТ.docx
      📄 Протокол ОТ.xlsx (для ЕИСОТ)
    📁 ${config.paths.instructions || 'Инструктажи и стажировка'}/
      📄 Первичный инструктаж.docx
      📄 Электробезопасность.docx
      📄 Пожарный инструктаж.docx
      📄 ГО и ЧС.docx
  📄 Лист ознакомления.docx
  📄 Лист ознакомления Белаз.docx

📁 ${config.paths.employees}/
  (создаётся автоматически)`
}

function arrayBufferToBase64(buffer) {
  let binary = ''
  const bytes = new Uint8Array(buffer)
  const len = bytes.byteLength
  for (let i = 0; i < len; i++) {
    binary += String.fromCharCode(bytes[i])
  }
  return btoa(binary)
}

export default app
