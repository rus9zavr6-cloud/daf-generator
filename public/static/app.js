// DAF Generator Frontend Application
class DAFGenerator {
  constructor() {
    this.currentStep = 1
    this.totalSteps = 7
    this.config = this.getDefaultConfig()
    this.init()
  }
  
  init() {
    this.setupEventListeners()
    this.generateAllSteps()
    this.updateProgress()
  }
  
  getDefaultConfig() {
    return {
      client: {
        name: 'ООО "ГТК-ДВ"',
        industry: 'mining',
        inn: '7708294400'
      },
      sheets: {
        input: 'Внос данных',
        keys: 'Ключи',
        training: 'Обучение',
        medical: 'Медосмотр',
        registry: 'Реестр номеров протоколов'
      },
      input_structure: {
        header_row: 2,
        data_rows: [3, 7],
        columns: {
          flag: 'A',
          date: 'B',
          shift: 'C',
          days: 'D',
          fio: 'E',
          role: 'F',
          dept: 'G',
          dob: 'H',
          snils: 'I',
          med: 'J',
          psy: 'K'
        }
      },
      documents: [
        { type: 'ПротоколОТ', enabled: true, templates_by_role: true },
        { type: 'ПротоколИОТ', enabled: true, templates_by_role: false },
        { type: 'ЛистОзнакомления', enabled: true, templates_by_role: true }
      ],
      features: {
        registry: true,
        training_sheet: true,
        medical_sheet: true,
        journals: true,
        eisot_xml: true,
        calculated_placeholders: true
      },
      paths: {
        templates: 'Шаблон',
        employees: 'Сотрудники',
        training: 'Обучение',
        instructions: 'Инструктажи и стажировка',
        docs: 'Документы',
        journals: 'Инструктажи и ЭБ'
      },
      settings: {
        ot_offset_days: 4,
        iot_use_internship: true,
        iot_offset_days: 0,
        eb_offset_days: 365
      }
    }
  }
  
  setupEventListeners() {
    document.getElementById('next-btn').addEventListener('click', () => this.nextStep())
    document.getElementById('prev-btn').addEventListener('click', () => this.prevStep())
    document.getElementById('download-btn').addEventListener('click', () => this.downloadArchive())
    document.getElementById('new-project-btn').addEventListener('click', () => this.newProject())
  }
  
  generateAllSteps() {
    this.generateStep2() // Data structure
    this.generateStep3() // Document types
    this.generateStep4() // Features
    this.generateStep5() // Folder structure
    this.generateStep6() // Date formulas
    this.generateStep7() // Generation
  }
  
  generateStep2() {
    const step2HTML = `
      <div id="step-2" class="step hidden">
        <h2 class="text-2xl font-semibold text-gray-800 mb-6">
          <i class="fas fa-table mr-2"></i>
          Структура входных данных
        </h2>
        <div class="space-y-6">
          <div>
            <label class="block text-sm font-medium text-gray-700 mb-2">Лист с данными сотрудников</label>
            <input type="text" id="input-sheet" class="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" value="${this.config.sheets.input}">
          </div>
          <div class="grid grid-cols-2 gap-4">
            <div>
              <label class="block text-sm font-medium text-gray-700 mb-2">Строка заголовков</label>
              <input type="number" id="header-row" class="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" value="${this.config.input_structure.header_row}">
            </div>
            <div>
              <label class="block text-sm font-medium text-gray-700 mb-2">Строки данных (с-по)</label>
              <div class="flex space-x-2">
                <input type="number" id="data-row-start" class="w-1/2 px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" value="${this.config.input_structure.data_rows[0]}">
                <input type="number" id="data-row-end" class="w-1/2 px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" value="${this.config.input_structure.data_rows[1]}">
              </div>
            </div>
          </div>
          <div>
            <h3 class="text-lg font-medium text-gray-700 mb-4">Колонки (укажите буквы)</h3>
            <div class="grid grid-cols-3 gap-4">
              <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">ФИО</label>
                <input type="text" id="col-fio" class="w-full px-3 py-2 border border-gray-300 rounded-md" value="${this.config.input_structure.columns.fio}">
              </div>
              <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">Должность</label>
                <input type="text" id="col-role" class="w-full px-3 py-2 border border-gray-300 rounded-md" value="${this.config.input_structure.columns.role}">
              </div>
              <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">Отдел</label>
                <input type="text" id="col-dept" class="w-full px-3 py-2 border border-gray-300 rounded-md" value="${this.config.input_structure.columns.dept}">
              </div>
              <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">Дата</label>
                <input type="text" id="col-date" class="w-full px-3 py-2 border border-gray-300 rounded-md" value="${this.config.input_structure.columns.date}">
              </div>
              <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">Вахта</label>
                <input type="text" id="col-shift" class="w-full px-3 py-2 border border-gray-300 rounded-md" value="${this.config.input_structure.columns.shift}">
              </div>
              <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">Дней</label>
                <input type="text" id="col-days" class="w-full px-3 py-2 border border-gray-300 rounded-md" value="${this.config.input_structure.columns.days}">
              </div>
              <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">СНИЛС</label>
                <input type="text" id="col-snils" class="w-full px-3 py-2 border border-gray-300 rounded-md" value="${this.config.input_structure.columns.snils}">
              </div>
              <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">Медосмотр</label>
                <input type="text" id="col-med" class="w-full px-3 py-2 border border-gray-300 rounded-md" value="${this.config.input_structure.columns.med}">
              </div>
              <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">Флаг отбора</label>
                <input type="text" id="col-flag" class="w-full px-3 py-2 border border-gray-300 rounded-md" value="${this.config.input_structure.columns.flag}">
              </div>
            </div>
          </div>
        </div>
      </div>
    `
    document.getElementById('step-1').insertAdjacentHTML('afterend', step2HTML)
  }
  
  generateStep3() {
    const step3HTML = `
      <div id="step-3" class="step hidden">
        <h2 class="text-2xl font-semibold text-gray-800 mb-6">
          <i class="fas fa-file-alt mr-2"></i>
          Выбор типов документов
        </h2>
        <div class="space-y-6">
          <div>
            <h3 class="text-lg font-medium text-gray-700 mb-4">Протоколы обучения</h3>
            <div class="space-y-3">
              <div class="flex items-center space-x-3">
                <input type="checkbox" id="doc-protocol-ot" class="w-4 h-4 text-blue-600" checked>
                <label for="doc-protocol-ot" class="text-sm font-medium text-gray-700">Протокол ОТ</label>
                <div class="ml-4">
                  <input type="checkbox" id="doc-protocol-ot-role" class="w-4 h-4 text-blue-600" checked>
                  <label for="doc-protocol-ot-role" class="text-sm text-gray-600">Выбор шаблона по должности</label>
                </div>
              </div>
              <div class="flex items-center space-x-3">
                <input type="checkbox" id="doc-protocol-iot" class="w-4 h-4 text-blue-600" checked>
                <label for="doc-protocol-iot" class="text-sm font-medium text-gray-700">Протокол ИОТ</label>
              </div>
              <div class="flex items-center space-x-3">
                <input type="checkbox" id="doc-excel-protocol" class="w-4 h-4 text-blue-600" checked>
                <label for="doc-excel-protocol" class="text-sm font-medium text-gray-700">Excel-протокол + ЕИСОТ XML</label>
              </div>
            </div>
          </div>
          
          <div>
            <h3 class="text-lg font-medium text-gray-700 mb-4">Инструктажи</h3>
            <div class="space-y-3">
              <div class="flex items-center space-x-3">
                <input type="checkbox" id="doc-primary" class="w-4 h-4 text-blue-600" checked>
                <label for="doc-primary" class="text-sm font-medium text-gray-700">Первичный инструктаж</label>
              </div>
              <div class="flex items-center space-x-3">
                <input type="checkbox" id="doc-electrical" class="w-4 h-4 text-blue-600" checked>
                <label for="doc-electrical" class="text-sm font-medium text-gray-700">Электробезопасность</label>
              </div>
              <div class="flex items-center space-x-3">
                <input type="checkbox" id="doc-fire" class="w-4 h-4 text-blue-600" checked>
                <label for="doc-fire" class="text-sm font-medium text-gray-700">Пожарный инструктаж</label>
              </div>
              <div class="flex items-center space-x-3">
                <input type="checkbox" id="doc-emergency" class="w-4 h-4 text-blue-600" checked>
                <label for="doc-emergency" class="text-sm font-medium text-gray-700">ГО и ЧС</label>
              </div>
            </div>
          </div>
          
          <div>
            <h3 class="text-lg font-medium text-gray-700 mb-4">Другое</h3>
            <div class="space-y-3">
              <div class="flex items-center space-x-3">
                <input type="checkbox" id="doc-familiarization" class="w-4 h-4 text-blue-600" checked>
                <label for="doc-familiarization" class="text-sm font-medium text-gray-700">Лист ознакомления</label>
                <div class="ml-4">
                  <input type="checkbox" id="doc-familiarization-role" class="w-4 h-4 text-blue-600" checked>
                  <label for="doc-familiarization-role" class="text-sm text-gray-600">Выбор шаблона по должности</label>
                </div>
              </div>
            </div>
          </div>
        </div>
      </div>
    `
    document.getElementById('step-2').insertAdjacentHTML('afterend', step3HTML)
  }
  
  generateStep4() {
    const step4HTML = `
      <div id="step-4" class="step hidden">
        <h2 class="text-2xl font-semibold text-gray-800 mb-6">
          <i class="fas fa-cogs mr-2"></i>
          Дополнительные возможности
        </h2>
        <div class="space-y-6">
          <div>
            <h3 class="text-lg font-medium text-gray-700 mb-4">Учёт и отчёты</h3>
            <div class="space-y-3">
              <div class="flex items-center space-x-3">
                <input type="checkbox" id="feature-registry" class="w-4 h-4 text-blue-600" checked>
                <label for="feature-registry" class="text-sm font-medium text-gray-700">Реестр протоколов (с автонумерацией)</label>
              </div>
              <div class="flex items-center space-x-3">
                <input type="checkbox" id="feature-training" class="w-4 h-4 text-blue-600" checked>
                <label for="feature-training" class="text-sm font-medium text-gray-700">Лист "Обучение" (5 видов, сроки)</label>
              </div>
              <div class="flex items-center space-x-3">
                <input type="checkbox" id="feature-medical" class="w-4 h-4 text-blue-600" checked>
                <label for="feature-medical" class="text-sm font-medium text-gray-700">Лист "Медосмотр" (сроки действия)</label>
              </div>
            </div>
          </div>
          
          <div>
            <h3 class="text-lg font-medium text-gray-700 mb-4">Журналы</h3>
            <div class="space-y-3">
              <div class="flex items-center space-x-3">
                <input type="checkbox" id="feature-journals" class="w-4 h-4 text-blue-600" checked>
                <label for="feature-journals" class="text-sm font-medium text-gray-700">Журналы инструктажей (общие и отдельные)</label>
              </div>
            </div>
          </div>
          
          <div>
            <h3 class="text-lg font-medium text-gray-700 mb-4">Интеграции</h3>
            <div class="space-y-3">
              <div class="flex items-center space-x-3">
                <input type="checkbox" id="feature-eisot" class="w-4 h-4 text-blue-600" checked>
                <label for="feature-eisot" class="text-sm font-medium text-gray-700">ЕИСОТ XML (из Excel-протокола)</label>
              </div>
            </div>
          </div>
          
          <div>
            <h3 class="text-lg font-medium text-gray-700 mb-4">Продвинутые</h3>
            <div class="space-y-3">
              <div class="flex items-center space-x-3">
                <input type="checkbox" id="feature-formulas" class="w-4 h-4 text-blue-600" checked>
                <label for="feature-formulas" class="text-sm font-medium text-gray-700">Вычисляемые плейсхолдеры (формулы)</label>
              </div>
            </div>
          </div>
        </div>
      </div>
    `
    document.getElementById('step-3').insertAdjacentHTML('afterend', step4HTML)
  }
  
  generateStep5() {
    const step5HTML = `
      <div id="step-5" class="step hidden">
        <h2 class="text-2xl font-semibold text-gray-800 mb-6">
          <i class="fas fa-folder-open mr-2"></i>
          Настройка структуры папок
        </h2>
        <div class="space-y-6">
          <div class="grid grid-cols-2 gap-4">
            <div>
              <label class="block text-sm font-medium text-gray-700 mb-2">Корневая папка сотрудников</label>
              <input type="text" id="path-employees" class="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" value="${this.config.paths.employees}">
            </div>
            <div>
              <label class="block text-sm font-medium text-gray-700 mb-2">Папка шаблонов</label>
              <input type="text" id="path-templates" class="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" value="${this.config.paths.templates}">
            </div>
          </div>
          
          <div>
            <h3 class="text-lg font-medium text-gray-700 mb-4">Структура папки сотрудника</h3>
            <div class="bg-gray-50 p-4 rounded-lg">
              <div class="font-mono text-sm space-y-1">
                <div>📁 {{ФИО}}</div>
                <div class="ml-4">📁 <input type="text" id="path-training" class="inline-block w-40 px-2 py-1 text-xs border border-gray-300 rounded" value="${this.config.paths.training}"></div>
                <div class="ml-4">📁 <input type="text" id="path-instructions" class="inline-block w-40 px-2 py-1 text-xs border border-gray-300 rounded" value="${this.config.paths.instructions}"></div>
                <div class="ml-4">📁 <input type="text" id="path-docs" class="inline-block w-40 px-2 py-1 text-xs border border-gray-300 rounded" value="${this.config.paths.docs}"></div>
              </div>
            </div>
          </div>
          
          <div>
            <label class="block text-sm font-medium text-gray-700 mb-2">Папка журналов</label>
            <input type="text" id="path-journals" class="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" value="${this.config.paths.journals}">
          </div>
        </div>
      </div>
    `
    document.getElementById('step-4').insertAdjacentHTML('afterend', step5HTML)
  }
  
  generateStep6() {
    const step6HTML = `
      <div id="step-6" class="step hidden">
        <h2 class="text-2xl font-semibold text-gray-800 mb-6">
          <i class="fas fa-calculator mr-2"></i>
          Формулы расчёта дат
        </h2>
        <div class="space-y-6">
          <div class="grid grid-cols-2 gap-4">
            <div>
              <label class="block text-sm font-medium text-gray-700 mb-2">Смещение дат ОТ (дней)</label>
              <input type="number" id="settings-ot-offset" class="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" value="${this.config.settings.ot_offset_days}">
            </div>
            <div>
              <label class="block text-sm font-medium text-gray-700 mb-2">Смещение дат ИОТ (дней)</label>
              <input type="number" id="settings-iot-offset" class="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" value="${this.config.settings.iot_offset_days}">
            </div>
          </div>
          
          <div>
            <label class="block text-sm font-medium text-gray-700 mb-2">Электробезопасность от ИОТ (дней)</label>
            <input type="number" id="settings-eb-offset" class="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" value="${this.config.settings.eb_offset_days}">
          </div>
          
          <div>
            <div class="flex items-center space-x-3">
              <input type="checkbox" id="settings-use-internship" class="w-4 h-4 text-blue-600" ${this.config.settings.iot_use_internship ? 'checked' : ''}>
              <label for="settings-use-internship" class="text-sm font-medium text-gray-700">Использовать стажировку для ИОТ</label>
            </div>
          </div>
          
          <div class="bg-blue-50 p-4 rounded-lg">
            <h4 class="font-medium text-blue-800 mb-2">Доступные переменные:</h4>
            <div class="text-sm text-blue-700 space-x-4">
              <span>ДатаПроведения</span>
              <span>ДнейСтажировки</span>
              <span>ФИО</span>
              <span>Должность</span>
              <span>Отдел</span>
              <span>Вахта</span>
            </div>
          </div>
        </div>
      </div>
    `
    document.getElementById('step-5').insertAdjacentHTML('afterend', step6HTML)
  }
  
  generateStep7() {
    const step7HTML = `
      <div id="step-7" class="step hidden">
        <h2 class="text-2xl font-semibold text-gray-800 mb-6">
          <i class="fas fa-magic mr-2"></i>
          Генерация модулей
        </h2>
        <div class="text-center">
          <div class="mb-6">
            <i class="fas fa-check-circle text-green-500 text-4xl mb-4"></i>
            <h3 class="text-xl font-semibold text-gray-800 mb-2">Готово к генерации!</h3>
            <p class="text-gray-600">Система создаст готовые VBA-модули на основе ваших настроек</p>
          </div>
          
          <div class="bg-gray-50 rounded-lg p-6 mb-6">
            <h4 class="font-medium text-gray-800 mb-4">Будет создано:</h4>
            <div id="generation-preview" class="text-left space-y-2 text-sm text-gray-600">
              <div>• <span id="modules-count">9</span> модулей VBA (.bas файлы)</div>
              <div>• Лист "Ключи" (конфигурация Excel)</div>
              <div>• Файл config.json (настройки)</div>
              <div>• Инструкция по установке (README.txt)</div>
              <div>• Подробное руководство (INSTALL.md)</div>
            </div>
          </div>
          
          <button id="generate-btn" class="px-8 py-3 bg-green-600 text-white rounded-md hover:bg-green-700 transition-colors text-lg font-medium">
            <i class="fas fa-cogs mr-2"></i>
            Генерировать модули
          </button>
        </div>
      </div>
    `
    document.getElementById('step-6').insertAdjacentHTML('afterend', step7HTML)
    
    document.getElementById('generate-btn').addEventListener('click', () => this.generateModules())
  }
  
  nextStep() {
    if (this.currentStep < this.totalSteps) {
      this.collectCurrentStepData()
      this.showStep(this.currentStep + 1)
    } else if (this.currentStep === this.totalSteps) {
      this.generateModules()
    }
  }
  
  prevStep() {
    if (this.currentStep > 1) {
      this.showStep(this.currentStep - 1)
    }
  }
  
  showStep(stepNumber) {
    // Hide current step
    document.getElementById(`step-${this.currentStep}`).classList.add('hidden')
    document.getElementById(`step-${this.currentStep}`).classList.remove('active')
    
    // Show new step
    this.currentStep = stepNumber
    document.getElementById(`step-${this.currentStep}`).classList.remove('hidden')
    document.getElementById(`step-${this.currentStep}`).classList.add('active')
    
    this.updateProgress()
    this.updateNavigation()
  }
  
  updateProgress() {
    const progress = (this.currentStep / this.totalSteps) * 100
    document.getElementById('progress-bar').style.width = `${progress}%`
    document.getElementById('current-step').textContent = this.currentStep
  }
  
  updateNavigation() {
    const prevBtn = document.getElementById('prev-btn')
    const nextBtn = document.getElementById('next-btn')
    
    prevBtn.disabled = this.currentStep === 1
    prevBtn.classList.toggle('opacity-50', this.currentStep === 1)
    
    if (this.currentStep === this.totalSteps) {
      nextBtn.textContent = 'Генерировать'
      nextBtn.className = 'px-6 py-2 bg-green-600 text-white rounded-md hover:bg-green-700 transition-colors'
    } else {
      nextBtn.textContent = 'Далее'
      nextBtn.className = 'px-6 py-2 bg-blue-600 text-white rounded-md hover:bg-blue-700 transition-colors'
    }
  }
  
  collectCurrentStepData() {
    switch (this.currentStep) {
      case 1:
        this.config.client.name = document.getElementById('client-name').value
        this.config.client.industry = document.getElementById('industry').value
        this.config.client.inn = document.getElementById('inn').value
        break
        
      case 2:
        this.config.sheets.input = document.getElementById('input-sheet').value
        this.config.input_structure.header_row = parseInt(document.getElementById('header-row').value)
        this.config.input_structure.data_rows = [
          parseInt(document.getElementById('data-row-start').value),
          parseInt(document.getElementById('data-row-end').value)
        ]
        
        // Collect column mappings
        this.config.input_structure.columns = {
          fio: document.getElementById('col-fio').value,
          role: document.getElementById('col-role').value,
          dept: document.getElementById('col-dept').value,
          date: document.getElementById('col-date').value,
          shift: document.getElementById('col-shift').value,
          days: document.getElementById('col-days').value,
          snils: document.getElementById('col-snils').value,
          med: document.getElementById('col-med').value,
          flag: document.getElementById('col-flag').value
        }
        break
        
      case 3:
        this.collectDocumentSettings()
        break
        
      case 4:
        this.collectFeatureSettings()
        break
        
      case 5:
        this.collectPathSettings()
        break
        
      case 6:
        this.collectDateSettings()
        break
    }
  }
  
  collectDocumentSettings() {
    this.config.documents = []
    
    if (document.getElementById('doc-protocol-ot').checked) {
      this.config.documents.push({
        type: 'ПротоколОТ',
        enabled: true,
        templates_by_role: document.getElementById('doc-protocol-ot-role').checked
      })
    }
    
    if (document.getElementById('doc-protocol-iot').checked) {
      this.config.documents.push({
        type: 'ПротоколИОТ',
        enabled: true,
        templates_by_role: false
      })
    }
    
    if (document.getElementById('doc-excel-protocol').checked) {
      this.config.documents.push({
        type: 'ExcelПротокол',
        enabled: true,
        templates_by_role: false
      })
    }
    
    if (document.getElementById('doc-familiarization').checked) {
      this.config.documents.push({
        type: 'ЛистОзнакомления',
        enabled: true,
        templates_by_role: document.getElementById('doc-familiarization-role').checked
      })
    }
    
    // Add instruction documents
    const instructions = ['doc-primary', 'doc-electrical', 'doc-fire', 'doc-emergency']
    const instructionTypes = ['ПервичныйИнструктаж', 'Электробезопасность', 'ПожарныйИнструктаж', 'ГОЧС']
    
    instructions.forEach((id, index) => {
      if (document.getElementById(id).checked) {
        this.config.documents.push({
          type: instructionTypes[index],
          enabled: true,
          templates_by_role: false
        })
      }
    })
  }
  
  collectFeatureSettings() {
    this.config.features = {
      registry: document.getElementById('feature-registry').checked,
      training_sheet: document.getElementById('feature-training').checked,
      medical_sheet: document.getElementById('feature-medical').checked,
      journals: document.getElementById('feature-journals').checked,
      eisot_xml: document.getElementById('feature-eisot').checked,
      calculated_placeholders: document.getElementById('feature-formulas').checked
    }
  }
  
  collectPathSettings() {
    this.config.paths = {
      employees: document.getElementById('path-employees').value,
      templates: document.getElementById('path-templates').value,
      training: document.getElementById('path-training').value,
      instructions: document.getElementById('path-instructions').value,
      docs: document.getElementById('path-docs').value,
      journals: document.getElementById('path-journals').value
    }
  }
  
  collectDateSettings() {
    this.config.settings = {
      ot_offset_days: parseInt(document.getElementById('settings-ot-offset').value),
      iot_offset_days: parseInt(document.getElementById('settings-iot-offset').value),
      eb_offset_days: parseInt(document.getElementById('settings-eb-offset').value),
      iot_use_internship: document.getElementById('settings-use-internship').checked
    }
  }
  
  async generateModules() {
    this.collectCurrentStepData()
    
    const generateBtn = document.getElementById('generate-btn')
    generateBtn.innerHTML = '<i class="fas fa-spinner fa-spin mr-2"></i>Генерируется...'
    generateBtn.disabled = true
    
    try {
      const response = await fetch('/api/generate', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json'
        },
        body: JSON.stringify(this.config)
      })
      
      const result = await response.json()
      
      if (result.success) {
        this.showGenerationResult(result)
      } else {
        throw new Error(result.error || 'Ошибка генерации')
      }
    } catch (error) {
      console.error('Generation error:', error)
      alert('Ошибка генерации: ' + error.message)
      generateBtn.innerHTML = '<i class="fas fa-cogs mr-2"></i>Генерировать модули'
      generateBtn.disabled = false
    }
  }
  
  showGenerationResult(result) {
    // Hide wizard
    document.getElementById('wizard-container').classList.add('hidden')
    
    // Show result
    document.getElementById('generation-result').classList.remove('hidden')
    
    // Update stats
    const stats = result.stats
    document.getElementById('generation-stats').innerHTML = `
      <div class="grid grid-cols-3 gap-4 text-center">
        <div>
          <div class="font-semibold text-lg">${stats.modulesCount}</div>
          <div class="text-sm">VBA модулей</div>
        </div>
        <div>
          <div class="font-semibold text-lg">${stats.linesCount.toLocaleString()}</div>
          <div class="text-sm">строк кода</div>
        </div>
        <div>
          <div class="font-semibold text-lg">${stats.features}</div>
          <div class="text-sm">функций</div>
        </div>
      </div>
    `
    
    // Store archive for download
    this.generatedArchive = result.archive
  }
  
  downloadArchive() {
    if (!this.generatedArchive) {
      alert('Нет данных для скачивания')
      return
    }
    
    try {
      // Convert base64 to blob
      const binaryString = atob(this.generatedArchive)
      const bytes = new Uint8Array(binaryString.length)
      for (let i = 0; i < binaryString.length; i++) {
        bytes[i] = binaryString.charCodeAt(i)
      }
      
      const blob = new Blob([bytes], { type: 'application/json' })
      const url = URL.createObjectURL(blob)
      
      // Create download link
      const link = document.createElement('a')
      link.href = url
      link.download = `DAF_${this.config.client.name.replace(/[^a-zA-ZА-Яа-я0-9]/g, '_')}_${new Date().toISOString().split('T')[0]}.json`
      document.body.appendChild(link)
      link.click()
      document.body.removeChild(link)
      
      URL.revokeObjectURL(url)
    } catch (error) {
      console.error('Download error:', error)
      alert('Ошибка скачивания: ' + error.message)
    }
  }
  
  newProject() {
    // Reset to step 1
    document.getElementById('generation-result').classList.add('hidden')
    document.getElementById('wizard-container').classList.remove('hidden')
    
    this.config = this.getDefaultConfig()
    this.showStep(1)
    
    // Reset form values
    this.resetFormValues()
  }
  
  resetFormValues() {
    // Reset step 1
    document.getElementById('client-name').value = this.config.client.name
    document.getElementById('industry').value = this.config.client.industry
    document.getElementById('inn').value = this.config.client.inn
  }
}

// Initialize application when DOM is loaded
document.addEventListener('DOMContentLoaded', () => {
  new DAFGenerator()
})