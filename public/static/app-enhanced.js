// Enhanced DAF Generator - Document Automation Framework Generator v2.1
// Улучшенная версия с расширенными возможностями настройки

class DAFWizardEnhanced {
  constructor() {
    this.currentStep = 1
    this.totalSteps = 8
    this.keysConfig = null
    this.config = {
      client: {
        name: 'ООО "ГТК-ДВ"',
        inn: '7708294400',
        industry: 'mining'
      },
      paths: {
        employees: 'C:\\Сотрудники',
        templates: 'C:\\Шаблоны',
        training: 'C:\\Обучение',
        instructions: 'C:\\Инструктажи и стажировка',
        docs: 'C:\\Документы',
        journals: 'C\\Инструктажи и ЭБ'
      },
      features: {
        registry: true,
        training_sheet: true,
        medical_sheet: false,
        journals: true,
        eisot_xml: false,
        calculated_placeholders: true
      },
      settings: {
        ot_offset_days: 4,
        iot_offset_days: 0,
        eb_offset_days: 365,
        iot_use_internship: true
      },
      sheets: {
        input_name: 'Сотрудники',
        training_name: 'Обучение',
        medical_name: 'Медосмотр',
        registry_name: 'Реестр'
      },
      input_structure: {
        columns: {
          flag: { pos: 'A', name: 'Если есть ставим 1' },
          conduct_date: { pos: 'B', name: 'Дата проведения' },
          shift: { pos: 'C', name: 'Вахта' },
          internship_days: { pos: 'D', name: 'Дней стажировки' },
          fio: { pos: 'E', name: 'ФИО' },
          position: { pos: 'F', name: 'Должность' },
          department: { pos: 'G', name: 'Отдел/служба' },
          birth_date: { pos: 'H', name: 'Дата рождения' },
          snils: { pos: 'I', name: 'СНИЛС' },
          medical_exam: { pos: 'J', name: 'Медосмотр' },
          psych_exam: { pos: 'K', name: 'Псих освед.' }
        },
        data_rows: [3, 7]
      },
      documents: [
        { type: 'ОТ', name: 'Охрана труда', templates_by_role: false },
        { type: 'ИОТ', name: 'Инструкция по охране труда', templates_by_role: true },
        { type: 'Первичный инструктаж', name: 'Первичный инструктаж по ОТ', templates_by_role: false },
        { type: 'Электробезопасность', name: 'Электробезопасность', templates_by_role: false },
        { type: 'Пожарная безопасность', name: 'Пожарная безопасность', templates_by_role: false },
        { type: 'ГО и ЧС', name: 'Гражданская оборона и ЧС', templates_by_role: false }
      ],
      training_structure: {
        types: [
          { name: 'ИОТ,ЭБ', period: 365, offset_days: 0, description: 'Инструкция по охране труда и электробезопасность' },
          { name: 'ПП,СИЗ,ВФ', period: 1095, offset_days: 0, description: 'Пожарная профилактика, СИЗ, работа на высоте' },
          { name: 'ОТ - модуль В', period: 365, offset_days: 0, description: 'Охрана труда модуль В' },
          { name: 'Удостоверение A III', period: 3650, offset_days: 0, description: 'Удостоверение группы A III' },
          { name: 'Доп.Квалификация (пишем тут если есть)', period: 0, offset_days: 0, description: 'Дополнительная квалификация' },
          { name: 'Первичный инструктаж', period: 0, offset_days: 0, description: 'Первичный инструктаж на рабочем месте' },
          { name: 'Повторный инструктаж', period: 180, offset_days: 0, description: 'Повторный инструктаж (6 месяцев)' },
          { name: 'Стажировка', period: 0, offset_days: 3, description: 'Стажировка на рабочем месте' }
        ]
      },
      folder_structure: {
        employee_folders: [
          'Инструктажи',
          'Обучение по ОТ',
          'Медосмотр',
          'Документы',
          'Стажировка'
        ]
      },
      output_format: 'json' // Only ZIP archive format
    }

    this.initializeWizard()
  }

  initializeWizard() {
    this.generateAllSteps()
    this.bindEvents()
    this.updateProgress()
    this.showStep(1)
  }

  generateAllSteps() {
    this.generateStep1()
    this.generateStep2()
    this.generateStep3Enhanced()
    this.generateStep4()
    this.generateStep5Enhanced()
    this.generateStep6Enhanced()
    this.generateStep7Keys()
    this.generateStep8Enhanced()
  }

  generateStep1() {
    // Оригинальный step 1 остается без изменений
    const step1HTML = `
      <div id="step-1" class="step active">
        <h2 class="text-2xl font-semibold text-gray-800 mb-6">
          <i class="fas fa-building mr-2"></i>
          Информация о клиенте
        </h2>
        <div class="space-y-6">
          <div>
            <label class="block text-sm font-medium text-gray-700 mb-2">Название организации</label>
            <input type="text" id="client-name" class="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" 
                   placeholder="ООО &quot;ГТК-ДВ&quot;" value="${this.config.client.name}">
          </div>
          <div>
            <label class="block text-sm font-medium text-gray-700 mb-2">Отрасль</label>
            <select id="industry" class="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500">
              <option value="mining">Горнодобывающая промышленность</option>
              <option value="construction">Строительство</option>
              <option value="manufacturing">Производство</option>
              <option value="transport">Транспорт и логистика</option>
              <option value="other">Другое</option>
            </select>
          </div>
          <div>
            <label class="block text-sm font-medium text-gray-700 mb-2">ИНН</label>
            <input type="text" id="inn" class="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" 
                   placeholder="7708294400" value="${this.config.client.inn}">
          </div>
        </div>
      </div>
    `
    document.getElementById('steps-container').innerHTML = step1HTML
  }

  generateStep2() {
    const step2HTML = `
      <div id="step-2" class="step hidden">
        <h2 class="text-2xl font-semibold text-gray-800 mb-6">
          <i class="fas fa-folder mr-2"></i>
          Настройка путей
        </h2>
        <div class="space-y-6">
          <div class="grid grid-cols-2 gap-4">
            <div>
              <label class="block text-sm font-medium text-gray-700 mb-2">Корневая папка сотрудников</label>
              <input type="text" id="path-employees" class="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" 
                     value="${this.config.paths.employees}">
            </div>
            <div>
              <label class="block text-sm font-medium text-gray-700 mb-2">Папка шаблонов</label>
              <input type="text" id="path-templates" class="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" 
                     value="${this.config.paths.templates}">
            </div>
            <div>
              <label class="block text-sm font-medium text-gray-700 mb-2">Папка обучения</label>
              <input type="text" id="path-training" class="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" 
                     value="${this.config.paths.training}">
            </div>
            <div>
              <label class="block text-sm font-medium text-gray-700 mb-2">Папка инструктажей</label>
              <input type="text" id="path-instructions" class="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" 
                     value="${this.config.paths.instructions}">
            </div>
            <div>
              <label class="block text-sm font-medium text-gray-700 mb-2">Папка готовых документов</label>
              <input type="text" id="path-docs" class="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" 
                     value="${this.config.paths.docs}">
            </div>
            <div>
              <label class="block text-sm font-medium text-gray-700 mb-2">Папка журналов</label>
              <input type="text" id="path-journals" class="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" 
                     value="${this.config.paths.journals}">
            </div>
          </div>
        </div>
      </div>
    `
    document.getElementById('step-1').insertAdjacentHTML('afterend', step2HTML)
  }

  generateStep3Enhanced() {
    const documentsHTML = this.config.documents.map((doc, index) => `
      <div class="flex items-center space-x-3 p-3 bg-gray-50 rounded-lg" data-doc-index="${index}">
        <input type="checkbox" id="doc-${index}" class="w-4 h-4 text-blue-600" ${doc.enabled !== false ? 'checked' : ''}>
        <div class="flex-1">
          <input type="text" id="doc-type-${index}" class="w-32 px-2 py-1 text-sm border border-gray-300 rounded" 
                 value="${doc.type}" placeholder="Тип документа">
          <input type="text" id="doc-name-${index}" class="w-48 px-2 py-1 text-sm border border-gray-300 rounded ml-2" 
                 value="${doc.name}" placeholder="Полное название">
        </div>
        <div class="flex items-center space-x-2">
          <input type="checkbox" id="doc-role-${index}" class="w-4 h-4 text-blue-600" ${doc.templates_by_role ? 'checked' : ''}>
          <label for="doc-role-${index}" class="text-xs text-gray-600">По должности</label>
        </div>
        <button type="button" class="text-red-500 hover:text-red-700" onclick="wizard.removeDocument(${index})">
          <i class="fas fa-trash"></i>
        </button>
      </div>
    `).join('')

    const step3HTML = `
      <div id="step-3" class="step hidden">
        <h2 class="text-2xl font-semibold text-gray-800 mb-6">
          <i class="fas fa-file-alt mr-2"></i>
          Типы документов
        </h2>
        <div class="space-y-6">
          <div>
            <div class="flex justify-between items-center mb-4">
              <h3 class="text-lg font-medium text-gray-700">Документы для генерации</h3>
              <button type="button" id="add-document" class="px-3 py-1 bg-green-600 text-white text-sm rounded hover:bg-green-700">
                <i class="fas fa-plus mr-1"></i>Добавить документ
              </button>
            </div>
            <div class="space-y-3" id="documents-list">
              ${documentsHTML}
            </div>
            <div class="mt-4 p-4 bg-blue-50 rounded-lg">
              <h4 class="font-medium text-blue-800 mb-2">Что означает "Выбор шаблона по должности"?</h4>
              <p class="text-sm text-blue-700">
                Если включено - система будет искать шаблон по имени: <strong>[Тип]_[Должность].docx</strong><br>
                Например: <code>ИОТ_Водитель.docx</code>, <code>ИОТ_Слесарь.docx</code><br>
                Если выключено - используется общий шаблон: <strong>[Тип].docx</strong>
              </p>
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
                <input type="checkbox" id="feature-registry" class="w-4 h-4 text-blue-600" ${this.config.features.registry ? 'checked' : ''}>
                <label for="feature-registry" class="text-sm font-medium text-gray-700">Реестр протоколов (с автонумерацией)</label>
              </div>
              <div class="flex items-center space-x-3">
                <input type="checkbox" id="feature-training" class="w-4 h-4 text-blue-600" ${this.config.features.training_sheet ? 'checked' : ''}>
                <label for="feature-training" class="text-sm font-medium text-gray-700">Лист "Обучение" (настраиваемый)</label>
              </div>
              <div class="flex items-center space-x-3">
                <input type="checkbox" id="feature-medical" class="w-4 h-4 text-blue-600" ${this.config.features.medical_sheet ? 'checked' : ''}>
                <label for="feature-medical" class="text-sm font-medium text-gray-700">Лист "Медосмотр" (сроки действия)</label>
              </div>
            </div>
          </div>
          
          <div>
            <h3 class="text-lg font-medium text-gray-700 mb-4">Журналы</h3>
            <div class="space-y-3">
              <div class="flex items-center space-x-3">
                <input type="checkbox" id="feature-journals" class="w-4 h-4 text-blue-600" ${this.config.features.journals ? 'checked' : ''}>
                <label for="feature-journals" class="text-sm font-medium text-gray-700">Журналы инструктажей (общие и отдельные)</label>
              </div>
            </div>
          </div>
          
          <div>
            <h3 class="text-lg font-medium text-gray-700 mb-4">Интеграции</h3>
            <div class="space-y-3">
              <div class="flex items-center space-x-3">
                <input type="checkbox" id="feature-eisot" class="w-4 h-4 text-blue-600" ${this.config.features.eisot_xml ? 'checked' : ''}>
                <label for="feature-eisot" class="text-sm font-medium text-gray-700">ЕИСОТ XML (из Excel-протокола)</label>
              </div>
            </div>
          </div>
          
          <div>
            <h3 class="text-lg font-medium text-gray-700 mb-4">Продвинутые</h3>
            <div class="space-y-3">
              <div class="flex items-center space-x-3">
                <input type="checkbox" id="feature-formulas" class="w-4 h-4 text-blue-600" ${this.config.features.calculated_placeholders ? 'checked' : ''}>
                <label for="feature-formulas" class="text-sm font-medium text-gray-700">Вычисляемые плейсхолдеры (формулы)</label>
              </div>
            </div>
          </div>
        </div>
      </div>
    `
    document.getElementById('step-3').insertAdjacentHTML('afterend', step4HTML)
  }

  generateStep5Enhanced() {
    const foldersHTML = this.config.folder_structure.employee_folders.map((folder, index) => `
      <div class="flex items-center space-x-3 p-2 bg-gray-50 rounded" data-folder-index="${index}">
        <input type="text" class="flex-1 px-2 py-1 text-sm border border-gray-300 rounded" 
               value="${folder}" id="folder-${index}">
        <button type="button" class="text-red-500 hover:text-red-700" onclick="wizard.removeFolder(${index})">
          <i class="fas fa-trash"></i>
        </button>
      </div>
    `).join('')

    const step5HTML = `
      <div id="step-5" class="step hidden">
        <h2 class="text-2xl font-semibold text-gray-800 mb-6">
          <i class="fas fa-folder-tree mr-2"></i>
          Структура папок
        </h2>
        <div class="space-y-6">
          <div>
            <h3 class="text-lg font-medium text-gray-700 mb-4">Настройка Excel листов</h3>
            <div class="grid grid-cols-2 gap-4">
              <div>
                <label class="block text-sm font-medium text-gray-700 mb-2">Лист сотрудников</label>
                <input type="text" id="sheet-input" class="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" 
                       value="${this.config.sheets.input_name}">
              </div>
              <div>
                <label class="block text-sm font-medium text-gray-700 mb-2">Лист обучения</label>
                <input type="text" id="sheet-training" class="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" 
                       value="${this.config.sheets.training_name}">
              </div>
              <div>
                <label class="block text-sm font-medium text-gray-700 mb-2">Лист медосмотра</label>
                <input type="text" id="sheet-medical" class="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" 
                       value="${this.config.sheets.medical_name}">
              </div>
              <div>
                <label class="block text-sm font-medium text-gray-700 mb-2">Лист реестра</label>
                <input type="text" id="sheet-registry" class="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500" 
                       value="${this.config.sheets.registry_name}">
              </div>
            </div>
          </div>
          
          <div>
            <div class="flex justify-between items-center mb-4">
              <h3 class="text-lg font-medium text-gray-700">Папки внутри директории сотрудника</h3>
              <button type="button" id="add-folder" class="px-3 py-1 bg-green-600 text-white text-sm rounded hover:bg-green-700">
                <i class="fas fa-plus mr-1"></i>Добавить папку
              </button>
            </div>
            <div class="space-y-2" id="folders-list">
              ${foldersHTML}
            </div>
          </div>
        </div>
      </div>
    `
    document.getElementById('step-4').insertAdjacentHTML('afterend', step5HTML)
  }

  generateStep6Enhanced() {
    const columnsHTML = Object.entries(this.config.input_structure.columns).map(([key, col]) => `
      <div class="flex items-center space-x-3 p-3 bg-gray-50 rounded-lg" data-col-key="${key}">
        <div>
          <label class="block text-xs font-medium text-gray-500">Колонка</label>
          <select class="w-16 px-2 py-1 text-sm border border-gray-300 rounded" id="col-pos-${key}">
            ${'ABCDEFGHIJKLMNOPQRSTUVWXYZ'.split('').map(letter => 
              `<option value="${letter}" ${col.pos === letter ? 'selected' : ''}>${letter}</option>`
            ).join('')}
          </select>
        </div>
        <div class="flex-1">
          <label class="block text-xs font-medium text-gray-500">Название</label>
          <input type="text" id="col-name-${key}" class="w-full px-2 py-1 text-sm border border-gray-300 rounded" 
                 value="${col.name}">
        </div>
        <div>
          <label class="block text-xs font-medium text-gray-500">Тип</label>
          <span class="text-xs text-gray-600">${this.getColumnTypeDescription(key)}</span>
        </div>
        ${key.startsWith('custom_') ? `
          <button type="button" class="text-red-500 hover:text-red-700" onclick="wizard.removeColumn('${key}')">
            <i class="fas fa-trash"></i>
          </button>
        ` : '<div class="w-8"></div>'}
      </div>
    `).join('')

    const trainingTypesHTML = this.config.training_structure.types.map((type, index) => `
      <div class="flex items-center space-x-3 p-2 bg-gray-50 rounded" data-training-index="${index}">
        <div class="flex-1">
          <input type="text" class="w-full px-2 py-1 text-sm border border-gray-300 rounded" 
                 value="${type.name}" id="training-name-${index}">
        </div>
        <div class="w-24">
          <input type="number" class="w-full px-2 py-1 text-sm border border-gray-300 rounded" 
                 value="${type.period}" id="training-period-${index}" placeholder="Дни">
        </div>
        <div class="w-24">
          <input type="number" class="w-full px-2 py-1 text-sm border border-gray-300 rounded" 
                 value="${type.offset_days}" id="training-offset-${index}" placeholder="Смещение">
        </div>
        <button type="button" class="text-red-500 hover:text-red-700" onclick="wizard.removeTrainingType(${index})">
          <i class="fas fa-trash"></i>
        </button>
      </div>
    `).join('')

    const step6HTML = `
      <div id="step-6" class="step hidden">
        <h2 class="text-2xl font-semibold text-gray-800 mb-6">
          <i class="fas fa-table mr-2"></i>
          Структура данных
        </h2>
        
        <div class="space-y-8">
          <div>
            <div class="flex justify-between items-center mb-4">
              <h3 class="text-lg font-medium text-gray-700">Колонки листа сотрудников</h3>
              <button type="button" id="add-column" class="px-3 py-1 bg-green-600 text-white text-sm rounded hover:bg-green-700">
                <i class="fas fa-plus mr-1"></i>Добавить колонку
              </button>
            </div>
            <div class="space-y-3" id="columns-list">
              ${columnsHTML}
            </div>
            <div class="mt-4">
              <label class="block text-sm font-medium text-gray-700 mb-2">Диапазон строк с данными</label>
              <div class="flex items-center space-x-3">
                <span class="text-sm text-gray-600">С</span>
                <input type="number" id="data-row-start" class="w-20 px-2 py-1 border border-gray-300 rounded" 
                       value="${this.config.input_structure.data_rows[0]}">
                <span class="text-sm text-gray-600">по</span>
                <input type="number" id="data-row-end" class="w-20 px-2 py-1 border border-gray-300 rounded" 
                       value="${this.config.input_structure.data_rows[1]}">
                <span class="text-sm text-gray-600">строку</span>
              </div>
            </div>
          </div>

          <div id="training-structure-section" class="${this.config.features.training_sheet ? '' : 'hidden'}">
            <div class="flex justify-between items-center mb-4">
              <h3 class="text-lg font-medium text-gray-700">Виды обучения в листе "Обучение"</h3>
              <button type="button" id="add-training-type" class="px-3 py-1 bg-green-600 text-white text-sm rounded hover:bg-green-700">
                <i class="fas fa-plus mr-1"></i>Добавить вид
              </button>
            </div>
            <div class="space-y-2">
              <div class="flex items-center space-x-3 text-sm font-medium text-gray-700 px-2">
                <div class="flex-1">Название</div>
                <div class="w-24 text-center">Период (дни)</div>
                <div class="w-24 text-center">Смещение</div>
                <div class="w-8"></div>
              </div>
              <div id="training-types-list">
                ${trainingTypesHTML}
              </div>
            </div>
          </div>
        </div>
      </div>
    `
    document.getElementById('step-5').insertAdjacentHTML('afterend', step6HTML)
  }

  generateStep7Keys() {
    const step7HTML = `
      <div id="step-7" class="step hidden">
        <h2 class="text-2xl font-semibold text-gray-800 mb-6">
          <i class="fas fa-upload mr-2"></i>
          Конфигурация Keys.csv (опционально)
        </h2>
        
        <div class="space-y-6">
          <div class="bg-blue-50 border border-blue-200 rounded-lg p-4">
            <div class="flex items-start">
              <i class="fas fa-info-circle text-blue-500 mt-1 mr-3"></i>
              <div>
                <h3 class="font-medium text-blue-800">Расширенная конфигурация</h3>
                <p class="text-sm text-blue-700 mt-1">
                  Загрузите файл Keys.csv для использования детальных настроек из Excel файла "Оптимизация.xlsx"
                </p>
              </div>
            </div>
          </div>

          <div class="border-2 border-dashed border-gray-300 rounded-lg p-8 text-center" id="keys-upload-area">
            <i class="fas fa-cloud-upload-alt text-4xl text-gray-400 mb-4"></i>
            <h3 class="text-lg font-medium text-gray-700 mb-2">Загрузить Keys.csv</h3>
            <p class="text-sm text-gray-500 mb-4">Перетащите файл сюда или нажмите для выбора</p>
            <input type="file" id="keys-file-input" accept=".csv" class="hidden">
            <button type="button" id="keys-browse-btn" class="px-4 py-2 bg-blue-600 text-white rounded hover:bg-blue-700">
              Выбрать файл
            </button>
          </div>

          <div id="keys-status" class="hidden">
            <div class="bg-green-50 border border-green-200 rounded-lg p-4">
              <div class="flex items-center">
                <i class="fas fa-check-circle text-green-500 mr-3"></i>
                <div>
                  <h4 class="font-medium text-green-800">Файл Keys.csv загружен</h4>
                  <div id="keys-stats" class="text-sm text-green-600 mt-1"></div>
                </div>
                <button type="button" id="keys-remove-btn" class="ml-auto text-red-500 hover:text-red-700">
                  <i class="fas fa-times"></i>
                </button>
              </div>
            </div>
          </div>

          <div class="text-sm text-gray-600">
            <h4 class="font-medium mb-2">Что содержит Keys.csv:</h4>
            <ul class="list-disc list-inside space-y-1">
              <li>Основные настройки системы (смещения дат, пути к папкам)</li>
              <li>Сроки медосмотров по должностям</li>
              <li>Отделы/службы по должностям</li>
              <li>Вычисляемые плейсхолдеры для документов</li>
              <li>Правила выбора шаблонов по должностям</li>
              <li>Структуру папок сотрудников</li>
            </ul>
          </div>
        </div>
      </div>
    `
    document.getElementById('step-6').insertAdjacentHTML('afterend', step7HTML)
    this.bindKeysEvents()
  }

  generateStep8Enhanced() {
    const step8HTML = `
      <div id="step-8" class="step hidden">
        <h2 class="text-2xl font-semibold text-gray-800 mb-6">
          <i class="fas fa-rocket mr-2"></i>
          Генерация системы
        </h2>
        
        <div class="space-y-6">
          <div>
            <h3 class="text-lg font-medium text-gray-700 mb-4">Формат вывода</h3>
            <div class="space-y-3">
              <div class="flex items-center p-3 border rounded-lg bg-blue-50 border-blue-200">
                <input type="hidden" name="output-format" value="json">
                <div>
                  <div class="font-medium text-sm">📦 ZIP архив (единственный доступный формат)</div>
                  <div class="text-xs text-gray-600">Полный архив с VBA модулями, конфигурацией и документацией. Готов для импорта в Excel.</div>
                </div>
              </div>
            </div>
          </div>

          <div class="bg-gray-50 rounded-lg p-6">
            <h3 class="text-lg font-medium text-gray-800 mb-4">Краткая сводка настроек:</h3>
            <div id="settings-summary" class="space-y-2 text-sm">
              <!-- Будет заполнено JavaScript -->
            </div>
          </div>
          
          <div class="text-center">
            <button type="button" id="generate-system" class="px-8 py-4 bg-blue-600 text-white font-medium rounded-lg hover:bg-blue-700 transition-colors">
              <i class="fas fa-cogs mr-2"></i>
              Генерировать систему автоматизации
            </button>
          </div>
        </div>
      </div>
    `
    document.getElementById('step-7').insertAdjacentHTML('afterend', step8HTML)
  }

  bindEvents() {
    // Navigation events
    document.getElementById('next-btn').addEventListener('click', () => this.nextStep())
    document.getElementById('prev-btn').addEventListener('click', () => this.prevStep())

    // Step 3 events
    document.getElementById('add-document').addEventListener('click', () => this.addDocument())

    // Step 5 events  
    document.getElementById('add-folder').addEventListener('click', () => this.addFolder())

    // Step 6 events
    document.getElementById('add-column').addEventListener('click', () => this.addColumn())
    document.getElementById('add-training-type').addEventListener('click', () => this.addTrainingType())

    // Step 8 events (moved from step 7)
    document.getElementById('generate-system').addEventListener('click', () => this.generateSystem())

    // Feature toggles
    document.getElementById('feature-training').addEventListener('change', (e) => {
      const section = document.getElementById('training-structure-section')
      if (e.target.checked) {
        section.classList.remove('hidden')
      } else {
        section.classList.add('hidden')
      }
    })
  }

  bindKeysEvents() {
    const keysInput = document.getElementById('keys-file-input')
    const browseBtn = document.getElementById('keys-browse-btn')
    const uploadArea = document.getElementById('keys-upload-area')
    const removeBtn = document.getElementById('keys-remove-btn')

    browseBtn.addEventListener('click', () => keysInput.click())

    keysInput.addEventListener('change', (e) => {
      const file = e.target.files[0]
      if (file && file.name.endsWith('.csv')) {
        this.handleKeysFile(file)
      }
    })

    // Drag and drop
    uploadArea.addEventListener('dragover', (e) => {
      e.preventDefault()
      uploadArea.classList.add('border-blue-300', 'bg-blue-50')
    })

    uploadArea.addEventListener('dragleave', (e) => {
      e.preventDefault()
      uploadArea.classList.remove('border-blue-300', 'bg-blue-50')
    })

    uploadArea.addEventListener('drop', (e) => {
      e.preventDefault()
      uploadArea.classList.remove('border-blue-300', 'bg-blue-50')
      
      const file = e.dataTransfer.files[0]
      if (file && file.name.endsWith('.csv')) {
        this.handleKeysFile(file)
      }
    })

    if (removeBtn) {
      removeBtn.addEventListener('click', () => {
        this.keysConfig = null
        document.getElementById('keys-status').classList.add('hidden')
        document.getElementById('keys-upload-area').classList.remove('hidden')
        keysInput.value = ''
      })
    }
  }

  async handleKeysFile(file) {
    try {
      const content = await file.text()
      
      // Простая валидация CSV
      if (!content.includes('Ключ') || !content.includes('Значение')) {
        alert('Неверный формат файла. Ожидается Keys.csv с конфигурационными данными.')
        return
      }

      this.keysConfig = content
      
      // Показываем статус загрузки
      const lines = content.split('\n').filter(line => line.trim() && !line.startsWith('#'))
      document.getElementById('keys-stats').innerHTML = `
        Файл: ${file.name} (${(file.size / 1024).toFixed(1)} KB)<br>
        Строк данных: ${lines.length}
      `
      
      document.getElementById('keys-upload-area').classList.add('hidden')
      document.getElementById('keys-status').classList.remove('hidden')
      
    } catch (error) {
      alert('Ошибка чтения файла: ' + error.message)
    }
  }

  getColumnTypeDescription(key) {
    const descriptions = {
      flag: 'Выбор (1/0)',
      conduct_date: 'Дата проведения',
      shift: 'Номер вахты',
      internship_days: 'Количество дней',
      fio: 'ФИО сотрудника',
      position: 'Должность',  
      department: 'Отдел/служба',
      birth_date: 'Дата рождения',
      snils: 'СНИЛС',
      medical_exam: 'Дата медосмотра',
      psych_exam: 'Дата псих. осв.'
    }
    return descriptions[key] || 'Текст'
  }

  addDocument() {
    const newDoc = {
      type: 'Новый документ',
      name: 'Описание документа',
      templates_by_role: false,
      enabled: true
    }
    this.config.documents.push(newDoc)
    this.refreshDocumentsList()
  }

  removeDocument(index) {
    this.config.documents.splice(index, 1)
    this.refreshDocumentsList()
  }

  refreshDocumentsList() {
    const documentsHTML = this.config.documents.map((doc, index) => `
      <div class="flex items-center space-x-3 p-3 bg-gray-50 rounded-lg" data-doc-index="${index}">
        <input type="checkbox" id="doc-${index}" class="w-4 h-4 text-blue-600" ${doc.enabled !== false ? 'checked' : ''}>
        <div class="flex-1">
          <input type="text" id="doc-type-${index}" class="w-32 px-2 py-1 text-sm border border-gray-300 rounded" 
                 value="${doc.type}" placeholder="Тип документа">
          <input type="text" id="doc-name-${index}" class="w-48 px-2 py-1 text-sm border border-gray-300 rounded ml-2" 
                 value="${doc.name}" placeholder="Полное название">
        </div>
        <div class="flex items-center space-x-2">
          <input type="checkbox" id="doc-role-${index}" class="w-4 h-4 text-blue-600" ${doc.templates_by_role ? 'checked' : ''}>
          <label for="doc-role-${index}" class="text-xs text-gray-600">По должности</label>
        </div>
        <button type="button" class="text-red-500 hover:text-red-700" onclick="wizard.removeDocument(${index})">
          <i class="fas fa-trash"></i>
        </button>
      </div>
    `).join('')

    document.getElementById('documents-list').innerHTML = documentsHTML
  }

  addFolder() {
    this.config.folder_structure.employee_folders.push('Новая папка')
    this.refreshFoldersList()
  }

  removeFolder(index) {
    this.config.folder_structure.employee_folders.splice(index, 1)
    this.refreshFoldersList()
  }

  refreshFoldersList() {
    const foldersHTML = this.config.folder_structure.employee_folders.map((folder, index) => `
      <div class="flex items-center space-x-3 p-2 bg-gray-50 rounded" data-folder-index="${index}">
        <input type="text" class="flex-1 px-2 py-1 text-sm border border-gray-300 rounded" 
               value="${folder}" id="folder-${index}">
        <button type="button" class="text-red-500 hover:text-red-700" onclick="wizard.removeFolder(${index})">
          <i class="fas fa-trash"></i>
        </button>
      </div>
    `).join('')

    document.getElementById('folders-list').innerHTML = foldersHTML
  }

  addTrainingType() {
    this.config.training_structure.types.push({
      name: 'Новый вид обучения',
      period: 365,
      offset_days: 0
    })
    this.refreshTrainingTypesList()
  }

  removeTrainingType(index) {
    this.config.training_structure.types.splice(index, 1)
    this.refreshTrainingTypesList()
  }

  refreshTrainingTypesList() {
    const trainingTypesHTML = this.config.training_structure.types.map((type, index) => `
      <div class="flex items-center space-x-3 p-2 bg-gray-50 rounded" data-training-index="${index}">
        <div class="flex-1">
          <input type="text" class="w-full px-2 py-1 text-sm border border-gray-300 rounded" 
                 value="${type.name}" id="training-name-${index}">
        </div>
        <div class="w-24">
          <input type="number" class="w-full px-2 py-1 text-sm border border-gray-300 rounded" 
                 value="${type.period}" id="training-period-${index}" placeholder="Дни">
        </div>
        <div class="w-24">
          <input type="number" class="w-full px-2 py-1 text-sm border border-gray-300 rounded" 
                 value="${type.offset_days}" id="training-offset-${index}" placeholder="Смещение">
        </div>
        <button type="button" class="text-red-500 hover:text-red-700" onclick="wizard.removeTrainingType(${index})">
          <i class="fas fa-trash"></i>
        </button>
      </div>
    `).join('')

    document.getElementById('training-types-list').innerHTML = trainingTypesHTML
  }

  addColumn() {
    // Generate next available letter
    const existingPositions = Object.values(this.config.input_structure.columns).map(col => col.pos)
    const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
    let nextPos = 'A'
    
    for (let letter of alphabet) {
      if (!existingPositions.includes(letter)) {
        nextPos = letter
        break
      }
    }
    
    // Generate unique key
    const newKey = 'custom_' + Date.now()
    
    this.config.input_structure.columns[newKey] = {
      pos: nextPos,
      name: 'Новая колонка'
    }
    
    this.refreshColumnsList()
  }

  removeColumn(key) {
    // Don't allow removing core columns
    const coreColumns = ['flag', 'fio', 'position', 'department', 'hire_date', 'birth_date']
    if (coreColumns.includes(key)) {
      alert('Нельзя удалить основные колонки (ФИО, Должность, и т.д.)')
      return
    }
    
    delete this.config.input_structure.columns[key]
    this.refreshColumnsList()
  }

  refreshColumnsList() {
    const columnsHTML = Object.entries(this.config.input_structure.columns).map(([key, col]) => `
      <div class="flex items-center space-x-3 p-3 bg-gray-50 rounded-lg" data-col-key="${key}">
        <div>
          <label class="block text-xs font-medium text-gray-500">Колонка</label>
          <select class="w-16 px-2 py-1 text-sm border border-gray-300 rounded" id="col-pos-${key}">
            ${'ABCDEFGHIJKLMNOPQRSTUVWXYZ'.split('').map(letter => 
              `<option value="${letter}" ${col.pos === letter ? 'selected' : ''}>${letter}</option>`
            ).join('')}
          </select>
        </div>
        <div class="flex-1">
          <label class="block text-xs font-medium text-gray-500">Название</label>
          <input type="text" id="col-name-${key}" class="w-full px-2 py-1 text-sm border border-gray-300 rounded" 
                 value="${col.name}">
        </div>
        <div>
          <label class="block text-xs font-medium text-gray-500">Тип</label>
          <span class="text-xs text-gray-600">${this.getColumnTypeDescription(key)}</span>
        </div>
        ${key.startsWith('custom_') ? `
          <button type="button" class="text-red-500 hover:text-red-700" onclick="wizard.removeColumn('${key}')">
            <i class="fas fa-trash"></i>
          </button>
        ` : '<div class="w-8"></div>'}
      </div>
    `).join('')

    document.getElementById('columns-list').innerHTML = columnsHTML
  }

  collectFormData() {
    // Step 1 - Client info
    this.config.client.name = document.getElementById('client-name').value
    this.config.client.industry = document.getElementById('industry').value  
    this.config.client.inn = document.getElementById('inn').value

    // Step 2 - Paths
    this.config.paths.employees = document.getElementById('path-employees').value
    this.config.paths.templates = document.getElementById('path-templates').value
    this.config.paths.training = document.getElementById('path-training').value
    this.config.paths.instructions = document.getElementById('path-instructions').value
    this.config.paths.docs = document.getElementById('path-docs').value
    this.config.paths.journals = document.getElementById('path-journals').value

    // Step 3 - Documents
    this.config.documents.forEach((doc, index) => {
      const docElement = document.getElementById(`doc-${index}`)
      const typeElement = document.getElementById(`doc-type-${index}`)
      const nameElement = document.getElementById(`doc-name-${index}`)
      const roleElement = document.getElementById(`doc-role-${index}`)

      if (docElement) doc.enabled = docElement.checked
      if (typeElement) doc.type = typeElement.value
      if (nameElement) doc.name = nameElement.value
      if (roleElement) doc.templates_by_role = roleElement.checked
    })

    // Step 4 - Features
    this.config.features.registry = document.getElementById('feature-registry').checked
    this.config.features.training_sheet = document.getElementById('feature-training').checked
    this.config.features.medical_sheet = document.getElementById('feature-medical').checked
    this.config.features.journals = document.getElementById('feature-journals').checked
    this.config.features.eisot_xml = document.getElementById('feature-eisot').checked
    this.config.features.calculated_placeholders = document.getElementById('feature-formulas').checked

    // Step 5 - Sheets and folders
    this.config.sheets.input_name = document.getElementById('sheet-input').value
    this.config.sheets.training_name = document.getElementById('sheet-training').value
    this.config.sheets.medical_name = document.getElementById('sheet-medical').value
    this.config.sheets.registry_name = document.getElementById('sheet-registry').value

    this.config.folder_structure.employee_folders.forEach((folder, index) => {
      const element = document.getElementById(`folder-${index}`)
      if (element) {
        this.config.folder_structure.employee_folders[index] = element.value
      }
    })

    // Step 6 - Column structure
    Object.keys(this.config.input_structure.columns).forEach(key => {
      const posElement = document.getElementById(`col-pos-${key}`)
      const nameElement = document.getElementById(`col-name-${key}`)
      
      if (posElement) this.config.input_structure.columns[key].pos = posElement.value
      if (nameElement) this.config.input_structure.columns[key].name = nameElement.value
    })

    const startRow = document.getElementById('data-row-start')
    const endRow = document.getElementById('data-row-end')
    if (startRow && endRow) {
      this.config.input_structure.data_rows = [parseInt(startRow.value), parseInt(endRow.value)]
    }

    // Training types
    this.config.training_structure.types.forEach((type, index) => {
      const nameElement = document.getElementById(`training-name-${index}`)
      const periodElement = document.getElementById(`training-period-${index}`)
      const offsetElement = document.getElementById(`training-offset-${index}`)

      if (nameElement) type.name = nameElement.value
      if (periodElement) type.period = parseInt(periodElement.value) || 0
      if (offsetElement) type.offset_days = parseInt(offsetElement.value) || 0
    })

    // Step 7 - Keys.csv configuration
    if (this.keysConfig) {
      this.config.keysCSVContent = this.keysConfig
    }

    // Step 8 - Output format
    const formatRadio = document.querySelector('input[name="output-format"]:checked')
    if (formatRadio) {
      this.config.output_format = formatRadio.value
    }
  }

  updateSettingsSummary() {
    const summary = document.getElementById('settings-summary')
    if (!summary) return

    this.collectFormData()

    const enabledDocs = this.config.documents.filter(doc => doc.enabled !== false)
    const enabledFeatures = Object.entries(this.config.features)
      .filter(([key, value]) => value)
      .map(([key]) => key)

    summary.innerHTML = `
      <div><strong>Клиент:</strong> ${this.config.client.name} (${this.config.client.industry})</div>
      <div><strong>Документы:</strong> ${enabledDocs.map(d => d.type).join(', ')}</div>
      <div><strong>Включенные функции:</strong> ${enabledFeatures.join(', ')}</div>
      <div><strong>Колонки данных:</strong> ${Object.entries(this.config.input_structure.columns).map(([k, v]) => `${v.pos}:${v.name}`).join(', ')}</div>
      <div><strong>Формат вывода:</strong> ${this.config.output_format === 'vba' ? 'VBA модули' : 'JSON конфигурация'}</div>
    `
  }

  async generateSystem() {
    this.collectFormData()

    const generateBtn = document.getElementById('generate-system')
    const originalText = generateBtn.innerHTML
    generateBtn.innerHTML = '<i class="fas fa-spinner fa-spin mr-2"></i>Генерирую систему...'
    generateBtn.disabled = true

    try {
      console.log('Отправка конфигурации:', this.config)

      const response = await fetch('/api/generate', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json'
        },
        body: JSON.stringify(this.config)
      })

      if (!response.ok) {
        throw new Error(`HTTP error! status: ${response.status}`)
      }

      const result = await response.json()

      if (result.success) {
        this.showGenerationComplete(result)
      } else {
        throw new Error(result.error || 'Ошибка генерации')
      }
    } catch (error) {
      console.error('Ошибка генерации:', error)
      alert('Ошибка при генерации системы: ' + error.message)
    } finally {
      generateBtn.innerHTML = originalText
      generateBtn.disabled = false
    }
  }

  showGenerationComplete(result) {
    const container = document.getElementById('wizard-container')
    
    const isVBAFormat = result.output_format === 'vba'
    const stats = result.stats || {}
    
    container.innerHTML = `
      <div class="text-center py-8">
        <i class="fas fa-check-circle text-green-500 text-6xl mb-4"></i>
        <h2 class="text-2xl font-semibold text-gray-800 mb-4">
          ${isVBAFormat ? 'VBA система готова!' : 'Архив модулей создан!'}
        </h2>
        
        <div class="bg-gray-50 rounded-lg p-4 mb-6 text-left">
          <h3 class="font-medium mb-2">Статистика генерации:</h3>
          <div class="text-sm space-y-1">
            ${isVBAFormat ? `
              <div><strong>Формат:</strong> Готовый VBA код для копирования</div>
              <div><strong>Строк кода:</strong> ${stats.lines_count || 'N/A'}</div>
              <div><strong>Размер:</strong> ${Math.round((stats.size_bytes || 0) / 1024)} KB</div>
              <div><strong>Клиент:</strong> ${stats.client_name || 'Не указан'}</div>
            ` : `
              <div><strong>Формат:</strong> ZIP архив с модулями</div>
              <div><strong>Модулей:</strong> ${stats.modulesCount || 'N/A'}</div>
              <div><strong>Строк кода:</strong> ${stats.linesCount || 'N/A'}</div>
              <div><strong>Функций:</strong> ${stats.features || 'N/A'}</div>
            `}
          </div>
        </div>

        <div class="space-y-4">
          <button id="download-result" class="px-8 py-3 bg-green-600 text-white rounded-md hover:bg-green-700 transition-colors">
            <i class="fas fa-download mr-2"></i>
            ${isVBAFormat ? 'Скачать VBA код (.bas)' : 'Скачать архив (.zip)'}
          </button>
          
          ${isVBAFormat ? `
            <div class="bg-blue-50 rounded-lg p-4 text-left">
              <h4 class="font-medium text-blue-800 mb-2">Инструкция по установке:</h4>
              <ol class="text-sm text-blue-700 space-y-1">
                <li>1. Скачайте .bas файл</li>
                <li>2. Откройте ваш Excel файл с данными</li>
                <li>3. Нажмите Alt+F11 (откроется VBA редактор)</li>
                <li>4. Создайте новый модуль (Insert → Module)</li>
                <li>5. Скопируйте содержимое .bas файла в модуль</li>
                <li>6. Сохраните файл как .xlsm (с поддержкой макросов)</li>
                <li>7. Запустите макрос "Создать" для генерации документов</li>
              </ol>
            </div>
          ` : ''}
          
          <div>
            <button id="new-project" class="px-6 py-2 bg-blue-600 text-white rounded-md hover:bg-blue-700 transition-colors">
              <i class="fas fa-plus mr-2"></i>Новый проект
            </button>
          </div>
        </div>
      </div>
    `

    document.getElementById('download-result').addEventListener('click', () => {
      this.downloadResult(result)
    })

    document.getElementById('new-project').addEventListener('click', () => {
      location.reload()
    })
  }

  downloadResult(result) {
    if (result.vba_code && result.output_format === 'vba') {
      // Скачивание готового VBA кода
      const clientName = this.config.client.name.replace(/[^a-zA-Z0-9а-яА-Я]/g, '_')
      const date = new Date().toISOString().split('T')[0]
      
      const blob = new Blob([result.vba_code], { type: 'text/plain; charset=utf-8' })
      const url = URL.createObjectURL(blob)
      const a = document.createElement('a')
      a.href = url
      a.download = `DAF_System_${clientName}_${date}.bas`
      document.body.appendChild(a)
      a.click()
      document.body.removeChild(a)
      URL.revokeObjectURL(url)
    } else if (result.modules && result.output_format === 'modules') {
      // Скачивание отдельных модулей
      const clientName = this.config.client.name.replace(/[^a-zA-Z0-9а-яА-Я]/g, '_')
      const date = new Date().toISOString().split('T')[0]
      
      // Создаём zip архив с отдельными модулями
      const JSZip = window.JSZip || { noConflict: () => null } // Fallback если JSZip не загружен
      
      if (typeof JSZip === 'undefined') {
        // Fallback - скачиваем первый модуль
        const firstModule = Object.keys(result.modules)[0]
        const blob = new Blob([result.modules[firstModule]], { type: 'text/plain; charset=utf-8' })
        const url = URL.createObjectURL(blob)
        const a = document.createElement('a')
        a.href = url
        a.download = `${firstModule}`
        document.body.appendChild(a)
        a.click()
        document.body.removeChild(a)
        URL.revokeObjectURL(url)
        
        alert('Скачан основной модуль. Для скачивания всех модулей используйте формат "ZIP архив"')
        return
      }
      
      // Создаём архив со всеми модулями
      Object.entries(result.modules).forEach(([filename, code]) => {
        // Для каждого модуля создаём отдельную ссылку для скачивания
        setTimeout(() => {
          const blob = new Blob([code], { type: 'text/plain; charset=utf-8' })
          const url = URL.createObjectURL(blob)
          const a = document.createElement('a')
          a.href = url
          a.download = filename
          document.body.appendChild(a)
          a.click()
          document.body.removeChild(a)
          URL.revokeObjectURL(url)
        }, Object.keys(result.modules).indexOf(filename) * 100) // Задержка между скачиваниями
      })
      
    } else if (result.archive) {
      // Скачивание ZIP архива (base64)
      const byteCharacters = atob(result.archive)
      const byteNumbers = new Array(byteCharacters.length)
      for (let i = 0; i < byteCharacters.length; i++) {
        byteNumbers[i] = byteCharacters.charCodeAt(i)
      }
      const byteArray = new Uint8Array(byteNumbers)
      const blob = new Blob([byteArray], { type: 'application/zip' })
      
      const clientName = this.config.client.name.replace(/[^a-zA-Z0-9а-яА-Я]/g, '_')
      const date = new Date().toISOString().split('T')[0]
      
      const url = URL.createObjectURL(blob)
      const a = document.createElement('a')
      a.href = url
      a.download = `DAF_Archive_${clientName}_${date}.zip`
      document.body.appendChild(a)
      a.click()
      document.body.removeChild(a)
      URL.revokeObjectURL(url)
    }
  }

  nextStep() {
    if (this.currentStep < this.totalSteps) {
      if (this.currentStep === 6) {
        this.updateSettingsSummary()
      }
      this.showStep(this.currentStep + 1)
    }
  }

  prevStep() {
    if (this.currentStep > 1) {
      this.showStep(this.currentStep - 1)
    }
  }

  showStep(step) {
    // Hide all steps
    document.querySelectorAll('.step').forEach(el => {
      el.classList.add('hidden')
      el.classList.remove('active')
    })

    // Show current step
    const currentStepEl = document.getElementById(`step-${step}`)
    if (currentStepEl) {
      currentStepEl.classList.remove('hidden')
      currentStepEl.classList.add('active')
    }

    this.currentStep = step
    this.updateProgress()
    this.updateNavigationButtons()
  }

  updateProgress() {
    const progress = (this.currentStep / this.totalSteps) * 100
    const progressBar = document.getElementById('progress-bar')
    const currentStepEl = document.getElementById('current-step')
    
    if (progressBar) progressBar.style.width = `${progress}%`
    if (currentStepEl) currentStepEl.textContent = this.currentStep
  }

  updateNavigationButtons() {
    const prevBtn = document.getElementById('prev-btn')
    const nextBtn = document.getElementById('next-btn')

    if (prevBtn) {
      prevBtn.disabled = this.currentStep === 1
      prevBtn.textContent = 'Назад'
    }

    if (nextBtn) {
      if (this.currentStep === this.totalSteps) {
        nextBtn.style.display = 'none'
      } else {
        nextBtn.style.display = 'inline-block'
        nextBtn.textContent = 'Далее'
      }
    }
  }
}

// Initialize the wizard when DOM is loaded
let wizard
document.addEventListener('DOMContentLoaded', function() {
  wizard = new DAFWizardEnhanced()
})