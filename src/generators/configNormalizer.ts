// Configuration normalizer - shared between VBA generators

export function normalizeEnhancedConfig(config: any) {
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
  if (!config.input_structure.columns || !config.input_structure.columns.flag || typeof config.input_structure.columns.flag === 'string') {
    // Old format - convert to new format
    const oldColumns = config.input_structure.columns || {}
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

export function getColumnPos(config: any, columnKey: string, defaultPos: string = 'A'): string {
  const column = config.input_structure?.columns?.[columnKey]
  return column?.pos || defaultPos
}

export function getColumnName(config: any, columnKey: string, defaultName: string = 'Колонка'): string {
  const column = config.input_structure?.columns?.[columnKey]  
  return column?.name || defaultName
}

export function hasColumn(config: any, columnKey: string): boolean {
  const column = config.input_structure?.columns?.[columnKey]
  return column && column.pos && column.name
}

export function generateVBAColumnAssignments(config: any): string {
  const assignments: string[] = []
  
  Object.entries(config.input_structure?.columns || {}).forEach(([key, column]: [string, any]) => {
    if (column.pos && column.name) {
      const russianKey = getVBAColumnKey(key)
      assignments.push(`        emp("${russianKey}") = Trim(CStr(ws.Range("${column.pos}" & i).Value))`)
    }
  })
  
  return assignments.join('\n')
}

export function getVBAColumnKey(columnKey: string): string {
  const keyMapping: Record<string, string> = {
    flag: 'Флаг',
    conduct_date: 'ДатаПроведения', 
    shift: 'Вахта',
    internship_days: 'ДнейСтажировки',
    fio: 'ФИО',
    position: 'Должность',
    department: 'Отдел',
    birth_date: 'ДатаРождения',
    snils: 'СНИЛС',
    medical_exam: 'Медосмотр',
    psych_exam: 'ПсихОсв'
  }
  
  return keyMapping[columnKey] || columnKey
}