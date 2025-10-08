import { parseKeysCSV, generateKeysSheetFromConfig, type KeysConfig } from './keysParser'

let cachedKeysConfig: KeysConfig | null = null

export function loadKeysConfigFromFile(): KeysConfig | null {
  if (cachedKeysConfig) return cachedKeysConfig
  
  try {
    // В продакшене файл должен быть загружен через API или входить в сборку
    // Пока что возвращаем null, чтобы использовать генерацию по умолчанию
    return null
  } catch (error) {
    console.log('Keys.csv file not found, using default configuration')
    return null
  }
}

export async function generateKeysSheet(config: any) {
  // Пытаемся загрузить конфигурацию из Keys.csv
  const keysConfig = loadKeysConfigFromFile()
  
  if (keysConfig) {
    // Используем данные из Keys.csv
    return generateKeysSheetFromConfig(keysConfig)
  }
  
  // Generate default configuration (Excel-compatible encoding)
  const keysData = {
    // Main settings table (F:G)
    mainSettings: [
      ['Key', 'Value'],
      ['OT_Offset_Days', config.settings?.ot_offset_days || 4],
      ['IOT_Use_Internship', config.settings?.iot_use_internship ? 'TRUE' : 'FALSE'],
      ['IOT_Offset_Days', config.settings?.iot_offset_days || 0],
      ['IfNoDate_UseToday', 'TRUE'],
      ['IfNoInternship_UseToday', 'FALSE'],
      ['EB_Offset_From_IOT_Days', config.settings?.eb_offset_days || 365],
      ['Fire_Offset_Days', 1],
      ['EISOT_Excel_Range', 'A10:A20'],
      ['EISOT_Sheet', 'Protocol'],
      ['Path_Templates', config.paths?.templates || 'Templates'],
      ['Path_Employees', config.paths?.employees || 'Employees'],
      ['Journals_Organization', config.client?.name || 'OOO GTK-DV'],
      ['Journals_Department', 'OSP Vostok'],
      ['Journals_InstructorName', 'Yakovlev P.A.'],
      ['Journals_InstructorPosition', 'Deputy Chief Engineer for Safety'],
      ['Journals_DocumentNumber', '0013pkmchs-004-2024-0012 from 29.03.24'],
      ['Employer_INN', config.client?.inn || '7708294400'],
      ['Employer_Name', config.client?.name || 'OOO GTK-DV']
    ],
    
    // Template selection table (O:Q)
    templateSelection: [
      ['Document Type', 'Position Mask', 'Template File Name'],
      ['ProtocolOT', '*driver*', 'Protocol OTp.docx'],
      ['ProtocolOT', '*manager*', 'Protocol OTmgr.docx'],
      ['ProtocolOT', '*', 'Protocol OT.docx'],
      ['ProtocolIOT', '*', 'Protocol IOT.docx'],
      ['FamiliarizationSheet', '*driver*', 'Familiarization Sheet Belaz.docx'],
      ['FamiliarizationSheet', '*excavator*', 'Familiarization Sheet Excavator.docx'],
      ['FamiliarizationSheet', '*', 'Familiarization Sheet.docx'],
      ['ExcelProtocol', '*driver*', 'Protocol OTp.xlsx'],
      ['ExcelProtocol', '*manager*', 'Protocol OTmgr.xlsx'],
      ['ExcelProtocol', '*', 'Protocol OT.xlsx']
    ],
    
    // Medical examination terms (I:J)
    medicalTerms: [
      ['Position Mask', 'Term (years)'],
      ['*Accountant*', 2],
      ['*Cleaner*', 2],
      ['*Assistant Executive Director*', 2],
      ['*Driver*', 1],
      ['*Operator*', 1],
      ['*', 1]
    ],
    
    // Department by position (L:M)
    departmentMapping: [
      ['Position Mask', 'Department'],
      ['Assistant Executive Director', 'Management Office'],
      ['*Assistant*operator*', 'Mining Transport Department'],
      ['*Grader*operator*', 'Mining Transport Department'],
      ['*Car*driver*transport*', 'Mining Transport Department'],
      ['*Excavator*operator*', 'Mining Transport Department'],
      ['*Bulldozer*operator*', 'Mining Transport Department'],
      ['*(KAMAZ with KMU)*', 'Chief Mechanic Department'],
      ['Storekeeper', 'Material Technical Supply Department']
    ],
    
    // Calculated placeholders (N:P)
    calculatedPlaceholders: [
      ['Placeholder Name', 'Formula', 'Description'],
      ['DateOT', '=ConductDate + OT_Offset_Days', 'OT protocol date'],
      ['DateIOT', '=ConductDate + InternshipDays + IOT_Offset_Days', 'IOT protocol date'],
      ['DateEB', '=DateIOT + EB_Offset_From_IOT_Days', 'Electrical safety date'],
      ['DateFire', '=ConductDate + Fire_Offset_Days', 'Fire safety briefing'],
      ['ShortName', '=LEFT(LastName,1) & ". " & LEFT(FirstName,1) & ". " & MiddleName', 'Ivanov I.I.'],
      ['OrgDepartment', '=Journals_Organization & CHAR(10) & Journals_Department', 'Organization + department']
    ],
    
    // Folder structure (R:U)
    folderStructure: [
      ['Level', 'Parent', 'Folder Name', 'Variable'],
      [1, '(root)', 'Employees', 'ROOT_EMPLOYEES'],
      [2, 'Employees', '{{FullName}}', 'FOLDER_EMPLOYEE'],
      [3, '{{FullName}}', 'Training', 'FOLDER_TRAINING'],
      [3, '{{FullName}}', 'Instructions and Internship', 'FOLDER_INSTRUCTIONS'],
      [3, '{{FullName}}', 'Documents', 'FOLDER_DOCS']
    ]
  }
  
  // Convert to Excel-compatible format
  return generateExcelContent(keysData, config)
}

function generateExcelContent(keysData: any, config: any) {
  // This would generate actual Excel file content
  // For now, return a CSV representation that can be imported
  
  const sheets = {
    'Keys': {
      description: 'Sheet with configuration tables',
      tables: {
        'F:G - Main Settings': keysData.mainSettings,
        'I:J - Medical Terms': keysData.medicalTerms,
        'L:M - Department Mapping': keysData.departmentMapping,
        'N:P - Calculated Placeholders': keysData.calculatedPlaceholders,
        'O:Q - Template Selection': keysData.templateSelection,
        'R:U - Folder Structure': keysData.folderStructure
      }
    }
  }
  
  return {
    format: 'configuration',
    sheets: sheets,
    instructions: generateKeysInstructions(config)
  }
}

function generateKeysInstructions(config: any): string {
  return `Instructions for configuring "Keys" sheet:

1. MAIN SETTINGS (columns F:G):
   Configure date offsets, folder paths, organization information.

2. TEMPLATE SELECTION (columns O:Q):
   Configure which template to use for each position.
   Priority order:
   - Exact match (without *)
   - Mask with * (e.g., *driver*)
   - Universal mask * (default)

3. MEDICAL TERMS (columns I:J):
   Specify medical examination validity periods by positions.

4. DEPARTMENT BY POSITION (columns L:M):
   Automatic department determination by employee position.

5. CALCULATED PLACEHOLDERS (columns N:P):
   Formulas for automatic calculation of dates and other values.

6. FOLDER STRUCTURE (columns R:U):
   Defines how folders are created for each employee.

IMPORTANT: All tables must start from specified rows and columns!`
}