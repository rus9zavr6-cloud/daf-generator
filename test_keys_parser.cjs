const fs = require('fs');

// Простая реализация парсера для тестирования
function parseKeysCSV(csvContent) {
  const lines = csvContent.split('\n').map(line => line.trim());
  
  const result = {
    mainSettings: {},
    medicalTerms: [],
    departmentsByRole: [],
    calculatedPlaceholders: [],
    templateSelection: [],
    folderStructure: []
  };
  
  let currentSection = '';
  let skipNext = false;
  
  for (const line of lines) {
    if (!line || line.startsWith('#')) {
      if (line.includes('F:G - Основные настройки')) {
        currentSection = 'mainSettings';
        skipNext = true;
      } else if (line.includes('I:J - Сроки медосмотра')) {
        currentSection = 'medicalTerms';
        skipNext = true;
      } else if (line.includes('L:M - Отделы по должности')) {
        currentSection = 'departmentsByRole';
        skipNext = true;
      } else if (line.includes('N:P - Вычисляемые плейсхолдеры')) {
        currentSection = 'calculatedPlaceholders';
        skipNext = true;
      } else if (line.includes('O:Q - Выбор шаблонов')) {
        currentSection = 'templateSelection';
        skipNext = true;
      } else if (line.includes('R:U - Структура папок')) {
        currentSection = 'folderStructure';
        skipNext = true;
      }
      continue;
    }
    
    if (skipNext) {
      skipNext = false;
      continue;
    }
    
    const values = parseCSVLine(line);
    if (values.length < 2) continue;
    
    switch (currentSection) {
      case 'mainSettings':
        result.mainSettings[values[0]] = values[1];
        break;
        
      case 'medicalTerms':
        if (values[0] !== 'Маска должности') {
          result.medicalTerms.push({
            mask: values[0],
            years: parseInt(values[1]) || 1
          });
        }
        break;
        
      case 'departmentsByRole':
        if (values[0] !== 'Маска должности') {
          result.departmentsByRole.push({
            mask: values[0],
            department: values[1]
          });
        }
        break;
        
      case 'calculatedPlaceholders':
        if (values[0] !== 'Имя плейсхолдера' && values.length >= 3) {
          result.calculatedPlaceholders.push({
            name: values[0],
            formula: values[1],
            description: values[2] || ''
          });
        }
        break;
        
      case 'templateSelection':
        if (values[0] !== 'Тип документа' && values.length >= 3) {
          result.templateSelection.push({
            docType: values[0],
            mask: values[1],
            template: values[2]
          });
        }
        break;
        
      case 'folderStructure':
        if (values[0] !== 'Уровень' && values.length >= 4) {
          result.folderStructure.push({
            level: parseInt(values[0]) || 1,
            parent: values[1],
            name: values[2],
            variable: values[3]
          });
        }
        break;
    }
  }
  
  return result;
}

function parseCSVLine(line) {
  const result = [];
  let current = '';
  let inQuotes = false;
  let i = 0;
  
  while (i < line.length) {
    const char = line[i];
    
    if (char === '"') {
      if (inQuotes && line[i + 1] === '"') {
        current += '"';
        i += 2;
      } else {
        inQuotes = !inQuotes;
        i++;
      }
    } else if (char === ',' && !inQuotes) {
      result.push(current);
      current = '';
      i++;
    } else {
      current += char;
      i++;
    }
  }
  
  result.push(current);
  return result;
}

// Тестирование
const csvContent = fs.readFileSync('keys_config.csv', 'utf8');
const parsed = parseKeysCSV(csvContent);

console.log('📊 Результаты парсинга Keys.csv:');
console.log(`✅ Основные настройки: ${Object.keys(parsed.mainSettings).length} параметров`);
console.log(`✅ Сроки медосмотра: ${parsed.medicalTerms.length} записей`);
console.log(`✅ Отделы по должностям: ${parsed.departmentsByRole.length} записей`);
console.log(`✅ Вычисляемые плейсхолдеры: ${parsed.calculatedPlaceholders.length} формул`);
console.log(`✅ Выбор шаблонов: ${parsed.templateSelection.length} правил`);
console.log(`✅ Структура папок: ${parsed.folderStructure.length} уровней`);

console.log('\n🔧 Примеры данных:');
console.log('Основные настройки:', Object.keys(parsed.mainSettings).slice(0, 5));
console.log('Медосмотр:', parsed.medicalTerms.slice(0, 3));
console.log('Шаблоны:', parsed.templateSelection.slice(0, 3));