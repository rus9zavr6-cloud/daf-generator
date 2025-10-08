import { describe, test, expect } from '@jest/globals';

// Mock transliteration function from VBA generator
function transliterateToEnglish(text: string): string {
  const mapping: Record<string, string> = {
    'а': 'a', 'б': 'b', 'в': 'v', 'г': 'g', 'д': 'd', 'е': 'e', 'ё': 'yo',
    'ж': 'zh', 'з': 'z', 'и': 'i', 'й': 'y', 'к': 'k', 'л': 'l', 'м': 'm',
    'н': 'n', 'о': 'o', 'п': 'p', 'р': 'r', 'с': 's', 'т': 't', 'у': 'u',
    'ф': 'f', 'х': 'h', 'ц': 'ts', 'ч': 'ch', 'ш': 'sh', 'щ': 'shch',
    'ъ': '', 'ы': 'y', 'ь': '', 'э': 'e', 'ю': 'yu', 'я': 'ya'
  };

  return text.toLowerCase().split('').map(char => {
    const mapped = mapping[char];
    return mapped !== undefined ? mapped : char;
  }).join('').replace(/\s+/g, ' ').trim();
}

describe('Transliteration Utils', () => {
  describe('Russian to English transliteration', () => {
    test('should transliterate basic Russian words', () => {
      expect(transliterateToEnglish('привет')).toBe('privet');
      expect(transliterateToEnglish('документ')).toBe('dokument');
      expect(transliterateToEnglish('система')).toBe('sistema');
    });

    test('should handle Russian names', () => {
      expect(transliterateToEnglish('Иван')).toBe('ivan');
      expect(transliterateToEnglish('Петров')).toBe('petrov');
      expect(transliterateToEnglish('Анна')).toBe('anna');
    });

    test('should handle special characters and spaces', () => {
      expect(transliterateToEnglish('Иван Петров')).toBe('ivan petrov');
      expect(transliterateToEnglish('Тест-документ')).toBe('test-dokument');
    });

    test('should preserve English characters', () => {
      expect(transliterateToEnglish('Test')).toBe('test');
      expect(transliterateToEnglish('Admin123')).toBe('admin123');
    });

    test('should handle mixed Russian-English text', () => {
      expect(transliterateToEnglish('Test документ')).toBe('test dokument');
      expect(transliterateToEnglish('Админ Admin')).toBe('admin admin');
    });

    test('should handle empty strings and edge cases', () => {
      expect(transliterateToEnglish('')).toBe('');
      expect(transliterateToEnglish(' ')).toBe('');
      expect(transliterateToEnglish('123')).toBe('123');
    });

    test('should handle special Russian letters', () => {
      expect(transliterateToEnglish('ё')).toBe('yo');
      expect(transliterateToEnglish('щ')).toBe('shch');
      expect(transliterateToEnglish('ъ')).toBe('');
      expect(transliterateToEnglish('ь')).toBe('');
    });
  });

  describe('Function name generation', () => {
    function generateFunctionName(russianName: string): string {
      // Simulate the function name generation logic
      const transliterated = transliterateToEnglish(russianName);
      return transliterated
        .split(' ')
        .map(word => word.charAt(0).toUpperCase() + word.slice(1))
        .join('');
    }

    test('should generate valid VBA function names from Russian', () => {
      expect(generateFunctionName('создать документ')).toBe('SozdatDokument');
      expect(generateFunctionName('загрузить данные')).toBe('ZagruzitDannye');
      expect(generateFunctionName('обработать файл')).toBe('ObrabotatFayl');
    });

    test('should handle single words', () => {
      expect(generateFunctionName('создать')).toBe('Sozdat');
      expect(generateFunctionName('сохранить')).toBe('Sohranit');
    });

    test('should handle already English names', () => {
      expect(generateFunctionName('create document')).toBe('CreateDocument');
      expect(generateFunctionName('process file')).toBe('ProcessFile');
    });
  });
});