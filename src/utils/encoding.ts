// Encoding utilities for VBA compatibility
// VBA/Excel requires Windows-1251 encoding for Russian characters

/**
 * Convert UTF-8 string to Windows-1251 compatible format
 * This ensures Russian characters display correctly in Excel VBA
 */
export function convertToVBAEncoding(text: string): string {
  // Map of common UTF-8 Russian characters to Windows-1251 safe representations
  // For VBA compatibility, we'll use transliteration or ASCII equivalents
  const cyrillicMap: Record<string, string> = {
    // Russian uppercase
    'А': 'A', 'Б': 'B', 'В': 'V', 'Г': 'G', 'Д': 'D', 'Е': 'E', 'Ё': 'Yo',
    'Ж': 'Zh', 'З': 'Z', 'И': 'I', 'Й': 'Y', 'К': 'K', 'Л': 'L', 'М': 'M',
    'Н': 'N', 'О': 'O', 'П': 'P', 'Р': 'R', 'С': 'S', 'Т': 'T', 'У': 'U',
    'Ф': 'F', 'Х': 'Kh', 'Ц': 'Ts', 'Ч': 'Ch', 'Ш': 'Sh', 'Щ': 'Sch',
    'Ъ': '', 'Ы': 'Y', 'Ь': '', 'Э': 'E', 'Ю': 'Yu', 'Я': 'Ya',
    
    // Russian lowercase
    'а': 'a', 'б': 'b', 'в': 'v', 'г': 'g', 'д': 'd', 'е': 'e', 'ё': 'yo',
    'ж': 'zh', 'з': 'z', 'и': 'i', 'й': 'y', 'к': 'k', 'л': 'l', 'м': 'm',
    'н': 'n', 'о': 'o', 'п': 'p', 'р': 'r', 'с': 's', 'т': 't', 'у': 'u',
    'ф': 'f', 'х': 'kh', 'ц': 'ts', 'ч': 'ch', 'ш': 'sh', 'щ': 'sch',
    'ъ': '', 'ы': 'y', 'ь': '', 'э': 'e', 'ю': 'yu', 'я': 'ya'
  }

  let result = text
  
  // Replace Cyrillic characters with Latin equivalents
  for (const [cyrillic, latin] of Object.entries(cyrillicMap)) {
    result = result.replace(new RegExp(cyrillic, 'g'), latin)
  }
  
  return result
}

/**
 * Create VBA-safe variable names and identifiers
 */
export function createVBASafeName(name: string): string {
  return convertToVBAEncoding(name)
    .replace(/[^a-zA-Z0-9_]/g, '_')
    .replace(/^(\d)/, '_$1') // VBA identifiers cannot start with digit
    .substring(0, 255) // VBA identifier limit
}

/**
 * Generate VBA comments with mixed encoding support
 * Uses English for code structure, keeps Russian for user-visible strings
 */
export function generateVBAComment(russianText: string, englishFallback: string): string {
  // For comments, we can keep some Russian but provide English alternative
  return `' ${englishFallback} (${convertToVBAEncoding(russianText)})`
}

/**
 * Generate VBA string literals with proper escaping
 */
export function generateVBAString(text: string, keepRussian: boolean = false): string {
  if (keepRussian) {
    // Keep Russian characters for user data (will be converted by Excel)
    return `"${text.replace(/"/g, '""')}"`
  } else {
    // Convert to Latin for VBA code
    return `"${convertToVBAEncoding(text).replace(/"/g, '""')}"`
  }
}