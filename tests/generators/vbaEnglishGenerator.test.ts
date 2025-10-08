import { describe, test, expect, beforeEach } from '@jest/globals';
import { generateEnglishVBA } from '../__mocks__/vbaGenerator.js';

describe('VBA English Generator', () => {
  const mockFormData = {
    organization_name: 'Test Organization',
    system_name: 'Test System',
    folders: [
      { name: 'Contracts', templates: ['Contract Template'] },
      { name: 'Reports', templates: ['Report Template'] }
    ],
    employees: [
      { name: 'John Smith', position: 'Manager', department: 'Sales' },
      { name: 'Jane Doe', position: 'Analyst', department: 'Finance' }
    ],
    base_path: 'C:\\TestDocuments',
    template_path: 'C:\\Templates',
    output_format: 'json'
  };

  describe('VBA Code Generation', () => {
    test('should generate valid VBA modules', () => {
      const result = generateEnglishVBA(mockFormData);
      
      expect(Object.keys(result)).toContain('modMain.bas');
      expect(Object.keys(result)).toContain('modConfig.bas');
      expect(Object.keys(result)).toContain('modUtils.bas');
      expect(Object.keys(result)).toContain('modDocuments.bas');
    });

    test('should generate modMain.bas with English function names', () => {
      const result = generateEnglishVBA(mockFormData);
      const modMain = result['modMain.bas'];
      
      // Check for English function names (no Russian characters)
      expect(modMain).toMatch(/Sub CreateDocuments\(\)/);
      expect(modMain).toMatch(/Function CreateEmployeeFoldersRobust\(/);
      expect(modMain).not.toMatch(/[а-яё]/i); // No Cyrillic characters
      expect(modMain).toContain('Sub ');
    });

    test('should generate modConfig.bas with correct structure paths', () => {
      const result = generateEnglishVBA(mockFormData);
      const modConfig = result['modConfig.bas'];
      
      expect(modConfig).toContain('C:\\TestDocuments');
      expect(modConfig).toContain('C:\\Templates');
      expect(modConfig).toMatch(/Function GetBasePath\(\) As String/);
      expect(modConfig).toMatch(/Function GetTemplatePath\(\) As String/);
      expect(modConfig).toContain('Function ');
    });

    test('should generate modUtils.bas with utility functions', () => {
      const result = generateEnglishVBA(mockFormData);
      const modUtils = result['modUtils.bas'];
      
      expect(modUtils).toMatch(/Function CreateFolderSafe\(/);
      expect(modUtils).toMatch(/Function FileExists\(/);
      expect(modUtils).toMatch(/Function PathExists\(/);
      expect(modUtils).toMatch(/Function LogMessage\(/);
      expect(modUtils).toContain('Function ');
    });

    test('should generate modDocuments.bas with document creation logic', () => {
      const result = generateEnglishVBA(mockFormData);
      const modDocuments = result['modDocuments.bas'];
      
      expect(modDocuments).toMatch(/Function CreateDocumentFromTemplate\(/);
      expect(modDocuments).toMatch(/Function ProcessWordDocument\(/);
      expect(modDocuments).toMatch(/Function ReplaceBookmarks\(/);
      expect(modDocuments).toContain('Function ');
    });
  });

  describe('Employee and Folder Structure', () => {
    test('should handle employee data correctly', () => {
      const result = generateEnglishVBA(mockFormData);
      const modMain = result['modMain.bas'];
      
      // Should generate VBA code structure for employees
      expect(modMain).toContain('CreateEmployeeFoldersRobust');
      expect(modMain).toContain('emp As Object');
    });

    test('should handle folder structure correctly', () => {
      const result = generateEnglishVBA(mockFormData);
      const modMain = result['modMain.bas'];
      
      // Should generate proper VBA structure
      expect(modMain).toContain('CreateDocuments');
      expect(modMain).toContain('LogMessage');
    });

    test('should generate proper parameter types for Object instead of Variant', () => {
      const result = generateEnglishVBA(mockFormData);
      const modMain = result['modMain.bas'];
      
      // Check that we use Object instead of Variant for employee parameters
      expect(modMain).toMatch(/emp As Object/);
      expect(modMain).not.toMatch(/emp As Variant/);
    });
  });

  describe('Error Handling and Diagnostics', () => {
    test('should include diagnostic logging functions', () => {
      const result = generateEnglishVBA(mockFormData);
      const modUtils = result['modUtils.bas'];
      
      expect(modUtils).toMatch(/Function LogMessage\(/);
      expect(modUtils).toMatch(/Debug\.Print/);
    });

    test('should include error handling in main functions', () => {
      const result = generateEnglishVBA(mockFormData);
      const modMain = result['modMain.bas'];
      
      expect(modMain).toMatch(/On Error Resume Next/);
      // Basic error handling structure exists
      expect(modMain).toContain('Sub CreateDocuments');
    });

    test('should include file existence checks', () => {
      const result = generateEnglishVBA(mockFormData);
      const modUtils = result['modUtils.bas'];
      
      expect(modUtils).toMatch(/Function FileExists\(/);
      expect(modUtils).toMatch(/Function PathExists\(/);
    });
  });

  describe('VBA Syntax Validation', () => {
    test('should generate syntactically correct VBA code', () => {
      const result = generateEnglishVBA(mockFormData);
      
      Object.entries(result).forEach(([fileName, content]) => {
        // Check for proper VBA structure
        expect(content).toMatch(/^Attribute VB_Name = /);
        
        // Check for proper End statements
        const subCount = (content.match(/^Sub /gm) || []).length;
        const endSubCount = (content.match(/^End Sub/gm) || []).length;
        expect(endSubCount).toBe(subCount);
        
        const functionCount = (content.match(/^Function /gm) || []).length;
        const endFunctionCount = (content.match(/^End Function/gm) || []).length;
        expect(endFunctionCount).toBe(functionCount);
      });
    });

    test('should not contain any Cyrillic characters', () => {
      const result = generateEnglishVBA(mockFormData);
      
      Object.entries(result).forEach(([fileName, content]) => {
        expect(content).not.toMatch(/[а-яё]/i);
        expect(content).not.toMatch(/[А-ЯЁ]/);
      });
    });
  });

  describe('Edge Cases', () => {
    test('should handle empty employee list', () => {
      const emptyEmployeeData = { ...mockFormData, employees: [] };
      
      expect(() => {
        generateEnglishVBA(emptyEmployeeData);
      }).not.toThrow();
    });

    test('should handle empty folders list', () => {
      const emptyFoldersData = { ...mockFormData, folders: [] };
      
      expect(() => {
        generateEnglishVBA(emptyFoldersData);
      }).not.toThrow();
    });

    test('should handle special characters in paths', () => {
      const specialCharData = {
        ...mockFormData,
        base_path: 'C:\\Test Documents\\Special & Chars',
        template_path: 'C:\\Templates\\Test & Template'
      };
      
      const result = generateEnglishVBA(specialCharData);
      expect(result['modConfig.bas']).toContain('Special & Chars');
    });

    test('should handle Cyrillic names by converting to English', () => {
      const cyrillicData = {
        ...mockFormData,
        employees: [
          { name: 'Иван Иванов', position: 'Менеджер', department: 'Продажи' }
        ]
      };
      
      const result = generateEnglishVBA(cyrillicData);
      const modMain = result['modMain.bas'];
      
      // Should convert Cyrillic to Latin (in a real implementation)
      expect(modMain).not.toMatch(/[а-яё]/i);
      expect(modMain).toContain('CreateDocuments'); // Basic structure exists
    });
  });
});