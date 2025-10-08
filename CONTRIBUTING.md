# 🤝 Contributing to DAF Generator

Спасибо за интерес к улучшению Document Automation Framework Generator!

## 🚀 Быстрый старт для контрибьюторов

### 1️⃣ Настройка локальной среды
```bash
# Clone репозитория
git clone https://github.com/YOUR_USERNAME/daf-generator.git
cd daf-generator

# Установка зависимостей
npm install

# Запуск в режиме разработки
npm run dev

# Сборка проекта
npm run build
```

### 2️⃣ Структура проекта
- `src/generators/vbaEnglishGenerator.ts` - **Основной генератор VBA кода**
- `public/static/app-enhanced.js` - **Frontend приложение**
- `src/index.tsx` - **Backend API (Hono)**
- `docs/` - **Документация и руководства**

## 🐛 Сообщения об ошибках

### Перед созданием Issue:
1. **Проверьте существующие Issues** - возможно проблема уже известна
2. **Запустите диагностический макрос** - используйте `DIAGNOSTIC_VBA_CODE.bas`
3. **Соберите информацию**:
   - Версия Excel
   - Структура данных
   - Текст ошибки
   - Шаги воспроизведения

### Шаблон Issue для VBA ошибок:
```markdown
## 🐛 Описание ошибки
[Подробное описание проблемы]

## 🔄 Шаги воспроизведения
1. Открыть Excel файл с данными
2. Импортировать VBA модули  
3. Запустить макрос CreateDocuments
4. [Описание ошибки]

## 💻 Окружение
- Excel версия: [например, Excel 2019]
- OS: [например, Windows 10]
- VBA код версии: [например, v2.9]

## 📊 Диагностические данные
[Результат DiagnosticCreateDocuments макроса]

## 📋 Ожидаемое поведение
[Что должно было произойти]

## 📋 Фактическое поведение  
[Что произошло на самом деле]
```

## 🔧 Разработка новых функций

### Приоритетные области:
1. **VBA генерация** - улучшение логики создания кода
2. **Диагностика** - расширение возможностей отладки
3. **UI/UX** - улучшение интерфейса
4. **Документация** - дополнение руководств

### Процесс разработки:
1. **Создайте Issue** с описанием функции
2. **Fork репозитория**
3. **Создайте feature branch**: `git checkout -b feature/new-feature`
4. **Разработайте и протестируйте**
5. **Добавьте тесты** если применимо
6. **Обновите документацию**
7. **Создайте Pull Request**

## 🧪 Тестирование

### Запуск тестов:
```bash
# Валидация VBA функций
python3 vba_functions_validator.py

# Тест генерации документов
python3 document_functions_tester.py

# Быстрый тест функциональности
python3 quick_function_test.py
```

### Создание новых тестов:
- Для VBA генерации: добавьте в `*_tester.py` файлы
- Для UI: создайте тесты в `tests/` директории
- Для API: добавьте в integration тесты

## 📝 Стиль кода

### TypeScript (Backend):
```typescript
// Используйте строгую типизацию
function generateVBACode(config: ConfigType): Record<string, string> {
  // Предпочитайте явные типы
  const result: Record<string, string> = {}
  return result
}

// Комментарии на английском
// VBA code generation with error handling
```

### JavaScript (Frontend):
```javascript
// Используйте современный JS
const handleSubmit = async (data) => {
  try {
    const response = await fetch('/api/generate', {
      method: 'POST',
      body: JSON.stringify(data)
    })
    return await response.json()
  } catch (error) {
    console.error('Generation failed:', error)
  }
}
```

### VBA (Генерируемый код):
```vba
' Все функции и переменные на английском
' Комментарии на английском
Public Function LoadEmployeesRobust(ws As Worksheet) As Collection
    ' Comprehensive error handling
    On Error Resume Next
    ' Implementation...
End Function
```

## 📋 Commit Guidelines

### Формат коммитов:
```
🎯 <type>: <description>

<optional body>

<optional footer>
```

### Типы коммитов:
- `🎯 feat:` - новая функция
- `🐛 fix:` - исправление ошибки  
- `📚 docs:` - обновление документации
- `🎨 style:` - изменения стиля (форматирование, etc)
- `🔧 refactor:` - рефакторинг кода
- `🧪 test:` - добавление тестов
- `🚀 perf:` - улучшение производительности

### Примеры:
```
🎯 feat: add diagnostic VBA macro generation

Added DiagnosticCreateDocuments macro that provides
step-by-step logging for troubleshooting VBA execution issues.

🐛 fix: resolve ByRef argument type mismatch in VBA

Changed Dim emp As Variant to Dim emp As Object to fix
parameter type compatibility between function calls.
```

## 🔍 Code Review Process

### Что мы проверяем:
1. **Функциональность** - код работает как ожидается
2. **VBA совместимость** - генерируемый код работает в Excel
3. **Обработка ошибок** - правильная обработка edge cases
4. **Документация** - код документирован
5. **Тесты** - добавлены соответствующие тесты

### Checklist для Pull Request:
- [ ] Код протестирован локально
- [ ] VBA код протестирован в Excel
- [ ] Добавлена/обновлена документация
- [ ] Тесты проходят
- [ ] Commit сообщения следуют guidelines
- [ ] PR описание заполнено

## 🆘 Получение помощи

### Где задать вопросы:
1. **GitHub Issues** - для багов и feature requests
2. **GitHub Discussions** - для вопросов разработки
3. **Documentation** - проверьте существующую документацию

### Полезные ресурсы:
- [Hono Documentation](https://hono.dev)
- [Excel VBA Reference](https://docs.microsoft.com/en-us/office/vba/excel)
- [Cloudflare Pages Docs](https://developers.cloudflare.com/pages)

## 🙏 Признательность

Все контрибьюторы будут добавлены в README.md и получат соответствующие credits за свой вклад в проект.

**Спасибо за помощь в улучшении DAF Generator! 🚀**