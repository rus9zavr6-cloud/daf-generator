# Document Automation Framework Generator

## Project Overview
- **Name**: DAF Generator (Document Automation Framework Generator)
- **Goal**: Генератор систем автоматизации документооборота для создания функциональных VBA модулей Excel
- **Features**: 7-шаговый мастер, генерация VBA модулей, создание Excel листов конфигурации, архивирование результатов

## URLs
- **Production**: https://3000-ijo7em7v3vls5adm9cvyc-6532622b.e2b.dev
- **Local Dev**: http://localhost:3000
- **API Endpoint**: `/api/generate`

## Data Architecture
- **Data Models**: Конфигурация клиента, настройки путей, включенные функции, структура Excel листов
- **Storage Services**: Локальная генерация VBA модулей, архивирование в ZIP формат
- **Data Flow**: 
  1. Пользователь заполняет 7-шаговый мастер
  2. Frontend отправляет конфигурацию в API
  3. Backend генерирует VBA модули на основе шаблонов
  4. Создается Excel лист "Keys" с настройками
  5. Все файлы упаковываются в ZIP архив
  6. Пользователь скачивает готовый архив с VBA модулями

## Generated VBA Modules
**Core Modules (всегда генерируются):**
- `modMain.bas` - Основной оркестратор системы
- `modConfig.bas` - Управление конфигурацией
- `modWordManager.bas` - Работа с документами Word
- `modUtils.bas` - Вспомогательные функции

**Optional Modules (по выбору пользователя):**
- `modRegistry.bas` - Реестр документов (если включен registry)
- `modTraining.bas` - Лист обучения (если включен training_sheet)
- `modMedical.bas` - Медосмотр (если включен medical_sheet)
- `modJournals.bas` - Журналы инструктажей (если включен journals)
- `modEISOT.bas` - Экспорт в EISOT XML (если включен eisot_xml)
- `modFormulas.bas` - Вычисляемые плейсхолдеры (если включен calculated_placeholders)

## User Guide
1. **Откройте приложение** по ссылке выше
2. **Заполните 7 шагов мастера:**
   - Шаг 1: Информация о клиенте (название, отрасль, ИНН)
   - Шаг 2: Настройка путей к файлам и папкам
   - Шаг 3: Выбор дополнительных функций
   - Шаг 4: Параметры генерации документов
   - Шаг 5: Настройка Excel листов
   - Шаг 6: Структура входных данных
   - Шаг 7: Проверка и генерация
3. **Нажмите "Генерировать"** для создания VBA модулей
4. **Скачайте ZIP архив** с готовыми модулями
5. **Импортируйте модули** в ваш Excel файл через VBA редактор

## Deployment
- **Platform**: Hono + Cloudflare Pages (готов к деплою)
- **Status**: ✅ Active - полностью функциональное приложение
- **Tech Stack**: 
  - Backend: Hono + TypeScript
  - Frontend: Vanilla JavaScript + TailwindCSS
  - VBA Generation: Template-based code generation
  - Archive Creation: ZIP packaging с base64 кодированием
- **Last Updated**: 2025-10-05

## Development Commands
```bash
# Установка зависимостей
npm install

# Локальная разработка (sandbox)
npm run build
pm2 start ecosystem.config.cjs

# Локальная разработка (машина)
npm run dev

# Тестирование API
curl -X POST http://localhost:3000/api/generate -H "Content-Type: application/json" -d '{"client":"ООО \"ГТК-ДВ\"","industry":"mining"}'

# Деплой на Cloudflare Pages
npm run deploy
```

## Features Status
- ✅ **7-шаговый мастер** - полностью реализован
- ✅ **VBA генерация** - все основные и дополнительные модули
- ✅ **Excel Keys лист** - генерация конфигурационных таблиц  
- ✅ **ZIP архивирование** - упаковка всех файлов
- ✅ **Download функциональность** - скачивание готового архива
- ✅ **API endpoints** - полностью рабочие REST API
- ✅ **Responsive UI** - адаптивный интерфейс с TailwindCSS
- ✅ **Error handling** - обработка ошибок генерации

## Implementation Notes
- **Template-based generation**: Используются строковые шаблоны с заменой плейсхолдеров
- **Configuration validation**: Все поля конфигурации имеют значения по умолчанию
- **Cross-platform paths**: Поддержка Windows путей для VBA
- **Excel compatibility**: Совместимость с Excel VBA Runtime
- **Archive security**: Base64 кодирование для безопасной передачи файлов

Проект полностью завершен и готов к использованию. Все заявленные функции реализованы и протестированы.