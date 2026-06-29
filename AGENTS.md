# Excel Builder: Git-френдли работа с XLSM/XLSB

Excel-файлы (.xlsm) — бинарники, непригодные для diff и PR.
Решение: хранить в Git **исходники** (VBA, Power Query, метаданные таблиц),
а `.xlsm` собирать как артефакт сборки.

**Принцип**: правим файлы в `src/vba/` и `src/power-query/`,
собираем `.xlsm` скриптом. Всё в Git, всё компарабельно.

## Структура проекта

```
project/
├── myfile.xlsm              # оригинал (1 раз, для первого экспорта)
├── myfile_src/               # исходники (это в Git!)
│   ├── vba/                  # VBA-модули (*.bas, *.cls, *.frm)
│   ├── power-query/          # Power Query формулы (*.pq)
│   └── meta/                 # метаданные (генерятся, в gitignore)
├── excel-builder/            # этот репозиторий как submodule
│   ├── tools/
│   │   ├── export_excel_sources.ps1
│   │   ├── import_excel_sources.ps1
│   │   ├── build.ps1
│   │   └── check_excel_processes.ps1
│   └── AGENTS.md
└── .gitignore
```

## Точные команды

```powershell
# 1. РАЗОБРАТЬ XLSM в исходники (однократно, в начале)
powershell -NoProfile -ExecutionPolicy Bypass -File .\excel-builder\skills\excel-builder\tools\export_excel_sources.ps1 -WorkbookPath .\myfile.xlsm

# 2. СОБРАТЬ XLSM из исходников (после правок)
powershell -NoProfile -ExecutionPolicy Bypass -File .\excel-builder\skills\excel-builder\tools\build.ps1 -SourcePath .\myfile.xlsm

# 3. ИМПОРТ только изменённых VBA-модулей (быстрая итерация)
powershell -NoProfile -ExecutionPolicy Bypass -File .\excel-builder\skills\excel-builder\tools\import_excel_sources.ps1 -WorkbookPath .\myfile.xlsm -VbaFiles .\myfile_src\vba\modModuleName.bas

# 4. ИМПОРТ только изменённых Power Query
powershell -NoProfile -ExecutionPolicy Bypass -File .\excel-builder\skills\excel-builder\tools\import_excel_sources.ps1 -WorkbookPath .\myfile.xlsm -QueryFiles .\myfile_src\power-query\QueryName.pq

# 5. ПРОВЕРКА скрытых процессов Excel
powershell -NoProfile -ExecutionPolicy Bypass -File .\excel-builder\skills\excel-builder\tools\check_excel_processes.ps1
```

## Workflow

1. **Разобрать XLSM**: `export_excel_sources.ps1` — создаёт `myfile_src/` с VBA, PQ, метаданными. Закоммитить `myfile_src/`. `.xlsm` можно удалить (восстановится сборкой).

2. **Внести правки**: редактировать `.bas`/`.cls`/`.frm`/`.pq` в `myfile_src/`. VBA сохраняется в UTF-8 — diff показывает реальные изменения.

3. **Собрать XLSM**: `build.ps1` — копирует исходный `.xlsm` и импортирует все исходники. На выходе — `build_<version>_<timestamp>.xlsm`. Проверить: открыть → сохранить → закрыть.

4. **Быстрая итерация**: импортировать только изменённые модули в dev-копию `.xlsm`:
   ```powershell
   Copy-Item .\myfile.xlsm .\myfile_dev.xlsm
   # правим vba/modFoo.bas
   ..\excel-builder\skills\excel-builder\tools\import_excel_sources.ps1 -WorkbookPath .\myfile_dev.xlsm -VbaFiles .\myfile_src\vba\modFoo.bas
   # открыть myfile_dev.xlsm, проверить, закрыть
   # закоммитить modFoo.bas
   ```

5. **Финальная сборка**: когда всё готово — `build.ps1` с версией:
   ```powershell
   .\excel-builder\skills\excel-builder\tools\build.ps1 -SourcePath .\myfile.xlsm -Version "2.0.0"
   ```

## Когда использовать

- **Excel-генераторы**: XLSM с VBA-макросами, которые что-то генерируют (акты, отчёты, документы)
- **Excel-дашборды**: XLSX/XLSM с Power Query и сводными таблицами
- **Excel-парсеры/конвертеры**: макросы для обработки данных
- **Шаблоны Excel**: если шаблоны содержат макросы или сложную логику

Не подходит для: простых таблиц с данными (лучше CSV/XLSX без макросов) или бинарных XLS.

## Установка в существующий проект

```powershell
# как submodule (рекомендуется)
cd my-project
git submodule add https://github.com/your/excel-builder.git

# или просто скопировать папку tools/ в проект
```

## Правила безопасности Excel COM

- Всегда закрывать `Workbook` и приложение в `finally`
- Не использовать `ActiveWorkbook` — только `ThisWorkbook` в коде макросов
- Не использовать `ActiveSheet`/`Selection` — обращаться к листам явно
- `ScreenUpdating`, `EnableEvents`, `Calculation`, `DisplayAlerts` менять только с восстановлением при ошибке
- Не запускать бизнес-логику внутри `Workbook_BeforeSave`
- После COM-операций вызвать `check_excel_processes.ps1` — скрытые `EXCEL.EXE` не должны оставаться
