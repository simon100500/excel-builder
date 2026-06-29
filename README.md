# Excel Builder

**Храни Excel-макросы в Git. Собирай `.xlsm` скриптом.**

Excel-файлы (`.xlsm`, `.xlsb`) — бинарники, их нельзя diff-ить, нельзя делать
code review, нельзя merge. Решение: хранить в Git **только исходники**
(VBA-модули, Power Query формулы, метаданные таблиц), а `.xlsm` собирать
как артефакт сборки.

---

## Установка

В корне своего проекта:

```powershell
# как submodule
cd my-project
git submodule add https://github.com/your/excel-builder.git

# или просто скопировать папку tools/
cp -r excel-builder/skills/excel-builder/tools ./
```

### Как Codex skill

Репозиторий можно установить целиком как skill через `skills` CLI:

```bash
npx skills add https://github.com/simon100500/excel-builder --skill excel-builder -a -g
```

После этого вызывайте в Codex: `Use $excel-builder to export, import, or build Excel sources.`

Внутри skill есть единая команда:

```powershell
.\scripts\excel-builder.ps1 export -WorkbookPath .\myfile.xlsm
.\scripts\excel-builder.ps1 build -SourcePath .\myfile.xlsm -Version "2.0.0"
.\scripts\excel-builder.ps1 import -WorkbookPath .\myfile_dev.xlsm -VbaFiles .\myfile_src\vba\modFoo.bas
.\scripts\excel-builder.ps1 check
```

---

## Быстрый старт

У вас есть файл `myfile.xlsm`. Хотите править код в Git.

### 1. Разобрать XLSM на исходники

```powershell
.\excel-builder\skills\excel-builder\tools\export_excel_sources.ps1 -WorkbookPath .\myfile.xlsm
```

Создастся папка `myfile_src/`:
```
myfile_src/
├── vba/                  # *.bas, *.cls, *.frm в UTF-8
├── power-query/          # *.pq формулы
└── meta/                 # метаданные таблиц (в gitignore)
```

### 2. Закоммитить исходники

```powershell
git add myfile_src/
git commit -m "initial export myfile.xlsm"
```

`.xlsm` можно удалить — восстановится из исходников.

### 3. Править код

Редактируете файлы в `myfile_src/vba/` и `myfile_src/power-query/`.
VBA теперь в UTF-8 — diff показывает реальные изменения.

### 4. Собрать XLSM

```powershell
.\excel-builder\skills\excel-builder\tools\build.ps1 -SourcePath .\myfile.xlsm
```

Создаст `build_<version>_<timestamp>.xlsm` — готовый файл с обновлёнными
макросами. Открыть, проверить, сохранить.

---

## Быстрая итерация (dev-цикл)

Когда часто меняете один модуль:

```powershell
# 1. копия для тестов
Copy-Item .\myfile.xlsm .\myfile_dev.xlsm

# 2. правите vba/modFoo.bas

# 3. импорт только одного модуля (секунды)
.\excel-builder\skills\excel-builder\tools\import_excel_sources.ps1 `
    -WorkbookPath .\myfile_dev.xlsm `
    -VbaFiles .\myfile_src\vba\modFoo.bas

# 4. открыть myfile_dev.xlsm, протестировать
# 5. закоммитить myfile_src/vba/modFoo.bas
```

---

## Команды

| Команда | Что делает |
|---|---|
| `skills/excel-builder/tools/export_excel_sources.ps1 -WorkbookPath .\file.xlsm` | Разобрать XLSM в `file_src/` |
| `skills/excel-builder/tools/build.ps1 -SourcePath .\file.xlsm` | Собрать XLSM из исходников |
| `skills/excel-builder/tools/import_excel_sources.ps1 -WorkbookPath .\file.xlsm -VbaFiles ...` | Импорт VBA-модулей |
| `skills/excel-builder/tools/import_excel_sources.ps1 -WorkbookPath .\file.xlsm -QueryFiles ...` | Импорт Power Query |
| `skills/excel-builder/tools/check_excel_processes.ps1` | Проверить скрытые процессы Excel |

---

## Требования

- Windows
- PowerShell 5.1+
- Excel (установленный, с поддержкой VBA)
- ВExcel → Файл → Параметры → Настройка ленты → **Разработчик** (галочка)
- VBA: **Доверие к объектной модели проектов VBA** включено

Проверить VBA-доверие:
`Excel → Параметры → Центр управления безопасностью →
Параметры центра управления безопасностью →
Параметры макросов → Доверять доступ к объектной модели проектов VBA`

---

## Структура

```
excel-builder/
├── AGENTS.md          # инструкция для opencode / Cursor / Copilot
├── README.md          # этот файл
├── skills/
│   └── excel-builder/
│       ├── SKILL.md
│       ├── agents/
│       │   └── openai.yaml
│       ├── scripts/
│       │   └── excel-builder.ps1
│       └── tools/
│           ├── export_excel_sources.ps1   # XLSM → исходники
│           ├── import_excel_sources.ps1   # исходники → XLSM
│           ├── build.ps1                  # полный цикл сборки
│           └── check_excel_processes.ps1  # уборка после COM
└── src/               # для разработки самого excel-builder
```

---

## Зачем

1. **Diff и Code Review** — видно, что изменилось в VBA/PQ
2. **Git-история** — можно откатить изменения макроса
3. **CI/CD** — можно собирать XLSM в пайплайне
4. **ИИ-агенты** — opencode/Cursor/Copilot правит `.bas` и `.pq`,
   а не бинарный Excel
5. **Команда** — несколько человек одновременно правят разные модули
