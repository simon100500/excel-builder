---
name: excel-builder
description: Export, edit, import, and build Git-friendly Excel macro workbook sources. Use when working with Excel .xlsm/.xlsb projects that store VBA modules, Power Query formulas, and workbook metadata as text files for diff, review, rebuilds, or fast module import.
---

# Excel Builder

Use this skill to keep Excel macro workbooks Git-friendly: export workbook code to text sources, edit `vba/*.bas`, `vba/*.cls`, `vba/*.frm`, and `power-query/*.pq`, then import or build a new `.xlsm` artifact.

## Command

Run the bundled dispatcher from this skill directory:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\excel-builder.ps1 <command> [options]
```

Commands:

```powershell
# Export one workbook into <name>_src/
.\scripts\excel-builder.ps1 export -WorkbookPath .\myfile.xlsm

# Build a versioned artifact from workbook plus source files
.\scripts\excel-builder.ps1 build -SourcePath .\myfile.xlsm -Version "2.0.0"

# Import only changed VBA and/or Power Query files into a dev workbook
.\scripts\excel-builder.ps1 import `
  -WorkbookPath .\myfile_dev.xlsm `
  -VbaFiles .\myfile_src\vba\modFoo.bas `
  -QueryFiles .\myfile_src\power-query\QueryName.pq

# Check for lingering hidden Excel COM processes
.\scripts\excel-builder.ps1 check
```

If running from a different working directory, call the script by its absolute path from the installed skill folder.

## Workflow

1. Export sources once with `export`.
2. Commit the generated source folder, usually `<workbook>_src/`, excluding `<workbook>_src/meta/` if it is only local metadata.
3. Edit only text sources under `vba/` and `power-query/`.
4. For fast iteration, copy the workbook to a dev file and use `import` with only changed source files.
5. For release, use `build` to create `build_<version>_<timestamp>.xlsm`.
6. After COM operations, run `check` and verify no unexpected hidden `EXCEL.EXE` processes remain.

## Excel COM Safety

- Always close the workbook before running export, import, or build.
- Require Windows, installed Excel, PowerShell, and enabled "Trust access to the VBA project object model".
- Do not use `ActiveWorkbook`, `ActiveSheet`, `Selection`, or save-event business logic when editing workbook VBA.
- When editing macros that change `ScreenUpdating`, `EnableEvents`, `Calculation`, or `DisplayAlerts`, restore prior values on errors.
- Treat generated `.xlsm` files as artifacts; review and commit text sources instead.
