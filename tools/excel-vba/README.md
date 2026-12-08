# Guarded Excel VBA automation

This folder contains the Excel automation helper used by the inventory tests and updater prototypes. The scripts resolve its location relative to the repository. They require Windows, PowerShell 7, and desktop Excel with the required macro and VBA project permissions. They do not require Codex or change Excel security settings.

## Files

| File | Purpose |
|---|---|
| `ExcelVba.psm1` | Owns Excel sessions, verifies workbook and component identity, invokes macros with result assertions, and closes only owned resources. |
| `WorkbookProtection.ps1` | Loaded by the module. Creates separate working copies, checks physical file identity and fingerprints, and holds a source read lease that denies writes and deletion. |
| `Test-ExcelVba.ps1` | Launch probe and smoke tests, including saved-code and fresh-process verification. |
| `Test-ExcelVbaSafeguards.ps1` | Tests source preservation, alias rejection, guarded edit targets, result assertions, and cleanup. |
| [guarded-workflow.md](guarded-workflow.md) | API examples, required checks, and limitations. |

The four PowerShell files were copied unchanged from the Excel VBA development skill. Keep `ExcelVba.psm1` and `WorkbookProtection.ps1` together. The protection checks are mandatory; a failed check must stop the operation.

## Verify the helper

Run these commands from the repository root. They create disposable fixtures and do not need an inventory workbook:

```powershell
./tools/excel-vba/Test-ExcelVba.ps1 -Mode Probe
./tools/excel-vba/Test-ExcelVba.ps1 -Mode Smoke -Cycles 3
./tools/excel-vba/Test-ExcelVbaSafeguards.ps1
```

The following negative tests must return `Success: false` and exit code 1 because their macros omit or produce an incorrect required result:

```powershell
./tools/excel-vba/Test-ExcelVbaSafeguards.ps1 -Scenario MissingResult
./tools/excel-vba/Test-ExcelVbaSafeguards.ps1 -Scenario IncorrectResult
```

Use `-ReportPath` with a new local path to retain a report. Keep reports under an ignored location such as `tests/.test-runs/`. Review the reported failures, source preservation, and normal process exits; a successful launch alone does not establish successful macro execution or inventory behavior.

Inventory regression commands and workbook requirements are in the [test guide](../../tests/README.md).
