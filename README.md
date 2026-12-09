# ASAP Inventory — v2.0.0

Excel VBA inventory automation for ASAP units. This project contains application source, requirements, developer tools, and regression tests.

## Features

- Find units by serial number.
- Add units with an asset type and inventory location.
- Check units in and out.
- Assign storage bins using capacities defined by asset type and location.
- Process scans with Enter or an OK button.
- Record direct cell and formula edits in a change log.
- Display scan results and running counts in the inventory scanner.
- Identify temporary PivotTable detail sheets and remove them when the user leaves them.

## Requirements

Microsoft Excel for Windows with VBA enabled and the ASAP Inventory workbook.

## Folder structure

```text
ASAP-Inventory/
├── README.md                  Project overview and folder guide
├── AGENTS.md                  Instructions for development agents
├── RELEASES.md                Release history
├── docs/
│   └── requirements/          Workbook and update-mechanism requirements
├── src/
│   └── vba/                   Exported application code and native form resources
├── tests/                     Shared test runner, fixtures, and capability suites
├── tools/
│   └── excel-vba/             Guarded Excel helper and its verification scripts
├── experiments/
│   └── updater/               Source-only update feasibility prototype
├── assets/
│   ├── workbooks/             Local development and operational workbooks [ignored]
│   ├── releases/              Local workbook ZIPs and original release records [ignored]
│   └── reports/               Local release-validation reports [ignored]
├── backups/                   Local backups [ignored]
└── .inventory-dev-work/       Local development history and evidence [ignored]
```

`tests/.test-runs/` holds disposable local workbook copies and test reports. It is ignored by Git.

## Start here

- [Workbook requirements](docs/requirements/ASAP_Inventory_Workbook-Functional_Requirements.md)
- [Update-mechanism requirements](docs/requirements/ASAP_Inventory-Auto_Update-Requirements.md)
- [Application source](src/vba/README.md)
- [Test commands and coverage](tests/README.md)
- [Updater prototype](experiments/updater/README.md)
- [Release history](RELEASES.md)
- [Local workbook files](#working-with-excel)
- [Development instructions](AGENTS.md)

## Baseline

The original v1.0.0 release is preserved inside `assets/releases/Inventory-v1.0.0.zip`. Its workbook SHA-256 fingerprint is:

```text
F2C795EB50113E9428F496AEDF870B245D3908897CD2C85FA318DCD25BF24388
```

## Working with Excel

The accepted local application workbook is `assets/workbooks/Inventory-v2.0.0.xlsm`. Create a separate `Inventory-dev.xlsm` for further development. Develop and test on protected separate copies, following [AGENTS.md](AGENTS.md) and the [guarded workflow](tools/excel-vba/guarded-workflow.md).

Version 2.0.0 uses a compact fixed-size scanner, gives the serial input keyboard focus on opening, re-protects Assets, Reports, and Change Log on save, and removes the Barcodes column. Its Assets table has five columns. The accepted 1.0.0 workbooks remain unchanged and retain the original six-column layout.

The native exports in `src/vba/` make code and form changes visible in Git. They do not provide a complete workbook build: sheet contents, table definitions, styles, and PivotTable definitions are not reconstructed by an automated build process.

A matching workbook is required locally to run the application.

The guarded Excel automation helper is included under [tools/excel-vba/](tools/excel-vba/README.md). Scripts load it relative to the repository; no Codex installation or user-specific path configuration is required. See [test prerequisites](tests/README.md#prerequisites) before running tests in Excel. Test discovery with `-List` does not require Excel.

List available tests without opening Excel:

```powershell
./tests/Invoke-InventoryTests.ps1 -List
```

Run a selected case against a guarded disposable copy of the local release:

```powershell
./tests/Invoke-InventoryTests.ps1 -SourcePath assets/workbooks/Inventory-v2.0.0.xlsm -Case HeaderOnly
```

## Source files

`src/vba/` contains native Excel exports: standard modules (`.bas`), workbook and worksheet modules (`.cls`), and the scanner form (`.frm` plus `.frx`).


## What the JSON files do

| File or location | Purpose | GitHub treatment |
|---|---|---|
| `tests/cases.json` | Lists test names, suites, and entry points. It contains no inventory records. | Keep in Git. |
| `assets/workbooks/*.excel-vba.json` | Safety record tying a development workbook to its source path and fingerprint. Keep it beside its workbook. | Local only. Do not delete or edit casually. |
| `assets/releases/*.release.json` | Original release record: approved version, original file fingerprint, and validation information. | Local only. |
| `assets/reports/v1.0.0/*.json` | Original release validation results and development provenance. | Local only. |
| `.inventory-dev-work/*.json` | Historical test results and development evidence. | Local only. |
| `tests/.test-runs/*/report.json` | Results and timings for a particular local test run. | Local only. |

Historical release reports retain the paths recorded when they were generated.

## Release information

`RELEASES.md` stays at the root so the release history is easy to find. Local workbook ZIPs and `.release.json` records under `assets/releases/` identify each accepted version, workbook fingerprint, and validation results. Local validation reports are under `assets/reports/`.

GitHub releases contain source and documentation only. Excel workbooks and operational inventory data remain local. Version 2.0.0 passed 22 regression cases and 349 checks, plus native Save checks. The saved form layout and fonts were preserved.
