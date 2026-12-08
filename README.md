# ASAP Inventory — v1.0.0

Excel VBA inventory automation for ASAP units. This project contains the v1.0.0 application source and functional requirements.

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
│   └── requirements/          Workbook functional requirements
├── src/
│   └── vba/                   Exported application code and native form resources
├── assets/
│   ├── workbooks/             Local development and operational workbooks [ignored]
│   ├── releases/              Local workbook ZIPs and original release records [ignored]
│   └── reports/               Local release-validation reports [ignored]
└── backups/                   Local backups [ignored]
```

## Start here

- [Workbook requirements](docs/requirements/ASAP_Inventory_Workbook-Functional_Requirements.md)
- [Application source](src/vba/README.md)
- [Release history](RELEASES.md)
- [Local workbook files](#working-with-excel)
- [Development instructions](AGENTS.md)

## Baseline

The source comes from `Inventory-v1.0.0.xlsm` inside the original release ZIP. The workbook SHA-256 fingerprint is:

```text
F2C795EB50113E9428F496AEDF870B245D3908897CD2C85FA318DCD25BF24388
```

## Working with Excel

The versioned workbook is `assets/workbooks/Inventory-v1.0.0.xlsm`. Use a separate `assets/workbooks/Inventory-dev.xlsm` for development. Do development and testing on protected separate copies, following [AGENTS.md](AGENTS.md) and the installed Excel VBA development skill.

The native exports in `src/vba/` make code and form changes visible in Git. They correspond to the v1.0.0 release workbook. They do not provide a complete workbook build: sheet contents, table definitions, styles, and PivotTable definitions are not reconstructed by an automated build process.

A matching workbook is required locally to run the application.

## Source files

`src/vba/` contains native Excel exports: standard modules (`.bas`), workbook and worksheet modules (`.cls`), and the scanner form (`.frm` plus `.frx`).


## What the JSON files do

| File or location | Purpose | GitHub treatment |
|---|---|---|
| `assets/workbooks/*.excel-vba.json` | Safety record tying a development workbook to its source path and fingerprint. Keep it beside its workbook. | Local only. Do not delete or edit casually. |
| `assets/releases/*.release.json` | Original release record: approved version, original file fingerprint, and validation information. | Local only. |
| `assets/reports/v1.0.0/*.json` | Original release validation results and development provenance. | Local only. |

Historical release reports retain the paths recorded when they were generated.

## Release information

`RELEASES.md` stays at the root so the release history is easy to find. The workbook ZIP under `assets/releases/` contains the original v1.0.0 release. Its `.release.json` record identifies the version, workbook fingerprint, and validation results. Original validation reports are under `assets/reports/`.
