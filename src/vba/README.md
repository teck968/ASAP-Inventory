# VBA source

| Files | Purpose |
|---|---|
| `modInventory.bas` | Scan validation and inventory operations. |
| `modBinAllocation.bas` | Bin selection and capacity validation. |
| `modInventorySettings.bas` | Settings, locations, and asset types. |
| `modInventoryAudit.bas` | Change logging. |
| `modReports.bas` | PivotTable refresh. |
| `modInventorySetup.bas` | Scanner launcher setup. |
| `modPivotDetails.bas` | Temporary PivotTable detail sheets. |
| `ThisWorkbook.cls` | Workbook event handlers. |
| `Sheet*.cls` | Worksheet code modules. |
| `frmInventory.frm`, `frmInventory.frx` | Inventory scanner form, code, and resources. |
| `modBins.bas` | Empty module. |

Workbook and worksheet modules must remain associated with their corresponding Excel objects. They should not be imported as ordinary class modules.

The current development source expects the five-column Assets table: `SERIAL`, `TYPE`, `BIN #`, `Location`, and `IN/Out`. Accepted 1.0.0 workbooks also contain `Barcodes` as their second column. Installing this source into an older workbook requires the corresponding column removal and report-source adjustment; source import alone does not perform that change.
