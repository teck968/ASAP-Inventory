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
