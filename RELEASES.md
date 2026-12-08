# Release history

## Unreleased

- Add Units reuses empty trailing rows in the Assets table instead of leaving a gap. Handles an empty inventory without adding an extra blank row.
- Updated the inventory scanner, error message titles, and internal temporary detail sheet names to use ASAP branding.
- Change Log sheet protection no longer requires a password. Direct value and formula edits continue to be logged.



## 1.0.0 — December 7, 2026

Initial release.

- Five-tab inventory scanner: Find Units, Add Units, Check In Units, Check Out Units, and Assign Bins.
- Barcode submission with Enter or an OK button.
- Inventory locations, asset types, and bin capacities configured through Settings.
- Bin allocation by inventory location and asset type, with automatic assignment off by default.
- Change logging for direct value and formula edits.
- Calculated barcode values and consistent formatting for new records.
- Temporary PivotTable detail-sheet identification and cleanup.
