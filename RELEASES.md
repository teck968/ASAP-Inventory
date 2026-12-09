# Release history

## 2.0.0 — December 9, 2026

This major release changes Assets from six columns to five by removing Barcodes. The exported VBA requires the matching workbook structure; importing source alone does not migrate a 1.0.0 workbook.

- Rename the project from WES3-Inventory to ASAP-Inventory.
- Compact the fixed-size scanner form while retaining readable text and all five operations. Shorten the frame and fit the status area to the current message, reclaiming the blank second line for the results when feedback is short. Correct the oversized saved form dimensions in the VBA editor.
- Give the serial number field keyboard focus when the modeless scanner form opens, while preserving the saved form layout and fonts.
- Re-protect Assets, Reports, and Change Log without a password on save when unprotected. Retain intended permissions and continue saving silently if protection fails.
- Remove the Barcodes column from Assets. Update inventory operations, bin allocation, audit field identification, report fields, and regression cases for the five-column table. Preserve serial-number scanning and existing history.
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
