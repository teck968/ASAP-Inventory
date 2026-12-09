# ASAP Inventory Workbook — Functional Requirements

## 1. Objective

Develop an Excel VBA user interface that allows technicians to efficiently manage ASAP inventory using a barcode scanner, including bulk processing of units without keyboard or mouse interaction between scans, except when technician confirmation is required.

The Assets worksheet shall remain the single source of truth for individual asset records.

## 2. User Interface

### 2.1 Layout

Create a single VBA UserForm containing five tabs in the following order:

1. Find Units
2. Add Units
3. Check In Units
4. Check Out Units
5. Assign Bins

Each tab shall contain a serial number input field capable of receiving input from a barcode scanner.

Use a compact, fixed-size form. Remove unnecessary spacing while retaining all controls and all five operations. Keep ordinary text at 10 points, the title at 13 points, and bold status feedback at 18 points. Do not reduce text zoom to fit the window. Keep result lists scrollable and show their column headings and running counts. Fit the status area to the current message so single-line feedback does not reserve a blank second line. Allow wrapped feedback to use its existing two-line height by adjusting the results area within the fixed frame. Size the frame from the usable control layout rather than a percentage of the screen. The saved form in the VBA editor shall have normal dimensions consistent with its runtime layout.

Provide two ways to open the form from Assets: an `Open Inventory Scanner` button with centered text, and double-clicking a worksheet cell. Double-clicking shall open the form instead of entering cell edit mode.

Opening or reopening the form through either entry point shall send keyboard input to the active tab's serial number field without requiring a click or Tab key. Changing operation tabs shall select that tab's serial number field.

### 2.2 Barcode Processing

- Automatically process each completed barcode scan when the scanner sends Enter.
- Provide an OK button immediately to the right of the serial input on every tab. Clicking OK shall perform the same operation as Enter.
- Prepare the serial number input field for the next scan without requiring keyboard or mouse interaction, except when technician confirmation is required.
- Display success or failure feedback for each scan.
- Include the reason for any rejected scan.
- Display status and result feedback in large, bold text that is easy to read from a distance.
- Rejected scans shall not modify inventory records.

### 2.3 Operation Results

The Add Units, Check In Units, Check Out Units, and Assign Bins tabs shall each contain:

- A scrollable, selectable, multi-column ListBox displaying successfully processed units.
- Results ordered newest first.
- A running count of successfully processed units.

## 3. Functional Requirements

### 3.1 Tab 1 — Find Units

**Input**

- Serial number.

**Processing**

1. Locate the scanned serial number.
2. Navigate directly to the corresponding unit on the appropriate worksheet.
3. Scroll to the unit and select it.

**Validation**

- The serial number must exist in the Assets worksheet.
- If the serial number is not found, display failure feedback.

### 3.2 Tab 2 — Add Units

**Inputs**

- Asset type dropdown list.
- Inventory location dropdown from Settings, preserving list order and defaulting to the first valid entry.
- Option to enable or disable automatic bin assignment, defaulting to OFF when the form opens.
- Serial number.

**Processing**

1. Validate that the serial number does not already exist.
2. If bin assignment is enabled, determine the appropriate bin at the selected location before creating the record.
3. Create a new asset record.
4. Record the scanned serial number.
5. Record the selected asset type.
6. Set LOCATION to the selected inventory location.
7. Set IN/OUT to `Stock In`.
8. If bin assignment is enabled, record BIN # and inform the technician of the assigned bin; otherwise leave BIN # unassigned.

New rows shall use the established column fonts and alignment. Store serial numbers as text to preserve leading zeros. The Assets table shall contain these five columns in order: `SERIAL`, `TYPE`, `BIN #`, `Location`, and `IN/Out`. Remove the `Barcodes` column entirely. Do not generate a replacement barcode formula column. Serial-number scanning shall continue to work. Preserve the remaining records, settings, existing change history, and report results when removing the column. Update inventory operations, audit field identification, report sources, and drill-through to use the five-column table.

**Validation**

- An asset type and valid inventory location must be selected.
- The serial number must not already exist.
- Duplicate serial numbers shall be rejected with appropriate failure feedback.

**Output ListBox**

| Column | Content |
|---|---|
| Serial Number | Scanned serial number |
| Asset Type | Selected asset type |
| Location | Selected inventory location |
| Assigned Bin | Assigned bin, if applicable |

### 3.3 Tab 3 — Check In Units

**Inputs**

- Inventory location dropdown from Settings, preserving list order and defaulting to the first valid entry.
- Serial number.

**Processing**

1. Locate the asset record.
2. Validate that the unit is currently `Stock Out`.
3. Determine the appropriate bin at the selected location using the bin allocation requirements.
4. Set IN/OUT to `Stock In`.
5. Set LOCATION to the selected inventory location.
6. Record the assigned bin number in BIN #.
7. Inform the technician which bin to store the unit in.

**Validation**

- A valid inventory location must be selected.
- The serial number must exist.
- The unit must currently be `Stock Out`.
- Failed validation shall result in appropriate failure feedback.

**Output ListBox**

| Column | Content |
|---|---|
| Serial Number | Scanned serial number |
| Asset Type | Recorded asset type |
| Location | Selected inventory location |
| Assigned Bin | Assigned bin number |

### 3.4 Tab 4 — Check Out Units

**Inputs**

- Destination location dropdown list populated from the Validation worksheet.
- Serial number.

**Processing**

1. Locate the asset record.
2. Validate that the unit is currently `Stock In`.
3. Set LOCATION to the selected destination.
4. Set IN/OUT to `Stock Out`.
5. Clear BIN #.

**Validation**

- A destination location must be selected.
- The serial number must exist.
- The unit must currently be `Stock In`.
- Failed validation shall result in appropriate failure feedback.

**Output ListBox**

| Column | Content |
|---|---|
| Serial Number | Scanned serial number |
| Asset Type | Recorded asset type |
| Destination | Selected destination |

### 3.5 Tab 5 — Assign Bins

**Input**

- Serial number.

**Processing**

1. Locate the asset record.
2. Validate that the unit is currently `Stock In`.
3. Determine the appropriate bin at the unit’s recorded inventory location using the bin allocation requirements.
4. Record the assigned bin number in BIN #.
5. Inform the technician which bin to store the unit in.

**Validation**

- The serial number must exist.
- The unit must currently be `Stock In`.
- The recorded location must be a valid inventory location.
- An existing bin assignment shall not prevent the unit from being processed.
- Failed validation shall result in appropriate failure feedback.

**Output ListBox**

| Column | Content |
|---|---|
| Serial Number | Scanned serial number |
| Asset Type | Recorded asset type |
| Location | Current inventory location |
| Assigned Bin | Assigned bin number |

## 4. Bin Management Requirements

### 4.1 Data Storage

Bin numbers and their associated asset types shall be maintained exclusively in the Assets worksheet using the existing LOCATION, BIN # and asset type columns.

No separate bin designation table shall be maintained.

A bin's asset type is part of its identity, together with its location and bin number.

### 4.2 Capacity and Compatibility

- Maximum bin capacity shall be configurable by asset type in the Settings worksheet.
- Each bin may contain only one asset type at a time.
- Empty bin numbers shall be evaluated independently within each location and asset type.

### 4.3 Location- and Asset-Type-Specific Bin Numbering

Each asset type at each inventory location shall have its own independent bin numbering system. A physical bin is identified by LOCATION, asset type, and BIN # together. Occupancy, compatibility, capacity, and numbering shall be evaluated independently for each location and asset type. Identical bin numbers for different asset types or locations represent separate physical bins and do not constitute a conflict.

### 4.4 Automatic Allocation

For each applicable barcode scan, the system shall:

1. Determine the scanned unit's asset type.
2. Evaluate bin occupancy and asset type compatibility using current Assets worksheet records for the applicable location and asset type and the configured capacity for the asset type.
3. Identify the lowest-numbered occupied bin with available capacity within the applicable location and asset type.
4. Assign the unit to that bin.
5. Record the assigned bin number in BIN #.
6. Display the assigned bin number to the technician.

Bin availability shall be calculated on each scan.

### 4.5 New Bin Creation

When no occupied bin has available capacity within the applicable inventory location and asset type:

1. Determine the lowest unused positive bin number, including gaps, within the applicable inventory location and asset type.
2. Prompt the technician to confirm creation of the new bin.
3. Upon confirmation, assign the unit to the new bin.
4. Record the new bin number in BIN #.

The system shall not assign a unit to a bin with no current assets within the applicable location and asset type without technician confirmation. If confirmation is declined, cancel the current scan operation without modifying inventory records, display failure feedback, and prepare for the next scan. Previously successful scans remain unaffected. This applies to Add Units when bin assignment is enabled, Check In Units, and Assign Bins.

### 4.6 Bin Reassignment and Consolidation

The Assign Bins operation shall support reassignment of units that already have a bin assignment.

The system shall determine the lowest-numbered compatible bin with available capacity within the unit’s current location and asset type, accounting for the unit's existing assignment so that it is not counted twice.

This shall allow the technician to consolidate units into lower-numbered bins without requiring a separate consolidation function.

### 4.7 Shared Allocation Logic

Add Units (when bin assignment is enabled), Check In Units and Assign Bins shall use the same bin allocation logic to ensure consistent behavior.

### 4.8 Existing Assignments

Preserve existing asset records and bin assignments during installation. Do not migrate existing records automatically. Prevent additional allocations into bins at or above the configured capacity. Correct existing assignments through subsequent valid scan operations.

## 5. Data Integrity

- Serial numbers shall uniquely identify individual assets.
- Asset modifications shall be applied to the Assets worksheet.
- Validation shall occur before inventory records are modified.
- Rejected operations shall leave existing asset records unchanged.
- Bin capacity and asset type restrictions shall be maintained during assignments and reassignments.
- Checking out a unit shall release its existing bin assignment.
- Bin assignments shall correspond to the recorded inventory location.
- Bin reassignment shall not change the unit’s location.

## 6. Existing Workbook Behavior

Preserve the existing workbook functionality, including:

- Worksheet protection.
- Formula-driven views and reports.
- PivotTable refresh on workbook opening.
- PivotTable refresh when the Assets worksheet changes.
- Existing data validation lists.

Inventory operations performed through VBA shall remain compatible with the existing PivotTable refresh mechanism.

Do not introduce a refresh triggered solely by activation of the Reports worksheet.

On workbook save, re-protect Assets, Reports, and Change Log without a password if any of those sheets is unprotected. Retain each sheet's intended selection, formatting, filtering, sorting, and PivotTable permissions. Keep inventory macros and report refresh compatible with protection. Leave already protected sheets unchanged. Attempt each sheet independently. If re-protection fails, continue saving without a warning. Preserve the existing behavior that cancels saving when change logging fails.

## 7. Acceptance Criteria

Development shall be considered functionally complete when:

- All five tabs perform their specified operations.
- Consecutive barcode scans can be processed without keyboard or mouse interaction between scans, except when technician confirmation is required.
- Valid operations update the correct asset records.
- Invalid operations provide appropriate feedback without modifying inventory.
- Operation result lists and running counts accurately reflect successful operations.
- Automatic bin allocation respects capacity, compatibility, and numerical ordering. Bin identity and numbering are independent for each location and asset type.
- Unused bin numbers, including gaps, are evaluated within the applicable location and asset type.
- Declining bin creation cancels only the current scan without inventory changes and prepares for the next scan.
- Bin reassignment supports inventory consolidation.
- New bin creation requires technician confirmation.
- Existing workbook protection, calculations, and reporting functionality remain operational.
- Change logging satisfies the requirements defined in Section 8.
- Inventory locations, optional bin assignment, configurable capacities, and independent bin numbering operate as specified in Sections 3, 4 and 9.

## 8. Change Logging

### 8.1 General Requirements

- Maintain a dedicated worksheet named `Change Log`.
- Record direct changes to cell values and formulas across all worksheets except the Change Log worksheet itself.
- Exclude calculated formula results and PivotTable output changes from change logging.
- Record changes made manually and programmatically.
- Record each modified field as a separate log entry.
- Group changes resulting from the same operation using a common transaction ID.
- Protect the Change Log worksheet against manual modification.

### 8.2 Log Fields

| Field | Description |
|---|---|
| Timestamp | Date and time of the change |
| Windows Username | Windows account responsible for the change |
| Computer Name | Computer on which the change occurred |
| Transaction ID | Identifier grouping related changes |
| Action | Operation responsible for the change |
| Worksheet | Worksheet containing the modified cell |
| Cell Address | Address of the modified cell |
| Field Name | Name of the modified field, where applicable |
| Serial Number | Associated asset, where applicable |
| Asset Type | Associated asset type, where applicable |
| Previous Value | Value before the change |
| New Value | Value after the change |

### 8.3 User and Computer Identification

- Automatically retrieve the Windows username using `Environ("USERNAME")`.
- Automatically retrieve the computer name using `Environ("COMPUTERNAME")`.
- Include both values in every change log entry.
- No additional authentication or user interaction shall be required.

### 8.4 Retention

- Retain change history within the inventory workbook.
- No automatic purging or archiving is required at this time.

## 9. Application Settings

Maintain a dedicated Settings worksheet containing configurable inventory locations and maximum bin capacities by asset type. Changes to these settings shall not require VBA source changes and shall be logged under Section 8. Keep the Settings worksheet focused on editable configuration values and their column headings. Version 1.0.0 has no Instructions worksheet. Adding that worksheet requires an approved requirement change.

### 9.1 Inventory Locations

Maintain an ordered list of valid ASAP inventory locations. Locations shall be unique and nonblank. Use this list to populate the Add Units and Check In Units location dropdowns, preserving list order and selecting the first valid entry by default. Do not hardcode a default location or maintain a separate default-location setting.

### 9.2 Bin Capacity

Maintain an asset type and maximum bin capacity for each asset type. Initialize capacities to 12 units per bin, consistent with the original requirement. Capacities shall be positive whole numbers. Missing or invalid settings shall produce failure feedback rather than an assumed capacity.

## 10. Temporary PivotTable Detail Sheets

PivotTable drill-through means opening the source records behind a report value, using double-click or Show Details.

- Identify newly generated detail sheets from the selected PivotTable and the generated table structure. A worksheet name alone shall not authorize deletion.
- Give identified detail sheets orange tabs, using RGB(255, 192, 0), to indicate that they are temporary.
- Keep the detail sheet available while it is active, including when the user selects another cell on it.
- Delete the identified detail sheet without a confirmation prompt when the user activates another sheet. Keep the selected destination active.
- Retain identification and tab color across save and reopen. Renaming an identified detail sheet shall not prevent cleanup.
- Preserve ordinary worksheets, copied inventory sheets, and existing unmarked sheets, including sheets named `Detail1` or `Detail2`.
- Exclude generated detail records from the Change Log. Continue logging direct edits made while reviewing a detail sheet.
- Restore Excel's event and alert settings after cleanup. If deletion fails, retain the sheet and explain the failure.

Acceptance checks shall cover all three existing report PivotTables, grand totals, repeated drill-through, renaming, save and reopen, retained manual sheets, copied inventory sheets, direct-edit logging, and failure recovery.

## Implementation Notes

The original development baseline was `Inventory.xlsm`, which remains preserved. The first accepted release is `Inventory-v1.0.0.xlsm`. Future development shall use a separate `Inventory-dev.xlsm` copy of the latest accepted release. A new versioned release requires explicit user approval after validation.

The confirmed scan terminator is Enter. Automatic bin assignment defaults to OFF. Logging covers direct value and formula edits, including manual and programmatic edits, and excludes calculated formula results and PivotTable output changes.

Existing records may include bins at or above the configured capacity or Stock Out records that retain bin values. Preserve these records and correct them through subsequent valid scan operations. Prevent additional allocations into bins at or above capacity. Bin occupancy reflects Stock In units at the applicable inventory location and asset type.

Excel change events do not directly supply previous values. Logging must retain previous cell contents and verify its coverage. Windows environment variables identify the account and workstation, not independently authenticated identity.
