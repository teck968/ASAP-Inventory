# Inventory development and validation

Use one runner and tests grouped by capability. Add a case to an existing suite when that suite owns the behavior. Add a suite when a new capability needs one. Do not create another runner for a bug.

## Test scope and observed timings

Recorded full runs took roughly 15–20 seconds. A full run of all 16 cases with fresh Excel process verification completed in 16.03 seconds; selected-case runs took roughly six seconds. These are observations from a local test environment, not a controlled benchmark or a guarantee for other computers. Test execution time does not establish total development time.

Reuse relevant cases and fixtures. Do not require new test infrastructure as a condition of making an ordinary workbook change. Claims of reduced total development time require evidence from actual development work.

## Prerequisites

Running tests in Excel requires Windows, PowerShell 7, Microsoft Excel with permission to run macros and access the VBA project, and a local inventory workbook. The guarded [Excel VBA helper](../tools/excel-vba/README.md) and its supporting files are included in this repository. A Codex installation is not required.

Clone the repository, place the development workbook at `assets/workbooks/Inventory-dev.xlsm` or select it with `-SourcePath`, and run the commands below from PowerShell. The runner and updater prototype scripts locate the helper relative to their own files, so no import-path edits are needed. `-List` only reads the test catalog and does not require Excel or the helper. The scripts do not change Excel security settings.

## Select what to run

From the project directory:

```powershell
# Discover available suites and cases without starting Excel.
./tests/Invoke-InventoryTests.ps1 -List

# Diagnose one case. Only its support module and capability module are loaded.
./tests/Invoke-InventoryTests.ps1 -Case HeaderOnly

# Check the relevant capability.
./tests/Invoke-InventoryTests.ps1 -Suite Inventory

# Verify a finished saved development workbook in a fresh Excel process.
./tests/Invoke-InventoryTests.ps1 -Phase Final
```

`-SourcePath` selects the saved workbook to test. It defaults to `assets/workbooks/Inventory-dev.xlsm`. Supply `-ExpectedSourceSHA256` when binding a reviewed fingerprint. This runner never installs production code, saves test changes, or creates a release. Actual production edits and their save/reopen verification use the [guarded workflow](../tools/excel-vba/guarded-workflow.md).

The runner creates a new guarded copy under `tests/.test-runs/`, holds its source lease, and owns its Excel process. It imports test code once for the selected suites. Cases reuse that process and explicit fixtures. Final mode adds a fresh-process reopen and exact verification of every saved production component. It does not resave an unchanged application workbook.

The original source, accepted releases, and existing development file remain unchanged. A marker and disposable-path check also reject accidental test execution outside runner-owned copies. These checks supplement the helper's guarded workflow; they do not replace it.

## Organization

- `Invoke-InventoryTests.ps1`: source protection, selection, Excel lifecycle, actual-result assertions, reports, and cleanup.
- `cases.json`: named cases and their capability suites. Catalog order runs current-data preservation before synthetic fixtures.
- `vba/modTestSupport.bas`: shared assertions, configured locations and types, source protection settings, synthetic fixtures, record checks, and result formatting.
- `vba/modTestInventory.bas`: inventory operations and data preservation cases.
- `vba/modTestAudit.bas`: transaction failure and rollback cases.
- `vba/modTestScanner.bas`: scanner submission and resulting reports.
- `vba/modTestProtection.bas`: passwordless re-protection, retained permissions, and independent failure handling.
- `scripts/VbaTestSource.psm1`: prepares native identifier casing while preserving strings and apostrophe comments. The installed helper still requires exact inserted source.

Each suite exposes `RunCase(caseName)`. Every case starts explicitly, sets up the data it needs, makes behavior assertions, and returns a structured text result. Fixture choices such as forced protection are explicit. They are not assumptions about the user's workbook. Real inventory records are read only by the current-data case; they are never exported into source files.

These suites contain the blank-row regression scenarios. `InventoryLifecycle` covers all five inventory operations after removal of the Barcodes column, declined new-bin confirmation, invalid-state rejection, and audit asset-type identification. `CompactLayout` checks the fixed frame, readable fonts, all five tabs, usable buttons, scrollable results, runtime control bounds, and layout transitions between short and wrapped feedback. `PivotDetails` checks native drill-through, five-column detail records, temporary-sheet identification, and cleanup for all three reports. `SaveProtection` and `ProtectionFailure` check passwordless re-protection of Assets, Reports, and Change Log, retained permissions, and independent failure handling. Older allocation, pivot-detail, and broader application tests are retained in local development resources and are not distributed in this repository. Migrate or invoke their relevant coverage when working on those capabilities; this catalog does not claim to cover every inventory feature.

The local enhancement evidence also tests the actual native Excel Save command on guarded disposable copies, including Change Log alone being unprotected and a missing-sheet failure that permits saving silently. A programmatic `Workbook.Save` was observed to run the event while ignoring protection changes in this Excel build. Do not substitute that call for the native-command check when diagnosing save-time protection. The shared runner does not save its fixture changes.

`ScannerFocus` checks the selected control inside the form on opening, tab changes, and reopening. It does not prove that Windows delivers keystrokes there. Verify immediate typing without clicking the form in a supervised check through the worksheet launch paths. The focus correction switches to another form control and back after showing the modeless form; a supervised worksheet double-click check confirmed immediate typing in the serial field.

For local installations retaining `.inventory-dev-work/fix-asset-append.ps1`, that compatibility command forwards to this runner. It does not reapply production code or own another validation lifecycle. The compatibility wrapper is not distributed in this repository.

## Diagnose failures

Each run records its selected cases, individual results and duration, saved/source fingerprints, normal process exits, and preservation results in `report.json`. Case evidence is stored alongside it. Reports distinguish source protection, Excel automation, test setup, case execution, preservation, and cleanup failures. A failing assertion starts as **unclassified**, because it may be a product or fixture defect.

Rerun only the failing case while diagnosing it. Use `-RetryOf <prior-report-path>` and `-DiagnosticChange <what-you-changed>` to record a deliberate retry. There are no automatic retries. After two unsuccessful attempts, change the diagnostic approach instead of repeating it. Review the evidence before classifying the cause.

Case failures stop the selected run. Synthetic data and log entries remain only in memory and are discarded on close. Original history entries are compared once at the end of a successful selected run. The saved copy and source must retain their fingerprints. Tests and fixture data never enter a release.

## Final validation

Use the guarded workflow to save actual production changes and verify their source. Then use final mode for the selected affected regression cases. Broaden the selection when the change or an unresolved concern warrants it. Whole-workbook preservation checks remain appropriate for changes that could affect user content or workbook objects; they are not a substitute for behavior checks.

Version 2.0.0 passed all 22 cases and 349 checks in final mode. The catalog requires the five-column workbook, including the blank-row correction; unmodified v1.0.0 is not expected to pass all cases. Supply the accepted local release with `-SourcePath` or use a development copy. The runner creates its own guarded disposable workbook. Running tests does not change application workbooks or create a release.

## Files retained after a run

`.test-runs/` is excluded from Git and contains local workbook copies, provenance, and evidence. Do not upload it. Remove recorded disposable workbook files and their provenance only after the source-preservation and normal-exit checks pass. Keep the reports needed to explain a failure or final result. Never delete an arbitrary source workbook or an unrelated Excel process.
