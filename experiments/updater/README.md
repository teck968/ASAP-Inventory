# Workbook-hosted updater feasibility test

This is a local prototype, not an installed updater or a new Inventory release. It was tested on one representative Windows Excel computer using its existing security settings unchanged.

Running the prototype uses the bundled [Excel VBA helper](../../tools/excel-vba/README.md), located automatically relative to the scripts. Follow the [test prerequisites](../../tests/README.md#prerequisites). The local HTTP feed and preservation comparison also require Python 3; they use its standard library only. No Codex installation or import-path configuration is required.

The test creates isolated, guarded source and development copies from the accepted version's archive. VBA running inside `Updater-dev.xlsm` downloads only a standard module, worksheet-code text, and native `.frm`/`.frx` form resources from a temporary loopback HTTP feed. It replaces those components in the separate `Inventory-dev.xlsm`, saves it, and verifies their execution after a fresh Excel restart.

The standard module and worksheet module contain executable probe functions. The imported scanner form retains its native designer resources and five pages; its initialization code changes the caption to demonstrate the new form code is running. No new semantic version is assigned.

Negative cases reject the controller as the destination and reject a missing download before changing destination code. File ownership, component type/name, secondary workbook binding and source preservation are checked. The destination is an isolated local test copy. No original workbook is written.

`verify-preservation.py` checks worksheet contents, formulas, formatting, validation, conditional formatting, named ranges, tables, PivotTables, caches, drawings and media. Excel's normal style deduplication and style/cache ID renumbering are resolved to their actual definitions before comparison. All other comparable properties are preserved; the VBA project changes deliberately.

`test-public-transport.ps1` separately proves that VBA inside an Excel workbook can read public GitHub release metadata and public source text over HTTPS without credentials. It does not publish or upload anything.

Local evidence under `.inventory-dev-work/updater-prototype/` includes `latest-report.json`, `preservation-report.json`, `public-transport-report.json`, and `feasibility-result.json`. These reports and the retained local workbook fixtures are not distributed in this repository. Workbook fixtures and their data must never be committed to the public repository.

Not implemented by this prototype: the user-facing Check for Updates button and consent dialog, a project GitHub feed, package signatures/authenticity validation, version-specific structural migrations, automatic handoff to the new workbook, or complete recovery after a mid-install failure. The positive download/install test used a trusted local feed; hashes were checked afterward as test assertions, not as a production pre-install trust mechanism.

The source archive is used so the user's open workbook can stay open. Test cleanup removes only failed, test-created workbook fixtures after their owned Excel sessions have exited.


## File locations

The prototype reads the original local archive from `assets/releases/Inventory-v1.0.0.zip`. Workbooks and runtime evidence are created under `.inventory-dev-work/updater-prototype/`, which is ignored by Git. Public source lives here; no Excel files are supplied in this folder or the repository. Run `test-workbook-updater.ps1` before `test-public-transport.ps1` when creating a new set of fixtures. Historical evidence remains at its original local paths.
