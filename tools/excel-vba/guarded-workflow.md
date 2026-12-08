# Guarded workflow and limitations

## Existing-workbook example

Inspect the source, intended edits, existing development work, and project instructions first. Do not infer acceptance or release authority from a filename. Choose the working name under project policy; the helper imposes no semantic-version scheme.

```powershell
# From the repository root:
Import-Module '.\tools\excel-vba\ExcelVba.psm1'
$copy = $null
$session = $null
try {
    $copy = New-ExcelVbaWorkingCopy -SourcePath 'C:\Work\Source.xlsm' -WorkingPath 'C:\Work\Working.xlsm'
    # To resume an existing file, first inspect its work and compute its current hash.
    # Then use -Resume -ReviewedExistingWork -ExpectedWorkingSHA256 <reviewed hash>.
    $session = New-ExcelVbaSession
    $book = $session.App.Workbooks.Open($copy.WorkingPath, 0, $false)
    Register-ExcelVbaWorkbook $session $book
    $sheet = $book.Worksheets.Item('Result')
    Register-ExcelVbaComObject $session $sheet
    $module = $book.VBProject.VBComponents.Item('InventoryTools')
    Register-ExcelVbaComObject $session $module
    # Read/review the existing module before deliberately replacing its complete source.
    Set-ExcelVbaModuleSource -Session $session -WorkingCopy $copy -Workbook $book -Component $module -ExpectedModuleName 'InventoryTools' -Source $reviewedSource
    Set-ExcelVbaCell -Session $session -WorkingCopy $copy -Workbook $book -Worksheet $sheet -ExpectedWorksheetName 'Result' -Address 'A1' -Value ''
    $expected = 'VBA test successful'
    $assertions = @(
        @{
            Name = 'Expected result in the intended worksheet'
            Test = { param($target, $returnValue) $target.Worksheets.Item('Result').Range('A1').Value2 -ceq $expected }.GetNewClosure()
        }
    )
    $result = Invoke-ExcelVbaMacro -Session $session -WorkingCopy $copy -TargetWorkbook $book -ContextWorkbook $book -ContextWorksheet $sheet -ExpectedContextWorksheetName 'Result' -ModuleName 'InventoryTools' -ProcedureName 'ValidateInventory' -Assertions $assertions
    Save-ExcelVbaWorkingCopy -Session $session -WorkingCopy $copy -Workbook $book
    # Close and reopen in a new owned Excel process and verify saved code/results.
} finally {
    # Nest cleanup so the source lease is released/verified even when Excel cleanup fails.
    try {
        if ($null -ne $session -and -not $session.Closed) { Close-ExcelVbaSession $session }
    } finally {
        if ($null -ne $copy -and -not $copy.Closed) { Close-ExcelVbaWorkingCopy $copy }
    }
}
```

Use `(New-ExcelVbaModule ...).Component` for a new standard module. It refuses an existing name. Full-source replacement is intentional; it is not an automatic merge or rollback facility. If replacement fails, discard no existing work: retain the working file, report failure, and correct/retest it.

## What each check guarantees

- `New-ExcelVbaWorkingCopy` resolves existing files through Windows handles, comparing final paths and volume/file identifiers. This detects direct, case, normalized-path, hard-link, and directory-alias source/destination identity. Unsupported identities and API errors stop the operation.
- Creation uses native File.Copy with overwrite disabled; the provenance sidecar uses CreateNew. Named streams are carried to the new file. Resume never copies over the existing file. It requires a sidecar matching source hash and both paths, explicit review confirmation, and the reviewed working SHA256.
- The source handle uses FileShare.Read. It prevents ordinary conflicting write/delete opens for the lease lifetime. Hash and identity checks detect changes; failure is not silently repaired.
- Editing verifies the caller's workbook against the working-copy binding, not merely against the Excel process. Worksheet guards verify owner/name. Module guards compare the owning VBA project's COM identity and expected module name/type.
- Macro validation runs after execution. Failed assertions stop validated status, but do not roll back working-copy changes. The original remains protected by the source lease.
- The invoker validates execution context separately from the macro's destination. The macro and task-specific assertions must explicitly identify expected output sheets/cells. Arbitrary VBA may act on other resources, which this helper cannot sandbox.
- Low-level context selection and object registration support reading/cleanup. They do not themselves authorize an edit or a macro run.
- Source SHA256 covers the default file-content stream, and identity covers the file. This does not establish preservation of access times, filesystem ACLs, alternate streams, or external workbook dependencies.

## Limits that require separate testing

Current validation uses local Windows desktop Excel and newly generated .xlsm fixtures. Network shares and non-Windows filesystems, host crashes/termination, adversarial concurrent replacement, reparse-point races, and handle-level privileged bypass are not stress-tested. Refuse protection when the required Windows APIs or sharing guarantees cannot be established.

The source must be saved and available for a read lease. If it is open with conflicting write access, stop and let the user resolve that state. Never close an unrelated instance or change security to acquire it.

Worksheet content edits through Set-ExcelVbaCell cover Range.Value2 assignment. Formatting, formula-specific edits, worksheet creation/deletion/renaming, embedded controls, and other object mutations need explicit owner/name checks using Assert-ExcelVbaEditTarget plus an appropriate guarded operation and tests before reuse.

Signed, protected, encrypted, downloaded/blocked, add-in, .xlsb, and class/document-module workflows remain unverified. Copying requires the same filename extension and performs no format conversion. Module edits support standard modules only; macro calls accept plain identifiers and up to three positional arguments. Unusual names, arbitrary return types, large-file performance, and extended path syntax have not received exhaustive coverage.

Assertions are trusted executable code. The helper enforces their presence, Boolean contract, and failure propagation; it cannot prove that a caller-selected assertion is meaningful. Generic smoke success is capability evidence, not acceptance of a real inventory workbook.

Selection and file opening can trigger workbook event code under existing Excel security. Do not use a new context if it changes ActiveWorkbook/ActiveSheet/Selection-dependent semantics. The known filename conflict guard is conservative across case and sheet types; not every naming combination has been tested.

Use the full evidence record to distinguish observed successful cases, intentionally rejected negative cases, historical failures, and conditions never exercised. Approval history and future-session persistence remain outside the scripts' visibility.

