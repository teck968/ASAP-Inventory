# Loaded by ExcelVba.psm1. All mutation entry points require a live working-copy lease.
if (-not ('CodexExcelVba.Files' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.IO;
using System.Text;
using System.ComponentModel;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;
namespace CodexExcelVba {
    public sealed class FileIdentity { public string Path; public string Key; public bool Directory; }
    public static class Files {
        [StructLayout(LayoutKind.Sequential)]
        struct Info {
            public uint Attributes;
            public System.Runtime.InteropServices.ComTypes.FILETIME Creation, Access, Write;
            public uint Serial, SizeHigh, SizeLow, Links, IndexHigh, IndexLow;
        }
        [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
        static extern SafeFileHandle CreateFileW(string name, uint access, uint share, IntPtr sec, uint disposition, uint flags, IntPtr template);
        [DllImport("kernel32.dll", SetLastError=true)]
        static extern bool GetFileInformationByHandle(SafeFileHandle handle, out Info info);
        [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
        static extern uint GetFinalPathNameByHandleW(SafeFileHandle handle, StringBuilder path, uint length, uint flags);
        public static FileIdentity FromHandle(SafeFileHandle handle) {
            Info info;
            if (!GetFileInformationByHandle(handle, out info)) throw new Win32Exception(Marshal.GetLastWin32Error());
            var buffer = new StringBuilder(32768);
            uint count = GetFinalPathNameByHandleW(handle, buffer, (uint)buffer.Capacity, 0);
            if (count == 0 || count >= buffer.Capacity) throw new Win32Exception(Marshal.GetLastWin32Error());
            string path = buffer.ToString();
            if (path.StartsWith(@"\\?\UNC\")) path = @"\\" + path.Substring(8);
            else if (path.StartsWith(@"\\?\")) path = path.Substring(4);
            return new FileIdentity {
                Path = path, Key = info.Serial.ToString("X8") + ":" + info.IndexHigh.ToString("X8") + info.IndexLow.ToString("X8"),
                Directory = (info.Attributes & 0x10) != 0
            };
        }
        public static FileIdentity Identify(string path) {
            using (var handle = CreateFileW(path, 0x80, 7, IntPtr.Zero, 3, 0x02000000, IntPtr.Zero)) {
                if (handle.IsInvalid) throw new Win32Exception(Marshal.GetLastWin32Error(), path);
                return FromHandle(handle);
            }
        }
    }
}
'@
}
function Get-ExcelVbaCanonicalPath {
    param([Parameter(Mandatory)][string]$Path)
    if (-not [IO.Path]::IsPathRooted($Path) -or $Path -match '^[A-Za-z]:[^\\/]') { throw 'EXCEL_VBA_PATH: supply a fully qualified filesystem path.' }
    $full = [IO.Path]::GetFullPath($Path)
    if ($full.Substring(2).Contains(':')) { throw 'EXCEL_VBA_PATH: alternate data streams are not supported.' }
    if (Test-Path -LiteralPath $full) { return [CodexExcelVba.Files]::Identify($full).Path }
    $parent = [IO.Path]::GetDirectoryName($full)
    $identity = [CodexExcelVba.Files]::Identify($parent)
    if (-not $identity.Directory) { throw 'EXCEL_VBA_PATH: destination parent is not a directory.' }
    return [IO.Path]::Combine($identity.Path, [IO.Path]::GetFileName($full))
}
function Get-ExcelVbaStreamHash {
    param($Stream)
    $oldPosition = $Stream.Position
    $algorithm = [Security.Cryptography.SHA256]::Create()
    try {
        $Stream.Position = 0
        return ([BitConverter]::ToString($algorithm.ComputeHash($Stream))).Replace('-', '')
    } finally { $Stream.Position = $oldPosition; $algorithm.Dispose() }
}
function Assert-ExcelVbaSourceUnchanged {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$WorkingCopy)
    if ($WorkingCopy.Closed) { throw 'EXCEL_VBA_WORKING_COPY_CLOSED: source protection lease is closed.' }
    $identity = [CodexExcelVba.Files]::Identify($WorkingCopy.SourcePath)
    if ($identity.Key -cne $WorkingCopy.SourceIdentity -or (Get-ExcelVbaStreamHash $WorkingCopy.SourceStream) -cne $WorkingCopy.SourceSHA256) {
        throw 'EXCEL_VBA_SOURCE_CHANGED: original source identity or content changed.'
    }
    return [pscustomobject]@{ Unchanged = $true; SourcePath = $WorkingCopy.SourcePath; SHA256 = $WorkingCopy.SourceSHA256 }
}
function New-ExcelVbaWorkingCopy {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourcePath,
        [Parameter(Mandatory)][string]$WorkingPath,
        [switch]$Resume,
        [switch]$ReviewedExistingWork,
        [string]$ExpectedWorkingSHA256
    )
    $source = Get-ExcelVbaCanonicalPath $SourcePath
    $working = Get-ExcelVbaCanonicalPath $WorkingPath
    if ([string]::Equals($source, $working, [StringComparison]::OrdinalIgnoreCase)) { throw 'EXCEL_VBA_SAME_FILE: source and working paths resolve to the same file.' }
    if ([IO.Path]::GetExtension($source) -ine [IO.Path]::GetExtension($working)) { throw 'EXCEL_VBA_FORMAT: copying must preserve the source extension.' }
    $sourceIdentity = [CodexExcelVba.Files]::Identify($source)
    if ($sourceIdentity.Directory) { throw 'EXCEL_VBA_PATH: source must be a file.' }
    if (Test-Path -LiteralPath $working) {
        if ([CodexExcelVba.Files]::Identify($working).Key -ceq $sourceIdentity.Key) { throw 'EXCEL_VBA_SAME_FILE: source and working paths have the same physical file identity.' }
        if (-not $Resume) { throw 'EXCEL_VBA_WORK_EXISTS: existing working copy will not be overwritten. Review its work before explicit resume.' }
        if (-not $ReviewedExistingWork -or $ExpectedWorkingSHA256 -notmatch '^[a-fA-F0-9]{64}$') { throw 'EXCEL_VBA_REVIEW_REQUIRED: resume requires review confirmation and the reviewed working file SHA256.' }
    } elseif ($Resume) { throw 'EXCEL_VBA_RESUME_MISSING: there is no working copy to resume.' }
    $manifestPath = $working + '.excel-vba.json'
    if (-not $Resume -and (Test-Path -LiteralPath $manifestPath)) { throw 'EXCEL_VBA_MANIFEST_EXISTS: existing provenance will not be overwritten.' }
    $stream = $null
    $created = $false
    $manifestCreated = $false
    try {
        # Share.Read forbids writers and deletion while this lease is active.
        $stream = [IO.FileStream]::new($source, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
        $lockedIdentity = [CodexExcelVba.Files]::FromHandle($stream.SafeFileHandle)
        if ($lockedIdentity.Key -cne $sourceIdentity.Key) { throw 'EXCEL_VBA_SOURCE_CHANGED: source changed during acquisition.' }
        $sourceHash = Get-ExcelVbaStreamHash $stream
        if ($Resume) {
            $manifest = Get-Content -LiteralPath $manifestPath -Raw -ErrorAction Stop | ConvertFrom-Json
            if ($manifest.Schema -ne 1 -or $manifest.SourceSHA256 -cne $sourceHash -or
                -not [string]::Equals($manifest.SourcePath, $source, [StringComparison]::OrdinalIgnoreCase) -or
                -not [string]::Equals($manifest.WorkingPath, $working, [StringComparison]::OrdinalIgnoreCase)) {
                throw 'EXCEL_VBA_PROVENANCE: source or working path does not match the recorded origin.'
            }
            if ((Get-FileHash -LiteralPath $working -Algorithm SHA256).Hash -ine $ExpectedWorkingSHA256) { throw 'EXCEL_VBA_REVIEW_STALE: working copy differs from the reviewed hash.' }
        } else {
            # Native no-overwrite copy preserves named streams (including security metadata).
            [IO.File]::Copy($source, $working, $false)
            $created = $true
            if ((Get-FileHash -LiteralPath $working -Algorithm SHA256).Hash -cne $sourceHash) { throw 'EXCEL_VBA_COPY_FAILED: source and new copy differ.' }
            $manifest = [ordered]@{ Schema = 1; SourcePath = $source; SourceSHA256 = $sourceHash; WorkingPath = $working; CreatedUTC = [DateTime]::UtcNow.ToString('o') }
            $json = $manifest | ConvertTo-Json -Compress
            $manifestStream = [IO.FileStream]::new($manifestPath, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
            $manifestCreated = $true
            try { $bytes = [Text.Encoding]::UTF8.GetBytes($json); $manifestStream.Write($bytes, 0, $bytes.Length); $manifestStream.Flush($true) } finally { $manifestStream.Dispose() }
        }
        return [pscustomobject]@{
            SourcePath = $source; SourceIdentity = $lockedIdentity.Key; SourceSHA256 = $sourceHash; SourceStream = $stream
            WorkingPath = $working; ManifestPath = $manifestPath; Closed = $false; Resumed = [bool]$Resume
        }
    } catch {
        if ($null -ne $stream) { $stream.Dispose() }
        if ($manifestCreated) { Remove-Item -LiteralPath $manifestPath -ErrorAction Stop }
        if ($created) { Remove-Item -LiteralPath $working -ErrorAction Stop }
        throw
    }
}
function Close-ExcelVbaWorkingCopy {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$WorkingCopy)
    if ($WorkingCopy.Closed) { throw 'EXCEL_VBA_WORKING_COPY_CLOSED: lease already closed; no fresh integrity claim is available.' }
    try { return Assert-ExcelVbaSourceUnchanged $WorkingCopy }
    finally { $WorkingCopy.SourceStream.Dispose(); $WorkingCopy.Closed = $true }
}
function Assert-ExcelVbaEditTarget {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Session, [Parameter(Mandatory)]$WorkingCopy, [Parameter(Mandatory)]$Workbook)
    [void](Assert-ExcelVbaSourceUnchanged $WorkingCopy)
    Assert-ExcelVbaWorkbook $Session $Workbook
    $actual = [CodexExcelVba.Files]::Identify([string]$Workbook.FullName)
    $expected = [CodexExcelVba.Files]::Identify($WorkingCopy.WorkingPath)
    if ($actual.Key -ceq $WorkingCopy.SourceIdentity) { throw 'EXCEL_VBA_SOURCE_TARGET: modifying the original source is forbidden.' }
    if ($actual.Key -cne $expected.Key -or -not [string]::Equals($actual.Path, $WorkingCopy.WorkingPath, [StringComparison]::OrdinalIgnoreCase)) {
        throw 'EXCEL_VBA_UNEXPECTED_WORKBOOK: workbook does not match the bound working path and physical identity.'
    }
    if ($Workbook.ReadOnly) { throw 'EXCEL_VBA_READ_ONLY: working workbook is read-only.' }
}
function Assert-ExcelVbaWorksheetTarget {
    param($Session, $WorkingCopy, $Workbook, $Worksheet, [string]$ExpectedWorksheetName)
    Assert-ExcelVbaEditTarget $Session $WorkingCopy $Workbook
    Assert-ExcelVbaWorkbook $Session $Worksheet.Parent
    if (-not [string]::Equals([string]$Worksheet.Parent.FullName, [string]$Workbook.FullName, [StringComparison]::OrdinalIgnoreCase) -or
        -not [string]::Equals([string]$Worksheet.Name, $ExpectedWorksheetName, [StringComparison]::OrdinalIgnoreCase)) {
        throw 'EXCEL_VBA_UNEXPECTED_WORKSHEET: sheet owner or expected name differs.'
    }
}
function Test-ExcelVbaComIdentity {
    param($Left, $Right)
    $leftPointer = [Runtime.InteropServices.Marshal]::GetIUnknownForObject($Left)
    $rightPointer = [Runtime.InteropServices.Marshal]::GetIUnknownForObject($Right)
    try { return $leftPointer -eq $rightPointer }
    finally { [void][Runtime.InteropServices.Marshal]::Release($leftPointer); [void][Runtime.InteropServices.Marshal]::Release($rightPointer) }
}
function Assert-ExcelVbaModuleTarget {
    param($Session, $WorkingCopy, $Workbook, $Component, [string]$ExpectedModuleName)
    Assert-ExcelVbaEditTarget $Session $WorkingCopy $Workbook
    if (-not [string]::Equals([string]$Component.Name, $ExpectedModuleName, [StringComparison]::OrdinalIgnoreCase) -or [int]$Component.Type -ne 1) {
        throw 'EXCEL_VBA_UNEXPECTED_MODULE: expected standard module name or type differs.'
    }
    if (-not (Test-ExcelVbaComIdentity $Component.Collection.Parent $Workbook.VBProject)) { throw 'EXCEL_VBA_UNEXPECTED_MODULE: module belongs to another workbook project.' }
}
function New-ExcelVbaModule {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Session, [Parameter(Mandatory)]$WorkingCopy, [Parameter(Mandatory)]$Workbook,
        [Parameter(Mandatory)][ValidatePattern('^[A-Za-z][A-Za-z0-9_]*$')][string]$ModuleName,
        [Parameter(Mandatory)][string]$Source
    )
    Assert-ExcelVbaEditTarget $Session $WorkingCopy $Workbook
    $components = $Workbook.VBProject.VBComponents
    foreach ($existing in $components) { if ($existing.Name -ieq $ModuleName) { throw 'EXCEL_VBA_MODULE_EXISTS: use the guarded update after reviewing existing source.' } }
    $component = $components.Add(1)
    Register-ExcelVbaComObject $Session $component
    $component.Name = $ModuleName
    Set-ExcelVbaModuleSource -Session $Session -WorkingCopy $WorkingCopy -Workbook $Workbook -Component $component -ExpectedModuleName $ModuleName -Source $Source
    return [pscustomobject]@{ Component = $component }
}
function Set-ExcelVbaModuleSource {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Session, [Parameter(Mandatory)]$WorkingCopy, [Parameter(Mandatory)]$Workbook,
        [Parameter(Mandatory)]$Component, [Parameter(Mandatory)][string]$ExpectedModuleName, [Parameter(Mandatory)][string]$Source
    )
    Assert-ExcelVbaModuleTarget $Session $WorkingCopy $Workbook $Component $ExpectedModuleName
    $code = $Component.CodeModule
    Register-ExcelVbaComObject $Session $code
    if ($code.CountOfLines -gt 0) { $code.DeleteLines(1, $code.CountOfLines) }
    $code.AddFromString($Source)
    if ($code.Lines(1, $code.CountOfLines).Trim() -cne $Source.Replace("`r`n", "`n").Replace("`n", "`r`n").Trim()) { throw 'EXCEL_VBA_SOURCE_MISMATCH: inserted code differs.' }
}
function Set-ExcelVbaCell {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Session, [Parameter(Mandatory)]$WorkingCopy, [Parameter(Mandatory)]$Workbook,
        [Parameter(Mandatory)]$Worksheet, [Parameter(Mandatory)][string]$ExpectedWorksheetName,
        [Parameter(Mandatory)][string]$Address, [AllowNull()][Parameter(Mandatory)]$Value
    )
    Assert-ExcelVbaWorksheetTarget $Session $WorkingCopy $Workbook $Worksheet $ExpectedWorksheetName
    $Worksheet.Range($Address).Value2 = $Value
}
function Save-ExcelVbaWorkingCopy {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Session, [Parameter(Mandatory)]$WorkingCopy, [Parameter(Mandatory)]$Workbook)
    Assert-ExcelVbaEditTarget $Session $WorkingCopy $Workbook
    $Workbook.Save()
    Assert-ExcelVbaEditTarget $Session $WorkingCopy $Workbook
}
function Test-ExcelVbaAssertions {
    param([object[]]$Assertions, $Workbook, $ReturnValue)
    $checks = @()
    foreach ($assertion in $Assertions) {
        $name = [string]$assertion.Name
        try { $values = @(& $assertion.Test $Workbook $ReturnValue) }
        catch { throw ('EXCEL_VBA_VALIDATION_FAILED: ' + $name + ': ' + $_.Exception.Message) }
        if ($values.Count -ne 1 -or $values[0] -isnot [bool] -or -not $values[0]) { throw ('EXCEL_VBA_VALIDATION_FAILED: ' + $name + ' must return exactly one Boolean true.') }
        $checks += [pscustomobject]@{ Name = $name; Passed = $true }
    }
    return $checks
}
function Assert-ExcelVbaAssertionSpec {
    param([object[]]$Assertions)
    if ($null -eq $Assertions -or $Assertions.Count -eq 0) { throw 'EXCEL_VBA_ASSERTIONS_REQUIRED: at least one task-specific assertion is required.' }
    foreach ($assertion in $Assertions) {
        if ([string]::IsNullOrWhiteSpace([string]$assertion.Name) -or $assertion.Test -isnot [scriptblock]) {
            throw 'EXCEL_VBA_ASSERTIONS_REQUIRED: each assertion needs a Name and a Test script block.'
        }
    }
}

