param(
    [ValidateSet('Release', 'Debug', 'RelWithDebInfo', 'MinSizeRel')]
    [string]$Config = 'Release',

    # Optional: full path to OfficeHelperCppDemo.exe
    [string]$DemoExePath = '',

    # Output directory for generated JSON files
    [string]$OutputDir = '',

    # Excel semantic options (OfficeHelperCppDemo flags)
    [ValidateSet('skeleton', 'semantic_l1', 'semantic_l2', 'semantic_l3', 'semantic_l4', 'semantic_l5')]
    [string]$Profile = 'skeleton',

    # Repeatable: e.g. 'Sheet1!A1:C30'
    [string[]]$IncludeRanges = @(),

    # Repeatable: sheet names from workbook.xml, e.g. 'Sheet1'
    [string[]]$IncludeSheets = @(),

    [bool]$ResolveSharedStrings = $true,

    [bool]$IncludeStyleTable = $false,

    [int]$MaxCellsPerSheet = 200000,

    # Optional: input XLSX file list (relative to repo root or absolute).
    # If empty, defaults to the 5 files referenced in docs/excelS7.
    [string[]]$InputFiles = @()
)

$ErrorActionPreference = 'Stop'

function Resolve-RepoRoot {
    $root = Resolve-Path (Join-Path $PSScriptRoot '..')
    return $root.Path
}

function Resolve-DemoExe([string]$repoRoot, [string]$config) {
    $candidates = @(
        (Join-Path $repoRoot "OfficeHelperCpp\\out\\build\\codex-vs2022\\bin\\$config\\OfficeHelperCppDemo.exe"),
        (Join-Path $repoRoot "OfficeHelperCpp\\build_codex_excel_word\\bin\\$config\\OfficeHelperCppDemo.exe"),
        (Join-Path $repoRoot "OfficeHelperCpp\\build_vs2022\\bin\\$config\\OfficeHelperCppDemo.exe"),
        (Join-Path $repoRoot "OfficeHelperCpp\\build\\bin\\$config\\OfficeHelperCppDemo.exe")
    )
    foreach ($p in $candidates) {
        if (Test-Path -LiteralPath $p) { return $p }
    }

    $outBuild = Join-Path $repoRoot 'OfficeHelperCpp\\out\\build'
    if (Test-Path -LiteralPath $outBuild) {
        $found = Get-ChildItem -LiteralPath $outBuild -Recurse -File -Filter 'OfficeHelperCppDemo.exe' -ErrorAction SilentlyContinue |
            Where-Object { $_.FullName -like "*\\bin\\$config\\OfficeHelperCppDemo.exe" } |
            Select-Object -First 1
        if ($found) { return $found.FullName }
    }

    throw "OfficeHelperCppDemo.exe not found (config=$config). Set -DemoExePath explicitly."
}

$repoRoot = Resolve-RepoRoot

if ([string]::IsNullOrWhiteSpace($DemoExePath)) {
    $DemoExePath = Resolve-DemoExe $repoRoot $Config
}

if (-not (Test-Path -LiteralPath $DemoExePath)) {
    throw "Demo exe not found: $DemoExePath"
}

$dllDir = Join-Path $repoRoot 'OfficeHelperCpp\\vcpkg_installed\\x64-windows\\bin'
if (Test-Path -LiteralPath $dllDir) {
    $env:PATH = "$dllDir;$env:PATH"
} else {
    Write-Warning "vcpkg runtime dll dir not found: $dllDir (demo may fail to start)"
}

if ([string]::IsNullOrWhiteSpace($OutputDir)) {
    $OutputDir = Join-Path $repoRoot 'test_excel\\out_json'
}

New-Item -ItemType Directory -Force -Path $OutputDir | Out-Null

if ($InputFiles.Count -eq 0) {
    # Default discovery: pick XLSX files under test_excel that already have a sibling JSON file
    # (same basename). This avoids hardcoding non-ASCII paths in this script (Windows PowerShell 5.1
    # encoding pitfalls) and matches the S7 sample set in test_excel.
    $testExcelDir = Join-Path $repoRoot 'test_excel'
    $InputFiles = Get-ChildItem -LiteralPath $testExcelDir -File -Filter '*.xlsx' |
        Where-Object { Test-Path -LiteralPath ([System.IO.Path]::ChangeExtension($_.FullName, '.json')) } |
        Sort-Object Name |
        ForEach-Object { $_.FullName }

    if ($InputFiles.Count -eq 0) {
        throw "No default XLSX inputs found under $testExcelDir (expected XLSX files with sibling .json)."
    }
}

# Workaround: OfficeHelperCppDemo uses narrow argv (char**). Non-ASCII paths can break on some Windows
# setups, so we copy inputs to an ASCII-only temp directory before invoking the demo.
$tmpDir = Join-Path $repoRoot 'test_excel\\_tmp_ascii'
New-Item -ItemType Directory -Force -Path $tmpDir | Out-Null

Write-Host "[EXPORT] OfficeHelperCppDemo"
Write-Host "         $DemoExePath"
Write-Host "[OUTDIR] $OutputDir"
Write-Host "[TMPDIR] $tmpDir"
Write-Host "[OPTS ] profile=$Profile include_ranges=$($IncludeRanges.Count) include_sheets=$($IncludeSheets.Count) max_cells_per_sheet=$MaxCellsPerSheet"

$index = 0
foreach ($raw in $InputFiles) {
    $index++
    $srcPath = $raw
    if (-not [System.IO.Path]::IsPathRooted($srcPath)) {
        $srcPath = Join-Path $repoRoot $srcPath
    }
    $srcPath = (Resolve-Path -LiteralPath $srcPath).Path

    $asciiXlsx = Join-Path $tmpDir ("ex{0:D3}.xlsx" -f $index)
    Copy-Item -LiteralPath $srcPath -Destination $asciiXlsx -Force

    $asciiJson = [System.IO.Path]::ChangeExtension($asciiXlsx, '.json')
    if (Test-Path -LiteralPath $asciiJson) {
        Remove-Item -LiteralPath $asciiJson -Force
    }

    Write-Host "[RUN] $srcPath"
    $args = @(
        '--mode', 'extract-excel',
        '--input', $asciiXlsx,
        '--output', $asciiJson,
        '--profile', $Profile,
        '--resolve-shared-strings', ($(if ($ResolveSharedStrings) { '1' } else { '0' })),
        '--include-style-table', ($(if ($IncludeStyleTable) { '1' } else { '0' })),
        '--max-cells-per-sheet', "$MaxCellsPerSheet"
    )
    foreach ($s in $IncludeSheets) { $args += @('--include-sheet', $s) }
    foreach ($r in $IncludeRanges) { $args += @('--include-range', $r) }

    & $DemoExePath @args
    if ($LASTEXITCODE -ne 0) {
        throw "Extract failed (exit=$LASTEXITCODE): $srcPath"
    }

    $dstJsonName = [System.IO.Path]::GetFileNameWithoutExtension($srcPath) + '.json'
    $dstJson = Join-Path $OutputDir $dstJsonName
    Copy-Item -LiteralPath $asciiJson -Destination $dstJson -Force

    $size = (Get-Item -LiteralPath $dstJson).Length
    Write-Host ("[OK ] {0} ({1} bytes)" -f $dstJsonName, $size)
}

Write-Host "[DONE]"
