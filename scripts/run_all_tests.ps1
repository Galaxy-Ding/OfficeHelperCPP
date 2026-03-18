param(
    [ValidateSet('Debug', 'Release', 'RelWithDebInfo', 'MinSizeRel')]
    [string]$Config = 'Debug',

    # CMake build folder under OfficeHelperCpp/ (default: auto-detect common out/build/* folders)
    [string]$BuildDir = '',

    # Where to write report + logs (default: docs/all-test)
    [string]$ReportRoot = '',

    # If set, build before running tests (cmake --build)
    [switch]$Build,

    # Kill a hung test process after this many seconds.
    [int]$TimeoutSec = 900
)

$ErrorActionPreference = 'Stop'

function Resolve-RepoRoot {
    $root = Resolve-Path (Join-Path $PSScriptRoot '..')
    return $root.Path
}

function Resolve-DefaultBuildDir([string]$repoRoot) {
    $candidates = @(
        (Join-Path $repoRoot 'OfficeHelperCpp\\out\\build\\codex-vs2022'),
        (Join-Path $repoRoot 'OfficeHelperCpp\\out\\build\\x64-Release'),
        (Join-Path $repoRoot 'OfficeHelperCpp\\build_codex'),
        (Join-Path $repoRoot 'OfficeHelperCpp\\build')
    )
    foreach ($p in $candidates) {
        if (Test-Path -LiteralPath (Join-Path $p 'CMakeCache.txt')) { return $p }
    }
    foreach ($p in $candidates) {
        if (Test-Path -LiteralPath $p) { return $p }
    }
    return $candidates[0]
}

function Ensure-Dir([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path)) {
        New-Item -ItemType Directory -Path $Path | Out-Null
    }
}

function Tail-Lines([string]$Path, [int]$Count) {
    if (-not (Test-Path -LiteralPath $Path)) { return @() }
    try { return Get-Content -LiteralPath $Path -Tail $Count -ErrorAction Stop } catch { return @() }
}

function Guess-FailedCaseId([string[]]$Lines) {
    # Prefer explicit case ids like [EX-UT-L1-001] / [PP-RT-001]
    for ($i = $Lines.Count - 1; $i -ge 0; $i--) {
        $m = [regex]::Match($Lines[$i], '\[((?:EX|WD|PP|API|UTIL)[A-Z0-9-]+)\]')
        if ($m.Success) { return $m.Groups[1].Value }
    }
    # Fall back to last section header.
    for ($i = $Lines.Count - 1; $i -ge 0; $i--) {
        $m = [regex]::Match($Lines[$i], '^\s*===\s*(.+?)\s*===\s*$')
        if ($m.Success) { return $m.Groups[1].Value }
    }
    return ''
}

$repoRoot = Resolve-RepoRoot

if ([string]::IsNullOrWhiteSpace($BuildDir)) {
    $BuildDir = Resolve-DefaultBuildDir $repoRoot
}
if ([string]::IsNullOrWhiteSpace($ReportRoot)) {
    $ReportRoot = Join-Path $repoRoot 'docs\all-test'
}

$binDir = Join-Path $BuildDir ("bin\{0}" -f $Config)
Ensure-Dir $ReportRoot

if ($Build) {
    if (-not (Test-Path -LiteralPath (Join-Path $BuildDir 'CMakeCache.txt'))) {
        Write-Host "[CMAKE] configure: $BuildDir"
        & cmake -S (Join-Path $repoRoot 'OfficeHelperCpp') -B $BuildDir -DBUILD_TESTS=ON | Out-Host
        if ($LASTEXITCODE -ne 0) { throw "cmake configure failed ($LASTEXITCODE)" }
    }

    Write-Host "[CMAKE] build: $BuildDir ($Config)"
    & cmake --build $BuildDir --config $Config | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "cmake build failed ($LASTEXITCODE)" }
}

if (-not (Test-Path -LiteralPath $binDir)) {
    throw "Bin dir not found: $binDir (try -Build)"
}

# Make vcpkg runtime DLLs discoverable even if post-build copy didn't happen for some targets.
# Debug builds typically depend on DLLs from vcpkg's debug/bin.
$dllDirs = @()
$dllReleaseDir = Join-Path $repoRoot 'OfficeHelperCpp\vcpkg_installed\x64-windows\bin'
$dllDebugDir = Join-Path $repoRoot 'OfficeHelperCpp\vcpkg_installed\x64-windows\debug\bin'
if ($Config -eq 'Debug' -and (Test-Path -LiteralPath $dllDebugDir)) {
    $dllDirs += $dllDebugDir
}
if (Test-Path -LiteralPath $dllReleaseDir) {
    $dllDirs += $dllReleaseDir
}
if ($dllDirs.Count -gt 0) {
    $env:PATH = (($dllDirs -join ';') + ';' + $env:PATH)
}

$timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$logsDir = Join-Path $ReportRoot ("test-logs\{0}" -f $timestamp)
Ensure-Dir $logsDir

$exeNames = @(
    'OfficeHelperCppTest_Main.exe',
    'OfficeHelperCppTest_UnitConverter.exe',
    'OfficeHelperCppTest_ColorHelper.exe',
    'OfficeHelperCppTest_ColorInfo.exe',
    'OfficeHelperCppTest_Logger.exe',
    'OfficeHelperCppTest_Base64.exe',
    'OfficeHelperCppTest_Sha256.exe',
    'OfficeHelperCppTest_ZipArchive.exe',
    'OfficeHelperCppTest_LineCoordinates.exe',
    'OfficeHelperCppTest_FontResolver.exe',
    'OfficeHelperCppTest_CliFunctional.exe',
    'OfficeHelperCppTest_CompatibilitySamples.exe',
    'OfficeHelperCppTest_PerformanceSmoke.exe',

    'OfficeHelperCppTest_ExcelJsonRead.exe',
    'OfficeHelperCppTest_ExcelJsonV0Roundtrip.exe',
    'OfficeHelperCppTest_ExcelJsonV0SidecarRoundtrip.exe',
    'OfficeHelperCppTest_ExcelWriterM4Ops.exe',
    'OfficeHelperCppTest_ExcelL1Allowlist.exe',
    'OfficeHelperCppTest_ExcelJsonIntegration.exe',

    'OfficeHelperCppTest_WordRoundTrip.exe',
    'OfficeHelperCppTest_SecurityGuards.exe',
    'OfficeHelperCppTest_OfficeDocumentApi.exe',

    'OfficeHelperCppTest_PptxRoundTrip.exe',
    'OfficeHelperCppIntegrationTests.exe'
)

$categoryByExe = @{
    'OfficeHelperCppTest_WordRoundTrip.exe' = 'FormatConversion/Word'
    'OfficeHelperCppTest_ExcelJsonRead.exe' = 'FormatConversion/Excel'
    'OfficeHelperCppTest_ExcelJsonV0Roundtrip.exe' = 'FormatConversion/Excel'
    'OfficeHelperCppTest_ExcelJsonV0SidecarRoundtrip.exe' = 'FormatConversion/Excel'
    'OfficeHelperCppTest_PptxRoundTrip.exe' = 'FormatConversion/PPTX'
    'OfficeHelperCppTest_OfficeDocumentApi.exe' = 'API/CRUD'
    'OfficeHelperCppTest_ExcelWriterM4Ops.exe' = 'API/CRUD'
    'OfficeHelperCppIntegrationTests.exe' = 'Integration'
    'OfficeHelperCppTest_ExcelJsonIntegration.exe' = 'Integration'
    'OfficeHelperCppTest_FontResolver.exe' = 'Integration'
    'OfficeHelperCppTest_CliFunctional.exe' = 'Functional/CLI'
    'OfficeHelperCppTest_CompatibilitySamples.exe' = 'Integration'
    'OfficeHelperCppTest_PerformanceSmoke.exe' = 'Performance'
    'OfficeHelperCppTest_SecurityGuards.exe' = 'Security'
}

$results = @()
$suiteStart = Get-Date

foreach ($exeName in $exeNames) {
    $exePath = Join-Path $binDir $exeName
    $category =
        if ($categoryByExe.ContainsKey($exeName)) { $categoryByExe[$exeName] }
        else { 'Unit/Utils' }
    if (-not (Test-Path -LiteralPath $exePath)) {
        $results += [pscustomobject]@{
            name = $exeName
            path = $exePath
            category = $category
            status = 'SKIPPED_MISSING_EXE'
            exitCode = $null
            durationSec = 0.0
            outFile = $null
            errFile = $null
            failureId = ''
        }
        continue
    }

    $outFile = Join-Path $logsDir ($exeName + '.out.txt')
    $errFile = Join-Path $logsDir ($exeName + '.err.txt')

    Write-Host "[RUN] $exeName"
    $t0 = Get-Date

    # NOTE: On Windows PowerShell 5.1, Start-Process without -Wait may return a Process
    # object whose ExitCode property cannot be reliably read. Use -Wait for correctness.
    # (TimeoutSec is kept for future improvement; current implementation is synchronous.)
    $p = Start-Process -FilePath $exePath `
        -WorkingDirectory $repoRoot `
        -NoNewWindow `
        -PassThru `
        -Wait `
        -RedirectStandardOutput $outFile `
        -RedirectStandardError $errFile

    $exited = $true

    $t1 = Get-Date
    $dur = ($t1 - $t0).TotalSeconds

    $exitCode = $null
    try { $exitCode = $p.ExitCode } catch { $exitCode = $null }

    $tail = @()
    $tail += Tail-Lines $outFile 80
    $tail += Tail-Lines $errFile 80
    $failureId = Guess-FailedCaseId $tail

    $status =
        if ($exitCode -eq 0) { 'PASS' }
        else { 'FAIL' }

    $results += [pscustomobject]@{
        name = $exeName
        path = $exePath
        category = $category
        status = $status
        exitCode = $exitCode
        durationSec = [math]::Round($dur, 3)
        outFile = $outFile
        errFile = $errFile
        failureId = $failureId
    }
}

$suiteEnd = Get-Date
$suiteDur = [math]::Round(($suiteEnd - $suiteStart).TotalSeconds, 3)

$total = @($results).Count
$passed = @($results | Where-Object { $_.status -eq 'PASS' }).Count
$failed = @($results | Where-Object { $_.status -eq 'FAIL' -or $_.status -eq 'TIMEOUT' }).Count
$skipped = @($results | Where-Object { $_.status -like 'SKIPPED_*' }).Count
$passRate = if ($total - $skipped -gt 0) { [math]::Round(100.0 * $passed / ($total - $skipped), 2) } else { 0.0 }

$reportPath = Join-Path $ReportRoot ("test-report-{0}.md" -f $timestamp)

$lines = New-Object System.Collections.Generic.List[string]
$lines.Add("# OfficeHelperCpp Test Report ($timestamp)")
$lines.Add("")
$lines.Add("Generated at: $($suiteEnd.ToString('yyyy-MM-dd HH:mm:ss zzz'))")
$lines.Add("")
$lines.Add("## Overview")
$lines.Add("")
$lines.Add("| Metric | Value |")
$lines.Add("|---|---:|")
$lines.Add("| Total executables | $total |")
$lines.Add("| Passed | $passed |")
$lines.Add("| Failed | $failed |")
$lines.Add("| Skipped | $skipped |")
$lines.Add("| Pass rate (excluding skipped) | $passRate% |")
$lines.Add("| Duration (sec) | $suiteDur |")
$lines.Add("")

$lines.Add("## By Category")
$lines.Add("")
$byCat = $results | Group-Object category | Sort-Object Name
$lines.Add("| Category | Total | Pass | Fail | Skipped |")
$lines.Add("|---|---:|---:|---:|---:|")
foreach ($g in $byCat) {
    $t = $g.Count
    $p = @($g.Group | Where-Object { $_.status -eq 'PASS' }).Count
    $f = @($g.Group | Where-Object { $_.status -eq 'FAIL' -or $_.status -eq 'TIMEOUT' }).Count
    $s = @($g.Group | Where-Object { $_.status -like 'SKIPPED_*' }).Count
    $lines.Add("| $($g.Name) | $t | $p | $f | $s |")
}
$lines.Add("")

$failures = @($results | Where-Object { $_.status -eq 'FAIL' -or $_.status -eq 'TIMEOUT' })
if ($failures.Count -gt 0) {
    $lines.Add("## Failures")
    $lines.Add("")
    foreach ($r in $failures) {
        $lines.Add("### $($r.name)")
        $lines.Add("")
        $lines.Add("- Category: $($r.category)")
        $lines.Add("- Status: $($r.status)")
        $lines.Add("- Exit code: $($r.exitCode)")
        $lines.Add("- Duration (sec): $($r.durationSec)")
        if (-not [string]::IsNullOrWhiteSpace($r.failureId)) {
            $lines.Add("- Suspected case id: $($r.failureId)")
        }
        $lines.Add("- Stdout log: test-logs/$timestamp/$($r.name).out.txt")
        $lines.Add("- Stderr log: test-logs/$timestamp/$($r.name).err.txt")
        $lines.Add("")
        $lines.Add("Last output lines (tail):")
        $lines.Add("")
        $lines.Add('```text')
        foreach ($l in (Tail-Lines $r.outFile 30)) { $lines.Add($l) }
        foreach ($l in (Tail-Lines $r.errFile 30)) { $lines.Add($l) }
        $lines.Add('```')
        $lines.Add("")
    }
} else {
    $lines.Add("## Failures")
    $lines.Add("")
    $lines.Add("None.")
    $lines.Add("")
}

$lines.Add("## All Results")
$lines.Add("")
$lines.Add("| Executable | Category | Status | Exit | Sec |")
$lines.Add("|---|---|---|---:|---:|")
foreach ($r in $results) {
    $exit = if ($null -eq $r.exitCode) { "" } else { $r.exitCode }
    $lines.Add("| $($r.name) | $($r.category) | $($r.status) | $exit | $($r.durationSec) |")
}
$lines.Add("")
$lines.Add("Logs folder: test-logs/$timestamp/")
$lines.Add("")

Set-Content -LiteralPath $reportPath -Value $lines -Encoding UTF8

Write-Host ""
Write-Host "[REPORT] $reportPath"
Write-Host "[LOGS]   $logsDir"

# Non-zero exit if anything failed or timed out.
if ($failed -gt 0) { exit 1 }
exit 0
