param(
    [string]$ExePath = '',
    [string]$InputPptx = '',
    [string]$BaselineJson = '',
    [string]$OutDir = '',
    [string]$TitleYaml = '',
    [string]$TitleVersion = 'default',
    [int]$TitleFallback = 1,
    [int]$TitleDiagnostics = 0,
    [int]$StrictSchema = 1,
    [int]$StrictValues = 1,
    [int]$FailOnCompareMismatch = 0
)

$ErrorActionPreference = 'Stop'

function Resolve-RepoRoot {
    $root = Resolve-Path (Join-Path $PSScriptRoot '..')
    return $root.Path
}

function Resolve-DefaultExe([string]$repoRoot) {
    $candidates = @(
        (Join-Path $repoRoot 'OfficeHelperCpp\out\build\codex-vs2022\bin\Release\OfficeHelperCppDemo.exe'),
        (Join-Path $repoRoot 'OfficeHelperCpp\out\build\x64-Release\bin\Release\OfficeHelperCppDemo.exe'),
        (Join-Path $repoRoot 'OfficeHelperCpp\build_vs2022\bin\Release\OfficeHelperCppDemo.exe'),
        (Join-Path $repoRoot 'OfficeHelperCpp\build\bin\Release\OfficeHelperCppDemo.exe')
    )
    foreach ($p in $candidates) {
        if (Test-Path -LiteralPath $p) { return $p }
    }
    $outBuild = Join-Path $repoRoot 'OfficeHelperCpp\out\build'
    if (Test-Path -LiteralPath $outBuild) {
        $found = Get-ChildItem -LiteralPath $outBuild -Recurse -File -Filter 'OfficeHelperCppDemo.exe' -ErrorAction SilentlyContinue |
            Where-Object { $_.FullName -like '*\bin\Release\OfficeHelperCppDemo.exe' } |
            Select-Object -First 1
        if ($found) { return $found.FullName }
    }
    throw "OfficeHelperCppDemo.exe not found. Checked: $($candidates -join '; ')"
}

function Resolve-DefaultInput([string]$repoRoot) {
    $root = Join-Path $repoRoot 'test_ppt\all'
    $prefer = Get-ChildItem -Path $root -Recurse -File -Filter *.pptx |
        Where-Object { $_.Name -like '*14EN08*' } |
        Select-Object -First 1
    if ($prefer) { return $prefer.FullName }
    $fallback = Get-ChildItem -Path $root -Recurse -File -Filter *.pptx | Select-Object -First 1
    if ($fallback) { return $fallback.FullName }
    throw "No pptx file found under $root"
}

function Resolve-DefaultBaseline([string]$repoRoot) {
    $root = Join-Path $repoRoot 'test_ppt\all'
    $prefer = Get-ChildItem -Path $root -Recurse -File -Filter *.json |
        Where-Object { $_.Name -like '*14EN08*' -and $_.Name -like '*.debug.json' } |
        Select-Object -First 1
    if ($prefer) { return $prefer.FullName }
    $fallback = Get-ChildItem -Path $root -Recurse -File -Filter *.json |
        Where-Object { $_.Name -like '*.debug.json' } |
        Select-Object -First 1
    if ($fallback) { return $fallback.FullName }
    return ''
}

function Invoke-CommandOrThrow([string]$name, [string]$exe, [string[]]$cliArgs) {
    Write-Host "[RUN] $name"
    Write-Host "      $exe $($cliArgs -join ' ')"
    & $exe @cliArgs
    if ($LASTEXITCODE -ne 0) {
        throw "$name failed with exit code $LASTEXITCODE"
    }
}

function Invoke-Compare([string]$exe, [string]$generated, [string]$baseline, [string]$outDiff, [int]$strictSchema, [int]$strictValues) {
    $cliArgs = @(
        '--mode', 'compare',
        '--input', $generated,
        '--baseline', $baseline,
        '--output', $outDiff,
        '--strict-schema', [string]$strictSchema,
        '--strict-values', [string]$strictValues
    )
    Write-Host "[RUN] compare"
    Write-Host "      $exe $($cliArgs -join ' ')"
    $null = & $exe @cliArgs
    return [int]$LASTEXITCODE
}

$repoRoot = Resolve-RepoRoot
if ([string]::IsNullOrWhiteSpace($ExePath)) {
    $ExePath = Resolve-DefaultExe $repoRoot
}
if ([string]::IsNullOrWhiteSpace($InputPptx)) {
    $InputPptx = Resolve-DefaultInput $repoRoot
}
if ([string]::IsNullOrWhiteSpace($BaselineJson)) {
    $BaselineJson = Resolve-DefaultBaseline $repoRoot
}
if ([string]::IsNullOrWhiteSpace($TitleYaml)) {
    $TitleYaml = Join-Path $repoRoot 'OfficeHelperCpp\config\title_positions_new.yaml'
}
if ([string]::IsNullOrWhiteSpace($OutDir)) {
    $OutDir = Join-Path (Split-Path -Parent $InputPptx) '_submit4_verify'
}

if (-not (Test-Path -LiteralPath $ExePath)) {
    throw "ExePath not found: $ExePath"
}
if (-not (Test-Path -LiteralPath $InputPptx)) {
    throw "InputPptx not found: $InputPptx"
}
if (-not (Test-Path -LiteralPath $TitleYaml)) {
    throw "TitleYaml not found: $TitleYaml"
}

New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

$baseName = [System.IO.Path]::GetFileNameWithoutExtension($InputPptx)
$canonicalOut = Join-Path $OutDir "${baseName}_canonical.json"
$legacyOut = Join-Path $OutDir "${baseName}_legacy.json"
$canonicalCompatOut = Join-Path $OutDir "${baseName}_canonical_compat.json"
$diffOut = Join-Path $OutDir "${baseName}_legacy_vs_baseline_diff.json"
$summaryOut = Join-Path $OutDir "${baseName}_submit4_summary.json"

# Work around Windows command-line encoding issues by using ASCII temp paths.
$tmpAsciiDir = Join-Path $OutDir '_tmp_ascii'
New-Item -ItemType Directory -Force -Path $tmpAsciiDir | Out-Null
$tmpPpt = Join-Path $tmpAsciiDir 'input_submit4_sample.pptx'
$tmpBaseline = Join-Path $tmpAsciiDir 'baseline.debug.json'
$tmpCanonical = Join-Path $tmpAsciiDir 'canonical.json'
$tmpLegacy = Join-Path $tmpAsciiDir 'legacy.json'
$tmpCanonicalCompat = Join-Path $tmpAsciiDir 'canonical_compat.json'
$tmpDiff = Join-Path $tmpAsciiDir 'legacy_vs_baseline_diff.json'
$tmpSummary = Join-Path $tmpAsciiDir 'submit4_summary.json'
Copy-Item -LiteralPath $InputPptx -Destination $tmpPpt -Force
if (-not [string]::IsNullOrWhiteSpace($BaselineJson) -and (Test-Path -LiteralPath $BaselineJson)) {
    Copy-Item -LiteralPath $BaselineJson -Destination $tmpBaseline -Force
}

Invoke-CommandOrThrow 'extract(canonical)' $ExePath @(
    '--mode', 'extract',
    '--input', $tmpPpt,
    '--output', $tmpCanonical
)

Invoke-CommandOrThrow 'extract-legacy' $ExePath @(
    '--mode', 'extract-legacy',
    '--input', $tmpPpt,
    '--output', $tmpLegacy,
    '--title-yaml', $TitleYaml,
    '--title-version', $TitleVersion,
    '--title-fallback', [string]$TitleFallback,
    '--title-diagnostics', [string]$TitleDiagnostics
)

Invoke-CommandOrThrow 'extract-canonical-compat' $ExePath @(
    '--mode', 'extract-canonical-compat',
    '--input', $tmpPpt,
    '--output', $tmpCanonicalCompat,
    '--title-yaml', $TitleYaml,
    '--title-version', $TitleVersion,
    '--title-fallback', [string]$TitleFallback,
    '--title-diagnostics', [string]$TitleDiagnostics
)

$compareExitCode = $null
if (Test-Path -LiteralPath $tmpBaseline) {
    $compareExitCode = Invoke-Compare $ExePath $tmpLegacy $tmpBaseline $tmpDiff $StrictSchema $StrictValues
} else {
    Write-Host '[WARN] baseline debug json not found, skip compare step.'
}

$pyCode = @'
import json
import os
import sys

canonical_path = sys.argv[1]
legacy_path = sys.argv[2]
canonical_compat_path = sys.argv[3]
baseline_path = sys.argv[4] if len(sys.argv) > 4 else ""
summary_path = sys.argv[5]
compare_exit = int(sys.argv[6]) if len(sys.argv) > 6 and sys.argv[6] else -999

def load_json(path):
    with open(path, "r", encoding="utf-8-sig") as f:
        return json.load(f)

def normalize(obj):
    if isinstance(obj, dict):
        return {k: normalize(v) for k, v in sorted(obj.items())}
    if isinstance(obj, list):
        return [normalize(v) for v in obj]
    return obj

def metrics(lhs, rhs):
    out = {
        "title_exact": 0,
        "sub_title_exact": 0,
        "second_title_exact": 0,
        "title_empty_reg": 0,
        "sub_title_empty_reg": 0,
        "second_title_empty_reg": 0,
        "slide_compared": 0
    }
    n = min(len(lhs), len(rhs))
    out["slide_compared"] = n
    for i in range(n):
        l = lhs[i]
        r = rhs[i]
        if (l.get("title") or "") == (r.get("title") or ""):
            out["title_exact"] += 1
        if (l.get("sub_title") or "") == (r.get("sub_title") or ""):
            out["sub_title_exact"] += 1
        if (l.get("second_title") or "") == (r.get("second_title") or ""):
            out["second_title_exact"] += 1
        if (r.get("title") or "") and not (l.get("title") or ""):
            out["title_empty_reg"] += 1
        if (r.get("sub_title") or "") and not (l.get("sub_title") or ""):
            out["sub_title_empty_reg"] += 1
        if (r.get("second_title") or "") and not (l.get("second_title") or ""):
            out["second_title_empty_reg"] += 1
    return out

canonical = load_json(canonical_path)
legacy = load_json(legacy_path)
canon_compat = load_json(canonical_compat_path)

canon_compat_wo = {k: v for k, v in canon_compat.items() if k != "compat_view"}
compat_view = canon_compat.get("compat_view", {})
compat_content = compat_view.get("content_slides", [])
legacy_content = legacy.get("content_slides", [])

summary = {
    "paths": {
        "canonical": canonical_path,
        "legacy": legacy_path,
        "canonical_compat": canonical_compat_path,
        "baseline": baseline_path if baseline_path else None
    },
    "checks": {
        "extract_keys": sorted(canonical.keys()),
        "canonical_compat_keys": sorted(canon_compat.keys()),
        "semantic_equal_strip_compat_view": normalize(canonical) == normalize(canon_compat_wo),
        "compat_view_content_count": len(compat_content),
        "compat_view_master_count": len(compat_view.get("master_slides", []))
    },
    "metrics_vs_generated_legacy": metrics(compat_content, legacy_content),
    "metrics_vs_old_debug": None,
    "compare_exit_code": compare_exit
}

if baseline_path and os.path.exists(baseline_path):
    old = load_json(baseline_path)
    old_content = old.get("content_slides", [])
    summary["metrics_vs_old_debug"] = metrics(compat_content, old_content)

with open(summary_path, "w", encoding="utf-8") as f:
    json.dump(summary, f, ensure_ascii=False, indent=2)

print("semantic_equal_strip_compat_view=", summary["checks"]["semantic_equal_strip_compat_view"])
print("compat_view_content_count=", summary["checks"]["compat_view_content_count"])
print("metrics_vs_generated_legacy=", summary["metrics_vs_generated_legacy"])
if summary["metrics_vs_old_debug"] is not None:
    print("metrics_vs_old_debug=", summary["metrics_vs_old_debug"])
'@

$baselineArg = if (Test-Path -LiteralPath $tmpBaseline) { $tmpBaseline } else { '' }
$compareArg = if ($null -eq $compareExitCode) { '' } else { [string]$compareExitCode }
@($pyCode) | python - $tmpCanonical $tmpLegacy $tmpCanonicalCompat $baselineArg $tmpSummary $compareArg
if ($LASTEXITCODE -ne 0) {
    throw "Python summary step failed."
}

$summaryObj = Get-Content -LiteralPath $tmpSummary -Raw -Encoding UTF8 | ConvertFrom-Json
if (-not $summaryObj.checks.semantic_equal_strip_compat_view) {
    throw "Strict check failed: canonical != (canonical-compat without compat_view)"
}

if ($null -ne $compareExitCode -and $compareExitCode -eq 1) {
    throw "Compare command failed with exit code 1."
}

if ($FailOnCompareMismatch -eq 1 -and $null -ne $compareExitCode -and $compareExitCode -ne 0) {
    throw "Compare mismatch detected (exit code $compareExitCode) and FailOnCompareMismatch=1."
}

Copy-Item -LiteralPath $tmpCanonical -Destination $canonicalOut -Force
Copy-Item -LiteralPath $tmpLegacy -Destination $legacyOut -Force
Copy-Item -LiteralPath $tmpCanonicalCompat -Destination $canonicalCompatOut -Force
if (Test-Path -LiteralPath $tmpDiff) {
    Copy-Item -LiteralPath $tmpDiff -Destination $diffOut -Force
}

$summaryObj.paths.canonical = $canonicalOut
$summaryObj.paths.legacy = $legacyOut
$summaryObj.paths.canonical_compat = $canonicalCompatOut
$summaryObj.paths.baseline = if ([string]::IsNullOrWhiteSpace($BaselineJson)) { $null } else { $BaselineJson }
$summaryObj | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $summaryOut -Encoding UTF8

Write-Host ''
Write-Host '[DONE] Submit4 regression completed'
Write-Host "summary=$summaryOut"
Write-Host "canonical=$canonicalOut"
Write-Host "legacy=$legacyOut"
Write-Host "canonical_compat=$canonicalCompatOut"
if (Test-Path -LiteralPath $diffOut) {
    Write-Host "legacy_vs_baseline_diff=$diffOut"
}
