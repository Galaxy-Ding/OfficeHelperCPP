param(
    [ValidateSet('Debug', 'Release', 'RelWithDebInfo', 'MinSizeRel')]
    [string]$Config = 'Debug',

    # Optional: full path to OfficeHelperCppTest_OfficeDocumentApi.exe
    [string]$ExePath = ''
)

$ErrorActionPreference = 'Stop'

function Resolve-RepoRoot {
    $root = Resolve-Path (Join-Path $PSScriptRoot '..')
    return $root.Path
}

$repoRoot = Resolve-RepoRoot

if ([string]::IsNullOrWhiteSpace($ExePath)) {
    $ExePath = Join-Path $repoRoot "OfficeHelperCpp\\build_codex_excel_word\\bin\\$Config\\OfficeHelperCppTest_OfficeDocumentApi.exe"
}

if (-not (Test-Path -LiteralPath $ExePath)) {
    throw "Test exe not found: $ExePath"
}

$dllDir = Join-Path $repoRoot 'OfficeHelperCpp\\vcpkg_installed\\x64-windows\\bin'
if (Test-Path -LiteralPath $dllDir) {
    $env:PATH = "$dllDir;$env:PATH"
} else {
    Write-Warning "vcpkg runtime dll dir not found: $dllDir (tests may fail to start)"
}

Write-Host "[RUN] OfficeDocumentApi tests"
Write-Host "      $ExePath"

& $ExePath
exit [int]$LASTEXITCODE

