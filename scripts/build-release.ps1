param(
    [string]$Version,
    [string]$Configuration = "release"
)

$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Parent $PSScriptRoot
$isccCandidates = @(
    "C:\Program Files (x86)\Inno Setup 6\ISCC.exe",
    "C:\Program Files\Inno Setup 6\ISCC.exe"
)
$iscc = $isccCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $iscc) {
    $command = Get-Command ISCC.exe -ErrorAction SilentlyContinue
    if ($command) {
        $iscc = $command.Source
    }
}
if (-not $iscc) {
    throw "Nie znaleziono ISCC.exe. Zainstaluj Inno Setup 6."
}

Push-Location $repoRoot
try {
    $metadata = cargo metadata --format-version 1 --no-deps --locked
    if ($LASTEXITCODE -ne 0) { throw "cargo metadata failed ($LASTEXITCODE)" }
    $package = ($metadata | ConvertFrom-Json).packages | Where-Object name -eq 'amiga_fm'
    if (-not $package.version) { throw "Missing amiga_fm package version" }
    if ($Version -and $Version -ne $package.version) { throw "Expected package version $($package.version), got $Version" }
    $Version = $package.version
    cargo build --release --locked --target-dir target
    if ($LASTEXITCODE -ne 0) { throw "cargo build failed ($LASTEXITCODE)" }
    & $iscc "/DMyAppVersion=$Version" "installer\amigafm.iss"
    if ($LASTEXITCODE -ne 0) { throw "ISCC failed ($LASTEXITCODE)" }
    $installer = Join-Path $repoRoot "installer\output\AmigaFM-Setup-$Version.exe"
    if (-not (Test-Path $installer)) {
        throw "Nie utworzono instalatora: $installer"
    }
    Write-Host "Utworzono instalator: $installer"
}
finally {
    Pop-Location
}
