param(
    [string]$Version,
    [string]$Configuration = "release",
    [string]$DisplayName = "Amiga FM",
    [string]$TargetDirectory = "target"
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

$previousDisplayName = $env:AMIGAFM_BUILD_LABEL
Push-Location $repoRoot
try {
    $metadata = cargo metadata --format-version 1 --no-deps --locked
    if ($LASTEXITCODE -ne 0) { throw "cargo metadata failed ($LASTEXITCODE)" }
    $package = ($metadata | ConvertFrom-Json).packages | Where-Object name -eq 'amiga_fm'
    if (-not $package.version) { throw "Missing amiga_fm package version" }
    if ($Version -and $Version -ne $package.version) { throw "Expected package version $($package.version), got $Version" }
    $Version = $package.version
    $env:AMIGAFM_BUILD_LABEL = $DisplayName
    $targetPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($TargetDirectory)
    cargo build --release --locked --target-dir $targetPath
    if ($LASTEXITCODE -ne 0) { throw "cargo build failed ($LASTEXITCODE)" }
    $binaryPath = Join-Path $targetPath "release"
    & (Join-Path $PSScriptRoot "prepare-tools.ps1") -BinaryPath $binaryPath
    $pandoc = Join-Path $binaryPath "tools\pandoc\pandoc.exe"
    if (-not (Test-Path -LiteralPath $pandoc -PathType Leaf) -or
        (Get-FileHash -LiteralPath $pandoc -Algorithm SHA256).Hash -ne "81B551129AE36FAA420E07223390252547AF92E00E2CC570BC57FEE61CCBC623") {
        throw "Expected Pandoc 3.14 x86_64 at $pandoc. See README: Budowanie instalatora."
    }
    & $iscc "/DMyAppVersion=$Version" "/DMyAppDisplayName=$DisplayName" "/DMyBinaryDir=$binaryPath" "installer\amigafm.iss"
    if ($LASTEXITCODE -ne 0) { throw "ISCC failed ($LASTEXITCODE)" }
    $installer = Join-Path $repoRoot "installer\output\AmigaFM-Setup-$Version.exe"
    if (-not (Test-Path $installer)) {
        throw "Nie utworzono instalatora: $installer"
    }
    $installerFile = Get-Item -LiteralPath $installer
    if ($installerFile.Length -gt 256MB) { throw "Installer exceeds the update client limit" }
    $sha256 = (Get-FileHash -LiteralPath $installer -Algorithm SHA256).Hash.ToLowerInvariant()
    $manifestPath = Join-Path $installerFile.DirectoryName "AmigaFM-update.json"
    $manifest = [ordered]@{
        schema = 1
        product = "amigafm"
        channel = "stable"
        version = $Version
        installer = $installerFile.Name
        size = $installerFile.Length
        sha256 = $sha256
    } | ConvertTo-Json
    [IO.File]::WriteAllText($manifestPath, $manifest, [Text.UTF8Encoding]::new($false))
    [IO.File]::WriteAllText("$installer.sha256", "$sha256 *$($installerFile.Name)`n", [Text.Encoding]::ASCII)
    Write-Host "Utworzono instalator: $installer"
    Write-Host "Utworzono manifest aktualizacji: $manifestPath"
}
finally {
    Pop-Location
    $env:AMIGAFM_BUILD_LABEL = $previousDisplayName
}
