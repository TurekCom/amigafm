param([Parameter(Mandatory)][string]$BinaryPath, [string]$Cache = (Join-Path $BinaryPath 'archives'))
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
function Install-AmigaToolFiles($Repo, $Version, $Package, $Hash, $Directory, $Members) {
    $archive = Join-Path $Cache $Package
    $target = Join-Path $BinaryPath "tools\$Directory"
    New-Item -ItemType Directory -Force -Path $Cache, $target | Out-Null
    if (!(Test-Path -LiteralPath $archive)) {
        $url = "https://github.com/$Repo/releases/download/$Version/$Package"
        $download = "$archive.$([guid]::NewGuid()).part"
        try {
            Invoke-WebRequest -UseBasicParsing -Uri $url -OutFile $download
            if ((Get-FileHash -LiteralPath $download -Algorithm SHA256).Hash -ne $Hash) { throw "Invalid checksum for $Package" }
            Move-Item -LiteralPath $download -Destination $archive
        } finally {
            if (Test-Path -LiteralPath $download) { Remove-Item -LiteralPath $download }
        }
    }
    $stream = [IO.File]::OpenRead($archive)
    try {
        if ((Get-FileHash -InputStream $stream -Algorithm SHA256).Hash -ne $Hash) { throw "Invalid checksum for $archive" }
        $stream.Position = 0
        $zip = [IO.Compression.ZipArchive]::new($stream, [IO.Compression.ZipArchiveMode]::Read)
        try {
            foreach ($member in $Members) {
                $entry = $zip.GetEntry($member)
                if (!$entry -or !$entry.Length) { throw "Missing $member in $Package" }
                [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, (Join-Path $target $entry.Name), $true)
            }
        } finally { $zip.Dispose() }
    } finally { $stream.Dispose() }
}
Install-AmigaToolFiles 'jgm/pandoc' '3.14' 'pandoc-3.14-windows-x86_64.zip' '0144b96e8c7b023fd382ec5ef5bdc475e873f1019d6fa72502492df2c9a94a3b' 'pandoc' @(
    'pandoc-3.14/pandoc.exe', 'pandoc-3.14/COPYING.rtf', 'pandoc-3.14/COPYRIGHT.txt'
)
Install-AmigaToolFiles 'GyanD/codexffmpeg' '9.1' 'ffmpeg-9.1-essentials_build.zip' 'b9bbbb3acece000cbeec994f856649354e52c773807841e78908374b24d658fd' 'ffmpeg' @(
    'ffmpeg-9.1-essentials_build/bin/ffmpeg.exe', 'ffmpeg-9.1-essentials_build/bin/ffprobe.exe',
    'ffmpeg-9.1-essentials_build/LICENSE', 'ffmpeg-9.1-essentials_build/README.txt'
)
