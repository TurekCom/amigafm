$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$externalExt4 = (Test-Path 'HKLM:\SYSTEM\CurrentControlSet\Services\ExtFsWatcher') -or
    (Test-Path 'HKLM:\SYSTEM\CurrentControlSet\Services\Ext2Fsd') -or
    (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\{E4W-2026-EXT4-WINDOWS-DRIVER}_is1') -or
    (@(Get-Process -Name ext4windows -ErrorAction SilentlyContinue).Count -gt 0)
$rows = @(foreach ($disk in Get-Disk) {
    if ($disk.PartitionStyle -eq 'RAW' -or $disk.IsOffline) { continue }
    foreach ($p in @(Get-Partition -DiskNumber $disk.Number -ErrorAction Stop)) {
        [pscustomobject]@{
            disk = [uint32]$disk.Number
            number = [uint32]$p.PartitionNumber
            offset = [uint64]$p.Offset
            size = [uint64]$p.Size
            sector = [uint32]$disk.LogicalSectorSize
            guid = [string]$p.Guid
            gpt = [string]$p.GptType
            mbr = [uint32]$p.MbrType
            hidden = [bool]$p.IsHidden
            system = [bool]$p.IsSystem
            boot = [bool]$p.IsBoot
            offline = [bool]$p.IsOffline
            readonly = [bool]($disk.IsReadOnly -or $p.IsReadOnly)
            external_ext4 = $externalExt4
            paths = [string[]]@($p.AccessPaths | Where-Object { $_ })
        }
    }
})
ConvertTo-Json -InputObject $rows -Compress -Depth 3
