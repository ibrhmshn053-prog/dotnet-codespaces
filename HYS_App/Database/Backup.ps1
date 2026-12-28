param(
    [Parameter(Mandatory = $true)]
    [string]$DatabasePath,

    [Parameter(Mandatory = $true)]
    [string]$BackupFolder
)

$ErrorActionPreference = "Stop"

if (-not (Test-Path $DatabasePath)) {
    throw "Veritabanı bulunamadı: $DatabasePath"
}

New-Item -ItemType Directory -Force -Path $BackupFolder | Out-Null
$stamp = Get-Date -Format "yyyyMMdd-HHmmss"
$destination = Join-Path $BackupFolder ("HYS-" + $stamp + ".backup")
Copy-Item -LiteralPath $DatabasePath -Destination $destination -Force

Write-Output $destination
