param(
    [Parameter(Mandatory = $true)]
    [string]$SourceFolder
)

$ErrorActionPreference = "Stop"

$backupFolder = Join-Path $SourceFolder "Yedekler"
New-Item -ItemType Directory -Force -Path $backupFolder | Out-Null
$stamp = Get-Date -Format "yyyyMMdd-HHmmss"

Get-ChildItem -LiteralPath $SourceFolder -File |
    Where-Object { $_.Extension -in ".xlsm", ".accdb" } |
    ForEach-Object {
        $destination = Join-Path $backupFolder ("{0}-{1}{2}" -f $_.BaseName, $stamp, $_.Extension)
        Copy-Item -LiteralPath $_.FullName -Destination $destination -Force
    }

Write-Output "HYS yedekleri: $backupFolder"
