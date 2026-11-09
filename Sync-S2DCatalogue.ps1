<#
.SYNOPSIS
    Copies s2d-catalogue.json into tools\ and regenerates tools\s2d-catalogue.js, so the local Server Sizer
    (opened from disk) uses the latest approved catalogue. Run after replacing s2d-catalogue.json.
.EXAMPLE
    .\Sync-S2DCatalogue.ps1
    .\Sync-S2DCatalogue.ps1 -Source C:\Downloads\s2d-catalogue.json
#>
[CmdletBinding()]
param([string]$Source = (Join-Path $PSScriptRoot 's2d-catalogue.json'))
$ErrorActionPreference = 'Stop'
$json = Get-Content -LiteralPath $Source -Raw
$cat = $json | ConvertFrom-Json            # validates the JSON
$tools = Join-Path $PSScriptRoot 'tools'
if (-not (Test-Path $tools)) { New-Item -ItemType Directory -Path $tools | Out-Null }
$utf8 = New-Object System.Text.UTF8Encoding $false
if ((Resolve-Path $Source).Path -ne (Join-Path $PSScriptRoot 's2d-catalogue.json')) { [IO.File]::WriteAllText((Join-Path $PSScriptRoot 's2d-catalogue.json'), $json, $utf8) }
[IO.File]::WriteAllText((Join-Path $tools 's2d-catalogue.json'), $json, $utf8)
[IO.File]::WriteAllText((Join-Path $tools 's2d-catalogue.js'), "// Generated from s2d-catalogue.json by Sync-S2DCatalogue.ps1. Lets the Server Sizer read the catalogue when opened from disk.`nwindow.S2D_CATALOGUE_INLINE = " + $json.Trim() + ";`n", $utf8)
Write-Host ('Catalogue dated ' + $cat.updated + ' synced to ' + $tools) -ForegroundColor Green
