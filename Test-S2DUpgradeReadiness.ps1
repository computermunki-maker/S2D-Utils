<#
.SYNOPSIS
    Pre-flight readiness check for an in-place / rolling OS upgrade of a
    Storage Spaces Direct (S2D) Hyper-V cluster. Vendor agnostic.

.DESCRIPTION
    Collects cluster, quorum, storage, network, driver, firmware, Hyper-V and
    patch state from every node and writes a colour-coded Excel workbook
    (no Excel or ImportExcel module required - the .xlsx is built natively).

    Every finding is rated FAIL / WARN / INFO / PASS with a suggested fix.

    Firmware sources (all vendor neutral):
      - SMBIOS (system BIOS/UEFI version + date)
      - UEFI ESRT firmware resources exposed by Windows (capsule-updatable parts)
      - Physical disk firmware from Storage Spaces
      - Optional: DMTF Redfish FirmwareInventory from each node's BMC
        (HPE iLO 5+, Dell iDRAC 9+, Lenovo XCC, Supermicro, Fujitsu iRMC S5...)
        which adds NIC, storage controller, BMC, PSU and backplane firmware.

    Read-only. Makes no changes to the cluster.

    Run from a cluster node, or from a management host with WinRM access to
    every node, as an account that is local admin on the nodes.

.PARAMETER ClusterName
    Cluster name (CNO) or any node name. Defaults to the local computer.

.PARAMETER TargetVersion
    Target Windows Server version: 2025 (default), 2022 or 2019.
    Cluster OS rolling upgrades go ONE version per pass (2016 -> 2019 -> 2022 -> 2025);
    each pass must be finished (Update-ClusterFunctionalLevel, Update-StoragePool)
    before the next one starts. Re-run this check before every pass.

.PARAMETER OutputPath
    Path of the .xlsx to write. Defaults to the current folder.
    A self-contained HTML report is written alongside it (same name, .html).

.PARAMETER EventsSince
    Only count event-log errors at or after this time (e.g. after fixing something):
    -EventsSince '2026-10-30 13:00'. Default: the last 7 days.

.PARAMETER NoHtml
    Skip the HTML report.

.PARAMETER Credential
    Optional credential for WinRM to the nodes.

.PARAMETER BmcAddress
    Optional. BMC addresses are discovered automatically from each node over
    in-band IPMI. Use this hashtable (node -> BMC IP/FQDN) to override, e.g.
    @{ 'DL360-HV1'='10.0.0.11'; 'DL360-HV2'='10.0.0.12' }

.PARAMETER BmcCredential
    Credential for the BMCs (read-only account is sufficient). Without it the
    script still discovers each BMC and checks HTTPS/Redfish reachability; with
    it, it also reads hardware health, PSUs, fans, temperatures, the IML/SEL
    event log (30 days) and the full firmware inventory.

.PARAMETER RunValidation
    Also runs Test-Cluster (Inventory, Network, System Configuration,
    Storage Spaces Direct). Non-disruptive but takes several minutes.

.EXAMPLE
    .\Test-S2DUpgradeReadiness.ps1 -ClusterName HVCLUS01

.EXAMPLE
    .\Test-S2DUpgradeReadiness.ps1 -ClusterName HVCLUS01 -RunValidation `
        -BmcAddress @{ 'DL360-HV1'='10.0.0.11'; 'DL360-HV2'='10.0.0.12' } `
        -BmcCredential (Get-Credential)

.NOTES
    Pure ASCII, Windows PowerShell 5.1 compatible (also runs on PS 7).

DISCLAIMER
    This script is provided "AS IS" without warranty of any kind, express or implied.
    It is read-only and makes no changes, but its findings are advisory only: hardware
    support results come from a pattern list rather than live vendor data, and checks
    can miss issues or report false positives. Always verify against current Microsoft
    and hardware vendor documentation, take full verified backups and follow your change
    management process before upgrading. The author accepts no liability for any loss,
    damage or downtime arising from its use. Not affiliated with or endorsed by
    Microsoft, HPE, Dell, Lenovo or any other vendor.
#>
#Requires -Version 5.1
[CmdletBinding()]
param(
    [string]$ClusterName = $env:COMPUTERNAME,
    [string]$TargetVersion = '2025',
    [string]$Catalogue,
    [string]$OutputPath,
    [switch]$NoHtml,
    [pscredential]$Credential,
    [hashtable]$BmcAddress,
    [pscredential]$BmcCredential,
    [switch]$RunValidation,
    [int]$PatchAgeDays = 45,
    [int]$MinFreeGB = 32,
    [int]$FirmwareAgeMonths = 24,
    [int]$MaxClockSkewSec = 60,
    [datetime]$EventsSince = [datetime]::MinValue,
    [ValidateSet('Auto', 'Light', 'Dark')]
    [string]$Theme = 'Auto'
)

$ErrorActionPreference = 'Stop'

# ---------------------------------------------------------------------------
# Reference data
# ---------------------------------------------------------------------------
$BuildOrder = @(9600, 14393, 17763, 20348, 26100)
$BuildName  = @{ 9600 = '2012 R2'; 14393 = '2016'; 17763 = '2019'; 20348 = '2022'; 26100 = '2025' }
$TargetBuild = @{ '2019' = 17763; '2022' = 20348; '2025' = 26100 }[$TargetVersion]
# Cluster functional level per OS (2016=9, 2019=10, 2022=11, 2025=12)
$FunctionalLevelFor = @{ 14393 = 9; 17763 = 10; 20348 = 11; 26100 = 12 }

# Highest Windows Server version supported, by hardware generation (vendor statements) and by
# CPU (Microsoft's supported-processor list). Pattern is matched against "<Manufacturer> <Model>"
# or the CPU name. The lowest ceiling that matches wins. Extend as needed.
$OsCeilingRules = @(
    @{ On = 'Model'; Pattern = 'ProLiant.*Gen(8|9)\b';           MaxOS = '2019'; Note = 'HPE: ProLiant Gen8 and Gen9 are not supported or certified for Windows Server 2022 or later.' }
    @{ On = 'Model'; Pattern = 'PowerEdge [RTMC]\d[12]0(xd)?\b';  MaxOS = '2016'; Note = 'Dell 11G/12G PowerEdge is long out of vendor OS support.' }
    @{ On = 'Model'; Pattern = 'PowerEdge [RTMC]\d30(xd|xd2)?\b'; MaxOS = '2019'; Note = 'Dell: Windows Server 2022 is not officially supported on 13G PowerEdge (R630/R730/T630...).' }
    @{ On = 'Model'; Pattern = 'System x\d+ M[45]\b|x3[56]50 M[45]'; MaxOS = '2019'; Note = "Lenovo: System x M4/M5 Windows Server driver bundles cover 2016 and 2019 only." }
    @{ On = 'CPU';   Pattern = 'Xeon.*\bE[357]-\d{4}';            MaxOS = '2022'; Note = "Microsoft: Xeon E3/E5/E7 (v1-v4) are not on the Windows Server 2025 supported-processor list (2nd Gen Xeon Scalable or later)." }
    @{ On = 'CPU';   Pattern = 'Xeon.*(Bronze|Silver|Gold|Platinum)\s+\d1\d\d\b'; MaxOS = '2022'; Note = 'Microsoft: 1st Gen Xeon Scalable (Skylake, x1xx) is not on the Windows Server 2025 supported-processor list.' }
    @{ On = 'CPU';   Pattern = 'EPYC\s+7\d\d1\b';                 MaxOS = '2022'; Note = 'Microsoft: AMD EPYC 7001 (Naples) is not on the Windows Server 2025 supported-processor list.' }
)
$OsOrder = @('2012R2', '2016', '2019', '2022', '2025')
# Lifecycle (Microsoft Fixed Lifecycle Policy). Overridden by s2d-catalogue.json when available.
$OsLife = @{
    '2012R2' = @{ Name = 'Windows Server 2012 R2'; MainstreamEnd = [datetime]'2018-10-09'; ExtendedEnd = [datetime]'2023-10-10'; S2D = $false }
    '2016'   = @{ Name = 'Windows Server 2016';    MainstreamEnd = [datetime]'2022-01-11'; ExtendedEnd = [datetime]'2027-01-12'; S2D = $true }
    '2019'   = @{ Name = 'Windows Server 2019';    MainstreamEnd = [datetime]'2024-01-09'; ExtendedEnd = [datetime]'2029-01-09'; S2D = $true }
    '2022'   = @{ Name = 'Windows Server 2022';    MainstreamEnd = [datetime]'2026-10-13'; ExtendedEnd = [datetime]'2031-10-14'; S2D = $true }
    '2025'   = @{ Name = 'Windows Server 2025';    MainstreamEnd = [datetime]'2029-11-13'; ExtendedEnd = [datetime]'2034-11-14'; S2D = $true }
}

function Get-HwVendor([string]$Manufacturer, [string]$Model) {
    $m = $Manufacturer + ' ' + $Model
    if ($m -match '^\s*(HP|HPE|Hewlett)') { return 'hpe' }
    if ($m -match 'Dell') { return 'dell' }
    if ($m -match 'Lenovo|IBM') { return 'lenovo' }
    if ($m -match 'Fujitsu|Fsas') { return 'fujitsu' }
    if ($m -match 'Supermicro|Super Micro') { return 'supermicro' }
    if ($m -match 'Cisco') { return 'cisco' }
    if ($m -match 'Huawei|xFusion') { return 'xfusion' }
    if ($m -match 'Inspur') { return 'inspur' }
    if ($m -match 'Gigabyte') { return 'gigabyte' }
    if ($m -match 'Quanta|QCT') { return 'qct' }
    if ($m -match 'ASUS') { return 'asus' }
    if ($m -match 'Intel') { return 'intel' }
    return 'generic'
}

function Get-OsCeiling([string]$Manufacturer, [string]$Model, [string]$Cpu) {
    # Returns the lowest matching ceiling (MaxOS, Note) or $null if nothing known
    $best = $null
    foreach ($r in $OsCeilingRules) {
        $txt = $(if ($r.On -eq 'CPU') { $Cpu } else { $Manufacturer + ' ' + $Model })
        if ($txt -match $r.Pattern) {
            if (-not $best -or $OsOrder.IndexOf($r.MaxOS) -lt $OsOrder.IndexOf($best.MaxOS)) { $best = $r }
            elseif ($OsOrder.IndexOf($r.MaxOS) -eq $OsOrder.IndexOf($best.MaxOS)) { $best = @{ MaxOS = $best.MaxOS; Note = $best.Note + ' ' + $r.Note } }
        }
    }
    return $best
}


# ---------------------------------------------------------------------------
# Shared catalogue (s2d-catalogue.json): OS builds, lifecycle and support
# ceilings. Loaded from -Catalogue (path or URL), else next to this script,
# else the built-in tables above are used.
# ---------------------------------------------------------------------------
$CatalogueInfo = 'built-in (no s2d-catalogue.json found)'
$catSrc = $Catalogue
if (-not $catSrc -and $PSScriptRoot) { $c0 = Join-Path $PSScriptRoot 's2d-catalogue.json'; if (Test-Path -LiteralPath $c0) { $catSrc = $c0 } }
if ($catSrc) {
    try {
        if ($catSrc -match '^https?://') { $cat = Invoke-RestMethod -Uri $catSrc -UseBasicParsing -TimeoutSec 20 }
        else { $cat = Get-Content -LiteralPath $catSrc -Raw | ConvertFrom-Json }
        if (@($cat.os).Count) {
            $BuildOrder = @(); $BuildName = @{}; $FunctionalLevelFor = @{}; $OsOrder = @(); $OsLife = @{}
            foreach ($o in @($cat.os | Sort-Object { [int]$_.build })) {
                $BuildOrder += [int]$o.build
                $BuildName[[int]$o.build] = ([string]$o.name).Replace('Windows Server ', '')
                if ($o.fl) { $FunctionalLevelFor[[int]$o.build] = [int]$o.fl }
                $OsOrder += [string]$o.id
                $OsLife[[string]$o.id] = @{ Name = [string]$o.name; MainstreamEnd = $(if ($o.mainstreamEnd) { [datetime]$o.mainstreamEnd } else { $null }); ExtendedEnd = $(if ($o.extendedEnd) { [datetime]$o.extendedEnd } else { $null }); S2D = [bool]$o.s2d; Build = [int]$o.build }
            }
        }
        if (@($cat.ceilings).Count) {
            $OsCeilingRules = @(foreach ($c in $cat.ceilings) { @{ On = [string]$c.on; Pattern = [string]$c.pattern; MaxOS = [string]$c.maxOS; Note = [string]$c.note } })
        }
        $CatalogueInfo = 's2d-catalogue.json dated ' + [string]$cat.updated + ' (' + $catSrc + ')'
    } catch {
        Write-Host ('[!] Could not load catalogue ' + $catSrc + ': ' + $_.Exception.Message + ' - using built-in tables.') -ForegroundColor Yellow
    }
}
if ($OsOrder -notcontains [string]$TargetVersion -or ($OsLife.ContainsKey([string]$TargetVersion) -and -not $OsLife[[string]$TargetVersion].S2D)) {
    throw ('-TargetVersion ' + $TargetVersion + ' is not a Windows Server version with S2D in the catalogue. Valid: ' + (($OsOrder | Where-Object { $OsLife[$_].S2D }) -join ', '))
}
$TargetBuild = @{}; foreach ($k in $BuildName.Keys) { $TargetBuild[$BuildName[$k].Replace(' ', '')] = $k }; $TargetBuild = $TargetBuild[[string]$TargetVersion]

$SupportLinks = @{
    'hpe'        = 'HPE Windows Server support matrix: https://www.hpe.com/us/en/collaterals/collateral.a50010742enw.html'
    'dell'       = 'Dell Enterprise Server OS support matrix (dell.com/support)'
    'lenovo'     = 'Lenovo OS Interoperability Guide (lenovopress.lenovo.com) / ServerProven (serverproven.lenovo.com)'
    'fujitsu'    = 'Fsas Technologies / Fujitsu PRIMERGY OS support (fujitsu.com/global/products/computing/servers/primergy)'
    'supermicro' = 'Supermicro OS compatibility for the motherboard (supermicro.com/support/resources/os)'
    'cisco'      = 'Cisco UCS Hardware and Software Compatibility List (ucshcltool.cloudapps.cisco.com)'
}
$MsCpuList = 'Microsoft Windows Server processor requirements: https://learn.microsoft.com/windows-server/get-started/hardware-requirements'

# ---------------------------------------------------------------------------
# Result handling
# ---------------------------------------------------------------------------
$Results = New-Object System.Collections.Generic.List[object]
$SevRank = @{ 'FAIL' = 0; 'WARN' = 1; 'INFO' = 2; 'PASS' = 3 }

function Add-Result {
    param(
        [string]$Category,
        [string]$Check,
        [string]$Node = 'Cluster',
        [ValidateSet('PASS', 'WARN', 'FAIL', 'INFO')][string]$Status,
        [string]$Detail = '',
        [string]$Fix = ''
    )
    $Results.Add([pscustomobject][ordered]@{
        Status   = $Status
        Category = $Category
        Check    = $Check
        Node     = $Node
        Detail   = $Detail
        Fix      = $Fix
    })
}

function Get-Arr($Value) {
    # Null-safe flatten: never returns a single $null element
    foreach ($v in @($Value)) { if ($null -ne $v) { $v } }
}

function Write-Step([string]$Text) { Write-Host ('[*] ' + $Text) -ForegroundColor Cyan }

function Invoke-Remote {
    param([string]$ComputerName, [scriptblock]$ScriptBlock, [object[]]$ArgumentList)
    $p = @{ ComputerName = $ComputerName; ScriptBlock = $ScriptBlock; ErrorAction = 'Stop' }
    if ($Credential)   { $p.Credential   = $Credential }
    if ($ArgumentList) { $p.ArgumentList = $ArgumentList }
    Invoke-Command @p
}

function Get-OsName([int]$Build) {
    if ($BuildName.ContainsKey($Build)) { return 'Windows Server ' + $BuildName[$Build] }
    return 'Unknown build ' + $Build
}

function Get-BaseName([string]$Description) {
    # "Mellanox ConnectX-4 Lx Ethernet Adapter #2" -> "Mellanox ConnectX-4 Lx Ethernet Adapter"
    return ($Description -replace '\s+#\d+$', '').Trim()
}

function Get-ShortName([string]$Name) {
    if (-not $Name) { return '' }
    return $Name.Split('.')[0].ToUpperInvariant()
}

function Get-VolTiers($Vol) {
    # Parse the collector's Tiers string: "Name (Media, Mirror x4, 500 GB); Name (Media, Parity x2, 2000 GB)"
    foreach ($m in [regex]::Matches([string]$Vol.Tiers, '(Mirror|Parity)\s+x(\d+),\s*([\d.]+)\s*GB')) {
        [pscustomobject]@{ Res = $m.Groups[1].Value; Copies = [int]$m.Groups[2].Value; SizeGB = [double]$m.Groups[3].Value }
    }
}

function Get-VolKind($Vol) {
    # mirror2 | mirror3 | nested2 | map | nestedmap | parity2 | simple
    $t = @(Get-VolTiers $Vol)
    $mir = @($t | Where-Object { $_.Res -eq 'Mirror' })
    $par = @($t | Where-Object { $_.Res -eq 'Parity' })
    $mirCopies = 0; if ($mir.Count) { $mirCopies = ($mir | Measure-Object Copies -Maximum).Maximum }
    if ($mir.Count -and $par.Count) { if ($mirCopies -ge 4) { return 'nestedmap' } else { return 'map' } }
    if ($mirCopies -ge 4 -or [int]$Vol.Copies -ge 4) { return 'nested2' }
    if ($par.Count -or [string]$Vol.Resiliency -match 'Parity') { return 'parity2' }
    if ([string]$Vol.Resiliency -eq 'Simple') { return 'simple' }
    if ($mirCopies -eq 3 -or [int]$Vol.Copies -eq 3) { return 'mirror3' }
    return 'mirror2'
}

function Get-VolMirrorCopies($Vol) {
    # Copies in the mirror tier (tiered volumes), otherwise the volume's own copy count
    $mt = @(Get-VolTiers $Vol | Where-Object { $_.Res -eq 'Mirror' })
    if ($mt.Count) { return [int](($mt | Measure-Object Copies -Maximum).Maximum) }
    return [int]$Vol.Copies
}

function Get-VolKindLabel($Vol) {
    $k = Get-VolKind $Vol
    switch ($k) {
        'nested2'   { 'Nested two-way mirror' }
        'nestedmap' { 'Nested mirror-accelerated parity' }
        'map'       { 'Mirror-accelerated parity (mirror x' + (Get-VolMirrorCopies $Vol) + ' + parity)' }
        'mirror3'   { 'Three-way mirror' }
        'parity2'   { 'Parity' }
        'simple'    { 'Simple (no resiliency)' }
        default     { 'Two-way mirror' }
    }
}

function Get-VolPotentialBytes($Vol) {
    # Worst-case pool footprint if the volume fills. Tiered volumes are summed per tier;
    # parity factors are approximations (single parity ~1.5x, nested parity ~2.5x).
    $t = @(Get-VolTiers $Vol)
    if ($t.Count) {
        $sum = 0.0
        foreach ($x in $t) {
            $f = [double][math]::Max(1, $x.Copies)
            if ($x.Res -eq 'Parity') { $f = $(if ($x.Copies -ge 2) { 2.5 } else { 1.5 }) }
            $sum += $x.SizeGB * 1GB * $f
        }
        return $sum
    }
    $c = [math]::Max(1.0, [double]$Vol.Copies)
    if ([string]$Vol.Resiliency -eq 'Parity') { $c = 1.5 }
    return [double]$Vol.Size * $c
}

# ---------------------------------------------------------------------------
# Remote collectors
# ---------------------------------------------------------------------------
$ClusterCollector = {
    $ErrorActionPreference = 'SilentlyContinue'
    Import-Module FailoverClusters -ErrorAction Stop
    $o = [ordered]@{}

    $c = Get-Cluster -ErrorAction Stop
    $o.Name            = $c.Name
    $o.FunctionalLevel = [string]$c.ClusterFunctionalLevel
    $o.S2DEnabled      = [string]$c.S2DEnabled

    $o.Nodes = @(Get-ClusterNode | ForEach-Object {
        [pscustomobject]@{
            Name          = $_.Name
            State         = [string]$_.State
            NodeWeight    = $_.NodeWeight
            DynamicWeight = $_.DynamicWeight
            Build         = $_.BuildNumber
        }
    })

    $q = Get-ClusterQuorum
    $o.QuorumType  = [string]$q.QuorumType
    $o.WitnessName = $null; $o.WitnessType = $null; $o.WitnessState = $null
    $o.WitnessPath = $null; $o.WitnessAccount = $null
    if ($q.QuorumResource) {
        $r = $q.QuorumResource
        $o.WitnessName  = $r.Name
        $o.WitnessType  = [string]$r.ResourceType
        $o.WitnessState = [string]$r.State
        $prm = @($r | Get-ClusterParameter)
        $o.WitnessPath    = (@($prm | Where-Object Name -eq 'SharePath') + @($null))[0].Value
        $o.WitnessAccount = (@($prm | Where-Object Name -eq 'AccountName') + @($null))[0].Value
    }

    $o.CauPresent = [bool](Get-ClusterResource | Where-Object { [string]$_.ResourceType -eq 'ClusterAwareUpdatingResource' })

    $o.BadGroups = @(Get-ClusterGroup | Where-Object { @('Failed', 'PartialOnline') -contains [string]$_.State } | ForEach-Object {
        [pscustomobject]@{ Name = $_.Name; State = [string]$_.State; Type = [string]$_.GroupType; Owner = [string]$_.OwnerNode }
    })
    $o.VmGroups = @(Get-ClusterGroup | Where-Object { [string]$_.GroupType -eq 'VirtualMachine' } | ForEach-Object { $_.Name })

    $o.Networks = @(Get-ClusterNetwork | ForEach-Object {
        [pscustomobject]@{
            Name = $_.Name; State = [string]$_.State; Role = [string]$_.Role; Address = $_.Address
            Mask = $_.AddressMask; Metric = $_.Metric; AutoMetric = [bool]$_.AutoMetric
        }
    })
    $o.NetInterfaces = @(Get-ClusterNetworkInterface | ForEach-Object {
        [pscustomobject]@{ Node = [string]$_.Node; Network = [string]$_.Network; Name = $_.Name; Adapter = $_.Adapter; Address = $_.Address; State = [string]$_.State }
    })

    $o.Csv = @(Get-ClusterSharedVolume | ForEach-Object {
        $info = @($_.SharedVolumeInfo)
        $part = $null; $path = ''
        if ($info.Count) { $part = $info[0].Partition; $path = $info[0].FriendlyVolumeName }
        [pscustomobject]@{
            Name = $_.Name; State = [string]$_.State; Owner = [string]$_.OwnerNode; Path = $path
            FileSystem = $(if ($part) { [string]$part.FileSystem } else { '' })
            Size = $(if ($part) { [uint64]$part.Size } else { [uint64]0 })
            Free = $(if ($part) { [uint64]$part.FreeSpace } else { [uint64]0 })
        }
    })

    # All scalar cluster properties (reference sheet)
    $o.Settings = @($c.PSObject.Properties | Where-Object { $_.Value -isnot [array] } | ForEach-Object {
        [pscustomobject]@{ Setting = $_.Name; Value = [string]$_.Value }
    })

    # Live migration network order / exclusions
    $o.MigrationExcludeNetworks = ''
    $o.MigrationOrder = @()
    if (Get-ClusterResourceType -Name 'Virtual Machine') {
        $mo = @(@(Get-ClusterResourceType -Name 'Virtual Machine' | Get-ClusterParameter) | Where-Object { $_.Name -eq 'MigrationNetworkOrder' })
        if ($mo.Count) {
            $allNets = @(Get-ClusterNetwork)
            foreach ($nid in @(([string]$mo[0].Value) -split ';' | Where-Object { $_ })) {
                $hit = @($allNets | Where-Object { $_.Id -eq $nid })
                if ($hit.Count) { $o.MigrationOrder += $hit[0].Name }
            }
        }
        $mx = @(@(Get-ClusterResourceType -Name 'Virtual Machine' | Get-ClusterParameter) | Where-Object { $_.Name -eq 'MigrationExcludeNetworks' })
        if ($mx.Count) {
            $ids = @(([string]$mx[0].Value) -split ';' | Where-Object { $_ })
            $o.MigrationExcludeNetworks = (@(Get-ClusterNetwork | Where-Object { $ids -contains $_.Id } | ForEach-Object { $_.Name }) -join ', ')
        }
    }

    # Storage health faults (Health Service)
    $o.HealthFaults = @()
    $ss = @(Get-StorageSubSystem -FriendlyName 'Cluster*')
    if ($ss.Count) {
        if (Get-Command Get-HealthFault -ErrorAction SilentlyContinue) {
            $hfRaw = @(Get-HealthFault -WarningAction SilentlyContinue)
        } else {
            $hfRaw = @($ss[0] | Debug-StorageSubSystem -WarningAction SilentlyContinue)
        }
        $o.HealthFaults = @($hfRaw | ForEach-Object {
            [pscustomobject]@{
                Severity = [string]$_.PerceivedSeverity; FaultType = [string]$_.FaultType
                Object = [string]$_.FaultingObjectDescription; Location = [string]$_.FaultingObjectLocation
                Reason = [string]$_.Reason; Action = (@($_.RecommendedActions) -join ' ')
            }
        })
    }
    $o.CsvState = @(Get-ClusterSharedVolumeState | ForEach-Object {
        [pscustomobject]@{
            Name = $_.Name; Node = [string]$_.Node; StateInfo = [string]$_.StateInfo
            FsReason = [string]$_.FileSystemRedirectedIOReason; BlockReason = [string]$_.BlockRedirectedIOReason
        }
    })

    $o.SkipMigrationDestinationCheck = $null
    $vmrt = Get-ClusterResourceType -Name 'Virtual Machine'
    if ($vmrt) {
        $smdc = @(@($vmrt | Get-ClusterParameter) | Where-Object { $_.Name -eq 'SkipMigrationDestinationCheck' })
        if ($smdc.Count) { $o.SkipMigrationDestinationCheck = $smdc[0].Value }
    }

    $o.S2D = $null
    $s2d = Get-ClusterStorageSpacesDirect
    if ($s2d) {
        $o.S2D = [pscustomobject]@{ State = [string]$s2d.State; CacheState = [string]$s2d.CacheState; CacheModeSSD = [string]$s2d.CacheModeSSD; CacheModeHDD = [string]$s2d.CacheModeHDD }
    }
    $o.CsvBlockCacheMB = $null
    try { $o.CsvBlockCacheMB = [int](Get-Cluster).BlockCacheSize } catch { }

    # Domain controllers (for "are all DCs on this cluster?" check)
    $o.DomainControllers = @()
    try {
        $o.DomainControllers = @([System.DirectoryServices.ActiveDirectory.Domain]::GetComputerDomain().DomainControllers | ForEach-Object { $_.Name })
    } catch { }

    # --- Storage ---
    $o.Pools = @(Get-StoragePool -IsPrimordial $false | ForEach-Object {
        [pscustomobject]@{
            FriendlyName = $_.FriendlyName; HealthStatus = [string]$_.HealthStatus
            OperationalStatus = (@($_.OperationalStatus) | ForEach-Object { [string]$_ }) -join ', '
            Version = [string]$_.Version; Size = [uint64]$_.Size; AllocatedSize = [uint64]$_.AllocatedSize
            IsReadOnly = [bool]$_.IsReadOnly
        }
    })

    $o.VirtualDisks = @(Get-VirtualDisk | ForEach-Object {
        $vd = $_
        $tiers = @($vd | Get-StorageTier -ErrorAction SilentlyContinue)
        $res = [string]$vd.ResiliencySettingName; $cop = $vd.NumberOfDataCopies; $red = $vd.PhysicalDiskRedundancy
        $fd = [string]$vd.FaultDomainAwareness; $col = $vd.NumberOfColumns; $prov = [string]$vd.ProvisioningType; $il = $vd.Interleave
        if ($tiers.Count -and -not $res) {
            # Tiered volume (nested resiliency, mirror-accelerated parity): resiliency lives on the tier(s), not the virtual disk
            $res  = (@($tiers | ForEach-Object { [string]$_.ResiliencySettingName } | Sort-Object -Unique) -join '+')
            $cop  = (@($tiers | ForEach-Object { [int]$_.NumberOfDataCopies }) | Measure-Object -Minimum).Minimum
            $red  = (@($tiers | ForEach-Object { [int]$_.PhysicalDiskRedundancy }) | Measure-Object -Minimum).Minimum
            $fd   = [string]$tiers[0].FaultDomainAwareness
            $col  = $tiers[0].NumberOfColumns
            $prov = [string]$tiers[0].ProvisioningType
            $il   = $tiers[0].Interleave
        }
        [pscustomobject]@{
            FriendlyName = $vd.FriendlyName; HealthStatus = [string]$vd.HealthStatus
            OperationalStatus = (@($vd.OperationalStatus) | ForEach-Object { [string]$_ }) -join ', '
            Resiliency = $res; Copies = $cop
            Redundancy = $red; Size = [uint64]$vd.Size
            Footprint = [uint64]$vd.FootprintOnPool; Provisioning = $prov
            FaultDomain = $fd
            Columns = $col; Interleave = [uint64]$il; WriteCache = [uint64]$vd.WriteCacheSize
            Allocated = [uint64]$vd.AllocatedSize
            Tiered = ($tiers.Count -gt 0)
            Tiers = (@($tiers | ForEach-Object { $_.FriendlyName + ' (' + [string]$_.MediaType + ', ' + $_.ResiliencySettingName + ' x' + $_.NumberOfDataCopies + ', ' + [math]::Round($_.Size / 1GB, 0) + ' GB)' }) -join '; ')
        }
    })

    $o.VolumeInfo = @(Get-VirtualDisk | ForEach-Object {
        $vd = $_
        $vol = $null
        try { $vol = @($vd | Get-Disk -ErrorAction Stop | Get-Partition -ErrorAction Stop | Get-Volume -ErrorAction Stop | Where-Object { $_.Size -gt 0 })[0] } catch { }
        [pscustomobject]@{
            VirtualDisk = $vd.FriendlyName
            FileSystem = $(if ($vol) { [string]$vol.FileSystemType } else { '' })
            FsLabel = $(if ($vol) { [string]$vol.FileSystemLabel } else { '' })
            AllocationUnit = $(if ($vol) { [uint32]$vol.AllocationUnitSize } else { 0 })
            VolSize = $(if ($vol) { [uint64]$vol.Size } else { [uint64]0 })
            VolFree = $(if ($vol) { [uint64]$vol.SizeRemaining } else { [uint64]0 })
            VolHealth = $(if ($vol) { [string]$vol.HealthStatus } else { '' })
            Dedup = $(if ($vol) { [string]$vol.DedupMode } else { '' })
        }
    })

    $o.PoolSettings = @()
    $o.ResiliencySettings = @()
    $pp = @(Get-StoragePool -IsPrimordial $false)
    if ($pp.Count) {
        $p0 = $pp[0]
        $o.PoolSettings = @(
            foreach ($nm in 'FaultDomainAwarenessDefault', 'ResiliencySettingNameDefault', 'ProvisioningTypeDefault', 'RetireMissingPhysicalDisks', 'RepairPolicy', 'ThinProvisioningAlertThresholds', 'LogicalSectorSize', 'PhysicalSectorSize', 'WriteCacheSizeDefault', 'EnclosureAwareDefault', 'IsPowerProtected', 'Version') {
                if ($p0.PSObject.Properties[$nm]) { [pscustomobject]@{ Setting = $nm; Value = ((@($p0.$nm) | ForEach-Object { [string]$_ }) -join ', ') } }
            })
        $o.ResiliencySettings = @($p0 | Get-ResiliencySetting | ForEach-Object {
            [pscustomobject]@{ Name = $_.Name; Copies = $_.NumberOfDataCopiesDefault; Redundancy = $_.PhysicalDiskRedundancyDefault; Columns = [string]$_.NumberOfColumnsDefault; Interleave = $_.InterleaveDefault }
        })
    }

    $o.StorageJobs = @(Get-StorageJob | Where-Object { [string]$_.JobState -ne 'Completed' } | ForEach-Object {
        [pscustomobject]@{ Name = $_.Name; JobState = [string]$_.JobState; PercentComplete = $_.PercentComplete }
    })

    $disks = New-Object System.Collections.Generic.List[object]
    $sNodes = @(Get-StorageSubSystem -FriendlyName 'Cluster*' | Get-StorageNode | Sort-Object Name -Unique)
    $seen = @{}
    foreach ($sn in $sNodes) {
        foreach ($d in @(Get-PhysicalDisk -StorageNode $sn -PhysicallyConnected)) {
            $key = [string]$d.UniqueId
            if ($seen.ContainsKey($key)) { continue }
            $seen[$key] = $true
            $disks.Add([pscustomobject]@{
                Node = $sn.Name.Split('.')[0]; FriendlyName = $d.FriendlyName; SerialNumber = ([string]$d.SerialNumber).Trim()
                Model = ([string]$d.Model).Trim(); MediaType = [string]$d.MediaType; BusType = [string]$d.BusType
                Usage = [string]$d.Usage; HealthStatus = [string]$d.HealthStatus
                OperationalStatus = (@($d.OperationalStatus) | ForEach-Object { [string]$_ }) -join ', '
                FirmwareVersion = ([string]$d.FirmwareVersion).Trim(); Size = [uint64]$d.Size; CanPool = [bool]$d.CanPool
            })
        }
    }
    if ($disks.Count -eq 0) {
        foreach ($d in @(Get-PhysicalDisk)) {
            $disks.Add([pscustomobject]@{
                Node = '?'; FriendlyName = $d.FriendlyName; SerialNumber = ([string]$d.SerialNumber).Trim()
                Model = ([string]$d.Model).Trim(); MediaType = [string]$d.MediaType; BusType = [string]$d.BusType
                Usage = [string]$d.Usage; HealthStatus = [string]$d.HealthStatus
                OperationalStatus = (@($d.OperationalStatus) | ForEach-Object { [string]$_ }) -join ', '
                FirmwareVersion = ([string]$d.FirmwareVersion).Trim(); Size = [uint64]$d.Size; CanPool = [bool]$d.CanPool
            })
        }
    }
    $o.PhysicalDisks = $disks.ToArray()

    $o.FaultDomains = @(Get-StorageFaultDomain -Type StorageScaleUnit | ForEach-Object {
        [pscustomobject]@{
            Name = $_.FriendlyName; HealthStatus = [string]$_.HealthStatus
            OperationalStatus = (@($_.OperationalStatus) | ForEach-Object { [string]$_ }) -join ', '
        }
    })

    [pscustomobject]$o
}

$NodeCollector = {
    $ErrorActionPreference = 'SilentlyContinue'
    $o = [ordered]@{}
    $o.ComputerName = $env:COMPUTERNAME
    $o.UtcNow = (Get-Date).ToUniversalTime()

    $os = Get-CimInstance Win32_OperatingSystem
    $cv = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
    $o.OSCaption        = $os.Caption
    $o.Build            = [int]$os.BuildNumber
    $o.UBR              = $cv.UBR
    $o.EditionID        = $cv.EditionID
    $o.InstallationType = $cv.InstallationType
    $o.LastBoot         = $os.LastBootUpTime
    $o.InstallLanguage  = ''
    try {
        $lcid = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\Nls\Language' -ErrorAction Stop).InstallLanguage
        $o.InstallLanguage = [System.Globalization.CultureInfo]::GetCultureInfo([Convert]::ToInt32($lcid, 16)).Name
    } catch { }

    $cs = Get-CimInstance Win32_ComputerSystem
    $o.Manufacturer = ([string]$cs.Manufacturer).Trim()
    $o.Model        = ([string]$cs.Model).Trim()
    $o.MemoryGB     = [math]::Round($cs.TotalPhysicalMemory / 1GB, 0)

    $bios = Get-CimInstance Win32_BIOS
    $o.BiosVersion = ([string]$bios.SMBIOSBIOSVersion).Trim()
    $o.BiosDate    = $bios.ReleaseDate
    $o.Serial      = ([string]$bios.SerialNumber).Trim()

    $cpu = @(Get-CimInstance Win32_Processor)
    $o.CPU     = if ($cpu.Count) { ([string]$cpu[0].Name).Trim() } else { '' }
    $o.Sockets = $cpu.Count
    $o.Cores   = ($cpu | Measure-Object -Property NumberOfCores -Sum).Sum

    $o.TpmPresent = $false; $o.TpmSpec = ''
    try {
        $t = Get-CimInstance -Namespace 'root\cimv2\Security\MicrosoftTpm' -ClassName Win32_Tpm -ErrorAction Stop
        if ($t) { $o.TpmPresent = $true; $o.TpmSpec = [string]$t.SpecVersion }
    } catch { }

    $o.SecureBoot = 'Unknown'
    try { $o.SecureBoot = [string](Confirm-SecureBootUEFI -ErrorAction Stop) } catch { $o.SecureBoot = 'Not supported (legacy BIOS?)' }

    $cdisk = Get-CimInstance Win32_LogicalDisk -Filter "DeviceID='C:'"
    $o.CFreeGB = [math]::Round($cdisk.FreeSpace / 1GB, 1)

    $pr = @()
    if (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending') { $pr += 'CBS' }
    if (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired') { $pr += 'WindowsUpdate' }
    $pfro = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager' -Name PendingFileRenameOperations -ErrorAction SilentlyContinue).PendingFileRenameOperations
    if ($pfro) { $pr += 'PendingFileRename' }
    $o.PendingReboot = $pr

    $o.LastPatchDate = $null; $o.LastPatchKB = ''
    try {
        $hfAll = @(Get-HotFix | Where-Object { $_.InstalledOn } | Sort-Object InstalledOn -Descending)
        $hf = $null
        if ($hfAll.Count) { $hf = $hfAll[0] }
        if ($hf) { $o.LastPatchDate = $hf.InstalledOn; $o.LastPatchKB = $hf.HotFixID }
    } catch { }

    $o.BitLocker = 'N/A'
    try { $o.BitLocker = [string](Get-BitLockerVolume -MountPoint 'C:' -ErrorAction Stop).ProtectionStatus } catch { }

    $o.CredentialGuard = 'Unknown'
    try {
        $dg = Get-CimInstance -Namespace 'root\Microsoft\Windows\DeviceGuard' -ClassName Win32_DeviceGuard -ErrorAction Stop
        $o.CredentialGuard = if (@($dg.SecurityServicesRunning) -contains 1) { 'Running' } else { 'Not running' }
    } catch { }

    # --- Network ---
    $ndMap = @{ '1' = 'iWARP'; '2' = 'InfiniBand'; '3' = 'RoCE'; '4' = 'RoCEv2' }
    $rdma = @{}
    foreach ($r in @(Get-NetAdapterRdma)) { $rdma[$r.Name] = [bool]$r.Enabled }
    $o.Nics = @(Get-NetAdapter -Physical | ForEach-Object {
        $nd = Get-NetAdapterAdvancedProperty -Name $_.Name -RegistryKeyword '*NetworkDirectTechnology' -ErrorAction SilentlyContinue
        $ndv = ''
        if ($nd) { $k = [string](@($nd.RegistryValue)[0]); if ($ndMap.ContainsKey($k)) { $ndv = $ndMap[$k] } else { $ndv = $k } }
        [pscustomobject]@{
            Name = $_.Name; InterfaceDescription = $_.InterfaceDescription; Status = [string]$_.Status
            LinkSpeed = [string]$_.LinkSpeed; DriverProvider = [string]$_.DriverProvider
            DriverVersion = [string]$_.DriverVersionString; DriverDate = [string]$_.DriverDate
            RdmaCapable = $rdma.ContainsKey($_.Name); RdmaEnabled = ($rdma.ContainsKey($_.Name) -and $rdma[$_.Name]); RdmaTech = $ndv
        }
    })
    $o.HostVnicRdma = @(Get-NetAdapterRdma | Where-Object { $_.InterfaceDescription -like 'Hyper-V Virtual Ethernet*' } | ForEach-Object {
        [pscustomobject]@{ Name = $_.Name; Enabled = [bool]$_.Enabled }
    })

    $o.VSwitches = @(Get-VMSwitch | ForEach-Object {
        [pscustomobject]@{
            Name = $_.Name; SwitchType = [string]$_.SwitchType; SET = [bool]$_.EmbeddedTeamingEnabled
            Members = (@($_.NetAdapterInterfaceDescriptions) -join '; ')
        }
    })

    $fc = @(Get-NetQosFlowControl)
    $o.PfcPriorities = (@($fc | Where-Object Enabled | ForEach-Object { $_.Priority }) -join ',')
    $o.QosPolicies   = @(Get-NetQosPolicy).Count
    $o.DcbxWilling   = $null
    $dcbx = Get-NetQosDcbxSetting
    if ($dcbx) { $o.DcbxWilling = [bool](@($dcbx)[0].Willing) }

    # --- Drivers / firmware ---
    $o.StorageControllers = @(Get-CimInstance Win32_PnPSignedDriver -Filter "DeviceClass='SCSIADAPTER'" | Where-Object { $_.DeviceName } | ForEach-Object {
        [pscustomobject]@{ DeviceName = $_.DeviceName; Provider = $_.DriverProviderName; Version = $_.DriverVersion; Date = $_.DriverDate }
    })
    $o.EsrtFirmware = @(Get-CimInstance Win32_PnPSignedDriver -Filter "DeviceClass='FIRMWARE'" | Where-Object { $_.DeviceName } | ForEach-Object {
        [pscustomobject]@{ DeviceName = $_.DeviceName; Version = $_.DriverVersion }
    })
    $o.ProblemDevices = @(Get-CimInstance Win32_PnPEntity -Filter 'ConfigManagerErrorCode <> 0 AND ConfigManagerErrorCode <> 22 AND ConfigManagerErrorCode <> 45' | ForEach-Object {
        [pscustomobject]@{ Name = $_.Name; Code = $_.ConfigManagerErrorCode; Class = $_.PNPClass }
    })

    # --- File system minifilters (AV / EDR / backup agents) ---
    $filters = New-Object System.Collections.Generic.List[object]
    $lines = @(fltmc.exe filters 2>$null)
    $started = $false
    foreach ($ln in $lines) {
        if ($ln -match '^-{5,}') { $started = $true; continue }
        if (-not $started -or -not $ln.Trim()) { continue }
        $name = ($ln.Trim() -split '\s+')[0]
        $company = ''; $path = ''
        $sd = Get-CimInstance Win32_SystemDriver -Filter ("Name='" + $name.Replace("'", "''") + "'")
        if ($sd -and $sd.PathName) {
            $path = $sd.PathName -replace '^\\\?\?\\', '' -replace '^\\SystemRoot', $env:SystemRoot
            if ($path -match '^(?i)system32\\') { $path = Join-Path $env:SystemRoot $path }
            if (Test-Path -LiteralPath $path) { $company = [string](Get-Item -LiteralPath $path).VersionInfo.CompanyName }
        }
        $filters.Add([pscustomobject]@{ Name = $name; Company = $company; Path = $path })
    }
    $o.Filters = $filters.ToArray()

    # --- Hyper-V ---
    $o.VMHost = $null
    $vh = Get-VMHost
    if ($vh) {
        $o.VMHost = [pscustomobject]@{
            MigrationEnabled = [bool]$vh.VirtualMachineMigrationEnabled
            MigrationAuth    = [string]$vh.VirtualMachineMigrationAuthenticationType
            MigrationPerf    = [string]$vh.VirtualMachineMigrationPerformanceOption
            MaxMigrations    = $vh.MaximumVirtualMachineMigrations
        }
    }
    $o.VMs = @(Get-VM | ForEach-Object {
        $vm = $_
        $vhds = @(Get-VMHardDiskDrive -VM $vm | Where-Object { $_.Path } | ForEach-Object { try { Get-VHD -Path $_.Path -ErrorAction Stop } catch { } })
        $vSize = 0.0; $vUsed = 0.0
        foreach ($vh in $vhds) { $vSize += [double]$vh.Size; $vUsed += [double]$vh.FileSize }
        [pscustomobject]@{
            Name = $vm.Name; State = [string]$vm.State; IsClustered = [bool]$vm.IsClustered; Version = [string]$vm.Version
            Generation = $vm.Generation; vCPU = $vm.ProcessorCount
            MemoryGB = [math]::Round($vm.MemoryStartup / 1GB, 1); DynamicMemory = [bool]$vm.DynamicMemoryEnabled
            Uptime = [string]$vm.Uptime
            ConfigPath = $vm.ConfigurationLocation
            Disks = (@(Get-VMHardDiskDrive -VM $vm | ForEach-Object { $_.Path }) -join '; ')
            Dvd   = (@(Get-VMDvdDrive -VM $vm | Where-Object { $_.Path } | ForEach-Object { $_.Path }) -join '; ')
            Switches = (@(Get-VMNetworkAdapter -VM $vm | ForEach-Object { $_.SwitchName } | Sort-Object -Unique) -join ', ')
            DiskGB = [math]::Round($vSize / 1GB, 1); DiskUsedGB = [math]::Round($vUsed / 1GB, 1)
        }
    })

    # --- Host vNICs (pre-upgrade networking capture) ---
    $rdmaAll = @{}
    foreach ($r in @(Get-NetAdapterRdma)) { $rdmaAll[$r.Name] = [bool]$r.Enabled }
    $tmap = @(Get-VMNetworkAdapterTeamMapping -ManagementOS)
    $o.HostVnics = @(Get-VMNetworkAdapter -ManagementOS | ForEach-Object {
        $v = $_
        $vl = Get-VMNetworkAdapterVlan -VMNetworkAdapter $v
        $alias = 'vEthernet (' + $v.Name + ')'
        $map = @($tmap | Where-Object { ($_.ParentAdapter -and $_.ParentAdapter.Name -eq $v.Name) -or $_.Name -eq $v.Name } | ForEach-Object { $_.NetAdapterName })
        [pscustomobject]@{
            Name = $v.Name; Switch = $v.SwitchName; Mac = $v.MacAddress
            VlanMode = [string]$vl.OperationMode; Vlan = [string]$vl.AccessVlanId
            RDMA = $(if ($rdmaAll.ContainsKey($alias)) { [string]$rdmaAll[$alias] } else { '-' })
            TeamMapping = ($map -join ', ')
            IPs = (@($v.IPAddresses) | Where-Object { $_ -notmatch '^fe80' }) -join ', '
        }
    })

    $o.IpConfig = @(Get-NetIPConfiguration | ForEach-Object {
        [pscustomobject]@{
            Interface = $_.InterfaceAlias; Description = $_.InterfaceDescription
            IPv4 = (@($_.IPv4Address) | ForEach-Object { $_.IPAddress + '/' + $_.PrefixLength }) -join ', '
            Gateway = (@($_.IPv4DefaultGateway) | ForEach-Object { $_.NextHop }) -join ', '
            DNS = (@($_.DNSServer) | Where-Object { $_.AddressFamily -eq 2 } | ForEach-Object { $_.ServerAddresses }) -join ', '
        }
    })

    # --- Installed third-party software ---
    $keys = @('HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*')
    $o.Software = @(Get-ItemProperty -Path $keys | Where-Object { $_.DisplayName -and -not $_.SystemComponent -and $_.Publisher -notmatch 'Microsoft' } |
        Sort-Object DisplayName -Unique | ForEach-Object {
            [pscustomobject]@{ Name = $_.DisplayName; Version = $_.DisplayVersion; Publisher = $_.Publisher; Installed = $_.InstallDate }
        })

    # --- Recent updates ---
    $o.Hotfixes = @()
    try {
        $o.Hotfixes = @(@(Get-HotFix | Sort-Object InstalledOn -Descending)[0..9] | Where-Object { $_ } | ForEach-Object {
            [pscustomobject]@{ KB = $_.HotFixID; Description = $_.Description; InstalledOn = $_.InstalledOn }
        })
    } catch { }

    # --- Roles / features ---
    $o.Features = ''
    try { $o.Features = (@(Get-WindowsFeature -ErrorAction Stop | Where-Object { $_.Installed -and $_.FeatureType -ne 'Role Service' -and $_.Depth -le 2 } | ForEach-Object { $_.Name }) -join ', ') } catch { }

    # --- Power plan ---
    $o.PowerPlan = ''
    try {
        $pp = Get-CimInstance -Namespace 'root\cimv2\power' -ClassName Win32_PowerPlan -Filter 'IsActive=True' -ErrorAction Stop
        $o.PowerPlan = [string]$pp.ElementName
    } catch { }

    # --- Recent errors (7 days) ---
    $since = (Get-Date).AddDays(-7)
    $ev = New-Object System.Collections.Generic.List[object]
    $queries = @(
        @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-FailoverClustering'; Level = 1, 2; StartTime = $since }
        @{ LogName = 'Microsoft-Windows-FailoverClustering/Operational'; Level = 1, 2; StartTime = $since }
        @{ LogName = 'Microsoft-Windows-StorageSpaces-Driver/Operational'; Level = 1, 2; StartTime = $since }
        @{ LogName = 'Microsoft-Windows-Hyper-V-VMMS-Admin'; Level = 1, 2; StartTime = $since }
        @{ LogName = 'Microsoft-Windows-SMBClient/Connectivity'; Level = 1, 2; StartTime = $since }
    )
    foreach ($q in $queries) {
        foreach ($e in @(Get-WinEvent -FilterHashtable $q -MaxEvents 25 -ErrorAction SilentlyContinue)) {
            $msg = [string]$e.Message
            if ($msg.Length -gt 300) { $msg = $msg.Substring(0, 300) + '...' }
            $ev.Add([pscustomobject]@{ Time = $e.TimeCreated; Log = $e.LogName; Id = $e.Id; Level = $e.LevelDisplayName; Message = ($msg -replace '\s+', ' ') })
        }
    }
    $o.Events = $ev.ToArray()

    # --- SMB connections (shows which networks really carry S2D / CSV / SMB live migration) ---
    $o.SmbConnections = @(Get-SmbMultichannelConnection -ErrorAction SilentlyContinue | ForEach-Object {
        [pscustomobject]@{ Server = [string]$_.ServerName; ClientIP = [string]$_.ClientIpAddress; ServerIP = [string]$_.ServerIpAddress
                           Rdma = ([bool]$_.ClientRdmaCapable -and [bool]$_.ServerRdmaCapable); Selected = [bool]$_.Selected }
    })

    # --- Local disks / partitions (OS disk and anything not in the S2D pool) ---
    $o.Partitions = @()
    try {
        $o.Partitions = @(Get-Disk -ErrorAction Stop | Where-Object { [string]$_.BusType -ne 'Spaces' } | ForEach-Object {
            $dk = $_
            $parts = @(Get-Partition -DiskNumber $dk.Number -ErrorAction SilentlyContinue)
            if ($parts.Count -eq 0) {
                [pscustomobject]@{ Disk = $dk.Number; DiskName = $dk.FriendlyName; Bus = [string]$dk.BusType; Style = [string]$dk.PartitionStyle
                    DiskGB = [math]::Round($dk.Size / 1GB, 1); Boot = [bool]$dk.IsBoot; System = [bool]$dk.IsSystem; Partition = ''; Type = '(no partitions)'
                    Letter = ''; SizeGB = ''; FileSystem = ''; Label = ''; FreeGB = ''; AllocUnit = ''; Health = [string]$dk.HealthStatus }
            }
            foreach ($pt in $parts) {
                $v = $null; try { $v = Get-Volume -Partition $pt -ErrorAction Stop } catch { }
                [pscustomobject]@{
                    Disk = $dk.Number; DiskName = $dk.FriendlyName; Bus = [string]$dk.BusType; Style = [string]$dk.PartitionStyle
                    DiskGB = [math]::Round($dk.Size / 1GB, 1); Boot = [bool]$dk.IsBoot; System = [bool]$dk.IsSystem
                    Partition = $pt.PartitionNumber; Type = [string]$pt.Type
                    Letter = $(if ($pt.DriveLetter -and [int][char]$pt.DriveLetter -gt 0) { [string]$pt.DriveLetter + ':' } else { '' })
                    SizeGB = [math]::Round($pt.Size / 1GB, 2)
                    FileSystem = $(if ($v) { [string]$v.FileSystemType } else { '' }); Label = $(if ($v) { [string]$v.FileSystemLabel } else { '' })
                    FreeGB = $(if ($v) { [math]::Round($v.SizeRemaining / 1GB, 1) } else { '' }); AllocUnit = $(if ($v) { [string]$v.AllocationUnitSize } else { '' })
                    Health = $(if ($v) { [string]$v.HealthStatus } else { [string]$dk.HealthStatus })
                }
            }
        })
    } catch { }

    # --- BMC (iLO / iDRAC / XCC / any IPMI BMC) via in-band IPMI ---
    # Uses the Microsoft Generic IPMI driver (root\wmi Microsoft_IPMI). Vendor neutral, read-only.
    $o.Bmc = $null
    try {
        $ipmi = @(Get-WmiObject -Namespace 'root\wmi' -Class 'Microsoft_IPMI' -ErrorAction Stop)
        if ($ipmi.Count) {
            $ipmi = $ipmi[0]
            $send = {
                param([byte]$NetFn, [byte]$Cmd, [byte[]]$Data)
                $req = $ipmi.GetMethodParameters('RequestResponse')
                $req.NetworkFunction = $NetFn; $req.Command = $Cmd; $req.Lun = 0; $req.ResponderAddress = 0x20
                if ($Data.Length -gt 0) { $req.RequestData = $Data; $req.RequestDataSize = [uint32]$Data.Length }
                else { $req.RequestData = [byte[]]@(0); $req.RequestDataSize = 0 }
                $r = $ipmi.PSBase.InvokeMethod('RequestResponse', $req, $null)
                ,[byte[]]$r.ResponseData
            }
            $b = [ordered]@{ Source = 'IPMI'; Vendor = ''; ManufacturerId = 0; FirmwareVersion = ''; IpmiVersion = ''
                             Channel = $null; IPAddress = ''; IPSource = ''; Subnet = ''; Gateway = ''; MAC = ''; Vlan = '' }
            $dev = & $send 0x06 0x01 ([byte[]]@())
            if ($dev.Length -ge 12 -and $dev[0] -eq 0) {
                $b.FirmwareVersion = [string]($dev[3] -band 0x7F) + '.' + ('{0:x2}' -f $dev[4])
                $b.IpmiVersion = [string]($dev[5] -band 0x0F) + '.' + [string](($dev[5] -shr 4) -band 0x0F)
                $mid = [int]$dev[7] + ([int]$dev[8] -shl 8) + ([int]$dev[9] -shl 16)
                $b.ManufacturerId = $mid
                $vendors = @{ 11 = 'HPE'; 674 = 'Dell'; 2 = 'IBM'; 19046 = 'Lenovo'; 20301 = 'IBM/Lenovo'; 10876 = 'Supermicro'; 343 = 'Intel'; 7244 = 'Quanta'; 10368 = 'Fujitsu'; 5771 = 'Cisco'; 47488 = 'Gigabyte' }
                if ($vendors.ContainsKey($mid)) { $b.Vendor = $vendors[$mid] } else { $b.Vendor = 'IANA ' + $mid }
            }
            # Find the LAN channel: first channel returning a non-zero IP
            $chDiag = @()
            foreach ($ch in 1, 2, 3, 4, 5, 6, 7, 8, 14) {
                $ip = @()
                try { $ip = & $send 0x0C 0x02 ([byte[]]@($ch, 3, 0, 0)) } catch { }
                if ($ip.Length -ge 6) { $chDiag += ('ch' + $ch + ':cc=' + ('{0:X2}' -f $ip[0]) + ',ip=' + (($ip[2..5] | ForEach-Object { [string]$_ }) -join '.')) }
                elseif ($ip.Length -ge 1) { $chDiag += ('ch' + $ch + ':cc=' + ('{0:X2}' -f $ip[0])) }
                if ($ip.Length -ge 6 -and $ip[0] -eq 0 -and ($ip[2] + $ip[3] + $ip[4] + $ip[5]) -gt 0) {
                    $b.Channel = $ch
                    $b.IPAddress = ($ip[2..5] | ForEach-Object { [string]$_ }) -join '.'
                    $src = & $send 0x0C 0x02 ([byte[]]@($ch, 4, 0, 0))
                    if ($src.Length -ge 3 -and $src[0] -eq 0) { $b.IPSource = @{ 0 = 'Unspecified'; 1 = 'Static'; 2 = 'DHCP'; 3 = 'BIOS'; 4 = 'Other' }[[int]($src[2] -band 0x0F)] }
                    $mac = & $send 0x0C 0x02 ([byte[]]@($ch, 5, 0, 0))
                    if ($mac.Length -ge 8 -and $mac[0] -eq 0) { $b.MAC = ($mac[2..7] | ForEach-Object { '{0:X2}' -f $_ }) -join ':' }
                    $sn = & $send 0x0C 0x02 ([byte[]]@($ch, 6, 0, 0))
                    if ($sn.Length -ge 6 -and $sn[0] -eq 0) { $b.Subnet = ($sn[2..5] | ForEach-Object { [string]$_ }) -join '.' }
                    $gw = & $send 0x0C 0x02 ([byte[]]@($ch, 12, 0, 0))
                    if ($gw.Length -ge 6 -and $gw[0] -eq 0) { $b.Gateway = ($gw[2..5] | ForEach-Object { [string]$_ }) -join '.' }
                    $vl = & $send 0x0C 0x02 ([byte[]]@($ch, 20, 0, 0))
                    if ($vl.Length -ge 4 -and $vl[0] -eq 0) {
                        $vid = [int]$vl[2] + (([int]$vl[3] -band 0x0F) -shl 8)
                        if ($vl[3] -band 0x80) { $b.Vlan = [string]$vid } else { $b.Vlan = 'none' }
                    }
                    break
                }
            }
            if (-not $b.IPAddress) { $b.Source = 'IPMI responded but no LAN IP on channels 1-8/14 (' + ($chDiag -join ' ') + ')' }
            $o.Bmc = [pscustomobject]$b
        }
    } catch { }
    if (-not $o.Bmc) {
        $hasDev = @(Get-CimInstance Win32_PnPEntity -Filter "PNPDeviceID LIKE 'ACPI\\IPI0001%'").Count -gt 0
        $o.Bmc = [pscustomobject]@{ Source = $(if ($hasDev) { 'IPMI device present, driver not responding' } else { 'No IPMI device' }); Vendor = ''; ManufacturerId = 0; FirmwareVersion = ''; IpmiVersion = ''; Channel = $null; IPAddress = ''; IPSource = ''; Subnet = ''; Gateway = ''; MAC = ''; Vlan = '' }
    }

    # S2D cache hit/miss sample (counter set only exists when S2D binds a cache tier)
    $o.CacheCounters = $false; $o.CacheHitReadsSec = $null; $o.CacheMissReadsSec = $null
    try {
        $set = Get-Counter -ListSet 'Cluster Storage Hybrid Disks' -ErrorAction Stop
        $paths = @($set.PathsWithInstances | Where-Object { $_ -match '\(_Total\)\\Cache (Hit|Miss) Reads/sec$' })
        if ($paths.Count -eq 2) {
            $smp = Get-Counter -Counter $paths -SampleInterval 1 -MaxSamples 5 -ErrorAction Stop
            $all = @($smp | ForEach-Object { $_.CounterSamples })
            $o.CacheCounters = $true
            $o.CacheHitReadsSec  = [math]::Round((@($all | Where-Object { $_.Path -match 'Cache Hit Reads' })  | Measure-Object CookedValue -Average).Average, 1)
            $o.CacheMissReadsSec = [math]::Round((@($all | Where-Object { $_.Path -match 'Cache Miss Reads' }) | Measure-Object CookedValue -Average).Average, 1)
        }
    } catch { }

    [pscustomobject]$o
}

# ---------------------------------------------------------------------------
# Redfish (optional, runs from this host)
# ---------------------------------------------------------------------------
function Initialize-RedfishTls {
    if ($PSVersionTable.PSVersion.Major -ge 6) { return }
    if (-not ('S2DReadinessTrustAll' -as [type])) {
        Add-Type -TypeDefinition @'
using System.Net;
using System.Security.Cryptography.X509Certificates;
public class S2DReadinessTrustAll : ICertificatePolicy {
    public bool CheckValidationResult(ServicePoint sp, X509Certificate cert, WebRequest req, int problem) { return true; }
}
'@
    }
    [System.Net.ServicePointManager]::CertificatePolicy = New-Object S2DReadinessTrustAll
    [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12
}

function Invoke-Redfish([string]$Uri, [switch]$NoAuth, [int]$Timeout = 30) {
    $h = @{ Accept = 'application/json'; 'OData-Version' = '4.0' }
    if (-not $NoAuth) {
        $pair  = $BmcCredential.UserName + ':' + $BmcCredential.GetNetworkCredential().Password
        $h.Authorization = 'Basic ' + [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($pair))
    }
    $p = @{ Uri = $Uri; Method = 'Get'; Headers = $h; TimeoutSec = $Timeout; ErrorAction = 'Stop' }
    if ($PSVersionTable.PSVersion.Major -ge 6) { $p.SkipCertificateCheck = $true }
    Invoke-RestMethod @p
}

function Get-RfProp($Obj, [string[]]$Path) {
    # Safe nested property read: Get-RfProp $x 'Status','Health'
    $cur = $Obj
    foreach ($pp in $Path) {
        if ($null -eq $cur) { return $null }
        if ($cur.PSObject.Properties[$pp]) { $cur = $cur.$pp } else { return $null }
    }
    return $cur
}

function Get-RfMembers($Base, $Collection) {
    $out = @()
    if (-not $Collection) { return $out }
    foreach ($m in @(Get-RfProp $Collection 'Members')) {
        $id = Get-RfProp $m '@odata.id'
        if (-not $id) { continue }
        try { $out += , (Invoke-Redfish ($Base + $id)) } catch { }
    }
    return $out
}

function Test-RedfishService([string]$Address) {
    # Unauthenticated service root - works without credentials on iLO 4/5/6, iDRAC 8/9, XCC, most BMCs
    $r = [ordered]@{ Reachable = $false; Product = ''; Vendor = ''; RedfishVersion = ''; ManagerType = ''; ManagerFirmware = ''; Error = '' }
    try {
        $root = Invoke-Redfish ('https://' + $Address + '/redfish/v1') -NoAuth -Timeout 10
        $r.Reachable = $true
        $r.Product = [string](Get-RfProp $root 'Product')
        $r.Vendor = [string](Get-RfProp $root 'Vendor')
        $r.RedfishVersion = [string](Get-RfProp $root 'RedfishVersion')
        foreach ($oem in @('Hpe', 'Hp')) {
            $mgr = @(Get-RfProp $root 'Oem', $oem, 'Manager')
            if ($mgr.Count -and $mgr[0]) {
                $r.ManagerType = [string](Get-RfProp $mgr[0] 'ManagerType')
                $r.ManagerFirmware = [string](Get-RfProp $mgr[0] 'ManagerFirmwareVersion')
                if (-not $r.Vendor) { $r.Vendor = 'HPE' }
            }
        }
    } catch { $r.Error = $_.Exception.Message }
    return [pscustomobject]$r
}

function Get-RedfishFirmware([string]$Address) {
    $base = 'https://' + $Address
    $out = New-Object System.Collections.Generic.List[object]
    try {
        $inv = Invoke-Redfish ($base + '/redfish/v1/UpdateService/FirmwareInventory')
        foreach ($item in (Get-RfMembers $base $inv)) {
            $id = [string](Get-RfProp $item '@odata.id')
            if ($id -match '/Previous') { continue }   # Dell keeps previous versions
            $ver = [string](Get-RfProp $item 'Version')
            if (-not $ver) { continue }
            $out.Add([pscustomobject]@{ Component = [string](Get-RfProp $item 'Name'); Version = $ver; Id = [string](Get-RfProp $item 'Id') })
        }
    } catch { }
    if ($out.Count -eq 0) {
        # iLO 4 layout: /Systems/1/FirmwareInventory with arrays of {Name, VersionString}
        try {
            $fi = Invoke-Redfish ($base + '/redfish/v1/Systems/1/FirmwareInventory')
            $cur = Get-RfProp $fi 'Current'
            if ($cur) {
                foreach ($pp in $cur.PSObject.Properties) {
                    foreach ($e in @($pp.Value)) {
                        $ver = [string](Get-RfProp $e 'VersionString')
                        if ($ver) { $out.Add([pscustomobject]@{ Component = [string](Get-RfProp $e 'Name'); Version = $ver; Id = $pp.Name }) }
                    }
                }
            }
        } catch { }
    }
    return $out.ToArray()
}

function Get-RedfishHealth([string]$Address, [int]$LogDays = 30) {
    $base = 'https://' + $Address
    $res = [ordered]@{
        ManagerModel = ''; ManagerFirmware = ''; ManagerHealth = ''
        SystemModel = ''; SystemSerial = ''; BiosVersion = ''; PowerState = ''; SystemHealth = ''; MemoryHealth = ''; CpuHealth = ''
        PsuSummary = ''; PsuBad = @(); PsuRedundancy = ''; FanBad = @(); TempBad = @(); Log = @(); Errors = @()
    }
    try {
        $mgrs = Get-RfMembers $base (Invoke-Redfish ($base + '/redfish/v1/Managers'))
        if ($mgrs.Count) {
            $m = $mgrs[0]
            $res.ManagerModel = [string](Get-RfProp $m 'Model')
            $res.ManagerFirmware = [string](Get-RfProp $m 'FirmwareVersion')
            $res.ManagerHealth = [string](Get-RfProp $m 'Status', 'Health')
        }
    } catch { $res.Errors += 'Managers: ' + $_.Exception.Message }

    $sys = $null
    try {
        $syss = Get-RfMembers $base (Invoke-Redfish ($base + '/redfish/v1/Systems'))
        if ($syss.Count) {
            $sys = $syss[0]
            $res.SystemModel = [string](Get-RfProp $sys 'Model')
            $res.SystemSerial = [string](Get-RfProp $sys 'SerialNumber')
            $res.BiosVersion = [string](Get-RfProp $sys 'BiosVersion')
            $res.PowerState = [string](Get-RfProp $sys 'PowerState')
            $res.SystemHealth = [string](Get-RfProp $sys 'Status', 'HealthRollup')
            if (-not $res.SystemHealth) { $res.SystemHealth = [string](Get-RfProp $sys 'Status', 'Health') }
            $res.MemoryHealth = [string](Get-RfProp $sys 'MemorySummary', 'Status', 'HealthRollup')
            if (-not $res.MemoryHealth) { $res.MemoryHealth = [string](Get-RfProp $sys 'MemorySummary', 'Status', 'Health') }
            $res.CpuHealth = [string](Get-RfProp $sys 'ProcessorSummary', 'Status', 'HealthRollup')
            if (-not $res.CpuHealth) { $res.CpuHealth = [string](Get-RfProp $sys 'ProcessorSummary', 'Status', 'Health') }
        }
    } catch { $res.Errors += 'Systems: ' + $_.Exception.Message }

    try {
        $chs = Get-RfMembers $base (Invoke-Redfish ($base + '/redfish/v1/Chassis'))
        $ch = $null
        foreach ($c in $chs) { if (Get-RfProp $c 'Power') { $ch = $c; break } }
        if (-not $ch -and $chs.Count) { $ch = $chs[0] }
        if ($ch) {
            $pwrLink = Get-RfProp $ch 'Power', '@odata.id'
            if ($pwrLink) {
                $pwr = Invoke-Redfish ($base + $pwrLink)
                $psus = @(Get-RfProp $pwr 'PowerSupplies')
                $okCount = 0
                foreach ($ps in $psus) {
                    $hl = [string](Get-RfProp $ps 'Status', 'Health'); $st = [string](Get-RfProp $ps 'Status', 'State')
                    if ($st -eq 'Absent') { continue }
                    if ($hl -eq 'OK') { $okCount++ } else { $res.PsuBad += ([string](Get-RfProp $ps 'Name') + ' ' + $st + '/' + $hl) }
                }
                $present = @($psus | Where-Object { [string](Get-RfProp $_ 'Status', 'State') -ne 'Absent' }).Count
                $res.PsuSummary = [string]$okCount + ' of ' + $present + ' OK'
                $red = @(Get-RfProp $pwr 'Redundancy')
                if ($red.Count -and $red[0]) { $res.PsuRedundancy = [string](Get-RfProp $red[0] 'Status', 'Health') + ' (' + [string](Get-RfProp $red[0] 'Mode') + ')' }
            }
            $thLink = Get-RfProp $ch 'Thermal', '@odata.id'
            if ($thLink) {
                $th = Invoke-Redfish ($base + $thLink)
                foreach ($f in @(Get-RfProp $th 'Fans')) {
                    $hl = [string](Get-RfProp $f 'Status', 'Health'); $st = [string](Get-RfProp $f 'Status', 'State')
                    if ($st -ne 'Absent' -and $hl -and $hl -ne 'OK') {
                        $fn = [string](Get-RfProp $f 'Name'); if (-not $fn) { $fn = [string](Get-RfProp $f 'FanName') }
                        $res.FanBad += ($fn + ' ' + $hl)
                    }
                }
                foreach ($t in @(Get-RfProp $th 'Temperatures')) {
                    $hl = [string](Get-RfProp $t 'Status', 'Health'); $st = [string](Get-RfProp $t 'Status', 'State')
                    if ($st -ne 'Absent' -and $hl -and $hl -ne 'OK') { $res.TempBad += ([string](Get-RfProp $t 'Name') + ' ' + [string](Get-RfProp $t 'ReadingCelsius') + 'C ' + $hl) }
                }
            }
        }
    } catch { $res.Errors += 'Chassis: ' + $_.Exception.Message }

    # Logs (IML / SEL / Lifecycle): critical + warning entries in the last N days
    $since = (Get-Date).AddDays(-$LogDays)
    $logRows = New-Object System.Collections.Generic.List[object]
    $svcLinks = @()
    if ($sys) { $l = Get-RfProp $sys 'LogServices', '@odata.id'; if ($l) { $svcLinks += $l } }
    foreach ($mg in @('/redfish/v1/Managers/1/LogServices', '/redfish/v1/Managers/iDRAC.Embedded.1/LogServices')) { $svcLinks += $mg }
    foreach ($sl in ($svcLinks | Select-Object -Unique)) {
        try {
            $svcs = Get-RfMembers $base (Invoke-Redfish ($base + $sl))
            foreach ($svc in $svcs) {
                $svcName = [string](Get-RfProp $svc 'Id')
                $entLink = Get-RfProp $svc 'Entries', '@odata.id'
                if (-not $entLink) { continue }
                $ents = Invoke-Redfish ($base + $entLink)
                $items = @(Get-RfProp $ents 'Members')
                if ($items.Count -and -not (Get-RfProp $items[0] 'Message') -and -not (Get-RfProp $items[0] 'Severity')) {
                    # members are links only - fetch the last 40
                    $start = [math]::Max(0, $items.Count - 40)
                    $fetched = @()
                    for ($i = $start; $i -lt $items.Count; $i++) { try { $fetched += , (Invoke-Redfish ($base + (Get-RfProp $items[$i] '@odata.id'))) } catch { } }
                    $items = $fetched
                }
                foreach ($e in $items) {
                    $sev = [string](Get-RfProp $e 'Severity')
                    if ($sev -notmatch 'Critical|Warning') { continue }
                    $created = $null
                    $cs = [string](Get-RfProp $e 'Created')
                    if ($cs) { try { $created = [datetime]::Parse($cs, $Inv) } catch { } }
                    if ($created -and $created -lt $since) { continue }
                    $logRows.Add([pscustomobject]@{ Log = $svcName; Time = $created; Severity = $sev; Message = [string](Get-RfProp $e 'Message') })
                }
            }
        } catch { }
    }
    $res.Log = $logRows.ToArray()
    return [pscustomobject]$res
}

# ---------------------------------------------------------------------------
# Native .xlsx writer (no Excel / modules needed)
# ---------------------------------------------------------------------------
function ConvertTo-XmlText([object]$Value) {
    if ($null -eq $Value) { return '' }
    if ($Value -is [datetime]) { $s = $Value.ToString('yyyy-MM-dd HH:mm') }
    elseif ($Value -is [array]) { $s = (@($Value) | ForEach-Object { [string]$_ }) -join '; ' }
    else { $s = [string]$Value }
    $s = [regex]::Replace($s, '[\x00-\x08\x0B\x0C\x0E-\x1F]', '')
    if ($s.Length -gt 32000) { $s = $s.Substring(0, 32000) }
    return [System.Security.SecurityElement]::Escape($s)
}

function Get-ColumnName([int]$Index) {
    $s = ''
    while ($Index -gt 0) {
        $m = ($Index - 1) % 26
        $s = [string][char](65 + $m) + $s
        $Index = [int][math]::Floor(($Index - 1) / 26)
    }
    return $s
}

function Add-ZipText($Zip, [string]$Name, [string]$Content) {
    $enc = New-Object System.Text.UTF8Encoding($false)
    $entry = $Zip.CreateEntry($Name)
    $w = New-Object System.IO.StreamWriter($entry.Open(), $enc)
    $w.Write($Content)
    $w.Dispose()
}

function Export-Xlsx {
    param([string]$Path, [System.Collections.Specialized.OrderedDictionary]$Sheets)

    Add-Type -AssemblyName System.IO.Compression
    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }

    # style ids: 0 normal, 1 header, 2 PASS, 3 WARN, 4 FAIL, 5 INFO, 6 wrap
    $styleFor = @{ 'PASS' = 2; 'WARN' = 3; 'FAIL' = 4; 'INFO' = 5; 'YES' = 2; 'NO' = 3 }
    $statusCols = @('Status', 'Consistent')
    $wrapCols   = @('Detail', 'Fix', 'Value', 'Disks', 'Dvd', 'Members', 'Path', 'Features', 'IPs', 'DNS', 'IPv4')

    $nsMain = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $nsRel  = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

    $fs  = [System.IO.File]::Open($Path, [System.IO.FileMode]::CreateNew)
    $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        $names = @($Sheets.Keys)
        $definedNames = New-Object System.Text.StringBuilder

        for ($si = 0; $si -lt $names.Count; $si++) {
            $sheetName = [string]$names[$si]
            Write-Host ('    sheet ' + ($si + 1) + '/' + $names.Count + ': ' + $sheetName) -ForegroundColor DarkGray
            $rows = @($Sheets[$sheetName])
            if ($rows.Count -eq 0) { $rows = @([pscustomobject]@{ Info = 'No data collected' }) }
            $headers = @($rows[0].PSObject.Properties | ForEach-Object { $_.Name })

            # column widths
            $widths = @{}
            foreach ($h in $headers) { $widths[$h] = $h.Length + 2 }
            foreach ($r in $rows) {
                foreach ($h in $headers) {
                    $v = ConvertTo-XmlText $r.$h
                    $len = [math]::Min($v.Length + 2, 200)
                    if ($len -gt $widths[$h]) { $widths[$h] = $len }
                }
            }

            $sb = New-Object System.Text.StringBuilder
            [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
            [void]$sb.Append('<worksheet xmlns="' + $nsMain + '" xmlns:r="' + $nsRel + '">')
            [void]$sb.Append('<sheetViews><sheetView workbookViewId="0"' + $(if ($si -eq 0) { ' tabSelected="1"' } else { '' }) + '>')
            [void]$sb.Append('<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>')
            [void]$sb.Append('<cols>')
            for ($ci = 0; $ci -lt $headers.Count; $ci++) {
                $h = $headers[$ci]
                $cap = 45
                if ($wrapCols -contains $h) { $cap = 70 }
                $w = [math]::Max(8, [math]::Min($widths[$h], $cap))
                [void]$sb.Append('<col min="' + ($ci + 1) + '" max="' + ($ci + 1) + '" width="' + $w + '" customWidth="1"/>')
            }
            [void]$sb.Append('</cols><sheetData>')

            # header row
            [void]$sb.Append('<row r="1">')
            for ($ci = 0; $ci -lt $headers.Count; $ci++) {
                $ref = (Get-ColumnName ($ci + 1)) + '1'
                [void]$sb.Append('<c r="' + $ref + '" t="inlineStr" s="1"><is><t xml:space="preserve">' + (ConvertTo-XmlText $headers[$ci]) + '</t></is></c>')
            }
            [void]$sb.Append('</row>')

            $rn = 1
            foreach ($r in $rows) {
                $rn++
                [void]$sb.Append('<row r="' + $rn + '">')
                for ($ci = 0; $ci -lt $headers.Count; $ci++) {
                    $h = $headers[$ci]
                    $text = ConvertTo-XmlText $r.$h
                    $style = 0
                    if ($statusCols -contains $h) {
                        $k = ([string]$r.$h).ToUpperInvariant()
                        if ($styleFor.ContainsKey($k)) { $style = $styleFor[$k] }
                    } elseif ($wrapCols -contains $h) { $style = 6 }
                    $ref = (Get-ColumnName ($ci + 1)) + $rn
                    [void]$sb.Append('<c r="' + $ref + '" t="inlineStr" s="' + $style + '"><is><t xml:space="preserve">' + $text + '</t></is></c>')
                }
                [void]$sb.Append('</row>')
            }
            [void]$sb.Append('</sheetData>')
            $lastRef = (Get-ColumnName $headers.Count) + $rn
            [void]$sb.Append('<autoFilter ref="A1:' + $lastRef + '"/>')
            [void]$sb.Append('</worksheet>')
            Add-ZipText $zip ('xl/worksheets/sheet' + ($si + 1) + '.xml') $sb.ToString()

            $absRef = "'" + $sheetName.Replace("'", "''") + "'!`$A`$1:`$" + (Get-ColumnName $headers.Count) + '$' + $rn
            [void]$definedNames.Append('<definedName name="_xlnm._FilterDatabase" localSheetId="' + $si + '" hidden="1">' + (ConvertTo-XmlText $absRef) + '</definedName>')
        }

        # workbook
        $wb = New-Object System.Text.StringBuilder
        [void]$wb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
        [void]$wb.Append('<workbook xmlns="' + $nsMain + '" xmlns:r="' + $nsRel + '"><sheets>')
        for ($si = 0; $si -lt $names.Count; $si++) {
            [void]$wb.Append('<sheet name="' + (ConvertTo-XmlText $names[$si]) + '" sheetId="' + ($si + 1) + '" r:id="rId' + ($si + 1) + '"/>')
        }
        [void]$wb.Append('</sheets><definedNames>' + $definedNames.ToString() + '</definedNames></workbook>')
        Add-ZipText $zip 'xl/workbook.xml' $wb.ToString()

        $rels = New-Object System.Text.StringBuilder
        [void]$rels.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
        [void]$rels.Append('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')
        for ($si = 0; $si -lt $names.Count; $si++) {
            [void]$rels.Append('<Relationship Id="rId' + ($si + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + ($si + 1) + '.xml"/>')
        }
        [void]$rels.Append('<Relationship Id="rId' + ($names.Count + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>')
        [void]$rels.Append('</Relationships>')
        Add-ZipText $zip 'xl/_rels/workbook.xml.rels' $rels.ToString()

        $styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<styleSheet xmlns="' + $nsMain + '">' +
            '<fonts count="2"><font><sz val="10"/><name val="Calibri"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>' +
            '<fills count="7">' +
            '<fill><patternFill patternType="none"/></fill>' +
            '<fill><patternFill patternType="gray125"/></fill>' +
            '<fill><patternFill patternType="solid"><fgColor rgb="FF1B3A6B"/><bgColor indexed="64"/></patternFill></fill>' +
            '<fill><patternFill patternType="solid"><fgColor rgb="FFC6EFCE"/><bgColor indexed="64"/></patternFill></fill>' +
            '<fill><patternFill patternType="solid"><fgColor rgb="FFFFEB9C"/><bgColor indexed="64"/></patternFill></fill>' +
            '<fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/><bgColor indexed="64"/></patternFill></fill>' +
            '<fill><patternFill patternType="solid"><fgColor rgb="FFDDEBF7"/><bgColor indexed="64"/></patternFill></fill>' +
            '</fills>' +
            '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
            '<cellXfs count="7">' +
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top"/></xf>' +
            '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>' +
            '<xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0" applyFill="1" applyAlignment="1"><alignment vertical="top"/></xf>' +
            '<xf numFmtId="0" fontId="0" fillId="4" borderId="0" xfId="0" applyFill="1" applyAlignment="1"><alignment vertical="top"/></xf>' +
            '<xf numFmtId="0" fontId="0" fillId="5" borderId="0" xfId="0" applyFill="1" applyAlignment="1"><alignment vertical="top"/></xf>' +
            '<xf numFmtId="0" fontId="0" fillId="6" borderId="0" xfId="0" applyFill="1" applyAlignment="1"><alignment vertical="top"/></xf>' +
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1" vertical="top"/></xf>' +
            '</cellXfs>' +
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
            '</styleSheet>'
        Add-ZipText $zip 'xl/styles.xml' $styles

        $ct = New-Object System.Text.StringBuilder
        [void]$ct.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
        [void]$ct.Append('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">')
        [void]$ct.Append('<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>')
        [void]$ct.Append('<Default Extension="xml" ContentType="application/xml"/>')
        [void]$ct.Append('<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>')
        for ($si = 0; $si -lt $names.Count; $si++) {
            [void]$ct.Append('<Override PartName="/xl/worksheets/sheet' + ($si + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
        }
        [void]$ct.Append('<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>')
        [void]$ct.Append('</Types>')
        Add-ZipText $zip '[Content_Types].xml' $ct.ToString()

        Add-ZipText $zip '_rels/.rels' ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
            '</Relationships>')
    }
    finally {
        $zip.Dispose()
        $fs.Dispose()
    }
}

# ---------------------------------------------------------------------------
# Self-contained HTML report (single file, no external assets)
# ---------------------------------------------------------------------------
function ConvertTo-HtmlText([object]$Value) {
    if ($null -eq $Value) { return '' }
    if ($Value -is [datetime]) { $s = $Value.ToString('yyyy-MM-dd HH:mm') }
    elseif ($Value -is [array]) { $s = (@($Value) | ForEach-Object { [string]$_ }) -join '; ' }
    else { $s = [string]$Value }
    return [System.Net.WebUtility]::HtmlEncode($s)
}

function ConvertTo-HtmlTable([object[]]$Rows, [string]$Id) {
    $rows = @($Rows | Where-Object { $null -ne $_ })
    if ($rows.Count -eq 0) { return '<p class="muted">No data collected.</p>' }
    $headers = @($rows[0].PSObject.Properties | ForEach-Object { $_.Name })
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<table id="' + $Id + '"><thead><tr>')
    for ($i = 0; $i -lt $headers.Count; $i++) {
        [void]$sb.Append('<th onclick="sortTable(''' + $Id + ''',' + $i + ')">' + (ConvertTo-HtmlText $headers[$i]) + '</th>')
    }
    [void]$sb.Append('</tr></thead><tbody>')
    foreach ($r in $rows) {
        $rowStatus = ''
        if ($r.PSObject.Properties['Status']) { $rowStatus = ([string]$r.Status).ToUpperInvariant() }
        [void]$sb.Append('<tr data-status="' + $rowStatus + '">')
        foreach ($h in $headers) {
            $v = $r.$h
            $txt = ConvertTo-HtmlText $v
            $cls = ''
            if ($h -eq 'Status' -or $h -eq 'Consistent') {
                $k = ([string]$v).ToUpperInvariant()
                switch ($k) {
                    'FAIL' { $cls = 'b fail' } 'WARN' { $cls = 'b warn' } 'INFO' { $cls = 'b info' } 'PASS' { $cls = 'b pass' }
                    'YES'  { $cls = 'b pass' } 'NO'   { $cls = 'b warn' }
                }
            }
            if ($cls) { [void]$sb.Append('<td><span class="' + $cls + '">' + $txt + '</span></td>') }
            elseif ($h -eq 'Fix' -and $txt) { [void]$sb.Append('<td class="fix">' + $txt + '</td>') }
            else { [void]$sb.Append('<td>' + $txt + '</td>') }
        }
        [void]$sb.Append('</tr>')
    }
    [void]$sb.Append('</tbody></table>')
    return $sb.ToString()
}

# ---------------------------------------------------------------------------
# SVG diagrams (topology + storage) - generated from collected data
# ---------------------------------------------------------------------------
$Inv = [System.Globalization.CultureInfo]::InvariantCulture
$Col = @{ Fail = '#e5484d'; Warn = '#f5a524'; Info = '#3e8ed0'; Pass = '#30a46c'; Muted = '#8693a3'; Grey = '#5b6672'
          Text = '#d8dee6'; Panel = '#1d2630'; Panel2 = '#232e3a'; Line = '#2a3542'; Accent = '#4c9be8' }

function Rn([double]$v) { return ([math]::Round($v, 1)).ToString($Inv) }
function F0([double]$v) { return $v.ToString('N0', $Inv) }
function F1([double]$v) { return $v.ToString('N1', $Inv) }

function Tx([string]$s, [int]$Max = 0) {
    if ($null -eq $s) { $s = '' }
    if ($Max -gt 3 -and $s.Length -gt $Max) { $s = $s.Substring(0, $Max - 2) + '..' }
    return [System.Net.WebUtility]::HtmlEncode($s)
}

function Get-PrefixLength([string]$Mask) {
    if (-not $Mask) { return '' }
    $bits = 0
    foreach ($o in $Mask.Split('.')) { $b = 0; if ([int]::TryParse($o, [ref]$b)) { $bits += ([Convert]::ToString($b, 2) -replace '0', '').Length } }
    return [string]$bits
}

function Add-SvgText($Sb, [double]$X, [double]$Y, [string]$Text, [string]$Fill = '#d8dee6', [int]$Size = 12, [string]$Weight = 'normal', [string]$Anchor = 'start') {
    [void]$Sb.Append('<text x="' + (Rn $X) + '" y="' + (Rn $Y) + '" fill="' + $Fill + '" font-size="' + $Size + '" font-weight="' + $Weight + '" text-anchor="' + $Anchor + '">' + $Text + '</text>')
}

function Add-SvgLabel($Sb, [double]$X, [double]$Y, [string]$Raw, [string]$Fill, [int]$Size = 12, [string]$Weight = 'normal', [int]$Max = 0, [string]$Anchor = 'start') {
    if ($Max -gt 3 -and $Raw.Length -gt $Max) { $Raw = $Raw.Substring(0, $Max - 2) + '..' }
    $w = $Raw.Length * $Size * 0.56 + 12
    $rx = $X - 5; if ($Anchor -eq 'end') { $rx = $X - $w + 5 }
    [void]$Sb.Append('<rect x="' + (Rn $rx) + '" y="' + (Rn ($Y - $Size - 2)) + '" width="' + (Rn $w) + '" height="' + (Rn ($Size + 7)) + '" rx="3" fill="#141a21" fill-opacity="0.92"/>')
    Add-SvgText $Sb $X $Y ([System.Net.WebUtility]::HtmlEncode($Raw)) $Fill $Size $Weight $Anchor
}

function Add-SvgRect($Sb, [double]$X, [double]$Y, [double]$W, [double]$H, [string]$Fill, [string]$Stroke = 'none', [double]$StrokeW = 1, [int]$Rx = 6, [string]$Dash = '') {
    $d = ''; if ($Dash) { $d = ' stroke-dasharray="' + $Dash + '"' }
    [void]$Sb.Append('<rect x="' + (Rn $X) + '" y="' + (Rn $Y) + '" width="' + (Rn ([math]::Max(0.0, $W))) + '" height="' + (Rn $H) + '" rx="' + $Rx + '" fill="' + $Fill + '" stroke="' + $Stroke + '" stroke-width="' + (Rn $StrokeW) + '"' + $d + '/>')
}

function Add-SvgLine($Sb, [double]$X1, [double]$Y1, [double]$X2, [double]$Y2, [string]$Stroke, [double]$W = 1.5, [string]$Dash = '') {
    $d = ''; if ($Dash) { $d = ' stroke-dasharray="' + $Dash + '"' }
    [void]$Sb.Append('<line x1="' + (Rn $X1) + '" y1="' + (Rn $Y1) + '" x2="' + (Rn $X2) + '" y2="' + (Rn $Y2) + '" stroke="' + $Stroke + '" stroke-width="' + (Rn $W) + '"' + $d + '/>')
}

function Get-PoolRows($Cluster) {
    $pool = @(Get-Arr $Cluster.Pools)
    if ($pool.Count -eq 0) { return $null }
    $p = $pool[0]
    $cap = @(Get-Arr $Cluster.PhysicalDisks | Where-Object { $_.Usage -ne 'Journal' -and $_.Usage -ne 'Retired' })
    $largest = 0
    if ($cap.Count) { $largest = [double]($cap | Measure-Object -Property Size -Maximum).Maximum }
    $nodes = [math]::Max(1, @(Get-Arr $Cluster.Nodes).Count)
    return [pscustomobject]@{
        Name = $p.FriendlyName; Health = $p.HealthStatus; Size = [double]$p.Size; Alloc = [double]$p.AllocatedSize
        Reserve = $largest * [math]::Min($nodes, 4)
    }
}

function Get-NetworkFunctions($Cluster, $NodeData) {
    # Returns one object per cluster network: colour + function badges (what the network carries)
    $palette = @('#4c9be8', '#b07cf0', '#2bb3a3', '#e0a34c', '#e86fa8', '#7fc65a', '#5bc8e8', '#e8d45b')
    $excluded = @(([string]$Cluster.MigrationExcludeNetworks) -split ',\s*' | Where-Object { $_ })
    $order = @(Get-Arr $Cluster.MigrationOrder)
    $nets = @(Get-Arr $Cluster.Networks | Sort-Object @{ Expression = { if ($_.Role -eq 'None') { 1 } else { 0 } } }, Name)
    $out = @(); $ci = 0
    foreach ($net in $nets) {
        $f = @()
        $ifs = @(Get-Arr $Cluster.NetInterfaces | Where-Object { $_.Network -eq $net.Name })
        $addrs = @($ifs | ForEach-Object { $_.Address })
        if ($net.Role -eq 'None') { $f += 'NOT USED' }
        else {
            if ($net.Role -eq 'ClusterAndClient') { $f += 'MGMT / CLIENT' }
            $f += 'HEARTBEAT'
            # SMB / S2D traffic actually observed on this network
            $smbHit = $false; $rdmaHit = $false
            foreach ($k in $NodeData.Keys) {
                foreach ($c in @(Get-Arr $NodeData[$k].SmbConnections)) {
                    if ($addrs -contains $c.ClientIP) { $smbHit = $true; if ($c.Rdma) { $rdmaHit = $true } }
                }
            }
            if ($smbHit) { $f += 'SMB / S2D' }
            if ($rdmaHit) { $f += 'RDMA' }
            if ($excluded -notcontains $net.Name) {
                $pos = [array]::IndexOf($order, $net.Name)
                if ($pos -ge 0) { $f += ('LIVE MIGRATION #' + ($pos + 1)) } else { $f += 'LIVE MIGRATION' }
            }
            if (@($ifs | Where-Object { $_.Adapter -match 'Hyper-V Virtual Ethernet' }).Count) { $f += 'VM SWITCH (shared)' }
        }
        $c = '#6b7785'
        if ($net.Role -ne 'None') { $c = $palette[$ci % $palette.Count]; $ci++ }
        $out += [pscustomobject]@{ Name = $net.Name; Net = $net; Colour = $c; Functions = $f }
    }
    return $out
}

function Add-SvgBadge($Sb, [double]$X, [double]$Y, [string]$Text, [string]$Colour) {
    $w = $Text.Length * 5.9 + 12
    [void]$Sb.Append('<rect x="' + (Rn $X) + '" y="' + (Rn ($Y - 12)) + '" width="' + (Rn $w) + '" height="16" rx="8" fill="#141a21"/>')
    [void]$Sb.Append('<rect x="' + (Rn $X) + '" y="' + (Rn ($Y - 12)) + '" width="' + (Rn $w) + '" height="16" rx="8" fill="' + $Colour + '" fill-opacity="0.2" stroke="' + $Colour + '" stroke-width="1"/>')
    Add-SvgText $Sb ($X + $w / 2) ($Y) (Tx $Text) $Colour 9 '700' 'middle'
    return $w
}

function New-TopologySvg($Cluster, $NodeData) {
    $nodes = @(Get-Arr $Cluster.Nodes)
    if ($nodes.Count -eq 0) { return '' }
    $N = $nodes.Count
    $W = 1200; $M = 30
    $colW = ($W - 2 * $M) / $N
    $boxW = [math]::Min(380, $colW - 40)

    # VM lists per node
    $maxShow = 10; $maxVm = 0
    foreach ($nd in $nodes) {
        $c = 0; if ($NodeData.Contains($nd.Name)) { $c = @(Get-Arr $NodeData[$nd.Name].VMs).Count }
        $c = [math]::Min($c, $maxShow + 1)
        if ($c -gt $maxVm) { $maxVm = $c }
    }
    $nodeY = 110
    $nodeH = 121 + 16 * $maxVm

    $nf = @(Get-NetworkFunctions $Cluster $NodeData)
    $nets = @($nf | ForEach-Object { $_.Net })
    $netGap = 64
    $netY0 = $nodeY + $nodeH + 56
    $poolY = $netY0 + [math]::Max(1, $nets.Count) * $netGap
    $vols = @(Get-Arr $Cluster.VirtualDisks)
    $chipW = 320; $perRow = [math]::Max(1, [math]::Floor(($W - 2 * $M + 12) / ($chipW + 12)))
    $volRows = [math]::Ceiling([math]::Max(1, $vols.Count) / $perRow)
    $H = $poolY + 96 + $volRows * 58 + 20

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ' + $W + ' ' + (Rn $H) + '" font-family="Segoe UI, system-ui, sans-serif">')

    # Cluster box
    $cbW = 380; $cbX = ($W - $cbW) / 2
    Add-SvgRect $sb $cbX 16 $cbW 62 $Col.Panel $Col.Accent 1.5
    Add-SvgText $sb ($W / 2) 42 (Tx ('Cluster ' + $Cluster.Name)) $Col.Text 16 '600' 'middle'
    $s2d = 'S2D off'; if ($Cluster.S2DEnabled -eq '1' -or $Cluster.S2DEnabled -eq 'True') { $s2d = 'S2D enabled' }
    Add-SvgText $sb ($W / 2) 62 (Tx ('Functional level ' + $Cluster.FunctionalLevel + '  |  Quorum ' + $Cluster.QuorumType + '  |  ' + $s2d)) $Col.Muted 12 'normal' 'middle'

    # Witness
    $wX = $W - $M - 250; $wW = 250
    if ($Cluster.WitnessName) {
        $wc = $Col.Pass; if ($Cluster.WitnessState -ne 'Online') { $wc = $Col.Fail }
        Add-SvgLine $sb ($cbX + $cbW) 47 $wX 47 $wc 1.5
        Add-SvgRect $sb $wX 16 $wW 62 $Col.Panel $wc 1.5
        Add-SvgText $sb ($wX + $wW / 2) 42 (Tx $Cluster.WitnessType) $wc 13 '600' 'middle'
        Add-SvgText $sb ($wX + $wW / 2) 62 (Tx ([string]$Cluster.WitnessPath + [string]$Cluster.WitnessAccount + ' - ' + $Cluster.WitnessState) 38) $Col.Muted 11 'normal' 'middle'
    } else {
        Add-SvgLine $sb ($cbX + $cbW) 47 $wX 47 $Col.Fail 1.5 '5,4'
        Add-SvgRect $sb $wX 16 $wW 62 '#2a1618' $Col.Fail 1.5 6 '6,4'
        Add-SvgText $sb ($wX + $wW / 2) 42 'NO WITNESS' $Col.Fail 14 '700' 'middle'
        Add-SvgText $sb ($wX + $wW / 2) 62 'Add a cloud or file share witness' $Col.Muted 11 'normal' 'middle'
    }

    # Networks (draw buses first, node drops on top)
    $nicSpeed = @{}
    foreach ($k in $NodeData.Keys) { foreach ($nic in @(Get-Arr $NodeData[$k].Nics)) { $nicSpeed[$k + '|' + $nic.InterfaceDescription] = $nic.LinkSpeed } }
    $netLabels = @(); $ifLabels = @()
    for ($k = 0; $k -lt $nets.Count; $k++) {
        $net = $nets[$k]; $y = $netY0 + $k * $netGap
        $c = $nf[$k].Colour; $dash = ''
        if ($net.Role -eq 'None') { $dash = '8,5' }
        if ($net.State -ne 'Up') { $dash = '4,4' }
        Add-SvgLine $sb $M $y ($W - $M) $y $c 3.5 $dash
        $stTxt = $net.State; if ($net.State -ne 'Up') { $stTxt = $net.State.ToUpper() }
        $netLabels += ,@($M, ($y - 10), ($net.Name + '   ' + $net.Address + '/' + (Get-PrefixLength $net.Mask) + '   ' + $stTxt), $c, $nf[$k].Functions, ($net.State -ne 'Up'))
    }

    # Nodes
    for ($i = 0; $i -lt $N; $i++) {
        $nd = $nodes[$i]
        $cx = $M + $colW * ($i + 0.5); $x = $cx - $boxW / 2
        Add-SvgLine $sb ($W / 2) 78 $cx $nodeY $Col.Line 1.5
        $sc = $Col.Pass; if ($nd.State -eq 'Paused') { $sc = $Col.Warn } elseif ($nd.State -ne 'Up') { $sc = $Col.Fail }
        Add-SvgRect $sb $x $nodeY $boxW $nodeH $Col.Panel $sc 1.5 8
        Add-SvgText $sb ($x + 14) ($nodeY + 24) (Tx $nd.Name) $Col.Text 15 '700'
        Add-SvgText $sb ($x + $boxW - 14) ($nodeY + 24) (Tx $nd.State) $sc 12 '600' 'end'
        $d = $null; if ($NodeData.Contains($nd.Name)) { $d = $NodeData[$nd.Name] }
        if ($d) {
            Add-SvgText $sb ($x + 14) ($nodeY + 43) (Tx ($d.Manufacturer + ' ' + $d.Model) 52) $Col.Muted 12
            $osShort = ($d.OSCaption -replace 'Microsoft Windows Server ', 'WS ') + ' (' + $d.Build + '.' + $d.UBR + ')'
            Add-SvgText $sb ($x + 14) ($nodeY + 60) (Tx $osShort 56) $Col.Muted 12
            $sec = 'BIOS ' + $d.BiosVersion + '  |  TPM ' + $(if ($d.TpmPresent) { 'yes' } else { 'no' }) + '  |  Secure Boot ' + $(if ($d.SecureBoot -eq 'True') { 'on' } else { 'off' })
            $secC = $Col.Muted; if (-not $d.TpmPresent -or $d.SecureBoot -ne 'True') { $secC = $Col.Warn }
            Add-SvgText $sb ($x + 14) ($nodeY + 77) (Tx $sec 60) $secC 12
            $bm = $null; if ($BmcByNode -and $BmcByNode.ContainsKey($nd.Name)) { $bm = $BmcByNode[$nd.Name] }
            if ($bm -and $bm.Address) {
                $bt = 'BMC ' + ((@($bm.Type, $bm.Firmware) | Where-Object { $_ }) -join ' ') + ' @ ' + $bm.Address
                $bc = $Col.Accent; if ($bm.Reachable -eq 'No') { $bc = $Col.Warn; $bt += ' (unreachable)' }
                if ($bm.SystemHealth -and $bm.SystemHealth -ne 'OK') { $bc = $Col.Fail; $bt += ' - health ' + $bm.SystemHealth }
            } else { $bt = 'BMC not found in-band'; $bc = $Col.Warn }
            Add-SvgText $sb ($x + 14) ($nodeY + 94) (Tx $bt 62) $bc 12
            $vms = @(Get-Arr $d.VMs | Sort-Object Name)
            Add-SvgText $sb ($x + 14) ($nodeY + 115) (Tx ('VMs (' + $vms.Count + ')')) $Col.Text 12 '600'
            $vy = $nodeY + 115
            $shown = 0
            foreach ($vm in $vms) {
                if ($shown -ge $maxShow) { $vy += 16; Add-SvgText $sb ($x + 24) $vy (Tx ('+ ' + ($vms.Count - $maxShow) + ' more')) $Col.Muted 11; break }
                $vy += 16; $shown++
                $local = @(@($vm.ConfigPath) + @($vm.Disks -split '; ') | Where-Object { $_ -and $_ -notmatch '^(?i)C:\\ClusterStorage\\' -and $_ -notmatch '^\\\\' }).Count -gt 0
                $dot = $Col.Pass; if ($vm.State -ne 'Running') { $dot = $Col.Grey }
                [void]$sb.Append('<circle cx="' + (Rn ($x + 20)) + '" cy="' + (Rn ($vy - 4)) + '" r="3.5" fill="' + $dot + '"/>')
                $note = ''; $nc = $Col.Text
                $vmIsDc = @(Get-Arr $Cluster.DomainControllers | ForEach-Object { Get-ShortName $_ }) -contains (Get-ShortName $vm.Name)
                if ($vmIsDc -and -not $vm.IsClustered) { $note = '  DC - outside cluster (by design, not HA)'; $nc = $Col.Info }
                else {
                    if (-not $vm.IsClustered) { $note = '  not clustered'; $nc = $Col.Warn }
                    if ($local) { $note += '  local storage'; $nc = $Col.Fail }
                }
                Add-SvgText $sb ($x + 30) $vy ((Tx $vm.Name 26) + '<tspan fill="' + $nc + '" font-size="11">' + (Tx $note) + '</tspan>') $Col.Text 12
            }
        }

        # Drops to each network
        for ($k = 0; $k -lt $nets.Count; $k++) {
            $net = $nets[$k]; $y = $netY0 + $k * $netGap
            $ifs = @(Get-Arr $Cluster.NetInterfaces | Where-Object { $_.Node -eq $nd.Name -and $_.Network -eq $net.Name })
            if ($ifs.Count -eq 0) { continue }
            $if0 = $ifs[0]
            # drops sit in the right-hand part of the node box, clear of the network labels on the left
            $dx = $x + $boxW * 0.62 + $k * 18
            $c = $nf[$k].Colour
            $failed = ($if0.State -ne 'Up')
            Add-SvgLine $sb $dx ($nodeY + $nodeH) $dx $y $c 2.2 $(if ($failed) { '4,3' } else { '' })
            [void]$sb.Append('<circle cx="' + (Rn $dx) + '" cy="' + (Rn $y) + '" r="5" fill="' + $c + '" stroke="#0f1419" stroke-width="2"/>')
            $spd = ''; if ($d -and $nicSpeed.ContainsKey($nd.Name + '|' + $if0.Adapter)) { $spd = ' ' + $nicSpeed[$nd.Name + '|' + $if0.Adapter] }
            $short = $if0.Adapter -replace '\(R\)', '' -replace '\(TM\)', '' -replace 'Hyper-V Virtual Ethernet Adapter', 'vNIC' -replace 'Ethernet Controller ', '' -replace '\s+Adapter', '' -replace '\s+\d+-port', '' -replace '\s+#\d+$', '' -replace '\s{2,}', ' '
            $lab = $if0.Address + '  ' + $short.Trim() + $spd
            if ($failed) { $lab += '  ' + $if0.State.ToUpper(); [void]$sb.Append('<circle cx="' + (Rn $dx) + '" cy="' + (Rn $y) + '" r="9" fill="none" stroke="' + $Col.Fail + '" stroke-width="2"/>') }
            $lc = $c; if ($failed) { $lc = $Col.Fail }
            if ($cx -gt $W / 2) { $ifLabels += ,@(($dx - 9), ($y + 18), $lab, $lc, 'end') }
            else { $ifLabels += ,@(($dx + 9), ($y + 18), $lab, $lc, 'start') }
        }
    }

    foreach ($l in $netLabels) {
        Add-SvgLabel $sb $l[0] $l[1] $l[2] $l[3] 12 '700'
        # badges start in the clear space right of the first node's drop lines
        $bx = [math]::Max($l[0] + $l[2].Length * 12 * 0.56 + 14, $M + $colW * 0.5 + $boxW / 2 + 14)
        if ($l[5]) { $bx += (Add-SvgBadge $sb $bx $l[1] 'DOWN' $Col.Fail) + 6 }
        foreach ($fn in @($l[4])) { $bx += (Add-SvgBadge $sb $bx $l[1] $fn $l[3]) + 6 }
    }
    foreach ($l in $ifLabels)  { Add-SvgLabel $sb $l[0] $l[1] $l[2] $l[3] 11 'normal' 42 $l[4] }

    # Pool + volumes
    $p = Get-PoolRows $Cluster
    Add-SvgText $sb $M ($poolY + 4) 'STORAGE POOL (spans all nodes)' $Col.Muted 11 '700'
    if ($p) {
        $pc = $Col.Pass; if ($p.Health -ne 'Healthy') { $pc = $Col.Fail }
        Add-SvgRect $sb $M ($poolY + 12) ($W - 2 * $M) 64 $Col.Panel $pc 1.5 8
        $pct = 0; if ($p.Size -gt 0) { $pct = 100 * $p.Alloc / $p.Size }
        Add-SvgText $sb ($M + 14) ($poolY + 34) ((Tx $p.Name) + '  -  ' + (Tx $p.Health) + '  -  ' + (F1 ($p.Alloc / 1TB)) + ' TB of ' + (F1 ($p.Size / 1TB)) + ' TB allocated (' + (Rn $pct) + '%)') $Col.Text 13 '600'
        $bx = $M + 14; $bw = $W - 2 * $M - 28; $by = $poolY + 46
        Add-SvgRect $sb $bx $by $bw 14 $Col.Panel2 'none' 0 3
        $uc = $Col.Accent; if ($pct -ge 70) { $uc = $Col.Warn }; if ($pct -ge 90) { $uc = $Col.Fail }
        Add-SvgRect $sb $bx $by ($bw * [math]::Min(1.0, $pct / 100.0)) 14 $uc 'none' 0 3
        if ($p.Size -gt 0 -and $p.Reserve -gt 0) {
            $rx = $bx + $bw * [math]::Max(0.0, ($p.Size - $p.Reserve) / $p.Size)
            Add-SvgLine $sb $rx ($by - 4) $rx ($by + 18) $Col.Text 2 '3,2'
            Add-SvgText $sb ($rx - 4) ($by - 6) ('reserve ' + (F0 ($p.Reserve / 1GB)) + ' GB') $Col.Muted 10 'normal' 'end'
        }
    }
    $vy0 = $poolY + 90
    for ($v = 0; $v -lt $vols.Count; $v++) {
        $vol = $vols[$v]
        $row = [math]::Floor($v / $perRow); $colI = $v % $perRow
        $vx = $M + $colI * ($chipW + 12); $vy = $vy0 + $row * 58
        $vc = $Col.Pass; if ($vol.HealthStatus -ne 'Healthy' -or $vol.OperationalStatus -ne 'OK') { $vc = $Col.Fail }
        Add-SvgRect $sb $vx $vy $chipW 48 $Col.Panel $vc 1.2 6
        Add-SvgText $sb ($vx + 12) ($vy + 19) (Tx $vol.FriendlyName 34) $Col.Text 12 '600'
        $csv = @(Get-Arr $Cluster.Csv | Where-Object { $_.Name -match [regex]::Escape($vol.FriendlyName) })
        $vinf = @(Get-Arr $Cluster.VolumeInfo | Where-Object { $_.VirtualDisk -eq $vol.FriendlyName })
        $fmt = ''; if ($vinf.Count -and $vinf[0].FileSystem) { $fmt = '  |  ' + ($vinf[0].FileSystem -replace '^CSVFS_', '') }
        $line2 = (Get-VolKindLabel $vol) + $fmt + '  |  ' + (F0 ($vol.Size / 1GB)) + ' GB'
        if ($csv.Count -and $csv[0].Size -gt 0) { $line2 += '  |  ' + (F0 ($csv[0].Free / 1GB)) + ' GB free' }
        Add-SvgText $sb ($vx + 12) ($vy + 37) (Tx $line2 54) $Col.Muted 11
    }
    [void]$sb.Append('</svg>')
    return $sb.ToString()
}

function New-StorageSvg($Cluster) {
    $disks = @(Get-Arr $Cluster.PhysicalDisks | Where-Object { $_.Model -or $_.SerialNumber })
    if ($disks.Count -eq 0) { return '' }
    $byNode = @($disks | Group-Object Node | Sort-Object Name)
    $N = $byNode.Count
    $W = 1200; $M = 30; $gap = 20
    $colW = ($W - 2 * $M - ($N - 1) * $gap) / $N

    # majority model per usage class, to flag odd ones out
    $major = @{}
    foreach ($g in ($disks | Group-Object { if ($_.Usage -eq 'Journal') { 'cache' } else { 'capacity' } })) {
        $major[$g.Name] = @($g.Group | Group-Object Model | Sort-Object Count -Descending)[0].Name
    }

    $rowH = 30
    $maxCache = 0; $maxCap = 0
    foreach ($g in $byNode) {
        $c1 = @($g.Group | Where-Object { $_.Usage -eq 'Journal' }).Count
        $c2 = $g.Count - $c1
        if ($c1 -gt $maxCache) { $maxCache = $c1 }; if ($c2 -gt $maxCap) { $maxCap = $c2 }
    }
    $colH = 50 + ($(if ($maxCache) { 22 + $maxCache * $rowH } else { 0 })) + 22 + $maxCap * $rowH + 12
    $p = Get-PoolRows $Cluster
    $vols = @(Get-Arr $Cluster.VirtualDisks)
    $barY = 20 + $colH + 40
    $H = $barY + 70 + [math]::Max(1, $vols.Count) * 20 + 16

    $palette = @('#4c9be8', '#7c6fe0', '#2bb3a3', '#d97cc8', '#e0a34c', '#6fa8dc')
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ' + $W + ' ' + (Rn $H) + '" font-family="Segoe UI, system-ui, sans-serif">')

    for ($i = 0; $i -lt $N; $i++) {
        $g = $byNode[$i]
        $x = $M + $i * ($colW + $gap); $y = 20
        $all = @($g.Group)
        $cache = @($all | Where-Object { $_.Usage -eq 'Journal' } | Sort-Object Model, SerialNumber)
        $capd  = @($all | Where-Object { $_.Usage -ne 'Journal' } | Sort-Object Usage, Model, SerialNumber)
        $bad = @($all | Where-Object { $_.HealthStatus -ne 'Healthy' -or $_.OperationalStatus -ne 'OK' }).Count
        $bc = $Col.Pass; if ($bad) { $bc = $Col.Fail }
        Add-SvgRect $sb $x $y $colW $colH $Col.Panel $bc 1.2 8
        Add-SvgText $sb ($x + 14) ($y + 24) (Tx $g.Name) $Col.Text 15 '700'
        $capTb = ([double]($capd | Measure-Object -Property Size -Sum).Sum) / 1TB
        Add-SvgText $sb ($x + $colW - 14) ($y + 24) ((Tx ([string]$cache.Count + ' cache  |  ' + $capd.Count + ' capacity (' + (F1 $capTb) + ' TB raw)'))) $Col.Muted 12 'normal' 'end'
        $cy = $y + 50
        $sections = @()
        if ($cache.Count) { $sections += , @('CACHE', $cache, 'cache') }
        $sections += , @('CAPACITY', $capd, 'capacity')
        foreach ($sec in $sections) {
            Add-SvgText $sb ($x + 14) ($cy + 4) $sec[0] $Col.Muted 10 '700'
            $cy += 12
            foreach ($dk in @($sec[1])) {
                $ok = ($dk.HealthStatus -eq 'Healthy' -and $dk.OperationalStatus -eq 'OK')
                $hc = $Col.Pass
                if (-not $ok) { $hc = $Col.Fail; if ($dk.OperationalStatus -match 'Maintenance') { $hc = $Col.Warn } }
                if ($dk.Usage -eq 'Retired') { $hc = $Col.Grey }
                $odd = ($major[$sec[2]] -and $dk.Model -ne $major[$sec[2]])
                Add-SvgRect $sb ($x + 12) $cy ($colW - 24) ($rowH - 6) $Col.Panel2 $(if ($odd) { $Col.Warn } else { 'none' }) 1 4
                Add-SvgRect $sb ($x + 12) $cy 6 ($rowH - 6) $hc 'none' 0 2
                $media = $dk.MediaType; if (-not $media -or $media -eq 'Unspecified') { $media = 'DISK' }
                $mc = $Col.Accent; if ($media -eq 'HDD') { $mc = '#a0a8b3' }
                Add-SvgText $sb ($x + 26) ($cy + 16) (Tx $media) $mc 11 '700'
                $info = (F0 ($dk.Size / 1GB)) + ' GB   ' + $dk.Model + '   fw ' + $dk.FirmwareVersion + '   SN ' + $dk.SerialNumber
                $statusW = 40; if ($odd) { $statusW = 120 }
                $maxChars = [int](($colW - 90 - $statusW) / 6.6)
                Add-SvgText $sb ($x + 62) ($cy + 16) (Tx $info $maxChars) $Col.Text 11.5
                $st = $dk.OperationalStatus; if ($ok) { $st = 'OK' }
                if ($odd) { $st = 'model differs  ' + $st }
                $stc = $hc; if ($odd -and $ok) { $stc = $Col.Warn }
                Add-SvgText $sb ($x + $colW - 22) ($cy + 16) (Tx $st 34) $stc 11 '600' 'end'
                $cy += $rowH
            }
            $cy += 10
        }
    }

    # Pool bar with per-volume footprint
    if ($p -and $p.Size -gt 0) {
        $bx = $M; $bw = $W - 2 * $M
        $pct = 100 * $p.Alloc / $p.Size
        Add-SvgText $sb $bx ($barY - 12) ((Tx ('POOL CAPACITY - ' + $p.Name)) + '   ' + (F1 ($p.Alloc / 1TB)) + ' / ' + (F1 ($p.Size / 1TB)) + ' TB (' + (Rn $pct) + '%)') $Col.Muted 11 '700'
        Add-SvgRect $sb $bx $barY $bw 26 $Col.Panel2 $Col.Line 1 4
        $cx = $bx; $vi = 0
        $sum = 0.0
        foreach ($vol in ($vols | Sort-Object Footprint -Descending)) {
            $fp = [double]$vol.Footprint; if ($fp -le 0) { $fp = Get-VolPotentialBytes $vol }
            $sum += $fp
            $w = $bw * $fp / $p.Size
            $c = $palette[$vi % $palette.Count]
            Add-SvgRect $sb $cx $barY $w 26 $c 'none' 0 0
            $cx += $w; $vi++
        }
        $other = $p.Alloc - $sum
        if ($other -gt 0.005 * $p.Size) { Add-SvgRect $sb $cx $barY ($bw * $other / $p.Size) 26 '#56616e' 'none' 0 0 }
        # 70% health threshold + reserve marker
        $tx = $bx + $bw * 0.7
        Add-SvgLine $sb $tx ($barY - 4) $tx ($barY + 30) $Col.Warn 1.5 '4,3'
        Add-SvgText $sb ($tx - 4) ($barY - 8) '70% health threshold' $Col.Warn 10 'normal' 'end'
        if ($p.Reserve -gt 0) {
            $rx = $bx + $bw * [math]::Max(0.0, ($p.Size - $p.Reserve) / $p.Size)
            Add-SvgLine $sb $rx ($barY - 4) $rx ($barY + 30) $Col.Text 2 '3,2'
            $rc = $Col.Pass; if ($p.Alloc -gt ($p.Size - $p.Reserve)) { $rc = $Col.Fail }
            Add-SvgText $sb ($rx - 4) ($barY + 42) ('reserve needed ' + (F0 ($p.Reserve / 1GB)) + ' GB') $rc 10 'normal' 'end'
        }
        # legend
        $ly = $barY + 64; $vi = 0
        foreach ($vol in ($vols | Sort-Object Footprint -Descending)) {
            $fp = [double]$vol.Footprint; if ($fp -le 0) { $fp = Get-VolPotentialBytes $vol }
            $c = $palette[$vi % $palette.Count]
            Add-SvgRect $sb $bx ($ly - 10) 12 12 $c 'none' 0 2
            $vinf = @(Get-Arr $Cluster.VolumeInfo | Where-Object { $_.VirtualDisk -eq $vol.FriendlyName })
            $fmt = ''; if ($vinf.Count -and $vinf[0].FileSystem) { $fmt = ', ' + $vinf[0].FileSystem + ' ' + ([int]$vinf[0].AllocationUnit / 1024) + ' KB' }
            $fdTxt = ''; if ($vol.FaultDomain) { $fdTxt = ', fault domain ' + $vol.FaultDomain }
            Add-SvgText $sb ($bx + 20) $ly ((Tx $vol.FriendlyName) + '   ' + (Tx ((Get-VolKindLabel $vol) + ', ' + $vol.Copies + ' copies' + $fdTxt + $fmt)) + '   ' + (F0 ($vol.Size / 1GB)) + ' GB usable, ' + (F0 ($fp / 1GB)) + ' GB footprint') $Col.Text 11.5
            $ly += 20; $vi++
        }
    }
    [void]$sb.Append('</svg>')
    return $sb.ToString()
}

function Add-SvgPath($Sb, [string]$D, [string]$Stroke, [double]$W = 1.5, [string]$Dash = '') {
    $ds = ''; if ($Dash) { $ds = ' stroke-dasharray="' + $Dash + '"' }
    [void]$Sb.Append('<path d="' + $D + '" fill="none" stroke="' + $Stroke + '" stroke-width="' + (Rn $W) + '"' + $ds + '/>')
}

function Add-SvgCurve($Sb, [double]$X1, [double]$Y1, [double]$X2, [double]$Y2, [string]$Stroke, [double]$W = 1.5) {
    $mx = ($X1 + $X2) / 2
    Add-SvgPath $Sb ('M' + (Rn $X1) + ',' + (Rn $Y1) + ' C' + (Rn $mx) + ',' + (Rn $Y1) + ' ' + (Rn $mx) + ',' + (Rn $Y2) + ' ' + (Rn $X2) + ',' + (Rn $Y2)) $Stroke $W
}

function Add-SvgUsageBar($Sb, [double]$X, [double]$Y, [double]$W, [double]$UsedFrac, [double]$H = 6) {
    $f = [math]::Max(0.0, [math]::Min(1.0, $UsedFrac))
    $c = $Col.Accent; if ($f -ge 0.8) { $c = $Col.Warn }; if ($f -ge 0.9) { $c = $Col.Fail }
    Add-SvgRect $Sb $X $Y $W $H '#0f1419' 'none' 0 2
    Add-SvgRect $Sb $X $Y ($W * $f) $H $c 'none' 0 2
}

function Get-VmsOnPath($NodeData, [string]$Prefix) {
    $out = @()
    if (-not $Prefix) { return $out }
    $pfx = $Prefix.TrimEnd('\') + '\'
    $isRoot = ($pfx -match '^[A-Za-z]:\\$')
    foreach ($k in $NodeData.Keys) {
        foreach ($vm in @(Get-Arr $NodeData[$k].VMs)) {
            $paths = @(@($vm.ConfigPath) + @(([string]$vm.Disks) -split '; ') | Where-Object { $_ })
            if ($isRoot) { $paths = @($paths | Where-Object { $_ -notmatch '^(?i)[A-Z]:\\ClusterStorage\\' }) }
            if (@($paths | Where-Object { $_.StartsWith($pfx, [System.StringComparison]::OrdinalIgnoreCase) }).Count) {
                $out += [pscustomobject]@{ Name = $vm.Name; Node = $k; State = $vm.State; Clustered = $vm.IsClustered; Disks = @(([string]$vm.Disks) -split '; ' | Where-Object { $_ }).Count }
            }
        }
    }
    return $out
}

# Storage stack: physical disks -> pool -> virtual disks -> volumes -> CSV -> VMs
function New-StackSvg($Cluster, $NodeData) {
    $disks = @(Get-Arr $Cluster.PhysicalDisks | Where-Object { $_.Model -or $_.SerialNumber })
    $vds = @(Get-Arr $Cluster.VirtualDisks | Sort-Object @{ Expression = { $_.Size } } -Descending)
    $p = Get-PoolRows $Cluster
    if ($disks.Count -eq 0 -or $vds.Count -eq 0) { return '' }

    $W = 1260; $M = 20; $cw = 206; $gap = 42
    $cx = @(); for ($i = 0; $i -lt 5; $i++) { $cx += $M + $i * ($cw + $gap) }
    $top = 46

    # rows per virtual disk sized by VM count
    $rows = @()
    foreach ($v in $vds) {
        $csv = @(Get-Arr $Cluster.Csv | Where-Object { $_.Name -match [regex]::Escape($v.FriendlyName) })
        $c0 = $null; if ($csv.Count) { $c0 = $csv[0] }
        $vms = @(); if ($c0 -and $c0.Path) { $vms = @(Get-VmsOnPath $NodeData $c0.Path) }
        $vi = @(Get-Arr $Cluster.VolumeInfo | Where-Object { $_.VirtualDisk -eq $v.FriendlyName })
        $v0 = $null; if ($vi.Count) { $v0 = $vi[0] }
        $h = [math]::Max(96, 48 + 15 * [math]::Min($vms.Count, 12) + $(if ($vms.Count -gt 12) { 15 } else { 0 }))
        $rows += , @($v, $c0, $vms, $v0, $h)
    }
    $totalH = 0; foreach ($r in $rows) { $totalH += $r[4] + 14 }
    $byNode = @($disks | Group-Object Node | Sort-Object Name)
    $nodeBoxH = 92
    $leftH = $byNode.Count * ($nodeBoxH + 14)
    $bodyH = [math]::Max($totalH, $leftH)
    $H = $top + $bodyH + 20

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ' + $W + ' ' + (Rn $H) + '" font-family="Segoe UI, system-ui, sans-serif">')
    $heads = @('PHYSICAL DISKS', 'STORAGE POOL', 'VIRTUAL DISKS (MIRROR)', 'VOLUME / FORMAT', 'CSV / VMs')
    for ($i = 0; $i -lt 5; $i++) { Add-SvgText $sb $cx[$i] 24 $heads[$i] $Col.Muted 11 '700' }

    # Column 1: physical disks per node
    $nodeMid = @()
    $y = $top + ($bodyH - $leftH) / 2
    foreach ($g in $byNode) {
        $all = @($g.Group)
        $bad = @($all | Where-Object { $_.HealthStatus -ne 'Healthy' -or $_.OperationalStatus -ne 'OK' }).Count
        $bc = $Col.Pass; if ($bad) { $bc = $Col.Fail }
        Add-SvgRect $sb $cx[0] $y $cw $nodeBoxH $Col.Panel $bc 1.2 6
        Add-SvgText $sb ($cx[0] + 10) ($y + 18) (Tx $g.Name) $Col.Text 13 '700'
        $ly = $y + 36
        foreach ($mg in ($all | Group-Object Usage, MediaType, Size | Sort-Object Name)) {
            $s0 = $mg.Group[0]
            $role = 'capacity'; if ($s0.Usage -eq 'Journal') { $role = 'cache' }
            if ($s0.Usage -eq 'Retired') { $role = 'retired' }
            Add-SvgText $sb ($cx[0] + 10) $ly (Tx ([string]$mg.Count + ' x ' + $s0.MediaType + ' ' + (F0 ($s0.Size / 1GB)) + ' GB  (' + $role + ')') 32) $Col.Text 11.5
            $ly += 15
        }
        $raw = ([double]($all | Where-Object { $_.Usage -ne 'Journal' } | Measure-Object -Property Size -Sum).Sum) / 1TB
        Add-SvgText $sb ($cx[0] + 10) ($y + $nodeBoxH - 9) ((F1 $raw) + ' TB raw capacity' + $(if ($bad) { ', ' + $bad + ' unhealthy' } else { '' })) $Col.Muted 11
        $nodeMid += $y + $nodeBoxH / 2
        $y += $nodeBoxH + 14
    }

    # Column 2: pool (spans body)
    $py = $top; $ph = $bodyH - 14
    $pc = $Col.Pass; if ($p -and $p.Health -ne 'Healthy') { $pc = $Col.Fail }
    Add-SvgRect $sb $cx[1] $py $cw $ph $Col.Panel $pc 1.5 8
    if ($p) {
        $pct = 0.0; if ($p.Size -gt 0) { $pct = $p.Alloc / $p.Size }
        Add-SvgText $sb ($cx[1] + 12) ($py + 22) (Tx $p.Name 28) $Col.Text 13 '700'
        Add-SvgText $sb ($cx[1] + 12) ($py + 40) ((F1 ($p.Alloc / 1TB)) + ' / ' + (F1 ($p.Size / 1TB)) + ' TB allocated') $Col.Text 11.5
        Add-SvgUsageBar $sb ($cx[1] + 12) ($py + 48) ($cw - 24) $pct 8
        Add-SvgText $sb ($cx[1] + 12) ($py + 74) ([string]([math]::Round($pct * 100, 0)) + '% used, ' + (F0 (($p.Size - $p.Alloc) / 1GB)) + ' GB free') $Col.Muted 11
        Add-SvgText $sb ($cx[1] + 12) ($py + 90) ('reserve needed ' + (F0 ($p.Reserve / 1GB)) + ' GB') $(if (($p.Size - $p.Alloc) -lt $p.Reserve) { $Col.Fail } else { $Col.Muted }) 11
        $psx = @{}; foreach ($x in @(Get-Arr $Cluster.PoolSettings)) { $psx[$x.Setting] = $x.Value }
        $sy = $py + 112
        foreach ($k in 'FaultDomainAwarenessDefault', 'RetireMissingPhysicalDisks', 'RepairPolicy', 'ProvisioningTypeDefault', 'Version') {
            if ($psx.ContainsKey($k) -and $sy -lt ($py + $ph - 10)) {
                $kc = $Col.Muted; if ($k -eq 'RetireMissingPhysicalDisks' -and $psx[$k] -eq 'Always') { $kc = $Col.Fail }
                Add-SvgText $sb ($cx[1] + 12) $sy (Tx (($k -replace 'Default$', '') + ': ' + $psx[$k]) 32) $kc 10.5
                $sy += 14
            }
        }
    }
    foreach ($ym in $nodeMid) { Add-SvgCurve $sb ($cx[0] + $cw) $ym $cx[1] ($py + $ph / 2) $Col.Line 2 }

    # Columns 3-5 per virtual disk
    $y = $top
    foreach ($r in $rows) {
        $v = $r[0]; $c0 = $r[1]; $vms = $r[2]; $v0 = $r[3]; $h = $r[4]
        $mid = $y + $h / 2
        $ok = ($v.HealthStatus -eq 'Healthy' -and $v.OperationalStatus -eq 'OK')
        $vc = $Col.Pass; if (-not $ok) { $vc = $Col.Fail }
        $fdBad = ($v.FaultDomain -and $v.FaultDomain -ne 'StorageScaleUnit') -or [int]$v.Redundancy -eq 0
        Add-SvgCurve $sb ($cx[1] + $cw) ($py + $ph / 2) $cx[2] $mid $Col.Line 2

        # virtual disk
        Add-SvgRect $sb $cx[2] $y $cw $h $Col.Panel $vc 1.2 6
        Add-SvgText $sb ($cx[2] + 10) ($y + 18) (Tx $v.FriendlyName 28) $Col.Text 12.5 '700'
        Add-SvgText $sb ($cx[2] + 10) ($y + 35) (Tx ((Get-VolKindLabel $v) + ', tolerates ' + $v.Redundancy) 34) $(if ($fdBad) { $Col.Fail } else { $Col.Text }) 11.5
        Add-SvgText $sb ($cx[2] + 10) ($y + 50) (Tx ('FD ' + $v.FaultDomain + ', ' + $v.Columns + ' col, ' + $v.Provisioning) 34) $(if ($fdBad) { $Col.Fail } else { $Col.Muted }) 11
        Add-SvgText $sb ($cx[2] + 10) ($y + 65) ((F0 ($v.Size / 1GB)) + ' GB usable / ' + (F0 ($v.Footprint / 1GB)) + ' GB pool') $Col.Muted 11
        if ($v.Tiers) { Add-SvgText $sb ($cx[2] + 10) ($y + 80) (Tx ('Tiers: ' + $v.Tiers) 34) $Col.Muted 10.5 }

        # volume
        Add-SvgLine $sb ($cx[2] + $cw) $mid $cx[3] $mid $Col.Line 2
        Add-SvgRect $sb $cx[3] $y $cw $h $Col.Panel $Col.Line 1.2 6
        if ($v0 -and $v0.FileSystem) {
            $fs = $v0.FileSystem
            $fc = $Col.Pass; if ($fs -notmatch 'ReFS') { $fc = $Col.Info }
            Add-SvgText $sb ($cx[3] + 10) ($y + 18) (Tx $fs) $fc 12.5 '700'
            Add-SvgText $sb ($cx[3] + 10) ($y + 35) (Tx ([string]([int]$v0.AllocationUnit / 1024) + ' KB clusters, label ' + $v0.FsLabel) 32) $Col.Text 11
            $sz = [double]$v0.VolSize; $fr = [double]$v0.VolFree
            if ($c0 -and $c0.Size -gt 0) { $sz = [double]$c0.Size; $fr = [double]$c0.Free }
            if ($sz -gt 0) {
                Add-SvgUsageBar $sb ($cx[3] + 10) ($y + 44) ($cw - 20) (1 - $fr / $sz) 7
                Add-SvgText $sb ($cx[3] + 10) ($y + 66) ((F0 ($fr / 1GB)) + ' GB free of ' + (F0 ($sz / 1GB)) + ' GB') $Col.Muted 11
            }
            if ($v0.VolHealth -and $v0.VolHealth -ne 'Healthy') { Add-SvgText $sb ($cx[3] + 10) ($y + 82) (Tx ('Health ' + $v0.VolHealth)) $Col.Warn 11 }
        } else {
            Add-SvgText $sb ($cx[3] + 10) ($y + 18) 'Volume detail not collected' $Col.Muted 11
        }

        # CSV + VMs
        Add-SvgLine $sb ($cx[3] + $cw) $mid $cx[4] $mid $Col.Line 2
        $csvW = $W - $M - $cx[4]
        Add-SvgRect $sb $cx[4] $y $csvW $h $Col.Panel $Col.Line 1.2 6
        if ($c0) {
            $cc = $Col.Pass; if ($c0.State -ne 'Online') { $cc = $Col.Fail }
            Add-SvgText $sb ($cx[4] + 10) ($y + 18) (Tx $c0.Path 34) $cc 12 '700'
            Add-SvgText $sb ($cx[4] + 10) ($y + 33) (Tx ('owner ' + $c0.Owner + ', ' + $c0.State + ', ' + $vms.Count + ' VM(s)')) $Col.Muted 11
            $vy = $y + 33; $shown = 0
            foreach ($vm in ($vms | Sort-Object Name)) {
                if ($shown -ge 12) { $vy += 15; Add-SvgText $sb ($cx[4] + 18) $vy (Tx ('+ ' + ($vms.Count - 12) + ' more')) $Col.Muted 11; break }
                $vy += 15; $shown++
                $dot = $Col.Pass; if ($vm.State -ne 'Running') { $dot = $Col.Grey }
                [void]$sb.Append('<circle cx="' + (Rn ($cx[4] + 16)) + '" cy="' + (Rn ($vy - 4)) + '" r="3" fill="' + $dot + '"/>')
                Add-SvgText $sb ($cx[4] + 25) $vy (Tx ($vm.Name + '  (' + $vm.Node + ', ' + $vm.Disks + ' disk' + $(if ($vm.Disks -ne 1) { 's' } else { '' }) + ')') 34) $Col.Text 11
            }
        } else {
            Add-SvgText $sb ($cx[4] + 10) ($y + 18) 'Not a CSV' $Col.Muted 12 '700'
            Add-SvgText $sb ($cx[4] + 10) ($y + 34) '(cluster-internal volume)' $Col.Muted 11
        }
        $y += $h + 14
    }
    [void]$sb.Append('</svg>')
    return $sb.ToString()
}

# Local disks / partitions (Disk Management style), per node
function New-PartitionSvg($NodeData) {
    $W = 1200; $M = 20; $labW = 250; $barX = $M + $labW + 10; $barW = $W - $M - $barX
    $rowH = 64
    $plan = @()
    foreach ($k in $NodeData.Keys) {
        $parts = @(Get-Arr $NodeData[$k].Partitions)
        if ($parts.Count -eq 0) { continue }
        $plan += , @($k, @($parts | Group-Object Disk | Sort-Object { [int]$_.Name }))
    }
    if ($plan.Count -eq 0) { return '' }
    $H = 20
    foreach ($pl in $plan) { $H += 30 + @($pl[1]).Count * ($rowH + 10) + 8 }

    $typeCol = @{ 'System' = '#6b7785'; 'Reserved' = '#6b7785'; 'Recovery' = '#8a6fb0'; 'Basic' = $Col.Accent; 'IFS' = $Col.Accent }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ' + $W + ' ' + (Rn $H) + '" font-family="Segoe UI, system-ui, sans-serif">')
    [void]$sb.Append('<defs><pattern id="hatch" width="8" height="8" patternUnits="userSpaceOnUse" patternTransform="rotate(45)"><rect width="8" height="8" fill="#1a2129"/><line x1="0" y1="0" x2="0" y2="8" stroke="#2f3a46" stroke-width="3"/></pattern></defs>')
    $y = 16
    foreach ($pl in $plan) {
        $node = $pl[0]
        Add-SvgText $sb $M ($y + 14) (Tx $node) $Col.Text 14 '700'
        $y += 26
        foreach ($dg in @($pl[1])) {
            $rowsD = @($dg.Group)
            $d0 = $rowsD[0]
            $diskGB = [double]$d0.DiskGB
            # label block
            Add-SvgRect $sb $M $y $labW $rowH $Col.Panel $Col.Line 1 6
            $styleC = $Col.Muted; if ($d0.Style -eq 'MBR' -and ($d0.Boot -or $d0.System)) { $styleC = $Col.Warn }
            Add-SvgText $sb ($M + 10) ($y + 18) (Tx ('Disk ' + $d0.Disk + $(if ($d0.Boot -or $d0.System) { '  (boot)' } else { '' }))) $Col.Text 12.5 '700'
            Add-SvgText $sb ($M + 10) ($y + 34) (Tx ($d0.DiskName + ', ' + $d0.Bus) 36) $Col.Muted 11
            Add-SvgText $sb ($M + 10) ($y + 50) ((Tx ([string](F1 $diskGB) + ' GB  |  ')) + '<tspan fill="' + $styleC + '">' + (Tx $d0.Style) + '</tspan>') $Col.Muted 11

            $parts = @($rowsD | Where-Object { $_.Partition -ne '' -and $_.Partition -ne $null } | Sort-Object { [int]$_.Partition })
            if ($parts.Count -eq 0) {
                Add-SvgRect $sb $barX $y $barW $rowH 'url(#hatch)' $Col.Line 1 6
                Add-SvgText $sb ($barX + 12) ($y + 36) 'No partitions' $Col.Muted 12
                $y += $rowH + 10; continue
            }
            # widths: proportional, with a minimum so tiny partitions stay readable
            $minW = 92.0
            $used = 0.0; foreach ($pt in $parts) { $used += [double]$pt.SizeGB }
            $unalloc = [math]::Max(0.0, $diskGB - $used)
            $segs = @(); foreach ($pt in $parts) { $segs += , @($pt, [double]$pt.SizeGB) }
            if ($unalloc -gt [math]::Max(1.0, $diskGB * 0.01)) { $segs += , @($null, $unalloc) }
            $nSmall = 0; $bigTotal = 0.0
            foreach ($sg in $segs) { if ($diskGB -gt 0 -and ($sg[1] / $diskGB * $barW) -lt $minW) { $nSmall++ } else { $bigTotal += $sg[1] } }
            $avail = $barW - $nSmall * $minW - ($segs.Count - 1) * 3
            $sx = $barX
            foreach ($sg in $segs) {
                $pt = $sg[0]; $gb = $sg[1]
                $w = $minW
                if (-not ($diskGB -gt 0 -and ($gb / $diskGB * $barW) -lt $minW) -and $bigTotal -gt 0) { $w = $avail * $gb / $bigTotal }
                if ($null -eq $pt) {
                    Add-SvgRect $sb $sx $y $w $rowH 'url(#hatch)' $Col.Line 1 4
                    Add-SvgText $sb ($sx + 8) ($y + 20) 'Unallocated' $Col.Muted 11.5 '600'
                    Add-SvgText $sb ($sx + 8) ($y + 36) ((F1 $gb) + ' GB') $Col.Muted 11
                } else {
                    $tc = $Col.Accent
                    if ($typeCol.ContainsKey([string]$pt.Type)) { $tc = $typeCol[[string]$pt.Type] }
                    if ($pt.Label -match 'Reserved|Recovery' -or $pt.Type -match 'System|Reserved|Recovery') { if ($pt.Type -eq 'Recovery' -or $pt.Label -match 'Recovery') { $tc = '#8a6fb0' } else { $tc = '#6b7785' } }
                    $isOs = ($pt.Letter -eq 'C:')
                    $local = ($pt.Letter -and -not $isOs -and -not ($pt.Boot -or $pt.System) -and $pt.Type -notmatch 'System|Reserved|Recovery')
                    if ($local) { $tc = '#2bb3a3' }
                    $hc = $Col.Line; if ($pt.Health -and $pt.Health -ne 'Healthy') { $hc = $Col.Fail }
                    Add-SvgRect $sb $sx $y $w $rowH $Col.Panel2 $hc 1 4
                    Add-SvgRect $sb $sx $y $w 5 $tc 'none' 0 2
                    $maxC = [int](($w - 14) / 6.3)
                    $title = ''
                    if ($pt.Letter) { $title = $pt.Letter + ' ' }
                    if ($pt.Label) { $title += $pt.Label } elseif (-not $pt.Letter) { $title += $pt.Type }
                    Add-SvgText $sb ($sx + 8) ($y + 21) (Tx $title.Trim() $maxC) $Col.Text 12 '600'
                    Add-SvgText $sb ($sx + 8) ($y + 36) (Tx ((F1 $gb) + ' GB ' + $pt.FileSystem) $maxC) $Col.Muted 11
                    if ($pt.FreeGB -ne '' -and $null -ne $pt.FreeGB -and $gb -gt 0) {
                        $fr = [double]$pt.FreeGB
                        Add-SvgUsageBar $sb ($sx + 8) ($y + 44) ($w - 16) (1 - $fr / $gb) 5
                        if ($w -gt 150) { Add-SvgText $sb ($sx + $w - 8) ($y + 36) ((F1 $fr) + ' GB free') $Col.Muted 10.5 'normal' 'end' }
                    }
                    if ($pt.Letter) {
                        $vmsHere = @(Get-VmsOnPath $NodeData ($pt.Letter + '\') | Where-Object { $_.Node -eq $node })
                        if ($vmsHere.Count -and $w -gt 150) {
                            Add-SvgText $sb ($sx + 8) ($y + $rowH - 6) (Tx ('VMs: ' + (($vmsHere | ForEach-Object { $_.Name }) -join ', ')) $maxC) $Col.Fail 10.5 '600'
                        }
                    }
                }
                $sx += $w + 3
            }
            $y += $rowH + 10
        }
        $y += 8
    }
    [void]$sb.Append('</svg>')
    return $sb.ToString()
}


# How each volume's copies are laid out across nodes, and what failures it survives
function New-ResiliencySvg($Cluster) {
    $nodes = @(Get-Arr $Cluster.Nodes | ForEach-Object { $_.Name })
    $vols = @(Get-Arr $Cluster.VirtualDisks | Sort-Object @{ Expression = { if ($_.FriendlyName -eq 'ClusterPerformanceHistory') { 1 } else { 0 } } }, FriendlyName)
    if ($nodes.Count -eq 0 -or $vols.Count -eq 0) { return '' }
    $disks = @(Get-Arr $Cluster.PhysicalDisks | Where-Object { $_.Model -or $_.SerialNumber })
    $N = $nodes.Count
    $W = 1200; $M = 24
    $leftW = 820; $tableX = $M + $leftW + 24; $tableW = $W - $M - 16 - $tableX
    $nodeGap = 56
    $nodeW = ($leftW - ($N - 1) * $nodeGap) / $N
    $copyCol = @(@('#4c9be8', '#8cc0f5'), @('#b07cf0', '#d2b3f8'), @('#2bb3a3', '#7fd6cb'), @('#e0a34c', '#f0c98a'))
    $blockH = 300
    $H = 16 + $vols.Count * ($blockH + 18)

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ' + $W + ' ' + (Rn $H) + '" font-family="Segoe UI, system-ui, sans-serif">')
    $y0 = 16
    foreach ($v in $vols) {
        $vk = Get-VolKind $v
        $isMap = ($vk -eq 'map' -or $vk -eq 'nestedmap')
        $copies = Get-VolMirrorCopies $v; if ($copies -lt 1) { $copies = 1 }
        $isParity = ($vk -eq 'parity2')
        $perNode = @(); for ($i = 0; $i -lt $N; $i++) { $perNode += 0 }
        if (-not $isParity) { for ($c = 0; $c -lt $copies; $c++) { $perNode[$c % $N]++ } }
        $maxPer = ($perNode | Measure-Object -Maximum).Maximum
        $nested = ($N -eq 2 -and ($vk -eq 'nested2' -or $vk -eq 'nestedmap'))
        $kind = Get-VolKindLabel $v
        if ($vk -eq 'nestedmap') { $kind = 'Nested mirror-accelerated parity (mirror tier: 4 copies, 2 per server; then nested parity)' }
        elseif ($vk -eq 'map') { $kind = 'Mirror-accelerated parity (mirror tier x' + $copies + ', then parity)' }
        elseif ($nested) { $kind = 'Nested two-way mirror (4 copies: 2 per server)' }
        elseif ($v.Resiliency -eq 'Mirror' -and $copies -eq 2) { $kind = 'Two-way mirror (2 copies: 1 per server)' }
        elseif ($v.Resiliency -eq 'Mirror' -and $copies -eq 3) { $kind = 'Three-way mirror (3 copies)' }
        $eff = 0; if ([double]$v.Footprint -gt 0) { $eff = [math]::Round(100 * [double]$v.Size / [double]$v.Footprint, 0) }
        $ok = ($v.HealthStatus -eq 'Healthy' -and $v.OperationalStatus -eq 'OK')

        # Frame + title
        Add-SvgRect $sb $M $y0 ($W - 2 * $M) $blockH '#141a21' $(if ($ok) { $Col.Line } else { $Col.Fail }) 1 8
        Add-SvgText $sb ($M + 16) ($y0 + 26) ((Tx $v.FriendlyName) + '<tspan fill="' + $Col.Muted + '" font-weight="400">   ' + (Tx $kind) + '</tspan>') $Col.Text 15 '700'
        Add-SvgText $sb ($W - $M - 16) ($y0 + 26) ((F0 ($v.Size / 1GB)) + ' GB usable  /  ' + (F0 ($v.Footprint / 1GB)) + ' GB of pool  =  ' + $eff + '% efficiency') $Col.Muted 12 'normal' 'end'

        # Node columns with copies + drives
        $ny = $y0 + 46; $nh = 196
        $copyIdx = 0
        $copyRects = @()
        for ($i = 0; $i -lt $N; $i++) {
            $nx = $M + 16 + $i * ($nodeW + $nodeGap)
            Add-SvgRect $sb $nx $ny ($nodeW - 16) $nh $Col.Panel $Col.Line 1 6
            Add-SvgText $sb ($nx + 12) ($ny + 20) (Tx $nodes[$i]) $Col.Text 13 '700'
            $nd = @($disks | Where-Object { $_.Node -eq $nodes[$i] })
            $cap = @($nd | Where-Object { $_.Usage -ne 'Journal' })
            $cache = @($nd | Where-Object { $_.Usage -eq 'Journal' })
            # copies
            $cy = $ny + 34
            $mine = @()
            if ($isParity) {
                Add-SvgRect $sb ($nx + 12) $cy ($nodeW - 40) 30 '#e0a34c' 'none' 0 4
                Add-SvgText $sb ($nx + 22) ($cy + 20) 'Data + parity striped across all servers' '#1a1a1a' 11.5 '700'
                $cy += 38
            } else {
                for ($k = 0; $k -lt $perNode[$i]; $k++) {
                    $cc = $copyCol[$i % $copyCol.Count][[math]::Min($k, 1)]
                    Add-SvgRect $sb ($nx + 12) $cy ($nodeW - 40) 30 $cc 'none' 0 4
                    Add-SvgText $sb ($nx + 22) ($cy + 20) ('Copy ' + ($copyIdx + 1) + $(if ($perNode[$i] -gt 1) { $(if ($k -eq 0) { '  (drive set A)' } else { '  (drive set B - different drives)' }) } elseif ($isMap) { '  (mirror tier copy)' } else { '  (complete copy of the volume)' })) '#0f1419' 11.5 '700'
                    $mine += $cy
                    $copyRects += , @(($nx + 12 + ($nodeW - 40)), ($cy + 15), $i, ($nx + 12))
                    $copyIdx++; $cy += 38
                }
                if ($mine.Count -ge 2) {
                    # inner mirror bracket
                    $bx = $nx + $nodeW - 24
                    Add-SvgPath $sb ('M' + (Rn ($bx - 4)) + ',' + (Rn ($mine[0] + 15)) + ' h8 V' + (Rn ($mine[$mine.Count - 1] + 15)) + ' h-8') $Col.Text 1.5
                }
            }
            # drives row
            $dy = $ny + $nh - 58
            Add-SvgText $sb ($nx + 12) ($dy - 6) ('Capacity drives (' + $cap.Count + ')' + $(if ($cap.Count) { ' - ' + (F0 ($cap[0].Size / 1GB)) + ' GB ' + $cap[0].MediaType } else { '' })) $Col.Muted 10.5
            $dw = [math]::Min(46.0, (($nodeW - 40) - 6 * [math]::Max(0, $cap.Count - 1)) / [math]::Max(1, $cap.Count))
            for ($d = 0; $d -lt $cap.Count; $d++) {
                $dx = $nx + 12 + $d * ($dw + 6)
                $hc = $Col.Pass; if ($cap[$d].HealthStatus -ne 'Healthy') { $hc = $Col.Fail }
                Add-SvgRect $sb $dx $dy $dw 22 $Col.Panel2 $hc 1.2 3
                Add-SvgText $sb ($dx + $dw / 2) ($dy + 15) ('D' + ($d + 1)) $Col.Muted 10 '600' 'middle'
            }
            if (-not $isParity -and $perNode[$i] -ge 2 -and $cap.Count -gt 0) {
                Add-SvgText $sb ($nx + 12) ($cy + 6) 'A and B are spread across all drives in this server, never on the same drive' $Col.Muted 10
            }
            Add-SvgText $sb ($nx + 12) ($ny + $nh - 10) ('SSD cache: ' + $cache.Count + ' x ' + $(if ($cache.Count) { (F0 ($cache[0].Size / 1GB)) + ' GB' } else { 'none' }) + ' (accelerates writes; not a copy)') $Col.Muted 10
        }
        # cross-server mirror connectors
        if (-not $isParity -and $N -ge 2) {
            $byNode = @{}
            foreach ($r in $copyRects) { if (-not $byNode.ContainsKey($r[2])) { $byNode[$r[2]] = $r } }
            for ($i = 0; $i -lt $N - 1; $i++) {
                if ($byNode.ContainsKey($i) -and $byNode.ContainsKey($i + 1)) {
                    $a = $byNode[$i]; $b = $byNode[$i + 1]
                    Add-SvgLine $sb ($a[0] + 14) $a[1] ($b[3]) $b[1] $Col.Text 2 '5,4'
                    Add-SvgText $sb (($a[0] + 14 + $b[3]) / 2) ($a[1] - 6) 'mirror' $Col.Muted 10 '600' 'middle'
                    Add-SvgText $sb (($a[0] + 14 + $b[3]) / 2) ($a[1] + 14) 'across servers' $Col.Muted 10 '600' 'middle'
                }
            }
        }
        if ($isMap) {
            Add-SvgText $sb ($M + 16) ($ny + $nh + 38) 'Copies shown are the mirror tier (new writes). Colder data rotates into the parity tier, which has the same fault tolerance but is slower to read and rewrite.' $Col.Muted 11
        }
        if ($nested) {
            Add-SvgText $sb ($M + 16) ($ny + $nh + 22) 'Nested: each server holds two copies on different drives (mirror within the server), and the servers mirror each other.' $Col.Muted 11
        } elseif (-not $isParity) {
            Add-SvgText $sb ($M + 16) ($ny + $nh + 22) ('Each server holds ' + $maxPer + ' copy - while one server is down, the other holds the only copy.') $Col.Muted 11
        }

        # Failure tolerance table
        $ty = $y0 + 46
        Add-SvgRect $sb $tableX $ty $tableW $nh $Col.Panel $Col.Line 1 6
        Add-SvgText $sb ($tableX + 12) ($ty + 20) 'SURVIVES?' $Col.Muted 11 '700'
        $remainNodeDown = $copies - $maxPer
        $rows = @()
        if ($isParity) {
            $r = [int]$v.Redundancy
            $rows = @(@('1 drive fails', ($r -ge 1)), @('1 server down', ($r -ge 1)), @('2 simultaneous failures', ($r -ge 2)))
        } else {
            $rows = @(
                @('1 drive fails', ($copies -ge 2)),
                @('1 server down (patching / upgrade)', ($remainNodeDown -ge 1)),
                @('server down + drive fails on the other', ($remainNodeDown -ge 2)),
                @('1 drive fails in each server at once', ($copies -ge 3)),
                @('both servers down', $false)
            )
        }
        $ry = $ty + 44
        foreach ($row in $rows) {
            $yes = [bool]$row[1]
            $mc = $Col.Fail; if ($yes) { $mc = $Col.Pass }
            [void]$sb.Append('<circle cx="' + (Rn ($tableX + 22)) + '" cy="' + (Rn ($ry - 4)) + '" r="8" fill="' + $mc + '" fill-opacity="0.2" stroke="' + $mc + '" stroke-width="1.5"/>')
            if ($yes) { Add-SvgPath $sb ('M' + (Rn ($tableX + 18)) + ',' + (Rn ($ry - 4)) + ' l3,3 l6,-7') $mc 2 }
            else { Add-SvgPath $sb ('M' + (Rn ($tableX + 19)) + ',' + (Rn ($ry - 7)) + ' l6,6 M' + (Rn ($tableX + 25)) + ',' + (Rn ($ry - 7)) + ' l-6,6') $mc 2 }
            Add-SvgText $sb ($tableX + 38) $ry (Tx $row[0]) $Col.Text 11.5
            $ry += 28
        }
        Add-SvgText $sb ($tableX + 12) ($ty + $nh - 10) $(if ($isParity) { 'Parity: efficient, slower writes' } else { 'Copies left with 1 server down: ' + $remainNodeDown }) $Col.Muted 10.5
        $y0 += $blockH + 18
    }
    [void]$sb.Append('</svg>')
    return $sb.ToString()
}

# ---------------------------------------------------------------------------
# Sizing export: one JSON object that the S2D Space Planner (plan block) and
# the S2D Server Sizer (workload block) can both import.
# ---------------------------------------------------------------------------
$PlannerUrl = 'https://claude.ai/artifact/9R1JKVyWunfyWQ8fp4AkGD'
$SizerUrl   = 'https://claude.ai/artifact/QjadDLUZCAMkFDqCf39XkV'

function New-SizingExport($Cluster, $NodeData, $ResultList) {
    $notes = New-Object System.Collections.Generic.List[string]
    $nodeNames = @(Get-Arr $Cluster.Nodes | ForEach-Object { $_.Name })
    $N = [math]::Max(1, $nodeNames.Count)

    # drives
    $pd = @(Get-Arr $Cluster.PhysicalDisks)
    $cap = @($pd | Where-Object { $_.Usage -ne 'Journal' -and $_.Usage -ne 'Retired' })
    $cache = @($pd | Where-Object { $_.Usage -eq 'Journal' })
    $capPer = @($cap | Group-Object Node | ForEach-Object { $_.Count })
    $cachePer = @($cache | Group-Object Node | ForEach-Object { $_.Count })
    $capCount = 0; if ($capPer.Count) { $capCount = ($capPer | Measure-Object -Minimum).Minimum }
    $cacheCount = 0; if ($cachePer.Count) { $cacheCount = ($cachePer | Measure-Object -Minimum).Minimum }
    if ($capPer.Count -and (($capPer | Measure-Object -Maximum).Maximum -ne $capCount)) { $notes.Add('Nodes have different capacity drive counts; the planner uses the smallest (' + $capCount + ' per node).') }
    $capTB = 0.0; if ($cap.Count) { $capTB = [math]::Round(([double]($cap | Measure-Object Size -Minimum).Minimum) / 1e12, 2) }
    $cacheTB = 0.0; if ($cache.Count) { $cacheTB = [math]::Round(([double]($cache | Measure-Object Size -Minimum).Minimum) / 1e12, 2) }
    if ($cap.Count -and (@($cap | ForEach-Object { [math]::Round([double]$_.Size / 1e10) } | Sort-Object -Unique).Count -gt 1)) { $notes.Add('Capacity drives are not all the same size; the planner uses the smallest (' + $capTB + ' TB).') }
    $media = 'SSD'
    if ($cap.Count) {
        $top = @($cap | Group-Object { if ($_.BusType -eq 'NVMe') { 'NVMe' } elseif ($_.MediaType -eq 'HDD') { 'HDD' } else { 'SSD' } } | Sort-Object Count -Descending)[0].Name
        if ($top) { $media = $top }
    }

    # network: storage = networks that carry SMB / S2D
    $funcs = @(Get-NetworkFunctions $Cluster $NodeData)
    $storNets = @($funcs | Where-Object { $_.Functions -contains 'SMB / S2D' })
    if (-not $storNets.Count) { $storNets = @($funcs | Where-Object { $_.Net.Role -eq 'Cluster' }) }
    $storNetNames = @($storNets | ForEach-Object { $_.Name })
    $first = $nodeNames | Select-Object -First 1
    $nd0 = $null; if ($first -and $NodeData.Contains($first)) { $nd0 = $NodeData[$first] }
    $storAdapters = @(Get-Arr $Cluster.NetInterfaces | Where-Object { $_.Node -eq $first -and $storNetNames -contains $_.Network } | ForEach-Object { $_.Adapter })
    $storNics = @(); if ($nd0) { $storNics = @(Get-Arr $nd0.Nics | Where-Object { $storAdapters -contains $_.InterfaceDescription }) }
    $rdmaPorts = @($storNics | Where-Object { $_.RdmaEnabled -and $_.Status -eq 'Up' }).Count
    $speed = 10
    $sp = @($storNics | ForEach-Object { if ([string]$_.LinkSpeed -match '([\d.]+)\s*Gbps') { [double]$Matches[1] } } | Sort-Object -Descending)
    if ($sp.Count) { $speed = @(10, 25, 40, 100 | Where-Object { $_ -ge $sp[0] })[0]; if (-not $speed) { $speed = 100 } }
    $proto = 'iWARP'; if (@($storNics | Where-Object { [string]$_.RdmaTech -match 'RoCE' }).Count) { $proto = 'RoCEv2' }
    $topo = 'switched'
    $direct = ($N -eq 2 -and $storNets.Count -gt 0)
    foreach ($sn in $storNets) {
        $ifCount = @(Get-Arr $Cluster.NetInterfaces | Where-Object { $_.Network -eq $sn.Name }).Count
        if ($sn.Net.Role -ne 'Cluster' -or $ifCount -gt 2) { $direct = $false }
    }
    if ($direct) {
        $topo = 'switchless'; $notes.Add('Storage network assumed switchless (direct connect): two nodes with cluster-only storage networks. Change it in the planner if the nodes go through a switch.')
    }
    if (-not $rdmaPorts) { $notes.Add('No RDMA-enabled storage NICs found: storage runs as SMB over TCP (' + $storNics.Count + ' storage port(s) per node at ' + $speed + ' GbE).') }
    $mgmt = 0
    if ($nd0) {
        $members = @(Get-Arr $nd0.VSwitches | ForEach-Object { ([string]$_.Members) -split '; ' } | Where-Object { $_ })
        $mgmt = @(Get-Arr $nd0.Nics | Where-Object { $_.Status -eq 'Up' -and $members -contains $_.InterfaceDescription }).Count
    }
    if ($mgmt -lt 1) { $mgmt = 1 }

    # services
    $wit = 'None'
    if ($Cluster.WitnessName) { if ([string]$Cluster.WitnessType -match 'Cloud') { $wit = 'Cloud' } elseif ([string]$Cluster.WitnessType -match 'File') { $wit = 'FileShare' } }
    $boot = 'mirror'
    if (@($ResultList | Where-Object { $_.Check -eq 'Boot disk redundancy' -and $_.Status -ne 'PASS' }).Count) { $boot = 'single' }

    # volumes (system volume excluded)
    $vols = @()
    foreach ($v in @(Get-Arr $Cluster.VirtualDisks | Where-Object { $_.FriendlyName -ne 'ClusterPerformanceHistory' })) {
        $res = Get-VolKind $v
        if ($res -eq 'simple') { $res = 'mirror2' }
        $vi = @(Get-Arr $Cluster.VolumeInfo | Where-Object { $_.VirtualDisk -eq $v.FriendlyName })
        $fs = 'ReFS'; if ($vi.Count -and [string]$vi[0].FileSystem -notmatch 'ReFS') { $fs = 'NTFS' }
        $vols += [ordered]@{ name = [string]$v.FriendlyName; size = [math]::Floor([double]$v.Size / 1GB); unit = 'GiB'; res = $res; mirror = 20; fs = $fs; prov = $(if ([string]$v.Provisioning -eq 'Thin') { 'Thin' } else { 'Fixed' }) }
    }

    $plan = [ordered]@{
        env = 'onprem'; cluster = [string]$Cluster.Name; os = [string]$TargetVersion; nodes = $N
        media = $media; capCount = [int]$capCount; capTB = $capTB; cacheCount = [int]$cacheCount; cacheTB = $cacheTB
        reserveMode = 'auto'; reserveDrives = [math]::Min($N, 4); headroom = 0
        storageTopo = $topo; rdmaPorts = [int]$rdmaPorts; rdmaSpeed = [int]$speed; rdmaProto = $proto; mgmtPorts = [int]$mgmt
        witness = $wit; boot = $boot; volumes = $vols
    }

    # workload: clustered VMs (what lives on S2D); falls back to all VMs
    $all = @(); foreach ($k in $NodeData.Keys) { foreach ($vm in @(Get-Arr $NodeData[$k].VMs)) { $all += [pscustomobject]@{ Node = $k; VM = $vm } } }
    $cvm = @($all | Where-Object { $_.VM.IsClustered })
    $scope = 'clustered VMs'
    if (-not $cvm.Count) { $cvm = $all; $scope = 'all VMs (none are clustered)' }
    $vmList = @($all | ForEach-Object { [ordered]@{ name = $_.VM.Name; node = $_.Node; clustered = [bool]$_.VM.IsClustered; state = [string]$_.VM.State; vcpu = [int]$_.VM.vCPU; ramGB = [double]$_.VM.MemoryGB; diskGB = [double]$_.VM.DiskGB; usedGB = [double]$_.VM.DiskUsedGB } })
    $cnt = [math]::Max(1, $cvm.Count)
    $sumCpu = 0; $sumRam = 0.0; $sumUsed = 0.0; $sumProv = 0.0
    foreach ($x in $cvm) { $sumCpu += [int]$x.VM.vCPU; $sumRam += [double]$x.VM.MemoryGB; $sumUsed += [double]$x.VM.DiskUsedGB; $sumProv += [double]$x.VM.DiskGB }
    $diskSource = 'vhdx'
    $perDisk = $sumUsed / $cnt
    if ($sumUsed -le 0) {
        $usedCsv = 0.0
        foreach ($vi in @(Get-Arr $Cluster.VolumeInfo)) { $usedCsv += ([double]$vi.VolSize - [double]$vi.VolFree) }
        $perDisk = ($usedCsv / 1GB) / $cnt; $diskSource = 'estimated from CSV used space'
        $notes.Add('Per-VM disk use estimated from CSV used space (' + [math]::Round($usedCsv / 1GB) + ' GB across ' + $cvm.Count + ' VMs). Re-run the latest script on the cluster for exact VHDX figures.')
    }
    $cores = 0; $ram = 0.0; foreach ($k in $NodeData.Keys) { $cores += [int]$NodeData[$k].Cores; $ram += [double]$NodeData[$k].MemoryGB }
    $runCpu = 0; foreach ($x in @($all | Where-Object { [string]$_.VM.State -eq 'Running' })) { $runCpu += [int]$x.VM.vCPU }
    $workload = [ordered]@{
        scope = $scope; vms = $cvm.Count; vcpu = [math]::Ceiling($sumCpu / $cnt); ram = [math]::Ceiling($sumRam / $cnt); disk = [math]::Max(1, [math]::Ceiling($perDisk))
        diskSource = $diskSource; totalVcpu = $sumCpu; totalRamGB = [math]::Round($sumRam, 1); totalUsedGB = [math]::Round($(if ($diskSource -eq 'vhdx') { $sumUsed } else { $perDisk * $cnt }), 1); totalProvisionedGB = [math]::Round($sumProv, 1)
        currentRatio = $(if ($cores) { [math]::Round($runCpu / $cores, 2) } else { 0 }); vmList = $vmList
    }

    $vendor = 'generic'; $mf = ''; $model = ''; $cpu = ''; $sock = 0; $cpn = 0; $mem = 0
    if ($nd0) {
        $mf = [string]$nd0.Manufacturer; $model = [string]$nd0.Model; $cpu = [string]$nd0.CPU; $sock = [int]$nd0.Sockets; $cpn = [int]$nd0.Cores; $mem = [double]$nd0.MemoryGB
        $vendor = Get-HwVendor $mf $model
    }
    $pool = @(Get-Arr $Cluster.Pools)[0]
    # current OS (lowest build across nodes) and the vendor's OS ceiling for this hardware
    $builds = @(foreach ($k in $NodeData.Keys) { [int]$NodeData[$k].Build })
    $minBuild = 0; if ($builds.Count) { $minBuild = [int](($builds | Measure-Object -Minimum).Minimum) }
    $osNow = ''; if ($BuildName.ContainsKey($minBuild)) { $osNow = [string]$BuildName[$minBuild] }
    $maxOS = $null; $supportNote = ''
    $ceil = Get-OsCeiling $mf $model $cpu
    if ($ceil) { $maxOS = $ceil.MaxOS; $supportNote = $ceil.Note }
    if (-not $maxOS) {
        $hwr = @($ResultList | Where-Object { $_.Check -like 'Vendor support for*' } | Select-Object -First 1)
        if ($hwr.Count) { $supportNote = [string]$hwr[0].Detail }
    }
    $gen = ''; if ($model -match '(Gen\s?\d+(\s?Plus)?|\b[RTMC]\d{3}\w*\b)') { $gen = $Matches[1] }
    $blockers = @($ResultList | Where-Object { $_.Status -eq 'FAIL' } | ForEach-Object { [ordered]@{ node = [string]$_.Node; check = [string]$_.Check; detail = [string]$_.Detail } } | Select-Object -First 12)
    $current = [ordered]@{
        nodes = $N; vendor = $vendor; manufacturer = $mf; model = $model; cpu = $cpu; sockets = $sock; coresPerNode = $cpn; memoryGBPerNode = $mem
        generation = $gen; os = $osNow; osBuild = $minBuild; maxOS = $maxOS; supportNote = $supportNote; functionalLevel = $Cluster.FunctionalLevel
        blockers = $blockers
        targetOS = [string]$TargetVersion; poolRawTiB = $(if ($pool) { [math]::Round([double]$pool.Size / 1TB, 2) } else { 0 }); poolAllocatedTiB = $(if ($pool) { [math]::Round([double]$pool.AllocatedSize / 1TB, 2) } else { 0 })
    }
    return [ordered]@{ source = 's2d-cluster-export'; v = 1; generated = (Get-Date).ToString('yyyy-MM-ddTHH:mm'); tool = 'Test-S2DUpgradeReadiness.ps1'; cluster = [string]$Cluster.Name; plan = $plan; workload = $workload; current = $current; notes = $notes.ToArray() }
}

function Export-HtmlReport {
    param(
        [string]$Path,
        [System.Collections.Specialized.OrderedDictionary]$Sheets,
        [string]$Title, [string]$Verdict, [string]$VerdictStatus,
        [int]$Fail, [int]$Warn, [int]$Info, [int]$Pass,
        [object[]]$Facts,
        [string[]]$Diagrams,
        [string[]]$DiagramTitles,
        [string]$SizingJson
    )
    $css = @'
:root{--bg:#0f1419;--panel:#171e26;--panel2:#1d2630;--line:#2a3542;--text:#d8dee6;--muted:#8693a3;--accent:#4c9be8;
--fail:#e5484d;--warn:#f5a524;--info:#3e8ed0;--pass:#30a46c;--hover:#1a232d;--fix:#b9c6d4;--diag:#141a21}
html[data-mode=light]{--bg:#f1f5f9;--panel:#ffffff;--panel2:#f8fafc;--line:#d5dde6;--text:#0f172a;--muted:#5b6672;--hover:#eef3f8;--fix:#334155;--diag:#ffffff;--warn:#c27c0e}
html[data-mode=light] text[fill="#d8dee6"]{fill:#0f172a}html[data-mode=light] text[fill="#8693a3"]{fill:#5b6672}
html[data-mode=light] rect[fill="#141a21"]{fill:#f4f7fa}html[data-mode=light] rect[fill="#1d2630"]{fill:#eef2f6}
html[data-mode=light] rect[fill="#232e3a"]{fill:#e2e8f0}html[data-mode=light] rect[fill="#0f1419"]{fill:#e9eef3}
html[data-mode=light] rect[fill="#2a3542"]{fill:#d5dde6}html[data-mode=light] [stroke="#2a3542"]{stroke:#c3cdd8}
html[data-mode=light] rect[fill="#2a1618"]{fill:#fdecec}
html[data-mode=light] text[fill="#e8d45b"]{fill:#9a7b00}html[data-mode=light] text[fill="#5bc8e8"]{fill:#0e7490}
html[data-mode=light] text[fill="#7fc65a"]{fill:#3f7f1f}html[data-mode=light] text[fill="#e0a34c"]{fill:#b45309}
html[data-mode=light] text[fill="#f5a524"]{fill:#b45309}html[data-mode=light] text[fill="#2bb3a3"]{fill:#0f766e}
html[data-mode=light] text[fill="#e86fa8"]{fill:#be185d}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--text);font:14px/1.45 "Segoe UI",system-ui,sans-serif}
header{padding:24px 32px;border-bottom:1px solid var(--line);background:var(--panel)}
h1{margin:0 0 4px;font-size:22px;font-weight:600}h2{font-size:16px;margin:28px 0 10px;font-weight:600}
.sub{color:var(--muted)}main{padding:8px 32px 48px;max-width:1600px}
.verdict{display:inline-block;margin-top:12px;padding:6px 14px;border-radius:6px;font-weight:600}
.verdict.fail{background:rgba(229,72,77,.15);color:var(--fail);border:1px solid var(--fail)}
.verdict.warn{background:rgba(245,165,36,.15);color:var(--warn);border:1px solid var(--warn)}
.verdict.pass{background:rgba(48,164,108,.15);color:var(--pass);border:1px solid var(--pass)}
.tiles{display:flex;gap:12px;flex-wrap:wrap;margin-top:20px}
.tile{flex:1 1 140px;background:var(--panel2);border:1px solid var(--line);border-radius:8px;padding:12px 16px;cursor:pointer;user-select:none}
.tile .n{font-size:28px;font-weight:700}.tile .l{color:var(--muted);font-size:12px;text-transform:uppercase;letter-spacing:.05em}
.tile.fail .n{color:var(--fail)}.tile.warn .n{color:var(--warn)}.tile.info .n{color:var(--info)}.tile.pass .n{color:var(--pass)}
.tile.active{outline:2px solid var(--accent)}
.facts{display:grid;grid-template-columns:220px 1fr;gap:4px 16px;background:var(--panel);border:1px solid var(--line);border-radius:8px;padding:14px 18px}
.facts div:nth-child(odd){color:var(--muted)}
.blockers{background:rgba(229,72,77,.08);border:1px solid rgba(229,72,77,.4);border-radius:8px;padding:10px 18px}
.blockers li{margin:6px 0}
.toolbar{display:flex;gap:10px;align-items:center;margin:10px 0}
input[type=search]{background:var(--panel2);border:1px solid var(--line);color:var(--text);padding:7px 10px;border-radius:6px;width:320px}
table{width:100%;border-collapse:collapse;background:var(--panel);border:1px solid var(--line);border-radius:8px;overflow:hidden;font-size:13px}
th{background:var(--panel2);text-align:left;padding:8px 10px;position:sticky;top:0;cursor:pointer;white-space:nowrap;border-bottom:1px solid var(--line)}
th:hover{color:var(--accent)}td{padding:7px 10px;border-top:1px solid var(--line);vertical-align:top;word-break:break-word}
tr:hover td{background:var(--hover)}td.fix{color:var(--fix);font-size:12.5px;min-width:260px}
#checks td:nth-child(1),#checks td:nth-child(2),#checks td:nth-child(4){white-space:nowrap}
#checks td:nth-child(3){min-width:170px}
.b{display:inline-block;white-space:nowrap;min-width:48px;text-align:center;padding:1px 8px;border-radius:4px;font-size:11px;font-weight:700}
.b.fail{background:var(--fail);color:#fff}.b.warn{background:var(--warn);color:#1a1a1a}.b.info{background:var(--info);color:#fff}.b.pass{background:var(--pass);color:#fff}
details{background:var(--panel);border:1px solid var(--line);border-radius:8px;margin:10px 0}
summary{padding:10px 14px;cursor:pointer;font-weight:600}summary .cnt{color:var(--muted);font-weight:400;margin-left:6px}
details .inner{padding:0 14px 14px}.muted{color:var(--muted)}
footer{color:var(--muted);font-size:12px;padding:20px 32px;border-top:1px solid var(--line)}
.disclaimer{margin:28px 0 0;padding:12px 16px;border:1px solid var(--line);border-left:3px solid var(--warn);border-radius:6px;background:var(--panel);color:var(--muted);font-size:12px;line-height:1.5}
.disclaimer strong{color:var(--text)}
.sizing{background:var(--panel);border:1px solid var(--line);border-radius:8px;padding:14px 18px}.sizing p{margin:0 0 10px}.sizing textarea{width:100%;height:120px;background:var(--panel2);color:var(--text);border:1px solid var(--line);border-radius:6px;font:12px Consolas,monospace;padding:8px;resize:vertical}
.sizing .row{display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-top:8px}.sizing button,.sizing a.btn{background:var(--accent);color:#fff;border:0;border-radius:6px;padding:7px 14px;font-weight:600;cursor:pointer;text-decoration:none;font-size:13px}.sizing a.btn{background:var(--panel2);color:var(--text);border:1px solid var(--line)}
.sizing ul{margin:6px 0 0;padding-left:18px;color:var(--muted);font-size:12.5px}
.diagram{background:var(--diag);border:1px solid var(--line);border-radius:8px;padding:12px;overflow-x:auto;margin-bottom:14px}
.diagram svg{width:100%;height:auto;min-width:960px;display:block}
.diagram h3{margin:2px 4px 10px;font-size:13px;color:var(--muted);font-weight:600;text-transform:uppercase;letter-spacing:.05em}
.themebtn{position:fixed;top:12px;right:14px;z-index:50;font:600 12px Segoe UI,system-ui,sans-serif;padding:6px 12px;border-radius:999px;cursor:pointer;border:1px solid var(--line);background:var(--panel);color:var(--text);box-shadow:0 1px 4px rgba(0,0,0,.15)}.themebtn:hover{border-color:var(--accent)}@media print{.themebtn{display:none}}
@media print{body{background:#fff;color:#000}header,table,details,.facts{background:#fff}details{display:block}.toolbar,.tiles{display:none}}
'@
    $js = @'
var statusFilter="";
function applyFilter(){var q=(document.getElementById("q").value||"").toLowerCase();
 var rows=document.querySelectorAll("#checks tbody tr");
 for(var i=0;i<rows.length;i++){var r=rows[i];var okS=!statusFilter||r.getAttribute("data-status")===statusFilter;
  var okQ=!q||r.textContent.toLowerCase().indexOf(q)>=0;r.style.display=(okS&&okQ)?"":"none";}}
function copySizing(){var t=document.getElementById("sizingJson"),m=document.getElementById("sizingMsg");
 var ok=function(x){m.textContent=x;setTimeout(function(){m.textContent=""},2500)};
 try{navigator.clipboard.writeText(t.value).then(function(){ok("Copied")},function(){t.focus();t.select();ok("Press Ctrl+C")})}catch(e){t.focus();t.select();ok("Press Ctrl+C")}}
function setStatus(s,el){statusFilter=(statusFilter===s)?"":s;var t=document.querySelectorAll(".tile");
 for(var i=0;i<t.length;i++){t[i].classList.remove("active");}if(statusFilter){el.classList.add("active");}applyFilter();}
function filterTable(id,q){q=q.toLowerCase();var rows=document.querySelectorAll("#"+id+" tbody tr");
 for(var i=0;i<rows.length;i++){rows[i].style.display=rows[i].textContent.toLowerCase().indexOf(q)>=0?"":"none";}}
function sortTable(id,col){var t=document.getElementById(id);var b=t.tBodies[0];var rows=Array.prototype.slice.call(b.rows);
 var dir=t.getAttribute("data-sort")===col+"a"?-1:1;t.setAttribute("data-sort",col+(dir===1?"a":"d"));
 rows.sort(function(x,y){var a=x.cells[col].textContent.trim(),c=y.cells[col].textContent.trim();
  var na=parseFloat(a.replace(/,/g,"")),nc=parseFloat(c.replace(/,/g,""));
  if(!isNaN(na)&&!isNaN(nc)&&/^[\d.,\s-]+$/.test(a)&&/^[\d.,\s-]+$/.test(c)){return (na-nc)*dir;}
  return a.localeCompare(c)*dir;});for(var i=0;i<rows.length;i++){b.appendChild(rows[i]);}}
'@
    $vcls = 'pass'
    if ($VerdictStatus -eq 'FAIL') { $vcls = 'fail' } elseif ($VerdictStatus -eq 'WARN') { $vcls = 'warn' }

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">')
    $themeJs = @'
(function(){var d=document.documentElement,def="__DEF__";
function saved(){try{return localStorage.getItem("s2dTheme")||def}catch(e){return def}}
function apply(t){var m=t;if(t==="auto"){m=(window.matchMedia&&window.matchMedia("(prefers-color-scheme: dark)").matches)?"dark":"light"}
d.setAttribute("data-theme",t);d.setAttribute("data-mode",m);var b=document.getElementById("themeBtn");
if(b){b.textContent="Theme: "+t.charAt(0).toUpperCase()+t.slice(1)+(t==="auto"?" ("+m+")":"");}}
window.cycleTheme=function(){var o=["auto","light","dark"];var t=o[(o.indexOf(d.getAttribute("data-theme"))+1)%3];try{localStorage.setItem("s2dTheme",t)}catch(e){}apply(t)};
apply(saved());
try{window.matchMedia("(prefers-color-scheme: dark)").addEventListener("change",function(){if(d.getAttribute("data-theme")==="auto")apply("auto")})}catch(e){}
document.addEventListener("DOMContentLoaded",function(){apply(d.getAttribute("data-theme"))});})();
'@
    [void]$sb.Append('<title>' + (ConvertTo-HtmlText $Title) + '</title><style>' + $css + '</style>')
    [void]$sb.Append('<script>' + $themeJs.Replace('__DEF__', $Theme.ToLower()) + '</script></head><body>')
    [void]$sb.Append('<button id="themeBtn" class="themebtn" onclick="cycleTheme()" title="Switch between automatic (follows Windows), light and dark">Theme</button>')
    [void]$sb.Append('<header><h1>' + (ConvertTo-HtmlText $Title) + '</h1>')
    [void]$sb.Append('<div class="sub">Generated ' + (Get-Date).ToString('yyyy-MM-dd HH:mm') + ' by ' + (ConvertTo-HtmlText ($env:USERDOMAIN + '\' + $env:USERNAME)) + ' on ' + (ConvertTo-HtmlText $env:COMPUTERNAME) + '</div>')
    [void]$sb.Append('<div class="verdict ' + $vcls + '">' + (ConvertTo-HtmlText $Verdict) + '</div>')
    [void]$sb.Append('<div class="tiles">')
    foreach ($t in @(@('FAIL', $Fail, 'fail'), @('WARN', $Warn, 'warn'), @('INFO', $Info, 'info'), @('PASS', $Pass, 'pass'))) {
        [void]$sb.Append('<div class="tile ' + $t[2] + '" onclick="setStatus(''' + $t[0] + ''',this)"><div class="n">' + $t[1] + '</div><div class="l">' + $t[0] + '</div></div>')
    }
    [void]$sb.Append('</div></header><main>')

    # Key facts
    [void]$sb.Append('<h2>Overview</h2><div class="facts">')
    foreach ($f in @($Facts | Where-Object { $_.Item -notmatch '^(Verdict|Blocker|FAIL|WARN|INFO|PASS|Disclaimer)' })) {
        [void]$sb.Append('<div>' + (ConvertTo-HtmlText $f.Item) + '</div><div>' + (ConvertTo-HtmlText $f.Value) + '</div>')
    }
    [void]$sb.Append('</div>')

    # Diagrams
    if ($Diagrams -and @($Diagrams | Where-Object { $_ }).Count) {
        [void]$sb.Append('<h2>Diagrams</h2>')
        for ($di = 0; $di -lt $Diagrams.Count; $di++) {
            if (-not $Diagrams[$di]) { continue }
            [void]$sb.Append('<div class="diagram"><h3>' + (ConvertTo-HtmlText $DiagramTitles[$di]) + '</h3>' + $Diagrams[$di] + '</div>')
        }
    }

    # Export to the S2D Space Planner / Server Sizer
    if ($SizingJson) {
        [void]$sb.Append('<h2>Export to S2D Space Planner and Server Sizer</h2><div class="sizing">')
        [void]$sb.Append('<p>This cluster''s current drives, volumes, network and VM workload, in the format both tools import. Copy it, then paste it into <b>Import</b> in either tool: the <b>Space Planner</b> rebuilds today''s pool and volume layout so you can try changes against it; the <b>Server Sizer</b> takes the VM count and average vCPU, RAM and disk use, and its <b>Suggest upgrade</b> button compares upgrading in place with replacement builds, each with its upgrade path. Also saved next to this report as a <code>-sizing.json</code> file.</p>')
        [void]$sb.Append('<textarea id="sizingJson" readonly spellcheck="false">' + (ConvertTo-HtmlText $SizingJson) + '</textarea>')
        [void]$sb.Append('<div class="row"><button type="button" onclick="copySizing()">Copy export</button><a class="btn" href="' + $PlannerUrl + '" target="_blank" rel="noopener">Open S2D Space Planner</a><a class="btn" href="' + $SizerUrl + '" target="_blank" rel="noopener">Open S2D Server Sizer</a><span id="sizingMsg" class="muted"></span></div>')
        try {
            $sj = $SizingJson | ConvertFrom-Json
            $w = $sj.workload; $pl = $sj.plan
            $li = @(
                ('Planner: ' + $pl.nodes + ' nodes, ' + $pl.capCount + ' x ' + $pl.capTB + ' TB ' + $pl.media + ' capacity' + $(if ([int]$pl.cacheCount) { ' + ' + $pl.cacheCount + ' x ' + $pl.cacheTB + ' TB cache' } else { '' }) + ' per node, ' + @($pl.volumes).Count + ' volume(s), ' + $pl.storageTopo + ' storage, witness ' + $pl.witness + ', boot ' + $pl.boot),
                ('Sizer: ' + $w.vms + ' ' + $w.scope + ', average ' + $w.vcpu + ' vCPU / ' + $w.ram + ' GiB RAM / ' + $w.disk + ' GiB used disk' + $(if ($w.diskSource -ne 'vhdx') { ' (estimated)' } else { '' }) + '; running at ' + $w.currentRatio + ':1 vCPU to core today')
            ) + @($sj.notes)
            [void]$sb.Append('<ul>' + (($li | ForEach-Object { '<li>' + (ConvertTo-HtmlText ([string]$_)) + '</li>' }) -join '') + '</ul>')
        } catch { }
        [void]$sb.Append('</div>')
    }

    # Blockers
    $checks = @($Sheets['Checks'])
    $blockers = @($checks | Where-Object { $_.Status -eq 'FAIL' })
    if ($blockers.Count) {
        [void]$sb.Append('<h2>Blockers</h2><div class="blockers"><ol>')
        foreach ($b in $blockers) {
            [void]$sb.Append('<li><strong>[' + (ConvertTo-HtmlText $b.Node) + '] ' + (ConvertTo-HtmlText $b.Check) + '</strong> - ' + (ConvertTo-HtmlText $b.Detail))
            if ($b.Fix) { [void]$sb.Append('<br><span class="muted">Fix: ' + (ConvertTo-HtmlText $b.Fix) + '</span>') }
            [void]$sb.Append('</li>')
        }
        [void]$sb.Append('</ol></div>')
    }

    # Checks
    [void]$sb.Append('<h2>Checks</h2><div class="toolbar"><input type="search" id="q" placeholder="Filter checks..." oninput="applyFilter()"><span class="muted">Click a tile to filter by status, a column header to sort.</span></div>')
    [void]$sb.Append((ConvertTo-HtmlTable $checks 'checks'))

    # Everything else as collapsible sections
    [void]$sb.Append('<h2>Detail</h2>')
    $idx = 0
    foreach ($name in @($Sheets.Keys)) {
        if ($name -eq 'Summary' -or $name -eq 'Checks') { continue }
        $idx++
        $rows = @($Sheets[$name] | Where-Object { $null -ne $_ })
        $tid = 't' + $idx
        [void]$sb.Append('<details><summary>' + (ConvertTo-HtmlText $name) + '<span class="cnt">(' + $rows.Count + ')</span></summary><div class="inner">')
        if ($rows.Count -gt 8) { [void]$sb.Append('<div class="toolbar"><input type="search" placeholder="Filter..." oninput="filterTable(''' + $tid + ''',this.value)"></div>') }
        [void]$sb.Append((ConvertTo-HtmlTable $rows $tid))
        [void]$sb.Append('</div></details>')
    }

    [void]$sb.Append('<div class="disclaimer"><strong>Disclaimer.</strong> ' + (ConvertTo-HtmlText $Disclaimer) + '</div>')
    [void]$sb.Append('</main><footer>Test-S2DUpgradeReadiness.ps1 - read-only, advisory pre-flight check. Verify FAIL/WARN items before change approval.</footer>')
    [void]$sb.Append('<script>' + $js + '</script></body></html>')

    $enc = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($Path, $sb.ToString(), $enc)
}

# ===========================================================================
# MAIN
# ===========================================================================
$Disclaimer = 'This script is provided "AS IS" without warranty of any kind, express or implied. It is read-only and makes no changes, but its findings are advisory only: hardware support results come from a pattern list rather than live vendor data, and checks can miss issues or report false positives. Always verify against current Microsoft and hardware vendor documentation, take full verified backups and follow your change management process before upgrading. The author accepts no liability for any loss, damage or downtime arising from its use. Not affiliated with or endorsed by Microsoft, HPE, Dell, Lenovo or any other vendor.'
Write-Host ''
Write-Host 'S2D upgrade readiness check - read-only, advisory only, provided AS IS with no warranty.' -ForegroundColor DarkYellow
Write-Host 'Verify all findings against vendor documentation and take backups before any change.' -ForegroundColor DarkYellow
Write-Host ''
$started = Get-Date
if (-not $OutputPath) {
    $OutputPath = Join-Path (Get-Location).Path ('S2D-Upgrade-Readiness_' + $ClusterName + '_' + $started.ToString('yyyyMMdd-HHmm') + '.xlsx')
}

$CollectLog = New-Object System.Collections.Generic.List[object]
function Add-Log([string]$Target, [string]$Step, [string]$Result, [double]$Seconds, [string]$Message = '') {
    $CollectLog.Add([pscustomobject][ordered]@{ Target = $Target; Step = $Step; Status = $Result; Seconds = [math]::Round($Seconds, 1); Detail = $Message })
}

# Picks the collector's result object out of whatever the remote pipeline returned.
# Guards against stray objects leaking into the output.
function Select-CollectorResult([object[]]$Raw, [string]$MarkerProperty) {
    $hits = @($Raw | Where-Object { $_ -and $_.PSObject.Properties[$MarkerProperty] })
    if ($hits.Count -eq 0) {
        $seen = (@($Raw | Where-Object { $_ } | ForEach-Object { $_.GetType().Name + '(' + [string]$_.Name + ')' }) -join ', ')
        if (-not $seen) { $seen = 'nothing' }
        throw ('Collector returned unexpected output: ' + $seen)
    }
    return $hits[$hits.Count - 1]
}

Write-Step ('Collecting cluster data via ' + $ClusterName)
$cl = $null
$t0 = Get-Date
try {
    $raw = @(Invoke-Remote -ComputerName $ClusterName -ScriptBlock $ClusterCollector)
    $cl = Select-CollectorResult $raw 'FunctionalLevel'
    Add-Log $ClusterName 'Cluster / storage collector' 'PASS' ((Get-Date) - $t0).TotalSeconds ((@(Get-Arr $cl.Nodes).Count).ToString() + ' nodes, ' + (@(Get-Arr $cl.PhysicalDisks).Count).ToString() + ' disks, ' + (@(Get-Arr $cl.Csv).Count).ToString() + ' CSVs')
} catch {
    $cl = $null
    Add-Log $ClusterName 'Cluster / storage collector' 'FAIL' ((Get-Date) - $t0).TotalSeconds $_.Exception.Message
    Add-Result 'Connectivity' 'Cluster reachable' 'Cluster' 'FAIL' ('Could not query cluster via ' + $ClusterName + ': ' + $_.Exception.Message) 'Run on a cluster node as local admin, or check WinRM / FailoverClusters module.'
}

$nodeData = [ordered]@{}
$NodeList = @()
if ($cl) { $NodeList = @(Get-Arr $cl.Nodes | ForEach-Object { $_.Name } | Where-Object { $_ }) }
if ($NodeList.Count -eq 0) {
    # Fall back to the target computer so at least node-level data is collected
    $NodeList = @($ClusterName)
    Add-Log $ClusterName 'Node list' 'WARN' 0 'No cluster node list - collecting from the target computer only.'
}
foreach ($n in $NodeList) {
    Write-Step ('Collecting node data: ' + $n)
    $t0 = (Get-Date).ToUniversalTime()
    try {
        $raw = @(Invoke-Remote -ComputerName $n -ScriptBlock $NodeCollector)
        $d = Select-CollectorResult $raw 'Build'
        $t1 = (Get-Date).ToUniversalTime()
        $mid = $t0.AddTicks([long](($t1 - $t0).Ticks / 2))
        $d | Add-Member -NotePropertyName ClockOffsetSec -NotePropertyValue ([math]::Round(($d.UtcNow - $mid).TotalSeconds, 1)) -Force
        $nodeData[$n] = $d
        Add-Log $n 'Node collector' 'PASS' ($t1 - $t0).TotalSeconds ((@(Get-Arr $d.VMs).Count).ToString() + ' VMs, ' + (@(Get-Arr $d.Nics).Count).ToString() + ' NICs, ' + (@(Get-Arr $d.Events).Count).ToString() + ' recent errors')
    } catch {
        Add-Log $n 'Node collector' 'FAIL' ((Get-Date).ToUniversalTime() - $t0).TotalSeconds $_.Exception.Message
        Add-Result 'Connectivity' 'Node reachable (WinRM)' $n 'FAIL' $_.Exception.Message 'Check WinRM (Test-WSMan), firewall and admin rights on the node.'
    }
}

$Nodes = @($nodeData.Values)

# ---------------------------------------------------------------------------
# Analysis: cluster
# ---------------------------------------------------------------------------
if ($cl) {
    Write-Step 'Analysing cluster, quorum and storage'
    $nodeCount = @(Get-Arr $cl.Nodes).Count
    Add-Result 'Cluster' 'Cluster identity' 'Cluster' 'INFO' ('Cluster ' + $cl.Name + ', ' + $nodeCount + ' nodes, functional level ' + $cl.FunctionalLevel)

    foreach ($cn in $cl.Nodes) {
        if ($cn.State -eq 'Up') { Add-Result 'Cluster' 'Node state' $cn.Name 'PASS' 'Up' }
        elseif ($cn.State -eq 'Paused') { Add-Result 'Cluster' 'Node state' $cn.Name 'WARN' 'Paused' 'Resume-ClusterNode once you have confirmed why it is paused.' }
        else { Add-Result 'Cluster' 'Node state' $cn.Name 'FAIL' $cn.State 'Bring the node Up and healthy before starting.' }
    }

    $builds = @($cl.Nodes | ForEach-Object { [int]$_.Build } | Sort-Object -Unique)
    if ($builds.Count -gt 1) {
        Add-Result 'Cluster' 'Mixed OS mode' 'Cluster' 'FAIL' ('Nodes are on different builds: ' + ($builds -join ', ') + ' - a rolling upgrade is already in progress.') 'Finish the in-progress upgrade (or roll back) before starting a new one.'
    }

    # Upgrade path
    $curBuild = [int]$builds[0]
    $ci = [array]::IndexOf($BuildOrder, $curBuild)
    $ti = [array]::IndexOf($BuildOrder, $TargetBuild)
    $script:UpgradePath = ''
    if ($ci -lt 0) {
        $script:UpgradePath = 'Unknown current build ' + $curBuild
        Add-Result 'Upgrade path' 'Supported path' 'Cluster' 'FAIL' $script:UpgradePath 'Confirm OS version manually.'
    } elseif ($ci -ge $ti) {
        $script:UpgradePath = 'Already on ' + (Get-OsName $curBuild)
        Add-Result 'Upgrade path' 'Supported path' 'Cluster' 'INFO' $script:UpgradePath
    } else {
        $hops = @()
        for ($i = $ci + 1; $i -le $ti; $i++) { $hops += $BuildName[$BuildOrder[$i]] }
        $script:UpgradePath = $BuildName[$curBuild] + ' -> ' + ($hops -join ' -> ')
        $nextHop = $BuildName[$BuildOrder[$ci + 1]]
        if ($curBuild -lt 14393) {
            Add-Result 'Upgrade path' 'Supported path' 'Cluster' 'FAIL' ('2012 R2 has no S2D; path ' + $script:UpgradePath) 'Build a new cluster and migrate.'
        } elseif ($hops.Count -eq 1) {
            Add-Result 'Upgrade path' 'Supported path' 'Cluster' 'PASS' ('Single rolling-upgrade pass: ' + $script:UpgradePath)
        } else {
            $steps = @()
            $prev = $BuildName[$curBuild]
            $n = 0
            foreach ($h in $hops) {
                $n++
                $extra = ''
                if ($prev -eq '2016') { $extra = ' using the S2D-specific 2016 procedure (storage maintenance mode per node)' }
                $steps += ('Pass ' + $n + ': ' + $prev + ' -> ' + $h + $extra + ', all nodes, then Update-ClusterFunctionalLevel + Update-StoragePool')
                $prev = $h
            }
            Add-Result 'Upgrade path' 'Sequential upgrade required' 'Cluster' 'WARN' ('Do NOT upgrade straight to Windows Server ' + $TargetVersion + '. A cluster OS rolling upgrade only supports ONE version per pass; this cluster needs ' + $hops.Count + ' passes: ' + $script:UpgradePath + '. Mixed mode only allows two adjacent versions, so each pass must be completed on every node and finalised before the next starts. The first pass from here is to Windows Server ' + $nextHop + '.') (($steps -join ' | ') + ' | Re-run this check (-TargetVersion ' + $nextHop + ') before each pass. Each pass is a full maintenance cycle with mirror resync per node.' + $(if ($hops.Count -ge 3) { ' With 3 passes, building a new cluster and live-migrating VMs is usually quicker and lower risk.' } else { '' }))
        }
    }

    # Previous pass not finalised? (functional level / pool version behind the node OS)
    if ($ci -ge 0 -and $builds.Count -eq 1 -and $FunctionalLevelFor.ContainsKey($curBuild)) {
        $expected = $FunctionalLevelFor[$curBuild]
        $fl = 0; [void][int]::TryParse([string]$cl.FunctionalLevel, [ref]$fl)
        if ($fl -gt 0 -and $fl -lt $expected) {
            Add-Result 'Upgrade path' 'Previous upgrade finalised' 'Cluster' 'FAIL' ('All nodes run ' + (Get-OsName $curBuild) + ' but the cluster functional level is ' + $fl + ' (expected ' + $expected + '). The last rolling upgrade was never finished.') 'Run Update-ClusterFunctionalLevel (irreversible) and Update-StoragePool, confirm health, then start the next pass.'
        } elseif ($fl -gt 0) {
            Add-Result 'Upgrade path' 'Previous upgrade finalised' 'Cluster' 'PASS' ('Functional level ' + $fl + ' matches ' + (Get-OsName $curBuild))
        }
        foreach ($pl in @(Get-Arr $cl.Pools)) {
            $poolYear = 0; $osYear = 0
            if ([string]$pl.Version -match 'Windows Server (\d{4})') { $poolYear = [int]$Matches[1] }
            if ([string]$BuildName[$curBuild] -match '^(\d{4})$') { $osYear = [int]$Matches[1] }
            if ($poolYear -gt 0 -and $osYear -gt 0 -and $poolYear -lt $osYear) {
                Add-Result 'Upgrade path' 'Storage pool version' 'Cluster' 'WARN' ($pl.FriendlyName + ' is at version ' + $pl.Version + ' but nodes run ' + (Get-OsName $curBuild) + '.') 'Run Update-StoragePool after Update-ClusterFunctionalLevel to finish the previous pass.'
            }
        }
    }

    # Quorum / witness
    if (-not $cl.WitnessName) {
        if ($nodeCount -le 2) {
            Add-Result 'Quorum' 'Witness configured' 'Cluster' 'FAIL' ('No witness on a ' + $nodeCount + '-node cluster. One unplanned event while a node is down for upgrade takes the cluster and pool offline.') 'Set-ClusterQuorum -CloudWitness -AccountName <sa> -AccessKey <key>   (or -FileShareWitness \\host\share on a host NOT running on this cluster)'
        } else {
            Add-Result 'Quorum' 'Witness configured' 'Cluster' 'WARN' 'No witness configured.' 'Add a cloud or file share witness.'
        }
    } else {
        Add-Result 'Quorum' 'Witness configured' 'Cluster' 'PASS' ($cl.WitnessType + ' (' + $cl.WitnessName + ')')
        if ($cl.WitnessState -ne 'Online') {
            Add-Result 'Quorum' 'Witness online' 'Cluster' 'FAIL' ('Witness state: ' + $cl.WitnessState) 'Fix witness connectivity (cloud: outbound 443 to blob endpoint; FSW: share and NTFS permissions for the CNO).'
        } else {
            Add-Result 'Quorum' 'Witness online' 'Cluster' 'PASS' 'Online'
        }
        if ($cl.WitnessType -eq 'File Share Witness') {
            $fswHost = ''
            if ($cl.WitnessPath -match '^\\\\([^\\]+)') { $fswHost = Get-ShortName $Matches[1] }
            $vmNames = @($cl.VmGroups | ForEach-Object { Get-ShortName $_ })
            foreach ($nd in $Nodes) { $vmNames += @($nd.VMs | ForEach-Object { Get-ShortName $_.Name }) }
            if ($fswHost -and ($vmNames -contains $fswHost)) {
                Add-Result 'Quorum' 'Witness independent of cluster' 'Cluster' 'FAIL' ('File share witness host ' + $fswHost + ' is a VM on this cluster.') 'Move the witness to a cloud witness or a host outside this cluster.'
            }
            if ($TargetBuild -ge 26100) {
                Add-Result 'Quorum' 'FSW SMB signing (2025)' 'Cluster' 'WARN' ('Witness ' + $cl.WitnessPath + '. Server 2025 requires SMB signing by default; older NAS/router shares can drop offline after the upgrade.') 'Confirm the share host supports SMB3 with signing, or switch to a cloud witness.'
            }
        }
    }
    foreach ($cn in $cl.Nodes) {
        if ($cl.WitnessName -and $cn.DynamicWeight -eq 0 -and $cn.State -eq 'Up') {
            Add-Result 'Quorum' 'Node vote' $cn.Name 'WARN' 'DynamicWeight 0 on an Up node with a witness present.' 'Check (Get-ClusterNode).NodeWeight - node vote may have been removed manually.'
        }
    }

    if ($cl.CauPresent) {
        Add-Result 'Cluster' 'Cluster-Aware Updating' 'Cluster' 'WARN' 'CAU self-updating role present.' 'Disable the CAU self-updating schedule for the upgrade window (Disable-CauClusterRole) and re-enable after.'
    }

    foreach ($g in @(Get-Arr $cl.BadGroups)) {
        Add-Result 'Cluster' 'Cluster group state' 'Cluster' 'WARN' ($g.Name + ' (' + $g.Type + ') is ' + $g.State + ' on ' + $g.Owner) 'Resolve failed/partial groups before starting.'
    }

    foreach ($net in @(Get-Arr $cl.Networks)) {
        if ($net.State -ne 'Up') {
            if ($net.Role -eq 'None') {
                Add-Result 'Network' 'Cluster network state' 'Cluster' 'WARN' ($net.Name + ' (' + $net.Address + ', role None - not used by the cluster) is ' + $net.State) 'Unused network: unplug/disable the adapter or remove its IP so validation and the upgrade are clean.'
            } else {
                Add-Result 'Network' 'Cluster network state' 'Cluster' 'FAIL' ($net.Name + ' (' + $net.Address + ', role ' + $net.Role + ') is ' + $net.State) 'Fix the network before draining any node.'
            }
        }
    }
    if (@($cl.Networks | Where-Object State -ne 'Up').Count -eq 0 -and @(Get-Arr $cl.Networks).Count -gt 0) {
        Add-Result 'Network' 'Cluster network state' 'Cluster' 'PASS' (@(Get-Arr $cl.Networks).Count.ToString() + ' cluster networks Up')
    }

    foreach ($csv in @(Get-Arr $cl.Csv)) {
        if ($csv.State -ne 'Online') { Add-Result 'Storage' 'CSV state' 'Cluster' 'FAIL' ($csv.Name + ' is ' + $csv.State) 'Bring CSV online and investigate before upgrading.' }
    }
    $csvSeen = @{}
    foreach ($cs in @(Get-Arr $cl.CsvState)) {
        $csKey = $cs.Name + '|' + $cs.StateInfo + '|' + $cs.FsReason
        if ($csvSeen.ContainsKey($csKey)) { continue }
        $csvSeen[$csKey] = $true
        if ($cs.StateInfo -and $cs.StateInfo -ne 'Direct' -and $cs.FsReason -match 'ReFs' -and $cs.BlockReason -match 'NotBlockRedirected') {
            Add-Result 'Storage' 'CSV redirected I/O' $cs.Node 'INFO' ($cs.Name + ': FileSystemRedirected because the volume is ReFS (expected on S2D, block I/O is direct).')
        } elseif ($cs.StateInfo -and $cs.StateInfo -ne 'Direct') {
            Add-Result 'Storage' 'CSV redirected I/O' $cs.Node 'WARN' ($cs.Name + ': ' + $cs.StateInfo + ' (FS: ' + $cs.FsReason + ', Block: ' + $cs.BlockReason + ')') 'Investigate redirected access (filter drivers, BitLocker on CSV, ReFS is FileSystemRedirected by design - informational if ReFS).'
        }
    }

    # S2D
    $s2dOn = ($cl.S2DEnabled -eq '1' -or $cl.S2DEnabled -eq 'True')
    if (-not $s2dOn) {
        Add-Result 'Storage' 'S2D enabled' 'Cluster' 'INFO' 'Storage Spaces Direct is not enabled - S2D storage checks limited.'
    } else {
        if ($cl.S2D) { Add-Result 'Storage' 'S2D cache' 'Cluster' 'INFO' ('State ' + $cl.S2D.State + ', cache ' + $cl.S2D.CacheState + ', SSD mode ' + $cl.S2D.CacheModeSSD + ', HDD mode ' + $cl.S2D.CacheModeHDD) }

        # Cache tier layout: cache (Journal) drives vs capacity drives per node
        $pdAll = @(Get-Arr $cl.PhysicalDisks | Where-Object { $_.Usage -ne 'Retired' -and -not $_.CanPool })
        $capAll = @($pdAll | Where-Object { $_.Usage -ne 'Journal' })
        $isHybrid = @($capAll | Where-Object { $_.MediaType -eq 'HDD' }).Count -gt 0
        $hasCache = @($pdAll | Where-Object { $_.Usage -eq 'Journal' }).Count -gt 0
        if (-not $hasCache) {
            Add-Result 'Storage' 'S2D cache tier' 'Cluster' 'INFO' 'No cache drives bound (single media type). All reads and writes go straight to the capacity drives - cache hit/miss does not apply.'
        } else {
            Add-Result 'Storage' 'S2D cache tier' 'Cluster' 'INFO' $(if ($isHybrid) { 'Hybrid (flash cache in front of HDD): cache serves reads and writes, so read misses land on HDD.' } else { 'All-flash: cache serves writes only by default; reads go to capacity flash, so read misses are cheap.' })
            foreach ($g in @($pdAll | Group-Object Node)) {
                $cc = @($g.Group | Where-Object { $_.Usage -eq 'Journal' }).Count
                $kc = @($g.Group | Where-Object { $_.Usage -ne 'Journal' }).Count
                if ($cc -eq 0) {
                    Add-Result 'Storage' 'Cache binding ratio' $g.Name 'FAIL' ('No cache drives on this node, ' + $kc + ' capacity drives.') 'Every node needs the same cache drive count. Check for a failed or retired cache drive (Get-PhysicalDisk | Where Usage -eq Journal).'
                } elseif ($kc % $cc -ne 0) {
                    Add-Result 'Storage' 'Cache binding ratio' $g.Name 'WARN' ($cc.ToString() + ' cache : ' + $kc + ' capacity drives - capacity is not a multiple of cache, so bindings are uneven and some cache drives carry more load.') 'Make the capacity drive count a whole multiple of the cache drive count on every node.'
                } else {
                    Add-Result 'Storage' 'Cache binding ratio' $g.Name 'PASS' ($cc.ToString() + ' cache : ' + $kc + ' capacity drives (' + ($kc / $cc) + ' per cache drive).')
                }
            }
            # Hit ratio from the 5-second node samples
            foreach ($nd in $Nodes) {
                if (-not $nd.CacheCounters) { continue }
                $tot = [double]$nd.CacheHitReadsSec + [double]$nd.CacheMissReadsSec
                $txt = 'Cache hit reads ' + $nd.CacheHitReadsSec + '/s, miss reads ' + $nd.CacheMissReadsSec + '/s (5 s sample)'
                if ($tot -lt 20) { Add-Result 'Storage' 'Cache hit ratio' $nd.ComputerName 'INFO' ($txt + ' - too little read load to judge.') 'Re-run during a busy period, or use Get-ClusterPerformanceHistory for trends.'; continue }
                $pct = [math]::Round(100 * [double]$nd.CacheHitReadsSec / $tot, 0)
                $txt += ' = ' + $pct + '% hit'
                if ($isHybrid -and $pct -lt 80) {
                    Add-Result 'Storage' 'Cache hit ratio' $nd.ComputerName 'WARN' ($txt + '. Misses are HDD reads.') 'Working set likely exceeds the cache: add/upsize cache drives (rule of thumb ~10% of capacity), raise the CSV block cache, or move hot VMs to faster storage. Confirm with a longer sample first.'
                } else {
                    Add-Result 'Storage' 'Cache hit ratio' $nd.ComputerName $(if ($isHybrid) { 'PASS' } else { 'INFO' }) ($txt + $(if (-not $isHybrid) { ' (all-flash: misses read from capacity flash).' } else { '' }))
                }
            }
        }

        # CSV in-memory read cache
        if ($null -ne $cl.CsvBlockCacheMB) {
            if ([int]$cl.CsvBlockCacheMB -eq 0) {
                Add-Result 'Storage' 'CSV block cache' 'Cluster' $(if ($isHybrid) { 'WARN' } else { 'INFO' }) 'CSV in-memory read cache is disabled (BlockCacheSize = 0).' '(Get-Cluster).BlockCacheSize = 1024  # MB of host RAM per node; size to spare memory.'
            } else {
                Add-Result 'Storage' 'CSV block cache' 'Cluster' 'PASS' ('CSV in-memory read cache ' + $cl.CsvBlockCacheMB + ' MB per node.')
            }
        }

        # Mirror-accelerated parity volumes
        foreach ($v in @(Get-Arr $cl.VirtualDisks)) {
            $k = Get-VolKind $v
            if ($k -notin 'map', 'nestedmap') { continue }
            $kn = $(if ($k -eq 'nestedmap') { 'Nested mirror-accelerated parity' } else { 'Mirror-accelerated parity' })
            Add-Result 'Storage' 'Mirror-accelerated parity' 'Cluster' 'INFO' ($v.FriendlyName + ': ' + $kn + ' (' + $v.Tiers + ').') 'Fine for backup/archive and sequential data. For VM, VDI or RDS workloads prefer mirror (or nested mirror on 2 nodes): data rotated into the parity tier is slower to read and rewrite. Keep the mirror tier larger than the active working set.'
        }

        foreach ($p in @(Get-Arr $cl.Pools)) {
            if ($p.HealthStatus -eq 'Healthy' -and $p.OperationalStatus -eq 'OK' -and -not $p.IsReadOnly) {
                Add-Result 'Storage' 'Pool health' 'Cluster' 'PASS' ($p.FriendlyName + ' Healthy, version ' + $p.Version)
            } else {
                Add-Result 'Storage' 'Pool health' 'Cluster' 'FAIL' ($p.FriendlyName + ': ' + $p.HealthStatus + ' / ' + $p.OperationalStatus + ' / ReadOnly=' + $p.IsReadOnly) 'Get-StoragePool | Get-StorageHealthReport; resolve before upgrading.'
            }
            # Reserve capacity: one capacity drive per server, up to 4
            $cap = @($cl.PhysicalDisks | Where-Object { $_.Usage -ne 'Journal' -and $_.Usage -ne 'Retired' })
            if ($cap.Count -gt 0 -and $p.Size -gt 0) {
                $largest = ($cap | Measure-Object -Property Size -Maximum).Maximum
                $reserveNeeded = [double]$largest * [math]::Min($nodeCount, 4)
                $free = [double]$p.Size - [double]$p.AllocatedSize
                $msg = ('Unallocated {0:N0} GB, recommended reserve {1:N0} GB ({2} x largest capacity drive)' -f ($free / 1GB), ($reserveNeeded / 1GB), [math]::Min($nodeCount, 4))
                if ($free -ge $reserveNeeded) { Add-Result 'Storage' 'Pool reserve capacity' 'Cluster' 'PASS' $msg }
                else { Add-Result 'Storage' 'Pool reserve capacity' 'Cluster' 'WARN' $msg 'Without reserve, in-place repair after a drive failure during the upgrade cannot complete. Free or add capacity.' }
            }
        }

        foreach ($v in @(Get-Arr $cl.VirtualDisks)) {
            if ($v.HealthStatus -eq 'Healthy' -and $v.OperationalStatus -eq 'OK') {
                Add-Result 'Storage' 'Virtual disk health' 'Cluster' 'PASS' ($v.FriendlyName + ' (' + $v.Resiliency + ', ' + $v.Copies + ' copies)')
            } else {
                Add-Result 'Storage' 'Virtual disk health' 'Cluster' 'FAIL' ($v.FriendlyName + ': ' + $v.HealthStatus + ' / ' + $v.OperationalStatus) 'Wait for/resolve repair (Get-StorageJob, Repair-VirtualDisk) before draining any node.'
            }
        }

        # Over-provisioned fixed volumes holding pool capacity hostage
        $plx = @(Get-Arr $cl.Pools)
        if ($plx.Count -and [double]$plx[0].Size -gt 0) {
            $pSize = [double]$plx[0].Size; $pFree = $pSize - [double]$plx[0].AllocatedSize
            $capd = @(Get-Arr $cl.PhysicalDisks | Where-Object { $_.Usage -ne 'Journal' -and $_.Usage -ne 'Retired' })
            $resv = 0.0; if ($capd.Count) { $resv = [double]($capd | Measure-Object -Property Size -Maximum).Maximum * [math]::Min($nodeCount, 4) }
            $tight = ($pFree -lt $resv) -or (($pSize - $pFree) / $pSize -ge 0.7)
            foreach ($v in @(Get-Arr $cl.VirtualDisks | Where-Object { $_.Provisioning -eq 'Fixed' })) {
                $csvx = @(Get-Arr $cl.Csv | Where-Object { $_.Name -match [regex]::Escape($v.FriendlyName) -and $_.Size -gt 0 })
                if ($csvx.Count -eq 0) { continue }
                $usedGB = ([double]$csvx[0].Size - [double]$csvx[0].Free) / 1GB
                $freePct = 100 * [double]$csvx[0].Free / [double]$csvx[0].Size
                if ($freePct -ge 60 -and $tight) {
                    $fp = [double]$v.Footprint / 1TB
                    Add-Result 'Storage' 'Over-provisioned volume' 'Cluster' 'WARN' ($v.FriendlyName + ' is fixed at ' + [math]::Round($v.Size / 1GB, 0) + ' GB but holds about ' + [math]::Round($usedGB, 0) + ' GB (' + [math]::Round($freePct, 0) + '% free), yet consumes ' + [math]::Round($fp, 2) + ' TB of pool. This is what is eating the pool reserve.') 'ReFS cannot shrink: create a right-sized volume (small first if the pool is tight), Move-VMStorage each VM, delete the old volume, then extend the new one. Consider nested resiliency for the new volume on 2-node clusters if capacity allows. Take verified backups first.'
                }
            }
        }

        # Redundancy during node maintenance (one consolidated row)
        $vdAll = @(Get-Arr $cl.VirtualDisks)
        $twoWay = @($vdAll | Where-Object { $_.FriendlyName -ne 'ClusterPerformanceHistory' -and (Get-VolKind $_) -eq 'mirror2' } | ForEach-Object { $_.FriendlyName })
        $nested = @($vdAll | Where-Object { $_.FriendlyName -ne 'ClusterPerformanceHistory' -and ((Get-VolKind $_) -in 'nested2', 'nestedmap' -or ([int]$_.Redundancy -ge 3 -and $nodeCount -eq 2)) } | ForEach-Object { $_.FriendlyName })
        if ($nodeCount -eq 2 -and $twoWay.Count) {
            $upFix = 'Upgrade one node at a time. After the first node rejoins, wait until Get-StorageJob returns nothing and Get-VirtualDisk shows every volume Healthy/OK BEFORE draining the second node. Have verified backups for the window.'
            if ($curBuild -ge 17763) { $upFix += ' Longer term on 2019+: nested resiliency (nested two-way mirror) keeps a second copy on the surviving node, so one node down plus one drive failure no longer loses data - but usable capacity drops from 50% to 25% of raw (4 copies), so it needs a pool with plenty of headroom.' }
            Add-Result 'Storage' 'Redundancy while a node is down' 'Cluster' 'INFO' ('Two-way mirror volumes (' + ($twoWay -join ', ') + '): while one node is down for upgrade there is ONE copy of the data. A drive failure on the surviving node in that window takes those volumes offline.') $upFix
        }
        if ($nodeCount -eq 2 -and $nested.Count) {
            Add-Result 'Storage' 'Redundancy while a node is down' 'Cluster' 'PASS' ('Nested resiliency volumes (' + ($nested -join ', ') + ') keep a second copy on the surviving node during maintenance (survive one node down plus a drive failure).' + $(if (@($vdAll | Where-Object { $_.FriendlyName -eq 'ClusterPerformanceHistory' }).Count) { ' ClusterPerformanceHistory stays two-way (cluster-managed, performance data only).' } else { '' }))
        }

        if (@(Get-Arr $cl.StorageJobs).Count -gt 0) {
            Add-Result 'Storage' 'Running storage jobs' 'Cluster' 'FAIL' ((@(Get-Arr $cl.StorageJobs) | ForEach-Object { $_.Name + ' ' + $_.JobState + ' ' + $_.PercentComplete + '%' }) -join '; ') 'Wait for all storage jobs to complete.'
        } else {
            Add-Result 'Storage' 'Running storage jobs' 'Cluster' 'PASS' 'None'
        }

        foreach ($fd in @(Get-Arr $cl.FaultDomains)) {
            if ($fd.OperationalStatus -match 'Maintenance') {
                Add-Result 'Storage' 'Storage maintenance mode' (Get-ShortName $fd.Name) 'WARN' ('Fault domain is ' + $fd.OperationalStatus) 'Disable-StorageMaintenanceMode if left over from previous work.'
            }
        }

        $badDisks = @($cl.PhysicalDisks | Where-Object { $_.HealthStatus -ne 'Healthy' -or $_.OperationalStatus -ne 'OK' })
        foreach ($bd in $badDisks) {
            $st = 'FAIL'
            if ($bd.OperationalStatus -match 'Maintenance') { $st = 'WARN' }
            Add-Result 'Storage' 'Physical disk health' $bd.Node $st ($bd.FriendlyName + ' SN ' + $bd.SerialNumber + ': ' + $bd.HealthStatus + ' / ' + $bd.OperationalStatus + ' / ' + $bd.Usage) 'Replace or retire failed disks and let repair finish before upgrading.'
        }
        foreach ($rd in @($cl.PhysicalDisks | Where-Object { $_.Usage -eq 'Retired' })) {
            Add-Result 'Storage' 'Retired disk present' $rd.Node 'WARN' ($rd.FriendlyName + ' SN ' + $rd.SerialNumber) 'Remove retired disks from the pool (Remove-PhysicalDisk) after repair completes.'
        }
        if ($badDisks.Count -eq 0 -and @(Get-Arr $cl.PhysicalDisks).Count -gt 0) {
            Add-Result 'Storage' 'Physical disk health' 'Cluster' 'PASS' (@(Get-Arr $cl.PhysicalDisks).Count.ToString() + ' disks Healthy/OK')
        }
        $perNode = @($cl.PhysicalDisks | Group-Object Node)
        if ($perNode.Count -gt 1) {
            $counts = @($perNode | ForEach-Object { $_.Count } | Sort-Object -Unique)
            if ($counts.Count -gt 1) {
                Add-Result 'Storage' 'Disk symmetry' 'Cluster' 'WARN' (($perNode | ForEach-Object { $_.Name + '=' + $_.Count }) -join ', ') 'S2D expects the same number and type of drives in every server.'
            }
            $models = @{}
            foreach ($g in $perNode) { $models[$g.Name] = ((@($g.Group | ForEach-Object { $_.Usage + ':' + $_.Model }) | Sort-Object) -join ', ') }
            if (@($models.Values | Sort-Object -Unique).Count -gt 1) {
                Add-Result 'Storage' 'Drive model symmetry' 'Cluster' 'WARN' ((@($models.Keys | Sort-Object) | ForEach-Object { $_ + ' = ' + $models[$_] }) -join ' | ') 'Mixed drive models across nodes (often replacement parts). Supported if same type/size class, but match cache drive endurance and firmware.'
            }
        }
    }

    # Mirror / resiliency layout and volume format
    if ($s2dOn) {
        $poolSize = 0.0; $pl = @(Get-Arr $cl.Pools); if ($pl.Count) { $poolSize = [double]$pl[0].Size }
        $potential = 0.0
        foreach ($v in @(Get-Arr $cl.VirtualDisks)) {
            $layout = $v.Resiliency + ', ' + $v.Copies + ' data copies, tolerates ' + $v.Redundancy + ' failure(s), fault domain ' + $v.FaultDomain + ', ' + $v.Columns + ' columns, ' + $v.Provisioning
            if ($v.Resiliency -eq 'Simple' -or [int]$v.Redundancy -eq 0) {
                Add-Result 'Storage' 'Volume resiliency' 'Cluster' 'FAIL' ($v.FriendlyName + ': ' + $layout + ' - NO redundancy.') 'Data on this volume is lost/offline if any drive or node fails. Migrate data to a mirrored volume before any node maintenance.'
            } elseif ($nodeCount -gt 1 -and $v.FaultDomain -and $v.FaultDomain -ne 'StorageScaleUnit') {
                Add-Result 'Storage' 'Volume resiliency' 'Cluster' 'FAIL' ($v.FriendlyName + ': ' + $layout + ' - copies are not guaranteed to be on different nodes.') ('Fault domain must be StorageScaleUnit; with ' + $v.FaultDomain + ' both copies can sit on one node and the volume goes offline when that node is drained. Recreate the volume (New-Volume) and migrate.')
            } else {
                Add-Result 'Storage' 'Volume resiliency' 'Cluster' 'PASS' ($v.FriendlyName + ': ' + $layout)
            }
            $potential += Get-VolPotentialBytes $v
        }
        if ($poolSize -gt 0 -and $potential -gt $poolSize) {
            Add-Result 'Storage' 'Pool overcommit (thin)' 'Cluster' 'WARN' ('Volumes could grow to ' + [math]::Round($potential / 1TB, 1) + ' TB of footprint on a ' + [math]::Round($poolSize / 1TB, 1) + ' TB pool.') 'Thin volumes are overcommitted; monitor pool free space closely during maintenance (repairs need headroom).'
        }
        foreach ($vi in @(Get-Arr $cl.VolumeInfo)) {
            if (-not $vi.FileSystem) { continue }
            $txt = $vi.VirtualDisk + ': ' + $vi.FileSystem + ', ' + ([int]$vi.AllocationUnit / 1024) + ' KB clusters, label ''' + $vi.FsLabel + ''''
            if ($vi.FileSystem -match 'ReFS') { Add-Result 'Storage' 'Volume format' 'Cluster' 'PASS' $txt }
            else { Add-Result 'Storage' 'Volume format' 'Cluster' 'INFO' ($txt + ' - ReFS is recommended for S2D VM volumes.') 'Not an upgrade blocker. For new volumes use ReFS (accelerated VHDX operations, mirror-accelerated parity).' }
            if ($vi.VolHealth -and $vi.VolHealth -ne 'Healthy') {
                Add-Result 'Storage' 'File system health' 'Cluster' 'WARN' ($vi.VirtualDisk + ' volume health ' + $vi.VolHealth) 'Run Repair-Volume -Scan / check event logs before upgrading.'
            }
        }
        $ps = @{}; foreach ($x in @(Get-Arr $cl.PoolSettings)) { $ps[$x.Setting] = $x.Value }
        if ($ps.ContainsKey('RetireMissingPhysicalDisks')) {
            if ($ps['RetireMissingPhysicalDisks'] -eq 'Always') {
                Add-Result 'Storage' 'Pool RetireMissingPhysicalDisks' 'Cluster' 'FAIL' 'Set to Always - drives of a node that is down for upgrade will be retired and rebuilt.' 'Set-StoragePool -FriendlyName <pool> -RetireMissingPhysicalDisks Auto'
            } else { Add-Result 'Storage' 'Pool RetireMissingPhysicalDisks' 'Cluster' 'PASS' $ps['RetireMissingPhysicalDisks'] }
        }
        if ($ps.ContainsKey('FaultDomainAwarenessDefault') -and $nodeCount -gt 1 -and $ps['FaultDomainAwarenessDefault'] -ne 'StorageScaleUnit') {
            Add-Result 'Storage' 'Pool default fault domain' 'Cluster' 'WARN' ('Pool default is ' + $ps['FaultDomainAwarenessDefault']) 'New volumes would not be node-resilient. Set-StoragePool -FaultDomainAwarenessDefault StorageScaleUnit'
        }
    }

    # Network roles / functions
    $nfAll = @(Get-NetworkFunctions $cl $nodeData)
    foreach ($x in $nfAll) {
        Add-Result 'Network' 'Network function' 'Cluster' 'INFO' ($x.Name + ' (' + $x.Net.Address + '/' + (Get-PrefixLength $x.Net.Mask) + ', role ' + $x.Net.Role + '): ' + ($x.Functions -join ', '))
    }
    $live = @($nfAll | Where-Object { $_.Functions -match 'LIVE MIGRATION' -and $_.Net.State -eq 'Up' })
    if (@($nfAll | Where-Object { $_.Net.Role -ne 'None' }).Count -and $live.Count -eq 0) {
        Add-Result 'Network' 'Live migration networks' 'Cluster' 'FAIL' 'No cluster network is available for live migration (all excluded or down).' 'Failover Cluster Manager > Networks > Live Migration Settings: tick at least one fast, dedicated network.'
    }
    $dedicated = @($nfAll | Where-Object { $_.Net.Role -eq 'Cluster' -and $_.Net.State -eq 'Up' })
    $first = @($nfAll | Where-Object { $_.Functions -contains 'LIVE MIGRATION #1' })
    if ($dedicated.Count -and $first.Count -and $first[0].Net.Role -eq 'ClusterAndClient') {
        Add-Result 'Network' 'Live migration preference' 'Cluster' 'WARN' ('Live migration prefers ' + $first[0].Name + ' (management/client) although cluster-only networks exist: ' + (($dedicated | ForEach-Object { $_.Name }) -join ', ') + '.') 'Move the dedicated cluster/storage networks to the top of the live migration order so draining a node does not saturate management.'
    }
    foreach ($x in @($nfAll | Where-Object { $_.Functions -contains 'SMB / S2D' -and $_.Net.Role -eq 'ClusterAndClient' })) {
        Add-Result 'Network' 'Storage traffic on management network' 'Cluster' 'WARN' ('SMB/S2D connections were seen on ' + $x.Name + ' (management/client).') 'Constrain SMB to the storage networks (New-SmbMultichannelConstraint) or set the management network role so S2D/CSV traffic stays on dedicated links.'
    }

    # Health Service faults
    $faults = @(Get-Arr $cl.HealthFaults)
    foreach ($f in $faults) {
        $st = 'WARN'
        if ($f.Severity -match 'Critical|Major|Fatal') { $st = 'FAIL' }
        Add-Result 'Storage' 'Storage Health Service fault' 'Cluster' $st ($f.FaultType + ' on ' + $f.Object + ' ' + $f.Location + ': ' + $f.Reason) $f.Action
    }
    if ($faults.Count -eq 0 -and $s2dOn) { Add-Result 'Storage' 'Storage Health Service faults' 'Cluster' 'PASS' 'No active faults (Get-HealthFault)' }

    # CSV capacity
    foreach ($csv in @(Get-Arr $cl.Csv)) {
        if ($csv.Size -gt 0) {
            $pct = [math]::Round(100 * [double]$csv.Free / [double]$csv.Size, 1)
            $msg = ('{0}: {1:N0} GB free of {2:N0} GB ({3}%), {4}' -f $csv.Name, ($csv.Free / 1GB), ($csv.Size / 1GB), $pct, $csv.FileSystem)
            if ($pct -lt 10) { Add-Result 'Storage' 'CSV free space' 'Cluster' 'WARN' $msg 'Keep >10-20% free on CSVs; VM checkpoints/AVHDX growth during maintenance can fill a volume.' }
            else { Add-Result 'Storage' 'CSV free space' 'Cluster' 'PASS' $msg }
        }
    }

    # Cluster network interfaces
    foreach ($ni in @(Get-Arr $cl.NetInterfaces)) {
        if ($ni.State -ne 'Up') {
            $roleNone = @(Get-Arr $cl.Networks | Where-Object { $_.Name -eq $ni.Network -and $_.Role -eq 'None' }).Count -gt 0
            Add-Result 'Network' 'Cluster network interface' $ni.Node $(if ($roleNone) { 'WARN' } else { 'FAIL' }) ($ni.Name + ' (' + $ni.Adapter + ', ' + $ni.Address + ') on ' + $ni.Network + ' is ' + $ni.State) 'Fix the interface before draining the other node.'
        }
    }
    if ($cl.MigrationExcludeNetworks) {
        Add-Result 'Hyper-V' 'Live migration network exclusions' 'Cluster' 'INFO' ('Excluded from live migration: ' + $cl.MigrationExcludeNetworks)
    }

    # DCs hosted on the cluster (remote lookup can fail on Kerberos double-hop; retry locally)
    if (@(Get-Arr $cl.DomainControllers).Count -eq 0) {
        try { $cl.DomainControllers = @([System.DirectoryServices.ActiveDirectory.Domain]::GetComputerDomain().DomainControllers | ForEach-Object { $_.Name }) } catch { }
    }
    if (@(Get-Arr $cl.DomainControllers).Count -eq 0) {
        try {
            $nl = @(nltest.exe /dclist: 2>$null | Where-Object { $_ -match '^\s+(\S+\.\S+)' } | ForEach-Object { $Matches[1] })
            if ($nl.Count) { $cl.DomainControllers = $nl }
        } catch { }
    }
    if (@(Get-Arr $cl.DomainControllers).Count -eq 0) {
        Add-Result 'Dependencies' 'Domain controllers' 'Cluster' 'WARN' 'Could not enumerate domain controllers.' 'Check manually that at least one DC runs outside this cluster.'
    }
    if (@(Get-Arr $cl.DomainControllers).Count -gt 0) {
        $vmNames = @($cl.VmGroups | ForEach-Object { Get-ShortName $_ })
        foreach ($nd in $Nodes) { $vmNames += @($nd.VMs | ForEach-Object { Get-ShortName $_.Name }) }
        $dcs = @($cl.DomainControllers | ForEach-Object { Get-ShortName $_ })
        $onCluster = @($dcs | Where-Object { $vmNames -contains $_ })
        if ($onCluster.Count -eq $dcs.Count) {
            $where = @()
            foreach ($dc in $dcs) {
                $hit = $null
                foreach ($nd in $Nodes) { foreach ($vm in @(Get-Arr $nd.VMs)) { if ((Get-ShortName $vm.Name) -eq $dc) { $hit = @($nd.ComputerName, $vm.IsClustered) } } }
                if ($hit) { $where += ($dc + $(if ($hit[1]) { ' (clustered, currently on ' + $hit[0] + ')' } else { ' (local to ' + $hit[0] + ', not clustered)' })) } else { $where += $dc }
            }
            $independent = @($where | Where-Object { $_ -match 'not clustered' })
            if ($independent.Count) {
                Add-Result 'Dependencies' 'Domain controllers' 'Cluster' 'WARN' ('DC placement: ' + ($where -join '; ') + '. One DC is independent of the cluster service, but every DC still runs on these two hosts'' hardware - while one node is down for upgrade, the domain depends on the DC on the other node.') 'Before each node reboot, verify the DC on the OTHER node is healthy. Longer term, add a DC on separate hardware or in Azure.'
            } else {
                Add-Result 'Dependencies' 'Domain controllers' 'Cluster' 'FAIL' ('Every DC is a clustered VM on this cluster: ' + ($where -join '; ') + '. A cold start of the cluster has no DC to authenticate against.') 'Keep at least one DC outside the cluster (separate hardware, Azure, or at minimum non-clustered on node-local storage).'
            }
        } elseif ($onCluster.Count -gt 0) {
            Add-Result 'Dependencies' 'Domain controllers' 'Cluster' 'PASS' ('DCs on cluster: ' + ($onCluster -join ', ') + '; off cluster: ' + (@($dcs | Where-Object { $onCluster -notcontains $_ }) -join ', '))
        } else {
            Add-Result 'Dependencies' 'Domain controllers' 'Cluster' 'PASS' ('No DCs hosted on this cluster (' + ($dcs -join ', ') + ')')
        }
    }

    if ($cl.SkipMigrationDestinationCheck -eq 1) {
        Add-Result 'Hyper-V' 'SkipMigrationDestinationCheck' 'Cluster' 'INFO' 'Set to 1 (SET/SDN workaround active).' 'Set back to 0 after Update-ClusterFunctionalLevel.'
    }
}

# ---------------------------------------------------------------------------
# Analysis: per node
# ---------------------------------------------------------------------------
Write-Step 'Analysing nodes'
foreach ($n in $nodeData.Keys) {
    $d = $nodeData[$n]

    # OS
    $osText = $d.OSCaption + ' build ' + $d.Build + '.' + $d.UBR + ' (' + $d.InstallationType + ', ' + $d.InstallLanguage + ')'
    Add-Result 'OS' 'Current OS' $n 'INFO' $osText
    $curId = $(if ($BuildName.ContainsKey([int]$d.Build)) { ([string]$BuildName[[int]$d.Build]).Replace(' ', '') } else { '' })
    if ($curId -and $OsLife.ContainsKey($curId)) {
        $L = $OsLife[$curId]; $now = Get-Date
        if ($L.ExtendedEnd -and $now -gt $L.ExtendedEnd) {
            Add-Result 'OS' 'OS lifecycle' $n 'FAIL' ($L.Name + ' has been out of support since ' + $L.ExtendedEnd.ToString('dd/MM/yyyy') + ': no security updates.') 'Upgrade or replace as a priority.'
        } elseif ($L.ExtendedEnd -and $L.ExtendedEnd -lt $now.AddMonths(18)) {
            Add-Result 'OS' 'OS lifecycle' $n 'WARN' ($L.Name + ' security updates end ' + $L.ExtendedEnd.ToString('dd/MM/yyyy') + ' (under 18 months).') 'Plan the upgrade or replacement now.'
        } elseif ($L.MainstreamEnd -and $now -gt $L.MainstreamEnd) {
            Add-Result 'OS' 'OS lifecycle' $n 'INFO' ($L.Name + ': mainstream support ended ' + $L.MainstreamEnd.ToString('dd/MM/yyyy') + '; security updates until ' + $L.ExtendedEnd.ToString('dd/MM/yyyy') + '.')
        } else {
            Add-Result 'OS' 'OS lifecycle' $n 'PASS' ($L.Name + ' in mainstream support until ' + $L.MainstreamEnd.ToString('dd/MM/yyyy') + '.')
        }
    }
    if ($d.EditionID -match 'Eval') {
        Add-Result 'OS' 'Edition' $n 'WARN' ('Evaluation edition: ' + $d.EditionID) 'Convert to a licensed edition (DISM /Set-Edition) before upgrading.'
    } elseif ($d.EditionID -notmatch 'Datacenter') {
        Add-Result 'OS' 'Edition' $n 'FAIL' ('Edition ' + $d.EditionID + ' - S2D requires Datacenter.') 'Use Datacenter media and key.'
    } else {
        Add-Result 'OS' 'Edition' $n 'PASS' $d.EditionID
    }

    # Hardware
    $hw = $d.Manufacturer + ' ' + $d.Model
    Add-Result 'Hardware' 'Platform' $n 'INFO' ($hw + ', SN ' + $d.Serial + ', ' + $d.Sockets + 'x ' + $d.CPU + ', ' + $d.MemoryGB + ' GB')
    $vend = Get-HwVendor $d.Manufacturer $d.Model
    $link = $(if ($SupportLinks.ContainsKey($vend)) { $SupportLinks[$vend] } else { 'Vendor OS support matrix for this model' })
    $ceil = Get-OsCeiling $d.Manufacturer $d.Model $d.CPU
    if ($ceil -and $OsOrder.IndexOf([string]$TargetVersion) -gt $OsOrder.IndexOf($ceil.MaxOS)) {
        Add-Result 'Hardware' ('Vendor support for ' + $TargetVersion) $n 'FAIL' ($hw + ': supported up to Windows Server ' + $ceil.MaxOS + '. ' + $ceil.Note) ('Hardware refresh, or stay on Windows Server ' + $ceil.MaxOS + ' or earlier. ' + $link + '; ' + $MsCpuList)
    } elseif ($ceil) {
        Add-Result 'Hardware' ('Vendor support for ' + $TargetVersion) $n 'INFO' ($hw + ': supported up to Windows Server ' + $ceil.MaxOS + ', which covers the target.') ('Confirm NIC, HBA and drives too. ' + $link)
    } else {
        Add-Result 'Hardware' ('Vendor support for ' + $TargetVersion) $n 'INFO' ($hw + ' with ' + $d.CPU + ' is not on the known-unsupported list. Confirm against the vendor matrix.') ($link + '; ' + $MsCpuList + '; components (NIC, HBA, drives) on Windows Server Catalog with SDDC certification: https://www.windowsservercatalog.com')
    }
    $curOs = $(if ($BuildName.ContainsKey([int]$d.Build)) { ([string]$BuildName[[int]$d.Build]).Replace(' ', '') } else { '' })
    if ($ceil -and $curOs -and $OsOrder.IndexOf($curOs) -gt $OsOrder.IndexOf($ceil.MaxOS)) {
        Add-Result 'Hardware' 'Current OS vs vendor support' $n 'WARN' ('Already running Windows Server ' + $BuildName[[int]$d.Build] + ', beyond the Windows Server ' + $ceil.MaxOS + ' this hardware is supported for. Vendor support cases may be refused.') 'Do not upgrade further on this hardware; plan a refresh. Keep firmware and drivers on the last vendor baseline.'
    }

    if (-not $d.TpmPresent) { Add-Result 'Hardware' 'TPM' $n 'WARN' 'No TPM detected.' 'Enable TPM 2.0 in firmware (needed for Credential Guard, BitLocker, Secured-core).' }
    elseif ($d.TpmSpec -notmatch '^2') { Add-Result 'Hardware' 'TPM' $n 'WARN' ('TPM spec ' + $d.TpmSpec) 'Switch TPM to 2.0 mode in firmware if supported.' }
    else { Add-Result 'Hardware' 'TPM' $n 'PASS' ('TPM ' + ($d.TpmSpec -split ',')[0]) }

    if ($d.SecureBoot -eq 'True') { Add-Result 'Hardware' 'Secure Boot' $n 'PASS' 'Enabled' }
    else { Add-Result 'Hardware' 'Secure Boot' $n 'WARN' ('Secure Boot: ' + $d.SecureBoot) 'Recommended for 2025. Do not switch BIOS->UEFI mode in place without planning (requires MBR2GPT).' }

    # Firmware age
    if ($d.BiosDate) {
        $age = ((Get-Date) - [datetime]$d.BiosDate).TotalDays / 30.4
        $msg = ('BIOS/UEFI ' + $d.BiosVersion + ' dated ' + ([datetime]$d.BiosDate).ToString('yyyy-MM-dd') + (' ({0:N0} months old)' -f $age))
        if ($age -gt $FirmwareAgeMonths) { Add-Result 'Firmware' 'System firmware age' $n 'WARN' $msg 'Apply the vendor firmware baseline (SPP / DSU / XClarity bundle) that lists the target OS as supported.' }
        else { Add-Result 'Firmware' 'System firmware age' $n 'PASS' $msg }
    }

    # Health / patching
    $hardReboot = @($d.PendingReboot | Where-Object { $_ -ne 'PendingFileRename' })
    if ($hardReboot.Count -gt 0) { Add-Result 'Health' 'Pending reboot' $n 'FAIL' ('Pending: ' + ($d.PendingReboot -join ', ')) 'Drain and reboot the node before starting.' }
    elseif (@(Get-Arr $d.PendingReboot).Count -gt 0) { Add-Result 'Health' 'Pending reboot' $n 'WARN' 'PendingFileRenameOperations present (often AV/agents).' 'Reboot during drain to clear, or confirm benign.' }
    else { Add-Result 'Health' 'Pending reboot' $n 'PASS' 'None' }

    if ($d.LastPatchDate) {
        $days = [int]((Get-Date) - [datetime]$d.LastPatchDate).TotalDays
        $msg = ('Last update ' + $d.LastPatchKB + ' on ' + ([datetime]$d.LastPatchDate).ToString('yyyy-MM-dd') + ' (' + $days + ' days)')
        if ($days -gt $PatchAgeDays) { Add-Result 'Health' 'Patch level' $n 'WARN' $msg 'Install the latest cumulative update on the current OS first (setup and rolling upgrade expect it).' }
        else { Add-Result 'Health' 'Patch level' $n 'PASS' $msg }
    } else {
        Add-Result 'Health' 'Patch level' $n 'WARN' 'Could not determine last update date.' 'Check Windows Update history manually.'
    }

    if ($d.CFreeGB -lt $MinFreeGB) { Add-Result 'Health' 'Free space on C:' $n 'FAIL' ([string]$d.CFreeGB + ' GB free') ('Free at least ' + $MinFreeGB + ' GB (Dism /Online /Cleanup-Image /StartComponentCleanup, clear old logs/dumps).') }
    else { Add-Result 'Health' 'Free space on C:' $n 'PASS' ([string]$d.CFreeGB + ' GB free') }

    if ($d.BitLocker -eq 'On') { Add-Result 'Health' 'BitLocker on OS volume' $n 'WARN' 'Protection On.' 'Suspend-BitLocker -MountPoint C: -RebootCount 0 before setup; resume after.' }

    $pds = @(Get-Arr $d.ProblemDevices)
    if ($pds.Count) {
        $grp = (@($pds | Group-Object Name, Code | Sort-Object Count -Descending) | ForEach-Object { $_.Count.ToString() + ' x ' + $_.Name }) -join '; '
        $hint = 'Install the correct drivers or disable unused devices.'
        if (@($pds | Where-Object { $_.Code -eq 28 }).Count) { $hint = 'Code 28 = no driver installed. Usually missing chipset/management drivers - apply the vendor driver/firmware bundle (SPP, DSU, XClarity).' }
        Add-Result 'Health' 'Device Manager problem devices' $n 'WARN' ($pds.Count.ToString() + ' devices with errors (Name, code): ' + $grp) $hint
    }

    if ([math]::Abs([double]$d.ClockOffsetSec) -gt $MaxClockSkewSec) {
        Add-Result 'Health' 'Clock skew vs this host' $n 'WARN' ([string]$d.ClockOffsetSec + ' s') 'Check w32tm /query /status - Kerberos and cluster heartbeats are time-sensitive.'
    }

    # Local disks / partitions
    $parts = @(Get-Arr $d.Partitions)
    $bootDisk = @($parts | Where-Object { $_.Boot -or $_.System })
    if ($bootDisk.Count) {
        $style = $bootDisk[0].Style
        $layout = (@($parts | Where-Object { $_.Disk -eq $bootDisk[0].Disk -and $_.Partition -ne '' } | ForEach-Object { $_.Type + $(if ($_.Letter) { ' ' + $_.Letter } else { '' }) + ' ' + $_.SizeGB + ' GB' + $(if ($_.FileSystem) { ' ' + $_.FileSystem } else { '' }) }) -join ' | ')
        if ($style -eq 'MBR') {
            Add-Result 'OS' 'Boot disk layout' $n 'WARN' ('MBR / legacy BIOS boot: ' + $layout) 'Secure Boot and other 2025 security features need UEFI + GPT. Convert with mbr2gpt /convert /allowFullOS then switch firmware to UEFI (test first, have console access).'
        } else {
            Add-Result 'OS' 'Boot disk layout' $n 'PASS' ($style + ': ' + $layout)
        }
        $bd0 = $bootDisk[0]
        $protected = ($bd0.Bus -eq 'RAID' -or $bd0.DiskName -match '(?i)LOGICAL VOLUME|RAID|PERC|BOSS|MegaRAID|Virtual Disk|NS204|MR\d{3}|ThinkSystem M\.2')
        if (-not $protected) {
            $onBoot = @($parts | Where-Object { $_.Disk -eq $bd0.Disk -and $_.Letter -and $_.Letter -ne 'C:' } | ForEach-Object { $_.Letter + ' ' + $_.Label })
            $vmsOnBoot = @()
            foreach ($lt in @($parts | Where-Object { $_.Disk -eq $bd0.Disk -and $_.Letter } | ForEach-Object { $_.Letter })) {
                if ($lt -eq 'C:') { continue }
                $vmsOnBoot += @(Get-Arr $d.VMs | Where-Object { ([string]$_.ConfigPath).StartsWith($lt, [System.StringComparison]::OrdinalIgnoreCase) } | ForEach-Object { $_.Name })
            }
            $txt = 'Boot disk ' + $bd0.DiskName + ' (' + $bd0.Bus + ', ' + $bd0.DiskGB + ' GB) looks like a single physical drive - no RAID1/BOSS mirror.'
            if ($onBoot.Count) { $txt += ' It also holds ' + ($onBoot -join ', ') + '.' }
            if ($vmsOnBoot.Count) { $txt += ' VMs on it: ' + ($vmsOnBoot -join ', ') + '.' }
            $st = 'WARN'; if ($vmsOnBoot.Count) { $st = 'FAIL' }
            Add-Result 'Hardware' 'Boot disk redundancy' $n $st $txt 'One drive failure takes down the host OS and anything stored on that disk. Use a mirrored boot device (RAID1 / BOSS / NS204i) and keep VMs off the OS disk.'
        }
        $rec = @($parts | Where-Object { $_.Disk -eq $bootDisk[0].Disk -and $_.Type -eq 'Recovery' })
        if ($rec.Count -eq 0) { Add-Result 'OS' 'Recovery partition' $n 'INFO' 'No WinRE recovery partition on the boot disk.' 'Setup will place WinRE on C:. Fine, but keep a known-good boot ISO/console access for recovery.' }
    }
    foreach ($lp in @($parts | Where-Object { $_.Letter -and -not $_.Boot -and -not $_.System -and $_.Type -notmatch 'Recovery|System|Reserved' -and $_.Letter -ne 'C:' })) {
        $msg = $lp.Letter + ' ' + $lp.Label + ' on disk ' + $lp.Disk + ' (' + $lp.DiskName + ', ' + $lp.Bus + '): ' + $lp.SizeGB + ' GB ' + $lp.FileSystem + ', ' + $lp.FreeGB + ' GB free'
        Add-Result 'Storage' 'Local (non-S2D) volume' $n 'INFO' ($msg + ' - not replicated by S2D.') 'Anything here (VMs, ISOs, backups) is single-copy and stays on this node during drain. Move VM files to a CSV.'
    }

    # Power plan
    if ($d.PowerPlan) {
        if ($d.PowerPlan -match 'High performance|Ultimate') { Add-Result 'Health' 'Power plan' $n 'PASS' $d.PowerPlan }
        else { Add-Result 'Health' 'Power plan' $n 'WARN' ('Active plan: ' + $d.PowerPlan) 'powercfg /setactive SCHEME_MIN (High performance) - recommended for Hyper-V/S2D hosts; also set BIOS power profile to performance.' }
    }

    # Recent errors (optionally only since -EventsSince)
    if ($EventsSince -gt [datetime]::MinValue) { $d.Events = @(Get-Arr $d.Events | Where-Object { [datetime]$_.Time -ge $EventsSince }) }
    $evs = @(Get-Arr $d.Events)
    if ($evs.Count -gt 0) {
        $top = (@($evs | Group-Object Log, Id | Sort-Object Count -Descending)[0..4] | Where-Object { $_ } | ForEach-Object { $_.Name + ' x' + $_.Count }) -join '; '
        $recent = @($evs | Where-Object { ((Get-Date) - [datetime]$_.Time).TotalHours -le 24 }).Count
        $evSev = 'INFO'; if ($recent -gt 0) { $evSev = 'WARN' }
        Add-Result 'Health' 'Cluster/storage/Hyper-V errors (7 days)' $n $evSev ($evs.Count.ToString() + ' error events (' + $recent + ' in the last 24h). Top: ' + $top) 'Review the Events sheet; resolve recurring errors before upgrading. Use -EventsSince to count only events after a fix.'
    } else {
        Add-Result 'Health' 'Cluster/storage/Hyper-V errors (7 days)' $n 'PASS' 'None'
    }

    # Known event IDs -> plain-English findings
    $evs2 = @(Get-Arr $d.Events)
    if ($evs2.Count) {
        $rules = @(
            @{ Id = 1228; Match = '1311|logon token'; Status = 'FAIL'; Check = 'Cluster name could not authenticate (no DC)'
               Text = 'Cluster network name failed with error 1311 (no logon servers available) - no domain controller was reachable when the cluster came up.'
               Fix = 'Make sure a DC is running and reachable before nodes start; keep one DC independent of this cluster.' }
            @{ Id = 313; Match = ''; Status = 'FAIL'; Check = 'S2D repair failed - pool out of space'
               Text = 'Storage Spaces could not repair a virtual disk because the pool has no free space for rebuild.'
               Fix = 'Free or add pool capacity (reserve = one capacity drive per node) before any further node maintenance.' }
            @{ Id = 1196; Match = ''; Status = 'WARN'; Check = 'Cluster DNS registration failures'
               Text = 'Cluster network name(s) failed to register in DNS.'
               Fix = 'Check the nodes'' DNS servers are reachable DCs, and the CNO/VCO has rights on its DNS record.' }
            @{ Id = 1069; Match = ''; Status = 'WARN'; Check = 'Cluster resource failures'
               Text = 'Cluster resources failed.'
               Fix = 'Check the named resources in Failover Cluster Manager; remove stale roles left behind by rebuilt/moved VMs.' }
            @{ Id = 16300; Match = ''; Status = 'WARN'; Check = 'VM configuration not found'
               Text = 'Hyper-V could not load a VM configuration (file not found) - typically a stale cluster role or VM registration after a VM was rebuilt or moved.'
               Fix = 'Remove the orphaned VM/cluster role (Get-ClusterGroup, Get-VM) that points at missing files.' }
            @{ Id = 20306; Match = ''; Status = 'WARN'; Check = 'Live migration authentication failed'
               Text = 'Live migration could not authenticate to the other host.'
               Fix = 'For Kerberos: configure constrained delegation (cifs + Microsoft Virtual System Migration Service) on both computer objects, and ensure a DC is reachable.' }
            @{ Id = 30800; Match = ''; Status = 'WARN'; Check = 'Name resolution failures (SMB client)'
               Text = 'SMB client could not resolve server names - DNS was unavailable or misconfigured.'
               Fix = 'Check DNS servers configured on host vNICs point to reachable DCs.' }
        )
        foreach ($rule in $rules) {
            $hits = @($evs2 | Where-Object { [string]$_.Id -eq [string]$rule.Id -and (-not $rule.Match -or $_.Message -match $rule.Match) })
            if ($rule.Id -eq 30800) {
                # Ignore partial names produced by Explorer while someone types a UNC path (\\1, \\17, \\172.16.)
                $hits = @($hits | Where-Object {
                    $sn = ''; if ($_.Message -match 'Server name: ([^\s]+)') { $sn = $Matches[1].TrimEnd('.') }
                    -not ($sn -match '^[0-9.,]+$' -and $sn -notmatch '^\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3}$')
                })
            }
            if ($hits.Count -eq 0) { continue }
            $times = @($hits | ForEach-Object { $_.Time } | Sort-Object)
            $span = ''
            if ($times.Count) { $span = ' (' + $hits.Count + 'x, ' + ([datetime]$times[0]).ToString('dd MMM HH:mm') + ' - ' + ([datetime]$times[$times.Count - 1]).ToString('dd MMM HH:mm') + ')' }
            $subject = ''
            $names = @($hits | ForEach-Object { if ($_.Message -match "resource '([^']+)'") { $Matches[1] } elseif ($_.Message -match 'Server name: (\S+)') { $Matches[1] } } | Sort-Object -Unique)
            if ($names.Count) { $subject = ' Affected: ' + ($names -join ', ') + '.' }
            $sev = $rule.Status; $age = ''
            if ($times.Count) {
                $hrs = ((Get-Date) - [datetime]$times[$times.Count - 1]).TotalHours
                if ($hrs -gt 24) {
                    $age = ' Last seen ' + [math]::Floor($hrs / 24) + ' day(s) ago - historical; confirm it has not recurred.'
                    if ($sev -eq 'FAIL') { $sev = 'WARN' }
                }
            }
            Add-Result 'Events' $rule.Check $n $sev ($rule.Text + $span + $subject + $age) $rule.Fix
        }
        # Repeated SMB connection failures to one server
        $smb = @($evs2 | Where-Object { [string]$_.Id -eq '30803' -and $_.Message -match 'Server address: ([0-9.]+):(\d+)' })
        foreach ($g in ($smb | Group-Object { if ($_.Message -match 'Server address: ([0-9.]+):') { $Matches[1] } })) {
            if ($g.Count -lt 4) { continue }
            $nm = ''; foreach ($e in $g.Group) { if ($e.Message -match 'Server name: ([A-Za-z][^\s]+)') { $nm = $Matches[1]; break } }
            Add-Result 'Events' 'Recurring SMB connection failures' $n 'INFO' ($g.Count.ToString() + ' failed SMB connections to ' + $g.Name + $(if ($nm) { ' (' + $nm + ')' } else { '' }) + ' in 7 days - something on this host keeps trying to reach a share there.') 'Find the scheduled task/agent/mapped drive targeting that server (often RMM/backup agents or a stale mapping) and fix or remove it.'
        }
    }

    # Host vNIC capture sanity
    foreach ($hv in @(Get-Arr $d.HostVnics)) {
        if (-not $hv.IPs) { Add-Result 'Network' 'Host vNIC without IP' $n 'INFO' ($hv.Name + ' on ' + $hv.Switch) 'Confirm intended (e.g. unused vNIC); otherwise investigate before upgrade.' }
    }

    # Third-party filter drivers
    foreach ($f in @(Get-Arr $d.Filters)) {
        if ($f.Company -and $f.Company -notmatch 'Microsoft') {
            Add-Result 'Dependencies' 'Third-party filter driver' $n 'INFO' ($f.Name + ' - ' + $f.Company + ' (' + $f.Path + ')') ('Confirm the ' + $f.Company + ' agent version supports Windows Server ' + $TargetVersion + ' before upgrading; upgrade the agent first.')
        }
    }

    # Hyper-V live migration
    if ($d.VMHost) {
        if (-not $d.VMHost.MigrationEnabled) {
            Add-Result 'Hyper-V' 'Live migration enabled' $n 'WARN' 'Live migration disabled on host.' 'Enable-VMMigration (cluster live migration still works via cluster networks, but check settings).'
        }
        if ($d.VMHost.MigrationAuth -eq 'CredSSP') {
            if ($TargetBuild -ge 26100) {
                Add-Result 'Hyper-V' 'Live migration authentication' $n 'FAIL' 'CredSSP. Credential Guard is on by default in Server 2025 and blocks CredSSP live migration.' 'Set-VMHost -VirtualMachineMigrationAuthenticationType Kerberos, and configure Kerberos constrained delegation (cifs + Microsoft Virtual System Migration Service) on each node computer object.'
            } else {
                Add-Result 'Hyper-V' 'Live migration authentication' $n 'WARN' 'CredSSP' 'Prefer Kerberos with constrained delegation.'
            }
        } else {
            Add-Result 'Hyper-V' 'Live migration authentication' $n 'PASS' $d.VMHost.MigrationAuth
        }
        Add-Result 'Hyper-V' 'Live migration transport' $n 'INFO' ($d.VMHost.MigrationPerf + ', max ' + $d.VMHost.MaxMigrations + ' simultaneous')
    }

    foreach ($vm in @(Get-Arr $d.VMs)) {
        $isDcVm = $false
        if ($cl -and @(Get-Arr $cl.DomainControllers).Count) { $isDcVm = @(Get-Arr $cl.DomainControllers | ForEach-Object { Get-ShortName $_ }) -contains (Get-ShortName $vm.Name) }
        if (-not $vm.IsClustered -and -not $isDcVm) {
            Add-Result 'Hyper-V' 'Non-clustered VM' $n 'WARN' ($vm.Name + ' (' + $vm.State + ') is not a cluster role - it will not drain.') 'Add-ClusterVirtualMachineRole, or plan to shut it down for the node upgrade.'
        }
        $paths = @(@($vm.ConfigPath) + @($vm.Disks -split '; ') | Where-Object { $_ })
        $local = @($paths | Where-Object { $_ -notmatch '^(?i)C:\\ClusterStorage\\' -and $_ -notmatch '^\\\\' })
        $isDc = $false
        if ($cl -and @(Get-Arr $cl.DomainControllers).Count) { $isDc = @(Get-Arr $cl.DomainControllers | ForEach-Object { Get-ShortName $_ }) -contains (Get-ShortName $vm.Name) }
        if ($local.Count -gt 0 -and $isDc -and -not $vm.IsClustered) {
            Add-Result 'Dependencies' 'DC outside the cluster (by design)' $n 'INFO' ($vm.Name + ' is a domain controller kept outside the cluster on ' + $n + ' local storage (' + ($local -join '; ') + '), so it can start without the cluster. Not highly available: it is offline whenever ' + $n + ' is rebooted or upgraded.') ('Maintenance order: upgrade/reboot ' + $n + ' only after confirming the other DC is healthy (dcdiag /q, repadmin /replsummary, nslookup <domain> <otherDC>). Upgrade the other node first only if ' + $vm.Name + ' is healthy.')
        } elseif ($local.Count -gt 0) {
            Add-Result 'Hyper-V' 'VM storage on CSV' $n 'FAIL' ($vm.Name + ' has files outside CSV: ' + ($local -join '; ')) 'Storage-migrate the VM to a CSV (Move-VMStorage) before upgrading.'
        }
        if ($vm.Dvd -and $vm.Dvd -notmatch '^(?i)C:\\ClusterStorage\\' -and $vm.Dvd -notmatch '^\\\\') {
            Add-Result 'Hyper-V' 'ISO mounted from local path' $n 'WARN' ($vm.Name + ': ' + $vm.Dvd) 'Eject the ISO (Set-VMDvdDrive -Path $null) - it blocks live migration.'
        }
    }

    # Network
    $setMembers = @()
    foreach ($sw in @(Get-Arr $d.VSwitches)) {
        Add-Result 'Network' 'Virtual switch' $n 'INFO' ($sw.Name + ' (' + $sw.SwitchType + ', SET=' + $sw.SET + '): ' + $sw.Members)
        if ($sw.SET) { $setMembers += @($sw.Members -split '; ') }
    }
    if (@($d.VSwitches | Where-Object SET).Count -gt 0) {
        Add-Result 'Network' 'SET switch upgrade risk' $n 'WARN' 'Switch Embedded Teaming in use. In-place upgrades can lose host vNICs, VLANs, RDMA bindings or team mapping.' 'Capture Get-VMNetworkAdapter -ManagementOS, Get-VMNetworkAdapterVlan, Get-VMNetworkAdapterTeamMapping, Get-NetAdapterRdma, QoS before upgrading; confirm iLO/iDRAC/XCC console access.'
    }

    $rdmaEnabled = @($d.Nics | Where-Object RdmaEnabled)
    $techs = @($d.Nics | Where-Object { $_.RdmaTech } | ForEach-Object { $_.RdmaTech } | Sort-Object -Unique)
    if ($rdmaEnabled.Count -gt 0) {
        Add-Result 'Network' 'RDMA' $n 'PASS' ($rdmaEnabled.Count.ToString() + ' physical adapters RDMA-enabled (' + ($techs -join ', ') + ')')
        $vnicOff = @($d.HostVnicRdma | Where-Object { -not $_.Enabled })
        if (@(Get-Arr $d.HostVnicRdma).Count -gt 0 -and $vnicOff.Count -gt 0) {
            Add-Result 'Network' 'RDMA on host vNICs' $n 'WARN' ('RDMA disabled on: ' + (($vnicOff | ForEach-Object { $_.Name }) -join ', ')) 'Enable-NetAdapterRdma on the storage vNICs if they carry SMB Direct.'
        }
        if ($techs -match 'RoCE') {
            if (-not $d.PfcPriorities) {
                Add-Result 'Network' 'RoCE PFC/DCB' $n 'FAIL' 'RoCE in use but no PFC priority enabled.' 'Configure DCB: New-NetQosPolicy SMB -NetDirectPortMatchCondition 445 -PriorityValue8021Action 3; Enable-NetQosFlowControl -Priority 3; matching switch config.'
            } else {
                Add-Result 'Network' 'RoCE PFC/DCB' $n 'PASS' ('PFC enabled on priority ' + $d.PfcPriorities + ', ' + $d.QosPolicies + ' QoS policies')
            }
            if ($d.DcbxWilling) {
                Add-Result 'Network' 'DCBX willing' $n 'WARN' 'DCBX Willing = True - host accepts switch DCB config.' 'Set-NetQosDcbxSetting -Willing $false (Microsoft guidance for S2D).'
            }
        }
    } elseif (@($d.Nics | Where-Object RdmaCapable).Count -gt 0) {
        Add-Result 'Network' 'RDMA' $n 'WARN' 'RDMA-capable adapters present but RDMA disabled - S2D east-west traffic is on TCP.' 'Enable RDMA (and DCB if RoCE) unless this is intentional.'
    } else {
        Add-Result 'Network' 'RDMA' $n 'INFO' 'No RDMA-capable adapters detected.'
    }

    foreach ($nic in @(Get-Arr $d.Nics)) {
        if ($nic.DriverProvider -eq 'Microsoft' -and ($nic.RdmaCapable -or ($setMembers -contains $nic.InterfaceDescription))) {
            Add-Result 'Drivers' 'Inbox NIC driver' $n 'WARN' ($nic.Name + ' (' + $nic.InterfaceDescription + ') uses the inbox Microsoft driver ' + $nic.DriverVersion) 'Install the vendor driver from the OS-certified bundle - inbox drivers often lack RDMA/offloads.'
        }
        if ($nic.Status -ne 'Up' -and ($setMembers -contains $nic.InterfaceDescription)) {
            Add-Result 'Network' 'SET member link' $n 'WARN' ($nic.Name + ' (' + $nic.InterfaceDescription + ') is ' + $nic.Status) 'Restore redundancy before draining the other node.'
        }
    }
}

# ---------------------------------------------------------------------------
# Cross-node consistency: OS, drivers, firmware
# ---------------------------------------------------------------------------
Write-Step 'Checking cross-node consistency'
$Firmware = New-Object System.Collections.Generic.List[object]
$Drivers  = New-Object System.Collections.Generic.List[object]

if ($Nodes.Count -gt 1) {
    foreach ($prop in @('InstallationType', 'InstallLanguage', 'Model')) {
        $vals = @($Nodes | ForEach-Object { [string]$_.$prop } | Sort-Object -Unique)
        if ($vals.Count -gt 1) {
            Add-Result 'Consistency' ($prop + ' matches across nodes') 'Cluster' 'WARN' ($vals -join ' | ') 'Nodes should be identical; setup will not change install type or language in place.'
        } else {
            Add-Result 'Consistency' ($prop + ' matches across nodes') 'Cluster' 'PASS' $vals[0]
        }
    }

    # Installed roles/features: report what differs, not the whole list
    $allFeat = @{}
    foreach ($nd in $Nodes) { $allFeat[$nd.ComputerName] = @(([string]$nd.Features) -split ',\s*' | Where-Object { $_ }) }
    $union = @($allFeat.Values | ForEach-Object { $_ } | Sort-Object -Unique)
    $diffs = @()
    foreach ($k in $allFeat.Keys) {
        $missing = @($union | Where-Object { $allFeat[$k] -notcontains $_ })
        if ($missing.Count) { $diffs += ($k + ' missing: ' + ($missing -join ', ')) }
    }
    if ($union.Count -eq 0) { }
    elseif ($diffs.Count) { Add-Result 'Consistency' 'Roles/features match across nodes' 'Cluster' 'WARN' ($diffs -join ' | ') 'Install the same roles/features on every node (Install-WindowsFeature).' }
    else { Add-Result 'Consistency' 'Roles/features match across nodes' 'Cluster' 'PASS' ($union.Count.ToString() + ' features identical') }

    # Third-party software differences
    $allSw = @{}
    foreach ($nd in $Nodes) { $allSw[$nd.ComputerName] = @(Get-Arr $nd.Software | ForEach-Object { $_.Name + ' ' + $_.Version }) }
    $swUnion = @($allSw.Values | ForEach-Object { $_ } | Sort-Object -Unique)
    $swDiffs = @()
    foreach ($k in $allSw.Keys) {
        $missing = @($swUnion | Where-Object { $allSw[$k] -notcontains $_ })
        if ($missing.Count) { $swDiffs += ($k + ' lacks: ' + ($missing -join ', ')) }
    }
    if ($swDiffs.Count) { Add-Result 'Consistency' 'Third-party software matches across nodes' 'Cluster' 'WARN' ($swDiffs -join ' | ') 'Align agent/tool versions (see Software sheet).' }
}

foreach ($n in $nodeData.Keys) {
    $d = $nodeData[$n]
    $Firmware.Add([pscustomobject][ordered]@{ Node = $n; Source = 'SMBIOS'; Component = 'System BIOS/UEFI'; Version = $d.BiosVersion; Detail = $(if ($d.BiosDate) { ([datetime]$d.BiosDate).ToString('yyyy-MM-dd') } else { '' }); Consistent = '' })
    foreach ($e in @(Get-Arr $d.EsrtFirmware)) {
        $Firmware.Add([pscustomobject][ordered]@{ Node = $n; Source = 'UEFI ESRT'; Component = $e.DeviceName; Version = $e.Version; Detail = ''; Consistent = '' })
    }
    foreach ($nic in @(Get-Arr $d.Nics)) {
        $Drivers.Add([pscustomobject][ordered]@{ Node = $n; Type = 'NIC'; Device = (Get-BaseName $nic.InterfaceDescription); Provider = $nic.DriverProvider; Version = $nic.DriverVersion; Date = $nic.DriverDate; Consistent = '' })
    }
    foreach ($sc in @(Get-Arr $d.StorageControllers)) {
        $dt = ''
        if ($sc.Date) { try { $dt = ([datetime]$sc.Date).ToString('yyyy-MM-dd') } catch { $dt = [string]$sc.Date } }
        $Drivers.Add([pscustomobject][ordered]@{ Node = $n; Type = 'Storage'; Device = (Get-BaseName $sc.DeviceName); Provider = $sc.Provider; Version = $sc.Version; Date = $dt; Consistent = '' })
    }
}

# Disk firmware (cluster-wide, by model)
if ($cl) {
    foreach ($pdk in @(Get-Arr $cl.PhysicalDisks | Where-Object { $_.Model -or $_.SerialNumber })) {
        $Firmware.Add([pscustomobject][ordered]@{ Node = $pdk.Node; Source = 'Disk'; Component = $pdk.Model; Version = $pdk.FirmwareVersion; Detail = ('SN ' + $pdk.SerialNumber + ', ' + $pdk.MediaType + ', ' + $pdk.Usage); Consistent = '' })
    }
}

# ---------------------------------------------------------------------------
# BMC (iLO / iDRAC / XCC): in-band discovery + Redfish
# ---------------------------------------------------------------------------
$BmcRows = New-Object System.Collections.Generic.List[object]
$BmcLog  = New-Object System.Collections.Generic.List[object]
$BmcByNode = @{}
Initialize-RedfishTls
foreach ($n in $nodeData.Keys) {
    $d = $nodeData[$n]
    $ib = $d.Bmc
    $addr = ''; $addrSrc = ''
    if ($BmcAddress -and $BmcAddress.ContainsKey($n)) { $addr = [string]$BmcAddress[$n]; $addrSrc = 'parameter' }
    elseif ($ib -and $ib.IPAddress) { $addr = $ib.IPAddress; $addrSrc = 'IPMI (in-band)' }

    $row = [ordered]@{
        Node = $n; Status = 'INFO'; Address = $addr; AddressSource = $addrSrc
        Vendor = $(if ($ib) { $ib.Vendor } else { '' }); Type = ''; Firmware = $(if ($ib) { $ib.FirmwareVersion } else { '' })
        IPSource = $(if ($ib) { $ib.IPSource } else { '' }); Subnet = $(if ($ib) { $ib.Subnet } else { '' }); Gateway = $(if ($ib) { $ib.Gateway } else { '' })
        VLAN = $(if ($ib) { $ib.Vlan } else { '' }); MAC = $(if ($ib) { $ib.MAC } else { '' })
        Reachable = ''; Redfish = ''; SystemHealth = ''; PowerSupplies = ''; PsuRedundancy = ''; Fans = ''; Temperatures = ''; Memory = ''; CPU = ''; Notes = ''
    }

    if (-not $addr) {
        $why = 'No IPMI device'
        if ($ib) { $why = $ib.Source }
        $hint = ''
        if ($why -match 'ip=0\.0\.0\.0') { $hint = ' The BMC reports IP 0.0.0.0: its network port is probably unconfigured, disabled or set to DHCP with no lease.' }
        Add-Result 'BMC' 'Out-of-band management discovered' $n 'WARN' ('Could not find the BMC address in-band (' + $why + ').' + $hint) 'Supply -BmcAddress @{node=ip}. Confirm iLO/iDRAC/XCC is cabled, licensed for remote console, and reachable - it is your only way back in if host networking breaks during the upgrade.'
        $row.Notes = $why; $row.Status = 'WARN'
        $BmcRows.Add([pscustomobject]$row); continue
    }
    Write-Step ('BMC ' + $n + ': ' + $addr)
    Add-Result 'BMC' 'Out-of-band management discovered' $n 'PASS' ($row.Vendor + ' BMC at ' + $addr + ' (' + $addrSrc + '), firmware ' + $row.Firmware + ', ' + $row.IPSource + ', VLAN ' + $row.VLAN + ', MAC ' + $row.MAC)
    if ($row.IPSource -eq 'DHCP') {
        Add-Result 'BMC' 'BMC address source' $n 'WARN' 'BMC uses DHCP.' 'Use a static address or DHCP reservation so the console address is known during an outage.'
    }

    $probe = Test-RedfishService $addr
    if (-not $probe.Reachable) {
        $row.Reachable = 'No'; $row.Status = 'WARN'
        Add-Result 'BMC' 'BMC reachable over HTTPS' $n 'WARN' ('Cannot reach https://' + $addr + ' from ' + $env:COMPUTERNAME + ': ' + $probe.Error) 'Normal if the BMC is on an isolated management network. Confirm you can reach it from your admin workstation before the change window.'
        $BmcRows.Add([pscustomobject]$row); continue
    }
    $row.Reachable = 'Yes'
    $row.Redfish = $probe.RedfishVersion
    $row.Type = (@($probe.ManagerType, $probe.Product) | Where-Object { $_ } | Select-Object -Unique) -join ' / '
    if ($probe.ManagerFirmware) { $row.Firmware = $probe.ManagerFirmware }
    if ($probe.Vendor) { $row.Vendor = $probe.Vendor }
    Add-Result 'BMC' 'BMC reachable over HTTPS' $n 'PASS' ($row.Type + ' firmware ' + $row.Firmware + ', Redfish ' + $row.Redfish)

    if (-not $BmcCredential) {
        $row.Notes = 'Health/logs need -BmcCredential'; $row.Status = 'PASS'
        $BmcRows.Add([pscustomobject]$row); continue
    }

    try {
        $h = Get-RedfishHealth $addr
        if ($h.ManagerFirmware) { $row.Firmware = $h.ManagerFirmware }
        if ($h.ManagerModel -and -not $row.Type) { $row.Type = $h.ManagerModel }
        $row.SystemHealth = $h.SystemHealth; $row.PowerSupplies = $h.PsuSummary; $row.PsuRedundancy = $h.PsuRedundancy
        $row.Fans = $(if (@($h.FanBad).Count) { $h.FanBad -join '; ' } else { 'OK' })
        $row.Temperatures = $(if (@($h.TempBad).Count) { $h.TempBad -join '; ' } else { 'OK' })
        $row.Memory = $h.MemoryHealth; $row.CPU = $h.CpuHealth
        if (@($h.Errors).Count) { $row.Notes = ($h.Errors -join '; ') }
        $row.Status = 'PASS'
        if (($h.SystemHealth -and $h.SystemHealth -ne 'OK') -or @($h.FanBad).Count -or @($h.TempBad).Count) { $row.Status = 'WARN' }
        if (@($h.PsuBad).Count -or $h.SystemHealth -eq 'Critical') { $row.Status = 'FAIL' }

        if ($h.SystemHealth -and $h.SystemHealth -ne 'OK') {
            $st = 'WARN'; if ($h.SystemHealth -eq 'Critical') { $st = 'FAIL' }
            Add-Result 'BMC' 'Server hardware health (BMC)' $n $st ('System health ' + $h.SystemHealth + ' (memory ' + $h.MemoryHealth + ', CPU ' + $h.CpuHealth + ')') 'Check the BMC health summary / IML and resolve hardware faults before the upgrade.'
        } elseif ($h.SystemHealth) {
            Add-Result 'BMC' 'Server hardware health (BMC)' $n 'PASS' ('System health OK, power ' + $h.PowerState)
        }
        if (@($h.PsuBad).Count) {
            Add-Result 'BMC' 'Power supplies' $n 'FAIL' ($h.PsuBad -join '; ') 'Replace or reseat the failed PSU - a node on a single PSU is one fault away from dropping out mid-upgrade.'
        } elseif ($h.PsuSummary) {
            Add-Result 'BMC' 'Power supplies' $n 'PASS' ($h.PsuSummary + $(if ($h.PsuRedundancy) { ', redundancy ' + $h.PsuRedundancy } else { '' }))
        }
        if (@($h.FanBad).Count) { Add-Result 'BMC' 'Fans' $n 'WARN' ($h.FanBad -join '; ') 'Replace degraded fans.' }
        if (@($h.TempBad).Count) { Add-Result 'BMC' 'Temperatures' $n 'WARN' ($h.TempBad -join '; ') 'Investigate cooling before a long maintenance window.' }

        $crit = @($h.Log | Where-Object { $_.Severity -match 'Critical' })
        $warn = @($h.Log | Where-Object { $_.Severity -match 'Warning' })
        foreach ($e in $h.Log) { $BmcLog.Add([pscustomobject][ordered]@{ Node = $n; Log = $e.Log; Time = $e.Time; Status = $(if ($e.Severity -match 'Critical') { 'FAIL' } else { 'WARN' }); Severity = $e.Severity; Detail = $e.Message }) }
        if ($crit.Count) {
            Add-Result 'BMC' 'BMC event log (30 days)' $n 'WARN' ($crit.Count.ToString() + ' critical, ' + $warn.Count + ' warning. Latest critical: ' + $crit[0].Message) 'Review the BMC Log sheet (IML/SEL/Lifecycle) and clear or resolve hardware events.'
        } elseif ($warn.Count) {
            Add-Result 'BMC' 'BMC event log (30 days)' $n 'INFO' ($warn.Count.ToString() + ' warning entries') 'Review the BMC Log sheet.'
        } else {
            Add-Result 'BMC' 'BMC event log (30 days)' $n 'PASS' 'No critical or warning entries'
        }

        $items = @(Get-RedfishFirmware -Address $addr)
        foreach ($it in $items) {
            $Firmware.Add([pscustomobject][ordered]@{ Node = $n; Source = 'Redfish'; Component = $it.Component; Version = $it.Version; Detail = $it.Id; Consistent = '' })
        }
        if ($items.Count) { Add-Result 'Firmware' 'Redfish firmware inventory' $n 'PASS' ($items.Count.ToString() + ' components read from ' + $addr) }
        else { Add-Result 'Firmware' 'Redfish firmware inventory' $n 'INFO' 'BMC did not return a firmware inventory.' }
    } catch {
        $row.Notes = $_.Exception.Message
        Add-Result 'BMC' 'Redfish query' $n 'WARN' ('Redfish query failed: ' + $_.Exception.Message) 'Check the BMC credential (read-only account is enough).'
    }
    if ($row.Type -and $row.Firmware -like ($row.Type + '*')) { $row.Firmware = $row.Firmware.Substring($row.Type.Length).Trim() }
    $BmcRows.Add([pscustomobject]$row)
    $BmcByNode[$n] = [pscustomobject]$row
}
foreach ($r in $BmcRows) { if (-not $BmcByNode.ContainsKey($r.Node)) { $BmcByNode[$r.Node] = $r } }

# BMC firmware should match across identical nodes
$bmcFw = @($BmcRows | Where-Object { $_.Firmware } | ForEach-Object { $_.Firmware } | Sort-Object -Unique)
if ($bmcFw.Count -gt 1) {
    Add-Result 'BMC' 'BMC firmware matches across nodes' 'Cluster' 'WARN' ((@($BmcRows | ForEach-Object { $_.Node + '=' + $_.Firmware })) -join ', ') 'Update all BMCs to the same (latest available) firmware.'
} elseif ($bmcFw.Count -eq 1 -and $BmcRows.Count -gt 1) {
    Add-Result 'BMC' 'BMC firmware matches across nodes' 'Cluster' 'PASS' $bmcFw[0]
}
if (-not $BmcCredential -and @($BmcRows | Where-Object { $_.Reachable -eq 'Yes' }).Count) {
    Add-Result 'BMC' 'BMC health, PSU, fans and event log' 'Cluster' 'INFO' 'BMC found and reachable; detailed health not collected.' 'Re-run with -BmcCredential (Get-Credential) - a read-only BMC account is sufficient.'
}

function Set-Consistency($List, [string[]]$GroupKeys, [string]$Category, [string]$CheckName, [string]$Fix) {
    $groups = $List | Group-Object -Property $GroupKeys
    foreach ($g in $groups) {
        $nodesIn  = @($g.Group | ForEach-Object { $_.Node } | Sort-Object -Unique)
        $versions = @($g.Group | ForEach-Object { [string]$_.Version } | Sort-Object -Unique)
        $flag = 'Yes'
        if ($nodesIn.Count -lt 2 -and $GroupKeys -notcontains 'Model') { $flag = 'n/a' }
        if ($versions.Count -gt 1) { $flag = 'No' }
        foreach ($item in $g.Group) { $item.Consistent = $flag }
        if ($flag -eq 'No') {
            $detail = (($g.Group | Group-Object Version | ForEach-Object { $_.Name + ' on ' + ((@($_.Group | ForEach-Object { $_.Node } | Sort-Object -Unique)) -join ',') }) -join ' | ')
            Add-Result $Category $CheckName 'Cluster' 'WARN' ($g.Name + ': ' + $detail) $Fix
        }
    }
}

$fwOs   = @($Firmware | Where-Object { $_.Source -ne 'Disk' })
$fwDisk = @($Firmware | Where-Object { $_.Source -eq 'Disk' })
if ($fwOs.Count)   { Set-Consistency $fwOs   @('Source', 'Component') 'Firmware' 'Firmware version mismatch' 'Bring all nodes to the same vendor firmware baseline before upgrading.' }
if ($fwDisk.Count) {
    # Disks: group by model only
    foreach ($g in ($fwDisk | Group-Object Component)) {
        $versions = @($g.Group | ForEach-Object { $_.Version } | Sort-Object -Unique)
        $flag = 'Yes'
        if ($versions.Count -gt 1) { $flag = 'No' }
        foreach ($item in $g.Group) { $item.Consistent = $flag }
        if ($flag -eq 'No') {
            Add-Result 'Firmware' 'Disk firmware mismatch' 'Cluster' 'WARN' ($g.Name + ': ' + ($versions -join ', ')) 'Update drive firmware to a single validated version (vendor tool or Update-StorageFirmware, one node at a time).'
        }
    }
}
if ($Drivers.Count) { Set-Consistency $Drivers.ToArray() @('Type', 'Device') 'Drivers' 'Driver version mismatch' 'Install the same driver version on all nodes (vendor OS-certified bundle).' }

if (@($Results | Where-Object { $_.Check -match 'mismatch' }).Count -eq 0 -and $Nodes.Count -gt 1) {
    Add-Result 'Consistency' 'Driver / firmware versions match' 'Cluster' 'PASS' 'No version differences detected between nodes.'
}

# ---------------------------------------------------------------------------
# Optional cluster validation
# ---------------------------------------------------------------------------
if ($RunValidation -and $cl) {
    Write-Step 'Running Test-Cluster (this takes several minutes)'
    try {
        $reportBase = [System.IO.Path]::ChangeExtension($OutputPath, $null).TrimEnd('.') + '_Validation'
        $sb = {
            param($report)
            Import-Module FailoverClusters
            $r = Test-Cluster -Include 'Inventory', 'Network', 'System Configuration', 'Storage Spaces Direct' -ReportName $report -WarningAction SilentlyContinue
            $r.FullName
        }
        $remoteReport = 'C:\Windows\Cluster\Reports\S2DReadiness_' + (Get-Date -Format 'yyyyMMdd-HHmm')
        $path = Invoke-Remote -ComputerName $ClusterName -ScriptBlock $sb -ArgumentList $remoteReport
        Add-Result 'Validation' 'Test-Cluster' 'Cluster' 'INFO' ('Report written on ' + $ClusterName + ': ' + $path) ('Open the report and review every warning/failure. Local copy target: ' + $reportBase)
    } catch {
        Add-Result 'Validation' 'Test-Cluster' 'Cluster' 'WARN' ('Test-Cluster failed: ' + $_.Exception.Message) 'Run Test-Cluster manually from a node.'
    }
}

# ---------------------------------------------------------------------------
# Build workbook
# ---------------------------------------------------------------------------
Write-Step 'Building report data'
$sorted = @($Results | Sort-Object @{ Expression = { $SevRank[$_.Status] } }, Category, Node, Check)
$cFail = @($Results | Where-Object Status -eq 'FAIL').Count
$cWarn = @($Results | Where-Object Status -eq 'WARN').Count
$cInfo = @($Results | Where-Object Status -eq 'INFO').Count
$cPass = @($Results | Where-Object Status -eq 'PASS').Count

$verdict = 'READY'
if ($cFail -gt 0) { $verdict = 'NOT READY - resolve FAIL items' }
elseif ($cWarn -gt 0) { $verdict = 'READY WITH WARNINGS - review WARN items' }

$summary = New-Object System.Collections.Generic.List[object]
function Add-Sum($k, $v, $s = '') { $summary.Add([pscustomobject][ordered]@{ Item = $k; Value = $v; Status = $s }) }
$vStatus = 'PASS'
if ($cFail -gt 0) { $vStatus = 'FAIL' } elseif ($cWarn -gt 0) { $vStatus = 'WARN' }
Add-Sum 'Verdict' $verdict $vStatus
$topFails = @($sorted | Where-Object { $_.Status -eq 'FAIL' })
$i = 0
foreach ($tf in $topFails) { $i++; Add-Sum ('Blocker ' + $i) ('[' + $tf.Node + '] ' + $tf.Check + ' - ' + $tf.Detail) 'FAIL' }
Add-Sum 'Cluster' $(if ($cl) { $cl.Name } else { $ClusterName })
Add-Sum 'Nodes' ($NodeList -join ', ')
Add-Sum 'Target OS' ('Windows Server ' + $TargetVersion + $(if ($OsLife.ContainsKey([string]$TargetVersion) -and $OsLife[[string]$TargetVersion].ExtendedEnd) { ' (mainstream to ' + $OsLife[[string]$TargetVersion].MainstreamEnd.ToString('dd/MM/yyyy') + ', security updates to ' + $OsLife[[string]$TargetVersion].ExtendedEnd.ToString('dd/MM/yyyy') + ')' } else { '' }))
Add-Sum 'Catalogue' $CatalogueInfo
Add-Sum 'Upgrade path' $(if (Get-Variable UpgradePath -Scope Script -ErrorAction SilentlyContinue) { $script:UpgradePath } else { 'Unknown' })
foreach ($n in $nodeData.Keys) { Add-Sum ('OS - ' + $n) ($nodeData[$n].OSCaption + ' ' + $nodeData[$n].Build + '.' + $nodeData[$n].UBR) }
foreach ($n in $nodeData.Keys) { Add-Sum ('Hardware - ' + $n) ($nodeData[$n].Manufacturer + ' ' + $nodeData[$n].Model + ', BIOS ' + $nodeData[$n].BiosVersion) }
Add-Sum 'Witness' $(if ($cl -and $cl.WitnessName) { $cl.WitnessType + ' - ' + $cl.WitnessState } else { 'None' }) $(if ($cl -and $cl.WitnessName -and $cl.WitnessState -eq 'Online') { 'PASS' } else { 'FAIL' })
if ($cl) {
    $poolTxt = (@(Get-Arr $cl.Pools) | ForEach-Object { '{0}: {1:N1} TB used of {2:N1} TB ({3}), {4}' -f $_.FriendlyName, ($_.AllocatedSize / 1TB), ($_.Size / 1TB), $_.HealthStatus, $_.Version }) -join '; '
    if ($poolTxt) { Add-Sum 'Storage pool' $poolTxt }
    Add-Sum 'Volumes' ((@(Get-Arr $cl.VirtualDisks) | ForEach-Object { '{0} ({1}, {2:N0} GB, {3})' -f $_.FriendlyName, $_.Resiliency, ($_.Size / 1GB), $_.HealthStatus }) -join '; ')
    Add-Sum 'Physical disks' ((@(Get-Arr $cl.PhysicalDisks) | Group-Object MediaType | ForEach-Object { $_.Count.ToString() + ' x ' + $_.Name }) -join ', ')
    Add-Sum 'Cluster functional level' $cl.FunctionalLevel
}
foreach ($r in $BmcRows) { Add-Sum ('BMC - ' + $r.Node) (((@($r.Vendor, $r.Type, $r.Firmware) | Where-Object { $_ }) -join ' ') + $(if ($r.Address) { ' @ ' + $r.Address } else { ' (not found)' }) + $(if ($r.SystemHealth) { ', health ' + $r.SystemHealth } else { '' })) }
$vmTotal = 0; foreach ($nd in $Nodes) { $vmTotal += @(Get-Arr $nd.VMs).Count }
Add-Sum 'VMs' $vmTotal
Add-Sum 'FAIL' $cFail $(if ($cFail) { 'FAIL' } else { 'PASS' })
Add-Sum 'WARN' $cWarn $(if ($cWarn) { 'WARN' } else { 'PASS' })
Add-Sum 'INFO' $cInfo 'INFO'
Add-Sum 'PASS' $cPass 'PASS'
Add-Sum 'Run by' ($env:USERDOMAIN + '\' + $env:USERNAME + ' on ' + $env:COMPUTERNAME)
Add-Sum 'Run at' $started.ToString('yyyy-MM-dd HH:mm')
Add-Sum 'Duration' ('{0:N0} s' -f ((Get-Date) - $started).TotalSeconds)
Add-Sum 'Disclaimer' $Disclaimer

$nicRows = New-Object System.Collections.Generic.List[object]
$vmRows  = New-Object System.Collections.Generic.List[object]
$nodeRows = New-Object System.Collections.Generic.List[object]
foreach ($n in $nodeData.Keys) {
    $d = $nodeData[$n]
    foreach ($nic in @(Get-Arr $d.Nics)) {
        $sw = @($d.VSwitches | Where-Object { ($_.Members -split '; ') -contains $nic.InterfaceDescription } | ForEach-Object { $_.Name }) -join ', '
        $nicRows.Add([pscustomobject][ordered]@{
            Node = $n; Adapter = $nic.Name; Description = $nic.InterfaceDescription; Status = $(if ($nic.Status -eq 'Up') { 'PASS' } else { 'INFO' })
            LinkState = $nic.Status; LinkSpeed = $nic.LinkSpeed; RDMA = $(if ($nic.RdmaEnabled) { 'Enabled' } elseif ($nic.RdmaCapable) { 'Disabled' } else { '-' })
            RdmaTech = $nic.RdmaTech; vSwitch = $sw; DriverProvider = $nic.DriverProvider; DriverVersion = $nic.DriverVersion
        })
    }
    foreach ($vm in @(Get-Arr $d.VMs)) {
        $vmRows.Add([pscustomobject][ordered]@{ Node = $n; Name = $vm.Name; State = $vm.State; Clustered = $vm.IsClustered; Version = $vm.Version; Gen = $vm.Generation; vCPU = $vm.vCPU; MemoryGB = $vm.MemoryGB; DynamicMem = $vm.DynamicMemory; Uptime = $vm.Uptime; Switches = $vm.Switches; Path = $vm.ConfigPath; Disks = $vm.Disks; Dvd = $vm.Dvd })
    }
    $nodeRows.Add([pscustomobject][ordered]@{
        Node = $n; Manufacturer = $d.Manufacturer; Model = $d.Model; Serial = $d.Serial; CPU = $d.CPU; Sockets = $d.Sockets; Cores = $d.Cores; MemoryGB = $d.MemoryGB
        OS = $d.OSCaption; Build = ([string]$d.Build + '.' + $d.UBR); Edition = $d.EditionID; InstallType = $d.InstallationType; Language = $d.InstallLanguage
        BIOS = $d.BiosVersion; TPM = $d.TpmSpec; SecureBoot = $d.SecureBoot; CredentialGuard = $d.CredentialGuard; BitLocker = $d.BitLocker
        CFreeGB = $d.CFreeGB; LastPatch = $d.LastPatchDate; LastBoot = $d.LastBoot; LMAuth = $(if ($d.VMHost) { $d.VMHost.MigrationAuth } else { '' }); PowerPlan = $d.PowerPlan; Features = $d.Features
    })
}

$diskRows = @()
if ($cl) {
    $diskRows = @($cl.PhysicalDisks | Sort-Object Node, Usage, FriendlyName | ForEach-Object {
        [pscustomobject][ordered]@{
            Node = $_.Node; Name = $_.FriendlyName; Serial = $_.SerialNumber; Model = $_.Model; MediaType = $_.MediaType; Bus = $_.BusType
            Usage = $_.Usage; Status = $(if ($_.HealthStatus -eq 'Healthy' -and $_.OperationalStatus -eq 'OK') { 'PASS' } else { 'FAIL' })
            Health = $_.HealthStatus; OperationalStatus = $_.OperationalStatus; Firmware = $_.FirmwareVersion; SizeGB = [math]::Round($_.Size / 1GB, 0)
        }
    })
}

$sheets = [ordered]@{}
$sheets['Summary']  = $summary.ToArray()
$sheets['Checks']   = $sorted
$sheets['Firmware'] = @($Firmware | Sort-Object Source, Component, Node)
$sheets['Drivers']  = @($Drivers | Sort-Object Type, Device, Node)
$sheets['Disks']    = $diskRows
$sheets['Network']  = $nicRows.ToArray()
$sheets['VMs']      = $vmRows.ToArray()
$sheets['Nodes']    = $nodeRows.ToArray()

# Reference / capture sheets
$hostNet = New-Object System.Collections.Generic.List[object]
$ipRows  = New-Object System.Collections.Generic.List[object]
$swRows  = New-Object System.Collections.Generic.List[object]
$hfRows  = New-Object System.Collections.Generic.List[object]
$evRows  = New-Object System.Collections.Generic.List[object]
foreach ($n in $nodeData.Keys) {
    $d = $nodeData[$n]
    foreach ($x in @(Get-Arr $d.HostVnics)) { $hostNet.Add([pscustomobject][ordered]@{ Node = $n; vNIC = $x.Name; Switch = $x.Switch; VlanMode = $x.VlanMode; Vlan = $x.Vlan; RDMA = $x.RDMA; TeamMapping = $x.TeamMapping; IPs = $x.IPs; MAC = $x.Mac }) }
    foreach ($x in @(Get-Arr $d.IpConfig)) { $ipRows.Add([pscustomobject][ordered]@{ Node = $n; Interface = $x.Interface; Description = $x.Description; IPv4 = $x.IPv4; Gateway = $x.Gateway; DNS = $x.DNS }) }
    foreach ($x in @(Get-Arr $d.Software)) { $swRows.Add([pscustomobject][ordered]@{ Node = $n; Name = $x.Name; Version = $x.Version; Publisher = $x.Publisher; Installed = $x.Installed }) }
    foreach ($x in @(Get-Arr $d.Hotfixes)) { $hfRows.Add([pscustomobject][ordered]@{ Node = $n; KB = $x.KB; Description = $x.Description; InstalledOn = $x.InstalledOn }) }
    foreach ($x in @(Get-Arr $d.Events)) { $evRows.Add([pscustomobject][ordered]@{ Node = $n; Time = $x.Time; Log = $x.Log; Id = $x.Id; Level = $x.Level; Detail = $x.Message }) }
}

$clusterRows = New-Object System.Collections.Generic.List[object]
$volRows     = New-Object System.Collections.Generic.List[object]
if ($cl) {
    foreach ($x in @(Get-Arr $cl.Networks)) { $clusterRows.Add([pscustomobject][ordered]@{ Section = 'Network'; Name = $x.Name; Value = ($x.Address + '/' + $x.Mask + ', role ' + $x.Role + ', metric ' + $x.Metric); Status = $(if ($x.State -eq 'Up') { 'PASS' } else { 'FAIL' }) }) }
    foreach ($x in @(Get-Arr $cl.NetInterfaces)) { $clusterRows.Add([pscustomobject][ordered]@{ Section = 'Interface'; Name = ($x.Node + ' - ' + $x.Adapter); Value = ($x.Address + ' on ' + $x.Network); Status = $(if ($x.State -eq 'Up') { 'PASS' } else { 'FAIL' }) }) }
    $clusterRows.Add([pscustomobject][ordered]@{ Section = 'Quorum'; Name = 'Quorum type'; Value = $cl.QuorumType; Status = '' })
    $clusterRows.Add([pscustomobject][ordered]@{ Section = 'Quorum'; Name = 'Witness'; Value = $(if ($cl.WitnessName) { $cl.WitnessType + ' ' + $cl.WitnessPath + $cl.WitnessAccount + ' (' + $cl.WitnessState + ')' } else { 'None' }); Status = $(if ($cl.WitnessName -and $cl.WitnessState -eq 'Online') { 'PASS' } else { 'FAIL' }) })
    foreach ($x in @(Get-Arr $cl.Nodes)) { $clusterRows.Add([pscustomobject][ordered]@{ Section = 'Node'; Name = $x.Name; Value = ($x.State + ', build ' + $x.Build + ', vote ' + $x.NodeWeight + '/' + $x.DynamicWeight); Status = $(if ($x.State -eq 'Up') { 'PASS' } else { 'WARN' }) }) }
    foreach ($x in @(Get-NetworkFunctions $cl $nodeData)) { $clusterRows.Add([pscustomobject][ordered]@{ Section = 'Network function'; Name = $x.Name; Value = ($x.Functions -join ', '); Status = $(if ($x.Net.State -eq 'Up') { '' } else { 'WARN' }) }) }
    foreach ($x in @(Get-Arr $cl.PoolSettings)) { $clusterRows.Add([pscustomobject][ordered]@{ Section = 'Pool setting'; Name = $x.Setting; Value = $x.Value; Status = $(if ($x.Setting -eq 'RetireMissingPhysicalDisks' -and $x.Value -eq 'Always') { 'FAIL' } else { '' }) }) }
    foreach ($x in @(Get-Arr $cl.ResiliencySettings)) { $clusterRows.Add([pscustomobject][ordered]@{ Section = 'Resiliency setting'; Name = $x.Name; Value = ('copies ' + $x.Copies + ', tolerates ' + $x.Redundancy + ', columns ' + $x.Columns + ', interleave ' + [math]::Round([double]$x.Interleave / 1KB, 0) + ' KB'); Status = '' }) }
    foreach ($x in @(Get-Arr $cl.Settings)) { $clusterRows.Add([pscustomobject][ordered]@{ Section = 'Setting'; Name = $x.Setting; Value = $x.Value; Status = '' }) }

    foreach ($v in @(Get-Arr $cl.VirtualDisks)) {
        $csv = @(Get-Arr $cl.Csv | Where-Object { $_.Name -match [regex]::Escape($v.FriendlyName) })
        $c0 = $null; if ($csv.Count) { $c0 = $csv[0] }
        $volRows.Add([pscustomobject][ordered]@{
            Volume = $v.FriendlyName; Status = $(if ($v.HealthStatus -eq 'Healthy' -and $v.OperationalStatus -eq 'OK') { 'PASS' } else { 'FAIL' })
            Health = $v.HealthStatus; Operational = $v.OperationalStatus; Resiliency = $v.Resiliency; Copies = $v.Copies
            Provisioning = $v.Provisioning; SizeGB = [math]::Round($v.Size / 1GB, 0); FootprintGB = [math]::Round($v.Footprint / 1GB, 0)
            CSV = $(if ($c0) { $c0.Name } else { '' }); Path = $(if ($c0) { $c0.Path } else { '' }); Owner = $(if ($c0) { $c0.Owner } else { '' })
            FileSystem = $(if ($c0) { $c0.FileSystem } else { '' }); FreeGB = $(if ($c0) { [math]::Round($c0.Free / 1GB, 0) } else { '' })
            Format = ''; AllocUnitKB = ''; Label = ''
            FaultDomain = $v.FaultDomain; Tolerates = $v.Redundancy; Columns = $v.Columns; InterleaveKB = [math]::Round($v.Interleave / 1KB, 0)
            WriteCacheGB = [math]::Round($v.WriteCache / 1GB, 1); Tiers = $v.Tiers
        })
        $vinf = @(Get-Arr $cl.VolumeInfo | Where-Object { $_.VirtualDisk -eq $v.FriendlyName })
        if ($vinf.Count) {
            $last = $volRows[$volRows.Count - 1]
            $last.Format = $vinf[0].FileSystem; $last.Label = $vinf[0].FsLabel
            if ($vinf[0].AllocationUnit) { $last.AllocUnitKB = [int]$vinf[0].AllocationUnit / 1024 }
        }
    }
    foreach ($f in @(Get-Arr $cl.HealthFaults)) {
        $clusterRows.Add([pscustomobject][ordered]@{ Section = 'Health fault'; Name = $f.FaultType; Value = ($f.Object + ' - ' + $f.Reason); Status = 'FAIL' })
    }
}

$partRows = New-Object System.Collections.Generic.List[object]
foreach ($n in $nodeData.Keys) {
    foreach ($x in @(Get-Arr $nodeData[$n].Partitions)) {
        $partRows.Add([pscustomobject][ordered]@{ Node = $n; Disk = $x.Disk; DiskName = $x.DiskName; Bus = $x.Bus; Style = $x.Style; DiskGB = $x.DiskGB
            Boot = $x.Boot; Partition = $x.Partition; Type = $x.Type; Letter = $x.Letter; SizeGB = $x.SizeGB; FileSystem = $x.FileSystem; Label = $x.Label; FreeGB = $x.FreeGB; AllocUnit = $x.AllocUnit; Health = $x.Health })
    }
}
$sheets['Partitions']  = $partRows.ToArray()
$sheets['BMC']         = $BmcRows.ToArray()
$sheets['BMC Log']     = @($BmcLog | Sort-Object Time -Descending)
$sheets['Log']         = $CollectLog.ToArray()
$sheets['Cluster']     = $clusterRows.ToArray()
$sheets['Volumes']     = $volRows.ToArray()
$sheets['HostNetwork'] = $hostNet.ToArray()
$sheets['IPConfig']    = $ipRows.ToArray()
$sheets['Software']    = $swRows.ToArray()
$sheets['Hotfixes']    = $hfRows.ToArray()
$sheets['Events']      = @($evRows | Sort-Object Time -Descending)

Write-Step ('Writing workbook: ' + $OutputPath)
$tw = Get-Date
try {
    Export-Xlsx -Path $OutputPath -Sheets $sheets
    Write-Step ('Workbook written ({0:N1} s)' -f ((Get-Date) - $tw).TotalSeconds)
} catch {
    Write-Host ('[!] Workbook export failed: ' + $_.Exception.Message) -ForegroundColor Red
}

# Sizing export for the S2D Space Planner / Server Sizer
$SizingJson = $null; $SizingPath = $null
if ($cl) {
    try {
        $SizingJson = (New-SizingExport $cl $nodeData $Results) | ConvertTo-Json -Depth 8
        $SizingPath = [System.IO.Path]::ChangeExtension($OutputPath, $null).TrimEnd('.') + '-sizing.json'
        [System.IO.File]::WriteAllText($SizingPath, $SizingJson, (New-Object System.Text.UTF8Encoding $false))
        Write-Step ('Sizing export written: ' + $SizingPath)
    } catch {
        Write-Host ('[!] Sizing export failed: ' + $_.Exception.Message) -ForegroundColor Yellow
        $SizingJson = $null; $SizingPath = $null
    }
}

$HtmlPath = $null
if (-not $NoHtml) {
    $HtmlPath = [System.IO.Path]::ChangeExtension($OutputPath, '.html')
    $clName = $ClusterName
    if ($cl) { $clName = $cl.Name }
    Write-Step 'Writing HTML report'
    $tw = Get-Date
    $diag = @('', '', '', '', ''); $diagT = @('Cluster topology', 'Storage stack (disks > pool > mirror > volume > CSV > VMs)', 'Volume resiliency layout (where each copy lives, what it survives)', 'Physical disks per node', 'Local disks and partitions (non-S2D)')
    if ($cl) {
        try { $diag[0] = New-TopologySvg $cl $nodeData } catch { Write-Host ('[!] Topology diagram failed: ' + $_.Exception.Message) -ForegroundColor Yellow }
        try { $diag[1] = New-StackSvg $cl $nodeData } catch { Write-Host ('[!] Storage stack diagram failed: ' + $_.Exception.Message) -ForegroundColor Yellow }
        try { $diag[2] = New-ResiliencySvg $cl } catch { Write-Host ('[!] Resiliency diagram failed: ' + $_.Exception.Message) -ForegroundColor Yellow }
        try { $diag[3] = New-StorageSvg $cl } catch { Write-Host ('[!] Disk diagram failed: ' + $_.Exception.Message) -ForegroundColor Yellow }
    }
    try { $diag[4] = New-PartitionSvg $nodeData } catch { Write-Host ('[!] Partition diagram failed: ' + $_.Exception.Message) -ForegroundColor Yellow }
    try {
    Export-HtmlReport -Path $HtmlPath -Sheets $sheets -Title ('S2D upgrade readiness - ' + $clName + ' -> Windows Server ' + $TargetVersion) `
        -Verdict $verdict -VerdictStatus $vStatus -Fail $cFail -Warn $cWarn -Info $cInfo -Pass $cPass -Facts $summary.ToArray() -Diagrams $diag -DiagramTitles $diagT -SizingJson $SizingJson
        Write-Step ('HTML report written ({0:N1} s)' -f ((Get-Date) - $tw).TotalSeconds)
    } catch {
        Write-Host ('[!] HTML export failed: ' + $_.Exception.Message) -ForegroundColor Red
        $HtmlPath = $null
    }
}

# ---------------------------------------------------------------------------
# Console summary
# ---------------------------------------------------------------------------
Write-Host ''
$col = 'Green'
if ($cFail) { $col = 'Red' } elseif ($cWarn) { $col = 'Yellow' }
Write-Host ('Verdict : ' + $verdict) -ForegroundColor $col
Write-Host ('Path    : ' + $(if (Get-Variable UpgradePath -Scope Script -ErrorAction SilentlyContinue) { $script:UpgradePath } else { 'Unknown' }))
Write-Host ('Results : {0} FAIL, {1} WARN, {2} INFO, {3} PASS' -f $cFail, $cWarn, $cInfo, $cPass)
foreach ($r in @($sorted | Where-Object { $_.Status -eq 'FAIL' })) {
    Write-Host ('  FAIL  [' + $r.Node + '] ' + $r.Check + ': ' + $r.Detail) -ForegroundColor Red
}
Write-Host ('Report  : ' + $OutputPath) -ForegroundColor Cyan
if ($HtmlPath) { Write-Host ('HTML    : ' + $HtmlPath) -ForegroundColor Cyan }
