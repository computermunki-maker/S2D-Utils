<#
.SYNOPSIS
    Fix the warnings raised by Test-S2DUpgradeReadiness.ps1 that can be fixed in
    software. Plan first, then apply selected items. Vendor agnostic.

.DESCRIPTION
    Each item is detected first (NEEDED / OK / MANUAL) and only changed when you ask
    for it with -Apply -Item <names>. Items:

      SAFE (online, no downtime)
        PowerPlan        High performance power plan on every node
        UnusedNics       Disable disconnected physical NICs that are not in a vSwitch
                         (removes dead cluster networks such as 'role None / Down'
                         and the APIPA addresses). Re-enable if you cable them later.
        FeatureParity    Install management features present on one node but missing
                         on another (GPMC, RSAT-*). Never removes anything.
        Witness          Configure a cloud or file share witness
                         (-CloudWitnessAccount/-CloudWitnessKey or -FileShareWitness)

      OPTIONAL (change behaviour - read the notes)
        LiveMigrationKerberos  Kerberos constrained delegation between nodes (cifs +
                         Microsoft Virtual System Migration Service) and Kerberos as
                         the Hyper-V migration auth. Needs the ActiveDirectory module
                         and rights to edit the node computer objects.
        DisableCau       Disable the Cluster-Aware Updating self-updating role (use if
                         another patch tool, e.g. an RMM, already patches the nodes).
        SmbConstraint    Keep node-to-node SMB (S2D, CSV) on the storage networks only.
                         Trade-off: no fallback to the management network if both
                         storage links fail.
        StaleRoles       Remove VM cluster roles whose VM no longer exists on any node.

      DOWNTIME-FREE BUT DISRUPTIVE
        RollingReboot    Drain, storage-maintenance, reboot, resume each OTHER node in
                         turn, waiting for resync. Clears pending reboots. The node you
                         run it from is skipped - run again from another node.

    Items that need hardware, firmware or a console are listed as MANUAL with steps.

.EXAMPLE
    .\Invoke-S2DRemediation.ps1
    Plan: shows what each item would change. Changes nothing.

.EXAMPLE
    .\Invoke-S2DRemediation.ps1 -Apply -Item PowerPlan, UnusedNics, FeatureParity

.EXAMPLE
    .\Invoke-S2DRemediation.ps1 -Apply -Item Witness -CloudWitnessAccount mystorageacct -CloudWitnessKey '<key>'

.NOTES
    Run on a cluster node, elevated. Pure ASCII, Windows PowerShell 5.1 compatible.
    Cluster cmdlets are always run locally (never inside remote sessions).

DISCLAIMER
    This script is provided "AS IS" without warranty of any kind, express or implied.
    It changes cluster, network and Active Directory configuration when -Apply is used.
    Run the plan first, take backups and follow your change management process. The
    author accepts no liability for any loss, damage or downtime arising from its use.
#>
#Requires -Version 5.1
[CmdletBinding()]
param(
    [switch]$Apply,
    [ValidateSet('PowerPlan', 'UnusedNics', 'FeatureParity', 'Witness', 'LiveMigrationKerberos', 'DisableCau', 'SmbConstraint', 'StaleRoles', 'RollingReboot')]
    [string[]]$Item,
    [string]$CloudWitnessAccount,
    [string]$CloudWitnessKey,
    [string]$FileShareWitness,
    [string]$LogPath = (Get-Location).Path,
    [int]$StorageJobTimeoutMin = 240
)

$ErrorActionPreference = 'Stop'
$script:Log = Join-Path $LogPath ('S2D-Remediation_' + (Get-Date -Format 'yyyyMMdd-HHmmss') + '.log')
$HighPerfGuid = '8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c'

function Write-Log([string]$Message, [ValidateSet('INFO', 'OK', 'WARN', 'ERROR', 'STEP', 'NEEDED', 'MANUAL')][string]$Level = 'INFO') {
    Add-Content -Path $script:Log -Value ((Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + ' [' + $Level + '] ' + $Message) -Encoding ASCII
    $c = @{ INFO = 'Gray'; OK = 'Green'; WARN = 'Yellow'; ERROR = 'Red'; STEP = 'Cyan'; NEEDED = 'Magenta'; MANUAL = 'DarkYellow' }[$Level]
    if ($Level -eq 'STEP') { Write-Host ''; Write-Host ('=== ' + $Message + ' ===') -ForegroundColor $c } else { Write-Host ('[' + $Level + '] ' + $Message) -ForegroundColor $c }
}
function Confirm-Typed([string]$Prompt, [string]$Expected) {
    Write-Host $Prompt -ForegroundColor Yellow
    $a = Read-Host ('Type ' + $Expected + ' to continue')
    if ($a -cne $Expected) { Write-Log 'Not confirmed - skipped.' 'WARN'; return $false }
    return $true
}
function Want([string]$Name) { return ($Apply -and $Item -contains $Name) }
function Short([string]$n) { return $n.Split('.')[0].ToUpperInvariant() }

$Nodes = @(Get-ClusterNode | ForEach-Object { $_.Name })
$Domain = (Get-CimInstance Win32_ComputerSystem).Domain
$Local = $env:COMPUTERNAME
$Summary = New-Object System.Collections.Generic.List[object]
function Add-Sum([string]$Name, [string]$State, [string]$Detail) { $Summary.Add([pscustomobject]@{ Item = $Name; State = $State; Detail = $Detail }) }

function Wait-StorageJobs([string]$Why) {
    $deadline = (Get-Date).AddMinutes($StorageJobTimeoutMin); $first = $true
    while ($true) {
        $jobs = @(Get-StorageJob | Where-Object { [string]$_.JobState -ne 'Completed' })
        if ($jobs.Count -eq 0) { if (-not $first) { Write-Log 'Storage jobs complete.' 'OK' }; return }
        if ($first) { Write-Log ('Waiting for storage jobs (' + $Why + ')...') 'INFO'; $first = $false }
        Write-Host ('    ' + (Get-Date -Format 'HH:mm:ss') + '  ' + (($jobs | ForEach-Object { $_.Name + ' ' + $_.PercentComplete + '%' }) -join ', ')) -ForegroundColor DarkGray
        if ((Get-Date) -gt $deadline) { throw ('Storage jobs still running after ' + $StorageJobTimeoutMin + ' minutes.') }
        Start-Sleep -Seconds 30
    }
}
function Test-ClusterHealthy {
    # Everything that must be true before a node may go down
    $p = @()
    foreach ($n in @(Get-ClusterNode)) { if ([string]$n.State -ne 'Up') { $p += ($n.Name + ' is ' + $n.State) } }
    foreach ($v in @(Get-VirtualDisk)) {
        $op = (@($v.OperationalStatus) | ForEach-Object { [string]$_ }) -join ','
        if ([string]$v.HealthStatus -ne 'Healthy' -or $op -ne 'OK') { $p += ($v.FriendlyName + ' is ' + $v.HealthStatus + '/' + $op) }
    }
    foreach ($fd in @(Get-StorageFaultDomain -Type StorageScaleUnit)) {
        $op = (@($fd.OperationalStatus) | ForEach-Object { [string]$_ }) -join ','
        if ($op -ne 'OK') { $p += ('fault domain ' + $fd.FriendlyName + ' is ' + $op) }
    }
    foreach ($d in @(Get-StoragePool -IsPrimordial $false | Get-PhysicalDisk)) {
        $op = (@($d.OperationalStatus) | ForEach-Object { [string]$_ }) -join ','
        if ([string]$d.HealthStatus -ne 'Healthy' -or $op -ne 'OK') { $p += ('disk ' + $d.FriendlyName + ' SN ' + $d.SerialNumber + ' is ' + $d.HealthStatus + '/' + $op) }
    }
    $jobs = @(Get-StorageJob | Where-Object { [string]$_.JobState -ne 'Completed' })
    if ($jobs.Count) { $p += ('storage jobs running: ' + (($jobs | ForEach-Object { $_.Name + ' ' + $_.PercentComplete + '%' }) -join ', ')) }
    return $p
}

function Wait-StorageSettled([string]$Why, [int]$MinMinutes = 5, [int]$StableChecks = 3) {
    # Resync jobs only appear a minute or two after a node's disks return, so "no jobs right now" is NOT proof of
    # health. Wait a minimum time, then require a fully healthy state on several consecutive checks a minute apart.
    Write-Log ('Waiting for storage to settle (' + $Why + '): at least ' + $MinMinutes + ' min, then ' + $StableChecks + ' consecutive healthy checks 60 s apart.') 'INFO'
    $start = Get-Date
    $deadline = $start.AddMinutes($StorageJobTimeoutMin)
    $ok = 0
    while ($true) {
        $p = @(Test-ClusterHealthy)
        $elapsed = ((Get-Date) - $start).TotalMinutes
        if ($p.Count -eq 0) { $ok++ } else { $ok = 0 }
        Write-Host ('    ' + (Get-Date -Format 'HH:mm:ss') + '  ' + $(if ($p.Count) { $p -join '; ' } else { 'healthy (' + $ok + '/' + $StableChecks + ')' })) -ForegroundColor DarkGray
        if ($ok -ge $StableChecks -and $elapsed -ge $MinMinutes) { Write-Log 'Storage settled: all nodes Up, all fault domains/disks/volumes OK, no jobs.' 'OK'; return }
        if ((Get-Date) -gt $deadline) { throw ('Storage did not settle within ' + $StorageJobTimeoutMin + ' minutes: ' + ($p -join '; ')) }
        Start-Sleep -Seconds 60
    }
}

Write-Host ''
Write-Host 'S2D remediation - plan by default; -Apply -Item <names> makes changes. Provided AS IS, no warranty.' -ForegroundColor Yellow
Write-Log ('Nodes: ' + ($Nodes -join ', ') + '. Mode: ' + $(if ($Apply) { 'APPLY ' + ($Item -join ', ') } else { 'PLAN' }) + '. Run on ' + $Local) 'INFO'
if ($Apply -and -not $Item) { throw 'Use -Item to say which items to apply.' }

# ---------------------------------------------------------------------------
Write-Log 'PowerPlan' 'STEP'
$pp = @{}
foreach ($n in $Nodes) {
    $pp[$n] = Invoke-Command -ComputerName $n -ScriptBlock { (Get-CimInstance -Namespace root\cimv2\power -ClassName Win32_PowerPlan -Filter 'IsActive=True').ElementName }
}
$ppNeed = @($Nodes | Where-Object { $pp[$_] -notmatch 'High performance|Ultimate' })
if ($ppNeed.Count -eq 0) { Write-Log 'All nodes on High performance.' 'OK'; Add-Sum 'PowerPlan' 'OK' '' }
else {
    Write-Log ('Not High performance: ' + (($ppNeed | ForEach-Object { $_ + ' (' + $pp[$_] + ')' }) -join ', ')) 'NEEDED'
    if (Want 'PowerPlan') {
        foreach ($n in $ppNeed) { Invoke-Command -ComputerName $n -ArgumentList $HighPerfGuid -ScriptBlock { param($g) powercfg /setactive $g | Out-Null } }
        foreach ($n in $ppNeed) { $now = Invoke-Command -ComputerName $n -ScriptBlock { (Get-CimInstance -Namespace root\cimv2\power -ClassName Win32_PowerPlan -Filter 'IsActive=True').ElementName }; Write-Log ($n + ': ' + $now) 'OK' }
        Add-Sum 'PowerPlan' 'FIXED' ($ppNeed -join ', ')
        Write-Log 'Also set the BIOS power profile to Maximum Performance (RBSU > Power Management) at the next maintenance window.' 'MANUAL'
    } else { Add-Sum 'PowerPlan' 'NEEDED' ($ppNeed -join ', ') }
}

# ---------------------------------------------------------------------------
Write-Log 'UnusedNics' 'STEP'
$nicSb = {
    $sw = @(Get-VMSwitch -ErrorAction SilentlyContinue | ForEach-Object { @($_.NetAdapterInterfaceDescriptions) } | ForEach-Object { $_ })
    foreach ($a in @(Get-NetAdapter -Physical | Where-Object { $_.Status -eq 'Disconnected' -and $sw -notcontains $_.InterfaceDescription })) {
        $ips = @(Get-NetIPAddress -InterfaceIndex $a.ifIndex -AddressFamily IPv4 -ErrorAction SilentlyContinue | ForEach-Object { $_.IPAddress })
        [pscustomobject]@{ Node = $env:COMPUTERNAME; Name = $a.Name; Description = $a.InterfaceDescription; IPs = ($ips -join ', ') }
    }
}
$unused = @(); foreach ($n in $Nodes) { $unused += @(Invoke-Command -ComputerName $n -ScriptBlock $nicSb) }
if ($unused.Count -eq 0) { Write-Log 'No disconnected, unused physical NICs enabled.' 'OK'; Add-Sum 'UnusedNics' 'OK' '' }
else {
    foreach ($u in $unused) { Write-Log ($u.Node + ': ' + $u.Name + ' (' + $u.Description + ') ' + $u.IPs) 'NEEDED' }
    $deadNets = @(Get-ClusterNetwork | Where-Object { [string]$_.State -ne 'Up' } | ForEach-Object { $_.Name + ' (' + $_.Address + ', ' + $_.State + ')' })
    if ($deadNets.Count) { Write-Log ('Dead cluster networks that should disappear afterwards: ' + ($deadNets -join ', ')) 'INFO' }
    if (Want 'UnusedNics') {
        foreach ($u in $unused) {
            Invoke-Command -ComputerName $u.Node -ArgumentList $u.Name -ScriptBlock { param($nm) Disable-NetAdapter -Name $nm -Confirm:$false }
            Write-Log ($u.Node + ': disabled ' + $u.Name) 'OK'
        }
        Start-Sleep -Seconds 20
        $still = @(Get-ClusterNetwork | Where-Object { [string]$_.State -ne 'Up' } | ForEach-Object { $_.Name })
        if ($still.Count) { Write-Log ('Cluster still lists: ' + ($still -join ', ') + '. It normally removes empty networks within a minute; re-check with Get-ClusterNetwork.') 'WARN' }
        else { Write-Log 'All remaining cluster networks are Up.' 'OK' }
        Add-Sum 'UnusedNics' 'FIXED' ($unused.Count.ToString() + ' adapters disabled')
    } else { Add-Sum 'UnusedNics' 'NEEDED' ($unused.Count.ToString() + ' adapters') }
}

# ---------------------------------------------------------------------------
Write-Log 'FeatureParity' 'STEP'
$feat = @{}
foreach ($n in $Nodes) { $feat[$n] = @(Invoke-Command -ComputerName $n -ScriptBlock { Get-WindowsFeature | Where-Object { $_.Installed } | ForEach-Object { $_.Name } }) }
$union = @($feat.Values | ForEach-Object { $_ } | Sort-Object -Unique)
$safe = '^(GPMC|RSAT.*|.*-Tools|.*-PowerShell)$'
$miss = @()
foreach ($n in $Nodes) { foreach ($f in $union) { if ($feat[$n] -notcontains $f) { $miss += [pscustomobject]@{ Node = $n; Feature = $f; Safe = ($f -match $safe) } } } }
if ($miss.Count -eq 0) { Write-Log 'Roles/features identical on all nodes.' 'OK'; Add-Sum 'FeatureParity' 'OK' '' }
else {
    foreach ($m in $miss) { Write-Log ($m.Node + ' is missing ' + $m.Feature + $(if (-not $m.Safe) { ' (role/feature - install manually after review)' } else { '' })) $(if ($m.Safe) { 'NEEDED' } else { 'MANUAL' }) }
    if (Want 'FeatureParity') {
        foreach ($g in ($miss | Where-Object Safe | Group-Object Node)) {
            $names = @($g.Group | ForEach-Object { $_.Feature })
            $r = Invoke-Command -ComputerName $g.Name -ArgumentList (, $names) -ScriptBlock { param($f) Install-WindowsFeature -Name $f -IncludeManagementTools }
            Write-Log ($g.Name + ': installed ' + ($names -join ', ') + ' (restart needed: ' + $r.RestartNeeded + ')') 'OK'
        }
        Add-Sum 'FeatureParity' 'FIXED' ((@($miss | Where-Object Safe) | ForEach-Object { $_.Node + ':' + $_.Feature }) -join ', ')
    } else { Add-Sum 'FeatureParity' 'NEEDED' ((@($miss) | ForEach-Object { $_.Node + ':' + $_.Feature }) -join ', ') }
}

# ---------------------------------------------------------------------------
Write-Log 'Witness' 'STEP'
$q = Get-ClusterQuorum
if ($q.QuorumResource) {
    Write-Log ('Witness present: ' + $q.QuorumResource.Name + ' (' + $q.QuorumResource.State + ')') 'OK'; Add-Sum 'Witness' 'OK' ''
} else {
    Write-Log 'No witness configured.' 'NEEDED'
    if (Want 'Witness') {
        if ($CloudWitnessAccount -and $CloudWitnessKey) {
            Set-ClusterQuorum -CloudWitness -AccountName $CloudWitnessAccount -AccessKey $CloudWitnessKey | Out-Null
        } elseif ($FileShareWitness) {
            $fswHost = Short (($FileShareWitness -replace '^\\\\', '').Split('\')[0])
            if ($Nodes | Where-Object { (Short $_) -eq $fswHost }) { throw 'The file share witness must not be on a cluster node.' }
            $vmNames = @(); foreach ($n in $Nodes) { $vmNames += @(Invoke-Command -ComputerName $n -ScriptBlock { Get-VM | ForEach-Object { $_.Name.ToUpperInvariant() } }) }
            if ($vmNames -contains $fswHost) { throw ('The file share witness host ' + $fswHost + ' is a VM on this cluster - use something outside it.') }
            Set-ClusterQuorum -FileShareWitness $FileShareWitness | Out-Null
        } else { throw 'Witness: supply -CloudWitnessAccount and -CloudWitnessKey, or -FileShareWitness \\server\share' }
        $q2 = Get-ClusterQuorum
        Write-Log ('Witness now: ' + $q2.QuorumResource.Name + ' (' + $q2.QuorumResource.State + ')') $(if ([string]$q2.QuorumResource.State -eq 'Online') { 'OK' } else { 'WARN' })
        Get-ClusterNode | ForEach-Object { Write-Log ($_.Name + ' NodeWeight ' + $_.NodeWeight + ' DynamicWeight ' + $_.DynamicWeight) 'INFO' }
        Add-Sum 'Witness' 'FIXED' $q2.QuorumResource.Name
    } else {
        Write-Log 'Apply with: -Apply -Item Witness -CloudWitnessAccount <acct> -CloudWitnessKey <key>   or   -FileShareWitness \\server\share (outside this cluster, SMB3 with signing)' 'INFO'
        Add-Sum 'Witness' 'NEEDED' 'cloud or file share'
    }
}

# ---------------------------------------------------------------------------
Write-Log 'LiveMigrationKerberos (optional)' 'STEP'
$adOk = $null -ne (Get-Module -ListAvailable ActiveDirectory)
$lmAuth = @{}
foreach ($n in $Nodes) { $lmAuth[$n] = [string](Get-VMHost -ComputerName $n).VirtualMachineMigrationAuthenticationType }
$needDel = @()
if ($adOk) {
    Import-Module ActiveDirectory
    foreach ($n in $Nodes) {
        $c = Get-ADComputer (Short $n) -Properties msDS-AllowedToDelegateTo
        $have = @($c.'msDS-AllowedToDelegateTo')
        foreach ($o in @($Nodes | Where-Object { $_ -ne $n })) {
            $s = Short $o; $f = $s + '.' + $Domain
            foreach ($spn in @('cifs/' + $s, 'cifs/' + $f, 'Microsoft Virtual System Migration Service/' + $s, 'Microsoft Virtual System Migration Service/' + $f)) {
                if ($have -notcontains $spn) { $needDel += [pscustomobject]@{ Node = (Short $n); Spn = $spn } }
            }
        }
    }
}
$authNeed = @($Nodes | Where-Object { $lmAuth[$_] -ne 'Kerberos' })
if (-not $adOk) { Write-Log 'ActiveDirectory module not installed here - cannot check delegation. Install-WindowsFeature RSAT-AD-PowerShell' 'MANUAL'; Add-Sum 'LiveMigrationKerberos' 'MANUAL' 'needs RSAT-AD-PowerShell' }
elseif ($needDel.Count -eq 0 -and $authNeed.Count -eq 0) { Write-Log 'Kerberos auth and constrained delegation in place.' 'OK'; Add-Sum 'LiveMigrationKerberos' 'OK' '' }
else {
    foreach ($x in $needDel) { Write-Log ($x.Node + ' needs delegation to ' + $x.Spn) 'NEEDED' }
    foreach ($n in $authNeed) { Write-Log ($n + ' migration auth is ' + $lmAuth[$n]) 'NEEDED' }
    Write-Log 'Note: cluster-initiated live migrations (Failover Cluster Manager) do not need this; Hyper-V Manager / Move-VM between hosts does.' 'INFO'
    if (Want 'LiveMigrationKerberos') {
        foreach ($g in ($needDel | Group-Object Node)) { Set-ADComputer $g.Name -Add @{ 'msDS-AllowedToDelegateTo' = @($g.Group | ForEach-Object { $_.Spn }) }; Write-Log ($g.Name + ': delegation added (' + $g.Count + ' SPNs)') 'OK' }
        foreach ($n in $authNeed) { Set-VMHost -ComputerName $n -VirtualMachineMigrationAuthenticationType Kerberos; Write-Log ($n + ': migration auth set to Kerberos') 'OK' }
        Write-Log 'Kerberos tickets pick this up after a reboot, or run "klist purge -li 0x3e7" on each node.' 'INFO'
        Add-Sum 'LiveMigrationKerberos' 'FIXED' ''
    } else { Add-Sum 'LiveMigrationKerberos' 'NEEDED' 'optional' }
}

# ---------------------------------------------------------------------------
Write-Log 'DisableCau (optional)' 'STEP'
$cau = $null
try { Import-Module ClusterAwareUpdating -ErrorAction Stop; $cau = Get-CauClusterRole -ErrorAction Stop } catch { }
$cauOn = $false
if ($cau) { $st = @($cau | Where-Object { $_.Name -eq 'ResourceGroupName' -or $_.Name -eq 'Status' }); $cauOn = $true }
if (-not $cauOn) { Write-Log 'No CAU self-updating role.' 'OK'; Add-Sum 'DisableCau' 'OK' '' }
else {
    Write-Log ('CAU self-updating role present: ' + (($cau | ForEach-Object { $_.Name + '=' + $_.Value }) -join '; ')) 'NEEDED'
    Write-Log 'Keep CAU only if it is your patching method. If an RMM/patch agent also patches these nodes, two systems will fight over reboots.' 'INFO'
    if (Want 'DisableCau') { Disable-CauClusterRole -Force; Write-Log 'CAU self-updating role disabled (re-enable with Enable-CauClusterRole).' 'OK'; Add-Sum 'DisableCau' 'FIXED' '' }
    else { Add-Sum 'DisableCau' 'NEEDED' 'optional - decide on one patching method' }
}

# ---------------------------------------------------------------------------
Write-Log 'SmbConstraint (optional)' 'STEP'
$storNets = @(Get-ClusterNetwork | Where-Object { [string]$_.Role -eq 'Cluster' -and [string]$_.State -eq 'Up' })
$plan = @()
foreach ($n in $Nodes) {
    $ips = @(Get-ClusterNetworkInterface | Where-Object { (Short ([string]$_.Node)) -eq (Short $n) -and ($storNets | ForEach-Object { $_.Name }) -contains [string]$_.Network } | ForEach-Object { $_.Address })
    $aliases = @(Invoke-Command -ComputerName $n -ArgumentList (, $ips) -ScriptBlock { param($ip) Get-NetIPAddress -IPAddress $ip -ErrorAction SilentlyContinue | ForEach-Object { $_.InterfaceAlias } } | Sort-Object -Unique)
    $existing = @(Invoke-Command -ComputerName $n -ScriptBlock { Get-SmbMultichannelConstraint -ErrorAction SilentlyContinue | ForEach-Object { $_.ServerName } })
    foreach ($o in @($Nodes | Where-Object { $_ -ne $n })) {
        foreach ($sn in @((Short $o), ((Short $o) + '.' + $Domain))) {
            if ($existing -notcontains $sn) { $plan += [pscustomobject]@{ Node = $n; Server = $sn; Aliases = $aliases } }
        }
    }
}
if ($storNets.Count -eq 0) { Write-Log 'No cluster-only (storage) networks found - skipping.' 'INFO'; Add-Sum 'SmbConstraint' 'OK' 'n/a' }
elseif ($plan.Count -eq 0) { Write-Log 'SMB constraints already in place.' 'OK'; Add-Sum 'SmbConstraint' 'OK' '' }
else {
    foreach ($p in $plan) { Write-Log ($p.Node + ' -> ' + $p.Server + ' via ' + ($p.Aliases -join ', ')) 'NEEDED' }
    Write-Log 'Trade-off: if both storage links fail, SMB (S2D/CSV) will NOT fall back to the management network. Leave this off unless you want strict separation.' 'WARN'
    if (Want 'SmbConstraint') {
        if (-not (Confirm-Typed 'Apply SMB multichannel constraints (no fallback to management for node-to-node SMB)?' 'YES')) { Add-Sum 'SmbConstraint' 'SKIPPED' '' }
        else {
            foreach ($p in $plan) {
                if ($p.Aliases.Count -eq 0) { Write-Log ($p.Node + ': no storage interface aliases found - skipped') 'WARN'; continue }
                Invoke-Command -ComputerName $p.Node -ArgumentList $p.Server, (, $p.Aliases) -ScriptBlock { param($s, $a) New-SmbMultichannelConstraint -ServerName $s -InterfaceAlias $a -Confirm:$false | Out-Null }
                Write-Log ($p.Node + ': constrained SMB to ' + $p.Server + ' -> ' + ($p.Aliases -join ', ')) 'OK'
            }
            Add-Sum 'SmbConstraint' 'FIXED' ''
        }
    } else { Add-Sum 'SmbConstraint' 'NEEDED' 'optional' }
}

# ---------------------------------------------------------------------------
Write-Log 'StaleRoles' 'STEP'
$allIds = @(); foreach ($n in $Nodes) { $allIds += @(Invoke-Command -ComputerName $n -ScriptBlock { Get-VM | ForEach-Object { [string]$_.VMId } }) }
$stale = @()
foreach ($r in @(Get-ClusterResource | Where-Object { [string]$_.ResourceType -eq 'Virtual Machine' })) {
    $id = [string](@($r | Get-ClusterParameter -Name VmId -ErrorAction SilentlyContinue)[0].Value)
    if ($id -and $allIds -notcontains $id) { $stale += [pscustomobject]@{ Group = [string]$r.OwnerGroup; Resource = $r.Name; VmId = $id; State = [string]$r.State } }
}
if ($stale.Count -eq 0) { Write-Log 'Every VM cluster role matches a VM on a node.' 'OK'; Add-Sum 'StaleRoles' 'OK' '' }
else {
    foreach ($s in $stale) { Write-Log ('Role ' + $s.Group + ' (' + $s.State + ') points to VM ' + $s.VmId + ' which exists on no node') 'NEEDED' }
    if (Want 'StaleRoles') {
        foreach ($s in $stale) {
            if (Confirm-Typed ('Remove cluster role ' + $s.Group + ' (the VM files are NOT touched)?') ('REMOVE ' + $s.Group)) {
                Remove-ClusterGroup -Name $s.Group -RemoveResources -Force; Write-Log ('Removed role ' + $s.Group) 'OK'
            }
        }
        Add-Sum 'StaleRoles' 'FIXED' (($stale | ForEach-Object { $_.Group }) -join ', ')
    } else { Add-Sum 'StaleRoles' 'NEEDED' (($stale | ForEach-Object { $_.Group }) -join ', ') }
}

# ---------------------------------------------------------------------------
Write-Log 'RollingReboot' 'STEP'
$pending = @{}
foreach ($n in $Nodes) {
    $pending[$n] = Invoke-Command -ComputerName $n -ScriptBlock {
        $r = @()
        if (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending') { $r += 'CBS' }
        if (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired') { $r += 'WindowsUpdate' }
        if ((Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager' -Name PendingFileRenameOperations -ErrorAction SilentlyContinue).PendingFileRenameOperations) { $r += 'PendingFileRename' }
        $r -join ','
    }
}
$needR = @($Nodes | Where-Object { $pending[$_] })
if ($needR.Count -eq 0) { Write-Log 'No pending reboots.' 'OK'; Add-Sum 'RollingReboot' 'OK' '' }
else {
    foreach ($n in $needR) { Write-Log ($n + ' pending: ' + $pending[$n]) 'NEEDED' }
    if (Want 'RollingReboot') {
        $targets = @($needR | Where-Object { (Short $_) -ne (Short $Local) })
        if (@($needR | Where-Object { (Short $_) -eq (Short $Local) }).Count) { Write-Log ($Local + ' also needs a reboot - run this item again from another node afterwards.') 'WARN' }
        foreach ($n in $targets) {
            # Never take a node down until the previous one has fully resynced (also covers a run started from the other node)
            Wait-StorageSettled ('before rebooting ' + $n)
            $h = @(Test-ClusterHealthy)
            if ($h.Count) { Write-Log ('Not healthy, stopping: ' + ($h -join '; ')) 'ERROR'; break }
            if (-not (Confirm-Typed ('Reboot ' + $n + ' now? Its VMs live-migrate away first.') ('REBOOT ' + $n))) { continue }
            Write-Log ('Draining ' + $n) 'INFO'
            Suspend-ClusterNode -Name $n -Drain -Wait | Out-Null
            $left = @(Get-ClusterGroup | Where-Object { [string]$_.OwnerNode -eq $n -and [string]$_.GroupType -eq 'VirtualMachine' })
            if ($left.Count) { Write-Log ('Roles still on ' + $n + ': ' + (($left | ForEach-Object { $_.Name }) -join ', ') + ' - resuming and stopping.') 'ERROR'; Resume-ClusterNode -Name $n | Out-Null; break }
            Get-StorageFaultDomain -Type StorageScaleUnit | Where-Object { (Short $_.FriendlyName) -eq (Short $n) } | Enable-StorageMaintenanceMode
            Write-Log ('Rebooting ' + $n + ' (waiting up to 30 minutes)') 'INFO'
            Restart-Computer -ComputerName $n -Force -Wait -For WinRM -Timeout 1800 -Delay 15
            $deadline = (Get-Date).AddMinutes(15)
            while ((Get-Date) -lt $deadline -and [string](Get-ClusterNode -Name $n).State -ne 'Paused') { Start-Sleep -Seconds 10 }
            Get-StorageFaultDomain -Type StorageScaleUnit | Where-Object { (Short $_.FriendlyName) -eq (Short $n) } | Disable-StorageMaintenanceMode
            Resume-ClusterNode -Name $n -Failback Immediate | Out-Null
            Write-Log ($n + ' resumed.') 'OK'
            Wait-StorageSettled ('resync after ' + $n)
        }
        Add-Sum 'RollingReboot' 'DONE' ($targets -join ', ')
    } else { Add-Sum 'RollingReboot' 'NEEDED' ($needR -join ', ') }
}

# ---------------------------------------------------------------------------
Write-Log 'Manual items (hardware / firmware / console)' 'STEP'
$manual = @(
    'Firmware: apply the final Gen9 Service Pack for ProLiant (SPP) one node at a time (drain + storage maintenance mode). Fixes the 2015 BIOS, the 168 driverless devices (chipset/iLO drivers) and inbox NIC drivers.'
    'iLO: both report IP 0.0.0.0. Set a static IP at the console: F9 > System Configuration > iLO 4 Configuration Utility > Network Options. After the SPP, hponcfg can do it from Windows.'
    'Secure Boot: boot disks are already GPT/UEFI - enable Secure Boot in RBSU (F9 > Server Security > Secure Boot) during the SPP window, then confirm with Confirm-SecureBootUEFI.'
    'TPM: DL360 Gen9 has no TPM fitted - optional HPE TPM module; otherwise accept.'
    'Boot disks: HV1 (single NETAPP SAS, also holds V: with HVDC1) and HV2 (single 128 GB SSD) are unmirrored - plan mirrored boot devices at the hardware refresh; move HVDC1 off HV1''s boot disk sooner.'
    'Agents: N-able agents are on DL360-HV2 only, and each node has a ScreenConnect client with a DIFFERENT instance ID - confirm both instances are yours, then align (install the RMM agent on HV1 from the N-able console).'
    'Events: historical warnings (28 Oct) age out after 7 days, or re-run the readiness check with -EventsSince to count only new events.'
)
foreach ($m in $manual) { Write-Log $m 'MANUAL' }

Write-Log 'Summary' 'STEP'
foreach ($r in $Summary) {
    $c = @{ OK = 'Green'; FIXED = 'Green'; DONE = 'Green'; NEEDED = 'Magenta'; MANUAL = 'DarkYellow'; SKIPPED = 'Yellow' }[$r.State]
    if (-not $c) { $c = 'Gray' }
    Write-Host ('  {0,-24} {1,-8} {2}' -f $r.Item, $r.State, $r.Detail) -ForegroundColor $c
}
Write-Host ''
Write-Host ('Log: ' + $script:Log) -ForegroundColor Cyan
