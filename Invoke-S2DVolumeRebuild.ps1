<#
.SYNOPSIS
    Right-size an over-provisioned S2D volume: create a new (optionally nested
    resiliency) volume, storage-migrate the VMs onto it, remove the old volume
    and extend the new one. Phased, re-runnable and safe by default.

.DESCRIPTION
    ReFS volumes cannot be shrunk, so a fixed volume that is far larger than its
    data permanently ties up pool capacity (and repair reserve). This script
    replaces it in five phases:

      Plan      (default) Read-only. Health checks, capacity maths, VM list,
                proposed initial/final sizes. Changes nothing.
      Create    Creates the new volume at the INITIAL size (small enough to fit
                beside the old volume) and adds it to CSV.
      Migrate   Live storage-migrates each VM on the old volume to the new one
                (Move-VMStorage on the owning node), smallest first, one at a time.
                Updates the cluster VM configuration. Skips VMs already moved.
      RemoveOld Verifies nothing references or remains on the old volume, asks
                for typed confirmation, then removes the CSV, cluster resource
                and virtual disk.
      Extend    Grows the new volume (tier or virtual disk, then partition) to
                the FINAL size once the old volume's capacity is free.
      All       Runs every phase in order, pausing for confirmation between them.

    Every phase re-checks cluster and storage health first and waits for storage
    jobs to finish. Each phase detects what is already done, so a run that stops
    part-way can simply be started again.

.PARAMETER Mode
    Plan (default), Create, Migrate, RemoveOld, Extend or All.

.PARAMETER SourceVolume
    Friendly name of the virtual disk to replace (e.g. VMOS).

.PARAMETER NewVolume
    Friendly name for the new virtual disk / CSV folder (e.g. VMStore).

.PARAMETER Resiliency
    TwoWayMirror (default) or NestedTwoWayMirror (2-node clusters, Server 2019+:
    survives one node down plus a drive failure; usable capacity is 25% of raw).

.PARAMETER InitialSizeGB
    Size to create the new volume at while the old one still exists.
    Default: data in use x 1.3 + 50 GB, checked against free pool space.

.PARAMETER FinalSizeGB
    Size to extend to after the old volume is removed. Default: the largest size
    that keeps the pool at or below 70% allocated AND leaves the repair reserve
    (one capacity drive per node, up to 4) unallocated.

.PARAMETER VMName
    Optional: only migrate these VMs (Migrate phase).

.PARAMETER AllowNoReserve
    Allow a FinalSizeGB that eats into the repair reserve. Not recommended.

.PARAMETER LogPath
    Folder for the transcript/log. Default: current folder.

.EXAMPLE
    .\Invoke-S2DVolumeRebuild.ps1 -SourceVolume VMOS -NewVolume VMStore
    Plan only - shows exactly what would happen.

.EXAMPLE
    .\Invoke-S2DVolumeRebuild.ps1 -SourceVolume VMOS -NewVolume VMStore -Resiliency NestedTwoWayMirror -Mode All

.NOTES
    Run on a cluster node, elevated, with FailoverClusters, Storage and Hyper-V
    modules. Pure ASCII, Windows PowerShell 5.1 compatible.

DISCLAIMER
    This script is provided "AS IS" without warranty of any kind, express or implied.
    It makes changes to production storage: volumes are created, VMs are moved and a
    volume is DELETED. Run Plan first, take full verified backups of every VM, and
    follow your change management process. The author accepts no liability for any
    loss, damage or downtime arising from its use. Not affiliated with or endorsed
    by Microsoft or any hardware vendor.
#>
#Requires -Version 5.1
[CmdletBinding()]
param(
    [ValidateSet('Plan', 'Create', 'Migrate', 'RemoveOld', 'Extend', 'All')]
    [string]$Mode = 'Plan',
    [Parameter(Mandatory = $true)][string]$SourceVolume,
    [Parameter(Mandatory = $true)][string]$NewVolume,
    [ValidateSet('TwoWayMirror', 'NestedTwoWayMirror')]
    [string]$Resiliency = 'TwoWayMirror',
    [int]$InitialSizeGB = 0,
    [int]$FinalSizeGB = 0,
    [string[]]$VMName,
    [switch]$AllowNoReserve,
    [string]$LogPath = (Get-Location).Path,
    [int]$StorageJobTimeoutMin = 240
)

$ErrorActionPreference = 'Stop'
$script:Copies = 2; if ($Resiliency -eq 'NestedTwoWayMirror') { $script:Copies = 4 }
$script:Log = Join-Path $LogPath ('S2D-VolumeRebuild_' + (Get-Date -Format 'yyyyMMdd-HHmmss') + '.log')
$script:PoolThreshold = 0.70
$script:TierName = 'NestedMirror'

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
function Write-Log([string]$Message, [ValidateSet('INFO', 'OK', 'WARN', 'ERROR', 'STEP')][string]$Level = 'INFO') {
    $line = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + ' [' + $Level + '] ' + $Message
    Add-Content -Path $script:Log -Value $line -Encoding ASCII
    $c = @{ INFO = 'Gray'; OK = 'Green'; WARN = 'Yellow'; ERROR = 'Red'; STEP = 'Cyan' }[$Level]
    if ($Level -eq 'STEP') { Write-Host ''; Write-Host ('=== ' + $Message + ' ===') -ForegroundColor $c }
    else { Write-Host ('[' + $Level + '] ' + $Message) -ForegroundColor $c }
}

function Stop-Rebuild([string]$Message) {
    Write-Log $Message 'ERROR'
    Write-Log ('Stopped. Nothing further was changed. Log: ' + $script:Log) 'ERROR'
    throw ('STOP: ' + $Message)
}

function Confirm-Typed([string]$Prompt, [string]$Expected) {
    Write-Host ''
    Write-Host $Prompt -ForegroundColor Yellow
    $answer = Read-Host ('Type ' + $Expected + ' to continue (anything else stops)')
    if ($answer -cne $Expected) {
        Write-Log ('Not confirmed (typed "' + $answer + '"). Stopping.') 'WARN'
        return $false
    }
    Write-Log ('Confirmed: ' + $Expected) 'INFO'
    return $true
}

function GB([double]$Bytes) { return [math]::Round($Bytes / 1GB, 0) }

function Wait-StorageJobs([string]$Why) {
    $deadline = (Get-Date).AddMinutes($StorageJobTimeoutMin)
    $first = $true
    while ($true) {
        $jobs = @(Get-StorageJob | Where-Object { [string]$_.JobState -ne 'Completed' })
        if ($jobs.Count -eq 0) { if (-not $first) { Write-Log 'Storage jobs complete.' 'OK' }; return }
        if ($first) { Write-Log ('Waiting for storage jobs (' + $Why + ')...') 'INFO'; $first = $false }
        $txt = ($jobs | ForEach-Object { $_.Name + ' ' + $_.PercentComplete + '%' }) -join ', '
        Write-Host ('    ' + (Get-Date -Format 'HH:mm:ss') + '  ' + $txt) -ForegroundColor DarkGray
        if ((Get-Date) -gt $deadline) { Stop-Rebuild ('Storage jobs still running after ' + $StorageJobTimeoutMin + ' minutes: ' + $txt) }
        Start-Sleep -Seconds 30
    }
}

function Get-CsvForVDisk([string]$Name) {
    foreach ($c in @(Get-ClusterSharedVolume)) {
        $info = @($c.SharedVolumeInfo)
        if ($c.Name -eq ('Cluster Virtual Disk (' + $Name + ')') -or ($info.Count -and ($info[0].FriendlyVolumeName -match ('\\' + [regex]::Escape($Name) + '$')))) {
            $part = $null; $path = ''
            if ($info.Count) { $part = $info[0].Partition; $path = $info[0].FriendlyVolumeName }
            return [pscustomobject]@{ Name = $c.Name; Path = $path; Owner = [string]$c.OwnerNode; State = [string]$c.State
                                      Size = $(if ($part) { [double]$part.Size } else { 0 }); Free = $(if ($part) { [double]$part.FreeSpace } else { 0 }) }
        }
    }
    return $null
}

function Get-State {
    $pool = @(Get-StoragePool -IsPrimordial $false)
    if ($pool.Count -ne 1) { Stop-Rebuild ('Expected exactly one non-primordial storage pool, found ' + $pool.Count + '.') }
    $pool = $pool[0]
    $nodes = @(Get-ClusterNode)
    $vds = @(Get-VirtualDisk)
    $poolDisks = @($pool | Get-PhysicalDisk)
    $pds = @($poolDisks | Where-Object { [string]$_.Usage -ne 'Journal' -and [string]$_.Usage -ne 'Retired' })
    $largest = 0.0; if ($pds.Count) { $largest = [double]($pds | Measure-Object -Property Size -Maximum).Maximum }
    $media = 'HDD'
    $grp = @($pds | Group-Object { [string]$_.MediaType } | Sort-Object Count -Descending)
    if ($grp.Count) { $media = $grp[0].Name }
    [pscustomobject]@{
        PoolDisks = $poolDisks; Pool = $pool; PoolName = $pool.FriendlyName; PoolSize = [double]$pool.Size; PoolAlloc = [double]$pool.AllocatedSize
        Nodes = $nodes; NodeCount = $nodes.Count; VDisks = $vds
        Reserve = $largest * [math]::Min($nodes.Count, 4); CapacityMedia = $media
        Source = @($vds | Where-Object { $_.FriendlyName -eq $SourceVolume }) | ForEach-Object { $_ }
        Target = @($vds | Where-Object { $_.FriendlyName -eq $NewVolume }) | ForEach-Object { $_ }
        SourceCsv = Get-CsvForVDisk $SourceVolume
        TargetCsv = Get-CsvForVDisk $NewVolume
        Build = [int](Get-CimInstance Win32_OperatingSystem).BuildNumber
    }
}

function Test-Health($S, [switch]$AllowTargetMissing) {
    $problems = @()
    foreach ($n in $S.Nodes) { if ([string]$n.State -ne 'Up') { $problems += ('Node ' + $n.Name + ' is ' + $n.State) } }
    if ([string]$S.Pool.HealthStatus -ne 'Healthy') { $problems += ('Pool ' + $S.PoolName + ' is ' + $S.Pool.HealthStatus) }
    foreach ($v in $S.VDisks) {
        if ([string]$v.HealthStatus -ne 'Healthy' -or (@($v.OperationalStatus) -join ',') -ne 'OK') { $problems += ('Virtual disk ' + $v.FriendlyName + ' is ' + $v.HealthStatus + '/' + (@($v.OperationalStatus) -join ',')) }
    }
    foreach ($d in @($S.PoolDisks)) {
        if ([string]$d.HealthStatus -ne 'Healthy' -and [string]$d.Usage -ne 'Retired') { $problems += ('Physical disk ' + $d.FriendlyName + ' SN ' + $d.SerialNumber + ' is ' + $d.HealthStatus) }
    }
    if ($problems.Count) { Stop-Rebuild ('Cluster/storage not healthy: ' + ($problems -join '; ')) }
    Write-Log ('Health OK: ' + $S.NodeCount + ' nodes Up, pool and all virtual disks Healthy.') 'OK'
}

function Get-VmInventory {
    # Every VM on every Up node, with all paths and disk sizes
    $sb = {
        foreach ($vm in @(Get-VM)) {
            $disks = @()
            foreach ($hd in @(Get-VMHardDiskDrive -VM $vm)) {
                $fs = 0; $max = 0
                try { $vh = Get-VHD -Path $hd.Path -ErrorAction Stop; $fs = [double]$vh.FileSize; $max = [double]$vh.Size } catch { }
                $disks += [pscustomobject]@{ Path = $hd.Path; FileSize = $fs; MaxSize = $max }
            }
            $paths = @($vm.ConfigurationLocation, $vm.SnapshotFileLocation, $vm.SmartPagingFilePath) + @($disks | ForEach-Object { $_.Path })
            $paths += @(Get-VMDvdDrive -VM $vm | Where-Object { $_.Path } | ForEach-Object { $_.Path })
            [pscustomobject]@{
                Node = $env:COMPUTERNAME; Name = $vm.Name; VMId = [string]$vm.VMId; State = [string]$vm.State; IsClustered = [bool]$vm.IsClustered
                Paths = @($paths | Where-Object { $_ } | Sort-Object -Unique); Disks = $disks
                FileSize = [double](($disks | Measure-Object -Property FileSize -Sum).Sum); MaxSize = [double](($disks | Measure-Object -Property MaxSize -Sum).Sum)
                Checkpoints = @(Get-VMSnapshot -VM $vm -ErrorAction SilentlyContinue).Count
            }
        }
    }
    $all = @()
    foreach ($n in @(Get-ClusterNode | Where-Object { [string]$_.State -eq 'Up' })) {
        $all += @(Invoke-Command -ComputerName $n.Name -ScriptBlock $sb | ForEach-Object { $_ })
    }
    return $all
}

function Test-OnPath([string]$Path, [string]$Root) {
    if (-not $Path -or -not $Root) { return $false }
    $r = $Root.TrimEnd('\') + '\'
    return $Path.StartsWith($r, [System.StringComparison]::OrdinalIgnoreCase) -or $Path.TrimEnd('\') -ieq $Root.TrimEnd('\')
}

function Get-Sizing($S, [double]$UsedBytes) {
    $copies = $script:Copies
    $srcFoot = 0.0; if ($S.Source) { $srcFoot = [double]$S.Source.FootprintOnPool }
    $tgtFoot = 0.0; if ($S.Target) { $tgtFoot = [double]$S.Target.FootprintOnPool }
    $poolFree = $S.PoolSize - $S.PoolAlloc
    $otherAlloc = $S.PoolAlloc - $srcFoot - $tgtFoot

    $init = $InitialSizeGB
    if ($init -le 0) { $init = [int]([math]::Ceiling(($UsedBytes * 1.3 + 50GB) / 10GB) * 10) }
    $byReserve = ($S.PoolSize - $otherAlloc - $S.Reserve) / ($copies * 1.01)
    $byThreshold = ($S.PoolSize * $script:PoolThreshold - $otherAlloc) / ($copies * 1.01)
    $final = $FinalSizeGB
    $auto = [int]([math]::Floor([math]::Min($byReserve, $byThreshold) / 10GB) * 10)
    if ($final -le 0) { $final = $auto }
    [pscustomobject]@{
        Copies = $copies; PoolFree = $poolFree; OtherAlloc = $otherAlloc; SourceFootprint = $srcFoot
        InitialGB = $init; InitialFootprint = $init * 1GB * $copies * 1.01
        FinalGB = $final; FinalFootprint = $final * 1GB * $copies * 1.01; AutoFinalGB = $auto
        MaxFinalByReserveGB = [int]($byReserve / 1GB); MaxFinalByThresholdGB = [int]($byThreshold / 1GB)
    }
}

# ---------------------------------------------------------------------------
# Phases
# ---------------------------------------------------------------------------
function Invoke-Plan {
    Write-Log 'PLAN (read-only)' 'STEP'
    $S = Get-State
    Test-Health $S
    if (-not $S.Source) { if ($S.Target) { Write-Log ('Source ' + $SourceVolume + ' no longer exists - it has been removed already.') 'INFO' } else { Stop-Rebuild ('Source virtual disk "' + $SourceVolume + '" not found.') } }
    if ($SourceVolume -eq 'ClusterPerformanceHistory' -or $NewVolume -eq 'ClusterPerformanceHistory') { Stop-Rebuild 'ClusterPerformanceHistory is managed by the cluster and must not be used here.' }
    if ($SourceVolume -eq $NewVolume) { Stop-Rebuild 'SourceVolume and NewVolume must be different.' }
    if ($Resiliency -eq 'NestedTwoWayMirror') {
        if ($S.Build -lt 17763) { Stop-Rebuild 'Nested resiliency needs Windows Server 2019 or later.' }
        if ($S.NodeCount -ne 2) { Stop-Rebuild 'Nested resiliency is only supported on 2-node clusters.' }
    }

    $vms = Get-VmInventory
    $src = $S.SourceCsv
    $used = 0.0
    if ($src) { $used = $src.Size - $src.Free; Write-Log ('Source CSV ' + $src.Path + ' (' + $src.Name + '), owner ' + $src.Owner + ': ' + (GB $src.Size) + ' GB, ' + (GB $used) + ' GB used, ' + (GB $src.Free) + ' GB free.') 'INFO' }
    $z = Get-Sizing $S $used

    Write-Log 'Capacity' 'STEP'
    Write-Log ('Pool ' + $S.PoolName + ': ' + (GB $S.PoolSize) + ' GB, allocated ' + (GB $S.PoolAlloc) + ' GB (' + [math]::Round(100 * $S.PoolAlloc / $S.PoolSize, 0) + '%), free ' + (GB $z.PoolFree) + ' GB.') 'INFO'
    Write-Log ('Repair reserve (' + [math]::Min($S.NodeCount, 4) + ' x largest capacity drive): ' + (GB $S.Reserve) + ' GB. Capacity media: ' + $S.CapacityMedia + '.') 'INFO'
    if ($S.Source) { Write-Log ('Source ' + $SourceVolume + ': ' + (GB $S.Source.Size) + ' GB usable, ' + (GB $S.Source.FootprintOnPool) + ' GB pool footprint, ' + $S.Source.ResiliencySettingName + ' x' + $S.Source.NumberOfDataCopies + '.') 'INFO' }
    Write-Log ('New ' + $NewVolume + ' (' + $Resiliency + ', ' + $z.Copies + ' copies): initial ' + $z.InitialGB + ' GB (footprint ~' + (GB $z.InitialFootprint) + ' GB), final ' + $z.FinalGB + ' GB (footprint ~' + (GB $z.FinalFootprint) + ' GB).') 'INFO'
    if ($Resiliency -eq 'TwoWayMirror' -and $S.NodeCount -eq 2 -and $S.Build -ge 17763) {
        $nestFinal = [int]([math]::Floor([math]::Min(($S.PoolSize - $z.OtherAlloc - $S.Reserve) / 4.04, ($S.PoolSize * $script:PoolThreshold - $z.OtherAlloc) / 4.04) / 10GB) * 10)
        Write-Log ('Option: -Resiliency NestedTwoWayMirror would allow up to ' + $nestFinal + ' GB final (vs ' + $z.AutoFinalGB + ' GB two-way) and keeps a second copy on the surviving node during maintenance.') 'INFO'
    }
    Write-Log ('Final size limits: ' + $z.MaxFinalByReserveGB + ' GB keeps the repair reserve, ' + $z.MaxFinalByThresholdGB + ' GB keeps the pool <= 70%. Auto final = ' + $z.AutoFinalGB + ' GB.') 'INFO'

    $ok = $true
    if (-not $S.Target -and $z.InitialFootprint -gt ($z.PoolFree - 20GB)) { Write-Log ('Initial size does not fit: needs ~' + (GB $z.InitialFootprint) + ' GB of pool, only ' + (GB $z.PoolFree) + ' GB free. Use a smaller -InitialSizeGB.') 'ERROR'; $ok = $false }
    elseif (-not $S.Target -and ($z.PoolFree - $z.InitialFootprint) -lt $S.Reserve) { Write-Log ('While both volumes exist the pool will have ~' + (GB ($z.PoolFree - $z.InitialFootprint)) + ' GB free - below the repair reserve. A drive failure during migration could not be repaired until the old volume is removed. Keep this window short and backups current.') 'WARN' }
    if ($z.InitialGB * 1GB -lt $used * 1.1) { Write-Log ('Initial size ' + $z.InitialGB + ' GB is too small for ~' + (GB $used) + ' GB of data.') 'ERROR'; $ok = $false }
    if ($z.FinalGB -lt $z.InitialGB) { Write-Log ('Final size ' + $z.FinalGB + ' GB is smaller than the initial size ' + $z.InitialGB + ' GB.') 'ERROR'; $ok = $false }
    if ($z.FinalGB -gt $z.MaxFinalByReserveGB -and -not $AllowNoReserve) { Write-Log ('Final size ' + $z.FinalGB + ' GB would eat into the repair reserve (max ' + $z.MaxFinalByReserveGB + ' GB). Lower -FinalSizeGB or use -AllowNoReserve.') 'ERROR'; $ok = $false }
    $afterPct = 100 * ($z.OtherAlloc + $z.FinalFootprint) / $S.PoolSize
    Write-Log ('Pool after completion: ~' + [math]::Round($afterPct, 0) + '% allocated (' + (GB ($z.OtherAlloc + $z.FinalFootprint)) + ' of ' + (GB $S.PoolSize) + ' GB).') $(if ($afterPct -le 70) { 'OK' } else { 'WARN' })

    Write-Log 'VMs to migrate' 'STEP'
    $plan = @()
    foreach ($vm in ($vms | Sort-Object FileSize)) {
        if (-not $src) { break }
        $onSrc = @($vm.Paths | Where-Object { Test-OnPath $_ $src.Path })
        if ($onSrc.Count -eq 0) { continue }
        $elsewhere = @($vm.Paths | Where-Object { -not (Test-OnPath $_ $src.Path) -and -not ($S.TargetCsv -and (Test-OnPath $_ $S.TargetCsv.Path)) })
        $status = 'MOVE'
        if ($elsewhere.Count) { $status = 'SKIP (has files on other volumes - move manually: ' + ($elsewhere -join '; ') + ')' }
        if ($VMName -and $VMName -notcontains $vm.Name) { $status = 'SKIP (not in -VMName)' }
        $plan += [pscustomobject]@{ VM = $vm; Status = $status }
        Write-Log ($vm.Name + ' on ' + $vm.Node + ' [' + $vm.State + $(if ($vm.IsClustered) { ', clustered' } else { ', NOT clustered' }) + '] ' + (GB $vm.FileSize) + ' GB on disk (max ' + (GB $vm.MaxSize) + ' GB), ' + $vm.Checkpoints + ' checkpoint(s) -> ' + $status) $(if ($status -eq 'MOVE') { 'INFO' } else { 'WARN' })
    }
    if ($plan.Count -eq 0) { Write-Log 'No VMs reference the source volume.' 'INFO' }
    $maxAll = ($plan | Where-Object { $_.Status -eq 'MOVE' } | ForEach-Object { $_.VM.MaxSize } | Measure-Object -Sum).Sum
    if ($maxAll -and $maxAll -gt $z.FinalGB * 1GB) { Write-Log ('Dynamic disks could grow to ' + (GB $maxAll) + ' GB in total, more than the final ' + $z.FinalGB + ' GB volume. Fine while actual use stays well below; monitor CSV free space.') 'WARN' }
    if ($src) {
        $other = @(Get-ChildItem -LiteralPath $src.Path -Force -ErrorAction SilentlyContinue | Where-Object { $_.Name -notin @('System Volume Information', '$RECYCLE.BIN') })
        $vmFolders = @($plan | ForEach-Object { $_.VM.Name })
        $nonVm = @($other | Where-Object { $vmFolders -notcontains $_.Name })
        if ($nonVm.Count) { Write-Log ('Items on the source volume that are not VM folders (move or delete them before RemoveOld): ' + (($nonVm | ForEach-Object { $_.Name }) -join ', ')) 'WARN' }
    }
    Write-Log 'Next steps' 'STEP'
    Write-Log ('1. Verified backups of every VM listed above.  2. -Mode Create  3. -Mode Migrate  4. -Mode RemoveOld  5. -Mode Extend  (or -Mode All)') 'INFO'
    return $ok
}

function Invoke-Create {
    Write-Log 'CREATE new volume' 'STEP'
    $S = Get-State
    Test-Health $S
    Wait-StorageJobs 'before create'
    if ($S.Target) { Write-Log ($NewVolume + ' already exists (' + (GB $S.Target.Size) + ' GB) - skipping create.') 'OK'; return }
    if (-not $S.Source) { Stop-Rebuild ('Source ' + $SourceVolume + ' not found - nothing to replace.') }
    $used = 0.0; if ($S.SourceCsv) { $used = $S.SourceCsv.Size - $S.SourceCsv.Free }
    $z = Get-Sizing $S $used
    if ($z.InitialFootprint -gt ($z.PoolFree - 20GB)) { Stop-Rebuild ('Initial size ' + $z.InitialGB + ' GB needs ~' + (GB $z.InitialFootprint) + ' GB of pool; only ' + (GB $z.PoolFree) + ' GB free.') }
    if ($z.InitialGB * 1GB -lt $used * 1.1) { Stop-Rebuild ('Initial size ' + $z.InitialGB + ' GB is too small for ~' + (GB $used) + ' GB of data.') }

    if ($Resiliency -eq 'NestedTwoWayMirror') {
        $tier = @(Get-StorageTier -FriendlyName $script:TierName -ErrorAction SilentlyContinue)
        if ($tier.Count -eq 0) {
            Write-Log ('Creating storage tier template ' + $script:TierName + ' (Mirror, 4 copies, ' + $S.CapacityMedia + ').') 'INFO'
            New-StorageTier -StoragePoolFriendlyName $S.PoolName -FriendlyName $script:TierName -ResiliencySettingName Mirror -MediaType $S.CapacityMedia -NumberOfDataCopies 4 | Out-Null
        } else { Write-Log ('Using existing tier template ' + $script:TierName + '.') 'INFO' }
        Write-Log ('Creating ' + $NewVolume + ': nested two-way mirror, ' + $z.InitialGB + ' GB, CSVFS_ReFS.') 'INFO'
        New-Volume -StoragePoolFriendlyName $S.PoolName -FriendlyName $NewVolume -FileSystem CSVFS_ReFS -StorageTierFriendlyNames $script:TierName -StorageTierSizes ($z.InitialGB * 1GB) | Out-Null
    } else {
        Write-Log ('Creating ' + $NewVolume + ': two-way mirror, fixed, ' + $z.InitialGB + ' GB, CSVFS_ReFS.') 'INFO'
        New-Volume -StoragePoolFriendlyName $S.PoolName -FriendlyName $NewVolume -FileSystem CSVFS_ReFS -ResiliencySettingName Mirror -ProvisioningType Fixed -Size ($z.InitialGB * 1GB) | Out-Null
    }
    Wait-StorageJobs 'after create'
    $csv = Get-CsvForVDisk $NewVolume
    if (-not $csv) { Stop-Rebuild ($NewVolume + ' was created but no CSV was found for it. Check Failover Cluster Manager > Storage > Disks.') }
    Write-Log ($NewVolume + ' online at ' + $csv.Path + ' (' + (GB $csv.Size) + ' GB, owner ' + $csv.Owner + ').') 'OK'
}

function Get-VmLivePaths([string]$Node, [string]$Name) {
    # Read the VM's real file locations from its host (local Hyper-V cmdlets with -ComputerName: no remoting double-hop)
    $v = Get-VM -ComputerName $Node -Name $Name -ErrorAction Stop
    $p = @($v.ConfigurationLocation, $v.SnapshotFileLocation, $v.SmartPagingFilePath) + @(Get-VMHardDiskDrive -VM $v | ForEach-Object { $_.Path })
    return @($p | Where-Object { $_ } | Sort-Object -Unique)
}

function Update-VmClusterConfig($Vm) {
    # Always run locally on this node - the failover clustering cmdlets fail inside remote sessions
    try {
        try { Update-ClusterVirtualMachineConfiguration -VMId ([guid]$Vm.VMId) -ErrorAction Stop -WarningAction SilentlyContinue | Out-Null }
        catch {
            $res = @(Get-ClusterResource | Where-Object { [string]$_.ResourceType -eq 'Virtual Machine Configuration' } | Where-Object {
                @($_ | Get-ClusterParameter -Name VmId -ErrorAction SilentlyContinue | Where-Object { [string]$_.Value -eq $Vm.VMId }).Count -gt 0 })
            if ($res.Count -eq 0) { throw 'no Virtual Machine Configuration resource found for this VM' }
            foreach ($r in $res) { Update-ClusterVirtualMachineConfiguration -Name $r.Name -ErrorAction Stop -WarningAction SilentlyContinue | Out-Null }
        }
        Write-Log ($Vm.Name + ': cluster configuration refreshed.') 'INFO'
        return $true
    } catch {
        Write-Log ($Vm.Name + ': files are on the new volume but the cluster configuration refresh failed: ' + $_.Exception.Message + '. In Failover Cluster Manager: Roles > ' + $Vm.Name + ' > More Actions > Refresh Virtual Machine Configuration.') 'WARN'
        return $false
    }
}

function Invoke-Migrate {
    Write-Log 'MIGRATE VMs' 'STEP'
    $S = Get-State
    Test-Health $S
    Wait-StorageJobs 'before migrate'
    if (-not $S.TargetCsv) { Stop-Rebuild ($NewVolume + ' does not exist as a CSV - run -Mode Create first.') }
    if (-not $S.SourceCsv) { Write-Log ('Source ' + $SourceVolume + ' CSV not found - nothing to migrate.') 'OK'; return }
    $src = $S.SourceCsv.Path; $dst = $S.TargetCsv.Path

    $moved = 0; $skipped = 0
    $vms = @(Get-VmInventory | Sort-Object FileSize)
    foreach ($vm in @($vms | Where-Object { $_.IsClustered })) {
        $onDst = @($vm.Paths | Where-Object { Test-OnPath $_ $dst })
        $onAny = @($vm.Paths | Where-Object { -not (Test-OnPath $_ $dst) })
        if ($onDst.Count -and $onAny.Count -eq 0) { Write-Log ($vm.Name + ': already on ' + $NewVolume + ' - refreshing cluster configuration in case a previous run was interrupted.') 'INFO'; [void](Update-VmClusterConfig $vm) }
    }
    foreach ($vm in $vms) {
        $onSrc = @($vm.Paths | Where-Object { Test-OnPath $_ $src })
        if ($onSrc.Count -eq 0) { continue }
        if ($VMName -and $VMName -notcontains $vm.Name) { Write-Log ($vm.Name + ': not in -VMName, skipped.') 'INFO'; $skipped++; continue }
        $elsewhere = @($vm.Paths | Where-Object { -not (Test-OnPath $_ $src) -and -not (Test-OnPath $_ $dst) })
        if ($elsewhere.Count) { Write-Log ($vm.Name + ': has files on other volumes (' + ($elsewhere -join '; ') + ') - skipped, move manually.') 'WARN'; $skipped++; continue }

        $csvNow = Get-CsvForVDisk $NewVolume
        if ($csvNow.Free -lt ($vm.FileSize * 1.1 + 10GB)) { Stop-Rebuild ('Not enough space on ' + $NewVolume + ' for ' + $vm.Name + ' (' + (GB $vm.FileSize) + ' GB needed, ' + (GB $csvNow.Free) + ' GB free). Extend is only possible after the old volume is removed - increase -InitialSizeGB and recreate, or move fewer VMs.') }

        $dest = $dst.TrimEnd('\') + '\' + $vm.Name
        Write-Log ($vm.Name + ' (' + (GB $vm.FileSize) + ' GB, ' + $vm.State + ') on ' + $vm.Node + ': moving to ' + $dest) 'INFO'
        $t0 = Get-Date
        $moveError = $null
        try {
            # Run locally against the owning host; Move-VMStorage then refreshes the cluster from this session (no double-hop)
            $vmObj = Get-VM -ComputerName $vm.Node -Name $vm.Name -ErrorAction Stop
            Move-VMStorage -VM $vmObj -DestinationStoragePath $dest -ErrorAction Stop -WarningAction SilentlyContinue
        } catch { $moveError = $_.Exception.Message }

        # Always establish where the VM really is now
        $now = @()
        try { $now = Get-VmLivePaths $vm.Node $vm.Name } catch { Stop-Rebuild ($vm.Name + ': could not read its current location after the move attempt: ' + $_.Exception.Message) }
        $stillSrc = @($now | Where-Object { Test-OnPath $_ $src })
        $onDst = @($now | Where-Object { Test-OnPath $_ $dest })
        if ($stillSrc.Count -and $onDst.Count -eq 0) {
            Stop-Rebuild ($vm.Name + ': NOT moved - it is still running from ' + $src + '. Error: ' + $moveError + ' Remove any partial folder ' + $dest + ' before re-running.')
        } elseif ($stillSrc.Count) {
            Stop-Rebuild ($vm.Name + ': PARTIALLY moved. Still on source: ' + ($stillSrc -join '; ') + '. On destination: ' + ($onDst -join '; ') + '. Error: ' + $moveError + ' Resolve manually (Hyper-V Manager > Move > storage) before re-running.')
        }
        if ($moveError) { Write-Log ($vm.Name + ': storage move completed but reported: ' + $moveError) 'WARN' }
        if ($vm.IsClustered) { [void](Update-VmClusterConfig $vm) }
        Write-Log ($vm.Name + ': done in ' + [math]::Round(((Get-Date) - $t0).TotalMinutes, 1) + ' min.') 'OK'
        $moved++
    }
    Write-Log ('Migrate complete: ' + $moved + ' moved, ' + $skipped + ' skipped.') $(if ($skipped) { 'WARN' } else { 'OK' })
}

function Invoke-RemoveOld {
    Write-Log 'REMOVE old volume' 'STEP'
    $S = Get-State
    Test-Health $S
    Wait-StorageJobs 'before remove'
    if (-not $S.Source) { Write-Log ($SourceVolume + ' no longer exists - nothing to remove.') 'OK'; return }
    if (-not $S.Target) { Stop-Rebuild ($NewVolume + ' does not exist - refusing to remove ' + $SourceVolume + '.') }
    if ($SourceVolume -eq 'ClusterPerformanceHistory') { Stop-Rebuild 'Refusing to remove ClusterPerformanceHistory.' }
    $src = $S.SourceCsv

    # 1. No VM on any node may reference the source
    $refs = @()
    if ($src) {
        foreach ($vm in @(Get-VmInventory)) {
            if (@($vm.Paths | Where-Object { Test-OnPath $_ $src.Path }).Count) { $refs += ($vm.Name + ' (' + $vm.Node + ')') }
        }
    }
    if ($refs.Count) { Stop-Rebuild ($refs.Count.ToString() + ' VM(s) still use ' + $SourceVolume + ': ' + ($refs -join ', ') + '. Run -Mode Migrate first (or move them manually).') }
    Write-Log 'No VM references the source volume.' 'OK'

    # 2. Nothing left on it except empty VM folders and system folders
    if ($src) {
        $files = @(Get-ChildItem -LiteralPath $src.Path -Recurse -Force -File -ErrorAction SilentlyContinue | Where-Object { $_.FullName -notmatch '\\System Volume Information\\|\\\$RECYCLE\.BIN\\' })
        if ($files.Count) {
            $list = ($files | Select-Object -First 15 | ForEach-Object { $_.FullName + ' (' + [math]::Round($_.Length / 1MB, 1) + ' MB)' }) -join '; '
            Stop-Rebuild ($files.Count.ToString() + ' file(s) still on ' + $src.Path + ': ' + $list + '. Move or delete them, then re-run.')
        }
        Write-Log ($src.Path + ' contains no files.') 'OK'
    }

    $freed = [double]$S.Source.FootprintOnPool
    if (-not (Confirm-Typed ('About to PERMANENTLY DELETE virtual disk ' + $SourceVolume + ' (' + (GB $S.Source.Size) + ' GB, frees ~' + (GB $freed) + ' GB of pool). This cannot be undone.') ('DELETE ' + $SourceVolume))) { return $false }

    if ($src) {
        Write-Log ('Removing CSV ' + $src.Name) 'INFO'
        Remove-ClusterSharedVolume -Name $src.Name | Out-Null
        Write-Log ('Removing cluster resource ' + $src.Name) 'INFO'
        Remove-ClusterResource -Name $src.Name -Force | Out-Null
    }
    Write-Log ('Removing virtual disk ' + $SourceVolume) 'INFO'
    Get-VirtualDisk -FriendlyName $SourceVolume | Remove-VirtualDisk -Confirm:$false
    Wait-StorageJobs 'after remove'
    $S2 = Get-State
    Write-Log ('Pool now ' + (GB $S2.PoolAlloc) + ' of ' + (GB $S2.PoolSize) + ' GB allocated (' + [math]::Round(100 * $S2.PoolAlloc / $S2.PoolSize, 0) + '%).') 'OK'
    return $true
}

function Invoke-Extend {
    Write-Log 'EXTEND new volume' 'STEP'
    $S = Get-State
    Test-Health $S
    Wait-StorageJobs 'before extend'
    if (-not $S.Target) { Stop-Rebuild ($NewVolume + ' not found.') }
    if ($S.Source) { Stop-Rebuild ($SourceVolume + ' still exists - run -Mode RemoveOld first so its capacity is free.') }
    $z = Get-Sizing $S 0
    $cur = [double]$S.Target.Size
    if ($z.FinalGB * 1GB -le $cur * 1.01) { Write-Log ($NewVolume + ' is already ' + (GB $cur) + ' GB (target ' + $z.FinalGB + ' GB) - nothing to do.') 'OK'; return }
    if ($z.FinalGB -gt $z.MaxFinalByReserveGB -and -not $AllowNoReserve) { Stop-Rebuild ('Final size ' + $z.FinalGB + ' GB would eat into the repair reserve (max ' + $z.MaxFinalByReserveGB + ' GB).') }
    $need = ($z.FinalGB * 1GB - $cur) * $z.Copies * 1.01
    if ($need -gt ($S.PoolSize - $S.PoolAlloc)) { Stop-Rebuild ('Extending to ' + $z.FinalGB + ' GB needs ~' + (GB $need) + ' GB of pool; only ' + (GB ($S.PoolSize - $S.PoolAlloc)) + ' GB free.') }

    # Do the partition work on the CSV owner - move ownership here first
    $csv = $S.TargetCsv
    if ($csv -and $csv.Owner -ne $env:COMPUTERNAME) {
        Write-Log ('Moving CSV ' + $csv.Name + ' ownership to ' + $env:COMPUTERNAME + ' (no VM downtime).') 'INFO'
        Move-ClusterSharedVolume -Name $csv.Name -Node $env:COMPUTERNAME | Out-Null
    }
    Write-Log ('Extending ' + $NewVolume + ' from ' + (GB $cur) + ' GB to ' + $z.FinalGB + ' GB.') 'INFO'
    $tiers = @(Get-VirtualDisk -FriendlyName $NewVolume | Get-StorageTier -ErrorAction SilentlyContinue)
    if ($tiers.Count -eq 1) {
        $tiers[0] | Resize-StorageTier -Size ($z.FinalGB * 1GB)
    } elseif ($tiers.Count -gt 1) {
        Stop-Rebuild ($NewVolume + ' has ' + $tiers.Count + ' tiers - resize the tiers manually (Resize-StorageTier).')
    } else {
        Get-VirtualDisk -FriendlyName $NewVolume | Resize-VirtualDisk -Size ($z.FinalGB * 1GB)
    }
    Wait-StorageJobs 'after virtual disk resize'
    $part = @(Get-VirtualDisk -FriendlyName $NewVolume | Get-Disk | Get-Partition | Where-Object { [string]$_.Type -eq 'Basic' } | Sort-Object Size -Descending)
    if ($part.Count -eq 0) { Stop-Rebuild 'Could not find the data partition on the new volume.' }
    $max = ($part[0] | Get-PartitionSupportedSize).SizeMax
    if ($max -gt $part[0].Size) {
        $part[0] | Resize-Partition -Size $max
        Write-Log ('Partition extended to ' + (GB $max) + ' GB.') 'OK'
    }
    $c2 = Get-CsvForVDisk $NewVolume
    $S2 = Get-State
    Write-Log ($NewVolume + ' at ' + $c2.Path + ': ' + (GB $c2.Size) + ' GB, ' + (GB $c2.Free) + ' GB free. Pool ' + [math]::Round(100 * $S2.PoolAlloc / $S2.PoolSize, 0) + '% allocated, ' + (GB ($S2.PoolSize - $S2.PoolAlloc)) + ' GB free (reserve ' + (GB $S2.Reserve) + ' GB).') 'OK'
}

# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
Write-Host ''
Write-Host 'S2D volume rebuild - CHANGES PRODUCTION STORAGE in Create/Migrate/RemoveOld/Extend modes.' -ForegroundColor Yellow
Write-Host 'Provided AS IS with no warranty. Run -Mode Plan first and take verified backups.' -ForegroundColor Yellow
Write-Host ''
foreach ($m in 'FailoverClusters', 'Storage', 'Hyper-V') { Import-Module $m -ErrorAction Stop }
$id = [Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()
if (-not $id.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) { throw 'Run elevated (Administrator).' }
Write-Log ('Mode ' + $Mode + ', source ' + $SourceVolume + ', new ' + $NewVolume + ', ' + $Resiliency + ', run by ' + $env:USERDOMAIN + '\' + $env:USERNAME + ' on ' + $env:COMPUTERNAME) 'INFO'

try {
    switch ($Mode) {
        'Plan'      { [void](Invoke-Plan) }
        'Create'    { Invoke-Create }
        'Migrate'   { Invoke-Migrate }
        'RemoveOld' { [void](Invoke-RemoveOld) }
        'Extend'    { Invoke-Extend }
        'All' {
            if (-not (Invoke-Plan)) { Stop-Rebuild 'Plan found blocking problems - fix them first.' }
            if (-not (Confirm-Typed 'Plan above. Verified backups of every listed VM must exist before continuing.' 'YES')) { return }
            Invoke-Create
            if (-not (Confirm-Typed ('New volume ready. Next: live-migrate VMs to ' + $NewVolume + '.') 'YES')) { return }
            Invoke-Migrate
            if (-not (Invoke-RemoveOld)) { Write-Log 'Stopped before removing the old volume. Re-run -Mode RemoveOld then -Mode Extend when ready.' 'WARN'; return }
            Invoke-Extend
            Write-Log 'All phases complete.' 'OK'
        }
    }
} catch {
    if ($_.Exception.Message -notmatch '^STOP: ') { Write-Log ('Error: ' + $_.Exception.Message) 'ERROR'; throw }
    exit 1
} finally {
    Write-Host ''
    Write-Host ('Log: ' + $script:Log) -ForegroundColor Cyan
}
