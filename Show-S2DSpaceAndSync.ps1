<#
.SYNOPSIS
    Read-only. Shows S2D pool and volume space, and proves every copy of every slab is present and in sync
    (for a nested two-way mirror: 4 copies per slab, 2 on each node, all Active). Console output, plus an optional
    HTML diagram that can refresh itself so you can watch a resync catch up.

.EXAMPLE
    .\Show-S2DSpaceAndSync.ps1                         # console only
.EXAMPLE
    .\Show-S2DSpaceAndSync.ps1 -Html                   # console + S2D-SpaceAndSync.html, opened in the browser
.EXAMPLE
    .\Show-S2DSpaceAndSync.ps1 -RefreshSec 60          # live: fast checks every minute, slab map on change or every 10 min
.EXAMPLE
    .\Show-S2DSpaceAndSync.ps1 -Quick                  # seconds: space and health, no slab map

.NOTES
    Run on a cluster node as administrator. Nothing is changed.
    The slab map (Get-PhysicalExtent) is the slow part. -Quick skips it and relies on volume / disk / job state only.
    In live mode the slab map is re-read every -SlabEveryMin minutes (default 10; every 2 while not in sync), or
    straight away when the quick state changes (a job starts or finishes, a disk or volume changes state); the fast checks run every refresh.
#>
[CmdletBinding()]
param(
    [string[]]$Volume,
    [switch]$Html,
    [string]$HtmlPath,
    [int]$RefreshSec = 0,
    [switch]$NoOpen,
    [switch]$NoConsole,
    [switch]$Quick,
    [int]$SlabEveryMin = 10,
    [ValidateSet('Auto', 'Light', 'Dark')]
    [string]$Theme = 'Auto'
)

$ErrorActionPreference = 'Stop'
function GB($b) { [math]::Round([double]$b / 1GB, 0) }
function Op($o) { (@($o) | ForEach-Object { [string]$_ }) -join ',' }
function HtmlEnc([string]$s) { [System.Net.WebUtility]::HtmlEncode($s) }
function Pct([double]$a, [double]$b) { if ($b -le 0) { return 0.0 }; return [math]::Round(100.0 * $a / $b, 1) }

# ======================================================================================== collect
function Step([string]$t) { Write-Host ('  [' + (Get-Date -Format 'HH:mm:ss') + '] ' + $t) -ForegroundColor DarkGray }

$script:SlabCache = @{}

function Get-SlabInfo($vd, $diskNode, $nodes, $exp) {
    Step ('Reading slab map for ' + $vd.FriendlyName + '...')
    $t0 = Get-Date
    $prev = $script:SlabCache[[string]$vd.FriendlyName]
    if ($prev) { Step ('  last read took ' + $prev.ReadSecs + ' s') } else { Step '  Get-PhysicalExtent gives no progress; on a large volume expect 1-5 minutes' }
    $cmd = Get-Command Get-PhysicalExtent -ErrorAction SilentlyContinue
    if ($cmd -and $cmd.ModuleName -eq 'Storage') {
        # Run the read in a second runspace (same process, nothing serialised) so we can print a heartbeat.
        $ps = [powershell]::Create()
        [void]$ps.AddScript('param($v) $v | Get-PhysicalExtent').AddArgument($vd)
        $h = $ps.BeginInvoke(); $last = Get-Date
        try {
            while (-not $h.AsyncWaitHandle.WaitOne(1000)) {
                if (((Get-Date) - $last).TotalSeconds -ge 15) {
                    $last = Get-Date
                    Step ('  still reading... ' + [int]((Get-Date) - $t0).TotalSeconds + ' s')
                }
            }
            $ext = @($ps.EndInvoke($h))
            if ($ps.Streams.Error.Count -and -not $ext.Count) { throw $ps.Streams.Error[0] }
        } finally { if (-not $h.IsCompleted) { [void]$ps.BeginStop($null, $null) }; $ps.Dispose() }
    } else {
        $ext = @($vd | Get-PhysicalExtent)
    }
    $tRead = [int]((Get-Date) - $t0).TotalSeconds
    Step ('  ' + $ext.Count + ' extents read in ' + $tRead + ' s; analysing...')
    $t1 = Get-Date

    # One pass over the CIM objects, copying just what we need into plain arrays (property access on CIM
    # objects is the expensive part on PowerShell 5.1, so each property is read exactly once).
    $nodeIdx = @{}; for ($i = 0; $i -lt $nodes.Count; $i++) { $nodeIdx[$nodes[$i]] = $i }
    $nN = $nodes.Count
    # Group extents into slabs with parallel lists. ::new() rather than New-Object, which is ~100x slower per call.
    $idx = @{}
    $sKey = [System.Collections.Generic.List[string]]::new()
    $sDisks = [System.Collections.Generic.List[object]]::new()
    $sAct = [System.Collections.Generic.List[object]]::new()
    foreach ($e in $ext) {
        $k = [string]$e.StorageTierUniqueId + '|' + ([uint64]$e.VirtualDiskOffset).ToString('D20') + '|' + ([int]$e.ColumnNumber).ToString('D4')
        $si = $idx[$k]
        if ($null -eq $si) {
            $si = $sKey.Count; $idx[$k] = $si; $sKey.Add($k)
            $sDisks.Add([System.Collections.Generic.List[string]]::new()); $sAct.Add([System.Collections.Generic.List[bool]]::new())
        }
        $sDisks[$si].Add([string]$e.PhysicalDiskUniqueId)
        $sAct[$si].Add(([string]$e.OperationalStatus) -eq 'Active')
    }
    # order slabs by tier, offset, column (native sort on the padded key)
    $keys = $sKey.ToArray()
    $ord = [int[]]::new($keys.Length); for ($i = 0; $i -lt $ord.Length; $i++) { $ord[$i] = $i }
    [array]::Sort($keys, $ord, [System.StringComparer]::Ordinal)
    $slabCount = $ord.Length

    $nodeActive = New-Object int[] $nN
    $patterns = @{}; $status = [int[]]::new($slabCount)
    $missing = 0; $extra = 0; $stale = 0; $unknown = 0; $notActive = 0; $sameDisk = 0
    $act = New-Object int[] $nN; $pre = New-Object int[] $nN
    # which disks hold copies of the same slab (= which disks mirror each other's data)
    $pairs = [System.Collections.Generic.Dictionary[string,int]]::new()
    $diskSlabs = [System.Collections.Generic.Dictionary[string,int]]::new()
    for ($i = 0; $i -lt $slabCount; $i++) {
        for ($j = 0; $j -lt $nN; $j++) { $act[$j] = 0; $pre[$j] = 0 }
        $seen = [System.Collections.Generic.HashSet[string]]::new()
        $o = $ord[$i]; $sd = $sDisks[$o]; $sa = $sAct[$o]
        for ($x = 0; $x -lt $sd.Count; $x++) {
            $dk = $sd[$x]
            $n = $diskNode[$dk]
            if (-not $n) { $unknown++; continue }
            $j = $nodeIdx[$n]
            $pre[$j]++
            # two copies of the same slab on one physical disk = that disk is a single point of failure for the slab
            if (-not $seen.Add($dk)) { $sameDisk++ }
            if ($sa[$x]) { $act[$j]++; $nodeActive[$j]++ } else { $notActive++ }
        }
        foreach ($dk in $seen) { $c0 = 0; [void]$diskSlabs.TryGetValue($dk, [ref]$c0); $diskSlabs[$dk] = $c0 + 1 }
        $ud = [string[]]@($seen); [array]::Sort($ud, [System.StringComparer]::Ordinal)
        for ($x = 0; $x -lt $ud.Length; $x++) {
            for ($y = $x + 1; $y -lt $ud.Length; $y++) {
                $pk = $ud[$x] + '|' + $ud[$y]; $c0 = 0; [void]$pairs.TryGetValue($pk, [ref]$c0); $pairs[$pk] = $c0 + 1
            }
        }
        $key = ''
        for ($j = 0; $j -lt $nN; $j++) { if ($j) { $key += '  ' }; $key += $nodes[$j] + ':' + $act[$j] }
        $patterns[$key] = 1 + [int]$patterns[$key]
        if ($null -ne $exp) {
            # 3 = copy absent, 2 = copy present but stale (being resynced), 1 = extra copies, 0 = exact
            $absent = $false; $short = $false; $over = $false
            for ($j = 0; $j -lt $nN; $j++) {
                if ($pre[$j] -lt $exp) { $absent = $true }
                if ($act[$j] -lt $exp) { $short = $true }
                if ($act[$j] -gt $exp) { $over = $true }
            }
            if ($absent) { $status[$i] = 3; $missing++ } elseif ($short) { $status[$i] = 2; $stale++ } elseif ($over) { $status[$i] = 1; $extra++ }
        }
    }
    # compress the slab map into at most 240 cells (worst status wins)
    $nb = [math]::Min(240, [math]::Max(1, $slabCount))
    $buckets = [int[]]::new($nb)
    for ($i = 0; $i -lt $slabCount; $i++) {
        $b = [int][math]::Floor([double]$i * $nb / $slabCount)
        if ($status[$i] -gt $buckets[$b]) { $buckets[$b] = $status[$i] }
    }
    $na = @{}; for ($j = 0; $j -lt $nN; $j++) { $na[$nodes[$j]] = $nodeActive[$j] }
    $tAn = [int]((Get-Date) - $t1).TotalSeconds
    Step ('  analysed ' + $slabCount + ' slabs in ' + $tAn + ' s')
    New-Object psobject -Property @{
        ReadAt = Get-Date; Secs = $tRead + $tAn; ReadSecs = $tRead
        Extents = $ext.Count; NotActive = $notActive; Unknown = $unknown
        Slabs = $slabCount; Missing = $missing; Stale = $stale; Extra = $extra; SameDisk = $sameDisk
        NodeActive = $na; Patterns = $patterns; Buckets = $buckets; Pairs = $pairs; DiskSlabs = $diskSlabs
    }
}

function Get-Snapshot([bool]$DoSlabs) {
    Step 'Reading pool, disks and nodes...'
    $pool  = @(Get-StoragePool -IsPrimordial $false)[0]
    if (-not $pool) { throw 'No S2D storage pool found. Run this on a cluster node, as administrator.' }
    $disks = @($pool | Get-PhysicalDisk)

    $diskNode = @{}
    foreach ($sn in @(Get-StorageNode)) {
        $nn = ($sn.Name -split '\.')[0]
        foreach ($d in @(Get-PhysicalDisk -StorageNode $sn -PhysicallyConnected)) { $diskNode[[string]$d.UniqueId] = $nn }
    }
    $nodes = @($diskNode.Values | Sort-Object -Unique)

    $fdState = @{}
    foreach ($fd in @(Get-StorageFaultDomain -Type StorageScaleUnit)) { $fdState[($fd.FriendlyName -split '\.')[0]] = Op $fd.OperationalStatus }

    $diskRows = @()
    foreach ($d in $disks) {
        $n = $diskNode[[string]$d.UniqueId]; if (-not $n) { $n = '?' }
        $diskRows += [pscustomobject]@{
            Node = $n; UniqueId = [string]$d.UniqueId; DeviceId = [string]$d.DeviceId; Name = [string]$d.FriendlyName; Serial = [string]$d.SerialNumber; MediaType = [string]$d.MediaType
            Usage = [string]$d.Usage; Size = [double]$d.Size; Allocated = [double]$d.AllocatedSize
            Health = [string]$d.HealthStatus; Op = (Op $d.OperationalStatus)
        }
    }
    # short disk labels: <short node>-d<n>, numbered per node in DeviceId order
    $shortNode = @{}
    foreach ($n in $nodes) { $t = ($n -split '-')[-1]; $shortNode[$n] = $t }
    if (@($shortNode.Values | Sort-Object -Unique).Count -ne $nodes.Count) { foreach ($n in $nodes) { $shortNode[$n] = $n } }
    $diskLabel = @{}
    foreach ($n in $nodes) {
        $k = 0
        foreach ($d in @($diskRows | Where-Object { $_.Node -eq $n } | Sort-Object { $v = 0; if ([int]::TryParse($_.DeviceId, [ref]$v)) { $v } else { [int]::MaxValue } }, Serial)) {
            $k++; $d | Add-Member -NotePropertyName Label -NotePropertyValue ($shortNode[$n] + '-d' + $k)
            $diskLabel[$d.UniqueId] = $d
        }
    }
    foreach ($d in $diskRows) { if (-not $d.PSObject.Properties['Label']) { $d | Add-Member -NotePropertyName Label -NotePropertyValue ('?-' + $d.Serial) } }
    $reserve = 0.0
    foreach ($n in $nodes) {
        $big = @($diskRows | Where-Object { $_.Node -eq $n -and $_.Usage -ne 'Journal' } | Sort-Object Size -Descending)
        if ($big.Count) { $reserve += $big[0].Size }
    }

    $jobs = @(Get-StorageJob | Where-Object { [string]$_.JobState -ne 'Completed' } |
              ForEach-Object { [pscustomobject]@{ Name = [string]$_.Name; Pct = [int]$_.PercentComplete; State = [string]$_.JobState } })

    $volInfo = @{}
    foreach ($v in @(Get-Volume | Where-Object { $_.FileSystemLabel })) { $volInfo[[string]$v.FileSystemLabel] = $v }

    $vols = @()
    foreach ($vd in @(Get-VirtualDisk | Where-Object { -not $Volume -or $Volume -contains $_.FriendlyName })) {
        $tiers = @($vd | Get-StorageTier)
        $copies = [int]$vd.NumberOfDataCopies
        foreach ($t in $tiers) { if ([int]$t.NumberOfDataCopies -gt $copies) { $copies = [int]$t.NumberOfDataCopies } }
        $res = if ($tiers.Count) { ($tiers | ForEach-Object { $_.ResiliencySettingName + '/' + $_.PhysicalDiskRedundancy + ' (' + $_.MediaType + ')' }) -join ' + ' }
               else { $vd.ResiliencySettingName + '/' + $vd.PhysicalDiskRedundancy }
        $exp = $null
        if ($nodes.Count -gt 0 -and $copies -gt 0 -and ($copies % $nodes.Count) -eq 0) { $exp = [int]($copies / $nodes.Count) }
        $kind = switch ($copies) { 4 { 'Nested two-way mirror' } 3 { 'Three-way mirror' } 2 { 'Two-way mirror' } default { 'Simple / parity' } }

        $si = $null
        $key = [string]$vd.FriendlyName
        if ($DoSlabs) {
            $si = Get-SlabInfo $vd $diskNode $nodes $exp
            $script:SlabCache[$key] = $si
        } elseif ($script:SlabCache.ContainsKey($key)) {
            $si = $script:SlabCache[$key]
        }
        $vi = $volInfo[[string]$vd.FriendlyName]
        $mp = @(); $mDisks = @()
        if ($si -and $si.Pairs) {
            foreach ($kv in $si.Pairs.GetEnumerator()) {
                $ab = $kv.Key -split '\|'; $da = $diskLabel[$ab[0]]; $db = $diskLabel[$ab[1]]
                if (-not $da -or -not $db) { continue }
                $mp += [pscustomobject]@{ A = $da.Label; B = $db.Label; ANode = $da.Node; BNode = $db.Node; Local = ($da.Node -eq $db.Node); Slabs = $kv.Value }
            }
            foreach ($kv in $si.DiskSlabs.GetEnumerator()) { $dd = $diskLabel[$kv.Key]; if ($dd) { $mDisks += [pscustomobject]@{ Label = $dd.Label; Node = $dd.Node; Serial = $dd.Serial; Slabs = $kv.Value } } }
            $mDisks = @($mDisks | Sort-Object Node, { [int](($_.Label -split '-d')[-1]) })
        }
        $vols += [pscustomobject]@{
            MirrorPairs = $mp; MirrorDisks = $mDisks
            Name = [string]$vd.FriendlyName; Size = [double]$vd.Size; Footprint = [double]$vd.FootprintOnPool
            Res = $res; Kind = $kind; Copies = $copies; ExpPerNode = $exp
            Health = [string]$vd.HealthStatus; Op = (Op $vd.OperationalStatus)
            VolSize = $(if ($vi) { [double]$vi.Size } else { 0.0 }); VolFree = $(if ($vi) { [double]$vi.SizeRemaining } else { 0.0 })
            HasSlabs = [bool]$si; SlabAt = $(if ($si) { $si.ReadAt } else { $null }); SlabSecs = $(if ($si) { $si.Secs } else { 0 })
            SlabSize = $(if ($si -and $si.Slabs) { [double]$vd.Size / $si.Slabs } else { 0.0 })
            Extents = $(if ($si) { $si.Extents } else { 0 }); NotActive = $(if ($si) { $si.NotActive } else { 0 }); Unknown = $(if ($si) { $si.Unknown } else { 0 })
            Slabs = $(if ($si) { $si.Slabs } else { 0 }); Missing = $(if ($si) { $si.Missing } else { 0 }); Stale = $(if ($si) { $si.Stale } else { 0 })
            Extra = $(if ($si) { $si.Extra } else { 0 }); SameDisk = $(if ($si) { $si.SameDisk } else { 0 })
            NodeActive = $(if ($si) { $si.NodeActive } else { @{} }); Patterns = $(if ($si) { $si.Patterns } else { @{} }); Buckets = $(if ($si) { $si.Buckets } else { @() })
        }
    }

    Step 'Done.'
    $overall = 'IN SYNC'
    if (@($vols | Where-Object { $_.Missing -or $_.SameDisk -or $_.Health -ne 'Healthy' }).Count -or @($diskRows | Where-Object { $_.Health -ne 'Healthy' }).Count) { $overall = 'DEGRADED' }
    elseif ($jobs.Count -or @($vols | Where-Object { $_.Op -ne 'OK' -or $_.NotActive -or $_.Stale }).Count -or @($diskRows | Where-Object { $_.Op -ne 'OK' }).Count) { $overall = 'RESYNCING' }

    [pscustomobject]@{
        Time = Get-Date; Cluster = $(try { (Get-Cluster).Name } catch { $env:COMPUTERNAME })
        PoolName = [string]$pool.FriendlyName; PoolSize = [double]$pool.Size; PoolAlloc = [double]$pool.AllocatedSize
        Reserve = $reserve; Nodes = $nodes; FaultDomains = $fdState; Disks = $diskRows; Jobs = $jobs; Volumes = $vols; Overall = $overall
    }
}

# ======================================================================================== mirror layout
# Which copy mirrors which, in words. Copies are numbered per node the same way the HTML numbers them.
function Get-MirrorText($v, $nodes) {
    $e = $v.ExpPerNode
    if ($null -eq $e -or $nodes.Count -lt 2) { return @($v.Kind + ': ' + $v.Copies + ' copies of every slab, each on a different disk.') }
    $grp = @(); $c = 1
    foreach ($n in $nodes) {
        $ids = @(); for ($r = 0; $r -lt $e; $r++) { $ids += $c; $c++ }
        $grp += , @($n, $ids)
    }
    $out = @()
    if ($e -ge 2) {
        foreach ($g in $grp) { $out += ('Copies ' + ($g[1] -join ' + ') + ' on ' + $g[0] + ' mirror each other inside that server (local mirror, different disks).') }
        $out += ('Across servers: ' + (($grp | ForEach-Object { 'copies ' + ($_[1] -join '+') + ' (' + $_[0] + ')' }) -join '  <==>  ') + '.')
        $out += ('Survives: a whole server down plus one more disk failure in the surviving server.')
    } else {
        $out += ('Across servers: ' + (($grp | ForEach-Object { 'copy ' + ($_[1] -join '+') + ' (' + $_[0] + ')' }) -join '  <==>  ') + '. No second copy inside a server.')
        $out += ('Survives: ' + $(if ($v.Copies -ge 3) { 'two failures (servers or disks).' } else { 'one server or one disk; a second failure on the other server takes the volume offline.' }))
    }
    $out
}

# ======================================================================================== console
function Write-Console($s) {
    $free = $s.PoolSize - $s.PoolAlloc; $usable = $free - $s.Reserve
    Write-Host ''
    Write-Host ('=== ' + $s.Cluster + '  ' + $s.Time.ToString('dd/MM/yyyy HH:mm:ss') + '  ' + $s.Overall + ' ===') -ForegroundColor $(switch ($s.Overall) { 'IN SYNC' { 'Green' } 'RESYNCING' { 'Yellow' } default { 'Red' } })
    Write-Host ''
    Write-Host '=== POOL ===' -ForegroundColor Cyan
    Write-Host ('  {0}: {1} GB raw, {2} GB allocated ({3}%), {4} GB free' -f $s.PoolName, (GB $s.PoolSize), (GB $s.PoolAlloc), (Pct $s.PoolAlloc $s.PoolSize), (GB $free))
    Write-Host ('  Repair reserve (largest capacity disk per node): {0} GB' -f (GB $s.Reserve))
    Write-Host ('  Free after reserve: {0} GB raw  =  ~{1} GB more nested-mirror volume (25%)  or  ~{2} GB two-way mirror (50%)' -f (GB $usable), (GB ($usable * 0.25)), (GB ($usable * 0.5))) -ForegroundColor $(if ($usable -lt 0) { 'Red' } else { 'Green' })

    Write-Host ''
    Write-Host '=== VOLUMES ===' -ForegroundColor Cyan
    foreach ($v in $s.Volumes) {
        $line = '  {0,-26} size {1,6} GB  footprint {2,6} GB  {3}' -f $v.Name, (GB $v.Size), (GB $v.Footprint), $v.Res
        if ($v.VolSize) { $line += ('  |  free in volume {0} GB of {1} GB ({2}% used)' -f (GB $v.VolFree), (GB $v.VolSize), [math]::Round((Pct ($v.VolSize - $v.VolFree) $v.VolSize), 0)) }
        Write-Host $line
    }

    Write-Host ''
    Write-Host '=== HEALTH ===' -ForegroundColor Cyan
    foreach ($k in ($s.FaultDomains.Keys | Sort-Object)) { $o = $s.FaultDomains[$k]; Write-Host ('  Node {0,-12} {1}' -f $k, $o) -ForegroundColor $(if ($o -eq 'OK') { 'Green' } else { 'Red' }) }
    $bad = @($s.Disks | Where-Object { $_.Health -ne 'Healthy' -or $_.Op -ne 'OK' })
    Write-Host ('  Pool disks: {0} total, {1} not Healthy/OK' -f $s.Disks.Count, $bad.Count) -ForegroundColor $(if ($bad.Count) { 'Red' } else { 'Green' })
    $bad | ForEach-Object { Write-Host ('    {0} {1} SN {2}: {3}/{4}' -f $_.Node, $_.Name, $_.Serial, $_.Health, $_.Op) -ForegroundColor Red }
    Write-Host ('  Storage jobs running: {0}' -f $s.Jobs.Count) -ForegroundColor $(if ($s.Jobs.Count) { 'Yellow' } else { 'Green' })
    $s.Jobs | ForEach-Object { Write-Host ('    {0} {1}% {2}' -f $_.Name, $_.Pct, $_.State) -ForegroundColor Yellow }

    Write-Host ''
    Write-Host '=== COPIES PER SLAB (is the mirror in sync?) ===' -ForegroundColor Cyan
    foreach ($v in $s.Volumes) {
        Write-Host ('  {0}: {1}/{2}' -f $v.Name, $v.Health, $v.Op) -ForegroundColor $(if ($v.Health -eq 'Healthy' -and $v.Op -eq 'OK') { 'Green' } else { 'Red' })
        if (-not $v.HasSlabs) { Write-Host '    Slab map not read (-Quick). Volume state above is from Storage Spaces itself.' -ForegroundColor DarkGray; continue }
        Write-Host ('    Slab map read {0} ({1} s), slab size {2} MB' -f $v.SlabAt.ToString('HH:mm:ss'), $v.SlabSecs, [math]::Round($v.SlabSize / 1MB)) -ForegroundColor DarkGray
        Write-Host ('    Extents: {0}  ({1} not Active)' -f $v.Extents, $v.NotActive) -ForegroundColor $(if ($v.NotActive) { 'Red' } else { 'Green' })
        $expected = if ($null -ne $v.ExpPerNode) { ($s.Nodes | ForEach-Object { $_ + ':' + $v.ExpPerNode }) -join '  ' } else { $null }
        Write-Host ('    Slabs: {0}.  Active copies per node:' -f $v.Slabs)
        foreach ($k in ($v.Patterns.Keys | Sort-Object)) {
            $good = ($expected -and $k -eq $expected)
            $short = $false
            if ($expected -and -not $good) { $short = [bool]@($k -split '  ' | Where-Object { [int](($_ -split ':')[1]) -lt $v.ExpPerNode }).Count }
            $msg = if ($good) { 'OK - in sync' } elseif (-not $expected) { '' } elseif ($short) { '<-- short of current copies (missing or resyncing), expected ' + $expected } else { 'OK - extra copies (metadata/boundary slab), nothing missing' }
            $col = if (-not $expected) { 'White' } elseif ($short) { 'Red' } else { 'Green' }
            Write-Host ('      {0,-40} {1,7} slabs  {2}' -f $k, $v.Patterns[$k], $msg) -ForegroundColor $col
        }
        if ($v.SameDisk) { Write-Host ('    ' + $v.SameDisk + ' copies share a physical disk with another copy of the same slab - one disk failure loses both') -ForegroundColor Red }
        else { Write-Host '    Copy placement: every copy of every slab is on a different physical disk' -ForegroundColor Green }
        Write-Host '    Mirror layout (which copy mirrors which):' -ForegroundColor Cyan
        foreach ($t in (Get-MirrorText $v $s.Nodes)) { Write-Host ('      ' + $t) }
        if ($v.MirrorPairs.Count) {
            Write-Host '    Disk partners (slabs each pair of disks holds copies of; S2D picks disks per slab, so data spreads across all pairs):' -ForegroundColor DarkGray
            foreach ($n in $s.Nodes) {
                $lp = @($v.MirrorPairs | Where-Object { $_.Local -and $_.ANode -eq $n } | Sort-Object A, B)
                if ($lp.Count) { Write-Host ('      local on {0}: {1}' -f $n, (($lp | ForEach-Object { $_.A + '<>' + $_.B + ' ' + $_.Slabs }) -join '   ')) }
            }
            $xp = @($v.MirrorPairs | Where-Object { -not $_.Local })
            if ($xp.Count) {
                $st = $xp | Measure-Object Slabs -Minimum -Maximum
                Write-Host ('      cross-server: {0} disk pairs share slabs, {1} to {2} slabs per pair' -f $xp.Count, $st.Minimum, $st.Maximum)
            }
            Write-Host ('      disks: ' + (($v.MirrorDisks | ForEach-Object { $_.Label + '=SN ' + $(if ($_.Serial.Length -gt 8) { $_.Serial.Substring($_.Serial.Length - 8) } else { $_.Serial }) }) -join '  ')) -ForegroundColor DarkGray
        }
        if ($v.Unknown) { Write-Host ('    {0} extents on disks not mapped to a node (disk not physically connected?)' -f $v.Unknown) -ForegroundColor Red }
    }
    Write-Host ''
    Write-Host 'In sync = every slab has at least the expected copies on each node, every extent Active, no jobs, all disks OK.' -ForegroundColor DarkGray
}

# ======================================================================================== change tracking (live mode)
$script:ChangeLog = [System.Collections.Generic.List[object]]::new()
$script:ChangeLogFile = $null

function Add-Change([string]$Level, [string]$Text) {
    $c = [pscustomobject]@{ Time = Get-Date; Level = $Level; Text = $Text }
    $script:ChangeLog.Insert(0, $c)
    if ($script:ChangeLog.Count -gt 500) { $script:ChangeLog.RemoveAt($script:ChangeLog.Count - 1) }
    if ($script:ChangeLogFile) { try { Add-Content -LiteralPath $script:ChangeLogFile -Value ($c.Time.ToString('yyyy-MM-dd HH:mm:ss') + "`t" + $Level.ToUpper() + "`t" + $Text) } catch { } }
    $col = switch ($Level) { 'bad' { 'Red' } 'warn' { 'Yellow' } 'ok' { 'Green' } default { 'Gray' } }
    Write-Host ('  CHANGE  ' + $Text) -ForegroundColor $col
}

function LevelOf([string]$state) { switch ($state) { 'IN SYNC' { 'ok' } 'RESYNCING' { 'warn' } default { 'bad' } } }

function Compare-Snapshot($o, $n) {
    if (-not $o) { Add-Change (LevelOf $n.Overall) ('Monitoring started. Cluster is ' + $n.Overall + '.'); return }

    if ($o.Overall -ne $n.Overall) { Add-Change (LevelOf $n.Overall) ('Cluster ' + $o.Overall + ' -> ' + $n.Overall) }

    foreach ($k in @($n.FaultDomains.Keys + $o.FaultDomains.Keys | Sort-Object -Unique)) {
        $a = $o.FaultDomains[$k]; $b = $n.FaultDomains[$k]
        if ($a -ne $b) { Add-Change $(if ($b -eq 'OK') { 'ok' } else { 'bad' }) ('Node ' + $k + ': ' + $(if ($a) { $a } else { 'absent' }) + ' -> ' + $(if ($b) { $b } else { 'absent' })) }
    }

    $od = @{}; foreach ($d in $o.Disks) { $od[$d.Node + '|' + $d.Serial] = $d }
    $nd = @{}; foreach ($d in $n.Disks) { $nd[$d.Node + '|' + $d.Serial] = $d }
    foreach ($k in $nd.Keys) {
        $b = $nd[$k]; $a = $od[$k]
        if (-not $a) { Add-Change 'warn' ('Disk ' + $b.Serial + ' on ' + $b.Node + ' appeared: ' + $b.Health + '/' + $b.Op); continue }
        if ($a.Health -ne $b.Health -or $a.Op -ne $b.Op) {
            $lv = if ($b.Health -eq 'Healthy' -and $b.Op -eq 'OK') { 'ok' } else { 'bad' }
            Add-Change $lv ('Disk ' + $b.Serial + ' on ' + $b.Node + ': ' + $a.Health + '/' + $a.Op + ' -> ' + $b.Health + '/' + $b.Op)
        }
    }
    foreach ($k in $od.Keys) { if (-not $nd.ContainsKey($k)) { $a = $od[$k]; Add-Change 'bad' ('Disk ' + $a.Serial + ' on ' + $a.Node + ' is no longer in the pool') } }

    $oj = @{}; foreach ($j in $o.Jobs) { $oj[$j.Name] = $j }
    $nj = @{}; foreach ($j in $n.Jobs) { $nj[$j.Name] = $j }
    foreach ($k in $nj.Keys) { if (-not $oj.ContainsKey($k)) { Add-Change 'warn' ('Storage job started: ' + $k + ' (' + $nj[$k].Pct + '%)') } }
    foreach ($k in $oj.Keys) { if (-not $nj.ContainsKey($k)) { Add-Change 'ok' ('Storage job finished: ' + $k) } }

    $ov = @{}; foreach ($v in $o.Volumes) { $ov[$v.Name] = $v }
    foreach ($b in $n.Volumes) {
        $a = $ov[$b.Name]; if (-not $a) { Add-Change 'info' ('Volume ' + $b.Name + ' appeared'); continue }
        if ($a.Health -ne $b.Health -or $a.Op -ne $b.Op) {
            Add-Change $(if ($b.Health -eq 'Healthy' -and $b.Op -eq 'OK') { 'ok' } elseif ($b.Health -eq 'Healthy') { 'warn' } else { 'bad' }) ($b.Name + ': ' + $a.Health + '/' + $a.Op + ' -> ' + $b.Health + '/' + $b.Op)
        }
        # slab map: only compare when it was actually re-read this cycle
        if ($b.HasSlabs -and $a.HasSlabs -and $b.SlabAt -ne $a.SlabAt) {
            if ($a.Missing -ne $b.Missing) { Add-Change $(if ($b.Missing) { 'bad' } else { 'ok' }) ($b.Name + ': slabs missing copies ' + $a.Missing + ' -> ' + $b.Missing) }
            if ($a.Stale -ne $b.Stale) {
                $pct = if ($b.Slabs) { [math]::Round(100.0 * ($b.Slabs - $b.Stale - $b.Missing) / $b.Slabs, 1) } else { 0 }
                Add-Change $(if ($b.Stale) { 'warn' } else { 'ok' }) ($b.Name + ': slabs resyncing ' + $a.Stale + ' -> ' + $b.Stale + ' (' + $pct + '% of slabs fully current)')
            }
            if ($a.SameDisk -ne $b.SameDisk) { Add-Change $(if ($b.SameDisk) { 'bad' } else { 'ok' }) ($b.Name + ': copies sharing a disk ' + $a.SameDisk + ' -> ' + $b.SameDisk) }
        } elseif ($b.HasSlabs -and -not $a.HasSlabs) {
            Add-Change $(if ($b.Missing) { 'bad' } elseif ($b.Stale) { 'warn' } else { 'ok' }) ($b.Name + ': slab map read - ' + $b.Slabs + ' slabs, ' + $b.Stale + ' resyncing, ' + $b.Missing + ' missing copies')
        }
        if ($a.VolSize -and $b.VolSize -and [math]::Abs($a.VolFree - $b.VolFree) -ge 1GB) {
            Add-Change 'info' ($b.Name + ': free space ' + (GB $a.VolFree) + ' -> ' + (GB $b.VolFree) + ' GB')
        }
    }
    if ([math]::Abs($o.PoolAlloc - $n.PoolAlloc) -ge 1GB) {
        $pa = Pct $n.PoolAlloc $n.PoolSize
        Add-Change $(if ($pa -ge 70) { 'warn' } else { 'info' }) ('Pool allocated ' + (GB $o.PoolAlloc) + ' -> ' + (GB $n.PoolAlloc) + ' GB (' + $pa + '%)')
    }
}

# ======================================================================================== html
function Export-Html($s, [string]$Path, [int]$Refresh) {
    $Palette = @{ ok = '#16a34a'; warn = '#d97706'; bad = '#dc2626'; free = '#e5e7eb'; reserve = '#fb923c'; other = '#94a3b8'; ink = '#0f172a'; mute = '#64748b' }
    $volCol = @('#2563eb', '#7c3aed', '#0d9488', '#db2777', '#ca8a04')
    $stCol = @{ 'IN SYNC' = $Palette.ok; 'RESYNCING' = $Palette.warn; 'DEGRADED' = $Palette.bad }
    $sb = New-Object System.Text.StringBuilder
    function A([string]$t) { [void]$sb.Append($t) }

    A '<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
    if ($Refresh -gt 0) { A ('<meta http-equiv="refresh" content="' + $Refresh + '">') }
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
    A ('<script>' + $themeJs.Replace('__DEF__', $Theme.ToLower()) + '</script>')
    A ('<title>' + (HtmlEnc $s.Cluster) + ' - S2D space and sync</title><style>')
    A ':root{--bg:#f1f5f9;--panel:#ffffff;--text:#0f172a;--text2:#334155;--muted:#64748b;--line:#e2e8f0;--line2:#eef2f7;--newrow:#fefce8;--legend:#475569;--accent:#2563eb}'
    A 'html[data-mode=dark]{--bg:#0f1419;--panel:#171e26;--text:#e2e8f0;--text2:#cbd5e1;--muted:#94a3b8;--line:#2a3542;--line2:#222c37;--newrow:#3a3212;--legend:#a3b0c0;--accent:#4c9be8}'
    A 'body{font-family:Segoe UI,system-ui,sans-serif;margin:0;background:var(--bg);color:var(--text)}main{max-width:1000px;margin:0 auto;padding:20px}'
    A 'h1{font-size:20px;margin:0}h2{font-size:15px;margin:0 0 10px}.sub{color:var(--muted);font-size:13px}'
    A '.card{background:var(--panel);border-radius:10px;padding:16px 18px;margin:14px 0;box-shadow:0 1px 3px rgba(0,0,0,.08);border:1px solid var(--line)}'
    A '.badge{display:inline-block;color:#fff;font-weight:600;padding:4px 12px;border-radius:999px;font-size:13px;margin-left:10px}'
    A '.kv{display:flex;flex-wrap:wrap;gap:8px 22px;font-size:13px;margin-top:8px}.kv b{font-weight:600}svg{display:block;width:100%;height:auto}'
    A '.legend{font-size:12px;color:var(--legend);display:flex;flex-wrap:wrap;gap:6px 16px;margin-top:6px}.sw{display:inline-block;width:11px;height:11px;border-radius:2px;margin-right:5px;vertical-align:-1px}'
    A 'table{border-collapse:collapse;font-size:12px;width:100%}td,th{padding:3px 6px;border-bottom:1px solid var(--line);text-align:left}'
    A '.explain{font-size:13px;line-height:1.55;color:var(--text2)}'
    A 'html[data-mode=dark] rect[fill="#fff"]{fill:#0f1419}html[data-mode=dark] [stroke="#fff"]{stroke:#171e26}'
    A 'html[data-mode=dark] rect[fill="#f8fafc"]{fill:#1b2430}html[data-mode=dark] rect[fill="#e5e7eb"]{fill:#2f3b48}'
    A 'html[data-mode=dark] text[fill="#0f172a"],html[data-mode=dark] tspan[fill="#0f172a"]{fill:#e2e8f0}html[data-mode=dark] text[fill="#64748b"]{fill:#94a3b8}'
    A 'html[data-mode=dark] rect[fill="#fed7aa"]{fill:#5a2a10}'
    A '#stale{display:none;background:#dc2626;color:#fff;font-weight:600;padding:10px 14px;border-radius:8px;margin-top:14px}'
    A '.chg{font-size:12.5px;width:100%;border-collapse:collapse}.chg td{padding:4px 6px;border-bottom:1px solid var(--line2);vertical-align:top}.chg .t{white-space:nowrap;color:var(--muted);width:1%}.chg .new td{background:var(--newrow);font-weight:600}'
    A '.themebtn{position:fixed;top:12px;right:14px;z-index:50;font:600 12px Segoe UI,system-ui,sans-serif;padding:6px 12px;border-radius:999px;cursor:pointer;border:1px solid var(--line);background:var(--panel);color:var(--text);box-shadow:0 1px 4px rgba(0,0,0,.15)}.themebtn:hover{border-color:var(--accent)}@media print{.themebtn{display:none}}'
    A '.dot{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:4px}'
    A '</style></head><body><button id="themeBtn" class="themebtn" onclick="cycleTheme()" title="Switch between automatic (follows Windows), light and dark">Theme</button><main><div id="stale"></div>'

    # ---- header
    A ('<div class="card"><h1>' + (HtmlEnc $s.Cluster) + ' &middot; S2D space and sync<span class="badge" style="background:' + $stCol[$s.Overall] + '">' + $s.Overall + '</span></h1>')
    A ('<div class="sub">Read ' + $s.Time.ToString('dd/MM/yyyy HH:mm:ss'))
    if ($Refresh -gt 0) { A (' &middot; live, re-reading every ' + $Refresh + ' s') }
    A '</div><div class="kv">'
    foreach ($k in ($s.FaultDomains.Keys | Sort-Object)) { $o = $s.FaultDomains[$k]; A ('<span>' + (HtmlEnc $k) + ': <b style="color:' + $(if ($o -eq 'OK') { $Palette.ok } else { $Palette.bad }) + '">' + (HtmlEnc $o) + '</b></span>') }
    $badDisks = @($s.Disks | Where-Object { $_.Health -ne 'Healthy' -or $_.Op -ne 'OK' }).Count
    A ('<span>Pool disks: <b style="color:' + $(if ($badDisks) { $Palette.bad } else { $Palette.ok }) + '">' + ($s.Disks.Count - $badDisks) + ' of ' + $s.Disks.Count + ' OK</b></span>')
    A ('<span>Storage jobs: <b style="color:' + $(if ($s.Jobs.Count) { $Palette.warn } else { $Palette.ok }) + '">' + $s.Jobs.Count + '</b></span>')
    foreach ($j in $s.Jobs) { A ('<span>' + (HtmlEnc $j.Name) + ' <b>' + $j.Pct + '%</b></span>') }
    A '</div></div>'

    # ---- change log (live mode)
    if ($Refresh -gt 0 -or $script:ChangeLog.Count -gt 1) {
        $newCount = @($script:ChangeLog | Where-Object { $_.Time -ge $s.Time }).Count
        A ('<div class="card"><h2>Changes detected' + $(if ($newCount) { ' <span class="badge" style="background:#ca8a04">' + $newCount + ' new this refresh</span>' } else { '' }) + '</h2>')
        if ($script:ChangeLog.Count -le 1) { A '<div class="sub">No changes since monitoring started.</div>' }
        A '<table class="chg">'
        $dotCol = @{ ok = $Palette.ok; warn = $Palette.warn; bad = $Palette.bad; info = $Palette.mute }
        $shown = 0
        foreach ($chg in $script:ChangeLog) {
            if ($shown -ge 60) { break }; $shown++
            $cls = if ($chg.Time -ge $s.Time) { ' class="new"' } else { '' }
            A ('<tr' + $cls + '><td class="t">' + $chg.Time.ToString('dd/MM HH:mm:ss') + '</td><td><span class="dot" style="background:' + $dotCol[$chg.Level] + '"></span>' + (HtmlEnc $chg.Text) + '</td></tr>')
        }
        A '</table>'
        if ($script:ChangeLog.Count -gt 60) { A ('<div class="sub" style="margin-top:6px">Showing the latest 60 of ' + $script:ChangeLog.Count + '. Full log: ' + (HtmlEnc $script:ChangeLogFile) + '</div>') }
        elseif ($script:ChangeLogFile) { A ('<div class="sub" style="margin-top:6px">Also written to ' + (HtmlEnc $script:ChangeLogFile) + '</div>') }
        A '</div>'
    }

    # ---- pool bar
    $BarW = 960.0; $X0 = 20.0; $sc = $BarW / [math]::Max(1.0, $s.PoolSize)
    $free = $s.PoolSize - $s.PoolAlloc
    $resShown = [math]::Min($s.Reserve, [math]::Max(0.0, $free)); $usable = $free - $resShown
    $segs = @(); $i = 0; $sumFp = 0.0
    foreach ($v in $s.Volumes) { $segs += , @($v.Name, $v.Footprint, $volCol[$i % $volCol.Count], ''); $sumFp += $v.Footprint; $i++ }
    $other = $s.PoolAlloc - $sumFp; if ($other -gt 1GB) { $segs += , @('Other', $other, $Palette.other, '') }
    $segs += , @('Repair reserve', $resShown, 'url(#hatch)', '')
    $segs += , @('Free', $usable, $Palette.free, '')
    A '<div class="card"><h2>Pool</h2><svg viewBox="0 0 1000 122" role="img">'
    A ('<defs><pattern id="hatch" width="8" height="8" patternUnits="userSpaceOnUse" patternTransform="rotate(45)"><rect width="8" height="8" fill="#fed7aa"/><line x1="0" y1="0" x2="0" y2="8" stroke="' + $Palette.reserve + '" stroke-width="4"/></pattern></defs>')
    $x = $X0
    foreach ($g in $segs) {
        $w = [math]::Max(0.0, [double]$g[1] * $sc)
        if ($w -le 0) { continue }
        A ('<rect x="' + [math]::Round($x, 1) + '" y="20" width="' + [math]::Round($w, 1) + '" height="44" fill="' + $g[2] + '" stroke="#fff" stroke-width="1"><title>' + (HtmlEnc $g[0]) + ': ' + (GB $g[1]) + ' GB</title></rect>')
        if ($w -gt 90) {
            $tc = if ($g[0] -eq 'Free' -or $g[0] -eq 'Repair reserve') { $Palette.ink } else { '#fff' }
            A ('<text x="' + [math]::Round($x + 8, 1) + '" y="39" font-size="13" font-weight="600" fill="' + $tc + '">' + (HtmlEnc $g[0]) + '</text>')
            A ('<text x="' + [math]::Round($x + 8, 1) + '" y="56" font-size="12" fill="' + $tc + '">' + (GB $g[1]) + ' GB</text>')
        }
        $x += $w
    }
    $m70 = $X0 + 0.70 * $BarW
    A ('<line x1="' + $m70 + '" y1="12" x2="' + $m70 + '" y2="72" stroke="' + $Palette.bad + '" stroke-width="2" stroke-dasharray="4 3"/>')
    A ('<text x="' + ($m70 - 4) + '" y="11" font-size="11" text-anchor="end" fill="' + $Palette.bad + '">70% Health Service warning</text>')
    $pa = Pct $s.PoolAlloc $s.PoolSize
    A ('<text x="' + $X0 + '" y="92" font-size="13" fill="' + $Palette.ink + '">' + (GB $s.PoolSize) + ' GB raw &middot; <tspan font-weight="600" fill="' + $(if ($pa -ge 70) { $Palette.bad } else { $Palette.ink }) + '">' + $pa + '% allocated</tspan> &middot; ' + (GB $free) + ' GB free, of which ' + (GB $s.Reserve) + ' GB is repair reserve</text>')
    A ('<text x="' + $X0 + '" y="112" font-size="13" fill="' + $(if ($usable -le 0) { $Palette.bad } else { $Palette.ok }) + '">Real headroom ' + (GB $usable) + ' GB raw = ~' + (GB ($usable * 0.25)) + ' GB nested-mirror volume or ~' + (GB ($usable * 0.5)) + ' GB two-way mirror</text>')
    A '</svg></div>'

    # ---- per volume: nesting and sync
    $i = 0
    foreach ($v in $s.Volumes) {
        $vc = $volCol[$i % $volCol.Count]; $i++
        $vst = if ($v.Missing -or $v.SameDisk -or $v.Health -ne 'Healthy') { 'DEGRADED' } elseif ($v.Op -ne 'OK' -or $v.NotActive -or $v.Stale) { 'RESYNCING' } else { 'IN SYNC' }
        $exp = $v.ExpPerNode
        A ('<div class="card"><h2><span class="sw" style="background:' + $vc + '"></span>' + (HtmlEnc $v.Name) + '<span class="badge" style="background:' + $stCol[$vst] + '">' + $vst + '</span></h2>')
        A ('<div class="kv"><span><b>' + (HtmlEnc $v.Kind) + '</b> (' + (HtmlEnc $v.Res) + ')</span><span>' + $v.Copies + ' copies' + $(if ($null -ne $exp) { ', ' + $exp + ' per node' } else { '' }) + '</span>')
        A ('<span>Size <b>' + (GB $v.Size) + ' GB</b></span><span>Pool footprint <b>' + (GB $v.Footprint) + ' GB</b></span>')
        if ($v.VolSize) { A ('<span>Used <b>' + (GB ($v.VolSize - $v.VolFree)) + ' GB</b>, free <b>' + (GB $v.VolFree) + ' GB</b></span>') }
        if ($v.HasSlabs) { A ('<span>' + $v.Slabs + ' slabs of ' + [math]::Round($v.SlabSize / 1MB) + ' MB, ' + $v.Extents + ' extents (slab map read ' + $v.SlabAt.ToString('HH:mm:ss') + ')</span>') }
        A '</div>'

        $nN = [math]::Max(1, $s.Nodes.Count); $gap = if ($nN -le 3) { 90.0 } else { 20.0 }; $pw = (960.0 - ($nN - 1) * $gap) / $nN
        $rows = if ($null -ne $exp) { $exp } else { 1 }
        $ph = 46 + $rows * 34
        $mt = @(Get-MirrorText $v $s.Nodes); $mh = $mt.Count * 18 + 10
        $hgt = 20 + $ph + 26 + 50 + 40 + $mh
        A ('<svg viewBox="0 0 1000 ' + $hgt + '" role="img">')
        # volume usage bar
        if ($v.VolSize) {
            $uw = 960.0 * ($v.VolSize - $v.VolFree) / $v.VolSize
            A ('<rect x="20" y="4" width="960" height="10" rx="5" fill="' + $Palette.free + '"/><rect x="20" y="4" width="' + [math]::Round([math]::Max(4.0, $uw), 1) + '" height="10" rx="5" fill="' + $vc + '"><title>Used ' + (GB ($v.VolSize - $v.VolFree)) + ' GB of ' + (GB $v.VolSize) + ' GB</title></rect>')
        }
        $y0 = 24.0
        for ($n = 0; $n -lt $s.Nodes.Count; $n++) {
            $node = $s.Nodes[$n]; $px = 20 + $n * ($pw + $gap)
            $fo = $s.FaultDomains[$node]; $fc = if ($fo -eq 'OK') { $Palette.ok } else { $Palette.bad }
            $act = [int]$v.NodeActive[$node]
            if ($n -gt 0 -and $gap -gt 40 -and $null -ne $exp) {
                # connector: this node's copies mirror the previous node's copies
                $cx1 = $px - $gap + 8; $cx2 = $px - 8; $cy = $y0 + $ph / 2 + 6; $cm = ($cx1 + $cx2) / 2
                A ('<line x1="' + ($cx1 + 6) + '" y1="' + $cy + '" x2="' + ($cx2 - 6) + '" y2="' + $cy + '" stroke="' + $vc + '" stroke-width="2.5"/>')
                A ('<path d="M' + $cx1 + ' ' + $cy + ' l9 -6 v12 z M' + $cx2 + ' ' + $cy + ' l-9 -6 v12 z" fill="' + $vc + '"/>')
                A ('<text x="' + $cm + '" y="' + ($cy - 10) + '" font-size="11" font-weight="600" text-anchor="middle" fill="' + $Palette.ink + '">mirror</text>')
                A ('<text x="' + $cm + '" y="' + ($cy + 20) + '" font-size="10" text-anchor="middle" fill="' + $Palette.mute + '">across servers</text>')
            }
            $want = if ($null -ne $exp) { $v.Slabs * $exp } else { 0 }
            A ('<rect x="' + $px + '" y="' + $y0 + '" width="' + $pw + '" height="' + $ph + '" rx="8" fill="#f8fafc" stroke="' + $fc + '" stroke-width="1.5"/>')
            A ('<text x="' + ($px + 12) + '" y="' + ($y0 + 22) + '" font-size="14" font-weight="600" fill="' + $Palette.ink + '">' + (HtmlEnc $node) + '</text>')
            A ('<text x="' + ($px + $pw - 12) + '" y="' + ($y0 + 22) + '" font-size="12" text-anchor="end" fill="' + $fc + '">node ' + (HtmlEnc $fo) + $(if ($v.HasSlabs) { ' &middot; ' + $act + ' active extents' } else { '' }) + '</text>')
            for ($r = 0; $r -lt $rows; $r++) {
                $ry = $y0 + 36 + $r * 34
                $pctN = if ($want -gt 0) { [math]::Min(100.0, 100.0 * $act / $want) } else { 100.0 }
                $bc = if ($pctN -ge 100) { $vc } elseif ($v.Missing) { $Palette.bad } else { $Palette.warn }
                if (-not $v.HasSlabs) { $pctN = 100.0; $bc = $Palette.other }
                $fillTxt = if ($pctN -ge 100) { '#fff' } else { $Palette.ink }
                $bw = $pw - 24
                A ('<rect x="' + ($px + 12) + '" y="' + $ry + '" width="' + $bw + '" height="26" rx="5" fill="' + $Palette.free + '"/>')
                A ('<rect x="' + ($px + 12) + '" y="' + $ry + '" width="' + [math]::Round($bw * $pctN / 100.0, 1) + '" height="26" rx="5" fill="' + $bc + '"/>')
                $cn = $n * $rows + $r + 1
                $partner = ''
                if ($rows -ge 2) { $o = @(); for ($q = 0; $q -lt $rows; $q++) { if ($q -ne $r) { $o += ($n * $rows + $q + 1) } }; $partner = ' &#8644; copy ' + ($o -join '+') + ' (local mirror)' }
                $lbl = 'Copy ' + $cn + ' of ' + $v.Copies + $partner + ' &middot; ' + (GB $v.Size) + ' GB &middot; ' + $(if ($v.HasSlabs) { [string][math]::Round($pctN, 1) + '% current' } else { 'not checked (-Quick)' })
                A ('<text x="' + ($px + 22) + '" y="' + ($ry + 17.5) + '" font-size="12" font-weight="600" fill="' + $fillTxt + '">' + $lbl + '</text>')
            }
        }
        # mirror layout in words
        for ($q = 0; $q -lt $mt.Count; $q++) {
            A ('<text x="20" y="' + ($y0 + $ph + 20 + $q * 18) + '" font-size="12.5" fill="' + $(if ($q -eq $mt.Count - 1) { $Palette.mute } else { $Palette.ink }) + '">' + (HtmlEnc $mt[$q]) + '</text>')
        }
        # slab map
        $sy = $y0 + $ph + 26 + $mh
        if (-not $v.HasSlabs) {
            A ('<text x="20" y="' + ($sy + 20) + '" font-size="13" fill="' + $Palette.mute + '">Slab map not read (-Quick). Run without -Quick to check every copy of every slab.</text></svg></div>')
            continue
        }
        A ('<text x="20" y="' + ($sy - 8) + '" font-size="12" fill="' + $Palette.mute + '">Slab map: the volume from start (left) to end (right). ' + $v.Buckets.Count + ' cells, each ~' + [math]::Ceiling($v.Slabs / [double]$v.Buckets.Count) + ' slabs (~' + [math]::Round([math]::Ceiling($v.Slabs / [double]$v.Buckets.Count) * $v.SlabSize / 1GB, 1) + ' GB of the volume). A cell shows its worst slab.</text>')
        $cw = 960.0 / $v.Buckets.Count
        for ($b = 0; $b -lt $v.Buckets.Count; $b++) {
            $col = switch ($v.Buckets[$b]) { 0 { $Palette.ok } 1 { '#86efac' } 2 { $Palette.warn } default { $Palette.bad } }
            A ('<rect x="' + [math]::Round(20 + $b * $cw, 2) + '" y="' + $sy + '" width="' + [math]::Round([math]::Max(1.0, $cw - 0.6), 2) + '" height="30" fill="' + $col + '"/>')
        }
        $msg = if ($v.Missing) { $v.Missing.ToString() + ' slabs MISSING copies' } elseif ($v.Stale) { $v.Stale.ToString() + ' slabs resyncing (a copy exists but is out of date)' } else { 'every slab has all ' + $v.Copies + ' copies, all current' }
        if ($v.Extra) { $msg += '; ' + $v.Extra + ' slab(s) with extra copies (harmless)' }
        if ($v.NotActive) { $msg += '; ' + $v.NotActive + ' extents not Active (stale / rebuilding)' }
        $msg += $(if ($v.SameDisk) { '; ' + $v.SameDisk + ' copies SHARE A DISK with another copy of the same slab' } else { '; every copy on a different disk' })
        A ('<text x="20" y="' + ($sy + 50) + '" font-size="13" font-weight="600" fill="' + $(if ($v.Missing -or $v.SameDisk) { $Palette.bad } elseif ($v.NotActive -or $v.Stale) { $Palette.warn } else { $Palette.ok }) + '">' + (HtmlEnc $msg) + '</text>')
        A '</svg>'
        A ('<div class="legend"><span><span class="sw" style="background:' + $Palette.ok + '"></span>all copies</span><span><span class="sw" style="background:#86efac"></span>extra copies</span><span><span class="sw" style="background:' + $Palette.warn + '"></span>resyncing</span><span><span class="sw" style="background:' + $Palette.bad + '"></span>missing copies</span></div>')
        if ($v.MirrorDisks.Count -ge 2) {
            # disk partner matrix: how many slabs each pair of disks both hold a copy of
            $pm = @{}; foreach ($p in $v.MirrorPairs) { $pm[$p.A + '|' + $p.B] = $p; $pm[$p.B + '|' + $p.A] = $p }
            $maxL = 1; $maxX = 1
            foreach ($p in $v.MirrorPairs) { if ($p.Local) { if ($p.Slabs -gt $maxL) { $maxL = $p.Slabs } } elseif ($p.Slabs -gt $maxX) { $maxX = $p.Slabs } }
            A '<details style="margin-top:12px"><summary style="cursor:pointer;font-size:13px;font-weight:600">Disk mirror partners: which disks hold copies of the same slabs</summary>'
            A '<div class="explain" style="margin:8px 0">Storage Spaces does not pair disks for life: each slab picks its own set of disks, so every disk shares data with many others. Each cell is the number of slabs both disks hold a copy of. <b style="color:#2563eb">Blue</b> = same server (local mirror partners), <b style="color:#0d9488">teal</b> = other server (cross-server partners); darker = more shared. Diagonal = slabs on that disk. An even spread is what you want; a disk with far more than its peers is a hotspot, and a blank where you expect data means a disk is not taking part.</div>'
            A '<div style="overflow-x:auto"><table class="pm" style="width:auto;font-size:11.5px;text-align:center"><tr><th></th>'
            foreach ($d in $v.MirrorDisks) { A ('<th style="text-align:center" title="' + (HtmlEnc ($d.Node + ' SN ' + $d.Serial)) + '">' + (HtmlEnc $d.Label) + '</th>') }
            A '</tr>'
            foreach ($a in $v.MirrorDisks) {
                A ('<tr><th title="' + (HtmlEnc ($a.Node + ' SN ' + $a.Serial)) + '">' + (HtmlEnc $a.Label) + '</th>')
                foreach ($b in $v.MirrorDisks) {
                    if ($a.Label -eq $b.Label) { A ('<td style="text-align:center;font-weight:600;color:var(--muted)">' + $a.Slabs + '</td>'); continue }
                    $p = $pm[$a.Label + '|' + $b.Label]
                    if (-not $p) { A '<td style="text-align:center;color:var(--muted)">&middot;</td>'; continue }
                    $al = if ($p.Local) { 0.15 + 0.6 * $p.Slabs / $maxL } else { 0.15 + 0.6 * $p.Slabs / $maxX }
                    $rgb = if ($p.Local) { '37,99,235' } else { '13,148,136' }
                    A ('<td style="text-align:center;background:rgba(' + $rgb + ',' + [math]::Round($al, 2).ToString([Globalization.CultureInfo]::InvariantCulture) + ')" title="' + (HtmlEnc ($a.Label + ' and ' + $b.Label + ': ' + $p.Slabs + ' slabs')) + '">' + $p.Slabs + '</td>')
                }
                A '</tr>'
            }
            A '</table></div></details>'
        }
        A '</div>'
    }

    # ---- disks
    A '<div class="card"><h2>Physical disks (bar = allocated of capacity)</h2>'
    $nN = [math]::Max(1, $s.Nodes.Count); $pw = (960.0 - ($nN - 1) * 20) / $nN
    A '<svg viewBox="0 0 1000 200" role="img">'
    for ($n = 0; $n -lt $s.Nodes.Count; $n++) {
        $node = $s.Nodes[$n]; $px = 20 + $n * ($pw + 20)
        $nd = @($s.Disks | Where-Object { $_.Node -eq $node } | Sort-Object Usage, MediaType, Serial)
        A ('<text x="' + $px + '" y="14" font-size="13" font-weight="600" fill="' + $Palette.ink + '">' + (HtmlEnc $node) + ' &middot; ' + $nd.Count + ' disks</text>')
        if (-not $nd.Count) { continue }
        $maxS = ($nd | Measure-Object Size -Maximum).Maximum
        $dw = [math]::Min(70.0, ($pw - 10) / $nd.Count)
        for ($k = 0; $k -lt $nd.Count; $k++) {
            $d = $nd[$k]; $dx = $px + $k * $dw
            $hh = 120.0 * $d.Size / $maxS; $ah = if ($d.Size) { $hh * $d.Allocated / $d.Size } else { 0 }
            $ok = ($d.Health -eq 'Healthy' -and $d.Op -eq 'OK')
            $fc = if (-not $ok) { $Palette.bad } elseif ($d.Usage -eq 'Journal') { '#a855f7' } else { '#3b82f6' }
            $tip = $d.Name + ' SN ' + $d.Serial + ' | ' + $d.MediaType + ' ' + $d.Usage + ' | ' + (GB $d.Size) + ' GB, ' + (GB $d.Allocated) + ' GB allocated | ' + $d.Health + '/' + $d.Op
            A ('<g><title>' + (HtmlEnc $tip) + '</title>')
            A ('<rect x="' + [math]::Round($dx + 4, 1) + '" y="' + [math]::Round(150 - $hh, 1) + '" width="' + [math]::Round($dw - 8, 1) + '" height="' + [math]::Round($hh, 1) + '" rx="3" fill="#fff" stroke="' + $fc + '" stroke-width="1.5"/>')
            A ('<rect x="' + [math]::Round($dx + 4, 1) + '" y="' + [math]::Round(150 - $ah, 1) + '" width="' + [math]::Round($dw - 8, 1) + '" height="' + [math]::Round($ah, 1) + '" rx="3" fill="' + $fc + '" opacity=".85"/>')
            $sn = if ($d.Serial.Length -gt 6) { $d.Serial.Substring($d.Serial.Length - 6) } else { $d.Serial }
            A ('<text x="' + [math]::Round($dx + $dw / 2, 1) + '" y="166" font-size="10" text-anchor="middle" fill="' + $Palette.mute + '">' + (HtmlEnc $sn) + '</text>')
            A ('<text x="' + [math]::Round($dx + $dw / 2, 1) + '" y="180" font-size="10" text-anchor="middle" fill="' + $Palette.mute + '">' + (HtmlEnc $(if ($d.Usage -eq 'Journal') { 'cache' } else { [string](GB $d.Size) + 'G' })) + '</text>')
            if (-not $ok) { A ('<text x="' + [math]::Round($dx + $dw / 2, 1) + '" y="194" font-size="10" font-weight="600" text-anchor="middle" fill="' + $Palette.bad + '">' + (HtmlEnc $d.Op) + '</text>') }
            A '</g>'
        }
    }
    A '</svg><div class="legend"><span><span class="sw" style="background:#3b82f6"></span>capacity</span><span><span class="sw" style="background:#a855f7"></span>cache (journal)</span><span><span class="sw" style="background:#dc2626"></span>not Healthy/OK</span><span>Hover a disk for detail.</span></div></div>'

    A '<div class="card"><h2>How to read the slab map</h2><div class="explain">'
    A '<p style="margin:0 0 8px">Storage Spaces cuts every volume into fixed-size pieces called <b>slabs</b> (256 MB on a normal volume). Each slab is stored as several <b>copies</b> on different disks: a nested two-way mirror keeps <b>4 copies of every slab, 2 on each server</b>, each on a different disk. Every copy is called an extent.</p>'
    A '<p style="margin:0 0 8px">The strip is the volume laid out from its first byte (left) to its last (right). The real map has thousands of slabs, so each cell stands for a run of neighbouring slabs and takes the colour of the worst one in it. It shows where in the volume a problem is, not where on a physical disk.</p>'
    A '<p style="margin:0 0 8px"><b style="color:#16a34a">Green</b>: every slab in the cell has all its copies, all current. <b style="color:#65a30d">Light green</b>: a slab has more copies than needed (normal for a metadata slab). <b style="color:#d97706">Amber</b>: a copy exists but is out of date, typically on the server that was just rebooted; Storage Spaces is resyncing it. <b style="color:#dc2626">Red</b>: a copy is gone and has nowhere to be rebuilt yet (failed disk, not enough free space); that part of the volume has reduced protection.</p>'
    A '<p style="margin:0">During patching: after a server comes back, its copies turn amber and go green as the resync catches up. <b>Do not restart the other server until the whole strip is green and the badge says IN SYNC.</b></p></div></div>'
    A '<div class="sub" style="text-align:center;margin:8px 0 20px">Show-S2DSpaceAndSync.ps1 &middot; read-only &middot; in sync = every slab has its full set of copies on each node, all extents Active, no storage jobs</div>'
    $readMs = [DateTimeOffset]::new($s.Time).ToUnixTimeMilliseconds()
    A ('<script>(function(){var t=' + $readMs + ',r=' + $Refresh + ';')
    A 'try{var y=sessionStorage.getItem("s2dScroll");if(y)window.scrollTo(0,parseInt(y,10));window.addEventListener("scroll",function(){sessionStorage.setItem("s2dScroll",String(window.scrollY));});}catch(e){}'
    A 'if(r>0){var age=(Date.now()-t)/1000;if(age>r*3+300){var d=document.getElementById("stale");d.style.display="block";d.textContent="STALE: this page was last updated "+Math.round(age/60)+" min ago. The script has stopped or is stuck - what you see is not current.";}}'
    A '})();</script>'
    A '</main></body></html>'

    $tmp = $Path + '.tmp'
    [System.IO.File]::WriteAllText($tmp, $sb.ToString(), (New-Object System.Text.UTF8Encoding $false))
    Move-Item -LiteralPath $tmp -Destination $Path -Force
}

# ======================================================================================== main
if (($Html -or $RefreshSec -gt 0) -and -not $HtmlPath) { $HtmlPath = (Get-Location).Path + [System.IO.Path]::DirectorySeparatorChar + 'S2D-SpaceAndSync.html' }
$first = $true
$prevSnap = $null
if ($RefreshSec -gt 0 -and $HtmlPath) { $script:ChangeLogFile = [System.IO.Path]::ChangeExtension($HtmlPath, $null).TrimEnd('.') + '-changes.log' }
$lastSlab = [datetime]::MinValue
$lastSig = $null
do {
    # fast checks every time; the slow slab walk only when needed
    $sig = $null
    try {
        $sig = ((@(Get-VirtualDisk | ForEach-Object { $_.FriendlyName + '=' + $_.HealthStatus + '/' + (Op $_.OperationalStatus) }) +
                 @(Get-StorageJob | Where-Object { [string]$_.JobState -ne 'Completed' } | ForEach-Object { 'job:' + $_.Name }) +
                 @(Get-PhysicalDisk | Where-Object { [string]$_.HealthStatus -ne 'Healthy' -or (Op $_.OperationalStatus) -ne 'OK' } | ForEach-Object { 'disk:' + $_.UniqueId + '=' + (Op $_.OperationalStatus) })) | Sort-Object) -join ';'
    } catch { }
    $doSlabs = $false
    if (-not $Quick) {
        if ($first) { $doSlabs = $true }
        elseif ($sig -ne $lastSig) { $doSlabs = $true; Step 'State changed - re-reading slab map.' }
        else {
            # while not in sync, re-read the slab map more often so resync progress shows up on the page
            $every = if ($prevSnap -and $prevSnap.Overall -ne 'IN SYNC') { [math]::Min(2, $SlabEveryMin) } else { $SlabEveryMin }
            if (((Get-Date) - $lastSlab).TotalMinutes -ge $every) { $doSlabs = $true }
        }
    }
    $lastSig = $sig
    if ($doSlabs) { $lastSlab = Get-Date }
    $snap = Get-Snapshot $doSlabs
    if ($RefreshSec -gt 0) { Compare-Snapshot $prevSnap $snap }
    $prevSnap = $snap
    if (-not $NoConsole) { Write-Console $snap }
    if ($HtmlPath) {
        Export-Html $snap $HtmlPath $RefreshSec
        Write-Host ('  HTML: ' + $HtmlPath) -ForegroundColor DarkGray
        if ($first -and -not $NoOpen) { try { Start-Process $HtmlPath } catch { } }
    }
    $first = $false
    if ($RefreshSec -gt 0) { Write-Host ('  Next read in ' + $RefreshSec + ' s (Ctrl+C to stop)') -ForegroundColor DarkGray; Start-Sleep -Seconds $RefreshSec }
} while ($RefreshSec -gt 0)
