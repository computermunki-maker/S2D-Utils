# S2D Upgrade Readiness

`Test-S2DUpgradeReadiness.ps1` is a read-only pre-flight check for an in-place / rolling OS upgrade of a
Storage Spaces Direct (S2D) Hyper-V cluster (Windows Server 2019/2022 -> 2025). Vendor agnostic.

It writes two files:

- **Excel workbook** (built natively, no Excel or modules needed) - every check rated FAIL / WARN / INFO / PASS with a fix,
  plus inventory sheets.
- **HTML report** (single self-contained file) - verdict, blockers, filterable checks, and four diagrams:
  cluster topology (colour-coded networks with function badges), storage stack (disks > pool > mirror > volume > CSV > VMs),
  physical disks per node, and local disks/partitions.

## Usage

```powershell
# From a cluster node (or a management host with WinRM to every node), as local admin
.\Test-S2DUpgradeReadiness.ps1 -ClusterName <cluster or node>

# Add BMC health / PSUs / fans / event log / full firmware inventory (read-only BMC account is enough)
.\Test-S2DUpgradeReadiness.ps1 -ClusterName <cluster> -BmcCredential (Get-Credential)

# Also run Test-Cluster (Inventory, Network, System Configuration, S2D)
.\Test-S2DUpgradeReadiness.ps1 -ClusterName <cluster> -RunValidation
```

| Parameter | Purpose |
|---|---|
| `-TargetVersion` | `2025` (default), `2022` or `2019` - re-run per pass with the next version |
| `-OutputPath` | `.xlsx` path; the `.html` is written alongside |
| `-NoHtml` | Skip the HTML report |
| `-EventsSince` | Only count event-log errors after this time, e.g. after a fix |
| `-Credential` | WinRM credential for the nodes |
| `-BmcAddress` | Override auto-discovered BMC addresses: `@{ 'NODE1'='10.0.0.11' }` |
| `-BmcCredential` | Redfish credential for iLO / iDRAC / XCC |
| `-RunValidation` | Run `Test-Cluster` (non-disruptive, several minutes) |
| `-PatchAgeDays`, `-MinFreeGB`, `-FirmwareAgeMonths`, `-MaxClockSkewSec` | Thresholds |

## What it checks

- **Upgrade path** - cluster rolling upgrades go one version per pass (2016 -> 2019 -> 2022 -> 2025); the report warns
  when more than one pass is needed, lists each pass, and FAILs if a previous pass was never finalised
  (functional level / storage pool version behind the node OS). Also edition (Datacenter), install type/language consistency
- **Quorum** - witness present/online, file share witness independence and SMB signing (2025)
- **Cluster** - node state, mixed-mode, CAU, failed groups, networks/interfaces, CSV redirected I/O
- **Networks** - function of each network (management, heartbeat, SMB/S2D from live SMB connections, RDMA,
  live migration order, VM switch), RDMA/PFC/DCBX, SET risk, inbox drivers
- **Storage** - pool/virtual disk/physical disk health, storage jobs, Health Service faults, reserve capacity,
  resiliency + fault domain per volume (nested mirror and nested mirror-accelerated parity recognised), volume format,
  pool settings (RetireMissingPhysicalDisks), drive symmetry, thin overcommit (worst-case footprint summed per tier).
  Cache: tier type (none / hybrid / all-flash), cache-to-capacity binding ratio per node, cache hit/miss ratio per node
  (5 s sample of the Cluster Storage Hybrid Disks counters), CSV in-memory block cache, and an advisory row for each
  mirror-accelerated parity volume (prefer mirror for VM/VDI/RDS workloads)
- **Hyper-V** - live migration auth (CredSSP vs Credential Guard on 2025), non-clustered VMs, VMs off CSV, local ISOs
- **Domain controllers** - DC placement relative to the cluster (clustered, node-local, external)
- **OS / health** - pending reboot, patch age, free space, BitLocker, power plan, problem devices, boot disk layout
  and redundancy, recent cluster/storage/Hyper-V/SMB errors interpreted in plain English
- **Hardware / firmware** - known-unsupported generations, TPM, Secure Boot, BIOS age, ESRT, disk firmware,
  driver/firmware consistency across nodes
- **BMC** - in-band IPMI discovery (IP, MAC, VLAN, firmware) and optional Redfish health, PSUs, fans, temps,
  IML/SEL (30 days) and firmware inventory (iLO 4/5/6, iDRAC 8/9, XCC)

## Requirements

- Windows PowerShell 5.1 (also runs on PowerShell 7); pure ASCII source
- FailoverClusters and Storage modules on the nodes; WinRM between the run host and nodes
- Read-only: makes no changes to the cluster, nodes or BMCs

## Notes

- Hardware support results are a pattern list, not a live vendor lookup - confirm against the vendor OS support matrix
  and the Windows Server Catalog (SDDC) for NICs, HBAs and drives.
- Reports contain host names, IPs, serial numbers and VM names. Treat them as internal documents.

## Invoke-S2DVolumeRebuild.ps1 - right-size a volume (optionally to nested resiliency)

ReFS volumes cannot shrink, so an oversized fixed volume ties up pool capacity and repair reserve
for good. This script replaces it with a right-sized volume and live-migrates the VMs across.

| Mode | What it does |
|---|---|
| `Plan` (default) | Read-only: health, capacity maths, initial/final sizes, VM list, nested vs two-way comparison |
| `Create` | New volume at a small initial size that fits beside the old one (CSVFS_ReFS) |
| `Migrate` | `Move-VMStorage` per VM on its owning node, smallest first, live; refreshes cluster VM config |
| `RemoveOld` | Refuses while any VM or file still uses the old volume; typed `DELETE <name>` to remove |
| `Extend` | Grows the new volume (tier or virtual disk + partition) once the old capacity is free |
| `All` | Every phase in order with confirmation between them |

```powershell
.\Invoke-S2DVolumeRebuild.ps1 -SourceVolume VMOS -NewVolume VMStore                                        # plan
.\Invoke-S2DVolumeRebuild.ps1 -SourceVolume VMOS -NewVolume VMStore -Resiliency NestedTwoWayMirror -Mode All
```

- `-Resiliency NestedTwoWayMirror` (2-node, Server 2019+): survives one node down plus a drive failure; usable capacity 25% of raw.
- Default final size keeps the pool at or below 70% allocated and leaves the repair reserve free. Override with `-FinalSizeGB`.
- Every phase re-checks health, waits for storage jobs and detects work already done, so it can be re-run after a stop.
- Only VMs whose files are all on the source volume are moved; anything else is listed for manual handling.
- Logs to `S2D-VolumeRebuild_<timestamp>.log`.
- This script **changes production storage and deletes a volume**. Run `Plan` first and have verified backups.

## Invoke-S2DRemediation.ps1 - fix the software-fixable warnings

Plan by default; `-Apply -Item <names>` changes only the items you name.

| Item | Type | What it does |
|---|---|---|
| `PowerPlan` | safe | High performance plan on every node |
| `UnusedNics` | safe | Disable disconnected physical NICs not in a vSwitch (removes dead cluster networks / APIPA) |
| `FeatureParity` | safe | Install management features (GPMC, RSAT-*) missing on some nodes; never removes |
| `Witness` | safe | Cloud (`-CloudWitnessAccount/-CloudWitnessKey`) or file share (`-FileShareWitness`) witness |
| `StaleRoles` | confirm | Remove VM cluster roles whose VM exists on no node (typed confirmation) |
| `RollingReboot` | confirm | Drain + storage maintenance + reboot + resume each *other* node, waiting for resync |
| `LiveMigrationKerberos` | optional | Kerberos constrained delegation between nodes (needs RSAT-AD-PowerShell) |
| `DisableCau` | optional | Disable the CAU self-updating role (when another tool patches the nodes) |
| `SmbConstraint` | optional | Keep node-to-node SMB on storage networks (no fallback to management) |

Hardware / firmware / console items (SPP, iLO IP, Secure Boot, TPM, boot mirrors, agents) are listed as MANUAL with steps.

## Disclaimer

These scripts are provided "AS IS" without warranty of any kind, express or implied. It is read-only and makes no changes, but its findings are advisory only: hardware support results come from a pattern list rather than live vendor data, and checks can miss issues or report false positives. Always verify against current Microsoft and hardware vendor documentation, take full verified backups and follow your change management process before upgrading. The author accepts no liability for any loss, damage or downtime arising from its use. Not affiliated with or endorsed by Microsoft, HPE, Dell, Lenovo or any other vendor.

## Show-S2DSpaceAndSync.ps1 (read-only)

Pool and volume space, plus a per-slab check that every mirror copy is present and current
(nested two-way mirror on two nodes = 2 Active copies per node for every slab).

```powershell
.\Show-S2DSpaceAndSync.ps1                    # console
.\Show-S2DSpaceAndSync.ps1 -Html              # + S2D-SpaceAndSync.html diagram
.\Show-S2DSpaceAndSync.ps1 -Quick             # seconds: space and health only, no slab map
.\Show-S2DSpaceAndSync.ps1 -RefreshSec 60     # live: fast checks every minute; slab map re-read when state changes or every -SlabEveryMin (10)
```

The diagram shows the pool (volumes, repair reserve, real headroom, 70% Health Service line), each volume's copies per
node with % current, a slab map (green = all copies, amber = resyncing, red = missing) and per-disk allocation.

In live mode (`-RefreshSec`) each read is compared with the previous one and changes are listed on the page, newest
first (node, disk and volume state, repair jobs starting/finishing, resync progress, free space), and appended to
`S2D-SpaceAndSync-changes.log` next to the HTML. The page keeps its scroll position on reload and shows a red STALE
banner if the script stops updating it.

## Light / dark mode

Both HTML pages (the readiness report and the space & sync page) have a **Theme** button, top right, that cycles
Auto (follows Windows) / Light / Dark. The choice is remembered in the browser and shared between the two pages.
Set the starting theme with `-Theme Auto|Light|Dark` on either script. Print always uses light.

## Export to the S2D Space Planner and Server Sizer

Every readiness run also writes `<report>-sizing.json` and adds an **Export to S2D Space Planner and Server Sizer** card
to the HTML report (Copy export button). Paste it into:

- **S2D Space Planner → Import from Server Sizer or a cluster:** recreates today's nodes, drives, cache, volumes,
  network, witness and boot layout, so changes can be tried against the real pool.
- **S2D Server Sizer → Import a cluster:** fills the workload (clustered VM count, average vCPU, RAM and used disk),
  platform vendor, cluster name and target OS. **Suggest upgrade** then compares keeping the hardware and upgrading
  in place (with the vendor's OS ceiling, the version-by-version path and blockers to fix first) against replacement
  builds (like-for-like, fewest nodes, best utilisation, Azure Local), each with a migration path. **Use this build**
  loads an option into the sizer for the full BOM, network and power design.

Per-VM disk use comes from the VHDX files (`Get-VHD`); older exports estimate it from CSV used space.

## Any server vendor

Vendor detection covers HPE, Dell, Lenovo (and IBM System x), Fujitsu / Fsas, Supermicro, Cisco UCS, xFusion/Huawei,
Inspur, Gigabyte, QCT, ASUS and Intel; anything else is treated as generic x86. BMC data comes from Redfish/IPMI, so it
works on iLO, iDRAC, XCC, iRMC, Supermicro BMC and CIMC alike.

The **Vendor support** check and the export's OS ceiling use `$OsCeilingRules`: vendor statements by hardware
generation (HPE Gen8/Gen9 ≤ 2019, Dell 11G/12G ≤ 2016, Dell 13G ≤ 2019, Lenovo System x M4/M5 ≤ 2019) plus Microsoft's
Windows Server 2025 processor list, which applies to any make (Xeon E3/E5/E7, 1st Gen Xeon Scalable x1xx and EPYC 7001
are not on it). The lowest matching ceiling wins. A **Current OS vs vendor support** WARN flags clusters already running
beyond their ceiling. Add rows to `$OsCeilingRules` for other generations as you confirm them.

The Server Sizer's catalogue covers HPE, Dell and Fujitsu; other vendors import as generic x86 builds.

## Shared catalogue (s2d-catalogue.json)

One file holds the Windows Server versions (build, cluster functional level, lifecycle dates), the hardware support
ceilings and changes to the Server Sizer's model list. It carries an `updated` date and a changelog with sources.

- **Readiness script:** loads `-Catalogue <path or URL>`, else `s2d-catalogue.json` next to the script, else its
  built-in tables. The report shows which was used. `-TargetVersion` accepts any S2D-capable version in the catalogue,
  so a new Windows Server release needs a catalogue update, not a code change. Adds an **OS lifecycle** check.
- **Server Sizer:** loads the copy published with it and shows the catalogue date under the title. New models,
  retirements and OS-support changes in the catalogue are applied on top of the built-in list.
- **Monthly review:** a scheduled task (3rd of each month, 10:37 UK time) checks Microsoft and vendor sources, writes a
  review doc with proposed changes and sources, and publishes only after approval.


## Running everything locally (offline)

The `tools` folder holds local copies of the two web tools. Open them straight from disk; no web server is needed.

| File | What it is |
|---|---|
| `tools\s2d-server-sizer.html` | Server Sizer: import a cluster export, then press **Suggest upgrade** |
| `tools\s2d-space-planner.html` | Space Planner: pool, volume and reserve planning |
| `tools\s2d-catalogue.json` / `.js` | Model and OS catalogue used by the Sizer (the `.js` copy is there because browsers block reading `.json` from disk) |

- The Planner and Sizer link to each other by file name, so keep them in the same folder.
- They use Google Fonts when online and fall back to system fonts offline. Everything else works with no internet.
- Light/dark choice is remembered per browser.
- **Updating the catalogue:** when the monthly review publishes a new `s2d-catalogue.json`, drop it in the root folder and run `.\Sync-S2DCatalogue.ps1`. It refreshes `tools\s2d-catalogue.json` and `tools\s2d-catalogue.js`. `Test-S2DUpgradeReadiness.ps1` reads the root copy automatically.
