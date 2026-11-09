// Generated from s2d-catalogue.json by Sync-S2DCatalogue.ps1. Lets the Server Sizer read the catalogue when opened from disk.
window.S2D_CATALOGUE_INLINE = {
 "schema": 1,
 "updated": "2026-11-02",
 "notes": "Shared catalogue for Test-S2DUpgradeReadiness.ps1, the S2D Server Sizer and the S2D Space Planner. Updated monthly by a scheduled review; changes are approved before publishing. Built-in lists in each tool are the fallback when this file can't be loaded.",
 "os": [
  {
   "id": "2012R2",
   "name": "Windows Server 2012 R2",
   "build": 9600,
   "fl": 8,
   "released": "2013-10-18",
   "mainstreamEnd": "2018-10-09",
   "extendedEnd": "2023-10-10",
   "s2d": false
  },
  {
   "id": "2016",
   "name": "Windows Server 2016",
   "build": 14393,
   "fl": 9,
   "released": "2016-10-15",
   "mainstreamEnd": "2022-01-11",
   "extendedEnd": "2027-01-12",
   "s2d": true
  },
  {
   "id": "2019",
   "name": "Windows Server 2019",
   "build": 17763,
   "fl": 10,
   "released": "2018-11-13",
   "mainstreamEnd": "2024-01-09",
   "extendedEnd": "2029-01-09",
   "s2d": true
  },
  {
   "id": "2022",
   "name": "Windows Server 2022",
   "build": 20348,
   "fl": 11,
   "released": "2021-08-18",
   "mainstreamEnd": "2026-10-13",
   "extendedEnd": "2031-10-14",
   "s2d": true
  },
  {
   "id": "2025",
   "name": "Windows Server 2025",
   "build": 26100,
   "fl": 12,
   "released": "2024-11-01",
   "mainstreamEnd": "2029-11-13",
   "extendedEnd": "2034-11-14",
   "s2d": true
  }
 ],
 "ceilings": [
  {
   "on": "Model",
   "pattern": "ProLiant.*Gen(8|9)\\b",
   "maxOS": "2019",
   "note": "HPE: ProLiant Gen8 and Gen9 are not supported or certified for Windows Server 2022 or later.",
   "source": "https://community.hpe.com/t5/alliances/windows-server-2022-is-here-how-to-implement-it-on-hpe-proliant/ba-p/7153607"
  },
  {
   "on": "Model",
   "pattern": "PowerEdge [RTMC]\\d[12]0(xd)?\\b",
   "maxOS": "2016",
   "note": "Dell 11G/12G PowerEdge is long out of vendor OS support.",
   "source": "Dell Enterprise Server OS support matrix"
  },
  {
   "on": "Model",
   "pattern": "PowerEdge [RTMC]\\d30(xd|xd2)?\\b",
   "maxOS": "2019",
   "note": "Dell: Windows Server 2022 is not officially supported on 13G PowerEdge (R630/R730/T630...).",
   "source": "https://www.dell.com/community/PowerEdge-Hardware-General/PE-T630-amp-Windows-server-2022/m-p/8076115"
  },
  {
   "on": "Model",
   "pattern": "System x\\d+ M[45]\\b|x3[56]50 M[45]",
   "maxOS": "2019",
   "note": "Lenovo: System x M4/M5 Windows Server driver bundles cover 2016 and 2019 only.",
   "source": "https://windows-server.lenovo.com/repo/2019_08"
  },
  {
   "on": "CPU",
   "pattern": "Xeon.*\\bE[357]-\\d{4}",
   "maxOS": "2022",
   "note": "Microsoft: Xeon E3/E5/E7 (v1-v4) are not on the Windows Server 2025 supported-processor list (2nd Gen Xeon Scalable or later).",
   "source": "Microsoft: Windows Server 2025 supported processors (learn.microsoft.com, Windows hardware > minimum requirements)"
  },
  {
   "on": "CPU",
   "pattern": "Xeon.*(Bronze|Silver|Gold|Platinum)\\s+\\d1\\d\\d\\b",
   "maxOS": "2022",
   "note": "Microsoft: 1st Gen Xeon Scalable (Skylake, x1xx) is not on the Windows Server 2025 supported-processor list.",
   "source": "Microsoft: Windows Server 2025 supported processors (learn.microsoft.com, Windows hardware > minimum requirements)"
  },
  {
   "on": "CPU",
   "pattern": "EPYC\\s+7\\d\\d1\\b",
   "maxOS": "2022",
   "note": "Microsoft: AMD EPYC 7001 (Naples) is not on the Windows Server 2025 supported-processor list.",
   "source": "Microsoft: Windows Server 2025 supported processors (learn.microsoft.com, Windows hardware > minimum requirements)"
  }
 ],
 "models": {
  "_help": "Changes to the Server Sizer's built-in model list. 'add' adds or replaces a model (matched on platform + id); 'retire' moves a model to previous generation; 'remove' deletes it; 'os' changes a model's supported Windows Server versions. Platforms: ws-hpe, ws-dell, ws-lenovo, ws-fujitsu, al-hpe, al-dell, al-lenovo, generic.",
  "add": [],
  "retire": [],
  "remove": [],
  "os": []
 },
 "changelog": [
  {
   "date": "2026-11-02",
   "change": "Catalogue created: Windows Server 2012 R2-2025 with lifecycle dates from Microsoft; OS ceilings for HPE Gen8/9, Dell 11G-13G, Lenovo System x M4/M5 and Microsoft's Windows Server 2025 processor list; Sizer model list is the built-in baseline (HPE, Dell, Lenovo, Fujitsu, generic)."
  }
 ]
};
