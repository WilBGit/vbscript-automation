# VBScript Automation

Practical Windows Script Host automation scripts with read-only defaults and bounded reporting.

## Repository rules

* Every script has a focused purpose, documentation, and a usage example.
* `catalog.json` is the duplicate guard. Do not add an idea, title, slug, purpose, file, or content hash already present in the catalog.
* Run `python3 tools/validate_catalog.py` before committing.
* Scripts target Windows Script Host, do not modify files by default, and must document platform requirements.

## Scripts

`audit-windows-hosts-file.vbs` reads a Windows hosts file and reports line count, mappings, malformed lines, and duplicate host names. It never changes the hosts file or performs network requests.

```text
cscript //nologo .\\scripts\\audit-windows-hosts-file.vbs
cscript //nologo .\\scripts\\audit-windows-hosts-file.vbs /file:C:\\Temp\\hosts
```

`check-windows-battery-charge.vbs` uses Windows Script Host and local WMI to check remaining charge. It exits 1 if any reading is at or below the threshold (default 20%), unknown, or no battery is found.

```text
cscript //nologo .\scripts\check-windows-battery-charge.vbs 25
```

`report-windows-tpm-readiness.vbs` reads local TPM specification, enabled, activated, and owned state through WMI. It does not change TPM configuration and requires Windows Script Host.

```text
cscript //nologo .\scripts\report-windows-tpm-readiness.vbs
```

`report-windows-shares.vbs` inventories local Windows shares through WMI and reports their names, paths, types, and statuses without changing share configuration. Windows Script Host is required.

```text
cscript //nologo .\scripts\report-windows-shares.vbs
```

`report-windows-activation-status.vbs` reads local Windows licensing status and grace-period metadata through WMI. It does not change licensing settings or read or emit product keys; Windows Script Host is required.

```text
cscript //nologo .\scripts\report-windows-activation-status.vbs
```

`report-windows-restore-points.vbs` reads a bounded inventory of local System Restore point metadata through WMI. It does not create or remove restore points and requires Windows Script Host.

```text
cscript //nologo scripts/report-windows-restore-points.vbs
```

`report-windows-pagefile-usage.vbs` reads allocated, current, and peak paging-file usage through local WMI and emits bounded JSON. It does not change virtual-memory settings and requires Windows Script Host.

```text
cscript //nologo scripts/report-windows-pagefile-usage.vbs
```

`report-windows-hotfix-status.vbs` inventories local `Win32_QuickFixEngineering` hotfix metadata without changing update settings. It requires Windows Script Host and WMI.

```text
cscript //nologo scripts/report-windows-hotfix-status.vbs
```

`report-windows-bios-metadata.vbs` reports local BIOS manufacturer and version metadata through WMI without exposing serial numbers or changing firmware. Windows Script Host is required.

```text
cscript //nologo scripts/report-windows-bios-metadata.vbs
```

`report-windows-display-modes.vbs`: List active video controller dimensions, bits per pixel and refresh rates through a local read-only WMI query. Requires Windows Script Host with VBScript enabled and local WMI access. Run with cscript. CSV output covers up to 64 active video controllers, not physical monitors. Unavailable values and the hardware default refresh rate are shown as unknown.

```text
cscript //nologo .\scripts\report-windows-display-modes.vbs
```

## Catalog

See [`catalog.json`](./catalog.json) for the machine-readable history of scripts, topics, dates, and SHA-256 hashes.
