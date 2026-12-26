# vbscript-legacy-automation

VBScript samples for Windows administration tasks that still show up in
legacy environments — logon scripts, older line-of-business machines, and
places where PowerShell execution policy is locked down.

VBScript is deprecated by Microsoft and new automation should be written in
PowerShell. But plenty of estates still run these scripts, so being able to
read, fix and gradually migrate them is a genuinely useful skill.

## Scripts

| Script | What it does |
|--------|--------------|
| `check_service_status.vbs` | Checks Windows services via WMI, can start stopped ones with `/start` |
| `map_network_drive.vbs` | Maps a drive letter to a UNC share, remaps if it points elsewhere |
| `cleanup_temp_files.vbs` | Deletes temp files older than X days, `/dryrun` mode included |
| `system_info_report.vbs` | Prints OS, CPU, RAM, disk and IP info for support calls |

## Usage

Run with the console host so output goes to the terminal instead of popups:

```bat
cscript //nologo check_service_status.vbs Spooler W32Time
cscript //nologo map_network_drive.vbs Z: \\fileserver\shared
cscript //nologo cleanup_temp_files.vbs 14 /dryrun
cscript //nologo system_info_report.vbs
```

Each script has a header comment with purpose, usage and exit codes.

## Migration notes: VBScript -> PowerShell

| VBScript | PowerShell equivalent |
|----------|----------------------|
| `GetObject("winmgmts:\\.\root\cimv2")` + WQL | `Get-CimInstance Win32_Service` |
| `CreateObject("WScript.Network")` drive mapping | `New-PSDrive -Persist` / `net use` |
| `Scripting.FileSystemObject` file cleanup | `Get-ChildItem` + `Remove-Item` |
| `On Error Resume Next` + `Err.Number` checks | `try/catch` with `-ErrorAction Stop` |
| `WScript.Echo` | `Write-Host` / `Write-Output` |
| `WScript.Quit 1` | `exit 1` |

My approach when I inherit a VBScript: first make sure it has error handling
and a dry-run mode, then rewrite it in PowerShell once the behaviour is
understood and tested side by side.
