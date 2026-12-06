![GitHub](https://img.shields.io/github/license/philrandal/Optimize-WsusServer?style=flat-square) ![GitHub release (latest by date including pre-releases)](https://img.shields.io/github/v/release/philrandal/Optimize-WsusServer?include_prereleases&style=flat-square)
# Optimize-WsusServer.PS1

<!-- ABOUT THE PROJECT -->
### About The Project
Comprehensive Windows Server Update Services (WSUS) cleanup, optimization, maintenance, and configuration PowerShell script.

Free and open source: [MIT License](https://github.com/philrandal/Optimize-WsusServer/blob/master/LICENSE)

**Features**
* Deep cleaning search and removal of unnecessary updates by product title and update title.
* Removal of device drivers from WSUS repository (greatly improves speed, reliability, and reduces storage space needed).
* IIS Configuration validation and optimization.
* Disable device driver synchronization and caching.
* WSUS integrated update and computer cleanup.
* Microsoft best practice WSUS database optimization and re-indexing.
* Creation of daily and weekly optimization scheduled tasks.
* Preview of changes with `-WhatIf`, and a log file for each run, so unattended scheduled task runs can be reviewed.

<!-- TABLE OF CONTENTS -->
## Table of Contents
* [Getting Started](#getting-started)
  * [Prerequisites](#prerequisites)
  * [Installation](#installation)
* [Usage](#usage)
  * [Logging](#logging)
* [License](#license)
* [Contact](#contact)
* [References](#references)

<!-- GETTING STARTED -->
## Getting Started

### Prerequisites
* Windows Server Update Services (WSUS)
* [SqlServer Official PowerShell module](https://docs.microsoft.com/en-us/sql/powershell/download-sql-server-ps-module?view=sql-server-ver15)
* Windows PowerShell 5.1, the version that ships with Windows Server. PowerShell 7 is not recommended, because [Microsoft has not ported the WSUS module to it](https://github.com/PowerShell/PowerShellModuleCoverage/issues/11).
* [IIS Administration PowerShell module](https://blogs.iis.net/iisteam/introducing-iisadministration-in-the-powershell-gallery) - Needed for Server 2012 R2
* Run from an elevated (administrator) PowerShell session

### Installation
1. Download [Optimize-WsusServer.ps1](https://github.com/philrandal/Optimize-WsusServer/blob/master/Optimize-WsusServer.ps1)
2. From PowerShell run
```powershell
Optimize-WsusServer.ps1 -FirstRun
```
<!-- USAGE EXAMPLES -->
## Usage

```powershell
Optimize-WsusServer.ps1 -FirstRun
```
Presents a series of prompts for user to initiate all recommended first run optimization tasks. Additional parameters will be ignored, as they will be redundant.

```powershell
Optimize-WsusServer.ps1 -DisableDrivers
```
Disable device driver synchronization and caching.

```powershell
Optimize-WsusServer.ps1 -DeepClean
```
Searches through most likely categories for unneeded updates and drivers to free up massive amounts of storage and improve database responsiveness. Prompts user to approve removal before deletion.

```powershell
Optimize-WsusServer.ps1 -DeclineSupersededUpdates
```
Declines approved updates that are superseded by another approved update. Updates are only declined when a superseding update has been approved. Also run as part of `-DeepClean` and `-OptimizeServer`.

```powershell
Optimize-WsusServer.ps1 -CheckConfig
```
Validates current WSUS IIS configuration against recommended settings, prompting before changing anything. `QueueLength`, `ClientMaxRequestLength`, `ClientExecutionTimeout`, `maxInstalledPrerequisites` and `maxCachedUpdates` are minimums, so a higher value is left alone; the other settings must match exactly. Settings that are missing from the ClientWebService `web.config` (`maxInstalledPrerequisites` and `maxCachedUpdates`) are added, and the original file is backed up first. The owner, permissions and read-only flag of `web.config` are put back afterwards. If anything was changed, only the WSUS application pool is restarted (IIS is restarted with `iisreset` only if that fails). Helps prevent frequent WSUS/IIS/SQL service crashes and the "RESET SERVER NODE" error.

```powershell
Optimize-WsusServer.ps1 -OptimizeServer
```
Runs all of Microsoft's built-in WSUS cleanup processes. Updates are declined first (expired, superseded, and additional superseded updates), so updates declined by a run are cleaned up in the same run. Then obsolete computers, obsolete updates and old update revisions are deleted, and unneeded content files are removed last.

```powershell
Optimize-WsusServer.ps1 -OptimizeDatabase
```
Runs Microsoft's recommended SQL reindexing script. It also:
* creates two custom indexes in SUSDB if they are missing,
* deletes synchronization events older than 3 months,
* deletes "TestProduct" product detectoids, and
* sets `MaxXMLPerRequest` to 0 in `tbConfigurationC`.

A step that fails is reported and the later steps still run, but the script then exits with an error.

```powershell
Optimize-WsusServer.ps1 -InstallDailyTask
```
Creates a scheduled task to run the OptimizeServer function nightly at 11pm. The script is copied to `C:\Scripts` and the task runs as SYSTEM.

```powershell
Optimize-WsusServer.ps1 -InstallWeeklyTask
```
Creates a scheduled task to run the OptimizeDatabase function weekly, on Sundays at 2am. The script is copied to `C:\Scripts` and the task runs as SYSTEM.

```powershell
Optimize-WsusServer.ps1 -InstallDailyTask -SecureScriptFolder
```
The scheduled tasks run as SYSTEM, so anyone who can edit the copied script can run code as SYSTEM. A warning is shown if anyone other than SYSTEM and Administrators can write to `C:\Scripts` or the copied script. With `-SecureScriptFolder` (used with `-InstallDailyTask`, `-InstallWeeklyTask` or `-FirstRun`), the folder and script are restricted to SYSTEM and Administrators, and stop inheriting permissions from `C:\`. This is off by default, so existing installations keep their current permissions.

```powershell
Optimize-WsusServer.ps1 -OptimizeServer -WhatIf
```
`-WhatIf` shows what would be changed (updates that would be declined, database steps that would run, IIS settings that would be updated, tasks that would be created) without changing anything. Prompts are skipped, and no log is written. `-Confirm` asks before each change. The `-OptimizeServer` cleanup steps rely on `Invoke-WsusServerCleanup` honouring `-WhatIf`.

### Logging
Each run writes a transcript to `C:\Scripts\Logs`, and logs older than 30 days are deleted. Use `-LogPath <folder>` to log somewhere else, or `-NoLog` to turn logging off. If the script fails, it exits with code 1, which shows as a failed result in Task Scheduler.

<!-- LICENSE -->
## License
Distributed under the MIT License. See `LICENSE` for more information.

<!-- CONTACT -->
## Contact

Project Link: [https://github.com/philrandal/Optimize-WsusServer](https://github.com/philrandal/Optimize-WsusServer)

<!-- REFERENCES -->
## References
* [The complete guide to Microsoft WSUS and Configuration Manager SUP maintenance](https://support.microsoft.com/en-us/help/4490644/complete-guide-to-microsoft-wsus-and-configuration-manager-sup-maint)
* [Windows Server Update Services best practices](https://docs.microsoft.com/en-us/troubleshoot/mem/configmgr/windows-server-update-services-best-practices)
* [Reindex the WSUS Database](https://docs.microsoft.com/en-us/previous-versions/windows/it-pro/windows-server-2008-R2-and-2008/dd939795(v=ws.10))
* [10 Tips for the SQL Server PowerShell Scripter](https://devblogs.microsoft.com/scripting/10-tips-for-the-sql-server-powershell-scripter/)
* [How to Check if an Index Exists on a Table in SQL Server](https://littlekendra.com/2016/01/28/how-to-check-if-an-index-exists-on-a-table-in-sql-server/)
* [Getting 2016 updates to work on WSUS](https://www.reddit.com/r/sysadmin/comments/996xul/getting_2016_updates_to_work_on_wsus/)
* [Examples of Comment-Based Help](https://docs.microsoft.com/en-us/powershell/scripting/developer/help/examples-of-comment-based-help?view=powershell-7)
* [Get-IISSite](https://docs.microsoft.com/en-us/powershell/module/iisadministration/get-iissite?view=win10-ps)
* [Get-WebApplication](https://docs.microsoft.com/en-us/powershell/module/webadminstration/get-webapplication?view=winserver2012-ps)
* [Get-WsusClassification](https://docs.microsoft.com/en-us/powershell/module/wsus/get-wsusclassification?view=win10-ps)
* [Get-WsusProduct](https://docs.microsoft.com/en-us/powershell/module/wsus/get-wsusproduct?view=win10-ps)
* [Invoke-Sqlcmd](https://docs.microsoft.com/en-us/powershell/module/sqlserver/invoke-sqlcmd?view=sqlserver-ps)
* [Invoke-WsusServerCleanup](https://docs.microsoft.com/en-us/powershell/module/wsus/Invoke-WsusServerCleanup?view=win10-ps)
* [ScheduledTasks](https://docs.microsoft.com/en-us/powershell/module/scheduledtasks/?view=win10-ps)
* [Set-WsusClassification](https://docs.microsoft.com/en-us/powershell/module/updateservices/set-wsusclassification?view=win10-ps)
* [WSUS GetUpdates Method](https://docs.microsoft.com/en-us/previous-versions/windows/desktop/aa350127(v=vs.85))
* [WSUS IUpdate Properties](https://docs.microsoft.com/en-us/previous-versions/windows/desktop/ms752741(v=vs.85))
