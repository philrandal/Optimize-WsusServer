#Requires -modules SqlServer

<#
.SYNOPSIS
    Comprehensive Windows Server Update Services (WSUS) configuration and optimization script.
.DESCRIPTION
    Comprehensive Windows Server Update Services (WSUS) configuration and optimization script.
    Features:
        -Deep cleaning search and removal of unnecessary updates and drivers by product title and update title.
        -IIS Configuration validation and optimization.
        -Disable device driver synchronization and caching.
        -WSUS integrated update and computer cleanup
        -Microsoft best practice WSUS database optimization and re-indexing
        -Creation of daily and weekly optimization scheduled tasks.

.PARAMETER FirstRun
    Presents a series of prompts for user to initiate all recommended first run optimization tasks. Additional parameters will be ignored, as they will be redundant.

.PARAMETER DeclineSupersededUpdates
Declines all updates that have been approved and are superseded by other updates. The update will only be declined if a superseding update has been approved.

.PARAMETER DeepClean
    Searches through most likely categories for unneeded updates and drivers to free up massive amounts of storage and improve database responsiveness. Prompts user to approve removal before deletion.

.PARAMETER DisableDrivers
    Disable device driver synchronization and caching.

.PARAMETER CheckConfig
    Validates current WSUS IIS configuration against recommended settings. Helps prevent frequent WSUS/IIS/SQL service crashes and the "RESET SERVER NODE" error.

.PARAMETER OptimizeServer
    Runs all of Microsoft's built-in WSUS cleanup processes.

.PARAMETER OptimizeDatabase
    Runs Microsoft's recommended SQL reindexing script. It also creates two custom indexes in SUSDB if they are
    missing, deletes synchronization events older than 3 months, deletes "TestProduct" product detectoids, and sets
    MaxXMLPerRequest to 0 in tbConfigurationC (see the comments above $purgeTestDetectOIDsQuery). The weekly
    scheduled task runs all of this.

.PARAMETER InstallDailyTask
    Creates a scheduled task to run the OptimizeServer function nightly.

.PARAMETER InstallWeeklyTask
    Creates a scheduled task to run the OptimizeDatabase function weekly.

.PARAMETER SecureScriptFolder
    Used with -InstallDailyTask, -InstallWeeklyTask or -FirstRun. After the script is copied to C:\Scripts, restricts
    the folder and the copied script so only SYSTEM and Administrators have access, and stops them inheriting
    permissions from C:\. Off by default, so existing installations keep their current permissions. Whether or not
    this switch is used, a warning is shown if anyone else can write to the folder or the script, because the
    scheduled tasks run as SYSTEM.

.PARAMETER LogPath
    Folder where a transcript log of each run is written, so unattended scheduled task runs can be reviewed.
    Defaults to C:\Scripts\Logs. Logs older than 30 days are deleted. If the script fails, it exits with code 1,
    which shows as a failed result in Task Scheduler.

.PARAMETER NoLog
    Do not write a log file.

.PARAMETER WhatIf
    Shows what would be changed without changing anything: updates that would be declined, database steps that would
    run, IIS settings that would be updated, scheduled tasks that would be created and so on. The Microsoft cleanup
    steps in -OptimizeServer are also run in WhatIf mode, which relies on Invoke-WsusServerCleanup honouring -WhatIf.
    Prompts are skipped in WhatIf mode, since nothing is changed. No log file is written.

.PARAMETER Confirm
    Asks for confirmation before each change (each update declined, each database step, and so on).

.NOTES
  Version:        2.1.0
  Author:         Austin Warren, Phil Randal
  Creation Date:  2020/07/31

.EXAMPLE
  Optimize-WsusServer.ps1 -FirstRun
  Optimize-WsusServer.ps1 -DeepClean
  Optimize-WsusServer.ps1 -InstallDailyTask -CheckConfig -OptimizeServer
  Optimize-WsusServer.ps1 -OptimizeServer -WhatIf
#>


[CmdletBinding(SupportsShouldProcess)]
param (
    [Parameter()]
    [switch]
    $FirstRun,
    [Parameter()]
    [switch]
    $DisableDrivers,
    [Parameter()]
    [switch]
    $DeepClean,
    [Parameter()]
    [switch]
    $CheckConfig,
    [Parameter()]
    [switch]
    $InstallDailyTask,
    [Parameter()]
    [switch]
    $InstallWeeklyTask,
    [Parameter()]
    [switch]
    $OptimizeServer,
    [Parameter()]
    [switch]
    $OptimizeDatabase,
    [switch]
    $DeclineSupersededUpdates,
    [Parameter()]
    [switch]
    $SecureScriptFolder,
    [Parameter()]
    [string]
    $LogPath = 'C:\Scripts\Logs',
    [Parameter()]
    [switch]
    $NoLog
)
#----------------------------------------------------------[Declarations]----------------------------------------------------------

# Recommended IIS settings: https://www.reddit.com/r/sysadmin/comments/996xul/getting_2016_updates_to_work_on_wsus/
#                           https://learn.microsoft.com/en-us/troubleshoot/mem/configmgr/update-management/error-80244007-when-wsus-client-scans-updates
$recommendedIISSettings = @{
    QueueLength               = 25000
    LoadBalancerCapabilities  = 'TcpLevel'
    CpuResetInterval          = 15
    RecyclingMemory           = 0
    RecyclingPrivateMemory    = 0
    ClientMaxRequestLength    = 204800
    ClientExecutionTimeout    = 7200
    MaxInstalledPrerequisites = 800
	MaxCachedUpdates          = 44000
}

# Settings that only need to be at or above the recommended value. A higher value is left alone.
$minimumValueSettings = @(
    'QueueLength'
    'ClientMaxRequestLength'
    'ClientExecutionTimeout'
    'MaxInstalledPrerequisites'
    'MaxCachedUpdates'
)

# Log files older than this many days are deleted
$LogRetentionDays = 30

<#
DeepClean

To find potentially unneeded updates:
    1. WSUS management console
    2. Updates > All Updates
    3. Approval: Approved, Status: No Status
    4. Look for unused products
    5. Add titles to respective arrays below

Get-WsusProduct - Lists all Microsoft WSUS product categories.
#>

# Common unneeded updates by ProductTitles
$unneededUpdatesbyProductTitles = @(
    "Forefront Identity Manager 2010",
    "Microsoft Lync Server 2010",
    "Microsoft Lync Server 2013",
    "Office 2003",
    "Office 2007",
    "Office 2010",
    "Office 2002/XP",
    "SQL Server 2000",
    "SQL Server 2005",
    "SQL Server 2008",
    "Virtual PC",
    "Windows 2000",
    "Windows 7",
    "Windows 8 Embedded",
    "Windows 8.1",
    "Windows 8",
    "Windows Server 2003 R2",
    "Windows Server 2003",
    "Windows Server 2008 R2",
    "Windows Server 2008",
 	"Windows Server 2012 R2",
	"Windows Server 2012",
    "Windows Ultimate Extras",
    "Windows Vista",
    "Windows XP Embedded",
    "Windows XP x64 Edition",
    "Windows XP"
)

# Common unneeded updates by Title
$unneededUpdatesbyTitle = @(
    "Internet Explorer 6",
    "Internet Explorer 7",
    "Internet Explorer 8",
    "Internet Explorer 9",
    "Language Interface Pack",
    "Windows 10 (consumer editions)",
    "Windows 10 Education",
    "Windows 10 Enterprise N",
    "Itanium",
    "ARM64"
)

<#
REFERENCES
    The complete guide to Microsoft WSUS and Configuration Manager SUP maintenance
    https://support.microsoft.com/en-us/help/4490644/complete-guide-to-microsoft-wsus-and-configuration-manager-sup-maint

    Invoke-WsusServerCleanup
    https://docs.microsoft.com/en-us/powershell/module/wsus/Invoke-WsusServerCleanup?view=win10-ps

    Reindex the WSUS Database
    https://docs.microsoft.com/en-us/previous-versions/windows/it-pro/windows-server-2008-R2-and-2008/dd939795(v=ws.10)

    Invoke-Sqlcmd
    https://docs.microsoft.com/en-us/powershell/module/sqlserver/invoke-sqlcmd?view=sqlserver-ps

    How to Check if an Index Exists on a Table in SQL Server
    https://littlekendra.com/2016/01/28/how-to-check-if-an-index-exists-on-a-table-in-sql-server/
#>

<#
    "[U]sed to create custom indexes in the SUSDB database. This is a one-time process, which is optional but recommended, as doing so will greatly improve performance during subsequent cleanup operations."
    Modified to check if indexes already exist before creating them.
#>
$createCustomIndexesSQLQuery = @"
USE [SUSDB]
IF 0 = (SELECT COUNT(*) as index_count
    FROM sys.indexes
    WHERE object_id = OBJECT_ID('[dbo].[tbLocalizedPropertyForRevision]')
    AND name='nclLocalizedPropertyID')
BEGIN
-- Create custom index in tbLocalizedPropertyForRevision
	CREATE NONCLUSTERED INDEX [nclLocalizedPropertyID] ON [dbo].[tbLocalizedPropertyForRevision]
	(
		 [LocalizedPropertyID] ASC
	)WITH (PAD_INDEX = OFF, STATISTICS_NORECOMPUTE = OFF, SORT_IN_TEMPDB = OFF, DROP_EXISTING = OFF, ONLINE = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON) ON [PRIMARY]
END
ELSE
BEGIN
	PRINT '[nclLocalizedPropertyID] ON [dbo].[tbLocalizedPropertyForRevision] already exists'
END ;
GO
IF 0 = (SELECT COUNT(*) as index_count
    FROM sys.indexes
    WHERE object_id = OBJECT_ID('[dbo].[tbRevisionSupersedesUpdate]')
    AND name='nclSupercededUpdateID')
BEGIN
-- Create custom index in tbRevisionSupersedesUpdate
	CREATE NONCLUSTERED INDEX [nclSupercededUpdateID] ON [dbo].[tbRevisionSupersedesUpdate]
	(
		 [SupersededUpdateID] ASC
	)WITH (PAD_INDEX = OFF, STATISTICS_NORECOMPUTE = OFF, SORT_IN_TEMPDB = OFF, DROP_EXISTING = OFF, ONLINE = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON) ON [PRIMARY];
END
ELSE
BEGIN
	PRINT '[nclSupercededUpdateID] ON [dbo].[tbRevisionSupersedesUpdate] already exists'
END ;
GO
"@

<#
    Purge synchronization history more than 3 months old
      from https://learn.microsoft.com/en-gb/archive/blogs/sus/clearing-the-synchronization-history-in-the-wsus-console
#>
$today = Get-Date
$oldDate = $today.AddMonths(-3)
$purgeDate = $oldDate.tostring('yyyy-MM-dd')
$purgeOldSyncsQuery = @"
USE SUSDB
GO
DELETE FROM tbEventInstance WHERE EventNamespaceID = '2' AND EVENTID IN ('381', '382', '384', '386', '387', '389') AND TimeAtServer < '$purgeDate'; 
"@

<#
    Microsoft recommended database maintenance script

    "The performance of large Windows Server Update Services (WSUS) deployments will degrade over time if the WSUS database
    is not maintained properly. The WSUSDBMaintenance script is a T-SQL script that can be run by SQL Server administrators
    to re-index and defragment WSUS databases. It should not be used on WSUS 2.0 databases.This script contributed by the
    Microsoft WSUS team."

    Reference: https://support.microsoft.com/en-us/help/4490644/complete-guide-to-microsoft-wsus-and-configuration-manager-sup-maint
#>
$wsusDBMaintenanceSQLQuery = @"
/******************************************************************************
This sample T-SQL script performs basic maintenance tasks on SUSDB
1. Identifies indexes that are fragmented and defragments them. For certain
   tables, a fill-factor is set in order to improve insert performance.
   Based on MSDN sample at http://msdn2.microsoft.com/en-us/library/ms188917.aspx
   and tailored for SUSDB requirements
2. Updates potentially out-of-date table statistics.
******************************************************************************/

USE SUSDB;
GO
SET NOCOUNT ON;

-- Rebuild or reorganize indexes based on their fragmentation levels
DECLARE @work_to_do TABLE (
    objectid int
    , indexid int
    , pagedensity float
    , fragmentation float
    , numrows int
)

DECLARE @objectid int;
DECLARE @indexid int;
DECLARE @schemaname nvarchar(130);
DECLARE @objectname nvarchar(130);
DECLARE @indexname nvarchar(130);
DECLARE @numrows int
DECLARE @density float;
DECLARE @fragmentation float;
DECLARE @command nvarchar(4000);
DECLARE @fillfactorset bit
DECLARE @numpages int

-- Select indexes that need to be defragmented based on the following
-- * Page density is low
-- * External fragmentation is high in relation to index size
PRINT 'Estimating fragmentation: Begin. ' + convert(nvarchar, getdate(), 121)
INSERT @work_to_do
SELECT
    f.object_id
    , index_id
    , avg_page_space_used_in_percent
    , avg_fragmentation_in_percent
    , record_count
FROM
    sys.dm_db_index_physical_stats (DB_ID(), NULL, NULL , NULL, 'SAMPLED') AS f
WHERE
    (f.avg_page_space_used_in_percent < 85.0 and f.avg_page_space_used_in_percent/100.0 * page_count < page_count - 1)
    or (f.page_count > 50 and f.avg_fragmentation_in_percent > 15.0)
    or (f.page_count > 10 and f.avg_fragmentation_in_percent > 80.0)

PRINT 'Number of indexes to rebuild: ' + cast(@@ROWCOUNT as nvarchar(20))

PRINT 'Estimating fragmentation: End. ' + convert(nvarchar, getdate(), 121)

SELECT @numpages = sum(ps.used_page_count)
FROM
    @work_to_do AS fi
    INNER JOIN sys.indexes AS i ON fi.objectid = i.object_id and fi.indexid = i.index_id
    INNER JOIN sys.dm_db_partition_stats AS ps on i.object_id = ps.object_id and i.index_id = ps.index_id

-- Declare the cursor for the list of indexes to be processed.
DECLARE curIndexes CURSOR FOR SELECT * FROM @work_to_do

-- Open the cursor.
OPEN curIndexes

-- Loop through the indexes
WHILE (1=1)
BEGIN
    FETCH NEXT FROM curIndexes
    INTO @objectid, @indexid, @density, @fragmentation, @numrows;
    IF @@FETCH_STATUS < 0 BREAK;

    SELECT
        @objectname = QUOTENAME(o.name)
        , @schemaname = QUOTENAME(s.name)
    FROM
        sys.objects AS o
        INNER JOIN sys.schemas as s ON s.schema_id = o.schema_id
    WHERE
        o.object_id = @objectid;

    SELECT
        @indexname = QUOTENAME(name)
        , @fillfactorset = CASE fill_factor WHEN 0 THEN 0 ELSE 1 END
    FROM
        sys.indexes
    WHERE
        object_id = @objectid AND index_id = @indexid;

    IF ((@density BETWEEN 75.0 AND 85.0) AND @fillfactorset = 1) OR (@fragmentation < 30.0)
        SET @command = N'ALTER INDEX ' + @indexname + N' ON ' + @schemaname + N'.' + @objectname + N' REORGANIZE';
    ELSE IF @numrows >= 5000 AND @fillfactorset = 0
        SET @command = N'ALTER INDEX ' + @indexname + N' ON ' + @schemaname + N'.' + @objectname + N' REBUILD WITH (FILLFACTOR = 90)';
    ELSE
        SET @command = N'ALTER INDEX ' + @indexname + N' ON ' + @schemaname + N'.' + @objectname + N' REBUILD';
    PRINT convert(nvarchar, getdate(), 121) + N' Executing: ' + @command;
    EXEC (@command);
    PRINT convert(nvarchar, getdate(), 121) + N' Done.';
END

-- Close and deallocate the cursor.
CLOSE curIndexes;
DEALLOCATE curIndexes;

IF EXISTS (SELECT * FROM @work_to_do)
BEGIN
    PRINT 'Estimated number of pages in fragmented indexes: ' + cast(@numpages as nvarchar(20))
    SELECT @numpages = @numpages - sum(ps.used_page_count)
    FROM
        @work_to_do AS fi
        INNER JOIN sys.indexes AS i ON fi.objectid = i.object_id and fi.indexid = i.index_id
        INNER JOIN sys.dm_db_partition_stats AS ps on i.object_id = ps.object_id and i.index_id = ps.index_id

    PRINT 'Estimated number of pages freed: ' + cast(@numpages as nvarchar(20))
END
GO

--Update all statistics
PRINT 'Updating all statistics.' + convert(nvarchar, getdate(), 121)
EXEC sp_updatestats
PRINT 'Done updating statistics.' + convert(nvarchar, getdate(), 121)
GO
"@
$purgeTestDetectOIDsQuery = @"
/**********************************************************
KB5121986 - July 20, 2026

https://support.microsoft.com/en-us/servicing/os/windows/docs/2026/07/kb5121986-windows-server-update-service-sync-operations-issues-and-timeouts

Resolved: Windows Server Update Services sync operations issues and timeouts

**********************************************************/
USE [SUSDB];
GO
SET NOCOUNT ON; 

UPDATE tbConfigurationC SET MaxXMLPerRequest = 0  --Update the MaxXMLPerRequest to lift the limit 

DECLARE @updateID uniqueidentifier; 
DECLARE @retcode  int; 
DECLARE @deleted  int = 0; 
DECLARE @skipped  int = 0; 

DECLARE detectoid_cur CURSOR LOCAL FAST_FORWARD FOR 
    SELECT u.UpdateID 
    FROM dbo.tbUpdate u 
    JOIN dbo.tbRevision r ON r.LocalUpdateID = u.LocalUpdateID AND r.IsLatestRevision = 1 
    JOIN dbo.tbProperty p ON p.RevisionID = r.RevisionID 
    JOIN dbo.tbLocalizedPropertyForRevision tbrp ON tbrp.RevisionID = r.RevisionID 
    JOIN dbo.tbLocalizedProperty tlp ON tlp.LocalizedPropertyID = tbrp.LocalizedPropertyID 
    WHERE p.UpdateType = 'Detectoid' 
      AND tbrp.LanguageID = p.DefaultPropertiesLanguageID 
      AND tlp.Title LIKE 'Product Detectoid for ProductName TestProduct%'; 

OPEN detectoid_cur; 
FETCH NEXT FROM detectoid_cur INTO @updateID; 

WHILE @@FETCH_STATUS = 0 
BEGIN 
    BEGIN TRY 
        EXEC @retcode = dbo.spDeleteUpdateByUpdateID @updateID; 
        IF @retcode = 0 SET @deleted += 1; ELSE SET @skipped += 1; 
    END TRY 
    BEGIN CATCH 
        -- Most common: "still referenced by other update(s)" - safe to skip and continue 
        SET @skipped += 1; 
        PRINT CONCAT('Skipped ', CONVERT(varchar(40), @updateID), ' : ', ERROR_MESSAGE()); 
    END CATCH 

    FETCH NEXT FROM detectoid_cur INTO @updateID; 
END 
PRINT 'Test DetectOIDs: deleted ' + cast(@deleted as nvarchar(20)) + ', skipped: ' + cast(@skipped as nvarchar(20));
CLOSE detectoid_cur; 
DEALLOCATE detectoid_cur;
GO
"@

#-----------------------------------------------------------[Functions]------------------------------------------------------------

function Confirm-Prompt ($prompt) {
    <#
    .SYNOPSIS
    Y/N confirmation prompt.

    .DESCRIPTION
    Displays Y/N confirmation prompt and returns true or false.

    .PARAMETER prompt
    String displayed as prompt

    .EXAMPLE
    Confirm-Prompt "Is this a question?"
    #>
    Write-Host "$prompt Y/N: " -BackgroundColor Blue -ForegroundColor White -NoNewline
    $confirm = Read-Host

    if ($confirm.ToLower() -eq 'y') {
        return $true
    } else {
        return $false
    }
}

function Test-WsusShouldProcess {
    <#
    .SYNOPSIS
    Asks whether a change should be made, honouring -WhatIf and -Confirm.

    .DESCRIPTION
    Returns $true if the change should be made. With -WhatIf it writes a "What if" message and returns $false.
    With -Confirm it prompts. -WhatIf and -Confirm are inherited from the script's own parameters.

    .PARAMETER Target
    What is being changed

    .PARAMETER Action
    What is being done to it
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param ($Target, $Action)

    return $PSCmdlet.ShouldProcess($Target, $Action)
}

function Optimize-WsusUpdates {
    <#
    .SYNOPSIS
    Runs all built-in WSUS cleanup processes.

    .DESCRIPTION
    Runs all built-in WSUS cleanup processes.

    .LINK
    https://docs.microsoft.com/en-us/powershell/scripting/developer/help/examples-of-comment-based-help?view=powershell-7
    #>

    # Decline first, so the updates declined by this run are also cleaned up by this run
    # (rather than waiting for the next run), with the content files removed last.
    Write-Host "Declining expired updates"
    Invoke-WsusServerCleanup -DeclineExpiredUpdates

    Write-Host "Declining superseded updates"
    Invoke-WsusServerCleanup -DeclineSupersededUpdates

    Write-Host "Declining additional superseded updates"
    Decline-SupersededUpdates $TRUE

    Write-Host "Deleting obsolete computers from WSUS database"
    Invoke-WsusServerCleanup -CleanupObsoleteComputers

    Write-Host "Deleting obsolete updates"
    Invoke-WsusServerCleanup -CleanupObsoleteUpdates

    Write-Host "Deleting obsolete update revisions"
    Invoke-WsusServerCleanup -CompressUpdates

    Write-Host "Deleting unneeded content files"
    Invoke-WsusServerCleanup -CleanupUnneededContentFiles
}

function Invoke-WsusSqlStep ($description, $query, $serverInstance, $timeout, $sqlParams) {
    <#
    .SYNOPSIS
    Runs one T-SQL step against the WSUS database.

    .DESCRIPTION
    Writes the step description, runs the query and returns $true if it succeeded. On failure the error is written
    and $false is returned, so the caller can decide what to do.
    #>
    Write-Host $description
    if (-not (Test-WsusShouldProcess 'SUSDB' 'Run database step')) { return $true }
    try {
        Invoke-Sqlcmd -Query $query -ServerInstance $serverInstance -QueryTimeout $timeout -ErrorAction Stop @sqlParams | Out-Host
        return $true
    } catch {
        Write-Error "SUSDB step failed ($description): $($_.Exception.Message)"
        return $false
    }
}

function Optimize-WsusDatabase {
    <#
    .SYNOPSIS
    Runs WSUS database optimization.

    .DESCRIPTION
    Runs Microsoft's recommended WSUS database optimization.

    .LINK
    https://support.microsoft.com/en-us/help/4490644/complete-guide-to-microsoft-wsus-and-configuration-manager-sup-maint

    .LINK
    https://devblogs.microsoft.com/scripting/10-tips-for-the-sql-server-powershell-scripter/
    #>

    # Check registry for WSUS database install type (SQL or WID)
    try {
        $wsusSqlServerName = (Get-ItemProperty "HKLM:\Software\Microsoft\Update Services\Server\Setup" -Name "SqlServername" -ErrorAction Stop).SqlServername
    } catch {
        throw "Could not read the WSUS database server name from the registry. Is WSUS installed on this server? ($($_.Exception.Message))"
    }
    if ([string]::IsNullOrWhiteSpace($wsusSqlServerName)) {
        throw "The WSUS database server name in the registry is empty, so the WSUS database cannot be located."
    }

    # Set the named pipe to use based on WSUS db type
    switch -Regex ($wsusSqlServerName) {
        'SQLEXPRESS' { $serverInstance = 'np:\\.\pipe\MSSQL$SQLEXPRESS\sql\query'; break }
        '##WID' { $serverInstance = 'np:\\.\pipe\MICROSOFT##WID\tsql\query'; break }
        '##SSEE' { $serverInstance = 'np:\\.\pipe\MSSQL$MICROSOFT##SSEE\sql\query'; break }
        default { $serverInstance = $wsusSqlServerName }
    }

    # Setting query timeout value because both of these scripts are prone to timeout
    # https://devblogs.microsoft.com/scripting/10-tips-for-the-sql-server-powershell-scripter/

    # Newer SqlServer module versions encrypt connections by default, which fails against the local WSUS database,
    # so pass -Encrypt Optional. Older versions do not have the parameter, so only pass it when it is supported.
    $sqlEncryptParams = @{}
    if ((Get-Command Invoke-Sqlcmd).Parameters.ContainsKey('Encrypt')) {
        $sqlEncryptParams.Encrypt = 'Optional'
    }

    $steps = @(
        @{ Description = "Creating custom indexes in WSUS index if they don't already exist. This will speed up future database optimizations."; Query = $createCustomIndexesSQLQuery; Timeout = 120 },
        @{ Description = "Purging old synchronization events."; Query = $purgeOldSyncsQuery; Timeout = 40000 },
        @{ Description = "Running WSUS SQL database test DetectOID purge script. This can take an extremely long time on the first run."; Query = $purgeTestDetectOIDsQuery; Timeout = 40000 },
        @{ Description = "Running WSUS SQL database maintenance script. This can take an extremely long time on the first run."; Query = $wsusDBMaintenanceSQLQuery; Timeout = 40000 }
    )

    # A failed step is reported but does not stop the later steps, so e.g. the re-index still runs if a purge times out.
    # The function throws at the end so the failure is not mistaken for success.
    $failedSteps = @()
    foreach ($step in $steps) {
        if (-not (Invoke-WsusSqlStep $step.Description $step.Query $serverInstance $step.Timeout $sqlEncryptParams)) {
            $failedSteps += $step.Description
        }
    }

    if ($failedSteps.Count -gt 0) {
        throw "WSUS database optimization finished with $($failedSteps.Count) failed step(s):`n - $($failedSteps -join "`n - ")"
    }
    Write-Host "WSUS database optimization completed."
}

function Test-WritableByNonAdmins ($path) {
    <#
    .SYNOPSIS
    Lists accounts, other than SYSTEM and Administrators, that can modify a file or folder.

    .DESCRIPTION
    The scheduled tasks run as SYSTEM, so anyone who can modify the script they run can run code as SYSTEM.
    Returns the names of any other accounts with write, delete, change permissions or take ownership rights.
    Returns nothing if only SYSTEM, Administrators, CREATOR OWNER and TrustedInstaller have such rights.

    .PARAMETER path
    File or folder path as string
    #>

    # SYSTEM, BUILTIN\Administrators, CREATOR OWNER, NT SERVICE\TrustedInstaller
    $safeSids = @(
        'S-1-5-18',
        'S-1-5-32-544',
        'S-1-3-0',
        'S-1-5-80-956008885-3418522649-1831038044-1853292631-2271478464'
    )
    $writeRights = [System.Security.AccessControl.FileSystemRights]'WriteData, AppendData, Delete, DeleteSubdirectoriesAndFiles, ChangePermissions, TakeOwnership'

    $writers = foreach ($rule in (Get-Acl -Path $path).Access) {
        if ($rule.AccessControlType -ne 'Allow') { continue }
        if (-not ($rule.FileSystemRights -band $writeRights)) { continue }

        $identity = $rule.IdentityReference
        if ($identity -is [System.Security.Principal.SecurityIdentifier]) {
            $sid = $identity.Value
        } else {
            try {
                $sid = $identity.Translate([System.Security.Principal.SecurityIdentifier]).Value
            } catch {
                $sid = $identity.Value
            }
        }

        if ($sid -notin $safeSids) { $identity.Value }
    }

    $writers | Select-Object -Unique
}

function Protect-WsusScriptPath ($path, $isDirectory) {
    <#
    .SYNOPSIS
    Restricts a file or folder to SYSTEM and Administrators.

    .DESCRIPTION
    Stops the item inheriting permissions, removes all existing permission entries, and grants SYSTEM and the local
    Administrators group full control. For a folder the permissions are inherited by everything inside it.
    Only used when -SecureScriptFolder is specified.

    .PARAMETER path
    File or folder path as string

    .PARAMETER isDirectory
    True if the path is a folder
    #>

    if ($isDirectory) {
        $inheritance = [System.Security.AccessControl.InheritanceFlags]'ContainerInherit, ObjectInherit'
    } else {
        $inheritance = [System.Security.AccessControl.InheritanceFlags]::None
    }
    $propagation = [System.Security.AccessControl.PropagationFlags]::None

    $acl = Get-Acl -Path $path

    # Stop inheriting from the parent and discard the inherited entries
    $acl.SetAccessRuleProtection($true, $false)

    # Discard the remaining explicit entries
    foreach ($existingRule in @($acl.Access)) {
        $null = $acl.RemoveAccessRule($existingRule)
    }

    # SYSTEM and BUILTIN\Administrators, looked up by SID so this works on localized Windows
    foreach ($sid in 'S-1-5-18', 'S-1-5-32-544') {
        $account = ([System.Security.Principal.SecurityIdentifier]$sid).Translate([System.Security.Principal.NTAccount])
        $rule = New-Object System.Security.AccessControl.FileSystemAccessRule($account, 'FullControl', $inheritance, $propagation, 'Allow')
        $acl.AddAccessRule($rule)
    }

    Set-Acl -Path $path -AclObject $acl
}

function New-WsusMaintenanceTask($interval) {
    <#
    .SYNOPSIS
    Creates a new WSUS optimization scheduled tasks.

    .DESCRIPTION
    Creates or overwrites daily or weekly scheduled tasks for WSUS update and database optimization.

    .PARAMETER interval
    Specifies "Daily" or "Weekly" tasks

    .LINK
    https://docs.microsoft.com/en-us/powershell/module/scheduledtasks/?view=win10-ps
    #>

    $taskName = "Optimize WSUS Server ($interval)"
    $scriptPath = 'C:\Scripts'

    if (-not (Test-WsusShouldProcess $taskName "Copy the script to $scriptPath and register the scheduled task")) { return }

    # Delete scheduled task with the same name if it already exists
    If (Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue) {
        Unregister-ScheduledTask -TaskName $taskName -Confirm:$false
        Write-Host "Unregistered Schedule Task: $taskName"
    }

    # Change scheduled action based on Daily or Weekly
    switch ($interval) {
        'Daily' {
            $trigger = New-ScheduledTaskTrigger -Daily -At "11pm"
            $scriptAction = "-OptimizeServer"
            Break
        }
        'Weekly' {
            $trigger = New-ScheduledTaskTrigger -Weekly -At "2am" -DaysOfWeek Sunday
            $scriptAction = "-OptimizeDatabase"
            Break
        }
        Default {}
    }

    $scriptName = Split-Path $MyInvocation.PSCommandPath -Leaf

    #Create "C:\Scripts" to store PS script
    $null = New-Item -Path "$scriptPath" -ItemType Directory -Force
    Write-Host "Created Directory: $scriptPath"

    # Copy current script to script, unless it is already running from there (copying a file onto itself fails)
    $copiedScript = Join-Path $scriptPath $scriptName
    if ($PSCommandPath -ieq $copiedScript) {
        Write-Host "Script is already in $scriptPath, not copying: $scriptName"
    } else {
        Copy-Item -Path $PSCommandPath -Destination $scriptPath -Force
        Write-Host "Copied Script: $scriptName"
    }

    # The scheduled task runs as SYSTEM, so anyone who can edit the copied script can run code as SYSTEM.
    # Permissions are only changed when -SecureScriptFolder is specified, to keep existing setups working.
    if ($SecureScriptFolder) {
        Protect-WsusScriptPath $scriptPath $true
        Protect-WsusScriptPath $copiedScript $false
        Write-Host "Secured permissions on $scriptPath and $scriptName (SYSTEM and Administrators only)"
    }
    foreach ($itemPath in $scriptPath, $copiedScript) {
        $writers = Test-WritableByNonAdmins $itemPath
        if ($writers) {
            Write-Warning "$itemPath can be modified by: $($writers -join ', '). The scheduled task runs as SYSTEM, so anyone who can edit this script can run code as SYSTEM. Restrict write access to SYSTEM and Administrators, or run this script with -SecureScriptFolder."
        }
    }

    # Create and register the scheduled task
    $task = New-ScheduledTaskAction `
        -Execute "powershell.exe" `
        -Argument "-Command `"& '$($scriptPath)`\$($scriptName)' $scriptAction`""

    $settings = New-ScheduledTaskSettingsSet
    $principal = New-ScheduledTaskPrincipal `
        -UserId "NT AUTHORITY\SYSTEM" `
        -LogonType ServiceAccount `
        -RunLevel Highest

    # Sending to $null to supress output
    $null = Register-ScheduledTask $taskName -Action $task -Trigger $trigger -Settings $settings -Principal $principal

    Write-Host "Registered Scheduled Task: $taskName"
}

function Get-WsusIISConfig {
    <#
    .SYNOPSIS
    Returns a hash of all WSUS optimization related IIS settings.

    .DESCRIPTION
    Determines WSUS IIS Site and Pool, and then forms hash of all relevant optimization settings.

    .LINK
    https://docs.microsoft.com/en-us/powershell/module/webadminstration/get-webapplication?view=winserver2012-ps

    .LINK
    https://docs.microsoft.com/en-us/powershell/module/iisadministration/get-iissite?view=win10-ps
    #>

    # Get WSUS IIS Index from registry
    $iisSiteIndex = Get-ItemPropertyValue "HKLM:\Software\Microsoft\Update Services\Server\Setup" -Name "IISTargetWebSiteIndex"

    # IIS Site
    $iisSiteName = Get-IISSite | Where-Object -Property "Id" -Eq $iisSiteIndex | Select-Object -ExpandProperty "Name"

    # Site Application Pool
    $iisAppPool = Get-WebApplication -site $iisSiteName -Name "ClientWebService" | Select-Object -ExpandProperty "applicationPool"

    # Application Pool Config
    $iisApplicationPoolConfig = Get-IISConfigCollection -ConfigElement (Get-IISConfigSection -SectionPath "system.applicationHost/applicationPools")

    # WSUS Pool Config Root
    $wsusPoolConfig = Get-IISConfigCollectionElement -ConfigCollection $iisApplicationPoolConfig -ConfigAttribute @{"name" = "$iisAppPool" }

    # Queue Length
    $queueLength = Get-IISConfigAttributeValue -ConfigElement $wsusPoolConfig -AttributeName "queueLength"

    #Load Balancer Capabilities
    $wsusPoolFailureConfig = Get-IISConfigElement -ConfigElement $wsusPoolConfig -ChildElementName "failure"
    $loadBalancerCapabilities = Get-IISConfigAttributeValue -ConfigElement $wsusPoolFailureConfig -AttributeName "loadBalancerCapabilities"

    # CPU Reset Interval
    $wsusPoolCpuConfig = Get-IISConfigElement -ConfigElement $wsusPoolConfig -ChildElementName "cpu"
    $cpuResetInterval = (Get-IISConfigAttributeValue -ConfigElement $wsusPoolCpuConfig -AttributeName "resetInterval").TotalMinutes

    # Recycling Config Root
    $wsusPoolRecyclingConfig = Get-IISConfigElement -ConfigElement $wsusPoolConfig -ChildElementName "recycling" | Get-IISConfigElement -ChildElementName "periodicRestart"

    $recyclingMemory = Get-IISConfigAttributeValue -ConfigElement $wsusPoolRecyclingConfig -AttributeName "memory"
    $recyclingPrivateMemory = Get-IISConfigAttributeValue -ConfigElement $wsusPoolRecyclingConfig -AttributeName "privateMemory"

    $clientWebServiceConfig = Get-WebConfiguration -PSPath $iisPath -Filter "system.web/httpRuntime"

    $clientMaxRequestLength = $clientWebServiceConfig | select-object -ExpandProperty maxRequestLength
    $clientExecutionTimeout = ($clientWebServiceConfig | select-object -ExpandProperty executionTimeout).TotalSeconds
	
    $iisFilePath = Get-WsusClientWebConfigPath
	$clientWebServiceAppSettings = [xml] (Get-content $iisFilePath)
	
    $maxInstalledPrerequisites = $clientWebServiceAppSettings.SelectSingleNode("//appSettings/add[@key = 'maxInstalledPrerequisites']").value
	$maxCachedUpdates = $clientWebServiceAppSettings.SelectSingleNode("//appSettings/add[@key = 'maxCachedUpdates']").value

    # Return hash of IIS settings
    @{
        QueueLength               = $queueLength
        LoadBalancerCapabilities  = $loadBalancerCapabilities
        CpuResetInterval          = $cpuResetInterval
        RecyclingMemory           = $recyclingMemory
        RecyclingPrivateMemory    = $recyclingPrivateMemory
        ClientMaxRequestLength    = $clientMaxRequestLength
        ClientExecutionTimeout    = $clientExecutionTimeout
		maxInstalledPrerequisites = $maxInstalledPrerequisites
		maxCachedUpdates          = $maxCachedUpdates
    }
}

function Get-WsusIISLocalizedNamespacePath {
    # Get localized WSUS IIS web site path: https://docs.microsoft.com/fr-fr/security-updates/windowsupdateservices/18127277 - Document is in English but posted in the French docs
    $iisSitePhysicalPath = Get-ItemPropertyValue -Path 'HKLM:\SOFTWARE\Microsoft\Update Services\Server\Setup\' -Name "TargetDir"
    $iisLocalizedString = Get-Website | Where-Object {$($_.PhysicalPath).StartsWith($iisSitePhysicalPath)} | Select-Object -First 1 -ExpandProperty Name
    $iisLocalizedNamespacePath = "IIS:\Sites\$iisLocalizedString\ClientWebService"
    return $iisLocalizedNamespacePath
}

function Get-WsusClientWebConfigPath {
    <#
    .SYNOPSIS
    Returns the path of the WSUS ClientWebService web.config file.

    .DESCRIPTION
    Asks IIS where the web.config file for the ClientWebService application is, so a WSUS installed outside the
    default Program Files location is handled. Falls back to the default Program Files location if IIS cannot say.
    #>

    $webConfigPath = $null
    try {
        $webConfigPath = Get-WebConfigFile -PSPath $iisPath -ErrorAction Stop | Select-Object -ExpandProperty 'FullName'
    } catch {
        $webConfigPath = $null
    }

    if (-not $webConfigPath) {
        $webConfigPath = "$env:programfiles\\Update Services\\WebServices\\ClientWebService\\web.config"
    }
    return $webConfigPath
}

function Get-WsusAppPoolName {
    <#
    .SYNOPSIS
    Returns the name of the application pool used by the WSUS ClientWebService.

    .DESCRIPTION
    Finds the WSUS IIS site from the registry, then returns the application pool of its ClientWebService application.
    #>

    $iisSiteIndex = Get-ItemPropertyValue "HKLM:\Software\Microsoft\Update Services\Server\Setup" -Name "IISTargetWebSiteIndex"
    $iisSiteName = Get-IISSite | Where-Object -Property "Id" -Eq $iisSiteIndex | Select-Object -ExpandProperty "Name"
    Get-WebApplication -site $iisSiteName -Name "ClientWebService" | Select-Object -ExpandProperty "applicationPool"
}

function Test-WsusIISConfig ($settings, $recommended) {
    <#
    .SYNOPSIS
    Compares current WSUS IIS settings to recommended values.

    .DESCRIPTION
    Compares current WSUS IIS settings to recommended values. Prompts user to commit changes.

    .PARAMETER settings
    Hash of current WSUS IIS settings.

    .PARAMETER recommended
    Hash of recommended WSUS IIS settings.
    #>

    $updated = $false
	
	# Delay IIS configuration commits until we're done updating all necessary settings
    Start-IISCommitDelay
    try {
	
        foreach ($key in $recommended.Keys) {
            $current = $settings[$key]

            # A null value means the setting is not present yet (e.g. no appSettings entry in web.config)
            $isMissing = $null -eq $current
            $currentText = if ($isMissing) { '(not set)' } else { $current }

            # Settings in $minimumValueSettings are minimums: a value at or above the recommendation is fine, so a
            # deliberately higher setting is not "corrected" downwards. All other settings must match exactly.
            $isMinimum = $minimumValueSettings -contains $key
            if ($isMissing) {
                $needsUpdate = $true
            }
            elseif ($isMinimum) {
                try { $needsUpdate = ([int64]$current -lt [int64]$recommended[$key]) } catch { $needsUpdate = $true }
            }
            else {
                $needsUpdate = ($recommended[$key] -ne $current)
            }
            $recommendedText = if ($isMinimum) { "$($recommended[$key]) (or higher)" } else { $recommended[$key] }

            If ($needsUpdate) {
                Write-Host "$key`n`tCurrent:`t$currentText`n`tRecommended:`t$recommendedText" -BackgroundColor Black -ForegroundColor Red

                $prompt = if ($isMissing) { "$key is not set. Add it with the recommended value?" } else { "Update $key to recommended value?" }
                # With -WhatIf nothing is changed, so skip the prompt and just report what would change
                if (($WhatIfPreference -or (Confirm-Prompt $prompt)) -and (Test-WsusShouldProcess $key "Set to $($recommended[$key])")) {
                    Update-WsusIISConfig $key $recommended[$key]
                    $updated = $true
                }
            }
            else {
                Write-Host "$key`n`tCurrent:`t$currentText`n`tRecommended:`t$recommendedText" -BackgroundColor Black -ForegroundColor Green
            }
        }

    }
    finally {
        # Allow IIS config commits again, even if updating a setting failed
        try {
            Stop-IISCommitDelay
        }
        finally {
            # Put web.config's owner, permissions and read only flag back as they were before this run
            Restore-WebConfigAcl
        }
    }
	
    # If config updated, restart the WSUS application pool. This avoids restarting all of IIS, which would also
    # interrupt any other sites on this server. If the pool cannot be restarted, restart IIS as before.
    If ($updated) {
        try {
            $wsusAppPool = Get-WsusAppPoolName
            Write-Host "Restarting the WSUS application pool: $wsusAppPool"
            Restart-WebAppPool -Name $wsusAppPool -ErrorAction Stop
        } catch {
            Write-Warning "Could not restart the WSUS application pool ($($_.Exception.Message)); restarting IIS instead."
            Start-Process -FilePath C:\Windows\System32\iisreset.exe -ArgumentList /RESTART -NoNewWindow -Wait
        }
    }
}

function Update-WsusIISConfig ($settingKey, $recommendedValue) {
    <#
    .SYNOPSIS
    Modifies IIS configuration for specified setting.

    .DESCRIPTION
    Modifies specified IIS setting for WSUS IIS Site/App Pool optimization.

    .PARAMETER settingKey
    String used to reference specific IIS configuration setting.

    .PARAMETER recommendedValue
    Recommended value for WSUS IIS configuration setting.
    #>

    # WSUS IIS Index
    $iisSiteIndex = Get-ItemPropertyValue "HKLM:\Software\Microsoft\Update Services\Server\Setup" -Name "IISTargetWebSiteIndex"

    # IIS Site
    $iisSiteName = Get-IISSite | Where-Object -Property "Id" -Eq $iisSiteIndex | Select-Object -ExpandProperty "Name"

    # Site Application Pool
    $iisAppPool = Get-WebApplication -site $iisSiteName -Name "ClientWebService" | Select-Object -ExpandProperty "applicationPool"

    # Application Pool Config
    $iisApplicationPoolConfig = Get-IISConfigCollection -ConfigElement (Get-IISConfigSection -SectionPath "system.applicationHost/applicationPools")

    # WSUS Pool Config Root
    $wsusPoolConfig = Get-IISConfigCollectionElement -ConfigCollection $iisApplicationPoolConfig -ConfigAttribute @{"name" = "$iisAppPool" }

    # Recycling Config Root
    $wsusPoolRecyclingConfig = Get-IISConfigElement -ConfigElement $wsusPoolConfig -ChildElementName "recycling" | Get-IISConfigElement -ChildElementName "periodicRestart"

    switch ($settingKey) {
        'QueueLength' {
            # Queue Length
            Set-IISConfigAttributeValue -ConfigElement $wsusPoolConfig -AttributeName "queueLength" -AttributeValue $recommendedValue
            Break
        }
        'LoadBalancerCapabilities' {
            # Failure Config Root
            $wsusPoolFailureConfig = Get-IISConfigElement -ConfigElement $wsusPoolConfig -ChildElementName "failure"

            # Load Balancer Capabilities
            Set-IISConfigAttributeValue -ConfigElement $wsusPoolFailureConfig -AttributeName "loadBalancerCapabilities" -AttributeValue $recommendedValue
            Break
        }
        'CpuResetInterval' {
            # CPU Reset Interval
            $wsusPoolCpuConfig = Get-IISConfigElement -ConfigElement $wsusPoolConfig -ChildElementName "cpu"
            Set-IISConfigAttributeValue -ConfigElement $wsusPoolCpuConfig -AttributeName "resetInterval" -AttributeValue ([timespan]::FromMinutes($recommendedValue))
            Break
        }
        'RecyclingMemory' {
            Set-IISConfigAttributeValue -ConfigElement $wsusPoolRecyclingConfig -AttributeName "memory" -AttributeValue $recommendedValue
            Break
        }
        'RecyclingPrivateMemory' {
            Set-IISConfigAttributeValue -ConfigElement $wsusPoolRecyclingConfig -AttributeName "privateMemory" -AttributeValue $recommendedValue
            Break
        }
        'ClientMaxRequestLength' {
            # Check if the IIS WSUS Client Web Service web.config is read only and make it RW if so
            Unblock-WebConfigAcl
            Set-WebConfigurationProperty -PSPath $iisPath -Filter "system.web/httpRuntime" -Name "maxRequestLength" -Value $recommendedValue
            Break
        }
        'ClientExecutionTimeout' {
            # Check if the IIS WSUS Client Web Service web.config is read only and make it RW if so
            Unblock-WebConfigAcl
            Set-WebConfigurationProperty -PSPath $iisPath -Filter "system.web/httpRuntime" -Name "executionTimeout" -Value ([timespan]::FromSeconds($recommendedValue))
            Break
        }
		'maxInstalledPrerequisites' {
            # Check if the IIS WSUS Client Web Service web.config is read only and make it RW if so
            Unblock-WebConfigAcl
			Update-WsusIISConfigFile 'maxInstalledPrerequisites' $recommendedValue
            Break			
		}
		'maxCachedUpdates' {
            # Check if the IIS WSUS Client Web Service web.config is read only and make it RW if so
            Unblock-WebConfigAcl
 			Update-WsusIISConfigFile 'maxCachedUpdates' $recommendedValue
           Break			
		}		
        Default {}
    }

    Write-Host "Updated IIS Setting: $settingKey, $recommendedValue" -BackgroundColor Green -ForegroundColor Black
}

function Update-WsusIISConfigFile ($settingKey, $recommendedValue) {
    <#
    .SYNOPSIS
    Modifies IIS web.config appSettings entry for specified setting.

    .DESCRIPTION
    Modifies IIS web.config appSettings entry for optimisation purpose. If the entry does not exist, it is created
    (creating the appSettings section too if necessary).

    .PARAMETER settingKey
    String used to reference specific IIS configuration setting.

    .PARAMETER recommendedValue
    Recommended value for WSUS IIS configuration setting.
    #>
    $dt = get-date -format "yyyyMMddHHmmss"
    $iisFilePath = Get-WsusClientWebConfigPath

    # Read the raw bytes and work out the file's encoding from its BOM (UTF-8 without BOM if there is none),
    # so the file can be written back in the same encoding without mangling any non-ASCII characters.
    $bytes = [System.IO.File]::ReadAllBytes($iisFilePath)
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
        $encoding = New-Object System.Text.UTF8Encoding($true)
    } elseif ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) {
        $encoding = [System.Text.Encoding]::Unicode
    } elseif ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF) {
        $encoding = [System.Text.Encoding]::BigEndianUnicode
    } else {
        $encoding = New-Object System.Text.UTF8Encoding($false)
    }
    $preambleLength = $encoding.GetPreamble().Length
    $webConfig = $encoding.GetString($bytes, $preambleLength, $bytes.Length - $preambleLength)

    $newEntry = "<add key=""$settingKey"" value=""$recommendedValue"" />"
    $nl = if ($webConfig.Contains("`r`n")) { "`r`n" } else { "`n" }

    if ($webConfig -match "add key=""$settingKey"" value=") {
        # Replace only the value attribute so the rest of the line is left intact
        $webConfigNew = $webConfig -replace "(add key=""$settingKey"" value="")[^""]*""", "`${1}$recommendedValue"""
    } elseif ($webConfig -match '</appSettings>') {
        # The entry does not exist: add it as the last item of the existing appSettings section
        $webConfigNew = ([regex]'(?<indent>[ \t]*)</appSettings>').Replace($webConfig, "`${indent}    $newEntry$nl`${indent}</appSettings>", 1)
    } elseif ($webConfig -match '<appSettings\s*/>') {
        # Empty appSettings section: expand it to hold the new entry
        $webConfigNew = ([regex]'(?<indent>[ \t]*)<appSettings\s*/>').Replace($webConfig, "`${indent}<appSettings>$nl`${indent}    $newEntry$nl`${indent}</appSettings>", 1)
    } elseif ($webConfig -match '</configuration>') {
        # No appSettings section at all: create one at the end of the configuration element
        $webConfigNew = ([regex]'(?<indent>[ \t]*)</configuration>').Replace($webConfig, "`${indent}    <appSettings>$nl`${indent}        $newEntry$nl`${indent}    </appSettings>$nl`${indent}</configuration>", 1)
    } else {
        Write-Warning "Could not find an appSettings or configuration element in $iisFilePath; web.config left unchanged."
        return
    }

    # Make sure the edited text is still well-formed XML before touching the file
    try {
        $null = [xml]$webConfigNew
    } catch {
        Write-Warning "The edited web.config would not be valid XML ($($_.Exception.Message)); $iisFilePath left unchanged."
        return
    }

    # Keep an exact byte-for-byte backup of the original file
    $webConfigBackup = "$iisFilePath.$dt"
    Copy-Item -Path $iisFilePath -Destination $webConfigBackup

    [System.IO.File]::WriteAllText($iisFilePath, $webConfigNew, $encoding)
}

function Get-WsusAdminServer {
    <#
    .SYNOPSIS
    Connects to the local WSUS server using the WSUS administration API.

    .DESCRIPTION
    Loads the WSUS administration assembly and returns the update server object. Replaces the deprecated
    [reflection.assembly]::LoadWithPartialName call.

    .LINK
    https://docs.microsoft.com/en-us/previous-versions/windows/desktop/aa350127(v=vs.85)
    #>

    Add-Type -AssemblyName "Microsoft.UpdateServices.Administration"
    return [Microsoft.UpdateServices.Administration.AdminProxy]::GetUpdateServer()
}

function Remove-Updates ($searchStrings, $updateProp, $force=$false) {
    $wsusServer = Get-WsusAdminServer
    $scope = New-Object Microsoft.UpdateServices.Administration.UpdateScope
    # The update list is fetched once and reused for every search string and for declining the confirmed updates
    $updates = $wsusServer.GetUpdates($scope)
    $declinedCount = 0
    # Updates already declined by this call, so one that matches several search strings (e.g. "Windows 8.1" and
    # "Windows 8") is only declined and counted once
    $handledIds = New-Object 'System.Collections.Generic.HashSet[guid]'

    Write-Host "Update Property: $updateProp"

    foreach ($searchString in $searchStrings)
    {
        Write-Host " - Update Search: $searchString"
        $matched = New-Object 'System.Collections.Generic.List[object]'

        foreach ($update in $updates){
            if (($update.$($updateProp) -match [regex]::Escape($searchString)) -and $update.IsApproved -and (-not $handledIds.Contains($update.Id.UpdateId))) {
                $matched.Add($update)
                if (-not $force) {
                    Write-Host "   [*]Found: $($update.Title), $($update.ProductTitles) ($searchString)" -ForegroundColor Yellow
                }
            }
        }

        $decline = $force
        if ($matched.Count -gt 0) {
            if (-not $force) {
                Write-Host "$($matched.Count) `"$searchString`" Updates Found!" -ForegroundColor "Blue" -BackgroundColor White
                # Prompt user to confirm declining updates
                # With -WhatIf nothing is changed, so skip the prompt and just report what would be declined
                $decline = $WhatIfPreference -or (Confirm-Prompt "Are you sure you want to decline all ($($matched.Count)) listed ($searchString) updates?")
            }
        } else {
            Write-Host "      0 `"$searchString`" Updates Found" -ForegroundColor "White"
        }

        if ($decline) {
            $searchDeclined = 0
            foreach ($update in $matched) {
                try {
                    $doDecline = Test-WsusShouldProcess $update.Title 'Decline update'
                    if ($doDecline) { $update.Decline() }
                    if ($doDecline -or $WhatIfPreference) {
                        $null = $handledIds.Add($update.Id.UpdateId)
                        $searchDeclined++
                        $declineVerb = if ($doDecline) { 'Declined' } else { 'Would decline' }
                        Write-Host "   [*]${declineVerb}: $($update.Title), $($update.ProductTitles) ($searchString)" -ForegroundColor DarkGreen
                    }
                } catch {
                    Write-Warning "Could not decline '$($update.Title)': $($_.Exception.Message)"
                }
            }
            if ($searchDeclined -gt 0) {
                Write-Host "$searchDeclined `"$searchString`" Updates $(if ($WhatIfPreference) { 'would be declined' } else { 'Declined!' })" -ForegroundColor "Blue" -BackgroundColor White
            }
            $declinedCount += $searchDeclined
        }
    }

    return $declinedCount
}

function Invoke-DeepClean ($titles, $productTitles) {
    <#
    .SYNOPSIS
    Checks for unneeded WSUS updates to be deleted.

    .DESCRIPTION
    Checks for unneeded WSUS updates by product category to be deleted.

    .PARAMETER titles
    Array of titles of WSUS titles to search and prompt for removal

    .PARAMETER productTitles
    Array of WSUS product titles to search and prompt for removal

    .EXAMPLE
    DeepClean $titles $products

    .NOTES
    WSUS GetUpdates Method
    https://docs.microsoft.com/en-us/previous-versions/windows/desktop/aa350127(v=vs.85)

    WSUS IUpdate Properties
    https://docs.microsoft.com/en-us/previous-versions/windows/desktop/ms752741(v=vs.85)

    WSUS Product List
    Get-WsusProduct
    https://docs.microsoft.com/en-us/powershell/module/wsus/get-wsusproduct?view=win10-ps

    WSUS Classification List
    Get-WsusClassification
    https://docs.microsoft.com/en-us/powershell/module/wsus/get-wsusclassification?view=win10-ps
    #>

    $declinedTotal = 0

    Write-Host "Make certain to carefully read the listed updates before choosing to remove them!" -BackgroundColor White -ForegroundColor Green

    #Remove updates by Title
    Write-Host "Searching for unneeded updates by Title. This process can take a long time. Please wait." -BackgroundColor White -ForegroundColor Blue
    $declinedTotal += Remove-Updates $titles 'Title'

    #Remove updates by ProductTitles
    Write-Host "Searching for unneeded updates by ProductTitle. This process can take a long time. Please wait." -BackgroundColor White -ForegroundColor Blue
    $declinedTotal += Remove-Updates $productTitles 'ProductTitles'

    #Remove drivers
    Write-Host "Searching for drivers to be removed from WSUS. This process can take a long time. Please wait." -BackgroundColor White -ForegroundColor Blue
    $declinedTotal += Remove-Updates @('Drivers') 'UpdateClassificationTitle'

    Write-Host "Searching for unneeded updates superseded by newer updates. This process can take a long time. Please wait." -BackgroundColor White -ForegroundColor Blue
    $declinedTotal += Decline-SupersededUpdates

    Write-Host "================DEEPCLEAN COMPLETE==================" -BackgroundColor White -ForegroundColor Blue
    Write-Host "$declinedTotal Total Updates Declined" -BackgroundColor White -ForegroundColor Blue
}

function Disable-WsusDriverSync {
    <#
    .SYNOPSIS
    Disable WSUS device driver synchronization and caching.

    .DESCRIPTION
    Disable WSUS device driver synchronization and caching. Automatic driver synchronization is one of the primary causes of WSUS slowness, crashing, and wasted storage space.

    .LINK
    https://docs.microsoft.com/en-us/powershell/module/updateservices/set-wsusclassification?view=win10-ps
    #>

    if (-not (Test-WsusShouldProcess 'WSUS driver classifications' 'Disable synchronization')) { return }

    Get-WsusClassification | Where-Object -FilterScript {$_.Classification.Title -Eq "Drivers"} | Set-WsusClassification -Disable
    Get-WsusClassification | Where-Object -FilterScript {$_.Classification.Title -Eq "Driver Sets"} | Set-WsusClassification -Disable
}


function Unblock-WebConfigAcl {
    <#
    .SYNOPSIS
    Grants local admins access to web.config

    .DESCRIPTION
    Grants BUILTIN\Administrators ownership and read write access to ClientWebService web.config. Also removes Read Only flag.
    The original owner, permissions and read only flag are saved the first time this is called, and put back by
    Restore-WebConfigAcl. Calling it again before then does nothing.

    .LINK
    https://devblogs.microsoft.com/scripting/use-powershell-to-translate-a-users-sid-to-an-active-directory-account-name/
    https://docs.microsoft.com/en-us/dotnet/api/system.security.principal.securityidentifier.-ctor?view=windowsdesktop-5.0#System_Security_Principal_SecurityIdentifier__ctor_System_String_
    #>

    # Already unblocked earlier in this run. The original state saved then is kept for Restore-WebConfigAcl.
    if ($script:webConfigOriginalState) { return }

    $wsusWebConfigPath = Get-WebConfigFile -PSPath $iisPath | Select-Object -ExpandProperty 'FullName'

    # Remember the owner, permissions and read only flag before changing them, so Restore-WebConfigAcl can put them back
    $originalAcl = Get-Acl -Path $wsusWebConfigPath
    $script:webConfigOriginalState = @{
        Path       = $wsusWebConfigPath
        Owner      = $originalAcl.Owner
        Dacl       = $originalAcl.GetSecurityDescriptorSddlForm([System.Security.AccessControl.AccessControlSections]::Access)
        IsReadOnly = (Get-ItemProperty -Path $wsusWebConfigPath).IsReadOnly
    }

    # Get localized BUILTIN\Administrators group
    $builtinAdminGroup = ([System.Security.Principal.SecurityIdentifier]'S-1-5-32-544').Translate([System.Security.Principal.NTAccount]).Value

    Set-FileAclOwner $wsusWebConfigPath $builtinAdminGroup
    Set-FileAclPermissions $wsusWebConfigPath $builtinAdminGroup 'FullControl' 'None' 'None' 'Allow'
    Set-ItemProperty -Path $wsusWebConfigPath -Name IsReadOnly -Value $false
}

function Restore-WebConfigAcl {
    <#
    .SYNOPSIS
    Puts back the ClientWebService web.config owner, permissions and read only flag.

    .DESCRIPTION
    Unblock-WebConfigAcl changes the owner, permissions and read only flag of web.config so it can be edited, after
    saving the original values. This puts them back. It does nothing if Unblock-WebConfigAcl was not used. If a step
    fails, a warning is shown and the remaining steps are still attempted.
    #>

    $state = $script:webConfigOriginalState
    if (-not $state) { return }
    $script:webConfigOriginalState = $null

    $restoredAll = $true

    # Restored in this order because the permissions step may remove the access the other steps need
    try {
        Set-ItemProperty -Path $state.Path -Name IsReadOnly -Value $state.IsReadOnly -ErrorAction Stop
    } catch {
        $restoredAll = $false
        Write-Warning "Could not restore the read only flag on $($state.Path): $($_.Exception.Message)"
    }

    try {
        $acl = Get-Acl -Path $state.Path -ErrorAction Stop
        if ($acl.Owner -ne $state.Owner) {
            $acl.SetOwner((New-Object -TypeName System.Security.Principal.NTAccount -ArgumentList $state.Owner))
            Set-Acl -Path $state.Path -AclObject $acl -ErrorAction Stop
        }
    } catch {
        $restoredAll = $false
        Write-Warning "Could not restore the original owner ($($state.Owner)) of $($state.Path): $($_.Exception.Message)"
    }

    try {
        $acl = Get-Acl -Path $state.Path -ErrorAction Stop
        $acl.SetSecurityDescriptorSddlForm($state.Dacl, [System.Security.AccessControl.AccessControlSections]::Access)
        Set-Acl -Path $state.Path -AclObject $acl -ErrorAction Stop
    } catch {
        $restoredAll = $false
        Write-Warning "Could not restore the original permissions on $($state.Path): $($_.Exception.Message)"
    }

    if ($restoredAll) {
        Write-Host "Restored the original owner, permissions and read only flag of $($state.Path)"
    }
}

function Set-FileAclOwner ($file, $owner) {
    <#
    .SYNOPSIS
    Sets NTFS file owner

    .DESCRIPTION
    Sets NTFS file owner

    .PARAMETER file
    File path as string

    .PARAMETER owner
    Account as string to set as owner

    .LINK
    https://stackoverflow.com/questions/22988384/powershell-change-owner-of-files-and-folders
    #>

    $acl = Get-Acl($file)
    $account = New-Object -TypeName System.Security.Principal.NTAccount -ArgumentList $owner
    $acl.SetOwner($account)
    Set-Acl -Path $file -AclObject $acl
}

function Set-FileAclPermissions ($file, $accString, $rights, $inheritanceFlags, $propagationFlags, $type) {
    <#
    .SYNOPSIS
    Set NTFS file permissions

    .DESCRIPTION
    Set NTFS permissions for specified file

    .PARAMETER file
    File path as string

    .PARAMETER accString
    Account to set permissions for as string

    .PARAMETER rights
    Access Rights - https://docs.microsoft.com/en-us/dotnet/api/system.security.accesscontrol.filesystemrights?view=dotnet-plat-ext-3.1

    .PARAMETER inheritanceFlags
    Inheritence flags - https://docs.microsoft.com/en-us/dotnet/api/system.security.accesscontrol.inheritanceflags?view=dotnet-plat-ext-3.1

    .PARAMETER propagationFlags
    Propagation flags - https://docs.microsoft.com/en-us/dotnet/api/system.security.accesscontrol.propagationflags?view=dotnet-plat-ext-3.1

    .PARAMETER type
    Access control type - https://docs.microsoft.com/en-us/dotnet/api/system.security.accesscontrol.accesscontroltype?view=dotnet-plat-ext-3.1

    .LINK
    https://docs.microsoft.com/en-us/powershell/module/microsoft.powershell.security/set-acl?view=powershell-7

    .LINK
    https://docs.microsoft.com/en-us/dotnet/api/system.security.accesscontrol.filesystemaccessrule.-ctor?view=dotnet-plat-ext-3.1#System_Security_AccessControl_FileSystemAccessRule__ctor_System_String_System_Security_AccessControl_FileSystemRights_System_Security_AccessControl_InheritanceFlags_System_Security_AccessControl_PropagationFlags_System_Security_AccessControl_AccessControlType_
    #>

    $acl = Get-Acl($file)
    $accessRule = New-Object System.Security.AccessControl.FileSystemAccessRule $accString, $rights, $inheritanceFlags, $propagationFlags, $type
    $acl.SetAccessRule($accessRule)
    Set-Acl -Path $file -AclObject $acl
}

function Decline-SupersededUpdates ($verbose){
    <#
    .SYNOPSIS
    Declines approved updates that have been approved and are superseded by other updates.

    .DESCRIPTION
    Declines all updates that have been approved and are superseded by other updates. The update will only be declined if a superseding update has been approved.

    .LINK
    ApprovedStates - https://docs.microsoft.com/en-us/previous-versions/windows/desktop/aa354257(v=vs.85)

    .LINK
    IUpdate - https://docs.microsoft.com/en-us/previous-versions/windows/desktop/bb313429(v=vs.85)

    .LINK
    UpdateCollection - https://docs.microsoft.com/en-us/previous-versions/windows/desktop/ms752803(v=vs.85)
    #>
    $declineCount = 0
    $wsusServer = Get-WsusAdminServer
    $scope = New-Object Microsoft.UpdateServices.Administration.UpdateScope

    $scope.ApprovedStates = "LatestRevisionApproved"
    $updates = $wsusServer.GetUpdates($scope)

    foreach ($update in $updates){
        $updatesThatSupersede = $update.GetRelatedUpdates("UpdatesThatSupersedeThisUpdate")
        if($updatesThatSupersede.Count -gt 0) {
            foreach ($super in $updatesThatSupersede)
            {
                if ($super.IsApproved){
                    if (Test-WsusShouldProcess $update.Title 'Decline superseded update') {
                        $update.Decline()
                        $declineCount++
                    } elseif ($WhatIfPreference) {
                        $declineCount++
                    }
                    break
                }
            }
        }
    }

    if($verbose) {
        if ($WhatIfPreference) {
            Write-Host "Obsolete Updates that would be declined: $declineCount"
        } else {
            Write-Host "Obsolete Updates Declined: $declineCount"
        }
    } else {
        return $declineCount
    }
}
function Start-WsusLog {
    <#
    .SYNOPSIS
    Starts a transcript log of this run and removes old logs.

    .DESCRIPTION
    Writes a transcript to $LogPath (default C:\Scripts\Logs) so unattended scheduled task runs can be reviewed.
    Logs older than $LogRetentionDays days are deleted. A problem with logging only produces a warning. No log is written with -WhatIf.
    Returns $true if a transcript was started.
    #>
    if ($NoLog -or $WhatIfPreference -or [string]::IsNullOrWhiteSpace($LogPath)) { return $false }

    try {
        $null = New-Item -Path $LogPath -ItemType Directory -Force -ErrorAction Stop
        $logFile = Join-Path $LogPath ('Optimize-WsusServer_{0:yyyyMMdd_HHmmss}.log' -f (Get-Date))
        $null = Start-Transcript -Path $logFile -ErrorAction Stop
        Write-Host "Logging to $logFile"
    } catch {
        Write-Warning "Could not start logging to $LogPath ($($_.Exception.Message)). Continuing without a log."
        return $false
    }

    Get-ChildItem -Path $LogPath -Filter 'Optimize-WsusServer_*.log' -File -ErrorAction SilentlyContinue |
        Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-$LogRetentionDays) } |
        Remove-Item -Force -ErrorAction SilentlyContinue

    return $true
}
#-----------------------------------------------------------[Execution]------------------------------------------------------------
$logStarted = Start-WsusLog
$exitCode = 0

try {
    # The IIS path is only needed by the IIS configuration checks
    if ($FirstRun -or $CheckConfig) {
        $iisPath = Get-WsusIISLocalizedNamespacePath
    }

    # Check commandline parameters.
    switch($true) {
        ($FirstRun) {
            Write-Host "All of the following processes are highly recommended!" -ForegroundColor Blue -BackgroundColor White

            switch($true) {
                (Confirm-Prompt "Run WSUS IIS configuration optimization?") {
                    $wsusIISConfig = Get-WsusIISConfig
                    Test-WsusIISConfig $wsusIISConfig $recommendedIISSettings
                }
                (Confirm-Prompt "Run WSUS database optimization?") {
                    Optimize-WsusDatabase
                }
                (Confirm-Prompt "Run WSUS server optimization?") {
                    Optimize-WsusUpdates
                }
                (Confirm-Prompt "Create daily WSUS server optimization scheduled task?") {
                    New-WsusMaintenanceTask('Daily')
                }
                (Confirm-Prompt "Create weekly WSUS database optimization scheduled task?") {
                    New-WsusMaintenanceTask('Weekly')
                }
                (Confirm-Prompt "Disable device driver synchronization?") {
                    Disable-WsusDriverSync
                }
            }
            Break
        }
        ($DisableDrivers) {
            Disable-WsusDriverSync
        }
        ($DeclineSupersededUpdates) {
            Decline-SupersededUpdates $true
        }
        ($DeepClean) {
            Invoke-DeepClean $unneededUpdatesbyTitle $unneededUpdatesbyProductTitles
        }
        ($InstallDailyTask) {
            New-WsusMaintenanceTask('Daily')
        }
        ($InstallWeeklyTask) {
            New-WsusMaintenanceTask('Weekly')
        }
        ($CheckConfig) {
            $wsusIISConfig = Get-WsusIISConfig
            Test-WsusIISConfig $wsusIISConfig $recommendedIISSettings
        }
        ($OptimizeServer) {
            Optimize-WsusUpdates
        }
        ($OptimizeDatabase) {
            Optimize-WsusDatabase
        }
    }
}
catch {
    # Record the failure in the log and make the scheduled task show a non-zero result
    Write-Error "Optimize-WsusServer failed: $($_.Exception.Message)"
    $exitCode = 1
}
finally {
    if ($logStarted) {
        try { $null = Stop-Transcript } catch { }
    }
}

if ($exitCode -ne 0) { exit $exitCode }
