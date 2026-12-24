<#
.SYNOPSIS
    Script to export all Exchange Mailbox Databases statistics and corresponding disk/volume sizes to a csv and sending a
    html-based mail report (can be opt out). The csv files can be used for bulk mailbox moves and finally recreating an empty
    database with a new default edb file and a resetted log file stream.

.DESCRIPTION
    This script exports all important informations of all Exchange Mailbox databases in this organization. Based on all thresholds
    in settings.cfg file, it will show critical volumes or databases in different colors. Additionally it will create one or more
    csv files, one with ALL databases, one with all critical databases exceeding one or more thresholds and one with all staging databases
    which habe all values below the staging thresholds. Staging databases are used as destination databases for bulk mailbox moves
    for cleaning up overloaded databases (use exchange_DBredistribute.ps1) to finally re-create DB and LOG files (use exchange_DBrecreate.ps1)

.PARAMETER NoMail
    <optional> An email report will NOT be sent

.EXAMPLE
    .\exchange_DBstats.ps1 [-NoMail]

.NOTES
    Steffen Meyer
    Cloud Solution Architect
    Microsoft Deutschland GmbH

    V1.0 03.06.2025 - Initial Version
    V1.1 04.06.2025 - Change archive collection method to save a lot of time
    V1.2 05.06.2025 - no parameter CSVFileName anymore
    V1.3 05.06.2025 - take into account of UNLIMITED quotas
    V1.5 15.07.2025 - in instead of eq, Archive count corrected
    V1.6 29.07.2025 - adding SUM line
    V1.7 30.07.2025 - changed HTML code, bold TOTAL line
    V2.0 23.09.2025 - collecting disk sizes to be compared with disk thresholds, added table of critical disks and/or dbs, if there are some, so move-mailbox sources can be found easily
    V2.1 24.09.2025 - Adding CriticalCsvFile, if there are critical disks or databases found (based on critical thresholds in settings.cfg)
    V2.2 25.09.2025 - Adding StagingCsvFile with all possible destination databases for mailbox moves/distributions, based on staging thresholds in settings.cfg (if there are "special" separate dbs, you need to exclude these dbs manually from CSV before moving.)
    V2.3 29.10.2025 - Adding volume size reporting support for operating systems "Windows Server 2012R2" and older
    V2.4 03.12.2025 - add descriptions and making sure to always create a -->staging<-- csv file/attachment
    V2.5 21.12.2026 - Add DAGFilter
#>

[CmdletBinding()]
Param(
     [parameter(Mandatory=1,Position=0,HelpMessage='Name of the settings file')]
     [string]$ConfigFile="settings.cfg",
     [parameter(Mandatory=0,Position=1,HelpMessage='No MailReport')]
     [switch]$NoMail
     )

$version = "V2.5_21.12.2026"

$now = Get-Date

Function Set-HighlightErrors
{
    [CmdletBinding()]
    Param
    (
        [Parameter(Mandatory,ValueFromPipeline)]
        [string]$Line,

        [Parameter(Mandatory)]
        [string]$CSSErrorClass,

        [Parameter(Mandatory)]
        [string]$CSSWarnClass,

        [Parameter(Mandatory)]
        [string]$CSSPassClass,

        [Parameter(Mandatory)]
        [string]$CSSInfoClass,

        [Parameter(Mandatory)]
        [string]$ERRORValue,

        [Parameter(Mandatory)]
        [string]$WARNValue,

        [Parameter(Mandatory)]
        [string]$PASSValue,
        
        [Parameter(Mandatory)]
        [string]$INFOValue
    )
    Process
    {
        $Line = $Line.Replace("<td>$INFOValue</td>","<td class=""$CSSInfoClass"">$INFOValue</td>")
        $Line = $Line.Replace("<td>$PASSValue</td>","<td class=""$CSSPassClass"">$PASSValue</td>")
        $Line = $Line.Replace("<td>$WARNValue</td>","<td class=""$CSSWarnClass"">$WARNValue</td>")
        $Line = $Line.Replace("<td>$ERRORValue</td>","<td class=""$CSSErrorClass"">$ERRORValue</td>")
        Return $Line
    }
}

$ScriptPath = $PSScriptRoot

Write-Host "`n------------------------------------------------------------------------------------" -foregroundcolor green
Write-Host   "This report collects all important informations of all Exchange Databases in this   " -foregroundcolor green
Write-Host   "organization, e.g. where it is currently mounted, Disk sizes, Disk types, DB sizes, " -foregroundcolor green
Write-Host   "DB whitespaces (root tables), Mailbox counts, Archive counts, DB quotas, paths,     " -foregroundcolor green
Write-Host   "circular logging and more to a common *.csv-file. Additionally, it sends an HTML-   " -ForegroundColor green
Write-Host   "based email report (can be opt out) with all important numbers.                     " -ForegroundColor green
Write-Host "`nBased on thresholds in settings.cfg config file, critical and warnings are high-    " -ForegroundColor green
Write-Host   "lighted in HTML report. Additionally and also based on your thresholds and values,  " -ForegroundColor green
Write-Host   "one or more attachments are added to the mail report and stored in script path.     " -ForegroundColor green
Write-Host   "You can easily use these attachments to find critical disks/databases and also      " -ForegroundColor green
Write-Host   "staging/destination databases for emptying heavily loaded databases into others     " -ForegroundColor green
Write-Host   "by using Migration Batches or Move-Requests (using exchange_DBredistribute.ps1.     " -ForegroundColor green
Write-Host   "Finally, you can re-create this empty database(s) using exchange_DBrecreate.ps1.    " -ForegroundColor green
Write-Host   "------------------------------------------------------------------------------------" -foregroundcolor green

Write-Host "`nScript version: $version"
Write-Host   "Script started: $(Get-Date $now -Format "dd.MM.yyyy HH:mm")"

#ConfigFile (settings.cfg)
$ConfigFile = $ConfigFile -replace '^\.\\', ''

if (Test-Path -Path "$ScriptPath\$($ConfigFile)")
{
    $Config = Get-Content -Path "$ScriptPath\$($ConfigFile)"
}
else
{
    Write-Host "`nWARNING: The required file $($ConfigFile) is missing. Add the file to ensure a working SCRIPT/MAIL REPORT." -ForegroundColor Yellow
    Return
}

#Company/Environmentname
$Company = ($config | Where-Object {$_.StartsWith("Company")}).split('=',2)[1]

#DAG Filter
$DAGList = ($config | Where-Object {$_.StartsWith("DAGFilter")}).split('=',2)[1]

#Thresholds for Highlighting
$CritFreeSpace = ($config | Where-Object {$_.StartsWith("CriticalFreeSpaceinGB")}).split('=',2)[1]
$WarnFreeSpace = ($config | Where-Object {$_.StartsWith("WarningFreeSpaceinGB")}).split('=',2)[1]
$StagFreeSpace = ($config | Where-Object {$_.StartsWith("StagingFreeSpaceinGB")}).split('=',2)[1]
$CritFreePercent = ($config | Where-Object {$_.StartsWith("CriticalFreePercent")}).split('=',2)[1]
$WarnFreePercent = ($config | Where-Object {$_.StartsWith("WarningFreePercent")}).split('=',2)[1]
$StagFreePercent = ($config | Where-Object {$_.StartsWith("StagingFreePercent")}).split('=',2)[1]
$CritDBSize = ($config | Where-Object {$_.StartsWith("CriticalDBSizeInGB")}).split('=',2)[1]
$WarnDBSize = ($config | Where-Object {$_.StartsWith("WarningDBSizeinGB")}).split('=',2)[1]
$StagDBSize = ($config | Where-Object {$_.StartsWith("StagingDBSizeinGB")}).split('=',2)[1]
$CritMBXCount = ($config | Where-Object {$_.StartsWith("CriticalMailboxCountperDB")}).split('=',2)[1]
$WarnMBXCount = ($config | Where-Object {$_.StartsWith("WarningMailboxCountperDB")}).split('=',2)[1]
$StagMBXCount = ($config | Where-Object {$_.StartsWith("StagingMailboxCountperDB")}).split('=',2)[1]

#Mailoptions
$MailServer = ($config | Where-Object {$_.StartsWith("MailServer")}).split('=',2)[1]
$MailFrom = ($config | Where-Object {$_.StartsWith("MailFrom")}).split('=',2)[1]
$Recipients = ($config | Where-Object {$_.StartsWith("Recipients")}).split('=',2)[1]
[string[]]$MailTo = $Recipients.Split(',')
$MailSubject = "Exchange Database(s) & Disk(s) Report - $($Company) - $now"

#CsvFileNames/OutputFiles
$CsvFileName = $Company + '_' + $(get-date -f yyyyMMdd) + '.csv'
$OutputFile = Join-Path $ScriptPath -ChildPath $CsvFileName
$CritCsvFileName = $Company + '_critical_' + $(get-date -f yyyyMMdd) + '.csv'
$CritOutputFile = Join-Path $ScriptPath -ChildPath $CritCsvFileName
$StagCsvFileName = $Company + '_staging_' + $(get-date -f yyyyMMdd) + '.csv'
$StagOutputFile = Join-Path $ScriptPath -ChildPath $StagCsvFileName

#HTML/CSS
$Style =   "<html>
           <head>
           <style type=$("text/css")>
           table {border-collapse:collapse; border-spacing:0; margin:0}
           div, td {padding:0;}
           div {margin:0 !important;}
           BODY{font-family: Arial, sans-serif ;font-size: 8px;}
           H1{font-size: 16px;}
           H2{font-size: 14px;}
           H3{font-size: 12px;}
           H4{font-size: 10px;}
           H5{font-size: 9px;}
           TABLE{font-size: 8pt;}
           TH{border: 1px solid black; background: #dddddd; padding: 5px; color: #000000;}
           TD{border: 1px solid black; padding: 5px; }
           td.pass{background: #7FFF00;}
           td.warn{background: #FFE600;}
           td.fail{background: #FF0000; color: #ffffff;}
           td.info{background: #85D4FF;}
           </style>
           </head>"

#HTML Body headline
$Mailbody = "<body>
           <H2 align=""left"">Exchange Database(s) & Disk(s) Report - $Company - $(Get-Date $now -Format 'dd.MM.yyyy HH:mm')</H2>"

#HTML/CSS highlighting
$Pass = "OK"
$Warn = "WARNING"
$Fail = "CRITICAL"
$Info = "SWITCHED"

#START SCRIPT

#Check if Exchange SnapIn is available and load it
$SnapIn = "Microsoft.Exchange.Management.PowerShell.SnapIn"

if (!(Get-PSSession | Where-Object ConfigurationName -contains "Microsoft.Exchange"))
{
    if (Get-PSSnapin -Name $SnapIn -Registered -ErrorAction SilentlyContinue)
    {
        Write-Host "`nLoading the Exchange Powershell SnapIn..." -ForegroundColor Yellow
        Add-PSSnapin $SnapIn -ErrorAction SilentlyContinue
        . $env:ExchangeInstallPath\bin\RemoteExchange.ps1
        Connect-ExchangeServer -auto -AllowClobber
    }
    else
    {
        Write-Host "`nERROR: Exchange Management Tools are not installed. Run the script on a different machine." -ForegroundColor Red
        Return
    }
}

#Detect, where the script is executed
if (!(Get-ExchangeServer -Identity $env:COMPUTERNAME -ErrorAction SilentlyContinue).serverrole -eq "Mailbox")
{
    Write-Host "`nNOTICE: Script is executed on a non-Exchangeserver..." -ForegroundColor Cyan
}

#DAGFilter
if ($DAGList)
{
    $DAGs = $DAGList | foreach {$_ -split ","}
    Write-Host "`nWARNING: DAG Filter active!" -ForegroundColor Yellow
    Write-Host "Filtered DAG(s): $DAGList"
}

#Fetching databases
Write-Host "`nNOTICE: Fetching all Databases..." -foregroundcolor Cyan
if ($DAGs)
{
    $Databases = Get-MailboxDatabase -status | Where-Object MasterServerOrAvailabilityGroup -in $DAGs | Sort-Object name
}
else
{
    $Databases = Get-MailboxDatabase -status | Sort-Object name
}

Write-Host "We found $($Databases.Count) Database(s)." -ForegroundColor White

#Fetching Archives
$Archives = $null
Set-ADServerSettings -ViewEntireForest $True

Write-Host "`nNOTICE: Fetching all ARCHIVE mailboxes directly at the beginning (to save time), but this may take a while..." -foregroundcolor Cyan

try
{
    $Archives = Get-Mailbox -Archive -resultsize unlimited -ignoredefaultscope -ErrorAction Stop -WarningAction SilentlyContinue
}
catch
{
    Write-Host "ERROR: There was a problem searching for ARCHIVE mailboxes, please review and re-run the script.`n" -ForegroundColor Red
}

Write-Host "We found $(($Archives).count) Archive mailboxe(s)." -ForegroundColor White

Write-Host "`nNOTICE: Fetching all important numbers and statistics for databases..." -foregroundcolo Cyan

#Counter for Progressbar
$DBCount = ($Databases).count

#Collecting DB stats
$Results = @()
$CritResults = @()
$StagResults = @()
$Attachments = @()
$Count = 0
$DBSizeTotalInGB = $null
$WhiteSpaceTotalInGB = $null
$NetCapaTotalInGB = $null
$MBXTotal = $null
$ARCHTotal = $null
$PFMBXTotal = $null
$TOTAL = $null

foreach ($Database in $Databases)
{
    #Reset to null
    $ActPref = $null
    $DiskInfo = @()
    $DBSizeInGB = $null
    $WhiteSpaceInGB = $null
    $NetCapaInGB = $null
    $MBX = $null
    $ARCH = $null
    $PFMBX = $null
    $TotalMBX = $null
     
    #ProgressBar
    $Count++
    $Activity = "Analyzing Databases... [$($Count)/$($DBCount)]"
    $Message = "Getting Statistics for Database: $($Database)"
    Write-Progress -Status $Message -Activity $Activity -PercentComplete (($Count/$DBCount)*100)
            
    #Database stats
    $MountedOn = (($Database).MountedOnServer -split "\.")[0]
    $ActPref = (($Database).activationpreference | where key -in (($Database).MountedOnServer -split "\.")[0]).value
    $EDBFilePath = $Database.EdbFilepath
    
    #Read out Disk Volumes and its sizes
    $ScriptBlock = {
        Param($EDBFilePath)
        
        $Folder = Split-Path $EDBFilePath -Parent

        $OS = (Get-CimInstance Win32_OperatingSystem).version
        $OSVersion = [version]$OS

        try
        {
            #Windows Server 2012R2 and older
            if ($OSVersion.Major -le 6)
            {
                $clusvols = (Get-Volume -FilePath $Folder -ErrorAction Stop).ObjectId
            }
            #Windows Server 2016 and newer
            else
            {
                $clusvols = (Get-Volume -FilePath $Folder -ErrorAction Stop).UniqueId
            }

            foreach ($clusvol in $clusvols)
            {
                $clusvol = $clusvol.replace('\', '\\')

                if (Get-CimInstance -ClassName Win32_Volume -ComputerName $Database.MountedOnServer -Filter "DeviceID='$clusvol'")
                {
                    [PSCustomObject]@{
                    Vol = Get-CimInstance -ClassName Win32_Volume -ComputerName $Database.MountedOnServer -Filter "DeviceID='$clusvol'" -ErrorAction Stop
                    }
                }
            }
        }
        catch
        {
        Write-Host "`nERROR: We couldn't collect disk values for disk ""$root"" ($($Database.name)) on server $($MountedOn)." -ForegroundColor Red
        }
    }
        
    $DiskInfo = Invoke-Command -ComputerName $Database.MountedOnServer -ScriptBlock $ScriptBlock -ArgumentList $EDBFilePath
    
    #Collect Disk values from object
    $Root = $Diskinfo.Vol.Label
    $PathType = if ($Diskinfo.Vol.Name -match '^[A-Z]:\\$') { "DriveLetter" } else { "MountPoint" }
    $TotalGB = [math]::round(($DiskInfo.Vol.Capacity / 1GB),0)
    $FreeGB = [math]::round(($DiskInfo.Vol.FreeSpace / 1GB),0)
    $FreePercent = [math]::round((($DiskInfo.Vol.FreeSpace * 100 / $DiskInfo.Vol.Capacity)),1)
    
    #Collect DB values
    $DBSizeInGB = $Database.databasesize.toGB()
    $WhiteSpaceInGB = $Database.availablenewmailboxspace.toGB()
    $NetCapaInGB = $DBSizeInGB - $WhiteSpaceInGB
    
    #Count Mailboxes
    try
    {
        $MBX = (Get-Mailbox -resultsize unlimited -database $Database.name -ErrorAction Stop -WarningAction SilentlyContinue).count
    }
    catch
    {
        Write-Host "`nERROR: We couldn't collect Mailboxes for database $($Database.name)." -ForegroundColor Red
    }
    
    #Count archive mailboxes per DB
    $ARCH = $Archives.archivedatabase.Name -like $Database.Name

    if ($ARCH)
    {
        $ARCH = $ARCH.Count
    }
    else
    {
        $ARCH = "0"
    }

    #Public Folder mailboxes per DB
    try
    {
        $PFMBX = (Get-Mailbox -resultsize unlimited -publicfolder -database $Database.name -ErrorAction Stop -WarningAction SilentlyContinue).count
    }
    catch
    {
        Write-Host "`nERROR: We couldn't collect PublicFolder mailboxes for database $($Database.name)." -ForegroundColor Red
    }
    
    #Sum all mailboxes
    $TotalMBX = $MBX + $ARCH + $PFMBX

    #Filling up a sorted array with all values    
    $data = [ordered] @{
        Database = $Database.Name
        DAG = $Database.MasterServerOrAvailabilityGroup.Name
        MountedOn = $MountedOn       
        "On ActPref 1" = if ($ActPref -gt 1) {"SWITCHED"} elseif ($ActPref -lt 1) {"CRITICAL"} else {"OK"}
        VolLabel = $Root
        VolType = $PathType
        "TotalSize in GB" = $TotalGB
        "FreeSpace in GB" = $FreeGB
        "FreeSpace %" = $FreePercent
        FreeSpace = if ($FreeGB -lt $CritFreeSpace -or $FreePercent -lt $CritFreePercent) {"CRITICAL"} elseif ($FreeGB -lt $WarnFreeSpace -or $FreePercent -lt $WarnFreePercent) {"WARNING"} else {"OK"}            
        "Gross DBSize in GB" = $DBSizeInGB
        "Whitespace in GB" = $WhiteSpaceInGB
        "Net DBSize in GB" = $NetCapaInGB
        DBSize = if ($NetCapaInGB -gt $CritDBSize) {"CRITICAL"} elseif ($NetCapaInGB -gt $WarnDBSize) {"WARNING"} else {"OK"}            
        Mailboxes = $MBX
        Archives = $ARCH
        "PF Mailboxes" = $PFMBX             
        TotalMBX = $TotalMBX
        MBXperDB = if ($TotalMBX -gt $CritMBXCount) {"CRITICAL"} elseif ($TotalMBX -gt $WarnMBXCount) {"WARNING"} else {"OK"}
        CircLog = $Database.CircularLoggingEnabled
        LastFullBK = $Database.LastFullBackup
        LastIncBK = $Database.LastIncrementalBackup
        IsRecoveryDB = $Database.Recovery
        ExclfromProvi = $Database.IsExcludedFromProvisioning
        IssueWarInGB = if ($Database.IssueWarningQuota.isunlimited -eq $True) {"UNLIMITED"} else {$Database.IssueWarningQuota.value.toGB()}
        ProhSendInGB = if ($Database.ProhibitSendQuota.isunlimited -eq $True) {"UNLIMITED"} else {$Database.ProhibitSendQuota.value.toGB()}
        ProhSendRecInGB = if ($Database.ProhibitSendReceiveQuota.isunlimited -eq $True) {"UNLIMITED"} else {$Database.ProhibitSendReceiveQuota.value.toGB()}
        RecItemsWaInGB = if ($Database.RecoverableItemsWarningQuota.isunlimited -eq $True) {"UNLIMITED"} else {$Database.RecoverableItemsWarningQuota.value.toGB()}
        RecItemsInGB = if ($Database.RecoverableItemsQuota.isunlimited -eq $True) {"UNLIMITED"} else {$Database.RecoverableItemsQuota.value.toGB()}
        DelItemRetInDays = $Database.DeletedItemRetention.Totaldays
        MBXRetInDays = $Database.MailboxRetention.Totaldays
        MountDial = $Database.AutoDatabaseMountDial
        DBPath = $Database.EdbFilePath.Pathname
        LogPath = $Database.LogFolderPath.Pathname
    }
    
    #Creating "all databases" object and adding array values
    $Results += New-Object -TypeName PSObject -Property $data

    #Creating "critical" DB object to report separately
    if ($data.FreeSpace -eq "CRITICAL" -or $data.DBSize -eq "CRITICAL" -or $data.MBXperDB -eq "CRITICAL")
    {
        $CritResults += New-Object -TypeName PSObject -Property $data
    }

    #Creating "staging" DB object to report separately
    if ($FreeGB -gt $StagFreeSpace -and $FreePercent -gt $StagFreePercent -and $NetCapaInGB -lt $StagDBSize -and $TotalMBX -lt $StagMBXCount)
    {
        $StagResults += New-Object -TypeName PSObject -Property $data
    }
    
    #TOTAL numbers    
    $DBSizeTotalInGB += ($DBSizeInGB | measure -Sum).Sum
    $WhiteSpaceTotalInGB += ($WhiteSpaceInGB | measure -Sum).Sum
    $NetCapaTotalInGB += ($NetCapaInGB | measure -Sum).Sum
    $MBXTotal += ($MBX | measure -Sum).Sum
    $ARCHTotal += ($ARCH | measure -Sum).Sum
    $PFMBXTotal += ($PFMBX | measure -Sum).Sum
    $TOTAL += ($TotalMBX | measure -Sum).Sum
}
Write-Progress -Activity $Activity -Completed

#Export ALL databases to a CSVFile
if ($Results)
{
    try
    {
        $Results | Export-Csv -Path $OutputFile -Encoding UTF8 -Delimiter ";" -NoTypeInformation -ErrorAction Stop

        $Attachments += $OutputFile
        Write-Host "`nINFO: All Exchange Disk(s) & Database(s) statistics were successfully exported to ""$($OutputFile)""." -ForegroundColor Green
    }
    catch
    {
        Write-Host "`nERROR: All Exchange Disk(s) & Database(s) statistics couldn't be exported to ""$($OutputFile)""." -ForegroundColor Red
    }
}
else
{
    Write-Host "`nERROR: We couldn't export any information of at least one Exchange database in this organization, verify and re-run this script." -ForegroundColor Red
}

#If there are critical results, create a separate CritCSVFile
if ($CritResults)
{
    try
    {
        $CritResults | Export-Csv -Path $CritOutputFile -Encoding UTF8 -Delimiter ";" -NoTypeInformation -ErrorAction Stop

        $Attachments += $CritOutputFile
        Write-Host "INFO: Critical Exchange Disk(s) & Database(s) statistics were successfully exported to ""$($CritOutputFile)""." -ForegroundColor Green
    }
    catch
    {
        Write-Host "ERROR: Critical Exchange Disk(s) & Database(s) statistics couldn't be exported." -ForegroundColor Red
    }
}

#If there are staging results, create a separate StagingCSVFile
if ($StagResults)
{
    try
    {
        $StagResults | Export-Csv -Path $StagOutputFile -Encoding UTF8 -Delimiter ";" -NoTypeInformation -ErrorAction Stop

        $Attachments += $StagOutputFile
        Write-Host "INFO: Staging Exchange Database(s) were successfully exported to ""$($StagOutputFile)""." -ForegroundColor Green
    }
    catch
    {
        Write-Host "ERROR: A list of Staging Database(s) with values below your thresholds in $($ConfigFile) couldn't be exported." -ForegroundColor Red
    }
}
else
{
    Write-Host "ERROR: We could't find any Staging Database(s) with values below your staging thresholds in $($ConfigFile)." -ForegroundColor Red
}

#Adding SUM line for HTML Output
$Results += New-Object PSObject -Property @{"Database" = "TOTAL"; "Gross DBSize in GB" = "DB Size`r`n"  + "$DBSizeTotalinGB" + " GB"; "Whitespace in GB" = "Whitespace`r`n" + "$WhiteSpaceTotalInGB" + " GB"; "Net DBSize in GB" = "DB NetCapacity`r`n" + "$NetCapaTotalInGB" + " GB"; "Mailboxes" = "$MBXTotal" + "`r`nMailboxes"; "Archives" = "$ARCHTotal" + "`r`nArchives" ; "PF Mailboxes" = "$PFMBXTotal" + "`r`nPF Mailboxes" ; "TOTALMBX" = "$Total" + "`r`nTOTAL MBX"}

#Optional: Send HTML based email report
if (!($NoMail))
{
    try
    {
        #if there are critical results, show separate table first
        if ($CritResults)
        {
            #Adding headline for "Critical disks and databases table"
            $Mailbody += "<body>
            <H3 align=""left""><font color=""#FF0000"">Critical Exchange Database(s) & Disk Size(s) Table</H3></Body>"
            
            $CritTable = $CritResults | select-object -Property "Database","DAG","MountedOn","On ActPref 1","VolLabel","VolType","TotalSize in GB","FreeSpace in GB","FreeSpace %","FreeSpace","Gross DBSize in GB","Whitespace in GB","Net DBSize in GB","DBSize","Mailboxes","Archives","PF Mailboxes","TOTALMBX","MBXperDB" | ConvertTo-Html -Fragment | Set-HighlightErrors -CSSErrorClass fail -CSSWarnClass warn -CSSPassClass pass -CSSInfoClass info -ERRORValue $Fail -WARNValue $Warn -PASSValue $Pass -INFOValue $Info
        
            #Add CritTable to Mailbody
            $Mailbody += $CritTable

            if (!($StagResults))
            {
                #Adding headline for "Critical disks and databases table"
                $Mailbody += "<body>
                <H3 align=""left""><font color=""#FFA500"">NOTICE: We could't find any Staging Exchange Database(s) with values below your thresholds in ""$($ConfigFile)"".</H3></Body>"
            }
        }
        else
        {
            $Mailbody += "<body>
            <H3 align=""left""><font color=""#008000"">No Critical Exchange Database(s) & Disk Size(s) found.</H3></Body>"
        }
        
        #Adding BOLD letter/numbers in last line in HTML table, including CR
        $HtmlTable = $Results | select-object -Property "Database","DAG","MountedOn","On ActPref 1","VolLabel","VolType","TotalSize in GB","FreeSpace in GB","FreeSpace %","FreeSpace","Gross DBSize in GB","Whitespace in GB","Net DBSize in GB","DBSize","Mailboxes","Archives","PF Mailboxes","TOTALMBX","MBXperDB" | ConvertTo-Html -Fragment | Set-HighlightErrors -CSSErrorClass fail -CSSWarnClass warn -CSSPassClass pass -CSSInfoClass info -ERRORValue $Fail -WARNValue $Warn -PASSValue $Pass -INFOValue $Info
        $HtmlTable = $HtmlTable -replace "`r`n","<br>"
        $Lines = $HtmlTable -split "`n"
        $lastTrIndex = ($Lines | Select-String -Pattern "<tr>" | Select-Object -Last 1).Linenumber - 1
        $Lines[$lastTrIndex] = $Lines[$LastTrIndex] -replace '<td>(.*?)</td>','<td><b>$1</b></td>'
        $FinalHtmlTable = $Lines -join "`n"
        
        #Adding headline for "All databases"
        $Mailbody += "<body>
            <H3 align=""left"">All Exchange Database(s) Table</H3></Body>"

        #Adding "All databases" table to Mailbody
        $Mailbody += $FinalHtmlTable

        #Finalize HTML Mailbody
        $FinalHtml = "$Style`n" +
        "$Mailbody`n" +
        "</body>`n" +
        "</html>"
        
        #Send Mail with HTML body and CSV Outputfile as attachment
        Send-MailMessage -To $MailTo -From $MailFrom -Subject $MailSubject -BodyAsHtml $FinalHtml -Attachments $Attachments -SmtpServer $MailServer -Encoding UTF8 -ErrorAction Stop
        
        Write-Host "`nNOTICE: Mail report was sent to $($Recipients) successfully." -ForegroundColor Cyan
    }
    catch
    {
        Write-Host "`nERROR: Mail report couldn't be sent." -ForegroundColor Red
    }
}
else
{
    Write-Host "`nWARNING: An email report wasn't sent (Parameter -NoMail)." -ForegroundColor Yellow
}
#END SCRIPT