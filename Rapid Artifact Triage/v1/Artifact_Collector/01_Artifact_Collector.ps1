<#
    WinIR v1.0.0 - legacy artifact collector.  FROZEN.

    Preserved unchanged at git tag v1.0.0 and on branch v1-legacy because the
    write-up at https://www.eric-cyber.com/labs/windows-ir-differential-triage/
    describes this code. Do not add features here.

    Superseded by the v2 collector under collector/, which acquires native
    artifacts instead of parsing them into CSV on the suspect host.

    Component: legacy_v1   Version: 1.0.0 (frozen)   See VERSIONING.md
#>

Write-Host "Services Collection In Progress"
###########  Begin - Capture the Servicess ########### 
get-wmiobject win32_service | select name,state,displayname,processid,startmode,pathname,startname | export-csv C:\temp\_temp\services.csv -NoTypeInformation
###########  End - Capture the Servicess ########### 


Start-Sleep -s 2

Write-Host "Scheduled Tasks Collection In Progress"
###########  Begin - Capture the Scheduled Tasks ########### 
schtasks /query /V /FO csv | convertfrom-csv | where taskname -ne "TaskName" | select hostname,taskname, 'next run time',status,'logon mode','last run time', author, 'task to run','start in',comment,'scheduled task state','run as user' | Export-Csv "C:\temp\_temp\scheduled_tasks.csv" -NoTypeInformation
###########  End - Capture the Scheduled Tasks ########### 


Start-Sleep -s 2

Write-Host "DNS Cache Collection In Progress"
###########  Begin - Capture DNS Cache ########### 
Get-DnsClientCache | select-object Data,Name,Type| Export-Csv "C:\temp\_temp\dns_cache.csv" -NoTypeInformation
###########  End - Capture DNS Cache ########### 


Start-Sleep -s 2

Write-Host "Process list Collection In Progress"
###########  Begin - Capture the Process List ########### 
get-wmiobject win32_process | select name,executablepath,processid,parentprocessid,commandline | export-csv -Path "C:\temp\_temp\plist.csv" -NoTypeInformation
###########  End - Capture the Process Lists ########### 


Start-Sleep -s 2

Write-Host "Autoruns Collection In Progress"
###########  Begin - Capture the AutoRuns Details ########### 
$ARoutput = C:\temp\_temp\autorunsc.exe -c -h -s -nobanner -accepteula
$ARoutput | ConvertFrom-Csv | Export-Csv -Path "C:\temp\_temp\AutoRuns.csv" -NoTypeInformation
###########  End - Capture the AutoRuns Details ########### 


Start-Sleep -s 2

###########  BEGIN - EZ Tools Harness ###########
# Runs Eric Zimmerman's command line tools against the live host. Every tool
# is optional: it runs only if its binary was copied to C:\temp\_temp with this
# script. A missing binary is reported and skipped, so the collector still
# works with none of them present.
#
# Expected layout (single-file tools beside the script, folder tools in their
# own folder so their BatchExamples / Maps come along):
#   C:\temp\_temp\PECmd.exe
#   C:\temp\_temp\AppCompatCacheParser.exe
#   C:\temp\_temp\AmcacheParser.exe
#   C:\temp\_temp\RECmd\RECmd.exe            (with BatchExamples\)
#   C:\temp\_temp\EvtxECmd\EvtxECmd.exe      (with Maps\)
#
# Run elevated: the registry-based tools need it to read hives Windows holds
# open. Tool console output is written to ez_tools_log.txt, which travels with
# the Target folder.
#
# To add a tool or artifact, add one entry to $EZTools:
#   Name      Label shown while the collector runs
#   Exe       Path to the binary
#   ToolArgs  Its arguments. {out} is replaced with the tool's staging folder
#   Pick      Wildcard for the CSV to keep from that folder
#   Skip      Optional wildcard for CSVs to ignore (for example timeline files)
#   CsvOut    Name for the kept CSV. The merge script prefixes it with
#             baseline_ or target_ to name the worksheet, and Excel caps sheet
#             names at 31 characters, so keep this to 22 characters or fewer.

$EZStage = "C:\temp\_temp\_ez"
$EZLog   = "C:\temp\_temp\ez_tools_log.txt"

# High-value event IDs only: logons, explicit credentials, special privileges,
# process creation, service and task installs, account and group changes, log
# clearing, and PowerShell script blocks.
$EvtxIds = "4624,4625,4648,4672,4688,4697,4698,4720,4732,1102,7045,4104"

$EZTools = @(
    @{ Name     = "Prefetch (PECmd)"
       Exe      = "C:\temp\_temp\PECmd.exe"
       ToolArgs = @("-d", "C:\Windows\Prefetch", "--csv", "{out}", "-q")
       Pick     = "*.csv"; Skip = "*_Timeline*"; CsvOut = "prefetch.csv" },

    @{ Name     = "Shimcache (AppCompatCacheParser)"
       Exe      = "C:\temp\_temp\AppCompatCacheParser.exe"
       ToolArgs = @("--csv", "{out}")
       Pick     = "*.csv"; CsvOut = "shimcache.csv" },

    @{ Name     = "Amcache (AmcacheParser)"
       Exe      = "C:\temp\_temp\AmcacheParser.exe"
       ToolArgs = @("-f", "C:\Windows\appcompat\Programs\Amcache.hve", "--csv", "{out}")
       Pick     = "*UnassociatedFileEntries*.csv"; CsvOut = "amcache.csv" },

    @{ Name     = "Registry, system hives (RECmd)"
       Exe      = "C:\temp\_temp\RECmd\RECmd.exe"
       ToolArgs = @("-d", "C:\Windows\System32\config", "--bn", "C:\temp\_temp\RECmd\BatchExamples\Kroll_Batch.reb", "--csv", "{out}")
       Pick     = "*.csv"; CsvOut = "registry_system.csv" },

    @{ Name     = "Registry, user hives (RECmd)"
       Exe      = "C:\temp\_temp\RECmd\RECmd.exe"
       ToolArgs = @("-d", "C:\Users", "--bn", "C:\temp\_temp\RECmd\BatchExamples\Kroll_Batch.reb", "--csv", "{out}")
       Pick     = "*.csv"; CsvOut = "registry_users.csv" },

    @{ Name     = "Event logs (EvtxECmd)"
       Exe      = "C:\temp\_temp\EvtxECmd\EvtxECmd.exe"
       ToolArgs = @("-d", "C:\Windows\System32\winevt\Logs", "--inc", $EvtxIds, "--csv", "{out}")
       Pick     = "*.csv"; CsvOut = "evtx.csv" }
)

foreach ($tool in $EZTools) {
    if (-not (Test-Path $tool.Exe)) {
        Write-Host "$($tool.Name) skipped, binary not found at $($tool.Exe)"
        continue
    }

    Write-Host "$($tool.Name) Collection In Progress"
    $out = Join-Path $EZStage ([IO.Path]::GetFileNameWithoutExtension($tool.CsvOut))
    New-Item -ItemType Directory -Path $out -Force | Out-Null
    $toolArgs = $tool.ToolArgs | ForEach-Object { $_.Replace("{out}", $out) }

    "==== $($tool.Name) ====" | Out-File $EZLog -Append
    & $tool.Exe @toolArgs *>> $EZLog

    # Keep one CSV per tool, renamed to a short, predictable name.
    $csv = Get-ChildItem -Path $out -Filter *.csv -Recurse |
        Where-Object { $_.Name -like $tool.Pick -and -not ($tool.Skip -and $_.Name -like $tool.Skip) } |
        Sort-Object Name | Select-Object -First 1
    if ($csv) {
        Copy-Item $csv.FullName (Join-Path "C:\temp\_temp" $tool.CsvOut)
    } else {
        Write-Host "$($tool.Name) produced no CSV, see ez_tools_log.txt"
    }

    Start-Sleep -s 2
}

# Remove the staging folders; only the renamed CSVs move into Target.
Remove-Item $EZStage -Recurse -Force -ErrorAction SilentlyContinue
###########  END - EZ Tools Harness ###########


Start-Sleep -s 2
Write-Host "Netstat Collection In Progress"

###########  BEGIN - Capture the Netstat Detailst ########### 
$timespan = New-TimeSpan -Minutes 1
$timer = [diagnostics.stopwatch]::startnew()
while ($timer.elapsed -lt $timespan){
$gettcpconnections = Get-NetTCPConnection | Where-Object state -ne "Bound" | Select-Object localaddress,localport,remoteaddress,remoteport,state,owningprocess, @{Name="process";Expression={(Get-Process -id $_.OwningProcess).ProcessName}} | Export-Csv C:\Temp\_temp\net_connect.csv -NoTypeInformation -Append
$gettcpconnections
Write-Host "Working....."
start-sleep -Seconds 3

}
Write-Host "Capture Complete"
###########  END - Capture the Netstat Detailst ########### 


Start-Sleep -Seconds 2

###########  BEGIN - Create Target Directory ########### 
mkdir Target
###########  END - Create Target Directory ########### 



###########  BEGIN - Write the host + Date\Time info to .txt ########### 
$name = hostname
$date = get-date -Format s
# Remove : from date information
$date_formatted = $date -replace ":", "-"
# Add the Hostname and Date\Time Details to variable
$file_name = $date_formatted + "_" + $name + ".txt"
#Create a new file with Timestamp
New-Item -Path "C:\temp\_temp\Target" -Name "$file_name" -ItemType "File"
###########  END - Write the host + Date\Time info to .txt ########### 


###########  Begin - Folder Manipulation ########### 

# Move all of the generated Target files to the Target folder. 
move-Item C:\temp\_temp\*.csv C:\Temp\_temp\Target
move-Item C:\temp\_temp\*.txt C:\Temp\_temp\Target

###########  END - Folder Manipulation  ########### 

