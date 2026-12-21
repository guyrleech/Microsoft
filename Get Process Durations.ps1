#requires -version 3
<#
    Show process durations via security event logs when process creation/termination auditing is enabled

    @guyrleech 2019

    Modification History:

    10/05/2019  GRL   Added subject logon id to grid view output
                      Added enable/disable of process creatiuon and termination auditing

    12/05/2019  GRL   Remove process termination events from array for speed increase
                      Enable cmd line auditing when -enable specified

    13/05/2019  GRL   Added creation and modification times of executables & executable summary option
                      Added multiple computer capability

    23/05/2019  GRL   Added option for processing saved event log files
                      Added option for having no exe file details

    13/06/2019  GRL   Moved end event cache to hash table for considerable speed improvement

    14/06/2019  GRL   Fixed bug giving negative durations. Filtering on process stop collection building

    24/07/2019  GRL   Added time frames via logon sessions from LSASS
                      Added -listSessions to just show LSASS sessions retrieved
                      Changed -logon to -logonTimes and -boot to -bootTimes

    01/08/2019  GRL   Added microsecond granularity to logon times displayed

    03/08/19    GRL   Added elevation information and -elevated
                      Added -parents and -notparents

    04/08/19    GRL   Added -notProcessNames, -notsigned and -nostop

    18/08/19    GRL   Fixed logic bug with -nostop not giving process durations when not specified

    04/09/19    GRL   Fixed bug with -processNames and -notProcessNames

    09/10/19    GRL   Added -duration parameter

    03/06/20    GRL   Added -sinceBoot and -crashes

    05/06/20    GRL   Shows process which ended but start event not in the time window
                      If username in process exit different to starting username then displays this different user name
                      Only get logon sessions if logn times or sessions requested as very slow when sessions are high

    23/02/21    GRL   Moved win32_systemaccount query to be run only if the hashtable is required

    13/08/21    GRL   Added -allTerminations to try and find process termination events outside of the chosen time window

    07/10/24    GRL   Added code to limit number of retries to get remote system accounts as very slow if fails and keeps repeating

    13/11/2026  GRL   Added nulls for empty fields when no end event

    25/11/2026  GRL   Added -treeView to show an indented process tree with a timeline block per process, and -timelineWidth

    26/11/2026  GRL   Added -treeWindow to show a Process Monitor style WPF window with an expandable tree, aligned columns and a graphical timeline bar
    26/11/2026  GRL   Double clicking a process in the -treeWindow tree shows a dialog with all of that process's information, including its command line
    26/11/2026  GRL   Added a Copy JSON button to the process details dialog to copy all properties to the clipboard as JSON
    26/11/2026  GRL   -treeWindow timeline column now resizes with the window (bars redrawn proportionally from the live column width)
    26/11/2026  GRL   Added a Copy selected as JSON button on the main -treeWindow that copies the selected process's full detail set, not just the on-screen columns
    26/11/2026  GRL   Ctrl+C on the main -treeWindow copies the selected process's full details as JSON, the same as the Copy button
    26/11/2026  GRL   Added a right click context menu on the main -treeWindow tree with Details (as double click) and Copy as JSON (as Ctrl+C) options
    26/11/2026  GRL   Added per column filter boxes to the main -treeWindow that filter the tree to matching processes (and the ancestors of matches), with a Clear filters button
    26/11/2026  GRL   -treeWindow column filters are now treated as case-insensitive regular expressions; an invalid expression is tinted and ignored
    26/11/2026  GRL   Right clicking the parent process name or parent process id in the -treeWindow details dialog checks whether that parent process is still running and, if so, shows its live details (service name if a service, start time, owner, command line, etc.)
    26/11/2026  GRL   Right clicking the process name or parent process name in the -treeWindow details dialog offers Show in Explorer to locate the executable
    26/11/2026  GRL   Added the executable's file version and product version to the process details (Exe File Version / Exe Product Version), and File version / Product version to the live still-running lookup
    26/11/2026  GRL   Added a Dark mode toggle to the -treeWindow (main window and details dialog); the theme switches live and details dialogs follow the current state
    26/11/2026  GRL   Added a Buy Me A Coffee button to the -treeWindow main window
    26/11/2026  GRL   -treeWindow details dialog now sizes its height to the number of detail rows (capped to the screen) so all details fit without scrolling / resizing
    26/11/2026  GRL   -treeWindow dark mode choice is persisted to HKCU\Software\guyleech\process durations and restored on next launch
    26/11/2026  GRL   Added a Save all button to the -treeWindow that saves the whole tree, relationships and all details to a JSON file, and -loadFile to reload such a file and reproduce the same window including the details pane
    26/11/2026  GRL   -treeWindow details dialog can now search the event log for a process-exit (4689) event: for a parent that is no longer running, and for the process itself when it exited outside the queried time window
    26/11/2026  GRL   -treeWindow process exit search now falls back to a live check: if no exit event is found but the same process (pid, command line, parent) is still running, its live details are shown
    26/11/2026  GRL   Running the script with no parameters now shows a WPF options window (time range, output mode, filters, switches, load a saved JSON) and re-runs the script with the chosen options; includes a Buy Me A Coffee button
    26/11/2026  GRL   -treeWindow title/status now states a -last window in words ("in the last 10 minutes") rather than only a to-the-second from-time
    27/11/2026  GRL   Added a Logins button to the no-parameters options window that lists interactive logon sessions (LSA), time sorted, with seconds-before (default 15) and seconds-after (default 180) boxes, and runs the script against the chosen logon
    27/11/2026  GRL   Embedded a bubbling test tube icon that is shown in the taskbar / title bar of the WPF windows (options window, process tree window and details dialog)
    01/12/2026  GRL   Added -eventClixml to process events read from a clixml export of Get-WinEvent (offline analysis); the reporting machine(s) are taken from the file
    21/12/2026  GRL   Added an Events section to the no-parameters options window to choose a clixml file of exported events, which runs the script with -eventClixml
    21/12/2026  GRL   Added a Dark mode button to the no-parameters options window (and its Logins window), sharing the -treeWindow dark mode setting in HKCU
    21/12/2026  GRL   Added -credential, passed to Get-WinEvent, and a Credential button on the no-parameters options window to set it
    21/12/2026  GRL   Remote file info, process and CIM queries now reuse one PowerShell session and one CIM session per computer, created with -credential if given
    21/12/2026  GRL   Fixed remote file info - the path was null as $using: of the [ref] parameter sent the reference, and company/version details were lost
    21/12/2026  GRL   Dates in the -treeWindow process details (e.g. Exe Created / Exe Modified, start, end) are shown in the current locale rather than US format
    21/12/2026  GRL   The -treeWindow process details label Duration as "Duration (s)"
    21/12/2026  GRL   Added -useSSL and -skipCertificateChecks for the remote sessions, and tick boxes for them in the options window's Credential dialog
#>

<#
.SYNOPSIS

Retrieve process start events from the security event log, try and find corresponding process exit and optionally also show start time relative to that user's logon and/or computer boot

.PARAMETER usernames

Only include processes for users which match this regular expression

.PARAMETER processNames

Only include processes which have a match in this comma separated list of regular expressions

.PARAMETER notProcessNames

Exclude processes which have a match in this comma separated list of regular expressions

.PARAMETER eventLog

The path to an event log file containing saved events

.PARAMETER eventClixml

The path to a clixml file previously produced by exporting Get-WinEvent output, e.g. Get-WinEvent -FilterHashtable @{ LogName = 'Security' ; Id = 4688,4689 } | Export-Clixml events.clixml
The events are read from the file and processed offline instead of querying a live or saved event log. Cannot be combined with -eventLog. The machine(s) to report on are taken from the events in the file, so -computers is ignored.

.PARAMETER credential

A credential, e.g. from Get-Credential, passed via -Credential to Get-WinEvent when querying the event logs, locally or on -computers.
For remote -computers it is also used for the file information, running process and CIM queries, which go through one PowerShell
session and one CIM session per computer, created when first needed and closed when finished.

.PARAMETER useSSL

The remote PowerShell and CIM sessions to -computers use WinRM over HTTPS (port 5986). Not used by Get-WinEvent, which uses RPC.

.PARAMETER skipCertificateChecks

With -useSSL, do not check the remote computer's certificate issuer, name or revocation (New-PSSessionOption -SkipCACheck -SkipCNCheck -SkipRevocationCheck)

.PARAMETER noStop

Do not include details of the process end, duration or exit code

.PARAMETER notSigned

Only include executables which are not signed or the certificates are invalid

.PARAMETER start

Only retrieve processes started after this date/time

.PARAMETER end

Only retrieve processes started before this date/time

.PARAMETER last

Show processes started in the preceding period where 's' is seconds, 'm' is minutes, 'h' is hours, 'd' is days, 'w' is weeks and 'y' is years so 12h will retrieve all in the last 12 hours.

.PARAMETER listSessions

Just list the interactive logon sessions found on each computer

.PARAMETER parents

A comma separated list of parent process names to include only children of these in the output. Use =notself= to exclude processes where the child is the same as the specified parent

.PARAMETER notParents

A comma separated list of processes which if the process has a parent of one of these it will be excluded. Use =self= to exclude processes where the child is the same as the specified parent

.PARAMETER elevated

Only include processes which are run elevated

.PARAMETER logonTimes

Include the logon time and the time since logon for the process creation for the logon session this process belongs to

.PARAMETER bootTimes

Include the boot time and the time since boot for the process creation 

.PARAMETER enable

Enable process creation and termination auditing

.PARAMETER disable

Disable process creation and termination auditing

.PARAMETER sinceBoot

Show process launches starting from the boot time

.PARAMETER crashes

Cross reference process exits to crash events in the Application log

.PARAMETER outputFile

Write the results to the specified csv file

.PARAMETER noGridview

Output the results to the pipeline rather than a grid view

.PARAMETER treeView

Render the results to the console as an indented process tree, like the process tree in Process Monitor, with child processes nested under their parent and a timeline column showing a block for when each process started and finished relative to the start and end of the queried time period. Processes are shown in start time ascending order with later children nested under their parent.

.PARAMETER timelineWidth

The width, in characters, of the timeline block column drawn by -treeView. Defaults to 40.

.PARAMETER treeWindow

Show the results in a WPF window like the process tree in Process Monitor - an expandable, indented process tree in the first column with separate, aligned columns for pid, user, start, end, duration and exit code, plus a graphical timeline column showing a coloured bar for when each process ran relative to the start and end of the queried time period. Double click a process to open a dialog listing all of the information held for it, including its command line, with a button to copy it all to the clipboard as JSON. In that dialog, right click the process name or parent process name for Show in Explorer, or right click the parent process name or parent process id to check whether that parent is still running and, if so, show its live details (including the service name if it is a service, its start time, owner and command line); if the parent is no longer running you are offered a search of the event log for its process-exit (4689) event at or after this process's start time, matching the parent pid and exe. Right click the process name for Find process exit in event log, which looks up this process's own termination event (by pid and exe) - useful when it exited outside the time window the script queried; if no exit event is found but a process with the same pid, command line and parent is still running, its live details are shown instead. Right click a process for a menu with Details (the same as double clicking) and Copy as JSON (the same as Ctrl+C) options. A row of per column filter boxes above the tree narrows it to the processes whose columns match the regular expression typed into each box (case-insensitive), keeping the ancestors of matches so the tree stays intact. A box with an invalid regular expression is tinted and ignored. A Dark mode check box switches the window (and any open details dialog) between light and dark; the choice is remembered in the registry. The Save all button writes the whole tree and every detail to a JSON file that can be reloaded later with -loadFile.

.PARAMETER loadFile

Reload a tree previously written by the Save all button in the -treeWindow window and show it again in the same WPF window, reproducing the tree, the parent/child relationships, the timeline bars and the per-process details exactly as they were saved. No event logs are queried and no other collection parameters are needed - the window is built entirely from the file.

.PARAMETER excludeSystem

Do not include processes run by the system account

.PARAMETER duration

Show events logged from the start specified via -start for the specified period where 's' is seconds, 'm' is minutes, 'h' is hours, 'd' is days, 'w' is weeks and 'y' is years so 2m will retrieve events for 2 minutes from the given start time

.PARAMETER systemAccountRetries

The number of times retrieval of system accounts will be attempted

.PARAMETER noFileInfo

Do not include exe file information

.PARAMETER summary

Show a summary by executable including number of executions and file details

.PARAMETER computers

A comma separated list of computers to run query the security event logs of. Firewall must allow Remote Eventlog.

.PARAMETER allTerminations

Search for process termination events up to the current time rather than just in the time window specified by -start and -end

.EXAMPLE

& '.\Get Process Durations.ps1' -last 2d -logon -username billybob -boot

Find all process creations and corresponding terminations for the user billybob in the last 2 days, calculate the start time relative to logon for that user's session and relative to the the boot time and display in a grid view

.EXAMPLE

& '.\Get Process Durations.ps1' -enable

Enable process creation and termination auditing

.EXAMPLE

& '.\Get Process Durations.ps1' -notParents explorer.exe,cmd.exe,powershell.exe,=self= -processNames powershell.exe,cmd.exe,powershell_ise.exe

Show all instances of powershell.exe, cmd.exe and powershell_ise.exe processes where the parent process is not one of those listed and not one of the processes listed via -processNames

.EXAMPLE

& '.\Get Process Durations.ps1' -parents winword.exe,excel.exe,outlook.exe.powerpnt.exe,excel.exe,=notself= -notProcesses conhost.exe

Show all instances of processes, except conhost.exe, where the parent process is one of those listed as long as it is not another instance of the same process.

.EXAMPLE

& '.\Get Process Durations.ps1' -elevated -excludeSystem

Show all processes which were run elevated but not using the system account

.EXAMPLE

& '.\Get Process Durations.ps1' -notsigned -noStop

Show all processes where the executable is not signed but do not include process end, duration or exit codes

.EXAMPLE

& '.\Get Process Durations.ps1' -listSessions

Show all interactive logon sessions from LSASS since last boot

.EXAMPLE

& '.\Get Process Durations.ps1' -summary -start "08:00" -computers xa1,xa2

Find all process creations on computers xa1 and xa2 since 0800 today and produce a grid view summarising per unique executable

.EXAMPLE

& '.\Get Process Durations.ps1' -start "08:00" -duration 10m -treeView

Find all process creations in the 10 minutes from 0800 today and display them in the console as an indented process tree with a timeline block for each process showing when it ran within that 10 minute window

.EXAMPLE

& '.\Get Process Durations.ps1' -start "08:00" -duration 10m -treeWindow

As above but show the results in a Process Monitor style WPF window with an expandable process tree, aligned columns for start, end, duration etc. and a graphical timeline bar per process

.NOTES

Run with no parameters to get a graphical options window where the time range (all / since boot / last x / between two date-times / load a saved JSON file), the output (tree window, console tree, summary or grid), filters and switches can be chosen; the script is then re-run with those options.

Must have process creation and process termination auditing enabled although this script can enable/disable if required

If process command line auditing is enabled then the command line will be included. See https://docs.microsoft.com/en-us/windows-server/identity/ad-ds/manage/component-updates/command-line-process-auditing

Enable/Disable of auditing will not work in non-English locales

When run for multiple computers, the file information is only taken from the first instance of that executable encountered so not compared across computers
#>

## TODO get services info

[CmdletBinding()]

Param
(
    [string]$username ,
    [string[]]$processNames ,
    [string[]]$notProcessNames ,
    [string[]]$pids ,
    [string]$start ,
    [string]$end ,
    [string]$last ,
	[string]$duration ,
    [string]$eventLog ,
    [string]$eventClixml ,
    [string]$logonOf ,
    [int]$beforeSeconds = 30 ,
    [int]$afterSeconds = 120 ,
    [string]$logonAround ,
    [int]$skipLogons = 0 ,
    [switch]$listSessions ,
    [string[]]$parents ,
    [string[]]$notParents ,
    [string[]]$computers = @( $env:COMPUTERNAME ) ,
    [System.Management.Automation.PSCredential]$credential ,
    [switch]$useSSL ,
    [switch]$skipCertificateChecks ,
    [int]$systemAccountRetries = 3 ,
    [switch]$elevated ,
    [switch]$notSigned ,
    [switch]$logonTimes ,
    [switch]$bootTimes ,
    [switch]$sinceBoot ,
    [switch]$crashes ,
    [switch]$noStop ,
    [switch]$enable ,
    [switch]$disable ,
    [switch]$summary ,
    [string]$outputFile ,
    [switch]$nogridview ,
    [switch]$treeView ,
    [switch]$treeWindow ,
    [string]$loadFile ,
    [int]$timelineWidth = 40 ,
    [switch]$noFileInfo ,
    [switch]$excludeSystem ,
    [switch]$allTerminations
)

[string[]]$startPropertiesMap = @(
    'SubjectUserSid' ,    ## 0
    'SubjectUserName' ,   ## 1
    'SubjectDomainName' , ## 2
    'SubjectLogonId' ,    ## 3
    'NewProcessId' ,      ## 4
    'NewProcessName' ,    ## 5
    'TokenElevationType' ,## 6
    'ProcessId' ,         ## 7
    'CommandLine' ,       ## 8
    'TargetUserSid' ,     ## 9
    'TargetUserName' ,    ## 10
    'TargetDomainName' ,  ## 11
    'TargetLogonId' ,     ## 12
    'ParentProcessName'   ## 13
)

Set-Variable -Name 'endSubjectUserSid' -Value 0 -Option ReadOnly -ErrorAction SilentlyContinue
Set-Variable -Name 'endSubjectUserName' -Value 1 -Option ReadOnly -ErrorAction SilentlyContinue
Set-Variable -Name 'endSubjectDomainName' -Value 2 -Option ReadOnly -ErrorAction SilentlyContinue
Set-Variable -Name 'endSubjectLogonId' -Value 3 -Option ReadOnly -ErrorAction SilentlyContinue
Set-Variable -Name 'endStatus' -Value 4 -Option ReadOnly -ErrorAction SilentlyContinue
Set-Variable -Name 'endProcessId' -Value 5 -Option ReadOnly -ErrorAction SilentlyContinue
Set-Variable -Name 'endProcessName' -Value 6 -Option ReadOnly -ErrorAction SilentlyContinue

[hashtable]$auditingGuids = @{
    'Process Creation'    = '{0CCE922C-69AE-11D9-BED3-505054503030}'
    'Process Termination' = '{0CCE922C-69AE-11D9-BED3-505054503030}' }

## https://www.codeproject.com/Articles/18179/Using-the-Local-Security-Authority-to-Enumerate-Us
$LSADefinitions = @'
    [DllImport("secur32.dll", SetLastError = false)]
    public static extern uint LsaFreeReturnBuffer(IntPtr buffer);

    [DllImport("Secur32.dll", SetLastError = false)]
    public static extern uint LsaEnumerateLogonSessions
            (out UInt64 LogonSessionCount, out IntPtr LogonSessionList);

    [DllImport("Secur32.dll", SetLastError = false)]
    public static extern uint LsaGetLogonSessionData(IntPtr luid, 
        out IntPtr ppLogonSessionData);

    [StructLayout(LayoutKind.Sequential)]
    public struct LSA_UNICODE_STRING
    {
        public UInt16 Length;
        public UInt16 MaximumLength;
        public IntPtr buffer;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct LUID
    {
        public UInt32 LowPart;
        public UInt32 HighPart;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct SECURITY_LOGON_SESSION_DATA
    {
        public UInt32 Size;
        public LUID LoginID;
        public LSA_UNICODE_STRING Username;
        public LSA_UNICODE_STRING LoginDomain;
        public LSA_UNICODE_STRING AuthenticationPackage;
        public UInt32 LogonType;
        public UInt32 Session;
        public IntPtr PSiD;
        public UInt64 LoginTime;
        public LSA_UNICODE_STRING LogonServer;
        public LSA_UNICODE_STRING DnsDomainName;
        public LSA_UNICODE_STRING Upn;
    }

    public enum SECURITY_LOGON_TYPE : uint
    {
        Interactive = 2,        //The security principal is logging on 
                                //interactively.
        Network,                //The security principal is logging using a 
                                //network.
        Batch,                  //The logon is for a batch process.
        Service,                //The logon is for a service account.
        Proxy,                  //Not supported.
        Unlock,                 //The logon is an attempt to unlock a workstation.
        NetworkCleartext,       //The logon is a network logon with cleartext 
                                //credentials.
        NewCredentials,         //Allows the caller to clone its current token and
                                //specify new credentials for outbound connections.
        RemoteInteractive,      //A terminal server session that is both remote 
                                //and interactive.
        CachedInteractive,      //Attempt to use the cached credentials without 
                                //going out across the network.
        CachedRemoteInteractive,// Same as RemoteInteractive, except used 
                                // internally for auditing purposes.
        CachedUnlock            // The logon is an attempt to unlock a workstation.
    }
'@

## Taskbar / title-bar icon for the WPF windows: a bubbling test tube (64x64 PNG, base64). One line so it passes cleanly
## into the UI runspaces, where Convert-Base64ToImageSource turns it into the window Icon.
[string]$scriptIconBase64 = 'iVBORw0KGgoAAAANSUhEUgAAAEAAAABACAYAAACqaXHeAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAWUSURBVHhe7VprTBRXFPZn/7XpLD6QFAjRKqEkNbalDyMRUYJ90pAYW23TRlMbdlbCQ6Q8FgFBkF2gs7PrIqA8soCCLIoowUIwNFqrEBEFZEupCf6oCbYpKuVxmjvLbGfvziAbJsvdzX7Jl92ZO/ud75y5985sclasWCb4KJkoimYfKWgWOCrZCYpmUtAYpdKHo3OhmrKplPGGPyNMlZPomB93O/h8z6xepdIH2I6VTBSf+KbSsimUqG+CftZaCH2e/1eVL1Eq3XO/FP1MdNPpf9ZlG6e5Aqj04fbKbgCFktXzyVK0blxBs50Kmp1eGc/Cnu5aiLfUczzQawK/FP38bGBuKJTsNdvssPI+rk0s0B30iWO+pmi2C5n3TTJAQJqBn+rcZ5ihwpY8z221lcKEQUHrrIWL01koWvfdyyrtK3gs4sCtX6VuVJjIumwjbGZO2SUnVoBdzWewAmBUshOosHhMYoCSp2jdM3vj89OaZsFHxc4EJVf0ou9+Kfo51VDd86SxBhs35hm5fcA/sczikLyAxG6G+J1fHW+YC0mvHgvLq6/brjXravrHY64/nt6BjtF4kPrk7McXqp7GttdMbjxmnEHnAg+X30PXIO6v70nclGu67ZdgnLMvgO4ZWmZ4/GUF2uWFJgMPV8xGas2wo6QFcjsGVHxSiK2Wvz4MVddewe8sSr6we3Avf13T0OOYyFLzFNIIzqiyu1b4VCEC6I6gNSo0GZJRA+FF5yGrfSBRWACeyRduHtxS2Fj+bn5D9b7qrlR8/NSth3sjtM3wRmYN+Bz6fykhErkhomc4flcR18Qb/t6QdqYHJYqmNc+MK33fokTRp/B8RJFZH5xe1emXWIYemw56lFJnwmMTA4rWaXHDMvM8cesfh4JmokWML5mvxrFpeCwigW+IFM2enX8DdEhKipSSRY/LGuvx/AuRu7wKOxRAYBxtXtz7ggTR/4bF6BANuYzLpeNyyGVcLh2XQy7jcum4HHIZl0vH5ZDLuFw6LodcxuXScTnkMi6Xjsshl3G5dFwOMeNU7UG1M5TSwWMRCTHjn4/qwBlK6eCxiISY8ZjfGHCGUjp4LCIhZvzTkVJwhlI6eCwiIWb8kwcl4AyldPBYRELM+EfDxeAMpXTwWERCzPiuQS04QykdPBaREDMefV8DzlBKB49FJMSMRw0UgTOU0sFjEQkx4zvvngCcXw6dhG+Gyx3OI0rp4LGIhJjxyDuFIOT+4Up4Mv2UY+roObsxRCkdPBaREDMe0VcAQh6xnLUV4Pgfl+zGEKV08FhEQsz4tt7jgDP79xbIH2uFnX0nHMakdPBYRELM+PitPHCGUjp4LCIhZnzrr8fgRYy9w8AX/Qbuu5QOHotIiBnfcjMXFuK+u0Z4Mj3JMWm4zvMK8P6NHFiICYMmWwFyLC2eV4D3rmfDi5jxoAmyR8yw9RcPXAJhPx8FIWNvM3CgvxL29BnszvOU0sFjEQkx4+/0ZAHP/JGLMPHvpI2VD7ttYzyldPBYRELM+FvX1IC4ve1HUJquwts5tbZxRP9UPQRqNBBcl8ddJ6WDxyISYsbf7FBDgEZjl7QU16pLgIor3SCmg8ciErhx1DqzKplxSHQhok4wvNvEfQsgws9YM2Rd7OEY13gZ/As0sDLB2gghRY8ogK+6GIKbMyHt3jnQjlyGo4PNsLkzE0Kv/gAhremwNkfr8BuPKcBrJQUQ0pHKbXBS2PRTBgRV5Dj81u0LsCazGILbjyyYPI8PunJRX7Cty9ztC4A2tPWNaYtKnoe18dK+9dZtC4B6+15vS3aqAAie8xRQsofWX0pyugAKmt3tlgVArW7YDNiNX7MYoJchtywAAkWzbZxpmn20lNZWW4Olkp1Yis6yAN0xOUwjHSK7w73wwgsvvPDCCy/cGf8Bkgu1O1I+/GIAAAAASUVORK5CYII='

Function Get-FileInfo
{
    Param
    (
        [ref]$started
    )

    [bool]$excluded = $false 

    if( -Not ( $exeProperties = $fileProperties[ $started.Value.NewProcessName ] ) )
    {
        [string]$exePath = $started.Value.NewProcessName   ## plain string for $using: - $started is a [ref] so $using:started arrives remotely as the reference, not the hashtable
        [hashtable]$invokeParam = @{}
        if( $remoteParam.Count -and $exePath )
        {
            $invokeParam = Get-RemoteInvokeParameters -computer $remoteParam[ 'ComputerName' ]   ## reuses the computer's remote session
        }
        if( $invokeParam.Count )
        {
            ## VersionInfo is flattened to a string by remoting serialisation (which has no CompanyName or ProductName in it) so the
            ## version fields used are returned as top level properties and put back into a VersionInfo object here
            if( $result = Invoke-Command @invokeParam -ScriptBlock {
                if( $file = Get-Item -LiteralPath $using:exePath -ErrorAction SilentlyContinue )
                {
                    [pscustomobject]@{
                        FullName        = $file.FullName
                        Length          = $file.Length
                        CreationTime    = $file.CreationTime
                        LastWriteTime   = $file.LastWriteTime
                        CompanyName     = $file.VersionInfo.CompanyName
                        ProductName     = $file.VersionInfo.ProductName
                        FileDescription = $file.VersionInfo.FileDescription
                        FileVersion     = $file.VersionInfo.FileVersion
                        ProductVersion  = $file.VersionInfo.ProductVersion
                    }
                } } )
            {
                ## local copy as properties added to a deserialised object don't seem to persist
                $exeProperties = [pscustomobject]@{
                    FullName      = $result.FullName
                    Length        = $result.Length
                    CreationTime  = $result.CreationTime
                    LastWriteTime = $result.LastWriteTime
                    VersionInfo   = [pscustomobject]@{
                        CompanyName     = $result.CompanyName
                        ProductName     = $result.ProductName
                        FileDescription = $result.FileDescription
                        FileVersion     = $result.FileVersion
                        ProductVersion  = $result.ProductVersion
                    }
                }
            }
        }
        elseif( $started.Value.NewProcessName )
        {
            $exeProperties = Get-ItemProperty -Path $started.Value.NewProcessName -ErrorAction SilentlyContinue
        }
        if( $exeProperties ) 
        {  
            try
            {
                if( $invokeParam.Count )
                {
                    [string]$exeFullName = $exeProperties.FullName
                    $signature = Invoke-Command @invokeParam -ScriptBlock { Get-AuthenticodeSignature -LiteralPath $using:exeFullName -ErrorAction SilentlyContinue }
                }
                else
                {
                    $signature = Get-AuthenticodeSignature -FilePath $exeProperties.FullName -ErrorAction SilentlyContinue
                }
            }
            catch
            {
                $signature = $null
            }
            if( $invokeParam.Count )
            {
                $owner = Invoke-Command @invokeParam -ScriptBlock { Get-Acl -LiteralPath $using:exePath -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Owner }
            }
            else
            {
                $owner = Get-Acl -Path $started.Value.NewProcessName -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Owner
            }
            $extraProperties = Add-Member -PassThru -InputObject $exeProperties -Force -NotePropertyMembers @{
                'Vendor' = $(if( $signature -and $signature.SignerCertificate -and ( $signature.SignerCertificate.Subject -cmatch 'CN=(.*),\s*OU=' -or $signature.SignerCertificate.Subject -cmatch 'CN=(.*),\s*O=' ) ) { $Matches[1].Trim( '"' ) })
                'Signed' = $(if( $signature -and $signature.Status.ToString() -eq 'Valid' ) { 'Yes' } else { 'No' })
                'Occurrences' = ([int]1)
                'Owner' = $owner
            }
            $fileProperties.Add( $started.Value.NewProcessName , $extraProperties )
        }
    }
    else
    {
        $exeProperties.Occurrences += 1
    }

    if( $exeProperties )
    {
        $started.Value += @{
            'Exe Signed' = $exeProperties.Signed
            'Exe Created' = $exeProperties.CreationTime
            'Exe Modified' = $exeProperties.LastWriteTime
            'Exe Company' = $exeProperties.VersionInfo|Select-Object -ExpandProperty CompanyName -ErrorAction SilentlyContinue
            'Exe File Version' = $exeProperties.VersionInfo|Select-Object -ExpandProperty FileVersion -ErrorAction SilentlyContinue
            'Exe Product Version' = $exeProperties.VersionInfo|Select-Object -ExpandProperty ProductVersion -ErrorAction SilentlyContinue
            'Exe Vendor' = $exeProperties.Vendor
            'Exe File Owner' = $exeProperties.Owner }

        if( $notSigned -and $exeProperties.PSObject.Properties[ 'Signed' ] -and $exeProperties.Signed -eq 'Yes' )
        {
            $excluded = $true
        }
    }
    $excluded
}

Function Get-AuditSetting
{
    [CmdletBinding()]
    Param
    (
        [string]$GUID
    )
    [string[]]$fields = ( auditpol.exe /get /subcategory:"$GUID" /r | Select-Object -Skip 1 ) -split ',' ## Don't use ConvertFrom-CSV as makes it harder to get the column we want
    if( $fields -and $fields.Count -ge 6 )
    {
        ## Machine Name,Policy Target,Subcategory,Subcategory GUID,Inclusion Setting,Exclusion Setting
        ## DESKTOP2,System,Process Termination,{0CCE922C-69AE-11D9-BED3-505054503030},No Auditing,
        $fields[5] ## get a blank field at the start
    }
    else
    {
        Write-Warning "Unable to determine audit setting"
    }
}

Function Show-ProcessTree
{
    <#
        Render the process objects to the console as an indented tree, child processes nested under their
        parent (the process whose own pid matches the child's parent pid and which was alive when the child
        started), each with a timeline block showing when it ran relative to the whole queried period.
    #>
    [CmdletBinding()]
    Param
    (
        [Parameter(Mandatory=$true)]
        [AllowEmptyCollection()]
        [array]$Processes ,
        [datetime]$PeriodStart ,
        [datetime]$PeriodEnd ,
        [int]$TimelineWidth = 40
    )

    if( -Not $Processes -or -Not $Processes.Count )
    {
        return
    }

    [double]$totalSeconds = ( $PeriodEnd - $PeriodStart ).TotalSeconds
    if( $totalSeconds -le 0 )
    {
        $totalSeconds = 1
    }

    ## Give every process a stable id so we can key parent -> children without relying on object identity
    [int]$nextId = 0
    ForEach( $proc in $Processes )
    {
        Add-Member -InputObject $proc -MemberType NoteProperty -Name '_TreeId' -Value ($nextId++) -Force
    }

    ## Index processes by their own pid - a pid can be reused in the window so keep a list per pid
    [hashtable]$byPid = @{}
    ForEach( $proc in $Processes )
    {
        if( $null -ne $proc.NewProcessId )
        {
            [int]$ownPid = $proc.NewProcessId
            $list = $byPid[ $ownPid ]
            if( -Not $list )
            {
                $list = [System.Collections.Generic.List[object]]::new()
                $byPid[ $ownPid ] = $list
            }
            $list.Add( $proc )
        }
    }

    ## Work out each process's parent instance and build the child lists
    [hashtable]$childrenOf = @{}
    $roots = [System.Collections.Generic.List[object]]::new()

    ForEach( $proc in $Processes )
    {
        $parent = $null
        if( $null -ne $proc.ProcessId -and $null -ne $proc.Start -and ( $candidates = $byPid[ ([int]$proc.ProcessId) ] ) )
        {
            ForEach( $candidate in $candidates )
            {
                ## parent must have started no later than the child and (if it ended) still have been alive when the child started
                if( $candidate._TreeId -ne $proc._TreeId -and $null -ne $candidate.Start -and $candidate.Start -le $proc.Start -and ( $null -eq $candidate.End -or $candidate.End -ge $proc.Start ) )
                {
                    if( -Not $parent -or $candidate.Start -gt $parent.Start )
                    {
                        $parent = $candidate ## closest preceding instance of that pid
                    }
                }
            }
        }
        if( $parent )
        {
            $kids = $childrenOf[ $parent._TreeId ]
            if( -Not $kids )
            {
                $kids = [System.Collections.Generic.List[object]]::new()
                $childrenOf[ $parent._TreeId ] = $kids
            }
            $kids.Add( $proc )
        }
        else
        {
            $roots.Add( $proc )
        }
    }

    ## Sort helper - by start ascending, processes with no start (termination only) last
    [scriptblock]$startKey = { if( $null -ne $_.Start ) { $_.Start } else { [datetime]::MaxValue } }

    ## Build the timeline block for one process
    Function Get-TimelineBar
    {
        Param( $Process )

        $barStart = $Process.Start
        $barEnd   = if( $null -ne $Process.End ) { $Process.End } else { $PeriodEnd } ## still running / unknown end -> run to end of period
        if( $null -eq $barStart ) ## only an end event was seen
        {
            $barStart = $barEnd
        }

        [int]$startOffset = [math]::Floor( ( ( $barStart - $PeriodStart ).TotalSeconds / $totalSeconds ) * $TimelineWidth )
        [int]$endOffset   = [math]::Ceiling( ( ( $barEnd   - $PeriodStart ).TotalSeconds / $totalSeconds ) * $TimelineWidth )
        $startOffset = [math]::Max( 0 , [math]::Min( $TimelineWidth , $startOffset ) )
        $endOffset   = [math]::Max( 0 , [math]::Min( $TimelineWidth , $endOffset ) )
        if( $endOffset -le $startOffset ) ## always show at least one filled cell
        {
            if( $startOffset -ge $TimelineWidth )
            {
                $startOffset = $TimelineWidth - 1
            }
            $endOffset = $startOffset + 1
        }

        ( [string]([char]0x00B7) * $startOffset ) + ( [string]([char]0x2588) * ( $endOffset - $startOffset ) ) + ( [string]([char]0x00B7) * ( $TimelineWidth - $endOffset ) )
    }

    ## Choose a colour for the bar from the process outcome
    Function Get-BarColour
    {
        Param( $Process )

        if( $Process.PSObject.Properties[ 'Crashed' ] -and $Process.Crashed -eq 'Yes' )
        {
            'Red'
        }
        elseif( $null -eq $Process.Start ) ## only ever saw it exit
        {
            'DarkGray'
        }
        elseif( $null -eq $Process.End ) ## still running / no exit seen
        {
            'Green'
        }
        else
        {
            'Cyan'
        }
    }

    ## Recursively write a node and its children
    Function Write-TreeNode
    {
        Param( $Node , [string]$Prefix , [bool]$IsLast , [bool]$IsRoot )

        [string]$connector = ''
        [string]$childPrefix = ''
        if( $IsRoot )
        {
            $childPrefix = ''
        }
        else
        {
            $connector   = if( $IsLast ) { [char]0x2514 , [char]0x2500 , ' ' -join '' } else { [char]0x251C , [char]0x2500 , ' ' -join '' }
            $childPrefix = $Prefix + $( if( $IsLast ) { '   ' } else { [char]0x2502 , '  ' -join '' } )
        }

        [string]$name = if( $Node.NewProcessName ) { Split-Path -Path $Node.NewProcessName -Leaf } else { '?' }
        [string]$detail = '{0} ({1})' -f $name , $Node.NewProcessId
        if( $Node.PSObject.Properties[ 'SubjectUserName' ] -and $Node.SubjectUserName )
        {
            $detail += '  {0}\{1}' -f $Node.SubjectDomainName , $Node.SubjectUserName
        }
        if( $null -ne $Node.Start )
        {
            $detail += '  start={0}' -f (Get-Date -Date $Node.Start -Format 'HH:mm:ss.fff')
        }
        if( $null -ne $Node.End )
        {
            $detail += '  end={0}' -f (Get-Date -Date $Node.End -Format 'HH:mm:ss.fff')
        }
        if( $null -ne $Node.Duration )
        {
            $detail += '  dur={0}s' -f ([math]::Round( [double]$Node.Duration , 1 ))
        }
        elseif( $null -ne $Node.Start -and $null -eq $Node.End )
        {
            $detail += '  (running)'
        }
        if( $Node.PSObject.Properties[ 'Exit Code' ] -and $null -ne $Node.'Exit Code' )
        {
            $detail += '  exit=0x{0:x}' -f ([int]$Node.'Exit Code')
        }

        Write-Host -NoNewline ( '{0} ' -f (Get-TimelineBar -Process $Node) ) -ForegroundColor (Get-BarColour -Process $Node)
        Write-Host ( '{0}{1}{2}' -f $Prefix , $connector , $detail )

        $kids = $childrenOf[ $Node._TreeId ]
        if( $kids -and $kids.Count )
        {
            [array]$sortedKids = @( $kids | Sort-Object -Property @{ Expression = $startKey } )
            For( [int]$i = 0 ; $i -lt $sortedKids.Count ; $i++ )
            {
                Write-TreeNode -Node $sortedKids[ $i ] -Prefix $childPrefix -IsLast ( $i -eq $sortedKids.Count - 1 ) -IsRoot $false
            }
        }
    }

    ## Header
    [string]$scale = ( [string]([char]0x00B7) * $TimelineWidth )
    Write-Host ''
    Write-Host ( 'Timeline  {0}  ->  {1}' -f (Get-Date -Date $PeriodStart -Format G) , (Get-Date -Date $PeriodEnd -Format G) )
    Write-Host ( '{0}  Process (pid)  user  times' -f $scale )
    Write-Host ( '{0}' -f ( [string]([char]0x2500) * ( $TimelineWidth + 30 ) ) )

    [array]$sortedRoots = @( $roots | Sort-Object -Property @{ Expression = $startKey } )
    ForEach( $root in $sortedRoots )
    {
        Write-TreeNode -Node $root -Prefix '' -IsLast $true -IsRoot $true
    }

    ## Tidy up the helper property we added
    ForEach( $proc in $Processes )
    {
        $proc.PSObject.Properties.Remove( '_TreeId' )
    }
}

Function Get-TimelinePeriod
{
    ## Work out the start and end the timeline is drawn relative to: the queried window if we have it, else the span of the data (extended to now if anything is still running)
    Param
    (
        [array]$Processes ,
        [hashtable]$StartEventFilter
    )

    [array]$allStarts = @( $Processes | Where-Object { $null -ne $_.Start } | Select-Object -ExpandProperty Start | Sort-Object )
    [array]$allEnds   = @( $Processes | Where-Object { $null -ne $_.End   } | Select-Object -ExpandProperty End   | Sort-Object )

    [datetime]$periodStart = if( $StartEventFilter[ 'StartTime' ] ) { $StartEventFilter[ 'StartTime' ] } elseif( $allStarts.Count ) { $allStarts[ 0 ] } elseif( $allEnds.Count ) { $allEnds[ 0 ] } else { Get-Date }

    if( $StartEventFilter[ 'EndTime' ] )
    {
        [datetime]$periodEnd = $StartEventFilter[ 'EndTime' ]
    }
    else
    {
        [datetime]$periodEnd = $periodStart
        if( $allStarts.Count -and $allStarts[ -1 ] -gt $periodEnd ) { $periodEnd = $allStarts[ -1 ] }
        if( $allEnds.Count   -and $allEnds[ -1 ]   -gt $periodEnd ) { $periodEnd = $allEnds[ -1 ] }
        if( $Processes | Where-Object { $null -ne $_.Start -and $null -eq $_.End } | Select-Object -First 1 ) ## something still running -> extend to now
        {
            [datetime]$now = Get-Date
            if( $now -gt $periodEnd ) { $periodEnd = $now }
        }
    }

    [pscustomobject]@{ Start = $periodStart ; End = $periodEnd }
}

## Map a bar colour category (saved as a string so it survives a save/reload) to the actual timeline bar brush
Function Get-BarBrush
{
    Param( [string]$barKind )

    switch( $barKind )
    {
        'crashed'  { [System.Windows.Media.Brushes]::Firebrick }
        'exitonly' { [System.Windows.Media.Brushes]::Gray }
        'running'  { [System.Windows.Media.Brushes]::ForestGreen }
        default    { [System.Windows.Media.Brushes]::SteelBlue }
    }
}

## Rebuild the WPF tree nodes from a previously saved tree (see the Save all button). Mirrors the shape New-TreeNode
## produces so the saved window - relationships, bars and the per-process details - is reproduced exactly on reload.
Function Build-SavedTreeNodes
{
    Param( $savedNodes , [int]$Level = 0 )

    [array]$result = @( ForEach( $saved in @( $savedNodes ) )
    {
        $childNodes = [System.Collections.Generic.List[object]]::new()
        if( $saved.PSObject.Properties[ 'Children' ] -and $saved.Children )
        {
            ForEach( $child in @( Build-SavedTreeNodes -savedNodes $saved.Children -Level ( $Level + 1 ) ) )
            {
                $childNodes.Add( $child )
            }
        }

        ## the details rows are stored verbatim; rebuild them as Property/Value objects the details grid binds to
        [array]$details = @( ForEach( $row in @( $saved.Details ) )
        {
            [pscustomobject]@{ Property = [string]$row.Property ; Value = [string]$row.Value }
        } )

        [pscustomobject]@{
            Name         = [string]$saved.Name
            Pid          = [string]$saved.Pid
            User         = [string]$saved.User
            StartText    = [string]$saved.StartText
            EndText      = [string]$saved.EndText
            DurationText = [string]$saved.DurationText
            ExitText     = [string]$saved.ExitText
            Indent       = [System.Windows.Thickness]::new( $Level * 16 , 0 , 0 , 0 )
            LeftFrac     = [double]$saved.LeftFrac
            RightFrac    = [double]$saved.RightFrac
            BarBrush     = Get-BarBrush -barKind ([string]$saved.BarKind)
            BarKind      = [string]$saved.BarKind
            BarTip       = [string]$saved.BarTip
            ExpanderVis  = if( $childNodes.Count ) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Hidden }
            Details      = $details
            Children     = $childNodes
        }
    } )
    $result   ## emit unrolled; every caller wraps the result in @( ) and iterates it
}

## Theme shared by the tree window and the options window, which each run in their own STA runspace so are passed these.
## Control styles for both windows. They colour themselves entirely from DynamicResource brushes (WinBg, Fg,
## PanelBg, etc.) that Set-WindowTheme supplies from code, so flipping the theme at runtime recolours everything live.
## Kept free of $ and backticks so it can be dropped verbatim into the (double-quoted) window XAML here-strings.
[string]$themeXaml = @'
<Style TargetType="{x:Type TextBox}">
  <Setter Property="Background" Value="{DynamicResource TextBoxBg}"/>
  <Setter Property="Foreground" Value="{DynamicResource Fg}"/>
  <Setter Property="CaretBrush" Value="{DynamicResource Fg}"/>
  <Setter Property="BorderBrush" Value="{DynamicResource PanelBorder}"/>
  <Setter Property="Padding" Value="2,1,2,1"/>
</Style>
<Style TargetType="{x:Type PasswordBox}">
  <Setter Property="Background" Value="{DynamicResource TextBoxBg}"/>
  <Setter Property="Foreground" Value="{DynamicResource Fg}"/>
  <Setter Property="CaretBrush" Value="{DynamicResource Fg}"/>
  <Setter Property="BorderBrush" Value="{DynamicResource PanelBorder}"/>
  <Setter Property="Padding" Value="2,1,2,1"/>
</Style>
<Style TargetType="{x:Type Button}">
  <Setter Property="Foreground" Value="{DynamicResource Fg}"/>
  <Setter Property="Background" Value="{DynamicResource ButtonBg}"/>
  <Setter Property="BorderBrush" Value="{DynamicResource PanelBorder}"/>
  <Setter Property="BorderThickness" Value="1"/>
  <Setter Property="Template">
    <Setter.Value>
      <ControlTemplate TargetType="{x:Type Button}">
        <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="2" SnapsToDevicePixels="True">
          <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" Margin="{TemplateBinding Padding}"/>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True">
            <Setter TargetName="Bd" Property="Background" Value="{DynamicResource ButtonHoverBg}"/>
          </Trigger>
          <Trigger Property="IsPressed" Value="True">
            <Setter TargetName="Bd" Property="Background" Value="{DynamicResource SelBg}"/>
          </Trigger>
          <Trigger Property="IsEnabled" Value="False">
            <Setter Property="Opacity" Value="0.5"/>
          </Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate>
    </Setter.Value>
  </Setter>
</Style>
<Style TargetType="{x:Type CheckBox}">
  <Setter Property="Foreground" Value="{DynamicResource Fg}"/>
</Style>
<Style TargetType="{x:Type DataGridColumnHeader}">
  <Setter Property="Background" Value="{DynamicResource PanelBg}"/>
  <Setter Property="Foreground" Value="{DynamicResource Fg}"/>
  <Setter Property="BorderBrush" Value="{DynamicResource PanelBorder}"/>
  <Setter Property="BorderThickness" Value="0,0,1,1"/>
  <Setter Property="Padding" Value="6,3,6,3"/>
  <Setter Property="FontWeight" Value="Bold"/>
</Style>
<Style TargetType="{x:Type DataGridCell}">
  <Setter Property="Background" Value="Transparent"/>
  <Setter Property="Foreground" Value="{DynamicResource Fg}"/>
  <Setter Property="BorderBrush" Value="Transparent"/>
  <Setter Property="Template">
    <Setter.Value>
      <ControlTemplate TargetType="{x:Type DataGridCell}">
        <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" Padding="4,2,4,2">
          <ContentPresenter VerticalAlignment="Center"/>
        </Border>
      </ControlTemplate>
    </Setter.Value>
  </Setter>
  <Style.Triggers>
    <Trigger Property="IsSelected" Value="True">
      <Setter Property="Background" Value="{DynamicResource SelBg}"/>
      <Setter Property="Foreground" Value="{DynamicResource SelFg}"/>
    </Trigger>
  </Style.Triggers>
</Style>
'@

## Dark mode preference, persisted in HKCU, and Set-WindowTheme which supplies the theme brushes. Dot sourced in each
## window's runspace so both windows use the same colours and registry value
[string]$themeCode = @'
## The dark mode choice is remembered between runs under HKCU so the window opens in the last-used theme
$script:darkModeRegPath = 'HKCU:\Software\guyleech\process durations'
function Get-DarkModePreference
{
    try
    {
        $value = Get-ItemProperty -Path $script:darkModeRegPath -Name 'DarkMode' -ErrorAction Stop
        [bool][int]$value.DarkMode
    }
    catch { $false }
}
function Set-DarkModePreference( [bool]$dark )
{
    try
    {
        if( -not ( Test-Path -Path $script:darkModeRegPath ) )
        {
            $null = New-Item -Path $script:darkModeRegPath -Force
        }
        Set-ItemProperty -Path $script:darkModeRegPath -Name 'DarkMode' -Value ([int][bool]$dark) -Type DWord
    }
    catch {}
}

## Current theme for the window and any details dialogs it opens. The windows reference their colours via DynamicResource
## keys (WinBg, Fg, ...) and this function supplies the actual brushes from code, so toggling the theme recolours live.
$script:darkMode = Get-DarkModePreference
function Set-WindowTheme( $win , [bool]$dark )
{
    $colours = if( $dark )
    {
        @{ WinBg = '#1E1E1E' ; PanelBg = '#2D2D30' ; FilterBg = '#252526' ; Fg = '#E6E6E6' ; PanelBorder = '#3F3F46' ;
           SelBg = '#094771' ; SelFg = '#FFFFFF' ; TrackBg = '#3A3A3D' ; ArrowFill = '#CCCCCC' ; TextBoxBg = '#333337' ;
           GridLine = '#3F3F46' ; AltRowBg = '#262628' ; ButtonBg = '#3A3A3D' ; ButtonHoverBg = '#4A4A4F' ; InvalidBg = '#5A1D1D' }
    }
    else
    {
        @{ WinBg = '#FFFFFF' ; PanelBg = '#F0F0F0' ; FilterBg = '#FAFAFA' ; Fg = '#000000' ; PanelBorder = '#CCCCCC' ;
           SelBg = '#CCE8FF' ; SelFg = '#000000' ; TrackBg = '#EEEEEE' ; ArrowFill = '#555555' ; TextBoxBg = '#FFFFFF' ;
           GridLine = '#DDDDDD' ; AltRowBg = '#F7F7F7' ; ButtonBg = '#F5F5F5' ; ButtonHoverBg = '#E5F1FB' ; InvalidBg = '#FFE4E1' }
    }
    ForEach( $key in $colours.Keys )
    {
        $brush = [System.Windows.Media.SolidColorBrush]::new( [System.Windows.Media.ColorConverter]::ConvertFromString( $colours[ $key ] ) )
        $brush.Freeze()
        $win.Resources[ $key ] = $brush
    }
}
'@

Function Show-ProcessTreeWindow
{
    <#
        Show the process objects in a WPF window like the Process Monitor process tree: an expandable, indented
        tree in the first column, aligned columns for pid / user / start / end / duration / exit, and a graphical
        timeline bar per process showing when it ran relative to the whole queried period.
    #>
    [CmdletBinding()]
    Param
    (
        [Parameter(Mandatory=$true)]
        [AllowEmptyCollection()]
        [array]$Processes ,
        [datetime]$PeriodStart ,
        [datetime]$PeriodEnd ,
        [int]$TimelineWidth = 320 ,
        [string]$Title = 'Process Tree' ,
        ## when reloading a saved file these two are supplied so the exact saved tree / header are shown instead of being rebuilt from $Processes
        [array]$PrebuiltRootNodes ,
        [string]$HeaderOverride
    )

    [bool]$fromSaved = ( $null -ne $PrebuiltRootNodes -and @( $PrebuiltRootNodes ).Count -gt 0 )

    if( -Not $fromSaved -and ( -Not $Processes -or -Not $Processes.Count ) )
    {
        Write-Warning 'No processes to show'
        return
    }

    try
    {
        Add-Type -AssemblyName PresentationFramework , PresentationCore , WindowsBase -ErrorAction Stop
    }
    catch
    {
        Write-Warning "Unable to load WPF - $_. Use -treeView for the console tree instead"
        return
    }

    [double]$totalSeconds = ( $PeriodEnd - $PeriodStart ).TotalSeconds
    if( $totalSeconds -le 0 )
    {
        $totalSeconds = 1
    }

    if( -not $fromSaved )
    {
    ## stable id per process so we can key parent -> children
    [int]$nextId = 0
    ForEach( $proc in $Processes )
    {
        Add-Member -InputObject $proc -MemberType NoteProperty -Name '_TreeId' -Value ($nextId++) -Force
    }

    ## index by own pid (reused pids kept as a list)
    [hashtable]$byPid = @{}
    ForEach( $proc in $Processes )
    {
        if( $null -ne $proc.NewProcessId )
        {
            [int]$ownPid = $proc.NewProcessId
            $list = $byPid[ $ownPid ]
            if( -Not $list )
            {
                $list = [System.Collections.Generic.List[object]]::new()
                $byPid[ $ownPid ] = $list
            }
            $list.Add( $proc )
        }
    }

    [hashtable]$childrenOf = @{}
    $roots = [System.Collections.Generic.List[object]]::new()
    ForEach( $proc in $Processes )
    {
        $parent = $null
        if( $null -ne $proc.ProcessId -and $null -ne $proc.Start -and ( $candidates = $byPid[ ([int]$proc.ProcessId) ] ) )
        {
            ForEach( $candidate in $candidates )
            {
                if( $candidate._TreeId -ne $proc._TreeId -and $null -ne $candidate.Start -and $candidate.Start -le $proc.Start -and ( $null -eq $candidate.End -or $candidate.End -ge $proc.Start ) )
                {
                    if( -Not $parent -or $candidate.Start -gt $parent.Start )
                    {
                        $parent = $candidate
                    }
                }
            }
        }
        if( $parent )
        {
            $kids = $childrenOf[ $parent._TreeId ]
            if( -Not $kids )
            {
                $kids = [System.Collections.Generic.List[object]]::new()
                $childrenOf[ $parent._TreeId ] = $kids
            }
            $kids.Add( $proc )
        }
        else
        {
            $roots.Add( $proc )
        }
    }

    [scriptblock]$startKey = { if( $null -ne $_.Start ) { $_.Start } else { [datetime]::MaxValue } }

    ## recursively build the view-model nodes WPF binds to
    Function New-TreeNode
    {
        Param( $Process , [int]$Level )

        $barStart = $Process.Start
        $barEnd   = if( $null -ne $Process.End ) { $Process.End } else { $PeriodEnd }
        if( $null -eq $barStart ) { $barStart = $barEnd }

        [double]$leftFrac  = ( ( $barStart - $PeriodStart ).TotalSeconds / $totalSeconds )
        [double]$rightFrac = ( ( $barEnd   - $PeriodStart ).TotalSeconds / $totalSeconds )
        $leftFrac  = [math]::Max( 0.0 , [math]::Min( 1.0 , $leftFrac ) )
        $rightFrac = [math]::Max( 0.0 , [math]::Min( 1.0 , $rightFrac ) )
        if( $rightFrac -lt $leftFrac ) { $rightFrac = $leftFrac }
        ## $leftFrac / $rightFrac (0..1 of the period) drive the bar; a converter turns them + the live cell width
        ## into a pixel offset and width in XAML, so the bar resizes with the window.

        ## BarKind names the colour category so it can be saved and mapped back to the same brush on reload
        [string]$barKind =
            if( $Process.PSObject.Properties[ 'Crashed' ] -and $Process.Crashed -eq 'Yes' ) { 'crashed' }
            elseif( $null -eq $Process.Start ) { 'exitonly' }
            elseif( $null -eq $Process.End )   { 'running' }
            else                               { 'exited' }
        $brush = Get-BarBrush -barKind $barKind

        $childNodes = [System.Collections.Generic.List[object]]::new()
        $kids = $childrenOf[ $Process._TreeId ]
        if( $kids -and $kids.Count )
        {
            ForEach( $kid in @( $kids | Sort-Object -Property @{ Expression = $startKey } ) )
            {
                $childNodes.Add( ( New-TreeNode -Process $kid -Level ( $Level + 1 ) ) )
            }
        }

        [string]$name = if( $Process.NewProcessName ) { Split-Path -Path $Process.NewProcessName -Leaf } else { '?' }
        [string]$user = if( $Process.PSObject.Properties[ 'SubjectUserName' ] -and $Process.SubjectUserName ) { '{0}\{1}' -f $Process.SubjectDomainName , $Process.SubjectUserName } else { '' }

        ## every property of the underlying process, as name/value rows, for the double-click details dialog (includes CommandLine)
        [array]$details = @( $Process.PSObject.Properties | Where-Object { $_.Name -ne '_TreeId' } | Sort-Object -Property Name | ForEach-Object {
            [pscustomobject]@{ Property = $(if( $_.Name -eq 'Duration' ) { 'Duration (s)' } else { $_.Name }) ; Value = $(
                if( $null -eq $_.Value ) { '' }
                elseif( $_.Value -is [datetime] )   ## [string] on a date uses the invariant (US) culture so format in the current locale, with milliseconds when there are any
                {
                    ( Get-Date -Date $_.Value -Format G ) + $(if( $_.Value.Millisecond ) { $_.Value.ToString( '.fff' ) })
                }
                else { [string]$_.Value } ) }
        } )

        [pscustomobject]@{
            Name         = $name
            Pid          = [string]$Process.NewProcessId
            User         = $user
            StartText    = if( $null -ne $Process.Start ) { Get-Date -Date $Process.Start -Format 'HH:mm:ss.fff' } else { '' }
            EndText      = if( $null -ne $Process.End )   { Get-Date -Date $Process.End   -Format 'HH:mm:ss.fff' } else { if( $null -ne $Process.Start ) { '(running)' } else { '' } }
            DurationText = if( $null -ne $Process.Duration ) { '{0} s' -f [math]::Round( [double]$Process.Duration , 1 ) } else { '' }
            ExitText     = if( $Process.PSObject.Properties[ 'Exit Code' ] -and $null -ne $Process.'Exit Code' ) { '0x{0:x}' -f ([int]$Process.'Exit Code') } else { '' }
            Indent       = [System.Windows.Thickness]::new( $Level * 16 , 0 , 0 , 0 )
            LeftFrac     = [double]$leftFrac
            RightFrac    = [double]$rightFrac
            BarBrush     = $brush
            BarKind      = $barKind
            BarTip       = ( '{0} -> {1}{2}' -f $(if( $null -ne $Process.Start ){ Get-Date -Date $Process.Start -Format G } else { '?' }) , $(if( $null -ne $Process.End ){ Get-Date -Date $Process.End -Format G } else { 'running' }) , $(if( $null -ne $Process.Duration ){ '  ({0}s)' -f [math]::Round([double]$Process.Duration,1) } else { '' }) )
            ExpanderVis  = if( $childNodes.Count ) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Hidden }
            Details      = $details
            Children     = $childNodes
        }
    }

    [array]$rootNodes = @( $roots | Sort-Object -Property @{ Expression = $startKey } | ForEach-Object { New-TreeNode -Process $_ -Level 0 } )

    ## tidy up the helper property
    ForEach( $proc in $Processes )
    {
        $proc.PSObject.Properties.Remove( '_TreeId' )
    }
    }
    else
    {
        [array]$rootNodes = @( $PrebuiltRootNodes )   ## reloaded from a saved file
    }

    ## Converter that turns (cell width, leftFrac, rightFrac) into the timeline bar's pixel width / left margin, so
    ## the bar is recomputed from the live cell width every time the window (and therefore the cell) is resized.
    if( -not ( [System.Management.Automation.PSTypeName]'ProcTree.BarConverter' ).Type )
    {
        Add-Type -ReferencedAssemblies PresentationFramework , PresentationCore , WindowsBase , System.Xaml -TypeDefinition @'
using System;
using System.Globalization;
using System.Windows;
using System.Windows.Data;
namespace ProcTree {
  public class BarConverter : IMultiValueConverter {
    public object Convert(object[] v, Type targetType, object parameter, CultureInfo c) {
      bool wantWidth = (parameter as string) == "width";
      if (v == null || v.Length < 3 || !(v[0] is double)) return wantWidth ? (object)0.0 : (object)new Thickness(0);
      double w = (double)v[0];
      double lf = v[1] == null ? 0 : System.Convert.ToDouble(v[1]);
      double rf = v[2] == null ? 0 : System.Convert.ToDouble(v[2]);
      if (double.IsNaN(w) || w <= 0) w = 0;
      if (rf < lf) rf = lf;
      double width = Math.Max(2.0, (rf - lf) * w);
      double left = Math.Max(0.0, lf * w);
      if (left + width > w) left = Math.Max(0.0, w - width);
      return wantWidth ? (object)width : (object)new Thickness(left, 0, 0, 0);
    }
    public object[] ConvertBack(object v, Type[] t, object p, CultureInfo c) { throw new NotSupportedException(); }
  }
}
'@
    }
    [string]$convAsm = ( [ProcTree.BarConverter].Assembly.GetName().Name )

    [int]$wProc = 300 ; [int]$wPid = 55 ; [int]$wUser = 150 ; [int]$wStart = 110 ; [int]$wEnd = 110 ; [int]$wDur = 80 ; [int]$wExit = 70 ; [int]$tlMin = 140
    [int]$fixedWidth  = $wProc + $wPid + $wUser + $wStart + $wEnd + $wDur + $wExit
    [int]$windowWidth = $fixedWidth + $TimelineWidth + 60   ## initial size; the timeline column is the only one that grows
    [int]$windowMin   = $fixedWidth + $tlMin + 60           ## below this the timeline stops shrinking
    [string]$headerText = if( $fromSaved -and -not [string]::IsNullOrEmpty( $HeaderOverride ) ) { $HeaderOverride }
        else { 'Timeline  {0}  ->  {1}      ({2} process starts)      bars: green = running, blue = exited, red = crashed, grey = exit only' -f (Get-Date -Date $PeriodStart -Format G) , (Get-Date -Date $PeriodEnd -Format G) , $Processes.Count }

    ## Fixed columns for everything except the timeline, which is a star column so it (and the bars in it) grow and shrink with the window.
    [string]$columnDefs = @"
        <ColumnDefinition Width="$wProc"/>
        <ColumnDefinition Width="$wPid"/>
        <ColumnDefinition Width="$wUser"/>
        <ColumnDefinition Width="$wStart"/>
        <ColumnDefinition Width="$wEnd"/>
        <ColumnDefinition Width="$wDur"/>
        <ColumnDefinition Width="$wExit"/>
        <ColumnDefinition Width="*" MinWidth="$tlMin"/>
"@

    [string]$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        xmlns:conv="clr-namespace:ProcTree;assembly=$convAsm"
        Title="$Title" Height="720" Width="$windowWidth" MinWidth="$windowMin" MinHeight="300" WindowStartupLocation="CenterScreen"
        Background="{DynamicResource WinBg}" TextElement.Foreground="{DynamicResource Fg}">
  <Window.Resources>
    <conv:BarConverter x:Key="BarConverter"/>
$themeXaml
  </Window.Resources>
  <DockPanel>
    <TextBlock x:Name="Header" DockPanel.Dock="Top" Margin="8,8,8,4" FontWeight="Bold" TextWrapping="Wrap"/>
    <Border DockPanel.Dock="Top" Background="{DynamicResource PanelBg}" BorderBrush="{DynamicResource PanelBorder}" BorderThickness="0,1,0,1" Margin="8,0,8,0">
      <!-- the right padding reserves space for the tree's always-on vertical scrollbar so header columns line up with the rows -->
      <Grid Margin="5,3,20,3">
        <Grid.ColumnDefinitions>
$columnDefs
        </Grid.ColumnDefinitions>
        <TextBlock Grid.Column="0" Text="Process" FontWeight="Bold"/>
        <TextBlock Grid.Column="1" Text="PID" FontWeight="Bold"/>
        <TextBlock Grid.Column="2" Text="User" FontWeight="Bold"/>
        <TextBlock Grid.Column="3" Text="Start" FontWeight="Bold"/>
        <TextBlock Grid.Column="4" Text="End" FontWeight="Bold"/>
        <TextBlock Grid.Column="5" Text="Duration" FontWeight="Bold"/>
        <TextBlock Grid.Column="6" Text="Exit" FontWeight="Bold"/>
        <TextBlock Grid.Column="7" Text="Timeline" FontWeight="Bold"/>
      </Grid>
    </Border>
    <!-- per column filter row: type a regex in a box to keep only processes whose column matches it (ancestors of matches are kept so the tree stays intact) -->
    <Border DockPanel.Dock="Top" Background="{DynamicResource FilterBg}" BorderBrush="{DynamicResource PanelBorder}" BorderThickness="0,0,0,1" Margin="8,0,8,0">
      <Grid Margin="5,3,20,4">
        <Grid.ColumnDefinitions>
$columnDefs
        </Grid.ColumnDefinitions>
        <TextBox Grid.Column="0" x:Name="Filter0" Margin="0,0,4,0" ToolTip="Filter by process name (regex, case-insensitive)"/>
        <TextBox Grid.Column="1" x:Name="Filter1" Margin="0,0,4,0" ToolTip="Filter by PID (regex, case-insensitive)"/>
        <TextBox Grid.Column="2" x:Name="Filter2" Margin="0,0,4,0" ToolTip="Filter by user (regex, case-insensitive)"/>
        <TextBox Grid.Column="3" x:Name="Filter3" Margin="0,0,4,0" ToolTip="Filter by start (regex, case-insensitive)"/>
        <TextBox Grid.Column="4" x:Name="Filter4" Margin="0,0,4,0" ToolTip="Filter by end (regex, case-insensitive)"/>
        <TextBox Grid.Column="5" x:Name="Filter5" Margin="0,0,4,0" ToolTip="Filter by duration (regex, case-insensitive)"/>
        <TextBox Grid.Column="6" x:Name="Filter6" Margin="0,0,4,0" ToolTip="Filter by exit code (regex, case-insensitive)"/>
        <Button  Grid.Column="7" x:Name="ClearFilter" Content="Clear filters" Padding="8,0" HorizontalAlignment="Left" ToolTip="Clear all column filters"/>
      </Grid>
    </Border>
    <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" HorizontalAlignment="Right" Margin="8,4,8,8">
      <CheckBox x:Name="DarkToggle" Content="Dark mode" VerticalAlignment="Center" Margin="0,0,16,0"/>
      <Button x:Name="SaveAllButton" Padding="12,3" Margin="0,0,8,0" Content="Save all..." ToolTip="Save the whole tree and all details to a file that can be reloaded with -loadFile"/>
      <Button x:Name="CopyJsonButton" Padding="16,3" Content="Copy selected as JSON"/>
      <Button x:Name="CoffeeButton" Cursor="Hand" ToolTip="Buy me a coffee!" Height="30" Margin="12,0,0,0" Padding="4,2">
        <Viewbox Stretch="Uniform">
          <Image x:Name="CoffeeImage" Stretch="Fill"/>
        </Viewbox>
      </Button>
    </StackPanel>
    <TreeView x:Name="Tree" Margin="8,2,8,8" Background="{DynamicResource WinBg}" Foreground="{DynamicResource Fg}" BorderBrush="{DynamicResource PanelBorder}" BorderThickness="1"
              ScrollViewer.HorizontalScrollBarVisibility="Disabled" ScrollViewer.VerticalScrollBarVisibility="Visible" FontFamily="Consolas">
      <TreeView.Resources>
        <Style x:Key="ExpanderToggle" TargetType="{x:Type ToggleButton}">
          <Setter Property="Focusable" Value="False"/>
          <Setter Property="Width" Value="16"/>
          <Setter Property="Height" Value="16"/>
          <Setter Property="Template">
            <Setter.Value>
              <ControlTemplate TargetType="{x:Type ToggleButton}">
                <Border Background="Transparent" Width="16" Height="16">
                  <Path x:Name="Arrow" Fill="{DynamicResource ArrowFill}" HorizontalAlignment="Center" VerticalAlignment="Center" Data="M 0 0 L 4 4 L 0 8 Z"/>
                </Border>
                <ControlTemplate.Triggers>
                  <Trigger Property="IsChecked" Value="True">
                    <Setter TargetName="Arrow" Property="Data" Value="M 0 0 L 8 0 L 4 4 Z"/>
                  </Trigger>
                </ControlTemplate.Triggers>
              </ControlTemplate>
            </Setter.Value>
          </Setter>
        </Style>
      </TreeView.Resources>
      <TreeView.ItemContainerStyle>
        <Style TargetType="{x:Type TreeViewItem}">
          <Setter Property="IsExpanded" Value="True"/>
          <Setter Property="HorizontalContentAlignment" Value="Stretch"/>
          <Setter Property="Template">
            <Setter.Value>
              <ControlTemplate TargetType="{x:Type TreeViewItem}">
                <StackPanel>
                  <Border x:Name="Bd" Background="Transparent" Padding="0,1,0,1">
                    <ContentPresenter ContentSource="Header" HorizontalAlignment="Stretch"/>
                  </Border>
                  <ItemsPresenter x:Name="ItemsHost"/>
                </StackPanel>
                <ControlTemplate.Triggers>
                  <Trigger Property="IsExpanded" Value="False">
                    <Setter TargetName="ItemsHost" Property="Visibility" Value="Collapsed"/>
                  </Trigger>
                  <Trigger Property="IsSelected" Value="True">
                    <Setter TargetName="Bd" Property="Background" Value="{DynamicResource SelBg}"/>
                  </Trigger>
                </ControlTemplate.Triggers>
              </ControlTemplate>
            </Setter.Value>
          </Setter>
        </Style>
      </TreeView.ItemContainerStyle>
      <TreeView.ItemTemplate>
        <HierarchicalDataTemplate ItemsSource="{Binding Children}">
          <!-- set the row text colour here (not relying on inheritance, which the generated TreeViewItem blocks) so rows stay readable in dark mode, matching the details grid -->
          <Grid TextElement.Foreground="{DynamicResource Fg}">
            <Grid.ColumnDefinitions>
$columnDefs
            </Grid.ColumnDefinitions>
            <Grid Grid.Column="0" ClipToBounds="True">
              <StackPanel Orientation="Horizontal" Margin="{Binding Indent}">
                <ToggleButton Style="{StaticResource ExpanderToggle}" Visibility="{Binding ExpanderVis}"
                              IsChecked="{Binding IsExpanded, RelativeSource={RelativeSource AncestorType={x:Type TreeViewItem}}, Mode=TwoWay}"/>
                <TextBlock Text="{Binding Name}" TextTrimming="CharacterEllipsis" VerticalAlignment="Center" Margin="3,0,0,0"/>
              </StackPanel>
            </Grid>
            <TextBlock Grid.Column="1" Text="{Binding Pid}" VerticalAlignment="Center"/>
            <TextBlock Grid.Column="2" Text="{Binding User}" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/>
            <TextBlock Grid.Column="3" Text="{Binding StartText}" VerticalAlignment="Center"/>
            <TextBlock Grid.Column="4" Text="{Binding EndText}" VerticalAlignment="Center"/>
            <TextBlock Grid.Column="5" Text="{Binding DurationText}" VerticalAlignment="Center"/>
            <TextBlock Grid.Column="6" Text="{Binding ExitText}" VerticalAlignment="Center"/>
            <!-- timeline cell: a full-width track with the bar sized/positioned from the live cell width, so it resizes with the window -->
            <Grid x:Name="TlCell" Grid.Column="7" Margin="2,0,2,0">
              <Border Background="{DynamicResource TrackBg}" Height="13" HorizontalAlignment="Stretch" VerticalAlignment="Center"/>
              <Border HorizontalAlignment="Left" VerticalAlignment="Center" Height="13" CornerRadius="1"
                      Background="{Binding BarBrush}" ToolTip="{Binding BarTip}">
                <Border.Width>
                  <MultiBinding Converter="{StaticResource BarConverter}" ConverterParameter="width">
                    <Binding Path="ActualWidth" ElementName="TlCell"/>
                    <Binding Path="LeftFrac"/>
                    <Binding Path="RightFrac"/>
                  </MultiBinding>
                </Border.Width>
                <Border.Margin>
                  <MultiBinding Converter="{StaticResource BarConverter}" ConverterParameter="margin">
                    <Binding Path="ActualWidth" ElementName="TlCell"/>
                    <Binding Path="LeftFrac"/>
                    <Binding Path="RightFrac"/>
                  </MultiBinding>
                </Border.Margin>
              </Border>
            </Grid>
          </Grid>
        </HierarchicalDataTemplate>
      </TreeView.ItemTemplate>
    </TreeView>
  </DockPanel>
</Window>
"@

    ## Show on a dedicated STA runspace so it works whatever apartment the script was started in (a plain .NET
    ## thread has no PowerShell runspace, so the scriptblock is run via a PowerShell instance on an STA runspace).
    [string]$uiScript = @'
param( $xaml , $headerText , $rootNodes , $themeXaml , $iconBase64 , $themeCode )
Add-Type -AssemblyName PresentationFramework , PresentationCore , WindowsBase , System.Xaml
. ([scriptblock]::Create( $themeCode ))   ## dark mode preference and Set-WindowTheme, shared with the options window

## Buy Me A Coffee icon (base64 JPEG) and a helper to turn it into a frozen image source for the WPF button
[string]$buyMeACoffee = '/9j/4AAQSkZJRgABAQEAYABgAAD/2wBDAAMCAgMCAgMDAwMEAwMEBQgFBQQEBQoHBwYIDAoMDAsKCwsNDhIQDQ4RDgsLEBYQERMUFRUVDA8XGBYUGBIUFRT/2wBDAQMEBAUEBQkFBQkUDQsNFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBT/wAARCAAcAIADASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAECAxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq8vP09fb3+Pn6/9oADAMBAAIRAxEAPwD6F+IPxB1rxJ4nvpJL6eGCKZ44beOQqqKGIHA7+prmH1/UI1LPqNyqgZJadgAPfmn67/yG9Q/6+JP/AEI1m38FveaZcW08BnSVGR0BxvUggjOR1HFfz9Vr1a1eUpzd2+/mf1Dh8NQoYaMadNWS7eRnad8U5taikn02/N5apLJCJz4g0+3DMjFWwk12j4yDyVAPUZHNbHgfxbf/ABB1O603Rb+4utUtZXins4r5JnjKjJJaKRkIwRhgxBz1rj/hJ+zzpOt/DPw1qFx8DfF2sSXVjFMNQt9XtlS4VhlXAOoqRlSONowe1Q+E/BUXw4+L3i5bHwrq/ge6jtLIwW1/erNIsLiXJDR3EwBLq2Ru6bPWvdr0IQhLmw9WCj9puNnrbSze+60PgMtzjEY3GfV/3bveys9P8z0KTWdUidka+u1dTgqZnBB/Om/27qX/AEELr/v+3+Ndv8MNKgu9D8RXk1npl5PGbdIW1ZwsSEudx3E+g6DrVzxL8K/tniOI6c0FnZXt1HbwBMtG2Yg8kiHPKDmvPjgMTUoRr05N36dd2v0Pq55ngqOJlhq0FHl62Vnon69fwZ55/bmpf9BC6/7/ADf40f25qX/QQuv+/wA3+NdCvw3vZtVsLCK5haS6szfF2BCxRckFjg9QAfxqHwZ4IHi2DUriTUodNtdORZZ5ZULYQkjIA6njp71zLC4xzVOzu79eyu+p3PGZcqbq3VlZvTu7Lp1Zif25qX/QQuv+/wA3+NH9u6l/0ELr/v8At/jXZ698Ip9HhIi1W2vrsTwxmCJGGEmZhC+7pltv3e3rWX4z8AyeF9XsNPtrr+0ZbtF2bYjGd5YrtwexI4Pcc1dTB42inKadlbr3+ZnRzDLa8lGm0279LbavddvvMD+3NS/6CF1/3+b/ABo/t3Uv+ghdf9/m/wAa6XxX8N5fDOmQXceow6izztayQwRsGSVVy4H94D1os/hy194esbuLUYf7UvJI1h00jDMjuyK2fqjE8cDk1LwmMU3Tad0r7/8AB/Aax2XOnGrdcrdlp1+78djmv7c1LAzqF1/3+b/Gj+3dS/6CF1/3/b/GvTYvhEnhtoNSmvbfWrE2lw8irEQqsIXK4Jzn5l68dKxF8HJrlr4K0yzjjgvL6Geee42ZJTeTubHJwqNgfhXVLLsZBe+7SfS/ml6dTihm+X1Je5FOK3drW0k3o1fS34nG/wBu6kP+Yhdf9/2/xrQ0Lxzrvh3Uor201O5EiEEq8rMjj0YE8iuq1f4OtpOnazetqqPFZDMI8gjzsKrMDz8hG9Rg9TXnGMcVx1qeLwMouo3F7rX/AIJ6GHq4DM6clSSlHZ6d/VF7Xf8AkN6h/wBfEn/oRqGwgguLjZc3ItItrHzChbkDIGB6nj8a7j44+HrPw948ukskaOO4H2hkJyAzE5x6D2rz+ssTTeHxM6ctWmzowVVYvB06kNOaK9VoanwV+L/jbSvD+p+GYfG/hjQ7Tw3ftptrbajpBeYwGOOaNixukz8swXIUD5a5HQPFus/EDUtf8U63f2mo3t/fy26XFhbmCF4LdjbxlVLvwfLLfeP3qvz6VZXUpkms7eWQ9XeJWJ/EirEMMdvGscSLHGvARBgD8K2rZljK8Zwq1nKErWi7Wjbe1km7vuzxcv4eoYDFyxUbX1tvpf5/odJ4e8WQaPpN3p11pUGqW1xKkxWWRkwyggY2/U11Vj8cby1tIo5NHsppLZyLQ5ZY7eIqFaNVHqAfmzn5j1rzSilSzHE0Eo05Wt5I9SvlGCxUnOtC7bvu/Tv237n0H4G8XnVfDms+IL/S9Pt7eG2ks0jtoiDJGkZYI7EnCAYUYGSSK8in8d3VxZ+IIpLeJX1jyVd4vkWJIyCEVfTAA+grCi1O8t7OWziu547SU5kgWRhG59SucH8aq114nNqteFOKdmk7vu3v+B5+CyKhhqtWckmpNWWuiVml9/5HoOj/ABdns7y/u9Q0u21GaeS3miXe0aRSQghDjnI5zjPUVW8R/E2TU7+2uNPtXs/KulvXNxM07yyr93JOPlUZAUetcRRXK8yxTp+zc9PRX777ncsmwMantVT123dtrbXtsegaj8XptR02S3/saztrhWla2nhLDyPNGJTtOdzHLc9smqGk/EiXSLbTGj0qzl1PT18qG+mDMVj3E7ducZ5Iz1wfxrjqKHmWKlLnc9fRBHJsDGHs1T033f8Antq9NtT274ffEafxJqM+jJpMK6UljMyaYjlzM7OpYbm56FuBwBXT+NvEkHgmK31O00y2kitVS0juIgE8yNmmDxRsB8hTapyPx6182QXEttKskUjRSA8MhII/GnPdTSRLE80jxqSQjMSAe5xXsUs+qwoOEleXR6adtLHgV+F6NTFKpCXLDrHXXvrfr3/4B6TL8YbX+zltYdDdRbzNcW/m3ruHlOD5kwx+8IYZHSvNZ5nuZ5JpG3SSMXZj3JOSaZXRfDzQ7bxH4w03T7wMbaaTDhDgkdcZrxamIr4+cKdSXktEvyPoaWEwuVU6lWlG2l3q29NerP/Z'

function Convert-Base64ToImageSource( $base64 )
{
    $bytes  = [Convert]::FromBase64String( $base64 )
    $stream = New-Object System.IO.MemoryStream( , $bytes )
    $image  = New-Object System.Windows.Media.Imaging.BitmapImage
    $image.BeginInit()
    $image.StreamSource = $stream
    $image.CacheOption  = 'OnLoad'
    $image.EndInit()
    $image.Freeze()
    $image
}

## Force a window's taskbar + title-bar icon from the base64 PNG. Setting Window.Icon alone does not reliably reach the
## taskbar when the script is hosted in a console process, so the icon is also pushed to the window handle via WM_SETICON
## (small + big) once the handle exists. One shared HICON is built for the runspace and reused for every window.
function Set-TaskbarIcon( $win , $base64 )
{
    if( [string]::IsNullOrEmpty( $base64 ) -or $null -eq $win ) { return }
    try
    {
        Add-Type -AssemblyName System.Drawing -ErrorAction Stop
        if( -not ( [System.Management.Automation.PSTypeName]'Win32.WindowIcon' ).Type )
        {
            ## one-line member definition (a here-string here would close the outer here-string this script lives in)
            $sendMessageDef = '[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern System.IntPtr SendMessage(System.IntPtr hWnd, int msg, System.IntPtr wParam, System.IntPtr lParam);'
            Add-Type -Namespace 'Win32' -Name 'WindowIcon' -MemberDefinition $sendMessageDef
        }
        ## build crisp 16px (taskbar / title bar) and 32px (alt-tab) icons from the source PNG - a single large HICON that
        ## Windows has to shrink itself renders poorly / can look blank at small sizes, so downscale with good quality here
        if( -not $script:windowHiconSmall )
        {
            $bytes  = [Convert]::FromBase64String( $base64 )
            $stream = New-Object System.IO.MemoryStream( , $bytes )
            $source = New-Object System.Drawing.Bitmap( $stream )
            $small  = New-Object System.Drawing.Bitmap( 16 , 16 )
            $gfxS   = [System.Drawing.Graphics]::FromImage( $small )
            $gfxS.InterpolationMode = 'HighQualityBicubic' ; $gfxS.SmoothingMode = 'AntiAlias' ; $gfxS.PixelOffsetMode = 'HighQuality'
            $gfxS.DrawImage( $source , 0 , 0 , 16 , 16 ) ; $gfxS.Dispose()
            $big    = New-Object System.Drawing.Bitmap( 32 , 32 )
            $gfxB   = [System.Drawing.Graphics]::FromImage( $big )
            $gfxB.InterpolationMode = 'HighQualityBicubic' ; $gfxB.SmoothingMode = 'AntiAlias' ; $gfxB.PixelOffsetMode = 'HighQuality'
            $gfxB.DrawImage( $source , 0 , 0 , 32 , 32 ) ; $gfxB.Dispose()
            $script:windowHiconSmall = $small.GetHicon()
            $script:windowHiconBig   = $big.GetHicon()
        }
        ## WM_SETICON = 0x80 ; wParam 0 = ICON_SMALL (taskbar/title bar) , 1 = ICON_BIG (alt-tab)
        $applyIcon = {
            param( $s , $e )
            try
            {
                $hwnd = ( New-Object System.Windows.Interop.WindowInteropHelper( $s ) ).Handle
                if( $hwnd -ne [System.IntPtr]::Zero -and $script:windowHiconSmall )
                {
                    [void][Win32.WindowIcon]::SendMessage( $hwnd , 0x80 , [System.IntPtr]0 , $script:windowHiconSmall )
                    [void][Win32.WindowIcon]::SendMessage( $hwnd , 0x80 , [System.IntPtr]1 , $script:windowHiconBig )
                }
            }
            catch {}
        }
        if( ( New-Object System.Windows.Interop.WindowInteropHelper( $win ) ).Handle -ne [System.IntPtr]::Zero )
        {
            & $applyIcon $win $null          ## handle already created -> set now
        }
        else
        {
            $win.add_SourceInitialized( $applyIcon )   ## otherwise set as soon as the handle exists
        }
    }
    catch {}
}

## All of a node's properties (the full detail set, not just the on-screen columns) as a JSON object
function Get-NodeJson( $node )
{
    $ordered = [ordered]@{}
    ForEach( $row in $node.Details )
    {
        $ordered[ [string]$row.Property ] = $row.Value
    }
    $ordered | ConvertTo-Json -Depth 3
}

## Turn one view-model node (and its subtree) into a plain, serialisable object for the Save all file. BarKind is stored
## rather than the brush, and the parent/child relationship is preserved by the nested Children. Build-SavedTreeNodes
## (in the main script) reverses this on reload to reproduce the same tree, bars and details.
function Convert-NodeForSave( $node )
{
    [ordered]@{
        Name         = [string]$node.Name
        Pid          = [string]$node.Pid
        User         = [string]$node.User
        StartText    = [string]$node.StartText
        EndText      = [string]$node.EndText
        DurationText = [string]$node.DurationText
        ExitText     = [string]$node.ExitText
        LeftFrac     = [double]$node.LeftFrac
        RightFrac    = [double]$node.RightFrac
        BarKind      = [string]$node.BarKind
        BarTip       = [string]$node.BarTip
        Details      = @( ForEach( $row in $node.Details ) { [ordered]@{ Property = [string]$row.Property ; Value = [string]$row.Value } } )
        Children     = @( ForEach( $child in $node.Children ) { Convert-NodeForSave -node $child } )
    }
}

## Flash a short confirmation on a button then restore its label (self-contained so it survives the click scope ending)
function Set-ButtonFlash( $button , $message , $original )
{
    $button.Content = $message
    $flashTimer = New-Object System.Windows.Threading.DispatcherTimer
    $flashTimer.Interval = [TimeSpan]::FromMilliseconds( 1200 )
    $flashTimer.Tag = @( $button , $original )
    $flashTimer.add_Tick( { param( $ts , $te ) $ts.Stop() ; $ts.Tag[0].Content = $ts.Tag[1] } )
    $flashTimer.Start()
}

## Copy the tree's selected process (its full detail set) to the clipboard as JSON, used by both the Copy button and Ctrl+C
function Invoke-CopySelected( $tree , $button )
{
    $node = $tree.SelectedItem
    if( -not $node )
    {
        if( $button ) { Set-ButtonFlash -button $button -message 'Select a process first' -original 'Copy selected as JSON' }
        return
    }
    try
    {
        [System.Windows.Clipboard]::SetText( [string]( Get-NodeJson $node ) )
        if( $button ) { Set-ButtonFlash -button $button -message 'Copied!' -original 'Copy selected as JSON' }
    }
    catch
    {
        if( $button ) { Set-ButtonFlash -button $button -message 'Copy failed' -original 'Copy selected as JSON' }
    }
}

## Does this node's own column value match the regex of every active column filter (case-insensitive)? The patterns in
## $filters have already been validated in Invoke-TreeFilter, so -match cannot throw on a bad expression here.
function Test-NodeSelfMatch( $node , $filters )
{
    ForEach( $filter in $filters )
    {
        $value = [string]$node.( $filter.Prop )
        if( $value -notmatch $filter.Text )
        {
            return $false
        }
    }
    return $true
}

## Shallow clone of a node with a different child collection, recomputing the expander visibility for those children
function Copy-NodeWithChildren( $node , $children )
{
    [pscustomobject]@{
        Name         = $node.Name
        Pid          = $node.Pid
        User         = $node.User
        StartText    = $node.StartText
        EndText      = $node.EndText
        DurationText = $node.DurationText
        ExitText     = $node.ExitText
        Indent       = $node.Indent
        LeftFrac     = $node.LeftFrac
        RightFrac    = $node.RightFrac
        BarBrush     = $node.BarBrush
        BarTip       = $node.BarTip
        ExpanderVis  = $(if( $children.Count ) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Hidden })
        Details      = $node.Details
        Children     = $children
    }
}

## Return the nodes to display under the given filters: a node that matches is kept with its whole original subtree,
## and a node that does not match is kept only if one of its descendants does (so the matched rows keep their context).
function Select-FilteredNodes( $nodes , $filters )
{
    $result = [System.Collections.Generic.List[object]]::new()
    ForEach( $node in @( $nodes ) )
    {
        if( Test-NodeSelfMatch -node $node -filters $filters )
        {
            $result.Add( ( Copy-NodeWithChildren -node $node -children $node.Children ) )
        }
        else
        {
            $childMatches = Select-FilteredNodes -nodes $node.Children -filters $filters
            if( $childMatches.Count )
            {
                $result.Add( ( Copy-NodeWithChildren -node $node -children $childMatches ) )
            }
        }
    }
    , $result
}

## Get the value of one named property from a node's Details rows (empty string if it has no such row)
function Get-DetailValue( $node , $name )
{
    $match = $node.Details | Where-Object { $_.Property -eq $name } | Select-Object -First 1
    if( $match ) { [string]$match.Value } else { '' }
}

## Open Explorer with the given executable selected (or its folder if the file has gone), for the Show in Explorer menu item
function Show-InExplorer( $path )
{
    if( [string]::IsNullOrWhiteSpace( $path ) )
    {
        [void][System.Windows.MessageBox]::Show( 'No path is available for this item' , 'Show in Explorer' )
        return
    }
    if( Test-Path -LiteralPath $path )
    {
        Start-Process -FilePath explorer.exe -ArgumentList ( '/select,"{0}"' -f $path )
    }
    else
    {
        $folder = Split-Path -Path $path -Parent
        if( $folder -and ( Test-Path -LiteralPath $folder ) )
        {
            Start-Process -FilePath explorer.exe -ArgumentList ( '"{0}"' -f $folder )   ## file gone, open its folder
        }
        else
        {
            [void][System.Windows.MessageBox]::Show( ( "Cannot find:`n{0}" -f $path ) , 'Show in Explorer' )
        }
    }
}

## Gather one running process's live details (start time, owner, command line, file version, hosted services) and show
## them in a details dialog. Shared by the "is it still running" checks so the same rich view is produced wherever a
## live process is found. $proc is a System.Diagnostics.Process already known to be running on this machine.
function Show-LiveProcessDetails( $proc , $ownerWindow )
{
    [int]$procId = $proc.Id
    $startTime      = try { $proc.StartTime }  catch { $null }
    $path           = try { $proc.Path }       catch { $null }
    $company        = try { $proc.Company }     catch { $null }
    $description    = try { $proc.Description } catch { $null }
    $fileVersion    = try { if( $path ) { ( Get-Item -LiteralPath $path -ErrorAction Stop ).VersionInfo.FileVersion } }    catch { $null }
    $productVersion = try { if( $path ) { ( Get-Item -LiteralPath $path -ErrorAction Stop ).VersionInfo.ProductVersion } } catch { $null }

    $owner = $null ; $commandLine = $null
    $cimProc = Get-CimInstance -ClassName Win32_Process -Filter "ProcessId=$procId" -ErrorAction SilentlyContinue
    if( $cimProc )
    {
        $commandLine = $cimProc.CommandLine
        try
        {
            $ownerResult = Invoke-CimMethod -InputObject $cimProc -MethodName GetOwner -ErrorAction SilentlyContinue
            if( $ownerResult -and $ownerResult.ReturnValue -eq 0 )
            {
                $owner = ( '{0}\{1}' -f $ownerResult.Domain , $ownerResult.User )
            }
        }
        catch {}
    }

    [array]$services = @( Get-CimInstance -ClassName Win32_Service -Filter "ProcessId=$procId" -ErrorAction SilentlyContinue )
    [bool]$isService = $services.Count -gt 0

    $details = [System.Collections.Generic.List[object]]::new()
    $addRow = { param( $property , $value ) $details.Add( [pscustomobject]@{ Property = $property ; Value = $(if( $null -ne $value ) { [string]$value } else { '' }) } ) }
    & $addRow 'Still running' 'Yes'
    & $addRow 'Name'          $proc.ProcessName
    & $addRow 'PID'           $proc.Id
    & $addRow 'Start time'    $(if( $startTime ) { Get-Date -Date $startTime -Format G })
    & $addRow 'Owner'         $owner
    & $addRow 'Session Id'    $proc.SessionId
    & $addRow 'Path'          $path
    & $addRow 'Company'       $company
    & $addRow 'Description'   $description
    & $addRow 'File version'    $fileVersion
    & $addRow 'Product version' $productVersion
    & $addRow 'Command line'  $commandLine
    & $addRow 'Is service'    $(if( $isService ) { 'Yes' } else { 'No' })
    if( $isService )
    {
        & $addRow 'Service name'         ( ( $services | ForEach-Object { $_.Name } )        -join ', ' )
        & $addRow 'Service display name' ( ( $services | ForEach-Object { $_.DisplayName } ) -join ', ' )
        & $addRow 'Service state'        ( ( $services | ForEach-Object { $_.State } )       -join ', ' )
        & $addRow 'Service start mode'   ( ( $services | ForEach-Object { $_.StartMode } )   -join ', ' )
    }

    $liveNode = [pscustomobject]@{
        Name    = $proc.ProcessName
        Pid     = [string]$proc.Id
        Details = @( $details )
    }
    Show-ProcessDetails -node $liveNode -owner $ownerWindow
}

## Search this machine's Security event log for the process-exit (4689) event for a pid + exe at or after a given time and
## show it in a details dialog. Used when the parent process is no longer running, and to find a process's own termination
## when it happened outside the time window the script queried. Pids are reused, so the exe leaf name is matched too. If no
## exit event is found the pid is checked live, and if the same process (exe, command line and parent, where known) is
## still running its live details are shown instead.
function Show-ProcessExitFromLog( $targetPid , $exeName , $afterText , $computer , $label , $ownerWindow , $expectedCommandLine , $expectedParentPid )
{
    [int]$procId = 0
    if( -not [int]::TryParse( [string]$targetPid , [ref]$procId ) -or $procId -le 0 )
    {
        [void][System.Windows.MessageBox]::Show( ( 'There is no valid process id for {0}' -f $label ) , 'Process exit lookup' )
        return
    }

    ## the event log search can only read this machine's log, so refuse it for events collected from a different computer
    if( $computer -and $computer -ne $env:COMPUTERNAME -and $computer -ne '.' )
    {
        [void][System.Windows.MessageBox]::Show( ( "These events are from {0}.`nThe event log can only be searched on this computer ({1})." -f $computer , $env:COMPUTERNAME ) , 'Process exit lookup' )
        return
    }

    [string]$exeLeaf = ''
    if( -not [string]::IsNullOrWhiteSpace( $exeName ) )
    {
        try { $exeLeaf = [System.IO.Path]::GetFileName( [string]$exeName ) } catch { $exeLeaf = [string]$exeName }
    }

    ## scan the Security log forward from the given time; the first 4689 for this pid + exe is the termination we want
    [hashtable]$filter = @{ LogName = 'Security' ; Id = 4689 }
    [datetime]$after = [datetime]::MinValue
    if( -not [string]::IsNullOrWhiteSpace( $afterText ) )
    {
        [datetime]$parsed = [datetime]::MinValue
        if( [datetime]::TryParse( [string]$afterText , [ref]$parsed ) )
        {
            $after = $parsed
            $filter[ 'StartTime' ] = $parsed
        }
    }

    $exitEvent = $null
    [string]$searchError = $null
    [System.Windows.Input.Mouse]::OverrideCursor = [System.Windows.Input.Cursors]::Wait
    try
    {
        ## Select -First 1 stops Get-WinEvent as soon as the match is found, so the whole log is not read. In 4689,
        ## Properties[5] is the exiting process's own pid, Properties[6] its image path and Properties[4] the exit code.
        $exitEvent = Get-WinEvent -FilterHashtable $filter -Oldest -ErrorAction Stop | Where-Object {
            ( $_.Properties[ 5 ].Value -as [int] ) -eq $procId -and
            ( [string]::IsNullOrEmpty( $exeLeaf ) -or [System.IO.Path]::GetFileName( [string]$_.Properties[ 6 ].Value ) -eq $exeLeaf )
        } | Select-Object -First 1
    }
    catch
    {
        $searchError = $_.Exception.Message
    }
    finally
    {
        [System.Windows.Input.Mouse]::OverrideCursor = $null
    }

    if( -not $exitEvent )
    {
        ## No exit event. The process may simply still be running (its exit has not happened, or was not audited). If the
        ## log was actually read, check the live pid and, when it is the same process (exe, command line and parent where
        ## known, so a reused pid is not mistaken for it), show its live details instead.
        if( -not $searchError )
        {
            $runningProc = Get-Process -Id $procId -ErrorAction SilentlyContinue
            if( $runningProc )
            {
                [bool]$sameProcess = $true
                $mismatch = [System.Collections.Generic.List[string]]::new()
                $runPath  = try { $runningProc.Path } catch { $null }
                if( $exeLeaf -and $runPath -and [System.IO.Path]::GetFileName( $runPath ) -ne $exeLeaf )
                {
                    $sameProcess = $false ; $mismatch.Add( 'different executable' )
                }
                $cimRunning = Get-CimInstance -ClassName Win32_Process -Filter "ProcessId=$procId" -ErrorAction SilentlyContinue
                if( -not [string]::IsNullOrWhiteSpace( $expectedCommandLine ) -and $cimRunning -and -not [string]::IsNullOrWhiteSpace( $cimRunning.CommandLine ) -and $cimRunning.CommandLine -ne [string]$expectedCommandLine )
                {
                    $sameProcess = $false ; $mismatch.Add( 'different command line' )
                }
                [int]$parentExpected = 0
                if( [int]::TryParse( [string]$expectedParentPid , [ref]$parentExpected ) -and $parentExpected -gt 0 -and $cimRunning -and $cimRunning.ParentProcessId -ne $parentExpected )
                {
                    $sameProcess = $false ; $mismatch.Add( 'different parent process' )
                }

                if( $sameProcess )
                {
                    [void][System.Windows.MessageBox]::Show( ( "No process-exit event was found for PID {0} ({1}), but a process with that id matching the same executable, command line and parent is still running - showing its live details." -f $procId , $label ) , 'Process exit lookup' )
                    Show-LiveProcessDetails -proc $runningProc -ownerWindow $ownerWindow
                    return
                }

                [void][System.Windows.MessageBox]::Show( ( "No process-exit event was found for PID {0} ({1}). A process with that id is running now but looks different ({2}), so the pid has most likely been reused since." -f $procId , $label , ( $mismatch -join ', ' ) ) , 'Process exit lookup' )
                return
            }
        }

        [string]$afterPhrase = if( $after -ne [datetime]::MinValue ) { ' after ' + ( Get-Date -Date $after -Format G ) } else { '' }
        if( $searchError )
        {
            [void][System.Windows.MessageBox]::Show( ( "Could not search the event log for the exit of PID {0} ({1}):`n`n{2}" -f $procId , $label , $searchError ) , 'Process exit lookup' )
        }
        else
        {
            [void][System.Windows.MessageBox]::Show( ( "No process-exit (event 4689) was found for PID {0} ({1}){2}, and no process with that id is running now.`n`nProcess termination auditing may not be enabled, or the event has rolled out of the log." -f $procId , $label , $afterPhrase ) , 'Process exit lookup' )
        }
        return
    }

    [string]$exitCodeText = [string]$exitEvent.Properties[ 4 ].Value
    [int]$exitCode = 0
    if( [int]::TryParse( [string]$exitEvent.Properties[ 4 ].Value , [ref]$exitCode ) ) { $exitCodeText = '0x{0:x}' -f $exitCode }

    $details = [System.Collections.Generic.List[object]]::new()
    $addRow = { param( $property , $value ) $details.Add( [pscustomobject]@{ Property = $property ; Value = $(if( $null -ne $value ) { [string]$value } else { '' }) } ) }
    & $addRow 'Found in event log' 'Yes (event 4689)'
    & $addRow 'Name'       ( [System.IO.Path]::GetFileName( [string]$exitEvent.Properties[ 6 ].Value ) )
    & $addRow 'PID'        $exitEvent.Properties[ 5 ].Value
    & $addRow 'Exit time'  ( Get-Date -Date $exitEvent.TimeCreated -Format G )
    & $addRow 'Exit Code'  $exitCodeText
    & $addRow 'Exited as'  ( '{0}\{1}' -f $exitEvent.Properties[ 2 ].Value , $exitEvent.Properties[ 1 ].Value )
    & $addRow 'Logon Id'   $exitEvent.Properties[ 3 ].Value
    & $addRow 'Image path' $exitEvent.Properties[ 6 ].Value
    & $addRow 'Event record Id' $exitEvent.RecordId
    & $addRow 'Computer'   $exitEvent.MachineName

    $exitNode = [pscustomobject]@{
        Name    = [System.IO.Path]::GetFileName( [string]$exitEvent.Properties[ 6 ].Value )
        Pid     = [string]$exitEvent.Properties[ 5 ].Value
        Details = @( $details )
    }
    Show-ProcessDetails -node $exitNode -owner $ownerWindow
}

## Look up a pid on the local machine and, if a process with that id is running now, show its live details (start time,
## owner, command line, and whether it is hosting a service) in a details dialog. Used by the parent process menu items.
## If the pid is no longer running, offer to search the event log for its process-exit (after $afterText) instead.
function Show-RunningProcessDetails( $targetPid , $label , $computer , $ownerWindow , $exeName , $afterText )
{
    [int]$procId = 0
    if( -not [int]::TryParse( [string]$targetPid , [ref]$procId ) -or $procId -le 0 )
    {
        [void][System.Windows.MessageBox]::Show( ( 'There is no valid process id for {0}' -f $label ) , 'Process lookup' )
        return
    }

    ## the live check can only query this computer, so refuse it for events collected from a different one
    if( $computer -and $computer -ne $env:COMPUTERNAME -and $computer -ne '.' )
    {
        [void][System.Windows.MessageBox]::Show( ( "These events are from {0}.`nA live check can only be run on this computer ({1})." -f $computer , $env:COMPUTERNAME ) , 'Process lookup' )
        return
    }

    $proc = Get-Process -Id $procId -ErrorAction SilentlyContinue
    if( -not $proc )
    {
        $answer = [System.Windows.MessageBox]::Show(
            ( "PID {0} ({1}) is not running now.`nIt has exited, or the pid has since been reused.`n`nSearch the event log for its process-exit event?" -f $procId , $label ) ,
            'Process lookup' , [System.Windows.MessageBoxButton]::YesNo , [System.Windows.MessageBoxImage]::Question )
        if( $answer -eq [System.Windows.MessageBoxResult]::Yes )
        {
            Show-ProcessExitFromLog -targetPid $procId -exeName $exeName -afterText $afterText -computer $computer -label $label -ownerWindow $ownerWindow
        }
        return
    }

    Show-LiveProcessDetails -proc $proc -ownerWindow $ownerWindow
}

## (Re)build the right-click menu for the details grid from the property row that is selected, returning $true if it added
## any items. NewProcessName / ParentProcessName get Show in Explorer; ParentProcessName / ProcessId get a check of whether
## the parent process (that parent pid) is still running (and, if not, an offer to find its exit in the event log);
## NewProcessName also gets a find-its-own-exit-in-the-event-log option. The node is read from the grid's Tag and each item
## carries what it needs on its own Tag, so no closure over caller locals is needed.
function Build-ProcessDetailMenu( $grid )
{
    $menu = $grid.ContextMenu
    $menu.Items.Clear()
    $row = $grid.SelectedItem
    if( -not $row )
    {
        return $false
    }
    $rowNode     = $grid.Tag
    $ownerWindow = [System.Windows.Window]::GetWindow( $grid )
    [string]$property = [string]$row.Property
    [bool]$added = $false

    if( $property -eq 'NewProcessName' -or $property -eq 'ParentProcessName' )
    {
        $explorerItem = New-Object System.Windows.Controls.MenuItem
        $explorerItem.Header = 'Show in Explorer'
        $explorerItem.Tag = [string]$row.Value
        $explorerItem.add_Click( { param( $a , $b ) Show-InExplorer -path ([string]$a.Tag) } )
        [void]$menu.Items.Add( $explorerItem )
        $added = $true
    }

    [string]$startText = Get-DetailValue -node $rowNode -name 'Start'
    [string]$computer  = Get-DetailValue -node $rowNode -name 'Computer'

    if( $property -eq 'ParentProcessName' -or $property -eq 'ProcessId' )
    {
        $parentPid  = Get-DetailValue -node $rowNode -name 'ProcessId'
        $parentName = Get-DetailValue -node $rowNode -name 'ParentProcessName'
        ## checks whether the parent pid is running now; if it is not, it offers to find the parent's exit (4689) in the
        ## event log at or after this (child) process's start time, matching the parent pid and exe
        $checkItem = New-Object System.Windows.Controls.MenuItem
        $checkItem.Header = "Check if parent is still running (PID $parentPid)"
        $checkItem.Tag = [pscustomobject]@{ Pid = $parentPid ; Label = $parentName ; ExeName = $parentName ; After = $startText ; Computer = $computer ; Owner = $ownerWindow }
        $checkItem.add_Click( { param( $a , $b ) $info = $a.Tag ; Show-RunningProcessDetails -targetPid $info.Pid -label $info.Label -computer $info.Computer -ownerWindow $info.Owner -exeName $info.ExeName -afterText $info.After } )
        [void]$menu.Items.Add( $checkItem )
        $added = $true
    }

    if( $property -eq 'NewProcessName' )
    {
        ## find this process's own termination (4689) in the event log - useful when it exited outside the queried window
        $ownPid  = Get-DetailValue -node $rowNode -name 'NewProcessId'
        $ownName = Get-DetailValue -node $rowNode -name 'NewProcessName'
        [string]$ownLeaf = try { [System.IO.Path]::GetFileName( $ownName ) } catch { $ownName }
        $exitItem = New-Object System.Windows.Controls.MenuItem
        $exitItem.Header = "Find process exit in event log (PID $ownPid)"
        $exitItem.Tag = [pscustomobject]@{ Pid = $ownPid ; ExeName = $ownName ; Label = $ownLeaf ; After = $startText ; Computer = $computer ; Owner = $ownerWindow ; CommandLine = ( Get-DetailValue -node $rowNode -name 'CommandLine' ) ; ParentPid = ( Get-DetailValue -node $rowNode -name 'ProcessId' ) }
        $exitItem.add_Click( { param( $a , $b ) $info = $a.Tag ; Show-ProcessExitFromLog -targetPid $info.Pid -exeName $info.ExeName -afterText $info.After -computer $info.Computer -label $info.Label -ownerWindow $info.Owner -expectedCommandLine $info.CommandLine -expectedParentPid $info.ParentPid } )
        [void]$menu.Items.Add( $exitItem )
        $added = $true
    }

    $added
}

## Build and show the details dialog for one process node - all of its properties as a copyable name/value grid
function Show-ProcessDetails( $node , $owner )
{
    $detailXaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Process details" Height="620" Width="780" WindowStartupLocation="CenterOwner"
        Background="{DynamicResource WinBg}" TextElement.Foreground="{DynamicResource Fg}">
  <Window.Resources>
$themeXaml
  </Window.Resources>
  <DockPanel Margin="8">
    <TextBlock x:Name="DetailHeader" DockPanel.Dock="Top" FontWeight="Bold" Margin="0,0,0,6" TextWrapping="Wrap"/>
    <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,6,0,0">
      <Button x:Name="CopyButton" Padding="16,3" Margin="0,0,8,0" Content="Copy JSON"/>
      <Button x:Name="CloseButton" Padding="16,3" Content="Close" IsCancel="True"/>
    </StackPanel>
    <DataGrid x:Name="DetailGrid" IsReadOnly="True" AutoGenerateColumns="False" HeadersVisibility="Column"
              CanUserAddRows="False" GridLinesVisibility="Horizontal" ClipboardCopyMode="IncludeHeader"
              FontFamily="Consolas" VerticalScrollBarVisibility="Auto"
              Background="{DynamicResource WinBg}" Foreground="{DynamicResource Fg}" BorderBrush="{DynamicResource PanelBorder}"
              RowBackground="{DynamicResource WinBg}" AlternatingRowBackground="{DynamicResource AltRowBg}" HorizontalGridLinesBrush="{DynamicResource GridLine}">
      <DataGrid.Columns>
        <DataGridTextColumn Header="Property" Binding="{Binding Property}" Width="200"/>
        <DataGridTextColumn Header="Value" Binding="{Binding Value}" Width="*">
          <DataGridTextColumn.ElementStyle>
            <Style TargetType="TextBlock"><Setter Property="TextWrapping" Value="Wrap"/></Style>
          </DataGridTextColumn.ElementStyle>
        </DataGridTextColumn>
      </DataGrid.Columns>
    </DataGrid>
  </DockPanel>
</Window>
"@
    $detailWindow = [System.Windows.Markup.XamlReader]::Parse( $detailXaml )
    if( $iconBase64 ) { try { $detailWindow.Icon = Convert-Base64ToImageSource -base64 $iconBase64 } catch {} ; Set-TaskbarIcon -win $detailWindow -base64 $iconBase64 }
    Set-WindowTheme -win $detailWindow -dark $script:darkMode
    $detailWindow.Owner = $owner
    $detailWindow.Title = "Process details - $($node.Name) ($($node.Pid))"
    $detailWindow.FindName( 'DetailHeader' ).Text = "$($node.Name)   (pid $($node.Pid))"
    $detailWindow.FindName( 'DetailGrid' ).ItemsSource = $node.Details

    ## Size the window to the number of detail rows so they all fit without scrolling / manual resizing, capped to the
    ## screen work area (the grid keeps its scrollbar for the rare case the rows still overflow, e.g. long wrapped values).
    [int]$rowCount    = @( $node.Details ).Count
    [double]$estimate = 150 + ( $rowCount * 22 )          ## header + buttons + margins, plus ~22px per row
    [double]$maxHeight = [System.Windows.SystemParameters]::WorkArea.Height - 60
    $detailWindow.Height = [math]::Max( 300 , [math]::Min( $estimate , $maxHeight ) )

    ## pre-build the JSON of all properties and hang it off the Copy button so the click handler needs no closure
    $copyButton = $detailWindow.FindName( 'CopyButton' )
    $copyButton.Tag = ( Get-NodeJson $node )
    $copyButton.add_Click( {
        param( $s , $e )
        try
        {
            [System.Windows.Clipboard]::SetText( [string]$s.Tag )
            Set-ButtonFlash -button $s -message 'Copied!' -original 'Copy JSON'
        }
        catch
        {
            Set-ButtonFlash -button $s -message 'Copy failed' -original 'Copy JSON'
        }
    } )

    $detailWindow.FindName( 'CloseButton' ).add_Click( { param( $s , $e ) ([System.Windows.Window]::GetWindow( $s )).Close() } )

    ## Right-click menu on the detail rows. The node is stashed on the grid's Tag and each menu item carries what it needs
    ## on its own Tag, so the handlers need no closure over this function's locals. The menu is built as it opens so the
    ## items offered depend on which property row was clicked:
    ##   NewProcessName / ParentProcessName -> Show in Explorer (selects the exe)
    ##   ParentProcessName / ProcessId      -> check if the parent process (that parent pid) is still running and show its live details
    $detailGrid = $detailWindow.FindName( 'DetailGrid' )
    $detailGrid.Tag = $node

    ## right-click selects the row under the cursor first so the menu acts on it
    $detailGrid.add_PreviewMouseRightButtonDown( {
        param( $s , $e )
        $dep = $e.OriginalSource -as [System.Windows.DependencyObject]
        while( $dep -and $dep -isnot [System.Windows.Controls.DataGridRow] )
        {
            $dep = [System.Windows.Media.VisualTreeHelper]::GetParent( $dep )
        }
        if( $dep -is [System.Windows.Controls.DataGridRow] )
        {
            $dep.IsSelected = $true
            $s.SelectedItem = $dep.Item
        }
    } )

    $detailMenu = New-Object System.Windows.Controls.ContextMenu
    $detailGrid.ContextMenu = $detailMenu
    ## the menu is (re)built from the clicked row as it opens; a row with no actions suppresses the (empty) menu
    $detailGrid.add_ContextMenuOpening( { param( $s , $e ) if( -not ( Build-ProcessDetailMenu -grid $s ) ) { $e.Handled = $true } } )

    [void]$detailWindow.ShowDialog()
}

$window = [System.Windows.Markup.XamlReader]::Parse( $xaml )
if( $iconBase64 ) { try { $window.Icon = Convert-Base64ToImageSource -base64 $iconBase64 } catch {} ; Set-TaskbarIcon -win $window -base64 $iconBase64 }   ## bubbling test tube icon in the taskbar / title bar
Set-WindowTheme -win $window -dark $script:darkMode
$window.FindName( 'Header' ).Text = $headerText
$tree = $window.FindName( 'Tree' )
$tree.ItemsSource = $rootNodes

## Double-click a process row to show all of its information. Handle the preview event and mark it handled so the
## click does not also expand/collapse the tree node.
$doubleClickHandler = [System.Windows.Input.MouseButtonEventHandler]{
    param( $s , $e )
    $node = $s.SelectedItem
    if( $node )
    {
        $e.Handled = $true
        Show-ProcessDetails -node $node -owner $window
    }
}
$tree.AddHandler( [System.Windows.Controls.Control]::PreviewMouseDoubleClickEvent , $doubleClickHandler )

## Copy button on the main window - copies the selected process's full detail set (all properties) as JSON, the same
## as the Copy JSON button on the details dialog, not just the columns shown in the tree.
$copyJsonButton = $window.FindName( 'CopyJsonButton' )
$copyJsonButton.add_Click( { param( $s , $e ) Invoke-CopySelected -tree $tree -button $s } )

## Save all - writes the whole tree (relationships, bars and every detail row) to a JSON file that -loadFile can reload
$saveAllButton = $window.FindName( 'SaveAllButton' )
$saveAllButton.add_Click( {
    param( $s , $e )
    $dialog = New-Object Microsoft.Win32.SaveFileDialog
    $dialog.Title      = 'Save process tree'
    $dialog.Filter     = 'Process tree (*.json)|*.json|All files (*.*)|*.*'
    $dialog.DefaultExt = '.json'
    $dialog.FileName   = 'process tree.json'
    if( $dialog.ShowDialog() -eq $true )
    {
        try
        {
            $saved = [ordered]@{
                Format     = 'GetProcessDurations.TreeWindow'
                Version    = 1
                SavedAt    = ( Get-Date ).ToString( 'o' )
                Title      = [string]$window.Title
                HeaderText = [string]$headerText
                Nodes      = @( ForEach( $root in $rootNodes ) { Convert-NodeForSave -node $root } )
            }
            $saved | ConvertTo-Json -Depth 100 | Set-Content -LiteralPath $dialog.FileName -Encoding UTF8
            Set-ButtonFlash -button $s -message 'Saved!' -original 'Save all...'
        }
        catch
        {
            Set-ButtonFlash -button $s -message 'Save failed' -original 'Save all...'
        }
    }
} )

## Buy Me A Coffee button - sets its icon and opens the author's page when clicked
$coffeeImage = $window.FindName( 'CoffeeImage' )
if( $coffeeImage )
{
    try { $coffeeImage.Source = Convert-Base64ToImageSource -base64 $buyMeACoffee } catch {}
}
$coffeeButton = $window.FindName( 'CoffeeButton' )
if( $coffeeButton )
{
    $coffeeButton.add_Click( {
        param( $s , $e )
        $e.Handled = $true
        try { Start-Process -FilePath 'https://www.buymeacoffee.com/guyrleech' -Verb Open } catch {}
    } )
}

## Ctrl+C on the main window does the same as the Copy button - copy the selected process's full details as JSON
$window.add_PreviewKeyDown( {
    param( $s , $e )
    if( $e.Key -eq [System.Windows.Input.Key]::C -and ( [System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control ) )
    {
        $e.Handled = $true
        Invoke-CopySelected -tree $tree -button $copyJsonButton
    }
} )

## Right-click selects the row under the cursor first, so the context menu acts on the process that was clicked
$tree.add_PreviewMouseRightButtonDown( {
    param( $s , $e )
    $dep = $e.OriginalSource -as [System.Windows.DependencyObject]
    while( $dep -and $dep -isnot [System.Windows.Controls.TreeViewItem] )
    {
        $dep = [System.Windows.Media.VisualTreeHelper]::GetParent( $dep )
    }
    if( $dep -is [System.Windows.Controls.TreeViewItem] )
    {
        $dep.IsSelected = $true
    }
} )

## Right-click context menu on the tree: Details (same as double-clicking the process) and Copy as JSON (same as Ctrl+C / the Copy button)
$contextMenu = New-Object System.Windows.Controls.ContextMenu
$menuDetails = New-Object System.Windows.Controls.MenuItem
$menuDetails.Header = 'Details...'
$menuDetails.add_Click( {
    param( $s , $e )
    $node = $tree.SelectedItem
    if( $node ) { Show-ProcessDetails -node $node -owner $window }
} )
$menuCopy = New-Object System.Windows.Controls.MenuItem
$menuCopy.Header = 'Copy as JSON'
$menuCopy.add_Click( { param( $s , $e ) Invoke-CopySelected -tree $tree -button $copyJsonButton } )
[void]$contextMenu.Items.Add( $menuDetails )
[void]$contextMenu.Items.Add( $menuCopy )
$tree.ContextMenu = $contextMenu

## Per column filter boxes. Each box maps to one node property; typing in any of them rebuilds the tree to the matching
## rows (and the ancestors of matches). The pscustomobject nodes do not raise change notifications, so we re-filter by
## resetting ItemsSource rather than per-node visibility binding.
$filterBoxes = @(
    [pscustomobject]@{ Box = $window.FindName( 'Filter0' ) ; Prop = 'Name' }
    [pscustomobject]@{ Box = $window.FindName( 'Filter1' ) ; Prop = 'Pid' }
    [pscustomobject]@{ Box = $window.FindName( 'Filter2' ) ; Prop = 'User' }
    [pscustomobject]@{ Box = $window.FindName( 'Filter3' ) ; Prop = 'StartText' }
    [pscustomobject]@{ Box = $window.FindName( 'Filter4' ) ; Prop = 'EndText' }
    [pscustomobject]@{ Box = $window.FindName( 'Filter5' ) ; Prop = 'DurationText' }
    [pscustomobject]@{ Box = $window.FindName( 'Filter6' ) ; Prop = 'ExitText' }
)

function Invoke-TreeFilter
{
    ## Each non-empty box is treated as a case-insensitive regular expression. A box whose pattern is not valid regex
    ## (e.g. half-typed) is ignored for filtering and tinted red, rather than throwing or emptying the tree.
    $normalBrush  = $window.Resources[ 'TextBoxBg' ]   ## theme-aware so the boxes stay readable in dark mode
    $invalidBrush = $window.Resources[ 'InvalidBg' ]
    [array]$filters = @( ForEach( $filterBox in $filterBoxes )
    {
        $text = $filterBox.Box.Text
        if( [string]::IsNullOrWhiteSpace( $text ) )
        {
            $filterBox.Box.Background = $normalBrush
        }
        else
        {
            try
            {
                $null = [regex]::new( $text )   ## validate the pattern
                $filterBox.Box.Background = $normalBrush
                [pscustomobject]@{ Prop = $filterBox.Prop ; Text = $text }
            }
            catch
            {
                $filterBox.Box.Background = $invalidBrush   ## invalid regex - flag and skip
            }
        }
    } )

    if( $filters.Count -eq 0 )
    {
        $tree.ItemsSource = $rootNodes          ## no (valid) filters -> show the full tree
    }
    else
    {
        $tree.ItemsSource = Select-FilteredNodes -nodes $rootNodes -filters $filters
    }
}

ForEach( $filterBox in $filterBoxes )
{
    $filterBox.Box.add_TextChanged( { param( $s , $e ) Invoke-TreeFilter } )
}

$clearFilterButton = $window.FindName( 'ClearFilter' )
$clearFilterButton.add_Click( {
    param( $s , $e )
    ForEach( $filterBox in $filterBoxes ) { $filterBox.Box.Text = '' }   ## each clear raises TextChanged -> Invoke-TreeFilter restores the full tree
} )

## Dark mode toggle - swaps the theme brushes on the live window (details dialogs opened afterwards follow the same state)
## and persists the choice to HKCU. The box starts in the remembered state; setting IsChecked here does not raise Click.
$darkToggle = $window.FindName( 'DarkToggle' )
$darkToggle.IsChecked = $script:darkMode
$darkToggle.add_Click( {
    param( $s , $e )
    $script:darkMode = [bool]$s.IsChecked
    Set-WindowTheme -win $window -dark $script:darkMode
    Set-DarkModePreference -dark $script:darkMode   ## remember the choice for next time
    Invoke-TreeFilter   ## re-apply the theme-aware background to any filter boxes that have a hard-set colour
} )

[void]$window.ShowDialog()
'@

    $runspace = [runspacefactory]::CreateRunspace()
    $runspace.ApartmentState = [System.Threading.ApartmentState]::STA
    $runspace.ThreadOptions  = [System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
    $runspace.Open()
    try
    {
        $powershell = [powershell]::Create()
        $powershell.Runspace = $runspace
        [void]$powershell.AddScript( $uiScript ).AddArgument( $xaml ).AddArgument( $headerText ).AddArgument( $rootNodes ).AddArgument( $themeXaml ).AddArgument( $scriptIconBase64 ).AddArgument( $themeCode )
        [void]$powershell.Invoke()
        if( $powershell.Streams.Error.Count )
        {
            ForEach( $uiError in $powershell.Streams.Error )
            {
                Write-Warning "Process tree window: $uiError"
            }
        }
    }
    finally
    {
        if( $powershell ) { $powershell.Dispose() }
        $runspace.Close()
        $runspace.Dispose()
    }
}

## http://powershell.one/tricks/performance/pipeline from @TobiasPSP
function Foreach-ObjectFast
{
  param
  (
    [ScriptBlock]
    $Process,
    
    [ScriptBlock]
    $Begin,
    
    [ScriptBlock]
    $End
  )
  
  begin
  {
    # construct a hard-coded anonymous simple function from
    # the submitted scriptblocks:
    $code = @"
& {
  begin
  {
    $Begin
  }
  process
  {
    $Process
  }
  end
  {
    $End
  }
}
"@
    # turn code into a scriptblock and invoke it
    # via a steppable pipeline so we can feed in data
    # as it comes in via the pipeline:
    $pip = [ScriptBlock]::Create($code).GetSteppablePipeline()
    $pip.Begin($true)
  }
  process 
  {
    # forward incoming pipeline data to the custom scriptblock:
    $pip.Process($_)
  }
  end
  {
    $pip.End()
  }
}

## Shown when the script is run with no parameters: a WPF options dialog that lets the common parameters be chosen and
## returns them as a hashtable that the script is then re-run with. Runs on its own STA runspace (like the tree window) so
## it works whatever apartment the script was started in.
function Show-LauncherWindow
{
    try
    {
        Add-Type -AssemblyName PresentationFramework , PresentationCore , WindowsBase -ErrorAction Stop
    }
    catch
    {
        Write-Warning "Unable to load WPF for the options window - $_. Pass parameters on the command line instead."
        return $null
    }

    [string]$launcherCoffee = '/9j/4AAQSkZJRgABAQEAYABgAAD/2wBDAAMCAgMCAgMDAwMEAwMEBQgFBQQEBQoHBwYIDAoMDAsKCwsNDhIQDQ4RDgsLEBYQERMUFRUVDA8XGBYUGBIUFRT/2wBDAQMEBAUEBQkFBQkUDQsNFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBT/wAARCAAcAIADASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAECAxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq8vP09fb3+Pn6/9oADAMBAAIRAxEAPwD6F+IPxB1rxJ4nvpJL6eGCKZ44beOQqqKGIHA7+prmH1/UI1LPqNyqgZJadgAPfmn67/yG9Q/6+JP/AEI1m38FveaZcW08BnSVGR0BxvUggjOR1HFfz9Vr1a1eUpzd2+/mf1Dh8NQoYaMadNWS7eRnad8U5taikn02/N5apLJCJz4g0+3DMjFWwk12j4yDyVAPUZHNbHgfxbf/ABB1O603Rb+4utUtZXins4r5JnjKjJJaKRkIwRhgxBz1rj/hJ+zzpOt/DPw1qFx8DfF2sSXVjFMNQt9XtlS4VhlXAOoqRlSONowe1Q+E/BUXw4+L3i5bHwrq/ge6jtLIwW1/erNIsLiXJDR3EwBLq2Ru6bPWvdr0IQhLmw9WCj9puNnrbSze+60PgMtzjEY3GfV/3bveys9P8z0KTWdUidka+u1dTgqZnBB/Om/27qX/AEELr/v+3+Ndv8MNKgu9D8RXk1npl5PGbdIW1ZwsSEudx3E+g6DrVzxL8K/tniOI6c0FnZXt1HbwBMtG2Yg8kiHPKDmvPjgMTUoRr05N36dd2v0Pq55ngqOJlhq0FHl62Vnon69fwZ55/bmpf9BC6/7/ADf40f25qX/QQuv+/wA3+NdCvw3vZtVsLCK5haS6szfF2BCxRckFjg9QAfxqHwZ4IHi2DUriTUodNtdORZZ5ZULYQkjIA6njp71zLC4xzVOzu79eyu+p3PGZcqbq3VlZvTu7Lp1Zif25qX/QQuv+/wA3+NH9u6l/0ELr/v8At/jXZ698Ip9HhIi1W2vrsTwxmCJGGEmZhC+7pltv3e3rWX4z8AyeF9XsNPtrr+0ZbtF2bYjGd5YrtwexI4Pcc1dTB42inKadlbr3+ZnRzDLa8lGm0279LbavddvvMD+3NS/6CF1/3+b/ABo/t3Uv+ghdf9/m/wAa6XxX8N5fDOmQXceow6izztayQwRsGSVVy4H94D1os/hy194esbuLUYf7UvJI1h00jDMjuyK2fqjE8cDk1LwmMU3Tad0r7/8AB/Aax2XOnGrdcrdlp1+78djmv7c1LAzqF1/3+b/Gj+3dS/6CF1/3/b/GvTYvhEnhtoNSmvbfWrE2lw8irEQqsIXK4Jzn5l68dKxF8HJrlr4K0yzjjgvL6Geee42ZJTeTubHJwqNgfhXVLLsZBe+7SfS/ml6dTihm+X1Je5FOK3drW0k3o1fS34nG/wBu6kP+Yhdf9/2/xrQ0Lxzrvh3Uor201O5EiEEq8rMjj0YE8iuq1f4OtpOnazetqqPFZDMI8gjzsKrMDz8hG9Rg9TXnGMcVx1qeLwMouo3F7rX/AIJ6GHq4DM6clSSlHZ6d/VF7Xf8AkN6h/wBfEn/oRqGwgguLjZc3ItItrHzChbkDIGB6nj8a7j44+HrPw948ukskaOO4H2hkJyAzE5x6D2rz+ssTTeHxM6ctWmzowVVYvB06kNOaK9VoanwV+L/jbSvD+p+GYfG/hjQ7Tw3ftptrbajpBeYwGOOaNixukz8swXIUD5a5HQPFus/EDUtf8U63f2mo3t/fy26XFhbmCF4LdjbxlVLvwfLLfeP3qvz6VZXUpkms7eWQ9XeJWJ/EirEMMdvGscSLHGvARBgD8K2rZljK8Zwq1nKErWi7Wjbe1km7vuzxcv4eoYDFyxUbX1tvpf5/odJ4e8WQaPpN3p11pUGqW1xKkxWWRkwyggY2/U11Vj8cby1tIo5NHsppLZyLQ5ZY7eIqFaNVHqAfmzn5j1rzSilSzHE0Eo05Wt5I9SvlGCxUnOtC7bvu/Tv237n0H4G8XnVfDms+IL/S9Pt7eG2ks0jtoiDJGkZYI7EnCAYUYGSSK8in8d3VxZ+IIpLeJX1jyVd4vkWJIyCEVfTAA+grCi1O8t7OWziu547SU5kgWRhG59SucH8aq114nNqteFOKdmk7vu3v+B5+CyKhhqtWckmpNWWuiVml9/5HoOj/ABdns7y/u9Q0u21GaeS3miXe0aRSQghDjnI5zjPUVW8R/E2TU7+2uNPtXs/KulvXNxM07yyr93JOPlUZAUetcRRXK8yxTp+zc9PRX777ncsmwMantVT123dtrbXtsegaj8XptR02S3/saztrhWla2nhLDyPNGJTtOdzHLc9smqGk/EiXSLbTGj0qzl1PT18qG+mDMVj3E7ducZ5Iz1wfxrjqKHmWKlLnc9fRBHJsDGHs1T033f8Antq9NtT274ffEafxJqM+jJpMK6UljMyaYjlzM7OpYbm56FuBwBXT+NvEkHgmK31O00y2kitVS0juIgE8yNmmDxRsB8hTapyPx6182QXEttKskUjRSA8MhII/GnPdTSRLE80jxqSQjMSAe5xXsUs+qwoOEleXR6adtLHgV+F6NTFKpCXLDrHXXvrfr3/4B6TL8YbX+zltYdDdRbzNcW/m3ruHlOD5kwx+8IYZHSvNZ5nuZ5JpG3SSMXZj3JOSaZXRfDzQ7bxH4w03T7wMbaaTDhDgkdcZrxamIr4+cKdSXktEvyPoaWEwuVU6lWlG2l3q29NerP/Z'

    [string]$launcherXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Get Process Durations" Width="700" Height="900" MinWidth="560" MinHeight="520" WindowStartupLocation="CenterScreen"
        Background="{DynamicResource WinBg}" TextElement.Foreground="{DynamicResource Fg}">
  <Window.Resources>
    <!-- THEME STYLES - the styles shared with the tree window are put here in code -->
    <Style TargetType="{x:Type RadioButton}">
      <Setter Property="Foreground" Value="{DynamicResource Fg}"/>
    </Style>
    <Style TargetType="{x:Type GroupBox}">
      <Setter Property="Foreground" Value="{DynamicResource Fg}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource PanelBorder}"/>
    </Style>
    <!-- the default combo box and date picker templates ignore Background so are replaced, or restyled, so they can be dark -->
    <Style TargetType="{x:Type ComboBox}">
      <Setter Property="Foreground" Value="{DynamicResource Fg}"/>
      <Setter Property="Background" Value="{DynamicResource TextBoxBg}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource PanelBorder}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="{x:Type ComboBox}">
            <Grid>
              <ToggleButton Focusable="False" ClickMode="Press" IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}">
                <ToggleButton.Template>
                  <ControlTemplate TargetType="{x:Type ToggleButton}">
                    <Border x:Name="Bd" Background="{Binding Background, RelativeSource={RelativeSource AncestorType={x:Type ComboBox}}}" BorderBrush="{Binding BorderBrush, RelativeSource={RelativeSource AncestorType={x:Type ComboBox}}}" BorderThickness="1" CornerRadius="2">
                      <Path HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,7,0" Data="M 0 0 L 4 4 L 8 0 Z" Fill="{DynamicResource ArrowFill}"/>
                    </Border>
                    <ControlTemplate.Triggers>
                      <Trigger Property="IsMouseOver" Value="True">
                        <Setter TargetName="Bd" Property="Background" Value="{DynamicResource ButtonHoverBg}"/>
                      </Trigger>
                    </ControlTemplate.Triggers>
                  </ControlTemplate>
                </ToggleButton.Template>
              </ToggleButton>
              <ContentPresenter IsHitTestVisible="False" Margin="6,2,22,2" VerticalAlignment="Center" Content="{TemplateBinding SelectionBoxItem}" ContentTemplate="{TemplateBinding SelectionBoxItemTemplate}"/>
              <Popup IsOpen="{TemplateBinding IsDropDownOpen}" Placement="Bottom" AllowsTransparency="True" Focusable="False">
                <Border Background="{DynamicResource PanelBg}" BorderBrush="{DynamicResource PanelBorder}" BorderThickness="1" MinWidth="{TemplateBinding ActualWidth}" MaxHeight="{TemplateBinding MaxDropDownHeight}">
                  <ScrollViewer>
                    <ItemsPresenter/>
                  </ScrollViewer>
                </Border>
              </Popup>
            </Grid>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="{x:Type ComboBoxItem}">
      <Setter Property="Foreground" Value="{DynamicResource Fg}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="{x:Type ComboBoxItem}">
            <Border x:Name="Bd" Background="Transparent" Padding="6,2">
              <ContentPresenter/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsSelected" Value="True">
                <Setter TargetName="Bd" Property="Background" Value="{DynamicResource SelBg}"/>
                <Setter Property="Foreground" Value="{DynamicResource SelFg}"/>
              </Trigger>
              <Trigger Property="IsHighlighted" Value="True">
                <Setter TargetName="Bd" Property="Background" Value="{DynamicResource ButtonHoverBg}"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="{x:Type DatePicker}">
      <Setter Property="Foreground" Value="{DynamicResource Fg}"/>
      <Setter Property="Background" Value="{DynamicResource TextBoxBg}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource PanelBorder}"/>
    </Style>
    <!-- the text box inside a date picker is white whatever the date picker's background is -->
    <Style TargetType="{x:Type DatePickerTextBox}">
      <Setter Property="Foreground" Value="{DynamicResource Fg}"/>
      <Setter Property="Background" Value="{DynamicResource TextBoxBg}"/>
      <Setter Property="CaretBrush" Value="{DynamicResource Fg}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="{x:Type DatePickerTextBox}">
            <Border Background="{TemplateBinding Background}">
              <ScrollViewer x:Name="PART_ContentHost" Margin="2,0" VerticalAlignment="Center"/>
            </Border>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
  </Window.Resources>
  <DockPanel Margin="10">
    <TextBlock DockPanel.Dock="Top" Text="Choose what to show, then click Run." FontWeight="Bold" Margin="0,0,0,8"/>
    <DockPanel DockPanel.Dock="Bottom" Margin="0,10,0,0" LastChildFill="False">
      <Button x:Name="CoffeeButton" DockPanel.Dock="Left" Cursor="Hand" ToolTip="Buy me a coffee!" Height="30" Padding="4,2">
        <Viewbox Stretch="Uniform"><Image x:Name="CoffeeImage" Stretch="Fill"/></Viewbox>
      </Button>
      <Button x:Name="LoginsButton" DockPanel.Dock="Left" Content="Logins..." Height="30" Padding="10,2" Margin="12,0,0,0" ToolTip="List interactive logon sessions and run against a chosen logon"/>
      <Button x:Name="CredentialButton" DockPanel.Dock="Left" Content="Credential..." Height="30" MaxWidth="170" Padding="10,2" Margin="8,0,0,0" ToolTip="Set a credential for reading the event logs and for remote sessions, and whether remote sessions use SSL"/>
      <Button x:Name="DarkModeButton" DockPanel.Dock="Left" Height="30" Padding="10,2" Margin="8,0,0,0" ToolTip="Switch between dark and light mode, which the process tree window also uses"/>
      <Button x:Name="CancelButton" DockPanel.Dock="Right" Content="Cancel" Width="90" Height="30" Margin="8,0,0,0" IsCancel="True"/>
      <Button x:Name="RunButton" DockPanel.Dock="Right" Content="Run" Width="120" Height="30" IsDefault="True"/>
    </DockPanel>
    <ScrollViewer VerticalScrollBarVisibility="Auto">
      <StackPanel>
        <GroupBox Header="Events" Margin="0,0,0,8" Padding="8">
          <StackPanel>
            <RadioButton x:Name="RbLiveEvents" GroupName="Source" Content="Security event log of the computers below" IsChecked="True" Margin="0,3"/>
            <StackPanel Orientation="Horizontal" Margin="0,3">
              <RadioButton x:Name="RbClixml" GroupName="Source" Content="Events exported to a clixml file" VerticalAlignment="Center"
                           ToolTip="A file from Get-WinEvent ... | Export-Clixml. The computers are taken from the events in the file"/>
              <TextBox x:Name="TxtClixmlFile" Width="300" Margin="8,0,6,0"/>
              <Button x:Name="BrowseClixmlButton" Content="Browse..." Padding="8,1"/>
            </StackPanel>
          </StackPanel>
        </GroupBox>

        <GroupBox Header="Time range" Margin="0,0,0,8" Padding="8">
          <StackPanel>
            <RadioButton x:Name="RbAll" GroupName="Time" Content="All processes (from the first event in the log)" Margin="0,3"/>
            <RadioButton x:Name="RbSinceBoot" GroupName="Time" Content="Since the last boot" Margin="0,3"/>
            <StackPanel Orientation="Horizontal" Margin="0,3">
              <RadioButton x:Name="RbLast" GroupName="Time" Content="Last" VerticalAlignment="Center"/>
              <TextBox x:Name="TxtLastValue" Width="60" Margin="8,0,6,0" Text="1"/>
              <ComboBox x:Name="CmbLastUnit" Width="110" SelectedIndex="2">
                <ComboBoxItem Content="Seconds"/>
                <ComboBoxItem Content="Minutes"/>
                <ComboBoxItem Content="Hours"/>
                <ComboBoxItem Content="Days"/>
                <ComboBoxItem Content="Weeks"/>
              </ComboBox>
            </StackPanel>
            <StackPanel Orientation="Horizontal" Margin="0,3">
              <RadioButton x:Name="RbBetween" GroupName="Time" Content="Between" VerticalAlignment="Center" IsChecked="True"/>
              <DatePicker x:Name="DpStart" Width="120" Margin="8,0,4,0"/>
              <TextBox x:Name="TxtStartTime" Width="80" Text="00:00:00" VerticalAlignment="Center"/>
              <TextBlock Text="  and  " VerticalAlignment="Center"/>
              <DatePicker x:Name="DpEnd" Width="120" Margin="4,0,4,0"/>
              <TextBox x:Name="TxtEndTime" Width="80" VerticalAlignment="Center"/>
            </StackPanel>
            <StackPanel Orientation="Horizontal" Margin="0,3">
              <RadioButton x:Name="RbLoad" GroupName="Time" Content="Load saved JSON" VerticalAlignment="Center"/>
              <TextBox x:Name="TxtLoadFile" Width="300" Margin="8,0,6,0"/>
              <Button x:Name="BrowseLoadButton" Content="Browse..." Padding="8,1"/>
            </StackPanel>
          </StackPanel>
        </GroupBox>

        <GroupBox Header="Output" Margin="0,0,0,8" Padding="8">
          <StackPanel>
            <RadioButton x:Name="RbTreeWindow" GroupName="Output" Content="Process tree window (graphical)" IsChecked="True" Margin="0,3"/>
            <RadioButton x:Name="RbTreeView" GroupName="Output" Content="Process tree (console text)" Margin="0,3"/>
            <RadioButton x:Name="RbSummary" GroupName="Output" Content="Summary by executable" Margin="0,3"/>
            <RadioButton x:Name="RbGrid" GroupName="Output" Content="Table / grid view" Margin="0,3"/>
          </StackPanel>
        </GroupBox>

        <GroupBox Header="Filters (comma separated where more than one)" Margin="0,0,0,8" Padding="8">
          <Grid>
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="160"/>
              <ColumnDefinition Width="*"/>
            </Grid.ColumnDefinitions>
            <Grid.RowDefinitions>
              <RowDefinition Height="Auto"/>
              <RowDefinition Height="Auto"/>
              <RowDefinition Height="Auto"/>
              <RowDefinition Height="Auto"/>
              <RowDefinition Height="Auto"/>
              <RowDefinition Height="Auto"/>
              <RowDefinition Height="Auto"/>
            </Grid.RowDefinitions>
            <TextBlock Grid.Row="0" Grid.Column="0" Text="Computers" VerticalAlignment="Center" Margin="0,3"/>
            <TextBox   Grid.Row="0" Grid.Column="1" x:Name="TxtComputers" Margin="0,3"/>
            <TextBlock Grid.Row="1" Grid.Column="0" Text="Process names (include)" VerticalAlignment="Center" Margin="0,3"/>
            <TextBox   Grid.Row="1" Grid.Column="1" x:Name="TxtProcessNames" Margin="0,3"/>
            <TextBlock Grid.Row="2" Grid.Column="0" Text="Process names (exclude)" VerticalAlignment="Center" Margin="0,3"/>
            <TextBox   Grid.Row="2" Grid.Column="1" x:Name="TxtNotProcessNames" Margin="0,3"/>
            <TextBlock Grid.Row="3" Grid.Column="0" Text="Parent names" VerticalAlignment="Center" Margin="0,3"/>
            <TextBox   Grid.Row="3" Grid.Column="1" x:Name="TxtParents" Margin="0,3"/>
            <TextBlock Grid.Row="4" Grid.Column="0" Text="PIDs" VerticalAlignment="Center" Margin="0,3"/>
            <TextBox   Grid.Row="4" Grid.Column="1" x:Name="TxtPids" Margin="0,3"/>
            <TextBlock Grid.Row="5" Grid.Column="0" Text="User name" VerticalAlignment="Center" Margin="0,3"/>
            <TextBox   Grid.Row="5" Grid.Column="1" x:Name="TxtUsername" Margin="0,3"/>
            <TextBlock Grid.Row="6" Grid.Column="0" Text="Output file (CSV)" VerticalAlignment="Center" Margin="0,3"/>
            <StackPanel Grid.Row="6" Grid.Column="1" Orientation="Horizontal" Margin="0,3">
              <TextBox x:Name="TxtOutputFile" Width="300"/>
              <Button x:Name="BrowseOutputButton" Content="Browse..." Padding="8,1" Margin="6,0,0,0"/>
            </StackPanel>
          </Grid>
        </GroupBox>

        <GroupBox Header="Options" Padding="8">
          <WrapPanel>
            <CheckBox x:Name="ChkNoStop"         Content="No process-exit events"            Width="300" Margin="0,4"/>
            <CheckBox x:Name="ChkNoFileInfo"     Content="No executable file info"           Width="300" Margin="0,4"/>
            <CheckBox x:Name="ChkExcludeSystem"  Content="Exclude the system account"        Width="300" Margin="0,4"/>
            <CheckBox x:Name="ChkNotSigned"      Content="Only unsigned executables"         Width="300" Margin="0,4"/>
            <CheckBox x:Name="ChkCrashes"        Content="Detect crashes"                    Width="300" Margin="0,4"/>
            <CheckBox x:Name="ChkElevated"       Content="Only elevated processes"           Width="300" Margin="0,4"/>
            <CheckBox x:Name="ChkAllTerminations" Content="Terminations outside the window"  Width="300" Margin="0,4"/>
            <CheckBox x:Name="ChkLogonTimes"     Content="Include logon times"               Width="300" Margin="0,4"/>
            <CheckBox x:Name="ChkBootTimes"      Content="Include boot times"                Width="300" Margin="0,4"/>
            <CheckBox x:Name="ChkNoGridview"     Content="No grid view (text output)"        Width="300" Margin="0,4"/>
          </WrapPanel>
        </GroupBox>
      </StackPanel>
    </ScrollViewer>
  </DockPanel>
</Window>
'@

    [string]$launcherScript = @'
param( $xaml , $coffeeBase64 , $lsaDefinitions , $iconBase64 , $themeXaml , $themeCode )
Add-Type -AssemblyName PresentationFramework , PresentationCore , WindowsBase , System.Xaml
. ([scriptblock]::Create( $themeCode ))   ## dark mode preference and Set-WindowTheme, shared with the process tree window

function Convert-Base64ToImageSource( $base64 )
{
    try
    {
        $bytes  = [Convert]::FromBase64String( $base64 )
        $stream = New-Object System.IO.MemoryStream( , $bytes )
        $image  = New-Object System.Windows.Media.Imaging.BitmapImage
        $image.BeginInit() ; $image.StreamSource = $stream ; $image.CacheOption = 'OnLoad' ; $image.EndInit() ; $image.Freeze()
        $image
    }
    catch { $null }
}

## Force a window's taskbar + title-bar icon from the base64 PNG. Setting Window.Icon alone does not reliably reach the
## taskbar when the script is hosted in a console process, so the icon is also pushed to the window handle via WM_SETICON.
function Set-TaskbarIcon( $win , $base64 )
{
    if( [string]::IsNullOrEmpty( $base64 ) -or $null -eq $win ) { return }
    try
    {
        Add-Type -AssemblyName System.Drawing -ErrorAction Stop
        if( -not ( [System.Management.Automation.PSTypeName]'Win32.WindowIcon' ).Type )
        {
            ## one-line member definition (a here-string here would close the outer here-string this script lives in)
            $sendMessageDef = '[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern System.IntPtr SendMessage(System.IntPtr hWnd, int msg, System.IntPtr wParam, System.IntPtr lParam);'
            Add-Type -Namespace 'Win32' -Name 'WindowIcon' -MemberDefinition $sendMessageDef
        }
        ## build crisp 16px (taskbar / title bar) and 32px (alt-tab) icons from the source PNG - a single large HICON that
        ## Windows has to shrink itself renders poorly / can look blank at small sizes, so downscale with good quality here
        if( -not $script:windowHiconSmall )
        {
            $bytes  = [Convert]::FromBase64String( $base64 )
            $stream = New-Object System.IO.MemoryStream( , $bytes )
            $source = New-Object System.Drawing.Bitmap( $stream )
            $small  = New-Object System.Drawing.Bitmap( 16 , 16 )
            $gfxS   = [System.Drawing.Graphics]::FromImage( $small )
            $gfxS.InterpolationMode = 'HighQualityBicubic' ; $gfxS.SmoothingMode = 'AntiAlias' ; $gfxS.PixelOffsetMode = 'HighQuality'
            $gfxS.DrawImage( $source , 0 , 0 , 16 , 16 ) ; $gfxS.Dispose()
            $big    = New-Object System.Drawing.Bitmap( 32 , 32 )
            $gfxB   = [System.Drawing.Graphics]::FromImage( $big )
            $gfxB.InterpolationMode = 'HighQualityBicubic' ; $gfxB.SmoothingMode = 'AntiAlias' ; $gfxB.PixelOffsetMode = 'HighQuality'
            $gfxB.DrawImage( $source , 0 , 0 , 32 , 32 ) ; $gfxB.Dispose()
            $script:windowHiconSmall = $small.GetHicon()
            $script:windowHiconBig   = $big.GetHicon()
        }
        ## WM_SETICON = 0x80 ; wParam 0 = ICON_SMALL (taskbar/title bar) , 1 = ICON_BIG (alt-tab)
        $applyIcon = {
            param( $s , $e )
            try
            {
                $hwnd = ( New-Object System.Windows.Interop.WindowInteropHelper( $s ) ).Handle
                if( $hwnd -ne [System.IntPtr]::Zero -and $script:windowHiconSmall )
                {
                    [void][Win32.WindowIcon]::SendMessage( $hwnd , 0x80 , [System.IntPtr]0 , $script:windowHiconSmall )
                    [void][Win32.WindowIcon]::SendMessage( $hwnd , 0x80 , [System.IntPtr]1 , $script:windowHiconBig )
                }
            }
            catch {}
        }
        if( ( New-Object System.Windows.Interop.WindowInteropHelper( $win ) ).Handle -ne [System.IntPtr]::Zero )
        {
            & $applyIcon $win $null
        }
        else
        {
            $win.add_SourceInitialized( $applyIcon )
        }
    }
    catch {}
}

function Split-List( $text )
{
    , @( [string]$text -split '[,;]' | ForEach-Object { $_.Trim() } | Where-Object { $_ } )
}

## Enumerate interactive logon sessions via LSA (the same mechanism -logonOf uses), returned most-recent first.
## Self-contained so it works in this separate options-window runspace - the LSA C# is passed in as $lsaDefinitions.
function Get-LogonSessions
{
    Param( [string]$LsaDefinitions )

    if( [string]::IsNullOrEmpty( $LsaDefinitions ) ) { return @() }
    if( -Not ( ([System.Management.Automation.PSTypeName]'Win32.Secure32').Type ) )
    {
        Add-Type -MemberDefinition $LsaDefinitions -Name 'Secure32' -Namespace 'Win32' -UsingNamespace System.Text -Debug:$false
    }

    $count = [UInt64]0
    $luidPtr = [IntPtr]::Zero
    [uint64]$ntStatus = [Win32.Secure32]::LsaEnumerateLogonSessions( [ref]$count , [ref]$luidPtr )
    if( $ntStatus -or -Not $count -or $luidPtr -eq [IntPtr]::Zero ) { return @() }

    [IntPtr]$iter = $luidPtr
    $sessions = @( For( [uint64]$i = 0 ; $i -lt $count ; $i++ )
    {
        $sessionData = [IntPtr]::Zero
        $status = [Win32.Secure32]::LsaGetLogonSessionData( $iter , [ref]$sessionData )
        if( -Not $status -and $sessionData -ne [IntPtr]::Zero )
        {
            $data = [System.Runtime.InteropServices.Marshal]::PtrToStructure( $sessionData , [type][Win32.Secure32+SECURITY_LOGON_SESSION_DATA] )
            if( $data.PSiD -ne [IntPtr]::Zero )
            {
                $sid = New-Object -TypeName System.Security.Principal.SecurityIdentifier -ArgumentList $data.PSiD
                [datetime]$loginTime = [datetime]::FromFileTime( $data.LoginTime )
                $thisUser   = [System.Runtime.InteropServices.Marshal]::PtrToStringUni( $data.Username.buffer )
                $thisDomain = [System.Runtime.InteropServices.Marshal]::PtrToStringUni( $data.LoginDomain.buffer )
                try   { $secType = [Win32.Secure32+SECURITY_LOGON_TYPE]$data.LogonType }
                catch { $secType = 'Unknown' }
                if( $secType -match 'Interactive' )   ## interactive / remote-interactive / cached-interactive logons only, as -logonOf uses
                {
                    $logonServer = [System.Runtime.InteropServices.Marshal]::PtrToStringUni( $data.LogonServer.buffer )
                    $upn         = [System.Runtime.InteropServices.Marshal]::PtrToStringUni( $data.Upn.buffer )
                    [pscustomobject]@{
                        Username     = $thisUser
                        Domain       = $thisDomain
                        Session      = $data.Session
                        LogonServer  = $logonServer
                        UPN          = $upn
                        SecurityType = $secType
                        LoginTime    = [datetime]$loginTime
                        Sid          = $sid
                    }
                }
            }
            [void][Win32.Secure32]::LsaFreeReturnBuffer( $sessionData )
        }
        $iter = $iter.ToInt64() + [System.Runtime.InteropServices.Marshal]::SizeOf( [type][Win32.Secure32+LUID] )
    } ) | Sort-Object -Descending -Property 'LoginTime'

    [void]( [Win32.Secure32]::LsaFreeReturnBuffer( $luidPtr ) )
    $sessions
}

## Show a time-sorted table of interactive logons. If one is chosen (with the seconds before/after), returns a hashtable
## of { logonOf ; logonAround ; beforeSeconds ; afterSeconds } to run the script against; otherwise returns $null.
function Show-LogonSessionsWindow( $owner )
{
    [array]$sessions = @( Get-LogonSessions -LsaDefinitions $lsaDefinitions )
    if( $sessions.Count -eq 0 )
    {
        [void][System.Windows.MessageBox]::Show( $owner , 'No interactive logon sessions were returned by LSA (you may need to run the script elevated).' , 'Logon sessions' , 'OK' , 'Information' )
        return $null
    }

    [array]$rows = @( ForEach( $sess in $sessions )
    {
        [pscustomobject]@{
            Display_Time    = Get-Date -Date $sess.LoginTime -Format 'yyyy-MM-dd HH:mm:ss'
            Display_User    = "$($sess.Domain)\$($sess.Username)"
            Display_Type    = [string]$sess.SecurityType
            Display_Session = [string]$sess.Session
            Display_Server  = [string]$sess.LogonServer
            Display_Upn     = [string]$sess.UPN
            Username        = [string]$sess.Username      ## bare SAM name for -logonOf
            LoginTimeRaw    = [datetime]$sess.LoginTime    ## exact time for -logonAround
        }
    } )

    $logonXaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Logon sessions" Height="520" Width="920" WindowStartupLocation="CenterOwner"
        Background="{DynamicResource WinBg}" TextElement.Foreground="{DynamicResource Fg}">
  <Window.Resources>
$themeXaml
  </Window.Resources>
  <DockPanel Margin="8">
    <TextBlock DockPanel.Dock="Top" FontWeight="Bold" Margin="0,0,0,6" TextWrapping="Wrap"
       Text="Interactive logon sessions (most recent first). Pick a logon, set how many seconds before and after it to search, then Run."/>
    <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" Margin="0,8,0,0">
      <TextBlock Text="Seconds before logon:" VerticalAlignment="Center" Margin="0,0,6,0"/>
      <TextBox x:Name="TxtBefore" Width="60" Text="15" VerticalAlignment="Center"/>
      <TextBlock Text="Seconds after logon:" VerticalAlignment="Center" Margin="16,0,6,0"/>
      <TextBox x:Name="TxtAfter" Width="60" Text="180" VerticalAlignment="Center"/>
      <Button x:Name="RunLogonButton" Content="Run against selected logon" Padding="12,3" Margin="24,0,0,0" IsEnabled="False"/>
      <Button x:Name="CloseLogonButton" Content="Close" Padding="16,3" Margin="8,0,0,0" IsCancel="True"/>
    </StackPanel>
    <DataGrid x:Name="LogonGrid" IsReadOnly="True" AutoGenerateColumns="False" HeadersVisibility="Column"
              CanUserAddRows="False" SelectionMode="Single" GridLinesVisibility="Horizontal"
              FontFamily="Consolas" VerticalScrollBarVisibility="Auto"
              Background="{DynamicResource WinBg}" RowBackground="{DynamicResource WinBg}" AlternatingRowBackground="{DynamicResource AltRowBg}"
              BorderBrush="{DynamicResource PanelBorder}" HorizontalGridLinesBrush="{DynamicResource GridLine}">
      <DataGrid.Columns>
        <DataGridTextColumn Header="Logon Time"   Binding="{Binding Display_Time}"    Width="150"/>
        <DataGridTextColumn Header="User"         Binding="{Binding Display_User}"    Width="210"/>
        <DataGridTextColumn Header="Type"         Binding="{Binding Display_Type}"    Width="140"/>
        <DataGridTextColumn Header="Session"      Binding="{Binding Display_Session}" Width="70"/>
        <DataGridTextColumn Header="Logon Server" Binding="{Binding Display_Server}"  Width="130"/>
        <DataGridTextColumn Header="UPN"          Binding="{Binding Display_Upn}"     Width="*"/>
      </DataGrid.Columns>
    </DataGrid>
  </DockPanel>
</Window>
"@

    $logonWindow = [System.Windows.Markup.XamlReader]::Parse( $logonXaml )
    if( $iconBase64 ) { $ico = Convert-Base64ToImageSource -base64 $iconBase64 ; if( $ico ) { $logonWindow.Icon = $ico } ; Set-TaskbarIcon -win $logonWindow -base64 $iconBase64 }
    $logonWindow.Owner = $owner
    Set-WindowTheme -win $logonWindow -dark $script:darkMode   ## follows the options window's current theme
    $logonGrid = $logonWindow.FindName( 'LogonGrid' )
    $logonGrid.ItemsSource = $rows

    ## only enable Run once a logon is selected
    $logonGrid.add_SelectionChanged( { param( $s , $e ) ([System.Windows.Window]::GetWindow( $s )).FindName( 'RunLogonButton' ).IsEnabled = ( $null -ne $s.SelectedItem ) } )

    $logonWindow.FindName( 'CloseLogonButton' ).add_Click( { param( $s , $e ) ([System.Windows.Window]::GetWindow( $s )).Close() } )

    ## double-clicking a row is a shortcut for selecting it and clicking Run
    $logonGrid.AddHandler( [System.Windows.Controls.Control]::MouseDoubleClickEvent , [System.Windows.Input.MouseButtonEventHandler]{
        param( $s , $e )
        $runButton = ([System.Windows.Window]::GetWindow( $s )).FindName( 'RunLogonButton' )
        if( $runButton.IsEnabled ) { $runButton.RaiseEvent( [System.Windows.RoutedEventArgs]::new( [System.Windows.Controls.Button]::ClickEvent ) ) }
    } )

    $logonWindow.FindName( 'RunLogonButton' ).add_Click( {
        param( $s , $e )
        $w = [System.Windows.Window]::GetWindow( $s )
        $sel = $w.FindName( 'LogonGrid' ).SelectedItem
        if( $null -eq $sel ) { return }

        [int]$before = 0 ; [int]$after = 0
        if( -not [int]::TryParse( ([string]$w.FindName( 'TxtBefore' ).Text).Trim() , [ref]$before ) -or
            -not [int]::TryParse( ([string]$w.FindName( 'TxtAfter'  ).Text).Trim() , [ref]$after )  -or
            $before -lt 0 -or $after -lt 0 )
        {
            [void][System.Windows.MessageBox]::Show( $w , 'Enter whole numbers (0 or more) for the seconds before and after the logon.' , 'Logon sessions' , 'OK' , 'Warning' )
            return
        }

        $w.Tag = @{
            logonOf       = [string]$sel.Username
            logonAround   = $sel.LoginTimeRaw.ToString( 'o' )   ## exact session time -> -logonAround picks this logon for the user
            beforeSeconds = $before
            afterSeconds  = $after
        }
        $w.DialogResult = $true
        $w.Close()
    } )

    [void]$logonWindow.ShowDialog()
    if( $logonWindow.Tag -is [System.Collections.IDictionary] ) { $logonWindow.Tag } else { $null }
}

## Prompt for the credential used to read event logs and for the remote sessions, plus whether those sessions use SSL and skip certificate checks.
## $current and the result are hashtables of { Credential ; UseSSL ; SkipCertificateChecks }. Returns 'clear' if Clear was pressed, or $null if cancelled.
## Done in WPF rather than Get-Credential as this runspace has no host to prompt with, and so it follows the theme.
function Show-CredentialWindow( $owner , [hashtable]$current )
{
    $credentialXaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Event log credential" Width="420" SizeToContent="Height" ResizeMode="NoResize" WindowStartupLocation="CenterOwner"
        ShowInTaskbar="False" Background="{DynamicResource WinBg}" TextElement.Foreground="{DynamicResource Fg}">
  <Window.Resources>
$themeXaml
  </Window.Resources>
  <Grid Margin="12">
    <Grid.ColumnDefinitions>
      <ColumnDefinition Width="Auto"/>
      <ColumnDefinition Width="*"/>
    </Grid.ColumnDefinitions>
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>
    <TextBlock Grid.ColumnSpan="2" TextWrapping="Wrap" Margin="0,0,0,10"
       Text="Credential passed to Get-WinEvent to read the event logs and used for the remote sessions to other computers. Clear removes these settings so the current user is used."/>
    <TextBlock Grid.Row="1" Text="User name" VerticalAlignment="Center" Margin="0,0,10,6"/>
    <TextBox x:Name="TxtCredUser" Grid.Row="1" Grid.Column="1" Margin="0,0,0,6" ToolTip="domain\user or user@domain. Leave blank to use the current user with the options below"/>
    <TextBlock Grid.Row="2" Text="Password" VerticalAlignment="Center" Margin="0,0,10,0"/>
    <PasswordBox x:Name="PwdCred" Grid.Row="2" Grid.Column="1"/>
    <StackPanel Grid.Row="3" Grid.Column="1" Orientation="Horizontal" Margin="0,10,0,0">
      <CheckBox x:Name="ChkUseSSL" Content="Use SSL" VerticalAlignment="Center"
                ToolTip="Remote PowerShell and CIM sessions use WinRM over HTTPS (port 5986) - passed to New-PSSession as -UseSSL. Get-WinEvent is not affected"/>
      <CheckBox x:Name="ChkSkipCertChecks" Content="Skip certificate checks" Margin="16,0,0,0" VerticalAlignment="Center" IsEnabled="False"
                ToolTip="Do not check the certificate's issuer, name or revocation - passed to New-PSSession via New-PSSessionOption -SkipCACheck -SkipCNCheck -SkipRevocationCheck"/>
    </StackPanel>
    <StackPanel Grid.Row="4" Grid.ColumnSpan="2" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,14,0,0">
      <Button x:Name="CredOkButton" Content="OK" Width="80" Height="28" IsDefault="True"/>
      <Button x:Name="CredClearButton" Content="Clear" Width="80" Height="28" Margin="8,0,0,0"/>
      <Button x:Name="CredCancelButton" Content="Cancel" Width="80" Height="28" Margin="8,0,0,0" IsCancel="True"/>
    </StackPanel>
  </Grid>
</Window>
"@
    $credentialWindow = [System.Windows.Markup.XamlReader]::Parse( $credentialXaml )
    $credentialWindow.Owner = $owner
    if( $owner.Icon ) { $credentialWindow.Icon = $owner.Icon }
    Set-WindowTheme -win $credentialWindow -dark $script:darkMode

    $userBox       = $credentialWindow.FindName( 'TxtCredUser' )
    $passwordBox   = $credentialWindow.FindName( 'PwdCred' )
    $useSSLBox     = $credentialWindow.FindName( 'ChkUseSSL' )
    $skipChecksBox = $credentialWindow.FindName( 'ChkSkipCertChecks' )
    ## skipping certificate checks only means anything over SSL
    $useSSLBox.add_Checked(   { $skipChecksBox.IsEnabled = $true } )
    $useSSLBox.add_Unchecked( { $skipChecksBox.IsEnabled = $false ; $skipChecksBox.IsChecked = $false } )
    if( $current )
    {
        if( $current.Credential ) { $userBox.Text = $current.Credential.UserName }
        $useSSLBox.IsChecked     = [bool]$current.UseSSL
        $skipChecksBox.IsChecked = [bool]$current.SkipCertificateChecks
    }

    $credentialWindow.FindName( 'CredOkButton' ).add_Click( {
        [string]$user = $userBox.Text.Trim()
        if( -Not $user -and -Not $useSSLBox.IsChecked )
        {
            [void][System.Windows.MessageBox]::Show( $credentialWindow , 'Enter a user name or tick Use SSL, or press Clear to use the current user.' , 'Event log credential' , 'OK' , 'Warning' )
            $userBox.Focus()
            return
        }
        $credentialWindow.Tag = @{
            Credential            = $(if( $user ) { New-Object -TypeName System.Management.Automation.PSCredential -ArgumentList $user , $passwordBox.SecurePassword })
            UseSSL                = [bool]$useSSLBox.IsChecked
            SkipCertificateChecks = [bool]( $useSSLBox.IsChecked -and $skipChecksBox.IsChecked )
        }
        $credentialWindow.DialogResult = $true
    } )
    $credentialWindow.FindName( 'CredClearButton' ).add_Click( {
        $credentialWindow.Tag = 'clear'
        $credentialWindow.DialogResult = $true
    } )
    $credentialWindow.add_ContentRendered( { if( $userBox.Text ) { $passwordBox.Focus() } else { $userBox.Focus() } } )

    if( $credentialWindow.ShowDialog() ) { $credentialWindow.Tag } else { $null }
}

## put the Credential dialog's choices into the parameters the script is re-run with
function Add-RemoteOptions( [hashtable]$parameters )
{
    if( $script:remoteOptions )
    {
        if( $script:remoteOptions.Credential )            { $parameters.credential = $script:remoteOptions.Credential }
        if( $script:remoteOptions.UseSSL )                { $parameters.useSSL = $true }
        if( $script:remoteOptions.SkipCertificateChecks ) { $parameters.skipCertificateChecks = $true }
    }
}

$window = [System.Windows.Markup.XamlReader]::Parse( $xaml.Replace( '<!-- THEME STYLES - the styles shared with the tree window are put here in code -->' , $themeXaml ) )
if( $iconBase64 ) { $ico = Convert-Base64ToImageSource -base64 $iconBase64 ; if( $ico ) { $window.Icon = $ico } ; Set-TaskbarIcon -win $window -base64 $iconBase64 }   ## bubbling test tube icon in the taskbar

## Dark mode - same setting, and registry value, as the process tree window. The button says which mode it switches to
Set-WindowTheme -win $window -dark $script:darkMode
$darkModeButton = $window.FindName( 'DarkModeButton' )
$darkModeButton.Content = $(if( $script:darkMode ) { 'Light mode' } else { 'Dark mode' })
$darkModeButton.add_Click( {
    param( $s , $e )
    $script:darkMode = -Not $script:darkMode
    Set-WindowTheme -win $window -dark $script:darkMode
    Set-DarkModePreference -dark $script:darkMode   ## remember the choice for next time, and for the tree window
    $s.Content = $(if( $script:darkMode ) { 'Light mode' } else { 'Dark mode' })
} )

## Credential for Get-WinEvent and the remote sessions, and whether those use SSL / skip certificate checks - when set, the button
## shows them and they are returned as -credential, -useSSL and -skipCertificateChecks
$script:remoteOptions = $null
$window.FindName( 'CredentialButton' ).add_Click( {
    param( $s , $e )
    $chosen = Show-CredentialWindow -owner $window -current $script:remoteOptions
    if( $null -eq $chosen ) { return }   ## cancelled so leave as it was
    if( $chosen -is [hashtable] )
    {
        $script:remoteOptions = $chosen
        [string]$who = $(if( $chosen.Credential ) { $chosen.Credential.UserName } else { 'current user' })
        [string]$how = $(if( $chosen.SkipCertificateChecks ) { ' (SSL, no cert checks)' } elseif( $chosen.UseSSL ) { ' (SSL)' })
        $s.Content    = New-Object -TypeName System.Windows.Controls.TextBlock -Property @{ Text = "Credential: $who$how" ; TextTrimming = 'CharacterEllipsis' }   ## a long name is trimmed rather than squashing the Run button
        $s.FontWeight = [System.Windows.FontWeights]::Bold
        $s.ToolTip    = "Get-WinEvent and the remote sessions will run as $who$how. Click to change or clear it"
    }
    else   ## cleared
    {
        $script:remoteOptions = $null
        $s.Content    = 'Credential...'
        $s.FontWeight = [System.Windows.FontWeights]::Normal
        $s.ToolTip    = 'Set a credential for reading the event logs and for remote sessions, and whether remote sessions use SSL'
    }
} )

## sensible defaults that depend on "now" (set in code so the XAML can stay static)
$window.FindName( 'DpStart' ).SelectedDate = ( Get-Date ).Date
$window.FindName( 'DpEnd'   ).SelectedDate = ( Get-Date ).Date
$window.FindName( 'TxtEndTime' ).Text      = ( Get-Date -Format 'HH:mm:ss' )
$window.FindName( 'TxtComputers' ).Text    = $env:COMPUTERNAME

$coffeeImage = $window.FindName( 'CoffeeImage' )
if( $coffeeImage ) { $img = Convert-Base64ToImageSource -base64 $coffeeBase64 ; if( $img ) { $coffeeImage.Source = $img } }
$window.FindName( 'CoffeeButton' ).add_Click( { param( $s , $e ) $e.Handled = $true ; try { Start-Process -FilePath 'https://www.buymeacoffee.com/guyrleech' -Verb Open } catch {} } )

## Logins - list interactive logon sessions; picking one (with seconds before/after) runs the script against that logon,
## honouring the output mode chosen above. Closes the options window so the main script re-runs with these parameters.
$window.FindName( 'LoginsButton' ).add_Click( {
    param( $s , $e )
    $logon = Show-LogonSessionsWindow -owner $window
    if( $null -eq $logon ) { return }   ## cancelled / closed without choosing

    $r = @{
        logonOf       = $logon.logonOf
        logonAround   = $logon.logonAround
        beforeSeconds = $logon.beforeSeconds
        afterSeconds  = $logon.afterSeconds
    }
    ## honour the chosen output mode (grid view is the default and adds nothing)
    if(     $window.FindName( 'RbTreeView' ).IsChecked ) { $r.treeView = $true }
    elseif( $window.FindName( 'RbSummary' ).IsChecked )  { $r.summary = $true }
    elseif( $window.FindName( 'RbGrid' ).IsChecked )     { }
    else                                                 { $r.treeWindow = $true }
    Add-RemoteOptions -parameters $r

    $window.Tag = $r
    $window.DialogResult = $true
    $window.Close()
} )

$window.FindName( 'BrowseLoadButton' ).add_Click( {
    param( $s , $e )
    $dialog = New-Object Microsoft.Win32.OpenFileDialog
    $dialog.Title = 'Open a saved process tree' ; $dialog.Filter = 'Process tree (*.json)|*.json|All files (*.*)|*.*'
    if( $dialog.ShowDialog() -eq $true ) { $window.FindName( 'TxtLoadFile' ).Text = $dialog.FileName ; $window.FindName( 'RbLoad' ).IsChecked = $true }
} )
## events from a clixml file rather than an event log - computers come from the file so that box is disabled, and as the
## default time range of today is unlikely to suit events exported earlier, Between is changed to All (which can be changed back)
$window.FindName( 'RbClixml' ).add_Checked( {
    param( $s , $e )
    $computersBox = $window.FindName( 'TxtComputers' )
    $computersBox.IsEnabled = $false
    $computersBox.ToolTip   = 'Not used for a clixml file - the computers are taken from the events in the file'
    if( $window.FindName( 'RbBetween' ).IsChecked ) { $window.FindName( 'RbAll' ).IsChecked = $true }
} )
$window.FindName( 'RbClixml' ).add_Unchecked( {
    param( $s , $e )
    $computersBox = $window.FindName( 'TxtComputers' )
    $computersBox.IsEnabled = $true
    $computersBox.ToolTip   = $null
} )
## typing or pasting a file name chooses the clixml option
$window.FindName( 'TxtClixmlFile' ).add_TextChanged( {
    param( $s , $e )
    if( $s.Text.Trim() ) { $window.FindName( 'RbClixml' ).IsChecked = $true }
} )
$window.FindName( 'BrowseClixmlButton' ).add_Click( {
    param( $s , $e )
    $dialog = New-Object Microsoft.Win32.OpenFileDialog
    $dialog.Title = 'Open events exported with Export-Clixml' ; $dialog.Filter = 'Clixml (*.clixml;*.xml)|*.clixml;*.xml|All files (*.*)|*.*'
    if( $dialog.ShowDialog() -eq $true ) { $window.FindName( 'TxtClixmlFile' ).Text = $dialog.FileName ; $window.FindName( 'RbClixml' ).IsChecked = $true }
} )
$window.FindName( 'BrowseOutputButton' ).add_Click( {
    param( $s , $e )
    $dialog = New-Object Microsoft.Win32.SaveFileDialog
    $dialog.Title = 'Save results to' ; $dialog.Filter = 'CSV (*.csv)|*.csv|All files (*.*)|*.*' ; $dialog.DefaultExt = '.csv'
    if( $dialog.ShowDialog() -eq $true ) { $window.FindName( 'TxtOutputFile' ).Text = $dialog.FileName }
} )

$window.FindName( 'RunButton' ).add_Click( {
    param( $s , $e )
    $r = @{}

    ## time range
    if(     $window.FindName( 'RbSinceBoot' ).IsChecked ) { $r.sinceBoot = $true }
    elseif( $window.FindName( 'RbLast' ).IsChecked )
    {
        [string]$value = $window.FindName( 'TxtLastValue' ).Text.Trim()
        if( $value )
        {
            $units = @( 's' , 'm' , 'h' , 'd' , 'w' )
            [int]$idx = [math]::Max( 0 , $window.FindName( 'CmbLastUnit' ).SelectedIndex )
            $r.last = $value + $units[ $idx ]
        }
    }
    elseif( $window.FindName( 'RbBetween' ).IsChecked )
    {
        $sd = $window.FindName( 'DpStart' ).SelectedDate ; $ed = $window.FindName( 'DpEnd' ).SelectedDate
        [string]$st = $window.FindName( 'TxtStartTime' ).Text.Trim() ; if( -not $st ) { $st = '00:00:00' }
        [string]$et = $window.FindName( 'TxtEndTime' ).Text.Trim()   ; if( -not $et ) { $et = '23:59:59' }
        if( $sd ) { $r.start = ( '{0} {1}' -f $sd.ToString( 'yyyy-MM-dd' ) , $st ) }
        if( $ed ) { $r.end   = ( '{0} {1}' -f $ed.ToString( 'yyyy-MM-dd' ) , $et ) }
    }
    elseif( $window.FindName( 'RbLoad' ).IsChecked )
    {
        [string]$file = $window.FindName( 'TxtLoadFile' ).Text.Trim()
        if( -not $file )
        {
            [void][System.Windows.MessageBox]::Show( 'Choose a JSON file to load, or pick a different time range option.' , 'Get Process Durations' )
            return
        }
        $r.loadFile = $file
    }
    ## "All" adds no time parameter

    ## event source - the live event log adds nothing
    [bool]$fromClixml = [bool]$window.FindName( 'RbClixml' ).IsChecked
    if( $fromClixml )
    {
        [string]$clixmlFile = $window.FindName( 'TxtClixmlFile' ).Text.Trim().Trim( '"' )
        if( -Not $clixmlFile )
        {
            [void][System.Windows.MessageBox]::Show( $window , 'Choose the clixml file of exported events, or pick the event log option.' , 'Get Process Durations' , 'OK' , 'Warning' )
            return
        }
        if( -Not ( Test-Path -LiteralPath $clixmlFile -PathType Leaf ) )
        {
            [void][System.Windows.MessageBox]::Show( $window , "Clixml file `"$clixmlFile`" does not exist." , 'Get Process Durations' , 'OK' , 'Warning' )
            return
        }
        if( $r.ContainsKey( 'loadFile' ) )
        {
            [void][System.Windows.MessageBox]::Show( $window , 'A saved JSON tree cannot be loaded together with a clixml file of events - pick a different time range option or the event log option.' , 'Get Process Durations' , 'OK' , 'Warning' )
            return
        }
        $r.eventClixml = $clixmlFile
    }

    ## output mode (grid view is the default, so it adds nothing)
    if(     $window.FindName( 'RbTreeWindow' ).IsChecked ) { $r.treeWindow = $true }
    elseif( $window.FindName( 'RbTreeView' ).IsChecked )   { $r.treeView = $true }
    elseif( $window.FindName( 'RbSummary' ).IsChecked )    { $r.summary = $true }

    ## filters
    $processNames = Split-List $window.FindName( 'TxtProcessNames' ).Text    ; if( $processNames.Count )    { $r.processNames = $processNames }
    $notProcess   = Split-List $window.FindName( 'TxtNotProcessNames' ).Text ; if( $notProcess.Count )      { $r.notProcessNames = $notProcess }
    $parents      = Split-List $window.FindName( 'TxtParents' ).Text         ; if( $parents.Count )         { $r.parents = $parents }
    $pidList      = Split-List $window.FindName( 'TxtPids' ).Text            ; if( $pidList.Count )         { $r.pids = $pidList }
    [string]$computersText = $window.FindName( 'TxtComputers' ).Text.Trim()
    if( -Not $fromClixml -and $computersText -and $computersText -ne $env:COMPUTERNAME )   ## computers come from the file with clixml
    {
        $computerList = Split-List $computersText ; if( $computerList.Count ) { $r.computers = $computerList }
    }
    [string]$userText = $window.FindName( 'TxtUsername' ).Text.Trim()   ; if( $userText )   { $r.username = $userText }
    [string]$outText  = $window.FindName( 'TxtOutputFile' ).Text.Trim() ; if( $outText )    { $r.outputFile = $outText }

    ## switches
    if( $window.FindName( 'ChkNoStop' ).IsChecked )          { $r.noStop = $true }
    if( $window.FindName( 'ChkNoFileInfo' ).IsChecked )      { $r.noFileInfo = $true }
    if( $window.FindName( 'ChkExcludeSystem' ).IsChecked )   { $r.excludeSystem = $true }
    if( $window.FindName( 'ChkNotSigned' ).IsChecked )       { $r.notSigned = $true }
    if( $window.FindName( 'ChkCrashes' ).IsChecked )         { $r.crashes = $true }
    if( $window.FindName( 'ChkElevated' ).IsChecked )        { $r.elevated = $true }
    if( $window.FindName( 'ChkAllTerminations' ).IsChecked ) { $r.allTerminations = $true }
    if( $window.FindName( 'ChkLogonTimes' ).IsChecked )      { $r.logonTimes = $true }
    if( $window.FindName( 'ChkBootTimes' ).IsChecked )       { $r.bootTimes = $true }
    if( $window.FindName( 'ChkNoGridview' ).IsChecked )      { $r.nogridview = $true }
    Add-RemoteOptions -parameters $r

    $window.Tag = $r
    $window.DialogResult = $true
    $window.Close()
} )

[void]$window.ShowDialog()
if( $window.Tag -is [System.Collections.IDictionary] ) { $window.Tag }
'@

    $result = $null
    $launcherRunspace = [runspacefactory]::CreateRunspace()
    $launcherRunspace.ApartmentState = [System.Threading.ApartmentState]::STA
    $launcherRunspace.ThreadOptions  = [System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
    $launcherRunspace.Open()
    try
    {
        $launcherPowershell = [powershell]::Create()
        $launcherPowershell.Runspace = $launcherRunspace
        [void]$launcherPowershell.AddScript( $launcherScript ).AddArgument( $launcherXaml ).AddArgument( $launcherCoffee ).AddArgument( $LSADefinitions ).AddArgument( $scriptIconBase64 ).AddArgument( $themeXaml ).AddArgument( $themeCode )
        $output = $launcherPowershell.Invoke()
        ForEach( $item in $output ) { if( $item -is [System.Collections.IDictionary] ) { $result = $item } }
        if( $launcherPowershell.Streams.Error.Count )
        {
            ForEach( $launcherError in $launcherPowershell.Streams.Error ) { Write-Warning "Options window: $launcherError" }
        }
    }
    finally
    {
        if( $launcherPowershell ) { $launcherPowershell.Dispose() }
        $launcherRunspace.Close()
        $launcherRunspace.Dispose()
    }

    $result
}

[datetime]$startTime = Get-Date

## With no parameters at all, show the options window and re-run the script with whatever was chosen (an empty choice -
## all defaults - simply falls through to the normal default behaviour below).
if( $PSBoundParameters.Count -eq 0 )
{
    $chosenParameters = Show-LauncherWindow
    if( $null -eq $chosenParameters ) { return }   ## cancelled or closed without running
    if( $chosenParameters.Count -gt 0 )
    {
        [string]$scriptSelf = if( $PSCommandPath ) { $PSCommandPath } else { $MyInvocation.MyCommand.Path }
        if( $scriptSelf )
        {
            & $scriptSelf @chosenParameters        ## re-run with the chosen options
        }
        else
        {
            Write-Warning 'Cannot determine this script''s path to re-run with the chosen options - run it by full path, or pass the parameters directly.'
        }
        return
    }
    ## an empty choice (all defaults) falls through to the normal default behaviour below
}

## Reload a previously saved tree (Save all button) and reproduce the same window - tree, relationships, bars and the
## per-process details - without querying any event logs.
if( $PSBoundParameters.ContainsKey( 'loadFile' ) )
{
    if( -not ( Test-Path -LiteralPath $loadFile -PathType Leaf ) )
    {
        Throw "Saved tree file `"$loadFile`" does not exist"
    }
    try
    {
        Add-Type -AssemblyName PresentationFramework , PresentationCore , WindowsBase -ErrorAction Stop
    }
    catch
    {
        Throw "Unable to load WPF to show the saved tree - $_"
    }
    $savedTree = Get-Content -LiteralPath $loadFile -Raw | ConvertFrom-Json
    if( $savedTree.Format -ne 'GetProcessDurations.TreeWindow' )
    {
        Throw "`"$loadFile`" is not a process tree file saved by this script"
    }
    [array]$savedRootNodes = Build-SavedTreeNodes -savedNodes $savedTree.Nodes
    Show-ProcessTreeWindow -Processes @() -PrebuiltRootNodes $savedRootNodes -HeaderOverride ([string]$savedTree.HeaderText) -Title ([string]$savedTree.Title)
    return
}

if( $enable -and $disable )
{
    Throw 'Cannot enable and disable in same call'
}

if( $summary -and $noFileInfo )
{
    Throw 'Cannot specify -noFileInfo with -summary'
}

if( $notSigned -and $noFileInfo )
{
    Throw 'Cannot specify -notSigned with -noFileInfo'
}

if( $enable -or $disable )
{
    [hashtable]$requiredAuditEvents = @{
        'Process Creation'    = '0cce922b-69ae-11d9-bed3-505054503030'
        'Process Termination' = '0cce922c-69ae-11d9-bed3-505054503030'
    }

    [string]$state = $(if( $enable ) { 'Enable' } else { 'Disable' })

    [int]$errors = 0

    ForEach( $requiredAuditEvent in $requiredAuditEvents.GetEnumerator() )
    {
        $process = Start-Process -FilePath auditpol.exe -ArgumentList "/set /subcategory:{$($requiredAuditEvent.Value)} /success:$state" -Wait -WindowStyle Hidden -PassThru
        if( -Not $process -or $process.ExitCode )
        {
            Write-Error "Error running auditpol.exe to set $($requiredAuditEvent.Name) auditing to $state - error $($process|Select-Object -ExpandProperty ExitCode)"
            $errors++
        }
    }

    if( $enable )
    {
        [void](New-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System\Audit' -Name 'ProcessCreationIncludeCmdLine_Enabled' -Value 1 -PropertyType 'DWord' -Force)
    }

    Exit $errors
}

if( $PSBoundParameters[ 'last' ] -and ( $PSBoundParameters[ 'start' ] -or $PSBoundParameters[ 'end' ] -or $PSBoundParameters[ 'sinceBoot' ] ) )
{
    Throw "Cannot use -last when -start, -sinceboot or -end are also specified"
}

if( $PSBoundParameters[ 'nostop' ] -and $PSBoundParameters[ 'crashes' ] )
{
    Throw "Cannot use -nostop and -crashes"
}

## When -eventClixml is used these hold the imported (deserialized) event records; $null means "query the live / saved event log as normal"
$script:clixmlEvents = $null

<#
.SYNOPSIS
    Filter imported clixml event records the same way Get-WinEvent -FilterHashtable would, so the rest of the script can treat them like a live query
#>
function Select-ClixmlEvents
{
    param(
        [hashtable]$FilterHashtable ,
        [switch]$Oldest ,
        [int]$MaxEvents = 0 ,
        [string]$Computer
    )

    $results = $script:clixmlEvents

    if( $FilterHashtable -and $FilterHashtable.ContainsKey( 'Id' ) )
    {
        [int[]]$ids = @( $FilterHashtable[ 'Id' ] )
        $results = @( $results.Where( { $_.Id -in $ids } ) )
    }
    if( $FilterHashtable -and $FilterHashtable[ 'StartTime' ] )
    {
        [datetime]$startTime = $FilterHashtable[ 'StartTime' ]
        $results = @( $results.Where( { $_.TimeCreated -ge $startTime } ) )
    }
    if( $FilterHashtable -and $FilterHashtable[ 'EndTime' ] )
    {
        [datetime]$endTime = $FilterHashtable[ 'EndTime' ]
        $results = @( $results.Where( { $_.TimeCreated -le $endTime } ) )
    }
    if( -Not [string]::IsNullOrEmpty( $Computer ) )
    {
        $results = @( $results.Where( { $_.MachineName -eq $Computer -or ( $_.MachineName -split '\.' )[0] -eq $Computer } ) )
    }

    ## Get-WinEvent returns newest first by default, oldest first with -Oldest
    if( $Oldest )
    {
        $results = @( $results | Sort-Object -Property TimeCreated )
    }
    else
    {
        $results = @( $results | Sort-Object -Property TimeCreated -Descending )
    }

    if( $MaxEvents -gt 0 )
    {
        $results = @( $results | Select-Object -First $MaxEvents )
    }

    $results
}

## -credential is splatted into Get-WinEvent and used to create the remote sessions below. It is not put in $remoteParam as that
## is also what says a computer is remote, and Get-CimInstance -ComputerName has no -Credential
[hashtable]$credentialParam = @{}
if( $credential )
{
    $credentialParam.Add( 'Credential' , $credential )
}

## One PowerShell session and one CIM session per remote computer, created when first needed and closed once all computers
## have been processed, so that the file info, process and CIM queries reuse one connection, authenticated with -credential
## if given, rather than connecting again for every call (Get-FileInfo makes up to 3 per new executable)
[hashtable]$remoteSessions = @{}

## -useSSL and -skipCertificateChecks for the remote sessions (WinRM). Not for Get-WinEvent, which uses RPC rather than WinRM.
## These parameters also go to Invoke-Command if the session can't be created, as it takes the same ones
[hashtable]$psSessionParam = @{} + $credentialParam
[hashtable]$cimSessionParam = @{} + $credentialParam
[hashtable]$cimOptionParam = @{}
if( $useSSL )
{
    $psSessionParam.Add( 'UseSSL' , $true )
    $cimOptionParam.Add( 'UseSsl' , $true )
}
if( $skipCertificateChecks )
{
    if( -Not $useSSL )
    {
        Write-Warning '-skipCertificateChecks only has an effect with -useSSL'
    }
    $psSessionParam.Add( 'SessionOption' , ( New-PSSessionOption -SkipCACheck -SkipCNCheck -SkipRevocationCheck ) )
    $cimOptionParam += @{ SkipCACheck = $true ; SkipCNCheck = $true ; SkipRevocationCheck = $true }
}
if( $cimOptionParam.Count )
{
    $cimSessionParam.Add( 'SessionOption' , ( New-CimSessionOption @cimOptionParam ) )
}

Function Get-RemoteSessionEntry( [string]$computer )
{
    if( -Not ( $entry = $remoteSessions[ $computer ] ) )
    {
        $entry = @{ PSSession = $null ; PSSessionFailed = $false ; CimSession = $null ; CimSessionFailed = $false }
        $remoteSessions.Add( $computer , $entry )
    }
    $entry
}

## Parameters to splat into Invoke-Command for a remote computer - the computer's session, or if that can't be created, the computer name and credential
Function Get-RemoteInvokeParameters( [string]$computer )
{
    $entry = Get-RemoteSessionEntry -computer $computer
    if( $entry.PSSession -and $entry.PSSession.State -ne 'Opened' )   ## e.g. broken by a network glitch so try a new one
    {
        Remove-PSSession -Session $entry.PSSession -ErrorAction SilentlyContinue
        $entry.PSSession = $null
    }
    if( -Not $entry.PSSession -and -Not $entry.PSSessionFailed )
    {
        try
        {
            $entry.PSSession = New-PSSession -ComputerName $computer -ErrorAction Stop @psSessionParam
            Write-Verbose "Created remote session to $computer"
        }
        catch
        {
            $entry.PSSessionFailed = $true   ## only warn once per computer
            Write-Warning "Failed to create a remote session to $computer so commands will connect separately : $_"
        }
    }
    if( $entry.PSSession )
    {
        @{ Session = $entry.PSSession }
    }
    else
    {
        @{ ComputerName = $computer } + $psSessionParam
    }
}

## Parameters to splat into Get-CimInstance - nothing for the local computer, else the computer's CIM session, or its name if that can't be created
Function Get-RemoteCimParameters( [hashtable]$remoteParam )
{
    if( -Not $remoteParam.Count )
    {
        return @{}
    }
    [string]$computer = $remoteParam[ 'ComputerName' ]
    $entry = Get-RemoteSessionEntry -computer $computer
    if( -Not $entry.CimSession -and -Not $entry.CimSessionFailed )
    {
        try
        {
            $entry.CimSession = New-CimSession -ComputerName $computer -ErrorAction Stop @cimSessionParam
            Write-Verbose "Created CIM session to $computer"
        }
        catch
        {
            $entry.CimSessionFailed = $true
            Write-Warning "Failed to create a CIM session to $computer so CIM queries will connect separately$(if( $cimSessionParam.Count ) { ' without -credential / -useSSL' }) : $_"
        }
    }
    if( $entry.CimSession )
    {
        @{ CimSession = $entry.CimSession }
    }
    else
    {
        @{ ComputerName = $computer }
    }
}

Function Remove-RemoteSessions
{
    ForEach( $entry in $remoteSessions.Values )
    {
        if( $entry.PSSession )  { Remove-PSSession -Session $entry.PSSession -ErrorAction SilentlyContinue }
        if( $entry.CimSession ) { Remove-CimSession -CimSession $entry.CimSession -ErrorAction SilentlyContinue }
    }
    $remoteSessions.Clear()
}

<#
.SYNOPSIS
    Single point for getting process events: reads from the imported clixml when -eventClixml was used, otherwise queries the event log via Get-WinEvent
#>
function Get-ProcessEvents
{
    [CmdletBinding()]
    param(
        [hashtable]$RemoteParam = @{} ,
        [hashtable]$FilterHashtable ,
        [switch]$Oldest ,
        [int]$MaxEvents = 0 ,
        [string]$Computer ,
        [switch]$CaptureError    ## when set, the error output of the live query is stored in $script:eventError for the auditing-enabled diagnostics
    )

    if( $null -ne $script:clixmlEvents )
    {
        if( $CaptureError )
        {
            $script:eventError = @()
        }
        Select-ClixmlEvents -FilterHashtable $FilterHashtable -Oldest:$Oldest -MaxEvents $MaxEvents -Computer $Computer
    }
    else
    {
        [hashtable]$params = @{ 'FilterHashtable' = $FilterHashtable ; 'ErrorAction' = 'SilentlyContinue' }
        ForEach( $remoteEntry in $RemoteParam.GetEnumerator() )
        {
            $params[ $remoteEntry.Key ] = $remoteEntry.Value
        }
        if( $Oldest )          { $params[ 'Oldest' ] = $true }
        if( $MaxEvents -gt 0 ) { $params[ 'MaxEvents' ] = $MaxEvents }
        ForEach( $credentialEntry in $script:credentialParam.GetEnumerator() )
        {
            $params[ $credentialEntry.Key ] = $credentialEntry.Value
        }

        $localEventError = $null
        Get-WinEvent @params -ErrorVariable 'localEventError'
        if( $CaptureError )
        {
            $script:eventError = $localEventError
        }
    }
}

[hashtable]$startEventFilter = @{
    'Id' = 4688
}

[int]$secondsAgo = 0

if( -Not [string]::IsNullOrEmpty( $last ) )
{
    ## see what last character is as will tell us what units to work with
    [int]$multiplier = 0
    switch( $last[-1] )
    {
        "s" { $multiplier = 1 }
        "m" { $multiplier = 60 }
        "h" { $multiplier = 3600 }
        "d" { $multiplier = 86400 }
        "w" { $multiplier = 86400 * 7 }
        "y" { $multiplier = 86400 * 365 }
        default { Throw "Unknown multiplier `"$($last[-1])`"" }
    }
    $endDate = Get-Date
    if( $last.Length -le 1 )
    {
        $secondsAgo = $multiplier
    }
    else
    {
        $secondsAgo = ( ( $last.Substring( 0 , $last.Length - 1 ) -as [decimal] ) * $multiplier )
    }

    $startDate = $endDate.AddSeconds( -$secondsAgo )
    $startEventFilter.Add( 'StartTime' , $startDate )
    ## if using event log file so -last is relative to the latest event in the file so -1h means 0700 if latest event is 0800 but we'll calculate this when we process that computer (which is probably local anyway) and change STartTime
}

$closest = $null
if( $PSBoundParameters[ 'logonOf' ] )
{
    if( $computers -and ( $computers.Count -gt 1 -or ( $computers[0] -ne '.' -and $computers[0] -ne $env:COMPUTERNAME ) ) )
    {
        Throw "Cannot use -logonOf with -computers"
    }

    if( -Not ( ([System.Management.Automation.PSTypeName]'Win32.Secure32').Type ) )
    {
        Add-Type -MemberDefinition $LSADefinitions -Name 'Secure32' -Namespace 'Win32' -UsingNamespace System.Text -Debug:$false
    }

    $count = [UInt64]0
    $luidPtr = [IntPtr]::Zero

    [uint64]$ntStatus = [Win32.Secure32]::LsaEnumerateLogonSessions( [ref]$count , [ref]$luidPtr )

    if( $ntStatus )
    {
        Write-Error "LsaEnumerateLogonSessions failed with error $ntStatus"
    }
    elseif( -Not $count )
    {
        Write-Error "No sessions returned by LsaEnumerateLogonSessions"
    }
    elseif( $luidPtr -eq [IntPtr]::Zero )
    {
        Write-Error "No buffer returned by LsaEnumerateLogonSessions"
    }
    else
    {   
        Write-Debug "$count sessions retrieved from LSASS"
        [IntPtr]$iter = $luidPtr
        $earliestSession = $null
        [array]$lsaSessions = @( For ([uint64]$i = 0; $i -lt $count; $i++)
        {
            $sessionData = [IntPtr]::Zero
            $ntStatus = [Win32.Secure32]::LsaGetLogonSessionData( $iter , [ref]$sessionData )

            if( -Not $ntStatus -and $sessionData -ne [IntPtr]::Zero )
            {
                $data = [System.Runtime.InteropServices.Marshal]::PtrToStructure( $sessionData , [type][Win32.Secure32+SECURITY_LOGON_SESSION_DATA] )

                if ($data.PSiD -ne [IntPtr]::Zero)
                {
                    $sid = New-Object -TypeName System.Security.Principal.SecurityIdentifier -ArgumentList $Data.PSiD

                    #extract some useful information from the session data struct
                    [datetime]$loginTime = [datetime]::FromFileTime( $data.LoginTime )
                    $thisUser = [System.Runtime.InteropServices.Marshal]::PtrToStringUni($data.Username.buffer) #get the account name
                    $thisDomain = [System.Runtime.InteropServices.Marshal]::PtrToStringUni($data.LoginDomain.buffer) #get the domain name
                    try
                    { 
                        $secType = [Win32.Secure32+SECURITY_LOGON_TYPE]$data.LogonType
                    }
                    catch
                    {
                        $secType = 'Unknown'
                    }

                    if( -Not $earliestSession -or $loginTime -lt $earliestSession )
                    {
                        $earliestSession = $loginTime
                    }
                    if( $secType -match 'Interactive' )
                    {
                        $authPackage = [System.Runtime.InteropServices.Marshal]::PtrToStringUni($data.AuthenticationPackage.buffer) #get the authentication package
                        $session = $data.Session # get the session number
                        $logonServer = [System.Runtime.InteropServices.Marshal]::PtrToStringUni($data.LogonServer.buffer) #get the logon server
                        $DnsDomainName = [System.Runtime.InteropServices.Marshal]::PtrToStringUni($data.DnsDomainName.buffer) #get the DNS Domain Name
                        $upn = [System.Runtime.InteropServices.Marshal]::PtrToStringUni($data.upn.buffer) #get the User Principal Name

                        [pscustomobject]@{
                            'Sid' = $sid
                            'Username' = $thisUser
                            'Domain' = $thisDomain
                            'Session' = $session
                            'LoginId' = [uint64]( $loginID = [Int64]("0x{0:x8}{1:x8}" -f $data.LoginID.HighPart , $data.LoginID.LowPart) )
                            'LogonServer' = $logonServer
                            'DnsDomainName' = $DnsDomainName
                            'UPN' = $upn
                            'AuthPackage' = $authPackage
                            'SecurityType' = $secType
                            'Type' = $data.LogonType
                            'LoginTime' = [datetime]$loginTime
                        }
                    }
                }
                [void][Win32.Secure32]::LsaFreeReturnBuffer( $sessionData )
                $sessionData = [IntPtr]::Zero
            }
            $iter = $iter.ToInt64() + [System.Runtime.InteropServices.Marshal]::SizeOf([type][Win32.Secure32+LUID])  # move to next pointer
        }) | Sort-Object -Descending -Property 'LoginTime'

        [void]([Win32.Secure32]::LsaFreeReturnBuffer( $luidPtr ))
        $luidPtr = [IntPtr]::Zero

        Write-Verbose "Found $(if( $lsaSessions ) { $lsaSessions.Count } else { 0 }) LSA sessions, earliest session $(if( $earliestSession ) { Get-Date $earliestSession -Format G } else { 'never' })"

        ## Now find the requested session
        if( $PSBoundParameters[ 'logonAround' ] )
        {
            [datetime]$targetLogonTime = Get-Date -Date $logonAround -ErrorAction Stop
        }
        [int]$logonCount = 0

        ForEach( $lsaSession in $lsaSessions )
        {
            if( $lsaSession.Username -eq $logonOf )
            {
                $logonCount++
                if( $PSBoundParameters[ 'logonAround' ] )
                {        
                    if( $closest )
                    {
                        $thisCloseness = [math]::Abs( ( New-TimeSpan -Start $lsaSession.LoginTime -End $targetLogonTime ).TotalSeconds )
                        $otherCloseness = [math]::Abs( ( New-TimeSpan -Start $closest.LoginTime -End $targetLogonTime ).TotalSeconds )
                        if( $thisCloseness -lt $otherCloseness )
                        {
                            $closest = $lsaSession
                        }
                    }
                    elseif( $logonCount -gt $skipLogons )
                    {
                        $closest = $lsaSession
                    }
                }
                elseif( $logonCount -gt $skipLogons ) ## get the last logon for the user
                {
                    $closest = $lsaSession
                    break
                }
            }
        }

        if( $closest )
        {
            Write-Verbose "Using logon for $($closest.Domain)\$($closest.Username) at $(Get-Date -Date $closest.LoginTime -Format G)"
            $startEventFilter.Add( 'StartTime' , $closest.LoginTime.AddSeconds( -$beforeSeconds ) )
            $startEventFilter.Add( 'EndTime' , $closest.LoginTime.AddSeconds( $afterSeconds ) )
        }
        else
        {
            [datetime]$bootTime = Get-CimInstance -ClassName Win32_OperatingSystem | Select-Object -ExpandProperty LastBootupTime
            Throw "Unable to find a logon for $logonOf in $(if( $lsaSessions ) { $lsaSessions.Count } else { 0 }) LSA sessions, earliest session $(if( $earliestSession ) { Get-Date $earliestSession -Format G } else { 'never' }), boot at $(Get-Date -Date $bootTime -Format G)"
        }
    }
}

if( $PSBoundParameters[ 'start' ] )
{
    $startEventFilter.Add( 'StartTime' , (Get-Date -Date $start ))
}
elseif( $PSBoundParameters[ 'sinceBoot' ] )
{
    if( $lastboot = Get-CimInstance -ClassName Win32_operatingsystem | Select-Object -ExpandProperty LastBootupTime )
    {
        $startEventFilter.Add( 'StartTime' , $lastboot )
    }
    else
    {
        Throw "Unable to get last boot time"
    }
}

if( $PSBoundParameters[ 'duration' ] )
{
    if( $PSBoundParameters[ 'end' ] )
    {
        Throw 'Cannot use both -duration and -end'
    }
    if( -Not $startEventFilter[ 'StartTime' ] )
    {
        Throw 'Must specify -start when using -duration'
    }

    [int]$multiplier = 0
    switch( $duration[-1] )
    {
        's' { $multiplier = 1 }
        'm' { $multiplier = 60 }
        'h' { $multiplier = 3600 }
        'd' { $multiplier = 86400 }
        'w' { $multiplier = 86400 * 7 }
        'y' { $multiplier = 86400 * 365 }
        default { Throw "Unknown multiplier `"$($duration[-1])`"" }
    }
    if( $duration.Length -le 1 )
    {
        $secondsDuration = $multiplier
    }
    else
    {
        $secondsDuration = ( ( $duration.Substring( 0 , $duration.Length - 1 ) -as [decimal] ) * $multiplier )
    }
    $startEventFilter.Add( 'EndTime' , ( $startEventFilter[ 'StartTime' ]).AddSeconds( $secondsDuration ))
}
elseif( $PSBoundParameters[ 'end' ] )
{
    $startEventFilter.Add( 'EndTime' , (Get-Date -Date $end ))
}

[bool]$differentUserName = $false

[int]$counter = 0
[int]$index = 0
[hashtable]$fileProperties = @{}
[hashtable]$allSessions = @{}

if( $PSBoundParameters[ 'eventLog' ] )
{
    $startEventFilter.Add( 'Path' , $eventLog )
}
else
{
    $startEventFilter.Add( 'LogName', 'Security' )
}

## If called via scheduled task, arrays aren't passed as arrarys so split back out
if( $processNames -and $processNames.Count -and $processNames[0].IndexOf( ',' ) -ge 0 )
{
    $processNames = $processNames -split ','
}
if( $pids -and $pids.Count -and $pids[0].IndexOf( ',' ) -ge 0 )
{
    [int[]]$pids = [int[]]$pids -split ','
}
else
{
    [int[]]$pids = $pids
}
if( $notProcessNames -and $notProcessNames.Count -and $notProcessNames[0].IndexOf( ',' ) -ge 0 )
{
    $notProcessNames = $notProcessNames -split ','
}
if( $computers -and $computers.Count -and $computers[0].IndexOf( ',' ) -ge 0 )
{
    $computers = $computers -split ','
}
if( $parents -and $parents.Count -and $parents[0].IndexOf( ',' ) -ge 0 )
{
    $parents = $parents -split ','
}
if( $notParents -and $notParents.Count -and $notParents[0].IndexOf( ',' ) -ge 0 )
{
    $notParents = $notParents -split ','
}

## -eventClixml : read previously exported Get-WinEvent records and process them offline instead of querying an event log
if( $PSBoundParameters[ 'eventClixml' ] )
{
    if( $PSBoundParameters[ 'eventLog' ] )
    {
        Throw 'Cannot use both -eventClixml and -eventLog'
    }
    if( -Not ( Test-Path -LiteralPath $eventClixml -PathType Leaf ) )
    {
        Throw "clixml file `"$eventClixml`" does not exist"
    }

    Write-Verbose -Message "$(Get-Date -Format G): importing events from clixml `"$eventClixml`""
    try
    {
        $script:clixmlEvents = @( Import-Clixml -LiteralPath $eventClixml )
    }
    catch
    {
        Throw "Failed to import clixml file `"$eventClixml`" : $_"
    }

    if( -Not $script:clixmlEvents -or $script:clixmlEvents.Count -eq 0 )
    {
        Throw "No events were imported from `"$eventClixml`""
    }
    ## sanity check that these look like Get-WinEvent records
    if( $null -eq $script:clixmlEvents[0].PSObject.Properties[ 'TimeCreated' ] -or $null -eq $script:clixmlEvents[0].PSObject.Properties[ 'Properties' ] )
    {
        Throw "`"$eventClixml`" does not look like exported Get-WinEvent output (events have no TimeCreated / Properties)"
    }

    Write-Verbose -Message "$(Get-Date -Format G): imported $($script:clixmlEvents.Count) events from clixml"

    ## report on the machine(s) that produced the events rather than the local machine
    [string[]]$clixmlMachines = @( $script:clixmlEvents | Select-Object -ExpandProperty MachineName -Unique | ForEach-Object { ( $_ -split '\.' )[0] } | Where-Object { -Not [string]::IsNullOrEmpty( $_ ) } | Select-Object -Unique )
    if( $clixmlMachines -and $clixmlMachines.Count )
    {
        if( $PSBoundParameters[ 'computers' ] )
        {
            Write-Warning "Ignoring -computers because -eventClixml was specified; using machine(s) from the file: $($clixmlMachines -join ', ')"
        }
        $computers = $clixmlMachines
    }
}

try   ## the loop body is not indented for this so that it stays as it was
{
[array]$processes = @( ForEach( $computer in $computers )
{
    if( $computer -eq '.' )
    {
        $computer = $env:COMPUTERNAME
    }

    $counter++
    Write-Verbose "Checking $counter / $($computers.Count ) : $computer"
    
    [string]$machineAccount = $computer + '$'

    [hashtable]$remoteParam = @{}
    ## When reading from clixml we never query the remote machine, so keep remoteParam empty even though the event machine differs from the local one
    if( $null -eq $script:clixmlEvents -and $computer -ne '.' -and $computer -ne $env:COMPUTERNAME )
    {
        $remoteParam.Add( 'ComputerName' , $computer )
    }

    [hashtable]$systemAccounts = @{}

    ## if cross referencing to crashes, get that data (not available when reading events offline from clixml)
    [array]$processCrashes = $null
    if( $PSBoundParameters[ 'crashes' ] -and $null -ne $script:clixmlEvents )
    {
        Write-Warning 'Ignoring -crashes because crash events are not available when reading from -eventClixml'
    }
    elseif( $PSBoundParameters[ 'crashes' ] )
    {
        [hashtable]$crashParameters = @{ 'Providername' = 'Windows Error Reporting' ; Id = 1001 }
        if( $startEventFilter[ 'StartTime' ] )
        {
            $crashParameters.Add( 'StartTime' , $startEventFilter.StartTime )
        }
        if( $startEventFilter[ 'EndTime' ] )
        {
            $crashParameters.Add( 'EndTime' , $startEventFilter.EndTime )
        }
        $processCrashes = @( Get-WinEvent @credentialParam -FilterHashtable $crashParameters -ErrorAction SilentlyContinue | Where-Object { -Not $_.processNames -or -Not $_.processNames.Count -or [system.io.path]::GetFileNameWithoutExtension( $_.Properties[5].Value ) -in $processNames } )

        Write-Verbose "Got $($processCrashes.Count) process crashes on $computer"
    }

    ## If using a saved event log file or clixml and -last then we need to get the date of the newest event as -last will be relative to that
    if( $PSBoundParameters[ 'last' ] -and ( $PSBoundParameters[ 'eventLog' ] -or $PSBoundParameters[ 'eventClixml' ] ) )
    {
        ## Remove start time from hash table
        $startEventFilter.Remove( 'StartTime' )
        $latestEventHere = Get-ProcessEvents -RemoteParam $remoteParam -FilterHashtable $startEventFilter -MaxEvents 1 -Computer $computer
        if( $latestEventHere )
        {
            $startEventFilter.Add( 'StartTime' , $latestEventHere.TimeCreated.AddSeconds( - $secondsAgo ) )
        }
    }

    ## Get Oldest event before we filter on date so can report oldest
    Write-Verbose -Message "$(Get-Date -Format G): getting oldest start event"
    $earliestEvent = $null
    $earliestEventHere = Get-ProcessEvents -RemoteParam $remoteParam -FilterHashtable $startEventFilter -Oldest -MaxEvents 1 -Computer $computer
    if( -Not $earliestEvent -or $earliestEventHere -lt $earliestEvent )
    {
        $earliestEvent = $earliestEventHere
    }
    
    if( $earliestEvent )
    {
        Write-Verbose -Message "$(Get-Date -Format G): earliest event is $(Get-Date -Date $earliestEvent.TimeCreated -Format G)"
    }
    else
    {
        Write-Warning -Message "Got no events"
    }

    [hashtable]$logons = @{}
    if( $logonTimes -or $listSessions )
    {
        [hashtable]$cimParam = Get-RemoteCimParameters -remoteParam $remoteParam   ## the computer's CIM session if remote
        [array]$loggedOnUsers = @( Get-CimInstance @cimParam -Classname win32_loggedonuser )
        ## get logons so we can cross reference to the id of the logon
        Get-CimInstance @cimParam -Classname win32_logonsession -Filter "LogonType='10' or LogonType='12' or LogonType='2' or LogonType='11'" | ForEach-Object `
        {
            $session = $_
            [array]$users = @( $loggedOnUsers.Where( { $_.Dependent -match "`"$($session.LogonId)`"" } ) | . { Process `
            {
                if( $_.Antecedent -match 'Name = "(.*)", Domain = "(.*)"' )
                {
                    [pscustomobject]@{ 'LogonTime' = $session.StartTime ; 'Domain' = $Matches[2] ; 'UserName' = $Matches[1] ; 'Computer' = $computer }
                }
                else
                {
                    Write-Warning "Unexpected antecedent format `"$($_.Antecedent)`""
                }
            }})
            if( $users -and $users.Count )
            {
                $logons.Add( $session.LogonId , $users )
            }
        }
    }

    if( $listSessions )
    {
        $allSessions += $logons
    }
    else
    {
        $eventError = $null
        $error.Clear()
        [int]$multiplePids = 0

        [hashtable]$endEvents = @{}
        if( -Not $noStop -and -Not $summary )
        {
            [hashtable]$stopEventFilter = $startEventFilter.Clone()
            $stopEventFilter[ 'Id' ] = 4689

            ## if -allTerminations specified, we'll trawl the event log until now to ensure we get the process end event if its there
            if( $allTerminations -and $stopEventFilter.ContainsKey( 'EndTime' ) )
            {
                $stopEventFilter.Remove( 'EndTime' )
            }

            Write-Verbose -Message "$(Get-Date -Format G): getting termination events"

            Get-ProcessEvents -RemoteParam $remoteParam -FilterHashtable $stopEventFilter -Oldest -Computer $computer | . { Process `
            {
                $event = $_
                if( ( -Not $PSBoundParameters[ 'username' ] -or $event.Properties[ $endSubjectUserName ].Value -match $username ) )
                {
                    [bool]$include = $true
                    if( $PSBoundParameters[ 'processNames' ] -and $processNames.Count )
                    {
                        $include = $false
                        ForEach( $processName in $processNames )
                        {
                            if( $event.Properties[ 6 ].Value -match $processName )
                            {
                                $include = $true
                                break
                            }
                        }
                    }
                    if( $pids -and $pids.Count )
                    {
                        $include = $pids -contains $event.Properties[ 5 ].Value 
                    }
                    if( $PSBoundParameters[ 'notProcessNames' ] -and $notProcessNames.Count )
                    {
                        if( -Not $processNames -or -Not $processNames.Count )
                        {
                            $include = $true
                        }
                        ForEach( $notProcessName in $notProcessNames )
                        {
                            if( $event.Properties[ 6 ].Value -match $notProcessName )
                            {
                                $include = $false
                                break
                            }
                        }
                    }
                    if( $include )
                    {
                        try
                        {
                            $endEvents.Add( $event.Properties[ $endProcessId ].Value -as [int] , $event )
                        }
                        catch
                        {
                            ## already got it so will need to have an array so we can look for the right start time and or user
                            $existing = $endEvents[ [int]$event.Properties[ $endProcessId ].Value ]
                            if( $existing -is [System.Collections.ArrayList] )
                            {
                                [void]($endEvents[ $event.Properties[ $endProcessId ].Value -as [int] ]).Add( $event ) ## appends
                                $multiplePids++
                            }
                            elseif( $existing )
                            {
                                $endEvents[ [int]$event.Properties[ $endProcessId ].Value ] = [System.Collections.ArrayList]@( $existing , $event ) ## oldest first
                            }
                            else
                            {
                                Throw $_
                            }
                        }
                    }
                    else
                    {
                        Write-Verbose "Excluding Pid $($event.Properties[ $endProcessId ].Value) stop event"
                    }
                }
            }}
        }

        Write-Verbose "Got $($endEvents.Count) + $multiplePids end events from $computer"

        [hashtable]$runningProcesses = @{}
        if( $null -ne $script:clixmlEvents )
        {
            ## reading events offline - we cannot (and should not) correlate against live running processes on another machine at another time
            $processes = @()
        }
        elseif( $remoteParam.Count )
        {
            [hashtable]$invokeParam = Get-RemoteInvokeParameters -computer $computer   ## the computer's remote session
            $processes = @( Invoke-Command @invokeParam -ScriptBlock { Get-Process -IncludeUserName } )
        }
        else
        {
            $processes = @( Get-Process -IncludeUserName )
        }

        $bootTime = $null

        ## Don't cache if saved event log not for this machine, and never when reading offline from clixml
        if( $null -eq $script:clixmlEvents -and ( $earliestEventHere -and ( $earliestEventHere.MachineName -eq $computer -or ( $earliestEventHere.MachineName -split '\.' )[0] -eq $computer ) ) )
        {
            ## get the boot time so we can add a column relative to it and also check a process start is after latest boot otherwise LSASS won't have login details for it
            [hashtable]$cimParam = Get-RemoteCimParameters -remoteParam $remoteParam
            $bootTime = Get-CimInstance @cimParam -ClassName Win32_OperatingSystem -ErrorAction SilentlyContinue | Select-Object -ExpandProperty LastBootupTime
    
            ForEach( $process in $processes )
            {
                if( -Not $bootTime -or $process.StartTime -ge $bootTime )
                {
                    $runningProcesses.Add( [int]$process.Id , $process )
                }
            }
        }
        
        Write-Verbose -Message "$(Get-Date -Format G): processing start events"

        ## Find all process starts then we'll look for the corresponding stops
        Get-ProcessEvents -RemoteParam $remoteParam -FilterHashtable $startEventFilter -Oldest -Computer $computer -CaptureError | . { Process `
        {
            $event = $_
            if( ( -Not $username -or $event.Properties[ 1 ].Value -match $username ) -and ( -Not $excludeSystem -or ( $event.Properties[ 1 ].Value -ne $machineAccount `
                -and $event.Properties[ 1 ].Value -ne '-' )) -and ( -Not $elevated -or $event.Properties[ 6 ].Value -eq '%%1937' ) -and ( -Not $pids -or $pids -contains $event.Properties[ 4 ].Value ) )
            {
                [bool]$include = $true
                if( $processNames -and $processNames.Count )
                {
                    $include = $false
                    ForEach( $processName in $processNames )
                    {
                        if( $event.Properties[ 5 ].Value -match $processName )
                        {
                            $include = $true
                            break
                        }
                    }
                }
                <#
                if( $PSBoundParameters[ 'pids' ] -and $pids.Count )
                {
                    $include = $event.Properties[ 6 ].Value -in $pids
                }
                #>
                if( $notProcessNames -and $notProcessNames.Count )
                {
                    if( -Not $processNames -or -Not $processNames.Count )
                    {
                        $include = $true
                    }
                    ForEach( $notProcessName in $notProcessNames )
                    {
                        if( $event.Properties[ 5 ].Value -match $notProcessName )
                        {
                            $include = $false
                            break
                        }
                    }
                }
                if( $include -and $parents -and $parents.Count )
                {
                    $include = $false
                    ForEach( $parent in $parents )
                    {
                        if( $event.Properties[ 13 ].Value -match $parent )
                        {
                            $include = $true
                        }
                        if( $parent -eq '=notself=' -and $event.Properties[ 13 ].Value -eq $event.Properties[ 5 ].Value )
                        {
                            $include = $false
                            break
                        }
                    }
                }
                if( $include -and $notParents -and $notParents.Count )
                {
                    ForEach( $notParent in $notParents )
                    {
                        if( $event.Properties[ 13 ].Value -match $notparent )
                        {
                            $include = $false
                            break
                        }
                        elseif( $notParent -eq '=self=' -and $event.Properties[ 13 ].Value -eq $event.Properties[ 5 ].Value )
                        {
                            $include = $false
                            break
                        }
                    }
                }
                if( $include )
                {
                    [hashtable]$started = @{ 'Start' = $event.TimeCreated ; 'Computer' = $computer }
                    For( $index = 0 ; $index -lt [math]::Min( $startPropertiesMap.Count , $event.Properties.Count ) ; $index++ )
                    {
                        $started.Add( $startPropertiesMap[ $index ] , $event.Properties[ $index ].value )
                    }
                    if( $started[ 'SubjectUserName' ] -eq '-' )
                    {
                        ## This query has been found to be very slow (45s) on some systems so only call it if we need to use it
                        if( -Not $systemAccounts -or -Not $systemAccounts.Count )
                        {
                            if( $systemAccountRetries -gt 0 )
                            {
                                [hashtable]$cimParam = Get-RemoteCimParameters -remoteParam $remoteParam
                                Get-CimInstance @cimParam -ClassName win32_SystemAccount | ForEach-Object `
                                {
                                    $systemAccounts.Add( $_.SID , $_.Name )
                                }
                                $systemAccountRetries--
                            }
                            else
                            {
                                Write-Warning -Message "Retry attempts to get system accounts exhausted"
                            }
                        }

                        $started.Set_Item( 'SubjectUserName' , $systemAccounts[ ($event.Properties[ 0 ].Value | Select-Object -ExpandProperty Value) ] )
                        $started.Set_Item( 'SubjectDomainName' , $env:COMPUTERNAME )
                    }

                    ## now find corresponding termination event
                    if( -Not $noStop -and -Not $summary )
                    {
                        $terminate = $endEvents[ [int]$started.NewProcessId ]
                    }
                    else
                    {
                        $terminate = $null
                    }
                    if( $terminate -is [System.Collections.ArrayList] -and $terminate.Count )
                    {
                        ## need to find the right event as have multiple pids but oldest first so pick the first one after the time we need
                        $thisTerminate = $null
                        $index = 0
                        do
                        {
                            try
                            {
                                if( $terminate[$index].TimeCreated -ge $event.TimeCreated -and $terminate[$index].Properties[6].value -eq $event.Properties[5].value )
                                {
                                    $thisTerminate = $terminate[$index]
                                }
                            }
                            catch
                            {
                                Write-Error $_
                            }
                        } while( -Not $thisTerminate -and (++$index) -lt $terminate.Count )

                        if( $thisTerminate )
                        {
                            $terminate.RemoveAt( $index )
                            $terminate = $thisTerminate
                        }
                        else
                        {
                            $terminate = $null
                        }
                    }
                    elseif( $terminate -and ( $terminate.TimeCreated -lt $event.TimeCreated -or $terminate.Properties[6].value -ne $event.Properties[5].value) )## This is not the event you are looking for (because it is prior to the launch)
                    {
                        $terminate = $null
                    }
            
                    [string]$crashed = $null

                    if( $terminate )
                    {
                        if( $processCrashes -and $processCrashes.Count )
                        {
                            # look for crash event within 30 seconds of process exit  m
                            [string]$crashExe = Split-Path -Path $terminate.Properties[6].value -Leaf
                            if( ( $crashEvent = $processCrashes.Where( { $_.TimeCreated -ge $terminate.TimeCreated -and $crashExe -eq $_.Properties[5].Value -and $_.TimeCreated -le $terminate.TimeCreated.AddSeconds( 30 ) } , 1 ) ) -or $terminate.Properties[ $endStatus ].value -match '^0xC' )
                            {
                                $crashed = 'Yes'
                            }
                        }
                        $started += @{
                            'Exit Code' = $terminate.Properties[ $endStatus ].value
                            'End' = $terminate.TimeCreated
                            'Duration' = (New-TimeSpan -Start $event.TimeCreated -End $terminate.TimeCreated | Select-Object -ExpandProperty TotalMilliSeconds) / 1000 
                            'Crashed' = $crashed }
                        ## Tag the terminate event as being used so we can pull out those which aren't later
                        $blah = Add-Member -InputObject $terminate -MemberType NoteProperty -Name StartSeen -Value $started -PassThru
                        if( -Not $blah )
                        {
                            $_
                        }
                        if( $started.SubjectUserSid -ne $terminate.Properties[0].Value -and $null -eq $started.PSObject.Properties[ 'User Name Now' ] )
                        {
                            $differentUsername = $true
                            $started.Add( 'User Name Now' , ( "{0}\{1}" -f $terminate.Properties[2].Value , $terminate.Properties[1].Value ))
                        }
                    }
                    else
                    {
                        $started += @{
                            'Exit Code' = $null
                            'End' = $null
                            'Duration' = $null
                            'Crashed' = 'Unknown' }
                    }


                    if( -Not $crashed -and $started.NewProcessName -match '\\werfault\.exe\W\-p\s*(\d+)' )
                    {
                        ## if werfault then find the pid to the -p argument
                    }

                    [bool]$excluded = $false

                    if( -Not $noFileInfo )
                    {
                        $excluded = Get-FileInfo -started ([ref]$started)
                    }

                    if( -Not $excluded )
                    {
                        if( -Not $terminate -and -Not $PSBoundParameters[ 'eventLog' ] ) ## probably still running
                        {
                            $existing = $runningProcesses[ [int]$started.NewProcessId ]
                            if( $existing )
                            {
                                ## check user running now is same as launched
                                if( $existing.UserName -and $existing.UserName -ne "$($started.SubjectDomainName)\$($started.SubjectUserName)" )
                                {
                                    $differentUserName = $true
                                    $started.Add( 'User Name Now' , $existing.UserName )
                                }
                            }
                            elseif( -Not $noStop -and -Not $summary )
                            {
                                Write-Warning "Cannot find process terminated event for pid $($started.NewProcessId) ($($started.NewProcessName)) started at $(Get-Date -Date $started.start -Format G) and not currently running"
                                ## TODO might it be because it crashed and werfault took over?
                            }
                        }

                        ## check on same computer and logon after last boot othwerwise LSASS won't have it
                        $theLogon = $null
                        if( $logonTimes -and  ( $earliestEventHere -and ( $earliestEventHere.MachineName -eq $computer -or ( $earliestEventHere.MachineName -split '\.' )[0] -eq $computer ) ) -and ( -Not $bootTime -or $started.Start -ge $bootTime ) )
                        {
                            ## get the logon time so we can add a column relative to it
                            $logonTime = $null
                            $thisLogon = $logons[ $started.SubjectLogonId.ToString() ]

                            if( $thisLogon )
                            {
                                if( $thisLogon -is [array] )
                                {
                                    ## Need to find this user
                                    ForEach( $alogon in $thisLogon )
                                    {
                                        if( $started.SubjectDomainName -eq $alogon.Domain -and $started.SubjectUserName -eq $alogon.Username )
                                        {
                                            if( $theLogon )
                                            {
                                                Write-Warning "Multiple logons for same user $($started.SubjectDomainName)\$($started.SubjectUserName)"
                                            }
                                            $theLogon = $alogon
                                        }
                                    }
                                }
                                elseif( $started.SubjectDomainName -eq $thisLogon.Domain -and $started.SubjectUserName -eq $thisLogon.Username )
                                {
                                    $theLogon -eq $thisLogon
                                }
                                if( -Not $theLogon )
                                {
                                    Write-Warning "Couldn't find logon for user $($started.SubjectDomainName)\$($started.SubjectUserName) for process $($started.NewProcessId) started @ $(Get-Date -Date $started.Start -Format G)"
                                }
                                $started.Add( 'Logon Time' , $(if( $theLogon ) { $theLogon.LogonTime } ) )
                                $started.Add( 'After Logon (s)' , $(if( $theLogon ) { New-TimeSpan -Start $theLogon.LogonTime -End $started.Start | Select-Object -ExpandProperty TotalSeconds } ) )
                            }
                        }
                        if( $bootTimes -and $bootTime )
                        {
                            $started.Add( 'After Boot (s)' , $(if( $theLogon ) { New-TimeSpan -Start $bootTime -End $started.Start | Select-Object -ExpandProperty TotalSeconds } ) )
                        }
                        [pscustomobject]$started
                    }
                }
            }
        }}

        ## look at what termination events there were for which we don't have the start event
        ForEach( $endEvent in $endEvents.GetEnumerator() )
        {
            [array]$notSeenStartEvents= @( if( $endEvent.Value.GetType().Name -eq 'ArrayList' )
            {
                $endEvent.Value | Where-Object { -Not $_.PSObject.Properties[ 'StartSeen' ] }
            }
            else
            {
                if( $null -eq $endEvent.Value.PSObject.Properties[ 'StartSeen' ] )
                {
                    $endEvent
                }
            })

            if( $notSeenStartEvents -and $notSeenStartEvents.Count )
            {
                ForEach( $notSeenStartEvent in $notSeenStartEvents )
                {
                    if( $notSeenStartEvent.PSObject.Properties[ 'value' ] -and $null -ne $notSeenStartEvent.Value -and $notSeenStartEvent.Value.PSObject.Properties[ 'count' ] -and $notSeenStartEvent.Value.Count )
                    {
                        [bool]$include = $true
                        if( $PSBoundParameters[ 'processNames' ] -and $processNames.Count )
                        {
                            $include = $false
                            ForEach( $processName in $processNames )
                            {
                                if( $notSeenStartEvent.value.Properties[ 6 ].Value -match $processName )
                                {
                                    $include = $true
                                    break
                                }
                            }
                        }
                        if( $pids -and $pids.Count )
                        {
                            $include = $pids -contains $notSeenStartEvent.value.Properties[ 5 ].Value 
                        }
                        if( $PSBoundParameters[ 'notProcessNames' ] -and $notProcessNames.Count )
                        {
                            if( -Not $processNames -or -Not $processNames.Count )
                            {
                                $include = $true
                            }
                            ForEach( $notProcessName in $notProcessNames )
                            {
                                if( $notSeenStartEvent.value.Properties[ 6 ].Value -match $notProcessName )
                                {
                                    $include = $false
                                    break
                                }
                            }
                        }
                        if( $include )
                        {
                            if( $processCrashes -and $processCrashes.Count )
                            {
                                # look for crash event within 30 seconds of process exit
                                [string]$crashExe = Split-Path -Path $notSeenStartEvent.Value.Properties[6].value -Leaf
                                if( ( $crashEvent = $processCrashes.Where( { $_.TimeCreated -ge $notSeenStartEvent.Value.TimeCreated -and $crashExe -eq $_.Properties[5].Value -and $_.TimeCreated -le $notSeenStartEvent.Value.TimeCreated.AddSeconds( 30 ) } , 1 ) ) -or $terminate.Properties[ $endStatus ].value -match '^0xC' )
                                {
                                    $crashed = 'Yes'
                                }
                            }

                            $differentUserName = $true ## since we don't actually know what it was started as
                            $started = @{ 
                                'Computer' = $computer
                                'NewProcessName' = $notSeenStartEvent.Value.Properties[6].Value
                                'NewProcessId' = $notSeenStartEvent.Name
                                'SubjectLogonId' = $notSeenStartEvent.Value.Properties[3].Value
                                'Exit Code' = $notSeenStartEvent.Value.Properties[4].Value
                                'User Name Now' = ("{0}\{1}" -f $notSeenStartEvent.Value.Properties[2].Value , $notSeenStartEvent.Value.Properties[1].Value )
                                'SubjectUserName' = $notSeenStartEvent.Value.Properties[1].Value
                                'SubjectDomainName' = $notSeenStartEvent.Value.Properties[2].Value
                                'SubjectUserSid' = $notSeenStartEvent.Value.Properties[0].Value
                                'End' = $notSeenStartEvent.Value.TimeCreated
                                'Duration' = $null
                                'Crashed' = $crashed }

                            [bool]$excluded = $false
                            if( -Not $noFileInfo )
                            {
                                $excluded = Get-FileInfo -started ([ref]$started )
                            }
                    
                            if( -Not $excluded )
                            {
                                [pscustomobject]$started
                            }
                        }
                    }
                }
            }
        }
        if( $eventError )
        {
            $oldestEvent = Get-WinEvent @remoteParam @credentialParam -LogName $startEventFilter[ 'Logname' ] -Oldest -ErrorAction SilentlyContinue | Select-Object -First 1
            Write-Warning "Failed to get any events with ids $($startEventFilter[ 'Id' ] -join ',') from $($startEventFilter[ 'Logname' ]) event log on $computer between $(Get-Date -Date $startEventFilter[ 'StartTime' ] -Format G) and $(Get-Date -Date $startEventFilter[ 'EndTime' ] -Format G), oldest event is $(Get-Date -Date $oldestEvent.TimeCreated -Format G)"

            ## Look to see if there's an error otherwise check if required auditing is enabled
            if( $eventError -and $eventError.Count )
            {
                if( $eventError[0].Exception.Message -match 'No events were found that match the specified selection criteria' )
                {
                    ForEach( $auditGuid in $auditingGuids.GetEnumerator() )
                    {
                        [string]$result = Get-AuditSetting -GUID $auditGuid.Value
                        if( $result -notmatch 'Success' )
                        {
                            Write-Warning "Auditing for $($auditGuid.Name) is `"$result`" so will not generate required events"
                        }
                    }
                }
                Throw $eventError[0]
            }
        }
    }
})
}
finally
{
    Remove-RemoteSessions   ## close the per-computer remote and CIM sessions, even if stopped with Ctrl+C
}

[string]$status = $null
if( $PSBoundParameters[ 'username' ] )
{
    $status += " matching user `"$username`""
}
## if -last was used, say it in words ("in the last 10 minutes") rather than only a to-the-second from-timestamp
[string]$lastFriendly = $null
if( -Not [string]::IsNullOrEmpty( $last ) )
{
    [string]$unitName = switch( $last[-1] )
    {
        's' { 'second' }
        'm' { 'minute' }
        'h' { 'hour' }
        'd' { 'day' }
        'w' { 'week' }
        'y' { 'year' }
        default { $null }
    }
    if( $unitName )
    {
        $number = if( $last.Length -le 1 ) { 1 } else { $last.Substring( 0 , $last.Length - 1 ) -as [decimal] }
        if( $null -eq $number ) { $number = 1 }
        $lastFriendly = "in the last $number $unitName$(if( $number -ne 1 ) { 's' })"
        $status += " $lastFriendly"
    }
}
if( $startEventFilter[ 'StartTime' ] )
{
    ## with a friendly "in the last ..." already shown, add the absolute start in brackets; otherwise show it plainly
    if( $lastFriendly ) { $status += " (from $(Get-Date -Date $startEventFilter[ 'StartTime' ] -Format G))" }
    else                { $status += " from $(Get-Date -Date $startEventFilter[ 'StartTime' ] -Format G)" }
}
if( $startEventFilter[ 'EndTime' ] )
{
    $status += " to $(Get-Date -Date $startEventFilter[ 'EndTime' ] -Format G)"
}
if( $earliestEvent )
{
    $status += " earliest event $(Get-Date $earliestEvent.TimeCreated -Format G)"
}

Write-Verbose "Got $($processes.Count) processes $status in $((New-TimeSpan -Start $startTime -End (Get-Date)).TotalSeconds) seconds"

if( $listSessions )
{
    if( $allSessions.Count )
    {
        $allSessions.GetEnumerator() | Select-Object -ExpandProperty Value | Sort-Object -Property LogonTime -Descending |Select-Object -Property LogonTime,@{n='Precise Logon Time';e={"$(Get-Date -Date $_.LogonTime -Format d) $((Get-Date -Date $_.LogonTime).ToString('HH:mm:ss.ffffff'))"}},@{n='Username';e={"$($_.Domain)\$($_.Username)"}},Computer
    }
    else
    {
        Write-Warning "No logon sessions found"
    }
}

if( -Not $processes.Count )
{
    if( -Not $listSessions )
    {
        Write-Warning "No matching process start events found$status"
    }
}
elseif( $summary )
{
    $output = @( $fileProperties.GetEnumerator() | Foreach-ObjectFast `
    {
        $exeFile = $_.Value
        [pscustomobject][ordered]@{
            'Executable' = $exeFile.FullName
            'Executions' = $exeFile.Occurrences
            'Created' = $exeFile.CreationTime
            'Last Modified' = $exeFile.LastWriteTime
            'File Owner' = $exeFile.Owner
            'Size (KB)' = [int]( $exeFile.Length / 1KB )
            'Product Name' = $exeFile.VersionInfo | Select-Object -ExpandProperty ProductName -ErrorAction SilentlyContinue
            'Company Name' = $exeFile.VersionInfo | Select-Object -ExpandProperty CompanyName -ErrorAction SilentlyContinue
            'File Description'  = $exeFile.VersionInfo | Select-Object -ExpandProperty FileDescription -ErrorAction SilentlyContinue
            'File Version' = $exeFile.VersionInfo | Select-Object -ExpandProperty FileVersion -ErrorAction SilentlyContinue
            'Product Version' = $exeFile.VersionInfo | Select-Object -ExpandProperty ProductVersion -ErrorAction SilentlyContinue
            'Vendor' = $exeFile.Vendor
            'Signed' = $exeFile.Signed
        }
    })

    if( $nogridview )
    {
        $output
    }
    else
    {
        [string]$title = "$($output.Count) unique executable process starts $status"
        [array]$selected = @( $output | Out-GridView -PassThru -Title $title )
        if( $selected -and $selected.Count )
        {
            $selected | Set-Clipboard
        }
    }
}
elseif( $treeView -or $treeWindow )
{
    $period = Get-TimelinePeriod -Processes $processes -StartEventFilter $startEventFilter

    if( $PSBoundParameters[ 'outputfile' ] )
    {
        $processes | Export-Csv -Path $outputFile -NoTypeInformation -NoClobber
    }

    if( $treeWindow )
    {
        Show-ProcessTreeWindow -Processes $processes -PeriodStart $period.Start -PeriodEnd $period.End -Title "$($processes.Count) process starts $status"
    }

    if( $treeView )
    {
        Show-ProcessTree -Processes $processes -PeriodStart $period.Start -PeriodEnd $period.End -TimelineWidth $timelineWidth

        Write-Host ''
        Write-Host ( '{0} process starts {1}' -f $processes.Count , $status )
        Write-Host ( 'Legend: {0} block = process lifetime   Green = still running   Cyan = exited   Red = crashed   DarkGray = exit only' -f ([char]0x2588) )
    }
}
else
{
    $headings = [System.Collections.Generic.List[psobject]]@()
    if( $computers.Count -gt 1 )
    {
        [void]$headings.Add( 'Computer' )
    }
    [void]$headings.Add( @{n='User Name';e={'{0}\{1}' -f $_.SubjectDomainName , $_.SubjectUserName}} )
    if( $differentUserName )
    {
        $headings.Add( 'User Name Now' )
    }
    $headings += @( @{n='Process';e={$_.NewProcessName}} , @{n='PID';e={$_.NewProcessId}} , `
        'CommandLine' , @{n='Parent Process';e={$_.ParentProcessName}} , 'SubjectLogonId' , @{n='Parent PID';e={$_.ProcessId}} , @{n='Elevated';e={$(if( $_.TokenElevationType -eq '%%1937' ) { 'Yes' } else { 'No' } )}} ,`
        @{n='Start';e={('{0}.{1}' -f (Get-Date -Date $_.start -Format G) , $_.start.Millisecond)}} )
    if( -Not $nostop )
    {
        $headings += @( @{n='End';e={('{0}.{1}' -f (Get-Date -Date $_.end -Format G) , $_.end.Millisecond)}} , 'Duration' ,  @{n='Exit Code';e={if( $_.'Exit Code' -ne $null ) { '0x{0:x}' -f $_.'Exit Code'}}} )
        if( $crashes )
        {
            $headings += @( 'Crashed' )
        }
    }
    if( -Not $noFileInfo )
    {
        $headings += @( 'Exe Created' , 'Exe Modified' , 'Exe File Owner' , 'Exe Signed' , 'Exe Vendor' , 'Exe Company' , 'Exe File Version' , 'Exe Product Version' )
    }
    if( $logonTimes )
    {
        $headings += @( @{n='Logon Time';e={('{0}.{1}' -f (Get-Date -Date $_.'Logon Time' -Format G) , $_.'Logon Time'.Millisecond)}} , 'After Logon (s)' )
    }
    if( $bootTimes -and $bootTime )
    {
        $headings += @( @{n='Boot Time';e={Get-Date -Date $bootTime -Format G}} , 'After Boot (s)' )
    }
    if( $PSBoundParameters[ 'outputfile' ] )
    {
        $processes | Export-Csv -Path $outputFile -NoTypeInformation -NoClobber
    }
    if( $nogridview )
    {
        $processes
    }
    else
    {
        [string]$title = "$($processes.Count) process starts $status"
        if( $closest )
        {
            $title += " logon of $($closest.Domain)\$($closest.Username) at $(Get-Date -Date $closest.LoginTime -Format d) $((Get-Date -Date $closest.LoginTime).ToString('HH:mm:ss.ffffff'))"
        }
        [array]$selected = @( $processes | Select-Object -Property $headings| Out-GridView -PassThru -Title $title )
        if( $selected -and $selected.Count )
        {
            $selected | Set-Clipboard
        }
    }
}
