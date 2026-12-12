<#
    Runs on a real Windows machine (the GitHub build runner) after PrintBill.exe has been built:
      1. unattended install (/install) for this user, and checks what it left behind
      2. Install-PrintBill.ps1 downloads and verifies the newest published release from GitHub
      3. the self-update: the running, installed copy is swapped for a version downloaded from GitHub,
         the new one starts, the old one is cleaned up
      4. when the repository is public: the one-line setup straight from GitHub, and an update check without any token
      5. the hand-over at an update, also from a version that passed its open socket on
      6. the whole way as a person and a printer see it: a document printed to the Billing Printer is asked about on
         screen, answered, sent to a stand-in printer byte for byte and written to the print log; cancelled jobs,
         a printer that is switched off and back on, several jobs at once, a restart with a prompt open
      7. PrintBill starts itself again after stopping unexpectedly, and gives up after three times in ten minutes
      8. '/stop' followed at once by a start
      9. the start-up test a new version must pass, run while PrintBill is running
     10. a long run of jobs, some broken off, with everything accounted for and nothing piling up
     11. a copy that says it is an older version updates itself to the newest release with nobody touching it
    11b. the newest release itself, as the office PCs run it, updates itself to this build with nobody touching it
         (the step every PC takes when this build is published)
     12. the safety net under an update: a new version that comes up stays, one that hangs or fails as it starts
         is taken out again and the previous version put back
    Fails (throws) on the first thing that is not as expected.
#>
param(
    [Parameter(Mandatory)] [string]$Exe,       # the PrintBill.exe just built
    [Parameter(Mandatory)] [string]$Harness,   # tests\UiShots output UiShots.exe
    [Parameter(Mandatory)] [string]$Repo,
    [string]$Token = "",
    [string]$OldExe = "",                      # this build once more, saying it is an older version (for check 11)
    [string]$Only = ""                         # run only the numbered checks from 6 on whose title matches this (for trying one out)
)
$ErrorActionPreference = 'Stop'
$installDir = Join-Path $env:LOCALAPPDATA 'Programs\PrintBill'
$installed  = Join-Path $installDir 'PrintBill.exe'
$dataDir    = Join-Path $env:LOCALAPPDATA 'PrintBill'
$log        = Join-Path $dataDir 'install-log.txt'

function Step($text) { Write-Host ""; Write-Host "=== $text" }
function Expect($condition, $text) { if ($condition) { Write-Host "  ok   $text" } else { throw "FAILED: $text" } }
# A measurement that should hold but must not hide the checks after it: noted, and the run fails at the very end.
$script:later = @()
function Later($condition, $text) { if ($condition) { Write-Host "  ok   $text" } else { Write-Host "  NOT OK (the run fails at the end): $text"; $script:later += $text } }
function Run($file, $arguments, $seconds = 120) {
    $p = Start-Process -FilePath $file -ArgumentList $arguments -PassThru
    $null = $p.Handle   # keeps the exit code readable after the process has gone
    if (-not $p.WaitForExit($seconds * 1000)) { $p.Kill(); throw "FAILED: $file $arguments did not finish in $seconds s" }
    return $p.ExitCode
}
function RunningCopies { @(Get-Process -Name PrintBill -ErrorAction SilentlyContinue) }
function VersionOf($path) { [System.Reflection.AssemblyName]::GetAssemblyName($path).Version.ToString(3) }

$builtVersion = VersionOf $Exe
# Public repository? Its page answers without signing in. (Not the API: that is rationed per address and build machines share addresses.)
$public = $false
try { $null = Invoke-WebRequest -Uri "https://github.com/$Repo" -Method Head -UseBasicParsing; $public = $true } catch { }
Write-Host "Repository $Repo is $(if ($public) { 'public' } else { 'private' })."
Write-Host "Built version: $builtVersion   Windows: $([Environment]::OSVersion.VersionString)   user: $env:USERNAME"

# ---------------------------------------------------------------- 0. the Print Log window
# On Windows a row of the window once measured far taller than its contents, leaving an empty band above the numbers.
Step "0. The Print Log has no empty band above its numbers"
$topOut = Join-Path $env:TEMP 'printbill-logtop.txt'
Remove-Item $topOut -Force -ErrorAction SilentlyContinue
$p = Start-Process -FilePath $Harness -ArgumentList @('logtop', "`"$(Join-Path $env:TEMP 'printbill-logtop.db')`"", "`"$topOut`"") -PassThru -WorkingDirectory (Split-Path $Harness)
$null = $p.Handle
if (-not $p.WaitForExit(60000)) { $p.Kill(); throw "FAILED: measuring the Print Log did not finish" }
$top = (Get-Content $topOut -Raw).Trim()
Write-Host "    $top"
Expect ($top -match '^TILESTOP=(\d+) BUTTON=(\d+) FILTERS=(\d+) ') "the window was measured"
Expect ([int]$Matches[1] -le [int]$Matches[3] + 12) "the numbers start right under the filters ($($Matches[1]) px down; the filters are $($Matches[3]) px tall)"

# Pictures of the Print Log as Windows draws it, kept with the run so they can be looked at afterwards.
$shots = Join-Path $(if ($env:RUNNER_TEMP) { $env:RUNNER_TEMP } else { $env:TEMP }) 'printbill-shots'
New-Item -ItemType Directory -Path $shots -Force | Out-Null
$shotDb = Join-Path $env:TEMP "printbill-shots-$PID.db"
foreach ($run in @(@('seed', $shotDb), @('logshot', $shotDb, (Join-Path $shots 'print-log-jobs.png'), 'jobs'), @('logshot', $shotDb, (Join-Path $shots 'print-log-monthly-report.png'), 'report'))) {
    $p = Start-Process -FilePath $Harness -ArgumentList ($run | ForEach-Object { "`"$_`"" }) -PassThru -WorkingDirectory (Split-Path $Harness)
    $null = $p.Handle
    if (-not $p.WaitForExit(60000)) { $p.Kill(); throw "FAILED: the harness did not finish ($($run[0]))" }
}
Expect ((Test-Path (Join-Path $shots 'print-log-monthly-report.png')) -and (Test-Path (Join-Path $shots 'print-log-jobs.png'))) "pictures of the Print Log were taken ($shots)"

# The Monthly report used the way a person corrects a mistake there, in the real window with its real buttons:
# a client's line is chosen, one of its jobs is moved to another billing number with Edit, another is removed
# with Delete, and after each step the window and the print log are looked at.
Step "0b. A mistake is corrected on the Monthly report: Edit and Delete work on the job highlighted under the report"
$reportOut = Join-Path $env:TEMP "printbill-reportedit-$PID.txt"
$p = Start-Process -FilePath $Harness -ArgumentList @('reportedit', "`"$(Join-Path $env:TEMP "printbill-reportedit-$PID.db")`"", "`"$reportOut`"", "`"$(Join-Path $shots 'print-log-report-job-chosen.png')`"") -PassThru -WorkingDirectory (Split-Path $Harness)
$null = $p.Handle
if (-not $p.WaitForExit(120000)) { $p.Kill(); throw "FAILED: correcting a job on the Monthly report did not finish" }
$reportSaid = @(Get-Content $reportOut -ErrorAction SilentlyContinue)
$reportSaid | Where-Object { $_ -notlike 'RESULT *' } | ForEach-Object { Write-Host "  $_" }
Expect ($reportSaid.Count -gt 20 -and $reportSaid[-1] -eq 'RESULT ok') "every step was as it should be ($(@($reportSaid | Where-Object { $_ -like 'ok *' }).Count) things looked at, $(@($reportSaid | Where-Object { $_ -like 'NOT OK*' }).Count) not as expected)"

# ---------------------------------------------------------------- 1. unattended install
Step "1. PrintBill.exe /install"
$code = Run $Exe @('/install', '/bw:5', '/nosuchoption')
Expect ($code -eq 2) "a bad command line is refused with code 2 (got $code)"
Expect (-not (Test-Path $installed)) "and nothing was installed"

$code = Run $Exe @('/install', '/printer:192.0.2.10', '/driver:NoSuchPrinterXYZ')
Get-Content $log | ForEach-Object { Write-Host "    $_" }
Expect ($code -eq 2) "a /driver printer that does not exist is refused with code 2 (got $code)"
Expect (Select-String -Path $log -Pattern 'Printers installed on this PC|No printers are installed' -Quiet) "and the log lists the printers that are installed"
Expect (-not (Test-Path $installed)) "and nothing was installed"

$arguments = @('/install', '/printer:192.0.2.10', '/bw:0.12', '/color:0.55', "/repo:$Repo")
if ($Token) { $arguments += "/token:$Token" }
$code = Run $Exe $arguments
Get-Content $log | ForEach-Object { Write-Host "    $_" }
Expect ($code -eq 0) "setup finished with code 0 (got $code)"
Expect (Test-Path $installed) "program installed to $installed"
Expect ((Get-FileHash $installed).Hash -eq (Get-FileHash $Exe).Hash) "installed file is the built file"
$run = (Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -ErrorAction SilentlyContinue).PrintBill
Expect ($run -like "*PrintBill.exe*/startup*") "starts at sign-in ($run)"
Expect (Test-Path (Join-Path ([Environment]::GetFolderPath('Programs')) 'PrintBill.lnk')) "Start Menu icon created"
Expect (Test-Path (Join-Path ([Environment]::GetFolderPath('DesktopDirectory')) 'PrintBill Log.lnk')) "desktop icon created"
Expect (Test-Path (Join-Path $dataDir 'PrintBill.db')) "database created"
Expect (-not (Select-String -Path $log -Pattern 'WARNING|ERROR' -Quiet)) "no warnings or errors in the setup log"
if ($Token) { Expect (-not (Select-String -Path $log -SimpleMatch $Token -Quiet)) "the access token is not written to the log" }
Start-Sleep -Seconds 4
$copies = RunningCopies
Expect ($copies.Count -eq 1) "one copy of PrintBill is running ($($copies.Count))"
Expect ($copies[0].Path -eq $installed) "and it is the installed copy"
$firstId = $copies[0].Id

Step "1b. /install again while it is running (changes a price)"
$code = Run $Exe @('/install', '/color:0.60')
Expect ($code -eq 0) "second setup finished with code 0 (got $code)"
Expect (Select-String -Path $log -SimpleMatch 'Stopped the copy of PrintBill that was running' -Quiet) "the running copy was stopped first"
Expect (Select-String -Path $log -SimpleMatch 'Color 0.60' -Quiet) "the new price was saved"
Expect (Select-String -Path $log -SimpleMatch 'Real printer: 192.0.2.10:9100' -Quiet) "the printer given earlier was kept"
Start-Sleep -Seconds 4
$copies = RunningCopies
Expect ($copies.Count -eq 1 -and $copies[0].Id -ne $firstId) "a fresh copy is running"

Step "1c. /install at the very moment a copy is starting (it cannot hear a request to close yet)"
& $installed /stop
Start-Sleep -Seconds 3
Expect ((RunningCopies).Count -eq 0) "nothing is running before the test"
Start-Process -FilePath $installed -ArgumentList '/startup'
$code = Run $Exe @('/install', '/color:0.61')
Get-Content $log | ForEach-Object { Write-Host "    $_" }
Expect ($code -eq 0) "setup finished with code 0 although a copy was just starting (got $code)"
Expect (Select-String -Path $log -SimpleMatch 'Color 0.61' -Quiet) "the price was saved"
Start-Sleep -Seconds 4
$copies = RunningCopies
Expect ($copies.Count -eq 1 -and $copies[0].Path -eq $installed) "exactly one copy is running afterwards"

Step "1d. A caller that connects to PrintBill and says nothing must not stop it from hearing others"
$pipeName = "PrintBill.$env:USERNAME.$((Get-Process -Id $PID).SessionId)"
$silent = New-Object System.IO.Pipes.NamedPipeClientStream('.', $pipeName, [System.IO.Pipes.PipeDirection]::Out)
$silent.Connect(3000)
Expect ($silent.IsConnected) "a silent caller is connected to $pipeName"
$stopwatch = [Diagnostics.Stopwatch]::StartNew()
$code = Run $installed @('/stop') 30
do { Start-Sleep -Milliseconds 500 } until ((RunningCopies).Count -eq 0 -or $stopwatch.Elapsed.TotalSeconds -gt 20)
$silent.Dispose()
Expect ((RunningCopies).Count -eq 0) "/stop still got through and PrintBill closed ($([int]$stopwatch.Elapsed.TotalSeconds) s)"
Start-Process -FilePath $installed -ArgumentList '/startup'
Start-Sleep -Seconds 4
Expect ((RunningCopies).Count -eq 1) "PrintBill is running again for the next checks"

Step "1e. Choosing the real printer: a stand-in office printer, what PrintBill offers, and setup from its name alone"
$office = 'Office Test Printer'
$madePrinter = $false
try {
    Add-PrinterDriver -Name 'Generic / Text Only' -ErrorAction Stop
    if (-not (Get-PrinterPort -Name 'IP_192.0.2.50' -ErrorAction SilentlyContinue)) { Add-PrinterPort -Name 'IP_192.0.2.50' -PrinterHostAddress '192.0.2.50' -PortNumber 9100 -ErrorAction Stop }
    if (-not (Get-Printer -Name $office -ErrorAction SilentlyContinue)) { Add-Printer -Name $office -DriverName 'Generic / Text Only' -PortName 'IP_192.0.2.50' -ErrorAction Stop }
    $madePrinter = $true
} catch {
    Write-Host "  skip this machine would not take a test printer ($($_.Exception.Message))"
}
if ($madePrinter) {
    $listOut = Join-Path $env:TEMP 'printbill-printers.txt'
    $p = Start-Process -FilePath $Harness -ArgumentList @('printers', (Join-Path $env:TEMP 'unused.db')) -PassThru -RedirectStandardOutput $listOut -WorkingDirectory (Split-Path $Harness)
    $null = $p.Handle
    if (-not $p.WaitForExit(60000)) { $p.Kill(); throw "FAILED: listing the printers did not finish" }
    Get-Content $listOut | ForEach-Object { Write-Host "    $_" }
    Expect (Select-String -Path $listOut -SimpleMatch "REAL | $office | Generic / Text Only | IP_192.0.2.50 | 192.0.2.50:9100" -Quiet) "the office printer is offered, with the address Windows has for it"
    Expect (Select-String -Path $listOut -SimpleMatch 'ALL  | Microsoft Print to PDF' -Quiet) "Print to PDF is among all printers"
    Expect (-not (Select-String -Path $listOut -SimpleMatch 'REAL | Microsoft Print to PDF' -Quiet)) "but is not offered as a real printer"

    $code = Run $Exe @('/install', "`"/realprinter:$office`"") 240
    Get-Content $log | ForEach-Object { Write-Host "    $_" }
    Expect ($code -eq 0) "setup from the printer's name finished with code 0 (got $code)"
    Expect (Select-String -Path $log -SimpleMatch 'Real printer: 192.0.2.50:9100' -Quiet) "jobs will be released straight to the printer's address"
    $billing = Get-Printer -Name 'Billing Printer' -ErrorAction SilentlyContinue
    Expect ($billing -ne $null) "the Billing Printer was created"
    Expect ($billing.DriverName -eq 'Generic / Text Only') "it uses the office printer's driver ($($billing.DriverName))"
    Expect ($billing.PortName -eq 'PrintBill_9101') "it prints to PrintBill's port ($($billing.PortName))"
    $port = Get-PrinterPort -Name 'PrintBill_9101' -ErrorAction SilentlyContinue
    Expect ($port.PrinterHostAddress -eq '127.0.0.1' -and $port.PortNumber -eq 9101) "that port is this PC, port 9101"
    $queued = (Get-CimInstance Win32_Printer -Filter "Name='Billing Printer'").Queued
    Expect ($queued -eq $true) "it spools the whole job first, so Windows knows the page count"
    Expect (-not (Select-String -Path $listOut -SimpleMatch 'REAL | Billing Printer' -Quiet)) "the Billing Printer is never offered as the real printer"
    Start-Sleep -Seconds 3
    Expect ((RunningCopies).Count -eq 1) "PrintBill is running"

    Step "1f. A document printed to the Billing Printer reaches PrintBill and is held"
    $hold = Join-Path $dataDir 'hold'
    function HeldFiles { @(Get-ChildItem -Path $hold -Filter '*.prn' -ErrorAction SilentlyContinue) }
    function ShowQueue($name) {
        $jobs = @(Get-PrintJob -PrinterName $name -ErrorAction SilentlyContinue)
        Write-Host "    queue '$name': $($jobs.Count) job(s)"
        $jobs | ForEach-Object { Write-Host "      job $($_.Id) | $($_.DocumentName) | $($_.JobStatus) | $($_.Size) bytes" }
    }
    function WaitHeld($count, $seconds) {
        $until = (Get-Date).AddSeconds($seconds)
        while ((Get-Date) -lt $until) { if ((HeldFiles).Count -ge $count) { return $true }; Start-Sleep -Milliseconds 500 }
        return $false
    }
    $listening = @(Get-NetTCPConnection -LocalPort 9101 -State Listen -ErrorAction SilentlyContinue)
    Expect ($listening.Count -ge 1) "PrintBill is listening on port 9101"
    Expect ((HeldFiles).Count -eq 0) "nothing is held to begin with"

    $sample = Join-Path $env:TEMP 'printbill-raw-sample.txt'
    Set-Content -Path $sample -Value (("PrintBill check line`r`n" * 400) + [char]12) -Encoding ascii -NoNewline
    $sendOut = Join-Path $env:TEMP 'printbill-sendraw.txt'
    $p = Start-Process -FilePath $Harness -ArgumentList @('sendraw', (Join-Path $env:TEMP 'unused.db'), '"Billing Printer"', "`"$sample`"") -PassThru -RedirectStandardOutput $sendOut -WorkingDirectory (Split-Path $Harness)
    $null = $p.Handle
    if (-not $p.WaitForExit(60000)) { $p.Kill(); throw "FAILED: sending a job to the Billing Printer did not finish" }
    Get-Content $sendOut | ForEach-Object { Write-Host "    $_" }
    Expect (Select-String -Path $sendOut -SimpleMatch 'SENT ok' -Quiet) "Windows took a job for the Billing Printer"
    $arrived = WaitHeld 1 60
    ShowQueue 'Billing Printer'
    Expect $arrived "the job arrived at PrintBill and is held"
    Expect ((HeldFiles)[0].Length -eq (Get-Item $sample).Length) "all of it arrived, byte for byte ($((HeldFiles)[0].Length) of $((Get-Item $sample).Length))"
    $left = $true
    foreach ($i in 1..40) { if (@(Get-PrintJob -PrinterName 'Billing Printer' -ErrorAction SilentlyContinue).Count -eq 0) { $left = $false; break }; Start-Sleep -Milliseconds 500 }
    ShowQueue 'Billing Printer'
    Expect (-not $left) "and it has left the Windows queue"

    # The same through the printer driver, the way a program prints.
    powershell.exe -NoProfile -Command "'PrintBill check page printed through the driver' | Out-Printer -Name 'Billing Printer'" 2>&1 | ForEach-Object { Write-Host "    $_" }
    $arrived = WaitHeld 2 90
    ShowQueue 'Billing Printer'
    Expect $arrived "a page printed through the driver arrived too"
    Get-Content (Join-Path $dataDir 'last-job-info.txt') -ErrorAction SilentlyContinue | ForEach-Object { Write-Host "    $_" }

    # Leave nothing held for the checks that follow.
    & $installed /stop
    foreach ($i in 1..40) { if ((RunningCopies).Count -eq 0) { break }; Start-Sleep -Milliseconds 500 }
    Expect ((RunningCopies).Count -eq 0) "PrintBill stopped with a prompt open"
    Expect ((HeldFiles).Count -eq 2) "and both jobs are still held"
    Remove-Item -Path (Join-Path $hold '*') -Force -ErrorAction SilentlyContinue

    Step "1g. The PC is set up for everyone who signs in, not only for the person who installed"
    $seedExe = Join-Path $env:ProgramFiles 'PrintBill\PrintBill.exe'
    $pcSettings = Join-Path $env:ProgramData 'PrintBill\pc-settings.txt'
    Expect (-not (Select-String -Path $log -SimpleMatch 'WARNING' -Quiet)) "setup reported no warning"
    Expect (Test-Path $seedExe) "a copy for everyone is in Program Files"
    Expect ((Get-FileHash $seedExe).Hash -eq (Get-FileHash $installed).Hash) "and it is the installed version"
    $machineRun = (Get-ItemProperty 'HKLM:\Software\Microsoft\Windows\CurrentVersion\Run' -ErrorAction SilentlyContinue).PrintBill
    Expect ($machineRun -eq "`"$seedExe`" /seed") "Windows starts it at every sign-in ($machineRun)"
    Expect (Test-Path $pcSettings) "the PC's shared settings file exists"
    Get-Content $pcSettings | ForEach-Object { Write-Host "    $_" }
    Expect (Select-String -Path $pcSettings -SimpleMatch 'target_host=192.0.2.50' -Quiet) "it names the printer chosen at setup"
    Expect (-not (Select-String -Path $pcSettings -Pattern 'token|update' -Quiet)) "it holds nothing about updates or the access token"
    $usersCanWrite = @((Get-Acl (Split-Path $pcSettings)).Access | Where-Object { $_.IdentityReference.Value -match 'Users$' -and ($_.FileSystemRights.ToString() -match 'Modify|FullControl') }).Count -gt 0
    Expect $usersCanWrite "every user of the PC may change the shared settings"
    $seedWritableByUsers = @((Get-Acl (Split-Path $seedExe)).Access | Where-Object { $_.IdentityReference.Value -match 'Users$' -and ($_.FileSystemRights.ToString() -match 'Modify|FullControl|Write') }).Count -gt 0
    Expect (-not $seedWritableByUsers) "but only administrators can change the copy in Program Files"

    Step "1h. A second person signs in to the same PC"
    $second = 'pbsecond'
    $secondProfile = "C:\Users\$second"
    $work = 'C:\Users\Public\pbcheck'
    $madeUser = $false
    try {
        $plain = 'Pb!' + [Guid]::NewGuid().ToString('N').Substring(0, 14) + 'aZ9'
        $secure = ConvertTo-SecureString $plain -AsPlainText -Force
        Get-LocalUser -Name $second -ErrorAction SilentlyContinue | Remove-LocalUser
        New-LocalUser -Name $second -Password $secure -AccountNeverExpires -PasswordNeverExpires -ErrorAction Stop | Out-Null
        Add-LocalGroupMember -Group 'Users' -Member $second -ErrorAction SilentlyContinue
        $cred = New-Object System.Management.Automation.PSCredential("$env:COMPUTERNAME\$second", $secure)
        New-Item -ItemType Directory -Path $work -Force | Out-Null
        Copy-Item -Path (Join-Path (Split-Path $Harness) '*') -Destination $work -Recurse -Force
        icacls.exe $work /grant '*S-1-5-32-545:(OI)(CI)M' /T /Q | Out-Null
        # Where that person's folders are, asked as that person (this also creates their Windows profile, as a first sign-in does).
        $whereOut = Join-Path $work 'second-where.txt'
        $p = Start-Process -FilePath (Join-Path $work 'UiShots.exe') -ArgumentList @('usersettings', (Join-Path $work 'unused0.db'), $whereOut) -Credential $cred -LoadUserProfile -UseNewEnvironment -WorkingDirectory $work -PassThru -ErrorAction Stop
        $null = $p.Handle
        if (-not $p.WaitForExit(120000)) { throw "a program started as the second user did not finish in two minutes" }
        Get-Content $whereOut -ErrorAction Stop | ForEach-Object { Write-Host "    $_" }
        if (-not (Select-String -Path $whereOut -SimpleMatch "USER=$second" -Quiet)) { throw "the program did not run as $second" }
        $secondData = ((Get-Content $whereOut) -match '^DATADIR=')[0].Substring(8)
        $secondExe = Join-Path (((Get-Content $whereOut) -match '^INSTALLDIR=')[0].Substring(11)) 'PrintBill.exe'
        if ($secondData -notlike "*$second*") { throw "Windows gave the second user no profile folder of their own ($secondData)" }
        $madeUser = $true
    } catch {
        Write-Host "  skip this machine would not run a program as a second user ($($_.Exception.Message))"
    }
    if ($madeUser) {
        Expect (Select-String -Path $whereOut -SimpleMatch 'INSTALLED=False' -Quiet) "the second person has no PrintBill to begin with"
        # What Windows does at sign-in: run the copy in Program Files with /seed, as that person.
        $p = Start-Process -FilePath $seedExe -ArgumentList '/seed' -Credential $cred -LoadUserProfile -UseNewEnvironment -WorkingDirectory 'C:\Users\Public' -PassThru
        $null = $p.Handle
        if (-not $p.WaitForExit(120000)) { $p.Kill(); throw "FAILED: the sign-in step did not finish in two minutes" }
        Write-Host "    the sign-in step ended with code $($p.ExitCode)"
        foreach ($i in 1..40) { if (Test-Path $secondExe) { break }; Start-Sleep -Milliseconds 500 }
        Get-Content (Join-Path $secondData 'install-log.txt') -ErrorAction SilentlyContinue | ForEach-Object { Write-Host "    $_" }
        if (-not (Test-Path $secondExe)) {
            Get-ChildItem -Path 'C:\Users' -Directory | ForEach-Object { Write-Host "    profile folder: $($_.FullName)" }
            Get-ChildItem -Path 'C:\Users\*\AppData\Local\Programs\PrintBill\PrintBill.exe', 'C:\Users\Public\Programs\PrintBill\PrintBill.exe' -ErrorAction SilentlyContinue | ForEach-Object { Write-Host "    found: $($_.FullName)" }
            Get-CimInstance Win32_Process -Filter "Name='PrintBill.exe'" | ForEach-Object { Write-Host "    running: $($_.ExecutablePath) as $((Invoke-CimMethod -InputObject $_ -MethodName GetOwner).User)" }
        }
        Expect (Test-Path $secondExe) "PrintBill was installed for the second person without anyone doing anything"
        function SecondCopies { @(Get-CimInstance Win32_Process -Filter "Name='PrintBill.exe'" | Where-Object { (Invoke-CimMethod -InputObject $_ -MethodName GetOwner).User -eq $second }) }
        foreach ($i in 1..40) { if ((SecondCopies).Count -ge 1) { break }; Start-Sleep -Milliseconds 500 }
        $theirs = SecondCopies
        Expect ($theirs.Count -eq 1) "and it is running as that person ($($theirs.Count))"
        Expect ($theirs[0].ExecutablePath -eq $secondExe) "from that person's own folder"

        $report = Join-Path $work 'second-settings.txt'
        $p = Start-Process -FilePath (Join-Path $work 'UiShots.exe') -ArgumentList @('usersettings', (Join-Path $work 'unused.db'), $report) -Credential $cred -LoadUserProfile -UseNewEnvironment -WorkingDirectory $work -PassThru
        $null = $p.Handle
        if (-not $p.WaitForExit(60000)) { $p.Kill(); throw "FAILED: reading the second person's settings did not finish" }
        Get-Content $report | ForEach-Object { Write-Host "    $_" }
        Expect (Select-String -Path $report -SimpleMatch "USER=$second" -Quiet) "the settings were read as the second person"
        Expect (Select-String -Path $report -SimpleMatch 'OWNCONFIGURED=False' -Quiet) "who has never chosen a printer"
        Expect (Select-String -Path $report -SimpleMatch 'CONFIGURED=True' -Quiet) "yet PrintBill knows the printer"
        Expect (Select-String -Path $report -SimpleMatch 'TARGET=192.0.2.50:9100' -Quiet) "the one chosen when the PC was set up"
        Expect (Select-String -Path $report -SimpleMatch 'STARTSATSIGNIN=True' -Quiet) "and it starts when that person signs in"

        foreach ($i in 1..40) { if (@(Get-NetTCPConnection -LocalPort 9101 -State Listen -ErrorAction SilentlyContinue | Where-Object { $_.OwningProcess -eq $theirs[0].ProcessId }).Count -ge 1) { break }; Start-Sleep -Milliseconds 500 }
        $owner = @(Get-NetTCPConnection -LocalPort 9101 -State Listen -ErrorAction SilentlyContinue)
        Expect ($owner.Count -ge 1 -and $owner[0].OwningProcess -eq $theirs[0].ProcessId) "the second person's PrintBill is the one receiving jobs"
        # What the first person's PrintBill would say now if it could not have the port: who has it, in words.
        $who = Join-Path $env:TEMP 'printbill-portowner.txt'
        $p = Start-Process -FilePath $Harness -ArgumentList @('portowner', "`"$(Join-Path $env:TEMP 'unused.db')`"", "`"$who`"", '9101') -PassThru -WorkingDirectory (Split-Path $Harness)
        $null = $p.Handle
        if (-not $p.WaitForExit(60000)) { $p.Kill(); throw "FAILED: asking who has the port did not finish" }
        Get-Content $who | ForEach-Object { Write-Host "    $_" }
        Expect (Select-String -Path $who -Pattern "^HOLDER PrintBill \| process $($theirs[0].ProcessId) \| user $second \| same person False$" -Quiet) "Windows says who has the port: the second person's PrintBill"
        Expect (Select-String -Path $who -SimpleMatch "SAYS $second is also signed in to this PC, and their PrintBill started first." -Quiet) "and PrintBill would say that in words, not 'another program'"
        Expect (Select-String -Path $who -SimpleMatch "once $second signs out of Windows" -Quiet) "with what clears it"
        $secondHold = Join-Path $secondData 'hold'
        $p = Start-Process -FilePath $Harness -ArgumentList @('sendraw', (Join-Path $env:TEMP 'unused.db'), '"Billing Printer"', "`"$sample`"") -PassThru -RedirectStandardOutput $sendOut -WorkingDirectory (Split-Path $Harness)
        $null = $p.Handle
        if (-not $p.WaitForExit(60000)) { $p.Kill(); throw "FAILED: sending a job to the Billing Printer did not finish" }
        $arrived = $false
        foreach ($i in 1..120) { if (@(Get-ChildItem -Path $secondHold -Filter '*.prn' -ErrorAction SilentlyContinue).Count -ge 1) { $arrived = $true; break }; Start-Sleep -Milliseconds 500 }
        ShowQueue 'Billing Printer'
        Expect $arrived "a job printed to the Billing Printer is held by the second person's PrintBill"

        # Signing in again changes nothing: one copy, no second install.
        $stamp = (Get-Item $secondExe).LastWriteTimeUtc
        $p = Start-Process -FilePath $seedExe -ArgumentList '/seed' -Credential $cred -LoadUserProfile -UseNewEnvironment -WorkingDirectory 'C:\Users\Public' -PassThru
        $null = $p.Handle
        $null = $p.WaitForExit(60000)
        Start-Sleep -Seconds 2
        Expect ((SecondCopies).Count -eq 1) "the sign-in step leaves a person who already has PrintBill alone"
        Expect ((Get-Item $secondExe).LastWriteTimeUtc -eq $stamp) "and does not reinstall it"

        SecondCopies | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
        Start-Sleep -Seconds 2
        Remove-LocalUser -Name $second -ErrorAction SilentlyContinue
    }

    Step "1i. Jobs printed while nobody's PrintBill was running go through once it is"
    Expect ((RunningCopies).Count -eq 0) "no PrintBill is running"
    Remove-Item -Path (Join-Path $hold '*') -Force -ErrorAction SilentlyContinue
    $p = Start-Process -FilePath $Harness -ArgumentList @('sendraw', (Join-Path $env:TEMP 'unused.db'), '"Billing Printer"', "`"$sample`"") -PassThru -RedirectStandardOutput $sendOut -WorkingDirectory (Split-Path $Harness)
    $null = $p.Handle
    if (-not $p.WaitForExit(60000)) { $p.Kill(); throw "FAILED: sending a job to the Billing Printer did not finish" }
    Start-Sleep -Seconds 30
    ShowQueue 'Billing Printer'
    Expect (@(Get-PrintJob -PrinterName 'Billing Printer' -ErrorAction SilentlyContinue).Count -eq 1) "the job waits in the Billing Printer queue"
    $activity = Join-Path $dataDir 'activity-log.txt'
    Remove-Item $activity -Force -ErrorAction SilentlyContinue
    $started = Get-Date
    Start-Process -FilePath $installed -ArgumentList '/startup'
    $arrived = WaitHeld 1 240
    $took = [int]((Get-Date) - $started).TotalSeconds
    ShowQueue 'Billing Printer'
    Get-Content $activity -ErrorAction SilentlyContinue | ForEach-Object { Write-Host "    $_" }
    Expect $arrived "the waiting job reached PrintBill by itself after it started ($took s)"
    Expect (Select-String -Path $activity -SimpleMatch 'Received: "PrintBill check' -Quiet) "and PrintBill's activity record says so"
    & $installed /stop
    foreach ($i in 1..40) { if ((RunningCopies).Count -eq 0) { break }; Start-Sleep -Milliseconds 500 }
    Remove-Item -Path (Join-Path $hold '*') -Force -ErrorAction SilentlyContinue
    Start-Process -FilePath $installed -ArgumentList '/startup'
    Start-Sleep -Seconds 4
    Expect ((RunningCopies).Count -eq 1) "PrintBill is running again for the first person"

    Step "1j. Check Printing: what PrintBill finds on this PC"
    function HealthReport($name) {
        $out = Join-Path $env:TEMP $name
        $p = Start-Process -FilePath $Harness -ArgumentList @('healthreport', (Join-Path $env:TEMP 'unused.db'), "`"$out`"") -PassThru -WorkingDirectory (Split-Path $Harness)
        $null = $p.Handle
        if (-not $p.WaitForExit(90000)) { $p.Kill(); throw "FAILED: the printing check did not finish" }
        Get-Content $out | ForEach-Object { Write-Host "    $_" }
        return $out
    }
    $report = HealthReport 'printbill-health-1.txt'
    Expect (Select-String -Path $report -SimpleMatch '[OK] PrintBill is running and receiving print jobs' -Quiet) "PrintBill is found running"
    Expect (Select-String -Path $report -SimpleMatch '[OK] "Billing Printer" is ready' -Quiet) "the Billing Printer is found ready, pointing at PrintBill"
    Expect (Select-String -Path $report -SimpleMatch '[PROBLEM] The printer at 192.0.2.50 does not answer' -Quiet) "the stand-in printer, which does not exist, is reported as not answering"
    Expect (-not (Select-String -Path $report -SimpleMatch 'only on this PC' -Quiet)) "and the PC is seen as set up for everyone"
    & $installed /check
    Start-Sleep -Seconds 8
    $copies = RunningCopies
    Expect ($copies.Count -eq 1) "PrintBill.exe /check leaves one copy running"
    Write-Host "    window: $($copies[0].MainWindowTitle)"

    Step "1k. A job the printer never takes is noticed, explained and removed; a job PrintBill did not send is left alone"
    function HarnessLine($arguments, $name) {
        $out = Join-Path $env:TEMP $name
        Remove-Item $out -Force -ErrorAction SilentlyContinue
        $p = Start-Process -FilePath $Harness -ArgumentList (@($arguments[0], (Join-Path $env:TEMP 'unused.db'), "`"$out`"") + @($arguments | Select-Object -Skip 1 | ForEach-Object { "`"$_`"" })) -PassThru -WorkingDirectory (Split-Path $Harness)
        $null = $p.Handle
        if (-not $p.WaitForExit(60000)) { $p.Kill(); throw "FAILED: the harness did not finish ($($arguments[0]))" }
        return (Get-Content $out -Raw).Trim()
    }
    function SendTo($printer, $file) {
        $p = Start-Process -FilePath $Harness -ArgumentList @('sendraw', (Join-Path $env:TEMP 'unused.db'), "`"$printer`"", "`"$file`"") -PassThru -RedirectStandardOutput $sendOut -WorkingDirectory (Split-Path $Harness)
        $null = $p.Handle
        if (-not $p.WaitForExit(60000)) { $p.Kill(); throw "FAILED: sending a job to $printer did not finish" }
    }
    # PrintBill is switched to printing through the Windows printer and left stopped while the scene is set.
    $code = Run $Exe @('/install', "`"/windowsprinter:$office`"", '/clearstuck:1', '/nostart') 240
    Get-Content $log | ForEach-Object { Write-Host "    $_" }
    Expect ($code -eq 0) "setup switched to printing through the Windows printer (got $code)"
    Expect (Select-String -Path $log -SimpleMatch 'Stuck jobs: removed after 1 minute' -Quiet) "with stuck jobs removed after one minute"
    Expect ((RunningCopies).Count -eq 0) "PrintBill is stopped"
    $billedDoc = 'PrintBill check printbill-raw-sample.txt'
    $directDoc = 'PrintBill check printbill-direct-sample.txt'
    $direct = Join-Path $env:TEMP 'printbill-direct-sample.txt'
    Copy-Item $sample $direct -Force
    # First a job that PrintBill billed and sent on, then one that somebody printed straight to the printer.
    SendTo $office $sample
    $billedJob = @(Get-PrintJob -PrinterName $office -ErrorAction SilentlyContinue)[0]
    Expect ($billedJob -ne $null) "a job is waiting for the printer that does not exist"
    $line = HarnessLine @('billsent', $office, "$($billedJob.Id)", $billedDoc) 'printbill-billsent.txt'
    Write-Host "    $line"
    Expect ($line -like 'RECORD *') "it is on the print log as billed, and noted as sent by PrintBill"
    Expect ((HarnessLine @('countrecords', $billedDoc) 'printbill-count.txt') -eq 'COUNT 1') "one print log record for it"
    SendTo $office $direct
    Expect (@(Get-PrintJob -PrinterName $office -ErrorAction SilentlyContinue).Count -eq 2) "a second job, printed straight to the printer, waits behind it"
    Remove-Item $activity -Force -ErrorAction SilentlyContinue
    Start-Process -FilePath $installed -ArgumentList '/startup'
    $removed = $false
    foreach ($i in 1..60) {
        if ((Test-Path $activity) -and (Select-String -Path $activity -SimpleMatch "Removed `"$billedDoc`"" -Quiet)) { $removed = $true; break }
        if ($i % 6 -eq 0) { ShowQueue $office }
        Start-Sleep -Seconds 5
    }
    # Two more looks by PrintBill: time enough for it to remove the other job too, if it wrongly would.
    Start-Sleep -Seconds 50
    foreach ($i in 1..24) {
        $waiting = @(Get-PrintJob -PrinterName $office -ErrorAction SilentlyContinue)
        if ($waiting.Count -eq 0 -or "$($waiting[0].JobStatus)" -match 'Error') { break }
        Start-Sleep -Seconds 5
    }
    ShowQueue $office
    $null = HealthReport 'printbill-health-2.txt'
    Get-Content $activity -ErrorAction SilentlyContinue | ForEach-Object { Write-Host "    $_" }
    Expect (Select-String -Path $activity -SimpleMatch "Stuck in `"$office`": `"$billedDoc`"" -Quiet) "PrintBill noticed the stuck job and recorded why"
    Expect $removed "and removed it from the queue after the set time"
    Expect (Select-String -Path $activity -SimpleMatch "Taken off the print log: `"$billedDoc`"" -Quiet) "its charge was taken off the print log"
    Expect ((HarnessLine @('countrecords', $billedDoc) 'printbill-count.txt') -eq 'COUNT 0') "and the print log no longer has it"
    $left = @(Get-PrintJob -PrinterName $office -ErrorAction SilentlyContinue)
    Expect ($left.Count -eq 1 -and $left[0].DocumentName -eq $directDoc) "the job PrintBill did not send is still in the queue"
    Expect (-not (Select-String -Path $activity -SimpleMatch "Removed `"$directDoc`"" -Quiet)) "PrintBill did not remove it"
    Expect (Select-String -Path (Join-Path $env:TEMP 'printbill-health-2.txt') -SimpleMatch "sent to `"$office`" has not printed" -Quiet) "but Check Printing reports it as not printed"
    Expect ((RunningCopies).Count -eq 1) "PrintBill is still running"
    Get-PrintJob -PrinterName $office -ErrorAction SilentlyContinue | Remove-PrintJob -ErrorAction SilentlyContinue
    # Back to the setup the following checks expect.
    $code = Run $Exe @('/install', "`"/realprinter:$office`"", '/clearstuck:30') 240
    Expect ($code -eq 0) "setup put back (got $code)"
    Start-Sleep -Seconds 3
    Expect ((RunningCopies).Count -eq 1) "PrintBill is running"
}

if (-not $Token) { Write-Host ""; Write-Host "No token given: skipping the checks that talk to GitHub."; & $installed /stop; return }

# ---------------------------------------------------------------- 1l. office billing, through GitHub itself
# Two made-up people and this PC share their print logs the way an office does, but through a branch of this
# repository that exists only for this check (the office itself uses a private repository of its own).
Step "1l. Office billing: print logs shared through GitHub"
$api = "https://api.github.com/repos/$Repo"
$gh = @{ 'User-Agent' = 'PrintBill-check'; 'Authorization' = "Bearer $Token"; 'X-GitHub-Api-Version' = '2022-11-28'; 'Accept' = 'application/vnd.github+json' }
$officeBranch = "ci-office-$([DateTime]::UtcNow.ToString('yyyyMMdd-HHmmss'))-$PID"
$officeRoot = Join-Path $env:TEMP "printbill-office-$PID"
$keyFile = Join-Path $officeRoot 'office.key'
$pcKey = Join-Path $env:ProgramData 'PrintBill\office-key.dat'
$activity = Join-Path $dataDir 'activity-log.txt'
function Tool($arguments, $name) {
    $out = Join-Path $officeRoot $name
    Remove-Item $out -Force -ErrorAction SilentlyContinue
    $p = Start-Process -FilePath $Harness -ArgumentList (@($arguments[0], (Join-Path $env:TEMP 'unused.db'), "`"$out`"") + @($arguments | Select-Object -Skip 1 | ForEach-Object { "`"$_`"" })) -PassThru -WorkingDirectory (Split-Path $Harness)
    $null = $p.Handle
    if (-not $p.WaitForExit(120000)) { $p.Kill(); throw "FAILED: the harness did not finish ($($arguments[0]))" }
    if (-not (Test-Path $out)) { throw "FAILED: the harness wrote nothing ($($arguments[0]))" }
    return ,@(Get-Content $out)
}
function Person($name, $computer, $document, $amount, $key = $keyFile) {
    $lines = Tool @('officesync', (Join-Path $officeRoot "$name-data"), $key, $computer, $name, $document, $amount) "sync-$name.txt"
    $lines | ForEach-Object { Write-Host "    $name@$computer> $_" }
    return ,$lines
}
# GitHub's folder listing can be a moment behind a write, so a person may only see a new file at their next
# round. In the office that is the next 15-minute update; here the round is simply run again.
function PersonUntil($name, $computer, $pattern, $key = $keyFile) {
    foreach ($try in 1..5) {
        $lines = Person $name $computer '-' '0' $key
        if (@($lines | Where-Object { $_ -match $pattern }).Count -eq 1) { return ,$lines }
        Write-Host "    (not there yet for $name; looking again in 3 seconds)"
        Start-Sleep -Seconds 3
    }
    return ,$lines
}
New-Item -ItemType Directory -Path $officeRoot -Force | Out-Null
$startFrom = if ($env:GITHUB_SHA) { $env:GITHUB_SHA } else { (Invoke-RestMethod -Uri "$api/git/ref/heads/main" -Headers $gh).object.sha }
$null = Invoke-RestMethod -Method Post -Uri "$api/git/refs" -Headers $gh -ContentType 'application/json' -Body (@{ ref = "refs/heads/$officeBranch"; sha = $startFrom } | ConvertTo-Json)
Write-Host "  branch $officeBranch made for this check"
try {
    # The key is written by the harness as its "output file".
    $p = Start-Process -FilePath $Harness -ArgumentList @('officekey', (Join-Path $env:TEMP 'unused.db'), "`"$keyFile`"", $Repo, $officeBranch, $Token) -PassThru -WorkingDirectory (Split-Path $Harness)
    $null = $p.Handle
    if (-not $p.WaitForExit(60000)) { $p.Kill(); throw "FAILED: making the office key did not finish" }
    Expect ((Test-Path $keyFile) -and ((Get-Content $keyFile -Raw) -like 'PBOFFICE1-*')) "an office key was made for the branch"

    # One file followed through every stage, on this machine and through GitHub and back.
    $probe = Tool @('officeprobe', $keyFile) 'probe.txt'
    $probe | ForEach-Object { Write-Host "    probe> $(if ($_.Length -gt 300) { $_.Substring(0, 300) } else { $_ })" }
    Expect (@($probe | Where-Object { $_ -eq 'REOPEN same' }).Count -eq 1) "a file sent to GitHub comes back byte for byte and opens again"
    Expect (@($probe | Where-Object { $_ -match '^UTF16 sent \d+ got \d+ same$' }).Count -eq 1) "bytes that GitHub takes for text in another encoding come back unchanged"
    Expect (@($probe | Where-Object { $_ -eq 'ROUNDS wrong=0 of 20' }).Count -eq 1) "and so do 20 more of random size, each read straight after it was written"

    # Pat prints, then Sam prints: each must end up seeing the other's job.
    $pat = Person 'Pat' 'FRONTDESK' 'Office check Pat.docx' '1.25'
    Expect ($pat[0] -match '^OK uploaded=[1-9]') "Pat's print log was sent ($($pat[0]))"
    Expect ($pat[1] -match '^RECEIVED jobs=0 ') "and there is nobody else's printing yet"
    Start-Sleep -Seconds 3
    $sam = Person 'Sam' 'BACKOFFICE' 'Office check Sam.pdf' '2.50'
    Expect ($sam[0] -match '^OK uploaded=[1-9]') "Sam's print log was sent ($($sam[0]))"
    $patsJob = '^JOB Pat@FRONTDESK \| Office check Pat\.docx \| 1\.250*$'
    if (@($sam | Where-Object { $_ -match $patsJob }).Count -ne 1) { $sam = PersonUntil 'Sam' 'BACKOFFICE' $patsJob }
    Expect (@($sam | Where-Object { $_ -match $patsJob }).Count -eq 1) "Sam received Pat's job, with who printed it, where and the amount"
    Expect (-not ($sam -match '^UNREADABLE')) "and nothing was unreadable"
    $pat = PersonUntil 'Pat' 'FRONTDESK' '^JOB Sam@BACKOFFICE \| Office check Sam\.pdf \| 2\.50*$'
    Expect (@($pat | Where-Object { $_ -match '^JOB Sam@BACKOFFICE \| Office check Sam\.pdf \| 2\.50*$' }).Count -eq 1) "Pat received Sam's job"
    Expect ($pat[0] -match '^OK uploaded=0 ') "Pat's unchanged print log was not sent a second time ($($pat[0]))"
    Start-Sleep -Seconds 5
    $pat = Person 'Pat' 'FRONTDESK' '-' '0'
    Expect ($pat[0] -eq 'OK uploaded=0 downloaded=0 unreadable=0') "with nothing new, nothing is sent or fetched ($($pat[0]))"

    # What GitHub holds: files that say nothing without the office key.
    $months = @(Invoke-RestMethod -Uri "$api/contents/logs?ref=$officeBranch" -Headers $gh | ForEach-Object { $_ })
    Expect ($months.Count -eq 1 -and $months[0].name -match '^\d{4}-\d{2}$') "the branch has one month of print logs ($($months.name -join ', '))"
    $stored = @(Invoke-RestMethod -Uri "$api/contents/logs/$($months[0].name)?ref=$officeBranch" -Headers $gh | ForEach-Object { $_ })
    Expect ($stored.Count -eq 2) "holding one file per person ($($stored.Count))"
    Expect (@($stored | Where-Object { $_.name -notmatch '^[0-9a-f]{20}\.pbl$' }).Count -eq 0) "named without the person's or the PC's name ($($stored.name -join ', '))"
    foreach ($entry in $stored) {
        $raw = [Text.Encoding]::GetEncoding(28591).GetString([Convert]::FromBase64String((Invoke-RestMethod -Uri $entry.url -Headers $gh).content))
        Expect (-not ($raw -match 'Office check|FRONTDESK|BACKOFFICE|Document|Billing')) "$($entry.name) ($($raw.Length) bytes) shows no document, PC or field name"
    }

    # This PC joins with the same key, as "-OfficeKey" on the install line does, and PrintBill does the rest by itself.
    $mine = "Office check $env:COMPUTERNAME.txt"
    Expect ((Tool @('addrecord', $mine, '3.75') 'add.txt')[0] -eq 'OK') "a job was added to this PC's print log"
    $code = Run $Exe @('/install', "/officekey:$((Get-Content $keyFile -Raw).Trim())") 240
    Get-Content $log | Where-Object { $_ -match 'Office|WARNING' } | ForEach-Object { Write-Host "    $_" }
    Expect ($code -eq 0) "setup with /officekey finished with code 0 (got $code)"
    Expect (Select-String -Path $log -SimpleMatch "Office billing: joined, repository $Repo" -Quiet) "and says this PC has joined"
    Expect ((Test-Path $pcKey) -or (Select-String -Path $log -SimpleMatch 'only: the PC' -Quiet)) "the key is kept for the whole PC"
    if (Test-Path $pcKey) {
        $kept = [Text.Encoding]::GetEncoding(28591).GetString([IO.File]::ReadAllBytes($pcKey))
        Expect (-not ($kept -match 'PBOFFICE1|ghs_|github_pat_')) "and is not readable in the file it is kept in"
    }
    $sent = $false
    foreach ($i in 1..40) {
        if ((Test-Path $activity) -and (Select-String -Path $activity -Pattern 'Office billing: sent [1-9]' -Quiet)) { $sent = $true; break }
        Start-Sleep -Seconds 5
    }
    Get-Content $activity -ErrorAction SilentlyContinue | Where-Object { $_ -match 'Office' } | ForEach-Object { Write-Host "    $_" }
    Expect $sent "the running PrintBill sent this PC's print log by itself, within a few minutes of starting"
    Expect (@(Get-ChildItem (Join-Path $dataDir 'office\received') -Filter *.json -ErrorAction SilentlyContinue).Count -ge 2) "and received Pat's and Sam's"
    Expect ((RunningCopies).Count -eq 1) "PrintBill is still running"
    $mineJob = "^JOB $([regex]::Escape($env:USERNAME))@$([regex]::Escape($env:COMPUTERNAME)) \| $([regex]::Escape($mine)) \| 3\.750*$"
    $pat = PersonUntil 'Pat' 'FRONTDESK' $mineJob
    Expect (@($pat | Where-Object { $_ -match $mineJob }).Count -eq 1) "Pat received the job printed on this PC"

    # Somebody with the repository but not the office's key: nothing can be read.
    $otherKey = Join-Path $officeRoot 'other.key'
    $p = Start-Process -FilePath $Harness -ArgumentList @('officekey', (Join-Path $env:TEMP 'unused.db'), "`"$otherKey`"", $Repo, $officeBranch, $Token) -PassThru -WorkingDirectory (Split-Path $Harness)
    $null = $p.Handle
    if (-not $p.WaitForExit(60000)) { $p.Kill(); throw "FAILED: making a second key did not finish" }
    $eve = Person 'Eve' 'ELSEWHERE' '-' '0' $otherKey
    Expect ($eve[0] -match 'unreadable=[1-9]' -and @($eve | Where-Object { $_ -match '^RECEIVED jobs=0 ' }).Count -eq 1 -and @($eve | Where-Object { $_ -match '^JOB ' }).Count -eq 0) "with another key the same files cannot be read ($($eve[0]))"

    Expect ((Tool @('officeleave') 'leave.txt')[0] -eq 'LEFT') "this PC left office billing again"
    Expect (-not (Test-Path $pcKey)) "and the key is gone from the PC"
}
finally {
    Remove-Item $pcKey -Force -ErrorAction SilentlyContinue
    Remove-Item $officeRoot -Recurse -Force -ErrorAction SilentlyContinue
    try { $null = Invoke-RestMethod -Method Delete -Uri "$api/git/refs/heads/$officeBranch" -Headers $gh; Write-Host "  branch $officeBranch removed" }
    catch { Write-Host "  NOTE: the branch $officeBranch could not be removed: $($_.Exception.Message)" }
}

# ---------------------------------------------------------------- 2. the install script against the real repository
$releaseCopy = Join-Path $env:TEMP "printbill-release-$PID.exe"
$latest = Invoke-RestMethod -Uri "https://api.github.com/repos/$Repo/releases/latest" -Headers @{ 'User-Agent' = 'PrintBill-check'; 'Authorization' = "Bearer $Token" }
$releaseVersion = $latest.tag_name.TrimStart('v')
Write-Host ""
Write-Host "Newest release on GitHub: $releaseVersion"
if ([version]$releaseVersion -lt [version]'1.7.3') {
    Step "2. Install-PrintBill.ps1: skipped, release $releaseVersion is from before /install existed"
} else {
    Step "2. Install-PrintBill.ps1 downloads the newest release from GitHub (Windows PowerShell)"
    $script = Join-Path $PSScriptRoot '..\Install-PrintBill.ps1'
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File $script -Token $Token -Repo $Repo -ColorPrice 0.65 | ForEach-Object { Write-Host "    $_" }
    Expect ($LASTEXITCODE -eq 0) "the script finished without an error (exit $LASTEXITCODE)"
    Expect ((VersionOf $installed) -eq $releaseVersion) "the installed copy is now the published release $releaseVersion"
    # Kept for check 11b: the published release exactly as an office PC has it.
    Copy-Item $installed $releaseCopy -Force
    Expect (Select-String -Path $log -SimpleMatch 'Color 0.65' -Quiet) "the script's price was saved"
    Start-Sleep -Seconds 4
    $copies = RunningCopies
    Expect ($copies.Count -eq 1 -and $copies[0].Path -eq $installed) "the published release is running"

    if ($public) {
        Step "2b. The one-line setup, script fetched straight from GitHub"
        $oneLine = "& ([scriptblock]::Create((Invoke-RestMethod 'https://raw.githubusercontent.com/$Repo/main/Install-PrintBill.ps1'))) -Repo $Repo -Token $Token -ColorPrice 0.70"
        powershell.exe -NoProfile -ExecutionPolicy Bypass -Command $oneLine | ForEach-Object { Write-Host "    $_" }
        Expect ($LASTEXITCODE -eq 0) "the one-liner finished without an error (exit $LASTEXITCODE)"
        Expect (Select-String -Path $log -SimpleMatch 'Color 0.70' -Quiet) "the one-liner's price was saved"
        Start-Sleep -Seconds 4
        $copies = RunningCopies
        Expect ($copies.Count -eq 1 -and $copies[0].Path -eq $installed) "PrintBill is running after the one-liner"
    }
}

# ---------------------------------------------------------------- 3. the self-update swap on a running copy
Step "3. Self-update: download from GitHub, verify, self-test, swap while the installed copy is running"
# Put the fresh build in as the installed, running copy, so that the newest release is "another version" to swap to.
& $installed /stop; Start-Sleep -Seconds 3
Copy-Item $Exe $installed -Force
Start-Process -FilePath $installed -ArgumentList '/startup'
Start-Sleep -Seconds 5
$copies = RunningCopies
Expect ($copies.Count -eq 1 -and (VersionOf $installed) -eq $builtVersion) "version $builtVersion is installed and running"
$runningId = $copies[0].Id

$staged = Join-Path $installDir 'PrintBill.new.exe'
$out = Join-Path $env:TEMP 'printbill-update-out.txt'
$harnessArgs = @('upd', (Join-Path $env:TEMP 'unused.db'), 'https://api.github.com', $Repo, $Token, $staged, 'apply', 'as:0.0.1')
$p = Start-Process -FilePath $Harness -ArgumentList $harnessArgs -PassThru -RedirectStandardOutput $out -WorkingDirectory (Split-Path $Harness)
$null = $p.Handle
if (-not $p.WaitForExit(180000)) { $p.Kill(); throw "FAILED: the update steps did not finish" }
Get-Content $out | ForEach-Object { Write-Host "    $_" }
Expect (Select-String -Path $out -SimpleMatch 'CHECK Available' -Quiet) "GitHub was asked and a release was found (with the token)"
Expect (Select-String -Path $out -SimpleMatch 'DOWNLOAD ok' -Quiet) "downloaded and verified (size, SHA-256, identity, version)"
Expect (Select-String -Path $out -SimpleMatch 'SELFTEST ok' -Quiet) "the downloaded version passed its start-up test"
Expect (Select-String -Path $out -SimpleMatch 'APPLY ok' -Quiet) "swapped in while version $builtVersion was still running"
Expect ((VersionOf $installed) -eq $releaseVersion) "the installed file is now version $releaseVersion"
Expect (Test-Path (Join-Path $installDir 'PrintBill.old.exe')) "the previous version is kept aside until the new one is up"
Expect ((Get-Process -Id $runningId -ErrorAction SilentlyContinue) -ne $null) "the old copy is still running at this point (its file was renamed under it)"

# In real use the old copy closes itself straight after the swap; here it is told to.
& $installed /stop
$deadline = (Get-Date).AddSeconds(45)
do {
    Start-Sleep -Seconds 2
    $copies = RunningCopies
    $settled = ($copies.Count -eq 1 -and $copies[0].Id -ne $runningId -and -not (Test-Path (Join-Path $installDir 'PrintBill.old.exe')))
} until ($settled -or (Get-Date) -gt $deadline)
Expect ((Get-Process -Id $runningId -ErrorAction SilentlyContinue) -eq $null) "the old copy has closed"
Expect ($copies.Count -eq 1 -and $copies[0].Path -eq $installed) "the new copy took over and is running"
Expect (-not (Test-Path (Join-Path $installDir 'PrintBill.old.exe'))) "the previous version was cleaned up"
Expect (-not (Test-Path $staged)) "nothing is left waiting"

& $installed /stop
Start-Sleep -Seconds 3
Expect ((RunningCopies).Count -eq 0) "/stop closes it"

# ---------------------------------------------------------------- 4. what a PC without a token sees
if ($public) {
    Step "4. Update check and download with no token at all (public repository)"
    $plain = Join-Path $env:TEMP 'printbill-notoken.exe'
    Remove-Item $plain -ErrorAction SilentlyContinue
    $p = Start-Process -FilePath $Harness -ArgumentList @('upd', (Join-Path $env:TEMP 'unused.db'), 'https://api.github.com', $Repo, '-', $plain, 'as:0.0.1') -PassThru -RedirectStandardOutput $out -WorkingDirectory (Split-Path $Harness)
    $null = $p.Handle
    if (-not $p.WaitForExit(120000)) { $p.Kill(); throw "FAILED: the check without a token did not finish" }
    Get-Content $out | ForEach-Object { Write-Host "    $_" }
    if (Select-String -Path $out -SimpleMatch 'refused the request for now' -Quiet) {
        # GitHub rations requests without a token per address, and this build machine shares its address with many others.
        Write-Host "  skip GitHub is rationing this build machine's address right now; an office PC has its own address"
    } else {
        Expect (Select-String -Path $out -SimpleMatch 'CHECK Available' -Quiet) "GitHub answered without a token"
        Expect (Select-String -Path $out -SimpleMatch 'DOWNLOAD ok' -Quiet) "downloaded and verified without a token"
    }
    # The quick question every PC asks every 5 minutes goes to GitHub's web site, which is not rationed like the API.
    Expect (Select-String -Path $out -SimpleMatch "WEB $releaseVersion" -Quiet) "GitHub's web site names release $releaseVersion as the newest"
    Expect (Select-String -Path $out -SimpleMatch 'QUICK UpToDate' -Quiet) "and a PC already on it is told so without the API being asked at all"
    Remove-Item $plain -ErrorAction SilentlyContinue
}

# ---------------------------------------------------------------- 5. the hand-over at an update
# Versions up to 1.7.29 started the new version as a child while their own socket for print jobs was open.
# Windows hands a child every open socket, so the port stayed "in use" for as long as the new copy ran and
# PrintBill received nothing after an update until it was restarted. Here a stand-in for such an old version
# does exactly that, and the PrintBill it starts must end up receiving.
Step "5. After an update PrintBill receives print jobs, also when the version it replaces passed on its open socket"
# "/stop" with nothing running waits up to 5 seconds for a PrintBill to appear, and would then stop the very copy
# this check is about to start. So it is waited for, until it has ended and no PrintBill is left.
function StopAndWait {
    $stopper = Start-Process -FilePath $installed -ArgumentList '/stop' -PassThru
    $null = $stopper.Handle
    if (-not $stopper.WaitForExit(20000)) { $stopper.Kill() }
    foreach ($i in 1..20) {
        if (@(Get-Process PrintBill -ErrorAction SilentlyContinue).Count -eq 0) { return }
        Start-Sleep -Seconds 1
    }
    foreach ($left in @(Get-Process PrintBill -ErrorAction SilentlyContinue)) {
        Write-Host "    still running after /stop: pid $($left.Id), answering Windows: $($left.Responding); closing it by force"
        Stop-Process -Id $left.Id -Force -ErrorAction SilentlyContinue
        try { $left.WaitForExit(15000) | Out-Null } catch { }
    }
}
function HandOver($label) {
    StopAndWait
    $before = if (Test-Path $activity) { @(Get-Content $activity).Count } else { 0 }
    $out = Join-Path $env:TEMP 'printbill-handover.txt'
    Remove-Item $out -Force -ErrorAction SilentlyContinue
    $p = Start-Process -FilePath $Harness -ArgumentList @('inheritspawn', "`"$(Join-Path $env:TEMP 'unused.db')`"", "`"$out`"", '9101', "`"$installed`"") -PassThru -WorkingDirectory (Split-Path $Harness)
    $null = $p.Handle
    if (-not $p.WaitForExit(60000)) { $p.Kill(); throw "FAILED: the stand-in for the old version did not finish" }
    Write-Host "    $label> $((Get-Content $out -Raw).Trim()) (version $(VersionOf $installed))"
    # Receiving: PrintBill says so when it starts, or a moment later once the port is free.
    # Not receiving: it says so when it starts and has not taken it back 40 seconds later.
    $verdict = 'said nothing'
    $new = @()
    foreach ($i in 1..20) {
        Start-Sleep -Seconds 2
        $new = @(Get-Content $activity -ErrorAction SilentlyContinue | Select-Object -Skip $before)
        if (@($new | Where-Object { $_ -match 'started for .*\. Receiving on port 9101|Receiving print jobs on port 9101' }).Count -gt 0) { $verdict = 'receiving'; break }
    }
    if ($verdict -ne 'receiving' -and @($new | Where-Object { $_ -match 'Not receiving yet|NOT receiving|Cannot receive print jobs' }).Count -gt 0) { $verdict = 'cannot receive' }
    $new | ForEach-Object { Write-Host "    $label> $_" }
    foreach ($running in @(Get-Process PrintBill -ErrorAction SilentlyContinue)) {
        Write-Host "    $label> running: pid $($running.Id), started $($running.StartTime.ToString('HH:mm:ss')), answering Windows: $($running.Responding)"
    }
    return $verdict
}
# The newest published release first: up to 1.7.29 it must show the fault, which proves this check catches it.
$published = HandOver "release $releaseVersion"
if ([version]$releaseVersion -le [version]'1.7.29') {
    Expect ($published -eq 'cannot receive') "release $releaseVersion shows the fault this check is for: the port is in use although nothing is listening on it any more ($published)"
} else {
    Expect ($published -eq 'receiving') "release $releaseVersion is receiving after the hand-over ($published)"
}
# Clear the stage for this build: the copy with the fault is closed (by force if it does not answer), and
# its file is free only once Windows has finished removing the process.
StopAndWait
$copied = $false
foreach ($try in 1..20) {
    try { Copy-Item $Exe $installed -Force -ErrorAction Stop; $copied = $true; break } catch { Start-Sleep -Seconds 1 }
}
Expect $copied "this build was put in place of release $releaseVersion"
$fresh = HandOver "this build"
Expect ($fresh -eq 'receiving') "this build is receiving print jobs after the same hand-over ($fresh)"
Start-Sleep -Seconds 3
$copies = @(Get-Process PrintBill -ErrorAction SilentlyContinue)
$copies | ForEach-Object { Write-Host "    running: pid $($_.Id), started $($_.StartTime.ToString('HH:mm:ss'))" }
Expect ($copies.Count -eq 1) "and exactly one PrintBill is running ($($copies.Count))"
StopAndWait
Expect ((RunningCopies).Count -eq 0) "/stop closes it"

# ================================================================ stability
# From here on the checks use PrintBill the way a person and a printer do. A stand-in printer on this PC takes
# what PrintBill sends on, and the billing prompt is answered on screen (through Windows' UI Automation).
$shots = Join-Path $(if ($env:RUNNER_TEMP) { $env:RUNNER_TEMP } else { $env:TEMP }) 'printbill-shots'
New-Item -ItemType Directory -Path $shots -Force | Out-Null
$printerPort = 9123
$printerDir = Join-Path $env:TEMP "printbill-printer-$PID"
New-Item -ItemType Directory -Path $printerDir -Force | Out-Null
$printerOut = Join-Path $printerDir 'printer.txt'
$printerStop = Join-Path $printerDir 'stop.txt'
$script:printerProcess = $null
$hold = Join-Path $dataDir 'hold'
$activity = Join-Path $dataDir 'activity-log.txt'

function Drive($arguments, $seconds = 150) {
    $out = Join-Path $printerDir ("drive-" + [Guid]::NewGuid().ToString('N').Substring(0, 8) + ".txt")
    $p = Start-Process -FilePath $Harness -ArgumentList (@($arguments[0], "`"$(Join-Path $env:TEMP 'unused.db')`"", "`"$out`"") + @($arguments | Select-Object -Skip 1 | ForEach-Object { "`"$_`"" })) -PassThru -WorkingDirectory (Split-Path $Harness)
    $null = $p.Handle
    if (-not $p.WaitForExit($seconds * 1000)) { $p.Kill(); throw "FAILED: the harness did not finish ($($arguments[0]))" }
    if (-not (Test-Path $out)) { throw "FAILED: the harness wrote nothing ($($arguments[0]))" }
    return ,@(Get-Content $out)
}
# A picture of one PrintBill window as it is on screen (only that window).
function Picture($name, $title = 'PrintBill - billing number needed') {
    $p = Start-Process -FilePath $Harness -ArgumentList @('screen', "`"$(Join-Path $env:TEMP 'unused.db')`"", "`"$(Join-Path $shots "$name.png")`"", "`"$title`"") -PassThru -WorkingDirectory (Split-Path $Harness)
    $null = $p.WaitForExit(30000)
}
function StartPrinter {
    Remove-Item $printerStop -Force -ErrorAction SilentlyContinue
    $before = @(Get-Content $printerOut -ErrorAction SilentlyContinue | Where-Object { $_ -like 'LISTENING*' }).Count
    $script:printerProcess = Start-Process -FilePath $Harness -ArgumentList @('fakeprinter', "`"$(Join-Path $printerDir 'printer-unused.db')`"", "`"$printerOut`"", "$printerPort", "`"$(Join-Path $printerDir 'jobs')`"", "`"$printerStop`"") -PassThru -WorkingDirectory (Split-Path $Harness)
    foreach ($i in 1..60) {
        if (@(Get-Content $printerOut -ErrorAction SilentlyContinue | Where-Object { $_ -like 'LISTENING*' }).Count -gt $before) { return }
        Start-Sleep -Milliseconds 250
    }
    throw "FAILED: the stand-in printer did not start"
}
function StopPrinter {
    if (-not $script:printerProcess) { return }
    Set-Content -Path $printerStop -Value 'stop'
    if (-not $script:printerProcess.WaitForExit(15000)) { $script:printerProcess.Kill() }
    $script:printerProcess = $null
}
function PrinterJobs { return ,@(Get-Content $printerOut -ErrorAction SilentlyContinue | Where-Object { $_ -like 'JOB *' }) }
function PrinterGot($count, $seconds = 20) {
    foreach ($i in 1..($seconds * 4)) { if ((PrinterJobs).Count -ge $count) { return $true }; Start-Sleep -Milliseconds 250 }
    return $false
}
# A document of its own for each job, so that what the printer gets can be matched to what was printed.
function NewDocument($n) {
    $file = Join-Path $printerDir "PrintBill job $n.txt"
    Set-Content -Path $file -Value (("PrintBill end to end job $n line`r`n" * (150 + 10 * $n)) + [char]12) -Encoding ascii -NoNewline
    return $file
}
function Fingerprint($file) { "$((Get-Item $file).Length) $((Get-FileHash $file -Algorithm SHA256).Hash.Substring(0, 16))" }
function PrintToBilling($file) {
    $sent = Join-Path $printerDir 'sendraw.txt'
    $p = Start-Process -FilePath $Harness -ArgumentList @('sendraw', "`"$(Join-Path $env:TEMP 'unused.db')`"", '"Billing Printer"', "`"$file`"") -PassThru -RedirectStandardOutput $sent -WorkingDirectory (Split-Path $Harness)
    $null = $p.Handle
    if (-not $p.WaitForExit(60000)) { $p.Kill(); throw "FAILED: sending a job to the Billing Printer did not finish" }
    if (-not (Select-String -Path $sent -SimpleMatch 'SENT ok' -Quiet)) { Get-Content $sent | ForEach-Object { Write-Host "    $_" }; throw "FAILED: Windows did not take a job for the Billing Printer" }
}
function PrintDocument($n) { $file = NewDocument $n; PrintToBilling $file; return $file }
function Answer($billing, $kind, $action, $wait = 90) {
    $line = (Drive @('answer', $billing, $kind, $action, "$wait") ($wait + 120))[0]
    Write-Host "    prompt> $line"
    return $line
}
function Records { return ,(Drive @('records')) }
function RecordCount { [int]((Records)[0] -replace '^RECORDS ', '') }
function LastRecord { $all = Records; return $all[$all.Count - 1] }
function HeldNow { @(Get-ChildItem -Path $hold -Filter '*.prn' -ErrorAction SilentlyContinue) }
function HoldEmpty($seconds = 15) {
    foreach ($i in 1..($seconds * 4)) { if ((HeldNow).Count -eq 0) { return $true }; Start-Sleep -Milliseconds 250 }
    return $false
}
function HeldAtLeast($count, $seconds = 60) {
    foreach ($i in 1..($seconds * 4)) { if ((HeldNow).Count -ge $count) { return $true }; Start-Sleep -Milliseconds 250 }
    return $false
}
function IsReceiving($processId) { @(Get-NetTCPConnection -LocalPort 9101 -State Listen -ErrorAction SilentlyContinue | Where-Object { $_.OwningProcess -eq $processId }).Count -ge 1 }
function WaitReceiving($seconds = 40, $notId = 0) {
    foreach ($i in 1..($seconds * 2)) {
        $c = RunningCopies
        if ($c.Count -eq 1 -and $c[0].Id -ne $notId -and (IsReceiving $c[0].Id)) { return $true }
        Start-Sleep -Milliseconds 500
    }
    return $false
}
function ActivityCount { if (Test-Path $activity) { @(Get-Content $activity).Count } else { 0 } }
function ActivitySince($count) { return ,@(Get-Content $activity -ErrorAction SilentlyContinue | Select-Object -Skip $count) }
function Stats { $line = (Drive @('procstats', "$((RunningCopies)[0].Id)"))[0]; Write-Host "    $line"; return $line }
function StatOf($line, $name) { if ($line -match "$name=(\d+)") { return [int]$Matches[1] }; throw "FAILED: no '$name' in '$line'" }
function PrinterMark { $script:printerAt = (PrinterJobs).Count }
function PrinterGotMore($count = 1, $seconds = 20) { return (PrinterGot ($script:printerAt + $count) $seconds) }
function LastAtPrinter { return ((PrinterJobs)[-1] -replace '^JOB \d+ ', '') }

# Each check from here on is a section of its own. One that fails is noted and cleaned up after, and the rest
# still run, so that a single run says everything that is wrong. The run fails at the very end if any did.
$script:installedIs = ''
$script:checksOn = $false
$script:leftOut = 0
function CleanSlate {
    try { StopAndWait } catch { }
    Get-Process UiShots -ErrorAction SilentlyContinue | Where-Object { -not $script:printerProcess -or $_.Id -ne $script:printerProcess.Id } | ForEach-Object { Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue }
    Remove-Item -Path (Join-Path $hold '*') -Force -ErrorAction SilentlyContinue
    Get-PrintJob -PrinterName 'Billing Printer' -ErrorAction SilentlyContinue | Remove-PrintJob -ErrorAction SilentlyContinue
    foreach ($name in 'test-start-fault.txt', 'update-skip.txt', 'restarts.txt') { Remove-Item (Join-Path $dataDir $name) -Force -ErrorAction SilentlyContinue }
    $script:checksOn = $false
}
function Section($title, [scriptblock]$body) {
    if ($Only -and $title -notmatch $Only) { $script:leftOut += 1; return }
    Step $title
    $mark = ActivityCount
    try { . $body }
    catch {
        Write-Host "  FAILED here: $($_.Exception.Message)"
        $script:later += "$title :: $($_.Exception.Message)"
        try { (ActivitySince $mark) | Select-Object -Last 30 | ForEach-Object { Write-Host "      activity> $_" } } catch { }
        try { Get-Process PrintBill* -ErrorAction SilentlyContinue | ForEach-Object { Write-Host "      running> $($_.ProcessName) pid $($_.Id)" } } catch { }
        CleanSlate
    }
}
# This build installed and running, sending to the stand-in printer; nothing held, no prompt open.
# -Checks starts it with the switch that lets the checks make it fail on purpose.
function Ready([switch]$Checks) {
    $fine = $script:installedIs -eq 'build' -and (RunningCopies).Count -eq 1 -and (HeldNow).Count -eq 0 -and $script:checksOn -eq [bool]$Checks
    if (-not $fine) {
        CleanSlate
        if ($script:installedIs -ne 'build') {
            $code = Run $Exe @('/install', "/printer:127.0.0.1:$printerPort", '/bw:0.10', '/color:0.50', '/updates:off', '/nostart') 240
            if ($code -ne 0) { throw "FAILED: this build could not be installed (code $code)" }
            $script:installedIs = 'build'
        }
        if ($Checks) { $env:PRINTBILL_CHECKS = '1' }
        Start-Process -FilePath $installed -ArgumentList '/startup'
        if ($Checks) { Remove-Item Env:PRINTBILL_CHECKS }
        $script:checksOn = [bool]$Checks
    }
    if (-not $script:printerProcess -or $script:printerProcess.HasExited) { StartPrinter }
    if (-not (WaitReceiving)) { throw "FAILED: PrintBill is not running and receiving" }
}
function InstalledVersion { try { return VersionOf $installed } catch { return '' } }
function WaitActivity($mark, $pattern, $seconds) {
    foreach ($i in 1..$seconds) {
        if (@((ActivitySince $mark) | Where-Object { $_ -match $pattern }).Count -ge 1) { return $true }
        Start-Sleep -Seconds 1
    }
    return $false
}

if ($madePrinter) {
    StopAndWait
    Remove-Item -Path (Join-Path $hold '*') -Force -ErrorAction SilentlyContinue
    Get-PrintJob -PrinterName 'Billing Printer' -ErrorAction SilentlyContinue | Remove-PrintJob -ErrorAction SilentlyContinue

    Section "6. The whole way: printed to the Billing Printer, asked about on screen, sent to the printer, written to the print log" {
        Ready
        # Who has which port, as PrintBill would say it when it cannot have its own.
        $own = Drive @('portowner', '9101')
        $own | ForEach-Object { Write-Host "    $_" }
        Expect ($own[0] -match "^HOLDER PrintBill \| process $((RunningCopies)[0].Id) \| user $([regex]::Escape($env:USERNAME)) \| same person True$") "Windows names this person's own PrintBill as the one on port 9101"
        $printerHolder = Drive @('portowner', "$printerPort")
        $printerHolder | ForEach-Object { Write-Host "    $_" }
        Expect ($printerHolder[0] -like 'HOLDER UiShots | *' -and $printerHolder[1] -like "SAYS Port $printerPort on this PC is in use by the program ""UiShots""*") "and another program on another port by its name"
        Expect ((Drive @('portowner', '9177'))[0] -eq 'NOBODY') "and nobody on a port that is free"

        $records = RecordCount
        PrinterMark
        $doc = PrintDocument 1
        $said = Answer '-' 'none' 'look'
        Expect ($said -like 'DONE look*') "the billing prompt came up on screen for a document printed to the Billing Printer"
        Picture '6a-prompt'
        $said = Answer '4711' 'bw' 'print'
        Expect ($said -like 'DONE print | prompt closed*') "typing a billing number, choosing Black & White and pressing Print closes the prompt"
        Expect (PrinterGotMore) "the printer received a job"
        Expect ((LastAtPrinter) -eq (Fingerprint $doc)) "and it is the document that was printed, byte for byte ($(Fingerprint $doc))"
        Expect (HoldEmpty) "nothing is left held"
        Expect ((RecordCount) -eq $records + 1) "the print log has one more record"
        $record = LastRecord
        Write-Host "    $record"
        Expect ($record -match '^RECORD \d+ \| PrintBill check PrintBill job 1\.txt \| 4711 \| (\d+) \| BW \| ([\d.]+)$') "for this document, billing number 4711, black and white"
        Expect ([decimal]$Matches[2] -eq [int]$Matches[1] * 0.10d) "at 10 cents a page ($($Matches[1]) pages, $($Matches[2]))"
        Expect (Select-String -Path $activity -SimpleMatch 'Logged: "PrintBill check PrintBill job 1.txt", billing number 4711' -Quiet) "and the activity record says so"
    }

    Section "6b. Color, on the no-charge billing number" {
        Ready
        PrinterMark
        $doc = PrintDocument 2
        $said = Answer '1' 'color' 'print'
        Expect ($said -like 'DONE print | prompt closed*') "a color job on billing number 1 (no charge) goes through"
        Expect (PrinterGotMore) "the printer received it"
        Expect ((LastAtPrinter) -eq (Fingerprint $doc)) "unchanged"
        $record = LastRecord
        Write-Host "    $record"
        Expect ($record -match '^RECORD \d+ \| PrintBill check PrintBill job 2\.txt \| 1 \| \d+ \| COLOR \| 0\.00$') "it is on the print log as color, at no charge"
    }

    Section "6c. Print pressed without a billing number" {
        Ready
        PrinterMark
        $doc = PrintDocument 3
        $said = Answer '-' 'none' 'print'
        Expect ($said -like 'DONE print | prompt still open | status: Enter a billing number first*') "pressing Print without a billing number is refused ($said)"
        Start-Sleep -Seconds 1
        Expect ((PrinterJobs).Count -eq $script:printerAt) "and nothing was sent to the printer"
        $said = Answer '4712' 'color' 'print'
        Expect ($said -like 'DONE print | prompt closed*') "with a billing number, and Color chosen, it prints"
        Expect (PrinterGotMore) "the printer received it"
        $record = LastRecord
        Write-Host "    $record"
        Expect ($record -match '^RECORD \d+ \| PrintBill check PrintBill job 3\.txt \| 4712 \| (\d+) \| COLOR \| ([\d.]+)$') "it is on the print log as color"
        Expect ([decimal]$Matches[2] -eq [int]$Matches[1] * 0.50d) "at 50 cents a page ($($Matches[1]) pages, $($Matches[2]))"
    }

    Section "6d. Cancel print: it asks first; No keeps the document, Yes discards it" {
        Ready
        $records = RecordCount
        PrinterMark
        $doc = PrintDocument 4
        $said = Answer '-' 'none' 'cancelno'
        Expect ($said -eq 'DONE cancelno | prompt still open') "the Cancel print button asks 'Cancel this print?'; answered No, the prompt stays ($said)"
        Expect ((HeldNow).Count -eq 1) "and the document is still held"
        $said = Answer '-' 'none' 'cancel'
        Expect ($said -like 'DONE cancel | prompt closed |*') "Cancel print, confirmed with Yes, closes the prompt ($said)"
        Expect (HoldEmpty) "the cancelled document is no longer held"
        Start-Sleep -Seconds 2
        Expect ((PrinterJobs).Count -eq $script:printerAt) "it was not sent to the printer"
        Expect ((RecordCount) -eq $records) "and it is not on the print log"
    }

    Section "6e. The printer is switched off, then on again" {
        Ready
        $records = RecordCount
        PrinterMark
        StopPrinter
        $doc = PrintDocument 5
        $said = Answer '4713' 'bw' 'print'
        Picture '6e-printer-off'
        Expect ($said -like 'DONE print | prompt still open | status: *still being held*') "with the printer switched off the prompt stays open and says the document is still held ($said)"
        Expect ((HeldNow).Count -eq 1) "the document is still held"
        Expect ((RecordCount) -eq $records) "nothing was written to the print log"
        Expect (Select-String -Path $activity -SimpleMatch 'Send FAILED: "PrintBill check PrintBill job 5.txt"' -Quiet) "and the activity record has the failed send"
        StartPrinter
        $said = Answer '-' 'none' 'tryagain'
        Expect ($said -like 'DONE tryagain | prompt closed*') "once the printer is back, Try again prints it"
        Expect (PrinterGotMore) "the printer received it"
        Expect ((LastAtPrinter) -eq (Fingerprint $doc)) "unchanged"
        Expect ((RecordCount) -eq $records + 1) "and now it is on the print log, once"
        Expect ((LastRecord) -match '\| PrintBill check PrintBill job 5\.txt \| 4713 \|') "with the billing number that was typed"
    }

    Section "6f. Five documents in a row" {
        Ready
        $records = RecordCount
        PrinterMark
        $burst = @(6..10 | ForEach-Object { PrintDocument $_ })
        Expect (HeldAtLeast 5 90) "five documents printed one after another are all held"
        foreach ($n in 6..10) {
            $said = Answer "47$n" 'bw' 'print'
            Expect ($said -like 'DONE print | prompt closed*') "prompt $($n - 5) of 5 was answered"
        }
        Expect (PrinterGotMore 5) "the printer received all five"
        $got = @((PrinterJobs) | Select-Object -Last 5 | ForEach-Object { $_ -replace '^JOB \d+ ', '' } | Sort-Object)
        $want = @($burst | ForEach-Object { Fingerprint $_ } | Sort-Object)
        Expect (($got -join ';') -eq ($want -join ';')) "each of them exactly once and unchanged"
        Expect (HoldEmpty) "nothing is left held"
        Expect ((RecordCount) -eq $records + 5) "and the print log has five more records"
    }

    Section "6g. PrintBill is stopped while a prompt is open, and started again" {
        Ready
        $records = RecordCount
        PrinterMark
        $doc = PrintDocument 11
        $said = Answer '-' 'none' 'look'
        Expect ($said -like 'DONE look*') "a prompt is open"
        StopAndWait
        Expect ((HeldNow).Count -eq 1) "PrintBill was stopped with the prompt open; the document is still held"
        Start-Process -FilePath $installed -ArgumentList '/startup'
        $said = Answer '4714' 'bw' 'print'
        Expect ($said -like 'DONE print | prompt closed*') "started again, PrintBill asks about the held document by itself and prints it"
        Expect (PrinterGotMore) "the printer received it"
        Expect ((LastAtPrinter) -eq (Fingerprint $doc)) "unchanged"
        Expect ((RecordCount) -eq $records + 1) "and it is on the print log"
    }

    Section "6h. Twenty more documents, watching what the running PrintBill holds on to" {
        Ready -Checks
        PrinterMark
        # PrintBill is first told to clear away what it no longer uses, so that what is measured is what it really keeps.
        # (Not called Measure: PowerShell has a command of its own by that name.)
        function Holding {
            $mark = ActivityCount
            if ((Drive @('signal', 'test-gc'))[0] -ne 'SENT') { throw "FAILED: PrintBill did not take the request to clear up" }
            if (-not (WaitActivity $mark 'Check: memory in use after a clean-up: (\d+) KB' 30)) { throw "FAILED: PrintBill did not report its memory" }
            $kb = [int](((ActivitySince $mark) | Where-Object { $_ -match 'memory in use after a clean-up: (\d+) KB' } | Select-Object -Last 1) -replace '^.*clean-up: (\d+) KB.*$', '$1')
            $line = "$(Stats) ownKB=$kb"
            return $line
        }
        function Growth($before, $after, $what) {
            $grew = @{}
            foreach ($name in 'handles', 'threads', 'gdi', 'user', 'ownKB', 'privateMB') {
                $grew[$name] = (StatOf $after $name) - (StatOf $before $name)
                Write-Host "    $name grew by $($grew[$name]) $what"
            }
            return $grew
        }
        # Answered with plain Windows messages, not through the accessibility route the other checks use: Windows keeps
        # a window that was looked at through accessibility alive for a while on behalf of whoever looked, and that
        # would be counted here as something PrintBill keeps.
        function AnswerPlain($billing, $kind) {
            $line = (Drive @('answerplain', $billing, $kind, '90') 210)[0]
            if ($line -notlike 'DONE print | prompt closed*') { throw "FAILED: a prompt was not answered ($line)" }
        }
        foreach ($n in 12..14) { $null = PrintDocument $n; AnswerPlain "48$n" 'bw' }
        $statsBefore = Holding
        foreach ($n in 15..34) {
            $null = PrintDocument $n
            AnswerPlain "48$n" $(if ($n % 2) { 'bw' } else { 'color' })
        }
        Expect (PrinterGotMore 23) "twenty-three more documents were printed, answered and sent on"
        Expect (HoldEmpty) "nothing is left held"
        $record = LastRecord
        Write-Host "    $record"
        Expect ($record -match '^RECORD \d+ \| PrintBill check PrintBill job 34\.txt \| 4834 \| \d+ \| COLOR \| ') "the last of them is on the print log with the billing number and the choice that were entered"
        Start-Sleep -Seconds 5
        $statsAfter = Holding
        $grew = Growth $statsBefore $statsAfter 'over 20 jobs'
        # Something left behind for every job would show as 20 or more.
        Later ($grew['gdi'] -le 15) "20 more jobs did not each leave a drawing object behind (grew by $($grew['gdi']), limit 15)"
        Later ($grew['user'] -le 15) "nor a window (grew by $($grew['user']), limit 15)"
        Later ($grew['handles'] -le 25) "nor handles (grew by $($grew['handles']), limit 25)"
        Later ($grew['threads'] -le 6) "nor a thread (grew by $($grew['threads']), limit 6)"
        Later ($grew['ownKB'] -le 2000) "and its own memory after a clean-up is where it was (grew by $($grew['ownKB']) KB, limit 2000)"

        # The same again answered through the accessibility route (as a screen reader would use the prompt).
        PrinterMark
        foreach ($n in 100..119) {
            $null = PrintDocument $n
            $said = Answer "49$n" $(if ($n % 2) { 'bw' } else { 'color' }) 'print'
            if ($said -notlike 'DONE print | prompt closed*') { throw "FAILED: job $n was not answered ($said)" }
        }
        Expect (PrinterGotMore 20) "twenty more were answered through the accessibility route"
        Start-Sleep -Seconds 5
        $statsRoute = Holding
        $grewRoute = Growth $statsAfter $statsRoute 'over 20 jobs answered through the accessibility route'
        # Windows keeps a window that was looked at through accessibility in memory after it has closed, for as long as
        # the program runs (measured: still there seven minutes later). Such a window must not keep a drawing object
        # with it: Windows gives a program 10,000 of them, and a prompt is answered for every document printed. Up to
        # 1.7.35 each kept one (its font); now a window gives it back as it closes (Ui.GiveBackFont).
        Later ($grewRoute['gdi'] -le 15) "prompts answered through the accessibility route do not each leave a drawing object behind either (grew by $($grewRoute['gdi']), limit 15)"
        Write-Host "    (the rest of what grew there comes with the accessibility route itself: answered with plain messages, nothing grows, as measured above)"
        if ($Only -match 'wait') {
            # For finding out (a run started by hand with 'wait' in what to run): does what was kept on behalf of the
            # accessibility route go away by itself?
            foreach ($minutes in 3, 7) {
                Start-Sleep -Seconds $(if ($minutes -eq 3) { 180 } else { 240 })
                $statsLater = Holding
                $null = Growth $statsAfter $statsLater "$minutes minutes after those jobs"
            }
        }
    }

    # The documents above came with "black and white" from Windows, which the prompt offers ready chosen.
    Section "6i. A job of which neither Windows nor its own data says whether it is color: the person has to choose" {
        Ready
        $nohint = Start-Process -FilePath $Harness -ArgumentList @('prompt-nohint', "`"$(Join-Path $printerDir 'nohint.db')`"") -PassThru -WorkingDirectory (Split-Path $Harness)
        $said = Answer '4799' 'none' 'print'
        Picture '6i-must-choose'
        if (-not $nohint.HasExited) { $nohint.Kill() }
        Expect ($said -like 'DONE print | prompt still open | status: Choose Black*White or Color*') "Print is refused until Black & White or Color is chosen ($said)"
    }

    Section "6j. Sending on through the real printer's entry in Windows (how some office PCs are set up)" {
        CleanSlate
        if (-not $script:printerProcess -or $script:printerProcess.HasExited) { StartPrinter }
        # A printer in Windows whose port leads to the stand-in printer.
        $viaWindows = 'Office Test Printer 2'
        $viaPort = "IP_127.0.0.1_$printerPort"
        if (-not (Get-PrinterPort -Name $viaPort -ErrorAction SilentlyContinue)) { Add-PrinterPort -Name $viaPort -PrinterHostAddress '127.0.0.1' -PortNumber $printerPort }
        if (-not (Get-Printer -Name $viaWindows -ErrorAction SilentlyContinue)) { Add-Printer -Name $viaWindows -DriverName 'Generic / Text Only' -PortName $viaPort }
        $code = Run $Exe @('/install', "`"/windowsprinter:$viaWindows`"", '/bw:0.10', '/color:0.50', '/updates:off', '/nostart') 240
        $script:installedIs = 'through Windows'
        Expect ($code -eq 0) "setup switched PrintBill to sending on through the Windows printer '$viaWindows' (got $code)"
        Start-Process -FilePath $installed -ArgumentList '/startup'
        Expect (WaitReceiving) "PrintBill is running and receiving"
        $records = RecordCount
        PrinterMark
        $mark = ActivityCount
        $doc = PrintDocument 70
        $said = Answer '4770' 'color' 'print'
        Expect ($said -like 'DONE print | prompt closed*') "the prompt is answered and closes"
        Expect (PrinterGotMore 1 90) "the printer received the document through its Windows entry"
        Expect ((LastAtPrinter) -eq (Fingerprint $doc)) "unchanged, byte for byte"
        Expect (HoldEmpty) "nothing is left held"
        Expect ((RecordCount) -eq $records + 1) "it is on the print log once"
        $record = LastRecord
        Write-Host "    $record"
        Expect ($record -match '^RECORD \d+ \| PrintBill check PrintBill job 70\.txt \| 4770 \| \d+ \| COLOR \| ') "with its billing number, as color"
        Expect (@((ActivitySince $mark) | Where-Object { $_ -like "*Sent to the printer: `"PrintBill check PrintBill job 70.txt`" -> *$viaWindows*" }).Count -eq 1) "and the activity record says it was sent to that printer"
        $left = $true
        foreach ($i in 1..40) { if (@(Get-PrintJob -PrinterName $viaWindows -ErrorAction SilentlyContinue).Count -eq 0) { $left = $false; break }; Start-Sleep -Milliseconds 500 }
        Expect (-not $left) "the Windows printer's queue is empty again"
        CleanSlate
    }

    Section "7. PrintBill comes back by itself after stopping unexpectedly, and stays stopped after three times in ten minutes" {
        CleanSlate
        Ready -Checks
        $mark = ActivityCount
        $first = (RunningCopies)[0].Id
        PrinterMark

        Expect ((Drive @('signal', 'test-screen-fault'))[0] -eq 'SENT') "a fault was made in one of PrintBill's windows"
        Start-Sleep -Seconds 3
        $c = RunningCopies
        Expect ($c.Count -eq 1 -and $c[0].Id -eq $first) "PrintBill is still running, the same copy"
        Expect (@((ActivitySince $mark) | Where-Object { $_ -match 'Problem: InvalidOperationException: A screen fault made on purpose' }).Count -eq 1) "the fault is in the activity record"
        # It is said in a note near the clock, not in a message that has to be answered: the next prompt is not held up.
        $doc = PrintDocument 40
        $said = Answer '4740' 'bw' 'print'
        Expect ($said -like 'DONE print | prompt closed*') "and a document printed right after it is asked about and printed, with nobody having to answer a message first"
        Expect (PrinterGotMore) "the printer received it"

        foreach ($round in 1..3) {
            $was = (RunningCopies)[0].Id
            Expect ((Drive @('signal', 'test-fault'))[0] -eq 'SENT') "time ${round}: a fault was made outside PrintBill's windows, where Windows ends the program"
            Expect (WaitReceiving 60 $was) "time ${round}: that copy is gone and a fresh one is running and receiving"
            if ($round -eq 1) {
                PrinterMark
                $doc = PrintDocument 41
                $said = Answer '4741' 'bw' 'print'
                Expect ($said -like 'DONE print | prompt closed*') "the fresh copy asks about a printed document and prints it"
                Expect (PrinterGotMore) "the printer received it"
            }
        }
        Expect ((Drive @('signal', 'test-fault'))[0] -eq 'SENT') "a fourth fault within ten minutes"
        $gone = $false
        foreach ($i in 1..40) { if ((RunningCopies).Count -eq 0) { $gone = $true; break }; Start-Sleep -Milliseconds 500 }
        Start-Sleep -Seconds 6
        (ActivitySince $mark) | ForEach-Object { Write-Host "    $_" }
        Expect ($gone -and (RunningCopies).Count -eq 0) "this time PrintBill stays stopped, so a fault that repeats cannot loop"
        $new = ActivitySince $mark
        Expect (@($new | Where-Object { $_ -match 'PrintBill stopped unexpectedly: InvalidOperationException: A fault made on purpose' }).Count -eq 4) "each stop is in the activity record with its cause"
        Expect (@($new | Where-Object { $_ -match 'PrintBill started itself again after stopping unexpectedly' }).Count -eq 3) "three times it started itself again"
        Expect (@($new | Where-Object { $_ -match 'has stopped 3 times within 10 minutes and is not starting itself again' }).Count -eq 1) "and the fourth time it says why it does not"
        Write-Host "    Windows' own crash window: $(@(Get-Process WerFault -ErrorAction SilentlyContinue).Count) open"
        CleanSlate
    }

    Section "8. '/stop' followed at once by a start leaves PrintBill running" {
        Ready
        foreach ($round in 1..5) {
            $was = (RunningCopies)[0].Id
            $stopper = Start-Process -FilePath $installed -ArgumentList '/stop' -PassThru
            $null = $stopper.Handle
            $null = $stopper.WaitForExit(20000)
            Start-Process -FilePath $installed -ArgumentList '/startup'
            Expect (WaitReceiving 40 $was) "time ${round}: the copy that was told to stop is gone and a new one is running and receiving"
        }
    }

    Section "9. The start-up test a new version must pass before it replaces the running one" {
        Ready
        $was = (RunningCopies)[0].Id
        $trial = Join-Path $installDir 'PrintBill.new.exe'
        Copy-Item $Exe $trial -Force
        Remove-Item (Join-Path $dataDir 'selftest-error.txt'), (Join-Path $dataDir 'selftest-passed.txt') -Force -ErrorAction SilentlyContinue
        $code = Run $trial @('/selftest') 90
        if ($code -ne 0) { Get-Content (Join-Path $dataDir 'selftest-error.txt') -ErrorAction SilentlyContinue | ForEach-Object { Write-Host "    $_" } }
        Expect ($code -eq 0) "this build passes it on a PC where PrintBill is running: print log, settings, receiving a job, its windows (code $code)"
        $c = RunningCopies
        Expect ($c.Count -eq 1 -and $c[0].Id -eq $was -and (IsReceiving $was)) "the running PrintBill was left alone and is still receiving"
        Expect ((HeldNow).Count -eq 0) "and the test's own job did not land among the held jobs"
        Expect (Select-String -Path (Join-Path $dataDir 'selftest-passed.txt') -SimpleMatch 'confirms-start=1' -Quiet) "having passed, it promises to say 'I am up' once it is installed (what the safety net of check 12 waits for)"
        Remove-Item $trial -Force -ErrorAction SilentlyContinue
    }
}

Section "10. Three hundred jobs in a row through the parts that receive, hold, send on and log" {
    $soak = Drive @('soak', '300') 900
    $soak | ForEach-Object { Write-Host "    $_" }
    Expect ($soak[0] -match '^SOAK jobs=300 good=(\d+) wrong=(\d+) brokenoff=(\d+) reported=(\d+) heldhalf=(\d+) unexpected=(\d+) empty=(\d+) printed=(\d+) logged=(\d+) leftinhold=(\d+) ') "the long run finished"
    $run = $Matches.Clone()
    Expect ($run[2] -eq '0' -and $run[6] -eq '0') "every job arrived whole and reached the printer unchanged ($($run[1]) jobs)"
    Expect ($run[8] -eq $run[1] -and $run[9] -eq $run[1]) "each was printed once and logged once"
    Expect ($run[10] -eq '0') "nothing was left behind in the hold folder"
    Expect (@($soak | Where-Object { $_ -match '^(PROBLEM|FAILED)' }).Count -eq 0) "no problem was noted"
    Expect ([int]$run[4] -eq [int]$run[3] -and $run[5] -eq '0') "every job whose connection was reset half-way was dropped and reported, none was kept as if it were whole ($($run[4]) of $($run[3]) reported, $($run[5]) kept)"
    Expect ($soak[1] -match '^GROWTH handles=(-?\d+) .* threads=(-?\d+) .* memoryMB=(-?\d+) ') "what the program held on to was measured"
    Later ([int]$Matches[1] -le 60 -and [int]$Matches[2] -le 6 -and [int]$Matches[3] -le 80) "and it did not grow with the number of jobs (handles +$($Matches[1]), threads +$($Matches[2]), memory +$($Matches[3]) MB)"

    # What PrintBill asks Windows every few seconds for as long as it runs, asked 3,000 times in a row.
    $leak = (Drive @('leakcheck', 'Billing Printer', '3000') 900)[0]
    Write-Host "    $leak"
    Expect ($leak -match '^LEAK rounds=3000 found=(\d+) handles=(-?\d+) .* memoryKB=(-?\d+) ') "the print queues, the printing job and the port were looked at 3,000 times"
    Later ([int]$Matches[2] -le 25 -and [int]$Matches[3] -le 30000) "and looking leaves nothing behind (handles +$($Matches[2]), memory +$([int]([int]$Matches[3] / 1024)) MB), so a PC that is never switched off does not fill up"
}

if ($OldExe -and $madePrinter) {
    $oldVersion = VersionOf $OldExe

    Section "11. A PC on an older version updates itself to release $releaseVersion with nobody touching it, and takes print jobs afterwards" {
        CleanSlate
        if (-not $script:printerProcess -or $script:printerProcess.HasExited) { StartPrinter }
        Expect ([version]$oldVersion -lt [version]$releaseVersion) "the stand-in for an older version says it is $oldVersion (it is this build's code)"
        $mark = ActivityCount
        # Installed the way any PC is, with updates on. From here on nothing is done to it.
        $code = Run $OldExe @('/install', "/printer:127.0.0.1:$printerPort", "/repo:$Repo", "/token:$Token", '/updates:on') 240
        $script:installedIs = 'older'
        Expect ($code -eq 0) "version $oldVersion was installed (got $code)"
        Expect ((InstalledVersion) -eq $oldVersion) "the installed copy is version $oldVersion"
        Expect (WaitReceiving) "and it is running and receiving"
        $was = (RunningCopies)[0].Id
        $started = Get-Date
        $updated = $false
        foreach ($i in 1..150) {
            Start-Sleep -Seconds 2
            $c = RunningCopies
            if ((InstalledVersion) -eq $releaseVersion -and $c.Count -eq 1 -and $c[0].Id -ne $was -and (IsReceiving $c[0].Id)) { $updated = $true; break }
        }
        $script:installedIs = 'release'
        $took = [int]((Get-Date) - $started).TotalSeconds
        (ActivitySince $mark) | ForEach-Object { Write-Host "    $_" }
        Get-Process PrintBill* -ErrorAction SilentlyContinue | ForEach-Object { Write-Host "    running: $($_.ProcessName) pid $($_.Id), started $($_.StartTime.ToString('HH:mm:ss'))" }
        Expect $updated "after $took seconds release $releaseVersion is installed, running and receiving, and the old copy is gone"
        $new = ActivitySince $mark
        Expect (@($new | Where-Object { $_ -match "Update: installing version $([regex]::Escape($releaseVersion)) in place of $([regex]::Escape($oldVersion))" }).Count -eq 1) "the old version recorded that it was installing the new one"
        Expect (@($new | Where-Object { $_ -match "PrintBill $([regex]::Escape($releaseVersion)) started for .*Receiving on port 9101" }).Count -ge 1) "and the new version recorded that it started and is receiving"
        $tidy = $false
        foreach ($i in 1..60) {
            if (-not (Test-Path (Join-Path $installDir 'PrintBill.old.exe')) -and -not (Test-Path (Join-Path $installDir 'PrintBill.new.exe'))) { $tidy = $true; break }
            Start-Sleep -Seconds 2
        }
        Expect $tidy "the previous version and the download were cleaned up"
        Expect ((RunningCopies).Count -eq 1) "exactly one PrintBill is running"
        # And it does its job: a document printed now is held and asked about.
        $doc = PrintDocument 50
        $said = Answer '-' 'none' 'look'
        Expect ($said -like 'DONE look*') "a document printed after the update is asked about on screen"
        Expect ((HeldNow).Count -eq 1) "and is held"
        # The Cancel print button in the published release. Up to 1.7.35 it closed the prompt without asking and left
        # the document held, to be asked about again at every later start; that is shown here, so that it is known
        # what this build puts right (check 6d shows this build asking and discarding).
        $said = Answer '-' 'none' 'cancel'
        if ([version]$releaseVersion -le [version]'1.7.35') {
            Expect ($said -eq 'DONE cancel | prompt closed without asking') "release $releaseVersion shows the fault this build puts right: Cancel print closes the prompt without asking ($said)"
            Start-Sleep -Seconds 2
            Expect ((HeldNow).Count -eq 1) "and the cancelled document is still held, to come back at the next start"
        } else {
            Expect ($said -like 'DONE cancel | prompt closed |*') "release $releaseVersion asks before cancelling and closes the prompt ($said)"
            Expect (HoldEmpty) "and the cancelled document is no longer held"
        }
        CleanSlate
    }

    # The step every office PC takes when this build is published: the version it runs now fetches the new one,
    # tries it, swaps it in and hands over. Check 11 goes the other way round (a stand-in for an older version
    # updates itself to the published release). Here it is the published release itself, exactly as downloaded
    # from GitHub, that has to update itself to this build.
    # The published release only ever asks github.com and api.github.com. So for the length of this check this
    # build machine's own address book (its hosts file) sends those two names to a stand-in that offers this build
    # as the newest release, with a certificate made here and trusted on this machine alone (tests\UiShots\
    # StandInGitHub.vb). All of it is taken away again at the end of the check. Only ever on GitHub's build
    # machine, which is thrown away after the run: never on a PC somebody uses.
    $hostsFile = Join-Path $env:SystemRoot 'System32\drivers\etc\hosts'
    function StandInNames { @('github.com', 'api.github.com') }
    function AddressOf($name) { try { return (@([System.Net.Dns]::GetHostAddresses($name) | ForEach-Object { $_.ToString() }) -join ',') } catch { return "no answer ($($_.Exception.Message))" } }
    function UntrustStandIn($thumb) {
        foreach ($place in 'Root', 'My') {
            try {
                $store = [System.Security.Cryptography.X509Certificates.X509Store]::new($place, 'LocalMachine')
                $store.Open('ReadWrite')
                foreach ($found in @($store.Certificates | Where-Object { $_.Thumbprint -eq $thumb })) { $store.Remove($found) }
                $store.Close()
            } catch { Write-Host "    NOTE: the stand-in's certificate could not be taken out of '$place': $($_.Exception.Message)" }
        }
    }
    Section "11b. Release $releaseVersion itself, as the office PCs run it, updates itself to this build with nobody touching it" {
        if ($env:GITHUB_ACTIONS -ne 'true') { Write-Host "  skip this check runs only on GitHub's build machine"; return }
        if (-not (Test-Path $releaseCopy)) { throw "FAILED: the published release was not kept by check 2" }
        CleanSlate
        if (-not $script:printerProcess -or $script:printerProcess.HasExited) { StartPrinter }
        Expect ((VersionOf $releaseCopy) -eq $releaseVersion) "the published release $releaseVersion is at hand, as downloaded from GitHub"
        Expect ([version]$releaseVersion -lt [version]$builtVersion) "this build ($builtVersion) is newer than it"
        # Installed the way an office PC has it: updates on, from this repository, without a token.
        $code = Run $releaseCopy @('/install', "/printer:127.0.0.1:$printerPort", '/bw:0.10', '/color:0.50', "/repo:$Repo", '/token:', '/updates:on', '/nostart') 240
        $script:installedIs = 'release'
        Expect ($code -eq 0) "release $releaseVersion was installed, with updates on (got $code)"
        Expect ((InstalledVersion) -eq $releaseVersion) "the installed copy is release $releaseVersion"

        $gitHubOut = Join-Path $printerDir 'standin-github.txt'
        $gitHubStop = Join-Path $printerDir 'standin-github-stop.txt'
        Remove-Item $gitHubOut, $gitHubStop -Force -ErrorAction SilentlyContinue
        $hostsBefore = [System.IO.File]::ReadAllBytes($hostsFile)
        $thumb = ''
        $standIn = $null
        try {
            # A certificate for the two names, made here and trusted by this machine only.
            $made = & powershell.exe -NoProfile -Command "(New-SelfSignedCertificate -DnsName 'github.com','api.github.com' -CertStoreLocation 'Cert:\LocalMachine\My' -NotAfter (Get-Date).AddDays(2) -FriendlyName 'PrintBill check: stand-in for GitHub').Thumbprint"
            $thumb = "$(@($made)[-1])".Trim()
            if ($thumb -notmatch '^[0-9A-Fa-f]{40}$') { $made | ForEach-Object { Write-Host "    $_" }; $thumb = ''; throw "FAILED: no certificate could be made for the stand-in" }
            $my = [System.Security.Cryptography.X509Certificates.X509Store]::new('My', 'LocalMachine')
            $my.Open('ReadOnly')
            $certificate = @($my.Certificates | Where-Object { $_.Thumbprint -eq $thumb })[0]
            $my.Close()
            if (-not $certificate) { throw "FAILED: the certificate made for the stand-in is not in this machine's store" }
            $root = [System.Security.Cryptography.X509Certificates.X509Store]::new('Root', 'LocalMachine')
            $root.Open('ReadWrite')
            $root.Add([System.Security.Cryptography.X509Certificates.X509Certificate2]::new([byte[]]$certificate.RawData))
            $root.Close()

            $standIn = Start-Process -FilePath $Harness -ArgumentList @('fakegithub', "`"$(Join-Path $printerDir 'github-unused.db')`"", "`"$gitHubOut`"", "store:$thumb", '443', $Repo, $builtVersion, "`"$Exe`"", "`"$gitHubStop`"") -PassThru -WorkingDirectory (Split-Path $Harness)
            foreach ($i in 1..80) {
                if (@(Get-Content $gitHubOut -ErrorAction SilentlyContinue | Where-Object { $_ -match '^(LISTENING|FAILED)' }).Count -gt 0) { break }
                Start-Sleep -Milliseconds 250
            }
            Get-Content $gitHubOut -ErrorAction SilentlyContinue | ForEach-Object { Write-Host "    stand-in> $_" }
            Expect (@(Get-Content $gitHubOut -ErrorAction SilentlyContinue | Where-Object { $_ -like 'LISTENING*' }).Count -eq 1) "a stand-in for GitHub is running on this machine, offering this build as release $builtVersion"

            Add-Content -Path $hostsFile -Value "`r`n127.0.0.1 github.com`r`n127.0.0.1 api.github.com" -Encoding ascii
            & ipconfig /flushdns | Out-Null
            $sent = (StandInNames | ForEach-Object { "$_ = $(AddressOf $_)" }) -join ', '
            Expect (@(StandInNames | Where-Object { (AddressOf $_) -ne '127.0.0.1' }).Count -eq 0) "this machine's address book now sends both names to the stand-in ($sent)"
            # Asked the way PrintBill asks: a secure connection that only goes through if the answer is trusted here.
            $ask = [System.Net.WebRequest]::Create("https://github.com/$Repo/releases/latest")
            $ask.Method = 'HEAD'
            $ask.AllowAutoRedirect = $false
            $ask.Timeout = 20000
            $answer = $ask.GetResponse()
            $where = "$($answer.Headers['Location'])"
            $answer.Close()
            Expect ($where -like "*/releases/tag/v$builtVersion") "'which release is the newest?' is now answered with this build ($where)"
            $askedBefore = @(Get-Content $gitHubOut | Where-Object { $_ -like 'ASKED *' }).Count

            # From here on it is release $releaseVersion as any office PC runs it. Nothing is done to it.
            $mark = ActivityCount
            Start-Process -FilePath $installed -ArgumentList '/startup'
            Expect (WaitReceiving) "release $releaseVersion is running and receiving"
            $was = (RunningCopies)[0].Id
            $started = Get-Date
            # What the office PCs may have lying about: a document "cancelled" with the published release's
            # Cancel print button, which up to 1.7.35 closes the prompt and leaves the document held (check 11).
            $leftover = $false
            if ([version]$releaseVersion -le [version]'1.7.35') {
                $doc = PrintDocument 80
                $said = Answer '-' 'none' 'cancel'
                Expect ($said -eq 'DONE cancel | prompt closed without asking') "on release $releaseVersion a document is printed and Cancel print pressed: the prompt closes without asking ($said)"
                Start-Sleep -Seconds 2
                Expect ((HeldNow).Count -eq 1) "and the document stays held, as it would on an office PC today"
                $leftover = $true
            }
            $updated = $false
            foreach ($i in 1..120) {
                Start-Sleep -Seconds 2
                $c = RunningCopies
                if ((InstalledVersion) -eq $builtVersion -and $c.Count -eq 1 -and $c[0].Id -ne $was -and (IsReceiving $c[0].Id)) { $updated = $true; break }
            }
            $took = [int]((Get-Date) - $started).TotalSeconds
            (ActivitySince $mark) | ForEach-Object { Write-Host "    $_" }
            $asked = @(Get-Content $gitHubOut | Where-Object { $_ -like 'ASKED *' -or $_ -like 'PROBLEM *' } | Select-Object -Skip $askedBefore)
            $asked | ForEach-Object { Write-Host "    stand-in> $_" }
            Get-Process PrintBill* -ErrorAction SilentlyContinue | ForEach-Object { Write-Host "    running: $($_.ProcessName) pid $($_.Id), started $($_.StartTime.ToString('HH:mm:ss'))" }
            Expect $updated "$took seconds after it was started, release $releaseVersion has replaced itself with this build ($builtVersion), which is running and receiving"
            $repoPattern = [regex]::Escape($Repo)
            Expect (@($asked | Where-Object { $_ -match "^ASKED github\.com HEAD /$repoPattern/releases/latest -> 302" }).Count -ge 1) "release $releaseVersion asked GitHub's web site which release is the newest"
            Expect (@($asked | Where-Object { $_ -match "^ASKED api\.github\.com GET /repos/$repoPattern/releases/latest -> 200" }).Count -ge 1) "then asked what that release holds"
            Expect (@($asked | Where-Object { $_ -match "^ASKED api\.github\.com GET /repos/$repoPattern/releases/assets/1 -> 200" }).Count -ge 1) "and downloaded the program file (which it then checked and test-started by itself)"
            $new = ActivitySince $mark
            Expect (@($new | Where-Object { $_ -match "PrintBill $([regex]::Escape($builtVersion)) started for " }).Count -ge 1) "this build recorded that it started"
            Expect (@($new | Where-Object { $_ -match "PrintBill $([regex]::Escape($builtVersion)) started for .*\. Receiving on port 9101|Receiving print jobs on port 9101" }).Count -ge 1) "and that it is receiving print jobs"
            $tidy = $false
            foreach ($i in 1..60) {
                if (-not (Test-Path (Join-Path $installDir 'PrintBill.old.exe')) -and -not (Test-Path (Join-Path $installDir 'PrintBill.new.exe'))) { $tidy = $true; break }
                Start-Sleep -Seconds 2
            }
            Expect $tidy "the previous version's file and the download were cleaned up"
            Expect ((RunningCopies).Count -eq 1) "exactly one PrintBill is running"

            if ($leftover) {
                # The document "cancelled" on the old version comes back once, and this time Cancel print removes it.
                $records = RecordCount
                PrinterMark
                $said = Answer '-' 'none' 'cancel'
                Expect ($said -like 'DONE cancel | prompt closed |*') "this build asks once more about the document 'cancelled' on release $releaseVersion; Cancel print now asks first, and Yes closes it ($said)"
                Expect (HoldEmpty) "this time the document is gone for good"
                Start-Sleep -Seconds 2
                Expect ((PrinterJobs).Count -eq $script:printerAt) "it was not sent to the printer"
                Expect ((RecordCount) -eq $records) "and it is not on the print log"
            }
            PrinterMark
            $doc = PrintDocument 81
            $said = Answer '4781' 'bw' 'print'
            Expect ($said -like 'DONE print | prompt closed*') "a document printed after the update is asked about and printed"
            Expect (PrinterGotMore) "the printer received it"
            Expect ((LastAtPrinter) -eq (Fingerprint $doc)) "unchanged, byte for byte"
            $record = LastRecord
            Write-Host "    $record"
            Expect ($record -match '^RECORD \d+ \| PrintBill check PrintBill job 81\.txt \| 4781 \| (\d+) \| BW \| ([\d.]+)$') "it is on the print log"
            Expect ([decimal]$Matches[2] -eq [int]$Matches[1] * 0.10d) "at the price set before the update: the settings came through ($($Matches[1]) pages, $($Matches[2]))"
        }
        finally {
            # Whatever happened above: the address book as it was, the stand-in stopped, its certificate gone.
            try { [System.IO.File]::WriteAllBytes($hostsFile, $hostsBefore) } catch { Write-Host "    NOTE: the address book could not be put back: $($_.Exception.Message)" }
            & ipconfig /flushdns | Out-Null
            Set-Content -Path $gitHubStop -Value 'stop'
            if ($standIn -and -not $standIn.WaitForExit(10000)) { try { $standIn.Kill() } catch { } }
            if ($thumb) { UntrustStandIn $thumb }
            Write-Host "    afterwards: $((StandInNames | ForEach-Object { "$_ = $(AddressOf $_)" }) -join ', ')"
        }
        Expect (@(StandInNames | Where-Object { (AddressOf $_) -eq '127.0.0.1' }).Count -eq 0) "this machine's address book is as it was: both names lead to GitHub again"
        $script:installedIs = 'updated'
        CleanSlate
    }

    # The version being replaced stays a moment to see the new one come up. Here a copy that says it is an older
    # version is handed this build as its update, three times: once as it is, once made to hang as it starts and
    # once made to fail as it starts. (The checks' switch lets them hand over a file and make those faults.)
    $fault = Join-Path $dataDir 'test-start-fault.txt'
    $skip = Join-Path $dataDir 'update-skip.txt'
    $waiting = Join-Path $installDir 'PrintBill.new.exe'
    function InstallOlder {
        CleanSlate
        if (-not $script:printerProcess -or $script:printerProcess.HasExited) { StartPrinter }
        # Its own look for updates is off, so nothing but this check changes it.
        $code = Run $OldExe @('/install', "/printer:127.0.0.1:$printerPort", '/updates:off', '/nostart') 240
        $script:installedIs = 'older'
        Expect ($code -eq 0) "version $oldVersion was installed (got $code)"
        $env:PRINTBILL_CHECKS = '1'
        Start-Process -FilePath $installed -ArgumentList '/startup'
        Remove-Item Env:PRINTBILL_CHECKS
        Expect (WaitReceiving) "and is running and receiving"
    }

    Section "12. An update is watched: a new version that comes up stays" {
        InstallOlder
        $mark = ActivityCount
        $was = (RunningCopies)[0].Id
        Copy-Item $Exe $waiting -Force
        Expect ((Drive @('signal', 'test-apply'))[0] -eq 'SENT') "this build was handed to version $oldVersion as its update"
        Expect (WaitReceiving 90 $was) "this build took over and is receiving"
        Expect ((InstalledVersion) -eq $builtVersion) "the installed copy is this build ($builtVersion)"
        Expect (WaitActivity $mark "Update: version $([regex]::Escape($builtVersion)) started properly" 60) "the version it replaced waited until it had seen this build come up"
        (ActivitySince $mark) | ForEach-Object { Write-Host "    $_" }
        Expect (@((ActivitySince $mark) | Where-Object { $_ -match 'did not start properly|was put back' }).Count -eq 0) "and took nothing back"
        Expect (-not (Test-Path $skip)) "no version is noted as one to leave out"
        $tidy = $false
        foreach ($i in 1..50) { if (-not (Test-Path (Join-Path $installDir 'PrintBill.old.exe'))) { $tidy = $true; break }; Start-Sleep -Seconds 2 }
        Expect $tidy "the previous version's file was removed once it had done its watching"
        Expect ((RunningCopies).Count -eq 1) "exactly one PrintBill is running"
        PrinterMark
        $doc = PrintDocument 60
        $said = Answer '4760' 'bw' 'print'
        Expect ($said -like 'DONE print | prompt closed*') "a document printed after the update is asked about and printed"
        Expect (PrinterGotMore) "the printer received it"
        CleanSlate
    }

    foreach ($way in 'hang', 'crash') {
        Section "12. An update is watched: a new version that is made to $way as it starts is taken out again" {
            InstallOlder
            $mark = ActivityCount
            $was = (RunningCopies)[0].Id
            Set-Content -Path $fault -Value "$builtVersion $way" -Encoding ascii
            Copy-Item $Exe $waiting -Force
            Expect ((Drive @('signal', 'test-apply'))[0] -eq 'SENT') "this build, made to $way as it starts, was handed to version $oldVersion as its update"
            $began = Get-Date
            $back = $false
            foreach ($i in 1..110) {
                Start-Sleep -Seconds 2
                $c = RunningCopies
                if ((InstalledVersion) -eq $oldVersion -and $c.Count -eq 1 -and $c[0].Id -ne $was -and (IsReceiving $c[0].Id) -and (Test-Path $skip)) { $back = $true; break }
            }
            $took = [int]((Get-Date) - $began).TotalSeconds
            (ActivitySince $mark) | ForEach-Object { Write-Host "    $_" }
            Get-Process PrintBill* -ErrorAction SilentlyContinue | ForEach-Object { Write-Host "    running: $($_.ProcessName) pid $($_.Id), started $($_.StartTime.ToString('HH:mm:ss'))" }
            Expect $back "$took seconds later version $oldVersion is back in place, running and receiving, and nothing else is left running"
            $new = ActivitySince $mark
            Expect (@($new | Where-Object { $_ -match "Update: version $([regex]::Escape($builtVersion)) did not start properly within \d+ seconds\. Going back to version $([regex]::Escape($oldVersion))" }).Count -eq 1) "the activity record says the new version did not start and what was done"
            Expect (@($new | Where-Object { $_ -match "Update: version $([regex]::Escape($oldVersion)) was put back" }).Count -eq 1) "that the previous version was put back"
            Expect (@($new | Where-Object { $_ -match "did not start properly on this PC, so PrintBill went back to version $([regex]::Escape($oldVersion))" }).Count -eq 1) "and the person at the PC is told so"
            if ($way -eq 'crash') {
                Expect (@($new | Where-Object { $_ -match 'PrintBill stopped unexpectedly: InvalidOperationException: A fault at start made on purpose' }).Count -ge 1) "the new version's fault is in the record too"
            }
            Expect ((Get-Content $skip -Raw).Trim() -eq $builtVersion) "the version that did not start is noted, so it is not installed here again by itself"
            Expect ((InstalledVersion) -eq $oldVersion) "the installed copy is version $oldVersion"
            PrinterMark
            $doc = PrintDocument $(if ($way -eq 'hang') { 61 } else { 62 })
            $said = Answer '4761' 'bw' 'print'
            Expect ($said -like 'DONE print | prompt closed*') "and it does its job: a document printed now is asked about and printed"
            Expect (PrinterGotMore) "the printer received it"
            CleanSlate
        }
    }
}
try { StopAndWait } catch { }
StopPrinter

if ($script:later.Count -gt 0) {
    Write-Host ""
    $script:later | ForEach-Object { Write-Host "NOT OK: $_" }
    throw "FAILED: $($script:later.Count) check(s) noted above did not hold"
}

Write-Host ""
if ($script:leftOut -gt 0) { Write-Host "Only the checks matching '$Only' were run from check 6 on ($($script:leftOut) left out). They passed." }
else { Write-Host "All Windows checks passed." }
