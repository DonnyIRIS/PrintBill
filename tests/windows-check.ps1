<#
    Runs on a real Windows machine (the GitHub build runner) after PrintBill.exe has been built:
      1. unattended install (/install) for this user, and checks what it left behind
      2. Install-PrintBill.ps1 downloads and verifies the newest published release from GitHub
      3. the self-update: the running, installed copy is swapped for a version downloaded from GitHub,
         the new one starts, the old one is cleaned up
      4. when the repository is public: the one-line setup straight from GitHub, and an update check without any token
    Fails (throws) on the first thing that is not as expected.
#>
param(
    [Parameter(Mandatory)] [string]$Exe,       # the PrintBill.exe just built
    [Parameter(Mandatory)] [string]$Harness,   # tests\UiShots output UiShots.exe
    [Parameter(Mandatory)] [string]$Repo,
    [string]$Token = ""
)
$ErrorActionPreference = 'Stop'
$installDir = Join-Path $env:LOCALAPPDATA 'Programs\PrintBill'
$installed  = Join-Path $installDir 'PrintBill.exe'
$dataDir    = Join-Path $env:LOCALAPPDATA 'PrintBill'
$log        = Join-Path $dataDir 'install-log.txt'

function Step($text) { Write-Host ""; Write-Host "=== $text" }
function Expect($condition, $text) { if ($condition) { Write-Host "  ok   $text" } else { throw "FAILED: $text" } }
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
    Start-Process -FilePath $installed -ArgumentList '/startup'
    Start-Sleep -Seconds 4
    Expect ((RunningCopies).Count -eq 1) "PrintBill is running again"
}

if (-not $Token) { Write-Host ""; Write-Host "No token given: skipping the checks that talk to GitHub."; & $installed /stop; return }

# ---------------------------------------------------------------- 2. the install script against the real repository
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
    Remove-Item $plain -ErrorAction SilentlyContinue
}

Write-Host ""
Write-Host "All Windows checks passed."
