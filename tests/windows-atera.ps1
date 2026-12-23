<#
    Deploy-PrintBill-Atera.ps1 on a real Windows machine, run the way a remote-management tool runs it:
    as System, with no window. Uses a stand-in office printer. Started by hand from the workflow
    (the "quick" box) on this branch; it never publishes anything.
#>
param(
    [Parameter(Mandatory)] [string]$Harness    # tests\UiShots output UiShots.exe
)
$ErrorActionPreference = 'Stop'
$script = (Resolve-Path (Join-Path $PSScriptRoot '..\Deploy-PrintBill-Atera.ps1')).Path
$work = Join-Path $env:TEMP "printbill-atera-$PID"
New-Item -ItemType Directory -Path $work -Force | Out-Null
& icacls.exe $work /grant '*S-1-5-18:(OI)(CI)F' /T /Q | Out-Null
$script:wrong = @()
function Check($condition, $text) { if ($condition) { Write-Host "  ok   $text" } else { Write-Host "  NOT OK: $text"; $script:wrong += $text } }

$seedExe = Join-Path $env:ProgramFiles 'PrintBill\PrintBill.exe'
$pcSettings = Join-Path $env:ProgramData 'PrintBill\pc-settings.txt'
$installed = Join-Path $env:LOCALAPPDATA 'Programs\PrintBill\PrintBill.exe'
$hold = Join-Path $env:LOCALAPPDATA 'PrintBill\hold'
$office = 'Office Test Printer'

# Runs the script as System through a scheduled task; returns its exit code and prints what it said.
$script:runs = 0
function AsSystem([string]$arguments) {
    $script:runs++
    $out = Join-Path $work "run$($script:runs).txt"
    $codeFile = Join-Path $work "run$($script:runs).code"
    $inner = "& '$script' $arguments *> '$out'; Set-Content -LiteralPath '$codeFile' -Value `$LASTEXITCODE"
    $encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($inner))
    $action = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument "-NoProfile -NonInteractive -ExecutionPolicy Bypass -EncodedCommand $encoded"
    $principal = New-ScheduledTaskPrincipal -UserId 'SYSTEM' -RunLevel Highest
    Register-ScheduledTask -TaskName 'PrintBill deploy check' -Action $action -Principal $principal -Force | Out-Null
    Start-ScheduledTask -TaskName 'PrintBill deploy check'
    $until = (Get-Date).AddMinutes(6)
    while ((Get-Date) -lt $until -and -not (Test-Path $codeFile)) { Start-Sleep -Seconds 2 }
    Unregister-ScheduledTask -TaskName 'PrintBill deploy check' -Confirm:$false -ErrorAction SilentlyContinue
    Get-Content $out -ErrorAction SilentlyContinue | ForEach-Object { Write-Host "    | $_" }
    if (-not (Test-Path $codeFile)) { return -1 }
    $script:lastOut = @(Get-Content $out -ErrorAction SilentlyContinue)
    return [int]((Get-Content $codeFile | Select-Object -First 1))
}
function Said([string]$pattern) { return [bool]($script:lastOut | Where-Object { $_ -like $pattern }) }
function Setting([string]$key) {
    $line = Get-Content $pcSettings -ErrorAction SilentlyContinue | Where-Object { $_ -like "$key=*" } | Select-Object -First 1
    if ($line) { return $line.Substring($key.Length + 1) } else { return $null }
}

Write-Host "=== The machine before"
Write-Host "  signed in (explorer running): $(@(Get-Process -Name explorer -ErrorAction SilentlyContinue).Count)   this account: $env:USERNAME   PowerShell 64-bit: $([Environment]::Is64BitProcess)"
Get-Printer | ForEach-Object { Write-Host "  printer: $($_.Name) | $($_.DriverName) | $($_.PortName)" }

Write-Host ""
Write-Host "=== A. No office printer installed: nothing is changed"
$code = AsSystem ''
Check ($code -eq 2) "the script stops with code 2 (got $code)"
Check (Said '*no office printer installed yet*') "and says to install the printer first"
Check (-not (Test-Path $seedExe)) "nothing was put in Program Files"
Check (-not (Get-Printer -Name 'Billing Printer' -ErrorAction SilentlyContinue)) "no Billing Printer was created"

Write-Host ""
Write-Host "=== B. One office printer: set up from nothing, no values given"
Add-PrinterDriver -Name 'Generic / Text Only'
Add-PrinterPort -Name 'IP_192.0.2.50' -PrinterHostAddress '192.0.2.50' -PortNumber 9100
Add-Printer -Name $office -DriverName 'Generic / Text Only' -PortName 'IP_192.0.2.50'
$code = AsSystem ''
Check ($code -eq 0) "the script finishes with code 0 (got $code)"
Check (Said '*running as NT AUTHORITY\SYSTEM on*') "it ran as System"
Check (Said "Real printer: $office, straight to the printer at 192.0.2.50:9100") "it found the office printer and its address by itself"
Check (Test-Path $seedExe) "PrintBill is in Program Files"
$ask = @{ 'User-Agent' = 'PrintBill-check' }
if ($env:GH_TOKEN) { $ask['Authorization'] = "Bearer $env:GH_TOKEN" }
$release = Invoke-RestMethod -Uri "https://api.github.com/repos/DonnyIRIS/PrintBill/releases/latest" -Headers $ask
$digest = (@($release.assets | Where-Object { $_.name -eq 'PrintBill.exe' })[0].digest -replace '^sha256:', '').ToLowerInvariant()
Check ((Get-FileHash $seedExe -Algorithm SHA256).Hash.ToLowerInvariant() -eq $digest) "it is the published release $($release.tag_name), byte for byte"
$runValue = (Get-ItemProperty 'HKLM:\Software\Microsoft\Windows\CurrentVersion\Run' -ErrorAction SilentlyContinue).PrintBill
Check ($runValue -eq ('"' + $seedExe + '" /seed')) "Windows starts it at every sign-in ($runValue)"
$acl = (& icacls.exe (Split-Path $pcSettings) | Out-String)
Check ($acl -match 'BUILTIN\\Users:\(OI\)\(CI\)\(M\)') "every user may change the PC's settings folder"
Check ((Setting 'target_mode') -eq 'ip' -and (Setting 'target_host') -eq '192.0.2.50' -and (Setting 'target_port') -eq '9100') "the PC's settings name the printer's address ($(Setting 'target_host'):$(Setting 'target_port'))"
Check ((Setting 'price_bw') -eq '0.10' -and (Setting 'price_color') -eq '0.25') "prices start at 0.10 and 0.25"
$billing = Get-Printer -Name 'Billing Printer' -ErrorAction SilentlyContinue
Check ($billing -ne $null) "the Billing Printer was created"
Check ($billing.DriverName -eq 'Generic / Text Only' -and $billing.PortName -eq 'PrintBill_9101') "with the office printer's driver, on PrintBill's port"
$port = Get-PrinterPort -Name 'PrintBill_9101' -ErrorAction SilentlyContinue
Check ($port.PrinterHostAddress -eq '127.0.0.1' -and $port.PortNumber -eq 9101) "that port is this PC, port 9101"
Check ((Get-CimInstance Win32_Printer -Filter "Name='Billing Printer'").Queued -eq $true) "it spools the whole job first"
Check ((Get-CimInstance Win32_TCPIPPrinterPort -Filter "Name='PrintBill_9101'").SNMPEnabled -eq $false) "status queries are off for that port"
Check (Test-Path (Join-Path $env:ProgramData 'PrintBill\deploy-log.txt')) "what it did is kept in deploy-log.txt"

Write-Host ""
Write-Host "=== C. The person at the PC gets PrintBill, already knowing the printer"
$startedByScript = Said 'PrintBill is running for the person signed in.'
Write-Host "  the script itself started it for the signed-in person: $startedByScript"
if (-not (Test-Path $installed)) {
    Write-Host "  (as at a sign-in: Windows runs the Program Files copy with /seed)"
    $p = Start-Process -FilePath $seedExe -ArgumentList '/seed' -PassThru
    $null = $p.Handle
    [void]$p.WaitForExit(60000)
}
$up = $false
foreach ($i in 1..40) { if (@(Get-NetTCPConnection -LocalPort 9101 -State Listen -ErrorAction SilentlyContinue).Count -ge 1) { $up = $true; break }; Start-Sleep -Milliseconds 500 }
Check (Test-Path $installed) "PrintBill is installed for $env:USERNAME"
Check $up "it is running and receiving on port 9101"
$report = Join-Path $work 'usersettings.txt'
$p = Start-Process -FilePath $Harness -ArgumentList @('usersettings', "`"$(Join-Path $work 'unused.db')`"", "`"$report`"") -PassThru -WorkingDirectory (Split-Path $Harness)
$null = $p.Handle
[void]$p.WaitForExit(60000)
$mine = @(Get-Content $report -ErrorAction SilentlyContinue)
$mine | ForEach-Object { Write-Host "    $_" }
Check ($mine -contains 'CONFIGURED=True') "it needs no setting up: it does not ask which printer"
Check ($mine -contains 'TARGET=192.0.2.50:9100') "it releases jobs to the office printer's address"
Check ($mine -contains 'PRICES=0.10/0.25' -or $mine -contains 'PRICES=0.1/0.25') "at the PC's prices"
Check ($mine -contains 'FOREVERYONE=True') "PrintBill itself sees the PC as set up for everyone"
Check ($mine -contains 'STARTSATSIGNIN=True') "and it starts at this person's sign-in"
$sample = Join-Path $work 'sample.txt'
Set-Content -Path $sample -Value (("PrintBill deploy check line`r`n" * 300) + [char]12) -Encoding ascii -NoNewline
$sendOut = Join-Path $work 'sendraw.txt'
$p = Start-Process -FilePath $Harness -ArgumentList @('sendraw', "`"$(Join-Path $work 'unused.db')`"", '"Billing Printer"', "`"$sample`"") -PassThru -RedirectStandardOutput $sendOut -WorkingDirectory (Split-Path $Harness)
$null = $p.Handle
[void]$p.WaitForExit(60000)
Check (Select-String -Path $sendOut -SimpleMatch 'SENT ok' -Quiet) "Windows took a document for the Billing Printer"
$held = $false
foreach ($i in 1..120) { if (@(Get-ChildItem -Path $hold -Filter '*.prn' -ErrorAction SilentlyContinue).Count -ge 1) { $held = $true; break }; Start-Sleep -Milliseconds 500 }
Check $held "the document arrived at PrintBill and is held for a billing number"
if ($held) { Check ((Get-ChildItem -Path $hold -Filter '*.prn')[0].Length -eq (Get-Item $sample).Length) "all of it arrived, byte for byte" }

Write-Host ""
Write-Host "=== D. Run again on the same PC: nothing is disturbed"
$before = Setting 'saved_at'
$code = AsSystem ''
Check ($code -eq 0) "the script finishes with code 0 (got $code)"
Check (Said '*already has a Billing Printer*') "it sees the PC is already set up"
Check (Said '*is already in*') "it does not download the same version again"
Check ((Setting 'saved_at') -eq $before) "the PC's settings were left exactly as they were"
Check (@(Get-NetTCPConnection -LocalPort 9101 -State Listen -ErrorAction SilentlyContinue).Count -ge 1) "PrintBill is still running"
Check (@(Get-ChildItem -Path $hold -Filter '*.prn' -ErrorAction SilentlyContinue).Count -ge 1) "the held document is still held"

Write-Host ""
Write-Host "=== E. A wrong printer name: nothing is changed"
$code = AsSystem '-Printer "No Such Printer"'
Check ($code -eq 2) "the script stops with code 2 (got $code)"
Check (Said "*There is no printer named 'No Such Printer'*") "and says so, listing the printers"
Check (Said "  $office") "the list has the office printer"
Check ((Setting 'saved_at') -eq $before) "the PC's settings were left as they were"

Write-Host ""
Write-Host "=== F. The printer picked by its address, with other prices"
$code = AsSystem '-PrinterIp 192.0.2.50 -BwPrice 0.15 -ColorPrice 0.40'
Check ($code -eq 0) "the script finishes with code 0 (got $code)"
Check (Said "Real printer: $office, straight to the printer at 192.0.2.50:9100") "the printer was found by its address"
Check ((Setting 'price_bw') -eq '0.15' -and (Setting 'price_color') -eq '0.40') "the PC's prices are now 0.15 and 0.40"
Check ([long](Setting 'saved_at') -gt [long]$before) "saved later than before, so each person's PrintBill takes them"
$taken = $false
foreach ($i in 1..60) {
    $p = Start-Process -FilePath $Harness -ArgumentList @('usersettings', "`"$(Join-Path $work 'unused.db')`"", "`"$report`"") -PassThru -WorkingDirectory (Split-Path $Harness)
    $null = $p.Handle
    [void]$p.WaitForExit(60000)
    if (@(Get-Content $report -ErrorAction SilentlyContinue | Where-Object { $_ -eq 'PRICES=0.15/0.40' -or $_ -eq 'PRICES=0.15/0.4' }).Count -gt 0) { $taken = $true; break }
    Start-Sleep -Seconds 1
}
Check $taken "this person's PrintBill uses the new prices"
$code = AsSystem '-BwPrice 5'
Check ($code -eq 2) "a price that is not allowed stops the script with code 2 (got $code)"
Check ((Setting 'price_bw') -eq '0.15') "and the price is left as it was"

Write-Host ""
Write-Host "=== G. Two office printers on a PC not set up yet: the script does not guess"
Get-Process -Name PrintBill -ErrorAction SilentlyContinue | Stop-Process -Force
Remove-Printer -Name 'Billing Printer'
Add-PrinterPort -Name 'IP_192.0.2.51' -PrinterHostAddress '192.0.2.51' -PortNumber 9100
Add-Printer -Name 'Second Test Printer' -DriverName 'Generic / Text Only' -PortName 'IP_192.0.2.51'
$code = AsSystem '-NoStart'
Check ($code -eq 2) "the script stops with code 2 (got $code)"
Check (Said '*cannot tell which one*') "and says it cannot tell which printer"
Check ((Said "  $office  ->  192.0.2.50") -and (Said "  Second Test Printer  ->  192.0.2.51")) "listing both with their addresses"
Check (-not (Get-Printer -Name 'Billing Printer' -ErrorAction SilentlyContinue)) "no Billing Printer was created"
$code = AsSystem '-PrinterIp 192.0.2.51 -NoStart'
Check ($code -eq 0) "named by address, it finishes with code 0 (got $code)"
Check ((Setting 'target_host') -eq '192.0.2.51') "and the PC now releases to that printer ($(Setting 'target_host'))"
Check ((Get-Printer -Name 'Billing Printer' -ErrorAction SilentlyContinue) -ne $null) "the Billing Printer is back"
Check ((Setting 'price_bw') -eq '0.15') "the prices chosen earlier were kept"

Write-Host ""
Write-Host "=== H. GitHub's checksum cannot be fetched (an office that has asked too often): still installs, still checked"
Remove-Item -LiteralPath $seedExe -Force
$code = AsSystem '-ApiBase https://127.0.0.1:9 -NoStart'
Check ($code -eq 0) "the script finishes with code 0 (got $code)"
Check (Said '*checked by its name and version instead*') "it says the file was checked by its name and version"
Check ((Test-Path $seedExe) -and (Get-FileHash $seedExe -Algorithm SHA256).Hash.ToLowerInvariant() -eq $digest) "and what it installed is the published release, byte for byte"
$code = AsSystem '-ApiBase https://127.0.0.1:9 -NoStart'
Check ($code -eq 0 -and (Said '*is already in*')) "run again without the checksum, it sees the version is already there (code $code)"

Write-Host ""
if ($script:wrong.Count -gt 0) {
    $script:wrong | ForEach-Object { Write-Host "NOT OK: $_" }
    throw "FAILED: $($script:wrong.Count) thing(s) noted above did not hold"
}
Write-Host "The deploy script passed every check."
