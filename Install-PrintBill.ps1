<#
.SYNOPSIS
    Sets one PC up with PrintBill in a single command: downloads the newest release from GitHub,
    checks it, installs it for the signed-in user, saves the settings and starts it.

.DESCRIPTION
    Run this as the person who prints, in a normal PowerShell window (not "as administrator"): PrintBill installs per user.
    With no values at all, PrintBill starts and asks which printer client jobs print on, then sets itself up.
    Windows asks for an administrator once, when the Billing Printer is created.

    After this, the PC keeps itself up to date from the same repository.

.EXAMPLE
    # The usual way: nothing to fill in. PrintBill asks which printer when it starts.
    & ([scriptblock]::Create((irm https://raw.githubusercontent.com/DonnyIRIS/PrintBill/main/Install-PrintBill.ps1)))

.EXAMPLE
    # No question: name the printer as Windows shows it.
    .\Install-PrintBill.ps1 -Printer "HP LaserJet 4100 PCL6"

.EXAMPLE
    # Full control: release to an IP address, take the Billing Printer's driver from a named printer, set prices.
    .\Install-PrintBill.ps1 -PrinterIp 192.168.1.50 -DriverFrom "HP LaserJet 4100 PCL6" -BwPrice 0.10 -ColorPrice 0.25

.EXAMPLE
    # Private repository: pass an access token with read-only Contents access.
    .\Install-PrintBill.ps1 -Token github_pat_xxx
#>
[CmdletBinding()]
param(
    # Access token with read-only Contents access to the repository. Needed only while the repository is private.
    [string]$Token = "",
    # GitHub repository (owner/name) the program and its updates come from.
    [string]$Repo = "DonnyIRIS/PrintBill",
    # The installed printer client jobs print on, by its name in Windows. PrintBill works out how to reach it and
    # creates the Billing Printer with its driver. Left out, PrintBill asks which printer when it starts.
    [string]$Printer = "",
    # Instead of -Printer: the real printer's IP address (add :port when it is not 9100).
    [string]$PrinterIp = "",
    # Or: release jobs through this installed Windows printer instead of an IP address.
    [string]$WindowsPrinter = "",
    # Price per page, 0.01 to 1.00, written like 0.10. Left out, a new PC starts at 0.10 (Black & White) and 0.25 (Color).
    [string]$BwPrice = "",
    [string]$ColorPrice = "",
    # Create the Billing Printer with the same driver as this installed printer.
    [string]$DriverFrom = "",
    # Joins this PC to the office's shared billing: the office key from the first PC (Office Billing > Copy office key).
    # It is a secret. Typed here it stays in this window's command history, so prefer pasting it into PrintBill itself.
    [string]$OfficeKey = "",
    # Do not start PrintBill afterwards.
    [switch]$NoStart
)

$ErrorActionPreference = 'Stop'
if ($Printer -match '[<>]' -or $PrinterIp -match '[<>]' -or $DriverFrom -match '[<>]' -or $WindowsPrinter -match '[<>]') { throw "Replace the example values in <angle brackets> with this office's real ones." }

# PrintBill installs for whoever runs this. An administrator window opened with another account's password
# would install it for that account, not for the person at the PC, so that case is stopped here.
try {
    $elevated = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    if ($elevated) {
        $session = (Get-Process -Id $PID).SessionId
        $shell = Get-CimInstance Win32_Process -Filter "Name='explorer.exe' AND SessionId=$session" | Select-Object -First 1
        if ($shell) {
            $signedIn = (Invoke-CimMethod -InputObject $shell -MethodName GetOwner).User
            if ($signedIn -and $signedIn -ne $env:USERNAME) {
                throw "This window is running as '$env:USERNAME', but the person signed in to this PC is '$signedIn'. Close it, open a normal PowerShell window (not 'Run as administrator') and run the same line there. Windows will ask for an administrator by itself when it is needed."
            }
        }
        Write-Host "Note: this is an administrator window. A normal PowerShell window is enough; Windows asks for an administrator by itself when it is needed." -ForegroundColor Yellow
    }
} catch {
    # Only the wrong-account case stops setup; failing to find out who is signed in does not.
    if ($_.Exception.Message -like "This window is running as*") { throw }
}

[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

if ($Repo -notmatch '^[A-Za-z0-9][A-Za-z0-9-]{0,38}/[A-Za-z0-9._-]{1,100}$') { throw "Write the repository as owner/name, for example DonnyIRIS/PrintBill." }

$headers = @{ 'User-Agent' = 'PrintBill-Installer'; 'Accept' = 'application/vnd.github+json' }
if ($Token) { $headers['Authorization'] = "Bearer $Token" }

Write-Host "Looking for the newest PrintBill release in $Repo ..."
try {
    $release = Invoke-RestMethod -Uri "https://api.github.com/repos/$Repo/releases/latest" -Headers $headers
} catch {
    if (-not $Token) { throw "No release could be read from $Repo. If the repository is private, pass -Token. ($($_.Exception.Message))" }
    throw "No release could be read from $Repo. Check the token and the repository name. ($($_.Exception.Message))"
}
$asset = @($release.assets | Where-Object { $_.name -eq 'PrintBill.exe' })[0]
if (-not $asset) { throw "Release $($release.tag_name) has no PrintBill.exe attached." }
if ($asset.digest -notmatch '^sha256:([0-9a-fA-F]{64})$') { throw "Release $($release.tag_name) has no checksum from GitHub, so the download cannot be verified." }
$expected = $Matches[1].ToLowerInvariant()

$folder = Join-Path $env:TEMP ("PrintBill-setup-" + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $folder | Out-Null
$exe = Join-Path $folder 'PrintBill.exe'
try {
    Write-Host "Downloading PrintBill $($release.tag_name) ..."
    $download = @{ 'User-Agent' = 'PrintBill-Installer'; 'Accept' = 'application/octet-stream' }
    if ($Token) { $download['Authorization'] = "Bearer $Token" }
    $ProgressPreference = 'SilentlyContinue'
    Invoke-WebRequest -Uri $asset.url -Headers $download -OutFile $exe -UseBasicParsing

    $actual = (Get-FileHash -Path $exe -Algorithm SHA256).Hash.ToLowerInvariant()
    if ($actual -ne $expected) { throw "The download does not match GitHub's checksum, so it was not used." }

    $arguments = @('/install')
    if ($Printer)        { $arguments += "`"/realprinter:$Printer`"" }
    if ($PrinterIp)      { $arguments += "/printer:$PrinterIp" }
    if ($WindowsPrinter) { $arguments += "`"/windowsprinter:$WindowsPrinter`"" }
    if ($BwPrice)        { $arguments += "/bw:$BwPrice" }
    if ($ColorPrice)     { $arguments += "/color:$ColorPrice" }
    if ($DriverFrom)     { $arguments += "`"/driver:$DriverFrom`"" }
    if ($Token)          { $arguments += "/token:$Token" }
    if ($OfficeKey)      { $arguments += "/officekey:$OfficeKey" }
    $arguments += "/repo:$Repo"
    if ($NoStart)        { $arguments += '/nostart' }

    Write-Host "Installing ..."
    $process = Start-Process -FilePath $exe -ArgumentList $arguments -PassThru
    $process.WaitForExit()

    $log = Join-Path $env:LOCALAPPDATA 'PrintBill\install-log.txt'
    if (Test-Path $log) { Get-Content $log | ForEach-Object { Write-Host "  $_" } }
    switch ($process.ExitCode) {
        0 {
            Write-Host "Done. PrintBill $($release.tag_name) is installed and will keep itself up to date." -ForegroundColor Green
            if (-not ($Printer -or $PrinterIp -or $WindowsPrinter) -and (Select-String -Path $log -SimpleMatch 'not chosen yet' -Quiet)) {
                Write-Host "PrintBill is now asking which printer to use: answer the window that has opened." -ForegroundColor Green
            }
        }
        4 { Write-Warning "PrintBill $($release.tag_name) is installed and running, but the Billing Printer was not created. See the ERROR line above. It can also be created from PrintBill's Settings." }
        2 { throw "Nothing was changed: one of the values was not accepted. See the ERROR lines above, correct it and run this again." }
        default { throw "PrintBill setup did not finish (code $($process.ExitCode)). See the lines above." }
    }
} finally {
    Remove-Item -Path $folder -Recurse -Force -ErrorAction SilentlyContinue
}
