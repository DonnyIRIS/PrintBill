<#
.SYNOPSIS
    Sets a PC up with PrintBill from a remote-management tool such as Atera: no window, no questions,
    run as System (or any administrator). Safe to run again, and safe on a PC that already has PrintBill.

.DESCRIPTION
    What it does, in this order:
      1. Works out which installed printer client jobs print on (or takes the one you name).
      2. Downloads the newest PrintBill release from GitHub and checks it (against GitHub's checksum when GitHub
         gives it, and always that it is PrintBill in exactly the version the release names).
      3. Puts a copy in C:\Program Files\PrintBill that Windows starts at every sign-in. For a person who
         has no PrintBill yet it installs and starts it; for everyone else it does nothing.
      4. Creates the Billing Printer with the real printer's driver.
      5. Saves the printer and the prices for the PC, so each person's PrintBill already knows them.
      6. Starts PrintBill straight away for whoever is signed in. Anyone else gets it at their next sign-in.

    Nothing is changed when the printer cannot be worked out: the installed printers are listed instead.
    A PC that already has a Billing Printer keeps its printer and prices unless you name a printer here.
    Each person's print log, and office billing, are not touched. Joining office billing is still done
    once per person in PrintBill itself (Office Billing), because the office key is a secret.

    Exit code: 0 done. 2 nothing changed (the printer could not be worked out, or a value was not accepted).
    3 the download or the install failed. 4 PrintBill is in place but the Billing Printer was not created.
    What it did is printed, and kept in C:\ProgramData\PrintBill\deploy-log.txt.

.EXAMPLE
    # Usual: no values. Works when the PC has one office printer installed.
    .\Deploy-PrintBill-Atera.ps1

.EXAMPLE
    # The printer goes by different names on different PCs: pick it by its address.
    .\Deploy-PrintBill-Atera.ps1 -PrinterIp 192.168.1.50

.EXAMPLE
    # Or by its name in Windows (Printers & scanners).
    .\Deploy-PrintBill-Atera.ps1 -Printer "HP LaserJet 4100 PCL6"
#>
[CmdletBinding()]
param(
    # The installed printer client jobs print on, by its name in Windows. Left out, the script works it out.
    [string]$Printer = "",
    # Or its network address: the installed printer that prints to this address is used.
    [string]$PrinterIp = "",
    # Price per page, 0.01 to 1.00, written like 0.10. Left out: 0.10 and 0.25 on a new PC, unchanged on one already set up.
    [string]$BwPrice = "",
    [string]$ColorPrice = "",
    # GitHub repository (owner/name) the program comes from.
    [string]$Repo = "DonnyIRIS/PrintBill",
    # Where GitHub's checksum is asked for. Only changed by the checks, to see what happens when it does not answer.
    [string]$ApiBase = "https://api.github.com",
    # Do not start PrintBill for the person signed in now; they get it at their next sign-in.
    [switch]$NoStart
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

$queueName = 'Billing Printer'
$listenPort = 9101
$portName = "PrintBill_$listenPort"

# The 64-bit places, also when the management tool runs a 32-bit PowerShell.
$programFiles = if ($env:ProgramW6432) { $env:ProgramW6432 } else { $env:ProgramFiles }
$seedDir = Join-Path $programFiles 'PrintBill'
$seedExe = Join-Path $seedDir 'PrintBill.exe'
$pcData = Join-Path $env:ProgramData 'PrintBill'
$pcSettings = Join-Path $pcData 'pc-settings.txt'
$logPath = Join-Path $pcData 'deploy-log.txt'

$script:said = New-Object System.Collections.Generic.List[string]
function Say([string]$text) { Write-Output $text; $script:said.Add($text) }
function Finish([int]$code) {
    try {
        New-Item -ItemType Directory -Path $pcData -Force | Out-Null
        [IO.File]::WriteAllLines($logPath, $script:said)
    } catch { }
    exit $code
}

function Get-Reach($printerObject) {
    # The address Windows has for a printer on a standard TCP/IP port that sends jobs as they are (RAW); else nothing.
    $reach = [pscustomobject]@{ Host = ''; Port = 9100 }
    try {
        $filter = "Name='" + ($printerObject.PortName -replace "\\", "\\\\" -replace "'", "\\'") + "'"
        $tcp = Get-CimInstance -ClassName Win32_TCPIPPrinterPort -Filter $filter -ErrorAction Stop | Select-Object -First 1
        if ($tcp -and $tcp.HostAddress -and $tcp.Protocol -eq 1 -and $tcp.PortNumber -ge 1 -and $tcp.PortNumber -le 65535) {
            $address = "$($tcp.HostAddress)".Trim()
            if ($address -and $address -ne '127.0.0.1' -and $address -ne '::1' -and $address -ne 'localhost') {
                $reach.Host = $address
                $reach.Port = [int]$tcp.PortNumber
            }
        }
    } catch { }
    return $reach
}

function Test-RealPrinter($printerObject) {
    # The same test PrintBill uses for its own list: a paper printer, not PDF, XPS, OneNote, fax or a Billing Printer.
    $name = "$($printerObject.Name)".Trim()
    $driver = "$($printerObject.DriverName)".Trim()
    $port = "$($printerObject.PortName)".Trim()
    if (-not $name) { return $false }
    if ($name -ieq $queueName) { return $false }
    if ($port -like 'PrintBill_*') { return $false }
    if (@('PORTPROMPT:', 'FILE:', 'XPSPort:', 'SHRFAX:', 'FAX:') -contains $port) { return $false }
    if ($port -like 'nul*') { return $false }
    if ($port.Length -gt 2 -and $port.Substring(1, 2) -eq ':\') { return $false }
    $both = ("$name $driver").ToLowerInvariant()
    foreach ($word in @('pdf', 'xps', 'onenote', 'fax', 'snagit', 'document converter', 'document writer', 'send to')) {
        if ($both.Contains($word)) { return $false }
    }
    return $true
}

function Read-Price([string]$text, [string]$name) {
    if (-not $text) { return $null }
    $value = 0
    if (-not [decimal]::TryParse($text, [Globalization.NumberStyles]::Number, [Globalization.CultureInfo]::InvariantCulture, [ref]$value) -or $value -lt 0.01 -or $value -gt 1) {
        throw "$name must be a price per page from 0.01 to 1.00, written like 0.10 (got '$text')."
    }
    return [Math]::Round([decimal]$value, 2)
}

try {
    Say "PrintBill setup for this PC, $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), running as $([Security.Principal.WindowsIdentity]::GetCurrent().Name) on $env:COMPUTERNAME"

    # ---- 0. Things that must hold before anything is changed
    $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    if (-not $isAdmin) { Say "ERROR: This has to run as System or as an administrator. Nothing was changed."; Finish 2 }
    if ($Printer -match '[<>]' -or $PrinterIp -match '[<>]') { Say "ERROR: Replace the example values in <angle brackets> with this office's real ones. Nothing was changed."; Finish 2 }
    if ($Repo -notmatch '^[A-Za-z0-9][A-Za-z0-9-]{0,38}/[A-Za-z0-9._-]{1,100}$') { Say "ERROR: Write the repository as owner/name. Nothing was changed."; Finish 2 }
    try {
        $priceBw = Read-Price $BwPrice '-BwPrice'
        $priceColor = Read-Price $ColorPrice '-ColorPrice'
    } catch { Say "ERROR: $($_.Exception.Message) Nothing was changed."; Finish 2 }

    # ---- 1. Which printer
    $all = @(Get-Printer -ErrorAction Stop)
    $existing = $all | Where-Object { $_.Name -ieq $queueName } | Select-Object -First 1
    $alreadySetUp = ($existing -ne $null -and $existing.PortName -like 'PrintBill_*')
    $named = ($Printer -or $PrinterIp)
    $real = $null

    if ($Printer) {
        $real = $all | Where-Object { $_.Name -ieq $Printer } | Select-Object -First 1
        if (-not $real) {
            Say "ERROR: There is no printer named '$Printer' on this PC. Nothing was changed. Installed printers:"
            $all | ForEach-Object { Say "  $($_.Name)" }
            Finish 2
        }
        if ($real.PortName -like 'PrintBill_*') { Say "ERROR: '$Printer' is a Billing Printer, not the real printer. Nothing was changed."; Finish 2 }
    } elseif ($PrinterIp) {
        $wanted = $PrinterIp.Trim()
        $found = @($all | Where-Object { (Test-RealPrinter $_) -and ((Get-Reach $_).Host -ieq $wanted) })
        if ($found.Count -eq 0) {
            Say "ERROR: No installed printer prints to $wanted. Nothing was changed. Installed printers and their addresses:"
            $all | Where-Object { Test-RealPrinter $_ } | ForEach-Object { Say "  $($_.Name)  ->  $(if ((Get-Reach $_).Host) { (Get-Reach $_).Host } else { $_.PortName })" }
            Finish 2
        }
        $real = $found | Sort-Object Name | Select-Object -First 1
        if ($found.Count -gt 1) { Say "Note: $($found.Count) printers print to $wanted; using '$($real.Name)'." }
    } elseif (-not $alreadySetUp) {
        $candidates = @($all | Where-Object { Test-RealPrinter $_ })
        if ($candidates.Count -gt 1) {
            # Several printers: one with a network address is the office printer more often than a USB one.
            $onNetwork = @($candidates | Where-Object { (Get-Reach $_).Host })
            if ($onNetwork.Count -eq 1) { $candidates = $onNetwork }
        }
        if ($candidates.Count -ne 1) {
            if ($candidates.Count -eq 0) { Say "ERROR: This PC has no office printer installed yet. Install the printer first, then run this again. Nothing was changed." }
            else {
                Say "ERROR: This PC has $($candidates.Count) printers and the script cannot tell which one client jobs print on. Nothing was changed."
                Say "Run it again with -Printer ""<name>"" or -PrinterIp <address>. The printers are:"
                $candidates | ForEach-Object { Say "  $($_.Name)  ->  $(if ((Get-Reach $_).Host) { (Get-Reach $_).Host } else { $_.PortName })" }
            }
            Finish 2
        }
        $real = $candidates[0]
    }

    if ($real) {
        $reach = Get-Reach $real
        if ($reach.Host) { Say "Real printer: $($real.Name), straight to the printer at $($reach.Host):$($reach.Port)" }
        else { Say "Real printer: $($real.Name), through its own Windows entry (keep that printer installed)" }
        Say "Driver for the Billing Printer: $($real.DriverName)"
    } else {
        Say "This PC already has a Billing Printer (driver: $($existing.DriverName)). Its printer and prices are left as they are."
    }

    # ---- 2. The program, from GitHub, checked
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    # Which release is the newest: asked of github.com itself, which (unlike GitHub's API) does not ration
    # how often an office may ask. It answers by pointing at .../releases/tag/v1.2.3.
    $tag = ''
    foreach ($try in 1..3) {
        try {
            $request = [Net.HttpWebRequest]::Create("https://github.com/$Repo/releases/latest")
            $request.AllowAutoRedirect = $false
            $request.UserAgent = 'PrintBill-Installer'
            $request.Timeout = 30000
            $response = $request.GetResponse()
            try { $location = "$($response.Headers['Location'])" } finally { $response.Close() }
            if ($location -match '/releases/tag/([^/?#]+)$') { $tag = [Uri]::UnescapeDataString($Matches[1]); break }
            throw "github.com did not name a release"
        } catch { if ($try -eq 3) { Say "ERROR: The newest release could not be found for $Repo ($($_.Exception.Message)). Nothing was changed."; Finish 3 }; Start-Sleep -Seconds (5 * $try) }
    }
    if ($tag -notmatch '^v?(\d+\.\d+\.\d+)$') { Say "ERROR: The newest release of $Repo is named '$tag', which is not a version. Nothing was changed."; Finish 3 }
    $version = $Matches[1]

    # GitHub's checksum for the file. The API that gives it is rationed (60 questions an hour for a whole
    # office), so when it does not answer, the file is checked by what it is instead: PrintBill, in exactly
    # the version the release names, fetched from github.com over a verified connection.
    $expected = ''
    try {
        $headers = @{ 'User-Agent' = 'PrintBill-Installer'; 'Accept' = 'application/vnd.github+json' }
        $release = Invoke-RestMethod -Uri "$ApiBase/repos/$Repo/releases/tags/$tag" -Headers $headers -UseBasicParsing -TimeoutSec 30
        $asset = @($release.assets | Where-Object { $_.name -eq 'PrintBill.exe' })[0]
        if ($asset -and "$($asset.digest)" -match '^sha256:([0-9a-fA-F]{64})$') { $expected = $Matches[1].ToLowerInvariant() }
    } catch { }

    function Test-IsThatVersion([string]$file) {
        try {
            $name = [Reflection.AssemblyName]::GetAssemblyName($file)
            return ($name.Name -eq 'PrintBill' -and $name.Version.ToString(3) -eq $version)
        } catch { return $false }
    }

    $haveIt = (Test-Path -LiteralPath $seedExe) -and (Test-IsThatVersion $seedExe)
    if ($haveIt -and $expected) { $haveIt = ((Get-FileHash -LiteralPath $seedExe -Algorithm SHA256).Hash.ToLowerInvariant() -eq $expected) }
    $folder = Join-Path $env:TEMP ("PrintBill-setup-" + [Guid]::NewGuid().ToString('N'))
    try {
        if ($haveIt) {
            Say "PrintBill $tag is already in $seedDir."
        } else {
            New-Item -ItemType Directory -Path $folder | Out-Null
            $downloaded = Join-Path $folder 'PrintBill.exe'
            foreach ($try in 1..3) {
                try { Invoke-WebRequest -Uri "https://github.com/$Repo/releases/download/$tag/PrintBill.exe" -Headers @{ 'User-Agent' = 'PrintBill-Installer' } -OutFile $downloaded -UseBasicParsing; break }
                catch { if ($try -eq 3) { Say "ERROR: PrintBill $tag could not be downloaded ($($_.Exception.Message)). Nothing was changed."; Finish 3 }; Start-Sleep -Seconds (5 * $try) }
            }
            if (-not (Test-IsThatVersion $downloaded)) { Say "ERROR: The download is not PrintBill $version, so it was not used. Nothing was changed."; Finish 3 }
            if ($expected) {
                $actual = (Get-FileHash -LiteralPath $downloaded -Algorithm SHA256).Hash.ToLowerInvariant()
                if ($actual -ne $expected) { Say "ERROR: The download does not match GitHub's checksum, so it was not used. Nothing was changed."; Finish 3 }
                Say "Downloaded PrintBill $tag and checked it against GitHub's checksum."
            } else {
                Say "Downloaded PrintBill $tag from github.com. GitHub's checksum could not be fetched just now, so the file was checked by its name and version instead."
            }
        }

        # ---- 3. For everybody who signs in to this PC
        try {
            New-Item -ItemType Directory -Path $pcData -Force | Out-Null
            # Readable and changeable by every user (S-1-5-32-545 = the Users group): the PC's printer and prices live here.
            & icacls.exe $pcData /grant '*S-1-5-32-545:(OI)(CI)M' /T /Q | Out-Null
            if ($LASTEXITCODE -ne 0) { throw "the shared settings folder could not be opened up for all users (icacls $LASTEXITCODE)" }
            if (-not $haveIt) {
                New-Item -ItemType Directory -Path $seedDir -Force | Out-Null
                foreach ($try in 1..5) {
                    try { Copy-Item -LiteralPath $downloaded -Destination $seedExe -Force; break }
                    catch { if ($try -eq 5) { throw }; Start-Sleep -Seconds 2 }
                }
            }
            $run = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::LocalMachine, [Microsoft.Win32.RegistryView]::Registry64).CreateSubKey('Software\Microsoft\Windows\CurrentVersion\Run')
            try { $run.SetValue('PrintBill', ('"' + $seedExe + '" /seed')) } finally { $run.Close() }
            Say "Set up for everyone who signs in: $seedExe"
        } catch {
            Say "ERROR: PrintBill could not be put in place for this PC ($($_.Exception.Message))."
            Finish 3
        }
    } finally {
        Remove-Item -LiteralPath $folder -Recurse -Force -ErrorAction SilentlyContinue
    }

    # ---- 4. The Billing Printer
    $printerMade = $true
    if ($real) {
        try {
            if (-not (Get-PrinterPort -Name $portName -ErrorAction SilentlyContinue)) {
                Add-PrinterPort -Name $portName -PrinterHostAddress '127.0.0.1' -PortNumber $listenPort
            }
            # PrintBill does not answer printer status queries; leaving them on would show the printer as offline.
            try { Get-CimInstance -ClassName Win32_TCPIPPrinterPort -Filter "Name='$portName'" | Set-CimInstance -Property @{ SNMPEnabled = $false } } catch { }
            if (Get-Printer -Name $queueName -ErrorAction SilentlyContinue) {
                Set-Printer -Name $queueName -DriverName $real.DriverName -PortName $portName
                Say "Billing Printer: updated (driver: $($real.DriverName))"
            } else {
                Add-Printer -Name $queueName -DriverName $real.DriverName -PortName $portName
                Say "Billing Printer: created (driver: $($real.DriverName))"
            }
            # Send each job only after it has fully spooled, so Windows knows the whole page count first.
            try { Get-CimInstance -ClassName Win32_Printer | Where-Object { $_.Name -eq $queueName } | Set-CimInstance -Property @{ Queued = $true } } catch { }
        } catch {
            $printerMade = $false
            Say "ERROR: The Billing Printer could not be created ($($_.Exception.Message)). It can also be created from PrintBill's Settings."
        }
    }

    # ---- 5. The PC's settings: which printer, and the prices
    if ($real -or $priceBw -ne $null -or $priceColor -ne $null) {
        try {
            $map = [ordered]@{}
            if (Test-Path -LiteralPath $pcSettings) {
                foreach ($line in [IO.File]::ReadAllLines($pcSettings)) {
                    if ($line.StartsWith('#')) { continue }
                    $eq = $line.IndexOf('=')
                    if ($eq -gt 0) { $map[$line.Substring(0, $eq).Trim()] = $line.Substring($eq + 1) }
                }
            }
            $hadTarget = (("$($map['target_host'])".Trim()) -or ("$($map['target_printer'])".Trim()))
            if ($real -or $hadTarget) {
                if ($real) {
                    $reach = Get-Reach $real
                    if ($reach.Host) { $map['target_mode'] = 'ip'; $map['target_host'] = $reach.Host; $map['target_port'] = "$($reach.Port)"; if (-not $map.Contains('target_printer')) { $map['target_printer'] = '' } }
                    else { $map['target_mode'] = 'printer'; $map['target_printer'] = $real.Name; if (-not $map.Contains('target_host')) { $map['target_host'] = '' }; if (-not $map.Contains('target_port')) { $map['target_port'] = '9100' } }
                    $map['billing_queue'] = $queueName
                    $map['listen_port'] = "$listenPort"
                }
                if ($priceBw -ne $null) { $map['price_bw'] = $priceBw.ToString([Globalization.CultureInfo]::InvariantCulture) } elseif (-not $map.Contains('price_bw')) { $map['price_bw'] = '0.10' }
                if ($priceColor -ne $null) { $map['price_color'] = $priceColor.ToString([Globalization.CultureInfo]::InvariantCulture) } elseif (-not $map.Contains('price_color')) { $map['price_color'] = '0.25' }
                if (-not $map.Contains('stuck_clear_minutes')) { $map['stuck_clear_minutes'] = '30' }
                # Saved now, so that each person's PrintBill takes these in place of what it had.
                $map['saved_at'] = [DateTime]::UtcNow.Ticks.ToString([Globalization.CultureInfo]::InvariantCulture)

                $text = New-Object System.Text.StringBuilder
                [void]$text.AppendLine('# PrintBill settings for this PC, shared by everyone who signs in. Change them in PrintBill > Settings.')
                foreach ($key in @('saved_at', 'billing_queue', 'listen_port', 'target_mode', 'target_host', 'target_port', 'target_printer', 'price_bw', 'price_color', 'stuck_clear_minutes')) {
                    if ($map.Contains($key)) { [void]$text.AppendLine("$key=$($map[$key])") }
                }
                $temp = "$pcSettings.$([Guid]::NewGuid().ToString('N').Substring(0, 8)).tmp"
                [IO.File]::WriteAllText($temp, $text.ToString(), (New-Object System.Text.UTF8Encoding($false)))
                Move-Item -LiteralPath $temp -Destination $pcSettings -Force
                Say "Saved for the PC: prices $($map['price_bw']) Black & White, $($map['price_color']) Color"
            } else {
                Say "Note: the prices were not saved, because this PC's settings file does not name a printer yet. Change prices in PrintBill > Settings."
            }
        } catch {
            Say "WARNING: The PC's settings could not be saved ($($_.Exception.Message)). PrintBill will ask which printer to use when it starts."
        }
    }

    # ---- 6. Whoever is signed in now gets it now
    if ($NoStart) {
        Say "Not started now (-NoStart). Each person gets PrintBill at their next sign-in."
    } elseif (-not @(Get-Process -Name explorer -ErrorAction SilentlyContinue).Count) {
        Say "Nobody is signed in. Each person gets PrintBill at their next sign-in."
    } else {
        $taskName = 'PrintBill first start'
        try {
            # Runs as whoever is signed in (members of Users), in their own session, with their own rights.
            $action = New-ScheduledTaskAction -Execute $seedExe -Argument '/seed'
            $principal = New-ScheduledTaskPrincipal -GroupId 'S-1-5-32-545' -RunLevel Limited
            $settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 5)
            Register-ScheduledTask -TaskName $taskName -Action $action -Principal $principal -Settings $settings -Force | Out-Null
            Start-ScheduledTask -TaskName $taskName
            $running = $false
            foreach ($i in 1..20) {
                Start-Sleep -Seconds 1
                if (@(Get-Process -Name PrintBill -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -ne 0 }).Count -gt 0) { $running = $true; break }
            }
            if ($running) { Say "PrintBill is running for the person signed in." }
            else { Say "Note: PrintBill was not seen starting for the person signed in. They get it at their next sign-in." }
        } catch {
            Say "Note: PrintBill could not be started for the person signed in ($($_.Exception.Message)). They get it at their next sign-in."
        } finally {
            Unregister-ScheduledTask -TaskName $taskName -Confirm:$false -ErrorAction SilentlyContinue
        }
    }

    if (-not $printerMade) { Say "Finished, but without a Billing Printer."; Finish 4 }
    Say "Done. PrintBill $tag is set up on this PC and keeps itself up to date."
    Finish 0
} catch {
    Say "ERROR: $($_.Exception.Message)"
    Finish 3
}
