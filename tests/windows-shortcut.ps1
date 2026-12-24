<#
    "Install PrintBill.cmd" on a real Windows machine: double-clicked the way a person would (cmd runs it),
    it has to install the published PrintBill for that person and start it. Branch only; publishes nothing.
#>
param([Parameter(Mandatory)] [string]$Harness)
$ErrorActionPreference = 'Stop'
$file = (Resolve-Path (Join-Path $PSScriptRoot '..\Install PrintBill.cmd')).Path
$installed = Join-Path $env:LOCALAPPDATA 'Programs\PrintBill\PrintBill.exe'
$script:wrong = @()
function Check($condition, $text) { if ($condition) { Write-Host "  ok   $text" } else { Write-Host "  NOT OK: $text"; $script:wrong += $text } }

Write-Host "=== A. The file as it will sit on a desktop"
$bytes = [IO.File]::ReadAllBytes($file)
Check (-not ($bytes | Where-Object { $_ -gt 127 })) "plain text only"
Check ([Text.Encoding]::ASCII.GetString($bytes) -match "`r`n" -and [Text.Encoding]::ASCII.GetString($bytes) -notmatch "(?<!`r)`n") "Windows line endings throughout"
Check (-not (Test-Path $installed)) "PrintBill is not installed for $env:USERNAME yet"

Write-Host ""
Write-Host "=== B. Run it, from a desktop folder with a space in its path"
$desk = Join-Path $env:TEMP "Desk top $PID"
New-Item -ItemType Directory -Path $desk -Force | Out-Null
Copy-Item -LiteralPath $file -Destination $desk
$copy = Join-Path $desk 'Install PrintBill.cmd'
$out = Join-Path $env:TEMP "shortcut-out-$PID.txt"
Write-Host "  started from PowerShell $($PSVersionTable.PSVersion); its module path names PowerShell 7: $([bool]($env:PSModulePath -match 'PowerShell\\7'))"
$p = Start-Process -FilePath "$env:ComSpec" -ArgumentList '/c', "`"`"$copy`"`" < nul" -PassThru -RedirectStandardOutput $out -RedirectStandardError "$out.err" -WindowStyle Hidden
$null = $p.Handle
$ended = $p.WaitForExit(240000)
Get-Content $out, "$out.err" -ErrorAction SilentlyContinue | ForEach-Object { Write-Host "    | $_" }
Check $ended "it finishes by itself"
Check (-not ((Get-Content $out -ErrorAction SilentlyContinue | Out-String) -match 'Press any key|NOT installed')) "it reports no failure and does not stop for a key"
if (-not $ended) { try { $p.Kill() } catch { } }
Check ($ended -and $p.ExitCode -eq 0) "it ends with code 0 (got $(if ($ended) { $p.ExitCode } else { 'none' }))"
Check (Test-Path $installed) "PrintBill is installed for $env:USERNAME"
$ask = @{ 'User-Agent' = 'PrintBill-check' }
if ($env:GH_TOKEN) { $ask['Authorization'] = "Bearer $env:GH_TOKEN" }
$release = Invoke-RestMethod -Uri "https://api.github.com/repos/DonnyIRIS/PrintBill/releases/latest" -Headers $ask
$digest = (@($release.assets | Where-Object { $_.name -eq 'PrintBill.exe' })[0].digest -replace '^sha256:', '').ToLowerInvariant()
if (Test-Path $installed) { Check ((Get-FileHash $installed -Algorithm SHA256).Hash.ToLowerInvariant() -eq $digest) "it is the published release $($release.tag_name), byte for byte" }
$running = $false
foreach ($i in 1..40) { if (@(Get-Process -Name PrintBill -ErrorAction SilentlyContinue).Count -ge 1) { $running = $true; break }; Start-Sleep -Milliseconds 500 }
Check $running "PrintBill is running"
$title = ''
foreach ($i in 1..40) { $title = (Get-Process -Name PrintBill -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle } | Select-Object -First 1).MainWindowTitle; if ($title) { break }; Start-Sleep -Milliseconds 500 }
Write-Host "  window on screen: '$title'"
Check ([bool]$title) "its first window is on screen for the person to answer"

Write-Host ""
Write-Host "=== C. When the install cannot work, the window stays and says so"
$broken = Join-Path $desk 'Broken.cmd'
(Get-Content -LiteralPath $copy -Raw).Replace('raw.githubusercontent.com/DonnyIRIS/PrintBill/main/Install-PrintBill.ps1', 'raw.githubusercontent.com/DonnyIRIS/PrintBill/main/No-Such-File.ps1') | Set-Content -LiteralPath $broken -NoNewline -Encoding ascii
$out2 = Join-Path $env:TEMP "shortcut-out2-$PID.txt"
$p = Start-Process -FilePath "$env:ComSpec" -ArgumentList '/c', "`"`"$broken`"`" < nul" -PassThru -RedirectStandardOutput $out2 -RedirectStandardError "$out2.err" -WindowStyle Hidden
$null = $p.Handle
$ended = $p.WaitForExit(120000)
if (-not $ended) { try { $p.Kill() } catch { } }
$said = (Get-Content $out2 -ErrorAction SilentlyContinue | Out-String)
Check ($said -match 'PrintBill was NOT installed') "it says PrintBill was NOT installed"
Check ($said -match 'Press any key') "and waits for a key so the message can be read"
Check ($ended -and $p.ExitCode -eq 1) "then ends with code 1 (got $(if ($ended) { $p.ExitCode } else { 'none' }))"

Write-Host ""
if ($script:wrong.Count -gt 0) { $script:wrong | ForEach-Object { Write-Host "NOT OK: $_" }; throw "FAILED: $($script:wrong.Count) thing(s) noted above did not hold" }
Write-Host "The install file passed every check."
