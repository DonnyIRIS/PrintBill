<#
    A short look at the billing prompt alone, on a real Windows machine, without installing anything: the prompt is
    shown by the test harness (it is the same window PrintBill shows) and is cancelled in each of the ways a person
    can cancel it. Started by hand from the workflow (the "quick" box); it never publishes anything.
#>
param(
    [Parameter(Mandatory)] [string]$Harness    # tests\UiShots output UiShots.exe
)
$ErrorActionPreference = 'Stop'
$work = Join-Path $env:TEMP "printbill-quick-$PID"
New-Item -ItemType Directory -Path $work -Force | Out-Null
$shots = Join-Path $(if ($env:RUNNER_TEMP) { $env:RUNNER_TEMP } else { $env:TEMP }) 'printbill-shots'
New-Item -ItemType Directory -Path $shots -Force | Out-Null
$activity = Join-Path $env:LOCALAPPDATA 'PrintBill\activity-log.txt'
$script:wrong = @()

function Drive($arguments, $seconds = 150) {
    $out = Join-Path $work ("drive-" + [Guid]::NewGuid().ToString('N').Substring(0, 8) + ".txt")
    $p = Start-Process -FilePath $Harness -ArgumentList (@($arguments[0], "`"$(Join-Path $work 'unused.db')`"", "`"$out`"") + @($arguments | Select-Object -Skip 1 | ForEach-Object { "`"$_`"" })) -PassThru -WorkingDirectory (Split-Path $Harness)
    $null = $p.Handle
    if (-not $p.WaitForExit($seconds * 1000)) { $p.Kill(); throw "the harness did not finish ($($arguments[0]))" }
    if (-not (Test-Path $out)) { throw "the harness wrote nothing ($($arguments[0]))" }
    return ,@(Get-Content $out)
}
function Answer($billing, $kind, $action, $wait = 30) {
    $line = (Drive @('answer', $billing, $kind, $action, "$wait") ($wait + 120))[0]
    Write-Host "    prompt> $line"
    return $line
}
function ActivityCount { if (Test-Path $activity) { @(Get-Content $activity).Count } else { 0 } }
function Check($condition, $text) {
    if ($condition) { Write-Host "  ok   $text" } else { Write-Host "  NOT OK: $text"; $script:wrong += $text }
}

# The prompt writes down how Windows says it is being closed when this is set (see TestHooks).
$env:PRINTBILL_CHECKS = '1'
foreach ($way in 'mouse', 'esc', 'x', 'invoke') {
    $suffix = if ($way -eq 'invoke') { '' } else { "-$way" }
    Write-Host ""
    Write-Host "=== Cancelling the prompt with: $way"
    $mark = ActivityCount
    # A prompt for a document that has been held for two days, with one more waiting.
    $result = Join-Path $work "result-$way.txt"
    $shown = Start-Process -FilePath $Harness -ArgumentList @('prompt-old', "`"$(Join-Path $work "prompt-$way.db")`"") -PassThru -RedirectStandardOutput $result -WorkingDirectory (Split-Path $Harness)
    try {
        $said = Answer '-' 'none' 'look'
        Check ($said -like 'DONE look | status: This document was printed on *') "the prompt is on screen and says since when the document has waited ($said)"
        if ($way -eq 'mouse') {
            $p = Start-Process -FilePath $Harness -ArgumentList @('screen', "`"$(Join-Path $work 'unused.db')`"", "`"$(Join-Path $shots 'quick-prompt-held-two-days.png')`"", '"PrintBill - billing number needed"') -PassThru -WorkingDirectory (Split-Path $Harness)
            $null = $p.WaitForExit(30000)
        }
        $said = Answer '-' 'none' "cancelno$suffix"
        Check ($said -eq 'DONE cancelno | prompt still open') "it asks 'Cancel this print?'; answered No, the prompt stays ($said)"
        Check (-not $shown.HasExited) "the prompt's program is still there"
        $said = Answer '-' 'none' "cancel$suffix"
        Check ($said -like 'DONE cancel | prompt closed |*') "asked again and answered Yes, the prompt closes ($said)"
        $null = $shown.WaitForExit(10000)
        Check ($shown.HasExited) "and its program has ended"
        $outcome = (Get-Content $result -ErrorAction SilentlyContinue | Select-Object -Last 1)
        Check ($outcome -eq 'RESULT Cancel discarded=True') "the prompt says the document was cancelled by the person, not merely closed ($outcome)"
    } catch {
        Write-Host "  NOT OK: $($_.Exception.Message)"
        $script:wrong += "$way :: $($_.Exception.Message)"
    } finally {
        if (-not $shown.HasExited) { $shown.Kill() }
        Get-Content $activity -ErrorAction SilentlyContinue | Select-Object -Skip $mark | ForEach-Object { Write-Host "      activity> $_" }
    }
}
Remove-Item Env:PRINTBILL_CHECKS

Write-Host ""
if ($script:wrong.Count -gt 0) {
    $script:wrong | ForEach-Object { Write-Host "NOT OK: $_" }
    throw "FAILED: $($script:wrong.Count) thing(s) noted above did not hold"
}
Write-Host "The quick look at the prompt passed."
