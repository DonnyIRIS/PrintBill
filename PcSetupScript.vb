Option Strict On
Option Explicit On

Imports System
Imports System.Text

''' <summary>
''' The PowerShell text for the one administrator step on a PC: the Billing Printer entry, and the pieces
''' that make PrintBill work for everybody who signs in to the PC, not only the person who set it up.
''' </summary>
Public Module PcSetupScript

    ''' <summary>Started by Windows at every sign-in (from Program Files): sets PrintBill up for a person who does not have it yet.</summary>
    Public Const SeedSwitch As String = "/seed"

    ''' <summary>The name of the start-at-sign-in entry, both the one for everybody and each person's own.</summary>
    Public Const RunValueName As String = "PrintBill"

    Public Const MachineRunKey As String = "Software\Microsoft\Windows\CurrentVersion\Run"

    Public Function PortName(listenPort As Integer) As String
        Return "PrintBill_" & listenPort.ToString()
    End Function

    ''' <summary>
    ''' The commands that create the port and the printer entry (for the record, or to run by hand).
    ''' With seedFrom (the path of a PrintBill.exe), they also set the PC up for everyone who signs in:
    ''' a copy in Program Files that Windows starts at sign-in, and a shared settings folder all users may write to.
    ''' </summary>
    Public Function CommandText(queueName As String, driverName As String, listenPort As Integer, Optional seedFrom As String = Nothing) As String
        Dim sb As New StringBuilder()
        sb.AppendLine("$portName = '" & Quote(PortName(listenPort)) & "'")
        sb.AppendLine("if (-not (Get-PrinterPort -Name $portName -ErrorAction SilentlyContinue)) {")
        sb.AppendLine("    Add-PrinterPort -Name $portName -PrinterHostAddress '127.0.0.1' -PortNumber " & listenPort.ToString())
        sb.AppendLine("}")
        sb.AppendLine("# PrintBill does not answer printer status queries; leaving them on would show the printer as offline.")
        sb.AppendLine("try { Get-CimInstance -ClassName Win32_TCPIPPrinterPort -Filter (""Name='"" + $portName + ""'"") | Set-CimInstance -Property @{ SNMPEnabled = $false } } catch { }")
        sb.AppendLine("if (Get-Printer -Name '" & Quote(queueName) & "' -ErrorAction SilentlyContinue) {")
        sb.AppendLine("    Set-Printer -Name '" & Quote(queueName) & "' -DriverName '" & Quote(driverName) & "' -PortName $portName")
        sb.AppendLine("} else {")
        sb.AppendLine("    Add-Printer -Name '" & Quote(queueName) & "' -DriverName '" & Quote(driverName) & "' -PortName $portName")
        sb.AppendLine("}")
        sb.AppendLine("# Send each job only after it has fully spooled (Advanced > 'Start printing after last page is spooled'),")
        sb.AppendLine("# so Windows knows the whole page count before PrintBill receives the job.")
        sb.AppendLine("try { Get-CimInstance -ClassName Win32_Printer | Where-Object { $_.Name -eq '" & Quote(queueName) & "' } | Set-CimInstance -Property @{ Queued = $true } } catch { }")
        If Not String.IsNullOrWhiteSpace(seedFrom) Then sb.Append(SeedText(seedFrom))
        Return sb.ToString()
    End Function

    ''' <summary>
    ''' The part for everybody who uses the PC. It never stops the printer setup: what went wrong, if anything,
    ''' is left in $seedNote.
    ''' </summary>
    Public Function SeedText(seedFrom As String) As String
        Dim sb As New StringBuilder()
        sb.AppendLine("# The Billing Printer is shared by everyone who signs in to this PC, so PrintBill has to be there for everyone too.")
        sb.AppendLine("$seedNote = ''")
        sb.AppendLine("try {")
        sb.AppendLine("    # Settings for the PC (printer and prices), readable and changeable by every user (S-1-5-32-545 = the Users group).")
        sb.AppendLine("    $pcData = Join-Path $env:ProgramData 'PrintBill'")
        sb.AppendLine("    New-Item -ItemType Directory -Path $pcData -Force | Out-Null")
        sb.AppendLine("    & icacls.exe $pcData /grant '*S-1-5-32-545:(OI)(CI)M' /T /Q | Out-Null")
        sb.AppendLine("    if ($LASTEXITCODE -ne 0) { throw ""The shared settings folder could not be opened up for all users (icacls $LASTEXITCODE)."" }")
        sb.AppendLine("    # A copy only administrators can change. Windows starts it at each sign-in; it sets PrintBill up for a person who does not have it yet.")
        sb.AppendLine("    $seedDir = Join-Path $env:ProgramFiles 'PrintBill'")
        sb.AppendLine("    $seedExe = Join-Path $seedDir 'PrintBill.exe'")
        sb.AppendLine("    $seedFrom = '" & Quote(seedFrom) & "'")
        sb.AppendLine("    New-Item -ItemType Directory -Path $seedDir -Force | Out-Null")
        sb.AppendLine("    if ($seedFrom -ne $seedExe) { Copy-Item -LiteralPath $seedFrom -Destination $seedExe -Force }")
        sb.AppendLine("    Set-ItemProperty -Path 'HKLM:\" & MachineRunKey & "' -Name '" & RunValueName & "' -Value ('""' + $seedExe + '"" " & SeedSwitch & "')")
        sb.AppendLine("} catch { $seedNote = $_.Exception.Message }")
        Return sb.ToString()
    End Function

    ''' <summary>The commands that stop PrintBill being set up for people who sign in to this PC (the Billing Printer is left alone).</summary>
    Public Function RemoveSeedText() As String
        Dim sb As New StringBuilder()
        sb.AppendLine("Remove-ItemProperty -Path 'HKLM:\" & MachineRunKey & "' -Name '" & RunValueName & "' -ErrorAction SilentlyContinue")
        sb.AppendLine("$seedDir = Join-Path $env:ProgramFiles 'PrintBill'")
        sb.AppendLine("if (Test-Path -LiteralPath $seedDir) { Remove-Item -LiteralPath $seedDir -Recurse -Force }")
        Return sb.ToString()
    End Function

    ''' <summary>Doubles single quotes for use inside a PowerShell single-quoted string.</summary>
    Public Function Quote(text As String) As String
        Return If(text, "").Replace("'", "''")
    End Function
End Module
