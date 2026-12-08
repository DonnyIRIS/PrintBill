Option Strict On
Option Explicit On

Imports System
Imports System.ComponentModel
Imports System.Diagnostics
Imports System.IO
Imports System.Text

''' <summary>
''' The one-time, administrator step: create the "Billing Printer" entry that sends
''' its output to PrintBill on this PC instead of to the printer.
''' </summary>
Public NotInheritable Class PrinterSetup

    Private Sub New()
    End Sub

    Public Shared Function PortName(listenPort As Integer) As String
        Return "PrintBill_" & listenPort.ToString()
    End Function

    ''' <summary>The PowerShell commands that create the port and the printer entry (for the record, or to run by hand).</summary>
    Public Shared Function CommandText(queueName As String, driverName As String, listenPort As Integer) As String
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
        Return sb.ToString()
    End Function

    ''' <summary>
    ''' Runs the setup with administrator rights (Windows asks for approval).
    ''' Returns True on success; message explains the outcome either way.
    ''' </summary>
    Public Shared Function CreateBillingPrinter(queueName As String, driverName As String, listenPort As Integer, ByRef message As String) As Boolean
        Dim resultPath As String = Path.Combine(Path.GetTempPath(), "PrintBill-setup-" & Guid.NewGuid().ToString("N") & ".txt")
        Dim script As New StringBuilder()
        script.AppendLine("$ErrorActionPreference = 'Stop'")
        script.AppendLine("$resultPath = '" & Quote(resultPath) & "'")
        script.AppendLine("try {")
        script.Append(CommandText(queueName, driverName, listenPort))
        script.AppendLine("    Set-Content -LiteralPath $resultPath -Value 'OK' -Encoding UTF8")
        script.AppendLine("} catch {")
        script.AppendLine("    Set-Content -LiteralPath $resultPath -Value ('ERROR: ' + $_.Exception.Message) -Encoding UTF8")
        script.AppendLine("}")

        Dim encoded As String = Convert.ToBase64String(Encoding.Unicode.GetBytes(script.ToString()))
        Dim psi As New ProcessStartInfo("powershell.exe", "-NoProfile -NonInteractive -ExecutionPolicy Bypass -WindowStyle Hidden -EncodedCommand " & encoded) With {
            .UseShellExecute = True,
            .Verb = "runas",
            .WindowStyle = ProcessWindowStyle.Hidden}
        Try
            Using p As Process = Process.Start(psi)
                If p Is Nothing Then
                    message = "Windows did not start the setup."
                    Return False
                End If
                If Not p.WaitForExit(180000) Then
                    message = "The setup did not finish within three minutes."
                    Return False
                End If
            End Using
        Catch ex As Win32Exception
            ' 1223 = the administrator prompt was declined.
            message = If(ex.NativeErrorCode = 1223, "Setup was cancelled at the Windows administrator prompt.", "The setup could not be started: " & ex.Message)
            Return False
        Catch ex As Exception
            message = "The setup could not be started: " & ex.Message
            Return False
        End Try

        Try
            If Not File.Exists(resultPath) Then
                message = "The setup ran but did not report a result. Check Printers & scanners for """ & queueName & """."
                Return False
            End If
            Dim text As String = File.ReadAllText(resultPath).Trim()
            File.Delete(resultPath)
            If text = "OK" Then
                message = """" & queueName & """ is ready. It uses the driver """ & driverName & """ and sends to PrintBill on port " & listenPort.ToString() & "."
                Dim details As Spooler.PrinterDetails = Spooler.GetDetails(queueName)
                If details IsNot Nothing AndAlso Not details.SpoolsWholeJobFirst Then
                    message &= Environment.NewLine & Environment.NewLine &
                        "One setting could not be changed automatically. In Windows, open this printer's Printer properties > Advanced and choose " &
                        """Start printing after last page is spooled"". Without it, page counts taken from Windows can come out low."
                End If
                Return True
            End If
            message = If(text.StartsWith("ERROR: ", StringComparison.Ordinal), text.Substring(7), text)
            Return False
        Catch ex As Exception
            message = "The setup result could not be read: " & ex.Message
            Return False
        End Try
    End Function

    ''' <summary>Doubles single quotes for use inside a PowerShell single-quoted string.</summary>
    Private Shared Function Quote(text As String) As String
        Return If(text, "").Replace("'", "''")
    End Function
End Class
