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
        Return PcSetupScript.PortName(listenPort)
    End Function

    ''' <summary>Where the copy for everyone lives once an administrator has set the PC up.</summary>
    Public Shared ReadOnly Property SeedExe As String
        Get
            Return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "PrintBill", "PrintBill.exe")
        End Get
    End Property

    ''' <summary>True when Windows starts PrintBill's set-up-for-this-person step at every sign-in on this PC.</summary>
    Public Shared ReadOnly Property IsSetUpForEveryone As Boolean
        Get
            Try
                Using key As Microsoft.Win32.RegistryKey = Microsoft.Win32.RegistryKey.OpenBaseKey(Microsoft.Win32.RegistryHive.LocalMachine, Microsoft.Win32.RegistryView.Default).OpenSubKey(PcSetupScript.MachineRunKey, False)
                    If key Is Nothing Then Return False
                    Dim value As String = TryCast(key.GetValue(PcSetupScript.RunValueName), String)
                    Return Not String.IsNullOrWhiteSpace(value) AndAlso value.IndexOf(PcSetupScript.SeedSwitch, StringComparison.OrdinalIgnoreCase) >= 0
                End Using
            Catch
                Return False
            End Try
        End Get
    End Property

    ''' <summary>The PowerShell commands that create the port and the printer entry (for the record, or to run by hand).</summary>
    Public Shared Function CommandText(queueName As String, driverName As String, listenPort As Integer) As String
        Return PcSetupScript.CommandText(queueName, driverName, listenPort, SeedSource)
    End Function

    ''' <summary>The PrintBill.exe that is copied to Program Files for everyone: this person's installed copy, else the one running.</summary>
    Private Shared ReadOnly Property SeedSource As String
        Get
            Return If(Installer.IsInstalled, Installer.InstalledExe, Installer.CurrentExe)
        End Get
    End Property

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
        script.AppendLine("    $seedNote = ''")
        script.Append(CommandText(queueName, driverName, listenPort))
        script.AppendLine("    Set-Content -LiteralPath $resultPath -Value ('OK' + $(if ($seedNote) { ' SEED: ' + $seedNote } else { '' })) -Encoding UTF8")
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
            If text = "OK" OrElse text.StartsWith("OK SEED: ", StringComparison.Ordinal) Then
                message = """" & queueName & """ is ready. It uses the driver """ & driverName & """ and sends to PrintBill on port " & listenPort.ToString() & "."
                If text = "OK" Then
                    message &= " PrintBill will be there for everyone who signs in to this PC."
                Else
                    message &= Environment.NewLine & Environment.NewLine &
                        "One part did not work: PrintBill could not be set up for everyone who signs in to this PC (" & text.Substring(9) & "). " &
                        "It works for you. Other people on this PC need the install step run once while they are signed in."
                End If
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

    ''' <summary>
    ''' Stops PrintBill being set up for people who sign in to this PC (administrator approval needed).
    ''' Returns True on success; message explains the outcome either way.
    ''' </summary>
    Public Shared Function RemoveForEveryone(ByRef message As String) As Boolean
        Dim script As String = "$ErrorActionPreference = 'Stop'" & Environment.NewLine & PcSetupScript.RemoveSeedText()
        Dim encoded As String = Convert.ToBase64String(Encoding.Unicode.GetBytes(script))
        Dim psi As New ProcessStartInfo("powershell.exe", "-NoProfile -NonInteractive -ExecutionPolicy Bypass -WindowStyle Hidden -EncodedCommand " & encoded) With {
            .UseShellExecute = True,
            .Verb = "runas",
            .WindowStyle = ProcessWindowStyle.Hidden}
        Try
            Using p As Process = Process.Start(psi)
                If p Is Nothing OrElse Not p.WaitForExit(120000) Then
                    message = "Windows did not finish the change."
                    Return False
                End If
            End Using
        Catch ex As Win32Exception
            message = If(ex.NativeErrorCode = 1223, "Cancelled at the Windows administrator prompt.", ex.Message)
            Return False
        Catch ex As Exception
            message = ex.Message
            Return False
        End Try
        If IsSetUpForEveryone Then
            message = "Windows still starts PrintBill for everyone on this PC; the change did not go through."
            Return False
        End If
        message = "PrintBill will no longer be set up for other people who sign in to this PC."
        Return True
    End Function

    ''' <summary>Doubles single quotes for use inside a PowerShell single-quoted string.</summary>
    Private Shared Function Quote(text As String) As String
        Return PcSetupScript.Quote(text)
    End Function
End Class
