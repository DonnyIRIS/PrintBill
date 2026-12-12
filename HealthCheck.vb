Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Linq
Imports System.Text

''' <summary>
''' A short running record of what PrintBill did and saw (jobs arriving, sends, stuck jobs), kept in
''' activity-log.txt in the data folder. It holds document names but nothing of the documents themselves.
''' When something goes wrong at a PC, this is what tells what happened there and when.
''' </summary>
Public NotInheritable Class ActivityLog

    Private Sub New()
    End Sub

    Private Shared ReadOnly Gate As New Object()
    Private Const MaxBytes As Long = 300000

    Public Shared ReadOnly Property FilePath As String
        Get
            Return Path.Combine(AppPaths.DataDir, "activity-log.txt")
        End Get
    End Property

    Public Shared Sub Add(text As String)
        Try
            SyncLock Gate
                Dim info As New FileInfo(FilePath)
                If info.Exists AndAlso info.Length > MaxBytes Then
                    ' Keep the newer half.
                    Dim lines As String() = File.ReadAllLines(FilePath)
                    File.WriteAllLines(FilePath, lines.Skip(lines.Length \ 2))
                End If
                File.AppendAllText(FilePath, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") & "  " & If(text, "").Replace(ControlChars.Cr, " "c).Replace(ControlChars.Lf, " "c) & Environment.NewLine)
            End SyncLock
        Catch
            ' The record is a convenience; printing never waits on it.
        End Try
    End Sub

    ''' <summary>The last lines of the record, oldest first.</summary>
    Public Shared Function Tail(count As Integer) As List(Of String)
        Try
            SyncLock Gate
                If Not File.Exists(FilePath) Then Return New List(Of String)()
                Dim lines As String() = File.ReadAllLines(FilePath)
                Return lines.Skip(Math.Max(0, lines.Length - count)).ToList()
            End SyncLock
        Catch
            Return New List(Of String)()
        End Try
    End Function
End Class

''' <summary>Gathers what the printing check needs from Windows and from the printer.</summary>
Public NotInheritable Class HealthCheck

    Private Sub New()
    End Sub

    ''' <summary>
    ''' Looks at PrintBill, the Billing Printer, the real printer's Windows entry and, when its address is known,
    ''' the printer itself. Takes a few seconds when the printer does not answer; call it off the UI thread.
    ''' </summary>
    Public Shared Function Gather(settings As AppSettings, listenerRunning As Boolean, listenerProblem As String,
                                  lastJobReceived As DateTime?, lastReceiveProblem As String) As HealthFacts
        Dim f As New HealthFacts() With {
            .Version = Updater.CurrentVersion.ToString(3),
            .UserName = Environment.UserName,
            .Computer = Environment.MachineName,
            .CheckedAt = DateTime.Now,
            .ListenerRunning = listenerRunning,
            .ListenerProblem = If(listenerProblem, ""),
            .ListenPort = settings.ListenPort,
            .Configured = settings.IsConfigured,
            .TargetIsWindowsPrinter = settings.TargetMode = AppSettings.ModePrinter,
            .TargetDescription = settings.TargetDescription,
            .BillingName = settings.BillingQueueName,
            .LastJobReceived = lastJobReceived,
            .LastReceiveProblem = If(lastReceiveProblem, "")}
        If Not listenerRunning Then f.PortHolder = PortOwner.Find(settings.ListenPort)
        f.Billing = Spooler.GetQueue(settings.BillingQueueName)
        If f.Billing.Exists Then f.BillingPort = Spooler.PortTargetOf(f.Billing.Port)
        f.ForEveryone = PrinterSetup.IsSetUpForEveryone
        If Not settings.IsConfigured Then Return f

        If f.TargetIsWindowsPrinter Then
            f.Target = Spooler.GetQueue(settings.TargetPrinter)
            If f.Target.Exists Then
                Dim port As PortTarget = Spooler.PortTargetOf(f.Target.Port)
                If port.IsTcpIp AndAlso port.Host.Length > 0 AndAlso port.Host <> "127.0.0.1" Then
                    ' Only a plain ("RAW") port takes a test connection the way a print job would.
                    f.Printer = PrinterProbe.Ask(port.Host, If(port.IsRaw, port.Number, 9100))
                End If
            End If
        Else
            f.Printer = PrinterProbe.Ask(settings.TargetHost, settings.TargetPort)
        End If
        Return f
    End Function

    ''' <summary>The check's findings as text, with the recent activity record underneath.</summary>
    Public Shared Function FullReport(f As HealthFacts, findings As List(Of HealthFinding)) As String
        Dim sb As New StringBuilder(PrintHealth.ReportText(f, findings))
        Dim recent As List(Of String) = ActivityLog.Tail(40)
        If recent.Count > 0 Then
            sb.AppendLine()
            sb.AppendLine("Recent activity on this PC for " & f.UserName & ":")
            For Each line In recent
                sb.AppendLine("    " & line)
            Next
        End If
        Return sb.ToString()
    End Function
End Class
