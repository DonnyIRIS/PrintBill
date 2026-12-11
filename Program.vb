Option Strict On
Option Explicit On

Imports System
Imports System.Diagnostics
Imports System.Linq
Imports System.Runtime.InteropServices
Imports System.Threading
Imports System.Windows.Forms

''' <summary>
''' PrintBill entry point. One copy per signed-in user; it lives in the notification area.
'''   PrintBill.exe            starts PrintBill (if needed) and opens the Print Log
'''   PrintBill.exe /startup   starts quietly at sign-in, tray icon only
'''   PrintBill.exe /stop      stops the copy that is running (for scripts and administrators)
'''   PrintBill.exe /install   sets this PC up in one go without showing a window (see SetupOptions for the choices)
'''   PrintBill.exe /updated   used by the self-update: waits for the previous version to close, then starts PrintBill afresh (/updated-clean)
'''   PrintBill.exe /updated-clean   the fresh start after an update: quiet, and says which version was installed
'''   PrintBill.exe /selftest  used by the self-update: checks this copy can start and open the database, then exits
'''   PrintBill.exe /seed      started by Windows at sign-in on a PC set up for everyone: gives PrintBill to a person who has none yet
'''   PrintBill.exe /check     starts PrintBill (if needed) and opens Check Printing
''' </summary>
Public Module Program

    <DllImport("user32.dll")>
    Private Function SetProcessDPIAware() As Boolean
    End Function

    <STAThread>
    Public Sub Main(args As String())
        Try
            SetProcessDPIAware()
        Catch
            ' Sharp text on high-DPI screens is a nicety, not a requirement.
        End Try
        Application.EnableVisualStyles()
        Application.SetCompatibleTextRenderingDefault(False)

        ' /selftest: a freshly downloaded version proves it can run here before it replaces the installed one.
        ' Exit code 0 = fine. Nothing is shown and nothing is changed.
        If args.Any(Function(a) String.Equals(a, "/selftest", StringComparison.OrdinalIgnoreCase)) Then
            Try
                IO.Directory.CreateDirectory(AppPaths.DataDir)
                Using probe As New Store(AppPaths.DatabasePath)
                    probe.LoadSettings()
                End Using
                Environment.ExitCode = 0
            Catch ex As Exception
                ' Leave the reason where the running copy can pick it up.
                Try
                    IO.File.WriteAllText(AppPaths.SelfTestErrorPath, ex.GetType().Name & ": " & ex.Message)
                Catch
                End Try
                Environment.ExitCode = 3
            End Try
            Return
        End If

        ' /seed: the copy in Program Files, at sign-in. Sets PrintBill up for this person if they do not have it, and nothing else.
        If args.Any(Function(a) String.Equals(a, PcSetupScript.SeedSwitch, StringComparison.OrdinalIgnoreCase)) Then
            Try
                Installer.SeedForThisUser()
            Catch
                ' Never a message at sign-in.
            End Try
            Return
        End If

        ' /install: unattended setup. What happened is written to install-log.txt; the exit code says whether it worked.
        If SetupOptions.IsRequested(args) Then
            Environment.ExitCode = Installer.RunUnattended(args)
            Return
        End If

        Dim openCheck As Boolean = args.Any(Function(a) String.Equals(a, "/check", StringComparison.OrdinalIgnoreCase))
        ' /updated: started by the version that is being replaced. /updated-clean: the fresh start that follows (see below).
        Dim handedOver As Boolean = args.Any(Function(a) String.Equals(a, Updater.HandOverSwitch, StringComparison.OrdinalIgnoreCase))
        Dim afterUpdate As Boolean = handedOver OrElse args.Any(Function(a) String.Equals(a, Updater.CleanStartSwitch, StringComparison.OrdinalIgnoreCase))
        Dim quietStart As Boolean = afterUpdate OrElse args.Any(Function(a) String.Equals(a, "/startup", StringComparison.OrdinalIgnoreCase))

        ' /stop: tell the running copy to shut down, and never start a new one.
        If args.Any(Function(a) String.Equals(a, "/stop", StringComparison.OrdinalIgnoreCase)) Then
            InstanceSignal.Send(InstanceSignal.CommandStop, 5000)
            Return
        End If

        ' Already running? Hand over to that copy: it opens the Print Log.
        ' (After an update the previous version is still closing; that is waited for below instead.)
        Dim hello As String = If(openCheck, InstanceSignal.CommandCheck, If(quietStart, "", InstanceSignal.CommandShowLog))
        If Not afterUpdate AndAlso InstanceSignal.Send(hello) Then Return

        Dim createdNew As Boolean
        Dim instanceLock As Mutex = InstanceSignal.TakeLock(createdNew)
        If afterUpdate Then
            ' Give the previous version up to half a minute to finish closing.
            Dim waited As Stopwatch = Stopwatch.StartNew()
            Do While Not createdNew AndAlso waited.ElapsedMilliseconds < 30000
                If instanceLock IsNot Nothing Then instanceLock.Dispose()
                Thread.Sleep(300)
                instanceLock = InstanceSignal.TakeLock(createdNew)
            Loop
        End If
        If handedOver AndAlso createdNew Then
            ' This copy was started by the version it replaces, and Windows gave it everything that version had
            ' open, including the socket listening for print jobs. While this copy lives, that port therefore
            ' counts as in use, and PrintBill could not receive a single job until it was restarted (seen in
            ' the office on 2026-12-11, after every update). So this copy only waits for the old one to close,
            ' starts PrintBill afresh through Windows itself, which passes nothing on, and ends.
            If instanceLock IsNot Nothing Then instanceLock.Dispose()
            instanceLock = Nothing
            If Updater.StartClean() Then Return
            ' Windows would not start it: carry on in this copy, which is better than no PrintBill at all.
            instanceLock = InstanceSignal.TakeLock(createdNew)
        End If
        Using instanceLock
            ' Another copy holds the lock but did not answer at once: it may be busy or still starting, so ask once more, patiently.
            If Not createdNew AndAlso InstanceSignal.Send(hello, 3000) Then Return
            If Not createdNew Then
                ' A quiet start (sign-in, after an update) that finds another copy has nothing to tell anybody.
                If Not quietStart Then
                    MessageBox.Show("PrintBill is already running. Look for its icon near the clock (it may be under the ^ arrow).",
                                    "PrintBill", MessageBoxButtons.OK, MessageBoxIcon.Information)
                End If
                Return
            End If

            AddHandler Application.ThreadException,
                Sub(sender As Object, e As ThreadExceptionEventArgs)
                    MessageBox.Show("PrintBill ran into a problem: " & e.Exception.Message & Environment.NewLine & Environment.NewLine &
                                    "Held print jobs are safe and will be asked about again.",
                                    "PrintBill", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                End Sub

            Dim context As TrayContext
            Try
                context = New TrayContext(Not quietStart AndAlso Not openCheck, afterUpdate, openCheck)
            Catch ex As Exception
                MessageBox.Show("PrintBill could not start: " & ex.Message, "PrintBill", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Return
            End Try
            Application.Run(context)
            context.Dispose()
        End Using
    End Sub
End Module
