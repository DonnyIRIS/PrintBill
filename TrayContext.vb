Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Windows.Forms

''' <summary>
''' The running program: tray icon, the listener that receives jobs from the Billing Printer,
''' and the queue of jobs waiting for a billing number.
''' </summary>
Public Class TrayContext
    Inherits ApplicationContext

    Private ReadOnly _store As Store
    Private ReadOnly _hold As HoldQueue
    Private ReadOnly _tray As New NotifyIcon()
    Private ReadOnly _menuWaiting As New ToolStripMenuItem()
    Private ReadOnly _uiThread As New Control()
    Private ReadOnly _waiting As New Queue(Of HeldJob)()
    Private ReadOnly _retryTimer As New Timer()
    Private _signal As InstanceSignal

    Private _settings As AppSettings
    Private _listener As PortListener
    Private _listenerProblem As String = ""
    Private _prompting As Boolean
    Private _exiting As Boolean
    Private _logForm As LogForm
    Private _settingsOpen As Boolean
    Private _currentPrompt As PromptForm
    Private _currentSettings As SettingsForm

    ''' <param name="openLog">True to open the Print Log straight away (any launch except the quiet one at sign-in).</param>
    Public Sub New(openLog As Boolean)
        Directory.CreateDirectory(AppPaths.DataDir)
        _store = New Store(AppPaths.DatabasePath)
        _settings = _store.LoadSettings()
        _hold = New HoldQueue(AppPaths.HoldDir)

        ' Forces a window handle so background threads can hand work to the UI thread.
        If _uiThread.Handle = IntPtr.Zero Then Throw New InvalidOperationException("Could not create the message window.")

        Dim menu As New ContextMenuStrip()
        _menuWaiting.Enabled = False
        menu.Items.Add(_menuWaiting)
        menu.Items.Add(New ToolStripSeparator())
        menu.Items.Add("Print &Log…", Nothing, Sub() ShowLog())
        menu.Items.Add("&Monthly Report…", Nothing, Sub()
                                                         ShowLog()
                                                         If _logForm IsNot Nothing AndAlso Not _logForm.IsDisposed Then _logForm.ShowMonthlyReport()
                                                     End Sub)
        menu.Items.Add("&Settings…", Nothing, Sub() ShowSettings())
        menu.Items.Add(New ToolStripSeparator())
        menu.Items.Add("S&top PrintBill…", Nothing, Sub() ExitRequested())
        AddHandler _menuWaiting.Click, Sub() ShowNextPrompt()

        _tray.Icon = Ui.AppIcon()
        _tray.ContextMenuStrip = menu
        _tray.Visible = True
        AddHandler _tray.MouseClick, Sub(sender As Object, e As MouseEventArgs)
                                         If e.Button = MouseButtons.Left Then ShowLog()
                                     End Sub

        ' A later launch (desktop icon, Start Menu) asks this copy to open the Print Log.
        _signal = New InstanceSignal(Sub(command)
                                         If command = InstanceSignal.CommandShowLog Then Post(Sub() ShowLog())
                                         ' PrintBill.exe /stop: shut down without asking (held jobs stay held).
                                         If command = InstanceSignal.CommandStop Then Post(Sub() ExitNow())
                                     End Sub)

        ' Jobs left from an earlier run are asked about again.
        For Each job In _hold.LoadPending()
            _waiting.Enqueue(job)
        Next

        StartListener(False)
        UpdateTray()

        ' If the port was busy, keep trying quietly until it frees up.
        _retryTimer.Interval = 10000
        AddHandler _retryTimer.Tick, Sub() RetryListener()
        _retryTimer.Start()

        If Not _settings.IsConfigured Then
            Post(Sub() ShowSettings())
        Else
            If openLog Then Post(Sub() ShowLog())
            If _waiting.Count > 0 Then Post(Sub() ShowNextPrompt())
        End If
    End Sub

    ''' <summary>Runs something on the UI thread, a moment from now.</summary>
    Private Sub Post(action As Action)
        Try
            _uiThread.BeginInvoke(action)
        Catch
            ' Shutting down.
        End Try
    End Sub

    ' -------------------------------------------------------------- listener

    Private Sub RetryListener()
        If _exiting OrElse _listener IsNot Nothing Then Return
        StartListener(True)
        If _listener IsNot Nothing Then
            Balloon("PrintBill is receiving print jobs again.", ToolTipIcon.Info)
        End If
        UpdateTray()
    End Sub

    ''' <summary>Opens the listening port. quiet = no balloon on failure (used by the automatic retry).</summary>
    Private Sub StartListener(quiet As Boolean)
        StopListener()
        _listenerProblem = ""
        Dim queueName As String = _settings.BillingQueueName
        Dim l As New PortListener(_settings.ListenPort, _hold)
        l.Probe = Function() Spooler.ProbeJob(queueName)
        AddHandler l.JobReceived, Sub(job) Post(Sub() OnJobReceived(job))
        AddHandler l.ReceiveFailed, Sub(message) Post(Sub() Balloon(message, ToolTipIcon.Warning))
        Try
            l.Start()
            _listener = l
        Catch ex As Exception
            _listenerProblem = ex.Message
            If Not quiet Then
                Balloon("PrintBill cannot receive print jobs: " & ex.Message & " It will keep trying. If this continues, change the port in Settings or close the other program.", ToolTipIcon.Error)
            End If
        End Try
    End Sub

    Private Sub StopListener()
        If _listener IsNot Nothing Then
            _listener.Dispose()
            _listener = Nothing
        End If
    End Sub

    Private Function ListenerStatus() As String
        If _listener IsNot Nothing AndAlso _listener.IsRunning Then Return "listening now"
        If _listenerProblem.Length > 0 Then Return "NOT listening - port in use, retrying"
        Return "not listening"
    End Function

    ''' <summary>Writes last-job-info.txt: what the job looked like and where its page count came from.</summary>
    Private Shared Sub WriteJobInfo(job As HeldJob)
        Try
            Dim sb As New System.Text.StringBuilder()
            sb.AppendLine("PrintBill " & Ui.VersionText & " - most recent job")
            sb.AppendLine("Received:            " & job.ReceivedAt.ToString("yyyy-MM-dd HH:mm:ss"))
            sb.AppendLine("Document:            " & job.DisplayName)
            sb.AppendLine("Size:                " & job.Bytes.ToString("N0") & " bytes")
            Dim head(31) As Byte
            Dim n As Integer
            Using fs As New FileStream(job.DataPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)
                n = fs.Read(head, 0, head.Length)
            End Using
            sb.AppendLine("Starts with (hex):   " & BitConverter.ToString(head, 0, n).Replace("-", " "))
            Dim a As JobAnalysis = If(job.Analysis, New JobAnalysis())
            sb.AppendLine("Print language:      " & a.Language)
            sb.AppendLine("Pages in the data:   " & If(a.Pages > 0, a.Pages.ToString() & " (copies in job header: " & a.Copies.ToString() & ")", "could not be read"))
            sb.AppendLine("Color mode in data:  " & If(a.ColorHint.HasValue, If(a.ColorHint.Value, "color", "black and white"), "not stated"))
            sb.AppendLine("Windows reported:    " & If(job.WindowsPages > 0, job.WindowsPages.ToString() & " pages", "no page count") &
                          ", copies " & job.WindowsCopies.ToString() &
                          ", " & If(job.WindowsColor.HasValue, If(job.WindowsColor.Value, "color", "black and white"), "color setting not stated"))
            sb.AppendLine("Shown in the prompt: " & job.SuggestedPages.ToString() & " - " & job.PageSource)
            File.WriteAllText(AppPaths.LastJobInfoPath, sb.ToString())
        Catch
            ' Diagnostics only.
        End Try
    End Sub

    Private Sub OnJobReceived(job As HeldJob)
        WriteJobInfo(job)
        If _settings.KeepSample Then
            Try
                File.Copy(job.DataPath, AppPaths.SamplePath, True)
            Catch
            End Try
        End If
        _waiting.Enqueue(job)
        UpdateTray()
        ShowNextPrompt()
    End Sub

    ' --------------------------------------------------------------- prompts

    Private Sub ShowNextPrompt()
        If _prompting OrElse _exiting OrElse _waiting.Count = 0 Then Return
        _prompting = True
        Dim job As HeldJob = _waiting.Peek()
        Dim keepHeld As Boolean = False
        Try
            If Not File.Exists(job.DataPath) Then
                ' The held data has gone (deleted by hand?); nothing to print.
                _hold.Remove(job)
            Else
                Dim recent As List(Of String)
                Dim clientNames As Dictionary(Of String, String)
                Try
                    recent = _store.RecentBillingNumbers(25)
                    clientNames = _store.GetClientNames()
                Catch
                    recent = New List(Of String)()
                    clientNames = Store.NewNameMap()
                End Try

                Using prompt As New PromptForm(job, _settings, recent, clientNames, _waiting.Count - 1, AddressOf Release)
                    _currentPrompt = prompt
                    Dim result As DialogResult = prompt.ShowDialog()
                    _currentPrompt = Nothing
                    If result = DialogResult.OK Then
                        LogJob(job, prompt.BillingNumber, prompt.Pages, prompt.IsColor)
                        _hold.Remove(job)
                    ElseIf prompt.Discarded Then
                        _hold.Remove(job)
                    Else
                        ' Closed because PrintBill is shutting down: the job stays held for next time.
                        keepHeld = True
                    End If
                End Using
            End If
        Catch ex As Exception
            keepHeld = True
            Ui.Warn(Nothing, "Something went wrong while handling a print job: " & ex.Message & Environment.NewLine & Environment.NewLine &
                    "The job is still held and will be asked about again when PrintBill restarts.")
        Finally
            ' Whatever happened, do not loop on the same job in this session.
            If _waiting.Count > 0 Then _waiting.Dequeue()
            _prompting = False
            _currentPrompt = Nothing
        End Try

        If _exiting Then
            ' A stop was requested while this prompt was open: finish shutting down now.
            ExitNow()
            Return
        End If
        UpdateTray()
        Post(Sub() ShowNextPrompt())
    End Sub

    ''' <summary>Sends a held job to the real printer. Runs on a background thread; throws on failure.</summary>
    Private Sub Release(job As HeldJob, progress As Action(Of Long, Long))
        Dim s As AppSettings = _settings
        If Not s.IsConfigured Then
            Throw New IOException("PrintBill has not been told which printer to release to yet. Open Settings from the PrintBill icon near the clock and choose it.")
        End If
        If s.TargetMode = AppSettings.ModePrinter Then
            Spooler.SendRaw(s.TargetPrinter, job.DataPath, job.DisplayName, progress)
        Else
            Forwarder.SendToIp(s.TargetHost, s.TargetPort, job.DataPath, progress)
        End If
    End Sub

    Private Sub LogJob(job As HeldJob, billingNumber As String, pages As Integer, isColor As Boolean)
        Dim price As Decimal = _settings.PriceFor(isColor)
        Dim record As New JobRecord() With {
            .PrintedAt = DateTime.Now,
            .UserName = If(String.IsNullOrWhiteSpace(job.Owner), Environment.UserName, job.Owner),
            .Computer = Environment.MachineName,
            .Printer = _settings.TargetDescription,
            .Document = job.DisplayName,
            .BillingNumber = billingNumber,
            .Pages = pages,
            .IsColor = isColor,
            .PricePerPage = price,
            .Total = Pricing.Total(pages, price)}
        Try
            _store.AddJob(record)
        Catch ex As Exception
            Ui.Warn(Nothing, "The document was printed, but it could not be written to the print log:" & Environment.NewLine & ex.Message & Environment.NewLine & Environment.NewLine &
                    "Please note it down: billing number " & billingNumber & ", " & pages.ToString() & If(isColor, " color", " B&W") & " pages, " & Ui.Money(record.Total) & ".")
        End Try
        If _logForm IsNot Nothing AndAlso Not _logForm.IsDisposed Then _logForm.Reload()
    End Sub

    ' --------------------------------------------------------------- windows

    Private Sub ShowLog()
        If _logForm Is Nothing OrElse _logForm.IsDisposed Then
            _logForm = New LogForm(_store, Function() _settings, Sub() ShowSettings(), Sub() ExitRequested())
            _logForm.Show()
        Else
            If _logForm.WindowState = FormWindowState.Minimized Then _logForm.WindowState = FormWindowState.Normal
            _logForm.Reload()
        End If
        ' Bring it in front of whatever the user was looking at.
        _logForm.TopMost = True
        _logForm.TopMost = False
        _logForm.Activate()
    End Sub

    Private Sub ShowSettings()
        If _settingsOpen Then Return
        _settingsOpen = True
        Try
            Using f As New SettingsForm(_settings, ListenerStatus())
                _currentSettings = f
                Dim result As DialogResult = f.ShowDialog()
                _currentSettings = Nothing
                If _exiting Then
                    ExitNow()
                    Return
                End If
                If f.UninstallRequested Then
                    Installer.Uninstall()
                    ExitNow()
                    Return
                End If
                If result <> DialogResult.OK OrElse f.Result Is Nothing Then Return

                Dim restart As Boolean = f.Result.ListenPort <> _settings.ListenPort OrElse
                    f.Result.BillingQueueName <> _settings.BillingQueueName OrElse _listener Is Nothing
                _settings = f.Result
                Try
                    _store.SaveSettings(_settings)
                Catch ex As Exception
                    Ui.Warn(Nothing, "The settings could not be saved: " & ex.Message)
                End Try
                If restart Then StartListener(False)
                UpdateTray()
            End Using
        Finally
            _settingsOpen = False
            _currentSettings = Nothing
        End Try
        If Not _exiting AndAlso _waiting.Count > 0 Then Post(Sub() ShowNextPrompt())
    End Sub

    Private Sub UpdateTray()
        Dim n As Integer = _waiting.Count
        _menuWaiting.Text = If(n = 0, "No jobs waiting", n.ToString() & If(n = 1, " job waiting - click to answer", " jobs waiting - click to answer"))
        _menuWaiting.Enabled = n > 0 AndAlso Not _prompting
        Dim text As String
        If _listenerProblem.Length > 0 Then
            text = "PrintBill - NOT receiving jobs (port " & _settings.ListenPort.ToString() & " in use)"
        ElseIf n > 0 Then
            text = "PrintBill - " & n.ToString() & If(n = 1, " job waiting", " jobs waiting")
        Else
            text = "PrintBill - ready"
        End If
        ' Windows limits tray tooltips to 63 characters.
        _tray.Text = If(text.Length > 63, text.Substring(0, 63), text)
    End Sub

    Private Sub Balloon(text As String, icon As ToolTipIcon)
        Try
            _tray.ShowBalloonTip(8000, "PrintBill", text, icon)
        Catch
        End Try
    End Sub

    ' ------------------------------------------------------------------ exit

    Private Sub ExitRequested()
        If _prompting Then
            Ui.Info(Nothing, "Answer or cancel the print job that is waiting for a billing number first.")
            Return
        End If
        Dim message As String = "Stop PrintBill?" & Environment.NewLine & Environment.NewLine &
            "While it is stopped, anything sent to """ & _settings.BillingQueueName & """ waits in the Windows print queue and prints only after PrintBill is started again."
        If _waiting.Count > 0 Then
            message &= Environment.NewLine & Environment.NewLine & _waiting.Count.ToString() &
                If(_waiting.Count = 1, " held job", " held jobs") & " will be asked about again next time."
        End If
        message &= Environment.NewLine & Environment.NewLine & "To start it again, use the PrintBill Log icon. It also starts at the next sign-in if that is turned on in Settings."
        If Not Ui.Confirm(Nothing, message) Then Return
        ExitNow()
    End Sub

    ''' <summary>
    ''' Stops PrintBill. Open windows are closed first; a prompt that is closed this way leaves
    ''' its job held for next time. If a job is being sent to the printer right now, the stop
    ''' completes as soon as that send finishes.
    ''' </summary>
    Private Sub ExitNow()
        _exiting = True
        _retryTimer.Stop()
        StopListener()
        If _signal IsNot Nothing Then
            ' Stop answering later launches, so a restart does not talk to this closing copy.
            _signal.Dispose()
            _signal = Nothing
        End If

        ' Windows shown as dialogs have to return before the program can end; each one
        ' calls ExitNow again on its way out.
        Dim prompt As PromptForm = _currentPrompt
        If prompt IsNot Nothing Then
            prompt.CloseForShutdown()
            Return
        End If
        Dim settingsWindow As SettingsForm = _currentSettings
        If settingsWindow IsNot Nothing Then
            settingsWindow.Close()
            Return
        End If

        If _logForm IsNot Nothing AndAlso Not _logForm.IsDisposed Then _logForm.Close()
        _tray.Visible = False
        ExitThread()
    End Sub

    Protected Overrides Sub Dispose(disposing As Boolean)
        If disposing Then
            StopListener()
            _retryTimer.Dispose()
            If _signal IsNot Nothing Then _signal.Dispose()
            _tray.Dispose()
            _uiThread.Dispose()
            _store.Dispose()
        End If
        MyBase.Dispose(disposing)
    End Sub
End Class
