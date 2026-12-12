Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Linq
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
    ''' <summary>When this copy started trying to listen, and whether it has told the person that it cannot.</summary>
    Private _listenerSince As DateTime = DateTime.Now
    Private _listenerTold As Boolean
    Private _prompting As Boolean
    Private _exiting As Boolean
    Private _logForm As LogForm
    Private _settingsOpen As Boolean
    Private _currentPrompt As PromptForm
    Private _currentSettings As SettingsForm
    Private _currentFirstRun As FirstRunForm
    ''' <summary>True once the "which printer?" question has been shown in this session (it is not repeated for every job).</summary>
    Private _firstRunOffered As Boolean

    ' Printing check and stuck jobs
    Private ReadOnly _watchTimer As New Timer()
    Private ReadOnly _stuck As New PrintHealth.StuckTracker() With {.AfterSeconds = 60}
    ''' <summary>True while a background thread is reading the print queues.</summary>
    Private _watchBusy As Boolean
    Private _healthForm As HealthForm
    Private _lastJobReceived As DateTime?
    Private _lastReceiveProblem As String = ""
    ''' <summary>Windows' number for the job just sent through a Windows printer; 0 when the last send was straight to an address.</summary>
    Private _lastSentJobId As Integer
    ''' <summary>The jobs PrintBill itself sent through a Windows printer, with the print log record each was billed on.</summary>
    Private _sent As New SentJobList()
    ''' <summary>Stuck jobs the person has been told about, and Billing Printer jobs Windows was told to send again (with when).</summary>
    Private ReadOnly _told As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
    Private ReadOnly _clearTried As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
    Private ReadOnly _nudged As New Dictionary(Of String, DateTime)(StringComparer.OrdinalIgnoreCase)
    Private Const WatchEveryMs As Integer = 20000

    ' Office billing: everyone's print log, through the office's private repository
    Private ReadOnly _officeTimer As New Timer()
    ''' <summary>This PC's office key; Nothing when it does not take part.</summary>
    Private _officeKey As OfficeKey
    ''' <summary>True while a background thread is sending and receiving.</summary>
    Private _officeBusy As Boolean
    Private _officeLast As OfficeSyncResult
    ''' <summary>What to call when the round that is running (or about to) has finished.</summary>
    Private ReadOnly _officeAfter As New List(Of Action)()
    ''' <summary>The access problem the person was last told about, so the same one is not announced every 15 minutes.</summary>
    Private _officeTold As String = ""
    Private _officeForm As OfficeForm
    Private Const OfficeFirstMs As Integer = 60 * 1000
    Private Const OfficeEveryMs As Integer = 15 * 60 * 1000
    ''' <summary>The shared settings file's write time when this copy last read it.</summary>
    Private _pcSettingsSeen As DateTime

    ' Self-update
    Private ReadOnly _updateTimer As New Timer()
    ''' <summary>True while a check or download is running on a background thread.</summary>
    Private _updateBusy As Boolean
    ''' <summary>A downloaded, verified new version waiting for a quiet moment; Nothing when there is none.</summary>
    Private _stagedVersion As Version
    ''' <summary>True when that version says "I am up" once it runs, so this copy can watch it start (see UpdateSupervisor).</summary>
    Private _stagedConfirms As Boolean
    ''' <summary>Says "I am up" a few seconds after this copy has started.</summary>
    Private ReadOnly _startedTimer As New Timer()
    ''' <summary>True once what the last update left behind has been looked for a second time.</summary>
    Private _tidiedAfterUpdate As Boolean

    ''' <summary>
    ''' Set when this copy has just put a newer version in its place and is closing: the version whose start
    ''' it should watch after it has closed. Nothing when there is nothing to watch.
    ''' </summary>
    Public Property SuperviseVersion As Version
    ''' <summary>What the last check found, for the Settings window.</summary>
    Private _updateStatus As String = ""
    ''' <summary>True from the moment somebody asks for an update until it has been reported or installed.</summary>
    Private _manualUpdate As Boolean
    ''' <summary>The last thing written to the activity record about updates, and when (the same line is not repeated every few minutes).</summary>
    Private _updateNoted As String = ""
    Private _updateNotedAt As DateTime = DateTime.MinValue
    Private ReadOnly _updateNoteGate As New Object()
    ''' <summary>A version that failed its start-up test on this PC, when, and why: it is not downloaded again every few minutes.</summary>
    Private _refusedVersion As Version
    Private _refusedAt As DateTime = DateTime.MinValue
    Private _refusedWhy As String = ""
    Private Const RefusedRetryMinutes As Integer = 60
    Private Const FirstUpdateCheckMs As Integer = 45 * 1000
    Private Const UpdateCheckEveryMs As Integer = 5 * 60 * 1000
    Private Const UpdateRetryIdleMs As Integer = 60 * 1000

    ''' <param name="openLog">True to open the Print Log straight away (any launch except the quiet one at sign-in).</param>
    ''' <param name="justUpdated">True when this copy was started by the self-update, in place of the previous version.</param>
    ''' <param name="openCheck">True to open Check Printing straight away (PrintBill.exe /check).</param>
    ''' <param name="notice">Something the person should be told once PrintBill is up ("" for nothing).</param>
    Public Sub New(openLog As Boolean, Optional justUpdated As Boolean = False, Optional openCheck As Boolean = False, Optional notice As String = "")
        Directory.CreateDirectory(AppPaths.DataDir)
        ' A print log that can no longer be read must not keep PrintBill (and with it all printing) from starting:
        ' the damaged file is kept under another name and a new log is begun.
        Dim setAside As String = ""
        _store = Store.OpenOrSetAside(AppPaths.DatabasePath, setAside)
        If setAside.Length > 0 Then ActivityLog.Add("The print log could not be read (damaged). It was kept as " & setAside & " and a new print log was started.")
        _settings = SettingsIo.Load(_store)
        ' A PC set up before settings were shared: let the other people who use it have this working setup.
        SettingsIo.SharePcSettingsIfMissing(_settings)
        _pcSettingsSeen = PcSettingsStamp()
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
        menu.Items.Add("&Office Billing…", Nothing, Sub() ShowOffice())
        menu.Items.Add("&Settings…", Nothing, Sub() ShowSettings())
        menu.Items.Add("&Check Printing…", Nothing, Sub() ShowHealth())
        menu.Items.Add("&Update Now", Nothing, Sub() UpdateNow())
        menu.Items.Add(New ToolStripSeparator())
        menu.Items.Add("S&top PrintBill…", Nothing, Sub() ExitRequested())
        AddHandler _menuWaiting.Click, Sub() ShowNextPrompt()

        _tray.Icon = Ui.AppIcon()
        _tray.ContextMenuStrip = menu
        _tray.Visible = True
        ' A problem in one of the windows is said in a note near the clock (see CrashGuard).
        CrashGuard.Tell = Sub(text As String) Balloon(text, ToolTipIcon.Warning)
        AddHandler _tray.MouseClick, Sub(sender As Object, e As MouseEventArgs)
                                         If e.Button = MouseButtons.Left Then ShowLog()
                                     End Sub

        ' A later launch (desktop icon, Start Menu) asks this copy to open the Print Log.
        _signal = New InstanceSignal(Sub(command)
                                         If command = InstanceSignal.CommandShowLog Then Post(Sub() ShowLog())
                                         If command = InstanceSignal.CommandCheck Then Post(Sub() ShowHealth())
                                         ' PrintBill.exe /stop: shut down without asking (held jobs stay held).
                                         If command = InstanceSignal.CommandStop Then Post(Sub() ExitNow())
                                         ' For the automatic checks only (the variable is set by the check, never on an office PC):
                                         ' fail the way an unexpected fault outside the windows would, to prove PrintBill comes back.
                                         If command = "test-fault" AndAlso TestHooks.Enabled Then
                                             Dim faulty As New Threading.Thread(Sub() Throw New InvalidOperationException("A fault made on purpose by the automatic checks."))
                                             faulty.IsBackground = True
                                             faulty.Start()
                                         End If
                                         If command = "test-screen-fault" AndAlso TestHooks.Enabled Then
                                             Post(Sub() Throw New InvalidOperationException("A screen fault made on purpose by the automatic checks."))
                                         End If
                                         ' Clears away what is no longer in use and writes down how much memory is still held,
                                         ' so that the checks can tell what is really kept from what is merely not yet cleared.
                                         If command = "test-gc" AndAlso TestHooks.Enabled Then
                                             Post(Sub()
                                                      GC.Collect()
                                                      GC.WaitForPendingFinalizers()
                                                      GC.Collect()
                                                      ActivityLog.Add("Check: memory in use after a clean-up: " & (GC.GetTotalMemory(False) \ 1024).ToString() & " KB.")
                                                  End Sub)
                                         End If
                                         ' Treats the file waiting as PrintBill.new.exe as a downloaded update: start-up test, swap, hand-over.
                                         If command = "test-apply" AndAlso TestHooks.Enabled Then Post(Sub() ApplyWaitingFileForChecks())
                                     End Sub)

        ' Jobs left from an earlier run are asked about again.
        For Each job In _hold.LoadPending()
            _waiting.Enqueue(job)
        Next

        ' The port can still be held for a moment by the copy this one replaces (after an update, or a restart):
        ' that is tried again every 2 seconds, and only said out loud if it has not cleared after 20 seconds.
        StartListener(True)
        _listenerSince = DateTime.Now
        UpdateTray()

        Try
            If File.Exists(AppPaths.SentJobsPath) Then _sent = SentJobList.Parse(File.ReadAllText(AppPaths.SentJobsPath), DateTime.Now)
        Catch
            ' Without the list PrintBill simply does not remove jobs from the real printer's queue by itself.
        End Try
        ActivityLog.Add("PrintBill " & Updater.CurrentVersion.ToString(3) & " started for " & Environment.UserName & ". " &
                        If(_listener IsNot Nothing, "Receiving on port " & _settings.ListenPort.ToString(), "Not receiving yet: " & _listenerProblem.TrimEnd("."c)) & ". Prints on: " &
                        If(_settings.IsConfigured, _settings.TargetDescription, "(no printer chosen)") & ".")
        _watchTimer.Interval = WatchEveryMs
        AddHandler _watchTimer.Tick, Sub() OnWatchTimer()
        _watchTimer.Start()

        Try
            _officeKey = OfficeKeyStore.Load(_store)
        Catch
            _officeKey = Nothing
        End Try
        If _officeKey IsNot Nothing Then ActivityLog.Add("Office billing is on (repository " & _officeKey.Repo & ").")
        _officeTimer.Interval = OfficeFirstMs
        AddHandler _officeTimer.Tick, Sub()
                                          _officeTimer.Interval = OfficeEveryMs
                                          ' Another person on this PC may have joined or left since this copy started.
                                          If Not _officeBusy Then
                                              Try
                                                  _officeKey = OfficeKeyStore.Load(_store)
                                              Catch
                                              End Try
                                          End If
                                          RunOffice(Nothing)
                                      End Sub
        _officeTimer.Start()

        ' If the port was busy, keep trying quietly until it frees up.
        _retryTimer.Interval = If(_listener Is Nothing, 2000, 10000)
        AddHandler _retryTimer.Tick, Sub() RetryListener()
        _retryTimer.Start()

        ' Self-update: tidy up after the last one, then look for a new version shortly after starting.
        If Installer.IsRunningInstalledCopy Then Updater.CleanUp()
        If justUpdated Then Balloon("PrintBill was updated to version " & Updater.CurrentVersion.ToString(3) & ".", ToolTipIcon.Info)
        If setAside.Length > 0 Then
            Balloon("The print log on this PC was damaged and could not be read. It was kept as " & Path.GetFileName(setAside) &
                    " and a new print log was started. Earlier jobs are not shown; tell whoever looks after PrintBill.", ToolTipIcon.Warning)
        End If
        If Not String.IsNullOrEmpty(notice) Then Balloon(notice, ToolTipIcon.Warning)
        ' "I am up": the version this one replaced (if any) is waiting to hear it, and puts itself back otherwise.
        _startedTimer.Interval = UpdateSupervisor.ConfirmAfterMs
        AddHandler _startedTimer.Tick, Sub()
                                           _startedTimer.Stop()
                                           If Not _exiting Then UpdateSupervisor.ConfirmStarted()
                                       End Sub
        _startedTimer.Start()
        _updateTimer.Interval = FirstUpdateCheckMs
        AddHandler _updateTimer.Tick, Sub() OnUpdateTimer()
        _updateTimer.Start()

        If Not _settings.IsConfigured Then
            Post(Sub() ShowFirstRun())
        Else
            If openLog Then Post(Sub() ShowLog())
            If _waiting.Count > 0 Then Post(Sub() ShowNextPrompt())
        End If
        If openCheck Then Post(Sub() ShowHealth())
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
            _retryTimer.Interval = 10000
            ActivityLog.Add("Receiving print jobs on port " & _settings.ListenPort.ToString() & " (it was busy for " & CInt((DateTime.Now - _listenerSince).TotalSeconds).ToString() & " seconds).")
            ' Only worth a message on screen when the trouble was announced in the first place.
            If _listenerTold Then Balloon("PrintBill is receiving print jobs again.", ToolTipIcon.Info)
            _listenerTold = False
        ElseIf Not _listenerTold AndAlso (DateTime.Now - _listenerSince).TotalSeconds >= 20 Then
            _listenerTold = True
            _retryTimer.Interval = 10000
            TellCannotReceive()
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
        AddHandler l.ReceiveFailed, Sub(message) Post(Sub()
                                                          _lastReceiveProblem = message & " (" & DateTime.Now.ToString("h:mm tt") & ")"
                                                          ActivityLog.Add("Receive failed: " & message)
                                                          Balloon(message, ToolTipIcon.Warning)
                                                      End Sub)
        ' The listening socket itself gave out: start a fresh one (the retry timer keeps at it if that fails too).
        AddHandler l.Faulted, Sub(message) Post(Sub()
                                                    If _exiting OrElse _listener IsNot l Then Return
                                                    ActivityLog.Add("Receiving stopped: " & message & " Starting it again.")
                                                    StartListener(True)
                                                    _listenerSince = DateTime.Now
                                                    _retryTimer.Interval = 2000
                                                    If _listener IsNot Nothing Then ActivityLog.Add("Receiving print jobs again on port " & _settings.ListenPort.ToString() & ".")
                                                    UpdateTray()
                                                End Sub)
        Try
            l.Start()
            _listener = l
        Catch ex As Exception
            _listenerProblem = ex.Message
            If Not quiet Then
                _listenerTold = True
                TellCannotReceive()
            End If
        End Try
    End Sub

    ''' <summary>
    ''' Says on screen and in the activity record that print jobs cannot be received, and who has the port:
    ''' another person signed in to this PC is something else than "another program".
    ''' </summary>
    Private Sub TellCannotReceive()
        Dim holder As String() = PrintHealth.DescribePortHolder(_settings.ListenPort, PortOwner.Find(_settings.ListenPort))
        If holder(0).Length > 0 Then
            ActivityLog.Add("Cannot receive print jobs: " & holder(0))
            Balloon("PrintBill cannot receive print jobs. " & holder(0) & " " & holder(1), ToolTipIcon.Error)
        Else
            ActivityLog.Add("Cannot receive print jobs: " & _listenerProblem)
            Balloon("PrintBill cannot receive print jobs: " & _listenerProblem & " It will keep trying. If this continues, change the port in Settings or close the other program.", ToolTipIcon.Error)
        End If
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
        _lastJobReceived = DateTime.Now
        ActivityLog.Add("Received: """ & job.DisplayName & """, " & job.Bytes.ToString("N0") & " bytes" & If(String.IsNullOrWhiteSpace(job.Owner), "", ", printed by " & job.Owner) & ".")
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

    ''' <summary>When the PC's shared settings file was last written; DateTime.MinValue when there is none.</summary>
    Private Shared Function PcSettingsStamp() As DateTime
        Try
            If File.Exists(SettingsIo.PcSettingsPath) Then Return File.GetLastWriteTimeUtc(SettingsIo.PcSettingsPath)
        Catch
        End Try
        Return DateTime.MinValue
    End Function

    ''' <summary>
    ''' Picks up the PC's settings when somebody else who uses this PC has changed them (a new printer, new prices)
    ''' since this copy last looked.
    ''' </summary>
    Private Sub RefreshSettingsFromPc()
        Dim stamp As DateTime = PcSettingsStamp()
        If stamp = _pcSettingsSeen Then Return
        _pcSettingsSeen = stamp
        Try
            Dim fresh As AppSettings = SettingsIo.Load(_store)
            Dim restart As Boolean = fresh.ListenPort <> _settings.ListenPort OrElse fresh.BillingQueueName <> _settings.BillingQueueName
            _settings = fresh
            If restart Then StartListener(True)
        Catch
            ' The settings in use stay as they are.
        End Try
    End Sub

    Private Sub ShowNextPrompt()
        If _prompting OrElse _exiting OrElse _waiting.Count = 0 Then Return
        ' The question "which printer?" comes before any question about a job; its answer is needed to print one.
        If _currentFirstRun IsNot Nothing Then Return
        RefreshSettingsFromPc()
        If Not _settings.IsConfigured AndAlso Not _firstRunOffered Then
            Post(Sub() ShowFirstRun())
            Return
        End If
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
                        ActivityLog.Add("Cancelled at the prompt: """ & job.DisplayName & """ (not printed, nothing logged).")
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
        Try
            If s.TargetMode = AppSettings.ModePrinter Then
                _lastSentJobId = Spooler.SendRawJob(s.TargetPrinter, job.DataPath, job.DisplayName, progress)
            Else
                _lastSentJobId = 0
                Forwarder.SendToIp(s.TargetHost, s.TargetPort, job.DataPath, progress)
            End If
            ActivityLog.Add("Sent to the printer: """ & job.DisplayName & """ -> " & s.TargetDescription & ".")
        Catch ex As IOException
            ' Ask the printer itself why, so the person is told "out of paper" and not just "could not send".
            Dim why As String = ""
            If s.TargetMode = AppSettings.ModeIp Then
                Try
                    why = PrinterProbe.ReasonSentence(PrinterProbe.Ask(s.TargetHost, s.TargetPort, 2500, 1200))
                Catch
                End Try
            End If
            ActivityLog.Add("Send FAILED: """ & job.DisplayName & """ -> " & s.TargetDescription & ": " & ex.Message & If(why.Length > 0, " " & why, ""))
            If why.Length = 0 Then Throw
            Throw New IOException(ex.Message & " " & why, ex)
        End Try
    End Sub

    ' ------------------------------------------------- printing check, stuck jobs

    ''' <summary>Gathers the facts for the printing check. Runs on a background thread.</summary>
    Private Function GatherHealth() As HealthFacts
        Dim l As PortListener = _listener
        Return HealthCheck.Gather(_settings, l IsNot Nothing AndAlso l.IsRunning, _listenerProblem, _lastJobReceived, _lastReceiveProblem)
    End Function

    Private Sub ShowHealth()
        If _exiting Then Return
        If _healthForm Is Nothing OrElse _healthForm.IsDisposed Then
            _healthForm = New HealthForm(AddressOf GatherHealth, AddressOf ClearStuckNow)
            _healthForm.Show()
        Else
            _healthForm.StartCheck()
        End If
        _healthForm.TopMost = True
        _healthForm.TopMost = False
        _healthForm.Activate()
    End Sub

    ''' <summary>The print queues PrintBill looks after: the Billing Printer, and the real printer's when jobs go through its Windows entry.</summary>
    Private Shared Function WatchedQueues(s As AppSettings) As List(Of QueueState)
        Dim queues As New List(Of QueueState)()
        queues.Add(Spooler.GetQueue(s.BillingQueueName))
        If s.IsConfigured AndAlso s.TargetMode = AppSettings.ModePrinter Then queues.Add(Spooler.GetQueue(s.TargetPrinter))
        Return queues
    End Function

    Private Sub OnWatchTimer()
        If _exiting OrElse _watchBusy Then Return
        _watchBusy = True
        Dim s As AppSettings = _settings
        ' A printer on another computer can take seconds to answer; never on the UI thread.
        Threading.ThreadPool.QueueUserWorkItem(
            Sub(state As Object)
                Dim queues As List(Of QueueState)
                Try
                    queues = WatchedQueues(s)
                Catch
                    queues = New List(Of QueueState)()
                End Try
                Post(Sub() OnQueuesLooked(queues, s))
            End Sub)
    End Sub

    ''' <summary>
    ''' Decides what to do about jobs that have been in trouble for a while: Windows is first told to send a
    ''' Billing Printer job again, the person is told once what is stuck and why, and a job stuck for longer
    ''' than the setting allows is removed.
    ''' </summary>
    Private Sub OnQueuesLooked(queues As List(Of QueueState), s As AppSettings)
        _watchBusy = False
        If _exiting Then Return
        Dim now As DateTime = DateTime.Now
        Dim receiving As Boolean = _listener IsNot Nothing AndAlso _listener.IsRunning
        Dim tell As New List(Of StuckJob)()
        Dim overdue As New List(Of StuckJob)()
        Dim current As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        Dim present As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        For Each queue In queues
            Dim isBilling As Boolean = String.Equals(queue.Name, s.BillingQueueName, StringComparison.OrdinalIgnoreCase)
            For Each job In queue.Jobs
                present.Add(SentKey(queue.Name, job.JobId))
            Next
            For Each stuckJob In _stuck.Observe(queue, now)
                Dim key As String = SentKey(stuckJob.Queue, stuckJob.Job.JobId)
                current.Add(key)
                If isBilling AndAlso receiving AndAlso Not _nudged.ContainsKey(key) Then
                    ' PrintBill is listening, so the first thing to try is having Windows send it again.
                    Dim problem As String = ""
                    Dim restarted As Boolean = Spooler.RestartJob(stuckJob.Queue, stuckJob.Job.JobId, problem)
                    _nudged(key) = now
                    ActivityLog.Add("Stuck in """ & stuckJob.Queue & """: """ & stuckJob.Job.Document & """ (" & String.Join("; ", stuckJob.Reasons) & "). " &
                                    If(restarted, "Windows was told to send it again.", "Windows would not send it again: " & problem & "."))
                    If restarted Then Continue For
                End If
                If isBilling AndAlso receiving AndAlso _nudged.ContainsKey(key) AndAlso (now - _nudged(key)).TotalSeconds < 45 Then Continue For
                If _told.Add(key) Then tell.Add(stuckJob)
                ' Everything in the Billing Printer's queue is on its way to PrintBill. In the real printer's queue only
                ' the jobs PrintBill sent are its own to remove; one somebody printed straight to that printer is left alone.
                Dim own As Boolean = isBilling OrElse _sent.Find(stuckJob.Queue, stuckJob.Job.JobId, stuckJob.Job.Document) IsNot Nothing
                ' Removal is tried once per job: one that Windows will not let go (it belongs to somebody else) is not tried again every few seconds.
                If own AndAlso s.StuckClearMinutes > 0 AndAlso (now - stuckJob.Since).TotalMinutes >= s.StuckClearMinutes AndAlso _clearTried.Add(key) Then overdue.Add(stuckJob)
            Next
        Next
        _told.RemoveWhere(Function(k) Not current.Contains(k))
        _clearTried.RemoveWhere(Function(k) Not current.Contains(k))
        ' "Send it again" is tried once for as long as the job is in the queue, even if it looked fine for a moment in between.
        For Each gone In _nudged.Keys.Where(Function(k) Not present.Contains(k)).ToList()
            _nudged.Remove(gone)
        Next

        For Each stuckJob In tell
            If Not _nudged.ContainsKey(SentKey(stuckJob.Queue, stuckJob.Job.JobId)) Then
                ActivityLog.Add("Stuck in """ & stuckJob.Queue & """: """ & stuckJob.Job.Document & """ (" & String.Join("; ", stuckJob.Reasons) & ").")
            End If
        Next
        If overdue.Count > 0 Then
            Dim done As String = RemoveJobs(overdue, "it was stuck for " & PrintHealth.CountOf(s.StuckClearMinutes, "minute"))
            Balloon(done, ToolTipIcon.Warning)
        End If
        Dim fresh As List(Of StuckJob) = tell.Where(Function(x) Not overdue.Contains(x)).ToList()
        If fresh.Count > 0 Then
            Dim first As StuckJob = fresh(0)
            Dim name As String = If(String.IsNullOrWhiteSpace(first.Job.Document), "A document", """" & first.Job.Document & """")
            Balloon(name & If(fresh.Count > 1, " and " & PrintHealth.CountOf(fresh.Count - 1, "other"), "") & " did not print: " & first.Reasons(0) & ". " &
                    "Right-click the PrintBill icon and choose Check Printing to see why and to clear it.", ToolTipIcon.Warning)
            ' Open the check by itself unless the person is in the middle of answering something.
            If Not _prompting AndAlso Not _settingsOpen Then ShowHealth()
        End If
    End Sub

    Private Sub SaveSentJobs()
        Try
            File.WriteAllText(AppPaths.SentJobsPath, _sent.ToText())
        Catch
        End Try
    End Sub

    Private Shared Function SentKey(printerName As String, jobId As Integer) As String
        Return printerName & "|" & jobId.ToString()
    End Function

    ''' <summary>Removes every job that is in trouble right now. Called from the Check Printing window; returns what was done.</summary>
    Private Function ClearStuckNow() As String
        Dim stuckJobs As New List(Of StuckJob)()
        For Each queue In WatchedQueues(_settings)
            For Each job In PrintHealth.JobsInTrouble(queue)
                stuckJobs.Add(New StuckJob() With {.Queue = queue.Name, .Job = job, .Since = DateTime.Now})
            Next
        Next
        If stuckJobs.Count = 0 Then Return "There is nothing stuck any more."
        Return RemoveJobs(stuckJobs, "it was cleared from Check Printing")
    End Function

    ''' <summary>
    ''' Removes jobs from their queues. A job PrintBill had sent on to the real printer was already billed,
    ''' so its record is taken off the print log. Returns what was done, in sentences.
    ''' </summary>
    Private Function RemoveJobs(jobs As List(Of StuckJob), reason As String) As String
        Dim removed As New List(Of String)()
        Dim failed As New List(Of String)()
        Dim unbilled As New List(Of String)()
        Dim records As List(Of JobRecord) = Nothing
        For Each stuckJob In jobs
            Dim name As String = If(String.IsNullOrWhiteSpace(stuckJob.Job.Document), "(untitled document)", stuckJob.Job.Document)
            Dim problem As String = ""
            If Not Spooler.DeleteJob(stuckJob.Queue, stuckJob.Job.JobId, problem) Then
                failed.Add("""" & name & """: " & problem)
                ActivityLog.Add("Could not remove """ & name & """ from """ & stuckJob.Queue & """: " & problem)
                Continue For
            End If
            removed.Add("""" & name & """")
            ActivityLog.Add("Removed """ & name & """ from """ & stuckJob.Queue & """ because " & reason & ".")
            Dim sentJob As SentJob = _sent.Find(stuckJob.Queue, stuckJob.Job.JobId, stuckJob.Job.Document)
            If sentJob IsNot Nothing Then
                Dim recordId As Long = sentJob.RecordId
                _sent.Remove(sentJob)
                SaveSentJobs()
                Try
                    If records Is Nothing Then records = _store.GetJobs(Nothing, Nothing, "")
                    Dim record As JobRecord = records.FirstOrDefault(Function(x) x.Id = recordId)
                    _store.DeleteJob(recordId)
                    If record IsNot Nothing Then
                        unbilled.Add("""" & name & """ (billing number " & record.BillingNumber & ", " & Ui.Money(record.Total) & ")")
                        ActivityLog.Add("Taken off the print log: """ & name & """, billing number " & record.BillingNumber & ", " & Ui.Money(record.Total) & ".")
                    End If
                Catch ex As Exception
                    failed.Add("""" & name & """ was removed, but its charge could not be taken off the print log (" & ex.Message & ")")
                End Try
            End If
        Next
        If unbilled.Count > 0 AndAlso _logForm IsNot Nothing AndAlso Not _logForm.IsDisposed Then _logForm.Reload()

        Dim parts As New List(Of String)()
        If removed.Count > 0 Then
            parts.Add(If(removed.Count = 1, removed(0) & " was", PrintHealth.CountOf(removed.Count, "job") & " were") & " removed from the print queue because " & reason &
                      ". Print " & If(removed.Count = 1, "it", "them") & " again if still needed.")
        End If
        If unbilled.Count > 0 Then parts.Add("Taken off the print log, so nobody is billed for it: " & String.Join(", ", unbilled) & ".")
        If failed.Count > 0 Then parts.Add("Could not be removed: " & String.Join("; ", failed) & ".")
        Return String.Join(Environment.NewLine & Environment.NewLine, parts)
    End Function

    Private Sub LogJob(job As HeldJob, billingNumber As String, pages As Integer, isColor As Boolean)
        Dim price As Decimal = Pricing.PriceFor(_settings, billingNumber, isColor)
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
            Dim recordId As Long = _store.AddJob(record)
            ' Remember which Windows job this charge belongs to, so the charge can be undone if that job never prints.
            If _lastSentJobId <> 0 AndAlso _settings.TargetMode = AppSettings.ModePrinter Then
                _sent.Add(_settings.TargetPrinter, _lastSentJobId, record.Document, recordId, DateTime.Now)
                SaveSentJobs()
            End If
            _lastSentJobId = 0
            ActivityLog.Add("Logged: """ & record.Document & """, billing number " & billingNumber & ", " & pages.ToString() & If(isColor, " color", " B&W") & " pages, " & Ui.Money(record.Total) & ".")
        Catch ex As Exception
            Ui.Warn(Nothing, "The document was printed, but it could not be written to the print log:" & Environment.NewLine & ex.Message & Environment.NewLine & Environment.NewLine &
                    "Please note it down: billing number " & billingNumber & ", " & pages.ToString() & If(isColor, " color", " B&W") & " pages, " & Ui.Money(record.Total) & ".")
        End Try
        If _logForm IsNot Nothing AndAlso Not _logForm.IsDisposed Then _logForm.Reload()
    End Sub

    ' --------------------------------------------------------------- windows

    ' -------------------------------------------------------- office billing

    Private Shared ReadOnly Property Agent As String
        Get
            Return "PrintBill/" & Updater.CurrentVersion.ToString(3)
        End Get
    End Property

    ''' <summary>
    ''' One round of sending this person's billing and receiving everyone else's, off the UI thread.
    ''' after, when given, is called on the UI thread once a round has finished (also when there is nothing to do).
    ''' </summary>
    Private Sub RunOffice(after As Action)
        If after IsNot Nothing Then _officeAfter.Add(after)
        If _exiting OrElse _officeBusy Then Return
        Dim key As OfficeKey = _officeKey
        If key Is Nothing Then
            OfficeFinished()
            Return
        End If
        Dim rows As List(Of JobRecord)
        Dim names As Dictionary(Of String, String)
        Try
            rows = _store.GetJobs(Nothing, Nothing, "")
            names = _store.GetClientNames()
        Catch ex As Exception
            _officeLast = New OfficeSyncResult() With {.At = DateTime.Now, .Problem = "This PC's print log could not be read (" & ex.Message & ")."}
            OfficeFinished()
            Return
        End Try
        _officeBusy = True
        Threading.ThreadPool.QueueUserWorkItem(
            Sub(state As Object)
                Dim result As OfficeSyncResult
                Try
                    Dim sync As New OfficeSync(New GitHubFiles(key, Agent), key, AppPaths.DataDir)
                    result = sync.Run(rows, names, Environment.MachineName, Environment.UserName, Updater.CurrentVersion.ToString(3), DateTime.UtcNow)
                Catch ex As Exception
                    result = New OfficeSyncResult() With {.At = DateTime.Now, .Problem = ex.Message}
                End Try
                Post(Sub() OnOfficeDone(result))
            End Sub)
    End Sub

    Private Sub OnOfficeDone(result As OfficeSyncResult)
        _officeBusy = False
        _officeLast = result
        If result.Ok Then
            _officeTold = ""
            If result.Uploaded > 0 OrElse result.Downloaded > 0 OrElse result.Unreadable > 0 Then
                ActivityLog.Add("Office billing: sent " & PrintHealth.CountOf(result.Uploaded, "file") & ", received " & PrintHealth.CountOf(result.Downloaded, "file") &
                                If(result.Unreadable > 0, ", " & PrintHealth.CountOf(result.Unreadable, "file") & " could not be read on this PC", "") & ".")
                For Each note In result.UnreadableNotes
                    ActivityLog.Add("Office billing, not readable: " & note)
                Next
            End If
        Else
            ActivityLog.Add("Office billing could not be updated: " & result.Problem)
            ' Something only a person can put right (an expired token): say so once, not every 15 minutes.
            If result.AccessProblem AndAlso _officeTold <> result.Problem Then
                _officeTold = result.Problem
                Balloon("Office billing has stopped working on this PC. " & result.Problem, ToolTipIcon.Warning)
            End If
        End If
        ' What the Print Log shows under "Everyone in the office" may have changed.
        If result.Downloaded > 0 AndAlso _logForm IsNot Nothing AndAlso Not _logForm.IsDisposed Then _logForm.OfficeChanged()
        OfficeFinished()
    End Sub

    Private Sub OfficeFinished()
        Dim waiting As List(Of Action) = _officeAfter.ToList()
        _officeAfter.Clear()
        For Each action In waiting
            Try
                action()
            Catch
            End Try
        Next
    End Sub

    ''' <summary>One or two sentences on how up to date everyone's billing is on this PC.</summary>
    Private Function OfficeStatus() As String
        If _officeKey Is Nothing Then Return ""
        If _officeBusy AndAlso _officeLast Is Nothing Then Return "Sending and receiving for the first time…"
        If _officeLast Is Nothing Then Return "Not updated yet since PrintBill started; the first update comes a minute after starting."
        If Not _officeLast.Ok Then Return "Could not update at " & _officeLast.At.ToString("h:mm tt") & ": " & _officeLast.Problem & " What was received before is still shown."
        Return "Last updated " & PrintHealth.Ago(_officeLast.At, DateTime.Now) & " (" & _officeLast.At.ToString("h:mm tt") & "). Updates run every 15 minutes." &
               If(_officeLast.Unreadable > 0, " " & PrintHealth.CountOf(_officeLast.Unreadable, "file") & " in the repository could not be read on this PC: most likely another PC is using a different office key. Check Printing > Copy report has the details.", "")
    End Function

    ''' <summary>
    ''' Tries an office key against GitHub, reading and writing, and when that works saves it for this PC and
    ''' starts using it. Runs on the UI thread; GitHub answers within a few seconds or the attempt gives up.
    ''' </summary>
    Private Function ApplyOfficeKey(key As OfficeKey) As OfficeApplyResult
        Try
            Dim files As New GitHubFiles(key, Agent)
            ' A small sealed note in a folder of its own proves both reading and writing before anything is saved.
            Dim origin As String = OfficeFiles.OriginName(key.Code, Environment.MachineName, Environment.UserName)
            Dim existing As RemoteEntry = files.List("joined").FirstOrDefault(Function(e) e.Name = origin & OfficeFiles.Extension)
            files.Write("joined/" & origin & OfficeFiles.Extension, OfficeFiles.Seal(Text.Encoding.UTF8.GetBytes(DateTime.UtcNow.ToString("o")), key.Code), If(existing Is Nothing, "", existing.Sha))
        Catch ex As OfficeStorageException
            Return New OfficeApplyResult() With {.Ok = False, .Message = ex.Message & Environment.NewLine & Environment.NewLine & "Nothing was changed on this PC."}
        Catch ex As Exception
            Return New OfficeApplyResult() With {.Ok = False, .Message = "GitHub could not be reached (" & ex.Message & "). Nothing was changed on this PC."}
        End Try
        Dim forEveryone As Boolean
        Try
            forEveryone = OfficeKeyStore.Save(_store, key)
        Catch ex As Exception
            Return New OfficeApplyResult() With {.Ok = False, .Message = "The office key could not be saved on this PC: " & ex.Message}
        End Try
        _officeKey = key
        _officeLast = Nothing
        _officeTold = ""
        ActivityLog.Add("Office billing switched on (repository " & key.Repo & ")" & If(forEveryone, "", ", for " & Environment.UserName & " only") & ".")
        RunOffice(Nothing)
        Return New OfficeApplyResult() With {.Ok = True, .Message = If(forEveryone, "",
            "The key was saved for you (" & Environment.UserName & ") only, because this PC's shared settings belong to another Windows user. " &
            "Other people who sign in to this PC need to join too, or press Create Billing Printer… in Settings once (administrator) and join again.")}
    End Function

    Private Function LeaveOffice() As String
        Dim removed As Boolean
        Try
            removed = OfficeKeyStore.Clear(_store)
        Catch ex As Exception
            Return "This PC could not be taken out: " & ex.Message
        End Try
        _officeKey = Nothing
        _officeLast = Nothing
        Try
            Dim folder As String = OfficeSync.OfficeDir(AppPaths.DataDir)
            If Directory.Exists(folder) Then Directory.Delete(folder, True)
        Catch
        End Try
        ActivityLog.Add("Office billing switched off on this PC.")
        If _logForm IsNot Nothing AndAlso Not _logForm.IsDisposed Then _logForm.OfficeChanged()
        If removed Then Return "This PC no longer takes part in the office's billing."
        Return "You no longer take part in the office's billing. The key for the other people who use this PC could not be removed (it belongs to another Windows user), so their PrintBill still takes part."
    End Function

    Private Sub ShowOffice()
        If _exiting Then Return
        If _officeForm Is Nothing OrElse _officeForm.IsDisposed Then
            _officeForm = New OfficeForm(New OfficeAdmin() With {
                .Key = Function() _officeKey,
                .Status = AddressOf OfficeStatus,
                .Load = Function() OfficeSync.LoadReceived(AppPaths.DataDir),
                .Apply = AddressOf ApplyOfficeKey,
                .Leave = AddressOf LeaveOffice,
                .Refresh = AddressOf RunOffice})
            _officeForm.Show()
        Else
            _officeForm.ShowState()
        End If
        _officeForm.TopMost = True
        _officeForm.TopMost = False
        _officeForm.Activate()
    End Sub

    Private Sub ShowLog()
        If _logForm Is Nothing OrElse _logForm.IsDisposed Then
            _logForm = New LogForm(_store, Function() _settings, Sub() ShowSettings(), Sub() ExitRequested(),
                                   New OfficeLink() With {
                                       .IsOn = Function() _officeKey IsNot Nothing,
                                       .Load = Function() OfficeSync.LoadReceived(AppPaths.DataDir),
                                       .Status = AddressOf OfficeStatus,
                                       .Refresh = AddressOf RunOffice})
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

    ''' <summary>
    ''' A PC that has no printer chosen yet is asked one question: which printer do client jobs print on?
    ''' The answer sets the real printer and creates the Billing Printer.
    ''' </summary>
    Private Sub ShowFirstRun()
        If _settingsOpen OrElse _exiting Then Return
        _firstRunOffered = True
        Dim wantsSettings As Boolean = False
        _settingsOpen = True
        Try
            Dim queue As String = _settings.BillingQueueName
            Dim real As List(Of RealPrinter) = Spooler.ListPrinters(queue, True)
            Dim existing As Spooler.PrinterDetails = Spooler.GetDetails(queue)
            Using f As New FirstRunForm(_settings, real, Spooler.ListPrinters(queue, False),
                                        Function(printer As RealPrinter, updated As AppSettings) As String
                                            Dim message As String = ""
                                            If PrinterSetup.CreateBillingPrinter(updated.BillingQueueName, printer.Driver, updated.ListenPort, message) Then Return ""
                                            Return message
                                        End Function,
                                        PrinterChoice.SuggestFor(real, If(existing Is Nothing, "", existing.Driver)))
                _currentFirstRun = f
                Dim result As DialogResult = f.ShowDialog()
                _currentFirstRun = Nothing
                If _exiting Then
                    ExitNow()
                    Return
                End If
                wantsSettings = f.MoreSettingsRequested
                If result = DialogResult.OK AndAlso f.Result IsNot Nothing Then
                    _settings = f.Result
                    Try
                        SettingsIo.Save(_store, _settings)
                        _pcSettingsSeen = PcSettingsStamp()
                    Catch ex As Exception
                        Ui.Warn(Nothing, "The settings could not be saved: " & ex.Message)
                    End Try
                    If _listener Is Nothing Then StartListener(False)
                    UpdateTray()
                    Ui.Info(Nothing, "PrintBill is ready." & Environment.NewLine & Environment.NewLine &
                                     "Print to """ & _settings.BillingQueueName & """ whenever a job should be billed. PrintBill will ask for the billing number." &
                                     Environment.NewLine & Environment.NewLine &
                                     "Its icon is near the clock (it may be under the ^ arrow). Right-click it for the print log, settings and updates.")
                End If
            End Using
        Finally
            _settingsOpen = False
            _currentFirstRun = Nothing
        End Try
        If _exiting Then Return
        If wantsSettings Then
            Post(Sub() ShowSettings())
        ElseIf _waiting.Count > 0 Then
            Post(Sub() ShowNextPrompt())
        End If
    End Sub

    Private Sub ShowSettings()
        If _settingsOpen Then Return
        _settingsOpen = True
        Try
            Using f As New SettingsForm(_settings, ListenerStatus(), _updateStatus)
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
                If f.UpdateNowRequested Then
                    ' Asked for from Settings: nothing on that page is saved, the update starts as soon as it has closed.
                    Post(Sub() UpdateNow())
                    Return
                End If
                If result <> DialogResult.OK OrElse f.Result Is Nothing Then Return

                Dim restart As Boolean = f.Result.ListenPort <> _settings.ListenPort OrElse
                    f.Result.BillingQueueName <> _settings.BillingQueueName OrElse _listener Is Nothing
                _settings = f.Result
                Try
                    If Not SettingsIo.Save(_store, _settings) Then
                        Ui.Info(Nothing, "The settings were saved for you (" & Environment.UserName & ")." & Environment.NewLine & Environment.NewLine &
                                "Other people who sign in to this PC keep the earlier printer and prices, because the PC's shared settings belong to another Windows user. " &
                                "To change them for everyone, press Create Billing Printer… in Settings once (it needs an administrator), then save again.")
                    End If
                    _pcSettingsSeen = PcSettingsStamp()
                Catch ex As Exception
                    Ui.Warn(Nothing, "The settings could not be saved: " & ex.Message)
                End Try
                If restart Then StartListener(False)
                UpdateTray()
                ' Look for a new version soon, with whatever was just entered.
                If _settings.UpdateAuto AndAlso _stagedVersion Is Nothing Then
                    _updateTimer.Stop()
                    _updateTimer.Interval = 3000
                    _updateTimer.Start()
                End If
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

    ' ----------------------------------------------------------- self-update

    ''' <summary>
    ''' Looks for a new version (first shortly after starting, then every 15 minutes). A new version is
    ''' downloaded and checked in the background, then swapped in at the first quiet moment.
    ''' </summary>
    Private Sub OnUpdateTimer()
        If _exiting Then Return
        If _stagedVersion IsNot Nothing Then
            ' Already downloaded: just waiting for nobody to be in the middle of something.
            _updateTimer.Interval = UpdateRetryIdleMs
            TryApplyUpdate()
            Return
        End If
        _updateTimer.Interval = UpdateCheckEveryMs
        If Not _tidiedAfterUpdate Then
            ' The version this one replaced stayed a moment to see it start; its file can go now.
            _tidiedAfterUpdate = True
            If Installer.IsRunningInstalledCopy Then Updater.RemovePrevious()
        End If
        If _updateBusy OrElse Not _settings.UpdateAuto Then Return
        If Not Installer.IsRunningInstalledCopy Then
            _updateStatus = "Updates are installed only into the installed copy (use Install for this user)."
            Return
        End If
        StartUpdateCheck(False)
    End Sub

    ''' <summary>
    ''' "Update Now" from the menu, or the button in Settings: looks now, whatever the automatic setting is,
    ''' says what it found, and installs a newer version straight away.
    ''' </summary>
    Private Sub UpdateNow()
        If _exiting Then Return
        If Not Installer.IsRunningInstalledCopy Then
            Ui.Info(Nothing, "Updates go into the installed copy of PrintBill." & Environment.NewLine & Environment.NewLine &
                             "Open Settings, press ""Install for this user"", then start PrintBill from its icon and check again.")
            Return
        End If
        _manualUpdate = True
        If _stagedVersion IsNot Nothing Then
            If Not TryApplyUpdate() Then Ui.Info(Nothing, WaitingToInstallText(_stagedVersion))
            Return
        End If
        If _updateBusy Then
            ' A check is already under way; it will report when it is done.
            Balloon("Already checking for a new version…", ToolTipIcon.Info)
            Return
        End If
        Balloon("Checking for a new version…", ToolTipIcon.Info)
        StartUpdateCheck(True)
    End Sub

    Private Shared Function WaitingToInstallText(version As Version) As String
        Return "Version " & version.ToString(3) & " is downloaded." & Environment.NewLine & Environment.NewLine &
               "It will be installed as soon as the print job that is open or waiting is finished."
    End Function

    ''' <summary>
    ''' Asks GitHub on a background thread. A newer version is downloaded, checked and test-started there,
    ''' then handed back to be swapped in. manual = somebody asked, so the outcome is shown in a message.
    ''' </summary>
    Private Sub StartUpdateCheck(manual As Boolean)
        _updateBusy = True
        Dim repo As String = _settings.UpdateRepo
        Dim storedToken As String = _settings.UpdateToken
        Dim worker As New Threading.Thread(
            Sub()
                Dim status As String
                Dim outcome As UpdateState = UpdateState.Failed
                Dim staged As Version = Nothing
                Dim confirms As Boolean = False
                Try
                    Dim token As String = Updater.Unprotect(storedToken)
                    Dim found As UpdateCheckResult = Updater.Check(repo, token)
                    status = found.Message
                    outcome = found.State
                    ' A version that was installed here and did not start is not taken again by itself; a person asking for it is.
                    Dim skipped As Version = Updater.SkippedVersion()
                    Dim isSkipped As Boolean = found.State = UpdateState.Available AndAlso skipped IsNot Nothing AndAlso found.NewVersion.CompareTo(skipped) = 0
                    If isSkipped AndAlso manual Then
                        Updater.ClearSkipped()
                        isSkipped = False
                    End If
                    If isSkipped Then
                        outcome = UpdateState.Failed
                        status = "Version " & found.NewVersion.ToString(3) & " is available, but it did not start properly on this PC when it was installed, so PrintBill went back to version " &
                                 Updater.CurrentVersion.ToString(3) & " and is staying on it. A later version will be installed as usual; Update Now tries version " & found.NewVersion.ToString(3) & " again."
                    ElseIf found.State = UpdateState.Available AndAlso Not manual AndAlso _refusedVersion IsNot Nothing AndAlso
                       found.NewVersion.CompareTo(_refusedVersion) = 0 AndAlso (DateTime.Now - _refusedAt).TotalMinutes < RefusedRetryMinutes Then
                        ' The same version failed its start-up test here a short while ago: no point in fetching it every few minutes.
                        outcome = UpdateState.Failed
                        status = "Version " & found.NewVersion.ToString(3) & " was downloaded but not installed: " & _refusedWhy & ". It will be tried again at " &
                                 _refusedAt.AddMinutes(RefusedRetryMinutes).ToString("h:mm tt") & "; Update Now tries at once."
                    ElseIf found.State = UpdateState.Available Then
                        outcome = UpdateState.Failed
                        Updater.Download(found, repo, token, Updater.StagedPath)
                        Dim problem As String = Updater.SelfTest(Updater.StagedPath, confirms)
                        If problem.Length > 0 Then
                            Updater.CleanUp()
                            _refusedVersion = found.NewVersion
                            _refusedAt = DateTime.Now
                            _refusedWhy = problem
                            status = "Version " & found.NewVersion.ToString(3) & " was downloaded but not installed: " & problem & "."
                        Else
                            staged = found.NewVersion
                            outcome = UpdateState.Available
                            status = "Version " & found.NewVersion.ToString(3) & " is downloaded and will be installed as soon as nothing is open."
                        End If
                    End If
                Catch ex As Exception
                    outcome = UpdateState.Failed
                    status = "The update could not be downloaded: " & ex.Message
                End Try
                ' What an update did is worth a line in the record, except the usual "nothing new".
                If outcome <> UpdateState.UpToDate Then NoteUpdate(status)
                Dim shownStatus As String = status
                Dim finalStatus As String = status & "  (checked " & DateTime.Now.ToString("g") & ")"
                Dim finalOutcome As UpdateState = outcome
                Post(Sub()
                         _updateBusy = False
                         _updateStatus = finalStatus
                         If _exiting Then Return
                         ' Somebody may have asked while an automatic check was already running.
                         Dim tell As Boolean = manual OrElse _manualUpdate
                         If staged IsNot Nothing Then
                             _stagedVersion = staged
                             _stagedConfirms = confirms
                             _updateTimer.Stop()
                             _updateTimer.Interval = UpdateRetryIdleMs
                             _updateTimer.Start()
                             If Not TryApplyUpdate() AndAlso tell Then Ui.Info(Nothing, WaitingToInstallText(staged))
                         ElseIf tell Then
                             _manualUpdate = False
                             If finalOutcome = UpdateState.UpToDate Then
                                 Ui.Info(Nothing, "PrintBill is up to date." & Environment.NewLine & Environment.NewLine & shownStatus)
                             Else
                                 Ui.Warn(Nothing, "PrintBill could not be updated." & Environment.NewLine & Environment.NewLine & shownStatus)
                             End If
                         End If
                     End Sub)
            End Sub)
        worker.IsBackground = True
        worker.Name = "PrintBill update check"
        worker.Start()
    End Sub

    ''' <summary>
    ''' Writes a line about updates to the activity record, unless it is what was written last time and that was
    ''' within the last six hours (a PC without a connection would otherwise add the same line every 5 minutes).
    ''' Safe to call from any thread.
    ''' </summary>
    Private Sub NoteUpdate(text As String)
        SyncLock _updateNoteGate
            If text = _updateNoted AndAlso (DateTime.Now - _updateNotedAt).TotalHours < 6 Then Return
            _updateNoted = text
            _updateNotedAt = DateTime.Now
        End SyncLock
        ActivityLog.Add("Update: " & text)
    End Sub

    ''' <summary>
    ''' True when swapping versions would not interrupt anybody. An update somebody asked for may close
    ''' the PrintBill windows that are open, but never a print job that is arriving, waiting or being answered.
    ''' </summary>
    Private Function IsIdleForUpdate() As Boolean
        If _prompting OrElse _waiting.Count > 0 Then Return False
        If _listener IsNot Nothing AndAlso _listener.IsReceiving Then Return False
        If _manualUpdate Then Return True
        If _settingsOpen Then Return False
        If _logForm IsNot Nothing AndAlso Not _logForm.IsDisposed Then Return False
        If _healthForm IsNot Nothing AndAlso Not _healthForm.IsDisposed Then Return False
        If _officeForm IsNot Nothing AndAlso Not _officeForm.IsDisposed Then Return False
        Return True
    End Function

    ''' <summary>
    ''' Swaps in the downloaded version and closes this one, if this is a quiet moment.
    ''' Returns True when the swap was made (PrintBill is closing), False when it has to wait or failed.
    ''' </summary>
    Private Function TryApplyUpdate() As Boolean
        If _exiting OrElse _stagedVersion Is Nothing OrElse Not IsIdleForUpdate() Then Return False
        Try
            ActivityLog.Add("Update: installing version " & _stagedVersion.ToString(3) & " in place of " & Updater.CurrentVersion.ToString(3) & ".")
            Updater.Apply(Updater.StagedPath)
        Catch ex As Exception
            Dim failed As String = "Version " & _stagedVersion.ToString(3) & " could not be installed: " & ex.Message
            NoteUpdate(failed)
            _updateStatus = failed
            _stagedVersion = Nothing
            _updateTimer.Interval = UpdateCheckEveryMs
            Updater.CleanUp()
            If _manualUpdate Then
                _manualUpdate = False
                Ui.Warn(Nothing, failed)
                ' Reported here; the caller must not add a "waiting" message on top.
                Return True
            End If
            Return False
        End Try
        ' The new version is starting and waits for this one to close. Jobs sent in the next few
        ' seconds wait in the Windows print queue, exactly as when PrintBill is stopped.
        ' Once closed, this copy watches the new version come up and puts itself back if it does not.
        If _stagedConfirms Then SuperviseVersion = _stagedVersion
        ExitNow()
        Return True
    End Function

    ''' <summary>
    ''' For the automatic checks only (see TestHooks): the file waiting as PrintBill.new.exe is given its start-up
    ''' test and installed exactly as a downloaded update is.
    ''' </summary>
    Private Sub ApplyWaitingFileForChecks()
        Try
            Dim confirms As Boolean = False
            Dim problem As String = Updater.SelfTest(Updater.StagedPath, confirms)
            If problem.Length > 0 Then
                ActivityLog.Add("Update (check): not installed: " & problem & ".")
                Return
            End If
            _stagedVersion = UpdateCheck.Normalize(Reflection.AssemblyName.GetAssemblyName(Updater.StagedPath).Version)
            _stagedConfirms = confirms
            If Not TryApplyUpdate() Then ActivityLog.Add("Update (check): not installed: PrintBill is busy.")
        Catch ex As Exception
            ActivityLog.Add("Update (check): not installed: " & ex.Message)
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
        _startedTimer.Stop()
        _updateTimer.Stop()
        _watchTimer.Stop()
        _officeTimer.Stop()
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
        Dim firstRun As FirstRunForm = _currentFirstRun
        If firstRun IsNot Nothing Then
            firstRun.Close()
            Return
        End If

        If _logForm IsNot Nothing AndAlso Not _logForm.IsDisposed Then _logForm.Close()
        If _healthForm IsNot Nothing AndAlso Not _healthForm.IsDisposed Then _healthForm.Close()
        If _officeForm IsNot Nothing AndAlso Not _officeForm.IsDisposed Then _officeForm.Close()
        _tray.Visible = False
        ExitThread()
    End Sub

    Protected Overrides Sub Dispose(disposing As Boolean)
        If disposing Then
            StopListener()
            _retryTimer.Dispose()
            _startedTimer.Dispose()
            _watchTimer.Dispose()
            _officeTimer.Dispose()
            _updateTimer.Dispose()
            If _signal IsNot Nothing Then _signal.Dispose()
            _tray.Dispose()
            _uiThread.Dispose()
            _store.Dispose()
        End If
        MyBase.Dispose(disposing)
    End Sub
End Class
