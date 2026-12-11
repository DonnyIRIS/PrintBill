Option Strict On
Option Explicit On

Imports System
Imports System.Diagnostics
Imports System.IO
Imports System.Reflection
Imports Microsoft.Win32

''' <summary>Where PrintBill keeps its files.</summary>
Public NotInheritable Class AppPaths

    Private Sub New()
    End Sub

    Public Shared ReadOnly Property DataDir As String
        Get
            Return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "PrintBill")
        End Get
    End Property

    Public Shared ReadOnly Property DatabasePath As String
        Get
            Return Path.Combine(DataDir, "PrintBill.db")
        End Get
    End Property

    Public Shared ReadOnly Property HoldDir As String
        Get
            Return Path.Combine(DataDir, "hold")
        End Get
    End Property

    ''' <summary>Copy of the most recent job's data when "keep a sample" is on.</summary>
    Public Shared ReadOnly Property SamplePath As String
        Get
            Return Path.Combine(DataDir, "last-job-sample.prn")
        End Get
    End Property

    ''' <summary>
    ''' A short text note about the most recent job: what kind of print data it was and where the
    ''' page count came from. Contains the document name but none of the document itself.
    ''' </summary>
    ''' <summary>Where a new version's start-up test leaves the reason when it fails.</summary>
    Public Shared ReadOnly Property SelfTestErrorPath As String
        Get
            Return Path.Combine(DataDir, "selftest-error.txt")
        End Get
    End Property

    ''' <summary>The jobs PrintBill sent on through a Windows printer and which print log record each belongs to.</summary>
    Public Shared ReadOnly Property SentJobsPath As String
        Get
            Return Path.Combine(DataDir, "sent-jobs.txt")
        End Get
    End Property

    Public Shared ReadOnly Property LastJobInfoPath As String
        Get
            Return Path.Combine(DataDir, "last-job-info.txt")
        End Get
    End Property
End Class

''' <summary>Per-user install: no administrator rights needed.</summary>
Public NotInheritable Class Installer

    Private Sub New()
    End Sub

    Private Const RunKey As String = "Software\Microsoft\Windows\CurrentVersion\Run"
    Private Const RunValue As String = "PrintBill"

    Public Shared ReadOnly Property InstallDir As String
        Get
            Return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Programs", "PrintBill")
        End Get
    End Property

    Public Shared ReadOnly Property InstalledExe As String
        Get
            Return Path.Combine(InstallDir, "PrintBill.exe")
        End Get
    End Property

    Private Shared ReadOnly Property ShortcutPath As String
        Get
            Return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Programs), "PrintBill.lnk")
        End Get
    End Property

    Private Shared ReadOnly Property DesktopShortcutPath As String
        Get
            Return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), "PrintBill Log.lnk")
        End Get
    End Property

    Public Shared ReadOnly Property HasDesktopIcon As Boolean
        Get
            Return File.Exists(DesktopShortcutPath)
        End Get
    End Property

    Public Shared ReadOnly Property CurrentExe As String
        Get
            Return Assembly.GetExecutingAssembly().Location
        End Get
    End Property

    Public Shared ReadOnly Property IsInstalled As Boolean
        Get
            Return File.Exists(InstalledExe)
        End Get
    End Property

    Public Shared ReadOnly Property IsRunningInstalledCopy As Boolean
        Get
            Return String.Equals(Path.GetFullPath(CurrentExe), Path.GetFullPath(InstalledExe), StringComparison.OrdinalIgnoreCase)
        End Get
    End Property

    ''' <summary>
    ''' Copies PrintBill into the user's programs folder, adds Start Menu and desktop icons
    ''' (both open the Print Log) and starts it with Windows.
    ''' </summary>
    Public Shared Sub InstallForUser()
        Directory.CreateDirectory(InstallDir)
        If Not IsRunningInstalledCopy Then File.Copy(CurrentExe, InstalledExe, True)
        CreateShortcut(ShortcutPath, InstalledExe, "PrintBill - print log and billing totals")
        CreateShortcut(DesktopShortcutPath, InstalledExe, "Open the PrintBill print log and billing totals")
        SetStartWithWindows(True, InstalledExe)
        SetDeclined(False)
    End Sub

    ' ------------------------------------------- everyone who uses this PC

    Private Const OwnKey As String = "Software\PrintBill"
    Private Const DeclinedValue As String = "Uninstalled"

    ''' <summary>True when this person uninstalled PrintBill: it is then not set up for them again at sign-in.</summary>
    Public Shared Function HasDeclined() As Boolean
        Try
            Using key As RegistryKey = Registry.CurrentUser.OpenSubKey(OwnKey, False)
                If key Is Nothing Then Return False
                Return Convert.ToString(key.GetValue(DeclinedValue)) = "1"
            End Using
        Catch
            Return False
        End Try
    End Function

    Private Shared Sub SetDeclined(declined As Boolean)
        Try
            If declined Then
                Using key As RegistryKey = Registry.CurrentUser.CreateSubKey(OwnKey)
                    key.SetValue(DeclinedValue, "1")
                End Using
            Else
                Using key As RegistryKey = Registry.CurrentUser.OpenSubKey(OwnKey, True)
                    If key IsNot Nothing Then key.DeleteValue(DeclinedValue, False)
                End Using
            End If
        Catch
            ' Only decides whether PrintBill comes back by itself for this person.
        End Try
    End Sub

    ''' <summary>
    ''' "PrintBill.exe /seed": started by Windows at every sign-in on a PC that was set up for everyone.
    ''' A person who has no PrintBill yet (and did not uninstall it) gets it installed and started, already
    ''' knowing the PC's printer and prices. For everybody else this does nothing: their own copy starts itself.
    ''' Never shows anything; what it did is added to that person's install-log.txt.
    ''' </summary>
    Public Shared Sub SeedForThisUser()
        If IsInstalled OrElse HasDeclined() Then Return
        Dim log As New List(Of String)()
        log.Add("PrintBill " & Updater.CurrentVersion.ToString(3) & " set up for " & Environment.UserName & " at sign-in, " & DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"))
        Try
            Directory.CreateDirectory(AppPaths.DataDir)
            Directory.CreateDirectory(InstallDir)
            File.Copy(CurrentExe, InstalledExe, True)
            SetStartWithWindows(True, InstalledExe)
            log.Add("Installed: " & InstalledExe)
            Try
                CreateShortcut(ShortcutPath, InstalledExe, "PrintBill - print log and billing totals")
                CreateShortcut(DesktopShortcutPath, InstalledExe, "Open the PrintBill print log and billing totals")
            Catch ex As Exception
                log.Add("WARNING: The Start Menu and desktop icons could not be created (" & ex.Message & ").")
            End Try
            Dim psi As New ProcessStartInfo(InstalledExe, "/startup") With {.UseShellExecute = False, .WorkingDirectory = InstallDir}
            Process.Start(psi).Dispose()
            log.Add("Started.")
        Catch ex As Exception
            log.Add("ERROR: " & ex.Message)
        End Try
        Try
            File.WriteAllLines(InstallLogPath, log)
        Catch
        End Try
    End Sub

    ''' <summary>Puts the "PrintBill Log" icon on this user's desktop. It opens the Print Log.</summary>
    Public Shared Sub AddDesktopIcon()
        CreateShortcut(DesktopShortcutPath, If(IsInstalled, InstalledExe, CurrentExe), "Open the PrintBill print log and billing totals")
    End Sub

    Public Shared Function GetStartWithWindows() As Boolean
        Try
            Using key As RegistryKey = Registry.CurrentUser.OpenSubKey(RunKey, False)
                If key Is Nothing Then Return False
                Return Not String.IsNullOrWhiteSpace(TryCast(key.GetValue(RunValue), String))
            End Using
        Catch
            Return False
        End Try
    End Function

    ''' <summary>Turns "start when I sign in" on or off. exePath defaults to the installed copy if there is one.</summary>
    Public Shared Sub SetStartWithWindows(enabled As Boolean, Optional exePath As String = Nothing)
        Using key As RegistryKey = Registry.CurrentUser.CreateSubKey(RunKey)
            If enabled Then
                If String.IsNullOrEmpty(exePath) Then exePath = If(IsInstalled, InstalledExe, CurrentExe)
                ' /startup = come up quietly in the tray; any other launch opens the Print Log.
                key.SetValue(RunValue, """" & exePath & """ /startup")
            Else
                key.DeleteValue(RunValue, False)
            End If
        End Using
    End Sub

    ''' <summary>
    ''' Removes the shortcut, the start-with-Windows entry and the installed copy.
    ''' The database and held jobs are left alone. The caller should exit PrintBill afterwards.
    ''' </summary>
    Public Shared Sub Uninstall()
        ' On a PC set up for everyone, remember that this person does not want it, or it would be back at the next sign-in.
        SetDeclined(True)
        Try
            SetStartWithWindows(False)
        Catch
        End Try
        Try
            If File.Exists(ShortcutPath) Then File.Delete(ShortcutPath)
        Catch
        End Try
        Try
            If File.Exists(DesktopShortcutPath) Then File.Delete(DesktopShortcutPath)
        Catch
        End Try
        If Directory.Exists(InstallDir) Then
            ' The running program cannot delete itself; let Windows remove the folder a moment after exit.
            Dim psi As New ProcessStartInfo("cmd.exe", "/c ping 127.0.0.1 -n 4 >nul & rmdir /s /q """ & InstallDir & """") With {
                .CreateNoWindow = True,
                .UseShellExecute = False,
                .WorkingDirectory = Path.GetTempPath()}
            Process.Start(psi)
        End If
    End Sub

    Private Shared Sub CreateShortcut(linkPath As String, targetPath As String, description As String)
        ' Windows Script Host creates .lnk files; called late-bound so no extra reference is needed.
        Dim shellType As Type = Type.GetTypeFromProgID("WScript.Shell")
        If shellType Is Nothing Then Return
        Dim shell As Object = Activator.CreateInstance(shellType)
        Dim link As Object = shellType.InvokeMember("CreateShortcut", BindingFlags.InvokeMethod, Nothing, shell, New Object() {linkPath})
        Dim linkType As Type = link.GetType()
        linkType.InvokeMember("TargetPath", BindingFlags.SetProperty, Nothing, link, New Object() {targetPath})
        linkType.InvokeMember("WorkingDirectory", BindingFlags.SetProperty, Nothing, link, New Object() {Path.GetDirectoryName(targetPath)})
        linkType.InvokeMember("Description", BindingFlags.SetProperty, Nothing, link, New Object() {description})
        linkType.InvokeMember("IconLocation", BindingFlags.SetProperty, Nothing, link, New Object() {targetPath & ",0"})
        linkType.InvokeMember("Save", BindingFlags.InvokeMethod, Nothing, link, Nothing)
    End Sub

    ' ------------------------------------------------------ unattended setup

    ''' <summary>Where "PrintBill.exe /install" writes what it did (a windowed program has no console to print to).</summary>
    Public Shared ReadOnly Property InstallLogPath As String
        Get
            Return Path.Combine(AppPaths.DataDir, "install-log.txt")
        End Get
    End Property

    ''' <summary>
    ''' "PrintBill.exe /install ...": sets this PC up for the signed-in user without showing a window.
    ''' Saves the given settings, installs the program with its icons and start-with-Windows entry,
    ''' creates the Billing Printer when /driver is given, and starts PrintBill.
    ''' Returns 0 when everything worked, 2 for a bad command line or a /driver printer that does not exist
    ''' (nothing is changed), 3 when the install failed, 4 when the install worked but the Billing Printer could not be created.
    ''' </summary>
    Public Shared Function RunUnattended(args As String()) As Integer
        Dim log As New List(Of String)()
        log.Add("PrintBill " & Updater.CurrentVersion.ToString(3) & " unattended setup, " & DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"))
        Dim code As Integer = 0
        Try
            Dim options As SetupOptions = SetupOptions.Parse(args)
            If options.Errors.Count > 0 Then
                For Each problem In options.Errors
                    log.Add("ERROR: " & problem)
                Next
                log.Add("Nothing was changed.")
                code = 2
            Else
                code = RunUnattended(options, log)
            End If
        Catch ex As Exception
            log.Add("ERROR: " & ex.Message)
            code = 3
        End Try
        log.Add(If(code = 0, "RESULT: OK", "RESULT: FAILED (code " & code.ToString() & ")"))
        Try
            Directory.CreateDirectory(AppPaths.DataDir)
            File.WriteAllLines(InstallLogPath, log)
        Catch
        End Try
        Return code
    End Function

    Private Shared Function RunUnattended(options As SetupOptions, log As List(Of String)) As Integer
        ' Check the printer named for the driver before touching anything, so a mistyped name changes nothing.
        Dim driverSource As Spooler.PrinterDetails = Nothing
        Dim driverName As String = If(options.RealPrinterName, options.DriverFrom)
        If driverName IsNot Nothing Then
            driverSource = Spooler.GetDetails(driverName)
            If driverSource Is Nothing OrElse String.IsNullOrEmpty(driverSource.Driver) Then
                log.Add("ERROR: There is no installed printer named """ & driverName & """.")
                Dim installed As List(Of String) = Spooler.InstalledPrinters()
                log.Add(If(installed.Count = 0, "No printers are installed on this PC.", "Printers installed on this PC: " & String.Join("; ", installed)))
                log.Add("Nothing was changed.")
                Return 2
            End If
        End If

        If IsElevated() Then
            log.Add("NOTE: Setup is running as administrator. PrintBill is installed for the account """ & Environment.UserName &
                    """; if somebody else prints on this PC, run setup again signed in as that person, in a normal window.")
        End If

        ' A copy that is running would keep the old settings and lock the program file.
        StopRunningCopies(log)

        Directory.CreateDirectory(AppPaths.DataDir)
        Dim settings As AppSettings
        Dim officeNote As String = ""
        Using store As New Store(AppPaths.DatabasePath)
            settings = SettingsIo.Load(store)
            options.ApplyTo(settings)
            If options.RealPrinterName IsNot Nothing Then
                Dim chosen As RealPrinter = Spooler.Describe(options.RealPrinterName)
                If chosen IsNot Nothing Then PrinterChoice.ApplyTo(settings, chosen)
            End If
            If options.Token IsNot Nothing Then settings.UpdateToken = Updater.Protect(options.Token)
            If Not SettingsIo.Save(store, settings) Then
                log.Add("NOTE: The settings were saved for " & Environment.UserName & ". The PC's shared copy (" & SettingsIo.PcSettingsPath &
                        ") belongs to another Windows user and was left as it is.")
            End If
            If options.Office IsNot Nothing Then
                ' The key is tried before it is kept, so a mistyped or expired one is found out here and not days later.
                Try
                    Dim files As New GitHubFiles(options.Office, "PrintBill/" & Updater.CurrentVersion.ToString(3))
                    files.List("")
                    Dim forEveryone As Boolean = OfficeKeyStore.Save(store, options.Office)
                    officeNote = "joined, repository " & options.Office.Repo & If(forEveryone, "", " (for " & Environment.UserName & " only: the PC's shared settings belong to another Windows user)")
                Catch ex As OfficeStorageException
                    officeNote = Nothing
                    log.Add("WARNING: The office key was not saved. " & ex.Message)
                End Try
            End If
            If officeNote = "" Then
                Dim current As OfficeKey = OfficeKeyStore.Load(store)
                officeNote = If(current Is Nothing, "not joined", "joined, repository " & current.Repo)
            End If
        End Using
        If officeNote IsNot Nothing Then log.Add("Office billing: " & officeNote)
        SetDeclined(False)
        log.Add("Real printer: " & If(settings.IsConfigured, settings.TargetDescription, "(not chosen yet - PrintBill asks when it starts)"))
        log.Add("Price per page: Black & White " & settings.PriceBw.ToString("0.00##", Globalization.CultureInfo.InvariantCulture) &
                ", Color " & settings.PriceColor.ToString("0.00##", Globalization.CultureInfo.InvariantCulture))
        log.Add("Updates: " & If(settings.UpdateAuto, "automatic", "off") & " from " & settings.UpdateRepo &
                If(settings.UpdateToken.Length > 0, " (access token saved)", " (no access token)"))
        log.Add("Stuck jobs: " & If(settings.StuckClearMinutes > 0, "removed after " & PrintHealth.CountOf(settings.StuckClearMinutes, "minute"), "never removed automatically"))

        Directory.CreateDirectory(InstallDir)
        If Not IsRunningInstalledCopy Then CopyWithRetry(CurrentExe, InstalledExe)
        SetStartWithWindows(True, InstalledExe)
        log.Add("Installed to " & InstalledExe & "; starts at sign-in.")
        ' The icons are a convenience: a PC where Windows will not create them is still set up.
        Try
            CreateShortcut(ShortcutPath, InstalledExe, "PrintBill - print log and billing totals")
            CreateShortcut(DesktopShortcutPath, InstalledExe, "Open the PrintBill print log and billing totals")
            log.Add("Start Menu and desktop icons created.")
        Catch ex As Exception
            log.Add("WARNING: The Start Menu and desktop icons could not be created (" & ex.Message & "). Use Add desktop icon in Settings.")
        End Try

        Dim code As Integer = 0
        If driverSource IsNot Nothing Then
            Dim message As String = ""
            If PrinterSetup.CreateBillingPrinter(settings.BillingQueueName, driverSource.Driver, settings.ListenPort, message) Then
                log.Add("Billing Printer: " & message.Replace(Environment.NewLine, " "))
                If Not PrinterSetup.IsSetUpForEveryone Then
                    log.Add("WARNING: PrintBill is set up for " & Environment.UserName & " only. Other people who sign in to this PC need this setup run once while they are signed in.")
                End If
            Else
                log.Add("ERROR: Billing Printer: " & message.Replace(Environment.NewLine, " "))
                code = 4
            End If
        Else
            log.Add("Billing Printer: not asked for (/driver was not given).")
        End If

        If options.NoStart Then
            log.Add("PrintBill was not started (/nostart).")
        Else
            Dim psi As New ProcessStartInfo(InstalledExe, "/startup") With {.UseShellExecute = False, .WorkingDirectory = InstallDir}
            Process.Start(psi).Dispose()
            log.Add("PrintBill is running.")
        End If
        Return code
    End Function

    Private Shared Function IsElevated() As Boolean
        Try
            Using identity As Security.Principal.WindowsIdentity = Security.Principal.WindowsIdentity.GetCurrent()
                Return New Security.Principal.WindowsPrincipal(identity).IsInRole(Security.Principal.WindowsBuiltInRole.Administrator)
            End Using
        Catch
            Return False
        End Try
    End Function

    ''' <summary>
    ''' Makes sure no copy of PrintBill is left running from the install folder. A running copy is asked to
    ''' close, and asked again for a while, because a copy that is only just starting (at sign-in, or right
    ''' after updating itself) cannot hear the request yet. Whatever still has not closed is ended.
    ''' </summary>
    Private Shared Sub StopRunningCopies(log As List(Of String))
        Dim asked As Boolean = False
        Dim waited As Stopwatch = Stopwatch.StartNew()
        Do
            If InstanceSignal.Send(InstanceSignal.CommandStop) Then asked = True
            If Not InstanceSignal.IsLockHeld() AndAlso InstalledCopiesRunning().Count = 0 Then Exit Do
            ' A copy that heard the request gets time to finish what it is doing; one that never answers
            ' only long enough to have finished starting up.
            If waited.ElapsedMilliseconds > If(asked, 20000, 6000) Then Exit Do
            Threading.Thread.Sleep(400)
        Loop
        If asked Then log.Add("Stopped the copy of PrintBill that was running.")

        For Each p In InstalledCopiesRunning()
            Try
                p.Kill()
                p.WaitForExit(5000)
                log.Add("Closed a copy of PrintBill that did not answer.")
            Catch ex As Exception
                log.Add("WARNING: A running copy of PrintBill could not be closed: " & ex.Message)
            End Try
        Next
    End Sub

    ''' <summary>Other processes in this Windows session that are running a program file from the install folder.</summary>
    Private Shared Function InstalledCopiesRunning() As List(Of Process)
        Dim result As New List(Of Process)()
        Dim me_ As Process = Process.GetCurrentProcess()
        Dim folder As String = InstallDir.TrimEnd(Path.DirectorySeparatorChar) & Path.DirectorySeparatorChar
        ' The second and third names are a version being replaced or tried out by the self-update.
        For Each name In New String() {"PrintBill", "PrintBill.old", "PrintBill.new"}
            For Each p In Process.GetProcessesByName(name)
                Try
                    If p.Id = me_.Id OrElse p.SessionId <> me_.SessionId Then Continue For
                    If p.MainModule.FileName.StartsWith(folder, StringComparison.OrdinalIgnoreCase) Then result.Add(p)
                Catch
                    ' Gone already, or it belongs to somebody else: not ours to close.
                End Try
            Next
        Next
        Return result
    End Function

    ''' <summary>Copies the program file, trying again for a few seconds while Windows is still letting go of the old one.</summary>
    Private Shared Sub CopyWithRetry(source As String, target As String)
        For attempt As Integer = 1 To 12
            Try
                File.Copy(source, target, True)
                Return
            Catch ex As IOException When attempt < 12
                Threading.Thread.Sleep(500)
            Catch ex As UnauthorizedAccessException When attempt < 12
                Threading.Thread.Sleep(500)
            End Try
        Next
    End Sub
End Class
