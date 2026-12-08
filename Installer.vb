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
        If options.DriverFrom IsNot Nothing Then
            driverSource = Spooler.GetDetails(options.DriverFrom)
            If driverSource Is Nothing OrElse String.IsNullOrEmpty(driverSource.Driver) Then
                log.Add("ERROR: There is no installed printer named """ & options.DriverFrom & """ to take the driver from.")
                Dim installed As List(Of String) = Spooler.InstalledPrinters()
                log.Add(If(installed.Count = 0, "No printers are installed on this PC.", "Printers installed on this PC: " & String.Join("; ", installed)))
                log.Add("Nothing was changed.")
                Return 2
            End If
        End If

        ' A copy that is running would keep the old settings and lock the program file.
        If InstanceSignal.Send(InstanceSignal.CommandStop) Then
            log.Add("Stopped the copy of PrintBill that was running.")
            WaitForOtherCopyToClose(15000)
        End If

        Directory.CreateDirectory(AppPaths.DataDir)
        Dim settings As AppSettings
        Using store As New Store(AppPaths.DatabasePath)
            settings = store.LoadSettings()
            options.ApplyTo(settings)
            If options.Token IsNot Nothing Then settings.UpdateToken = Updater.Protect(options.Token)
            store.SaveSettings(settings)
        End Using
        log.Add("Real printer: " & If(settings.IsConfigured, settings.TargetDescription, "(not set - open Settings to choose one)"))
        log.Add("Price per page: Black & White " & settings.PriceBw.ToString("0.00##", Globalization.CultureInfo.InvariantCulture) &
                ", Color " & settings.PriceColor.ToString("0.00##", Globalization.CultureInfo.InvariantCulture))
        log.Add("Updates: " & If(settings.UpdateAuto, "automatic", "off") & " from " & settings.UpdateRepo &
                If(settings.UpdateToken.Length > 0, " (access token saved)", " (no access token)"))

        Directory.CreateDirectory(InstallDir)
        If Not IsRunningInstalledCopy Then File.Copy(CurrentExe, InstalledExe, True)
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

    ''' <summary>Waits until no other copy of PrintBill holds the single-instance lock (or the time is up).</summary>
    Private Shared Sub WaitForOtherCopyToClose(timeoutMs As Integer)
        Dim waited As Stopwatch = Stopwatch.StartNew()
        Do While waited.ElapsedMilliseconds < timeoutMs
            Dim createdNew As Boolean
            Using probe As New Threading.Mutex(True, "PrintBill.SingleInstance", createdNew)
                If createdNew Then
                    probe.ReleaseMutex()
                    Return
                End If
            End Using
            Threading.Thread.Sleep(250)
        Loop
    End Sub
End Class
