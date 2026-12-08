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
End Class
