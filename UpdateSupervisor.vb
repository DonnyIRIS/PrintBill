Option Strict On
Option Explicit On

Imports System
Imports System.Diagnostics
Imports System.IO
Imports System.Runtime.InteropServices
Imports System.Threading

''' <summary>
''' The safety net under the self-update. The version being replaced does not simply end after putting the
''' new one in its place: with its windows, its port and its lock given up, it waits for the new version to
''' say "I am up" (the new version writes that a few seconds after it has started). If that does not come,
''' the new version is closed, the previous one is put back and started again, and that new version is not
''' taken again on this PC by itself. So a release that cannot start on a PC costs that PC a minute or two,
''' not its printing until somebody comes by.
''' </summary>
Public NotInheritable Class UpdateSupervisor

    Private Sub New()
    End Sub

    ''' <summary>What the previous version is started with after it was put back.</summary>
    Public Const RolledBackSwitch As String = "/rolledback"

    ''' <summary>How long the new version gets to say it is up. Counted in time the PC is awake.</summary>
    Public Const WaitSeconds As Integer = 90

    ''' <summary>How long after it started a version says "I am up".</summary>
    Public Const ConfirmAfterMs As Integer = 8000

    <DllImport("user32.dll")>
    Private Shared Function GetSystemMetrics(index As Integer) As Integer
    End Function

    ''' <summary>True while Windows is shutting down or signing this person out.</summary>
    Private Shared Function SessionIsEnding() As Boolean
        Const ShuttingDown As Integer = &H2000
        Try
            Return GetSystemMetrics(ShuttingDown) <> 0
        Catch
            Return False
        End Try
    End Function

    ''' <summary>Written by every copy of PrintBill a few seconds after it has started and is running normally.</summary>
    Public Shared Sub ConfirmStarted()
        Try
            Directory.CreateDirectory(AppPaths.DataDir)
            File.WriteAllText(Updater.StartedPath, UpdateSafety.StartedLine(Updater.CurrentVersion, Process.GetCurrentProcess().Id, DateTime.UtcNow))
        Catch
            ' Without the line an update is taken back; the previous version then simply carries on.
        End Try
    End Sub

    ''' <summary>True when the given version has said it is up since the line was last cleared.</summary>
    Public Shared Function HasConfirmed(version As Version) As Boolean
        Try
            If Not File.Exists(Updater.StartedPath) Then Return False
            Return UpdateSafety.Confirms(File.ReadAllText(Updater.StartedPath), version)
        Catch
            ' Being written this instant: look again in a moment.
            Return False
        End Try
    End Function

    ''' <summary>
    ''' Called by the version that has just been replaced, after it has closed everything. Returns when the new
    ''' version has said it is up, or after putting this version back because it did not.
    ''' </summary>
    Public Shared Sub Watch(newVersion As Version)
        Watch(newVersion, WaitSeconds)
    End Sub

    Public Shared Sub Watch(newVersion As Version, waitSeconds As Integer)
        Try
            ' Sleeping does not count the time a PC spends asleep, so a laptop that is closed in this
            ' moment is not mistaken for a version that failed to start.
            For tick As Integer = 1 To waitSeconds * 2
                Thread.Sleep(500)
                If HasConfirmed(newVersion) Then
                    ActivityLog.Add("Update: version " & newVersion.ToString(3) & " started properly.")
                    Return
                End If
            Next
            ' Signing out or shutting down ends every program: that says nothing about the new version.
            If SessionIsEnding() Then Return
            RollBack(newVersion, waitSeconds)
        Catch ex As Exception
            Try
                ActivityLog.Add("Update: watching version " & newVersion.ToString(3) & " start failed (" & ex.Message & ").")
            Catch
            End Try
        End Try
    End Sub

    ''' <summary>Closes the new version, puts the previous program file back in its place and starts it.</summary>
    Private Shared Sub RollBack(newVersion As Version, waitedSeconds As Integer)
        Dim exe As String = Installer.InstalledExe
        ActivityLog.Add("Update: version " & newVersion.ToString(3) & " did not start properly within " & waitedSeconds.ToString() &
                        " seconds. Going back to version " & Updater.CurrentVersion.ToString(3) & ".")

        ' Whatever is running of the new version (it may be stuck, or starting over and over) is closed.
        For Each p In Installer.InstalledCopiesRunning()
            Try
                p.Kill()
                p.WaitForExit(10000)
            Catch
                ' Gone by itself in the meantime.
            End Try
        Next

        ' The new version's file is moved aside, this version's file goes back under the usual name.
        Dim problem As String = UpdateSafety.PutBack(exe, Updater.PreviousPath, Updater.BadPath)
        If problem.Length > 0 Then
            ActivityLog.Add("Update: version " & Updater.CurrentVersion.ToString(3) & " could not be put back: " & problem & ".")
            Return
        End If

        Updater.SetSkipped(newVersion)
        ActivityLog.Add("Update: version " & Updater.CurrentVersion.ToString(3) & " was put back. Version " & newVersion.ToString(3) &
                        " will not be installed on this PC again by itself; a later version will be.")
        Try
            ' Through Windows itself, so the fresh copy is handed nothing this one has open.
            Dim started As Process = Process.Start(New ProcessStartInfo(exe, RolledBackSwitch) With {.UseShellExecute = True, .WorkingDirectory = Installer.InstallDir})
            If started IsNot Nothing Then started.Dispose()
        Catch ex As Exception
            ActivityLog.Add("Update: the previous version could not be started again (" & ex.Message & "). It starts at the next sign-in.")
        End Try
    End Sub
End Class
