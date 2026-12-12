Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Windows.Forms

''' <summary>
''' What PrintBill does when something goes wrong that nothing else caught.
'''
''' On the screen side (a window, a timer) the problem is written to the activity log and said once in a
''' note near the clock; PrintBill carries on. Anywhere else Windows ends the program, so the problem is written down and
''' PrintBill starts itself again, unless it has already done so three times in the last ten minutes.
''' </summary>
Public NotInheritable Class CrashGuard

    Private Sub New()
    End Sub

    ''' <summary>What a copy that is ending starts the next one with.</summary>
    Public Const RecoverSwitch As String = "/recover"

    ''' <summary>Restarts within this many minutes count towards the limit.</summary>
    Public Const WindowMinutes As Integer = 10
    ''' <summary>After this many restarts within the window PrintBill stays stopped, so a fault that repeats cannot loop.</summary>
    Public Const MaxRestarts As Integer = 3

    Private Shared _lastShown As DateTime = DateTime.MinValue

    ''' <summary>
    ''' How a problem is said on screen: set by the running PrintBill to a note near the clock. A note does not
    ''' wait for anybody, so PrintBill goes on asking about print jobs whether or not someone has read it.
    ''' </summary>
    Public Shared Property Tell As Action(Of String)

    Private Shared ReadOnly Property RestartsPath As String
        Get
            Return Path.Combine(AppPaths.DataDir, "restarts.txt")
        End Get
    End Property

    ''' <summary>One line saying what went wrong and where, for the activity log.</summary>
    Public Shared Function Describe(ex As Exception) As String
        If ex Is Nothing Then Return "an unknown problem"
        Dim where As String = ""
        Try
            Dim trace As String = If(ex.StackTrace, "")
            Dim first As String = trace.Split({ControlChars.Cr, ControlChars.Lf}, StringSplitOptions.RemoveEmptyEntries).
                Select(Function(line) line.Trim()).FirstOrDefault(Function(line) line.Contains("PrintBill"))
            If Not String.IsNullOrEmpty(first) Then where = " [" & If(first.Length > 160, first.Substring(0, 160), first) & "]"
        Catch
        End Try
        Return ex.GetType().Name & ": " & ex.Message & where
    End Function

    ''' <summary>
    ''' A problem in a window or a timer. Written down every time; said on screen at most once a minute (a timer
    ''' that fails every few seconds must not bury the screen in notes). It is a note, not a message that has to
    ''' be answered: a message would stand in the way of the next billing prompt until somebody pressed OK.
    ''' </summary>
    Public Shared Sub OnScreenProblem(ex As Exception)
        ActivityLog.Add("Problem: " & Describe(ex))
        If (DateTime.Now - _lastShown).TotalSeconds < 60 Then Return
        _lastShown = DateTime.Now
        Try
            Dim say As Action(Of String) = Tell
            If say IsNot Nothing Then
                say("PrintBill ran into a problem: " & If(ex Is Nothing, "unknown", ex.Message) &
                    " It is still running, and held print jobs are safe. If this keeps happening, open Check Printing from the PrintBill icon and send its report.")
            End If
        Catch
        End Try
    End Sub

    ''' <summary>
    ''' A problem outside the windows: Windows is about to end PrintBill. It is written down, a fresh copy is
    ''' started (it waits for this one to be gone), and this copy ends at once without Windows' own crash window.
    ''' </summary>
    Public Shared Sub OnFatalProblem(ex As Exception)
        Try
            ActivityLog.Add("PrintBill stopped unexpectedly: " & Describe(ex))
            If MayRestart(DateTime.Now) Then
                Dim exe As String = Process.GetCurrentProcess().MainModule.FileName
                Dim started As Process = Process.Start(New ProcessStartInfo(exe, RecoverSwitch) With {.UseShellExecute = True, .WorkingDirectory = Path.GetDirectoryName(exe)})
                If started IsNot Nothing Then started.Dispose()
            Else
                ActivityLog.Add("PrintBill has stopped " & MaxRestarts.ToString() & " times within " & WindowMinutes.ToString() & " minutes and is not starting itself again. Start it from the PrintBill Log icon.")
            End If
        Catch
        End Try
        Environment.Exit(1)
    End Sub

    ''' <summary>
    ''' Notes this restart and says whether it is allowed: at most MaxRestarts within WindowMinutes.
    ''' </summary>
    Public Shared Function MayRestart(now As DateTime) As Boolean
        Dim recent As New List(Of DateTime)()
        Try
            If File.Exists(RestartsPath) Then recent = RecentRestarts(File.ReadAllLines(RestartsPath), now)
        Catch
        End Try
        If recent.Count >= MaxRestarts Then Return False
        recent.Add(now)
        Try
            Directory.CreateDirectory(AppPaths.DataDir)
            File.WriteAllLines(RestartsPath, recent.Select(Function(t) t.ToString("o", CultureInfo.InvariantCulture)))
        Catch
        End Try
        Return True
    End Function

    ''' <summary>
    ''' Forgets the restarts noted so far. Used when the version they belonged to has been taken out again: the
    ''' version that was put back starts with a clean slate.
    ''' </summary>
    Public Shared Sub Forget()
        Try
            If File.Exists(RestartsPath) Then File.Delete(RestartsPath)
        Catch
        End Try
    End Sub

    ''' <summary>The restart times in the file that are still within the window (unreadable lines are ignored).</summary>
    Public Shared Function RecentRestarts(lines As IEnumerable(Of String), now As DateTime) As List(Of DateTime)
        Dim recent As New List(Of DateTime)()
        For Each line In lines
            Dim at As DateTime
            If Not DateTime.TryParse(line, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, at) Then Continue For
            Dim age As TimeSpan = now - at
            If age >= TimeSpan.Zero AndAlso age < TimeSpan.FromMinutes(WindowMinutes) Then recent.Add(at)
        Next
        Return recent
    End Function
End Class
