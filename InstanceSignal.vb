Option Strict On
Option Explicit On

Imports System
Imports System.Diagnostics
Imports System.IO
Imports System.IO.Pipes
Imports System.Runtime.InteropServices
Imports System.Security.AccessControl
Imports System.Security.Principal
Imports System.Text
Imports System.Threading

''' <summary>
''' Lets a second launch of PrintBill (the desktop icon, the Start Menu) talk to the copy
''' that is already running, so it can open the Print Log instead of starting twice.
''' </summary>
Public NotInheritable Class InstanceSignal
    Implements IDisposable

    Public Const CommandShowLog As String = "log"
    Public Const CommandStop As String = "stop"
    ''' <summary>Open the Check Printing window.</summary>
    Public Const CommandCheck As String = "check"

    Private Const LockName As String = "PrintBill.SingleInstance"

    ''' <summary>
    ''' Takes the lock that makes PrintBill run once per signed-in user. createdNew is True when this
    ''' process now owns it, False when another copy does. The lock is opened so that the same person can
    ''' reach it whether or not the other copy was started "as administrator".
    ''' Returns Nothing (createdNew False) when another copy holds it and Windows will not let this one look.
    ''' </summary>
    Public Shared Function TakeLock(ByRef createdNew As Boolean) As Mutex
        Try
            Dim security As New MutexSecurity()
            security.AddAccessRule(New MutexAccessRule(WindowsIdentity.GetCurrent().User, MutexRights.FullControl, AccessControlType.Allow))
            Return New Mutex(True, LockName, createdNew, security)
        Catch ex As UnauthorizedAccessException
            createdNew = False
            Return Nothing
        Catch
            ' No access rules on this system: the plain lock does the same job.
        End Try
        Try
            Return New Mutex(True, LockName, createdNew)
        Catch ex As UnauthorizedAccessException
            createdNew = False
            Return Nothing
        End Try
    End Function

    ''' <summary>True when some other copy of PrintBill holds the lock right now.</summary>
    Public Shared Function IsLockHeld() As Boolean
        Dim createdNew As Boolean
        Dim probe As Mutex = TakeLock(createdNew)
        If probe Is Nothing Then Return True
        Using probe
            If createdNew Then probe.ReleaseMutex()
        End Using
        Return Not createdNew
    End Function

    ''' <summary>
    ''' True when a copy of PrintBill is running in this Windows session (or one is just starting or closing).
    ''' Only looks: unlike IsLockHeld it never holds the lock itself, not even for an instant, so it cannot
    ''' make a copy that starts at the same moment believe another one is already there.
    ''' </summary>
    Public Shared Function IsRunning() As Boolean
        Try
            Dim existing As Mutex = Nothing
            If Not Mutex.TryOpenExisting(LockName, MutexRights.Synchronize, existing) Then Return False
            existing.Dispose()
            Return True
        Catch ex As UnauthorizedAccessException
            ' It exists, and belongs to a copy this one may not look at.
            Return True
        Catch
            ' Opening by name is not available here: fall back to the lock itself.
            Return IsLockHeld()
        End Try
    End Function

    ''' <summary>The pipe later launches talk to, open to the same person at any privilege level.</summary>
    Private Shared Function CreateServer() As NamedPipeServerStream
        Try
            Dim security As New PipeSecurity()
            security.AddAccessRule(New PipeAccessRule(WindowsIdentity.GetCurrent().User,
                                                      PipeAccessRights.ReadWrite Or PipeAccessRights.CreateNewInstance, AccessControlType.Allow))
            Return New NamedPipeServerStream(PipeName, PipeDirection.In, 1, PipeTransmissionMode.Byte, PipeOptions.Asynchronous, 0, 0, security)
        Catch
        End Try
        Try
            Return New NamedPipeServerStream(PipeName, PipeDirection.In, 1, PipeTransmissionMode.Byte, PipeOptions.Asynchronous)
        Catch
            Return New NamedPipeServerStream(PipeName, PipeDirection.In, 1)
        End Try
    End Function

    <DllImport("user32.dll")>
    Private Shared Function AllowSetForegroundWindow(processId As Integer) As Boolean
    End Function

    Private ReadOnly _onCommand As Action(Of String)
    Private ReadOnly _thread As Thread
    Private _stopping As Boolean

    ''' <summary>One pipe per user and Windows session, so signed-in users never reach each other's PrintBill.</summary>
    Private Shared ReadOnly Property PipeName As String
        Get
            Dim session As Integer = 0
            Try
                session = Process.GetCurrentProcess().SessionId
            Catch
            End Try
            Return "PrintBill." & Environment.UserName & "." & session.ToString()
        End Get
    End Property

    ''' <summary>Starts listening for commands from later launches. onCommand runs on a background thread.</summary>
    Public Sub New(onCommand As Action(Of String))
        _onCommand = onCommand
        _thread = New Thread(AddressOf Listen) With {.IsBackground = True, .Name = "PrintBill instance signal"}
        _thread.Start()
    End Sub

    Private Sub Listen()
        Do While Not _stopping
            Try
                Using server As NamedPipeServerStream = CreateServer()
                    server.WaitForConnection()
                    If _stopping Then Exit Do
                    ' A caller that connects and then says nothing must not block everybody after it:
                    ' it gets two seconds, then the pipe is closed and opened again for the next caller.
                    Dim buffer(63) As Byte
                    Dim n As Integer = 0
                    Dim pending As IAsyncResult = server.BeginRead(buffer, 0, buffer.Length, Nothing, Nothing)
                    If pending.AsyncWaitHandle.WaitOne(2000) Then
                        n = server.EndRead(pending)
                    End If
                    Dim command As String = Encoding.ASCII.GetString(buffer, 0, Math.Max(0, n)).Trim()
                    ' Told to stop: from this moment no later launch may be answered, or a PrintBill started right
                    ' after "/stop" would hand over to this copy, which is about to close, and nothing would be left running.
                    If command = CommandStop Then _stopping = True
                    If command.Length > 0 Then _onCommand(command)
                End Using
            Catch
                If _stopping Then Exit Do
                Thread.Sleep(500)
            End Try
        Loop
    End Sub

    ''' <summary>
    ''' Sends a command to the running copy. Returns False when no copy is running (or it did not answer in time).
    ''' </summary>
    ''' <param name="patienceMs">How long to wait for the running copy to become free to listen.</param>
    Public Shared Function Send(command As String, Optional patienceMs As Integer = 400) As Boolean
        Try
            Using client As New NamedPipeClientStream(".", PipeName, PipeDirection.Out)
                client.Connect(patienceMs)
                Try
                    ' Let the running copy bring its window to the front.
                    AllowSetForegroundWindow(-1)
                Catch
                End Try
                Dim bytes() As Byte = Encoding.ASCII.GetBytes(command)
                client.Write(bytes, 0, bytes.Length)
                client.Flush()
            End Using
            Return True
        Catch
            Return False
        End Try
    End Function

    Public Sub Dispose() Implements IDisposable.Dispose
        ' Already stopped listening (it was told to stop): nobody to unblock.
        If _stopping Then Return
        _stopping = True
        ' Unblock the waiting thread so it can finish.
        Send("")
    End Sub
End Class
