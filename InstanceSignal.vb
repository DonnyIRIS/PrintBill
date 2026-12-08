Option Strict On
Option Explicit On

Imports System
Imports System.Diagnostics
Imports System.IO
Imports System.IO.Pipes
Imports System.Runtime.InteropServices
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
                Using server As New NamedPipeServerStream(PipeName, PipeDirection.In, 1)
                    server.WaitForConnection()
                    If _stopping Then Exit Do
                    Dim buffer(63) As Byte
                    Dim n As Integer = server.Read(buffer, 0, buffer.Length)
                    Dim command As String = Encoding.ASCII.GetString(buffer, 0, Math.Max(0, n)).Trim()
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
    Public Shared Function Send(command As String) As Boolean
        Try
            Using client As New NamedPipeClientStream(".", PipeName, PipeDirection.Out)
                client.Connect(400)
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
        _stopping = True
        ' Unblock the waiting thread so it can finish.
        Send("")
    End Sub
End Class
