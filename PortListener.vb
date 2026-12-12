Option Strict On
Option Explicit On

Imports System
Imports System.Diagnostics
Imports System.IO
Imports System.Net
Imports System.Net.Sockets
Imports System.Threading

''' <summary>
''' Receives print jobs from the Billing Printer entry. Windows sends each job to
''' 127.0.0.1 on the listening port; the data is written to the hold folder untouched.
''' Only connections from this PC are accepted.
''' </summary>
Public NotInheritable Class PortListener
    Implements IDisposable

    ''' <summary>A complete job is on disk and waiting. Raised on a background thread.</summary>
    Public Event JobReceived(job As HeldJob)
    ''' <summary>A job was dropped part-way (Windows will send it again). Raised on a background thread.</summary>
    Public Event ReceiveFailed(message As String)
    ''' <summary>
    ''' The listening socket itself has stopped working (not a single connection): this listener has closed
    ''' and a new one has to be started. Raised on a background thread.
    ''' </summary>
    Public Event Faulted(message As String)

    ''' <summary>This many failures in a row to take a connection mean the socket is no longer usable.</summary>
    Private Const MaxAcceptFailures As Integer = 15

    ''' <summary>Optional: asks Windows about the job currently printing on the Billing Printer.</summary>
    Public Property Probe As Func(Of WindowsJobInfo)

    ''' <summary>No data for this long means the connection is dead.</summary>
    Public Property IdleTimeoutMs As Integer = 300000

    ''' <summary>
    ''' A caller that has connected but sent nothing at all for this long is let go as soon as somebody else is
    ''' waiting to be heard. Jobs arrive one at a time, so without it something on this PC that merely opens the
    ''' port and keeps it open (a scanner, say) would keep a print job waiting for the full idle time. With nobody
    ''' waiting behind it a silent caller keeps its connection for the idle time: a job that is only slow to begin
    ''' is never cut off (Windows sends its jobs one after the other, so nothing waits behind such a job).
    ''' </summary>
    Public Property FirstByteTimeoutMs As Integer = 30000

    ''' <summary>How often Windows is asked about the job while it is arriving.</summary>
    Public Property ProbeIntervalMs As Integer = 250

    Private ReadOnly _port As Integer
    Private ReadOnly _queue As HoldQueue
    Private _listener As TcpListener
    Private _thread As Thread
    Private _current As TcpClient
    Private _stopping As Boolean

    Public Sub New(port As Integer, queue As HoldQueue)
        _port = port
        _queue = queue
    End Sub

    ''' <summary>The port actually bound (useful when 0 was requested).</summary>
    Public ReadOnly Property ActualPort As Integer
        Get
            If _listener Is Nothing Then Return _port
            Return DirectCast(_listener.LocalEndpoint, IPEndPoint).Port
        End Get
    End Property

    Public ReadOnly Property IsRunning As Boolean
        Get
            Return _listener IsNot Nothing AndAlso Not _stopping
        End Get
    End Property

    ''' <summary>Starts listening. Throws InvalidOperationException if the port cannot be opened.</summary>
    Public Sub Start()
        If _listener IsNot Nothing Then Return
        Dim l As New TcpListener(IPAddress.Loopback, _port)
        Try
            l.ExclusiveAddressUse = True
        Catch
            ' Not supported everywhere; the bind below still fails if the port is taken.
        End Try
        Try
            l.Start()
        Catch ex As SocketException
            Throw New InvalidOperationException("Port " & _port.ToString() & " on this PC is already in use by another program (" & ex.Message & ").", ex)
        End Try
        KeepToThisProgram(Function() l.Server)
        _listener = l
        _stopping = False
        _thread = New Thread(AddressOf AcceptLoop) With {.IsBackground = True, .Name = "PrintBill listener"}
        _thread.Start()
    End Sub

    Public Sub [Stop]()
        _stopping = True
        Dim l As TcpListener = _listener
        _listener = Nothing
        If l IsNot Nothing Then
            Try
                l.Stop()
            Catch
            End Try
        End If
        Dim c As TcpClient = _current
        If c IsNot Nothing Then
            Try
                c.Close()
            Catch
            End Try
        End If
    End Sub

    <Runtime.InteropServices.DllImport("kernel32.dll", SetLastError:=True)>
    Private Shared Function SetHandleInformation(handle As IntPtr, mask As UInteger, flags As UInteger) As Boolean
    End Function

    ''' <summary>
    ''' Stops Windows from handing this socket to programs PrintBill starts. Otherwise such a program keeps the
    ''' port (or a print job's connection) open after PrintBill itself has closed it.
    ''' </summary>
    Private Shared Sub KeepToThisProgram(socket As Func(Of Socket))
        Const HandleFlagInherit As UInteger = 1
        Try
            SetHandleInformation(socket().Handle, HandleFlagInherit, 0)
        Catch
            ' Not Windows, or not allowed: the fresh start after an update covers the case that matters.
        End Try
    End Sub

    Private Sub AcceptLoop()
        Dim l As TcpListener = _listener
        Dim failures As Integer = 0
        Do While Not _stopping AndAlso l IsNot Nothing
            Dim client As TcpClient
            Try
                client = l.AcceptTcpClient()
                failures = 0
            Catch ex As Exception
                If _stopping Then Exit Do
                failures += 1
                If failures >= MaxAcceptFailures Then
                    ' The socket is dead (not just one caller): say so and stop, so that a fresh listener is started
                    ' instead of PrintBill looking as if it were receiving while nothing can reach it.
                    [Stop]()
                    RaiseEvent Faulted("The port for print jobs stopped answering (" & ex.Message & ").")
                    Exit Do
                End If
                Thread.Sleep(200)
                Continue Do
            End Try
            Try
                KeepToThisProgram(Function() client.Client)
                _current = client
                Receive(client)
            Catch ex As Exception
                If Not _stopping Then RaiseEvent ReceiveFailed(ex.Message)
            Finally
                _current = Nothing
                Try
                    client.Close()
                Catch
                End Try
            End Try
        Loop
    End Sub

    ''' <summary>True while a print job is arriving.</summary>
    Public ReadOnly Property IsReceiving As Boolean
        Get
            Return _current IsNot Nothing
        End Get
    End Property

    Private Sub Receive(client As TcpClient)
        Dim job As HeldJob = _queue.NewJob()
        Dim partPath As String = HoldQueue.PartialPath(job)
        Dim total As Long = 0
        Dim complete As Boolean = False
        Dim probeClock As Stopwatch = Nothing
        Dim windowsJobId As Integer = 0

        client.ReceiveTimeout = Math.Max(1, IdleTimeoutMs)
        Try
            ' Nothing is written down for a caller that is let go without having said anything.
            If Not WaitForFirstByte(client) Then Return
            Using ns As NetworkStream = client.GetStream()
                Using fs As New FileStream(partPath, FileMode.Create, FileAccess.Write, FileShare.Read, 65536)
                    Dim buffer(65535) As Byte
                    Do
                        Dim n As Integer = ns.Read(buffer, 0, buffer.Length)
                        If n <= 0 Then
                            complete = True
                            Exit Do
                        End If
                        fs.Write(buffer, 0, n)
                        total += n
                        ' The job is in the Windows queue while it arrives. Windows' page count can
                        ' still be climbing at first, so keep asking and keep the highest answer.
                        If probeClock Is Nothing Then
                            probeClock = Stopwatch.StartNew()
                            MergeProbe(job, windowsJobId)
                        ElseIf probeClock.ElapsedMilliseconds >= ProbeIntervalMs Then
                            probeClock.Restart()
                            MergeProbe(job, windowsJobId)
                        End If
                    Loop
                End Using
            End Using
        Catch ex As Exception
            ' A broken or stalled connection: Windows keeps the job and sends it again from the start.
            TryDelete(partPath)
            If total > 0 AndAlso Not _stopping Then
                RaiseEvent ReceiveFailed("A print job stopped arriving part-way and was dropped (" & ex.Message & "). Windows will send it again.")
            End If
            Return
        End Try

        If Not complete OrElse total = 0 Then
            TryDelete(partPath)
            Return
        End If

        MergeProbe(job, windowsJobId)
        ' Windows has handed the whole job over and will not send it again, so from here on nothing may
        ' make PrintBill lose it or keep quiet about it.
        If Not MoveIntoPlace(partPath, job.DataPath) Then
            TryDelete(partPath)
            Throw New IOException("A print job arrived but could not be kept (the hold folder would not take the file). Please print it again.")
        End If
        job.Bytes = total
        job.ReceivedAt = DateTime.Now
        Try
            job.Analysis = JobAnalyzer.Analyze(job.DataPath)
            If String.IsNullOrWhiteSpace(job.Owner) AndAlso job.Analysis IsNot Nothing Then job.Owner = job.Analysis.UserName
        Catch
            ' Reading the pages out of the job is a convenience; the prompt then asks for them.
        End Try
        Try
            _queue.SaveInfo(job)
        Catch
            ' Only the document name for a later restart is lost; the job itself is on disk.
        End Try
        RaiseEvent JobReceived(job)
    End Sub

    ''' <summary>
    ''' Waits until a caller has sent something or has hung up (True: reading it then says which). False when
    ''' the caller is to be let go without having said anything: it has been silent for the whole idle time, or
    ''' for FirstByteTimeoutMs while somebody else is waiting to be heard.
    ''' </summary>
    Private Function WaitForFirstByte(client As TcpClient) As Boolean
        Dim silent As Stopwatch = Stopwatch.StartNew()
        Do
            If client.Client.Poll(200000, SelectMode.SelectRead) Then Return True
            If _stopping Then Return False
            If silent.ElapsedMilliseconds >= IdleTimeoutMs Then Return False
            If silent.ElapsedMilliseconds >= FirstByteTimeoutMs AndAlso SomebodyElseWaiting() Then Return False
        Loop
    End Function

    ''' <summary>True when another caller has connected and is waiting for the one being heard to finish.</summary>
    Private Function SomebodyElseWaiting() As Boolean
        Try
            Dim l As TcpListener = _listener
            Return l IsNot Nothing AndAlso l.Pending()
        Catch
            Return False
        End Try
    End Function

    ''' <summary>
    ''' Gives a received job its final name. Tried for three seconds, because a virus scanner looking at the
    ''' file that was just written can hold it for a moment.
    ''' </summary>
    Private Shared Function MoveIntoPlace(partPath As String, dataPath As String) As Boolean
        For attempt As Integer = 1 To 15
            Try
                File.Move(partPath, dataPath)
                Return True
            Catch ex As IOException
                Thread.Sleep(200)
            Catch ex As UnauthorizedAccessException
                Thread.Sleep(200)
            End Try
        Next
        Return False
    End Function

    ''' <summary>
    ''' Adds what Windows currently says about the job. windowsJobId remembers which Windows job
    ''' this is, so an answer about the next job in the queue is never mixed in.
    ''' </summary>
    Private Sub MergeProbe(job As HeldJob, ByRef windowsJobId As Integer)
        Dim p As Func(Of WindowsJobInfo) = Probe
        If p Is Nothing Then Return
        Try
            Dim info As WindowsJobInfo = p()
            If info Is Nothing Then Return
            If info.JobId <> 0 Then
                If windowsJobId = 0 Then
                    windowsJobId = info.JobId
                ElseIf info.JobId <> windowsJobId Then
                    Return
                End If
            End If
            If String.IsNullOrWhiteSpace(job.Document) Then job.Document = If(info.Document, "")
            If String.IsNullOrWhiteSpace(job.Owner) Then job.Owner = If(info.Owner, "")
            job.WindowsPages = Math.Max(job.WindowsPages, info.Pages)
            job.WindowsCopies = Math.Max(job.WindowsCopies, Math.Max(1, info.Copies))
            If Not job.WindowsColor.HasValue Then job.WindowsColor = info.Color
        Catch
            ' Windows details are a convenience; the job is held regardless.
        End Try
    End Sub

    Private Shared Sub TryDelete(path As String)
        Try
            If File.Exists(path) Then File.Delete(path)
        Catch
        End Try
    End Sub

    Public Sub Dispose() Implements IDisposable.Dispose
        [Stop]()
    End Sub
End Class
