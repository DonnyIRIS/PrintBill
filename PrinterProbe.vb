Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Net
Imports System.Net.Sockets

''' <summary>
''' Asks a network printer how it is: whether its printing port takes a connection, and what it says about
''' itself (paper, toner, doors, jams) when it answers the standard status question, SNMP.
''' Nothing is printed and nothing on the printer is changed.
''' </summary>
Public NotInheritable Class PrinterProbe

    Private Sub New()
    End Sub

    ''' <summary>The port printers answer status questions on. Settable so the tests can stand in for a printer.</summary>
    Public Shared Property SnmpPort As Integer = 161

    ''' <param name="connectTimeoutMs">How long to wait for the printing port.</param>
    ''' <param name="statusTimeoutMs">How long to wait for the answers to the status questions.</param>
    Public Shared Function Ask(host As String, port As Integer, Optional connectTimeoutMs As Integer = 4000, Optional statusTimeoutMs As Integer = 1500) As PrinterAnswer
        Dim answer As New PrinterAnswer() With {.Host = If(host, "").Trim(), .Port = port}
        If answer.Host.Length = 0 Then
            answer.ConnectProblem = "No address has been set."
            Return answer
        End If
        Connect(answer, connectTimeoutMs)
        Try
            AskStatus(answer, statusTimeoutMs)
        Catch
            ' No status is not a failure; many printers have it switched off.
        End Try
        Return answer
    End Function

    Private Shared Sub Connect(answer As PrinterAnswer, timeoutMs As Integer)
        Dim watch As Stopwatch = Stopwatch.StartNew()
        Dim client As New TcpClient()
        Try
            Dim pending As IAsyncResult = client.BeginConnect(answer.Host, answer.Port, Nothing, Nothing)
            If Not pending.AsyncWaitHandle.WaitOne(timeoutMs) Then
                answer.ConnectProblem = "It did not answer within " & (timeoutMs \ 1000).ToString() & " seconds."
                Return
            End If
            client.EndConnect(pending)
            answer.Reachable = True
            answer.ConnectMs = CInt(watch.ElapsedMilliseconds)
        Catch ex As SocketException
            answer.ConnectProblem = Explain(ex, answer)
        Catch ex As Exception
            answer.ConnectProblem = ex.Message
        Finally
            Try
                client.Close()
            Catch
            End Try
        End Try
    End Sub

    Private Shared Function Explain(ex As SocketException, answer As PrinterAnswer) As String
        Select Case ex.SocketErrorCode
            Case SocketError.ConnectionRefused
                answer.Refused = True
                Return "Something at that address answered, but it refused a connection on the printing port " & answer.Port.ToString() & "."
            Case SocketError.HostNotFound, SocketError.NoData, SocketError.TryAgain
                Return "The name """ & answer.Host & """ could not be found on the network."
            Case SocketError.NetworkUnreachable, SocketError.HostUnreachable, SocketError.NetworkDown
                Return "This PC has no way to reach that address. Is the PC connected to the office network?"
            Case SocketError.TimedOut
                Return "It did not answer."
        End Select
        Return ex.Message
    End Function

    Private Shared Sub AskStatus(answer As PrinterAnswer, timeoutMs As Integer)
        Dim addresses As IPAddress() = Dns.GetHostAddresses(answer.Host)
        Dim address As IPAddress = Nothing
        For Each candidate In addresses
            If candidate.AddressFamily = AddressFamily.InterNetwork Then
                address = candidate
                Exit For
            End If
        Next
        If address Is Nothing AndAlso addresses.Length > 0 Then address = addresses(0)
        If address Is Nothing Then Return

        Dim questions As New Dictionary(Of Integer, String) From {
            {101, PrintHealth.OidDescription}, {102, PrintHealth.OidDeviceStatus}, {103, PrintHealth.OidPrinterStatus},
            {104, PrintHealth.OidErrorState}, {105, PrintHealth.OidDisplay}}
        Using udp As New UdpClient(address.AddressFamily)
            Dim target As New IPEndPoint(address, SnmpPort)
            For Each question In questions
                Dim packet As Byte() = PrintHealth.SnmpGet("public", question.Key, question.Value)
                udp.Send(packet, packet.Length, target)
            Next
            Dim watch As Stopwatch = Stopwatch.StartNew()
            Dim open As New HashSet(Of Integer)(questions.Keys)
            Do While open.Count > 0
                Dim left As Integer = timeoutMs - CInt(watch.ElapsedMilliseconds)
                If left <= 0 Then Exit Do
                udp.Client.ReceiveTimeout = left
                Dim from As IPEndPoint = Nothing
                Dim data As Byte()
                Try
                    data = udp.Receive(from)
                Catch ex As SocketException
                    ' Timed out, or the machine said nothing listens there.
                    Exit Do
                End Try
                Dim reply As PrintHealth.SnmpReply = PrintHealth.SnmpParse(data)
                If reply Is Nothing OrElse Not open.Remove(reply.RequestId) Then Continue Do
                answer.Answered = True
                If Not reply.HasValue Then Continue Do
                Select Case reply.RequestId
                    Case 101
                        answer.Description = Shorten(reply.Text, 90)
                    Case 102
                        If reply.IsNumber Then answer.DeviceState = CInt(Math.Max(0, Math.Min(99, reply.Number)))
                    Case 103
                        If reply.IsNumber Then answer.PrinterState = CInt(Math.Max(0, Math.Min(99, reply.Number)))
                    Case 104
                        PrintHealth.DescribeErrorState(reply.Bytes, answer.Problems, answer.Warnings)
                    Case 105
                        answer.Display = Shorten(reply.Text, 80)
                End Select
            Loop
        End Using
    End Sub

    Private Shared Function Shorten(text As String, max As Integer) As String
        Dim clean As New System.Text.StringBuilder()
        For Each ch In If(text, "")
            clean.Append(If(Char.IsControl(ch), " "c, ch))
        Next
        Dim result As String = clean.ToString().Trim()
        If result.Length > max Then result = result.Substring(0, max - 1) & "…"
        Return result
    End Function

    ''' <summary>The printer's reason in one sentence, for adding to a "could not send" message. "" when it gave none.</summary>
    Public Shared Function ReasonSentence(answer As PrinterAnswer) As String
        If answer Is Nothing Then Return ""
        If answer.Problems.Count > 0 Then
            Return "The printer says: " & String.Join(", ", answer.Problems) & "." & If(answer.Display.Length > 0, " Its screen shows: " & answer.Display & ".", "")
        End If
        If Not answer.Reachable AndAlso answer.Answered Then
            Return "The printer is on the network but is not accepting print jobs right now" & If(answer.Display.Length > 0, " (its screen shows: " & answer.Display & ")", "") & "."
        End If
        If Not answer.Reachable AndAlso answer.Refused Then
            Return "Something is switched on at that address but does not take print jobs: the printer's address may have changed, or network printing is switched off on it."
        End If
        If Not answer.Reachable Then
            Return "Nothing answers at that address at all: the printer is switched off, asleep, unplugged from the network, or has a different address now."
        End If
        If answer.Answered Then Return "The printer itself reports no paper, toner or door problem."
        Return ""
    End Function
End Class
