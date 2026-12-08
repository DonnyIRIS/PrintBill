Option Strict On
Option Explicit On

Imports System
Imports System.Diagnostics
Imports System.IO
Imports System.Net.Sockets

''' <summary>Releases a held job to a network printer, byte for byte.</summary>
Public NotInheritable Class Forwarder

    Private Sub New()
    End Sub

    ''' <summary>
    ''' Sends the file to host:port (a printer's raw printing port, normally 9100).
    ''' Throws IOException with a plain message when the printer cannot be reached or the send fails.
    ''' progress receives (bytes sent, total bytes).
    ''' </summary>
    Public Shared Sub SendToIp(host As String, port As Integer, dataPath As String, progress As Action(Of Long, Long))
        Dim total As Long = New FileInfo(dataPath).Length
        Dim client As New TcpClient()
        Try
            Try
                Dim ar As IAsyncResult = client.BeginConnect(host, port, Nothing, Nothing)
                If Not ar.AsyncWaitHandle.WaitOne(10000) Then
                    Throw New IOException("The printer at " & host & ":" & port.ToString() & " did not answer within 10 seconds.")
                End If
                client.EndConnect(ar)
            Catch ex As SocketException
                Throw New IOException("Could not connect to the printer at " & host & ":" & port.ToString() & " (" & ex.Message & ").", ex)
            End Try

            client.SendTimeout = 600000
            client.NoDelay = True
            Dim ns As NetworkStream = client.GetStream()
            Dim sent As Long = 0
            Try
                Using fs As New FileStream(dataPath, FileMode.Open, FileAccess.Read, FileShare.Read, 65536)
                    Dim buffer(65535) As Byte
                    Do
                        Dim n As Integer = fs.Read(buffer, 0, buffer.Length)
                        If n <= 0 Then Exit Do
                        ns.Write(buffer, 0, n)
                        sent += n
                        If progress IsNot Nothing Then progress(sent, total)
                    Loop
                End Using
                ns.Flush()

                ' Say "that is everything", then give the printer a moment to take the tail end
                ' before the connection is closed.
                client.Client.Shutdown(SocketShutdown.Send)
                client.ReceiveTimeout = 3000
                Dim watch As Stopwatch = Stopwatch.StartNew()
                Dim sink(1023) As Byte
                Try
                    Do While watch.ElapsedMilliseconds < 15000
                        If ns.Read(sink, 0, sink.Length) <= 0 Then Exit Do
                    Loop
                Catch
                    ' The printer keeping quiet or closing abruptly after a full send is normal.
                End Try
            Catch ex As IOException
                Throw New IOException("The connection to the printer was lost after " & sent.ToString("N0") & " of " & total.ToString("N0") & " bytes (" & ex.Message & ").", ex)
            Catch ex As SocketException
                Throw New IOException("The connection to the printer was lost after " & sent.ToString("N0") & " of " & total.ToString("N0") & " bytes (" & ex.Message & ").", ex)
            End Try
        Finally
            Try
                client.Close()
            Catch
            End Try
        End Try
    End Sub
End Class
