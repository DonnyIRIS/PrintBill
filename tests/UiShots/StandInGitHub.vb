Option Strict On
Option Explicit On

Imports System
Imports System.IO
Imports System.Net
Imports System.Net.Security
Imports System.Net.Sockets
Imports System.Security.Authentication
Imports System.Security.Cryptography
Imports System.Security.Cryptography.X509Certificates
Imports System.Text
Imports System.Threading

''' <summary>
''' A stand-in for GitHub on the build machine, for one check only: the published release of PrintBill, exactly
''' as it is on the office PCs, is shown a "newest release" that is the build being checked, and has to update
''' itself to it with nobody touching it.
'''
''' The published release only ever asks https://github.com and https://api.github.com. So for the length of
''' that check the build machine's own address book (its hosts file) points those two names at this stand-in,
''' which answers with a certificate made on the spot and trusted on that machine alone. The check undoes both
''' when it is done, and the build machine is thrown away after every run. None of this is part of PrintBill.
''' </summary>
Public Module StandInGitHub

    Private ReadOnly Gate As New Object()

    ''' <summary>
    ''' fakegithub &lt;db, unused&gt; &lt;output file&gt; &lt;certificate: store:THUMBPRINT or pfx:FILE&gt; &lt;port&gt; &lt;owner/name&gt;
    '''            &lt;version&gt; &lt;PrintBill.exe to offer&gt; &lt;stop file&gt; [address the API is asked at]
    ''' Answers three questions and nothing else: which release is the newest (the web page that sends a browser
    ''' on to it), what that release holds (the API), and the program file itself. Each question is noted in the
    ''' output file as "ASKED host METHOD path -> status". What came along with a question is never written down.
    ''' </summary>
    Public Sub Run(outPath As String, certificateSpec As String, port As Integer, repo As String, version As String,
                   exePath As String, stopFile As String, apiBase As String)
        Dim listener As TcpListener
        Dim certificate As X509Certificate2
        Dim program As Byte()
        Dim releaseJson As Byte()
        Dim tag As String = "v" & version
        Try
            certificate = LoadCertificate(certificateSpec)
            program = File.ReadAllBytes(exePath)
            Dim digest As String
            Using sha As SHA256 = SHA256.Create()
                digest = BitConverter.ToString(sha.ComputeHash(program)).Replace("-", "").ToLowerInvariant()
            End Using
            ' The fields PrintBill reads, as GitHub writes them.
            releaseJson = Encoding.UTF8.GetBytes(
                "{""tag_name"":""" & tag & """,""name"":""PrintBill " & tag & """,""draft"":false,""prerelease"":false," &
                """html_url"":""https://github.com/" & repo & "/releases/tag/" & tag & """," &
                """assets"":[{""name"":""PrintBill.exe"",""state"":""uploaded"",""size"":" & program.Length.ToString() & "," &
                """digest"":""sha256:" & digest & """," &
                """url"":""" & apiBase.TrimEnd("/"c) & "/repos/" & repo & "/releases/assets/1""}]}")
            listener = New TcpListener(IPAddress.Loopback, port)
            listener.Start()
        Catch ex As Exception
            Note(outPath, "FAILED " & ex.GetType().Name & ": " & ex.Message)
            Return
        End Try
        Note(outPath, "LISTENING " & port.ToString() & " offering " & tag & " (" & program.Length.ToString() & " bytes)")

        Dim latestPage As String = "/" & repo & "/releases/latest"
        Dim latestApi As String = "/repos/" & repo & "/releases/latest"
        Dim assetApi As String = "/repos/" & repo & "/releases/assets/1"
        Do While Not File.Exists(stopFile)
            If Not listener.Pending() Then
                Thread.Sleep(50)
                Continue Do
            End If
            Dim client As TcpClient = listener.AcceptTcpClient()
            ThreadPool.QueueUserWorkItem(
                Sub(state As Object)
                    Using client
                        Try
                            client.ReceiveTimeout = 15000
                            client.SendTimeout = 60000
                            Using secure As New SslStream(client.GetStream(), False)
                                secure.AuthenticateAsServer(certificate, False, SslProtocols.Tls12, False)
                                Dim head As String = ReadHead(secure)
                                If head.Length = 0 Then Return
                                Dim lines As String() = head.Split({ControlChars.CrLf}, StringSplitOptions.None)
                                Dim first As String() = lines(0).Split(" "c)
                                Dim method As String = first(0).ToUpperInvariant()
                                Dim path As String = If(first.Length > 1, first(1), "")
                                Dim cut As Integer = path.IndexOf("?"c)
                                If cut >= 0 Then path = path.Substring(0, cut)
                                Dim host As String = "?"
                                For Each line In lines
                                    If line.StartsWith("Host:", StringComparison.OrdinalIgnoreCase) Then host = line.Substring(5).Trim()
                                Next
                                Dim bodyWanted As Boolean = method <> "HEAD"
                                Dim status As String
                                If Same(path, latestPage) Then
                                    status = "302 Found"
                                    Respond(secure, status, "Location: https://github.com/" & repo & "/releases/tag/" & tag & ControlChars.CrLf, New Byte() {}, bodyWanted)
                                ElseIf Same(path, latestApi) Then
                                    status = "200 OK"
                                    Respond(secure, status, "Content-Type: application/json; charset=utf-8" & ControlChars.CrLf, releaseJson, bodyWanted)
                                ElseIf Same(path, assetApi) Then
                                    status = "200 OK"
                                    Respond(secure, status, "Content-Type: application/octet-stream" & ControlChars.CrLf, program, bodyWanted)
                                Else
                                    status = "404 Not Found"
                                    Respond(secure, status, "Content-Type: application/json; charset=utf-8" & ControlChars.CrLf,
                                            Encoding.UTF8.GetBytes("{""message"":""Not Found""}"), bodyWanted)
                                End If
                                Note(outPath, "ASKED " & host & " " & method & " " & path & " -> " & status)
                            End Using
                        Catch ex As Exception
                            Note(outPath, "PROBLEM " & ex.GetType().Name & ": " & ex.Message &
                                 If(ex.InnerException Is Nothing, "", " (" & ex.InnerException.Message & ")"))
                        End Try
                    End Using
                End Sub)
        Loop
        listener.Stop()
        Note(outPath, "STOPPED")
    End Sub

    Private Function Same(path As String, expected As String) As Boolean
        Return String.Equals(path.TrimEnd("/"c), expected, StringComparison.OrdinalIgnoreCase)
    End Function

    Private Sub Note(outPath As String, line As String)
        SyncLock Gate
            File.AppendAllText(outPath, line & Environment.NewLine)
        End SyncLock
    End Sub

    ''' <summary>The certificate to answer with: one kept in this machine's own store, or a file (for trying this out).</summary>
    Private Function LoadCertificate(spec As String) As X509Certificate2
        If spec.StartsWith("pfx:", StringComparison.OrdinalIgnoreCase) Then Return New X509Certificate2(spec.Substring(4), "")
        If Not spec.StartsWith("store:", StringComparison.OrdinalIgnoreCase) Then Throw New ArgumentException("The certificate must be given as store:THUMBPRINT or pfx:FILE.")
        Dim thumbprint As String = spec.Substring(6).Replace(" ", "").ToUpperInvariant()
        Dim store As New X509Store(StoreName.My, StoreLocation.LocalMachine)
        store.Open(OpenFlags.ReadOnly)
        Try
            Dim found As X509Certificate2Collection = store.Certificates.Find(X509FindType.FindByThumbprint, thumbprint, False)
            If found.Count = 0 Then Throw New InvalidOperationException("There is no certificate " & thumbprint & " in this machine's store.")
            If Not found(0).HasPrivateKey Then Throw New InvalidOperationException("The certificate " & thumbprint & " has no key with it.")
            Return found(0)
        Finally
            store.Close()
        End Try
    End Function

    ''' <summary>What a caller sends up to the empty line that ends it ("" when it sent nothing or far too much).</summary>
    Private Function ReadHead(stream As Stream) As String
        Dim head As New MemoryStream()
        Dim one(0) As Byte
        Dim ending As Integer = 0
        Do While head.Length < 32768
            If stream.Read(one, 0, 1) <= 0 Then Return ""
            head.WriteByte(one(0))
            ' Counts how much of CR LF CR LF has just gone by.
            If (one(0) = 13 AndAlso (ending = 0 OrElse ending = 2)) OrElse (one(0) = 10 AndAlso (ending = 1 OrElse ending = 3)) Then
                ending += 1
                If ending = 4 Then Return Encoding.ASCII.GetString(head.ToArray())
            Else
                ending = If(one(0) = 13, 1, 0)
            End If
        Loop
        Return ""
    End Function

    Private Sub Respond(stream As Stream, status As String, headers As String, body As Byte(), bodyWanted As Boolean)
        Dim head As Byte() = Encoding.ASCII.GetBytes(
            "HTTP/1.1 " & status & ControlChars.CrLf & headers &
            "Content-Length: " & body.Length.ToString() & ControlChars.CrLf &
            "Connection: close" & ControlChars.CrLf & ControlChars.CrLf)
        stream.Write(head, 0, head.Length)
        If bodyWanted AndAlso body.Length > 0 Then stream.Write(body, 0, body.Length)
        stream.Flush()
    End Sub
End Module
