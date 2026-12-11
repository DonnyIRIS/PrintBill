Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Net
Imports System.Runtime.Serialization
Imports System.Runtime.Serialization.Json
Imports System.Text

''' <summary>A file or folder in the office's shared storage.</summary>
Public Class RemoteEntry
    Public Property Name As String = ""
    Public Property Path As String = ""
    ''' <summary>Changes whenever the file (or anything in the folder) changes.</summary>
    Public Property Sha As String = ""
    Public Property IsFolder As Boolean
    Public Property Size As Long
End Class

''' <summary>Something went wrong talking to the shared storage. Message is written for the person at the PC.</summary>
Public Class OfficeStorageException
    Inherits Exception

    ''' <summary>True when the access token was not accepted or cannot reach the repository: nothing will work until that is put right.</summary>
    Public ReadOnly Property IsAccessProblem As Boolean
    ''' <summary>True when the file was changed by someone else since it was last looked at; look again and retry.</summary>
    Public ReadOnly Property IsConflict As Boolean

    Public Sub New(message As String, Optional isAccessProblem As Boolean = False, Optional isConflict As Boolean = False)
        MyBase.New(message)
        Me.IsAccessProblem = isAccessProblem
        Me.IsConflict = isConflict
    End Sub
End Class

''' <summary>Where the office's sealed billing files are kept. One implementation talks to GitHub; the tests use another.</summary>
Public Interface IOfficeStorage
    ''' <summary>The entries in a folder ("" for the top). An empty list when the folder does not exist.</summary>
    Function List(path As String) As List(Of RemoteEntry)
    ''' <summary>
    ''' A file's bytes exactly as they were written. sha is the file's Sha from the listing ("" when not known).
    ''' Nothing when what the storage handed over is not that file (it came back damaged or altered).
    ''' </summary>
    Function Read(path As String, sha As String) As Byte()
    ''' <summary>Creates or replaces a file. knownSha is the Sha of the file being replaced ("" for a new one). Returns the new Sha.</summary>
    Function Write(path As String, content As Byte(), knownSha As String) As String
End Interface

''' <summary>
''' Keeps files in a GitHub repository through GitHub's "contents" requests. Only what OfficeFiles.Seal made
''' is ever sent, so GitHub holds nothing it can read.
''' </summary>
Public Class GitHubFiles
    Implements IOfficeStorage

    <DataContract>
    Private Class EntryDto
        <DataMember(Name:="name")> Public Property Name As String
        <DataMember(Name:="path")> Public Property Path As String
        <DataMember(Name:="sha")> Public Property Sha As String
        <DataMember(Name:="size")> Public Property Size As Long
        <DataMember(Name:="type")> Public Property Type As String
    End Class

    <DataContract>
    Private Class WriteDto
        <DataMember(Name:="message", Order:=1)> Public Property Message As String
        <DataMember(Name:="content", Order:=2)> Public Property Content As String
        <DataMember(Name:="sha", Order:=3, EmitDefaultValue:=False)> Public Property Sha As String
        <DataMember(Name:="branch", Order:=4, EmitDefaultValue:=False)> Public Property Branch As String
    End Class

    ''' <summary>One file as GitHub answers for it: its bytes as base64, or nothing when it is over 1 MB.</summary>
    <DataContract>
    Private Class FileDto
        <DataMember(Name:="sha")> Public Property Sha As String
        <DataMember(Name:="size")> Public Property Size As Long
        <DataMember(Name:="encoding")> Public Property Encoding As String
        <DataMember(Name:="content")> Public Property Content As String
    End Class

    <DataContract>
    Private Class WrittenDto
        <DataMember(Name:="content")> Public Property Content As EntryDto
    End Class

    Private ReadOnly _repo As String
    Private ReadOnly _branch As String
    Private ReadOnly _token As String
    Private ReadOnly _apiBase As String
    Private ReadOnly _agent As String

    ''' <param name="apiBase">https://api.github.com, or a stand-in for the tests.</param>
    Public Sub New(key As OfficeKey, agent As String, Optional apiBase As String = UpdateCheck.GitHubApi)
        _repo = key.Repo
        _branch = If(key.Branch, "")
        _token = key.Token
        _apiBase = apiBase.TrimEnd("/"c)
        _agent = agent
    End Sub

    Private Function Url(path As String, withRef As Boolean) As String
        Dim clean As String = String.Join("/", Array.ConvertAll(If(path, "").Trim("/"c).Split({"/"c}, StringSplitOptions.RemoveEmptyEntries), Function(p) Uri.EscapeDataString(p)))
        Dim result As String = _apiBase & "/repos/" & _repo & "/contents" & If(clean.Length > 0, "/" & clean, "")
        If withRef AndAlso _branch.Length > 0 Then result &= "?ref=" & Uri.EscapeDataString(_branch)
        Return result
    End Function

    Private Function Open(method As String, address As String, accept As String) As HttpWebRequest
        ServicePointManager.SecurityProtocol = ServicePointManager.SecurityProtocol Or SecurityProtocolType.Tls12
#Disable Warning SYSLIB0014
        Dim request As HttpWebRequest = DirectCast(WebRequest.Create(address), HttpWebRequest)
#Enable Warning SYSLIB0014
        request.Method = method
        request.UserAgent = _agent
        request.Accept = accept
        request.Timeout = 20000
        request.ReadWriteTimeout = 30000
        request.AllowAutoRedirect = True
        request.Headers("X-GitHub-Api-Version") = "2022-11-28"
        request.Headers(HttpRequestHeader.Authorization) = "Bearer " & _token
        Return request
    End Function

    Public Function List(path As String) As List(Of RemoteEntry) Implements IOfficeStorage.List
        Dim result As New List(Of RemoteEntry)()
        Try
            Using response As HttpWebResponse = DirectCast(Open("GET", Url(path, True), "application/vnd.github+json").GetResponse(), HttpWebResponse)
                Using stream As Stream = response.GetResponseStream()
                    Dim serializer As New DataContractJsonSerializer(GetType(List(Of EntryDto)))
                    Dim entries As List(Of EntryDto) = TryCast(serializer.ReadObject(stream), List(Of EntryDto))
                    For Each e In If(entries, New List(Of EntryDto)())
                        result.Add(New RemoteEntry() With {.Name = If(e.Name, ""), .Path = If(e.Path, ""), .Sha = If(e.Sha, ""), .Size = e.Size, .IsFolder = e.Type = "dir"})
                    Next
                End Using
            End Using
        Catch ex As WebException
            ' A folder nobody has written to yet is simply empty. At the top, "not found" means the repository
            ' itself cannot be seen, which is a different matter.
            If StatusOf(ex) = 404 AndAlso If(path, "").Trim("/"c).Length > 0 Then Return result
            If StatusOf(ex) = 404 AndAlso BodyOf(ex).IndexOf("empty", StringComparison.OrdinalIgnoreCase) >= 0 Then Return result
            Throw Explain(ex, "read")
        Catch ex As SerializationException
            Throw New OfficeStorageException("GitHub's answer could not be understood (" & ex.Message & ").")
        End Try
        Return result
    End Function

    ''' <summary>
    ''' The file's bytes exactly as they were written, fetched as a Git "blob" by its Sha.
    '''
    ''' Not through the "contents" request, in either of its forms: GitHub re-encodes as UTF-8 any file it takes
    ''' for text in another encoding, both in the "raw" answer and in the base64 of the ordinary one. A sealed
    ''' file looks like such text about one time in twenty, and what came back could then not be opened (seen
    ''' on Windows, 2026-12-11: 260 bytes sent, 385 received). A blob is handed over untouched, and because a
    ''' file's Sha is worked out from its bytes, what arrives can be checked against it.
    ''' </summary>
    Public Function Read(path As String, sha As String) As Byte() Implements IOfficeStorage.Read
        Try
            ' Without a Sha from a listing, the ordinary answer is asked for the Sha only (its content is not used).
            If String.IsNullOrEmpty(sha) Then
                Dim described As FileDto = GetFile(Url(path, True))
                sha = If(described Is Nothing, "", If(described.Sha, ""))
                If sha.Length = 0 Then Throw New OfficeStorageException("GitHub's answer for a file could not be understood (no Sha in it).")
            End If
            Dim blob As FileDto = GetFile(_apiBase & "/repos/" & _repo & "/git/blobs/" & Uri.EscapeDataString(sha))
            If blob Is Nothing OrElse Not String.Equals(blob.Encoding, "base64", StringComparison.OrdinalIgnoreCase) Then
                Throw New OfficeStorageException("GitHub's answer for a file could not be understood.")
            End If
            Dim bytes As Byte() = Convert.FromBase64String(blob.Content)
            Return If(String.Equals(BlobSha(bytes), sha, StringComparison.OrdinalIgnoreCase), bytes, Nothing)
        Catch ex As WebException
            Throw Explain(ex, "read")
        Catch ex As SerializationException
            Throw New OfficeStorageException("GitHub's answer could not be understood (" & ex.Message & ").")
        Catch ex As FormatException
            Throw New OfficeStorageException("GitHub's answer for a file could not be understood (" & ex.Message & ").")
        End Try
    End Function

    ''' <summary>The Sha Git gives a file with these bytes: SHA-1 of "blob", the length, a zero byte and the bytes.</summary>
    Public Shared Function BlobSha(content As Byte()) As String
        Dim header As Byte() = Encoding.ASCII.GetBytes("blob " & content.Length.ToString(Globalization.CultureInfo.InvariantCulture) & ControlChars.NullChar)
        Using sha As Security.Cryptography.SHA1 = Security.Cryptography.SHA1.Create()
            sha.TransformBlock(header, 0, header.Length, Nothing, 0)
            sha.TransformFinalBlock(content, 0, content.Length)
            Return BitConverter.ToString(sha.Hash).Replace("-", "").ToLowerInvariant()
        End Using
    End Function

    Private Function GetFile(address As String) As FileDto
        Using response As HttpWebResponse = DirectCast(Open("GET", address, "application/vnd.github+json").GetResponse(), HttpWebResponse)
            Using stream As Stream = response.GetResponseStream()
                Dim serializer As New DataContractJsonSerializer(GetType(FileDto))
                Dim file As FileDto = TryCast(serializer.ReadObject(stream), FileDto)
                If file IsNot Nothing AndAlso file.Content Is Nothing Then file.Content = ""
                Return file
            End Using
        End Using
    End Function

    Public Function Write(path As String, content As Byte(), knownSha As String) As String Implements IOfficeStorage.Write
        Dim body As New WriteDto() With {
            .Message = "PrintBill billing update",
            .Content = Convert.ToBase64String(content),
            .Sha = If(String.IsNullOrEmpty(knownSha), Nothing, knownSha),
            .Branch = If(_branch.Length > 0, _branch, Nothing)}
        Dim payload As Byte()
        Using buffer As New MemoryStream()
            Dim serializer As New DataContractJsonSerializer(GetType(WriteDto))
            serializer.WriteObject(buffer, body)
            payload = buffer.ToArray()
        End Using
        Try
            Dim request As HttpWebRequest = Open("PUT", Url(path, False), "application/vnd.github+json")
            request.ContentType = "application/json"
            request.ContentLength = payload.Length
            Using stream As Stream = request.GetRequestStream()
                stream.Write(payload, 0, payload.Length)
            End Using
            Using response As HttpWebResponse = DirectCast(request.GetResponse(), HttpWebResponse)
                Using stream As Stream = response.GetResponseStream()
                    Dim serializer As New DataContractJsonSerializer(GetType(WrittenDto))
                    Dim written As WrittenDto = TryCast(serializer.ReadObject(stream), WrittenDto)
                    If written Is Nothing OrElse written.Content Is Nothing OrElse String.IsNullOrEmpty(written.Content.Sha) Then
                        Throw New OfficeStorageException("GitHub accepted the file but its answer could not be understood.")
                    End If
                    Return written.Content.Sha
                End Using
            End Using
        Catch ex As WebException
            Throw Explain(ex, "write")
        Catch ex As SerializationException
            Throw New OfficeStorageException("GitHub's answer could not be understood (" & ex.Message & ").")
        End Try
    End Function

    Private Shared Function StatusOf(ex As WebException) As Integer
        Dim response As HttpWebResponse = TryCast(ex.Response, HttpWebResponse)
        Return If(response Is Nothing, 0, CInt(response.StatusCode))
    End Function

    Private Shared Function BodyOf(ex As WebException) As String
        Try
            If ex.Response Is Nothing Then Return ""
            Using stream As Stream = ex.Response.GetResponseStream(), reader As New StreamReader(stream, Encoding.UTF8)
                Dim text As String = reader.ReadToEnd()
                Return If(text.Length > 400, text.Substring(0, 400), text)
            End Using
        Catch
            Return ""
        End Try
    End Function

    Private Function Explain(ex As WebException, doing As String) As OfficeStorageException
        Dim status As Integer = StatusOf(ex)
        Select Case status
            Case 0
                Return New OfficeStorageException("GitHub could not be reached (" & ex.Message & "). It will be tried again.")
            Case 401
                Return New OfficeStorageException("GitHub did not accept the office's access token. It has probably expired or been removed. Make a new token for the repository " &
                                                  _repo & " and enter a new office key on each PC.", isAccessProblem:=True)
            Case 403, 429
                Dim body As String = BodyOf(ex)
                If body.IndexOf("rate limit", StringComparison.OrdinalIgnoreCase) >= 0 Then
                    Return New OfficeStorageException("GitHub is refusing requests for now (too many in a short time). It will be tried again.")
                End If
                Return New OfficeStorageException("GitHub refused to " & doing & " the office's billing in " & _repo & ". The access token needs ""Contents: Read and write"" on that repository.", isAccessProblem:=True)
            Case 404
                Return New OfficeStorageException("GitHub has no repository " & _repo & If(_branch.Length > 0, " with a branch " & _branch, "") &
                                                  " that the office's access token may use. Check the repository name and that the token was made for it.", isAccessProblem:=True)
            Case 409, 422
                Return New OfficeStorageException("The file was changed by another PC at the same moment.", isConflict:=True)
        End Select
        Return New OfficeStorageException("GitHub answered with an error (" & status.ToString() & ").")
    End Function
End Class
