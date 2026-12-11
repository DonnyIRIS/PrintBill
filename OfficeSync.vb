Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Security.Cryptography
Imports System.Text

''' <summary>One person whose billing has been received: a Windows user on a PC.</summary>
Public Class OfficePerson
    Public Property Computer As String = ""
    Public Property User As String = ""
    ''' <summary>When that person's PrintBill last sent anything.</summary>
    Public Property LastSent As DateTime
    Public Property Jobs As Integer
End Class

''' <summary>Everyone else's billing, as last received on this PC.</summary>
Public Class OfficeData
    Public Property Records As New List(Of JobRecord)()
    ''' <summary>Client names other people have entered (billing number -> name).</summary>
    Public Property Names As Dictionary(Of String, String) = Store.NewNameMap()
    Public Property People As New List(Of OfficePerson)()
End Class

''' <summary>What one round of sending and receiving did.</summary>
Public Class OfficeSyncResult
    Public Property At As DateTime
    Public Property Uploaded As Integer
    Public Property Downloaded As Integer
    ''' <summary>Files from other PCs that this PC's office key could not open (they were made with a different key).</summary>
    Public Property Unreadable As Integer
    ''' <summary>For each unreadable file: its name, size and how it starts (nothing in that is secret), for finding out why.</summary>
    Public ReadOnly Property UnreadableNotes As New List(Of String)()
    ''' <summary>"" when the round went through; otherwise what went wrong, for the person at the PC.</summary>
    Public Property Problem As String = ""
    ''' <summary>True when the token or repository is the problem: it will not get better by itself.</summary>
    Public Property AccessProblem As Boolean

    Public ReadOnly Property Ok As Boolean
        Get
            Return Problem.Length = 0
        End Get
    End Property
End Class

''' <summary>
''' Keeps this person's billing in the office's shared storage up to date and collects everybody else's.
''' Each person's log is one sealed file per month; a file is only sent when the billing in it has changed,
''' and only fetched when it has changed since it was last fetched. What is received is kept in this
''' person's data folder, so the combined view also works when GitHub cannot be reached.
''' </summary>
Public Class OfficeSync

    Private ReadOnly _storage As IOfficeStorage
    Private ReadOnly _key As OfficeKey
    Private ReadOnly _dir As String

    ' What this PC knows about the shared storage, from the last round.
    Private ReadOnly _up As New Dictionary(Of String, String())(StringComparer.Ordinal)        ' path -> {content hash, sha}
    Private ReadOnly _down As New Dictionary(Of String, String)(StringComparer.Ordinal)        ' path -> sha
    Private ReadOnly _folders As New Dictionary(Of String, String)(StringComparer.Ordinal)     ' folder path -> sha

    ''' <param name="dataDir">This person's PrintBill data folder; an "office" folder is kept inside it.</param>
    Public Sub New(storage As IOfficeStorage, key As OfficeKey, dataDir As String)
        _storage = storage
        _key = key
        _dir = OfficeDir(dataDir)
    End Sub

    Public Shared Function OfficeDir(dataDir As String) As String
        Return Path.Combine(dataDir, "office")
    End Function

    Private ReadOnly Property StatePath As String
        Get
            Return Path.Combine(_dir, "state.txt")
        End Get
    End Property

    Private Shared Function CacheDir(officeDir As String) As String
        Return Path.Combine(officeDir, "received")
    End Function

    Private Function CachePath(remotePath As String) As String
        Return Path.Combine(CacheDir(_dir), remotePath.Replace("/"c, "_"c) & ".json")
    End Function

    ''' <summary>A short fingerprint of the office key: when the repository or code changes, everything known so far is set aside.</summary>
    Private Function KeyPrint() As String
        Using sha As SHA256 = SHA256.Create()
            Dim text As Byte() = Encoding.UTF8.GetBytes(_key.Repo.ToLowerInvariant() & "|" & _key.Branch & "|")
            Return BitConverter.ToString(sha.ComputeHash(text.Concat(_key.Code).ToArray()), 0, 8).Replace("-", "")
        End Using
    End Function

    Private Sub LoadState()
        _up.Clear()
        _down.Clear()
        _folders.Clear()
        Directory.CreateDirectory(CacheDir(_dir))
        Dim keep As Boolean = False
        If File.Exists(StatePath) Then
            For Each line In File.ReadAllLines(StatePath)
                Dim p As String() = line.Split({ControlChars.Tab})
                If p.Length = 2 AndAlso p(0) = "key" Then keep = p(1) = KeyPrint()
                If Not keep Then Continue For
                If p.Length = 4 AndAlso p(0) = "up" Then _up(p(1)) = {p(2), p(3)}
                If p.Length = 3 AndAlso p(0) = "dn" Then _down(p(1)) = p(2)
                If p.Length = 3 AndAlso p(0) = "dir" Then _folders(p(1)) = p(2)
            Next
        End If
        If Not keep Then
            ' Another office key (or the first round): nothing received under an earlier key is mixed in.
            _up.Clear()
            _down.Clear()
            _folders.Clear()
            For Each old In Directory.GetFiles(CacheDir(_dir), "*.json")
                File.Delete(old)
            Next
        End If
    End Sub

    Private Sub SaveState()
        Dim lines As New List(Of String) From {"key" & ControlChars.Tab & KeyPrint()}
        For Each pair In _up
            lines.Add(String.Join(ControlChars.Tab, "up", pair.Key, pair.Value(0), pair.Value(1)))
        Next
        For Each pair In _down
            lines.Add(String.Join(ControlChars.Tab, "dn", pair.Key, pair.Value))
        Next
        For Each pair In _folders
            lines.Add(String.Join(ControlChars.Tab, "dir", pair.Key, pair.Value))
        Next
        Dim temp As String = StatePath & ".tmp"
        File.WriteAllLines(temp, lines)
        If File.Exists(StatePath) Then File.Delete(StatePath)
        File.Move(temp, StatePath)
    End Sub

    ''' <summary>
    ''' One round: fetch what others have changed, send what this person has changed. Never throws; what went
    ''' wrong, if anything, is in the result, and whatever was done before that is kept.
    ''' </summary>
    ''' <param name="rows">This person's whole print log.</param>
    Public Function Run(rows As IEnumerable(Of JobRecord), names As IDictionary(Of String, String), computer As String, user As String,
                        appVersion As String, nowUtc As DateTime) As OfficeSyncResult
        Dim result As New OfficeSyncResult() With {.At = nowUtc.ToLocalTime()}
        Try
            LoadState()
            Dim origin As String = OfficeFiles.OriginName(_key.Code, computer, user)
            Dim own As Dictionary(Of String, OfficeFile) = OfficeFiles.Build(rows, names, computer, user, appVersion, nowUtc)
            ' The Sha of this person's own file in each folder that was looked at this round ("" = not there).
            Dim ownSeen As New Dictionary(Of String, String)(StringComparer.Ordinal)
            Try
                Receive(origin, ownSeen, result)
                Send(origin, own, ownSeen, result)
            Finally
                SaveState()
            End Try
        Catch ex As OfficeStorageException
            result.Problem = ex.Message
            result.AccessProblem = ex.IsAccessProblem
        Catch ex As Exception
            result.Problem = "The office's billing could not be updated on this PC (" & ex.Message & ")."
        End Try
        Return result
    End Function

    Private Sub Receive(origin As String, ownSeen As Dictionary(Of String, String), result As OfficeSyncResult)
        Dim top As List(Of RemoteEntry) = _storage.List("")
        Dim logs As RemoteEntry = top.FirstOrDefault(Function(e) e.IsFolder AndAlso e.Name = OfficeFiles.LogsFolder)
        Dim namesFolder As RemoteEntry = top.FirstOrDefault(Function(e) e.IsFolder AndAlso e.Name = OfficeFiles.NamesFolder)

        Dim wanted As New List(Of RemoteEntry)()
        If logs IsNot Nothing Then
            Dim months As List(Of RemoteEntry)
            If Not Known(logs) Then
                months = _storage.List(OfficeFiles.LogsFolder).Where(Function(e) e.IsFolder AndAlso OfficeFiles.IsMonthKey(e.Name)).ToList()
                ' Months that are no longer there take what was received from them with them.
                Dim present As New HashSet(Of String)(months.Select(Function(m) OfficeFiles.LogsFolder & "/" & m.Name), StringComparer.Ordinal)
                For Each gone In _folders.Keys.Where(Function(k) k.StartsWith(OfficeFiles.LogsFolder & "/", StringComparison.Ordinal) AndAlso Not present.Contains(k)).ToList()
                    Forget(gone)
                Next
                ' This person's own file in a month that has vanished from the storage has to be sent again.
                For Each sent In _up.Keys.Where(Function(k) k.StartsWith(OfficeFiles.LogsFolder & "/", StringComparison.Ordinal))
                    If Not present.Contains(sent.Substring(0, sent.LastIndexOf("/"c))) Then ownSeen(sent) = ""
                Next
                wanted.AddRange(months.Select(Function(m) New RemoteEntry() With {.Path = OfficeFiles.LogsFolder & "/" & m.Name, .Sha = m.Sha, .IsFolder = True}))
                Dim unreadableBefore As Integer = result.Unreadable
                ReceiveFolders(wanted, origin, ownSeen, result)
                ' With a file that could not be read, the months are looked at again next round (it may only have arrived damaged).
                If result.Unreadable = unreadableBefore Then _folders(OfficeFiles.LogsFolder) = logs.Sha Else _folders.Remove(OfficeFiles.LogsFolder)
            End If
        Else
            ' The storage has been emptied (or never held anything): nothing received stays, and everything of this person's is sent again.
            For Each gone In _folders.Keys.Where(Function(k) k.StartsWith(OfficeFiles.LogsFolder, StringComparison.Ordinal)).ToList()
                Forget(gone)
            Next
            For Each sent In _up.Keys.Where(Function(k) k.StartsWith(OfficeFiles.LogsFolder & "/", StringComparison.Ordinal))
                ownSeen(sent) = ""
            Next
        End If
        If namesFolder IsNot Nothing Then
            ReceiveFolders(New List(Of RemoteEntry) From {New RemoteEntry() With {.Path = OfficeFiles.NamesFolder, .Sha = namesFolder.Sha, .IsFolder = True}}, origin, ownSeen, result)
        Else
            If _folders.ContainsKey(OfficeFiles.NamesFolder) Then Forget(OfficeFiles.NamesFolder)
            ownSeen(OfficeFiles.PathFor(OfficeFile.NamesMonth, origin)) = ""
        End If
    End Sub

    Private Function Known(folder As RemoteEntry) As Boolean
        Dim sha As String = Nothing
        Dim key As String = If(folder.Path.Length > 0, folder.Path, folder.Name)
        Return _folders.TryGetValue(key, sha) AndAlso sha = folder.Sha
    End Function

    ''' <summary>Drops a folder that is no longer in the shared storage, with everything received from it.</summary>
    Private Sub Forget(folder As String)
        _folders.Remove(folder)
        For Each path In _down.Keys.Where(Function(k) k.StartsWith(folder & "/", StringComparison.Ordinal)).ToList()
            _down.Remove(path)
            TryDelete(CachePath(path))
        Next
    End Sub

    Private Sub ReceiveFolders(folders As List(Of RemoteEntry), origin As String, ownSeen As Dictionary(Of String, String), result As OfficeSyncResult)
        For Each folder In folders
            If Known(folder) Then Continue For
            Dim entries As List(Of RemoteEntry) = _storage.List(folder.Path).Where(Function(e) Not e.IsFolder AndAlso e.Name.EndsWith(OfficeFiles.Extension, StringComparison.Ordinal)).ToList()
            Dim monthKey As String = If(folder.Path = OfficeFiles.NamesFolder, OfficeFile.NamesMonth, folder.Path.Substring(OfficeFiles.LogsFolder.Length + 1))
            Dim ownPath As String = OfficeFiles.PathFor(monthKey, origin)
            ownSeen(ownPath) = ""
            Dim present As New HashSet(Of String)(StringComparer.Ordinal)
            For Each entry In entries
                Dim path As String = folder.Path & "/" & entry.Name
                If path = ownPath Then
                    ownSeen(ownPath) = entry.Sha
                    Continue For
                End If
                present.Add(path)
                Dim have As String = Nothing
                If _down.TryGetValue(path, have) AndAlso have = entry.Sha AndAlso IO.File.Exists(CachePath(path)) Then Continue For
                Dim fetched As Byte() = _storage.Read(path, entry.Sha)
                Dim plain As Byte() = OfficeFiles.Open(fetched, _key.Code)
                Dim received As OfficeFile = If(plain Is Nothing, Nothing, OfficeFiles.FromJson(plain))
                If received Is Nothing OrElse received.Month <> monthKey Then
                    ' Made with another office key, altered, or not a PrintBill file: never used.
                    result.Unreadable += 1
                    If result.UnreadableNotes.Count < 5 Then
                        result.UnreadableNotes.Add(path & ": " & If(fetched Is Nothing, 0, fetched.Length).ToString() & " bytes received (listed as " & entry.Size.ToString() & "), starts " &
                            If(fetched Is Nothing OrElse fetched.Length = 0, "-", BitConverter.ToString(fetched, 0, Math.Min(12, fetched.Length))) & ", " &
                            If(fetched Is Nothing, "did not arrive intact", If(plain Is Nothing, "does not open with this key", If(received Is Nothing, "opens but is not a billing file", "is for " & received.Month))))
                    End If
                    _down.Remove(path)
                    TryDelete(CachePath(path))
                    Continue For
                End If
                IO.File.WriteAllBytes(CachePath(path), plain)
                _down(path) = entry.Sha
                result.Downloaded += 1
            Next
            ' A file somebody removed from the shared storage is removed here too.
            For Each path In _down.Keys.Where(Function(k) k.StartsWith(folder.Path & "/", StringComparison.Ordinal) AndAlso Not present.Contains(k)).ToList()
                _down.Remove(path)
                TryDelete(CachePath(path))
            Next
            ' A folder holding a file that could not be read is looked at again next time.
            If result.Unreadable = 0 Then _folders(folder.Path) = folder.Sha
        Next
    End Sub

    Private Sub Send(origin As String, own As Dictionary(Of String, OfficeFile), ownSeen As Dictionary(Of String, String), result As OfficeSyncResult)
        ' Months this person has printing in, and months sent earlier that are now empty (their jobs were deleted or re-dated).
        Dim months As New List(Of String)(own.Keys)
        For Each sent In _up.Keys
            Dim emptied As String = MonthOf(sent)
            If emptied IsNot Nothing AndAlso Not own.ContainsKey(emptied) Then
                months.Add(emptied)
                own(emptied) = New OfficeFile() With {.Computer = own(OfficeFile.NamesMonth).Computer, .User = own(OfficeFile.NamesMonth).User, .Month = emptied,
                                                    .Written = own(OfficeFile.NamesMonth).Written, .App = own(OfficeFile.NamesMonth).App}
            End If
        Next
        For Each ym As String In months.OrderBy(Function(m) m, StringComparer.Ordinal)
            Dim mine As OfficeFile = own(ym)
            Dim path As String = OfficeFiles.PathFor(ym, origin)
            Dim hash As String = OfficeFiles.ContentHash(mine)
            Dim sent As String() = Nothing
            Dim hadSent As Boolean = _up.TryGetValue(path, sent)
            ' Nothing to say and nothing said before: no file.
            If Not hadSent AndAlso mine.Jobs.Count = 0 AndAlso mine.Clients.Count = 0 Then Continue For

            Dim knownSha As String = If(hadSent, sent(1), "")
            Dim needed As Boolean = Not hadSent OrElse sent(0) <> hash
            Dim seen As String = Nothing
            If ownSeen.TryGetValue(path, seen) Then
                ' The folder was looked at this round: trust what is really there over what is remembered.
                If seen <> knownSha Then needed = True
                knownSha = seen
                ' An empty file that is no longer there has nothing left to say.
                If seen.Length = 0 AndAlso mine.Jobs.Count = 0 AndAlso mine.Clients.Count = 0 Then
                    _up.Remove(path)
                    Continue For
                End If
            End If
            If Not needed Then Continue For

            Dim sealed As Byte() = OfficeFiles.Seal(OfficeFiles.ToJson(mine), _key.Code)
            Dim newSha As String
            Try
                newSha = _storage.Write(path, sealed, knownSha)
            Catch ex As OfficeStorageException When ex.IsConflict
                ' Another PC wrote at the same moment, or the remembered Sha is stale: look and try once more.
                Dim folder As String = path.Substring(0, path.LastIndexOf("/"c))
                Dim name As String = path.Substring(folder.Length + 1)
                Dim current As RemoteEntry = _storage.List(folder).FirstOrDefault(Function(e) e.Name = name)
                newSha = _storage.Write(path, sealed, If(current Is Nothing, "", current.Sha))
            End Try
            _up(path) = {hash, newSha}
            result.Uploaded += 1
        Next
    End Sub

    Private Shared Function MonthOf(path As String) As String
        If path.StartsWith(OfficeFiles.NamesFolder & "/", StringComparison.Ordinal) Then Return OfficeFile.NamesMonth
        Dim parts As String() = path.Split("/"c)
        If parts.Length = 3 AndAlso parts(0) = OfficeFiles.LogsFolder AndAlso OfficeFiles.IsMonthKey(parts(1)) Then Return parts(1)
        Return Nothing
    End Function

    Private Shared Sub TryDelete(path As String)
        Try
            If File.Exists(path) Then File.Delete(path)
        Catch
        End Try
    End Sub

    ''' <summary>Everybody else's billing as last received on this PC. Works without any connection.</summary>
    Public Shared Function LoadReceived(dataDir As String) As OfficeData
        Dim data As New OfficeData()
        Dim folder As String = CacheDir(OfficeDir(dataDir))
        If Not Directory.Exists(folder) Then Return data
        Dim people As New Dictionary(Of String, OfficePerson)(StringComparer.OrdinalIgnoreCase)
        Dim nameTimes As New Dictionary(Of String, DateTime)(StringComparer.CurrentCultureIgnoreCase)
        For Each path In Directory.GetFiles(folder, "*.json").OrderBy(Function(p) p, StringComparer.Ordinal)
            Dim received As OfficeFile
            Try
                received = OfficeFiles.FromJson(IO.File.ReadAllBytes(path))
            Catch
                Continue For
            End Try
            If received Is Nothing Then Continue For
            Dim who As String = received.Computer & "\" & received.User
            Dim person As OfficePerson = Nothing
            If Not people.TryGetValue(who, person) Then
                person = New OfficePerson() With {.Computer = received.Computer, .User = received.User}
                people(who) = person
            End If
            If received.WrittenAt > person.LastSent Then person.LastSent = received.WrittenAt
            Dim records As List(Of JobRecord) = received.ToRecords()
            person.Jobs += records.Count
            data.Records.AddRange(records)
            ' When two people named the same billing number differently, the name entered last is shown.
            For Each client In received.Clients
                Dim number As String = If(client.BillingNumber, "").Trim()
                Dim name As String = If(client.Name, "").Trim()
                If number.Length = 0 OrElse name.Length = 0 Then Continue For
                Dim before As DateTime
                If nameTimes.TryGetValue(number, before) AndAlso before >= received.WrittenAt Then Continue For
                nameTimes(number) = received.WrittenAt
                data.Names(number) = name
            Next
        Next
        data.People = people.Values.OrderBy(Function(p) p.User, StringComparer.CurrentCultureIgnoreCase).ThenBy(Function(p) p.Computer, StringComparer.CurrentCultureIgnoreCase).ToList()
        Return data
    End Function
End Class
