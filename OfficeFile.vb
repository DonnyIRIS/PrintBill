Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.IO.Compression
Imports System.Linq
Imports System.Runtime.Serialization
Imports System.Runtime.Serialization.Json
Imports System.Security.Cryptography
Imports System.Text

''' <summary>
''' What a PC needs to take part in the office's shared billing: the private GitHub repository the billing
''' is kept in, an access token for it, and the office code everything is encrypted with before it leaves the PC.
''' All three travel together as one "office key", a line of text that is pasted into PrintBill once per PC.
''' </summary>
Public Class OfficeKey
    ''' <summary>owner/name of the private repository.</summary>
    Public Property Repo As String = ""
    ''' <summary>Branch to keep the files on; "" for the repository's main one.</summary>
    Public Property Branch As String = ""
    Public Property Token As String = ""
    ''' <summary>32 random bytes. Whoever has them can read and write the office's billing; GitHub never sees them.</summary>
    Public Property Code As Byte() = New Byte() {}

    Private Const Prefix As String = "PBOFFICE1-"

    Public ReadOnly Property IsUsable As Boolean
        Get
            Return UpdateCheck.IsValidRepo(Repo) AndAlso Token.Trim().Length > 0 AndAlso Code IsNot Nothing AndAlso Code.Length = 32 AndAlso IsValidBranch(Branch)
        End Get
    End Property

    ''' <summary>A new key for a repository and token, with a freshly made office code.</summary>
    Public Shared Function Create(repo As String, token As String, Optional branch As String = "") As OfficeKey
        Dim code(31) As Byte
        Using rng As RandomNumberGenerator = RandomNumberGenerator.Create()
            rng.GetBytes(code)
        End Using
        Return New OfficeKey() With {.Repo = If(repo, "").Trim(), .Token = If(token, "").Trim(), .Branch = If(branch, "").Trim(), .Code = code}
    End Function

    ''' <summary>The key as one line of text to copy to the other PCs.</summary>
    Public Function ToText() As String
        Dim inner As String = Repo & ControlChars.Lf & Branch & ControlChars.Lf & Token & ControlChars.Lf & Convert.ToBase64String(Code)
        Return Prefix & Convert.ToBase64String(Encoding.UTF8.GetBytes(inner)).TrimEnd("="c).Replace("+"c, "-"c).Replace("/"c, "_"c)
    End Function

    ''' <summary>Reads a pasted office key. Returns Nothing when the text is not one (or is damaged).</summary>
    Public Shared Function Parse(text As String) As OfficeKey
        Try
            Dim t As String = New String(If(text, "").Where(Function(ch) Not Char.IsWhiteSpace(ch)).ToArray())
            If Not t.StartsWith(Prefix, StringComparison.Ordinal) Then Return Nothing
            Dim body As String = t.Substring(Prefix.Length).Replace("-"c, "+"c).Replace("_"c, "/"c)
            body &= New String("="c, (4 - body.Length Mod 4) Mod 4)
            Dim parts As String() = Encoding.UTF8.GetString(Convert.FromBase64String(body)).Split({ControlChars.Lf})
            If parts.Length <> 4 Then Return Nothing
            Dim key As New OfficeKey() With {.Repo = parts(0), .Branch = parts(1), .Token = parts(2), .Code = Convert.FromBase64String(parts(3))}
            Return If(key.IsUsable, key, Nothing)
        Catch
            Return Nothing
        End Try
    End Function

    Private Shared Function IsValidBranch(branch As String) As Boolean
        If String.IsNullOrEmpty(branch) Then Return True
        If branch.Length > 100 Then Return False
        Return branch.All(Function(ch) Char.IsLetterOrDigit(ch) OrElse ch = "-"c OrElse ch = "_"c OrElse ch = "."c OrElse ch = "/"c) AndAlso
               Not branch.StartsWith("/", StringComparison.Ordinal) AndAlso Not branch.Contains("..")
    End Function
End Class

''' <summary>One print job as it is shared with the office.</summary>
<DataContract>
Public Class OfficeJob
    <DataMember(Name:="id")> Public Property Id As Long
    <DataMember(Name:="at")> Public Property At As String = ""
    <DataMember(Name:="printer")> Public Property Printer As String = ""
    <DataMember(Name:="doc")> Public Property Document As String = ""
    <DataMember(Name:="bill")> Public Property BillingNumber As String = ""
    <DataMember(Name:="pages")> Public Property Pages As Integer
    <DataMember(Name:="color")> Public Property IsColor As Boolean
    <DataMember(Name:="price")> Public Property PricePerPage As Decimal
    <DataMember(Name:="total")> Public Property Total As Decimal
End Class

<DataContract>
Public Class OfficeClient
    <DataMember(Name:="bill")> Public Property BillingNumber As String = ""
    <DataMember(Name:="name")> Public Property Name As String = ""
End Class

''' <summary>
''' One person's print log for one month (or, with Month "names", their client names), as it is kept in the
''' office's repository. A person is one Windows user on one PC.
''' </summary>
<DataContract>
Public Class OfficeFile
    Public Const NamesMonth As String = "names"

    <DataMember(Name:="v")> Public Property Version As Integer = 1
    <DataMember(Name:="computer")> Public Property Computer As String = ""
    <DataMember(Name:="user")> Public Property User As String = ""
    ''' <summary>"2026-12", or "names" for the client-name file.</summary>
    <DataMember(Name:="month")> Public Property Month As String = ""
    <DataMember(Name:="written")> Public Property Written As String = ""
    <DataMember(Name:="app")> Public Property App As String = ""
    <DataMember(Name:="jobs")> Public Property Jobs As List(Of OfficeJob) = New List(Of OfficeJob)()
    <DataMember(Name:="clients")> Public Property Clients As List(Of OfficeClient) = New List(Of OfficeClient)()

    Public ReadOnly Property WrittenAt As DateTime
        Get
            Dim t As DateTime
            If DateTime.TryParse(Written, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal Or DateTimeStyles.AssumeUniversal, t) Then Return t.ToLocalTime()
            Return DateTime.MinValue
        End Get
    End Property

    ''' <summary>The file's jobs as print log records, marked with whose they are. Ids are not carried: they are another PC's.</summary>
    Public Function ToRecords() As List(Of JobRecord)
        Dim list As New List(Of JobRecord)()
        For Each job In If(Jobs, New List(Of OfficeJob)())
            Dim at As DateTime
            If Not DateTime.TryParseExact(job.At, OfficeFiles.TimeFormat, CultureInfo.InvariantCulture, DateTimeStyles.None, at) Then Continue For
            list.Add(New JobRecord() With {
                .Id = 0, .PrintedAt = at, .UserName = If(User, ""), .Computer = If(Computer, ""), .Printer = If(job.Printer, ""),
                .Document = If(job.Document, ""), .BillingNumber = If(job.BillingNumber, "").Trim(), .Pages = Math.Max(0, job.Pages), .IsColor = job.IsColor,
                .PricePerPage = Math.Max(0D, job.PricePerPage), .Total = Math.Max(0D, job.Total)})
        Next
        Return list
    End Function
End Class

''' <summary>Building, naming, sealing and reading the files that carry the office's billing.</summary>
Public Module OfficeFiles

    Public Const TimeFormat As String = "yyyy-MM-dd'T'HH:mm:ss"
    Public Const LogsFolder As String = "logs"
    Public Const NamesFolder As String = "names"
    Public Const Extension As String = ".pbl"
    Private ReadOnly Magic As Byte() = Encoding.ASCII.GetBytes("PBL1")

    ' ---------------------------------------------------------------- names

    ''' <summary>"2026-12" for a date.</summary>
    Public Function MonthKey(day As DateTime) As String
        Return day.ToString("yyyy-MM", CultureInfo.InvariantCulture)
    End Function

    Public Function IsMonthKey(text As String) As Boolean
        Dim t As DateTime
        Return text IsNot Nothing AndAlso text.Length = 7 AndAlso DateTime.TryParseExact(text & "-01", "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, t)
    End Function

    ''' <summary>
    ''' The name a person's files go by in the repository: 20 hex characters made from the PC and user name
    ''' with the office code, so the repository itself does not say who works there.
    ''' </summary>
    Public Function OriginName(code As Byte(), computer As String, user As String) As String
        Using mac As New HMACSHA256(code)
            Dim hash As Byte() = mac.ComputeHash(Encoding.UTF8.GetBytes(If(computer, "").Trim().ToUpperInvariant() & "\" & If(user, "").Trim().ToUpperInvariant()))
            Return BitConverter.ToString(hash, 0, 10).Replace("-", "").ToLowerInvariant()
        End Using
    End Function

    ''' <summary>Where a person's file for a month lives: logs/2026-12/&lt;origin&gt;.pbl, or names/&lt;origin&gt;.pbl for client names.</summary>
    Public Function PathFor(month As String, origin As String) As String
        If month = OfficeFile.NamesMonth Then Return NamesFolder & "/" & origin & Extension
        Return LogsFolder & "/" & month & "/" & origin & Extension
    End Function

    ' ------------------------------------------------------------- building

    ''' <summary>
    ''' One person's whole print log split into a file per month, plus the client-name file.
    ''' Jobs are in a fixed order so that the same log always gives the same files.
    ''' </summary>
    Public Function Build(rows As IEnumerable(Of JobRecord), names As IDictionary(Of String, String), computer As String, user As String,
                          appVersion As String, writtenUtc As DateTime) As Dictionary(Of String, OfficeFile)
        Dim files As New Dictionary(Of String, OfficeFile)(StringComparer.Ordinal)
        Dim stamp As String = writtenUtc.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture)
        For Each row In rows.OrderBy(Function(r) r.PrintedAt).ThenBy(Function(r) r.Id)
            Dim month As String = MonthKey(row.PrintedAt)
            Dim file As OfficeFile = Nothing
            If Not files.TryGetValue(month, file) Then
                file = New OfficeFile() With {.Computer = computer, .User = user, .Month = month, .Written = stamp, .App = appVersion}
                files(month) = file
            End If
            file.Jobs.Add(New OfficeJob() With {
                .Id = row.Id, .At = row.PrintedAt.ToString(TimeFormat, CultureInfo.InvariantCulture), .Printer = If(row.Printer, ""), .Document = If(row.Document, ""),
                .BillingNumber = If(row.BillingNumber, ""), .Pages = row.Pages, .IsColor = row.IsColor, .PricePerPage = row.PricePerPage, .Total = row.Total})
        Next
        Dim nameFile As New OfficeFile() With {.Computer = computer, .User = user, .Month = OfficeFile.NamesMonth, .Written = stamp, .App = appVersion}
        If names IsNot Nothing Then
            For Each pair In names.OrderBy(Function(p) p.Key, StringComparer.OrdinalIgnoreCase)
                If Not String.IsNullOrWhiteSpace(pair.Value) Then nameFile.Clients.Add(New OfficeClient() With {.BillingNumber = pair.Key, .Name = pair.Value.Trim()})
            Next
        End If
        files(OfficeFile.NamesMonth) = nameFile
        Return files
    End Function

    ''' <summary>
    ''' A fingerprint of what a file says, leaving out when it was written and by which version, so that a file
    ''' is only sent again when the billing in it has changed.
    ''' </summary>
    Public Function ContentHash(file As OfficeFile) As String
        Dim sb As New StringBuilder()
        sb.Append(file.Version).Append("|"c).Append(file.Computer).Append("|"c).Append(file.User).Append("|"c).Append(file.Month).Append(ControlChars.Lf)
        For Each job In file.Jobs
            sb.Append(job.Id).Append(ControlChars.Tab).Append(job.At).Append(ControlChars.Tab).Append(job.Printer).Append(ControlChars.Tab).Append(job.Document).Append(ControlChars.Tab)
            sb.Append(job.BillingNumber).Append(ControlChars.Tab).Append(job.Pages).Append(ControlChars.Tab).Append(If(job.IsColor, "C", "B")).Append(ControlChars.Tab)
            sb.Append(job.PricePerPage.ToString(CultureInfo.InvariantCulture)).Append(ControlChars.Tab).Append(job.Total.ToString(CultureInfo.InvariantCulture)).Append(ControlChars.Lf)
        Next
        For Each client In file.Clients
            sb.Append("c"c).Append(ControlChars.Tab).Append(client.BillingNumber).Append(ControlChars.Tab).Append(client.Name).Append(ControlChars.Lf)
        Next
        Using sha As SHA256 = SHA256.Create()
            Return BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(sb.ToString()))).Replace("-", "").ToLowerInvariant()
        End Using
    End Function

    ' ---------------------------------------------------------------- text

    Public Function ToJson(file As OfficeFile) As Byte()
        Dim serializer As New DataContractJsonSerializer(GetType(OfficeFile))
        Using stream As New MemoryStream()
            serializer.WriteObject(stream, file)
            Return stream.ToArray()
        End Using
    End Function

    ''' <summary>Reads a file's text. Returns Nothing when it is not one this version understands.</summary>
    Public Function FromJson(json As Byte()) As OfficeFile
        Try
            Dim serializer As New DataContractJsonSerializer(GetType(OfficeFile))
            Using stream As New MemoryStream(json)
                Dim file As OfficeFile = TryCast(serializer.ReadObject(stream), OfficeFile)
                If file Is Nothing OrElse file.Version <> 1 Then Return Nothing
                If file.Month <> OfficeFile.NamesMonth AndAlso Not IsMonthKey(file.Month) Then Return Nothing
                If file.Jobs Is Nothing Then file.Jobs = New List(Of OfficeJob)()
                If file.Clients Is Nothing Then file.Clients = New List(Of OfficeClient)()
                Return file
            End Using
        Catch
            Return Nothing
        End Try
    End Function

    ' ------------------------------------------------------------- sealing

    ''' <summary>
    ''' Compresses and encrypts a file with the office code (AES-256, with a check that it has not been altered).
    ''' What comes out is what GitHub stores: it cannot be read, or changed unnoticed, without the code.
    ''' </summary>
    Public Function Seal(plain As Byte(), code As Byte()) As Byte()
        Dim salt(15) As Byte
        Dim iv(15) As Byte
        Using rng As RandomNumberGenerator = RandomNumberGenerator.Create()
            rng.GetBytes(salt)
            rng.GetBytes(iv)
        End Using
        Dim packed As Byte()
        Using buffer As New MemoryStream()
            Using gzip As New GZipStream(buffer, CompressionMode.Compress, True)
                gzip.Write(plain, 0, plain.Length)
            End Using
            packed = buffer.ToArray()
        End Using
        Dim cipherText As Byte()
        Using aes As Aes = Aes.Create()
            aes.KeySize = 256
            aes.Mode = CipherMode.CBC
            aes.Padding = PaddingMode.PKCS7
            aes.Key = SubKey(code, salt, 1)
            aes.IV = iv
            Using encryptor As ICryptoTransform = aes.CreateEncryptor()
                cipherText = encryptor.TransformFinalBlock(packed, 0, packed.Length)
            End Using
        End Using
        Dim body As Byte() = Magic.Concat(salt).Concat(iv).Concat(cipherText).ToArray()
        Using mac As New HMACSHA256(SubKey(code, salt, 2))
            Return body.Concat(mac.ComputeHash(body)).ToArray()
        End Using
    End Function

    ''' <summary>
    ''' Checks and decrypts what Seal made. Returns Nothing when the data was made with another office code,
    ''' has been altered or is damaged; nothing of such data is ever used.
    ''' </summary>
    Public Function Open(sealed As Byte(), code As Byte()) As Byte()
        Try
            If sealed Is Nothing OrElse sealed.Length < Magic.Length + 16 + 16 + 16 + 32 Then Return Nothing
            For i As Integer = 0 To Magic.Length - 1
                If sealed(i) <> Magic(i) Then Return Nothing
            Next
            Dim bodyLength As Integer = sealed.Length - 32
            Dim salt(15) As Byte
            Dim iv(15) As Byte
            Array.Copy(sealed, Magic.Length, salt, 0, 16)
            Array.Copy(sealed, Magic.Length + 16, iv, 0, 16)
            Using mac As New HMACSHA256(SubKey(code, salt, 2))
                Dim expected As Byte() = mac.ComputeHash(sealed, 0, bodyLength)
                Dim difference As Integer = 0
                For i As Integer = 0 To 31
                    difference = difference Or (expected(i) Xor sealed(bodyLength + i))
                Next
                If difference <> 0 Then Return Nothing
            End Using
            Dim packed As Byte()
            Using aes As Aes = Aes.Create()
                aes.KeySize = 256
                aes.Mode = CipherMode.CBC
                aes.Padding = PaddingMode.PKCS7
                aes.Key = SubKey(code, salt, 1)
                aes.IV = iv
                Using decryptor As ICryptoTransform = aes.CreateDecryptor()
                    Dim start As Integer = Magic.Length + 32
                    packed = decryptor.TransformFinalBlock(sealed, start, bodyLength - start)
                End Using
            End Using
            Using source As New MemoryStream(packed), gzip As New GZipStream(source, CompressionMode.Decompress), result As New MemoryStream()
                Dim buffer(8191) As Byte
                Dim total As Long = 0
                Do
                    Dim read As Integer = gzip.Read(buffer, 0, buffer.Length)
                    If read <= 0 Then Exit Do
                    total += read
                    ' A month of one person's printing is a few hundred kilobytes at most.
                    If total > 64L * 1024 * 1024 Then Return Nothing
                    result.Write(buffer, 0, read)
                Loop
                Return result.ToArray()
            End Using
        Catch
            Return Nothing
        End Try
    End Function

    ''' <summary>A separate key for each purpose (1 = encrypt, 2 = check), made from the office code and the file's own random salt.</summary>
    Private Function SubKey(code As Byte(), salt As Byte(), purpose As Byte) As Byte()
        Using mac As New HMACSHA256(code)
            Return mac.ComputeHash(salt.Concat({purpose}).ToArray())
        End Using
    End Function
End Module
