Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Runtime.Serialization
Imports System.Runtime.Serialization.Json
Imports System.Security.Cryptography
Imports System.Text
Imports System.Text.RegularExpressions

''' <summary>One file attached to a GitHub release (the fields PrintBill uses).</summary>
<DataContract>
Public Class ReleaseAsset
    <DataMember(Name:="name")>
    Public Property Name As String
    ''' <summary>The API address the file is downloaded from.</summary>
    <DataMember(Name:="url")>
    Public Property ApiUrl As String
    <DataMember(Name:="size")>
    Public Property Size As Long
    ''' <summary>GitHub's checksum of the file, as "sha256:" followed by 64 hex digits.</summary>
    <DataMember(Name:="digest")>
    Public Property Digest As String
    <DataMember(Name:="state")>
    Public Property State As String
End Class

''' <summary>A GitHub release (the fields PrintBill uses).</summary>
<DataContract>
Public Class ReleaseInfo
    <DataMember(Name:="tag_name")>
    Public Property TagName As String
    <DataMember(Name:="name")>
    Public Property Title As String
    <DataMember(Name:="draft")>
    Public Property Draft As Boolean
    <DataMember(Name:="prerelease")>
    Public Property Prerelease As Boolean
    <DataMember(Name:="html_url")>
    Public Property PageUrl As String
    <DataMember(Name:="assets")>
    Public Property Assets As List(Of ReleaseAsset)
End Class

''' <summary>
''' The rules of the self-update, kept apart from the network and the file system so they can be tested:
''' which repository names are acceptable, how a release is read, which version is newer, which file to take
''' and whether a downloaded file is the one GitHub described.
''' </summary>
Public NotInheritable Class UpdateCheck

    Private Sub New()
    End Sub

    ''' <summary>Where new versions are published unless Settings says otherwise.</summary>
    Public Const DefaultRepo As String = "DonnyIRIS/PrintBill"
    ''' <summary>The file in a release that is the program.</summary>
    Public Const AssetName As String = "PrintBill.exe"
    Public Const GitHubApi As String = "https://api.github.com"

    ''' <summary>True for "owner/name" as GitHub allows them; nothing else can end up in a web address.</summary>
    Public Shared Function IsValidRepo(repo As String) As Boolean
        If repo Is Nothing Then Return False
        If Not Regex.IsMatch(repo, "^[A-Za-z0-9](?:[A-Za-z0-9-]{0,38})/[A-Za-z0-9._-]{1,100}\z") Then Return False
        Dim name As String = repo.Substring(repo.IndexOf("/"c) + 1)
        Return name <> "." AndAlso name <> ".."
    End Function

    ''' <summary>The API address of a repository's newest published release.</summary>
    ''' <summary>GitHub's ordinary web site (as opposed to its API, which is rationed per internet address).</summary>
    Public Const GitHubWeb As String = "https://github.com"

    ''' <summary>The web page that sends a browser on to the repository's newest release.</summary>
    Public Shared Function LatestPageUrl(webBase As String, repo As String) As String
        Return webBase.TrimEnd("/"c) & "/" & repo & "/releases/latest"
    End Function

    ''' <summary>
    ''' The version named by where that page sends the browser (".../owner/name/releases/tag/v1.7.3").
    ''' Nothing when the address is not of that kind or does not name a version.
    ''' </summary>
    Public Shared Function VersionFromLatestRedirect(location As String, repo As String) As Version
        If String.IsNullOrWhiteSpace(location) OrElse String.IsNullOrWhiteSpace(repo) Then Return Nothing
        Dim marker As String = "/" & repo.Trim() & "/releases/tag/"
        Dim at As Integer = location.IndexOf(marker, StringComparison.OrdinalIgnoreCase)
        If at < 0 Then Return Nothing
        Dim tag As String = location.Substring(at + marker.Length)
        Dim cut As Integer = tag.IndexOfAny(New Char() {"?"c, "#"c, "/"c})
        If cut >= 0 Then tag = tag.Substring(0, cut)
        Try
            tag = Uri.UnescapeDataString(tag)
        Catch ex As UriFormatException
            Return Nothing
        End Try
        Return ParseVersion(tag)
    End Function

    Public Shared Function LatestReleaseUrl(apiBase As String, repo As String) As String
        If Not IsValidRepo(repo) Then Throw New ArgumentException("Not a GitHub repository name (owner/name): " & repo)
        Return apiBase.TrimEnd("/"c) & "/repos/" & repo & "/releases/latest"
    End Function

    ''' <summary>Reads GitHub's description of a release. Throws FormatException when the text is not one.</summary>
    Public Shared Function ParseRelease(json As String) As ReleaseInfo
        If String.IsNullOrWhiteSpace(json) Then Throw New FormatException("GitHub sent an empty answer.")
        Dim release As ReleaseInfo
        Try
            Dim serializer As New DataContractJsonSerializer(GetType(ReleaseInfo))
            Using stream As New MemoryStream(Encoding.UTF8.GetBytes(json))
                release = TryCast(serializer.ReadObject(stream), ReleaseInfo)
            End Using
        Catch ex As Exception
            Throw New FormatException("GitHub's answer could not be read.", ex)
        End Try
        If release Is Nothing OrElse String.IsNullOrWhiteSpace(release.TagName) Then Throw New FormatException("GitHub's answer does not describe a release.")
        If release.Assets Is Nothing Then release.Assets = New List(Of ReleaseAsset)()
        Return release
    End Function

    ''' <summary>
    ''' The version a release tag stands for: "v1.7.12" or "1.7.12" gives 1.7.12, "v2.0" gives 2.0.0.
    ''' Nothing when the tag is not two or three plain numbers.
    ''' </summary>
    Public Shared Function ParseVersion(tag As String) As Version
        If tag Is Nothing Then Return Nothing
        Dim m As Match = Regex.Match(tag.Trim(), "^[vV]?(\d{1,5})\.(\d{1,5})(?:\.(\d{1,5}))?\z")
        If Not m.Success Then Return Nothing
        Dim build As Integer = If(m.Groups(3).Success, Integer.Parse(m.Groups(3).Value), 0)
        Return New Version(Integer.Parse(m.Groups(1).Value), Integer.Parse(m.Groups(2).Value), build)
    End Function

    ''' <summary>The first three numbers of a version, with missing ones as 0 (so 1.7 equals 1.7.0).</summary>
    Public Shared Function Normalize(v As Version) As Version
        Return New Version(v.Major, v.Minor, Math.Max(0, v.Build))
    End Function

    ''' <summary>True only when candidate is a higher version than current. Never true for the same or an older one.</summary>
    Public Shared Function IsNewer(candidate As Version, current As Version) As Boolean
        If candidate Is Nothing OrElse current Is Nothing Then Return False
        Return Normalize(candidate).CompareTo(Normalize(current)) > 0
    End Function

    ''' <summary>The program file of a release, or Nothing when the release has none (or it is still uploading).</summary>
    Public Shared Function FindAsset(release As ReleaseInfo) As ReleaseAsset
        If release Is Nothing OrElse release.Assets Is Nothing Then Return Nothing
        For Each asset In release.Assets
            If asset Is Nothing OrElse Not String.Equals(asset.Name, AssetName, StringComparison.OrdinalIgnoreCase) Then Continue For
            If Not String.IsNullOrEmpty(asset.State) AndAlso Not String.Equals(asset.State, "uploaded", StringComparison.OrdinalIgnoreCase) Then Continue For
            Return asset
        Next
        Return Nothing
    End Function

    ''' <summary>
    ''' True when a download address is a release file of the expected repository on the expected server.
    ''' Anything else in GitHub's answer is not followed.
    ''' </summary>
    Public Shared Function IsTrustedAssetUrl(url As String, apiBase As String, repo As String) As Boolean
        If String.IsNullOrEmpty(url) OrElse Not IsValidRepo(repo) Then Return False
        Dim prefix As String = apiBase.TrimEnd("/"c) & "/repos/" & repo & "/releases/assets/"
        If Not url.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) Then Return False
        Return Regex.IsMatch(url.Substring(prefix.Length), "^\d{1,20}\z")
    End Function

    ''' <summary>The 64 hex digits of a "sha256:..." checksum, lower case, or Nothing when it is not one.</summary>
    Public Shared Function DigestHex(digest As String) As String
        If digest Is Nothing Then Return Nothing
        Dim m As Match = Regex.Match(digest.Trim(), "^sha256:([0-9a-fA-F]{64})\z")
        Return If(m.Success, m.Groups(1).Value.ToLowerInvariant(), Nothing)
    End Function

    ''' <summary>The SHA-256 checksum of a file as 64 lower-case hex digits.</summary>
    Public Shared Function Sha256Hex(path As String) As String
        Using sha As SHA256 = SHA256.Create()
            Using stream As New FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read)
                Dim hash As Byte() = sha.ComputeHash(stream)
                Dim sb As New StringBuilder(hash.Length * 2)
                For Each b In hash
                    sb.Append(b.ToString("x2"))
                Next
                Return sb.ToString()
            End Using
        End Using
    End Function

    ''' <summary>True when the file has exactly the checksum GitHub gave. False when it differs or no usable checksum was given.</summary>
    Public Shared Function DigestMatches(digest As String, path As String) As Boolean
        Dim expected As String = DigestHex(digest)
        If expected Is Nothing Then Return False
        Return String.Equals(expected, Sha256Hex(path), StringComparison.Ordinal)
    End Function
End Class

''' <summary>
''' The parts of the update's safety net that need neither Windows nor the network, so they can be tested:
''' how a running version says "I am up", how the version that did not start is noted, and the file moves
''' that put the previous version back.
''' </summary>
Public NotInheritable Class UpdateSafety

    Private Sub New()
    End Sub

    ''' <summary>The line a running version leaves to say it is up: version, process, time.</summary>
    Public Shared Function StartedLine(version As Version, processId As Integer, utcNow As DateTime) As String
        Return UpdateCheck.Normalize(version).ToString(3) & "|" & processId.ToString(Globalization.CultureInfo.InvariantCulture) & "|" &
               utcNow.ToString("o", Globalization.CultureInfo.InvariantCulture)
    End Function

    ''' <summary>The version named in such a line; Nothing when it is not one.</summary>
    Public Shared Function StartedVersion(line As String) As Version
        Dim parts As String() = If(line, "").Trim().Split("|"c)
        If parts.Length < 3 Then Return Nothing
        Return VersionOf(parts(0))
    End Function

    ''' <summary>True when the line says that this very version is up.</summary>
    Public Shared Function Confirms(line As String, version As Version) As Boolean
        Dim said As Version = StartedVersion(line)
        Return said IsNot Nothing AndAlso version IsNot Nothing AndAlso said.CompareTo(UpdateCheck.Normalize(version)) = 0
    End Function

    ''' <summary>A version written as text ("1.7.40"); Nothing when the text is not one.</summary>
    Public Shared Function VersionOf(text As String) As Version
        Dim v As Version = Nothing
        If Not Version.TryParse(If(text, "").Trim(), v) Then Return Nothing
        If v.Build < 0 Then Return Nothing
        Return UpdateCheck.Normalize(v)
    End Function

    ''' <summary>
    ''' Puts the previous version back: the new version's file (exe) is moved aside to bad, and the previous
    ''' version's file (previous) takes its place under the usual name. Returns "" when that is done, otherwise
    ''' why not. Whatever happens, a program file is left under the usual name if at all possible: when the
    ''' previous one cannot be moved, the new one is moved back.
    ''' </summary>
    Public Shared Function PutBack(exe As String, previous As String, bad As String, Optional attempts As Integer = 20, Optional waitMs As Integer = 500) As String
        If Not File.Exists(previous) Then Return "the previous version's program file is no longer there"
        Dim moved As Boolean = Not File.Exists(exe)
        Dim why As String = ""
        For attempt As Integer = 1 To Math.Max(1, attempts)
            If moved Then Exit For
            Try
                If File.Exists(bad) Then File.Delete(bad)
                File.Move(exe, bad)
                moved = True
            Catch ex As Exception
                why = ex.Message
                If attempt < attempts Then Threading.Thread.Sleep(waitMs)
            End Try
        Next
        If Not moved Then Return "the new version's program file could not be moved aside (" & why & ")"
        Try
            File.Move(previous, exe)
        Catch ex As Exception
            ' Better the new version than no program file at all.
            Try
                If File.Exists(bad) AndAlso Not File.Exists(exe) Then File.Move(bad, exe)
            Catch
            End Try
            Return "the previous version's program file could not be put back (" & ex.Message & ")"
        End Try
        Return ""
    End Function
End Class
