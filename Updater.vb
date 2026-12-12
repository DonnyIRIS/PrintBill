Option Strict On
Option Explicit On

Imports System
Imports System.Diagnostics
Imports System.IO
Imports System.Net
Imports System.Reflection
Imports System.Security.Cryptography
Imports System.Text

Public Enum UpdateState
    ''' <summary>The newest release is not newer than this copy.</summary>
    UpToDate = 0
    ''' <summary>A newer release with a usable program file exists.</summary>
    Available = 1
    ''' <summary>The check could not be completed; Message says why.</summary>
    Failed = 2
End Enum

''' <summary>What a check for updates found.</summary>
Public Class UpdateCheckResult
    Public Property State As UpdateState
    ''' <summary>One plain sentence for the Settings window.</summary>
    Public Property Message As String = ""
    ''' <summary>The newer version (only when State is Available).</summary>
    Public Property NewVersion As Version
    ''' <summary>The file to download (only when State is Available).</summary>
    Public Property Asset As ReleaseAsset
End Class

''' <summary>
''' Keeps an installed PrintBill up to date from the releases of a GitHub repository:
''' asks GitHub for the newest release, downloads its PrintBill.exe, checks it, and swaps it in.
''' </summary>
Public NotInheritable Class Updater

    Private Sub New()
    End Sub

    ''' <summary>Extra bytes mixed into the encryption of the access token, so only PrintBill's own entry decrypts.</summary>
    Private Shared ReadOnly TokenEntropy As Byte() = Encoding.UTF8.GetBytes("PrintBill.UpdateToken.v1")

    ''' <summary>Largest program file that will be accepted (the real one is well under 1 MB).</summary>
    Private Const MaxDownloadBytes As Long = 50L * 1024 * 1024

    Public Shared ReadOnly Property CurrentVersion As Version
        Get
            Return UpdateCheck.Normalize(Assembly.GetExecutingAssembly().GetName().Version)
        End Get
    End Property

    ''' <summary>Where a downloaded version waits until it is swapped in.</summary>
    Public Shared ReadOnly Property StagedPath As String
        Get
            Return Path.Combine(Installer.InstallDir, "PrintBill.new.exe")
        End Get
    End Property

    ''' <summary>The previous version, kept until the new one has started.</summary>
    Friend Shared ReadOnly Property PreviousPath As String
        Get
            Return Path.Combine(Installer.InstallDir, "PrintBill.old.exe")
        End Get
    End Property

    ''' <summary>A new version that did not start on this PC and was taken out again (see UpdateSupervisor).</summary>
    Friend Shared ReadOnly Property BadPath As String
        Get
            Return Path.Combine(Installer.InstallDir, "PrintBill.bad.exe")
        End Get
    End Property

    ''' <summary>Where a running copy says "I am up" a few seconds after it started (see UpdateSupervisor).</summary>
    Public Shared ReadOnly Property StartedPath As String
        Get
            Return Path.Combine(AppPaths.DataDir, "started.txt")
        End Get
    End Property

    ''' <summary>Where a version that passed its start-up test says what it will do once installed.</summary>
    Private Shared ReadOnly Property SelfTestPassedPath As String
        Get
            Return Path.Combine(AppPaths.DataDir, "selftest-passed.txt")
        End Get
    End Property

    ''' <summary>The version that did not start on this PC and is not to be installed again by itself.</summary>
    Private Shared ReadOnly Property SkipPath As String
        Get
            Return Path.Combine(AppPaths.DataDir, "update-skip.txt")
        End Get
    End Property

    ''' <summary>What a version writes when it passes its start-up test: it says "I am up" after it is installed.</summary>
    Private Const ConfirmsStartLine As String = "confirms-start=1"

    ' ------------------------------------------------- a version that did not start here


    ''' <summary>The version that was taken out again on this PC because it did not start; Nothing when there is none.</summary>
    Public Shared Function SkippedVersion() As Version
        Try
            If Not File.Exists(SkipPath) Then Return Nothing
            Return UpdateSafety.VersionOf(File.ReadAllText(SkipPath))
        Catch
            Return Nothing
        End Try
    End Function

    Public Shared Sub SetSkipped(version As Version)
        Try
            Directory.CreateDirectory(AppPaths.DataDir)
            File.WriteAllText(SkipPath, version.ToString(3))
        Catch
        End Try
    End Sub

    Public Shared Sub ClearSkipped()
        TryDelete(SkipPath)
    End Sub

    ''' <summary>Called by "/selftest" when every step passed.</summary>
    Public Shared Sub NoteSelfTestPassed()
        Try
            File.WriteAllText(SelfTestPassedPath, ConfirmsStartLine & Environment.NewLine & CurrentVersion.ToString(3))
        Catch
        End Try
    End Sub

    ' ------------------------------------------------------------ the token

    ''' <summary>Encrypts an access token for this Windows user (DPAPI). "" stays "".</summary>
    Public Shared Function Protect(token As String) As String
        If String.IsNullOrWhiteSpace(token) Then Return ""
        Dim data As Byte() = ProtectedData.Protect(Encoding.UTF8.GetBytes(token.Trim()), TokenEntropy, DataProtectionScope.CurrentUser)
        Return Convert.ToBase64String(data)
    End Function

    ''' <summary>Decrypts what Protect made. "" when there is nothing saved or it cannot be read (another user, another PC).</summary>
    Public Shared Function Unprotect(stored As String) As String
        If String.IsNullOrWhiteSpace(stored) Then Return ""
        Try
            Dim data As Byte() = ProtectedData.Unprotect(Convert.FromBase64String(stored), TokenEntropy, DataProtectionScope.CurrentUser)
            Return Encoding.UTF8.GetString(data)
        Catch
            Return ""
        End Try
    End Function

    ' ------------------------------------------------------------- checking

    ''' <summary>
    ''' Asks GitHub for the newest release of the repository and compares it with this copy. Never throws.
    ''' token is the plain access token ("" for a public repository).
    ''' </summary>
    Public Shared Function Check(repo As String, token As String, Optional apiBase As String = UpdateCheck.GitHubApi) As UpdateCheckResult
        Return Check(repo, token, CurrentVersion, apiBase, If(String.Equals(apiBase, UpdateCheck.GitHubApi, StringComparison.OrdinalIgnoreCase), UpdateCheck.GitHubWeb, ""))
    End Function

    ''' <summary>webBase: GitHub's web site, for the quick question that comes first ("" leaves it out).</summary>
    Public Shared Function Check(repo As String, token As String, current As Version, apiBase As String, Optional webBase As String = "") As UpdateCheckResult
        Dim result As New UpdateCheckResult() With {.State = UpdateState.Failed}
        repo = If(repo, "").Trim()
        token = If(token, "")
        If Not UpdateCheck.IsValidRepo(repo) Then
            result.Message = "The repository must be written as owner/name, for example " & UpdateCheck.DefaultRepo & "."
            Return result
        End If

        ' A public repository is first asked the way a browser would be: "which release is the newest?" GitHub's
        ' web site answers that without the ration its API has (60 questions an hour for a whole office's internet
        ' address), so every PC can look every few minutes. Only when that names a newer version, or gives no
        ' usable answer, is the API asked, which is also what says what to download and how to check it.
        If token.Length = 0 AndAlso Not String.IsNullOrEmpty(webBase) Then
            Dim seen As Version = NewestOnWeb(webBase, repo)
            If seen IsNot Nothing AndAlso Not UpdateCheck.IsNewer(seen, current) Then
                result.State = UpdateState.UpToDate
                result.Message = "This is the newest version (" & current.ToString(3) & ")."
                Return result
            End If
        End If

        Dim json As String
        Try
            Dim request As HttpWebRequest = OpenRequest(UpdateCheck.LatestReleaseUrl(apiBase, repo), token, "application/vnd.github+json")
            Using response As HttpWebResponse = DirectCast(request.GetResponse(), HttpWebResponse)
                If CInt(response.StatusCode) <> 200 Then
                    result.Message = "GitHub did not give a plain answer for " & repo & " (" & CInt(response.StatusCode).ToString() & "). If the repository was renamed, enter its new name."
                    Return result
                End If
                Using reader As New StreamReader(response.GetResponseStream(), Encoding.UTF8)
                    json = reader.ReadToEnd()
                End Using
            End Using
        Catch ex As WebException
            result.Message = Explain(ex, token.Length > 0)
            Return result
        Catch ex As Exception
            result.Message = "GitHub could not be reached: " & ex.Message
            Return result
        End Try

        Dim release As ReleaseInfo
        Try
            release = UpdateCheck.ParseRelease(json)
        Catch ex As FormatException
            result.Message = ex.Message
            Return result
        End Try

        Dim newest As Version = UpdateCheck.ParseVersion(release.TagName)
        If newest Is Nothing Then
            result.Message = "The newest release is named """ & release.TagName & """, which is not a version number like v1.7.3."
            Return result
        End If
        If release.Draft OrElse release.Prerelease OrElse Not UpdateCheck.IsNewer(newest, current) Then
            result.State = UpdateState.UpToDate
            result.Message = "This is the newest version (" & current.ToString(3) & ")."
            Return result
        End If

        Dim asset As ReleaseAsset = UpdateCheck.FindAsset(release)
        If asset Is Nothing Then
            result.Message = "Version " & newest.ToString(3) & " has been published, but it has no " & UpdateCheck.AssetName & " attached yet."
            Return result
        End If
        If Not UpdateCheck.IsTrustedAssetUrl(asset.ApiUrl, apiBase, repo) Then
            result.Message = "Version " & newest.ToString(3) & " points at a download address that does not belong to " & repo & ", so it was not used."
            Return result
        End If
        If UpdateCheck.DigestHex(asset.Digest) Is Nothing Then
            result.Message = "Version " & newest.ToString(3) & " has no checksum from GitHub, so it cannot be verified and was not used."
            Return result
        End If
        If asset.Size <= 0 OrElse asset.Size > MaxDownloadBytes Then
            result.Message = "Version " & newest.ToString(3) & " has a program file of an unexpected size, so it was not used."
            Return result
        End If

        result.State = UpdateState.Available
        result.NewVersion = newest
        result.Asset = asset
        result.Message = "Version " & newest.ToString(3) & " is available (this is " & current.ToString(3) & ")."
        Return result
    End Function

    ''' <summary>Turns a failed web request into one plain sentence.</summary>
    Private Shared Function Explain(ex As WebException, hasToken As Boolean) As String
        Dim response As HttpWebResponse = TryCast(ex.Response, HttpWebResponse)
        If response Is Nothing Then Return "GitHub could not be reached (" & ex.Message & ")."
        Select Case CInt(response.StatusCode)
            Case 401
                Return "GitHub did not accept the access token. It may have expired; make a new one and enter it in Settings."
            Case 403, 429
                Return "GitHub refused the request for now (too many checks from this network, or the token may not read this repository). It will be tried again later."
            Case 404
                If hasToken Then Return "No release was found. Check the repository name, that the token can read it, and that a release has been published."
                Return "No release was found. If the repository is private, an access token is needed; otherwise check the name and that a release has been published."
            Case Else
                Return "GitHub answered with an error (" & CInt(response.StatusCode).ToString() & ")."
        End Select
    End Function

    ''' <summary>
    ''' The newest release's version as GitHub's web site names it, or Nothing when it gives no usable answer
    ''' (no connection, a private repository, no release yet). Never throws.
    ''' </summary>
    Public Shared Function NewestOnWeb(webBase As String, repo As String) As Version
        Try
            ServicePointManager.SecurityProtocol = ServicePointManager.SecurityProtocol Or SecurityProtocolType.Tls12
            Dim request As HttpWebRequest = DirectCast(WebRequest.Create(UpdateCheck.LatestPageUrl(webBase, repo)), HttpWebRequest)
            request.Method = "HEAD"
            request.UserAgent = "PrintBill/" & CurrentVersion.ToString(3)
            request.Timeout = 15000
            ' The answer wanted is the address it sends on to, so it is not followed.
            request.AllowAutoRedirect = False
            Using response As HttpWebResponse = DirectCast(request.GetResponse(), HttpWebResponse)
                Dim code As Integer = CInt(response.StatusCode)
                If code < 300 OrElse code > 399 Then Return Nothing
                Return UpdateCheck.VersionFromLatestRedirect(response.Headers("Location"), repo)
            End Using
        Catch
            Return Nothing
        End Try
    End Function

    Private Shared Function OpenRequest(url As String, token As String, accept As String) As HttpWebRequest
        ' GitHub requires TLS 1.2 or later; older Windows defaults do not offer it.
        ServicePointManager.SecurityProtocol = ServicePointManager.SecurityProtocol Or SecurityProtocolType.Tls12
        Dim request As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)
        request.Method = "GET"
        request.UserAgent = "PrintBill/" & CurrentVersion.ToString(3)
        request.Accept = accept
        request.Timeout = 20000
        request.ReadWriteTimeout = 30000
        ' Redirects are followed by hand so the access token is never passed on to another server.
        request.AllowAutoRedirect = False
        If Not String.IsNullOrEmpty(token) Then request.Headers(HttpRequestHeader.Authorization) = "Bearer " & token
        Return request
    End Function

    ' ---------------------------------------------------------- downloading

    ''' <summary>
    ''' Downloads the program file of an available update to destinationPath and checks it: size, GitHub's
    ''' checksum, and that it really is PrintBill in the promised version. Throws IOException with a plain
    ''' message when anything is wrong; nothing is left behind in that case.
    ''' </summary>
    Public Shared Sub Download(found As UpdateCheckResult, repo As String, token As String, destinationPath As String,
                               Optional apiBase As String = UpdateCheck.GitHubApi)
        If found Is Nothing OrElse found.State <> UpdateState.Available Then Throw New IOException("There is no update to download.")
        Dim asset As ReleaseAsset = found.Asset
        If Not UpdateCheck.IsTrustedAssetUrl(asset.ApiUrl, apiBase, repo) Then Throw New IOException("The download address does not belong to " & repo & ".")

        Dim partPath As String = destinationPath & ".part"
        Try
            Directory.CreateDirectory(Path.GetDirectoryName(destinationPath))
            Fetch(asset.ApiUrl, token, apiBase, partPath)

            Dim length As Long = New FileInfo(partPath).Length
            If length <> asset.Size Then Throw New IOException("The download is incomplete (" & length.ToString("N0") & " of " & asset.Size.ToString("N0") & " bytes).")
            If Not UpdateCheck.DigestMatches(asset.Digest, partPath) Then Throw New IOException("The downloaded file does not match GitHub's checksum, so it was thrown away.")

            Dim identity As AssemblyName
            Try
                identity = AssemblyName.GetAssemblyName(partPath)
            Catch ex As Exception
                Throw New IOException("The downloaded file is not a program PrintBill can run.")
            End Try
            If Not String.Equals(identity.Name, "PrintBill", StringComparison.Ordinal) Then Throw New IOException("The downloaded file is not PrintBill.")
            If UpdateCheck.Normalize(identity.Version).CompareTo(UpdateCheck.Normalize(found.NewVersion)) <> 0 Then
                Throw New IOException("The downloaded file says it is version " & UpdateCheck.Normalize(identity.Version).ToString(3) &
                                      ", not the promised " & found.NewVersion.ToString(3) & ".")
            End If

            If File.Exists(destinationPath) Then File.Delete(destinationPath)
            File.Move(partPath, destinationPath)
        Catch ex As WebException
            TryDelete(partPath)
            Throw New IOException(Explain(ex, Not String.IsNullOrEmpty(token)))
        Catch
            TryDelete(partPath)
            Throw
        End Try
    End Sub

    ''' <summary>Saves what is at url to a file, following at most five redirects without passing the token along.</summary>
    Private Shared Sub Fetch(url As String, token As String, apiBase As String, targetPath As String)
        Dim secure As Boolean = apiBase.StartsWith("https://", StringComparison.OrdinalIgnoreCase)
        Dim currentUrl As String = url
        Dim sendToken As Boolean = True
        For hop As Integer = 0 To 5
            Dim request As HttpWebRequest = OpenRequest(currentUrl, If(sendToken, token, ""), "application/octet-stream")
            Using response As HttpWebResponse = DirectCast(request.GetResponse(), HttpWebResponse)
                Dim status As Integer = CInt(response.StatusCode)
                If status >= 300 AndAlso status < 400 Then
                    Dim location As String = response.Headers(HttpResponseHeader.Location)
                    If String.IsNullOrEmpty(location) Then Throw New IOException("GitHub sent a redirect without an address.")
                    Dim nextUri As New Uri(New Uri(currentUrl), location)
                    If secure AndAlso nextUri.Scheme <> Uri.UriSchemeHttps Then Throw New IOException("The download was redirected to an address that is not secure, so it was stopped.")
                    If nextUri.Scheme <> Uri.UriSchemeHttps AndAlso nextUri.Scheme <> Uri.UriSchemeHttp Then Throw New IOException("The download was redirected somewhere unexpected.")
                    currentUrl = nextUri.AbsoluteUri
                    sendToken = False
                    Continue For
                End If
                If status <> 200 Then Throw New IOException("The download failed (" & status.ToString() & ").")

                Dim total As Long = 0
                Using source As Stream = response.GetResponseStream()
                    Using target As New FileStream(targetPath, FileMode.Create, FileAccess.Write, FileShare.None)
                        Dim buffer(65535) As Byte
                        Do
                            Dim n As Integer = source.Read(buffer, 0, buffer.Length)
                            If n <= 0 Then Exit Do
                            total += n
                            If total > MaxDownloadBytes Then Throw New IOException("The download is far larger than PrintBill should be, so it was stopped.")
                            target.Write(buffer, 0, n)
                        Loop
                    End Using
                End Using
                Return
            End Using
        Next
        Throw New IOException("The download was redirected too many times.")
    End Sub

    ' ------------------------------------------------------------- swapping

    ''' <summary>
    ''' Runs the downloaded program once with /selftest: it must start and open this user's database.
    ''' Returns "" when it passed, otherwise why it did not.
    ''' </summary>
    Public Shared Function SelfTest(stagedPath As String) As String
        Dim confirmsStart As Boolean
        Return SelfTest(stagedPath, confirmsStart)
    End Function

    ''' <summary>
    ''' As above. confirmsStart comes back True when the tested version says "I am up" once it is installed and
    ''' running, so that the version it replaces can wait for that and put itself back if it does not come.
    ''' (Versions up to 1.7.35 do not, and are installed without that safety net, as before.)
    ''' </summary>
    Public Shared Function SelfTest(stagedPath As String, ByRef confirmsStart As Boolean) As String
        confirmsStart = False
        Try
            TryDelete(AppPaths.SelfTestErrorPath)
            TryDelete(SelfTestPassedPath)
            ' Started through Windows itself, so the test copy is not handed anything this copy has open.
            Dim psi As New ProcessStartInfo(stagedPath, "/selftest") With {
                .UseShellExecute = True, .WindowStyle = ProcessWindowStyle.Hidden, .WorkingDirectory = Path.GetDirectoryName(stagedPath)}
            Using p As Process = Process.Start(psi)
                If p Is Nothing Then Return "the new version could not be started for its start-up test"
                If Not p.WaitForExit(60000) Then
                    Try
                        p.Kill()
                    Catch
                    End Try
                    Return "the new version did not finish its start-up test"
                End If
                If p.ExitCode <> 0 Then
                    Dim reason As String = ""
                    Try
                        If File.Exists(AppPaths.SelfTestErrorPath) Then reason = File.ReadAllText(AppPaths.SelfTestErrorPath).Trim()
                    Catch
                    End Try
                    TryDelete(AppPaths.SelfTestErrorPath)
                    If reason.Length > 200 Then reason = reason.Substring(0, 200)
                    Return "the new version failed its start-up test (code " & p.ExitCode.ToString() & If(reason.Length > 0, ": " & reason, "") & ")"
                End If
            End Using
            Try
                confirmsStart = File.Exists(SelfTestPassedPath) AndAlso File.ReadAllText(SelfTestPassedPath).Contains(ConfirmsStartLine)
            Catch
            End Try
            TryDelete(SelfTestPassedPath)
            Return ""
        Catch ex As Exception
            Return "the new version could not be started (" & ex.Message & ")"
        End Try
    End Function

    ''' <summary>
    ''' Puts the downloaded program in place of the installed one and starts it. The caller must exit
    ''' straight afterwards. If anything fails the installed program is put back and the error is thrown.
    ''' </summary>
    Public Shared Sub Apply(stagedPath As String)
        Dim exe As String = Installer.InstalledExe
        Dim previous As String = PreviousPath
        If File.Exists(previous) Then File.Delete(previous)
        ' A running program cannot be overwritten, but Windows lets it be renamed.
        File.Move(exe, previous)
        Try
            File.Move(stagedPath, exe)
        Catch
            File.Move(previous, exe)
            Throw
        End Try
        ' From here on only the new version's own "I am up" counts (see UpdateSupervisor).
        TryDelete(StartedPath)
        Try
            ' Started through Windows itself (not as a child that is given this copy's open handles): see StartClean.
            Dim psi As New ProcessStartInfo(exe, HandOverSwitch) With {.UseShellExecute = True, .WorkingDirectory = Installer.InstallDir}
            Dim started As Process = Process.Start(psi)
            If started IsNot Nothing Then started.Dispose()
        Catch
            TryDelete(exe)
            File.Move(previous, exe)
            Throw
        End Try
    End Sub

    ''' <summary>What the version being replaced starts the new one with.</summary>
    Public Const HandOverSwitch As String = "/updated"
    ''' <summary>What the new version then starts itself with, afresh.</summary>
    Public Const CleanStartSwitch As String = "/updated-clean"

    ''' <summary>
    ''' Starts this same program again through Windows itself, so that the new copy is given none of the handles
    ''' this one has open (a program started directly by another is handed its open sockets, and the port for
    ''' print jobs then stays "in use" for as long as it runs). False when Windows would not start it.
    ''' </summary>
    Public Shared Function StartClean() As Boolean
        Try
            Dim exe As String = Process.GetCurrentProcess().MainModule.FileName
            Dim psi As New ProcessStartInfo(exe, CleanStartSwitch) With {.UseShellExecute = True, .WorkingDirectory = Path.GetDirectoryName(exe)}
            Dim started As Process = Process.Start(psi)
            If started IsNot Nothing Then started.Dispose()
            Return True
        Catch
            Return False
        End Try
    End Function

    ''' <summary>Removes what an earlier update left behind (the previous version, an unfinished download).</summary>
    Public Shared Sub CleanUp()
        RemovePrevious()
        TryDelete(StagedPath)
        TryDelete(StagedPath & ".part")
    End Sub

    ''' <summary>
    ''' Removes the previous version's program file (and one that was taken out again). The previous version
    ''' stays alive for a moment after an update to see the new one start, so this is tried again a little later.
    ''' </summary>
    Public Shared Sub RemovePrevious()
        TryDelete(PreviousPath)
        TryDelete(BadPath)
    End Sub

    Private Shared Sub TryDelete(path As String)
        Try
            If File.Exists(path) Then File.Delete(path)
        Catch
        End Try
    End Sub
End Class
