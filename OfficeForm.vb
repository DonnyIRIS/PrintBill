Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Drawing
Imports System.Linq
Imports System.Windows.Forms

''' <summary>
''' "Office Billing": joins this PC to the office's shared billing, shows whether it is working and who has
''' been heard from, and hands out the office key for the other PCs.
''' </summary>
Public Class OfficeForm
    Inherits Form

    Private Const TextWidth As Integer = 560

    Private ReadOnly _admin As OfficeAdmin
    Private ReadOnly _lblState As New Label()
    Private ReadOnly _lblDetail As New Label()
    Private ReadOnly _lblPeople As New Label()
    Private ReadOnly _btnStart As Button = Ui.MakeButton("&Start office billing…")
    Private ReadOnly _btnJoin As Button = Ui.MakeButton("&Join with an office key…")
    Private ReadOnly _btnCopy As Button = Ui.MakeButton("&Copy office key")
    Private ReadOnly _btnRefresh As Button = Ui.MakeButton("Send and &receive now")
    Private ReadOnly _btnLeave As Button = Ui.MakeButton("&Leave…")
    Private ReadOnly _btnClose As Button = Ui.MakeButton("Close")

    Public Sub New(admin As OfficeAdmin)
        _admin = admin

        SuspendLayout()
        Ui.Prepare(Me)
        Text = "Office Billing - " & Ui.Title
        FormBorderStyle = FormBorderStyle.FixedDialog
        MaximizeBox = False
        MinimizeBox = False
        StartPosition = FormStartPosition.CenterScreen
        AutoSize = True
        AutoSizeMode = AutoSizeMode.GrowAndShrink

        Dim root As TableLayoutPanel = Ui.MakeTable(1)
        root.Padding = New Padding(16)
        root.Location = New Point(0, 0)

        Dim intro As Label = Ui.MakeHint(
            "Office billing lets one person see the printing of everyone who uses PrintBill. Each PC sends its own print log to the office's private " &
            "GitHub repository every 15 minutes, encrypted with a code only the office's PCs have, and collects everyone else's. " &
            "The combined log is in the Print Log under ""Everyone in the office"".", TextWidth)
        intro.Margin = New Padding(3, 0, 3, 10)
        root.Controls.Add(intro)

        _lblState.AutoSize = True
        _lblState.UseMnemonic = False
        _lblState.MaximumSize = New Size(TextWidth, 0)
        _lblState.Font = New Font(SystemFonts.MessageBoxFont.FontFamily, SystemFonts.MessageBoxFont.SizeInPoints + 1.0F, FontStyle.Bold)
        _lblState.Margin = New Padding(3, 0, 3, 2)
        root.Controls.Add(_lblState)
        For Each label In {_lblDetail, _lblPeople}
            label.AutoSize = True
            label.UseMnemonic = False
            label.MaximumSize = New Size(TextWidth, 0)
            label.Margin = New Padding(3, 2, 3, 6)
            root.Controls.Add(label)
        Next

        Dim setup As FlowLayoutPanel = Ui.MakeFlow(_btnStart, _btnJoin, _btnCopy)
        setup.Margin = New Padding(0, 6, 0, 0)
        root.Controls.Add(setup)
        Dim keyHint As Label = Ui.MakeHint(
            "Start is done once, on the first PC: it needs the repository's name and an access token for it, and makes the office key. " &
            "Every other PC only needs Join and that key. Treat the office key like a password: whoever has it can read and change the office's billing.", TextWidth)
        keyHint.Margin = New Padding(3, 2, 3, 10)
        root.Controls.Add(keyHint)

        Dim bottom As FlowLayoutPanel = Ui.MakeFlow(_btnRefresh, _btnLeave, _btnClose)
        bottom.Anchor = AnchorStyles.Right
        bottom.Margin = New Padding(0, 4, 0, 0)
        root.Controls.Add(bottom)

        Controls.Add(root)
        CancelButton = _btnClose
        AddHandler _btnStart.Click, AddressOf OnStartClick
        AddHandler _btnJoin.Click, AddressOf OnJoinClick
        AddHandler _btnCopy.Click, AddressOf OnCopyClick
        AddHandler _btnRefresh.Click, AddressOf OnRefreshClick
        AddHandler _btnLeave.Click, AddressOf OnLeaveClick
        AddHandler _btnClose.Click, Sub() Close()
        ResumeLayout(False)
        PerformLayout()
        ShowState()
    End Sub

    ''' <summary>Fills in whether this PC takes part, how the last round went and who has been heard from.</summary>
    Public Sub ShowState()
        Dim key As OfficeKey = _admin.Key()
        Dim joined As Boolean = key IsNot Nothing
        _btnCopy.Enabled = joined
        _btnRefresh.Enabled = joined
        _btnLeave.Enabled = joined
        If Not joined Then
            _lblState.ForeColor = SystemColors.ControlText
            _lblState.Text = "This PC is not part of an office's billing."
            _lblDetail.Text = "Its print log stays on this PC only."
            _lblPeople.Text = ""
            Return
        End If
        Dim status As String = _admin.Status()
        Dim problem As Boolean = status.StartsWith("Could not", StringComparison.Ordinal)
        _lblState.ForeColor = If(problem, Color.Firebrick, Color.FromArgb(0, 110, 40))
        _lblState.Text = If(problem, "This PC is part of the office's billing, but the last update did not work.", "This PC is part of the office's billing.")
        _lblDetail.Text = "Repository: " & key.Repo & If(key.Branch.Length > 0, " (" & key.Branch & ")", "") & Environment.NewLine & status
        Dim people As List(Of OfficePerson)
        Try
            people = _admin.Load().People
        Catch
            people = New List(Of OfficePerson)()
        End Try
        _lblPeople.Text = PeopleText(people, DateTime.Now)
    End Sub

    ''' <summary>Who else has sent billing, and when each last did.</summary>
    Public Shared Function PeopleText(people As List(Of OfficePerson), now As DateTime) As String
        If people.Count = 0 Then Return "Nothing has been received from anyone else yet."
        Dim lines As New List(Of String) From {"Received from " & PrintHealth.CountOf(people.Count, "other person").Replace("persons", "people") & ":"}
        For Each person In people.Take(25)
            lines.Add("   " & person.User & " on " & person.Computer & "  -  " & PrintHealth.CountOf(person.Jobs, "job") &
                      If(person.LastSent = DateTime.MinValue, "", ", last sent " & PrintHealth.Ago(person.LastSent, now)))
        Next
        If people.Count > 25 Then lines.Add("   and " & PrintHealth.CountOf(people.Count - 25, "more"))
        Return String.Join(Environment.NewLine, lines)
    End Function

    Private Sub Use(key As OfficeKey, firstPc As Boolean)
        Dim result As OfficeApplyResult
        Cursor = Cursors.WaitCursor
        Try
            result = _admin.Apply(key)
        Finally
            Cursor = Cursors.Default
        End Try
        If Not result.Ok Then
            Ui.Warn(Me, result.Message)
            Return
        End If
        ShowState()
        If firstPc Then
            Try
                Clipboard.SetText(key.ToText())
            Catch
            End Try
            Ui.Info(Me, "Office billing is on for this PC." & If(result.Message.Length > 0, Environment.NewLine & Environment.NewLine & result.Message, "") &
                    Environment.NewLine & Environment.NewLine &
                    "The office key is now on the clipboard. Paste it somewhere safe (a password manager, or a note only you keep), then on each other PC " &
                    "open Office Billing from the PrintBill icon and choose Join with an office key." & Environment.NewLine & Environment.NewLine &
                    "Copy office key in this window puts it on the clipboard again at any time.")
        Else
            Ui.Info(Me, "This PC has joined the office's billing." & If(result.Message.Length > 0, Environment.NewLine & Environment.NewLine & result.Message, ""))
        End If
    End Sub

    Private Sub OnStartClick(sender As Object, e As EventArgs)
        If _admin.Key() IsNot Nothing AndAlso
           Not Ui.Confirm(Me, "This PC already has an office key." & Environment.NewLine & Environment.NewLine &
                          "Starting again makes a NEW key. Every other PC then has to be given the new key, and what was sent with the old one can no longer be read. Go on?") Then Return
        Dim repo As String = Ui.AskText(Me, "Start office billing (1 of 2)", "Private GitHub repository for the office's billing, as owner/name:",
                                        "For example: DonnyIRIS/PrintBill-office-data. It must be private, and not the repository PrintBill itself comes from.", "", 100)
        If repo Is Nothing Then Return
        If Not UpdateCheck.IsValidRepo(repo) Then
            Ui.Warn(Me, "That is not a repository name. It looks like owner/name, for example DonnyIRIS/PrintBill-office-data.")
            Return
        End If
        If String.Equals(repo, UpdateCheck.DefaultRepo, StringComparison.OrdinalIgnoreCase) Then
            Ui.Warn(Me, "That is the repository PrintBill itself comes from. It is public, and it is what updates every PC, so the office's billing must not go there. Use a separate private repository.")
            Return
        End If
        Dim token As String = Ui.AskText(Me, "Start office billing (2 of 2)", "Access token for that repository:",
                                         "A fine-grained token that can reach only this repository, with Contents set to ""Read and write"". It starts with github_pat_.", "", 300)
        If String.IsNullOrWhiteSpace(token) Then Return
        Use(OfficeKey.Create(repo, token), True)
    End Sub

    Private Sub OnJoinClick(sender As Object, e As EventArgs)
        Dim pasted As String = Ui.AskText(Me, "Join with an office key", "Office key from the first PC:", "It starts with PBOFFICE1- and is one long line. Paste it with Ctrl+V.", "", 2000)
        If String.IsNullOrWhiteSpace(pasted) Then Return
        Dim key As OfficeKey = OfficeKey.Parse(pasted)
        If key Is Nothing Then
            Ui.Warn(Me, "That is not an office key, or part of it is missing. Copy the whole line again from the first PC (Office Billing > Copy office key).")
            Return
        End If
        Use(key, False)
    End Sub

    Private Sub OnCopyClick(sender As Object, e As EventArgs)
        Dim key As OfficeKey = _admin.Key()
        If key Is Nothing Then Return
        Try
            Clipboard.SetText(key.ToText())
            Ui.Info(Me, "The office key is on the clipboard." & Environment.NewLine & Environment.NewLine &
                    "Treat it like a password: whoever has it can read and change the office's billing. Do not e-mail it or leave it in a shared document.")
        Catch ex As Exception
            Ui.Warn(Me, "The key could not be copied: " & ex.Message)
        End Try
    End Sub

    Private Sub OnRefreshClick(sender As Object, e As EventArgs)
        _btnRefresh.Enabled = False
        _lblDetail.Text = "Sending and receiving…"
        _admin.Refresh(Sub()
                           If Not IsDisposed Then ShowState()
                       End Sub)
    End Sub

    Private Sub OnLeaveClick(sender As Object, e As EventArgs)
        If Not Ui.Confirm(Me, "Take this PC out of the office's billing?" & Environment.NewLine & Environment.NewLine &
                          "Its print log stays on this PC and is no longer sent. What it has already sent stays in the office's repository, and what it received from others is removed from this PC.") Then Return
        Ui.Info(Me, _admin.Leave())
        ShowState()
    End Sub
End Class
