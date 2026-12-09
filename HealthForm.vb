Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Drawing
Imports System.Linq
Imports System.Threading
Imports System.Windows.Forms

''' <summary>
''' "Check Printing": looks at PrintBill, the Billing Printer and the real printer, says in plain words what
''' is wrong and what to do, and can remove jobs that are stuck.
''' </summary>
Public Class HealthForm
    Inherits Form

    Private Const TextWidth As Integer = 560

    Private ReadOnly _gather As Func(Of HealthFacts)
    Private ReadOnly _clearStuck As Func(Of String)
    Private ReadOnly _lblHeadline As New Label()
    Private ReadOnly _lblWhen As New Label()
    Private ReadOnly _scroll As New Panel()
    Private ReadOnly _btnAgain As Button = Ui.MakeButton("Check &again")
    Private ReadOnly _btnClear As Button = Ui.MakeButton("C&lear stuck jobs…")
    Private ReadOnly _btnCopy As Button = Ui.MakeButton("&Copy report")
    Private ReadOnly _btnClose As Button = Ui.MakeButton("Close")
    Private _facts As HealthFacts
    Private _findings As New List(Of HealthFinding)()
    Private _checking As Boolean
    Private _closed As Boolean

    ''' <param name="gather">Collects the facts. Called on a background thread; may take a few seconds.</param>
    ''' <param name="clearStuck">Removes the stuck jobs and returns what was done, in words. Called on the UI thread.</param>
    Public Sub New(gather As Func(Of HealthFacts), clearStuck As Func(Of String))
        _gather = gather
        _clearStuck = clearStuck

        SuspendLayout()
        Ui.Prepare(Me)
        Text = "Check Printing - " & Ui.Title
        FormBorderStyle = FormBorderStyle.FixedDialog
        MaximizeBox = False
        MinimizeBox = False
        StartPosition = FormStartPosition.CenterScreen
        AutoSize = True
        AutoSizeMode = AutoSizeMode.GrowAndShrink

        Dim root As TableLayoutPanel = Ui.MakeTable(1)
        root.Padding = New Padding(16)
        root.Location = New Point(0, 0)

        _lblHeadline.AutoSize = True
        _lblHeadline.UseMnemonic = False
        _lblHeadline.MaximumSize = New Size(TextWidth + 40, 0)
        _lblHeadline.Font = New Font(SystemFonts.MessageBoxFont.FontFamily, SystemFonts.MessageBoxFont.SizeInPoints + 2.0F, FontStyle.Bold)
        _lblHeadline.Margin = New Padding(3, 0, 3, 2)
        root.Controls.Add(_lblHeadline)

        _lblWhen.AutoSize = True
        _lblWhen.ForeColor = SystemColors.GrayText
        _lblWhen.Margin = New Padding(3, 0, 3, 8)
        root.Controls.Add(_lblWhen)

        _scroll.AutoScroll = True
        _scroll.BorderStyle = BorderStyle.FixedSingle
        _scroll.BackColor = SystemColors.Window
        _scroll.Size = New Size(TextWidth + 70, 360)
        _scroll.Margin = New Padding(3, 0, 3, 8)
        root.Controls.Add(_scroll)

        Dim buttons As FlowLayoutPanel = Ui.MakeFlow(_btnAgain, _btnClear, _btnCopy, _btnClose)
        buttons.Anchor = AnchorStyles.Right
        buttons.Margin = New Padding(0, 4, 0, 0)
        root.Controls.Add(buttons)

        Controls.Add(root)
        CancelButton = _btnClose
        AddHandler _btnAgain.Click, Sub() StartCheck()
        AddHandler _btnClear.Click, AddressOf OnClearClick
        AddHandler _btnCopy.Click, AddressOf OnCopyClick
        AddHandler _btnClose.Click, Sub() Close()
        ResumeLayout(False)
        PerformLayout()
    End Sub

    Protected Overrides Sub OnShown(e As EventArgs)
        MyBase.OnShown(e)
        StartCheck()
    End Sub

    Protected Overrides Sub OnFormClosed(e As FormClosedEventArgs)
        _closed = True
        MyBase.OnFormClosed(e)
    End Sub

    ''' <summary>Looks again. Safe to call while a check is already running (it is then left to finish).</summary>
    Public Sub StartCheck()
        If _checking OrElse _closed Then Return
        _checking = True
        _btnAgain.Enabled = False
        _btnClear.Enabled = False
        _btnCopy.Enabled = False
        _lblHeadline.ForeColor = SystemColors.ControlText
        _lblHeadline.Text = "Checking…"
        _lblWhen.Text = "Looking at PrintBill, the Billing Printer and the printer. This takes a few seconds."
        Dim worker As New Thread(
            Sub()
                Dim facts As HealthFacts = Nothing
                Dim problem As String = Nothing
                Try
                    facts = _gather()
                Catch ex As Exception
                    problem = ex.Message
                End Try
                Try
                    BeginInvoke(New Action(Sub() ShowResult(facts, problem)))
                Catch
                    ' The window was closed meanwhile.
                End Try
            End Sub)
        worker.IsBackground = True
        worker.Start()
    End Sub

    Private Sub ShowResult(facts As HealthFacts, problem As String)
        _checking = False
        _btnAgain.Enabled = True
        If facts Is Nothing Then
            _lblHeadline.ForeColor = Color.Firebrick
            _lblHeadline.Text = "The check could not be completed"
            _lblWhen.Text = If(problem, "")
            Return
        End If
        _facts = facts
        _findings = PrintHealth.Evaluate(facts)
        Dim worst As HealthLevel = If(_findings.Count = 0, HealthLevel.Ok, _findings.Max(Function(x) x.Level))
        _lblHeadline.ForeColor = If(worst = HealthLevel.Problem, Color.Firebrick, If(worst = HealthLevel.Warning, Color.FromArgb(150, 90, 0), Color.FromArgb(0, 110, 40)))
        _lblHeadline.Text = PrintHealth.Headline(_findings)
        _lblWhen.Text = "Checked at " & facts.CheckedAt.ToString("h:mm:ss tt") & " for " & facts.UserName & " on " & facts.Computer & "."
        _btnCopy.Enabled = True
        _btnClear.Enabled = _clearStuck IsNot Nothing AndAlso
            (PrintHealth.JobsInTrouble(facts.Billing).Count > 0 OrElse PrintHealth.JobsInTrouble(facts.Target).Count > 0)
        Fill()
    End Sub

    Private Sub Fill()
        _scroll.SuspendLayout()
        For Each old As Control In _scroll.Controls.Cast(Of Control)().ToList()
            _scroll.Controls.Remove(old)
            old.Dispose()
        Next
        Dim table As New TableLayoutPanel() With {.ColumnCount = 2, .AutoSize = True, .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                                                  .Location = New Point(0, 0), .Padding = New Padding(8, 6, 8, 6), .BackColor = SystemColors.Window}
        table.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        table.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        ' Problems first, then notes, then what is fine.
        For Each finding In _findings.OrderByDescending(Function(x) If(x.Level = HealthLevel.Info, 0, CInt(x.Level) + 1)).ToList()
            Dim mark As New Label() With {.AutoSize = True, .Margin = New Padding(3, 6, 6, 0), .UseMnemonic = False,
                                          .Font = New Font(SystemFonts.MessageBoxFont, FontStyle.Bold)}
            Select Case finding.Level
                Case HealthLevel.Problem
                    mark.Text = "✖"
                    mark.ForeColor = Color.Firebrick
                Case HealthLevel.Warning
                    mark.Text = "!"
                    mark.ForeColor = Color.FromArgb(180, 110, 0)
                Case HealthLevel.Info
                    mark.Text = "i"
                    mark.ForeColor = SystemColors.GrayText
                Case Else
                    mark.Text = "✔"
                    mark.ForeColor = Color.FromArgb(0, 130, 50)
            End Select
            table.Controls.Add(mark)

            Dim text As New TableLayoutPanel() With {.ColumnCount = 1, .AutoSize = True, .AutoSizeMode = AutoSizeMode.GrowAndShrink, .Margin = New Padding(0, 0, 0, 6)}
            text.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
            text.Controls.Add(New Label() With {.Text = finding.Title, .AutoSize = True, .UseMnemonic = False, .MaximumSize = New Size(TextWidth, 0),
                                                .Margin = New Padding(0, 6, 0, 1), .Font = New Font(SystemFonts.MessageBoxFont, FontStyle.Bold)})
            If finding.Detail.Length > 0 Then
                text.Controls.Add(New Label() With {.Text = finding.Detail, .AutoSize = True, .UseMnemonic = False, .MaximumSize = New Size(TextWidth, 0), .Margin = New Padding(0, 0, 0, 1)})
            End If
            If finding.Fix.Length > 0 Then
                text.Controls.Add(New Label() With {.Text = "What to do: " & finding.Fix, .AutoSize = True, .UseMnemonic = False, .MaximumSize = New Size(TextWidth, 0),
                                                    .Margin = New Padding(0, 0, 0, 1), .ForeColor = Color.FromArgb(0, 70, 140)})
            End If
            table.Controls.Add(text)
        Next
        _scroll.Controls.Add(table)
        _scroll.ResumeLayout(True)
        _scroll.AutoScrollPosition = New Point(0, 0)
    End Sub

    Private Sub OnClearClick(sender As Object, e As EventArgs)
        If _facts Is Nothing OrElse _clearStuck Is Nothing Then Return
        Dim count As Integer = PrintHealth.JobsInTrouble(_facts.Billing).Count + PrintHealth.JobsInTrouble(_facts.Target).Count
        If Not Ui.Confirm(Me, "Remove " & PrintHealth.CountOf(count, "stuck job") & " from the print queue?" & Environment.NewLine & Environment.NewLine &
                          "They will not print. Anything that should still be printed has to be printed again." & Environment.NewLine &
                          "A job that was already billed is taken off the print log.") Then Return
        Dim done As String
        Try
            done = _clearStuck()
        Catch ex As Exception
            done = "The jobs could not be removed: " & ex.Message
        End Try
        Ui.Info(Me, done)
        StartCheck()
    End Sub

    Private Sub OnCopyClick(sender As Object, e As EventArgs)
        If _facts Is Nothing Then Return
        Try
            Clipboard.SetText(HealthCheck.FullReport(_facts, _findings))
            _lblWhen.Text = "The report is on the clipboard. Paste it into an e-mail or a note."
        Catch ex As Exception
            Ui.Warn(Me, "The report could not be copied: " & ex.Message)
        End Try
    End Sub
End Class
