Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Drawing
Imports System.Threading
Imports System.Windows.Forms

''' <summary>
''' Shown for every held print job: asks for the billing number and Color / Black &amp; White,
''' then releases the job to the printer. OK means it was printed; Cancel means it was discarded.
''' </summary>
Public Class PromptForm
    Inherits Form

    Private ReadOnly _job As HeldJob
    Private ReadOnly _settings As AppSettings
    Private ReadOnly _release As Action(Of HeldJob, Action(Of Long, Long))

    Private ReadOnly _cboBilling As New ComboBox()
    Private ReadOnly _lblClient As New Label()
    Private ReadOnly _clientNames As IDictionary(Of String, String)
    Private ReadOnly _numPages As New NumericUpDown()
    Private ReadOnly _optBw As New RadioButton()
    Private ReadOnly _optColor As New RadioButton()
    Private ReadOnly _lblCost As New Label()
    Private ReadOnly _lblStatus As New Label()
    Private ReadOnly _progress As New ProgressBar()
    Private ReadOnly _btnPrint As Button = Ui.MakeButton("Print")
    Private ReadOnly _btnCancel As Button = Ui.MakeButton("Cancel print")

    ''' <summary>Jobs this long are confirmed before printing, in case the count is wrong.</summary>
    Private Const LargeJobPages As Integer = 250

    ''' <summary>The fonts this window made for itself; given back to Windows when it closes instead of some time later.</summary>
    Private ReadOnly _ownFonts As New List(Of Font)()

    Private _busy As Boolean
    Private _printed As Boolean
    Private _discarded As Boolean
    Private _shuttingDown As Boolean
    Private _closeWhenIdle As Boolean
    Private ReadOnly _progressClock As Stopwatch = Stopwatch.StartNew()

    ''' <summary>What the user entered (valid after ShowDialog returns OK).</summary>
    Public ReadOnly Property BillingNumber As String
        Get
            Return _cboBilling.Text.Trim()
        End Get
    End Property

    Public ReadOnly Property Pages As Integer
        Get
            Return CInt(_numPages.Value)
        End Get
    End Property

    ''' <summary>True only when the user confirmed "Cancel print" (as opposed to PrintBill shutting down).</summary>
    Public ReadOnly Property Discarded As Boolean
        Get
            Return _discarded
        End Get
    End Property

    Public ReadOnly Property IsColor As Boolean
        Get
            Return _optColor.Checked
        End Get
    End Property

    ''' <param name="clientNames">Client name per billing number (may be Nothing); shown under the box once a known number is typed.</param>
    Public Sub New(job As HeldJob, settings As AppSettings, recentBillingNumbers As IList(Of String),
                   clientNames As IDictionary(Of String, String), waitingAfterThis As Integer,
                   release As Action(Of HeldJob, Action(Of Long, Long)))
        _job = job
        _settings = settings
        _release = release
        _clientNames = clientNames

        SuspendLayout()
        Ui.Prepare(Me)
        Text = "PrintBill - billing number needed"
        FormBorderStyle = FormBorderStyle.FixedDialog
        MaximizeBox = False
        MinimizeBox = False
        StartPosition = FormStartPosition.CenterScreen
        TopMost = True
        ShowInTaskbar = True
        AutoSize = True
        AutoSizeMode = AutoSizeMode.GrowAndShrink

        Dim root As TableLayoutPanel = Ui.MakeTable(2)
        root.Padding = New Padding(14)
        root.Location = New Point(0, 0)

        Dim headingFont As New Font(SystemFonts.MessageBoxFont.FontFamily, SystemFonts.MessageBoxFont.SizeInPoints + 2.0F, FontStyle.Bold)
        _ownFonts.Add(headingFont)
        Dim heading As New Label() With {
            .Text = "Enter a billing number to print this document",
            .AutoSize = True,
            .Font = headingFont,
            .Margin = New Padding(3, 0, 3, 12)}
        root.Controls.Add(heading, 0, 0)
        root.SetColumnSpan(heading, 2)

        ' Document
        Dim docName As String = job.DisplayName
        If docName.Length > 140 Then docName = docName.Substring(0, 139) & "…"
        root.Controls.Add(Ui.MakeLabel("Document:"), 0, 1)
        root.Controls.Add(New Label() With {.Text = docName, .AutoSize = True, .MaximumSize = New Size(360, 0), .Margin = New Padding(3, 6, 3, 6), .UseMnemonic = False}, 1, 1)

        ' Billing number
        root.Controls.Add(Ui.MakeLabel("&Billing number:"), 0, 2)
        ' Names for screen readers and for the automatic checks, which find the controls by them.
        _cboBilling.Name = "billing"
        _numPages.Name = "pages"
        _optBw.Name = "blackwhite"
        _optColor.Name = "color"
        _btnPrint.Name = "print"
        _btnCancel.Name = "cancel"
        _lblStatus.Name = "status"
        _cboBilling.DropDownStyle = ComboBoxStyle.DropDown
        _cboBilling.Width = 240
        _cboBilling.MaxLength = 100
        _cboBilling.Margin = New Padding(3, 4, 3, 4)
        If recentBillingNumbers IsNot Nothing Then
            For Each number In recentBillingNumbers
                _cboBilling.Items.Add(number)
            Next
        End If
        ' Suggest only, never fill in the rest: typing 1 and pressing Enter has to mean billing number 1
        ' (no charge), not the first earlier number that happens to start with 1.
        _cboBilling.AutoCompleteMode = AutoCompleteMode.Suggest
        _cboBilling.AutoCompleteSource = AutoCompleteSource.ListItems
        ' The client the number belongs to, so a mistyped number is noticed before it is billed.
        _lblClient.AutoSize = True
        _lblClient.UseMnemonic = False
        _lblClient.ForeColor = SystemColors.GrayText
        _lblClient.Margin = New Padding(3, 0, 3, 4)
        _lblClient.MaximumSize = New Size(360, 0)
        _lblClient.Visible = clientNames IsNot Nothing AndAlso clientNames.Count > 0
        Dim billingPanel As New FlowLayoutPanel() With {
            .FlowDirection = FlowDirection.TopDown, .AutoSize = True, .AutoSizeMode = AutoSizeMode.GrowAndShrink,
            .WrapContents = False, .Margin = New Padding(0)}
        billingPanel.Controls.Add(_cboBilling)
        billingPanel.Controls.Add(_lblClient)
        root.Controls.Add(billingPanel, 1, 2)
        AddHandler _cboBilling.TextChanged, Sub() UpdateClient()
        AddHandler _cboBilling.TextChanged, Sub() UpdateCost()
        UpdateClient()

        ' Color / B&W
        root.Controls.Add(Ui.MakeLabel("Printed in:"), 0, 3)
        _optBw.Text = "Black && &White  (" & Ui.Price(settings.PriceBw) & " per page)"
        _optBw.AutoSize = True
        _optBw.Margin = New Padding(3, 4, 3, 0)
        _optColor.Text = "&Color  (" & Ui.Price(settings.PriceColor) & " per page)"
        _optColor.AutoSize = True
        _optColor.Margin = New Padding(3, 2, 3, 4)
        Dim typePanel As New FlowLayoutPanel() With {
            .FlowDirection = FlowDirection.TopDown, .AutoSize = True, .AutoSizeMode = AutoSizeMode.GrowAndShrink,
            .WrapContents = False, .Margin = New Padding(0)}
        typePanel.Controls.Add(_optBw)
        typePanel.Controls.Add(_optColor)
        root.Controls.Add(typePanel, 1, 3)
        Dim suggested As Boolean? = job.SuggestedColor
        If suggested.HasValue Then
            _optColor.Checked = suggested.Value
            _optBw.Checked = Not suggested.Value
        End If

        ' Pages
        root.Controls.Add(Ui.MakeLabel("&Pages:"), 0, 4)
        _numPages.Minimum = 1
        _numPages.Maximum = 1000000
        _numPages.Value = Math.Max(1, Math.Min(1000000, job.SuggestedPages))
        _numPages.Width = 80
        _numPages.Margin = New Padding(3, 4, 8, 4)
        Dim pagesHint As New Label() With {
            .Text = job.PageSource, .AutoSize = True, .ForeColor = SystemColors.GrayText,
            .Margin = New Padding(0, 7, 3, 0), .MaximumSize = New Size(270, 0), .UseMnemonic = False}
        root.Controls.Add(Ui.MakeFlow(_numPages, pagesHint), 1, 4)

        ' Cost
        root.Controls.Add(Ui.MakeLabel("Cost:"), 0, 5)
        _lblCost.AutoSize = True
        _lblCost.Font = New Font(SystemFonts.MessageBoxFont.FontFamily, SystemFonts.MessageBoxFont.SizeInPoints + 3.0F, FontStyle.Bold)
        _ownFonts.Add(_lblCost.Font)
        _lblCost.Margin = New Padding(3, 3, 3, 6)
        root.Controls.Add(_lblCost, 1, 5)

        ' Status and progress
        _lblStatus.AutoSize = True
        _lblStatus.MaximumSize = New Size(470, 0)
        _lblStatus.Margin = New Padding(3, 4, 3, 4)
        _lblStatus.UseMnemonic = False
        ' A document that has been held for a while (PrintBill was stopped, or nobody answered) says since when,
        ' so that a prompt for something printed days ago is recognised as that.
        Dim notes As New List(Of String)()
        Dim heldLong As Boolean = job.ReceivedAt > DateTime.MinValue AndAlso (DateTime.Now - job.ReceivedAt).TotalMinutes >= 30
        If heldLong Then
            notes.Add("This document was printed on " & job.ReceivedAt.ToString("dddd, MMMM d") & " at " & job.ReceivedAt.ToString("h:mm tt") & " and has been waiting since.")
        End If
        If waitingAfterThis > 0 Then notes.Add(waitingAfterThis.ToString() & If(waitingAfterThis = 1, " more job is", " more jobs are") & " waiting after this one.")
        _lblStatus.Text = String.Join(" ", notes)
        ' "Printed two days ago" is something to notice; "2 more are waiting" is only a remark.
        _lblStatus.ForeColor = If(heldLong, SystemColors.ControlText, SystemColors.GrayText)
        root.Controls.Add(_lblStatus, 0, 6)
        root.SetColumnSpan(_lblStatus, 2)

        _progress.Minimum = 0
        _progress.Maximum = 1000
        _progress.Height = 12
        _progress.Width = 470
        _progress.Visible = False
        _progress.Margin = New Padding(3, 0, 3, 6)
        root.Controls.Add(_progress, 0, 7)
        root.SetColumnSpan(_progress, 2)

        ' Buttons
        Dim buttons As FlowLayoutPanel = Ui.MakeFlow(_btnPrint, _btnCancel)
        buttons.Anchor = AnchorStyles.Right
        buttons.Margin = New Padding(0, 8, 0, 0)
        root.Controls.Add(buttons, 0, 8)
        root.SetColumnSpan(buttons, 2)

        Controls.Add(root)
        AcceptButton = _btnPrint
        CancelButton = _btnCancel

        AddHandler _btnPrint.Click, AddressOf OnPrintClick
        AddHandler _numPages.ValueChanged, Sub() UpdateCost()
        AddHandler _numPages.TextChanged, Sub() UpdateCost()
        AddHandler _optBw.CheckedChanged, Sub() UpdateCost()
        AddHandler _optColor.CheckedChanged, Sub() UpdateCost()
        UpdateCost()

        ResumeLayout(False)
        PerformLayout()
    End Sub

    Protected Overrides Sub OnShown(e As EventArgs)
        MyBase.OnShown(e)
        Activate()
        _cboBilling.Focus()
    End Sub

    Private Sub UpdateClient()
        If Not _lblClient.Visible Then Return
        Dim name As String = Store.ClientNameOf(_clientNames, _cboBilling.Text.Trim())
        _lblClient.Text = If(name.Length > 0, "Client: " & name, " ")
    End Sub

    Private Sub UpdateCost()
        If Not _optBw.Checked AndAlso Not _optColor.Checked Then
            _lblCost.Text = "choose Black && White or Color"
            _lblCost.ForeColor = SystemColors.GrayText
        ElseIf Pricing.IsNoCharge(_cboBilling.Text) Then
            _lblCost.Text = Ui.Money(0D) & "  (no charge)"
            _lblCost.ForeColor = SystemColors.ControlText
        Else
            _lblCost.Text = Ui.Money(Pricing.Total(TypedPages(), _settings.PriceFor(_optColor.Checked)))
            _lblCost.ForeColor = SystemColors.ControlText
        End If
    End Sub

    ''' <summary>The page count as currently typed, without disturbing the box while the user is typing.</summary>
    Private Function TypedPages() As Integer
        Dim n As Integer
        If Integer.TryParse(_numPages.Text, Globalization.NumberStyles.AllowThousands, Globalization.CultureInfo.CurrentCulture, n) Then
            Return Math.Max(1, Math.Min(1000000, n))
        End If
        Return CInt(_numPages.Value)
    End Function

    Private Sub ShowProblem(text As String)
        _lblStatus.ForeColor = Color.Firebrick
        _lblStatus.Text = text
    End Sub

    Private Sub OnPrintClick(sender As Object, e As EventArgs)
        If _busy Then Return
        If BillingNumber.Length = 0 Then
            ShowProblem("Enter a billing number first.")
            _cboBilling.Focus()
            Return
        End If
        If Not _optBw.Checked AndAlso Not _optColor.Checked Then
            ' Deliberately not moving focus to an option: focusing a radio button selects it,
            ' and this choice has to be the user's own.
            ShowProblem("Choose Black & White or Color.")
            Return
        End If
        ' An unusually large job gets one extra look before it is printed and billed.
        If Pages >= LargeJobPages Then
            Dim cost As Decimal = Pricing.Total(Pages, Pricing.PriceFor(_settings, BillingNumber, IsColor))
            If Not Ui.Confirm(Me, "This job is " & Pages.ToString("N0") & " pages, which comes to " & Ui.Money(cost) & "." &
                              Environment.NewLine & Environment.NewLine & "Is that page count right?") Then
                ShowProblem("Correct the number of pages, then press Print.")
                _numPages.Focus()
                Return
            End If
        End If
        StartRelease()
    End Sub

    Private Sub SetBusy(busy As Boolean)
        _busy = busy
        _cboBilling.Enabled = Not busy
        _numPages.Enabled = Not busy
        _optBw.Enabled = Not busy
        _optColor.Enabled = Not busy
        _btnPrint.Enabled = Not busy
        _btnCancel.Enabled = Not busy
        _progress.Visible = busy
        If busy Then _progress.Value = 0
    End Sub

    Private Sub StartRelease()
        SetBusy(True)
        _lblStatus.ForeColor = SystemColors.ControlText
        _lblStatus.Text = "Sending to the printer…"
        Dim worker As New Thread(
            Sub()
                Dim problem As String = Nothing
                Try
                    _release(_job, AddressOf ReportProgress)
                Catch ex As Exception
                    problem = ex.Message
                End Try
                Try
                    BeginInvoke(New Action(Sub() ReleaseFinished(problem)))
                Catch
                    ' The window is gone; nothing left to update.
                End Try
            End Sub)
        worker.IsBackground = True
        worker.Start()
    End Sub

    Private Sub ReportProgress(sent As Long, total As Long)
        If total <= 0 Then Return
        SyncLock _progressClock
            If sent < total AndAlso _progressClock.ElapsedMilliseconds < 100 Then Return
            _progressClock.Restart()
        End SyncLock
        Dim value As Integer = CInt(Math.Max(0, Math.Min(1000L, sent * 1000L \ total)))
        Try
            BeginInvoke(New Action(Sub() _progress.Value = value))
        Catch
        End Try
    End Sub

    Private Sub ReleaseFinished(problem As String)
        If problem Is Nothing Then
            _busy = False
            _printed = True
            DialogResult = DialogResult.OK
            Close()
        Else
            SetBusy(False)
            If _closeWhenIdle Then
                ' PrintBill was asked to stop while this was sending; the job stays held.
                CloseForShutdown()
                Return
            End If
            _btnPrint.Text = "Try again"
            ShowProblem(problem & " The document is still being held - nothing has been logged. Press Try again when the printer is ready.")
        End If
    End Sub

    ''' <summary>
    ''' Closes the prompt because PrintBill is stopping. The job is neither printed nor discarded;
    ''' it stays held. Returns False if a send to the printer is under way (the prompt then closes
    ''' by itself when the send finishes).
    ''' </summary>
    Public Function CloseForShutdown() As Boolean
        If _busy Then
            _closeWhenIdle = True
            Return False
        End If
        _shuttingDown = True
        DialogResult = DialogResult.Cancel
        Close()
        Return True
    End Function

    Protected Overrides Sub Dispose(disposing As Boolean)
        MyBase.Dispose(disposing)
        If disposing Then
            For Each made In _ownFonts
                made.Dispose()
            Next
            _ownFonts.Clear()
        End If
    End Sub

    Protected Overrides Sub OnFormClosing(e As FormClosingEventArgs)
        ' For the automatic checks only: how Windows says the prompt is being closed.
        If TestHooks.Enabled Then ActivityLog.Add("Check: the prompt is closing (" & e.CloseReason.ToString() & ", " & DialogResult.ToString() & ").")
        If _busy Then
            e.Cancel = True
        ElseIf Not _printed AndAlso Not _shuttingDown AndAlso (e.CloseReason = CloseReason.UserClosing OrElse e.CloseReason = CloseReason.None) Then
            ' The X in the corner arrives here as "the user is closing"; the Cancel print button and the Esc key arrive
            ' with no reason given (that is how Windows Forms closes a dialog from a button). Both are the person
            ' cancelling. Up to 1.7.35 only the X was treated so: the button closed the prompt without asking and
            ' without discarding the document, which stayed held and was asked about again at every later start.
            If Not Ui.Confirm(Me, "Cancel this print?" & Environment.NewLine & Environment.NewLine &
                              "The document will not be printed and nothing will be logged.") Then
                e.Cancel = True
                DialogResult = DialogResult.None
            Else
                _discarded = True
                DialogResult = DialogResult.Cancel
            End If
        End If
        MyBase.OnFormClosing(e)
    End Sub
End Class
