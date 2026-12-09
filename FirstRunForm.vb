Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Drawing
Imports System.Windows.Forms

''' <summary>
''' The one question a new PC is asked: which printer do client jobs print on?
''' From the answer PrintBill works out how to reach that printer and creates the Billing Printer.
''' </summary>
Public Class FirstRunForm
    Inherits Form

    Private Const WrapWidth As Integer = 440

    Private ReadOnly _settings As AppSettings
    Private ReadOnly _real As List(Of RealPrinter)
    Private ReadOnly _all As List(Of RealPrinter)
    ''' <summary>Creates the Billing Printer; returns True when it worked and fills in a message either way.</summary>
    Private ReadOnly _createBillingPrinter As Func(Of RealPrinter, AppSettings, String)
    Private ReadOnly _suggested As String

    Private ReadOnly _cboPrinter As New ComboBox()
    Private ReadOnly _chkAll As New CheckBox()
    Private ReadOnly _lblExplain As New Label()
    Private ReadOnly _btnSetUp As Button = Ui.MakeButton("&Set up")
    Private ReadOnly _btnMore As Button = Ui.MakeButton("&More settings…")
    Private ReadOnly _btnLater As Button = Ui.MakeButton("Not now")

    ''' <summary>The settings to save, when the dialog ends with OK.</summary>
    Public Property Result As AppSettings
    ''' <summary>True when the user asked for the full Settings window instead.</summary>
    Public Property MoreSettingsRequested As Boolean

    ''' <param name="realPrinters">Printers worth offering first.</param>
    ''' <param name="allPrinters">Every installed printer, for "Show every printer".</param>
    ''' <param name="createBillingPrinter">Creates the Billing Printer for the chosen printer; returns "" when it worked, otherwise why not.</param>
    ''' <param name="suggested">Name of the printer to start on, when this PC's existing Billing Printer points at one.</param>
    Public Sub New(settings As AppSettings, realPrinters As List(Of RealPrinter), allPrinters As List(Of RealPrinter),
                   createBillingPrinter As Func(Of RealPrinter, AppSettings, String), Optional suggested As String = Nothing)
        _suggested = suggested
        _settings = settings
        _real = realPrinters
        _all = allPrinters
        _createBillingPrinter = createBillingPrinter

        SuspendLayout()
        Ui.Prepare(Me)
        Text = "Set up PrintBill"
        FormBorderStyle = FormBorderStyle.FixedDialog
        MaximizeBox = False
        MinimizeBox = False
        StartPosition = FormStartPosition.CenterScreen
        AutoSize = True
        AutoSizeMode = AutoSizeMode.GrowAndShrink
        TopMost = True

        Dim root As TableLayoutPanel = Ui.MakeTable(1)
        root.Padding = New Padding(16)
        root.Location = New Point(0, 0)

        Dim question As Label = Ui.MakeLabel("Which printer do client jobs print on?", True)
        question.Font = New Font(question.Font.FontFamily, question.Font.SizeInPoints + 2.0F, FontStyle.Bold)
        question.Margin = New Padding(3, 0, 3, 8)
        root.Controls.Add(question)

        _cboPrinter.DropDownStyle = ComboBoxStyle.DropDownList
        _cboPrinter.Width = WrapWidth
        _cboPrinter.MaxDropDownItems = 12
        root.Controls.Add(_cboPrinter)

        _chkAll.Text = "Show &every printer on this PC"
        _chkAll.AutoSize = True
        _chkAll.Margin = New Padding(3, 4, 3, 8)
        root.Controls.Add(_chkAll)

        _lblExplain.AutoSize = True
        _lblExplain.UseMnemonic = False
        _lblExplain.MaximumSize = New Size(WrapWidth, 0)
        _lblExplain.Margin = New Padding(3, 2, 3, 10)
        root.Controls.Add(_lblExplain)

        Dim buttons As FlowLayoutPanel = Ui.MakeFlow(_btnSetUp, _btnMore, _btnLater)
        buttons.Anchor = AnchorStyles.Right
        buttons.Margin = New Padding(0, 4, 0, 0)
        root.Controls.Add(buttons)

        Controls.Add(root)
        AcceptButton = _btnSetUp
        CancelButton = _btnLater

        AddHandler _chkAll.CheckedChanged, Sub() FillPrinters()
        AddHandler _cboPrinter.SelectedIndexChanged, Sub() Explain()
        AddHandler _btnSetUp.Click, AddressOf OnSetUpClick
        AddHandler _btnMore.Click, Sub()
                                       MoreSettingsRequested = True
                                       DialogResult = DialogResult.Cancel
                                       Close()
                                   End Sub
        AddHandler _btnLater.Click, Sub()
                                        DialogResult = DialogResult.Cancel
                                        Close()
                                    End Sub

        ' With nothing that looks like a paper printer, start with every printer rather than an empty list.
        If _real.Count = 0 AndAlso _all.Count > 0 Then _chkAll.Checked = True Else FillPrinters()
        ResumeLayout(False)
        PerformLayout()
    End Sub

    Private Sub FillPrinters()
        Dim keep As RealPrinter = TryCast(_cboPrinter.SelectedItem, RealPrinter)
        _cboPrinter.Items.Clear()
        For Each p In If(_chkAll.Checked, _all, _real)
            _cboPrinter.Items.Add(p)
        Next
        If keep IsNot Nothing Then
            For i As Integer = 0 To _cboPrinter.Items.Count - 1
                If String.Equals(DirectCast(_cboPrinter.Items(i), RealPrinter).Name, keep.Name, StringComparison.OrdinalIgnoreCase) Then _cboPrinter.SelectedIndex = i
            Next
        End If
        ' A PC whose Billing Printer already exists: start on the printer it was made from.
        If _cboPrinter.SelectedIndex < 0 AndAlso Not String.IsNullOrWhiteSpace(_suggested) Then
            For i As Integer = 0 To _cboPrinter.Items.Count - 1
                If String.Equals(DirectCast(_cboPrinter.Items(i), RealPrinter).Name, _suggested, StringComparison.OrdinalIgnoreCase) Then _cboPrinter.SelectedIndex = i
            Next
        End If
        ' One candidate needs no choosing.
        If _cboPrinter.SelectedIndex < 0 AndAlso _cboPrinter.Items.Count = 1 Then _cboPrinter.SelectedIndex = 0
        Explain()
    End Sub

    Private Sub Explain()
        Dim chosen As RealPrinter = TryCast(_cboPrinter.SelectedItem, RealPrinter)
        _btnSetUp.Enabled = chosen IsNot Nothing
        If _cboPrinter.Items.Count = 0 Then
            _lblExplain.ForeColor = Color.Firebrick
            _lblExplain.Text = "No printer is installed on this PC yet. Add the office printer in Windows first (Settings > Printers & scanners), " &
                               "then open PrintBill again from its icon."
            Return
        End If
        _lblExplain.ForeColor = SystemColors.ControlText
        Dim queue As String = _settings.BillingQueueName
        Dim text As String =
            "PrintBill adds a printer named """ & queue & """ to this PC. Print to """ & queue & """ whenever a job should be billed: " &
            "PrintBill asks for the billing number and whether it is Black & White or Color, then prints the job on the printer chosen here." &
            Environment.NewLine & Environment.NewLine &
            "Price per page: Black & White " & Ui.Price(_settings.PriceBw) & ", Color " & Ui.Price(_settings.PriceColor) & ". It can be changed later in Settings."
        If chosen Is Nothing Then
            text = "Choose the printer from the list." & Environment.NewLine & Environment.NewLine & text
        Else
            text &= Environment.NewLine & Environment.NewLine & "Billed jobs go " & PrinterChoice.RouteText(chosen) & "." &
                    Environment.NewLine & Environment.NewLine & "Windows asks for an administrator once when you press Set up."
        End If
        _lblExplain.Text = text
    End Sub

    Private Sub OnSetUpClick(sender As Object, e As EventArgs)
        Dim chosen As RealPrinter = TryCast(_cboPrinter.SelectedItem, RealPrinter)
        If chosen Is Nothing Then Return
        If String.IsNullOrWhiteSpace(chosen.Driver) Then
            Ui.Warn(Me, "Windows did not report a driver for """ & chosen.Name & """. Choose another printer, or use More settings.")
            Return
        End If

        Dim updated As AppSettings = Copy(_settings)
        PrinterChoice.ApplyTo(updated, chosen)

        Dim problem As String
        Cursor = Cursors.WaitCursor
        _btnSetUp.Enabled = False
        Try
            problem = _createBillingPrinter(chosen, updated)
        Finally
            Cursor = Cursors.Default
            _btnSetUp.Enabled = True
        End Try
        If Not String.IsNullOrEmpty(problem) Then
            Ui.Warn(Me, "The """ & updated.BillingQueueName & """ printer was not created:" & Environment.NewLine & Environment.NewLine & problem &
                        Environment.NewLine & Environment.NewLine & "Press Set up to try again.")
            Return
        End If

        Result = updated
        DialogResult = DialogResult.OK
        Close()
    End Sub

    Private Shared Function Copy(s As AppSettings) As AppSettings
        Return New AppSettings() With {
            .BillingQueueName = s.BillingQueueName, .ListenPort = s.ListenPort, .TargetMode = s.TargetMode, .TargetHost = s.TargetHost,
            .TargetPort = s.TargetPort, .TargetPrinter = s.TargetPrinter, .PriceBw = s.PriceBw, .PriceColor = s.PriceColor,
            .KeepSample = s.KeepSample, .UpdateAuto = s.UpdateAuto, .UpdateRepo = s.UpdateRepo, .UpdateToken = s.UpdateToken}
    End Function
End Class
