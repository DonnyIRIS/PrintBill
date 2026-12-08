Option Strict On
Option Explicit On

Imports System
Imports System.Drawing
Imports System.Windows.Forms

''' <summary>Corrects one log record: billing number, pages, type and price.</summary>
Public Class EditRecordForm
    Inherits Form

    Private ReadOnly _record As JobRecord
    Private ReadOnly _settings As AppSettings
    Private ReadOnly _txtBilling As New TextBox()
    Private ReadOnly _numPages As New NumericUpDown()
    Private ReadOnly _optBw As New RadioButton()
    Private ReadOnly _optColor As New RadioButton()
    Private ReadOnly _numPrice As New NumericUpDown()
    Private ReadOnly _lblTotal As New Label()
    Private ReadOnly _btnSave As Button = Ui.MakeButton("Save")
    Private ReadOnly _btnCancel As Button = Ui.MakeButton("Cancel")
    Private ReadOnly _lblNoCharge As New Label()
    Private _loading As Boolean = True
    Private _noCharge As Boolean

    Public Sub New(record As JobRecord, settings As AppSettings)
        _record = record
        _settings = settings

        SuspendLayout()
        Ui.Prepare(Me)
        Text = "Edit record"
        FormBorderStyle = FormBorderStyle.FixedDialog
        MaximizeBox = False
        MinimizeBox = False
        ShowInTaskbar = False
        StartPosition = FormStartPosition.CenterParent
        AutoSize = True
        AutoSizeMode = AutoSizeMode.GrowAndShrink

        Dim root As TableLayoutPanel = Ui.MakeTable(2)
        root.Padding = New Padding(14)
        root.Location = New Point(0, 0)

        Dim docName As String = If(record.Document.Length > 90, record.Document.Substring(0, 89) & "…", record.Document)
        root.Controls.Add(Ui.MakeLabel("Document:"), 0, 0)
        root.Controls.Add(New Label() With {.Text = docName, .AutoSize = True, .MaximumSize = New Size(320, 0), .Margin = New Padding(3, 6, 3, 6), .UseMnemonic = False}, 1, 0)
        root.Controls.Add(Ui.MakeLabel("Printed:"), 0, 1)
        root.Controls.Add(Ui.MakeLabel(record.PrintedAt.ToString("g")), 1, 1)

        root.Controls.Add(Ui.MakeLabel("&Billing number:"), 0, 2)
        _txtBilling.Width = 220
        _txtBilling.MaxLength = 100
        _txtBilling.Text = record.BillingNumber
        root.Controls.Add(_txtBilling, 1, 2)

        root.Controls.Add(Ui.MakeLabel("&Pages:"), 0, 3)
        _numPages.Minimum = 1
        _numPages.Maximum = 1000000
        _numPages.Width = 80
        _numPages.Value = Math.Max(1, Math.Min(1000000, record.Pages))
        root.Controls.Add(_numPages, 1, 3)

        root.Controls.Add(Ui.MakeLabel("Printed in:"), 0, 4)
        _optBw.Text = "Black && &White"
        _optBw.AutoSize = True
        _optColor.Text = "&Color"
        _optColor.AutoSize = True
        _optColor.Checked = record.IsColor
        _optBw.Checked = Not record.IsColor
        root.Controls.Add(Ui.MakeFlow(_optBw, _optColor), 1, 4)

        root.Controls.Add(Ui.MakeLabel("Price per page:"), 0, 5)
        _numPrice.DecimalPlaces = 2
        _numPrice.Increment = 0.01D
        _numPrice.Minimum = Pricing.MinPrice
        _numPrice.Maximum = Pricing.MaxPrice
        _numPrice.Width = 80
        _numPrice.Value = Pricing.ClampPrice(record.PricePerPage)
        _lblNoCharge.AutoSize = True
        _lblNoCharge.ForeColor = SystemColors.GrayText
        _lblNoCharge.Margin = New Padding(8, 6, 3, 6)
        _lblNoCharge.Text = "billing number " & Pricing.NoChargeBillingNumber & " is not charged"
        _lblNoCharge.Visible = False
        Dim pricePanel As FlowLayoutPanel = Ui.MakeFlow(_numPrice, _lblNoCharge)
        pricePanel.Margin = New Padding(0)
        root.Controls.Add(pricePanel, 1, 5)
        ShowNoCharge(Pricing.IsNoCharge(record.BillingNumber))

        root.Controls.Add(Ui.MakeLabel("Total:"), 0, 6)
        _lblTotal.AutoSize = True
        _lblTotal.Font = New Font(SystemFonts.MessageBoxFont, FontStyle.Bold)
        _lblTotal.Margin = New Padding(3, 6, 3, 6)
        root.Controls.Add(_lblTotal, 1, 6)

        Dim buttons As FlowLayoutPanel = Ui.MakeFlow(_btnSave, _btnCancel)
        buttons.Anchor = AnchorStyles.Right
        buttons.Margin = New Padding(0, 10, 0, 0)
        root.Controls.Add(buttons, 0, 7)
        root.SetColumnSpan(buttons, 2)

        Controls.Add(root)
        AcceptButton = _btnSave
        CancelButton = _btnCancel

        AddHandler _txtBilling.TextChanged, AddressOf OnBillingChanged
        AddHandler _numPages.ValueChanged, Sub() UpdateTotal()
        AddHandler _numPrice.ValueChanged, Sub() UpdateTotal()
        AddHandler _optColor.CheckedChanged, AddressOf OnTypeChanged
        AddHandler _btnSave.Click, AddressOf OnSaveClick
        _loading = False
        UpdateTotal()

        ResumeLayout(False)
        PerformLayout()
    End Sub

    Private Sub OnTypeChanged(sender As Object, e As EventArgs)
        If _loading Then Return
        ' Switching type switches to today's price for that type; it can still be typed over.
        If Not _noCharge Then _numPrice.Value = Pricing.ClampPrice(_settings.PriceFor(_optColor.Checked))
        UpdateTotal()
    End Sub

    ''' <summary>Moving a record to the no-charge number makes it free; moving it away gives it today's price.</summary>
    Private Sub OnBillingChanged(sender As Object, e As EventArgs)
        If _loading Then Return
        Dim free As Boolean = Pricing.IsNoCharge(_txtBilling.Text)
        If free = _noCharge Then Return
        ShowNoCharge(free)
        If Not free Then _numPrice.Value = Pricing.ClampPrice(_settings.PriceFor(_optColor.Checked))
        UpdateTotal()
    End Sub

    ''' <summary>Under the no-charge number the price is 0.00 and cannot be typed over.</summary>
    Private Sub ShowNoCharge(free As Boolean)
        _noCharge = free
        If free Then
            _numPrice.Minimum = 0D
            _numPrice.Value = 0D
        Else
            Dim keep As Decimal = Pricing.ClampPrice(_numPrice.Value)
            _numPrice.Minimum = Pricing.MinPrice
            _numPrice.Value = keep
        End If
        _numPrice.Enabled = Not free
        _lblNoCharge.Visible = free
    End Sub

    Private Sub UpdateTotal()
        _lblTotal.Text = Ui.Money(Pricing.Total(CInt(_numPages.Value), _numPrice.Value))
    End Sub

    Private Sub OnSaveClick(sender As Object, e As EventArgs)
        If _txtBilling.Text.Trim().Length = 0 Then
            Ui.Warn(Me, "Enter a billing number.")
            _txtBilling.Focus()
            Return
        End If
        _record.BillingNumber = _txtBilling.Text.Trim()
        _record.Pages = CInt(_numPages.Value)
        _record.IsColor = _optColor.Checked
        _record.PricePerPage = Pricing.RecordPrice(_record.BillingNumber, _numPrice.Value)
        _record.Total = Pricing.Total(_record.Pages, _record.PricePerPage)
        DialogResult = DialogResult.OK
        Close()
    End Sub
End Class
