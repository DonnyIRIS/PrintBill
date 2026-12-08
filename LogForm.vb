Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Drawing
Imports System.IO
Imports System.Linq
Imports System.Windows.Forms

''' <summary>The print log: every billed job, totals per billing number, and the Excel export.</summary>
Public Class LogForm
    Inherits Form

    Private ReadOnly _store As Store
    Private ReadOnly _getSettings As Func(Of AppSettings)

    Private ReadOnly _dtFrom As New DateTimePicker()
    Private ReadOnly _dtTo As New DateTimePicker()
    Private ReadOnly _txtBilling As New TextBox()
    Private ReadOnly _btnShow As Button = Ui.MakeButton("Show")
    Private ReadOnly _btnAll As Button = Ui.MakeButton("All dates")
    Private ReadOnly _btnThisMonth As Button = Ui.MakeButton("This month")
    Private ReadOnly _btnLastMonth As Button = Ui.MakeButton("Last month")

    Private ReadOnly _tabs As New TabControl()
    Private ReadOnly _gridJobs As New DataGridView()
    Private ReadOnly _gridTotals As New DataGridView()

    Private ReadOnly _lblTotals As New Label()
    Private ReadOnly _btnEdit As Button = Ui.MakeButton("Edit…")
    Private ReadOnly _btnDelete As Button = Ui.MakeButton("Delete…")
    Private ReadOnly _btnExport As Button = Ui.MakeButton("Export to Excel…")
    Private ReadOnly _btnClose As Button = Ui.MakeButton("Close")

    Private _rows As New List(Of JobRecord)()
    Private Const PriceColumn As Integer = 5

    Public Sub New(store As Store, getSettings As Func(Of AppSettings))
        _store = store
        _getSettings = getSettings

        SuspendLayout()
        Ui.Prepare(Me)
        Text = "Print Log - " & Ui.Title
        StartPosition = FormStartPosition.CenterScreen
        ClientSize = New Size(980, 560)
        MinimumSize = New Size(760, 400)

        ' Filters
        ConfigureDate(_dtFrom)
        ConfigureDate(_dtTo)
        _txtBilling.Width = 130
        _txtBilling.Margin = New Padding(3, 4, 10, 3)
        _btnShow.Margin = New Padding(3, 2, 14, 3)
        Dim filters As FlowLayoutPanel = Ui.MakeFlow(
            Ui.MakeLabel("From:"), _dtFrom, Ui.MakeLabel("To:"), _dtTo,
            Ui.MakeLabel("Billing number contains:"), _txtBilling, _btnShow, _btnAll, _btnThisMonth, _btnLastMonth)
        filters.Dock = DockStyle.Top
        filters.Padding = New Padding(8, 8, 8, 4)
        filters.WrapContents = True

        ' Grids
        ConfigureGrid(_gridJobs)
        AddColumn(_gridJobs, "Date", 105, "g", DataGridViewContentAlignment.MiddleLeft)
        AddColumn(_gridJobs, "Billing number", 95, "", DataGridViewContentAlignment.MiddleLeft)
        AddColumn(_gridJobs, "Document", 230, "", DataGridViewContentAlignment.MiddleLeft)
        AddColumn(_gridJobs, "Pages", 50, "N0", DataGridViewContentAlignment.MiddleRight)
        AddColumn(_gridJobs, "Type", 50, "", DataGridViewContentAlignment.MiddleLeft)
        AddColumn(_gridJobs, "Per page", 60, "", DataGridViewContentAlignment.MiddleRight)
        AddColumn(_gridJobs, "Total", 65, "C2", DataGridViewContentAlignment.MiddleRight)
        AddColumn(_gridJobs, "User", 70, "", DataGridViewContentAlignment.MiddleLeft)
        AddColumn(_gridJobs, "Printer", 100, "", DataGridViewContentAlignment.MiddleLeft)

        ConfigureGrid(_gridTotals)
        AddColumn(_gridTotals, "Billing number", 150, "", DataGridViewContentAlignment.MiddleLeft)
        AddColumn(_gridTotals, "Jobs", 60, "N0", DataGridViewContentAlignment.MiddleRight)
        AddColumn(_gridTotals, "B&W pages", 80, "N0", DataGridViewContentAlignment.MiddleRight)
        AddColumn(_gridTotals, "Color pages", 80, "N0", DataGridViewContentAlignment.MiddleRight)
        AddColumn(_gridTotals, "B&W amount", 90, "C2", DataGridViewContentAlignment.MiddleRight)
        AddColumn(_gridTotals, "Color amount", 90, "C2", DataGridViewContentAlignment.MiddleRight)
        AddColumn(_gridTotals, "Total", 90, "C2", DataGridViewContentAlignment.MiddleRight)

        Dim pageJobs As New TabPage("Jobs")
        pageJobs.Controls.Add(_gridJobs)
        Dim pageTotals As New TabPage("Totals by billing number")
        pageTotals.Controls.Add(_gridTotals)
        _tabs.TabPages.Add(pageJobs)
        _tabs.TabPages.Add(pageTotals)
        _tabs.Dock = DockStyle.Fill

        ' Bottom bar
        _lblTotals.AutoSize = True
        _lblTotals.Font = New Font(SystemFonts.MessageBoxFont, FontStyle.Bold)
        _lblTotals.Anchor = AnchorStyles.Left
        _lblTotals.Margin = New Padding(3, 8, 3, 3)
        _lblTotals.UseMnemonic = False
        Dim bottom As New TableLayoutPanel() With {.Dock = DockStyle.Bottom, .ColumnCount = 2, .AutoSize = True, .AutoSizeMode = AutoSizeMode.GrowAndShrink, .Padding = New Padding(8, 4, 8, 8)}
        bottom.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
        bottom.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        bottom.Controls.Add(_lblTotals, 0, 0)
        bottom.Controls.Add(Ui.MakeFlow(_btnEdit, _btnDelete, _btnExport, _btnClose), 1, 0)

        ' The fill control goes in first so the docked bars take their space before it.
        Controls.Add(_tabs)
        Controls.Add(filters)
        Controls.Add(bottom)

        AddHandler _btnShow.Click, Sub() Reload()
        AddHandler _btnAll.Click, Sub() SetRange(Nothing, Nothing)
        AddHandler _btnThisMonth.Click,
            Sub()
                Dim first As New Date(Date.Today.Year, Date.Today.Month, 1)
                SetRange(first, first.AddMonths(1).AddDays(-1))
            End Sub
        AddHandler _btnLastMonth.Click,
            Sub()
                Dim first As Date = New Date(Date.Today.Year, Date.Today.Month, 1).AddMonths(-1)
                SetRange(first, first.AddMonths(1).AddDays(-1))
            End Sub
        AddHandler _txtBilling.KeyDown,
            Sub(sender As Object, e As KeyEventArgs)
                If e.KeyCode = Keys.Enter Then
                    e.SuppressKeyPress = True
                    Reload()
                End If
            End Sub
        AddHandler _gridJobs.CellFormatting, AddressOf OnJobsCellFormatting
        AddHandler _gridJobs.CellDoubleClick, Sub(sender As Object, e As DataGridViewCellEventArgs)
                                                  If e.RowIndex >= 0 Then EditSelected()
                                              End Sub
        AddHandler _gridJobs.SelectionChanged, Sub() UpdateButtons()
        AddHandler _btnEdit.Click, Sub() EditSelected()
        AddHandler _btnDelete.Click, Sub() DeleteSelected()
        AddHandler _btnExport.Click, Sub() Export()
        AddHandler _btnClose.Click, Sub() Close()

        ResumeLayout(False)
        PerformLayout()
        Reload()
    End Sub

    Private Shared Sub ConfigureDate(d As DateTimePicker)
        d.Format = DateTimePickerFormat.Short
        d.ShowCheckBox = True
        d.Checked = False
        d.Width = 135
        d.Margin = New Padding(3, 4, 10, 3)
    End Sub

    Private Shared Sub ConfigureGrid(g As DataGridView)
        g.Dock = DockStyle.Fill
        g.ReadOnly = True
        g.AllowUserToAddRows = False
        g.AllowUserToDeleteRows = False
        g.AllowUserToResizeRows = False
        g.MultiSelect = False
        g.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        g.RowHeadersVisible = False
        g.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
        g.BackgroundColor = SystemColors.Window
        g.BorderStyle = BorderStyle.None
        g.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize
    End Sub

    Private Shared Sub AddColumn(g As DataGridView, header As String, weight As Integer, format As String, align As DataGridViewContentAlignment)
        Dim c As New DataGridViewTextBoxColumn() With {.HeaderText = header, .FillWeight = weight, .SortMode = DataGridViewColumnSortMode.Automatic}
        c.DefaultCellStyle.Alignment = align
        c.HeaderCell.Style.Alignment = align
        If format.Length > 0 Then c.DefaultCellStyle.Format = format
        g.Columns.Add(c)
    End Sub

    Private Sub SetRange(fromDate As Date?, toDate As Date?)
        _dtFrom.Checked = fromDate.HasValue
        If fromDate.HasValue Then _dtFrom.Value = fromDate.Value
        _dtTo.Checked = toDate.HasValue
        If toDate.HasValue Then _dtTo.Value = toDate.Value
        Reload()
    End Sub

    ''' <summary>Re-reads the log with the current filters. Also called when a new job is logged.</summary>
    Public Sub Reload()
        Dim fromDate As Date? = Nothing
        Dim toDate As Date? = Nothing
        If _dtFrom.Checked Then fromDate = _dtFrom.Value.Date
        If _dtTo.Checked Then toDate = _dtTo.Value.Date

        Try
            _rows = _store.GetJobs(fromDate, toDate, _txtBilling.Text)
        Catch ex As Exception
            Ui.Warn(Me, "The print log could not be read: " & ex.Message)
            Return
        End Try

        _gridJobs.Rows.Clear()
        For Each r In _rows
            Dim index As Integer = _gridJobs.Rows.Add(r.PrintedAt, r.BillingNumber, r.Document, r.Pages, r.ColorText, r.PricePerPage, r.Total, r.UserName, r.Printer)
            _gridJobs.Rows(index).Tag = r
        Next

        Dim sums As List(Of BillingSummary) = Store.Summarize(_rows)
        _gridTotals.Rows.Clear()
        For Each s In sums
            _gridTotals.Rows.Add(s.BillingNumber, s.Jobs, s.BwPages, s.ColorPages, s.BwAmount, s.ColorAmount, s.Amount)
        Next

        Dim bw As Integer = sums.Sum(Function(x) x.BwPages)
        Dim color As Integer = sums.Sum(Function(x) x.ColorPages)
        Dim amount As Decimal = sums.Sum(Function(x) x.Amount)
        _lblTotals.Text = _rows.Count.ToString("N0") & If(_rows.Count = 1, " job", " jobs") & "   |   " &
                          bw.ToString("N0") & " B&W pages   |   " & color.ToString("N0") & " color pages   |   " & Ui.Money(amount)
        UpdateButtons()
    End Sub

    Private Sub OnJobsCellFormatting(sender As Object, e As DataGridViewCellFormattingEventArgs)
        If e.ColumnIndex = PriceColumn AndAlso TypeOf e.Value Is Decimal Then
            e.Value = Ui.Price(DirectCast(e.Value, Decimal))
            e.FormattingApplied = True
        End If
    End Sub

    Private Function SelectedRecord() As JobRecord
        If _gridJobs.SelectedRows.Count = 0 Then Return Nothing
        Return TryCast(_gridJobs.SelectedRows(0).Tag, JobRecord)
    End Function

    Private Sub UpdateButtons()
        Dim onJobs As Boolean = SelectedRecord() IsNot Nothing
        _btnEdit.Enabled = onJobs
        _btnDelete.Enabled = onJobs
        _btnExport.Enabled = _rows.Count > 0
    End Sub

    Private Sub EditSelected()
        Dim r As JobRecord = SelectedRecord()
        If r Is Nothing Then Return
        Using f As New EditRecordForm(r, _getSettings())
            If f.ShowDialog(Me) <> DialogResult.OK Then Return
        End Using
        Try
            _store.UpdateJob(r)
        Catch ex As Exception
            Ui.Warn(Me, "The change could not be saved: " & ex.Message)
        End Try
        Reload()
    End Sub

    Private Sub DeleteSelected()
        Dim r As JobRecord = SelectedRecord()
        If r Is Nothing Then Return
        If Not Ui.Confirm(Me, "Delete this record from the log?" & Environment.NewLine & Environment.NewLine &
                          r.PrintedAt.ToString("g") & "   " & r.BillingNumber & "   " & r.Pages.ToString() & " " & r.ColorText & " pages   " & Ui.Money(r.Total) &
                          Environment.NewLine & Environment.NewLine & "This cannot be undone.") Then Return
        Try
            _store.DeleteJob(r.Id)
        Catch ex As Exception
            Ui.Warn(Me, "The record could not be deleted: " & ex.Message)
        End Try
        Reload()
    End Sub

    Private Sub Export()
        Using dialog As New SaveFileDialog()
            dialog.Filter = "Excel workbook (*.xlsx)|*.xlsx"
            dialog.FileName = "PrintBill log " & Date.Today.ToString("yyyy-MM-dd") & ".xlsx"
            dialog.OverwritePrompt = True
            If dialog.ShowDialog(Me) <> DialogResult.OK Then Return

            Dim jobs As New XlsxSheet() With {
                .Name = "Jobs",
                .Headers = New String() {"Date", "Billing number", "Document", "Pages", "Type", "Price per page", "Total", "User", "Computer", "Printer"},
                .Formats = New String() {"datetime", "", "", "int", "", "price", "money", "", "", ""},
                .Widths = New Double() {18, 18, 45, 8, 8, 14, 12, 14, 16, 24}}
            For Each r In _rows
                jobs.Rows.Add(New Object() {r.PrintedAt, r.BillingNumber, r.Document, r.Pages, r.ColorText, r.PricePerPage, r.Total, r.UserName, r.Computer, r.Printer})
            Next
            Dim totals As New XlsxSheet() With {
                .Name = "Totals",
                .Headers = New String() {"Billing number", "Jobs", "B&W pages", "Color pages", "B&W amount", "Color amount", "Total"},
                .Formats = New String() {"", "int", "int", "int", "money", "money", "money"},
                .Widths = New Double() {22, 8, 12, 12, 14, 14, 14}}
            For Each s In Store.Summarize(_rows)
                totals.Rows.Add(New Object() {s.BillingNumber, s.Jobs, s.BwPages, s.ColorPages, s.BwAmount, s.ColorAmount, s.Amount})
            Next

            Try
                XlsxWriter.Write(dialog.FileName, New List(Of XlsxSheet) From {jobs, totals})
            Catch ex As Exception
                Ui.Warn(Me, "The file could not be written (is it open in Excel?): " & ex.Message)
                Return
            End Try
            If Ui.Confirm(Me, "Exported " & _rows.Count.ToString("N0") & If(_rows.Count = 1, " job to", " jobs to") & Environment.NewLine & dialog.FileName &
                          Environment.NewLine & Environment.NewLine & "Open it now?") Then
                Try
                    Process.Start(dialog.FileName)
                Catch ex As Exception
                    Ui.Warn(Me, "The file was saved but could not be opened: " & ex.Message)
                End Try
            End If
        End Using
    End Sub
End Class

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
    Private _loading As Boolean = True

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
        _numPrice.DecimalPlaces = 4
        _numPrice.Increment = 0.01D
        _numPrice.Minimum = 0
        _numPrice.Maximum = 1000
        _numPrice.Width = 90
        _numPrice.Value = Math.Max(0D, Math.Min(1000D, record.PricePerPage))
        root.Controls.Add(_numPrice, 1, 5)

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
        _numPrice.Value = Math.Max(0D, Math.Min(1000D, _settings.PriceFor(_optColor.Checked)))
        UpdateTotal()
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
        _record.PricePerPage = _numPrice.Value
        _record.Total = Pricing.Total(_record.Pages, _record.PricePerPage)
        DialogResult = DialogResult.OK
        Close()
    End Sub
End Class
