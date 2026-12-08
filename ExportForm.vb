Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Drawing
Imports System.Linq
Imports System.Windows.Forms

''' <summary>
''' Export options: choose which jobs go into the Excel file (dates, billing numbers, type, user, text)
''' and how they are sorted. Shows a live count of what will be exported.
''' </summary>
Public Class ExportForm
    Inherits Form

    Private ReadOnly _allRows As List(Of JobRecord)
    Private ReadOnly _names As IDictionary(Of String, String)

    ''' <summary>A billing number in the tick list, shown with its client name when it has one.</summary>
    Private NotInheritable Class BillingItem
        Public ReadOnly Number As String
        Private ReadOnly _text As String

        Public Sub New(number As String, clientName As String)
            Me.Number = number
            _text = If(String.IsNullOrEmpty(clientName), number, number & "  -  " & clientName)
        End Sub

        Public Overrides Function ToString() As String
            Return _text
        End Function
    End Class

    Private ReadOnly _dtFrom As New DateTimePicker()
    Private ReadOnly _dtTo As New DateTimePicker()
    Private ReadOnly _btnThisMonth As Button = Ui.MakeButton("This month")
    Private ReadOnly _btnLastMonth As Button = Ui.MakeButton("Last month")
    Private ReadOnly _btnAllDates As Button = Ui.MakeButton("All dates")

    Private ReadOnly _optAllBilling As New RadioButton()
    Private ReadOnly _optSomeBilling As New RadioButton()
    Private ReadOnly _lstBilling As New CheckedListBox()
    Private ReadOnly _btnTickAll As Button = Ui.MakeButton("Tick all")
    Private ReadOnly _btnTickNone As Button = Ui.MakeButton("Clear ticks")

    Private ReadOnly _cboType As New ComboBox()
    Private ReadOnly _cboUser As New ComboBox()
    Private ReadOnly _txtSearch As New TextBox()

    Private ReadOnly _cboSort As New ComboBox()
    Private ReadOnly _cboSortDir As New ComboBox()
    Private ReadOnly _cboThen As New ComboBox()
    Private ReadOnly _cboThenDir As New ComboBox()

    Private ReadOnly _chkSummary As New CheckBox()
    Private ReadOnly _chkBillingTotals As New CheckBox()
    Private ReadOnly _chkMonthTotals As New CheckBox()

    Private ReadOnly _lblSummary As New Label()
    Private ReadOnly _btnExport As Button = Ui.MakeButton("Export…")
    Private ReadOnly _btnCancel As Button = Ui.MakeButton("Cancel")

    Private _loading As Boolean = True

    Private Shared ReadOnly SortFields As ExportSortField() = {
        ExportSortField.BillingNumber, ExportSortField.PrintedAt, ExportSortField.Document, ExportSortField.Pages,
        ExportSortField.PrintType, ExportSortField.PricePerPage, ExportSortField.Total, ExportSortField.UserName}
    Private Shared ReadOnly ThenFields As ExportSortField() = {
        ExportSortField.None, ExportSortField.PrintedAt, ExportSortField.BillingNumber, ExportSortField.Document, ExportSortField.Pages,
        ExportSortField.PrintType, ExportSortField.PricePerPage, ExportSortField.Total, ExportSortField.UserName}

    ''' <summary>The choices made (valid after ShowDialog returns OK).</summary>
    Public Property Result As ExportOptions
    ''' <summary>The jobs to export, already filtered and sorted (valid after ShowDialog returns OK).</summary>
    Public Property ResultRows As List(Of JobRecord)

    ''' <param name="allRows">Every job in the log.</param>
    ''' <param name="initial">Starting choices, normally what the Print Log is showing.</param>
    ''' <param name="names">Client name per billing number (may be Nothing).</param>
    Public Sub New(allRows As List(Of JobRecord), initial As ExportOptions, Optional names As IDictionary(Of String, String) = Nothing)
        _allRows = allRows
        _names = names

        SuspendLayout()
        Ui.Prepare(Me)
        Text = "Export to Excel"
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
        Dim row As Integer = 0

        ' ------------------------------------------------------ which jobs
        AddHeading(root, "Which jobs", row)

        ConfigureDate(_dtFrom, initial.FromDate)
        ConfigureDate(_dtTo, initial.ToDate)
        Dim toLabel As Label = Ui.MakeLabel("to")
        toLabel.Margin = New Padding(0, 6, 6, 6)
        root.Controls.Add(Ui.MakeLabel("Dates:"), 0, row)
        root.Controls.Add(Ui.MakeFlow(_dtFrom, toLabel, _dtTo, _btnThisMonth, _btnLastMonth, _btnAllDates), 1, row)
        row += 1

        _optAllBilling.Text = "&All billing numbers"
        _optAllBilling.AutoSize = True
        _optAllBilling.Margin = New Padding(3, 4, 3, 0)
        _optSomeBilling.Text = "&Only the ones ticked below:"
        _optSomeBilling.AutoSize = True
        _optSomeBilling.Margin = New Padding(3, 2, 3, 2)
        _lstBilling.CheckOnClick = True
        _lstBilling.IntegralHeight = False
        _lstBilling.Size = New Size(300, 110)
        _lstBilling.Margin = New Padding(20, 2, 3, 2)
        Dim numbers As List(Of String) = allRows.Select(Function(r) r.BillingNumber).
            Distinct(StringComparer.CurrentCultureIgnoreCase).ToList()
        numbers.Sort(AddressOf JobExport.NaturalCompare)
        Dim preTicked As New HashSet(Of String)(initial.BillingNumbers, StringComparer.CurrentCultureIgnoreCase)
        For Each n In numbers
            _lstBilling.Items.Add(New BillingItem(n, Store.ClientNameOf(names, n)), preTicked.Contains(n))
        Next
        Dim tickButtons As FlowLayoutPanel = Ui.MakeFlow(_btnTickAll, _btnTickNone)
        tickButtons.Margin = New Padding(17, 0, 0, 4)
        Dim billingPanel As New FlowLayoutPanel() With {
            .FlowDirection = FlowDirection.TopDown, .AutoSize = True, .AutoSizeMode = AutoSizeMode.GrowAndShrink,
            .WrapContents = False, .Margin = New Padding(0)}
        billingPanel.Controls.Add(_optAllBilling)
        billingPanel.Controls.Add(_optSomeBilling)
        billingPanel.Controls.Add(_lstBilling)
        billingPanel.Controls.Add(tickButtons)
        Dim billingLabel As Label = Ui.MakeLabel("Billing numbers:")
        billingLabel.Anchor = AnchorStyles.Left Or AnchorStyles.Top
        root.Controls.Add(billingLabel, 0, row)
        root.Controls.Add(billingPanel, 1, row)
        row += 1
        If initial.BillingNumbers.Count > 0 Then _optSomeBilling.Checked = True Else _optAllBilling.Checked = True

        ConfigureCombo(_cboType, 230)
        _cboType.Items.AddRange(New Object() {"Black & White and Color", "Black & White only", "Color only"})
        _cboType.SelectedIndex = CInt(initial.TypeFilter)
        root.Controls.Add(Ui.MakeLabel("Printed in:"), 0, row)
        root.Controls.Add(_cboType, 1, row)
        row += 1

        ConfigureCombo(_cboUser, 230)
        _cboUser.Items.Add("All users")
        For Each u In allRows.Select(Function(r) r.UserName).Where(Function(x) Not String.IsNullOrWhiteSpace(x)).
            Distinct(StringComparer.CurrentCultureIgnoreCase).OrderBy(Function(x) x, StringComparer.CurrentCultureIgnoreCase)
            _cboUser.Items.Add(u)
        Next
        _cboUser.SelectedIndex = 0
        If Not String.IsNullOrWhiteSpace(initial.UserName) Then
            Dim index As Integer = _cboUser.FindStringExact(initial.UserName.Trim())
            If index > 0 Then _cboUser.SelectedIndex = index
        End If
        root.Controls.Add(Ui.MakeLabel("User:"), 0, row)
        root.Controls.Add(_cboUser, 1, row)
        row += 1

        _txtSearch.Width = 230
        _txtSearch.Text = If(initial.SearchText, "")
        Dim searchHint As Label = Ui.MakeLabel("(billing number, client, document or user)")
        searchHint.ForeColor = SystemColors.GrayText
        root.Controls.Add(Ui.MakeLabel("&Text contains:"), 0, row)
        root.Controls.Add(Ui.MakeFlow(_txtSearch, searchHint), 1, row)
        row += 1

        ' ----------------------------------------------------------- order
        AddHeading(root, "Order", row)

        ConfigureCombo(_cboSort, 170)
        For Each f In SortFields
            _cboSort.Items.Add(JobExport.FieldName(f))
        Next
        _cboSort.SelectedIndex = Math.Max(0, Array.IndexOf(SortFields, initial.SortBy))
        ConfigureDirection(_cboSortDir, initial.SortDescending)
        root.Controls.Add(Ui.MakeLabel("&Sort by:"), 0, row)
        root.Controls.Add(Ui.MakeFlow(_cboSort, _cboSortDir), 1, row)
        row += 1

        ConfigureCombo(_cboThen, 170)
        For Each f In ThenFields
            _cboThen.Items.Add(JobExport.FieldName(f))
        Next
        _cboThen.SelectedIndex = Math.Max(0, Array.IndexOf(ThenFields, initial.ThenBy))
        ConfigureDirection(_cboThenDir, initial.ThenDescending)
        root.Controls.Add(Ui.MakeLabel("T&hen by:"), 0, row)
        root.Controls.Add(Ui.MakeFlow(_cboThen, _cboThenDir), 1, row)
        row += 1

        ' ---------------------------------------------------- also include
        AddHeading(root, "Also include", row)
        _chkSummary.Text = "A summary sheet with &charts and key numbers"
        _chkSummary.AutoSize = True
        _chkSummary.Checked = initial.IncludeSummary
        _chkSummary.Margin = New Padding(3, 3, 3, 0)
        root.Controls.Add(_chkSummary, 1, row)
        row += 1
        _chkBillingTotals.Text = "A sheet of totals by &billing number"
        _chkBillingTotals.AutoSize = True
        _chkBillingTotals.Checked = initial.IncludeBillingTotals
        _chkBillingTotals.Margin = New Padding(3, 3, 3, 0)
        _chkMonthTotals.Text = "A sheet of totals by &month"
        _chkMonthTotals.AutoSize = True
        _chkMonthTotals.Checked = initial.IncludeMonthTotals
        _chkMonthTotals.Margin = New Padding(3, 3, 3, 3)
        root.Controls.Add(_chkBillingTotals, 1, row)
        row += 1
        root.Controls.Add(_chkMonthTotals, 1, row)
        row += 1

        ' ------------------------------------------------ summary, buttons
        _lblSummary.AutoSize = True
        _lblSummary.UseMnemonic = False
        _lblSummary.Font = New Font(SystemFonts.MessageBoxFont, FontStyle.Bold)
        _lblSummary.Margin = New Padding(3, 14, 3, 4)
        root.Controls.Add(_lblSummary, 0, row)
        root.SetColumnSpan(_lblSummary, 2)
        row += 1

        Dim hint As Label = Ui.MakeHint("The Jobs sheet has filter and sort arrows on its header row, so it can be narrowed down further in Excel.", 520)
        root.Controls.Add(hint, 0, row)
        root.SetColumnSpan(hint, 2)
        row += 1

        Dim buttons As FlowLayoutPanel = Ui.MakeFlow(_btnExport, _btnCancel)
        buttons.Anchor = AnchorStyles.Right
        buttons.Margin = New Padding(0, 6, 0, 0)
        root.Controls.Add(buttons, 0, row)
        root.SetColumnSpan(buttons, 2)

        Controls.Add(root)
        AcceptButton = _btnExport
        CancelButton = _btnCancel

        ' ---------------------------------------------------------- events
        AddHandler _dtFrom.ValueChanged, Sub() UpdateSummary()
        AddHandler _dtTo.ValueChanged, Sub() UpdateSummary()
        AddHandler _btnThisMonth.Click, Sub() SetRange(MonthStart(0), MonthStart(1).AddDays(-1))
        AddHandler _btnLastMonth.Click, Sub() SetRange(MonthStart(-1), MonthStart(0).AddDays(-1))
        AddHandler _btnAllDates.Click, Sub() SetRange(Nothing, Nothing)
        AddHandler _optAllBilling.CheckedChanged, Sub() UpdateSummary()
        AddHandler _optSomeBilling.CheckedChanged, Sub() UpdateSummary()
        AddHandler _lstBilling.ItemCheck, AddressOf OnBillingItemCheck
        AddHandler _btnTickAll.Click, Sub() TickAll(True)
        AddHandler _btnTickNone.Click, Sub() TickAll(False)
        AddHandler _cboType.SelectedIndexChanged, Sub() UpdateSummary()
        AddHandler _cboUser.SelectedIndexChanged, Sub() UpdateSummary()
        AddHandler _txtSearch.TextChanged, Sub() UpdateSummary()
        AddHandler _btnExport.Click, AddressOf OnExportClick

        _loading = False
        UpdateSummary()

        ResumeLayout(False)
        PerformLayout()
    End Sub

    Private Shared Sub AddHeading(root As TableLayoutPanel, text As String, ByRef row As Integer)
        Dim heading As Label = Ui.MakeLabel(text, True)
        heading.Margin = New Padding(0, If(row = 0, 0, 12), 3, 4)
        root.Controls.Add(heading, 0, row)
        root.SetColumnSpan(heading, 2)
        row += 1
    End Sub

    Private Shared Sub ConfigureDate(d As DateTimePicker, value As Date?)
        d.Format = DateTimePickerFormat.Short
        d.ShowCheckBox = True
        d.Width = 135
        d.Margin = New Padding(3, 4, 6, 3)
        If value.HasValue Then d.Value = value.Value
        d.Checked = value.HasValue
    End Sub

    Private Shared Sub ConfigureCombo(c As ComboBox, width As Integer)
        c.DropDownStyle = ComboBoxStyle.DropDownList
        c.Width = width
        c.Margin = New Padding(3, 4, 6, 3)
    End Sub

    Private Shared Sub ConfigureDirection(c As ComboBox, descending As Boolean)
        ConfigureCombo(c, 300)
        c.Items.Add("Ascending (A to Z, oldest or smallest first)")
        c.Items.Add("Descending (Z to A, newest or largest first)")
        c.SelectedIndex = If(descending, 1, 0)
    End Sub

    Private Shared Function MonthStart(offsetMonths As Integer) As Date
        Return New Date(Date.Today.Year, Date.Today.Month, 1).AddMonths(offsetMonths)
    End Function

    Private Sub SetRange(fromDate As Date?, toDate As Date?)
        _loading = True
        Try
            If fromDate.HasValue Then _dtFrom.Value = fromDate.Value
            _dtFrom.Checked = fromDate.HasValue
            If toDate.HasValue Then _dtTo.Value = toDate.Value
            _dtTo.Checked = toDate.HasValue
        Finally
            _loading = False
        End Try
        UpdateSummary()
    End Sub

    Private Sub TickAll(ticked As Boolean)
        _loading = True
        Try
            For i As Integer = 0 To _lstBilling.Items.Count - 1
                _lstBilling.SetItemChecked(i, ticked)
            Next
            If ticked Then _optSomeBilling.Checked = True
        Finally
            _loading = False
        End Try
        UpdateSummary()
    End Sub

    Private Sub OnBillingItemCheck(sender As Object, e As ItemCheckEventArgs)
        If _loading Then Return
        ' The tick has not been applied yet when this fires, so refresh a moment later.
        BeginInvoke(New Action(
            Sub()
                If Not _optSomeBilling.Checked Then _optSomeBilling.Checked = True
                UpdateSummary()
            End Sub))
    End Sub

    Private Function Collect() As ExportOptions
        Dim o As New ExportOptions()
        If _dtFrom.Checked Then o.FromDate = _dtFrom.Value.Date
        If _dtTo.Checked Then o.ToDate = _dtTo.Value.Date
        If _optSomeBilling.Checked Then
            For Each item In _lstBilling.CheckedItems
                o.BillingNumbers.Add(DirectCast(item, BillingItem).Number)
            Next
        End If
        o.TypeFilter = CType(Math.Max(0, _cboType.SelectedIndex), ExportTypeFilter)
        o.UserName = If(_cboUser.SelectedIndex > 0, CStr(_cboUser.SelectedItem), "")
        o.SearchText = _txtSearch.Text.Trim()
        o.SortBy = SortFields(Math.Max(0, _cboSort.SelectedIndex))
        o.SortDescending = _cboSortDir.SelectedIndex = 1
        o.ThenBy = ThenFields(Math.Max(0, _cboThen.SelectedIndex))
        o.ThenDescending = _cboThenDir.SelectedIndex = 1
        o.IncludeSummary = _chkSummary.Checked
        o.IncludeBillingTotals = _chkBillingTotals.Checked
        o.IncludeMonthTotals = _chkMonthTotals.Checked
        Return o
    End Function

    ''' <summary>"Only the ticked ones" with nothing ticked would otherwise mean "everything".</summary>
    Private Function NothingTicked() As Boolean
        Return _optSomeBilling.Checked AndAlso _lstBilling.CheckedItems.Count = 0
    End Function

    Private Sub UpdateSummary()
        If _loading Then Return
        _lstBilling.Enabled = True
        If NothingTicked() Then
            _lblSummary.Text = "Tick at least one billing number, or choose All billing numbers."
            _lblSummary.ForeColor = Color.Firebrick
            _btnExport.Enabled = False
            Return
        End If
        If _dtFrom.Checked AndAlso _dtTo.Checked AndAlso _dtFrom.Value.Date > _dtTo.Value.Date Then
            _lblSummary.Text = "The first date is after the last date."
            _lblSummary.ForeColor = Color.Firebrick
            _btnExport.Enabled = False
            Return
        End If

        Dim rows As List(Of JobRecord) = JobExport.Apply(_allRows, Collect(), _names)
        If rows.Count = 0 Then
            _lblSummary.Text = "No jobs match these choices."
            _lblSummary.ForeColor = Color.Firebrick
            _btnExport.Enabled = False
            Return
        End If
        Dim bw As Integer = 0
        Dim colorPages As Integer = 0
        Dim amount As Decimal = 0
        For Each r In rows
            If r.IsColor Then colorPages += r.Pages Else bw += r.Pages
            amount += r.Total
        Next
        _lblSummary.Text = "This will export " & rows.Count.ToString("N0") & If(rows.Count = 1, " job: ", " jobs: ") &
                           bw.ToString("N0") & " B&W pages, " & colorPages.ToString("N0") & " color pages, " & Ui.Money(amount)
        _lblSummary.ForeColor = SystemColors.ControlText
        _btnExport.Enabled = True
    End Sub

    Private Sub OnExportClick(sender As Object, e As EventArgs)
        If NothingTicked() Then Return
        Dim o As ExportOptions = Collect()
        Dim rows As List(Of JobRecord) = JobExport.Apply(_allRows, o, _names)
        If rows.Count = 0 Then Return
        Result = o
        ResultRows = rows
        DialogResult = DialogResult.OK
        Close()
    End Sub
End Class
