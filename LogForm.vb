Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Drawing
Imports System.Linq
Imports System.Windows.Forms

''' <summary>
''' The Print Log: summary tiles, totals per billing number (click one to see just its jobs),
''' every billed job, totals by month, search-as-you-type and the Excel export.
''' </summary>
Public Class LogForm
    Inherits Form

    Private ReadOnly _store As Store
    Private ReadOnly _getSettings As Func(Of AppSettings)
    Private ReadOnly _openSettings As Action

    ' Filters
    Private ReadOnly _txtSearch As New TextBox()
    Private ReadOnly _btnToday As Button = Ui.MakeButton("Today")
    Private ReadOnly _btnThisMonth As Button = Ui.MakeButton("This month")
    Private ReadOnly _btnLastMonth As Button = Ui.MakeButton("Last month")
    Private ReadOnly _btnAll As Button = Ui.MakeButton("All dates")
    Private ReadOnly _dtFrom As New DateTimePicker()
    Private ReadOnly _dtTo As New DateTimePicker()
    Private ReadOnly _searchTimer As New Timer()

    ' Summary tiles
    Private ReadOnly _tileJobs As New Label()
    Private ReadOnly _tileBw As New Label()
    Private ReadOnly _tileColor As New Label()
    Private ReadOnly _tileAmount As New Label()

    ' Lists
    Private ReadOnly _tabs As New TabControl()
    Private ReadOnly _split As New SplitContainer()
    Private ReadOnly _gridClients As New DataGridView()
    Private ReadOnly _gridJobs As New DataGridView()
    Private ReadOnly _gridMonths As New DataGridView()
    Private ReadOnly _lblJobsHeader As New Label()

    ' Bottom bar
    Private ReadOnly _lblScope As New Label()
    Private ReadOnly _btnSettings As Button = Ui.MakeButton("Settings…")
    Private ReadOnly _btnEdit As Button = Ui.MakeButton("Edit…")
    Private ReadOnly _btnDelete As Button = Ui.MakeButton("Delete…")
    Private ReadOnly _btnExport As Button = Ui.MakeButton("Export to Excel…")
    Private ReadOnly _btnClose As Button = Ui.MakeButton("Close")

    ''' <summary>Everything in the chosen dates.</summary>
    Private _loaded As New List(Of JobRecord)()
    ''' <summary>_loaded narrowed by the search box.</summary>
    Private _matching As New List(Of JobRecord)()
    ''' <summary>_matching narrowed to the billing number clicked on the left (what the tiles and job list show).</summary>
    Private _shown As New List(Of JobRecord)()
    ''' <summary>The billing number clicked on the left, or Nothing for all of them.</summary>
    Private _selectedBilling As String
    Private _updating As Boolean

    Private Const JobsPriceColumn As Integer = 5

    Public Sub New(store As Store, getSettings As Func(Of AppSettings), openSettings As Action)
        _store = store
        _getSettings = getSettings
        _openSettings = openSettings

        SuspendLayout()
        Ui.Prepare(Me)
        Text = "Print Log - " & Ui.Title
        StartPosition = FormStartPosition.CenterScreen
        ClientSize = New Size(1120, 660)
        MinimumSize = New Size(820, 480)

        Dim root As New TableLayoutPanel() With {.Dock = DockStyle.Fill, .ColumnCount = 1, .RowCount = 4}
        root.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
        root.RowStyles.Add(New RowStyle(SizeType.AutoSize))
        root.RowStyles.Add(New RowStyle(SizeType.AutoSize))
        root.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))
        root.RowStyles.Add(New RowStyle(SizeType.AutoSize))

        ' ---------------------------------------------------------- filters
        _txtSearch.Width = 210
        _txtSearch.Margin = New Padding(3, 4, 16, 3)
        ConfigureDate(_dtFrom)
        ConfigureDate(_dtTo)
        _btnAll.Margin = New Padding(3, 3, 16, 3)
        Dim filters As FlowLayoutPanel = Ui.MakeFlow(
            Ui.MakeLabel("&Search:"), _txtSearch,
            _btnToday, _btnThisMonth, _btnLastMonth, _btnAll,
            Ui.MakeLabel("From:"), _dtFrom, Ui.MakeLabel("To:"), _dtTo)
        filters.WrapContents = True
        filters.Dock = DockStyle.Fill
        filters.Padding = New Padding(8, 8, 8, 0)
        root.Controls.Add(filters, 0, 0)

        ' ------------------------------------------------------------ tiles
        Dim tiles As New TableLayoutPanel() With {
            .Dock = DockStyle.Fill, .ColumnCount = 4, .RowCount = 1, .AutoSize = True,
            .AutoSizeMode = AutoSizeMode.GrowAndShrink, .Padding = New Padding(7, 4, 7, 4)}
        For i As Integer = 1 To 4
            tiles.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
        Next
        tiles.Controls.Add(MakeTile("Jobs", _tileJobs, False), 0, 0)
        tiles.Controls.Add(MakeTile("Black & White pages", _tileBw, False), 1, 0)
        tiles.Controls.Add(MakeTile("Color pages", _tileColor, False), 2, 0)
        tiles.Controls.Add(MakeTile("Amount to bill", _tileAmount, True), 3, 0)
        root.Controls.Add(tiles, 0, 1)

        ' ------------------------------------------------------------ lists
        ConfigureGrid(_gridClients)
        AddColumn(_gridClients, "Billing number", 110, "", DataGridViewContentAlignment.MiddleLeft, False)
        AddColumn(_gridClients, "Jobs", 38, "N0", DataGridViewContentAlignment.MiddleRight, False)
        AddColumn(_gridClients, "B&W", 42, "N0", DataGridViewContentAlignment.MiddleRight, False)
        AddColumn(_gridClients, "Color", 42, "N0", DataGridViewContentAlignment.MiddleRight, False)
        AddColumn(_gridClients, "Amount", 62, "C2", DataGridViewContentAlignment.MiddleRight, False)

        ConfigureGrid(_gridJobs)
        AddColumn(_gridJobs, "Date", 105, "g", DataGridViewContentAlignment.MiddleLeft, True)
        AddColumn(_gridJobs, "Billing number", 90, "", DataGridViewContentAlignment.MiddleLeft, True)
        AddColumn(_gridJobs, "Document", 230, "", DataGridViewContentAlignment.MiddleLeft, True)
        AddColumn(_gridJobs, "Pages", 45, "N0", DataGridViewContentAlignment.MiddleRight, True)
        AddColumn(_gridJobs, "Type", 45, "", DataGridViewContentAlignment.MiddleLeft, True)
        AddColumn(_gridJobs, "Per page", 58, "", DataGridViewContentAlignment.MiddleRight, True)
        AddColumn(_gridJobs, "Total", 62, "C2", DataGridViewContentAlignment.MiddleRight, True)
        AddColumn(_gridJobs, "User", 65, "", DataGridViewContentAlignment.MiddleLeft, True)

        ConfigureGrid(_gridMonths)
        AddColumn(_gridMonths, "Month", 130, "MMMM yyyy", DataGridViewContentAlignment.MiddleLeft, True)
        AddColumn(_gridMonths, "Jobs", 60, "N0", DataGridViewContentAlignment.MiddleRight, True)
        AddColumn(_gridMonths, "B&W pages", 80, "N0", DataGridViewContentAlignment.MiddleRight, True)
        AddColumn(_gridMonths, "Color pages", 80, "N0", DataGridViewContentAlignment.MiddleRight, True)
        AddColumn(_gridMonths, "B&W amount", 90, "C2", DataGridViewContentAlignment.MiddleRight, True)
        AddColumn(_gridMonths, "Color amount", 90, "C2", DataGridViewContentAlignment.MiddleRight, True)
        AddColumn(_gridMonths, "Total", 90, "C2", DataGridViewContentAlignment.MiddleRight, True)

        _split.Dock = DockStyle.Fill
        _split.FixedPanel = FixedPanel.Panel1
        _split.Panel1.Controls.Add(_gridClients)
        _split.Panel1.Controls.Add(MakeHeader(New Label() With {.Text = "Billing numbers - click one to see only its jobs"}))
        _split.Panel2.Controls.Add(_gridJobs)
        _split.Panel2.Controls.Add(MakeHeader(_lblJobsHeader))

        Dim pageJobs As New TabPage("Jobs by billing number")
        pageJobs.Controls.Add(_split)
        Dim pageMonths As New TabPage("Totals by month")
        pageMonths.Controls.Add(_gridMonths)
        _tabs.TabPages.Add(pageJobs)
        _tabs.TabPages.Add(pageMonths)
        _tabs.Dock = DockStyle.Fill
        _tabs.Margin = New Padding(8, 2, 8, 2)
        root.Controls.Add(_tabs, 0, 2)

        ' ------------------------------------------------------- bottom bar
        _lblScope.AutoSize = False
        _lblScope.AutoEllipsis = True
        _lblScope.Dock = DockStyle.Fill
        _lblScope.TextAlign = ContentAlignment.MiddleLeft
        _lblScope.ForeColor = SystemColors.GrayText
        _lblScope.UseMnemonic = False
        _btnSettings.Margin = New Padding(3, 3, 12, 3)
        Dim bottom As New TableLayoutPanel() With {
            .Dock = DockStyle.Fill, .ColumnCount = 3, .RowCount = 1, .AutoSize = True,
            .AutoSizeMode = AutoSizeMode.GrowAndShrink, .Padding = New Padding(8, 2, 8, 8)}
        bottom.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        bottom.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
        bottom.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        bottom.Controls.Add(_btnSettings, 0, 0)
        bottom.Controls.Add(_lblScope, 1, 0)
        bottom.Controls.Add(Ui.MakeFlow(_btnEdit, _btnDelete, _btnExport, _btnClose), 2, 0)
        root.Controls.Add(bottom, 0, 3)

        Controls.Add(root)

        ' ----------------------------------------------------------- events
        _searchTimer.Interval = 250
        AddHandler _searchTimer.Tick, Sub()
                                          _searchTimer.Stop()
                                          ApplySearch()
                                      End Sub
        AddHandler _txtSearch.TextChanged, Sub()
                                               _searchTimer.Stop()
                                               _searchTimer.Start()
                                           End Sub
        AddHandler _btnToday.Click, Sub() SetRange(Date.Today, Date.Today)
        AddHandler _btnThisMonth.Click, Sub() SetRange(MonthStart(0), MonthStart(1).AddDays(-1))
        AddHandler _btnLastMonth.Click, Sub() SetRange(MonthStart(-1), MonthStart(0).AddDays(-1))
        AddHandler _btnAll.Click, Sub() SetRange(Nothing, Nothing)
        AddHandler _dtFrom.ValueChanged, Sub()
                                             If Not _updating Then Reload()
                                         End Sub
        AddHandler _dtTo.ValueChanged, Sub()
                                           If Not _updating Then Reload()
                                       End Sub
        AddHandler _gridClients.SelectionChanged, AddressOf OnClientSelectionChanged
        AddHandler _gridJobs.CellFormatting, AddressOf OnJobsCellFormatting
        AddHandler _gridJobs.CellDoubleClick, Sub(sender As Object, e As DataGridViewCellEventArgs)
                                                  If e.RowIndex >= 0 Then EditSelected()
                                              End Sub
        AddHandler _gridJobs.SelectionChanged, Sub() UpdateButtons()
        AddHandler _btnSettings.Click, Sub()
                                           If _openSettings IsNot Nothing Then _openSettings()
                                       End Sub
        AddHandler _btnEdit.Click, Sub() EditSelected()
        AddHandler _btnDelete.Click, Sub() DeleteSelected()
        AddHandler _btnExport.Click, Sub() Export()
        AddHandler _btnClose.Click, Sub() Close()

        ResumeLayout(False)
        PerformLayout()

        ' Open on the current month.
        SetRange(MonthStart(0), MonthStart(1).AddDays(-1))
    End Sub

    Protected Overrides Sub OnLoad(e As EventArgs)
        MyBase.OnLoad(e)
        ' The billing-number list keeps a fixed width; the job list takes the rest.
        Try
            Dim dpiScale As Single = 1.0F
            Using g As Graphics = CreateGraphics()
                dpiScale = g.DpiX / 96.0F
            End Using
            Dim wanted As Integer = CInt(360 * dpiScale)
            If _split.Width > wanted + 200 Then _split.SplitterDistance = wanted
        Catch
        End Try
    End Sub

    Protected Overrides Sub Dispose(disposing As Boolean)
        If disposing Then _searchTimer.Dispose()
        MyBase.Dispose(disposing)
    End Sub

    ' ------------------------------------------------------------- building

    Private Shared Function MonthStart(offsetMonths As Integer) As Date
        Return New Date(Date.Today.Year, Date.Today.Month, 1).AddMonths(offsetMonths)
    End Function

    Private Shared Function MakeTile(caption As String, value As Label, accent As Boolean) As Control
        Dim tile As New TableLayoutPanel() With {
            .ColumnCount = 1, .RowCount = 2, .Dock = DockStyle.Fill, .AutoSize = True,
            .AutoSizeMode = AutoSizeMode.GrowAndShrink, .BackColor = SystemColors.Window,
            .Margin = New Padding(4), .Padding = New Padding(12, 8, 12, 8)}
        tile.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
        Dim captionLabel As New Label() With {
            .Text = caption, .AutoSize = True, .ForeColor = SystemColors.GrayText,
            .UseMnemonic = False, .Margin = New Padding(0, 0, 0, 2)}
        value.AutoSize = True
        value.UseMnemonic = False
        value.Margin = New Padding(0)
        value.Font = New Font(SystemFonts.MessageBoxFont.FontFamily, SystemFonts.MessageBoxFont.SizeInPoints + 8.0F, FontStyle.Bold)
        value.ForeColor = If(accent, Color.FromArgb(22, 120, 70), SystemColors.ControlText)
        value.Text = "0"
        tile.Controls.Add(captionLabel, 0, 0)
        tile.Controls.Add(value, 0, 1)
        Return tile
    End Function

    Private Shared Function MakeHeader(label As Label) As Label
        label.Dock = DockStyle.Top
        label.AutoSize = False
        label.Height = 24
        label.TextAlign = ContentAlignment.MiddleLeft
        label.Padding = New Padding(2, 0, 0, 0)
        label.UseMnemonic = False
        label.Font = New Font(SystemFonts.MessageBoxFont, FontStyle.Bold)
        Return label
    End Function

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

    Private Shared Sub AddColumn(g As DataGridView, header As String, weight As Integer, format As String, align As DataGridViewContentAlignment, sortable As Boolean)
        Dim c As New DataGridViewTextBoxColumn() With {
            .HeaderText = header, .FillWeight = weight,
            .SortMode = If(sortable, DataGridViewColumnSortMode.Automatic, DataGridViewColumnSortMode.NotSortable)}
        c.DefaultCellStyle.Alignment = align
        c.HeaderCell.Style.Alignment = align
        If format.Length > 0 Then c.DefaultCellStyle.Format = format
        g.Columns.Add(c)
    End Sub

    ' ------------------------------------------------------------ filtering

    Private Sub SetRange(fromDate As Date?, toDate As Date?)
        _updating = True
        Try
            _dtFrom.Checked = fromDate.HasValue
            If fromDate.HasValue Then _dtFrom.Value = fromDate.Value
            _dtTo.Checked = toDate.HasValue
            If toDate.HasValue Then _dtTo.Value = toDate.Value
        Finally
            _updating = False
        End Try
        Reload()
    End Sub

    ''' <summary>Re-reads the log for the chosen dates, keeping the search and the selected billing number.</summary>
    Public Sub Reload()
        Dim fromDate As Date? = Nothing
        Dim toDate As Date? = Nothing
        If _dtFrom.Checked Then fromDate = _dtFrom.Value.Date
        If _dtTo.Checked Then toDate = _dtTo.Value.Date
        Try
            _loaded = _store.GetJobs(fromDate, toDate, "")
        Catch ex As Exception
            Ui.Warn(Me, "The print log could not be read: " & ex.Message)
            Return
        End Try
        ApplySearch()
    End Sub

    ''' <summary>Applies the search box and rebuilds the billing-number list.</summary>
    Private Sub ApplySearch()
        _matching = Store.Search(_loaded, _txtSearch.Text)
        Dim sums As List(Of BillingSummary) = Store.Summarize(_matching)

        _updating = True
        Try
            _gridClients.Rows.Clear()
            Dim allIndex As Integer = _gridClients.Rows.Add(
                "All (" & sums.Count.ToString("N0") & ")", _matching.Count,
                sums.Sum(Function(x) x.BwPages), sums.Sum(Function(x) x.ColorPages), sums.Sum(Function(x) x.Amount))
            _gridClients.Rows(allIndex).Tag = Nothing
            _gridClients.Rows(allIndex).DefaultCellStyle.Font = New Font(_gridClients.Font, FontStyle.Bold)

            Dim selectIndex As Integer = allIndex
            For Each s In sums
                Dim index As Integer = _gridClients.Rows.Add(s.BillingNumber, s.Jobs, s.BwPages, s.ColorPages, s.Amount)
                _gridClients.Rows(index).Tag = s.BillingNumber
                If _selectedBilling IsNot Nothing AndAlso String.Equals(s.BillingNumber, _selectedBilling, StringComparison.CurrentCultureIgnoreCase) Then selectIndex = index
            Next
            If selectIndex = allIndex Then _selectedBilling = Nothing

            _gridClients.ClearSelection()
            _gridClients.Rows(selectIndex).Selected = True
            _gridClients.CurrentCell = _gridClients.Rows(selectIndex).Cells(0)
        Finally
            _updating = False
        End Try
        ApplySelection()
    End Sub

    Private Sub OnClientSelectionChanged(sender As Object, e As EventArgs)
        If _updating OrElse _gridClients.SelectedRows.Count = 0 Then Return
        Dim chosen As String = TryCast(_gridClients.SelectedRows(0).Tag, String)
        If String.Equals(chosen, _selectedBilling, StringComparison.Ordinal) Then Return
        _selectedBilling = chosen
        ApplySelection()
    End Sub

    ''' <summary>Shows the jobs, monthly totals and tiles for the selected billing number (or all).</summary>
    Private Sub ApplySelection()
        If _selectedBilling Is Nothing Then
            _shown = _matching
        Else
            _shown = _matching.Where(Function(r) String.Equals(r.BillingNumber, _selectedBilling, StringComparison.CurrentCultureIgnoreCase)).ToList()
        End If

        _gridJobs.Rows.Clear()
        For Each r In _shown
            Dim index As Integer = _gridJobs.Rows.Add(r.PrintedAt, r.BillingNumber, r.Document, r.Pages, r.ColorText, r.PricePerPage, r.Total, r.UserName)
            _gridJobs.Rows(index).Tag = r
        Next

        _gridMonths.Rows.Clear()
        For Each m In Store.SummarizeByMonth(_shown)
            _gridMonths.Rows.Add(m.Month, m.Jobs, m.BwPages, m.ColorPages, m.BwAmount, m.ColorAmount, m.Amount)
        Next

        Dim bw As Integer = 0
        Dim color As Integer = 0
        Dim amount As Decimal = 0
        For Each r In _shown
            If r.IsColor Then color += r.Pages Else bw += r.Pages
            amount += r.Total
        Next
        _tileJobs.Text = _shown.Count.ToString("N0")
        _tileBw.Text = bw.ToString("N0")
        _tileColor.Text = color.ToString("N0")
        _tileAmount.Text = Ui.Money(amount)

        _lblJobsHeader.Text = If(_selectedBilling Is Nothing, "Jobs - all billing numbers", "Jobs - billing number " & _selectedBilling)
        _lblScope.Text = ScopeText()
        UpdateButtons()
    End Sub

    ''' <summary>Plain-words description of what is on screen, also used in the export.</summary>
    Private Function ScopeText() As String
        Dim parts As New List(Of String)()
        parts.Add(If(_selectedBilling Is Nothing, "All billing numbers", "Billing number " & _selectedBilling))
        If _dtFrom.Checked AndAlso _dtTo.Checked Then
            parts.Add(If(_dtFrom.Value.Date = _dtTo.Value.Date, _dtFrom.Value.ToString("d"), _dtFrom.Value.ToString("d") & " to " & _dtTo.Value.ToString("d")))
        ElseIf _dtFrom.Checked Then
            parts.Add("from " & _dtFrom.Value.ToString("d"))
        ElseIf _dtTo.Checked Then
            parts.Add("up to " & _dtTo.Value.ToString("d"))
        Else
            parts.Add("all dates")
        End If
        If _txtSearch.Text.Trim().Length > 0 Then parts.Add("matching """ & _txtSearch.Text.Trim() & """")
        Return "Showing: " & String.Join(", ", parts)
    End Function

    Private Sub OnJobsCellFormatting(sender As Object, e As DataGridViewCellFormattingEventArgs)
        If e.ColumnIndex = JobsPriceColumn AndAlso TypeOf e.Value Is Decimal Then
            e.Value = Ui.Price(DirectCast(e.Value, Decimal))
            e.FormattingApplied = True
        End If
    End Sub

    ' -------------------------------------------------------------- actions

    Private Function SelectedRecord() As JobRecord
        If _gridJobs.SelectedRows.Count = 0 Then Return Nothing
        Return TryCast(_gridJobs.SelectedRows(0).Tag, JobRecord)
    End Function

    Private Sub UpdateButtons()
        Dim hasJob As Boolean = SelectedRecord() IsNot Nothing
        _btnEdit.Enabled = hasJob
        _btnDelete.Enabled = hasJob
        _btnExport.Enabled = _shown.Count > 0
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

    ''' <summary>Exports exactly what is on screen: the jobs shown, with totals by billing number and by month.</summary>
    Private Sub Export()
        Using dialog As New SaveFileDialog()
            dialog.Filter = "Excel workbook (*.xlsx)|*.xlsx"
            Dim namePart As String = If(_selectedBilling Is Nothing, "", " " & SafeFileText(_selectedBilling))
            dialog.FileName = "PrintBill" & namePart & " " & Date.Today.ToString("yyyy-MM-dd") & ".xlsx"
            dialog.OverwritePrompt = True
            If dialog.ShowDialog(Me) <> DialogResult.OK Then Return

            Dim jobs As New XlsxSheet() With {
                .Name = "Jobs",
                .Headers = New String() {"Date", "Billing number", "Document", "Pages", "Type", "Price per page", "Total", "User", "Computer", "Printer"},
                .Formats = New String() {"datetime", "", "", "int", "", "price", "money", "", "", ""},
                .Widths = New Double() {18, 18, 45, 8, 8, 14, 12, 14, 16, 24}}
            For Each r In _shown
                jobs.Rows.Add(New Object() {r.PrintedAt, r.BillingNumber, r.Document, r.Pages, r.ColorText, r.PricePerPage, r.Total, r.UserName, r.Computer, r.Printer})
            Next

            Dim byBilling As New XlsxSheet() With {
                .Name = "By billing number",
                .Headers = New String() {"Billing number", "Jobs", "B&W pages", "Color pages", "B&W amount", "Color amount", "Total"},
                .Formats = New String() {"", "int", "int", "int", "money", "money", "money"},
                .Widths = New Double() {22, 8, 12, 12, 14, 14, 14}}
            For Each s In Store.Summarize(_shown)
                byBilling.Rows.Add(New Object() {s.BillingNumber, s.Jobs, s.BwPages, s.ColorPages, s.BwAmount, s.ColorAmount, s.Amount})
            Next

            Dim byMonth As New XlsxSheet() With {
                .Name = "By month",
                .Headers = New String() {"Month", "Jobs", "B&W pages", "Color pages", "B&W amount", "Color amount", "Total"},
                .Formats = New String() {"", "int", "int", "int", "money", "money", "money"},
                .Widths = New Double() {18, 8, 12, 12, 14, 14, 14}}
            For Each m In Store.SummarizeByMonth(_shown)
                byMonth.Rows.Add(New Object() {m.Month.ToString("MMMM yyyy"), m.Jobs, m.BwPages, m.ColorPages, m.BwAmount, m.ColorAmount, m.Amount})
            Next

            Try
                XlsxWriter.Write(dialog.FileName, New List(Of XlsxSheet) From {jobs, byBilling, byMonth})
            Catch ex As Exception
                Ui.Warn(Me, "The file could not be written (is it open in Excel?): " & ex.Message)
                Return
            End Try
            If Ui.Confirm(Me, "Exported " & _shown.Count.ToString("N0") & If(_shown.Count = 1, " job to", " jobs to") & Environment.NewLine & dialog.FileName &
                          Environment.NewLine & Environment.NewLine & "Open it now?") Then
                Try
                    Process.Start(dialog.FileName)
                Catch ex As Exception
                    Ui.Warn(Me, "The file was saved but could not be opened: " & ex.Message)
                End Try
            End If
        End Using
    End Sub

    Private Shared Function SafeFileText(text As String) As String
        Dim result As String = text
        For Each c In IO.Path.GetInvalidFileNameChars()
            result = result.Replace(c, "-"c)
        Next
        Return If(result.Length > 40, result.Substring(0, 40), result)
    End Function
End Class
