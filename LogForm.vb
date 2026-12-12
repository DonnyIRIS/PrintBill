Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Drawing
Imports System.Linq
Imports System.Windows.Forms

''' <summary>
''' The Print Log: a box to find a client or billing number, tiles with that client's figures,
''' totals per billing number (click one to see just its jobs), every billed job, totals by month,
''' the month-end report (each client and their total) and the Excel exports.
''' </summary>
Public Class LogForm
    Inherits Form

    Private ReadOnly _store As Store
    Private ReadOnly _getSettings As Func(Of AppSettings)
    Private ReadOnly _openSettings As Action
    Private ReadOnly _stopProgram As Action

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
    Private ReadOnly _tileAvgPages As New Label()
    Private ReadOnly _tileAvgAmount As New Label()
    Private ReadOnly _tileColorShare As New Label()
    Private ReadOnly _tileDates As New Label()

    ' Lists
    Private ReadOnly _tabs As New TabControl()
    Private ReadOnly _split As New SplitContainer()
    Private ReadOnly _gridClients As New DataGridView()
    Private ReadOnly _gridJobs As New DataGridView()
    Private ReadOnly _gridMonths As New DataGridView()
    Private ReadOnly _lblJobsHeader As New Label()
    Private ReadOnly _btnClientName As Button = Ui.MakeButton("Client &name…")

    ' Monthly report tab
    Private ReadOnly _cboMonth As New ComboBox()
    Private ReadOnly _btnReportExport As Button = Ui.MakeButton("Export this report to E&xcel…")
    Private ReadOnly _lblReport As New Label()
    Private ReadOnly _gridReport As New DataGridView()
    ''' <summary>Under the monthly report: the jobs behind the line that is clicked (or the whole month), so one can be corrected right there.</summary>
    Private ReadOnly _gridReportJobs As New DataGridView()
    Private ReadOnly _lblReportJobs As New Label()
    Private ReadOnly _splitReport As New SplitContainer()
    ''' <summary>The billing number of the report line that is clicked; Nothing shows the whole month's jobs.</summary>
    Private _reportBilling As String
    Private _fillingReport As Boolean

    ' Bottom bar
    Private ReadOnly _lblScope As New Label()
    Private ReadOnly _btnSettings As Button = Ui.MakeButton("Settings…")
    Private ReadOnly _btnStop As Button = Ui.MakeButton("Stop PrintBill…")
    Private ReadOnly _btnEdit As Button = Ui.MakeButton("Edit…")
    Private ReadOnly _btnDelete As Button = Ui.MakeButton("Delete…")
    Private ReadOnly _btnExport As Button = Ui.MakeButton("Export to Excel…")
    Private ReadOnly _btnClose As Button = Ui.MakeButton("Close")

    Private ReadOnly _office As OfficeLink
    Private ReadOnly _lblShow As Label = Ui.MakeLabel("Sho&w:")
    Private ReadOnly _cboScope As New ComboBox()
    Private ReadOnly _lblOffice As New Label()
    Private _officeRow As FlowLayoutPanel
    Private ReadOnly _btnOfficeRefresh As Button = Ui.MakeButton("Update now")
    ''' <summary>Everyone else's billing as last received; Nothing while only this person's printing is shown.</summary>
    Private _officeData As OfficeData

    ''' <summary>Everything in the chosen dates.</summary>
    Private _loaded As New List(Of JobRecord)()
    ''' <summary>_loaded narrowed by the search box.</summary>
    Private _matching As New List(Of JobRecord)()
    ''' <summary>_matching narrowed to the billing number clicked on the left (what the tiles and job list show).</summary>
    Private _shown As New List(Of JobRecord)()
    ''' <summary>The billing number clicked on the left, or Nothing for all of them.</summary>
    Private _selectedBilling As String
    ''' <summary>True when the search box, not a click, chose the billing number.</summary>
    Private _autoSelected As Boolean
    ''' <summary>The search text the last time a billing number was looked for.</summary>
    Private _lastSearchText As String = ""
    ''' <summary>Client name for each billing number that has one.</summary>
    Private _names As Dictionary(Of String, String) = Store.NewNameMap()
    ''' <summary>The month-end report on screen, and the jobs it was made from.</summary>
    Private _report As MonthReport
    Private _reportRows As New List(Of JobRecord)()
    Private _updating As Boolean

    Private Const JobsPriceColumn As Integer = 5
    Private Const ReportTabIndex As Integer = 2

    ''' <summary>An entry in the month list of the Monthly report tab.</summary>
    Private NotInheritable Class MonthItem
        Public ReadOnly Month As Date

        Public Sub New(month As Date)
            Me.Month = month
        End Sub

        Public Overrides Function ToString() As String
            Return Month.ToString("MMMM yyyy")
        End Function
    End Class

    ''' <param name="office">How to get at everyone else's billing; Nothing when the program has no office billing at all (the tests' windows).</param>
    Public Sub New(store As Store, getSettings As Func(Of AppSettings), openSettings As Action, stopProgram As Action, Optional office As OfficeLink = Nothing)
        _store = store
        _getSettings = getSettings
        _openSettings = openSettings
        _stopProgram = stopProgram
        _office = office

        SuspendLayout()
        Ui.Prepare(Me)
        Text = "Print Log - " & Ui.Title
        StartPosition = FormStartPosition.CenterScreen
        ClientSize = New Size(1200, 720)
        MinimumSize = New Size(820, 480)

        ' Rows: filters, office billing (hidden unless this PC takes part), numbers, lists, bottom bar.
        ' Each is a row of its own: a wrapping row of filters inside a second, nested table is measured far
        ' too tall on Windows and leaves an empty band above the numbers.
        Dim root As New TableLayoutPanel() With {.Dock = DockStyle.Fill, .ColumnCount = 1, .RowCount = 5}
        root.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
        root.RowStyles.Add(New RowStyle(SizeType.AutoSize))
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
        ' Whose printing: this person's, or everyone's in the office. Only there when this PC takes part in office billing.
        _cboScope.DropDownStyle = ComboBoxStyle.DropDownList
        _cboScope.Items.Add("My printing")
        _cboScope.Items.Add("Everyone in the office")
        _cboScope.SelectedIndex = 0
        _cboScope.Width = 200
        _cboScope.Margin = New Padding(3, 1, 8, 3)
        _lblShow.Margin = New Padding(11, 5, 3, 3)
        _lblShow.Anchor = AnchorStyles.Top Or AnchorStyles.Left
        _lblOffice.AutoSize = True
        _lblOffice.UseMnemonic = False
        _lblOffice.ForeColor = SystemColors.GrayText
        _lblOffice.Margin = New Padding(8, 0, 3, 4)
        _btnOfficeRefresh.Margin = New Padding(3, 0, 3, 2)
        Dim filters As FlowLayoutPanel = Ui.MakeFlow(
            Ui.MakeLabel("&Find client:"), _txtSearch,
            _btnToday, _btnThisMonth, _btnLastMonth, _btnAll,
            Ui.MakeLabel("From:"), _dtFrom, Ui.MakeLabel("To:"), _dtTo)
        filters.WrapContents = True
        filters.Dock = DockStyle.Fill
        filters.Padding = New Padding(8, 8, 8, 0)
        ' Its own row under the filters: whose printing, "Update now", and how fresh the others' printing is.
        Dim officeRow As FlowLayoutPanel = Ui.MakeFlow(_lblShow, _cboScope, _btnOfficeRefresh, _lblOffice)
        officeRow.Margin = New Padding(0)
        officeRow.WrapContents = False
        Dim fitOffice As Action = Sub() _lblOffice.MaximumSize = New Size(Math.Max(320, ClientSize.Width - 430), 0)
        fitOffice()
        AddHandler Resize, Sub() fitOffice()
        _officeRow = officeRow
        root.Controls.Add(filters, 0, 0)
        root.Controls.Add(officeRow, 0, 1)
        AddHandler _cboScope.SelectedIndexChanged, Sub()
                                                       If _updating Then Return
                                                       ShowOfficeControls()
                                                       Reload()
                                                   End Sub
        AddHandler _btnOfficeRefresh.Click, Sub()
                                                If _office Is Nothing Then Return
                                                _btnOfficeRefresh.Enabled = False
                                                _lblOffice.Text = "Sending and receiving…"
                                                _office.Refresh(Sub()
                                                                    If IsDisposed Then Return
                                                                    _btnOfficeRefresh.Enabled = True
                                                                    Reload()
                                                                End Sub)
                                            End Sub
        ShowOfficeControls()

        ' ------------------------------------------------------------ tiles
        Dim tiles As New TableLayoutPanel() With {
            .Dock = DockStyle.Fill, .ColumnCount = 4, .RowCount = 2, .AutoSize = True,
            .AutoSizeMode = AutoSizeMode.GrowAndShrink, .Padding = New Padding(7, 4, 7, 4)}
        For i As Integer = 1 To 4
            tiles.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
        Next
        tiles.Controls.Add(MakeTile("Jobs", _tileJobs, False, False), 0, 0)
        tiles.Controls.Add(MakeTile("Black & White pages", _tileBw, False, False), 1, 0)
        tiles.Controls.Add(MakeTile("Color pages", _tileColor, False, False), 2, 0)
        tiles.Controls.Add(MakeTile("Amount to bill", _tileAmount, True, False), 3, 0)
        tiles.Controls.Add(MakeTile("Average pages per job", _tileAvgPages, False, True), 0, 1)
        tiles.Controls.Add(MakeTile("Average amount per job", _tileAvgAmount, False, True), 1, 1)
        tiles.Controls.Add(MakeTile("Color share of pages", _tileColorShare, False, True), 2, 1)
        tiles.Controls.Add(MakeTile("First job - last job", _tileDates, False, True), 3, 1)
        root.Controls.Add(tiles, 0, 2)

        ' ------------------------------------------------------------ lists
        ConfigureGrid(_gridClients)
        AddColumn(_gridClients, "Billing number", 92, "", DataGridViewContentAlignment.MiddleLeft, False)
        AddColumn(_gridClients, "Client", 120, "", DataGridViewContentAlignment.MiddleLeft, False)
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
        _split.Panel1.Controls.Add(MakeHeader(New Label() With {.Text = "Clients - click one to see only its jobs"}))
        _split.Panel2.Controls.Add(_gridJobs)
        ' Header of the job list: what is shown, and the button that names the client.
        MakeHeader(_lblJobsHeader)
        _lblJobsHeader.Dock = DockStyle.Fill
        _lblJobsHeader.AutoEllipsis = True
        _btnClientName.Padding = New Padding(6, 0, 6, 0)
        _btnClientName.Margin = New Padding(3, 1, 0, 2)
        _btnClientName.Anchor = AnchorStyles.Right
        Dim jobsHeader As New TableLayoutPanel() With {
            .Dock = DockStyle.Top, .ColumnCount = 2, .RowCount = 1, .AutoSize = True,
            .AutoSizeMode = AutoSizeMode.GrowAndShrink, .Margin = New Padding(0)}
        jobsHeader.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
        jobsHeader.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        jobsHeader.Controls.Add(_lblJobsHeader, 0, 0)
        jobsHeader.Controls.Add(_btnClientName, 1, 0)
        _split.Panel2.Controls.Add(jobsHeader)

        ' Monthly report: every client printed for in one month, and the total.
        ConfigureGrid(_gridReport)
        AddColumn(_gridReport, "Client", 170, "", DataGridViewContentAlignment.MiddleLeft, False)
        AddColumn(_gridReport, "Billing number", 100, "", DataGridViewContentAlignment.MiddleLeft, False)
        AddColumn(_gridReport, "Jobs", 50, "N0", DataGridViewContentAlignment.MiddleRight, False)
        AddColumn(_gridReport, "B&W pages", 70, "N0", DataGridViewContentAlignment.MiddleRight, False)
        AddColumn(_gridReport, "Color pages", 70, "N0", DataGridViewContentAlignment.MiddleRight, False)
        AddColumn(_gridReport, "B&W amount", 80, "C2", DataGridViewContentAlignment.MiddleRight, False)
        AddColumn(_gridReport, "Color amount", 80, "C2", DataGridViewContentAlignment.MiddleRight, False)
        AddColumn(_gridReport, "Total to bill", 90, "C2", DataGridViewContentAlignment.MiddleRight, False)
        _cboMonth.DropDownStyle = ComboBoxStyle.DropDownList
        _cboMonth.Width = 170
        _cboMonth.MaxDropDownItems = 14
        _cboMonth.Margin = New Padding(3, 4, 12, 3)
        _lblReport.AutoSize = True
        _lblReport.UseMnemonic = False
        _lblReport.Anchor = AnchorStyles.Left
        _lblReport.Margin = New Padding(10, 6, 3, 6)
        Dim reportBar As FlowLayoutPanel = Ui.MakeFlow(Ui.MakeLabel("&Month:"), _cboMonth, _btnReportExport, _lblReport)
        reportBar.Dock = DockStyle.Top
        reportBar.Padding = New Padding(4, 6, 4, 4)

        Dim pageJobs As New TabPage("Jobs by client")
        pageJobs.Controls.Add(_split)
        Dim pageMonths As New TabPage("Totals by month")
        pageMonths.Controls.Add(_gridMonths)
        ' Under the report, the jobs it is made of: click a client's line for its jobs, then Edit or Delete one.
        ConfigureGrid(_gridReportJobs)
        AddColumn(_gridReportJobs, "Date", 105, "g", DataGridViewContentAlignment.MiddleLeft, True)
        AddColumn(_gridReportJobs, "Billing number", 90, "", DataGridViewContentAlignment.MiddleLeft, True)
        AddColumn(_gridReportJobs, "Document", 230, "", DataGridViewContentAlignment.MiddleLeft, True)
        AddColumn(_gridReportJobs, "Pages", 45, "N0", DataGridViewContentAlignment.MiddleRight, True)
        AddColumn(_gridReportJobs, "Type", 45, "", DataGridViewContentAlignment.MiddleLeft, True)
        AddColumn(_gridReportJobs, "Per page", 58, "", DataGridViewContentAlignment.MiddleRight, True)
        AddColumn(_gridReportJobs, "Total", 62, "C2", DataGridViewContentAlignment.MiddleRight, True)
        AddColumn(_gridReportJobs, "User", 65, "", DataGridViewContentAlignment.MiddleLeft, True)
        _splitReport.Dock = DockStyle.Fill
        _splitReport.Orientation = Orientation.Horizontal
        _splitReport.Panel1.Controls.Add(_gridReport)
        _splitReport.Panel2.Controls.Add(_gridReportJobs)
        _splitReport.Panel2.Controls.Add(MakeHeader(_lblReportJobs))

        Dim pageReport As New TabPage("Monthly report")
        pageReport.Controls.Add(_splitReport)
        pageReport.Controls.Add(reportBar)
        _tabs.TabPages.Add(pageJobs)
        _tabs.TabPages.Add(pageMonths)
        _tabs.TabPages.Add(pageReport)
        _tabs.Dock = DockStyle.Fill
        _tabs.Margin = New Padding(8, 2, 8, 2)
        root.Controls.Add(_tabs, 0, 3)

        ' ------------------------------------------------------- bottom bar
        _lblScope.AutoSize = False
        _lblScope.AutoEllipsis = True
        _lblScope.Dock = DockStyle.Fill
        _lblScope.TextAlign = ContentAlignment.MiddleLeft
        _lblScope.ForeColor = SystemColors.GrayText
        _lblScope.UseMnemonic = False
        _btnStop.Margin = New Padding(3, 3, 12, 3)
        _btnStop.Visible = stopProgram IsNot Nothing
        Dim bottom As New TableLayoutPanel() With {
            .Dock = DockStyle.Fill, .ColumnCount = 3, .RowCount = 1, .AutoSize = True,
            .AutoSizeMode = AutoSizeMode.GrowAndShrink, .Padding = New Padding(8, 2, 8, 8)}
        bottom.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        bottom.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
        bottom.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        bottom.Controls.Add(Ui.MakeFlow(_btnSettings, _btnStop), 0, 0)
        bottom.Controls.Add(_lblScope, 1, 0)
        bottom.Controls.Add(Ui.MakeFlow(_btnEdit, _btnDelete, _btnExport, _btnClose), 2, 0)
        root.Controls.Add(bottom, 0, 4)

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
        AddHandler _txtSearch.KeyDown, Sub(sender As Object, e As KeyEventArgs)
                                           If e.KeyCode <> Keys.Enter Then Return
                                           ' Enter looks straight away instead of waiting for the pause in typing.
                                           e.SuppressKeyPress = True
                                           _searchTimer.Stop()
                                           ApplySearch()
                                       End Sub
        AddHandler _btnClientName.Click, Sub() EditClientName()
        AddHandler _gridClients.CellDoubleClick, Sub(sender As Object, e As DataGridViewCellEventArgs)
                                                     If e.RowIndex >= 0 Then EditClientName()
                                                 End Sub
        AddHandler _cboMonth.SelectedIndexChanged, Sub()
                                                       If Not _updating Then ShowReport()
                                                   End Sub
        AddHandler _btnReportExport.Click, Sub() ExportReport()
        AddHandler _tabs.SelectedIndexChanged, Sub()
                                                   ShowFigures()
                                                   If _tabs.SelectedIndex = ReportTabIndex Then
                                                       FitReportSplit()
                                                       ' Coming to this tab starts with the whole month, and its newest job highlighted.
                                                       _gridReport.ClearSelection()
                                                       _reportBilling = Nothing
                                                       ShowReportJobs(True)
                                                   End If
                                                   UpdateButtons()
                                               End Sub
        AddHandler _gridReport.SelectionChanged, Sub()
                                                     If _fillingReport Then Return
                                                     ' A client's line shows its jobs; the Total line, or none, shows the whole month's.
                                                     Dim line As String = If(_gridReport.SelectedRows.Count = 0, Nothing, TryCast(_gridReport.SelectedRows(0).Tag, String))
                                                     If line = _reportBilling Then Return
                                                     _reportBilling = line
                                                     ShowReportJobs()
                                                 End Sub
        AddHandler _gridReportJobs.CellFormatting, AddressOf OnJobsCellFormatting
        AddHandler _gridReportJobs.CellDoubleClick, Sub(sender As Object, e As DataGridViewCellEventArgs)
                                                        If e.RowIndex >= 0 Then EditSelected()
                                                    End Sub
        AddHandler _gridReportJobs.SelectionChanged, Sub() UpdateButtons()
        AddHandler _splitReport.SplitterMoving, Sub() _reportSplitMoved = True
        AddHandler _gridReport.CellDoubleClick, Sub(sender As Object, e As DataGridViewCellEventArgs)
                                                    If e.RowIndex >= 0 Then OpenReportLine(e.RowIndex)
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
        AddHandler _btnStop.Click, Sub()
                                       If _stopProgram IsNot Nothing Then _stopProgram()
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

    <System.Runtime.InteropServices.DllImport("user32.dll", CharSet:=System.Runtime.InteropServices.CharSet.Unicode)>
    Private Shared Function SendMessage(hWnd As IntPtr, msg As Integer, wParam As IntPtr, lParam As String) As IntPtr
    End Function

    Private Const EM_SETCUEBANNER As Integer = &H1501

    Protected Overrides Sub OnLoad(e As EventArgs)
        MyBase.OnLoad(e)
        ' Grey hint inside the empty search box. Decoration only, so any failure is ignored.
        Try
            SendMessage(_txtSearch.Handle, EM_SETCUEBANNER, New IntPtr(1), "Client name or billing number")
        Catch
        End Try
        ' The billing-number list keeps a fixed width; the job list takes the rest.
        Try
            Dim dpiScale As Single = 1.0F
            Using g As Graphics = CreateGraphics()
                dpiScale = g.DpiX / 96.0F
            End Using
            Dim wanted As Integer = CInt(470 * dpiScale)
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

    ''' <summary>A white box with a grey caption and a big figure. small = the second, quieter row of tiles.</summary>
    Private Shared Function MakeTile(caption As String, value As Label, accent As Boolean, small As Boolean) As Control
        Dim tile As New TableLayoutPanel() With {
            .ColumnCount = 1, .RowCount = 2, .Dock = DockStyle.Fill, .AutoSize = True,
            .AutoSizeMode = AutoSizeMode.GrowAndShrink, .BackColor = SystemColors.Window,
            .Margin = New Padding(4, If(small, 0, 4), 4, 4), .Padding = If(small, New Padding(12, 5, 12, 5), New Padding(12, 8, 12, 8))}
        tile.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
        Dim captionLabel As New Label() With {
            .Text = caption, .AutoSize = True, .ForeColor = SystemColors.GrayText,
            .UseMnemonic = False, .Margin = New Padding(0, 0, 0, 2)}
        value.AutoSize = True
        value.UseMnemonic = False
        value.Margin = New Padding(0)
        value.Font = New Font(SystemFonts.MessageBoxFont.FontFamily, SystemFonts.MessageBoxFont.SizeInPoints + If(small, 2.0F, 8.0F), FontStyle.Bold)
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
            LoadOffice()
            _loaded = LoadJobs(fromDate, toDate)
            _names = LoadNames()
        Catch ex As Exception
            Ui.Warn(Me, "The print log could not be read: " & ex.Message)
            Return
        End Try
        ShowOfficeStatus()
        ApplySearch()
        RefreshMonths()
    End Sub

    ' ------------------------------------------------- everyone in the office

    ''' <summary>True when the window is showing everyone's printing, not only this person's.</summary>
    Private ReadOnly Property Everyone As Boolean
        Get
            Return _office IsNot Nothing AndAlso _office.IsOn() AndAlso _cboScope.SelectedIndex = 1
        End Get
    End Property

    ''' <summary>Switches to everyone's printing, when this PC takes part in office billing.</summary>
    Public Sub ShowEveryone()
        If _office Is Nothing OrElse Not _office.IsOn() Then Return
        ShowOfficeControls()
        _cboScope.SelectedIndex = 1
    End Sub

    ''' <summary>Called by the program when billing has been received from others, or this PC joined or left the office's billing.</summary>
    Public Sub OfficeChanged()
        ShowOfficeControls()
        If Everyone OrElse _cboScope.SelectedIndex = 1 Then Reload()
    End Sub

    ''' <summary>The "whose printing" choice is only offered on a PC that takes part in office billing.</summary>
    Private Sub ShowOfficeControls()
        Dim isOn As Boolean = _office IsNot Nothing AndAlso _office.IsOn()
        If _officeRow IsNot Nothing Then _officeRow.Visible = isOn
        _lblShow.Visible = isOn
        _cboScope.Visible = isOn
        If Not isOn AndAlso _cboScope.SelectedIndex <> 0 Then
            _updating = True
            _cboScope.SelectedIndex = 0
            _updating = False
        End If
        _btnOfficeRefresh.Visible = Everyone
        _lblOffice.Visible = Everyone
        Text = If(Everyone, "Print Log (everyone in the office) - ", "Print Log - ") & Ui.Title
    End Sub

    Private Sub LoadOffice()
        _officeData = If(Everyone, _office.Load(), Nothing)
    End Sub

    ''' <summary>This person's jobs in the dates given and, when everyone is shown, the others' too; newest first.</summary>
    Private Function LoadJobs(fromDate As Date?, toDate As Date?) As List(Of JobRecord)
        Dim rows As List(Of JobRecord) = _store.GetJobs(fromDate, toDate, "")
        If _officeData Is Nothing Then Return rows
        For Each r In _officeData.Records
            If fromDate.HasValue AndAlso r.PrintedAt < fromDate.Value.Date Then Continue For
            If toDate.HasValue AndAlso r.PrintedAt >= toDate.Value.Date.AddDays(1) Then Continue For
            rows.Add(r)
        Next
        Return rows.OrderByDescending(Function(r) r.PrintedAt).ToList()
    End Function

    ''' <summary>Client names: this person's own, and for billing numbers they have not named, the names others entered.</summary>
    Private Function LoadNames() As Dictionary(Of String, String)
        Dim names As Dictionary(Of String, String) = _store.GetClientNames()
        If _officeData Is Nothing Then Return names
        For Each pair In _officeData.Names
            If Not names.ContainsKey(pair.Key) Then names(pair.Key) = pair.Value
        Next
        Return names
    End Function

    Private Function LoadMonths() As List(Of Date)
        Dim months As List(Of Date) = _store.GetMonths()
        If _officeData Is Nothing Then Return months
        For Each r In _officeData.Records
            Dim first As New Date(r.PrintedAt.Year, r.PrintedAt.Month, 1)
            If Not months.Contains(first) Then months.Add(first)
        Next
        Return months
    End Function

    ''' <summary>Under the filters: how many people are included, how fresh that is, and who has not been heard from lately.</summary>
    Private Sub ShowOfficeStatus()
        If Not Everyone OrElse _officeData Is Nothing Then Return
        Dim people As List(Of OfficePerson) = _officeData.People
        Dim text As String = "Your printing and " & If(people.Count = 0, "nobody else's yet", If(people.Count = 1, "1 other person's", people.Count.ToString() & " other people's")) & ". " & _office.Status()
        Dim quiet As List(Of String) = people.Where(Function(p) p.LastSent <> DateTime.MinValue AndAlso (DateTime.Now - p.LastSent).TotalDays >= 3).
            Select(Function(p) p.User & " (" & p.Computer & ", " & PrintHealth.Ago(p.LastSent, DateTime.Now) & ")").ToList()
        If quiet.Count > 0 Then text &= " Nothing new lately from: " & String.Join("; ", quiet.Take(6)) & If(quiet.Count > 6, "; and others", "") & "."
        text &= " Other people's jobs can be looked at here but only changed on their own PC."
        _lblOffice.Text = text
    End Sub

    ''' <summary>
    ''' Applies the search box and rebuilds the client list. When what was typed points at one client
    ''' (its billing number, its name, or the only one left), that client is selected so its figures show.
    ''' </summary>
    Private Sub ApplySearch()
        _matching = Store.Search(_loaded, _txtSearch.Text, _names)
        Dim sums As List(Of BillingSummary) = Store.Summarize(_matching, _names)

        ' Only when the text has changed, so a click on another client is not undone by the next refresh.
        Dim typed As String = _txtSearch.Text.Trim()
        If Not String.Equals(typed, _lastSearchText, StringComparison.CurrentCultureIgnoreCase) Then
            _lastSearchText = typed
            Dim match As String = Store.MatchBilling(sums, typed)
            If match IsNot Nothing Then
                _selectedBilling = match
                _autoSelected = True
            ElseIf _autoSelected Then
                _selectedBilling = Nothing
                _autoSelected = False
            End If
        End If

        _updating = True
        Try
            _gridClients.Rows.Clear()
            Dim allIndex As Integer = _gridClients.Rows.Add(
                "All (" & sums.Count.ToString("N0") & ")", "", _matching.Count,
                sums.Sum(Function(x) x.BwPages), sums.Sum(Function(x) x.ColorPages), sums.Sum(Function(x) x.Amount))
            _gridClients.Rows(allIndex).Tag = Nothing
            _gridClients.Rows(allIndex).DefaultCellStyle.Font = New Font(_gridClients.Font, FontStyle.Bold)

            Dim selectIndex As Integer = allIndex
            For Each s In sums
                Dim index As Integer = _gridClients.Rows.Add(s.BillingNumber, s.ClientName, s.Jobs, s.BwPages, s.ColorPages, s.Amount)
                _gridClients.Rows(index).Tag = s.BillingNumber
                If _selectedBilling IsNot Nothing AndAlso String.Equals(s.BillingNumber, _selectedBilling, StringComparison.CurrentCultureIgnoreCase) Then selectIndex = index
            Next
            If selectIndex = allIndex Then
                _selectedBilling = Nothing
                _autoSelected = False
            End If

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
        _autoSelected = False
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

        If _selectedBilling Is Nothing Then
            _lblJobsHeader.Text = "Jobs - all clients"
        Else
            Dim name As String = Store.ClientNameOf(_names, _selectedBilling)
            _lblJobsHeader.Text = "Jobs - " & If(name.Length > 0, name & " (billing number " & _selectedBilling & ")", "billing number " & _selectedBilling & " (no client name yet)")
        End If
        ShowFigures()
    End Sub

    ''' <summary>
    ''' Fills the tiles and the line at the bottom: for the jobs listed on the first two tabs,
    ''' or for the whole month while the Monthly report tab is in front.
    ''' </summary>
    Private Sub ShowFigures()
        Dim onReport As Boolean = _tabs.SelectedIndex = ReportTabIndex AndAlso _report IsNot Nothing
        Dim metrics As ClientMetrics = Store.Metrics(If(onReport, _reportRows, _shown))
        _tileJobs.Text = metrics.Jobs.ToString("N0")
        _tileBw.Text = metrics.BwPages.ToString("N0")
        _tileColor.Text = metrics.ColorPages.ToString("N0")
        _tileAmount.Text = Ui.Money(metrics.Amount)
        _tileAvgPages.Text = If(metrics.Jobs = 0, "-", metrics.AveragePagesPerJob.ToString("N1"))
        _tileAvgAmount.Text = If(metrics.Jobs = 0, "-", Ui.Money(metrics.AverageAmountPerJob))
        _tileColorShare.Text = If(metrics.Pages = 0, "-", metrics.ColorShare.ToString("P0"))
        If Not metrics.FirstJob.HasValue Then
            _tileDates.Text = "-"
        ElseIf metrics.FirstJob.Value.Date = metrics.LastJob.Value.Date Then
            _tileDates.Text = metrics.FirstJob.Value.ToString("d")
        Else
            _tileDates.Text = metrics.FirstJob.Value.ToString("d") & " - " & metrics.LastJob.Value.ToString("d")
        End If

        _lblScope.Text = If(onReport, "Showing: monthly report for " & _report.Month.ToString("MMMM yyyy") & ", all clients", ScopeText())
        UpdateButtons()
    End Sub

    ''' <summary>Plain-words description of what is on screen, also used in the export.</summary>
    Private Function ScopeText() As String
        Dim parts As New List(Of String)()
        If _selectedBilling Is Nothing Then
            parts.Add("All clients")
        Else
            Dim name As String = Store.ClientNameOf(_names, _selectedBilling)
            parts.Add("Billing number " & _selectedBilling & If(name.Length > 0, " (" & name & ")", ""))
        End If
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

    ''' <summary>The job Edit and Delete work on: the one selected in the job list of the tab that is in front.</summary>
    Private Function SelectedRecord() As JobRecord
        Dim grid As DataGridView = If(_tabs.SelectedIndex = ReportTabIndex, _gridReportJobs, _gridJobs)
        If grid.SelectedRows.Count = 0 Then Return Nothing
        Return TryCast(grid.SelectedRows(0).Tag, JobRecord)
    End Function

    Private Sub UpdateButtons()
        ' Edit and Delete work on the job selected in the list that is in front (the Monthly report has its own, under the report).
        ' A job with no record number came from another person's PC: it can be looked at here, not changed.
        Dim hasJob As Boolean = SelectedRecord() IsNot Nothing AndAlso SelectedRecord().Id <> 0
        _btnEdit.Enabled = hasJob
        _btnDelete.Enabled = hasJob
        _btnClientName.Enabled = _selectedBilling IsNot Nothing
    End Sub

    ''' <summary>Asks for the client name that goes with the selected billing number.</summary>
    Private Sub EditClientName()
        If _selectedBilling Is Nothing Then Return
        Dim number As String = _selectedBilling
        Dim typed As String = Ui.AskText(Me, "Client name",
            "Client name for billing number " & number & ":",
            "The name appears in this window, in the billing prompt and in the reports, and can be typed in the search box. Leave it empty to remove the name.",
            Store.ClientNameOf(_names, number), 100)
        If typed Is Nothing Then Return
        Try
            _store.SetClientName(number, typed)
        Catch ex As Exception
            Ui.Warn(Me, "The client name could not be saved: " & ex.Message)
        End Try
        Reload()
    End Sub

    ' ------------------------------------------------------- monthly report

    ''' <summary>Opens the Monthly report tab.</summary>
    Public Sub ShowMonthlyReport()
        _tabs.SelectedIndex = ReportTabIndex
    End Sub

    ''' <summary>
    ''' Fills the month list with every month that has jobs (plus this month), keeping the month on screen.
    ''' The first time, it opens on the newest month that has jobs.
    ''' </summary>
    Private Sub RefreshMonths()
        Dim months As List(Of Date)
        Try
            months = LoadMonths()
        Catch
            months = New List(Of Date)()
        End Try
        Dim wanted As Date = If(months.Count > 0, months(0), MonthStart(0))
        Dim current As MonthItem = TryCast(_cboMonth.SelectedItem, MonthItem)
        If current IsNot Nothing Then wanted = current.Month
        If Not months.Contains(MonthStart(0)) Then months.Add(MonthStart(0))
        If Not months.Contains(wanted) Then months.Add(wanted)
        months.Sort()
        months.Reverse()

        _updating = True
        Try
            _cboMonth.Items.Clear()
            For Each entry In months
                _cboMonth.Items.Add(New MonthItem(entry))
            Next
            _cboMonth.SelectedIndex = months.IndexOf(wanted)
        Finally
            _updating = False
        End Try
        ShowReport()
    End Sub

    ''' <summary>Shows every client printed for in the chosen month, with a Total line at the end.</summary>
    Private Sub ShowReport()
        Dim item As MonthItem = TryCast(_cboMonth.SelectedItem, MonthItem)
        If item Is Nothing Then Return
        Try
            _reportRows = LoadJobs(item.Month, item.Month.AddMonths(1).AddDays(-1))
        Catch ex As Exception
            Ui.Warn(Me, "The print log could not be read: " & ex.Message)
            Return
        End Try
        _report = Store.BuildMonthReport(_reportRows, _names, item.Month)

        Dim total As BillingSummary = _report.Total
        _fillingReport = True
        Try
            _gridReport.Rows.Clear()
            For Each line In _report.Lines
                Dim index As Integer = _gridReport.Rows.Add(line.ClientName, line.BillingNumber, line.Jobs, line.BwPages, line.ColorPages, line.BwAmount, line.ColorAmount, line.Amount)
                _gridReport.Rows(index).Tag = line.BillingNumber
            Next
            If _report.Lines.Count > 0 Then
                Dim totalIndex As Integer = _gridReport.Rows.Add("Total", "", total.Jobs, total.BwPages, total.ColorPages, total.BwAmount, total.ColorAmount, total.Amount)
                _gridReport.Rows(totalIndex).DefaultCellStyle.Font = New Font(_gridReport.Font, FontStyle.Bold)
                _gridReport.Rows(totalIndex).DefaultCellStyle.BackColor = SystemColors.Control
            End If
            ' Left to itself the list highlights its first line the moment it first comes on screen, which would
            ' count as a click on that client. Giving it a place to start from, with nothing highlighted, stops that.
            If _gridReport.Rows.Count > 0 Then
                Try
                    _gridReport.CurrentCell = _gridReport.Rows(0).Cells(0)
                Catch ex As Exception
                    ' Then it is put right when the tab comes to the front (see the tabs' handler).
                End Try
            End If
            _gridReport.ClearSelection()
            ' The client whose jobs were being looked at stays chosen (after an edit, for one), as long as it still has jobs this month.
            If _reportBilling IsNot Nothing Then
                Dim again As DataGridViewRow = _gridReport.Rows.Cast(Of DataGridViewRow)().FirstOrDefault(Function(row) TryCast(row.Tag, String) = _reportBilling)
                If again Is Nothing Then _reportBilling = Nothing Else again.Selected = True
            End If
        Finally
            _fillingReport = False
        End Try
        ShowReportJobs()

        If _report.Lines.Count = 0 Then
            _lblReport.Text = "No jobs were printed in " & item.ToString() & "."
        Else
            _lblReport.Text = item.ToString() & ":  " &
                _report.Lines.Count.ToString("N0") & If(_report.Lines.Count = 1, " client,  ", " clients,  ") &
                total.Jobs.ToString("N0") & If(total.Jobs = 1, " job,  ", " jobs,  ") &
                total.Pages.ToString("N0") & If(total.Pages = 1, " page,  ", " pages,  ") &
                Ui.Money(total.Amount) & " to bill"
        End If
        _btnReportExport.Enabled = _report.Lines.Count > 0
        If _tabs.SelectedIndex = ReportTabIndex Then ShowFigures()
    End Sub

    ''' <summary>
    ''' Lists, under the report, the jobs it is made of: the chosen client's, or the whole month's, newest first.
    ''' One job is always highlighted, and that is the one Edit and Delete work on (as on the first tab): the job
    ''' that was highlighted before when it is still there, otherwise the newest. Which one it is is decided here,
    ''' not left to the list, which would otherwise pick a row of its own accord at moments of its own choosing.
    ''' </summary>
    Private Sub ShowReportJobs(Optional fromTheTop As Boolean = False)
        Dim item As MonthItem = TryCast(_cboMonth.SelectedItem, MonthItem)
        Dim rows As List(Of JobRecord) = If(_reportRows, New List(Of JobRecord)())
        If _reportBilling IsNot Nothing Then rows = rows.Where(Function(r) String.Equals(r.BillingNumber, _reportBilling, StringComparison.OrdinalIgnoreCase)).ToList()
        rows = rows.OrderByDescending(Function(r) r.PrintedAt).ToList()

        ' fromTheTop: start with the newest job highlighted, whatever was highlighted before.
        Dim before As JobRecord = If(fromTheTop OrElse _gridReportJobs.SelectedRows.Count = 0, Nothing, TryCast(_gridReportJobs.SelectedRows(0).Tag, JobRecord))
        _gridReportJobs.Rows.Clear()
        For Each r In rows
            Dim index As Integer = _gridReportJobs.Rows.Add(r.PrintedAt, r.BillingNumber, r.Document, r.Pages, r.ColorText, r.PricePerPage, r.Total, r.UserName)
            _gridReportJobs.Rows(index).Tag = r
        Next
        _gridReportJobs.ClearSelection()
        Dim pick As DataGridViewRow = Nothing
        If before IsNot Nothing AndAlso before.Id <> 0 Then
            pick = _gridReportJobs.Rows.Cast(Of DataGridViewRow)().FirstOrDefault(Function(row) DirectCast(row.Tag, JobRecord).Id = before.Id)
        End If
        If pick Is Nothing AndAlso _gridReportJobs.Rows.Count > 0 Then pick = _gridReportJobs.Rows(0)
        If pick IsNot Nothing Then
            pick.Selected = True
            Try
                ' Also where the arrow keys start from.
                _gridReportJobs.CurrentCell = pick.Cells(0)
            Catch ex As Exception
                ' The highlight above is what counts.
            End Try
        End If

        Dim monthText As String = If(item Is Nothing, "this month", item.ToString())
        If rows.Count = 0 Then
            _lblReportJobs.Text = "No jobs in " & monthText
        ElseIf _reportBilling Is Nothing Then
            _lblReportJobs.Text = "Jobs in " & monthText & " - all clients (click a client above for only its jobs; click a job, then Edit or Delete)"
        Else
            Dim name As String = ""
            If _names IsNot Nothing Then _names.TryGetValue(_reportBilling, name)
            _lblReportJobs.Text = "Jobs in " & monthText & " - " & _reportBilling & If(String.IsNullOrEmpty(name), "", "  " & name) & " (click a job, then Edit or Delete)"
        End If
        UpdateButtons()
    End Sub

    ''' <summary>
    ''' Gives the report just the room its lines need (at most a little over half of the tab) and the jobs under it
    ''' the rest. Left alone once the person has dragged the divider themselves.
    ''' </summary>
    Private Sub FitReportSplit()
        If _reportSplitMoved OrElse _tabs.SelectedIndex <> ReportTabIndex OrElse _splitReport.Height < 160 Then Return
        Dim needed As Integer = _gridReport.ColumnHeadersHeight + 34
        For Each row As DataGridViewRow In _gridReport.Rows
            needed += row.Height
        Next
        Try
            _splitReport.SplitterDistance = Math.Max(70, Math.Min(needed, CInt(_splitReport.Height * 0.55)))
        Catch ex As Exception
            ' Too small to split just now: Windows' own position is kept.
        End Try
    End Sub

    Private _reportSplitMoved As Boolean

    ''' <summary>Double-click on a report line: show that client's jobs for the month on the first tab.</summary>
    Private Sub OpenReportLine(rowIndex As Integer)
        Dim number As String = TryCast(_gridReport.Rows(rowIndex).Tag, String)
        If number Is Nothing OrElse _report Is Nothing Then Return
        _searchTimer.Stop()
        _updating = True
        Try
            _txtSearch.Text = ""
        Finally
            _updating = False
        End Try
        _searchTimer.Stop()
        _lastSearchText = ""
        _selectedBilling = number
        _autoSelected = False
        _tabs.SelectedIndex = 0
        SetRange(_report.Month, _report.Month.AddMonths(1).AddDays(-1))
    End Sub

    ''' <summary>Writes the month-end report on screen to an Excel file.</summary>
    Private Sub ExportReport()
        If _report Is Nothing OrElse _report.Lines.Count = 0 Then Return
        Dim month As Date = _report.Month
        Dim rows As List(Of JobRecord) = _reportRows
        Using dialog As New SaveFileDialog()
            dialog.Filter = "Excel workbook (*.xlsx)|*.xlsx"
            dialog.FileName = "PrintBill monthly report " & month.ToString("yyyy-MM") & ".xlsx"
            dialog.OverwritePrompt = True
            If dialog.ShowDialog(Me) <> DialogResult.OK Then Return
            WriteWorkbook(dialog.FileName, JobExport.BuildMonthlyReport(rows, _names, month, DateTime.Now),
                          "Saved the report for " & month.ToString("MMMM yyyy") & " (" & _report.Lines.Count.ToString("N0") &
                          If(_report.Lines.Count = 1, " client) to", " clients) to"))
        End Using
    End Sub

    ''' <summary>Writes an Excel file and offers to open it. done is the first line of the question, ending in "to".</summary>
    Private Sub WriteWorkbook(fileName As String, sheets As List(Of XlsxSheet), done As String)
        Try
            XlsxWriter.Write(fileName, sheets)
        Catch ex As Exception
            Ui.Warn(Me, "The file could not be written (is it open in Excel?): " & ex.Message)
            Return
        End Try
        If Ui.Confirm(Me, done & Environment.NewLine & fileName & Environment.NewLine & Environment.NewLine & "Open it now?") Then
            Try
                Process.Start(fileName)
            Catch ex As Exception
                Ui.Warn(Me, "The file was saved but could not be opened: " & ex.Message)
            End Try
        End If
    End Sub

    Private Sub EditSelected()
        Dim r As JobRecord = SelectedRecord()
        If r Is Nothing OrElse r.Id = 0 Then Return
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
        If r Is Nothing OrElse r.Id = 0 Then Return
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

    ''' <summary>
    ''' Opens the export options (starting from what is on screen), then writes the Excel file.
    ''' </summary>
    Private Sub Export()
        Dim allRows As List(Of JobRecord)
        Try
            allRows = LoadJobs(Nothing, Nothing)
        Catch ex As Exception
            Ui.Warn(Me, "The print log could not be read: " & ex.Message)
            Return
        End Try
        If allRows.Count = 0 Then
            Ui.Info(Me, "There are no jobs in the print log yet, so there is nothing to export.")
            Return
        End If

        Dim initial As New ExportOptions()
        If _dtFrom.Checked Then initial.FromDate = _dtFrom.Value.Date
        If _dtTo.Checked Then initial.ToDate = _dtTo.Value.Date
        If _selectedBilling IsNot Nothing Then initial.BillingNumbers.Add(_selectedBilling)
        initial.SearchText = _txtSearch.Text.Trim()

        Dim options As ExportOptions
        Dim rows As List(Of JobRecord)
        Using f As New ExportForm(allRows, initial, _names)
            If f.ShowDialog(Me) <> DialogResult.OK Then Return
            options = f.Result
            rows = f.ResultRows
        End Using

        Using dialog As New SaveFileDialog()
            dialog.Filter = "Excel workbook (*.xlsx)|*.xlsx"
            Dim namePart As String = If(options.BillingNumbers.Count = 1, " " & SafeFileText(options.BillingNumbers(0)), "")
            dialog.FileName = "PrintBill" & namePart & " " & Date.Today.ToString("yyyy-MM-dd") & ".xlsx"
            dialog.OverwritePrompt = True
            If dialog.ShowDialog(Me) <> DialogResult.OK Then Return
            WriteWorkbook(dialog.FileName, JobExport.BuildSheets(rows, options, DateTime.Now, _names),
                          "Exported " & rows.Count.ToString("N0") & If(rows.Count = 1, " job to", " jobs to"))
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
