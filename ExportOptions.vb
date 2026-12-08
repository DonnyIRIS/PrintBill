Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq

Public Enum ExportTypeFilter
    All = 0
    BwOnly = 1
    ColorOnly = 2
End Enum

Public Enum ExportSortField
    None = 0
    PrintedAt = 1
    BillingNumber = 2
    Document = 3
    Pages = 4
    PrintType = 5
    PricePerPage = 6
    Total = 7
    UserName = 8
End Enum

''' <summary>The choices made in the Export window: which jobs, and in what order.</summary>
Public Class ExportOptions
    ''' <summary>First day to include (whole day). Nothing = no start limit.</summary>
    Public Property FromDate As Date?
    ''' <summary>Last day to include (whole day). Nothing = no end limit.</summary>
    Public Property ToDate As Date?
    ''' <summary>Billing numbers to include. Empty = all of them.</summary>
    Public Property BillingNumbers As New List(Of String)()
    Public Property TypeFilter As ExportTypeFilter = ExportTypeFilter.All
    ''' <summary>User to include. Blank = all users.</summary>
    Public Property UserName As String = ""
    ''' <summary>Words that must appear in the billing number, document or user. Blank = no text filter.</summary>
    Public Property SearchText As String = ""

    Public Property SortBy As ExportSortField = ExportSortField.BillingNumber
    Public Property SortDescending As Boolean = False
    Public Property ThenBy As ExportSortField = ExportSortField.PrintedAt
    Public Property ThenDescending As Boolean = False

    Public Property IncludeBillingTotals As Boolean = True
    Public Property IncludeMonthTotals As Boolean = True
    ''' <summary>Put a Summary sheet with key numbers and charts at the front.</summary>
    Public Property IncludeSummary As Boolean = True
End Class

''' <summary>Filters, sorts and lays out jobs for the Excel export.</summary>
Public NotInheritable Class JobExport

    Private Sub New()
    End Sub

    Public Shared Function FieldName(field As ExportSortField) As String
        Select Case field
            Case ExportSortField.PrintedAt : Return "Date"
            Case ExportSortField.BillingNumber : Return "Billing number"
            Case ExportSortField.Document : Return "Document"
            Case ExportSortField.Pages : Return "Pages"
            Case ExportSortField.PrintType : Return "Type (B&W / Color)"
            Case ExportSortField.PricePerPage : Return "Price per page"
            Case ExportSortField.Total : Return "Total"
            Case ExportSortField.UserName : Return "User"
            Case Else : Return "(nothing)"
        End Select
    End Function

    ''' <summary>The jobs that pass the filters, in the chosen order.</summary>
    Public Shared Function Apply(rows As IEnumerable(Of JobRecord), o As ExportOptions) As List(Of JobRecord)
        Dim wanted As New HashSet(Of String)(StringComparer.CurrentCultureIgnoreCase)
        For Each b In o.BillingNumbers
            If b IsNot Nothing Then wanted.Add(b.Trim())
        Next
        Dim user As String = If(o.UserName, "").Trim()

        Dim kept As New List(Of JobRecord)()
        For Each r In rows
            If o.FromDate.HasValue AndAlso r.PrintedAt < o.FromDate.Value.Date Then Continue For
            If o.ToDate.HasValue AndAlso r.PrintedAt >= o.ToDate.Value.Date.AddDays(1) Then Continue For
            If wanted.Count > 0 AndAlso Not wanted.Contains(r.BillingNumber) Then Continue For
            If o.TypeFilter = ExportTypeFilter.BwOnly AndAlso r.IsColor Then Continue For
            If o.TypeFilter = ExportTypeFilter.ColorOnly AndAlso Not r.IsColor Then Continue For
            If user.Length > 0 AndAlso Not String.Equals(r.UserName, user, StringComparison.CurrentCultureIgnoreCase) Then Continue For
            kept.Add(r)
        Next
        kept = Store.Search(kept, o.SearchText)

        kept.Sort(Function(a, b)
                      Dim c As Integer = Compare(a, b, o.SortBy)
                      If o.SortDescending Then c = -c
                      If c <> 0 Then Return c
                      c = Compare(a, b, o.ThenBy)
                      If o.ThenDescending Then c = -c
                      If c <> 0 Then Return c
                      ' Always finish in a fixed order so the same export comes out the same every time.
                      c = a.PrintedAt.CompareTo(b.PrintedAt)
                      If c <> 0 Then Return c
                      Return a.Id.CompareTo(b.Id)
                  End Function)
        Return kept
    End Function

    Private Shared Function Compare(a As JobRecord, b As JobRecord, field As ExportSortField) As Integer
        Select Case field
            Case ExportSortField.PrintedAt : Return a.PrintedAt.CompareTo(b.PrintedAt)
            Case ExportSortField.BillingNumber : Return NaturalCompare(a.BillingNumber, b.BillingNumber)
            Case ExportSortField.Document : Return NaturalCompare(a.Document, b.Document)
            Case ExportSortField.Pages : Return a.Pages.CompareTo(b.Pages)
            Case ExportSortField.PrintType : Return a.IsColor.CompareTo(b.IsColor)
            Case ExportSortField.PricePerPage : Return a.PricePerPage.CompareTo(b.PricePerPage)
            Case ExportSortField.Total : Return a.Total.CompareTo(b.Total)
            Case ExportSortField.UserName : Return String.Compare(a.UserName, b.UserName, StringComparison.CurrentCultureIgnoreCase)
            Case Else : Return 0
        End Select
    End Function

    ''' <summary>
    ''' Compares text the way people expect numbers in it to sort: "200" before "1001", "A9" before "A10".
    ''' Letters compare without regard to case.
    ''' </summary>
    Public Shared Function NaturalCompare(x As String, y As String) As Integer
        x = If(x, "")
        y = If(y, "")
        Dim i As Integer = 0
        Dim j As Integer = 0
        Do While i < x.Length AndAlso j < y.Length
            If Char.IsDigit(x(i)) AndAlso Char.IsDigit(y(j)) Then
                Dim si As Integer = i
                Do While i < x.Length AndAlso Char.IsDigit(x(i))
                    i += 1
                Loop
                Dim sj As Integer = j
                Do While j < y.Length AndAlso Char.IsDigit(y(j))
                    j += 1
                Loop
                Dim nx As String = x.Substring(si, i - si).TrimStart("0"c)
                Dim ny As String = y.Substring(sj, j - sj).TrimStart("0"c)
                If nx.Length <> ny.Length Then Return nx.Length.CompareTo(ny.Length)
                Dim c As Integer = String.CompareOrdinal(nx, ny)
                If c <> 0 Then Return c
            Else
                Dim c As Integer = String.Compare(x(i).ToString(), y(j).ToString(), StringComparison.CurrentCultureIgnoreCase)
                If c <> 0 Then Return c
                i += 1
                j += 1
            End If
        Loop
        Dim rest As Integer = (x.Length - i).CompareTo(y.Length - j)
        If rest <> 0 Then Return rest
        Return String.Compare(x, y, StringComparison.CurrentCultureIgnoreCase)
    End Function

    ''' <summary>Plain-words list of the choices, for the "Export details" sheet.</summary>
    Public Shared Function Describe(o As ExportOptions) As List(Of KeyValuePair(Of String, String))
        Dim d As New List(Of KeyValuePair(Of String, String))()
        Dim period As String
        If o.FromDate.HasValue AndAlso o.ToDate.HasValue Then
            period = o.FromDate.Value.ToString("d") & " to " & o.ToDate.Value.ToString("d")
        ElseIf o.FromDate.HasValue Then
            period = "from " & o.FromDate.Value.ToString("d")
        ElseIf o.ToDate.HasValue Then
            period = "up to " & o.ToDate.Value.ToString("d")
        Else
            period = "All dates"
        End If
        d.Add(New KeyValuePair(Of String, String)("Dates", period))
        d.Add(New KeyValuePair(Of String, String)("Billing numbers", If(o.BillingNumbers.Count = 0, "All", String.Join(", ", o.BillingNumbers))))
        Dim typeText As String = "Black & White and Color"
        If o.TypeFilter = ExportTypeFilter.BwOnly Then typeText = "Black & White only"
        If o.TypeFilter = ExportTypeFilter.ColorOnly Then typeText = "Color only"
        d.Add(New KeyValuePair(Of String, String)("Printed in", typeText))
        d.Add(New KeyValuePair(Of String, String)("User", If(String.IsNullOrWhiteSpace(o.UserName), "All", o.UserName.Trim())))
        d.Add(New KeyValuePair(Of String, String)("Text contains", If(String.IsNullOrWhiteSpace(o.SearchText), "(no text filter)", o.SearchText.Trim())))
        Dim order As String = If(o.SortBy = ExportSortField.None, "Date", FieldName(o.SortBy)) & If(o.SortDescending, " (descending)", " (ascending)")
        If o.ThenBy <> ExportSortField.None AndAlso o.ThenBy <> o.SortBy Then
            order &= ", then " & FieldName(o.ThenBy) & If(o.ThenDescending, " (descending)", " (ascending)")
        End If
        d.Add(New KeyValuePair(Of String, String)("Sorted by", order))
        Return d
    End Function

    ''' <summary>
    ''' The worksheets for the export: an optional Summary with charts, Jobs (with filter and sort arrows on the header row),
    ''' optional totals by billing number and by month, and a sheet recording the choices made.
    ''' rows must already be filtered and sorted (see Apply).
    ''' </summary>
    Public Shared Function BuildSheets(rows As IList(Of JobRecord), o As ExportOptions, exportedAt As DateTime) As List(Of XlsxSheet)
        Dim sheets As New List(Of XlsxSheet)()

        Dim jobs As New XlsxSheet() With {
            .Name = "Jobs",
            .AutoFilter = True,
            .Headers = New String() {"Date", "Billing number", "Document", "Pages", "Type", "Price per page", "Total", "User", "Computer", "Printer"},
            .Formats = New String() {"datetime", "", "", "int", "", "price", "money", "", "", ""},
            .Widths = New Double() {18, 18, 45, 9, 9, 15, 12, 14, 16, 24}}
        For Each r In rows
            jobs.Rows.Add(New Object() {r.PrintedAt, r.BillingNumber, r.Document, r.Pages, r.ColorText, r.PricePerPage, r.Total, r.UserName, r.Computer, r.Printer})
        Next
        sheets.Add(jobs)

        If o.IncludeBillingTotals Then
            Dim byBilling As New XlsxSheet() With {
                .Name = "By billing number",
                .AutoFilter = True,
                .Headers = New String() {"Billing number", "Jobs", "B&W pages", "Color pages", "B&W amount", "Color amount", "Total"},
                .Formats = New String() {"", "int", "int", "int", "money", "money", "money"},
                .Widths = New Double() {22, 8, 12, 12, 14, 14, 14}}
            Dim sums As List(Of BillingSummary) = Store.Summarize(rows)
            sums.Sort(Function(a, b) NaturalCompare(a.BillingNumber, b.BillingNumber))
            For Each s In sums
                byBilling.Rows.Add(New Object() {s.BillingNumber, s.Jobs, s.BwPages, s.ColorPages, s.BwAmount, s.ColorAmount, s.Amount})
            Next
            sheets.Add(byBilling)
        End If

        If o.IncludeMonthTotals Then
            Dim byMonth As New XlsxSheet() With {
                .Name = "By month",
                .Headers = New String() {"Month", "Jobs", "B&W pages", "Color pages", "B&W amount", "Color amount", "Total"},
                .Formats = New String() {"", "int", "int", "int", "money", "money", "money"},
                .Widths = New Double() {18, 8, 12, 12, 14, 14, 14}}
            For Each m In Store.SummarizeByMonth(rows)
                byMonth.Rows.Add(New Object() {m.Month.ToString("MMMM yyyy"), m.Jobs, m.BwPages, m.ColorPages, m.BwAmount, m.ColorAmount, m.Amount})
            Next
            sheets.Add(byMonth)
        End If

        Dim details As New XlsxSheet() With {
            .Name = "Export details",
            .Headers = New String() {"Setting", "Value"},
            .Formats = New String() {"", ""},
            .Widths = New Double() {22, 60}}
        details.Rows.Add(New Object() {"Exported", exportedAt.ToString("g")})
        For Each pair In Describe(o)
            details.Rows.Add(New Object() {pair.Key, pair.Value})
        Next
        Dim bw As Integer = 0
        Dim color As Integer = 0
        Dim amount As Decimal = 0
        For Each r In rows
            If r.IsColor Then color += r.Pages Else bw += r.Pages
            amount += r.Total
        Next
        details.Rows.Add(New Object() {"Jobs", rows.Count})
        details.Rows.Add(New Object() {"B&W pages", bw})
        details.Rows.Add(New Object() {"Color pages", color})
        details.Rows.Add(New Object() {"Total amount", amount.ToString("C2")})
        sheets.Add(details)
        If o.IncludeSummary Then sheets.Insert(0, BuildSummary(rows, o, exportedAt))
        Return sheets
    End Function

    ' ---------------------------------------------------------------- summary

    Private Const Navy As String = "1F3A5F"
    Private Const Gold As String = "C9A227"
    Private Const Gray As String = "8C8C8C"

    Private Shared Function Styled(value As Object, style As String) As XlsxStyled
        Return New XlsxStyled(value, style)
    End Function

    ''' <summary>
    ''' The first sheet of the export: key numbers on the left, four charts on the right, and
    ''' below them the small tables the charts are drawn from.
    ''' rows must already be filtered (see Apply).
    ''' </summary>
    Public Shared Function BuildSummary(rows As IList(Of JobRecord), o As ExportOptions, exportedAt As DateTime) As XlsxSheet
        Dim sheet As New XlsxSheet() With {
            .Name = "Summary", .FreeForm = True, .ShowGridLines = False, .PrintFitToWidth = True,
            .Widths = New Double() {30, 20, 12, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13}}
        Dim r As List(Of Object()) = sheet.Rows

        ' ---- totals
        Dim bwPages As Integer = 0
        Dim colorPages As Integer = 0
        Dim bwAmount As Decimal = 0
        Dim colorAmount As Decimal = 0
        Dim firstJob As DateTime = DateTime.MaxValue
        Dim lastJob As DateTime = DateTime.MinValue
        For Each job In rows
            If job.IsColor Then
                colorPages += job.Pages
                colorAmount += job.Total
            Else
                bwPages += job.Pages
                bwAmount += job.Total
            End If
            If job.PrintedAt < firstJob Then firstJob = job.PrintedAt
            If job.PrintedAt > lastJob Then lastJob = job.PrintedAt
        Next
        Dim totalPages As Integer = bwPages + colorPages
        Dim totalAmount As Decimal = bwAmount + colorAmount

        Dim byBilling As List(Of BillingSummary) = Store.Summarize(rows)
        byBilling.Sort(Function(a, b)
                           Dim c As Integer = b.Amount.CompareTo(a.Amount)
                           If c <> 0 Then Return c
                           Return NaturalCompare(a.BillingNumber, b.BillingNumber)
                       End Function)
        Dim byMonth As List(Of MonthSummary) = Store.SummarizeByMonth(rows)
        byMonth.Reverse()   ' oldest first, so the charts read left to right

        ' ---- heading
        Dim described As List(Of KeyValuePair(Of String, String)) = Describe(o)
        Dim parts As New List(Of String)()
        For Each pair In described
            If pair.Key = "Dates" Then parts.Add(pair.Value)
            If pair.Key = "Billing numbers" Then parts.Add(If(pair.Value = "All", "All billing numbers", "Billing numbers: " & pair.Value))
            If pair.Key = "Printed in" AndAlso o.TypeFilter <> ExportTypeFilter.All Then parts.Add(pair.Value)
            If pair.Key = "User" AndAlso pair.Value <> "All" Then parts.Add("User: " & pair.Value)
            If pair.Key = "Text contains" AndAlso Not String.IsNullOrWhiteSpace(o.SearchText) Then parts.Add("Text: " & pair.Value)
        Next
        parts.Add("Exported " & exportedAt.ToString("g"))

        r.Add(New Object() {Styled("PrintBill summary", "title")})                 ' row 1
        r.Add(New Object() {Styled(String.Join("   |   ", parts), "subtitle")})    ' row 2
        r.Add(Nothing)                                                        ' row 3
        r.Add(New Object() {Styled("Key numbers", "section")})                     ' row 4

        ' ---- key numbers (rows 5 onward)
        r.Add(New Object() {"Jobs", Styled(rows.Count, "valueint")})
        r.Add(New Object() {"Pages", Styled(totalPages, "valueint")})
        r.Add(New Object() {"Black & White pages", Styled(bwPages, "valueint")})
        r.Add(New Object() {"Color pages", Styled(colorPages, "valueint")})
        r.Add(New Object() {"Color share of pages", Styled(If(totalPages > 0, CDbl(colorPages) / totalPages, 0.0R), "valuepercent")})
        r.Add(New Object() {"Amount to bill", Styled(totalAmount, "valuemoney")})
        r.Add(New Object() {"Black & White amount", Styled(bwAmount, "valuemoney")})
        r.Add(New Object() {"Color amount", Styled(colorAmount, "valuemoney")})
        r.Add(New Object() {"Average pages per job", Styled(If(rows.Count > 0, Math.Round(CDbl(totalPages) / rows.Count, 1), 0.0R), "valuedecimal")})
        r.Add(New Object() {"Average amount per job", Styled(If(rows.Count > 0, Math.Round(totalAmount / rows.Count, 2), 0D), "valuemoney")})
        r.Add(New Object() {"Billing numbers", Styled(byBilling.Count, "valueint")})
        r.Add(New Object() {"Top billing number", Styled(If(byBilling.Count > 0, byBilling(0).BillingNumber & "  (" & byBilling(0).Amount.ToString("C2") & ")", "-"), "value")})
        Dim busiest As MonthSummary = Nothing
        For Each m In byMonth
            If busiest Is Nothing OrElse m.Jobs > busiest.Jobs Then busiest = m
        Next
        r.Add(New Object() {"Busiest month", Styled(If(busiest IsNot Nothing, busiest.Month.ToString("MMMM yyyy") & "  (" & busiest.Jobs.ToString("N0") & If(busiest.Jobs = 1, " job)", " jobs)"), "-"), "value")})
        r.Add(New Object() {"First job", Styled(If(rows.Count > 0, firstJob.ToString("d"), "-"), "value")})
        r.Add(New Object() {"Last job", Styled(If(rows.Count > 0, lastJob.ToString("d"), "-"), "value")})

        ' ---- leave room for the charts, which sit to the right of the key numbers (rows 4 to 39)
        Do While r.Count < 40
            r.Add(Nothing)
        Loop

        r.Add(New Object() {Styled("Numbers behind the charts", "section")})       ' row 41
        r.Add(Nothing)

        ' ---- table 1: billing numbers by amount (top 10, the rest rolled up)
        Const TopCount As Integer = 10
        r.Add(New Object() {Styled("Billing number", "header"), Styled("Amount", "header"), Styled("Jobs", "header"), Styled("B&W pages", "header"), Styled("Color pages", "header")})
        Dim billingFirst As Integer = r.Count + 1
        Dim shown As Integer = Math.Min(TopCount, byBilling.Count)
        For i As Integer = 0 To shown - 1
            Dim b As BillingSummary = byBilling(i)
            r.Add(New Object() {b.BillingNumber, Styled(b.Amount, "money"), Styled(b.Jobs, "int"), Styled(b.BwPages, "int"), Styled(b.ColorPages, "int")})
        Next
        Dim billingLast As Integer = r.Count
        If byBilling.Count > TopCount Then
            Dim rest As New BillingSummary()
            For i As Integer = TopCount To byBilling.Count - 1
                rest.Jobs += byBilling(i).Jobs
                rest.BwPages += byBilling(i).BwPages
                rest.ColorPages += byBilling(i).ColorPages
                rest.BwAmount += byBilling(i).BwAmount
                rest.ColorAmount += byBilling(i).ColorAmount
            Next
            r.Add(New Object() {"All others (" & (byBilling.Count - TopCount).ToString() & ")", Styled(rest.Amount, "money"), Styled(rest.Jobs, "int"), Styled(rest.BwPages, "int"), Styled(rest.ColorPages, "int")})
        End If
        r.Add(Nothing)

        ' ---- table 2: by month
        r.Add(New Object() {Styled("Month", "header"), Styled("B&W pages", "header"), Styled("Color pages", "header"), Styled("B&W amount", "header"), Styled("Color amount", "header"), Styled("Total", "header")})
        Dim monthFirst As Integer = r.Count + 1
        For Each m In byMonth
            r.Add(New Object() {m.Month.ToString("MMM yyyy"), Styled(m.BwPages, "int"), Styled(m.ColorPages, "int"), Styled(m.BwAmount, "money"), Styled(m.ColorAmount, "money"), Styled(m.Amount, "money")})
        Next
        Dim monthLast As Integer = r.Count
        r.Add(Nothing)

        ' ---- table 3: by type
        r.Add(New Object() {Styled("Type", "header"), Styled("Pages", "header"), Styled("Amount", "header")})
        Dim typeFirst As Integer = r.Count + 1
        r.Add(New Object() {"Black & White", Styled(bwPages, "int"), Styled(bwAmount, "money")})
        r.Add(New Object() {"Color", Styled(colorPages, "int"), Styled(colorAmount, "money")})
        Dim typeLast As Integer = r.Count

        ' ---- charts (nothing to draw for an empty export)
        If rows.Count = 0 OrElse shown = 0 OrElse byMonth.Count = 0 Then Return sheet
        Dim money As String = XlsxWriter.MoneyFormat(2)

        Dim amountByBilling As New XlsxChart() With {
            .Kind = "column", .Title = "Amount by billing number" & If(byBilling.Count > TopCount, " (top " & TopCount.ToString() & ")", ""),
            .CategoryColumn = 0, .FirstRow = billingFirst, .LastRow = billingLast, .ValueFormat = money, .ShowValues = True,
            .FromColumn = 3, .FromRow = 3, .ToColumn = 9, .ToRow = 20}
        amountByBilling.Series.Add(New XlsxChartSeries() With {.Name = "Amount", .ValueColumn = 1, .Color = Navy})
        sheet.Charts.Add(amountByBilling)

        Dim pagesByType As New XlsxChart() With {
            .Kind = "doughnut", .Title = "Pages: Black & White vs Color",
            .CategoryColumn = 0, .FirstRow = typeFirst, .LastRow = typeLast, .PointColors = New String() {Gray, Gold},
            .FromColumn = 9, .FromRow = 3, .ToColumn = 14, .ToRow = 20}
        pagesByType.Series.Add(New XlsxChartSeries() With {.Name = "Pages", .ValueColumn = 1})
        sheet.Charts.Add(pagesByType)

        Dim amountByMonth As New XlsxChart() With {
            .Kind = "stacked", .Title = "Amount by month",
            .CategoryColumn = 0, .FirstRow = monthFirst, .LastRow = monthLast, .ValueFormat = money,
            .FromColumn = 3, .FromRow = 21, .ToColumn = 9, .ToRow = 38}
        amountByMonth.Series.Add(New XlsxChartSeries() With {.Name = "Black & White", .ValueColumn = 3, .Color = Gray})
        amountByMonth.Series.Add(New XlsxChartSeries() With {.Name = "Color", .ValueColumn = 4, .Color = Gold})
        sheet.Charts.Add(amountByMonth)

        Dim pagesByMonth As New XlsxChart() With {
            .Kind = "stacked", .Title = "Pages by month",
            .CategoryColumn = 0, .FirstRow = monthFirst, .LastRow = monthLast, .ValueFormat = "#,##0",
            .FromColumn = 9, .FromRow = 21, .ToColumn = 14, .ToRow = 38}
        pagesByMonth.Series.Add(New XlsxChartSeries() With {.Name = "Black & White", .ValueColumn = 1, .Color = Gray})
        pagesByMonth.Series.Add(New XlsxChartSeries() With {.Name = "Color", .ValueColumn = 2, .Color = Gold})
        sheet.Charts.Add(pagesByMonth)

        Return sheet
    End Function
End Class
