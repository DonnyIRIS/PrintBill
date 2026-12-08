Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq

''' <summary>The local database: settings and the log of printed jobs.</summary>
Public NotInheritable Class Store
    Implements IDisposable

    Private Const DateFormat As String = "yyyy-MM-dd HH:mm:ss"
    Private ReadOnly _db As SqliteDb

    Public ReadOnly Property DatabasePath As String

    Public Sub New(dbPath As String)
        DatabasePath = dbPath
        _db = New SqliteDb(dbPath)
        _db.Exec("CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT)")
        _db.Exec("CREATE TABLE IF NOT EXISTS jobs (" &
                 "id INTEGER PRIMARY KEY AUTOINCREMENT, " &
                 "printed_at TEXT NOT NULL, " &
                 "user_name TEXT, computer TEXT, printer TEXT, document TEXT, " &
                 "billing_number TEXT NOT NULL, " &
                 "pages INTEGER NOT NULL, " &
                 "is_color INTEGER NOT NULL, " &
                 "price_per_page REAL NOT NULL, " &
                 "total REAL NOT NULL)")
        _db.Exec("CREATE INDEX IF NOT EXISTS ix_jobs_printed_at ON jobs (printed_at)")
        _db.Exec("CREATE INDEX IF NOT EXISTS ix_jobs_billing ON jobs (billing_number)")
    End Sub

    ' ---------------------------------------------------------------- settings

    Public Function LoadSettings() As AppSettings
        Dim map As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
        For Each row In _db.Query("SELECT key, value FROM settings")
            map(CStr(row("key"))) = If(row("value") Is Nothing, "", CStr(row("value")))
        Next
        Dim s As New AppSettings()
        s.BillingQueueName = GetText(map, "billing_queue", s.BillingQueueName)
        s.ListenPort = GetInt(map, "listen_port", s.ListenPort)
        s.TargetMode = GetText(map, "target_mode", s.TargetMode)
        If s.TargetMode <> AppSettings.ModePrinter Then s.TargetMode = AppSettings.ModeIp
        s.TargetHost = GetText(map, "target_host", s.TargetHost)
        s.TargetPort = GetInt(map, "target_port", s.TargetPort)
        s.TargetPrinter = GetText(map, "target_printer", s.TargetPrinter)
        s.PriceBw = Pricing.ClampPrice(GetDec(map, "price_bw", s.PriceBw))
        s.PriceColor = Pricing.ClampPrice(GetDec(map, "price_color", s.PriceColor))
        s.KeepSample = GetText(map, "keep_sample", "0") = "1"
        Return s
    End Function

    Public Sub SaveSettings(s As AppSettings)
        Put("billing_queue", s.BillingQueueName)
        Put("listen_port", s.ListenPort.ToString(CultureInfo.InvariantCulture))
        Put("target_mode", s.TargetMode)
        Put("target_host", s.TargetHost)
        Put("target_port", s.TargetPort.ToString(CultureInfo.InvariantCulture))
        Put("target_printer", s.TargetPrinter)
        Put("price_bw", Pricing.ClampPrice(s.PriceBw).ToString(CultureInfo.InvariantCulture))
        Put("price_color", Pricing.ClampPrice(s.PriceColor).ToString(CultureInfo.InvariantCulture))
        Put("keep_sample", If(s.KeepSample, "1", "0"))
    End Sub

    Private Sub Put(key As String, value As String)
        _db.Exec("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)", key, If(value, ""))
    End Sub

    Private Shared Function GetText(map As Dictionary(Of String, String), key As String, fallback As String) As String
        Dim v As String = Nothing
        If map.TryGetValue(key, v) Then Return v
        Return fallback
    End Function

    Private Shared Function GetInt(map As Dictionary(Of String, String), key As String, fallback As Integer) As Integer
        Dim v As String = Nothing
        Dim n As Integer
        If map.TryGetValue(key, v) AndAlso Integer.TryParse(v, NumberStyles.Integer, CultureInfo.InvariantCulture, n) Then Return n
        Return fallback
    End Function

    Private Shared Function GetDec(map As Dictionary(Of String, String), key As String, fallback As Decimal) As Decimal
        Dim v As String = Nothing
        Dim n As Decimal
        If map.TryGetValue(key, v) AndAlso Decimal.TryParse(v, NumberStyles.Number, CultureInfo.InvariantCulture, n) Then Return n
        Return fallback
    End Function

    ' -------------------------------------------------------------------- jobs

    ''' <summary>Adds a record and returns its new Id (also set on the record).</summary>
    Public Function AddJob(r As JobRecord) As Long
        _db.Exec("INSERT INTO jobs (printed_at, user_name, computer, printer, document, billing_number, pages, is_color, price_per_page, total) " &
                 "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                 r.PrintedAt.ToString(DateFormat, CultureInfo.InvariantCulture),
                 r.UserName, r.Computer, r.Printer, r.Document, r.BillingNumber.Trim(),
                 r.Pages, r.IsColor, r.PricePerPage, r.Total)
        r.Id = _db.LastInsertRowId
        Return r.Id
    End Function

    ''' <summary>Saves changes to the editable fields of an existing record.</summary>
    Public Sub UpdateJob(r As JobRecord)
        _db.Exec("UPDATE jobs SET billing_number = ?, pages = ?, is_color = ?, price_per_page = ?, total = ? WHERE id = ?",
                 r.BillingNumber.Trim(), r.Pages, r.IsColor, r.PricePerPage, r.Total, r.Id)
    End Sub

    Public Sub DeleteJob(id As Long)
        _db.Exec("DELETE FROM jobs WHERE id = ?", id)
    End Sub

    ''' <summary>
    ''' Jobs newest first. Dates are whole days (inclusive); pass Nothing for no limit.
    ''' billingFilter matches any part of the billing number, ignoring case.
    ''' </summary>
    Public Function GetJobs(fromDate As Date?, toDate As Date?, billingFilter As String) As List(Of JobRecord)
        Dim sql As String = "SELECT * FROM jobs WHERE 1 = 1"
        Dim args As New List(Of Object)()
        If fromDate.HasValue Then
            sql &= " AND printed_at >= ?"
            args.Add(fromDate.Value.Date.ToString(DateFormat, CultureInfo.InvariantCulture))
        End If
        If toDate.HasValue Then
            sql &= " AND printed_at < ?"
            args.Add(toDate.Value.Date.AddDays(1).ToString(DateFormat, CultureInfo.InvariantCulture))
        End If
        sql &= " ORDER BY printed_at DESC, id DESC"

        Dim filter As String = If(billingFilter, "").Trim()
        Dim result As New List(Of JobRecord)()
        For Each row In _db.Query(sql, args.ToArray())
            Dim r As JobRecord = ToRecord(row)
            ' Filter here so matching ignores case for every alphabet, not just A-Z.
            If filter.Length > 0 AndAlso r.BillingNumber.IndexOf(filter, StringComparison.CurrentCultureIgnoreCase) < 0 Then Continue For
            result.Add(r)
        Next
        Return result
    End Function

    ''' <summary>Most recently used billing numbers, newest first, no repeats.</summary>
    Public Function RecentBillingNumbers(max As Integer) As List(Of String)
        Dim result As New List(Of String)()
        For Each row In _db.Query("SELECT billing_number, MAX(id) AS last_id FROM jobs GROUP BY billing_number ORDER BY last_id DESC LIMIT ?", max)
            result.Add(CStr(row("billing_number")))
        Next
        Return result
    End Function

    ''' <summary>Totals per billing number, sorted by billing number.</summary>
    Public Shared Function Summarize(rows As IEnumerable(Of JobRecord)) As List(Of BillingSummary)
        Dim map As New Dictionary(Of String, BillingSummary)(StringComparer.CurrentCultureIgnoreCase)
        For Each r In rows
            Dim s As BillingSummary = Nothing
            If Not map.TryGetValue(r.BillingNumber, s) Then
                s = New BillingSummary() With {.BillingNumber = r.BillingNumber}
                map(r.BillingNumber) = s
            End If
            s.Jobs += 1
            If r.IsColor Then
                s.ColorPages += r.Pages
                s.ColorAmount += r.Total
            Else
                s.BwPages += r.Pages
                s.BwAmount += r.Total
            End If
        Next
        Return map.Values.OrderBy(Function(x) x.BillingNumber, StringComparer.CurrentCultureIgnoreCase).ToList()
    End Function

    ''' <summary>Totals per calendar month, newest month first.</summary>
    Public Shared Function SummarizeByMonth(rows As IEnumerable(Of JobRecord)) As List(Of MonthSummary)
        Dim map As New Dictionary(Of Date, MonthSummary)()
        For Each r In rows
            Dim key As New Date(r.PrintedAt.Year, r.PrintedAt.Month, 1)
            Dim s As MonthSummary = Nothing
            If Not map.TryGetValue(key, s) Then
                s = New MonthSummary() With {.Month = key}
                map(key) = s
            End If
            s.Jobs += 1
            If r.IsColor Then
                s.ColorPages += r.Pages
                s.ColorAmount += r.Total
            Else
                s.BwPages += r.Pages
                s.BwAmount += r.Total
            End If
        Next
        Return map.Values.OrderByDescending(Function(x) x.Month).ToList()
    End Function

    ''' <summary>
    ''' Rows where every word typed appears in the billing number, document or user name (any case).
    ''' Blank text returns everything.
    ''' </summary>
    Public Shared Function Search(rows As IEnumerable(Of JobRecord), text As String) As List(Of JobRecord)
        Dim words() As String = If(text, "").Split(New Char() {" "c, ControlChars.Tab}, StringSplitOptions.RemoveEmptyEntries)
        If words.Length = 0 Then Return rows.ToList()
        Dim result As New List(Of JobRecord)()
        For Each r In rows
            Dim haystack As String = r.BillingNumber & ControlChars.Lf & r.Document & ControlChars.Lf & r.UserName
            Dim all As Boolean = True
            For Each w In words
                If haystack.IndexOf(w, StringComparison.CurrentCultureIgnoreCase) < 0 Then
                    all = False
                    Exit For
                End If
            Next
            If all Then result.Add(r)
        Next
        Return result
    End Function

    Private Shared Function ToRecord(row As Dictionary(Of String, Object)) As JobRecord
        Dim r As New JobRecord()
        r.Id = CLng(row("id"))
        Dim d As DateTime
        If DateTime.TryParseExact(Text(row, "printed_at"), DateFormat, CultureInfo.InvariantCulture, DateTimeStyles.None, d) Then r.PrintedAt = d
        r.UserName = Text(row, "user_name")
        r.Computer = Text(row, "computer")
        r.Printer = Text(row, "printer")
        r.Document = Text(row, "document")
        r.BillingNumber = Text(row, "billing_number")
        r.Pages = CInt(Number(row, "pages"))
        r.IsColor = Number(row, "is_color") <> 0
        r.PricePerPage = Math.Round(CDec(Number(row, "price_per_page")), 4)
        r.Total = Math.Round(CDec(Number(row, "total")), 2)
        Return r
    End Function

    Private Shared Function Text(row As Dictionary(Of String, Object), key As String) As String
        Dim v As Object = Nothing
        If Not row.TryGetValue(key, v) OrElse v Is Nothing Then Return ""
        Return Convert.ToString(v, CultureInfo.InvariantCulture)
    End Function

    Private Shared Function Number(row As Dictionary(Of String, Object), key As String) As Double
        Dim v As Object = Nothing
        If Not row.TryGetValue(key, v) OrElse v Is Nothing Then Return 0
        If TypeOf v Is Long Then Return CDbl(DirectCast(v, Long))
        If TypeOf v Is Double Then Return DirectCast(v, Double)
        Dim n As Double
        Double.TryParse(Convert.ToString(v, CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture, n)
        Return n
    End Function

    Public Sub Dispose() Implements IDisposable.Dispose
        _db.Dispose()
    End Sub
End Class
