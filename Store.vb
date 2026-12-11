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
        _db.Exec("CREATE TABLE IF NOT EXISTS clients (billing_number TEXT PRIMARY KEY, name TEXT NOT NULL)")
    End Sub

    ''' <summary>
    ''' Opens the print log. A file that is damaged beyond reading is renamed (never deleted) and a new log is
    ''' begun in its place; setAside then holds the name the damaged file was given. Any other trouble, such as
    ''' the file being in use, is passed on as it is.
    ''' </summary>
    Public Shared Function OpenOrSetAside(dbPath As String, ByRef setAside As String) As Store
        setAside = ""
        Try
            Dim opened As New Store(dbPath)
            Try
                ' Reads both tables once: a damaged file often opens and only fails when it is read.
                opened.LoadSettings()
                opened._db.Query("SELECT COUNT(*) AS n FROM jobs")
                Return opened
            Catch
                opened.Dispose()
                Throw
            End Try
        Catch ex As Exception When IsDamage(ex.Message)
            Dim kept As String = dbPath & ".damaged-" & DateTime.Now.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture)
            IO.File.Move(dbPath, kept)
            For Each extra In {"-journal", "-wal", "-shm"}
                Try
                    If IO.File.Exists(dbPath & extra) Then IO.File.Move(dbPath & extra, kept & extra)
                Catch
                End Try
            Next
            setAside = kept
            Return New Store(dbPath)
        End Try
    End Function

    ''' <summary>True for the messages SQLite gives for a file that is not (or no longer) a readable database.</summary>
    Public Shared Function IsDamage(message As String) As Boolean
        Dim text As String = If(message, "").ToLowerInvariant()
        Return text.Contains("malformed") OrElse text.Contains("not a database") OrElse text.Contains("file is encrypted")
    End Function

    ' ----------------------------------------------------------------- clients

    ''' <summary>An empty billing number -> client name list that finds billing numbers in any case.</summary>
    Public Shared Function NewNameMap() As Dictionary(Of String, String)
        Return New Dictionary(Of String, String)(StringComparer.CurrentCultureIgnoreCase)
    End Function

    ''' <summary>The client name entered for each billing number (only those that have one).</summary>
    Public Function GetClientNames() As Dictionary(Of String, String)
        Dim map As Dictionary(Of String, String) = NewNameMap()
        For Each row In _db.Query("SELECT billing_number, name FROM clients")
            Dim name As String = Text(row, "name").Trim()
            If name.Length > 0 Then map(Text(row, "billing_number")) = name
        Next
        Return map
    End Function

    ''' <summary>Sets the client name for a billing number. A blank name removes it.</summary>
    Public Sub SetClientName(billingNumber As String, name As String)
        Dim number As String = If(billingNumber, "").Trim()
        If number.Length = 0 Then Return
        ' Remove the old entry first, however it was capitalised, so each billing number has one name.
        For Each row In _db.Query("SELECT billing_number FROM clients")
            Dim existing As String = Text(row, "billing_number")
            If String.Equals(existing, number, StringComparison.CurrentCultureIgnoreCase) Then
                _db.Exec("DELETE FROM clients WHERE billing_number = ?", existing)
            End If
        Next
        Dim clean As String = If(name, "").Trim()
        If clean.Length > 0 Then _db.Exec("INSERT INTO clients (billing_number, name) VALUES (?, ?)", number, clean)
    End Sub

    ''' <summary>The name for a billing number, or "" when there is none (names may be Nothing).</summary>
    Public Shared Function ClientNameOf(names As IDictionary(Of String, String), billingNumber As String) As String
        Dim name As String = Nothing
        If names IsNot Nothing AndAlso billingNumber IsNot Nothing AndAlso names.TryGetValue(billingNumber, name) AndAlso name IsNot Nothing Then Return name
        Return ""
    End Function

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
        s.StuckClearMinutes = Math.Max(0, Math.Min(AppSettings.MaxStuckClearMinutes, GetInt(map, "stuck_clear_minutes", s.StuckClearMinutes)))
        s.UpdateAuto = GetText(map, "update_auto", "1") = "1"
        s.UpdateRepo = GetText(map, "update_repo", s.UpdateRepo).Trim()
        If Not UpdateCheck.IsValidRepo(s.UpdateRepo) Then s.UpdateRepo = UpdateCheck.DefaultRepo
        s.UpdateToken = GetText(map, "update_token", "")
        Dim savedTicks As Long
        If Long.TryParse(GetText(map, "settings_saved_at", ""), NumberStyles.Integer, CultureInfo.InvariantCulture, savedTicks) AndAlso
           savedTicks > 0 AndAlso savedTicks <= DateTime.MaxValue.Ticks Then
            s.SavedAtUtc = New DateTime(savedTicks, DateTimeKind.Utc)
        End If
        Return s
    End Function

    ''' <summary>One stored value by name ("" when there is none). For things kept beside the settings, such as the office key.</summary>
    Public Function GetValue(key As String) As String
        For Each row In _db.Query("SELECT value FROM settings WHERE key = ?", key)
            Return Text(row, "value")
        Next
        Return ""
    End Function

    Public Sub SetValue(key As String, value As String)
        _db.Exec("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)", key, If(value, ""))
    End Sub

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
        Put("stuck_clear_minutes", Math.Max(0, Math.Min(AppSettings.MaxStuckClearMinutes, s.StuckClearMinutes)).ToString(CultureInfo.InvariantCulture))
        Put("update_auto", If(s.UpdateAuto, "1", "0"))
        Put("update_repo", If(UpdateCheck.IsValidRepo(s.UpdateRepo), s.UpdateRepo, UpdateCheck.DefaultRepo))
        Put("update_token", If(s.UpdateToken, ""))
        Put("settings_saved_at", s.SavedAtUtc.Ticks.ToString(CultureInfo.InvariantCulture))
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

    ''' <summary>The first day of every month that has jobs, newest first.</summary>
    Public Function GetMonths() As List(Of Date)
        Dim result As New List(Of Date)()
        For Each row In _db.Query("SELECT DISTINCT substr(printed_at, 1, 7) AS month FROM jobs ORDER BY month DESC")
            Dim d As DateTime
            If DateTime.TryParseExact(Text(row, "month") & "-01", "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, d) Then result.Add(d)
        Next
        Return result
    End Function

    ''' <summary>Totals per billing number, sorted by billing number.</summary>
    Public Shared Function Summarize(rows As IEnumerable(Of JobRecord)) As List(Of BillingSummary)
        Return Summarize(rows, Nothing)
    End Function

    ''' <summary>Totals per billing number, sorted by billing number, each with its client name where one is known.</summary>
    Public Shared Function Summarize(rows As IEnumerable(Of JobRecord), names As IDictionary(Of String, String)) As List(Of BillingSummary)
        Dim map As New Dictionary(Of String, BillingSummary)(StringComparer.CurrentCultureIgnoreCase)
        For Each r In rows
            Dim s As BillingSummary = Nothing
            If Not map.TryGetValue(r.BillingNumber, s) Then
                s = New BillingSummary() With {.BillingNumber = r.BillingNumber, .ClientName = ClientNameOf(names, r.BillingNumber)}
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
        Return Search(rows, text, Nothing)
    End Function

    ''' <summary>
    ''' As Search, but each word may also appear in the client name of the job's billing number.
    ''' </summary>
    Public Shared Function Search(rows As IEnumerable(Of JobRecord), text As String, names As IDictionary(Of String, String)) As List(Of JobRecord)
        Dim words() As String = If(text, "").Split(New Char() {" "c, ControlChars.Tab}, StringSplitOptions.RemoveEmptyEntries)
        If words.Length = 0 Then Return rows.ToList()
        Dim result As New List(Of JobRecord)()
        For Each r In rows
            Dim haystack As String = r.BillingNumber & ControlChars.Lf & r.Document & ControlChars.Lf & r.UserName &
                                     ControlChars.Lf & ClientNameOf(names, r.BillingNumber)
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

    ''' <summary>
    ''' The one billing number that typed text points at, or Nothing when it is not clear which is meant.
    ''' It is clear when the text is exactly a billing number, exactly the name of one client,
    ''' or when only one billing number is left in the list (sums is what the search has already narrowed down to).
    ''' </summary>
    Public Shared Function MatchBilling(sums As IEnumerable(Of BillingSummary), text As String) As String
        Dim wanted As String = If(text, "").Trim()
        If wanted.Length = 0 OrElse sums Is Nothing Then Return Nothing
        Dim all As List(Of BillingSummary) = sums.ToList()
        For Each s In all
            If String.Equals(s.BillingNumber, wanted, StringComparison.CurrentCultureIgnoreCase) Then Return s.BillingNumber
        Next
        Dim byName As List(Of BillingSummary) = all.Where(
            Function(s) s.ClientName.Length > 0 AndAlso String.Equals(s.ClientName, wanted, StringComparison.CurrentCultureIgnoreCase)).ToList()
        If byName.Count = 1 Then Return byName(0).BillingNumber
        If all.Count = 1 Then Return all(0).BillingNumber
        Return Nothing
    End Function

    ''' <summary>Jobs, pages, amounts, averages and first/last job for a set of jobs.</summary>
    Public Shared Function Metrics(rows As IEnumerable(Of JobRecord)) As ClientMetrics
        Dim m As New ClientMetrics()
        For Each r In rows
            m.Jobs += 1
            If r.IsColor Then
                m.ColorPages += r.Pages
                m.ColorAmount += r.Total
            Else
                m.BwPages += r.Pages
                m.BwAmount += r.Total
            End If
            If r.Pages > m.LargestJobPages Then m.LargestJobPages = r.Pages
            If Not m.FirstJob.HasValue OrElse r.PrintedAt < m.FirstJob.Value Then m.FirstJob = r.PrintedAt
            If Not m.LastJob.HasValue OrElse r.PrintedAt > m.LastJob.Value Then m.LastJob = r.PrintedAt
        Next
        Return m
    End Function

    ''' <summary>
    ''' The month-end report: one line per billing number that printed in the calendar month containing
    ''' <paramref name="month"/>, in billing-number order ("200" before "1001"). Jobs outside that month are ignored.
    ''' </summary>
    Public Shared Function BuildMonthReport(rows As IEnumerable(Of JobRecord), names As IDictionary(Of String, String), month As Date) As MonthReport
        Dim first As New Date(month.Year, month.Month, 1)
        Dim after As Date = first.AddMonths(1)
        Dim report As New MonthReport() With {.Month = first}
        report.Lines = Summarize(rows.Where(Function(r) r.PrintedAt >= first AndAlso r.PrintedAt < after), names)
        report.Lines.Sort(Function(a, b) JobExport.NaturalCompare(a.BillingNumber, b.BillingNumber))
        Return report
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
