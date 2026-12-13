Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Drawing
Imports System.IO
Imports System.Linq
Imports System.Runtime.InteropServices
Imports System.Threading
Imports System.Windows.Forms
Imports PrintBill

''' <summary>
''' Pictures for the user guide. PrintBill's own windows are put on screen with made-up billing numbers and
''' documents (nobody's real printing) and no client names at all, as on a PC where nobody has entered any,
''' and each is saved as a picture of exactly what Windows shows: the billing prompt,
''' the prompt when the printer is not ready, the "Cancel this print?" question, the Print Log, the Monthly
''' report, Edit record, and Check Printing with and without a problem.
''' Each picture is saved twice: as read from the screen (name.png) and as the window draws itself
''' (name-drawn.png), in case the screen cannot be read where this runs.
''' </summary>
Public Module GuideShots

    <StructLayout(LayoutKind.Sequential)>
    Private Structure Edges
        Public Left As Integer
        Public Top As Integer
        Public Right As Integer
        Public Bottom As Integer
    End Structure

    <DllImport("dwmapi.dll")>
    Private Function DwmGetWindowAttribute(window As IntPtr, attribute As Integer, ByRef value As Edges, size As Integer) As Integer
    End Function

    <DllImport("user32.dll")>
    Private Function GetWindowRect(window As IntPtr, ByRef value As Edges) As Boolean
    End Function

    <DllImport("user32.dll")>
    Private Function EnumWindows(callback As EachWindow, lParam As IntPtr) As Boolean
    End Function
    Private Delegate Function EachWindow(window As IntPtr, lParam As IntPtr) As Boolean

    <DllImport("user32.dll")>
    Private Function GetWindowThreadProcessId(window As IntPtr, ByRef processId As Integer) As Integer
    End Function

    <DllImport("user32.dll", CharSet:=CharSet.Unicode)>
    Private Function GetClassName(window As IntPtr, name As System.Text.StringBuilder, max As Integer) As Integer
    End Function

    <DllImport("user32.dll")>
    Private Function IsWindowVisible(window As IntPtr) As Boolean
    End Function

    <DllImport("user32.dll")>
    Private Function GetDlgItem(dialog As IntPtr, id As Integer) As IntPtr
    End Function

    <DllImport("user32.dll")>
    Private Function PostMessage(window As IntPtr, message As UInteger, wParam As IntPtr, lParam As IntPtr) As Boolean
    End Function

    Private Const WmCommand As UInteger = &H111
    Private Const AnswerNo As Integer = 7
    ''' <summary>The edges of a window as it is seen, without the unseen margin Windows keeps around it for resizing.</summary>
    Private Const SeenEdges As Integer = 9

    Private _folder As String = ""
    Private _backdrop As Form
    Private ReadOnly Said As New List(Of String)()

    ''' <summary>guideshots &lt;db: a new, empty one&gt; &lt;folder for the pictures&gt;</summary>
    Public Sub Run(store As Store, settings As AppSettings, folder As String)
        _folder = folder
        Directory.CreateDirectory(folder)
        Try
            Seed(store, settings)
            ' Said out loud, so that a run shows that the pictures were taken with no client names entered.
            Said.Add("NAMES " & store.GetClientNames().Count.ToString())
            ' A plain white sheet over the whole screen, so that nothing else on this PC shows around a window's corners.
            _backdrop = New Form() With {.FormBorderStyle = FormBorderStyle.None, .BackColor = Color.White, .StartPosition = FormStartPosition.Manual,
                                         .Bounds = System.Windows.Forms.Screen.PrimaryScreen.Bounds, .ShowInTaskbar = False, .Text = "PrintBill guide pictures"}
            _backdrop.Show()
            Settle(500)
            Said.Add("SCREEN " & System.Windows.Forms.Screen.PrimaryScreen.Bounds.Width.ToString() & "x" & System.Windows.Forms.Screen.PrimaryScreen.Bounds.Height.ToString())

            Attempt("prompt", Sub() Prompt(store, settings))
            Attempt("prompt-printer-not-ready", Sub() PromptPrinterNotReady(store, settings))
            Attempt("cancel-question", Sub() CancelQuestion(store, settings))
            Attempt("print-log", Sub() PrintLog(store, settings))
            Attempt("check-printing", Sub() CheckPrinting(False))
            Attempt("check-printing-problem", Sub() CheckPrinting(True))
        Catch ex As Exception
            Said.Add("FAILED " & ex.GetType().Name & ": " & ex.Message)
        End Try
        File.WriteAllLines(Path.Combine(folder, "guideshots.txt"), Said)
    End Sub

    Private Sub Attempt(name As String, work As Action)
        Try
            work()
        Catch ex As Exception
            Said.Add("FAILED " & name & ": " & ex.GetType().Name & ": " & ex.Message)
            Console.Error.WriteLine(ex.ToString())
        End Try
    End Sub

    ' ------------------------------------------------------------------ made-up printing

    ''' <summary>
    ''' A small office's printing over about two months: four billing numbers, some office printing at no charge.
    ''' No client names are entered: the guide's pictures are to show none, made up or otherwise.
    ''' </summary>
    Private Sub Seed(store As Store, settings As AppSettings)
        settings.TargetMode = AppSettings.ModeIp
        settings.TargetHost = "192.168.1.50"
        settings.PriceBw = 0.1D
        settings.PriceColor = 0.25D
        store.SaveSettings(settings)
        Dim numbers() As String = {"1001", "1001", "2002", "2002", "3310", "4120", Pricing.NoChargeBillingNumber}
        Dim documents() As String = {"Letter to client.docx", "Engagement letter.docx", "Exhibits A-F.pdf", "Deposition notes.pdf", "Trust agreement.pdf",
                                     "Closing documents.pdf", "Invoice 42.xlsx", "Purchase agreement.pdf", "Motion to compel.docx"}
        Dim people() As String = {"dana", "pat"}
        Dim rnd As New Random(11)
        Dim newest As DateTime = DateTime.Now.Date.AddHours(10).AddMinutes(42)
        If newest.Day < 3 Then newest = newest.AddDays(2)
        For i As Integer = 0 To 59
            Dim number As String = numbers(rnd.Next(numbers.Length))
            Dim color As Boolean = rnd.Next(4) = 0
            Dim pages As Integer = If(rnd.Next(5) = 0, rnd.Next(20, 61), rnd.Next(1, 13))
            Dim free As Boolean = Pricing.IsNoCharge(number)
            Dim price As Decimal = If(free, 0D, If(color, 0.25D, 0.1D))
            ' Working hours, going back about nine weeks.
            Dim at As DateTime = newest.AddHours(-i * 26).AddMinutes(-rnd.Next(0, 50))
            If at.Hour < 8 Then at = at.Date.AddHours(9).AddMinutes(rnd.Next(0, 55))
            If at.Hour > 17 Then at = at.Date.AddHours(16).AddMinutes(rnd.Next(0, 55))
            store.AddJob(New JobRecord() With {
                .PrintedAt = at, .UserName = people(rnd.Next(people.Length)), .Computer = "FRONTDESK", .Printer = "192.168.1.50:9100",
                .Document = If(free, "Office memo.docx", documents(rnd.Next(documents.Length))), .BillingNumber = number,
                .Pages = pages, .IsColor = color, .PricePerPage = price, .Total = Pricing.Total(pages, price)})
        Next
    End Sub

    ' ------------------------------------------------------------------ the windows

    Private Function NewPrompt(store As Store, settings As AppSettings, document As String, pages As Integer,
                               release As Action(Of HeldJob, Action(Of Long, Long))) As PromptForm
        Dim held As New HeldJob() With {
            .Id = "guide", .DataPath = Path.Combine(_folder, "nothing.prn"), .Document = document, .WindowsPages = pages, .WindowsColor = False,
            .ReceivedAt = DateTime.Now, .Analysis = New JobAnalysis()}
        Dim asked As New PromptForm(held, settings, store.RecentBillingNumbers(25), store.GetClientNames(), 0, release)
        Place(asked, 90, 70)
        Inside(asked).OfType(Of ComboBox)().First().Text = "1001"
        Settle(300)
        Return asked
    End Function

    Private Sub Prompt(store As Store, settings As AppSettings)
        Using asked As PromptForm = NewPrompt(store, settings, "Letter to client.docx", 3, Sub(j As HeldJob, p As Action(Of Long, Long)) Return)
            SnapForm(asked, "prompt")
        End Using
    End Sub

    Private Sub PromptPrinterNotReady(store As Store, settings As AppSettings)
        ' What PrintBill itself says when nothing answers at the printer's address.
        Dim why As String = "The printer at 192.168.1.50:9100 did not answer within 10 seconds. " &
                            PrinterProbe.ReasonSentence(New PrinterAnswer() With {.Host = "192.168.1.50", .Port = 9100, .Reachable = False})
        Using asked As PromptForm = NewPrompt(store, settings, "Letter to client.docx", 3,
                                              Sub(j As HeldJob, p As Action(Of Long, Long))
                                                  Thread.Sleep(300)
                                                  Throw New IOException(why)
                                              End Sub)
            Dim print As Button = ButtonSaying(asked, "Print")
            print.PerformClick()
            Dim waited As Stopwatch = Stopwatch.StartNew()
            Do Until print.Text = "Try again" OrElse waited.ElapsedMilliseconds > 8000
                Settle(100)
            Loop
            If print.Text <> "Try again" Then Said.Add("NOTE the prompt did not get to 'Try again'")
            SnapForm(asked, "prompt-printer-not-ready")
        End Using
    End Sub

    Private Sub CancelQuestion(store As Store, settings As AppSettings)
        Using asked As PromptForm = NewPrompt(store, settings, "Letter to client.docx", 3, Sub(j As HeldJob, p As Action(Of Long, Long)) Return)
            asked.Activate()
            Settle(400)
            Dim seen As Integer = 0
            Dim watcher As New System.Windows.Forms.Timer() With {.Interval = 700}
            AddHandler watcher.Tick,
                Sub()
                    ' Off Windows the question is a window of the program's own.
                    Dim managed As Form = Application.OpenForms.Cast(Of Form)().FirstOrDefault(Function(f) f IsNot asked AndAlso f IsNot _backdrop AndAlso f.Visible AndAlso ButtonSaying(f, "No") IsNot Nothing)
                    Dim box As IntPtr = If(managed IsNot Nothing, managed.Handle, QuestionBox())
                    If box = IntPtr.Zero Then Return
                    seen += 1
                    ' One more tick, so that it is fully drawn.
                    If seen < 2 Then Return
                    watcher.Stop()
                    Try
                        Snap(box, If(managed IsNot Nothing, managed.Bounds, Rectangle.Empty), "cancel-question")
                    Catch ex As Exception
                        Said.Add("FAILED cancel-question: " & ex.Message)
                    End Try
                    If managed IsNot Nothing Then
                        ButtonSaying(managed, "No").PerformClick()
                    Else
                        PostMessage(box, WmCommand, New IntPtr(AnswerNo), GetDlgItem(box, AnswerNo))
                    End If
                End Sub
            watcher.Start()
            ' As a click on the X: the prompt asks before it lets the document go. Answered No above.
            asked.Close()
            watcher.Stop()
            If seen = 0 Then Said.Add("NOTE the cancel question was not seen")
        End Using
    End Sub

    Private Function QuestionBox() As IntPtr
        If Environment.OSVersion.Platform <> PlatformID.Win32NT Then Return IntPtr.Zero
        Dim box As IntPtr = IntPtr.Zero
        Dim mine As Integer = Process.GetCurrentProcess().Id
        EnumWindows(Function(candidate As IntPtr, lParam As IntPtr) As Boolean
                        Dim owner As Integer = 0
                        GetWindowThreadProcessId(candidate, owner)
                        Dim name As New System.Text.StringBuilder(64)
                        GetClassName(candidate, name, name.Capacity)
                        If owner = mine AndAlso IsWindowVisible(candidate) AndAlso name.ToString() = "#32770" Then
                            box = candidate
                            Return False
                        End If
                        Return True
                    End Function, IntPtr.Zero)
        Return box
    End Function

    Private Sub PrintLog(store As Store, settings As AppSettings)
        Using log As New LogForm(store, Function() settings, Sub() Return, Sub() Return)
            Place(log, 40, 30)
            Settle(900)
            SnapForm(log, "print-log")

            ' The Monthly report with one billing number's line chosen, its jobs underneath.
            log.ShowMonthlyReport()
            Settle(600)
            Dim tabs As TabControl = Inside(log).OfType(Of TabControl)().First()
            Dim split As SplitContainer = Inside(tabs.SelectedTab).OfType(Of SplitContainer)().First()
            Dim report As DataGridView = Inside(split.Panel1).OfType(Of DataGridView)().First()
            Dim list As DataGridView = Inside(split.Panel2).OfType(Of DataGridView)().First()
            Dim line As DataGridViewRow = report.Rows.Cast(Of DataGridViewRow)().FirstOrDefault(Function(row) TryCast(row.Tag, String) = "1001")
            If line IsNot Nothing Then
                report.CurrentCell = line.Cells(0)
                line.Selected = True
            End If
            Settle(600)
            SnapForm(log, "monthly-report")

            ' Edit record, for the job that is highlighted there.
            If list.SelectedRows.Count > 0 Then
                Using edit As New EditRecordForm(DirectCast(list.SelectedRows(0).Tag, JobRecord), settings)
                    ' Beside the Print Log, over the plain sheet, so that nothing of the window behind shows at its edges.
                    Place(edit, Math.Min(1320, System.Windows.Forms.Screen.PrimaryScreen.Bounds.Width - 380), 110)
                    Settle(500)
                    SnapForm(edit, "edit-record")
                End Using
            Else
                Said.Add("NOTE no job was highlighted under the report")
            End If
        End Using
    End Sub

    Private Sub CheckPrinting(withProblem As Boolean)
        Dim made As New HealthFacts() With {
            .Version = "1.7.49", .UserName = "Dana Reyes", .Computer = "FRONTDESK", .CheckedAt = DateTime.Now,
            .ListenerRunning = True, .ListenPort = 9101, .Configured = True, .TargetDescription = "192.168.1.50:9100",
            .BillingName = "Billing Printer", .ForEveryone = True, .LastJobReceived = DateTime.Now.AddMinutes(-19),
            .Billing = New QueueState() With {.Name = "Billing Printer", .Exists = True, .Driver = "HP Universal Printing PCL 6", .Port = "PrintBill_9101", .SpoolsWholeJobFirst = True},
            .BillingPort = New PortTarget() With {.IsTcpIp = True, .Host = "127.0.0.1", .Number = 9101, .IsRaw = True, .SnmpEnabled = False},
            .Printer = New PrinterAnswer() With {.Host = "192.168.1.50", .Port = 9100, .Reachable = True, .ConnectMs = 12, .Answered = True, .PrinterState = 3, .DeviceState = 2,
                                                 .Description = "HP LaserJet Pro M404dn"}}
        If withProblem Then
            made.Printer.Problems.Add("out of paper")
            made.Printer.Display = "LOAD TRAY 2 LETTER"
        End If
        Using check As New HealthForm(Function() made, Function() "")
            Place(check, 120, 60)
            ' The window looks first ("Checking…") and then says what it found.
            Settle(3000)
            SnapForm(check, If(withProblem, "check-printing-problem", "check-printing"))
        End Using
    End Sub

    ' ------------------------------------------------------------------ taking a picture

    Private Sub Place(window As Form, x As Integer, y As Integer)
        window.StartPosition = FormStartPosition.Manual
        window.Location = New Point(x, y)
        window.Show(_backdrop)
        window.Activate()
        Settle(500)
    End Sub

    ''' <summary>Lets the windows draw themselves and their timers run for a while.</summary>
    Private Sub Settle(ms As Integer)
        Dim clock As Stopwatch = Stopwatch.StartNew()
        Do
            Application.DoEvents()
            Thread.Sleep(25)
        Loop While clock.ElapsedMilliseconds < ms
    End Sub

    Private Sub SnapForm(window As Form, name As String)
        window.Activate()
        Settle(900)
        Snap(window.Handle, window.Bounds, name)
        Try
            Using drawn As New Bitmap(window.Width, window.Height)
                window.DrawToBitmap(drawn, New Rectangle(0, 0, drawn.Width, drawn.Height))
                drawn.Save(Path.Combine(_folder, name & "-drawn.png"), Imaging.ImageFormat.Png)
            End Using
        Catch ex As Exception
            Said.Add("NOTE " & name & " could not draw itself: " & ex.Message)
        End Try
    End Sub

    ''' <summary>Saves what the screen shows of one window, edge to edge.</summary>
    Private Sub Snap(window As IntPtr, fallback As Rectangle, name As String)
        Dim area As Rectangle = fallback
        If Environment.OSVersion.Platform = PlatformID.Win32NT Then
            Try
                Dim edges As Edges
                If DwmGetWindowAttribute(window, SeenEdges, edges, Marshal.SizeOf(GetType(Edges))) = 0 AndAlso edges.Right > edges.Left Then
                    area = Rectangle.FromLTRB(edges.Left, edges.Top, edges.Right, edges.Bottom)
                ElseIf GetWindowRect(window, edges) Then
                    area = Rectangle.FromLTRB(edges.Left, edges.Top, edges.Right, edges.Bottom)
                End If
            Catch ex As Exception
                Said.Add("NOTE " & name & ": the window's edges could not be asked for (" & ex.Message & ")")
            End Try
        End If
        If area.Width <= 0 OrElse area.Height <= 0 Then Throw New InvalidOperationException("the window has no size")
        Using picture As New Bitmap(area.Width, area.Height)
            Using canvas As Graphics = Graphics.FromImage(picture)
                canvas.CopyFromScreen(area.Location, Point.Empty, area.Size)
            End Using
            picture.Save(Path.Combine(_folder, name & ".png"), Imaging.ImageFormat.Png)
        End Using
        Said.Add("PICTURE " & name & " " & area.Width.ToString() & "x" & area.Height.ToString())
    End Sub

    Private Iterator Function Inside(parent As Control) As IEnumerable(Of Control)
        For Each child As Control In parent.Controls
            Yield child
            For Each deeper In Inside(child)
                Yield deeper
            Next
        Next
    End Function

    Private Function ButtonSaying(window As Control, begins As String) As Button
        Return Inside(window).OfType(Of Button)().FirstOrDefault(Function(b) b.Text.Replace("&", "").StartsWith(begins, StringComparison.Ordinal))
    End Function
End Module
