Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Windows.Forms
Imports PrintBill

Public Module Shots
    <STAThread>
    Public Sub Main(args As String())
        Application.EnableVisualStyles()
        ' Show money and dates as a US English PC would, wherever this runs.
        Dim us As New Globalization.CultureInfo("en-US")
        Globalization.CultureInfo.DefaultThreadCurrentCulture = us
        Threading.Thread.CurrentThread.CurrentCulture = us
        Dim what As String = args(0)
        Dim dbPath As String = args(1)
        Using s As New Store(dbPath)
            Dim settings As AppSettings = s.LoadSettings()
            Select Case what
                Case "seed"
                    settings.TargetMode = AppSettings.ModeIp
                    settings.TargetHost = "192.168.1.50"
                    settings.PriceBw = 0.085D
                    settings.PriceColor = 0.5D
                    s.SaveSettings(settings)
                    Dim rnd As New Random(3)
                    Dim numbers() As String = {"1001", "1001", "2002-A", "3310", "Müller/7", "INTERNAL"}
                    Dim docs() As String = {"Smith contract.docx", "Exhibits A-F (final, signed) - Henderson v. Henderson, case 2026-CV-004417.pdf", "Invoice 42.xlsx", "Deposition notes.pdf", "Letter to client.docx"}
                    s.SetClientName("1001", "Hartwell Manufacturing")
                    s.SetClientName("2002-A", "Henderson v. Henderson")
                    s.SetClientName("3310", "Northgate Realty")
                    For i As Integer = 0 To 89
                        Dim color As Boolean = rnd.Next(3) = 0
                        Dim pages As Integer = rnd.Next(1, 60)
                        Dim price As Decimal = If(color, 0.5D, 0.085D)
                        s.AddJob(New JobRecord() With {
                            .PrintedAt = New DateTime(2026, 12, 7, 16, 0, 0).AddHours(-i * 19), .UserName = "pat", .Computer = "FRONTDESK",
                            .Printer = "192.168.1.50:9100", .Document = docs(rnd.Next(docs.Length)), .BillingNumber = numbers(rnd.Next(numbers.Length)),
                            .Pages = pages, .IsColor = color, .PricePerPage = price, .Total = Pricing.Total(pages, price)})
                    Next
                Case "log"
                    Application.Run(New LogForm(s, Function() settings, Nothing, Sub() MessageBox.Show("stop")))
                Case "log-totals"
                    Dim f As New LogForm(s, Function() settings, Nothing, Sub() MessageBox.Show("stop"))
                    AddHandler f.Shown, Sub()
                                            For Each c As Control In f.Controls
                                                If TypeOf c Is TabControl Then DirectCast(c, TabControl).SelectedIndex = 1
                                            Next
                                        End Sub
                    Application.Run(f)
                Case "log-report"
                    Dim f As New LogForm(s, Function() settings, Nothing, Sub() MessageBox.Show("stop"))
                    AddHandler f.Shown, Sub() f.ShowMonthlyReport()
                    Application.Run(f)
                Case "askname"
                    Dim host As New Form() With {.Text = "host", .Width = 700, .Height = 400, .StartPosition = FormStartPosition.CenterScreen}
                    AddHandler host.Shown, Sub()
                                               Dim typed As String = Ui.AskText(host, "Client name", "Client name for billing number 3310:",
                                                   "The name appears in this window, in the billing prompt and in the reports, and can be typed in the search box. Leave it empty to remove the name.", "Northgate Realty", 100)
                                               Console.WriteLine("typed=" & If(typed, "(cancelled)"))
                                               host.Close()
                                           End Sub
                    Application.Run(host)
                Case "export"
                    Dim start As New ExportOptions() With {.FromDate = New Date(2026, 12, 1), .ToDate = New Date(2026, 12, 31)}
                    start.BillingNumbers.Add("1001")
                    start.BillingNumbers.Add("3310")
                    Application.Run(New ExportForm(s.GetJobs(Nothing, Nothing, ""), start, s.GetClientNames()))
                Case "settings"
                    Application.Run(New SettingsForm(settings, "listening now"))
                Case "edit"
                    Application.Run(New EditRecordForm(s.GetJobs(Nothing, Nothing, "")(1), settings))
                Case "prompt-nohint"
                    Dim job As New HeldJob() With {
                        .Id = "x", .DataPath = dbPath, .Document = "", .WindowsPages = 0,
                        .Analysis = New JobAnalysis()}
                    Application.Run(New PromptForm(job, settings, s.RecentBillingNumbers(25), s.GetClientNames(), 2,
                        Sub(j As HeldJob, p As Action(Of Long, Long))
                            Threading.Thread.Sleep(600)
                            Throw New IOException("The printer at 192.168.1.50:9100 did not answer within 10 seconds.")
                        End Sub))
            End Select
        End Using
    End Sub
End Module
