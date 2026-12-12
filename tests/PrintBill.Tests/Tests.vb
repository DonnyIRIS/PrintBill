Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Linq
Imports System.Net
Imports System.Net.Sockets
Imports System.Security.Cryptography
Imports System.Text
Imports System.Threading

''' <summary>
''' Runs the platform-neutral parts of PrintBill off Windows.
''' Usage: PrintBill.Tests [samples folder]
''' </summary>
Public Module Tests
    Private _passed As Integer
    Private _failed As Integer
    Private _tmp As String

    Public Function Main(args As String()) As Integer
        ' Run as a US English PC would, wherever the tests happen to run.
        Dim us As New Globalization.CultureInfo("en-US")
        Globalization.CultureInfo.DefaultThreadCurrentCulture = us
        Globalization.CultureInfo.CurrentCulture = us
        _tmp = Path.Combine(Path.GetTempPath(), "printbill-tests-" & Guid.NewGuid().ToString("N"))
        Directory.CreateDirectory(_tmp)
        Dim samples As String = If(args.Length > 0, args(0), "")

        Run("pricing", AddressOf TestPricing)
        Run("no-charge billing number", AddressOf TestNoCharge)
        Run("settings shared by everyone on a PC", AddressOf TestPcSettings)
        Run("administrator setup script", AddressOf TestPcSetupScript)
        Run("stuck jobs", AddressOf TestStuckJobs)
        Run("asking the printer", AddressOf TestSnmp)
        Run("printing check", AddressOf TestHealth)
        Run("who has the port", AddressOf TestPortHolder)
        Run("asking a printer over the network", AddressOf TestPrinterProbe)
        Run("jobs PrintBill sent on", AddressOf TestSentJobs)
        Run("office key and sealed files", AddressOf TestOfficeFiles)
        Run("office keys and files, at random", AddressOf TestOfficeRandom)
        Run("office billing between people", AddressOf TestOfficeSync)
        Run("office billing through GitHub's requests", AddressOf TestGitHubFiles)
        Run("store settings", AddressOf TestStoreSettings)
        Run("store jobs", AddressOf TestStoreJobs)
        Run("store damaged", AddressOf TestStoreDamaged)
        Run("analyzer synthetic", AddressOf TestAnalyzerSynthetic)
        Run("analyzer bad input", AddressOf TestAnalyzerBadInput)
        Run("analyzer epson", AddressOf TestAnalyzerEpson)
        If samples.Length > 0 Then
            Run("analyzer real samples", Sub() TestAnalyzerSamples(samples))
        Else
            Console.WriteLine("SKIP analyzer real samples (no samples folder given)")
        End If
        Run("analyzer fuzz", Sub() TestAnalyzerFuzz(If(samples.Length > 0, samples, Nothing)))
        Run("hold and release", AddressOf TestHoldAndRelease)
        Run("hold queue restart", AddressOf TestHoldQueueRestart)
        Run("listener edge cases", AddressOf TestListenerEdges)
        Run("listener fault", AddressOf TestListenerFault)
        Run("listener and a silent caller", AddressOf TestListenerSilentCaller)
        Run("listener and a job that is slow to begin", AddressOf TestListenerSlowStarter)
        Run("windows page count", AddressOf TestWindowsCount)
        Run("xlsx", AddressOf TestXlsx)
        Run("export options", AddressOf TestExport)
        Run("export summary and charts", AddressOf TestExportSummary)
        Run("clients, search and metrics", AddressOf TestClients)
        Run("monthly report", AddressOf TestMonthReport)
        Run("update rules", AddressOf TestUpdateCheck)
        Run("update safety net", AddressOf TestUpdateSafety)
        Run("unattended setup options", AddressOf TestSetupOptions)
        Run("choosing the real printer", AddressOf TestPrinterChoice)

        Console.WriteLine()
        Console.WriteLine(_passed.ToString() & " checks passed, " & _failed.ToString() & " failed")
        Console.WriteLine("xlsx written to: " & _tmp)
        Return If(_failed = 0, 0, 1)
    End Function

    Private Sub Run(name As String, body As Action)
        Console.WriteLine("== " & name)
        Try
            body()
        Catch ex As Exception
            _failed += 1
            Console.WriteLine("  FAIL (exception) " & ex.GetType().Name & ": " & ex.Message)
            Console.WriteLine(ex.StackTrace)
        End Try
    End Sub

    Private Sub Check(condition As Boolean, what As String)
        If condition Then
            _passed += 1
        Else
            _failed += 1
            Console.WriteLine("  FAIL " & what)
        End If
    End Sub

    Private Sub CheckEq(Of T)(actual As T, expected As T, what As String)
        If EqualityComparer(Of T).Default.Equals(actual, expected) Then
            _passed += 1
        Else
            _failed += 1
            Console.WriteLine("  FAIL " & what & ": expected <" & Convert.ToString(expected) & "> but got <" & Convert.ToString(actual) & ">")
        End If
    End Sub

    ' ---------------------------------------------------------------- pricing

    Private Sub TestPricing()
        CheckEq(Pricing.Total(3, 0.085D), 0.26D, "3 x 0.085 rounds half up to 0.26")
        CheckEq(Pricing.Total(1, 0.005D), 0.01D, "1 x 0.005 rounds up to 0.01")
        CheckEq(Pricing.Total(10, 0.1D), 1D, "10 x 0.10")
        CheckEq(Pricing.Total(0, 0.5D), 0D, "0 pages")
        CheckEq(Pricing.Total(1234, 0.0375D), 46.28D, "1234 x 0.0375 = 46.275 -> 46.28")

        ' Price per page is limited to 0.01 - 1.00.
        CheckEq(Pricing.ClampPrice(0D), 0.01D, "price limit: zero becomes 0.01")
        CheckEq(Pricing.ClampPrice(-5D), 0.01D, "price limit: negative becomes 0.01")
        CheckEq(Pricing.ClampPrice(0.009D), 0.01D, "price limit: just under the minimum")
        CheckEq(Pricing.ClampPrice(0.01D), 0.01D, "price limit: the minimum is allowed")
        CheckEq(Pricing.ClampPrice(0.25D), 0.25D, "price limit: a normal price is unchanged")
        CheckEq(Pricing.ClampPrice(1D), 1D, "price limit: the maximum is allowed")
        CheckEq(Pricing.ClampPrice(1.01D), 1D, "price limit: just over the maximum")
        CheckEq(Pricing.ClampPrice(250D), 1D, "price limit: far over the maximum")
    End Sub

    ' ------------------------------------------------------------------ store

    Private Sub TestNoCharge()
        CheckEq(Pricing.NoChargeBillingNumber, "1", "no charge: the billing number is 1")
        Check(Pricing.IsNoCharge("1"), "no charge: 1")
        Check(Pricing.IsNoCharge("  1 "), "no charge: 1 with spaces around it")
        Check(Not Pricing.IsNoCharge("10"), "no charge: 10 is billed")
        Check(Not Pricing.IsNoCharge("01"), "no charge: 01 is billed")
        Check(Not Pricing.IsNoCharge("1001"), "no charge: 1001 is billed")
        Check(Not Pricing.IsNoCharge("1-A"), "no charge: 1-A is billed")
        Check(Not Pricing.IsNoCharge(""), "no charge: an empty number is not it")
        Check(Not Pricing.IsNoCharge(Nothing), "no charge: nothing is not it")

        Dim settings As New AppSettings() With {.PriceBw = 0.1D, .PriceColor = 0.25D}
        CheckEq(Pricing.PriceFor(settings, "1", False), 0D, "no charge: B&W page costs nothing")
        CheckEq(Pricing.PriceFor(settings, "1", True), 0D, "no charge: color page costs nothing")
        CheckEq(Pricing.PriceFor(settings, " 1 ", True), 0D, "no charge: spaces do not make it billable")
        CheckEq(Pricing.PriceFor(settings, "1001", False), 0.1D, "no charge: another number pays the B&W price")
        CheckEq(Pricing.PriceFor(settings, "1001", True), 0.25D, "no charge: another number pays the color price")
        CheckEq(Pricing.Total(500, Pricing.PriceFor(settings, "1", True)), 0D, "no charge: 500 color pages come to 0.00")

        ' Saving an edited record: number 1 is always free, any other number is held to the allowed prices.
        CheckEq(Pricing.RecordPrice("1", 0.5D), 0D, "no charge: a record moved to number 1 costs nothing")
        CheckEq(Pricing.RecordPrice("2002", 0D), 0.01D, "no charge: a record moved off number 1 cannot stay free")
        CheckEq(Pricing.RecordPrice("2002", 0.3D), 0.3D, "no charge: an ordinary record keeps its price")

        ' The jobs are still kept, with their pages, and add nothing to what is billed.
        Dim path As String = IO.Path.Combine(_tmp, "nocharge.db")
        Using s As New Store(path)
            Dim day As New DateTime(2026, 12, 8, 9, 0, 0)
            s.AddJob(MakeJob("1", 12, False, Pricing.PriceFor(settings, "1", False), day, "office memo.docx"))
            s.AddJob(MakeJob("1", 3, True, Pricing.PriceFor(settings, "1", True), day.AddHours(1), "poster.pdf"))
            s.AddJob(MakeJob("1001", 10, False, Pricing.PriceFor(settings, "1001", False), day.AddHours(2), "Smith contract.docx"))
        End Using
        Using s As New Store(path)
            Dim all As List(Of JobRecord) = s.GetJobs(Nothing, Nothing, "")
            CheckEq(all.Count, 3, "no charge: all three jobs are in the log")
            Dim free As List(Of JobRecord) = all.Where(Function(j) j.BillingNumber = "1").ToList()
            CheckEq(free.Count, 2, "no charge: both jobs under number 1 are kept")
            CheckEq(free.Sum(Function(j) j.Pages), 15, "no charge: their pages are kept")
            CheckEq(free.Sum(Function(j) j.Total), 0D, "no charge: their total is 0.00")
            Check(free.All(Function(j) j.PricePerPage = 0D), "no charge: price per page 0 survives being stored")

            Dim sums As List(Of BillingSummary) = Store.Summarize(all)
            Dim one As BillingSummary = sums.First(Function(x) x.BillingNumber = "1")
            CheckEq(one.Jobs, 2, "no charge: summary counts the jobs")
            CheckEq(one.BwPages, 12, "no charge: summary counts the B&W pages")
            CheckEq(one.ColorPages, 3, "no charge: summary counts the color pages")
            CheckEq(one.Amount, 0D, "no charge: summary amount is 0.00")
            CheckEq(sums.Sum(Function(x) x.Amount), 1D, "no charge: only the billed client adds to the total")

            Dim m As ClientMetrics = Store.Metrics(free)
            CheckEq(m.Amount, 0D, "no charge: metrics amount")
            CheckEq(m.AverageAmountPerJob, 0D, "no charge: metrics average amount")

            Dim report As MonthReport = Store.BuildMonthReport(all, Store.NewNameMap(), New DateTime(2026, 12, 1))
            CheckEq(report.Total.Amount, 1D, "no charge: month report total leaves it out")
            CheckEq(report.Lines.First(Function(x) x.BillingNumber = "1").Amount, 0D, "no charge: month report line is 0.00")

            Dim book As List(Of XlsxSheet) = JobExport.BuildMonthlyReport(all, Store.NewNameMap(), New DateTime(2026, 12, 1), New DateTime(2026, 12, 8, 9, 0, 0))
            CheckEq(CDec(SummaryValue(book(0), "Amount to bill")), 1D, "no charge: month workbook amount to bill")
            Dim xlsx As String = IO.Path.Combine(_tmp, "nocharge.xlsx")
            XlsxWriter.Write(xlsx, book)
            Check(New FileInfo(xlsx).Length > 0, "no charge: month workbook is written")
        End Using
    End Sub

    Private Sub TestPcSettings()
        Dim t0 As New DateTime(2026, 12, 8, 20, 0, 0, DateTimeKind.Utc)
        Dim office As New AppSettings() With {
            .TargetMode = AppSettings.ModePrinter, .TargetPrinter = "Front = Office (2nd floor)", .TargetHost = "", .TargetPort = 9100,
            .PriceBw = 0.12D, .PriceColor = 0.3D, .BillingQueueName = "Billing Printer", .ListenPort = 9101,
            .UpdateRepo = "someone/else", .UpdateToken = "SECRET-TOKEN", .UpdateAuto = False}
        Dim text As String = PcSettings.Format(office, t0)
        Check(Not text.Contains("SECRET-TOKEN"), "pc settings: the access token is never in the shared file")
        Check(Not text.Contains("someone/else") AndAlso Not text.Contains("update"), "pc settings: where updates come from is not shared")
        CheckEq(PcSettings.SavedAt(text), t0, "pc settings: the time they were saved is read back")

        Dim fresh As New AppSettings()
        Check(PcSettings.Apply(text, fresh), "pc settings: a new person takes the PC's choices")
        CheckEq(fresh.TargetMode, AppSettings.ModePrinter, "pc settings: release route")
        CheckEq(fresh.TargetPrinter, "Front = Office (2nd floor)", "pc settings: printer name with an equals sign and brackets")
        CheckEq(fresh.PriceBw, 0.12D, "pc settings: B&W price")
        CheckEq(fresh.PriceColor, 0.3D, "pc settings: color price")
        Check(fresh.IsConfigured, "pc settings: the new person's PrintBill knows the printer")
        CheckEq(fresh.UpdateRepo, UpdateCheck.DefaultRepo, "pc settings: the new person's update source is untouched")
        Check(fresh.UpdateAuto, "pc settings: the new person's update switch is untouched")
        CheckEq(fresh.SavedAtUtc, t0, "pc settings: the new person's settings carry the PC's save time")

        Dim byAddress As New AppSettings() With {.TargetMode = AppSettings.ModeIp, .TargetHost = "192.0.2.50", .TargetPort = 9100}
        Dim other As New AppSettings()
        Check(PcSettings.Apply(PcSettings.Format(byAddress, t0), other), "pc settings: an address is taken too")
        CheckEq(other.TargetDescription, "192.0.2.50:9100", "pc settings: address and port")

        ' Text that names no printer must never wipe a working setup.
        Dim working As New AppSettings() With {.TargetMode = AppSettings.ModeIp, .TargetHost = "192.0.2.7"}
        For Each bad In {"", "garbage", "target_mode=ip" & vbLf & "target_host=", "target_mode=printer" & vbLf & "target_printer=   ", PcSettings.Format(New AppSettings(), t0)}
            Check(Not PcSettings.Apply(bad, working), "pc settings: text without a printer is refused")
            Check(Not PcSettings.PcWins(bad, New AppSettings()), "pc settings: and never wins")
        Next
        CheckEq(working.TargetHost, "192.0.2.7", "pc settings: the working setup is untouched by bad text")

        ' Out-of-range values in the file fall back to what the person had.
        Dim odd As New AppSettings() With {.ListenPort = 9101, .TargetPort = 9100, .PriceBw = 0.1D}
        Check(PcSettings.Apply("target_mode=ip" & vbCrLf & "target_host=192.0.2.9" & vbCrLf & "target_port=99999" & vbCrLf & "listen_port=abc" & vbCrLf & "price_bw=50" & vbCrLf & "billing_queue=", odd), "pc settings: odd values")
        CheckEq(odd.TargetPort, 9100, "pc settings: an impossible port is ignored")
        CheckEq(odd.ListenPort, 9101, "pc settings: a port that is not a number is ignored")
        CheckEq(odd.PriceBw, 1D, "pc settings: a price above the limit is held to the limit")
        CheckEq(odd.BillingQueueName, "Billing Printer", "pc settings: an empty Billing Printer name is ignored")

        ' Which copy wins.
        Dim never As New AppSettings()
        Check(PcSettings.PcWins(text, never), "pc settings: a person who never chose a printer takes the PC's")
        Dim before As New AppSettings() With {.TargetMode = AppSettings.ModeIp, .TargetHost = "192.0.2.1"}
        Check(PcSettings.PcWins(text, before), "pc settings: settings from before save times were kept lose to the PC's")
        Dim older As New AppSettings() With {.TargetMode = AppSettings.ModeIp, .TargetHost = "192.0.2.1", .SavedAtUtc = t0.AddMinutes(-5)}
        Check(PcSettings.PcWins(text, older), "pc settings: the PC's later choice wins")
        Dim newer As New AppSettings() With {.TargetMode = AppSettings.ModeIp, .TargetHost = "192.0.2.1", .SavedAtUtc = t0.AddMinutes(5)}
        Check(Not PcSettings.PcWins(text, newer), "pc settings: a person's later change is kept")

        ' The files: one PC folder, two people with their own databases.
        Dim keepPath As String = SettingsIo.PcSettingsPath
        Try
            Dim pcDir As String = IO.Path.Combine(_tmp, "pc-shared")
            SettingsIo.PcSettingsPath = IO.Path.Combine(pcDir, "pc-settings.txt")
            Using first As New Store(IO.Path.Combine(_tmp, "pc-first.db")), second As New Store(IO.Path.Combine(_tmp, "pc-second.db"))
                Dim mine As AppSettings = SettingsIo.Load(first)
                Check(Not mine.IsConfigured, "pc settings: nothing chosen on a new PC")
                Check(SettingsIo.Save(first, mine), "pc settings: saving with no printer chosen is fine")
                Check(Not File.Exists(SettingsIo.PcSettingsPath), "pc settings: and writes no shared file")

                mine.TargetMode = AppSettings.ModePrinter
                mine.TargetPrinter = "Office LaserJet"
                mine.PriceColor = 0.4D
                Check(SettingsIo.Save(first, mine), "pc settings: the first person's choice is saved for the PC")
                Check(File.Exists(SettingsIo.PcSettingsPath), "pc settings: the shared file exists")
                Check(mine.SavedAtUtc > DateTime.MinValue, "pc settings: the save time is recorded")
                CheckEq(first.LoadSettings().SavedAtUtc, mine.SavedAtUtc, "pc settings: and kept in the person's database")

                Dim theirs As AppSettings = SettingsIo.Load(second)
                Check(theirs.IsConfigured, "pc settings: the second person's PrintBill knows the printer without being asked")
                CheckEq(theirs.TargetDescription, "Office LaserJet", "pc settings: the same printer")
                CheckEq(theirs.PriceColor, 0.4D, "pc settings: the same price")
                Check(Not second.LoadSettings().IsConfigured, "pc settings: loading does not write to the second person's database")

                ' The second person changes a price: everyone gets it.
                theirs.PriceColor = 0.45D
                Threading.Thread.Sleep(20)
                Check(SettingsIo.Save(second, theirs), "pc settings: the second person can change the PC's settings")
                CheckEq(SettingsIo.Load(first).PriceColor, 0.45D, "pc settings: the first person sees the change")

                ' The shared file cannot be written (it belongs to someone else): the person's own change still holds for them.
                SettingsIo.PcSettingsPath = IO.Path.Combine(pcDir, "pc-settings.txt", "cannot", "pc-settings.txt")
                theirs.PriceColor = 0.5D
                Check(Not SettingsIo.Save(second, theirs), "pc settings: a shared file that cannot be written is reported")
                SettingsIo.PcSettingsPath = IO.Path.Combine(pcDir, "pc-settings.txt")
                CheckEq(SettingsIo.Load(second).PriceColor, 0.5D, "pc settings: the person's later change is used for them")
                CheckEq(SettingsIo.Load(first).PriceColor, 0.45D, "pc settings: and the others keep the shared price")

                ' A damaged shared file is ignored.
                File.WriteAllText(SettingsIo.PcSettingsPath, "not a settings file")
                CheckEq(SettingsIo.Load(first).TargetDescription, "Office LaserJet", "pc settings: a damaged shared file is ignored")

                ' A PC set up before sharing existed gets its file from the person who has a working setup.
                File.Delete(SettingsIo.PcSettingsPath)
                SettingsIo.SharePcSettingsIfMissing(New AppSettings())
                Check(Not File.Exists(SettingsIo.PcSettingsPath), "pc settings: a person with no printer chosen shares nothing")
                SettingsIo.SharePcSettingsIfMissing(SettingsIo.Load(first))
                Check(File.Exists(SettingsIo.PcSettingsPath), "pc settings: a working setup is shared when the PC has none")
                Dim sharedBefore As String = File.ReadAllText(SettingsIo.PcSettingsPath)
                SettingsIo.SharePcSettingsIfMissing(New AppSettings() With {.TargetMode = AppSettings.ModeIp, .TargetHost = "192.0.2.99"})
                CheckEq(File.ReadAllText(SettingsIo.PcSettingsPath), sharedBefore, "pc settings: an existing shared file is never replaced that way")
            End Using
        Finally
            SettingsIo.PcSettingsPath = keepPath
        End Try

        ' Which printer to start on when the Billing Printer already exists.
        Dim candidates As New List(Of RealPrinter) From {
            New RealPrinter() With {.Name = "Front Office", .Driver = "HP Universal Printing PCL 6"},
            New RealPrinter() With {.Name = "Back Office", .Driver = "EPSON ET-4850 Series"}}
        CheckEq(PrinterChoice.SuggestFor(candidates, "epson et-4850 series"), "Back Office", "suggest: the one printer with the Billing Printer's driver")
        CheckEq(PrinterChoice.SuggestFor(candidates, "Canon Generic Plus"), "", "suggest: none uses that driver")
        CheckEq(PrinterChoice.SuggestFor(candidates, ""), "", "suggest: no Billing Printer yet")
        candidates.Add(New RealPrinter() With {.Name = "Spare", .Driver = "EPSON ET-4850 Series"})
        CheckEq(PrinterChoice.SuggestFor(candidates, "EPSON ET-4850 Series"), "", "suggest: two printers with that driver, so no guess")
    End Sub

    Private Sub TestPcSetupScript()
        Dim plain As String = PcSetupScript.CommandText("Billing Printer", "HP Universal Printing PCL 6", 9101)
        Check(plain.Contains("Add-PrinterPort -Name $portName -PrinterHostAddress '127.0.0.1' -PortNumber 9101"), "setup script: the port is this PC")
        Check(plain.Contains("-DriverName 'HP Universal Printing PCL 6' -PortName $portName"), "setup script: the printer uses the chosen driver")
        Check(Not plain.Contains("HKLM"), "setup script: without a program to copy, nothing is set up for everyone")

        Dim full As String = PcSetupScript.CommandText("Billing Printer", "O'Brien's Driver", 9101, "C:\Users\Pat O'Hara\AppData\Local\Programs\PrintBill\PrintBill.exe")
        Check(full.Contains("-DriverName 'O''Brien''s Driver'"), "setup script: a quote in the driver name is escaped")
        Check(full.Contains("$seedFrom = 'C:\Users\Pat O''Hara\AppData\Local\Programs\PrintBill\PrintBill.exe'"), "setup script: a quote in the program path is escaped")
        Check(full.Contains("Join-Path $env:ProgramFiles 'PrintBill'"), "setup script: the copy for everyone goes to Program Files")
        Check(full.Contains("HKLM:\Software\Microsoft\Windows\CurrentVersion\Run") AndAlso full.Contains(""" /seed')"), "setup script: Windows starts it at every sign-in with /seed")
        Check(full.Contains("icacls.exe $pcData /grant '*S-1-5-32-545:(OI)(CI)M'"), "setup script: every user may change the shared settings")
        Check(full.IndexOf("Add-Printer", StringComparison.Ordinal) < full.IndexOf("$seedNote = ''", StringComparison.Ordinal), "setup script: the printer comes first")
        Check(full.Contains("} catch { $seedNote = $_.Exception.Message }"), "setup script: a problem with the everyone part does not undo the printer")
        Dim remove As String = PcSetupScript.RemoveSeedText()
        Check(remove.Contains("Remove-ItemProperty -Path 'HKLM:\Software\Microsoft\Windows\CurrentVersion\Run' -Name 'PrintBill'"), "setup script: removal takes the sign-in entry away")
        Check(Not remove.Contains("Remove-Printer"), "setup script: removal leaves the Billing Printer alone")
    End Sub

    Private Function QJob(id As Integer, status As Integer, Optional document As String = "Trust.pdf", Optional owner As String = "Dana") As QueueJob
        Return New QueueJob() With {.JobId = id, .Status = status, .Document = document, .Owner = owner, .Submitted = New DateTime(2026, 12, 8, 15, 53, 0)}
    End Function

    Private Sub TestStuckJobs()
        ' What Windows' flags mean.
        CheckEq(PrintHealth.JobTrouble(QJob(1, 0)).Count, 0, "stuck: a waiting job is fine")
        CheckEq(PrintHealth.JobTrouble(QJob(1, PrintHealth.JobPrinting)).Count, 0, "stuck: a printing job is fine")
        CheckEq(PrintHealth.JobTrouble(QJob(1, PrintHealth.JobSpooling)).Count, 0, "stuck: a spooling job is fine")
        CheckEq(String.Join("; ", PrintHealth.JobTrouble(QJob(1, PrintHealth.JobPrinting Or PrintHealth.JobError))), "Windows could not deliver it", "stuck: printing with an error")
        CheckEq(String.Join("; ", PrintHealth.JobTrouble(QJob(1, PrintHealth.JobError Or PrintHealth.JobPaperOut))), "the printer is out of paper", "stuck: the specific reason replaces the general one")
        CheckEq(String.Join("; ", PrintHealth.JobTrouble(QJob(1, PrintHealth.JobOffline))), "the printer is offline", "stuck: offline")
        CheckEq(PrintHealth.JobTrouble(QJob(1, PrintHealth.JobError Or PrintHealth.JobDeleting)).Count, 0, "stuck: a job being deleted is not in trouble")
        CheckEq(PrintHealth.JobTrouble(QJob(1, PrintHealth.JobError Or PrintHealth.JobPrinted)).Count, 0, "stuck: a printed job is not in trouble")
        CheckEq(PrintHealth.JobStatusWords(QJob(1, PrintHealth.JobPrinting Or PrintHealth.JobError)), "printing, error", "stuck: status in Windows' words")
        CheckEq(PrintHealth.JobStatusWords(QJob(1, 0)), "waiting", "stuck: no flags reads as waiting")
        Dim withText As QueueJob = QJob(1, PrintHealth.JobError)
        withText.StatusText = "Load Letter"
        Check(PrintHealth.JobTrouble(withText).Contains("status text: Load Letter"), "stuck: the printer software's own words are passed on")

        CheckEq(PrintHealth.PrinterTrouble(0, False).Count, 0, "stuck: a ready printer")
        Check(PrintHealth.PrinterTrouble(PrintHealth.PrinterPaperOut Or PrintHealth.PrinterDoorOpen, False).Count = 2, "stuck: two printer conditions")
        Check(PrintHealth.PrinterTrouble(0, True)(0).Contains("Use Printer Offline"), "stuck: Use Printer Offline")
        CheckEq(String.Join("; ", PrintHealth.PrinterTrouble(PrintHealth.PrinterError, False)), "it reports an error", "stuck: a bare error flag")
        CheckEq(PrintHealth.PrinterTrouble(PrintHealth.PrinterTonerLow, False).Count, 0, "stuck: low toner does not stop printing")

        ' A job counts as stuck only after a minute of unbroken trouble.
        Dim tracker As New PrintHealth.StuckTracker() With {.AfterSeconds = 60}
        Dim t0 As New DateTime(2026, 12, 8, 15, 53, 0)
        Dim q As New QueueState() With {.Name = "Billing Printer", .Exists = True}
        q.Jobs.Add(QJob(20, PrintHealth.JobPrinting Or PrintHealth.JobError))
        q.Jobs.Add(QJob(22, 0))
        CheckEq(tracker.Observe(q, t0).Count, 0, "stuck: trouble just seen is not stuck yet")
        CheckEq(tracker.Observe(q, t0.AddSeconds(59)).Count, 0, "stuck: 59 seconds is not stuck yet")
        Dim stuck As List(Of StuckJob) = tracker.Observe(q, t0.AddSeconds(60))
        CheckEq(stuck.Count, 1, "stuck: after a minute the job is stuck")
        CheckEq(stuck(0).Job.JobId, 20, "stuck: the job in trouble, not the one waiting behind it")
        Check(stuck(0).IsNew, "stuck: reported as new the first time")
        CheckEq(stuck(0).Since, t0, "stuck: since when")
        Check(Not tracker.Observe(q, t0.AddSeconds(80))(0).IsNew, "stuck: not new the second time")

        ' It recovers for a moment: the clock starts again.
        q.Jobs(0).Status = PrintHealth.JobPrinting
        CheckEq(tracker.Observe(q, t0.AddSeconds(90)).Count, 0, "stuck: a job that recovers is no longer stuck")
        q.Jobs(0).Status = PrintHealth.JobPrinting Or PrintHealth.JobError
        CheckEq(tracker.Observe(q, t0.AddSeconds(100)).Count, 0, "stuck: trouble after a recovery starts from zero")
        Dim again As List(Of StuckJob) = tracker.Observe(q, t0.AddSeconds(161))
        Check(again.Count = 1 AndAlso again(0).IsNew, "stuck: and is reported as new again after another minute")

        ' The job leaves the queue.
        q.Jobs.RemoveAt(0)
        CheckEq(tracker.Observe(q, t0.AddSeconds(170)).Count, 0, "stuck: a job that has gone is forgotten")

        ' A paused printer holds up everything waiting in it; two queues are kept apart.
        Dim real As New QueueState() With {.Name = "Office LaserJet", .Exists = True, .Status = PrintHealth.PrinterPaused}
        real.Jobs.Add(QJob(20, 0, "Letter.docx"))
        real.Jobs.Add(QJob(31, PrintHealth.JobSpooling, "Still arriving.docx"))
        tracker.Observe(real, t0)
        Dim held As List(Of StuckJob) = tracker.Observe(real, t0.AddSeconds(61))
        CheckEq(held.Count, 1, "stuck: a job waiting in a paused printer is stuck; one still spooling is not")
        Check(held(0).Reasons(0).Contains("paused"), "stuck: and the reason is the printer's")
        CheckEq(held(0).Queue, "Office LaserJet", "stuck: which queue")
        CheckEq(tracker.Observe(New QueueState() With {.Name = "Office LaserJet", .Exists = False}, t0.AddSeconds(70)).Count, 0, "stuck: a printer that is gone has no stuck jobs")
        CheckEq(PrintHealth.JobsInTrouble(real).Count, 1, "stuck: jobs in trouble right now")
        CheckEq(PrintHealth.JobsInTrouble(Nothing).Count, 0, "stuck: no queue, no trouble")
    End Sub

    Private Sub TestSnmp()
        ' The question, byte for byte (SNMP v1 get, community public, request 1, sysDescr.0).
        Dim q As Byte() = PrintHealth.SnmpGet("public", 1, PrintHealth.OidDescription)
        CheckEq(BitConverter.ToString(q), "30-26-02-01-00-04-06-70-75-62-6C-69-63-A0-19-02-01-01-02-01-00-02-01-00-30-0E-30-0C-06-08-2B-06-01-02-01-01-01-00-05-00", "snmp: the question is well formed")
        Dim big As Byte() = PrintHealth.SnmpGet("public", 70000, PrintHealth.OidErrorState)
        Check(BitConverter.ToString(big).Contains("02-03-01-11-70"), "snmp: a large request number is encoded in three bytes")
        Check(BitConverter.ToString(big).Contains("06-0B-2B-06-01-02-01-19-03-05-01-02-01"), "snmp: the printer error-state value is asked for")
        Check(BitConverter.ToString(PrintHealth.SnmpGet("public", 200, PrintHealth.OidDescription)).Contains("02-02-00-C8"), "snmp: a request number with the top bit set stays positive")

        ' Answers: text, a number, flags, "no such value".
        Dim text As Byte() = {&H30, &H2E, &H2, &H1, &H0, &H4, &H6, &H70, &H75, &H62, &H6C, &H69, &H63, &HA2, &H21, &H2, &H1, &H1, &H2, &H1, &H0, &H2, &H1, &H0,
                              &H30, &H16, &H30, &H14, &H6, &H8, &H2B, &H6, &H1, &H2, &H1, &H1, &H1, &H0, &H4, &H8, &H48, &H50, &H20, &H4C, &H61, &H73, &H65, &H72}
        Dim r As PrintHealth.SnmpReply = PrintHealth.SnmpParse(text)
        Check(r IsNot Nothing, "snmp: a text answer is understood")
        CheckEq(r.RequestId, 1, "snmp: request number")
        CheckEq(r.Oid, PrintHealth.OidDescription, "snmp: which value")
        CheckEq(r.Text, "HP Laser", "snmp: the text")
        Check(r.HasValue AndAlso Not r.IsNumber, "snmp: it is a value, not a number")

        Dim number As Byte() = {&H30, &H29, &H2, &H1, &H0, &H4, &H6, &H70, &H75, &H62, &H6C, &H69, &H63, &HA2, &H1C, &H2, &H1, &H7, &H2, &H1, &H0, &H2, &H1, &H0,
                                &H30, &H11, &H30, &HF, &H6, &HA, &H2B, &H6, &H1, &H2, &H1, &H19, &H3, &H5, &H1, &H1, &H2, &H1, &H4}
        ' (The value above is 1.3.6.1.2.1.25.3.5.1.1 without the last ".1": still a number answer.)
        r = PrintHealth.SnmpParse(number)
        Check(r IsNot Nothing AndAlso r.IsNumber AndAlso r.Number = 4, "snmp: a number answer")
        CheckEq(r.RequestId, 7, "snmp: its request number")

        Dim noSuch As Byte() = {&H30, &H26, &H2, &H1, &H0, &H4, &H6, &H70, &H75, &H62, &H6C, &H69, &H63, &HA2, &H19, &H2, &H1, &H1, &H2, &H1, &H2, &H2, &H1, &H1,
                                &H30, &HE, &H30, &HC, &H6, &H8, &H2B, &H6, &H1, &H2, &H1, &H1, &H1, &H0, &H5, &H0}
        r = PrintHealth.SnmpParse(noSuch)
        Check(r IsNot Nothing AndAlso Not r.HasValue AndAlso r.ErrorStatus = 2, "snmp: 'no such value' is understood and is not a value")

        Check(PrintHealth.SnmpParse(Nothing) Is Nothing, "snmp: nothing in, nothing out")
        Check(PrintHealth.SnmpParse(New Byte() {1, 2, 3}) Is Nothing, "snmp: three stray bytes are not an answer")
        Check(PrintHealth.SnmpParse(q) Is Nothing, "snmp: a question is not an answer")
        Dim cut(19) As Byte
        Array.Copy(text, cut, 20)
        Check(PrintHealth.SnmpParse(cut) Is Nothing, "snmp: an answer that was cut short is refused, not half read")
        Dim rnd As New Random(11)
        For i As Integer = 1 To 300
            Dim junk(rnd.Next(1, 80)) As Byte
            rnd.NextBytes(junk)
            If i Mod 2 = 0 Then junk(0) = &H30
            PrintHealth.SnmpParse(junk)
        Next
        Check(True, "snmp: 300 random packets do not crash the reader")

        ' The printer's flags.
        Dim problems As New List(Of String)()
        Dim warnings As New List(Of String)()
        PrintHealth.DescribeErrorState(New Byte() {&H40}, problems, warnings)
        CheckEq(String.Join(";", problems), "out of paper", "snmp: out of paper")
        CheckEq(warnings.Count, 0, "snmp: and nothing else")
        problems.Clear()
        PrintHealth.DescribeErrorState(New Byte() {&H2C, &H0}, problems, warnings)
        CheckEq(String.Join(";", problems), "a door or cover is open;paper jam", "snmp: door open and jam")
        CheckEq(String.Join(";", warnings), "toner or ink is low", "snmp: low toner is a note, not a stop")
        problems.Clear()
        warnings.Clear()
        PrintHealth.DescribeErrorState(New Byte() {&H0, &H4}, problems, warnings)
        CheckEq(String.Join(";", warnings), "a paper tray is empty", "snmp: second byte, an empty tray")
        CheckEq(problems.Count, 0, "snmp: one empty tray is not a stop")
        PrintHealth.DescribeErrorState(New Byte() {}, problems, warnings)
        PrintHealth.DescribeErrorState(Nothing, problems, warnings)
        PrintHealth.DescribeErrorState(New Byte() {0, 0, &HFF, &HFF}, problems, warnings)
        CheckEq(problems.Count, 0, "snmp: no flags, and flags beyond the known ones, mean no problem")

        CheckEq(PrintHealth.PrinterStateWords(3, 2), "idle", "snmp: idle")
        CheckEq(PrintHealth.PrinterStateWords(4, 2), "printing", "snmp: printing")
        CheckEq(PrintHealth.PrinterStateWords(1, 5), "down", "snmp: down")
        CheckEq(PrintHealth.PrinterStateWords(0, 0), "", "snmp: it did not say")
    End Sub

    Private Function Facts() As HealthFacts
        Dim f As New HealthFacts() With {
            .Version = "1.7.99", .UserName = "Dana", .Computer = "FRONTDESK", .CheckedAt = New DateTime(2026, 12, 8, 16, 0, 0),
            .ListenerRunning = True, .ListenPort = 9101, .Configured = True, .TargetDescription = "192.168.1.50:9100",
            .BillingName = "Billing Printer", .ForEveryone = True,
            .Billing = New QueueState() With {.Name = "Billing Printer", .Exists = True, .Driver = "HP Universal Printing PCL 6", .Port = "PrintBill_9101", .SpoolsWholeJobFirst = True},
            .BillingPort = New PortTarget() With {.IsTcpIp = True, .Host = "127.0.0.1", .Number = 9101, .IsRaw = True, .SnmpEnabled = False},
            .Printer = New PrinterAnswer() With {.Host = "192.168.1.50", .Port = 9100, .Reachable = True, .ConnectMs = 12, .Answered = True, .PrinterState = 3, .DeviceState = 2, .Description = "HP LaserJet"}}
        Return f
    End Function

    Private Function Titles(findings As List(Of HealthFinding), level As HealthLevel) As String
        Return String.Join(" | ", findings.Where(Function(x) x.Level = level).Select(Function(x) x.Title))
    End Function

    ''' <summary>"The port is in use" said in words a person can act on.</summary>
    Private Sub TestPortHolder()
        Dim nobody As String() = PrintHealth.DescribePortHolder(9101, Nothing)
        Check(nobody(0) = "" AndAlso nobody(1) = "", "port holder: nothing is claimed when it is not known who has the port")

        Dim other As String() = PrintHealth.DescribePortHolder(9101, New PortHolderInfo() With {.ProcessId = 4120, .ProcessName = "PrintBill", .SessionId = 2, .UserName = "Dana", .SamePerson = False})
        Check(other(0).StartsWith("Dana is also signed in to this PC") AndAlso other(0).Contains("on Dana's screen, not here"), "port holder: another person's PrintBill is named as that - " & other(0))
        Check(other(1).Contains("once Dana signs out of Windows") AndAlso Not other(1).Contains("change the port"), "port holder: and the advice is to sign out, not to change the port - " & other(1))

        Dim unnamed As String() = PrintHealth.DescribePortHolder(9101, New PortHolderInfo() With {.ProcessId = 4120, .ProcessName = "PrintBill", .SessionId = 2, .UserName = "", .SamePerson = False})
        Check(unnamed(0).StartsWith("Another person is also signed in to this PC") AndAlso unnamed(1).Contains("once the other person signs out"), "port holder: also when Windows does not say who it is - " & unnamed(0))

        Dim own As String() = PrintHealth.DescribePortHolder(9101, New PortHolderInfo() With {.ProcessId = 77, .ProcessName = "PrintBill", .SessionId = 1, .UserName = "pat", .SamePerson = True})
        Check(own(0) = "Another copy of PrintBill (process 77) is holding port 9101." AndAlso own(1).StartsWith("Stop PrintBill from its icon"), "port holder: a second copy of one's own - " & own(0))

        Dim program As String() = PrintHealth.DescribePortHolder(9101, New PortHolderInfo() With {.ProcessId = 900, .ProcessName = "someserver", .SessionId = 0, .UserName = "SYSTEM", .SamePerson = False})
        Check(program(0) = "Port 9101 on this PC is in use by the program ""someserver"" (process 900)." AndAlso program(1).Contains("Close that program"), "port holder: another program is named - " & program(0))

        Dim ended As String() = PrintHealth.DescribePortHolder(9101, New PortHolderInfo() With {.ProcessId = 24976})
        Check(ended(0) = "Port 9101 on this PC is still held by a program that has ended (process 24976)." AndAlso ended(1).Contains("restart this PC"), "port holder: a program that has ended - " & ended(0))

        ' Check Printing uses it.
        Dim facts As New HealthFacts() With {.ListenerRunning = False, .ListenPort = 9101, .ListenerProblem = "Port 9101 on this PC is already in use by another program (x).",
                                              .PortHolder = New PortHolderInfo() With {.ProcessId = 4120, .ProcessName = "PrintBill", .SessionId = 2, .UserName = "Dana", .SamePerson = False},
                                              .CheckedAt = DateTime.Now, .BillingName = "Billing Printer"}
        Dim finding As HealthFinding = PrintHealth.Evaluate(facts).First(Function(x) x.Title = "PrintBill cannot receive print jobs")
        Check(finding.Detail.StartsWith("Dana is also signed in") AndAlso finding.Fix.Contains("signs out of Windows"), "port holder: Check Printing says who has the port and how it clears - " & finding.Detail)
        facts.PortHolder = Nothing
        finding = PrintHealth.Evaluate(facts).First(Function(x) x.Title = "PrintBill cannot receive print jobs")
        Check(finding.Detail.StartsWith("Port 9101 on this PC is already in use") AndAlso finding.Fix.Contains("close the other program"), "port holder: and falls back to the plain message when that is not known")
    End Sub

    Private Sub TestHealth()
        ' Everything in order.
        Dim f As HealthFacts = Facts()
        Dim r As List(Of HealthFinding) = PrintHealth.Evaluate(f)
        CheckEq(Titles(r, HealthLevel.Problem), "", "health: nothing wrong on a healthy PC")
        CheckEq(Titles(r, HealthLevel.Warning), "", "health: and nothing to note")
        CheckEq(PrintHealth.Headline(r), "No problems found. Printing should work.", "health: headline when all is well")
        Check(Titles(r, HealthLevel.Ok).Contains("The printer says it is ready (idle)"), "health: the printer's own word is shown")

        ' The case from the office: somebody else's PrintBill, nobody listening, jobs stuck.
        f = Facts()
        f.ListenerRunning = False
        f.ListenerProblem = "Port 9101 on this PC is already in use by another program."
        f.Billing.Jobs.Add(QJob(20, PrintHealth.JobPrinting Or PrintHealth.JobError, "12.8.2026 Living Revocable Trust.pdf", "Dana Reyes"))
        f.Billing.Jobs.Add(QJob(22, 0, "12.8.2026 Living Revocable Trust.pdf", "Dana Reyes"))
        r = PrintHealth.Evaluate(f)
        Check(Titles(r, HealthLevel.Problem).Contains("PrintBill cannot receive print jobs"), "health: not receiving is a problem")
        Check(Titles(r, HealthLevel.Problem).Contains("1 document sent to ""Billing Printer"" is stuck in its queue"), "health: the stuck job is counted (the one behind it is not)")
        Dim stuckFinding As HealthFinding = r.First(Function(x) x.Title.Contains("stuck in its queue"))
        Check(stuckFinding.Detail.Contains("PrintBill is not receiving"), "health: and the reason given is the real one")
        Check(stuckFinding.Detail.Contains("Living Revocable Trust.pdf, printed by Dana Reyes 7 minutes ago - Windows says: printing, error"), "health: document, who, when and Windows' words")
        Check(PrintHealth.Headline(r).StartsWith("PrintBill cannot receive print jobs (and 1 more problem)"), "health: headline names the first problem and counts the rest")

        ' Stuck although PrintBill is listening.
        f = Facts()
        f.Billing.Jobs.Add(QJob(20, PrintHealth.JobError))
        r = PrintHealth.Evaluate(f)
        Check(r.First(Function(x) x.Title.Contains("stuck in its queue")).Detail.Contains("although PrintBill is listening"), "health: stuck with PrintBill listening says so")

        ' Billing Printer problems.
        f = Facts()
        f.Billing = New QueueState() With {.Name = "Billing Printer", .Exists = False}
        Check(Titles(PrintHealth.Evaluate(f), HealthLevel.Problem).Contains("This PC has no printer named ""Billing Printer"""), "health: no Billing Printer")
        f = Facts()
        f.BillingPort.Number = 9100
        Check(Titles(PrintHealth.Evaluate(f), HealthLevel.Problem).Contains("does not send its jobs to PrintBill"), "health: port number is not PrintBill's")
        f = Facts()
        f.BillingPort.Host = "192.168.1.50"
        Check(Titles(PrintHealth.Evaluate(f), HealthLevel.Problem).Contains("does not send its jobs to PrintBill"), "health: port points at another machine")
        f = Facts()
        f.BillingPort = New PortTarget() With {.IsTcpIp = False}
        f.Billing.Port = "USB001"
        Check(PrintHealth.Evaluate(f).First(Function(x) x.Level = HealthLevel.Problem).Detail.Contains("USB001"), "health: a port of another kind is named")
        f = Facts()
        f.Billing.Status = PrintHealth.PrinterPaused
        Check(Titles(PrintHealth.Evaluate(f), HealthLevel.Problem).Contains("is held up in Windows: it is paused in Windows"), "health: paused Billing Printer")
        f = Facts()
        f.Billing.WorkOffline = True
        Check(Titles(PrintHealth.Evaluate(f), HealthLevel.Problem).Contains("Use Printer Offline"), "health: Billing Printer set to work offline")
        f = Facts()
        f.BillingPort.SnmpEnabled = True
        f.Billing.SpoolsWholeJobFirst = False
        r = PrintHealth.Evaluate(f)
        CheckEq(r.Where(Function(x) x.Level = HealthLevel.Warning).Count(), 2, "health: status queries on and spooling off are notes")
        CheckEq(Titles(r, HealthLevel.Problem), "", "health: but not problems")
        Check(PrintHealth.Headline(r).StartsWith("Printing works. Worth knowing:"), "health: headline for notes only")
        f = Facts()
        f.ForEveryone = False
        Check(Titles(PrintHealth.Evaluate(f), HealthLevel.Warning).Contains("PrintBill is set up for Dana only on this PC"), "health: not set up for everyone")

        ' No printer chosen.
        f = Facts()
        f.Configured = False
        r = PrintHealth.Evaluate(f)
        Check(Titles(r, HealthLevel.Problem).Contains("has not been told which printer"), "health: no printer chosen")
        Check(Not r.Any(Function(x) x.Title.Contains("192.168.1.50")), "health: and then nothing is said about a printer")

        ' The printer by address.
        f = Facts()
        f.Printer = New PrinterAnswer() With {.Host = "192.168.1.50", .Port = 9100, .Reachable = False, .ConnectProblem = "It did not answer within 4 seconds."}
        r = PrintHealth.Evaluate(f)
        Check(Titles(r, HealthLevel.Problem).Contains("The printer at 192.168.1.50 does not answer"), "health: printer unreachable")
        Check(r.First(Function(x) x.Level = HealthLevel.Problem).Fix.Contains("switched on"), "health: with what to check")
        Check(Titles(r, HealthLevel.Info).Contains("did not answer the status question"), "health: no status answer is information, not a fault")
        f = Facts()
        f.Printer.Problems.Add("out of paper")
        f.Printer.Warnings.Add("toner or ink is low")
        f.Printer.Display = "LOAD TRAY 2"
        r = PrintHealth.Evaluate(f)
        Check(Titles(r, HealthLevel.Problem).Contains("The printer says: out of paper"), "health: the printer's own reason")
        Check(r.First(Function(x) x.Level = HealthLevel.Problem).Detail.Contains("LOAD TRAY 2"), "health: with what its screen shows")
        Check(Titles(r, HealthLevel.Warning).Contains("The printer also notes: toner or ink is low"), "health: and its notes")
        f = Facts()
        f.Printer.Answered = False
        r = PrintHealth.Evaluate(f)
        CheckEq(Titles(r, HealthLevel.Problem), "", "health: a printer that prints but keeps quiet about status is not a problem")
        f = Facts()
        f.Printer.Port = 515
        Check(Titles(PrintHealth.Evaluate(f), HealthLevel.Ok).Contains("192.168.1.50:515"), "health: an unusual port is shown")
        f = Facts()
        f.Printer.Reachable = False
        f.Printer.ConnectProblem = "It refused the connection."
        Check(PrintHealth.Evaluate(f).First(Function(x) x.Level = HealthLevel.Problem).Fix.Contains("own screen"), "health: on the network but refusing jobs gets different advice")

        ' The printer through its Windows entry.
        f = Facts()
        f.TargetIsWindowsPrinter = True
        f.TargetDescription = "ET-4850 Series(Network)"
        f.Printer = Nothing
        f.Target = New QueueState() With {.Name = "ET-4850 Series(Network)", .Exists = True, .Port = "EP37D06B:ET-4850 SERIES"}
        r = PrintHealth.Evaluate(f)
        CheckEq(Titles(r, HealthLevel.Problem), "", "health: a Windows printer with nothing wrong")
        Check(Titles(r, HealthLevel.Info).Contains("The printer itself could not be asked"), "health: no address to ask at is said plainly")
        f.Target.Status = PrintHealth.PrinterOffline
        f.Target.Jobs.Add(QJob(40, PrintHealth.JobError Or PrintHealth.JobOffline, "Letter.docx", "Dana"))
        r = PrintHealth.Evaluate(f)
        Check(Titles(r, HealthLevel.Problem).Contains("Windows reports a problem with ""ET-4850 Series(Network)"": it is offline"), "health: Windows printer offline")
        Check(Titles(r, HealthLevel.Problem).Contains("1 document sent to ""ET-4850 Series(Network)"" has not printed"), "health: and its stuck job")
        f.Target = New QueueState() With {.Name = "ET-4850 Series(Network)", .Exists = False}
        Check(Titles(PrintHealth.Evaluate(f), HealthLevel.Problem).Contains("Windows has no printer named ""ET-4850 Series(Network)"" for Dana"), "health: the Windows printer is missing for this person")

        ' The report.
        f = Facts()
        f.Billing.Jobs.Add(QJob(20, PrintHealth.JobError, "Trust.pdf", "Dana"))
        f.LastReceiveProblem = "A print job stopped arriving part-way and was dropped."
        Dim report As String = PrintHealth.ReportText(f, PrintHealth.Evaluate(f))
        Check(report.StartsWith("PrintBill 1.7.99 printing check, 2026-12-08 16:00:00"), "health: the report starts with version and time")
        Check(report.Contains("PC FRONTDESK, signed in as Dana"), "health: the report says which PC and who")
        Check(report.Contains("[PROBLEM] 1 document sent to ""Billing Printer"" is stuck in its queue"), "health: the report marks problems")
        Check(report.Contains("    What to do: "), "health: the report says what to do")
        Check(report.Contains("[NOTE] A job did not arrive in one piece"), "health: the report carries the last receive problem")
        Check(report.Contains("[OK] The printer at 192.168.1.50 is switched on and answers"), "health: the report lists what is fine too")

        CheckEq(PrintHealth.Ago(New DateTime(2026, 12, 8, 15, 59, 40), f.CheckedAt), "just now", "health: just now")
        CheckEq(PrintHealth.Ago(New DateTime(2026, 12, 8, 15, 53, 0), f.CheckedAt), "7 minutes ago", "health: minutes ago")
        CheckEq(PrintHealth.Ago(New DateTime(2026, 12, 8, 13, 0, 0), f.CheckedAt), "3 hours ago", "health: hours ago")
        CheckEq(PrintHealth.Ago(New DateTime(2026, 12, 5, 9, 5, 0), f.CheckedAt), "on Dec 5 at 9:05 AM", "health: days ago")
        CheckEq(PrintHealth.CountOf(1, "document"), "1 document", "health: one")
        CheckEq(PrintHealth.CountOf(3, "document"), "3 documents", "health: several")
    End Sub

    ''' <summary>A stand-in printer on this machine: a printing port that takes connections, and a status port that answers.</summary>
    Private Sub TestPrinterProbe()
        Dim keepPort As Integer = PrinterProbe.SnmpPort
        Dim printing As New Net.Sockets.TcpListener(Net.IPAddress.Loopback, 0)
        printing.Start()
        Dim printPort As Integer = DirectCast(printing.LocalEndpoint, Net.IPEndPoint).Port
        Dim status As New Net.Sockets.UdpClient(New Net.IPEndPoint(Net.IPAddress.Loopback, 0))
        Dim statusPort As Integer = DirectCast(status.Client.LocalEndPoint, Net.IPEndPoint).Port
        Dim flags As Byte() = {&H40, &H0}
        Dim answering As Boolean = True
        Dim stopNow As Boolean = False
        Dim responder As New Threading.Thread(
            Sub()
                status.Client.ReceiveTimeout = 200
                Do Until stopNow
                    Try
                        Dim from As Net.IPEndPoint = Nothing
                        Dim data As Byte() = status.Receive(from)
                        If Not answering Then Continue Do
                        ' Find which value was asked for by the request number the probe uses.
                        Dim id As Integer = data(17)
                        Dim reply As Byte() = Nothing
                        Select Case id
                            Case 101 : reply = PrintHealth.SnmpAnswer(id, PrintHealth.OidDescription, &H4, Text.Encoding.ASCII.GetBytes("Stand-in LaserJet 4000"))
                            Case 102 : reply = PrintHealth.SnmpAnswer(id, PrintHealth.OidDeviceStatus, &H2, New Byte() {3})
                            Case 103 : reply = PrintHealth.SnmpAnswer(id, PrintHealth.OidPrinterStatus, &H2, New Byte() {3})
                            Case 104 : reply = PrintHealth.SnmpAnswer(id, PrintHealth.OidErrorState, &H4, flags)
                            Case 105 : reply = PrintHealth.SnmpAnswer(id, PrintHealth.OidDisplay, &H4, Text.Encoding.ASCII.GetBytes("LOAD TRAY 2" & vbCrLf))
                        End Select
                        If reply IsNot Nothing Then status.Send(reply, reply.Length, from)
                    Catch
                    End Try
                Loop
            End Sub)
        responder.IsBackground = True
        responder.Start()
        Try
            PrinterProbe.SnmpPort = statusPort

            ' Request numbers sit where the stand-in looks for them.
            CheckEq(CInt(PrintHealth.SnmpGet("public", 104, PrintHealth.OidErrorState)(17)), 104, "probe: the stand-in reads the request number from the right place")

            Dim a As PrinterAnswer = PrinterProbe.Ask("127.0.0.1", printPort, 2000, 1500)
            Check(a.Reachable, "probe: the printing port takes a connection")
            Check(a.Answered, "probe: the printer answers the status question")
            CheckEq(a.Description, "Stand-in LaserJet 4000", "probe: what it calls itself")
            CheckEq(String.Join(";", a.Problems), "out of paper", "probe: it says it is out of paper")
            CheckEq(a.Display, "LOAD TRAY 2", "probe: what its screen shows, tidied")
            CheckEq(a.PrinterState, 3, "probe: printer state")
            CheckEq(a.DeviceState, 3, "probe: device state")
            CheckEq(PrinterProbe.ReasonSentence(a), "The printer says: out of paper. Its screen shows: LOAD TRAY 2.", "probe: the reason in one sentence")

            flags = New Byte() {&H0, &H0}
            a = PrinterProbe.Ask("127.0.0.1", printPort, 2000, 1500)
            CheckEq(a.Problems.Count, 0, "probe: no flags, no problems")
            CheckEq(PrinterProbe.ReasonSentence(a), "The printer itself reports no paper, toner or door problem.", "probe: ready, in one sentence")

            ' The printing port is closed but the printer still answers status.
            printing.Stop()
            a = PrinterProbe.Ask("127.0.0.1", printPort, 2000, 1500)
            Check(Not a.Reachable AndAlso a.Answered, "probe: on the network but not taking print jobs")
            Check(a.ConnectProblem.Length > 0, "probe: with a reason for the connection")
            Check(PrinterProbe.ReasonSentence(a).StartsWith("The printer is on the network but is not accepting print jobs"), "probe: said in one sentence")

            ' Nothing answers at all.
            answering = False
            Dim watch As Diagnostics.Stopwatch = Diagnostics.Stopwatch.StartNew()
            a = PrinterProbe.Ask("127.0.0.1", printPort, 1500, 700)
            Check(Not a.Reachable AndAlso Not a.Answered, "probe: nothing answers")
            Check(watch.ElapsedMilliseconds < 4000, "probe: and that is found out within a few seconds (" & watch.ElapsedMilliseconds.ToString() & " ms)")
            ' This machine is on, so the closed port turns the connection away at once: something is there, but it takes no print jobs.
            Check(a.Refused, "probe: a closed port on a machine that is switched on is 'refused', not 'nothing there'")
            Check(PrinterProbe.ReasonSentence(a).StartsWith("Something is switched on at that address but does not take print jobs"), "probe: said plainly")
            Dim silent As New PrinterAnswer() With {.Host = "192.0.2.50", .Port = 9100, .ConnectProblem = "It did not answer within 4 seconds."}
            Check(PrinterProbe.ReasonSentence(silent).StartsWith("Nothing answers at that address at all"), "probe: silence is said plainly too")
            Dim refusedFacts As HealthFacts = Facts()
            refusedFacts.Printer = a
            Check(PrintHealth.Evaluate(refusedFacts).First(Function(x) x.Level = HealthLevel.Problem).Fix.Contains("address may have changed"), "probe: and the advice for a refused connection is about the address")

            a = PrinterProbe.Ask("", 9100)
            Check(Not a.Reachable AndAlso a.ConnectProblem = "No address has been set.", "probe: no address")
            a = PrinterProbe.Ask("no-such-printer.invalid", 9100, 1500, 500)
            Check(Not a.Reachable AndAlso Not a.Answered, "probe: a name that does not exist")
            CheckEq(PrinterProbe.ReasonSentence(Nothing), "", "probe: no answer object, no sentence")
        Finally
            stopNow = True
            PrinterProbe.SnmpPort = keepPort
            Try
                printing.Stop()
            Catch
            End Try
            responder.Join(1000)
            status.Close()
        End Try

        ' The stuck-job time travels with the PC's settings and the unattended setup.
        Dim s As New AppSettings() With {.TargetMode = AppSettings.ModeIp, .TargetHost = "192.0.2.5", .StuckClearMinutes = 45}
        Dim other As New AppSettings()
        CheckEq(other.StuckClearMinutes, 30, "stuck time: 30 minutes unless changed")
        Check(PcSettings.Apply(PcSettings.Format(s, DateTime.UtcNow), other), "stuck time: shared with the PC")
        CheckEq(other.StuckClearMinutes, 45, "stuck time: taken by the next person")
        other.StuckClearMinutes = 30
        PcSettings.Apply("target_mode=ip" & vbLf & "target_host=192.0.2.5" & vbLf & "stuck_clear_minutes=-4", other)
        CheckEq(other.StuckClearMinutes, 30, "stuck time: a negative value in the file is ignored")
        Using store As New Store(IO.Path.Combine(_tmp, "stucktime.db"))
            s.StuckClearMinutes = 0
            store.SaveSettings(s)
            CheckEq(store.LoadSettings().StuckClearMinutes, 0, "stuck time: 'never' is kept")
        End Using
        Dim o As SetupOptions = SetupOptions.Parse({"/install", "/clearstuck:5"})
        CheckEq(o.Errors.Count, 0, "stuck time: /clearstuck:5 is accepted")
        o.ApplyTo(other)
        CheckEq(other.StuckClearMinutes, 5, "stuck time: and applied")
        Check(SetupOptions.Parse({"/install", "/clearstuck:soon"}).Errors.Count = 1, "stuck time: /clearstuck:soon is refused")
        Check(SetupOptions.Parse({"/install", "/clearstuck:99999"}).Errors.Count = 1, "stuck time: more than a day is refused")
    End Sub

    Private Sub TestSentJobs()
        Dim now As New DateTime(2026, 12, 8, 16, 0, 0)
        Dim list As New SentJobList()
        list.Add("Office LaserJet", 41, "Letter to client.docx", 7, now.AddMinutes(-3))
        list.Add("Office LaserJet", 42, "Name with a" & vbTab & "tab.pdf", 8, now.AddMinutes(-2))
        list.Add("Office LaserJet", 0, "No job number.docx", 9, now)
        list.Add("", 43, "No printer.docx", 10, now)
        CheckEq(list.Count, 2, "sent jobs: entries without a job number or printer are not kept")
        Check(list.Find("office laserjet", 41, "Letter to client.docx") IsNot Nothing, "sent jobs: found by printer (any letter case), number and document")
        CheckEq(list.Find("Office LaserJet", 41, "Letter to client.docx").RecordId, 7L, "sent jobs: with its print log record")
        Check(list.Find("Office LaserJet", 41, "Something else.docx") Is Nothing, "sent jobs: the same number with another document is not PrintBill's job")
        Check(list.Find("Back Office", 41, "Letter to client.docx") Is Nothing, "sent jobs: the same number on another printer is not it either")
        Check(list.Find("Office LaserJet", 99, "Letter to client.docx") Is Nothing, "sent jobs: a job PrintBill never sent")

        ' Through the file and back.
        Dim again As SentJobList = SentJobList.Parse(list.ToText(), now)
        CheckEq(again.Count, 2, "sent jobs: both survive a restart")
        CheckEq(again.Find("Office LaserJet", 42, "Name with a tab.pdf").RecordId, 8L, "sent jobs: a tab in a name does not break the file")
        CheckEq(again.Find("Office LaserJet", 41, "Letter to client.docx").SentAt, now.AddMinutes(-3), "sent jobs: the time is kept")

        ' Windows reuses job numbers: the newer entry replaces the older, and old entries are dropped.
        list.Add("Office LaserJet", 41, "A later document.docx", 12, now)
        Check(list.Find("Office LaserJet", 41, "Letter to client.docx") Is Nothing, "sent jobs: a reused job number forgets the earlier document")
        CheckEq(list.Find("Office LaserJet", 41, "A later document.docx").RecordId, 12L, "sent jobs: and remembers the later one")
        Dim old As New SentJobList()
        old.Add("Office LaserJet", 5, "Last week.docx", 1, now.AddDays(-4))
        CheckEq(SentJobList.Parse(old.ToText(), now).Count, 0, "sent jobs: an entry from days ago is dropped on reading")
        list.Remove(list.Find("Office LaserJet", 42, "Name with a tab.pdf"))
        CheckEq(list.Count, 1, "sent jobs: removed once dealt with")

        CheckEq(SentJobList.Parse(Nothing, now).Count, 0, "sent jobs: no file")
        CheckEq(SentJobList.Parse("garbage" & vbLf & "1" & vbTab & "2" & vbLf & "x" & vbTab & "1" & vbTab & "1" & vbTab & "P" & vbTab & "D" & vbLf &
                                  "7" & vbTab & "3" & vbTab & now.Ticks.ToString() & vbTab & "P" & vbTab & "Good.docx" & vbCrLf, now).Count, 1, "sent jobs: damaged lines are skipped, good ones kept")
        Dim many As New SentJobList()
        For i As Integer = 1 To SentJobList.MaxEntries + 50
            many.Add("P", i, "d", i, now)
        Next
        CheckEq(many.Count, SentJobList.MaxEntries, "sent jobs: the list does not grow without end")
        Check(many.Find("P", SentJobList.MaxEntries + 50, "d") IsNot Nothing AndAlso many.Find("P", 1, "d") Is Nothing, "sent jobs: the newest are the ones kept")
    End Sub

    ' ------------------------------------------------------------ office billing

    ''' <summary>
    ''' Stands in for the office's GitHub repository: files with a Sha each, folders whose Sha changes when
    ''' anything inside changes, and a write that is refused when the caller's idea of the file is out of date.
    ''' </summary>
    Private Class FakeStorage
        Implements IOfficeStorage

        Public ReadOnly Files As New SortedDictionary(Of String, Byte())(StringComparer.Ordinal)
        Public Lists As Integer
        Public Reads As Integer
        Public Writes As Integer
        ''' <summary>When set, every request fails with this.</summary>
        Public Failure As OfficeStorageException
        ''' <summary>The next this-many writes are refused as "changed by another PC".</summary>
        Public ConflictsToRaise As Integer

        ''' <summary>A file's Sha as Git works it out (worked out here separately from the program's own way of doing it).</summary>
        Public Shared Function ShaOf(content As Byte()) As String
            Using sha As SHA1 = SHA1.Create()
                Dim whole As Byte() = Encoding.ASCII.GetBytes("blob " & content.Length.ToString() & vbNullChar).Concat(content).ToArray()
                Return BitConverter.ToString(sha.ComputeHash(whole)).Replace("-", "").ToLowerInvariant()
            End Using
        End Function

        Private Function FolderSha(folder As String) As String
            Dim prefix As String = If(folder.Length = 0, "", folder & "/")
            Dim sb As New StringBuilder()
            For Each pair In Files
                If pair.Key.StartsWith(prefix, StringComparison.Ordinal) Then sb.Append(pair.Key).Append(":"c).Append(ShaOf(pair.Value)).Append(";"c)
            Next
            Return ShaOf(Encoding.UTF8.GetBytes(sb.ToString()))
        End Function

        Public Function List(path As String) As List(Of RemoteEntry) Implements IOfficeStorage.List
            If Failure IsNot Nothing Then Throw Failure
            Lists += 1
            Dim folder As String = If(path, "").Trim("/"c)
            Dim prefix As String = If(folder.Length = 0, "", folder & "/")
            Dim result As New List(Of RemoteEntry)()
            Dim seen As New HashSet(Of String)()
            For Each pair In Files
                If Not pair.Key.StartsWith(prefix, StringComparison.Ordinal) Then Continue For
                Dim rest As String = pair.Key.Substring(prefix.Length)
                Dim slash As Integer = rest.IndexOf("/"c)
                If slash < 0 Then
                    result.Add(New RemoteEntry() With {.Name = rest, .Path = pair.Key, .Sha = ShaOf(pair.Value), .Size = pair.Value.Length})
                ElseIf seen.Add(rest.Substring(0, slash)) Then
                    Dim child As String = prefix & rest.Substring(0, slash)
                    result.Add(New RemoteEntry() With {.Name = rest.Substring(0, slash), .Path = child, .Sha = FolderSha(child), .IsFolder = True})
                End If
            Next
            Return result
        End Function

        ''' <summary>When set, files arrive damaged (as Nothing), the way a failed check against the Sha is reported.</summary>
        Public Damaged As Boolean

        Public Function Read(path As String, sha As String) As Byte() Implements IOfficeStorage.Read
            If Failure IsNot Nothing Then Throw Failure
            Reads += 1
            Return If(Damaged, Nothing, Files(path))
        End Function

        Public Function Write(path As String, content As Byte(), knownSha As String) As String Implements IOfficeStorage.Write
            If Failure IsNot Nothing Then Throw Failure
            If ConflictsToRaise > 0 Then
                ConflictsToRaise -= 1
                Throw New OfficeStorageException("The file was changed by another PC at the same moment.", isConflict:=True)
            End If
            Dim current As String = If(Files.ContainsKey(path), ShaOf(Files(path)), "")
            If current <> If(knownSha, "") Then Throw New OfficeStorageException("The file was changed by another PC at the same moment.", isConflict:=True)
            Writes += 1
            Files(path) = content
            Return ShaOf(content)
        End Function
    End Class

    Private Function OfficeJobRow(id As Long, billing As String, pages As Integer, total As Decimal, printedAt As DateTime, Optional doc As String = "Letter.docx") As JobRecord
        Return New JobRecord() With {.Id = id, .PrintedAt = printedAt, .UserName = "ignored", .Computer = "ignored", .Printer = "Office LaserJet",
                                     .Document = doc, .BillingNumber = billing, .Pages = pages, .IsColor = False, .PricePerPage = 0.1D, .Total = total}
    End Function

    ''' <summary>Many random keys and files: nothing about the particular bytes may stop a key or a file from being read back.</summary>
    Private Sub TestOfficeRandom()
        Dim random As New Random(20261211)
        Dim keyFailures As Integer = 0, sealFailures As Integer = 0, crossOpened As Integer = 0
        For i As Integer = 1 To 4000
            Dim key As OfficeKey = OfficeKey.Create("Owner-" & i.ToString() & "/Repo." & random.Next(1000).ToString(), "github_pat_" & Guid.NewGuid().ToString("N"), If(i Mod 3 = 0, "ci-office-" & i.ToString(), ""))
            Dim back As OfficeKey = OfficeKey.Parse(key.ToText())
            If back Is Nothing OrElse Not back.Code.SequenceEqual(key.Code) OrElse back.Token <> key.Token OrElse back.Repo <> key.Repo OrElse back.Branch <> key.Branch Then keyFailures += 1
            Dim plain(random.Next(0, 3000)) As Byte
            random.NextBytes(plain)
            Dim sealedBytes As Byte() = OfficeFiles.Seal(plain, key.Code)
            Dim opened As Byte() = OfficeFiles.Open(sealedBytes, If(back Is Nothing, key.Code, back.Code))
            If opened Is Nothing OrElse Not opened.SequenceEqual(plain) Then sealFailures += 1
            If OfficeFiles.Open(sealedBytes, OfficeKey.Create("a/b", "t").Code) IsNot Nothing Then crossOpened += 1
        Next
        CheckEq(keyFailures, 0, "office random: 4000 keys all read back exactly")
        CheckEq(sealFailures, 0, "office random: 4000 files of random bytes all open again")
        CheckEq(crossOpened, 0, "office random: none opens with another key")
    End Sub

    Private Sub TestOfficeFiles()
        ' The office key: one line of text that carries repository, token and code.
        Dim key As OfficeKey = OfficeKey.Create("DonnyIRIS/PrintBill-office-data", "github_pat_EXAMPLE_not_real")
        Check(key.IsUsable AndAlso key.Code.Length = 32, "office key: a new key has a 32-byte code")
        Check(Not key.Code.SequenceEqual(OfficeKey.Create("a/b", "t").Code), "office key: every new key has its own code")
        Dim text As String = key.ToText()
        Check(text.StartsWith("PBOFFICE1-") AndAlso Not text.Contains(" ") AndAlso Not text.Contains(vbLf), "office key: one unbroken line")
        Check(Not text.Contains("github_pat_EXAMPLE"), "office key: the token is not readable at a glance")
        Dim back As OfficeKey = OfficeKey.Parse("  " & text.Substring(0, 20) & vbCrLf & text.Substring(20) & "  ")
        Check(back IsNot Nothing, "office key: read back, even pasted with a line break and spaces")
        CheckEq(back.Repo, "DonnyIRIS/PrintBill-office-data", "office key: repository")
        CheckEq(back.Token, "github_pat_EXAMPLE_not_real", "office key: token")
        Check(back.Code.SequenceEqual(key.Code), "office key: code")
        CheckEq(back.Branch, "", "office key: no branch unless one was given")
        CheckEq(OfficeKey.Parse(OfficeKey.Create("a/b", "t", "ci/office-test").ToText()).Branch, "ci/office-test", "office key: a branch travels with it")
        For Each bad In {"", "hello", "PBOFFICE1-", "PBOFFICE1-!!!!", text.Substring(0, text.Length - 9), "PBOFFICE2-" & text.Substring(10),
                         OfficeKey.Create("not a repo", "t").ToText(), OfficeKey.Create("a/b", "").ToText(), OfficeKey.Create("a/b", "t", "../x").ToText()}
            Check(OfficeKey.Parse(bad) Is Nothing, "office key: refused - " & If(bad.Length > 24, bad.Substring(0, 24) & "…", bad))
        Next
        Check(OfficeKey.Parse(Nothing) Is Nothing, "office key: nothing pasted")

        ' Sealing: unreadable and unalterable without the code.
        Dim plain As Byte() = Encoding.UTF8.GetBytes("Smith estate - 12 pages - $1.20 " & New String("x"c, 5000))
        Dim sealed As Byte() = OfficeFiles.Seal(plain, key.Code)
        Check(OfficeFiles.Open(sealed, key.Code).SequenceEqual(plain), "seal: what goes in comes out")
        Check(sealed.Length < plain.Length, "seal: it is compressed (" & sealed.Length.ToString() & " of " & plain.Length.ToString() & " bytes)")
        Check(Encoding.ASCII.GetString(sealed).IndexOf("Smith", StringComparison.Ordinal) < 0, "seal: the client name is not readable in it")
        Check(Not OfficeFiles.Seal(plain, key.Code).SequenceEqual(sealed), "seal: sealing the same thing twice gives different bytes")
        Check(OfficeFiles.Open(sealed, OfficeKey.Create("a/b", "t").Code) Is Nothing, "seal: another office's code opens nothing")
        Dim rnd As New Random(5)
        Dim allCaught As Boolean = True
        For i As Integer = 1 To 200
            Dim altered As Byte() = DirectCast(sealed.Clone(), Byte())
            Dim at As Integer = rnd.Next(altered.Length)
            altered(at) = CByte(altered(at) Xor CByte(1 << rnd.Next(8)))
            If OfficeFiles.Open(altered, key.Code) IsNot Nothing Then allCaught = False
        Next
        Check(allCaught, "seal: 200 single-bit changes anywhere in the file are all caught")
        Dim cut(sealed.Length - 2) As Byte
        Array.Copy(sealed, cut, cut.Length)
        Check(OfficeFiles.Open(cut, key.Code) Is Nothing, "seal: a file that was cut short is refused")
        Check(OfficeFiles.Open(New Byte() {1, 2, 3}, key.Code) Is Nothing AndAlso OfficeFiles.Open(Nothing, key.Code) Is Nothing, "seal: junk and nothing are refused")
        Check(OfficeFiles.Open(OfficeFiles.Seal(New Byte() {}, key.Code), key.Code).Length = 0, "seal: an empty file survives")

        ' A person's log becomes one file per month plus a names file.
        Dim rows As New List(Of JobRecord) From {
            OfficeJobRow(3, "1001", 12, 1.2D, New DateTime(2026, 12, 8, 15, 53, 0), "Living ""Revocable"" Trust – Müller.pdf"),
            OfficeJobRow(1, "1001", 2, 0.2D, New DateTime(2026, 11, 30, 23, 59, 59)),
            OfficeJobRow(2, "2002", 5, 0.5D, New DateTime(2026, 12, 1, 0, 0, 0))}
        Dim names As Dictionary(Of String, String) = Store.NewNameMap()
        names("1001") = "Smith estate"
        names("2002") = "   "
        Dim t1 As New DateTime(2026, 12, 9, 15, 0, 0, DateTimeKind.Utc)
        Dim built As Dictionary(Of String, OfficeFile) = OfficeFiles.Build(rows, names, "FRONTDESK", "Dana", "1.7.21", t1)
        CheckEq(String.Join(",", built.Keys.OrderBy(Function(k) k, StringComparer.Ordinal)), "2026-11,2026-12,names", "office file: a file per month, and one for names")
        CheckEq(built("2026-11").Jobs.Count, 1, "office file: the last second of November is November's")
        CheckEq(built("2026-12").Jobs.Count, 2, "office file: midnight on the 1st is December's")
        CheckEq(built("2026-12").Jobs(0).Id, 2L, "office file: jobs are in time order")
        CheckEq(built("names").Clients.Count, 1, "office file: only billing numbers that have a name are sent")
        Dim again As Dictionary(Of String, OfficeFile) = OfficeFiles.Build(rows.AsEnumerable().Reverse(), names, "FRONTDESK", "Dana", "1.7.22", t1.AddHours(3))
        CheckEq(OfficeFiles.ContentHash(again("2026-12")), OfficeFiles.ContentHash(built("2026-12")), "office file: same billing, same fingerprint, whenever and in whatever order it is built")
        rows(0).Total = 1.3D
        Check(OfficeFiles.ContentHash(OfficeFiles.Build(rows, names, "FRONTDESK", "Dana", "1.7.21", t1)("2026-12")) <> OfficeFiles.ContentHash(built("2026-12")), "office file: a changed amount changes the fingerprint")
        rows(0).Total = 1.2D

        Dim json As Byte() = OfficeFiles.ToJson(built("2026-12"))
        Dim read As OfficeFile = OfficeFiles.FromJson(json)
        Check(read IsNot Nothing, "office file: read back")
        CheckEq(read.User & "@" & read.Computer, "Dana@FRONTDESK", "office file: whose it is")
        Dim records As List(Of JobRecord) = read.ToRecords()
        CheckEq(records.Count, 2, "office file: both jobs")
        CheckEq(records(1).Document, "Living ""Revocable"" Trust – Müller.pdf", "office file: quotes, a dash and an umlaut in a document name survive")
        CheckEq(records(1).PrintedAt, New DateTime(2026, 12, 8, 15, 53, 0), "office file: the time survives to the second")
        CheckEq(records(1).Total, 1.2D, "office file: the amount survives exactly")
        CheckEq(records(1).UserName & "@" & records(1).Computer, "Dana@FRONTDESK", "office file: each job says who printed it and where")
        CheckEq(records(1).Id, 0L, "office file: another person's job carries no record number of this PC")
        CheckEq(read.WrittenAt.ToUniversalTime(), t1, "office file: when it was written")
        Check(OfficeFiles.FromJson(Encoding.UTF8.GetBytes("{""v"":2,""month"":""2026-12""}")) Is Nothing, "office file: a file from a newer format is not guessed at")
        Check(OfficeFiles.FromJson(Encoding.UTF8.GetBytes("{""v"":1,""month"":""../../x""}")) Is Nothing, "office file: a month that is not a month is refused")
        Check(OfficeFiles.FromJson(Encoding.UTF8.GetBytes("not json")) Is Nothing, "office file: text that is not a file is refused")
        Dim bare As OfficeFile = OfficeFiles.FromJson(Encoding.UTF8.GetBytes("{""v"":1,""month"":""2026-12"",""jobs"":[{""at"":""yesterday"",""pages"":-4},{""at"":""2026-12-02T10:00:00"",""pages"":-4,""total"":-1}]}"))
        Check(bare IsNot Nothing AndAlso bare.ToRecords().Count = 1, "office file: a job without a usable time is left out")
        Check(bare.ToRecords()(0).Pages = 0 AndAlso bare.ToRecords()(0).Total = 0D, "office file: negative pages and amounts are not taken over")

        ' Names in the repository say nothing about who works there.
        Dim origin As String = OfficeFiles.OriginName(key.Code, "FRONTDESK", "Dana")
        CheckEq(origin.Length, 20, "office file: a person's files go by 20 characters")
        CheckEq(OfficeFiles.OriginName(key.Code, "frontdesk", " dana "), origin, "office file: the same person whatever the letter case")
        Check(OfficeFiles.OriginName(key.Code, "FRONTDESK", "Tom") <> origin, "office file: another person, another name")
        Check(OfficeFiles.OriginName(OfficeKey.Create("a/b", "t").Code, "FRONTDESK", "Dana") <> origin, "office file: the name cannot be worked out without the office code")
        CheckEq(OfficeFiles.PathFor("2026-12", origin), "logs/2026-12/" & origin & ".pbl", "office file: where a month's file lives")
        CheckEq(OfficeFiles.PathFor("names", origin), "names/" & origin & ".pbl", "office file: where the names file lives")
        Check(OfficeFiles.IsMonthKey("2026-12") AndAlso Not OfficeFiles.IsMonthKey("2026-13") AndAlso Not OfficeFiles.IsMonthKey("names") AndAlso Not OfficeFiles.IsMonthKey(Nothing), "office file: what counts as a month")
    End Sub

    Private Sub TestOfficeSync()
        Dim key As OfficeKey = OfficeKey.Create("DonnyIRIS/PrintBill-office-data", "token")
        Dim storage As New FakeStorage()
        Dim danaDir As String = IO.Path.Combine(_tmp, "office-dana")
        Dim tomDir As String = IO.Path.Combine(_tmp, "office-tom")
        Directory.CreateDirectory(danaDir)
        Directory.CreateDirectory(tomDir)
        Dim now As New DateTime(2026, 12, 9, 15, 0, 0, DateTimeKind.Utc)
        Dim noNames As Dictionary(Of String, String) = Store.NewNameMap()

        Dim danaRows As New List(Of JobRecord) From {
            OfficeJobRow(1, "1001", 2, 0.2D, New DateTime(2026, 11, 20, 9, 0, 0)),
            OfficeJobRow(2, "1001", 12, 1.2D, New DateTime(2026, 12, 8, 15, 53, 0), "Trust.pdf"),
            OfficeJobRow(3, "2002", 5, 0.5D, New DateTime(2026, 12, 8, 16, 10, 0))}
        Dim danaNames As Dictionary(Of String, String) = Store.NewNameMap()
        danaNames("1001") = "Smith estate"
        Dim tomRows As New List(Of JobRecord) From {OfficeJobRow(1, "1001", 30, 3D, New DateTime(2026, 12, 9, 10, 0, 0), "Deed.pdf")}

        Dim r As OfficeSyncResult = New OfficeSync(storage, key, danaDir).Run(danaRows, danaNames, "FRONTDESK", "Dana", "1.7.21", now)
        Check(r.Ok, "office: Dana's first round goes through - " & r.Problem)
        CheckEq(r.Uploaded, 3, "office: November, December and her client names are sent")
        CheckEq(r.Downloaded, 0, "office: nobody else has sent anything yet")
        CheckEq(storage.Files.Count, 3, "office: three files in the repository")
        Check(storage.Files.Keys.All(Function(k) Not k.ToLowerInvariant().Contains("dana") AndAlso Not k.ToLowerInvariant().Contains("frontdesk")), "office: no file name says who she is")
        Check(storage.Files.Values.All(Function(v) Encoding.UTF8.GetString(v).IndexOf("Smith", StringComparison.Ordinal) < 0 AndAlso Encoding.UTF8.GetString(v).IndexOf("Trust", StringComparison.Ordinal) < 0),
              "office: nothing in the repository can be read")

        r = New OfficeSync(storage, key, tomDir).Run(tomRows, noNames, "BACKOFFICE", "Tom", "1.7.21", now.AddMinutes(1))
        Check(r.Ok, "office: Tom's first round goes through - " & r.Problem)
        CheckEq(r.Uploaded, 1, "office: Tom sends his December (he has no client names, so no names file)")
        CheckEq(r.Downloaded, 3, "office: and receives Dana's three files")
        Dim atTom As OfficeData = OfficeSync.LoadReceived(tomDir)
        CheckEq(atTom.Records.Count, 3, "office: Tom's PC has Dana's three jobs")
        Check(atTom.Records.All(Function(x) x.UserName = "Dana" AndAlso x.Computer = "FRONTDESK"), "office: each marked as Dana's, printed at FRONTDESK")
        CheckEq(atTom.Records.Sum(Function(x) x.Total), 1.9D, "office: with the right amounts")
        CheckEq(atTom.Names("1001"), "Smith estate", "office: and the client name she entered")
        CheckEq(atTom.People.Count, 1, "office: one other person")
        CheckEq(atTom.People(0).User & "/" & atTom.People(0).Jobs.ToString(), "Dana/3", "office: Dana, three jobs")
        CheckEq(atTom.People(0).LastSent.ToUniversalTime(), now, "office: and when she last sent")

        r = New OfficeSync(storage, key, danaDir).Run(danaRows, danaNames, "FRONTDESK", "Dana", "1.7.21", now.AddMinutes(2))
        CheckEq(r.Uploaded.ToString() & "/" & r.Downloaded.ToString(), "0/1", "office: Dana's next round sends nothing new and receives Tom's file")
        Dim atDana As OfficeData = OfficeSync.LoadReceived(danaDir)
        CheckEq(atDana.Records.Count, 1, "office: Dana's PC has Tom's job")
        CheckEq(atDana.Records(0).Document & " by " & atDana.Records(0).UserName, "Deed.pdf by Tom", "office: his document, his name")

        ' The whole office for December, by client: what the one person running the report sees.
        Dim everyone As List(Of JobRecord) = danaRows.Concat(atDana.Records).ToList()
        Dim december As MonthReport = Store.BuildMonthReport(everyone, danaNames, New DateTime(2026, 12, 1))
        CheckEq(december.Total.Amount, 4.7D, "office: December for everyone comes to 4.70")
        CheckEq(december.Lines.First(Function(x) x.BillingNumber = "1001").Amount, 4.2D, "office: client 1001 is Dana's 1.20 plus Tom's 3.00")
        CheckEq(december.Lines.First(Function(x) x.BillingNumber = "1001").Jobs, 2, "office: two jobs for that client, from two people")

        ' Nothing changed: one question to the repository, nothing fetched, nothing sent.
        Dim listsBefore As Integer = storage.Lists
        Dim readsBefore As Integer = storage.Reads
        Dim writesBefore As Integer = storage.Writes
        r = New OfficeSync(storage, key, tomDir).Run(tomRows, noNames, "BACKOFFICE", "Tom", "1.7.21", now.AddMinutes(20))
        r = New OfficeSync(storage, key, tomDir).Run(tomRows, noNames, "BACKOFFICE", "Tom", "1.7.21", now.AddMinutes(35))
        Check(r.Ok AndAlso r.Uploaded = 0 AndAlso r.Downloaded = 0, "office: a round with nothing new does nothing")
        CheckEq(storage.Lists - listsBefore, 4, "office: the round after his own upload looks at the two folders it changed (3 questions), the next one asks just once")
        CheckEq((storage.Reads - readsBefore).ToString() & "/" & (storage.Writes - writesBefore).ToString(), "0/0", "office: and neither fetches nor sends")

        ' Dana corrects an amount: only December is sent again, and Tom gets the corrected job.
        danaRows(1).Total = 2.4D
        danaRows(1).Pages = 24
        r = New OfficeSync(storage, key, danaDir).Run(danaRows, danaNames, "FRONTDESK", "Dana", "1.7.21", now.AddHours(1))
        CheckEq(r.Uploaded, 1, "office: an edited job sends its month again, and only that")
        r = New OfficeSync(storage, key, tomDir).Run(tomRows, noNames, "BACKOFFICE", "Tom", "1.7.21", now.AddHours(1).AddMinutes(1))
        CheckEq(r.Downloaded, 1, "office: Tom fetches the one changed file")
        CheckEq(OfficeSync.LoadReceived(tomDir).Records.First(Function(x) x.Document = "Trust.pdf").Total, 2.4D, "office: and sees the corrected amount")
        CheckEq(OfficeSync.LoadReceived(tomDir).Records.Count, 3, "office: with no job doubled")

        ' Dana's November job is removed from her log: it disappears for Tom too.
        danaRows.RemoveAt(0)
        r = New OfficeSync(storage, key, danaDir).Run(danaRows, danaNames, "FRONTDESK", "Dana", "1.7.21", now.AddHours(2))
        CheckEq(r.Uploaded, 1, "office: a month that became empty is sent once more, empty")
        r = New OfficeSync(storage, key, tomDir).Run(tomRows, noNames, "BACKOFFICE", "Tom", "1.7.21", now.AddHours(2).AddMinutes(1))
        CheckEq(OfficeSync.LoadReceived(tomDir).Records.Count, 2, "office: the removed job is gone on Tom's PC")
        r = New OfficeSync(storage, key, danaDir).Run(danaRows, danaNames, "FRONTDESK", "Dana", "1.7.21", now.AddHours(3))
        CheckEq(r.Uploaded, 0, "office: the empty month is not sent over and over")

        ' Two PCs write at the same moment: the one that is refused looks again and gets through.
        tomRows.Add(OfficeJobRow(2, "3003", 1, 0.1D, New DateTime(2026, 12, 9, 11, 0, 0)))
        storage.ConflictsToRaise = 1
        r = New OfficeSync(storage, key, tomDir).Run(tomRows, noNames, "BACKOFFICE", "Tom", "1.7.21", now.AddHours(4))
        Check(r.Ok AndAlso r.Uploaded = 1, "office: a write refused because another PC wrote first is tried again and goes through - " & r.Problem)

        ' A PC with another office's key in the same repository: its files are never used.
        Dim strangerDir As String = IO.Path.Combine(_tmp, "office-stranger")
        Directory.CreateDirectory(strangerDir)
        Dim otherKey As OfficeKey = OfficeKey.Create("DonnyIRIS/PrintBill-office-data", "token")
        r = New OfficeSync(storage, otherKey, strangerDir).Run(New List(Of JobRecord) From {OfficeJobRow(1, "9999", 500, 500D, New DateTime(2026, 12, 9, 12, 0, 0))}, noNames, "LAPTOP", "Stranger", "1.7.21", now.AddHours(5))
        Check(r.Ok AndAlso r.Unreadable > 0, "office: a PC with a different office key is told it cannot read the others' files")
        CheckEq(OfficeSync.LoadReceived(strangerDir).Records.Count, 0, "office: and has received nothing")
        r = New OfficeSync(storage, key, danaDir).Run(danaRows, danaNames, "FRONTDESK", "Dana", "1.7.21", now.AddHours(5).AddMinutes(1))
        Check(r.Unreadable = 1, "office: Dana's PC cannot read the stranger's file either")
        Check(Not OfficeSync.LoadReceived(danaDir).Records.Any(Function(x) x.BillingNumber = "9999"), "office: and never shows its 500.00")
        CheckEq(OfficeSync.LoadReceived(danaDir).Records.Count, 2, "office: while Tom's two jobs are all there")

        ' A file somebody put there by hand, and one that was tampered with.
        Dim tomPath As String = OfficeFiles.PathFor("2026-12", OfficeFiles.OriginName(key.Code, "BACKOFFICE", "Tom"))
        Dim tampered As Byte() = DirectCast(storage.Files(tomPath).Clone(), Byte())
        tampered(tampered.Length \ 2) = CByte(tampered(tampered.Length \ 2) Xor 1)
        storage.Files(tomPath) = tampered
        storage.Files("logs/2026-12/readme.txt") = Encoding.UTF8.GetBytes("hello")
        r = New OfficeSync(storage, key, danaDir).Run(danaRows, danaNames, "FRONTDESK", "Dana", "1.7.21", now.AddHours(6))
        Check(r.Ok AndAlso r.Unreadable >= 1, "office: a file that was altered in the repository is refused")
        Check(Not OfficeSync.LoadReceived(danaDir).Records.Any(Function(x) x.UserName = "Tom"), "office: and what it used to say is no longer shown")
        r = New OfficeSync(storage, key, tomDir).Run(tomRows, noNames, "BACKOFFICE", "Tom", "1.7.21", now.AddHours(6).AddMinutes(1))
        CheckEq(r.Uploaded, 1, "office: Tom's PC notices its file is not what it sent and sends it again")
        r = New OfficeSync(storage, key, danaDir).Run(danaRows, danaNames, "FRONTDESK", "Dana", "1.7.21", now.AddHours(6).AddMinutes(2))
        CheckEq(OfficeSync.LoadReceived(danaDir).Records.Where(Function(x) x.UserName = "Tom").Count(), 2, "office: after which Dana has his jobs again")

        ' GitHub cannot be reached, or the token has expired: what was received stays, and the reason is given.
        storage.Failure = New OfficeStorageException("GitHub did not accept the office's access token.", isAccessProblem:=True)
        danaRows.Add(OfficeJobRow(9, "1001", 1, 0.1D, New DateTime(2026, 12, 9, 14, 0, 0)))
        r = New OfficeSync(storage, key, danaDir).Run(danaRows, danaNames, "FRONTDESK", "Dana", "1.7.21", now.AddHours(7))
        Check(Not r.Ok AndAlso r.AccessProblem, "office: a refused token is reported as something that will not fix itself")
        Check(r.Problem.Contains("access token"), "office: in words")
        CheckEq(OfficeSync.LoadReceived(danaDir).Records.Count, 2, "office: what was received earlier is still there")
        storage.Failure = Nothing
        r = New OfficeSync(storage, key, danaDir).Run(danaRows, danaNames, "FRONTDESK", "Dana", "1.7.21", now.AddHours(8))
        Check(r.Ok AndAlso r.Uploaded = 1, "office: once it works again, the job printed meanwhile is sent")

        ' A file that does not arrive intact is left out this round and fetched again the next; nothing else is held up.
        tomRows.Add(OfficeJobRow(77, "1001", 2, 0.2D, New DateTime(2026, 12, 9, 16, 0, 0), "Arrives late.pdf"))
        r = New OfficeSync(storage, key, tomDir).Run(tomRows, noNames, "BACKOFFICE", "Tom", "1.7.21", now.AddHours(8).AddMinutes(10))
        Check(r.Ok AndAlso r.Uploaded = 1, "office: Tom sends one more job - " & r.Problem)
        Dim hadBefore As Integer = OfficeSync.LoadReceived(danaDir).Records.Count
        storage.Damaged = True
        r = New OfficeSync(storage, key, danaDir).Run(danaRows, danaNames, "FRONTDESK", "Dana", "1.7.21", now.AddHours(8).AddMinutes(20))
        ' (The other office's file from above is still in the folder, and stays unreadable.)
        Check(r.Ok AndAlso r.Unreadable = 2 AndAlso r.Downloaded = 0, "office: a file that arrives damaged is counted, not used - " & r.Unreadable.ToString() & " " & r.Problem & String.Join(" / ", r.UnreadableNotes))
        Check(r.UnreadableNotes.Count = 2 AndAlso r.UnreadableNotes.All(Function(n) n.Contains("did not arrive intact")), "office: and the reason is recorded")
        storage.Damaged = False
        r = New OfficeSync(storage, key, danaDir).Run(danaRows, danaNames, "FRONTDESK", "Dana", "1.7.21", now.AddHours(8).AddMinutes(35))
        Check(r.Ok AndAlso r.Downloaded = 1 AndAlso r.Unreadable = 1, "office: it is fetched again at the next round by itself - " & r.Downloaded.ToString() & " " & r.Unreadable.ToString() & " " & String.Join(" / ", r.UnreadableNotes))
        Check(r.UnreadableNotes.Count = 1 AndAlso r.UnreadableNotes(0).Contains("does not open with this key"), "office: while the other office's file is told apart from a damaged one")
        Check(OfficeSync.LoadReceived(danaDir).Records.Any(Function(x) x.Document = "Arrives late.pdf"), "office: and the job is then there")

        ' The repository is emptied (to start over): every PC sends its own billing again by itself.
        storage.Files.Clear()
        r = New OfficeSync(storage, key, danaDir).Run(danaRows, danaNames, "FRONTDESK", "Dana", "1.7.21", now.AddHours(9))
        Check(r.Ok AndAlso r.Uploaded = 2, "office: after the repository is emptied Dana's December and names go up again - " & r.Uploaded.ToString() & " " & r.Problem)
        CheckEq(OfficeSync.LoadReceived(danaDir).Records.Count, 0, "office: and what had been received from others is dropped until they send again")
        r = New OfficeSync(storage, key, tomDir).Run(tomRows, noNames, "BACKOFFICE", "Tom", "1.7.21", now.AddHours(9).AddMinutes(1))
        Check(r.Ok AndAlso r.Uploaded = 1 AndAlso r.Downloaded = 2, "office: Tom's PC does the same and receives Dana's")

        ' A new office key on a PC: nothing received under the old one is kept.
        Dim newKey As OfficeKey = OfficeKey.Create("DonnyIRIS/PrintBill-office-data", "token")
        Dim fresh As New FakeStorage()
        r = New OfficeSync(fresh, newKey, tomDir).Run(tomRows, noNames, "BACKOFFICE", "Tom", "1.7.21", now.AddHours(10))
        Check(r.Ok AndAlso r.Uploaded = 1, "office: with a new office key everything is sent afresh")
        CheckEq(OfficeSync.LoadReceived(tomDir).Records.Count, 0, "office: and nothing from the old key is mixed in")

        ' Two people named the same client differently: the name entered last is the one shown.
        Dim annDir As String = IO.Path.Combine(_tmp, "office-ann")
        Directory.CreateDirectory(annDir)
        Dim common As New FakeStorage()
        Dim early As Dictionary(Of String, String) = Store.NewNameMap()
        early("1001") = "Smith"
        Dim late As Dictionary(Of String, String) = Store.NewNameMap()
        late("1001") = "Smith estate (probate)"
        Dim oneJob As New List(Of JobRecord) From {OfficeJobRow(1, "1001", 1, 0.1D, New DateTime(2026, 12, 9, 9, 0, 0))}
        Dim k3 As OfficeKey = OfficeKey.Create("a/b", "t")
        Dim d1 As String = IO.Path.Combine(_tmp, "office-n1")
        Dim d2 As String = IO.Path.Combine(_tmp, "office-n2")
        Directory.CreateDirectory(d1)
        Directory.CreateDirectory(d2)
        Dim r1 As OfficeSyncResult = New OfficeSync(common, k3, d1).Run(oneJob, early, "PC1", "Ben", "1", now)
        Dim r2 As OfficeSyncResult = New OfficeSync(common, k3, d2).Run(oneJob, late, "PC2", "Cy", "1", now.AddDays(1))
        r = New OfficeSync(common, k3, annDir).Run(New List(Of JobRecord)(), noNames, "PC3", "Ann", "1", now.AddDays(2))
        Check(r1.Ok AndAlso r2.Ok AndAlso r.Ok AndAlso r.Uploaded = 0, "office: a person with no printing sends nothing and still receives")
        CheckEq(OfficeSync.LoadReceived(annDir).Names("1001"), "Smith estate (probate)", "office: of two names for one client, the later one is shown")
        CheckEq(OfficeSync.LoadReceived(annDir).People.Count, 2, "office: two people seen")
        CheckEq(OfficeSync.LoadReceived(IO.Path.Combine(_tmp, "office-nobody")).Records.Count, 0, "office: a PC that never took part has nothing received")
    End Sub

    ''' <summary>
    ''' A stand-in for api.github.com on this machine that answers the three "contents" requests PrintBill makes
    ''' the way GitHub does: folder listings, file content (base64; re-encoded when "raw" is asked for), and writes that need the right Sha and a good token.
    ''' </summary>
    Private Class FakeGitHub
        Implements IDisposable

        Public ReadOnly Storage As New FakeStorage()
        Public ReadOnly Address As String
        Public GoodToken As String = "good-token"
        Public LastAgent As String = ""
        Public LastApiVersion As String = ""
        Public LastBranch As String = ""
        Private ReadOnly _listener As New HttpListener()
        Private ReadOnly _thread As Thread

        Public Sub New()
            Dim port As Integer
            Dim probe As New TcpListener(IPAddress.Loopback, 0)
            probe.Start()
            port = DirectCast(probe.LocalEndpoint, IPEndPoint).Port
            probe.Stop()
            Address = "http://127.0.0.1:" & port.ToString()
            _listener.Prefixes.Add(Address & "/")
            _listener.Start()
            _thread = New Thread(AddressOf Serve) With {.IsBackground = True}
            _thread.Start()
        End Sub

        Private Sub Serve()
            Do
                Dim context As HttpListenerContext
                Try
                    context = _listener.GetContext()
                Catch
                    Return
                End Try
                Try
                    Handle(context)
                Catch ex As Exception
                    Try
                        Reply(context, 500, "{""message"":""" & ex.Message.Replace("""", "'") & """}")
                    Catch
                    End Try
                End Try
            Loop
        End Sub

        Private Shared Sub Reply(context As HttpListenerContext, status As Integer, body As String)
            Dim bytes As Byte() = Encoding.UTF8.GetBytes(body)
            context.Response.StatusCode = status
            context.Response.ContentType = "application/json"
            context.Response.OutputStream.Write(bytes, 0, bytes.Length)
            context.Response.Close()
        End Sub

        Private Shared Function Quote(text As String) As String
            Return """" & text.Replace("\", "\\").Replace("""", "\""").Replace(vbLf, "\n") & """"
        End Function

        Private Sub Handle(context As HttpListenerContext)
            Dim request As HttpListenerRequest = context.Request
            LastAgent = If(request.UserAgent, "")
            LastApiVersion = If(request.Headers("X-GitHub-Api-Version"), "")
            If request.Headers("Authorization") <> "Bearer " & GoodToken Then
                Reply(context, 401, "{""message"":""Bad credentials""}")
                Return
            End If
            Const prefix As String = "/repos/office/billing/contents"
            Dim rawPath As String = Uri.UnescapeDataString(request.Url.AbsolutePath)
            ' One blob by its Sha, always as base64 whatever its size (how GitHub hands out files over 1 MB).
            Const blobs As String = "/repos/office/billing/git/blobs/"
            If request.HttpMethod = "GET" AndAlso rawPath.StartsWith(blobs, StringComparison.Ordinal) Then
                Dim wanted As String = rawPath.Substring(blobs.Length)
                Dim found As Byte() = Storage.Files.Values.FirstOrDefault(Function(b) FakeStorage.ShaOf(b) = wanted)
                BlobRequests += 1
                If found Is Nothing Then
                    Reply(context, 404, "{""message"":""Not Found""}")
                ElseIf DamageBlobs Then
                    Dim spoiled As Byte() = found.Concat(New Byte() {1}).ToArray()
                    Reply(context, 200, "{""sha"":" & Quote(wanted) & ",""size"":" & found.Length.ToString() & ",""encoding"":""base64"",""content"":" & Quote(Wrapped(spoiled)) & "}")
                Else
                    Reply(context, 200, "{""sha"":" & Quote(wanted) & ",""size"":" & found.Length.ToString() & ",""encoding"":""base64"",""content"":" & Quote(Wrapped(found)) & "}")
                End If
                Return
            End If
            If Not rawPath.StartsWith(prefix, StringComparison.Ordinal) Then
                Reply(context, 404, "{""message"":""Not Found""}")
                Return
            End If
            Dim path As String = rawPath.Substring(prefix.Length).Trim("/"c)
            If request.HttpMethod = "GET" Then
                LastBranch = If(request.QueryString("ref"), "")
                If Storage.Files.ContainsKey(path) Then
                    Dim stored As Byte() = Storage.Files(path)
                    If If(request.Headers("Accept"), "").Contains("raw") Then
                        ' GitHub's "raw" answer is not the file: when the bytes look like text in another encoding
                        ' (a sealed file does about one time in twenty) it re-encodes them as UTF-8. Seen on
                        ' 2026-12-11: 260 bytes went up, 385 came down. So "raw" must never be asked for.
                        Dim recoded As Byte() = Encoding.UTF8.GetBytes(Encoding.BigEndianUnicode.GetString(stored))
                        context.Response.StatusCode = 200
                        context.Response.ContentType = "application/vnd.github.raw+json; charset=utf-8"
                        context.Response.OutputStream.Write(recoded, 0, recoded.Length)
                        context.Response.Close()
                    Else
                        ' As GitHub: the true Sha and size, but the content is the same re-encoded bytes as base64
                        ' broken into lines (seen: 81 bytes stored, 47 in the answer), and nothing at all over 1 MB.
                        Dim big As Boolean = stored.Length > 1024 * 1024
                        Dim recodedContent As Byte() = Encoding.UTF8.GetBytes(Encoding.BigEndianUnicode.GetString(stored))
                        Reply(context, 200, "{""name"":" & Quote(path) & ",""type"":""file"",""sha"":" & Quote(FakeStorage.ShaOf(stored)) & ",""size"":" & stored.Length.ToString() &
                                            ",""encoding"":" & Quote(If(big, "none", "base64")) & ",""content"":" & Quote(If(big, "", Wrapped(recodedContent))) & "}")
                    End If
                    Return
                End If
                Dim entries As List(Of RemoteEntry) = Storage.List(path)
                If entries.Count = 0 Then
                    Reply(context, 404, If(path.Length = 0 AndAlso Storage.Files.Count = 0, "{""message"":""This repository is empty.""}", "{""message"":""Not Found""}"))
                    Return
                End If
                Reply(context, 200, "[" & String.Join(",", entries.Select(Function(e) "{""name"":" & Quote(e.Name) & ",""path"":" & Quote(e.Path) & ",""sha"":" & Quote(e.Sha) &
                                                                           ",""size"":" & e.Size.ToString() & ",""type"":" & Quote(If(e.IsFolder, "dir", "file")) & ",""url"":""ignored""}")) & "]")
            ElseIf request.HttpMethod = "PUT" Then
                Dim body As String
                Using reader As New StreamReader(request.InputStream, Encoding.UTF8)
                    body = reader.ReadToEnd()
                End Using
                Dim content As String = Field(body, "content")
                Dim sha As String = Field(body, "sha")
                LastBranch = Field(body, "branch")
                If Field(body, "message").Length = 0 Then
                    Reply(context, 422, "{""message"":""Invalid request. 'message' wasn't supplied.""}")
                    Return
                End If
                Dim existed As Boolean = Storage.Files.ContainsKey(path)
                Try
                    Dim newSha As String = Storage.Write(path, Convert.FromBase64String(content), sha)
                    Reply(context, If(existed, 200, 201), "{""content"":{""name"":" & Quote(path) & ",""sha"":" & Quote(newSha) & "},""commit"":{""sha"":""abc""}}")
                Catch ex As OfficeStorageException
                    Reply(context, If(sha.Length = 0, 422, 409), "{""message"":""" & If(sha.Length = 0, "Invalid request. 'sha' wasn't supplied.", path & " does not match") & """}")
                End Try
            Else
                Reply(context, 405, "{""message"":""no""}")
            End If
        End Sub

        Public BlobRequests As Integer
        ''' <summary>When set, blobs come back with a byte too many.</summary>
        Public DamageBlobs As Boolean

        ''' <summary>Base64 in lines of 60 with "\n" between them, the way GitHub's answers carry file content.</summary>
        Private Shared Function Wrapped(bytes As Byte()) As String
            Dim text As String = Convert.ToBase64String(bytes)
            Dim lines As New List(Of String)()
            For i As Integer = 0 To text.Length - 1 Step 60
                lines.Add(text.Substring(i, Math.Min(60, text.Length - i)))
            Next
            Return String.Join(vbLf, lines) & vbLf
        End Function

        ''' <summary>The value of a string field in a small JSON body ("" when it is not there).</summary>
        Private Shared Function Field(json As String, name As String) As String
            Dim marker As String = """" & name & """:"""
            Dim start As Integer = json.IndexOf(marker, StringComparison.Ordinal)
            If start < 0 Then Return ""
            start += marker.Length
            Dim finish As Integer = json.IndexOf(""""c, start)
            Return json.Substring(start, finish - start).Replace("\/", "/")
        End Function

        Public Sub Dispose() Implements IDisposable.Dispose
            Try
                _listener.Stop()
                _listener.Close()
            Catch
            End Try
        End Sub
    End Class

    Private Sub TestGitHubFiles()
        Using github As New FakeGitHub()
            Dim key As New OfficeKey() With {.Repo = "office/billing", .Token = "good-token", .Code = OfficeKey.Create("a/b", "t").Code}
            Dim files As New GitHubFiles(key, "PrintBill/1.7.21", github.Address)

            CheckEq(files.List("").Count, 0, "github: an empty repository lists as empty, not as an error")
            CheckEq(files.List("logs/2026-12").Count, 0, "github: a folder nobody has written to lists as empty")

            Dim content As Byte() = Encoding.UTF8.GetBytes("sealed bytes " & ChrW(0) & ChrW(255) & " with anything in them")
            Dim sha As String = files.Write("logs/2026-12/abc def.pbl", content, "")
            CheckEq(sha, FakeStorage.ShaOf(content), "github: a new file is written and its Sha comes back")
            CheckEq(github.LastAgent, "PrintBill/1.7.21", "github: requests say they come from PrintBill")
            CheckEq(github.LastApiVersion, "2022-11-28", "github: and which form of GitHub's requests they use")
            CheckEq(github.LastBranch, "", "github: no branch is named unless the key has one")
            Check(files.Read("logs/2026-12/abc def.pbl", sha).SequenceEqual(content), "github: the file reads back byte for byte, even with a space in its name")
            CheckEq(GitHubFiles.BlobSha(New Byte() {}), "e69de29bb2d1d6434b8b29ae775ad8c2e48c5391", "github: an empty file's Sha is the one Git gives it")
            CheckEq(GitHubFiles.BlobSha(Encoding.ASCII.GetBytes("hello" & vbLf)), "ce013625030ba8dba906f756967f9e9ca394464a", "github: and so is a small file's")

            ' Bytes that GitHub would take for text in another encoding, and an empty file: both must come back exactly.
            Dim looksLikeText As Byte() = New Byte() {&HFE, &HFF}.Concat(Encoding.BigEndianUnicode.GetBytes("PBL1 looks like UTF-16 text")).Concat(New Byte() {&HD8, 0, 0, &H41, 7}).ToArray()
            Dim textSha As String = files.Write("probe/utf16.pbl", looksLikeText, "")
            Check(files.Read("probe/utf16.pbl", textSha).SequenceEqual(looksLikeText), "github: bytes that look like text in another encoding read back unchanged")
            Dim before As Integer = github.BlobRequests
            Check(files.Read("probe/utf16.pbl", "").SequenceEqual(looksLikeText), "github: also when the Sha has to be asked for first")
            CheckEq(github.BlobRequests - before, 1, "github: the bytes always come from the blob, never from the folder answer")
            github.DamageBlobs = True
            Check(files.Read("probe/utf16.pbl", textSha) Is Nothing, "github: bytes that do not match the file's Sha are not handed on")
            github.DamageBlobs = False
            Dim random As New Random(7)
            Dim wrong As Integer = 0
            For i As Integer = 1 To 60
                Dim bytes(random.Next(0, 900)) As Byte
                random.NextBytes(bytes)
                Dim written As String = files.Write("probe/r" & i.ToString() & ".pbl", bytes, "")
                If Not files.Read("probe/r" & i.ToString() & ".pbl", written).SequenceEqual(bytes) Then wrong += 1
            Next
            CheckEq(wrong, 0, "github: 60 files of random bytes read back unchanged")
            Dim large(1024 * 1024 + 5000) As Byte
            random.NextBytes(large)
            Dim largeSha As String = files.Write("probe/large.pbl", large, "")
            Check(files.Read("probe/large.pbl", largeSha).SequenceEqual(large), "github: a file over 1 MB reads back unchanged too")
            For Each name In github.Storage.Files.Keys.Where(Function(k) k.StartsWith("probe/")).ToList()
                github.Storage.Files.Remove(name)
            Next

            Dim top As List(Of RemoteEntry) = files.List("")
            Check(top.Count = 1 AndAlso top(0).IsFolder AndAlso top(0).Name = "logs", "github: the top lists the logs folder")
            Dim month As List(Of RemoteEntry) = files.List("logs/2026-12")
            Check(month.Count = 1 AndAlso Not month(0).IsFolder AndAlso month(0).Sha = sha AndAlso month(0).Size = content.Length, "github: the month folder lists the file with its Sha and size")

            Dim changed As Byte() = Encoding.UTF8.GetBytes("changed")
            Dim sha2 As String = files.Write("logs/2026-12/abc def.pbl", changed, sha)
            Check(sha2 <> sha AndAlso files.Read("logs/2026-12/abc def.pbl", sha2).SequenceEqual(changed), "github: replacing a file with its current Sha works")
            Dim conflict As OfficeStorageException = Nothing
            Try
                files.Write("logs/2026-12/abc def.pbl", content, sha)
            Catch ex As OfficeStorageException
                conflict = ex
            End Try
            Check(conflict IsNot Nothing AndAlso conflict.IsConflict, "github: replacing it with an out-of-date Sha is reported as changed by another PC")
            conflict = Nothing
            Try
                files.Write("logs/2026-12/abc def.pbl", content, "")
            Catch ex As OfficeStorageException
                conflict = ex
            End Try
            Check(conflict IsNot Nothing AndAlso conflict.IsConflict, "github: so is writing over an existing file as if it were new")

            ' A whole round of two people through the real requests.
            Dim d1 As String = IO.Path.Combine(_tmp, "gh-dana")
            Dim d2 As String = IO.Path.Combine(_tmp, "gh-tom")
            Directory.CreateDirectory(d1)
            Directory.CreateDirectory(d2)
            github.Storage.Files.Clear()
            Dim now As New DateTime(2026, 12, 9, 15, 0, 0, DateTimeKind.Utc)
            Dim danaRows As New List(Of JobRecord) From {OfficeJobRow(1, "1001", 12, 1.2D, New DateTime(2026, 12, 8, 15, 53, 0), "Trust.pdf")}
            Dim tomRows As New List(Of JobRecord) From {OfficeJobRow(1, "1001", 30, 3D, New DateTime(2026, 12, 9, 10, 0, 0), "Deed.pdf")}
            Dim r1 As OfficeSyncResult = New OfficeSync(files, key, d1).Run(danaRows, Store.NewNameMap(), "FRONTDESK", "Dana", "1.7.21", now)
            Dim r2 As OfficeSyncResult = New OfficeSync(files, key, d2).Run(tomRows, Store.NewNameMap(), "BACKOFFICE", "Tom", "1.7.21", now)
            Dim r3 As OfficeSyncResult = New OfficeSync(files, key, d1).Run(danaRows, Store.NewNameMap(), "FRONTDESK", "Dana", "1.7.21", now)
            Check(r1.Ok AndAlso r2.Ok AndAlso r3.Ok, "github: three rounds through the requests go through - " & r1.Problem & r2.Problem & r3.Problem)
            CheckEq(r1.Uploaded.ToString() & r2.Uploaded.ToString() & r2.Downloaded.ToString() & r3.Downloaded.ToString(), "1111", "github: each sends one file and receives the other's")
            CheckEq(OfficeSync.LoadReceived(d1).Records(0).Document, "Deed.pdf", "github: Dana has Tom's job")
            CheckEq(OfficeSync.LoadReceived(d2).Records(0).Document, "Trust.pdf", "github: Tom has Dana's")
            danaRows(0).Total = 2D
            r1 = New OfficeSync(files, key, d1).Run(danaRows, Store.NewNameMap(), "FRONTDESK", "Dana", "1.7.21", now.AddMinutes(15))
            Check(r1.Ok AndAlso r1.Uploaded = 1, "github: a changed month replaces its file - " & r1.Problem)

            ' A branch in the key is used for reading and writing.
            Dim branchKey As New OfficeKey() With {.Repo = "office/billing", .Branch = "ci/office-test", .Token = "good-token", .Code = key.Code}
            Dim onBranch As New GitHubFiles(branchKey, "PrintBill/1.7.21", github.Address)
            onBranch.List("logs")
            CheckEq(github.LastBranch, "ci/office-test", "github: a branch in the key is asked for when reading")
            onBranch.Write("names/x.pbl", changed, "")
            CheckEq(github.LastBranch, "ci/office-test", "github: and named when writing")

            ' The token is refused, the repository is not there, GitHub cannot be reached.
            Dim badToken As New GitHubFiles(New OfficeKey() With {.Repo = "office/billing", .Token = "expired", .Code = key.Code}, "PrintBill/1.7.21", github.Address)
            Dim problem As OfficeStorageException = Nothing
            Try
                badToken.List("")
            Catch ex As OfficeStorageException
                problem = ex
            End Try
            Check(problem IsNot Nothing AndAlso problem.IsAccessProblem AndAlso problem.Message.Contains("access token"), "github: a refused token is an access problem, said in words")
            Dim rBad As OfficeSyncResult = New OfficeSync(badToken, key, d1).Run(danaRows, Store.NewNameMap(), "FRONTDESK", "Dana", "1.7.21", now)
            Check(Not rBad.Ok AndAlso rBad.AccessProblem, "github: and a round with it reports the same without throwing")

            Dim noRepo As New GitHubFiles(New OfficeKey() With {.Repo = "office/elsewhere", .Token = "good-token", .Code = key.Code}, "PrintBill/1.7.21", github.Address)
            problem = Nothing
            Try
                noRepo.List("")
            Catch ex As OfficeStorageException
                problem = ex
            End Try
            Check(problem IsNot Nothing AndAlso problem.IsAccessProblem AndAlso problem.Message.Contains("office/elsewhere"), "github: a repository the token cannot see is named in the message")

            Dim nowhere As New GitHubFiles(key, "PrintBill/1.7.21", "http://127.0.0.1:9")
            problem = Nothing
            Try
                nowhere.List("")
            Catch ex As OfficeStorageException
                problem = ex
            End Try
            Check(problem IsNot Nothing AndAlso Not problem.IsAccessProblem AndAlso problem.Message.StartsWith("GitHub could not be reached"), "github: no connection is not blamed on the token")
        End Using
    End Sub

    Private Sub TestStoreSettings()
        Dim path As String = IO.Path.Combine(_tmp, "settings.db")
        Using s As New Store(path)
            Dim d As AppSettings = s.LoadSettings()
            CheckEq(d.ListenPort, 9101, "default listen port")
            CheckEq(d.TargetPort, 9100, "default target port")
            CheckEq(d.BillingQueueName, "Billing Printer", "default queue name")
            Check(Not d.IsConfigured, "fresh settings are not configured")
            Check(d.PriceBw >= 0.01D AndAlso d.PriceBw <= 1D AndAlso d.PriceColor >= 0.01D AndAlso d.PriceColor <= 1D, "default prices are within 0.01 - 1.00")
            CheckEq(d.PriceBw, 0.1D, "a new PC starts at 0.10 per Black & White page")
            CheckEq(d.PriceColor, 0.25D, "a new PC starts at 0.25 per color page")

            ' Prices outside 0.01 - 1.00 cannot be saved or loaded.
            d.PriceBw = 0D
            d.PriceColor = 7.5D
            s.SaveSettings(d)
            d = s.LoadSettings()
            CheckEq(d.PriceBw, 0.01D, "a zero price is stored as 0.01")
            CheckEq(d.PriceColor, 1D, "a price over 1.00 is stored as 1.00")

            d.BillingQueueName = "Billing – Ricoh ""2nd floor"""
            d.ListenPort = 9200
            d.TargetMode = AppSettings.ModePrinter
            d.TargetPrinter = "\\server\Ricoh's MP C3004"
            d.TargetHost = "192.168.1.50"
            d.TargetPort = 9109
            d.PriceBw = 0.085D
            d.PriceColor = 0.4525D
            d.KeepSample = True
            s.SaveSettings(d)
        End Using
        Using s As New Store(path)
            Dim d As AppSettings = s.LoadSettings()
            CheckEq(d.BillingQueueName, "Billing – Ricoh ""2nd floor""", "queue name round trip")
            CheckEq(d.ListenPort, 9200, "listen port round trip")
            CheckEq(d.TargetMode, AppSettings.ModePrinter, "target mode round trip")
            CheckEq(d.TargetPrinter, "\\server\Ricoh's MP C3004", "target printer round trip")
            CheckEq(d.TargetHost, "192.168.1.50", "target host round trip")
            CheckEq(d.TargetPort, 9109, "target port round trip")
            CheckEq(d.PriceBw, 0.085D, "bw price round trip")
            CheckEq(d.PriceColor, 0.4525D, "color price round trip")
            Check(d.KeepSample, "keep sample round trip")
            Check(d.IsConfigured, "configured once a printer is chosen")
            CheckEq(d.PriceFor(True), 0.4525D, "PriceFor color")
            CheckEq(d.PriceFor(False), 0.085D, "PriceFor bw")
        End Using
    End Sub

    Private Function MakeJob(billing As String, pages As Integer, isColor As Boolean, price As Decimal, whenPrinted As DateTime, Optional doc As String = "doc") As JobRecord
        Return New JobRecord() With {
            .PrintedAt = whenPrinted, .UserName = "pat", .Computer = "FRONTDESK", .Printer = "192.168.1.50:9100",
            .Document = doc, .BillingNumber = billing, .Pages = pages, .IsColor = isColor,
            .PricePerPage = price, .Total = Pricing.Total(pages, price)}
    End Function

    Private Sub TestStoreJobs()
        Dim path As String = IO.Path.Combine(_tmp, "jobs.db")
        Using s As New Store(path)
            Dim settings As AppSettings = s.LoadSettings()
            settings.PriceBw = 0.1D
            settings.PriceColor = 0.5D
            s.SaveSettings(settings)

            Dim a As JobRecord = MakeJob("1001", 10, False, 0.1D, New DateTime(2026, 12, 1, 9, 0, 0), "Smith contract.docx")
            Dim b As JobRecord = MakeJob("1001", 4, True, 0.5D, New DateTime(2026, 12, 2, 10, 30, 0), "Smith exhibits.pdf")
            Dim c As JobRecord = MakeJob("  2002-A  ", 3, False, 0.085D, New DateTime(2026, 12, 3, 23, 59, 59), "Résumé – ""final"" O'Brien <v2> & co.pdf")
            Dim d As JobRecord = MakeJob("Müller/7", 1, True, 0.5D, New DateTime(2026, 12, 4, 0, 0, 0), "日本語のファイル.xlsx")
            s.AddJob(a) : s.AddJob(b) : s.AddJob(c) : s.AddJob(d)
            Check(a.Id > 0 AndAlso d.Id > a.Id, "ids assigned in order")

            Dim all As List(Of JobRecord) = s.GetJobs(Nothing, Nothing, "")
            CheckEq(all.Count, 4, "all jobs returned")
            CheckEq(all(0).BillingNumber, "Müller/7", "newest first")
            CheckEq(all(1).BillingNumber, "2002-A", "billing number trimmed on save")
            CheckEq(all(1).Document, "Résumé – ""final"" O'Brien <v2> & co.pdf", "document with quotes and symbols survives")
            CheckEq(all(0).Document, "日本語のファイル.xlsx", "unicode document survives")
            CheckEq(all(1).PricePerPage, 0.085D, "4-decimal price survives")
            CheckEq(all(1).Total, 0.26D, "total survives")
            CheckEq(all(3).PrintedAt, New DateTime(2026, 12, 1, 9, 0, 0), "date survives")
            Check(all(2).IsColor AndAlso Not all(3).IsColor, "color flag survives")
            CheckEq(all(3).UserName & "|" & all(3).Computer & "|" & all(3).Printer, "pat|FRONTDESK|192.168.1.50:9100", "who/where survives")

            CheckEq(s.GetJobs(New Date(2026, 12, 2), New Date(2026, 12, 3), "").Count, 2, "date range is inclusive of both days")
            CheckEq(s.GetJobs(New Date(2026, 12, 4), Nothing, "").Count, 1, "from-date only")
            CheckEq(s.GetJobs(Nothing, New Date(2026, 12, 1), "").Count, 1, "to-date only")
            CheckEq(s.GetJobs(Nothing, Nothing, "100").Count, 2, "billing filter matches part of the number")
            CheckEq(s.GetJobs(Nothing, Nothing, "müller").Count, 1, "billing filter ignores case, including accents")
            CheckEq(s.GetJobs(Nothing, Nothing, "nope").Count, 0, "billing filter with no match")
            CheckEq(s.GetJobs(Nothing, Nothing, "'; DROP TABLE jobs; --").Count, 0, "hostile filter text is harmless")
            CheckEq(s.GetJobs(Nothing, Nothing, "").Count, 4, "table still there")

            Dim recent As List(Of String) = s.RecentBillingNumbers(10)
            CheckEq(String.Join(",", recent), "Müller/7,2002-A,1001", "recent numbers newest first without repeats")
            CheckEq(s.RecentBillingNumbers(2).Count, 2, "recent numbers honours the limit")

            Dim sums As List(Of BillingSummary) = Store.Summarize(all)
            CheckEq(sums.Count, 3, "three billing numbers")
            Dim s1001 As BillingSummary = sums.First(Function(x) x.BillingNumber = "1001")
            CheckEq(s1001.Jobs, 2, "1001 jobs")
            CheckEq(s1001.BwPages, 10, "1001 bw pages")
            CheckEq(s1001.ColorPages, 4, "1001 color pages")
            CheckEq(s1001.BwAmount, 1D, "1001 bw amount")
            CheckEq(s1001.ColorAmount, 2D, "1001 color amount")
            CheckEq(s1001.Amount, 3D, "1001 amount")

            ' Search: every word must appear somewhere in billing number, document or user.
            CheckEq(Store.Search(all, "").Count, 4, "search: blank returns everything")
            CheckEq(Store.Search(all, "   ").Count, 4, "search: spaces only returns everything")
            CheckEq(Store.Search(all, "smith").Count, 2, "search: matches document, any case")
            CheckEq(Store.Search(all, "smith exhibits").Count, 1, "search: all words must match")
            CheckEq(Store.Search(all, "2002").Count, 1, "search: matches billing number")
            CheckEq(Store.Search(all, "PAT").Count, 4, "search: matches user name")
            CheckEq(Store.Search(all, "müller").Count, 1, "search: accents and case")
            CheckEq(Store.Search(all, "pat zebra").Count, 0, "search: one missing word means no match")
            CheckEq(Store.Search(all, "<v2> &").Count, 1, "search: symbols are plain text")

            ' Totals by month.
            Dim spread As New List(Of JobRecord) From {
                MakeJob("A", 10, False, 0.1D, New DateTime(2026, 11, 30, 23, 59, 59)),
                MakeJob("A", 5, True, 0.5D, New DateTime(2026, 12, 1, 0, 0, 0)),
                MakeJob("B", 2, False, 0.1D, New DateTime(2026, 12, 31, 23, 59, 59)),
                MakeJob("B", 1, True, 0.5D, New DateTime(2027, 1, 1, 0, 0, 0)),
                MakeJob("B", 4, True, 0.5D, New DateTime(2025, 12, 15, 12, 0, 0))}
            Dim months As List(Of MonthSummary) = Store.SummarizeByMonth(spread)
            CheckEq(months.Count, 4, "by month: four separate months (same month in different years stays separate)")
            CheckEq(months(0).Month, New Date(2027, 1, 1), "by month: newest first")
            CheckEq(months(3).Month, New Date(2025, 12, 1), "by month: oldest last")
            Dim dec As MonthSummary = months.First(Function(x) x.Month = New Date(2026, 12, 1))
            CheckEq(dec.Jobs, 2, "by month: December 2026 jobs (both ends of the month included)")
            CheckEq(dec.BwPages, 2, "by month: December bw pages")
            CheckEq(dec.ColorPages, 5, "by month: December color pages")
            CheckEq(dec.Amount, 2.7D, "by month: December amount")
            CheckEq(months.Sum(Function(x) x.Amount), spread.Sum(Function(x) x.Total), "by month: months add up to the grand total")
            CheckEq(Store.SummarizeByMonth(New List(Of JobRecord)()).Count, 0, "by month: no jobs, no months")

            ' Changing prices later must not touch what is already logged.
            settings.PriceBw = 9D
            settings.PriceColor = 9D
            s.SaveSettings(settings)
            Dim after As JobRecord = s.GetJobs(Nothing, Nothing, "1001").Last()
            CheckEq(after.PricePerPage, 0.1D, "old record keeps its price after a price change")
            CheckEq(after.Total, 1D, "old record keeps its total after a price change")

            ' Edit and delete.
            after.BillingNumber = " 3003 "
            after.Pages = 12
            after.IsColor = True
            after.PricePerPage = 0.5D
            after.Total = Pricing.Total(after.Pages, after.PricePerPage)
            s.UpdateJob(after)
            Dim edited As JobRecord = s.GetJobs(Nothing, Nothing, "3003").Single()
            CheckEq(edited.BillingNumber, "3003", "edit: billing number (trimmed)")
            CheckEq(edited.Pages, 12, "edit: pages")
            Check(edited.IsColor, "edit: color")
            CheckEq(edited.Total, 6D, "edit: total")
            CheckEq(edited.Document, "Smith contract.docx", "edit leaves the document alone")

            s.DeleteJob(edited.Id)
            CheckEq(s.GetJobs(Nothing, Nothing, "").Count, 3, "delete removes one record")
        End Using

        ' The file is a normal SQLite database that reopens with its data.
        Using s As New Store(path)
            CheckEq(s.GetJobs(Nothing, Nothing, "").Count, 3, "data persists across reopen")
        End Using
        Dim header() As Byte = File.ReadAllBytes(path).Take(15).ToArray()
        CheckEq(Encoding.ASCII.GetString(header), "SQLite format 3", "file is a standard SQLite database")
    End Sub

    ' --------------------------------------------------------------- analyzer

    Private Const UEL As String = ChrW(27) & "%-12345X"

    Private Function WriteTemp(name As String, data As Byte()) As String
        Dim p As String = Path.Combine(_tmp, name)
        File.WriteAllBytes(p, data)
        Return p
    End Function

    Private Function Ascii(text As String) As Byte()
        Return Encoding.GetEncoding("ISO-8859-1").GetBytes(text)
    End Function

    Private Function Concat(ParamArray parts()() As Byte) As Byte()
        Dim ms As New MemoryStream()
        For Each p In parts
            ms.Write(p, 0, p.Length)
        Next
        Return ms.ToArray()
    End Function

    ''' <summary>A small hand-built PCL XL stream: 2 pages, each with PageCopies=2, plus data full of 0x44 bytes.</summary>
    Private Function SyntheticXl(colorSpace As Byte) As Byte()
        Dim ms As New MemoryStream()
        Dim header() As Byte = Ascii(") HP-PCL XL;3;0;Comment synthetic" & ChrW(10))
        ms.Write(header, 0, header.Length)
        ms.WriteByte(&H41)                                        ' BeginSession
        For page As Integer = 1 To 2
            ms.WriteByte(&H43)                                    ' BeginPage
            ms.Write(New Byte() {&HC0, colorSpace, &HF8, 3, &H6A}, 0, 5)   ' ColorSpace, SetColorSpace
            ms.Write(New Byte() {&HC8, &HC0, 5, &H44, &H44, &H44, &H44, &H44, &HF8, 11, &H63}, 0, 11) ' ubyte array of 0x44s
            ms.Write(New Byte() {&HC9, &HC1, 3, 0, &H44, &H44, &H44, &H44, &H44, &H44, &HF8, 11, &H63}, 0, 13) ' uint16 array, 16-bit length
            ms.Write(New Byte() {&HFA, 100, 0, 0, 0}, 0, 5)       ' embedded data, 100 bytes
            For i As Integer = 1 To 100
                ms.WriteByte(&H44)
            Next
            ms.Write(New Byte() {&HFB, 7, &H44, &H44, &H44, &H44, &H44, &H44, &H44}, 0, 9) ' short embedded data
            ms.Write(New Byte() {&HD1, &H44, 0, &H44, 0, &HF8, 76, &H6B}, 0, 8)     ' xy point then an operator
            ms.Write(New Byte() {&HE1, &H44, 0, &H44, 0, &H44, 0, &H44, 0, &HF8, 65, &HA1}, 0, 12) ' box then an operator
            ms.Write(New Byte() {&HC1, 2, 0, &HF8, 49, &H44}, 0, 6)  ' PageCopies=2, EndPage
        Next
        ms.WriteByte(&H42)                                        ' EndSession
        Return ms.ToArray()
    End Function

    Private Sub TestAnalyzerSynthetic()
        ' PCL XL with page copies and misleading data bytes.
        Dim a As JobAnalysis = JobAnalyzer.Analyze(WriteTemp("xl.prn", Concat(
            Ascii(UEL & "@PJL JOB NAME=""Invoice 42""" & vbCrLf & "@PJL SET USERNAME=""pat""" & vbCrLf & "@PJL ENTER LANGUAGE=PCLXL" & vbCrLf),
            SyntheticXl(2), Ascii(UEL & "@PJL EOJ" & vbCrLf & UEL))))
        CheckEq(a.Language, "PCL 6", "xl: language")
        CheckEq(a.Pages, 4, "xl: 2 pages x PageCopies 2, data bytes not counted")
        CheckEq(a.BilledPages, 4, "xl: billed pages")
        CheckEq(a.JobName, "Invoice 42", "xl: job name from PJL")
        CheckEq(a.UserName, "pat", "xl: user name from PJL")
        Check(a.ColorHint.HasValue AndAlso a.ColorHint.Value, "xl: RGB color space gives a color hint")

        ' Same but gray color space and no PJL at all.
        a = JobAnalyzer.Analyze(WriteTemp("xl-gray.prn", SyntheticXl(1)))
        CheckEq(a.Language, "PCL 6", "xl gray: sniffed without PJL")
        CheckEq(a.Pages, 4, "xl gray: pages")
        Check(a.ColorHint.HasValue AndAlso Not a.ColorHint.Value, "xl gray: gray color space gives a B&W hint")

        ' PJL copies are not applied twice when the page data already repeats pages.
        a = JobAnalyzer.Analyze(WriteTemp("xl-copies.prn", Concat(
            Ascii(UEL & "@PJL SET COPIES=2" & vbCrLf & "@PJL ENTER LANGUAGE=PCLXL" & vbCrLf), SyntheticXl(2), Ascii(UEL))))
        CheckEq(a.BilledPages, 4, "xl: PJL copies ignored when page copies are in the data")

        ' PJL header settings.
        a = JobAnalyzer.Analyze(WriteTemp("pjl.prn", Concat(
            Ascii(UEL & "@PJL COMMENT hello" & vbCrLf & "@PJL SET QTY = 3" & vbCrLf & "@PJL SET COLORMODE=MONO" & vbCrLf &
                  "@PJL SET RENDERMODE=COLOR" & vbCrLf & "@PJL ENTER LANGUAGE = POSTSCRIPT" & vbCrLf &
                  "%!PS-Adobe-3.0" & vbLf & "%%Pages: (atend)" & vbLf & "%%Page: 1 1" & vbLf & "showpage" & vbLf &
                  "%%Page: 2 2" & vbLf & "showpage" & vbLf & "%%Trailer" & vbLf & "%%Pages: 2" & vbLf & "%%EOF" & vbLf & ChrW(4) & UEL))))
        CheckEq(a.Language, "PostScript", "pjl+ps: language")
        CheckEq(a.Pages, 2, "pjl+ps: page markers counted")
        CheckEq(a.Copies, 3, "pjl+ps: QTY read as copies")
        CheckEq(a.BilledPages, 6, "pjl+ps: pages x copies")
        Check(a.ColorHint.HasValue AndAlso Not a.ColorHint.Value, "pjl: a black-and-white switch wins over a color one")

        ' PostScript without page markers but with a declared count and copies in the code.
        a = JobAnalyzer.Analyze(WriteTemp("ps.prn", Ascii("%!PS-Adobe-3.0" & vbLf & "%%Pages: 7" & vbLf &
            "<< /NumCopies 2 >> setpagedevice" & vbLf & "showpage" & vbLf)))
        CheckEq(a.Pages, 14, "ps: declared pages x NumCopies")
        CheckEq(a.Copies, 1, "ps: copies already applied")

        ' PCL 5: form feeds inside raster data and font data must not count.
        Dim e As String = ChrW(27)
        Dim raster As String = New String(ChrW(12), 50)
        Dim pcl As String = e & "E" & e & "&l2X" & e & "&l0O" & e & "(8U" & e & "(s0p12h0s0b4099T" &
            "Page one" & ChrW(12) &
            e & "*r1A" & e & "*b50W" & raster & e & "*b50W" & raster & e & "*rB" & ChrW(12) &
            e & ")s10W" & New String(ChrW(12), 10) & "Page three" & e & "&p4X" & New String(ChrW(12), 4) &
            e & "*p300x400Y" & e & "%0BINSP1PA0,0PD100,100;" & e & "%0A" &
            e & "E"
        a = JobAnalyzer.Analyze(WriteTemp("pcl5.prn", Ascii(UEL & "@PJL ENTER LANGUAGE=PCL" & vbCrLf & pcl & UEL)))
        CheckEq(a.Language, "PCL 5", "pcl5: language")
        CheckEq(a.Pages, 6, "pcl5: 3 pages (last ejected by reset) x 2 copies; data bytes not counted")

        ' PCL 5 sniffed with no PJL, combined escape sequence with lower-case continuation.
        a = JobAnalyzer.Analyze(WriteTemp("pcl5b.prn", Ascii(e & "E" & e & "&l1o2a3X" & "A" & ChrW(12) & "B" & ChrW(12) & e & "E")))
        CheckEq(a.Pages, 6, "pcl5: combined sequence sets 3 copies; 2 pages")

        ' A language PrintBill cannot read is reported as unknown, not guessed.
        a = JobAnalyzer.Analyze(WriteTemp("ufr.prn", Concat(Ascii(UEL & "@PJL SET COPIES=2" & vbCrLf & "@PJL ENTER LANGUAGE=UFR2" & vbCrLf),
                                                             New Byte() {1, 2, 3, 12, 12, 12, &H44, &H44}, Ascii(UEL))))
        CheckEq(a.Pages, 0, "unknown language: page count unknown")
        CheckEq(a.BilledPages, 0, "unknown language: billed pages unknown")
        CheckEq(a.Language, "Unknown", "unknown language: named unknown")
    End Sub

    ''' <summary>
    ''' The analyser runs on the thread that receives print jobs, so whatever a job contains it has to come back,
    ''' and soon: real jobs with bytes flipped, cut short or doubled, and plain noise dressed up as each language.
    ''' </summary>
    Private Sub TestAnalyzerFuzz(folder As String)
        Dim seeds As New List(Of Byte())()
        If folder IsNot Nothing AndAlso Directory.Exists(folder) Then
            For Each sample In Directory.GetFiles(folder, "*.prn")
                seeds.Add(File.ReadAllBytes(sample))
            Next
        End If
        seeds.Add(Ascii(UEL & "@PJL SET COPIES=3" & vbCrLf & "@PJL ENTER LANGUAGE=PCL" & vbCrLf & ChrW(27) & "E" & ChrW(27) & "&l1X" & "page one" & ChrW(12) & ChrW(27) & "E" & UEL))
        seeds.Add(Ascii("%!PS-Adobe-3.0" & vbLf & "%%Pages: 4" & vbLf & "%%Page: 1 1" & vbLf & "showpage" & vbLf & "%%EOF" & vbLf))
        Dim rnd As New Random(20261211)
        Dim slowest As Long = 0
        Dim stuck As Integer = 0
        Dim threw As Integer = 0
        Dim runs As Integer = 0
        Dim clock As New Diagnostics.Stopwatch()
        For i As Integer = 1 To 1200
            Dim data As Byte()
            Dim source As Byte() = seeds(rnd.Next(seeds.Count))
            Select Case i Mod 6
                Case 0
                    ' Cut short at a random place.
                    data = source.Take(rnd.Next(1, source.Length)).ToArray()
                Case 1
                    ' A handful of bytes changed.
                    data = DirectCast(source.Clone(), Byte())
                    For k As Integer = 1 To rnd.Next(1, 40)
                        data(rnd.Next(data.Length)) = CByte(rnd.Next(256))
                    Next
                Case 2
                    ' A stretch overwritten with 0xFF or 0x00 (lengths that claim the impossible).
                    data = DirectCast(source.Clone(), Byte())
                    Dim at As Integer = rnd.Next(data.Length)
                    Dim fill As Byte = If(rnd.Next(2) = 0, CByte(255), CByte(0))
                    For k As Integer = at To Math.Min(data.Length - 1, at + rnd.Next(1, 64))
                        data(k) = fill
                    Next
                Case 3
                    ' Two jobs stuck together, the second one cut.
                    Dim other As Byte() = seeds(rnd.Next(seeds.Count))
                    data = Concat(source, other.Take(rnd.Next(1, other.Length)).ToArray())
                Case 4
                    ' Noise behind a real job's first bytes.
                    Dim junk(rnd.Next(1, 30000)) As Byte
                    rnd.NextBytes(junk)
                    data = Concat(source.Take(Math.Min(source.Length, rnd.Next(8, 400))).ToArray(), junk)
                Case Else
                    ' The escape character again and again, with noise between.
                    Dim noisy(rnd.Next(1, 20000)) As Byte
                    rnd.NextBytes(noisy)
                    For k As Integer = 0 To noisy.Length - 1 Step rnd.Next(1, 9)
                        noisy(k) = 27
                    Next
                    data = noisy
            End Select
            Dim path As String = WriteTemp("fuzz.prn", data)
            Dim result As JobAnalysis = Nothing
            Dim failed As Boolean = False
            Dim worker As New Thread(Sub()
                                         Try
                                             result = JobAnalyzer.Analyze(path)
                                         Catch
                                             failed = True
                                         End Try
                                     End Sub)
            worker.IsBackground = True
            clock.Restart()
            worker.Start()
            If Not worker.Join(5000) Then
                stuck += 1
                Console.WriteLine("  analyser did not come back for fuzz input " & i.ToString() & " (" & data.Length.ToString() & " bytes)")
                Continue For
            End If
            slowest = Math.Max(slowest, clock.ElapsedMilliseconds)
            runs += 1
            If failed OrElse result Is Nothing OrElse result.Pages < 0 OrElse result.BilledPages < 0 Then threw += 1
        Next
        CheckEq(stuck, 0, "analyser fuzz: every one of 1,200 damaged jobs was answered (none hung)")
        CheckEq(threw, 0, "analyser fuzz: none raised an error or gave a negative page count")
        Check(slowest < 3000, "analyser fuzz: the slowest took " & slowest.ToString() & " ms")
    End Sub

    Private Sub TestAnalyzerBadInput()
        Dim a As JobAnalysis = JobAnalyzer.Analyze(WriteTemp("empty.prn", New Byte() {}))
        CheckEq(a.Pages, 0, "empty file: unknown")

        a = JobAnalyzer.Analyze(Path.Combine(_tmp, "does-not-exist.prn"))
        CheckEq(a.Pages, 0, "missing file: unknown, no exception")

        Dim rnd As New Random(12345)
        For i As Integer = 1 To 40
            Dim junk(rnd.Next(1, 20000)) As Byte
            rnd.NextBytes(junk)
            ' Half the time, dress the junk up as a known language so the walkers run on it.
            Dim data() As Byte = junk
            Select Case i Mod 4
                Case 1 : data = Concat(Ascii(UEL & "@PJL ENTER LANGUAGE=PCLXL" & vbCrLf & ") HP-PCL XL;2;0" & ChrW(10)), junk)
                Case 2 : data = Concat(Ascii(UEL & "@PJL ENTER LANGUAGE=PCL" & vbCrLf), junk)
                Case 3 : data = Concat(Ascii("%!PS-Adobe-3.0" & vbLf), junk)
            End Select
            a = JobAnalyzer.Analyze(WriteTemp("junk.prn", data))
            Check(a IsNot Nothing AndAlso a.Pages >= 0 AndAlso a.BilledPages >= 0, "junk input " & i.ToString() & " handled")
        Next

        ' Lengths that point far past the end of the file.
        a = JobAnalyzer.Analyze(WriteTemp("overrun.prn", Concat(Ascii(") HP-PCL XL;2;0" & ChrW(10)), New Byte() {&HFA, &HFF, &HFF, &HFF, &H7F, &H44})))
        Check(a IsNot Nothing, "xl: oversized data length handled")
        a = JobAnalyzer.Analyze(WriteTemp("overrun5.prn", Ascii(ChrW(27) & "E" & ChrW(27) & "*b99999999W" & "abc")))
        Check(a IsNot Nothing, "pcl5: oversized data length handled")
        a = JobAnalyzer.Analyze(WriteTemp("pjl-only.prn", Ascii(UEL & "@PJL SET COPIES=2" & vbCrLf & "@PJL EOJ")))
        CheckEq(a.Pages, 0, "PJL with no page data: zero pages")
    End Sub

    Private Sub TestAnalyzerSamples(folder As String)
        ' Real printer-language output produced by Ghostscript from a 5-page document.
        Dim a As JobAnalysis = JobAnalyzer.Analyze(Path.Combine(folder, "five-pxlcolor.prn"))
        CheckEq(a.Language, "PCL 6", "pxlcolor: language")
        CheckEq(a.Pages, 5, "pxlcolor: 5 pages")
        Check(a.ColorHint.HasValue AndAlso a.ColorHint.Value, "pxlcolor: color hint")

        a = JobAnalyzer.Analyze(Path.Combine(folder, "five-pxlmono.prn"))
        CheckEq(a.Pages, 5, "pxlmono: 5 pages")
        Check(a.ColorHint.HasValue AndAlso Not a.ColorHint.Value, "pxlmono: B&W hint")

        a = JobAnalyzer.Analyze(Path.Combine(folder, "five-ljet4.prn"))
        CheckEq(a.Language, "PCL 5", "ljet4: language")
        CheckEq(a.Pages, 5, "ljet4: 5 pages of compressed raster")

        a = JobAnalyzer.Analyze(Path.Combine(folder, "five-cljet5.prn"))
        CheckEq(a.Language, "PCL 5", "cljet5: language")
        CheckEq(a.Pages, 5, "cljet5: 5 pages of color raster")

        a = JobAnalyzer.Analyze(Path.Combine(folder, "five-ps2write.prn"))
        CheckEq(a.Language, "PostScript", "ps2write: language")
        CheckEq(a.Pages, 5, "ps2write: 5 pages")

        ' The same real job wrapped the way a driver asks for 3 copies.
        Dim wrapped As String = WriteTemp("wrapped.prn", Concat(Ascii(UEL & "@PJL SET COPIES=3" & vbCrLf), File.ReadAllBytes(Path.Combine(folder, "five-pxlcolor.prn"))))
        a = JobAnalyzer.Analyze(wrapped)
        CheckEq(a.BilledPages, 15, "pxlcolor with PJL COPIES=3: 15 billed pages")

        ' Cut a real job off in the middle: must not throw, and must not report more than 5.
        Dim whole() As Byte = File.ReadAllBytes(Path.Combine(folder, "five-ljet4.prn"))
        a = JobAnalyzer.Analyze(WriteTemp("cut.prn", whole.Take(whole.Length \ 2).ToArray()))
        Check(a.Pages >= 0 AndAlso a.Pages <= 5, "truncated job handled")
    End Sub

    ' ----------------------------------------------------- hold and release

    Private Function Sha(data As Byte()) As String
        Using h As SHA256 = SHA256.Create()
            Return BitConverter.ToString(h.ComputeHash(data))
        End Using
    End Function

    Private Sub SendBytes(port As Integer, data As Byte())
        Using c As New TcpClient()
            c.Connect(IPAddress.Loopback, port)
            Using ns As NetworkStream = c.GetStream()
                Dim offset As Integer = 0
                While offset < data.Length
                    Dim n As Integer = Math.Min(8192, data.Length - offset)
                    ns.Write(data, offset, n)
                    offset += n
                End While
            End Using
        End Using
    End Sub

    ''' <summary>Stands in for the real printer: accepts one connection and keeps everything sent.</summary>
    Private NotInheritable Class FakePrinter
        Public ReadOnly Port As Integer
        Public Received As Byte() = New Byte() {}
        Public ReadOnly Done As New ManualResetEvent(False)
        Private ReadOnly _l As TcpListener

        Public Sub New()
            _l = New TcpListener(IPAddress.Loopback, 0)
            _l.Start()
            Port = DirectCast(_l.LocalEndpoint, IPEndPoint).Port
            Dim t As New Thread(Sub()
                                    Try
                                        Using c As TcpClient = _l.AcceptTcpClient()
                                            Dim ms As New MemoryStream()
                                            c.GetStream().CopyTo(ms)
                                            Received = ms.ToArray()
                                        End Using
                                    Catch
                                    End Try
                                    Done.Set()
                                End Sub)
            t.IsBackground = True
            t.Start()
        End Sub

        Public Sub Close()
            _l.Stop()
        End Sub
    End Class

    Private Sub TestHoldAndRelease()
        Dim holdDir As String = Path.Combine(_tmp, "hold1")
        Dim queue As New HoldQueue(holdDir)
        Dim received As New List(Of HeldJob)()
        Dim gate As New AutoResetEvent(False)

        Using listener As New PortListener(0, queue)
            listener.Probe = Function() New WindowsJobInfo() With {.Document = "Quarterly report.docx", .Owner = "pat", .Pages = 7, .Copies = 2, .Color = True}
            AddHandler listener.JobReceived, Sub(j)
                                                 SyncLock received
                                                     received.Add(j)
                                                 End SyncLock
                                                 gate.Set()
                                             End Sub
            listener.Start()
            Check(listener.IsRunning AndAlso listener.ActualPort > 0, "listener started on a port")

            ' A 3 MB job in a language PrintBill cannot read, containing every byte value.
            Dim payload(3 * 1024 * 1024 - 1) As Byte
            Dim rnd As New Random(7)
            rnd.NextBytes(payload)
            Dim job1() As Byte = Concat(Ascii(UEL & "@PJL ENTER LANGUAGE=MYSTERY" & vbCrLf), payload, Ascii(UEL))
            SendBytes(listener.ActualPort, job1)
            Check(gate.WaitOne(15000), "first job announced")

            ' A second, readable job straight after.
            Dim job2() As Byte = Concat(Ascii(UEL & "@PJL SET RENDERMODE=GRAYSCALE" & vbCrLf & "@PJL ENTER LANGUAGE=PCLXL" & vbCrLf), SyntheticXl(1), Ascii(UEL))
            SendBytes(listener.ActualPort, job2)
            Check(gate.WaitOne(15000), "second job announced")

            CheckEq(received.Count, 2, "two jobs held")
            If received.Count = 2 Then
                Dim h1 As HeldJob = received(0)
                Dim h2 As HeldJob = received(1)
                CheckEq(Sha(File.ReadAllBytes(h1.DataPath)), Sha(job1), "held data is byte-for-byte what was sent (3 MB)")
                CheckEq(h1.Bytes, CLng(job1.Length), "byte count recorded")
                CheckEq(h1.Document, "Quarterly report.docx", "document name taken from Windows")
                CheckEq(h1.Owner, "pat", "owner taken from Windows")
                CheckEq(h1.SuggestedPages, 14, "unknown language falls back to Windows pages x copies")
                CheckEq(h1.PageSource, "reported by Windows", "page source says Windows")
                Check(h1.SuggestedColor.HasValue AndAlso h1.SuggestedColor.Value, "color suggestion falls back to Windows")
                Check(String.CompareOrdinal(h1.Id, h2.Id) < 0, "jobs keep their arrival order")

                CheckEq(Sha(File.ReadAllBytes(h2.DataPath)), Sha(job2), "second job held intact")
                CheckEq(h2.SuggestedPages, 4, "readable job uses the count from the data, not Windows")
                Check(h2.SuggestedColor.HasValue AndAlso Not h2.SuggestedColor.Value, "B&W stated in the job wins over the Windows setting")

                ' Release to the "printer".
                Dim printer As New FakePrinter()
                Dim lastSent As Long = 0, lastTotal As Long = 0
                Forwarder.SendToIp("127.0.0.1", printer.Port, h1.DataPath, Sub(sent, total)
                                                                                 lastSent = sent
                                                                                 lastTotal = total
                                                                             End Sub)
                Check(printer.Done.WaitOne(15000), "printer received the job")
                printer.Close()
                CheckEq(Sha(printer.Received), Sha(job1), "printer got byte-for-byte what the PC sent")
                CheckEq(lastSent, CLng(job1.Length), "progress reached the full size")
                CheckEq(lastTotal, CLng(job1.Length), "progress total is the file size")

                ' Printer switched off: clear error, job still held.
                Dim deadPort As Integer
                Dim probe As New TcpListener(IPAddress.Loopback, 0)
                probe.Start()
                deadPort = DirectCast(probe.LocalEndpoint, IPEndPoint).Port
                probe.Stop()
                Dim failed As Boolean = False
                Try
                    Forwarder.SendToIp("127.0.0.1", deadPort, h2.DataPath, Nothing)
                Catch ex As IOException
                    failed = True
                    Check(ex.Message.Contains("127.0.0.1:" & deadPort.ToString()), "error names the printer address: " & ex.Message)
                End Try
                Check(failed, "unreachable printer raises an error")
                Check(File.Exists(h2.DataPath), "job is still held after a failed release")

                queue.Remove(h1)
                Check(Not File.Exists(h1.DataPath) AndAlso Not File.Exists(h1.InfoPath), "printed job's files are removed")
            End If
        End Using
    End Sub

    Private Sub TestHoldQueueRestart()
        Dim holdDir As String = Path.Combine(_tmp, "hold2")
        Dim queue As New HoldQueue(holdDir)
        Dim gate As New AutoResetEvent(False)
        Using listener As New PortListener(0, queue)
            listener.Probe = Function() New WindowsJobInfo() With {.Document = "Line one" & vbCrLf & "=tricky=name", .Owner = "sam", .Pages = 3, .Copies = 1, .Color = False}
            AddHandler listener.JobReceived, Sub(j) gate.Set()
            listener.Start()
            SendBytes(listener.ActualPort, Concat(Ascii(UEL & "@PJL ENTER LANGUAGE=PCLXL" & vbCrLf), SyntheticXl(2), Ascii(UEL)))
            Check(gate.WaitOne(15000), "job one held")
            Thread.Sleep(20)
            SendBytes(listener.ActualPort, Ascii("some bytes in no known language"))
            Check(gate.WaitOne(15000), "job two held")
        End Using

        ' Leftovers from a crash mid-receive, and an empty file.
        File.WriteAllBytes(Path.Combine(holdDir, "20260101-000000-000-0001.prn.part"), New Byte() {1, 2, 3})
        File.WriteAllBytes(Path.Combine(holdDir, "20200101-000000-000-0001.prn"), New Byte() {})

        ' "Restart": a brand-new queue object over the same folder.
        Dim reopened As New HoldQueue(holdDir)
        Dim pending As List(Of HeldJob) = reopened.LoadPending()
        CheckEq(pending.Count, 2, "both held jobs come back after a restart")
        If pending.Count = 2 Then
            CheckEq(pending(0).Document, "Line one  =tricky=name", "document name restored (line breaks flattened)")
            CheckEq(pending(0).Owner, "sam", "owner restored")
            CheckEq(pending(0).SuggestedPages, 4, "page count re-read from the data")
            Check(pending(0).WindowsColor.HasValue AndAlso Not pending(0).WindowsColor.Value, "Windows color setting restored")
            CheckEq(pending(1).SuggestedPages, 3, "second job falls back to restored Windows count")
            Check(String.CompareOrdinal(pending(0).Id, pending(1).Id) < 0, "oldest first")
        End If
        CheckEq(Directory.GetFiles(holdDir, "*.part").Length, 0, "half-received leftovers are cleaned up")
        Check(Not File.Exists(Path.Combine(holdDir, "20200101-000000-000-0001.prn")), "empty job file is cleaned up")

        For Each j In pending
            reopened.Remove(j)
        Next
        CheckEq(New HoldQueue(holdDir).LoadPending().Count, 0, "nothing pending once jobs are removed")
    End Sub

    ''' <summary>A print log that cannot be read is kept under another name and a new one is begun; a good one is left alone.</summary>
    Private Sub TestStoreDamaged()
        Dim good As String = IO.Path.Combine(_tmp, "aside-good.db")
        Using s As New Store(good)
            s.AddJob(New JobRecord() With {.PrintedAt = New DateTime(2026, 12, 1, 9, 0, 0), .UserName = "pat", .Computer = "PC", .Printer = "P", .Document = "Kept.docx",
                                           .BillingNumber = "1001", .Pages = 2, .IsColor = False, .PricePerPage = 0.1D, .Total = 0.2D})
        End Using
        Dim note As String = "x"
        Using s As Store = Store.OpenOrSetAside(good, note)
            CheckEq(note, "", "damaged log: a good print log is not set aside")
            CheckEq(s.GetJobs(Nothing, Nothing, "").Count, 1, "damaged log: and its jobs are all there")
        End Using
        CheckEq(Directory.GetFiles(_tmp, "aside-good.db.damaged-*").Length, 0, "damaged log: nothing was renamed")

        ' A file that is not a database at all.
        Dim bad As String = IO.Path.Combine(_tmp, "aside-bad.db")
        Dim junk(8191) As Byte
        Dim random As New Random(11)
        random.NextBytes(junk)
        File.WriteAllBytes(bad, junk)
        Using s As Store = Store.OpenOrSetAside(bad, note)
            Check(note.Length > 0 AndAlso File.Exists(note), "damaged log: an unreadable file is kept under another name - " & note)
            Check(File.ReadAllBytes(note).SequenceEqual(junk), "damaged log: the kept file is the same bytes, nothing was thrown away")
            CheckEq(s.GetJobs(Nothing, Nothing, "").Count, 0, "damaged log: a new, empty print log is in its place")
            s.AddJob(New JobRecord() With {.PrintedAt = DateTime.Now, .UserName = "pat", .Computer = "PC", .Printer = "P", .Document = "After.docx",
                                           .BillingNumber = "1001", .Pages = 1, .IsColor = False, .PricePerPage = 0.1D, .Total = 0.1D})
            CheckEq(s.GetJobs(Nothing, Nothing, "").Count, 1, "damaged log: and it can be written to")
        End Using

        ' A real print log with its middle overwritten: it opens, and fails when it is read.
        Dim torn As String = IO.Path.Combine(_tmp, "aside-torn.db")
        Using s As New Store(torn)
            For i As Integer = 1 To 300
                s.AddJob(New JobRecord() With {.PrintedAt = New DateTime(2026, 11, 1).AddHours(i), .UserName = "pat", .Computer = "PC", .Printer = "P",
                                               .Document = "Document number " & i.ToString() & " with a fairly long name.docx", .BillingNumber = (1000 + i Mod 7).ToString(),
                                               .Pages = i, .IsColor = i Mod 2 = 0, .PricePerPage = 0.1D, .Total = i * 0.1D})
            Next
        End Using
        Dim bytes As Byte() = File.ReadAllBytes(torn)
        For i As Integer = 100 To bytes.Length - 1
            bytes(i) = CByte(random.Next(256))
        Next
        File.WriteAllBytes(torn, bytes)
        Dim opened As Store = Nothing
        Dim refused As String = ""
        Try
            opened = Store.OpenOrSetAside(torn, note)
        Catch ex As Exception
            refused = ex.Message
        End Try
        Check(opened IsNot Nothing, "damaged log: a print log damaged in the middle still lets PrintBill start - " & refused)
        If opened IsNot Nothing Then
            Check(note.Length > 0 AndAlso File.Exists(note), "damaged log: the damaged one is kept - " & note)
            CheckEq(opened.GetJobs(Nothing, Nothing, "").Count, 0, "damaged log: with a new one in its place")
            opened.Dispose()
        End If

        Check(Store.IsDamage("Database error: database disk image is malformed") AndAlso Store.IsDamage("Database error: file is not a database"), "damaged log: SQLite's words for damage are recognised")
        Check(Not Store.IsDamage("Database error: database is locked") AndAlso Not Store.IsDamage("Database error: disk I/O error") AndAlso Not Store.IsDamage(Nothing),
              "damaged log: a print log that is only busy or unreachable is never set aside")
    End Sub

    ''' <summary>When the listening socket itself gives out, the listener says so and stops, so a new one can be started.</summary>
    Private Sub TestListenerFault()
        Dim queue As New HoldQueue(Path.Combine(_tmp, "hold-fault"))
        Dim said As String = Nothing
        Dim gate As New ManualResetEvent(False)
        Dim listener As New PortListener(0, queue)
        AddHandler listener.Faulted, Sub(m)
                                         said = m
                                         gate.Set()
                                     End Sub
        listener.Start()
        Dim port As Integer = listener.ActualPort
        Check(listener.IsRunning, "listener fault: running to begin with")
        ' Pull the socket out from under it, the way a failure in Windows' networking would.
        Dim inner As TcpListener = DirectCast(GetType(PortListener).GetField("_listener", Reflection.BindingFlags.NonPublic Or Reflection.BindingFlags.Instance).GetValue(listener), TcpListener)
        Dim socketField As Reflection.FieldInfo = GetType(TcpListener).GetField("_serverSocket", Reflection.BindingFlags.NonPublic Or Reflection.BindingFlags.Instance)
        If socketField Is Nothing Then socketField = GetType(TcpListener).GetField("m_ServerSocket", Reflection.BindingFlags.NonPublic Or Reflection.BindingFlags.Instance)
        DirectCast(socketField.GetValue(inner), Socket).Close()
        Check(gate.WaitOne(15000), "listener fault: the listener reports that its port stopped answering")
        Check(said IsNot Nothing AndAlso said.Contains("stopped answering"), "listener fault: in plain words - " & said)
        Check(Not listener.IsRunning, "listener fault: and no longer claims to be running")
        ' A new listener can take the same port straight away.
        Dim received As New ManualResetEvent(False)
        Using fresh As New PortListener(port, queue)
            AddHandler fresh.JobReceived, Sub(j) received.Set()
            fresh.Start()
            SendBytes(port, Ascii("job after the fault"))
            Check(received.WaitOne(15000), "listener fault: a new listener on the same port receives the next job")
        End Using
        listener.Dispose()
    End Sub

    Private Sub TestListenerEdges()
        Dim queue As New HoldQueue(Path.Combine(_tmp, "hold3"))
        Dim count As Integer = 0
        Dim failures As New List(Of String)()
        Dim gate As New AutoResetEvent(False)
        Using listener As New PortListener(0, queue)
            AddHandler listener.JobReceived, Sub(j)
                                                 Interlocked.Increment(count)
                                                 gate.Set()
                                             End Sub
            AddHandler listener.ReceiveFailed, Sub(m)
                                                   SyncLock failures
                                                       failures.Add(m)
                                               End SyncLock
                                               End Sub
            listener.IdleTimeoutMs = 700
            listener.Start()

            ' Port already in use: a second listener must fail with a clear message and not disturb the first.
            Dim second As New PortListener(listener.ActualPort, queue)
            Dim threw As Boolean = False
            Try
                second.Start()
            Catch ex As InvalidOperationException
                threw = True
                Check(ex.Message.Contains("already in use"), "port-in-use message is plain: " & ex.Message)
            End Try
            Check(threw, "second listener on the same port is refused")
            Check(Not second.IsRunning, "refused listener is not running")

            ' A connection that sends nothing is not a job.
            Using c As New TcpClient()
                c.Connect(IPAddress.Loopback, listener.ActualPort)
            End Using
            Check(Not gate.WaitOne(600), "empty connection does not create a job")

            ' A connection that stalls part-way is dropped, not held as a half job.
            Using c As New TcpClient()
                c.Connect(IPAddress.Loopback, listener.ActualPort)
                c.GetStream().Write(New Byte() {1, 2, 3, 4}, 0, 4)
                Check(Not gate.WaitOne(2500), "stalled connection does not create a job")
            End Using
            CheckEq(Directory.GetFiles(queue.Folder).Length, 0, "nothing left in the hold folder after a dropped job")
            CheckEq(failures.Count, 1, "the dropped job is reported once")

            ' And the listener still works afterwards.
            SendBytes(listener.ActualPort, Ascii("job after the bad ones"))
            Check(gate.WaitOne(15000), "listener keeps working after bad connections")
            CheckEq(count, 1, "exactly one real job")

            listener.Stop()
            Check(Not listener.IsRunning, "listener stops")
            Dim refused As Boolean = False
            Try
                SendBytes(listener.ActualPort, New Byte() {1})
            Catch ex As Exception
                refused = True
            End Try
            Check(refused, "nothing is listening after Stop")
        End Using
    End Sub

    ''' <summary>A caller that opens the port and says nothing must not keep print jobs waiting for long.</summary>
    Private Sub TestListenerSilentCaller()
        Dim queue As New HoldQueue(Path.Combine(_tmp, "hold-silent"))
        Dim arrived As New Concurrent.BlockingCollection(Of HeldJob)()
        Dim failures As Integer = 0
        Using listener As New PortListener(0, queue)
            AddHandler listener.JobReceived, Sub(j) arrived.Add(j)
            AddHandler listener.ReceiveFailed, Sub(m) Interlocked.Increment(failures)
            listener.IdleTimeoutMs = 20000
            listener.FirstByteTimeoutMs = 500
            listener.Start()

            ' Somebody opens the port and keeps it open without a word; a real job is sent right behind it.
            Dim watch As Stopwatch = Stopwatch.StartNew()
            Using silent As New TcpClient()
                silent.Connect(IPAddress.Loopback, listener.ActualPort)
                Dim sender As New Thread(Sub() SendBytes(listener.ActualPort, Ascii("the job behind the silent caller")))
                sender.IsBackground = True
                sender.Start()
                Dim job As HeldJob = Nothing
                Check(arrived.TryTake(job, 6000), "silent caller: the job behind it arrives while the silent caller still has its connection open")
                Check(watch.ElapsedMilliseconds < 5000, "silent caller: after about half a second, not the idle time of 20 seconds (" & watch.ElapsedMilliseconds.ToString() & " ms)")
                If job IsNot Nothing Then
                    CheckEq(File.ReadAllText(job.DataPath), "the job behind the silent caller", "silent caller: and it is whole")
                    queue.Remove(job)
                End If
            End Using
            CheckEq(failures, 0, "silent caller: a caller that never sent anything is not reported as a failed job")

            ' A job that begins within the limit and then pauses for longer than it is still received whole:
            ' once it has begun, only the idle time counts.
            Using slow As New TcpClient()
                slow.Connect(IPAddress.Loopback, listener.ActualPort)
                Thread.Sleep(200)
                Dim first As Byte() = Ascii("first half, ")
                slow.GetStream().Write(first, 0, first.Length)
                Thread.Sleep(1200)
                Dim second As Byte() = Ascii("second half")
                slow.GetStream().Write(second, 0, second.Length)
            End Using
            Dim slowJob As HeldJob = Nothing
            Check(arrived.TryTake(slowJob, 6000), "silent caller: a job that pauses after it has begun still arrives")
            If slowJob IsNot Nothing Then CheckEq(File.ReadAllText(slowJob.DataPath), "first half, second half", "silent caller: and it is whole")
            CheckEq(failures, 0, "silent caller: nothing was reported as failed")
        End Using
    End Sub

    ''' <summary>
    ''' A silent caller is only let go early when somebody is waiting behind it. A job that is merely slow to
    ''' begin, with nobody behind it (Windows sends its jobs one after the other), keeps its connection for as
    ''' long as any pause in a job may last.
    ''' </summary>
    Private Sub TestListenerSlowStarter()
        Dim queue As New HoldQueue(Path.Combine(_tmp, "hold-slowstart"))
        Dim arrived As New Concurrent.BlockingCollection(Of HeldJob)()
        Dim failures As Integer = 0
        Using listener As New PortListener(0, queue)
            AddHandler listener.JobReceived, Sub(j) arrived.Add(j)
            AddHandler listener.ReceiveFailed, Sub(m) Interlocked.Increment(failures)
            listener.IdleTimeoutMs = 20000
            listener.FirstByteTimeoutMs = 400
            listener.Start()

            ' Connects, says nothing for four times the limit, then sends its job. Nobody else is waiting.
            Using slow As New TcpClient()
                slow.Connect(IPAddress.Loopback, listener.ActualPort)
                Thread.Sleep(1600)
                Dim data As Byte() = Ascii("a job that took its time to begin")
                Dim sent As Boolean = True
                Try
                    slow.GetStream().Write(data, 0, data.Length)
                Catch
                    sent = False
                End Try
                Check(sent, "slow to begin: its connection is still open when it starts sending")
            End Using
            Dim job As HeldJob = Nothing
            Check(arrived.TryTake(job, 6000), "slow to begin: a job that begins late, with nobody waiting behind it, still arrives")
            If job IsNot Nothing Then
                CheckEq(File.ReadAllText(job.DataPath), "a job that took its time to begin", "slow to begin: and it is whole")
                queue.Remove(job)
            End If
            CheckEq(failures, 0, "slow to begin: nothing was reported as failed")

            ' A caller that never says anything, with nobody behind it, is let go when the idle time is up: not sooner.
            listener.IdleTimeoutMs = 1500
            Dim watch As Stopwatch = Stopwatch.StartNew()
            Dim hungUpAfter As Long = -1
            Using silent As New TcpClient()
                silent.Connect(IPAddress.Loopback, listener.ActualPort)
                silent.ReceiveTimeout = 8000
                Try
                    Dim one(0) As Byte
                    If silent.GetStream().Read(one, 0, 1) = 0 Then hungUpAfter = watch.ElapsedMilliseconds
                Catch
                    hungUpAfter = watch.ElapsedMilliseconds
                End Try
            End Using
            Check(hungUpAfter >= 1300, "slow to begin: a silent caller with nobody behind it keeps its connection for the idle time (" & hungUpAfter.ToString() & " ms)")
            Check(hungUpAfter >= 0 AndAlso hungUpAfter < 6000, "slow to begin: and is let go once the idle time is up (" & hungUpAfter.ToString() & " ms)")
            CheckEq(failures, 0, "slow to begin: a caller that never sent anything is not reported as a failed job")

            ' And the listener carries on: the next job is received.
            SendBytes(listener.ActualPort, Ascii("the job after all that"))
            Dim nextJob As HeldJob = Nothing
            Check(arrived.TryTake(nextJob, 6000), "slow to begin: the next job arrives")
            If nextJob IsNot Nothing Then CheckEq(File.ReadAllText(nextJob.DataPath), "the job after all that", "slow to begin: and it is whole")
        End Using
    End Sub

    ' ------------------------------------------------------------------- xlsx

    Private Sub TestXlsx()
        Dim jobs As New XlsxSheet() With {
            .Name = "Jobs: all/[2026]*?",
            .Headers = New String() {"Date", "Billing number", "Document", "Pages", "Type", "Price per page", "Total"},
            .Formats = New String() {"datetime", "", "", "int", "", "price", "money"},
            .Widths = New Double() {18, 16, 40, 8, 8, 14, 12}}
        jobs.Rows.Add(New Object() {New DateTime(2026, 12, 3, 14, 5, 0), "2002-A", "Résumé – ""final"" O'Brien <v2> & co.pdf", 3, "B&W", 0.085D, 0.26D})
        jobs.Rows.Add(New Object() {New DateTime(2026, 12, 4, 0, 0, 0), "Müller/7", "日本語のファイル.xlsx" & ChrW(1), 1, "Color", 0.5D, 0.5D})
        jobs.Rows.Add(New Object() {New DateTime(2026, 12, 4, 8, 0, 0), "0042", "leading zeros stay text", 12, "Color", 0.5D, 6D})
        Dim totals As New XlsxSheet() With {
            .Name = "Totals",
            .Headers = New String() {"Billing number", "Jobs", "B&W pages", "Color pages", "Amount"},
            .Formats = New String() {"", "int", "int", "int", "money"}}
        totals.Rows.Add(New Object() {"2002-A", 1, 3, 0, 0.26D})
        totals.Rows.Add(New Object() {"Müller/7", 1, 0, 1, 0.5D})

        Dim path As String = IO.Path.Combine(_tmp, "export.xlsx")
        XlsxWriter.Write(path, New List(Of XlsxSheet) From {jobs, totals})
        Check(File.Exists(path) AndAlso New FileInfo(path).Length > 500, "xlsx file written")
        Dim head() As Byte = File.ReadAllBytes(path).Take(2).ToArray()
        CheckEq(Encoding.ASCII.GetString(head), "PK", "xlsx is a zip container")
    End Sub
    ' ----------------------------------------------------------------- export

    Private Function Ids(rows As IEnumerable(Of JobRecord)) As String
        Return String.Join(",", rows.Select(Function(r) r.Id.ToString()))
    End Function

    Private Sub TestExport()
        Dim r1 As JobRecord = MakeJob("1001", 10, False, 0.1D, New DateTime(2026, 11, 30, 9, 0, 0), "Zeta.docx")
        Dim r2 As JobRecord = MakeJob("200", 4, True, 0.5D, New DateTime(2026, 12, 1, 10, 0, 0), "alpha.pdf")
        Dim r3 As JobRecord = MakeJob("1001", 2, True, 0.5D, New DateTime(2026, 12, 1, 8, 0, 0), "Beta.pdf")
        Dim r4 As JobRecord = MakeJob("A10", 7, False, 0.1D, New DateTime(2026, 12, 15, 12, 0, 0), "Gamma.pdf")
        Dim r5 As JobRecord = MakeJob("A9", 1, False, 0.1D, New DateTime(2026, 12, 31, 23, 59, 59), "delta.pdf")
        Dim r6 As JobRecord = MakeJob("a9", 3, True, 0.5D, New DateTime(2027, 1, 1, 0, 0, 0), "Epsilon")
        Dim rows As New List(Of JobRecord) From {r1, r2, r3, r4, r5, r6}
        For i As Integer = 0 To rows.Count - 1
            rows(i).Id = i + 1
        Next
        r2.UserName = "sam"
        r4.UserName = "sam"

        ' Number-aware ordering.
        Check(JobExport.NaturalCompare("200", "1001") < 0, "natural order: 200 before 1001")
        Check(JobExport.NaturalCompare("A9", "A10") < 0, "natural order: A9 before A10")
        Check(JobExport.NaturalCompare("A10", "A9") > 0, "natural order: A10 after A9")
        CheckEq(JobExport.NaturalCompare("a9", "A9"), 0, "natural order: case does not matter")
        Check(JobExport.NaturalCompare("", "1") < 0, "natural order: blank first")
        Check(JobExport.NaturalCompare("abc", "abd") < 0, "natural order: plain text")
        Check(JobExport.NaturalCompare("2002-A", "2002-B") < 0, "natural order: mixed text")
        CheckEq(JobExport.NaturalCompare(Nothing, ""), 0, "natural order: nothing equals blank")
        Check(JobExport.NaturalCompare("99999999999999999999999", "100000000000000000000000") < 0, "natural order: numbers too long for an integer")

        ' Defaults: everything, by billing number then date.
        Dim o As New ExportOptions()
        CheckEq(Ids(JobExport.Apply(rows, o)), "2,1,3,5,6,4", "default: all jobs by billing number then date")
        CheckEq(Ids(rows), "1,2,3,4,5,6", "the original list is left in its own order")

        ' Filters.
        o = New ExportOptions() With {.FromDate = New Date(2026, 12, 1), .ToDate = New Date(2026, 12, 31)}
        CheckEq(Ids(JobExport.Apply(rows, o)), "2,3,5,4", "dates: both ends of the range are whole days")
        o = New ExportOptions() With {.FromDate = New Date(2027, 1, 1)}
        CheckEq(Ids(JobExport.Apply(rows, o)), "6", "dates: from only")
        o = New ExportOptions() With {.ToDate = New Date(2026, 11, 30)}
        CheckEq(Ids(JobExport.Apply(rows, o)), "1", "dates: to only")
        o = New ExportOptions()
        o.BillingNumbers.Add("a9")
        CheckEq(Ids(JobExport.Apply(rows, o)), "5,6", "billing number: one number, any case")
        o.BillingNumbers.Add(" 200 ")
        CheckEq(Ids(JobExport.Apply(rows, o)), "2,5,6", "billing number: several numbers")
        o = New ExportOptions() With {.TypeFilter = ExportTypeFilter.BwOnly}
        CheckEq(Ids(JobExport.Apply(rows, o)), "1,5,4", "type: B&W only")
        o = New ExportOptions() With {.TypeFilter = ExportTypeFilter.ColorOnly}
        CheckEq(Ids(JobExport.Apply(rows, o)), "2,3,6", "type: color only")
        o = New ExportOptions() With {.UserName = "SAM"}
        CheckEq(Ids(JobExport.Apply(rows, o)), "2,4", "user: any case")
        o = New ExportOptions() With {.UserName = "pat", .SearchText = "pdf"}
        CheckEq(Ids(JobExport.Apply(rows, o)), "3,5", "user and text together")
        o = New ExportOptions() With {.UserName = "sam", .TypeFilter = ExportTypeFilter.ColorOnly, .FromDate = New Date(2026, 12, 2)}
        CheckEq(JobExport.Apply(rows, o).Count, 0, "filters that match nothing give an empty export")

        ' Sorting.
        o = New ExportOptions() With {.SortBy = ExportSortField.Total, .SortDescending = True, .ThenBy = ExportSortField.None}
        CheckEq(Ids(JobExport.Apply(rows, o)), "2,6,1,3,4,5", "sort: total, largest first (ties in date order)")
        o = New ExportOptions() With {.SortBy = ExportSortField.PrintedAt, .SortDescending = True, .ThenBy = ExportSortField.None}
        CheckEq(Ids(JobExport.Apply(rows, o)), "6,5,4,2,3,1", "sort: date, newest first")
        o = New ExportOptions() With {.SortBy = ExportSortField.PrintType, .ThenBy = ExportSortField.Pages, .ThenDescending = True}
        CheckEq(Ids(JobExport.Apply(rows, o)), "1,4,5,2,6,3", "sort: type, then pages largest first")
        o = New ExportOptions() With {.SortBy = ExportSortField.Document, .ThenBy = ExportSortField.None}
        CheckEq(Ids(JobExport.Apply(rows, o)), "2,3,5,6,4,1", "sort: document A to Z, ignoring case")
        o = New ExportOptions() With {.SortBy = ExportSortField.BillingNumber, .SortDescending = True, .ThenBy = ExportSortField.PrintedAt, .ThenDescending = True}
        CheckEq(Ids(JobExport.Apply(rows, o)), "4,6,5,3,1,2", "sort: billing number Z to A, then newest first")
        o = New ExportOptions() With {.SortBy = ExportSortField.UserName, .ThenBy = ExportSortField.Pages}
        CheckEq(Ids(JobExport.Apply(rows, o)), "5,3,6,1,2,4", "sort: user, then pages smallest first")

        ' Sheets.
        o = New ExportOptions() With {.IncludeSummary = False}
        Dim sorted As List(Of JobRecord) = JobExport.Apply(rows, o)
        Dim sheets As List(Of XlsxSheet) = JobExport.BuildSheets(sorted, o, New DateTime(2026, 12, 7, 20, 0, 0))
        CheckEq(String.Join("|", sheets.Select(Function(s) s.Name)), "Jobs|By billing number|By month|Export details", "sheets: all four")
        Check(sheets(0).AutoFilter, "sheets: Jobs has filter arrows")
        CheckEq(sheets(0).Rows.Count, 6, "sheets: every job is on the Jobs sheet")
        CheckEq(CStr(sheets(0).Rows(0)(1)), "200", "sheets: Jobs follows the chosen order")
        CheckEq(String.Join(",", sheets(1).Rows.Select(Function(x) CStr(x(0)))), "200,1001,A9,A10", "sheets: billing totals in number order, A9 and a9 together")
        CheckEq(CDec(sheets(1).Rows(2)(6)), 1.6D, "sheets: A9 total covers both spellings")
        CheckEq(sheets(2).Rows.Count, 3, "sheets: three months")
        Dim details As Dictionary(Of String, String) = sheets(3).Rows.ToDictionary(Function(x) CStr(x(0)), Function(x) Convert.ToString(x(1), Globalization.CultureInfo.InvariantCulture))
        CheckEq(details("Sorted by"), "Billing number (ascending), then Date (ascending)", "details: order recorded")
        CheckEq(details("Billing numbers"), "All", "details: billing numbers recorded")
        CheckEq(details("Jobs"), "6", "details: job count")
        CheckEq(details("Total amount"), 6.3D.ToString("C2"), "details: total amount, shown as money")

        o = New ExportOptions() With {.IncludeSummary = False, .IncludeBillingTotals = False, .IncludeMonthTotals = False, .TypeFilter = ExportTypeFilter.ColorOnly}
        o.BillingNumbers.Add("1001")
        sorted = JobExport.Apply(rows, o)
        sheets = JobExport.BuildSheets(sorted, o, DateTime.Now)
        CheckEq(String.Join("|", sheets.Select(Function(s) s.Name)), "Jobs|Export details", "sheets: totals sheets can be left out")
        CheckEq(sheets(0).Rows.Count, 1, "sheets: filtered export has only the matching job")

        ' A real file for the read-back check, and an empty export must still be a valid file.
        XlsxWriter.Write(Path.Combine(_tmp, "export-options.xlsx"), JobExport.BuildSheets(JobExport.Apply(rows, New ExportOptions()), New ExportOptions(), New DateTime(2026, 12, 7, 20, 0, 0)))
        XlsxWriter.Write(Path.Combine(_tmp, "export-empty.xlsx"), JobExport.BuildSheets(New List(Of JobRecord)(), New ExportOptions(), DateTime.Now))
        Check(File.Exists(Path.Combine(_tmp, "export-empty.xlsx")), "an export with no jobs still writes a file")
    End Sub
    ' ------------------------------------------------------- Epson ESC/P-R

    Private Function Le32(n As Integer) As Byte()
        Return New Byte() {CByte(n And &HFF), CByte((n >> 8) And &HFF), CByte((n >> 16) And &HFF), CByte((n >> 24) And &HFF)}
    End Function

    ''' <summary>One ESC/P-R command: ESC, class letter, 4-byte length, 4-letter name, parameters.</summary>
    Private Function EpsonCmd(cls As Char, name As String, ParamArray params() As Byte) As Byte()
        Return Concat(New Byte() {27, CByte(AscW(cls))}, Le32(params.Length), Ascii(name), params)
    End Function

    ''' <summary>
    ''' A print job laid out like the one captured from a real Epson driver: EJL and REMOTE1 header,
    ''' a long run of filler, the ESCPR marker, job settings, pages of raster data, and a REMOTE1 trailer.
    ''' The raster data is deliberately full of form feeds, escapes and the text "endp".
    ''' </summary>
    Private Function EpsonJob(pages As Integer, mono As Boolean, Optional sessions As Integer = 1) As Byte()
        Dim ms As New MemoryStream()
        Dim add = Sub(b As Byte()) ms.Write(b, 0, b.Length)
        add(New Byte() {0, 0, 0, 27, 1})
        add(Ascii("@EJL 1284.4" & vbLf & "@EJL     " & vbLf))
        add(New Byte() {27, 64, 27, 64, 27, 40, 82, 8, 0, 0})
        add(Ascii("REMOTE1"))
        add(Concat(Ascii("TI"), New Byte() {8, 0, 0, 7, 234, 12, 7, 21, 13, 33}, Ascii("JS"), New Byte() {4, 0, 0, 0, 0, 0}, New Byte() {27, 0, 0, 0}))
        For i As Integer = 1 To 3
            add(New Byte() {27, 40, 100, 255, 127})
            add(New Byte(32766) {})
        Next
        Dim rnd As New Random(99)
        For s As Integer = 1 To sessions
            add(New Byte() {27, 40, 82, 6, 0, 0})
            add(Ascii("ESCPR"))
            add(EpsonCmd("q"c, "setq", 0, 1, If(mono, CByte(1), CByte(0)), 0, 0, 0, 3, 0, 0))
            add(EpsonCmd("q"c, "seti", 1, 0, 0, 0, 0, 0, 0, 0, 0, 2))
            add(EpsonCmd("m"c, "setm", 1, 0, 0, 99, 0, 0, 0))
            add(EpsonCmd("u"c, "chku", 1, 0))
            add(EpsonCmd("j"c, "setj", New Byte(21) {}))
            For p As Integer = 1 To pages
                add(EpsonCmd("p"c, "sttp"))
                add(EpsonCmd("p"c, "setq", New Byte(11) {}))
                add(EpsonCmd("p"c, "setn", 0))
                For band As Integer = 1 To 40
                    Dim data(rnd.Next(60, 4000)) As Byte
                    rnd.NextBytes(data)
                    ' Bytes that would fool anything not following the lengths.
                    For k As Integer = 0 To data.Length - 12 Step 97
                        data(k) = 12
                        data(k + 1) = 27
                        data(k + 2) = CByte(AscW("p"c))
                        Array.Copy(Ascii("endp"), 0, data, k + 7, 4)
                    Next
                    add(EpsonCmd("d"c, "bsnd", data))
                Next
                add(EpsonCmd("p"c, "endp", If(p < pages, CByte(1), CByte(0))))
            Next
            add(EpsonCmd("j"c, "endj"))
            add(New Byte() {27, 64, 27, 40, 82, 8, 0, 0})
            add(Ascii("REMOTE1LD"))
            add(New Byte() {0, 0, 27, 0, 0, 0})
        Next
        Return ms.ToArray()
    End Function

    Private Sub TestAnalyzerEpson()
        ' The case from the field: a 1-page job from an Epson driver was reported as 10,703 pages.
        Dim a As JobAnalysis = JobAnalyzer.Analyze(WriteTemp("epson1.prn", EpsonJob(1, False)))
        CheckEq(a.Language, "Epson ESC/P-R", "epson: language recognised")
        CheckEq(a.Pages, 1, "epson: a 1-page job is 1 page, however many form-feed bytes the picture data holds")
        CheckEq(a.BilledPages, 1, "epson: billed pages")
        Check(a.ColorHint.HasValue AndAlso a.ColorHint.Value, "epson: sent in color mode")

        a = JobAnalyzer.Analyze(WriteTemp("epson7.prn", EpsonJob(7, True)))
        CheckEq(a.Pages, 7, "epson: 7 pages in one job")
        Check(a.ColorHint.HasValue AndAlso Not a.ColorHint.Value, "epson: sent in black-and-white mode")

        a = JobAnalyzer.Analyze(WriteTemp("epson2x3.prn", EpsonJob(3, False, 2)))
        CheckEq(a.Pages, 6, "epson: pages add up across two sections of one job")

        ' Cut off part-way through: no exception, and never more pages than were really there.
        Dim whole() As Byte = EpsonJob(4, False)
        a = JobAnalyzer.Analyze(WriteTemp("epson-cut.prn", whole.Take(whole.Length * 2 \ 3).ToArray()))
        Check(a.Pages >= 0 AndAlso a.Pages <= 4, "epson: truncated job handled (" & a.Pages.ToString() & ")")

        ' An Epson job in a format PrintBill cannot follow (no ESCPR section) is unknown, not guessed.
        Dim noEscpr() As Byte = Concat(New Byte() {0, 0, 0, 27, 1}, Ascii("@EJL 1284.4" & vbLf & "@EJL     " & vbLf), New Byte() {27, 64}, Enumerable.Repeat(CByte(12), 5000).ToArray())
        a = JobAnalyzer.Analyze(WriteTemp("epson-other.prn", noEscpr))
        CheckEq(a.Pages, 0, "epson without an ESCPR section: page count unknown")

        ' The underlying mistake: data that merely starts with an escape character is not PCL 5.
        Dim rnd As New Random(5)
        Dim junk(200000) As Byte
        rnd.NextBytes(junk)
        junk(0) = 27
        junk(1) = 64
        a = JobAnalyzer.Analyze(WriteTemp("esc-junk.prn", junk))
        CheckEq(a.Pages, 0, "unrecognised data starting with an escape: page count unknown, not thousands")
        CheckEq(a.Language, "Unknown", "unrecognised data starting with an escape: language unknown")

        ' Real PCL 5 without a job header is still recognised.
        Dim e As String = ChrW(27)
        a = JobAnalyzer.Analyze(WriteTemp("pcl5-plain.prn", Ascii(e & "E" & e & "&l0O" & "one" & ChrW(12) & "two" & ChrW(12) & e & "E")))
        CheckEq(a.Language, "PCL 5", "plain PCL 5 still recognised")
        CheckEq(a.Pages, 2, "plain PCL 5 still counted")
    End Sub
    ' ------------------------------------------- Windows page count while receiving

    Private Sub TestWindowsCount()
        Dim queue As New HoldQueue(Path.Combine(_tmp, "hold4"))
        Dim got As HeldJob = Nothing
        Dim gate As New AutoResetEvent(False)
        Dim calls As Integer = 0
        Using listener As New PortListener(0, queue)
            listener.ProbeIntervalMs = 40
            ' Windows' count climbs while the job is still being prepared (1, then 3), and once the
            ' job has gone the queue shows the NEXT job (50 pages), which must not be mixed in.
            listener.Probe = Function()
                                 Dim n As Integer = Interlocked.Increment(calls)
                                 If n = 1 Then Return New WindowsJobInfo() With {.JobId = 7, .Document = "Brief.docx", .Owner = "pat", .Pages = 1, .Copies = 2}
                                 If n <= 3 Then Return New WindowsJobInfo() With {.JobId = 7, .Document = "Brief.docx", .Owner = "pat", .Pages = 3, .Copies = 2, .Color = False}
                                 Return New WindowsJobInfo() With {.JobId = 8, .Document = "Someone else's job", .Owner = "sam", .Pages = 50, .Copies = 1, .Color = True}
                             End Function
            AddHandler listener.JobReceived, Sub(j)
                                                 got = j
                                                 gate.Set()
                                             End Sub
            listener.Start()
            Using c As New TcpClient()
                c.Connect(IPAddress.Loopback, listener.ActualPort)
                Dim ns As NetworkStream = c.GetStream()
                For i As Integer = 1 To 3
                    Dim chunk() As Byte = Ascii("data in a language PrintBill cannot read " & i.ToString())
                    ns.Write(chunk, 0, chunk.Length)
                    ns.Flush()
                    Thread.Sleep(120)
                Next
            End Using
            Check(gate.WaitOne(15000), "job announced")
        End Using
        Check(calls >= 3, "Windows was asked more than once while the job arrived (" & calls.ToString() & " times)")
        If got IsNot Nothing Then
            CheckEq(got.WindowsPages, 3, "the later, higher Windows count is kept, and the next job's count is ignored")
            CheckEq(got.WindowsCopies, 2, "copies kept from the same job")
            CheckEq(got.Document, "Brief.docx", "document name is this job's, not the next one's")
            CheckEq(got.SuggestedPages, 6, "prompt suggests Windows pages x copies")
            CheckEq(got.PageSource, "reported by Windows", "prompt says the count came from Windows")
            Check(got.WindowsColor.HasValue AndAlso Not got.WindowsColor.Value, "color setting taken from this job")
        End If

        ' When the data could be read and Windows disagrees, the prompt shows both numbers.
        Dim both As New HeldJob() With {.WindowsPages = 4, .WindowsCopies = 1, .Analysis = New JobAnalysis() With {.Language = "PCL 6", .Pages = 2}}
        CheckEq(both.SuggestedPages, 2, "the count from the data is used")
        CheckEq(both.PageSource, "counted from the print data (PCL 6); Windows reported 4", "both numbers shown when they differ")
        Dim same As New HeldJob() With {.WindowsPages = 2, .WindowsCopies = 1, .Analysis = New JobAnalysis() With {.Language = "PCL 6", .Pages = 2}}
        CheckEq(same.PageSource, "counted from the print data (PCL 6)", "only one number shown when they agree")
    End Sub
    ' ------------------------------------------------- export summary and charts

    ''' <summary>About 220 made-up jobs over four months and fourteen billing numbers.</summary>
    Private Function SampleJobs() As List(Of JobRecord)
        Dim rnd As New Random(2026)
        Dim numbers() As String = {"1001", "1002", "1010", "1024", "2002-A", "2015", "2040", "3310", "3325", "4100", "4175", "5008", "INTERNAL", "9001"}
        Dim weights() As Integer = {30, 8, 14, 5, 20, 6, 9, 26, 4, 11, 7, 3, 16, 2}
        Dim docs() As String = {"Engagement letter.docx", "Exhibits A-F.pdf", "Deposition notes.pdf", "Invoice.xlsx", "Draft agreement v3.docx", "Court filing.pdf", "Client correspondence.docx", "Closing binder.pdf"}
        Dim users() As String = {"alex", "pat", "sam"}
        Dim totalWeight As Integer = weights.Sum()
        Dim jobs As New List(Of JobRecord)()
        For i As Integer = 1 To 220
            Dim pick As Integer = rnd.Next(totalWeight)
            Dim index As Integer = 0
            Do While pick >= weights(index)
                pick -= weights(index)
                index += 1
            Loop
            Dim color As Boolean = rnd.Next(100) < 30
            Dim pages As Integer = If(rnd.Next(10) = 0, rnd.Next(40, 160), rnd.Next(1, 28))
            Dim price As Decimal = If(color, 0.5D, 0.1D)
            Dim printed As DateTime = New DateTime(2026, 9, 1).AddDays(rnd.Next(0, 98)).AddHours(rnd.Next(8, 18)).AddMinutes(rnd.Next(0, 60))
            Dim job As JobRecord = MakeJob(numbers(index), pages, color, price, printed, docs(rnd.Next(docs.Length)))
            job.Id = i
            job.UserName = users(rnd.Next(users.Length))
            job.Computer = "FRONTDESK"
            job.Printer = "192.168.1.50:9100"
            jobs.Add(job)
        Next
        Return jobs
    End Function

    Private Function SummaryValue(sheet As XlsxSheet, label As String) As Object
        For Each row In sheet.Rows
            If row IsNot Nothing AndAlso row.Length >= 2 AndAlso TypeOf row(0) Is String AndAlso CStr(row(0)) = label Then
                Return DirectCast(row(1), XlsxStyled).Value
            End If
        Next
        Return Nothing
    End Function

    Private Function CellOf(sheet As XlsxSheet, excelRow As Integer, col As Integer) As Object
        Dim v As Object = sheet.Rows(excelRow - 1)(col)
        Dim styled As XlsxStyled = TryCast(v, XlsxStyled)
        Return If(styled IsNot Nothing, styled.Value, v)
    End Function

    Private Sub TestExportSummary()
        Dim jobs As List(Of JobRecord) = SampleJobs()
        Dim o As New ExportOptions()
        Dim rows As List(Of JobRecord) = JobExport.Apply(jobs, o)
        Dim sheets As List(Of XlsxSheet) = JobExport.BuildSheets(rows, o, New DateTime(2026, 12, 7, 21, 40, 0))
        CheckEq(String.Join("|", sheets.Select(Function(s) s.Name)), "Summary|Jobs|By billing number|By month|Export details", "summary: it is the first sheet")
        Dim summary As XlsxSheet = sheets(0)

        ' Key numbers agree with the jobs themselves.
        Dim bw As Integer = jobs.Where(Function(j) Not j.IsColor).Sum(Function(j) j.Pages)
        Dim col As Integer = jobs.Where(Function(j) j.IsColor).Sum(Function(j) j.Pages)
        Dim amount As Decimal = jobs.Sum(Function(j) j.Total)
        CheckEq(CInt(SummaryValue(summary, "Jobs")), 220, "summary: jobs")
        CheckEq(CInt(SummaryValue(summary, "Pages")), bw + col, "summary: pages")
        CheckEq(CInt(SummaryValue(summary, "Black & White pages")), bw, "summary: B&W pages")
        CheckEq(CInt(SummaryValue(summary, "Color pages")), col, "summary: color pages")
        CheckEq(CDec(SummaryValue(summary, "Amount to bill")), amount, "summary: amount to bill")
        CheckEq(CDec(SummaryValue(summary, "Black & White amount")) + CDec(SummaryValue(summary, "Color amount")), amount, "summary: B&W + color amounts add up")
        Check(Math.Abs(CDbl(SummaryValue(summary, "Color share of pages")) - col / CDbl(bw + col)) < 0.000001, "summary: color share")
        CheckEq(CInt(SummaryValue(summary, "Billing numbers")), 14, "summary: number of billing numbers")
        CheckEq(CDec(SummaryValue(summary, "Average amount per job")), Math.Round(amount / 220, 2), "summary: average amount per job")

        ' Four charts, each pointing at the cells that hold its numbers.
        CheckEq(summary.Charts.Count, 4, "summary: four charts")
        Dim byBilling As XlsxChart = summary.Charts(0)
        CheckEq(byBilling.LastRow - byBilling.FirstRow + 1, 10, "chart 1: top 10 billing numbers")
        Dim best As BillingSummary = Store.Summarize(jobs).OrderByDescending(Function(x) x.Amount).First()
        CheckEq(CStr(CellOf(summary, byBilling.FirstRow, 0)), best.BillingNumber, "chart 1: starts with the biggest billing number")
        CheckEq(CDec(CellOf(summary, byBilling.FirstRow, 1)), best.Amount, "chart 1: with its amount")
        Dim descending As Boolean = True
        For rr As Integer = byBilling.FirstRow + 1 To byBilling.LastRow
            If CDec(CellOf(summary, rr, 1)) > CDec(CellOf(summary, rr - 1, 1)) Then descending = False
        Next
        Check(descending, "chart 1: amounts run from largest to smallest")
        Check(CStr(CellOf(summary, byBilling.LastRow + 1, 0)).StartsWith("All others (4)"), "table 1: the other 4 billing numbers are rolled up")
        Dim tableTotal As Decimal = 0
        For rr As Integer = byBilling.FirstRow To byBilling.LastRow + 1
            tableTotal += CDec(CellOf(summary, rr, 1))
        Next
        CheckEq(tableTotal, amount, "table 1: top 10 plus the rest equals the total")

        Dim byType As XlsxChart = summary.Charts(1)
        CheckEq(byType.Kind, "doughnut", "chart 2: doughnut")
        CheckEq(CStr(CellOf(summary, byType.FirstRow, 0)) & "/" & CStr(CellOf(summary, byType.LastRow, 0)), "Black & White/Color", "chart 2: the two types")
        CheckEq(CInt(CellOf(summary, byType.FirstRow, 1)) + CInt(CellOf(summary, byType.LastRow, 1)), bw + col, "chart 2: pages add up")

        Dim byMonth As XlsxChart = summary.Charts(2)
        CheckEq(byMonth.LastRow - byMonth.FirstRow + 1, 4, "chart 3: four months")
        CheckEq(CStr(CellOf(summary, byMonth.FirstRow, 0)), New Date(2026, 9, 1).ToString("MMM yyyy"), "chart 3: oldest month first")
        CheckEq(CStr(CellOf(summary, byMonth.LastRow, 0)), New Date(2026, 12, 1).ToString("MMM yyyy"), "chart 3: newest month last")
        Dim monthTotal As Decimal = 0
        For rr As Integer = byMonth.FirstRow To byMonth.LastRow
            monthTotal += CDec(CellOf(summary, rr, 5))
        Next
        CheckEq(monthTotal, amount, "chart 3: months add up to the total")
        CheckEq(summary.Charts(3).FirstRow, byMonth.FirstRow, "chart 4: drawn from the same month rows")
        For Each ch In summary.Charts
            Check(ch.FromRow >= 3 AndAlso ch.ToRow <= 39 AndAlso ch.FromColumn >= 3, "chart '" & ch.Title & "' sits beside the key numbers, above the tables")
        Next

        ' The workbook file: every part present and well-formed.
        Dim path As String = IO.Path.Combine(_tmp, "example-report.xlsx")
        XlsxWriter.Write(path, sheets)
        Using zip As IO.Compression.ZipArchive = IO.Compression.ZipFile.OpenRead(path)
            Dim names As List(Of String) = zip.Entries.Select(Function(e) e.FullName).ToList()
            For Each needed In {"xl/charts/chart1.xml", "xl/charts/chart2.xml", "xl/charts/chart3.xml", "xl/charts/chart4.xml",
                                "xl/drawings/drawing1.xml", "xl/drawings/_rels/drawing1.xml.rels", "xl/worksheets/_rels/sheet1.xml.rels"}
                Check(names.Contains(needed), "workbook contains " & needed)
            Next
            Dim wellFormed As Boolean = True
            For Each entry In zip.Entries
                Try
                    Using s As Stream = entry.Open()
                        System.Xml.Linq.XDocument.Load(s)
                    End Using
                Catch ex As Exception
                    wellFormed = False
                    Console.WriteLine("  not well-formed: " & entry.FullName & " - " & ex.Message)
                End Try
            Next
            Check(wellFormed, "every part of the workbook is well-formed XML")
        End Using

        ' Options: no summary, a one-job export, and an empty export.
        Dim noSummary As List(Of XlsxSheet) = JobExport.BuildSheets(rows, New ExportOptions() With {.IncludeSummary = False}, DateTime.Now)
        CheckEq(noSummary(0).Name, "Jobs", "summary can be left out")
        Dim one As List(Of JobRecord) = jobs.Take(1).ToList()
        Dim oneJob As XlsxSheet = JobExport.BuildSummary(one, New ExportOptions(), DateTime.Now)
        CheckEq(oneJob.Charts.Count, 4, "a one-job export still gets its charts")
        CheckEq(oneJob.Charts(0).LastRow, oneJob.Charts(0).FirstRow, "one job: one billing number in chart 1")
        XlsxWriter.Write(IO.Path.Combine(_tmp, "example-one-job.xlsx"), JobExport.BuildSheets(one, New ExportOptions(), DateTime.Now))
        Dim empty As XlsxSheet = JobExport.BuildSummary(New List(Of JobRecord)(), New ExportOptions(), DateTime.Now)
        CheckEq(empty.Charts.Count, 0, "an empty export has no charts")
        CheckEq(CInt(SummaryValue(empty, "Jobs")), 0, "an empty export shows zero jobs")
    End Sub

    Private Sub TestClients()
        Dim dbPath As String = Path.Combine(_tmp, "clients.db")
        Using s As New Store(dbPath)
            CheckEq(s.GetClientNames().Count, 0, "clients: none to start with")
            s.SetClientName("1001", "Acme Corp")
            s.SetClientName(" 2002-A ", "  Henderson Estate ")
            Dim names As Dictionary(Of String, String) = s.GetClientNames()
            CheckEq(names.Count, 2, "clients: two saved")
            CheckEq(names("1001"), "Acme Corp", "clients: name saved")
            CheckEq(names("2002-a"), "Henderson Estate", "clients: trimmed, and found whatever the capitals")
            s.SetClientName("1001", "Acme Corporation")
            names = s.GetClientNames()
            CheckEq(names.Count, 2, "clients: renaming does not add a second entry")
            CheckEq(names("1001"), "Acme Corporation", "clients: renamed")
            s.SetClientName("2002-a", "   ")
            CheckEq(s.GetClientNames().ContainsKey("2002-A"), False, "clients: a blank name removes it")
            s.SetClientName("Müller/7", "Müller GmbH")
            s.SetClientName("MÜLLER/7", "Mueller")
            names = s.GetClientNames()
            CheckEq(names.Count, 2, "clients: one name per billing number, also for letters outside A-Z")
            CheckEq(names("müller/7"), "Mueller", "clients: latest name wins")
            s.SetClientName("", "Nobody")
            CheckEq(s.GetClientNames().Count, 2, "clients: a blank billing number is ignored")
        End Using
        Using s As New Store(dbPath)
            CheckEq(s.GetClientNames()("1001"), "Acme Corporation", "clients: still there after reopening the database")
        End Using
        CheckEq(Store.ClientNameOf(Nothing, "1001"), "", "ClientNameOf: no list")
        CheckEq(Store.ClientNameOf(Store.NewNameMap(), "1001"), "", "ClientNameOf: not in the list")

        ' ---- searching by client name
        Dim t0 As New DateTime(2026, 11, 3, 9, 0, 0)
        Dim jobs As New List(Of JobRecord) From {
            MakeJob("1001", 10, False, 0.1D, t0, "Contract.docx"),
            MakeJob("1001", 4, True, 0.5D, t0.AddDays(2), "Exhibits.pdf"),
            MakeJob("2002-A", 6, False, 0.1D, t0.AddDays(3), "Exhibits.pdf"),
            MakeJob("3310", 2, False, 0.1D, t0.AddDays(4), "Acme letter.docx"),
            MakeJob("3311", 1, False, 0.1D, t0.AddDays(5), "Notes.docx")}
        For i As Integer = 0 To jobs.Count - 1
            jobs(i).Id = i + 1
        Next
        Dim map As Dictionary(Of String, String) = Store.NewNameMap()
        map("1001") = "Acme Corp"
        map("2002-a") = "Henderson Estate"
        CheckEq(Ids(Store.Search(jobs, "acme", map)), "1,2,4", "search: finds a client's jobs by name, and documents with that word")
        CheckEq(Ids(Store.Search(jobs, "henderson", map)), "3", "search: by client name")
        CheckEq(Ids(Store.Search(jobs, "henderson", Nothing)), "", "search: without names the name is not found")
        CheckEq(Ids(Store.Search(jobs, "henderson")), "", "search: the older call still works")
        CheckEq(Ids(Store.Search(jobs, "ACME exhibits", map)), "2", "search: words may be split between name and document")
        CheckEq(Ids(Store.Search(jobs, "", map)), "1,2,3,4,5", "search: blank shows everything")
        CheckEq(Ids(Store.Search(jobs, "331", map)), "4,5", "search: part of a billing number")

        Dim sums As List(Of BillingSummary) = Store.Summarize(jobs, map)
        CheckEq(sums.Count, 4, "summarize with names: four billing numbers")
        CheckEq(sums(0).ClientName, "Acme Corp", "summarize with names: name filled in")
        CheckEq(sums(0).DisplayName, "Acme Corp", "summarize with names: shows the name")
        CheckEq(sums(2).ClientName, "", "summarize with names: blank when there is none")
        CheckEq(sums(2).DisplayName, "3310", "summarize with names: shows the number when there is no name")
        CheckEq(sums(0).Pages, 14, "summarize: pages")
        CheckEq(Store.Summarize(jobs)(0).ClientName, "", "summarize without names still works")

        ' ---- which billing number did they mean?
        CheckEq(Store.MatchBilling(sums, ""), Nothing, "match: nothing typed")
        CheckEq(Store.MatchBilling(sums, "   "), Nothing, "match: only spaces typed")
        CheckEq(Store.MatchBilling(sums, "1001"), "1001", "match: exact billing number")
        CheckEq(Store.MatchBilling(sums, " 2002-a "), "2002-A", "match: any capitals, spaces ignored")
        CheckEq(Store.MatchBilling(sums, "acme corp"), "1001", "match: exact client name")
        CheckEq(Store.MatchBilling(sums, "331"), Nothing, "match: not clear when several are left")
        CheckEq(Store.MatchBilling(sums, "3310"), "3310", "match: exact number even when another starts the same")
        Dim narrowed As List(Of BillingSummary) = Store.Summarize(Store.Search(jobs, "hend", map), map)
        CheckEq(Store.MatchBilling(narrowed, "hend"), "2002-A", "match: the only one left after searching")
        CheckEq(Store.MatchBilling(New List(Of BillingSummary)(), "zzz"), Nothing, "match: nothing found")
        map("3310") = "Acme Corp"
        CheckEq(Store.MatchBilling(Store.Summarize(jobs, map), "Acme Corp"), Nothing, "match: a name shared by two billing numbers picks neither")

        ' ---- metrics
        Dim none As ClientMetrics = Store.Metrics(New List(Of JobRecord)())
        CheckEq(none.Jobs, 0, "metrics: no jobs")
        CheckEq(none.AveragePagesPerJob, 0.0R, "metrics: no jobs, average pages 0")
        CheckEq(none.AverageAmountPerJob, 0D, "metrics: no jobs, average amount 0")
        CheckEq(none.ColorShare, 0.0R, "metrics: no jobs, color share 0")
        Check(Not none.FirstJob.HasValue AndAlso Not none.LastJob.HasValue, "metrics: no jobs, no dates")
        Dim m As ClientMetrics = Store.Metrics(jobs.Where(Function(j) j.BillingNumber = "1001"))
        CheckEq(m.Jobs, 2, "metrics: jobs")
        CheckEq(m.BwPages, 10, "metrics: B&W pages")
        CheckEq(m.ColorPages, 4, "metrics: color pages")
        CheckEq(m.Pages, 14, "metrics: pages")
        CheckEq(m.Amount, 3D, "metrics: amount (10 x 0.10 + 4 x 0.50)")
        CheckEq(m.AveragePagesPerJob, 7.0R, "metrics: average pages per job")
        CheckEq(m.AverageAmountPerJob, 1.5D, "metrics: average amount per job")
        Check(Math.Abs(m.ColorShare - 4.0R / 14.0R) < 0.0000001, "metrics: color share")
        CheckEq(m.LargestJobPages, 10, "metrics: largest job")
        CheckEq(m.FirstJob.Value, t0, "metrics: first job")
        CheckEq(m.LastJob.Value, t0.AddDays(2), "metrics: last job")
        Dim odd As ClientMetrics = Store.Metrics(New List(Of JobRecord) From {MakeJob("9", 1, False, 0.1D, t0), MakeJob("9", 2, False, 0.1D, t0), MakeJob("9", 2, False, 0.01D, t0)})
        CheckEq(odd.AveragePagesPerJob, 1.7R, "metrics: average pages to one decimal")
        CheckEq(odd.AverageAmountPerJob, 0.11D, "metrics: average amount to the cent (0.32 / 3)")

        ' ---- exports carry the client name
        map = Store.NewNameMap()
        map("1001") = "Acme Corp"
        Dim o As New ExportOptions() With {.SearchText = "acme"}
        CheckEq(Ids(JobExport.Apply(jobs, o, map)), "1,2,4", "export: text filter finds client names")
        CheckEq(Ids(JobExport.Apply(jobs, o)), "4", "export: without names only the document matches")
        Dim allRows As List(Of JobRecord) = JobExport.Apply(jobs, New ExportOptions(), map)
        Dim sheets As List(Of XlsxSheet) = JobExport.BuildSheets(allRows, New ExportOptions(), t0, map)
        Dim jobsSheet As XlsxSheet = sheets.First(Function(x) x.Name = "Jobs")
        CheckEq(String.Join("|", jobsSheet.Headers), "Date|Billing number|Client|Document|Pages|Type|Price per page|Total|User|Computer|Printer", "export: Jobs sheet has a Client column")
        CheckEq(jobsSheet.Formats.Length, jobsSheet.Headers.Length, "export: a format for every Jobs column")
        CheckEq(jobsSheet.Widths.Length, jobsSheet.Headers.Length, "export: a width for every Jobs column")
        CheckEq(CStr(jobsSheet.Rows(0)(2)), "Acme Corp", "export: client name on the job's row")
        CheckEq(CStr(jobsSheet.Rows(2)(2)), "", "export: blank where there is no name")
        CheckEq(jobsSheet.Rows(0).Length, jobsSheet.Headers.Length, "export: every Jobs row is as wide as the header")
        Dim billingSheet As XlsxSheet = sheets.First(Function(x) x.Name = "By billing number")
        CheckEq(String.Join("|", billingSheet.Headers), "Billing number|Client|Jobs|B&W pages|Color pages|B&W amount|Color amount|Total", "export: By billing number has a Client column")
        CheckEq(CStr(billingSheet.Rows(0)(1)), "Acme Corp", "export: client name beside its billing number")
        CheckEq(CDec(billingSheet.Rows(0)(7)), 3D, "export: totals still in the right column")
        Dim plain As List(Of XlsxSheet) = JobExport.BuildSheets(allRows, New ExportOptions(), t0)
        CheckEq(plain.First(Function(x) x.Name = "Jobs").Headers.Length, 10, "export: no Client column when no names are given")
        Dim unrelated As Dictionary(Of String, String) = Store.NewNameMap()
        unrelated("7777") = "Someone else"
        CheckEq(JobExport.BuildSheets(allRows, New ExportOptions(), t0, unrelated).First(Function(x) x.Name = "Jobs").Headers.Length, 10, "export: no Client column when none of these jobs has a name")
        XlsxWriter.Write(Path.Combine(_tmp, "example-with-clients.xlsx"), sheets)
    End Sub

    Private Sub TestMonthReport()
        Dim jobs As List(Of JobRecord) = SampleJobs()
        Dim names As Dictionary(Of String, String) = SampleNames()
        Dim november As List(Of JobRecord) = jobs.Where(Function(j) j.PrintedAt.Year = 2026 AndAlso j.PrintedAt.Month = 11).ToList()
        Check(november.Count > 20, "month report: the sample has plenty of November jobs")

        Dim report As MonthReport = Store.BuildMonthReport(jobs, names, New Date(2026, 11, 15))
        CheckEq(report.Month, New Date(2026, 11, 1), "month report: month is its first day")
        CheckEq(report.Total.Jobs, november.Count, "month report: jobs")
        CheckEq(report.Total.Amount, november.Sum(Function(j) j.Total), "month report: total amount")
        CheckEq(report.Total.BwPages + report.Total.ColorPages, november.Sum(Function(j) j.Pages), "month report: pages")
        CheckEq(report.Lines.Count, november.Select(Function(j) j.BillingNumber).Distinct().Count(), "month report: one line per billing number")
        Dim ordered As Boolean = True
        For i As Integer = 1 To report.Lines.Count - 1
            If JobExport.NaturalCompare(report.Lines(i - 1).BillingNumber, report.Lines(i).BillingNumber) >= 0 Then ordered = False
        Next
        Check(ordered, "month report: lines in billing-number order")
        Dim eachRight As Boolean = True
        For Each line In report.Lines
            Dim number As String = line.BillingNumber
            Dim mine As List(Of JobRecord) = november.Where(Function(j) j.BillingNumber = number).ToList()
            If line.Jobs <> mine.Count OrElse line.Amount <> mine.Sum(Function(j) j.Total) Then eachRight = False
        Next
        Check(eachRight, "month report: each line matches that client's jobs")
        CheckEq(report.Lines.First(Function(l) l.BillingNumber = "1001").ClientName, "Hartwell Manufacturing", "month report: client name on its line")

        ' The edges of the month.
        Dim edges As New List(Of JobRecord) From {
            MakeJob("A", 1, False, 0.1D, New DateTime(2026, 10, 31, 23, 59, 59)),
            MakeJob("B", 2, False, 0.1D, New DateTime(2026, 11, 1, 0, 0, 0)),
            MakeJob("C", 3, False, 0.1D, New DateTime(2026, 11, 30, 23, 59, 59)),
            MakeJob("D", 4, False, 0.1D, New DateTime(2026, 12, 1, 0, 0, 0)),
            MakeJob("b", 5, True, 0.5D, New DateTime(2026, 11, 12, 12, 0, 0)),
            MakeJob("C", 9, False, 0.1D, New DateTime(2025, 11, 12, 12, 0, 0))}
        Dim edge As MonthReport = Store.BuildMonthReport(edges, Nothing, New Date(2026, 11, 1))
        CheckEq(String.Join(",", edge.Lines.Select(Function(l) l.BillingNumber & ":" & l.Pages.ToString())), "B:7,C:3", "month report: first and last second of the month are in, neighbours and other years are out")
        CheckEq(edge.Total.Amount, 0.2D + 2.5D + 0.3D, "month report: edge total")
        Dim nothingPrinted As MonthReport = Store.BuildMonthReport(edges, Nothing, New Date(2027, 2, 1))
        CheckEq(nothingPrinted.Lines.Count, 0, "month report: an empty month has no lines")
        CheckEq(nothingPrinted.Total.Amount, 0D, "month report: an empty month totals zero")

        ' ---- the workbook
        Dim prepared As New DateTime(2026, 11, 30, 16, 45, 0)
        Dim sheets As List(Of XlsxSheet) = JobExport.BuildMonthlyReport(jobs, names, New Date(2026, 11, 1), prepared)
        CheckEq(String.Join("|", sheets.Select(Function(s) s.Name)), "Monthly report|Jobs", "month workbook: sheets")
        Dim sheet As XlsxSheet = sheets(0)
        Check(CStr(CellOf(sheet, 1, 0)).Contains("November 2026"), "month workbook: title names the month")
        CheckEq(CInt(SummaryValue(sheet, "Clients")), report.Lines.Count, "month workbook: clients")
        CheckEq(CInt(SummaryValue(sheet, "Jobs")), november.Count, "month workbook: jobs")
        CheckEq(CDec(SummaryValue(sheet, "Amount to bill")), report.Total.Amount, "month workbook: amount to bill")
        CheckEq(sheet.Charts.Count, 1, "month workbook: one chart")
        Dim chart As XlsxChart = sheet.Charts(0)
        CheckEq(chart.LastRow - chart.FirstRow + 1, report.Lines.Count, "month workbook: the chart covers every client line")
        CheckEq(String.Join("|", sheet.Rows(chart.FirstRow - 2).Select(Function(c) CStr(DirectCast(c, XlsxStyled).Value))),
                "Client|Billing number|Jobs|B&W pages|Color pages|B&W amount|Color amount|Total", "month workbook: table header")
        Dim tableRight As Boolean = True
        Dim tableTotal As Decimal = 0
        For i As Integer = 0 To report.Lines.Count - 1
            Dim line As BillingSummary = report.Lines(i)
            Dim excelRow As Integer = chart.FirstRow + i
            If CStr(CellOf(sheet, excelRow, 0)) <> line.DisplayName OrElse CStr(CellOf(sheet, excelRow, 1)) <> line.BillingNumber OrElse
               CInt(CellOf(sheet, excelRow, 2)) <> line.Jobs OrElse CDec(CellOf(sheet, excelRow, 7)) <> line.Amount OrElse
               CDec(CellOf(sheet, excelRow, 5)) + CDec(CellOf(sheet, excelRow, 6)) <> line.Amount Then tableRight = False
            tableTotal += CDec(CellOf(sheet, excelRow, 7))
        Next
        Check(tableRight, "month workbook: every table line matches the report")
        CheckEq(CStr(CellOf(sheet, chart.LastRow + 1, 0)), "Total", "month workbook: total row follows the last client")
        CheckEq(CDec(CellOf(sheet, chart.LastRow + 1, 7)), tableTotal, "month workbook: total row equals the lines added up")
        CheckEq(CDec(CellOf(sheet, chart.LastRow + 1, 7)), november.Sum(Function(j) j.Total), "month workbook: total row equals the month's jobs")
        CheckEq(CInt(CellOf(sheet, chart.LastRow + 1, 2)), november.Count, "month workbook: total jobs")
        CheckEq(chart.Series.Count, 2, "month workbook: chart shows B&W and color amounts")
        CheckEq(chart.Series(0).ValueColumn, 5, "month workbook: chart B&W amount column")
        CheckEq(chart.Series(1).ValueColumn, 6, "month workbook: chart color amount column")
        Check(chart.FromRow > chart.LastRow, "month workbook: the chart sits below the table")
        Dim jobsSheet As XlsxSheet = sheets(1)
        CheckEq(jobsSheet.Rows.Count, november.Count, "month workbook: Jobs sheet has the month's jobs only")
        CheckEq(String.Join("|", jobsSheet.Headers), "Date|Billing number|Client|Document|Pages|Type|Price per page|Total|User", "month workbook: Jobs columns")
        CheckEq(jobsSheet.Rows(0).Length, jobsSheet.Headers.Length, "month workbook: Jobs rows as wide as the header")
        CheckEq(CStr(jobsSheet.Rows(0)(1)), report.Lines(0).BillingNumber, "month workbook: Jobs sorted by billing number")

        Dim reportPath As String = Path.Combine(_tmp, "example-monthly-report.xlsx")
        XlsxWriter.Write(reportPath, sheets)
        Using zip As IO.Compression.ZipArchive = IO.Compression.ZipFile.OpenRead(reportPath)
            Dim parts As List(Of String) = zip.Entries.Select(Function(e) e.FullName).ToList()
            Check(parts.Contains("xl/charts/chart1.xml"), "month workbook: chart part written")
            Dim sheetXml As String
            Using reader As New StreamReader(zip.GetEntry("xl/worksheets/sheet1.xml").Open())
                sheetXml = reader.ReadToEnd()
            End Using
            Check(sheetXml.Contains("orientation=""portrait"""), "month workbook: prints upright")
            Check(sheetXml.Contains("fitToWidth=""1"""), "month workbook: prints one page wide")
            Check(sheetXml.Contains("<sheetFormatPr defaultRowHeight=""15""/>"), "month workbook: row height stated, so the chart lands below the table everywhere")
            Check(sheetXml.Contains("<row r=""1"" ht=""24"" customHeight=""1"">"), "month workbook: title row has its own height")
            Dim wellFormed As Boolean = True
            For Each entry In zip.Entries
                Try
                    Using s As Stream = entry.Open()
                        System.Xml.Linq.XDocument.Load(s)
                    End Using
                Catch ex As Exception
                    wellFormed = False
                    Console.WriteLine("  not well-formed: " & entry.FullName & " - " & ex.Message)
                End Try
            Next
            Check(wellFormed, "month workbook: every part is well-formed XML")
        End Using

        ' Without client names the Client column is left out and the chart moves over one column.
        Dim noNames As List(Of XlsxSheet) = JobExport.BuildMonthlyReport(jobs, Nothing, New Date(2026, 11, 1), prepared)
        Dim plainChart As XlsxChart = noNames(0).Charts(0)
        CheckEq(String.Join("|", noNames(0).Rows(plainChart.FirstRow - 2).Select(Function(c) CStr(DirectCast(c, XlsxStyled).Value))),
                "Billing number|Jobs|B&W pages|Color pages|B&W amount|Color amount|Total", "month workbook without names: table header")
        CheckEq(plainChart.Series(0).ValueColumn, 4, "month workbook without names: chart B&W amount column")
        CheckEq(CDec(CellOf(noNames(0), plainChart.LastRow + 1, 6)), november.Sum(Function(j) j.Total), "month workbook without names: total")
        CheckEq(noNames(1).Headers.Length, 8, "month workbook without names: Jobs has no Client column")
        XlsxWriter.Write(Path.Combine(_tmp, "example-monthly-report-no-names.xlsx"), noNames)

        ' A month with nothing printed still gives a tidy workbook.
        Dim emptyMonth As List(Of XlsxSheet) = JobExport.BuildMonthlyReport(jobs, names, New Date(2027, 2, 1), prepared)
        CheckEq(emptyMonth(0).Charts.Count, 0, "empty month: no chart")
        CheckEq(CInt(SummaryValue(emptyMonth(0), "Jobs")), 0, "empty month: zero jobs")
        CheckEq(emptyMonth(1).Rows.Count, 0, "empty month: no job rows")
        XlsxWriter.Write(Path.Combine(_tmp, "example-monthly-report-empty.xlsx"), emptyMonth)
    End Sub

    Private Function SampleNames() As Dictionary(Of String, String)
        Dim names As Dictionary(Of String, String) = Store.NewNameMap()
        names("1001") = "Hartwell Manufacturing"
        names("1002") = "Okafor Family Trust"
        names("1010") = "Bright Path Dental"
        names("1024") = "Estate of R. Lindqvist"
        names("2002-A") = "Henderson v. Henderson"
        names("2015") = "Castillo Holdings LLC"
        names("2040") = "Maple Street HOA"
        names("3310") = "Northgate Realty"
        names("3325") = "Pruitt & Daughters"
        names("4100") = "Riverside Clinic"
        names("4175") = "Tanaka Imports"
        names("5008") = "Whitfield Estate"
        Return names
    End Function

    ''' <summary>The pieces of the update's safety net: "I am up", the note of a version that did not start, putting the previous version back.</summary>
    Private Sub TestUpdateSafety()
        Dim v As New Version(1, 7, 40)
        Dim line As String = UpdateSafety.StartedLine(v, 4321, New DateTime(2026, 12, 11, 23, 0, 0, DateTimeKind.Utc))
        Check(line.StartsWith("1.7.40|4321|2026-12-11T23:00:00"), "safety net: the line names the version, the process and the time - " & line)
        Check(UpdateSafety.Confirms(line, v), "safety net: it says that version is up")
        Check(UpdateSafety.Confirms(line & vbCrLf, New Version(1, 7, 40, 0)), "safety net: also when the version is written with four parts")
        Check(Not UpdateSafety.Confirms(line, New Version(1, 7, 41)) AndAlso Not UpdateSafety.Confirms(line, New Version(1, 7, 4)), "safety net: and says nothing about any other version")
        Check(Not UpdateSafety.Confirms("", v) AndAlso Not UpdateSafety.Confirms(Nothing, v) AndAlso Not UpdateSafety.Confirms("1.7.40", v) AndAlso
              Not UpdateSafety.Confirms("rubbish|x|y", v) AndAlso Not UpdateSafety.Confirms("1.7.40|4321", v) AndAlso Not UpdateSafety.Confirms(line, Nothing),
              "safety net: an empty, cut-off or damaged line confirms nothing")
        CheckEq(UpdateSafety.VersionOf(" 1.7.41 " & vbCrLf).ToString(3), "1.7.41", "safety net: the note of a version that did not start is read back")
        Check(UpdateSafety.VersionOf("soon") Is Nothing AndAlso UpdateSafety.VersionOf("") Is Nothing AndAlso UpdateSafety.VersionOf(Nothing) Is Nothing AndAlso UpdateSafety.VersionOf("1.7") Is Nothing,
              "safety net: a note that is not a full version counts as no note")

        ' Putting the previous version back.
        Dim folder As String = Path.Combine(_tmp, "putback")
        Directory.CreateDirectory(folder)
        Dim exe As String = Path.Combine(folder, "PrintBill.exe")
        Dim previous As String = Path.Combine(folder, "PrintBill.old.exe")
        Dim bad As String = Path.Combine(folder, "PrintBill.bad.exe")
        File.WriteAllText(exe, "NEW")
        File.WriteAllText(previous, "OLD")
        CheckEq(UpdateSafety.PutBack(exe, previous, bad, 2, 10), "", "put back: done without a problem")
        Check(File.ReadAllText(exe) = "OLD" AndAlso File.ReadAllText(bad) = "NEW" AndAlso Not File.Exists(previous), "put back: the previous version has the usual name again and the new one is set aside")

        ' One that was set aside earlier is replaced.
        File.WriteAllText(exe, "NEWER")
        File.WriteAllText(previous, "OLD")
        CheckEq(UpdateSafety.PutBack(exe, previous, bad, 2, 10), "", "put back: a second time, with an earlier set-aside file still there")
        Check(File.ReadAllText(exe) = "OLD" AndAlso File.ReadAllText(bad) = "NEWER", "put back: the earlier set-aside file was replaced")

        ' The new version's file never arrived under the usual name.
        File.Delete(exe)
        File.Delete(bad)
        File.WriteAllText(previous, "OLD")
        CheckEq(UpdateSafety.PutBack(exe, previous, bad, 2, 10), "", "put back: with no new program file in place")
        Check(File.ReadAllText(exe) = "OLD" AndAlso Not File.Exists(bad), "put back: the previous version simply takes the usual name")

        ' The previous version's file is gone: nothing is touched.
        File.WriteAllText(exe, "NEW")
        Dim why As String = UpdateSafety.PutBack(exe, previous, bad, 2, 10)
        Check(why.Contains("no longer there") AndAlso File.ReadAllText(exe) = "NEW" AndAlso Not File.Exists(bad), "put back: without the previous file nothing is changed - " & why)

        ' The new version's file cannot be moved aside (here: something else is in the way): it stays where it is, and so does the previous one.
        File.WriteAllText(previous, "OLD")
        Directory.CreateDirectory(bad)
        why = UpdateSafety.PutBack(exe, previous, bad, 2, 10)
        Check(why.Contains("could not be moved aside") AndAlso File.ReadAllText(exe) = "NEW" AndAlso File.ReadAllText(previous) = "OLD", "put back: a new version that cannot be moved aside is left running rather than leaving no program at all - " & why)
        Directory.Delete(bad)
    End Sub

    Private Sub TestUpdateCheck()
        ' ---- repository names: only owner/name can reach a web address
        For Each good In {"DonnyIRIS/PrintBill", "a/b", "my-org/repo.name_1", "A1/x-y"}
            Check(UpdateCheck.IsValidRepo(good), "repo name accepted: " & good)
        Next
        For Each bad In {"", " ", "PrintBill", "DonnyIRIS/", "/PrintBill", "a/b/c", "a b/c", "a/b c", "../x", "a/..", "a/.", "-a/b",
                         "a/b?x=1", "a/b#c", "a/b%2F", "https://github.com/a/b", "a\b", "a/b" & vbLf}
            Check(Not UpdateCheck.IsValidRepo(bad), "repo name refused: [" & bad.Replace(vbLf, "\n") & "]")
        Next
        Check(Not UpdateCheck.IsValidRepo(Nothing), "repo name refused: Nothing")
        ' The quick look at GitHub's web page: where it sends a browser names the newest version.
        CheckEq(UpdateCheck.LatestPageUrl("https://github.com", "DonnyIRIS/PrintBill"), "https://github.com/DonnyIRIS/PrintBill/releases/latest", "latest page address")
        CheckEq(UpdateCheck.LatestPageUrl("http://127.0.0.1:8080/", "a/b"), "http://127.0.0.1:8080/a/b/releases/latest", "latest page address, base with a slash")
        CheckEq(UpdateCheck.VersionFromLatestRedirect("https://github.com/DonnyIRIS/PrintBill/releases/tag/v1.7.29", "DonnyIRIS/PrintBill"), New Version(1, 7, 29), "latest page: the version it sends on to")
        CheckEq(UpdateCheck.VersionFromLatestRedirect("/donnyiris/printbill/releases/tag/v2.0.1?x=1", "DonnyIRIS/PrintBill"), New Version(2, 0, 1), "latest page: a short address, other letter case, with a query")
        Check(UpdateCheck.VersionFromLatestRedirect("https://github.com/DonnyIRIS/PrintBill/releases", "DonnyIRIS/PrintBill") Is Nothing, "latest page: no release yet names no version")
        Check(UpdateCheck.VersionFromLatestRedirect("https://github.com/login?return_to=%2FDonnyIRIS%2FPrintBill", "DonnyIRIS/PrintBill") Is Nothing, "latest page: a sign-in page names no version")
        Check(UpdateCheck.VersionFromLatestRedirect("https://github.com/Other/PrintBill/releases/tag/v9.9.9", "DonnyIRIS/PrintBill") Is Nothing, "latest page: another repository's release is not taken")
        Check(UpdateCheck.VersionFromLatestRedirect("https://github.com/DonnyIRIS/PrintBill/releases/tag/nightly", "DonnyIRIS/PrintBill") Is Nothing, "latest page: a tag that is not a version")
        Check(UpdateCheck.VersionFromLatestRedirect("", "DonnyIRIS/PrintBill") Is Nothing AndAlso UpdateCheck.VersionFromLatestRedirect(Nothing, "a/b") Is Nothing, "latest page: no address at all")
        CheckEq(UpdateCheck.LatestReleaseUrl("https://api.github.com", "DonnyIRIS/PrintBill"), "https://api.github.com/repos/DonnyIRIS/PrintBill/releases/latest", "latest release address")
        CheckEq(UpdateCheck.LatestReleaseUrl("http://127.0.0.1:8080/", "a/b"), "http://127.0.0.1:8080/repos/a/b/releases/latest", "latest release address, base with a slash")
        Dim threw As Boolean = False
        Try
            UpdateCheck.LatestReleaseUrl("https://api.github.com", "a/b/../../c")
        Catch ex As ArgumentException
            threw = True
        End Try
        Check(threw, "a bad repository name cannot be turned into an address")

        ' ---- versions
        CheckEq(UpdateCheck.ParseVersion("v1.7.12"), New Version(1, 7, 12), "tag v1.7.12")
        CheckEq(UpdateCheck.ParseVersion("1.7.12"), New Version(1, 7, 12), "tag without v")
        CheckEq(UpdateCheck.ParseVersion(" V2.0 "), New Version(2, 0, 0), "tag with two numbers")
        For Each bad In {"", "v", "latest", "v1", "v1.7.x", "v1.7.3-beta", "1.7.3.4", "v1..3", "v-1.2.3", "v1.7.123456"}
            Check(UpdateCheck.ParseVersion(bad) Is Nothing, "tag refused: [" & bad & "]")
        Next
        Check(UpdateCheck.ParseVersion(Nothing) Is Nothing, "tag refused: Nothing")
        Check(UpdateCheck.IsNewer(New Version(1, 7, 1), New Version(1, 7, 0)), "1.7.1 is newer than 1.7.0")
        Check(UpdateCheck.IsNewer(New Version(1, 8, 0), New Version(1, 7, 99)), "1.8.0 is newer than 1.7.99")
        Check(UpdateCheck.IsNewer(New Version(1, 7, 10), New Version(1, 7, 9)), "1.7.10 is newer than 1.7.9 (numbers, not text)")
        Check(Not UpdateCheck.IsNewer(New Version(1, 7, 0), New Version(1, 7, 0)), "the same version is not newer")
        Check(Not UpdateCheck.IsNewer(New Version(1, 6, 5), New Version(1, 7, 0)), "an older version is never installed")
        Check(Not UpdateCheck.IsNewer(New Version(1, 7), New Version(1, 7, 0, 0)), "1.7 equals 1.7.0.0")
        Check(Not UpdateCheck.IsNewer(Nothing, New Version(1, 0)), "no version is not newer")

        ' ---- reading GitHub's answer (shape of the real API, with fields PrintBill does not use)
        Dim hash As String = New String("a"c, 64)
        Dim json As String =
            "{""url"":""https://api.github.com/repos/DonnyIRIS/PrintBill/releases/1"",""html_url"":""https://github.com/DonnyIRIS/PrintBill/releases/tag/v1.7.3""," &
            """id"":1,""author"":{""login"":""github-actions[bot]"",""id"":41898282},""tag_name"":""v1.7.3"",""target_commitish"":""main"",""name"":""PrintBill v1.7.3""," &
            """draft"":false,""immutable"":false,""prerelease"":false,""created_at"":""2026-12-08T03:00:00Z"",""published_at"":""2026-12-08T03:01:00Z""," &
            """assets"":[" &
            "{""url"":""https://api.github.com/repos/DonnyIRIS/PrintBill/releases/assets/11"",""id"":11,""name"":""notes.txt"",""state"":""uploaded"",""size"":12,""digest"":null}," &
            "{""url"":""https://api.github.com/repos/DonnyIRIS/PrintBill/releases/assets/12"",""id"":12,""name"":""PrintBill.exe"",""label"":"""",""content_type"":""application/x-msdownload""," &
            """state"":""uploaded"",""size"":395264,""digest"":""sha256:" & hash & """,""download_count"":3,""browser_download_url"":""https://github.com/DonnyIRIS/PrintBill/releases/download/v1.7.3/PrintBill.exe""}]," &
            """tarball_url"":""x"",""zipball_url"":""y"",""body"":""Notes with \""quotes\"" and a\nnew line""}"
        Dim release As ReleaseInfo = UpdateCheck.ParseRelease(json)
        CheckEq(release.TagName, "v1.7.3", "release: tag")
        CheckEq(release.Title, "PrintBill v1.7.3", "release: title")
        Check(Not release.Draft AndAlso Not release.Prerelease, "release: published")
        CheckEq(release.Assets.Count, 2, "release: two files")
        Dim asset As ReleaseAsset = UpdateCheck.FindAsset(release)
        Check(asset IsNot Nothing, "release: PrintBill.exe found among the files")
        CheckEq(asset.ApiUrl, "https://api.github.com/repos/DonnyIRIS/PrintBill/releases/assets/12", "asset: download address")
        CheckEq(asset.Size, 395264L, "asset: size")
        CheckEq(UpdateCheck.DigestHex(asset.Digest), hash, "asset: checksum")
        Check(release.Assets(0).Digest Is Nothing, "asset: a missing checksum reads as Nothing")

        Dim noAssets As ReleaseInfo = UpdateCheck.ParseRelease("{""tag_name"":""v2.0.0""}")
        CheckEq(noAssets.Assets.Count, 0, "release without files: empty list, not Nothing")
        Check(UpdateCheck.FindAsset(noAssets) Is Nothing, "release without files: nothing to download")
        Dim uploading As ReleaseInfo = UpdateCheck.ParseRelease("{""tag_name"":""v2.0.0"",""assets"":[{""name"":""PrintBill.exe"",""state"":""starter"",""size"":0}]}")
        Check(UpdateCheck.FindAsset(uploading) Is Nothing, "a file still uploading is not taken")
        Dim otherCase As ReleaseInfo = UpdateCheck.ParseRelease("{""tag_name"":""v2.0.0"",""assets"":[{""name"":""printbill.EXE"",""state"":""uploaded"",""size"":5}]}")
        Check(UpdateCheck.FindAsset(otherCase) IsNot Nothing, "the file name is matched whatever its capitals")
        For Each bad In {"", "   ", "not json", "[]", "{}", "{""message"":""Not Found"",""status"":""404""}", "{""tag_name"":""""}", "<html>blocked</html>", "{""tag_name"":"}
            Dim failed As Boolean = False
            Try
                UpdateCheck.ParseRelease(bad)
            Catch ex As FormatException
                failed = True
            End Try
            Check(failed, "not a release, refused with a plain error: [" & bad & "]")
        Next

        ' ---- only this repository's release files, on this server, are downloaded
        Const Api As String = "https://api.github.com"
        Check(UpdateCheck.IsTrustedAssetUrl("https://api.github.com/repos/DonnyIRIS/PrintBill/releases/assets/12", Api, "DonnyIRIS/PrintBill"), "download address of this repository accepted")
        Check(UpdateCheck.IsTrustedAssetUrl("https://API.github.com/repos/donnyiris/printbill/releases/assets/12", Api, "DonnyIRIS/PrintBill"), "capitals in the address do not matter")
        For Each bad In {"", "https://evil.example/repos/DonnyIRIS/PrintBill/releases/assets/12",
                         "http://api.github.com/repos/DonnyIRIS/PrintBill/releases/assets/12",
                         "https://api.github.com.evil.example/repos/DonnyIRIS/PrintBill/releases/assets/12",
                         "https://api.github.com/repos/Someone/Else/releases/assets/12",
                         "https://api.github.com/repos/DonnyIRIS/PrintBill/releases/assets/12/../../../x",
                         "https://api.github.com/repos/DonnyIRIS/PrintBill/releases/assets/12?x=https://evil",
                         "https://api.github.com/repos/DonnyIRIS/PrintBill/releases/assets/",
                         "https://api.github.com/repos/DonnyIRIS/PrintBill/releases/assets/abc",
                         "https://api.github.com@evil.example/repos/DonnyIRIS/PrintBill/releases/assets/12"}
            Check(Not UpdateCheck.IsTrustedAssetUrl(bad, Api, "DonnyIRIS/PrintBill"), "download address refused: " & bad)
        Next
        Check(Not UpdateCheck.IsTrustedAssetUrl(Nothing, Api, "DonnyIRIS/PrintBill"), "download address refused: Nothing")

        ' ---- checksums
        CheckEq(UpdateCheck.DigestHex("sha256:" & New String("A"c, 64)), hash, "checksum read in lower case")
        For Each bad In {"", "sha256:", "sha256:" & New String("a"c, 63), "sha256:" & New String("g"c, 64), "md5:" & New String("a"c, 64), New String("a"c, 64), "sha512:" & New String("a"c, 128)}
            Check(UpdateCheck.DigestHex(bad) Is Nothing, "not a sha256 checksum: [" & bad & "]")
        Next
        Check(UpdateCheck.DigestHex(Nothing) Is Nothing, "not a sha256 checksum: Nothing")
        Dim sample As String = WriteTemp("digest.bin", Ascii("abc"))
        Const AbcSha As String = "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad"
        CheckEq(UpdateCheck.Sha256Hex(sample), AbcSha, "SHA-256 of a known file")
        Check(UpdateCheck.DigestMatches("sha256:" & AbcSha, sample), "matching checksum accepted")
        Check(UpdateCheck.DigestMatches("sha256:" & AbcSha.ToUpperInvariant(), sample), "matching checksum accepted in capitals")
        Check(Not UpdateCheck.DigestMatches("sha256:" & hash, sample), "a different checksum is refused")
        Check(Not UpdateCheck.DigestMatches(Nothing, sample), "no checksum is refused")
        Check(Not UpdateCheck.DigestMatches("", sample), "an empty checksum is refused")

        ' ---- the update settings are remembered
        Dim dbPath As String = Path.Combine(_tmp, "update-settings.db")
        Using s As New Store(dbPath)
            Dim d As AppSettings = s.LoadSettings()
            Check(d.UpdateAuto, "updates are on by default")
            CheckEq(d.UpdateRepo, "DonnyIRIS/PrintBill", "default repository")
            CheckEq(d.UpdateToken, "", "no token by default")
            d.UpdateAuto = False
            d.UpdateRepo = "someone/fork"
            d.UpdateToken = "ZW5jcnlwdGVk"
            s.SaveSettings(d)
        End Using
        Using s As New Store(dbPath)
            Dim d As AppSettings = s.LoadSettings()
            Check(Not d.UpdateAuto, "updates switched off is remembered")
            CheckEq(d.UpdateRepo, "someone/fork", "repository remembered")
            CheckEq(d.UpdateToken, "ZW5jcnlwdGVk", "stored token remembered as given")
            d.UpdateRepo = "not a repo"
            s.SaveSettings(d)
            CheckEq(s.LoadSettings().UpdateRepo, "DonnyIRIS/PrintBill", "a bad repository name falls back to the default")
        End Using
    End Sub

    Private Sub TestSetupOptions()
        Check(SetupOptions.IsRequested({"/startup", "/INSTALL"}), "/install is recognised in any capitals")
        Check(Not SetupOptions.IsRequested({"/startup", "/installer", "install"}), "only /install itself asks for the setup")

        Dim o As SetupOptions = SetupOptions.Parse({"/install", "/printer:192.168.1.50", "/bw:0.10", "/color:0.50", "/driver:HP LaserJet 4100 PCL6",
                                                    "/token:github_pat_abc", "/repo:DonnyIRIS/PrintBill", "/updates:on"})
        CheckEq(o.Errors.Count, 0, "a full command line has no errors")
        CheckEq(o.TargetHost, "192.168.1.50", "setup: printer address")
        Check(Not o.TargetPort.HasValue, "setup: port left alone when not given")
        CheckEq(o.PriceBw.Value, 0.1D, "setup: B&W price")
        CheckEq(o.PriceColor.Value, 0.5D, "setup: color price")
        CheckEq(o.DriverFrom, "HP LaserJet 4100 PCL6", "setup: driver source keeps its spaces")
        CheckEq(o.Token, "github_pat_abc", "setup: token")
        CheckEq(o.Repo, "DonnyIRIS/PrintBill", "setup: repository")
        CheckEq(o.UpdateAuto.Value, True, "setup: updates on")
        Check(Not o.NoStart, "setup: starts PrintBill unless told not to")

        o = SetupOptions.Parse({"/install", "/PRINTER=10.0.0.9:9101", "/port:9200", "/queue:""Client Printer""", "/updates:off", "/nostart", "/colour:1.00", "/bw:0.01"})
        CheckEq(o.Errors.Count, 0, "= works like :, names in any capitals, quotes are dropped")
        CheckEq(o.TargetHost, "10.0.0.9", "setup: address before the port")
        CheckEq(o.TargetPort.Value, 9101, "setup: port after the address")
        CheckEq(o.ListenPort.Value, 9200, "setup: listening port")
        CheckEq(o.QueueName, "Client Printer", "setup: Billing Printer name")
        CheckEq(o.UpdateAuto.Value, False, "setup: updates off")
        Check(o.NoStart, "setup: /nostart")
        CheckEq(o.PriceColor.Value, 1D, "setup: highest price accepted")
        CheckEq(o.PriceBw.Value, 0.01D, "setup: lowest price accepted")

        o = SetupOptions.Parse({"/install", "/windowsprinter:Front Desk Canon"})
        CheckEq(o.TargetPrinter, "Front Desk Canon", "setup: Windows printer")
        Check(o.TargetHost Is Nothing, "setup: no address when a Windows printer is given")
        CheckEq(SetupOptions.Parse({"/install", "/printer:fe80::1"}).TargetHost, "fe80::1", "setup: an IPv6 address is taken whole")
        CheckEq(SetupOptions.Parse({"/install", "/printer:printer.office.local"}).TargetHost, "printer.office.local", "setup: a printer name instead of an address")
        CheckEq(SetupOptions.Parse({"/install", "/token:"}).Token, "", "setup: an empty token means remove it")
        Check(SetupOptions.Parse({"/install"}).Token Is Nothing, "setup: no /token means leave it alone")
        CheckEq(SetupOptions.Parse({"/install"}).Errors.Count, 0, "setup: /install alone is fine")

        For Each bad In {"/bw:0", "/bw:1.01", "/bw:0.005", "/bw:0,10", "/bw:ten", "/bw:", "/bw:-0.10", "/color:2", "/bw:0.105",
                         "/printer:", "/printer:1.2.3.4:0", "/printer:1.2.3.4:99999", "/printer:1.2.3.4:abc", "/printer:two words", "/printer:\\server\share",
                         "/port:0", "/port:70000", "/port:x", "/repo:PrintBill", "/repo:a/b/c", "/updates:maybe", "/updates",
                         "/windowsprinter:", "/driver:", "/queue:", "/prnter:1.2.3.4", "/silent", "printer:1.2.3.4", "1.2.3.4"}
            Check(SetupOptions.Parse({"/install", bad}).Errors.Count > 0, "setup refuses: " & bad)
        Next
        Check(SetupOptions.Parse({"/install", "/printer:1.2.3.4", "/windowsprinter:X"}).Errors.Count > 0, "setup refuses both kinds of real printer at once")
        Dim several As SetupOptions = SetupOptions.Parse({"/install", "/bw:9", "/color:9", "/oops"})
        CheckEq(several.Errors.Count, 3, "setup lists every problem, not only the first")

        ' Applying: only what was given changes.
        Dim s As New AppSettings() With {.TargetMode = AppSettings.ModePrinter, .TargetPrinter = "Old", .PriceBw = 0.2D, .PriceColor = 0.6D,
                                         .ListenPort = 9101, .UpdateRepo = "x/y", .UpdateAuto = True, .UpdateToken = "kept", .KeepSample = True}
        SetupOptions.Parse({"/install", "/printer:192.168.1.50", "/bw:0.15"}).ApplyTo(s)
        CheckEq(s.TargetMode, AppSettings.ModeIp, "apply: switches to the IP printer")
        CheckEq(s.TargetHost, "192.168.1.50", "apply: address")
        CheckEq(s.TargetPort, 9100, "apply: port stays at its default")
        CheckEq(s.PriceBw, 0.15D, "apply: B&W price changed")
        CheckEq(s.PriceColor, 0.6D, "apply: color price left alone")
        CheckEq(s.UpdateRepo, "x/y", "apply: repository left alone")
        CheckEq(s.UpdateToken, "kept", "apply: stored token left alone")
        Check(s.KeepSample AndAlso s.UpdateAuto, "apply: other settings left alone")
        Check(s.IsConfigured, "apply: the PC counts as set up")
        SetupOptions.Parse({"/install", "/windowsprinter:Canon", "/updates:off", "/repo:DonnyIRIS/PrintBill", "/queue:Q", "/port:9300"}).ApplyTo(s)
        CheckEq(s.TargetMode, AppSettings.ModePrinter, "apply: switches to the Windows printer")
        CheckEq(s.TargetPrinter, "Canon", "apply: Windows printer name")
        Check(Not s.UpdateAuto, "apply: updates off")
        CheckEq(s.UpdateRepo, "DonnyIRIS/PrintBill", "apply: repository")
        CheckEq(s.BillingQueueName, "Q", "apply: Billing Printer name")
        CheckEq(s.ListenPort, 9300, "apply: listening port")
    End Sub

    Private Sub TestPrinterChoice()
        Const Q As String = "Billing Printer"
        ' The printers on a real office PC, and which of them are worth offering.
        Check(PrinterChoice.LooksReal("ET-4850 Series(Network)", "EPSON ET-4850 Series", "EP37D06B:ET-4850 SERIES", Q), "an Epson on its own kind of port is offered")
        Check(PrinterChoice.LooksReal("Front Office LaserJet", "HP Universal Printing PCL 6", "IP_192.168.1.50", Q), "a network laser printer is offered")
        Check(PrinterChoice.LooksReal("Canon iR-ADV C5535", "Canon Generic Plus UFR II", "WSD-1f2e3d4c", Q), "a WSD printer is offered")
        Check(PrinterChoice.LooksReal("Xerox VersaLink", "Xerox Global Print Driver PS", "USB001", Q), "a USB printer is offered")
        Check(PrinterChoice.LooksReal("Reception", "Brother HL-L2350DW series", "\\SERVER\Reception", Q), "a shared printer is offered")
        Check(Not PrinterChoice.LooksReal("Microsoft Print to PDF", "Microsoft Print To PDF", "PORTPROMPT:", Q), "Print to PDF is not offered")
        Check(Not PrinterChoice.LooksReal("Microsoft XPS Document Writer", "Microsoft XPS Document Writer v4", "PORTPROMPT:", Q), "the XPS writer is not offered")
        Check(Not PrinterChoice.LooksReal("OneNote (Desktop)", "Send to Microsoft OneNote 16 Driver", "nul:", Q), "OneNote is not offered")
        Check(Not PrinterChoice.LooksReal("Snagit", "Snagit Printer Driver", "C:\ProgramData\TechSmith\Snagit\PrinterPortFile", Q), "a screen-capture printer is not offered")
        Check(Not PrinterChoice.LooksReal("TS PDF Generator", "Amyuni Document Converter 550", "nul:", Q), "a PDF generator is not offered")
        Check(Not PrinterChoice.LooksReal("Fax", "Microsoft Shared Fax Driver", "SHRFAX:", Q), "Fax is not offered")
        Check(Not PrinterChoice.LooksReal("Billing Printer", "EPSON ET-4850 Series", "PrintBill_9101", Q), "the Billing Printer itself is not offered")
        Check(Not PrinterChoice.LooksReal("billing printer", "X", "USB001", Q), "the Billing Printer is recognised whatever its capitals")
        Check(Not PrinterChoice.LooksReal("Client Jobs", "EPSON ET-4850 Series", "PrintBill_9200", Q), "any printer pointed at PrintBill is not offered")
        Check(Not PrinterChoice.LooksReal("", "X", "USB001", Q), "a printer without a name is not offered")
        Check(PrinterChoice.LooksReal("Office", Nothing, Nothing, Nothing), "missing details do not hide a printer")

        ' How the chosen printer is reached.
        Dim s As New AppSettings() With {.PriceBw = 0.1D, .PriceColor = 0.25D}
        Check(Not s.IsConfigured, "a new PC has no printer chosen")
        PrinterChoice.ApplyTo(s, New RealPrinter() With {.Name = "Front Office LaserJet", .Driver = "HP", .Port = "IP_192.168.1.50", .Host = " 192.168.1.50 ", .HostPort = 9100})
        CheckEq(s.TargetMode, AppSettings.ModeIp, "choice: a printer with a known address is reached directly")
        CheckEq(s.TargetHost, "192.168.1.50", "choice: address, trimmed")
        CheckEq(s.TargetPort, 9100, "choice: port")
        Check(s.IsConfigured, "choice: the PC now counts as set up")
        PrinterChoice.ApplyTo(s, New RealPrinter() With {.Name = "Odd", .Host = "10.0.0.7", .HostPort = 0})
        CheckEq(s.TargetPort, 9100, "choice: a nonsense port falls back to 9100")
        PrinterChoice.ApplyTo(s, New RealPrinter() With {.Name = "ET-4850 Series(Network)", .Driver = "EPSON ET-4850 Series", .Port = "EP37D06B:ET-4850 SERIES"})
        CheckEq(s.TargetMode, AppSettings.ModePrinter, "choice: a printer without a known address is reached through Windows")
        CheckEq(s.TargetPrinter, "ET-4850 Series(Network)", "choice: Windows printer name")
        Check(s.IsConfigured, "choice: set up through the Windows printer")
        CheckEq(s.PriceColor, 0.25D, "choice: prices are left alone")

        CheckEq(PrinterChoice.RouteText(New RealPrinter() With {.Name = "A", .Host = "192.168.1.50"}), "straight to the printer at 192.168.1.50", "route text: address on the usual port")
        CheckEq(PrinterChoice.RouteText(New RealPrinter() With {.Name = "A", .Host = "192.168.1.50", .HostPort = 9101}), "straight to the printer at 192.168.1.50 (port 9101)", "route text: another port is mentioned")
        Check(PrinterChoice.RouteText(New RealPrinter() With {.Name = "ET-4850"}).StartsWith("through the Windows printer ""ET-4850"""), "route text: through Windows")

        Check(PrinterChoice.IsUsableAddress("192.168.1.50", 9100, True), "address: a plain network port is usable")
        Check(PrinterChoice.IsUsableAddress("printer.office.local", 9100, True), "address: a host name is usable")
        Check(Not PrinterChoice.IsUsableAddress("192.168.1.50", 515, False), "address: an LPR port is not used directly")
        Check(Not PrinterChoice.IsUsableAddress("", 9100, True), "address: none")
        Check(Not PrinterChoice.IsUsableAddress(Nothing, 9100, True), "address: Nothing")
        Check(Not PrinterChoice.IsUsableAddress("127.0.0.1", 9101, True), "address: this PC itself is never the real printer")
        Check(Not PrinterChoice.IsUsableAddress("localhost", 9101, True), "address: localhost is never the real printer")
        Check(Not PrinterChoice.IsUsableAddress("192.168.1.50", 0, True), "address: port 0")
        Check(Not PrinterChoice.IsUsableAddress("192.168.1.50", 70000, True), "address: port too high")

        ' The one-option setup.
        Dim o As SetupOptions = SetupOptions.Parse({"/install", "/realprinter:ET-4850 Series(Network)"})
        CheckEq(o.Errors.Count, 0, "setup: /realprinter on its own is fine")
        CheckEq(o.RealPrinterName, "ET-4850 Series(Network)", "setup: /realprinter keeps the name as written")
        Check(SetupOptions.Parse({"/install", "/realprinter:"}).Errors.Count > 0, "setup refuses /realprinter without a name")
        For Each extra In {"/printer:1.2.3.4", "/windowsprinter:X", "/driver:X"}
            Check(SetupOptions.Parse({"/install", "/realprinter:A", extra}).Errors.Count > 0, "setup refuses /realprinter together with " & extra)
        Next
        CheckEq(SetupOptions.Parse({"/install", "/realprinter:A", "/bw:0.15", "/color:0.30"}).Errors.Count, 0, "setup: /realprinter goes with prices")
    End Sub
End Module
