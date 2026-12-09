Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Linq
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
                Case "upd"
                    ' upd <db> <apiBase> <repo> <token> <destination or -> [apply]: runs the self-update steps against a stand-in server.
                    Dim apiBase As String = args(2)
                    Dim repo As String = args(3)
                    Dim token As String = If(args(4) = "-", "", args(4))
                    ' A last argument like "as:0.0.1" makes the check behave as if that version were the one running.
                    Dim found As UpdateCheckResult
                    Dim pretend As String = Nothing
                    For Each a In args
                        If a.StartsWith("as:", StringComparison.Ordinal) Then pretend = a.Substring(3)
                    Next
                    If pretend Is Nothing Then
                        found = Updater.Check(repo, token, apiBase)
                    Else
                        found = Updater.Check(repo, token, Version.Parse(pretend), apiBase)
                    End If
                    Console.WriteLine("CHECK " & found.State.ToString() & " | " & found.Message)
                    If found.State = UpdateState.Available AndAlso args(5) <> "-" Then
                        Try
                            Updater.Download(found, repo, token, args(5), apiBase)
                            Console.WriteLine("DOWNLOAD ok " & New FileInfo(args(5)).Length.ToString())
                            If args.Length > 6 AndAlso args(6) = "apply" Then
                                Dim problem As String = Updater.SelfTest(args(5))
                                Console.WriteLine("SELFTEST " & If(problem.Length = 0, "ok", problem))
                                If problem.Length = 0 Then
                                    Updater.Apply(args(5))
                                    Console.WriteLine("APPLY ok")
                                End If
                            End If
                        Catch ex As Exception
                            Console.WriteLine("DOWNLOAD failed | " & ex.GetType().Name & " | " & ex.Message)
                        End Try
                        Console.WriteLine("LEFTOVER part=" & File.Exists(args(5) & ".part").ToString() & " file=" & File.Exists(args(5)).ToString())
                    End If
                Case "protect"
                    Dim stored As String = Updater.Protect("github_pat_example")
                    Console.WriteLine("PROTECT differs=" & (stored <> "github_pat_example").ToString() & " roundtrip=" & (Updater.Unprotect(stored) = "github_pat_example").ToString() &
                                      " empty=[" & Updater.Protect("  ") & "] garbage=[" & Updater.Unprotect("not base64!") & "]")
                Case "firstrun", "firstrun-none"
                    ' The first-start question with the printers of a typical office PC (or none at all).
                    Dim all As New List(Of RealPrinter) From {
                        New RealPrinter() With {.Name = "ET-4850 Series(Network)", .Driver = "EPSON ET-4850 Series", .Port = "EP37D06B:ET-4850 SERIES"},
                        New RealPrinter() With {.Name = "Front Office LaserJet", .Driver = "HP Universal Printing PCL 6", .Port = "IP_192.168.1.50", .Host = "192.168.1.50"},
                        New RealPrinter() With {.Name = "Microsoft Print to PDF", .Driver = "Microsoft Print To PDF", .Port = "PORTPROMPT:"},
                        New RealPrinter() With {.Name = "OneNote (Desktop)", .Driver = "Send to Microsoft OneNote 16 Driver", .Port = "nul:"}}
                    If what = "firstrun-none" Then all.Clear()
                    Dim real As List(Of RealPrinter) = all.Where(Function(p) PrinterChoice.LooksReal(p.Name, p.Driver, p.Port, "Billing Printer")).ToList()
                    Dim first As New FirstRunForm(New AppSettings(), real, all,
                                                  Function(printer As RealPrinter, updated As AppSettings) As String
                                                      Console.WriteLine("CREATE " & printer.Name & " | " & printer.Driver & " | " & updated.TargetMode & " | " & updated.TargetDescription)
                                                      Return ""
                                                  End Function)
                    Application.Run(first)
                    Console.WriteLine("RESULT " & first.DialogResult.ToString() & " more=" & first.MoreSettingsRequested.ToString() &
                                      If(first.Result Is Nothing, "", " target=" & first.Result.TargetDescription))
                Case "health", "health-bad", "health-printer"
                    ' The Check Printing window with made-up findings: all well, the office's stuck jobs, a printer out of paper.
                    Dim made As New HealthFacts() With {
                        .Version = "1.7.16", .UserName = "Lisa Coulson", .Computer = "FRONTDESK", .CheckedAt = New DateTime(2026, 12, 8, 16, 0, 0),
                        .ListenerRunning = True, .ListenPort = 9101, .Configured = True, .TargetDescription = "192.168.1.50:9100",
                        .BillingName = "Billing Printer", .ForEveryone = True, .LastJobReceived = New DateTime(2026, 12, 8, 15, 41, 0),
                        .Billing = New QueueState() With {.Name = "Billing Printer", .Exists = True, .Driver = "HP Universal Printing PCL 6", .Port = "PrintBill_9101", .SpoolsWholeJobFirst = True},
                        .BillingPort = New PortTarget() With {.IsTcpIp = True, .Host = "127.0.0.1", .Number = 9101, .IsRaw = True, .SnmpEnabled = False},
                        .Printer = New PrinterAnswer() With {.Host = "192.168.1.50", .Port = 9100, .Reachable = True, .ConnectMs = 12, .Answered = True, .PrinterState = 3, .DeviceState = 2,
                                                             .Description = "HP LaserJet Pro M404dn"}}
                    If what = "health-bad" Then
                        made.ListenerRunning = False
                        made.ListenerProblem = "Port 9101 on this PC is already in use by another program."
                        made.ForEveryone = False
                        made.Billing.Jobs.Add(New QueueJob() With {.JobId = 20, .Status = PrintHealth.JobPrinting Or PrintHealth.JobError, .Document = "12.8.2026 Living Revocable Trust.pdf", .Owner = "Lisa Coulson", .Submitted = New DateTime(2026, 12, 8, 15, 53, 0)})
                        made.Billing.Jobs.Add(New QueueJob() With {.JobId = 22, .Status = PrintHealth.JobError, .Document = "12.8.2026 Living Revocable Trust.pdf", .Owner = "Lisa Coulson", .Submitted = New DateTime(2026, 12, 8, 15, 54, 0)})
                        made.Printer = New PrinterAnswer() With {.Host = "192.168.1.50", .Port = 9100, .Reachable = False, .ConnectProblem = "It did not answer within 4 seconds."}
                    ElseIf what = "health-printer" Then
                        made.Printer.Problems.Add("out of paper")
                        made.Printer.Warnings.Add("toner or ink is low")
                        made.Printer.Display = "LOAD TRAY 2 LETTER"
                    End If
                    Application.Run(New HealthForm(Function() made, Function() "2 jobs were removed from the print queue because it was cleared from Check Printing. Print them again if still needed."))
                Case "healthreport"
                    ' The real check for whoever runs this, written to a file: healthreport <db, unused> <output file>
                    Dim reportLines As String
                    Try
                        Directory.CreateDirectory(AppPaths.DataDir)
                        Using own As New Store(AppPaths.DatabasePath)
                            Dim effective As AppSettings = SettingsIo.Load(own)
                            Dim listening As Boolean = False
                            Try
                                Using probe As New Net.Sockets.TcpClient()
                                    probe.Connect("127.0.0.1", effective.ListenPort)
                                    listening = True
                                End Using
                            Catch
                            End Try
                            Dim gathered As HealthFacts = HealthCheck.Gather(effective, listening, "", Nothing, "")
                            reportLines = HealthCheck.FullReport(gathered, PrintHealth.Evaluate(gathered))
                        End Using
                    Catch ex As Exception
                        reportLines = "FAILED " & ex.GetType().Name & ": " & ex.Message
                    End Try
                    File.WriteAllText(args(2), reportLines)
                Case "billsent"
                    ' Stands in for "PrintBill billed this job and sent it on": billsent <db, unused> <output file> <printer> <job number> <document>
                    ' Adds a print log record for whoever runs this and notes the Windows job it belongs to. PrintBill must not be running.
                    Try
                        Directory.CreateDirectory(AppPaths.DataDir)
                        Dim newId As Long
                        Using own As New Store(AppPaths.DatabasePath)
                            newId = own.AddJob(New JobRecord() With {
                                .PrintedAt = DateTime.Now, .UserName = Environment.UserName, .Computer = Environment.MachineName, .Printer = args(3),
                                .Document = args(5), .BillingNumber = "1001", .Pages = 4, .IsColor = False, .PricePerPage = 0.1D, .Total = 0.4D})
                        End Using
                        Dim sentList As SentJobList = SentJobList.Parse(If(File.Exists(AppPaths.SentJobsPath), File.ReadAllText(AppPaths.SentJobsPath), ""), DateTime.Now)
                        sentList.Add(args(3), Integer.Parse(args(4)), args(5), newId, DateTime.Now)
                        File.WriteAllText(AppPaths.SentJobsPath, sentList.ToText())
                        File.WriteAllText(args(2), "RECORD " & newId.ToString())
                    Catch ex As Exception
                        File.WriteAllText(args(2), "FAILED " & ex.GetType().Name & ": " & ex.Message)
                    End Try
                Case "countrecords"
                    ' How many print log records whoever runs this has for a document: countrecords <db, unused> <output file> <document>
                    Try
                        Using own As New Store(AppPaths.DatabasePath)
                            File.WriteAllText(args(2), "COUNT " & own.GetJobs(Nothing, Nothing, "").Where(Function(x) x.Document = args(3)).Count().ToString())
                        End Using
                    Catch ex As Exception
                        File.WriteAllText(args(2), "FAILED " & ex.GetType().Name & ": " & ex.Message)
                    End Try
                Case "usersettings"
                    ' What PrintBill would use for whoever runs this: usersettings <db, unused> <output file>
                    Dim lines As New List(Of String)()
                    Try
                        Directory.CreateDirectory(AppPaths.DataDir)
                        Using own As New Store(AppPaths.DatabasePath)
                            Dim effective As AppSettings = SettingsIo.Load(own)
                            lines.Add("USER=" & Environment.UserName)
                            lines.Add("DATADIR=" & AppPaths.DataDir)
                            lines.Add("INSTALLDIR=" & Installer.InstallDir)
                            lines.Add("CONFIGURED=" & effective.IsConfigured.ToString())
                            lines.Add("TARGET=" & effective.TargetDescription)
                            lines.Add("PRICES=" & effective.PriceBw.ToString(Globalization.CultureInfo.InvariantCulture) & "/" & effective.PriceColor.ToString(Globalization.CultureInfo.InvariantCulture))
                            lines.Add("OWNCONFIGURED=" & own.LoadSettings().IsConfigured.ToString())
                            lines.Add("INSTALLED=" & Installer.IsInstalled.ToString())
                            lines.Add("STARTSATSIGNIN=" & Installer.GetStartWithWindows().ToString())
                            lines.Add("FOREVERYONE=" & PrinterSetup.IsSetUpForEveryone.ToString())
                            lines.Add("DECLINED=" & Installer.HasDeclined().ToString())
                        End Using
                    Catch ex As Exception
                        lines.Add("USER=" & Environment.UserName)
                        lines.Add("LOCALAPPDATA=" & Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData))
                        lines.Add("FAILED=" & ex.GetType().Name & ": " & ex.Message)
                    End Try
                    File.WriteAllLines(args(2), lines)
                Case "sendraw"
                    ' Prints a file through an installed Windows printer exactly as given: sendraw <db> <printer> <file>
                    Try
                        Spooler.SendRaw(args(2), args(3), "PrintBill check " & Path.GetFileName(args(3)), Nothing)
                        Console.WriteLine("SENT ok")
                    Catch ex As Exception
                        Console.WriteLine("SENT failed | " & ex.Message)
                    End Try
                Case "printers"
                    For Each p In Spooler.ListPrinters("Billing Printer", False)
                        Console.WriteLine("ALL  | " & p.Name & " | " & p.Driver & " | " & p.Port & " | " & p.Host & If(p.Host.Length > 0, ":" & p.HostPort.ToString(), ""))
                    Next
                    For Each p In Spooler.ListPrinters("Billing Printer", True)
                        Console.WriteLine("REAL | " & p.Name & " | " & p.Driver & " | " & p.Port & " | " & p.Host & If(p.Host.Length > 0, ":" & p.HostPort.ToString(), ""))
                    Next
                Case "export"
                    Dim start As New ExportOptions() With {.FromDate = New Date(2026, 12, 1), .ToDate = New Date(2026, 12, 31)}
                    start.BillingNumbers.Add("1001")
                    start.BillingNumbers.Add("3310")
                    Application.Run(New ExportForm(s.GetJobs(Nothing, Nothing, ""), start, s.GetClientNames()))
                Case "settings"
                    Application.Run(New SettingsForm(settings, "listening now"))
                Case "edit"
                    Application.Run(New EditRecordForm(s.GetJobs(Nothing, Nothing, "")(1), settings))
                Case "edit-nocharge"
                    Dim free As New JobRecord() With {
                        .Id = 1, .PrintedAt = New DateTime(2026, 12, 8, 9, 30, 0), .Document = "Office memo.docx",
                        .BillingNumber = Pricing.NoChargeBillingNumber, .Pages = 12, .IsColor = True, .PricePerPage = 0D, .Total = 0D}
                    Application.Run(New EditRecordForm(free, settings))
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
