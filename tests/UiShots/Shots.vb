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
                    ' The quick question PrintBill asks first, put to GitHub's web site itself.
                    If String.Equals(apiBase, UpdateCheck.GitHubApi, StringComparison.OrdinalIgnoreCase) Then
                        Dim onWeb As Version = Updater.NewestOnWeb(UpdateCheck.GitHubWeb, repo)
                        Console.WriteLine("WEB " & If(onWeb Is Nothing, "no answer", onWeb.ToString(3)))
                        Dim quick As UpdateCheckResult = Updater.Check(repo, "", If(onWeb, New Version(0, 0, 1)), "http://127.0.0.1:9/", UpdateCheck.GitHubWeb)
                        Console.WriteLine("QUICK " & quick.State.ToString() & " | " & quick.Message)
                    End If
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
                        .Version = "1.7.16", .UserName = "Dana Reyes", .Computer = "FRONTDESK", .CheckedAt = New DateTime(2026, 12, 8, 16, 0, 0),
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
                        made.Billing.Jobs.Add(New QueueJob() With {.JobId = 20, .Status = PrintHealth.JobPrinting Or PrintHealth.JobError, .Document = "12.8.2026 Living Revocable Trust.pdf", .Owner = "Dana Reyes", .Submitted = New DateTime(2026, 12, 8, 15, 53, 0)})
                        made.Billing.Jobs.Add(New QueueJob() With {.JobId = 22, .Status = PrintHealth.JobError, .Document = "12.8.2026 Living Revocable Trust.pdf", .Owner = "Dana Reyes", .Submitted = New DateTime(2026, 12, 8, 15, 54, 0)})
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
                Case "office-off", "office-on", "office-problem"
                    ' The Office Billing window: not joined, joined and working, joined with an expired token.
                    Dim sampleKey As OfficeKey = OfficeKey.Create("DonnyIRIS/PrintBill-office-data", "github_pat_EXAMPLE")
                    Dim others As New OfficeData()
                    others.People.Add(New OfficePerson() With {.User = "Dana Reyes", .Computer = "FRONTDESK", .Jobs = 212, .LastSent = DateTime.Now.AddMinutes(-9)})
                    others.People.Add(New OfficePerson() With {.User = "Tom", .Computer = "BACKOFFICE", .Jobs = 87, .LastSent = DateTime.Now.AddHours(-3)})
                    others.People.Add(New OfficePerson() With {.User = "Reception", .Computer = "RECEPTION-PC", .Jobs = 14, .LastSent = DateTime.Now.AddDays(-6)})
                    Dim joined As Boolean = what <> "office-off"
                    Application.Run(New OfficeForm(New OfficeAdmin() With {
                        .Key = Function() If(joined, sampleKey, Nothing),
                        .Status = Function() If(what = "office-problem",
                                                "Could not update at 9:42 AM: GitHub did not accept the office's access token. It has probably expired or been removed. Make a new token for the repository DonnyIRIS/PrintBill-office-data and enter a new office key on each PC. What was received before is still shown.",
                                                "Last updated 4 minutes ago (9:42 AM). Updates run every 15 minutes."),
                        .Load = Function() others,
                        .Apply = Function(k As OfficeKey) New OfficeApplyResult() With {.Ok = True},
                        .Leave = Function() "This PC no longer takes part in the office's billing.",
                        .Refresh = Sub(done As Action) done()}))
                Case "log-everyone"
                    ' The Print Log showing everyone: the seeded log is this person's, and two other people's jobs are added.
                    Dim received As New OfficeData()
                    Dim mine As List(Of JobRecord) = s.GetJobs(Nothing, Nothing, "")
                    Dim turn As Integer = 0
                    For Each r In mine.Take(40)
                        turn += 1
                        received.Records.Add(New JobRecord() With {.Id = 0, .PrintedAt = r.PrintedAt.AddMinutes(37), .UserName = If(turn Mod 2 = 0, "Dana Reyes", "Tom"),
                            .Computer = If(turn Mod 2 = 0, "FRONTDESK", "BACKOFFICE"), .Printer = r.Printer, .Document = "Other " & r.Document, .BillingNumber = r.BillingNumber,
                            .Pages = r.Pages + 2, .IsColor = r.IsColor, .PricePerPage = r.PricePerPage, .Total = Pricing.Total(r.Pages + 2, r.PricePerPage)})
                    Next
                    received.People.Add(New OfficePerson() With {.User = "Dana Reyes", .Computer = "FRONTDESK", .Jobs = 20, .LastSent = DateTime.Now.AddMinutes(-9)})
                    received.People.Add(New OfficePerson() With {.User = "Tom", .Computer = "BACKOFFICE", .Jobs = 20, .LastSent = DateTime.Now.AddDays(-5)})
                    Dim everyoneLog As New LogForm(s, Function() settings, Sub() Return, Sub() Return, New OfficeLink() With {
                        .IsOn = Function() True, .Load = Function() received,
                        .Status = Function() "Last updated 4 minutes ago (9:42 AM). Updates run every 15 minutes.",
                        .Refresh = Sub(done As Action) done()})
                    everyoneLog.ShowEveryone()
                    Application.Run(everyoneLog)
                Case "officekey"
                    ' Writes an office key for a repository, branch and token to a file: officekey <db, unused> <output file> <repo> <branch> <token>
                    File.WriteAllText(args(2), OfficeKey.Create(args(3), args(5), args(4)).ToText())
                Case "officesync"
                    ' One round of office billing for a made-up person with their own data folder, against GitHub itself:
                    ' officesync <db, unused> <output file> <data folder> <key file> <computer> <user> <document to print, or -> <amount>
                    Dim outLines As New List(Of String)()
                    Try
                        Directory.CreateDirectory(args(3))
                        Dim officeKey As OfficeKey = OfficeKey.Parse(File.ReadAllText(args(4)))
                        If officeKey Is Nothing Then Throw New InvalidOperationException("the key file does not hold an office key")
                        Using own As New Store(Path.Combine(args(3), "PrintBill.db"))
                            If args(7) <> "-" Then
                                own.AddJob(New JobRecord() With {.PrintedAt = DateTime.Now, .UserName = args(6), .Computer = args(5), .Printer = "Office Test Printer", .Document = args(7),
                                                                 .BillingNumber = "1001", .Pages = 4, .IsColor = False, .PricePerPage = 0.1D,
                                                                 .Total = Decimal.Parse(args(8), Globalization.CultureInfo.InvariantCulture)})
                            End If
                            Dim sync As New OfficeSync(New GitHubFiles(officeKey, "PrintBill-check/" & Updater.CurrentVersion.ToString(3)), officeKey, args(3))
                            Dim round As OfficeSyncResult = sync.Run(own.GetJobs(Nothing, Nothing, ""), own.GetClientNames(), args(5), args(6), Updater.CurrentVersion.ToString(3), DateTime.UtcNow)
                            outLines.Add(If(round.Ok, "OK", "PROBLEM " & round.Problem) & " uploaded=" & round.Uploaded.ToString() & " downloaded=" & round.Downloaded.ToString() & " unreadable=" & round.Unreadable.ToString())
                            outLines.AddRange(round.UnreadableNotes.Select(Function(n) "UNREADABLE " & n))
                        End Using
                        Dim got As OfficeData = OfficeSync.LoadReceived(args(3))
                        outLines.Add("RECEIVED jobs=" & got.Records.Count.ToString() & " people=" & got.People.Count.ToString() & " total=" & got.Records.Sum(Function(x) x.Total).ToString(Globalization.CultureInfo.InvariantCulture))
                        For Each r In got.Records
                            outLines.Add("JOB " & r.UserName & "@" & r.Computer & " | " & r.Document & " | " & r.Total.ToString(Globalization.CultureInfo.InvariantCulture))
                        Next
                    Catch ex As Exception
                        outLines.Add("FAILED " & ex.GetType().Name & ": " & ex.Message)
                    End Try
                    File.WriteAllLines(args(2), outLines)
                Case "fakegithub"
                    ' A stand-in for GitHub on the build machine, offering one PrintBill.exe as the newest release:
                    ' fakegithub <db, unused> <output file> <store:THUMBPRINT or pfx:FILE> <port> <owner/name> <version> <PrintBill.exe> <stop file> [API address]
                    StandInGitHub.Run(args(2), args(3), Integer.Parse(args(4)), args(5), args(6), args(7), args(8), If(args.Length > 9, args(9), UpdateCheck.GitHubApi))
                Case "fakeprinter"
                    ' A stand-in printer: fakeprinter <db, unused> <output file> <port> <folder> <stop file>
                    Driver.FakePrinter(args(2), Integer.Parse(args(3)), args(4), args(5))
                Case "answer"
                    ' Answers the running PrintBill's billing prompt: answer <db, unused> <output file> <billing number> <bw|color|none> <print|cancel|tryagain|look> <seconds>
                    Driver.Answer(args(2), args(3), args(4), args(5), Integer.Parse(args(6)))
                Case "answerplain"
                    ' The same with plain Windows messages only (no accessibility route): answerplain <db, unused> <output file> <billing number> <bw|color> <seconds>
                    Driver.AnswerPlain(args(2), args(3), args(4), Integer.Parse(args(5)))
                Case "soak"
                    ' A long run of jobs through the receiving and sending parts: soak <db, unused> <output file> <jobs>
                    Driver.Soak(args(2), Integer.Parse(args(3)))
                Case "signal"
                    ' Sends a word to the running PrintBill the way a second launch does: signal <db, unused> <output file> <word>
                    File.WriteAllText(args(2), If(InstanceSignal.Send(args(3), 5000), "SENT", "NOBODY LISTENING"))
                Case "leakcheck"
                    ' Asks Windows what PrintBill asks every few seconds, many times over: leakcheck <db, unused> <output file> <printer> <rounds>
                    Driver.LeakCheck(args(2), args(3), Integer.Parse(args(4)))
                Case "portowner"
                    ' Who holds a port on this PC, as PrintBill would say it: portowner <db, unused> <output file> <port>
                    Try
                        Dim holder As PortHolderInfo = PortOwner.Find(Integer.Parse(args(3)))
                        Dim words As String() = PrintHealth.DescribePortHolder(Integer.Parse(args(3)), holder)
                        File.WriteAllLines(args(2), {
                            If(holder Is Nothing, "NOBODY", "HOLDER " & holder.ProcessName & " | process " & holder.ProcessId.ToString() & " | user " & holder.UserName & " | same person " & holder.SamePerson.ToString()),
                            "SAYS " & words(0), "ADVICE " & words(1)})
                    Catch ex As Exception
                        File.WriteAllText(args(2), "FAILED " & ex.GetType().Name & ": " & ex.Message)
                    End Try
                Case "procstats"
                    ' What a running program holds on to: procstats <db, unused> <output file> <process id>
                    Driver.ProcStats(args(2), Integer.Parse(args(3)))
                Case "screen"
                    ' A picture of one window on the screen: screen <db, unused> <png file> <window title>
                    Driver.Screen(args(2), args(3))
                Case "records"
                    ' The print log of whoever runs this, oldest first: records <db, unused> <output file>
                    Try
                        Using own As New Store(AppPaths.DatabasePath)
                            Dim rows As List(Of JobRecord) = own.GetJobs(Nothing, Nothing, "").OrderBy(Function(x) x.Id).ToList()
                            Dim listed As New List(Of String) From {"RECORDS " & rows.Count.ToString()}
                            listed.AddRange(rows.Select(Function(x) "RECORD " & x.Id.ToString() & " | " & x.Document & " | " & x.BillingNumber & " | " & x.Pages.ToString() & " | " &
                                                            If(x.IsColor, "COLOR", "BW") & " | " & x.Total.ToString("0.00", Globalization.CultureInfo.InvariantCulture)))
                            File.WriteAllLines(args(2), listed)
                        End Using
                    Catch ex As Exception
                        File.WriteAllText(args(2), "FAILED " & ex.GetType().Name & ": " & ex.Message)
                    End Try
                Case "inheritspawn"
                    ' What a version before the fix did at an update: with its listening socket open, it started the new
                    ' version as a child (which Windows hands every open socket), then closed its own socket and ended.
                    ' inheritspawn <db, unused> <output file> <port> <PrintBill.exe to start with /updated>
                    Try
                        Dim held As New System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, Integer.Parse(args(3)))
                        held.Start()
                        Dim child As Process = Process.Start(New ProcessStartInfo(args(4), "/updated") With {.UseShellExecute = False, .WorkingDirectory = Path.GetDirectoryName(args(4))})
                        File.WriteAllText(args(2), "SPAWNED " & child.Id.ToString())
                        held.Stop()
                    Catch ex As Exception
                        File.WriteAllText(args(2), "FAILED " & ex.GetType().Name & ": " & ex.Message)
                    End Try
                Case "guideshots"
                    ' Pictures of PrintBill's windows with made-up printing, for the user guide: guideshots <db: new and empty> <folder>
                    GuideShots.Run(s, settings, args(2))
                Case "reportedit"
                    ' Corrects a mistake on the Monthly report the way a person does, and says what the window and the print log
                    ' show after each step: reportedit <db: new and empty> <output file> [picture file]
                    ReportCheck.Run(s, settings, args(2), If(args.Length > 3, args(3), ""))
                Case "logshot"
                    ' A picture of the Print Log as Windows itself draws it: logshot <db> <output png> <jobs|report>
                    Dim shotForm As New LogForm(s, Function() settings, Sub() Return, Sub() Return)
                    shotForm.StartPosition = FormStartPosition.Manual
                    shotForm.Location = New System.Drawing.Point(0, 0)
                    AddHandler shotForm.Shown, Sub()
                                                   If args(3) = "report" Then shotForm.ShowMonthlyReport()
                                                   Dim wait As New System.Windows.Forms.Timer() With {.Interval = 1500}
                                                   AddHandler wait.Tick, Sub()
                                                                             wait.Stop()
                                                                             Using picture As New System.Drawing.Bitmap(shotForm.Width, shotForm.Height)
                                                                                 shotForm.DrawToBitmap(picture, New System.Drawing.Rectangle(0, 0, picture.Width, picture.Height))
                                                                                 picture.Save(args(2), System.Drawing.Imaging.ImageFormat.Png)
                                                                             End Using
                                                                             shotForm.Close()
                                                                         End Sub
                                                   wait.Start()
                                               End Sub
                    Application.Run(shotForm)
                Case "logtop"
                    ' How far down the Print Log's numbers start, to catch empty space above them: logtop <db> <output file>
                    Dim plainLog As New LogForm(s, Function() settings, Sub() Return, Sub() Return)
                    AddHandler plainLog.Shown, Sub()
                                                   Application.DoEvents()
                                                   Dim all As New List(Of Control)()
                                                   Dim walk As Action(Of Control) = Nothing
                                                   walk = Sub(c As Control)
                                                              all.Add(c)
                                                              For Each child As Control In c.Controls
                                                                  walk(child)
                                                              Next
                                                          End Sub
                                                   walk(plainLog)
                                                   Dim tabs As Control = all.First(Function(c) TypeOf c Is TabControl)
                                                   Dim today As Control = all.First(Function(c) TypeOf c Is Button AndAlso c.Text = "Today")
                                                   Dim above As Control = tabs.Parent.Controls.Cast(Of Control)().Where(Function(c) c.Visible AndAlso c.Top < tabs.Top).OrderByDescending(Function(c) c.Top).First()
                                                   File.WriteAllText(args(2), "TILESTOP=" & above.Top.ToString() & " BUTTON=" & today.Height.ToString() & " FILTERS=" & today.Parent.Height.ToString() &
                                                                     " WIDTH=" & plainLog.ClientSize.Width.ToString() & " DPI=" & plainLog.DeviceDpi.ToString())
                                                   plainLog.Close()
                                               End Sub
                    Application.Run(plainLog)
                Case "officeprobe"
                    ' Follows one file through every stage on this machine, then through GitHub and back, and says where it stops matching:
                    ' officeprobe <db, unused> <output file> <key file>
                    Dim probe As New List(Of String)()
                    Try
                        Dim probeKey As OfficeKey = OfficeKey.Parse(File.ReadAllText(args(3)))
                        Dim sample As New List(Of JobRecord) From {New JobRecord() With {.PrintedAt = DateTime.Now, .UserName = "Probe", .Computer = "PROBEPC", .Printer = "P", .Document = "Probe.docx",
                            .BillingNumber = "1001", .Pages = 3, .IsColor = True, .PricePerPage = 0.25D, .Total = 0.75D}}
                        Dim built As Dictionary(Of String, OfficeFile) = OfficeFiles.Build(sample, New Dictionary(Of String, String) From {{"1001", "Probe Client"}}, "PROBEPC", "Probe", "0.0.0", DateTime.UtcNow)
                        probe.Add("BUILT " & String.Join(",", built.Keys))
                        Dim first As OfficeFile = built.Values.First(Function(f) f.Month <> OfficeFile.NamesMonth)
                        Dim json As Byte() = OfficeFiles.ToJson(first)
                        probe.Add("JSON " & json.Length.ToString() & " " & Text.Encoding.UTF8.GetString(json))
                        Dim back As OfficeFile = OfficeFiles.FromJson(json)
                        probe.Add("FROMJSON " & If(back Is Nothing, "nothing", "month=" & back.Month & " jobs=" & back.Jobs.Count.ToString()))
                        Dim sealedBytes As Byte() = OfficeFiles.Seal(json, probeKey.Code)
                        Dim opened As Byte() = OfficeFiles.Open(sealedBytes, probeKey.Code)
                        probe.Add("SEAL " & sealedBytes.Length.ToString() & " OPEN " & If(opened Is Nothing, "nothing", If(opened.SequenceEqual(json), "same", "different " & opened.Length.ToString())))
                        Dim files As New GitHubFiles(probeKey, "PrintBill-check/" & Updater.CurrentVersion.ToString(3))
                        Dim remote As String = "probe/" & Guid.NewGuid().ToString("N").Substring(0, 20) & OfficeFiles.Extension
                        Dim sha As String = files.Write(remote, sealedBytes, "")
                        probe.Add("WRITE sha=" & sha)
                        Dim listed As RemoteEntry = files.List("probe").FirstOrDefault(Function(e) remote.EndsWith("/" & e.Name))
                        probe.Add("LIST " & If(listed Is Nothing, "not there", "size=" & listed.Size.ToString() & " sha=" & listed.Sha & " path=" & listed.Path))
                        Dim fetched As Byte() = If(files.Read(remote, sha), New Byte() {})
                        probe.Add("READ " & fetched.Length.ToString() & " " & If(fetched.SequenceEqual(sealedBytes), "same", "DIFFERENT"))
                        probe.Add("READ starts " & BitConverter.ToString(fetched, 0, Math.Min(48, fetched.Length)))
                        probe.Add("SENT starts " & BitConverter.ToString(sealedBytes, 0, Math.Min(48, sealedBytes.Length)))
                        Dim reopened As Byte() = OfficeFiles.Open(fetched, probeKey.Code)
                        probe.Add("REOPEN " & If(reopened Is Nothing, "nothing", If(reopened.SequenceEqual(json), "same", "different")))
                        ' Bytes GitHub takes for text in another encoding: its "raw" answer would re-encode them (that broke about 1 file in 20).
                        Dim looksLikeText As Byte() = New Byte() {&HFE, &HFF}.Concat(Text.Encoding.BigEndianUnicode.GetBytes("PBL1 looks like UTF-16 text to GitHub")).Concat(New Byte() {&HD8, 0, 0, &H41, 7}).ToArray()
                        Dim textName As String = "probe/" & Guid.NewGuid().ToString("N").Substring(0, 20) & OfficeFiles.Extension
                        Dim textSha As String = files.Write(textName, looksLikeText, "")
                        Dim textBack As Byte() = If(files.Read(textName, textSha), New Byte() {})
                        probe.Add("UTF16 sent " & looksLikeText.Length.ToString() & " got " & textBack.Length.ToString() & " " & If(textBack.SequenceEqual(looksLikeText), "same", "DIFFERENT"))
                        ' The same many times over with files of random size, each read straight after it was written, as the next PC would.
                        Dim random As New Random()
                        Dim wrong As Integer = 0
                        Dim lateListings As Integer = 0
                        For round As Integer = 1 To 20
                            Dim plain(random.Next(40, 2500)) As Byte
                            random.NextBytes(plain)
                            Dim sent As Byte() = OfficeFiles.Seal(plain, probeKey.Code)
                            Dim name As String = "probe/" & Guid.NewGuid().ToString("N").Substring(0, 20) & OfficeFiles.Extension
                            Dim sentSha As String = files.Write(name, sent, "")
                            Dim seen As RemoteEntry = files.List("probe").FirstOrDefault(Function(e) name.EndsWith("/" & e.Name))
                            Dim got As Byte() = If(files.Read(name, sentSha), New Byte() {})
                            ' GitHub's folder listing can be a moment behind a write; the next round of sending and receiving picks the file up.
                            If seen Is Nothing Then lateListings += 1
                            If got.SequenceEqual(sent) Then Continue For
                            wrong += 1
                            probe.Add("ROUND " & round.ToString() & " sent " & sent.Length.ToString() & " listed " & If(seen Is Nothing, "no", seen.Size.ToString()) & " got " & got.Length.ToString() &
                                      " starts " & BitConverter.ToString(got, 0, Math.Min(40, got.Length)) & " text " & New String(Text.Encoding.ASCII.GetString(got, 0, Math.Min(160, got.Length)).Select(Function(ch) If(Char.IsControl(ch), "."c, ch)).ToArray()))
                            For Each waitMs In {1000, 3000, 8000}
                                Threading.Thread.Sleep(waitMs)
                                Dim again As Byte() = If(files.Read(name, sentSha), New Byte() {})
                                probe.Add("ROUND " & round.ToString() & " after " & waitMs.ToString() & " ms more: " & again.Length.ToString() & " " & If(again.SequenceEqual(sent), "same", "DIFFERENT"))
                                If again.SequenceEqual(sent) Then Exit For
                            Next
                        Next
                        probe.Add("LISTINGS behind the write: " & lateListings.ToString() & " of 20")
                        probe.Add("ROUNDS wrong=" & wrong.ToString() & " of 20")
                    Catch ex As Exception
                        probe.Add("FAILED " & ex.GetType().Name & ": " & ex.Message)
                    End Try
                    File.WriteAllLines(args(2), probe)
                Case "addrecord"
                    ' Adds a print log record for whoever runs this, with PrintBill running or not: addrecord <db, unused> <output file> <document> <amount>
                    Try
                        Directory.CreateDirectory(AppPaths.DataDir)
                        Using own As New Store(AppPaths.DatabasePath)
                            own.AddJob(New JobRecord() With {
                                .PrintedAt = DateTime.Now, .UserName = Environment.UserName, .Computer = Environment.MachineName, .Printer = "Office Test Printer",
                                .Document = args(3), .BillingNumber = "1001", .Pages = 4, .IsColor = False, .PricePerPage = 0.1D,
                                .Total = Decimal.Parse(args(4), Globalization.CultureInfo.InvariantCulture)})
                        End Using
                        File.WriteAllText(args(2), "OK")
                    Catch ex As Exception
                        File.WriteAllText(args(2), "FAILED " & ex.GetType().Name & ": " & ex.Message)
                    End Try
                Case "officeleave"
                    ' Takes this PC out of office billing, as Leave does in the Office Billing window: officeleave <db, unused> <output file>
                    Try
                        Using own As New Store(AppPaths.DatabasePath)
                            OfficeKeyStore.Clear(own)
                            File.WriteAllText(args(2), If(OfficeKeyStore.Load(own) Is Nothing, "LEFT", "STILL JOINED"))
                        End Using
                    Catch ex As Exception
                        File.WriteAllText(args(2), "FAILED " & ex.GetType().Name & ": " & ex.Message)
                    End Try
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
                Case "prompt-old"
                    ' A document that has been held for two days (PrintBill was stopped, or nobody answered), with one more waiting.
                    Dim held As New HeldJob() With {
                        .Id = "x", .DataPath = dbPath, .Document = "Engagement letter - Hartwell.docx", .WindowsPages = 3, .WindowsColor = False,
                        .ReceivedAt = DateTime.Now.AddDays(-2).Date.AddHours(14).AddMinutes(14), .Analysis = New JobAnalysis()}
                    ' Shown the way PrintBill shows it (as a dialog), so that its buttons behave as they do there.
                    Using asked As New PromptForm(held, settings, s.RecentBillingNumbers(25), s.GetClientNames(), 1,
                                                  Sub(j As HeldJob, p As Action(Of Long, Long)) Return)
                        Dim answer As DialogResult = asked.ShowDialog()
                        Console.WriteLine("RESULT " & answer.ToString() & " discarded=" & asked.Discarded.ToString())
                    End Using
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
