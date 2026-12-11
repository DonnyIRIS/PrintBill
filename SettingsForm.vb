Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Drawing
Imports System.Net.Sockets
Imports System.Windows.Forms

''' <summary>Settings: where jobs are released, the Billing Printer entry, prices, and install options.</summary>
Public Class SettingsForm
    Inherits Form

    Private ReadOnly _original As AppSettings

    Private ReadOnly _optIp As New RadioButton()
    Private ReadOnly _txtHost As New TextBox()
    Private ReadOnly _numTargetPort As New NumericUpDown()
    Private ReadOnly _btnTest As Button = Ui.MakeButton("Test")
    Private ReadOnly _optPrinter As New RadioButton()
    Private ReadOnly _cboTargetPrinter As New ComboBox()

    Private ReadOnly _txtQueue As New TextBox()
    Private ReadOnly _numListenPort As New NumericUpDown()
    Private ReadOnly _lblListenStatus As New Label()
    Private ReadOnly _cboDriverSource As New ComboBox()
    Private ReadOnly _btnCreate As Button = Ui.MakeButton("Create Billing Printer…")
    Private ReadOnly _btnCopy As Button = Ui.MakeButton("Copy setup commands")

    Private ReadOnly _numBw As New NumericUpDown()
    Private ReadOnly _numColor As New NumericUpDown()

    Private ReadOnly _chkStartup As New CheckBox()
    Private ReadOnly _chkSample As New CheckBox()
    Private ReadOnly _numStuck As New NumericUpDown()
    Private ReadOnly _btnInstall As Button = Ui.MakeButton("Install for this user")
    Private ReadOnly _btnUninstall As Button = Ui.MakeButton("Uninstall…")
    Private ReadOnly _btnDesktopIcon As Button = Ui.MakeButton("Add desktop icon")
    Private ReadOnly _btnOpenFolder As Button = Ui.MakeButton("Open data folder")

    Private ReadOnly _chkUpdateAuto As New CheckBox()
    Private ReadOnly _txtUpdateRepo As New TextBox()
    Private ReadOnly _txtUpdateToken As New TextBox()
    Private ReadOnly _btnCheckUpdate As Button = Ui.MakeButton("Check for updates now")
    Private ReadOnly _lblUpdateStatus As New Label()
    Private _checkingUpdate As Boolean

    Private ReadOnly _btnSave As Button = Ui.MakeButton("Save")
    Private ReadOnly _btnCancel As Button = Ui.MakeButton("Cancel")

    ''' <summary>The edited settings (valid after ShowDialog returns OK).</summary>
    Public Property Result As AppSettings

    ''' <summary>True when the user chose Uninstall; the caller removes PrintBill and exits.</summary>
    Public Property UninstallRequested As Boolean
    ''' <summary>True when the user chose to install a new version now; the caller starts the update once this window has closed.</summary>
    Public Property UpdateNowRequested As Boolean

    ''' <param name="updateStatus">What the last automatic check for updates found ("" when none has run yet).</param>
    Public Sub New(settings As AppSettings, listenerStatus As String, Optional updateStatus As String = "")
        _original = settings

        SuspendLayout()
        Ui.Prepare(Me)
        Text = "Settings - " & Ui.Title
        FormBorderStyle = FormBorderStyle.FixedDialog
        MaximizeBox = False
        MinimizeBox = False
        StartPosition = FormStartPosition.CenterScreen
        AutoSize = True
        AutoSizeMode = AutoSizeMode.GrowAndShrink

        Dim printers As List(Of String) = Spooler.InstalledPrinters()
        Const WrapWidth As Integer = 560
        Dim indent As New Padding(14, 0, 0, 0)

        Dim root As TableLayoutPanel = Ui.MakeTable(1)
        root.Padding = New Padding(14)
        root.Location = New Point(0, 0)

        ' ------------------------------------------------ 1. real printer
        root.Controls.Add(Ui.MakeLabel("1.  Real printer - where held jobs are released", True))
        Dim t1 As TableLayoutPanel = Ui.MakeTable(2)
        t1.Margin = indent

        _optIp.Text = "Network printer at IP &address:"
        _optIp.AutoSize = True
        _optIp.Margin = New Padding(3, 5, 8, 3)
        _txtHost.Width = 150
        _txtHost.MaxLength = 255
        _txtHost.Text = settings.TargetHost
        ConfigurePort(_numTargetPort, settings.TargetPort)
        _btnTest.Margin = New Padding(8, 1, 3, 1)
        t1.Controls.Add(_optIp, 0, 0)
        t1.Controls.Add(Ui.MakeFlow(_txtHost, Ui.MakeLabel("port"), _numTargetPort, _btnTest), 1, 0)

        _optPrinter.Text = "Installed &Windows printer:"
        _optPrinter.AutoSize = True
        _optPrinter.Margin = New Padding(3, 5, 8, 3)
        _cboTargetPrinter.DropDownStyle = ComboBoxStyle.DropDownList
        _cboTargetPrinter.Width = 330
        FillPrinters(_cboTargetPrinter, printers, settings.BillingQueueName, settings.TargetPrinter)
        t1.Controls.Add(_optPrinter, 0, 1)
        t1.Controls.Add(_cboTargetPrinter, 1, 1)
        root.Controls.Add(t1)

        Dim hint1 As Label = Ui.MakeHint("Use the IP address when the printer is on the network (most office printers accept jobs on port 9100). " &
                                        "Use the installed printer for a USB or shared printer.", WrapWidth)
        hint1.Margin = New Padding(17, 2, 3, 12)
        root.Controls.Add(hint1)

        If settings.TargetMode = AppSettings.ModePrinter Then _optPrinter.Checked = True Else _optIp.Checked = True

        ' -------------------------------------------- 2. billing printer
        root.Controls.Add(Ui.MakeLabel("2.  Billing Printer - the entry people print to", True))
        Dim t2 As TableLayoutPanel = Ui.MakeTable(2)
        t2.Margin = indent

        _txtQueue.Width = 230
        _txtQueue.MaxLength = 200
        _txtQueue.Text = settings.BillingQueueName
        ' Is the entry there, and does it wait for a whole job before sending it?
        Dim queueDetails As Spooler.PrinterDetails = Spooler.GetDetails(settings.BillingQueueName)
        Dim queueStatus As Label = Ui.MakeLabel(If(queueDetails Is Nothing, "not created on this PC yet", "created on this PC"))
        queueStatus.ForeColor = SystemColors.GrayText
        queueStatus.Margin = New Padding(8, 6, 3, 3)
        t2.Controls.Add(Ui.MakeLabel("Name:"), 0, 0)
        t2.Controls.Add(Ui.MakeFlow(_txtQueue, queueStatus), 1, 0)

        ConfigurePort(_numListenPort, settings.ListenPort)
        _lblListenStatus.AutoSize = True
        _lblListenStatus.Text = listenerStatus
        _lblListenStatus.ForeColor = SystemColors.GrayText
        _lblListenStatus.Margin = New Padding(8, 6, 3, 3)
        _lblListenStatus.UseMnemonic = False
        t2.Controls.Add(Ui.MakeLabel("PrintBill listens on port:"), 0, 1)
        t2.Controls.Add(Ui.MakeFlow(_numListenPort, _lblListenStatus), 1, 1)

        _cboDriverSource.DropDownStyle = ComboBoxStyle.DropDownList
        _cboDriverSource.Width = 330
        FillPrinters(_cboDriverSource, printers, settings.BillingQueueName, settings.TargetPrinter)
        If _cboDriverSource.SelectedIndex < 0 AndAlso queueDetails IsNot Nothing Then
            ' The Billing Printer exists already: start on the printer it was made from, so pressing Create again needs no choosing.
            Dim madeFrom As String = PrinterChoice.SuggestFor(Spooler.ListPrinters(settings.BillingQueueName, False), queueDetails.Driver)
            If madeFrom.Length > 0 Then _cboDriverSource.SelectedIndex = _cboDriverSource.FindStringExact(madeFrom)
        End If
        t2.Controls.Add(Ui.MakeLabel("Use the same driver as:"), 0, 2)
        t2.Controls.Add(_cboDriverSource, 1, 2)

        Dim setupButtons As FlowLayoutPanel = Ui.MakeFlow(_btnCreate, _btnCopy)
        setupButtons.Margin = New Padding(0, 4, 0, 0)
        t2.Controls.Add(setupButtons, 1, 3)
        root.Controls.Add(t2)

        If queueDetails IsNot Nothing AndAlso Not queueDetails.SpoolsWholeJobFirst Then
            Dim spoolWarning As Label = Ui.MakeHint("This printer starts sending a job before Windows has finished preparing it, so page counts taken from Windows can come out low. " &
                                                   "Press Create Billing Printer again, or in its Printer properties > Advanced choose ""Start printing after last page is spooled"".", WrapWidth)
            spoolWarning.ForeColor = Color.Firebrick
            spoolWarning.Margin = New Padding(17, 4, 3, 4)
            root.Controls.Add(spoolWarning)
        End If

        Dim hint2 As Label = Ui.MakeHint("Creating the entry is a one-time step on each PC and needs an administrator. It adds a printer that uses the real " &
                                        "printer's driver but hands its output to PrintBill, which holds it until a billing number is entered.", WrapWidth)
        hint2.Margin = New Padding(17, 2, 3, 2)
        root.Controls.Add(hint2)
        Dim everyone As Label
        If PrinterSetup.IsSetUpForEveryone Then
            everyone = Ui.MakeHint("Everyone who signs in to this PC gets PrintBill, with this printer and these prices.", WrapWidth)
        Else
            everyone = Ui.MakeHint("PrintBill is set up for you only. Other people who sign in to this PC can see the Billing Printer but their jobs will " &
                                   "wait in its queue. Press Create Billing Printer… once to set this PC up for everyone.", WrapWidth)
            everyone.ForeColor = Color.Firebrick
        End If
        everyone.Margin = New Padding(17, 2, 3, 12)
        root.Controls.Add(everyone)

        ' ------------------------------------------------------ 3. prices
        root.Controls.Add(Ui.MakeLabel("3.  Price per page", True))
        ConfigurePrice(_numBw, settings.PriceBw)
        ConfigurePrice(_numColor, settings.PriceColor)
        Dim colorLabel As Label = Ui.MakeLabel("Color:")
        colorLabel.Margin = New Padding(20, 6, 8, 6)
        Dim rangeHint As Label = Ui.MakeLabel("(" & Ui.Money(Pricing.MinPrice) & " to " & Ui.Money(Pricing.MaxPrice) & " per page)")
        rangeHint.ForeColor = SystemColors.GrayText
        rangeHint.Margin = New Padding(14, 6, 3, 6)
        Dim prices As FlowLayoutPanel = Ui.MakeFlow(Ui.MakeLabel("Black && White:"), _numBw, colorLabel, _numColor, rangeHint)
        prices.Margin = New Padding(14, 0, 0, 0)
        root.Controls.Add(prices)
        Dim noChargeHint As Label = Ui.MakeHint("Billing number " & Pricing.NoChargeBillingNumber & " is never charged. Jobs entered under it print and are kept in the log at " &
                                               Ui.Money(0D) & ", for printing that no client pays for.", WrapWidth)
        noChargeHint.Margin = New Padding(17, 2, 3, 12)
        root.Controls.Add(noChargeHint)

        ' ----------------------------------------------------- 4. this PC
        root.Controls.Add(Ui.MakeLabel("4.  This PC", True))
        _chkStartup.Text = "&Start PrintBill when I sign in to Windows"
        _chkStartup.AutoSize = True
        _chkStartup.Margin = New Padding(17, 3, 3, 0)
        _chkStartup.Checked = Installer.GetStartWithWindows()
        root.Controls.Add(_chkStartup)
        _chkSample.Text = "&Keep a copy of the most recent job's data (for troubleshooting page counts)"
        _chkSample.AutoSize = True
        _chkSample.Margin = New Padding(17, 3, 3, 3)
        _chkSample.Checked = settings.KeepSample
        root.Controls.Add(_chkSample)
        _numStuck.Minimum = 0
        _numStuck.Maximum = AppSettings.MaxStuckClearMinutes
        _numStuck.Width = 64
        _numStuck.Value = Math.Max(0, Math.Min(AppSettings.MaxStuckClearMinutes, settings.StuckClearMinutes))
        Dim stuckLabel As Label = Ui.MakeLabel("&Remove a job that has been stuck in a print queue for")
        Dim stuckRow As FlowLayoutPanel = Ui.MakeFlow(stuckLabel, _numStuck, Ui.MakeLabel("minutes  (0 = never)"))
        stuckRow.Margin = New Padding(14, 0, 0, 0)
        root.Controls.Add(stuckRow)
        Dim stuckHint As Label = Ui.MakeHint("PrintBill notices a job that cannot be printed, says why, and after this long removes it so that it does not print later " &
                                            "when nobody expects it. A removed job that was already billed is taken off the print log. Check Printing in the PrintBill icon's menu shows the same at any time.", WrapWidth)
        stuckHint.Margin = New Padding(17, 0, 3, 6)
        root.Controls.Add(stuckHint)
        Dim pcButtons As FlowLayoutPanel = Ui.MakeFlow(_btnInstall, _btnDesktopIcon, _btnOpenFolder, _btnUninstall)
        pcButtons.Margin = New Padding(14, 4, 0, 0)
        root.Controls.Add(pcButtons)
        Dim dbHint As Label = Ui.MakeHint("Database: " & AppPaths.DatabasePath, WrapWidth)
        dbHint.Margin = New Padding(17, 4, 3, 8)
        dbHint.UseMnemonic = False
        root.Controls.Add(dbHint)

        ' ----------------------------------------------------- 5. updates
        root.Controls.Add(Ui.MakeLabel("5.  Updates", True))
        _chkUpdateAuto.Text = "Install new &versions automatically (looks a minute after starting, then every 15 minutes)"
        _chkUpdateAuto.AutoSize = True
        _chkUpdateAuto.Margin = New Padding(17, 3, 3, 3)
        _chkUpdateAuto.Checked = settings.UpdateAuto
        root.Controls.Add(_chkUpdateAuto)
        _txtUpdateRepo.Width = 200
        _txtUpdateRepo.MaxLength = 140
        _txtUpdateRepo.Text = settings.UpdateRepo
        _txtUpdateToken.Width = 200
        _txtUpdateToken.MaxLength = 300
        _txtUpdateToken.UseSystemPasswordChar = True
        Try
            _txtUpdateToken.Text = Updater.Unprotect(settings.UpdateToken)
        Catch
        End Try
        Dim tokenLabel As Label = Ui.MakeLabel("Access token:")
        tokenLabel.Margin = New Padding(14, 6, 8, 6)
        Dim updateRow As FlowLayoutPanel = Ui.MakeFlow(Ui.MakeLabel("GitHub repository:"), _txtUpdateRepo, tokenLabel, _txtUpdateToken)
        updateRow.Margin = New Padding(14, 0, 0, 0)
        root.Controls.Add(updateRow)
        Dim tokenHint As Label = Ui.MakeHint(
            "New versions come from this repository's Releases. A token is needed only while the repository is private " &
            "(fine-grained, read-only Contents on that one repository); it is stored encrypted for this Windows user.", WrapWidth)
        tokenHint.Margin = New Padding(17, 2, 3, 4)
        root.Controls.Add(tokenHint)
        _lblUpdateStatus.AutoSize = True
        _lblUpdateStatus.UseMnemonic = False
        _lblUpdateStatus.MaximumSize = New Size(WrapWidth - 190, 0)
        _lblUpdateStatus.Anchor = AnchorStyles.Left
        _lblUpdateStatus.Margin = New Padding(8, 6, 3, 6)
        _lblUpdateStatus.Text = "This is version " & Updater.CurrentVersion.ToString(3) & "." & If(String.IsNullOrEmpty(updateStatus), "", "  " & updateStatus)
        Dim checkRow As FlowLayoutPanel = Ui.MakeFlow(_btnCheckUpdate, _lblUpdateStatus)
        checkRow.Margin = New Padding(14, 0, 0, 8)
        root.Controls.Add(checkRow)

        ' -------------------------------------------------------- buttons
        Dim bottom As FlowLayoutPanel = Ui.MakeFlow(_btnSave, _btnCancel)
        bottom.Anchor = AnchorStyles.Right
        bottom.Margin = New Padding(0, 6, 0, 0)
        root.Controls.Add(bottom)

        Controls.Add(root)
        AcceptButton = _btnSave
        CancelButton = _btnCancel

        AddHandler _optIp.CheckedChanged, Sub() UpdateEnabled()
        AddHandler _optPrinter.CheckedChanged, Sub() UpdateEnabled()
        AddHandler _cboTargetPrinter.SelectedIndexChanged, AddressOf OnTargetPrinterChanged
        AddHandler _btnTest.Click, AddressOf OnTestClick
        AddHandler _btnCreate.Click, AddressOf OnCreateClick
        AddHandler _btnCopy.Click, AddressOf OnCopyClick
        AddHandler _btnInstall.Click, AddressOf OnInstallClick
        AddHandler _btnUninstall.Click, AddressOf OnUninstallClick
        AddHandler _btnDesktopIcon.Click, AddressOf OnDesktopIconClick
        AddHandler _btnOpenFolder.Click, AddressOf OnOpenFolderClick
        AddHandler _btnCheckUpdate.Click, AddressOf OnCheckUpdateClick
        AddHandler _btnSave.Click, AddressOf OnSaveClick
        UpdateEnabled()

        ResumeLayout(False)
        PerformLayout()
    End Sub

    ''' <summary>On a short screen the window gets a scroll bar instead of running off the bottom.</summary>
    Protected Overrides Sub OnLoad(e As EventArgs)
        MyBase.OnLoad(e)
        Try
            Dim area As Rectangle = Screen.FromControl(Me).WorkingArea
            If Height > area.Height Then
                Dim wanted As Size = Size
                AutoSize = False
                AutoScroll = True
                Size = New Size(wanted.Width + SystemInformation.VerticalScrollBarWidth, area.Height)
                Location = New Point(Math.Max(area.Left, Left), area.Top)
            End If
        Catch
        End Try
    End Sub

    Private Shared Sub ConfigurePort(n As NumericUpDown, value As Integer)
        n.Minimum = 1
        n.Maximum = 65535
        n.Width = 70
        n.Value = Math.Max(1, Math.Min(65535, value))
    End Sub

    Private Shared Sub ConfigurePrice(n As NumericUpDown, value As Decimal)
        ' Whole cents, from 0.01 to 1.00 per page.
        n.DecimalPlaces = 2
        n.Increment = 0.01D
        n.Minimum = Pricing.MinPrice
        n.Maximum = Pricing.MaxPrice
        n.Width = 80
        n.Value = Math.Round(Pricing.ClampPrice(value), 2, MidpointRounding.AwayFromZero)
    End Sub

    ''' <summary>Lists installed printers, leaving out the Billing Printer itself, and selects the given one.</summary>
    Private Shared Sub FillPrinters(combo As ComboBox, printers As List(Of String), billingName As String, selected As String)
        For Each p In printers
            If Not String.Equals(p, billingName, StringComparison.OrdinalIgnoreCase) Then combo.Items.Add(p)
        Next
        If Not String.IsNullOrWhiteSpace(selected) Then
            Dim index As Integer = combo.FindStringExact(selected)
            If index < 0 Then index = combo.Items.Add(selected)
            combo.SelectedIndex = index
        End If
    End Sub

    Private Sub UpdateEnabled()
        _txtHost.Enabled = _optIp.Checked
        _numTargetPort.Enabled = _optIp.Checked
        _btnTest.Enabled = _optIp.Checked
        _cboTargetPrinter.Enabled = _optPrinter.Checked
    End Sub

    Private Sub OnTargetPrinterChanged(sender As Object, e As EventArgs)
        ' The Billing Printer normally copies the driver of the printer it releases to.
        If _cboDriverSource.SelectedIndex < 0 AndAlso _cboTargetPrinter.SelectedItem IsNot Nothing Then
            _cboDriverSource.SelectedIndex = _cboDriverSource.FindStringExact(CStr(_cboTargetPrinter.SelectedItem))
        End If
    End Sub

    Private Sub OnTestClick(sender As Object, e As EventArgs)
        Dim host As String = _txtHost.Text.Trim()
        Dim port As Integer = CInt(_numTargetPort.Value)
        If host.Length = 0 Then
            Ui.Warn(Me, "Enter the printer's IP address first.")
            Return
        End If
        If IsThisProgram(host, port) Then
            Ui.Warn(Me, "That address is PrintBill itself. Enter the real printer's IP address.")
            Return
        End If
        Cursor = Cursors.WaitCursor
        Try
            Using client As New TcpClient()
                Dim ar As IAsyncResult = client.BeginConnect(host, port, Nothing, Nothing)
                If Not ar.AsyncWaitHandle.WaitOne(5000) Then
                    Cursor = Cursors.Default
                    Ui.Warn(Me, "No answer from " & host & " on port " & port.ToString() & " within 5 seconds." & Environment.NewLine & Environment.NewLine &
                            "Check the address, that the printer is on, and that it accepts direct (port 9100 / RAW) printing.")
                    Return
                End If
                client.EndConnect(ar)
            End Using
            Cursor = Cursors.Default
            Ui.Info(Me, "The printer at " & host & " answered on port " & port.ToString() & ".")
        Catch ex As Exception
            Cursor = Cursors.Default
            Ui.Warn(Me, "Could not connect to " & host & " on port " & port.ToString() & "." & Environment.NewLine & Environment.NewLine & ex.Message)
        End Try
    End Sub

    Private Function IsThisProgram(host As String, port As Integer) As Boolean
        Dim local As Boolean = host = "127.0.0.1" OrElse host = "::1" OrElse
            String.Equals(host, "localhost", StringComparison.OrdinalIgnoreCase) OrElse
            String.Equals(host, Environment.MachineName, StringComparison.OrdinalIgnoreCase)
        Return local AndAlso port = CInt(_numListenPort.Value)
    End Function

    ''' <summary>Looks up the driver of the printer picked under "Use the same driver as".</summary>
    Private Function ChosenDriver(warn As Boolean) As String
        If _cboDriverSource.SelectedItem Is Nothing Then
            If warn Then Ui.Warn(Me, "Under ""Use the same driver as"", choose the real printer as it is installed on this PC.")
            Return Nothing
        End If
        Dim details As Spooler.PrinterDetails = Spooler.GetDetails(CStr(_cboDriverSource.SelectedItem))
        If details Is Nothing OrElse String.IsNullOrWhiteSpace(details.Driver) Then
            If warn Then Ui.Warn(Me, "Windows did not report a driver for """ & CStr(_cboDriverSource.SelectedItem) & """.")
            Return Nothing
        End If
        Return details.Driver
    End Function

    Private Sub OnCreateClick(sender As Object, e As EventArgs)
        Dim name As String = _txtQueue.Text.Trim()
        If name.Length = 0 Then
            Ui.Warn(Me, "Enter a name for the Billing Printer.")
            Return
        End If
        Dim driver As String = ChosenDriver(True)
        If driver Is Nothing Then Return
        Dim port As Integer = CInt(_numListenPort.Value)
        If Not Ui.Confirm(Me, "Create the printer """ & name & """?" & Environment.NewLine & Environment.NewLine &
                          "Driver: " & driver & Environment.NewLine &
                          "Sends to: PrintBill on this PC, port " & port.ToString() & Environment.NewLine & Environment.NewLine &
                          "Windows will ask for an administrator.") Then Return
        Dim message As String = Nothing
        Cursor = Cursors.WaitCursor
        Dim ok As Boolean = PrinterSetup.CreateBillingPrinter(name, driver, port, message)
        Cursor = Cursors.Default
        If ok Then
            Ui.Info(Me, message & Environment.NewLine & Environment.NewLine &
                    "Press Save to keep these settings. People should now print to """ & name & """.")
        Else
            Ui.Warn(Me, "The Billing Printer was not created." & Environment.NewLine & Environment.NewLine & message)
        End If
    End Sub

    Private Sub OnCopyClick(sender As Object, e As EventArgs)
        Dim driver As String = ChosenDriver(False)
        If driver Is Nothing Then driver = "<driver name of the real printer>"
        Dim text As String = "# Run in PowerShell as administrator" & Environment.NewLine &
                             PrinterSetup.CommandText(_txtQueue.Text.Trim(), driver, CInt(_numListenPort.Value))
        Try
            Clipboard.SetText(text)
            Ui.Info(Me, "The PowerShell commands that create the Billing Printer were copied. Paste them into PowerShell run as administrator.")
        Catch ex As Exception
            Ui.Warn(Me, "The commands could not be copied: " & ex.Message)
        End Try
    End Sub

    Private Sub OnInstallClick(sender As Object, e As EventArgs)
        Try
            Installer.InstallForUser()
            _chkStartup.Checked = True
            Ui.Info(Me, "PrintBill is installed for this user:" & Environment.NewLine & Installer.InstalledExe & Environment.NewLine & Environment.NewLine &
                    "It has a ""PrintBill Log"" icon on the desktop and in the Start Menu, and will start when you sign in." &
                    If(Installer.IsRunningInstalledCopy, "", Environment.NewLine & "The copy you started is still the one running until then."))
        Catch ex As Exception
            Ui.Warn(Me, "PrintBill could not be installed: " & ex.Message)
        End Try
    End Sub

    Private Sub OnDesktopIconClick(sender As Object, e As EventArgs)
        Try
            Installer.AddDesktopIcon()
            If Installer.HasDesktopIcon Then
                Ui.Info(Me, "A ""PrintBill Log"" icon is on the desktop. It opens the print log and billing totals.")
            Else
                Ui.Warn(Me, "Windows did not create the desktop icon.")
            End If
        Catch ex As Exception
            Ui.Warn(Me, "The desktop icon could not be created: " & ex.Message)
        End Try
    End Sub

    Private Sub OnUninstallClick(sender As Object, e As EventArgs)
        If Not Ui.Confirm(Me, "Remove PrintBill from this user's account and close it?" & Environment.NewLine & Environment.NewLine &
                          "The print log database is kept. The Billing Printer entry is not removed - delete it in Windows ""Printers && scanners"".") Then Return
        If PrinterSetup.IsSetUpForEveryone AndAlso
           Ui.Confirm(Me, "This PC also sets PrintBill up for every other person who signs in." & Environment.NewLine & Environment.NewLine &
                      "Stop that too? It needs an administrator. People who already have PrintBill keep it until they uninstall it themselves." &
                      Environment.NewLine & Environment.NewLine & "Choose No to remove it for yourself only.") Then
            Dim message As String = ""
            If Not PrinterSetup.RemoveForEveryone(message) Then Ui.Warn(Me, message & Environment.NewLine & Environment.NewLine & "PrintBill is still removed for you.")
        End If
        UninstallRequested = True
        DialogResult = DialogResult.Cancel
        Close()
    End Sub

    ''' <summary>
    ''' Asks GitHub now, with what is typed in the boxes, and says what it found.
    ''' When a newer version exists it offers to install it straight away.
    ''' </summary>
    Private Sub OnCheckUpdateClick(sender As Object, e As EventArgs)
        If _checkingUpdate Then Return
        Dim repo As String = _txtUpdateRepo.Text.Trim()
        Dim token As String = _txtUpdateToken.Text.Trim()
        Dim sameSource As Boolean = String.Equals(repo, _original.UpdateRepo, StringComparison.OrdinalIgnoreCase) AndAlso token = Updater.Unprotect(_original.UpdateToken)
        _checkingUpdate = True
        _btnCheckUpdate.Enabled = False
        _lblUpdateStatus.ForeColor = SystemColors.ControlText
        _lblUpdateStatus.Text = "Checking…"
        Dim worker As New Threading.Thread(
            Sub()
                Dim found As UpdateCheckResult
                Try
                    found = Updater.Check(repo, token)
                Catch ex As Exception
                    found = New UpdateCheckResult() With {.State = UpdateState.Failed, .Message = "The check could not be completed: " & ex.Message}
                End Try
                Try
                    BeginInvoke(New Action(Sub() ShowUpdateResult(found, sameSource)))
                Catch
                    ' The window was closed while GitHub was being asked.
                End Try
            End Sub)
        worker.IsBackground = True
        worker.Start()
    End Sub

    Private Sub ShowUpdateResult(found As UpdateCheckResult, sameSource As Boolean)
        _checkingUpdate = False
        _btnCheckUpdate.Enabled = True
        _lblUpdateStatus.ForeColor = If(found.State = UpdateState.Failed, Color.Firebrick, SystemColors.ControlText)
        _lblUpdateStatus.Text = found.Message
        If found.State <> UpdateState.Available Then Return

        If Not Installer.IsRunningInstalledCopy Then
            _lblUpdateStatus.Text &= " Updates go into the installed copy: press Install for this user, then start PrintBill from its icon."
        ElseIf Not sameSource Then
            _lblUpdateStatus.Text &= " Press Save first, then check again to install it."
        ElseIf Ui.Confirm(Me, found.Message & Environment.NewLine & Environment.NewLine &
                              "Install it now? PrintBill restarts in a few seconds. Anything changed on this page and not saved yet is lost.") Then
            UpdateNowRequested = True
            DialogResult = DialogResult.Cancel
            Close()
        End If
    End Sub

    Private Sub OnOpenFolderClick(sender As Object, e As EventArgs)
        Try
            Process.Start(AppPaths.DataDir)
        Catch ex As Exception
            Ui.Warn(Me, "The folder could not be opened: " & ex.Message)
        End Try
    End Sub

    Private Sub OnSaveClick(sender As Object, e As EventArgs)
        Dim s As New AppSettings() With {
            .BillingQueueName = _txtQueue.Text.Trim(),
            .ListenPort = CInt(_numListenPort.Value),
            .TargetMode = If(_optPrinter.Checked, AppSettings.ModePrinter, AppSettings.ModeIp),
            .TargetHost = _txtHost.Text.Trim(),
            .TargetPort = CInt(_numTargetPort.Value),
            .TargetPrinter = If(_cboTargetPrinter.SelectedItem Is Nothing, "", CStr(_cboTargetPrinter.SelectedItem)),
            .PriceBw = Pricing.ClampPrice(_numBw.Value),
            .PriceColor = Pricing.ClampPrice(_numColor.Value),
            .KeepSample = _chkSample.Checked,
            .StuckClearMinutes = CInt(_numStuck.Value),
            .UpdateAuto = _chkUpdateAuto.Checked,
            .UpdateRepo = _txtUpdateRepo.Text.Trim(),
            .UpdateToken = _original.UpdateToken}

        If s.UpdateRepo.Length = 0 Then s.UpdateRepo = UpdateCheck.DefaultRepo
        If Not UpdateCheck.IsValidRepo(s.UpdateRepo) Then
            Ui.Warn(Me, "Write the GitHub repository as owner/name, for example " & UpdateCheck.DefaultRepo & ".")
            _txtUpdateRepo.Focus()
            Return
        End If
        Try
            ' Only re-encrypt when the token was changed, so an unreadable saved one is not wiped by accident.
            If _txtUpdateToken.Text.Trim() <> Updater.Unprotect(_original.UpdateToken) Then s.UpdateToken = Updater.Protect(_txtUpdateToken.Text)
        Catch ex As Exception
            Ui.Warn(Me, "The access token could not be stored: " & ex.Message)
            Return
        End Try

        If s.BillingQueueName.Length = 0 Then
            Ui.Warn(Me, "Enter a name for the Billing Printer.")
            _txtQueue.Focus()
            Return
        End If
        If s.TargetMode = AppSettings.ModeIp Then
            If s.TargetHost.Length = 0 Then
                Ui.Warn(Me, "Enter the real printer's IP address, or choose an installed Windows printer.")
                _txtHost.Focus()
                Return
            End If
            If IsThisProgram(s.TargetHost, s.TargetPort) Then
                Ui.Warn(Me, "That address is PrintBill itself, so jobs would go round in a circle. Enter the real printer's IP address.")
                _txtHost.Focus()
                Return
            End If
        Else
            If s.TargetPrinter.Length = 0 Then
                Ui.Warn(Me, "Choose the installed Windows printer to release jobs to, or enter an IP address.")
                _cboTargetPrinter.Focus()
                Return
            End If
            If String.Equals(s.TargetPrinter, s.BillingQueueName, StringComparison.OrdinalIgnoreCase) Then
                Ui.Warn(Me, "Jobs cannot be released to the Billing Printer itself - they would go round in a circle. Choose the real printer.")
                _cboTargetPrinter.Focus()
                Return
            End If
        End If

        Try
            If _chkStartup.Checked <> Installer.GetStartWithWindows() Then Installer.SetStartWithWindows(_chkStartup.Checked)
        Catch ex As Exception
            Ui.Warn(Me, "The start-with-Windows setting could not be changed: " & ex.Message)
        End Try

        Result = s
        DialogResult = DialogResult.OK
        Close()
    End Sub
End Class
