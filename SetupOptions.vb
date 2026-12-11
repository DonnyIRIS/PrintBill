Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Globalization

''' <summary>
''' The choices given to "PrintBill.exe /install", which sets a PC up in one go without showing a window:
'''   /realprinter:Name              the installed printer client jobs print on: PrintBill works out how to reach it
'''                                  and creates the Billing Printer with its driver (the simplest choice)
'''   /printer:192.168.1.50          or: the real printer's IP address (add :port when it is not 9100)
'''   /windowsprinter:Name           or: release through this installed Windows printer instead
'''   /bw:0.10  /color:0.25          price per page, 0.01 to 1.00 (a new PC starts at these two)
'''   /driver:Name                   create the Billing Printer with the same driver as this installed printer
'''   /queue:Billing Printer         name of the Billing Printer entry
'''   /port:9101                     port PrintBill listens on
'''   /token:...                     access token for updates from a private repository
'''   /repo:owner/name               repository the updates come from
'''   /updates:on|off                install new versions automatically
'''   /nostart                       do not start PrintBill afterwards
''' Anything not given keeps the value the PC already has.
''' </summary>
Public Class SetupOptions
    Public Property TargetHost As String
    Public Property TargetPort As Integer?
    Public Property TargetPrinter As String
    ''' <summary>Installed printer to bill for: sets where jobs are released and the Billing Printer's driver in one go.</summary>
    Public Property RealPrinterName As String
    Public Property PriceBw As Decimal?
    Public Property PriceColor As Decimal?
    ''' <summary>Installed printer whose driver the Billing Printer should use. Nothing = do not create it.</summary>
    Public Property DriverFrom As String
    Public Property QueueName As String
    Public Property ListenPort As Integer?
    ''' <summary>Plain access token as typed. Nothing = leave alone, "" = remove.</summary>
    Public Property Token As String
    Public Property Repo As String
    Public Property UpdateAuto As Boolean?
    Public Property NoStart As Boolean
    ''' <summary>/officekey: joins this PC to the office's shared billing.</summary>
    Public Property Office As OfficeKey
    ''' <summary>/clearstuck: minutes after which a stuck job is removed; 0 = never.</summary>
    Public Property StuckClearMinutes As Integer?
    ''' <summary>What is wrong with the command line, in plain words. Empty = fine.</summary>
    Public ReadOnly Property Errors As New List(Of String)()

    ''' <summary>True when the command line asks for the unattended setup.</summary>
    Public Shared Function IsRequested(args As IEnumerable(Of String)) As Boolean
        For Each a In args
            If String.Equals(a, "/install", StringComparison.OrdinalIgnoreCase) Then Return True
        Next
        Return False
    End Function

    ''' <summary>Reads the command line. Never throws; problems are listed in Errors.</summary>
    Public Shared Function Parse(args As IEnumerable(Of String)) As SetupOptions
        Dim o As New SetupOptions()
        For Each raw In args
            Dim arg As String = If(raw, "").Trim()
            If arg.Length = 0 OrElse String.Equals(arg, "/install", StringComparison.OrdinalIgnoreCase) Then Continue For
            If Not arg.StartsWith("/", StringComparison.Ordinal) Then
                o.Errors.Add("Not understood: " & arg & " (options start with /)")
                Continue For
            End If
            Dim split As Integer = arg.IndexOfAny(New Char() {":"c, "="c})
            Dim name As String = If(split < 0, arg.Substring(1), arg.Substring(1, split - 1)).ToLowerInvariant()
            Dim value As String = If(split < 0, "", arg.Substring(split + 1).Trim().Trim(""""c).Trim())

            Select Case name
                Case "nostart"
                    o.NoStart = True
                Case "printer"
                    ReadPrinter(o, value)
                Case "realprinter"
                    If value.Length = 0 Then o.Errors.Add("/realprinter needs the printer's name") Else o.RealPrinterName = value
                Case "windowsprinter"
                    If value.Length = 0 Then o.Errors.Add("/windowsprinter needs the printer's name") Else o.TargetPrinter = value
                Case "bw"
                    o.PriceBw = ReadPrice(o, "/bw", value)
                Case "color", "colour"
                    o.PriceColor = ReadPrice(o, "/color", value)
                Case "driver"
                    If value.Length = 0 Then o.Errors.Add("/driver needs the name of an installed printer") Else o.DriverFrom = value
                Case "queue"
                    If value.Length = 0 Then o.Errors.Add("/queue needs a name") Else o.QueueName = value
                Case "port"
                    o.ListenPort = ReadPort(o, "/port", value)
                Case "clearstuck"
                    Dim minutes As Integer
                    If Integer.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, minutes) AndAlso minutes <= AppSettings.MaxStuckClearMinutes Then
                        o.StuckClearMinutes = minutes
                    Else
                        o.Errors.Add("/clearstuck must be a number of minutes from 0 (never) to " & AppSettings.MaxStuckClearMinutes.ToString(CultureInfo.InvariantCulture))
                    End If
                Case "officekey"
                    o.Office = OfficeKey.Parse(value)
                    If o.Office Is Nothing Then o.Errors.Add("/officekey is not an office key, or part of it is missing (it starts with PBOFFICE1- and is one long line)")
                Case "token"
                    o.Token = value
                Case "repo"
                    If UpdateCheck.IsValidRepo(value) Then o.Repo = value Else o.Errors.Add("/repo must be written as owner/name")
                Case "updates"
                    Select Case value.ToLowerInvariant()
                        Case "on", "yes", "1", "true" : o.UpdateAuto = True
                        Case "off", "no", "0", "false" : o.UpdateAuto = False
                        Case Else : o.Errors.Add("/updates must be on or off")
                    End Select
                Case Else
                    o.Errors.Add("Not understood: /" & name)
            End Select
        Next
        If o.TargetHost IsNot Nothing AndAlso o.TargetPrinter IsNot Nothing Then o.Errors.Add("Give /printer or /windowsprinter, not both")
        If o.RealPrinterName IsNot Nothing AndAlso (o.TargetHost IsNot Nothing OrElse o.TargetPrinter IsNot Nothing OrElse o.DriverFrom IsNot Nothing) Then
            o.Errors.Add("/realprinter does the work of /printer, /windowsprinter and /driver; give it on its own")
        End If
        Return o
    End Function

    Private Shared Sub ReadPrinter(o As SetupOptions, value As String)
        If value.Length = 0 Then
            o.Errors.Add("/printer needs the printer's IP address")
            Return
        End If
        Dim host As String = value
        Dim colon As Integer = value.LastIndexOf(":"c)
        ' One colon = address:port. More than one is an IPv6 address, which is taken whole.
        If colon > 0 AndAlso value.IndexOf(":"c) = colon Then
            host = value.Substring(0, colon).Trim()
            Dim port As Integer? = ReadPort(o, "/printer", value.Substring(colon + 1))
            If Not port.HasValue Then Return
            o.TargetPort = port
        End If
        If host.Length = 0 OrElse host.IndexOfAny(New Char() {" "c, "/"c, "\"c}) >= 0 Then
            o.Errors.Add("/printer is not an address: " & value)
            Return
        End If
        o.TargetHost = host
    End Sub

    Private Shared Function ReadPort(o As SetupOptions, name As String, value As String) As Integer?
        Dim n As Integer
        If Integer.TryParse(value.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, n) AndAlso n >= 1 AndAlso n <= 65535 Then Return n
        o.Errors.Add(name & ": the port must be a number from 1 to 65535")
        Return Nothing
    End Function

    Private Shared Function ReadPrice(o As SetupOptions, name As String, value As String) As Decimal?
        Dim d As Decimal
        ' Written with a point (0.10) whatever the PC's regional settings are, so one command works everywhere.
        If Decimal.TryParse(value.Trim(), NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, d) AndAlso
           d >= Pricing.MinPrice AndAlso d <= Pricing.MaxPrice AndAlso Decimal.Round(d, 2) = d Then Return d
        o.Errors.Add(name & " must be a price per page from " & Pricing.MinPrice.ToString("0.00", CultureInfo.InvariantCulture) & " to " &
                     Pricing.MaxPrice.ToString("0.00", CultureInfo.InvariantCulture) & " in whole cents, written like 0.10")
        Return Nothing
    End Function

    ''' <summary>
    ''' Copies the given choices onto a PC's settings; whatever was not given is left as it is.
    ''' The access token is not handled here because storing it means encrypting it for the Windows user.
    ''' </summary>
    Public Sub ApplyTo(s As AppSettings)
        If TargetHost IsNot Nothing Then
            s.TargetMode = AppSettings.ModeIp
            s.TargetHost = TargetHost
            If TargetPort.HasValue Then s.TargetPort = TargetPort.Value
        End If
        If TargetPrinter IsNot Nothing Then
            s.TargetMode = AppSettings.ModePrinter
            s.TargetPrinter = TargetPrinter
        End If
        If PriceBw.HasValue Then s.PriceBw = PriceBw.Value
        If PriceColor.HasValue Then s.PriceColor = PriceColor.Value
        If QueueName IsNot Nothing Then s.BillingQueueName = QueueName
        If ListenPort.HasValue Then s.ListenPort = ListenPort.Value
        If Repo IsNot Nothing Then s.UpdateRepo = Repo
        If UpdateAuto.HasValue Then s.UpdateAuto = UpdateAuto.Value
        If StuckClearMinutes.HasValue Then s.StuckClearMinutes = StuckClearMinutes.Value
    End Sub
End Class
