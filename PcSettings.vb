Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Text

''' <summary>
''' The choices that belong to the PC, not to one person: which printer client jobs print on, the Billing
''' Printer's name and port, and the prices. They are kept in one small text file that every Windows user of
''' the PC can read, so that whoever signs in gets a PrintBill that already knows them.
''' A person's own copy keeps the same values in its database; whichever was saved last is the one used.
''' Where updates come from is deliberately not shared: one person must not be able to choose the program
''' that runs for another.
''' </summary>
Public Module PcSettings

    Private Const KeySavedAt As String = "saved_at"

    ''' <summary>The file's text for these settings. savedAtUtc says when they were chosen.</summary>
    Public Function Format(s As AppSettings, savedAtUtc As DateTime) As String
        Dim sb As New StringBuilder()
        sb.AppendLine("# PrintBill settings for this PC, shared by everyone who signs in. Change them in PrintBill > Settings.")
        sb.AppendLine(KeySavedAt & "=" & savedAtUtc.Ticks.ToString(CultureInfo.InvariantCulture))
        sb.AppendLine("billing_queue=" & OneLine(s.BillingQueueName))
        sb.AppendLine("listen_port=" & s.ListenPort.ToString(CultureInfo.InvariantCulture))
        sb.AppendLine("target_mode=" & If(s.TargetMode = AppSettings.ModePrinter, AppSettings.ModePrinter, AppSettings.ModeIp))
        sb.AppendLine("target_host=" & OneLine(s.TargetHost))
        sb.AppendLine("target_port=" & s.TargetPort.ToString(CultureInfo.InvariantCulture))
        sb.AppendLine("target_printer=" & OneLine(s.TargetPrinter))
        sb.AppendLine("price_bw=" & Pricing.ClampPrice(s.PriceBw).ToString(CultureInfo.InvariantCulture))
        sb.AppendLine("price_color=" & Pricing.ClampPrice(s.PriceColor).ToString(CultureInfo.InvariantCulture))
        sb.AppendLine("stuck_clear_minutes=" & Math.Max(0, Math.Min(AppSettings.MaxStuckClearMinutes, s.StuckClearMinutes)).ToString(CultureInfo.InvariantCulture))

        Return sb.ToString()
    End Function

    ''' <summary>When the settings in this text were chosen; DateTime.MinValue when it does not say.</summary>
    Public Function SavedAt(text As String) As DateTime
        Dim raw As String = Nothing
        Dim ticks As Long
        If Read(text).TryGetValue(KeySavedAt, raw) AndAlso Long.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, ticks) AndAlso
           ticks > 0 AndAlso ticks <= DateTime.MaxValue.Ticks Then
            Return New DateTime(ticks, DateTimeKind.Utc)
        End If
        Return DateTime.MinValue
    End Function

    ''' <summary>
    ''' Copies the PC's choices onto a person's settings. Returns False, changing nothing, when the text
    ''' does not name a printer to release to (an empty or damaged file must never wipe a working setup).
    ''' </summary>
    Public Function Apply(text As String, s As AppSettings) As Boolean
        Dim map As Dictionary(Of String, String) = Read(text)
        Dim mode As String = If(Value(map, "target_mode") = AppSettings.ModePrinter, AppSettings.ModePrinter, AppSettings.ModeIp)
        Dim host As String = Value(map, "target_host").Trim()
        Dim printer As String = Value(map, "target_printer").Trim()
        If mode = AppSettings.ModePrinter AndAlso printer.Length = 0 Then Return False
        If mode = AppSettings.ModeIp AndAlso host.Length = 0 Then Return False

        s.TargetMode = mode
        s.TargetHost = host
        s.TargetPrinter = printer
        s.TargetPort = PortOr(map, "target_port", s.TargetPort)
        s.ListenPort = PortOr(map, "listen_port", s.ListenPort)
        Dim queue As String = Value(map, "billing_queue").Trim()
        If queue.Length > 0 Then s.BillingQueueName = queue
        s.PriceBw = PriceOr(map, "price_bw", s.PriceBw)
        s.PriceColor = PriceOr(map, "price_color", s.PriceColor)
        Dim minutes As Integer
        If Integer.TryParse(Value(map, "stuck_clear_minutes"), NumberStyles.Integer, CultureInfo.InvariantCulture, minutes) AndAlso
           minutes >= 0 AndAlso minutes <= AppSettings.MaxStuckClearMinutes Then
            s.StuckClearMinutes = minutes
        End If

        Dim stamp As DateTime = SavedAt(text)
        If stamp > s.SavedAtUtc Then s.SavedAtUtc = stamp
        Return True
    End Function

    ''' <summary>
    ''' Whether the PC's settings should be used in place of this person's own: always when the person has not
    ''' chosen a printer yet, otherwise when the PC's were saved at the same time or later.
    ''' </summary>
    Public Function PcWins(pcText As String, own As AppSettings) As Boolean
        If String.IsNullOrWhiteSpace(pcText) Then Return False
        If Not Apply(pcText, New AppSettings()) Then Return False
        If Not own.IsConfigured Then Return True
        Return SavedAt(pcText) >= own.SavedAtUtc
    End Function

    Private Function Read(text As String) As Dictionary(Of String, String)
        Dim map As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
        If text Is Nothing Then Return map
        For Each rawLine In text.Split({ControlChars.Lf})
            Dim line As String = rawLine.TrimEnd(ControlChars.Cr)
            If line.StartsWith("#", StringComparison.Ordinal) Then Continue For
            Dim eq As Integer = line.IndexOf("="c)
            If eq <= 0 Then Continue For
            map(line.Substring(0, eq).Trim()) = line.Substring(eq + 1)
        Next
        Return map
    End Function

    Private Function Value(map As Dictionary(Of String, String), key As String) As String
        Dim v As String = Nothing
        If map.TryGetValue(key, v) AndAlso v IsNot Nothing Then Return v
        Return ""
    End Function

    Private Function PortOr(map As Dictionary(Of String, String), key As String, fallback As Integer) As Integer
        Dim n As Integer
        If Integer.TryParse(Value(map, key), NumberStyles.Integer, CultureInfo.InvariantCulture, n) AndAlso n >= 1 AndAlso n <= 65535 Then Return n
        Return fallback
    End Function

    Private Function PriceOr(map As Dictionary(Of String, String), key As String, fallback As Decimal) As Decimal
        Dim n As Decimal
        If Decimal.TryParse(Value(map, key), NumberStyles.Number, CultureInfo.InvariantCulture, n) Then Return Pricing.ClampPrice(n)
        Return fallback
    End Function

    Private Function OneLine(text As String) As String
        Return If(text, "").Replace(ControlChars.Cr, " "c).Replace(ControlChars.Lf, " "c)
    End Function
End Module

''' <summary>Loads and saves settings: a person's own copy in their database, and the PC's shared file beside it.</summary>
Public NotInheritable Class SettingsIo

    Private Sub New()
    End Sub

    Private Shared _pcPath As String

    ''' <summary>The PC's shared settings file (C:\ProgramData\PrintBill\pc-settings.txt). Settable for tests.</summary>
    Public Shared Property PcSettingsPath As String
        Get
            If _pcPath Is Nothing Then
                _pcPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), "PrintBill", "pc-settings.txt")
            End If
            Return _pcPath
        End Get
        Set(value As String)
            _pcPath = value
        End Set
    End Property

    ''' <summary>The folder every user of the PC can read (and, once an administrator has set the PC up, write).</summary>
    Public Shared ReadOnly Property PcDataDir As String
        Get
            Return Path.GetDirectoryName(PcSettingsPath)
        End Get
    End Property

    ''' <summary>The shared file's text, or "" when there is none or it cannot be read.</summary>
    Public Shared Function ReadPcText() As String
        Try
            If File.Exists(PcSettingsPath) Then Return File.ReadAllText(PcSettingsPath, Encoding.UTF8)
        Catch
            ' Unreadable is the same as absent: the person's own settings are used.
        End Try
        Return ""
    End Function

    ''' <summary>This person's settings, with the PC's shared choices laid over them when those are the newer ones.</summary>
    Public Shared Function Load(store As Store) As AppSettings
        Dim s As AppSettings = store.LoadSettings()
        Dim pcText As String = ReadPcText()
        If PcSettings.PcWins(pcText, s) Then PcSettings.Apply(pcText, s)
        Return s
    End Function

    ''' <summary>
    ''' Saves the settings for this person and, when a printer has been chosen, for the PC.
    ''' Returns False when the PC's file could not be written (it then stays as it was; this person's copy is saved regardless).
    ''' </summary>
    Public Shared Function Save(store As Store, s As AppSettings) As Boolean
        s.SavedAtUtc = DateTime.UtcNow
        store.SaveSettings(s)
        Return WritePc(s)
    End Function

    ''' <summary>
    ''' Makes sure the PC has a shared file when this person has a working setup and the PC has none yet
    ''' (a PC set up before shared settings existed). Never replaces a file that is already there.
    ''' </summary>
    Public Shared Sub SharePcSettingsIfMissing(s As AppSettings)
        If Not s.IsConfigured Then Return
        Try
            If File.Exists(PcSettingsPath) Then Return
        Catch
            Return
        End Try
        WritePc(s)
    End Sub

    Private Shared Function WritePc(s As AppSettings) As Boolean
        If Not s.IsConfigured Then Return True
        Try
            Directory.CreateDirectory(PcDataDir)
            Dim temp As String = PcSettingsPath & "." & Guid.NewGuid().ToString("N").Substring(0, 8) & ".tmp"
            File.WriteAllText(temp, PcSettings.Format(s, If(s.SavedAtUtc = DateTime.MinValue, DateTime.UtcNow, s.SavedAtUtc)), New UTF8Encoding(False))
            Try
                If File.Exists(PcSettingsPath) Then File.Delete(PcSettingsPath)
                File.Move(temp, PcSettingsPath)
            Catch
                Try
                    File.Delete(temp)
                Catch
                End Try
                Throw
            End Try
            Return True
        Catch
            ' Belongs to another Windows user and the PC has not been opened up for everyone yet.
            Return False
        End Try
    End Function
End Class
