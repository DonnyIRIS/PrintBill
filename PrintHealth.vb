Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Text

''' <summary>One job in a Windows print queue.</summary>
Public Class QueueJob
    Public Property JobId As Integer
    Public Property Document As String = ""
    Public Property Owner As String = ""
    ''' <summary>Windows' JOB_STATUS_* flags.</summary>
    Public Property Status As Integer
    ''' <summary>Status text supplied by the printer's own software, when it gives one.</summary>
    Public Property StatusText As String = ""
    Public Property Submitted As DateTime
    Public Property Pages As Integer
    Public Property Bytes As Long
End Class

''' <summary>A Windows printer and the jobs waiting in it.</summary>
Public Class QueueState
    Public Property Name As String = ""
    ''' <summary>False when Windows has no printer of this name (or would not open it).</summary>
    Public Property Exists As Boolean
    ''' <summary>Windows' PRINTER_STATUS_* flags.</summary>
    Public Property Status As Integer
    ''' <summary>True when "Use Printer Offline" is ticked for it.</summary>
    Public Property WorkOffline As Boolean
    Public Property Driver As String = ""
    Public Property Port As String = ""
    Public Property SpoolsWholeJobFirst As Boolean
    Public Property Jobs As New List(Of QueueJob)()
End Class

''' <summary>What a network port in Windows points at.</summary>
Public Class PortTarget
    ''' <summary>False when the port is not a "Standard TCP/IP" port (USB, WSD, a maker's own port type).</summary>
    Public Property IsTcpIp As Boolean
    Public Property Host As String = ""
    Public Property Number As Integer
    Public Property IsRaw As Boolean = True
    ''' <summary>Whether Windows asks the device for its status over SNMP; Nothing when unknown.</summary>
    Public Property SnmpEnabled As Boolean?
End Class

''' <summary>What the printer itself said when asked over the network.</summary>
Public Class PrinterAnswer
    Public Property Host As String = ""
    Public Property Port As Integer
    ''' <summary>True when the printing port accepted a connection.</summary>
    Public Property Reachable As Boolean
    ''' <summary>Why it could not be reached, in plain words.</summary>
    Public Property ConnectProblem As String = ""
    ''' <summary>True when something at the address is switched on but turned the connection away.</summary>
    Public Property Refused As Boolean
    Public Property ConnectMs As Integer
    ''' <summary>True when the printer answered the status question (SNMP).</summary>
    Public Property Answered As Boolean
    ''' <summary>What the printer calls itself.</summary>
    Public Property Description As String = ""
    ''' <summary>What its front panel shows, when it tells.</summary>
    Public Property Display As String = ""
    ''' <summary>3 idle, 4 printing, 5 warming up; 0 when it did not say.</summary>
    Public Property PrinterState As Integer
    ''' <summary>2 running, 3 warning, 5 down; 0 when it did not say.</summary>
    Public Property DeviceState As Integer
    ''' <summary>Things that stop it printing (out of paper, jam, door open…).</summary>
    Public Property Problems As New List(Of String)()
    ''' <summary>Things worth knowing that do not stop it (toner low…).</summary>
    Public Property Warnings As New List(Of String)()
End Class

Public Enum HealthLevel
    Ok = 0
    Info = 1
    Warning = 2
    Problem = 3
End Enum

''' <summary>One line of the printing check: what was looked at, what was found and what to do about it.</summary>
Public Class HealthFinding
    Public Property Level As HealthLevel
    Public Property Title As String = ""
    Public Property Detail As String = ""
    Public Property Fix As String = ""
End Class

''' <summary>A job that has been in trouble for a while.</summary>
Public Class StuckJob
    Public Property Queue As String = ""
    Public Property Job As QueueJob
    Public Property Since As DateTime
    Public Property Reasons As New List(Of String)()
    ''' <summary>True the first time this job is reported as stuck.</summary>
    Public Property IsNew As Boolean
End Class

''' <summary>Who is holding the port PrintBill wants to listen on (found by PortOwner on Windows).</summary>
Public Class PortHolderInfo
    Public Property ProcessId As Integer
    ''' <summary>The program's name; "" when that process is no longer running.</summary>
    Public Property ProcessName As String = ""
    Public Property SessionId As Integer = -1
    ''' <summary>Who it runs as; "" when Windows would not say.</summary>
    Public Property UserName As String = ""
    ''' <summary>True when it belongs to the person asking.</summary>
    Public Property SamePerson As Boolean
End Class

''' <summary>Everything the printing check looked at. Gathered on Windows; judged by PrintHealth.Evaluate.</summary>
Public Class HealthFacts
    Public Property Version As String = ""
    Public Property UserName As String = ""
    Public Property Computer As String = ""
    Public Property CheckedAt As DateTime
    Public Property ListenerRunning As Boolean
    Public Property ListenerProblem As String = ""
    ''' <summary>Who holds the port when PrintBill cannot have it; Nothing when not known.</summary>
    Public Property PortHolder As PortHolderInfo
    Public Property ListenPort As Integer
    Public Property Configured As Boolean
    Public Property TargetIsWindowsPrinter As Boolean
    Public Property TargetDescription As String = ""
    Public Property BillingName As String = ""
    Public Property Billing As QueueState
    Public Property BillingPort As PortTarget
    Public Property ForEveryone As Boolean
    ''' <summary>The real printer's Windows entry (only when jobs are released through it).</summary>
    Public Property Target As QueueState
    ''' <summary>What the real printer answered over the network; Nothing when its address is not known.</summary>
    Public Property Printer As PrinterAnswer
    Public Property LastJobReceived As DateTime?
    Public Property LastReceiveProblem As String = ""
    ''' <summary>Seconds a job must be in trouble before it counts as stuck.</summary>
    Public Property StuckAfterSeconds As Integer = 60
End Class

''' <summary>
''' Judging the state of printing: which jobs are stuck, why, and what the printer said.
''' Nothing here touches Windows or the network, so all of it is covered by the automated tests.
''' </summary>
Public Module PrintHealth

    ' Windows JOB_STATUS_* flags.
    Public Const JobPaused As Integer = &H1
    Public Const JobError As Integer = &H2
    Public Const JobDeleting As Integer = &H4
    Public Const JobSpooling As Integer = &H8
    Public Const JobPrinting As Integer = &H10
    Public Const JobOffline As Integer = &H20
    Public Const JobPaperOut As Integer = &H40
    Public Const JobPrinted As Integer = &H80
    Public Const JobDeleted As Integer = &H100
    Public Const JobBlocked As Integer = &H200
    Public Const JobUserIntervention As Integer = &H400
    Public Const JobRestart As Integer = &H800
    Public Const JobComplete As Integer = &H1000
    Public Const JobRetained As Integer = &H2000

    ' Windows PRINTER_STATUS_* flags.
    Public Const PrinterPaused As Integer = &H1
    Public Const PrinterError As Integer = &H2
    Public Const PrinterPaperJam As Integer = &H8
    Public Const PrinterPaperOut As Integer = &H10
    Public Const PrinterManualFeed As Integer = &H20
    Public Const PrinterPaperProblem As Integer = &H40
    Public Const PrinterOffline As Integer = &H80
    Public Const PrinterOutputBinFull As Integer = &H800
    Public Const PrinterNotAvailable As Integer = &H1000
    Public Const PrinterTonerLow As Integer = &H20000
    Public Const PrinterNoToner As Integer = &H40000
    Public Const PrinterPagePunt As Integer = &H80000
    Public Const PrinterUserIntervention As Integer = &H100000
    Public Const PrinterOutOfMemory As Integer = &H200000
    Public Const PrinterDoorOpen As Integer = &H400000
    Public Const PrinterServerUnknown As Integer = &H800000

    ' ------------------------------------------------------- Windows status

    ''' <summary>What stops this printer, in plain words; empty when Windows reports nothing wrong with it.</summary>
    Public Function PrinterTrouble(status As Integer, workOffline As Boolean) As List(Of String)
        Dim r As New List(Of String)()
        If workOffline Then r.Add("it is set to ""Use Printer Offline"" in Windows")
        If (status And PrinterPaused) <> 0 Then r.Add("it is paused in Windows")
        If (status And PrinterOffline) <> 0 Then r.Add("it is offline (switched off, asleep or not connected)")
        If (status And PrinterPaperOut) <> 0 Then r.Add("it is out of paper")
        If (status And PrinterPaperJam) <> 0 Then r.Add("it has a paper jam")
        If (status And PrinterPaperProblem) <> 0 Then r.Add("it has a paper problem")
        If (status And PrinterManualFeed) <> 0 Then r.Add("it is waiting for paper to be fed by hand")
        If (status And PrinterDoorOpen) <> 0 Then r.Add("a door or cover is open")
        If (status And PrinterNoToner) <> 0 Then r.Add("it is out of toner or ink")
        If (status And PrinterOutputBinFull) <> 0 Then r.Add("its output tray is full")
        If (status And PrinterUserIntervention) <> 0 Then r.Add("it needs attention at the printer")
        If (status And PrinterOutOfMemory) <> 0 Then r.Add("it ran out of memory")
        If (status And PrinterPagePunt) <> 0 Then r.Add("it could not print a page")
        If (status And PrinterNotAvailable) <> 0 Then r.Add("it is not available")
        If (status And PrinterServerUnknown) <> 0 Then r.Add("its status is unknown")
        If (status And PrinterError) <> 0 AndAlso r.Count = 0 Then r.Add("it reports an error")
        Return r
    End Function

    ''' <summary>Why this job is not printing, in plain words; empty when nothing is wrong with it.</summary>
    Public Function JobTrouble(job As QueueJob) As List(Of String)
        Dim r As New List(Of String)()
        If job Is Nothing Then Return r
        Dim s As Integer = job.Status
        ' A job that is on its way out is not in trouble, whatever else Windows still says about it.
        If (s And (JobDeleting Or JobDeleted Or JobPrinted Or JobComplete)) <> 0 Then Return r
        If (s And JobPaperOut) <> 0 Then r.Add("the printer is out of paper")
        If (s And JobOffline) <> 0 Then r.Add("the printer is offline")
        If (s And JobUserIntervention) <> 0 Then r.Add("the printer needs attention")
        If (s And JobBlocked) <> 0 Then r.Add("the printer's software blocked it")
        If (s And JobError) <> 0 AndAlso r.Count = 0 Then r.Add("Windows could not deliver it")
        If (s And JobPaused) <> 0 Then r.Add("it is paused")
        Dim text As String = If(job.StatusText, "").Trim()
        If text.Length > 0 AndAlso r.Count > 0 Then r.Add("status text: " & text)
        Return r
    End Function

    ''' <summary>Windows' status of a job in a few words, as its own queue window would show it.</summary>
    Public Function JobStatusWords(job As QueueJob) As String
        Dim words As New List(Of String)()
        Dim s As Integer = job.Status
        If (s And JobSpooling) <> 0 Then words.Add("spooling")
        If (s And JobPrinting) <> 0 Then words.Add("printing")
        If (s And JobError) <> 0 Then words.Add("error")
        If (s And JobOffline) <> 0 Then words.Add("offline")
        If (s And JobPaperOut) <> 0 Then words.Add("out of paper")
        If (s And JobPaused) <> 0 Then words.Add("paused")
        If (s And JobBlocked) <> 0 Then words.Add("blocked")
        If (s And JobUserIntervention) <> 0 Then words.Add("needs attention")
        If (s And JobDeleting) <> 0 Then words.Add("deleting")
        If (s And JobPrinted) <> 0 Then words.Add("printed")
        If (s And JobRestart) <> 0 Then words.Add("restarting")
        If (s And JobRetained) <> 0 Then words.Add("kept")
        If words.Count = 0 Then Return "waiting"
        Return String.Join(", ", words)
    End Function

    ' ---------------------------------------------------------- stuck jobs

    ''' <summary>
    ''' Remembers since when each job has been in trouble, so that a job is only called stuck after it has
    ''' been in trouble without a break for a while. A job that recovers or leaves the queue is forgotten.
    ''' </summary>
    Public Class StuckTracker
        Private ReadOnly _since As New Dictionary(Of String, DateTime)(StringComparer.OrdinalIgnoreCase)
        Private ReadOnly _reported As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)

        ''' <summary>Seconds of uninterrupted trouble before a job counts as stuck.</summary>
        Public Property AfterSeconds As Integer = 60

        ''' <summary>
        ''' Takes a fresh look at one queue. Returns the jobs that have now been in trouble for AfterSeconds or more,
        ''' oldest trouble first. A printer that is itself in trouble (paused, offline…) puts its waiting jobs in trouble too.
        ''' </summary>
        Public Function Observe(queue As QueueState, now As DateTime) As List(Of StuckJob)
            Dim result As New List(Of StuckJob)()
            If queue Is Nothing Then Return result
            Dim prefix As String = queue.Name & "|"
            Dim seen As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            If queue.Exists Then
                Dim printerReasons As List(Of String) = PrinterTrouble(queue.Status, queue.WorkOffline)
                For Each job In queue.Jobs
                    Dim reasons As List(Of String) = JobTrouble(job)
                    If reasons.Count = 0 AndAlso printerReasons.Count > 0 AndAlso
                       (job.Status And (JobDeleting Or JobDeleted Or JobPrinted Or JobComplete Or JobSpooling)) = 0 Then
                        reasons = printerReasons.Select(Function(x) "the printer: " & x).ToList()
                    End If
                    If reasons.Count = 0 Then Continue For
                    Dim key As String = prefix & job.JobId.ToString(CultureInfo.InvariantCulture)
                    seen.Add(key)
                    If Not _since.ContainsKey(key) Then _since(key) = now
                    If (now - _since(key)).TotalSeconds >= AfterSeconds Then
                        result.Add(New StuckJob() With {.Queue = queue.Name, .Job = job, .Since = _since(key), .Reasons = reasons, .IsNew = _reported.Add(key)})
                    End If
                Next
            End If
            For Each key In _since.Keys.Where(Function(k) k.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) AndAlso Not seen.Contains(k)).ToList()
                _since.Remove(key)
                _reported.Remove(key)
            Next
            Return result.OrderBy(Function(x) x.Since).ToList()
        End Function
    End Class

    ' -------------------------------------------- asking the printer (SNMP)

    Public Const OidDescription As String = "1.3.6.1.2.1.1.1.0"
    Public Const OidDeviceStatus As String = "1.3.6.1.2.1.25.3.2.1.5.1"
    Public Const OidPrinterStatus As String = "1.3.6.1.2.1.25.3.5.1.1.1"
    Public Const OidErrorState As String = "1.3.6.1.2.1.25.3.5.1.2.1"
    Public Const OidDisplay As String = "1.3.6.1.2.1.43.16.5.1.2.1.1"

    ''' <summary>One answer from a device to a status question.</summary>
    Public Class SnmpReply
        Public Property RequestId As Integer
        ''' <summary>0 = the device answered the question; anything else = it has no such value.</summary>
        Public Property ErrorStatus As Integer
        Public Property Oid As String = ""
        ''' <summary>True when the value is a number.</summary>
        Public Property IsNumber As Boolean
        Public Property Number As Long
        ''' <summary>The value's bytes when it is text or a set of flags; empty otherwise.</summary>
        Public Property Bytes As Byte() = New Byte() {}
        Public ReadOnly Property Text As String
            Get
                Return Encoding.UTF8.GetString(Bytes).Replace(ControlChars.NullChar, "").Trim()
            End Get
        End Property
        Public ReadOnly Property HasValue As Boolean
            Get
                Return ErrorStatus = 0 AndAlso (IsNumber OrElse Bytes.Length > 0)
            End Get
        End Property
    End Class

    ''' <summary>The bytes of a question ("get") for one value, in the oldest and most widely understood form (SNMP v1).</summary>
    Public Function SnmpGet(community As String, requestId As Integer, oid As String) As Byte()
        Dim varBind As Byte() = Tlv(&H30, Concat(Tlv(&H6, EncodeOid(oid)), Tlv(&H5, New Byte() {})))
        Dim pdu As Byte() = Tlv(&HA0, Concat(Tlv(&H2, EncodeInteger(requestId)), Tlv(&H2, New Byte() {0}), Tlv(&H2, New Byte() {0}), Tlv(&H30, varBind)))
        Return Tlv(&H30, Concat(Tlv(&H2, New Byte() {0}), Tlv(&H4, Encoding.ASCII.GetBytes(If(community, "public"))), pdu))
    End Function

    ''' <summary>
    ''' The bytes of an answer carrying one value (valueTag 2 = number, 4 = text or flags). PrintBill never sends
    ''' answers; this stands in for a printer in the automated checks.
    ''' </summary>
    Public Function SnmpAnswer(requestId As Integer, oid As String, valueTag As Byte, value As Byte()) As Byte()
        Dim varBind As Byte() = Tlv(&H30, Concat(Tlv(&H6, EncodeOid(oid)), Tlv(valueTag, value)))
        Dim pdu As Byte() = Tlv(&HA2, Concat(Tlv(&H2, EncodeInteger(requestId)), Tlv(&H2, New Byte() {0}), Tlv(&H2, New Byte() {0}), Tlv(&H30, varBind)))
        Return Tlv(&H30, Concat(Tlv(&H2, New Byte() {0}), Tlv(&H4, Encoding.ASCII.GetBytes("public")), pdu))
    End Function

    ''' <summary>Reads a device's answer. Returns Nothing when the bytes are not an answer this code understands.</summary>
    Public Function SnmpParse(data As Byte()) As SnmpReply
        Try
            If data Is Nothing OrElse data.Length < 10 Then Return Nothing
            Dim pos As Integer = 0
            Dim message As Byte() = ReadTlv(data, pos, &H30)
            pos = 0
            ReadTlv(message, pos, &H2)
            ReadTlv(message, pos, &H4)
            If pos >= message.Length OrElse message(pos) <> &HA2 Then Return Nothing
            Dim pdu As Byte() = ReadTlv(message, pos, &HA2)
            pos = 0
            Dim reply As New SnmpReply()
            reply.RequestId = CInt(DecodeInteger(ReadTlv(pdu, pos, &H2)))
            reply.ErrorStatus = CInt(DecodeInteger(ReadTlv(pdu, pos, &H2)))
            ReadTlv(pdu, pos, &H2)
            Dim list As Byte() = ReadTlv(pdu, pos, &H30)
            pos = 0
            Dim varBind As Byte() = ReadTlv(list, pos, &H30)
            pos = 0
            reply.Oid = DecodeOid(ReadTlv(varBind, pos, &H6))
            If pos >= varBind.Length Then Return reply
            Dim tag As Byte = varBind(pos)
            Dim value As Byte() = ReadTlv(varBind, pos, tag)
            Select Case tag
                Case &H2, &H41, &H42, &H43, &H47
                    ' Integer, counter, gauge, time ticks.
                    reply.IsNumber = True
                    reply.Number = DecodeInteger(value)
                Case &H4
                    reply.Bytes = value
                Case &H80, &H81, &H82
                    ' "No such value" in the newer form of the protocol.
                    reply.ErrorStatus = 2
            End Select
            Return reply
        Catch
            Return Nothing
        End Try
    End Function

    ''' <summary>
    ''' Sorts what the printer flags about itself into what stops it printing and what is only worth knowing.
    ''' The flags are the standard printer "detected error state": one bit per condition, first bit first.
    ''' </summary>
    Public Sub DescribeErrorState(flags As Byte(), problems As List(Of String), warnings As List(Of String))
        If flags Is Nothing Then Return
        Dim stopping As New Dictionary(Of Integer, String) From {
            {1, "out of paper"}, {3, "out of toner or ink"}, {4, "a door or cover is open"}, {5, "paper jam"},
            {6, "offline"}, {7, "needs service"}, {8, "a paper tray is missing"}, {9, "the output tray is missing"},
            {10, "a toner or ink cartridge is missing"}, {12, "the output tray is full"}}
        Dim noting As New Dictionary(Of Integer, String) From {
            {0, "paper is low"}, {2, "toner or ink is low"}, {11, "the output tray is nearly full"},
            {13, "a paper tray is empty"}, {14, "maintenance is overdue"}}
        For bit As Integer = 0 To Math.Min(flags.Length * 8, 16) - 1
            If (flags(bit \ 8) And (&H80 >> (bit Mod 8))) = 0 Then Continue For
            If stopping.ContainsKey(bit) Then problems.Add(stopping(bit))
            If noting.ContainsKey(bit) Then warnings.Add(noting(bit))
        Next
    End Sub

    ''' <summary>The printer's own state in a word or two; "" when it did not say.</summary>
    Public Function PrinterStateWords(printerState As Integer, deviceState As Integer) As String
        Select Case printerState
            Case 3 : Return If(deviceState = 5, "down", "idle")
            Case 4 : Return "printing"
            Case 5 : Return "warming up"
        End Select
        Select Case deviceState
            Case 2 : Return "running"
            Case 3 : Return "running, with a warning"
            Case 5 : Return "down"
        End Select
        Return ""
    End Function

    Private Function Tlv(tag As Byte, content As Byte()) As Byte()
        Dim header As New List(Of Byte) From {tag}
        If content.Length < 128 Then
            header.Add(CByte(content.Length))
        ElseIf content.Length < 256 Then
            header.Add(&H81)
            header.Add(CByte(content.Length))
        Else
            header.Add(&H82)
            header.Add(CByte(content.Length >> 8))
            header.Add(CByte(content.Length And &HFF))
        End If
        Return Concat(header.ToArray(), content)
    End Function

    ''' <summary>Reads one tagged value at pos and moves pos past it. Throws when the tag is not the one expected.</summary>
    Private Function ReadTlv(data As Byte(), ByRef pos As Integer, expectedTag As Byte) As Byte()
        If data(pos) <> expectedTag Then Throw New FormatException("unexpected tag")
        Dim length As Integer = data(pos + 1)
        pos += 2
        If length > 127 Then
            Dim count As Integer = length And &H7F
            If count < 1 OrElse count > 2 Then Throw New FormatException("unexpected length")
            length = 0
            For i As Integer = 1 To count
                length = (length << 8) Or data(pos)
                pos += 1
            Next
        End If
        If pos + length > data.Length Then Throw New FormatException("cut short")
        Dim value(length - 1) As Byte
        Array.Copy(data, pos, value, 0, length)
        pos += length
        Return value
    End Function

    Private Function Concat(ParamArray parts As Byte()()) As Byte()
        Dim all As New List(Of Byte)()
        For Each part In parts
            all.AddRange(part)
        Next
        Return all.ToArray()
    End Function

    Private Function EncodeInteger(value As Integer) As Byte()
        Dim bytes As New List(Of Byte)()
        Dim v As Integer = value
        Do
            bytes.Insert(0, CByte(v And &HFF))
            v >>= 8
        Loop While v <> 0 AndAlso v <> -1
        ' Keep the sign bit honest.
        If value >= 0 AndAlso (bytes(0) And &H80) <> 0 Then bytes.Insert(0, 0)
        If value < 0 AndAlso (bytes(0) And &H80) = 0 Then bytes.Insert(0, &HFF)
        Return bytes.ToArray()
    End Function

    Private Function DecodeInteger(bytes As Byte()) As Long
        If bytes.Length = 0 Then Return 0
        Dim value As Long = If((bytes(0) And &H80) <> 0, -1L, 0L)
        For Each b In bytes
            value = (value << 8) Or b
        Next
        Return value
    End Function

    Private Function EncodeOid(oid As String) As Byte()
        Dim parts As Integer() = oid.Trim("."c).Split("."c).Select(Function(p) Integer.Parse(p, CultureInfo.InvariantCulture)).ToArray()
        Dim bytes As New List(Of Byte) From {CByte(parts(0) * 40 + parts(1))}
        For i As Integer = 2 To parts.Length - 1
            Dim n As Integer = parts(i)
            Dim chunk As New List(Of Byte) From {CByte(n And &H7F)}
            n >>= 7
            Do While n > 0
                chunk.Insert(0, CByte((n And &H7F) Or &H80))
                n >>= 7
            Loop
            bytes.AddRange(chunk)
        Next
        Return bytes.ToArray()
    End Function

    Private Function DecodeOid(bytes As Byte()) As String
        If bytes.Length = 0 Then Return ""
        Dim sb As New StringBuilder()
        sb.Append((bytes(0) \ 40).ToString(CultureInfo.InvariantCulture)).Append("."c).Append((bytes(0) Mod 40).ToString(CultureInfo.InvariantCulture))
        Dim n As Long = 0
        For i As Integer = 1 To bytes.Length - 1
            n = (n << 7) Or (bytes(i) And &H7F)
            If (bytes(i) And &H80) = 0 Then
                sb.Append("."c).Append(n.ToString(CultureInfo.InvariantCulture))
                n = 0
            End If
        Next
        Return sb.ToString()
    End Function

    ' ------------------------------------------------------------ judging

    ''' <summary>The Billing Printer's jobs that are in trouble right now (however long).</summary>
    Public Function JobsInTrouble(queue As QueueState) As List(Of QueueJob)
        Dim r As New List(Of QueueJob)()
        If queue Is Nothing OrElse Not queue.Exists Then Return r
        Dim printerBad As Boolean = PrinterTrouble(queue.Status, queue.WorkOffline).Count > 0
        For Each job In queue.Jobs
            If JobTrouble(job).Count > 0 Then
                r.Add(job)
            ElseIf printerBad AndAlso (job.Status And (JobDeleting Or JobDeleted Or JobPrinted Or JobComplete Or JobSpooling)) = 0 Then
                r.Add(job)
            End If
        Next
        Return r
    End Function

    ''' <summary>
    ''' Says who has the port PrintBill listens on and what to do about it: two sentences, what is the matter and
    ''' how it clears. Both are "" when it is not known who has the port.
    ''' </summary>
    Public Function DescribePortHolder(port As Integer, holder As PortHolderInfo) As String()
        If holder Is Nothing Then Return {"", ""}
        Dim portText As String = port.ToString(CultureInfo.InvariantCulture)
        Dim processText As String = "process " & holder.ProcessId.ToString(CultureInfo.InvariantCulture)
        If String.IsNullOrEmpty(holder.ProcessName) Then
            Return {"Port " & portText & " on this PC is still held by a program that has ended (" & processText & ").",
                    "Stop PrintBill from its icon near the clock and start it again. If that does not clear it, restart this PC."}
        End If
        Dim isPrintBill As Boolean = holder.ProcessName.StartsWith("PrintBill", StringComparison.OrdinalIgnoreCase)
        If isPrintBill AndAlso Not holder.SamePerson Then
            Dim who As String = If(holder.UserName.Length > 0, holder.UserName, "Another person")
            Dim whose As String = If(holder.UserName.Length > 0, holder.UserName & "'s", "that person's")
            Return {who & " is also signed in to this PC, and " & If(holder.UserName.Length > 0, "their", "that person's") &
                    " PrintBill started first. Documents printed to the Billing Printer are asked about on " & whose & " screen, not here.",
                    "They come to this screen once " & If(holder.UserName.Length > 0, holder.UserName, "the other person") &
                    " signs out of Windows (locking the screen or switching user is not enough), or after this PC is restarted. PrintBill keeps trying by itself."}
        End If
        If isPrintBill Then
            Return {"Another copy of PrintBill (" & processText & ") is holding port " & portText & ".",
                    "Stop PrintBill from its icon near the clock and start it again. If that does not clear it, restart this PC."}
        End If
        Return {"Port " & portText & " on this PC is in use by the program """ & holder.ProcessName & """ (" & processText & ").",
                "PrintBill keeps trying by itself. Close that program, or change the port in Settings and press Create Billing Printer… again."}
    End Function

    ''' <summary>Looks at everything that was gathered and says what is fine, what is wrong and what to do.</summary>
    Public Function Evaluate(f As HealthFacts) As List(Of HealthFinding)
        Dim r As New List(Of HealthFinding)()

        ' 1. PrintBill itself.
        If f.ListenerRunning Then
            Dim received As String = If(f.LastJobReceived.HasValue, "The last job arrived " & Ago(f.LastJobReceived.Value, f.CheckedAt) & ".", "No job has arrived since PrintBill started.")
            r.Add(New HealthFinding() With {.Level = HealthLevel.Ok, .Title = "PrintBill is running and receiving print jobs",
                  .Detail = "Listening on this PC, port " & f.ListenPort.ToString(CultureInfo.InvariantCulture) & ". " & received})
        Else
            ' Who has the port says what to do about it: another person signed in to this PC is not "another program".
            Dim holder As String() = DescribePortHolder(f.ListenPort, f.PortHolder)
            r.Add(New HealthFinding() With {.Level = HealthLevel.Problem, .Title = "PrintBill cannot receive print jobs",
                  .Detail = If(holder(0).Length > 0, holder(0),
                               If(String.IsNullOrWhiteSpace(f.ListenerProblem), "It is not listening on port " & f.ListenPort.ToString(CultureInfo.InvariantCulture) & ".", f.ListenerProblem)),
                  .Fix = If(holder(1).Length > 0, holder(1),
                            "PrintBill keeps trying by itself. If this does not clear, close the other program that uses the port, or change the port in Settings and press Create Billing Printer… again.")})
        End If
        If Not String.IsNullOrWhiteSpace(f.LastReceiveProblem) Then
            r.Add(New HealthFinding() With {.Level = HealthLevel.Warning, .Title = "A job did not arrive in one piece", .Detail = f.LastReceiveProblem,
                  .Fix = "Windows sends such a job again by itself. If the same document keeps failing, print it again."})
        End If

        ' 2. The Billing Printer.
        Dim billingReady As Boolean = False
        If f.Billing Is Nothing OrElse Not f.Billing.Exists Then
            r.Add(New HealthFinding() With {.Level = HealthLevel.Problem, .Title = "This PC has no printer named """ & f.BillingName & """",
                  .Detail = "There is nothing for people to print to.",
                  .Fix = "Open Settings and press Create Billing Printer… (it needs an administrator)."})
        Else
            Dim b As QueueState = f.Billing
            Dim expectedPort As String = PcSetupScript.PortName(f.ListenPort)
            Dim portOk As Boolean = True
            If f.BillingPort Is Nothing OrElse Not f.BillingPort.IsTcpIp Then
                portOk = False
                r.Add(New HealthFinding() With {.Level = HealthLevel.Problem, .Title = """" & b.Name & """ does not send its jobs to PrintBill",
                      .Detail = "It prints to the port """ & b.Port & """, which is not PrintBill's (" & expectedPort & ").",
                      .Fix = "Open Settings and press Create Billing Printer… to point it back at PrintBill."})
            ElseIf Not IsThisPc(f.BillingPort.Host) OrElse f.BillingPort.Number <> f.ListenPort OrElse Not f.BillingPort.IsRaw Then
                portOk = False
                r.Add(New HealthFinding() With {.Level = HealthLevel.Problem, .Title = """" & b.Name & """ does not send its jobs to PrintBill",
                      .Detail = "Its port """ & b.Port & """ points at " & f.BillingPort.Host & ":" & f.BillingPort.Number.ToString(CultureInfo.InvariantCulture) &
                                If(f.BillingPort.IsRaw, "", " (not as plain data)") & ", but PrintBill listens on this PC, port " & f.ListenPort.ToString(CultureInfo.InvariantCulture) & ".",
                      .Fix = "Open Settings and press Create Billing Printer… to point it back at PrintBill."})
            End If
            Dim printerReasons As List(Of String) = PrinterTrouble(b.Status, b.WorkOffline)
            ' "Offline" on this entry only ever means Windows cannot reach PrintBill; that is reported above or below.
            Dim blocking As List(Of String) = printerReasons.Where(Function(x) x.Contains("paused") OrElse x.Contains("Use Printer Offline")).ToList()
            If blocking.Count > 0 Then
                r.Add(New HealthFinding() With {.Level = HealthLevel.Problem, .Title = """" & b.Name & """ is held up in Windows: " & String.Join(", ", blocking),
                      .Detail = "Jobs sent to it wait in its queue and never reach PrintBill.",
                      .Fix = "In Windows, open Printers & scanners > " & b.Name & " > Open print queue, and in the Printer menu clear Pause Printing and Use Printer Offline."})
            End If
            If f.BillingPort IsNot Nothing AndAlso f.BillingPort.SnmpEnabled.HasValue AndAlso f.BillingPort.SnmpEnabled.Value Then
                r.Add(New HealthFinding() With {.Level = HealthLevel.Warning, .Title = "Windows asks """ & b.Name & """ for printer status, which PrintBill cannot answer",
                      .Detail = "This can make it show as offline.",
                      .Fix = "Press Create Billing Printer… in Settings again, or clear SNMP Status Enabled under Printer properties > Ports > Configure Port."})
            End If
            If Not b.SpoolsWholeJobFirst Then
                r.Add(New HealthFinding() With {.Level = HealthLevel.Warning, .Title = """" & b.Name & """ starts sending a job before Windows has finished preparing it",
                      .Detail = "Page counts taken from Windows can come out low.",
                      .Fix = "Press Create Billing Printer… in Settings again."})
            End If

            Dim bad As List(Of QueueJob) = JobsInTrouble(b)
            If bad.Count > 0 Then
                Dim why As String
                If Not f.ListenerRunning Then
                    why = "PrintBill is not receiving, so Windows cannot hand them over."
                ElseIf Not portOk Then
                    why = "The printer entry does not point at PrintBill."
                ElseIf blocking.Count > 0 Then
                    why = "The printer entry is held up in Windows."
                Else
                    why = "Windows reports an error handing them to PrintBill, although PrintBill is listening."
                End If
                r.Add(New HealthFinding() With {.Level = HealthLevel.Problem,
                      .Title = CountOf(bad.Count, "document") & " sent to """ & b.Name & """ " & If(bad.Count = 1, "is", "are") & " stuck in its queue",
                      .Detail = why & Environment.NewLine & JobLines(bad, f.CheckedAt),
                      .Fix = "Windows tries again by itself once the cause is gone. Clear stuck jobs removes them; they then have to be printed again."})
            ElseIf portOk AndAlso blocking.Count = 0 Then
                billingReady = True
                r.Add(New HealthFinding() With {.Level = HealthLevel.Ok, .Title = """" & b.Name & """ is ready",
                      .Detail = "It uses the driver """ & b.Driver & """ and hands its jobs to PrintBill. " &
                                If(b.Jobs.Count = 0, "Nothing is waiting in its queue.", CountOf(b.Jobs.Count, "job") & " in its queue, none in trouble.")})
            End If
        End If

        If Not f.ForEveryone AndAlso f.Billing IsNot Nothing AndAlso f.Billing.Exists Then
            r.Add(New HealthFinding() With {.Level = HealthLevel.Warning, .Title = "PrintBill is set up for " & f.UserName & " only on this PC",
                  .Detail = "Anyone else who signs in can see """ & f.BillingName & """, but their jobs wait in its queue with an error because no PrintBill is running for them.",
                  .Fix = "Open Settings and press Create Billing Printer… once (it needs an administrator). After that everyone who signs in gets PrintBill."})
        End If

        ' 3. The real printer.
        If Not f.Configured Then
            r.Add(New HealthFinding() With {.Level = HealthLevel.Problem, .Title = "PrintBill has not been told which printer to print on",
                  .Detail = "Jobs can be received but not printed.",
                  .Fix = "Open Settings from the PrintBill icon and choose the printer under 1."})
            Return r
        End If

        If f.TargetIsWindowsPrinter Then
            If f.Target Is Nothing OrElse Not f.Target.Exists Then
                r.Add(New HealthFinding() With {.Level = HealthLevel.Problem, .Title = "Windows has no printer named """ & f.TargetDescription & """ for " & f.UserName,
                      .Detail = "That is the printer billed jobs are sent on to.",
                      .Fix = "Add that printer in Windows for this person, or choose another one in PrintBill's Settings."})
            Else
                Dim t As QueueState = f.Target
                Dim reasons As List(Of String) = PrinterTrouble(t.Status, t.WorkOffline)
                Dim bad As List(Of QueueJob) = JobsInTrouble(t)
                If reasons.Count > 0 Then
                    r.Add(New HealthFinding() With {.Level = HealthLevel.Problem, .Title = "Windows reports a problem with """ & t.Name & """: " & String.Join(", ", reasons),
                          .Detail = "Billed jobs are sent on through this printer and will wait until this is put right.",
                          .Fix = "Put it right at the printer. Jobs that are waiting print by themselves afterwards."})
                End If
                If bad.Count > 0 Then
                    r.Add(New HealthFinding() With {.Level = HealthLevel.Problem,
                          .Title = CountOf(bad.Count, "document") & " sent to """ & t.Name & """ " & If(bad.Count = 1, "has", "have") & " not printed",
                          .Detail = JobLines(bad, f.CheckedAt),
                          .Fix = "They print by themselves once the printer is ready. Clear stuck jobs removes them; anything already billed for them should then be taken off the print log."})
                End If
                If reasons.Count = 0 AndAlso bad.Count = 0 Then
                    r.Add(New HealthFinding() With {.Level = HealthLevel.Ok, .Title = "Windows reports no problem with """ & t.Name & """",
                          .Detail = If(t.Jobs.Count = 0, "Nothing is waiting in its queue.", CountOf(t.Jobs.Count, "job") & " in its queue, none in trouble.")})
                End If
            End If
        End If

        Dim a As PrinterAnswer = f.Printer
        If a Is Nothing Then
            If f.TargetIsWindowsPrinter AndAlso f.Target IsNot Nothing AndAlso f.Target.Exists Then
                r.Add(New HealthFinding() With {.Level = HealthLevel.Info, .Title = "The printer itself could not be asked",
                      .Detail = "Windows reaches """ & f.Target.Name & """ through the port """ & f.Target.Port & """, which does not give a network address to ask at. Only what Windows reports is known."})
            End If
            Return r
        End If

        Dim address As String = a.Host & If(a.Port = 9100, "", ":" & a.Port.ToString(CultureInfo.InvariantCulture))
        If a.Reachable Then
            r.Add(New HealthFinding() With {.Level = HealthLevel.Ok, .Title = "The printer at " & address & " is switched on and answers",
                  .Detail = "It accepted a connection in " & a.ConnectMs.ToString(CultureInfo.InvariantCulture) & " ms." &
                            If(a.Description.Length > 0, " It calls itself: " & a.Description & ".", "")})
        Else
            r.Add(New HealthFinding() With {.Level = HealthLevel.Problem, .Title = "The printer at " & address & " does not answer",
                  .Detail = a.ConnectProblem & If(a.Answered, " It did answer the status question, so it is on the network but not accepting print jobs right now.", ""),
                  .Fix = If(a.Answered, "Look at the printer's own screen: it may be busy, in an error state or set not to accept network printing.",
                         If(a.Refused, "Something is switched on at " & a.Host & " but does not take print jobs there. The printer's address may have changed and now belongs to another device, " &
                                       "or network (""raw"", port " & a.Port.ToString(CultureInfo.InvariantCulture) & ") printing is switched off on the printer. Check the address in PrintBill's Settings against the printer's own network page.",
                            "Check that the printer is switched on, awake and connected to the network, and that " & a.Host & " is still its address (it can change after a router restart)."))})
        End If
        If a.Answered Then
            Dim state As String = PrinterStateWords(a.PrinterState, a.DeviceState)
            Dim shows As String = If(a.Display.Length > 0, " Its screen shows: " & a.Display & ".", "")
            If a.Problems.Count > 0 Then
                r.Add(New HealthFinding() With {.Level = HealthLevel.Problem, .Title = "The printer says: " & String.Join(", ", a.Problems),
                      .Detail = "This stops it printing." & shows,
                      .Fix = "Put it right at the printer. Jobs that are waiting print afterwards."})
            ElseIf state = "down" Then
                r.Add(New HealthFinding() With {.Level = HealthLevel.Problem, .Title = "The printer says it is down",
                      .Detail = "It gave no more detail." & shows, .Fix = "Look at the printer's own screen."})
            Else
                r.Add(New HealthFinding() With {.Level = HealthLevel.Ok, .Title = "The printer says it is ready" & If(state.Length > 0, " (" & state & ")", ""),
                      .Detail = "No paper, toner or door problem reported." & shows})
            End If
            If a.Warnings.Count > 0 Then
                r.Add(New HealthFinding() With {.Level = HealthLevel.Warning, .Title = "The printer also notes: " & String.Join(", ", a.Warnings),
                      .Detail = "This does not stop it printing yet."})
            End If
        Else
            r.Add(New HealthFinding() With {.Level = HealthLevel.Info, .Title = "The printer did not answer the status question",
                  .Detail = "PrintBill asked it for its paper, toner and door status (SNMP) and got no reply. Many printers have this switched off, so this alone is not a fault; it only means PrintBill cannot say more than whether the printer is reachable."})
        End If
        Return r
    End Function

    ''' <summary>The one sentence to show first: the most serious thing found.</summary>
    Public Function Headline(findings As IEnumerable(Of HealthFinding)) As String
        Dim list As List(Of HealthFinding) = findings.ToList()
        Dim worst As HealthFinding = list.FirstOrDefault(Function(x) x.Level = HealthLevel.Problem)
        If worst IsNot Nothing Then
            Dim count As Integer = list.Where(Function(x) x.Level = HealthLevel.Problem).Count()
            Return worst.Title & If(count > 1, " (and " & CountOf(count - 1, "more problem") & ")", "")
        End If
        worst = list.FirstOrDefault(Function(x) x.Level = HealthLevel.Warning)
        If worst IsNot Nothing Then Return "Printing works. Worth knowing: " & worst.Title
        Return "No problems found. Printing should work."
    End Function

    ''' <summary>Everything that was found, as plain text to copy into an e-mail.</summary>
    Public Function ReportText(f As HealthFacts, findings As IEnumerable(Of HealthFinding)) As String
        Dim sb As New StringBuilder()
        sb.AppendLine("PrintBill " & f.Version & " printing check, " & f.CheckedAt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture))
        sb.AppendLine("PC " & f.Computer & ", signed in as " & f.UserName)
        sb.AppendLine("Prints on: " & If(f.Configured, f.TargetDescription & If(f.TargetIsWindowsPrinter, " (through its Windows entry)", " (straight to its address)"), "(not chosen)"))
        sb.AppendLine()
        sb.AppendLine(Headline(findings))
        For Each finding In findings
            sb.AppendLine()
            sb.AppendLine("[" & LevelWord(finding.Level) & "] " & finding.Title)
            If finding.Detail.Length > 0 Then
                For Each line In finding.Detail.Split({Environment.NewLine, vbLf}, StringSplitOptions.RemoveEmptyEntries)
                    sb.AppendLine("    " & line)
                Next
            End If
            If finding.Fix.Length > 0 Then sb.AppendLine("    What to do: " & finding.Fix)
        Next
        Return sb.ToString()
    End Function

    Public Function LevelWord(level As HealthLevel) As String
        Select Case level
            Case HealthLevel.Problem : Return "PROBLEM"
            Case HealthLevel.Warning : Return "NOTE"
            Case HealthLevel.Info : Return "INFO"
        End Select
        Return "OK"
    End Function

    ''' <summary>"3 minutes ago", "just now"; for times within the last day or so.</summary>
    Public Function Ago(moment As DateTime, now As DateTime) As String
        Dim seconds As Double = (now - moment).TotalSeconds
        If seconds < 0 Then seconds = 0
        If seconds < 45 Then Return "just now"
        If seconds < 90 Then Return "a minute ago"
        If seconds < 3600 Then Return CInt(Math.Round(seconds / 60)).ToString(CultureInfo.InvariantCulture) & " minutes ago"
        If seconds < 5400 Then Return "an hour ago"
        If seconds < 86400 Then Return CInt(Math.Round(seconds / 3600)).ToString(CultureInfo.InvariantCulture) & " hours ago"
        Return "on " & moment.ToString("MMM d", CultureInfo.InvariantCulture) & " at " & moment.ToString("h:mm tt", CultureInfo.InvariantCulture)
    End Function

    Public Function CountOf(count As Integer, noun As String) As String
        Return count.ToString(CultureInfo.InvariantCulture) & " " & noun & If(count = 1, "", "s")
    End Function

    Private Function JobLines(jobs As List(Of QueueJob), now As DateTime) As String
        Dim lines As New List(Of String)()
        For Each job In jobs.Take(8)
            Dim name As String = If(String.IsNullOrWhiteSpace(job.Document), "(untitled document)", job.Document)
            lines.Add("- " & name & If(String.IsNullOrWhiteSpace(job.Owner), "", ", printed by " & job.Owner) &
                      If(job.Submitted = DateTime.MinValue, "", " " & Ago(job.Submitted, now)) & " - Windows says: " & JobStatusWords(job))
        Next
        If jobs.Count > 8 Then lines.Add("- and " & CountOf(jobs.Count - 8, "more"))
        Return String.Join(Environment.NewLine, lines)
    End Function

    Private Function IsThisPc(host As String) As Boolean
        Dim h As String = If(host, "").Trim()
        Return h = "127.0.0.1" OrElse h.Equals("localhost", StringComparison.OrdinalIgnoreCase) OrElse h = "::1"
    End Function
End Module
