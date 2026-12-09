Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic

''' <summary>A printer installed in Windows that jobs could be billed for.</summary>
Public Class RealPrinter
    Public Property Name As String = ""
    Public Property Driver As String = ""
    Public Property Port As String = ""
    ''' <summary>The printer's network address when Windows reaches it through a plain network port; "" otherwise.</summary>
    Public Property Host As String = ""
    Public Property HostPort As Integer = 9100

    Public Overrides Function ToString() As String
        Return Name
    End Function
End Class

''' <summary>
''' The rules behind "which printer do client jobs print on?": which of the printers installed in Windows
''' are worth offering, and how PrintBill should reach the one that is picked.
''' </summary>
Public NotInheritable Class PrinterChoice

    Private Sub New()
    End Sub

    ''' <summary>Words in a printer's name or driver that mark something that is not a paper printer.</summary>
    Private Shared ReadOnly NotPaper As String() = {"pdf", "xps", "onenote", "fax", "snagit", "document converter", "document writer", "send to"}

    ''' <summary>
    ''' False for entries that only look like printers (PDF and XPS writers, OneNote, fax, screen-capture tools)
    ''' and for PrintBill's own Billing Printer. Everything else is offered.
    ''' </summary>
    Public Shared Function LooksReal(name As String, driver As String, port As String, billingQueueName As String) As Boolean
        Dim n As String = If(name, "").Trim()
        Dim d As String = If(driver, "").Trim()
        Dim p As String = If(port, "").Trim()
        If n.Length = 0 Then Return False
        If String.Equals(n, If(billingQueueName, "").Trim(), StringComparison.OrdinalIgnoreCase) Then Return False
        ' Anything already pointed at PrintBill is a Billing Printer under another name.
        If p.StartsWith("PrintBill_", StringComparison.OrdinalIgnoreCase) Then Return False

        ' Ports that go to a file or nowhere.
        For Each dead In New String() {"PORTPROMPT:", "FILE:", "XPSPort:", "SHRFAX:", "FAX:"}
            If String.Equals(p, dead, StringComparison.OrdinalIgnoreCase) Then Return False
        Next
        If p.StartsWith("nul", StringComparison.OrdinalIgnoreCase) Then Return False
        If p.Length > 2 AndAlso p.Substring(1, 2) = ":\" Then Return False

        Dim both As String = (n & " " & d).ToLowerInvariant()
        For Each word In NotPaper
            If both.Contains(word) Then Return False
        Next
        Return True
    End Function

    ''' <summary>
    ''' Points the settings at the chosen printer: straight to its network address when Windows knows one,
    ''' otherwise through its Windows entry (which works for USB, shared and maker-specific connections).
    ''' </summary>
    Public Shared Sub ApplyTo(s As AppSettings, printer As RealPrinter)
        If Not String.IsNullOrWhiteSpace(printer.Host) Then
            s.TargetMode = AppSettings.ModeIp
            s.TargetHost = printer.Host.Trim()
            s.TargetPort = If(printer.HostPort >= 1 AndAlso printer.HostPort <= 65535, printer.HostPort, 9100)
        Else
            s.TargetMode = AppSettings.ModePrinter
            s.TargetPrinter = printer.Name
        End If
    End Sub

    ''' <summary>
    ''' On a PC whose Billing Printer already exists (somebody else set it up), the printer it was made from:
    ''' the one candidate that uses the same driver. "" when none or more than one does.
    ''' </summary>
    Public Shared Function SuggestFor(candidates As IEnumerable(Of RealPrinter), billingDriver As String) As String
        If String.IsNullOrWhiteSpace(billingDriver) OrElse candidates Is Nothing Then Return ""
        Dim found As String = ""
        For Each p In candidates
            If Not String.Equals(If(p.Driver, "").Trim(), billingDriver.Trim(), StringComparison.OrdinalIgnoreCase) Then Continue For
            If found.Length > 0 Then Return ""
            found = p.Name
        Next
        Return found
    End Function

    ''' <summary>How a billed job will reach the chosen printer, as the end of a sentence.</summary>
    Public Shared Function RouteText(printer As RealPrinter) As String
        If Not String.IsNullOrWhiteSpace(printer.Host) Then
            Return "straight to the printer at " & printer.Host.Trim() & If(printer.HostPort = 9100, "", " (port " & printer.HostPort.ToString() & ")")
        End If
        Return "through the Windows printer """ & printer.Name & """ (keep that printer installed)"
    End Function

    ''' <summary>
    ''' Whether a network port's settings can be used to send jobs straight to the printer: it must be a plain
    ''' ("RAW") port with an address that is not this PC itself.
    ''' </summary>
    Public Shared Function IsUsableAddress(host As String, portNumber As Integer, protocolIsRaw As Boolean) As Boolean
        Dim h As String = If(host, "").Trim()
        If h.Length = 0 OrElse Not protocolIsRaw Then Return False
        If portNumber < 1 OrElse portNumber > 65535 Then Return False
        If h = "127.0.0.1" OrElse h = "::1" OrElse String.Equals(h, "localhost", StringComparison.OrdinalIgnoreCase) Then Return False
        Return True
    End Function
End Class
