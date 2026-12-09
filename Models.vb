Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic

''' <summary>One logged print job.</summary>
Public Class JobRecord
    Public Property Id As Long
    Public Property PrintedAt As DateTime
    Public Property UserName As String = ""
    Public Property Computer As String = ""
    Public Property Printer As String = ""
    Public Property Document As String = ""
    Public Property BillingNumber As String = ""
    Public Property Pages As Integer
    Public Property IsColor As Boolean
    Public Property PricePerPage As Decimal
    Public Property Total As Decimal

    Public ReadOnly Property ColorText As String
        Get
            Return If(IsColor, "Color", "B&W")
        End Get
    End Property
End Class

''' <summary>Everything the Settings window edits.</summary>
Public Class AppSettings
    Public Const ModeIp As String = "ip"
    Public Const ModePrinter As String = "printer"

    ''' <summary>Name of the Windows printer entry users print to.</summary>
    Public Property BillingQueueName As String = "Billing Printer"
    ''' <summary>Port PrintBill listens on (127.0.0.1 only).</summary>
    Public Property ListenPort As Integer = 9101
    ''' <summary>"ip" = release to an IP address, "printer" = release through a Windows printer entry.</summary>
    Public Property TargetMode As String = ModeIp
    Public Property TargetHost As String = ""
    Public Property TargetPort As Integer = 9100
    Public Property TargetPrinter As String = ""
    Public Property PriceBw As Decimal = 0.1D
    Public Property PriceColor As Decimal = 0.25D
    ''' <summary>Keep a copy of the most recent job's data for diagnostics.</summary>
    Public Property KeepSample As Boolean = False
    ''' <summary>
    ''' A job that has been stuck in a print queue for this many minutes is removed by PrintBill; 0 = never.
    ''' </summary>
    Public Property StuckClearMinutes As Integer = DefaultStuckClearMinutes
    Public Const DefaultStuckClearMinutes As Integer = 30
    Public Const MaxStuckClearMinutes As Integer = 1440
    ''' <summary>Install new versions from the GitHub repository by itself.</summary>
    Public Property UpdateAuto As Boolean = True
    ''' <summary>The GitHub repository (owner/name) whose releases are the new versions.</summary>
    Public Property UpdateRepo As String = UpdateCheck.DefaultRepo
    ''' <summary>Access token for a private repository, encrypted for this Windows user. "" = none.</summary>
    Public Property UpdateToken As String = ""

    ''' <summary>
    ''' When these settings were last saved (UTC). Used to decide between a person's own copy and the PC's
    ''' shared copy: the later one wins. DateTime.MinValue for settings saved before this was recorded.
    ''' </summary>
    Public Property SavedAtUtc As DateTime = DateTime.MinValue

    ''' <summary>True once a release target has been chosen.</summary>
    Public ReadOnly Property IsConfigured As Boolean
        Get
            If TargetMode = ModePrinter Then Return Not String.IsNullOrWhiteSpace(TargetPrinter)
            Return Not String.IsNullOrWhiteSpace(TargetHost)
        End Get
    End Property

    ''' <summary>Text describing where jobs are released to, for the log.</summary>
    Public ReadOnly Property TargetDescription As String
        Get
            If TargetMode = ModePrinter Then Return TargetPrinter
            Return TargetHost & ":" & TargetPort.ToString()
        End Get
    End Property

    Public Function PriceFor(isColor As Boolean) As Decimal
        Return If(isColor, PriceColor, PriceBw)
    End Function
End Class

''' <summary>What Windows reports about the job sitting in the Billing Printer queue.</summary>
Public Class WindowsJobInfo
    ''' <summary>The Windows job number, so readings of two different jobs are never mixed. 0 = not known.</summary>
    Public Property JobId As Integer
    Public Property Document As String = ""
    Public Property Owner As String = ""
    Public Property Pages As Integer
    Public Property Copies As Integer = 1
    Public Property Color As Boolean?
End Class

''' <summary>What was read out of the print data itself.</summary>
Public Class JobAnalysis
    ''' <summary>"PCL 6", "PCL 5", "PostScript" or "Unknown".</summary>
    Public Property Language As String = "Unknown"
    ''' <summary>Printed sides counted in the data. 0 = could not be read.</summary>
    Public Property Pages As Integer
    ''' <summary>Copies requested in the job header (not yet applied to Pages).</summary>
    Public Property Copies As Integer = 1
    ''' <summary>True = sent in color mode, False = sent black-and-white, Nothing = not stated.</summary>
    Public Property ColorHint As Boolean?
    Public Property JobName As String = ""
    Public Property UserName As String = ""

    ''' <summary>Pages times copies, or 0 when the page count is unknown.</summary>
    Public ReadOnly Property BilledPages As Integer
        Get
            If Pages <= 0 Then Return 0
            Dim total As Long = CLng(Pages) * CLng(Math.Max(1, Copies))
            If total > 1000000 Then Return 1000000
            Return CInt(total)
        End Get
    End Property
End Class

''' <summary>A print job PrintBill has received and is holding.</summary>
Public Class HeldJob
    Public Property Id As String = ""
    Public Property DataPath As String = ""
    Public Property InfoPath As String = ""
    Public Property ReceivedAt As DateTime
    Public Property Bytes As Long
    Public Property Document As String = ""
    Public Property Owner As String = ""
    Public Property WindowsPages As Integer
    Public Property WindowsCopies As Integer = 1
    Public Property WindowsColor As Boolean?
    Public Property Analysis As JobAnalysis

    ''' <summary>Best page count: from the data when readable, else from Windows.</summary>
    Public ReadOnly Property SuggestedPages As Integer
        Get
            If Analysis IsNot Nothing AndAlso Analysis.BilledPages > 0 Then Return Analysis.BilledPages
            If WindowsPages > 0 Then
                Dim total As Long = CLng(WindowsPages) * CLng(Math.Max(1, WindowsCopies))
                Return CInt(Math.Min(total, 1000000L))
            End If
            Return 1
        End Get
    End Property

    ''' <summary>Where the suggested page count came from, for the prompt.</summary>
    Public ReadOnly Property PageSource As String
        Get
            If Analysis IsNot Nothing AndAlso Analysis.BilledPages > 0 Then
                Dim text As String = "counted from the print data (" & Analysis.Language & ")"
                Dim windowsTotal As Long = CLng(WindowsPages) * CLng(Math.Max(1, WindowsCopies))
                If WindowsPages > 0 AndAlso windowsTotal <> Analysis.BilledPages Then text &= "; Windows reported " & windowsTotal.ToString()
                Return text
            End If
            If WindowsPages > 0 Then Return "reported by Windows"
            Return "not detected - please enter"
        End Get
    End Property

    ''' <summary>Best guess for Color (True) or B&amp;W (False); Nothing when there is no hint.</summary>
    Public ReadOnly Property SuggestedColor As Boolean?
        Get
            If Analysis IsNot Nothing AndAlso Analysis.ColorHint.HasValue Then Return Analysis.ColorHint
            Return WindowsColor
        End Get
    End Property

    Public ReadOnly Property DisplayName As String
        Get
            If Not String.IsNullOrWhiteSpace(Document) Then Return Document
            If Analysis IsNot Nothing AndAlso Not String.IsNullOrWhiteSpace(Analysis.JobName) Then Return Analysis.JobName
            Return "(untitled document)"
        End Get
    End Property
End Class

''' <summary>Totals for one billing number.</summary>
Public Class BillingSummary
    Public Property BillingNumber As String = ""
    ''' <summary>The client's name for this billing number, or "" when none has been entered.</summary>
    Public Property ClientName As String = ""
    Public Property Jobs As Integer
    Public Property BwPages As Integer
    Public Property ColorPages As Integer
    Public Property BwAmount As Decimal
    Public Property ColorAmount As Decimal

    Public ReadOnly Property Amount As Decimal
        Get
            Return BwAmount + ColorAmount
        End Get
    End Property

    Public ReadOnly Property Pages As Integer
        Get
            Return BwPages + ColorPages
        End Get
    End Property

    ''' <summary>The client's name when there is one, otherwise the billing number.</summary>
    Public ReadOnly Property DisplayName As String
        Get
            Return If(String.IsNullOrWhiteSpace(ClientName), BillingNumber, ClientName)
        End Get
    End Property
End Class

''' <summary>The figures shown for one client (or for everything on screen) in the Print Log.</summary>
Public Class ClientMetrics
    Public Property Jobs As Integer
    Public Property BwPages As Integer
    Public Property ColorPages As Integer
    Public Property BwAmount As Decimal
    Public Property ColorAmount As Decimal
    ''' <summary>When the earliest job was printed. Nothing when there are no jobs.</summary>
    Public Property FirstJob As DateTime?
    ''' <summary>When the latest job was printed. Nothing when there are no jobs.</summary>
    Public Property LastJob As DateTime?
    ''' <summary>Pages in the biggest single job.</summary>
    Public Property LargestJobPages As Integer

    Public ReadOnly Property Pages As Integer
        Get
            Return BwPages + ColorPages
        End Get
    End Property

    Public ReadOnly Property Amount As Decimal
        Get
            Return BwAmount + ColorAmount
        End Get
    End Property

    ''' <summary>Pages per job, to one decimal. 0 when there are no jobs.</summary>
    Public ReadOnly Property AveragePagesPerJob As Double
        Get
            If Jobs = 0 Then Return 0
            Return Math.Round(CDbl(Pages) / Jobs, 1, MidpointRounding.AwayFromZero)
        End Get
    End Property

    ''' <summary>Amount per job, to the cent. 0 when there are no jobs.</summary>
    Public ReadOnly Property AverageAmountPerJob As Decimal
        Get
            If Jobs = 0 Then Return 0
            Return Math.Round(Amount / Jobs, 2, MidpointRounding.AwayFromZero)
        End Get
    End Property

    ''' <summary>Share of the pages that were color, 0 to 1. 0 when there are no pages.</summary>
    Public ReadOnly Property ColorShare As Double
        Get
            If Pages = 0 Then Return 0
            Return CDbl(ColorPages) / Pages
        End Get
    End Property
End Class

''' <summary>The month-end report: every client printed for in one calendar month, and the total.</summary>
Public Class MonthReport
    ''' <summary>First day of the month.</summary>
    Public Property Month As Date
    ''' <summary>One line per billing number, in billing-number order.</summary>
    Public Property Lines As New List(Of BillingSummary)()

    ''' <summary>All the lines added together.</summary>
    Public ReadOnly Property Total As BillingSummary
        Get
            Dim t As New BillingSummary() With {.BillingNumber = "Total"}
            For Each line In Lines
                t.Jobs += line.Jobs
                t.BwPages += line.BwPages
                t.ColorPages += line.ColorPages
                t.BwAmount += line.BwAmount
                t.ColorAmount += line.ColorAmount
            Next
            Return t
        End Get
    End Property
End Class

''' <summary>Totals for one calendar month.</summary>
Public Class MonthSummary
    ''' <summary>First day of the month.</summary>
    Public Property Month As Date
    Public Property Jobs As Integer
    Public Property BwPages As Integer
    Public Property ColorPages As Integer
    Public Property BwAmount As Decimal
    Public Property ColorAmount As Decimal

    Public ReadOnly Property Amount As Decimal
        Get
            Return BwAmount + ColorAmount
        End Get
    End Property
End Class

Public Module Pricing
    ''' <summary>Lowest price per page that can be set.</summary>
    Public Const MinPrice As Decimal = 0.01D
    ''' <summary>Highest price per page that can be set.</summary>
    Public Const MaxPrice As Decimal = 1D

    ''' <summary>Brings a price per page into the allowed range (0.01 to 1.00).</summary>
    Public Function ClampPrice(pricePerPage As Decimal) As Decimal
        If pricePerPage < MinPrice Then Return MinPrice
        If pricePerPage > MaxPrice Then Return MaxPrice
        Return pricePerPage
    End Function

    ''' <summary>The billing number for work nobody is billed for. Jobs under it are printed and logged at 0.00.</summary>
    Public Const NoChargeBillingNumber As String = "1"

    ''' <summary>True when the billing number is the no-charge number (exactly "1"; "01" and "10" are ordinary numbers).</summary>
    Public Function IsNoCharge(billingNumber As String) As Boolean
        If billingNumber Is Nothing Then Return False
        Return String.Equals(billingNumber.Trim(), NoChargeBillingNumber, StringComparison.Ordinal)
    End Function

    ''' <summary>Price per page for a new job: today's price for its type, or nothing under the no-charge number.</summary>
    Public Function PriceFor(settings As AppSettings, billingNumber As String, isColor As Boolean) As Decimal
        If IsNoCharge(billingNumber) Then Return 0D
        Return settings.PriceFor(isColor)
    End Function

    ''' <summary>Price per page to store on an edited record: nothing under the no-charge number, otherwise within the allowed range.</summary>
    Public Function RecordPrice(billingNumber As String, pricePerPage As Decimal) As Decimal
        If IsNoCharge(billingNumber) Then Return 0D
        Return ClampPrice(pricePerPage)
    End Function

    ''' <summary>Cost of a job: pages x price, rounded to cents (half rounds up).</summary>
    Public Function Total(pages As Integer, pricePerPage As Decimal) As Decimal
        Return Math.Round(CDec(pages) * pricePerPage, 2, MidpointRounding.AwayFromZero)
    End Function
End Module
