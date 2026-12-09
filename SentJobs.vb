Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Text

''' <summary>A job PrintBill handed to a Windows printer, and the print log record it was billed on.</summary>
Public Class SentJob
    Public Property Printer As String = ""
    ''' <summary>Windows' number for the job in that printer's queue.</summary>
    Public Property JobId As Integer
    Public Property Document As String = ""
    Public Property RecordId As Long
    Public Property SentAt As DateTime
End Class

''' <summary>
''' The jobs PrintBill itself sent on through a Windows printer. PrintBill only ever removes a job from the
''' real printer's queue by itself when it is on this list: a job somebody printed straight to that printer
''' is not PrintBill's to delete. The list is kept in a small text file so it survives a restart.
''' </summary>
Public Class SentJobList
    Private ReadOnly _jobs As New List(Of SentJob)()

    ''' <summary>Entries older than this are dropped: Windows reuses job numbers, and an old entry must never match a new job.</summary>
    Public Const KeepDays As Integer = 3
    Public Const MaxEntries As Integer = 400

    Public ReadOnly Property Count As Integer
        Get
            Return _jobs.Count
        End Get
    End Property

    Public Sub Add(printer As String, jobId As Integer, document As String, recordId As Long, sentAt As DateTime)
        If jobId = 0 OrElse String.IsNullOrWhiteSpace(printer) Then Return
        _jobs.RemoveAll(Function(x) x.JobId = jobId AndAlso SamePrinter(x.Printer, printer))
        _jobs.Add(New SentJob() With {.Printer = printer, .JobId = jobId, .Document = OneLine(document), .RecordId = recordId, .SentAt = sentAt})
        Prune(sentAt)
    End Sub

    ''' <summary>
    ''' The entry for a job in a queue, or Nothing when PrintBill did not send it. The number, the printer and
    ''' the document name all have to match.
    ''' </summary>
    Public Function Find(printer As String, jobId As Integer, document As String) As SentJob
        Return _jobs.LastOrDefault(Function(x) x.JobId = jobId AndAlso SamePrinter(x.Printer, printer) AndAlso
                                       String.Equals(x.Document, OneLine(document), StringComparison.Ordinal))
    End Function

    Public Sub Remove(job As SentJob)
        _jobs.Remove(job)
    End Sub

    Public Sub Prune(now As DateTime)
        _jobs.RemoveAll(Function(x) (now - x.SentAt).TotalDays > KeepDays OrElse x.SentAt > now.AddDays(1))
        If _jobs.Count > MaxEntries Then _jobs.RemoveRange(0, _jobs.Count - MaxEntries)
    End Sub

    Public Function ToText() As String
        Dim sb As New StringBuilder()
        For Each job In _jobs
            sb.AppendLine(String.Join(ControlChars.Tab, job.JobId.ToString(CultureInfo.InvariantCulture), job.RecordId.ToString(CultureInfo.InvariantCulture),
                                      job.SentAt.Ticks.ToString(CultureInfo.InvariantCulture), OneLine(job.Printer), job.Document))
        Next
        Return sb.ToString()
    End Function

    ''' <summary>Reads the file's text. Lines that are damaged are skipped.</summary>
    Public Shared Function Parse(text As String, now As DateTime) As SentJobList
        Dim list As New SentJobList()
        For Each rawLine In If(text, "").Split({ControlChars.Lf})
            Dim parts As String() = rawLine.TrimEnd(ControlChars.Cr).Split({ControlChars.Tab})
            If parts.Length < 5 Then Continue For
            Dim jobId As Integer
            Dim recordId As Long
            Dim ticks As Long
            If Not Integer.TryParse(parts(0), NumberStyles.Integer, CultureInfo.InvariantCulture, jobId) OrElse jobId = 0 Then Continue For
            If Not Long.TryParse(parts(1), NumberStyles.Integer, CultureInfo.InvariantCulture, recordId) Then Continue For
            If Not Long.TryParse(parts(2), NumberStyles.Integer, CultureInfo.InvariantCulture, ticks) OrElse ticks <= 0 OrElse ticks > DateTime.MaxValue.Ticks Then Continue For
            If parts(3).Trim().Length = 0 Then Continue For
            list._jobs.Add(New SentJob() With {.JobId = jobId, .RecordId = recordId, .SentAt = New DateTime(ticks), .Printer = parts(3), .Document = String.Join(ControlChars.Tab, parts.Skip(4))})
        Next
        list.Prune(now)
        Return list
    End Function

    Private Shared Function SamePrinter(a As String, b As String) As Boolean
        Return String.Equals(If(a, "").Trim(), If(b, "").Trim(), StringComparison.OrdinalIgnoreCase)
    End Function

    Private Shared Function OneLine(text As String) As String
        Return If(text, "").Replace(ControlChars.Cr, " "c).Replace(ControlChars.Lf, " "c).Replace(ControlChars.Tab, " "c)
    End Function
End Class
