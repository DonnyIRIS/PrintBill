Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Text
Imports System.Threading

''' <summary>
''' The folder where received print jobs wait for a billing number.
''' Each job is a data file (.prn) plus a small text file (.info), so held jobs
''' survive PrintBill being closed and are asked about again on the next start.
''' </summary>
Public NotInheritable Class HoldQueue
    Private Shared _counter As Integer

    Public ReadOnly Property Folder As String

    Public Sub New(holdDir As String)
        Folder = holdDir
        Directory.CreateDirectory(holdDir)
    End Sub

    ''' <summary>Reserves file names for a job that is about to be received.</summary>
    Public Function NewJob() As HeldJob
        Dim n As Integer = Interlocked.Increment(_counter) Mod 10000
        Dim id As String = DateTime.Now.ToString("yyyyMMdd-HHmmss-fff", CultureInfo.InvariantCulture) & "-" & n.ToString("0000", CultureInfo.InvariantCulture)
        Return New HeldJob() With {
            .Id = id,
            .DataPath = Path.Combine(Folder, id & ".prn"),
            .InfoPath = Path.Combine(Folder, id & ".info"),
            .ReceivedAt = DateTime.Now
        }
    End Function

    ''' <summary>Path used while a job is still arriving; renamed to DataPath when complete.</summary>
    Public Shared Function PartialPath(job As HeldJob) As String
        Return job.DataPath & ".part"
    End Function

    Public Sub SaveInfo(job As HeldJob)
        Dim sb As New StringBuilder()
        sb.AppendLine("received=" & job.ReceivedAt.ToString("o", CultureInfo.InvariantCulture))
        sb.AppendLine("document=" & OneLine(job.Document))
        sb.AppendLine("owner=" & OneLine(job.Owner))
        sb.AppendLine("winpages=" & job.WindowsPages.ToString(CultureInfo.InvariantCulture))
        sb.AppendLine("wincopies=" & job.WindowsCopies.ToString(CultureInfo.InvariantCulture))
        sb.AppendLine("wincolor=" & If(job.WindowsColor.HasValue, If(job.WindowsColor.Value, "1", "0"), ""))
        File.WriteAllText(job.InfoPath, sb.ToString(), Encoding.UTF8)
    End Sub

    ''' <summary>Jobs still waiting from an earlier run, oldest first. Half-received leftovers are removed.</summary>
    Public Function LoadPending() As List(Of HeldJob)
        Dim result As New List(Of HeldJob)()
        If Not Directory.Exists(Folder) Then Return result

        For Each leftover In Directory.GetFiles(Folder, "*.part")
            TryDelete(leftover)
        Next

        For Each dataPath In Directory.GetFiles(Folder, "*.prn").OrderBy(Function(p) Path.GetFileName(p), StringComparer.Ordinal)
            Dim info As New FileInfo(dataPath)
            Dim job As New HeldJob() With {
                .Id = Path.GetFileNameWithoutExtension(dataPath),
                .DataPath = dataPath,
                .InfoPath = Path.ChangeExtension(dataPath, ".info"),
                .Bytes = info.Length,
                .ReceivedAt = info.LastWriteTime
            }
            If job.Bytes = 0 Then
                Remove(job)
                Continue For
            End If
            ReadInfo(job)
            job.Analysis = JobAnalyzer.Analyze(job.DataPath)
            result.Add(job)
        Next
        Return result
    End Function

    ''' <summary>Deletes a held job's files (after it was printed or cancelled).</summary>
    Public Sub Remove(job As HeldJob)
        TryDelete(job.DataPath)
        TryDelete(job.InfoPath)
        TryDelete(PartialPath(job))
    End Sub

    Private Shared Sub ReadInfo(job As HeldJob)
        If Not File.Exists(job.InfoPath) Then Return
        Try
            For Each line In File.ReadAllLines(job.InfoPath, Encoding.UTF8)
                Dim eq As Integer = line.IndexOf("="c)
                If eq <= 0 Then Continue For
                Dim key As String = line.Substring(0, eq)
                Dim value As String = line.Substring(eq + 1)
                Select Case key
                    Case "received"
                        Dim d As DateTime
                        If DateTime.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, d) Then job.ReceivedAt = d
                    Case "document"
                        job.Document = value
                    Case "owner"
                        job.Owner = value
                    Case "winpages"
                        Dim n As Integer
                        If Integer.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, n) Then job.WindowsPages = n
                    Case "wincopies"
                        Dim n As Integer
                        If Integer.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, n) Then job.WindowsCopies = Math.Max(1, n)
                    Case "wincolor"
                        If value = "1" Then job.WindowsColor = True
                        If value = "0" Then job.WindowsColor = False
                End Select
            Next
        Catch
            ' A damaged info file only costs the document name; the job itself is intact.
        End Try
    End Sub

    Private Shared Function OneLine(text As String) As String
        Return If(text, "").Replace(ControlChars.Cr, " "c).Replace(ControlChars.Lf, " "c)
    End Function

    Private Shared Sub TryDelete(path As String)
        Try
            If File.Exists(path) Then File.Delete(path)
        Catch
        End Try
    End Sub
End Class
