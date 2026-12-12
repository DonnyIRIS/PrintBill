Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Drawing
Imports System.IO
Imports System.Linq
Imports System.Runtime.InteropServices
Imports System.Windows.Forms
Imports PrintBill

''' <summary>
''' Uses the Print Log's Monthly report the way a person corrects a mistake there: picks a client's line, picks
''' one of its jobs in the list underneath, changes it with Edit, removes another with Delete, and looks at what
''' the window and the print log show after each step. The real window is used, with its real buttons.
''' </summary>
Public Module ReportCheck

    <DllImport("user32.dll")>
    Private Function EnumWindows(callback As EachWindow, lParam As IntPtr) As Boolean
    End Function
    Private Delegate Function EachWindow(window As IntPtr, lParam As IntPtr) As Boolean

    <DllImport("user32.dll")>
    Private Function GetWindowThreadProcessId(window As IntPtr, ByRef processId As Integer) As Integer
    End Function

    <DllImport("user32.dll", CharSet:=CharSet.Unicode)>
    Private Function GetClassName(window As IntPtr, name As System.Text.StringBuilder, max As Integer) As Integer
    End Function

    <DllImport("user32.dll")>
    Private Function IsWindowVisible(window As IntPtr) As Boolean
    End Function

    <DllImport("user32.dll")>
    Private Function GetDlgItem(dialog As IntPtr, id As Integer) As IntPtr
    End Function

    <DllImport("user32.dll")>
    Private Function PostMessage(window As IntPtr, message As UInteger, wParam As IntPtr, lParam As IntPtr) As Boolean
    End Function

    Private Const WmCommand As UInteger = &H111
    Private Const AnswerYes As Integer = 6

    Private ReadOnly Notes As New List(Of String)()
    Private _failed As Boolean

    Private Sub Check(condition As Boolean, text As String)
        Notes.Add(If(condition, "ok   ", "NOT OK ") & text)
        If Not condition Then _failed = True
    End Sub

    ''' <summary>Every control inside a window, at any depth.</summary>
    Private Iterator Function Inside(parent As Control) As IEnumerable(Of Control)
        For Each child As Control In parent.Controls
            Yield child
            For Each deeper In Inside(child)
                Yield deeper
            Next
        Next
    End Function

    Private Function ButtonSaying(window As Control, begins As String) As Button
        Return Inside(window).OfType(Of Button)().FirstOrDefault(Function(b) b.Text.Replace("&", "").StartsWith(begins, StringComparison.Ordinal))
    End Function

    ''' <summary>
    ''' reportedit &lt;db: a new, empty one&gt; &lt;output file&gt; [picture file]
    ''' Writes one line per thing looked at ("ok   ..." or "NOT OK ...") and a last line "RESULT ok" or "RESULT FAILED".
    ''' </summary>
    Public Sub Run(store As Store, settings As AppSettings, outPath As String, picturePath As String)
        Try
            ' Four jobs this month: two for client 1001, one for 2002, one for 3003.
            Dim day As DateTime = DateTime.Now.Date.AddHours(9)
            Dim jobs As New List(Of JobRecord) From {
                New JobRecord() With {.PrintedAt = day.AddMinutes(1), .BillingNumber = "1001", .Document = "Letter to client.docx", .Pages = 10, .IsColor = False, .PricePerPage = 0.1D, .Total = 1D},
                New JobRecord() With {.PrintedAt = day.AddMinutes(2), .BillingNumber = "1001", .Document = "Exhibits.pdf", .Pages = 5, .IsColor = True, .PricePerPage = 0.5D, .Total = 2.5D},
                New JobRecord() With {.PrintedAt = day.AddMinutes(3), .BillingNumber = "2002", .Document = "Deposition notes.pdf", .Pages = 3, .IsColor = False, .PricePerPage = 0.1D, .Total = 0.3D},
                New JobRecord() With {.PrintedAt = day.AddMinutes(4), .BillingNumber = "3003", .Document = "Invoice 42.xlsx", .Pages = 7, .IsColor = False, .PricePerPage = 0.1D, .Total = 0.7D}}
            For Each job In jobs
                job.UserName = "pat"
                job.Computer = "FRONTDESK"
                job.Printer = "192.168.1.50:9100"
                store.AddJob(job)
            Next
            store.SetClientName("1001", "Hartwell Manufacturing")

            Dim window As New LogForm(store, Function() settings, Sub() Return, Sub() Return)
            window.StartPosition = FormStartPosition.Manual
            window.Location = New Point(0, 0)
            AddHandler window.Shown,
                Sub()
                    Dim start As New Timer() With {.Interval = 600}
                    AddHandler start.Tick, Sub()
                                               start.Stop()
                                               Try
                                                   Use(window, store, picturePath)
                                               Catch ex As Exception
                                                   Check(False, "the check itself ran into " & ex.GetType().Name & ": " & ex.Message)
                                               End Try
                                               window.Close()
                                           End Sub
                    start.Start()
                End Sub
            Application.Run(window)
        Catch ex As Exception
            Check(False, "the check could not start: " & ex.GetType().Name & ": " & ex.Message)
        End Try
        Notes.Add(If(_failed, "RESULT FAILED", "RESULT ok"))
        File.WriteAllLines(outPath, Notes)
    End Sub

    Private Sub Use(window As LogForm, store As Store, picturePath As String)
        window.ShowMonthlyReport()
        Application.DoEvents()
        Dim tabs As TabControl = Inside(window).OfType(Of TabControl)().First()
        Check(tabs.SelectedTab IsNot Nothing AndAlso tabs.SelectedTab.Text = "Monthly report", "the Monthly report tab is in front")
        Dim split As SplitContainer = Inside(tabs.SelectedTab).OfType(Of SplitContainer)().FirstOrDefault()
        Check(split IsNot Nothing, "under the report there is a second list")
        If split Is Nothing Then Return
        Dim report As DataGridView = Inside(split.Panel1).OfType(Of DataGridView)().First()
        Dim list As DataGridView = Inside(split.Panel2).OfType(Of DataGridView)().First()
        Dim heading As Label = Inside(split.Panel2).OfType(Of Label)().FirstOrDefault()
        Dim edit As Button = ButtonSaying(window, "Edit")
        Dim delete As Button = ButtonSaying(window, "Delete")
        Check(edit IsNot Nothing AndAlso delete IsNot Nothing, "the window has its Edit and Delete buttons")
        If edit Is Nothing OrElse delete Is Nothing Then Return

        Dim lineOf As Func(Of String, DataGridViewRow) = Function(billing As String) report.Rows.Cast(Of DataGridViewRow)().FirstOrDefault(Function(row) TryCast(row.Tag, String) = billing)
        Dim jobsOf As Func(Of String, Integer) = Function(billing As String)
                                                    Dim line As DataGridViewRow = lineOf(billing)
                                                    Return If(line Is Nothing, 0, Convert.ToInt32(line.Cells(2).Value))
                                                End Function
        Dim listed As Func(Of String) = Function() String.Join(", ", list.Rows.Cast(Of DataGridViewRow)().Select(Function(row) DirectCast(row.Tag, JobRecord).BillingNumber & " " & DirectCast(row.Tag, JobRecord).Document))

        ' 1. As the tab opens: the whole month, nothing chosen yet.
        Check(report.Rows.Count = 4, "the report has a line for each of the three clients and a Total line (" & report.Rows.Count.ToString() & " lines)")
        Check(list.Rows.Count = 4, "the list under it shows the month's four jobs (" & list.Rows.Count.ToString() & ")")
        Check(heading IsNot Nothing AndAlso heading.Text.Contains("all clients"), "and says they are all clients' (" & If(heading Is Nothing, "", heading.Text) & ")")
        Check(report.SelectedRows.Count = 0, "no client's line is highlighted")
        Check(list.SelectedRows.Count = 1 AndAlso list.SelectedRows(0).Index = 0 AndAlso DirectCast(list.Rows(0).Tag, JobRecord).Document = "Invoice 42.xlsx",
              "the newest job is the one highlighted (" & If(list.SelectedRows.Count = 0, "none", DirectCast(list.SelectedRows(0).Tag, JobRecord).Document) & ")")
        Check(edit.Enabled AndAlso delete.Enabled, "and Edit and Delete are ready for it, as on the first tab")

        ' 2. A click on a client's line shows that client's jobs.
        lineOf("1001").Selected = True
        Application.DoEvents()
        Check(list.Rows.Count = 2 AndAlso list.Rows.Cast(Of DataGridViewRow)().All(Function(row) DirectCast(row.Tag, JobRecord).BillingNumber = "1001"),
              "choosing client 1001's line shows its two jobs (" & listed() & ")")
        Check(heading.Text.Contains("1001") AndAlso heading.Text.Contains("Hartwell Manufacturing"), "the heading names the client (" & heading.Text & ")")
        Check(list.SelectedRows.Count = 1 AndAlso list.SelectedRows(0).Index = 0, "the newer of the two is highlighted")

        ' 3. A click on a job makes Edit and Delete ready.
        Dim wrong As DataGridViewRow = list.Rows.Cast(Of DataGridViewRow)().First(Function(row) DirectCast(row.Tag, JobRecord).Document = "Letter to client.docx")
        Dim wrongId As Long = DirectCast(wrong.Tag, JobRecord).Id
        ' As a click does: the list's place moves to the row, which becomes the one highlighted.
        list.CurrentCell = wrong.Cells(0)
        wrong.Selected = True
        Application.DoEvents()
        Check(list.SelectedRows.Count = 1 AndAlso DirectCast(list.SelectedRows(0).Tag, JobRecord).Id = wrongId AndAlso edit.Enabled AndAlso delete.Enabled,
              "a click on the other job highlights that one, and Edit and Delete now work on it (" & list.SelectedRows.Count.ToString() & " highlighted: " &
              String.Join(", ", list.SelectedRows.Cast(Of DataGridViewRow)().Select(Function(row) DirectCast(row.Tag, JobRecord).Document)) & ")")
        If Not String.IsNullOrEmpty(picturePath) Then
            Try
                Using picture As New Bitmap(window.Width, window.Height)
                    window.DrawToBitmap(picture, New Rectangle(0, 0, picture.Width, picture.Height))
                    picture.Save(picturePath, Imaging.ImageFormat.Png)
                End Using
            Catch
                ' A picture is a nicety.
            End Try
        End If

        ' 4. Edit: the job was billed to the wrong client. It is moved to 2002.
        Dim sawEdit As Boolean = False
        Dim typist As New Timer() With {.Interval = 500}
        AddHandler typist.Tick, Sub()
                                    Dim form As Form = Application.OpenForms.Cast(Of Form)().FirstOrDefault(Function(f) f.Text = "Edit record")
                                    If form Is Nothing Then Return
                                    typist.Stop()
                                    sawEdit = True
                                    Dim box As TextBox = Inside(form).OfType(Of TextBox)().First(Function(t) t.Text = "1001")
                                    box.Text = "2002"
                                    ButtonSaying(form, "Save").PerformClick()
                                End Sub
        typist.Start()
        edit.PerformClick()
        typist.Stop()
        Application.DoEvents()
        Check(sawEdit, "Edit opened the 'Edit record' window for that job")
        Dim after As JobRecord = store.GetJobs(Nothing, Nothing, "").FirstOrDefault(Function(j) j.Id = wrongId)
        Check(after IsNot Nothing AndAlso after.BillingNumber = "2002", "the print log now has the job under billing number 2002 (" & If(after Is Nothing, "gone", after.BillingNumber) & ")")
        Check(jobsOf("1001") = 1 AndAlso jobsOf("2002") = 2, "the report was worked out again: client 1001 has 1 job, 2002 has 2 (" & jobsOf("1001").ToString() & ", " & jobsOf("2002").ToString() & ")")
        Check(lineOf("1001") IsNot Nothing AndAlso lineOf("1001").Selected, "client 1001's line is still the one chosen")
        Check(list.Rows.Count = 1 AndAlso DirectCast(list.Rows(0).Tag, JobRecord).Document = "Exhibits.pdf", "and the list shows its one remaining job (" & listed() & ")")
        Check(list.SelectedRows.Count = 1 AndAlso edit.Enabled AndAlso delete.Enabled, "which is highlighted")

        ' 5. Delete: client 3003's only job was a mistake altogether.
        lineOf("3003").Selected = True
        Application.DoEvents()
        Check(list.Rows.Count = 1 AndAlso list.SelectedRows.Count = 1 AndAlso delete.Enabled, "client 3003's single job is listed and highlighted (" & listed() & ")")
        Dim sawQuestion As Boolean = False
        Dim answerer As New Timer() With {.Interval = 500}
        AddHandler answerer.Tick, Sub()
                                      ' The question is one of Windows' own message boxes (off Windows, a window of the program's).
                                      Dim managed As Form = Application.OpenForms.Cast(Of Form)().FirstOrDefault(Function(f) f IsNot window AndAlso f.Visible AndAlso ButtonSaying(f, "Yes") IsNot Nothing)
                                      If managed IsNot Nothing Then
                                          answerer.Stop()
                                          sawQuestion = True
                                          ButtonSaying(managed, "Yes").PerformClick()
                                          Return
                                      End If
                                      If Environment.OSVersion.Platform <> PlatformID.Win32NT Then Return
                                      Dim box As IntPtr = IntPtr.Zero
                                      Dim mine As Integer = Process.GetCurrentProcess().Id
                                      EnumWindows(Function(candidate As IntPtr, lParam As IntPtr) As Boolean
                                                      Dim owner As Integer = 0
                                                      GetWindowThreadProcessId(candidate, owner)
                                                      Dim name As New System.Text.StringBuilder(64)
                                                      GetClassName(candidate, name, name.Capacity)
                                                      If owner = mine AndAlso IsWindowVisible(candidate) AndAlso name.ToString() = "#32770" Then
                                                          box = candidate
                                                          Return False
                                                      End If
                                                      Return True
                                                  End Function, IntPtr.Zero)
                                      If box = IntPtr.Zero Then Return
                                      answerer.Stop()
                                      sawQuestion = True
                                      PostMessage(box, WmCommand, New IntPtr(AnswerYes), GetDlgItem(box, AnswerYes))
                                  End Sub
        answerer.Start()
        delete.PerformClick()
        answerer.Stop()
        Application.DoEvents()
        Check(sawQuestion, "Delete asked 'Delete this record from the log?' first")
        Dim left As List(Of JobRecord) = store.GetJobs(Nothing, Nothing, "")
        Check(left.Count = 3 AndAlso Not left.Any(Function(j) j.BillingNumber = "3003"), "answered Yes, the job is gone from the print log (" & left.Count.ToString() & " jobs left)")
        Check(lineOf("3003") Is Nothing AndAlso report.Rows.Count = 3, "the report no longer has a line for client 3003 (" & report.Rows.Count.ToString() & " lines)")
        Check(list.Rows.Count = 3 AndAlso heading.Text.Contains("all clients"), "and the list is back to the whole month: three jobs (" & listed() & ")")
        Dim total As DataGridViewRow = report.Rows(report.Rows.Count - 1)
        Check(Convert.ToString(total.Cells(0).Value) = "Total" AndAlso Convert.ToInt32(total.Cells(2).Value) = 3 AndAlso Convert.ToDecimal(total.Cells(7).Value) = 3.8D,
              "the Total line says 3 jobs, $3.80 (" & Convert.ToString(total.Cells(2).Value) & " jobs, " & Convert.ToString(total.Cells(7).Value) & ")")
        Check(report.SelectedRows.Count = 0, "no client's line is highlighted any more")
        Check(list.SelectedRows.Count = 1 AndAlso list.SelectedRows(0).Index = 0 AndAlso edit.Enabled AndAlso delete.Enabled, "and the newest of the remaining jobs is highlighted")
    End Sub
End Module
