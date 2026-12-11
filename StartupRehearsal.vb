Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Net
Imports System.Net.Sockets
Imports System.Threading

''' <summary>
''' "PrintBill.exe /selftest": what a freshly downloaded version has to manage on this PC, for this person,
''' before it is allowed to replace the version that is running. It goes through the things PrintBill does
''' when it starts and when a job arrives, without touching the running copy: its port, its held jobs and
''' its settings are left alone, and nothing is shown.
''' </summary>
Public NotInheritable Class StartupRehearsal

    Private Sub New()
    End Sub

    ''' <summary>Runs every step. Throws with the step's name in the message when one fails.</summary>
    Public Shared Sub Run()
        Dim stepName As String = "open the print log"
        Dim scratch As String = Path.Combine(Path.GetTempPath(), "PrintBill-selftest-" & Guid.NewGuid().ToString("N").Substring(0, 12))
        Try
            Directory.CreateDirectory(AppPaths.DataDir)
            Using store As New Store(AppPaths.DatabasePath)
                stepName = "read the settings"
                Dim settings As AppSettings = SettingsIo.Load(store)
                Dim recent As List(Of String) = store.RecentBillingNumbers(25)
                Dim names As Dictionary(Of String, String) = store.GetClientNames()

                stepName = "receive a print job"
                Dim job As HeldJob = ReceiveOne(scratch)

                stepName = "build the windows"
                Using prompt As New PromptForm(job, settings, recent, names, 0, Sub(held As HeldJob, progress As Action(Of Long, Long)) Return)
                    Dim handle As IntPtr = prompt.Handle
                End Using
                Using log As New LogForm(store, Function() settings, Sub() Return, Sub() Return)
                    Dim handle As IntPtr = log.Handle
                End Using
                Using window As New SettingsForm(settings, "", "")
                    Dim handle As IntPtr = window.Handle
                End Using
            End Using
        Catch ex As Exception
            Throw New InvalidOperationException("could not " & stepName & " (" & ex.GetType().Name & ": " & ex.Message & ")", ex)
        Finally
            Try
                If Directory.Exists(scratch) Then Directory.Delete(scratch, True)
            Catch
            End Try
        End Try
    End Sub

    ''' <summary>
    ''' Starts a listener on a port of its own with a hold folder of its own, sends it a small job the way
    ''' Windows would, and returns the job once it is held.
    ''' </summary>
    Private Shared Function ReceiveOne(scratch As String) As HeldJob
        Dim queue As New HoldQueue(Path.Combine(scratch, "hold"))
        Dim received As HeldJob = Nothing
        Dim problem As String = Nothing
        Using arrived As New ManualResetEvent(False)
            Using listener As New PortListener(0, queue)
                AddHandler listener.JobReceived, Sub(job As HeldJob)
                                                     received = job
                                                     arrived.Set()
                                                 End Sub
                AddHandler listener.ReceiveFailed, Sub(message As String)
                                                       problem = message
                                                       arrived.Set()
                                                   End Sub
                listener.Start()
                Dim data As Byte() = Text.Encoding.ASCII.GetBytes("PrintBill start-up test page" & ControlChars.CrLf & ControlChars.FormFeed)
                Using client As New TcpClient()
                    client.Connect(IPAddress.Loopback, listener.ActualPort)
                    client.GetStream().Write(data, 0, data.Length)
                End Using
                If Not arrived.WaitOne(15000) Then Throw New IOException("the job did not arrive within 15 seconds")
                If received Is Nothing Then Throw New IOException(If(problem, "the job was not held"))
                If New FileInfo(received.DataPath).Length <> data.Length Then Throw New IOException("the held job is not the size that was sent")
            End Using
        End Using
        Return received
    End Function
End Class
