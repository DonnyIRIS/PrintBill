Option Strict On
Option Explicit On

Imports System
Imports System.Linq
Imports System.Runtime.InteropServices
Imports System.Threading
Imports System.Windows.Forms

''' <summary>
''' PrintBill entry point. One copy per signed-in user; it lives in the notification area.
'''   PrintBill.exe            starts PrintBill (if needed) and opens the Print Log
'''   PrintBill.exe /startup   starts quietly at sign-in, tray icon only
'''   PrintBill.exe /stop      stops the copy that is running (for scripts and administrators)
''' </summary>
Public Module Program

    <DllImport("user32.dll")>
    Private Function SetProcessDPIAware() As Boolean
    End Function

    <STAThread>
    Public Sub Main(args As String())
        Try
            SetProcessDPIAware()
        Catch
            ' Sharp text on high-DPI screens is a nicety, not a requirement.
        End Try
        Application.EnableVisualStyles()
        Application.SetCompatibleTextRenderingDefault(False)

        Dim quietStart As Boolean = args.Any(Function(a) String.Equals(a, "/startup", StringComparison.OrdinalIgnoreCase))

        ' /stop: tell the running copy to shut down, and never start a new one.
        If args.Any(Function(a) String.Equals(a, "/stop", StringComparison.OrdinalIgnoreCase)) Then
            InstanceSignal.Send(InstanceSignal.CommandStop)
            Return
        End If

        ' Already running? Hand over to that copy: it opens the Print Log.
        If InstanceSignal.Send(If(quietStart, "", InstanceSignal.CommandShowLog)) Then Return

        Dim createdNew As Boolean
        Using instanceLock As New Mutex(True, "PrintBill.SingleInstance", createdNew)
            If Not createdNew Then
                ' Another copy holds the lock but did not answer (it is probably still starting up).
                MessageBox.Show("PrintBill is already running. Look for its icon near the clock (it may be under the ^ arrow).",
                                "PrintBill", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If

            AddHandler Application.ThreadException,
                Sub(sender As Object, e As ThreadExceptionEventArgs)
                    MessageBox.Show("PrintBill ran into a problem: " & e.Exception.Message & Environment.NewLine & Environment.NewLine &
                                    "Held print jobs are safe and will be asked about again.",
                                    "PrintBill", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                End Sub

            Dim context As TrayContext
            Try
                context = New TrayContext(Not quietStart)
            Catch ex As Exception
                MessageBox.Show("PrintBill could not start: " & ex.Message, "PrintBill", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Return
            End Try
            Application.Run(context)
            context.Dispose()
        End Using
    End Sub
End Module
