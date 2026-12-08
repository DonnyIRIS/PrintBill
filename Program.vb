Option Strict On
Option Explicit On

Imports System
Imports System.Runtime.InteropServices
Imports System.Threading
Imports System.Windows.Forms

''' <summary>PrintBill entry point. One copy per signed-in user; it lives in the notification area.</summary>
Public Module Program

    <DllImport("user32.dll")>
    Private Function SetProcessDPIAware() As Boolean
    End Function

    <STAThread>
    Public Sub Main()
        Try
            SetProcessDPIAware()
        Catch
            ' Sharp text on high-DPI screens is a nicety, not a requirement.
        End Try
        Application.EnableVisualStyles()
        Application.SetCompatibleTextRenderingDefault(False)

        Dim createdNew As Boolean
        Using instanceLock As New Mutex(True, "PrintBill.SingleInstance", createdNew)
            If Not createdNew Then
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
                context = New TrayContext()
            Catch ex As Exception
                MessageBox.Show("PrintBill could not start: " & ex.Message, "PrintBill", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Return
            End Try
            Application.Run(context)
            context.Dispose()
        End Using
    End Sub
End Module
