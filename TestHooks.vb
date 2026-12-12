Option Strict On
Option Explicit On

Imports System
Imports System.IO
Imports System.Threading

''' <summary>
''' Faults made on purpose, for the automatic checks that run before a version is published. Nothing here does
''' anything unless the environment variable PRINTBILL_CHECKS is 1, which only those checks set; on an office
''' PC it never is.
''' </summary>
Public NotInheritable Class TestHooks

    Private Sub New()
    End Sub

    Public Shared ReadOnly Property Enabled As Boolean
        Get
            Return Environment.GetEnvironmentVariable("PRINTBILL_CHECKS") = "1"
        End Get
    End Property

    ''' <summary>
    ''' A version that does not come up: when the file test-start-fault.txt in the data folder names this very
    ''' version, PrintBill either stops with a fault as it starts ("crash") or never gets any further ("hang").
    ''' Used to prove that an update to such a version is taken back.
    ''' </summary>
    Public Shared Sub AtStart()
        If Not Enabled Then Return
        Dim mode As String = ""
        Try
            Dim path As String = IO.Path.Combine(AppPaths.DataDir, "test-start-fault.txt")
            If Not File.Exists(path) Then Return
            Dim parts As String() = File.ReadAllText(path).Trim().Split(" "c)
            If parts.Length < 2 OrElse parts(0) <> Updater.CurrentVersion.ToString(3) Then Return
            mode = parts(1)
        Catch
            Return
        End Try
        If mode = "hang" Then Thread.Sleep(Timeout.Infinite)
        If mode = "crash" Then Throw New InvalidOperationException("A fault at start made on purpose by the automatic checks.")
    End Sub
End Class
