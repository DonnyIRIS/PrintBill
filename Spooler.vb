Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.ComponentModel
Imports System.IO
Imports System.Runtime.InteropServices

''' <summary>Talks to the Windows print spooler: job details, printer details, and raw pass-through printing.</summary>
Public NotInheritable Class Spooler

    Private Sub New()
    End Sub

    Private Const JOB_STATUS_PRINTING As Integer = &H10
    Private Const PRINTER_ATTRIBUTE_QUEUED As Integer = &H1
    Private Const DM_COPIES As Integer = &H100
    Private Const DM_COLOR As Integer = &H800
    Private Const DMCOLOR_COLOR As Short = 2
    ' Offsets inside the Windows DEVMODE (Unicode) structure.
    Private Const OffsetDmFields As Integer = 72
    Private Const OffsetDmCopies As Integer = 86
    Private Const OffsetDmColor As Integer = 92
    Private Const DevModeMinSize As Integer = 94

    <StructLayout(LayoutKind.Sequential)>
    Private Structure SYSTEMTIME
        Public wYear As Short
        Public wMonth As Short
        Public wDayOfWeek As Short
        Public wDay As Short
        Public wHour As Short
        Public wMinute As Short
        Public wSecond As Short
        Public wMilliseconds As Short
    End Structure

    <StructLayout(LayoutKind.Sequential)>
    Private Structure JOB_INFO_2
        Public JobId As Integer
        Public pPrinterName As IntPtr
        Public pMachineName As IntPtr
        Public pUserName As IntPtr
        Public pDocument As IntPtr
        Public pNotifyName As IntPtr
        Public pDatatype As IntPtr
        Public pPrintProcessor As IntPtr
        Public pParameters As IntPtr
        Public pDriverName As IntPtr
        Public pDevMode As IntPtr
        Public pStatus As IntPtr
        Public pSecurityDescriptor As IntPtr
        Public Status As Integer
        Public Priority As Integer
        Public Position As Integer
        Public StartTime As Integer
        Public UntilTime As Integer
        Public TotalPages As Integer
        Public Size As Integer
        Public Submitted As SYSTEMTIME
        Public Time As Integer
        Public PagesPrinted As Integer
    End Structure

    <StructLayout(LayoutKind.Sequential)>
    Private Structure PRINTER_INFO_2
        Public pServerName As IntPtr
        Public pPrinterName As IntPtr
        Public pShareName As IntPtr
        Public pPortName As IntPtr
        Public pDriverName As IntPtr
        Public pComment As IntPtr
        Public pLocation As IntPtr
        Public pDevMode As IntPtr
        Public pSepFile As IntPtr
        Public pPrintProcessor As IntPtr
        Public pDatatype As IntPtr
        Public pParameters As IntPtr
        Public pSecurityDescriptor As IntPtr
        Public Attributes As Integer
        Public Priority As Integer
        Public DefaultPriority As Integer
        Public StartTime As Integer
        Public UntilTime As Integer
        Public Status As Integer
        Public cJobs As Integer
        Public AveragePPM As Integer
    End Structure

    <StructLayout(LayoutKind.Sequential, CharSet:=CharSet.Unicode)>
    Private Structure DOC_INFO_1
        <MarshalAs(UnmanagedType.LPWStr)> Public pDocName As String
        <MarshalAs(UnmanagedType.LPWStr)> Public pOutputFile As String
        <MarshalAs(UnmanagedType.LPWStr)> Public pDatatype As String
    End Structure

    <DllImport("winspool.drv", EntryPoint:="OpenPrinterW", CharSet:=CharSet.Unicode, SetLastError:=True)>
    Private Shared Function OpenPrinter(<MarshalAs(UnmanagedType.LPWStr)> pPrinterName As String, ByRef phPrinter As IntPtr, pDefault As IntPtr) As Boolean
    End Function
    <DllImport("winspool.drv", SetLastError:=True)>
    Private Shared Function ClosePrinter(hPrinter As IntPtr) As Boolean
    End Function
    <DllImport("winspool.drv", EntryPoint:="EnumJobsW", CharSet:=CharSet.Unicode, SetLastError:=True)>
    Private Shared Function EnumJobs(hPrinter As IntPtr, firstJob As Integer, noJobs As Integer, level As Integer, pJob As IntPtr, cbBuf As Integer, ByRef pcbNeeded As Integer, ByRef pcReturned As Integer) As Boolean
    End Function
    <DllImport("winspool.drv", EntryPoint:="GetPrinterW", CharSet:=CharSet.Unicode, SetLastError:=True)>
    Private Shared Function GetPrinter(hPrinter As IntPtr, level As Integer, pPrinter As IntPtr, cbBuf As Integer, ByRef pcbNeeded As Integer) As Boolean
    End Function
    <DllImport("winspool.drv", EntryPoint:="StartDocPrinterW", CharSet:=CharSet.Unicode, SetLastError:=True)>
    Private Shared Function StartDocPrinter(hPrinter As IntPtr, level As Integer, ByRef docInfo As DOC_INFO_1) As Integer
    End Function
    <DllImport("winspool.drv", SetLastError:=True)>
    Private Shared Function EndDocPrinter(hPrinter As IntPtr) As Boolean
    End Function
    <DllImport("winspool.drv", SetLastError:=True)>
    Private Shared Function StartPagePrinter(hPrinter As IntPtr) As Boolean
    End Function
    <DllImport("winspool.drv", SetLastError:=True)>
    Private Shared Function EndPagePrinter(hPrinter As IntPtr) As Boolean
    End Function
    <DllImport("winspool.drv", SetLastError:=True)>
    Private Shared Function WritePrinter(hPrinter As IntPtr, pBytes As Byte(), dwCount As Integer, ByRef dwWritten As Integer) As Boolean
    End Function
    <DllImport("winspool.drv", EntryPoint:="SetJobW", CharSet:=CharSet.Unicode, SetLastError:=True)>
    Private Shared Function SetJob(hPrinter As IntPtr, jobId As Integer, level As Integer, pJob As IntPtr, command As Integer) As Boolean
    End Function

    Private Const PRINTER_ATTRIBUTE_WORK_OFFLINE As Integer = &H400
    Private Const JOB_CONTROL_RESTART As Integer = 4
    Private Const JOB_CONTROL_DELETE As Integer = 5

    ' ------------------------------------------------------ queues and jobs

    ''' <summary>
    ''' A printer's state as Windows sees it, with the jobs waiting in it. Exists is False when Windows has
    ''' no such printer for this person or would not open it.
    ''' </summary>
    Public Shared Function GetQueue(printerName As String) As QueueState
        Dim state As New QueueState() With {.Name = If(printerName, "")}
        If String.IsNullOrWhiteSpace(printerName) Then Return state
        Dim h As IntPtr = IntPtr.Zero
        Dim buffer As IntPtr = IntPtr.Zero
        Dim jobs As IntPtr = IntPtr.Zero
        Try
            If Not OpenPrinter(printerName, h, IntPtr.Zero) Then Return state
            Dim needed As Integer = 0
            GetPrinter(h, 2, IntPtr.Zero, 0, needed)
            If needed <= 0 Then Return state
            buffer = Marshal.AllocHGlobal(needed)
            If Not GetPrinter(h, 2, buffer, needed, needed) Then Return state
            Dim info As PRINTER_INFO_2 = DirectCast(Marshal.PtrToStructure(buffer, GetType(PRINTER_INFO_2)), PRINTER_INFO_2)
            state.Exists = True
            state.Status = info.Status
            state.WorkOffline = (info.Attributes And PRINTER_ATTRIBUTE_WORK_OFFLINE) <> 0
            state.SpoolsWholeJobFirst = (info.Attributes And PRINTER_ATTRIBUTE_QUEUED) <> 0
            state.Driver = PtrText(info.pDriverName)
            state.Port = PtrText(info.pPortName)

            Dim returned As Integer = 0
            needed = 0
            EnumJobs(h, 0, 200, 2, IntPtr.Zero, 0, needed, returned)
            If needed > 0 Then
                jobs = Marshal.AllocHGlobal(needed)
                If EnumJobs(h, 0, 200, 2, jobs, needed, needed, returned) Then
                    Dim size As Integer = Marshal.SizeOf(GetType(JOB_INFO_2))
                    For i As Integer = 0 To returned - 1
                        Dim job As JOB_INFO_2 = DirectCast(Marshal.PtrToStructure(IntPtr.Add(jobs, i * size), GetType(JOB_INFO_2)), JOB_INFO_2)
                        state.Jobs.Add(New QueueJob() With {
                            .JobId = job.JobId,
                            .Document = PtrText(job.pDocument),
                            .Owner = PtrText(job.pUserName),
                            .Status = job.Status,
                            .StatusText = PtrText(job.pStatus),
                            .Submitted = ToLocal(job.Submitted),
                            .Pages = Math.Max(0, job.TotalPages),
                            .Bytes = CLng(job.Size) And &HFFFFFFFFL})
                    Next
                End If
            End If
        Catch
            ' Whatever was read up to here is returned.
        Finally
            If jobs <> IntPtr.Zero Then Marshal.FreeHGlobal(jobs)
            If buffer <> IntPtr.Zero Then Marshal.FreeHGlobal(buffer)
            If h <> IntPtr.Zero Then ClosePrinter(h)
        End Try
        Return state
    End Function

    ''' <summary>
    ''' Removes a job from a printer's queue. Returns False with the reason when Windows refuses,
    ''' which is what happens to a job that belongs to somebody else.
    ''' </summary>
    Public Shared Function DeleteJob(printerName As String, jobId As Integer, ByRef problem As String) As Boolean
        Return ControlJob(printerName, jobId, JOB_CONTROL_DELETE, problem)
    End Function

    ''' <summary>Tells Windows to send a job again from the start.</summary>
    Public Shared Function RestartJob(printerName As String, jobId As Integer, ByRef problem As String) As Boolean
        Return ControlJob(printerName, jobId, JOB_CONTROL_RESTART, problem)
    End Function

    Private Shared Function ControlJob(printerName As String, jobId As Integer, command As Integer, ByRef problem As String) As Boolean
        Dim h As IntPtr = IntPtr.Zero
        Try
            If Not OpenPrinter(printerName, h, IntPtr.Zero) Then
                problem = "Windows could not open the printer """ & printerName & """ (" & LastErrorText() & ")."
                Return False
            End If
            If Not SetJob(h, jobId, 0, IntPtr.Zero, command) Then
                Dim code As Integer = Marshal.GetLastWin32Error()
                problem = If(code = 5, "it belongs to another person; only they or an administrator can remove it", New Win32Exception(code).Message)
                Return False
            End If
            problem = ""
            Return True
        Catch ex As Exception
            problem = ex.Message
            Return False
        Finally
            If h <> IntPtr.Zero Then ClosePrinter(h)
        End Try
    End Function

    Private Shared Function ToLocal(t As SYSTEMTIME) As DateTime
        Try
            If t.wYear < 1990 Then Return DateTime.MinValue
            Return New DateTime(t.wYear, t.wMonth, t.wDay, t.wHour, t.wMinute, t.wSecond, DateTimeKind.Utc).ToLocalTime()
        Catch
            Return DateTime.MinValue
        End Try
    End Function

    ''' <summary>What a Windows port points at. IsTcpIp is False for anything that is not a "Standard TCP/IP" port.</summary>
    Public Shared Function PortTargetOf(portName As String) As PortTarget
        Dim target As New PortTarget()
        If String.IsNullOrWhiteSpace(portName) Then Return target
        Try
            Using key As Microsoft.Win32.RegistryKey = Microsoft.Win32.Registry.LocalMachine.OpenSubKey(
                "SYSTEM\CurrentControlSet\Control\Print\Monitors\Standard TCP/IP Port\Ports\" & portName)
                If key Is Nothing Then Return target
                target.IsTcpIp = True
                Dim host As String = TryCast(key.GetValue("HostName"), String)
                If String.IsNullOrWhiteSpace(host) Then host = TryCast(key.GetValue("IPAddress"), String)
                target.Host = If(host, "").Trim()
                target.Number = 9100
                Dim rawNumber As Object = key.GetValue("PortNumber")
                If rawNumber IsNot Nothing Then target.Number = Convert.ToInt32(rawNumber)
                Dim rawProtocol As Object = key.GetValue("Protocol")
                If rawProtocol IsNot Nothing Then target.IsRaw = Convert.ToInt32(rawProtocol) = 1
                Dim rawSnmp As Object = key.GetValue("SNMP Enabled")
                If rawSnmp IsNot Nothing Then target.SnmpEnabled = Convert.ToInt32(rawSnmp) <> 0
            End Using
        Catch
            ' Unreadable is treated as "not a network port PrintBill can describe".
        End Try
        Return target
    End Function

    ''' <summary>Driver and port of an installed printer.</summary>
    Public Class PrinterDetails
        Public Property Name As String = ""
        Public Property Driver As String = ""
        Public Property Port As String = ""
        ''' <summary>
        ''' True when the printer is set to "Start printing after last page is spooled".
        ''' Windows only knows a job's full page count once spooling has finished.
        ''' </summary>
        Public Property SpoolsWholeJobFirst As Boolean
    End Class

    ''' <summary>Names of the printers installed for this user. Empty if Windows cannot list them.</summary>
    Public Shared Function InstalledPrinters() As List(Of String)
        Dim result As New List(Of String)()
        Try
            For Each name As String In System.Drawing.Printing.PrinterSettings.InstalledPrinters
                result.Add(name)
            Next
            result.Sort(StringComparer.CurrentCultureIgnoreCase)
        Catch
        End Try
        Return result
    End Function

    ''' <summary>Looks up a printer's driver and port. Returns Nothing if the printer cannot be opened.</summary>
    Public Shared Function GetDetails(printerName As String) As PrinterDetails
        If String.IsNullOrWhiteSpace(printerName) Then Return Nothing
        Dim h As IntPtr = IntPtr.Zero
        Dim buffer As IntPtr = IntPtr.Zero
        Try
            If Not OpenPrinter(printerName, h, IntPtr.Zero) Then Return Nothing
            Dim needed As Integer = 0
            GetPrinter(h, 2, IntPtr.Zero, 0, needed)
            If needed <= 0 Then Return Nothing
            buffer = Marshal.AllocHGlobal(needed)
            If Not GetPrinter(h, 2, buffer, needed, needed) Then Return Nothing
            Dim info As PRINTER_INFO_2 = DirectCast(Marshal.PtrToStructure(buffer, GetType(PRINTER_INFO_2)), PRINTER_INFO_2)
            Return New PrinterDetails() With {
                .Name = printerName,
                .Driver = PtrText(info.pDriverName),
                .Port = PtrText(info.pPortName),
                .SpoolsWholeJobFirst = (info.Attributes And PRINTER_ATTRIBUTE_QUEUED) <> 0}
        Catch
            Return Nothing
        Finally
            If buffer <> IntPtr.Zero Then Marshal.FreeHGlobal(buffer)
            If h <> IntPtr.Zero Then ClosePrinter(h)
        End Try
    End Function

    ''' <summary>
    ''' Details of the job Windows is sending from the Billing Printer queue right now
    ''' (the one marked "printing", else the first in the queue). Nothing if there is none.
    ''' </summary>
    Public Shared Function ProbeJob(queueName As String) As WindowsJobInfo
        Dim h As IntPtr = IntPtr.Zero
        Dim buffer As IntPtr = IntPtr.Zero
        Try
            If Not OpenPrinter(queueName, h, IntPtr.Zero) Then Return Nothing
            Dim needed As Integer = 0
            Dim returned As Integer = 0
            EnumJobs(h, 0, 64, 2, IntPtr.Zero, 0, needed, returned)
            If needed <= 0 Then Return Nothing
            buffer = Marshal.AllocHGlobal(needed)
            If Not EnumJobs(h, 0, 64, 2, buffer, needed, needed, returned) OrElse returned <= 0 Then Return Nothing

            Dim size As Integer = Marshal.SizeOf(GetType(JOB_INFO_2))
            Dim chosen As JOB_INFO_2 = Nothing
            Dim found As Boolean = False
            For i As Integer = 0 To returned - 1
                Dim job As JOB_INFO_2 = DirectCast(Marshal.PtrToStructure(IntPtr.Add(buffer, i * size), GetType(JOB_INFO_2)), JOB_INFO_2)
                If Not found Then
                    chosen = job
                    found = True
                End If
                If (job.Status And JOB_STATUS_PRINTING) <> 0 Then
                    chosen = job
                    Exit For
                End If
            Next
            If Not found Then Return Nothing

            Dim info As New WindowsJobInfo() With {
                .JobId = chosen.JobId,
                .Document = PtrText(chosen.pDocument),
                .Owner = PtrText(chosen.pUserName),
                .Pages = Math.Max(0, chosen.TotalPages)}
            If chosen.pDevMode <> IntPtr.Zero AndAlso Marshal.ReadInt16(chosen.pDevMode, 68) >= DevModeMinSize Then
                Dim fields As Integer = Marshal.ReadInt32(chosen.pDevMode, OffsetDmFields)
                If (fields And DM_COPIES) <> 0 Then
                    Dim copies As Integer = Marshal.ReadInt16(chosen.pDevMode, OffsetDmCopies)
                    If copies >= 1 AndAlso copies <= 9999 Then info.Copies = copies
                End If
                If (fields And DM_COLOR) <> 0 Then
                    info.Color = Marshal.ReadInt16(chosen.pDevMode, OffsetDmColor) = DMCOLOR_COLOR
                End If
            End If
            Return info
        Catch
            Return Nothing
        Finally
            If buffer <> IntPtr.Zero Then Marshal.FreeHGlobal(buffer)
            If h <> IntPtr.Zero Then ClosePrinter(h)
        End Try
    End Function

    ''' <summary>
    ''' Releases a held job through an installed Windows printer, unchanged ("RAW" pass-through).
    ''' The printer must use the same driver the job was made with.
    ''' Throws IOException with a plain message on failure.
    ''' </summary>
    Public Shared Sub SendRaw(printerName As String, dataPath As String, documentName As String, progress As Action(Of Long, Long))
        SendRawJob(printerName, dataPath, documentName, progress)
    End Sub

    ''' <summary>As SendRaw, and returns the number Windows gave the job in that printer's queue.</summary>
    Public Shared Function SendRawJob(printerName As String, dataPath As String, documentName As String, progress As Action(Of Long, Long)) As Integer
        Dim total As Long = New FileInfo(dataPath).Length
        Dim h As IntPtr = IntPtr.Zero
        Dim docStarted As Boolean = False
        Dim pageStarted As Boolean = False
        Dim windowsJobId As Integer = 0
        Try
            If Not OpenPrinter(printerName, h, IntPtr.Zero) Then
                Throw New IOException("Windows could not open the printer """ & printerName & """ (" & LastErrorText() & ").")
            End If
            Dim doc As New DOC_INFO_1() With {
                .pDocName = If(String.IsNullOrWhiteSpace(documentName), "PrintBill job", documentName),
                .pOutputFile = Nothing,
                .pDatatype = "RAW"}
            windowsJobId = StartDocPrinter(h, 1, doc)
            If windowsJobId = 0 Then
                Throw New IOException("Windows would not start a job on """ & printerName & """ (" & LastErrorText() & ").")
            End If
            docStarted = True
            If Not StartPagePrinter(h) Then
                Throw New IOException("Windows would not start the job on """ & printerName & """ (" & LastErrorText() & ").")
            End If
            pageStarted = True

            Dim sent As Long = 0
            Using fs As New FileStream(dataPath, FileMode.Open, FileAccess.Read, FileShare.Read, 65536)
                Dim buffer(65535) As Byte
                Do
                    Dim n As Integer = fs.Read(buffer, 0, buffer.Length)
                    If n <= 0 Then Exit Do
                    Dim offset As Integer = 0
                    Do While offset < n
                        Dim chunk() As Byte = buffer
                        If offset > 0 Then
                            chunk = New Byte(n - offset - 1) {}
                            System.Buffer.BlockCopy(buffer, offset, chunk, 0, n - offset)
                        End If
                        Dim written As Integer = 0
                        If Not WritePrinter(h, chunk, n - offset, written) OrElse written <= 0 Then
                            Throw New IOException("Sending to """ & printerName & """ stopped after " & sent.ToString("N0") & " of " & total.ToString("N0") & " bytes (" & LastErrorText() & ").")
                        End If
                        offset += written
                        sent += written
                        If progress IsNot Nothing Then progress(sent, total)
                    Loop
                Loop
            End Using
        Catch ex As DllNotFoundException
            Throw New IOException("The Windows print system is not available on this computer.", ex)
        Finally
            If h <> IntPtr.Zero Then
                If pageStarted Then EndPagePrinter(h)
                If docStarted Then EndDocPrinter(h)
                ClosePrinter(h)
            End If
        End Try
        Return windowsJobId
    End Function

    Private Shared Function LastErrorText() As String
        Return New Win32Exception(Marshal.GetLastWin32Error()).Message
    End Function

    Private Shared Function PtrText(p As IntPtr) As String
        If p = IntPtr.Zero Then Return ""
        Return Marshal.PtrToStringUni(p)
    End Function

    ' ------------------------------------------------- printers to choose from

    ''' <summary>
    ''' The printers installed in Windows, each with its driver, port and (when Windows reaches it through a
    ''' plain network port) its address. With realOnly, entries that are not paper printers are left out.
    ''' </summary>
    Public Shared Function ListPrinters(billingQueueName As String, realOnly As Boolean) As List(Of RealPrinter)
        Dim result As New List(Of RealPrinter)()
        For Each name In InstalledPrinters()
            Dim printer As RealPrinter = Describe(name)
            If printer Is Nothing Then Continue For
            If String.Equals(name, billingQueueName, StringComparison.OrdinalIgnoreCase) Then Continue For
            If realOnly AndAlso Not PrinterChoice.LooksReal(printer.Name, printer.Driver, printer.Port, billingQueueName) Then Continue For
            result.Add(printer)
        Next
        Return result
    End Function

    ''' <summary>One installed printer with its driver, port and network address. Nothing when Windows has no such printer.</summary>
    Public Shared Function Describe(printerName As String) As RealPrinter
        Dim details As PrinterDetails = GetDetails(printerName)
        If details Is Nothing Then Return Nothing
        Dim printer As New RealPrinter() With {.Name = details.Name, .Driver = details.Driver, .Port = details.Port}
        Try
            ' A "Standard TCP/IP" port keeps the printer's address here.
            Using key As Microsoft.Win32.RegistryKey = Microsoft.Win32.Registry.LocalMachine.OpenSubKey(
                "SYSTEM\CurrentControlSet\Control\Print\Monitors\Standard TCP/IP Port\Ports\" & details.Port)
                If key IsNot Nothing Then
                    Dim host As String = TryCast(key.GetValue("HostName"), String)
                    If String.IsNullOrWhiteSpace(host) Then host = TryCast(key.GetValue("IPAddress"), String)
                    Dim portNumber As Integer = 9100
                    Dim rawNumber As Object = key.GetValue("PortNumber")
                    If rawNumber IsNot Nothing Then portNumber = Convert.ToInt32(rawNumber)
                    Dim protocol As Integer = 1
                    Dim rawProtocol As Object = key.GetValue("Protocol")
                    If rawProtocol IsNot Nothing Then protocol = Convert.ToInt32(rawProtocol)
                    If PrinterChoice.IsUsableAddress(host, portNumber, protocol = 1) Then
                        printer.Host = host.Trim()
                        printer.HostPort = portNumber
                    End If
                End If
            End Using
        Catch
            ' No address to be had: the printer is reached through its Windows entry instead.
        End Try
        Return printer
    End Function
End Class
