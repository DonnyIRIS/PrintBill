Option Strict On
Option Explicit On

Imports System
Imports System.Diagnostics
Imports System.Runtime.InteropServices
Imports System.Security.Principal

''' <summary>
''' Finds out who is holding the port PrintBill wants to listen on, so that "the port is in use" can be said
''' in words a person can act on: another person signed in to this PC whose PrintBill started first, another
''' program, or a program that has already ended. Only asks Windows; changes nothing and never throws.
''' </summary>
Public NotInheritable Class PortOwner

    Private Sub New()
    End Sub

    <DllImport("iphlpapi.dll", SetLastError:=True)>
    Private Shared Function GetExtendedTcpTable(table As IntPtr, ByRef size As Integer, sort As Boolean, family As Integer, tableClass As Integer, reserved As Integer) As Integer
    End Function

    <DllImport("advapi32.dll", SetLastError:=True)>
    Private Shared Function OpenProcessToken(process As IntPtr, access As Integer, ByRef token As IntPtr) As Boolean
    End Function

    <DllImport("kernel32.dll")>
    Private Shared Function CloseHandle(handle As IntPtr) As Boolean
    End Function

    <DllImport("wtsapi32.dll", SetLastError:=True, CharSet:=CharSet.Unicode, EntryPoint:="WTSQuerySessionInformationW")>
    Private Shared Function WTSQuerySessionInformation(server As IntPtr, sessionId As Integer, infoClass As Integer, ByRef buffer As IntPtr, ByRef bytes As Integer) As Boolean
    End Function

    <DllImport("wtsapi32.dll")>
    Private Shared Sub WTSFreeMemory(memory As IntPtr)
    End Sub

    <DllImport("wtsapi32.dll", SetLastError:=True, CharSet:=CharSet.Unicode, EntryPoint:="WTSEnumerateProcessesW")>
    Private Shared Function WTSEnumerateProcesses(server As IntPtr, reserved As Integer, version As Integer, ByRef info As IntPtr, ByRef count As Integer) As Boolean
    End Function

    ''' <summary>One row of Windows' list of processes with who each belongs to.</summary>
    <StructLayout(LayoutKind.Sequential)>
    Private Structure SessionProcess
        Public SessionId As Integer
        Public ProcessId As Integer
        Public ProcessName As IntPtr
        Public UserSid As IntPtr
    End Structure

    Private Const AddressFamilyIPv4 As Integer = 2
    Private Const ListenersWithOwner As Integer = 3     ' TCP_TABLE_OWNER_PID_LISTENER
    Private Const RowBytes As Integer = 24              ' state, local address, local port, remote address, remote port, owning process
    Private Const TokenQuery As Integer = &H8
    Private Const WtsUserName As Integer = 5

    ''' <summary>Who is listening on the port on this PC; Nothing when nobody is, or Windows would not say.</summary>
    Public Shared Function Find(port As Integer) As PortHolderInfo
        Try
            Dim processId As Integer = ListeningProcess(port)
            If processId <= 0 Then Return Nothing
            Dim info As New PortHolderInfo() With {.ProcessId = processId}
            Dim mySession As Integer = -1
            Try
                mySession = Process.GetCurrentProcess().SessionId
            Catch
            End Try
            Try
                Using p As Process = Process.GetProcessById(processId)
                    info.ProcessName = p.ProcessName
                    info.SessionId = p.SessionId
                    info.UserName = OwnerOf(p)
                End Using
            Catch
                ' No such process any more: the port is held by something that has ended.
                Return info
            End Try
            ' Another person's process does not let itself be asked; Windows' own list says whose it is (to an
            ' administrator), and failing that, whoever is signed in to the session it runs in.
            If info.UserName.Length = 0 Then info.UserName = OwnerFromList(processId)
            If info.UserName.Length = 0 AndAlso info.SessionId >= 0 Then info.UserName = SessionUser(info.SessionId)
            info.SamePerson = If(info.UserName.Length > 0,
                                 String.Equals(info.UserName, Environment.UserName, StringComparison.OrdinalIgnoreCase),
                                 info.SessionId = mySession)
            Return info
        Catch
            Return Nothing
        End Try
    End Function

    ''' <summary>The process listening on the port (IPv4, this PC or every address); 0 when none.</summary>
    Private Shared Function ListeningProcess(port As Integer) As Integer
        Dim size As Integer = 0
        GetExtendedTcpTable(IntPtr.Zero, size, False, AddressFamilyIPv4, ListenersWithOwner, 0)
        If size <= 0 Then Return 0
        ' The table can grow between the two calls; ask with room to spare.
        size += 4096
        Dim buffer As IntPtr = Marshal.AllocHGlobal(size)
        Try
            If GetExtendedTcpTable(buffer, size, False, AddressFamilyIPv4, ListenersWithOwner, 0) <> 0 Then Return 0
            Dim rows As Integer = Marshal.ReadInt32(buffer, 0)
            For i As Integer = 0 To rows - 1
                Dim offset As Integer = 4 + i * RowBytes
                If offset + RowBytes > size Then Exit For
                ' The port is kept in network order in the low two bytes.
                Dim rawPort As Integer = Marshal.ReadInt32(buffer, offset + 8)
                Dim localPort As Integer = ((rawPort And &HFF) << 8) Or ((rawPort >> 8) And &HFF)
                If localPort = port Then Return Marshal.ReadInt32(buffer, offset + 20)
            Next
            Return 0
        Finally
            Marshal.FreeHGlobal(buffer)
        End Try
    End Function

    ''' <summary>The account a process runs as, without its domain; "" when Windows will not say (another person's process).</summary>
    Private Shared Function OwnerOf(p As Process) As String
        Dim token As IntPtr = IntPtr.Zero
        Try
            If Not OpenProcessToken(p.Handle, TokenQuery, token) Then Return ""
            Using identity As New WindowsIdentity(token)
                Return WithoutDomain(identity.Name)
            End Using
        Catch
            Return ""
        Finally
            If token <> IntPtr.Zero Then CloseHandle(token)
        End Try
    End Function

    ''' <summary>The account a process runs as according to Windows' list of processes; "" when it is not in the list or has no name there.</summary>
    Private Shared Function OwnerFromList(processId As Integer) As String
        Dim buffer As IntPtr = IntPtr.Zero
        Dim count As Integer = 0
        Try
            If Not WTSEnumerateProcesses(IntPtr.Zero, 0, 1, buffer, count) OrElse buffer = IntPtr.Zero Then Return ""
            Dim size As Integer = Marshal.SizeOf(GetType(SessionProcess))
            For i As Integer = 0 To count - 1
                Dim row As SessionProcess = DirectCast(Marshal.PtrToStructure(IntPtr.Add(buffer, i * size), GetType(SessionProcess)), SessionProcess)
                If row.ProcessId <> processId Then Continue For
                If row.UserSid = IntPtr.Zero Then Return ""
                Dim account As NTAccount = TryCast(New SecurityIdentifier(row.UserSid).Translate(GetType(NTAccount)), NTAccount)
                Return If(account Is Nothing, "", WithoutDomain(account.Value))
            Next
            Return ""
        Catch
            Return ""
        Finally
            If buffer <> IntPtr.Zero Then WTSFreeMemory(buffer)
        End Try
    End Function

    ''' <summary>Who is signed in to a Windows session; "" when Windows will not say.</summary>
    Private Shared Function SessionUser(sessionId As Integer) As String
        Dim buffer As IntPtr = IntPtr.Zero
        Dim bytes As Integer = 0
        Try
            If Not WTSQuerySessionInformation(IntPtr.Zero, sessionId, WtsUserName, buffer, bytes) OrElse buffer = IntPtr.Zero Then Return ""
            Return If(Marshal.PtrToStringUni(buffer), "").Trim()
        Catch
            Return ""
        Finally
            If buffer <> IntPtr.Zero Then WTSFreeMemory(buffer)
        End Try
    End Function

    Private Shared Function WithoutDomain(name As String) As String
        Dim text As String = If(name, "")
        Dim slash As Integer = text.LastIndexOf("\"c)
        Return If(slash >= 0, text.Substring(slash + 1), text)
    End Function
End Class
