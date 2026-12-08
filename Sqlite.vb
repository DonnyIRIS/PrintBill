Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Runtime.InteropServices

''' <summary>
''' Minimal wrapper over the SQLite engine that ships with Windows 10/11 (winsqlite3.dll).
''' Produces a standard SQLite database file.
''' </summary>
Public NotInheritable Class SqliteDb
    Implements IDisposable

#If LINUXTEST Then
    Private Const SqliteLib As String = "sqlite3"
#Else
    Private Const SqliteLib As String = "winsqlite3"
#End If

    Private Const SQLITE_OK As Integer = 0
    Private Const SQLITE_ROW As Integer = 100
    Private Const SQLITE_DONE As Integer = 101
    Private Const SQLITE_INTEGER As Integer = 1
    Private Const SQLITE_FLOAT As Integer = 2
    Private Const SQLITE_TEXT As Integer = 3
    Private Const SQLITE_NULL As Integer = 5
    Private Shared ReadOnly Transient As IntPtr = New IntPtr(-1)

    <DllImport(SqliteLib, CharSet:=CharSet.Unicode)>
    Private Shared Function sqlite3_open16(<MarshalAs(UnmanagedType.LPWStr)> filename As String, ByRef db As IntPtr) As Integer
    End Function
    <DllImport(SqliteLib)>
    Private Shared Function sqlite3_close(db As IntPtr) As Integer
    End Function
    <DllImport(SqliteLib)>
    Private Shared Function sqlite3_busy_timeout(db As IntPtr, ms As Integer) As Integer
    End Function
    <DllImport(SqliteLib, CharSet:=CharSet.Unicode)>
    Private Shared Function sqlite3_prepare16_v2(db As IntPtr, <MarshalAs(UnmanagedType.LPWStr)> sql As String, nByte As Integer, ByRef stmt As IntPtr, ByRef tail As IntPtr) As Integer
    End Function
    <DllImport(SqliteLib)>
    Private Shared Function sqlite3_step(stmt As IntPtr) As Integer
    End Function
    <DllImport(SqliteLib)>
    Private Shared Function sqlite3_finalize(stmt As IntPtr) As Integer
    End Function
    <DllImport(SqliteLib)>
    Private Shared Function sqlite3_errmsg16(db As IntPtr) As IntPtr
    End Function
    <DllImport(SqliteLib)>
    Private Shared Function sqlite3_last_insert_rowid(db As IntPtr) As Long
    End Function
    <DllImport(SqliteLib)>
    Private Shared Function sqlite3_bind_null(stmt As IntPtr, index As Integer) As Integer
    End Function
    <DllImport(SqliteLib)>
    Private Shared Function sqlite3_bind_int64(stmt As IntPtr, index As Integer, value As Long) As Integer
    End Function
    <DllImport(SqliteLib)>
    Private Shared Function sqlite3_bind_double(stmt As IntPtr, index As Integer, value As Double) As Integer
    End Function
    <DllImport(SqliteLib, CharSet:=CharSet.Unicode)>
    Private Shared Function sqlite3_bind_text16(stmt As IntPtr, index As Integer, <MarshalAs(UnmanagedType.LPWStr)> value As String, nBytes As Integer, destructor As IntPtr) As Integer
    End Function
    <DllImport(SqliteLib)>
    Private Shared Function sqlite3_column_count(stmt As IntPtr) As Integer
    End Function
    <DllImport(SqliteLib)>
    Private Shared Function sqlite3_column_type(stmt As IntPtr, col As Integer) As Integer
    End Function
    <DllImport(SqliteLib)>
    Private Shared Function sqlite3_column_name16(stmt As IntPtr, col As Integer) As IntPtr
    End Function
    <DllImport(SqliteLib)>
    Private Shared Function sqlite3_column_int64(stmt As IntPtr, col As Integer) As Long
    End Function
    <DllImport(SqliteLib)>
    Private Shared Function sqlite3_column_double(stmt As IntPtr, col As Integer) As Double
    End Function
    <DllImport(SqliteLib)>
    Private Shared Function sqlite3_column_text16(stmt As IntPtr, col As Integer) As IntPtr
    End Function

    Private _db As IntPtr = IntPtr.Zero
    Private ReadOnly _sync As New Object()

    Public Sub New(path As String)
        Dim rc As Integer
        Try
            rc = sqlite3_open16(path, _db)
        Catch ex As DllNotFoundException
            Throw New InvalidOperationException("The Windows SQLite component (winsqlite3.dll) was not found. PrintBill needs Windows 10 or Windows 11.", ex)
        End Try
        If rc <> SQLITE_OK Then
            Dim msg As String = LastError()
            If _db <> IntPtr.Zero Then
                sqlite3_close(_db)
                _db = IntPtr.Zero
            End If
            Throw New InvalidOperationException("Could not open the database " & path & ": " & msg)
        End If
        sqlite3_busy_timeout(_db, 5000)
    End Sub

    Public ReadOnly Property LastInsertRowId As Long
        Get
            Return sqlite3_last_insert_rowid(_db)
        End Get
    End Property

    ''' <summary>Runs a statement that returns no rows. Use ? placeholders for values.</summary>
    Public Sub Exec(sql As String, ParamArray args() As Object)
        Query(sql, args)
    End Sub

    ''' <summary>Runs a statement and returns its rows. Values are Long, Double, String or Nothing.</summary>
    Public Function Query(sql As String, ParamArray args() As Object) As List(Of Dictionary(Of String, Object))
        Dim rows As New List(Of Dictionary(Of String, Object))()
        SyncLock _sync
            If _db = IntPtr.Zero Then Throw New ObjectDisposedException("SqliteDb")
            Dim stmt As IntPtr = IntPtr.Zero
            Dim tail As IntPtr = IntPtr.Zero
            If sqlite3_prepare16_v2(_db, sql, -1, stmt, tail) <> SQLITE_OK Then
                Throw New InvalidOperationException("Database error: " & LastError())
            End If
            Try
                If args IsNot Nothing Then
                    For i As Integer = 0 To args.Length - 1
                        Bind(stmt, i + 1, args(i))
                    Next
                End If
                Dim names() As String = Nothing
                Do
                    Dim rc As Integer = sqlite3_step(stmt)
                    If rc = SQLITE_DONE Then Exit Do
                    If rc <> SQLITE_ROW Then Throw New InvalidOperationException("Database error: " & LastError())
                    Dim count As Integer = sqlite3_column_count(stmt)
                    If names Is Nothing Then
                        names = New String(count - 1) {}
                        For c As Integer = 0 To count - 1
                            names(c) = PtrToString(sqlite3_column_name16(stmt, c))
                        Next
                    End If
                    Dim row As New Dictionary(Of String, Object)(StringComparer.OrdinalIgnoreCase)
                    For c As Integer = 0 To count - 1
                        Select Case sqlite3_column_type(stmt, c)
                            Case SQLITE_INTEGER
                                row(names(c)) = sqlite3_column_int64(stmt, c)
                            Case SQLITE_FLOAT
                                row(names(c)) = sqlite3_column_double(stmt, c)
                            Case SQLITE_NULL
                                row(names(c)) = Nothing
                            Case Else
                                row(names(c)) = PtrToString(sqlite3_column_text16(stmt, c))
                        End Select
                    Next
                    rows.Add(row)
                Loop
            Finally
                sqlite3_finalize(stmt)
            End Try
        End SyncLock
        Return rows
    End Function

    Private Sub Bind(stmt As IntPtr, index As Integer, value As Object)
        Dim rc As Integer
        If value Is Nothing OrElse TypeOf value Is DBNull Then
            rc = sqlite3_bind_null(stmt, index)
        ElseIf TypeOf value Is String Then
            rc = sqlite3_bind_text16(stmt, index, DirectCast(value, String), -1, Transient)
        ElseIf TypeOf value Is Boolean Then
            rc = sqlite3_bind_int64(stmt, index, If(DirectCast(value, Boolean), 1L, 0L))
        ElseIf TypeOf value Is Integer OrElse TypeOf value Is Long OrElse TypeOf value Is Short OrElse TypeOf value Is Byte Then
            rc = sqlite3_bind_int64(stmt, index, Convert.ToInt64(value, CultureInfo.InvariantCulture))
        ElseIf TypeOf value Is Double OrElse TypeOf value Is Single OrElse TypeOf value Is Decimal Then
            rc = sqlite3_bind_double(stmt, index, Convert.ToDouble(value, CultureInfo.InvariantCulture))
        ElseIf TypeOf value Is DateTime Then
            rc = sqlite3_bind_text16(stmt, index, DirectCast(value, DateTime).ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture), -1, Transient)
        Else
            rc = sqlite3_bind_text16(stmt, index, Convert.ToString(value, CultureInfo.InvariantCulture), -1, Transient)
        End If
        If rc <> SQLITE_OK Then Throw New InvalidOperationException("Database error: " & LastError())
    End Sub

    Private Function LastError() As String
        If _db = IntPtr.Zero Then Return "unknown error"
        Return PtrToString(sqlite3_errmsg16(_db))
    End Function

    Private Shared Function PtrToString(p As IntPtr) As String
        If p = IntPtr.Zero Then Return ""
        Return Marshal.PtrToStringUni(p)
    End Function

    Public Sub Dispose() Implements IDisposable.Dispose
        SyncLock _sync
            If _db <> IntPtr.Zero Then
                sqlite3_close(_db)
                _db = IntPtr.Zero
            End If
        End SyncLock
    End Sub
End Class
