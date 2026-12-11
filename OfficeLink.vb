Option Strict On
Option Explicit On

Imports System
Imports System.IO
Imports System.Security.Cryptography
Imports System.Text

''' <summary>What the Print Log needs to show everyone's billing: handed to it by the running program.</summary>
Public Class OfficeLink
    ''' <summary>True when this PC has an office key.</summary>
    Public IsOn As Func(Of Boolean)
    ''' <summary>Everybody else's billing as last received.</summary>
    Public Load As Func(Of OfficeData)
    ''' <summary>One line on how up to date that is, or what is wrong.</summary>
    Public Status As Func(Of String)
    ''' <summary>Sends and receives now; the action given is called (on the window's thread) when that has finished.</summary>
    Public Refresh As Action(Of Action)
End Class

''' <summary>
''' Where a PC keeps its office key. It is kept once for the PC, so that everyone who signs in takes part
''' without typing it again, and is locked to this PC by Windows: the file is of no use copied elsewhere.
''' </summary>
Public NotInheritable Class OfficeKeyStore

    Private Sub New()
    End Sub

    Private Shared ReadOnly Entropy As Byte() = Encoding.UTF8.GetBytes("PrintBill office key v1")
    Private Const OwnSetting As String = "office_key"

    Public Shared ReadOnly Property PcPath As String
        Get
            Return Path.Combine(SettingsIo.PcDataDir, "office-key.dat")
        End Get
    End Property

    Private Shared Function Protect(text As String, scope As DataProtectionScope) As String
        Return Convert.ToBase64String(ProtectedData.Protect(Encoding.UTF8.GetBytes(text), Entropy, scope))
    End Function

    Private Shared Function Unprotect(stored As String, scope As DataProtectionScope) As String
        Try
            If String.IsNullOrWhiteSpace(stored) Then Return ""
            Return Encoding.UTF8.GetString(ProtectedData.Unprotect(Convert.FromBase64String(stored.Trim()), Entropy, scope))
        Catch
            Return ""
        End Try
    End Function

    ''' <summary>
    ''' The office key in use for this person: one they entered themselves when the PC's could not be written,
    ''' otherwise the PC's. Nothing when the PC does not take part.
    ''' </summary>
    Public Shared Function Load(store As Store) As OfficeKey
        Dim own As OfficeKey = OfficeKey.Parse(Unprotect(store.GetValue(OwnSetting), DataProtectionScope.CurrentUser))
        If own IsNot Nothing Then Return own
        Try
            If File.Exists(PcPath) Then Return OfficeKey.Parse(Unprotect(File.ReadAllText(PcPath), DataProtectionScope.LocalMachine))
        Catch
        End Try
        Return Nothing
    End Function

    ''' <summary>
    ''' Saves the key for everyone who uses this PC. Returns False when the PC's copy could not be written
    ''' (it belongs to another Windows user and the PC has not been opened up for everyone); the key is then
    ''' kept for this person only.
    ''' </summary>
    Public Shared Function Save(store As Store, key As OfficeKey) As Boolean
        Dim text As String = key.ToText()
        Try
            Directory.CreateDirectory(SettingsIo.PcDataDir)
            File.WriteAllText(PcPath, Protect(text, DataProtectionScope.LocalMachine))
            store.SetValue(OwnSetting, "")
            Return True
        Catch
            store.SetValue(OwnSetting, Protect(text, DataProtectionScope.CurrentUser))
            Return False
        End Try
    End Function

    ''' <summary>Takes this PC out of the office's billing. Returns False when the PC's copy could not be removed.</summary>
    Public Shared Function Clear(store As Store) As Boolean
        store.SetValue(OwnSetting, "")
        Try
            If File.Exists(PcPath) Then File.Delete(PcPath)
            Return True
        Catch
            Return False
        End Try
    End Function
End Class

''' <summary>What came of trying to use an office key on this PC.</summary>
Public Class OfficeApplyResult
    Public Property Ok As Boolean
    Public Property Message As String = ""
End Class

''' <summary>What the Office Billing window can ask the running program to do.</summary>
Public Class OfficeAdmin
    Public Key As Func(Of OfficeKey)
    Public Status As Func(Of String)
    Public Load As Func(Of OfficeData)
    ''' <summary>Tries the key against GitHub (reading and writing) and, when that works, saves it for this PC and starts using it.</summary>
    Public Apply As Func(Of OfficeKey, OfficeApplyResult)
    ''' <summary>Stops this PC taking part. Returns what to tell the person.</summary>
    Public Leave As Func(Of String)
    Public Refresh As Action(Of Action)
End Class
