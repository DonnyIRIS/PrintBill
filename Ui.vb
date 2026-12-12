Option Strict On
Option Explicit On

Imports System
Imports System.Drawing
Imports System.Reflection
Imports System.Windows.Forms

''' <summary>Shared look-and-feel helpers for the windows.</summary>
Public Module Ui
    Private _icon As Icon

    Public ReadOnly Property VersionText As String
        Get
            Return Assembly.GetExecutingAssembly().GetName().Version.ToString(3)
        End Get
    End Property

    Public ReadOnly Property Title As String
        Get
            Return "PrintBill v" & VersionText & " — By Don Coulson"
        End Get
    End Property

    ''' <summary>The program's own icon (from the exe), with a safe fallback.</summary>
    Public Function AppIcon() As Icon
        If _icon Is Nothing Then
            Try
                _icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath)
            Catch
            End Try
            If _icon Is Nothing Then _icon = SystemIcons.Application
        End If
        Return _icon
    End Function

    ''' <summary>Standard font, icon and DPI scaling. Call first in a form's constructor.</summary>
    Public Sub Prepare(f As Form)
        f.Font = SystemFonts.MessageBoxFont
        f.AutoScaleDimensions = New SizeF(96.0F, 96.0F)
        f.AutoScaleMode = AutoScaleMode.Dpi
        f.Icon = AppIcon()
        AddHandler f.Disposed, AddressOf GiveBackFont
    End Sub

    ''' <summary>
    ''' A window that something looked at through Windows' accessibility (a screen reader, a remote-support or
    ''' typing tool) is kept in memory by Windows after it has closed, for as long as PrintBill runs. On its own it
    ''' would keep the font handle it was drawn with, one for every billing prompt answered, and Windows gives a
    ''' program only 10,000 such handles. So a window gives its font handle back the moment it closes.
    ''' (Seen in the Windows checks: 20 prompts answered through the accessibility route left 20 handles behind.)
    ''' </summary>
    Private Sub GiveBackFont(sender As Object, e As EventArgs)
        Try
            Dim closed As Form = TryCast(sender, Form)
            If closed IsNot Nothing Then closed.Font = Nothing
        Catch
            ' Only a tidy-up: the window is closed either way.
        End Try
    End Sub

    Public Function Money(amount As Decimal) As String
        Return amount.ToString("C2")
    End Function

    ''' <summary>A per-page price: two decimals normally, more only when the price needs them.</summary>
    Public Function Price(amount As Decimal) As String
        If Decimal.Round(amount, 2) = amount Then Return amount.ToString("C2")
        If Decimal.Round(amount, 3) = amount Then Return amount.ToString("C3")
        Return amount.ToString("C4")
    End Function

    Public Function MakeLabel(text As String, Optional bold As Boolean = False) As Label
        Dim l As New Label() With {
            .Text = text,
            .AutoSize = True,
            .Anchor = AnchorStyles.Left,
            .Margin = New Padding(3, 6, 8, 6)}
        If bold Then l.Font = New Font(SystemFonts.MessageBoxFont, FontStyle.Bold)
        Return l
    End Function

    ''' <summary>A grey explanatory line that wraps at the given width.</summary>
    Public Function MakeHint(text As String, wrapWidth As Integer) As Label
        Return New Label() With {
            .Text = text,
            .AutoSize = True,
            .MaximumSize = New Size(wrapWidth, 0),
            .ForeColor = SystemColors.GrayText,
            .Margin = New Padding(3, 0, 3, 8)}
    End Function

    ''' <summary>A table that sizes itself to its contents: the building block of every dialog.</summary>
    Public Function MakeTable(columns As Integer) As TableLayoutPanel
        Dim t As New TableLayoutPanel() With {
            .ColumnCount = columns,
            .AutoSize = True,
            .AutoSizeMode = AutoSizeMode.GrowAndShrink,
            .Margin = New Padding(0)}
        For i As Integer = 1 To columns
            t.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
        Next
        Return t
    End Function

    ''' <summary>A left-to-right strip of controls that sizes itself to its contents.</summary>
    Public Function MakeFlow(ParamArray controls() As Control) As FlowLayoutPanel
        Dim f As New FlowLayoutPanel() With {
            .AutoSize = True,
            .AutoSizeMode = AutoSizeMode.GrowAndShrink,
            .WrapContents = False,
            .Margin = New Padding(0)}
        f.Controls.AddRange(controls)
        Return f
    End Function

    Public Function MakeButton(text As String) As Button
        Return New Button() With {
            .Text = text,
            .AutoSize = True,
            .AutoSizeMode = AutoSizeMode.GrowAndShrink,
            .Padding = New Padding(10, 3, 10, 3),
            .Margin = New Padding(3, 3, 6, 3)}
    End Function

    Public Sub Info(owner As IWin32Window, text As String)
        MessageBox.Show(owner, text, "PrintBill", MessageBoxButtons.OK, MessageBoxIcon.Information)
    End Sub

    Public Sub Warn(owner As IWin32Window, text As String)
        MessageBox.Show(owner, text, "PrintBill", MessageBoxButtons.OK, MessageBoxIcon.Warning)
    End Sub

    Public Function Confirm(owner As IWin32Window, text As String) As Boolean
        Return MessageBox.Show(owner, text, "PrintBill", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) = DialogResult.Yes
    End Function

    ''' <summary>
    ''' Asks for one line of text. Returns what was typed (trimmed, possibly "") or Nothing when cancelled.
    ''' </summary>
    Public Function AskText(owner As IWin32Window, title As String, prompt As String, hint As String, initial As String, maxLength As Integer) As String
        Using f As New Form()
            f.SuspendLayout()
            Prepare(f)
            f.Text = title
            f.FormBorderStyle = FormBorderStyle.FixedDialog
            f.MaximizeBox = False
            f.MinimizeBox = False
            f.ShowInTaskbar = False
            f.StartPosition = FormStartPosition.CenterParent
            f.AutoSize = True
            f.AutoSizeMode = AutoSizeMode.GrowAndShrink

            Dim root As TableLayoutPanel = MakeTable(1)
            root.Padding = New Padding(14)
            root.Location = New Point(0, 0)
            Dim promptLabel As Label = MakeLabel(prompt)
            promptLabel.UseMnemonic = False
            promptLabel.MaximumSize = New Size(380, 0)
            root.Controls.Add(promptLabel, 0, 0)
            Dim box As New TextBox() With {.Width = 380, .MaxLength = maxLength, .Text = If(initial, ""), .Margin = New Padding(3, 2, 3, 6)}
            root.Controls.Add(box, 0, 1)
            If Not String.IsNullOrEmpty(hint) Then
                Dim hintLabel As Label = MakeHint(hint, 380)
                hintLabel.UseMnemonic = False
                root.Controls.Add(hintLabel, 0, 2)
            End If
            Dim ok As Button = MakeButton("OK")
            Dim cancel As Button = MakeButton("Cancel")
            ok.DialogResult = DialogResult.OK
            cancel.DialogResult = DialogResult.Cancel
            Dim buttons As FlowLayoutPanel = MakeFlow(ok, cancel)
            buttons.Anchor = AnchorStyles.Right
            buttons.Margin = New Padding(0, 6, 0, 0)
            root.Controls.Add(buttons, 0, 3)
            f.Controls.Add(root)
            f.AcceptButton = ok
            f.CancelButton = cancel
            f.ResumeLayout(False)
            f.PerformLayout()
            box.SelectAll()

            If f.ShowDialog(owner) <> DialogResult.OK Then Return Nothing
            Return box.Text.Trim()
        End Using
    End Function
End Module
