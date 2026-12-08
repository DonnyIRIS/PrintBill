Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Text
Imports System.Text.RegularExpressions

''' <summary>
''' Reads a captured print job and works out what it can: printer language, printed sides,
''' copies, and whether the job was sent in color or black-and-white mode.
''' Understands PJL job headers, PCL 6 (PCL XL), PCL 5, PostScript and Epson ESC/P-R.
''' Never changes the data and never throws: anything it cannot read is reported as unknown.
''' </summary>
Public NotInheritable Class JobAnalyzer

    Private Sub New()
    End Sub

    Public Shared Function Analyze(path As String) As JobAnalysis
        Dim a As New JobAnalysis()
        Try
            Using fs As New FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 4096)
                Dim w As New Walker(New ByteReader(fs), a)
                w.Run()
            End Using
        Catch
            ' An unreadable job is simply "unknown": the prompt falls back to the Windows count.
            a.Pages = 0
        End Try
        Return a
    End Function

    ' ------------------------------------------------------------------ reader

    Private NotInheritable Class ByteReader
        Private ReadOnly _s As Stream
        Private ReadOnly _buf(65535) As Byte
        Private _pos As Integer
        Private _len As Integer
        Private _bufStart As Long

        Public Sub New(s As Stream)
            _s = s
        End Sub

        Public ReadOnly Property Position As Long
            Get
                Return _bufStart + _pos
            End Get
        End Property

        Private Function Fill() As Boolean
            _bufStart += _len
            _pos = 0
            _len = _s.Read(_buf, 0, _buf.Length)
            Return _len > 0
        End Function

        ''' <summary>Next byte, or -1 at the end of the data.</summary>
        Public Function Read() As Integer
            If _pos >= _len AndAlso Not Fill() Then Return -1
            Dim b As Integer = _buf(_pos)
            _pos += 1
            Return b
        End Function

        Public Function Peek() As Integer
            If _pos >= _len AndAlso Not Fill() Then Return -1
            Return _buf(_pos)
        End Function

        Public Sub Seek(p As Long)
            If p < 0 Then p = 0
            If p >= _bufStart AndAlso p <= _bufStart + _len Then
                _pos = CInt(p - _bufStart)
            Else
                If p > _s.Length Then p = _s.Length
                _s.Position = p
                _bufStart = p
                _len = 0
                _pos = 0
            End If
        End Sub

        Public Sub Skip(n As Long)
            If n > 0 Then Seek(Position + n)
        End Sub

        ''' <summary>Looks ahead up to n bytes without moving.</summary>
        Public Function PeekBytes(n As Integer) As Byte()
            Dim start As Long = Position
            Dim result As New List(Of Byte)(n)
            For i As Integer = 1 To n
                Dim b As Integer = Read()
                If b < 0 Then Exit For
                result.Add(CByte(b))
            Next
            Seek(start)
            Return result.ToArray()
        End Function

        ''' <summary>True when the upcoming bytes equal the given ASCII text (letters match in either case).</summary>
        Public Function MatchText(text As String) As Boolean
            Dim ahead() As Byte = PeekBytes(text.Length)
            If ahead.Length < text.Length Then Return False
            For i As Integer = 0 To text.Length - 1
                Dim c As Char = Char.ToUpperInvariant(ChrW(ahead(i)))
                If c <> Char.ToUpperInvariant(text(i)) Then Return False
            Next
            Return True
        End Function

        ''' <summary>Reads to the end of the line (LF), dropping CR. Long lines are cut at maxLen characters.</summary>
        Public Function ReadLine(maxLen As Integer) As String
            Dim sb As New StringBuilder()
            Do
                Dim b As Integer = Read()
                If b < 0 OrElse b = 10 Then Exit Do
                If b = 13 Then Continue Do
                If sb.Length < maxLen Then sb.Append(ChrW(b))
            Loop
            Return sb.ToString()
        End Function
    End Class

    ' ------------------------------------------------------------------ walker

    Private NotInheritable Class Walker
        Private Const ESC As Integer = 27
        Private Const UelTail As String = "%-12345X"

        Private ReadOnly _r As ByteReader
        Private ReadOnly _a As JobAnalysis

        Private _pages As Long
        Private _unreliable As Boolean
        Private _languageCopiesApplied As Boolean
        Private _pjlCopies As Integer = 1
        Private _pjlHint As Boolean?
        Private _xlSeen As Boolean
        Private _xlColor As Boolean
        Private _psGray As Boolean
        Private _epsonSeen As Boolean
        Private _epsonColor As Boolean

        Public Sub New(r As ByteReader, a As JobAnalysis)
            _r = r
            _a = a
        End Sub

        Public Sub Run()
            Dim lang As String = ""
            Do
                Dim startPos As Long = _r.Position
                Dim b As Integer = _r.Peek()
                If b < 0 Then Exit Do

                If b = ESC AndAlso IsUel() Then
                    _r.Skip(1 + UelTail.Length)
                    lang = ""
                ElseIf b = 13 OrElse b = 10 OrElse b = 0 Then
                    _r.Read()
                ElseIf _r.MatchText("@PJL") Then
                    lang = ParsePjl()
                Else
                    If lang.Length = 0 Then lang = Sniff()
                    If lang = "EPSON" Then
                        SetLanguage("Epson ESC/P-R")
                        WalkEpson()
                    ElseIf lang.StartsWith("PCLXL", StringComparison.Ordinal) Then
                        SetLanguage("PCL 6")
                        WalkPclXl()
                    ElseIf lang.StartsWith("PCL", StringComparison.Ordinal) Then
                        SetLanguage("PCL 5")
                        WalkPcl5()
                    ElseIf lang.StartsWith("POSTSCRIPT", StringComparison.Ordinal) OrElse lang = "PS" Then
                        SetLanguage("PostScript")
                        WalkPostScript()
                    Else
                        ' A language this program cannot read: the page count is unknown.
                        _unreliable = True
                        SkipToUel()
                    End If
                    lang = ""
                End If

                ' Always move forward, whatever the data looks like.
                If _r.Position = startPos Then _r.Read()
            Loop

            _a.Pages = If(_unreliable, 0, CInt(Math.Min(_pages, 1000000L)))
            _a.Copies = If(_languageCopiesApplied, 1, Math.Max(1, _pjlCopies))
            If _pjlHint.HasValue Then
                _a.ColorHint = _pjlHint
            ElseIf _xlSeen Then
                _a.ColorHint = _xlColor
            ElseIf _epsonSeen Then
                _a.ColorHint = _epsonColor
            ElseIf _psGray Then
                _a.ColorHint = False
            End If
        End Sub

        Private Sub SetLanguage(name As String)
            If _a.Language = "Unknown" Then _a.Language = name
        End Sub

        Private Function IsUel() As Boolean
            Dim ahead() As Byte = _r.PeekBytes(1 + UelTail.Length)
            If ahead.Length < 1 + UelTail.Length OrElse ahead(0) <> ESC Then Return False
            For i As Integer = 0 To UelTail.Length - 1
                If ahead(i + 1) <> AscW(UelTail(i)) Then Return False
            Next
            Return True
        End Function

        ''' <summary>Moves to the next "universal exit" marker (or the end) without interpreting anything.</summary>
        Private Sub SkipToUel()
            Do
                Dim b As Integer = _r.Peek()
                If b < 0 Then Exit Do
                If b = ESC AndAlso IsUel() Then Exit Do
                _r.Read()
            Loop
        End Sub

        Private Function Sniff() As String
            Dim ahead() As Byte = _r.PeekBytes(64)
            If ahead.Length = 0 Then Return ""
            Dim text As String = Encoding.ASCII.GetString(ahead)
            Dim trimmed As String = text.TrimStart(ChrW(4), " "c, ControlChars.Tab, ControlChars.Cr, ControlChars.Lf)
            If trimmed.StartsWith("%!", StringComparison.Ordinal) Then Return "POSTSCRIPT"
            If text.IndexOf(" HP-PCL XL", StringComparison.Ordinal) >= 0 AndAlso (text(0) = ")"c OrElse text(0) = "("c OrElse text(0) = "'"c) Then Return "PCLXL"
            ' Epson drivers put an EJL header and "remote mode" blocks ahead of the page data.
            If text.IndexOf("@EJL", StringComparison.Ordinal) >= 0 OrElse text.IndexOf("REMOTE1", StringComparison.Ordinal) >= 0 OrElse
               text.IndexOf("ESCPR", StringComparison.Ordinal) >= 0 Then Return "EPSON"
            ' PCL 5 without a job header starts with a printer reset (ESC E). An escape character on
            ' its own proves nothing - many printer languages start with one - so anything else is
            ' reported as unknown instead of being counted as if it were PCL 5.
            If ahead.Length >= 2 AndAlso ahead(0) = ESC AndAlso ahead(1) = AscW("E"c) Then Return "PCL"
            Return ""
        End Function

        ' -------------------------------------------------------------- PJL

        Private Shared ReadOnly EnterRx As New Regex("ENTER\s+LANGUAGE\s*=\s*([A-Z0-9_\-]+)", RegexOptions.IgnoreCase)
        Private Shared ReadOnly SetRx As New Regex("^@PJL\s+(?:SET|DEFAULT)\s+([A-Z0-9_]+)\s*=\s*(.*)$", RegexOptions.IgnoreCase)
        Private Shared ReadOnly JobNameRx As New Regex("^@PJL\s+JOB\b.*?\bNAME\s*=\s*""([^""]*)""", RegexOptions.IgnoreCase)

        ''' <summary>Reads the job-header lines. Returns the language named by ENTER LANGUAGE, or "".</summary>
        Private Function ParsePjl() As String
            Do While _r.MatchText("@PJL")
                Dim line As String = _r.ReadLine(1024).Trim()
                Dim m As Match = EnterRx.Match(line)
                If m.Success Then Return m.Groups(1).Value.ToUpperInvariant()

                m = SetRx.Match(line)
                If m.Success Then
                    ApplyPjlSetting(m.Groups(1).Value.ToUpperInvariant(), m.Groups(2).Value.Trim().Trim(""""c).Trim())
                Else
                    m = JobNameRx.Match(line)
                    If m.Success AndAlso _a.JobName.Length = 0 Then _a.JobName = m.Groups(1).Value.Trim()
                End If

                ' Blank lines between header lines.
                Do While _r.Peek() = 13 OrElse _r.Peek() = 10
                    _r.Read()
                Loop
            Loop
            Return ""
        End Function

        Private Sub ApplyPjlSetting(key As String, value As String)
            Dim upper As String = value.ToUpperInvariant()
            Select Case key
                Case "COPIES", "QTY"
                    Dim n As Integer
                    If Integer.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, n) AndAlso n >= 1 AndAlso n <= 9999 Then
                        _pjlCopies = Math.Max(_pjlCopies, n)
                    End If
                    Return
                Case "JOBNAME"
                    If _a.JobName.Length = 0 Then _a.JobName = value
                    Return
                Case "USERNAME", "USER"
                    If _a.UserName.Length = 0 Then _a.UserName = value
                    Return
                Case "PLANESINUSE"
                    If upper = "1" Then NoteColor(False)
                    If upper = "3" OrElse upper = "4" Then NoteColor(True)
                    Return
            End Select

            ' Color-mode switches differ by manufacturer; recognise the common spellings.
            Dim isColorKey As Boolean = key = "RENDERMODE" OrElse key.Contains("COLOR") OrElse key.Contains("COLOUR")
            Dim isGrayKey As Boolean = key.Contains("GRAY") OrElse key.Contains("GREY") OrElse key.Contains("MONO") OrElse key = "BWMODE" OrElse key = "BLACKONLY"

            If isGrayKey AndAlso Not isColorKey Then
                If IsOn(upper) Then NoteColor(False)
                If IsOff(upper) Then NoteColor(True)
            ElseIf isColorKey Then
                Select Case upper
                    Case "GRAYSCALE", "GREYSCALE", "GRAY", "GREY", "MONO", "MONOCHROME", "BW", "B&W", "BLACK", "BLACKONLY", "BLACKANDWHITE", "K"
                        NoteColor(False)
                    Case "COLOR", "COLOUR", "FULLCOLOR", "FULLCOLOUR", "CMYK", "RGB"
                        NoteColor(True)
                    Case Else
                        If IsOff(upper) AndAlso (key = "COLOR" OrElse key = "COLOUR") Then NoteColor(False)
                        If IsOn(upper) AndAlso (key = "COLOR" OrElse key = "COLOUR") Then NoteColor(True)
                End Select
            End If
        End Sub

        Private Shared Function IsOn(v As String) As Boolean
            Return v = "ON" OrElse v = "TRUE" OrElse v = "YES" OrElse v = "1"
        End Function

        Private Shared Function IsOff(v As String) As Boolean
            Return v = "OFF" OrElse v = "FALSE" OrElse v = "NO" OrElse v = "0"
        End Function

        ''' <summary>A black-and-white statement always wins over a color one.</summary>
        Private Sub NoteColor(isColor As Boolean)
            If Not isColor Then
                _pjlHint = False
            ElseIf Not _pjlHint.HasValue Then
                _pjlHint = True
            End If
        End Sub

        ' ------------------------------------------------------- PCL 6 (XL)

        Private Const OpEndPage As Integer = &H44
        Private Const OpSetColorSpace As Integer = &H6A
        Private Const AttrColorSpace As Integer = 3
        Private Const AttrPageCopies As Integer = 49

        Private Sub WalkPclXl()
            Dim binding As Integer = _r.Read()
            Dim littleEndian As Boolean = binding = AscW(")"c)
            If binding <> AscW(")"c) AndAlso binding <> AscW("("c) Then
                ' Text-encoded PCL XL is not produced by printer drivers; treat as unknown.
                _unreliable = True
                SkipToUel()
                Return
            End If
            _r.ReadLine(512)

            Dim attrs As New Dictionary(Of Integer, Long)()
            Dim lastValue As Long = 0
            Dim segmentPages As Long = 0

            Do
                Dim t As Integer = _r.Peek()
                If t < 0 Then Exit Do
                If t = ESC Then Exit Do
                _r.Read()

                Select Case t
                    Case 0, 9, 10, 11, 12, 13, 32
                        ' white space between tokens
                    Case &H41 To &HBF
                        If t = OpEndPage Then
                            Dim copies As Long = 1
                            If attrs.TryGetValue(AttrPageCopies, copies) Then
                                If copies < 1 Then copies = 1
                                If copies > 9999 Then copies = 9999
                                If copies > 1 Then _languageCopiesApplied = True
                            Else
                                copies = 1
                            End If
                            segmentPages += copies
                        ElseIf t = OpSetColorSpace Then
                            Dim cs As Long = 0
                            If attrs.TryGetValue(AttrColorSpace, cs) Then
                                _xlSeen = True
                                ' 0 = two-level, 1 = gray; anything else is a color space.
                                If cs > 1 Then _xlColor = True
                            End If
                        End If
                        attrs.Clear()
                    Case &HC0 To &HC5
                        lastValue = ReadScalar(t, littleEndian)
                    Case &HC8 To &HCD
                        Dim lenTag As Integer = _r.Read()
                        Dim count As Long
                        If lenTag = &HC0 Then
                            count = ReadScalar(&HC0, littleEndian)
                        ElseIf lenTag = &HC1 Then
                            count = ReadScalar(&HC1, littleEndian)
                        Else
                            GoTo Malformed
                        End If
                        _r.Skip(count * ScalarSize(t - 8))
                    Case &HD0 To &HD5
                        _r.Skip(2 * ScalarSize(t - &H10))
                    Case &HE0 To &HE5
                        _r.Skip(4 * ScalarSize(t - &H20))
                    Case &HF8
                        Dim id As Integer = _r.Read()
                        If id < 0 Then Exit Do
                        attrs(id) = lastValue
                    Case &HF9
                        Dim id16 As Long = ReadScalar(&HC1, littleEndian)
                        attrs(CInt(id16)) = lastValue
                    Case &HFA
                        _r.Skip(ReadScalar(&HC2, littleEndian))
                    Case &HFB
                        Dim n As Integer = _r.Read()
                        If n < 0 Then Exit Do
                        _r.Skip(n)
                    Case Else
                        GoTo Malformed
                End Select
            Loop

            _pages += segmentPages
            Return

Malformed:
            ' Lost track of the token stream: do not trust a partial count.
            _unreliable = True
            SkipToUel()
        End Sub

        Private Shared Function ScalarSize(tag As Integer) As Integer
            Select Case tag
                Case &HC0 : Return 1
                Case &HC1, &HC3 : Return 2
                Case Else : Return 4
            End Select
        End Function

        ''' <summary>Reads one number in the given PCL XL type. Unsigned values only matter here.</summary>
        Private Function ReadScalar(tag As Integer, littleEndian As Boolean) As Long
            Dim size As Integer = ScalarSize(tag)
            Dim value As Long = 0
            For i As Integer = 0 To size - 1
                Dim b As Integer = _r.Read()
                If b < 0 Then Return 0
                If littleEndian Then
                    value = value Or (CLng(b) << (8 * i))
                Else
                    value = (value << 8) Or CLng(b)
                End If
            Next
            Return value
        End Function

        ' -------------------------------------------------- Epson ESC/P-R

        ''' <summary>
        ''' Epson inkjet drivers. After an EJL / remote-mode header comes a section that starts with
        ''' the marker "ESCPR" and is made of commands, each one: ESC, a class letter, a 4-byte length,
        ''' a 4-letter name, then that many bytes of parameters or picture data. Every page ends with
        ''' the command "endp". Following the lengths keeps the picture data from being misread.
        ''' </summary>
        Private Sub WalkEpson()
            Dim pages As Long = 0
            Dim foundSection As Boolean = False

            Do While SeekPast("ESCPR")
                foundSection = True
                Do
                    Dim h() As Byte = _r.PeekBytes(10)
                    If h.Length < 10 OrElse h(0) <> ESC Then Exit Do
                    ' Anything other than ESC + lower-case letter (such as ESC @) ends the section.
                    If Not IsLowerLetter(h(1)) Then Exit Do
                    If Not (IsLowerLetter(h(6)) AndAlso IsLowerLetter(h(7)) AndAlso IsLowerLetter(h(8)) AndAlso IsLowerLetter(h(9))) Then
                        ' Lost track of the command stream: do not trust a partial count.
                        _unreliable = True
                        Return
                    End If
                    Dim length As Long = CLng(h(2)) Or (CLng(h(3)) << 8) Or (CLng(h(4)) << 16) Or (CLng(h(5)) << 24)
                    Dim name As String = Encoding.ASCII.GetString(h, 6, 4)
                    _r.Skip(10)

                    If name = "endp" Then
                        pages += 1
                    ElseIf name = "setq" AndAlso h(1) = AscW("q"c) AndAlso length >= 3 Then
                        ' Print quality settings: the third value is 0 for color, 1 for monochrome.
                        Dim q() As Byte = _r.PeekBytes(3)
                        If q.Length = 3 AndAlso q(2) <= 1 Then
                            _epsonSeen = True
                            _epsonColor = q(2) = 0
                        End If
                    End If
                    _r.Skip(length)
                Loop
            Loop

            If Not foundSection Then
                ' An Epson job in a form this program cannot follow.
                _unreliable = True
                Return
            End If
            _pages += pages
        End Sub

        Private Shared Function IsLowerLetter(b As Byte) As Boolean
            Return b >= 97 AndAlso b <= 122
        End Function

        ''' <summary>Reads forward until just after the given ASCII marker. False if the data ends first.</summary>
        Private Function SeekPast(marker As String) As Boolean
            Dim matched As Integer = 0
            Do
                Dim b As Integer = _r.Read()
                If b < 0 Then Return False
                If b = AscW(marker(matched)) Then
                    matched += 1
                    If matched = marker.Length Then Return True
                ElseIf b = AscW(marker(0)) Then
                    matched = 1
                Else
                    matched = 0
                End If
            Loop
        End Function

        ' ----------------------------------------------------------- PCL 5

        Private Sub WalkPcl5()
            Dim segmentPages As Long = 0
            Dim copies As Long = 1
            Dim dirty As Boolean = False

            Do
                Dim b As Integer = _r.Peek()
                If b < 0 Then Exit Do
                If b = ESC AndAlso IsUel() Then Exit Do
                _r.Read()

                If b = 12 Then
                    segmentPages += 1
                    dirty = False
                ElseIf b = ESC Then
                    Dim c As Integer = _r.Read()
                    If c < 0 Then Exit Do
                    If c >= 33 AndAlso c <= 47 Then
                        Dim group As Integer = 0
                        Dim p As Integer = _r.Peek()
                        If p >= 96 AndAlso p <= 126 Then group = _r.Read()
                        Do
                            Dim sb As New StringBuilder()
                            Do
                                Dim d As Integer = _r.Peek()
                                If d < 0 Then Exit Do
                                Dim ch As Char = ChrW(d)
                                If Not (Char.IsDigit(ch) OrElse ch = "+"c OrElse ch = "-"c OrElse ch = "."c) OrElse sb.Length > 24 Then Exit Do
                                sb.Append(ch)
                                _r.Read()
                            Loop
                            Dim term As Integer = _r.Read()
                            If term < 0 Then Exit Do
                            Dim value As Double = 0
                            Double.TryParse(sb.ToString(), NumberStyles.Float, CultureInfo.InvariantCulture, value)
                            Dim count As Long = CLng(Math.Min(Math.Abs(value), 2000000000.0R))
                            Dim more As Boolean = term >= 96 AndAlso term <= 126
                            Dim final As Integer = If(more, term - 32, term)
                            If final < 64 OrElse final > 94 Then Exit Do

                            Dim pc As Char = ChrW(c)
                            Dim gc As Char = If(group = 0, " "c, ChrW(group))
                            Dim fc As Char = ChrW(final)

                            If pc = "%"c AndAlso fc = "B"c Then
                                ' HP-GL/2 drawing mode: nothing in it is a page break. Skip to the next escape.
                                dirty = True
                                Do While _r.Peek() >= 0 AndAlso _r.Peek() <> ESC
                                    _r.Read()
                                Loop
                            ElseIf fc = "W"c Then
                                ' Every "...W" command carries that many bytes of binary data.
                                _r.Skip(count)
                                If pc = "*"c AndAlso gc = "b"c Then dirty = True
                            ElseIf pc = "*"c AndAlso gc = "b"c AndAlso fc = "V"c Then
                                _r.Skip(count)
                                dirty = True
                            ElseIf pc = "&"c AndAlso gc = "p"c AndAlso fc = "X"c Then
                                _r.Skip(count)
                                dirty = True
                            ElseIf pc = "&"c AndAlso gc = "l"c AndAlso fc = "X"c Then
                                If count >= 1 AndAlso count <= 9999 Then copies = count
                            End If
                            If Not more Then Exit Do
                        Loop
                    ElseIf c = AscW("E"c) Then
                        ' Printer reset ejects a page that has something on it.
                        If dirty Then segmentPages += 1
                        dirty = False
                    End If
                ElseIf b > 32 Then
                    dirty = True
                End If
            Loop

            If dirty Then segmentPages += 1
            If copies > 1 Then _languageCopiesApplied = True
            _pages += segmentPages * copies
        End Sub

        ' ------------------------------------------------------ PostScript

        Private Shared ReadOnly PsCopiesRx As New Regex("/(?:NumCopies|#copies)\s+(\d{1,4})\b")
        Private Shared ReadOnly PsPagesRx As New Regex("^%%Pages:\s*(\d+)")

        Private Sub WalkPostScript()
            Dim pageMarks As Long = 0
            Dim declaredPages As Long = 0
            Dim copies As Long = 1
            Dim line As New StringBuilder()

            Do
                Dim b As Integer = _r.Peek()
                If b < 0 Then Exit Do
                If b = ESC AndAlso IsUel() Then Exit Do
                _r.Read()

                If b = 10 OrElse b = 13 Then
                    If line.Length > 0 Then
                        Dim s As String = line.ToString()
                        line.Length = 0
                        If s.StartsWith("%%Page:", StringComparison.Ordinal) Then
                            pageMarks += 1
                        ElseIf s.StartsWith("%%Pages:", StringComparison.Ordinal) Then
                            Dim m As Match = PsPagesRx.Match(s)
                            If m.Success Then Long.TryParse(m.Groups(1).Value, declaredPages)
                        Else
                            If s.IndexOf("opies", StringComparison.Ordinal) >= 0 Then
                                Dim m As Match = PsCopiesRx.Match(s)
                                Dim n As Long
                                If m.Success AndAlso Long.TryParse(m.Groups(1).Value, n) AndAlso n >= 1 Then copies = Math.Max(copies, n)
                            End If
                            If s.IndexOf("/ProcessColorModel", StringComparison.Ordinal) >= 0 AndAlso s.IndexOf("/DeviceGray", StringComparison.Ordinal) >= 0 Then _psGray = True
                        End If
                    End If
                ElseIf line.Length < 300 Then
                    line.Append(ChrW(b))
                End If
            Loop

            Dim pages As Long = If(pageMarks > 0, pageMarks, declaredPages)
            If pages <= 0 Then
                _unreliable = True
                Return
            End If
            If copies > 1 Then _languageCopiesApplied = True
            _pages += pages * copies
        End Sub
    End Class
End Class
