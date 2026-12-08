Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.IO.Compression
Imports System.Text

''' <summary>A cell value with a named look: "title", "subtitle", "section", "header", "value", "valuemoney", "valueint", "valuepercent", "valuedecimal", "money", "int", "price", "datetime", "headerright" (a header over numbers), and for the totals row of a table "total", "totalmoney", "totalint".</summary>
Public Class XlsxStyled
    Public Property Value As Object
    Public Property Style As String

    Public Sub New(value As Object, style As String)
        Me.Value = value
        Me.Style = style
    End Sub
End Class

''' <summary>One series of a chart: a column of numbers on the chart's own sheet.</summary>
Public Class XlsxChartSeries
    Public Property Name As String = ""
    ''' <summary>Column holding the values (0 = A).</summary>
    Public Property ValueColumn As Integer
    ''' <summary>Fill color as RRGGBB.</summary>
    Public Property Color As String = "1F3A5F"
End Class

''' <summary>A native Excel chart placed on a worksheet, drawn from cells on that same sheet.</summary>
Public Class XlsxChart
    ''' <summary>"column" (side by side), "stacked" (stacked columns) or "doughnut".</summary>
    Public Property Kind As String = "column"
    Public Property Title As String = ""
    ''' <summary>Column holding the category labels (0 = A).</summary>
    Public Property CategoryColumn As Integer
    ''' <summary>First and last worksheet row of the data (1 = row 1).</summary>
    Public Property FirstRow As Integer
    Public Property LastRow As Integer
    Public ReadOnly Property Series As New List(Of XlsxChartSeries)()
    ''' <summary>Excel number format for the value axis and data labels, e.g. #,##0.</summary>
    Public Property ValueFormat As String = "General"
    ''' <summary>Print each value above its column.</summary>
    Public Property ShowValues As Boolean
    ''' <summary>Doughnut only: one RRGGBB color per slice.</summary>
    Public Property PointColors As String() = New String() {}
    ''' <summary>Where the chart sits: top-left and bottom-right cell (0 = column A / row 1).</summary>
    Public Property FromColumn As Integer
    Public Property FromRow As Integer
    Public Property ToColumn As Integer
    Public Property ToRow As Integer
End Class

''' <summary>One worksheet for the Excel export.</summary>
Public Class XlsxSheet
    Public Property Name As String = "Sheet1"
    Public Property Headers As String() = New String() {}
    ''' <summary>Per column: "" (as is), "int", "money", "price" or "datetime".</summary>
    Public Property Formats As String() = New String() {}
    ''' <summary>Per column width in characters; 0 or missing = default.</summary>
    Public Property Widths As Double() = New Double() {}
    ''' <summary>Put Excel's filter and sort arrows on the header row.</summary>
    Public Property AutoFilter As Boolean
    ''' <summary>
    ''' False (normal): row 1 is the Headers and Rows follow. True: Rows are written exactly as given
    ''' from row 1, with no header row; cells are usually XlsxStyled values.
    ''' </summary>
    Public Property FreeForm As Boolean
    Public Property ShowGridLines As Boolean = True
    ''' <summary>When printed: shrunk to fit the width of one page (landscape unless PrintPortrait is set).</summary>
    Public Property PrintFitToWidth As Boolean
    ''' <summary>With PrintFitToWidth: print upright instead of sideways (better for a long, narrow list).</summary>
    Public Property PrintPortrait As Boolean
    Public ReadOnly Property Charts As New List(Of XlsxChart)()
    Public ReadOnly Property Rows As New List(Of Object())()
End Class

''' <summary>Writes an .xlsx workbook, including native charts, without needing Excel installed.</summary>
Public NotInheritable Class XlsxWriter

    Private Sub New()
    End Sub

    Private Const NsMain As String = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    Private Const NsRel As String = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    Private Const NsPkgRel As String = "http://schemas.openxmlformats.org/package/2006/relationships"
    Private Const XmlHead As String = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>"

    Private Const StyleHeader As Integer = 1
    Private Const StyleDateTime As Integer = 4

    ''' <summary>Maps a style name to its entry in the workbook's style table (see Styles()).</summary>
    Private Shared Function StyleIndex(name As String) As Integer
        Select Case If(name, "")
            Case "header" : Return 1
            Case "money" : Return 2
            Case "price" : Return 3
            Case "datetime" : Return 4
            Case "title" : Return 5
            Case "subtitle" : Return 6
            Case "value" : Return 8
            Case "valuemoney" : Return 9
            Case "valueint" : Return 10
            Case "int" : Return 11
            Case "valuepercent" : Return 12
            Case "section" : Return 13
            Case "valuedecimal" : Return 14
            Case "total" : Return 15
            Case "totalmoney" : Return 16
            Case "totalint" : Return 17
            Case "headerright" : Return 18
            Case Else : Return 0
        End Select
    End Function

    Public Shared Sub Write(path As String, sheets As IList(Of XlsxSheet))
        ' Sheet names as Excel will accept them; charts refer to their sheet by this name.
        Dim names As New List(Of String)()
        Dim used As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        For i As Integer = 0 To sheets.Count - 1
            names.Add(SafeSheetName(sheets(i).Name, used, i + 1))
        Next

        ' Number the drawings (one per sheet that has charts) and the charts.
        Dim drawingOfSheet As New Dictionary(Of Integer, Integer)()
        Dim firstChartOfSheet As New Dictionary(Of Integer, Integer)()
        Dim drawingCount As Integer = 0
        Dim chartCount As Integer = 0
        For i As Integer = 0 To sheets.Count - 1
            If sheets(i).Charts.Count > 0 Then
                drawingCount += 1
                drawingOfSheet(i) = drawingCount
                firstChartOfSheet(i) = chartCount + 1
                chartCount += sheets(i).Charts.Count
            End If
        Next

        Using fs As New FileStream(path, FileMode.Create, FileAccess.Write)
            Using zip As New ZipArchive(fs, ZipArchiveMode.Create)
                AddEntry(zip, "[Content_Types].xml", ContentTypes(sheets.Count, drawingCount, chartCount))
                AddEntry(zip, "_rels/.rels",
                    XmlHead & "<Relationships xmlns=""" & NsPkgRel & """>" &
                    "<Relationship Id=""rId1"" Type=""" & NsRel & "/officeDocument"" Target=""xl/workbook.xml""/>" &
                    "</Relationships>")
                AddEntry(zip, "xl/workbook.xml", Workbook(names))
                AddEntry(zip, "xl/_rels/workbook.xml.rels", WorkbookRels(sheets.Count))
                AddEntry(zip, "xl/styles.xml", Styles())
                For i As Integer = 0 To sheets.Count - 1
                    Dim sheetNumber As String = (i + 1).ToString(CultureInfo.InvariantCulture)
                    Dim hasCharts As Boolean = drawingOfSheet.ContainsKey(i)
                    AddEntry(zip, "xl/worksheets/sheet" & sheetNumber & ".xml", SheetXml(sheets(i), hasCharts))
                    If hasCharts Then
                        Dim drawingNumber As String = drawingOfSheet(i).ToString(CultureInfo.InvariantCulture)
                        AddEntry(zip, "xl/worksheets/_rels/sheet" & sheetNumber & ".xml.rels",
                            XmlHead & "<Relationships xmlns=""" & NsPkgRel & """>" &
                            "<Relationship Id=""rId1"" Type=""" & NsRel & "/drawing"" Target=""../drawings/drawing" & drawingNumber & ".xml""/>" &
                            "</Relationships>")
                        AddEntry(zip, "xl/drawings/drawing" & drawingNumber & ".xml", DrawingXml(sheets(i)))
                        Dim rels As New StringBuilder()
                        rels.Append(XmlHead & "<Relationships xmlns=""" & NsPkgRel & """>")
                        For c As Integer = 0 To sheets(i).Charts.Count - 1
                            Dim chartNumber As Integer = firstChartOfSheet(i) + c
                            rels.Append("<Relationship Id=""rId" & (c + 1).ToString(CultureInfo.InvariantCulture) & """ Type=""" & NsRel & "/chart"" Target=""../charts/chart" &
                                        chartNumber.ToString(CultureInfo.InvariantCulture) & ".xml""/>")
                            AddEntry(zip, "xl/charts/chart" & chartNumber.ToString(CultureInfo.InvariantCulture) & ".xml",
                                     ChartXml(sheets(i).Charts(c), sheets(i), names(i), chartNumber))
                        Next
                        rels.Append("</Relationships>")
                        AddEntry(zip, "xl/drawings/_rels/drawing" & drawingNumber & ".xml.rels", rels.ToString())
                    End If
                Next
            End Using
        End Using
    End Sub

    Private Shared Sub AddEntry(zip As ZipArchive, name As String, content As String)
        Dim entry As ZipArchiveEntry = zip.CreateEntry(name, CompressionLevel.Optimal)
        Using s As Stream = entry.Open()
            Dim bytes() As Byte = New UTF8Encoding(False).GetBytes(content)
            s.Write(bytes, 0, bytes.Length)
        End Using
    End Sub

    Private Shared Function ContentTypes(sheetCount As Integer, drawingCount As Integer, chartCount As Integer) As String
        Dim sb As New StringBuilder()
        sb.Append(XmlHead)
        sb.Append("<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">")
        sb.Append("<Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>")
        sb.Append("<Default Extension=""xml"" ContentType=""application/xml""/>")
        sb.Append("<Override PartName=""/xl/workbook.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml""/>")
        sb.Append("<Override PartName=""/xl/styles.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml""/>")
        For i As Integer = 1 To sheetCount
            sb.Append("<Override PartName=""/xl/worksheets/sheet" & i.ToString(CultureInfo.InvariantCulture) & ".xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>")
        Next
        For i As Integer = 1 To drawingCount
            sb.Append("<Override PartName=""/xl/drawings/drawing" & i.ToString(CultureInfo.InvariantCulture) & ".xml"" ContentType=""application/vnd.openxmlformats-officedocument.drawing+xml""/>")
        Next
        For i As Integer = 1 To chartCount
            sb.Append("<Override PartName=""/xl/charts/chart" & i.ToString(CultureInfo.InvariantCulture) & ".xml"" ContentType=""application/vnd.openxmlformats-officedocument.drawingml.chart+xml""/>")
        Next
        sb.Append("</Types>")
        Return sb.ToString()
    End Function

    Private Shared Function Workbook(names As IList(Of String)) As String
        Dim sb As New StringBuilder()
        sb.Append(XmlHead)
        sb.Append("<workbook xmlns=""" & NsMain & """ xmlns:r=""" & NsRel & """><sheets>")
        For i As Integer = 0 To names.Count - 1
            Dim n As String = (i + 1).ToString(CultureInfo.InvariantCulture)
            sb.Append("<sheet name=""" & Esc(names(i)) & """ sheetId=""" & n & """ r:id=""rId" & n & """/>")
        Next
        sb.Append("</sheets></workbook>")
        Return sb.ToString()
    End Function

    Private Shared Function SafeSheetName(name As String, used As HashSet(Of String), index As Integer) As String
        Dim sb As New StringBuilder()
        For Each c As Char In If(name, "")
            If "[]:*?/\".IndexOf(c) < 0 AndAlso Not Char.IsControl(c) Then sb.Append(c)
        Next
        Dim result As String = sb.ToString().Trim().Trim("'"c)
        If result.Length > 31 Then result = result.Substring(0, 31)
        If result.Length = 0 OrElse Not used.Add(result) Then
            result = "Sheet" & index.ToString(CultureInfo.InvariantCulture)
            used.Add(result)
        End If
        Return result
    End Function

    Private Shared Function WorkbookRels(sheetCount As Integer) As String
        Dim sb As New StringBuilder()
        sb.Append(XmlHead)
        sb.Append("<Relationships xmlns=""" & NsPkgRel & """>")
        For i As Integer = 1 To sheetCount
            Dim n As String = i.ToString(CultureInfo.InvariantCulture)
            sb.Append("<Relationship Id=""rId" & n & """ Type=""" & NsRel & "/worksheet"" Target=""worksheets/sheet" & n & ".xml""/>")
        Next
        sb.Append("<Relationship Id=""rId" & (sheetCount + 1).ToString(CultureInfo.InvariantCulture) & """ Type=""" & NsRel & "/styles"" Target=""styles.xml""/>")
        sb.Append("</Relationships>")
        Return sb.ToString()
    End Function

    ''' <summary>Money format with this PC's currency symbol, as an Excel format code.</summary>
    Public Shared Function MoneyFormat(decimals As Integer) As String
        Dim symbol As String = CultureInfo.CurrentCulture.NumberFormat.CurrencySymbol
        If String.IsNullOrEmpty(symbol) OrElse symbol = "¤" Then symbol = "$"
        Return """" & symbol.Replace("""", "") & """#,##0" & If(decimals > 0, "." & New String("0"c, decimals), "")
    End Function

    Private Shared Function Styles() As String
        Dim navy As String = "FF1F3A5F"
        Dim sb As New StringBuilder()
        sb.Append(XmlHead)
        sb.Append("<styleSheet xmlns=""" & NsMain & """>")
        sb.Append("<numFmts count=""6"">")
        sb.Append("<numFmt numFmtId=""164"" formatCode=""0.00##""/>")
        sb.Append("<numFmt numFmtId=""165"" formatCode=""yyyy\-mm\-dd\ hh:mm""/>")
        sb.Append("<numFmt numFmtId=""166"" formatCode=""" & Esc(MoneyFormat(2)) & """/>")
        sb.Append("<numFmt numFmtId=""167"" formatCode=""#,##0""/>")
        sb.Append("<numFmt numFmtId=""168"" formatCode=""0.0%""/>")
        sb.Append("<numFmt numFmtId=""169"" formatCode=""0.0""/>")
        sb.Append("</numFmts>")
        sb.Append("<fonts count=""6"">")
        sb.Append("<font><sz val=""11""/><name val=""Calibri""/></font>")
        sb.Append("<font><b/><sz val=""11""/><name val=""Calibri""/></font>")
        sb.Append("<font><b/><sz val=""18""/><color rgb=""" & navy & """/><name val=""Calibri""/></font>")
        sb.Append("<font><sz val=""10""/><color rgb=""FF7F7F7F""/><name val=""Calibri""/></font>")
        sb.Append("<font><b/><sz val=""12""/><color rgb=""" & navy & """/><name val=""Calibri""/></font>")
        sb.Append("<font><b/><sz val=""11""/><color rgb=""FFFFFFFF""/><name val=""Calibri""/></font>")
        sb.Append("</fonts>")
        sb.Append("<fills count=""3"">")
        sb.Append("<fill><patternFill patternType=""none""/></fill>")
        sb.Append("<fill><patternFill patternType=""gray125""/></fill>")
        sb.Append("<fill><patternFill patternType=""solid""><fgColor rgb=""" & navy & """/><bgColor indexed=""64""/></patternFill></fill>")
        sb.Append("</fills>")
        sb.Append("<borders count=""2""><border><left/><right/><top/><bottom/><diagonal/></border>" &
                  "<border><left/><right/><top style=""thin""><color rgb=""" & navy & """/></top><bottom/><diagonal/></border></borders>")
        sb.Append("<cellStyleXfs count=""1""><xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""0""/></cellStyleXfs>")
        sb.Append("<cellXfs count=""19"">")
        Dim left As String = "<alignment horizontal=""left""/>"
        sb.Append(Xf(0, 0, 0, ""))        ' 0  plain
        sb.Append(Xf(0, 5, 2, ""))        ' 1  header: white bold on navy
        sb.Append(Xf(166, 0, 0, ""))      ' 2  money
        sb.Append(Xf(164, 0, 0, ""))      ' 3  price per page
        sb.Append(Xf(165, 0, 0, ""))      ' 4  date and time
        sb.Append(Xf(0, 2, 0, ""))        ' 5  title
        sb.Append(Xf(0, 3, 0, ""))        ' 6  subtitle
        sb.Append(Xf(0, 0, 0, ""))        ' 7  (spare)
        sb.Append(Xf(0, 1, 0, left))      ' 8  value: bold text
        sb.Append(Xf(166, 1, 0, left))    ' 9  value: bold money
        sb.Append(Xf(167, 1, 0, left))    ' 10 value: bold whole number
        sb.Append(Xf(167, 0, 0, ""))      ' 11 whole number
        sb.Append(Xf(168, 1, 0, left))    ' 12 value: bold percent
        sb.Append(Xf(0, 4, 0, ""))        ' 13 section heading
        sb.Append(Xf(169, 1, 0, left))    ' 14 value: bold, one decimal
        sb.Append(Xf(0, 1, 0, "", 1))     ' 15 totals row: bold text, line above
        sb.Append(Xf(166, 1, 0, "", 1))   ' 16 totals row: bold money, line above
        sb.Append(Xf(167, 1, 0, "", 1))   ' 17 totals row: bold whole number, line above
        sb.Append(Xf(0, 5, 2, "<alignment horizontal=""right""/>"))   ' 18 header over a column of numbers
        sb.Append("</cellXfs>")
        sb.Append("<cellStyles count=""1""><cellStyle name=""Normal"" xfId=""0"" builtinId=""0""/></cellStyles>")
        sb.Append("</styleSheet>")
        Return sb.ToString()
    End Function

    Private Shared Function Xf(numFmt As Integer, font As Integer, fill As Integer, alignment As String, Optional border As Integer = 0) As String
        Dim s As String = "<xf numFmtId=""" & numFmt.ToString(CultureInfo.InvariantCulture) & """ fontId=""" & font.ToString(CultureInfo.InvariantCulture) &
            """ fillId=""" & fill.ToString(CultureInfo.InvariantCulture) & """ borderId=""" & border.ToString(CultureInfo.InvariantCulture) & """ xfId=""0"""
        If numFmt <> 0 Then s &= " applyNumberFormat=""1"""
        If font <> 0 Then s &= " applyFont=""1"""
        If fill <> 0 Then s &= " applyFill=""1"""
        If border <> 0 Then s &= " applyBorder=""1"""
        If alignment.Length > 0 Then Return s & " applyAlignment=""1"">" & alignment & "</xf>"
        Return s & "/>"
    End Function

    Private Shared Function SheetXml(data As XlsxSheet, hasCharts As Boolean) As String
        Dim sb As New StringBuilder()
        sb.Append(XmlHead)
        sb.Append("<worksheet xmlns=""" & NsMain & """ xmlns:r=""" & NsRel & """>")
        If data.PrintFitToWidth Then sb.Append("<sheetPr><pageSetUpPr fitToPage=""1""/></sheetPr>")
        sb.Append("<sheetViews><sheetView" & If(data.ShowGridLines, "", " showGridLines=""0""") & " workbookViewId=""0""")
        If data.FreeForm Then
            sb.Append("/>")
        Else
            sb.Append("><pane ySplit=""1"" topLeftCell=""A2"" activePane=""bottomLeft"" state=""frozen""/></sheetView>")
        End If
        sb.Append("</sheetViews>")
        ' Says how tall an ordinary row is, so programs that place charts by row position agree with Excel.
        sb.Append("<sheetFormatPr defaultRowHeight=""15""/>")

        Dim columnCount As Integer = If(data.FreeForm, data.Widths.Length, data.Headers.Length)
        If columnCount > 0 Then
            sb.Append("<cols>")
            For c As Integer = 0 To columnCount - 1
                Dim width As Double = If(c < data.Widths.Length AndAlso data.Widths(c) > 0, data.Widths(c), 14)
                Dim n As String = (c + 1).ToString(CultureInfo.InvariantCulture)
                sb.Append("<col min=""" & n & """ max=""" & n & """ width=""" & width.ToString("0.##", CultureInfo.InvariantCulture) & """ customWidth=""1""/>")
            Next
            sb.Append("</cols>")
        End If

        sb.Append("<sheetData>")
        Dim rowNumber As Integer = 1
        If Not data.FreeForm Then
            sb.Append("<row r=""1"">")
            For c As Integer = 0 To columnCount - 1
                sb.Append(TextCell(c, 1, data.Headers(c), StyleHeader))
            Next
            sb.Append("</row>")
            rowNumber = 2
        End If

        For Each row In data.Rows
            If row IsNot Nothing AndAlso row.Length > 0 Then
                Dim cells As New StringBuilder()
                For c As Integer = 0 To row.Length - 1
                    Dim format As String = If(Not data.FreeForm AndAlso c < data.Formats.Length, data.Formats(c), "")
                    cells.Append(Cell(c, rowNumber, row(c), format))
                Next
                If cells.Length > 0 Then
                    sb.Append("<row r=""" & rowNumber.ToString(CultureInfo.InvariantCulture) & """" & RowHeight(row(0)) & ">")
                    sb.Append(cells.ToString())
                    sb.Append("</row>")
                End If
            End If
            rowNumber += 1
        Next
        sb.Append("</sheetData>")
        If data.AutoFilter AndAlso Not data.FreeForm AndAlso columnCount > 0 Then
            sb.Append("<autoFilter ref=""A1:" & Ref(columnCount - 1, Math.Max(1, rowNumber - 1)) & """/>")
        End If
        If data.PrintFitToWidth Then
            sb.Append("<pageMargins left=""0.4"" right=""0.4"" top=""0.5"" bottom=""0.5"" header=""0.3"" footer=""0.3""/>")
            sb.Append("<pageSetup orientation=""" & If(data.PrintPortrait, "portrait", "landscape") & """ fitToWidth=""1"" fitToHeight=""0""/>")
        End If
        If hasCharts Then sb.Append("<drawing r:id=""rId1""/>")
        sb.Append("</worksheet>")
        Return sb.ToString()
    End Function

    Private Shared Function Cell(col As Integer, row As Integer, value As Object, format As String) As String
        Dim style As Integer = StyleIndex(format)
        Dim styled As XlsxStyled = TryCast(value, XlsxStyled)
        If styled IsNot Nothing Then
            value = styled.Value
            style = StyleIndex(styled.Style)
        End If
        If value Is Nothing Then Return ""

        If TypeOf value Is DateTime Then
            Dim serial As Double = DirectCast(value, DateTime).ToOADate()
            Return NumberCell(col, row, serial.ToString("R", CultureInfo.InvariantCulture), If(style = 0, StyleDateTime, style))
        End If
        If TypeOf value Is Decimal Then
            Return NumberCell(col, row, DirectCast(value, Decimal).ToString(CultureInfo.InvariantCulture), style)
        End If
        If TypeOf value Is Integer OrElse TypeOf value Is Long OrElse TypeOf value Is Short Then
            Return NumberCell(col, row, Convert.ToInt64(value, CultureInfo.InvariantCulture).ToString(CultureInfo.InvariantCulture), style)
        End If
        If TypeOf value Is Double OrElse TypeOf value Is Single Then
            Return NumberCell(col, row, Convert.ToDouble(value, CultureInfo.InvariantCulture).ToString("R", CultureInfo.InvariantCulture), style)
        End If
        ' Text keeps a text look only: number formats do not apply to it.
        Dim textStyle As Integer = If(styled IsNot Nothing, style, 0)
        Return TextCell(col, row, Convert.ToString(value, CultureInfo.CurrentCulture), textStyle)
    End Function

    ''' <summary>Rows that start with a large heading get a fixed height to match their bigger letters.</summary>
    Private Shared Function RowHeight(firstCell As Object) As String
        Dim styled As XlsxStyled = TryCast(firstCell, XlsxStyled)
        If styled Is Nothing Then Return ""
        Select Case styled.Style
            Case "title" : Return " ht=""24"" customHeight=""1"""
            Case "section" : Return " ht=""18"" customHeight=""1"""
            Case Else : Return ""
        End Select
    End Function

    Private Shared Function NumberCell(col As Integer, row As Integer, number As String, style As Integer) As String
        Return "<c r=""" & Ref(col, row) & """" & If(style > 0, " s=""" & style.ToString(CultureInfo.InvariantCulture) & """", "") & "><v>" & number & "</v></c>"
    End Function

    Private Shared Function TextCell(col As Integer, row As Integer, text As String, style As Integer) As String
        Return "<c r=""" & Ref(col, row) & """ t=""inlineStr""" & If(style > 0, " s=""" & style.ToString(CultureInfo.InvariantCulture) & """", "") &
               "><is><t xml:space=""preserve"">" & Esc(text) & "</t></is></c>"
    End Function

    Private Shared Function ColumnLetters(col As Integer) As String
        Dim letters As String = ""
        Dim n As Integer = col
        Do
            letters = ChrW(AscW("A"c) + (n Mod 26)) & letters
            n = n \ 26 - 1
        Loop While n >= 0
        Return letters
    End Function

    Private Shared Function Ref(col As Integer, row As Integer) As String
        Return ColumnLetters(col) & row.ToString(CultureInfo.InvariantCulture)
    End Function

    ' ------------------------------------------------------------------ charts

    Private Const NsChart As String = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    Private Const NsDraw As String = "http://schemas.openxmlformats.org/drawingml/2006/main"

    ''' <summary>The drawing layer of a sheet: one frame per chart, anchored to cells.</summary>
    Private Shared Function DrawingXml(sheet As XlsxSheet) As String
        Dim sb As New StringBuilder()
        sb.Append(XmlHead)
        sb.Append("<xdr:wsDr xmlns:xdr=""http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"" xmlns:a=""" & NsDraw & """>")
        For i As Integer = 0 To sheet.Charts.Count - 1
            Dim ch As XlsxChart = sheet.Charts(i)
            Dim n As String = (i + 1).ToString(CultureInfo.InvariantCulture)
            sb.Append("<xdr:twoCellAnchor>")
            sb.Append("<xdr:from><xdr:col>" & ch.FromColumn.ToString(CultureInfo.InvariantCulture) & "</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>" &
                      ch.FromRow.ToString(CultureInfo.InvariantCulture) & "</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>")
            sb.Append("<xdr:to><xdr:col>" & ch.ToColumn.ToString(CultureInfo.InvariantCulture) & "</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>" &
                      ch.ToRow.ToString(CultureInfo.InvariantCulture) & "</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>")
            sb.Append("<xdr:graphicFrame macro=""""><xdr:nvGraphicFramePr><xdr:cNvPr id=""" & (i + 2).ToString(CultureInfo.InvariantCulture) & """ name=""Chart " & n & """/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>")
            sb.Append("<xdr:xfrm><a:off x=""0"" y=""0""/><a:ext cx=""0"" cy=""0""/></xdr:xfrm>")
            sb.Append("<a:graphic><a:graphicData uri=""" & NsChart & """><c:chart xmlns:c=""" & NsChart & """ xmlns:r=""" & NsRel & """ r:id=""rId" & n & """/></a:graphicData></a:graphic>")
            sb.Append("</xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>")
        Next
        sb.Append("</xdr:wsDr>")
        Return sb.ToString()
    End Function

    ''' <summary>The value in a worksheet cell (row 1 = first row), unwrapped from any styling.</summary>
    Private Shared Function ValueAt(sheet As XlsxSheet, excelRow As Integer, col As Integer) As Object
        Dim index As Integer = If(sheet.FreeForm, excelRow - 1, excelRow - 2)
        If index < 0 OrElse index >= sheet.Rows.Count Then Return Nothing
        Dim row() As Object = sheet.Rows(index)
        If row Is Nothing OrElse col < 0 OrElse col >= row.Length Then Return Nothing
        Dim styled As XlsxStyled = TryCast(row(col), XlsxStyled)
        Return If(styled IsNot Nothing, styled.Value, row(col))
    End Function

    Private Shared Function RangeRef(sheetName As String, col As Integer, firstRow As Integer, lastRow As Integer) As String
        Dim letters As String = ColumnLetters(col)
        Return "'" & sheetName.Replace("'", "''") & "'!$" & letters & "$" & firstRow.ToString(CultureInfo.InvariantCulture) &
               ":$" & letters & "$" & lastRow.ToString(CultureInfo.InvariantCulture)
    End Function

    ''' <summary>Category labels of a chart, with the values Excel shows until it recalculates.</summary>
    Private Shared Function CategoryXml(ch As XlsxChart, sheet As XlsxSheet, sheetName As String) As String
        Dim sb As New StringBuilder()
        Dim count As Integer = ch.LastRow - ch.FirstRow + 1
        sb.Append("<c:cat><c:strRef><c:f>" & Esc(RangeRef(sheetName, ch.CategoryColumn, ch.FirstRow, ch.LastRow)) & "</c:f><c:strCache><c:ptCount val=""" & count.ToString(CultureInfo.InvariantCulture) & """/>")
        For i As Integer = 0 To count - 1
            Dim v As Object = ValueAt(sheet, ch.FirstRow + i, ch.CategoryColumn)
            sb.Append("<c:pt idx=""" & i.ToString(CultureInfo.InvariantCulture) & """><c:v>" & Esc(Convert.ToString(v, CultureInfo.CurrentCulture)) & "</c:v></c:pt>")
        Next
        sb.Append("</c:strCache></c:strRef></c:cat>")
        Return sb.ToString()
    End Function

    Private Shared Function ValuesXml(ch As XlsxChart, sheet As XlsxSheet, sheetName As String, valueColumn As Integer) As String
        Dim sb As New StringBuilder()
        Dim count As Integer = ch.LastRow - ch.FirstRow + 1
        sb.Append("<c:val><c:numRef><c:f>" & Esc(RangeRef(sheetName, valueColumn, ch.FirstRow, ch.LastRow)) & "</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val=""" & count.ToString(CultureInfo.InvariantCulture) & """/>")
        For i As Integer = 0 To count - 1
            Dim v As Object = ValueAt(sheet, ch.FirstRow + i, valueColumn)
            Dim number As Double = 0
            If v IsNot Nothing Then
                Try
                    number = Convert.ToDouble(v, CultureInfo.InvariantCulture)
                Catch
                End Try
            End If
            sb.Append("<c:pt idx=""" & i.ToString(CultureInfo.InvariantCulture) & """><c:v>" & number.ToString("R", CultureInfo.InvariantCulture) & "</c:v></c:pt>")
        Next
        sb.Append("</c:numCache></c:numRef></c:val>")
        Return sb.ToString()
    End Function

    Private Shared Function SolidFill(color As String) As String
        Return "<c:spPr><a:solidFill><a:srgbClr val=""" & Esc(color) & """/></a:solidFill></c:spPr>"
    End Function

    Private Shared Function ChartXml(ch As XlsxChart, sheet As XlsxSheet, sheetName As String, chartNumber As Integer) As String
        Dim sb As New StringBuilder()
        Dim catAxis As String = (500000000 + chartNumber * 10 + 1).ToString(CultureInfo.InvariantCulture)
        Dim valAxis As String = (500000000 + chartNumber * 10 + 2).ToString(CultureInfo.InvariantCulture)
        Dim doughnut As Boolean = ch.Kind = "doughnut"
        Dim stacked As Boolean = ch.Kind = "stacked"

        sb.Append(XmlHead)
        sb.Append("<c:chartSpace xmlns:c=""" & NsChart & """ xmlns:a=""" & NsDraw & """ xmlns:r=""" & NsRel & """>")
        sb.Append("<c:date1904 val=""0""/><c:roundedCorners val=""0""/>")
        sb.Append("<c:chart>")
        sb.Append("<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz=""1300"" b=""1""/></a:pPr>" &
                  "<a:r><a:rPr lang=""en-US"" sz=""1300"" b=""1""/><a:t>" & Esc(ch.Title) & "</a:t></a:r></a:p></c:rich></c:tx><c:overlay val=""0""/></c:title>")
        sb.Append("<c:autoTitleDeleted val=""0""/>")
        sb.Append("<c:plotArea><c:layout/>")

        If doughnut Then
            sb.Append("<c:doughnutChart><c:varyColors val=""1""/>")
            sb.Append("<c:ser><c:idx val=""0""/><c:order val=""0""/>")
            If ch.Series.Count > 0 Then sb.Append("<c:tx><c:v>" & Esc(ch.Series(0).Name) & "</c:v></c:tx>")
            For i As Integer = 0 To ch.PointColors.Length - 1
                sb.Append("<c:dPt><c:idx val=""" & i.ToString(CultureInfo.InvariantCulture) & """/><c:bubble3D val=""0""/>" & SolidFill(ch.PointColors(i)) & "</c:dPt>")
            Next
            sb.Append("<c:dLbls><c:showLegendKey val=""0""/><c:showVal val=""0""/><c:showCatName val=""0""/><c:showSerName val=""0""/><c:showPercent val=""1""/><c:showBubbleSize val=""0""/><c:showLeaderLines val=""1""/></c:dLbls>")
            sb.Append(CategoryXml(ch, sheet, sheetName))
            sb.Append(ValuesXml(ch, sheet, sheetName, If(ch.Series.Count > 0, ch.Series(0).ValueColumn, ch.CategoryColumn + 1)))
            sb.Append("</c:ser>")
            sb.Append("<c:firstSliceAng val=""0""/><c:holeSize val=""55""/></c:doughnutChart>")
        Else
            sb.Append("<c:barChart><c:barDir val=""col""/><c:grouping val=""" & If(stacked, "stacked", "clustered") & """/><c:varyColors val=""0""/>")
            For i As Integer = 0 To ch.Series.Count - 1
                Dim s As XlsxChartSeries = ch.Series(i)
                Dim n As String = i.ToString(CultureInfo.InvariantCulture)
                sb.Append("<c:ser><c:idx val=""" & n & """/><c:order val=""" & n & """/><c:tx><c:v>" & Esc(s.Name) & "</c:v></c:tx>")
                sb.Append(SolidFill(s.Color))
                sb.Append("<c:invertIfNegative val=""0""/>")
                If ch.ShowValues Then
                    sb.Append("<c:dLbls><c:numFmt formatCode=""" & Esc(ch.ValueFormat) & """ sourceLinked=""0""/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>" &
                              "<c:showLegendKey val=""0""/><c:showVal val=""1""/><c:showCatName val=""0""/><c:showSerName val=""0""/><c:showPercent val=""0""/><c:showBubbleSize val=""0""/></c:dLbls>")
                End If
                sb.Append(CategoryXml(ch, sheet, sheetName))
                sb.Append(ValuesXml(ch, sheet, sheetName, s.ValueColumn))
                sb.Append("</c:ser>")
            Next
            sb.Append("<c:gapWidth val=""60""/>")
            If stacked Then sb.Append("<c:overlap val=""100""/>")
            sb.Append("<c:axId val=""" & catAxis & """/><c:axId val=""" & valAxis & """/></c:barChart>")

            sb.Append("<c:catAx><c:axId val=""" & catAxis & """/><c:scaling><c:orientation val=""minMax""/></c:scaling><c:delete val=""0""/><c:axPos val=""b""/>" &
                      "<c:numFmt formatCode=""General"" sourceLinked=""0""/><c:majorTickMark val=""none""/><c:minorTickMark val=""none""/><c:tickLblPos val=""nextTo""/>" &
                      "<c:crossAx val=""" & valAxis & """/><c:crosses val=""autoZero""/><c:auto val=""1""/><c:lblAlgn val=""ctr""/><c:lblOffset val=""100""/><c:noMultiLvlLbl val=""0""/></c:catAx>")
            sb.Append("<c:valAx><c:axId val=""" & valAxis & """/><c:scaling><c:orientation val=""minMax""/></c:scaling><c:delete val=""0""/><c:axPos val=""l""/>" &
                      "<c:majorGridlines><c:spPr><a:ln w=""6350""><a:solidFill><a:srgbClr val=""D9D9D9""/></a:solidFill></a:ln></c:spPr></c:majorGridlines>" &
                      "<c:numFmt formatCode=""" & Esc(ch.ValueFormat) & """ sourceLinked=""0""/><c:majorTickMark val=""none""/><c:minorTickMark val=""none""/><c:tickLblPos val=""nextTo""/>" &
                      "<c:crossAx val=""" & catAxis & """/><c:crosses val=""autoZero""/><c:crossBetween val=""between""/></c:valAx>")
        End If

        sb.Append("</c:plotArea>")
        If doughnut OrElse ch.Series.Count > 1 Then sb.Append("<c:legend><c:legendPos val=""b""/><c:overlay val=""0""/></c:legend>")
        sb.Append("<c:plotVisOnly val=""1""/><c:dispBlanksAs val=""gap""/>")
        sb.Append("</c:chart>")
        sb.Append("<c:spPr><a:solidFill><a:srgbClr val=""FFFFFF""/></a:solidFill><a:ln w=""6350""><a:solidFill><a:srgbClr val=""D9D9D9""/></a:solidFill></a:ln></c:spPr>")
        sb.Append("</c:chartSpace>")
        Return sb.ToString()
    End Function

    ''' <summary>Escapes text for XML and drops characters XML cannot hold.</summary>
    Private Shared Function Esc(text As String) As String
        Dim sb As New StringBuilder()
        For Each c As Char In If(text, "")
            Select Case c
                Case "&"c : sb.Append("&amp;")
                Case "<"c : sb.Append("&lt;")
                Case ">"c : sb.Append("&gt;")
                Case """"c : sb.Append("&quot;")
                Case Else
                    Dim code As Integer = AscW(c)
                    If code >= 32 OrElse code = 9 OrElse code = 10 OrElse code = 13 Then
                        If code <> &HFFFE AndAlso code <> &HFFFF Then sb.Append(c)
                    End If
            End Select
        Next
        Return sb.ToString()
    End Function
End Class
