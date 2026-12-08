Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.IO.Compression
Imports System.Text

''' <summary>One worksheet for the Excel export.</summary>
Public Class XlsxSheet
    Public Property Name As String = "Sheet1"
    Public Property Headers As String() = New String() {}
    ''' <summary>Per column: "" (as is), "int", "money" (2 decimals), "price" (4 decimals) or "datetime".</summary>
    Public Property Formats As String() = New String() {}
    ''' <summary>Per column width in characters; 0 or missing = default.</summary>
    Public Property Widths As Double() = New Double() {}
    ''' <summary>Put Excel's filter and sort arrows on the header row.</summary>
    Public Property AutoFilter As Boolean
    Public ReadOnly Property Rows As New List(Of Object())()
End Class

''' <summary>Writes a plain .xlsx workbook without needing Excel installed.</summary>
Public NotInheritable Class XlsxWriter

    Private Sub New()
    End Sub

    Private Const StyleHeader As Integer = 1
    Private Const StyleMoney As Integer = 2
    Private Const StylePrice As Integer = 3
    Private Const StyleDateTime As Integer = 4

    Public Shared Sub Write(path As String, sheets As IList(Of XlsxSheet))
        Using fs As New FileStream(path, FileMode.Create, FileAccess.Write)
            Using zip As New ZipArchive(fs, ZipArchiveMode.Create)
                AddEntry(zip, "[Content_Types].xml", ContentTypes(sheets.Count))
                AddEntry(zip, "_rels/.rels",
                    "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" &
                    "<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">" &
                    "<Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"" Target=""xl/workbook.xml""/>" &
                    "</Relationships>")
                AddEntry(zip, "xl/workbook.xml", Workbook(sheets))
                AddEntry(zip, "xl/_rels/workbook.xml.rels", WorkbookRels(sheets.Count))
                AddEntry(zip, "xl/styles.xml", Styles())
                For i As Integer = 0 To sheets.Count - 1
                    AddEntry(zip, "xl/worksheets/sheet" & (i + 1).ToString(CultureInfo.InvariantCulture) & ".xml", SheetXml(sheets(i)))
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

    Private Shared Function ContentTypes(sheetCount As Integer) As String
        Dim sb As New StringBuilder()
        sb.Append("<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>")
        sb.Append("<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">")
        sb.Append("<Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>")
        sb.Append("<Default Extension=""xml"" ContentType=""application/xml""/>")
        sb.Append("<Override PartName=""/xl/workbook.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml""/>")
        sb.Append("<Override PartName=""/xl/styles.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml""/>")
        For i As Integer = 1 To sheetCount
            sb.Append("<Override PartName=""/xl/worksheets/sheet" & i.ToString(CultureInfo.InvariantCulture) & ".xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>")
        Next
        sb.Append("</Types>")
        Return sb.ToString()
    End Function

    Private Shared Function Workbook(sheets As IList(Of XlsxSheet)) As String
        Dim sb As New StringBuilder()
        sb.Append("<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>")
        sb.Append("<workbook xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"" xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships""><sheets>")
        Dim used As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        For i As Integer = 0 To sheets.Count - 1
            Dim n As String = (i + 1).ToString(CultureInfo.InvariantCulture)
            sb.Append("<sheet name=""" & Esc(SafeSheetName(sheets(i).Name, used, i + 1)) & """ sheetId=""" & n & """ r:id=""rId" & n & """/>")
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
        sb.Append("<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>")
        sb.Append("<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">")
        For i As Integer = 1 To sheetCount
            Dim n As String = i.ToString(CultureInfo.InvariantCulture)
            sb.Append("<Relationship Id=""rId" & n & """ Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet" & n & ".xml""/>")
        Next
        sb.Append("<Relationship Id=""rId" & (sheetCount + 1).ToString(CultureInfo.InvariantCulture) & """ Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"" Target=""styles.xml""/>")
        sb.Append("</Relationships>")
        Return sb.ToString()
    End Function

    Private Shared Function Styles() As String
        Return "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" &
            "<styleSheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">" &
            "<numFmts count=""2""><numFmt numFmtId=""164"" formatCode=""0.0000""/><numFmt numFmtId=""165"" formatCode=""yyyy\-mm\-dd\ hh:mm""/></numFmts>" &
            "<fonts count=""2""><font><sz val=""11""/><name val=""Calibri""/></font><font><b/><sz val=""11""/><name val=""Calibri""/></font></fonts>" &
            "<fills count=""2""><fill><patternFill patternType=""none""/></fill><fill><patternFill patternType=""gray125""/></fill></fills>" &
            "<borders count=""1""><border><left/><right/><top/><bottom/><diagonal/></border></borders>" &
            "<cellStyleXfs count=""1""><xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""0""/></cellStyleXfs>" &
            "<cellXfs count=""5"">" &
            "<xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""0"" xfId=""0""/>" &
            "<xf numFmtId=""0"" fontId=""1"" fillId=""0"" borderId=""0"" xfId=""0"" applyFont=""1""/>" &
            "<xf numFmtId=""4"" fontId=""0"" fillId=""0"" borderId=""0"" xfId=""0"" applyNumberFormat=""1""/>" &
            "<xf numFmtId=""164"" fontId=""0"" fillId=""0"" borderId=""0"" xfId=""0"" applyNumberFormat=""1""/>" &
            "<xf numFmtId=""165"" fontId=""0"" fillId=""0"" borderId=""0"" xfId=""0"" applyNumberFormat=""1""/>" &
            "</cellXfs>" &
            "<cellStyles count=""1""><cellStyle name=""Normal"" xfId=""0"" builtinId=""0""/></cellStyles>" &
            "</styleSheet>"
    End Function

    Private Shared Function SheetXml(data As XlsxSheet) As String
        Dim sb As New StringBuilder()
        sb.Append("<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>")
        sb.Append("<worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">")
        sb.Append("<sheetViews><sheetView workbookViewId=""0""><pane ySplit=""1"" topLeftCell=""A2"" activePane=""bottomLeft"" state=""frozen""/></sheetView></sheetViews>")

        Dim columnCount As Integer = data.Headers.Length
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
        sb.Append("<row r=""1"">")
        For c As Integer = 0 To columnCount - 1
            sb.Append(TextCell(c, 1, data.Headers(c), StyleHeader))
        Next
        sb.Append("</row>")

        Dim rowNumber As Integer = 2
        For Each row In data.Rows
            sb.Append("<row r=""" & rowNumber.ToString(CultureInfo.InvariantCulture) & """>")
            For c As Integer = 0 To row.Length - 1
                Dim format As String = If(c < data.Formats.Length, data.Formats(c), "")
                sb.Append(Cell(c, rowNumber, row(c), format))
            Next
            sb.Append("</row>")
            rowNumber += 1
        Next
        sb.Append("</sheetData>")
        If data.AutoFilter AndAlso columnCount > 0 Then
            sb.Append("<autoFilter ref=""A1:" & Ref(columnCount - 1, Math.Max(1, rowNumber - 1)) & """/>")
        End If
        sb.Append("</worksheet>")
        Return sb.ToString()
    End Function

    Private Shared Function Cell(col As Integer, row As Integer, value As Object, format As String) As String
        If value Is Nothing Then Return ""
        Dim style As Integer = 0
        Select Case format
            Case "money" : style = StyleMoney
            Case "price" : style = StylePrice
            Case "datetime" : style = StyleDateTime
        End Select

        If TypeOf value Is DateTime Then
            Dim serial As Double = DirectCast(value, DateTime).ToOADate()
            Return NumberCell(col, row, serial.ToString("R", CultureInfo.InvariantCulture), StyleDateTime)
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
        Return TextCell(col, row, Convert.ToString(value, CultureInfo.CurrentCulture), 0)
    End Function

    Private Shared Function NumberCell(col As Integer, row As Integer, number As String, style As Integer) As String
        Return "<c r=""" & Ref(col, row) & """" & If(style > 0, " s=""" & style.ToString(CultureInfo.InvariantCulture) & """", "") & "><v>" & number & "</v></c>"
    End Function

    Private Shared Function TextCell(col As Integer, row As Integer, text As String, style As Integer) As String
        Return "<c r=""" & Ref(col, row) & """ t=""inlineStr""" & If(style > 0, " s=""" & style.ToString(CultureInfo.InvariantCulture) & """", "") &
               "><is><t xml:space=""preserve"">" & Esc(text) & "</t></is></c>"
    End Function

    Private Shared Function Ref(col As Integer, row As Integer) As String
        Dim letters As String = ""
        Dim n As Integer = col
        Do
            letters = ChrW(AscW("A"c) + (n Mod 26)) & letters
            n = n \ 26 - 1
        Loop While n >= 0
        Return letters & row.ToString(CultureInfo.InvariantCulture)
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
