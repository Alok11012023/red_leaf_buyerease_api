Imports System.Collections.Generic
Imports System.IO
Imports Microsoft.VisualBasic
Imports System.Text.RegularExpressions
Imports System
Imports System.Data
Imports System.Text

Public Class XMLCommon
#Region " Class Level Variables "
    Public Const _MAXINDENT As Int16 = 6
    Public FolderPath As String
    Public FileName As String
    Public RepCreatedBy As String

    Public Shared _XMLFileWriter As System.IO.StreamWriter
    'Private Formats As New Dictionary(Of String, String())()
    Private LevelFormatting As New Dictionary(Of String, String())()

    'private Dictionary<string, string> _Indent = new Dictionary<string, string>();
    Private _Color As New Dictionary(Of String, String)()

#End Region

#Region " Constructor "
    Public Sub New()
        InitializeColorCode()
    End Sub


#End Region

#Region " XML "

#Region " START Workbook "
    Public Function StartWorkbook(ByVal _XMLFile As StringBuilder, ByVal ServerPath As String, ByVal CreatedBy As String) As StringBuilder

        Try
            '----Writing XML File----------------------------------------------------------------
            RepCreatedBy = CreatedBy


            _XMLFile.AppendLine("<?xml version='1.0' encoding='UTF-8' ?> ")
            _XMLFile.AppendLine("                    <?mso-application progid='Excel.Sheet'?> ")
            _XMLFile.AppendLine("                    <Workbook xmlns='urn:schemas-microsoft-com:office:spreadsheet' xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:x='urn:schemas-microsoft-com:office:excel' xmlns:ss='urn:schemas-microsoft-com:office:spreadsheet' xmlns:html='http://www.w3.org/TR/REC-html40'>")
            _XMLFile.AppendLine("                    <DocumentProperties xmlns='urn:schemas-microsoft-com:office:office'> ")
            _XMLFile.AppendLine("                    <Author>" + RepCreatedBy + "</Author> ")
            _XMLFile.AppendLine("                    <LastAuthor>" + RepCreatedBy + "</LastAuthor> ")
            _XMLFile.AppendLine("                    <Created>" + DateTime.Now.ToShortDateString() + "</Created> ")
            _XMLFile.AppendLine("                    <Version>14.00</Version> ")
            _XMLFile.AppendLine("                    </DocumentProperties>")
            _XMLFile.AppendLine("                    <OfficeDocumentSettings xmlns='urn:schemas-microsoft-com:office:office'>")
            _XMLFile.AppendLine("                      <Colors> ")
            _XMLFile.AppendLine("                         <Color> ")
            _XMLFile.AppendLine("                             <Index>3</Index>  ")
            _XMLFile.AppendLine("                             <RGB>#c0c0c0</RGB>  ")
            _XMLFile.AppendLine("                         </Color> ")
            _XMLFile.AppendLine("                         <Color> ")
            _XMLFile.AppendLine("                             <Index>4</Index> ")
            _XMLFile.AppendLine("                             <RGB>#ff0000</RGB> ")
            _XMLFile.AppendLine("                         </Color> ")
            _XMLFile.AppendLine("                      </Colors> ")
            _XMLFile.AppendLine("                    </OfficeDocumentSettings> ")
            _XMLFile.AppendLine("                     <ExcelWorkbook xmlns='urn:schemas-microsoft-com:office:excel'> ")
            _XMLFile.AppendLine("                     <WindowHeight>4305</WindowHeight>  ")
            _XMLFile.AppendLine("                     <WindowWidth>11295</WindowWidth>  ")
            _XMLFile.AppendLine("                     <WindowTopX>120</WindowTopX>  ")
            _XMLFile.AppendLine("                     <WindowTopY>45</WindowTopY>  ")
            _XMLFile.AppendLine("                     <ProtectStructure>False</ProtectStructure>  ")
            _XMLFile.AppendLine("                     <ProtectWindows>False</ProtectWindows>  ")


            '------------------------------------------------------------------------------------

            _XMLFile.AppendLine("                    </ExcelWorkbook> ")
        Catch ex As Exception
            Return _XMLFile
        End Try
        Return _XMLFile
    End Function


#End Region

#Region " END Workbook "
    Public Function EndWorkbook(ByVal _XMLFile As StringBuilder) As StringBuilder
        _XMLFile.AppendLine("                     </Workbook>")
        Return _XMLFile
    End Function


#End Region

#Region " START Worksheet "
    Public Function StartWorksheet(ByVal _XMLFile As StringBuilder, ByVal CommunityAbbrv As String, ByVal ReportHeader As String) As StringBuilder
        ', ArrayList[] arrColumns
        _XMLFile.AppendLine("                     <Worksheet ss:Name='BuyerEase'>       ")
        _XMLFile.AppendLine("                           <Table >")
        _XMLFile.AppendLine("                                       {0}")

        'for (int iLoopCol = 0; iLoopCol < arrColumns.Length; iLoopCol++)
        '    _XMLFile.AppendLine(arrColumns[iLoopCol].ToString());
        If ReportHeader <> "" Then
            _XMLFile.AppendLine("                                       <Row  ss:AutoFitHeight='0'>")
            _XMLFile.AppendLine("                                            <Cell ss.StyleID='H1'>")
            _XMLFile.AppendLine("                                            <Data ss:Type='String'>" + ReportHeader + "</Data>")
            _XMLFile.AppendLine("                                       </Cell>")
            _XMLFile.AppendLine("                                       </Row>")
        End If


        'FillData();
        'file.AppendLine("                                       <Row  ss:AutoFitHeight='0'>");
        'file.AppendLine("                                            <Cell ss.StyleID='H1'>");
        'file.AppendLine("                                                <Data ss:DataType='String'>" + base.ReportFooter + "</Data>");
        'file.AppendLine("                                            </Cell>");
        'file.AppendLine("                                       </Row>");

        Return _XMLFile
    End Function


#End Region

#Region " END Worksheet "
    Public Function EndWorkSheet(ByVal _XMLFile As StringBuilder, ByVal bFreezCol As Boolean, ByVal HoriZontalCol As Integer, ByVal VerticalCol As Integer) As StringBuilder
        _XMLFile.AppendLine("  </Table> ")
        _XMLFile.AppendLine("<x:WorksheetOptions xmlns='urn:schemas-microsoft-com:office:excel'>")
        _XMLFile.AppendLine("       <PageSetup>")
        _XMLFile.AppendLine("           <Footer x:Data='Prepared by " + RepCreatedBy + " &amp;RPage &amp;P'/>")
        _XMLFile.AppendLine("       </PageSetup>")
        _XMLFile.AppendLine("</x:WorksheetOptions> ")
        _XMLFile.AppendLine("</Worksheet>")

        If bFreezCol Then
            '--- Add Worksheet Option ------------------------
            _XMLFile.AppendLine("<x:WorksheetOptions xmlns='urn:schemas-microsoft-com:office:excel'>")

            '_XMLFile.AppendLine("       <PageSetup>")
            '_XMLFile.AppendLine("           <Footer x:Data='Prepared by " + RepCreatedBy + " &amp;RPage &amp;P'/>")
            '_XMLFile.AppendLine("       </PageSetup>")
            _XMLFile.AppendLine("    <Selected/>")
            _XMLFile.AppendLine("    <FreezePanes/>")
            _XMLFile.AppendLine("    <FrozenNoSplit/>")
            If HoriZontalCol <> 0 AndAlso HoriZontalCol <> Nothing Then
                '--- Defines the horizontal split (see above). ---
                _XMLFile.AppendLine("        <SplitHorizontal>" + HoriZontalCol.ToString() + "</SplitHorizontal>")
                _XMLFile.AppendLine("        <TopRowBottomPane>" + HoriZontalCol.ToString() + "</TopRowBottomPane>")
            End If
            If VerticalCol <> 0 AndAlso VerticalCol <> Nothing Then
                '--- Defines the vertical split (see above). ---
                _XMLFile.AppendLine("        <SplitVertical>" + VerticalCol.ToString() + "</SplitVertical>")
                _XMLFile.AppendLine("        <LeftColumnRightPane>" + VerticalCol.ToString() + "</LeftColumnRightPane>")
            End If
            '-------------------------------------------------
            _XMLFile.AppendLine("</x:WorksheetOptions> ")
        End If

        Return _XMLFile
    End Function


#End Region

#Region " START Row "
    Public Function StartRows(ByVal _XMLFile As StringBuilder, ByVal Height As Integer) As StringBuilder
        Dim AutoFitRow As String = "ss:AutoFitHeight='0'"
        Dim AutoFitCol As String = "ss:AutoFitWidth='0'"
        If Height <> 0 Then
            AutoFitRow &= "  ss:Height='" + Height.ToString() + "'"
        End If
        Return _XMLFile.AppendLine("   <Row " + AutoFitRow + " > ")
    End Function


#End Region

#Region " END Row  "
    Public Function EndRow(ByVal _XMLFile As StringBuilder) As StringBuilder
        Return _XMLFile.AppendLine("</Row> ")
    End Function


#End Region

    Public Function SetColumnsWidth(ByVal _XMLFile As StringBuilder, ByVal Autowidth As Boolean, ByVal width As String, ByVal Index As Integer) As StringBuilder
        _XMLFile.AppendLine("<Column " + (IIf((Autowidth), "ss:AutoFitWidth='0'", "")) + (IIf((Index <> 0 AndAlso Index <> Nothing), " ss:Width='" + width + "'", "")) + (IIf(Not String.IsNullOrEmpty(width), " ss:Index='" + Index.ToString() + "'", "")) + "/>")
        Return _XMLFile
    End Function



#Region " ADD Cell "
    Public Function AddCell(ByVal _XMLFile As StringBuilder, ByVal ColCount As Integer, ByVal sData As String, ByVal sDataType As String, ByVal Href As String, ByVal StyleID As String, _
     ByVal MergeCell As Integer) As StringBuilder
        Dim IsHref As Boolean = Not String.IsNullOrEmpty(Href)

        Dim Reg As Regex = New Regex("([A-Za-z])")
        Dim match As Match
        Select Case sDataType
            Case "N"
                match = Reg.Match(sData)
                If Not match.Success Then
                    sDataType = "Number"
                Else
                    sDataType = "String"
                End If
                sData = sData.Replace("&", "&amp;")
                Exit Select
            Case "C"
                sDataType = "String"
                If sData.IndexOf(" &#10;") < 1 Then sData = sData.Replace("&", "&amp;")
                Exit Select
            Case "D"
                sDataType = "DateTime"
                If sData <> "" Then
                    sData = Convert.ToDateTime(sData).ToString("yyyy-MM-ddThh:mm:ss.000")
                End If
                StyleID = "DBlack"
                Exit Select
            Case "Z"
                sDataType = "String"

                Dim strValue As Integer
                If sData <> "" Then
                    If sData.IndexOf(" &#10;") < 1 AndAlso sData.Contains("&") Then
                        sData = sData.Replace("&", "&amp;")
                    Else
                        strValue = Convert.ToInt32(sData.Substring(3).ToString())
                        sData = sData.Substring(0, 3).ToString().Replace("0", "") + strValue.ToString()
                    End If
                End If
                Exit Select
            Case Else
                sDataType = "String"
                sData = sData.Replace("&", "&amp;")
                Exit Select
        End Select

        If sDataType.Trim() = "" Then
            sDataType = "String"
        End If

        _XMLFile.AppendLine("   <Cell " + IIf((MergeCell <> 0 AndAlso MergeCell <> Nothing), "ss:MergeAcross='" + MergeCell.ToString() + "' ", "") + IIf(Not String.IsNullOrEmpty(StyleID), " ss:StyleID='" + StyleID.ToString() + "'  ", "") + IIf((ColCount <> 0 AndAlso ColCount <> Nothing), "ss:Index='" + ColCount.ToString() + "' ", "") + IIf(IsHref, "ss:HRef='" + Href.ToString() + "'", " ") + "> ")
        _XMLFile.AppendLine("        <Data   ss:Type='" + sDataType + "'>" + sData + "</Data>  ")
        _XMLFile.AppendLine("   </Cell> ")
        Return _XMLFile
    End Function


#End Region

#End Region

#Region " Style Sheet "

    Public Function BuildFormatDictionary(ByVal _XMLFile As StringBuilder, ByVal MaxLevel As Integer, ByVal UptoLevel As Integer) As StringBuilder
        Dim Formats As New Dictionary(Of String, String())()
        Dim arrTemp As String() = New String(16) {}

        Formats.Add("H1", ("H1, Header1, true, , , 12, Black, true, false, , , true, Left, Top, , ").Split(","))
        Formats.Add("NH1", ("NH1, NoWrapHeader1, true, , , 12, Black, true, false, , , false, Left, Top, , ").Split(","))
        Formats.Add("W1", ("W1, Wrap1, true, , , , , false, false, , , true, Left, Top, , ").Split(","))

        Formats.Add("H2", ("H2, Header2, true, , , 12, Black, true, false, , , true, Center, Top, , ").Split(","))
        Formats.Add("W2", ("W2, Wrap2, true, , , , , false, false, , , true, Center, Top, , ").Split(","))
        Formats.Add("W3", ("W3, Wrap3, true, , , , , false, false, , , true, Right, Top, , ").Split(","))
        Formats.Add("NW", ("NW, NowWrap, true, , , , , false, false, , , false, Left, Top, , ").Split(","))
        Formats.Add("NWB", ("NWB, NowWrapBold, true, , , , , true, false, , , false, Right, Top, , ").Split(","))
        Formats.Add("NWBB", ("NWBB, NowWrapBoldBorder, true, , , , , true, false, , , true, Right, Top, , ").Split(","))

        Formats.Add("H3", ("H3, Header3, true, , , 12, Black, true, false, , , true, Right, Top, , ").Split(","))
        Formats.Add("H4", ("H4, Header4, true, , , 11, Black, true, false, , , true, Left, Top, , ").Split(","))
        Formats.Add("H5", ("H5, Header5, true, , , 11, Black, true, false, , , true, Right, Top, , ").Split(","))
        Formats.Add("H6", ("H6, Header6, true, , , 11, Black, true, false, , , true, Center, Top, , ").Split(","))
        Formats.Add("DBlack", ("DBlack, DBlack, true, , , 11, Black, false, false, , 0, true, Left, Top, White, Medium Date").Split(","))

        'Formats.Add("NQBlack", ("NQBlack, NQBlack, true, , , 11, Black, true, false, , 0, true, Left, Top, White, General").Split(","))
        'Formats.Add("N2Black", ("N2Black, N2Black, true, , , 11, Black, true, false, , 2, true, Left, Top, White, General").Split(","))
        'Formats.Add("N2Red", ("N2Red, N2Red, true, , , 11, Red, true, false, , 2, true, Left, Top, White, General").Split(","))
        'Formats.Add("DRed", ("DRed, DRed, true, , , 11, Red, true, false, , 0, true, Left, Top, White, General").Split(","))
        'Formats.Add("DT", ("DT, DT, true, , , 11, Black, false, false, , " + (UptoLevel + 1).ToString() + ", true, Left, Top, White, General").Split(","))
        'Formats.Add("DTA", ("DTA, DTA, true, , , 11, Black, false, false, ,, true, Left, Top, White, General").Split(","))
        'Formats.Add("GT", ("GT, Grand, true, , , 11, Black, true, false, , 0, true, Left, Top, LightGray, General").Split(","))


        LevelFormatting.Clear()
        LevelFormatting.Add("L0", ("L0, L0, true, , , 12, Black, true, false, , 0, true, Left, Top, LightBlue, ").Split(","))
        LevelFormatting.Add("L1", ("L1, L1, true, , , 11, Black, true, false, , 1, true, Left, Top, LightBlue, ").Split(","))
        LevelFormatting.Add("L2", ("L2, L2, true, , , 12, Blue, true, false, , 2, true, Left, Top, LightYellow, ").Split(","))
        LevelFormatting.Add("L3", ("L3, L3, true, , , 11, Blue, true, false, , 3, true, Left, Top, LightYellow, ").Split(","))
        LevelFormatting.Add("L4", ("L4, L4, true, , , 11, Black, true, false, , 4, true, Left, Top, LightYellow, General").Split(","))
        LevelFormatting.Add("L5", ("L5, L5, true, , , 11, Black, true, false, , 5, true, Left, Top, White, General").Split(","))
        LevelFormatting.Add("LA0", ("LA0, LA0, true, , , 12, Black, true, false, , 0, true, Left, Top, LightBlue, ").Split(","))
        LevelFormatting.Add("LA1", ("LA1, LA1, true, , , 11, Black, true, false, , 0, true, Left, Top, LightBlue, ").Split(","))
        LevelFormatting.Add("LA2", ("LA2, LA2, true, , , 12, Blue, true, false, , 0, true, Left, Top, LightYellow, ").Split(","))
        LevelFormatting.Add("LA3", ("LA3, LA3, true, , , 11, Blue, true, false, , 0, true, Left, Top, LightYellow, ").Split(","))
        LevelFormatting.Add("LA4", ("LA4, LA4, true, , , 11, Black, true, false, , 0, true, Left, Top, LightYellow, General").Split(","))
        LevelFormatting.Add("LA5", ("LA5, La5, true, , , 11, Black, true, false, , 0, true, Left, Top, White, General").Split(","))

        _XMLFile = StartStyle(_XMLFile)

        Dim Iloop As Integer = 0
        While Iloop <= UptoLevel
            Dim temp As String() = LevelFormatting("L" + (MaxLevel - ((UptoLevel - Iloop) - 1)).ToString())

            _XMLFile = CreateNewStyle(_XMLFile, Convert.ToString(temp(0)), Convert.ToString(temp(1)), Convert.ToBoolean(temp(2).ToString()), Convert.ToString(temp(3)), Convert.ToString(temp(4)), _
             Convert.ToString(temp(5)), GetValue(Convert.ToString(temp(6))), Convert.ToBoolean(temp(7)), Convert.ToBoolean(temp(8)), Convert.ToString(temp(9)), Iloop.ToString(), _
             Convert.ToBoolean(temp(11)), Convert.ToString(temp(12)), Convert.ToString(temp(13)), GetValue(Convert.ToString(temp(14))), Convert.ToString(temp(15)))

            temp = LevelFormatting("LA" + (MaxLevel - ((UptoLevel - Iloop) - 1)).ToString())
            _XMLFile = CreateNewStyle(_XMLFile, Convert.ToString(temp(0)), Convert.ToString(temp(1)), Convert.ToBoolean(temp(2).ToString()), Convert.ToString(temp(3)), Convert.ToString(temp(4)), _
             Convert.ToString(temp(5)), GetValue(Convert.ToString(temp(6))), Convert.ToBoolean(temp(7)), Convert.ToBoolean(temp(8)), Convert.ToString(temp(9)), Convert.ToString(temp(10)), _
             Convert.ToBoolean(temp(11)), Convert.ToString(temp(12)), Convert.ToString(temp(13)), GetValue(Convert.ToString(temp(14))), Convert.ToString(temp(15)))
            System.Math.Max(System.Threading.Interlocked.Increment(Iloop), Iloop - 1)
        End While

        For Each skey As String In Formats.Keys
            If Formats.ContainsKey(skey) Then
                Dim temp As String() = Formats(skey)
                _XMLFile = CreateNewStyle(_XMLFile, Convert.ToString(temp(0)), Convert.ToString(temp(1)), Convert.ToBoolean(temp(2)), Convert.ToString(temp(3)), Convert.ToString(temp(4)), _
                 Convert.ToString(temp(5)), GetValue(Convert.ToString(temp(6))), Convert.ToBoolean(temp(7)), Convert.ToBoolean(temp(8)), Convert.ToString(temp(9)), Convert.ToString(temp(10)), _
                 Convert.ToBoolean(temp(11)), Convert.ToString(temp(12)), Convert.ToString(temp(13)), GetValue(Convert.ToString(temp(14))), Convert.ToString(temp(15)))
            End If
        Next
        _XMLFile = EndStyle(_XMLFile)

        Return _XMLFile
    End Function



    Public Function BuildStylesSheet(ByVal _XMLFile As StringBuilder, ByVal _ForeColor As String(), ByVal _BackColor As String(), ByVal _HAlign As String(), ByVal _VAlign As String(), ByVal _Indent As Int16) As StringBuilder
        If _XMLFile Is Nothing Then
            Return _XMLFile
        End If

        '------Initialize Style Library --------------------------------------------------------
        _XMLFile.AppendLine("                    <Styles> ")
        _XMLFile.AppendLine("                         <Style ss:ID='Default' ss:Name='Default' />  ")
        '---------------------------------------------------------------------------------------

        Dim iForeColor As Integer, iBackColor As Integer, iHAlign As Integer, iVAlign As Integer, iIndent As Integer
        Dim sVal As String

        If _ForeColor Is Nothing OrElse (_ForeColor.Length < 2 AndAlso String.IsNullOrEmpty(_ForeColor(0))) Then
            _ForeColor = "Black".Split(",")
        End If
        If _BackColor Is Nothing OrElse (_BackColor.Length < 2 AndAlso String.IsNullOrEmpty(_BackColor(0))) Then
            _BackColor = "White".Split(",")
        End If

        If _HAlign Is Nothing OrElse (_HAlign.Length < 2 AndAlso String.IsNullOrEmpty(_HAlign(0))) Then
            _HAlign = "Left".Split(",")
        End If
        If _VAlign Is Nothing OrElse (_VAlign.Length < 2 AndAlso String.IsNullOrEmpty(_VAlign(0))) Then
            _VAlign = "Top".Split(",")
        End If


        iForeColor = 0
        While iForeColor < _ForeColor.Length
            iBackColor = 0
            While iBackColor < _BackColor.Length
                iHAlign = 0
                While iHAlign < _HAlign.Length
                    If String.IsNullOrEmpty(_HAlign(iHAlign)) Then
                        Continue While
                    End If
                    iVAlign = 0
                    While iVAlign < _VAlign.Length
                        If String.IsNullOrEmpty(_HAlign(iVAlign)) Then
                            Continue While
                        End If
                        iIndent = 0
                        While iVAlign <= _Indent
                            sVal = (IIf(String.IsNullOrEmpty(_ForeColor(iForeColor)), "", "_" + _ForeColor(iForeColor))) + (IIf(String.IsNullOrEmpty(_BackColor(iBackColor)), "", "_" + _BackColor(iBackColor))) + "_" + _HAlign(iHAlign) + "_" + _VAlign(iVAlign) + (IIf((iIndent > 0), "_" + Convert.ToString(iIndent), ""))
                            _XMLFile.AppendLine("<Style ss:ID='" + sVal.Replace("'", "") + "'>")

                            sVal = "ss:Horizontal='" + _HAlign(iHAlign) + "' ss:Vertical='" + _VAlign(iVAlign) + "' "
                            If iIndent > 0 Then
                                sVal += " ss:Indent='" + Convert.ToString(iIndent) + "'"
                            End If
                            _XMLFile.AppendLine("<Alignment " + sVal + ">")


                            sVal = GetValue(_ForeColor(iForeColor))
                            _XMLFile.AppendLine("<Font ss:FontName='Calibri' x:Family='Swiss' ss:Size='11' " + (IIf(String.IsNullOrEmpty(sVal), "", " ss:Color='" + sVal + "'")) + " />")

                            If String.IsNullOrEmpty(_BackColor(iBackColor)) Then
                                sVal = GetValue(_BackColor(iBackColor))
                                If Not String.IsNullOrEmpty(sVal) Then
                                    _XMLFile.AppendLine("<Interior ss:Color='" + sVal + "' ss:Pattern='Solid' />")

                                End If
                            End If
                            _XMLFile.AppendLine("</Style>")
                            System.Math.Max(System.Threading.Interlocked.Increment(iIndent), iIndent - 1)
                            ' Indent
                        End While
                        System.Math.Max(System.Threading.Interlocked.Increment(iVAlign), iVAlign - 1)
                        ' VAlign
                    End While
                    System.Math.Max(System.Threading.Interlocked.Increment(iHAlign), iHAlign - 1)
                    ' HAlign
                End While
                System.Math.Max(System.Threading.Interlocked.Increment(iBackColor), iBackColor - 1)
                ' Back Color
            End While
            System.Math.Max(System.Threading.Interlocked.Increment(iForeColor), iForeColor - 1)
        End While
        ' ForeColor
        '------End with style--------------------------------------------------------------
        _XMLFile.AppendLine("                    </Styles>         ")
        '----------------------------------------------------------------------------------

        Return _XMLFile
    End Function

    Public Function StartStyle(ByVal _XMLFileStyle As StringBuilder) As StringBuilder
        _XMLFileStyle.AppendLine("                    <Styles> ")
        _XMLFileStyle.AppendLine("                         <Style ss:ID='Default' ss:Name='Default' />  ")
        Return _XMLFileStyle
    End Function
    Public Function EndStyle(ByVal _XMLFile As StringBuilder) As StringBuilder
        _XMLFile.AppendLine("</Styles> ")
        Return _XMLFile
    End Function

    Public Function CreateNewStyle(ByVal _XMLFile As StringBuilder, ByVal styleID As String, ByVal styleName As String, ByVal isSetFormatingProperties As Boolean, ByVal FontName As String, ByVal FontFamily As String, _
     ByVal FontSize As String, ByVal FontColor As String, ByVal FontBold As Boolean, ByVal FontiTalic As Boolean, ByVal FontUnderline As String, ByVal Indent As String, _
     ByVal Wrap As Boolean, ByVal AlignmentHorizontal As String, ByVal AlignmentVertical As String, ByVal CellColor As String, ByVal CellFormat As String) As StringBuilder
        _XMLFile.AppendLine("<Style ss:ID='" + styleID.Trim() + "' ss:Name='" + styleName.Trim() + "'" + IIf((CellFormat = "Short Date"), " ss:ParentID='W1'", "") + " >")

        _XMLFile.AppendLine("<Alignment " + (IIf(Not String.IsNullOrEmpty(AlignmentHorizontal.Trim()), " ss:Horizontal='" + AlignmentHorizontal.Trim() + "'", "")) + (IIf(Not String.IsNullOrEmpty(AlignmentVertical.Trim()), " ss:Vertical='" + AlignmentVertical.Trim() + "'", "")) + (IIf((Not String.IsNullOrEmpty(Indent.Trim()) AndAlso Indent.Trim() <> "0"), " ss:Indent='" + Indent + "'", "")) + (IIf(Wrap, " ss:WrapText='1' ", "")) + " />")
        _XMLFile.AppendLine("<Font " + (IIf(Not String.IsNullOrEmpty(FontName.Trim()), " ss:FontName='" + FontName.Trim() + "'", " ss:FontName='Calibri'")) + (IIf(Not String.IsNullOrEmpty(FontFamily.Trim()), " x:Family='" + FontFamily.Trim() + "' ", " x:Family='Swiss' ")) + (IIf(Not String.IsNullOrEmpty(FontSize.Trim()), " ss:Size='" + FontSize.Trim() + "' ", "ss:Size='11'")) + (IIf(Not String.IsNullOrEmpty(FontColor.Trim()), " ss:Color='" + FontColor.Trim() + "' ", " ss:Color='#000000'")) + (IIf((FontBold), " ss:Bold='1' ", "")) + (IIf((FontiTalic), " ss:Italic='1'", "")) + (IIf(Not String.IsNullOrEmpty(FontUnderline.Trim()), " ss:Underline='" + FontUnderline + "' ", "")) + " />")
        If CellColor.Trim() <> "" Then
            _XMLFile.AppendLine("<Interior " + (IIf(Not String.IsNullOrEmpty(CellColor.Trim()), "ss:Color='" + CellColor.Trim() + "' ss:Pattern='Solid'", "ss:Color='#FFFFFF' ss:Pattern='Solid'")) + " />")
        End If

        _XMLFile.AppendLine("<NumberFormat " + (IIf(Not String.IsNullOrEmpty(CellFormat.Trim()), "ss:Format='" + CellFormat.Trim() + "' ", "")) + " />")
        '_XMLFile.AppendLine("<Protection /> ")
        _XMLFile.AppendLine("</Style>")
        'BuildFormatDictionary(styleName, styleID);
        Return _XMLFile

    End Function

    Public Function CreateNewStyle(ByVal _XMLFile As StringBuilder, ByVal styleID As String, ByVal styleName As String, ByVal isSetFormatingProperties As Boolean, ByVal FontName As String, ByVal FontFamily As String, _
     ByVal FontSize As String, ByVal FontColor As String, ByVal FontBold As Boolean, ByVal FontiTalic As Boolean, ByVal FontUnderline As String, ByVal Indent As String, _
     ByVal Wrap As Boolean, ByVal AlignmentHorizontal As String, ByVal AlignmentVertical As String, ByVal CellColor As String, ByVal CellFormat As String, _
     ByVal BorderRight As Boolean, ByVal BorderBottom As Boolean, ByVal BorderLeft As Boolean, ByVal BorderTop As Boolean) As StringBuilder
        _XMLFile.AppendLine("<Style ss:ID='" + styleID.Trim() + "' ss:Name='" + styleName.Trim() + "'" + IIf((CellFormat = "Short Date"), " ss:ParentID='W1'", "") + " >")

        _XMLFile.AppendLine("<Alignment " + (IIf(Not String.IsNullOrEmpty(AlignmentHorizontal.Trim()), " ss:Horizontal='" + AlignmentHorizontal.Trim() + "'", "")) + (IIf(Not String.IsNullOrEmpty(AlignmentVertical.Trim()), " ss:Vertical='" + AlignmentVertical.Trim() + "'", "")) + (IIf((Not String.IsNullOrEmpty(Indent.Trim()) AndAlso Indent.Trim() <> "0"), " ss:Indent='" + Indent + "'", "")) + (IIf(Wrap, " ss:WrapText='1' ", "")) + " />")
        _XMLFile.AppendLine("<Font " + (IIf(Not String.IsNullOrEmpty(FontName.Trim()), " ss:FontName='" + FontName.Trim() + "'", " ss:FontName='Calibri'")) + (IIf(Not String.IsNullOrEmpty(FontFamily.Trim()), " x:Family='" + FontFamily.Trim() + "' ", " x:Family='Swiss' ")) + (IIf(Not String.IsNullOrEmpty(FontSize.Trim()), " ss:Size='" + FontSize.Trim() + "' ", "ss:Size='11'")) + (IIf(Not String.IsNullOrEmpty(FontColor.Trim()), " ss:Color='" + FontColor.Trim() + "' ", " ss:Color='#000000'")) + (IIf((FontBold), " ss:Bold='1' ", "")) + (IIf((FontiTalic), " ss:Italic='1'", "")) + (IIf(Not String.IsNullOrEmpty(FontUnderline.Trim()), " ss:Underline='" + FontUnderline + "' ", "")) + " />")
        If CellColor.Trim() <> "" Then
            _XMLFile.AppendLine("<Interior " + (IIf(Not String.IsNullOrEmpty(CellColor.Trim()), "ss:Color='" + CellColor.Trim() + "' ss:Pattern='Solid'", "ss:Color='#FFFFFF' ss:Pattern='Solid'")) + " />")
        End If

        _XMLFile.AppendLine("<NumberFormat " + (IIf(Not String.IsNullOrEmpty(CellFormat.Trim()), "ss:Format='" + CellFormat.Trim() + "' ", "")) + " />")
        If BorderRight Or BorderBottom Or BorderLeft Or BorderTop Then
            _XMLFile.AppendLine("<Borders>")
            If BorderRight Then _XMLFile.AppendLine("   <Border ss:Position='Right' ss:LineStyle='Continuous' ss:Weight='1' />")
            If BorderBottom Then _XMLFile.AppendLine("   <Border ss:Position='Bottom' ss:LineStyle='Continuous' ss:Weight='1' />")
            If BorderLeft Then _XMLFile.AppendLine("   <Border ss:Position='Left' ss:LineStyle='Continuous' ss:Weight='1' />")
            If BorderTop Then _XMLFile.AppendLine("   <Border ss:Position='Top' ss:LineStyle='Continuous' ss:Weight='1' />")
            _XMLFile.AppendLine("</Borders>")
        End If
        '_XMLFile.AppendLine("<Protection /> ")
        _XMLFile.AppendLine("</Style>")
        'BuildFormatDictionary(styleName, styleID);
        Return _XMLFile

    End Function

#Region " Create File "
    Public Function CreateFile(ByVal dataRow As DataRow, ByVal FolderPath As String) As String
        Dim f As [Byte]()
        Dim AttachmentfileName As String = ""
        Try
            If Not Directory.Exists(FolderPath + "\Attachments\") Then
                Directory.CreateDirectory(FolderPath + "\Attachments\")
            End If

            AttachmentfileName = "Attachments\" + dataRow("ID").ToString() + dataRow("FileExtension").ToString()
            If IsDBNull(dataRow("FileContent")) Then
                Return ""
            Else
                f = CType(dataRow("FileContent"), [Byte]())
            End If
            Dim ms As New MemoryStream(f)
            Dim fs As New FileStream(FolderPath + "\" + AttachmentfileName, FileMode.Create)

            ' write the memory stream containing the original
            ' file as a byte array to the filestream
            ms.WriteTo(fs)

            ' clean up
            ms.Close()
            fs.Close()
            fs.Dispose()
        Catch ex As Exception
            Return ""
        End Try
        Return AttachmentfileName

    End Function


#End Region

    Private Sub InitializeColorCode()

        _Color.Add("White", "#ffffff")
        _Color.Add("LightGray", "#c0c0c0")
        _Color.Add("Black", "#000000")
        _Color.Add("Yellow", "#ffff00")
        _Color.Add("LightYellow", "#ffff99")
        _Color.Add("Red", "#ff0000")
        _Color.Add("Blue", "#0000ff")
        _Color.Add("LightBlue", "#83caff")
        _Color.Add("Green", "#E6FF00")
        _Color.Add("BlueGray", "#e6e6ff")
    End Sub


    Private Function GetValue(ByVal _Key As String) As String
        Dim sCode As String = ""
        Try
            sCode = _Color(_Key.Trim())
        Catch
        End Try

        Return sCode
    End Function


#End Region


    Public Function CreateXMLFile(ByVal filename As String, ByVal FilePath As String, ByVal sFileContent As String) As String

        Dim file As System.IO.StreamWriter

        Try
            '----Checking for Folder Path---------------------------------------------------------

            If Directory.Exists(FilePath) Then

                Try
                    file = New System.IO.StreamWriter(FilePath & filename)
                    file.WriteLine(sFileContent)
                    file.Close()

                    '-------------------------------------------------------------------------------------
                Catch ex As Exception
                    'file.Close()
                End Try
            End If

        Catch ex As Exception

        End Try

        Return filename
    End Function


End Class