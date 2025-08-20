Imports xls = DocumentFormat.OpenXml.Spreadsheet
Imports DocumentFormat.OpenXml.Packaging
Imports System.IO
Imports DocumentFormat.OpenXml
Imports System.Linq

Namespace BuyerEaseBH

    Partial Class SystemDictionaryConfigEntry
        Inherits System.Web.UI.Page
#Region " Class level variables "
        Public CommonFxn As CommonLayer.Common
        Dim FrontObject As FrontCommon
        Public ds As DataSet
        Public dtHdr, dtCaption As DataTable
        Public strOptionID, strConfigID, strLanguageID, sNewCaptionType As String
        Public intMode, intPageSize, intSelectedPage, intTotalPages, intColSize, intSelectedColPage, intTotalColPages, intColspan As Integer

        Private openXMLCommon As OpenXMLCommon
        Private xlsDoc As SpreadsheetDocument
        Private colIndex, rowIndex, styleIndex As Integer

#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub

        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            InitializeComponent()
        End Sub

#End Region

#End Region

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(SystemDictionaryConfigEntry))
            'Put user code to initialize the page here

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strConfigID = Trim(Request("ConfigID"))
            intMode = Val(Request("Mode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011", strConfigID), 2, 0)

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")

            intColSize = 2
            intSelectedColPage = Val(Request("hdSelectedCol"))
            ' ------------------------------------------------------------------

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)

            ' --- To Compute Total Number of Pages -------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalColPages = System.Math.DivRem(dtHdr.Rows.Count, intColSize, intRemainder)
            If intRemainder > 0 Then intTotalColPages += 1
            intSelectedColPage = System.Math.Max(0, System.Math.Min(intSelectedColPage, intTotalColPages - 1))
            ' --------------------------------------------------------
            Me.Title = "Dictionary"
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            If UCase(sender.id) = "BTNSEARCHGO" Then intSelectedPage = 0

            LoadDataTables()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strQry As String

            ' -- Load Dictionary Configuration ----------------------------------------------------
            'If Trim(txtSearch.Value) <> "" Then intSelectedPage = 0

            strQry = " Exec sp_LoadDictionaryCation @intStartRow = " & (intSelectedPage * intPageSize) & ", " & _
                " @intEndRow = " & ((intSelectedPage + 1) * intPageSize) & ", " & _
                " @strSearchString = '" & Replace(Trim(txtSearch.Value), "'", "''''") & "'," & _
                " @strUserID = '" & CommonFxn.User.ID & "'"

            ' --------Execute---------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            If IsNothing(ds) OrElse ds.Tables.Count < 2 Then Return False
            dtHdr = ds.Tables(0)
            If ds.Tables.Count > 1 Then dtCaption = ds.Tables(1)
            ' -------------------------------------------------------------------------------------

            ' --- Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If dtCaption.Rows.Count > 0 Then intTotalPages = Val(dtCaption.Rows(0)("TotalRecords"))
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------
            Return True
        End Function
#End Region

#Region "Display Data "
        Public Sub DisplayDictionaryConfiguration()
            If IsNothing(dtHdr) OrElse dtHdr.Rows.Count < 1 OrElse IsNothing(dtCaption) OrElse dtCaption.Rows.Count < 1 Then Exit Sub

            Dim intLoop, intLength, intLen, i, iCol, intStartCol, intEndCol As Integer
            Dim strMainID, strMainDescr, strValue, strCaption, strCaptionDescr, strTreeID, strClass As String
            Dim drDescr() As DataRow
            Dim blnExpand As Boolean
            blnExpand = True
            strMainID = Trim(dtCaption.Rows(intLoop).Item("MainID")) : strCaption = ""
            strMainDescr = Trim(dtCaption.Rows(intLoop).Item("ModuleName"))

            intStartCol = (intSelectedColPage * intColSize) : intColspan = 3
            intEndCol = ((intSelectedColPage + 1) * intColSize)
            If intEndCol > dtHdr.Rows.Count Then intEndCol = dtHdr.Rows.Count - intStartCol
            '' ------------------------------------------------------------------

            ' -- Column Heading -------------------------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            ' -------------------------------------------------------------------------------------

            ' -- Populate Data --------------------------------------------------------------------
            intLoop = 0 : i = 0 : intLen = 0
            While intLoop < dtCaption.Rows.Count
                strMainID = Trim(dtCaption.Rows(intLoop).Item("MainID")) : intLength = 0
                strMainDescr = Trim(dtCaption.Rows(intLoop).Item("ModuleName"))
                strTreeID = strMainID & intLoop
                ' -- Populate Header ------------------------------------------------------------------
                Response.Write("<tr height='22px'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='yellow GroupBorderLeft GroupBorderTop'>")
                Response.Write("&nbsp;<img style='cursor: pointer' " & _
                            " onclick='ShowTree(" & Chr(34) & "Main" & strTreeID & "" & Chr(34) & ", true)' " & _
                            " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                    & "/sysImages/" & IIf(blnExpand, "minus.gif", "plus.gif") & "' " & _
                            " name='exImgMain" & strTreeID & "' id='exImgMain" & strTreeID & "' />")
                Response.Write("</td>")

                Response.Write("<td noWrap width='98%' colspan='6' align='left' valign='middle' class='yellow GroupBorderTop GroupBorderRight'>")
                Response.Write("&nbsp;<a id='Department' class='questions SmallCaps Bold ' " _
                    & " href='javascript:ShowTree(" & Chr(34) & "Main" & strTreeID & "" & Chr(34) & ", true)'>")
                Response.Write("" & Trim(dtCaption.Rows(intLoop).Item("ModuleName")) & "</a>&nbsp;")
                Response.Write("</td>")

                'Response.Write("<td noWrap width='2%' colspan='1' align='Right' valign='middle' class='yellow GroupBorderTop '>")
                'Response.Write("</td>")

                '------------------------------------------------------------------
                Response.Write("</tr>")

                Response.Write("<tr id='exMain" & strTreeID & "' name='exMain" & strTreeID & "' " _
                            & " style='display: " & IIf(blnExpand, "", "none") & "'>")

                Response.Write("<td class='silver GroupBorderLeft BorderTopSilver'></td>")

                Response.Write("<td width='1%' valign='top' class='silver BorderRightWhite BorderTopSilver questext2 SmallCaps Bold'>Caption</td>")
                For iCol = intStartCol To dtHdr.Rows.Count - 1
                    If iCol >= ((intSelectedColPage + 1) * intColSize) Then Exit For

                    Response.Write("<td nowrap colspan='" & intColspan & "' align='center' valign='middle' class='silver BorderTopSilver " & IIf((iCol >= ((intSelectedColPage + 1) * intColSize) - 1) OrElse iCol = dtHdr.Rows.Count - 1, "GroupBorderRight", "BorderRightWhite") & " questext2 SmallCaps Bold '>")
                    Response.Write(Replace(Trim(dtHdr.Rows(iCol).Item("LanguageName")), "'", "&#39;"))
                    Response.Write("</td>")
                Next
                Response.Write("</tr>")

                Do While intLoop < dtCaption.Rows.Count
                    If strMainDescr <> Trim(dtCaption.Rows(intLoop).Item("ModuleName")) Then Exit Do

                    'If strCaption = Trim(dtCaption.Rows(intLoop).Item("FieldName")) Then intLoop += 1 : Continue Do

                    strCaption = Trim(dtCaption.Rows(intLoop).Item("FieldName"))

                    If Trim(dtCaption.Rows(intLoop).Item("MainID")) = "61" Then
                        strClass = "class='questext2Big' "
                    ElseIf Trim(dtCaption.Rows(intLoop).Item("MainID")) = "62" Then
                        strClass = "class='questext2 Bold'"
                    Else
                        strClass = ""
                    End If

                    Response.Write("<tr id='exMain" & strTreeID & "' name='exMain" & strTreeID & "' " _
                        & strClass & " style='display: " & IIf(blnExpand, "", "none") & "'>")

                    Response.Write("<td class='GroupBorderLeft BorderTop questext2'>&nbsp;&nbsp;&nbsp;")
                    Response.Write("</td>")

                    Response.Write("<td width='15%' valign='top' class=BorderTop questext2'>")
                    Response.Write(strCaption & "&nbsp;")
                    Response.Write("</td>")

                    intLength = Val(dtCaption.Rows(intLoop).Item("MultiLine"))
                    For iCol = intStartCol To dtHdr.Rows.Count - 1
                        If iCol >= ((intSelectedColPage + 1) * intColSize) Then Exit For

                        drDescr = Nothing : strCaptionDescr = ""
                        drDescr = dtCaption.Select("GenID = '" & dtCaption.Rows(intLoop).Item("GenID") & "' AND MainID = '" & dtCaption.Rows(intLoop).Item("MainID") & "' AND SubID = '" & dtCaption.Rows(intLoop).Item("SubID") & "' AND FieldName='" & Replace(dtCaption.Rows(intLoop).Item("FieldName"), "'", "''") & "' AND LangID='" & dtHdr.Rows(iCol).Item("pGenRowID") & "'")

                        Response.Write("<td nowrap colspan='" & intColspan & "' width='32%' class='" & IIf((iCol >= ((intSelectedColPage + 1) * intColSize) - 1) OrElse iCol = dtHdr.Rows.Count - 1, "GroupBorderRight", "BorderRightWhite") & " BorderTop questext2'>")
                        If drDescr.Length > 0 Then
                            strValue = Replace(Trim(drDescr(0).Item("urFieldName")), "'", "&#39;")
                        Else : strValue = "" : strCaptionDescr = "New"
                        End If

                        If intLength > 1 Then
                            Response.Write("<textarea id='txturFieldName_" & intLen & "' name='txturFieldName_" & intLen & "' " _
                                & " rows='" & intLength & "' class='inputNoBorder questext' style='width:96%' onblur='SaveDictionaryCaption(" & Chr(34) & intLen & Chr(34) & ")'" _
                                & " " & IIf(intMode > 0, "", " readOnly ") & ">" _
                                & "" & strValue & "</textarea>")
                        Else
                            Response.Write("<input type='text' id='txturFieldName_" & intLen & "' name='txturFieldName_" & intLen & "' " _
                                & " maxLength='200' value='" & strValue & "' onblur='SaveDictionaryCaption(" & Chr(34) & intLen & Chr(34) & ")' " _
                                & " " & IIf(intMode > 0, "", " readonly ") & " " _
                                & " class='InputBorder questext2' style='width:96%;' />")
                        End If
                        Response.Write("<input type='hidden' id='hdurFieldName_" & intLen & "' name='hdurFieldName_" & intLen & "' value='" & strValue & "' />")
                        Response.Write("<input type='hidden' id='hdMainID_" & intLen & "' name='hdMainID_" & intLen & "' value='" & Trim(dtCaption.Rows(intLoop).Item("MainID")) & "' />")
                        Response.Write("<input type='hidden' id='hdMainDescr_" & intLen & "' name='hdMainDescr_" & intLen & "' value='" & Trim(dtCaption.Rows(intLoop).Item("ModuleName")) & "' />")
                        Response.Write("<input type='hidden' id='hdSubID_" & intLen & "' name='hdSubID_" & intLen & "' value='" & Trim(dtCaption.Rows(intLoop).Item("SubID")) & "' />")
                        Response.Write("<input type='hidden' id='hdGenID_" & intLen & "' name='hdGenID_" & intLen & "' value='" & Trim(dtCaption.Rows(intLoop).Item("GenID")) & "' />")
                        Response.Write("<input type='hidden' id='hdLanguageID_" & intLen & "' name='hdLanguageID_" & intLen & "' value='" & Trim(dtHdr.Rows(iCol).Item("pGenRowID")) & "' />")
                        Response.Write("<input type='hidden' id='hdpCaptionDescr_" & intLen & "' name='hdpCaptionDescr_" & intLen & "' value='" & strCaptionDescr & "' />")

                        Response.Write("</td>")
                        intLen += 1
                    Next
                    Response.Write("</tr>")
                    intLoop += 1
                Loop

            End While
            Response.Write("<tr><td noWrap colspan='7' class='GroupBorderTop FourPX'>&nbsp;</td></tr>")
            ' -------------------------------------------------------------------------------------

            If intMode > 0 Then
                Response.Write("<tr>")
                Response.Write("<td noWrap colspan='4' align='left' valign='top' class=''>")
                Response.Write("&nbsp;</td>")
                Response.Write("<td noWrap colspan='3' align='right' valign='top' class=''>&nbsp;")
                Response.Write("<input type='hidden' id='hdCount' name='hdCount' value='" & intLen & "' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            Response.Write("</table>")
        End Sub
#End Region

#Region " Save Data Via Ajax"
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveDictionaryCaption(ByVal strDescr As String, ByVal strMainID As String, ByVal strMainDescr As String, ByVal strSubID As String, ByVal strLangID As String, ByVal strCaptionType As String) As String

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            Dim strQuery As String
            strQuery = ""

            If strCaptionType <> "New" Then
                If Trim(strDescr) <> "" Then
                    strQuery = " Update userDictionaryData35 SET SubDescr = N'" & Replace(Trim(strDescr), "'", "''") & "' " & _
                        " WHERE MainID = '" & strMainID & "' AND SubID = '" & strSubID & "' AND LangID = '" & strLangID & "'"

                    If CommonFxn.ExecuteQuery(strQuery) < 0 Then
                        CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                        Return ""
                    End If
                Else
                    strQuery = " Delete From userDictionaryData35 " & _
                        " WHERE MainID = '" & strMainID & "' AND SubID = '" & strSubID & "' AND LangID = '" & strLangID & "'"

                    If CommonFxn.ExecuteQuery(strQuery) < 0 Then
                        CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                        Return ""
                    End If

                    Return "New"
                End If

            Else
                strQuery = " Insert INTO userDictionaryData35 (GenID, MasterName, MainID, MainDescr, SubID, SubDescr, LangID) Values (" & _
                        " '" & "88" & "', '" & "Dictionary" & "', '" & strMainID & "', '" & strMainDescr & "', " & _
                        " '" & strSubID & "', N'" & Replace(Trim(strDescr), "'", "''") & "', '" & strLangID & "')" & _
                        " "
                If CommonFxn.ExecuteQuery(strQuery) < 0 Then
                    CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                    Return ""
                End If
            End If

            Return "Update "
        End Function
#End Region

#Region " Download Excel"
        Private Sub btnDownloadSheet_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnDownloadSheet.ServerClick
            If IsNothing(dtHdr) OrElse dtHdr.Rows.Count < 1 OrElse IsNothing(dtCaption) OrElse dtCaption.Rows.Count < 1 Then Exit Sub

            Dim intLoop, intLength, i, iStyleGroup, iStyleSubGroup, intMainID As Integer
            Dim strValue, strCaption, strFilePath, strFileName, strRedirectPath As String
            Dim drDescr() As DataRow

            strCaption = ""
            strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp/"
            strFileName = "DictionaryCaption" & "_" & Format(Now, "yyyyMMddhhmmss") & ".xls"
            '' ------------------------------------------------------------------

            '' -- CREATE AND ACTIVATE EXCEL FILE --------------------------------
            openXMLCommon = New OpenXMLCommon(CommonFxn)
            If Not openXMLCommon.CreateExcelFile(strFilePath & strFileName) Then Exit Sub
            openXMLCommon.ActivateExcelFile()
            xlsDoc = openXMLCommon.SpreadSheet
            If IsNothing(xlsDoc) Then Exit Sub
            '' --------------------------------------------------------------------------------

            rowIndex = 0 : colIndex = 1 : styleIndex = ExcelStyle.StyleIndex.BoldWrap
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                    xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)
            ' --------------------------------------------------------------------

            ' -- Populate Data ---------------------------------------------------
            intLoop = 0 : i = 0 : intLength = 0
            intLength = Val(dtCaption.Rows(intLoop).Item("MultiLine"))

            ' -- Populate Header -------------------------------------------------
            colIndex = 1 : rowIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Main Descr", colIndex, rowIndex, 20, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Caption", colIndex, rowIndex, 20, , styleIndex) : colIndex += 1

            For i = 0 To dtHdr.Rows.Count - 1
                openXMLCommon.CreateCell("Sheet1", Replace(Trim(dtHdr.Rows(i).Item("LanguageName")), "'", "&#39;"), colIndex, rowIndex, 20, , styleIndex) : colIndex += 1
            Next

            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex)
            iStyleGroup = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 14, , True)
            iStyleSubGroup = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 11, , True)
            While intLoop < dtCaption.Rows.Count
                Do While intLoop < dtCaption.Rows.Count
                    If strCaption = Trim(dtCaption.Rows(intLoop).Item("FieldName")) Then intLoop += 1 : Continue Do

                    strCaption = Trim(dtCaption.Rows(intLoop).Item("FieldName")) : colIndex = 1 : rowIndex += 1
                    intMainID = Val(dtCaption.Rows(intLoop).Item("MainID"))

                    openXMLCommon.CreateCell("Sheet1", Trim(dtCaption.Rows(intLoop).Item("ModuleName")), colIndex, rowIndex, 20, , styleIndex) : colIndex += 1

                    openXMLCommon.CreateCell("Sheet1", strCaption, colIndex, rowIndex, 20, , IIf(intMainID = 61, iStyleGroup, IIf(intMainID = 62, iStyleSubGroup, styleIndex))) : colIndex += 1

                    For i = 0 To dtHdr.Rows.Count - 1
                        drDescr = Nothing
                        drDescr = dtCaption.Select("GenID = '" & dtCaption.Rows(intLoop).Item("GenID") & "' AND MainID = '" & dtCaption.Rows(intLoop).Item("MainID") & "' AND SubID = '" & dtCaption.Rows(intLoop).Item("SubID") & "' AND FieldName='" & Replace(dtCaption.Rows(intLoop).Item("FieldName"), "'", "''") & "' AND LangID='" & dtHdr.Rows(i).Item("pGenRowID") & "'")

                        If drDescr.Length > 0 Then
                            strValue = Replace(Trim(drDescr(0).Item("urFieldName")), "'", "&#39;")
                        Else : strValue = ""
                        End If

                        openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, 20, , styleIndex) : colIndex += 1
                    Next
                    intLoop += 1
                Loop
            End While
            ' --------------------------------------------------------------------
            openXMLCommon.SaveExcelFile("Sheet1")

            openXMLCommon.CloseExcelFile()
            strRedirectPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Temp/" & strFileName
            Response.Redirect(strRedirectPath)
        End Sub
#End Region

#Region " Upload File "
        Protected Sub btnUpload_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpload.ServerClick
            Dim strFilePath, strFileName, strFileExtn, xtr(), strProfileFileExtn As String
            strProfileFileExtn = "xls"

            ' -- Get File Details ------------------------------------------------
            strFileName = inpfileup.PostedFile.FileName

            xtr = Split(strFileName, "\")
            strFileName = Trim(xtr(UBound(xtr)))

            If Trim(strFileName) = "" Then
                ErrorCode2Msg("Please specify the file to upload!")
                Exit Sub
            End If

            xtr = Split(strFileName, ".")
            strFileExtn = Trim(xtr(UBound(xtr)))
            If InStr("__" & Trim(LCase(strProfileFileExtn)) & "__" & Trim(LCase(strProfileFileExtn)) & "x__", "_" & Trim(LCase(strFileExtn)) & "_") < 1 Then ' <> Trim(LCase(strProfileFileExtn)) And Trim(LCase(strFileExtn)) <> Trim(LCase(strProfileFileExtn)) & "x" Then
                ErrorCode2Msg("Please specify file having '" & strProfileFileExtn & "' extension.")
                Exit Sub
            End If
            ' --------------------------------------------------------------------

            ' -- Upload File to Server -------------------------------------------
            strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
            strFileName = Trim(xtr(LBound(xtr))) & "_" & Format(Now, "yyyyMMddhhmmss") & "." & Trim(xtr(UBound(xtr)))
            Try
                inpfileup.PostedFile.SaveAs(strFilePath & Trim(strFileName))

            Catch ex As Exception
                ErrorCode2Msg(ex.Message)
                Exit Sub
            End Try
            ' --------------------------------------------------------------------
            ErrorCode2Msg("")

            ' -- Move to Process Data --------------------------------------------
            strFilePath = ImportFromFilesOpenXML(strFilePath, Trim(strFileName))
            If strFilePath <> "" Then
                LoadDataTables()
                btnSearchGo_ServerClick(sender, e)
            Else
                ErrorCode2Msg("Record Not Update!")
            End If

            ' --------------------------------------------------------------------

        End Sub

        Public Function ImportFromFilesOpenXML(ByVal strFilePath As String, ByVal strFileName As String) As String
            Dim CellValue, strSheetName, strValue, strMainDescr, strSubDescr, strLanguage, strQry, strResult As String
            Dim intTotalColumns, intLoop As Integer
            Dim dtTemp As DataTable
            Dim drDescr() As DataRow

            openXMLCommon = New OpenXMLCommon(CommonFxn)
            Dim spreadSheet As Packaging.SpreadsheetDocument
            Dim workbookPart As DocumentFormat.OpenXml.Packaging.WorkbookPart
            Dim workSheet As Spreadsheet.Worksheet
            Dim stringTablePart As DocumentFormat.OpenXml.Packaging.SharedStringTablePart
            Dim sheet As Spreadsheet.Sheet
            Dim row, firstRow, lastRow As Spreadsheet.Row
            'Dim columns As Spreadsheet.Columns
            'Dim col As Spreadsheet.Column
            Dim Cell As xls.Cell

            intTotalColumns = 0 : rowIndex = 0 : colIndex = 0 : intLoop = 0 : CellValue = "" : strSheetName = "" : strQry = ""

            Try
                ' -- Open Excel File & Activate Variables ----------------------------
                If Not IO.File.Exists(Trim(strFilePath & Trim(strFileName))) Then Return ""

                openXMLCommon.ActivateExcelFile(Trim(strFilePath & Trim(strFileName)))
                spreadSheet = openXMLCommon.SpreadSheet

                If IsNothing(spreadSheet) Then Return ""

                workbookPart = openXMLCommon.GetPart(spreadSheet, openXMLCommon.XlsPartType.WorkBookPart)
                sheet = openXMLCommon.GetPart(spreadSheet, openXMLCommon.XlsPartType.Sheet)

                strSheetName = sheet.Name

                workSheet = openXMLCommon.GetPart(spreadSheet, openXMLCommon.XlsPartType.WorkSheet, strSheetName)
                stringTablePart = openXMLCommon.GetPart(spreadSheet, openXMLCommon.XlsPartType.SharedStringTableParts, strSheetName)
                ' --------------------------------------------------------------------

                If IsNothing(workSheet) Then Return ""

                lastRow = workSheet.Descendants(Of DocumentFormat.OpenXml.Spreadsheet.Row)().LastOrDefault()
                firstRow = workSheet.Descendants(Of DocumentFormat.OpenXml.Spreadsheet.Row)().FirstOrDefault()
                'col = workSheet.Descendants(Of DocumentFormat.OpenXml.Spreadsheet.Column)().FirstOrDefault
                'columns = workSheet.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Columns)().FirstOrDefault()

                If IsNothing(firstRow) OrElse IsNothing(lastRow) Then Return ""

                If firstRow.RowIndex.Value = lastRow.RowIndex.Value Then Return ""

                'If columns.Count > (col.Max.Value - col.Min.Value) + 1 Then : intTotalColumns = columns.Count
                'Else : intTotalColumns = (col.Max.Value - col.Min.Value) + 1
                'End If

                intTotalColumns = FrontObject.RetrieveInfo("GenMst", "GenID = '387'", "COUNT(*)", True) + 2

                For rowIndex = 2 To lastRow.RowIndex.Value
                    row = openXMLCommon.GetRow(workSheet, rowIndex) : strResult = ""
                    If IsNothing(row) Then Continue For

                    Cell = openXMLCommon.GetCell(row, 1)
                    If IsNothing(Cell) Then Continue For
                    strMainDescr = Trim(openXMLCommon.ReadCellValue(Cell, stringTablePart))

                    Cell = openXMLCommon.GetCell(row, 2)
                    If IsNothing(Cell) Then Continue For
                    strSubDescr = Trim(openXMLCommon.ReadCellValue(Cell, stringTablePart))

                    If strMainDescr = "" OrElse strSubDescr = "" Then Continue For

                    If rowIndex = 2 Then
                        For intLoop = 1 To intTotalColumns
                            Cell = openXMLCommon.GetCell(workSheet, intLoop, 1)
                            If IsNothing(Cell) Then intTotalColumns = intLoop - 1 : Exit For
                            strValue = Trim(openXMLCommon.ReadCellValue(Cell, stringTablePart))
                            If strValue = "" Then intTotalColumns = intLoop - 1 : Exit For
                        Next
                    End If

                    For colIndex = 3 To intTotalColumns
                        Cell = openXMLCommon.GetCell(workSheet, colIndex, 1)
                        If IsNothing(Cell) Then Continue For
                        strLanguage = Trim(openXMLCommon.ReadCellValue(Cell, stringTablePart))
                        If strLanguage = "" Then Continue For

                        Cell = openXMLCommon.GetCell(row, colIndex)
                        If IsNothing(Cell) Then Continue For

                        strValue = openXMLCommon.ReadCellValue(Cell, stringTablePart)

                        strQry = " SELECT pGenRowID, GenID, ISNULL(MainDescr,'') As LanguageName FROM GenMst " & _
                            " WHERE GenID = '387' AND ISNULL(MainDescr,'') = '" & Replace(strLanguage, "'", "''") & "'"

                        strQry &= "         " & Chr(253) & "            " & _
                           "   SELECT  V2.*, ISNULL(genLang.MainDescr,'') AS LanguageName From ( " & _
                           "       SELECT sys.MainID, sys.MainDescr AS ModuleName, sys.SubID, sys.SubDescr AS FieldName, " & _
                           "       ISNULL(ur.SubDescr,'') AS urFieldName, ISNULL(ur.LangID, '') As LangID  " & _
                           "       FROM Sysdata35 sys " & _
                           "       LEFT JOIN userDictionaryData35 ur on ur.GenID = sys.GenID " & _
                           "       AND ur.MainID = sys.MainID AND ur.SubID = sys.SubID " & _
                           "       AND ur.LangID IN ( Select ColumnNo FROM userRepConfig Where RepID = 'DIC_Col') " & _
                           "       Where sys.GenID = '88' " & _
                           "               UNION                   " & _
                           "       Select Distinct '61' As MainID, 'More Parameter' As ModuleName, LTRIM(RTRIM(GroupID))+'00' As SubID, " & _
                           "       GroupDescr As FieldName, ISNULL(ur.SubDescr,'') AS urFieldName, ISNULL(ur.LangID, '') As LangID " & _
                           "       FROM QRPOItemMoreParamHdr QRHdr " & _
                           "       LEFT JOIN userDictionaryData35 ur on ur.GenID = 88 " & _
                           "       AND ur.MainID = 61 AND ur.SubID = LTRIM(RTRIM(QRHdr.GroupID))+'00' " & _
                           "       AND ur.LangID IN ( Select ColumnNo FROM userRepConfig Where RepID = 'DIC_Col') " & _
                           "               UNION                   " & _
                           "       Select '62' As MainID, 'More Parameter' As ModuleName, " & _
                           "       LTRIM(RTRIM(QRHdr.GroupID))+LTRIM(RTRIM(QRHdr.SubGroupID)) As SubID, " & _
                           "       SubGroupDescr As FieldName, ISNULL(ur.SubDescr,'') AS urFieldName, ISNULL(ur.LangID, '') As LangID " & _
                           "       FROM QRPOItemMoreParamHdr QRHdr " & _
                           "       LEFT JOIN userDictionaryData35 ur on ur.GenID = '88' " & _
                           "       AND ur.MainID = '62' AND ur.SubID = LTRIM(RTRIM(QRHdr.GroupID))+LTRIM(RTRIM(QRHdr.SubGroupID)) " & _
                           "       AND ur.LangID IN ( Select ColumnNo FROM userRepConfig Where RepID = 'DIC_Col' ) " & _
                           "       Where ISNULL(QRHdr.SubGroupDescr, '') <> '' " & _
                           "                UNION                  " & _
                           "       Select '63' As MainID, 'More Parameter' As ModuleName, SUBSTRING(QRDtl.pRowID, 6, 9) As SubID, " & _
                           "       ObjectDescr As FieldName, ISNULL(ur.SubDescr,'') AS urFieldName, ISNULL(ur.LangID, '') As LangID " & _
                           "       FROM QRPOItemMoreParamDtl QRDtl " & _
                           "       Inner Join QRPOItemMoreParamHdr QRHdr on QRHdr.pRowID = QRDtl.QRPOItemMoreParamHdrID " & _
                           "       LEFT JOIN userDictionaryData35 ur on ur.GenID = 88 " & _
                           "       AND ur.MainID = 63 AND ur.SubID = SUBSTRING(QRDtl.pRowID, 6, 9) " & _
                           "       AND ur.LangID IN ( Select ColumnNo FROM userRepConfig Where RepID = 'DIC_Col') " & _
                           "   ) V2 " & _
                           "   LEFT JOIN GenMst genLang on V2.LangID = genLang.pGenRowID " & _
                           "   Where ModuleName = '" & Replace(strMainDescr, "'", "''") & "' " & _
                           "   AND FieldName = '" & Replace(strSubDescr, "'", "''") & "' "

                        ds = CommonFxn.GetData(strQry)
                        If IsNothing(ds) OrElse ds.Tables.Count < 2 Then Continue For
                        dtTemp = ds.Tables(1)

                        For intLoop = 0 To dtTemp.Rows.Count - 1
                            drDescr = Nothing

                            drDescr = dtTemp.Select("LanguageName = '" & Replace(strLanguage, "'", "''") & "' ")

                            If drDescr.Length > 0 Then
                                If Trim(strValue) = dtTemp.Rows(intLoop).Item("urFieldName") Then Continue For
                                strQry = " Update userDictionaryData35 SET SubDescr = N'" & Replace(Trim(strValue), "'", "''") & "' " & _
                                    " WHERE MainDescr = '" & Replace(strMainDescr, "'", "''") & "' " & _
                                    " AND SubDescr = '" & Replace(strSubDescr, "'", "''") & "' " & _
                                    " AND LangID = '" & ds.Tables(0).Rows(0).Item("pGenRowID") & "'"
                            Else
                                If Trim(strValue) = "" Then Continue For
                                strQry = " Insert INTO userDictionaryData35 " & _
                                    " (GenID, MasterName, MainID, MainDescr, SubID, SubDescr, LangID) Values (" & _
                                    " '" & "88" & "', '" & "Dictionary" & "', '" & dtTemp.Rows(intLoop).Item("MainID") & "', " & _
                                    " '" & strMainDescr & "', " & _
                                    " '" & dtTemp.Rows(intLoop).Item("SubID") & "', N'" & Replace(Trim(strValue), "'", "''") & "', " & _
                                    " '" & ds.Tables(0).Rows(0).Item("pGenRowID") & "')" & _
                                    " "
                            End If
                            CommonFxn.ExecuteQuery(strQry)
                        Next
                    Next
                    ' --------------------------------------------------------------------
                Next

                '' -- Close Execl Application ----------------------------------------
                openXMLCommon.CloseExcelFile()
                ' --------------------------------------------------------------------
                Return CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Temp/" & strFileName
            Catch ex As Exception
                'SuccessImport(openXMLCommon, strSheetName, True)
            End Try
            ' --------------------------------------------------------------------
            ImportFromFilesOpenXML = ""

        End Function

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
            ScriptManager.RegisterStartupScript(Me.Page, GetType(String), "MyJSFunction", "SetAttributeByID('" & divErrorMsg.ClientID & "', '', 'visibility', '');", True)
        End Sub
#End Region

#Region "Client Side Code"
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.SystemDictionaryConfigEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('SYSTEMDICTIONARYCONFIGENTRY', SystemDictionaryConfigEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            sbScript.Append("_gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '' ----------------------------------------------------------------------

            '----------Call Field Picker --------------------------------------
            sbScript.Append("function SetColumn() {   " & vbNewLine)
            sbScript.Append("   var sParam;" & vbNewLine)
            sbScript.Append("   sParam = 'OptionID=" & Trim(strOptionID) & "&RepID= " & "DIC_COL" & "&SearchID=&SearchText=&SearchGo=';" & vbNewLine)
            sbScript.Append("   OpenFormParamEx(jRootPath+'/Reports/FieldPicker.aspx', sParam, '',  'toolbar=no, status=yes, scrollbars=yes',  0);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '------------------------------------------------------------------

            ' ---- Change Column Index ---------------------------------------------
            sbScript.Append("function ChangeColIndex(iAction){" & vbNewLine)
            sbScript.Append("  var strVal = 0;" & vbNewLine)
            sbScript.Append("  strVal = GetValueByID('hdSelectedCol');" & vbNewLine)
            sbScript.Append("  SetValueByID('hdSelectedCol','', (iAction == 1 ? getInteger(strVal) + 1 : getInteger(strVal) - 1));" & vbNewLine)
            sbScript.Append("  SetAttributeByID('" & btnPageReload.ClientID & "','','click','');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append("function SaveDictionaryCaption(index) {" & vbNewLine)
            sbScript.Append("   var sDescr = '', sMainID = '', sMainDescr = '' ,sSubID = '', sLangID = '', sCaptionType = '', strMsg = '';" & vbNewLine)
            sbScript.Append("   sDescr = GetValueByID('txturFieldName_' + index, '') " & vbNewLine)
            sbScript.Append("   if (sDescr == GetValueByID('hdurFieldName_' + index, '') ) {" & vbNewLine)
            sbScript.Append("       return; " & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   else {" & vbNewLine)
            sbScript.Append("       sMainID = GetValueByID('hdMainID_' + index, '')" & vbNewLine)
            sbScript.Append("       sMainDescr = GetValueByID('hdMainDescr_' + index, '')" & vbNewLine)
            sbScript.Append("       sSubID = GetValueByID('hdSubID_' + index, '')" & vbNewLine)
            sbScript.Append("       sLangID = GetValueByID('hdLanguageID_' + index, '')" & vbNewLine)
            sbScript.Append("       sCaptionType = GetValueByID('hdpCaptionDescr_' + index, '')" & vbNewLine)
            sbScript.Append("       strMsg = SystemDictionaryConfigEntry.SaveDictionaryCaption(sDescr, sMainID, sMainDescr ,sSubID, sLangID, sCaptionType).value;" & vbNewLine)

            sbScript.Append("       if (strMsg == null || IsBlank(strMsg)) {" & vbNewLine)
            sbScript.Append("           SetAttributeByID('divErrorMsg', 'div', 'visibility', ''); " & vbNewLine)
            'sbScript.Append("           SetValueByID('" & lblErrorMsg.ClientID & "', '', strMsg); " & vbNewLine)            
            sbScript.Append("           }" & vbNewLine)
            sbScript.Append("       else {" & vbNewLine)
            sbScript.Append("           SetValueByID('hdurFieldName_' + index, '', sDescr);" & vbNewLine)
            sbScript.Append("           SetValueByID('hdpCaptionDescr_' + index, '', strMsg);" & vbNewLine)
            sbScript.Append("           }" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function CloseError() {" & vbNewLine)
            sbScript.Append("   SetAttributeByID('divErrorMsg', 'div', 'visibility', 'hidden'); " & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function UploadFile(){" & vbNewLine)
            sbScript.Append("   if (!IsBlank(document.Form1.inpfileup.value)) " & vbNewLine)
            sbScript.Append("        document.Form1.btnUpload.click();" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function pload()" & vbNewLine)
            sbScript.Append("{" & vbNewLine)
            sbScript.Append("    var objFrame, objContentWin, objSetData, oPost;" & vbNewLine)

            sbScript.Append("        objFrame =  document.getElementById('frameEditor');" & vbNewLine)
            sbScript.Append("        if (objFrame != null)" & vbNewLine)
            sbScript.Append("        objContentWin = objFrame.contentWindow;" & vbNewLine)


            sbScript.Append("}" & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace
