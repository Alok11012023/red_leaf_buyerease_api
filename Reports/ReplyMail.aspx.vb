Imports xls = DocumentFormat.OpenXml.Spreadsheet
Imports DocumentFormat.OpenXml.Packaging

Namespace BuyerEaseBH

    Partial Class ReplyMail
        Inherits System.Web.UI.Page
        Private MISReportFx As MISReports
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Dim CommonXML As New XMLCommon
        Public POFxn As POClass
        Public CommonHTML As New HTMLCommon
        Public RepMail As RepFxnMail
        Private openXMLCommon As OpenXMLCommon
        Private xlsDoc As SpreadsheetDocument
        Private inspExcel As Inspection_Excel

        Public ds As DataSet
        Public intReqFrom, intDtFormat As Integer
        Public strOptionID, strpRowID, strParamInfo, strQuery, strQueryDefect, strAttachment, strMoreCriteria, strReportName, strRptType, _
            strFilePath, strFileName, strRedirectPath, strPoItemNo, str, strReceiptMail, strBuyerPONo, strSubject, strBody, strTitle As String
        Public strarrParamInfo() As String
        Public dr() As DataRow
        '------------------------------------------------------------------------------------       
        Dim intReportMode As Integer
        Dim ExcelObj As Excel.Application
        Dim ws1, ws2 As Excel.Worksheet
        Dim strExcelFilePath, strExcelFileName As String
        '------------------------------------------------------------------------------------
        Private colIndex, rowIndex, styleIndex, styleIndexI, styleIndex_11N, styleIndex_10N, styleIndex_11B, styleIndex_16B, _
            styleIndex_11N_BR, styleIndex_11N_Red As Integer
        Public bRobot As Boolean
        Public iNotSuccess As Integer

#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub


        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            'CODEGEN: This method call is required by the Web Form Designer
            'Do not modify it using the code editor.
            InitializeComponent()
        End Sub

#End Region

        Protected Sub Page_InitComplete(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.InitComplete

        End Sub

        Private Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles MyBase.Load

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            strTitle = "Request for Data on Mail"
            strOptionID = Request("OptionID")
            strParamInfo = Request("ParamInfo")
            strRptType = Request("rptType")
            strPoItemNo = Request("Item")
            strMoreCriteria = Trim(Request("MoreCriteria"))
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            bRobot = Not CommonFxn.User.LoggedIn And UCase(Trim(Request("OpenFrom"))) = "WIN"
            If bRobot Then
                If Not ValidateRobot() Then
                    Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
                    Exit Sub
                End If
                If Trim(strParamInfo) = "" Then
                    Exit Sub
                End If
                strarrParamInfo = strParamInfo.Split("|")
                strBuyerPONo = strarrParamInfo(0)
                strReceiptMail = strarrParamInfo(1)
                If GetData() = "" Then
                    Exit Sub
                End If
            End If
            If (strOptionID Is Nothing) Then
                strOptionID = "301021030"
            End If
            If Not IsPostBack Then
                txtEmail.Value = CommonFxn.User.Email
            End If
            '--------------------------------------------------------------------

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Function ValidateRobot() As Boolean
            Dim openFrom, regKey, version, sLoginID, sPwd As String
            openFrom = Trim(Request("OpenFrom"))
            sLoginID = Trim(Request("LoginID")) : sLoginID = Trim(CommonFxn.DecrypStr(sLoginID.Replace(" ", "+")))
            regKey = Trim(Request("regKey")) : regKey = Trim(CommonFxn.DecrypStr(regKey.Replace(" ", "+")))
            version = Trim(Request("Ver")) : version = Trim(CommonFxn.DecrypStr(version.Replace(" ", "+")))


            '------------- For Windows App --------------------------
            If Not (Trim(CommonFxn.SystemValues.Item("RegistrationKey")) = regKey And Trim(CommonFxn.SystemValues.Item("Version")) = version) Then Return False
            '--------------------------------------------------------

            '------------- Fetch Pawd -------------------------------

            sLoginID = CommonFxn.EncrypStr("", LCase(sLoginID), 50)
            sPwd = FrontObject.RetrieveInfo("UserMaster", "LoginName = '" & sLoginID & "'", "Password", True)
            If String.IsNullOrEmpty(sPwd) Then Return False

            '--------------------------------------------------------

            '------------- LogMe IN ---------------------------------
            If Not CommonFxn.User.OnLogon(sLoginID, sPwd, Request.UserHostAddress) Then Return False
            '--------------------------------------------------------
            Return True
        End Function

        Private Function GetData() As String

            ' Make(File)
            strAttachment = ""
            If intReportMode = 0 Then
                Select Case strRptType.ToUpper()
                    Case "XLS_PPM"
                        strAttachment = MakeOpenXMLFile()
                        strSubject = "PPM Report - " & strBuyerPONo
                    Case "INLINE", "MIDLINE", "FINAL"
                        strSubject = "HTML Link of  " & strRptType & " - " & strBuyerPONo
                        strBody = GetHTMLLink()
                    Case "CASHEET"
                        strSubject = "Link of " & strRptType & " For SKU " & strBuyerPONo
                        strBody = GetCASheet()
                    Case "INTIMATION"
                        ' Offline Mail Send
                        If CommonFxn.GetOption("301021030") AndAlso Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~68")) > 0 AndAlso CommonFxn.GetValidationValue(81) = 0 Then
                            SendIntimation()
                        End If
                End Select

                If strAttachment <> "" Then
                    strRedirectPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "\Temp\" & strAttachment
                End If

                If SendReport(strReceiptMail, strSubject, strRedirectPath, strBody) Then
                    lblErrorMsg.Text = "Mail Send Successfully...."
                Else
                    lblErrorMsg.Text = "Error in Sending Mail....."
                End If
            End If
            Me.Title = strFileName
            Return "Success"
        End Function
        Private Sub BtnSearchGo_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles BtnSearchGo.ServerClick

            strRptType = cboRequestType.SelectedValue
            strBuyerPONo = txtPONo.Value.Trim()
            strReceiptMail = txtEmail.Value.Trim()
            GetData()
        End Sub

#Region " Make OpenXML File "
        Private Function MakeOpenXMLFile() As String


            '==== Save Excel File ====================================================
            strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp/"
            '' If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~01~11")) > 0 Then strFileName &= "x"
            '-------------------------------------------------------------------------
            '=========================================================================

            '==== Fill Data ==========================================================
            Select Case strRptType
                Case "XLS_PPM"
                    strFileName = "PPM" & "_" & Format(Now, "yyyyMMddhhmmss") & ".xls"
                    GenerateOpenXML_PPM(strBuyerPONo)
            End Select
            '=========================================================================

            Return strFileName
        End Function

#End Region

#Region " Excel Functions "
        ''  1 - Left
        ''  -4108 - Center
        ''  -4152 - Right
        Private Sub PopulateCell(ByVal sVal As String, ByVal iRow As Integer, ByVal iCol As Integer, _
                Optional ByVal iRow2 As Integer = 0, Optional ByVal iCol2 As Integer = 0, _
                Optional ByVal bWrap As Boolean = False, Optional ByVal bBold As Boolean = False, _
                Optional ByVal iFontSize As Int16 = 9, Optional ByVal iHAlign As Int16 = 1, Optional ByVal iVAlign As Int16 = 1)

            If iRow2 < 1 Then iRow2 = iRow
            If iCol2 < 1 Then iCol2 = iCol
            ExcelObj.Application.Cells(iRow, iCol) = Replace(sVal, Chr(13), Chr(10))
            ExcelObj.Application.Range(FrontObject.GetNextSrNo(iCol, "C") & iRow & ":" & FrontObject.GetNextSrNo(iCol2, "C") & iRow2).Select()
            With ExcelObj.Application.Selection
                .HorizontalAlignment = iHAlign
                .VerticalAlignment = iVAlign
                .Orientation = 0
                .AddIndent = False
                .ShrinkToFit = False
                .MergeCells = True
                .WrapText = bWrap
            End With

            With ExcelObj.Application.Selection.Font
                .Name = "Arial"
                If bBold Then .FontStyle = "Bold"
                .Size = iFontSize
                .Strikethrough = False
                .Superscript = False
                .Subscript = False
                .OutlineFont = False
                .Shadow = False
            End With
        End Sub
        Private Sub PutBorder(ByVal iRow As Integer, ByVal iCol As Integer, _
                     Optional ByVal iRow2 As Integer = 0, Optional ByVal iCol2 As Integer = 0, _
                     Optional ByVal iBorderLeft As Int16 = -1, Optional ByVal iBorderTop As Int16 = -1, _
                     Optional ByVal iBorderBottom As Int16 = -1, Optional ByVal iBorderRight As Int16 = -1, _
                     Optional ByVal iInsideVertical As Int16 = -1, Optional ByVal iInsideHorizontal As Int16 = -1)

            If iRow2 < 1 Then iRow2 = iRow
            If iCol2 < 1 Then iCol2 = iCol

            ExcelObj.Application.Range(FrontObject.GetNextSrNo(iCol, "C") & iRow & ":" & FrontObject.GetNextSrNo(iCol2, "C") & iRow2).Select()

            PutOneBorder(5, 0)                  '' xlDiagonalDown
            PutOneBorder(6, 0)                  '' xlDiagonalUp
            PutOneBorder(7, iBorderLeft)            '' xlEdgeLeft
            PutOneBorder(8, iBorderTop)             '' xlEdgeTop
            PutOneBorder(9, iBorderBottom)          '' xlEdgeBottom
            PutOneBorder(10, iBorderRight)          '' xlEdgeRight
            PutOneBorder(11, iInsideVertical)       '' xlInsideVertical
            PutOneBorder(12, iInsideHorizontal)     '' xlInsideHorizontal


        End Sub

        Private Sub PutOneBorder(ByVal iBorder As Int16, ByVal iWeight As Int16)
            ''  5 - xlDiagonalDown
            ''  6 - xlDiagonalUp
            ''  7 - xlEdgeLeft
            ''  8 - xlEdgeTop
            ''  9 - xlEdgeBottom
            '' 10 - xlEdgeRight
            '' 11 - xlInsideVertical
            '' 12 - xlInsideHorizontal

            If iWeight < 0 Then Exit Sub

            If iWeight < 1 Then
                ExcelObj.Application.Selection.Borders(iBorder).LineStyle = -4142
                Exit Sub
            End If

            With ExcelObj.Application.Selection.Borders(iBorder)
                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~11")) > 0 Then
                    .LineStyle = 1
                    .ColorIndex = RGB(0, 0, 0)
                    .TintAndShade = 0
                End If
                .Weight = iWeight
            End With

        End Sub
        Private Sub PutColumnWidth(ByVal ws0 As Excel.Worksheet, ByVal iCol As Integer, ByVal iWidth As Double)
            ws0.Columns(iCol).Select()
            ExcelObj.Selection.ColumnWidth = iWidth
        End Sub

#End Region

#Region "Get ExcelSheet as Attachment(PreProduction Meeting) for Reply Mail"
        Private Function GenerateOpenXML_PPM(ByVal strBuyerPONo As String) As String
            Dim strOldValue, strValue, strContent As String
            Dim putBorder As Boolean = False
            Dim intLoop As Integer
            strContent = "" : strOldValue = "" : strValue = ""
            intLoop = 0
            ' ------ Load Data ----------------------------------------------------------------------------
            strQuery = "Exec [dbo].[sp_GetPPMDetails] " & _
                " @BuyerPONo = '" & Trim(strBuyerPONo) & "' "
            ds = CommonFxn.GetData(strQuery)
            If IsNothing(ds) Then Return ""
            If ds.Tables.Count < 2 Then Return ""
            If ds.Tables(0).Rows.Count < 1 Then Return ""
            If ds.Tables(1).Rows.Count < 1 Then Return "Activity Not Found"
            ' ---------------------------------------------------------------------------------------------

            '' ------------------ CREATE AND ACTIVATE EXCEL FILE ------------------------------
            openXMLCommon = New OpenXMLCommon(CommonFxn)
            If Not openXMLCommon.CreateExcelFile(strFilePath & strFileName) Then Return ""
            openXMLCommon.ActivateExcelFile()
            xlsDoc = openXMLCommon.SpreadSheet
            If IsNothing(xlsDoc) Then Return ""
            '' --------------------------------------------------------------------------------

            '' ----------------- BUILD STYLES -------------------------------------------------
            rowIndex = 1 : colIndex = 1 : styleIndex = ExcelStyle.StyleIndex.BoldAllCenter
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.None, xls.BorderStyleValues.Medium, _
                                                                    xls.BorderStyleValues.Medium, xls.BorderStyleValues.None)
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 18, "Calibri", True)

            styleIndexI = openXMLCommon.GenerateFontStyleByStyleID(styleIndexI, 11, "Calibri", True, True)

            styleIndex_10N = ExcelStyle.StyleIndex.Wrap
            styleIndex_10N = openXMLCommon.GenerateFontStyleByStyleID(styleIndex_10N, 10, "Calibri", False)
            styleIndex_10N = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_10N, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                        xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)
            styleIndex_11N = ExcelStyle.StyleIndex.Wrap
            styleIndex_11N = openXMLCommon.GenerateFontStyleByStyleID(styleIndex_11N, 11, "Calibri", False)
            'styleIndex_11N_Red = openXMLCommon.GenerateFontStyleByStyleID(styleIndex_11N, 11, "Calibri", False, False, xls.UnderlineValues.None, "Red")

            styleIndex_11N_BR = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11N, xls.BorderStyleValues.None, xls.BorderStyleValues.Medium, _
                                                                        xls.BorderStyleValues.None, xls.BorderStyleValues.None)
            styleIndex_11B = ExcelStyle.StyleIndex.BoldWrap
            styleIndex_11B = openXMLCommon.GenerateFontStyleByStyleID(styleIndex_11B, 11, "Calibri", True)

            styleIndex_16B = openXMLCommon.GenerateFontStyleByStyleID(styleIndex_16B, 16, "Calibri", True)
            '' --------------------------------------------------------------------------------------------

            ' ------ Format Report Header -----------------------------------------------------------------
            openXMLCommon.CreateCell("Sheet1", "Pre- Production Meeting Report", colIndex, rowIndex, 24, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 20, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 19, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 10, rowIndex)
            rowIndex += 1 : colIndex = 1

            ' Blank Row
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1 : colIndex = 1

            styleIndex = ExcelStyle.StyleIndex.Bold
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex)
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 11, "Calibri", True)

            ' Current Date
            openXMLCommon.CreateCell("Sheet1", "Date", colIndex, rowIndex, 24, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", CommonFxn.DateCheck.DateToString(Now, 1, True, True), colIndex, rowIndex, 20, , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 19, , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1 : colIndex = 1

            ' Vendor
            openXMLCommon.CreateCell("Sheet1", "Vendor", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(0).Rows(0)("Vendor")), colIndex, rowIndex, 20, , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 19, , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1 : colIndex = 1

            ' Customer
            openXMLCommon.CreateCell("Sheet1", "Customer", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(0).Rows(0)("Customer")), colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", 2, rowIndex, 2, rowIndex)
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1 : colIndex = 1

            ' Department
            openXMLCommon.CreateCell("Sheet1", "Customer Department", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(0).Rows(0)("Department")), colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", 2, rowIndex, 2, rowIndex)
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1 : colIndex = 1

            ' Meeting Location
            openXMLCommon.CreateCell("Sheet1", "Meeting Location", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", 2, rowIndex, 2, rowIndex)
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1 : colIndex = 1

            ' Blank Row
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1 : colIndex = 1

            ' Meeting Attended By
            openXMLCommon.CreateCell("Sheet1", "Meeting Attended By", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", 2, rowIndex, 2, rowIndex)
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1 : colIndex = 1

            ' Details of Attended By
            openXMLCommon.CreateCell("Sheet1", "From Indian Inc", colIndex, rowIndex, , , styleIndexI) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "From Vendor ", colIndex, rowIndex, , , styleIndexI) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Sub-Supplier (if required)", colIndex, rowIndex, , , styleIndexI)
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1 : colIndex = 1

            ' ----- Blank Rows -------------------------------------------------
            For i = 0 To 2
                openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
                rowIndex += 1
            Next
            ' ------------------------------------------------------------------

            ' Approved Sample Present
            openXMLCommon.CreateCell("Sheet1", "Approved Sample Present", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Yes (    ) / No  (   ) ", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", 2, rowIndex, 2, rowIndex)
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1

            ' Blank Row
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1 : colIndex = 1

            ' CA Sheet Created
            openXMLCommon.CreateCell("Sheet1", "CA Sheet Created", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Yes (    ) / No  (   ) ", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", 2, rowIndex, 2, rowIndex)
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1

            ' Blank Row
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1 : colIndex = 1

            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 16, "Calibri", True)
            'Puchase Order Details
            openXMLCommon.CreateCell("Sheet1", "Puchase Order Details", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 10, rowIndex)
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 20)
            rowIndex += 1 : colIndex = 1

            styleIndex = ExcelStyle.StyleIndex.BoldWrap
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                    xls.BorderStyleValues.Medium, xls.BorderStyleValues.Thin)

            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 11, "Calibri", True)
            styleIndex_11N_BR = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11N_BR, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Medium, _
                                                                    xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)

            'Print PO SKU Header
            openXMLCommon.CreateCell("Sheet1", "SKU#", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Holograme Number", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "SKU Description", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Customer PO Number", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Order Qty.", colIndex, rowIndex, 11, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Item Type", colIndex, rowIndex, 12, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Ex-Factory Date", colIndex, rowIndex, 11, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Delivery Date", colIndex, rowIndex, 11, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Testing Validity", colIndex, rowIndex, 14, , styleIndex) : colIndex += 1
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Medium, _
                                                                    xls.BorderStyleValues.Medium, xls.BorderStyleValues.Thin)
            openXMLCommon.CreateCell("Sheet1", "Base Material", colIndex, rowIndex, 13, , styleIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 45)
            rowIndex += 1 : colIndex = 1

            'Print PO SKU Details
            strOldValue = Trim(ds.Tables(0).Rows(0)("SKU"))
            styleIndex_11N = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11N, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                    xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)
            While intLoop < ds.Tables(0).Rows.Count
                strOldValue = Trim(ds.Tables(0).Rows(intLoop)("SKU"))
                If (strOldValue <> strValue) Then
                    openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(0).Rows(intLoop)("SKU")), colIndex, rowIndex, , "General", styleIndex_10N) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(0).Rows(intLoop)("Holograme")), colIndex, rowIndex, , , styleIndex_10N) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(0).Rows(intLoop)("ItemDescr")), colIndex, rowIndex, , , styleIndex_10N) : colIndex += 1
                    strValue = Trim(ds.Tables(0).Rows(intLoop)("SKU"))
                Else
                    openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                End If
                openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(0).Rows(intLoop)("BuyerPONo")), colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(0).Rows(intLoop)("Qty")), colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(0).Rows(intLoop)("ItemType")), colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(intLoop)("Exfactory"), 1, True, True), colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(intLoop)("ConfirmDelDt"), 1, True, True), colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1

                ' ----- Test Report --------------------------------------------
                Dim intTestValid = CommonFxn.DateCheck.GetDatesDifference(ds.Tables(0).Rows(intLoop)("TestingValidity"), ds.Tables(0).Rows(intLoop)("TestReportCompareDate"))
                intTestValid = IIf(intTestValid > 0, -1, IIf(intTestValid < 0, 1, 0))
                openXMLCommon.CreateCell("Sheet1", CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(intLoop)("TestingValidity"), 1, True, True), colIndex, rowIndex, , , IIf(intTestValid < 0, styleIndex_11N_Red, styleIndex_11N)) : colIndex += 1
                ' --------------------------------------------------------------

                openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(0).Rows(intLoop)("BaseMaterial")), colIndex, rowIndex, , , styleIndex_11N_BR)
                rowIndex += 1 : colIndex = 1
                intLoop += 1
            End While


            ' ----- Blank Rows -------------------------------------------------
            ' Row 1
            styleIndex_11N = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11N, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                   xls.BorderStyleValues.Thin, xls.BorderStyleValues.Medium)
            For i = 0 To 8
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            Next
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11N, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Medium, _
                                                                   xls.BorderStyleValues.Thin, xls.BorderStyleValues.Medium))
            rowIndex += 1 : colIndex = 10
            ' Row 2
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11N, xls.BorderStyleValues.None, xls.BorderStyleValues.Medium, _
                                                                        xls.BorderStyleValues.None, xls.BorderStyleValues.None))
            rowIndex += 1
            ' Row 3
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11N, xls.BorderStyleValues.None, xls.BorderStyleValues.Medium, _
                                                                        xls.BorderStyleValues.None, xls.BorderStyleValues.None))
            rowIndex += 1 : colIndex = 1
            ' ------------------------------------------------------------------
            styleIndex_11N = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11N, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                  xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)

            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 16, "Calibri", True)
            'TnA Details
            openXMLCommon.CreateCell("Sheet1", "Time & Action ", colIndex, rowIndex, , , styleIndex_16B)
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11N, xls.BorderStyleValues.None, xls.BorderStyleValues.Medium, _
                                                            xls.BorderStyleValues.None, xls.BorderStyleValues.None))
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 20)
            rowIndex += 1 : colIndex = 1

            'Print PO TnA Header
            styleIndex_11B = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11B, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                               xls.BorderStyleValues.Medium, xls.BorderStyleValues.Thin)
            openXMLCommon.CreateCell("Sheet1", "Activity", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Target Date", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Agreed Target Date", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Remarks", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11B, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Medium, _
                                                                               xls.BorderStyleValues.Medium, xls.BorderStyleValues.Thin))
            openXMLCommon.CreateMergedCells("Sheet1", 4, rowIndex, 10, rowIndex)
            'openXMLCommon.SetRowHeight("Sheet1", rowIndex, 30)
            rowIndex += 1 : colIndex = 1

            'Print PO TnA Details
            intLoop = 0
            While intLoop < ds.Tables(1).Rows.Count
                openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(1).Rows(intLoop)("Activity")), colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", CommonFxn.DateCheck.DateToString(ds.Tables(1).Rows(intLoop)("TargetDate"), 1, True, True), colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex_11N_BR)
                openXMLCommon.CreateMergedCells("Sheet1", 4, rowIndex, 10, rowIndex)
                rowIndex += 1 : colIndex = 1
                intLoop += 1
            End While

            ' ----- Blank Rows -------------------------------------------------
            styleIndex_11N = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11N, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                  xls.BorderStyleValues.Thin, xls.BorderStyleValues.Medium)
            ' Row 1
            For i = 0 To 8
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            Next
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11N, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Medium, _
                                                                   xls.BorderStyleValues.Thin, xls.BorderStyleValues.Medium))
            openXMLCommon.CreateMergedCells("Sheet1", 4, rowIndex, 10, rowIndex)
            rowIndex += 1
            ' Row 2
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11N, xls.BorderStyleValues.None, xls.BorderStyleValues.Medium, _
                                                                   xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin))
            rowIndex += 1 : colIndex = 1
            ' ------------------------------------------------------------------

            ' ----- Rebuild Style ----------------------------------------------
            styleIndex_11N = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11N, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                      xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)

            styleIndex_11B = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11B, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                   xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)
            styleIndex_16B = ExcelStyle.StyleIndex.BoldAllCenter
            styleIndex_16B = openXMLCommon.GenerateFontStyleByStyleID(styleIndex_16B, 16, "Calibri", True)
            styleIndex_16B = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_16B, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                   xls.BorderStyleValues.Medium, xls.BorderStyleValues.Thin)
            ' ------------------------------------------------------------------

            'For Point Discuss Area
            openXMLCommon.CreateCell("Sheet1", "Points Discussed", colIndex, rowIndex, , , styleIndex_16B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_16B) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 2, rowIndex)
            openXMLCommon.CreateCell("Sheet1", "Plan of Action", colIndex, rowIndex, , , styleIndex_16B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", 3, rowIndex, 10, rowIndex)
            rowIndex += 1 : colIndex = 1

            'For Tolerence Level
            openXMLCommon.CreateCell("Sheet1", "Tolerence Level", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 2, rowIndex)
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N_BR)
            openXMLCommon.CreateMergedCells("Sheet1", 3, rowIndex, 10, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 24)
            rowIndex += 1 : colIndex = 1

            ' Blank Row
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 2, rowIndex)
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N_BR)
            openXMLCommon.CreateMergedCells("Sheet1", 3, rowIndex, 10, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 24)
            rowIndex += 1 : colIndex = 1


            'For Critical issues
            openXMLCommon.CreateCell("Sheet1", "Critical issues ", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 2, rowIndex)
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N_BR)
            openXMLCommon.CreateMergedCells("Sheet1", 3, rowIndex, 10, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 24)
            rowIndex += 1 : colIndex = 1


            ' Blank Row
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 2, rowIndex)
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N_BR)
            openXMLCommon.CreateMergedCells("Sheet1", 3, rowIndex, 10, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 24)
            rowIndex += 1 : colIndex = 1


            'For Amendments 
            openXMLCommon.CreateCell("Sheet1", "Amendments ", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 2, rowIndex)
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N_BR)
            openXMLCommon.CreateMergedCells("Sheet1", 3, rowIndex, 10, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 24)
            rowIndex += 1 : colIndex = 1

            ' ----- Blank Rows -------------------------------------------------
            For i = 0 To 18

                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 2, rowIndex)
                openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N_BR)
                openXMLCommon.CreateMergedCells("Sheet1", 3, rowIndex, 10, rowIndex)
                openXMLCommon.SetRowHeight("Sheet1", rowIndex, 24)
                rowIndex += 1 : colIndex = 1
            Next
            ' ------------------------------------------------------------------

            'For Signature
            styleIndex_11B = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11B, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                               xls.BorderStyleValues.Thin, xls.BorderStyleValues.Medium)
            openXMLCommon.CreateCell("Sheet1", "Sign Indian Inc Representative ", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 2, rowIndex, 3, rowIndex)
            openXMLCommon.CreateCell("Sheet1", "Sign Vendor Representative", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 4, rowIndex, 5, rowIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11B, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Medium, _
                                                                   xls.BorderStyleValues.Thin, xls.BorderStyleValues.Medium))
            openXMLCommon.CreateMergedCells("Sheet1", 6, rowIndex, 10, rowIndex)
            openXMLCommon.CloseExcelFile("Sheet1")
            Return strFileName

        End Function

#End Region
#Region "Get HTML Link"
        Private Function GetHTMLLink() As String
            Dim sValue, sPath, strWebPath, sTemp, sPONo, sInspectionDt, arrParam() As String
            Dim dtQRHead As DataTable
            arrParam = strBuyerPONo.Split(",")
            If (arrParam.Length > 1) Then
                sPONo = arrParam(0)
                sInspectionDt = arrParam(1)
            Else
                sPONo = strBuyerPONo
                sInspectionDt = ""
            End If
            ' ------ Load Data ----------------------------------------------------------------------------
            strQuery = " select top 1 QRHdr.pRowID,QRHdr.ActivityID,QRHdr.CustomerID,QRHdr.VendorID,QRHdr.QRID,QRHdr.InspectorID,isnull(QRHdr.VendorAppectanceByEmail,'')VendorAppectanceByEmail " & _
                       " from QRFeedbackhdr QRHdr left join QRPOItemdtl QRDtl on QRHdr.pRowID=QRDtl.QRHdrID " & _
                       " left join POItemDtl on POItemDtl.pRowID=QRDtl.POItemDtlRowID " & _
                       " left join POitemHdr on POitemHdr.pRowID=POItemDtl.POitemHdrID " & _
                       " left join POHdr on POHdr.pRowID=POitemHdr.POID  " & _
                       " where 1=1 and POHdr.BuyerPONo='" & sPONo & "' "
            Select Case strRptType
                Case "INLINE"
                    strQuery &= " and QRHdr.ActivityID='SYS0000001'  "
                Case "MIDLINE"
                    strQuery &= " and QRHdr.ActivityID='SYS0000002'  "
                Case "FINAL"
                    strQuery &= " and QRHdr.ActivityID='SYS0000003'  "
            End Select
            If (sInspectionDt <> "") Then
                strQuery &= " and QRHdr.inspectiondt='" & sInspectionDt & "'  "
            End If
            strQuery &= " order by QRHdr.pRowID desc "
            ds = CommonFxn.GetData(strQuery)
            If IsNothing(ds) OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then Return ""
            dtQRHead = ds.Tables(0)
            If dtQRHead.Rows.Count < 0 Then Return ""
            sValue = "" : sPath = "" : strWebPath = ""
            strWebPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebGlobal)
            'strWebPath = Request.Url.Segments(1)
            'sTemp = (Request.Url.ToString().Split(strWebPath))(0).ToString()

            sPath = Trim(dtQRHead.Rows(0).Item("pRowID")) & "|" & Trim(dtQRHead.Rows(0).Item("VendorAppectanceByEmail"))
            sPath = CommonFxn.EncrypStr(sPath)
            ' sPath = sTemp + strWebPath & "QR/InspectionReportEntryViaHTML.aspx" & "?Session=" & sPath
            sPath = strWebPath & "QR/InspectionReportEntryViaHTML.aspx" & "?Session=" & sPath

            '============== Set Link in Msg Body ==========================
            sValue = ""
            sValue = "<p style='font-size: 12px'> Please " & _
                 " <a style='color: red; font-weight: bold' href='" & sPath & "'> Click here" & "</a>" & _
                 " " & " to review the Inspection details and results. </p>"
            sValue = sValue & "<p style='font-size: 12px'> If above link not work then copy and paste below link in your browser..</p> " & _
                 " " & _
                 " <p>" & sPath & "  </p>"
            Return sValue
        End Function
        Private Function GetCASheet() As String
            Dim sValue, sPath, strWebPath, sPONo As String
            Dim dtQRHead As DataTable
            ' arrParam = strBuyerPONo.Split(",")
            sPONo = strBuyerPONo

            ' ------ Load Data ----------------------------------------------------------------------------
            strQuery = "select top 1 * from Enclosures where 1=1 and ContextType='11' and EnclType='05' and recEnable=1 and ContextID in (Select pRowID from ItemMst where IntroBy=1 and IntroCode='" + sPONo + "')  Order by pRowID desc"

            ds = CommonFxn.GetData(strQuery)
            If IsNothing(ds) OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then Return ""
            dtQRHead = ds.Tables(0)
            If dtQRHead.Rows.Count < 0 Then Return ""
            sValue = "" : sPath = "" : strWebPath = ""
            strWebPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebGlobal)
            sPath = strWebPath & "/Helps/DownloadFile.aspx?FileName=Output/Enclousers/" & dtQRHead.Rows(0).Item("ImageName").ToString() + "&PathToken=" + dtQRHead.Rows(0).Item("ImagePathID").ToString()

            sValue = "Please click on below URL for Open or Download CA Sheet Enclosure file..<br/>" & _
                "For CA Sheet URL- <a href='" + sPath + "'>Click here</a><br/><br/>" & _
                "If above Link not work then copy below Url and paste in your browser..<br/><br/>" + sPath & _
                "<br/><br/><br/><br/>" & _
                "<p><b>Thanks Regards<br/>" & _
                "Buyerease</b></p>"
            Return sValue
        End Function
#End Region

        Private Function SendReport(ByVal strReceiptEmail As String, ByVal strSubject As String, ByVal strFileName As String, ByVal strBody As String) As Boolean
            Dim blnStatus As Boolean
            blnStatus = False
            RepMail = New RepFxnMail(CommonFxn, strOptionID)
            If Not RepMail.PrepareToSend() Then Return False
            If Not RepMail.SendMail(strReceiptEmail, strSubject, strFileName, strBody) Then Return False
            Return True
        End Function


#Region " Offline Inspection Send Intimation "
        ' This Region added by mohit on 28 Apr 2015 to automatically send Email after Login if (Offline Inspection Accepted and synchronized)
        ' Indian Inc Requirement

        Sub SendIntimation()

            Dim intInspectionMode, intInspectionPrintFormat, intVendorAcceptance, iReportFormat As Integer
            Dim dtHdr, dtItemHdr, dtEmail As DataTable
            Dim strQry As String = String.Empty
            Dim blnHtmlLinkEnable As Boolean
            Dim ds, DataSet As DataSet
            'Dim POFxn As POClass

            ' ----- Initialize Objects -----------------------------------------
            'CommonFxn = HttpContext.Current.Session("CommonFxn")
            'FrontObject = New FrontCommon(CommonFxn)
            'POFxn = New POClass(CommonFxn)
            ' ------------------------------------------------------------------

            ' ----- Get Inspection List for which Email needs to be send -------
            strQry = "Select pRowID " & _
                " From QRFeedBackHdr hdr " & _
                " Where Sync_Status > 2 And VendorAcceptanceIntimation IS Null And VendorAcceptanceIntimation_Offline IS NULL " & _
                " And Status in ('20','40','45','50','60','62','65')"
            ds = CommonFxn.GetData(strQry)
            If ds Is Nothing OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then Exit Sub
            ' ------------------------------------------------------------------


            For i = 0 To ds.Tables(0).Rows.Count - 1

                ' -- Load QR Feedback Hdr Details -----------------------------------
                strQry = " SELECT QRHdr.pRowID, QRHdr.POType, QRHdr.InspectionDt, ISNULL(sysStatus.MainDescr,'') As StatusDescr, " & _
                    " ISNULL(QRHdr.ActivityID, '') as ActivityID, ISNULL(gdAct.MainDescr,'') As Activity, " & _
                    " ActivityAbbrv = (CASE WHEN ISNULL(gdAct.Abbrv,'') <> '' Then ISNULL(gdAct.Abbrv,'') ELSE ISNULL(gdAct.MainDescr,'') END), " & _
                    " ISNULL(QRHdr.CustomerID,'') as CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                    " CustomerAbbrv = (CASE WHEN ISNULL(Cust.Abbrv,'') <> '' Then ISNULL(Cust.Abbrv,'') ELSE ISNULL(Cust.DisplayName,'') END), " & _
                    " ISNULL(QRHdr.CompanyID,'') as CompanyID, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                    " ISNULL(QRHdr.VendorID, '') as VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                    " VendorAbbrv = (CASE WHEN ISNULL(Ven.Abbrv,'') <> '' Then ISNULL(Ven.Abbrv,'') ELSE ISNULL(Ven.DisplayName,'') END), " & _
                    " ISNULL(QRHdr.VendorAddress, '') as VendorAddressID, ISNULL(VenAdd.DisplayName, '') as VendorAddress, QRHdr.VendorContact," & _
                    " ISNULL(shQR.UserName,'') As QR, ISNULL(sdQR.UserName,'') as Inspector, " & _
                    " ISNULL(QRHdr.VendorAcceptancePrintFormate,'') As VendorAcceptancePrintFormate, " & _
                    " ISNULL(QRHdr.InvoiceNo,'') As InvoiceNo, ISNULL(QRHdr.NextActivityID,'') As NextActivityID, QRHdr.NextActivityPlanDate, " & _
                    " ISNULL(QRHdr.InspectionMode,0) As InspectionMode, QRHdr.Status, QRHdr.recDt," & _
                    " OthIntimationQRHdrID = ISNULL((SELECT Max(QRInt.QRHdrID) " & _
                    "                       FROM QRPOIntimationDetails QRInt " & _
                    "                       INNER JOIN QRFeedBackHdr QRHdr2 ON QRHdr2.pRowID = QRInt.QRHdrID " & _
                    "                       WHERE ISNULL(QRInt.EmailID,'') <> '' " & _
                    "                           AND QRHdr2.CustomerID = QRHdr.CustomerID " & _
                    "                       	AND QRHdr2.VendorID = QRHdr.VendorID " & _
                    "                       	AND QRHdr2.pRowID <> QRHdr.pRowID),'') " & _
                    " FROM QRFeedbackHdr QRHdr " & _
                    " LEFT JOIN sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status) " & _
                    " LEFT JOIN AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
                    " LEFT JOIN AssoHeader Co On CO.pRowID = QRHdr.CompanyID " & _
                    " LEFT JOIN AssoHeader Ven On Ven.pRowID = QRHdr.VendorID " & _
                    " LEFT JOIN AssoAddress VenAdd On VenAdd.pRowID = QRHdr.VendorAddress And VenAdd.AssoMainID = '02' " & _
                    " LEFT JOIN SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID " & _
                    " LEFT JOIN SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
                    " LEFT JOIN GenMst gdAct On gdAct.pGenRowID = QRHdr.ActivityId  " & _
                    " WHERE QRHdr.pRowID = '" & Trim(ds.Tables(0).Rows(i).Item("pRowID")) & "'"
                ' -------------------------------------------------------------------
                DataSet = CommonFxn.GetData(strQry)
                If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 Then Continue For
                dtHdr = DataSet.Tables(0)
                intInspectionMode = Val(dtHdr.Rows(0).Item("InspectionMode"))


                ' -- Load Inspection Report PO Item Details -------------------------
                strQry = "SELECT QRItem.pRowID, QRItem.POItemDtlRowID, QRItem.QRHdrID, QRItem.QRPOItemHdrID, " & _
                    " QRItem.AvailableQty, QRItem.AcceptedQty, " & _
                    " " & _
                    " ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As PONO, " & _
                    " ISNULL(PO.IIPONo,'') As IIPONo, ISNULL(PO.pRowID,'') As POID, PO.POType, " & _
                    " ISNULL(DtlItm.ItemDescr,'') As ItemDescr, ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef," & _
                    " ISNULL(Hdr.CustomerItemDescr,'') As CustomerItemDescr, ISNULL(Hdr.VendorItemRef,'') As VendorItemRef, " & _
                    " " & IIf(intInspectionMode < 4, "ISNULL(Dtl.OrderQty, 0)", " ISNULL(POTnA.ReqdQty, 0) ") & " As OrderQty, " & _
                    " ISNULL(Dtl.ColorID,'') As ColorID, ISNULL(genClr.MainDescr,'') As ColorDescrDtl, ISNULL(mm.ItemDescr,'') As BaseMatDescr," & _
                    " " & _
                    " ISNULL(QRItem.BaseMaterialID, '') As QRItemBaseMaterialID, ISNULL(QRItemMM.ItemDescr, '') As QRItemBaseMaterialDs, " & _
                    " ISNULL(QRItem.BaseMaterial_AddOnInfo, '') As QRItemBaseMaterial_AddOnInfo, " & _
                    " " & _
                    " ISNULL((Select Top 1 gdSz.SizeGroupDescr From POItemDtlSizeDtl poSz " & _
                    "           Inner Join GenSizeGroupMst gdSz on gdSz.pRowID = poSz.ItemSizeID " & _
                    "           Where poSz.POItemDtlID = Dtl.pRowID And poSz.SetSizeID is null),'') As SizeDescr, " & _
                    " ISNULL(DtlItm.SizeGroupID,'') As ItemSizeGroupID, " & _
                    " ISNULL(DtlItm.ItemNo,'') As ItemNo, ISNULL(DtlItm.ItemBriefDescr,'') As ItemBriefDescr " & _
                    " FROM QRPOItemDtl QRItem " & _
                    " INNER JOIN QRPOItemHdr QRItemHdr On QRItemHdr.pRowID = QRItem.QRPOItemHdrID  " & _
                    " INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRItemHdr.QRHdrID " & _
                    " INNER JOIN POItemDtl Dtl on Dtl.pRowID = QRItem.POItemDtlRowID " & _
                    " INNER JOIN POItemHdr Hdr on Hdr.pRowID = Dtl.PoitemhdrID  " & _
                    " INNER JOIN POHdr PO on PO.pRowID = Hdr.POID  " & _
                    " LEFT JOIN vwMaterialMst QRItemMM On QRItemMM.pRowID = QRItemHdr.BaseMaterialID " & _
                    " LEFT JOIN ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID " & _
                    " LEFT JOIN POTnA on POTnA.POItemDtlRowID = Dtl.pRowID And POTnA.ActivityID = QRHdr.ActivityID " & _
                    "                               " & IIf(intInspectionMode > 3, "AND ISNULL(QRItemHdr.BaseMaterialID, '') = ISNULL(POTnA.MaterialID,'')", "") & "  " & _
                    " LEFT JOIN vwMaterialMst mm On mm.pRowID = DtlItm.BaseMatID " & _
                    " LEFT JOIN GenMst genClr On genClr.pGenRowID = Dtl.ColorID And genClr.GenID = '010' " & _
                    " WHERE QRItem.QRHdrID = '" & Trim(ds.Tables(0).Rows(i).Item("pRowID")) & "' " & _
                     " ORDER BY " & IIf(intInspectionMode > 3, " ISNULL(QRItemHdr.BaseMaterialID, ''), ", "") & " " & _
                    "       QRItem.QRPOItemHdrID, QRItem.pRowID "
                ' -------------------------------------------------------------------

                ' -- Load Inspection Intimation Details -----------------------------
                strQry &= "               " & Chr(253) & "                " & _
                    " SELECT pRowID, ISNULL(ID,'') As ID, ISNULL(Name,'') AS Name, EmailID,  " & _
                    " recType, IsLink, IsReport, IsHtmlLink, 1 As IsSelected, 0 As recDirty" & _
                    " FROM QRPOIntimationDetails " & _
                    " WHERE QRHdrID = '" & Trim(ds.Tables(0).Rows(i).Item("pRowID")) & "' "
                ' -------------------------------------------------------------------

                DataSet = CommonFxn.GetData(strQry)
                If IsNothing(DataSet) OrElse DataSet.Tables.Count < 2 Then Continue For
                dtItemHdr = DataSet.Tables(0)
                dtEmail = DataSet.Tables(1)

                '0~Not Required|2~Intimation Only|6~Vendor Acceptance Required
                intVendorAcceptance = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.VendorAcceptance, Trim(dtHdr.Rows(0).Item("ActivityID")))
                If blnHtmlLinkEnable Then blnHtmlLinkEnable = intVendorAcceptance > 5

                '0~Format1|1~Format2
                intInspectionPrintFormat = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.InspectionPrintFormat, Trim(dtHdr.Rows(0).Item("ActivityID")))

                iReportFormat = IIf(Trim(dtHdr.Rows(0).Item("VendorAcceptancePrintFormate")) = "", intInspectionPrintFormat, Trim(dtHdr.Rows(0).Item("VendorAcceptancePrintFormate")))


                ' Send Mail
                strQry = POFxn.QualityReport_SendIntimationViaMail(dtHdr.Rows(0), dtItemHdr, dtEmail, intVendorAcceptance, iReportFormat, "", False, False, True)
                'If Trim(strQry) <> "" Then Continue For 'Error returned from function


                ' -- Update Into QRFeedbackHdr Details ------------------------------
                strQry = "UPDATE QRFeedbackHdr SET " & _
                    " VendorAcceptanceIntimation = getdate(), VendorAcceptancePrintFormate = '" & iReportFormat & "', " & _
                    " VendorAcceptanceIntimation_Offline = getDate(), " & _
                    " VendorAcceptanceOn = NULL, VendorAcceptanceComment = NULL, " & _
                    " VendorAcceptanceHostAddress = NULL, VendorAppectanceByEmail = NULL, " & _
                    " VendorAppectanceByID = NULL, VendorAppectanceByName = NULL " & _
                    " WHERE pRowID = '" & Trim(ds.Tables(0).Rows(i).Item("pRowID")) & "' "

                If CommonFxn.ExecuteQuery(strQry) < 0 Then Continue For
                ' -------------------------------------------------------------------

            Next

        End Sub

#End Region

        Protected Sub Page_Unload(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Unload

        End Sub

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('EXCELREPORT', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace
