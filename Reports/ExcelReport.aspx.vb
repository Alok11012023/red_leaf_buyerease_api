Imports xls = DocumentFormat.OpenXml.Spreadsheet
Imports DocumentFormat.OpenXml.Packaging

Namespace BuyerEaseBH

    Partial Class ExcelReport
        Inherits System.Web.UI.Page
        Private MISReportFx As MISReports
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Dim Excel As DebitNote_Excel
        Dim CommonXML As New XMLCommon
        Public POFxn As POClass
        Public CommonHTML As New HTMLCommon

        Private openXMLCommon As OpenXMLCommon
        Private xlsDoc As SpreadsheetDocument
        Private inspExcel As Inspection_Excel
        Public getDigitalSign_ As String = ""
        Public ds, ds1, ds2, ds3 As DataSet
        Public dtImage As DataTable
        Public intReqFrom, intDtFormat As Integer
        Public strOptionID, strpRowID, prowid, strParamInfo, strQuery, strQueryDefect, strAttachment, strMoreCriteria, strReportName, strRptType, _
            strFilePath, strFileName, strRedirectPath, strPoItemNo, str As String
        Private colIndex, rowIndex, styleIndex, styleIndexI, styleIndexNEW, styleIndexII, styleIndex_11N, styleIndex_10N, styleIndex_11B, styleIndex_16C, styleIndex_16B, _
           styleIndex_11N_BR, styleIndex_11N_Red As Integer
        Public dr() As DataRow
        '------------------------------------------------------------------------------------       
        Dim intReportMode As Integer
        Dim ExcelObj As Excel.Application
        Dim ws1, ws2 As Excel.Worksheet
        Dim strExcelFilePath, strExcelFileName As String
        '------------------------------------------------------------------------------------
        Public blnDrillStop, blnRefresh As Boolean
        '  Private colIndex, rowIndex, styleIndex As Integer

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
            prowid = Request("strpRowID")
            strOptionID = Request("OptionID")
            strParamInfo = Request("ParamInfo")
            strRptType = Request("rptType")
            strPoItemNo = Request("Item")
            strMoreCriteria = Trim(Request("MoreCriteria"))

            If strRptType = "DNSHEEDIVINE_XL" Then

            Else
                If Not CommonFxn.CheckUserState(Request.RawUrl, Mid(strOptionID, 1, 6)) Then
                    Session("CommonFxn") = CommonFxn
                    Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
                End If
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            '--------------------------------------------------------------------
            ' Make(File)
            strAttachment = ""
            If intReportMode = 0 Then           ' Make Excel File
                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~12")) < 1 Then
                    ExcelObj = New Excel.Application
                    strAttachment = MakeExcelFile()
                ElseIf Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~12")) < 2 Then
                    strAttachment = MakeHTMLFile()
                Else
                    strAttachment = MakeOpenXMLFile()
                    'strAttachment = MakeXMLFile()
                End If

                strRedirectPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Temp/" & strAttachment
                Response.Redirect(strRedirectPath)
            End If
            Me.Title = strFileName


        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " Make Excel File "
        Private Function MakeExcelFile() As String

            '==== Open Excel File ====================================================
            Select Case strRptType
                Case "XLS_COMPLIANCEACTIONPLAN"
                    strReportName = "template.xls"
                Case "XLS_BLANK"
                    strReportName = "NewInspection_Entry" & ".xls"
                Case Else       '' "XLS_INSPREP"
                    strReportName = "INSPECTION_FORMAT_1" & ".xls"
            End Select

            ' -- Get File Path & Name -------------------------------------------
            strExcelFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Reports\Template\"
            strExcelFileName = strReportName

            ' -- Open Excel File -------------------------------------------
            ExcelObj.Workbooks.Open(strExcelFilePath & strExcelFileName)
            '=========================================================================

            '==== Fill Data ==========================================================
            Select Case strRptType
                Case "XLS_COMPLIANCEACTIONPLAN"
                    strFileName = "ComplianceActionPlan"
                    ws1 = ExcelObj.Worksheets(1)
                    Generate_ComplianceActionPlan()

                Case "XLS_BLANK"
                    strFileName = "Inspection_Entry"
                    ws1 = ExcelObj.Worksheets(1)
                    ws2 = ExcelObj.Worksheets(2)

                    LoadDetail_BlankInspection()
                    Format_BlankInspection_WS1_Header()
                    Format_BlankInspection_WS2_Header()
                Case Else       '' "XLS_INSPREP"
                    strFileName = "Inspection_Entry_" & strpRowID
                    ws1 = ExcelObj.Worksheets(1)
                    ws1.Select()
                    Generate_InspectionReport()
            End Select
            '=========================================================================

            '==== Save Excel File ====================================================
            strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp/"
            strFileName = strFileName & "_" & Format(Now, "yyyyMMddhhmmss") & ".xls"
            '' If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~01~11")) > 0 Then strFileName &= "x"
            Dim sFile As New SaveFile(CommonFxn)
            'sFile.SaveExcelFile(ws1, CommonFxn.DBValues("ServerUserName"), CommonFxn.DBValues("ServerPassword"), CommonFxn.DBValues("ServerDomain"), strFile)
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~11")) < 1 Then
                ExcelObj.ActiveWorkbook.SaveAs(strFilePath & strFileName)   ' Excel.XlFileFormat.xlExcel8()
            Else
                ExcelObj.ActiveWorkbook.SaveAs(strFilePath & strFileName, 56)   ' Excel.XlFileFormat.xlExcel8()
            End If
            '-------------------------------------------------------------------------
            ExcelObj.Quit() '.ActiveWorkbook.Close()
            '=========================================================================

            Return strFileName
        End Function

#End Region

#Region " Make XML File "
        Private Function MakeXMLFile() As String

            Dim strValue As String
            Dim intColLoop, intRowLoop, intRowLoopCount, intColLoopCount As Integer
            Dim sFileContent As New StringBuilder
            Dim sRowContent, sRowContentOld As String
            Dim vColindex As Integer = 1
            sRowContent = ""
            sRowContentOld = ""

            sFileContent = CommonXML.StartWorkbook(sFileContent, "", CommonFxn.User.Name)

            '==== Fill Data ==========================================================
            Select Case strRptType
                Case "XLS_COMPLIANCEACTIONPLAN"
                    strFileName = "ComplianceActionPlan"
                    GenerateXML_ComplianceActionPlan(sFileContent)
            End Select
            '=========================================================================

            '==== Finalizing XML =====================================================
            sFileContent = CommonXML.EndWorkbook(sFileContent)
            '=========================================================================

            '==== Save Excel File ====================================================
            strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp/"
            strFileName = strFileName & "_" & Format(Now, "yyyyMMddhhmmss") & ".xls"
            '' If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~01~11")) > 0 Then strFileName &= "x"
            CommonXML.CreateXMLFile(strFileName, strFilePath, sFileContent.ToString())
            '=========================================================================

            Return strFileName
        End Function


#End Region

#Region " Make OpenXML File "
        Private Function MakeOpenXMLFile() As String


            '==== Save Excel File ====================================================
            strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp/"
            '' If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~01~11")) > 0 Then strFileName &= "x"
            '-------------------------------------------------------------------------
            '=========================================================================

            '==== Fill Data ==========================================================
            Select Case strRptType
                Case "XLS_COMPLIANCEACTIONPLAN"
                    strFileName = "ComplianceActionPlan" & "_" & Format(Now, "yyyyMMddhhmmss") & ".xls"
                    GenerateOpenXML_ComplianceActionPlan()

                Case "XLS_BLANK"
                    strFileName = "Inspection_Entry" & "_" & Format(Now, "yyyyMMddhhmmss") & ".xls"
                    inspExcel = New Inspection_Excel(CommonFxn, strFilePath, strFileName)
                    '    inspExcel.CreateBlankInspection(strParamInfo)
                Case "DNSHEEDIVINE_XL"
                    strFileName = "Commission Note" & "_" & Format(Now, "yyyyMMddhhmmss") & ".xls"
                    '---------------Load Data---------------------------------------------------------
                    LoadData_CommissionNote()
                    If IsNothing(ds) Then Exit Function
                    If ds.Tables.Count < 2 Then Exit Function
                    If ds.Tables(0).Rows.Count < 1 Then Exit Function 'Header 
                    '    ' -----------------------------------------------------------------

                    '    ' ------ Initialize EXCEL -----------------------------------------
                    GenerateOpenXML_Commission(strOptionID)
                Case Else       '' "XLS_INSPREP"
                    strFileName = "Inspection_Entry" & IIf(Trim(strpRowID) <> "", "_" & strpRowID, "") & "_" & Format(Now, "yyyyMMddhhmmss") & ".xls"
                    inspExcel = New Inspection_Excel(CommonFxn, strFilePath, strFileName)
                    inspExcel.Generate_InspectionReport(strParamInfo)
            End Select
            '=========================================================================

            Return strFileName
        End Function
        Private Function GenerateOpenXML_ComplianceActionPlan() As String
            Dim strValue, strContent As String
            Dim putBorder As Boolean = False
            strContent = ""
            ' ------ Load Data ----------------------------------------------------------------------------
            strQuery = "Exec [dbo].[ComplianceActionPlan_Print] " & _
                " @ComplianceHdrID = '" & Trim(strParamInfo) & "', " & _
                " @CompanyName = '" & Replace(CommonFxn.SystemValues.Item("CompanyName"), "'", "''") & "' "
            ds = CommonFxn.GetData(strQuery)
            If IsNothing(ds) Then Return ""
            If ds.Tables.Count < 3 Then Return ""
            If ds.Tables(0).Rows.Count < 1 Then Return ""
            ' ---------------------------------------------------------------------------------------------

            '' ------------------ CREATE AND ACTIVATE EXCEL FILE ------------------------------
            openXMLCommon = New OpenXMLCommon(CommonFxn)
            If Not openXMLCommon.CreateExcelFile(strFilePath & strFileName) Then Return ""
            openXMLCommon.ActivateExcelFile()
            xlsDoc = openXMLCommon.SpreadSheet
            If IsNothing(xlsDoc) Then Return ""
            '' --------------------------------------------------------------------------------

            rowIndex = 1 : colIndex = 1 : styleIndex = ExcelStyle.StyleIndex.BoldWrap
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                    xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)

            ' ------ Format Report Header -----------------------------------------------------------------
            openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(0).Rows(0).Item("CompanyName")).ToUpper(), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 5, rowIndex)

            styleIndex = ExcelStyle.StyleIndex.BoldWrapRightAlign
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                    xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)

            openXMLCommon.CreateCell("Sheet1", "CORRECTIVE ACTION PLAN (CAP)", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", 6, rowIndex, 11, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 20)

            styleIndex = ExcelStyle.StyleIndex.Default
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                    xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)

            strValue = Replace(Trim(CommonFxn.Company.Company.Item("Company_CIN")), "'", "''")
            If strValue <> "" Then
                strValue = "CIN: " & strValue
                rowIndex += 1 : colIndex = 1
                openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 11, rowIndex, , styleIndex)
                openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
            End If

            rowIndex += 1 : colIndex = 1
            openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(0).Rows(0).Item("CompanyAddress")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 5, rowIndex)

            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", 6, rowIndex, 11, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 60)

            rowIndex += 1 : colIndex = 1
            openXMLCommon.CreateCell("Sheet1", "PHONE: " & Trim(ds.Tables(0).Rows(0).Item("Phone")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 5, rowIndex)

            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", 6, rowIndex, 11, rowIndex)

            rowIndex += 1 : colIndex = 1
            openXMLCommon.CreateCell("Sheet1", "FAX: " & Trim(ds.Tables(0).Rows(0).Item("Fax")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 5, rowIndex)

            styleIndex = ExcelStyle.StyleIndex.DefaultRightAlign
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                    xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)

            openXMLCommon.CreateCell("Sheet1", "As On: " & CommonFxn.DateCheck.DateToString(Now, 1, True, True), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", 6, rowIndex, 11, rowIndex)

            '' ---------------------------------------------------------------------------------------------

            '' ------ Format Compliance Header -------------------------------------------------------------
            rowIndex += 1 : colIndex = 1 : styleIndex = ExcelStyle.StyleIndex.BoldWrap
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)

            openXMLCommon.CreateCell("Sheet1", "Vendor", colIndex, rowIndex, , , styleIndex)

            colIndex += 1 : styleIndex = ExcelStyle.StyleIndex.Default
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)

            openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(1).Rows(0).Item("VendorName")), colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 1, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 1, rowIndex)

            colIndex += 2 : styleIndex = ExcelStyle.StyleIndex.BoldWrap
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)

            openXMLCommon.CreateCell("Sheet1", "Audit No.", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 1, rowIndex)
            colIndex += 2 : styleIndex = ExcelStyle.StyleIndex.Default
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)

            openXMLCommon.CreateCell("Sheet1", FrontObject.removeZeros(ds.Tables(1).Rows(0).Item("pRowID"), 3), colIndex, rowIndex, , , styleIndex)

            colIndex += 1 : styleIndex = ExcelStyle.StyleIndex.BoldWrap
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)

            openXMLCommon.CreateCell("Sheet1", "Date", colIndex, rowIndex, , , styleIndex)

            colIndex += 1 : styleIndex = ExcelStyle.StyleIndex.Default
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)


            strValue = CommonFxn.DateCheck.DateToString(ds.Tables(1).Rows(0).Item("AuditDate"), 1, True, True)
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 1, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 2, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 3, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 3, rowIndex)
            '' ---------------------------------------------------------------------------------------------

            rowIndex += 1 : colIndex = 1 : styleIndex = ExcelStyle.StyleIndex.BoldWrap
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)

            openXMLCommon.CreateCell("Sheet1", "Auditor", colIndex, rowIndex, , , styleIndex) : colIndex += 1

            styleIndex = ExcelStyle.StyleIndex.Default
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                    xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)

            openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(1).Rows(0).Item("AuditorName")), colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 1, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 1, rowIndex) : colIndex += 2

            styleIndex = ExcelStyle.StyleIndex.BoldWrap
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)

            openXMLCommon.CreateCell("Sheet1", "Audit Type", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 1, rowIndex)
            colIndex += 2
            styleIndex = ExcelStyle.StyleIndex.Default
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)

            openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(1).Rows(0).Item("Compliance")) & " / " & Trim(ds.Tables(1).Rows(0).Item("AuditType")), colIndex, rowIndex, , , styleIndex)

            openXMLCommon.CreateCell("Sheet1", "", colIndex + 1, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 2, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 3, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 4, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 5, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 5, rowIndex)

            '' ------ Format Column Header -----------------------------------------------------------------

            rowIndex += 1 : colIndex = 1 : styleIndex = ExcelStyle.StyleIndex.BoldAllCenter
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                    xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)

            openXMLCommon.CreateCell("Sheet1", "SECTION", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 1, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 1, rowIndex) : colIndex += 2

            openXMLCommon.CreateCell("Sheet1", "CONCERN", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 2, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 2, rowIndex) : colIndex += 3

            openXMLCommon.CreateCell("Sheet1", "SUGGESTIONS", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 2, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 2, rowIndex) : colIndex += 3

            openXMLCommon.CreateCell("Sheet1", "TIME FRAME", colIndex, rowIndex, , , styleIndex) : colIndex += 1

            openXMLCommon.CreateCell("Sheet1", "VENDOR COMMENTS", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 1, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 1, rowIndex)
            '' ---------------------------------------------------------------------------------------------

            '' ------ Fill Grid ----------------------------------------------------------------------------
            Dim iLoop, iRow, iSectionSeq, iSubSectionSeq, iLastLoop As Integer
            iLoop = 0 : iRow = 8 : iLastLoop = 0 : styleIndex = ExcelStyle.StyleIndex.Wrap
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                    xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)

            While iLoop < ds.Tables(2).Rows.Count
                iSectionSeq = Val(ds.Tables(2).Rows(iLoop).Item("SectionSeq"))
                iSubSectionSeq = -1
                strValue = ""
                If Trim(ds.Tables(2).Rows(iLoop).Item("ComplianceID")) <> Trim(ds.Tables(2).Rows(iLoop).Item("ParentID")) Then

                    rowIndex += 1 : colIndex = 1 : styleIndex = ExcelStyle.StyleIndex.Bold
                    strValue = Trim(ds.Tables(2).Rows(iLoop).Item("SectionDesc"))
                    openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 1, rowIndex, , styleIndex)
                    openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)

                    styleIndex = ExcelStyle.StyleIndex.Wrap
                    styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                            xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)
                End If

                Do While iLoop < ds.Tables(2).Rows.Count
                    If Val(ds.Tables(2).Rows(iLoop).Item("SectionSeq")) <> iSectionSeq Then Exit Do

                    strValue = ""
                    If Val(ds.Tables(2).Rows(iLoop).Item("SubSectionSeq")) <> iSubSectionSeq Then
                        strValue = Trim(ds.Tables(2).Rows(iLoop).Item("SubSection"))
                    End If

                    rowIndex += 1 : colIndex = 1
                    openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
                    openXMLCommon.CreateCell("Sheet1", "", colIndex + 1, rowIndex, , , styleIndex)
                    openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 1, rowIndex) : colIndex += 2

                    openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(2).Rows(iLoop).Item("Concern")), colIndex, rowIndex, , , styleIndex)
                    openXMLCommon.CreateCell("Sheet1", "", colIndex + 1, rowIndex, , , styleIndex)
                    openXMLCommon.CreateCell("Sheet1", "", colIndex + 2, rowIndex, , , styleIndex)
                    openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 2, rowIndex) : colIndex += 3

                    openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(2).Rows(iLoop).Item("Cap")), colIndex, rowIndex, , , styleIndex)
                    openXMLCommon.CreateCell("Sheet1", "", colIndex + 1, rowIndex, , , styleIndex)
                    openXMLCommon.CreateCell("Sheet1", "", colIndex + 2, rowIndex, , , styleIndex)
                    openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 2, rowIndex) : colIndex += 3

                    openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1

                    openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
                    openXMLCommon.CreateCell("Sheet1", "", colIndex + 1, rowIndex, , , styleIndex)
                    openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 1, rowIndex)

                    openXMLCommon.SetRowHeight("Sheet1", rowIndex, 40)

                    iSubSectionSeq = Val(ds.Tables(2).Rows(iLoop).Item("SubSectionSeq"))

                    iLoop += 1
                    iLastLoop += 1
                Loop

            End While

            rowIndex += 1 : colIndex = 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 1, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 2, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 3, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 4, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 5, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 6, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 7, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 8, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 9, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + 10, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 10, rowIndex, styleIndex)
            ' ---------------------------------------------------------------------------------------------
            openXMLCommon.CloseExcelFile("Sheet1")
            Return strFileName

        End Function
#End Region

#Region " Make HTML File "
        Private Function MakeHTMLFile() As String
            Dim sFileContent As String
            sFileContent = ""


            '==== Fill Data ==========================================================
            Select Case strRptType
                Case "XLS_COMPLIANCEACTIONPLAN"
                    strFileName = "ComplianceActionPlan"
                    sFileContent = CommonHTML.BuildFileContent(GenerateHTML_ComplianceActionPlan())
            End Select
            '=========================================================================
            '==== Save Excel File ====================================================
            strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp/"
            strFileName = strFileName & "_" & Format(Now, "yyyyMMddhhmmss") & ".xls"
            CommonHTML.CreateHTMLFile(strFileName, strFilePath, sFileContent)
            '=========================================================================

            Return strFileName
        End Function
#End Region

#Region " Compliance Action Plan (CAP) "
        Private Sub Generate_ComplianceActionPlan()
            Dim strValue As String
            Dim iVal, iStartRowNo, iRowsConsumed As Integer

            ' ------ Load Data ----------------------------------------------------------------------------
            strQuery = "Exec [dbo].[ComplianceActionPlan_Print] " & _
                " @ComplianceHdrID = '" & Trim(strParamInfo) & "', " & _
                " @CompanyName = '" & Replace(CommonFxn.SystemValues.Item("CompanyName"), "'", "''") & "' "
            ds = CommonFxn.GetData(strQuery)
            If IsNothing(ds) Then Exit Sub
            If ds.Tables.Count < 3 Then Exit Sub
            If ds.Tables(0).Rows.Count < 1 Then Exit Sub
            ' ---------------------------------------------------------------------------------------------

            ' ------ Format Report Header -----------------------------------------------------------------
            PopulateCell(Trim(ds.Tables(0).Rows(0).Item("CompanyName")).ToUpper(), 1, 2, , 5, False, True, 11, 1, 1)
            PopulateCell(Trim(ds.Tables(0).Rows(0).Item("CompanyAddress")), 2, 2, , 5, True, False, 10, 1, 1)
            PopulateCell("PHONE: " & Trim(ds.Tables(0).Rows(0).Item("Phone")), 3, 2, , 5, False, False, 10, 1, 1)
            PopulateCell("FAX: " & Trim(ds.Tables(0).Rows(0).Item("Fax")), 4, 2, , 5, False, False, 10, 1, 1)

            PopulateCell(Trim("CORRECTIVE ACTION PLAN (CAP)").ToUpper(), 1, 6, , 9, False, True, 11, -4152, 1)
            PopulateCell("As On: " & CommonFxn.DateCheck.DateToString(Now, 1, True, True), 4, 7, , 9, False, False, 10, -4152, 1)
            PutBorder(1, 2, 4, 9, 2, 2, 2, 2, -1, -1)
            ' ---------------------------------------------------------------------------------------------

            ' ------ Format Compliance Header -------------------------------------------------------------
            PopulateCell("Vendor", 5, 2, , , False, True, 10, 1, 1)
            PopulateCell(Trim(ds.Tables(1).Rows(0).Item("VendorName")), 5, 3, , 4, False, False, 10, 1, 1)
            PopulateCell("Audit No.", 5, 5, , , False, True, 10, 1, 1)
            PopulateCell(FrontObject.removeZeros(ds.Tables(1).Rows(0).Item("pRowID"), 3), 5, 6, , , False, False, 10, 1, 1)
            PopulateCell("Date", 5, 7, , , False, True, 10, 1, 1)
            PopulateCell(CommonFxn.DateCheck.DateToString(ds.Tables(1).Rows(0).Item("AuditDate"), 1, True, True), 5, 8, , 9, False, False, 10, 1, 1)

            PopulateCell("Auditor", 6, 2, , , False, True, 10, 1, 1)
            PopulateCell(Trim(ds.Tables(1).Rows(0).Item("AuditorName")), 6, 3, , 4, False, False, 10, 1, 1)
            PopulateCell("Audit Type", 6, 5, , , False, True, 10, 1, 1)
            PopulateCell(Trim(ds.Tables(1).Rows(0).Item("Compliance")) & " / " & Trim(ds.Tables(1).Rows(0).Item("AuditType")), 6, 6, , 9, False, False, 10, 1, 1)
            PutBorder(5, 2, 6, 9, 2, 2, 2, 2, 2, 2)
            ' ---------------------------------------------------------------------------------------------

            ' ------ Format Column Header -----------------------------------------------------------------
            PopulateCell("Section".ToUpper(), 7, 2, , 3, False, True, 10, -4108, 1)
            PopulateCell("Concern".ToUpper(), 7, 4, , 6, False, True, 10, -4108, 1)
            PopulateCell("Time Frame".ToUpper(), 7, 7, , , False, True, 10, -4108, 1)
            PopulateCell("Vendor Comments".ToUpper(), 7, 8, , 9, False, True, 10, -4108, 1)
            PutBorder(7, 2, 7, 9, 2, 2, 2, 2, 2, 2)
            ' ---------------------------------------------------------------------------------------------

            ' ------ Set Column Width ---------------------------------------------------------------------
            PutColumnWidth(ws1, 1, 1)
            PutColumnWidth(ws1, 2, 6)
            PutColumnWidth(ws1, 3, 20)
            PutColumnWidth(ws1, 4, 8)
            PutColumnWidth(ws1, 5, 10)
            PutColumnWidth(ws1, 6, 8)
            PutColumnWidth(ws1, 7, 8)
            PutColumnWidth(ws1, 8, 8)
            PutColumnWidth(ws1, 9, 10)
            PutColumnWidth(ws1, 10, 1)
            ' ---------------------------------------------------------------------------------------------

            ' ------ Fill Grid ----------------------------------------------------------------------------
            Dim iLoop, iRow, iSectionSeq, iSubSectionSeq As Integer
            iLoop = 0 : iRow = 8
            While iLoop < ds.Tables(2).Rows.Count
                iSectionSeq = Val(ds.Tables(2).Rows(iLoop).Item("SectionSeq"))
                iSubSectionSeq = -1
                If Trim(ds.Tables(2).Rows(iLoop).Item("ComplianceID")) <> Trim(ds.Tables(2).Rows(iLoop).Item("ParentID")) Then
                    PopulateCell(Trim(ds.Tables(2).Rows(iLoop).Item("SectionDesc")), iRow, 2, , 3, False, True, 10, 1, 1)
                    iRow += 1
                End If

                Do While iLoop < ds.Tables(2).Rows.Count
                    If Val(ds.Tables(2).Rows(iLoop).Item("SectionSeq")) <> iSectionSeq Then Exit Do

                    strValue = ""
                    If Val(ds.Tables(2).Rows(iLoop).Item("SubSectionSeq")) <> iSubSectionSeq Then
                        strValue = Trim(ds.Tables(2).Rows(iLoop).Item("SubSection"))
                        PutBorder(iRow, 2, iRow, 9, 2, 2, -1, 2, 2, -1)
                    Else
                        PutBorder(iRow, 2, iRow, 3, 2, -1, -1, 2, 2, -1)
                        PutBorder(iRow, 4, iRow, 9, 2, 1, -1, 2, 2, -1)
                    End If

                    PopulateCell(strValue, iRow, 2, , 3, True, False, 10, 1, 1)
                    PopulateCell(Trim(ds.Tables(2).Rows(iLoop).Item("Cap")), iRow, 4, , 6, True, False, 9, 1, 1)
                    PopulateCell("", iRow, 8, , 9, True, False, 9, 1, 1)
                    iRow += 1

                    iSubSectionSeq = Val(ds.Tables(2).Rows(iLoop).Item("SubSectionSeq"))
                    iLoop += 1
                Loop
            End While
            PutBorder(iRow, 2, iRow, 9, -1, 2, -1, -1, -1, -1)
            ' ---------------------------------------------------------------------------------------------

        End Sub
        Private Sub GenerateXML_ComplianceActionPlan(ByVal sFileContent As StringBuilder)
            Dim strValue As String
            Dim iVal, iStartRowNo, iRowsConsumed As Integer

            ' ------ Load Data ----------------------------------------------------------------------------
            strQuery = "Exec [dbo].[ComplianceActionPlan_Print] " & _
                " @ComplianceHdrID = '" & Trim(strParamInfo) & "', " & _
                " @CompanyName = '" & Replace(CommonFxn.SystemValues.Item("CompanyName"), "'", "''") & "' "
            ds = CommonFxn.GetData(strQuery)
            If IsNothing(ds) Then Exit Sub
            If ds.Tables.Count < 3 Then Exit Sub
            If ds.Tables(0).Rows.Count < 1 Then Exit Sub
            ' ---------------------------------------------------------------------------------------------

            ' ------ Add Styles ---------------------------------------------------------------------------
            sFileContent = CommonXML.StartStyle(sFileContent)
            sFileContent = CommonXML.CreateNewStyle(sFileContent, "S1L", "FRHDRL", True, "Calibri", "Swiss", "12", "#000000", True, False, "", "0", False, "Left", "Top", "", "", True, True, False, True)
            sFileContent = CommonXML.CreateNewStyle(sFileContent, "S1C", "FRHDRC", True, "Calibri", "Swiss", "12", "#000000", True, False, "", "0", True, "Center", "Top", "", "", True, True, True, True)
            sFileContent = CommonXML.CreateNewStyle(sFileContent, "S1R", "FRHDRR", True, "Calibri", "Swiss", "12", "#000000", True, False, "", "0", False, "Right", "Top", "", "", True, True, False, True)
            sFileContent = CommonXML.CreateNewStyle(sFileContent, "S2L", "FRDTLL", True, "Calibri", "Swiss", "11", "#000000", False, False, "", "0", False, "Left", "Top", "", "", True, True, False, True)
            sFileContent = CommonXML.CreateNewStyle(sFileContent, "S2R", "FRDTLR", True, "Calibri", "Swiss", "11", "#000000", False, False, "", "0", False, "Right", "Top", "", "", True, True, False, True)
            sFileContent = CommonXML.CreateNewStyle(sFileContent, "BH", "BLHDR", True, "Calibri", "Swiss", "12", "#000000", True, False, "", "0", False, "Left", "Top", "", "", False, True, False, True)
            sFileContent = CommonXML.CreateNewStyle(sFileContent, "NWH", "NWHDR", True, "Calibri", "Swiss", "12", "#000000", True, False, "", "0", False, "Left", "Top", "", "", True, True, True, True)
            sFileContent = CommonXML.CreateNewStyle(sFileContent, "NW", "NW", True, "Calibri", "Swiss", "11", "#000000", True, False, "", "0", False, "Left", "Top", "", "", True, True, True, True)
            sFileContent = CommonXML.CreateNewStyle(sFileContent, "NWB", "NWD", True, "Calibri", "Swiss", "11", "#000000", True, False, "", "0", False, "Left", "Top", "", "", True, True, True, True)
            sFileContent = CommonXML.CreateNewStyle(sFileContent, "NWBRL", "NWBRL", True, "Calibri", "Swiss", "11", "#000000", False, False, "", "0", False, "Left", "Top", "", "", True, False, True, False)
            sFileContent = CommonXML.CreateNewStyle(sFileContent, "NWBRLT", "NWBRLT", True, "Calibri", "Swiss", "11", "#000000", False, False, "", "0", False, "Left", "Top", "", "", True, False, True, True)
            sFileContent = CommonXML.CreateNewStyle(sFileContent, "BAB", "BAB", True, "Calibri", "Swiss", "11", "#000000", True, False, "", "0", True, "Left", "Top", "", "", True, True, True, True)
            sFileContent = CommonXML.CreateNewStyle(sFileContent, "BABR", "BABR", True, "Calibri", "Swiss", "11", "#000000", True, False, "", "0", True, "Right", "Top", "", "", True, True, True, True)
            sFileContent = CommonXML.CreateNewStyle(sFileContent, "BA", "BA", True, "Calibri", "Swiss", "11", "#000000", False, False, "", "0", True, "Left", "Top", "", "", True, True, True, True)
            sFileContent = CommonXML.CreateNewStyle(sFileContent, "NBP", "NBP", True, "Calibri", "Swiss", "11", "#000000", False, False, "", "0", True, "Left", "Top", "", "", False, False, False, False)
            sFileContent = CommonXML.CreateNewStyle(sFileContent, "DBlack", "DBlack", True, "Calibri", "Swiss", 11, "Black", False, False, "", 0, True, "Left", "Top", "White", "Medium Date", True, True, True, True)
            sFileContent = CommonXML.EndStyle(sFileContent)
            ' ---------------------------------------------------------------------------------------------
            ' ------ Start Worksheet ----------------------------------------------------------------------
            sFileContent = CommonXML.StartWorksheet(sFileContent, "", "")
            ' ---------------------------------------------------------------------------------------------
            ' ------ Add Columns --------------------------------------------------------------------------
            sFileContent = CommonXML.SetColumnsWidth(sFileContent, True, "25.2576", "1")
            ' ---------------------------------------------------------------------------------------------

            rowIndex = 1 : colIndex = 1 : styleIndex = ExcelStyle.StyleIndex.Default

            ' ------ Format Report Header -----------------------------------------------------------------
            '' ------ Format Compliance Header -------------------------------------------------------------
            '--- Add Frist Row-----------------------------------------------------------------------------
            sFileContent = CommonXML.StartRows(sFileContent, 15)
            sFileContent = CommonXML.AddCell(sFileContent, 0, Trim(ds.Tables(0).Rows(0).Item("CompanyName")).ToUpper(), "C", "", "S1L", 3)
            sFileContent = CommonXML.AddCell(sFileContent, 0, Trim("CORRECTIVE ACTION PLAN (CAP)").ToUpper(), "C", "", "S1R", 3)
            sFileContent = CommonXML.EndRow(sFileContent)

            '----------------------------------------------------------------------------------------------
            '--- Add Second Row (Address) -----------------------------------------------------------------
            sFileContent = CommonXML.StartRows(sFileContent, 45)
            sFileContent = CommonXML.AddCell(sFileContent, 0, Trim(ds.Tables(0).Rows(0).Item("CompanyAddress")), "S", "", "S2L", 3)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "", "S", "", "NWH", 3)
            sFileContent = CommonXML.EndRow(sFileContent)
            '----------------------------------------------------------------------------------------------
            '--- Add Third Row (Phone) --------------------------------------------------------------------
            sFileContent = CommonXML.StartRows(sFileContent, 15)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "PHONE: " & Trim(ds.Tables(0).Rows(0).Item("Phone")).ToUpper(), "S", "", "S2L", 3)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "", "S", "", "NWH", 3)
            sFileContent = CommonXML.EndRow(sFileContent)
            '----------------------------------------------------------------------------------------------
            '--- Add Forth Row (Fax) ----------------------------------------------------------------------
            sFileContent = CommonXML.StartRows(sFileContent, 15)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "FAX: " & Trim(ds.Tables(0).Rows(0).Item("Fax")).ToUpper(), "S", "", "S2L", 3)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "As On: " & CommonFxn.DateCheck.DateToString(Now, 1, True, True), "S", "", "S2R", 3)
            sFileContent = CommonXML.EndRow(sFileContent)
            '----------------------------------------------------------------------------------------------
            '--- Add Fifth Row (Vendor Name & Audit No. and Date) -----------------------------------------
            sFileContent = CommonXML.StartRows(sFileContent, 15)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "Vendor", "S", "", "NWB", 0)
            sFileContent = CommonXML.AddCell(sFileContent, 0, Trim(ds.Tables(1).Rows(0).Item("VendorName")), "S", "", "S2L", 1)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "Audit No.", "S", "", "NWB", 0)
            sFileContent = CommonXML.AddCell(sFileContent, 0, FrontObject.removeZeros(ds.Tables(1).Rows(0).Item("pRowID"), 3), "S", "", "S2L", 0)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "Date", "S", "", "NWB", 0)
            sFileContent = CommonXML.AddCell(sFileContent, 0, CommonFxn.DateCheck.DateToString(ds.Tables(1).Rows(0).Item("AuditDate"), 1, True, True), "S", "", "S2L", 1)
            sFileContent = CommonXML.EndRow(sFileContent)
            '----------------------------------------------------------------------------------------------
            '--- Add Sixth Row (Auditor NAme & Audit Type) ------------------------------------------------
            sFileContent = CommonXML.StartRows(sFileContent, 15)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "Auditor", "S", "", "NWB", 0)
            sFileContent = CommonXML.AddCell(sFileContent, 0, Trim(ds.Tables(1).Rows(0).Item("AuditorName")), "S", "", "S2L", 1)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "Audit Type", "S", "", "NWB", 0)
            sFileContent = CommonXML.AddCell(sFileContent, 0, Trim(ds.Tables(1).Rows(0).Item("Compliance")) & " / " & Trim(ds.Tables(1).Rows(0).Item("AuditType")), "S", "", "S2L", 3)
            sFileContent = CommonXML.EndRow(sFileContent)
            '----------------------------------------------------------------------------------------------
            '' ---------------------------------------------------------------------------------------------

            '' ------ Format Column Header -----------------------------------------------------------------
            sFileContent = CommonXML.StartRows(sFileContent, 15)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "Section".ToUpper(), "S", "", "NWB", 1)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "Concern".ToUpper(), "S", "", "NWB", 2)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "Time Frame".ToUpper(), "S", "", "NWB", 0)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "Vendor Comments".ToUpper(), "S", "", "NWB", 1)
            sFileContent = CommonXML.EndRow(sFileContent)
            '' ---------------------------------------------------------------------------------------------

            '' ------ Fill Grid ----------------------------------------------------------------------------
            Dim iLoop, iRow, iSectionSeq, iSubSectionSeq As Integer
            iLoop = 0 : iRow = 8
            While iLoop < ds.Tables(2).Rows.Count
                iSectionSeq = Val(ds.Tables(2).Rows(iLoop).Item("SectionSeq"))
                iSubSectionSeq = -1
                If Trim(ds.Tables(2).Rows(iLoop).Item("ComplianceID")) <> Trim(ds.Tables(2).Rows(iLoop).Item("ParentID")) Then
                    sFileContent = CommonXML.StartRows(sFileContent, 15)
                    sFileContent = CommonXML.AddCell(sFileContent, 0, Trim(ds.Tables(2).Rows(iLoop).Item("SectionDesc")), "S", "", "NW", 7)
                    sFileContent = CommonXML.EndRow(sFileContent)

                    'PopulateCell(Trim(ds.Tables(2).Rows(iLoop).Item("SectionDesc")), iRow, 2, , 3, False, True, 10, 1, 1)
                    iRow += 1
                End If

                Do While iLoop < ds.Tables(2).Rows.Count
                    If Val(ds.Tables(2).Rows(iLoop).Item("SectionSeq")) <> iSectionSeq Then Exit Do

                    strValue = ""
                    If Val(ds.Tables(2).Rows(iLoop).Item("SubSectionSeq")) <> iSubSectionSeq Then
                        strValue = Trim(ds.Tables(2).Rows(iLoop).Item("SubSection"))
                        'PutBorder(iRow, 2, iRow, 9, 2, 2, -1, 2, 2, -1)
                    Else
                        'PutBorder(iRow, 2, iRow, 3, 2, -1, -1, 2, 2, -1)
                        'PutBorder(iRow, 4, iRow, 9, 2, 1, -1, 2, 2, -1)
                    End If

                    sFileContent = CommonXML.StartRows(sFileContent, 15)
                    sFileContent = CommonXML.AddCell(sFileContent, 0, strValue, "S", "", IIf(strValue <> "", "NWBRLT", "NWBRL"), 1)
                    sFileContent = CommonXML.AddCell(sFileContent, 0, Trim(ds.Tables(2).Rows(iLoop).Item("Cap")), "S", "", "BA", 2)
                    sFileContent = CommonXML.AddCell(sFileContent, 0, "", "S", "", "BA", 0)
                    sFileContent = CommonXML.AddCell(sFileContent, 0, "", "S", "", "BA", 1)
                    sFileContent = CommonXML.EndRow(sFileContent)
                    iRow += 1

                    iSubSectionSeq = Val(ds.Tables(2).Rows(iLoop).Item("SubSectionSeq"))
                    iLoop += 1
                Loop
            End While
            '' ---------------------------------------------------------------------------------------------

            sFileContent = CommonXML.StartRows(sFileContent, 15)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "", "S", "", "BA", 7)
            sFileContent = CommonXML.EndRow(sFileContent)

            '' ------ End Worksheet ------------------------------------------------------------------------
            sFileContent = CommonXML.EndWorkSheet(sFileContent, True, 1, 1)
            '' ---------------------------------------------------------------------------------------------

        End Sub
        Private Function GenerateHTML_ComplianceActionPlan() As String
            Dim strValue, strContent As String
            Dim putBorder As Boolean = False
            strContent = ""
            ' ------ Load Data ----------------------------------------------------------------------------
            strQuery = "Exec [dbo].[ComplianceActionPlan_Print] " & _
                " @ComplianceHdrID = '" & Trim(strParamInfo) & "', " & _
                " @CompanyName = '" & Replace(CommonFxn.SystemValues.Item("CompanyName"), "'", "''") & "' "
            ds = CommonFxn.GetData(strQuery)
            If IsNothing(ds) Then Return ""
            If ds.Tables.Count < 3 Then Return ""
            If ds.Tables(0).Rows.Count < 1 Then Return ""
            ' ---------------------------------------------------------------------------------------------

            ' ------ Format Report Header -----------------------------------------------------------------
            strContent &= "               <tr>" & vbNewLine
            strContent &= CommonHTML.BuildCellContent("", "20px", "", "Arial", "15px", "bold", "top", "right")
            strContent &= CommonHTML.BuildCellContent(Trim(ds.Tables(0).Rows(0).Item("CompanyName")).ToUpper(), "400px", "", "Arial", "15px", "bold", "top", "left", 4, , "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent("CORRECTIVE ACTION PLAN (CAP)", "400px", "", "Arial", "15px", "bold", "top", "right", 4, , , "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent("", "20px", "", "Arial", "15px", "bold", "top", "right")
            strContent &= "               </tr>" & vbNewLine

            strContent &= "               <tr>" & vbNewLine
            strContent &= CommonHTML.BuildCellContent("", "20px", "", "Arial", "15px", "normal", "top", "right")
            strContent &= CommonHTML.BuildCellContent(Trim(ds.Tables(0).Rows(0).Item("CompanyAddress")), "400px", "", "Arial", "15px", "normal", "top", "left", 4, , "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent("", "100px", "", "Arial", "15px", "normal", "top", "right")
            strContent &= CommonHTML.BuildCellContent("", "100px", "", "Arial", "15px", "normal", "top", "right")
            strContent &= CommonHTML.BuildCellContent("", "100px", "", "Arial", "15px", "normal", "top", "right")
            strContent &= CommonHTML.BuildCellContent("", "100px", "", "Arial", "15px", "normal", "top", "right", , , , "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent("", "20px", "", "Arial", "15px", "normal", "top", "right")

            strContent &= "               </tr>" & vbNewLine


            strContent &= "               <tr>" & vbNewLine
            strContent &= CommonHTML.BuildCellContent("", "20px", "", "Arial", "15px", "normal", "top", "right")
            strContent &= CommonHTML.BuildCellContent("PHONE: " & Trim(ds.Tables(0).Rows(0).Item("Phone")), "400px", "", "Arial", "15px", "normal", "top", "left", 4, , "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent("", "100px", "", "Arial", "15px", "normal", "top", "right")
            strContent &= CommonHTML.BuildCellContent("", "100px", "", "Arial", "15px", "normal", "top", "right")
            strContent &= CommonHTML.BuildCellContent("", "100px", "", "Arial", "15px", "normal", "top", "right")
            strContent &= CommonHTML.BuildCellContent("", "100px", "", "Arial", "15px", "normal", "top", "right", , , , "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent("", "20px", "", "Arial", "15px", "normal", "top", "right")

            strContent &= "               </tr>" & vbNewLine

            strContent &= "               <tr>" & vbNewLine
            strContent &= CommonHTML.BuildCellContent("", "20px", "", "Arial", "15px", "normal", "top", "right")
            strContent &= CommonHTML.BuildCellContent("FAX: " & Trim(ds.Tables(0).Rows(0).Item("Fax")), "400px", "", "Arial", "15px", "normal", "top", "left", 4, , "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent("", "100px", "", "Arial", "15px", "normal", "top", "right")
            strContent &= CommonHTML.BuildCellContent("As On: " & CommonFxn.DateCheck.DateToString(Now, 1, True, True), "300px", "", "Arial", "15px", "normal", "top", "right", 3, , , "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent("", "20px", "", "Arial", "15px", "normal", "top", "right")
            strContent &= "               </tr>" & vbNewLine

            ' ---------------------------------------------------------------------------------------------

            ' ------ Format Compliance Header -------------------------------------------------------------
            strContent &= "               <tr>" & vbNewLine
            strContent &= CommonHTML.BuildCellContent("", "20px", "", "Arial", "15px", "normal", "top", "right")
            strContent &= CommonHTML.BuildCellContent("Vendor", "100px", "", "Arial", "15px", "bold", "top", "left", , , "1px solid #000000", , "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent(Trim(ds.Tables(1).Rows(0).Item("VendorName")), "200px", "", "Arial", "15px", "normal", "top", "left", 2, , "1px solid #000000", , "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent("Audit No.", "100px", "", "Arial", "15px", "bold", "top", "left", , , "1px solid #000000", , "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent(FrontObject.removeZeros(ds.Tables(1).Rows(0).Item("pRowID"), 3), "100px", "", "Arial", "15px", "normal", "top", "left", , , "1px solid #000000", , "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent("Date", "100px", "", "Arial", "15px", "bold", "top", "left", , , "1px solid #000000", , "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent(CommonFxn.DateCheck.DateToString(ds.Tables(1).Rows(0).Item("AuditDate"), 1, True, True), "200px", "", "Arial", "15px", "normal", "top", "right", 2, , "1px solid #000000", "1px solid #000000", "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent("", "20px", "", "Arial", "15px", "normal", "top", "right")
            strContent &= "               </tr>" & vbNewLine

            strContent &= "               <tr>" & vbNewLine
            strContent &= CommonHTML.BuildCellContent("", "20px", "", "Arial", "15px", "normal", "top", "right")
            strContent &= CommonHTML.BuildCellContent("Auditor", "100px", "", "Arial", "15px", "bold", "top", "left", , , "1px solid #000000", , "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent(Trim(ds.Tables(1).Rows(0).Item("AuditorName")), "200px", "", "Arial", "15px", "normal", "top", "left", 2, , "1px solid #000000", , "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent("Audit Type", "100px", "", "Arial", "15px", "bold", "top", "left", , , "1px solid #000000", , "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent(Trim(ds.Tables(1).Rows(0).Item("Compliance")) & " / " & Trim(ds.Tables(1).Rows(0).Item("AuditType")), "400px", "", "Arial", "15px", "normal", "top", "left", 4, , "1px solid #000000", "1px solid #000000", "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent("", "20px", "", "Arial", "15px", "normal", "top", "right")
            strContent &= "               </tr>" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' ------ Format Column Header -----------------------------------------------------------------
            strContent &= "               <tr>" & vbNewLine
            strContent &= CommonHTML.BuildCellContent("", "20px", "", "Arial", "15px", "normal", "top", "center")
            strContent &= CommonHTML.BuildCellContent("SECTION", "200px", "", "Arial", "15px", "bold", "top", "center", 2, , "1px solid #000000", , "1px solid #000000", "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent("CONCERN", "300px", "", "Arial", "15px", "bold", "top", "center", 3, , "1px solid #000000", , "1px solid #000000", "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent("TIME FRAME", "100px", "", "Arial", "15px", "bold", "top", "center", , , "1px solid #000000", , "1px solid #000000", "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent("VENDOR COMMENTS", "200px", "", "Arial", "15px", "bold", "top", "center", 2, , "1px solid #000000", "1px solid #000000", "1px solid #000000", "1px solid #000000")
            strContent &= CommonHTML.BuildCellContent("", "20px", "", "Arial", "15px", "normal", "top", "center")
            strContent &= "               </tr>" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' ------ Fill Grid ----------------------------------------------------------------------------
            Dim iLoop, iRow, iSectionSeq, iSubSectionSeq, iLastLoop As Integer
            iLoop = 0 : iRow = 8 : iLastLoop = 0
            While iLoop < ds.Tables(2).Rows.Count


                iSectionSeq = Val(ds.Tables(2).Rows(iLoop).Item("SectionSeq"))
                iSubSectionSeq = -1
                strValue = ""
                If Trim(ds.Tables(2).Rows(iLoop).Item("ComplianceID")) <> Trim(ds.Tables(2).Rows(iLoop).Item("ParentID")) Then
                    strContent &= "               <tr>" & vbNewLine
                    strContent &= CommonHTML.BuildCellContent("", "20px", "", "Arial", "15px", "normal", "top", "left")

                    strValue = Trim(ds.Tables(2).Rows(iLoop).Item("SectionDesc"))
                    strContent &= CommonHTML.BuildCellContent(strValue, "200px", "", "Arial", "15px", "bold", "top", "left", 2)
                    strContent &= CommonHTML.BuildCellContent("", "300px", "", "Arial", "15px", "normal", "top", "left", 3)
                    strContent &= CommonHTML.BuildCellContent("", "100px", "", "Arial", "15px", "normal", "top", "left")
                    strContent &= CommonHTML.BuildCellContent("", "100px", "", "Arial", "15px", "normal", "top", "left")

                    strContent &= CommonHTML.BuildCellContent("", "20px", "", "Arial", "15px", "normal", "top", "left")
                    strContent &= "               </tr>" & vbNewLine
                End If

                Do While iLoop < ds.Tables(2).Rows.Count

                    strContent &= "               <tr>" & vbNewLine
                    strContent &= CommonHTML.BuildCellContent("", "20px", "", "Arial", "15px", "normal", "top", "left")

                    If Val(ds.Tables(2).Rows(iLoop).Item("SectionSeq")) <> iSectionSeq Then Exit Do

                    strValue = ""
                    If Val(ds.Tables(2).Rows(iLoop).Item("SubSectionSeq")) <> iSubSectionSeq Then
                        strValue = Trim(ds.Tables(2).Rows(iLoop).Item("SubSection"))
                    End If

                    strContent &= CommonHTML.BuildCellContent(strValue, "200px", "", "Arial", "15px", "normal", "top", "left", 2, , "1px solid #000000", , IIf(iLastLoop = 0 Or strValue <> "", "1px solid #000000", ""))
                    strContent &= CommonHTML.BuildCellContent(Trim(ds.Tables(2).Rows(iLoop).Item("Cap")), "300px", "", "Arial", "15px", "normal", "top", "left", 3, , "1px solid #000000", , IIf(iLastLoop = 0, "1px solid #000000", ""), "1px solid #000000")
                    strContent &= CommonHTML.BuildCellContent("", "100px", "", "Arial", "15px", "normal", "top", "left", , , "1px solid #000000", , IIf(iLastLoop = 0, "1px solid #000000", ""), "1px solid #000000")
                    strContent &= CommonHTML.BuildCellContent("", "200px", "", "Arial", "15px", "normal", "top", "left", 2, , "1px solid #000000", "1px solid #000000", IIf(iLastLoop = 0, "1px solid #000000", ""), "1px solid #000000")

                    iSubSectionSeq = Val(ds.Tables(2).Rows(iLoop).Item("SubSectionSeq"))

                    strContent &= CommonHTML.BuildCellContent("", "20px", "", "Arial", "15px", "normal", "top", "left")
                    strContent &= "               </tr>" & vbNewLine

                    iLoop += 1
                    iLastLoop += 1
                Loop

            End While

            strContent &= "               <tr>" & vbNewLine
            strContent &= CommonHTML.BuildCellContent("", "20px", "", "Arial", "15px", "normal", "top", "center")
            strContent &= CommonHTML.BuildCellContent("", "", "", "Arial", "15px", "bold", "top", "center", 8, , , , "1px solid #000000", )
            strContent &= CommonHTML.BuildCellContent("", "20px", "", "Arial", "15px", "normal", "top", "center")
            strContent &= "               </tr>" & vbNewLine

            ' ---------------------------------------------------------------------------------------------
            Return strContent
        End Function
#End Region

#Region " Inspection Report "
        Private Sub Generate_InspectionReport()
            Dim strValue As String
            Dim iVal, iStartRowNo, iRowsConsumed As Integer

            ' ------ Load Data ----------------------------------------------------------------------------
            strQuery = "Exec [dbo].[QRInspectionReport_Print] " & _
                " @QRHdrID = '" & Trim(strParamInfo) & "', " & _
                " @CompanyName = '" & Replace(CommonFxn.SystemValues.Item("CompanyName"), "'", "''") & "' "
            ds = CommonFxn.GetData(strQuery)
            If IsNothing(ds) Then Exit Sub
            If ds.Tables.Count < 3 Then Exit Sub
            ' ---------------------------------------------------------------------------------------------

            ' ------ Company Details ----------------------------------------------------------------------
            If ds.Tables(0).Rows.Count <> 0 Then
                With ws1
                    '' PopulateCell(ds.Tables(0).Rows(0).Item("CompanyName").ToString().ToUpper(), 1, 2, , 13, False, True, 20, 1, 1)
                    '' PopulateCell("", 6, 14, , 20, False, True, 20, 1, 1)
                    '.ActiveSheet.PageSetup.LeftHeader = "DRAFT"
                    .Cells(1, 2).value = ds.Tables(0).Rows(0).Item("CompanyName").ToString().ToUpper()
                    .Cells(2, 2).value = ds.Tables(0).Rows(0).Item("CompanyAddress").ToString().ToUpper()
                    .Cells(3, 2).value = "PHONE : " & ds.Tables(0).Rows(0).Item("Phone").ToString().ToUpper()
                    .Cells(4, 2).value = "FAX : " & ds.Tables(0).Rows(0).Item("Fax").ToString().ToUpper()
                    If Trim(CommonFxn.Company.Company.Item("Company_CIN")) <> "" Then
                        .Cells(5, 2).value = "CIN : " & Replace(Trim(CommonFxn.Company.Company.Item("Company_CIN")), "'", "''").ToUpper()
                    End If
                End With
            End If
            ' ---------------------------------------------------------------------------------------------

            ' ------ Inspection Report Header -------------------------------------------------------------
            If ds.Tables(1).Rows.Count > 0 Then
                With ws1
                    .Cells(3, 14).value = "Inspection Report No.:" & " " & FrontObject.removeZeros(ds.Tables(1).Rows(0).Item("QRHdrID"), 3)
                    '' PopulateCell(ds.Tables(1).Rows(0).Item("Activity").ToString().ToUpper(), 6, 14, , 20, False, True, 14, -4108, 1)
                    .Cells(6, 14).value = ds.Tables(1).Rows(0).Item("Activity").ToString().ToUpper()
                    .Cells(6, 3).value = CommonFxn.DateCheck.DateToString(ds.Tables(1).Rows(0).Item("InspectionDt"), intDtFormat, True, True, "-")
                    .Cells(1, 24).value = ds.Tables(1).Rows(0).Item("Customer")
                    .Cells(2, 24).value = ds.Tables(1).Rows(0).Item("Vendor")
                    .Cells(30, 18).value = ds.Tables(1).Rows(0).Item("Inspector").ToString().ToUpper()
                    .Cells(28, 2).value = ds.Tables(1).Rows(0).Item("StatusDescr").ToString().ToUpper()
                End With
            End If
            ' ---------------------------------------------------------------------------------------------

            ' ------ Summarize Detail Data ----------------------------------------------------------------
            strValue = FrontObject.ComputeDataTable(ds.Tables(2), "BuyerPONo")
            ws1.Cells(3, 24).value = strValue

            strValue = FrontObject.ComputeDataTable(ds.Tables(2), "ProdCatg")
            ws1.Cells(2, 14).value = strValue

            strValue = FrontObject.ComputeDataTable(ds.Tables(2), "Buyer_Dept")
            ws1.Cells(4, 24).value = strValue
            ' ---------------------------------------------------------------------------------------------

            ' ------ Inspection Report Header -------------------------------------------------------------
            If ds.Tables(2).Rows.Count > 0 Then
                'ws1.Cells(5, 24).value = CommonFxn.DateCheck.DateToString(ds.Tables(2).Rows(0).Item("DeliveryDt"), intDtFormat, True, True, "-")
                ws1.Cells(6, 24).value = ds.Tables(2).Rows(0).Item("ShipVia")
            End If
            ' ---------------------------------------------------------------------------------------------

            ' ------ Inspection Report Check List ---------------------------------------------------------
            iStartRowNo = 9
            iRowsConsumed = Format_InspectionReport_Checklist(iStartRowNo)
            ' ---------------------------------------------------------------------------------------------

            ' ------ Inspection Report Check List ---------------------------------------------------------
            iVal = Format_InspectionReport_StyleColorSummary(iStartRowNo + 1, iRowsConsumed - 1) + 1
            If iVal > iRowsConsumed Then iRowsConsumed = iVal
            PutBorder(iStartRowNo, 2, iStartRowNo + iRowsConsumed - 1, 17, 3, 3, 3, 3, 2, 2)
            PutBorder(iStartRowNo, 18, iStartRowNo + iRowsConsumed - 1, 27, 3, 3, 3, 3, 2, 2)
            ' ---------------------------------------------------------------------------------------------

            ' ------ Inspection Report Item List ----------------------------------------------------------
            iStartRowNo = iStartRowNo + iRowsConsumed + 2
            iRowsConsumed = Format_InspectionReport_ItemDetails(iStartRowNo)
            ' ---------------------------------------------------------------------------------------------

            ' ------ Inspection Report Check List ---------------------------------------------------------
            iStartRowNo = iStartRowNo + iRowsConsumed + 1
            iRowsConsumed = Format_InspectionReport_Comments(iStartRowNo)
            ' ---------------------------------------------------------------------------------------------

        End Sub
        Private Function Format_InspectionReport_Checklist(ByVal iStartRow As Integer) As Integer
            Dim iRowCount, iRecOffset, iRow As Integer
            iRowCount = 5 : iRecOffset = iRowCount

            If ds.Tables.Count < 6 Then Return iRecOffset
            If ds.Tables(5).Rows.Count < 1 Then Return iRecOffset

            If ds.Tables(5).Rows.Count > (iRowCount * 2) Then
                iRecOffset = ds.Tables(5).Rows.Count / 2
                If iRecOffset * 2 < ds.Tables(5).Rows.Count Then iRecOffset += 1
            End If

            iRow = 0
            While iRow < iRecOffset
                If iRow >= iRowCount Then
                    ws1.Rows((iStartRow + iRow - 1) & ":" & (iStartRow + iRow - 1)).Select()
                    ExcelObj.Application.Selection.Copy()
                    ws1.Range("A" & (iStartRow + iRow)).Select()
                    ExcelObj.Application.Selection.Insert(Shift:=-4121)

                    ExcelObj.Application.Range("B" & (iStartRow + iRow) & ":" & "AA" & (iStartRow + iRow)).Select()
                    ExcelObj.Application.Selection.ClearContents()
                    ExcelObj.Application.Selection.MergeCells = False

                    ExcelObj.Application.Range("B" & (iStartRow + iRow) & ":" & "D" & (iStartRow + iRow)).Select()
                    ExcelObj.Application.Selection.MergeCells = True
                    ExcelObj.Application.Range("H" & (iStartRow + iRow) & ":" & "N" & (iStartRow + iRow)).Select()
                    ExcelObj.Application.Selection.MergeCells = True
                    ExcelObj.Application.Range("R" & (iStartRow + iRow) & ":" & "S" & (iStartRow + iRow)).Select()
                    ExcelObj.Application.Selection.MergeCells = True
                    ExcelObj.Application.Range("Z" & (iStartRow + iRow) & ":" & "AA" & (iStartRow + iRow)).Select()
                    ExcelObj.Application.Selection.MergeCells = True
                End If

                If ds.Tables(5).Rows.Count > iRow Then
                    ws1.Cells(iStartRow + iRow, 2).Value = ds.Tables(5).Rows(iRow).Item("DefectDescription").ToString().Trim()
                End If
                If ds.Tables(5).Rows.Count > iRow + iRecOffset Then
                    ws1.Cells(iStartRow + iRow, 8).Value = ds.Tables(5).Rows(iRow + iRecOffset).Item("DefectDescription").ToString().Trim()
                End If
                iRow += 1
            End While

            Return iRecOffset
        End Function
        Private Function Format_InspectionReport_StyleColorSummary(ByVal iStartRow As Integer, ByVal iRowCount As Integer) As Integer
            Dim iLoop, iRow As Integer
            Dim dtData As DataTable
            Dim sItemRefPrint As String
            Dim dOrdQty, dTOrdQty As Double

            If ds.Tables(2).Rows.Count < 1 Then Return iRowCount

            dtData = ds.Tables(2).DefaultView.ToTable(True, "ItemRefPrint", "BuyerPONo", "ColorDescr", "OrderQty")


            iLoop = 0 : iRow = 0 : dTOrdQty = 0 : dOrdQty = 0
            While iLoop < dtData.Rows.Count
                sItemRefPrint = Trim(dtData.Rows(iLoop).Item("ItemRefPrint"))
                dTOrdQty = 0 : dOrdQty = 0

                Do While iLoop < dtData.Rows.Count
                    If Trim(dtData.Rows(iLoop).Item("ItemRefPrint")) <> sItemRefPrint Then Exit Do

                    If iRow >= iRowCount Then
                        ws1.Rows((iStartRow + iRow - 1) & ":" & (iStartRow + iRow - 1)).Select()
                        ExcelObj.Application.Selection.Copy()
                        ws1.Range("A" & (iStartRow + iRow)).Select()
                        ExcelObj.Application.Selection.Insert(Shift:=-4121)
                        ExcelObj.Application.Range("B" & (iStartRow + iRow) & ":" & "AA" & (iStartRow + iRow)).Select()
                        ExcelObj.Application.Selection.ClearContents()
                        ExcelObj.Application.Selection.MergeCells = False
                        ExcelObj.Application.Range("B" & (iStartRow + iRow) & ":" & "D" & (iStartRow + iRow)).Select()
                        ExcelObj.Application.Selection.MergeCells = True
                        ExcelObj.Application.Range("H" & (iStartRow + iRow) & ":" & "N" & (iStartRow + iRow)).Select()
                        ExcelObj.Application.Selection.MergeCells = True
                        ExcelObj.Application.Range("R" & (iStartRow + iRow) & ":" & "S" & (iStartRow + iRow)).Select()
                        ExcelObj.Application.Selection.MergeCells = True
                        ExcelObj.Application.Range("Z" & (iStartRow + iRow) & ":" & "AA" & (iStartRow + iRow)).Select()
                        ExcelObj.Application.Selection.MergeCells = True
                        iRowCount += 1
                    End If

                    dOrdQty = Val(dtData.Rows(iLoop).Item("OrderQty"))
                    dTOrdQty += dOrdQty

                    ws1.Cells(iStartRow + iRow, 18).Value = Trim(dtData.Rows(iLoop).Item("ColorDescr"))
                    ws1.Cells(iStartRow + iRow, 20).value = dOrdQty
                    ws1.Cells(iStartRow + iRow, 26).value = "STYLE " & sItemRefPrint
                    iRow += 1

                    iLoop += 1
                Loop
                If dOrdQty < dTOrdQty Then
                    If iRow >= iRowCount Then
                        ws1.Rows((iStartRow + iRow - 1) & ":" & (iStartRow + iRow - 1)).Select()
                        ExcelObj.Application.Selection.Copy()
                        ws1.Range("A" & (iStartRow + iRow)).Select()
                        ExcelObj.Application.Selection.Insert(Shift:=-4121)
                        ExcelObj.Application.Range("B" & (iStartRow + iRow) & ":" & "AA" & (iStartRow + iRow)).Select()
                        ExcelObj.Application.Selection.ClearContents()
                        ExcelObj.Application.Selection.MergeCells = False
                        ExcelObj.Application.Range("B" & (iStartRow + iRow) & ":" & "D" & (iStartRow + iRow)).Select()
                        ExcelObj.Application.Selection.MergeCells = True
                        ExcelObj.Application.Range("H" & (iStartRow + iRow) & ":" & "N" & (iStartRow + iRow)).Select()
                        ExcelObj.Application.Selection.MergeCells = True
                        ExcelObj.Application.Range("R" & (iStartRow + iRow) & ":" & "S" & (iStartRow + iRow)).Select()
                        ExcelObj.Application.Selection.MergeCells = True
                        ExcelObj.Application.Range("Z" & (iStartRow + iRow) & ":" & "AA" & (iStartRow + iRow)).Select()
                        ExcelObj.Application.Selection.MergeCells = True
                        iRowCount += 1
                    End If

                    ws1.Cells(iStartRow + iRow, 20).value = dTOrdQty
                    iRow += 1
                End If
            End While

            Return iRowCount
        End Function
        Private Function Format_InspectionReport_ItemSizeString(ByVal sQRPOItemDtlID As String) As String
            Dim iLoop4 As Integer
            Dim strSizeString As String
            Dim dr4() As DataRow

            dr4 = ds.Tables(4).Select("QRPOItemDtlID = '" & sQRPOItemDtlID & "'", "SeqNo")
            strSizeString = ""
            For iLoop4 = 0 To dr4.Length - 1
                strSizeString &= IIf(Trim(strSizeString) = "", "", "; ") _
                    & Trim(dr4(iLoop4).Item("SizeGroupDescr")) _
                    & ": " & Format(Val(dr4(iLoop4).Item("AvailableQty")), "0")
            Next

            Return strSizeString
        End Function
        Private Function Format_InspectionReport_ItemDetails(ByVal iStartRow As Integer) As Integer
            Dim iRowCount, iRow, iLoop, iNoOfPOs As Integer
            Dim strLastPONo, strValue As String
            Dim dr2() As DataRow

            iRowCount = 5

            If ds.Tables(2).Rows.Count < 1 Then Return iRowCount

            '' ------ Initialize Data -----------------------------------------------------------
            iNoOfPOs = ds.Tables(2).DefaultView.ToTable(True, "BuyerPONo").Rows.Count
            dr2 = ds.Tables(2).Select("1=1", "POID, pRowID")
            '' ----------------------------------------------------------------------------------
            iLoop = 0 : iRow = 0
            While iLoop < dr2.Length
                strLastPONo = Trim(dr2(iLoop).Item("BuyerPONo"))

                '' ------ Print PO No. --------------------------------------------------------------
                If iNoOfPOs > 1 Then

                    '' Increment Row
                    If iRow >= iRowCount Then
                        ws1.Rows((iStartRow + iRow - 1) & ":" & (iStartRow + iRow - 1)).Select()
                        ExcelObj.Application.Selection.Copy()
                        ws1.Range("A" & (iStartRow + iRow)).Select()
                        ExcelObj.Application.Selection.Insert(Shift:=-4121)
                        '' ws1.Rows((iStartRow + iRow) & ":" & (iStartRow + iRow)).Select()
                        ExcelObj.Application.Range("B" & (iStartRow + iRow) & ":" & "AA" & (iStartRow + iRow)).Select()
                        ExcelObj.Application.Selection.ClearContents()
                        ExcelObj.Application.Selection.MergeCells = False
                    End If
                    PopulateCell("'" & Trim(dr2(iLoop).Item("BuyerPONo")), iStartRow + iRow, 2, iStartRow + iRow, 7, True, False, 14, 1, 1)
                    iRow += 1
                End If
                '' ----------------------------------------------------------------------------------

                Do While iLoop < dr2.Length
                    If Trim(dr2(iLoop).Item("BuyerPONo")) <> strLastPONo Then Exit Do

                    '' ------ Increment Row -------------------------------------------------------------
                    If iRow >= iRowCount Then
                        ws1.Rows((iStartRow + iRow - 1) & ":" & (iStartRow + iRow - 1)).Select()
                        ExcelObj.Application.Selection.Copy()
                        ws1.Range("A" & (iStartRow + iRow)).Select()
                        ExcelObj.Application.Selection.Insert(Shift:=-4121)
                        '' ws1.Rows((iStartRow + iRow) & ":" & (iStartRow + iRow)).Select()
                        ExcelObj.Application.Range("B" & (iStartRow + iRow) & ":" & "AA" & (iStartRow + iRow)).Select()
                        ExcelObj.Application.Selection.ClearContents()
                        ExcelObj.Application.Selection.MergeCells = False
                    End If
                    '' ----------------------------------------------------------------------------------

                    '' ------ Print Item Details --------------------------------------------------------
                    PopulateCell(Trim(dr2(iLoop).Item("MaterialName")), iStartRow + iRow, 7, iStartRow + iRow, 7, True, False, 14, 1, 1)
                    If Val(dr2(iLoop).Item("OrderQty")) > 0 Then PopulateCell(Val(dr2(iLoop).Item("OrderQty")), iStartRow + iRow, 8, , , True, False, 14, 1, 1)
                    If Val(dr2(iLoop).Item("AvailableQty")) > 0 Then PopulateCell(Val(dr2(iLoop).Item("AvailableQty")), iStartRow + iRow, 10, , , True, False, 14, 1, 1)
                    If Val(dr2(iLoop).Item("InspectedQty")) > 0 Then PopulateCell(Val(dr2(iLoop).Item("InspectedQty")), iStartRow + iRow, 12, , , True, False, 14, 1, 1)


                    If Val(dr2(iLoop).Item("MajorDefectsAllowed")) > 0 Then PopulateCell(Val(dr2(iLoop).Item("MajorDefectsAllowed")), iStartRow + iRow, 14, , , True, False, 14, 1, 1)
                    If Val(dr2(iLoop).Item("MinorDefectsAllowed")) > 0 Then PopulateCell(Val(dr2(iLoop).Item("MinorDefectsAllowed")), iStartRow + iRow, 16, , , True, False, 14, 1, 1)

                    If Val(dr2(iLoop).Item("MajorDefect")) > 0 Then PopulateCell(Val(dr2(iLoop).Item("MajorDefect")), iStartRow + iRow, 18, , , True, False, 14, 1, 1)
                    If Val(dr2(iLoop).Item("MinorDefect")) > 0 Then PopulateCell(Val(dr2(iLoop).Item("MinorDefect")), iStartRow + iRow, 19, , , True, False, 14, 1, 1)

                    If Val(dr2(iLoop).Item("CartonsPacked")) > 0 Then PopulateCell(Val(dr2(iLoop).Item("CartonsPacked")), iStartRow + iRow, 24, , , True, False, 14, 1, 1)
                    If Val(dr2(iLoop).Item("CartonsInspected")) > 0 Then PopulateCell(Val(dr2(iLoop).Item("CartonsInspected")), iStartRow + iRow, 26, , , True, False, 14, 1, 1)
                    '' ----------------------------------------------------------------------------------

                    ' ------ Measurement Annexure -----------------------------------------------------------------
                    If iLoop < 1 Then
                        ws2 = ExcelObj.Application.Sheets(2)
                    Else
                        ExcelObj.Application.Sheets.Add(After:=ExcelObj.Application.Sheets(ExcelObj.Application.Sheets.Count))
                        ws2 = ExcelObj.Application.Sheets(ExcelObj.Application.Sheets.Count)
                    End If
                    ws2.Name = "Measurement " + FrontObject.GetNextSrNo(iLoop + 1, "C")

                    ExcelObj.Application.Sheets(2).Select()
                    ExcelObj.Application.Sheets(2).Cells.Select()
                    ExcelObj.Application.Selection.Copy()

                    ws2.Select()
                    ws2.Cells.Select()
                    ws2.Paste()

                    Format_InspectionReport_ItemMeasurementChart(dr2(iLoop))

                    ws1.Select()
                    '' ws1.Cells(iStartRow + iRow, 2).Value = Trim(dr2(iLoop).Item("ItemRefPrint"))
                    PopulateCell("'" & Trim(dr2(iLoop).Item("ItemRefPrint")), iStartRow + iRow, 2, , , True, False, 14, , )
                    ws1.Cells.Hyperlinks.Add(Anchor:=ws1.Cells(iStartRow + iRow, 2), Address:="", _
                        SubAddress:="'" & ws2.Name & "'!A1", ScreenTip:="Open Measurement Chart", _
                        TextToDisplay:=Trim(dr2(iLoop).Item("ItemRefPrint")))
                    ws1.Cells(iStartRow + iRow, 2).Select()
                    With ExcelObj.Application.Selection
                        .Font.Bold = False
                        .Font.Underline = -4142     '' xlUnderlineStyleNone
                        .Font.Size = 14
                        .HorizontalAlignment = 1
                        .VerticalAlignment = 1
                        .WrapText = True
                    End With
                    ' ---------------------------------------------------------------------------------------------

                    ' ------ Defect List Annexure -----------------------------------------------------------------
                    ExcelObj.Application.Sheets.Add(After:=ExcelObj.Application.Sheets(ExcelObj.Application.Sheets.Count))
                    ws2 = ExcelObj.Application.Sheets(ExcelObj.Application.Sheets.Count)
                    ws2.Name = "Defect List " + FrontObject.GetNextSrNo(iLoop + 1, "C")

                    strValue = Trim(dr2(iLoop).Item("MainDescr")) & " (" & Trim(dr2(iLoop).Item("ItemRefPrint")) & ")"
                    If iNoOfPOs > 1 Then strValue = strLastPONo & ": " + strValue
                    Format_InspectionReport_ItemDefectDetails(Trim(dr2(iLoop).Item("pRowID")), strValue)

                    ws1.Select()
                    '' ws1.Cells(iStartRow + iRow, 3).Value = Trim(dr2(iLoop).Item("MainDescr"))
                    PopulateCell(Trim(dr2(iLoop).Item("MainDescr")), iStartRow + iRow, 3, , 4, True, False, 14, , )
                    ws1.Cells.Hyperlinks.Add(Anchor:=ws1.Cells(iStartRow + iRow, 3), Address:="", _
                        SubAddress:="'" & ws2.Name & "'!A1", ScreenTip:="Open Defects List", _
                        TextToDisplay:=Trim(dr2(iLoop).Item("MainDescr")))

                    ws1.Cells(iStartRow + iRow, 3).Select()
                    With ExcelObj.Application.Selection
                        .Font.Bold = False
                        .Font.Underline = -4142     '' xlUnderlineStyleNone
                        .Font.Size = 14
                        .HorizontalAlignment = 1
                        .VerticalAlignment = 1
                        .WrapText = True
                    End With
                    ' ---------------------------------------------------------------------------------------------
                    iRow += 1

                    ' ------ Size Break-up ------------------------------------------------------------------------
                    strValue = Format_InspectionReport_ItemSizeString(Trim(dr2(iLoop).Item("pRowID")))
                    If Trim(strValue) <> "" Then
                        '' Increment Row
                        If iRow >= iRowCount Then
                            ws1.Rows((iStartRow + iRow - 1) & ":" & (iStartRow + iRow - 1)).Select()
                            ExcelObj.Application.Selection.Copy()
                            ws1.Range("A" & (iStartRow + iRow)).Select()
                            ExcelObj.Application.Selection.Insert(Shift:=-4121)
                            '' ws1.Rows((iStartRow + iRow) & ":" & (iStartRow + iRow)).Select()
                            ExcelObj.Application.Range("B" & (iStartRow + iRow) & ":" & "AA" & (iStartRow + iRow)).Select()
                            ExcelObj.Application.Selection.ClearContents()
                            ExcelObj.Application.Selection.MergeCells = False
                        End If
                        PopulateCell(Trim(strValue), iStartRow + iRow, 2, iStartRow + iRow, 12, True, False, 11, 1, 1)
                        iRow += 1

                    End If
                    ' ---------------------------------------------------------------------------------------------
                    iLoop += 1
                Loop

            End While
            If iRow > iRowCount Then iRowCount = iRow

            ws1.Select()
            PutBorder(iStartRow - 1, 2, iStartRow + iRowCount - 1, 27, 3, 3, 3, 3, 2, 2)


            Return iRowCount
        End Function
        Private Sub Format_InspectionReport_ItemMeasurementChart(ByVal drItem As DataRow)

            ' ------ Company Details ----------------------------------------------------------------------
            If ds.Tables(0).Rows.Count <> 0 Then
                With ws2
                    PopulateCell(Trim(ds.Tables(0).Rows(0).Item("CompanyName")).ToUpper(), 2, 2, , 10, False, True, 14, 1, 1)
                    PopulateCell(Trim(ds.Tables(0).Rows(0).Item("CompanyAddress")).ToUpper(), 3, 2, , 10, False, True, 12, 1, 1)
                    PopulateCell(" PHONE: " & Trim(ds.Tables(0).Rows(0).Item("Phone")).ToUpper(), 4, 2, , 10, False, True, 12, 1, 1)
                    PopulateCell("FAX: " & Trim(ds.Tables(0).Rows(0).Item("Fax")).ToUpper(), 5, 2, , 10, False, True, 12, 1, 1)
                End With
            End If
            ' ---------------------------------------------------------------------------------------------

            ' ------ Inspection Report Header -------------------------------------------------------------
            If ds.Tables(1).Rows.Count > 0 Then
                With ws2
                    PopulateCell("Report No.:" & " " & FrontObject.removeZeros(ds.Tables(1).Rows(0).Item("QRHdrID"), 3), _
                        4, 13, , 20, False, True, 11, 1, 1)
                    PopulateCell(Trim(ds.Tables(1).Rows(0).Item("Activity")).ToUpper, 7, 11, , 21, False, True, 11, -4108, 1)

                    PopulateCell(CommonFxn.DateCheck.DateToString(ds.Tables(1).Rows(0).Item("InspectionDt"), intDtFormat, True, True, "-"), _
                        7, 3, , 4, False, False, 11, 1, 1)

                    PopulateCell(Trim(ds.Tables(1).Rows(0).Item("Customer")), 2, 25, 3, 30, False, False, 11, 1, 1)
                    PopulateCell(Trim(ds.Tables(1).Rows(0).Item("Vendor")), 4, 25, 5, 30, False, False, 11, 1, 1)
                    PopulateCell(ds.Tables(1).Rows(0).Item("StatusDescr").ToString().ToUpper(), 45, 4, , 13, False, True, 11, -4108, 1)
                    PopulateCell(Trim(ds.Tables(1).Rows(0).Item("Inspector")), 47, 17, , 22, False, False, 11, -4108, 1)
                End With
            End If
            ' ---------------------------------------------------------------------------------------------

            ' ------ Style Details ------------------------------------------------------------------------
            PopulateCell(Trim(drItem.Item("BuyerPONo")), 6, 25, 7, 30, False, False, 11, 1, 1)
            PopulateCell(Trim(drItem.Item("Buyer_Dept")), 8, 25, 9, 30, False, False, 11, 1, 1)

            PopulateCell(Trim(drItem.Item("ItemRefPrint")), 9, 4, , 7, False, True, 11, 1, 1)
            PopulateCell(Trim(drItem.Item("MainDescr")), 9, 12, , 14, False, False, 11, 1, 1)
            PopulateCell(Trim(drItem.Item("MaterialName")), 9, 17, , 21, False, False, 11, 1, 1)


            PopulateCell(IIf(Val(drItem.Item("OrderQty")) > 0, Val(drItem.Item("OrderQty")), ""), 10, 4, , , False, True, 11, 1, 1)
            PopulateCell(IIf(Val(drItem.Item("InspectedQty")) > 0, Val(drItem.Item("InspectedQty")), ""), 10, 12, , , False, False, 11, 1, 1)
            PopulateCell(Trim(drItem.Item("ColorDescr")), 10, 17, , 21, False, False, 11, 1, 1)
            PopulateCell(CommonFxn.DateCheck.DateToString(drItem.Item("DeliveryDt"), intDtFormat, True, True, "-"), _
               10, 25, , 30, False, False, 11, 1, 1)


            PopulateCell(IIf(Val(drItem.Item("AvailableQty")) > 0, Val(drItem.Item("AvailableQty")), ""), 11, 4, , , False, True, 11, 1, 1)
            'PopulateCell(IIf(Val(drItem.Item("MajorDefectsAllowed")) > 0, Val(drItem.Item("MajorDefectsAllowed")), ""), 11, 13, , , False, False, 11, 1, 1)
            'PopulateCell(IIf(Val(drItem.Item("MajorDefectsAllowed")) > 0, Val(drItem.Item("MajorDefectsAllowed")), ""), 11, 16, , 17, False, False, 11, 1, 1)
            PopulateCell(Trim(drItem.Item("ShipVia")), 11, 25, , 30, False, False, 11, 1, 1)

            'PopulateCell(IIf(Val(drItem.Item("MajorDefect")) > 0, Val(drItem.Item("MajorDefect")), ""), 12, 13, , , False, False, 11, 1, 1)
            'PopulateCell(IIf(Val(drItem.Item("MinorDefect")) > 0, Val(drItem.Item("MinorDefect")), ""), 12, 16, , 17, False, False, 11, 1, 1)
            ' ---------------------------------------------------------------------------------------------
        End Sub
        Private Sub Format_InspectionReport_ItemDefectDetails(ByVal sQRPOItemDtlRowID As String, ByVal sItemDescr As String)
            Dim iLoop As Integer

            ' ------ Initialize Sheet ---------------------------------------------------------------------
            ws2.Select()
            PopulateCell("Item Description", 1, 1, , 5, False, True, 10, 1, 1)
            PopulateCell(sItemDescr, 2, 1, , 5, False, True, 11, 1, 1)

            PopulateCell("Defect Description", 3, 1, , , False, True, 10, 1, 1)
            PopulateCell("Critical", 3, 2, , , False, True, 10, -4152, 1)
            PopulateCell("Major", 3, 3, , , False, True, 10, -4152, 1)
            PopulateCell("Minor", 3, 4, , , False, True, 10, -4152, 1)
            PopulateCell("Total", 3, 5, , , False, True, 10, -4152, 1)
            ' ---------------------------------------------------------------------------------------------

            ' ------ Fill Data ----------------------------------------------------------------------------
            dr = ds.Tables(6).Select("QRPOItemDtlRowID = '" & sQRPOItemDtlRowID & "'")
            For iLoop = 0 To dr.Length - 1
                PopulateCell(Trim(dr(iLoop).Item("DefectDescription")), iLoop + 4, 1, , , False, True, 10, 1, 1)
                If Val(dr(iLoop).Item("CriticalDefect")) > 0 Then PopulateCell(Val(dr(iLoop).Item("CriticalDefect")), iLoop + 4, 2, , , False, True, 10, -4152, 1)
                If Val(dr(iLoop).Item("MajorDefect")) > 0 Then PopulateCell(Val(dr(iLoop).Item("MajorDefect")), iLoop + 4, 3, , , False, True, 10, -4152, 1)
                If Val(dr(iLoop).Item("MinorDefect")) > 0 Then PopulateCell(Val(dr(iLoop).Item("MinorDefect")), iLoop + 4, 4, , , False, True, 10, -4152, 1)
                If Val(dr(iLoop).Item("Total")) > 0 Then PopulateCell(Val(dr(iLoop).Item("Total")), iLoop + 4, 5, , , False, True, 10, -4152, 1)
            Next
            ' ---------------------------------------------------------------------------------------------

            ' ------ Format Sheet -------------------------------------------------------------------------
            iLoop = 13 : If dr.Length > 10 Then iLoop = 4 + dr.Length
            PutBorder(3, 1, iLoop, 5, 2, 2, 2, 2, 2, 1)
            ' ---------------------------------------------------------------------------------------------

        End Sub

        Private Function Format_InspectionReport_Comments(ByVal iStartRow As Integer) As Integer
            Dim iRowCount, iRecOffset, iRow As Integer
            iRowCount = 5 : iRecOffset = iRowCount

            If ds.Tables.Count < 4 Then Return iRecOffset
            If ds.Tables(3).Rows.Count < 1 Then Return iRecOffset

            If ds.Tables(3).Rows.Count > iRowCount Then
                iRecOffset = ds.Tables(3).Rows.Count
            End If

            For iRow = 0 To ds.Tables(3).Rows.Count - 1
                If iRow >= iRowCount Then
                    ws1.Rows((iStartRow + iRow - 1) & ":" & (iStartRow + iRow - 1)).Select()
                    ExcelObj.Application.Selection.Copy()
                    ws1.Range("A" & (iStartRow + iRow)).Select()
                    ExcelObj.Application.Selection.Insert(Shift:=-4121)
                    ws1.Range("A" & (iStartRow + iRow)).Select()
                    ExcelObj.Application.Selection.ClearContents()
                End If

                ws1.Cells(iStartRow + iRow, 2).Value = iRow + 1
                ws1.Cells(iStartRow + iRow, 3).Value = ds.Tables(3).Rows(iRow).Item("Comments").ToString().Trim()
            Next
            PutBorder(iStartRow - 1, 2, iStartRow + iRecOffset - 1, 27, 3, 3, 3, 3, 2, 2)

            Return iRecOffset
        End Function
        Private Sub Format_InspectionReport_Detail()
            Return
            Dim i, k, j, intRowCount, iLoop As Integer
            Dim intrownumber As Integer
            Dim strfieldvalue As String
            Dim TotalorderQty, TotalAvailableQty, TotalInspectedQty, TotalAcceptQty, TotalRejectQty, TotalMajorDefects, TotalMinorDefects, TotalItemQuantity As Double
            'To set Default Value
            TotalorderQty = 0 : TotalAvailableQty = 0 : TotalInspectedQty = 0 : TotalAcceptQty = 0 : TotalRejectQty = 0
            TotalMajorDefects = 0 : TotalMinorDefects = 0 : TotalItemQuantity = 0
            '-------------------------------------------------------------------------------------------------------
            strfieldvalue = ""
            intRowCount = 9
            '=======================================================================

            ''-------------------------------Create Check List-----------------------------------------------------------------------------------


            ''-------------------------------TakeCustomerItemRef---------------------------------------------------------------------------------
            iLoop = 0
            str = ""
            intrownumber = 10
            For iLoop = 0 To ds.Tables(2).Rows.Count - 1
                With ws1
                    If intrownumber > IIf(22 > intRowCount, 22, intRowCount) Then
                        .Range("B" & intrownumber + 1 & ":" & "Z" & intrownumber + 1).EntireRow.Select()
                        ExcelObj.Application.Selection.Insert()
                        intRowCount = intRowCount + 1
                    End If
                    .Cells(intrownumber, 18).Value = ds.Tables(2).Rows(iLoop).Item("ColorDescr").ToString()
                    TotalItemQuantity += ds.Tables(2).Rows(iLoop).Item("OrderQty")
                    .Cells(intrownumber, 20).value = ds.Tables(2).Rows(iLoop).Item("OrderQty")
                    .Cells(intrownumber, 26).value = "STYLE  " & ds.Tables(2).Rows(iLoop).Item("CustomerItemRef")
                End With
                intrownumber = intrownumber + 1

            Next
            ''----------------------------------------------------------------------------------------------------------------
            If intRowCount < 22 Then
                intrownumber = IIf(intrownumber < 22, 25, intRowCount = intrownumber + 3)
            Else
                intrownumber = intRowCount + 3
            End If
            'intrownumber = intRowCount + 3
            If ds1.Tables(0).Rows.Count > 0 Then
                For i = 0 To ds1.Tables(0).Rows.Count - 1
                    strfieldvalue = ds1.Tables(0).Rows(i).Item("BuyerPONo")

                    ''For Item
                    intrownumber = intrownumber + 1

                    dr = ds.Tables(2).Select("PONo = '" & Trim(strfieldvalue) & "'")

                    If dr.Length > 0 Then
                        For j = 0 To dr.Length - 1
                            With ws1
                                .Range("B" & intrownumber & ":" & "Z" & intrownumber).EntireRow.Select()
                                ExcelObj.Application.Selection.Insert()
                                .Range("C" & intrownumber & ":" & "D" & intrownumber).ClearContents()
                                .Range("C" & intrownumber & ":" & "D" & intrownumber).Select()
                                ExcelObj.Selection.Merge()
                                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                                    .Cells(intrownumber, 2).value = IIf(dr(j).Item("CustomerItemRef") = "", Trim(dr(j).Item("ItemNo")), dr(j).Item("CustomerItemRef"))
                                Else
                                    .Cells(intrownumber, 2).value = IIf(dr(j).Item("CustomerItemRef") = "", FrontObject.removeZeros(dr(j).Item("ItemNo"), 2), dr(j).Item("CustomerItemRef"))
                                End If
                                .Cells.Hyperlinks.Add(Anchor:=.Cells(intrownumber, 3), Address:="../Reports/ExcelReport.aspx?OptionID=" + strOptionID + "&Item=" + dr(j).Item("ItemNo") + "&ParamInfo=&rptType=OpenAnnexure", SubAddress:="A", ScreenTip:="Open Defects List", TextToDisplay:=dr(j).Item("MainDescr"))
                                .Cells(intrownumber, 7).value = dr(j).Item("MaterialName").ToString().ToUpper()

                                If dr(j).Item("OrderQty") <> 0 Then
                                    .Cells(intrownumber, 8).value = dr(j).Item("OrderQty")
                                End If
                                If dr(j).Item("AvailableQty") <> 0 Then
                                    .Cells(intrownumber, 9).value = dr(j).Item("AvailableQty").ToString()
                                    '.Cells(intrownumber, 10).value = dr(j).Item("AvailableQty").ToString()
                                    '.Cells(intrownumber, 11).value = dr(j).Item("AvailableQty").ToString()
                                End If
                                If dr(j).Item("InspectedQty") <> 0 Then
                                    .Cells(intrownumber, 12).value = dr(j).Item("InspectedQty")
                                End If
                                .Cells(intrownumber, 14).value = dr(j).Item("MajorDefectsAllowed")
                                .Cells(intrownumber, 15).value = dr(j).Item("MinorDefectsAllowed")
                                .Cells(intrownumber, 10).value = ""
                                .Cells(intrownumber, 24).value = dr(j).Item("CartonsPacked")
                                .Cells(intrownumber, 26).value = dr(j).Item("AllowedCartonInspection")


                                'To add All The Quantity
                                '----------------------------------------------------
                                TotalorderQty += dr(j).Item("OrderQty")
                                TotalAvailableQty += dr(j).Item("AvailableQty")
                                TotalInspectedQty += dr(j).Item("InspectedQty")
                                TotalAcceptQty += dr(j).Item("AcceptedQTy")
                                'If dr(j).Item("AllowedInspectionQty") <> 0 Or dr(j).Item("AcceptedQty") <> 0 Then
                                '    TotalRejectQty += (dr(j).Item("AcceptedQty") - dr(j).Item("AllowedInspectionQty"))
                                'End If
                                TotalMajorDefects += dr(j).Item("MajorDefect")
                                TotalMinorDefects += dr(j).Item("MinorDefect")
                                '----------------------------------------------------


                            End With

                            intrownumber = intrownumber + 1
                        Next
                    End If
                Next
                intrownumber = intrownumber + 11
                For k = 0 To ds.Tables(3).Rows.Count - 1
                    With ws1
                        .Cells(intrownumber, 2).value = "      " & (k + 1).ToString() & ") " & ds.Tables(3).Rows(k).Item("Comments")
                    End With
                    intrownumber = intrownumber + 1
                Next
                'ws1.Range("A" & intrownumber & ":" & "N" & intrownumber).ClearContents()
            End If
            '---------------------------------------------------------------------------------------
            '-----------------------------To set Total Qunatiy To Excel----------------------------------------
            'Dim strStartFooterNo As String
            'If intrownumber < 47 Then strStartFooterNo = 50 Else strStartFooterNo = intrownumber + 4
            ''------------------------------------------------------------------------------------------------
            'If TotalorderQty <> 0 Then ws1.Cells(strStartFooterNo, 3).value = TotalorderQty Else ws1.Cells(strStartFooterNo, 3).value = ""
            'If TotalAvailableQty <> 0 Then ws1.Cells(strStartFooterNo, 4).value = TotalAvailableQty Else ws1.Cells(strStartFooterNo, 4).value = ""
            'If TotalInspectedQty <> 0 Then ws1.Cells(strStartFooterNo, 5).value = TotalInspectedQty Else ws1.Cells(strStartFooterNo, 5).value = ""
            'If TotalAcceptQty <> 0 Then ws1.Cells(strStartFooterNo, 6).value = TotalAcceptQty Else ws1.Cells(strStartFooterNo, 6).value = ""
            'If TotalRejectQty <> 0 Then ws1.Cells(strStartFooterNo, 7).value = TotalRejectQty Else ws1.Cells(strStartFooterNo, 7).value = ""
            'If TotalMajorDefects <> 0 Then ws1.Cells(strStartFooterNo, 8).value = TotalMajorDefects Else ws1.Cells(strStartFooterNo, 8).value = ""
            'If TotalMinorDefects <> 0 Then ws1.Cells(strStartFooterNo, 9).value = TotalMinorDefects Else ws1.Cells(strStartFooterNo, 9).value = ""
            ''--------------------------------------------------------------------------------------------------

            'Return strStartFooterNo
        End Sub
#End Region

#Region " Blank Inspection File "
        Private Sub Format_BlankInspection_WS1_Header()

            Dim strfieldvalue, PicName, strQry, strProdCatg, strPoNo As String
            Dim i, intRow As Integer
            '-------------- Data Query ----------------------------------------------
            strQry = "Select logoimage as CompanyLogo from CompanyProfile"
            '-------------------------------------------------------------------------
            strQry &= "       " & Chr(253) & "            " & _
                      "Select InvNo, TotalCBM from InvoiceHdr " & _
                      "where InvoiceHdr.pRowID='" & Trim(strParamInfo) & "'"
            '-------------------------------------------------------------------------
            ds2 = CommonFxn.GetData(strQry)
            '-------------------------------------------------------------------------
            PicName = ds2.Tables(0).Rows(0).Item("CompanyLogo")
            Dim pic As String = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) _
                                & "sysImages\HomeImages\" & PicName
            '------------------------Insert Logo----------------------------------------
            ws1.Activate()
            ws1.Shapes.AddPicture(Trim(pic), Microsoft.Office.Core.MsoTriState.msoFalse, Microsoft.Office.Core.MsoTriState.msoCTrue, 1, 1, 300, 120)
            If CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~24") < 1 Then 'Or CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("VendorAcceptanceOn"), intDtFormat) = ""
                ExcelObj.ActiveSheet.PageSetup.LeftHeader = "DRAFT"
            End If

            '--------------------Po No ------------------------------------------
            If ds1.Tables(0).Rows.Count <> 0 Then
                strPoNo = ""
                If ds1.Tables(0).Rows.Count > 0 Then
                    For i = 0 To ds1.Tables(0).Rows.Count - 1
                        strfieldvalue = ds1.Tables(0).Rows(i).Item("BuyerPONo")
                        strPoNo &= strfieldvalue & ", "
                    Next
                    strPoNo = strPoNo.Substring(0, strPoNo.Length - 2)
                    ws1.Cells(10, 9).value = "P.O.No.:" & " " & strPoNo
                    With ws1
                        .Cells(3, 3).value = "Inspection Report (" & " " & ds.Tables(0).Rows(0).Item("Activity") & " ) "
                        .Cells(10, 1).value = "Date Of Inspection:" & " " & CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("InspectionDt"), intDtFormat)
                        .Cells(10, 3).value = "Vendor:" & " " & ds.Tables(0).Rows(0).Item("Vendor")
                        .Cells(11, 1).value = "Client Name:" & " " & ds.Tables(0).Rows(0).Item("Customer")
                        .Cells(12, 1).value = "AQL :" & " " & ds.Tables(0).Rows(0).Item("InspAbbrv")
                        .Cells(12, 2).value = "  " & ds.Tables(0).Rows(0).Item("QualityLevelMJ")
                        '                           ds.Tables(0).Rows(0).Item("QualityLevelMI")

                    End With
                End If

                If ds2.Tables(1).Rows.Count > 0 Then
                    ws1.Cells(11, 9).value = "Invoice No." & " " & ds2.Tables(1).Rows(0).Item("InvNo")
                    ws1.Cells(11, 12).value = "Total CBM:" & " " & ds2.Tables(1).Rows(0).Item("TotalCBM")
                End If
            End If

            If ds.Tables(1).Rows.Count > 0 Then
                strProdCatg = ""
                For i = 0 To ds.Tables(1).Rows.Count - 1
                    If InStr(strProdCatg, Trim(ds.Tables(1).Rows(i).Item("ProdCatg"))) < 1 Then
                        strProdCatg &= IIf(Trim(strProdCatg) = "", "", ",") & Trim(ds.Tables(1).Rows(i).Item("ProdCatg"))
                    End If
                Next
                ws1.Cells(11, 3).value = "Product Category:" & " " & strProdCatg
                'ws1.Cells(12, 6).value = "Ship Via:" & " " & ds.Tables(1).Rows(0).Item("ShipVia")
                ws1.Cells(12, 3).value = "Delivery Date:" & " " & ds.Tables(1).Rows(0).Item("DeliveryDt")
            End If

            ws1.Cells(8, 11).value = "Inspection Report No.:" & " " & FrontObject.removeZeros(strParamInfo, 3)

            If ds.Tables(1).Rows(0).Item("InspectedTillDate") <> 0 Then
                ws1.Cells(9, 1).value = "Completed:" & " " & ds.Tables(1).Rows(0).Item("InspectedTillDate")
            End If

            ' ---- Populate Signatory ------------------------------------------------------
            intRow = 87
            ws1.Cells(intRow, 1).value = "QR's Name: " & Trim(ds.Tables(0).Rows(0).Item("Inspector"))
            ws1.Cells(intRow, 3).value = "Merchant's Name: " & Trim(ds.Tables(1).Rows(0).Item("MR"))

            strfieldvalue = Trim(ds.Tables(0).Rows(0).Item("VendorContact"))
            If Trim(strfieldvalue) = "" Then strfieldvalue = Trim(ds.Tables(0).Rows(0).Item("Vendor"))
            ws1.Cells(intRow, 10).value = "Vendor's Repersentative Name: " & strfieldvalue
            ' ------------------------------------------------------------------------------


            ' ---- Populate Item Details ---------------------------------------------------
            intRow = 21
            intRow = Format_BlankInspection_WS1_Detail(intRow)
            ' ------------------------------------------------------------------------------

            ' ---- Populate Comments -------------------------------------------------------
            intRow += 20
            intRow = Format_BlankInspection_WS1_Footer(intRow)
            ' ------------------------------------------------------------------------------

            '------------------ Calling Report Footer Function -----------------------------


        End Sub
        Private Function Format_BlankInspection_WS1_Detail(ByVal intStartRow As Integer) As String

            Dim i, j, intRowNumber, intTotalRow, iSkuCol As Integer
            Dim strfieldvalue, strItemRef, strGItemRef As String
            Dim TotalorderQty, TotalAvailableQty, TotalInspectedQty, TotalAcceptQty, TotalRejectQty, TotalMajorDefects, TotalMinorDefects As Double
            'To set Default Value
            TotalorderQty = 0 : TotalAvailableQty = 0 : TotalInspectedQty = 0 : TotalAcceptQty = 0 : TotalRejectQty = 0
            TotalMajorDefects = 0 : TotalMinorDefects = 0
            '-------------------------------------------------------------------------------------------------------
            strfieldvalue = ""
            intRowNumber = intStartRow : intTotalRow = 58

            If ds1.Tables(0).Rows.Count < 1 Then Return intTotalRow
            '=======================================================================

            i = 0 : strGItemRef = "" : iSkuCol = 3
            While i < ds.Tables(1).Rows.Count
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strGItemRef = IIf(ds.Tables(1).Rows(i).Item("CustomerItemRef") = "", Trim(ds.Tables(1).Rows(i).Item("ItemNo")), ds.Tables(1).Rows(i).Item("CustomerItemRef"))
                Else
                    strGItemRef = IIf(ds.Tables(1).Rows(i).Item("CustomerItemRef") = "", FrontObject.removeZeros(ds.Tables(1).Rows(i).Item("ItemNo"), 2), ds.Tables(1).Rows(i).Item("CustomerItemRef"))
                End If
                If iSkuCol < 15 Then ws1.Cells(intTotalRow + 1, iSkuCol).value = strGItemRef : iSkuCol += 1


                Do While i < ds.Tables(1).Rows.Count
                    strItemRef = IIf(ds.Tables(1).Rows(i).Item("CustomerItemRef") = "", FrontObject.removeZeros(ds.Tables(1).Rows(i).Item("ItemNo"), 2), ds.Tables(1).Rows(i).Item("CustomerItemRef"))
                    If strItemRef <> strGItemRef Then Exit Do

                    'If ds.Tables(1).Select("CustomerItemNo = '" & ds.Tables(1).Rows(i).Item("CustomerItemNo") & "'").Length > 1 Then
                    strItemRef &= " (" & IIf(ds.Tables(1).Rows(i).Item("PONo") = "", FrontObject.removeZeros(ds.Tables(1).Rows(i).Item("IIPONo"), 2), ds.Tables(1).Rows(i).Item("PONo")) & ")"
                    'End If

                    With ws1
                        If intRowNumber >= intTotalRow Then
                            .Range("A" & intRowNumber & ":" & "N" & intRowNumber).EntireRow.Select()
                            ExcelObj.Application.Selection.insert()
                            .Range("J" & intRowNumber & ":" & "N" & intRowNumber).Select()
                            ExcelObj.Selection.Merge()
                            .Range("A" & (intRowNumber - 1) & ":" & "N" & (intRowNumber - 1)).Select()
                            ExcelObj.Selection.Copy()
                            .Range("A" & intRowNumber & ":" & "N" & intRowNumber).Select()
                            ExcelObj.ActiveSheet.Paste()
                            ws1.Range("A" & intRowNumber & ":" & "N" & intRowNumber).ClearContents()

                            intTotalRow += 1
                        End If

                        .Cells(intRowNumber, 1).value = strItemRef
                        .Cells(intRowNumber, 2).value = ds.Tables(1).Rows(i).Item("MainDescr")
                        If ds.Tables(1).Rows(i).Item("OrderQty") <> 0 Then
                            .Cells(intRowNumber, 3).value = ds.Tables(1).Rows(i).Item("OrderQty")
                        End If
                        If ds.Tables(1).Rows(i).Item("AvailableQty") <> 0 Then
                            .Cells(intRowNumber, 4).value = ds.Tables(1).Rows(i).Item("AvailableQty")
                        End If
                        If ds.Tables(1).Rows(i).Item("InspectedQty") <> 0 Then
                            .Cells(intRowNumber, 5).value = ds.Tables(1).Rows(i).Item("InspectedQty")
                        End If
                        If ds.Tables(1).Rows(i).Item("MajorDefect") <> 0 Then
                            .Cells(intRowNumber, 6).value = ds.Tables(1).Rows(i).Item("MajorDefect")
                        End If

                        .Cells(intRowNumber, 7).value = (ds.Tables(1).Rows(i).Item("MajorDefect") + 1)

                        If ds.Tables(1).Rows(i).Item("MajorDefect") <> 0 Then
                            .Cells(intRowNumber, 8).value = ds.Tables(1).Rows(i).Item("MajorDefect")
                        End If
                        If ds.Tables(1).Rows(i).Item("MinorDefect") <> 0 Then
                            .Cells(intRowNumber, 9).value = Convert.ToInt32(ds.Tables(1).Rows(i).Item("MinorDefect"))
                        End If
                        .Cells(intRowNumber, 10).value = ""
                    End With
                    intRowNumber += 1
                    i += 1
                Loop
            End While

            ' ----- Put Totals ---------------------------------------------------
            For i = 3 To 9
                ws1.Cells(intTotalRow, i).value = "=SUM(" & FrontObject.GetNextSrNo(i, "C") & intStartRow & ":" & FrontObject.GetNextSrNo(i, "C") & (intTotalRow - 1) & ")"
            Next
            ' --------------------------------------------------------------------

            PutBorder(intStartRow, 1, intTotalRow - 1, 3, 3, 3, 3, 2, 2)
            Return intTotalRow
        End Function
        Private Function Format_BlankInspection_WS1_Footer(ByVal intStartRow As Integer) As Integer

            Dim j, intRowNumber, intTotalRow As Integer

            intRowNumber = intStartRow : intTotalRow = intRowNumber + 9
            If ds.Tables(2).Rows.Count < 1 Then Return intTotalRow

            For j = 0 To ds.Tables(2).Rows.Count - 1

                If intRowNumber >= intTotalRow Then
                    With ws1
                        .Range("A" & intRowNumber & ":" & "N" & intRowNumber).EntireRow.Select()
                        ExcelObj.Application.Selection.insert()
                        .Range("A" & intRowNumber & ":" & "N" & intRowNumber).Select()
                        ExcelObj.Selection.Merge()
                        .Range("A" & (intRowNumber - 1) & ":" & "N" & (intRowNumber - 1)).Select()
                        ExcelObj.Selection.Copy()
                        .Range("A" & intRowNumber & ":" & "N" & intRowNumber).Select()
                        ExcelObj.ActiveSheet.Paste()
                        ws1.Range("A" & intRowNumber & ":" & "N" & intRowNumber).ClearContents()

                        intTotalRow += 1
                    End With
                End If

                ws1.Cells(intRowNumber, 1).value = ds.Tables(2).Rows(j).Item("Comments")
                intRowNumber += 1
            Next
            PutBorder(intStartRow - 1, 1, intTotalRow, 3, 3, 3, 3, 2, 2)
            PutBorder(intTotalRow, 1, intTotalRow, 3, 3, 2, 3, -1, -1)
            Return intTotalRow
        End Function

        Private Sub Format_BlankInspection_WS2_Header()

            Dim PicName, strQry As String
            '-------------- Data Query ----------------------------------------------
            strQry = "Select logoimage as CompanyLogo from CompanyProfile"
            ds2 = CommonFxn.GetData(strQry)
            '-------------------------------------------------------------------------
            PicName = ds2.Tables(0).Rows(0).Item("CompanyLogo")
            Dim pic As String = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) _
                                & "sysImages\HomeImages\" & PicName
            '------------------------Insert Logo------------------------------------
            ws2.Activate()
            ws2.Range("F2", "M2").Select()
            If CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~24") < 1 Or CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("VendorAcceptanceOn"), intDtFormat) = "" Then
                ExcelObj.ActiveSheet.PageSetup.LeftHeader = "DRAFT"
            End If

            ExcelObj.ActiveSheet.Pictures.Insert(pic).Select()
            ExcelObj.Selection.ShapeRange.ScaleWidth(0.72, 0, 0)
            ExcelObj.Selection.ShapeRange.ScaleHeight(0.19, 0, 0)
            '---------------------------------------------------------------- 
            ws2.Cells(2, 6).value = "Inspection Report (" & " " & ds.Tables(0).Rows(0).Item("Activity") & " ) "
            ws2.Cells(4, 1).value = "Client Name:" & " " & ds.Tables(0).Rows(0).Item("Customer")
            ws2.Cells(5, 13).value = "Date:" & " " & ds.Tables(0).Rows(0).Item("InspectionDt")
            ws2.Cells(6, 1).value = "AQL:" & " " & ds.Tables(0).Rows(0).Item("InspAbbrv")
            ws2.Cells(4, 13).value = "Inspection Report No.:" & " " & FrontObject.removeZeros(strParamInfo, 3)

            '------------------ Calling Report Footer Function -----------------------------
            Format_BlankInspection_WS2_Footer()

        End Sub
        Private Function Format_BlankInspection_WS2_Detail() As String

            Dim i As Integer
            Dim strSheet2RowCount As Integer
            Dim strfieldvalue As String
            '---------Setting Default Row No. To String Variable-----------
            strSheet2RowCount = 9
            '--------------------------------------------------------------
            If ds.Tables(1).Rows.Count <> 0 Then
                For i = 0 To ds.Tables(1).Rows.Count - 1
                    strfieldvalue = IIf(ds.Tables(1).Rows(i).Item("CustomerItemRef") = "", _
                                            FrontObject.removeZeros(ds.Tables(1).Rows(i).Item("ItemNo"), 2), _
                                            ds.Tables(1).Rows(i).Item("CustomerItemRef"))
                    'strItemCode = FrontObject.removeZeros(strfieldvalue, 3)
                    ws2.Cells(strSheet2RowCount, 1).value = strfieldvalue
                    strSheet2RowCount = strSheet2RowCount + 1
                    If strSheet2RowCount = 47 Or strSheet2RowCount > 47 Then
                        With ws2
                            .Range("A" & strSheet2RowCount & ":" & "Q" & strSheet2RowCount).Select()
                            ExcelObj.Application.Selection.insert()
                            .Range("A" & strSheet2RowCount - 1 & ":" & "Q" & strSheet2RowCount - 1).Select()
                            ExcelObj.Selection.Copy()
                            .Range("A" & strSheet2RowCount & ":" & "Q" & strSheet2RowCount).Select()
                            ExcelObj.ActiveSheet.Paste()
                        End With
                    End If
                Next
                ws2.Range("A" & strSheet2RowCount & ":" & "Q" & strSheet2RowCount).ClearContents()
            End If

            Return strSheet2RowCount
        End Function
        Private Sub Format_BlankInspection_WS2_Footer()

            Dim j As Integer
            Dim strSheet2RowCount, strSheet2FooterNo As String

            '- Calling Report Details Function & Getting Footer Start Cell No For Worksheet-2 --------
            strSheet2RowCount = Format_BlankInspection_WS2_Detail()
            '------------------------------------------------------------------------------
            If strSheet2RowCount < 47 Then strSheet2FooterNo = 84 Else strSheet2FooterNo = strSheet2RowCount + 30

            If ds.Tables(1).Rows.Count <> 0 Then
                ws2.Range("A" & strSheet2FooterNo & ":" & "E" & strSheet2FooterNo).Select()
                ExcelObj.Selection.Merge()
                ws2.Cells(strSheet2FooterNo, 1).value = "QR's Name:" & " " & ds.Tables(0).Rows(0).Item("Inspector")
            End If

            If ds.Tables(0).Rows.Count <> 0 Then
                With ws2
                    ws2.Range("F" & strSheet2FooterNo & ":" & "K" & strSheet2FooterNo).Select()
                    ExcelObj.Selection.Merge()
                    .Cells(strSheet2FooterNo, 6).value = "Merchant's Name:" & " " & ds.Tables(1).Rows(0).Item("MR")

                    ws2.Range("L" & strSheet2FooterNo & ":" & "Q" & strSheet2FooterNo).Select()
                    ExcelObj.Selection.Merge()
                    .Cells(strSheet2FooterNo, 12).value = "Vendor's Repersentative Name:" & " " & ds.Tables(0).Rows(0).Item("Vendor")
                End With
            End If

            If ds.Tables(2).Rows.Count <> 0 Then
                If ds.Tables(2).Rows.Count > 0 Then
                    strSheet2FooterNo = strSheet2FooterNo - 25
                    For j = 0 To ds.Tables(2).Rows.Count - 1
                        ws2.Cells(strSheet2FooterNo, 1).value = ds.Tables(2).Rows(j).Item("Comments")
                        strSheet2FooterNo = strSheet2FooterNo + 1
                        If j = 24 Or j > 24 Then
                            With ws2
                                .Range("A" & strSheet2FooterNo & ":" & "Q" & strSheet2FooterNo).EntireRow.Select()
                                ExcelObj.Application.Selection.insert()
                                .Range("A" & strSheet2FooterNo & ":" & "Q" & strSheet2FooterNo).Select()
                                ExcelObj.Selection.Merge()
                                .Range("A" & strSheet2FooterNo - 1 & ":" & "Q" & strSheet2FooterNo - 1).Select()
                                ExcelObj.Selection.Copy()
                                .Range("A" & strSheet2FooterNo & ":" & "Q" & strSheet2FooterNo).Select()
                                ExcelObj.ActiveSheet.Paste()
                            End With
                        End If
                    Next
                    ws2.Range("A" & strSheet2FooterNo & ":" & "Q" & strSheet2FooterNo).ClearContents()
                End If
            End If
            'ws2.Protect(Password:="Admin")
            ws1.Activate()

        End Sub

        Private Sub LoadDetail_BlankInspection()
            ' =================== Load Data ===========================================================================
            Dim i As Integer
            Dim strBpoString As String

            strBpoString = ""
            i = 0

            strQuery = " SELECT DISTINCT ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As BuyerPONo " & _
                " From QRPOItemDtl QRP " & _
                " Inner Join POItemDtl Dtl on Dtl.pRowID = QRP.POItemDtlRowID   " & _
                " Inner Join POItemHdr Hdr on Hdr.pRowID = Dtl.PoitemhdrID   " & _
                " Inner Join POHdr PO on PO.pRowID = Hdr.POID    " & _
                " Where QRP.QRHdrID = '" & Trim(strParamInfo) & "' "

            ds1 = CommonFxn.GetData(strQuery)

            ' -- Load QR Header ------------------------------------------
            strQuery = " Select QRHdr.pRowID, QRHdr.InspectionDt, '" & CommonFxn.SystemValues.Item("CompanyName") & "' as CompanyName, " & _
                " ISNULL(QRHdr.CustomerID,'') As CustomerID, ISNULL(Cust.DisplayName,'') as Customer,  " & _
                " ISNULL(QRHdr.VendorID,'') As VendorID, ISNULL(Ven.DisplayName,'') as Vendor,  " & _
                " InspLvl.InspAbbrv, QllvlMJ.QualityLevel as QualityLevelMJ, QllvlMI.QualityLevel as QualityLevelMI, " & _
                " ISNULL(QRHdr.InspectorID, '') as InspectorID, ISNULL(sdQR.UserName,'') as Inspector, " & _
                " ISNULL(gActivity.MainDescr,'') As Activity, " & _
                " ISNULL(QRHdr.Status, '') as Status, ISNULL(sysStatus.MainDescr,'') As StatusDescr,  ISNULL(QRHdr.VendorContact,'') As VendorContact, ISNULL(QRHdr.VendorAcceptanceOn,'') As  VendorAcceptanceOn" & _
                " From QRFeedbackhdr QRHdr " & _
                " Inner Join AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
                " Inner Join AssoHeader Ven On Ven.pRowID = QRHdr.VendorID " & _
                " Inner Join InsplvlHdr InspLvl On InspLvl.pRowID = QRHdr.InspectionLevel " & _
                " Inner Join QualityLevel QllvlMJ On QllvlMJ.pRowID = QRHdr.QLMajor " & _
                " Inner Join QualityLevel QllvlMI On QllvlMI.pRowID = QRHdr.QLMinor " & _
                " Left join SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
                " Left Join GenMst gActivity On gActivity.pGenRowID = QRHdr.ActivityId " & _
                " Left Join sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status) " & _
                " Where QRHdr.pRowID = '" & Trim(strParamInfo) & "' "
            '' ----------------------------------------------------------------

            ' '' Load Invoice Item Details
            strQuery &= "       " & Chr(253) & "            " & _
               " Select ISNULL(genShipVia.MainDescr,'') As ShipVia, ISNULL(DtlItm.ItemNo,'') As ItemNo, Hdr.DeliveryDt, " & _
               " /* MainDescr = (Case When LTrim(RTrim(ISNULL(DtlItm.ItemDescr,''))) <> '' Then LTrim(RTrim(ISNULL(DtlItm.ItemDescr,''))) " & _
               "                   Else LTrim(RTrim(ISNULL(gdProductCategory.MainDescr,''))) End) */  " & _
               " ISNULL(Hdr.CustomerItemDescr,'') As MainDescr, " & _
               " Dtl.OrderQty,   " & _
               " ISNULL((Select SUM(Case  " & _
               "                   When QRH.Status in ('00','10') Then QRPO.OrderQty   " & _
               "                   When QRH.Status in ('40','45','50') Then QRP.AcceptedQty  " & _
               "                   Else QRP.AvailableQty   " & _
               "               End) As EarlierInspected   " & _
               "       From QRPOItemDtl QRP   " & _
               "       Inner Join QRFeedbackhdr QRH on QRH.pRowID = QRP.QRHdrID And QRH.ActivityID = QRHdr.ActivityID  " & _
               "                  And QRH.Status in ('00','10','30','40','45','50')  " & _
               "       Inner Join POItemDtl QRPO on QRPO.pRowID = QRP.POItemDtlRowID " & _
               "       Where QRP.POItemDtlRowID = QRItem.POItemDtlRowID  " & _
               "           And QRP.QRHdrID <> QRItem.QRHdrID),0) as InspectedTillDate, QRItem.AvailableQty, " & _
               " QRItem.InspectedQty, QRItem.CriticalDefect, QRItem.MajorDefect, QRItem.MinorDefect, " & _
               " QRItem.pRowID, QRItem.POItemDtlRowID, QRItem.QRHdrId, QRItem.AllowedInspectionQty, " & _
               " QRItem.AcceptedQty, QRItem.FurtherInspectionReqd, QRItem.CartonsPacked, QRItem.AllowedCartonInspection,  " & _
               " QRItem.CartonsInspected,   " & _
               " ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As PONO,   " & _
               " ISNULL(PO.IIPONo,'') As IIPONo, ISNULL(PO.DeptID,'') As DeptID, " & _
               " ISNULL(genDept.MainDescr, genDept.SubDescr) As Buyer_Dept, " & _
               " ISNULL(Hdr.ShipModeID, '') As ShipModeID, ISNULL(genMode.MainDescr, genMode.SubDescr) As Ship_Mode, " & _
               " ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, ISNULL(Hdr.VendorItemRef,'') As VendorItemRef,  " & _
               " CustomerItemNo = (Case When ISNULL(Hdr.CustomerItemRef,'') <> '' Then ISNULL(Hdr.CustomerItemRef,'') Else ISNULL(DtlItm.ItemNo,'') End), " & _
               " ISNULL(GenMst.MainDescr,'') As ColorDescr, ISNULL(Dtl.ColorID,''), ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
               " ISNULL(gdProduct.MainDescr,'') As Product, QRItem.CartonsPacked , QRItem.CartonsInspected,ISNULL(umMR.UserName,'') as MR, " & _
               " ISNULL(gdProductCategory.MainDescr,'') As ProdCatg, Dtl.PoitemhdrID  " & _
               " From QRPOItemDtl QRItem " & _
               " Inner Join QRFeedbackhdr QRHdr on QRHdr.pRowID = QRItem.QRHdrID " & _
               " Inner Join POItemDtl Dtl on Dtl.pRowID = QRItem.POItemDtlRowID " & _
               " Inner Join POItemHdr Hdr on Hdr.pRowID = Dtl.PoitemhdrID " & _
               " Inner Join POHdr PO on PO.pRowID = Hdr.POID  " & _
               " Left Join SubTeamHeader umMR on umMR.pRowID = PO.MRTeam " & _
               " Left Join ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID " & _
               " Left join gdProduct gdProduct On gdProduct.pGenRowID = DtlItm.ProdID " & _
               " Left join gdProductCategory On gdProductCategory.pGenRowID = DtlItm.CatgID " & _
               " Left join GenMst On GenMst.pGenRowID = Hdr.ColorID And GenMst.GenID = '010' " & _
               " Left join GenMst genDept On genDept.pGenRowID = Po.DeptID And genDept.GenID = '315' " & _
               " Left join GenMst genMode On genMode.pGenRowID = Hdr.shipmodeid And genMode.GenID = '175' " & _
               " Left join GenMst genClr On genClr.pGenRowID = Dtl.ColorID And genClr.GenID = '010' " & _
               " Left Join Genmst genShipVia on genShipVia.pGenRowID=hdr.ShipModeID and genShipVia.genid='175' " & _
               " Where QRItem.QRHdrID = '" & Trim(strParamInfo) & "' " & _
               " Order by ISNULL(Hdr.CustomerItemRef,''), ISNULL(DtlItm.ItemNo,''), ISNULL(PO.BuyerPONo,''), ISNULL(PO.IIPONo,''), QRItem.pRowID"
            ' ----------------------------------------------------------------
            ' -- Load Comments--------------------------------------------------
            strQuery &= "               " & Chr(253) & "                " & _
                           " Select pRowID, QRHdrID, Comments From QRFeedbackComments " & _
                           " Where QRHdrID = '" & Trim(strParamInfo) & "' Order by pRowID "
            ' ------------------------------------------------------------------

            ds = CommonFxn.GetData(strQuery)
        End Sub
#End Region

#Region " Excel Functions "

        ' ''  1 - Left
        ' ''  -4108 - Center
        ' ''  -4152 - Right
        'Private Sub PopulateCell(ByVal sVal As String, ByVal iRow As Integer, ByVal iCol As Integer, _
        '        Optional ByVal iRow2 As Integer = 0, Optional ByVal iCol2 As Integer = 0, _
        '        Optional ByVal bWrap As Boolean = False, Optional ByVal bBold As Boolean = False, _
        '        Optional ByVal iFontSize As Int16 = 9, Optional ByVal iHAlign As Int16 = 1, Optional ByVal iVAlign As Int16 = 1)

        '    If iRow2 < 1 Then iRow2 = iRow
        '    If iCol2 < 1 Then iCol2 = iCol
        '    ExcelObj.Application.Cells(iRow, iCol) = Replace(sVal, Chr(13), Chr(10))
        '    ExcelObj.Application.Range(FrontObject.GetNextSrNo(iCol, "C") & iRow & ":" & FrontObject.GetNextSrNo(iCol2, "C") & iRow2).Select()
        '    With ExcelObj.Application.Selection
        '        .HorizontalAlignment = iHAlign
        '        .VerticalAlignment = iVAlign
        '        .Orientation = 0
        '        .AddIndent = False
        '        .ShrinkToFit = False
        '        .MergeCells = True
        '        .WrapText = bWrap
        '    End With

        '    With ExcelObj.Application.Selection.Font
        '        .Name = "Arial"
        '        If bBold Then .FontStyle = "Bold"
        '        .Size = iFontSize
        '        .Strikethrough = False
        '        .Superscript = False
        '        .Subscript = False
        '        .OutlineFont = False
        '        .Shadow = False
        '    End With
        'End Sub
        'Private Sub PutBorder(ByVal iRow As Integer, ByVal iCol As Integer, _
        '             Optional ByVal iRow2 As Integer = 0, Optional ByVal iCol2 As Integer = 0, _
        '             Optional ByVal iBorderLeft As Int16 = -1, Optional ByVal iBorderTop As Int16 = -1, _
        '             Optional ByVal iBorderBottom As Int16 = -1, Optional ByVal iBorderRight As Int16 = -1, _
        '             Optional ByVal iInsideVertical As Int16 = -1, Optional ByVal iInsideHorizontal As Int16 = -1)

        '    If iRow2 < 1 Then iRow2 = iRow
        '    If iCol2 < 1 Then iCol2 = iCol

        '    ExcelObj.Application.Range(FrontObject.GetNextSrNo(iCol, "C") & iRow & ":" & FrontObject.GetNextSrNo(iCol2, "C") & iRow2).Select()

        '    PutOneBorder(5, 0)                  '' xlDiagonalDown
        '    PutOneBorder(6, 0)                  '' xlDiagonalUp
        '    PutOneBorder(7, iBorderLeft)            '' xlEdgeLeft
        '    PutOneBorder(8, iBorderTop)             '' xlEdgeTop
        '    PutOneBorder(9, iBorderBottom)          '' xlEdgeBottom
        '    PutOneBorder(10, iBorderRight)          '' xlEdgeRight
        '    PutOneBorder(11, iInsideVertical)       '' xlInsideVertical
        '    PutOneBorder(12, iInsideHorizontal)     '' xlInsideHorizontal


        'End Sub

        'Private Sub PutOneBorder(ByVal iBorder As Int16, ByVal iWeight As Int16)
        '    ''  5 - xlDiagonalDown
        '    ''  6 - xlDiagonalUp
        '    ''  7 - xlEdgeLeft
        '    ''  8 - xlEdgeTop
        '    ''  9 - xlEdgeBottom
        '    '' 10 - xlEdgeRight
        '    '' 11 - xlInsideVertical
        '    '' 12 - xlInsideHorizontal

        '    If iWeight < 0 Then Exit Sub

        '    If iWeight < 1 Then
        '        ExcelObj.Application.Selection.Borders(iBorder).LineStyle = -4142
        '        Exit Sub
        '    End If

        '    With ExcelObj.Application.Selection.Borders(iBorder)
        '        If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~11")) > 0 Then
        '            .LineStyle = 1
        '            .ColorIndex = RGB(0, 0, 0)
        '            .TintAndShade = 0
        '        End If
        '        .Weight = iWeight
        '    End With

        'End Sub
        'Private Sub PutColumnWidth(ByVal ws0 As Excel.Worksheet, ByVal iCol As Integer, ByVal iWidth As Double)
        '    ws0.Columns(iCol).Select()
        '    ExcelObj.Selection.ColumnWidth = iWidth
        'End Sub

#End Region

        'Protected Sub Page_Unload(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Unload

        'End Sub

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

        Private Sub LoadData_CommissionNote()
            Dim strView As String
            strView = ""
            ' ====== Load Data =================================================================================
            ' Load Header Data
            strQuery = "Select Asso.CST,Asso.PAN,DNHdr.pRowID, DNHdr.DNNo, DNHdr.DNRefNo, DNHdr.DNDt, DNHdr.DNDueDt, DNHdr.DNAmount, DNHdr.DNRemarks, DNHdr.AutoCompute, " & _
                        " DNHdr.AssociateTypeID, sys.SubDescr As AssociateTypeName, DNHdr.AssoID, " & _
                        " AssoName = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(BillToAdd.DisplayName,'') ELSE ISNULL(Asso.DisplayName,'') END) , " & _
                        " ISNULL(DNHdr.DepartmentID,'') as DepartmentID, ISNULL(DNHdr.AssoContactID,'') As AssoContactID, " & _
                        " ISNULL(DNHdr.CurrencyID,'') as CurrencyID," & _
                        " Address = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(BillToAdd.Address,'') ELSE ISNULL(Address.Address,'') END) , " & _
                        " City = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(BillToAdd.City,'') ELSE ISNULL(Address.City,'') END) , " & _
                        " Zip = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(BillToAdd.Zip,'') ELSE ISNULL(Address.Zip,'') END) , " & _
                        " State = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(BillToAdd.State,'') ELSE ISNULL(Address.State,'') END) , " & _
                        " CountryID = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(BillToAdd.CountryID,'') ELSE ISNULL(Address.CountryID,'') END) , " & _
                        " CountryName = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(gdBillCountry.MainDescr,'') ELSE ISNULL(gdCountry.MainDescr,'') END) , " & _
                        " ZoneID = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(BillToAdd.ZoneID,'') ELSE ISNULL(Address.ZoneID,'') END) , " & _
                        " CountryCode = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(BillToAdd.CountryCode,'') ELSE ISNULL(Address.CountryCode,'') END) , " & _
                        " CityCode = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(BillToAdd.CityCode,'') ELSE ISNULL(Address.CityCode,'') END) , " & _
                        " AssoGSTIN=(CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN '' ELSE ISNULL(Asso.ST,'') END) , " & _
                        " ISNULL((Select SUM(DNRcptDtl.RcptAmount+DNRcptDtl.WaivedAmount) From DNRcptDtl " & _
                        "           Inner Join DNDtl on DNRcptDtl.DNDtlID=DNDtl.pRowID " & _
                        "           Where DNDtl.DNHdrID = DNHdr.pRowID),0) As ReceivedTD, " & _
                        " DateAdd(ss," & CommonFxn.User.TimeDiff & ", DNHdr.recAddDt) As recAddDt, " & _
                        " DateAdd(ss," & CommonFxn.User.TimeDiff & ", DNHdr.recDt) As recDt, " & _
                        " ISNULL(um.UserName,'') As recUserName, DNHdr.Status ," & _
                        " CurrencyDescr =  (Case gdCurr.Abbrv When '' Then '' Else ' '+ gdCurr.Abbrv +' ' End) , " & _
                        " " & _
                        " ISNULL(DNHdr.CompanyID,'') As CompanyID, ISNULL(gdCompany.PAN,'') As Company_PAN, ISNULL(gdCompany.ST,'') As Company_ST, " & _
                        " CompanyName = (Case ISNULL(gdCompany.Name,'') When '' Then ISNULL(gdCompany.DisplayName,'') Else ISNULL(gdCompany.Name,'') End), " & _
                        " ISNULL(gdCompany.CIN,'') As Company_CIN, ISNULL(gdCompanyAddr.Address,'') As CompanyAddress, ISNULL(gdCompanyAddr.City,'') As CompanyCity, " & _
                        " ISNULL(gdCompanyAddr.Zip,'') As CompanyZip, ISNULL(gdCompanyAddr.State,'') As CompanyState, " & _
                        " ISNULL(gdCompanyAddr.CountryID,'') As CompanyCountryID, ISNULL(gdCompanyAddrCountry.MainDescr,'') As CompanyCountryDescr, " & _
                        " ISNULL(gdCompanyAddr.CountryCode,'') As CompanyCountryCode, ISNULL(gdCompanyAddr.CityCode,'') As CompanyCityCode, " & _
                        " ISNULL(gdCompanyAddr.PhoneNo1,'') As CompanyPhoneNo1, ISNULL(gdCompanyAddr.PhoneNo2,'') As CompanyPhoneNo2, ISNULL(gdCompanyAddr.PhoneNo3,'') As CompanyPhoneNo3, " & _
                        " ISNULL(gdCompanyAddr.Fax,'') As CompanyFax, ISNULL(gdCompanyAddr.Email,'') As CompanyEmail, ISNULL(gdCompanyAddr.WebURL,'') As CompanyWebURL, " & _
                        " ISNULL((select ISNULL(U.UDPValue,'') as UDPValue from DNHdr " & _
                        "           Inner Join AssoHeader Ah on Ah.pRowID = DNHdr.CompanyID " & _
                        "           Inner Join UDPs u on u.ContextId = Ah.pRowID and u.contextType ='91' " & _
                        "           Inner Join GenMst Gm on Gm.pGenRowID =u.UDPID and U.ContextType = GM.MainID and gm.GenID ='310' " & _
                        "           Where DNHdr.pRowID = 'GN10000751' and gm.SubDescr='HSN Code'and gm.recEnable='1'),'') As CompnayHSNCode," & _
                        " " & _
                        " ISNULL(DNHdr.BankID,'') As BankID,isnull(TaxAmount ,0)TaxAmount,convert(numeric(18,2),(isnull(DNAmount,0)+isnull(TaxAmount ,0)))NetAmount, " & _
                        " BankName = (Case ISNULL(gdBankAddr.Name,'') When '' Then ISNULL(gdBankAddr.DisplayName,'') Else ISNULL(gdBankAddr.Name,'') End), " & _
                        " ISNULL(gdBankAddr.Address,'') As BankAddress, ISNULL(gdBankAddr.City,'') As BankCity, " & _
                        " ISNULL(gdBankAddr.Zip,'') As BankZip, ISNULL(gdBankAddr.State,'') As BankState, " & _
                        " ISNULL(gdBankAddr.CountryID,'') As BankCountryID, ISNULL(gdBankAddrCountry.MainDescr,'') As BankCountryDescr, " & _
                        " ISNULL(gdBankAddr.CountryCode,'') As BankCountryCode, ISNULL(gdBankAddr.CityCode,'') As BankCityCode, " & _
                        " ISNULL(gdBankAddr.PhoneNo1,'') As BankPhoneNo1, ISNULL(gdBankAddr.PhoneNo2,'') As BankPhoneNo2, ISNULL(gdBankAddr.PhoneNo3,'') As BankPhoneNo3, " & _
                        " ISNULL(gdBankAddr.Fax,'') As BankFax, ISNULL(gdBankAddr.Email,'') As BankEmail, ISNULL(gdBankAddr.WebURL,'') As BankWebURL, " & _
                        " ISNULL(gdBankAddr.chrVal1,'') As BankAccountNo, ISNULL(gdBankAddr.chrVal2,'') As BankSwiftCode, ISNULL(gdBankAddr.chrVal3,'') As BankTelexNo, " & _
                        " " & _
                        " ISNULL(DNHdr.DepartmentID,'') as DepartmentID, ISNULL(gdDept.MainDescr,'') As DepartmentName, " & _
                        " ISNULL(DNHdr.AssoContactID,'') As AssoContactID, " & _
                        " AssoContactName = (Case ISNULL(gdAssoContact.Name,'') When '' Then ISNULL(gdAssoContact.DisplayName,'') Else ISNULL(gdAssoContact.Name,'') End), " & _
                        " " & _
                        " DateAdd(ss,1, DNHdr.recAddDt) As recAddDt,  DateAdd(ss,1, DNHdr.recDt) As recDt,  " & _
                        " ISNULL(um.UserName,'') As recUserName, DNHdr.Status, " & _
                        " (SELECT sum(isnull(TaxCalculateValue,0)) FROM CommisionNoteTaxCalculation where InvoiceHdrID =DNHdr.pRowID) As Commission_Page, Convert(varchar(max), '') As PaymentDetails " & _
                        "    " & _
                        " From DNHdr " & _
                        " Inner Join sysData22 sys on sys.GenID='31' And sys.MainID='10' And sys.SubID = DNHdr.AssociateTypeID " & _
                        " Inner Join AssoHeader Asso On Asso.pRowID = DNHdr.AssoID  " & _
                        " Left join AssoAddress Address on Address.AssoID = Asso.pRowID and Address.AddrType='01' " & _
                        " Left outer join gdCountry gdCountry on Address.CountryID = gdCountry.pGenRowID " & _
                        " Left join AssoAddress BillToAdd on BillToAdd.pRowID = DNHdr.AssoAddressID" & _
                        " Left outer join gdCountry gdBillCountry on BillToAdd.CountryID = gdBillCountry.pGenRowID " & _
                        " Left Join UserMaster um On um.pUserID = DNHdr.recUser " & _
                        " Left join AssoDepartment gdAssoDepartment on gdAssoDepartment.pRowID = DNHdr.DepartmentID " & _
                        " Left join GenMst gdDept on gdDept.pGenRowID = gdAssoDepartment.DeptID " & _
                        " Left join AssoContact gdAssoContact on gdAssoContact.pRowID = DNHdr.AssoContactID " & _
                        " " & _
                        " Left Join AssoHeader gdCompany on gdCompany.pRowID = DNHdr.CompanyID  " & _
                        " Left Join AssoAddress gdCompanyAddr on gdCompanyAddr.AddrType = '01' And gdCompanyAddr.AssoID = gdCompany.pRowID " & _
                        " Left Join GenMst gdCompanyAddrCountry on gdCompanyAddrCountry.pGenRowID = gdCompanyAddr.CountryID  " & _
                        " " & _
                        " Left Join AssoAddress gdBankAddr on gdBankAddr.AddrType = '35' And gdBankAddr.pRowID = DNHdr.BankID  " & _
                        " Left Join GenMst gdBankAddrCountry on gdBankAddrCountry.pGenRowID = gdBankAddr.CountryID  " & _
                        " " & _
                        " Left Join GenMst gdCurr on gdCurr.pGenRowID=DNHdr.CurrencyID and gdCurr.GenID='180'  " & _
                        " Where DNHdr.pRowID = '" & Trim(strOptionID) & "'"


            ' Load Invoice Details
            '-------- View for Selected Invoices for the Debit Note -----------
            strView = " Select DNHdr.AssociateTypeID,DNDtl.pRowID, DNDtl.CurrConv, DNDtl.CalcDNAmount, DNDtl.DNAmount, " & _
                " dn.InvHdrID, dn.AssoID2, dn.CurrencyID, dn.InvAmount, dn.CommissionAmount, " & _
                " " & _
                " ISNULL((Select SUM(DNRcptDtl.RcptAmount+DNRcptDtl.WaivedAmount) From DNRcptDtl " & _
                "            Inner Join DNRcptHdr on DNRcptHdr.pRowID = DNRcptDtl.RcptHdrID And DNRcptHdr.Status <> 50 " & _
                "            Where DNRcptDtl.DNDtlID = DNDtl.pRowID),0) As RecdTD, " & _
                " " & _
                " 1 As IsSelected, 0 as recDirty " & _
                " From DNDtl " & _
                " Inner Join DNHdr on DNHdr.pRowID = DNDtl.DNHdrID " & _
                " Inner Join DNInvoiceDtl dn on DNHdr.AssociateTypeID = dn.AssociateTypeID " & _
                "       And DNHdr.AssoID = dn.AssoID And DNDtl.InvHdrID = dn.InvHdrID " & _
                " Where DNDtl.DNHdrID = '" & Trim(strOptionID) & "'"



            strQuery &= "       " & Chr(253) & "            " & _
                " SELECT * FROM  (Select tbl.pRowID, tbl.IsSelected,Isnull(A3.DesignNO,POItemHdr.CustomerItemRef) ItemDescr, " & _
                " (isnull((SELECT DISTINCT (case when tbl.AssociateTypeID ='01' then x20.CommissionCustomerPage ELSE x20.CommissionVendorPage END) FROM POItemDtl x10,POItemHdr x20,POHdr x30 WHERE x10.POItemHdrID=InvPoDtl.POItemHdrID AND x10.POItemHdrID =x20.pRowID and x20.POID =x30.pRowID ),'')) InvCommission ," & _
                " tbl.recDirty,  tbl.AssoID2, a.DisplayName As PartyName,  tbl.CurrConv, Case When iHdr.InvValueForCommissionNote > 0 Then iHdr.vInvoiceValue Else iHdr.vGoodsValue End InvAmount, tbl.CommissionAmount, tbl.RecdTD, tbl.CalcDNAmount, tbl.DNAmount,   " & _
                " tbl.InvHdrID, iHdr.InvNo, iHdr.InvDt,A1.ItemID,ISNULL(InvPoDtl.AvgPrice,InvPoDtl.Netprice) Price ,InvPoDtl.ShippedQty  ,ISNULL(umLR.UserName,'') As LR, " & _
                " /* ISNULL(vAWB.AWBNo,'') As AWBNo, vAWB.AwbDate,  ISNULL(VH.pRowID,'') as VesselID, ISNULL(VH.VesselDescr,'') As VesselDescr, VH.ETD, VH.ActETD, */  " & _
                " ISNULL(iHdr.CurrencyID,'') As CurrencyID, " & _
                " CurrencyDescr = (Case ISNULL(gdCurr.Abbrv,'') When '' Then ISNULL(gdCurr.MainDescr,'') Else ISNULL(gdCurr.Abbrv,'') End), " & _
                " (isnull((SELECT DISTINCT x3.BuyerPONo FROM POItemDtl x1,POItemHdr x2,POHdr x3 WHERE x1.POItemHdrID=InvPoDtl.POItemHdrID AND x1.POItemHdrID =x2.pRowID and x2.POID =x3.pRowID ),'')) POItemHdrID," & _
                " (isnull((SELECT DISTINCT   (Case ISNULL(x4.Abbrv,'') When '' Then ISNULL(x4.MainDescr,'') Else ISNULL(x4.Abbrv,'') End) FROM POItemDtl x1,POItemHdr x2,POHdr x3,GenMst x4 WHERE x1.POItemHdrID=InvPoDtl.POItemHdrID AND x1.POItemHdrID =x2.pRowID and x2.POID =x3.pRowID and x3.PriceTermID=x4.pGenRowID  ),'')) PriceTerms,iHdr.vDiscount, " & _
                "   ISNULL((InvPoDtl.ShippedQty ) * (InvPoDtl.Netprice)*(tbl.CurrConv)*((SELECT DISTINCT (case when tbl.AssociateTypeID ='01' then x20.CommissionCustomerPage ELSE x20.CommissionVendorPage END) FROM POItemDtl x10,POItemHdr x20,POHdr x30 WHERE x10.POItemHdrID=InvPoDtl.POItemHdrID AND x10.POItemHdrID =x20.pRowID and x20.POID =x30.pRowID )) /100,'') as TotalAmount, " & _
                "  iHdr.vGoodsValueINR, Case When iHdr.InvValueForCommissionNote > 0 Then iHdr.vInvoiceValueINR Else iHdr.vGoodsValueINR End As vFOBValueINR," & _
                " iHdr.InvValueForCommissionNote,iHdr.ConRateINR, " & _
                "  TotalDiscountINR= ISNULL (iHdr.vFreightINR,0)+ ISNULL(iHdr.vInsuranceINR,0)+ISNULL(iHdr.vDutyINR,0)+ISNULL(iHdr.vForwardingINR,0)+ISNULL(iHdr.vCommissionINR,0)+ISNULL(iHdr.VdiscountINR,0)+ISNULL(iHdr.votherDdnINR,0)+ISNULL(iHdr.vAdditionalChargesINR,0)+ISNULL(iHdr.vHandlingChargesINR,0) " & _
                " From (" & _
                " " & strView & _
                " ) tbl  " & _
                " Inner Join InvoiceHdr iHdr on iHdr.pRowID = tbl.InvHdrID   " & _
                " Inner Join InvoicePoDtl InvPoDtl on InvPoDtl.InvHdrID=iHdr.pRowID " & _
                " Inner join POItemHdr on POItemHdr.pRowID=InvPoDtl.POItemHdrID  " & _
                " Inner join POItemDtl A1 on a1.POItemHdrID=POItemHdr.pRowID  " & _
                " Inner Join ItemMst A3 ON a3.pRowID =A1.ItemID  " & _
                " Inner Join AssoHeader a on a.pRowID = tbl.AssoID2  " & _
                " Left Join SubTeamHeader umLR on umLR.pRowID=iHdr.LrID  " & _
                " Left Join GenMst gdCurr on gdCurr.pGenRowID = iHdr.CurrencyID  " & _
                " /*Inner Join VesselAwbDtl vAWB on vAWB.pRowID = iHdr.AWBNo  " & _
                " Inner Join VesselHeader VH on VH.pRowID = vAWB.VesselHdrID*/" & _
                " ) as tab2  " & _
                " Order by tab2.IsSelected Desc, tab2.InvDt, tab2.InvNo "

            '--Company NAme And Address----------------------------------------

            strQuery &= "       " & Chr(253) & "            " & _
                " Select Name as CompanyName/*=Case DisplayName when '' Then Name Else DisplayName End */,Address as Address, " & _
                " ISNULL(City,'') As City,ISNULL(Zip,'') As Zip,ISNULL(State,'') As State " & _
                " From CompanyMaster "

            'strQuery &= "       " & Chr(253) & "            " & _
            '"SELECT A2.MainDescr ,A1.* FROM CommisionNoteTaxCalculation A1,GenMst A2 where a1.TaxHeadID =a2.pGenRowID and taxcalculatevalue<>0 and InvoiceHdrID ='" + Trim(strOptionID) + "'"

            ' ------ Load Invoice Details -------------------------------------
            strQuery &= "         " & Chr(253) & " "
            strQuery &= " Select VTax.pRowID As Row_ID, Isnull(VTax.InvoiceHdrID,'') As InvoiceHdrID, VTax.TaxHeadID, Isnull(MainDescr,'') As TaxHeadName, "
            strQuery &= " Isnull(VTax.SeqNo,0) As SeqNo, Isnull(VTax.TaxFormulaType,0) As TaxFormulaType, "
            strQuery &= " Isnull(VTax.TaxFormulaValue,0) As TaxFormulaValue, Isnull(TaxCalculateValue,0) As TaxCalculateValue, VTax.recEnable, VTax.recDirty "
            strQuery &= " From CommisionNoteTaxCalculation VTax "
            strQuery &= " Left Join GenMst Gen on Gen.pGenRowID=VTax.TaxHeadID "
            strQuery &= " Where "
            strQuery &= " Gen.GenID='115' And VTax.recEnable=1 "
            strQuery &= " And Isnull(VTax.InvoiceHdrID,'') = '" & Trim(strOptionID) & "' "
            ' -----------------------------------------------------------------

            strQuery &= "       " & Chr(253) & "            " & _
                " Select ISNULL(chrVal1,'') As chrVal1, Isnull(NULL,convert(image,'0'))IMAGE_,'' imageName " & _
                " From GenMst where GenID ='155' and MainID ='GN10000001'  "

            strQuery &= "       " & Chr(253) & "            " & _
                "Select ISNULL(NetAmount,0) As NetAmount, ISNULL(TaxAmount,0) As TaxAmount, ISNULL(DNAmount,0) As DNAmount From DNHdr Where pRowID = '" & Trim(strOptionID) & "'  "

            '------------------------------------------------------------------
            ds = CommonFxn.GetData(strQuery)

            getDigitalSign_ = getDigitalSign()

            If Trim(getDigitalSign_) <> "" And ds.Tables(4).Rows.Count > 0 Then
                ds.Tables(4).Rows(0).Item("imageName") = Trim(getDigitalSign_)
                ds.Tables(4).Rows(0).Item("IMAGE_") = FrontObject.LoadImage(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "\DigitalSign\" & Trim(getDigitalSign_))
            End If

            'If Trim(ds.Tables(0).Rows(0).Item("companyName")) = "" AndAlso Trim(CommonFxn.Company.Company.Item("companyName")) <> "" Then
            '    ds.Tables(0).Rows(0).Item("companyName") = Trim(CommonFxn.Company.Company.Item("companyzip"))
            'End If
            'Dim count As Integer = 0
            'For count = 0 To ds.Tables(1).Rows.Count - 1
            '    ds.Tables(1).Rows(count)("ItemDescr") = FrontObject.removeZeros(ds.Tables(1).Rows(count)("ItemDescr"), 3)
            '    Try
            '        If ds.Tables(1).Rows(count)("pRowID").ToString() = ds.Tables(1).Rows(count + 1)("pRowID").ToString() Then
            '            ds.Tables(1).Rows(count + 1)("vDiscount") = 0
            '        End If
            '    Catch ex As Exception

            '    End Try
            'Next

            'For count = 0 To ds.Tables(1).Rows.Count - 1
            '    Try
            '        If ds.Tables(1).Rows(count)("vDiscount").ToString() > 0 Then
            '            ds.Tables(1).Rows(count)("vDiscount") = Math.Round((((Val(ds.Tables(1).Rows(count)("vDiscount")) * Val(ds.Tables(1).Rows(count)("CurrConv"))) * Val(ds.Tables(1).Rows(count)("InvCommission"))) / 100), 2).ToString()
            '        End If
            '    Catch ex As Exception

            '    End Try
            'Next

        End Sub

        Protected Sub Page_Unload(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Unload

        End Sub

        '#Region " Client Side Script "
        '        Protected Sub BuildClientSideScript()
        '            Dim sbScript As System.Text.StringBuilder
        '            sbScript = New System.Text.StringBuilder

        '            ' ---- Include Script Files --------------------------------------------
        '            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
        '            Page.ClientScript.RegisterClientScriptInclude("JavaScriptJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
        '            ' ----------------------------------------------------------------------

        '            ' ---- Initiate JS -----------------------------------------------------
        '            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
        '            sbScript.Append(" InitJS('EXCELREPORT', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
        '            ' ----------------------------------------------------------------------            

        '            sbScript.Append(" </script> " & vbNewLine)

        '            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        '        End Sub

        '#End Region

  
#Region " Excel Functions "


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
        Private Function GenerateOpenXML_Commission(ByVal strBuyerPONo As String) As String
            Dim strOldValue, strValue, strContent As String
            Dim putBorder As Boolean = False
            Dim intLoop As Integer
            strContent = "" : strOldValue = "" : strValue = ""
            intLoop = 0
            '' ------------------ CREATE AND ACTIVATE EXCEL FILE ------------------------------
            openXMLCommon = New OpenXMLCommon(CommonFxn)
            If Not openXMLCommon.CreateExcelFile(strFilePath & strFileName) Then Return ""
            openXMLCommon.ActivateExcelFile()
            xlsDoc = openXMLCommon.SpreadSheet
            If IsNothing(xlsDoc) Then Return ""
            '' --------------------------------------------------------------------------------
            '' ----------------- BUILD STYLES -------------------------------------------------
            rowIndex = 1 : colIndex = 1 : styleIndex = ExcelStyle.StyleIndex.BoldAllCenter
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.None, xls.BorderStyleValues.Thin, _
                                                                    xls.BorderStyleValues.Thin, xls.BorderStyleValues.None)
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 16, "Calibri", True)

            styleIndexI = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.None, xls.BorderStyleValues.Thin, _
                                                                   xls.BorderStyleValues.Thin, xls.BorderStyleValues.None)
            styleIndexII = openXMLCommon.GenerateFontStyleByStyleID(styleIndexI, 12, "Calibri", True)



            styleIndex_10N = ExcelStyle.StyleIndex.Wrap
            styleIndex_10N = openXMLCommon.GenerateFontStyleByStyleID(styleIndex_10N, 10, "Calibri", False)
            styleIndex_10N = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_10N, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                        xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)
            styleIndex_11N = ExcelStyle.StyleIndex.Wrap
            styleIndex_11N = openXMLCommon.GenerateFontStyleByStyleID(styleIndex_11N, 10, "Calibri", False)
            'styleIndex_11N_Red = openXMLCommon.GenerateFontStyleByStyleID(styleIndex_11N, 11, "Calibri", False, False, xls.UnderlineValues.None, "Red")

            styleIndex_11N_BR = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11N, xls.BorderStyleValues.None, xls.BorderStyleValues.Thin, _
                                                                        xls.BorderStyleValues.None, xls.BorderStyleValues.None)
            styleIndex_11B = ExcelStyle.StyleIndex.BoldWrap
            styleIndex_11B = openXMLCommon.GenerateFontStyleByStyleID(styleIndex_11B, 11, "Calibri", True)

            styleIndex_16B = openXMLCommon.GenerateFontStyleByStyleID(styleIndex_16B, 16, "Calibri", True)
            styleIndex_16C = openXMLCommon.GenerateFontStyleByStyleID(styleIndex_16C, 11, "Calibri", False)
            '' --------------------------------------------------------------------------------------------
            styleIndexNEW = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, "Calibri", False)
            styleIndexNEW = openXMLCommon.GenerateBorderStyleByStyleID(styleIndexNEW, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)



            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)
            ' ------ Format Report Header -----------------------------------------------------------------
            openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(2).Rows(0)("CompanyName")), colIndex, rowIndex, 24, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 15, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 15, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 15, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 15, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 15, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 15, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 15, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 15, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 15, , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 10, rowIndex)
            rowIndex += 1 : colIndex = 1

            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)
            openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(2).Rows(0)("Address")), colIndex, rowIndex, 18, , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 10, rowIndex)
            rowIndex += 1 : colIndex = 1

            openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(2).Rows(0)("City")) & " - " & Trim(ds.Tables(2).Rows(0)("Zip")), colIndex, rowIndex, 18, , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 15, , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 15, , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 10, rowIndex)
            rowIndex += 1 : colIndex = 1

            openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(2).Rows(0)("state")), colIndex, rowIndex, 18, , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 15, , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 15, , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndexNEW) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 10, rowIndex)
            rowIndex += 1 : colIndex = 1

            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, , xls.BorderStyleValues.Thin)
            openXMLCommon.CreateCell("Sheet1", "TAX INVOICE", colIndex, rowIndex, 24, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 15, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 15, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 10, rowIndex)
            rowIndex += 1 : colIndex = 1
            ' Bill No & Date
            styleIndex = ExcelStyle.StyleIndex.Bold
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex)
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 9, "Calibri", True)

            openXMLCommon.CreateCell("Sheet1", "BILL NO.:      " & Trim(ds.Tables(0).Rows(intLoop)("DNNO")), colIndex, rowIndex, 24, , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, , , xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , , , xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , , , xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 3, rowIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , , , xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , , , xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , , , xls.BorderStyleValues.Thin)) : colIndex += 1
            'Date
            openXMLCommon.CreateCell("Sheet1", "Date:", colIndex, rowIndex, 24, , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , , , xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", Format(ds.Tables(0).Rows(intLoop)("DNDt"), "dd-MM-yyyy"), colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , , , xls.BorderStyleValues.Thin)) : colIndex += 1
            'openXMLCommon.CreateCell("Sheet1", CommonFxn.DateCheck.DateToString(Now, 1, True, True), colIndex, rowIndex, 20, , styleIndex) : colIndex += 1
            'openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 19, , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , , , xls.BorderStyleValues.Thin))
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , , , xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , xls.BorderStyleValues.Thin, , xls.BorderStyleValues.Thin))
            rowIndex += 1 : colIndex = 1

            ' Blank Row
            openXMLCommon.CreateCell("Sheet1", "", 1, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin))
            openXMLCommon.CreateCell("Sheet1", "", 4, rowIndex, , , styleIndex_11N_BR)
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1 : colIndex = 1

            styleIndex = ExcelStyle.StyleIndex.Bold
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex)
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, "Calibri", True)

            ' Vendor and Service Tax No
            openXMLCommon.CreateCell("Sheet1", "Vendor:", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 4, rowIndex) : colIndex += 3

            openXMLCommon.CreateCell("Sheet1", "GSTIN:", colIndex, rowIndex, 24, , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 5, rowIndex, 6, rowIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(0).Rows(0).Item("Company_ST")), colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 7, rowIndex, 10, rowIndex)
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1 : colIndex = 1

            ' Vendor Name and PAN NO 
            openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(0).Rows(0)("Assoname")), colIndex, rowIndex, 20, , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_16C, xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 4, rowIndex) : colIndex += 3

            openXMLCommon.CreateCell("Sheet1", "PAN No:", colIndex, rowIndex, 24, , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 5, rowIndex, 6, rowIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(0).Rows(0).Item("Company_PAN")), colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 7, rowIndex, 10, rowIndex)
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1 : colIndex = 1

            ' Vendor Address and Due Date 
            openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(0).Rows(0)("Address")), colIndex, rowIndex, 20, , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_16C, xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 4, rowIndex) : colIndex += 3
            openXMLCommon.CreateCell("Sheet1", "Due Date:", colIndex, rowIndex, 24, , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 5, rowIndex, 6, rowIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(0).Rows(intLoop)("DNDueDt")), colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 7, rowIndex, 10, rowIndex)

            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1 : colIndex = 1

            ' Vendor Address and Buyer Name 
            openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(0).Rows(0)("City")) & " - " & Trim(ds.Tables(0).Rows(0)("Zip")), colIndex, rowIndex, 20, , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_16C, xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 4, rowIndex) : colIndex += 3

            openXMLCommon.CreateCell("Sheet1", "Buyer :", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 5, rowIndex, 6, rowIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(1).Rows(intLoop)("PartyName")), colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 7, rowIndex, 10, rowIndex)
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1 : colIndex = 1

            ' Vendor Country Name
            openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(0).Rows(0)("State")) & " (" & Trim(ds.Tables(0).Rows(0)("CountryName")) & ")", colIndex, rowIndex, 20, , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_16C, xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", 4, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , xls.BorderStyleValues.Thin))
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 4, rowIndex) : colIndex += 3
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1 : colIndex = 1

            ' Vendor GST No
            openXMLCommon.CreateCell("Sheet1", "GSTIN : " & Trim(ds.Tables(0).Rows(0)("AssoGSTIN")) & " ", colIndex, rowIndex, 20, , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_16C, xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", 4, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , xls.BorderStyleValues.Thin))
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 4, rowIndex) : colIndex += 3
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1 : colIndex = 1


            ' Blank Row
            openXMLCommon.CreateCell("Sheet1", "", 1, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, ))
            openXMLCommon.CreateCell("Sheet1", "", 4, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , xls.BorderStyleValues.Thin))
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1 : colIndex = 1

            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, "Arial", True)
            styleIndex = ExcelStyle.StyleIndex.BoldWrap
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                    xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)

            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, "Arial", True)
            styleIndex_11N_BR = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11N_BR, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                    xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)

            'Print Invoice Hdr
            openXMLCommon.CreateCell("Sheet1", "Particulars", colIndex, rowIndex, 14, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Quantity PCS.", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Rate", colIndex, rowIndex, 6, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Total", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Ex-rate", colIndex, rowIndex, 6, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Total Invoice Value in INR", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Less: Discount amount if any", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Toal FOB INR", colIndex, rowIndex, 14, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Comm%", colIndex, rowIndex, 6, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Amount INR.", colIndex, rowIndex, 12, , styleIndex) : colIndex += 1
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                    xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 30)
            rowIndex += 1 : colIndex = 1

            styleIndex_11N = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11N, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                        xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, "Arial", True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, , xls.BorderStyleValues.Thin)

            'Print PO SKU Details
            strOldValue = Trim(ds.Tables(1).Rows(0)("InvNO"))
            Dim dblQty = 0D, dblTotal = 0D, dblAmt = 0D, dblInvAmt = 0D
            Dim dblQtyTtl = 0D, dblInvTtl = 0D, dblAmtTtl = 0D
            While intLoop < ds.Tables(1).Rows.Count
                strOldValue = Trim(ds.Tables(1).Rows(intLoop)("InvNO"))
                If (strOldValue <> strValue) Then

                    'Print Invoice Total
                    If intLoop > 0 Then
                        openXMLCommon.CreateCell("Sheet1", "Total  ", colIndex, rowIndex, , , openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, , DocumentFormat.OpenXml.Spreadsheet.HorizontalAlignmentValues.Right)) : colIndex += 1
                        openXMLCommon.CreateCell("Sheet1", Format(dblQtyTtl, "##,##,###.00"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                        openXMLCommon.CreateCell("Sheet1", Format(ds.Tables(1).Rows(intLoop - 1)("InvAmount"), "##,##,###.00"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                        openXMLCommon.CreateCell("Sheet1", Format(ds.Tables(1).Rows(intLoop - 1)("CurrConv"), "##,##,###.00"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                        openXMLCommon.CreateCell("Sheet1", Format(ds.Tables(1).Rows(intLoop - 1)("vGoodsValueINR"), "##,##,###.00"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                        openXMLCommon.CreateCell("Sheet1", Format(ds.Tables(1).Rows(intLoop - 1)("TotalDiscountINR"), "##,##,###.00"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                        openXMLCommon.CreateCell("Sheet1", Format(ds.Tables(1).Rows(intLoop - 1)("vFOBValueINR"), "##,##,###.00"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                        openXMLCommon.CreateCell("Sheet1", Format(ds.Tables(1).Rows(intLoop - 1)("INVcommission"), "##,##,###.##"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                        openXMLCommon.CreateCell("Sheet1", Format(ds.Tables(1).Rows(intLoop - 1)("DNAmount"), "##,##,###.00"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                        dblQtyTtl = 0D : dblInvTtl = 0D : dblAmtTtl = 0D
                        rowIndex += 1 : colIndex = 1
                    End If

                    ' Print Invoice Heading
                    openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(1).Rows(intLoop)("InvNO")), colIndex, rowIndex, , "General", styleIndex) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                    openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 10, rowIndex, styleIndex)
                    rowIndex += 1 : colIndex = 1

                    strValue = Trim(ds.Tables(1).Rows(intLoop)("InvNO"))
                    dblTotal += ds.Tables(1).Rows(intLoop)("DNAmount")
                    dblInvAmt += ds.Tables(1).Rows(intLoop)("InvAmount")
                End If

                ' -- Compute Total -------------------------------------
                dblQtyTtl += Val(ds.Tables(1).Rows(intLoop)("ShippedQty"))
                dblQty += Val(ds.Tables(1).Rows(intLoop)("ShippedQty"))

                'dblInvTtl += Val(ds.Tables(1).Rows(intLoop)("ShippedQty")) * Val(ds.Tables(1).Rows(intLoop)("Price")) 'Val(ds.Tables(1).Rows(intLoop)("InvAmount"))
                'dblInvTtl = Val(ds.Tables(1).Rows(intLoop)("DNDtl"))
                'dblTotal += Val(ds.Tables(1).Rows(intLoop)("ShippedQty")) * Val(ds.Tables(1).Rows(intLoop)("Price")) 'Val(ds.Tables(1).Rows(intLoop)("InvAmount"))

                dblAmtTtl += Val(ds.Tables(1).Rows(intLoop)("TotalAmount"))
                dblAmt += Val(ds.Tables(1).Rows(intLoop)("TotalAmount"))
                ' ------------------------------------------------------

                openXMLCommon.CreateCell("Sheet1", Trim(ds.Tables(1).Rows(intLoop)("PoitemHdrID")), colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", Format(ds.Tables(1).Rows(intLoop)("ShippedQty"), "##,##,###.00"), colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", Format(ds.Tables(1).Rows(intLoop)("Price"), "##,##,###.00"), colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", Format(Val(ds.Tables(1).Rows(intLoop)("ShippedQty")) * Val(ds.Tables(1).Rows(intLoop)("Price")), "##,##,###.00"), colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1

                rowIndex += 1 : colIndex = 1
                intLoop += 1
            End While

            'Print Invoice Total
            'If intLoop > 1 Then
            openXMLCommon.CreateCell("Sheet1", "Total  ", colIndex, rowIndex, , , openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, , DocumentFormat.OpenXml.Spreadsheet.HorizontalAlignmentValues.Right)) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", Format(dblQtyTtl, "##,##,###.00"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", Format(ds.Tables(1).Rows(intLoop - 1)("InvAmount"), "##,##,###.00"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", Format(ds.Tables(1).Rows(intLoop - 1)("CurrConv"), "##,##,###.00"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", Format(ds.Tables(1).Rows(intLoop - 1)("vGoodsValueINR"), "##,##,###.00"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", Format(ds.Tables(1).Rows(intLoop - 1)("TotalDiscountINR"), "##,##,###.00"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", Format(ds.Tables(1).Rows(intLoop - 1)("vFOBValueINR"), "##,##,###.00"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", Format(ds.Tables(1).Rows(intLoop - 1)("INVcommission"), "##,##,###.##"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", Format(ds.Tables(1).Rows(intLoop - 1)("DNAmount"), "##,##,###.00"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            dblQtyTtl = 0D : dblInvTtl = 0D
            rowIndex += 1 : colIndex = 1
            'End If

            'Grand Total
            openXMLCommon.CreateCell("Sheet1", "Grand Total  ", colIndex, rowIndex, , , openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, , HorizontalAlign.Right)) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", Format(dblQty, "##,##,###.##"), colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , xls.BorderStyleValues.Thin, , xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , xls.BorderStyleValues.Thin, , xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", Format(dblInvAmt, "##,##,###.##"), colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , xls.BorderStyleValues.Thin, , xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , xls.BorderStyleValues.Thin, , xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , xls.BorderStyleValues.Thin, , xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , xls.BorderStyleValues.Thin, , xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , xls.BorderStyleValues.Thin, , xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , xls.BorderStyleValues.Thin, , xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", Format(dblTotal, "##,##,###.##"), colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , xls.BorderStyleValues.Thin, , xls.BorderStyleValues.Thin)) : colIndex += 1
            rowIndex += 1 : colIndex = 1

            styleIndex = ExcelStyle.StyleIndex.Bold
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin, , , xls.BorderStyleValues.Thin)
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, "Calibri", True)

            ' Service Tax
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 4, rowIndex) : colIndex += 3
            openXMLCommon.CreateCell("Sheet1", " Invoice Discount ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 5, rowIndex, 9, rowIndex)
            openXMLCommon.CreateCell("Sheet1", "0.00", colIndex, rowIndex, , , styleIndex_11N)

            rowIndex += 1 : colIndex = 1

            openXMLCommon.CreateCell("Sheet1", "  HSN Code : " & Trim(ds.Tables(0).Rows(0)("CompnayHSNCode")) & " ", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 4, rowIndex) : colIndex += 3
            openXMLCommon.CreateCell("Sheet1", " Net Amount ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 5, rowIndex, 9, rowIndex)
            openXMLCommon.CreateCell("Sheet1", Format(dblTotal, "##,##,###.##"), colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1


            ' ------ Populate Tax Details -------------------------------------
            For i = 0 To ds.Tables(3).Rows.Count - 1
                rowIndex += 1 : colIndex = 1
                openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin)) : colIndex += 1
                openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 4, rowIndex) : colIndex += 3
                openXMLCommon.CreateCell("Sheet1", ds.Tables(3).Rows(i)("TaxHeadName") & " " & IIf(Val(ds.Tables(3).Rows(i)("TaxFormulaType")) = 0, "@ " & Val(ds.Tables(3).Rows(i)("TaxFormulaValue")) & "%", ""), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateMergedCells("Sheet1", 5, rowIndex, 9, rowIndex)
                openXMLCommon.CreateCell("Sheet1", Format(ds.Tables(3).Rows(i)("TaxCalculateValue"), "##,##,###.##"), colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
                dblTotal += Val(ds.Tables(3).Rows(i)("TaxCalculateValue"))
            Next
            ' -----------------------------------------------------------------
            rowIndex += 1 : colIndex = 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 4, rowIndex) : colIndex += 3
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 5, rowIndex, 9, rowIndex)
            openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , styleIndex_11N_BR)
            rowIndex += 1 : colIndex = 1

            openXMLCommon.CreateCell("Sheet1", " Amount In Words: ", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11N, xls.BorderStyleValues.Thin, , xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", FrontObject.AmountToWords(Format(dblTotal, "##,##,###").ToString()), colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11N, , , xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11N, , , xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 2, rowIndex, 4, rowIndex)
            openXMLCommon.CreateCell("Sheet1", " Net Amount payable Rs. ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 5, rowIndex, 9, rowIndex)
            openXMLCommon.CreateCell("Sheet1", Format(dblTotal, "##,##,###.##"), colIndex, rowIndex, , , styleIndex_11N) : colIndex += 1

            rowIndex += 1 : colIndex = 1


            ' -- Term and Conditions --------------------------------------------
            Dim sArr = Trim(ds.Tables(4).Rows(0)("chrVal1")).Split(vbNewLine)
            For i = 0 To sArr.Length - 1
                openXMLCommon.CreateCell("Sheet1", Trim(sArr(i)), 1, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11N, xls.BorderStyleValues.Thin, , , ))
                openXMLCommon.CreateCell("Sheet1", "", 10, rowIndex, , , openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11N, , xls.BorderStyleValues.Thin, , ))
                openXMLCommon.SetRowHeight("Sheet1", rowIndex, 15)
                openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 10, rowIndex)
                rowIndex += 1
            Next
            ' -------------------------------------------------------------------


            'For Signature
            styleIndex_11B = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex_11B, xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin, _
                                                                               xls.BorderStyleValues.Thin, xls.BorderStyleValues.Thin)
            openXMLCommon.CreateCell("Sheet1", " ", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 4, rowIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            If (System.IO.File.Exists(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "DigitalSign\" & Trim(getDigitalSign_))) Then
                openXMLCommon.InsertImage(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "DigitalSign\" & Trim(getDigitalSign_), "Sheet1", colIndex, rowIndex, 180, 150, 0, 10, " ", False, True)
            End If
            openXMLCommon.CreateMergedCells("Sheet1", 5, rowIndex, 10, rowIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex_11B) : colIndex += 1
            rowIndex += 1 : colIndex = 1
            rowIndex += 1 : colIndex = 1
            rowIndex += 1 : colIndex = 1
            openXMLCommon.CloseExcelFile("Sheet1")
            Return strFileName

        End Function

#End Region
        Public Function getDigitalSign() As String
            Dim strQuery As String
            Dim ds As DataSet
            Dim comp_name As String = ""
            ds = Nothing
            strQuery = ""
            strQuery = ""

            strQuery = " Select case ISNULL(ur.AddonInfo,'') when '' then left(substring(sys.AddonInfo,9,len(sys.Addoninfo)),charindex('|',substring(sys.AddonInfo,9,len(sys.Addoninfo)))-1) " & _
              " else left(substring(ur.AddonInfo,9,len(ur.Addoninfo)),charindex('|',substring(ur.AddonInfo,9,len(ur.Addoninfo)))-1) end As ImageName " & _
              " From sysData22 sys " & _
              " Left Join userdata22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID And ur.SubID = sys.SubID " & _
              " where sys.genid='80' and sys.subid='01' "
            ds = CommonFxn.GetData(strQuery)
            If ds.Tables(0).Rows.Count <= 0 Then Return False
            If ds.Tables(0).Rows.Count > 0 Then
                If Not IsDBNull(ds.Tables(0).Rows(0)("ImageName")) Then
                    comp_name = ds.Tables(0).Rows(0)("ImageName")
                End If
                Dim str As String = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput)
                If (System.IO.File.Exists(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "\DigitalSign\" & Trim(comp_name))) Then
                    getDigitalSign_ = ds.Tables(0).Rows(0)("ImageName").ToString()
                Else
                    getDigitalSign_ = ""
                End If
            End If
            Return getDigitalSign_
        End Function
    End Class
End Namespace
