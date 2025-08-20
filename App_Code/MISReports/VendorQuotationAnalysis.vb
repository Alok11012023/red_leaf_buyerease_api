Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class VendorQuotationAnalysis
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtActivityHdr As DataTable
    Private openXMLCommon As OpenXMLCommon
    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2), strRowDataString As String
    Private strJoinON, strAddOnWhere As String
    Private dtDate1, dtDate2 As Date
    Private NoOfVendors As Int32
    Private colIndex, rowIndex, styleIndex As Integer

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep
        NoOfVendors = 7
        ' ---- Selection Criteria ------------------------------------
        arrParamString = MISReportFx.SelectionCriteria.Split("|")
        If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
        arrParamText = MISReportFx.SelectionCriteriaText.Split("|")
        If arrParamText.Length < 40 Then ReDim Preserve arrParamText(39)
        Dim intLoop As Integer
        For intLoop = 81 To 119
            If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
            End If
        Next
        ' ------------------------------------------------------------

        ' ---- More Criteria -----------------------------------------
        arrMoreParamInfo = MISReportFx.MoreCriteria.Split("|")
        If arrMoreParamInfo.Length < 10 Then ReDim Preserve arrMoreParamInfo(9)
        ' ------------------------------------------------------------

        ' =================== Load Variables ======================================================================
        dtDate1 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        dtDate2 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat)
        ' ------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------------
        strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------------
        dtActivityHdr = MISReportFx.FrontObject.GetUserColumn("MIS016", , MISReportFx.URepID, MISReportFx.OptionID)
        ' =========================================================================================================
    End Sub

    Public Sub GenerateMISReport()
        Dim strQry, strValue As String

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateSMSDetailQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)
        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        If dtTemp.Rows.Count < 1 Then
            MISReportFx.Status = MISReports.enumStatus.NoData
            Exit Sub
        End If
        ' ---------------------------------------------------------------
        ' ================================================================================================

        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtTemp)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------

        ' -- Generate Report --------------------------------------------
        Try
            If MISReportFx.OpenMode = 8 Then
                GenerateSMSDetailReportExcel()
            Else
                GenerateSMSDetailReport(MISReportFx.OpenMode)
            End If
        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = "" ' BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Format Report - SMS Detail - HTML, CSV, WORD "
    Private Sub GenerateSMSDetailReport(ByVal intMode As Integer)
        Dim iCol, iLoop As Integer
        Dim strAnchor, strValue, strValue1, strValue2, sClass, strSRIDs As String
        Dim drTemp As DataRow
        Dim dblTargetCost As Double
        '----------------------------------------------------------
        strAnchor = ""
        FormatReportColumn(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='" & 24 + (NoOfVendors * 2) & "' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        '' -------------------------------------------------------------------------

        iCol = 0 : iLoop = 0
        While (iLoop < dtTemp.Rows.Count)
            drTemp = dtTemp.Rows(iLoop)

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            '------- Main Information ------------------------------------------------
            strValue = Trim(drTemp.Item("ProductManager"))
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' align='left' valign='top' class='BorderTop BorderTop BorderleftSilver BorderRight questions'>" & IIf(Trim(strValue) <> "", strValue, "&nbsp;") & "</td>")

            strValue = Trim(drTemp.Item("Buyer"))
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' align='left' valign='top' class='BorderTop BorderRight questions'>" & IIf(Trim(strValue) <> "", strValue, "&nbsp;") & "</td>")

            strValue = MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(iLoop).Item("RqstDt"), 1, True)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='1%' align='left' valign='top' class='BorderTop BorderRight questions'>" & IIf(Trim(strValue) <> "", strValue, "&nbsp;") & "</td>")

            strValue = Trim(drTemp.Item("ProductCatg"))
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' align='left' valign='top' class='BorderTop BorderRight questions'>" & IIf(Trim(strValue) <> "", strValue, "&nbsp;") & "</td>")

            strValue = Trim(drTemp.Item("SeasonDescr"))
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' align='left' valign='top' class='BorderTop BorderRight questions'>" & IIf(Trim(strValue) <> "", strValue, "&nbsp;") & "</td>")

            strValue = Trim(drTemp.Item("ThemeDescr"))
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' align='left' valign='top' class='BorderTop BorderRight questions'>" & IIf(Trim(strValue) <> "", strValue, "&nbsp;") & "</td>")

            strValue = Trim(dtTemp.Rows(iLoop).Item("CustRefNo"))
            If Trim(strValue) = "" Then strValue = Trim(dtTemp.Rows(iLoop).Item("IntroCode"))
            If Trim(strValue) = "" Then
                If MISReportFx.CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strValue = Trim(dtTemp.Rows(iLoop).Item("ItemNo"))
                Else
                    strValue = MISReportFx.FrontObject.removeZeros(Trim(dtTemp.Rows(iLoop).Item("ItemNo")), 2)
                End If
            End If
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' align='left' valign='top' class='BorderTop BorderRight questions'>" & IIf(Trim(strValue) <> "", strValue, "&nbsp;") & "</td>")

            strValue = ""
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' align='left' nowrap class='BorderTop BorderRight questions'>")
            If Trim(dtTemp.Rows(iLoop).Item("ImageName")) <> "" Then
                strValue = MISReportFx.CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                          & "SRImage\" & Trim(dtTemp.Rows(iLoop).Item("ImageName"))
                strValue = MISReportFx.CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                   "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                   "&Width=120&Height=120"
                MISReportFx.PutValue(MISReportFx.OpenMode, "<IMG alt='Item Image' src='" & strValue & "'>")
            Else : MISReportFx.PutValue(MISReportFx.OpenMode, "&nbsp;")
            End If
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

            strValue = Trim(drTemp.Item("ItemDescr"))
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' align='left' class='BorderTop BorderRight questions'>" & IIf(Trim(strValue) <> "", strValue, "&nbsp;") & "</td>")

            strValue = Trim(dtTemp.Rows(iLoop).Item("SizeGroupDescr"))
            If Trim(dtTemp.Rows(iLoop).Item("Size_")) <> "" Then strValue &= IIf(Trim(strValue) = "", "", "<br />") & Trim(dtTemp.Rows(iLoop).Item("Size_"))
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' align='left' nowrap class='BorderTop BorderRight questions'>" & IIf(Trim(strValue) <> "", strValue, "&nbsp;") & "</td>")

            strValue = Trim(drTemp.Item("SRRemarks"))
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' align='left' class='BorderTop BorderRightSilver questions'>" & IIf(Trim(strValue) <> "", strValue, "&nbsp;") & "</td>")
            '-------------------------------------------------------------------------

            '-------- QUOTATION-------------------------------------------------------
            iCol = 0 : strSRIDs = "" : strValue2 = "" : dblTargetCost = 0
            Do While iLoop < dtTemp.Rows.Count
                sClass = "" : strValue = "" : strValue1 = ""

                strSRIDs &= IIf(Trim(strSRIDs) = "", "", ",") & "'" & Trim(dtTemp.Rows(iLoop).Item("pRowID")) & "'"

                If Trim(dtTemp.Rows(iLoop).Item("CustomerID")) <> Trim(drTemp.Item("CustomerID")) Or Trim(dtTemp.Rows(iLoop).Item("ItemID")) <> Trim(drTemp.Item("ItemID")) Then Exit Do

                If Val(dtTemp.Rows(iLoop).Item("CustomerID")) > 0 Then sClass = " Bold"

                strValue = Trim(dtTemp.Rows(iLoop).Item("Vendor"))
                ' ---- Initialize Values for Drill ----------------------------------------
                If Trim(strValue) <> "" Then
                    strValue = "<a class='questions' href='javascript:CallForm(" & Chr(34) & "SRE" & Chr(34) & ", " _
                        & Chr(34) & "" & Trim(dtTemp.Rows(iLoop).Item("pRowID")) & "" & Chr(34) & ", " _
                        & Chr(34) & "301006000" & Chr(34) & ", " _
                        & Chr(34) & "" & Chr(34) & ", " _
                        & Chr(34) & "" & Chr(34) & ", " _
                        & Chr(34) & "" & Chr(34) & ", " _
                        & Chr(34) & "" & Chr(34) & ", " _
                        & Chr(34) & "" & Chr(34) & " )'> " & strValue & "</a>"
                End If

                ' -------------------------------------------------------------------------
                If Val(dtTemp.Rows(iLoop).Item("Quoted_Price")) > 0 Then
                    strValue1 = Trim(dtTemp.Rows(iLoop).Item("Currency"))
                    strValue1 &= IIf(Trim(strValue1) = "", "", " ") & Format(Val(dtTemp.Rows(iLoop).Item("Quoted_Price")), "##,##0.00##")
                End If

                If Trim(strValue2) <> "" And Val(dtTemp.Rows(iLoop).Item("TargetCost")) > dblTargetCost Then
                    dblTargetCost = Val(dtTemp.Rows(iLoop).Item("TargetCost"))
                    strValue2 = Trim(dtTemp.Rows(iLoop).Item("Currency"))
                    strValue2 &= IIf(Trim(strValue2) = "", "", " ") & Format(dblTargetCost, "##,##0.00##")
                End If


                If iCol < NoOfVendors Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' align='left' class='BorderTop BorderRight questions" & sClass & "'>" & IIf(Trim(strValue) <> "", strValue, "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='1%' align='right' class='BorderTop BorderRight questions" & sClass & "'>" & IIf(Trim(strValue1) <> "", strValue1, "&nbsp;") & "</td>")
                    iCol += 1
                End If

                iLoop += 1
            Loop
            Do While (iCol < NoOfVendors)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' align='left' class='BorderTop BorderRight questions'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='1%' align='right' class='BorderTop BorderRight questions'>&nbsp;</td>")
                iCol += 1
            Loop
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='1%' align='right' class='BorderTop BorderRightSilver questions'>" & IIf(Trim(strValue2) <> "", strValue2, "&nbsp;") & "</td>")
            '-------------------------------------------------------------------------

            '------- Order------------------------------------------------------------
            strValue = IIf(Val(drTemp.Item("ExpOrderQty")) > 0, Format(Val(drTemp.Item("ExpOrderQty")), "##,##0"), "")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='1%' align='right' nowrap class='BorderTop BorderRight questions'>" & IIf(Trim(strValue) <> "", strValue, "&nbsp;") & "</td>")

            strValue = MISReportFx.CommonFxn.DateCheck.DateToString(drTemp.Item("ExpOrderDt"), 1, True)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='1%' align='left' nowrap class='BorderTop BorderRight questions'>" & IIf(Trim(strValue) <> "", strValue, "&nbsp;") & "</td>")

            strValue = MISReportFx.CommonFxn.DateCheck.DateToString(drTemp.Item("ExpOrderShipDt"), 1, True)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='1%' align='left' nowrap class='BorderTop BorderRightSilver questions'>" & IIf(Trim(strValue) <> "", strValue, "&nbsp;") & "</td>")
            '-------------------------------------------------------------------------

            ''-------- APPROVAL PROCESSING---------------------------------------------
            PrintActivityColumns(strSRIDs, intMode)
            ''-------------------------------------------------------------------------
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        End While
        strValue = ""
        If Trim(MISReportFx.URepID) = "" Then strValue = "<a class='questions' href='javascript:FieldPicker(" & Chr(34) & MISReportFx.OptionID & Chr(34) & "," & Chr(34) & "MIS016" & Chr(34) & ")'>Select Activities</a>"
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td align='middle' colspan='" & (15 + (NoOfVendors * 2) + dtActivityHdr.Rows.Count) & "' class='BorderTopSilver'>&nbsp;" & strValue & "</td></tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table><br /><br /><br />")
    End Sub
    Public Sub PrintActivityColumns(ByVal sSRIDs As String, ByVal intMode As Integer)
        If dtActivityHdr.Rows.Count < 1 Then Exit Sub

        Dim strSql, strValue, strActivityID, arr() As String
        Dim dr0() As DataRow
        Dim jCol As Integer

        strSql = " SELECT SmplTnA.ActivityID, MIN(SmplTnA.EstimatedDt) As TGT, MIN(SmplTnA.StartEstimatedDt) As StartTGT, " & _
            "       MAX(SmplTnA.ActualDt) As Act, MAX(SmplTnA.StartActualDt) As StartAct " & _
            " From SmplTnA " & _
            " Where SmplTnA.SRID IN (" & Trim(sSRIDs) & ") " & _
            " Group By SmplTnA.ActivityID "

        ds = MISReportFx.CommonFxn.GetData(strSql)

        For jCol = 0 To dtActivityHdr.Rows.Count - 1
            strValue = ""
            arr = Trim(dtActivityHdr.Rows(jCol).Item("FieldName")).Split("_")
            strActivityID = "" : If arr.Length > 1 Then strActivityID = arr(1)

            If Trim(strActivityID) <> "" Then
                dr0 = ds.Tables(0).Select("ActivityID = '" & strActivityID & "'")
                If dr0.Length > 0 Then
                    Try
                        strValue = MISReportFx.CommonFxn.DateCheck.DateToString(dr0(0).Item(arr(0)), 1, True)
                    Catch ex As Exception
                    End Try
                End If
            End If
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='1%' align='left' valign='top' class='BorderTop " & IIf(jCol < dtActivityHdr.Rows.Count - 1, "BorderRight", "BorderRightSilver") & " questions'>" & IIf(Trim(strValue) <> "", strValue, "&nbsp;") & "</td>")
        Next

    End Sub
    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim i As Integer
        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='0' border='0' width='100%'>")
        ' Row 1
        MISReportFx.PutValue(intMode, "<tr sytle = 'height:24px'>")
        MISReportFx.PutValue(intMode, "<td width='30%' colspan='11' align = 'center' valign = 'middle' class='silver BorderLeftSilver BorderTopSilver BorderRightSilver questions Bold'>Main Information</td>")
        MISReportFx.PutValue(intMode, "<td width='34%' colspan='" & ((NoOfVendors * 2) + 1) & "' align = 'center' valign = 'middle' class='silver BorderTopSilver BorderRightSilver questions Bold'>Quotation</td>")
        MISReportFx.PutValue(intMode, "<td width='21%' colspan='3' align = 'center' valign = 'middle' class='silver BorderTopSilver BorderRightSilver questions Bold'>Order</td>")
        If dtActivityHdr.Rows.Count > 0 Then MISReportFx.PutValue(intMode, "<td width='15%' colspan='" & (dtActivityHdr.Rows.Count) & "' align = 'center' valign = 'middle' class='silver BorderTopSilver BorderRightSilver questions Bold'>Approval Processing</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        ' Row 2
        MISReportFx.PutValue(intMode, "<tr>")
        '------- Main Information ---------------------------------------------------------------------------------
        MISReportFx.PutValue(intMode, "<td width='1%' align = 'center' valign = 'middle' class='silver BorderLeftSilver BorderTopWhite BorderRightWhite Bold XXSmall'>Product<br/>Manager</td>")
        MISReportFx.PutValue(intMode, "<td width='1%' align = 'center' valign = 'middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Buyer</td>")
        MISReportFx.PutValue(intMode, "<td width='1%' align = 'center' valign = 'middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Date of<br/>Receipt</td>")

        MISReportFx.PutValue(intMode, "<td width='1%' align = 'center' valign = 'middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Product<br />Category</td>")
        MISReportFx.PutValue(intMode, "<td width='1%' align = 'center' valign = 'middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Season</td>")
        MISReportFx.PutValue(intMode, "<td width='1%' align = 'center' valign = 'middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Theme</td>")
        MISReportFx.PutValue(intMode, "<td width='1%' align = 'center' valign = 'middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Ref</td>")

        MISReportFx.PutValue(intMode, "<td width='1%' align = 'center' valign = 'middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Image</td>")
        MISReportFx.PutValue(intMode, "<td width='1%' align = 'center' valign = 'middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Description</td>")
        MISReportFx.PutValue(intMode, "<td width='1%' align = 'center' valign = 'middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Size range/<br/>Sample Size</td>")
        MISReportFx.PutValue(intMode, "<td width='1%' align = 'center' valign = 'middle' class='silver BorderTopWhite BorderRightSilver Bold XXSmall'>Composition</td>")
        '------------------------------------------------------------------------------------------------------------

        '------- Quotation ------------------------------------------------------------------------------------------
        For i = 0 To NoOfVendors - 1
            MISReportFx.PutValue(intMode, "<td width='2%' align = 'center' valign = 'middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Supplier " & (i + 1) & "</td>")
            MISReportFx.PutValue(intMode, "<td width='2%' align = 'center' valign = 'middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Price</td>")
        Next
        MISReportFx.PutValue(intMode, "<td width='2%' align = 'center' valign = 'middle' class='silver BorderTopWhite BorderRightSilver Bold XXSmall'>Target PX</td>")
        '------------------------------------------------------------------------------------------------------------        

        '-------- Order ---------------------------------------------------------------------------------------------
        MISReportFx.PutValue(intMode, "<td width='1%' align = 'center' valign = 'middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Quantity</td>")
        MISReportFx.PutValue(intMode, "<td width='1%' align = 'center' valign = 'middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Order<br/>Date</td>")
        MISReportFx.PutValue(intMode, "<td width='1%' align = 'center' valign = 'middle' class='silver BorderTopWhite BorderRightSilver Bold XXSmall'>Shipment<br/>(ETD)</td>")
        '------------------------------------------------------------------------------------------------------------

        '-- Asctivities ---------------------------------------------------------------------------------------------
        For i = 0 To dtActivityHdr.Rows.Count - 1
            MISReportFx.PutValue(intMode, "<td width='1%' align = 'center' valign = 'middle' class='silver BorderTopWhite " & IIf(i < dtActivityHdr.Rows.Count - 1, "BorderRightWhite", "BorderRightSilver") & " Bold XXSmall'>" & Trim(dtActivityHdr.Rows(i).Item("ColumnName")) & "</td>")
        Next
        '------------------------------------------------------------------------------------------------------------
        MISReportFx.PutValue(intMode, "</tr>")

    End Sub
    Private Function GetAnchorString016(ByVal ReplaceStringValue As String) As String
        Dim strAnchorString As String
        strAnchorString = ""
        Return strAnchorString
    End Function
#End Region

#Region " Format Report - SMS Detail - EXCEL ONLY "
    Private Sub GenerateSMSDetailReportExcel()

        '' ------------------ CREATE AND ACTIVATE EXCEL FILE ------------------------------
        openXMLCommon = New OpenXMLCommon(MISReportFx.CommonFxn)
        If Not openXMLCommon.CreateExcelFile(MISReportFx.ReportFilePath & MISReportFx.ReportFileName) Then Exit Sub
        openXMLCommon.ActivateExcelFile()
        '' --------------------------------------------------------------------------------

        Dim iCol, iLoop As Integer
        Dim strAnchor, strValue, strValue1, strValue2, sClass, strSRIDs As String
        Dim drTemp As DataRow
        Dim dblTargetCost As Double
        '----------------------------------------------------------
        strAnchor = ""
        FormatReportColumnExcel()

        rowIndex += 1 : colIndex = 1 : styleIndex = ExcelStyle.StyleIndex.Wrap

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            openXMLCommon.CreateCell("Sheet1", "No Records Found", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, 24 + (NoOfVendors * 2) - 1, rowIndex)
            openXMLCommon.CloseExcelFile("Sheet1")
            Exit Sub
        End If
        '' -------------------------------------------------------------------------

        iCol = 0 : iLoop = 0
        While (iLoop < dtTemp.Rows.Count) : styleIndex = ExcelStyle.StyleIndex.Wrap : colIndex = 1
            drTemp = dtTemp.Rows(iLoop)

            '------- Main Information ------------------------------------------------
            strValue = Trim(drTemp.Item("ProductManager"))
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, 10, , styleIndex) : colIndex += 1

            strValue = Trim(drTemp.Item("Buyer"))
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, 10, , styleIndex) : colIndex += 1

            styleIndex = ExcelStyle.StyleIndex.Date
            strValue = Convert.ToDateTime(MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(iLoop).Item("RqstDt"), 1, True)).ToOADate.ToString()
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, 10, "D", styleIndex) : colIndex += 1

            styleIndex = ExcelStyle.StyleIndex.Wrap
            strValue = Trim(drTemp.Item("ProductCatg"))
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, 10, , styleIndex) : colIndex += 1

            strValue = Trim(drTemp.Item("SeasonDescr"))
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, 10, , styleIndex) : colIndex += 1

            strValue = Trim(drTemp.Item("ThemeDescr"))
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, 10, , styleIndex) : colIndex += 1

            strValue = Trim(dtTemp.Rows(iLoop).Item("CustRefNo"))
            If Trim(strValue) = "" Then strValue = Trim(dtTemp.Rows(iLoop).Item("IntroCode"))
            ' If Trim(strValue) = "" Then strValue = MISReportFx.FrontObject.removeZeros(Trim(dtTemp.Rows(iLoop).Item("ItemNo")), 2)
            If Trim(strValue) = "" Then
                If MISReportFx.CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strValue = Trim(dtTemp.Rows(iLoop).Item("ItemNo"))
                Else
                    strValue = MISReportFx.FrontObject.removeZeros(Trim(dtTemp.Rows(iLoop).Item("ItemNo")), 2)
                End If
            End If
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, 10, , styleIndex) : colIndex += 1

            strValue = ""
            If Trim(dtTemp.Rows(iLoop).Item("ImageName")) <> "" Then
                strValue = MISReportFx.CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                          & "SRImage\" & Trim(dtTemp.Rows(iLoop).Item("ImageName"))
                openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , "I", , , , True)
            Else : openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 10, , styleIndex)
            End If : colIndex += 1

            strValue = Trim(drTemp.Item("ItemDescr"))
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, 10, , styleIndex) : colIndex += 1

            strValue = Trim(dtTemp.Rows(iLoop).Item("SizeGroupDescr"))
            If Trim(dtTemp.Rows(iLoop).Item("Size_")) <> "" Then strValue &= IIf(Trim(strValue) = "", "", "<br />") & Trim(dtTemp.Rows(iLoop).Item("Size_"))
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, 10, , styleIndex) : colIndex += 1

            strValue = Trim(drTemp.Item("SRRemarks"))
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
            '-------------------------------------------------------------------------

            '-------- QUOTATION-------------------------------------------------------
            iCol = 0 : strSRIDs = "" : strValue2 = "" : dblTargetCost = 0
            Do While iLoop < dtTemp.Rows.Count : styleIndex = ExcelStyle.StyleIndex.Wrap
                strValue = "" : strValue1 = ""

                strSRIDs &= IIf(Trim(strSRIDs) = "", "", ",") & "'" & Trim(dtTemp.Rows(iLoop).Item("pRowID")) & "'"

                If Trim(dtTemp.Rows(iLoop).Item("CustomerID")) <> Trim(drTemp.Item("CustomerID")) Or Trim(dtTemp.Rows(iLoop).Item("ItemID")) <> Trim(drTemp.Item("ItemID")) Then Exit Do

                If Val(dtTemp.Rows(iLoop).Item("CustomerID")) > 0 Then styleIndex = ExcelStyle.StyleIndex.BoldWrap

                strValue = Trim(dtTemp.Rows(iLoop).Item("Vendor"))

                If Val(dtTemp.Rows(iLoop).Item("Quoted_Price")) > 0 Then
                    strValue1 = Trim(dtTemp.Rows(iLoop).Item("Currency"))
                    strValue1 &= IIf(Trim(strValue1) = "", "", " ") & Format(Val(dtTemp.Rows(iLoop).Item("Quoted_Price")), "##,##0.00##")
                End If

                If Trim(strValue2) <> "" And Val(dtTemp.Rows(iLoop).Item("TargetCost")) > dblTargetCost Then
                    dblTargetCost = Val(dtTemp.Rows(iLoop).Item("TargetCost"))
                    strValue2 = Trim(dtTemp.Rows(iLoop).Item("Currency"))
                    strValue2 &= IIf(Trim(strValue2) = "", "", " ") & Format(dblTargetCost, "##,##0.00##")
                End If


                If iCol < NoOfVendors Then
                    openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
                    openXMLCommon.CreateCell("Sheet1", strValue1, colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
                    iCol += 1
                End If

                iLoop += 1
            Loop
            Do While (iCol < NoOfVendors)
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
                iCol += 1
            Loop
            openXMLCommon.CreateCell("Sheet1", strValue2, colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
            '-------------------------------------------------------------------------

            '------- Order------------------------------------------------------------
            strValue = Val(drTemp.Item("ExpOrderQty"))
            styleIndex = ExcelStyle.StyleIndex.Numeric0
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, 10, "N", styleIndex) : colIndex += 1


            styleIndex = ExcelStyle.StyleIndex.Date
            strValue = MISReportFx.CommonFxn.DateCheck.DateToString(drTemp.Item("ExpOrderDt"), 1, True)
            If Trim(strValue) <> "" Then strValue = Convert.ToDateTime(strValue).ToOADate.ToString()
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, 10, "D", styleIndex) : colIndex += 1

            styleIndex = ExcelStyle.StyleIndex.Date
            strValue = MISReportFx.CommonFxn.DateCheck.DateToString(drTemp.Item("ExpOrderShipDt"), 1, True)
            If Trim(strValue) <> "" Then strValue = Convert.ToDateTime(strValue).ToOADate.ToString()
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, 10, "D", styleIndex) : colIndex += 1
            '-------------------------------------------------------------------------

            ''-------- APPROVAL PROCESSING---------------------------------------------
            PrintActivityColumnsExcel(strSRIDs)
            ''-------------------------------------------------------------------------
            rowIndex += 1
        End While
        openXMLCommon.CloseExcelFile("Sheet1")
    End Sub
    Public Sub FormatReportColumnExcel()
        Dim i As Integer

        rowIndex = 1 : colIndex = 1 : styleIndex = ExcelStyle.StyleIndex.BoldAllCenter

        ' Row 1
        openXMLCommon.CreateCell("Sheet1", "Main Information", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 10, rowIndex) : colIndex += 11

        openXMLCommon.CreateCell("Sheet1", "Quotation", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + (NoOfVendors * 2), rowIndex) : colIndex += ((NoOfVendors * 2) + 1)

        openXMLCommon.CreateCell("Sheet1", "Order", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 2, rowIndex) : colIndex += 3


        If dtActivityHdr.Rows.Count > 0 Then
            openXMLCommon.CreateCell("Sheet1", "Approval Processing", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + (dtActivityHdr.Rows.Count - 1), rowIndex)
        End If

        rowIndex = 2 : colIndex = 1

        ' Row 2
        ''------- Main Information ---------------------------------------------------------------------------------
        openXMLCommon.CreateCell("Sheet1", "Product Manager", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "Buyer", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "Date of Receipt", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1

        openXMLCommon.CreateCell("Sheet1", "Product Category", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "Season", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "Theme", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "Ref", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1

        openXMLCommon.CreateCell("Sheet1", "Image", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "Description", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "Size range/ Sample Size", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "Composition", colIndex, rowIndex, 11, , styleIndex) : colIndex += 1
        ''------------------------------------------------------------------------------------------------------------

        ''------- Quotation ------------------------------------------------------------------------------------------
        For i = 0 To NoOfVendors - 1
            openXMLCommon.CreateCell("Sheet1", "Supplier " & (i + 1), colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "Price", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
        Next
        openXMLCommon.CreateCell("Sheet1", "Target PX", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
        ''------------------------------------------------------------------------------------------------------------        

        ''-------- Order ---------------------------------------------------------------------------------------------
        openXMLCommon.CreateCell("Sheet1", "Quantity", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "Order Date", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "Shipment (ETD)", colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
        ''------------------------------------------------------------------------------------------------------------

        ''-- Asctivities ---------------------------------------------------------------------------------------------
        For i = 0 To dtActivityHdr.Rows.Count - 1
            openXMLCommon.CreateCell("Sheet1", Trim(dtActivityHdr.Rows(i).Item("ColumnName")), colIndex, rowIndex, 10, , styleIndex) : colIndex += 1
        Next
        ''------------------------------------------------------------------------------------------------------------
    End Sub
    Public Sub PrintActivityColumnsExcel(ByVal sSRIDs As String)
        If dtActivityHdr.Rows.Count < 1 Then Exit Sub

        Dim strSql, strValue, strActivityID, arr() As String
        Dim dr0() As DataRow
        Dim jCol As Integer

        strSql = " SELECT SmplTnA.ActivityID, MIN(SmplTnA.EstimatedDt) As TGT, MIN(SmplTnA.StartEstimatedDt) As StartTGT, " & _
            "       MAX(SmplTnA.ActualDt) As Act, MAX(SmplTnA.StartActualDt) As StartAct " & _
            " From SmplTnA " & _
            " Where SmplTnA.SRID IN (" & Trim(sSRIDs) & ") " & _
            " Group By SmplTnA.ActivityID "

        ds = MISReportFx.CommonFxn.GetData(strSql)

        For jCol = 0 To dtActivityHdr.Rows.Count - 1
            strValue = ""
            arr = Trim(dtActivityHdr.Rows(jCol).Item("FieldName")).Split("_")
            strActivityID = "" : If arr.Length > 1 Then strActivityID = arr(1)

            If Trim(strActivityID) <> "" Then
                dr0 = ds.Tables(0).Select("ActivityID = '" & strActivityID & "'")
                If dr0.Length > 0 Then
                    Try
                        strValue = Convert.ToDateTime(MISReportFx.CommonFxn.DateCheck.DateToString(dr0(0).Item(arr(0)), 1, True)).ToOADate.ToString()
                    Catch ex As Exception
                    End Try
                End If
            End If

            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, 10, "D", styleIndex) : colIndex += 1
        Next

    End Sub
#End Region

#Region " Build Query "
    Public Function GenerateSMSDetailQuery() As String
        Dim strSql As String

        ' -- Build Query ---------------------------------------------------
        strSql = " Select SR.pRowID As SR_No, SR.RqstDt, SR.RecvdDt, SR.VendorTargetDt, SR.TnAEndDt, ISNULL(SR.Remarks,'') As SRRemarks, " & _
            "       ISNULL(SR.CustomerID,'') As CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
            "       ISNULL(CustProductManager.DisplayName,'') as ProductManager, ISNULL(buyer.DisplayName,'') as Buyer, " & _
            "       ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(SR.SQty,'') As SQty, " & _
            "       SR.ItemID, SR.ItemDescr, SR.CustRefNo, SR.CustRefNo2, ItemMst.ItemNo, ItemMst.IntroCode, ItemMst.IntroCode2, ItemMst.ItemBriefDescr, " & _
            "       ISNULL(gdCat.MainDescr,'') As ProductCatg, ISNULL(gdProd.MainDescr,'') As Product, " & _
            "       ISNULL(GenTheme.MainDescr,'') As ThemeDescr, ISNULL(seas.MainDescr,'') As SeasonDescr, ISNULL(gdSzGrp.MainDescr,'') As SizeGroupDescr,  " & _
            "       ISNULL(GenColor.MainDescr,'') As Color_, ISNULL(GenSizeGroupMst.SizeGroupDescr,'') As Size_, " & _
            "       " & _
            "       team.TeamDescr, mrST.UserName As MRTeamDescr, " & _
            "       " & _
            "       Currency = (Case When ISNULL(Curr.Abbrv,'') <> '' Then ISNULL(Curr.Abbrv,'') Else ISNULL(Curr.MainDescr,'') End), " & _
            "       PriceTerm = (Case When ISNULL(PriceT.Abbrv,'') <> '' Then ISNULL(PriceT.Abbrv,'') Else ISNULL(PriceT.MainDescr,'') End), " & _
            "       PaymentTerm = (Case When ISNULL(PayT.Abbrv,'') <> '' Then ISNULL(PayT.Abbrv,'') Else ISNULL(PayT.MainDescr,'') End), " & _
            "       ISNULL(sRate.QuotedPrice, 0) As Quoted_Price, ISNULL(sRate.TargetCost, 0) As TargetCost, ISNULL(SR.IsPriceOkay,0) As IsPriceOkay, " & _
            "       " & _
            "       ISNULL(SR.ExpOrderQty,0) as ExpOrderQty , ISNULL(SR.ExpOrderValue,0) As ExpOrderValue, SR.ExpOrderDt, SR.ExpOrderShipDt, " & _
            "       " & _
            "       ImageName = Rtrim(Ltrim(ISNULL(SRI.ImageName,''))), SR.pRowID " & _
            " From SampleRqstHdr SR " & _
            "   Inner Join ItemMst ItemMst On ItemMst.pRowID = SR.ItemID " & _
            "       Left outer join GenMst GenTheme On GenTheme.pGenRowID = ISNULL(SR.ThemeID,ItemMst.ThemeID) " & _
            "       Left join GenMst gdProd on gdProd.pGenRowID = ItemMst.ProdID " & _
            "       Left join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            "       Left join GenMst gdCat on gdCat.pGenRowID = gdSC.chrVal1 " & _
            "       Left join GenMst gdSzGrp on gdSzGrp.pGenRowID = ItemMst.SizeGroupID " & _
            " Left Join SampleRqstRate sRate on sRate.pRowID = SR.SRRateRowID " & _
            " Left Join AssoHeader Cust On Cust.pRowID = SR.CustomerID " & _
            "       Left Join AssoContact CustProductManager On CustProductManager.AssoID = ItemMst.CustomerID " & _
            "                                            AND CustProductManager.pRowID = ItemMst.ProductManagerID " & _
            "       Left Join AssoContact buyer On buyer.pRowID = SR.CustBuyerID " & _
            "       Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID " & _
            "                                            And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = SR.CustDeptID " & _
            "       Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
            " Left Join AssoHeader Ven On Ven.pRowID = SR.VendorID " & _
            " Left Join TeamHdr team on team.pRowID = SR.TeamID " & _
            " Left Join SubTeamHeader mrST on mrST.pRowID = SR.MRTeam " & _
            " Left Join GenMst GenColor On GenColor.pGenRowID = SR.ColorID " & _
            " Left Join GenSizeGroupMst On GenSizeGroupMst.pRowID = SR.SizeID " & _
            " Left Join GenMst seas On seas.pGenRowID = SR.SeasonID " & _
            " Left Join GenMst curr On curr.pGenRowID = SR.CurrencyID " & _
            " Left Join GenMst priceT On priceT.pGenRowID = SR.PriceTermID " & _
            " Left Join GenMst payT On payT.pGenRowID = SR.PaymentTermID " & _
            " Left join SampleRqstImage SRI on SRI.SRID=SR.pRowID " & _
            "        and (Case When SRI.pRowID = SR.SRImageRowID Then 1 Else 0 End) = 1 " & _
            " Where 1=1 " & strAddOnWhere & " " & _
            " Order By SR.CustomerID, SR.CustRefNo, SR.ItemID, SR.VendorID "
        ' ------------------------------------------------------------------
        Return strSql
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSql, strValue As String
        strSql = ""

        If MISReportFx.ContactType = 1 Then     ' Customer
            strSql &= " And SR.CustomerID = '" & MISReportFx.ContactID & "' "
            If Trim(MISReportFx.AssoContactID) <> "" Then strSql &= " And SR.CustBuyerID = '" & Trim(MISReportFx.AssoContactID) & "' "
        ElseIf MISReportFx.ContactType = 2 Then   ' Vendor
            strSql &= " And SR.VendorID = '" & MISReportFx.ContactID & "' "
            If Trim(MISReportFx.AssoContactID) <> "" Then strSql &= " And SR.VenMerchID = '" & Trim(MISReportFx.AssoContactID) & "' "
        Else
            strSql &= "  And Convert(int,ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
              "      Where (UserTeams.UserType = '05' " & _
              "        Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+SR.TeamID, '01|'+SR.MRTeam, '02|'+ISNULL(SR.LRID, ''), '03|'+ISNULL(SR.QRID,''), '04|'+ISNULL(SR.QPAID, '')) ) " & _
              "      And UserTeams.UserID = '" & MISReportFx.UserID & "'),'-1')) >= 0 "
        End If

        ' ==============================================================================================

        ' == Advance Search ============================================================================
        ' -- Period ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1, 2, 3, 4, 5, 98, 99      ' 1 - Request Date; 2 - Original Request Date; 3 - Required By Date; 4 - Vendor's Target Date; 5 - T & A End Date; 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 5, "TnAEndDt", IIf(Val(arrParamString(24)) = 4, "VendorTargetDt", IIf(Val(arrParamString(24)) = 3, "ReqdDt", IIf(Val(arrParamString(24)) = 2, "RecvdDt", "RqstDt"))))))
                strSql &= " And SR." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                  " And DateAdd(d, -1, SR." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            Case 81, 82      ' 81 - Approved; 82 - Archieved
                strValue = IIf(Val(arrParamString(24)) = 82, "'50', '65'", "'20'")
                strSql &= " And SR.Status in (" & strValue & ") " & _
                  "    And SR.recStatusDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                  "    And DateAdd(d, -1, SR.recStatusDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & ""

            Case 30, 50             ' Activity Target/Actual: 30/50 - Any Activity
                strValue = IIf(Val(arrParamString(24)) < 50, "SmplTnA.EstimatedDt", "ISNULL(SmplTnA.ActualDt,SmplTnA.StartActualDt)")

                strSql &= " And SR.pRowID in (Select SmplTnA.SRID From SmplTnA " & _
                  "  Where SmplTnA.SRID = SR.pRowID " & _
                  "    And " & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                  "    And DateAdd(d, -1, " & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                  "  ) "
            Case 60, 61             ' 60 - Date of Cancellation; 61 - Date of Recontinue 
                strValue = " RecStatusDt"
                strSql &= " And SR." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                  "    And DateAdd(d, -1, SR." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & "" & _
                  "    And " & IIf(Val(arrParamString(24)) = 60, "SR.Status='65'", "SR.Status='00' And ISNULL(gdRecontinueReasonSR.MainDescr,SR.SRCancelReasonDescr) <>'' ") & ""
            Case Else    ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period ----------------------------------------

        ' -- SR Status -------------------------------------------
        Select Case Val(arrParamString(25))
            Case 0    ' Open
                strSql &= " And SR.Status = '00' "
            Case 2    ' Archieve
                strSql &= " And (SR.Status = '50' or SR.Status = '65') "
            Case 3    ' Approved
                strSql &= " And SR.Status = '20' "
            Case 4    ' Cancel
                strSql &= " And SR.Status = '50' "
            Case Else    'All
        End Select
        ' -- End - SR Status -------------------------------------

        ' Sample Type
        If Trim(arrParamString(29)) <> "" Then strSql &= " And SR.SampleTypeID = '" & Trim(arrParamString(29)) & "'"

        ' Exclude History
        strSql &= " And SR.pRowID in (Select Top 1 s1.pRowID From SampleRqstHdr s1 " & _
            "        Where s1.CustomerID = SR.CustomerID And s1.VendorID = SR.VendorID " & _
            "        And s1.ItemID = SR.ItemID And ISNULL(s1.ColorID,'') = ISNULL(SR.ColorID,'') " & _
            "        Order by s1.Status Asc, s1.pRowID Desc ) "
        '----------------------------------------------------------

        ' -- Search ----------------------------------------------
        If Trim(arrParamString(47)) <> "" Then
            strValue = Trim(arrParamString(47))
            strSql &= " And (SR.ItemDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
              " Or ItemMst.ItemNo Like '%" & MISReportFx.FrontObject.PadZeros(strValue, 2) & "%' " & _
              " Or ItemMst.ItemNo Like '%" & Replace(strValue, "'", "''") & "%' " & _
              " Or ItemMst.IntroCode2 Like '%" & Replace(strValue, "'", "''") & "%' " & _
              " Or ItemMst.ItemBriefDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
              " Or GenColor.MainDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
              " Or GenSizeGroupMst.SizeGroupDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
              " Or SR.CustRefNo Like '%" & Replace(strValue, "'", "''") & "%' " & _
              " Or SR.CustRefNo2 Like '%" & Replace(strValue, "'", "''") & "%' " & _
              " Or SR.VenRefNo Like '%" & Replace(strValue, "'", "''") & "%' " & _
              " Or SR.ItemDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
              " Or Cust.DisplayName Like '%" & Replace(strValue, "'", "''") & "%' " & _
              " Or Ven.DisplayName Like '%" & Replace(strValue, "'", "''") & "%' " & _
              " Or mrST.UserName Like '%" & Replace(strValue, "'", "''") & "%' " & _
              " Or umDesigner.UserName Like '%" & Replace(strValue, "'", "''") & "%') "
        End If
        ' -- End - Search ----------------------------------------

        ' -- Specific Search -------------------------------------
        If Trim(arrParamString(48)) <> "" Then
            strValue = Trim(arrParamString(48))
            strSql &= " And (ItemMst.IntroCode2 Like '%" & Replace(strValue, "'", "''") & "%') "
        End If
        If Trim(arrParamString(49)) <> "" Then
            strValue = Trim(arrParamString(49))
            strSql &= " And (ItemMst.ItemBriefDescr Like '%" & Replace(strValue, "'", "''") & "%') "
        End If
        If Trim(arrParamString(50)) <> "" Then
            strValue = Trim(arrParamString(50))
            strSql &= " And (SR.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
              " Or SR.pRowID like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
              " Or ItemMst.ItemNo Like '%" & MISReportFx.FrontObject.PadZeros(strValue, 2) & "%' " & _
              " Or ItemMst.ItemNo Like '%" & Replace(strValue, "'", "''") & "%' " & _
              " Or SR.CustRefNo Like '%" & Replace(strValue, "'", "''") & "%' " & _
              " Or SR.CustRefNo2 Like '%" & Replace(strValue, "'", "''") & "%' " & _
              " Or ItemMst.ItemBriefDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
              " Or SR.VenRefNo Like '%" & Replace(strValue, "'", "''") & "%' )"
        End If
        ' --------------------------------------------------------

        ' -- Selection Criteria ----------------------------------
        ' Item ID
        If Trim(arrParamString(80)) <> "" Then strSql &= " And SR.ItemID = '" & Trim(arrParamString(80)) & "' "

        ' Customer; Buyer; Department; Customer Country
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.CustomerID", arrParamString(81))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.CustBuyerID", arrParamString(83))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.CustDeptID", arrParamString(84))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), "SR.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
          " Where aAddr.AssoID = SR.CustomerID And aAddr.AddrType = '01' ##WHERE##)")

        ' Vendor; Vendor Contact; Vendor Country;Vendor Zone
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.VendorID", arrParamString(82))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.VenMerchID", arrParamString(86))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(87), "SR.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), "SR.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")

        ' Product Category
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), "SR.ItemID in (Select itm.pRowID From ItemMst itm " & _
           " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
           " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
           " Where itm.pRowID = SR.ItemID ##WHERE##)")

        ' Product Sub - Category
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", arrParamString(90), "SR.ItemID in (Select itm.pRowID From ItemMst itm " & _
                  " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                  " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                  " Where itm.pRowID = SR.ItemID ##WHERE##)")

        ' Product
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(91), "And SR.ItemID in (Select itm.pRowID From ItemMst itm " & _
          " Where itm.pRowID = SR.ItemID ##WHERE##)")

        ' Team; MR; QR; LR; QPA
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.TeamID", arrParamString(92))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.MRTeam", arrParamString(93))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.QRID", arrParamString(94))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.LRID", arrParamString(95))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.QPAID", arrParamString(96))

        ' Season; Currency; Price Term
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.SeasonID", arrParamString(97))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.CurrencyID", arrParamString(98))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.PriceTermID", arrParamString(99))

        ' Theme
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.ThemeID", arrParamString(100))
       
        ' == End - Advance Search ======================================================================

        Return strSql
    End Function
#End Region

#Region " Support Functions "
    'Private Function SetRowData() As String
    '    Dim strSRJoinON As String
    '    Dim colXValue As Collection

    '    strSRJoinON = ""
    '    ' -- Check for duplicacy -------------------------------------------
    '    If Val(arrParamString(35)) = Val(arrParamString(34)) Or Val(arrParamString(35)) = Val(arrParamString(33)) Then arrParamString(35) = 0
    '    If Val(arrParamString(34)) = Val(arrParamString(33)) Then arrParamString(34) = 0
    '    ' ------------------------------------------------------------------

    '    ' -- Shift None Value ----------------------------------------------
    '    strXValueIdx(2) = Val(arrParamString(35))   ' 14
    '    strXValueIdx(1) = Val(arrParamString(34))   ' 13
    '    strXValueIdx(0) = Val(arrParamString(33))   ' 12

    '    If Val(strXValueIdx(1)) <= 0 Then
    '        strXValueIdx(1) = Val(strXValueIdx(0))
    '        strXValueIdx(0) = 0
    '    End If
    '    If Val(strXValueIdx(2)) <= 0 Then
    '        strXValueIdx(2) = Val(strXValueIdx(1))
    '        strXValueIdx(1) = Val(strXValueIdx(0))
    '        strXValueIdx(0) = 0
    '    End If
    '    ' ------------------------------------------------------------------

    '    ' ---- Determine Report Level --------------------------------------
    '    intReportLevel = 3
    '    If strXValueIdx(0) <= 0 Then intReportLevel -= 1
    '    If strXValueIdx(1) <= 0 Then intReportLevel -= 1
    '    ' ------------------------------------------------------------------

    '    ' -- Work on XValue 1 ----------------------------------------------
    '    colXValue = MISReportFx.GetXValue(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
    '    strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
    '    strXValue(0) = Trim(colXValue.Item("XValueDs"))
    '    strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
    '    strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
    '    strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
    '    ' ------------------------------------------------------------------

    '    ' -- Work on XValue 2 ----------------------------------------------
    '    colXValue = MISReportFx.GetXValue(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
    '    strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
    '    strXValue(1) = Trim(colXValue.Item("XValueDs"))
    '    strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
    '    strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
    '    strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
    '    ' ------------------------------------------------------------------

    '    ' -- Work on XValue 3 ----------------------------------------------
    '    colXValue = MISReportFx.GetXValue(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
    '    strXCaption(2) = Trim(colXValue.Item("XValueCaption"))
    '    strXValue(2) = Trim(colXValue.Item("XValueDs"))
    '    strXValueIDs(2) = Trim(colXValue.Item("XValueID"))
    '    strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
    '    strXValueSelIdx(2) = MISReportFx.GetXValueMapping(Val(strXValueIdx(2)))
    '    ' ------------------------------------------------------------------

    '    ' -- Make Row Data String ------------------------------------------
    '    strRowDataString = ""
    '    If Val(strXValueIdx(0)) > 0 Then strRowDataString &= "__" & strXValueIdx(0) & "__"
    '    If Val(strXValueIdx(1)) > 0 Then strRowDataString &= "__" & strXValueIdx(1) & "__"
    '    If Val(strXValueIdx(2)) > 0 Then strRowDataString &= "__" & strXValueIdx(2) & "__"
    '    ' ------------------------------------------------------------------

    '    Return strSRJoinON
    'End Function
    'Private Function BuildSelectionCriteriaMIS() As String
    '    Dim strSelCriteria, strValue As String

    '    strValue = ""
    '    strSelCriteria = MISReportFx.SelectionCriteriaFullText

    '    If Trim(MISReportFx.URepID) <> "" And Trim(MISReportFx.ReportFooter) <> "" Then
    '        strSelCriteria = MISReportFx.ReportFooter
    '    End If

    '    ' --- Handling Special Criteria, if any ------------------------
    '    If Trim(MISReportFx.URepID) = "" Then
    '        strSelCriteria &= IIf(Trim(strSelCriteria) <> "", "<br />", "") _
    '          & " for the" & MISReportFx.CommonFxn.DateCheck.GetDateRange(arrParamString(2), arrParamString(3), MISReportFx.DateFormat, True)
    '    End If
    '    If InStr("--6--8--10--", "-" & Format(Val(MISReportFx.OpenMode), "0") & "-") < 1 Then
    '        strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
    '    End If
    '    Return strSelCriteria
    'End Function
#End Region
End Class
