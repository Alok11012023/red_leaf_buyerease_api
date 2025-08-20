Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration
Imports xls = DocumentFormat.OpenXml.Spreadsheet


Public Class POTrackingAdvancedNew
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private openXMLCommon As OpenXMLCommon
    Private dtTemp, dtUserColumnName As DataTable
    Private strReportName, strAddOnWhere, strSelectedActivityList, arrParamString(), arrMoreParamInfo(), StrCurValueFirst, StrCurValueSecond As String
    Private blnShowCommercialInfo, IsPOApprovalEnabled As Boolean
    Private colIndex, rowIndex, styleIndex As Integer

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep
        blnShowCommercialInfo = MISReportFx.CommonFxn.GetOption("301015011") Or Not MISReportFx.CommonFxn.GetOption("301015044")
        IsPOApprovalEnabled = Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

        ' ---- Selection Criteria ------------------------------------------
        arrParamString = MISReportFx.SelectionCriteria.Split("|")
        If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
        Dim intLoop As Integer
        For intLoop = 81 To 119
            If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
            End If
        Next
        ' ------------------------------------------------------------------

        ' ---- More Criteria -----------------------------------------------
        arrMoreParamInfo = MISReportFx.MoreCriteria.Split("|")
        If arrMoreParamInfo.Length < 10 Then ReDim Preserve arrMoreParamInfo(9)
        ' ------------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------------
        strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------------
    End Sub

    Public Sub GenerateMISReport()
        Dim strSql As String

        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' ---- Build Query ----------------------------------------------
        strSql = GenerateQuery()
        ds = MISReportFx.CommonFxn.GetData(strSql)

        'No Data Found-----------------------------------------------By Deepak 27Nov 2014
        If ds.Tables.Count < 1 Then
            MISReportFx.Status = MISReports.enumStatus.NoData
            Exit Sub
        End If
        If ds.Tables(0).Rows.Count < 1 Then
            MISReportFx.Status = MISReports.enumStatus.NoData
            Exit Sub
        End If
        'No Data Found-----------------------------------------------By Deepak 27Nov 2014

        ' ---------------------------------------------------------------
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
                GenerateMIS217(MISReportFx.OpenMode)
            Else
                GenerateMIS217(MISReportFx.OpenMode)
            End If
        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try
        ' ---------------------------------------------------------------
    End Sub

#Region " Generate Report "
    Private Sub GenerateMIS217(ByVal intMode As Integer)
        Dim sPOItemDtlID, strAnchor, sValue, sValue2, ImageValue, GetCellValueString As String
        Dim iLoop, jLoop, IntRowNum, RowCount, CountMaxRow(4) As Integer
        Dim drFabric, drLabDip, drBulkFabric, drFitSample, drPPsample, drLabTest, drADSample, drTopSubmit, drCutting, drSewing, drPacking, drFinalAudit As DataRow()
        Dim dtData, dtPOTnA As DataTable

        FormatReport(intMode)
        strAnchor = ""
        dtData = ds.Tables(0)
        dtPOTnA = ds.Tables(1)

        For iLoop = 0 To dtData.Rows.Count - 1
            sPOItemDtlID = Trim(dtData.Rows(iLoop)("_H_DtlID"))

            If MISReportFx.OpenMode < 6 Then strAnchor = "<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "CAL" & Chr(34) & "," & Chr(34) & Trim(sPOItemDtlID) & Chr(34) & "," & Chr(34) & "301016000" & Chr(34) & ");' > "

            ' ''SET Activity data''
            RowCount = 4
            drFabric = dtPOTnA.Select("ActivityId='MON0000067' And POItemDtlRowID='" & sPOItemDtlID & "'", "POTnARowID, recDt") : RowCount = System.Math.Max(RowCount, drFabric.Length)
            drLabDip = dtPOTnA.Select("ActivityId='MON0000069' And POItemDtlRowID='" & sPOItemDtlID & "'", "POTnARowID, recDt") : RowCount = System.Math.Max(RowCount, drLabDip.Length)
            drBulkFabric = dtPOTnA.Select("ActivityId='MON0000089' And POItemDtlRowID='" & sPOItemDtlID & "'", "POTnARowID, recDt") : RowCount = System.Math.Max(RowCount, drBulkFabric.Length)
            drFitSample = dtPOTnA.Select("ActivityId='MON0000065' And POItemDtlRowID='" & sPOItemDtlID & "'", "POTnARowID, recDt") : RowCount = System.Math.Max(RowCount, drFitSample.Length)
            drPPsample = dtPOTnA.Select("ActivityId='MON0000077' And POItemDtlRowID='" & sPOItemDtlID & "'", "POTnARowID, recDt") : RowCount = System.Math.Max(RowCount, drPPsample.Length)

            drLabTest = dtPOTnA.Select("ActivityId='MON0000075' And POItemDtlRowID='" & sPOItemDtlID & "'")
            drADSample = dtPOTnA.Select("ActivityId='MON0000083' And POItemDtlRowID='" & sPOItemDtlID & "'")
            drTopSubmit = dtPOTnA.Select("ActivityId='MON0000084' And POItemDtlRowID='" & sPOItemDtlID & "'")
            drCutting = dtPOTnA.Select("ActivityId = 'MON0000086' And POItemDtlRowID='" & sPOItemDtlID & "'")
            drSewing = dtPOTnA.Select("ActivityId='MON0000017' And POItemDtlRowID='" & sPOItemDtlID & "'")
            drPacking = dtPOTnA.Select("ActivityId = 'DEL0001990' And POItemDtlRowID='" & sPOItemDtlID & "'")
            drFinalAudit = dtPOTnA.Select("ActivityId='SYS0000003' And POItemDtlRowID='" & sPOItemDtlID & "'")

            For jLoop = 0 To RowCount - 1
                MISReportFx.PutValue(intMode, "<tr>")
                ' Image
                If jLoop < 1 Then
                    If Trim(dtData.Rows(iLoop)("Item_Image")) <> "" Then
                        sValue2 = MISReportFx.CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & Trim(dtData.Rows(iLoop)("Item_Image"))
                        sValue2 = MISReportFx.CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(sValue2, "/", "!~|") & _
                           "&Width=60&Height=50"
                        sValue = "<img src=" & Chr(34) & sValue2 & Chr(34) & " alt='' border='0' />"
                    Else : sValue = "&nbsp;"
                    End If
                    MISReportFx.PutValue(intMode, "<td rowspan=" & RowCount & " nowrap align='center' valign='middle' class='questext2 BorderTopSilver BorderLeftSilver'>" & sValue & "</td>")
                End If

                ' Season, Style No. Style Name x (RowCount - 2)
                Select Case jLoop
                    Case 0          ' Season
                        MISReportFx.PutValue(intMode, "<td align='Left' valign='Top' class='questext2 BorderTopSilver BorderRight'>" & strAnchor & dtData.Rows(iLoop)("Season_") & "</a>&nbsp;</td>")

                    Case 1          ' Style No

                        MISReportFx.PutValue(intMode, "<td nowrap align='left' valign='Top' class='questext2 BorderTop BorderRight'>" & strAnchor & dtData.Rows(iLoop)("Customer_Item_Reference") & "</a>&nbsp;</td>")

                    Case 2          ' Style Name
                        MISReportFx.PutValue(intMode, "<td rowspan=" & (RowCount - 2) & " align='left' valign='Top' class='questext2 BorderTop BorderRight'>" & strAnchor & dtData.Rows(iLoop)("Item_Description") & "<a>&nbsp;</td>")

                    Case Else
                        ' Do Nothing
                End Select

                ' PO No., PO Date, Price
                Select Case jLoop
                    Case 0          ' PO No.
                        MISReportFx.PutValue(intMode, "<td align='left' valign='Top' class='questext2 BorderTopSilver BorderRight'>" & strAnchor & dtData.Rows(iLoop)("Buyer_PO_No") & "</a>&nbsp;</td>")

                    Case 1          ' PO Date
                        MISReportFx.PutValue(intMode, "<td nowrap align='left' valign='Top' class='questext2 BorderTop BorderRight'>" & strAnchor & MISReportFx.CommonFxn.DateCheck.DateToString(dtData.Rows(iLoop)("Order_Receipt_Date"), 1, True, False) & "</a>&nbsp;</td>")

                    Case 2          ' Price
                        sValue = ""
                        If Val(dtData.Rows(iLoop)("Set_Price_per_unit")) > 0 Then sValue = Trim(dtData.Rows(iLoop)("CurrDs")) & " " & Format(Val(dtData.Rows(iLoop)("Set_Price_per_unit")), "##,##0")
                        MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='Top'  class='questext2 BorderTop BorderRight'>" & strAnchor & sValue & "</a>&nbsp;</td>")

                    Case Else       ' blank (&nbsp;)
                        MISReportFx.PutValue(intMode, "<td align='left' valign='Top'  class='questext2 BorderRight'>&nbsp;</td>")

                        ' RowSpan = (RowCount - 3)
                End Select

                ' Buyer, Brand, End Customer, Vendor
                Select Case jLoop
                    Case 0          ' Buyer
                        MISReportFx.PutValue(intMode, "<td align='left' valign='Top' class='questext2 BorderTopSilver BorderRight'>" & strAnchor & dtData.Rows(iLoop)("Customer") & "<a/>&nbsp;</td>")

                    Case 1          ' Brand
                        MISReportFx.PutValue(intMode, "<td align='left' valign='Top' class='questext2 BorderTop BorderRight'>" & strAnchor & dtData.Rows(iLoop)("Buyer_Department") & "</a>&nbsp;</td>")

                    Case 2          ' End Customer
                        MISReportFx.PutValue(intMode, "<td align='left' valign='Top' class='questext2 BorderTop BorderRight'>" & strAnchor & dtData.Rows(iLoop)("Buyer") & "<a/>&nbsp;</td>")

                    Case 3       ' Vendor
                        MISReportFx.PutValue(intMode, "<td rowspan=" & (RowCount - 3) & " align='left' valign='Top' class='questext2 BorderTop BorderRight'>" & strAnchor & dtData.Rows(iLoop)("Vendor") & "<a/>&nbsp;</td>")

                    Case Else
                        ' Do Nothing
                End Select

                ' Color, Quantity
                Select Case jLoop
                    Case 0          ' Color
                        MISReportFx.PutValue(intMode, "<td rowspan='2' align='left' valign='Top' class='questext2 BorderTopSilver BorderRightSilver'>" & strAnchor & dtData.Rows(iLoop)("Color_") & "</a>&nbsp;</td>")
                    Case 1          ' Do Nothng

                    Case 2          ' Quantity
                        MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='Top' class='questext2 BorderTop BorderRightSilver'>" & strAnchor & Format(Val(dtData.Rows(iLoop)("Order_Quantity")), "##,##0") & "</a>&nbsp;</td>")

                    Case 3       '  blank (&nbsp;)
                        MISReportFx.PutValue(intMode, "<td rowspan=" & (RowCount - 3) & " align='left' valign='Top'  class='questext2 BorderRightSilver'>&nbsp;</td>")

                    Case Else
                        ' Do Nothing

                End Select

                ' FABRIC QUALITY
                PrintMaterialColumn(intMode, jLoop, RowCount, drFabric, strAnchor, 0)

                ' LAB DIP
                PrintMaterialColumn(intMode, jLoop, RowCount, drLabDip, strAnchor, 0)

                ' BULK FABRIC
                PrintMaterialColumn(intMode, jLoop, RowCount, drBulkFabric, strAnchor, 0)

                ' FIT SAMPLE
                PrintMaterialColumn(intMode, jLoop, RowCount, drFitSample, strAnchor, 1)

                ' PP SAMPLE
                PrintMaterialColumn(intMode, jLoop, RowCount, drPPsample, strAnchor, 1)

                ' LAB TEST FPT/GPT
                PrintSubmissionColumn(intMode, jLoop, RowCount, drLabTest, strAnchor, 0)

                ' AD SAMPLE SUBMITTED
                PrintSubmissionColumn(intMode, jLoop, RowCount, drADSample, strAnchor, 2)

                ' TOP SUBMISSION
                PrintSubmissionColumn(intMode, jLoop, RowCount, drTopSubmit, strAnchor, 0)

                ' CUTTING
                PrintSubmissionColumn(intMode, jLoop, RowCount, drCutting, strAnchor, 1)

                ' SEWING
                PrintSubmissionColumn(intMode, jLoop, RowCount, drSewing, strAnchor, 1)

                ' PACKING 
                PrintSubmissionColumn(intMode, jLoop, RowCount, drPacking, strAnchor, 1)

                ' FINAL AUDIT
                PrintSubmissionColumn(intMode, jLoop, RowCount, drFinalAudit, strAnchor, 3)

                ' PO ETD
                Select Case jLoop
                    Case 0          ' PO ETD
                        MISReportFx.PutValue(intMode, "<td nowrap align='left' valign='Top' class='questext2 BorderTopSilver BorderRightSilver'>" & strAnchor & MISReportFx.CommonFxn.DateCheck.DateToString(dtData.Rows(iLoop)("Etd"), 1, True, False) & "</a>&nbsp;</td>")
                    Case 1          ' PO ETA
                        MISReportFx.PutValue(intMode, "<td nowrap align='left' valign='Top' class='questext2 BorderTop BorderRightSilver'>" & strAnchor & MISReportFx.CommonFxn.DateCheck.DateToString(dtData.Rows(iLoop)("Confirm_Delivery_Date"), 1, True, False) & "</a>&nbsp;</td>")
                    Case 2          ' New ET
                        MISReportFx.PutValue(intMode, "<td nowrap align='left' valign='Top' class='questext2 BorderTop BorderRightSilver'>" & strAnchor & MISReportFx.CommonFxn.DateCheck.DateToString(dtData.Rows(iLoop)("Latest_Delivery_Date"), 1, True, False) & "</a>&nbsp;</td>")
                    Case 3          ' Mode
                        MISReportFx.PutValue(intMode, "<td align='left' valign='Top' class='questext2 BorderTop BorderRightSilver'>" & strAnchor & dtData.Rows(iLoop)("Ship_Via") & "</a>&nbsp;</td>")
                    Case Else       '  blank (&nbsp;)
                        MISReportFx.PutValue(intMode, "<td align='left' valign='Top'  class='questext2 BorderRightSilver'>&nbsp;</td>")
                End Select

                MISReportFx.PutValue(intMode, "</tr>")
            Next
        Next
        MISReportFx.PutValue(intMode, "</table>")
    End Sub
    Private Sub PrintSubmissionColumn(ByVal intMode As Integer, ByVal iSubLoop As Integer, ByVal iRowCount As Integer, ByVal dr0() As DataRow, ByVal sAnchor As String, ByVal iType As Integer)
        Dim sValue As String
        Select Case iSubLoop
            Case 0          ' Targe Date
                sValue = ""
                If dr0.Length > 0 Then
                    If iType > 1 Then
                        sValue = MISReportFx.CommonFxn.DateCheck.DateToString(dr0(0)("TargetDate"), 1, True, False)
                    Else
                        sValue = MISReportFx.CommonFxn.DateCheck.DateToString(dr0(0)("StartTargetDate"), 1, True, False)
                    End If
                End If
                MISReportFx.PutValue(intMode, "<td nowrap align='left' valign='Top' class='questext2 BorderTopSilver BorderRight'>" & sAnchor & sValue & "</a>&nbsp;</td>")

            Case 1          ' Comments
                sValue = ""
                If dr0.Length > 0 Then
                    If iType = 2 Then
                        sValue = MISReportFx.CommonFxn.DateCheck.DateToString(dr0(0)("ActualDate"), 1, True, False)
                    ElseIf iType = 3 Then
                        If Not IsDBNull(dr0(0)("ActualDate")) Then
                            sValue = "Completed On " & MISReportFx.CommonFxn.DateCheck.DateToString(dr0(0)("ActualDate"), 1, True, False)
                        ElseIf Not IsDBNull(dr0(0)("PlanDate")) Then
                            sValue = "Planned For " & MISReportFx.CommonFxn.DateCheck.DateToString(dr0(0)("PlanDate"), 1, True, False)
                        Else
                        End If
                    Else ' If iType < 2 Then
                        sValue = MISReportFx.CommonFxn.DateCheck.DateToString(dr0(0)("TargetDate"), 1, True, False)
                    End If
                End If
                MISReportFx.PutValue(intMode, "<td nowrap align='left' valign='Top' class='questext2 BorderTop BorderRight'>" & sAnchor & sValue & "</a>&nbsp;</td>")

            Case 2         ' Comments
                sValue = ""
                If dr0.Length > 0 Then
                    If iType > 1 Then
                        sValue = Trim(dr0(0)("Remarks"))
                        MISReportFx.PutValue(intMode, "<td rowspan=" & (iRowCount - 2) & " align='right' valign='Top'  class='questext2 BorderTop BorderRight'>" & sAnchor & sValue & "</a>&nbsp;</td>")
                        Return
                    Else ' If iType < 2 Then
                        sValue = MISReportFx.CommonFxn.DateCheck.DateToString(dr0(0)("StartActualDate"), 1, True, False)
                    End If
                End If
                MISReportFx.PutValue(intMode, "<td nowrap align='left' valign='Top' class='questext2 BorderTop BorderRight'>" & sAnchor & sValue & "</a>&nbsp;</td>")

            Case 3          ' Remarks
                sValue = ""
                If dr0.Length > 0 Then
                    If iType > 1 Then Return
                    If iType = 1 Then
                        sValue = MISReportFx.CommonFxn.DateCheck.DateToString(dr0(0)("ActualDate"), 1, True, False)
                    Else ' If iType = 0 Then
                        If Not IsDBNull(dr0(0)("ActualDate")) Then
                            sValue = "Completed On " & MISReportFx.CommonFxn.DateCheck.DateToString(dr0(0)("ActualDate"), 1, True, False)
                        ElseIf Not IsDBNull(dr0(0)("PlanDate")) Then
                            sValue = "Planned For " & MISReportFx.CommonFxn.DateCheck.DateToString(dr0(0)("PlanDate"), 1, True, False)
                        Else
                        End If
                    End If
                End If
                MISReportFx.PutValue(intMode, "<td nowrap align='left' valign='Top' class='questext2 BorderTop BorderRight'>" & sAnchor & sValue & "</a>&nbsp;</td>")

            Case Else       ' Do Nothing
        End Select

    End Sub
    Private Sub PrintMaterialColumn(ByVal intMode As Integer, ByVal iSubLoop As Integer, ByVal iRowCount As Integer, ByVal dr0() As DataRow, ByVal sAnchor As String, ByVal iType As Integer)
        Dim sValue As String

        '' Description
        If iType < 1 Then
            sValue = "" : If dr0.Length > iSubLoop Then sValue = Trim(dr0(iSubLoop)("MaterialDescr"))
            MISReportFx.PutValue(intMode, "<td align='left' valign='Top' class='questext2 " & IIf(iSubLoop > 0, "BorderTop", "BorderTopSilver") & " BorderRight'>" & sAnchor & sValue & "</a>&nbsp;</td>")
        End If

        '' Target
        sValue = "" : If dr0.Length > iSubLoop Then sValue = MISReportFx.CommonFxn.DateCheck.DateToString(dr0(iSubLoop)("TargetDate"), 1, True, False)
        MISReportFx.PutValue(intMode, "<td nowrap align='left' valign='Top' class='questext2 " & IIf(iSubLoop > 0, "BorderTop", "BorderTopSilver") & " BorderRight'>" & sAnchor & sValue & "</a>&nbsp;</td>")

        '' Submited On
        sValue = "" : If dr0.Length > iSubLoop Then sValue = MISReportFx.CommonFxn.DateCheck.DateToString(dr0(iSubLoop)("StartActualDate"), 1, True, False)
        MISReportFx.PutValue(intMode, "<td nowrap align='left' valign='Top' class='questext2 " & IIf(iSubLoop > 0, "BorderTop", "BorderTopSilver") & " BorderRight'>" & sAnchor & sValue & "</a>&nbsp;</td>")

        '' Comments
        sValue = ""
        If dr0.Length > iSubLoop Then
            If Not IsDBNull(dr0(iSubLoop)("ActualDate")) Then
                sValue = "Completed On " & MISReportFx.CommonFxn.DateCheck.DateToString(dr0(iSubLoop)("ActualDate"), 1, True, False)
            ElseIf Val(dr0(iSubLoop)("recStatus")) < 1 Then
                If Not IsDBNull(dr0(iSubLoop)("PlanDate")) Then
                    sValue = "Planned For " & MISReportFx.CommonFxn.DateCheck.DateToString(dr0(iSubLoop)("PlanDate"), 1, True, False)
                Else : sValue = Trim(dr0(iSubLoop)("Remarks"))
                End If
            Else            '' Revision Log
                sValue = Trim(dr0(iSubLoop)("Remarks"))
                If Trim(sValue) = "" Then
                    sValue = IIf(Val(dr0(iSubLoop)("recStatus")) > 0, "Rejected", "Rescheduled")
                    sValue &= " On " & MISReportFx.CommonFxn.DateCheck.DateToString(dr0(iSubLoop)("recDt"), 1, True, False)
                End If

            End If
        End If
        MISReportFx.PutValue(intMode, "<td align='left' valign='Top' class='questext2 " & IIf(iSubLoop > 0, "BorderTop", "BorderTopSilver") & " BorderRightSilver'>" & sAnchor & sValue & "</a>&nbsp;</td>")

    End Sub
    Public Sub FormatReport(ByVal intMode As Integer)
        ''Making Header

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%' class='questext2 BorderBottomSilver'>")
        ' == Header ====================================================================================
        ' -- Row 1 --------------------------------------------------------------
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td nowrap rowspan='4' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>Image</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Season</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite questext2 Bold'>PO No</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Buyer (Customer)</td>")
        MISReportFx.PutValue(intMode, "<td nowrap rowSpan='2' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold'>Color</td>")

        MISReportFx.PutValue(intMode, "<td nowrap colspan='4' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold'>FABRIC QUALITY</td>")
        MISReportFx.PutValue(intMode, "<td nowrap colspan='4' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold'>LAB DIP</td>")
        MISReportFx.PutValue(intMode, "<td nowrap colspan='4' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold'>BULK FABRIC (PRINT/DYED)</td>")
        MISReportFx.PutValue(intMode, "<td nowrap colspan='3' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold'>FIT SAMPLE</td>")
        MISReportFx.PutValue(intMode, "<td nowrap colspan='3' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold'>PP SAMPLE</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite questext2 Bold'>LAB TEST<br />FPT/GPT</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite questext2 Bold'>AD SAMPLE<br />SUBMITTED</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite questext2 Bold'>TOP<br />SUBMISSION</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite questext2 Bold'>CUTTING</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite questext2 Bold'>SEWING</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite questext2 Bold'>PACKING</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite questext2 Bold'>FINAL<br />AUDIT</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold'>PO ETD</td>")
        MISReportFx.PutValue(intMode, "</tr>")
        ' -----------------------------------------------------------------------

        ' -- Row 2 --------------------------------------------------------------
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Style No</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>PO Date</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Brand (Department)</td>")
        '' Color

        '' FABRIC QUALITY
        MISReportFx.PutValue(intMode, "<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Fabric<br />Description</td>")
        MISReportFx.PutValue(intMode, "<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Target</td>")
        MISReportFx.PutValue(intMode, "<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Submission</td>")
        MISReportFx.PutValue(intMode, "<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold'>Comment</td>")

        '' LAB DIP
        MISReportFx.PutValue(intMode, "<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Fabric<br />Description</td>")
        MISReportFx.PutValue(intMode, "<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Target</td>")
        MISReportFx.PutValue(intMode, "<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Submission</td>")
        MISReportFx.PutValue(intMode, "<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold'>Comment</td>")

        '' BULK FABRIC (PRINT/DYED)
        MISReportFx.PutValue(intMode, "<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Fabric<br />Description</td>")
        MISReportFx.PutValue(intMode, "<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Target</td>")
        MISReportFx.PutValue(intMode, "<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Submission</td>")
        MISReportFx.PutValue(intMode, "<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold'>Comment</td>")

        '' FIT SAMPLE
        MISReportFx.PutValue(intMode, "<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Target</td>")
        MISReportFx.PutValue(intMode, "<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Submission</td>")
        MISReportFx.PutValue(intMode, "<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold'>Comment</td>")

        '' PP SAMPLE
        MISReportFx.PutValue(intMode, "<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Target</td>")
        MISReportFx.PutValue(intMode, "<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Submission</td>")
        MISReportFx.PutValue(intMode, "<td nowrap rowspan='3' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold'>Comment</td>")


        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Target</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Target</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Target</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Target</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Target</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Target</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Target</td>")

        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold' >PO ETA</td>")
        MISReportFx.PutValue(intMode, "</tr>")
        ' -----------------------------------------------------------------------

        ' -- Row 3 --------------------------------------------------------------
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Style Name</td>")
        MISReportFx.PutValue(intMode, "<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Price</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>End Customer</td>")

        MISReportFx.PutValue(intMode, "<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold'>Quantity</td>")

        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Submission<br />On</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Sent</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Submission</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Actual<br />Started</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Actual<br />Started</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Actual<br />Started</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Comment</td>")

        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold'>NEW ETD</td>")
        MISReportFx.PutValue(intMode, "</tr>")
        ' -----------------------------------------------------------------------

        ' -- Row 4 --------------------------------------------------------------
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold' >Vendor</td>")

        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Comment</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Remarks</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Comment</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Completed</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Completed</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Completed</td>")
        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Remarks</td>")

        MISReportFx.PutValue(intMode, "<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold'>Mode</td>")
        MISReportFx.PutValue(intMode, "</tr>")
        ' -----------------------------------------------------------------------
        ' ==============================================================================================


    End Sub

#End Region

#Region " Generate Query "
    Public Function GenerateQuery() As String
        Dim strQry, sView, sViewTNA, sActivityFilter As String
        strReportName = MISReportFx.POFxn.GetPOTypeDescr("900011") & " Tracking (Advance) "

        ' == Base Query ================================================================================
        sView = " Select ISNULL(POID.pRowID,'') as _H_DtlID," & _
            " POHdr.IIPONo as Temporary_PO_No," & _
            " POHdr.ReciptDate As Order_Receipt_Date," & _
            " Item_Image = Case ISNULL(I2.ImageName,'') When '' Then '' Else Rtrim(Ltrim('Community/Images/' + ISNULL(I2.ImageName,'') )) End," & _
            " CurrDs = (Case ISNULL(GenC.Abbrv,'') When '' Then ISNULL(GenC.MainDescr,'') Else ISNULL(GenC.Abbrv,'') End)," & _
            " ISNULL(GenSea.MainDescr,'') as Season_," & _
            " ISNULL(POIH.CustomerItemRef,'') as Customer_Item_Reference," & _
            " ISNULL(I2.ItemNo,'') As Item_No," & _
            " ISNULL(I2.ItemDescr,'') As Item_Description," & _
            " POHdr.pRowID As PO_ID," & _
            " POHdr.BuyerPODt AS Buyer_PO_Date, " & _
            " POStat.Amount As Purchase_Order_Value," & _
            " ISNULL(Cust.DisplayName,'') as Customer, " & _
            " ISNULL(gdDept.MainDescr,'') as Buyer_Department," & _
            " ISNULL(AssoBuy.DisplayName,'') as Buyer, " & _
            " ISNULL(Ven.DisplayName,'') as Vendor," & _
            " ISNULL(gdDtlClr.MainDescr,'') As Color_," & _
            " ISNULL(POID.OrderQty,0) As Order_Quantity,ISNULL(GenShip.MainDescr, '') As Ship_Via,  " & _
            " Convert(int, POHdr.POType) As POTypeID, ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') " & _
            " WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS Buyer_PO_No," & _
            " ISNULL(POIH.ETD,ISNULL(POIH.ExtendedDt,POIH.ConfirmDelDt)) As ETD,"
        If blnShowCommercialInfo Then
            sView &= " ISNULL(POIH.Price,0) as Set_Price_per_unit, POIH.LDP As Retail_Price, " & _
                " Price_After_Discount = (ISNULL(POIH.Price,0) * (100 - ISNULL(GenPay.numVal2,0)) / 100), " & _
                " Order_Value_After_Discount = (ISNULL(POIH.Qty,0) * ISNULL(POIH.Price,0) * (100 - ISNULL(GenPay.numVal2,0)) / 100), " & _
                " Balance_Value = (Case " & _
                "           When Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POIH.Status,0) in (0,20)  And ISNULL(POIH.Qty,0) >= ISNULL(POIH.ShippedQty,0) " & _
                "                           Then ( ISNULL(POIH.Qty,0) - ISNULL(POIH.ShippedQty,0) ) * ISNULL(POIH.Price,0) " & _
                "           Else 0 End), " & _
                " " & _
                " POIH.DeliveryDt as Delivery_Date, POIH.ConfirmDelDt as Confirm_Delivery_Date, " & _
                " ISNULL(POIH.ExtendedDt,POIH.ConfirmDelDt) as Latest_Delivery_Date ," & _
                " POIH.InDCDate as In_DC_Date, POIH.InStoreDate as In_Store_Date "
        Else
            sView &= " 0 As Set_Price_per_unit, 0 As  Retail_Price, 0 As Order_Value, 0 As Purchase_Order_Value, 0 As Balance_Value, " & _
                " Convert(datetime, null) As Delivery_Date, Convert(datetime, null) As Confirm_Delivery_Date, " & _
                " ISNULL(POIH.ETD,ISNULL(POIH.ExtendedDt,ISNULL(POIH.ShipTargetDt,POIH.ConfirmDelDt))) As ETD," & _
                " ISNULL(POIH.ExtendedDt,ISNULL(POIH.ShipTargetDt,POIH.ConfirmDelDt)) as Latest_Delivery_Date ," & _
                " Convert(datetime, null) As In_DC_Date, Convert(datetime, null) As In_Store_Date"
        End If
        sView &= " From POItemDtl POID " & _
            " Inner Join POItemHdr POIH on POIH.pRowID = POID.POItemHdrID " & _
            " Inner Join POHdr on POHdr.pRowID = POIH.POID " & _
            " Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
            " Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID "
        sView &= " Inner Join POStat on POStat.POID = POHdr.pRowID "
        sView &= " Left Join AssoHeader co On co.pRowID = POHdr.CompanyID "
        sView &= " Left Join AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID "
        sView &= " Left Join AssoContact Mer On Mer.pRowID = POHdr.MerchID "
        sView &= " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = POHdr.DeptID "
        sView &= " Left Join AssoAddress AssoAddShip On AssoAddShip.pRowID = POHdr.ShipTo "
        sView &= " Left Join AssoAddress AssoAddBill On AssoAddBill.pRowID = POHdr.BillTo "
        sView &= " Left Join AssoAddress gdCustBank On gdCustBank.pRowID = POHdr.CustomerBankID "
        sView &= " Left Join AssoAddress gdVenBank On gdVenBank.pRowID = POHdr.VendorBankID "
        sView &= " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID "
        sView &= " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID "
        sView &= " Left Join UserMaster teamCo On teamCo.pUserID = team.COUserID "
        sView &= " Left Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam "
        sView &= " Left Join SubTeamHeader umLR on umLR.pRowID = POHdr.LRID "
        sView &= " Left Join SubTeamHeader umQR on umQR.pRowID = POHdr.QRID "
        sView &= " Left Join SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID "
        sView &= " Left Join UserMaster um On um.pUserID = POHdr.recUser "
        sView &= " Left Join UserMaster umAdd On umAdd.pUserID = POHdr.recAddUser "
        sView &= " Left Join GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID "
        sView &= " Left Join GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID  "
        sView &= " Left Join GenMst GenPay On GenPay.pGenRowID = POHdr.PaymentID "
        sView &= " Left Join GenMst GenCVen On GenCVen.pGenRowID = POHdr.PurCurrencyID "
        sView &= " Left Join GenMst GenPayVen On GenPayVen.pGenRowID = POHdr.PurPaymentID "
        sView &= " Left Join GenMst GenS On GenS.pGenRowID = POHdr.ShipmentTerms  "
        sView &= " Left Join GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID "
        sView &= " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID =  POHdr.POLevelID "
        sView &= " Left Join GenMst gdPOCategory On gdPOCategory.GenID='450' And gdPOCategory.pGenRowID =  POHdr.POCatgID "
        sView &= " Left Join ItemMst I1 on I1.pRowID = POIH.ItemID "
        sView &= " Left join GenMst gdHdrClr On gdHdrClr.pGenRowID = POIH.ColorID And gdHdrClr.GenID = '010' "
        sView &= " Left Join ItemMst I2 on I2.pRowID = POID.ItemID "
        sView &= " Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POID.ColorID And gdDtlClr.GenID = '010' "
        sView &= " Left join GenMst GenProd On GenProd.pGenRowID = I2.ProdID  "
        sView &= " Left join GenMst GenProdSubCatg On GenProdSubCatg.pGenRowID = GenProd.chrVal3 "
        sView &= " Left join GenMst GenProdCatg On GenProdCatg.pGenRowID = GenProdSubCatg.chrVal1 "
        sView &= " Left join GenMst GenShip On GenShip.pGenRowID = POIH.ShipModeID "
        sView &= " Left join GenMst GenPortL On GenPortL.pGenRowID = POIH.PortOfLoadingID "
        sView &= " Left join GenMst GenPortD On GenPortD.pGenRowID = POIH.PortOfDischargeID "
        sView &= " Left join GenMst gdUnitID On gdUnitID.pGenRowID = POIH.UnitID "
        sView &= " Left join GenMst gdContainer On gdContainer.pGenRowID = POHdr.ContainerID "
        sView &= " Left join sysData22 sysMP On sysMP.GenID = '40' And sysMP.MainID = POIH.MPType "
        sView &= " Left Join GenMst gdCancelReasonPO On gdCancelReasonPO.GenID = '345' And gdCancelReasonPO.pGenRowID = POHdr.POCancelReasonID "
        sView &= " Left Join GenMst gdCancelReasonPOItem On gdCancelReasonPOItem.GenID = '345' And gdCancelReasonPOItem.pGenRowID = POIH.POItemCancelReasonID  "
        sView &= " Left Join GenMst gdPrjName On gdPrjName.GenID='485' And gdPrjName.pGenRowID =  POHdr.ProjectName "
        sView &= " Left Join AssoHeader Ven2 On Ven2.pRowID = POHdr.VendorID2 " & _
            " Left outer join GenMst GenTheme On GenTheme.pGenRowID = I2.ThemeID " & _
            " Left outer join GenMst GenClass On GenClass.pGenRowID = I2.ClassificationID " & _
            " Left outer join GenMst GenFab On GenFab.pGenRowID = I2.FabricationProcedureID " & _
            " Left outer join GenMst GenBrand On GenBrand.pGenRowID = I2.BrandID " & _
            " Left outer join GenMst GenComp On GenComp.pGenRowID = I2.ComposID " & _
            " Left outer join GenMst GenQuot On GenQuot.pGenRowID = I2.QCatgID " & _
            " Left outer join GenMst gdSzGrp On gdSzGrp.pGenRowID = ISNULL(POIH.SizeGroupID, I2.SizeGroupID) " & _
            " Left outer Join TnAMasterRoute TnAMst on TnAMst.pRowID = ISNULL(I2.TnAID,ISNULL(Cust.WorkFlowID,GenProd.ChrVal2)) " & _
            " Left outer join GenMst GenWCareD On GenWCareD.pGenRowID = I2.WashcareDryingID" & _
            " Left outer join GenMst GenWCareW On GenWCareW.pGenRowID = I2.WashcareWashingID " & _
            " Left outer join GenMst GenWCareC On GenWCareC.pGenRowID = I2.WashcareColorfastnessID " & _
            " Left outer join GenMst GenWCareCl On GenWCareCl.pGenRowID = I2.WashcareCleaningID " & _
            " Left outer join GenMst GenWCareI On GenWCareI.pGenRowID = I2.WashcareIroningID "
        sView &= " Where 1=1 " & strAddOnWhere
        ' ==============================================================================================

        ' == Build Main Query ==========================================================================
        strQry = " SELECT t.* " & _
            " FROM (" & sView & ") t " & _
            " WHERE 1=1 " & _
            " ORDER BY t.Buyer_PO_No; "
        ' ==============================================================================================

        ' == Load PO TnA ===============================================================================
        strQry &= "             " & Chr(253) & "                "
        ' ----- Load Activity Details --------------------------------
        sActivityFilter = "'MON0000075', 'MON0000083', 'MON0000084', 'MON0000086', 'MON0000017', 'DEL0001990', 'SYS0000003'"
        strQry &= " Select POTnA.POItemDtlRowID, POTnA.pRowID As POTnARowID, " & _
            " Convert(int,ISNULL(POTnA.ItemType,'')) As ItemTypeID, CONVERT(varchar(100),'') As ItemTypeDescr, " & _
            " ISNULL(POTnA.MaterialID,'') As MaterialID, CONVERT(varchar(100),'') As MaterialDescr, " & _
            " CONVERT(varchar(10),'') As CategoryID, CONVERT(varchar(100),'') As CategoryDescr, " & _
            " ISNULL(POTnA.ActivityID,'') As ActivityID, ISNULL(gd.MainDescr,'') As TnADescr, " & _
            " " & _
            " ISNULL(gd.numVal3,0) As ActivityType, ISNULL(gd.numVal6,0) As ActivityStage, ISNULL(gd.chrVal2,'') As ColorConfig, " & _
            " POTnA.SubTeamMemberID, Convert(int, PoTnA.JointResponsibilityID) As JointResponsibilityID," & _
            " " & _
            " POTnA.StartEstimatedDt AS StartTargetDate, POTnA.EstimatedDt as TargetDate, " & _
            " POTnA.StartActualDt as StartActualDate, POTnA.ActualDt as ActualDate, POTnA.Remarks, -1 As recStatus, POTnA.recDt, " & _
            " POTnA.PlanDt As PlanDate, ISNULL(POTnA.ProdQty,0) As ProdQty " & _
            " " & _
            " From POTnA " & _
            " Inner Join GenMst gd on gd.GenID='045' And gd.pGenRowID=POTnA.ActivityID " & _
            " WHERE POTnA.POItemDtlRowID IN (SELECT t._H_DtlID FROM (" & sView & ") t WHERE t._H_DtlID = POTnA.POItemDtlRowID) " & _
            "       AND POTnA.ActivityID IN (" & Trim(sActivityFilter) & ") "
        ' ------------------------------------------------------------

        ' ----- Load Activity & Rejection Details --------------------
        sActivityFilter = "'MON0000067', 'MON0000069', 'MON0000089', 'MON0000065', 'MON0000077'"
        sViewTNA = " SELECT POTnA.POItemDtlRowID, POTnA.pRowID As POTnARowID,  " & _
            " 	ISNULL(tr.StartEstimatedDt,POTnA.StartEstimatedDt) as StartTargetDate,  " & _
            " 	ISNULL(tr.EstimatedDt,POTnA.EstimatedDt) as TargetDate,  " & _
            " 	ISNULL(tr.StartActualDt,tr.recDt) As StartActualDate, CONVERT(datetime,null) as ActualDate, " & _
            " 	tr.ExtnRemarks As Remarks, tr.recStatus, tr.recDt " & _
            " FROM POTnATargetRevision tr " & _
            " INNER JOIN POTnA on POTnA.pRowID = tr.POTnAID " & _
            " WHERE POTnA.POItemDtlRowID IN (SELECT t._H_DtlID FROM (" & sView & ") t WHERE t._H_DtlID = POTnA.POItemDtlRowID) " & _
            "       AND POTnA.ActivityID IN (" & Trim(sActivityFilter) & ") " & _
            " UNION " & _
            " SELECT POTnA.POItemDtlRowID, POTnA.pRowID As POTnARowID,  " & _
            " 	POTnA.StartEstimatedDt as StartTargetDate, POTnA.EstimatedDt as TargetDate,  " & _
            " 	POTnA.StartActualDt As StartActualDate, POTnA.ActualDt as ActualDate, " & _
            " 	POTnA.Remarks, -1 As recStatus, POTnA.recDt " & _
            " FROM POTnA  " & _
            " WHERE POTnA.POItemDtlRowID IN (SELECT t._H_DtlID FROM (" & sView & ") t WHERE t._H_DtlID = POTnA.POItemDtlRowID) " & _
            "       AND POTnA.ActivityID IN (" & Trim(sActivityFilter) & ") "
        ' ------------------------------------------------------------

        ' ----- Load Activity & Rejection Details --------------------
        strQry &= " UNION Select POTnA.POItemDtlRowID, POTnA.pRowID As POTnARowID, " & _
            " Convert(int,ISNULL(POTnA.ItemType,'')) As ItemTypeID, ISNULL(sys.MainDescr,'') As ItemTypeDescr, " & _
            " ISNULL(POTnA.MaterialID,'') As MaterialID, " & _
            " MaterialDescr = ISNULL(mm.ItemDescr,'') " & _
            "      + (Case When ISNULL(mm.ItemDescr,'') <> '' AND ISNULL(POTnA.AddOnInfo,'') <> '' Then ' [' Else '' End) " & _
            "      + (Case When ISNULL(POTnA.AddOnInfo,'') <> '' Then ISNULL(POTnA.AddOnInfo,'') Else '' End)  " & _
            "      + (Case When ISNULL(mm.ItemDescr,'') <> '' AND ISNULL(POTnA.AddOnInfo,'') <> '' Then ']' Else '' End), " & _
            " " & _
            " ISNULL(mm.CategoryID,'') As CategoryID, ISNULL(gdCatg.SubDescr,'') As CategoryDescr, " & _
            " ISNULL(POTnA.ActivityID,'') As ActivityID, ISNULL(gd.MainDescr,'') As TnADescr, " & _
            " " & _
            " ISNULL(gd.numVal3,0) As ActivityType, ISNULL(gd.numVal6,0) As ActivityStage, ISNULL(gd.chrVal2,'') As ColorConfig, " & _
            " POTnA.SubTeamMemberID, Convert(int, PoTnA.JointResponsibilityID) As JointResponsibilityID," & _
            " " & _
            " TR.StartTargetDate, TR.TargetDate, TR.StartActualDate, TR.ActualDate, TR.Remarks, TR.recStatus, TR.recDt, " & _
            " POTnA.PlanDt As PlanDate, ISNULL(POTnA.ProdQty,0) As ProdQty " & _
            " " & _
            " From (" & sViewTNA & ") TR " & _
            " Inner Join POTnA on POTnA.pRowID =  TR.POTnARowID " & _
            " Inner Join GenMst gd on gd.GenID='045' And gd.pGenRowID=POTnA.ActivityID " & _
            " Left Join sysData22 sys on sys.GenID = '03' And sys.MainID = POTnA.ItemType " & _
            " Left Join vwMaterialMst mm On mm.pRowID = POTnA.MaterialID " & _
            " Left join GenMst gdCatg on gdCatg.GenID='140' And gdCatg.pGenRowID=mm.CategoryID " & _
            " /* Left Join GenMst gdUnit on gdUnit.pGenRowID = mm.PurchUnitID */ " & _
            " WHERE POTnA.POItemDtlRowID IN (SELECT t._H_DtlID FROM (" & sView & ") t WHERE t._H_DtlID = POTnA.POItemDtlRowID) " & _
            "       AND POTnA.ActivityID IN (" & Trim(sActivityFilter) & ") "
        ' ------------------------------------------------------------

        strQry &= " Order By POItemDtlRowID, ActivityID, POTnARowID, recDt "
        ' ==============================================================================================

        Return strQry
    End Function

    Public Function GetAdditionalCriteria() As String
        Dim sSelQry, strValue, strValue1 As String
        sSelQry = ""
        If Val(arrParamString(23)) <> 49 Then
            sSelQry &= " AND " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
            sSelQry &= " AND ISNULL(POHdr.MRTeam,'') <> '' "
        End If

        ' -- PO Types --------------------------------------------
        If Val(arrParamString(22)) > 0 Then
            If Val(arrParamString(22)) < 20 Then
                sSelQry &= " And Convert(int, POHdr.POType) < 20 "
            Else
                sSelQry &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
            End If
        End If

        sSelQry &= " And Convert(int, POHdr.POType) < 50 "
        If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            sSelQry &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If
        ' -- End - PO Types --------------------------------------

        ' ------ Activity Filter ---------------------------------
        strValue = " POID.pRowID in (Select TnA.POItemDtlRowID From POTnA TnA " & _
            "   Where TnA.POItemDtlRowID = POID.pRowID ##WHERE##) "
        sSelQry &= MISReportFx.POFxn.GetActivityCriteriaFilter(arrParamString(20), strValue, Val(arrParamString(31)))
        ' ------ End Activity Filter ----------------------------

        ' -- Period ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate")))
                sSelQry &= " And POHdr." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), 1) & " " & _
                    " And DateAdd(d, -1, POHdr." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), 1) & " "

            Case 82, 87                 ' 82 - PI Sent ON; 87 - LC Receipt ON
                strValue = IIf(Val(arrParamString(24)) = 87, "LCReceivedON", "PISentON")
                sSelQry &= " And POHdr." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), 1) & " " & _
                    " And DateAdd(d, -1, POHdr." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), 1) & " "

            Case 11, 12, 13, 14, 15, 17, 18, 19
                If Val(arrParamString(24)) = 19 Then        ' 19 - Ship Date
                    strValue = "POIH.ShipDt"
                ElseIf Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                    strValue = "ISNULL(POIH.ShipTargetDt,POIH.ConfirmDelDt)"
                ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                    If blnShowCommercialInfo Then
                        strValue = "ISNULL(POIH.ETD,ISNULL(POIH.ExtendedDt,POIH.ConfirmDelDt))"
                    Else
                        strValue = "ISNULL(POIH.ETD,ISNULL(POIH.ExtendedDt,ISNULL(POIH.ShipTargetDt,POIH.ConfirmDelDt)))"
                    End If
                ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                    If blnShowCommercialInfo Then
                        strValue = "ISNULL(POIH.ExtendedDt,POIH.ConfirmDelDt)"
                    Else
                        strValue = "ISNULL(POIH.ExtendedDt,ISNULL(POIH.ShipTargetDt,POIH.ConfirmDelDt))"
                    End If
                ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                    strValue = "POIH.ExtendedDt"
                ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                    strValue = "POIH.ExFactory"
                ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                    strValue = "POIH.ConfirmDelDt"
                Else                                        ' 11 - Delivery Date
                    strValue = "POIH.DeliveryDt"
                End If
                sSelQry &= " And " & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), 1) & " " & _
                    "       And DateAdd(d, -1, " & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), 1) & " "

            Case 6, 7, 9                   ' 6 - TnA Start Date; 7 - TnA End Date; 7 - TnA Generation Date
                strValue = IIf(Val(arrParamString(24)) = 6, "StartDt", IIf(Val(arrParamString(24)) = 7, "EndDt", "TnAAddDt"))
                sSelQry &= " And POID." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), 1) & " " & _
                    "       And DateAdd(d, -1, POID." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), 1) & " "

            Case 16                     ' 16 - Shipment Planned for
                sSelQry &= " And POIH.pRowID in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                    "   Inner Join VesselHeader vsl on vsl.pRowID = vslItm.VesselHdrID " & _
                    "   Where vslItm.POItemHdrRowID = POIH.pRowID " & _
                    "       And vsl.ETD >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), 1) & " " & _
                    "       And DateAdd(d, -1, vsl.ETD) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), 1) & " " & _
                    "   ) "

            Case 26, 27, 29                    ' 26 - TnA Start Date; 27 - TnA End Date; 29 - TnA Generation Date
                strValue = IIf(Val(arrParamString(24)) = 26, "StartDt", IIf(Val(arrParamString(24)) = 27, "EndDt", "TnAAddDt"))
                sSelQry &= " And POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                    "   Where POItemDtl.POItemHdrID = POIH.pRowID " & _
                    "       And POItemDtl." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), 1) & " " & _
                    "       And DateAdd(d, -1, POItemDtl." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), 1) & " " & _
                    "   ) "

            Case 30, 31, 32, 33, 34, 50, 51, 52, 53                     ' Activity Target/Actual: 30/50 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
                strValue = "" : strValue1 = ""
                If Val(arrParamString(24)) < 50 Then
                    strValue = IIf(Val(arrParamString(31)) > 1, "ISNULL(POTnA.PlanDt,POTnA.EstimatedDt)", IIf(Val(arrParamString(31)) > 0, "POTnA.PlanDt", "POTnA.EstimatedDt"))
                    strValue1 &= " And POTnA.ActualDt is null " & IIf(Val(arrParamString(31)) = 1, " AND POTnA.PlanDt is not null ", "")
                Else
                    strValue = "ISNULL(POTnA.ActualDt,POTnA.StartActualDt)"
                End If

                If InStr("--30--50--", Val(arrParamString(24))) > 0 Then
                    strValue1 &= MISReportFx.FrontObject.GetMultiSelectionHelp("POTnA.ActivityID", arrParamString(111))
                ElseIf InStr("--31--51--", Val(arrParamString(24))) > 0 Then
                    strValue1 &= " And POTnA.ActivityID = 'SYS0000001' "
                ElseIf InStr("--32--52--", Val(arrParamString(24))) > 0 Then
                    strValue1 &= " And POTnA.ActivityID = 'SYS0000002' "
                ElseIf InStr("--33--53--", Val(arrParamString(24))) > 0 Then
                    strValue1 &= " And POTnA.ActivityID = 'SYS0000003' "
                End If

                sSelQry &= " And POID.pRowID in (Select POTnA.POItemDtlRowID From POTnA " & _
                    "   Where POTnA.POItemDtlRowID = POID.pRowID " & _
                    "       And " & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), 1) & " " & _
                    "       And DateAdd(d, -1, " & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), 1) & " " & _
                    "       " & strValue1 & " " & _
                    "   ) "
            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period ----------------------------------------

        ' -- Order Type ------------------------------------------
        If Val(arrParamString(25)) > 0 Then sSelQry &= " and POHdr.OrderType = " & (Val(arrParamString(25)) - 1) & " "
        ' -- End - Order Type ------------------------------------

        ' -- Order Status ----------------------------------------
        Select Case Val(arrParamString(26))
            Case 0                  ' 0 - Open
                sSelQry &= " And Convert(int,POHdr.Status) in (0,20,70) And Convert(int,POIH.Status) in (0,20)  "
            Case 20                 ' 20 - Hold
                sSelQry &= " And ( ( Convert(int,POHdr.Status) in (20) And ISNULL(POIH.Status,0) in (0,20) ) Or ( Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POIH.Status,0) = 20) ) "
            Case 10                 ' 10 - Pending to Approve
                If IsPOApprovalEnabled Then sSelQry &= " And ( Convert(int,POHdr.Status) in (0) And ISNULL(POIH.Status,0) in (0,20) ) "
            Case 70                 ' 70 - Approved
                If IsPOApprovalEnabled Then sSelQry &= " And ( Convert(int,POHdr.Status) in (70) And ISNULL(POIH.Status,0) in (0,20) ) "

            Case 50                  ' 50 - Cancelled
                sSelQry &= " And ((POHdr.Status = '50' And ISNULL(POIH.Status,0) <> 65) Or ISNULL(POIH.Status,0) = 50) "
            Case 65                  ' 65 - Closed
                sSelQry &= " And ( (POHdr.Status = '65' And ISNULL(POIH.Status,0) <> 50) Or ISNULL(POIH.Status,0) = 65) "

            Case 97                  ' 97 - Open POos
                sSelQry &= " And Convert(int,POHdr.Status) in (0,20,70) AND ISNULL(POIH.Status,0) in (0,20) AND ISNULL(POIH.Qty,0) > ISNULL(POIH.ShippedQty,0) "
            Case 98                  ' 98 - Business (Open, Shipped, Hold), i.e., Shipped + Balance to Ship > 0
                sSelQry &= " And ( ISNULL(POIH.ShippedQty,0) > 0 " & _
                    "                   Or ( " & _
                    "                           Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POIH.Status,0) in (0,20) " & _
                    "                               And ISNULL(POIH.Qty,0) >= ISNULL(POIH.ShippedQty,0) " & _
                    "                       ) " & _
                    "           ) "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Order Status ----------------------------------

        ' -- Ship Status -----------------------------------------
        Select Case Val(arrParamString(27))
            Case 1                      ' 1 - Not Shipped
                sSelQry &= " And ISNULL(POIH.ShippedQty,0) <= 0 "

            Case 2                      ' 2 - Shipment Started
                sSelQry &= " And (ISNULL(POIH.ShippedQty,0) > 0) "

            Case 3                      ' 3 - Part Shipped
                sSelQry &= " And ( Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POIH.Status,0) in (0,20) ) " & _
                    " And ISNULL(POIH.ShippedQty,0) > 0 And ISNULL(POIH.ShippedQty,0) < ISNULL(POIH.Qty,0) "

            Case 4                      ' 4 - Balance to Ship
                sSelQry &= " And ( Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POIH.Status,0) in (0,20) ) " & _
                    " And ISNULL(POIH.ShippedQty,0) < ISNULL(POIH.Qty,0) "

            Case 7                      ' 7 - Short Shipped
                sSelQry &= " And ( Convert(int,POHdr.Status) in (50,65) Or ISNULL(POIH.Status,0) in (50,65) ) " & _
                    " And ISNULL(POIH.ShippedQty,0) > 0 And ISNULL(POIH.ShippedQty,0) < ISNULL(POIH.Qty,0) "

            Case 9                      ' 9 - Fully Shipped
                sSelQry &= " And (ISNULL(POIH.ShippedQty,0) > 0) And (ISNULL(POIH.ShippedQty,0) >= ISNULL(POIH.Qty,0) Or (ISNULL(POIH.ShippedQty,0) > 0 And ( Convert(int,POHdr.Status) in (50,65) Or ISNULL(POIH.Status,0) in (50,65) ) ) ) "
            Case Else                   ' ALL
                ' DO Nothing
        End Select
        ' -- End - Ship Status -----------------------------------

        ' -- Order Action ----------------------------------------
        Select Case Val(arrParamString(23))
            Case 81, 82                 ' 81 - PI Not Sent; 82 - PI Sent
                sSelQry &= " And POHdr.PISentOn is " & IIf(Val(arrParamString(23)) = 82, "not", "") & " Null "
            Case 86, 87                 ' 86 - LC not Received; 87 - LC Received
                sSelQry &= " And POHdr.LCReceivedOn is " & IIf(Val(arrParamString(23)) = 87, "not", "") & " Null "
            Case 85                     ' 85 - PI Sent, but LC not Received
                sSelQry &= " AND ISNULL(POHdr.LCNotRequired,0) < 1 AND POHdr.PISentOn IS NOT NULL AND POHdr.LCReceivedOn IS NULL "

            Case 80        ' 80 - Less Shipment Days Allowed
                sSelQry &= "  AND ISNULL(DateDiff(d, POID.StartDt, POID.EndDt),0) > 0 AND ISNULL(DateDiff(d, POID.StartDt, POID.EndDt),0) < ISNULL(TnAMst.CalenderDays,0) "

            Case 49        ' Pending to Allocate
                sSelQry &= " And POHdr.MRTeam is null "

            Case 41, 42              ' 41 - T & A not made; 42 - Me as Owner
                sSelQry &= " And POID.pRowID not in (Select POTnA.POItemDtlRowID From POTnA " & _
                    "                   Where POTnA.POItemDtlRowID = POID.pRowID) "
                If Val(arrParamString(23)) = 42 Then sSelQry &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(Val(MISReportFx.CommonFxn.Company.Company.Item("POTnAOwner")), , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "

            Case 44                  ' 44 - POs not Confirmed
                sSelQry &= " And POIH.ConfirmDelDt is Null "

            Case 36, 37              ' 36 - T&A is planned beyond End Date; 37 - T&A is planned beyond Latest Delivery Date
                strValue = IIf(Val(arrParamString(23)) = 37, "ISNULL(POIH.ExtendedDt,POIH.ConfirmDelDt)", "POID.EndDt")
                sSelQry &= " And POID.pRowID not in (Select POTnA.POItemDtlRowID From POTnA " & _
                    "                   Where POTnA.POItemDtlRowID = POID.pRowID" & _
                    "                       AND POTnA.PlanDt is not null AND DATEDIFF(dd, " & strValue & ", POTnA.PlanDt) > 0 " & _
                    "                   ) "

            Case 46, 47              ' 46 - POs having Material missing; 47 -POs having Less Material defined
                strValue = " (Select Count(*) From ItemCostsheet itmBOM Where itmBOM.ItemID = I2.pRowID And itmBOM.ComponentType = 1) "
                If Val(arrParamString(23)) = 47 Then
                    sSelQry &= " And " & strValue & " < ISNULL(GenProd.numVal5,0) "
                Else
                    sSelQry &= " And " & strValue & " < 1 "
                End If

            Case 51, 52, 53, 56                     ' 50 - Any Activity; 51 - Inline; 52 - Mid; 53 - Final; 56 - Activity Not done
                If InStr("--31--51--", Val(arrParamString(23))) > 0 Then
                    strValue1 = " And POTnA.ActivityID = 'SYS0000001' "
                ElseIf InStr("--32--52--", Val(arrParamString(23))) > 0 Then
                    strValue1 = " And POTnA.ActivityID = 'SYS0000002' "
                ElseIf InStr("--33--53--", Val(arrParamString(23))) > 0 Then
                    strValue1 = " And POTnA.ActivityID = 'SYS0000003' "
                Else
                    strValue1 = ""
                End If

                sSelQry &= " And POID.pRowID in (Select POTnA.POItemDtlRowID From POTnA " & _
                    "   Where POTnA.POItemDtlRowID = POID.pRowID " & _
                    "       And POTnA.ActualDt is null " & _
                    "       " & strValue1 & " " & _
                    "   ) "

            Case 31, 32                     ' 31 - Comments Unread, 32- Have Comments
                strValue = " Select cp1.pRowID, cp1.ContextType, cp1.ContextID " & _
                    " From Comment cp1 " & _
                    " Where cp1.ContextType = '51' " & _
                    " UNION " & _
                    " Select cp2.pRowID, cp2.ContextType, POItemHdr.POID as ContextID " & _
                    " From Comment cp2 " & _
                    " Inner Join POItemHdr on POItemHdr.pRowID = cp2.ContextID " & _
                    " Where cp2.ContextType = '52' " & _
                    " UNION " & _
                    " Select cp3.pRowID, cp3.ContextType, POItemHdr.POID as ContextID " & _
                    " From Comment cp3 " & _
                    " Inner Join POTnA on POTnA.pRowID = cp3.ContextID " & _
                    " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                    " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    " Where cp3.ContextType = '41' "

                sSelQry &= " And (Select Count(*) from (" & strValue & ") c1 " & _
                    "               Where c1.ContextID = POHdr.pRowID "
                If Val(arrParamString(23)) = 31 Then
                    sSelQry &= " /* Comment Not Read by User */ " & _
                        " And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                        "                           Where cl1.CommentHdrID = c1.pRowID " & _
                        "                               And cl1.recUser = '" & MISReportFx.UserID & "') " & _
                        " /* Comment have No Attention or Me as Attention */ " & _
                        " And ( " & _
                        " 	        ( c1.pRowID not in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID) ) " & _
                        "       OR " & _
                        " 	        ( c1.pRowID in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID And ca1.UserID = '" & MISReportFx.UserID & "') ) " & _
                        "      ) "
                End If
                sSelQry &= "           ) > 0 "

            Case 60, 65                               ' 60 - PO Ready for Invoicing, 65 - Final Inspection Done, yet not shipped    
                sSelQry &= " And POIH.pRowID in (Select tbl.POItemHdrID " & _
                    "           From (" & MISReportFx.POFxn.GetShippablePOView(False, True) & ") tbl " & _
                    "           Where  tbl.POItemHdrID = POIH.pRowID) "
                If Val(arrParamString(23)) = 65 Then sSelQry &= " AND POIH.ShipDt IS NULL "

            Case 61, 62, 63, 66                    ' 61 - Invoice not made; 62 - Invoice made, but MR Approval pending; 63 - Invoice not Ready; 66 - Invoice Ready, but not Loaded
                strValue = "" : strValue1 = ""
                If Val(arrParamString(23)) = 62 Then            ' 62 - Invoice made, but MR Approval pending
                    strValue = " And inv.MRApproval is null "
                ElseIf Val(arrParamString(23)) = 63 Then        ' 63 - Invoice not Ready
                    strValue = " And invH.Status <> '20' "
                ElseIf Val(arrParamString(23)) = 66 Then        ' 66 - Invoice Ready, but not Loaded 
                    strValue = " And invH.Status = '20' And invH.AWBNo is null "
                End If
                sSelQry &= " And POIH.pRowID " & IIf(Val(arrParamString(23)) = 61, "not", "") & " in " & _
                    "           ( Select inv.POItemHdrID From InvoicePODtl inv " & _
                    "                   Inner Join InvoiceHdr invH on invH.pRowID = inv.InvHdrID And InvH.Status <> '50' " & _
                    "                   Where inv.POItemHdrID = POIH.pRowID " & strValue & " " & _
                    "           ) "

            Case 71, 79             ' 71 - Invoice Loaded, but not Shipped; 79 - Invoice Shipped
                sSelQry &= " And POIH.pRowID in " & _
                    "           ( Select inv.POItemHdrID From InvoicePODtl inv " & _
                    "                   Inner Join InvoiceHdr invH on invH.pRowID = inv.InvHdrID And InvH.Status = '20' " & _
                    "                   Inner Join VesselAWBDtl awb on awb.pRowID = invH.AWBNo " & _
                    "                   Inner Join VesselHeader vsl on vsl.pRowID = awb.VesselHdrID " & _
                    "                   Where inv.POItemHdrID = POIH.pRowID " & _
                    "                       And vsl.ActETD is " & IIf(Val(arrParamString(23)) = 79, "not", "") & " null   " & _
                    "           ) "

            Case 78        ' 78 - Intial Consolidation not done
                sSelQry &= " And POIH.pRowID not in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                    "                   Where vslItm.POItemHdrRowID = POIH.pRowID) "
            Case 90, 91, 92, 93, 94, 95        ' T & A Can Not Generate (90 - All; 91 - Team(s) is missing; 92 - ConfirmDelDt is missing; 93 - ExFactory is missing; 94 - Production Route is missing; 95 - Material is missing )
                sSelQry &= " AND ISNULL(dbo.GetPOTnAMessage(POID.pRowID, " & (Val(arrParamString(23)) - 90) & "),'') <> '' "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Order Status ----------------------------------

        ' -- PO Level --------------------------------------------
        If Trim(arrParamString(28)) <> "" Then
            sSelQry &= " And POHdr.POLevelID = '" & Trim(arrParamString(28)) & "' "
        End If
        ' -- End - PO Level --------------------------------------

        '' -- Project Name-----------------------------------------
        'If Trim(arrParamString(34)) <> "" Then
        '    sSelQry &= " And POHdr.ProjectName = '" & Trim(arrParamString(34)) & "' "
        'End If
        '' -- End - Project Name------------------------------------

        ' -- Color Code  --------------------------------------------
        If Val(arrParamString(29)) > 0 Then sSelQry &= " And POHdr.ColorID = " & (Val(arrParamString(29)) - 1) & " "
        ' -- End - Color Code --------------------------------------

        ' -- Search ----------------------------------------------
        If Trim(arrParamString(46)) <> "" Then
            strValue = Trim(arrParamString(46))
            Select Case Val(arrParamString(30))
                Case 11             ' 11 - PO
                    sSelQry &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(POHdr.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.pRowID like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenCVen.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenCVen.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPayVen.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPayVen.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "

                Case 12             ' 12 - Customer
                    sSelQry &= " And (ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(AssoBuy.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenDept.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "

                Case 13             ' 13 - Vendor
                    sSelQry &= " And (ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(Mer.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "

                Case 14             ' 14 - Team
                    sSelQry &= " And (ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "

                Case 16             ' 16 - Company
                    sSelQry &= " And (ISNULL(co.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' ) "

                Case 21             ' 21 - Item
                    sSelQry &= " And ( POIH.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POIH.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POIH.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POIH.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POIH.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POIH.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(I1.ItemNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(I1.ItemNo,'') like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or ISNULL(I1.ItemDescr,'') like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or ISNULL(gdHdrClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or I2.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or I2.ItemNo like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or I2.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(gdDtlClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenProd.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenProdSubCatg.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenProdCatg.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "

                Case 22             ' 22 - Voyage
                    sSelQry &= " And ( POIH.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortL.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortL.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortD.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortD.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "

                Case 24             ' 24 - Packing
                    sSelQry &= " And ( lTrim(RTrim(lTrim(RTrim(ISNULL(POIH.BarCodeCaption,''))) +' '+ lTrim(RTrim(ISNULL(POIH.UPCNo,''))))) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.CBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.Weight,0),12,3))) +' '+ (Case ISNULL(POIH.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case LTRIM(RTRIM(ISNULL(POIH.OPDescr,''))) When '' Then '' Else Substring(ISNULL(POIH.OPDescr,''),3,100) +' '+ (Case Substring(ISNULL(POIH.OPDescr,''),1,1) When '1' Then 'cm' Else 'inches' End) End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.OPCBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.OPCBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.OPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.OPWt,0),12,3))) +' '+ (Case ISNULL(POIH.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or lTrim(RTrim(ISNULL(POIH.MstPackBarcode,''))) +' '+ lTrim(RTrim(ISNULL(POIH.MstPackBarcodeValue,''))) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(POIH.IPDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.IPCBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.IPCBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.IPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.IPWt,0),12,3))) +' '+ (Case ISNULL(POIH.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "


                Case Else           ' ALL
                    sSelQry &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(POHdr.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.pRowID like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenCVen.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenCVen.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPayVen.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPayVen.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " " & _
                        " Or POIH.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POIH.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POIH.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POIH.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POIH.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POIH.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(I1.ItemNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(I1.ItemNo,'') like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or ISNULL(I1.ItemDescr,'') like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or ISNULL(gdHdrClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or I2.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or I2.ItemNo like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or I2.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(gdDtlClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenProd.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenProdSubCatg.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenProdCatg.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " " & _
                        " Or POIH.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortL.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortL.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortD.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortD.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " " & _
                        " Or lTrim(RTrim(lTrim(RTrim(ISNULL(POIH.BarCodeCaption,''))) +' '+ lTrim(RTrim(ISNULL(POIH.UPCNo,''))))) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.CBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.Weight,0),12,3))) +' '+ (Case ISNULL(POIH.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case LTRIM(RTRIM(ISNULL(POIH.OPDescr,''))) When '' Then '' Else Substring(ISNULL(POIH.OPDescr,''),3,100) +' '+ (Case Substring(ISNULL(POIH.OPDescr,''),1,1) When '1' Then 'cm' Else 'inches' End) End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.OPCBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.OPCBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.OPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.OPWt,0),12,3))) +' '+ (Case ISNULL(POIH.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or lTrim(RTrim(ISNULL(POIH.MstPackBarcode,''))) +' '+ lTrim(RTrim(ISNULL(POIH.MstPackBarcodeValue,''))) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(POIH.IPDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.IPCBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.IPCBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.IPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.IPWt,0),12,3))) +' '+ (Case ISNULL(POIH.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "
            End Select
        End If
        ' -- End - Search ----------------------------------------

        ' -- Item - New / Repeat ---------------------------------
        If Val(arrParamString(32)) > 0 Then
            sSelQry &= " And (Case When POIH.ItemRepeat is not null Then POIH.ItemRepeat Else dbo.IsSKURepeat(POIH.pRowID) End) " & IIf(Val(arrParamString(32)) = 1, " < 1", " > 0") & " "
        End If
        ' -- End - Item - New / Repeat ---------------------------

        ' -- Item Visibility -------------------------------------
        If Val(arrParamString(33)) > 0 Then sSelQry &= " And ISNULL(POIH.HotStatus,0) =  " & (Val(arrParamString(33)) - 1) & " "
        ' -- End - Item Visibility -------------------------------

        ' -- Day Slab --------------------------------------------
        ' If Trim(arrParamString(58)) <> "" Then sSelQry &= POTracking217_DaySlabFilter()
        ' -- End - Daye Slab -------------------------------------

        ' -- Selection Criteria ----------------------------------
        ' Customer; Buyer; Department; Customer Country
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", Trim(arrParamString(81)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", Trim(arrParamString(83)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", Trim(arrParamString(84)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01'  ##WHERE## )")


        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", Trim(arrParamString(82)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", Trim(arrParamString(86)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", Trim(arrParamString(88)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")

        ' Product Category
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("GenProdSubCatg.chrVal1", Trim(arrParamString(89)))

        ' Product Sub Category
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("GenProd.chrVal3", Trim(arrParamString(90)))

        ' Product
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("I2.ProdID", Trim(arrParamString(91)))

        ' Team; MR; QR; LR; QPA
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", Trim(arrParamString(92)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", Trim(arrParamString(93)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", Trim(arrParamString(94)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", Trim(arrParamString(95)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", Trim(arrParamString(96)))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", Trim(arrParamString(97)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", Trim(arrParamString(98)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", Trim(arrParamString(99)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", Trim(arrParamString(100)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", Trim(arrParamString(101)))

        ' Base Material Category      
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", Trim(arrParamString(102)), "POID.ItemID in (Select im.ItemID From vwItemMstMaterials im " & _
            " Inner Join MaterialMst mm On mm.pRowID = im.MaterialID " & _
            " Where im.ItemID = POID.ItemID ##WHERE## )")

        ' Base Material    
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("im.MaterialID", Trim(arrParamString(103)), "POID.ItemID in (Select im.ItemID From vwItemMstMaterials im " & _
            " Where im.ItemID = POID.ItemID ##WHERE## )")

        ' Production Route
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("I2.TnAID", Trim(arrParamString(104)))

        ' Composition
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("I2.ComposID", Trim(arrParamString(105)))

        ' Quota Category
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("I2.QCatgID", Trim(arrParamString(106)))

        ' Ship Via; Port of Loading; Port of Discharge
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POIH.ShipModeID", Trim(arrParamString(107)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POIH.PortOfLoadingID", Trim(arrParamString(108)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POIH.PortOfDischargeID", Trim(arrParamString(109)))

        ' Project Name
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", Trim(arrParamString(110)))

        ' Activity
        strValue = " POID.pRowID in (Select TnA.POItemDtlRowID From POTnA TnA " & _
            " WHERE TnA.POItemDtlRowID = POID.pRowID ##WHERE##) "
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("TnA.ActivityID", arrParamString(111), strValue)

        ' Team Coordinator
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("Team.CoUserID", arrParamString(112))

        ' Theme
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("I2.ThemeID", Trim(arrParamString(113)))

        ' Size Group
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ISNULL(POIH.SizeGroupID, I2.SizeGroupID)", Trim(arrParamString(114)))

        ' Responsibility
        strValue = " POID.pRowID in (SELECT TnA.POItemDtlRowID FROM POTnA TnA " & _
            " INNER JOIN SubTeamHeader res ON res.pRowID = TnA.SubTeamID " & _
            " WHERE TnA.POItemDtlRowID = POID.pRowID ##WHERE##) "
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("res.HeadUserID", Trim(arrParamString(115)), strValue)

        ' Season + Part
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ISNULL(POHdr.SeasonID, I2.SeasonID) + ')SI(' + ISNULL(I2.IntroCode2,'')", Trim(arrParamString(116)))
        ' -- End - Selection Criteria ----------------------------
        ' == End - Advance Search ======================================================================
        Return sSelQry
    End Function
#End Region

End Class
