Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class VendorEvaluation
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtCol, dtRating, dtWeightage As DataTable
    Public CommonFxn As CommonLayer.Common

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(3), strXValue(3), strXValueIDs(3), strXValueIdx(3), strXValueSelIdx(3) As String
    Private strJoinON, strRowDataString, strYValueDivisor, strAddOnWhere, strSpecialSelCriteria, strColumnCaptionForValue, strRepCurrSymbol, strValueFormat, strValue As String
    Private intBusinessTarget, intReportLevel, intTopN, intOnTimeOn As Integer
    Private dtDate1, dtDate2 As Date
    Private blnPrintDetail, bShowPage, blnShowShipmentCount, blnShowInspBuyer, blnShowInspVendor, blnOnTimeShipment As Boolean
    Dim dblWeightage_OnTime, dblWeightage_Claim, dblWeightage_Quality, dblWeightage_Social, dblWeightage_Environment As Double
    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep
        MISReportFx.blnHeaderFreeze = True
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
        strYValueDivisor = "1"
        strSpecialSelCriteria = ""
        dtDate1 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(5), MISReportFx.DateFormat)
        dtDate2 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(6), MISReportFx.DateFormat)
        bShowPage = Val(arrParamString(61)) > 0
        intOnTimeOn = Val(arrParamString(39))
        ' ------------------------------------------------------------

        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------------
        strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------------

        MISReportFx.ReportName &= " For the Period " & dtDate1.ToString("dd-MMM-yyyy") & " to " & dtDate2.ToString("dd-MMM-yyyy") & _
            GetCaption()

        ' =========================================================================================================
    End Sub

    Public Sub GenerateMISReport()
        Dim strQry, strValue As String
        Dim ShipmentBreakUp As Boolean = False
        If (Val(arrParamString(62)) = 1 OrElse Val(arrParamString(23)) > 0) Then
            ShipmentBreakUp = True
        End If
        blnShowInspBuyer = Val(arrParamString(63)) > 0
        blnShowInspVendor = Val(arrParamString(64)) > 0
        blnOnTimeShipment = Val(arrParamString(65)) > 0

        blnShowShipmentCount = MISReportFx.RepID = "MIS088" AndAlso Val(arrParamString(21)) = 65 AndAlso Val(arrParamString(30)) = 15 AndAlso intTopN = 0
        If Val(arrParamString(30)) = 15 Then    'Value in $ with Shipment Count
            arrParamString(30) = "0"    ' Value in $
        End If

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' ---- Build Query ----------------------------------------------       
        strQry = GeneratePOPeriodicComparisonQuery(ShipmentBreakUp)
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)
            If (ds.Tables.Count > 1) Then dtCol = ds.Tables(1)
            dtRating = New DataTable()
            If (ds.Tables.Count > 2) Then dtRating = ds.Tables(2)
            dtWeightage = New DataTable()
            If (ds.Tables.Count > 3) Then dtWeightage = ds.Tables(3)
        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        If dtTemp.Rows.Count < 1 Then
            'Common Funtion Define in MISReports.vb------------------------------------By Deepak 27Nov 2014

            'If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "<table width='100%' >")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='50%' align='right' valign='middle' >")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "<img src='../sysImages/frown.gif' alt='No Records Found'/>")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='50%' align='left' valign='middle' >")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "<abbr class='questext2Big Bold'>&nbsp;&nbsp;No Records Found.</abbr>")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            'End If

            'Common Funtion Define in MISReports.vb------------------------------------By Deepak 27Nov 2014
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
        GeneratePOGrowthComparisonReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Format Report - Vendor Evaluation - 090"
    Private Sub GeneratePOGrowthComparisonReport(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intGroup2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strDrillAnchor, strAnchor, strGroupString As String

        Dim dblPOValue, dblLPOValue, dblCShipValue, dblVariance, dblPageChange, dblPage, dblVal, dblOverallPage As Double

        Dim dblShipCount, dblT1ShipCount, dblT2ShipCount, dblGShipCount, dblOnTimeCount, dblT1OnTimeCount, dblT2OnTimeCount, dblGOnTimeCount As Double
        Dim dblInspCount, dblT1InspCount, dblT2InspCount, dblGInspCount As Double
        Dim dblOnTimeInspVendorCount, dblT1OnTimeInspVendorCount, dblT2OnTimeInspVendorCount, dblGOnTimeInspVendorCount As Double
        Dim dblOnTimeInspBuyerCount, dblT1OnTimeInspBuyerCount, dblT2OnTimeInspBuyerCount, dblGOnTimeInspBuyerCount As Double

        Dim dblSKUCount, dblLSKUCount, dblCSKUCount As Double
        Dim dblPOCount, dblLPOCount, dblCPOCount As Double
        Dim dblQty, dblLQty, dblCQty As Double

        Dim dblT2POValue, dblT2LPOValue, dblT2CPOValue As Double
        Dim dblT2SKUCount, dblT2LSKUCount, dblT2CSKUCount As Double
        Dim dblT2POCount, dblT2LPOCount, dblT2CPOCount As Double
        Dim dblT2Qty, dblT2LQty, dblT2CQty As Double

        Dim dblT1POValue, dblT1LPOValue, dblT1CPOValue As Double
        Dim dblT1SKUCount, dblT1LSKUCount, dblT1CSKUCount As Double
        Dim dblT1POCount, dblT1LPOCount, dblT1CPOCount As Double
        Dim dblT1Qty, dblT1LQty, dblT1CQty As Double

        Dim dblGPOValue, dblGLPOValue, dblGCPOValue As Double
        Dim dblGSKUCount, dblGLSKUCount, dblGCSKUCount As Double
        Dim dblGPOCount, dblGLPOCount, dblGCPOCount As Double
        Dim dblGQty, dblGLQty, dblGCQty As Double

        Dim dblQualityMarks, dblT1QualityMarks, dblT2QualityMarks, dblGQualityMarks
        Dim dblQualityAuditCount, dblT1QualityAuditCount, dblT2QualityAuditCount, dblGQualityAuditCount

        Dim dblSocialMarks, dblT1SocialMarks, dblT2SocialMarks, dblGSocialMarks
        Dim dblSocialAuditCount, dblT1SocialAuditCount, dblT2SocialAuditCount, dblGSocialAuditCount

        Dim dblEnvMarks, dblT1EnvMarks, dblT2EnvMarks, dblGEnvMarks
        Dim dblEnvAuditCount, dblT1EnvAuditCount, dblT2EnvAuditCount, dblGEnvAuditCount

        Dim dblClaimMarks, dblT1ClaimMarks, dblT2ClaimMarks, dblGClaimMarks As Double
        Dim dblClaimAuditCount, dblT1ClaimAuditCount, dblT2ClaimAuditCount, dblGClaimAuditCount As Double

        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        '----------------------------------------------------------

        LoadWeightage()
        FormatReportColumn090(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0

        dblGCPOValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue3)", "1=1")
        dblGPOValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue2)", "1=1")
        dblGLPOValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue1)", "1=1")

        dblGCQty = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(Qty3)", "1=1")
        dblGQty = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(Qty2)", "1=1")
        dblGLQty = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(Qty1)", "1=1")

        dblGCSKUCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ItemCount3)", "1=1")
        dblGSKUCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ItemCount2)", "1=1")
        dblGLSKUCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ItemCount1)", "1=1")

        dblGCPOCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(POCount3)", "1=1")
        dblGPOCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(POCount2)", "1=1")
        dblGLPOCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(POCount1)", "1=1")

        dblGShipCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ShipCount)", "1=1")
        dblGOnTimeCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(OnTimeCount)", "1=1")

        dblGInspCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(InspCount)", "1=1")
        dblGOnTimeInspBuyerCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(InspCountBuyer)", "1=1")
        dblGOnTimeInspVendorCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(InspCountVendor)", "1=1")

        dblGQualityMarks = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(QualityMarksObtained)", "")
        dblGQualityAuditCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(QualityAuditCount)", "")

        dblGSocialMarks = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(SocialMarksObtained)", "")
        dblGSocialAuditCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(SocialAuditCount)", "")

        dblGEnvMarks = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(EnvironmentMarksObtained)", "")
        dblGEnvAuditCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(EnvironmentAuditCount)", "")

        dblGClaimMarks = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ClaimMarksObtained)", "")
        dblGClaimAuditCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ClaimAuditCount)", "")

        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False

            intT1Count = 0

            dblT1CPOValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue3)", "GroupID1 = '" & strGroupID1 & "' ")
            dblT1POValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue2)", "GroupID1 = '" & strGroupID1 & "' ")
            dblT1LPOValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue1)", "GroupID1 = '" & strGroupID1 & "' ")

            dblT1CQty = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(Qty3)", "GroupID1 = '" & strGroupID1 & "' ")
            dblT1Qty = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(Qty2)", "GroupID1 = '" & strGroupID1 & "' ")
            dblT1LQty = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(Qty1)", "GroupID1 = '" & strGroupID1 & "' ")

            dblT1CSKUCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ItemCount3)", "GroupID1 = '" & strGroupID1 & "' ")
            dblT1SKUCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ItemCount2)", "GroupID1 = '" & strGroupID1 & "' ")
            dblT1LSKUCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ItemCount1)", "GroupID1 = '" & strGroupID1 & "' ")

            dblT1CPOCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(POCount3)", "GroupID1 = '" & strGroupID1 & "' ")
            dblT1POCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(POCount2)", "GroupID1 = '" & strGroupID1 & "' ")
            dblT1LPOCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(POCount1)", "GroupID1 = '" & strGroupID1 & "' ")

            dblT1ShipCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ShipCount)", "GroupID1 = '" & strGroupID1 & "' ")
            dblT1OnTimeCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(OnTimeCount)", "GroupID1 = '" & strGroupID1 & "' ")

            dblT1InspCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(InspCount)", "GroupID1 = '" & strGroupID1 & "' ")
            dblT1OnTimeInspBuyerCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(InspCountBuyer)", "GroupID1 = '" & strGroupID1 & "' ")
            dblT1OnTimeInspVendorCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(InspCountVendor)", "GroupID1 = '" & strGroupID1 & "' ")

            dblT1QualityMarks = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(QualityMarksObtained)", "GroupID1 = '" & strGroupID1 & "' ")
            dblT1QualityAuditCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(QualityAuditCount)", "GroupID1 = '" & strGroupID1 & "' ")

            dblT1SocialMarks = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(SocialMarksObtained)", "GroupID1 = '" & strGroupID1 & "' ")
            dblT1SocialAuditCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(SocialAuditCount)", "GroupID1 = '" & strGroupID1 & "' ")

            dblT1EnvMarks = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(EnvironmentMarksObtained)", "GroupID1 = '" & strGroupID1 & "' ")
            dblT1EnvAuditCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(EnvironmentAuditCount)", "GroupID1 = '" & strGroupID1 & "' ")

            dblT1ClaimMarks = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ClaimMarksObtained)", "GroupID1 = '" & strGroupID1 & "' ")
            dblT1ClaimAuditCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ClaimAuditCount)", "GroupID1 = '" & strGroupID1 & "' ")

            intGroup2Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "'").Length

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False

                intT2Count = 0

                dblT2CPOValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue3)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                dblT2POValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue2)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                dblT2LPOValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue1)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")

                dblT2CQty = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(Qty3)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                dblT2Qty = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(Qty2)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                dblT2LQty = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(Qty1)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")

                dblT2CSKUCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ItemCount3)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                dblT2SKUCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ItemCount2)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                dblT2LSKUCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ItemCount1)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")

                dblT2CPOCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(POCount3)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                dblT2POCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(POCount2)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                dblT2LPOCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(POCount1)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")

                dblT2ShipCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ShipCount)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                dblT2OnTimeCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(OnTimeCount)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")

                dblT2InspCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(InspCount)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                dblT2OnTimeInspBuyerCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(InspCountBuyer)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                dblT2OnTimeInspVendorCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(InspCountVendor)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")

                dblT2QualityMarks = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(QualityMarksObtained)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                dblT2QualityAuditCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(QualityAuditCount)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")

                dblT2SocialMarks = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(SocialMarksObtained)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                dblT2SocialAuditCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(SocialAuditCount)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")

                dblT2EnvMarks = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(EnvironmentMarksObtained)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                dblT2EnvAuditCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(EnvironmentAuditCount)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")

                dblT2ClaimMarks = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ClaimMarksObtained)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                dblT2ClaimAuditCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ClaimAuditCount)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")

                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))

                    ' ---- Get Values into Variables ------------------------------------------
                    dblCShipValue = dtTemp.Rows(i).Item("YValue3")
                    dblPOValue = dtTemp.Rows(i).Item("YValue2")
                    dblLPOValue = dtTemp.Rows(i).Item("YValue1")

                    dblCQty = dtTemp.Rows(i).Item("Qty3")
                    dblQty = dtTemp.Rows(i).Item("Qty2")
                    dblLQty = dtTemp.Rows(i).Item("Qty1")

                    dblCSKUCount = dtTemp.Rows(i).Item("ItemCount3")
                    dblSKUCount = dtTemp.Rows(i).Item("ItemCount2")
                    dblLSKUCount = dtTemp.Rows(i).Item("ItemCount1")

                    dblCPOCount = dtTemp.Rows(i).Item("POCount3")
                    dblPOCount = dtTemp.Rows(i).Item("POCount2")
                    dblLPOCount = dtTemp.Rows(i).Item("POCount1")

                    dblShipCount = dtTemp.Rows(i).Item("ShipCount")
                    dblOnTimeCount = dtTemp.Rows(i).Item("OnTimeCount")

                    dblInspCount = dtTemp.Rows(i).Item("InspCount")
                    dblOnTimeInspBuyerCount = Math.Min(Val(dtTemp.Rows(i).Item("InspCountBuyer")), dblInspCount)
                    dblOnTimeInspVendorCount = Math.Min(Val(dtTemp.Rows(i).Item("InspCountVendor")), dblInspCount)

                    dblQualityMarks = dtTemp.Rows(i).Item("QualityMarksObtained")
                    dblQualityAuditCount = dtTemp.Rows(i).Item("QualityAuditCount")

                    dblSocialMarks = dtTemp.Rows(i).Item("SocialMarksObtained")
                    dblSocialAuditCount = dtTemp.Rows(i).Item("SocialAuditCount")

                    dblEnvMarks = dtTemp.Rows(i).Item("EnvironmentMarksObtained")
                    dblEnvAuditCount = dtTemp.Rows(i).Item("EnvironmentAuditCount")

                    dblClaimMarks = dtTemp.Rows(i).Item("ClaimMarksObtained")
                    dblClaimAuditCount = dtTemp.Rows(i).Item("ClaimAuditCount")
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")

                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='" & (27 + IIf(blnShowInspBuyer, 1, 0) + IIf(blnShowInspVendor, 1, 0) + IIf(blnOnTimeShipment, 1, 0)).ToString() & "' valign='top' class='BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;</td>")

                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>" & Trim(strGroupName2) & "</td>")

                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='" & (27 + IIf(blnShowInspBuyer, 1, 0) + IIf(blnShowInspVendor, 1, 0) + IIf(blnOnTimeShipment, 1, 0)).ToString() & "' class='BorderRightSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")

                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    dblVariance = 0 : dblPageChange = 0
                    If dblPOValue > 0 And dblLPOValue > 0 Then
                        dblVariance = dblPOValue - dblLPOValue
                        dblPageChange = System.Math.Round((dblVariance * 100) / dblLPOValue, 2)
                    End If


                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strDrillAnchor = GetAnchorString090(strGroupString, False)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strDrillAnchor & IIf(Trim(dtTemp.Rows(i).Item("GroupName3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strDrillAnchor _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If


                    ' Period 1
                    strAnchor = GetAnchorString090("2~" & arrParamString(1) & "|3~" & arrParamString(4) & "|5~" & arrParamString(4) & "|6~|25~0|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblLPOValue > 0, Format(dblLPOValue, strValueFormat), "&nbsp;") & "</a></td>")

                    strAnchor = GetAnchorString090("2~" & arrParamString(1) & "|3~" & arrParamString(4) & "|5~" & arrParamString(4) & "|6~|30~12|25~0|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblLSKUCount > 0, Format(dblLSKUCount, "#,0"), "") & "</a></td>")

                    strAnchor = GetAnchorString090("2~" & arrParamString(1) & "|3~" & arrParamString(4) & "|5~" & arrParamString(4) & "|6~|30~11|25~0|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblLPOCount > 0, Format(dblLPOCount, "#,0"), "") & "</a></td>")

                    strAnchor = GetAnchorString090("2~" & arrParamString(1) & "|3~" & arrParamString(4) & "|5~" & arrParamString(4) & "|6~|30~6|25~0|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblLQty > 0, Format(dblLQty, "#,0"), "") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & strAnchor & IIf(dblLPOValue / dblLPOCount > 0, Format(dblLPOValue / dblLPOCount, strValueFormat), "") & "</a></td>")

                    dblVal = IIf(intGroup3Count > 1, dblT2LPOValue, IIf(intGroup2Count > 1, dblT1LPOValue, dblGLPOValue))
                    dblPage = 0 : If dblVal > 0 Then dblPage = (dblLPOValue * 100) / dblVal


                    ' Period 2
                    strAnchor = GetAnchorString090("2~" & arrParamString(2) & "|3~" & arrParamString(3) & "|5~" & arrParamString(3) & "|6~|25~0|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblPOValue > 0, Format(dblPOValue, strValueFormat), "") & "</a></td>")

                    strAnchor = GetAnchorString090("2~" & arrParamString(2) & "|3~" & arrParamString(3) & "|5~" & arrParamString(3) & "|6~|30~12|25~0|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblSKUCount > 0, Format(dblSKUCount, "#,0"), "") & "</a></td>")

                    strAnchor = GetAnchorString090("2~" & arrParamString(2) & "|3~" & arrParamString(3) & "|5~" & arrParamString(3) & "|6~|30~11|25~0|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblPOCount > 0, Format(dblPOCount, "#,0"), "") & "</a></td>")

                    strAnchor = GetAnchorString090("2~" & arrParamString(2) & "|3~" & arrParamString(3) & "|5~" & arrParamString(3) & "|6~|30~6|25~0|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblQty > 0, Format(dblQty, "#,0"), "") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & strAnchor & IIf(dblPOValue / dblPOCount > 0, Format(dblPOValue / dblPOCount, strValueFormat), "") & "</a></td>")

                    ' Comparison                    
                    dblPageChange = GetPageChange(dblPOValue, dblLPOValue)  ' Ship Value
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & "" & IIf(dblPageChange <> 0, Format(dblPageChange, "#,0"), "") & "</a></td>")

                    dblPageChange = GetPageChange(dblSKUCount, dblLSKUCount)    ' SKU Count
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & "" & IIf(dblPageChange <> 0, Format(dblPageChange, "#,0"), "") & "</a></td>")

                    dblPageChange = GetPageChange(dblPOCount, dblLPOCount)      ' PO Count
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & "" & IIf(dblPageChange <> 0, Format(dblPageChange, "#,0"), "") & "</a></td>")

                    dblPageChange = GetPageChange(dblQty, dblLQty)              ' Qty
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & "" & IIf(dblPageChange <> 0, Format(dblPageChange, "#,0"), "") & "</a></td>")

                    dblPageChange = 0
                    If dblPOCount > 0 AndAlso dblLPOCount > 0 Then
                        dblPageChange = GetPageChange(dblPOValue / dblPOCount, dblLPOValue / dblLPOCount)   ' Avg. Cost
                    End If
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & "" & IIf(dblPageChange <> 0, Format(dblPageChange, "#,0"), "") & "</a></td>")


                    ' Period 3
                    strAnchor = GetAnchorString090("2~" & arrParamString(5) & "|3~" & arrParamString(6) & "|5~" & arrParamString(6) & "|6~|25~0|21~" & arrParamString(25) & "|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblCShipValue > 0, Format(dblCShipValue, strValueFormat), "") & "</a></td>")

                    strAnchor = GetAnchorString090("2~" & arrParamString(5) & "|3~" & arrParamString(6) & "|5~" & arrParamString(6) & "|6~|30~12|25~0|21~" & arrParamString(25) & "|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblCSKUCount > 0, Format(dblCSKUCount, "#,0"), "") & "</a></td>")

                    strAnchor = GetAnchorString090("2~" & arrParamString(5) & "|3~" & arrParamString(6) & "|5~" & arrParamString(6) & "|6~|30~11|25~0|21~" & arrParamString(25) & "|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblCPOCount > 0, Format(dblCPOCount, "#,0"), "") & "</a></td>")

                    strAnchor = GetAnchorString090("2~" & arrParamString(5) & "|3~" & arrParamString(6) & "|5~" & arrParamString(6) & "|6~|30~6|25~0|21~" & arrParamString(25) & "|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblCQty > 0, Format(dblCQty, "#,0"), "") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & strAnchor & IIf(dblCShipValue / dblCPOCount > 0, Format(dblCShipValue / dblCPOCount, strValueFormat), "") & "</a></td>")

                    ' ----- Evaluation Parameters ---------------------
                    ' Inspection On-Time Performance (Buyer)
                    If blnShowInspBuyer Then
                        dblOverallPage = 0
                        dblPage = GetPage((dblOnTimeInspBuyerCount * 100), dblInspCount, 100)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & "" & IIf(dblInspCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")
                    End If

                    ' Inspection On-Time Performance (Vendor)
                    If blnShowInspVendor Then
                        dblOverallPage = 0
                        dblPage = GetPage((dblOnTimeInspVendorCount * 100), dblInspCount, 100)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & "" & IIf(dblInspCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")
                    End If

                    ' On-Time
                    If (blnOnTimeShipment) Then
                        dblOverallPage = 0
                        dblPage = GetPage((dblOnTimeCount * 100), dblShipCount, 100)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & "" & IIf(dblShipCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")
                    End If

                    ' On-Time rating on 
                    If intOnTimeOn = 1 Then 'On time Inspection Performance (Buyer)
                        dblOverallPage = 0
                        dblPage = GetPage((dblOnTimeInspBuyerCount * 100), dblInspCount, 100)
                    ElseIf intOnTimeOn = 2 Then 'On time Inspection Performance (Vendor)
                        dblOverallPage = 0
                        dblPage = GetPage((dblOnTimeInspVendorCount * 100), dblInspCount, 100)
                    Else    'PO On Time Shipping (Actual Shipment Date - Latest Delivery Date) %
                        dblOverallPage = 0
                        dblPage = GetPage((dblOnTimeCount * 100), dblShipCount, 100)
                    End If

                    dblPage = GetRating("30", dblPage, dblOverallPage, dblWeightage_OnTime)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & "" & IIf(dblShipCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")

                    ' Claim
                    dblPage = GetPage(dblClaimMarks, dblClaimAuditCount, 0)
                    dblPage = GetRating("50", dblPage, dblOverallPage, dblWeightage_Claim)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & "" & IIf(dblClaimAuditCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")

                    ' Quality Compliance
                    dblPage = GetPage(dblQualityMarks, dblQualityAuditCount, 100)
                    dblPage = GetRating("10", dblPage, dblOverallPage, dblWeightage_Quality)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & "" & IIf(dblQualityAuditCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")

                    ' Social Compliance
                    dblPage = GetPage(dblSocialMarks, dblSocialAuditCount, 100)
                    dblPage = GetRating("40", dblPage, dblOverallPage, dblWeightage_Social)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & "" & IIf(dblSocialAuditCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")

                    ' Environment Compliance
                    dblPage = GetPage(dblEnvMarks, dblEnvAuditCount, 100)
                    dblPage = GetRating("20", dblPage, dblOverallPage, dblWeightage_Environment)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & "" & IIf(dblEnvAuditCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")
                    ' -------------------------------------------------

                    ' Overall Result
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & "" & IIf(dblOverallPage > 0, Format(dblOverallPage, "0.0"), "") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align='center' valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & "" & GetOverallRate(dblOverallPage) & "</a></td>")

                    dblVal = IIf(intGroup3Count > 1, dblT2POValue, IIf(intGroup2Count > 1, dblT1POValue, dblGPOValue))
                    dblPage = 0 : If dblVal > 0 Then dblPage = (dblPOValue * 100) / dblVal

                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    ' -------------------------------------------------------------------------

                    i += 1 : intT2Count += 1
                End While       ' Detail Loop
                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" Then
                    dblVariance = 0 : dblPageChange = 0
                    If dblT2POValue > 0 And dblT2LPOValue > 0 Then
                        dblVariance = dblT2POValue - dblT2LPOValue
                        dblPageChange = System.Math.Round((dblVariance * 100) / dblT2LPOValue, 2)
                    End If
                End If

                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strDrillAnchor = GetAnchorString090(strGroupString, False)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>" & strDrillAnchor & "Sub Total</a>&nbsp;</td>")


                    ' Period 1
                    strAnchor = GetAnchorString090("2~" & arrParamString(1) & "|3~" & arrParamString(4) & "|5~" & arrParamString(4) & "|6~|25~0|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2LPOValue > 0, Format(dblT2LPOValue, strValueFormat), "") & "</a></td>")

                    strAnchor = GetAnchorString090("2~" & arrParamString(1) & "|3~" & arrParamString(4) & "|5~" & arrParamString(4) & "|6~|30~12|25~0|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2LSKUCount > 0, Format(dblT2LSKUCount, "#,0"), "") & "</a></td>")

                    strAnchor = GetAnchorString090("2~" & arrParamString(1) & "|3~" & arrParamString(4) & "|5~" & arrParamString(4) & "|6~|30~11|25~0|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2LPOCount > 0, Format(dblT2LPOCount, "#,0"), "") & "</a></td>")

                    strAnchor = GetAnchorString090("2~" & arrParamString(1) & "|3~" & arrParamString(4) & "|5~" & arrParamString(4) & "|6~|30~6|25~0|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2LQty > 0, Format(dblT2LQty, "#,0"), "") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblT2LPOValue / dblT2LPOCount > 0, Format(dblT2LPOValue / dblT2LPOCount, "#,0"), "") & "</a></td>")

                    dblVal = IIf(dblT2LPOValue < dblT1LPOValue, dblT1LPOValue, dblGLPOValue)
                    dblPage = 0 : If dblVal > 0 Then dblPage = (dblT2LPOValue * 100) / dblVal


                    ' Period 2
                    strAnchor = GetAnchorString090("2~" & arrParamString(2) & "|3~" & arrParamString(3) & "|5~" & arrParamString(3) & "|6~|25~0|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2POValue > 0, Format(dblT2POValue, strValueFormat), "") & "</a></td>")

                    strAnchor = GetAnchorString090("2~" & arrParamString(2) & "|3~" & arrParamString(3) & "|5~" & arrParamString(3) & "|6~|30~12|25~0|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2SKUCount > 0, Format(dblT2SKUCount, "#,0"), "") & "</a></td>")

                    strAnchor = GetAnchorString090("2~" & arrParamString(2) & "|3~" & arrParamString(3) & "|5~" & arrParamString(3) & "|6~|30~11|25~0|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2POCount > 0, Format(dblT2POCount, "#,0"), "") & "</a></td>")

                    strAnchor = GetAnchorString090("2~" & arrParamString(2) & "|3~" & arrParamString(3) & "|5~" & arrParamString(3) & "|6~|30~6|25~0|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2Qty > 0, Format(dblT2Qty, "#,0"), "") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblT2POValue / dblT2POCount > 0, Format(dblT2POValue / dblT2POCount, "#,0"), "") & "</a></td>")

                    ' Comparison
                    dblPageChange = GetPageChange(dblT2POValue, dblT2LPOValue)  ' Ship Value
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblPageChange <> 0, Format(dblPageChange, "#,0"), "") & "</a></td>")

                    dblPageChange = GetPageChange(dblT2SKUCount, dblT2LSKUCount)    ' SKU Count
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblPageChange <> 0, Format(dblPageChange, "#,0"), "") & "</a></td>")

                    dblPageChange = GetPageChange(dblT2POCount, dblT2LPOCount)      ' PO Count
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblPageChange <> 0, Format(dblPageChange, "#,0"), "") & "</a></td>")

                    dblPageChange = GetPageChange(dblT2Qty, dblT2LQty)              ' Qty
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblPageChange <> 0, Format(dblPageChange, "#,0"), "") & "</a></td>")

                    dblPageChange = 0
                    If dblT2POCount > 0 AndAlso dblT2LPOCount > 0 Then
                        dblPageChange = GetPageChange(dblT2POValue / dblT2POCount, dblT2LPOValue / dblT2LPOCount)   ' Avg. Cost
                    End If
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & "" & IIf(dblPageChange <> 0, Format(dblPageChange, "#,0"), "") & "</a></td>")

                    ' Period 3 (Current Period)
                    strAnchor = GetAnchorString090("2~" & arrParamString(5) & "|3~" & arrParamString(6) & "|5~" & arrParamString(6) & "|6~|25~0|21~" & arrParamString(25) & "|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2CPOValue > 0, Format(dblT2CPOValue, strValueFormat), "") & "</a></td>")

                    strAnchor = GetAnchorString090("2~" & arrParamString(5) & "|3~" & arrParamString(6) & "|5~" & arrParamString(6) & "|6~|30~12|25~0|21~" & arrParamString(25) & "|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2CSKUCount > 0, Format(dblT2CSKUCount, "#,0"), "") & "</a></td>")

                    strAnchor = GetAnchorString090("2~" & arrParamString(5) & "|3~" & arrParamString(6) & "|5~" & arrParamString(6) & "|6~|30~11|25~0|21~" & arrParamString(25) & "|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2CPOCount > 0, Format(dblT2CPOCount, "#,0"), "") & "</a></td>")

                    strAnchor = GetAnchorString090("2~" & arrParamString(5) & "|3~" & arrParamString(6) & "|5~" & arrParamString(6) & "|6~|30~6|25~0|21~" & arrParamString(25) & "|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2CQty > 0, Format(dblT2CQty, "#,0"), "") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblT2CPOValue / dblT2CPOCount > 0, Format(dblT2CPOValue / dblT2CPOCount, "#,0"), "") & "</a></td>")

                    ' ----- Evaluation Parameters ---------------------

                    ' Inspection On-Time Performance (Buyer)
                    If blnShowInspBuyer Then
                        dblOverallPage = 0
                        dblPage = GetPage((Math.Min(dblT2OnTimeInspBuyerCount, dblT2InspCount) * 100), dblT2InspCount, 100)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblT2InspCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")
                    End If

                    If blnShowInspVendor Then
                        ' Inspection On-Time Performance (Vendor)
                        dblOverallPage = 0
                        dblPage = GetPage((Math.Min(dblT2OnTimeInspVendorCount, dblT2InspCount) * 100), dblT2InspCount, 100)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblT2InspCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")
                    End If

                    ' On-Time
                    If blnOnTimeShipment Then
                        dblOverallPage = 0
                        dblPage = GetPage((Math.Min(dblT2OnTimeCount, dblT2ShipCount) * 100), dblT2ShipCount, 100)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblT2ShipCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")
                    End If

                    ' On-Time rating on 
                    If intOnTimeOn = 1 Then 'On time Inspection Performance (Buyer)
                        dblOverallPage = 0
                        dblPage = GetPage((dblT2OnTimeInspBuyerCount * 100), dblT2InspCount, 100)
                    ElseIf intOnTimeOn = 2 Then 'On time Inspection Performance (Vendor)
                        dblOverallPage = 0
                        dblPage = GetPage((dblT2OnTimeInspVendorCount * 100), dblT2InspCount, 100)
                    Else    'PO On Time Shipping (Actual Shipment Date - Latest Delivery Date) %
                        dblOverallPage = 0
                        dblPage = GetPage((dblT2OnTimeCount * 100), dblT2ShipCount, 100)
                    End If

                    dblPage = GetRating("30", dblPage, dblOverallPage, dblWeightage_OnTime)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblT2ShipCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")

                    ' Claim
                    dblPage = GetPage(dblT2ClaimMarks, dblT2ClaimAuditCount, 0)
                    dblPage = GetRating("50", dblPage, dblOverallPage, dblWeightage_Claim)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblT2ClaimAuditCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")

                    ' Quality Compliance
                    dblPage = GetPage(dblT2QualityMarks, dblT2QualityAuditCount, 100)
                    dblPage = GetRating("10", dblPage, dblOverallPage, dblWeightage_Quality)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblT2QualityAuditCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")

                    ' Social Compliance
                    dblPage = GetPage(dblT2SocialMarks, dblT2SocialAuditCount, 100)
                    dblPage = GetRating("40", dblPage, dblOverallPage, dblWeightage_Social)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblT2SocialAuditCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")

                    ' Environment Compliance
                    dblPage = GetPage(dblT2EnvMarks, dblT2EnvAuditCount, 100)
                    dblPage = GetRating("20", dblPage, dblOverallPage, dblWeightage_Environment)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & "" & IIf(dblT2EnvAuditCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")
                    ' -------------------------------------------------

                    ' Overall Result
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & "" & IIf(dblOverallPage > 0, Format(dblOverallPage, "0.0"), "") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align='center' valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & "" & GetOverallRate(dblOverallPage) & "</a></td>")

                    dblVal = IIf(dblT2POValue < dblT1POValue, dblT1POValue, dblGPOValue)
                    dblPage = 0 : If dblVal > 0 Then dblPage = (dblT2POValue * 100) / dblVal

                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" Then
                dblVariance = 0 : dblPageChange = 0
                If dblT1POValue > 0 And dblT1LPOValue > 0 Then
                    dblVariance = dblT1POValue - dblT1LPOValue
                    dblPageChange = System.Math.Round((dblVariance * 100) / dblT1LPOValue, 2)
                End If
            End If

            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strDrillAnchor = GetAnchorString090(strGroupString, False)

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>" & strDrillAnchor & "Total</a>&nbsp;</td>")


                ' Period 1
                strAnchor = GetAnchorString090("2~" & arrParamString(1) & "|3~" & arrParamString(4) & "|5~" & arrParamString(4) & "|6~|25~0|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1LPOValue > 0, Format(dblT1LPOValue, strValueFormat), "") & "</a></td>")

                strAnchor = GetAnchorString090("2~" & arrParamString(1) & "|3~" & arrParamString(4) & "|5~" & arrParamString(4) & "|6~|30~12|25~0|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1LSKUCount > 0, Format(dblT1LSKUCount, "#,0"), "") & "</a></td>")

                strAnchor = GetAnchorString090("2~" & arrParamString(1) & "|3~" & arrParamString(4) & "|5~" & arrParamString(4) & "|6~|30~11|25~0|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1LPOCount > 0, Format(dblT1LPOCount, "#,0"), "") & "</a></td>")

                strAnchor = GetAnchorString090("2~" & arrParamString(1) & "|3~" & arrParamString(4) & "|5~" & arrParamString(4) & "|6~|30~6|25~0|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1LQty > 0, Format(dblT1LQty, "#,0"), "") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblT1LPOValue / dblT1LPOCount > 0, Format(dblT1LPOValue / dblT1LPOCount, "#,0"), "") & "</a></td>")


                ' Period 2
                strAnchor = GetAnchorString090("2~" & arrParamString(2) & "|3~" & arrParamString(3) & "|5~" & arrParamString(3) & "|6~|25~0|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1POValue > 0, Format(dblT1POValue, strValueFormat), "") & "<a/></td>")

                strAnchor = GetAnchorString090("2~" & arrParamString(2) & "|3~" & arrParamString(3) & "|5~" & arrParamString(3) & "|6~|30~12|25~0|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1SKUCount > 0, Format(dblT1SKUCount, "#,0"), "") & "<a/></td>")

                strAnchor = GetAnchorString090("2~" & arrParamString(2) & "|3~" & arrParamString(3) & "|5~" & arrParamString(3) & "|6~|30~11|25~0|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1POCount > 0, Format(dblT1POCount, "#,0"), "") & "<a/></td>")

                strAnchor = GetAnchorString090("2~" & arrParamString(2) & "|3~" & arrParamString(3) & "|5~" & arrParamString(3) & "|6~|30~6|25~0|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1Qty > 0, Format(dblT1Qty, "#,0"), "") & "<a/></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblT1POValue / dblT1POCount > 0, Format(dblT1POValue / dblT1POCount, "#,0"), "") & "<a/></td>")

                ' Comparison
                dblPageChange = GetPageChange(dblT1POValue, dblT1LPOValue)  ' Ship Value
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblPageChange <> 0, Format(dblPageChange, "#,0"), "") & "<a/></td>")

                dblPageChange = GetPageChange(dblT1SKUCount, dblT1LSKUCount)    ' SKU Count
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblPageChange <> 0, Format(dblPageChange, "#,0"), "") & "<a/></td>")

                dblPageChange = GetPageChange(dblT1POCount, dblT1LPOCount)      ' PO Count
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblPageChange <> 0, Format(dblPageChange, "#,0"), "") & "<a/></td>")

                dblPageChange = GetPageChange(dblT1Qty, dblT1LQty)              ' Qty
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblPageChange <> 0, Format(dblPageChange, "#,0"), "") & "<a/></td>")

                dblPageChange = 0
                If dblT1POCount > 0 AndAlso dblT1LPOCount > 0 Then
                    dblPageChange = GetPageChange(dblT1POValue / dblT1POCount, dblT1LPOValue / dblT1LPOCount)   ' Avg. Cost
                End If
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & "" & IIf(dblPageChange <> 0, Format(dblPageChange, "#,0"), "") & "<a/></td>")

                ' Period 3 (Current Period)
                strAnchor = GetAnchorString090("2~" & arrParamString(5) & "|3~" & arrParamString(6) & "|5~" & arrParamString(6) & "|6~|25~0|21~" & arrParamString(25) & "|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1CPOValue > 0, Format(dblT1CPOValue, strValueFormat), "") & "<a/></td>")

                strAnchor = GetAnchorString090("2~" & arrParamString(5) & "|3~" & arrParamString(6) & "|5~" & arrParamString(6) & "|6~|30~12|25~0|21~" & arrParamString(25) & "|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1CSKUCount > 0, Format(dblT1CSKUCount, "#,0"), "") & "<a/></td>")

                strAnchor = GetAnchorString090("2~" & arrParamString(5) & "|3~" & arrParamString(6) & "|5~" & arrParamString(6) & "|6~|30~11|25~0|21~" & arrParamString(25) & "|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1CPOCount > 0, Format(dblT1CPOCount, "#,0"), "") & "<a/></td>")

                strAnchor = GetAnchorString090("2~" & arrParamString(5) & "|3~" & arrParamString(6) & "|5~" & arrParamString(6) & "|6~|30~6|25~0|21~" & arrParamString(25) & "|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1CQty > 0, Format(dblT1CQty, "#,0"), "") & "<a/></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblT1CPOValue / dblT1CPOCount > 0, Format(dblT1CPOValue / dblT1CPOCount, "#,0"), "") & "<a/></td>")

                ' ----- Evaluation Parameters -------------------------
                ' Inspection On-Time Performance (Buyer)
                If blnShowInspBuyer Then
                    dblOverallPage = 0
                    dblPage = GetPage((Math.Min(dblT1OnTimeInspBuyerCount, dblT1InspCount) * 100), dblT1InspCount, 100)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblT1InspCount > 0, Format(dblPage, "0.0"), "") & "<a/></td>")
                End If

                ' Inspection On-Time Performance (Vendor)
                If blnShowInspVendor Then
                    dblOverallPage = 0
                    dblPage = GetPage((Math.Min(dblT1OnTimeInspVendorCount, dblT1InspCount) * 100), dblT1InspCount, 100)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblT1InspCount > 0, Format(dblPage, "0.0"), "") & "<a/></td>")
                End If

                ' On-Time
                If blnOnTimeShipment Then
                    dblOverallPage = 0
                    dblPage = GetPage((Math.Min(dblT1OnTimeCount, dblT1ShipCount) * 100), dblT1ShipCount, 100)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblT1ShipCount > 0, Format(dblPage, "0.0"), "") & "<a/></td>")
                End If


                ' On-Time rating on 
                If intOnTimeOn = 1 Then 'On time Inspection Performance (Buyer)
                    dblOverallPage = 0
                    dblPage = GetPage((dblT1OnTimeInspBuyerCount * 100), dblT1InspCount, 100)
                ElseIf intOnTimeOn = 2 Then 'On time Inspection Performance (Vendor)
                    dblOverallPage = 0
                    dblPage = GetPage((dblT1OnTimeInspVendorCount * 100), dblT1InspCount, 100)
                Else    'PO On Time Shipping (Actual Shipment Date - Latest Delivery Date) %
                    dblOverallPage = 0
                    dblPage = GetPage((dblT1OnTimeCount * 100), dblT1ShipCount, 100)
                End If

                dblPage = GetRating("30", dblPage, dblOverallPage, dblWeightage_OnTime)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblT1ShipCount > 0, Format(dblPage, "0.0"), "") & "<a/></td>")

                ' Claim
                dblPage = GetPage(dblT1ClaimMarks, dblT1ClaimAuditCount, 0)
                dblPage = GetRating("50", dblPage, dblOverallPage, dblWeightage_Claim)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblT1ClaimAuditCount > 0, Format(dblPage, "0.0"), "") & "<a/></td>")

                ' Quality
                dblPage = GetPage(dblT1QualityMarks, dblT1QualityAuditCount, 100)
                dblPage = GetRating("10", dblPage, dblOverallPage, dblWeightage_Quality)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblT1QualityAuditCount > 0, Format(dblPage, "0.0"), "") & "<a/></td>")

                ' Social
                dblPage = GetPage(dblT1SocialMarks, dblT1SocialAuditCount, 100)
                dblPage = GetRating("40", dblPage, dblOverallPage, dblWeightage_Social)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & "" & IIf(dblT1SocialAuditCount > 0, Format(dblPage, "0.0"), "") & "<a/></td>")

                ' Environment
                dblPage = GetPage(dblT1EnvMarks, dblT1EnvAuditCount, 100)
                dblPage = GetRating("20", dblPage, dblOverallPage, dblWeightage_Environment)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & "" & IIf(dblT1EnvAuditCount > 0, Format(dblPage, "0.0"), "") & "<a/></td>")
                ' -----------------------------------------------------

                ' Overall Result
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & "" & IIf(dblOverallPage > 0, Format(dblOverallPage, "0.0"), "") & "<a/></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align='center' valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & "" & GetOverallRate(dblOverallPage) & "<a/></td>")

                dblPage = 0 : If dblGPOValue > 0 Then dblPage = (dblT1POValue * 100) / dblGPOValue

                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        dblVariance = 0 : dblPageChange = 0
        If dblGPOValue > 0 And dblGLPOValue > 0 Then
            dblVariance = dblGPOValue - dblGLPOValue
            dblPageChange = System.Math.Round((dblVariance * 100) / dblGLPOValue, 2)
        End If

        strDrillAnchor = GetAnchorString090("", False)

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strDrillAnchor & "Grand Total</a>&nbsp;</td>")


        ' Period 1
        strAnchor = GetAnchorString090("2~" & arrParamString(1) & "|3~" & arrParamString(4) & "|5~" & arrParamString(4) & "|6~|25~0")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGLPOValue > 0, Format(dblGLPOValue, strValueFormat), "") & "</td>")

        strAnchor = GetAnchorString090("2~" & arrParamString(1) & "|3~" & arrParamString(4) & "|5~" & arrParamString(4) & "|6~|30~12|25~0|" & strGroupString)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGLSKUCount > 0, Format(dblGLSKUCount, "#,0"), "") & "</td>")

        strAnchor = GetAnchorString090("2~" & arrParamString(1) & "|3~" & arrParamString(4) & "|5~" & arrParamString(4) & "|6~|30~11|25~0|" & strGroupString)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGLPOCount > 0, Format(dblGLPOCount, "#,0"), "") & "</td>")

        strAnchor = GetAnchorString090("2~" & arrParamString(1) & "|3~" & arrParamString(4) & "|5~" & arrParamString(4) & "|6~|30~6|25~0|" & strGroupString)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGLQty > 0, Format(dblGLQty, "#,0"), "") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblGLPOValue / dblGLPOCount > 0, Format(dblGLPOValue / dblGLPOCount, "#,0"), "") & "</td>")

        'If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>&nbsp;</td>")


        ' Period 2
        strAnchor = GetAnchorString090("2~" & arrParamString(2) & "|3~" & arrParamString(3) & "|5~" & arrParamString(3) & "|6~|25~0")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGPOValue > 0, Format(dblGPOValue, strValueFormat), "") & "</a></td>")

        strAnchor = GetAnchorString090("2~" & arrParamString(2) & "|3~" & arrParamString(3) & "|5~" & arrParamString(3) & "|6~|30~12|25~0|" & strGroupString)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGSKUCount > 0, Format(dblGSKUCount, "#,0"), "") & "</a></td>")

        strAnchor = GetAnchorString090("2~" & arrParamString(2) & "|3~" & arrParamString(3) & "|5~" & arrParamString(3) & "|6~|30~11|25~0|" & strGroupString)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGPOCount > 0, Format(dblGPOCount, "#,0"), "") & "</a></td>")

        strAnchor = GetAnchorString090("2~" & arrParamString(2) & "|3~" & arrParamString(3) & "|5~" & arrParamString(3) & "|6~|30~6|25~0|" & strGroupString)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGQty > 0, Format(dblGQty, "#,0"), "") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblGPOValue / dblGPOCount > 0, Format(dblGPOValue / dblGPOCount, "#,0"), "") & "</a></td>")

        ' Comparison
        dblPageChange = GetPageChange(dblGPOValue, dblGLPOValue)  ' Ship Value
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & "" & IIf(dblPageChange <> 0, Format(dblPageChange, "#,0"), "") & "</a></td>")

        dblPageChange = GetPageChange(dblGSKUCount, dblGLSKUCount)    ' SKU Count
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & "" & IIf(dblPageChange <> 0, Format(dblPageChange, "#,0"), "") & "</a></td>")

        dblPageChange = GetPageChange(dblGPOCount, dblGLPOCount)      ' PO Count
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & "" & IIf(dblPageChange <> 0, Format(dblPageChange, "#,0"), "") & "</a></td>")

        dblPageChange = GetPageChange(dblGQty, dblGLQty)              ' Qty
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & "" & IIf(dblPageChange <> 0, Format(dblPageChange, "#,0"), "") & "</a></td>")

        dblPageChange = 0
        If dblGPOCount > 0 AndAlso dblGLPOCount > 0 Then
            dblPageChange = GetPageChange(dblGPOValue / dblGPOCount, dblGLPOValue / dblGLPOCount)   ' Avg. Cost
        End If
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & "" & IIf(dblPageChange <> 0, Format(dblPageChange, "#,0"), "") & "</a></td>")

        ' Period 3 (Current Period)
        strAnchor = GetAnchorString090("2~" & arrParamString(5) & "|3~" & arrParamString(6) & "|5~" & arrParamString(6) & "|6~|25~0|21~" & arrParamString(25) & "|" & strGroupString)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGCPOValue > 0, Format(dblGCPOValue, strValueFormat), "") & "</a></td>")

        strAnchor = GetAnchorString090("2~" & arrParamString(5) & "|3~" & arrParamString(6) & "|5~" & arrParamString(6) & "|6~|30~12|25~0|21~" & arrParamString(25) & "|" & strGroupString)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGCSKUCount > 0, Format(dblGCSKUCount, "#,0"), "") & "</a></td>")

        strAnchor = GetAnchorString090("2~" & arrParamString(5) & "|3~" & arrParamString(6) & "|5~" & arrParamString(6) & "|6~|30~11|25~0|21~" & arrParamString(25) & "|" & strGroupString)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGCPOCount > 0, Format(dblGCPOCount, "#,0"), "") & "</a></td>")

        strAnchor = GetAnchorString090("2~" & arrParamString(5) & "|3~" & arrParamString(6) & "|5~" & arrParamString(6) & "|6~|30~6|25~0|21~" & arrParamString(25) & "|" & strGroupString)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGCQty > 0, Format(dblGCQty, "#,0"), "") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblGCPOValue / dblGCPOCount > 0, Format(dblGCPOValue / dblGCPOCount, "#,0"), "") & "</a></td>")

        ' ----- Evaluation Parameters ---------------------------------
        ' Inspection On-Time Performance (Buyer)
        If blnShowInspBuyer Then
            dblOverallPage = 0
            dblPage = GetPage((Math.Min(dblGOnTimeInspBuyerCount, dblGInspCount) * 100), dblGInspCount, 100)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & "" & IIf(dblGInspCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")
        End If

        ' Inspection On-Time Performance (Vendor)
        If blnShowInspVendor Then
            dblOverallPage = 0
            dblPage = GetPage((Math.Min(dblGOnTimeInspVendorCount, dblGInspCount) * 100), dblGInspCount, 100)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & "" & IIf(dblGInspCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")
        End If

        ' On-Time
        If blnOnTimeShipment Then
            dblOverallPage = 0
            dblPage = GetPage((Math.Min(dblGOnTimeCount, dblGShipCount) * 100), dblGShipCount, 100)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & "" & IIf(dblGShipCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")
        End If

        ' On-Time rating on 
        If intOnTimeOn = 1 Then 'On time Inspection Performance (Buyer)
            dblOverallPage = 0
            dblPage = GetPage((dblGOnTimeInspBuyerCount * 100), dblGInspCount, 100)
        ElseIf intOnTimeOn = 2 Then 'On time Inspection Performance (Vendor)
            dblOverallPage = 0
            dblPage = GetPage((dblGOnTimeInspVendorCount * 100), dblGInspCount, 100)
        Else    'PO On Time Shipping (Actual Shipment Date - Latest Delivery Date) %
            dblOverallPage = 0
            dblPage = GetPage((dblGOnTimeCount * 100), dblGShipCount, 100)
        End If

        dblPage = GetRating("30", dblPage, dblOverallPage, dblWeightage_OnTime)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & "" & IIf(dblGShipCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")

        ' Claim
        dblPage = GetPage(dblGClaimMarks, dblGClaimAuditCount, 0)
        dblPage = GetRating("50", dblPage, dblOverallPage, dblWeightage_Claim)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & "" & IIf(dblGClaimAuditCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")

        ' Quality
        dblPage = GetPage(dblGQualityMarks, dblGQualityAuditCount, 100)
        dblPage = GetRating("10", dblPage, dblOverallPage, dblWeightage_Quality)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & "" & IIf(dblGQualityAuditCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")

        ' Social
        dblPage = GetPage(dblGSocialMarks, dblGSocialAuditCount, 100)
        dblPage = GetRating("40", dblPage, dblOverallPage, dblWeightage_Social)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & "" & IIf(dblGSocialAuditCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")

        ' Environment
        dblPage = GetPage(dblGEnvMarks, dblGEnvAuditCount, 100)
        dblPage = GetRating("20", dblPage, dblOverallPage, dblWeightage_Environment)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & "" & IIf(dblGEnvAuditCount > 0, Format(dblPage, "0.0"), "") & "</a></td>")
        ' -------------------------------------------------------------

        ' Overall Result
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & "" & IIf(dblOverallPage > 0, Format(dblOverallPage, "0.0"), "") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align='center' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & "" & GetOverallRate(dblOverallPage) & "</a></td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        ' -------------------------------------------------------------------------     
    End Sub
    Public Sub FormatReportColumn090(ByVal intMode As Integer)
        Dim strValue, strValue2, strColumnHeading As String
        Dim blnShowColumn As Boolean
        Dim iLoop, jLoop As Integer

        blnShowColumn = dtCol.Rows.Count > 0 AndAlso Trim(dtCol.Rows(0).Item("ColumnName")) <> ""
        strColumnHeading = "" : strValue = "" : strValue2 = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))

        Select Case Val(arrParamString(21))
            Case 11                 ' Open Only
                strValue &= "Open Orders" & IIf(MISReportFx.ViewType < 1, " (Open or On Hold, which are balance to ship)", "")
            Case 50                 ' Cancelled POs only
                strValue &= "Orders Cancelled"
            Case 80                 ' Short Shipped POs
                strValue &= "Short Shipped"
            Case 65                 ' Shipped Only
                strValue &= "Orders actually Shipped"
            Case 75
                strValue &= "Order Booking "
            Case Else               ' Total Business
                strValue &= "Total Business" & IIf(MISReportFx.ViewType < 1, " (Shipped + Balance to Ship)", "")
        End Select
        strValue2 = GetDateCaption()

        MISReportFx.PutValue(intMode, "<table id='tblHeader1' class='tblHeader1' cellspacing='0' cellpadding='2' border='0' width='100%'>")

        ' =====  Row 1 ================================
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='60%' align=center valign=middle class='FirstHeaderCell silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "<big>" & strValue & "</big></td>")

        ' Period 1
        MISReportFx.PutValue(intMode, "<td width='20%' colspan='5' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>")
        MISReportFx.PutValue(intMode, "" & MISReportFx.CommonFxn.DateCheck.DateToString(MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(1), MISReportFx.DateFormat), MISReportFx.DateFormat, True, False) & "<br />")
        MISReportFx.PutValue(intMode, "to<br />")
        MISReportFx.PutValue(intMode, "" & MISReportFx.CommonFxn.DateCheck.DateToString(MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(4), MISReportFx.DateFormat), MISReportFx.DateFormat, True, False) & "")
        MISReportFx.PutValue(intMode, "</td>")

        ' Period 2
        MISReportFx.PutValue(intMode, "<td width='20%' colspan='5' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>")
        MISReportFx.PutValue(intMode, "" & MISReportFx.CommonFxn.DateCheck.DateToString(MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat), MISReportFx.DateFormat, True, False) & "<br />")
        MISReportFx.PutValue(intMode, "to<br />")
        MISReportFx.PutValue(intMode, "" & MISReportFx.CommonFxn.DateCheck.DateToString(MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat), MISReportFx.DateFormat, True, False) & "")
        MISReportFx.PutValue(intMode, "</td>")

        ' Comparison
        MISReportFx.PutValue(intMode, "<td width='20%' colspan='5' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Comparison (Variance %)</td>")

        ' Period 3 (Current Period)
        MISReportFx.PutValue(intMode, "<td width='20%' colspan='5' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>")
        MISReportFx.PutValue(intMode, "" & MISReportFx.CommonFxn.DateCheck.DateToString(MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(5), MISReportFx.DateFormat), MISReportFx.DateFormat, True, False) & "<br />")
        MISReportFx.PutValue(intMode, "to<br />")
        MISReportFx.PutValue(intMode, "" & MISReportFx.CommonFxn.DateCheck.DateToString(MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(6), MISReportFx.DateFormat), MISReportFx.DateFormat, True, False) & "")
        MISReportFx.PutValue(intMode, "</td>")

        ' Evaluation Parameters
        MISReportFx.PutValue(intMode, "<td width='20%' colspan='" + (5 + IIf(blnShowInspBuyer, 1, 0) + IIf(blnShowInspVendor, 1, 0) + IIf(blnOnTimeShipment, 1, 0)).ToString() + "' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Evaluation Parameters</td>")

        ' Overall Result
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='3' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Total Weighted Score</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='3' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Overall Rate</td>")

        MISReportFx.PutValue(intMode, "</tr>")


        ' =====  Row 2 ================================
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' rowspan='" & IIf(blnShowColumn, "2", "2") & "' width='60%' align=center valign=middle class='Header silver BorderLeftSilver BorderRightWhite questext2 Bold'>" & strColumnHeading & "</td>")

        ' Period 1
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>" & strColumnCaptionForValue & "</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>SKU Count</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>PO Count</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>Qty</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightSilver questext2 Bold'>Avg Cost / PO</td>")

        ' Period 2
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>" & strColumnCaptionForValue & "</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>SKU Count</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>PO Count</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>Qty</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightSilver questext2 Bold'>Avg Cost / PO</td>")

        ' Comparison
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>Value (%)</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>SKU Count (%)</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>PO Count (%)</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>Qty (%)</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightSilver questext2 Bold'>Avg Cost / PO (%)</td>")

        ' Period 3 (Current Period)
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>" & strColumnCaptionForValue & "</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>SKU Count</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>PO Count</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>Qty</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightSilver questext2 Bold'>Avg Cost / PO</td>")

        ' Evaluation Parameters
        If blnShowInspBuyer Then
            MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>On Time Performance% </br> (Final Inspection Date - Latest Delivery Date)</td>")
        End If
        If blnShowInspVendor Then
            MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>Vendor On Time Performance% (Vendor) </br> (Final Inspection Date - Vendor Ex-Factory) %</td>")
        End If
        If blnOnTimeShipment Then
            MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>PO On Time Shipping </br> (Actual Shipment Date - Latest Delivery Date) %</td>")
        End If

        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>" & IIf(intOnTimeOn = 1, "On time Inspection Performance (Buyer) Rating", IIf(intOnTimeOn = 2, "On time Inspection Performance (Vendor) Rating", "PO On Time Shipping (Rating)")) & "</br>(Weightage " & (dblWeightage_OnTime * 100) & "%)" & "</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>Claim " & "</br>(Weightage " & (dblWeightage_Claim * 100) & "%)" & "</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>Quality of Communication (Transparency/ Speed/ Accuracy) " & "</br>(Weightage " & (dblWeightage_Quality * 100) & "%)" & "</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>Social Compliance " & "</br>(Weightage " & (dblWeightage_Social * 100) & "%)" & "</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='Header silver BorderTopWhite BorderRightSilver questext2 Bold'>Environment Space, Lighting, Cleanliness & Equipment " & "</br>(Weightage " & (dblWeightage_Environment * 100) & "%)" & "</td>")

        MISReportFx.PutValue(intMode, "</tr>")

        ' Rating Description
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td width='10%' style='min-width:100px;' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>" & BuildDynamicHeading("30") & "</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' style='min-width:100px;' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>" & BuildDynamicHeading("50") & "</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' style='min-width:100px;' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>" & BuildDynamicHeading("10") & "</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' style='min-width:100px;' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>" & BuildDynamicHeading("40") & "</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' style='min-width:100px;' align=center valign=middle class='Header silver BorderTopWhite BorderRightSilver questext2 Bold'>" & BuildDynamicHeading("20") & "</td>")
        MISReportFx.PutValue(intMode, "</tr>")
    End Sub
    Private Function GetAnchorString090(ByVal ReplaceStringValue As String, Optional ByVal Periodic As Boolean = True) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        If Not Periodic Then
            If Val(strXValueIdx(0)) < 1 And Val(strXValueIdx(1)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~" & strXValueIdx(2) & "|34~$$NEXTLEVEL$$"
            ElseIf Val(strXValueIdx(0)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~" & strXValueIdx(1) & "|34~" & strXValueIdx(2) & "|35~$$NEXTLEVEL$$"
            Else
                Return ""
            End If
        End If
        If Periodic Then ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~MIS088|25~0|1~|4~"
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Periodic, "7", "0") & Chr(34) & ", " _
             & Chr(34) & IIf(Periodic, "MIS088", "MIS090") & Chr(34) & ", " _
             & Chr(34) & IIf(Periodic, "401071000", "401072000") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function

    Private Function BuildDynamicHeading(ByVal MainID As String) As String
        Dim str As String
        str = ""
        Dim dr() As DataRow
        dr = dtRating.Select("MainID = '" & MainID & "'")
        Dim dt = dr.CopyToDataTable()
        dt.DefaultView.Sort = "Rating desc"
        dt = dt.DefaultView.ToTable()
        For i = 0 To dt.Rows.Count - 1
            If Not String.IsNullOrEmpty(str) Then
                str &= "<br/>"
            End If
            str &= dt.Rows(i)("SubDescr")
        Next
        Return str
    End Function
#End Region

#Region " Build Query "
    Public Function GeneratePOPeriodicComparisonQuery(Optional ByVal ShipmentBreakUp As Boolean = False) As String
        Dim strQuery, strView, strPOMIS2View, strYValue, strDateField, strValue2, strWhere, strValue, strValue1, strDateFilterString(), strAmountWiseFilterArry(), _
            strAmountWiseFilter, strViewShipmentCount, strGroupQuery, sWhereDate, strViewCompliance, strViewClaim, sWhereRptType, strJoin_ShipBreakup, strQtyField, _
            strViewInspCount As String
        Dim intStartDateIndex, intEndDateIndex As Int16
        Dim date1, date2 As DateTime

        DateTime.TryParseExact(MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(1), MISReportFx.DateFormat).Replace("'", ""), "dd/MMM/yyyy", System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, date1)
        DateTime.TryParseExact(MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(5), MISReportFx.DateFormat).Replace("'", ""), "dd/MMM/yyyy", System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, date2)
        intStartDateIndex = IIf(date1 < date2, 1, 5)
        DateTime.TryParseExact(MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(4), MISReportFx.DateFormat).Replace("'", ""), "dd/MMM/yyyy", System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, date1)
        DateTime.TryParseExact(MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(6), MISReportFx.DateFormat).Replace("'", ""), "dd/MMM/yyyy", System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, date2)
        intEndDateIndex = IIf(date1 > date2, 4, 6)

        strPOMIS2View = "" : strRepCurrSymbol = "" : strYValue = "" : strDateField = "" : strWhere = "" : strValue = "" : strValue1 = "" : strColumnCaptionForValue = ""
        strViewShipmentCount = "" : sWhereRptType = "" : strJoin_ShipBreakup = "" : strQtyField = "POMIS.Qty"


        ' -- Special Date Filter -------------------------------------------
        If (ShipmentBreakUp) Then
            ' (2) ==> Order Booling Date - CustomerPODate,
            ' (11) ==> Shipment Target - Delivery Date ,
            ' (4) ==> Shipped Date - Invoice Date (Goods Receiving Date)
            strPOMIS2View = MISReportFx.GetPOMISView(Val(arrParamString(21)), 2, 11, 4, ShipmentBreakUp, arrParamString(1), arrParamString(3))
            strJoin_ShipBreakup = " Inner Join (" & strPOMIS2View & ") POMIS2 on POMIS2.POItemHdrID = POMIS.POItemHdrID "
            strQtyField = " POMIS2.Qty "
        End If
        ' ------------------------------------------------------------------

        ' -- If Cell Data is Value -----------------------------------------
        If Val(arrParamString(30)) <= 5 Then
            strValueFormat = "##,##0.00;(##,###.00)"
            If Val(arrParamString(30)) = 2 Then
                strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))
            Else
                strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
            End If
            strColumnCaptionForValue &= "Value in " & strRepCurrSymbol
            ' -- Precision -----------------------------------------------------
            strYValueDivisor = " (" & IIf(Val(arrParamString(30)) = 2, "ISNULL(gdCurr.ConvINR,1)", "ISNULL(gdCurr.ConvUS,1)") _
                & " / Convert(float," & Format(Val(arrParamString(29)), "0") & ") ) "
            Select Case Val(arrParamString(29))
                Case 1000
                    strColumnCaptionForValue &= " in Thousands"
                Case 100000
                    strColumnCaptionForValue &= " in Lacs"
                Case 1000000
                    strColumnCaptionForValue &= " in Millions"
                Case 10000000
                    strColumnCaptionForValue &= " in Crores"
                Case 1000000000
                    strColumnCaptionForValue &= " in Billions"
            End Select
            ' ------------------------------------------------------------------

            ' -- Currency Conversion -------------------------------------------
            strJoinON &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
                " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
                " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
                "               And " & IIf(Val(arrParamString(30)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & _
                "               And gdCurr1.ConvDate <= POMIS.Dt " & _
                "           Order by ConvDate Desc) "
            ' ------------------------------------------------------------------
        Else
            strValueFormat = "##,##0;(##,###)"
            If Val(arrParamString(30)) = 12 Then
                strColumnCaptionForValue &= "Item Count"
            ElseIf Val(arrParamString(30)) = 11 Then
                strColumnCaptionForValue &= "PO Count"
            Else : strColumnCaptionForValue &= "Unit(s)"
            End If

        End If

        ' -- Cell Value ----------------------------------------------------
        If Val(arrParamString(30)) <= 5 Then       ' Value
            If Val(arrParamString(40)) = 66 Then
                strYValue = "(" & " ISNULL(POMIS.LDPValue,0) " & "*" & strYValueDivisor & ")"
            Else
                strYValue = "(" & " ISNULL(POMIS.Value,0) " & "*" & strYValueDivisor & ")"
            End If
            strAmountWiseFilter = "(" & " ISNULL(POMIS.Value,0) " & "*" & strYValueDivisor & ")" 'Amount Wise Filter Abaze Customization 12OCT2015
        ElseIf Val(arrParamString(30)) <= 10 Then       ' Qty
            strYValue = " ISNULL(POMIS.Qty,0) "
            strAmountWiseFilter = "(" & " ISNULL(POMIS.Value,0) " & "*" & strYValueDivisor & ")" 'Amount Wise Filter Abaze Customization 12OCT2015
        Else                                    ' Qty
            strYValue = " 1 "
        End If
        ' ------------------------------------------------------------------

        ' -- Cell Value for Shipment BreakUp -------------------------------
        If (ShipmentBreakUp) Then
            If Val(arrParamString(30)) <= 5 Then       ' Value
                If Val(arrParamString(40)) = 66 Then    ' Retail Price wise report for Apparel Sourcing chagned by Anoop 
                    strYValue = "(" & " ISNULL(POMIS2.LDPValue,0) " & "*" & strYValueDivisor & ")"
                Else
                    strYValue = "(" & " ISNULL(POMIS2.Value,0) " & "*" & strYValueDivisor & ")"
                End If
                strAmountWiseFilter = "(" & " ISNULL(POMIS2.Value,0) " & "*" & strYValueDivisor & ")"  'Amount Wise Filter Abaze Customization By DK 12OCT2015
            ElseIf Val(arrParamString(30)) <= 10 Then       ' Qty
                strYValue = " ISNULL(POMIS2.Qty,0) "
                strAmountWiseFilter = "(" & " ISNULL(POMIS2.Value,0) " & "*" & strYValueDivisor & ")"  'Amount Wise Filter Abaze Customization By DK 12OCT2015
            Else                                    ' Qty
                strYValue = " 1 "
            End If
        End If
        ' ------------------------------------------------------------------

        'Amount Wise Filter Abaze Customization By DK 12OCT2015
        If Trim(arrParamString(79)) <> "" AndAlso Not String.IsNullOrEmpty(strAmountWiseFilter) Then
            strAmountWiseFilterArry = Split(Trim(arrParamString(79)), "~")
            If strAmountWiseFilterArry.Length > 1 Then
                If Val(strAmountWiseFilterArry(1)) > 0 Then
                    strAmountWiseFilter = " And (" & strAmountWiseFilter & " >= " & Val(strAmountWiseFilterArry(0)) & "  And  " & strAmountWiseFilter & "< " & Val(strAmountWiseFilterArry(1)) & " )"
                ElseIf Val(strAmountWiseFilterArry(0)) > 0 Then
                    strAmountWiseFilter = " And " & strAmountWiseFilter & " >= " & Val(strAmountWiseFilterArry(0)) & " "
                Else
                    strAmountWiseFilter = ""
                End If
            Else
                strAmountWiseFilter = ""
            End If
        Else
            strAmountWiseFilter = ""
        End If
        'Amount Wise Filter Abaze Customization By DK 12OCT2015

        ' -- Date Field ----------------------------------------------------
        strValue2 = ""
        If Val(arrParamString(24)) = 2 Then             ' Sampling Period
            strDateField = "POMIS.OrdBookDt"
            strWhere &= " And POItemHdr.ItemID " & _
                "   in ( Select SR.ItemID From SampleRqstHdr SR " & _
                "           Where SR.ItemID = POItemHdr.ItemID And SR.CustomerID = POHdr.CustomerID " & _
                "               And SR.VendorID = POHdr.VendorID And ISNULL(SR.CustDeptID,'NULL') = ISNULL(POHdr.DeptID,'NULL') " & _
                "               And SR.RqstDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(intStartDateIndex), MISReportFx.DateFormat) & " " & _
                "                       And DateAdd(d, -1, SR.RqstDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                "       ) "
        ElseIf Val(arrParamString(24)) = 1 Then         ' Order Booking - Receipt Period
            strValue2 = IIf(Trim(strPOMIS2View) <> "", "POMIS2.OrdBookDt", "POMIS.OrdBookDt")
        ElseIf Val(arrParamString(24)) = 8 Then         ' Confirm Delivery Date
            strValue2 = "POItemHdr.ConfirmDelDt"
        ElseIf Val(arrParamString(24)) = 9 Then         ' Latest
            strValue2 = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
        ElseIf Val(arrParamString(24)) = 3 Then         ' Ex Factory
            strValue2 = "POItemHdr.ExFactory"
        ElseIf Val(arrParamString(24)) = 10 Then
            strValue2 = "ISNULL(POItemHdr.DeliveryDt,'')"
        Else                                            ' Shippment - Target / Actual
            strValue2 = IIf(Trim(strPOMIS2View) <> "", "POMIS2.Dt", "POMIS.Dt")
        End If
        If Trim(strValue2) <> "" Then
            strDateField = strValue2
            'strWhere &= " And " & strValue2 & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(intStartDateIndex), MISReportFx.DateFormat) & " " & _
            '    " And DateAdd(d, -1, " & strValue2 & " ) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(intEndDateIndex), MISReportFx.DateFormat) & " "

            sWhereDate = " And " & strValue2 & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(1), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, " & strValue2 & " ) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            'strWhere &= sWhereDate
        End If
        ' ------------------------------------------------------------------

        ' -- Where Clause --------------------------------------------------
        'Select Case Val(arrParamString(21))
        '    Case 11                 ' Open Only
        '        strWhere &= " And POMIS.Status = 0 "
        '    Case 50                 ' Cancelled POs only
        '        strWhere &= " And POMIS.Status = 50 "
        '    Case 80                 ' Pending POs Only
        '        strWhere &= " And POMIS.Status = '00' "
        '    Case 65                 ' Shipped Only
        '        strWhere &= " And POMIS.Status = 65 "
        '    Case 75                 ' Shipped Only
        '        strWhere &= " And POMIS.Status in (0,20,50,65)"
        '    Case Else               ' Total Business
        '        strWhere &= " And POMIS.Status in (0,65) "
        'End Select

        Select Case Val(arrParamString(21))
            Case 11                 ' Open Only
                sWhereRptType = " And POMIS.Status = 0 "
            Case 50                 ' Cancelled POs only
                sWhereRptType = " And POMIS.Status = 50 "
            Case 80                 ' CANCEL WITH SHORT SHIPMENT
                sWhereRptType = " And POMIS.Status=65 And POMIS.Qty<POMIS.AQTY "
            Case 65                 ' Shipped Only
                sWhereRptType = " And POMIS.Status = 65 "
            Case 75                 ' Shipped Only
                sWhereRptType = " And POMIS.Status in (0,20,50,65)"
            Case Else               ' Total Business
                sWhereRptType = " And POMIS.Status in (0,65) "
        End Select

        ' ------------------------------------------------------------------

        ' -- PO Types ------------------------------------------------------
        If Val(arrParamString(22)) > 0 Then
            If Val(arrParamString(22)) = 1 Then
                strWhere &= " And Convert(int, POHdr.POType) <= 1 "
            Else
                strWhere &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
            End If
        End If
        strWhere &= " And Convert(int, POHdr.POType) < 50 "
        If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            strWhere &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If
        ' ------------------------------------------------------------------


        ' =================== Build View ==========================================================================
        strGroupQuery = " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
             " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
             " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
             " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
             " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
             " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
             " " & IIf(Trim(strXValueIDs(3)) = "", "''", Trim(strXValueIDs(3))) & " As ColumnID, " & _
             " " & IIf(Trim(strXValue(3)) = "", "''", Trim(strXValue(3))) & " As ColumnName, "

        ' -- Build Qty or Values View --------------------------------------
        strView = " Select "

        strView &= strGroupQuery

        strValue = "" : strValue1 = ""
        If Trim(arrParamString(6)) <> "" Then strValue = " AND DateAdd(d, -1, " & IIf(Trim(strPOMIS2View) <> "", "POMIS2.OrdBookDt", "POMIS.OrdBookDt") & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(6), MISReportFx.DateFormat) & " "
        If Trim(arrParamString(5)) <> "" Then strValue1 = " AND DateAdd(d, -1, " & IIf(Trim(strPOMIS2View) <> "", "POMIS2.OrdBookDt", "POMIS.OrdBookDt") & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(5), MISReportFx.DateFormat) & " "
        strView &= " YValue1 = (CASE When " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(1), MISReportFx.DateFormat) & " " & _
            "                               And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(4), MISReportFx.DateFormat) & " " & _
            "                   Then " & strYValue & " Else 0 End), " & _
            " YValue2 = (CASE When " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
            "                               And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
            "                   Then " & strYValue & " Else 0 End), " & _
            " YValue3 = 0, " & _
            " Qty1 = (CASE When " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(1), MISReportFx.DateFormat) & " " & _
            "                               And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(4), MISReportFx.DateFormat) & " " & _
            "                   Then ISNULL(" & strQtyField & ",0) Else 0 End), " & _
            " Qty2 = (CASE When " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
            "                               And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
            "                   Then ISNULL(" & strQtyField & ",0) Else 0 End), " & _
            " Qty3 = 0, " & _
            " " & _
            " POID1 = (CASE When " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(1), MISReportFx.DateFormat) & " " & _
            "                               And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(4), MISReportFx.DateFormat) & " " & _
            "                   Then POHdr.PRowID Else NULL End), " & _
            " POID2 = (CASE When " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
            "                               And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
            "                   Then POHdr.PRowID Else NULL End), " & _
            " POID3 = NULL, " & _
            " " & _
            " ItemID1 = (CASE When " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(1), MISReportFx.DateFormat) & " " & _
            "                               And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(4), MISReportFx.DateFormat) & " " & _
            "                   Then " & IIf(Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~67")) > 0, "ISNULL(POItemHdr.pRowID,'')", "POItemHdr.ItemID") & " Else NULL End), " & _
            " ItemID2 = (CASE When " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
            "                               And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
            "                   Then " & IIf(Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~67")) > 0, "ISNULL(POItemHdr.pRowID,'')", "POItemHdr.ItemID") & " Else NULL End), " & _
            " ItemID3 = NULL, " & _
            " Convert(datetime,null) As YDateStart, Convert(datetime,null) As YDateEnd, 0 As ShipCount, 0 As ShipValue, 0 As OnTimeCount, " & _
            " 0 As SocialMarksObtained, 0 As SocialAuditCount, 0 As QualityMarksObtained, 0 As QualityAuditCount, 0 As EnvironmentMarksObtained, 0 As EnvironmentAuditCount, " & _
            " 0 As ClaimMarksObtained, 0 As ClaimAuditCount, 0 As InspCount, 0 InspCountBuyer, 0 As InspCountVendor " & Environment.NewLine

        strView &= " From POMISSummary2 POMIS " & Environment.NewLine & _
            " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & Environment.NewLine & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & Environment.NewLine & _
            " " & strJoinON & " " & Environment.NewLine & _
            " " & strJoin_ShipBreakup & " " & Environment.NewLine & _
            " Where 1=1 " & strAmountWiseFilter & " " & strWhere & " " & sWhereRptType & " " & sWhereDate & " " & strAddOnWhere & " " & Environment.NewLine
        ' ------------------------------------------------------------------


        ' -- Build Current Period View -------------------------------------
        If (ShipmentBreakUp) Then
            ' (2) ==> Order Booling Date - CustomerPODate,
            ' (11) ==> Shipment Target - Delivery Date ,
            ' (4) ==> Shipped Date - Invoice Date (Goods Receiving Date)
            strPOMIS2View = MISReportFx.GetPOMISView(Val(arrParamString(25)), 2, 11, 4, ShipmentBreakUp, arrParamString(5), arrParamString(6))
            strJoin_ShipBreakup = " Inner Join (" & strPOMIS2View & ") POMIS2 on POMIS2.POItemHdrID = POMIS.POItemHdrID "
        End If

        sWhereDate = " And " & strValue2 & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(5), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, " & strValue2 & " ) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(6), MISReportFx.DateFormat) & " "


        Select Case Val(arrParamString(25))
            Case 11                 ' Open Only
                sWhereRptType = " And POMIS.Status = 0 "
            Case 50                 ' Cancelled POs only
                sWhereRptType = " And POMIS.Status = 50 "
            Case 80                 ' CANCEL WITH SHORT SHIPMENT
                sWhereRptType = " And POMIS.Status=65 And POMIS.Qty<POMIS.AQTY "
            Case 65                 ' Shipped Only
                sWhereRptType = " And POMIS.Status = 65 "
            Case 75                 ' Shipped Only
                sWhereRptType = " And POMIS.Status in (0,20,50,65)"
            Case Else               ' Total Business
                sWhereRptType = " And POMIS.Status in (0,65) "
        End Select


        strView &= Environment.NewLine & " UNION ALL " & Environment.NewLine

        strView &= " Select "

        strView &= strGroupQuery

        strValue = "" : strValue1 = ""
        If Trim(arrParamString(6)) <> "" Then strValue = " AND DateAdd(d, -1, " & IIf(Trim(strPOMIS2View) <> "", "POMIS2.OrdBookDt", "POMIS.OrdBookDt") & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(6), MISReportFx.DateFormat) & " "
        If Trim(arrParamString(5)) <> "" Then strValue1 = " AND DateAdd(d, -1, " & IIf(Trim(strPOMIS2View) <> "", "POMIS2.OrdBookDt", "POMIS.OrdBookDt") & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(5), MISReportFx.DateFormat) & " "
        strView &= " YValue1 = 0, " & _
            " YValue2 =0, " & _
            " YValue3 = (CASE When " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(5), MISReportFx.DateFormat) & " " & _
            "                               And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(6), MISReportFx.DateFormat) & " " & _
            "                   Then " & strYValue & " Else 0 End), " & _
            " Qty1 = 0, " & _
            " Qty2 = 0, " & _
            " Qty3 = (CASE When " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(5), MISReportFx.DateFormat) & " " & _
            "                               And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(6), MISReportFx.DateFormat) & " " & _
            "                   Then ISNULL(" & strQtyField & ",0) Else 0 End), " & _
            " " & _
            " POID1 = NULL, " & _
            " POID2 = NULL, " & _
            " POID3 = (CASE When " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(5), MISReportFx.DateFormat) & " " & _
            "                               And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(6), MISReportFx.DateFormat) & " " & _
            "                   Then POHdr.PRowID Else NULL End), " & _
            " " & _
            " ItemID1 = NULL, " & _
            " ItemID2 = NULL, " & _
            " ItemID3 = (CASE When " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(5), MISReportFx.DateFormat) & " " & _
            "                               And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(6), MISReportFx.DateFormat) & " " & _
            "                   Then " & IIf(Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~67")) > 0, "ISNULL(POItemHdr.pRowID,'')", "POItemHdr.ItemID") & " Else NULL End), " & _
            " Convert(datetime,null) As YDateStart, Convert(datetime,null) As YDateEnd, 0 As ShipCount, 0 As ShipValue, 0 As OnTimeCount, " & _
            " 0 As SocialMarksObtained, 0 As SocialAuditCount, 0 As QualityMarksObtained, 0 As QualityAuditCount, 0 As EnvironmentMarksObtained, 0 As EnvironmentAuditCount, " & _
            " 0 As ClaimMarksObtained, 0 As ClaimAuditCount, 0 As InspCount, 0 InspCountBuyer, 0 As InspCountVendor " & Environment.NewLine

        strView &= " From POMISSummary2 POMIS " & Environment.NewLine & _
            " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & Environment.NewLine & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & Environment.NewLine & _
            " " & strJoinON & " " & Environment.NewLine & _
            " " & strJoin_ShipBreakup & " " & Environment.NewLine & _
            " Where 1=1 " & strAmountWiseFilter & " " & strWhere & " " & sWhereRptType & " " & sWhereDate & " " & strAddOnWhere & " " & Environment.NewLine
        ' ------------------------------------------------------------------


        ' -- Build Inspection View -------------------------------------------        
        strViewInspCount = " Select "

        strViewInspCount &= strGroupQuery

        strViewInspCount &= " YValue1 = 0, YValue2 = 0, YValue3 = 0, Qty1 = 0, Qty2 = 0, Qty3 = 0, POID1 = NULL, POID2 = NULL, POID3 = NULL, " & _
            " ItemID1 = NULL, ItemID2 = NULL, ItemID3 = NULL, Convert(datetime,null) As YDateStart, Convert(datetime,null) As YDateEnd, 0 As ShipCount, " & _
            " 0 As ShipValue, OnTimeCount = 0, " & _
            " 0 As SocialMarksObtained, 0 As SocialAuditCount, 0 As QualityMarksObtained, 0 As QualityAuditCount, 0 As EnvironmentMarksObtained, 0 As EnvironmentAuditCount, " & _
            " 0 As ClaimMarksObtained, 0 As ClaimAuditCount, " & _
            " POItemHdr.Qty * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price) As InspCount, " & _
            " Case When ISNULL(ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt), getDate()) >= ISNULL(q.FinalInspDt, getDate()) Then ISNULL(q.AcceptedQty,0) * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price) Else 0 End As InspCountBuyer, " & _
            " Case When ISNULL(POItemHdr.ExFactory, getDate()) >= ISNULL(q.FinalInspDt, getDate()) Then ISNULL(q.AcceptedQty,0) * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price) Else 0 End As InspCountVendor "

        strViewInspCount &= " From POMISSummary2 POMIS " & Environment.NewLine & _
           " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & Environment.NewLine & _
           " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & Environment.NewLine & _
           " Left Join" & _
           " (" & _
           "   Select Max(QRHdr.InspectionDt) As FinalInspDt, Sum(dtl.AcceptedQty) As AcceptedQty, POdtl.POItemHDrID " & _
           "   From QRFeedbackHdr QRHdr " & _
           "   Inner Join QRPOItemHdr hdr On hdr.QRHdrID = QRHdr.pRowID " & _
           "   Inner Join QRPOItemDtl dtl On dtl.QRPOItemHdrID = hdr.pRowID " & _
           "   Inner Join POItemDtl POdtl On POdtl.pRowID = dtl.POItemDtlRowID " & _
           "   Where QRHdr.ActivityID = 'SYS0000003'" & _
           "   Group By POdtl.POItemHDrID " & _
           " ) q On q.POItemHDrID = POItemHdr.pRowID " & _
           " " & strJoinON & " " & Environment.NewLine & _
           " Where 1=1 " & strAmountWiseFilter & " " & strWhere & " " & sWhereRptType & " " & sWhereDate.Replace("POMIS2.Dt", "POMIS.Dt") & " " & strAddOnWhere & " " & Environment.NewLine

        ' ------------------------------------------------------------------


        ' -- Build Shipment View -------------------------------------------        
        strViewShipmentCount = " Select "

        strViewShipmentCount &= strGroupQuery

        strViewShipmentCount &= " YValue1 = 0, YValue2 = 0, YValue3 = 0, Qty1 = 0, Qty2 = 0, Qty3 = 0, POID1 = NULL, POID2 = NULL, POID3 = NULL, " & _
            " ItemID1 = NULL, ItemID2 = NULL, ItemID3 = NULL, Convert(datetime,null) As YDateStart, Convert(datetime,null) As YDateEnd, " & strYValue.Replace("POMIS2.Value", "POMIS.Value") & " As ShipCount, " & _
            " " & strYValue.Replace("POMIS2.Value", "POMIS.Value") & " As ShipValue, " & _
            " OnTimeCount = Case When ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ConfirmDelDt,POMIS.Dt)) >= POMIS.Dt Then " & strYValue.Replace("POMIS2.Value", "POMIS.Value") & " Else 0 End, " & _
            " 0 As SocialMarksObtained, 0 As SocialAuditCount, 0 As QualityMarksObtained, 0 As QualityAuditCount, 0 As EnvironmentMarksObtained, 0 As EnvironmentAuditCount, " & _
            " 0 As ClaimMarksObtained, 0 As ClaimAuditCount, 0 As InspCount, 0 InspCountBuyer, 0 As InspCountVendor "

        strViewShipmentCount &= " From POMISSummary2 POMIS " & Environment.NewLine & _
            " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & Environment.NewLine & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & Environment.NewLine & _
            " " & strJoinON & " " & Environment.NewLine & _
            " Where 1=1 And POMIS.Status = 65 " & strAmountWiseFilter & " " & strWhere & " " & sWhereDate.Replace("POMIS2.Dt", "POMIS.Dt") & " " & strAddOnWhere & " " & Environment.NewLine

        ' ------------------------------------------------------------------

        ' -- Build Compliance View -----------------------------------------
        strViewCompliance = " Select "

        strViewCompliance &= "'' As GroupID1, '' As GroupName1, '' As GroupID2, " & _
            "'' As GroupName2, ISNULL(comp.VendorID, '') As GroupID3, ISNULL(ven.DisplayName,'[Vendor not Specified]') As GroupName3, '' As ColumnID, '' As ColumnName, "

        strViewCompliance &= " YValue1 = 0, YValue2 = 0, YValue3 = 0, Qty1 = 0, Qty2 = 0, Qty3 = 0, POID1 = NULL, POID2 = NULL, POID3 = NULL, " & _
            " ItemID1 = NULL, ItemID2 = NULL, ItemID3 = NULL, Convert(datetime,null) As YDateStart, Convert(datetime,null) As YDateEnd, 0 As ShipCount, " & _
            " 0 As ShipValue, 0 As OnTimeCount, " & _
            " Case When c.Descr = 'Social' Then (ISNULL(cDtl.TotalObtMarks,0) * 100) / ISNULL(cDtl.TotalMaxMarks,1) Else 0 End As SocialMarksObtained, " & _
            " Case When c.Descr = 'Social' Then 1 Else 0 End As SocialAuditCount, " & _
            " Case When c.Descr = 'Quality' Then (ISNULL(cDtl.TotalObtMarks,0) * 100) / ISNULL(cDtl.TotalMaxMarks,1) Else 0 End As QualityMarksObtained, " & _
            " Case When c.Descr = 'Quality' Then 1 Else 0 End As QualityAuditCount, " & _
            " Case When c.Descr = 'Environment' Then (ISNULL(cDtl.TotalObtMarks,0) * 100) / ISNULL(cDtl.TotalMaxMarks,1) Else 0 End As EnvironmentMarksObtained, " & _
            " Case When c.Descr = 'Environment' Then 1 Else 0 End As EnvironmentAuditCount, " & Environment.NewLine & _
            " Case When c.Descr = 'Claim' Then (ISNULL(cDtl.TotalObtMarks,0) * 100) / ISNULL(cDtl.TotalMaxMarks,1) Else 0 End As ClaimMarksObtained, " & _
            " Case When c.Descr = 'Claim' Then 1 Else 0 End As ClaimAuditCount, " & Environment.NewLine & _
            " 0 As InspCount, 0 InspCountBuyer, 0 As InspCountVendor " & Environment.NewLine

        strViewCompliance &= " From AssoComplianceDetail cDtl " & Environment.NewLine & _
            "  Inner Join AssoComplianceHeader comp On comp.pRowID = cDtl.HdrID " & Environment.NewLine & _
            "  Inner Join ComplianceHeader c ON c.pRowID = cDtl.ComplianceRowID " & Environment.NewLine & _
            "  Inner Join AssoHeader ven On ven.pRowID = comp.VendorID " & Environment.NewLine & _
            "  Inner Join ComplianceHeader cHdr ON cHdr.pRowID = comp.ComplianceID And cHdr.Descr = 'Compliance' " & Environment.NewLine & _
            " Inner Join " & Environment.NewLine & _
            " (" & Environment.NewLine & _
            "       Select POHdr.VendorID, POHdr.CustomerID " & Environment.NewLine & _
            "       From POMISSummary2 POMIS " & Environment.NewLine & _
            "       Inner Join POHdr on POHdr.pRowID = POMIS.POID " & Environment.NewLine & _
            "       Inner Join POItemHdr On POItemHdr.POID = POHdr.pRowID " & Environment.NewLine & _
            "       Where 1=1 " & sWhereRptType & " " & strAmountWiseFilter & " " & strWhere & " " & sWhereDate.Replace("POMIS2.Dt", "POMIS.Dt") & " " & strAddOnWhere & " " & Environment.NewLine & _
            "       Group By POHdr.VendorID, POHdr.CustomerID " & Environment.NewLine & _
            " ) t On t.VendorID = comp.VendorID And ISNULL(comp.CustomerID,t.CustomerID) = t.CustomerID " & Environment.NewLine & _
            " Where 1=1 And comp.AuditDate >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(5), MISReportFx.DateFormat) & _
            " And DateAdd(d, -1, comp.AuditDate) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(6), MISReportFx.DateFormat)

        ' ------------------------------------------------------------------


        '' -- Build Claim View ----------------------------------------------
        'strViewClaim = " Select "

        'strViewClaim &= "'' As GroupID1, '' As GroupName1, '' As GroupID2, " & _
        '    "'' As GroupName2, ISNULL(cHdr.VendorID, '') As GroupID3, ISNULL(ven.DisplayName,'[Vendor not Specified]') As GroupName3, '' As ColumnID, '' As ColumnName, "

        'strViewClaim &= " YValue1 = 0, YValue2 = 0, YValue3 = 0, Qty1 = 0, Qty2 = 0, Qty3 = 0, POID1 = NULL, POID2 = NULL, POID3 = NULL, " & _
        '    " ItemID1 = NULL, ItemID2 = NULL, ItemID3 = NULL, Convert(datetime,null) As YDateStart, Convert(datetime,null) As YDateEnd, 0 As ShipCount, " & _
        '    " 0 As ShipValue, 0 As OnTimeCount, " & _
        '    " 0 As SocialMarksObtained, 0 As SocialAuditCount, 0 As QualityMarksObtained, 0 As QualityAuditCount, 0 As EnvironmentMarksObtained, 0 As EnvironmentAuditCount, " & _
        '    " ISNULL(cHdr.ClaimAmt,0) * " & strYValueDivisor & " As ClaimAmt " & Environment.NewLine

        'strViewClaim &= " From ClaimHdr cHdr " & Environment.NewLine & _
        '    " Inner Join AssoHeader ven On ven.pRowID = cHdr.VendorID " & Environment.NewLine & _
        '    " Inner Join " & Environment.NewLine & _
        '    " (" & Environment.NewLine & _
        '    "       Select cHdr.pRowID " & Environment.NewLine & _
        '    "       From POMISSummary2 POMIS " & Environment.NewLine & _
        '    "       Inner Join POHdr on POHdr.pRowID = POMIS.POID " & Environment.NewLine & _
        '    "       Inner Join POItemHdr POIH On POIH.POID = POHdr.pRowID " & Environment.NewLine & _
        '    "       Inner Join InvoicePoDtl iDtl On iDtl.POItemHdrID = POIH.pRowID " & Environment.NewLine & _
        '    "       Inner Join InvoiceHdr iHdr On iHdr.pRowID = iDtl.InvHdrID " & Environment.NewLine & _
        '    "       Inner Join ClaimInv cInv On cInv.InvID = iHdr.pRowID " & Environment.NewLine & _
        '    "       Inner Join ClaimHdr cHdr On cHdr.pRowID = cInv.ClaimHdrID " & Environment.NewLine & _
        '    "       Where 1=1 And POMIS.Status = 65 " & strAmountWiseFilter & " " & strWhere & " " & sWhereDate.Replace("POMIS2.Dt", "POMIS.Dt") & " " & strAddOnWhere & " " & Environment.NewLine & _
        '    "       Group By cHdr.pRowID " & Environment.NewLine & _
        '    " ) t On t.pRowID = cHdr.pRowID " & Environment.NewLine & _
        '    " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(cHdr.Currency,'') " & _
        '    " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
        '    " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
        '    "               And " & IIf(Val(arrParamString(30)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & _
        '    "               And gdCurr1.ConvDate <= cHdr.ClaimDt " & _
        '    "           Order by ConvDate Desc) "


        '' ------------------------------------------------------------------

        ' =========================================================================================================



        ' =================== Build Main Queries ==================================================================
        strQuery = " Select tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, tbl.ColumnID, tbl.ColumnName, " & _
            " SUM(tbl.YValue1) As YValue1, SUM(tbl.YValue2) As YValue2, SUM(tbl.YValue3) As YValue3, 0 As TotalValue, " & _
            " SUM(tbl.Qty1) As Qty1, SUM(tbl.Qty2) As Qty2, SUM(tbl.Qty3) As Qty3, " & _
            " Count(Distinct tbl.ItemID1) As ItemCount1, Count(Distinct tbl.ItemID2) As ItemCount2, Count(Distinct tbl.ItemID3) As ItemCount3, " & _
            " Count(Distinct tbl.POID1) As POCount1, Count(Distinct tbl.POID2) As POCount2, Count(Distinct tbl.POID3) As POCount3," & _
            " tbl.YDateStart, tbl.YDateEnd, SUM(tbl.ShipCount) As ShipCount, SUM(tbl.ShipValue) As ShipValue, SUM(tbl.OnTimeCount) As OnTimeCount, " & _
            " Sum(tbl.SocialMarksObtained) As SocialMarksObtained, Sum(tbl.SocialAuditCount) As SocialAuditCount, " & _
            " Sum(tbl.QualityMarksObtained) As QualityMarksObtained, Sum(tbl.QualityAuditCount) As QualityAuditCount, " & _
            " Sum(tbl.EnvironmentMarksObtained) As EnvironmentMarksObtained, Sum(tbl.EnvironmentAuditCount) As EnvironmentAuditCount, " & _
            " Sum(tbl.ClaimMarksObtained) As ClaimMarksObtained, Sum(tbl.ClaimAuditCount) As ClaimAuditCount, " & _
            " Sum(tbl.InspCount) As InspCount, Sum(tbl.InspCountBuyer) As InspCountBuyer, Sum(tbl.InspCountVendor) As InspCountVendor " & _
            " From ( " & Environment.NewLine & _
                    strView & Environment.NewLine & _
            " UNION ALL " & Environment.NewLine & _
                    strViewInspCount & Environment.NewLine & _
            " UNION ALL " & Environment.NewLine & _
                    strViewShipmentCount & Environment.NewLine

        ' Add Compliance View Only if First Level is Vendor
        'If Val(arrParamString(33)) = 11 AndAlso Val(arrParamString(34)) = 0 AndAlso Val(arrParamString(35)) = 0 Then    ' 11 = Vendor
        strQuery &= " UNION ALL " & Environment.NewLine & _
                strViewCompliance & Environment.NewLine
        'strQuery &= " UNION ALL " & Environment.NewLine & _
        '                    strViewClaim & Environment.NewLine
        'End If

        strQuery &= " ) tbl " & _
            " Group by tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, " & _
            "       tbl.ColumnID, tbl.ColumnName, tbl.YDateStart, tbl.YDateEnd " & _
            " Order By YValue3 desc, YValue2 desc, YValue1 desc, tbl.GroupName1, tbl.GroupName2, TotalValue Desc, tbl.GroupName3, YDateStart, YDateEnd, tbl.ColumnName "

        ' =========================================================================================================

        ' =================== Build Column Queries ================================================================
        strQuery &= "           " & Chr(253) & "            " & _
            " Select tbl.ColumnID, tbl.ColumnName " & _
            " From ( " & strView & " ) tbl " & _
            " Group by tbl.ColumnID, tbl.ColumnName Order By ColumnID, ColumnName "
        ' =========================================================================================================

        ' =================== Build Rating Queries ================================================================
        strQuery &= "           " & Chr(253) & "            " & _
            " Select MainID, numVal1 As Rating, numVal2 As Value, 0 As Diff, SubDescr " & _
            " From GenMst " & _
            " Where GenID = '600'" & _
            " Order by Rating desc "
        ' =========================================================================================================

        ' =================== Build Weightage Queries =============================================================
        strQuery &= "           " & Chr(253) & "            " & _
            " Select ISNULL(VRating_OnTimeShip, .6) As VRating_OnTimeShip, ISNULL(VRating_Claim, .2) As VRating_Claim, ISNULL(VRating_Quality, .1) As VRating_Quality, " & _
            " ISNULL(VRating_Social, .05) As VRating_Social, ISNULL(VRating_Environment, .05) As VRating_Environment " & _
            " From CompanyMaster  "

        ' =========================================================================================================

        Return strQuery
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String

        strSelQry = ""

        ' -- Team Filter --------------------------------------------------
        strSelQry &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
        ' -- End - Team Filter --------------------------------------------

        ' -- Order Type ---------------------------------------------------
        If Val(arrParamString(26)) > 0 Then
            strSelQry &= " and POHdr.OrderType = " & (Val(arrParamString(26)) - 1) & " "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Order Type: " & IIf(Val(arrParamString(26)) = 3, "Promotional", IIf(Val(arrParamString(26)) = 2, "Repeat", "Initial"))
        End If
        ' -- End - Order Type ---------------------------------------------

        ' -- Color Code ---------------------------------------------------
        If Val(arrParamString(27)) > 0 Then
            strSelQry &= " And POHdr.ColorID = " & (Val(arrParamString(27)) - 1) & " "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "PO Color Level: " & IIf(Val(arrParamString(27)) = 3, "Green", IIf(Val(arrParamString(27)) = 2, "Yellow", "Red"))
        End If
        ' -- End - Color Code ---------------------------------------------

        ' -- PO Level -----------------------------------------------------
        If Trim(arrParamString(28)) <> "" Then
            strSelQry &= " And POHdr.POLevelID = '" & Trim(arrParamString(28)) & "' "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "PO Level: " & MISReportFx.FrontObject.RetrieveInfo("GenMst", "pGenRowID = '" & Trim(arrParamString(28)) & "' ", "MainDescr")
        End If
        ' -- End - PO Level -----------------------------------------------

        ' -- Item Repeat Status -------------------------------------------
        If Val(arrParamString(32)) > 0 Then
            strSelQry &= " And ISNULL(POItemHdr.ItemRepeat,dbo.IsSKURepeat(POItemHdr.pRowID)) " & IIf(Val(arrParamString(32)) = 1, " < 1", " > 0") & " "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "" & IIf(Val(arrParamString(32)) = 1, "New", "Repeat") & " Items"
        End If
        ' -- End - Color Code ---------------------------------------------

        ' -- Item ID ------------------------------------------------------
        If Trim(arrParamString(60)) <> "" Then
            strSelQry &= " And POItemHdr.ItemID = '" & Trim(arrParamString(60)) & "' "
        End If
        ' -- End - PO Level -----------------------------------------------

        ' -- Quick Search --------------------------------------------------
        If Trim(arrParamString(47)) <> "" Then
            strSelQry &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
            " Or POHdr.IIPONo like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
            " Or POHdr.pRowID like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
            " Or POHdr.pRowID like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(Trim(arrParamString(47))), 3), "'", "''") & "%' " & _
            " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
            " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
            " Or POItemHdr.UPCNo like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
            " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
            " " & IIf(Trim(strXValue(0)) = "", "", " Or " & Trim(strXValue(0)) & " like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' ") & " " & _
            " " & IIf(Trim(strXValue(1)) = "", "", " Or " & Trim(strXValue(1)) & " like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' ") & " " & _
            " " & IIf(Trim(strXValue(2)) = "", "", " Or " & Trim(strXValue(2)) & " like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' ") & " " & _
            "   ) "
        End If
        ' ------------------------------------------------------------------

        ' -- Selection Criteria --------------------------------------------
        ' Customer; Buyer; Department; Customer Country
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", arrParamString(81))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##)")

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", arrParamString(82))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", arrParamString(86))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(87), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")

        ' Product Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Product Sub-Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", arrParamString(90), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Product
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(91), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        'Customer Group
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ISNULL(AH.GroupID, POHdr.CustomerID)", arrParamString(116), "POHdr.CustomerID in (Select AH.pRowID From AssoHeader AH " & _
            " Where AH.pRowID = POHdr.CustomerID  ##WHERE##)")

        ' Vendor Group
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ISNULL(AH.GroupID, POHdr.VendorID)", arrParamString(117), "POHdr.VendorID in (Select AH.pRowID From AssoHeader AH " & _
            " Where AH.pRowID = POHdr.VendorID  ##WHERE##)")

        ' Team; MR; QR; LR; QPA
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(92))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(93))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", arrParamString(94))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", arrParamString(95))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", arrParamString(96))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", arrParamString(97))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", arrParamString(98))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", arrParamString(99))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", arrParamString(100))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", arrParamString(101))

        ' Base Material Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(102), strValue)

        ' Base Material
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", arrParamString(103), strValue)

        ' Production Route
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.TnAID", arrParamString(104), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Composition
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ComposID", arrParamString(105), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Quota Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.QCatgID", arrParamString(106), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Ship Via
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID", arrParamString(107))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", arrParamString(108))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", arrParamString(109))

        ' Project Name
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", arrParamString(110))

        ' Company 
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CompanyID", arrParamString(111))

        '  Factory 
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID2", arrParamString(112))

        '' Team Coordinator
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("th.CoUserID", arrParamString(112), "POHdr.TeamID in (Select th.pRowID From TeamHdr th " & _
        '    " Where th.pRowID = POHdr.TeamID ##WHERE##)")
        ' -- End - Selection Criteria ----------------------------

        Return strSelQry
    End Function
#End Region

#Region " Support Functions "
    Private Function GetDateCaption() As String
        Select Case Val(arrParamString(24))
            Case 1 : Return "Order Booking"
            Case 2 : Return "Sampling"
            Case 8 : Return Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22"))
            Case 9 : Return "Latest " & Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22"))
            Case Else : Return "Shipment Target / Actual"
        End Select
    End Function
    Private Function SetRowData() As String
        Dim strSRJoinON As String
        Dim colXValue As Collection

        strSRJoinON = ""
        ' -- Check for duplicacy -------------------------------------------
        If Val(arrParamString(35)) = Val(arrParamString(34)) Or Val(arrParamString(35)) = Val(arrParamString(33)) Then arrParamString(35) = 0
        If Val(arrParamString(34)) = Val(arrParamString(33)) Then arrParamString(34) = 0

        '' Column
        If MISReportFx.RepID <> "MIS090" Or Val(arrParamString(39)) = Val(arrParamString(35)) _
            Or Val(arrParamString(39)) = Val(arrParamString(34)) _
            Or Val(arrParamString(39)) = Val(arrParamString(33)) Then arrParamString(39) = 0
        ' ------------------------------------------------------------------

        ' -- Shift None Value ----------------------------------------------
        'strXValueIdx(3) = Val(arrParamString(39))     ' 18
        strXValueIdx(2) = Val(arrParamString(35))     ' 14
        strXValueIdx(1) = Val(arrParamString(34))     ' 13
        strXValueIdx(0) = Val(arrParamString(33))     ' 12

        If Val(strXValueIdx(1)) <= 0 Then
            strXValueIdx(1) = Val(strXValueIdx(0))
            strXValueIdx(0) = 0
        End If
        If Val(strXValueIdx(2)) <= 0 Then
            strXValueIdx(2) = Val(strXValueIdx(1))
            strXValueIdx(1) = Val(strXValueIdx(0))
            strXValueIdx(0) = 0
        End If
        ' ------------------------------------------------------------------

        ' ---- Determine Report Level --------------------------------------
        intReportLevel = 3
        If strXValueIdx(0) <= 0 Then intReportLevel -= 1
        If strXValueIdx(1) <= 0 Then intReportLevel -= 1
        blnPrintDetail = MISReportFx.RepID = "MIS088" And Val(arrParamString(38)) > 5
        intTopN = 0 : If MISReportFx.RepID = "MIS088" And Not blnPrintDetail Then intTopN = Val(arrParamString(48))
        ' ------------------------------------------------------------------

        ' ---- Set Business Target -----------------------------------------
        intBusinessTarget = 0
        If (strXValueIdx(0) = 1 And strXValueIdx(1) = 2) _
                Or (strXValueIdx(0) = 0 And strXValueIdx(1) = 1 And strXValueIdx(2) = 2) Then
            intBusinessTarget = 2
        ElseIf strXValueIdx(0) = 1 Or (strXValueIdx(0) = 0 And strXValueIdx(1) = 1) _
                    Or (strXValueIdx(0) = 0 And strXValueIdx(1) = 0 And strXValueIdx(2) = 1) Then
            intBusinessTarget = 1
        Else
            intBusinessTarget = 0
        End If
        ' ------------------------------------------------------------------

        ' -- Work on XValue 1 ----------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        strXCaption(2) = Trim(colXValue.Item("XValueCaption"))
        strXValue(2) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(2) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(2) = MISReportFx.GetXValueMapping(Val(strXValueIdx(2)))
        ' ------------------------------------------------------------------

        '' -- Work on XValue 4 ----------------------------------------------
        'colXValue = MISReportFx.GetXValue(Val(strXValueIdx(3)), 0, 0, 3)
        'strXCaption(3) = Trim(colXValue.Item("XValueCaption"))
        'strXValue(3) = Trim(colXValue.Item("XValueDs"))
        'strXValueIDs(3) = Trim(colXValue.Item("XValueID"))
        'strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        'strXValueSelIdx(3) = MISReportFx.GetXValueMapping(Val(strXValueIdx(3)))
        '' ------------------------------------------------------------------

        ' -- Make Row Data String ------------------------------------------
        strRowDataString = ""
        If Val(strXValueIdx(0)) > 0 Then strRowDataString &= "__" & strXValueIdx(0) & "__"
        If Val(strXValueIdx(1)) > 0 Then strRowDataString &= "__" & strXValueIdx(1) & "__"
        If Val(strXValueIdx(2)) > 0 Then strRowDataString &= "__" & strXValueIdx(2) & "__"
        ' ------------------------------------------------------------------

        Return strSRJoinON
    End Function
    Private Function BuildSelectionCriteriaMIS() As String
        Dim strSelCriteria, strValue As String
        Dim blnHTML As Boolean

        strValue = ""
        blnHTML = InStr("--6--8--10--", "-" & Format(Val(MISReportFx.OpenMode), "0") & "-") < 1
        strSelCriteria = MISReportFx.SelectionCriteriaFullText

        If Trim(MISReportFx.URepID) <> "" And Trim(MISReportFx.ReportFooter) <> "" Then
            strSelCriteria = MISReportFx.ReportFooter
        End If

        ' --- Handling Special Criteria, if any ------------------------
        If Trim(MISReportFx.URepID) = "" Then
            ' -- Period Range --------------------------------------------------
            strSelCriteria &= IIf(Trim(strSelCriteria) = "", "", "; ") & "Period: " & GetDateCaption()
            ' ------------------------------------------------------------------
        End If
        ' --------------------------------------------------------------
        If blnHTML Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
    End Function
    Private Function GetGroupID3(ByRef dt As DataTable, ByVal GroupID1 As String, ByVal GroupID2 As String, ByVal GroupName3 As String)
        If GroupName3 <> "[Others]" Then Return ""
        Dim dRow() As DataRow = dt.Select("GroupID1 = '" & GroupID1 & "' And GroupID2 = '" & GroupID2 & "' And GroupName3 = '" & GroupName3 & "'")
        Dim sVal, sTemp As String
        For i = 0 To dRow.Length - 1
            sTemp = dRow(i)("GroupID3").ToString()
            sVal &= IIf(InStr(sVal, sTemp) < 1, IIf(Trim(sVal) <> "", ",", "") & sTemp, "")
            dRow(i)("GroupID3") = "0000000000"
        Next
        Return sVal
    End Function
    Private Function GetPageChange(ByVal CurrentVal As Double, ByVal LastVal As Double) As Double
        Dim dblVariance As Double
        dblVariance = 0 : GetPageChange = 0
        If CurrentVal > 0 And LastVal > 0 Then
            dblVariance = CurrentVal - LastVal
            GetPageChange = System.Math.Round((dblVariance * 100) / LastVal, 2)
        End If
    End Function
    Private Function GetPage(ByVal dblValue As Double, ByVal dblCount As Double, ByVal MaxMarks As Double) As Double
        Dim dblPage = MaxMarks
        If dblCount > 0 Then
            dblPage = dblValue / dblCount
        End If
        Return dblPage
    End Function
    Private Function GetOverallRate(ByVal dblOverallPage As Double) As String
        If dblOverallPage > 4.0 Then
            GetOverallRate = "A"
        ElseIf dblOverallPage > 3.0 Then
            GetOverallRate = "B"
        ElseIf dblOverallPage > 2.0 Then
            GetOverallRate = "C"
        ElseIf dblOverallPage > 1.0 Then
            GetOverallRate = "D"
        ElseIf dblOverallPage >= 0.0 Then
            GetOverallRate = "E"
        End If
    End Function
    Private Function GetRating(ByVal ComplianceType As String, ByVal pAge As Double, ByRef dblOverallPage As Double, ByVal dblWeightage As Double) As Int16
        Dim rating As Int16
        rating = 0
        If dtRating.Rows.Count > 0 Then
            ' Fill Diff Column
            Dim i As Int16
            For i = 0 To dtRating.Rows.Count - 1
                dtRating.Rows(i)("Diff") = pAge - Val(dtRating.Rows(i)("Value"))
            Next
            Dim dr = dtRating.Select("MainID = '" & ComplianceType & "' And (" & pAge & " - Value >= 0)", "Diff, Rating Desc")
            If dr.Length > 0 Then
                rating = Val(dr(0)("Rating"))
            End If
        End If
        dblOverallPage = dblOverallPage + (rating * dblWeightage)
        Return rating
    End Function
    Private Sub LoadWeightage()
        If dtWeightage.Rows.Count > 0 Then
            dblWeightage_OnTime = Val(dtWeightage.Rows(0)("VRating_OnTimeShip"))
            dblWeightage_Claim = Val(dtWeightage.Rows(0)("VRating_Claim"))
            dblWeightage_Quality = Val(dtWeightage.Rows(0)("VRating_Quality"))
            dblWeightage_Social = Val(dtWeightage.Rows(0)("VRating_Social"))
            dblWeightage_Environment = Val(dtWeightage.Rows(0)("VRating_Environment"))
        Else
            dblWeightage_OnTime = 0.6 : dblWeightage_Claim = 0.2 : dblWeightage_Quality = 0.1 : dblWeightage_Social = 0.05 : dblWeightage_Environment = 0.05
        End If
    End Sub
    Private Function GetCaption() As String
        Dim arr = MISReportFx.SelectionCriteriaText.Split("|")
        If arr.Length < 2 Then Return ""
        GetCaption = ""
        If Val(arrParamString(33)) = 11 Then    ' Vendor
            If arr(0) = "" Then
                GetCaption = " (For all Customers)"
            Else
                GetCaption = " (For Customers - " & arr(0) & ")"
            End If
        End If
        If Val(arrParamString(33)) = 1 Then     ' Customer
            If arr(1) = "" Then
                GetCaption &= " (For all Vendors)"
            Else
                GetCaption &= " (For Vendors - " & arr(1) & ")"
            End If
        End If
    End Function
#End Region
End Class
