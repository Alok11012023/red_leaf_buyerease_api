Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration

Public Class POShipmentSummary
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp As DataTable

    Private arrParamString(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2), strRowDataString As String
    Private strMonth1, strMonth2, strDate1, strDate2, strFinYearID, strFinYearName, strJoinON As String '' dtYearOpen, dtYearClose, dtMonth, dtMonthEndDt, 
    Private intBusinessTarget, intReportLevel As Int16
    Private dtDate1, dtDate2, dtMonth As Date
    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep

        ' ---- Selection Criteria ------------------------------------
        arrParamString = MISReportFx.SelectionCriteria.Split("|")
        If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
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

        ' ---- Set Variables -----------------------------------------
        dtMonth = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(1), MISReportFx.DateFormat)
        dtDate1 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        dtDate2 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat)

        strMonth1 = MISReportFx.CommonFxn.DateCheck.DateToString(MISReportFx.CommonFxn.DateCheck.GetFirstDateOfMonth(dtMonth), MISReportFx.DateFormat)
        strMonth2 = MISReportFx.CommonFxn.DateCheck.DateToString(MISReportFx.CommonFxn.DateCheck.GetLastDateOfMonth(dtMonth), MISReportFx.DateFormat)
        strDate1 = MISReportFx.CommonFxn.DateCheck.DateToString(dtDate1, MISReportFx.DateFormat)
        strDate2 = MISReportFx.CommonFxn.DateCheck.DateToString(dtDate2, MISReportFx.DateFormat)
        'strDate1 = MISReportFx.CommonFxn.DateCheck.DateToString(MISReportFx.CommonFxn.DateCheck.GetFirstDateOfMonth(dtDate1), MISReportFx.DateFormat)
        'strDate2 = MISReportFx.CommonFxn.DateCheck.DateToString(MISReportFx.CommonFxn.DateCheck.GetLastDateOfMonth(dtDate2), MISReportFx.DateFormat)
        ' ------------------------------------------------------------

        ' ---- Get Fiscal Tear ------------------------------------------
        Dim colFinYr As Collection
        colFinYr = MISReportFx.CommonFxn.GetFiscalYear(strMonth2)
        strFinYearID = colFinYr.Item(1)
        strFinYearName = colFinYr.Item(2)
        ' ---------------------------------------------------------------

        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------------

    End Sub

    Public Sub GenerateMISReport()
        Dim i As Int16
        Dim strQry, strValue As String

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' ---- Build Query ----------------------------------------------
        strQry = " Select " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " 0 As BusinessProjection, " & _
            " ClosedMTDValue = SUM(Case When POMIS.Status = 65 And dbo.CDateInt(POMIS.Dt,6) = dbo.CDateInt('" & dtMonth.ToString("dd-MMM-yyyy") & "',6) " & _
            "                        Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End),  " & _
            " ClosedYTDValue = SUM(Case When POMIS.Status = 65 And dbo.CDateInt(POMIS.Dt,6) <= dbo.CDateInt('" & dtMonth.ToString("dd-MMM-yyyy") & "',6) " & _
            "                        Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End),  " & _
            " OpenOrderValue = SUM(Case When POMIS.Status = 0 Then POMIS.Value  * ISNULL(gdCurr.ConvUS,1) Else 0 End) " & _
            " From POMISSummary POMIS " & _
            " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
            " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
            " 	    And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			    Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
            "                   And gdCurr1.ConvUS > 0 And gdCurr1.ConvDate <= POMIS.Dt " & _
            "           Order by ConvDate Desc) " & _
            " " & strJoinON & " " & _
            " Where POMIS.Status in (0,65) "

        strQry &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
        ' ---------------------------------------------------------------

        ' -- Date Range -------------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1 : strValue = "POMIS.OrdBookDt"
            Case 2 : strValue = "POItemHdr.ConfirmDelDt"
            Case 3 : strValue = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
            Case Else : strValue = "POMIS.Dt"
        End Select
        strQry &= " And " & strValue & " BETWEEN " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(strDate1, MISReportFx.DateFormat) & " " & _
         "           And DateAdd(ss, -1, DateAdd(d, 1, " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(strDate2, MISReportFx.DateFormat) & ")) "
        ' ------------------------------------------------------------------

        ' -- PO Types ------------------------------------------------------
        If Val(arrParamString(22)) > 0 Then
            If Val(arrParamString(22)) = 1 Then
                strQry &= " And Convert(int, POHdr.POType) <= 1 "
            Else
                strQry &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
            End If
        End If
        strQry &= " And Convert(int, POHdr.POType) < 50 "
        If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            strQry &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If
        ' ------------------------------------------------------------------

        '' --- Handling Filter Criteria ---------------------------------
        ' Customer; Buyer; Department; Customer Country
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", arrParamString(81))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##)")

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", arrParamString(82))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", arrParamString(86))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(87), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")


        ' Product Category
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Product Sub-Category
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", arrParamString(90), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
             " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
             " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
             " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
             " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Product
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(91), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Team; MR; QR; LR; QPA
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(92))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(93))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", arrParamString(94))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", arrParamString(95))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", arrParamString(96))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", arrParamString(97))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", arrParamString(98))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", arrParamString(99))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", arrParamString(100))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", arrParamString(101))

        ' Base Material Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(102), strValue)

        ' Base Material
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", arrParamString(103), strValue)

        ' Production Route
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.TnAID", arrParamString(104), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Composition
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ComposID", arrParamString(105), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Quota Category
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.QCatgID", arrParamString(106), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Ship Via
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID", arrParamString(107))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", arrParamString(108))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", arrParamString(109))

        ' Project Name
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", arrParamString(110))

        '' 111 - Reserved

        ' Team Coordinator
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("th.CoUserID", arrParamString(112), "POHdr.TeamID in (Select th.pRowID From TeamHdr th " & _
            " Where th.pRowID = POHdr.TeamID ##WHERE##)")
        ' -- End - Selection Criteria ----------------------------


        ' -- Group by --------------------------------------------
        strValue = ""
        For i = 0 To 2
            If Trim(strXValueIDs(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValueIDs(i))
            If Trim(strXValue(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValue(i))
        Next
        If Trim(strValue) <> "" Then strQry &= " Group by " & strValue & " "
        ' -- End - Group by --------------------------------------

        ' strQry &= " Order by GroupName1, GroupName2, GroupName3 "
        ' ---------------------------------------------------------------

        ' -- Finalize Query ---------------------------------------------
        strQry = " Select tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, " & _
            " tbl.BusinessProjection, tbl.ClosedMTDValue, tbl.ClosedYTDValue, tbl.OpenOrderValue " & _
            " From (" & strQry & ") tbl " & _
            " Where tbl.BusinessProjection + tbl.ClosedMTDValue + tbl.ClosedYTDValue + tbl.OpenOrderValue > 0 "

        strQry &= "  Order by " & IIf(Trim(strXValue(0)) = "", "", " tbl.GroupName1, ") & _
            " " & IIf(Trim(strXValue(1)) = "", "", " tbl.GroupName2, ") & " " & _
            " " & IIf(Trim(strXValue(2)) = "", "", " tbl.GroupName3 ") & " "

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
        ReportGenerateBussinessSummary(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub
    Private Sub ReportGenerateBussinessSummary(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strDrillAnchor, strAnchor, strGroupString As String
        Dim dblAchive, dblBusinessTarget As Double
        Dim dblShipMTD, dblShipYTD, dblOpenOrder, dblTotalBussiness As Double
        Dim dblT2ShipMTD, dblT2ShipYTD, dblT2OpenOrder, dblT2TotalBussiness As Double
        Dim dblT1ShipMTD, dblT1ShipYTD, dblT1OpenOrder, dblT1TotalBussiness As Double
        Dim dblGShipMTD, dblGShipYTD, dblGOpenOrder, dblGTotalBussiness, dblGBusinessTarget As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        '----------------------------------------------------------

        FormatReportColumn(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0 : dblAchive = 0 : dblBusinessTarget = 0
        dblGShipMTD = 0 : dblGShipYTD = 0 : dblGOpenOrder = 0 : dblGTotalBussiness = 0 : dblGBusinessTarget = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : dblT1ShipMTD = 0 : dblT1ShipYTD = 0 : dblT1OpenOrder = 0 : dblT1TotalBussiness = 0

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : dblT2ShipMTD = 0 : dblT2ShipYTD = 0 : dblT2OpenOrder = 0 : dblT2TotalBussiness = 0
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))

                    ' ---- Get Values into Variables ------------------------------------------
                    dblShipMTD = dtTemp.Rows(i).Item("ClosedMTDValue") 
                    dblShipYTD = dtTemp.Rows(i).Item("ClosedYTDValue")
                    dblOpenOrder = dtTemp.Rows(i).Item("OpenOrderValue")
                    dblTotalBussiness = dtTemp.Rows(i).Item("ClosedYTDValue") + dtTemp.Rows(i).Item("OpenOrderValue")

                    dblBusinessTarget = 0
                    If intBusinessTarget > 0 And Val(strXValueIdx(2)) = 1 Then ' Customer as Top Level
                        dblBusinessTarget = GetBusinessProjection(dtTemp.Rows(i).Item("GroupID3"))
                        dblGBusinessTarget += dblBusinessTarget
                    ElseIf intBusinessTarget = 2 And Val(strXValueIdx(2)) = 2 Then ' Customer as Top Level
                        dblBusinessTarget = GetBusinessProjection(strGroupID2, dtTemp.Rows(i).Item("GroupID3"))
                    End If

                    dblT2ShipMTD += dblShipMTD : dblT2ShipYTD += dblShipYTD
                    dblT2OpenOrder += dblOpenOrder : dblT2TotalBussiness += dblTotalBussiness

                    dblT1ShipMTD += dblShipMTD : dblT1ShipYTD += dblShipYTD
                    dblT1OpenOrder += dblOpenOrder : dblT1TotalBussiness += dblTotalBussiness

                    dblGShipMTD += dblShipMTD : dblGShipYTD += dblShipYTD
                    dblGOpenOrder += dblOpenOrder : dblGTotalBussiness += dblTotalBussiness
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
                        For k = 0 To 3 + IIf(intBusinessTarget > 0, 2, 0)
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 3 + IIf(intBusinessTarget > 0, 2, 0), "BorderRightSilver", "BorderRight") & " BorderTopSilver questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
                        For k = 0 To 3 + IIf(intBusinessTarget > 0, 2, 0)
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 3 + IIf(intBusinessTarget > 0, 2, 0), "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    dblAchive = 0
                    If dblTotalBussiness > 0 And dblBusinessTarget <> 0 Then
                        dblAchive = System.Math.Round((dblTotalBussiness * 100) / dblBusinessTarget, 2)
                    End If

                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strDrillAnchor = GetAnchorString083(strGroupString, False)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions'>" & strDrillAnchor & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strDrillAnchor _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If
                    strAnchor = GetAnchorString083("21~65|2~" & strMonth1 & "|3~" & strMonth2 & "|" & strGroupString, True, True)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & IIf(dblShipMTD > 0, Format(dblShipMTD, "##,##0.00;(##,###.00)"), "&nbsp;") & "</a></td>")

                    strAnchor = GetAnchorString083("21~65|2~" & strDate1 & "|3~" & strDate2 & "|" & strGroupString, True, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & IIf(dblShipYTD > 0, Format(dblShipYTD, "##,##0.00;(##,###.00)"), "&nbsp;") & "</a></td>")

                    strAnchor = GetAnchorString083("21~11|2~" & strDate1 & "|3~" & strDate2 & "|" & strGroupString, True, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & IIf(dblOpenOrder > 0, Format(dblOpenOrder, "##,##0.00;(##,###.00)"), "&nbsp;") & "</a></td>")

                    strAnchor = GetAnchorString083("21~0|2~" & strDate1 & "|3~" & strDate2 & "|" & strGroupString, True, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(intBusinessTarget > 0, "BorderRight", "BorderRightSilver") & " questions'>" & strAnchor & IIf(dblTotalBussiness > 0, Format(dblTotalBussiness, "##,##0.00;(##,###.00)"), "&nbsp;") & "</a></td>")

                    If intBusinessTarget > 0 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & IIf(dblBusinessTarget > 0, Format(dblBusinessTarget, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>" & IIf(dblAchive <> 0, Format(dblAchive, "##,##0;(##,##0)") & "%", "&nbsp;") & "</td>")
                    End If
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    ' -------------------------------------------------------------------------

                    i += 1 : intT2Count += 1
                End While       ' Detail Loop
                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" Then
                    dblBusinessTarget = 0 : dblAchive = 0
                    If intBusinessTarget > 0 And Val(strXValueIdx(1)) = 1 Then ' Customer as Top Level
                        dblBusinessTarget = GetBusinessProjection(strGroupID2)
                        dblGBusinessTarget += dblBusinessTarget
                    ElseIf intBusinessTarget = 2 And Val(strXValueIdx(1)) = 2 Then ' Department as 2nd Top Level
                        dblBusinessTarget = GetBusinessProjection(strGroupID1, strGroupID2)
                    End If

                    If dblT2TotalBussiness > 0 And dblBusinessTarget <> 0 Then
                        dblAchive = System.Math.Round((dblT2TotalBussiness * 100) / dblBusinessTarget, 2)
                    End If
                End If

                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strDrillAnchor = GetAnchorString083(strGroupString, False)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strDrillAnchor & "Sub Total</a>&nbsp;</td>")

                    strAnchor = GetAnchorString083("21~65|2~" & strMonth1 & "|3~" & strMonth2 & "|" & strGroupString, True, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2ShipMTD > 0, Format(dblT2ShipMTD, "##,##0.00;(##,###.00)"), "&nbsp;") & "</a></td>")

                    strAnchor = GetAnchorString083("21~65|2~" & strDate1 & "|3~" & strDate2 & "|" & strGroupString, True, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2ShipYTD > 0, Format(dblT2ShipYTD, "##,##0.00;(##,###.00)"), "&nbsp;") & "</a></td>")

                    strAnchor = GetAnchorString083("21~11|2~" & strDate1 & "|3~" & strDate2 & "|" & strGroupString, True, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2OpenOrder > 0, Format(dblT2OpenOrder, "##,##0.00;(##,###.00)"), "&nbsp;") & "</a></td>")

                    strAnchor = GetAnchorString083("21~0|2~" & strDate1 & "|3~" & strDate2 & "|" & strGroupString, True, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop " & IIf(intBusinessTarget > 0, "BorderRight", "BorderRightSilver") & " questions Bold'>" & strAnchor & IIf(dblT2TotalBussiness > 0, Format(dblT2TotalBussiness, "##,##0.00;(##,###.00)"), "&nbsp;") & "</a></td>")
                    If intBusinessTarget > 0 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblBusinessTarget > 0, Format(dblBusinessTarget, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>" & IIf(dblAchive <> 0, Format(dblAchive, "##,##0;(##,##0)") & "%", "&nbsp;") & "</td>")
                    End If
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" Then
                dblBusinessTarget = 0 : dblAchive = 0
                If intBusinessTarget > 0 And Val(strXValueIdx(0)) = 1 Then ' Customer as Top Level
                    dblBusinessTarget = GetBusinessProjection(strGroupID1)
                    dblGBusinessTarget += dblBusinessTarget
                End If
                If dblT1TotalBussiness > 0 And dblBusinessTarget <> 0 Then
                    dblAchive = System.Math.Round((dblT1TotalBussiness * 100) / dblBusinessTarget, 2)
                End If
            End If

            If Trim(strGroupName1) <> "" And intT1Count >= 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1))
                strDrillAnchor = GetAnchorString083(strGroupString, False)

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strDrillAnchor & "Total</a>&nbsp;</td>")

                strAnchor = GetAnchorString083("21~65|2~" & strMonth1 & "|3~" & strMonth2 & "|" & strGroupString, True, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1ShipMTD > 0, Format(dblT1ShipMTD, "##,##0.00;(##,###.00)"), "&nbsp;") & "</a></td>")

                strAnchor = GetAnchorString083("21~65|2~" & strDate1 & "|3~" & strDate2 & "|" & strGroupString, True, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1ShipYTD > 0, Format(dblT1ShipYTD, "##,##0.00;(##,###.00)"), "&nbsp;") & "</a></td>")

                strAnchor = GetAnchorString083("21~11|2~" & strDate1 & "|3~" & strDate2 & "|" & strGroupString, True, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1OpenOrder > 0, Format(dblT1OpenOrder, "##,##0.00;(##,###.00)"), "&nbsp;") & "</a></td>")

                strAnchor = GetAnchorString083("21~0|2~" & strDate1 & "|3~" & strDate2 & "|" & strGroupString, True, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop " & IIf(intBusinessTarget > 0, "BorderRight", "BorderRightSilver") & " questions Bold'>" & strAnchor & IIf(dblT1TotalBussiness > 0, Format(dblT1TotalBussiness, "##,##0.00;(##,###.00)"), "&nbsp;") & "</a></td>")
                If intBusinessTarget > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblBusinessTarget > 0, Format(dblBusinessTarget, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>" & IIf(dblAchive <> 0, Format(dblAchive, "##,##0;(##,##0)") & "%", "&nbsp;") & "</td>")
                End If
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        dblAchive = 0
        If dblGTotalBussiness > 0 And dblGBusinessTarget <> 0 Then
            dblAchive = System.Math.Round((dblGTotalBussiness * 100) / dblGBusinessTarget, 2)
        End If

        strDrillAnchor = GetAnchorString083("", False)

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strDrillAnchor & "Grand Total</a>&nbsp;</td>")

        strAnchor = GetAnchorString083("21~65|2~" & strMonth1 & "|3~" & strMonth2, True, False)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGShipMTD > 0, Format(dblGShipMTD, "##,##0.00;(##,###.00)"), "&nbsp;") & "</a></td>")

        strAnchor = GetAnchorString083("21~65|2~" & strDate1 & "|3~" & strDate2, True, False)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGShipYTD > 0, Format(dblGShipYTD, "##,##0.00;(##,###.00)"), "&nbsp;") & "</a></td>")

        strAnchor = GetAnchorString083("21~11|2~" & strDate1 & "|3~" & strDate2, True, False)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGOpenOrder > 0, Format(dblGOpenOrder, "##,##0.00;(##,###.00)"), "&nbsp;") & "</a></td>")

        strAnchor = GetAnchorString083("21~0|2~" & strDate1 & "|3~" & strDate2, True, False)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(intBusinessTarget > 0, "BorderRightWhite", "BorderRightSilver") & " questions Bold'>" & strAnchor & IIf(dblGTotalBussiness > 0, Format(dblGTotalBussiness, "##,##0.00;(##,###.00)"), "&nbsp;") & "</a></td>")
        If intBusinessTarget > 0 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & IIf(dblGBusinessTarget > 0, Format(dblGBusinessTarget, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & IIf(dblAchive <> 0, Format(dblAchive, "##,##0;(##,##0)") & "%", "&nbsp;") & "</td>")
        End If
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub
    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strColumnHeading As String
        strColumnHeading = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>" & strColumnHeading & "</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Shipped<br />during the month<br />" & Format(dtMonth, "MMM yyyy") & "</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Shipped<br />during the period<br />" & Format(dtDate1, "MMM yyyy") & "<br />to " & Format(dtMonth, "MMM yyyy") & "</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Open<br />Orders</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Total<br />Business<br />during the period<br />" & Format(dtDate1, "MMM yyyy") & "<br />to " & Format(dtDate2, "MMM yyyy") & "</td>")
        If intBusinessTarget > 0 Then
            MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Business<br />Target for<br />" & strFinYearName & "</td>")
            MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Target<br />Achieved<br />%age</td>")
        End If
        MISReportFx.PutValue(intMode, "</tr>")
    End Sub
    Private Function GetAnchorString083(ByVal ReplaceStringValue As String, Optional ByVal Periodic As Boolean = True, Optional ByVal Detail As Boolean = False) As String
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

        If Periodic Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~MIS088|24~0|25~1|26~|27~0|28~|29~1|30~0"
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "38~" & IIf(Detail, 7, 0)
        End If
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Periodic, "7", "0") & Chr(34) & ", " _
             & Chr(34) & IIf(Periodic, "MIS088", "MIS083") & Chr(34) & ", " _
             & Chr(34) & IIf(Periodic, "401071000", "401083000") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function

#Region " Support Functions "
    Private Function SetRowData() As String
        Dim strSRJoinON As String
        Dim colXValue As Collection

        strSRJoinON = ""
        ' -- Check for duplicacy -------------------------------------------
        If Val(arrParamString(35)) = Val(arrParamString(34)) Or Val(arrParamString(35)) = Val(arrParamString(33)) Then arrParamString(35) = 0
        If Val(arrParamString(34)) = Val(arrParamString(33)) Then arrParamString(34) = 0
        ' ------------------------------------------------------------------

        ' -- Shift None Value ----------------------------------------------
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

        ' -- Make Row Data String ------------------------------------------
        strRowDataString = ""
        If Val(strXValueIdx(0)) > 0 Then strRowDataString &= "__" & strXValueIdx(0) & "__"
        If Val(strXValueIdx(1)) > 0 Then strRowDataString &= "__" & strXValueIdx(1) & "__"
        If Val(strXValueIdx(2)) > 0 Then strRowDataString &= "__" & strXValueIdx(2) & "__"
        ' ------------------------------------------------------------------
        Return strSRJoinON
    End Function
    Public Function GetBusinessProjection(ByVal strCustomerID As String, Optional ByVal strDeptID As String = "") As Double
        Dim strQry As String
        Dim ds0 As DataSet
        strQry = "Select ISNULL(SUM(BusinessProjection),0) As BusinessProjection " & _
            " From AssoBusinessProjection " & _
            " Where AssoMainID = '01' And AssoID = '" & Trim(strCustomerID) & "' " & _
            "	    And FinYrID = '" & Trim(strFinYearID) & "'"
        If Trim(strDeptID) <> "" Then strQry &= " And DeptID = '" & Trim(strDeptID) & "' "
        ds0 = MISReportFx.CommonFxn.GetData(strQry)
        Return ds0.Tables(0).Rows(0).Item(0)
    End Function
    Private Function BuildSelectionCriteriaMIS() As String
        Dim strSelCriteria As String

        strSelCriteria = MISReportFx.SelectionCriteriaFullText
        If Trim(MISReportFx.URepID) <> "" And Trim(MISReportFx.ReportFooter) <> "" Then
            strSelCriteria = MISReportFx.ReportFooter
        End If

        ' --- Handling Special Criteria, if any ------------------------
        If Trim(MISReportFx.URepID) = "" Then

        End If
        ' --------------------------------------------------------------
        If InStr("--6--8--10--", "-" & Format(Val(MISReportFx.OpenMode), "0") & "-") < 1 Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
    End Function
#End Region
End Class
