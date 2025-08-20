Imports Microsoft.VisualBasic

Public Class CommissionPeriodicComparison
    Private MISReportFx As MISReports
    Public CommonFxn As CommonLayer.Common
    Public FrontObject As BuyerEaseBH.FrontCommon

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(3), strXValue(3), strXValueIDs(3), strXValueIdx(3), strXValueSelIdx(3), strInclude As String
    Private strJoinON, strRowDataString, strAddOnWhere, strYValueDivisor, strSpecialSelCriteria, strColumnCaptionForValue, strRepCurrSymbol, strValueFormat, strValue As String
    Private dtDate1, dtDate2 As Date
    Private intReportLevel, intLeadTime, intTopN As Integer
    Private blnPrintDetail, bIncludeOthers As Boolean
    Private dtTemp, dtCol As DataTable
    Private ds As DataSet

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep
        MISReportFx.blnHeaderFreeze = True
        CommonFxn = objMISRep.CommonFxn
        FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)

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
        dtDate1 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        dtDate2 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat)
        ' ------------------------------------------------------------

        ' ------- Check If Detailed Or Summary -----------------------
        blnPrintDetail = Val(arrParamString(38)) > 5
        ' ------------------------------------------------------------

        ' ---- Populate Include --------------------------------------
        strInclude = ""
        If Val(arrParamString(62)) = 1 Then strInclude = "Vendor"
        If Val(arrParamString(61)) >= 0 OrElse Val(arrParamString(62)) = 0 Then strInclude = "Customer"
        If Val(arrParamString(61)) = 1 And Val(arrParamString(62)) = 1 Then strInclude = "Total"
        ' ------------------------------------------------------------

        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------------
        strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------------

        ' -- Set Lead Time -------------------------------------------------
        intLeadTime = 7
        ' ------------------------------------------------------------------

        ' =========================================================================================================
    End Sub
    Public Sub GenerateMISReport()
        Dim strQry, strValue As String
        bIncludeOthers = Val(arrParamString(63)) > 0
        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)
            If blnPrintDetail Then
            Else
                dtCol = dtTemp.DefaultView.ToTable(True, "YDateStart", "YDateEnd")
                dtCol.DefaultView.Sort = "YDateStart ASC"
                dtCol = dtCol.DefaultView.ToTable()
            End If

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
        If blnPrintDetail Then
            GenerateDetail(MISReportFx.OpenMode)
        Else : GenerateSummary(MISReportFx.OpenMode) ' Commission Periodic Comparison 
        End If

        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Build Query "
    Public Function GenerateQuery() As String
        Dim strDateField, strWhere, strYValue, strSelQuery, strView As String
        strWhere = "" : strDateField = "" : strYValue = "" : strSelQuery = "" : strView = ""
        Dim TaxStatus As Boolean = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~93~01")) > 0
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

        ' -- Compute Commission Amount -------------------------------------
        strYValue = "0"
        ' If Vendor Commission
        If Val(arrParamString(62)) = 1 Then strYValue &= " + ((ISNULL(POMISComm.NetValue,0) * POMISComm.CommissionVendorPage) / 100)"
        ' If Customer Commission OR None
        If Val(arrParamString(61)) = 1 OrElse Val(arrParamString(62)) = 0 Then strYValue &= " + ((ISNULL(POMISComm.NetValue,0) * POMISComm.CommissionCustomerPage) / 100)"
        ' ------------------------------------------------------------------

        ' -- Build Formula for Value ---------------------------------------
        strValueFormat = "##,##0.00;(##,###.00)"

        '' Currency
        If Val(arrParamString(26)) = 2 Then
            strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))
        Else
            strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
        End If
        strColumnCaptionForValue &= "Value in " & strRepCurrSymbol
        'strYValueDivisor = " (" & IIf(Val(arrParamString(26)) = 2, "ISNULL(gdCurr.ConvINR,1)", "ISNULL(gdCurr.ConvUS,1)") _
        '      & " / Convert(float," & Format(1000, "0") & ") ) "

        strYValueDivisor = IIf(Val(arrParamString(26)) = 2, "ISNULL(gdCurr.ConvINR,1)", "ISNULL(gdCurr.ConvUS,1)")
        strYValue = "( (" & strYValue & ") * " & strYValueDivisor & ")"


        '' -- Currency Conversion -------------------------------------------
        strJoinON &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
            " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
            "               And " & IIf(Val(arrParamString(26)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & _
            "               And gdCurr1.ConvDate <= POMISComm.Dt " & _
            "           Order by ConvDate Desc) "
        '' ------------------------------------------------------------------

        ' -- Columnar Data Caption -----------------------------------------
        ''strDateField = "DateAdd(d,(CASE WHEN POMISComm.RECTYPE <> 9 THEN " & intLeadTime & " ELSE 0 END), POMISComm.dt)"
        strDateField = "POMISComm.dt"
        If Val(arrParamString(24)) > 10 Then      ' Yearly
            strColumnCaptionForValue &= " for the Year"
        ElseIf Val(arrParamString(24)) = 2 Then           ' Quarterly
            strColumnCaptionForValue &= " for the Quarter"
        ElseIf Val(arrParamString(24)) = 3 Then       ' Weekly
            strColumnCaptionForValue &= " for the Week"
        Else                                        ' Monthly
            strColumnCaptionForValue &= " for the Month"
        End If
        ' ------------------------------------------------------------------

        ' =================== Where Clause ========================================================================
        ' -- Status Filter ------------------------------------------------
        strWhere &= " "
        ' -----------------------------------------------------------------
        ' -- Select Period ------------------------------------------------
        strWhere &= " And " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
            " And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        ' -----------------------------------------------------------------
        ' =================== Build View ==========================================================================
        strValue = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ", " _
           & " " & strDateField & ", " & Val(arrParamString(24)) & ", ##TYPE##)"

        strView = "SELECT DISTINCT " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " " & Replace(strValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strValue, "##TYPE##", "2") & " As YDateEnd, "

        If blnPrintDetail Then
            strView &= " POMISComm.DNHdrID, POMISComm.DNNo, POMISComm.InvNo, POMISComm.InvHdrId, POItemHdr.pRowID As RowID, POMISComm.PoID, POMISComm.RecType, POMISComm.Qty, " & _
                    "   POMISComm.NetValue * " & strYValueDivisor & " As NetValue, " & _
                    "   (((ISNULL(POMISComm.NetValue,0) * POMISComm.CommissionCustomerPage) / 100) * " & strYValueDivisor & ") As CommissionCustomer, " & _
                    "   (((ISNULL(POMISComm.NetValue,0) * POMISComm.CommissionVendorPage) / 100) * " & strYValueDivisor & ") As CommissionVendor, " & _
                    "   PONo = (CASE WHEN ISNULL(POHdr.BuyerPONo,'') <> '' THEN POHdr.BuyerPONo ELSE POHdr.IIPONo END),  " & _
                    "   ItemNo = (CASE WHEN ISNULL(POItemHdr.CustomerItemRef,'') <> '' THEN POItemHdr.CustomerItemRef ELSE ItemMst.IntroCode END),   " & _
                    "   ISNULL(Cust.DisplayName,'') As Customer,  ISNULL(Ven.DisplayName,'') As Vendor,  ISNULL(thQR.TeamDescr,'') As Team,    " & _
                    "   RefNo = (CASE WHEN (POMISComm.RecType = 1) OR (POMISComm.RecType = 3) THEN (CASE WHEN ISNULL(POHdr.BuyerPONo,'') <> '' THEN POHdr.BuyerPONo ELSE POHdr.IIPONo END) " & _
                    "           ELSE (CASE WHEN (POMISComm.RecType = 5) THEN POMISComm.InvNo " & _
                    "               ELSE ISNULL(POMISComm.DNNo,'') END) END), " & _
                    "   StatusDs = (CASE WHEN (POMISComm.RecType = 1) THEN 'Partially Shipped' " & _
                    "       ELSE (CASE WHEN (POMISComm.RecType = 3) THEN 'To Be Shipped' " & _
                    "           	ELSE (CASE WHEN (POMISComm.RecType = 5) THEN 'Invoice Generated' " & _
                    "                     ELSE 'Commission' END) END)  END), "
            strView &= " (CASE WHEN POMISComm.RecType=1 or POMISComm.RecType=3 THEN POMISComm.dt ELSE NULL END) As LatestDelDate, " & _
                       "   (CASE WHEN POMISComm.RecType=5 THEN POMISComm.dt ELSE NULL END) As FCRDate, " & _
                       "   (CASE WHEN POMISComm.RecType=9 THEN POMISComm.dt ELSE NULL END) As CommDate, " & _
                       "   DateAdd(d,(CASE WHEN POMISComm.RECTYPE <> 9 THEN " & intLeadTime & " ELSE 0 END), POMISComm.dt) As DueDate, "
        End If

        strView &= " (" & strYValue & ") As YValue1 " & _
                   "   FROM POMISCommissionSummary POMISComm " & _
                   "   INNER JOIN POHdr on POHdr.pRowID = POMISComm.POID  " & _
                   "   INNER JOIN POItemHdr on POItemHdr.pRowID = POMISComm.POItemHdrID " & _
                   " " & strJoinON

        If blnPrintDetail Then
            strView &= "   INNER JOIN POItemDtl on POItemDtl.PoItemHdrID = POItemHdr.pRowID" & _
                    "   INNER JOIN ItemMst on ItemMst.pRowID = POItemDtl.ItemID" & _
                    "   INNER JOIN AssoHeader Cust On Cust.pRowID = POHdr.CustomerID   " & _
                    "   INNER JOIN AssoHeader Ven On Ven.pRowID = POHdr.VendorID  " & _
                    "   LEFT JOIN TeamHdr thQR ON thQR.pRowID = POHdr.TeamID"
        End If

        strView &= " WHERE 1=1 " & strWhere & strAddOnWhere
        ' =========================================================================================================

        If blnPrintDetail Then Return strView

        ' =================== Compress Data =======================================================================
        strSelQuery = "SELECT tbl1.GroupID1, tbl1.GroupName1, tbl1.GroupID2, tbl1.GroupName2, tbl1.GroupID3, tbl1.GroupName3, " & _
             "      tbl1.YDateStart, tbl1.YDateEnd, SUM(tbl1.YValue1) As YValue1 " & _
           IIf(TaxStatus, "     ,isnull((SELECT sum(A.TaxAmount) FROM DNHdr A where A.AssoID =tbl1.GroupID3),0)TaxAmount,isnull((SELECT sum(B.NetAmount) FROM DNHdr B where B.AssoID =tbl1.GroupID3),0)NetAmount ", "") & _
             " FROM (" & strView & ")  tbl1 " & _
             " GROUP BY tbl1.GroupID1, tbl1.GroupName1, tbl1.GroupID2, tbl1.GroupName2, tbl1.GroupID3, tbl1.GroupName3, tbl1.YDateStart, tbl1.YDateEnd " & _
             " Having SUM(tbl1.YValue1) > 0"
        If intTopN < 1 Then
            strSelQuery &= " ORDER BY tbl1.GroupName1, tbl1.GroupName2, tbl1.GroupName3, tbl1.YDateStart, tbl1.YDateEnd "
        End If
        ' =========================================================================================================

        ' =================== Implement Top N Functionality =======================================================
        If intTopN > 0 Then
            strSelQuery = "" & _
                " Select tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, " & _
                "   " & IIf(bIncludeOthers, "Case When Dense_Rank() Over(partition by tbl.GroupName1, tbl.GroupName2 Order by tTot.TotalValue desc, tbl.GroupName3) > " & intTopN & " Then '[Others]' Else tbl.GroupName3 End", "tbl.GroupName3") & " As GroupName3, " & _
                "   tbl.YDateStart, tbl.YDateEnd, " & _
                "   tbl.YValue1 As YValue1 " & IIf(bIncludeOthers AndAlso False, ", Dense_Rank() Over(partition by tbl.GroupName1, tbl.GroupName2 Order by tTot.TotalValue desc, tbl.GroupName3) As Rank1, tTot.TotalValue ", "") & _
                "   " & IIf(TaxStatus, ", tbl.TaxAmount, tbl.NetAmount", "") & _
                " From (" & strSelQuery & " ) tbl " & _
                " INNER JOIN " & _
                " ( " & _
                "   Select tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, SUM(tbl.YValue1) As TotalValue " & _
                "   From ( " & strSelQuery & " ) tbl " & _
                "   Group by tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3 " & _
                " ) tTot ON tTot.GroupID1 = tbl.GroupID1 AND tTot.GroupID2 = tbl.GroupID2 AND tTot.GroupID3 = tbl.GroupID3 " & _
                " ORDER BY GroupName1, GroupName2, TotalValue desc, GroupName3, YDateStart, YDateEnd"
        End If
        ' =========================================================================================================

        Return strSelQuery
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String

        strSelQry = ""

        ' -- Team Filter --------------------------------------------------
        strSelQry &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
        ' -- End - Team Filter --------------------------------------------

        ' -- PO Level -----------------------------------------------------
        If Trim(arrParamString(25)) <> "" Then
            strSelQry &= " And POHdr.POLevelID = '" & Trim(arrParamString(25)) & "' "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "PO Level: " & MISReportFx.FrontObject.RetrieveInfo("GenMst", "pGenRowID = '" & Trim(arrParamString(25)) & "' ", "MainDescr")
        End If
        ' -- End - PO Level -----------------------------------------------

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

        '' 111 - Reserved

        ' Team Coordinator
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("th.CoUserID", arrParamString(112), "POHdr.TeamID in (Select th.pRowID From TeamHdr th " & _
            " Where th.pRowID = POHdr.TeamID ##WHERE##)")
        ' -- End - Selection Criteria ----------------------------

        Return strSelQry
    End Function
#End Region

#Region " Summary & Statistics "
    Public Sub FormatReportColumn024(ByVal intMode As Integer)
        Dim intCol, intCol2, iColCount As Integer
        Dim strValue, strRow3, strColumnHeading As String
        Dim dtSome1, dtSome2 As Date
        Dim TaxStatus As Boolean = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~93~01")) > 0
        '--- Make Column Heading ------------------------------------------
        strColumnHeading = "" : strValue = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        strValue = "Commission Value " & "(" & Trim(strInclude) & " Commission %age)"
        '------------------------------------------------------------------

        MISReportFx.PutValue(intMode, "<table id='tblHeader1' class='tblHeader1' cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align=center valign=middle class='Header silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "<big>" & strValue & "</big></td>")
        If TaxStatus = True Then
            MISReportFx.PutValue(intMode, "<td width='60%' colspan='" & Format(dtCol.Rows.Count + 3, "0") & "' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>" & strColumnCaptionForValue & "</td>")
        Else
            MISReportFx.PutValue(intMode, "<td width='60%' colspan='" & Format(dtCol.Rows.Count + 1, "0") & "' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>" & strColumnCaptionForValue & "</td>")
        End If
        MISReportFx.PutValue(intMode, "</tr>")

        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align=center valign=middle class='Header silver BorderLeftSilver BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "" & strColumnHeading & "</td>")
        For intCol = 0 To dtCol.Rows.Count
            If intCol < dtCol.Rows.Count Then
                dtSome1 = CDate(dtCol.Rows(intCol).Item("YDateStart"))
                dtSome2 = CDate(dtCol.Rows(intCol).Item("YDateEnd"))
                If Val(arrParamString(24)) = 3 Then     '' Weekly
                    strValue = dtSome1.ToString("d-MMM") & " to " & dtSome2.ToString("d-MMM")
                Else
                    strValue = dtSome1.ToString("MMM")
                    If dtSome1.Year <> dtSome2.Year Then strValue &= " " & dtSome1.ToString("yyyy")
                    If dtSome1.Month <> dtSome2.Month Then strValue &= " to " & dtSome2.ToString("MMM")
                    strValue &= " " & dtSome2.ToString("yyyy")
                End If
                MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
                MISReportFx.PutValue(intMode, strValue & "</td>")
            Else
                If TaxStatus = True Then
                    strValue = "Tax Amount"
                    MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
                    MISReportFx.PutValue(intMode, strValue & "</td>")
                    strValue = "Net Amount"
                    MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
                    MISReportFx.PutValue(intMode, strValue & "</td>")
                End If
                strValue = "Total"
                MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
                MISReportFx.PutValue(intMode, strValue & "</td>")
            End If
        Next

        MISReportFx.PutValue(intMode, "</tr>")

    End Sub
    Private Sub GenerateSummary(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strAnchor, strGroupString As String
        Dim dblCommValue(), dblT2CommValue(), dblT1CommValue(), dblGCommValue(), dblT0CommValue, dblTaxAmount, dblNetAmount As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        Dim TaxStatus As Boolean = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~93~01")) > 0
        Dim drCol() As DataRow
        '----------------------------------------------------------

        FormatReportColumn024(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td align='Middle' colspan='7' valign='middle' style='font-weight: bold; font-size: x-small; color: black; font-family: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(intMode, "</tr>")
            MISReportFx.PutValue(intMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0 : ReDim dblGCommValue(dtCol.Rows.Count - 1)
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : ReDim dblT1CommValue(dtCol.Rows.Count - 1)

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : ReDim dblT2CommValue(dtCol.Rows.Count - 1)
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    If Not bIncludeOthers Then
                        If intTopN > 0 And intT2Count >= intTopN Then
                            i += 1 : Continue While
                        End If
                    End If
                    ' ---- Get Values into Variables ------------------------------------------
                    dblT0CommValue = 0 : ReDim dblCommValue(dtCol.Rows.Count - 1)
                    If strGroupName3 = "[Others]" Then
                        For k = 0 To dtCol.Rows.Count - 1
                            drCol = dtTemp.Select(" GroupID1 = '" & strGroupID1 & "' " _
                                & " And GroupID2 = '" & strGroupID2 & "' " _
                                & " And GroupName3 = '[Others]' " _
                                & " And YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                                & " And YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' ")
                            For b = 0 To drCol.Length - 1
                                dblCommValue(k) += drCol(b).Item("YValue1")
                                dblT2CommValue(k) += drCol(b).Item("YValue1")
                                dblT1CommValue(k) += drCol(b).Item("YValue1")
                                dblGCommValue(k) += drCol(b).Item("YValue1")
                                dblT0CommValue += drCol(b).Item("YValue1")
                            Next
                        Next
                        strGroupID3 = "0000000000"
                    Else
                        For k = 0 To dtCol.Rows.Count - 1
                            drCol = dtTemp.Select(" GroupID1 = '" & strGroupID1 & "' " _
                                & " And GroupID2 = '" & strGroupID2 & "' " _
                                & " And GroupID3 = '" & strGroupID3 & "' " _
                                & " And YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                                & " And YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' ")
                            If drCol.Length > 0 Then
                                dblCommValue(k) = drCol(0).Item("YValue1")
                                dblT2CommValue(k) += drCol(0).Item("YValue1")
                                dblT1CommValue(k) += drCol(0).Item("YValue1")
                                dblGCommValue(k) += drCol(0).Item("YValue1")
                                dblT0CommValue += drCol(0).Item("YValue1")
                            End If
                        Next
                    End If

                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(intMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                        MISReportFx.PutValue(intMode, "<td align='left' colspan='" & dtCol.Rows.Count + 1 & "' valign='top' class='" & IIf(k = dtCol.Rows.Count + 1, "BorderRight", "BorderRight") & " BorderTopSilver questext2 Bold'>&nbsp;</td>")
                        If TaxStatus Then
                            MISReportFx.PutValue(intMode, "<td align='left' colspan='" & dtCol.Rows.Count + 3 & "' valign='top' class='" & IIf(k = dtCol.Rows.Count + 1, "BorderRight", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTopSilver") & " questext2 Bold'>&nbsp;</td>")
                        Else
                            MISReportFx.PutValue(intMode, "<td align='left' colspan='" & dtCol.Rows.Count + 1 & "' valign='top' class='" & IIf(k = dtCol.Rows.Count + 1, "BorderRight", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTopSilver") & " questext2 Bold'>&nbsp;</td>")
                        End If
                        MISReportFx.PutValue(intMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(intMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>" & Trim(strGroupName2) & "</td>")
                        If TaxStatus Then
                            MISReportFx.PutValue(intMode, "<td align='left' colspan='" & dtCol.Rows.Count + 3 & "' valign='top' class='" & IIf(k = dtCol.Rows.Count + 1, "BorderRight", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                        Else
                            MISReportFx.PutValue(intMode, "<td align='left' colspan='" & dtCol.Rows.Count + 1 & "' valign='top' class='" & IIf(k = dtCol.Rows.Count + 1, "BorderRight", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                        End If

                        MISReportFx.PutValue(intMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & IIf(intTopN > 0 AndAlso strGroupName3 = "[Others]", GetGroupID3(dtTemp, strGroupID1, strGroupID2, strGroupName3), strGroupID3) & "~" & strGroupName3)
                    strAnchor = GetAnchorString(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(intMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If

                    For k = 0 To dtCol.Rows.Count - 1
                        strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                            & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat) _
                            & "|" & strGroupString
                        strAnchor = GetAnchorString(strValue)
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & "" & IIf(dblCommValue(k) > 0, Format(dblCommValue(k), strValueFormat), "&nbsp;") & "</a></td>")
                    Next
                    strAnchor = GetAnchorString(strGroupString)

                    If TaxStatus Then
                        dblTaxAmount = dtTemp.Rows(i).Item("TaxAmount")
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & "" & IIf(dblTaxAmount > 0, Format(dblTaxAmount, strValueFormat), "&nbsp;") & "</a></td>")
                        dblNetAmount = dtTemp.Rows(i).Item("NetAmount")
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & "" & IIf(dblNetAmount > 0, Format(dblNetAmount, strValueFormat), "&nbsp;") & "</a></td>")
                    End If

                    MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & strAnchor & "" & IIf(dblT0CommValue > 0, Format(dblT0CommValue, strValueFormat), "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(intMode, "</tr>")
                    ' -------------------------------------------------------------------------

                    ' ---- Skip Records -------------------------------------------------------
                    Do While i < dtTemp.Rows.Count             ' Detail Loop
                        If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Then Exit Do
                        i += 1
                    Loop
                    intT2Count += 1
                    ' -------------------------------------------------------------------------
                End While       ' Detail Loop
                '' ---- Print Group 2 Footer - Totals --------------------------------------
                dblT0CommValue = 0
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strAnchor = GetAnchorString(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & "Sub Total</a>&nbsp;</td>")

                    For k = 0 To dtCol.Rows.Count - 1
                        strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                            & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat) _
                            & "|" & strGroupString
                        strAnchor = GetAnchorString(strValue)
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2CommValue(k) > 0, Format(dblT2CommValue(k), strValueFormat), "&nbsp;") & "</a></td>")
                        dblT0CommValue += dblT2CommValue(k)
                    Next
                    If TaxStatus Then
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & "&nbsp;" & "</a></td>")
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & "&nbsp;" & "</a></td>")
                    End If
                    strAnchor = GetAnchorString(strGroupString)
                    MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT0CommValue > 0, Format(dblT0CommValue, strValueFormat), "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(intMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            dblT0CommValue = 0
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strAnchor = GetAnchorString(strGroupString, intReportLevel > 2)

                MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(intMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & "Total</a>&nbsp;</td>")

                For k = 0 To dtCol.Rows.Count - 1
                    strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                        & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat) _
                        & "|" & strGroupString
                    strAnchor = GetAnchorString(strValue)
                    MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1CommValue(k) > 0, Format(dblT1CommValue(k), strValueFormat), "&nbsp;") & "</a></td>")
                    dblT0CommValue += dblT1CommValue(k)
                Next
                If TaxStatus Then
                    strAnchor = GetAnchorString("")
                    MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & "&nbsp;" & "</a></td>")
                    MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & "&nbsp;" & "</a></td>")
                End If
                strAnchor = GetAnchorString(strGroupString)
                MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT0CommValue > 0, Format(dblT0CommValue, strValueFormat), "&nbsp;") & "</a></td>")
                MISReportFx.PutValue(intMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        dblT0CommValue = 0
        strAnchor = GetAnchorString("", intReportLevel > 2)
        MISReportFx.PutValue(intMode, "<tr class='silver'>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & "Grand Total</a>&nbsp;</td>")
        For k = 0 To dtCol.Rows.Count - 1
            strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat)
            strAnchor = GetAnchorString(strValue)
            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGCommValue(k) > 0, Format(dblGCommValue(k), strValueFormat), "&nbsp;") & "<a/></td>")
            dblT0CommValue += dblGCommValue(k)
        Next

        If TaxStatus Then
            strAnchor = GetAnchorString("")
            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & strAnchor & "&nbsp;" & "</a></td>")
            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & strAnchor & "&nbsp;" & "</a></td>")
        End If

        strAnchor = GetAnchorString("")
        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblT0CommValue > 0, Format(dblT0CommValue, strValueFormat), "&nbsp;") & "</a></td>")
        MISReportFx.PutValue(intMode, "</tr></table><br /><br /><br />")
        ' -------------------------------------------------------------------------

        ' Create Graph
        If MISReportFx.blnDownloadGraph AndAlso MISReportFx.OpenMode > 5 Then ' for download only
            Dim chart As MISChart
            chart = New MISChart(MISReportFx.RepID, dtTemp, arrParamString, IIf(Not bIncludeOthers, intTopN, 0))
            MISReportFx.PutValue(MISReportFx.OpenMode, chart.GetImageTag())
        End If

    End Sub
    Private Function GetAnchorString(ByVal ReplaceStringValue As String, Optional ByVal Detail As Boolean = True) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        If Not Detail Then
            If Val(strXValueIdx(0)) < 1 And Val(strXValueIdx(1)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~" & strXValueIdx(2) & "|34~$$NEXTLEVEL$$"
            ElseIf Val(strXValueIdx(0)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~" & strXValueIdx(1) & "|34~" & strXValueIdx(2) & "|35~$$NEXTLEVEL$$"
            Else : Detail = True
            End If
        End If
        ' -------------------------------------------------------------------------

        ' -- Make String for Qualtiy Calander -------------------------------------
        'If Detail Then
        '    ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~120|24~1|33~|34~|35~|61~1|62~|63~|64~|65~|66~"
        'End If

        If Detail Then ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "38~" & IIf(Detail, 7, 0)

        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Detail, "7", "0") & Chr(34) & ", " _
                     & Chr(34) & MISReportFx.RepID & Chr(34) & ", " _
                     & Chr(34) & MISReportFx.OptionID & Chr(34) & ", " _
                     & Chr(34) & FrontObject.FixURL(strDrillParamInfo, False) & Chr(34) & ", " _
                     & Chr(34) & FrontObject.FixURL(strDrillParamText, False) & Chr(34) & ", " _
                     & Chr(34) & FrontObject.FixURL(strDrillFullText, False) & Chr(34) & ", " _
                     & Chr(34) & FrontObject.FixURL(strRowDataString, False) & Chr(34) & ")' >"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
#End Region

#Region " Detail Report "
    Private Sub GenerateDetail(ByVal intMode As Integer)
        ' -- Format Report ----------------------------------------------
        Dim strValue, strDates As String
        Dim i, j, k, intColCount, intT1Count, intT2Count, intT3Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strGroupID4, strGroupName4, sPOString, sItemString, strAnchorDetail, strAnchor As String
        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed As Boolean
        Dim dblCommValue(), dblT2CommValue(), dblT1CommValue(), dblGCommValue(), dblT0CommValue As Double
        Dim dblT3Qty, dblT3Amount, dblT3CustComm, dblT3VendorComm As Double
        Dim dblT2Qty, dblT2Amount, dblT2CustComm, dblT2VendorComm As Double
        Dim dblT1Qty, dblT1Amount, dblT1CustComm, dblT1VendorComm As Double
        Dim dblGQty, dblGAmount, dblGCustComm, dblGVendorComm As Double
        Dim drDtl As DataRow

        FormatDetailColumn(intMode, intColCount)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 AndAlso InStr("__6__8__", "_" & Val(intMode) & "_") < 1 Then
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td align='Middle' colspan='" & (intColCount + 3) & "' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(intMode, "</tr>")
            MISReportFx.PutValue(intMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop

            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : strGroupID3 = "" : strGroupName3 = "" : strGroupID4 = "" : strGroupName4 = ""
            blnGroup1Printed = False
            dblT1Qty = 0 : dblT1Amount = 0 : dblT1CustComm = 0 : dblT1VendorComm = 0 : intT1Count = 0

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do

                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : strGroupID4 = "" : strGroupName4 = ""
                blnGroup2Printed = False
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length
                dblT2Qty = 0 : dblT2Amount = 0 : dblT2CustComm = 0 : dblT2VendorComm = 0 : intT2Count = 0

                While i < dtTemp.Rows.Count     ' Group 3 Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While

                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    strGroupID4 = "" : strGroupName4 = "" : blnGroup3Printed = False
                    dblT3Qty = 0 : dblT3Amount = 0 : dblT3CustComm = 0 : dblT3VendorComm = 0 : intT3Count = 0
                    Do While i < dtTemp.Rows.Count             ' Row IDLoop
                        If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Then Exit Do

                        strGroupID4 = Val(dtTemp.Rows(i).Item("RecType")) & "|" & Trim(dtTemp.Rows(i).Item("RowID"))
                        ''strGroupName4 = Trim(dtTemp.Rows(i).Item("ItemNo"))
                        sPOString = "" : sItemString = ""
                        drDtl = dtTemp.Rows(i)
                        If Val(drDtl.Item("RecType")) > 0 Or True Then sPOString = Trim(drDtl.Item("PONo")) : sItemString = Trim(drDtl.Item("ItemNo"))

                        ' ---- Build PO No & Item Ref String --------------------------------------
                        While i < dtTemp.Rows.Count             ' ONE Row ID Loop
                            If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") _
                                Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") _
                                Or strGroupID4 <> Val(dtTemp.Rows(i).Item("RecType")) & "|" & Trim(dtTemp.Rows(i).Item("RowID")) Then Exit While

                            If InStr("|" & Trim(drDtl.Item("PONo")) & "|", sPOString) < 1 Then sPOString &= "|" & Trim(drDtl.Item("PONo")) & "|"
                            If InStr("|" & Trim(drDtl.Item("ItemNo")) & "|", sItemString) < 1 Then sItemString &= "|" & Trim(drDtl.Item("ItemNo")) & "|"
                            i += 1
                        End While
                        sPOString = Replace(Replace(sPOString, "||", ","), "", "")
                        sItemString = Replace(Replace(sItemString, "||", ","), "", "")
                        strGroupName4 = sPOString
                        ' -------------------------------------------------------------------------
                        dblT3Qty += Val(drDtl.Item("Qty"))
                        dblT3Amount += Val(drDtl.Item("NetValue"))
                        dblT3CustComm += Val(drDtl.Item("CommissionCustomer"))
                        dblT3VendorComm += Val(drDtl.Item("CommissionVendor"))

                        dblT2Qty += Val(drDtl.Item("Qty"))
                        dblT2Amount += Val(drDtl.Item("NetValue"))
                        dblT2CustComm += Val(drDtl.Item("CommissionCustomer"))
                        dblT2VendorComm += Val(drDtl.Item("CommissionVendor"))

                        dblT1Qty += Val(drDtl.Item("Qty"))
                        dblT1Amount += Val(drDtl.Item("NetValue"))
                        dblT1CustComm += Val(drDtl.Item("CommissionCustomer"))
                        dblT1VendorComm += Val(drDtl.Item("CommissionVendor"))

                        dblGQty += Val(drDtl.Item("Qty"))
                        dblGAmount += Val(drDtl.Item("NetValue"))
                        dblGCustComm += Val(drDtl.Item("CommissionCustomer"))
                        dblGVendorComm += Val(drDtl.Item("CommissionVendor"))

                        ' ---- Print Group Header 1 -----------------------------------------------
                        If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                            MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(intMode, "<td colspan='4' width='30%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                            MISReportFx.PutValue(intMode, "<td align='left' valign='top' colspan ='" & intColCount & "' class='BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "</tr>")
                            blnGroup1Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 2 -----------------------------------------------
                        If Trim(strGroupID2) <> "" And Not blnGroup2Printed Then
                            MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                            MISReportFx.PutValue(intMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td colspan='3' width='28%' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>" & Trim(strGroupName2) & "</td>")
                            MISReportFx.PutValue(intMode, "<td align='left' valign='top'  colspan ='" & intColCount & "' class='BorderRightSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "</tr>")
                            blnGroup2Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header3 -----------------------------------------------
                        If Trim(strGroupID3) <> "" And Not blnGroup3Printed Then
                            MISReportFx.PutValue(intMode, "<tr>")
                            MISReportFx.PutValue(intMode, "<td colspan='2' align='left' valign='top' class='BorderLeftSilver BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td colspan='2' width='26%' align='left' valign='top' class='BorderRight BorderTop questext2 Bold'>" & Trim(strGroupName3) & "</td>")
                            MISReportFx.PutValue(intMode, "<td align='left' valign='top' colspan ='" & intColCount & "' class='BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "</tr>")
                            blnGroup3Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Details ------------------------------------------------------
                        MISReportFx.PutValue(intMode, "<tr>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='24%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Trim(strGroupName4) & "</a>&nbsp;</td>")

                        strAnchorDetail = GetDetailAnchor(0, "POI", Trim(drDtl.Item("RowID")), Trim(drDtl.Item("POID")), "", "")

                        MISReportFx.PutValue(intMode, "<td nowrap width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Trim(drDtl.Item("RefNo")) & "</a>&nbsp;</td>")

                        strAnchorDetail = GetDetailAnchor(0, "BPO", Trim(drDtl.Item("POID")), "", "", "")

                        MISReportFx.PutValue(intMode, "<td nowrap width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Trim(sItemString) & "</a>&nbsp;</td>")

                        strAnchorDetail = ""
                        If Not IsHierachy(1) Then MISReportFx.PutValue(intMode, "<td width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Trim(drDtl.Item("Customer")) & "</a>&nbsp;</td>")
                        If Not IsHierachy(11) Then MISReportFx.PutValue(intMode, "<td width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Trim(drDtl.Item("Vendor")) & "</a>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Trim(drDtl.Item("Team")) & "</a>&nbsp;</td>")

                        MISReportFx.PutValue(intMode, "<td width='5%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Format(Val(drDtl.Item("Qty")), "##,##0") & "</a>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='5%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Format(Val(drDtl.Item("NetValue")), strValueFormat) & "</a>&nbsp;</td>")

                        strAnchorDetail = GetDetailAnchor(Val(drDtl.Item("RecType")), "", Trim(drDtl.Item("RowID")), Trim(drDtl.Item("POID")), Trim(drDtl.Item("InvHdrID")), Trim(drDtl.Item("DNHdrID")))
                        If Val(arrParamString(61)) = 1 Then MISReportFx.PutValue(intMode, "<td width='5%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Format(Val(drDtl.Item("CommissionCustomer")), strValueFormat) & "</a>&nbsp;</td>")
                        If Val(arrParamString(62)) = 1 Then MISReportFx.PutValue(intMode, "<td width='5%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Format(Val(drDtl.Item("CommissionVendor")), strValueFormat) & "</a>&nbsp;</td>")

                        strAnchorDetail = ""
                        strDates = CommonFxn.DateCheck.DateToString(drDtl.Item("LatestDelDate"))
                        MISReportFx.PutValue(intMode, "<td nowrap width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & strDates & "</a>&nbsp;</td>")

                        strDates = CommonFxn.DateCheck.DateToString(drDtl.Item("FCRDate"))
                        MISReportFx.PutValue(intMode, "<td nowrap width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & strDates & "</a>&nbsp;</td>")

                        strDates = CommonFxn.DateCheck.DateToString(drDtl.Item("CommDate"))
                        MISReportFx.PutValue(intMode, "<td nowrap width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & strDates & "</a>&nbsp;</td>")

                        strDates = CommonFxn.DateCheck.DateToString(drDtl.Item("DueDate"))
                        MISReportFx.PutValue(intMode, "<td nowrap width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & strDates & "</a>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='5%' align='left' valign='top' class='BorderTop BorderRightSilver questext2'>" & strAnchorDetail & Trim(drDtl.Item("StatusDs")) & "</a>&nbsp;</td>")

                        MISReportFx.PutValue(intMode, "</tr>")
                        ' -------------------------------------------------------------------------
                        intT3Count += 1
                    Loop            ' ONE Group 3 Loop
                    If Trim(strGroupName3) <> "" And intT3Count > 1 Then
                        PrintDetailTotal(intMode, "Sub Total", 1, dblT3Qty, dblT3Amount, dblT3CustComm, dblT3VendorComm, "Bold BorderTop")
                    End If
                    intT2Count += 1
                End While       ' ONE Group 2 Loop
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    PrintDetailTotal(intMode, "Total", 2, dblT2Qty, dblT2Amount, dblT2CustComm, dblT2VendorComm, "Bold BorderTop")
                End If
                intT1Count += 1
            Loop            ' ONE Group 1 Loop
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                PrintDetailTotal(intMode, "Total", 3, dblT1Qty, dblT1Amount, dblT1CustComm, dblT1VendorComm, "Bold BorderTop")
            End If
        End While       ' Main Loop

        '' ---- Print Summary - Grand Totals ---------------------------------------
        'MISReportFx.PutValue(intMode, "<tr>")
        'MISReportFx.PutValue(intMode, "<td colspan='" & (4 + intColCount) & "' align='left' valign='top' class='BorderTopSilver FourPX'>&nbsp;</td>")
        'MISReportFx.PutValue(intMode, "</tr>")
        PrintDetailTotal(intMode, "Grand Total", 4, dblGQty, dblGAmount, dblGCustComm, dblGVendorComm, "silver Bold BorderTopSilver BorderBottomSilver")

        MISReportFx.PutValue(intMode, "</table><br /><br /><br />")
        '' -------------------------------------------------------------------------

    End Sub
    Private Sub PrintDetailTotal(ByVal intMode As Integer, ByVal sTotal As String, ByVal iColSpan As Integer, ByVal sumQty As Double, ByVal sumAmount As Double, ByVal sumCustComm As Double, ByVal sumVendorComm As Double, ByVal sClass As String)
        Dim iTDPer As Integer
        iTDPer = 30 - 2 * (4 - iColSpan)
        MISReportFx.PutValue(intMode, "<tr class='yellow Bold'>")
        For i As Integer = iColSpan To 3
            MISReportFx.PutValue(intMode, "<td  width='2%' align='left' valign='middle' class='" & IIf(i = iColSpan, "BorderLeftSilver", "") & " BorderTop questions'>&nbsp;</td>")
        Next
        MISReportFx.PutValue(intMode, "<td colspan='" & iColSpan & "' width='" & iTDPer & "%' align='left' valign='middle' class='" & sClass & " BorderRight questions'>" & sTotal & "&nbsp;</td>")

        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        If Not IsHierachy(1) Then MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        If Not IsHierachy(11) Then MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=right valign=middle class='" & sClass & " BorderRight questions'>" & Format(sumQty, "##,##0") & "</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=right valign=middle class='" & sClass & " BorderRight questions'>" & Format(sumAmount, strValueFormat) & "</td>")
        If Val(arrParamString(61)) = 1 Then MISReportFx.PutValue(intMode, "<td width='5%' align=right valign=middle class='" & sClass & " BorderRight questions'>" & Format(sumCustComm, strValueFormat) & "</td>")
        If Val(arrParamString(62)) = 1 Then MISReportFx.PutValue(intMode, "<td width='5%' align=right valign=middle class='" & sClass & " BorderRight questions'>" & Format(sumVendorComm, strValueFormat) & "</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        MISReportFx.PutValue(intMode, "</tr>")
        ' -------------------------------------------------------------------------
    End Sub
    Private Function GetDetailAnchor(ByVal iRecType As Integer, ByVal sMasterType As String, ByVal sRowID As String, ByVal sAddOnVal1 As String, ByVal sAddOnVal2 As String, ByVal sAddOnVal3 As String) As String
        Dim sAnchorString, sParam1, sParam2, sParam3, sParam4, sParam5, sParam6 As String

        If MISReportFx.OpenMode > 5 Then Return ""

        '' RecType -- 1 : Partially Shipped; 3 : Ready to Ship;  5 : Invoice; 9 : Debit Note

        ' ---- Initialize Values --------------------------------------------------
        sParam1 = "" : sParam2 = "" : sParam3 = "" : sParam4 = "" : sParam5 = "" : sParam6 = ""

        Select Case iRecType
            Case 1          '' Partially Shipped
            Case 3          '' Ready to Ship
                sMasterType = "POI" : sParam1 = sAddOnVal1 : sParam2 = sRowID : sParam3 = "301015000"
            Case 5          '' Invoice
                sMasterType = "INVE" : sParam1 = sAddOnVal2
            Case 9          '' Debit Note
                sMasterType = "DEBITNOTE" : sParam1 = sAddOnVal3
            Case Else
                Select Case sMasterType
                    Case "BPO"
                        sParam1 = sRowID : sParam2 = "301015000"
                    Case "POI"
                        sParam1 = sAddOnVal1 : sParam2 = sRowID : sParam3 = "301015000"
                End Select
        End Select
        ' -------------------------------------------------------------------------

        If Trim(sMasterType) = "" Then Return ""

        ' ---- Build Anchor -------------------------------------------------------
        sAnchorString = "<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & sMasterType & Chr(34) & ", " _
            & Chr(34) & sParam1 & Chr(34) & ", " _
            & Chr(34) & sParam2 & Chr(34) & ", " _
            & Chr(34) & sParam3 & Chr(34) & ", " _
            & Chr(34) & sParam4 & Chr(34) & ", " _
            & Chr(34) & sParam5 & Chr(34) & ", " _
            & Chr(34) & sParam6 & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return sAnchorString
    End Function
    Public Sub FormatDetailColumn(ByVal intMode As Integer, ByRef intColCount As Integer)
        Dim strValue, strColumnHeading As String

        '--- Make Column Heading ------------------------------------------
        strColumnHeading = "" : strValue = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        strValue = "Commission " & IIf(Trim(strInclude) <> "", "(" & Trim(strInclude) & ") ", "") & " Details"
        '------------------------------------------------------------------


        '--- Row 1 --------------------------------------------------------
        intColCount = 12 + IIf(Not IsHierachy(1), 1, 0) + IIf(Not IsHierachy(11), 1, 0)

        MISReportFx.PutValue(intMode, "<table id='tblHeader1' class='tblHeader1' cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='4' width='30%' align='center' valign='middle' class='Header silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>" & strColumnHeading & "&nbsp;</td>")

        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Ref No</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~32")) & "</td>")
        If Not IsHierachy(1) Then MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Customer</td>")
        If Not IsHierachy(11) Then MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Vendor</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Team</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Qty</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Amount</td>")
        If Val(arrParamString(61)) = 1 Then MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'> " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~36")) & " Commission</td>")
        If Val(arrParamString(62)) = 1 Then MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Vendor Commission</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>FCR Date</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Commission Date</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Due Date</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Status</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        MISReportFx.PutValue(intMode, "</tr>")
        '------------------------------------------------------------------


    End Sub
#End Region
#Region " Support Functions "
    Private Function GetDateCaption() As String
        'Select Case Val(arrParamString(24))
        '    Case 1 : Return "Invoice Date"
        '    Case 11 : Return "AWB Date"
        '    Case 12 : Return "Sailed-out Date"
        '    Case 19 : Return "Commission Note Date"
        '    Case 21 : Return "FCR Date"
        '    Case 22 : Return "Payment Due Date"
        '    Case 23 : Return "Document Sent Date"
        '    Case 24 : Return "Document Receiving Date"
        '    Case 25 : Return "Payment Date"
        '    Case Else : Return ""
        'End Select
        Return ""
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
    Private Function SetRowData() As String
        Dim strSRJoinON As String
        Dim colXValue As Collection

        strSRJoinON = ""
        ' -- Check for duplicacy -------------------------------------------
        If Val(arrParamString(35)) = Val(arrParamString(34)) Or Val(arrParamString(35)) = Val(arrParamString(33)) Then arrParamString(35) = 0
        If Val(arrParamString(34)) = Val(arrParamString(33)) Then arrParamString(34) = 0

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
        intTopN = 0 : If Not blnPrintDetail Then intTopN = Val(arrParamString(48))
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
    Private Function IsHierachy(ByVal iID As Integer) As Boolean
        Return Val(arrParamString(33)) = iID Or Val(arrParamString(34)) = iID Or Val(arrParamString(35)) = iID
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
#End Region

End Class
