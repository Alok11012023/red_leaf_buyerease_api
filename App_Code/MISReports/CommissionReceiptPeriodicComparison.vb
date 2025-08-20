Imports Microsoft.VisualBasic

Public Class CommissionReceiptPeriodicComparison
    Private MISReportFx As MISReports
    Public CommonFxn As CommonLayer.Common
    Public FrontObject As BuyerEaseBH.FrontCommon

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(3), strXValue(3), strXValueIDs(3), strXValueIdx(3), strXValueSelIdx(3), strInclude, strXValWhere As String
    Private strJoinON, strRowDataString, strAddOnWhere, strYValueDivisor, strSpecialSelCriteria, strColumnCaptionForValue, strRepCurrSymbol, strValueFormat, strValue As String
    Private dtDate1, dtDate2 As Date
    Private intReportLevel, intLeadTime, intTopN, intCommType As Integer
    Private blnPrintDetail, blnShowContribution, blnShowVariance, blnAgentCommission, bIncludeOthers As Boolean
    Private dtTemp, dtCol As DataTable
    Private ds As DataSet
    Private CommType As CommissionType
    Private Enum CommissionType
        All = 0
        Invoice = 1
        LC = 2
    End Enum

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep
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
        'If Val(arrParamString(62)) = 1 Then strInclude = "Vendor"
        'If Val(arrParamString(61)) >= 0 OrElse Val(arrParamString(62)) = 0 Then strInclude = "Customer"
        'If Val(arrParamString(61)) = 1 And Val(arrParamString(62)) = 1 Then strInclude = "Total"

        blnShowContribution = Val(arrParamString(61)) > 0
        blnShowVariance = Val(arrParamString(62)) > 0
        CommType = Val(arrParamString(39))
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
        blnAgentCommission = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~95")) > 0
        ' =========================================================================================================
    End Sub
    Public Sub GenerateMISReport()
        Dim strQry, strValue As String
        bIncludeOthers = Val(arrParamString(63)) > 0    'Val(arrParamString(64)) > 0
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
        Dim strDateField, strWhere, strinvWhere, strYValue, strSelQuery, strView, strAgentView, strJoinInv, strJoinInvLC, strJoinRcpt, strJoinDNote, strCurrInv, strCurrRcpt, strCurrDN, strAddOnInvWhere As String
        strWhere = "" : strDateField = "" : strYValue = "" : strSelQuery = "" : strView = ""
        Dim TaxStatus As Boolean = False 'Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~93~01")) > 0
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

        '' -- Compute Commission Amount -------------------------------------
        'strYValue = "0"
        '' If Vendor Commission
        'If Val(arrParamString(62)) = 1 Then strYValue &= " + ((ISNULL(POMISComm.NetValue,0) * POMISComm.CommissionVendorPage) / 100)"
        '' If Customer Commission OR None
        'If Val(arrParamString(61)) = 1 OrElse Val(arrParamString(62)) = 0 Then strYValue &= " + ((ISNULL(POMISComm.NetValue,0) * POMISComm.CommissionCustomerPage) / 100)"
        '' ------------------------------------------------------------------
        'If Val(arrParamString(62)) = 1 And Val(arrParamString(61)) = 1 Then
        '    strAddOnWhere &= " and ( POMISComm.CommissionVendorPage>0 or POMISComm.CommissionCustomerPage>0 )"
        'ElseIf Val(arrParamString(62)) = 1 Then
        '    strAddOnWhere &= " and  POMISComm.CommissionVendorPage>0  "
        'ElseIf Val(arrParamString(61)) = 1 Then
        '    strAddOnWhere &= " and  POMISComm.CommissionCustomerPage>0 "
        'Else
        '    strAddOnWhere &= " and  POMISComm.CommissionCustomerPage>0 "
        'End If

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

        strYValueDivisor = " (" & IIf(Val(arrParamString(26)) = 2, "ISNULL(gdCurr.ConvINR,1))", "ISNULL(gdCurr.ConvUS,1))")
        strYValue = "( (" & strYValue & ") * " & strYValueDivisor & ")"


        '' -- Currency Conversion -------------------------------------------

        strCurrDN = " (" & IIf(Val(arrParamString(26)) = 2, "ISNULL(gdCurrDN.ConvINR,1))", "ISNULL(gdCurrDN.ConvUS,1))")
        strCurrRcpt = " (" & IIf(Val(arrParamString(26)) = 2, "ISNULL(gdCurrRcpt.ConvINR,1))", "ISNULL(gdCurrRcpt.ConvUS,1))")
        strCurrInv = " (" & IIf(Val(arrParamString(26)) = 2, "ISNULL(gdCurrInv.ConvINR,1))", "ISNULL(gdCurrInv.ConvUS,1))")

        strJoinInv &= " Left Join GenCurrecyMst gdCurrInv on gdCurrInv.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
            " 	And gdCurrInv.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdCurrInv.GenRowID " & _
            "               And " & IIf(Val(arrParamString(26)) = 2, "gdCurrInv.ConvINR", "gdCurrInv.ConvUS") & " > 0 " & _
            "               And gdCurr1.ConvDate <= POHdr.ReciptDate  " & _
            "           Order by ConvDate Desc) "

        strJoinDNote &= " Left Join GenCurrecyMst gdCurrDN on gdCurrDN.GenRowID = ISNULL(DNHdr.CurrencyID,'') " & _
            " 	And gdCurrDN.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdCurrDN.GenRowID " & _
            "               And " & IIf(Val(arrParamString(26)) = 2, "gdCurrDN.ConvINR", "gdCurrDN.ConvUS") & " > 0 " & _
            "               And gdCurr1.ConvDate <= DNHdr.DNDt " & _
            "           Order by ConvDate Desc) "

        strJoinRcpt &= " Left Join GenCurrecyMst gdCurrRcpt on gdCurrRcpt.GenRowID = ISNULL(RcptHdr.CurrencyID,'') " & _
            " 	And gdCurrRcpt.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdCurrRcpt.GenRowID " & _
            "               And " & IIf(Val(arrParamString(26)) = 2, "gdCurrRcpt.ConvINR", "gdCurrRcpt.ConvUS") & " > 0 " & _
            "               And gdCurr1.ConvDate <= RcptHdr.RcptDt " & _
            "           Order by ConvDate Desc) "
        '' ------------------------------------------------------------------

        ' -- Columnar Data Caption -----------------------------------------
        ''strDateField = "DateAdd(d,(CASE WHEN POMISComm.RECTYPE <> 9 THEN " & intLeadTime & " ELSE 0 END), POMISComm.dt)"
        strDateField = "RcptHdr.RcptDt"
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

        strView &= "SELECT Distinct " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " " & Replace(strValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strValue, "##TYPE##", "2") & " As YDateEnd, "

        If blnPrintDetail Then
            strView &= " ISNULL(dbo.RemoveZero(RcptHdr.pRowID,3),'') As RcptNo, RcptHdr.RcptDt, " & _
                " DNHdr.pRowID As DNHdrID, ISNULL(DNHdr.DNNO,dbo.RemoveZero(DNHdr.pRowID,3)) As DNNo, DNHdr.DNAmount * " & strCurrDN & " As DNAmount, DNHdr.DnDt, " & _
                " InvHdr.InvNo, DNDtl.DNAmount * " & strCurrDN & " As InvAmount, DnDtl.DNAmount As InvCommissionAmt, InvHdr.InvDt," & _
                " RcptHdr.AssoID, RcptHdr.AssociateTypeID, RcptHdr.CurrencyID As RcptCurrencyID, "
        End If

        strView &= " RcptDtl.RcptAmount * " & strCurrRcpt & " As RcptAmount, RcptHdr.pRowID As RcptID, InvHdr.pRowID As InvHdrId " & _
            " From DnRcptDtl RcptDtl " & _
            " INNER JOIN DnRcptHdr RcptHdr on RcptHdr.pRowID=RcptDtl.RcptHdrID  " & _
            " INNER JOIN DNDtl ON  DnDtl.pRowId=RcptDtl.DnDtlID" & _
            " INNER JOIN DNHdr ON DNHdr.pRowID = DNDtl.DNHdrID " & _
            " INNER JOIN InvoiceHdr InvHdr ON InvHdr.pRowID = DNDtl.InvHdrId " & _
            " INNER JOIN DNInvoiceDtl dn on dn.AssociateTypeID = RcptHdr.AssociateTypeID And dn.AssoID = RcptHdr.AssoID And dn.InvHdrID = InvHdr.pRowID  " & _
            " INNER JOIN AssoHeader Asso On Asso.pRowID = RcptHdr.AssoID "
        strView &= " Left Join InvoicePODtl InvPO On InvPO.InvHdrID = InvHdr.pRowID " & _
            " Left Join POItemHdr ON POItemHdr.pRowID = InvPO.POItemHdrID " & _
            " Left Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
            " Left Join POItemDtl On POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
            " " & strJoinON & " " & strJoinDNote & " " & strJoinRcpt
        strView &= " WHERE 1=1 " & strWhere & strAddOnWhere & strXValWhere

        ' ===========================================LC Amount==============================================================
        
        If blnAgentCommission AndAlso (CommType = CommissionType.LC OrElse CommType = CommissionType.All) Then

            strJoinON = SetRowINVData()

            strDateField = " iHdr.paydt "
            strAddOnInvWhere = GetAdditionalINVCriteria()

            strJoinInvLC &= " Left Join GenCurrecyMst gdCurrInv on gdCurrInv.GenRowID = ISNULL(iHdr.CurrencyID,'') " & _
            " 	And gdCurrInv.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdCurrInv.GenRowID " & _
            "               And " & IIf(Val(arrParamString(26)) = 2, "gdCurrInv.ConvINR", "gdCurrInv.ConvUS") & " > 0 " & _
            "               /* And gdCurr1.ConvDate <= POHdr.ReciptDate */  " & _
            "           Order by ConvDate Desc) "

            strinvWhere &= " "

            ' -- Select Period ------------------------------------------------
            strinvWhere &= " And " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            ' =================== Build View ==========================================================================
            strValue = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ", " _
          & " " & strDateField & ", " & Val(arrParamString(24)) & ", ##TYPE##)"

            strView = IIf(CommType = CommissionType.All, strView & vbNewLine & " Union", "")

            strView &= " SELECT Distinct " & _
                  " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
                  " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
                  " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
                  " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
                  " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
                  " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
                  " " & Replace(strValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strValue, "##TYPE##", "2") & " As YDateEnd, "

            If blnPrintDetail Then
                strView &= " RcptNo ='LC', iHdr.paydt As RcptDt,  iHdr.pRowID As DNHdrID, '' As DNNo, " & _
                        " DNAmount =  ISNULL ((select sum ((ISNULL(Hdr.Price,0) - ISNULL(Hdr.LDP,0)) * ISNULL(InvPO.ShippedQty,0)) from InvoicePODtl InvPO " & _
                        "               Left Join POItemHdr Hdr on Hdr.pRowID = InvPO.PoItemHDrID  " & _
                        "               Left Join PoHdr on POHdr.pRowID = Hdr.PoID " & _
                        "               Where InvPO.InvHdrID = iHdr.pRowID " & _
                        "               ),0), " & _
                        " NULL As DnDt, iHdr.InvNo, " & _
                        " iHdr.vInvoiceValue *  (ISNULL(gdCurrInv.ConvUS,1)) As InvAmount, iHdr.vPaid As InvCommissionAmt, iHdr.InvDt, " & _
                        " iHdr.CustomerID, iHdr.POType, iHdr.CurrencyID As RcptCurrencyID, "

            End If

            strView &= " iHdr.vPaid * " & strCurrInv & " As RcptAmount, /*iHdr.LcNo*/ iHdr.pRowID As RcptID, iHdr.pRowID As InvHdrId " & _
                " From invoiceHdr iHdr" & _
                " Inner Join VesselAWBDtl On VesselAWBDtl.pRowID = iHdr.AWBNO " & _
                " Inner Join VesselHeader On VesselHeader.pRowID = VesselAWBDtl.VesselHdrID " & _
                " /* Left Join POHdr On POHdr.pRowID = POItemHdr.POID */ " & _
                " Left Join AssoHeader Cus on Cus.pRowID = iHdr.Customerid  " & _
                " " & strJoinON & _
                " " & strJoinInvLC & "" & _
                " WHERE 1=1 And iHdr.AWBNO is Not Null and VesselHeader.ACTETD is Not Null And iHdr.vPaid <> 0" & strinvWhere & strAddOnInvWhere & _
                " /* And Convert(int, POHdr.POType) < 50  And Convert(int, POHdr.POType) in ('00','01','21')*/ "
        End If
        ' =========================================================================================================

        If blnPrintDetail Then Return strView & " ORDER BY GroupName1, GroupName2, GroupName3, YDateStart, YDateEnd, RcptNo, RcptID"

        ' =================== Compress Data =======================================================================
        If blnShowVariance Then strSelQuery = "Select tbl2.* From ("
        strSelQuery &= "SELECT tbl1.GroupID1, tbl1.GroupName1, tbl1.GroupID2, tbl1.GroupName2, tbl1.GroupID3, tbl1.GroupName3, " & _
             "      tbl1.YDateStart, tbl1.YDateEnd, SUM(tbl1.RcptAmount) As YValue1, Dense_Rank() Over(Order by tbl1.YDateStart) As [Rank] " & _
           IIf(TaxStatus = True, "     ,isnull((SELECT sum(A.TaxAmount) FROM DNHdr A where A.AssoID =tbl1.GroupID3),0)TaxAmount,isnull((SELECT sum(B.NetAmount) FROM DNHdr B where B.AssoID =tbl1.GroupID3),0)NetAmount ", "") & _
             " FROM (" & strView & ")  tbl1 " & _
             " GROUP BY tbl1.GroupID1, tbl1.GroupName1, tbl1.GroupID2, tbl1.GroupName2, tbl1.GroupID3, tbl1.GroupName3, tbl1.YDateStart, tbl1.YDateEnd "

        If Not blnShowVariance AndAlso intTopN < 1 Then
            strSelQuery &= " ORDER BY tbl1.GroupName1, tbl1.GroupName2, tbl1.GroupName3, tbl1.YDateStart, tbl1.YDateEnd "
        ElseIf blnShowVariance Then
            strSelQuery &= "	) tbl2" & _
                " Where(tbl2.[Rank] < 3)" & _
                " ORDER BY tbl2.GroupName1, tbl2.GroupName2, tbl2.GroupName3, tbl2.YDateStart, tbl2.YDateEnd"
        End If
        ' =========================================================================================================

        If intTopN > 0 Then
            strSelQuery = "" & _
                " Select tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, " & _
                "   " & IIf(bIncludeOthers, "Case When Dense_Rank() Over(partition by tbl.GroupName1, tbl.GroupName2 Order by tTot.TotalValue desc, tbl.GroupName3) > " & intTopN & " Then '[Others]' Else tbl.GroupName3 End", "tbl.GroupName3") & " As GroupName3, " & _
                "   tbl.YDateStart, tbl.YDateEnd, " & _
                "   tbl.YValue1 As YValue1, tbl.[Rank] " & IIf(bIncludeOthers AndAlso False, ", Dense_Rank() Over(partition by tbl.GroupName1, tbl.GroupName2 Order by tTot.TotalValue desc, tbl.GroupName3) As Rank1, tTot.TotalValue ", "") & _
                "   " & IIf(TaxStatus, ", tbl.TaxAmount, tbl.NetAmount", "") & _
                " From (" & strSelQuery & " ) tbl " & _
                " INNER JOIN " & _
                " ( " & _
                "   Select tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, SUM(tbl.YValue1) As TotalValue " & _
                "   From ( " & strSelQuery & " ) tbl " & _
                "   Group by tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3 " & _
                " ) tTot ON tTot.GroupID1 = tbl.GroupID1 AND tTot.GroupID2 = tbl.GroupID2 AND tTot.GroupID3 = tbl.GroupID3 " & _
                " ORDER BY GroupName1, GroupName2, TotalValue desc,GroupName3, YDateStart, YDateEnd"
        End If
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
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("RcptHdr.AssoID", arrParamString(81)) 'Customer
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("DNHdr.DepartmentID", arrParamString(84))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), "RcptHdr.AssoID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = RcptHdr.AssoID And aAddr.AddrType = '01' ##WHERE##)")

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("RcptHdr.AssoID", arrParamString(82)) 'Vendor
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", arrParamString(86))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(87), "RcptHdr.AssoID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = RcptHdr.AssoID And aAddr.AddrType = '01' ##WHERE##)")
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), "RcptHdr.AssoID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = RcptHdr.AssoID And aAddr.AddrType = '01' ##WHERE##)")

        '' Product Category
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
        '    " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
        '    " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
        '    " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
        '    " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        '' Product Sub-Category
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", arrParamString(90), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
        '    " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
        '    " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
        '    " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
        '    " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        '' Product
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(91), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
        '    " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
        '    " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Team; MR; QR; LR; QPA
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(92))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(93))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", arrParamString(94))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", arrParamString(95))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", arrParamString(96))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", arrParamString(97))
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", arrParamString(98))
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", arrParamString(99))
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", arrParamString(100))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", arrParamString(101))

        '' Base Material Category
        'strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
        '    " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
        '    " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
        '    " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(102), strValue)

        '' Base Material
        'strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
        '    " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
        '    " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", arrParamString(103), strValue)

        '' Production Route
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.TnAID", arrParamString(104), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
        '    " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
        '    " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        '' Composition
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ComposID", arrParamString(105), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
        '    " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
        '    " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        '' Quota Category
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.QCatgID", arrParamString(106), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
        '    " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
        '    " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Ship Via
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID", arrParamString(107))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", arrParamString(108))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", arrParamString(109))

        '' Project Name
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", arrParamString(110))

        ' '' 111 - Reserved

        '' Team Coordinator
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("th.CoUserID", arrParamString(112), "POHdr.TeamID in (Select th.pRowID From TeamHdr th " & _
        '    " Where th.pRowID = POHdr.TeamID ##WHERE##)")
        '' -- End - Selection Criteria ----------------------------

        Return strSelQry
    End Function

    Private Function GetAdditionalINVCriteria() As String
        Dim strSelQry As String

        strSelQry = ""

        ' -- Team Filter --------------------------------------------------
        'strSelQry &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
        '' -- End - Team Filter --------------------------------------------

        '' -- PO Level -----------------------------------------------------
        'If Trim(arrParamString(25)) <> "" Then
        '    strSelQry &= " And POHdr.POLevelID = '" & Trim(arrParamString(25)) & "' "
        '    strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "PO Level: " & MISReportFx.FrontObject.RetrieveInfo("GenMst", "pGenRowID = '" & Trim(arrParamString(25)) & "' ", "MainDescr")
        'End If
        ' -- End - PO Level -----------------------------------------------

        ' -- Selection Criteria --------------------------------------------
        ' Customer; Buyer; Department; Customer Country
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("iHdr.CustomerID", arrParamString(81)) 'Customer
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))
        ' strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("DNHdr.DepartmentID", arrParamString(84))
      

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("iHdr.VendorID", arrParamString(82)) 'Vendor
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", arrParamString(86))
   


        ' Team; MR; QR; LR; QPA
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(92))
        ' strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(93))
        ' strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("iHdr.QRID", arrParamString(94))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("iHdr.LRID", arrParamString(95))
        ' strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("iHdr.QPAID", arrParamString(96))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("iHdr.SeasonID", arrParamString(97))
      
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("iHdr.ShipmentTerms", arrParamString(101))

      
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("iHdr.ShipModeID", arrParamString(107))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("iHdr.PortofLoading", arrParamString(108))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("iHdr.PortofDischarge", arrParamString(109))
        Return strSelQry
    End Function
#End Region

#Region " Summary & Statistics "
    Public Sub FormatReportColumn024(ByVal intMode As Integer)
        Dim intCol, intCol2, iColCount As Integer
        Dim strValue, strRow3, strColumnHeading As String
        Dim dtSome1, dtSome2 As Date
        Dim TaxStatus As Boolean = False 'Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~93~01")) > 0
        '--- Make Column Heading ------------------------------------------
        strColumnHeading = "" : strValue = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        strValue = "Commission Receipt Value " & IIf(blnAgentCommission, "(" & IIf(CommType = CommissionType.All, "Invoice + " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~54")), IIf(CommType = CommissionType.Invoice, "Invoice", Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~54"))) & " Only") & ")", "") & ""
        '------------------------------------------------------------------

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "<big>" & strValue & "</big></td>")
        If TaxStatus = True Then
            MISReportFx.PutValue(intMode, "<td width='60%' colspan='" & Format((dtCol.Rows.Count + 3) * (IIf(blnShowContribution, 2, 1)) + IIf(blnShowVariance, 1, 0), "0") & "' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'>" & strColumnCaptionForValue & "</td>")
        Else
            MISReportFx.PutValue(intMode, "<td width='60%' colspan='" & Format((dtCol.Rows.Count + 1) * (IIf(blnShowContribution, 2, 1)) + IIf(blnShowVariance, 1, 0), "0") & "' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'>" & strColumnCaptionForValue & "</td>")
        End If
        MISReportFx.PutValue(intMode, "</tr>")

        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align=center valign=middle class='silver BorderLeftSilver BorderRightWhite questext2 Bold'>")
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
                MISReportFx.PutValue(intMode, "<td align=center colspan='" & IIf(blnShowContribution, 2, 1) & "' valign=middle class='silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
                MISReportFx.PutValue(intMode, strValue & "</td>")
            Else
                If TaxStatus = True Then
                    strValue = "Tax Amount"
                    MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
                    MISReportFx.PutValue(intMode, strValue & "</td>")
                    strValue = "Net Amount"
                    MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
                    MISReportFx.PutValue(intMode, strValue & "</td>")
                End If
                If blnShowVariance AndAlso intCol > 1 Then
                    MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='" & IIf(blnShowContribution, 2, 1) & "' class='Header silver BorderTopWhite BorderRightSilver questext2 Bold'>Variance</td>")
                Else
                    strValue = "Total"
                    MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='" & IIf(blnShowContribution, 2, 1) & "' class='silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
                    MISReportFx.PutValue(intMode, strValue & "</td>")
                End If
            End If
        Next

        MISReportFx.PutValue(intMode, "</tr>")

    End Sub
    Private Sub GenerateSummary(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intGroup2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strAnchor, strGroupString As String
        Dim dblCommValue(), dblT2CommValue(), dblT1CommValue(), dblGCommValue(), dblHTCommValue, dblTaxAmount, dblNetAmount As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        Dim dblHGCommValue, dblHT1CommValue, dblHT2CommValue, dblVal, dblPage As Double
        Dim TaxStatus As Boolean = False 'Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~93~01")) > 0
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

        For k = 0 To dtCol.Rows.Count - 1
            strValue = " YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                & " AND YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' "
            dblGCommValue(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue1)", strValue)
            dblHGCommValue += dblGCommValue(k)
        Next

        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : ReDim dblT1CommValue(dtCol.Rows.Count - 1)

            For k = 0 To dtCol.Rows.Count - 1
                strValue = " GroupID1 = '" & strGroupID1 & "' " _
                    & " AND YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                    & " AND YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' "
                dblT1CommValue(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue1)", strValue)
                dblHT1CommValue += dblT1CommValue(k)
            Next
            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : ReDim dblT2CommValue(dtCol.Rows.Count - 1)
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                For k = 0 To dtCol.Rows.Count - 1
                    strValue = " GroupID1 = '" & strGroupID1 & "' AND GroupID2 = '" & strGroupID2 & "' " _
                        & " AND YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                        & " AND YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' "
                    dblT2CommValue(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue1)", strValue)
                    dblHT2CommValue += dblT2CommValue(k)
                Next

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
                    dblHTCommValue = 0 : ReDim dblCommValue(dtCol.Rows.Count - 1)
                    If strGroupName3 = "[Others]" Then
                        For k = 0 To dtCol.Rows.Count - 1
                            drCol = dtTemp.Select(" GroupID1 = '" & strGroupID1 & "' " _
                                & " And GroupID2 = '" & strGroupID2 & "' " _
                                & " And GroupName3 = '[Others]' " _
                                & " And YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                                & " And YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' ")
                            For b = 0 To drCol.Length - 1
                                dblCommValue(k) += drCol(b).Item("YValue1")
                                dblHTCommValue += drCol(b).Item("YValue1")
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
                                'dblT2CommValue(k) += drCol(0).Item("YValue1")
                                'dblT1CommValue(k) += drCol(0).Item("YValue1")
                                'dblGCommValue(k) += drCol(0).Item("YValue1")
                                dblHTCommValue += drCol(0).Item("YValue1")
                            End If
                        Next
                    End If

                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(intMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                        MISReportFx.PutValue(intMode, "<td align='left' colspan='" & (dtCol.Rows.Count + 1) * IIf(blnShowContribution, 2, 1) & "' valign='top' class='" & IIf(k = dtCol.Rows.Count + 1, "BorderRightSilver", "BorderRight") & " BorderTopSilver questext2 Bold'>&nbsp;</td>")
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
                            MISReportFx.PutValue(intMode, "<td align='left' colspan='" & ((dtCol.Rows.Count + 1) * IIf(blnShowContribution, 2, 1)) + 2 & "' valign='top' class='" & IIf(k = dtCol.Rows.Count + 1, "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                        Else
                            MISReportFx.PutValue(intMode, "<td align='left' colspan='" & (dtCol.Rows.Count + 1) * IIf(blnShowContribution, 2, 1) & "' valign='top' class='" & IIf(k = dtCol.Rows.Count + 1, "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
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

                        dblVal = IIf(intGroup3Count > 1, dblT2CommValue(k), IIf(intGroup2Count > 1, dblT1CommValue(k), dblGCommValue(k)))
                        dblPage = 0 : If dblVal > 0 Then dblPage = (dblCommValue(k) * 100) / dblVal
                        If blnShowContribution Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & "" & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                    Next
                    strAnchor = GetAnchorString(strGroupString)

                    If TaxStatus Then
                        dblTaxAmount = dtTemp.Rows(i).Item("TaxAmount")
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & strAnchor & "" & IIf(dblTaxAmount > 0, Format(dblTaxAmount, strValueFormat), "&nbsp;") & "</a></td>")
                        dblNetAmount = dtTemp.Rows(i).Item("NetAmount")
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & strAnchor & "" & IIf(dblNetAmount > 0, Format(dblNetAmount, strValueFormat), "&nbsp;") & "</a></td>")
                    End If

                    If blnShowVariance AndAlso dblCommValue.Length > 1 Then
                        ' Variance
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & "" & IIf(1 = 1, Format(dblCommValue(dblCommValue.Length - 1) - dblCommValue(dblCommValue.Length - 2), strValueFormat), "&nbsp;") & "</a></td>")
                        If blnShowContribution Then MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & strAnchor & "" & IIf(dblCommValue(dblCommValue.Length - 2) > 0, Format((dblCommValue(dblCommValue.Length - 1) - dblCommValue(dblCommValue.Length - 2)) / dblCommValue(dblCommValue.Length - 2) * 100, strValueFormat) & "%", "&nbsp;") & "</a></td>")
                    Else
                        ' Total
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & IIf(blnShowContribution, " BorderRight", " BorderRightSilver") & " questext2'>" & strAnchor & "" & IIf(dblHTCommValue > 0, Format(dblHTCommValue, strValueFormat), "&nbsp;") & "</a></td>")

                        dblVal = IIf(intGroup3Count > 1, dblHT2CommValue, IIf(intGroup2Count > 1, dblHT1CommValue, dblHGCommValue))
                        dblPage = 0 : If dblVal > 0 Then dblPage = (dblHTCommValue * 100) / dblVal
                        If blnShowContribution Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & strAnchor & "" & IIf(dblPage > 0, Format(dblPage, "##,##0.00;(##,##0.00)") & "%", "&nbsp;") & "</a></td>")
                    End If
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
                'dblT0CommValue = 0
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
                        'dblT0CommValue += dblT2CommValue(k)


                        dblVal = IIf(dblT2CommValue(k) < dblT1CommValue(k), dblT1CommValue(k), dblGCommValue(k))
                        dblPage = 0 : If dblVal > 0 Then dblPage = (dblT2CommValue(k) * 100) / dblVal
                        If blnShowContribution Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                    Next
                    If TaxStatus Then
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & "&nbsp;" & "</a></td>")
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & "&nbsp;" & "</a></td>")

                    End If
                    If blnShowVariance AndAlso dblT2CommValue.Length > 1 Then
                        ' Variance
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop " & IIf(blnShowContribution, " BorderRight", " BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(1 = 1, Format(dblT2CommValue(dblT2CommValue.Length - 1) - dblT2CommValue(dblT2CommValue.Length - 2), strValueFormat), "&nbsp;") & "</a></td>")
                        If blnShowContribution Then MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblT2CommValue(dblT2CommValue.Length - 2) > 0, Format((dblT2CommValue(dblT2CommValue.Length - 1) - dblT2CommValue(dblT2CommValue.Length - 2)) / dblT2CommValue(dblT2CommValue.Length - 2) * 100, strValueFormat) & "%", "&nbsp;") & "</a></td>")
                    Else
                        strAnchor = GetAnchorString(strGroupString)
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblHT2CommValue > 0, Format(dblHT2CommValue, strValueFormat), "&nbsp;") & "</a></td>")

                        dblVal = IIf(dblHT2CommValue < dblHT1CommValue, dblHT1CommValue, dblHGCommValue)
                        dblPage = 0 : If dblVal > 0 Then dblPage = (dblHT2CommValue * 100) / dblVal
                        If blnShowContribution Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0.00;(##,##0.00)") & "%", "&nbsp;") & "</a></td>")
                    End If
                    MISReportFx.PutValue(intMode, "</tr>")
                End If
                    intT1Count += 1
                    ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            'dblT0CommValue = 0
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
                    'dblT0CommValue += dblT1CommValue(k)


                    dblPage = 0 : If dblGCommValue(k) > 0 Then dblPage = (dblT1CommValue(k) * 100) / dblGCommValue(k)
                    If blnShowContribution Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                Next
                If blnShowVariance AndAlso dblT1CommValue.Length > 1 Then
                    ' Variance
                    MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop " & IIf(blnShowContribution, " BorderRight", " BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblHT1CommValue > 0, Format(dblT1CommValue(dblT1CommValue.Length - 1) - dblT1CommValue(dblT1CommValue.Length - 2), strValueFormat), "&nbsp;") & "</a></td>")
                    If blnShowContribution Then MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblT1CommValue(dblT1CommValue.Length - 2) > 0, Format((dblT1CommValue(dblT1CommValue.Length - 1) - dblT1CommValue(dblT1CommValue.Length - 2)) / dblT1CommValue(dblT1CommValue.Length - 2) * 100, strValueFormat) & "%", "&nbsp;") & "</a></td>")
                Else
                    strAnchor = GetAnchorString(strGroupString)
                    MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblHT1CommValue > 0, Format(dblHT1CommValue, strValueFormat), "&nbsp;") & "</a></td>")

                    dblPage = 0 : If dblHGCommValue > 0 Then dblPage = (dblHT1CommValue * 100) / dblHGCommValue
                    If blnShowContribution Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0.00;(##,##0.00)") & "%", "&nbsp;") & "</a></td>")
                End If
                MISReportFx.PutValue(intMode, "</tr>")
            End If
                ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        'dblT0CommValue = 0
        strAnchor = GetAnchorString("", intReportLevel > 2)
        MISReportFx.PutValue(intMode, "<tr class='silver'>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & "Grand Total</a>&nbsp;</td>")
        For k = 0 To dtCol.Rows.Count - 1
            strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat)
            strAnchor = GetAnchorString(strValue)
            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGCommValue(k) > 0, Format(dblGCommValue(k), strValueFormat), "&nbsp;") & "<a/></td>")
            'dblT0CommValue += dblGCommValue(k)
            If blnShowContribution Then MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>&nbsp;</td>")
        Next

        If TaxStatus Then
            strAnchor = GetAnchorString("")
            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & strAnchor & "&nbsp;" & "</a></td>")
            strAnchor = GetAnchorString("")
            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & strAnchor & "&nbsp;" & "</a></td>")
        End If

        If blnShowVariance AndAlso dblGCommValue.Length > 1 Then
            ' Variance
            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(blnShowContribution, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(1 = 1, Format(dblGCommValue(dblGCommValue.Length - 1) - dblGCommValue(dblGCommValue.Length - 2), strValueFormat), "&nbsp;") & "</a></td>")
            If blnShowContribution Then MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblGCommValue(dblGCommValue.Length - 2) > 0, Format((dblGCommValue(dblGCommValue.Length - 1) - dblGCommValue(dblGCommValue.Length - 2)) / dblGCommValue(dblGCommValue.Length - 2) * 100, strValueFormat) & "%", "&nbsp;") & "</a></td>")
        Else
            strAnchor = GetAnchorString("")
            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblHGCommValue > 0, Format(dblHGCommValue, strValueFormat), "&nbsp;") & "</a></td>")
            If blnShowContribution Then MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;</td>")
        End If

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
#End Region

#Region " Detail Report "
    Private Sub GenerateDetail(ByVal intMode As Integer)
        ' -- Format Report ----------------------------------------------
        Dim strValue, strDates As String
        Dim i, j, k, V, intColCount, intT1Count, intT2Count, intT3Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strGroupID4, strGroupName4, sPOString, sItemString, strAnchorDetail, strAnchor, strRcptID, strCNID As String
        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed, blnIsRcptSame, blnIsCNSame, blnHideDN As Boolean
        Dim dblCommValue(), dblT2CommValue(), dblT1CommValue(), dblGCommValue(), dblT0CommValue As Double
        Dim dblT3Qty, dblT3Amount, dblT3CustComm, dblT3VendorComm As Double
        Dim dblT2Qty, dblT2Amount, dblT2CustComm, dblT2VendorComm As Double
        Dim dblT1Qty, dblT1Amount, dblT1CustComm, dblT1VendorComm As Double
        Dim dblGQty, dblGAmount, dblGCustComm, dblGVendorComm, dblCNRcpt, dblRcptSubTotal, dblRcptGrandTotal, dblRcpt As Double
        Dim drDtl As DataRow

        strRcptID = "" : strCNID = ""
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
        dblRcptGrandTotal = 0 : dblRcptSubTotal = 0
        i = 0 : V = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            blnIsCNSame = False : blnIsRcptSame = False
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : strGroupID3 = "" : strGroupName3 = "" : strGroupID4 = "" : strGroupName4 = ""
            blnGroup1Printed = False
            dblT1Qty = 0 : dblT1Amount = 0 : dblT1CustComm = 0 : dblT1VendorComm = 0 : intT1Count = 0 : dblCNRcpt = 0 : dblRcptSubTotal = 0
            blnIsCNSame = False : blnIsRcptSame = False
            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do

                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : strGroupID4 = "" : strGroupName4 = ""
                blnGroup2Printed = False
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length
                dblT2Qty = 0 : dblT2Amount = 0 : dblT2CustComm = 0 : dblT2VendorComm = 0 : intT2Count = 0 : dblCNRcpt = 0 : dblRcptSubTotal = 0
                blnIsCNSame = False : blnIsRcptSame = False
                While i < dtTemp.Rows.Count     ' Group 3 Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While

                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    strGroupID4 = "" : strGroupName4 = "" : blnGroup3Printed = False
                    dblT3Qty = 0 : dblT3Amount = 0 : dblT3CustComm = 0 : dblT3VendorComm = 0 : intT3Count = 0 : dblCNRcpt = 0 : dblRcptSubTotal = 0
                    blnIsCNSame = False : blnIsRcptSame = False
                    Do While i < dtTemp.Rows.Count             ' Row IDLoop
                        If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Then Exit Do

                        'strGroupID4 = Val(dtTemp.Rows(i).Item("RecType")) & "|" & Trim(dtTemp.Rows(i).Item("RowID")) & "|" & Trim(dtTemp.Rows(i).Item("InvHdrId"))
                        'strGroupID4 = Val(dtTemp.Rows(i).Item("RecType")) & "|" & Trim(dtTemp.Rows(i).Item("RowID")) & "|" & Trim(dtTemp.Rows(i).Item("InvHdrId"))
                        Try
                            dblCNRcpt = CDbl(dtTemp.Rows(i).Item("RcptAmount"))
                        Catch ex As Exception
                            dblCNRcpt = 0
                        End Try

                        ''strGroupName4 = Trim(dtTemp.Rows(i).Item("ItemNo"))
                        sPOString = "" : sItemString = ""
                        drDtl = dtTemp.Rows(i)
                        Dim condition As String = " DnhdrID='" & Trim(dtTemp.Rows(i).Item("DnHdrID")) & "' And InvHdrId='" & Trim(dtTemp.Rows(i).Item("InvHdrId")) & "'"
                        V = i

                        blnIsRcptSame = strRcptID = Trim(dtTemp.Rows(i).Item("RcptID")) AndAlso intT3Count > 0
                        blnIsCNSame = strCNID = Trim(dtTemp.Rows(i).Item("DNHdrID"))
                        If Not blnIsRcptSame Then
                            dblRcpt = dtTemp.Compute("Sum(RcptAmount)", "RcptID = '" & Trim(dtTemp.Rows(i).Item("RcptID")) & "' And GroupID3 = '" & Trim(dtTemp.Rows(i).Item("GroupID3")) & "'")
                        End If
                        'If Val(drDtl.Item("RecType")) > 0 Or True Then sPOString = Trim(drDtl.Item("PONo")) : sItemString = Trim(drDtl.Item("ItemNo"))

                        '' ---- Build PO No & Item Ref String --------------------------------------
                        'While i < dtTemp.Rows.Count             ' ONE Row ID Loop
                        '    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") _
                        '        Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") _
                        '        Or strGroupID4 <> Val(dtTemp.Rows(i).Item("RecType")) & "|" & Trim(dtTemp.Rows(i).Item("RowID")) & "|" & Trim(dtTemp.Rows(i).Item("InvHdrId")) Or dblCNRcpt <> CDbl(dtTemp.Rows(i).Item("RcptAmount")) Then Exit While

                        '    If InStr("|" & Trim(drDtl.Item("PONo")) & "|", sPOString) < 1 Then sPOString &= "|" & Trim(drDtl.Item("PONo")) & "|"
                        '    If InStr("|" & Trim(drDtl.Item("ItemNo")) & "|", sItemString) < 1 Then sItemString &= "|" & Trim(drDtl.Item("ItemNo")) & "|"
                        '    i += 1
                        'End While
                        'sPOString = Replace(Replace(sPOString, "||", ","), "", "")
                        'sItemString = Replace(Replace(sItemString, "||", ","), "", "")
                        'strGroupName4 = sPOString
                        '' -------------------------------------------------------------------------
                        'dblT3Qty += Val(drDtl.Item("Qty"))
                        'dblT3Amount += Val(drDtl.Item("NetValue"))
                        'dblT3CustComm += Val(drDtl.Item("CommissionCustomer"))
                        'dblT3VendorComm += Val(drDtl.Item("CommissionVendor"))

                        'dblT2Qty += Val(drDtl.Item("Qty"))
                        'dblT2Amount += Val(drDtl.Item("NetValue"))
                        'dblT2CustComm += Val(drDtl.Item("CommissionCustomer"))
                        'dblT2VendorComm += Val(drDtl.Item("CommissionVendor"))

                        'dblT1Qty += Val(drDtl.Item("Qty"))
                        'dblT1Amount += Val(drDtl.Item("NetValue"))
                        'dblT1CustComm += Val(drDtl.Item("CommissionCustomer"))
                        'dblT1VendorComm += Val(drDtl.Item("CommissionVendor"))

                        'dblGQty += Val(drDtl.Item("Qty"))
                        'dblGAmount += Val(drDtl.Item("NetValue"))
                        'dblGCustComm += Val(drDtl.Item("CommissionCustomer"))
                        'dblGVendorComm += Val(drDtl.Item("CommissionVendor"))
                        dblRcptSubTotal += Val(drDtl.Item("RcptAmount"))
                        'dblRcptGrandTotal += dblRcptSubTotal

                        ' ---- Print Group Header 1 -----------------------------------------------
                        If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                            MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(intMode, "<td colspan='4' width='20%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                            MISReportFx.PutValue(intMode, "<td align='left' valign='top' colspan ='" & intColCount & "' class='BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "</tr>")
                            blnGroup1Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 2 -----------------------------------------------
                        If Trim(strGroupID2) <> "" And Not blnGroup2Printed Then
                            MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                            MISReportFx.PutValue(intMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td colspan='3' width='18%' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>" & Trim(strGroupName2) & "</td>")
                            MISReportFx.PutValue(intMode, "<td align='left' valign='top'  colspan ='" & intColCount & "' class='BorderRightSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "</tr>")
                            blnGroup2Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header3 -----------------------------------------------
                        If Trim(strGroupID3) <> "" And Not blnGroup3Printed Then
                            MISReportFx.PutValue(intMode, "<tr>")
                            MISReportFx.PutValue(intMode, "<td colspan='2' align='left' valign='top' class='BorderLeftSilver BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td colspan='2' width='16%' align='left' valign='top' class='BorderRight BorderTop questext2 Bold'>" & Trim(strGroupName3) & "</td>")
                            MISReportFx.PutValue(intMode, "<td align='left' valign='top' colspan ='" & intColCount & "' class='BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "</tr>")
                            blnGroup3Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Details ------------------------------------------------------
                        MISReportFx.PutValue(intMode, "<tr>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop BorderLeftSilver questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop  questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop  questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='14%' align='left' valign='top' class='BorderTop  BorderRight questext2'>" & strAnchorDetail & Trim(strGroupName4) & "</a>&nbsp;</td>")
                        If blnAgentCommission AndAlso Trim(drDtl.Item("RcptNo")) = "LC" Then

                            strAnchorDetail = GetDetailAnchor(0, "LCPayment", Trim(drDtl.Item("InvHdrID")), "", "", "")
                            blnHideDN = False
                            MISReportFx.PutValue(intMode, "<td nowrap width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & IIf(blnIsRcptSame, "", strAnchorDetail & Trim(drDtl.Item("RcptNo")) & "</a>") & "&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td nowrap width='5%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & IIf(blnIsRcptSame, "", strAnchorDetail & Format(dblRcpt, strValueFormat) & "</a>") & "&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td width='5%' align='Center' valign='top' class='BorderTop BorderRight questext2'>" & IIf(blnIsRcptSame, "", strAnchorDetail & CommonFxn.DateCheck.DateToString(drDtl.Item("RcptDt")) & "</a>") & "&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & IIf(blnHideDN, "", strAnchorDetail & Trim(drDtl.Item("DNNo")) & "</a>") & "&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td width='5%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & IIf(blnHideDN, "", strAnchorDetail & Format(Val(drDtl.Item("DNAmount")), strValueFormat) & "</a>") & "&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td width='5%' align='center' valign='top' class='BorderTop BorderRight questext2'>" & IIf(blnHideDN, "", strAnchorDetail & CommonFxn.DateCheck.DateToString(drDtl.Item("DnDt")) & "</a>") & "&nbsp;</td>")

                        Else
                            strAnchorDetail = GetDetailAnchor(0, "CommissionReceiptEntry", Trim(drDtl.Item("RcptID")), "", "", "")

                            MISReportFx.PutValue(intMode, "<td nowrap width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & IIf(blnIsRcptSame, "", strAnchorDetail & Trim(drDtl.Item("RcptNo")) & "</a>") & "&nbsp;</td>")

                            'strAnchorDetail = GetDetailAnchor(0, "BPO", Trim(drDtl.Item("POID")), "", "", "")

                            MISReportFx.PutValue(intMode, "<td nowrap width='5%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & IIf(blnIsRcptSame, "", strAnchorDetail & Format(dblRcpt, strValueFormat) & "</a>") & "&nbsp;</td>")

                            'If Not IsHierachy(1) Then MISReportFx.PutValue(intMode, "<td width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Trim(drDtl.Item("Customer")) & "</a>&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td width='5%' align='Center' valign='top' class='BorderTop BorderRight questext2'>" & IIf(blnIsRcptSame, "", strAnchorDetail & CommonFxn.DateCheck.DateToString(drDtl.Item("RcptDt")) & "</a>") & "&nbsp;</td>")


                            strAnchorDetail = GetDetailAnchor(9, "", "", "", "", Trim(drDtl.Item("DNHdrID")))
                            blnHideDN = blnIsCNSame AndAlso blnIsRcptSame
                            MISReportFx.PutValue(intMode, "<td width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & IIf(blnHideDN, "", strAnchorDetail & Trim(drDtl.Item("DNNo")) & "</a>") & "&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td width='5%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & IIf(blnHideDN, "", strAnchorDetail & Format(Val(drDtl.Item("DNAmount")), strValueFormat) & "</a>") & "&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td width='5%' align='center' valign='top' class='BorderTop BorderRight questext2'>" & IIf(blnHideDN, "", strAnchorDetail & CommonFxn.DateCheck.DateToString(drDtl.Item("DnDt")) & "</a>") & "&nbsp;</td>")

                        End If
                        strAnchorDetail = GetDetailAnchor(5, "", "", "", Trim(drDtl.Item("InvHdrID")), "")
                        MISReportFx.PutValue(intMode, "<td width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Trim(drDtl.Item("InvNo")) & "</a>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='5%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Format(Val(drDtl.Item("InvAmount")), strValueFormat) & "</a>&nbsp;</td>")


                        MISReportFx.PutValue(intMode, "<td width='5%' align='center' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & CommonFxn.DateCheck.DateToString(drDtl.Item("InvDt")) & "</a>&nbsp;</td>")
                        'If Val(arrParamString(62)) = 1 Then MISReportFx.PutValue(intMode, "<td width='5%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Format(Val(drDtl.Item("CommissionVendor")), strValueFormat) & "</a>&nbsp;</td>")

                        ' strAnchorDetail = GetDetailAnchor(0, "CommissionReceiptEntry", Trim(drDtl.Item("RcptID")), "", "", "")
                        'strDates = CommonFxn.DateCheck.DateToString(drDtl.Item("LatestDelDate"))
                        'MISReportFx.PutValue(intMode, "<td nowrap width='5%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & strDates & "</a>&nbsp;</td>")

                        MISReportFx.PutValue(intMode, "</tr>")
                        ' -------------------------------------------------------------------------
                        strRcptID = Trim(dtTemp.Rows(i).Item("RcptID"))
                        strCNID = Trim(dtTemp.Rows(i).Item("DNHdrID"))
                        i = i + 1
                        intT3Count += 1

                    Loop            ' ONE Group 3 Loop
                    If Trim(strGroupName3) <> "" And intT3Count > 1 Then
                        PrintDetailTotal(intMode, "Sub Total", 1, dblT3Qty, dblT3Amount, dblT3CustComm, dblT3VendorComm, dblRcptSubTotal, "Bold BorderTop")
                    End If
                    intT2Count += 1
                    dblRcptGrandTotal += dblRcptSubTotal
                End While       ' ONE Group 2 Loop
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    PrintDetailTotal(intMode, "Total", 2, dblT2Qty, dblT2Amount, dblT2CustComm, dblT2VendorComm, dblRcptSubTotal, "Bold BorderTop")
                End If
                intT1Count += 1
            Loop            ' ONE Group 1 Loop
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                PrintDetailTotal(intMode, "Total", 3, dblT1Qty, dblT1Amount, dblT1CustComm, dblT1VendorComm, dblRcptSubTotal, "Bold BorderTop")
            End If
        End While       ' Main Loop

        '' ---- Print Summary - Grand Totals ---------------------------------------
        'MISReportFx.PutValue(intMode, "<tr>")
        'MISReportFx.PutValue(intMode, "<td colspan='" & (4 + intColCount) & "' align='left' valign='top' class='BorderTopSilver FourPX'>&nbsp;</td>")
        'MISReportFx.PutValue(intMode, "</tr>")
        PrintDetailTotal(intMode, "Grand Total", 4, dblGQty, dblGAmount, dblGCustComm, dblGVendorComm, dblRcptGrandTotal, "silver Bold BorderTopSilver BorderBottomSilver")

        MISReportFx.PutValue(intMode, "</table><br /><br /><br />")
        '' -------------------------------------------------------------------------

    End Sub
    Private Sub PrintDetailTotal(ByVal intMode As Integer, ByVal sTotal As String, ByVal iColSpan As Integer, ByVal sumQty As Double, ByVal sumAmount As Double, ByVal sumCustComm As Double, ByVal sumVendorComm As Double, ByVal sumRcptTotal As Double, ByVal sClass As String)
        Dim iTDPer As Integer
        iTDPer = 30 - 2 * (4 - iColSpan)
        MISReportFx.PutValue(intMode, "<tr class='yellow Bold'>")
        For i As Integer = iColSpan To 3
            MISReportFx.PutValue(intMode, "<td  width='2%' align='left' valign='middle' class='" & IIf(i = iColSpan, "BorderLeftSilver", "") & " BorderTop questions'>&nbsp;</td>")
        Next
        MISReportFx.PutValue(intMode, "<td colspan='" & iColSpan & "' width='" & iTDPer & "%' align='left' valign='middle' class='" & sClass & " BorderRight questions'>" & sTotal & "&nbsp;</td>")

        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align='right' valign=middle class='" & sClass & " BorderRight questions'>" & Format(sumRcptTotal, "##,##0.00") & "</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        ' MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=right valign=middle class='" & sClass & " BorderRight questions'>&nbsp;</td>")
        'MISReportFx.PutValue(intMode, "<td width='5%' align=right valign=middle class='" & sClass & " BorderRight questions'>" & Format(sumAmount, strValueFormat) & "</td>")
        'MISReportFx.PutValue(intMode, "<td width='5%' align=right valign=middle class='" & sClass & " BorderRight questions'>" & Format(sumCustComm, strValueFormat) & "</td>")
        'MISReportFx.PutValue(intMode, "<td width='5%' align=right valign=middle class='" & sClass & " BorderRight questions'>" & Format(sumVendorComm, strValueFormat) & "</td>")
        'MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='" & sClass & " BorderRight questions'>" & Format(sumRcptTotal, strValueFormat) & "</td>")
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
            Case 7
                sMasterType = "LCPayment" : sParam1 = sAddOnVal2
            Case 9          '' Debit Note
                sMasterType = "DEBITNOTE" : sParam1 = sAddOnVal3
            Case Else
                Select Case sMasterType
                    Case "BPO"
                        sParam1 = sRowID : sParam2 = "301015000"
                    Case "POI"
                        sParam1 = sAddOnVal1 : sParam2 = sRowID : sParam3 = "301015000"
                    Case "CommissionReceiptEntry"
                        sParam1 = "301045000" : sParam4 = sRowID
                    Case "LCPayment"
                        sParam1 = "301053000" : sParam4 = sRowID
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
        Dim strValue, strColumnHeading, strDNNoCaption As String

        '--- Make Column Heading ------------------------------------------
        strColumnHeading = "" : strValue = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        strValue = "Commission " & IIf(Trim(strInclude) <> "", "(" & Trim(strInclude) & ") ", "") & " Details"
        '------------------------------------------------------------------

        strDNNoCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~81~81"))

        '--- Row 1 --------------------------------------------------------
        intColCount = 11 + IIf(Not IsHierachy(1), 1, 0) + IIf(Not IsHierachy(11), 1, 0)

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='4' width='30%' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>" & strColumnHeading & "&nbsp;</td>")

        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Receipt No.</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Receipt Amt.</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Receipt Date</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>" & strDNNoCaption & " No.</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>" & IIf(blnAgentCommission, "" & IIf(CommType = CommissionType.All, "" & strDNNoCaption & " + " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~54")), IIf(CommType = CommissionType.Invoice, strDNNoCaption, Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~54"))) & " ") & "", "") & "" & " Amt. </td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>" & strDNNoCaption & " Date</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Invoice No.</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Invoice Amt.</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Invoice Date</td>")
        'MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "</td>")
        'MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Recieved Amount</td>")
        'MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Commission Rcpt Date</td>")
        'MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Due Date</td>")
        'MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'>Status</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        'MISReportFx.PutValue(intMode, "</tr>")
        '------------------------------------------------------------------


    End Sub
#End Region
#Region " Support Functions "
    Private Function GetDateCaption() As String
        Select Case Val(arrParamString(24))
            Case 1 : Return "Monthly" + arrParamString(2) + " to " + arrParamString(3)
            Case 2 : Return "Quarterly" + arrParamString(2) + " to " + arrParamString(3)
            Case 3 : Return "Weekly" + arrParamString(2) + " to " + arrParamString(3)
            Case 11 : Return "Yearly" + arrParamString(2) + " to " + arrParamString(3)
                'Case 21 : Return "FCR Date"
                'Case 22 : Return "Payment Due Date"
                'Case 23 : Return "Document Sent Date"
                'Case 24 : Return "Document Receiving Date"
                'Case 25 : Return "Payment Date"
            Case Else : Return ""
        End Select
        Return ""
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
        intTopN = 0 : If Not blnPrintDetail AndAlso Not blnShowVariance Then intTopN = Val(arrParamString(48))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 1 ----------------------------------------------
        colXValue = MISReportFx.GetXValueCommisssion(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValWhere &= Trim(colXValue.Item("Where")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValueCommisssion(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValWhere &= Trim(colXValue.Item("Where")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValueCommisssion(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        strXCaption(2) = Trim(colXValue.Item("XValueCaption"))
        strXValue(2) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(2) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValWhere &= Trim(colXValue.Item("Where")) & " "
        strXValueSelIdx(2) = MISReportFx.GetXValueMapping(Val(strXValueIdx(2)))
        ' ------------------------------------------------------------------

        ' -- Make Row Data String ------------------------------------------
        strRowDataString = ""
        If Val(strXValueIdx(0)) > 0 Then strRowDataString &= "__" & strXValueIdx(0) & "__"
        If Val(strXValueIdx(1)) > 0 Then strRowDataString &= "__" & strXValueIdx(1) & "__"
        If Val(strXValueIdx(2)) > 0 Then strRowDataString &= "__" & strXValueIdx(2) & "__"


        Return strSRJoinON
    End Function
    Private Function SetRowINVData() As String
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
        ' ------------------------------------------------------------------

        ' -- Work on XValue 1 ----------------------------------------------
        colXValue = MISReportFx.GetXValueLogistic(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        'strXValWhere &= Trim(colXValue.Item("Where")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValueLogistic(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        'strXValWhere &= Trim(colXValue.Item("Where")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValueLogistic(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        strXCaption(2) = Trim(colXValue.Item("XValueCaption"))
        strXValue(2) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(2) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        'strXValWhere &= Trim(colXValue.Item("Where")) & " "
        strXValueSelIdx(2) = MISReportFx.GetXValueMapping(Val(strXValueIdx(2)))
        ' ------------------------------------------------------------------

        ' -- Make Row Data String ------------------------------------------
        strRowDataString = ""
        If Val(strXValueIdx(0)) > 0 Then strRowDataString &= "__" & strXValueIdx(0) & "__"
        If Val(strXValueIdx(1)) > 0 Then strRowDataString &= "__" & strXValueIdx(1) & "__"
        If Val(strXValueIdx(2)) > 0 Then strRowDataString &= "__" & strXValueIdx(2) & "__"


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
